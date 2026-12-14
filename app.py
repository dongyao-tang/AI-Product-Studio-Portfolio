"""Local, single-engineer manufacturing change workbench."""
import base64
import copy
import datetime as dt
import hashlib
import hmac
import secrets
import http.client
import io
import json
import logging
import os
import re
import socket
import sqlite3
import ssl
import threading
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import uuid
from contextlib import contextmanager
from decimal import Decimal, InvalidOperation
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage

ROOT = Path(__file__).resolve().parent
DB = ROOT / 'data' / 'studio.sqlite3'
LOCK = threading.RLock()
AI_LOG = logging.getLogger('studio.deepseek')
MAX_BODY = 32 * 1024 * 1024
FIELDS = ('code', 'name', 'spec', 'unit', 'numerator', 'denominator', 'category', 'color', 'source', 'loss', 'mold',
          'customer_code', 'alt_customer_code', 'material_attribute', 'cav', 'part_weight', 'runner_weight',
          'shot_weight', 'machine', 'cycle', 'eco', 'remark')
LABELS = ('物料编码', '物料名称', '物料规格', '单位', '分子', '分母', '类别', '颜色', '默认来源', '损耗(%)', '模具编号',
          '客户编码', '第二客户编码', '物料属性', '穴数CAV', '产品单重(g)', '水口重量(g)', '啤重(g)', '机台/T', '周期/S', '环保属性', '物料备注')
FIELD_LABELS = dict(zip(FIELDS, LABELS))
FIELD_LABELS['linked_version_id'] = '关联注塑 BOM'


def uid():
    return uuid.uuid4().hex


def today():
    return dt.date.today().isoformat()


def now():
    return dt.datetime.now().isoformat(timespec='seconds')


def clean(value):
    return '' if value is None else str(value).strip()


def required(value, label):
    value = clean(value)
    if not value:
        raise ValueError(f'{label}不能为空')
    return value


def date_value(value):
    try:
        return dt.date.fromisoformat(required(value, '日期')).isoformat()
    except ValueError:
        raise ValueError('日期应为 YYYY-MM-DD') from None


def decimal_text(value, label, positive=False):
    try:
        number = Decimal(str(value).replace(',', ''))
        if not number.is_finite() or number < 0 or (positive and number == 0):
            raise ValueError
        return format(number.normalize(), 'f')
    except (InvalidOperation, ValueError):
        raise ValueError(f'{label}必须为有效的非负数字' + ('且大于零' if positive else '')) from None


def normalize_rows(rows, assembly=False):
    if not isinstance(rows, list) or not rows:
        raise ValueError('BOM 至少包含一行物料')
    result, codes = [], set()
    for i, row in enumerate(rows, 1):
        item = {k: clean(row.get(k)) for k in FIELDS}
        for key, label in (('code','料号'), ('name','名称'), ('unit','单位')):
            item[key] = required(item[key], f'第 {i} 行{label}')
        if '\n' in item['code'] or '\r' in item['code']:
            raise ValueError(f'第 {i} 行含多个料号或修订标记，请明确保留的料号')
        if item['code'] in codes:
            raise ValueError(f'同一 BOM 内料号重复：{item["code"]}，请合并或区分记录')
        codes.add(item['code'])
        item['numerator'] = decimal_text(item['numerator'], f'第 {i} 行分子')
        item['denominator'] = decimal_text(item['denominator'], f'第 {i} 行分母', True)
        if assembly:
            kind = {'81':'注塑半成品','15':'辅料','16':'包材','17':'螺母'}
            item['category'] = item['category'] or kind.get(item['code'][:2], '其他')
            item['linked_version_id'] = clean(row.get('linked_version_id'))
        item['category'] = item['category'] or ('原材料' if item['code'].startswith('11') else '包材' if item['code'].startswith('16') else '其他')
        result.append(item)
    return result


def diff_rows(old, new):
    a, b = {r['code']: r for r in old}, {r['code']: r for r in new}
    changes = []
    for code, row in a.items():
        if code not in b:
            changes.append({'type': '删除', 'code': code, 'before': row, 'after': None, 'fields': []})
        else:
            fields = [k for k in (*FIELDS, 'linked_version_id') if row.get(k, '') != b[code].get(k, '')]
            if fields:
                changes.append({'type': '修改', 'code': code, 'before': row, 'after': b[code], 'fields': fields})
    for code, row in b.items():
        if code not in a:
            changes.append({'type': '新增', 'code': code, 'before': None, 'after': row, 'fields': []})
    return changes


IMPORT_KEY = secrets.token_bytes(32)


def import_signature(*parts):
    data = json.dumps(parts, sort_keys=True, separators=(',', ':')).encode()
    return hmac.new(IMPORT_KEY, data, hashlib.sha256).hexdigest()


def import_context(product, base, sheet, flat):
    return import_signature('sheet', product, base, sheet, flat)


def preview_import(product, args):
    base = product['versions'][-1] if product['versions'] else None
    base_id = base['id'] if base else ''
    if args.get('base') != base_id:
        raise ValueError('当前 BOM 已变化，请重新导入')
    context = import_context(product['id'], base_id, args.get('sheet'), args.get('flat'))
    if args.get('context') != context:
        raise ValueError('导入来源已失效，请重新导入')
    rows = normalize_rows(args.get('rows'), product.get('stage') == 'assembly')
    return {'changes': diff_rows(base['rows'] if base else [], rows),
            'receipt': import_signature('draft', context, rows)}


def version_summary(p, v):
    event=next((e for e in p['events'] if e['after_id']==v['id']),None)
    if not event: return v['note']
    before=next((x for x in p['versions'] if x['id']==event['before_id']),None)
    groups={}
    def material(change):
        row=change.get('after') or change.get('before') or {}
        code=change['code']
        if p.get('stage') == 'assembly': return row.get('category') or '其他物料'
        return '原料' if code.startswith('11') else '包材' if code.startswith('16') else {'原材料':'原料'}.get(row.get('category'),row.get('category') or '其他物料')
    replacement_codes=set()
    for pair in event.get('pairs',[]):
        matched=[c for c in event['changes'] if (c['type']=='删除' and c['code']==pair['before']) or (c['type']=='新增' and c['code']==pair['after'])]
        if len(matched)==2:
            groups.setdefault(('替换',''),set()).update(material(c) for c in matched)
            replacement_codes.update(c['code'] for c in matched)
    for change in event['changes']:
        if change['code'] in replacement_codes and change['type'] in ('新增','删除'): continue
        kind=change['type']
        names=['用量' if k in ('numerator','denominator') else FIELD_LABELS.get(k,k) for k in change.get('fields',[])] if kind=='修改' else ['']
        for name in dict.fromkeys(names):
            groups.setdefault((kind,name),set()).add(material(change))
    order=['原料','包材','辅料','其他','其他物料']
    parts=[kind+'&'.join(sorted(cats,key=lambda c:(order.index(c) if c in order else len(order),c)))+name for (kind,name),cats in groups.items()]
    if not parts: return v['note']
    prefix=f'基于 {before["version"]} ' if before else ''
    return prefix+'、'.join(parts)


def version_label(p, v):
    return f'{v["version"]}：{p["project"]} {p["name"]} {version_summary(p,v)} {v["date"].replace("-", "")}'


def make_version(rows, note, date, author, number, assembly=False):
    return {'id': uid(), 'version': 'A' + str(number), 'date': date_value(date), 'author': required(author,'修改人'), 'note': required(note,'修订说明'), 'rows': normalize_rows(rows, assembly), 'created': now()}


def sample():
    base = {'code':'81.DEMO001', 'project':'DEMO', 'name':'注塑外壳（演示）', 'mold':'DEMO-M01', 'references':['80.DEMO100','80.DEMO200']}
    rows = [dict(code='11.DEMO01',name='塑胶原料',spec='演示规格',unit='KG',numerator='9',denominator='1000',category='原材料'),dict(code='16.DEMO01',name='纸箱',spec='演示纸箱',unit='PCS',numerator='1',denominator='137',category='包材'),dict(code='16.DEMO02',name='吸塑盒',spec='演示六格',unit='PCS',numerator='7',denominator='137',category='包材'),dict(code='16.DEMO03',name='保护膜',spec='透明',unit='PCS',numerator='137',denominator='137',category='辅料')]
    v = make_version(rows, '初始BOM', today(), '演示工程师', 0)
    sop = {'id':uid(),'version':'A0','date':today(),'author':'演示工程师','note':'初始发行','bom_id':v['id'],'title':'注塑作业指导书','document_code':'SOP-DEMO-01','customer':'演示客户','process':'全检、贴膜、打包','people':'2','materials':[rows[1]['code'],rows[2]['code'],rows[3]['code']],'steps':[{'text':'检查外观，佩戴手套。','image':''}], 'notes':'仅使用虚构的 DEMO 验收标准。','tools':'手套','parameters':'','eco':'','reviewer':'','approver':''}
    return {'id':uid(),**base,'versions':[v],'events':[],'sops':[sop]}


class Store:
    def __init__(self, path=DB):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with self.connect() as conn:
            conn.execute('CREATE TABLE IF NOT EXISTS studio (id INTEGER PRIMARY KEY CHECK(id=1), data TEXT NOT NULL)')
            conn.execute('INSERT OR IGNORE INTO studio VALUES (1, ?)', (json.dumps({'products':[sample()]}, ensure_ascii=False),))

    @contextmanager
    def connect(self):
        conn=sqlite3.connect(self.path)
        try:
            with conn:
                yield conn
        finally:
            conn.close()

    def read(self):
        with LOCK, self.connect() as conn:
            data=json.loads(conn.execute('SELECT data FROM studio WHERE id=1').fetchone()[0])
            # Derived view only; never rewrite old snapshots to add summaries.
            data['version_titles']={v['id']:version_label(p,v) for p in data['products'] for v in p['versions']}
            return data

    def change(self, action, args):
        with LOCK, self.connect() as conn:
            conn.execute('BEGIN IMMEDIATE')
            data = json.loads(conn.execute('SELECT data FROM studio WHERE id=1').fetchone()[0])
            result = mutate(data, action, args)
            conn.execute('UPDATE studio SET data=? WHERE id=1', (json.dumps(data, ensure_ascii=False),))
            return result


def find(items, ident, label='记录'):
    for item in items:
        if item['id'] == ident:
            return item
    raise ValueError(f'未找到{label}')


def mutate(state, action, args):
    if action == 'product':
        stage = args.get('stage', 'injection')
        if stage not in ('assembly','injection'): raise ValueError('请选择注塑或组装工段')
        prefix = '80' if stage == 'assembly' else '81'
        code = required(args.get('code'),'产品料号')
        if not code.startswith(prefix) or any(p['code'] == code for p in state['products']):
            raise ValueError(f'需要唯一的 {prefix} 开头料号')
        p = {'stage':stage,'id':uid(),'code':code,'name':required(args.get('name'),'产品名称'),'project':required(args.get('project'),'项目名称'),'mold':clean(args.get('mold')),'references': [x.strip() for x in clean(args.get('references')).splitlines() if x.strip()], 'versions':[],'events':[],'sops':[]}
        state['products'].append(p)
        return p
    p = find(state['products'], args.get('product'),'产品')
    if action == 'save_bom':
        old = p['versions'][-1] if p['versions'] else None
        if old and args.get('base') != old['id']:
            raise ValueError('当前 BOM 已变化，请重新加载后编辑')
        if 'import_confirmation' in args:
            confirmation = args['import_confirmation']
            if not isinstance(confirmation, dict):
                raise ValueError('请重新确认导入')
            preview = preview_import(p, {**confirmation, 'base': args.get('base'), 'rows': args.get('rows')})
            if confirmation.get('receipt') != preview['receipt'] or (confirmation['flat'] and confirmation.get('parent_confirmed') is not True):
                raise ValueError('请重新确认导入差异及所属产品')
        v = make_version(args.get('rows'), args.get('note'), args.get('date'), args.get('author'), len(p['versions']), p.get('stage') == 'assembly')
        if p.get('stage') == 'assembly':
            for row in v['rows']:
                ident = row['linked_version_id']
                if not ident:
                    continue
                source = next((x for x in state['products'] if x['code'] == row['code']
                               and x.get('stage','injection') == 'injection' and x['code'].startswith('81')), None)
                if not source: raise ValueError('只能关联相同料号的注塑 BOM')
                linked = find(source['versions'], ident, '关联注塑 BOM 版本')
                row.update(linked_product_id=source['id'], linked_version=linked['version'])
        if old:
            changes = diff_rows(old['rows'],v['rows'])
            if not changes:
                raise ValueError('没有物料差异，未建立新版本')
            sop_decision=clean(args.get('sop_decision')) or 'pending'
            if sop_decision not in ('pending','update','keep'): raise ValueError('无效的 SOP 版本选择')
            if sop_decision=='keep':
                if not p['sops']: raise ValueError('尚无 SOP，不能确认沿用旧版本')
                sop_reason=required(args.get('sop_reason'),'沿用 SOP 的原因')
            before_codes = {c['code'] for c in changes if c['type']=='删除'}
            after_codes = {c['code'] for c in changes if c['type']=='新增'}
            pairs = args.get('pairs', [])
            used_a, used_b = set(), set()
            for pair in pairs:
                a,b = pair.get('before'),pair.get('after')
                if a not in before_codes or b not in after_codes or a in used_a or b in used_b:
                    raise ValueError('替换配对必须为本次唯一的删除/新增料号')
                used_a.add(a); used_b.add(b)
            p['events'].append({'id':uid(),'before_id':old['id'],'after_id':v['id'],'changes':changes,'pairs':pairs,'created':now(),'ecn':{'reason':v['note'],'effective':v['date'],'urgency':'自然切换','categories':['其他变更'] if p.get('stage') == 'assembly' else ['包装变更'],'departments':['组装部' if p.get('stage') == 'assembly' else '注塑部'],'measures':'','old_material':'','stock':'','reviewer':'','approver':'','owner':v['author'],'issued':'','received':'','verified':'','verify_note':''},'sop_status':'待复核','sop_id':'','sop_note':'','sop_confirmed':''})
            event=p['events'][-1]
            if sop_decision=='update': event['sop_plan']='需要升级'
            elif sop_decision=='keep':
                event.update(sop_status='无需更新',sop_id=p['sops'][-1]['id'],sop_note=sop_reason,sop_confirmed={'actor':v['author'],'time':now(),'note':sop_reason})
        p['versions'].append(v)
        return v
    if action == 'save_ecn':
        event = find(p['events'],args.get('event'),'变更')
        if event['ecn'].get('issued'):
            raise ValueError('已发放的 ECN 内容锁定，保持历史可追溯')
        for key in ('reason','effective','urgency','measures','old_material','stock','reviewer','approver','owner'):
            event['ecn'][key] = clean(args.get(key))
        event['ecn']['reason'] = required(event['ecn']['reason'],'变更原因')
        event['ecn']['effective'] = date_value(event['ecn']['effective'])
        for key in ('categories','departments'):
            values = args.get(key,[])
            if not isinstance(values,list): raise ValueError('选择内容无效')
            event['ecn'][key] = [clean(x) for x in values if clean(x)]
        return event
    if action == 'status':
        event = find(p['events'],args.get('event'),'变更')
        e = event['ecn']; status = args.get('status')
        actor = required(args.get('actor'),'确认人')
        record = {'actor':actor,'time':now(),'note':clean(args.get('note'))}
        if status == 'issued':
            if not e['departments'] or not e['reason'] or not e['owner']:
                raise ValueError('先完善 ECN 原因、负责人及发放部门')
            if not e['issued']: e['issued'] = record
        elif status == 'received':
            if not e['issued']: raise ValueError('先记录实际发放')
            if not e['received']: e['received'] = record
        elif status == 'verified':
            if not e['issued'] or not e['received'] or event['sop_status'] not in ('已更新','无需更新'):
                raise ValueError('需先发放 ECN、记录接收并确认 SOP')
            if not record['note']: raise ValueError('请填写现场验证结果')
            result = args.get('result')
            if result not in ('fail', 'pass'):
                raise ValueError('请选择通过或未通过')
            rounds = e.setdefault('verification_rounds', [])
            if rounds and rounds[-1]['result'] == 'pass':
                raise ValueError('现场验证已通过并结案')
            rounds.append(dict(record, result=result))
        elif status == 'sop_no_change':
            if not p['sops']: raise ValueError('尚无 SOP，请先创建作业指导书')
            if not record['note']: raise ValueError('请说明为何无需更新 SOP')
            if event['sop_status'] != '待复核': raise ValueError('该 SOP 事项已确认')
            event['sop_status']='无需更新';event['sop_id']=p['sops'][-1]['id'];event['sop_note']=record['note'];event['sop_confirmed']=record
        else: raise ValueError('未知状态')
        return event
    if action == 'save_sop':
        if not p['versions']: raise ValueError('先建立 BOM')
        v = p['versions'][-1]
        if args.get('bom_id') != v['id']: raise ValueError('BOM 已变更，请刷新后重新核对')
        previous = p['sops'][-1] if p['sops'] else None
        if previous and args.get('base') != previous['id']: raise ValueError('SOP 已变化，请刷新')
        sop = {k:clean(args.get(k)) for k in ('document_code','title','customer','process','people','notes','tools','parameters','eco','reviewer','approver')}
        sop['title']=required(sop['title'],'SOP 标题');sop['document_code']=required(sop['document_code'],'文件编码')
        sop.update({'id':uid(),'version':'A'+str(len(p['sops'])),'date':date_value(args.get('date')),'author':required(args.get('author'),'修订人'),'note':required(args.get('note'),'修订说明'),'bom_id':v['id']})
        allowed = {r['code'] for r in v['rows'] if p.get('stage') == 'assembly' or r['category'] in ('包材','辅料','其他')}
        sop['materials'] = list(dict.fromkeys(args.get('materials',[])))
        if any(x not in allowed for x in sop['materials']): raise ValueError('SOP 物料必须来自当前 BOM 的包材或辅料等作业物料')
        sop['steps'] = []
        for step in args.get('steps',[]):
            image = clean(step.get('image')); text=clean(step.get('text'))
            if image and not re.match(r'^data:image/(png|jpeg|webp);base64,',image): raise ValueError('仅支持 PNG/JPEG/WebP 图片')
            if image and len(image)>4_000_000: raise ValueError('单张图片过大，请缩小后上传')
            if image:
                try:
                    decoded=base64.b64decode(image.split(',',1)[1],validate=True)
                    with PILImage.open(io.BytesIO(decoded)) as im: im.verify()
                except Exception: raise ValueError('图片文件无效') from None
            if text or image: sop['steps'].append({'text':text,'image':image})
        if not sop['steps']: raise ValueError('至少填写一条作业步骤')
        p['sops'].append(sop)
        for event in p['events']:
            # A current SOP version may cover earlier outstanding changes after individual review.
            if event['id'] in args.get('reviewed_events',[]) and event['sop_status']=='待复核':
                event['sop_status']='已更新';event['sop_id']=sop['id'];event['sop_confirmed']={'actor':sop['author'],'time':now(),'note':sop['note']}
        return sop
    raise ValueError('未知操作')


def header_key(value):
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', clean(value))).casefold()


def local_header_aliases():
    try:
        raw = (ROOT / 'header-aliases.local.json').read_text(encoding='utf-8')
    except FileNotFoundError:
        return {}
    try:
        mapping = json.loads(raw)
    except ValueError:
        mapping = None
    if (not isinstance(mapping, dict) or
            any(key not in ('customer_code', 'alt_customer_code') or not isinstance(values, list)
                or any(not isinstance(value, str) or not value.strip() for value in values)
                for key, values in mapping.items())):
        raise ValueError('本地列名配置无效，请检查配置文件')
    return mapping


def assembly_block(body, matches, hidden, cell):
    if len(matches) != 1:
        raise ValueError('所选工作表需要唯一的组装根料号')
    root = body[matches[0]]
    root_level = clean(cell(root, 'level')) or '0'
    if not root_level.isdecimal():
        raise ValueError('组装根层次无效')
    direct = int(root_level) + 1
    visible = [r for r in body[matches[0]+1:] if id(r) not in hidden and any(clean(x) for x in r)]
    inputs, seen = [], set()
    for i, r in enumerate(visible):
        code = clean(cell(r, 'code'))
        level = clean(cell(r, 'level'))
        if not code or not level.isdecimal():
            raise ValueError('组装投入层次或料号不明确，请核对工作表')
        if code in seen:
            parent_level = int(level)
            if (code.startswith('81') and parent_level in (direct, direct+1)
                    and not clean(cell(r,'numerator')) and not clean(cell(r,'denominator'))
                    and clean(cell(r,'mold'))):
                children = visible[i+1:]
                if children and all(clean(cell(child,'level')).isdecimal()
                                    and int(clean(cell(child,'level'))) == parent_level+1
                                    and clean(cell(child,'code')) for child in children):
                    break
            raise ValueError(f'重复组装投入或工段边界不明确：{code}')
        if int(level) != direct:
            raise ValueError('组装投入层次不明确，请核对工作表')
        seen.add(code)
        inputs.append(r)
    if not inputs: raise ValueError('组装根下没有直接投入')
    return root, inputs


def import_bom(raw, code, sheet_name=None, assembly=False):
    # Normal mode exposes row visibility, which the streaming reader does not.
    wb = load_workbook(io.BytesIO(raw), data_only=True, keep_links=False, read_only=assembly)
    if sheet_name and sheet_name not in wb.sheetnames: raise ValueError('工作表不存在')
    if sheet_name and wb[sheet_name].sheet_state != 'visible': raise ValueError('不能导入隐藏工作表，请先在 Excel 中取消隐藏')
    sheets = [wb[sheet_name]] if sheet_name else [ws for ws in wb.worksheets if ws.sheet_state == 'visible']
    if assembly and not sheet_name and len(sheets) > 1:
        raise ValueError('请选择组装工作表：' + '、'.join(ws.title for ws in sheets))
    results = []
    mismatched_parent = False
    aliases = {
        'code':('物料编码','内部物料编码','物料编号','料号','物料料号'), 'name':('物料名称','品名','名称'),
        'spec':('物料规格','规格型号','规格/型号','规格'), 'unit':('单位',),
        'numerator':('分子','物料数量'),'denominator':('分母','产品数量'),'category':('类别','物料类别'),
        'color':('颜色',),'source':('默认来源','来源'),'loss':('损耗(%)','损耗','损耗率'),
        'mold':('模具编号','模号'),'level':('层次','层级'),
        'customer_code':('客户编码', '客户产品编码'), 'alt_customer_code':('第二客户编码', '组装厂客户料号'),
        'material_attribute':('物料属性',), 'cav':('穴数CAV','穴数','CAV'), 'part_weight':('产品单重(g)','产品单重'),
        'runner_weight':('水口重量(g)','水口重量'), 'shot_weight':('啤重(g)','啤重'), 'machine':('机台/T','机台'),
        'cycle':('周期/S','周期'), 'eco':('环保属性',), 'remark':('物料备注','备注'),
    }
    if assembly:
        aliases['linked_version_id'] = ('关联版本ID',)
    for key, values in ({} if assembly else local_header_aliases()).items():
        aliases[key] += tuple(values)
    normalized_aliases={key:{header_key(name) for name in names} for key,names in aliases.items()}
    for ws in sheets:
        # Excel formatting can inflate max_column to XFD; the BOM template is narrow.
        source_rows=list(ws.iter_rows(max_col=min(ws.max_column, 256)))
        rows=[tuple(cell.value for cell in row) for row in source_rows]
        cell_sources={id(row): source for row,source in zip(rows,source_rows)}
        if assembly:
            # Streaming worksheets expose cells but omit row visibility. Read only this sheet's row flags.
            from zipfile import ZipFile
            from xml.etree import ElementTree
            with ZipFile(io.BytesIO(raw)) as archive, archive.open(ws._worksheet_path) as xml:
                hidden_numbers = {int(node.attrib['r']) for _,node in ElementTree.iterparse(xml, events=('start',))
                                  if node.tag.endswith('}row') and node.get('hidden') in ('1','true')}
            hidden = {id(row) for number,row in enumerate(rows,1) if number in hidden_numbers}
        else:
            hidden={id(row) for number,row in enumerate(rows,1) if ws.row_dimensions[number].hidden}
        for idx,line in enumerate(rows[:30]):
            if id(line) in hidden: continue
            headers=[header_key(x) for x in line]
            cols={k:next((i for i,h in enumerate(headers) if h in names),None) for k,names in normalized_aliases.items()}
            if any(cols[k] is None for k in ('code','name','unit','numerator','denominator')): continue
            def cell(row,key):
                col=cols.get(key)
                if col is None or col>=len(row): return None
                value=row[col]
                # Some real-world material codes are stored as numbers but displayed
                # with fixed decimal digits. Preserve their identifier, not a float.
                if key in ('code','customer_code','alt_customer_code') and isinstance(value,(int,float)):
                    fixed=re.match(r'^0\.(0+)(?![0#])',cell_sources[id(row)][col].number_format)
                    if fixed:
                        return format(Decimal(str(value)),f'.{len(fixed.group(1))}f')
                if key=='loss' and isinstance(value,(int,float)) and '%' in cell_sources[id(row)][col].number_format:
                    percentage=(Decimal(str(value))*100).normalize()
                    return f'{format(percentage,"f")}%'
                return value
            body=rows[idx+1:]; matches=[i for i,r in enumerate(body) if id(r) not in hidden and clean(cell(r,'code'))==code]
            parent={}
            if assembly:
                if not matches: continue
                if cols['level'] is None: raise ValueError('组装工作表缺少层次列')
                root, body = assembly_block(body, matches, hidden, cell)
                missing_units = [str(cell_sources[id(r)][cols['code']].row) for r in body
                                 if not clean(cell(r,'unit'))]
                if missing_units:
                    raise ValueError('Excel 原表第 ' + '、'.join(missing_units) + ' 行缺少单位，请补齐后重新导入')
                parent = {'code':code, 'name':clean(cell(root,'name'))}
            elif cols['level'] is not None:
                # Choose expanded parent only, not a reference-only 81 row in a finished BOM.
                expanded=[]
                for j in matches:
                    try: level=int(float(cell(body[j],'level')))
                    except (TypeError,ValueError): continue
                    children=[]
                    for r in body[j+1:]:
                        if id(r) in hidden: continue
                        if not clean(cell(r,'code')): continue
                        try: current=int(float(cell(r,'level')))
                        except (TypeError,ValueError): break
                        if current<=level: break
                        if current==level+1: children.append(r)
                    if children: expanded.append((body[j],children))
                if not expanded: continue
                if len(expanded)>1:
                    # A reference can itself have a downstream operation material.
                    # Prefer the unique injection expansion carrying mold metadata.
                    mold_expansions=[entry for entry in expanded if clean(cell(entry[0],'mold'))]
                    if len(mold_expansions)==1: expanded=mold_expansions
                    else: raise ValueError(f'{ws.title} 中有多个展开的目标料号，请整理后导入')
                parent_row,body=expanded[0]
                parent={k:clean(cell(parent_row,k)) for k in FIELDS if clean(cell(parent_row,k))}
            else:
                mismatch=False
                for header in rows[:idx]:
                    if id(header) in hidden: continue
                    for cell_idx,value in enumerate(header):
                        if clean(value)=='注塑料号' and cell_idx+1<len(header) and clean(header[cell_idx+1])==code:
                            parent['code']=code
                        if clean(value)=='注塑料号' and cell_idx+1<len(header) and clean(header[cell_idx+1]) not in ('',code):
                            mismatch=True
                if mismatch:
                    mismatched_parent=True
                    if sheet_name: raise ValueError('Excel 中的注塑料号与当前产品不一致')
                    continue
                body=[r for r in body if id(r) not in hidden and clean(cell(r,'code')) and clean(cell(r,'code'))!=code]
            parsed=[]
            for r in body:
                row={k:cell(r,k) for k in FIELDS}
                if not clean(row['code']): continue
                if row['numerator'] is None:
                    raise ValueError(f"{ws.title} 料号 {row['code']} 的分子没有数值。若为公式，请在 WPS/Excel 开启自动计算，重算并保存后再导入。")
                if assembly:
                    row['linked_version_id'] = clean(cell(r,'linked_version_id'))
                elif clean(row['category']) not in ('包材','辅料','原材料','其他'):
                    remark=clean(row['remark'])
                    row['category']=remark if remark in ('包材','辅料','原材料','其他') else ''
                parsed.append(row)
            if parsed:
                known={x for x in cols.values() if x is not None}
                ignored=[clean(value) for i,value in enumerate(line) if i not in known and clean(value) and header_key(value)!='单位用量']
                results.append({'sheet':ws.title,'rows':normalize_rows(parsed, assembly),'parent':parent,'ignored_headers':ignored})
            break
    wb.close()
    if assembly and not results: raise ValueError('所选表中未找到可核对的 80 组装根和直接投入')
    if not results and mismatched_parent: raise ValueError('Excel 中的注塑料号与当前产品不一致')
    if not results: raise ValueError('未找到目标 81 料号的独立 BOM，或缺少料号、名称、单位、分子、分母列')
    if len(results)>1: raise ValueError('多个工作表匹配，请指定工作表：'+ '、'.join(x['sheet'] for x in results))
    return results[0]


def safe_filename(s):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', s).strip(' .')[:160]+'.xlsx'


def usage_instruction(row):
    return f'每 {row["denominator"]} 件产品使用 {row["numerator"]} {row["unit"]}'


def describe_change(change):
    before,after=change['before'],change['after']
    if before is None: return '新增物料'
    if after is None: return '删除物料'
    return '\n'.join(f'{FIELD_LABELS.get(key,key)}：{(before.get("linked_version") if key == "linked_version_id" else before.get(key)) or "—"} → {(after.get("linked_version") if key == "linked_version_id" else after.get(key)) or "—"}' for key in change['fields'])


def style_export_sheet(ws, widths, table_headers, title_rows, paper):
    """Keep operational documents readable on screen and in landscape printing."""
    thin=Side(style='thin',color='CCD5D8')
    merged_widths={(span.min_row,span.min_col):sum(widths[span.min_col-1:span.max_col]) for span in ws.merged_cells.ranges if span.min_row==span.max_row}
    for col,width in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(col)].width=width
    for row in ws.iter_rows():
        row_index=row[0].row
        height=22
        for cell in row:
            if cell.value is None: continue
            cell.alignment=Alignment(vertical='center',wrap_text=True)
            if isinstance(cell.value,str) and cell.value.startswith('='): cell.data_type='s'
            if row_index in title_rows: continue
            cell.font=Font(name='Microsoft YaHei',size=10,bold=row_index in table_headers,color='203442')
            cell.border=Border(left=thin,right=thin,top=thin,bottom=thin)
            if row_index in table_headers:
                cell.fill=PatternFill('solid',fgColor='E3ECEC')
            elif cell.column==1 and row_index<min(table_headers,default=999):
                cell.font=Font(name='Microsoft YaHei',size=10,bold=True,color='203442')
            text=str(cell.value)
            width=merged_widths.get((row_index,cell.column),widths[cell.column-1] if cell.column<=len(widths) else 22)
            lines=0
            for line in text.split('\n'):
                chars=sum(2 if unicodedata.east_asian_width(ch) in ('W','F') else 1 for ch in line)
                lines+=max(1,int(chars/max(width-2,5))+1)
            height=max(height,min(180,lines*14+8))
        ws.row_dimensions[row_index].height=max(ws.row_dimensions[row_index].height or 0,height)
    ws.sheet_view.showGridLines=False
    ws.freeze_panes='A2'
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_setup.orientation='landscape'
    ws.page_setup.paperSize=paper
    ws.page_setup.fitToWidth=1
    ws.page_setup.fitToHeight=0
    ws.print_options.horizontalCentered=True
    ws.print_area=f'A1:{get_column_letter(ws.max_column)}{ws.max_row}'
    ws.oddFooter.center.text='第 &P 页 / 共 &N 页'


def write_molding_formulas(ws, row, material, columns):
    if material.get('category') != '原材料' or clean(material.get('unit')).upper() != 'KG':
        return
    try:
        if Decimal(clean(material.get('denominator'))) != 1000:
            return
        cav, part, runner = (Decimal(clean(material.get(key))) for key in
                             ('cav', 'part_weight', 'runner_weight'))
        if not all(value.is_finite() for value in (cav, part, runner)):
            return
        if cav <= 0 or cav != cav.to_integral_value() or part <= 0 or runner < 0:
            return
        # Avoid silently rounding an input to zero, infinity or a different cavity count.
        for value in (cav, part, runner):
            if Decimal(str(float(value))) != value:
                return
    except (InvalidOperation, OverflowError, ValueError):
        return
    for key, value in [('cav', cav), ('part_weight', part), ('runner_weight', runner)]:
        ws[f'{columns[key]}{row}'] = float(value)
    count = f"{columns['cav']}{row}"
    shot = f"{columns['shot_weight']}{row}"
    ws[shot] = f"={columns['part_weight']}{row}*{count}+{columns['runner_weight']}{row}"
    ws[f"{columns['numerator']}{row}"] = f'={shot}/{count}*1000/1000'


def export_xlsx(p, kind, ident):
    wb=Workbook(); ws=wb.active
    table_headers=[]; titles=[]
    def title(text, width=6):
        ws.append([text]); ws.merge_cells(start_row=ws.max_row,start_column=1,end_row=ws.max_row,end_column=width)
        titles.append(ws.max_row)
        ws.cell(ws.max_row,1).font=Font(name='Microsoft YaHei',bold=True,size=15,color='FFFFFF'); ws.cell(ws.max_row,1).fill=PatternFill('solid',fgColor='243B53')
        ws.row_dimensions[ws.max_row].height=32
    def table(headers, rows):
        ws.append(headers); row=ws.max_row
        table_headers.append(row)
        for values in rows: ws.append(values)
    def metadata(values, spans):
        ws.append(values)
        for first,last in spans:
            ws.merge_cells(start_row=ws.max_row,start_column=first,end_row=ws.max_row,end_column=last)
    assembly = p.get('stage') == 'assembly'
    if kind == 'bom' and assembly:
        v = find(p['versions'], ident, '组装 BOM')
        ws.title = '组装 BOM'
        name = version_label(p,v)
        title(name, 11)
        table(['层次','物料编码','物料名称','单位','分子','分母','单位用量','类别','关联注塑版本','关联版本ID','规格'], [])
        ws.append([0,p['code'],p['name']])
        for material in v['rows']:
            ws.append([1,material['code'],material['name'],material['unit'],float(material['numerator']),
                       float(material['denominator']),0,material['category'],material.get('linked_version') or
                       ('未关联' if material['code'].startswith('81') else ''),material.get('linked_version_id',''),material['spec']])
        widths = [10,22,28,12,12,12,16,16,18,34,30]
        paper = ws.PAPERSIZE_A3
    elif kind=='bom':
        v=find(p['versions'],ident,'BOM版本'); ws.title='BOM'; title(version_label(p,v),len(FIELDS)+1)
        metadata(['项目',p['project'],None,'产品',p['name'],None,None,'注塑料号',p['code'],None,None,'模号',p['mold']],[(2,3),(5,7),(9,11),(13,15)])
        metadata(['修改人',v['author'],None,'版本日期',v['date'],None,None,'修订说明',v['note'],None,None,None,None,'保存时间',v.get('created',v['date']).replace('T',' ')],[(2,3),(5,7),(9,13),(15,18)])
        export_fields=list(FIELDS); export_fields.insert(export_fields.index('denominator')+1,'usage')
        table([FIELD_LABELS.get(k,'单位用量') for k in export_fields], [])
        for material in v['rows']:
            ws.append([float(material[k]) if k in ('numerator','denominator') else
                       0 if k == 'usage' else material.get(k,'') for k in export_fields])
        name=version_label(p,v)
        widths=[19,24,38,10,10,10,16,12,12,13,12,17,18,18,14,10,12,12,12,11,11,14,22]
        paper=ws.PAPERSIZE_A3
        ws.auto_filter.ref=f'A4:{get_column_letter(ws.max_column)}{ws.max_row}'
        ws.print_title_rows='1:4'
    elif kind=='ecn':
        e=find(p['events'],ident,'变更'); a=find(p['versions'],e['before_id']); b=find(p['versions'],e['after_id']); info=e['ecn'];ws.title='ECN';title('ECN 工程变更通知单',10)
        metadata(['项目',p['project'],None,'产品',p['name'],None,'模号',p['mold']],[(2,3),(5,6),(8,10)])
        metadata(['组装料号' if assembly else '注塑料号',p['code'],None,'原版本',a['version'],None,'新版本',b['version']],[(2,3),(5,6),(8,10)])
        metadata(['发文日期',info['issued'].get('time','') if isinstance(info['issued'],dict) else '未发放',None,'生效日期',info['effective'],None,'紧急度',info['urgency']],[(2,3),(5,6),(8,10)])
        metadata(['变更原因',info['reason']],[(2,10)])
        table(['变更类型','物料编码','变更前名称','变更前配比','变更后名称','变更后配比','规格变更','原单位','新单位','字段变更明细'],[[c['type'],c['code'],(c['before'] or {}).get('name',''),ratio(c['before']),(c['after'] or {}).get('name',''),ratio(c['after']),f"{(c['before'] or {}).get('spec','')} → {(c['after'] or {}).get('spec','')}",(c['before'] or {}).get('unit',''),(c['after'] or {}).get('unit',''),describe_change(c)] for c in e['changes']]);
        for pair in e['pairs']: ws.append(['确认替换',pair['before'],'→',pair['after']])
        title('变更评审与发放',10)
        for label,key in [('变更类别','categories'),('影响/发放部门','departments'),('应对措施','measures'),('旧料处理','old_material'),('库存处理','stock')]:
            ws.append([label,'、'.join(info[key]) if isinstance(info[key],list) else info[key]]); ws.merge_cells(start_row=ws.max_row,start_column=2,end_row=ws.max_row,end_column=10)
            ws.row_dimensions[ws.max_row].height=36
        metadata(['拟制',info['owner'],None,'审核',info['reviewer'],None,'批准',info['approver']],[(2,3),(5,6),(8,10)])
        metadata(['会签/接收记录',info['received'].get('actor','') if isinstance(info['received'],dict) else '',None,'确认日期',info['received'].get('time','') if isinstance(info['received'],dict) else ''],[(2,3),(5,10)])
        sop = next((s for s in p['sops'] if s['id'] == e.get('sop_id')), None)
        metadata(['关联 BOM', b['version'], '关联 SOP', sop['version'] if sop else '待关联'], [(4,10)])
        rows = []
        legacy = info.get('verified')
        if legacy:
            old = legacy if isinstance(legacy, dict) else {'note': str(legacy)}
            rows.append(['旧记录未分级', old.get('actor',''), old.get('time',''), old.get('note','')])
        for record in info.get('verification_rounds', []):
            rows.append(['通过' if record['result'] == 'pass' else '未通过', record['actor'], record['time'], record['note']])
        table(['现场核验结果','确认人','时间','说明'], [])
        ws.merge_cells(start_row=ws.max_row, start_column=4, end_row=ws.max_row, end_column=10)
        for values in rows:
            metadata(values, [(4,10)])
        name=f'ECN_{p["project"]}_{p["name"]}_{b["version"]}_{b["date"]}'
        widths=[16,22,19,15,19,15,40,10,10,33]
        paper=ws.PAPERSIZE_A3
    elif kind=='sop':
        s=find(p['sops'],ident,'SOP');v=find(p['versions'],s['bom_id']); ws.title='SOP';title(s['title'],6)
        ws.append(['文件编码',s['document_code'],'版本',s['version'],'生效日期',s['date']]);ws.append(['项目',p['project'],'客户',s['customer'],'工艺段','组装' if assembly else '注塑']);ws.append(['工序名称',s['process'],'作业人数',s['people'],'环保要求',s['eco']]);
        table(['序号','操作步骤','示意图','注意事项'],[])
        ws.merge_cells(start_row=ws.max_row,start_column=4,end_row=ws.max_row,end_column=6)
        for i,step in enumerate(s['steps'],1):
            ws.append([i,step['text'],'',s['notes'] if i==1 else '']); r=ws.max_row
            ws.merge_cells(start_row=r,start_column=4,end_row=r,end_column=6)
            if step['image']:
                img=ExcelImage(io.BytesIO(base64.b64decode(step['image'].split(',',1)[1]))); scale=min(280/img.width,180/img.height,1);img.width=int(img.width*scale);img.height=int(img.height*scale);ws.add_image(img,f'C{r}');ws.row_dimensions[r].height=max(60,img.height*.8)
            else: ws.row_dimensions[r].height=42
        title('工艺参数与物料 / 辅料',6)
        metadata(['工艺参数',s['parameters']],[(2,6)]);table(['料号','物料/辅料名称','规格/型号','用量（分子/分母）','单位','作业用量说明'],[[r['code'],r['name'],r['spec'],ratio(r),r['unit'],usage_instruction(r)] for r in v['rows'] if r['code'] in s['materials']]);metadata(['工具/设备/工装治具',s['tools']],[(2,6)])
        title('变更履历与签核',6)
        table(['版本','修订内容','修订人','修订时间','关联 BOM'],[[x['version'],x['note'],x['author'],x['date'],find(p['versions'],x['bom_id'])['version']] for x in p['sops'][:p['sops'].index(s)+1]]);ws.append(['制订',s['author'],'审核',s['reviewer'],'核准',s['approver']]);name=f'SOP_{p["project"]}_{p["name"]}_{s["version"]}_{s["date"]}'
        widths=[24,42,46,29,12,35]
        paper=ws.PAPERSIZE_A3
    else: raise ValueError('未知导出类型')
    for row in ws.iter_rows():
        for cell in row:
            if cell.data_type == 'f':
                cell.data_type = 's'
    style_export_sheet(ws,widths,table_headers,titles,paper)
    if kind == 'ecn':
        # Merged ranges were created before styling. Serialize the perimeter on the edge cells too.
        edge = Side(style='thin', color='CCD5D8')
        for span in ws.merged_cells.ranges:
            ws.cell(span.min_row, span.min_col).border = Border(left=edge, right=edge, top=edge, bottom=edge)
            span.format()
    if kind == 'bom' and assembly:
        for row in range(4, ws.max_row+1):
            ws[f'G{row}'] = f'=E{row}/F{row}'
    elif kind == 'bom':
        # Only application-owned cells receive formulas, after text sanitization.
        columns = {key: get_column_letter(i) for i, key in enumerate(export_fields, 1)}
        numerator = columns['numerator']
        denominator = get_column_letter(export_fields.index('denominator') + 1)
        usage = export_fields.index('usage') + 1
        for row, material in enumerate(v['rows'], 5):
            write_molding_formulas(ws, row, material, columns)
            ws.cell(row, usage).value = f'={numerator}{row}/{denominator}{row}'
        wb.calculation.calcMode = 'auto'
    buffer=io.BytesIO();wb.save(buffer);return safe_filename(name),buffer.getvalue()


def ratio(row):
    return f'{row["numerator"]}/{row["denominator"]}' if row else '—'


class DeepSeekError(Exception):
    def __init__(self, code, description, retryable=False):
        super().__init__(description)
        self.code=code
        self.retryable=retryable


def deepseek_error(exc):
    """Classify failures without logging credentials, prompts or raw response bodies."""
    if isinstance(exc,DeepSeekError): return exc
    if isinstance(exc,urllib.error.HTTPError):
        status=exc.code
        messages={400:'请求格式不正确',401:'API Key 无效',402:'API 余额不足',403:'没有访问权限',404:'接口或模型不存在',408:'请求超时',422:'请求参数不正确',429:'请求过多，服务限流',500:'DeepSeek 服务内部错误',502:'网关连接异常',503:'DeepSeek 服务繁忙',504:'网关超时'}
        return DeepSeekError(f'HTTP {status}',messages.get(status,'DeepSeek 请求失败'),status in (408,429,500,502,503,504))
    cause=exc.reason if isinstance(exc,urllib.error.URLError) else exc
    if isinstance(cause,ssl.SSLCertVerificationError): return DeepSeekError('TLS_CERT','HTTPS 证书验证失败，请检查网络或代理')
    if isinstance(cause,ssl.SSLEOFError): return DeepSeekError('TLS_EOF','HTTPS 连接被提前关闭，请检查网络或代理',True)
    if isinstance(cause,ssl.SSLError): return DeepSeekError('TLS_ERROR','HTTPS 连接异常，请检查网络或代理',True)
    if isinstance(cause,(TimeoutError,socket.timeout)): return DeepSeekError('TIMEOUT','请求等待超时',True)
    if isinstance(cause,socket.gaierror): return DeepSeekError('DNS','无法解析 DeepSeek 域名',True)
    if isinstance(exc,(urllib.error.URLError,ConnectionError,OSError,http.client.HTTPException)): return DeepSeekError('NETWORK','连接 DeepSeek 失败，请检查网络或代理',True)
    if isinstance(exc,(json.JSONDecodeError,UnicodeError,KeyError,TypeError,IndexError,ValueError)): return DeepSeekError('INVALID_RESPONSE','DeepSeek 返回了不完整或无法读取的响应',True)
    return DeepSeekError('UNKNOWN','DeepSeek 请求异常')


def deepseek_completion(body, key, attempts=3, timeout=25):
    """Bounded retries for transient failures; never bypass HTTPS verification."""
    req=urllib.request.Request('https://api.deepseek.com/chat/completions',json.dumps(body,ensure_ascii=False).encode('utf-8'),{'Authorization':'Bearer '+key,'Content-Type':'application/json','Accept':'application/json','Connection':'close'})
    for attempt in range(1,attempts+1):
        begin=time.monotonic()
        try:
            with urllib.request.urlopen(req,timeout=timeout) as response:
                result=json.load(response)
            choice=result['choices'][0]
            finish=choice.get('finish_reason')
            if finish=='content_filter': raise DeepSeekError('CONTENT_FILTER','回复受内容过滤限制，请检查提交内容')
            if finish in ('insufficient_system_resource','aborted'): raise DeepSeekError(finish.upper(),'生成过程被服务中断',True)
            if finish=='length': raise DeepSeekError('OUTPUT_LENGTH','AI 回复超过输出长度，建议减少输入内容')
            content=choice['message']['content']
            if not isinstance(content,str) or not content.strip(): raise DeepSeekError('EMPTY_RESPONSE','DeepSeek 返回空回复',True)
            if attempt>1: AI_LOG.info('DeepSeek succeeded attempt=%s elapsed=%.2fs',attempt,time.monotonic()-begin)
            return content.strip()
        except (DeepSeekError,urllib.error.URLError,KeyError,IndexError,TypeError,ValueError,UnicodeError,TimeoutError,OSError,http.client.HTTPException) as exc:
            error=deepseek_error(exc)
            AI_LOG.warning('DeepSeek attempt=%s/%s code=%s elapsed=%.2fs retryable=%s',attempt,attempts,error.code,time.monotonic()-begin,error.retryable)
            if not error.retryable or attempt==attempts:
                retry_note=f'；已尝试 {attempt} 次' if error.retryable else ''
                raise ValueError(f'DeepSeek：{error}（{error.code}{retry_note}），仍可手工编辑 ECN 和 SOP') from None
            time.sleep(min(2**(attempt-1),4))


class Handler(BaseHTTPRequestHandler):
    def reply(self,data,status=200):
        raw=json.dumps(data,ensure_ascii=False).encode();self.send_response(status);self.send_header('Content-Type','application/json; charset=utf-8');self.send_header('Content-Length',str(len(raw)));self.send_header('Cache-Control','no-store');self.end_headers();self.wfile.write(raw)
    def allowed(self):
        host=self.headers.get('Host','').split(':')[0];origin=self.headers.get('Origin','')
        return host in ('127.0.0.1','localhost') and (not origin or urllib.parse.urlsplit(origin).hostname in ('127.0.0.1','localhost'))
    def do_GET(self):
        try:
            if not self.allowed(): return self.reply({'error':'仅允许本机访问'},403)
            path=urllib.parse.urlsplit(self.path).path
            if path=='/api/state': return self.reply(self.server.store.read())
            if path.startswith('/api/export/'):
                _,_,_,pid,kind,ident=path.split('/');p=find(self.server.store.read()['products'],pid);name,raw=export_xlsx(p,kind,ident);self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition',"attachment; filename*=UTF-8''"+urllib.parse.quote(name));self.send_header('Content-Length',str(len(raw)));self.end_headers();return self.wfile.write(raw)
            if path=='/':
                raw=(ROOT/'index.html').read_bytes();self.send_response(200);self.send_header('Content-Type','text/html; charset=utf-8');self.send_header('Content-Length',str(len(raw)));self.send_header('Cache-Control','no-store');self.end_headers();return self.wfile.write(raw)
            self.reply({'error':'未找到'},404)
        except ValueError as exc:self.reply({'error':str(exc)},400)
        except Exception:self.reply({'error':'读取失败，请检查数据'},500)
    def do_POST(self):
        try:
            if not self.allowed(): return self.reply({'error':'仅允许本机访问'},403)
            if self.headers.get('Content-Type','').split(';')[0]!='application/json': return self.reply({'error':'需要 JSON 数据'},415)
            length=int(self.headers.get('Content-Length','0'))
            if length<1 or length>MAX_BODY: raise ValueError('请求为空或超过 32 MB')
            args=json.loads(self.rfile.read(length));route=urllib.parse.urlsplit(self.path).path
            if not re.fullmatch(r'/api/[a-z_]+', route): return self.reply({'error':'未知路径'},404)
            action=route[5:]
            if action=='import':
                p=find(self.server.store.read()['products'],args.get('product'))
                base=p['versions'][-1]['id'] if p['versions'] else ''
                if args.get('base',base)!=base: raise ValueError('当前 BOM 已变化，请重新导入')
                result=import_bom(base64.b64decode(args['file']),p['code'],args.get('sheet'),p.get('stage') == 'assembly')
                flat=not result['parent'].get('code')
                result.update(flat=flat,context=import_context(p['id'],base,result['sheet'],flat))
                return self.reply(result)
            if action=='preview_import':
                p=find(self.server.store.read()['products'],args.get('product'))
                return self.reply(preview_import(p,args))
            if action=='ai':
                return self.reply({'error':'本地交付版本已关闭外部 AI 请求'},403)
            if action not in ('product','save_bom','save_ecn','status','save_sop'): return self.reply({'error':'未知操作'},404)
            self.reply(self.server.store.change(action,args))
        except (ValueError,KeyError,TypeError,InvalidOperation,base64.binascii.Error) as exc:self.reply({'error':str(exc) if isinstance(exc,ValueError) else '输入格式无效'},400)
        except Exception:self.reply({'error':'操作失败，请核对文件格式或输入'},500)


class LocalStudioServer(ThreadingHTTPServer):
    allow_reuse_address = False
    allow_reuse_port = False

    def server_bind(self):
        import socket
        if hasattr(socket, 'SO_EXCLUSIVEADDRUSE'):
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


def run(port=8765, path=DB):
    try:
        server = LocalStudioServer(('127.0.0.1', port), Handler)
    except OSError as exc:
        raise SystemExit(f'Cannot bind localhost port {port}: {exc}. Choose another -Port.') from exc
    server.store = Store(path)
    print(f'AI Product Studio: http://127.0.0.1:{port}',flush=True);server.serve_forever()


if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument('--port', type=int, default=int(os.environ.get('STUDIO_PORT', '8765')))
    parser.add_argument('--database', type=Path, default=DB)
    options = parser.parse_args()
    try:
        run(options.port, options.database.resolve())
    except KeyboardInterrupt:
        pass
