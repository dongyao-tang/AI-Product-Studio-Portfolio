"""Independent acceptance of the three synthetic changes in ACCEPTANCE.md.

Run with Python from this directory. Uses a disposable SQLite file and an
ephemeral loopback port; never touches data/studio.sqlite3.
"""

import base64
import copy
import io
import json
import shutil
import socket
import subprocess
import sys
import time
from unittest.mock import patch
import tempfile
import threading
import urllib.error
import urllib.parse
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

from openpyxl import Workbook, load_workbook
from PIL import Image

from app import Handler, Store, diff_rows


class QuietHandler(Handler):
    def log_message(self, *_args):
        pass


class Acceptance:
    def __init__(self, db_path):
        self.db_path = db_path
        self.server = ThreadingHTTPServer(('127.0.0.1', 0), QuietHandler)
        self.server.store = Store(db_path)
        self.worker = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.worker.start()
        self.url = f'http://127.0.0.1:{self.server.server_address[1]}'
        self.failed = []
        self.passed = 0

    def close(self):
        self.server.shutdown()
        self.worker.join(timeout=5)
        self.server.server_close()

    def check(self, ok, description):
        print(f'{"PASS" if ok else "FAIL"} {description}', flush=True)
        if ok:
            self.passed += 1
        else:
            self.failed.append(description)

    def request(self, path, args=None):
        data = None if args is None else json.dumps(args, ensure_ascii=False).encode('utf-8')
        req = urllib.request.Request(self.url + path, data, {'Content-Type': 'application/json'})
        try:
            with urllib.request.urlopen(req, timeout=100) as response:
                return response.status, response.headers, response.read()
        except urllib.error.HTTPError as e:
            return e.code, e.headers, e.read()

    def post(self, action, args, expected=200):
        status, _, raw = self.request('/api/' + action, args)
        result = json.loads(raw)
        if status != expected:
            raise AssertionError(f'{action}: HTTP {status} expected {expected}; {result.get("error", "")}')
        return result

    def state(self):
        status, _, raw = self.request('/api/state')
        assert status == 200
        return json.loads(raw)

    def product(self, pid):
        return next(x for x in self.state()['products'] if x['id'] == pid)

    def export(self, pid, kind, ident):
        status, headers, raw = self.request(f'/api/export/{pid}/{kind}/{ident}')
        if status != 200:
            raise AssertionError(f'{kind} export HTTP {status}: {raw.decode()}')
        filename = urllib.parse.unquote(headers['Content-Disposition'].split("''", 1)[1])
        wb = load_workbook(io.BytesIO(raw), data_only=True)
        sheet = wb.active
        rows = list(sheet.values)
        picture_count = len(sheet._images)
        wb.close()
        return filename, rows, picture_count

    def status(self, event, status, expected=200, result="pass"):
        return self.post('status', {'product': self.pid, 'event': event['id'], 'status': status, 'result': result,
                                   'actor': 'QA 工程师', 'note': '虚构场景确认'}, expected)

    @staticmethod
    def row(code, name, category, n, d, unit='PCS', spec='虚构规格'):
        return dict(code=code, name=name, category=category, numerator=str(n), denominator=str(d), unit=unit, spec=spec)

    @staticmethod
    def image_url(color):
        content = io.BytesIO()
        Image.new('RGB', (48, 32), color).save(content, format='PNG')
        return 'data:image/png;base64,' + base64.b64encode(content.getvalue()).decode()

    def save_sop(self, version, base, codes, steps, reviewed=(), expected=200):
        return self.post('save_sop', {'product': self.pid, 'bom_id': version['id'], 'base': base,
                                     'document_code': 'QA-SOP-01', 'title': '注塑测试外壳 SOP',
                                     'date': version['date'], 'author': 'QA 工程师', 'note': version['note'],
                                     'materials': codes, 'steps': steps, 'reviewed_events': list(reviewed)}, expected)

    def save_bom(self, rows, note, date, base='', pairs=(), expected=200):
        return self.post('save_bom', {'product': self.pid, 'base': base, 'rows': rows, 'note': note,
                                     'date': date, 'author': 'QA 工程师', 'pairs': list(pairs)}, expected)

    def setup(self):
        print('\n=== 初始化 / Excel 导入 ===')
        http, _, html = self.request('/')
        self.check(http == 200 and 'AI Product Studio'.encode() in html, '独立测试 HTTP 首页可访问')
        p = self.post('product', {'code': '81.QA001', 'project': 'QA', 'name': '注塑测试外壳',
                                  'mold': 'QA-M01', 'references': '80.QA100\n80.QA200'})
        self.pid = p['id']
        rows = [self.row('11.QA01', '塑胶原料', '原材料', 9, 1000, 'KG'),
                self.row('16.QA01', '演示周转箱', '包材', 1, 137),
                self.row('16.QA02', '演示缓冲垫 A', '辅料', 137, 137),
                self.row('16.QA03', '演示隔片', '包材', 7, 137)]
        # A single fixture includes reference-only and expanded child blocks, plus a
        # second parent with the shared packaging item and a different per-product ratio.
        wb = Workbook(); ws = wb.active
        ws.append(['层次', '物料编码', '物料名称', '类别', '分子', '分母', '单位', '物料规格'])
        ws.append([0, '80.QA100', '虚构成品', '', '', '', '', ''])
        ws.append([1, '81.QA001', '引用记录', '', '', '', '', ''])
        ws.append([1, '81.QA002', '另一个注塑件', '', '', '', '', ''])
        ws.append([2, '16.QA01', '演示周转箱', '包材', 2, 59, 'PCS', '虚构规格'])
        ws.append([1, '81.QA001', '独立注塑件', '', '', '', '', ''])
        for r in rows:
            ws.append([2, r['code'], r['name'], r['category'], r['numerator'], r['denominator'], r['unit'], r['spec']])
        fixture = io.BytesIO(); wb.save(fixture); wb.close()
        imported = self.post('import', {'product': self.pid, 'file': base64.b64encode(fixture.getvalue()).decode()})
        self.check([x['code'] for x in imported['rows']] == [x['code'] for x in rows], '仅导入目标 81 料号的展开子项')
        self.v0 = self.save_bom(imported['rows'], '初始BOM', '2026-11-30')
        self.s0 = self.save_sop(self.v0, None, ['16.QA01', '16.QA02', '16.QA03'],
                               [{'text': '每箱 137 件，使用演示缓冲垫 A', 'image': self.image_url('white')}])
        other = self.post('product', {'code': '81.QA002', 'project': 'QA', 'name': '另一个注塑件', 'references': ''})
        self.other_id = other['id']
        self.post('save_bom', {'product': self.other_id, 'rows': [self.row('16.QA01', '演示周转箱', '包材', 2, 59)],
                              'note': '初始BOM', 'date': '2026-11-30', 'author': 'QA 工程师'})
        self.other = self.product(self.other_id)
        self.saved_bom = [copy.deepcopy(self.v0)]
        self.saved_sop = [copy.deepcopy(self.s0)]
        self.saved_exports = {}
        self.saved_exports[('bom', self.v0['id'])] = self.export(self.pid, 'bom', self.v0['id'])
        self.saved_exports[('sop', self.s0['id'])] = self.export(self.pid, 'sop', self.s0['id'])

    def ai(self, event, expected_tokens):
        before = self.state()
        with patch('app.deepseek_completion', side_effect=AssertionError('external call')) as model:
            status, _, _ = self.request('/api/ai', {'product': self.pid, 'event': event['id']})
            model.assert_not_called()
        self.check(status == 403, 'External AI blocked')
        self.check(self.state() == before, 'AI 请求没有改动已保存数据')

    def audit_history(self):
        p = self.product(self.pid)
        self.check(p['versions'][:len(self.saved_bom)] == self.saved_bom, '已保存的 BOM 版本逐字段保持不变')
        self.check(p['sops'][:len(self.saved_sop)] == self.saved_sop, '已保存的 SOP 版本逐字段保持不变')
        self.check(p['references'] == ['80.QA100', '80.QA200'] and self.product(self.other_id) == self.other,
                   '两个成品引用关系保留，另一独立产品料号、数量及所有记录保持不变')
        all_same = all(self.export(self.pid, kind, ident) == snapshot for (kind, ident), snapshot in self.saved_exports.items())
        self.check(all_same, '每一旧 BOM/SOP 再导出，文件名、表格值、图片数量与原始快照一致')

    def closure(self, version, event, codes, steps):
        self.check(event['ecn']['departments'] == ['注塑部'] and event['sop_status'] == '待复核', 'ECN 默认仅发放注塑部；SOP 待复核')
        self.check(not event['ecn']['issued'] and not event['ecn']['received'] and not event['ecn']['verified'], '新事件三个落实节点均未误设为完成')
        self.check(self.product(self.pid)['sops'][-1] == self.saved_sop[-1], 'BOM 保存后旧 SOP 仍为原版本')
        filename, rows, _ = self.export(self.pid, 'bom', version['id'])
        expected_summary={'A1':'基于 A0 修改包材用量','A2':'基于 A1 替换包材','A3':'基于 A2 新增包材'}[version['version']]
        label = f'{version["version"]}：QA 注塑测试外壳 {expected_summary} {version["date"].replace("-", "")}'
        self.check(rows[0][0] == label and version['date'].replace('-', '') in filename and 'QA 工程师' in rows[2] and version['note'] in rows[2] and version['created'].replace('T',' ') in rows[2], '新 BOM 自动摘要标题、人工说明、保存时间、日期、导出文件名与人员完整')
        self.saved_exports[('bom', version['id'])] = (filename, rows, 0)
        self.saved_bom.append(copy.deepcopy(version))
        _, ec_rows, _ = self.export(self.pid, 'ecn', event['id'])
        self.check('未发放' in ec_rows[3] and self.product(self.pid)['events'][-1]['ecn']['issued'] == '', 'ECN 草稿导出不等于发放')
        self.status(event, 'received', 400); self.status(event, 'verified', 400)
        self.check(True, '未发放时，接收和现场核验请求均被 HTTP 400 拒绝')
        self.post('save_ecn', {'product': self.pid, 'event': event['id'], 'reason': version['note'],
                               'effective': version['date'], 'urgency': '自然切换', 'categories': ['包装变更'],
                               'departments': ['注塑部'], 'measures': '虚构措施：更新 SOP 并现场验证',
                               'old_material': '虚构处理', 'stock': '虚构库存', 'owner': 'QA 工程师'})
        self.status(event, 'issued'); self.status(event, 'verified', 400)
        self.check(True, '已发放但未接收且 SOP 未确认，现场验证仍被拒绝')
        self.status(event, 'received'); self.status(event, 'verified', 400)
        self.check(True, '已接收但 SOP 未确认，现场验证仍被拒绝')
        locked = self.post('save_ecn', {'product': self.pid, 'event': event['id'], 'reason': '试图覆盖已发放内容'}, 400)
        self.check('已发放' in locked.get('error', ''), 'ECN 发放后禁止覆盖原记录')
        final = self.save_sop(version, self.saved_sop[-1]['id'], codes, steps, [event['id']])
        self.check(final['bom_id'] == version['id'] and final['materials'] == codes, '新 SOP 精确关联当前 BOM 并保留选择的作业物料')
        _, sop_rows, image_count = self.export(self.pid, 'sop', final['id'])
        row_by_code = {r['code']:r for r in version['rows']}
        material_ok = all(any(row[0] == code and row[3] == f'{row_by_code[code]["numerator"]}/{row_by_code[code]["denominator"]}' and row[4] == row_by_code[code]['unit'] for row in sop_rows) for code in codes)
        self.check(material_ok and image_count == sum(bool(x['image']) for x in steps), 'SOP Excel 各作业料号、精确配比、单位和图片数正确')
        self.saved_exports[('sop', final['id'])] = self.export(self.pid, 'sop', final['id'])
        self.saved_sop.append(copy.deepcopy(final))
        current = self.product(self.pid)['events'][-1]
        self.check(current['sop_status'] == '已更新' and current['sop_id'] == final['id'], '人工确认后关联变更才进入 SOP 已更新')
        self.check(not current['ecn']['verified'], 'SOP 已更新仍不等于现场验证')
        if getattr(self, 'legacy_fixture', False):
            # Recreate the stored shape from before graded verification, in this test DB only.
            with self.server.store.connect() as conn:
                state = json.loads(conn.execute('SELECT data FROM studio WHERE id=1').fetchone()[0])
                fixture = next(p for p in state['products'] if p['id'] == self.pid)['events'][-1]
                fixture['ecn']['verified'] = {'actor':'QA legacy','time':'2026-01-01','note':'=QA'}
                conn.execute('UPDATE studio SET data=? WHERE id=1', (json.dumps(state),))
            _, legacy_rows, _ = self.export(self.pid, 'ecn', event['id'])
            self.check(any(tuple(r[:4]) == ('旧记录未分级','QA legacy','2026-01-01','=QA') for r in legacy_rows), '旧核验只读导出，保留原文字')
            before = self.state()
            status, _, _ = self.request('/api/archive/status', {'product':self.pid, 'event':event['id'], 'status':'verified', 'actor':'QA', 'result':'pass', 'note':'fixture'})
            self.check(status == 404 and self.state() == before, '非业务状态路径不写入')
            self.status(event, 'verified', 400, result='')
            self.check(before == self.state(), '缺少结果不改历史')
        self.status(event, 'verified', result='fail')
        pending = self.product(self.pid)['events'][-1]['ecn']['verification_rounds']
        self.check([r['result'] for r in pending] == ['fail'], '首次未通过，仍待复验')
        self.status(event, 'verified')
        self.status(event, 'verified', 400, result='fail')
        final_event = self.product(self.pid)['events'][-1]
        all_records = all(final_event['ecn'][key].get('actor') == 'QA 工程师' and final_event['ecn'][key].get('time') and final_event['ecn'][key].get('note') for key in ('issued','received'))
        self.check(all_records and [r['result'] for r in final_event['ecn']['verification_rounds']] == ['fail','pass'] and all(r['actor'] and r['time'] and r['note'] for r in final_event['ecn']['verification_rounds']), '发放、接收、现场核验分别保留人、时间及结果')
        _, rows, _ = self.export(self.pid, 'ecn', event['id'])
        for label, record in zip(('未通过','通过'), final_event['ecn']['verification_rounds']):
            self.check(any(tuple(r[:4]) == (label, record['actor'], record['time'], record['note']) for r in rows), 'ECN 核验实值 ' + label)
        if getattr(self, 'legacy_fixture', False):
            self.check(final_event['ecn']['verified'] == fixture['ecn']['verified'], '补录后保留旧记录')
        self.check(any('关联 SOP' in row and final['version'] in row for row in rows), 'ECN 关联 SOP 版本')
        self.audit_history()

    def run(self, carton_only=False):
        self.legacy_fixture = carton_only
        self.setup()
        print('\n=== QA-01 数量调整 A0→A1 ===')
        rows = copy.deepcopy(self.v0['rows']); rows[1]['denominator'] = '0'
        before = self.state(); err = self.save_bom(rows, '无效数据', '2026-12-01', self.v0['id'], expected=400)
        self.check('分母' in err['error'] and self.state() == before, '错误分母 0 被拒且数据库无新增数据')
        rows[1]['denominator'] = '83'
        v1 = self.save_bom(rows, '装箱数量调整', '2026-12-01', self.v0['id'])
        e1 = self.product(self.pid)['events'][-1]
        self.check(v1['version'] == 'A1' and e1['before_id'] == self.v0['id'] and e1['after_id'] == v1['id'] and len(e1['changes']) == 1, 'A1 版本及来源明确，差异仅一条')
        c = e1['changes'][0]
        self.check(c['type'] == '修改' and c['code'] == '16.QA01' and c['fields'] == ['denominator'] and c['before']['denominator'] == '137' and c['after']['denominator'] == '83', '同演示周转箱料号分母准确识别为 137→83')
        _, e_rows, _ = self.export(self.pid, 'ecn', e1['id'])
        self.check(any('A0' in row and 'A1' in row for row in e_rows) and any(row[1] == '16.QA01' and row[3] == '1/137' and row[5] == '1/83' for row in e_rows), 'ECN Excel 含前后版本及演示周转箱配比')
        err = self.save_bom(rows, '过期编辑', '2026-12-01', self.v0['id'], expected=400)
        self.check('当前 BOM 已变化' in err['error'], '过期编辑版本被拒绝')
        self.ai(e1, ['137', '83'])
        self.closure(v1, e1, ['16.QA01','16.QA02','16.QA03'], [{'text':'每箱 83 件，使用演示缓冲垫 A','image':self.image_url('blue')}])

        if carton_only:
            return len(self.failed)

        print('\n=== QA-02 演示缓冲垫替换 A1→A2 ===')
        rows2 = copy.deepcopy(v1['rows']); rows2[2] = self.row('16.QA04','演示缓冲垫 B','辅料',137,137,spec='虚构新规格 B')
        before = self.state()
        self.save_bom(rows2, '演示缓冲垫替换', '2026-12-02', v1['id'], [{'before':'16.QA01','after':'16.QA04'}], expected=400)
        self.check(self.state() == before, '错误替换配对被拒且数据不变')
        # Verify raw difference classification before persisting the human-approved pairing.
        raw_diff = diff_rows(v1['rows'], rows2)
        self.check({(x['type'],x['code']) for x in raw_diff} == {('删除','16.QA02'),('新增','16.QA04')}, '替换前只识别删除/新增，不自动推断')
        pairs = [{'before':'16.QA02','after':'16.QA04'}]
        v2 = self.save_bom(rows2, '演示缓冲垫替换', '2026-12-02', v1['id'], pairs)
        e2 = self.product(self.pid)['events'][-1]
        self.check(v2['version']=='A2' and e2['pairs']==pairs and {(x['type'],x['code']) for x in e2['changes']} == {('删除','16.QA02'),('新增','16.QA04')}, 'A2 只保留本次两条差异及人工确认配对')
        _, e_rows, _ = self.export(self.pid, 'ecn', e2['id'])
        self.check(any(row[:4] == ('确认替换','16.QA02','→','16.QA04') for row in e_rows) and any('A1' in row and 'A2' in row for row in e_rows), 'ECN 导出保留 A1→A2 来源与明确的替换记录')
        before = self.state()
        self.save_sop(v2, self.saved_sop[-1]['id'], ['16.QA01','16.QA02','16.QA03'], [{'text':'虚构旧料使用','image':''}], [e2['id']], expected=400)
        self.check(self.state() == before, '新 SOP 不能继续选择被删除的旧料号')
        self.ai(e2, ['演示缓冲垫','B'])
        self.closure(v2, e2, ['16.QA01','16.QA04','16.QA03'], [{'text':'每箱 83 件，使用演示缓冲垫 B','image':self.image_url('green')}])

        print('\n=== QA-03 新增演示防尘套 A2→A3 ===')
        rows3 = copy.deepcopy(v2['rows']); rows3.append(self.row('16.QA05','演示防尘套','辅料',1,83))
        v3 = self.save_bom(rows3, '新增演示防尘套', '2026-12-03', v2['id'])
        e3 = self.product(self.pid)['events'][-1]
        self.check(v3['version'] == 'A3' and len(e3['changes']) == 1 and e3['changes'][0]['type'] == '新增' and e3['changes'][0]['code']=='16.QA05', '新增辅料只产生一条 ECN 差异，无历史变更误报')
        self.ai(e3, ['演示防尘套'])
        self.closure(v3, e3, ['16.QA01','16.QA04','16.QA03','16.QA05'], [{'text':'每箱 83 件，使用演示缓冲垫 B','image':self.image_url('green')},{'text':'每箱装入一个演示防尘套','image':self.image_url('yellow')}])
        after = self.product(self.pid)
        self.check([v['version'] for v in after['versions']] == ['A0','A1','A2','A3'] and [s['version'] for s in after['sops']] == ['A0','A1','A2','A3'], 'BOM 与 SOP 各自保留四个版本')
        cumulative = diff_rows(after['versions'][0]['rows'], after['versions'][-1]['rows'])
        self.check({(x['type'],x['code']) for x in cumulative} == {('修改','16.QA01'),('删除','16.QA02'),('新增','16.QA04'),('新增','16.QA05')}, 'A0→A3 累计差异精确包含 4 条：修改、删除与两条新增')
        print('  累计差异:', [(x['type'],x['code']) for x in cumulative])
        self.check(Store(self.db_path).read() == self.state(), '重新打开独立 SQLite 数据库后所有版本及状态完整持久化')
        self.ai(e3, [])
        print('\n=== 结果 ===')
        print(f'通过 {self.passed} 项，失败 {len(self.failed)} 项；独立库内 A0–A3，ECN 三条均现场确认。')
        if self.failed:
            print('失败项目：', '; '.join(self.failed))
        return len(self.failed)


def verify_restore(directory, original, expected):
    # Caller has already stopped the fixture server and closed its connections.
    backup = directory / 'backup.sqlite3'
    restored = directory / 'restore' / 'studio.sqlite3'
    shutil.copy2(original, backup)
    restored.parent.mkdir()
    shutil.copy2(backup, restored)
    with socket.socket() as probe:
        probe.bind(('127.0.0.1', 0))
        port = probe.getsockname()[1]
    project = directory / 'studio'
    project.mkdir()
    for filename in ('app.py', 'index.html', 'Start-Studio.ps1'):
        shutil.copy2(Path(__file__).with_name(filename), project / filename)
    venv = project / '.venv'
    subprocess.run([sys.executable, '-m', 'venv', '--without-pip', str(venv)], check=True)
    launcher = ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
                str(project / 'Start-Studio.ps1'),
                '-Port', str(port), '-Database']
    missing = subprocess.run(launcher + [str(directory / 'missing.sqlite3')], capture_output=True, timeout=15)
    assert missing.returncode and b'Install dependencies' in missing.stdout + missing.stderr
    assert not (directory / 'missing.sqlite3').exists()
    # Use the same interpreter that ran the suite; a nested venv cannot
    # inherit packages installed only in the parent venv.
    launcher[-1:] = ['-Python', sys.executable, '-Database']
    process = subprocess.Popen(launcher + [str(restored)], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    try:
        for attempt in range(80):
            if process.poll() is not None:
                raise RuntimeError(process.stdout.read())
            try:
                with urllib.request.urlopen(f'http://127.0.0.1:{port}/api/state', timeout=2) as response:
                    assert json.load(response) == expected
                break
            except urllib.error.URLError:
                time.sleep(.1)
        else:
            raise RuntimeError('Restore startup timeout')
        collision = directory / 'collision.sqlite3'
        conflict = subprocess.Popen(launcher + [str(collision)], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        try:
            output, _ = conflict.communicate(timeout=15)
        finally:
            if conflict.poll() is None:
                subprocess.run(['taskkill','/PID',str(conflict.pid),'/T','/F'], check=True, capture_output=True)
                conflict.communicate(timeout=10)
        assert conflict.returncode and b'Cannot bind' in output
        assert not collision.exists() and process.poll() is None
        print('PASS restored HTTP state and occupied port rejection')
    finally:
        if process.poll() is None:
            subprocess.run(['taskkill','/PID',str(process.pid),'/T','/F'], check=True, capture_output=True)
        process.wait(timeout=10)
        process.stdout.close()


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(prefix='studio-acceptance-', dir=Path(__file__).resolve().parent) as temp:
        suite = Acceptance(Path(temp) / 'acceptance.sqlite3')
        try:
            result = suite.run('--carton' in sys.argv)
            expected = suite.state()
        finally:
            suite.close()
        if not result and '--restore' in sys.argv:
            verify_restore(Path(temp), suite.db_path, expected)
        raise SystemExit(1 if result else 0)
