import base64
import copy
import io
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook
from PIL import Image

from app import import_context, preview_import, Store, FIELDS, diff_rows, export_xlsx, import_bom, version_label


class WorkflowTest(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.path=Path(self.tmp.name)/'test.sqlite3'
        self.store=Store(self.path)
        self.p=self.store.read()['products'][0]
        self.pid=self.p['id']
        self.v0=self.p['versions'][0]

    def tearDown(self): self.tmp.cleanup()

    def product(self): return next(p for p in self.store.read()['products'] if p['id']==self.pid)

    def change(self, action, **kwargs): return self.store.change(action, {'product':self.pid,**kwargs})

    def edit(self, rows=None, base=None, **kwargs):
        if rows is None:
            rows=copy.deepcopy(self.v0['rows']); rows[1]['denominator']='83'
        return self.change('save_bom',base=base or self.v0['id'],rows=rows,note='包装调整',date='2026-12-03',author='测试工程师',**kwargs)

    def test_optional_local_header_mapping(self):
        from unittest.mock import patch
        import json
        book=Workbook()
        sheet=book.active
        sheet.append(['料号','名称','单位','分子','分母','QA-FIRST','QA-SECOND'])
        sheet.append(['16.QA','Sample','PCS',1,1,'A','B'])
        output=io.BytesIO()
        book.save(output)
        def mapped():
            row=import_bom(output.getvalue(),self.p['code'])['rows'][0]
            return row['customer_code'],row['alt_customer_code']
        with patch('app.ROOT',Path(self.tmp.name)):
            self.assertEqual(mapped(),('',''))
            mapping={'customer_code':['QA-FIRST'],'alt_customer_code':['QA-SECOND']}
            (Path(self.tmp.name)/'header-aliases.local.json').write_text(json.dumps(mapping),encoding='utf-8')
            self.assertEqual(mapped(),('A','B'))

    def test_flat_sheet_selection_and_parent_identity(self):
        workbook=Workbook()
        plain=workbook.active
        plain.title='Plain'
        def fill(sheet):
            sheet.append(['料号','名称','单位','分子','分母'])
            sheet.append(['16.QA','Sample','PCS',1,1])
        fill(plain)
        marked=workbook.create_sheet('Marked')
        marked.append(['注塑料号',self.p['code']])
        fill(marked)
        wrong=workbook.create_sheet('Wrong')
        wrong.append(['注塑料号','81.OTHER'])
        fill(wrong)
        raw=io.BytesIO()
        workbook.save(raw)
        before=self.store.read()
        with self.assertRaisesRegex(ValueError,'多个工作表'):
            import_bom(raw.getvalue(),self.p['code'])
        with self.assertRaisesRegex(ValueError,'不一致'):
            import_bom(raw.getvalue(),self.p['code'],'Wrong')
        self.assertEqual(import_bom(raw.getvalue(),self.p['code'],'Marked')['parent']['code'],self.p['code'])
        self.assertFalse(import_bom(raw.getvalue(),self.p['code'],'Plain')['parent'].get('code'))
        base=self.v0['id']
        source={'base':base,'sheet':'Plain','flat':True,'context':import_context(self.pid,base,'Plain',True)}
        preview=preview_import(self.p,{**source,'rows':self.v0['rows']})
        self.assertEqual(preview['changes'],[])
        with self.assertRaisesRegex(ValueError,'没有物料差异'):
            self.edit(self.v0['rows'],import_confirmation={**source,'receipt':preview['receipt'],'parent_confirmed':True})
        self.assertEqual(before,self.store.read())

    def test_import_confirmation_binds_sheet_product_base_and_normalized_draft(self):
        rows=copy.deepcopy(self.v0['rows'])
        rows[0]['numerator']='7.00'
        base=self.v0['id']
        binding={'sheet':'Synthetic', 'flat':True, 'context':import_context(self.pid,base,'Synthetic',True)}
        original=self.store.read()
        preview=preview_import(self.p,{**binding,'base':base,'rows':rows})
        self.assertTrue(preview['changes'])
        self.assertEqual(original,self.store.read())
        confirmation={**binding,'receipt':preview['receipt'],'parent_confirmed':True}
        for change in ({'sheet':'Other'},{'parent_confirmed':False},{'context':import_context('other',base,'Synthetic',True)},{'receipt':'expired'}):
            with self.subTest(change=list(change)), self.assertRaises(ValueError):
                self.edit(rows,import_confirmation={**confirmation,**change})
        altered=copy.deepcopy(rows)
        altered[0]['numerator']='8'
        with self.assertRaises(ValueError): self.edit(altered,import_confirmation=confirmation)
        self.assertEqual(original,self.store.read())
        rows[0]['numerator']='7'
        self.edit(rows,import_confirmation=confirmation)
        with self.assertRaises(ValueError): self.edit(rows,import_confirmation=confirmation)
        current=self.product()
        self.assertEqual((len(current['versions']),len(current['events'])),(2,1))
        self.assertEqual(current['versions'][0],self.v0)

    def test_full_single_product_lifecycle_and_history(self):
        other=self.store.change('product',{'code':'81.TEST02','name':'另一个产品','project':'TEST','references':''})
        other_before=copy.deepcopy(other)
        v1=self.edit();p=self.product();e=p['events'][0]
        self.assertEqual(v1['version'],'A1');self.assertIn('20261203',version_label(p,v1))
        self.assertEqual(p['versions'][0],self.v0)
        self.assertEqual(e['changes'][0]['fields'],['denominator'])
        self.assertEqual(e['changes'][0]['before']['denominator'],'137')
        self.assertEqual(e['ecn']['departments'],['注塑部']);self.assertEqual(e['sop_status'],'待复核')
        self.assertEqual(p['sops'][0]['bom_id'],self.v0['id'])
        self.assertEqual(next(q for q in self.store.read()['products'] if q['id']==other['id']),other_before)
        self.assertFalse(e['ecn']['issued']);self.assertFalse(e['ecn']['verified'])
        self.change('save_ecn',event=e['id'],reason='纸箱数量调整',effective='2026-12-03',urgency='自然切换',categories=['包装变更'],departments=['注塑部'],owner='工程师')
        filename,raw=export_xlsx(self.product(),'ecn',e['id']);w=load_workbook(io.BytesIO(raw));self.assertIn('ECN',w.sheetnames);self.assertFalse(self.product()['events'][0]['ecn']['issued'])
        with self.assertRaises(ValueError): self.change('status',event=e['id'],status='verified',result='pass',actor='工程师',note='已验证')
        self.change('status',event=e['id'],status='issued',actor='工程师',note='发放记录')
        with self.assertRaises(ValueError): self.change('save_ecn',event=e['id'],reason='覆盖历史')
        self.change('status',event=e['id'],status='received',actor='工程师',note='确认接收')
        old=copy.deepcopy(p['sops'][0]);img=io.BytesIO();Image.new('RGB',(16,16),'white').save(img,format='PNG')
        sop=self.change('save_sop',bom_id=v1['id'],base=old['id'],document_code='TEST-SOP',title='注塑 SOP',date='2026-12-03',author='工程师',note='装箱数调整',materials=['16.DEMO01'],steps=[{'text':'每箱83件','image':'data:image/png;base64,'+base64.b64encode(img.getvalue()).decode()}],reviewed_events=[e['id']])
        self.assertEqual(self.product()['sops'][0],old);self.assertEqual(sop['bom_id'],v1['id']);self.assertEqual(self.product()['events'][0]['sop_status'],'已更新')
        _,raw=export_xlsx(self.product(),'sop',sop['id']);w=load_workbook(io.BytesIO(raw));self.assertEqual(len(w.active._images),1)
        self.change('status',event=e['id'],status='verified',result='pass',actor='工程师',note='现场包装确认')
        self.assertEqual(self.product()['events'][0]['ecn']['verification_rounds'][-1]['result'], 'pass')
        restored=self.edit(rows=self.v0['rows'],base=v1['id']);self.assertEqual(restored['version'],'A2');self.assertEqual(self.product()['versions'][1],v1)
        self.assertEqual(Store(self.path).read(),self.store.read())

    def test_import_export_and_parent_isolation(self):
        w=Workbook();s=w.active;s.append(['层次','物料编码','物料名称','物料规格','单位','分子','分母'])
        s.append([0,'80.TEST','成品','','','','']);s.append([1,self.p['code'],'注塑件','','PCS',1,1]);s.append([1,'81.OTHER','另一个件','','PCS',1,1]);s.append([2,'16.NOT','错误子项','','PCS',1,10]);s.append([1,self.p['code'],'展开目标','','','','']);s.append([2,'16.YES','纸箱','测试','PCS',1,137]);s.append([2,'16.MORE','保护膜','测试','PCS',137,137]);s.append([1,'81.OTHER','其它','','','','']);s.append([2,'16.NOT2','错误项','','PCS',1,20]);raw=io.BytesIO();w.save(raw)
        imported=import_bom(raw.getvalue(),self.p['code']);self.assertEqual([r['code'] for r in imported['rows']],['16.YES','16.MORE'])
        name,export=export_xlsx(self.p,'bom',self.v0['id']);self.assertTrue(name.endswith('.xlsx'));reimport=import_bom(export,self.p['code']);self.assertEqual(reimport['rows'],self.v0['rows'])
        with self.assertRaises(ValueError):import_bom(export,'81.NOTMATCH')

    def test_hidden_bom_scope_and_real_header_aliases(self):
        w=Workbook();s=w.active;s.title='注塑'
        header=['层次','第二客户编码','内部物料编码','物料名称','单位','分子','分母','损耗','模具编号']
        s.append(header);s.append([1,'','81.DEMO001','引用','PCS',1,1])
        s.append([2,'','16.REFERENCE','其他工序物料','PCS',1,1])
        s.append([1,'','81.DEMO001','展开','PCS',None,None,None,'QA-MOLD'])
        s.append([1,'','11.OLD','旧料','KG',1,1]);s.row_dimensions[5].hidden=True
        s.append([2,'QA',16.98765432,'纸箱','PCS',1,137,'2%\n50%']);s.cell(6,3).number_format='0.0000000000_ '
        s.append([2,'','16.HIDDEN','隐藏物料','PCS',1,20]);s.row_dimensions[7].hidden=True
        s.append([1,'','81.OTHER','下一父项'])
        s.append([2,'','16.WRONG','其他父项物料','PCS',1,20])
        s.cell(1,16384).number_format='0.00'
        hidden=w.create_sheet('排除');hidden.sheet_state='hidden';hidden.append(header)
        hidden.append([1,'','81.DEMO001','隐藏目标']);hidden.append([2,'','16.HIDDEN','隐藏物料','PCS',1,1])
        raw=io.BytesIO();w.save(raw)
        result=import_bom(raw.getvalue(),self.p['code'])
        self.assertEqual(result['sheet'],'注塑');self.assertEqual(len(result['rows']),1)
        row=result['rows'][0];self.assertEqual((row['code'],row['alt_customer_code'],row['denominator'],row['loss']),('16.9876543200','QA','137','2%\n50%'))
        with self.assertRaisesRegex(ValueError,'隐藏工作表'):import_bom(raw.getvalue(),self.p['code'],'排除')

    def test_version_summary_sop_choice_and_usage_order(self):
        rows=copy.deepcopy(self.v0['rows']);rows[0]['color']='红';rows[1]['color']='蓝';rows[0]['loss']='2%'
        original_sop=copy.deepcopy(self.p['sops'][0]);before=self.store.read()
        with self.assertRaisesRegex(ValueError,'沿用 SOP 的原因'): self.edit(rows,sop_decision='keep')
        self.assertEqual(self.store.read(),before)
        v1=self.edit(rows,sop_decision='keep',sop_reason='作业要求不变');p=self.product();e=p['events'][-1]
        title=self.store.read()['version_titles'][v1['id']]
        self.assertIn('基于 A0 修改原料&包材颜色',title);self.assertIn('原料损耗',title)
        self.assertEqual(p['versions'][0],self.v0);self.assertEqual(p['sops'],[original_sop]);self.assertEqual(e['sop_status'],'无需更新');self.assertEqual(e['sop_id'],original_sop['id'])
        self.assertEqual(e['sop_confirmed']['note'],'作业要求不变');self.assertTrue(v1['created'])
        _,raw=export_xlsx(p,'bom',v1['id']);w=load_workbook(io.BytesIO(raw));headers=[c.value for c in w.active[4]];i=headers.index('分母');self.assertEqual(headers[i+1],'单位用量');self.assertEqual(w.active.cell(5,i+2).value,'=E5/F5');w.close()
        self.assertEqual(import_bom(raw,p['code'])['rows'],v1['rows'])
        rows=copy.deepcopy(v1['rows']);rows[1]['denominator']='83';v2=self.edit(rows,base=v1['id'],sop_decision='update');p=self.product();e2=p['events'][-1]
        self.assertEqual(e2['sop_status'],'待复核');self.assertEqual(e2['sop_plan'],'需要升级');self.assertEqual(p['sops'],[original_sop]);self.assertIn('基于 A1 修改包材用量',version_label(p,v2))
        s=self.change('save_sop',bom_id=v2['id'],base=original_sop['id'],document_code='TEST',title='SOP',author='工程师',date='2026-12-03',note='装箱量变更',materials=[rows[1]['code']],steps=[{'text':'每箱83件'}],reviewed_events=[e2['id']]);self.assertEqual(s['version'],'A1');self.assertEqual(self.product()['events'][-1]['sop_status'],'已更新')

    def test_invalid_and_replacement(self):
        rows=copy.deepcopy(self.v0['rows']);rows[1]['denominator']='0'
        with self.assertRaises(ValueError):self.edit(rows)
        self.assertEqual(len(self.product()['versions']),1)
        rows=copy.deepcopy(self.v0['rows']);rows[1]['code']='16.NEW';rows[1]['name']='新纸箱'
        diff=diff_rows(self.v0['rows'],rows);self.assertEqual({c['type'] for c in diff},{'新增','删除'})
        with self.assertRaises(ValueError):self.edit(rows,pairs=[{'before':'wrong','after':'16.NEW'}])
        self.edit(rows,pairs=[{'before':'16.DEMO01','after':'16.NEW'}]);self.assertEqual(self.product()['events'][0]['pairs'][0]['after'],'16.NEW')
        with self.assertRaises(ValueError):self.edit(rows)

    def test_manufacturing_bom_columns_and_percentage(self):
        """Fictional workbook built in memory to test hierarchical input and independent customer columns."""
        wb=Workbook();ws=wb.active;ws.title='组合 BOM'
        ws.append(['工程物料表']);ws.append(['客户','QA'])
        ws.append(['层次','客户编码','第二客户编码','物料编码','物料名称','物料规格','颜色','单位','分子','分母','单位用量','物料属性','默认来源','损耗（%）','模具编号','穴数\nCAV','产品单重(g)','水口重量(g)','啤重(g)','机台/T','周期/S','环保属性','图片','物料备注'])
        ws.append([0,'','','80.QA','成品'])
        ws.append([1,'','','81.DEMO001','目标引用'])
        ws.append([1,'','','81.OTHER','另一引用'])
        ws.append([2,'','','16.NO','另一产品包装','','','PCS',1,40])
        ws.append([])
        ws.append([1,'','','81.DEMO001','展开注塑件','','','PCS',None,None,None,None,None,None,'QA-MOLD',4])
        ws.append([2,'DEMO-CUSTOMER-ALPHA','DEMO-CUSTOMER-BETA','16.YES','纸箱','虚构规格','蓝','PCS',1,83,None,'测试','外购',0.005,None,None,None,None,None,None,None,'RoHS',None,'辅料'])
        ws.cell(10,14).number_format='0.0%'
        ws.append([1,'','','81.OTHER','下一父项'])
        raw=io.BytesIO();wb.save(raw);wb.close()
        imported=import_bom(raw.getvalue(),self.p['code'])
        self.assertEqual(imported['parent']['mold'],'QA-MOLD')
        self.assertEqual(imported['parent']['cav'],'4')
        self.assertIn('图片',imported['ignored_headers'])
        self.assertEqual(len(imported['rows']),1)
        row=imported['rows'][0]
        self.assertEqual((row['code'],row['customer_code'],row['alt_customer_code'],row['color'],row['eco']),('16.YES','DEMO-CUSTOMER-ALPHA','DEMO-CUSTOMER-BETA','蓝','RoHS'))
        self.assertEqual((row['category'],row['remark'],row['denominator']),('辅料','辅料','83'))
        self.assertEqual(row['loss'],'0.5%')
        saved=self.edit(imported['rows']);_,out=export_xlsx(self.product(),'bom',saved['id'])
        self.assertEqual(import_bom(out,self.p['code'])['rows'],saved['rows'])

    def test_raw_molding_export(self):
        product = self.product()
        version = product['versions'][0]
        raw = dict(version['rows'][0], unit='kg', cav='3', part_weight='17',
                   runner_weight='8', shot_weight='旧啤重', spec='=QA')
        changes = [{}, {'runner_weight':'0'}, {'runner_weight':''}, {'category':'包材'},
                   {'category':'辅料'}, {'unit':'G'}, {'denominator':'999'}, {'cav':'1.5'},
                   {'part_weight':'0'}, {'cav':'0'}, {'runner_weight':'-1'}, {'part_weight':'bad'}]
        version['rows'] = [dict(raw, **change) for change in changes]
        for i, item in enumerate(version['rows']):
            item['code'] = f'QA.M{i}'
        _, data = export_xlsx(product, 'bom', version['id'])
        book = load_workbook(io.BytesIO(data))
        ws = book.active
        for n, item in enumerate(version['rows'], 5):
            self.assertEqual(ws[f'G{n}'].value, f'=E{n}/F{n}')
            self.assertEqual(ws[f'C{n}'].data_type, 's')
            if n in (5, 6):
                self.assertEqual(ws[f'S{n}'].value, f'=Q{n}*P{n}+R{n}')
                self.assertEqual(ws[f'E{n}'].value, f'=S{n}/P{n}*1000/1000')
                for col in 'SE':
                    self.assertEqual(ws[f'{col}{n}'].data_type, 'f')
                for col,key in [('P','cav'), ('Q','part_weight'), ('R','runner_weight')]:
                    self.assertEqual(ws[f'{col}{n}'].data_type, 'n')
                    self.assertEqual(ws[f'{col}{n}'].value, float(item[key]))
            else:
                self.assertEqual(ws[f'S{n}'].value, '旧啤重')
                self.assertEqual(ws[f'E{n}'].value, float(raw['numerator']))
        book.close()
        before = self.store.read()
        with self.assertRaisesRegex(ValueError, '重算并保存'):
            import_bom(data, product['code'])
        self.assertEqual(self.store.read(), before)

    def test_export_formulas_and_ecn_perimeter(self):
        rows = copy.deepcopy(self.v0['rows'])
        rows[1]['denominator'] = '83'
        rows[1]['spec'] = '=QA'
        version = self.edit(rows)
        product = self.product()
        _, raw = export_xlsx(product, 'bom', version['id'])
        book = load_workbook(io.BytesIO(raw))
        sheet = book.active
        self.assertEqual(book.calculation.calcMode, 'auto')
        self.assertGreaterEqual(len(rows), 2)
        for n, item in enumerate(rows, 5):
            self.assertEqual(sheet[f'G{n}'].data_type, 'f')
            self.assertEqual(sheet[f'G{n}'].value, f'=E{n}/F{n}')
            for col, key in [('E','numerator'), ('F','denominator')]:
                self.assertEqual(sheet[f'{col}{n}'].data_type, 'n')
                self.assertEqual(sheet[f'{col}{n}'].value, float(item[key]))
        formulas = [c for row in sheet for c in row if c.data_type == 'f']
        self.assertEqual(len(formulas), len(rows))
        self.assertTrue(any(c.value == '=QA' and c.data_type == 's' for row in sheet for c in row))
        book.close()
        imported = import_bom(raw, product['code'])['rows']
        self.assertEqual([(r['numerator'],r['denominator']) for r in imported],
                         [(r['numerator'],r['denominator']) for r in rows])

        event = product['events'][0]
        note = '现场核对纸箱标签与包装清单，记录复核结果。' * 15
        event['ecn']['verification_rounds'] = [
            dict(result=result, actor='QA', time='2026-12-04', note=note) for result in ('fail','pass')]
        _, raw = export_xlsx(product, 'ecn', event['id'])
        book = load_workbook(io.BytesIO(raw))
        sheet = book.active
        start = next(c.row for c in sheet['A'] if c.value == '变更评审与发放')
        # Readers can reconstruct borders from the anchor. Check the serialized J cells too.
        from zipfile import ZipFile
        from xml.etree import ElementTree as ET
        ns = {'x':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        with ZipFile(io.BytesIO(raw)) as archive:
            xml = ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
            styles = ET.fromstring(archive.read('xl/styles.xml'))
        formats = styles.find('x:cellXfs', ns)
        borders = styles.find('x:borders', ns)
        for n in range(start, sheet.max_row + 1):
            cell_xml = xml.find(f".//x:c[@r='J{n}']", ns)
            self.assertIsNotNone(cell_xml, f'J{n}')
            style = formats[int(cell_xml.get('s', 0))]
            right = borders[int(style.get('borderId'))].find('x:right', ns)
            self.assertEqual(right.get('style'), 'thin')
            self.assertEqual(sheet[f'J{n}'].border.right.style, 'thin')
            for cell in sheet[n][:10]:
                self.assertEqual(cell.border.bottom.style, 'thin', cell.coordinate)
        for n, label in [(sheet.max_row-1,'未通过'), (sheet.max_row,'通过')]:
            self.assertEqual(sheet[f'A{n}'].value, label)
            self.assertIn(f'D{n}:J{n}', {str(span) for span in sheet.merged_cells.ranges})
            self.assertEqual(sheet[f'D{n}'].value, note)
            self.assertTrue(sheet[f'D{n}'].alignment.wrap_text)
            self.assertGreater(sheet.row_dimensions[n].height, 22)
        self.assertIn(f'$A$1:$J${sheet.max_row}', str(sheet.print_area))
        book.close()

    def test_print_layout_and_complete_change_values(self):
        rows=copy.deepcopy(self.v0['rows']);rows[1]['color']='蓝';rows[1]['denominator']='83'
        v1=self.edit(rows);p=self.product();e=p['events'][0]
        for kind,ident in [('bom',v1['id']),('ecn',e['id']),('sop',p['sops'][0]['id'])]:
            _,raw=export_xlsx(p,kind,ident);wb=load_workbook(io.BytesIO(raw));ws=wb.active
            self.assertEqual(ws.page_setup.orientation,'landscape');self.assertEqual(ws.page_setup.fitToWidth,1)
            self.assertTrue(ws.print_area)
            text='\n'.join(str(cell.value) for row in ws for cell in row if cell.value is not None)
            if kind=='ecn':
                self.assertIn('颜色：— → 蓝',text);self.assertIn('分母：137 → 83',text)
                self.assertIn('变更评审与发放',text);self.assertIn('未发放',text)
            if kind=='sop':
                self.assertIn('每 137 件产品使用 1 PCS',text)
                self.assertNotIn('每 83 件产品使用 1 PCS',text)
                self.assertIn('变更履历与签核',text)
            wb.close()
        # Old database snapshots predate the optional manufacturing fields.
        legacy=copy.deepcopy(p)
        for row in legacy['versions'][0]['rows']:
            for key in FIELDS[11:]: row.pop(key,None)
        _,raw=export_xlsx(legacy,'bom',legacy['versions'][0]['id'])
        self.assertTrue(import_bom(raw,legacy['code'])['rows'])


if __name__=='__main__':unittest.main()
