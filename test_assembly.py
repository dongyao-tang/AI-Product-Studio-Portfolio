"""Synthetic two-stage HTTP acceptance. Uses a new temporary database and a random loopback port."""
import base64
import copy
import io
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook
from acceptance_cases import Acceptance


class AssemblyTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parent)
        self.addCleanup(temp.cleanup)
        self.api = Acceptance(Path(temp.name) / 'synthetic.sqlite3')
        self.addCleanup(self.api.close)
        self.component = self.create('injection', '81.FIX-ORBIT')
        self.parent = self.create('assembly', '80.FIX-RIG')
        self.base_row = dict(code='11.FIX-BASE', name='合成粒料', unit='KG', numerator='2', denominator='37')
        self.component_a0 = self.save(self.component, [self.base_row])

    def create(self, stage, code):
        return self.api.post('product', dict(stage=stage, code=code, project='合成工段验证', name='试验组件'))

    def save(self, product, rows, base='', **extra):
        return self.api.post('save_bom', dict(product=product['id'], rows=rows, base=base,
                             date='2026-12-05', note='合成修订', author='试验员', **extra))

    def source(self, defect=''):
        wb = Workbook()
        ws = wb.active
        ws.title = '组装模拟'
        ws.append(['层次','物料编码','物料名称','单位','分子','分母','模具编号','类别'])
        c = self.component['code']
        ws.append([None,self.parent['code'],'试验架'])
        ws.append([1,c,'试件','PCS',3,11])
        ws.append([])
        ws.append([1,'15.FIX-COAT','试剂','试管',5,17])
        ws.append([1,'17.FIX-RING','紧固环','枚',7,19])
        ws.append([1,'16.FIX-CASE','试验盒','盒',2,23,None,'周转容器'])
        ws.append([1,'16.FIX-HIDDEN','隐行','套',9,29])
        ws.row_dimensions[ws.max_row].hidden=True
        ws.append([1,c,'加工段',None,3 if defect=='duplicate' else None,None,
                   None if defect=='missing mold' else 'FIX-M'])
        ws.append([2,'11.FIX-CHILD','独立注塑投入','KG',13,31])
        if defect=='two roots': ws.append([0,self.parent['code'],'重复根'])
        wb.create_sheet('独立注塑模拟').append([1,c,'独立根'])
        out=io.BytesIO()
        wb.save(out)
        return base64.b64encode(out.getvalue()).decode()

    def test_original_row_numbers_and_expansion_levels(self):
        product = self.parent['id']
        def workbook(parent_level=2, missing=False, defect=None):
            wb = Workbook()
            ws = wb.active
            ws.title = '模拟装配表'
            ws.cell(7,1,'层次')
            for col,title in enumerate(['物料编码','物料名称','单位','分子','分母','模具编号'],2):
                ws.cell(7,col,title)
            ws.append([1,'16.HIDDEN','隐藏行'])
            ws.row_dimensions[8].hidden=True
            ws.append([0,self.parent['code'],'模拟组件'])
            for n in range(17):
                prefix = '81' if n<10 else '17' if n==10 else '16'
                unit = None if missing and 21 <= n+10 <= 24 else '组'
                ws.append([1,f'{prefix}.T{n}','试件',unit,n+2,43])
            ws.append([])
            code = '81.UNKNOWN' if defect=='unknown' else '81.T0'
            ws.append([parent_level,code,'展开',None,1 if defect=='consumption' else None,None,'模具甲'])
            if defect!='no child':
                for n in range(4):
                    ws.append([parent_level+(2 if defect=='skip' else 1),f'11.C{n}','子料','克',8,47])
            if defect=='late input': ws.append([1,'16.LATE','其他投入','件',2,3])
            out=io.BytesIO()
            wb.save(out)
            return base64.b64encode(out.getvalue()).decode()

        def parse(file,expected=200):
            return self.api.post('import',dict(product=product,base='',file=file),expected)
        before=self.api.state()
        for level in (1,2):
            self.assertIn('Excel 原表第 21、22、23、24 行缺少单位',parse(workbook(level,True),400)['error'])
        for defect in ('unknown','skip','no child','consumption','late input'):
            parse(workbook(defect=defect),400)
        parse(workbook(parent_level=3),400)
        self.assertEqual(before,self.api.state())
        shallow=parse(workbook(1))
        result=parse(workbook(2))
        self.assertEqual(result['rows'],shallow['rows'])
        rows=result['rows']
        self.assertEqual([r['category'] for r in rows],['注塑半成品']*10+['螺母']+['包材']*6)
        confirm=dict(context=result['context'],sheet=result['sheet'],flat=False)
        receipt=self.api.post('preview_import',dict(product=product,base='',rows=rows,**confirm))['receipt']
        version=self.save(self.parent,rows,import_confirmation=dict(confirm,receipt=receipt))
        status,_,raw=self.api.request(f"/api/export/{product}/bom/{version['id']}")
        self.assertEqual(status,200)
        book=load_workbook(io.BytesIO(raw))
        self.assertEqual([(r[1],r[3],r[4],r[5]) for r in list(book.active.values)[3:]],
                         [(r['code'],'组',int(r['numerator']),43) for r in rows])
        book.close()

    def test_unmanaged_and_wrong_source(self):
        post=self.api.post
        post('product',dict(stage='assembly',code=self.parent['code'],project='QA',name='重复'),400)
        post('product',dict(stage='assembly',code='81.FIX-WRONG',project='QA',name='错误根'),400)
        rows=[dict(self.base_row,code='81.FIX-UNMANAGED',name='未纳管试件')]
        a0=self.save(self.parent,rows)
        self.assertEqual(a0['rows'][0]['linked_version_id'],'')
        other=self.create('injection',rows[0]['code'])
        new=self.save(other,[self.base_row])
        rows[0]['linked_version_id']=self.component_a0['id']
        post('save_bom',dict(product=self.parent['id'],base=a0['id'],rows=rows,
                             note='错误来源',author='QA',date='2026-12-05'),400)
        rows[0]['linked_version_id']=new['id']
        a1=self.save(self.parent,rows,a0['id'])
        self.assertEqual(a1['rows'][0]['linked_product_id'],other['id'])
        self.assertEqual(self.api.product(self.parent['id'])['versions'][0],a0)

    def test_import_and_links(self):
        product=self.parent['id']
        post=self.api.post
        request=dict(product=product, base='', file=self.source())
        self.assertIn('请选择组装工作表', post('import',request,400)['error'])
        request['sheet']='组装模拟'
        before=self.api.state()
        for defect in ('duplicate','missing mold','two roots'):
            post('import', dict(request,file=self.source(defect)),400)
        self.assertEqual(before,self.api.state())
        imported=post('import',request)
        rows=imported['rows']
        self.assertEqual([r['category'] for r in rows], ['注塑半成品','辅料','螺母','周转容器'])
        self.assertEqual([(r['unit'],r['numerator'],r['denominator']) for r in rows],
                         [('PCS','3','11'),('试管','5','17'),('枚','7','19'),('盒','2','23')])
        self.assertEqual(rows[0]['linked_version_id'],'')
        args=dict(product=product,base='',sheet=request['sheet'],flat=False,context=imported['context'],rows=rows)
        first_receipt=post('preview_import',args)['receipt']
        rows[0]['linked_version_id']=self.component_a0['id']
        confirmation={k:args[k] for k in ('sheet','context','flat')}
        payload=dict(product=product, base='', rows=rows, date='2026-12-05',note='首版',author='试验员')
        post('save_bom',dict(payload,import_confirmation=dict(confirmation,receipt=first_receipt)),400)
        confirmation['receipt']=post('preview_import',args)['receipt']
        a0=post('save_bom',dict(payload,import_confirmation=confirmation))
        upstream=self.save(self.component,[dict(self.base_row,numerator='4')],self.component_a0['id'])
        self.assertEqual(self.api.product(product)['versions'],[a0])
        wrong=copy.deepcopy(rows)
        wrong[1]['linked_version_id']=upstream['id']
        post('save_bom',dict(payload,base=a0['id'],rows=wrong),400)
        rows[0]['linked_version_id']=upstream['id']
        a1=self.save(self.parent,rows,a0['id'])
        current=self.api.product(product)
        self.assertEqual(current['versions'][0],a0)
        event=current['events'][0]
        self.assertEqual(event['changes'][0]['fields'],['linked_version_id'])
        self.assertEqual(event['ecn']['departments'],['组装部'])
        sop=post('save_sop',dict(product=product,bom_id=a1['id'],author='试验员',date='2026-12-05',
                 note='组装复核',document_code='SYN-AS',title='组装作业',materials=[r['code'] for r in rows],
                 steps=[dict(text='核对试件')], reviewed_events=[event['id']]))
        for action in ('issued','received','verified'):
            post('status',dict(product=product,event=event['id'],status=action,actor='试验员',note='检查完成',result='pass'))
        for kind,ident in [('bom',a0['id']),('ecn',event['id']),('sop',sop['id'])]:
            status,_,raw=self.api.request(f'/api/export/{product}/{kind}/{ident}')
            self.assertEqual(status,200)
            book=load_workbook(io.BytesIO(raw))
            values=[c.value for row in book.active for c in row]
            self.assertNotIn('注塑部',values)
            if kind=='bom':
                self.assertIn('A0',values)
                self.assertNotIn('啤重(g)',values)
                roundtrip=post('import',dict(product=product,file=base64.b64encode(raw).decode()))
                self.assertEqual(roundtrip['rows'][0]['linked_version_id'],self.component_a0['id'])
            if kind=='ecn':
                self.assertIn('通过',values)
                self.assertIn('关联注塑 BOM：A0 → A1',values)
            if kind=='sop': self.assertIn('组装',values)
            book.close()


if __name__ == '__main__':
    unittest.main()
