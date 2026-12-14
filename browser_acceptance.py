"""Windows Edge regression using an ephemeral loopback service and synthetic workbook.

Run directly with python -B browser_acceptance.py. The model path is disabled.
"""
import tempfile,threading,subprocess,io,base64,sys
from pathlib import Path
from http.server import ThreadingHTTPServer
from app import Handler,Store,Workbook

book=Workbook();ws=book.active;ws.append(['料号','名称','单位','分子','分母']);ws.append(['16.QA','Demo','PCS',1,1]);out=io.BytesIO();book.save(out)
js="""(async()=>{
const w=document.querySelector('iframe').contentWindow;
const wait=async f=>{for(let i=0;i<500;i++){try{if(f())return}catch{};await new Promise(r=>setTimeout(r,20))}throw Error('wait')};
await wait(()=>w.eval('state.products.length'));
const pid=(await w.api('product',{code:'81.QABROWSER',name:'Browser sample',project:'QA'})).id;
await w.refresh();w.chooseProduct(pid);w.switchTab('bom');
function input(){return {files:[new w.File([Uint8Array.from(atob('WORKBOOK'),c=>c.charCodeAt(0))],'sample.xlsx')],value:''}}
const late=w.doImport(input());w.chooseProduct(w.eval('state.products[0].id'));await late;
if(!w.document.querySelector('#modal').classList.contains('hidden'))throw Error('stale');
w.chooseProduct(pid);w.switchTab('bom');
const readFile=w.fileData;
let release;
w.fileData=f=>new Promise(resolve=>{release=()=>readFile(f).then(resolve)});
const first=w.doImport(input());w.fileData=readFile;
await w.doImport(input());const active=w.document.querySelector('#acceptImport');
release();await first;
if(w.document.querySelector('#acceptImport')!==active)throw Error('overlapping imports');
w.closeModal();
w.fileData=f=>new Promise(resolve=>{release=()=>readFile(f).then(resolve)});
const editing=w.doImport(input());w.fileData=readFile;w.addRow();release();await editing;
if(!w.document.querySelector('#modal').classList.contains('hidden') || w.eval('bomDraft.length')!==1)throw Error('draft edit');
w.removeRow(0);await w.doImport(input());w.closeModal();
if(w.eval('bomDraft.length'))throw Error('cancel');
await w.doImport(input());w.document.querySelector('#acceptImport').click();
w.setBom(0,'numerator','4');w.document.querySelector('#bomAuthor').value='QA';
await w.saveBom();if(!w.document.querySelector('#acceptImport'))throw Error('reconfirm');
w.document.querySelector('#acceptImport').click();await w.saveBom();
const product=(await w.api('state')).products.find(p=>p.id===pid);
if(product.versions.length!==1||product.events.length||product.versions[0].rows[0].numerator!=='4')throw Error('A0');
const set=(id,v)=>w.document.getElementById(id).value=v;
const seed=w.eval('state.products[0].id');
w.chooseProduct(seed);
for(const decision of ['update','keep']){
 w.switchTab('bom');w.setBom(0,'numerator',decision==='keep'?'23':'22');
 set('bomNote','QA change');set('bomAuthor','QA');set('sopDecision',decision);set('sopReason','QA keep');
 await w.saveBom();
 if(w.eval('tab')!=='ecn')throw Error('save');
 if(decision==='update'){
   w.openSopForEvent();set('sNote','QA update');set('sAuthor','QA');
   w.document.querySelector('input[name=reviewedEvent]').checked=true;
   await w.saveSop();
 }
 for(const [status,result] of [['issued',''],['received',''],['verified','fail'],['verified','pass']]){
   await w.confirmStatus(status);set('statusActor','QA');set('statusNote','QA checked');if(status==='verified')set('verifyResult',result);await w.submitStatus(status);
   if(status==='verified'){
     const label=result==='fail'?'未通过 · 待复验':'通过 · 已结案';
     if(!w.home().includes(label)||!w.ecn().includes(label))throw Error('verification status');
   }
 }
 const p=(await w.api('state')).products.find(p=>p.id===seed);
 const e=p.events.at(-1);
 if(e.ecn.verification_rounds.map(r=>r.result).join(',')!=='fail,pass' || e.sop_id!==p.sops.at(-1).id || p.sops.length!==2)throw Error('lifecycle');
 for(const [kind,id] of [['bom',p.versions.at(-1).id],['ecn',e.id],['sop',e.sop_id]]){
   const res=await fetch('/api/export/'+seed+'/'+kind+'/'+id);
   if(!res.ok || new Uint8Array(await res.arrayBuffer())[0]!==80)throw Error('export');
 }
}
document.body.dataset.qa='passed';
})().catch(e=>document.body.dataset.qa='failed-'+e.message)""".replace('WORKBOOK',base64.b64encode(out.getvalue()).decode())
assembly_only = '--assembly' in sys.argv
if assembly_only:
    js = """(async()=>{
const w=document.querySelector('iframe').contentWindow;
for(let i=0;i<500&&!w.document.querySelector('#products .product');i++)await new Promise(r=>setTimeout(r,20));
const source=(await w.api('state')).products[0];
const set=(id,v)=>w.document.getElementById(id).value=v;
w.newProduct(); set('npStage','assembly'); set('npCode','80.FIX-BROWSER');set('npProject','UI fixture');set('npName','Synthetic assembly');
await w.saveProduct();w.addRow();
w.setBom(0,'code',source.code);w.setBom(0,'name','Synthetic input');
const link=w.document.querySelector('#link0 select');
if(!link||link.value!=='')throw Error('missing unbound option');
link.value=source.versions[0].id;link.dispatchEvent(new w.Event('change'));
set('bomAuthor','QA');await w.saveBom();
const product=(await w.api('state')).products.find(p=>p.code==='80.FIX-BROWSER');
if(product.versions[0].rows[0].linked_version!=='A0')throw Error('binding');
const initial=source.versions[0],rows=structuredClone(initial.rows);rows[0].numerator='39';
await w.api('save_bom',{product:source.id,base:initial.id,rows,note:'Synthetic upstream change',date:'2026-12-05',author:'QA'});
await w.refresh();w.switchTab('history');
if(!w.readRows(product.versions[0].rows).includes('A0（有新版 A1）'))throw Error('history or impact notice');
w.switchTab('bom');
const notice=w.document.querySelector('#bomComponentUpdates');
const del=w.document.querySelector('#bomRows button.danger');
for(const width of [1636,850]){
    document.querySelector('iframe').style.width=width+'px';
    const rect=notice.getBoundingClientRect();
    if(!notice.textContent.includes(source.code+'：当前关联 A0，可选新版 A1')||
       notice.closest('.table-wrap')||rect.bottom>del.getBoundingClientRect().top||
       notice.scrollWidth>notice.clientWidth)throw Error('update notice layout');
}
const select=w.document.querySelector('#link0 select');select.selectedIndex=2;select.dispatchEvent(new w.Event('change'));
if(w.document.querySelector('#bomComponentUpdates').textContent.trim()||(await w.api('state')).products.find(p=>p.id===product.id).versions.at(-1).rows[0].linked_version!=='A0')throw Error('draft update notice');
document.body.dataset.qa='passed';
})().catch(e=>document.body.dataset.qa='failed-'+e.message)"""
class QA(Handler):
    def log_message(self,*args):pass
    def do_GET(self):
        if self.path!='/qa':return super().do_GET()
        html=('<iframe src="/"></iframe><script>'+js+'</script>').encode()
        self.send_response(200);self.send_header('Content-Type','text/html; charset=utf-8');self.end_headers();self.wfile.write(html)
with tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parent) as temp:
    srv=ThreadingHTTPServer(('127.0.0.1',0),QA);srv.store=Store(Path(temp)/'qa.sqlite');threading.Thread(target=srv.serve_forever,daemon=True).start()
    try:
        result=subprocess.run([r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe','--headless','--disable-gpu','--disable-background-networking','--disable-extensions','--no-first-run','--user-data-dir='+str(Path(temp)/'edge'),'--virtual-time-budget=30000','--dump-dom',f'http://127.0.0.1:{srv.server_port}/qa'],capture_output=True,timeout=50)
        success=b'<body data-qa="passed">' in result.stdout
        print('Browser smoke', 'PASS' if success else 'UNVERIFIED', 'browser exit',result.returncode)
        if not success:
            import re
            detail=re.search(rb'<body data-qa="([^"]+)"',result.stdout)
            print('Browser scenario did not complete', detail.group(1).decode() if detail else 'timeout');raise SystemExit(1)
    finally:srv.shutdown();srv.server_close()
    restarted=ThreadingHTTPServer(('127.0.0.1',0),QA);restarted.store=Store(Path(temp)/'qa.sqlite');threading.Thread(target=restarted.serve_forever,daemon=True).start()
    try:
        import urllib.request,json
        with urllib.request.urlopen(f'http://127.0.0.1:{restarted.server_port}/api/state') as response: products=json.load(response)['products']
        if assembly_only:
            assert products[-1]['versions'][0]['rows'][0]['linked_version']=='A0'
            print('Assembly service restart PASS')
        else:
            assert [len(p['events']) for p in products]==[2,0] and all(e['ecn']['verification_rounds'][-1]['result']=='pass' for e in products[0]['events']);print('Service restart PASS')
    finally:restarted.shutdown();restarted.server_close()