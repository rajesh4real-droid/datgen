import os, tempfile, shutil, base64, io, zipfile, unittest
from pathlib import Path
from copy import deepcopy
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side, Font
from fastapi.testclient import TestClient
# Local SQLite uses same repository interface as PostgreSQL.
TD=tempfile.TemporaryDirectory()
os.environ['DATASHEET_DATA']=TD.name
os.environ['APP_USERNAME']='test'
os.environ['APP_PASSWORD']='test_password_only_12345'
os.environ.pop('DATABASE_URL',None)
os.environ.pop('RENDER',None)
import server
from storage import Store
AUTH={'Authorization':'Basic '+base64.b64encode(b'test:test_password_only_12345').decode(),'Origin':'http://testserver'}
def make_book(sheet,rows,styled_rows=0):
 w=Workbook();ws=w.active;ws.title=sheet
 for row in rows:ws.append(row)
 if styled_rows:
  for r in ws.iter_rows(min_row=len(rows)+1,max_row=len(rows)+styled_rows,min_col=1,max_col=len(rows[-1])):
   for c in r:c.border=Border(bottom=Side(style='thin'))
 for c in ws[1]:c.font=Font(bold=True)
 ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=1
 b=io.BytesIO();w.save(b);return b.getvalue()
class Workflow(unittest.TestCase):
 @classmethod
 def setUpClass(cls):cls.c=TestClient(server.app,headers=AUTH)
 def ok(self,r):
  self.assertEqual(r.status_code,200,r.text[:1000]);return r.json()
 def new(self,name):return self.ok(self.c.post('/api/projects',json={'name':name,'number':'P-1','client':'Demo'}))['id']
 def state(self,p):return self.ok(self.c.get('/api/p/'+p+'/state'))
 def upload(self,p,kind,name,b,scope='',sheet='',type_name=''):
  return self.ok(self.c.post('/api/p/'+p+'/import',data={'kind':kind,'scope':scope,'sheet':sheet,'type_name':type_name,'version':self.state(p)['_version']},files={'file':(name,b,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')}))
 def test_end_to_end(self):
  p=self.new('Project A');q=self.new('Project B')
  idx=make_book('Instrument Index',[['Tag No.','Device Type','Instrument Type','Service','Operating Temperature (F)','Operating Pressure (psig)','Normal Flow (GPM)','Required Cv'],['TT-101','TT','Temperature Transmitter','CHW',70,55,None,None],['TT-102','TT','Temperature Transmitter','Return',105,65,None,None],['PT-101','PT','Pressure Transmitter','CHW',70,55,None,None],['PT-102','PT','Pressure Transmitter','Return',70,65,None,None],['FT-101','FT','Flow Meter','CHW',None,None,710,None],['FT-102','FT','Flow Meter','Return',None,None,450,None],['CV-101','CV','Control Valve','CHW',None,None,30,12],['CV-102','CV','Control Valve','Return',None,None,400,102]])
  self.upload(p,'index','index.xlsx',idx)
  families=[('TT','Temperature Transmitter','Operating Temperature (F)'),('PT','Pressure Transmitter','Operating Pressure (psig)'),('FT','Flow Meter','Normal Flow (GPM)'),('CV','Control Valve','Required Cv')]
  for code,typ,field in families:
   self.upload(p,'templates',code+'.xlsx',make_book(code,[[typ.upper()],['Document Number','<<DocumentNo>>'],['Tag Number','REFER TAG LIST'],['Service','REFER TAG LIST'],[field,'REFER TAG LIST'],['Power supply','24 VDC']]),code,code,typ)
   self.upload(p,'notes',code+'_notes.xlsx',make_book('Notes',[[code+' ONLY GENERAL NOTES'],['<<DocumentNo>>']]),code)
   self.upload(p,'divider',code+'_divider.xlsx',make_book('Divider',[[code+' ONLY DIVIDER']]),code)
   self.upload(p,'taglist',code+'_annexure.xlsx',make_book('Annexure',[['Tag Number','Service',field]],1),code)
  st=self.state(p);self.assertEqual(len(st['allocations']),8);self.assertEqual(len(self.state(q)['index']),0)
  self.assertTrue({'_NOTES@TT','_NOTES@PT','_TAG_LIST@TT','_TAG_LIST@PT'}<={t['key'] for t in st['registry']})
  st['project'].update(PackageNo='P-1-DS');st['options'].update(formats=['xlsx'],mode='both')
  result=self.ok(self.c.post('/api/p/'+p+'/validate',json={'state':st}));print('validation',result['issues'])
  self.assertFalse([i for i in result['issues'] if i['level']=='Error'])
  for g in result['groups']:
   st=self.state(p)
   v=self.ok(self.c.post('/api/p/'+p+'/preview',json={'state':st,'doc':g['doc']}))
   vals=[c['value'] for ws in v['sheets'] for row in ws['rows'] for c in row]
   key=g['key'];other=next(c for c,_,_ in families if c!=key)
   self.assertIn(key+' ONLY GENERAL NOTES',vals);self.assertNotIn(other+' ONLY GENERAL NOTES',vals)
   annex=[x for x in v['sheets'] if x['name'].startswith('Tag List Annexure')]
   self.assertEqual(len(annex),2)
   av=[c['value'] for ws in annex for row in ws['rows'] for c in row]
   expected=next(f for c,_,f in families if c==key);self.assertIn(expected,av)
   for c,_,f in families:
    if c!=key:self.assertNotIn(f,av)
  gen=self.ok(self.c.post('/api/p/'+p+'/generate',json={'state':self.state(p),'selected':None}))
  data=self.c.get(gen['url']);self.assertEqual(data.status_code,200)
  z=zipfile.ZipFile(io.BytesIO(data.content));x=[n for n in z.namelist() if 'Combined Datasheets/' in n and n.endswith('.xlsx')];self.assertEqual(len(x),1)
  w=load_workbook(io.BytesIO(z.read(x[0])));self.assertEqual(w.sheetnames[:2],['Cover','Datasheet Index 1'])
  self.assertEqual(self.c.get('/api/p/'+q+'/download/'+gen['run']).status_code,404)
  # Disposable local cache may disappear: state, templates and generation archive survive.
  shutil.rmtree(server.DATA/'cache',ignore_errors=True);server.store=Store(server.DATA)
  self.assertEqual(len(self.state(p)['index']),8);self.assertEqual(self.c.get(gen['url']).content,data.content)
  self.ok(self.c.post('/api/p/'+p+'/preview',json={'state':self.state(p),'doc':result['groups'][0]['doc']}))
  # Optimistic version check, copy, archive, backups and restore.
  stale=self.state(p); self.ok(self.c.post('/api/p/'+p+'/state',json=deepcopy(stale)));self.assertEqual(self.c.post('/api/p/'+p+'/state',json=stale).status_code,409)
  d=self.ok(self.c.post('/api/projects/'+p+'/duplicate',json={'name':'Copy','number':'COPY','templates_only':True}))['id'];self.assertEqual(len(self.state(d)['index']),0);self.assertGreater(len(self.state(d)['registry']),0)
  backup=self.c.get('/api/projects/'+p+'/backup');self.assertEqual(backup.status_code,200)
  restored=self.ok(self.c.post('/api/projects/restore',files={'file':('backup.zip',backup.content,'application/zip')}))['id']
  self.assertEqual(len(self.state(restored)['index']),8);self.assertEqual(self.c.get('/api/p/'+restored+'/download/'+gen['run']).content,data.content)
  self.ok(self.c.post('/api/projects/'+p+'/archive',json={'archived':True}));self.assertEqual(self.c.post('/api/p/'+p+'/state',json=self.state(p)).status_code,409)
  self.ok(self.c.post('/api/projects/'+p+'/archive',json={'archived':False}))
  self.assertEqual(len(self.state(p)['index']),8)
  # Cross-project template path cannot be injected.
  qst=self.state(q);qst['registry']=self.state(p)['registry'];self.assertEqual(self.c.post('/api/p/'+q+'/state',json=qst).status_code,400)
 def test_demo(self):
  p=self.ok(self.c.post('/api/projects',json={'demo':True}))['id'];st=self.state(p)
  v=self.ok(self.c.post('/api/p/'+p+'/validate',json={'state':st}));self.assertFalse([i for i in v['issues'] if i['level']=='Error'])
if __name__=='__main__':unittest.main(verbosity=2)
