import sys, unittest, io
from pathlib import Path
from openpyxl import load_workbook
from test_workflow import Workflow, make_book
# Run only V5 tests in this file; imported V4 suite is run separately.
class V5(Workflow):
 def test_master_and_revisions(self):
  m=self.ok(self.c.post('/api/master',json={}))['id']
  self.assertNotIn(m,[r['id'] for r in self.ok(self.c.get('/api/projects'))['projects']])
  def template(label):return make_book('Diff Pressure Transmitter',[['Tag Number','See Index Sheet'],['Service','See Index Sheet'],['Accuracy',label]])
  root=self.upload(m,'templates','dpt.xlsx',template('Rev A'),'DPT','Diff Pressure Transmitter','Differential Pressure Transmitter')
  original=root['registry'][0]['file']
  p=self.ok(self.c.post('/api/projects',json={'name':'Independent','number':'P1','client':'Test','use_master':True}))['id']
  self.assertEqual(self.state(p)['registry'][0]['file'],original)
  self.assertEqual(self.state(p)['index'],[])
  root=self.upload(m,'templates','dpt.xlsx',template('Rev B'),'DPT','Diff Pressure Transmitter','Differential Pressure Transmitter')
  self.assertNotEqual(root['registry'][0]['file'],original)
  hist=self.ok(self.c.get('/api/p/'+m+'/template-history'))['history']['DPT']
  self.assertEqual(hist[-1]['template']['file'],original)
  self.assertEqual(self.state(p)['registry'][0]['file'],original)
  prev=self.ok(self.c.post('/api/p/'+m+'/template-preview',json={'key':'DPT','revision':hist[-1]['id']}))
  self.assertIn('Rev A',[c['value'] for r in prev['rows'] for c in r])
  restored=self.ok(self.c.post('/api/p/'+m+'/template-restore',json={'state':root,'key':'DPT','revision':hist[-1]['id']}))
  self.assertEqual(restored['registry'][0]['file'],original)
  q=self.new('Existing')
  self.ok(self.c.post('/api/p/'+q+'/master-import',json={'state':self.state(q)}))
  self.assertEqual(self.state(q)['registry'][0]['key'],'DPT')
  idx=make_book('Index',[['Tag','Device Type','Device Desc.','Process Desc.','Operating Pressure (psig)','Custom ID'],['X-PDT-001','PDT','Differential Pressure Transmitter','Air',45,'A']])
  self.upload(q,'index','idx.xlsx',idx)
  st=self.state(q);self.assertEqual(st['allocations'][0]['Template'],'DPT')
  for mode in ['blank','current']:
   response=self.c.get('/api/p/'+q+'/index-export/'+mode)
   self.assertEqual(response.status_code,200,response.text[:200] if response.status_code!=200 else '')
   w=load_workbook(io.BytesIO(response.content));rows=list(w.active.values)
   self.assertIn('Tag Number',rows[0])
   if mode=='current':
    self.assertIn('Operating Pressure (psig)',rows[0])
    self.assertIn('Custom ID',rows[0]);self.assertIn('X-PDT-001',rows[1])
    self.upload(q,'index','export.xlsx',response.content)
    self.assertEqual(self.state(q)['index'][0]['TagNo'],'X-PDT-001')
  self.upload(q,'templates','pg.xlsx',make_book('PG',[['Tag Number','<<TagNo>>']]),'PG','PG','Pressure Gauge')
  published=self.ok(self.c.post('/api/p/'+q+'/publish-master',json={'state':self.state(q)}))
  self.assertEqual(published['added'],1)
  self.assertEqual(self.state(m)['index'],[])
  self.assertEqual({t['key'] for t in self.state(m)['registry']},{'DPT','PG'})
  self.assertEqual({t['key'] for t in self.state(p)['registry']},{'DPT'})
  self.assertEqual(self.state(p)['index'],[])
if __name__=='__main__':unittest.main(argv=[sys.argv[0],'V5.test_master_and_revisions'],verbosity=2)
