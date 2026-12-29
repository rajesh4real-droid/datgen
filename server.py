from pathlib import Path
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Request
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from threading import RLock
import json, shutil, uuid, zipfile, os, time, base64, hmac
from urllib.parse import urlsplit
from engine import *
BASE=Path(__file__).resolve().parent; DATA=Path(os.environ.get('DATASHEET_DATA',str(BASE/'workspace'))).resolve();DATA.mkdir(parents=True,exist_ok=True);FILES=DATA/'sources';FILES.mkdir(exist_ok=True);STATE=DATA/'project.json';OUT=DATA/'generated';OUT.mkdir(exist_ok=True)
app=FastAPI(title='Instrument Datasheet Generator',docs_url=None,redoc_url=None,openapi_url=None);lock=RLock()
USER=os.environ.get('APP_USERNAME','').strip()
PASSWORD=os.environ.get('APP_PASSWORD','')
@app.get('/healthz')
def health():return {'status':'ok'}
@app.middleware('http')
async def protect(request:Request, call_next):
 if request.url.path=='/healthz' and request.method=='GET':return JSONResponse({'status':'ok'})
 if not USER or len(PASSWORD)<16:
  return JSONResponse({'detail':'Configure APP_USERNAME and APP_PASSWORD (at least 16 characters) in Render Environment.'},status_code=503)
 try:
  scheme, encoded=request.headers.get('Authorization','').split(' ',1)
  supplied=base64.b64decode(encoded,validate=True).decode('utf-8')
  u,p=supplied.split(':',1)
  good=scheme.lower()=='basic' and hmac.compare_digest(u.encode(),USER.encode()) & hmac.compare_digest(p.encode(),PASSWORD.encode())
 except (ValueError,UnicodeError):good=False
 if not good:return JSONResponse({'detail':'Sign in to the generator'},status_code=401,headers={'WWW-Authenticate':'Basic realm="Instrument Datasheet Generator", charset="UTF-8"','Cache-Control':'no-store'})
 if request.method not in ('GET','HEAD','OPTIONS'):
  origin=request.headers.get('origin','');host=request.headers.get('host','')
  if request.headers.get('sec-fetch-site') in ('cross-site','same-site') or (origin and urlsplit(origin).netloc.lower()!=host.lower()):
   return JSONResponse({'detail':'Cross-origin requests are not allowed'},status_code=403)
  # Browser POST must originate from this application; API clients may send Origin explicitly.
  if not origin and request.headers.get('sec-fetch-site')!='same-origin':
   return JSONResponse({'detail':'Missing same-origin request header'},status_code=403)
  try:
   if int(request.headers.get('content-length','0'))>36*1024*1024:return JSONResponse({'detail':'Request exceeds size limit'},status_code=413)
  except ValueError:return JSONResponse({'detail':'Invalid request size'},status_code=400)
 response=await call_next(request)
 response.headers['Cache-Control']='no-store'
 response.headers['X-Content-Type-Options']='nosniff'
 response.headers['X-Frame-Options']='DENY'
 response.headers['Referrer-Policy']='no-referrer'
 return response
def source_path(name):
 if not isinstance(name,str) or name!=Path(name).name or Path(name).suffix.lower() not in ('.xlsx','.xlsm') or not (FILES/name).is_file():raise ValueError('Invalid or unavailable template file')
 return FILES/name
def inspect_zip(b):
 from io import BytesIO
 with zipfile.ZipFile(BytesIO(b)) as z:
  entries=z.infolist()
  if len(entries)>2500 or sum(x.file_size for x in entries)>120*1024*1024:raise ValueError('Excel workbook exceeds expanded size limit')
  if any(x.flag_bits & 1 for x in entries):raise ValueError('Encrypted workbook not supported')

def save(st):
 p=STATE.with_suffix('.tmp');p.write_text(json.dumps(st,indent=2,default=str),encoding='utf-8');p.replace(STATE)
def state():
 if not STATE.exists():save(sample(FILES))
 return json.loads(STATE.read_text(encoding='utf-8'))
def check(st):
 st['options']['output']=''
 for key in ('index','process','parameters','allocations','mappings','registry'):
  if not isinstance(st.get(key),list) or len(st[key])>3000:raise ValueError('Demo supports up to 3000 rows per data list')
 if len(st['allocations'])>500:raise ValueError('Free demo supports up to 500 allocated tags per run')
 for t in st['registry']:
  source_path(t['file'])
  if not 1<=int(t['capacity'])<=1000:raise ValueError('Capacity must be 1–1000')
 for k in ['tagcap','itemcap','firstpage']:
  if not 1<=int(st['options'][k])<=1000:raise ValueError(k+' must be 1–1000')
 if not st['options']['formats'] or not set(st['options']['formats'])<= {'xlsx','pdf'}:raise ValueError('Select Excel or PDF output')
 return st
@app.get('/api/state')
def getstate():return state()
@app.post('/api/state')
def putstate(st:dict):
 try:
  with lock:save(check(st))
  return {'ok':True}
 except Exception as e:raise HTTPException(400,str(e))
@app.get('/api/sample-file/{kind}')
def sample_file(kind:str):
 st=sample(FILES);p=DATA/('sample_'+safe(kind)+'.xlsx')
 if kind=='templates':return FileResponse(FILES/'sample.xlsx',filename='Sample_Templates.xlsx')
 if kind=='mapping':rr=st['mappings']
 elif kind=='parameters':rr=[{'TagNo':'PT-101','DocumentNo':'','InstrumentType':'','Parameter':'RangeHigh','Value':150}]
 elif kind in ['index','allocations']:rr=st[kind]
 else:raise HTTPException(404,'Unknown sample')
 keys=list(rr[0]);tabfile(p,keys,[[r.get(k,'') for k in keys] for r in rr]);return FileResponse(p,filename=p.name)
@app.post('/api/reset')
def reset():
 with lock:st=sample(FILES);save(st);return st
@app.post('/api/legacy')
def legacy():raise HTTPException(404,'No private workbook is bundled. Upload an authorized test workbook instead.')
@app.post('/api/import')
async def imp(kind:str=Form(...),file:UploadFile=File(...),sheet:str=Form('')):
 try:
  b=await file.read(35*1024*1024+1)
  if len(b)>35*1024*1024:raise ValueError('File exceeds 35 MB limit')
  ext=Path(file.filename or '').suffix.lower()
  if ext not in ['.xlsx','.xlsm']:raise ValueError('Upload an Excel .xlsx or .xlsm file')
  inspect_zip(b)
  with lock:
   st=state();name=uuid.uuid4().hex[:8]+'_'+safe(file.filename);p=FILES/name;p.write_bytes(b);w=workbook(p,True)
   if kind=='legacy':st=import_legacy(p,FILES)
   elif kind in ['templates','cover','taglist','items']:
    reg=st['registry'];role={'cover':'_COVER','taglist':'_TAG_LIST','items':'_ITEMS'}.get(kind);titles=[sheet] if sheet else w.sheetnames if kind=='templates' else [w.sheetnames[0]]
    for i,title in enumerate(titles):
     ws=w[title];key=role or title;existing=next((r for r in reg if r['key']==key),{});row=dict(key=key,type=existing.get('type',''),file=name,sheet=title,layout='Static' if kind=='cover' else 'Rows' if kind in ['taglist','items'] else 'Common',capacity=1,start=10,block=1,required='',itemfields='',cells={},defaults={},printmode='Template');reg[:]=[r for r in reg if r['key']!=key];reg.append(row)
   elif kind=='mapping':st['mappings']=[{'token':get(r,'Token'),'source':get(r,'Source','SourceColumn'),'origin':get(r,'Origin') or 'Auto','formula':get(r,'Formula','FormulaTemplate')} for r in records(w[sheet or w.sheetnames[0]])]
   elif kind in ['index','process','parameters','allocations']:
    rr=records(w[sheet or w.sheetnames[0]]);st[kind]=[allocation(r) for r in rr] if kind=='allocations' else rr
   else:raise ValueError('Unknown import type')
   st['files'][kind]=file.filename;save(check(st));return st
 except Exception as e:raise HTTPException(400,str(e))
@app.post('/api/validate')
def validate(body:dict):
 try:
  with lock:
   st=check(body['state']);save(st);g,i=plan(st,FILES,body.get('selected'));return {'issues':i,'groups':[{k:v[k] for k in ['doc','type','rev','key','rows','items','itemfields'] if k in v} for v in g.values()]}
 except Exception as e:raise HTTPException(400,str(e))
@app.post('/api/template-info')
def template_info(t:dict):
 try:
  ws=workbook(source_path(t['file']))[t['sheet']];return {'tokens':sorted(tokens(ws)),'cells':[{'cell':c.coordinate,'value':s(c.value)} for row in ws for c in row if c.value is not None][:350],'rows':ws.max_row,'columns':ws.max_column}
 except Exception as e:raise HTTPException(400,str(e))
@app.post('/api/preview')
def preview(body:dict):
 try:
  with lock:
   st=check(body['state']);save(st);groups,issues=plan(st,FILES,[body['doc']])
   if any(i['level']=='Error' for i in issues):raise ValueError('Resolve validation errors before preview.')
   w=build_doc(groups[body['doc']],st,FILES,{});number(w,int(st['options']['firstpage']),len(w.worksheets))
   result=[]
   for ws in w:
    merged={};skip=set()
    for m in ws.merged_cells.ranges:
     merged[(m.min_row,m.min_col)]=[m.max_row-m.min_row+1,m.max_col-m.min_col+1]
     skip.update((r,c) for r in range(m.min_row,m.max_row+1) for c in range(m.min_col,m.max_col+1) if (r,c)!=(m.min_row,m.min_col))
    rows=[]
    for r in range(1,min(ws.max_row,160)+1):
     row=[]
     for n in range(1,min(ws.max_column,90)+1):
      if (r,n) in skip:continue
      c=ws.cell(r,n);font=c.font;fc=font.color;bg=c.fill.fgColor
      row.append(dict(value=s(c.value),span=merged.get((r,n),[1,1]),bold=font.bold,fg='#'+fc.rgb[-6:] if fc and fc.type=='rgb' else '',bg='#'+bg.rgb[-6:] if c.fill.patternType=='solid' and bg.type=='rgb' else '',align=c.alignment.horizontal or 'left'))
     rows.append(row)
    result.append({'name':ws.title,'rows':rows})
   return {'sheets':result}
 except Exception as e:raise HTTPException(400,str(e))
@app.post('/api/generate')
def gen(body:dict):
 try:
  with lock:
   st=check(body['state']);save(st);run=time.strftime('%Y%m%d-%H%M%S')+'-'+uuid.uuid4().hex[:6];dest=OUT/run/'Instrument Datasheets';idx=generate(st,FILES,dest,body.get('selected'),body.get('preview',False));archive=shutil.make_archive(str(OUT/run/'Instrument_Datasheets'),'zip',dest.parent,dest.name)
   return {'run':run,'index':idx,'url':'/api/download/'+run,'files':[str(p.relative_to(dest)) for p in dest.rglob('*') if p.is_file()]}
 except Exception as e:raise HTTPException(400,str(e))
@app.get('/api/download/{run}')
def download(run:str):
 if not re.fullmatch(r'[0-9-]+[a-f0-9]{6}',run):raise HTTPException(404,'Invalid run')
 p=OUT/run/'Instrument_Datasheets.zip'
 if not p.is_file():raise HTTPException(404,'Output unavailable')
 return FileResponse(p,filename='Instrument_Datasheets_'+run+'.zip')
@app.get('/api/history')
def history():return [{'run':p.parent.name,'url':'/api/download/'+p.parent.name} for p in sorted(OUT.glob('*/Instrument_Datasheets.zip'),reverse=True)]
app.mount('/',StaticFiles(directory=BASE/'static',html=True),name='static')
if __name__=='__main__':
 import uvicorn
 uvicorn.run(app,host='0.0.0.0',port=int(os.environ.get('PORT','10000')))
