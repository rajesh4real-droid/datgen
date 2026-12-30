from pathlib import Path
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Request, Depends
from fastapi.responses import FileResponse, JSONResponse, Response
from starlette.background import BackgroundTask
from fastapi.staticfiles import StaticFiles
from threading import RLock
import json, shutil, uuid, zipfile, os, time, base64, hmac
from urllib.parse import urlsplit, quote, unquote
from engine import *
from automap import automatic, read_index, register_templates, auto_allocate, canonical_key, alias_values
from storage import Store, Missing, Conflict
BASE=Path(__file__).resolve().parent
DATA=Path(os.environ.get('DATASHEET_DATA',str(BASE/'workspace'))).resolve();DATA.mkdir(parents=True,exist_ok=True)
# V4.1 database diagnostics. Both configuration methods are supported:
# 1. DATABASE_URL with a correctly URL-encoded password.
# 2. DATABASE_URL copied unchanged from Supabase (including the password
#    placeholder), plus DATABASE_PASSWORD set to the actual raw password.
# Never print the connection URI, password, or underlying exception text.
DATABASE_URL=os.environ.get('DATABASE_URL','').strip()
DATABASE_PASSWORD=os.environ.get('DATABASE_PASSWORD')
DB_CONFIG_ERROR=''
def database_connection_url(raw,password):
 if not raw:return '', 'DB-01: DATABASE_URL is missing. Add the Supabase Session pooler connection string in Render.'
 if raw.startswith(('"',"'")) or raw.endswith(('"',"'")):
  return '', 'DB-02: Remove surrounding quotation marks from DATABASE_URL.'
 placeholders=('[YOUR-DATABASE-PASSWORD]','[YOUR-PASSWORD]','[PASSWORD]')
 match=next((x for x in placeholders if x in raw),None)
 if match:
  if not password:return '', 'DB-03: DATABASE_URL still contains a password placeholder. Add DATABASE_PASSWORD as a separate Render variable (actual database password, without URL encoding).'
  raw=raw.replace(match,quote(password,safe=''),1)
 elif password is not None:
  return '', 'DB-04: DATABASE_PASSWORD is set, but DATABASE_URL has no password placeholder. Copy the original Session pooler URI with its placeholder, or remove DATABASE_PASSWORD when using a complete URI.'
 try:
  u=urlsplit(raw)
  if u.scheme not in ('postgresql','postgres') or not u.hostname or not u.username or not u.password or not u.path or u.fragment:
   return '', 'DB-05: DATABASE_URL is not a valid PostgreSQL connection URI. Copy it from Supabase Connect > Session pooler.'
  _=u.port
  if u.netloc.count('@')!=1 or re.search(r'%(?![0-9A-Fa-f]{2})',u.password):
   return '', 'DB-06: Invalid password encoding in DATABASE_URL. Use the unchanged Supabase URI with its placeholder and a separate DATABASE_PASSWORD variable.'
  if u.hostname.endswith('.pooler.supabase.com') and (u.port!=5432 or '.' not in u.username):
   return '', 'DB-07: Use the Supabase Session pooler connection string (port 5432 and username containing the project reference).'
 except (ValueError,UnicodeError):
  return '', 'DB-05: Invalid DATABASE_URL format. Copy the original Session pooler URI from Supabase.'
 return raw,''
if DATABASE_URL:
 CONNECTION_URL,DB_CONFIG_ERROR=database_connection_url(DATABASE_URL,DATABASE_PASSWORD)
else:
 CONNECTION_URL=''
store=Store(DATA,CONNECTION_URL)
MAX_FILE=35*1024*1024;MAX_ARCHIVE=65*1024*1024
MASTER_ID="00000000000000000000000000000001"
def classify_database_error(exc):
 # Inspect locally but never echo exception strings; libpq/driver errors may
 # include server details, URI parameters or credentials.
 code=str(getattr(exc,'sqlstate','') or '')
 msg=str(exc).lower()
 if isinstance(exc,(ImportError,ModuleNotFoundError)) or 'no pq wrapper available' in msg:
  return 'DB-08: PostgreSQL driver is missing. Verify requirements.txt includes psycopg[binary]>=3.2,<4, then rebuild and deploy.'
 if code in ('28P01','28000') or 'password authentication failed' in msg or 'authentication failed' in msg or 'wrong password' in msg or 'invalid password' in msg:
  return 'DB-09: PostgreSQL authentication failed. Check the actual Supabase DATABASE_PASSWORD, not the Render application password.'
 if 'tenant or user not found' in msg or 'tenant/user' in msg or 'tenant not found' in msg or 'user not found' in msg:
  return 'DB-10: Supabase pooler could not identify the project or user. Copy the complete Session pooler URI again from the correct project.'
 if code=='42501' or 'permission denied' in msg or 'insufficient privilege' in msg or 'must be owner' in msg:
  return 'DB-11: Database connected, but schema initialization lacks permission. Use the designated database owner account or a role permitted to create the private schema and tables.'
 if code=='3D000' or ('database' in msg and 'does not exist' in msg):
  return 'DB-12: Target database not found. Copy the complete Supabase Session pooler URI, including /postgres.'
 if any(x in msg for x in ('timeout','timed out','could not translate host','name or service not known','nodename nor servname','network is unreachable','connection refused','temporary failure in name resolution','no route to host','could not connect to server')):
  return 'DB-13: Database host is unreachable or timed out. Check Supabase project status, exact pooler host, port 5432, and database network restrictions.'
 if 'ssl' in msg or 'certificate' in msg or 'tls' in msg:
  return 'DB-14: Database TLS connection failed. Check the Supabase endpoint and PostgreSQL driver; TLS remains required.'
 if code in ('53300','57P03','57P01') or any(x in msg for x in ('max client connections','too many connections','database is paused','connection slots','server is starting','database system is starting')):
  return 'DB-15: Database is paused, busy or unavailable. Resume the Supabase project or retry after it becomes healthy.'
 if 'invalid connection option' in msg or 'invalid percent' in msg or 'invalid uri' in msg or 'invalid dsn' in msg or 'missing "=" after' in msg:
  return 'DB-16: PostgreSQL rejected the connection URI. Copy it again from Supabase and use a separate DATABASE_PASSWORD.'
 return 'DB-17: Database connection or initialization failed. Check Supabase database status and current build. Contact support with this diagnostic code (no credentials).'
def storage_ready():
 if os.environ.get('RENDER') and not DATABASE_URL:
  raise HTTPException(503,'DB-01: Configure DATABASE_URL in Render Environment. Persistent storage is required; local temporary storage is not used on Render.')
 if DB_CONFIG_ERROR:raise HTTPException(503,DB_CONFIG_ERROR)
 try:store.init()
 except Exception as e:
  detail=classify_database_error(e)
  print('Datagen database diagnostic: '+detail,flush=True)
  raise HTTPException(503,detail+' No data was written.') from None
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
   if int(request.headers.get('content-length','0'))>(MAX_ARCHIVE+1024*1024 if request.url.path=='/api/projects/restore' else 36*1024*1024):return JSONResponse({'detail':'Request exceeds size limit'},status_code=413)
  except ValueError:return JSONResponse({'detail':'Invalid request size'},status_code=400)
 response=await call_next(request)
 response.headers['Cache-Control']='no-store'
 response.headers['X-Content-Type-Options']='nosniff'
 response.headers['X-Frame-Options']='DENY'
 response.headers['Referrer-Policy']='no-referrer'
 return response
class Workspace:
 def __init__(self,pid):
  if not re.fullmatch(r'[a-f0-9]{32}',pid):raise HTTPException(404,'Invalid project')
  self.pid=pid;self.root=DATA/'cache'/pid;self.files=self.root/'sources';self.files.mkdir(parents=True,exist_ok=True)
 def hydrate(self,st):
  names={t['file'] for t in st.get('registry',[])}
  for n in names:self.source(n)
  return st
 def source(self,name):
  if not isinstance(name,str) or name!=Path(name).name or Path(name).suffix.lower() not in ('.xlsx','.xlsm'):raise ValueError('Invalid template file')
  # Cache is disposable; source keys are immutable per project. DB is authoritative.
  p=self.files/name
  if not p.is_file():
   data=store.blob(self.pid,'source',name);tmp=p.with_suffix(p.suffix+'.tmp');tmp.write_bytes(data);tmp.replace(p)
  return p
 def state(self):
  st=store.get(self.pid)
  for k,v in {'reference':True,'notes':True,'divider':True,'notes_text':'','annex_fields':''}.items():st['options'].setdefault(k,v)
  st.setdefault('type_options',{})
  return st
 def check(self,st,pending=None):
  check(st)
  current=store.get(self.pid)
  if current['_archived']:raise Conflict('Archived projects are read-only. Restore the project first.')
  if st.get('_version')!=current['_version']:raise Conflict('Project changed in another tab. Reopen it before saving.')
  available={r['name'] for r in store.names(self.pid,'source')}
  for t in st['registry']:
   if t['file']!=pending:
    if t['file'] not in available:raise ValueError('Template file is not available in this project: '+t['file'])
    self.source(t['file'])
  return st
 def save(self,st,blobs=()):return store.save(self.pid,st,blobs)
def workspace(pid:str):
 storage_ready()
 w=Workspace(pid)
 try:store.get(pid)
 except Missing:raise HTTPException(404,'Project not found')
 except Exception:raise HTTPException(503,'Persistent database unavailable. Check connection and database status.')
 return w
def scoped_url(pid,path):return '/api/p/'+pid+'/'+path
def fail(e):
 if isinstance(e,HTTPException):raise e
 if isinstance(e,Conflict):raise HTTPException(409,str(e))
 if isinstance(e,Missing):raise HTTPException(404,str(e))
 if type(e).__module__.startswith(('psycopg','sqlite3')):raise HTTPException(503,'Persistent database operation failed. Check connection and storage capacity, then reopen the project.')
 raise HTTPException(400,str(e))
def inspect_zip(b):
 from io import BytesIO
 with zipfile.ZipFile(BytesIO(b)) as z:
  entries=z.infolist()
  if len(entries)>2500 or sum(x.file_size for x in entries)>120*1024*1024:raise ValueError('Excel workbook exceeds expanded size limit')
  if any(x.flag_bits & 1 for x in entries):raise ValueError('Encrypted workbook not supported')

def check(st):
 if not isinstance(st,dict) or not isinstance(st.get('project'),dict) or not isinstance(st.get('options'),dict):raise ValueError('Invalid project state')
 st['options']['output']=''
 for key in ('index','process','parameters','allocations','mappings','registry'):
  if not isinstance(st.get(key),list) or len(st[key])>15000:raise ValueError('Maximum 15,000 rows per data list')
 keys=set()
 for t in st['registry']:
  key=s(t.get('key')).upper()
  if not key or key in keys:raise ValueError('Duplicate or empty template key: '+key)
  keys.add(key)
  n=t.get('file')
  if not isinstance(n,str) or n!=Path(n).name or Path(n).suffix.lower() not in ('.xlsx','.xlsm'):raise ValueError('Invalid template file')
  if not 1<=int(t['capacity'])<=1000:raise ValueError('Capacity must be 1–1000')
  if t.get('layout') not in ('Common','Rows','Positions','Static'):raise ValueError('Invalid template layout')
 for k in ['tagcap','itemcap','firstpage']:
  if not 1<=int(st['options'][k])<=1000:raise ValueError(k+' must be 1–1000')
 if not st['options']['formats'] or not set(st['options']['formats'])<= {'xlsx','pdf'}:raise ValueError('Select Excel or PDF output')
 if st['options'].get('mode') not in ('both','individual','combined'):raise ValueError('Invalid generation type')
 for key,o in st.get('type_options',{}).items():
  if not isinstance(o,dict) or set(o)-{'notes_text','annex_fields','tagcap','itemcap'}:raise ValueError('Invalid instrument-specific settings')
  for k in ('tagcap','itemcap'):
   if k in o and not 1<=int(o[k])<=1000:raise ValueError('Invalid type page capacity')
 return st
def new_state(body):
 with tempfile.TemporaryDirectory() as td:
  root=Path(td);st=sample(root);blobs=[]
  if body.get('demo'):blobs=[('source','sample.xlsx',(root/'sample.xlsx').read_bytes(),{})]
  else:
   for k in ('index','process','parameters','allocations','registry','mappings'):st[k]=[]
   st['files']={};st['project']={k:'' for k in st['project']};st['project'].update(Rev='0',IssueStatus='FOR REVIEW')
   st['options']['formats']=['xlsx'];st['custom_index']=False;st['custom_templates']=False
  if body.get('name'):st['project']['ProjectName']=str(body['name'])[:250]
  if body.get('number'):st['project']['ProjNoCfg']=str(body['number'])[:120]
  if body.get('client'):st['project']['ClientNameCfg']=str(body['client'])[:250]
  st['type_options']={}
  if not s(st['project'].get('ProjectName')):raise ValueError('Enter a project name')
  return check(st),blobs
@app.get('/api/projects')
def projects():
 storage_ready()
 try:return {'projects':[r for r in store.list() if r['id']!=MASTER_ID],'storage':store.mode}
 except Exception as e:fail(e)
@app.post('/api/projects')
def create_project(body:dict):
 storage_ready()
 try:
  st,blobs=new_state(body)
  if body.get('use_master') and not body.get('demo'):
   with lock:
    master=master_state()
    copy_master_config(master,st)
    pid=store.copy(MASTER_ID,check(st),True)
  else:pid=store.create(st,blobs)
  return {'id':pid}
 except Exception as e:fail(e)
@app.post('/api/projects/{pid}/archive')
def archive_project(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  with lock:
   if ctx.pid==MASTER_ID:raise ValueError('The master library cannot be archived.')
   store.archive(ctx.pid,body.get('archived',True))
  return {'ok':True}
 except Exception as e:fail(e)
@app.post('/api/projects/{pid}/duplicate')
def duplicate_project(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  st=ctx.state();only=bool(body.get('templates_only'))
  name=s(body.get('name'))
  if not name:raise ValueError('Enter the new project name')
  if only:
   st['template_history']={}
   st['index']=[];st['allocations']=[];st['process']=[];st['parameters']=[];st['overrides']={};st['index_info']={};st['custom_index']=False;st['explicit_allocations']=False;st['files']={};st['custom_templates']=bool(st['registry']);st['auto_report']=[]
   was_sample=any(t['file']=='sample.xlsx' for t in st['registry']);st['registry']=[t for t in st['registry'] if t['file']!='sample.xlsx'];st['mappings']=[] if was_sample else st['mappings'];st['project']={k:'' for k in st['project']};st['project'].update(Rev='0',IssueStatus='FOR REVIEW')
  st['project'].update(ProjectName=name,ProjNoCfg=s(body.get('number')) or st['project'].get('ProjNoCfg',''))
  if 'client' in body:st['project']['ClientNameCfg']=s(body['client'])
  return {'id':store.copy(ctx.pid,check(st),only)}
 except Exception as e:fail(e)
@app.get('/api/projects/{pid}/backup')
def backup_project(ctx:Workspace=Depends(workspace)):
 try:
  with lock:
   st=ctx.state();tmp=Path(tempfile.mkdtemp(prefix='dsbackup-'));path=tmp/'Project_Backup.zip'
   try:
    listing=[(k,r) for k in ('source','run') for r in store.names(ctx.pid,k)]
    if sum(r['size'] for _,r in listing)>MAX_ARCHIVE:raise ValueError('Project backup exceeds 65 MB. Download and remove old generated runs first.')
    with zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED) as z:
     z.writestr('manifest.json',json.dumps({'format':'datagen-project-v4','state':st,'files':[{'kind':k,**r} for k,r in listing]},default=str))
     for k,r in listing:z.writestr(k+'/'+r['name'],store.blob(ctx.pid,k,r['name']))
    if path.stat().st_size>MAX_ARCHIVE:raise ValueError('Backup exceeds 65 MB.')
    return FileResponse(path,filename=safe(st['project'].get('ProjectName'))+'_Backup.zip',background=BackgroundTask(shutil.rmtree,tmp,ignore_errors=True))
   except:shutil.rmtree(tmp,ignore_errors=True);raise
 except Exception as e:fail(e)
@app.post('/api/projects/restore')
async def restore_project(file:UploadFile=File(...)):
 storage_ready()
 try:
  b=await file.read(MAX_ARCHIVE+1)
  if len(b)>MAX_ARCHIVE:raise ValueError('Backup exceeds 65 MB')
  with zipfile.ZipFile(BytesIO(b)) as z:
   infos=z.infolist()
   if len(infos)>1500 or sum(x.file_size for x in infos)>MAX_ARCHIVE+10*1024*1024 or len(set(z.namelist()))!=len(infos):raise ValueError('Invalid or oversized backup')
   manifest=json.loads(z.read('manifest.json'));st=manifest['state']
   if manifest['format']!='datagen-project-v4':raise ValueError('Select a V4 project backup')
   check(st);st['project']['ProjectName']=s(st['project'].get('ProjectName'))+' (restored)';blobs=[];source_names=set()
   for r in manifest['files']:
    k,n=r['kind'],r['name']
    if k not in ('source','run') or not isinstance(n,str) or n!=Path(n).name or chr(92) in n:raise ValueError('Invalid backup file entry')
    data=z.read(k+'/'+n)
    if k=='source':
     if len(data)>MAX_FILE or Path(n).suffix.lower() not in ('.xlsx','.xlsm'):raise ValueError('Invalid source workbook')
     inspect_zip(data);source_names.add(n)
    else:
     if not re.fullmatch(r'[0-9-]+[a-f0-9]{6}\.zip',n) or len(data)>MAX_ARCHIVE or not zipfile.is_zipfile(BytesIO(data)):raise ValueError('Invalid generated archive')
    blobs.append((k,n,data,r.get('meta',{})))
   if not {t['file'] for t in st['registry']}<=source_names:raise ValueError('Backup is missing template files')
   return {'id':store.create(st,blobs)}
 except Exception as e:fail(e)
@app.get('/api/p/{pid}/state')
def getstate(ctx:Workspace=Depends(workspace)):return ctx.state()
@app.post('/api/p/{pid}/state')
def putstate(st:dict,ctx:Workspace=Depends(workspace)):
 try:
  with lock:ctx.save(ctx.check(st))
  return {'ok':True,'_version':st['_version']}
 except Exception as e:fail(e)
@app.get('/api/p/{pid}/sample-file/{kind}')
def sample_file(kind:str,ctx:Workspace=Depends(workspace)):
 tmp=Path(tempfile.mkdtemp(prefix='dssample-'));st=sample(tmp);p=tmp/('sample_'+safe(kind)+'.xlsx')
 if kind=='templates':return FileResponse(tmp/'sample.xlsx',filename='Sample_Templates.xlsx',background=BackgroundTask(shutil.rmtree,tmp,ignore_errors=True))
 if kind=='mapping':rr=st['mappings']
 elif kind=='parameters':rr=[{'TagNo':'PT-101','DocumentNo':'','InstrumentType':'','Parameter':'RangeHigh','Value':150}]
 elif kind in ['index','allocations']:rr=st[kind]
 else:raise HTTPException(404,'Unknown sample')
 keys=list(rr[0]);tabfile(p,keys,[[r.get(k,'') for k in keys] for r in rr]);return FileResponse(p,filename=p.name,background=BackgroundTask(shutil.rmtree,tmp,ignore_errors=True))
@app.post('/api/p/{pid}/reset')
def reset(body:dict,ctx:Workspace=Depends(workspace)):
 if ctx.pid==MASTER_ID:raise HTTPException(400,'Demo data cannot replace the master library.')
 with lock:
  st,blobs=new_state({'demo':True});st['_version']=body.get('_version');ctx.check(st,pending='sample.xlsx');return ctx.save(st,blobs)
@app.post('/api/p/{pid}/legacy')
def legacy():raise HTTPException(404,'No private workbook is bundled. Upload an authorized test workbook instead.')
@app.post('/api/p/{pid}/import')
async def imp(kind:str=Form(...),file:UploadFile=File(...),sheet:str=Form(''),scope:str=Form(''),type_name:str=Form(''),version:int=Form(...),ctx:Workspace=Depends(workspace)):
 p=None
 try:
  b=await file.read(35*1024*1024+1)
  if len(b)>35*1024*1024:raise ValueError('File exceeds 35 MB limit')
  ext=Path(file.filename or '').suffix.lower()
  if ext not in ['.xlsx','.xlsm']:raise ValueError('Upload an Excel .xlsx or .xlsm file')
  inspect_zip(b)
  with lock:
   st=ctx.state()
   if st['_version']!=version:raise Conflict('Project changed. Reopen it before importing.')
   ctx.check(st);name=uuid.uuid4().hex+'_'+safe(Path(file.filename).stem)[:90]+ext;p=ctx.files/name;p.write_bytes(b);w=workbook(p,True)
   if kind=='legacy':
    st=import_legacy(p,ctx.files);st['_version']=version;st['custom_index']=True;st['explicit_allocations']=True;st['custom_templates']=True
   elif kind in ['templates','cover','taglist','items','notes','divider']:
    # Reuse the approved mappings and registry in the supplied complete legacy generator.
    legacy_sheets={'Instrument_Index','Process_Datasheet','Additional_Parameters','Multi_Tag_List','Field_Mapping','Template_Map','Template_Registry','Schedule_Fields','Control'}
    if kind=='templates' and not sheet and legacy_sheets<=set(w.sheetnames):
     old=import_legacy(p,ctx.files);st['registry']=old['registry'];st['mappings']=old['mappings'];st['labels']=old['labels'];st['legacy']=True;st['custom_templates']=True
    else:
     before=deepcopy(st['registry'])
     register_templates(st,w,name,kind,sheet,file.filename,scope,type_name)
     after={t['key']:t for t in st['registry']}
     for previous in before:
      if previous['key'] in after and after[previous['key']]['file']!=previous['file']:
       archive_template_revision(st,previous)
    if kind in ('cover','notes','divider','items','taglist'):st['options']['tags' if kind=='taglist' else kind]=True
    automatic(st,ctx.files,reallocate=not st.get('explicit_allocations'))
   elif kind=='mapping':
    st['mappings']=[{'token':get(r,'Token'),'source':get(r,'Source','SourceColumn'),'origin':get(r,'Origin') or 'Auto','formula':get(r,'Formula','FormulaTemplate'),'scope':get(r,'Scope','TemplateKey')} for r in records(w[sheet or w.sheetnames[0]])]
    automatic(st,ctx.files)
   elif kind=='index':
    rr,info=read_index(w,sheet);st['index']=rr;st['index_info']=info
    if not st.get('custom_index'):
     st['allocations']=[];was_sample=any(r['file']=='sample.xlsx' for r in st['registry']);st['registry']=[r for r in st['registry'] if r['file']!='sample.xlsx'];st['mappings']=[] if was_sample else st['mappings'];st['explicit_allocations']=False
     for k,v in {'ProjectName':'Sample EPCC Project','ProjNoCfg':'PRJ-001','ClientNameCfg':'Sample client','PackageNo':'INST-DS-PKG-001'}.items():
      if st['project'].get(k)==v:st['project'][k]=''
     for k in ('allocations','templates'):
      if st['files'].get(k) in ('sample.xlsx','Sample Multi-Tag List'):st['files'].pop(k,None)
    st['custom_index']=True
    automatic(st,ctx.files,reallocate=True)
   elif kind in ['process','parameters','allocations']:
    rr=records(w[sheet or w.sheetnames[0]]);st[kind]=[allocation(r) for r in rr] if kind=='allocations' else rr
    if kind=='allocations':st['explicit_allocations']=True
    automatic(st,ctx.files)
   else:raise ValueError('Unknown import type')
   st['files'][kind+('@'+scope.upper() if scope else '')]=file.filename;ctx.check(st,pending=name);return ctx.save(st,[('source',name,b,{'original':file.filename,'kind':kind,'scope':scope})])
 except Exception as e:
  if p is not None:p.unlink(missing_ok=True)
  fail(e)
@app.post('/api/p/{pid}/auto-map')
def auto_map(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  with lock:
   st=ctx.check(body['state']);automatic(st,ctx.files,reallocate=False);ctx.save(ctx.check(st));return st
 except Exception as e:fail(e)
@app.post('/api/p/{pid}/auto-allocate')
def auto_group(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  with lock:
   st=ctx.check(body['state'])
   if not st.get('custom_index'):raise ValueError('Upload your own Instrument Index first, or use the demo allocation list.')
   st['explicit_allocations']=False;st['allocations']=auto_allocate(st,body.get('mode','document'));ctx.save(ctx.check(st));return st
 except Exception as e:fail(e)
@app.post('/api/p/{pid}/validate')
def validate(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  with lock:
   st=ctx.check(body['state']);g,i=plan(st,ctx.files,body.get('selected'));ctx.save(st);return {'_version':st['_version'],'issues':i,'groups':[{k:v[k] for k in ['doc','type','rev','key','rows','items','itemfields','annexfields'] if k in v} for v in g.values()]}
 except Exception as e:fail(e)
@app.post('/api/p/{pid}/template-info')
def template_info(t:dict,ctx:Workspace=Depends(workspace)):
 try:
  ws=workbook(ctx.source(t['file']))[t['sheet']];return {'tokens':sorted(tokens(ws)),'cells':[{'cell':c.coordinate,'value':s(c.value)} for row in ws for c in row if c.value is not None][:350],'rows':ws.max_row,'columns':ws.max_column}
 except Exception as e:fail(e)
@app.post('/api/p/{pid}/preview')
def preview(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  with lock:
   st=ctx.check(body['state']);groups,issues=plan(st,ctx.files,[body['doc']])
   if any(i['level']=='Error' for i in issues):raise ValueError('Resolve validation errors before preview.')
   w=build_doc(groups[body['doc']],st,ctx.files,{});number(w,int(st['options']['firstpage']),len(w.worksheets))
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
   ctx.save(st);return {'_version':st['_version'],'sheets':result}
 except Exception as e:fail(e)
@app.post('/api/p/{pid}/generate')
def gen(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  with lock:
   st=ctx.check(body['state']);selection=body.get('selected');count=sum(1 for r in st['allocations'] if (selection is None or r.get('DocumentNo') in selection) and str(r.get('Generate','Yes')).lower() not in ('no','false','0'))
   if count>500:raise ValueError('Up to 500 allocated tags per generation. Select smaller document groups.')
   run=time.strftime('%Y%m%d-%H%M%S')+'-'+uuid.uuid4().hex[:6]
   with tempfile.TemporaryDirectory(prefix='dsgen-') as td:
    dest=Path(td)/'Instrument Datasheets';idx=generate(st,ctx.files,dest,selection,body.get('preview',False));archive=Path(shutil.make_archive(str(Path(td)/'Instrument_Datasheets'),'zip',dest.parent,dest.name))
    if archive.stat().st_size>MAX_ARCHIVE:raise ValueError('Generated package exceeds 65 MB. Select fewer datasheets.')
    files=[str(p.relative_to(dest)) for p in dest.rglob('*') if p.is_file()]
    meta={'revision':st['project'].get('Rev',''),'documents':len(idx),'files':files,'project_version':st['_version'],'created':datetime.now().isoformat()}
    ctx.save(st,[('run',run+'.zip',archive.read_bytes(),meta)])
    return {'_version':st['_version'],'run':run,'index':idx,'url':scoped_url(ctx.pid,'download/'+run),'files':files}
 except Exception as e:fail(e)
@app.get('/api/p/{pid}/download/{run}')
def download(run:str,ctx:Workspace=Depends(workspace)):
 if not re.fullmatch(r'[0-9-]+[a-f0-9]{6}',run):raise HTTPException(404,'Invalid run')
 try:return Response(store.blob(ctx.pid,'run',run+'.zip'),media_type='application/zip',headers={'Content-Disposition':'attachment; filename="Instrument_Datasheets_'+run+'.zip"'})
 except Exception as e:fail(e)
@app.get('/api/p/{pid}/sources')
def sources(ctx:Workspace=Depends(workspace)):
 try:return [{'name':r['name'],'size':r['size'],**r['meta']} for r in store.names(ctx.pid,'source')]
 except Exception as e:fail(e)
@app.get('/api/p/{pid}/source/{name}')
def download_source(name:str,ctx:Workspace=Depends(workspace)):
 try:
  if name!=Path(name).name or Path(name).suffix.lower() not in ('.xlsx','.xlsm'):raise ValueError('Invalid source file')
  result=store.blob(ctx.pid,'source',name)
  original=next((r['meta'].get('original') for r in store.names(ctx.pid,'source') if r['name']==name),None) or name
  from urllib.parse import quote
  return Response(result,media_type='application/octet-stream',headers={'Content-Disposition':"attachment; filename*=UTF-8''"+quote(original,safe='')})
 except Exception as e:fail(e)
@app.get('/api/p/{pid}/history')
def history(ctx:Workspace=Depends(workspace)):
 try:return [{'run':r['name'][:-4],'url':scoped_url(ctx.pid,'download/'+r['name'][:-4]),'size':r['size'],**r['meta']} for r in store.names(ctx.pid,'run')]
 except Exception as e:fail(e)
@app.post('/api/p/{pid}/history/{run}/delete')
def delete_run(run:str,ctx:Workspace=Depends(workspace)):
 try:
  if ctx.state()['_archived']:raise Conflict('Restore archived project first.')
  if not re.fullmatch(r'[0-9-]+[a-f0-9]{6}',run):raise ValueError('Invalid run')
  store.delete_run(ctx.pid,run+'.zip');return {'ok':True}
 except Exception as e:fail(e)

# V5: the master is a reserved durable workspace. Existing V4 tables and backups
# are unchanged. Projects receive independent copies, never live master pointers.
def master_state():
 try:return store.get(MASTER_ID)
 except Missing:
  st,blobs=new_state({'name':'Master template library'})
  store.create(st,blobs,pid=MASTER_ID)
  return store.get(MASTER_ID)

def copy_master_config(master,st):
 st['registry']=deepcopy([t for t in master['registry'] if t['file']!='sample.xlsx'])
 st['mappings']=deepcopy(master['mappings'])
 st['labels']=deepcopy(master.get('labels',{}))
 st['type_options']=deepcopy(master.get('type_options',{}))
 st['custom_templates']=bool(st['registry'])
 st['template_history']={}
 for k,v in master['options'].items():
  if k not in ('output','combined','formats','mode'):st['options'][k]=deepcopy(v)

@app.post('/api/master')
def open_master(body:dict):
 storage_ready()
 try:
  with lock:master_state()
  return {'id':MASTER_ID}
 except Exception as e:fail(e)

def copy_missing_templates(source_id,source,ctx,st):
 existing={t['key'].upper() for t in st['registry']}
 added=[deepcopy(t) for t in source['registry'] if t['key'].upper() not in existing and t['file']!='sample.xlsx']
 if not added:return st,0
 blobs=[];pending=[]
 try:
  for n in {t['file'] for t in added}:
   data=store.blob(source_id,'source',n)
   new=uuid.uuid4().hex+'_'+safe(Path(n).stem)[:80]+Path(n).suffix
   (ctx.files/new).write_bytes(data);pending.append(new)
   blobs.append(('source',new,data,{'original':next(t.get('original_filename',n) for t in added if t['file']==n),'kind':'Imported template'}))
   for t in added:
    if t['file']==n:t['file']=new
  st['registry'].extend(added);st['custom_templates']=True
  addedkeys={t['key'].upper() for t in added}
  mapkeys={(s(m.get('scope')).upper(),norm(m.get('token'))) for m in st['mappings']}
  for m in source['mappings']:
   k=(s(m.get('scope')).upper(),norm(m.get('token')))
   if k not in mapkeys and (not k[0] or k[0] in addedkeys):
    st['mappings'].append(deepcopy(m));mapkeys.add(k)
  for key,opts in source.get('type_options',{}).items():
   if key.upper() in addedkeys:st.setdefault('type_options',{}).setdefault(key,deepcopy(opts))
  for key,label in source.get('labels',{}).items():st.setdefault('labels',{}).setdefault(key,label)
  automatic(st,ctx.files,reallocate=not st.get('explicit_allocations'))
  check(st)
  return ctx.save(st,blobs),len(added)
 except Exception:
  for name in pending:(ctx.files/name).unlink(missing_ok=True)
  raise

@app.post('/api/p/{pid}/master-import')
def master_import(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  with lock:
   if ctx.pid==MASTER_ID:raise ValueError('Already in master library.')
   st=ctx.check(body['state']);master=master_state()
   return copy_missing_templates(MASTER_ID,master,ctx,st)[0]
 except Exception as e:fail(e)

@app.post('/api/p/{pid}/publish-master')
def publish_master(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  with lock:
   if ctx.pid==MASTER_ID:raise ValueError('Already in master library.')
   source=ctx.check(body['state'])
   master_state();target=Workspace(MASTER_ID);st=target.state()
   target.hydrate(st)
   _,count=copy_missing_templates(ctx.pid,source,target,st)
   return {'added':count}
 except Exception as e:fail(e)

def archive_template_revision(st,t):
 key=t['key'];history=st.setdefault('template_history',{}).setdefault(key,[])
 snapshot={'id':uuid.uuid4().hex,'date':datetime.utcnow().isoformat(timespec='seconds')+'Z','template':deepcopy(t),'mappings':[deepcopy(m) for m in st['mappings'] if s(m.get('scope')).upper()==key.upper()], 'type_options':deepcopy(st.get('type_options',{}).get(key,{}))}
 if len(history)>=100:raise ValueError('Template revision limit (100). Back up the project before replacing more revisions.')
 history.append(snapshot)

@app.get('/api/p/{pid}/template-history')
def template_history(ctx:Workspace=Depends(workspace)):
 st=ctx.state();return {'active':st['registry'],'history':st.get('template_history',{})}

@app.post('/api/p/{pid}/template-restore')
def template_restore(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  with lock:
   st=ctx.check(body['state']);key=s(body.get('key'))
   revision=next((r for r in st.get('template_history',{}).get(key,[]) if r['id']==body.get('revision')),None)
   if not revision:raise Missing('Template revision not found')
   old=next((t for t in st['registry'] if t['key']==key),None)
   if old:archive_template_revision(st,old)
   source=deepcopy(revision['template'])
   ctx.source(source['file'])
   st['registry']=[t for t in st['registry'] if t['key']!=key]+[source]
   st['mappings']=[m for m in st['mappings'] if s(m.get('scope')).upper()!=key.upper()]+deepcopy(revision.get('mappings',[]))
   if not key.startswith('_'):st.setdefault('type_options',{})[key]=deepcopy(revision.get('type_options',{}))
   automatic(st,ctx.files,reallocate=not st.get('explicit_allocations'))
   return ctx.save(ctx.check(st))
 except Exception as e:fail(e)

@app.post('/api/p/{pid}/template-preview')
def source_preview(body:dict,ctx:Workspace=Depends(workspace)):
 try:
  st=ctx.state();t=next((t for t in st['registry'] if t['key']==body.get('key')),None)
  if body.get('revision'):
   r=next((r for r in st.get('template_history',{}).get(body.get('key'),[]) if r['id']==body['revision']),None)
   t=r['template'] if r else None
  if not t:raise Missing('Template not found')
  ws=workbook(ctx.source(t['file']),True)[t['sheet']]
  rows=[]
  # Simplified safe browser preview; original downloaded workbook is unchanged.
  merged={};skip=set()
  for m in ws.merged_cells.ranges:
   if m.min_row>160 or m.min_col>90:continue
   merged[(m.min_row,m.min_col)]=[min(m.max_row,160)-m.min_row+1,min(m.max_col,90)-m.min_col+1]
   skip.update((r,c) for r in range(m.min_row,min(m.max_row,160)+1) for c in range(m.min_col,min(m.max_col,90)+1) if (r,c)!=(m.min_row,m.min_col))
  for r in range(1,min(ws.max_row,160)+1):
   row=[]
   for n in range(1,min(ws.max_column,90)+1):
    if (r,n) in skip:continue
    c=ws.cell(r,n);fc=c.font.color;bg=c.fill.fgColor
    row.append(dict(value=s(c.value),span=merged.get((r,n),[1,1]),bold=c.font.bold,fg='#'+fc.rgb[-6:] if fc and fc.type=='rgb' else '',bg='#'+bg.rgb[-6:] if c.fill.patternType=='solid' and bg.type=='rgb' else '',align=c.alignment.horizontal or 'left'))
   rows.append(row)
  return {'sheet':ws.title,'rows':rows,'truncated':ws.max_row>160 or ws.max_column>90}
 except Exception as e:fail(e)

# Standard index uses canonical field names and preserves unrecognized columns.
# Alias columns with different source values are retained as Original: <header>.
INDEX_FIELDS=['TagNo','DeviceType','InstrumentType','Service','SystemAcronym','Location','EquipmentNo','EquipmentDescription','ControlLoopNumber','AlphaCharacter','LineNo','LineSize','PIDNo','FluidName','FluidState','MinPressure','OperatingPressure','MaxPressure','MinTemp','OperatingTemp','MaxTemp','RangeLow','RangeHigh','DocumentNo','Rev','Notes']
INDEX_ALIASES={'TagNo':'Tag Number','DeviceType':'Device Type','InstrumentType':'Instrument Description','Service':'Service','SystemAcronym':'System Acronym','Location':'Location','EquipmentNo':'Equipment Number','EquipmentDescription':'Equipment Description','ControlLoopNumber':'Control Loop Number','AlphaCharacter':'Alpha Character','LineNo':'Line Number','LineSize':'Line Size','PIDNo':'P&ID No.','FluidName':'Process Fluid','FluidState':'Fluid State','MinPressure':'Min Pressure','OperatingPressure':'Operating Pressure','MaxPressure':'Max Pressure','MinTemp':'Min Temperature','OperatingTemp':'Operating Temperature','MaxTemp':'Max Temperature','RangeLow':'Range Low','RangeHigh':'Range High','DocumentNo':'Datasheet No.','Rev':'Revision','Notes':'Remarks'}
def standard_index(rows):
 canonical={norm(k):k for k in INDEX_FIELDS}
 normalized=[alias_values(r) for r in rows]
 extra=[];headers=list(dict.fromkeys(h for r in rows for h in r))
 used={norm(x) for x in INDEX_ALIASES.values()}
 from automap import canonical as canonical_label
 for h in headers:
  k=canonical_key(h)
  # Preserve unit-labelled columns as-is; unitless canonical values cannot
  # replace the actual unit-labelled engineering inputs.
  if k in canonical and not canonical_label(h)[1] and all(blank(r.get(h)) or s(r.get(h))==s(v.get(k,'')) for r,v in zip(rows,normalized)):continue
  name=h
  if (k in canonical and not canonical_label(h)[1]) or norm(name) in used:name='Original: '+h
  while norm(name) in used:name='Original: '+name
  used.add(norm(name));extra.append((h,name))
 out=[INDEX_ALIASES[k] for k in INDEX_FIELDS]+[n for _,n in extra]
 data=[[v.get(norm(k),'') if not any(canonical_key(h)==norm(k) and canonical_label(h)[1] and not blank(r.get(h)) for h in r) else (next((r[h] for h in r if norm(h)==norm(k) and not blank(r[h])),'')) for k in INDEX_FIELDS]+[r.get(h,'') for h,_ in extra] for r,v in zip(rows,normalized)]
 return out,data

@app.get('/api/p/{pid}/index-export/{mode}')
def export_index(mode:str,ctx:Workspace=Depends(workspace)):
 try:
  if mode not in ('blank','current'):raise ValueError('Invalid index export type')
  rows=[] if mode=='blank' else ctx.state()['index']
  heads,data=standard_index(rows)
  tmp=Path(tempfile.mkdtemp(prefix='dsindex-'));p=tmp/('DatGen_Standard_Index.xlsx' if mode=='blank' else 'DatGen_Instrument_Index.xlsx')
  tabfile(p,heads,data)
  return FileResponse(p,filename=p.name,background=BackgroundTask(shutil.rmtree,tmp,ignore_errors=True))
 except Exception as e:fail(e)

app.mount('/',StaticFiles(directory=BASE/'static',html=True),name='static')
if __name__=='__main__':
 import uvicorn
 uvicorn.run(app,host='0.0.0.0',port=int(os.environ.get('PORT','10000')))
