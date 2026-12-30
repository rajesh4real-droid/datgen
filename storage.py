"""Persistent, project-scoped repository. PostgreSQL on Render, SQLite for local testing.
Only the backend connects to the private database schema; no files or credentials in JS.
"""
from pathlib import Path
from contextlib import contextmanager
from datetime import datetime, timezone
import json, sqlite3, os, uuid

class Conflict(ValueError): pass
class Missing(ValueError): pass
class Store:
 def __init__(self,root,url=None):
  self.root=Path(root);self.root.mkdir(parents=True,exist_ok=True)
  self.url=url or '';self.pg=bool(self.url);self.prefix='datagen_private.' if self.pg else ''
  self.ready=False
 @property
 def mode(self):return 'PostgreSQL (persistent)' if self.pg else 'SQLite (local disk)'
 @contextmanager
 def conn(self):
  if self.pg:
   import psycopg
   c=psycopg.connect(self.url,sslmode='require',connect_timeout=10)
  else:
   c=sqlite3.connect(self.root/'projects.sqlite3',timeout=30)
   c.execute('PRAGMA foreign_keys=ON');c.execute('PRAGMA journal_mode=WAL')
  try:
   yield c;c.commit()
  except BaseException:
   c.rollback();raise
  finally:c.close()
 def q(self,c,sql,args=()):
  return c.execute(sql.replace('@',self.prefix).replace('?', '%s') if self.pg else sql.replace('@',''),args)
 def init(self):
  if self.ready:return
  with self.conn() as c:
   if self.pg:
    c.execute('CREATE SCHEMA IF NOT EXISTS datagen_private')
    c.execute('REVOKE ALL ON SCHEMA datagen_private FROM PUBLIC')
   self.q(c,'CREATE TABLE IF NOT EXISTS @projects (id TEXT PRIMARY KEY, title TEXT NOT NULL, number TEXT NOT NULL, client TEXT NOT NULL, archived INTEGER NOT NULL DEFAULT 0, version INTEGER NOT NULL, updated TEXT NOT NULL, state TEXT NOT NULL)')
   self.q(c,'CREATE TABLE IF NOT EXISTS @blobs (project_id TEXT NOT NULL REFERENCES @projects(id) ON DELETE CASCADE, kind TEXT NOT NULL, name TEXT NOT NULL, content '+('BYTEA' if self.pg else 'BLOB')+' NOT NULL, size INTEGER NOT NULL, meta TEXT NOT NULL, PRIMARY KEY(project_id,kind,name))')
  self.ready=True
 def list(self):
  self.init()
  with self.conn() as c:
   rows=self.q(c,'SELECT id,title,number,client,archived,version,updated FROM @projects ORDER BY updated DESC').fetchall()
  return [dict(zip(['id','title','number','client','archived','version','updated'],r)) for r in rows]
 def get(self,pid):
  self.init()
  with self.conn() as c:r=self.q(c,'SELECT state,version,archived FROM @projects WHERE id=?',(pid,)).fetchone()
  if not r:raise Missing('Project not found')
  st=json.loads(r[0]);st['_version']=r[1];st['_archived']=bool(r[2]);return st
 def names(self,pid,kind):
  self.init()
  with self.conn() as c:rr=self.q(c,'SELECT name,size,meta FROM @blobs WHERE project_id=? AND kind=? ORDER BY name DESC',(pid,kind)).fetchall()
  return [{'name':r[0],'size':r[1],'meta':json.loads(r[2])} for r in rr]
 def blob(self,pid,kind,name):
  self.init()
  with self.conn() as c:r=self.q(c,'SELECT content FROM @blobs WHERE project_id=? AND kind=? AND name=?',(pid,kind,name)).fetchone()
  if not r:raise Missing('File unavailable in this project')
  return bytes(r[0])
 def _write_blob(self,c,pid,kind,name,data,meta=None):
  self.q(c,'INSERT INTO @blobs(project_id,kind,name,content,size,meta) VALUES(?,?,?,?,?,?) ON CONFLICT(project_id,kind,name) DO UPDATE SET content=excluded.content,size=excluded.size,meta=excluded.meta',(pid,kind,name,data,len(data),json.dumps(meta or {},default=str)))
 def _state(self,st):
  p=st['project'];data={k:v for k,v in st.items() if not k.startswith('_')}
  return str(p.get('ProjectName') or 'Untitled project')[:250],str(p.get('ProjNoCfg') or '')[:120],str(p.get('ClientNameCfg') or '')[:250],json.dumps(data,default=str,separators=(',',':'))
 def create(self,st,blobs=(),pid=None):
  self.init();pid=pid or uuid.uuid4().hex;title,num,client,data=self._state(st);now=datetime.now(timezone.utc).isoformat()
  with self.conn() as c:
   self.q(c,'INSERT INTO @projects(id,title,number,client,archived,version,updated,state) VALUES(?,?,?,?,?,?,?,?)',(pid,title,num,client,0,1,now,data))
   for k,n,b,m in blobs:self._write_blob(c,pid,k,n,b,m)
  return pid
 def save(self,pid,st,blobs=()):
  self.init();title,num,client,data=self._state(st);old=st.get('_version')
  if not isinstance(old,int):raise Conflict('Reload the project before saving.')
  now=datetime.now(timezone.utc).isoformat()
  with self.conn() as c:
   r=self.q(c,'UPDATE @projects SET title=?,number=?,client=?,version=version+1,updated=?,state=? WHERE id=? AND version=? AND archived=0',(title,num,client,now,data,pid,old))
   if r.rowcount!=1:raise Conflict('Project changed in another tab or is archived. Reopen it before saving.')
   for k,n,b,m in blobs:self._write_blob(c,pid,k,n,b,m)
  st['_version']=old+1;st['_archived']=False
  return st
 def archive(self,pid,archived):
  self.init()
  with self.conn() as c:
   r=self.q(c,'UPDATE @projects SET archived=?,version=version+1,updated=? WHERE id=?',(int(bool(archived)),datetime.now(timezone.utc).isoformat(),pid))
   if r.rowcount!=1:raise Missing('Project not found')
 def copy(self,pid,st,only_templates=False):
  self.init();new=uuid.uuid4().hex;title,num,client,data=self._state(st)
  with self.conn() as c:
   if not self.q(c,'SELECT id FROM @projects WHERE id=?',(pid,)).fetchone():raise Missing('Project not found')
   self.q(c,'INSERT INTO @projects(id,title,number,client,archived,version,updated,state) VALUES(?,?,?,?,?,?,?,?)',(new,title,num,client,0,1,datetime.now(timezone.utc).isoformat(),data))
   if only_templates:
    for n in {t['file'] for t in st.get('registry',[])}:
     self.q(c,"INSERT INTO @blobs(project_id,kind,name,content,size,meta) SELECT ?,kind,name,content,size,meta FROM @blobs WHERE project_id=? AND kind='source' AND name=?",(new,pid,n))
   else:self.q(c,"INSERT INTO @blobs(project_id,kind,name,content,size,meta) SELECT ?,kind,name,content,size,meta FROM @blobs WHERE project_id=? AND kind='source'",(new,pid))
  return new
 def delete_run(self,pid,name):
  self.init()
  with self.conn() as c:self.q(c,"DELETE FROM @blobs WHERE project_id=? AND kind='run' AND name=?",(pid,name))
