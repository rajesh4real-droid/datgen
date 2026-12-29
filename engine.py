"""Template-driven instrument datasheet generation. Source workbooks are read-only."""
from pathlib import Path
from collections import defaultdict, Counter
from copy import copy, deepcopy
from io import BytesIO
from datetime import date, datetime
import re, json, zipfile, shutil, subprocess, sys, os, tempfile
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.drawing.image import Image
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.cell import range_boundaries

TOKEN=re.compile(r'<<\s*([\w .-]+?)(?:\[(\d+)\])?\s*>>')
def norm(v): return re.sub('[^a-z0-9]','',str(v or '').lower())
def val(v): return '' if v is None else v.isoformat() if isinstance(v,(date,datetime)) else v
def s(v): return str(val(v)).strip()
def blank(v): return v is None or s(v)==''
def get(r,*keys):
 d={norm(k):v for k,v in r.items()}
 return next((d[norm(k)] for k in keys if norm(k) in d and not blank(d[norm(k)])),'')
def safe(v): return re.sub(r'[\\/:*?"<>|\x00-\x1f]','_',s(v)).strip('. ')[:125] or 'Untitled'
def records(ws):
 # Prefer a real table, excluding scratch lists and totals.
 bounds=range_boundaries(next(iter(ws.tables.values())).ref) if ws.tables else (1,1,ws.max_column,ws.max_row)
 a,b,c,d=bounds
 if ws.tables and next(iter(ws.tables.values())).totalsRowShown: d-=1
 rows=list(ws.iter_rows(min_row=b,max_row=d,min_col=a,max_col=c,values_only=True));heads=[s(v) for v in rows[0]]
 if not any(heads): return []
 return [{k:val(v) for k,v in zip(heads,row) if k} for row in rows[1:] if any(not blank(v) for v in row)]
def workbook(path,values=False): return load_workbook(path,data_only=values,keep_links=False)
def write_table(ws,heads,rows):
 ws.append(heads)
 for row in rows: ws.append(list(row))
 for c in ws[1]: c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='102E40')
 ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
 for col in ws.columns:
  ws.column_dimensions[col[0].column_letter].width=min(55,max(12,max(len(s(c.value)) for c in col)+2))
 ws.sheet_view.showGridLines=False;ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=0;ws.page_setup.orientation='landscape'
def tabfile(path,heads,rows):
 w=Workbook();write_table(w.active,heads,rows);w.save(path)
def clone(src,dst):
 # Copy editable native sheet geometry, styles, merged cells, print settings and raster images.
 for row in src:
  for c in row:
   if isinstance(c,MergedCell): continue
   t=dst.cell(c.row,c.column,c.value)
   for k in ['font','fill','border','alignment','protection']:setattr(t,k,copy(getattr(c,k)))
   t.number_format=c.number_format
   if c.comment:t.comment=copy(c.comment)
   if c.hyperlink:t._hyperlink=copy(c.hyperlink)
 for k,v in src.column_dimensions.items():
  d=dst.column_dimensions[k]
  for a in ['width','hidden','outlineLevel','collapsed','min','max']:setattr(d,a,getattr(v,a))
 for k,v in src.row_dimensions.items():
  d=dst.row_dimensions[k]
  for a in ['height','hidden','outlineLevel','collapsed']:setattr(d,a,getattr(v,a))
 for r in src.merged_cells.ranges:dst.merge_cells(str(r))
 for k in ['sheet_format','sheet_properties','page_setup','page_margins','print_options','row_breaks','col_breaks','HeaderFooter']:setattr(dst,k,copy(getattr(src,k)))
 dst.page_setup._parent=dst;dst.sheet_view.showGridLines=src.sheet_view.showGridLines
 if src.print_area:dst.print_area=[str(x).split('!')[-1] for x in str(src.print_area).split(',')]
 dst.print_title_rows=src.print_title_rows;dst.print_title_cols=src.print_title_cols
 for im in src._images:
  # Restore the image stream for repeated copying.
  if not hasattr(im,'_raw_copy'):im._raw_copy=im._data()
  obj=Image(BytesIO(im._raw_copy));obj.anchor=deepcopy(im.anchor);dst.add_image(obj)
 return dst

def sample(root):
 root.mkdir(parents=True,exist_ok=True)
 tags=[('PT-101','PT','Pressure Transmitter','CHW supply pressure','MCP-01',0,150,'psig'),('PT-102','PT','Pressure Transmitter','CHW supply pressure','MCP-02',0,150,'psig'),('PT-103','PT','Pressure Transmitter','CHW return pressure','MCP-03',0,300,'psig'),('TT-101','TT','Temperature Transmitter','CHW supply temperature','MCP-01',32,150,'°F'),('TT-102','TT','Temperature Transmitter','CHW supply temperature','MCP-02',32,150,'°F'),('FT-101','FT','Flow Transmitter','CHW main flow','Header',0,900,'USgpm')]
 heads=['TagNo','DeviceType','InstrumentType','Service','EquipmentNo','RangeLow','RangeHigh','Unit']
 rows=[dict(zip(heads,r),FluidName='Water',OutputSignal='4-20 mA HART',SupplyVoltage='24 VDC') for r in tags]
 allocations=[dict(DocumentNo='DS-00'+str(['PT','TT','FT'].index(r['DeviceType'])+1),InstrumentType=r['InstrumentType'],Template=r['DeviceType'],TagNo=r['TagNo'],Position=i+1 if i<3 else i-2 if i<5 else 1,Rev='B',Generate='Yes') for i,r in enumerate(rows)]
 w=Workbook();w.remove(w.active);registry=[]
 for key,typ in [('PT','Pressure Transmitter'),('TT','Temperature Transmitter'),('FT','Flow Transmitter')]:
  ws=w.create_sheet(key);ws.append(['<<ProjectName>>','<<DocumentNo>>']);ws.append([typ+' DATA SHEET','Revision <<Rev>>']);ws.append(['Tag numbers','<<TagNo>>']);ws.append(['Service','<<Service>>']);ws.append(['Process fluid','<<FluidName>>']);ws.append(['Measuring range','<<RangeLow>> to <<RangeHigh>> <<Unit>>']);ws.append(['Output signal','<<OutputSignal>>']);ws.append(['Supply voltage','<<SupplyVoltage>>']);ws.append(['Manufacturer','To be specified']);ws.append(['Page','<<PageNo>> of <<TotalPages>>'])
  ws.column_dimensions['A'].width=30;ws.column_dimensions['B'].width=70
  for row in ws:
   for c in row:c.alignment=Alignment(wrap_text=True,vertical='center');c.border=Border(bottom=Side(style='thin',color='CBD5E1'));c.font=Font(name='Arial',size=11,bold=c.column==1)
   ws.row_dimensions[row[0].row].height=32
  ws['A2'].font=Font(bold=True,size=16,color='087E8B');ws.print_area='A1:B10';ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=1
  registry.append(dict(key=key,type=typ,file='sample.xlsx',sheet=key,layout='Common',capacity=1,start=10,block=1,required='TagNo,InstrumentType',itemfields='RangeLow,RangeHigh,Unit',cells={},defaults={},printmode='OnePage'))
 w.save(root/'sample.xlsx')
 return dict(project={'ProjectName':'Sample EPCC Project','ProjNoCfg':'PRJ-001','ClientNameCfg':'Sample client','PackageNo':'INST-DS-PKG-001','Rev':'B','IssueStatus':'FOR REVIEW','PreparedBy':'','CheckedBy':'','ApprovedBy':'','ContractorCfg':'','UnitNameCfg':'','ProjectLocationCfg':''},index=rows,process=[],parameters=[],allocations=allocations,mappings=[{'token':k,'source':k,'origin':'Auto','formula':''} for k in rows[0]],registry=registry,labels={},files={'index':'Sample Instrument Index','allocations':'Sample Multi-Tag List','templates':'sample.xlsx'},options={'formats':['xlsx','pdf'],'mode':'both','cover':True,'tags':True,'items':True,'tagcap':20,'itemcap':10,'firstpage':1,'numbering':'continuous','include_rev':True,'combined':'Combined Instrument Datasheets','join':'Auto','required':'TagNo,InstrumentType,ProjectName,ProjNoCfg,ClientNameCfg,DocumentNo,Rev,IssueStatus','prefix':'DS','output':''})

def import_legacy(path,root):
 w=workbook(path,True); st=sample(root); name=Path(path).name
 st['index']=[r for r in records(w['Instrument_Index']) if s(get(r,'TagNo','Tag Number','Tag')) != '----'];st['process']=records(w['Process_Datasheet']);st['parameters']=records(w['Additional_Parameters']);st['allocations']=[allocation(r) for r in records(w['Multi_Tag_List'])]
 st['mappings']=[dict(token=get(r,'Token'),source=get(r,'SourceColumn'),origin=get(r,'Origin'),formula=get(r,'FormulaTemplate')) for r in records(w['Field_Mapping'])]
 reg=[];defaultmap=records(w['Template_Map'])
 for r in records(w['Template_Registry']):
  key=get(r,'TemplateKey');sheet=get(r,'SheetName');typ=get(r,'InstrumentType')
  defaults={get(x,'Token'):val(w[get(x,'Default sheet')][get(x,'Default cell')].value) for x in defaultmap if get(x,'Template sheet')==sheet and get(x,'Default sheet') and get(x,'Default cell')}
  reg.append(dict(key=key,type=typ,file=name,sheet=sheet,layout=get(r,'Layout'),capacity=int(get(r,'Capacity') or 1),start=int(get(r,'RepeatStartRow') or 1),block=int(get(r,'BlockHeight') or 1),required=get(r,'RequiredFields'),itemfields='LineSize,FluidName,FluidState,MinTemp,MaxTemp,MaxPressure' if key=='TT' else '',cells={},defaults=defaults,printmode='OnePage'))
 st['legacy']=True;st['registry']=reg; st['labels']={get(r,'TemplateKey')+'|'+get(r,'Field'):get(r,'Label') for r in records(w['Schedule_Fields'])};c=w['Control'];st['project'].update({k:val(c[f'C{i}'].value) for k,i in [('ProjectName',3),('ClientNameCfg',4),('ProjNoCfg',10),('ContractorCfg',11),('UnitNameCfg',12),('ProjectLocationCfg',13),('Rev',19),('PreparedBy',6),('CheckedBy',21),('ApprovedBy',22),('IssueStatus',23)]});st['options']['tagcap']=int(c['C14'].value or 24);st['files']={k:name for k in ['index','process','parameters','allocations','templates','cover','mapping']};return st

def allocation(r):return dict(DocumentNo=get(r,'DocumentNo','Datasheet No.','Datasheet'),InstrumentType=get(r,'InstrumentType','Instrument Type'),Template=get(r,'Template','TemplateKey'),TagNo=get(r,'TagNo','Tag Number','Tag'),Position=get(r,'Position'),Rev=get(r,'Rev','Revision'),Generate=get(r,'Generate') or 'Yes')

def fields(t):return [x.strip() for x in s(t).split(',') if x.strip()]
def tokens(ws):return {m.group(1).strip()+(f'[{m.group(2)}]' if m.group(2) else '') for row in ws for c in row if isinstance(c.value,str) for m in TOKEN.finditer(c.value)}
def plan(st,root,selected=None):
 issues=[];groups={};idx={};proctag=defaultdict(list);procdoc=defaultdict(list)
 def issue(level,text,doc='',tag=''):issues.append(dict(level=level,message=text,document=doc,tag=tag))
 for r in st['index']:
  tag=s(get(r,'TagNo','Tag Number','Tag')).upper()
  if not tag:issue('Error','Instrument Index row has no tag');continue
  if tag in idx:issue('Error','Duplicate master tag',tag=tag)
  else:idx[tag]=r
 for r in st['process']:
  t=s(get(r,'TagNo','Tag','Tag Number')).upper();d=s(get(r,'DocumentNo','Datasheet','Datasheet No.')).upper()
  if t:proctag[t].append(r)
  if d:procdoc[d].append(r)
 reg={s(r['key']).upper():r for r in st['registry']};wb={};known={norm(k) for k in st['project']}|{'tagno','tag','documentno','rev','instrumenttype','prepareddate','tagcount','itemcount','pageno','totalpages','itemref','quantity'}
 for r in st['allocations']:
  a=allocation(r);doc=s(a['DocumentNo']);tag=s(a['TagNo']).upper();key=s(a['Template']).upper()
  if s(a['Generate']).lower() in ['no','false','0'] or (selected is not None and doc not in selected):continue
  if not doc:issue('Error','Missing datasheet number',tag=tag);continue
  if key not in reg or key.startswith('_'):issue('Error','Missing instrument template '+key,doc,tag);continue
  if tag not in idx:issue('Error','Tag not found in Instrument Index',doc,tag);continue
  t=reg[key];typ=s(a['InstrumentType'] or t['type']);rev=s(a['Rev'] or st['project'].get('Rev'));g=groups.setdefault(doc,dict(doc=doc,type=typ,rev=rev,key=key,template=t,rows=[],items=[]))
  if (g['type'],g['rev'],g['key'])!=(typ,rev,key):issue('Error','Mixed instrument type, template or revision',doc,tag);continue
  if t['type'] and norm(t['type'])!=norm(typ):issue('Error','Template type does not match allocation',doc,tag)
  it=get(idx[tag],'InstrumentType','Device Desc.');dev=get(idx[tag],'DeviceType','Device Type');
  if it and norm(it)!=norm(typ) and norm(dev)!=norm(key):issue('Error','Master instrument type mismatch',doc,tag)
  try: pos=int(a['Position']);assert pos>0 and float(a['Position'])==pos
  except (ValueError,TypeError,AssertionError):issue('Error','Position must be a positive integer',doc,tag);continue
  if any(x['_position']==pos or x['tagno'].upper()==tag for x in g['rows']):issue('Error','Duplicate tag or position in datasheet',doc,tag);continue
  join=st['options'].get('join','Auto'); pr=procdoc[doc.upper()] if join=='Document' else proctag[tag] or (procdoc[doc.upper()] if join=='Auto' else [])
  if len(pr)>1:issue('Error','Multiple matching process rows',doc,tag)
  proc=pr[0] if pr else {};raw={norm(k):v for k,v in proc.items()};raw.update({norm(k):v for k,v in idx[tag].items() if not blank(v)})
  values={**{norm(k):v for k,v in t.get('defaults',{}).items()},**raw};known.update(raw);known.update(norm(k) for k in t.get('defaults',{}))
  for m in st['mappings']:
   tok=norm(m.get('token'));src=norm(m.get('source'));origin=norm(m.get('origin'));source={norm(k):v for k,v in (idx[tag] if origin=='instrumentindex' else proc if origin=='processdatasheet' else {**proc,**idx[tag]}).items() if not blank(v)};v=source.get(src,raw.get(src,''));f=s(m.get('formula'))
   if f:v=re.sub(r'\{([^{}]+)\}',lambda q:s(source.get(norm(q.group(1)),raw.get(norm(q.group(1)),''))),f)
   if tok:known.add(tok)
   if tok and not blank(v):values[tok]=v
  pars=[]
  for p in st['parameters']:
   pt=s(get(p,'TagNo','Tag Number','Tag'));pd=s(get(p,'DocumentNo','Datasheet No.'));pi=s(get(p,'InstrumentType'));param=get(p,'Parameter','ParameterName');pv=get(p,'Value','ParameterValue')
   if (pt and pt.upper()!=tag) or (pd and pd.upper()!=doc.upper()) or (pi and norm(pi)!=norm(typ)):continue
   if param:pars.append((4*bool(pt)+2*bool(pd)+bool(pi),norm(param),pv))
   elif pt:
    pars.extend((4,norm(k),v) for k,v in p.items() if norm(k) not in ['tagno','tag','tagnumber','documentno','instrumenttype'])
  for _,k,v in sorted(pars,key=lambda z:z[0]):
   known.add(k)
   if not blank(v):values[k]=v
  if st.get('legacy') and blank(values.get('maxpressure')) and not blank(values.get('maxpressurepsig')):values['maxpressure']=values['maxpressurepsig']
  values.update({norm(k):v for k,v in st['project'].items()});values.update(tagno=s(a['TagNo']),tag=s(a['TagNo']),documentno=doc,rev=rev,instrumenttype=typ,prepareddate=date.today().isoformat(),_position=pos)
  for k,v in st.get('overrides',{}).get(doc+'|'+tag,{}).items():values[norm(k)]=v;known.add(norm(k))
  for fld in fields(st['options'].get('required',''))+fields(t.get('required','')):
   if blank(values.get(norm(fld))) or s(values.get(norm(fld))).upper()=='TBC':issue('Error','Missing mandatory field '+fld,doc,tag)
  g['rows'].append(values)
 if not groups:issue('Error','No enabled datasheet allocations selected')
 memberships=defaultdict(set)
 for doc,g in groups.items():
  for r in g['rows']:memberships[s(r['tagno']).upper()].add(doc)
 for tag,docs in memberships.items():
  if len(docs)>1:issue('Warning','Tag allocated to more than one datasheet: '+', '.join(sorted(docs)),tag=tag)
 for role,enabled in [('_COVER',st['options'].get('cover')),('_TAG_LIST',st['options'].get('tags')),('_ITEMS',st['options'].get('items'))]:
  if enabled and role in reg:
   t=reg[role]
   try:
    if t['file'] not in wb:wb[t['file']]=workbook(root/t['file'])
    ws=wb[t['file']][t['sheet']]
    if role!='_COVER' and (int(t['start'])<1 or int(t['block'])<1 or int(t['start'])+int(t['capacity'])*int(t['block'])-1>ws.max_row):issue('Error','Invalid repeat range for '+role)
   except Exception as e:issue('Error','Cannot read '+role+': '+str(e))
 for doc,g in groups.items():
  t=g['template'];g['rows'].sort(key=lambda x:x['_position']);
  try:
   if t['file'] not in wb:wb[t['file']]=workbook(root/t['file'])
   ws=wb[t['file']][t['sheet']];ts=tokens(ws)|set(t.get('cells',{}).values());cap=int(t['capacity']);assert 1<=cap<=1000
   for c,v in t.get('cells',{}).items():ws[c] # address validation
   for tok in ts:
    k=norm(tok.split('[')[0]);
    if k not in known and not any(k in r for r in g['rows']):issue('Error','Unmapped placeholder '+tok,doc)
    if '[' in tok and int(tok.split('[')[1][:-1])>cap:issue('Error','Placeholder slot exceeds capacity: '+tok,doc)
   if t['layout']=='Positions' and not any('[' in x for x in ts):issue('Error','Positions layout needs indexed placeholders',doc)
   if t['layout']=='Rows' and (int(t['start'])<1 or int(t['block'])<1 or int(t['start'])+cap*int(t['block'])-1>ws.max_row):issue('Error','Invalid row capacity or template repeat block',doc)
  except Exception as e:issue('Error','Template cannot be read: '+str(e),doc);continue
  itemkeys=list(dict.fromkeys(fields(t.get('itemfields'))+[tok.split('[')[0] for tok in sorted(ts) if norm(tok.split('[')[0]) not in {'tagno','tag','service','location','equipmentno','pidno','serialno','documentno','instrumenttype','pageno','totalpages','rev','prepareddate','tagcount','itemcount','itemref','quantity'} and len({s(r.get(norm(tok.split('[')[0]))) for r in g['rows']})>1]));g['itemfields']=itemkeys
  signatures={}
  for r in g['rows']:
   sig=tuple(s(r.get(norm(f))) or 'TBC' for f in itemkeys)
   if sig not in signatures:ref=f'I{len(signatures)+1:02}';it={'ItemRef':ref,'Quantity':0,**dict(zip(itemkeys,sig))};signatures[sig]=it;g['items'].append(it)
   it=signatures[sig];it['Quantity']+=1;r['itemref']=it['ItemRef']
  if t['layout']=='Common' and len(g['items'])>1 and not st['options'].get('items'):issue('Error','Enable unique-item schedule for varying technical values',doc)
  if t['layout']=='Common' and len(g['rows'])>1 and not st['options'].get('tags'):issue('Error','Enable tag listing for common datasheet',doc)
  if any(blank(r.get(norm(k))) for r in g['rows'] for k in itemkeys):issue('Warning','Some item fields missing; output will show TBC',doc)
 return groups,issues

def aggregate(g,st):
 rows=g['rows'];out={}
 for k in set().union(*(r.keys() for r in rows)):
  v=[r.get(k,'') for r in rows];unique={s(x) for x in v}
  out[k]=v[0] if len(unique)==1 else 'See Tag Listing' if k in {'tagno','tag','service','location','equipmentno','pidno','serialno'} else 'See Item Schedule'
 if len(rows)>1:out['tagno']=out['tag']='See Tag Listing'
 out.update(tagcount=len(rows),itemcount=len(g['items']));return out

def fill(ws,values,slot=None,only=None,skip=None):
 for row in ws:
  for c in row:
   if isinstance(c,MergedCell) or not isinstance(c.value,str) or '<<' not in c.value:continue
   if only and not only(c):continue
   if skip and skip(c):continue
   def lookup(m):
    k=norm(m[1]);r=slot.get(int(m[2]),{}) if m[2] and slot is not None else values
    v=r.get(k,'')
    if k in {'pageno','totalpages'} and k not in values:return m[0]
    return '' if slot is not None and m[2] and not r else v if not blank(v) or v==' ' else 'TBC' if values else ''
   m=TOKEN.fullmatch(c.value)
   if m:c.value=lookup(m)
   else:c.value=TOKEN.sub(lambda m:s(lookup(m)),c.value)

def new_sheet(w,name):
 base=safe(name)[:31];n=base;i=2
 while n in w.sheetnames:n=base[:27]+f'-{i}';i+=1
 return w.create_sheet(n)

def copy_template(w,root,t,name,cache):
 if t['file'] not in cache:cache[t['file']]=workbook(root/t['file'])
 src=cache[t['file']][t['sheet']];ws=clone(src,new_sheet(w,name))
 for addr,tok in t.get('cells',{}).items():ws[addr]='<<'+tok+'>>'
 if t.get('printmode')=='OnePage':ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=1
 return ws

def repeated(ws,t,rowvalues,common):
 start=int(t['start']);block=int(t['block']);cap=int(t['capacity']);end=start+block-1
 proto=[(c.row-start,c.column,c.value,copy(c._style)) for row in ws.iter_rows(min_row=start,max_row=end) for c in row if not isinstance(c,MergedCell) and isinstance(c.value,str) and TOKEN.search(c.value)]
 merges=[(r.min_row-start,r.max_row-start,r.min_col,r.max_col) for r in ws.merged_cells.ranges if r.min_row>=start and r.max_row<=end]
 for i in range(cap):
  shift=i*block
  for ro,co,v,style in proto:
   dest=ws.cell(start+shift+ro,co)
   if isinstance(dest,MergedCell):raise ValueError('Repeat block targets a merged slave cell')
   dest.value=v;dest._style=copy(style)
  for a,b,c,d in merges:
   address=f'{ws.cell(start+shift+a,c).coordinate}:{ws.cell(start+shift+b,d).coordinate}'
   if address not in ws.merged_cells:ws.merge_cells(address)
  rr=rowvalues.get(i+1,{})
  fill(ws,({**common,**rr} if rr else {}),only=lambda c: start+shift<=c.row<start+shift+block)
 fill(ws,common,skip=lambda c:start<=c.row<start+cap*block)

def build_doc(g,st,root,cache):
 w=Workbook();w.remove(w.active);t=g['template'];common=aggregate(g,st);reg={x['key'].upper():x for x in st['registry']};opts=st['options'];doc=g['doc']
 if opts['cover']:
  if '_COVER' in reg:ws=copy_template(w,root,reg['_COVER'],'Cover',cache);fill(ws,common)
  else:
   ws=new_sheet(w,'Cover');write_table(ws,['PROJECT COVER','Value'],[(k,common.get(norm(k),'')) for k in ['ProjectName','ProjNoCfg','ClientNameCfg','DocumentNo','InstrumentType','Rev','IssueStatus','TagCount','ItemCount','PreparedBy']]);ws.page_setup.fitToHeight=1
 if t['layout']=='Common':ws=copy_template(w,root,t,'Datasheet',cache);fill(ws,common)
 else:
  cap=int(t['capacity']);buckets=defaultdict(dict)
  for r in g['rows']:buckets[(r['_position']-1)//cap][(r['_position']-1)%cap+1]=r
  for p,rr in sorted(buckets.items()):
   ws=copy_template(w,root,t,'Datasheet '+str(p+1),cache)
   if t['layout']=='Rows':repeated(ws,t,rr,common)
   elif t['layout']=='Positions':fill(ws,common,rr)
   else:raise ValueError('Unknown layout '+t['layout'])
 if opts['tags']:
  cap=int(opts['tagcap']);tt=reg.get('_TAG_LIST');cap=int(tt['capacity']) if tt else cap
  for offset in range(0,len(g['rows']),cap):
   tags=g['rows'][offset:offset+cap]
   if tt:ws=copy_template(w,root,tt,'Tags '+str(offset//cap+1),cache);repeated(ws,tt,{i+1:r for i,r in enumerate(tags)},common)
   else:
    ws=new_sheet(w,'Tags '+str(offset//cap+1));write_table(ws,['Tag Number','Item Ref','Service','Equipment','Location','P&ID'],[[r.get(k,'') for k in ['tagno','itemref','service','equipmentno','location','pidno']] for r in tags]);ws.page_setup.fitToHeight=1
 if opts['items']:
  tt=reg.get('_ITEMS');cap=int(tt['capacity']) if tt else int(opts['itemcap']);keys=g['itemfields'];labels=[st['labels'].get(g['key']+'|'+k,st['labels'].get('*|'+k,k)) for k in keys];slots=6 if tt else max(1,len(keys))
  for offset in range(0,len(g['items']),cap):
   for panel in range(0,max(1,len(keys)),slots):
    kk=keys[panel:panel+slots];ll=labels[panel:panel+slots];items=g['items'][offset:offset+cap]
    if tt:
     ws=copy_template(w,root,tt,f'Items {offset//cap+1}-{panel//slots+1}',cache);cv={**common,**{f'fieldlabel{i+1}':ll[i] if i<len(ll) else ' ' for i in range(slots)}}
     rr={i+1:{'itemref':r['ItemRef'],'quantity':r['Quantity'],**{f'fieldvalue{j+1}':r[k] for j,k in enumerate(kk)},**{f'fieldvalue{j+1}':' ' for j in range(len(kk),slots)}} for i,r in enumerate(items)};repeated(ws,tt,rr,cv)
    else:
     ws=new_sheet(w,'Items '+str(offset//cap+1));write_table(ws,['Item Ref','Quantity']+ll,[[r['ItemRef'],r['Quantity']]+[r[k] for k in kk] for r in items]);ws.page_setup.fitToHeight=1
 return w

def number(w,start,total):
 for i,ws in enumerate(w.worksheets):
  # Avoid a second pass touching non-page tokens.
  for row in ws:
   for c in row:
    if isinstance(c.value,str):c.value=re.sub(r'<<\s*(PageNo|TotalPages)\s*>>',lambda m:str(start+i if m[1]=='PageNo' else total),c.value,flags=re.I)
  if not ws.oddFooter.right.text:ws.oddFooter.right.text='Page &P of &N'
  ws.page_setup.firstPageNumber=start+i;ws.page_setup.useFirstPageNumber=True

def pdf_convert(src,dest):
 if sys.platform=='win32':
  try:
   import win32com.client, pythoncom
   pythoncom.CoInitialize();excel=win32com.client.DispatchEx('Excel.Application');excel.Visible=False;excel.DisplayAlerts=False;excel.AutomationSecurity=3
   try:
    book=excel.Workbooks.Open(str(src.resolve()),UpdateLinks=0,ReadOnly=True)
    try:book.ExportAsFixedFormat(0,str(dest.resolve()))
    finally:book.Close(False)
   finally:excel.Quit();pythoncom.CoUninitialize()
   if dest.is_file():return
  except Exception as e: last=str(e)
 exe=shutil.which('soffice') or shutil.which('libreoffice')
 if not exe and sys.platform=='win32':
  p=Path(os.environ.get('ProgramFiles','C:/Program Files'))/'LibreOffice/program/soffice.exe';exe=str(p) if p.exists() else None
 if not exe:raise RuntimeError('PDF export requires installed desktop Excel (Windows) or LibreOffice.')
 with tempfile.TemporaryDirectory() as profile:
  cmd=[exe,'-env:UserInstallation='+Path(profile).as_uri(),'--headless','--convert-to','pdf','--outdir',str(dest.parent),str(src)]
  try:result=subprocess.run(cmd,capture_output=True,text=True,timeout=120)
  except subprocess.TimeoutExpired:raise RuntimeError('PDF conversion timed out. Close stalled office applications or select Excel only.')
  actual=dest.parent/(src.stem+'.pdf')
  if not actual.exists():raise RuntimeError('Office PDF conversion failed: '+(result.stderr or result.stdout)[-300:])
  if actual!=dest:actual.replace(dest)

def generate(st,root,out,selected=None,preview=False):
 groups,issues=plan(st,root,selected)
 if any(i['level']=='Error' for i in issues):raise ValueError('Validation failed. Review errors before generation.')
 out.mkdir(parents=True,exist_ok=True);cache={};docs=[];o=st['options'];formats=o['formats'];mode=o['mode'];current=int(o['firstpage']);idx=[]
 for g in groups.values():docs.append((g,build_doc(g,st,root,cache)))
 pages=sum(len(w.worksheets) for _,w in docs); indexpages=max(1,(len(docs)+29)//30);total=pages+indexpages
 for g,w in docs:
  count=len(w.worksheets);idx.append([g['doc'],g['type'],g['rev'],len(g['rows']),len(g['items']),current+indexpages,count]);current+=count
 for i,(g,w) in enumerate(docs):
  start=idx[i][5]-indexpages if o['numbering']=='continuous' else int(o['firstpage']);number(w,start,pages if o['numbering']=='continuous' else len(w.worksheets))
 reports=out/'Generation Reports';reports.mkdir(exist_ok=True);heads=['Datasheet No.','Instrument Type','Revision','Tag Count','Unique Items','Combined Start Page','Page Count']
 tabfile(reports/'Datasheet Index.xlsx',heads,idx);tabfile(reports/'Validation Report.xlsx',['Level','Datasheet','Tag','Message'],[[i['level'],i['document'],i['tag'],i['message']] for i in issues] or [['Pass','','','No blocking validation issues']])
 # Generate intermediate XLSX even when only PDF requested.
 with tempfile.TemporaryDirectory() as td:
  temp=Path(td);used=set();pdf_errors=[]
  if mode in ['individual','both'] or preview:
   for g,w in docs:
    stem=safe(g['doc']+' - '+g['type']+(' - Rev '+g['rev'] if o['include_rev'] else ''));suffix=2;base=stem
    while stem.lower() in used:stem=base+f'-{suffix}';suffix+=1
    used.add(stem.lower());src=temp/(stem+'.xlsx');w.save(src)
    if 'xlsx' in formats or preview or pdf_errors:(out/'Excel').mkdir(exist_ok=True);shutil.copyfile(src,out/'Excel'/src.name)
    if 'pdf' in formats and not preview and not pdf_errors:
     (out/'PDF').mkdir(exist_ok=True)
     try:pdf_convert(src,out/'PDF'/(stem+'.pdf'))
     except Exception as e:pdf_errors.append(str(e));(out/'Excel').mkdir(exist_ok=True);shutil.copyfile(src,out/'Excel'/src.name)
  if mode in ['combined','both'] and not preview:
   cw=Workbook();cw.remove(cw.active)
   for off in range(0,len(idx),30):
    ws=new_sheet(cw,'Datasheet Index '+str(off//30+1));write_table(ws,heads,idx[off:off+30]);ws.page_setup.fitToHeight=1
   # Rebuild copies from fresh templates to assign combined numbering correctly.
   for i,(g,_) in enumerate(docs):
    w=build_doc(g,st,root,cache);number(w,idx[i][5] if o['numbering']=='continuous' else int(o['firstpage']),total if o['numbering']=='continuous' else len(w.worksheets))
    for ws in w:clone(ws,new_sheet(cw,g['doc']+' '+ws.title))
   target=out/'Combined Datasheets';target.mkdir(exist_ok=True);stem=safe(o['combined']);src=temp/(stem+'.xlsx');cw.save(src)
   if 'xlsx' in formats:shutil.copyfile(src,target/src.name)
   if 'pdf' in formats and not pdf_errors:
    try:pdf_convert(src,target/(stem+'.pdf'))
    except Exception as e:pdf_errors.append(str(e))
   if pdf_errors and 'xlsx' not in formats:shutil.copyfile(src,target/src.name)
  if pdf_errors:
   (reports/'PDF Export Warning.txt').write_text('PDF export stopped: '+pdf_errors[0]+'\nExcel copies are retained where available.',encoding='utf-8')
 return idx
