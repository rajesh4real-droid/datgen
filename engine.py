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
def norm(v): return re.sub('[^a-z0-9]','',str(v if v is not None else '').lower().replace('²','2').replace('³','3'))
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
 dst.page_setup._parent=dst;dst.views=copy(src.views)
 dst.data_validations=deepcopy(src.data_validations);dst.conditional_formatting=deepcopy(src.conditional_formatting)
 dst.sheet_view.showGridLines=src.sheet_view.showGridLines;dst._native_template=True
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
 return dict(project={'ProjectName':'Sample EPCC Project','ProjNoCfg':'PRJ-001','ClientNameCfg':'Sample client','PackageNo':'INST-DS-PKG-001','Rev':'B','IssueStatus':'FOR REVIEW','PreparedBy':'','CheckedBy':'','ApprovedBy':'','ContractorCfg':'','UnitNameCfg':'','ProjectLocationCfg':''},index=rows,process=[],parameters=[],allocations=allocations,mappings=[{'token':k,'source':k,'origin':'Auto','formula':''} for k in rows[0]],registry=registry,labels={},files={'index':'Sample Instrument Index','allocations':'Sample Multi-Tag List','templates':'sample.xlsx'},options={'formats':['xlsx','pdf'],'mode':'both','cover':True,'tags':True,'items':False,'reference':True,'notes':True,'divider':True,'notes_text':'','annex_fields':'','tagcap':20,'itemcap':10,'firstpage':1,'numbering':'continuous','include_rev':True,'combined':'Combined Instrument Datasheets','join':'Auto','required':'TagNo,InstrumentType,ProjectName,ProjNoCfg,ClientNameCfg,DocumentNo,Rev,IssueStatus','prefix':'DS','output':''})

def import_legacy(path,root):
 w=workbook(path,True); st=sample(root); name=Path(path).name
 st['index']=[r for r in records(w['Instrument_Index']) if s(get(r,'TagNo','Tag Number','Tag')) != '----'];st['process']=records(w['Process_Datasheet']);st['parameters']=records(w['Additional_Parameters']);st['allocations']=[allocation(r) for r in records(w['Multi_Tag_List'])]
 st['mappings']=[dict(token=get(r,'Token'),source=get(r,'SourceColumn'),origin=get(r,'Origin'),formula=get(r,'FormulaTemplate')) for r in records(w['Field_Mapping'])]
 reg=[];defaultmap=records(w['Template_Map'])
 for r in records(w['Template_Registry']):
  key=get(r,'TemplateKey');sheet=get(r,'SheetName');typ=get(r,'InstrumentType')
  defaults={get(x,'Token'):val(w[get(x,'Default sheet')][get(x,'Default cell')].value) for x in defaultmap if get(x,'Template sheet')==sheet and get(x,'Default sheet') and get(x,'Default cell')}
  reg.append(dict(key=key,type=typ,file=name,sheet=sheet,layout=get(r,'Layout'),capacity=int(get(r,'Capacity') or 1),start=int(get(r,'RepeatStartRow') or 1),block=int(get(r,'BlockHeight') or 1),required=get(r,'RequiredFields'),itemfields='LineSize,FluidName,FluidState,MinTemp,MaxTemp,MaxPressure' if key=='TT' else '',cells={},defaults=defaults,printmode='OnePage'))
 st['legacy']=True;st['options']['items']=True;st['registry']=reg; st['labels']={get(r,'TemplateKey')+'|'+get(r,'Field'):get(r,'Label') for r in records(w['Schedule_Fields'])};c=w['Control'];st['project'].update({k:val(c[f'C{i}'].value) for k,i in [('ProjectName',3),('ClientNameCfg',4),('ProjNoCfg',10),('ContractorCfg',11),('UnitNameCfg',12),('ProjectLocationCfg',13),('Rev',19),('PreparedBy',6),('CheckedBy',21),('ApprovedBy',22),('IssueStatus',23)]});st['options']['tagcap']=int(c['C14'].value or 24);st['files']={k:name for k in ['index','process','parameters','allocations','templates','cover','mapping']};return st

def allocation(r):return dict(DocumentNo=get(r,'DocumentNo','Datasheet No.','Datasheet'),InstrumentType=get(r,'InstrumentType','Instrument Type'),Template=get(r,'Template','TemplateKey'),TagNo=get(r,'TagNo','Tag Number','Tag'),Position=get(r,'Position'),Rev=get(r,'Rev','Revision'),Generate=get(r,'Generate') or 'Yes')

def fields(t):return [x.strip() for x in s(t).split(',') if x.strip()]
def tokens(ws):return {m.group(1).strip()+(f'[{m.group(2)}]' if m.group(2) else '') for row in ws for c in row if isinstance(c.value,str) for m in TOKEN.finditer(c.value)}
TAG_FIELDS={'tagno','tag','service','pidno','lineno','equipmentno','location','serialno','notes'}
SYS_FIELDS={'documentno','instrumenttype','pageno','totalpages','rev','prepareddate','tagcount','itemcount','itemref','quantity','projectname','projnocfg','clientnamecfg','contractorcfg','unitnamecfg','projectlocationcfg','issuestatus','preparedby','checkedby','approvedby','generalnotes','rowno','packageno'}
def field_value(row,field):
 from automap import canonical_key
 return row.get(norm(field),row.get(canonical_key(field),''))
def repeat_fields(ws,t):
 start=int(t['start']);end=start+int(t['block'])-1;out=[]
 for row in ws.iter_rows(min_row=start,max_row=end):
  for c in row:
   if isinstance(c.value,str):out.extend(m.group(1) for m in TOKEN.finditer(c.value))
 for addr,token in t.get('cells',{}).items():
  if start<=ws[addr].row<=end:out.append(token)
 return out
AUX_ROLES=('_COVER','_NOTES','_DIVIDER','_TAG_LIST','_ITEMS')
def registry_for(st,key):
 # Exact common-template key wins; project-wide defaults remain backward compatible.
 reg={s(r['key']).upper():r for r in st['registry']}
 scoped=dict(reg)
 for role in AUX_ROLES:
  if role=='_COVER':continue
  t=reg.get(role+'@'+s(key).upper())
  if t:scoped[role]=t
 return scoped
def group_options(st,key):
 return {**st['options'],**st.get('type_options',{}).get(s(key).upper(),{})}
def plan(st,root,selected=None):
 from automap import alias_values,canonical_key,row_code,type_code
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
 reg={s(r['key']).upper():r for r in st['registry']};wb={};known={norm(k) for k in st['project']}|{'tagno','tag','documentno','rev','instrumenttype','prepareddate','tagcount','itemcount','pageno','totalpages','itemref','quantity','generalnotes','rowno'}
 for r in st['allocations']:
  a=allocation(r);doc=s(a['DocumentNo']);tag=s(a['TagNo']).upper();key=s(a['Template']).upper()
  if s(a['Generate']).lower() in ['no','false','0'] or (selected is not None and doc not in selected):continue
  if not doc:issue('Error','Missing datasheet number',tag=tag);continue
  if key not in reg or key.startswith('_') or (st.get('custom_index') and reg[key]['file']=='sample.xlsx'):issue('Error',r.get('AutoIssue') or 'Missing uploaded instrument template '+key,doc,tag);continue
  if tag not in idx:issue('Error','Tag not found in Instrument Index',doc,tag);continue
  t=reg[key];typ=s(a['InstrumentType'] or t['type']);rev=s(a['Rev'] or st['project'].get('Rev'));g=groups.setdefault(doc,dict(doc=doc,type=typ,rev=rev,key=key,template=t,rows=[],items=[]))
  if (g['type'],g['rev'],g['key'])!=(typ,rev,key):issue('Error','Mixed instrument type, template or revision',doc,tag);continue
  if t['type'] and norm(t['type'])!=norm(typ):issue('Error','Template type does not match allocation',doc,tag)
  it=get(idx[tag],'InstrumentType','Device Desc.');dev=get(idx[tag],'DeviceType','Device Type');
  if it and norm(it)!=norm(typ) and norm(dev)!=norm(key) and norm(dev)!=norm(t.get('match_code')):
   a_code=row_code(idx[tag]); b_code=t.get('autotype') or type_code(t.get('type'))
   if not t.get('auto') or not a_code or not b_code or a_code.split('-')[0]!=b_code.split('-')[0]:issue('Error','Master instrument type mismatch',doc,tag)
  try: pos=int(a['Position']);assert pos>0 and float(a['Position'])==pos
  except (ValueError,TypeError,AssertionError):issue('Error','Position must be a positive integer',doc,tag);continue
  if any(x['_position']==pos or x['tagno'].upper()==tag for x in g['rows']):issue('Error','Duplicate tag or position in datasheet',doc,tag);continue
  join=st['options'].get('join','Auto'); pr=procdoc[doc.upper()] if join=='Document' else proctag[tag] or (procdoc[doc.upper()] if join=='Auto' else [])
  if len(pr)>1:issue('Error','Multiple matching process rows',doc,tag)
  proc=pr[0] if pr else {};raw={norm(k):v for k,v in proc.items()};raw.update({norm(k):v for k,v in idx[tag].items() if not blank(v)})
  values={**{norm(k):v for k,v in t.get('defaults',{}).items()},**raw};values.update({k:v for k,v in alias_values({**proc,**{k:v for k,v in idx[tag].items() if not blank(v)}}).items() if blank(values.get(k))});known.update(values);known.update(norm(k) for k in t.get('defaults',{}))
  groupreg=registry_for(st,key)
  for m in [*[m for role in AUX_ROLES for m in groupreg.get(role,{}).get('auto_mappings',[])],*t.get('auto_mappings',[]),*[m for m in st['mappings'] if not s(m.get('scope')) or s(m.get('scope')).upper()==key]]:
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
 if st.get('custom_templates') and not st.get('custom_index'):issue('Error','Upload your own Instrument Index before generating with custom templates.')
 memberships=defaultdict(set)
 for doc,g in groups.items():
  for r in g['rows']:memberships[s(r['tagno']).upper()].add(doc)
 for tag,docs in memberships.items():
  if len(docs)>1:issue('Warning','Tag allocated to more than one datasheet: '+', '.join(sorted(docs)),tag=tag)
 for doc,g in groups.items():
  t=g['template'];g['rows'].sort(key=lambda x:x['_position'])
  reg=registry_for(st,g['key']);o=group_options(st,g['key'])
  for role,opt in [('_COVER','cover'),('_NOTES','notes'),('_DIVIDER','divider'),('_TAG_LIST','tags'),('_ITEMS','items')]:
   if not o.get(opt):continue
   at=reg.get(role)
   if not at:
    if st.get('custom_index'):issue('Warning','No '+role+' template for '+g['key']+'; standard generated layout will be used.',doc)
    if role=='_NOTES' and not s(o.get('notes_text')):issue('Warning','No general notes provided',doc)
    continue
   try:
    if at['file'] not in wb:wb[at['file']]=workbook(root/at['file'])
    aws=wb[at['file']][at['sheet']]
    for mr in at.get('auto_report',[]):
     if mr['status']=='Unresolved':issue('Error' if mr['method'] in ('Existing placeholder','Scan failure','Schedule layout') else 'Warning',at['key']+': '+mr['field']+' — '+mr['source'],doc)
    if role in ('_TAG_LIST','_ITEMS') and (int(at['start'])<1 or int(at['block'])<1 or int(at['start'])+int(at['capacity'])*int(at['block'])-1>aws.max_row):issue('Error','Invalid repeat range for '+at['key'],doc)
   except Exception as e:issue('Error','Cannot read '+at['key']+': '+str(e),doc)
  try:
   if t['file'] not in wb:wb[t['file']]=workbook(root/t['file'])
   ws=wb[t['file']][t['sheet']];ts=tokens(ws)|set(t.get('cells',{}).values());cap=int(t['capacity']);assert 1<=cap<=1000
   for c,v in t.get('cells',{}).items():ws[c] # address validation
   for tok in ts:
    k=norm(tok.split('[')[0]);
    if k not in known and canonical_key(tok.split('[')[0]) not in known and not any(k in r for r in g['rows']):issue('Error','Unmapped placeholder '+tok,doc)
    if '[' in tok and int(tok.split('[')[1][:-1])>cap:issue('Error','Placeholder slot exceeds capacity: '+tok,doc)
   if t['layout']=='Positions' and not any('[' in x for x in ts):issue('Error','Positions layout needs indexed placeholders',doc)
   if t['layout']=='Rows' and (int(t['start'])<1 or int(t['block'])<1 or int(t['start'])+cap*int(t['block'])-1>ws.max_row):issue('Error','Invalid row capacity or template repeat block',doc)
  except Exception as e:issue('Error','Template cannot be read: '+str(e),doc);continue
  for sn in t.get('format_notices',[]):issue('Warning',sn,doc)
  if t.get('auto'):
   if st['options'].get('reference') and t.get('reference_errors'):issue('Error','Incompatible or ambiguous reference fields: '+', '.join(t['reference_errors']),doc)
   if not ts and not t.get('reference_fields'):issue('Error','No fillable fields found in uploaded template '+t['sheet']+'. Use blank formatted value cells or explicit placeholders.',doc)
   for mr in t.get('auto_report',[]):
    if mr['status']=='Unresolved':issue('Error' if mr['method'] in ('Existing placeholder','Scan failure','Mapping conflict','Reference label') else 'Warning',f"Auto mapping: {mr['field']} — {mr['source']} ({mr['cell']})",doc)
  if t.get('auto'):
   for tok in sorted(ts):
    k=norm(tok.split('[')[0]);ck=canonical_key(tok.split('[')[0])
    if ck not in {'pageno','totalpages','itemref','quantity','tagcount','itemcount'} and all(blank(r.get(k,r.get(ck,''))) for r in g['rows']):
     issue('Warning','Mapped field has no source value: '+tok,doc)
  itemkeys=list(dict.fromkeys(fields(t.get('itemfields'))+reg.get('_ITEMS',{}).get('direct_item_fields',[])+[f for f in t.get('reference_fields',[]) if canonical_key(f) not in TAG_FIELDS]+[tok.split('[')[0] for tok in sorted(ts) if canonical_key(tok.split('[')[0]) not in TAG_FIELDS|SYS_FIELDS and len({s(field_value(r,tok.split('[')[0])) for r in g['rows']})>1]));g['itemfields']=itemkeys
  refmode=st['options'].get('reference',False)
  if refmode:
   if not st['options'].get('tags'):issue('Error','Reference package requires the tag-list annexure.',doc)
   base=['TagNo','Service','PIDNo','LineNo','EquipmentNo','Location','Notes']
   extra=fields(o.get('annex_fields',''))+t.get('reference_fields',[])+itemkeys+reg.get('_TAG_LIST',{}).get('direct_tag_fields',[])
   explicit=[tok.split('[')[0] for tok in sorted(ts) if canonical_key(tok.split('[')[0]) not in SYS_FIELDS and (canonical_key(tok.split('[')[0]) in TAG_FIELDS or len({s(field_value(r,tok.split('[')[0])) for r in g['rows']})>1)]
   all_fields=[]
   for f in base+extra+explicit:
    if canonical_key(f) in SYS_FIELDS:continue
    if canonical_key(f) not in {canonical_key(z) for z in all_fields}:all_fields.append(f)
   g['annexfields']=[f for f in all_fields if canonical_key(f)=='tagno' or f in extra or f in explicit or any(not blank(field_value(r,f)) for r in g['rows'])]
   for r in g['rows']:
    for f in g['annexfields']:
     r[norm(f)]=field_value(r,f)
   if '_TAG_LIST' in reg:
    tt=reg['_TAG_LIST']
    try:
     if tt['file'] not in wb:wb[tt['file']]=workbook(root/tt['file'])
     tw=wb[tt['file']][tt['sheet']]
     keys=repeat_fields(tw,tt)
     missing=[f for f in g['annexfields'] if canonical_key(f) not in {canonical_key(k) for k in keys}]
     if missing:issue('Warning','Uploaded tag-list template lacks some required columns; supplemental Annexure Details pages will contain: '+', '.join(missing),doc)
    except Exception:pass
   for f in t.get('reference_fields',[]):
    if all(blank(field_value(r,f)) for r in g['rows']):issue('Warning','Annexure reference has no source value: '+f,doc)
  signatures={}
  for r in g['rows']:
   sig=tuple(s(field_value(r,f)) or 'TBC' for f in itemkeys)
   if sig not in signatures:ref=f'I{len(signatures)+1:02}';it={'ItemRef':ref,'Quantity':0,**dict(zip(itemkeys,sig))};signatures[sig]=it;g['items'].append(it)
   it=signatures[sig];it['Quantity']+=1;r['itemref']=it['ItemRef']
  if t['layout']=='Common' and len(g['items'])>1 and not st['options'].get('items') and not (st['options'].get('reference') and st['options'].get('tags')):issue('Error','Enable unique-item schedule for varying technical values',doc)
  if t['layout']=='Common' and len(g['rows'])>1 and not st['options'].get('tags'):issue('Error','Enable tag listing for common datasheet',doc)
  if any(blank(field_value(r,k)) for r in g['rows'] for k in itemkeys):issue('Warning','Some item fields missing; output will show TBC',doc)
 return groups,issues

def aggregate(g,st):
 rows=g['rows'];out={}
 for k in set().union(*(r.keys() for r in rows)):
  v=[r.get(k,'') for r in rows];unique={s(x) for x in v}
  out[k]=v[0] if len(unique)==1 else 'See Tag Listing' if k in {'tagno','tag','service','location','equipmentno','pidno','serialno'} else 'See Item Schedule'
 if len(rows)>1:out['tagno']=out['tag']='See Tag Listing'
 if st['options'].get('reference'):
  from automap import canonical_key
  forced={canonical_key(f) for f in g['template'].get('reference_fields',[])}
  af={canonical_key(f) for f in g.get('annexfields',[])}
  for k in set(out)|af:
   ck=canonical_key(k)
   if ck in forced or ck in af and (len(rows)>1 and ck in TAG_FIELDS or len({s(field_value(r,k)) for r in rows})>1):
    out[k]='REFER TAG LIST'
  if len(rows)>1:out['tagno']=out['tag']='REFER TAG LIST'
 out.update(tagcount=len(rows),itemcount=len(g['items']),generalnotes=s(group_options(st,g['key']).get('notes_text','')));return out

def fill(ws,values,slot=None,only=None,skip=None):
 for row in ws:
  for c in row:
   if isinstance(c,MergedCell) or not isinstance(c.value,str) or '<<' not in c.value:continue
   if only and not only(c):continue
   if skip and skip(c):continue
   def lookup(m):
    k=norm(m[1]);r=slot.get(int(m[2]),{}) if m[2] and slot is not None else values
    from automap import canonical_key
    v=r.get(k,r.get(canonical_key(m[1]),''))
    if k in {'pageno','totalpages'} and k not in values:return m[0]
    return '' if slot is not None and m[2] and not r else v if not blank(v) or v==' ' else 'TBC' if values else ''
   m=TOKEN.fullmatch(c.value)
   if m:c.value=lookup(m)
   else:
    found=list(TOKEN.finditer(c.value));resolved=[lookup(q) for q in found]
    if len(found)>1 and any(v=='REFER TAG LIST' for v in resolved):c.value='REFER TAG LIST'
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

def section_sheet(ws,common,title,body):
 ws.sheet_view.showGridLines=False;ws.column_dimensions['A'].width=20
 for col in 'BCDEF':ws.column_dimensions[col].width=14
 for row,text in [(1,'INSTRUMENT DATASHEET'),(2,'Document: '+s(common.get('documentno'))+'    Revision: '+s(common.get('rev'))),(3,'Project: '+s(common.get('projectname'))),(5,title)]:
  ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6);c=ws.cell(row,1,text);c.font=Font(name='Arial',size=18 if row==5 else 11,bold=True);c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True);ws.row_dimensions[row].height=36 if row==5 else 22
 if body:
  for r,line in enumerate(body.splitlines() or [body],7):
   ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6);c=ws.cell(r,1,line);c.alignment=Alignment(wrap_text=True,vertical='top');c.font=Font(name='Arial',size=11);ws.row_dimensions[r].height=max(28,16*((len(line)//85)+1))
 ws.print_area=f'A1:F{max(ws.max_row,27)}';ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=1;ws.page_setup.orientation='portrait';ws.oddFooter.right.text='Page &P of &N'
def annex_label(field,g,st):
 from automap import canonical,canonical_key,ALIASES
 ck=canonical_key(field)
 label=st.get('labels',{}).get(g['key']+'|'+field)
 if not label:
  label={'service':'Service','pidno':'P&ID Number','location':'Location','lineno':'Line Number','equipmentno':'Equipment Number','measuringrange':'Instrument Range','notes':'Notes'}.get(ck) or next((v[0] for k,v in ALIASES.items() if norm(k)==ck),None) or re.sub(r'(?<=[a-z])(?=[A-Z])',' ',field)
  sources=[m.get('source','') for m in g['template'].get('auto_mappings',[])+st.get('mappings',[]) if canonical_key(m.get('token',''))==ck]
  unit=next((canonical(x)[1] for x in sources if canonical(x)[1]),'')
  if unit:label+=' ('+unit+')'
 return label
def annex_pages(w,g,st,common,af,cap,prefix):
 from automap import canonical_key
 # Keep all tag rows and all relevant fields. Wide sets split across linked panels.
 af=[f for i,f in enumerate(af) if canonical_key(f) not in {canonical_key(z) for z in af[:i]}]
 if not any(canonical_key(f)=='tagno' for f in af):af.insert(0,'TagNo')
 others=[f for f in af if canonical_key(f)!='tagno'];panels=[others[i:i+14] for i in range(0,len(others),14)] or [[]]
 from openpyxl.utils import get_column_letter
 for off in range(0,len(g['rows']),cap):
  for j,panel in enumerate(panels,1):
   ws=new_sheet(w,f'{prefix} {off//cap+1}'+(f'-{j}' if len(panels)>1 else ''))
   keys=['TagNo']+panel;heads=['Sl. No.','Tag Number']+[annex_label(f,g,st) for f in panel]
   last=len(heads);ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=last);ws.cell(1,1,'TAG LIST ANNEXURE')
   ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=last);ws.cell(2,1,'Document: '+g['doc']+'    Rev: '+g['rev']+'    '+g['type'])
   for i,v in enumerate(heads,1):ws.cell(4,i,v)
   thin=Side(style='thin',color='666666')
   for rix,r in enumerate(g['rows'][off:off+cap],5):
    ws.cell(rix,1,off+rix-4)
    for i,k in enumerate(keys,2):v=field_value(r,k);ws.cell(rix,i,v if not blank(v) else 'TBC')
   for row in ws.iter_rows(min_row=4,max_row=ws.max_row,max_col=last):
    for c in row:
     c.font=Font(name='Arial',size=10,bold=c.row==4);c.alignment=Alignment(wrap_text=True,vertical='center');c.border=Border(left=thin,right=thin,top=thin,bottom=thin)
     if c.row==4:c.fill=PatternFill('solid',fgColor='DFE6E9')
    ws.row_dimensions[row[0].row].height=36 if row[0].row==4 else 32
   ws['A1'].font=Font(name='Arial',size=16,bold=True);ws['A1'].alignment=Alignment(horizontal='center');ws['A2'].alignment=Alignment(horizontal='center');ws.row_dimensions[1].height=26
   ws.column_dimensions['A'].width=7;ws.column_dimensions['B'].width=20
   for i in range(3,last+1):ws.column_dimensions[get_column_letter(i)].width=21
   ws.sheet_view.showGridLines=False;ws.freeze_panes='C5';ws.print_title_rows='1:4';ws.print_area=f'A1:{get_column_letter(last)}{ws.max_row}';ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=1;ws.page_setup.orientation='landscape';ws.page_setup.paperSize=ws.PAPERSIZE_A3 if len(panel)>7 else ws.PAPERSIZE_A4
   ws.oddFooter.right.text='Page &P of &N'
def build_doc(g,st,root,cache):
 w=Workbook();w.remove(w.active);t=g['template'];common=aggregate(g,st);reg=registry_for(st,g['key']);opts=group_options(st,g['key']);doc=g['doc']
 if opts['cover']:
  if '_COVER' in reg:ws=copy_template(w,root,reg['_COVER'],'Cover',cache);fill(ws,common)
  else:
   ws=new_sheet(w,'Cover');section_sheet(ws,common,'DATASHEET FOR '+g['type'].upper(),'')
   for row,label,key in [(9,'Project name','projectname'),(10,'Project number','projnocfg'),(11,'Client','clientnamecfg'),(12,'Document number','documentno'),(13,'Revision','rev'),(14,'Issue status','issuestatus'),(15,'Number of tags','tagcount'),(19,'Prepared by','preparedby'),(20,'Checked by','checkedby'),(21,'Approved by','approvedby')]:
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=2);ws.merge_cells(start_row=row,start_column=3,end_row=row,end_column=6)
    a=ws.cell(row,1,label);b=ws.cell(row,3,common.get(key,''));a.font=Font(name='Arial',bold=True,size=11);b.font=Font(name='Arial',size=11)
    a.alignment=b.alignment=Alignment(vertical='center',wrap_text=True);ws.row_dimensions[row].height=29
    for col in range(1,7):ws.cell(row,col).border=Border(bottom=Side(style='thin',color='999999'))
 if opts.get('divider'):
  if '_DIVIDER' in reg:ws=copy_template(w,root,reg['_DIVIDER'],'Instrument Type',cache);fill(ws,common)
  else:
   ws=new_sheet(w,'Instrument Type');section_sheet(ws,common,g['type'].upper(),'')
 if opts.get('notes'):
  if '_NOTES' in reg:ws=copy_template(w,root,reg['_NOTES'],'General Notes',cache);fill(ws,common)
  else:
   ws=new_sheet(w,'General Notes');section_sheet(ws,common,'GENERAL NOTES',s(opts.get('notes_text')) or 'No general notes supplied.')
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
  if opts.get('reference'):
   af=g.get('annexfields',['TagNo','Service','PIDNo'])
   if tt:
    if tt['file'] not in cache:cache[tt['file']]=workbook(root/tt['file'])
    source=cache[tt['file']][tt['sheet']]
    from automap import canonical_key
    keys=repeat_fields(source,tt);missing=[f for f in af if canonical_key(f) not in {canonical_key(k) for k in keys}]
    for offset in range(0,len(g['rows']),cap):
     ws=copy_template(w,root,tt,'Tag List Annexure '+str(offset//cap+1),cache)
     rr={i+1:{**r,'rowno':offset+i+1} for i,r in enumerate(g['rows'][offset:offset+cap])}
     repeated(ws,tt,rr,common)
    if missing:
     extra=['TagNo']+[f for f in missing if canonical_key(f)!='tagno']
     annex_pages(w,g,st,common,extra,int(opts['tagcap']),'Annexure Details')
   else:annex_pages(w,g,st,common,af,cap,'Tag List Annexure')
  else:
    for offset in range(0,len(g['rows']),cap):
     tags=g['rows'][offset:offset+cap]
     if tt:ws=copy_template(w,root,tt,'Tags '+str(offset//cap+1),cache);repeated(ws,tt,{i+1:r for i,r in enumerate(tags)},common)
     else:
      ws=new_sheet(w,'Tags '+str(offset//cap+1));write_table(ws,['Tag Number','Item Ref','Service','Equipment','Location','P&ID'],[[r.get(k,'') for k in ['tagno','itemref','service','equipmentno','location','pidno']] for r in tags]);ws.page_setup.fitToHeight=1
 if opts['items']:
  tt=reg.get('_ITEMS');cap=int(tt['capacity']) if tt else int(opts['itemcap']);keys=g['itemfields'];labels=[st['labels'].get(g['key']+'|'+k,st['labels'].get('*|'+k,k)) for k in keys];slots=6 if tt else max(1,len(keys))
  if tt and tt.get('direct_item_fields'):
   fixed=tt['direct_item_fields']
   for offset in range(0,len(g['items']),cap):
    ws=copy_template(w,root,tt,f'Items {offset//cap+1}',cache)
    rr={i+1:{'itemref':r['ItemRef'],'quantity':r['Quantity'],**{norm(k):r.get(k,'TBC') for k in fixed}} for i,r in enumerate(g['items'][offset:offset+cap])}
    repeated(ws,tt,rr,common)
   remaining=[k for k in keys if k not in fixed]
   if remaining:
    for off in range(0,len(g['items']),int(opts['itemcap'])):
     ws=new_sheet(w,'Item Details '+str(off//int(opts['itemcap'])+1));write_table(ws,['Item Ref','Quantity']+remaining,[[r['ItemRef'],r['Quantity']]+[r.get(k,'TBC') for k in remaining] for r in g['items'][off:off+int(opts['itemcap'])]]);ws.page_setup.fitToHeight=1
   return w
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
  if not getattr(ws,'_native_template',False) and not ws.oddFooter.right.text:ws.oddFooter.right.text='Page &P of &N'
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
 pages=sum(len(w.worksheets) for _,w in docs); indexpages=max(1,(len(docs)+29)//30); shared_cover=bool(o['cover'] and o.get('reference'));total=pages+indexpages-(len(docs)-1 if shared_cover else 0)
 for g,w in docs:
  count=len(w.worksheets)-(1 if shared_cover else 0);idx.append([g['doc'],g['type'],g['rev'],len(g['rows']),len(g['items']),current+indexpages+int(shared_cover),count]);current+=count
 for i,(g,w) in enumerate(docs):
  start=int(o['firstpage']) if shared_cover or o['numbering']=='individual' else idx[i][5]-indexpages;number(w,start,len(w.worksheets) if shared_cover or o['numbering']=='individual' else pages)
 reports=out/'Generation Reports';reports.mkdir(exist_ok=True);heads=['Datasheet No.','Instrument Type','Revision','Tag Count','Unique Items','Combined Start Page','Page Count']
 tabfile(reports/'Datasheet Index.xlsx',heads,idx);tabfile(reports/'Validation Report.xlsx',['Level','Datasheet','Tag','Message'],[[i['level'],i['document'],i['tag'],i['message']] for i in issues] or [['Pass','','','No blocking validation issues']])
 if st.get('auto_report'):
  keys=['template','cell','field','source','status','method'];tabfile(reports/'Automatic Mapping Report.xlsx',['Template','Cell','Field','Source','Status','Method'],[[r.get(k,'') for k in keys] for r in st['auto_report']])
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
   if shared_cover:
    cg=deepcopy(docs[0][0]);cg['doc']=st['project'].get('PackageNo') or 'Combined Datasheets';cg['type']='Instrument Datasheets';cg['rows']=[{**r,'documentno':cg['doc'],'instrumenttype':cg['type']} for gg,_ in docs for r in gg['rows']];cg['items']=[it for gg,_ in docs for it in gg['items']];coverbook=build_doc(cg,{**st,'options':{**st['options'],'divider':False,'notes':False,'tags':False,'items':False},'type_options':{}},root,cache);number(coverbook,int(o['firstpage']),total);clone(coverbook.worksheets[0],new_sheet(cw,'Cover'))
   for off in range(0,len(idx),30):
    ws=new_sheet(cw,'Datasheet Index '+str(off//30+1));write_table(ws,heads,idx[off:off+30]);ws.page_setup.fitToHeight=1;ws.page_setup.firstPageNumber=int(o['firstpage'])+int(shared_cover)+off//30;ws.page_setup.useFirstPageNumber=True
   # Rebuild copies from fresh templates to assign combined numbering correctly.
   for i,(g,_) in enumerate(docs):
    w=build_doc(g,st,root,cache);number(w,idx[i][5]-int(shared_cover) if o['numbering']=='continuous' else int(o['firstpage'])-int(shared_cover),total if o['numbering']=='continuous' else len(w.worksheets)-int(shared_cover))
    for ws in w.worksheets[int(shared_cover):]:clone(ws,new_sheet(cw,g['doc']+' '+ws.title))
   target=out/'Combined Datasheets';target.mkdir(exist_ok=True);stem=safe(o['combined']);src=temp/(stem+'.xlsx');cw.save(src)
   if 'xlsx' in formats:shutil.copyfile(src,target/src.name)
   if 'pdf' in formats and not pdf_errors:
    try:pdf_convert(src,target/(stem+'.pdf'))
    except Exception as e:pdf_errors.append(str(e))
   if pdf_errors and 'xlsx' not in formats:shutil.copyfile(src,target/src.name)
  if pdf_errors:
   (reports/'PDF Export Warning.txt').write_text('PDF export stopped: '+pdf_errors[0]+'\nExcel copies are retained where available.',encoding='utf-8')
 return idx
