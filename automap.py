"""V4.2 mapping correction: differential pressure aliases and native index references.
Conservative automatic mapping. Never guesses an engineering value or overwrites a constant.
"""
from collections import defaultdict, Counter
from pathlib import Path
import re,zipfile
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import range_boundaries
from engine import norm,s,blank,get,records,workbook,TOKEN,fields,allocation,val

ALIASES={
'TagNo':['Tag','Tag Number','Tag Name','Instrument Tag','Instrument Tag Number','Instrument No','Instrument Tag No'],
'DeviceType':['Device Type','Instrument Code','Type Code','ISA Code','ISA Type','Instrument Type Code'],
'InstrumentType':['Device Desc','Device Description','Instrument Description','Instrument Type','Instrument Name'],
'Service':['Process Desc','Process Description','Service Description','Instrument Service','Application'],
'LineNo':['Line No','Line Number','Pipe Line No','Piping Line Number','Line / Equipment No','Line / Equipment Number','Line Equipment No','Line No / Equipment No'],
'Density':['Density','Density @ 15 Deg C','Specific Density'],
'Viscosity':['Viscosity','Dynamic Viscosity'],
'IBRCertification':['IBR Certification','IBR Requirement'],
'Notes':['Notes','Remarks','Tag Notes'],
'RowNo':['Sl No','S No','Sr No','Sequence No'],
'GeneralNotes':['General Notes'],
'Location':['System Desc','System Description','Instrument Location','Area','Plant Area'],
'EquipmentNo':['Equipment Acronym','Equipment Number','Equipment Tag','Equipment ID','Equipment Number/ Equipment Dia.'],
'PIDNo':['Drawing Number','Drawing No','PFD','PFD Drawing','P&ID','P&ID No','P&ID Number','P&ID Drawing','PID','PID Number'],
'DocumentNo':['Datasheet No','Data Sheet No','Datasheet Number','Data Sheet Number','Document','Doc No','Document Number'],
'Rev':['Revision','Revision No','Rev No','Revision Number'],
'ProjectName':['Project','Project Name','Project Title'],
'ProjNoCfg':['Project No','Proj No','Project Number'],
'ClientNameCfg':['Client','Client Name','Customer Name','Owner'],
'ContractorCfg':['Contractor','Contractor Name'],
'UnitNameCfg':['Unit Name','Unit','Area Name'],
'ProjectLocationCfg':['Project Location','Site Location'],
'IssueStatus':['Document Status','Status of Issue','Issue Status'],
'PreparedBy':['Prepared By','Designed By'],
'CheckedBy':['Checked By'],
'ApprovedBy':['Approved By'],
'PreparedDate':['Prepared Date','Issue Date'],
'LineSize':['Line Size','Pipe Size','Line Size Inches','Line Size / Schedule','Pipe Diameter','Line Diameter'],
'FluidName':['Process Fluid','Fluid','Fluid Name','Media','Medium'],
'FluidState':['Fluid State','Media Desc','Media Description','Fluid Phase','Phase','State of Fluid'],
'MinTemp':['Min Temperature','Minimum Temperature','Minimum Temp','Min Temp','Min Operating Temp','Minimum Operating Temperature'],
'MaxTemp':['Max Temperature','Maximum Temperature','Maximum Temp','Max Temp','Max Operating Temp','Maximum Operating Temperature'],
'OperatingTemp':['Operating Temperature','Oper Temp','Oper Temperature','Operating Temp'],
'NormalTemp':['Normal Temperature','Normal Temp','Normal Operating Temperature'],
'DesignTemp':['Design Temperature','Design Temp'],
'MinPressure':['Min Pressure','Minimum Pressure','Min Press','Minimum Press'],
'MaxPressure':['Max Pressure','Maximum Pressure','Max Press','Maximum Press','Maximum Operating Pressure'],
'OperatingPressure':['Operating Pressure','Oper Press','Operating Press','Oper Pressure'],
'NormalPressure':['Normal Pressure','Normal Press','Normal Operating Pressure'],
'DesignPressure':['Design Pressure','Design Press'],
'MinFlow':['Minimum Flow','Min Flow','Min Flow Rate','Minimum Flow Rate'],
'NormalFlow':['Normal Flow','Normal Flow Rate','Operating Flow','Operating Flow Rate'],
'MaxFlow':['Maximum Flow','Max Flow','Max Flow Rate','Maximum Flow Rate'],
'RangeLow':['Range Low','Lower Range','Lower Range Value','LRV','Calibration Range Low'],
'RangeHigh':['Range High','Upper Range','Upper Range Value','URV','Calibration Range High'],
'CalibrationRange':['Calibration Range','Calibrated Range'],
'MeasuringRange':['Measuring Range','Measurement Range','Sensor Range','Instrument Range'],
'OutputSignal':['Output Signal','Signal Output'],
'SupplyVoltage':['Supply Voltage','Power Supply','Power Supply Voltage'],
'Mounting':['Mounting','Mounting Type'],
'AreaClass':['Area Classification','Hazardous Area Classification'],
'Enclosure':['Enclosure','Enclosure Rating'],
'Accuracy':['Accuracy','Measurement Accuracy'],
'ProcessConnection':['Process Connection','Process Conn'],
'Manufacturer':['Manufacturer','Make','Brand'],
'ModelNo':['Model','Model No','Model Number','Model #'],
'SerialNo':['Serial','Serial No','Serial Number','Serial #'],
'ValveSize':['Valve Size','Nominal Valve Size'],
'PressureClass':['Pressure Class','Valve Class','Rating Class'],
'RequiredCv':['Required Cv','Calculated Cv'],
'RatedCv':['Rated Cv','Selected Cv'],
'ValveCharacteristic':['Valve Characteristic','Flow Characteristic'],
'FailAction':['Fail Action','Fail Position','Failure Position'],
'ActuatorType':['Actuator Type'],
'SeatMaterial':['Seat Material'],
'TrimMaterial':['Trim Material'],
'LinerMaterial':['Liner Material','Lining Material'],
'ElectrodeMaterial':['Electrode Material'],
'SensorType':['Sensor Type','Temperature Sensor Type'],
'ThermowellMaterial':['Thermowell Material'],
'ImmersionLength':['Immersion Length','Insertion Length'],
'ItemRef':['Item Ref','Item Reference','Item No','Item Number'],
'Quantity':['Quantity','Qty'],
'PageNo':['Page No','Page Number'],
'TotalPages':['Total Pages'],
'TagCount':['Tag Count','Number of Tags'],
'ItemCount':['Item Count','Number of Items'],
}
SYSTEM={'TagNo','DocumentNo','Rev','InstrumentType','ProjectName','ProjNoCfg','ClientNameCfg','ContractorCfg','UnitNameCfg','ProjectLocationCfg','IssueStatus','PreparedBy','CheckedBy','ApprovedBy','PreparedDate','PageNo','TotalPages','TagCount','ItemCount','ItemRef','Quantity','PackageNo','GeneralNotes','RowNo'}
MISSING={'','----','---','--','-'}
# Only remove explicitly recognized suffix units; original source labels are preserved.
UNIT_ALIASES={'f':'F','degf':'F','fahrenheit':'F','c':'C','degc':'C','celsius':'C','psig':'psig','psi':'psi','psia':'psia','bar':'bar','barg':'barg','bara':'bara','kpa':'kPa','mpa':'MPa','in':'in','inch':'in','inches':'in','mm':'mm','usgpm':'USgpm','gpm':'gpm','lpm':'L/min','lmin':'L/min','m3h':'m3/h','m3hr':'m3/h','m3s':'m3/s','inwg':'in.w.g.','wc':'in.w.c.','inh2o':'inH2O','kgcm2g':'kg/cm2g','kgcm2':'kg/cm2','kgm3':'kg/m3','cp':'cP'}
def split_unit(text):
 text=s(text).rstrip(':').strip()
 m=re.search(r'\s*[\(\[]([^\)\]]+)[\)\]]\s*$',text)
 if m and norm(m[1]) in UNIT_ALIASES:return text[:m.start()].strip(),UNIT_ALIASES[norm(m[1])]
 m=re.search(r'\s+(°[CF]|deg[CF]|psig|psia|psi|barg|bara|bar|kPa|MPa|mm|inches|inch|USGPM|GPM|m3/h|L/min|kg/cm[²2]\s*g?|kg/m[³3]|cP|Deg\s+[CF])$',text,re.I)
 if m and norm(m[1]) in UNIT_ALIASES:return text[:m.start()].strip(),UNIT_ALIASES[norm(m[1])]
 return text,''
LOOKUP={norm(a):k for k,aa in ALIASES.items() for a in [k]+aa}
# "Unit" alone is source engineering UOM, not the project unit name.
LOOKUP.pop('unit',None)
def canonical(text):
 label,unit=split_unit(text)
 return LOOKUP.get(norm(label),label),unit
def canonical_key(text):return norm(canonical(text)[0])
def canonical_headers(rows):
 return list(dict.fromkeys(k for r in rows for k in r))
def matches(label,headers):
 k,tu=canonical(label);exact=[h for h in headers if norm(h)==norm(label)]
 # Exact full label is safest, including a specified unit.
 if len(exact)==1:return exact,''
 if len(exact)>1:return [],'Ambiguous headers'
 cand=[h for h in headers if canonical_key(h)==norm(k)]
 if not cand:return [],'No source column'
 compatible=[h for h in cand if not tu or canonical(h)[1]==tu]
 if tu and not compatible:return [],'Unit mismatch or source unit not declared'
 if len(compatible)==1:return compatible,''
 return [],'Ambiguous source columns: '+', '.join(map(str,compatible))
def alias_values(raw):
 """Populate only identities with an unambiguous source; preserve all original keys."""
 by=defaultdict(list)
 for k,v in raw.items():
  name=canonical_key(k)
  if name and not blank(v):by[name].append((k,v))
 out={}
 for name,vals in by.items():
  exact=[v for k,v in vals if norm(k)==name]
  if exact:out[name]=exact[0]
  elif len(vals)==1:out[name]=vals[0][1]
  elif len({s(v) for k,v in vals})==1:out[name]=vals[0][1]
 return out

def header_rows(ws):
 # Existing Excel tables are authoritative. Otherwise discover the real tag header.
 if ws.tables:
  for t in ws.tables.values():
   a,b,c,d=range_boundaries(t.ref);heads=[s(ws.cell(b,j).value) for j in range(a,c+1)]
   if any(canonical_key(x)=='tagno' for x in heads):yield (100,b,a,c,d,heads)
 for r in range(1,min(ws.max_row,60)+1):
  heads=[s(ws.cell(r,j).value) for j in range(1,min(ws.max_column,250)+1)]
  if not any(canonical_key(x)=='tagno' for x in heads):continue
  meaningful=sum(bool(x) for x in heads);ident=sum(canonical_key(x) in ('devicetype','instrumenttype','service','documentno','equipmentno','pidno') for x in heads)
  yield (10+ident*5+min(meaningful,10),r,1,len(heads),ws.max_row,heads)
def read_index(w,sheet=''):
 found=[]
 for ws in ([w[sheet]] if sheet else w.worksheets):
  for score,row,a,c,d,heads in header_rows(ws):found.append((score+(20 if norm(ws.title) in ('instrumentindex','instrumentlist','index') else 0),ws,row,a,c,d,heads))
 if not found:raise ValueError('Could not identify an Instrument Index header containing Tag / Tag No / Instrument Tag. Select the worksheet or provide a header row.')
 found.sort(key=lambda x:x[0],reverse=True);best=found[0]
 if len(found)>1 and found[1][0]==best[0] and found[1][1].title!=best[1].title:raise ValueError('More than one possible index worksheet. Enter the exact worksheet name.')
 _,ws,row,a,c,d,heads=best
 if len([h for h in heads if canonical_key(h)=='tagno'])>1:raise ValueError('Multiple tag columns. Supply an unambiguous instrument tag header.')
 header_counts=Counter(norm(h) for h in heads if h)
 if any(v>1 for v in header_counts.values()):raise ValueError('Duplicate index column headings. Use distinct headings before import.')
 tagcol=next(i for i,h in enumerate(heads) if canonical_key(h)=='tagno')
 if d-row>15000:raise ValueError('Index exceeds the supported import row limit')
 out=[];skipped=0
 for rr in ws.iter_rows(min_row=row+1,max_row=d,min_col=a,max_col=c,values_only=True):
  if not any(not blank(x) for x in rr):continue
  if s(rr[tagcol]) in MISSING:skipped+=1;continue
  x={h:val(v) for h,v in zip(heads,rr) if h}
  av=alias_values(x)
  for canon in ('TagNo','DeviceType','InstrumentType','DocumentNo','Rev'):
   if norm(canon) in av and blank(x.get(canon)):x[canon]=av[norm(canon)]
  out.append(x)
 if not out:raise ValueError('No populated instrument tags found')
 return out,{'sheet':ws.title,'header_row':row,'rows':len(out),'skipped':skipped}

TYPE_NAMES={'PT':'Pressure Transmitter','DPT':'Differential Pressure Transmitter','PDT':'Differential Pressure Transmitter','PG':'Pressure Gauge','PS':'Pressure Switch','TT':'Temperature Transmitter','TE':'Temperature Element','RTD':'Resistance Temperature Detector','TW':'Thermowell','TG':'Temperature Gauge','TS':'Temperature Switch','FT':'Flow Meter','FT-MAG':'Magnetic Flow Meter','FT-US':'Ultrasonic Flow Meter','FT-VORTEX':'Vortex Flow Meter','FT-CORIOLIS':'Coriolis Flow Meter','FT-DP':'Differential Pressure Flow Meter','FS':'Flow Switch','CV':'Control Valve','XV':'On/Off Valve','BV':'Butterfly Valve','LT':'Level Transmitter','LT-RADAR':'Radar Level Transmitter','LS':'Level Switch','LG':'Level Gauge','AI':'Analyzer','PSV':'Pressure Safety Valve','PSE':'Rupture Disk'}
TYPE_PATTERNS=[
 ('FT-MAG',r'magnetic|electromagnetic|mag\s*flow'),('FT-US',r'ultrasonic.*flow|flow.*ultrasonic'),('FT-VORTEX',r'vortex'),('FT-CORIOLIS',r'coriolis'),('FT-DP',r'differential pressure.*flow|orifice.*flow'),('DPT',r'(?:differential|diff\.?)\s+pressure\s+(?:indicating\s+)?(?:transmitter|sensor)|pressure\s+differential\s+(?:indicating\s+)?transmitter|dp transmitter'),('PT',r'pressure (transmitter|sensor)'),('PG',r'pressure gauge'),('PS',r'pressure switch'),('TT',r'temperature transmitter'),('RTD',r'\brtd\b|resistance temperature'),('TE',r'temperature element|temperature sensor'),('TW',r'thermowell'),('TG',r'temperature gauge'),('TS',r'temperature switch'),('FT',r'flow (meter|transmitter)|flowmeter'),('FS',r'flow switch'),('CV',r'control valve|modulating valve'),('XV',r'on\s*off valve|isolation valve|shutdown valve'),('BV',r'butterfly valve'),('LT-RADAR',r'radar level'),('LT',r'level (transmitter|sensor)'),('LS',r'level switch'),('LG',r'level gauge'),('PSV',r'pressure safety valve|pressure relief valve'),('PSE',r'rupture (disc|disk)'),('AI',r'analys[ez]er')]
def type_code(text):
 raw=s(text).upper()
 if raw in ('PDT','PDIT','DP','DPIT'):return 'DPT'
 if raw in ('FCV','TCV','PCV','LCV'):return 'CV'
 if raw in TYPE_NAMES:return raw
 t=re.sub(r'[_\-]+',' ',s(text)).lower()
 for code,pat in TYPE_PATTERNS:
  if re.search(pat,t):return code
 for code in sorted(TYPE_NAMES,key=len,reverse=True):
  if re.search(r'(?<!\w)'+re.escape(code.lower().replace('-',' '))+r'(?!\w)',t):return 'DPT' if code=='PDT' else code
 return ''
def row_code(r):
 desc=type_code(get(r,'InstrumentType','Device Desc','Instrument Description'))
 dev=type_code(get(r,'DeviceType','Device Type','Instrument Code'))
 if dev in ('DPT','FT-MAG','FT-US','FT-DP','FT-VORTEX','FT-CORIOLIS','LT-RADAR') and desc in ('PT','FT','LT',''):return dev
 return desc or dev
def sheet_role(title):
 n=norm(title)
 if any(x in n for x in ('taglisting','taglist','tagschedule','annexure','annexture')):return '_TAG_LIST'
 if 'generalnotes' in n or n.endswith('notes') or n=='notesheet':return '_NOTES'
 if n.endswith('divider') or n=='typesection':return '_DIVIDER'
 if any(x in n for x in ('uniqueitem','itemschedule','itemlist')):return '_ITEMS'
 if 'cover' in n:return '_COVER'
 return ''
def sheet_type(ws,filename):
 # Sheet name and visible title have priority over a multi-sheet workbook filename.
 code=type_code(ws.title)
 if code:return code
 for row in ws.iter_rows(min_row=1,max_row=min(ws.max_row,18),max_col=min(ws.max_column,80)):
  for c in row:
   if isinstance(c.value,str) and not TOKEN.search(c.value):
    if 'sheet' in c.value.lower() or ('transmitter' in c.value.lower() and len(c.value)<70) or 'valve' in c.value.lower():
     code=type_code(c.value)
     if code:return code
 return type_code(Path(filename).stem)
def template_class(t):
 # An explicit, recognizable instrument code takes priority over a guessed
 # spreadsheet title. Existing project registrations benefit without migration.
 return type_code(t.get('match_code')) or type_code(t.get('type')) or type_code(t.get('key')) or t.get('autotype') or ''

def template_choice(r,reg):
 code=row_code(r)
 candidates=[t for t in reg if not t['key'].startswith('_') and t['file']!='sample.xlsx']
 if not candidates and not reg:return None,'No uploaded templates'
 direct=[t for t in candidates if t.get('match_code') and norm(t['match_code']) in {norm(get(r,'DeviceType','Device Type','Instrument Code')),norm(get(r,'InstrumentType','Device Desc','Instrument Description'))}]
 if len(direct)==1:return direct[0],''
 if len(direct)>1:return None,'Multiple explicitly matched templates'
 explicit=[t for t in candidates if t.get('match_code') and code and type_code(t['match_code'])==code]
 if len(explicit)==1:return explicit[0],''
 if len(explicit)>1:return None,'Multiple explicitly matched templates for '+code
 exact=[t for t in candidates if template_class(t)==code and code]
 if len(exact)==1:return exact[0],''
 if len(exact)>1:return None,'Multiple templates for '+code
 # One compatible family is allowed; different subtypes remain ambiguous.
 family=code.split('-')[0]
 fam=[t for t in candidates if family and template_class(t).split('-')[0]==family]
 if len(fam)==1 and ('-' not in code or template_class(fam[0])==family):return fam[0],''
 if len(fam)>1:return None,'Multiple compatible templates for '+code
 return None,'No matching uploaded template for '+(code or s(get(r,'DeviceType','Device Type','InstrumentType')) or 'unknown type')
def auto_allocate(st,mode='document'):
 reg=st['registry'];docs={};counts=Counter();used={s(get(r,'DocumentNo','Datasheet No.','Datasheet')) for r in st['index']} if mode=='document' else set();n=0;alloc=[]
 for r in st['index']:
  tag=s(get(r,'TagNo','Tag','Tag Number'))
  if tag in MISSING:continue
  t,why=template_choice(r,reg);code=row_code(r);key=t['key'] if t else '';typ=(t['type'] if t else s(get(r,'InstrumentType','Device Desc.')) or TYPE_NAMES.get(code,code))
  existing=s(get(r,'DocumentNo','Datasheet No.','Datasheet'))
  # A document number equal to the instrument tag is normally an individual placeholder;
  # preserve it when single mode is selected, otherwise use a group per template.
  doc=existing if mode=='document' and existing not in MISSING and existing.upper()!=tag.upper() else ''
  group=(tag if mode=='single' else key or code or typ or tag)
  if not doc:
   if group not in docs:
    n+=1; candidate=s(st['options'].get('prefix') or 'DS')+'-'+str(n).zfill(3)
    while candidate in used:
     n+=1;candidate=s(st['options'].get('prefix') or 'DS')+'-'+str(n).zfill(3)
    docs[group]=candidate;used.add(candidate)
   doc=docs[group]
  counts[doc]+=1
  alloc.append(dict(DocumentNo=doc,InstrumentType=typ,Template=key,TagNo=tag,Position=counts[doc],Rev=s(st['project'].get('Rev') or get(r,'Rev','Revision')),Generate='Yes',AutoIssue=why))
 return alloc

def register_templates(st,w,name,kind,sheet,original_filename,scope='',type_name=''):
 reg=st['registry'];role={'cover':'_COVER','taglist':'_TAG_LIST','items':'_ITEMS','notes':'_NOTES','divider':'_DIVIDER'}.get(kind)
 titles=[sheet] if sheet else w.sheetnames if kind=='templates' else [w.sheetnames[0]]
 if kind=='templates':
  reg[:]=[r for r in reg if r['file']!='sample.xlsx']
  st['custom_templates']=True
 rows=[]
 for title in titles:
  ws=w[title];r=role or ('' if kind=='templates' and scope and sheet else sheet_role(title))
  if kind=='templates' and not sheet and not r and norm(title) in ('instrumentindex','processdatasheet','fieldmapping','templateregistry','templatemap','multitaglist','additionalparameters','schedulefields','control','validationreport','datasheetindex'):continue
  code='' if r else sheet_type(ws,original_filename if len(titles)==1 else '')
  # A generic single worksheet with an unambiguous one-type index is allowed.
  index_types={row_code(x) for x in st['index'] if row_code(x)}
  if not code and not r and len(titles)==1 and st.get('custom_index') and len(index_types)==1:code=next(iter(index_types))
  if not r and not code and len(titles)>1:continue
  target=s(scope).upper()
  if not r and target:code=type_code(target) or type_code(type_name) or code
  if r and r!='_COVER' and not target and kind=='templates':
   detected=type_code(title)
   if detected:target=detected
  if r=='_COVER':target=''
  if target and (target.startswith('_') or len(target)>80 or not re.fullmatch(r'[A-Z0-9][A-Z0-9 ._-]*',target)):raise ValueError('Invalid instrument template code')
  if target and not r and len(titles)!=1:raise ValueError('Select one worksheet when assigning a common template code.')
  key=(r+'@'+target if target and r else r) or target or code or title
  existing=next((x for x in reg if x['key']==key and x.get('original_filename')==original_filename and x['sheet']==title),None)
  if r or target:reg[:]=[x for x in reg if x['key'].upper()!=key.upper()]
  elif existing:reg.remove(existing)
  elif any(x['key']==key for x in reg):
   base=key;num=2
   while any(x['key']==base+'-'+str(num) for x in reg):num+=1
   key=base+'-'+str(num)
  indexed=[int(m.group(2)) for row in ws for c in row if isinstance(c.value,str) for m in TOKEN.finditer(c.value) if m.group(2)]
  row=dict(key=key,type=(type_name or TYPE_NAMES.get(code,'') or target) if not r else '',autotype=code,role=r or '',scope=target if r else '',match_code=target if target and not r else '',file=name,sheet=title,original_filename=original_filename,layout='Static' if r in ('_COVER','_NOTES','_DIVIDER') else 'Rows' if r else 'Positions' if indexed else 'Common',capacity=max(indexed) if indexed else 1,start=10,block=1,required='TagNo,InstrumentType' if not r else '',itemfields='',cells={},defaults={},printmode='Template',auto=True)
  reg.append(row);rows.append(row)
 if not rows:raise ValueError('No instrument datasheet worksheet identified. Enter its worksheet name or use an instrument-specific filename.')
 return rows

def label_token(label,headers):
 canonical_name,unit=canonical(label)
 if canonical_name in SYSTEM:
  return canonical_name,'','System field'
 h,why=matches(label,headers)
 if h:
  return canonical_name if re.fullmatch(r'[\w .-]+',canonical_name) else 'Auto_'+norm(canonical_name),h[0],'Source column'
 return '', '', why

def scan_template(ws,t,headers,manual_mappings):
 # Map only empty, formatted right-hand fields. Never replace formulas, constants,
 # existing placeholders, another label, or a merged-cell child.
 merges={}
 for mr in ws.merged_cells.ranges:
  merges[(mr.min_row,mr.min_col)]=(mr.max_row,mr.max_col)
 existing=t.get('cells',{});old=t.get('auto_cells',{})
 cells={a:v for a,v in existing.items() if a not in old or old[a]!=v};auto={};report=[];newmaps={}
 def add(label,addr,token,source,method):
  if addr in cells or addr in auto:return
  auto[addr]=token;report.append(dict(template=t['key'],cell=addr,field=label,source=source or token,status='Mapped',method=method))
  if source and norm(token)!=norm(source) and norm(token) not in manual_mappings:newmaps[norm(token)]=dict(token=token,source=source,origin='Auto',formula='',automatic=True)
 # Explicit tokens are stronger than nearby labels; do not re-map their cells.
 for row in ws:
  for c in row:
   if not isinstance(c.value,str):continue
   for m in TOKEN.finditer(c.value):
    tok=m.group(1).strip();base=canonical(tok)[0];source,why=matches(tok,headers)
    if norm(tok) in manual_mappings or tok in t.get('defaults',{}) or base in SYSTEM or re.fullmatch(r'Field(?:Label|Value)\d+',tok,re.I):
     report.append(dict(template=t['key'],cell=c.coordinate,field=tok,source='Existing mapping / system',status='Mapped',method='Existing placeholder'))
    elif source:
     if norm(tok)!=norm(source[0]):newmaps[norm(tok)]=dict(token=tok,source=source[0],origin='Auto',formula='',automatic=True)
     report.append(dict(template=t['key'],cell=c.coordinate,field=tok,source=source[0],status='Mapped',method='Existing placeholder'))
    else:report.append(dict(template=t['key'],cell=c.coordinate,field=tok,source=why,status='Unresolved',method='Existing placeholder'))
 # For cover/datasheet labels, scan direct right-hand cell (merged anchors respected).
 role=t.get('role') or t['key'].split('@')[0]
 if role not in ('_TAG_LIST','_ITEMS'):
  for row in ws.iter_rows(min_row=1,max_row=min(ws.max_row,350),min_col=1,max_col=min(ws.max_column,120)):
   for c in row:
    if isinstance(c,MergedCell) or not isinstance(c.value,str) or TOKEN.search(c.value) or c.data_type=='f':continue
    text=s(c.value).rstrip(':').strip()
    if not text or len(text)>100:continue
    known=canonical_key(text) in LOOKUP or any(canonical_key(text)==canonical_key(h) for h in headers)
    if not known:continue
    tok,src,why=label_token(text,headers)
    end=merges.get((c.row,c.column),(c.row,c.column))[1];target=ws.cell(c.row,end+1)
    if isinstance(target,MergedCell):continue
    if not blank(target.value):
     # Already populated original template field or an explicit placeholder.
     continue
    if not (target.has_style or (target.row,target.column) in merges):
     continue
    # Some native datasheets have a units cell immediately after the value.
    target_end=merges.get((target.row,target.column),(target.row,target.column))[1]
    unit_cell=ws.cell(target.row,target_end+1)
    declared=UNIT_ALIASES.get(norm(unit_cell.value),'') if not isinstance(unit_cell,MergedCell) else ''
    if src and declared and canonical(src)[1]!=declared:
     tok='';why='Unit mismatch or source unit not declared ('+declared+')'
    if not tok:
     report.append(dict(template=t['key'],cell=target.coordinate,field=text,source=why,status='Unresolved',method='Blank field left unchanged'))
    else:add(text,target.coordinate,tok,src,'Adjacent styled blank cell')
 else:
  # Detect actual repeating table header. Only accept a row with tag/item identity
  # plus another recognized field; first row beneath header must be blank and styled.
  identity='tagno' if role=='_TAG_LIST' else 'itemref'
  best=None
  for row in ws.iter_rows(min_row=1,max_row=min(ws.max_row,150),max_col=min(ws.max_column,100)):
   cols=[]
   for c in row:
    if isinstance(c,MergedCell) or not isinstance(c.value,str) or TOKEN.search(c.value):continue
    tok,src,why=label_token(c.value,headers)
    if tok:cols.append((c,tok,src))
   if any(norm(x[1])==identity for x in cols) and len(cols)>=2:
    if best is None or len(cols)>len(best):best=cols
  if best:
   start=max(merges.get((c.row,c.column),(c.row,c.column))[0] for c,_,_ in best)+1
   # Existing explicit token at repeat row is retained; blank formatted slots are auto mapped.
   valid=[]
   for c,tok,src in best:
    target=ws.cell(start,c.column)
    if isinstance(target,MergedCell):continue
    if isinstance(target.value,str) and TOKEN.search(target.value):valid.append((target,tok,src));continue
    if blank(target.value) and (target.has_style or (target.row,target.column) in merges):valid.append((target,tok,src));add(s(c.value),target.coordinate,tok,src,'Repeat-table heading')
   if len(valid)>=2 and any(norm(x[1])==identity for x in valid):
    block=max(merges.get((c.row,c.column),(c.row,c.column))[0]-start+1 for c,_,_ in valid);cap=1
    for ri in range(start+block,ws.max_row+1,block):
     candidates=[ws.cell(ri,c.column) for c,_,_ in valid]
     if any(isinstance(x,MergedCell) or not blank(x.value) or not(x.has_style or (x.row,x.column) in merges) for x in candidates):break
     cap+=1
    t['start']=start;t['block']=block;t['capacity']=cap;t['layout']='Rows'
    if role=='_ITEMS':t['direct_item_fields']=[tok for _,tok,_ in valid if norm(tok) not in ('itemref','quantity')]
    if role=='_TAG_LIST':t['direct_tag_fields']=[tok for _,tok,_ in valid]
   else:report.append(dict(template=t['key'],cell='',field='Repeating table',source='No preformatted empty row',status='Unresolved',method='Schedule layout'))
  elif not any(norm(m.group(1))==identity for row in ws for c in row if isinstance(c.value,str) for m in TOKEN.finditer(c.value)):report.append(dict(template=t['key'],cell='',field='Repeating table',source='Header not recognized',status='Unresolved',method='Schedule layout'))
 # Preserve literal 'REFER TAG LIST' instructions in a common datasheet, while
 # separately registering the corresponding fields for the Annexure.
 if not t['key'].startswith('_'):
  refs=[];ref_errors=[]
  for row in ws.iter_rows(min_row=1,max_row=min(ws.max_row,350),min_col=1,max_col=min(ws.max_column,120)):
   real=[c for c in row if not isinstance(c,MergedCell) and c.value is not None]
   targets=[c for c in real if re.fullmatch(r'(?:refer(?: to)?|see)\s+(?:the\s+)?(?:tag\s+list(?:ing)?|index\s+sheet|instrument\s+index|annexure|annexture)',s(c.value),re.I)]
   if not targets:continue
   labels=[]
   for c in real:
    if c.column>=targets[0].column or not isinstance(c.value,str):continue
    name,unit=canonical(c.value)
    if norm(name) in LOOKUP or any(canonical_key(c.value)==canonical_key(h) for h in headers):labels.append((c,name))
   # Pair parallel fields only if unambiguous; don't assign values to existing literals.
   pairs=list(zip(labels,targets)) if len(labels)==len(targets) else []
   if not pairs and labels:
    # Parallel native datasheet fields: labels on the left, value cells on
    # the right (e.g. Equipment Number / Drawing Number, N/A / See Index Sheet).
    # Only pair when all slots can be accounted for in order.
    last_label=labels[-1][0].column
    slots=[c for c in real if last_label<c.column<=targets[-1].column]
    if len(slots)==len(labels):
     pairs=[(lab,cell) for lab,cell in zip(labels,slots) if cell in targets]
   if len(pairs)!=len(targets):
    report.append(dict(template=t['key'],cell=','.join(c.coordinate for c in targets),field='Refer tag list',source='Could not identify unambiguous matching label(s)',status='Unresolved',method='Reference label'));continue
   for (lc,label),target in pairs:
    text=s(lc.value);declared=canonical(text)[1]
    if not declared:
     units=[UNIT_ALIASES.get(norm(c.value),'') for c in real if lc.column<c.column<target.column]
     units=[u for u in units if u]
     if len(set(units))==1:declared=units[0]
    search=text if not declared or canonical(text)[1] else text+' ('+declared+')'
    tok,src,why=label_token(search,headers)
    if not tok:
     tok=label if re.fullmatch(r'[\w .-]+',label) else 'Auto_'+norm(label)
     status='Unresolved';why=why or 'No source column'
     if 'Unit mismatch' in why or 'Ambiguous' in why:ref_errors.append(tok)
    else:
     status='Mapped';why=src or tok
     if src and norm(src)!=norm(tok) and norm(tok) not in manual_mappings:newmaps[norm(tok)]=dict(token=tok,source=src,origin='Auto',formula='',automatic=True)
    refs.append(tok)
    report.append(dict(template=t['key'],cell=target.coordinate,field=text,source=why,status=status,method='Reference field for Annexure'))
  t['reference_fields']=list(dict.fromkeys(refs));t['reference_errors']=ref_errors
 t['cells']={**cells,**auto};t['auto_cells']=auto;t['auto_report']=report
 return newmaps,report

def format_notices(path):
 try:
  with zipfile.ZipFile(path) as z:
   names=z.namelist();result=[]
   if any(n.startswith('xl/charts/') and n.endswith('.xml') for n in names):result.append('Workbook has charts; chart fidelity is not guaranteed in generated copies.')
   if any(n.startswith('xl/externalLinks/') for n in names):result.append('External workbook links are not retained.')
   if any(n.endswith('.vml') for n in names):result.append('Workbook has legacy VML objects; original object fidelity is not guaranteed.')
   for n in names:
    if n.startswith('xl/drawings/drawing') and n.endswith('.xml'):
     raw=z.read(n)
     if re.search(rb'<(?:[\w]+:)?(?:sp|grpSp|cxnSp|graphicFrame)(?:\s|>)',raw):
      result.append('Workbook has shapes or drawing objects; unsupported objects may not be preserved.');break
   return result
 except Exception:return ['Could not assess advanced Excel objects.']
def automatic(st,root,reallocate=False,mode='document'):
 # Retain explicitly supplied mappings; regenerate automatically inferred aliases.
 manual=[m for m in st.get('mappings',[]) if not m.get('automatic')]
 if st.get('custom_index') and not st.get('legacy'):
  manual=[m for m in manual if not m.get('sample_mapping')]
 mkeys={norm(m.get('token')) for m in manual};headers=canonical_headers(st.get('index',[]))+canonical_headers(st.get('process',[]));headers=list(dict.fromkeys(headers))
 for p in st.get('parameters',[]):
  h=get(p,'Parameter','ParameterName')
  if h and h not in headers:headers.append(h)
 report=[];cache={}
 for t in st['registry']:
  if t['file']=='sample.xlsx' or not t.get('auto'):continue
  try:
   if t['file'] not in cache:cache[t['file']]=workbook(root/t['file'])
   ws=cache[t['file']][t['sheet']];t['format_notices']=format_notices(root/t['file'])
   if not t['key'].startswith('_'):
    explicit_class=type_code(t.get('match_code')) or (type_code(t.get('type')) if t.get('match_code') else '')
    detected=sheet_type(ws,t.get('original_filename',''))
    if explicit_class:t['autotype']=explicit_class
    elif detected=='DPT' and t.get('autotype') in ('PT',''):
     t['autotype']='DPT'
     if type_code(t.get('type')) in ('PT',''):t['type']=TYPE_NAMES['DPT']
   # Resolve generic one-type sheet after index is uploaded.
   if not t['key'].startswith('_') and not t.get('autotype'):
    codes={row_code(r) for r in st['index'] if row_code(r)}
    if len(codes)==1:t['autotype']=next(iter(codes));t['type']=TYPE_NAMES.get(t['autotype'],t['type'])
   mm,rr=scan_template(ws,t,headers,{norm(m.get('token')) for m in manual if not s(m.get('scope')) or s(m.get('scope')).upper()==(t.get('scope') or t['key']).upper()});t['auto_mappings']=list(mm.values());report.extend(rr)
  except Exception as e:report.append(dict(template=t['key'],cell='',field='Template scan',source=str(e),status='Unresolved',method='Scan failure'))
 st['mappings']=manual
 if reallocate and st.get('custom_index') and not st.get('explicit_allocations'):st['allocations']=auto_allocate(st,mode)
 elif st.get('custom_templates') and st.get('allocations'):
  index={s(get(r,'TagNo','Tag','Tag Number')).upper():r for r in st['index']}
  for a in st['allocations']:
   r=index.get(s(a['TagNo']).upper(),{})
   # Preserve intentional uploaded keys when they point to a real custom template.
   if any(x['key']==a['Template'] and x['file']!='sample.xlsx' for x in st['registry']):continue
   t,why=template_choice(r or a,st['registry']);a['Template']=t['key'] if t else '';a['AutoIssue']=why
   if t:a['InstrumentType']=t['type'] or a['InstrumentType']
 st['auto_report']=report
 return st
