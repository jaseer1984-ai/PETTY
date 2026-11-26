from openpyxl import load_workbook
from lxml import etree
from io import BytesIO
from zipfile import ZipFile
from datetime import datetime,date
from collections import defaultdict,deque
import base64,zlib,re,time
from pathlib import Path

def generate_dashboard(input_bytes):
    source=load_workbook(BytesIO(input_bytes),read_only=True,data_only=True)
    try:
        return _generate(source)
    finally:
        source.close()

def _generate(source):
    template_bytes=Path(__file__).with_name("dashboard_template.xlsx").read_bytes()
    NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    q=lambda name:'{%s}%s'%(NS,name)
    ns={'x':NS}
    # The original dashboard workbook uses these fixed sheet numbers.
    ledger_map={'Sheet1':4,'Harshan':5,'ABDULLAH':6,'AHMAD RASHIK':7,'HUSSIEN':8,'AMAR AL MURSHIDI':9,'ABDUL RAHMAN (DRIVER)':10}
    missing=[s for s in source.sheetnames if s not in ledger_map]
    absent=[s for s in ledger_map if s not in source.sheetnames]
    if absent: raise ValueError('Required sheets missing: '+', '.join(absent))
    if missing: raise ValueError('New foreman not supported by this exact-format template: '+', '.join(missing))

    def text_value(cell,strings):
        if cell is None:return None
        typ=cell.get('t'); v=cell.find(q('v'))
        if typ=='inlineStr':return ''.join(cell.itertext())
        if v is None:return None
        if typ=='s':return strings[int(v.text)]
        if typ=='b':return v.text=='1'
        try:return float(v.text)
        except (ValueError,TypeError):return v.text

    def put(row,col,value):
        address=f'{col}{row.get("r")}'
        cells={re.match(r'[A-Z]+',c.get('r')).group():c for c in row.findall(q('c'))}
        cell=cells.get(col)
        if cell is None:
            cell=etree.Element(q('c'),r=address)
            # Insert in proper column order
            def idx(s):
                v=0
                for ch in s:v=v*26+ord(ch)-64
                return v
            target=idx(col)
            for i,old in enumerate(row):
                if old.tag!=q('c'):continue
                if idx(re.match(r'[A-Z]+',old.get('r')).group())>target:
                    row.insert(i,cell);break
            else:row.append(cell)
        for child in list(cell):
            if child.tag in (q('v'),q('f'),q('is')):cell.remove(child)
        cell.attrib.pop('t',None)
        if value is None:return
        if isinstance(value,(date,datetime)):
            from openpyxl.utils.datetime import to_excel
            value=to_excel(value)
        if isinstance(value,bool):cell.set('t','b');etree.SubElement(cell,q('v')).text='1' if value else '0'
        elif isinstance(value,(float,int)):etree.SubElement(cell,q('v')).text=str(value)
        else:
            cell.set('t','inlineStr'); inline=etree.SubElement(cell,q('is')); etree.SubElement(inline,q('t')).text=str(value)

    def normalize(s):return re.sub(r'\s+',' ',str(s or '').strip().lower())

    with ZipFile(BytesIO(template_bytes)) as tin:
        shared=[]
        if 'xl/sharedStrings.xml' in tin.namelist():
            root=etree.fromstring(tin.read('xl/sharedStrings.xml'))
            shared=[''.join(si.itertext()) for si in root.findall(q('si'))]
        replacement={}
        report=[]
        for input_name,sheet_no in ledger_map.items():
            if input_name not in source.sheetnames:continue
            path=f'xl/worksheets/sheet{sheet_no}.xml'
            root=etree.fromstring(tin.read(path))
            sheet_data=root.find(q('sheetData'))
            rows={int(r.get('r')):r for r in sheet_data.findall(q('row'))}
            history=defaultdict(deque)
            for r in range(7,107):
                row=rows.get(r)
                if row is None:continue
                cells={re.match(r'[A-Z]+',c.get('r')).group():c for c in row.findall(q('c'))}
                val=lambda col:text_value(cells.get(col),shared)
                key=(normalize(val('E')),round(float(val('G')) if isinstance(val('G'),(int,float)) else 0,2),round(float(val('F')) if isinstance(val('F'),(int,float)) else 0,2))
                if val('E') is not None:history[key].append((val('D'),val('H'),val('L'),val('C')))
            src=source[input_name]
            entries=[];last_date=None
            header=None
            for row_no, vals in enumerate(src.iter_rows(min_row=1,max_row=10,values_only=True),1):
                labels=[normalize(v) for v in vals]
                if all(k in labels for k in ('date','particulars','debit','credit','balance','remarks')):
                    header=row_no; cols={k:labels.index(k) for k in ('date','particulars','debit','credit','balance','remarks')}; break
            if header is None: raise ValueError(f'{input_name}: required ledger headers not found')
            for row_no, vals in enumerate(src.iter_rows(min_row=header+1,values_only=True),header+1):
                dt,desc,debit,credit,bal,remarks=(vals[cols[k]] for k in ('date','particulars','debit','credit','balance','remarks'))
                if isinstance(dt,(datetime,date)):last_date=dt
                elif isinstance(dt,str):
                    m=re.search(r'(\d{1,2})/(\d{1,2})/(\d{4})',dt)
                    if m:
                        try:last_date=datetime(int(m.group(3)),int(m.group(2)),int(m.group(1)))
                        except ValueError:pass
                if not entries and (not desc or normalize(desc)=='opening balance') and isinstance(bal,(int,float)) and bal and debit is None and credit is None:
                    entries.append((last_date,'Opening balance brought forward',max(bal,0),max(-bal,0),'Opening balance carried from the source ledger.')); continue
                if not desc or normalize(desc) in ('total','opening balance','particulars'):continue
                if not isinstance(debit,(int,float)) and not isinstance(credit,(int,float)):continue
                if last_date and entries and entries[0][0] is None and entries[0][1]=='Opening balance brought forward':
                    entries[0]=(last_date,*entries[0][1:])
                entries.append((last_date,desc,debit,credit,remarks))
            if len(entries)>100:raise ValueError(f'{input_name}: {len(entries)} entries exceed 100-row dashboard capacity. Stopped to avoid lost transactions.')
            for r in range(7,107):
                row=rows.get(r)
                if row is None:continue
                for col in ('A','B','C','D','E','F','G','H','I','K','L'):
                    put(row,col,None)
            unmatched=0
            for i,(dt,desc,debit,credit,remarks) in enumerate(entries):
                r=7+i;row=rows[r]
                cash=float(debit) if isinstance(debit,(int,float)) else 0;expense=float(credit) if isinstance(credit,(int,float)) else 0
                key=(normalize(desc),round(expense,2),round(cash,2))
                if history[key]:category,status,code,vendor=history[key].popleft()
                else:category,status,code,vendor='Other','Pending',None,None;unmatched+=1
                vals={'A':dt,'B':f'{"OFF" if input_name=="Sheet1" else re.sub("[^A-Z]","",input_name.upper())[:5]}-{i+1}',
                      'C':vendor,'D':category,'E':desc,'F':cash if cash else None,'G':expense if expense else None,
                      'H':status if expense else None,'K':remarks,'L':code}
                for col,value in vals.items():put(row,col,value)
            replacement[path]=etree.tostring(root,xml_declaration=False,encoding='utf-8')
            report.append((input_name,len(entries),unmatched))

        # Correct the cost code status (Mixed when both approved and pending).
        path='xl/worksheets/sheet3.xml'
        root=etree.fromstring(tin.read(path))
        for row in root.find(q('sheetData')).findall(q('row')):
            r=int(row.get('r'))
            if not 37<=r<=136:continue
            cell=next((c for c in row.findall(q('c')) if c.get('r')==f'K{r}'),None)
            if cell is None:continue
            f=cell.find(q('f'))
            if f is None:f=etree.SubElement(cell,q('f'))
            f.text=f'IF(E{r}="","",IF(AND(F{r}>0,G{r}>0),"Mixed",IF(G{r}>0,"Pending",IF(F{r}>0,"Approved","No activity"))))'
            v=cell.find(q('v'))
            if v is not None:cell.remove(v)
        replacement[path]=etree.tostring(root,xml_declaration=False,encoding='utf-8')
        output=BytesIO()
        # Force Excel to refresh formula values on open.
        wb=etree.fromstring(tin.read('xl/workbook.xml'))
        calc=wb.find(q('calcPr'))
        if calc is None: calc=etree.SubElement(wb,q('calcPr'))
        calc.set('calcMode','auto'); calc.set('fullCalcOnLoad','1'); calc.set('forceFullCalc','1')
        replacement['xl/workbook.xml']=etree.tostring(wb,encoding='utf-8')
        with ZipFile(output,'w') as tout:
            for item in tin.infolist():
                tout.writestr(item,replacement.get(item.filename,tin.read(item.filename)))
    return output.getvalue(), report
