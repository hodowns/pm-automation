import openpyxl, json, datetime, sys
p=r'C:\Users\hodowns\Downloads\Financial Report USPS SLED 11-9-2026.xlsx'
tabs=['PID Details','Fin Summary by PID','Burn Rate Analysis','Project Health Summary','Labor Summary','Labor Monthly','High Level Summary','One Pager']
wb=openpyxl.load_workbook(p,read_only=True,data_only=True)
out={}
def conv(v):
    if v is None: return None
    if isinstance(v,(datetime.datetime,datetime.date)): return v.strftime('%Y-%m-%d')
    if isinstance(v,float): return round(v,4)
    return v
for t in tabs:
    ws=wb[t]; rows=[]
    for r in ws.iter_rows(values_only=True):
        rows.append([conv(c) for c in r])
    while rows and all(c is None for c in rows[-1]): rows.pop()
    w=max((max((i for i,c in enumerate(r) if c is not None),default=-1) for r in rows),default=-1)+1
    rows=[r[:w]+[None]*(w-len(r)) for r in rows]
    out[t]=rows
    print(t,len(rows),w,flush=True)
json.dump(out,open(r'C:\Users\hodowns\Claude Projects VS CODE\Finance Report 2.0\_work\data.json','w'),separators=(',',':'))
