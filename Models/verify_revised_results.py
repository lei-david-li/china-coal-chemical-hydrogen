"""Cross-check the revised simulation, workbook, and supplementary long tables."""
import csv, json, math, re
from pathlib import Path
import openpyxl
root=Path(__file__).resolve().parents[1]
w=openpyxl.load_workbook(root/'Data'/'Supplementary_Data.xlsx',read_only=True,data_only=True)
annual={(r[0],r[1]):r[2:] for r in list(w['Annual Outputs'].values)[1:]}
norm={(r[0],r[1]):r[2:] for r in list(w['Normalized Results'].values)[1:]}
assert len(annual)==len(norm)==148
shares=['灰氢投资份额','蓝氢投资份额','绿氢投资份额']
stocks=['灰氢产能','蓝氢产能','绿氢产能']
n_run=0
def equal(a,b):
    global n_run
    n_run+=1
    assert math.isclose(float(a),float(b),rel_tol=1e-11,abs_tol=1e-9),(a,b)
def records(name):
    with (root/'Models'/'Run_Outputs'/f'{name}.csv').open(encoding='utf-8-sig',newline='') as f:
        return {int(r['year']):list(r.values())[1:] for r in csv.DictReader(f)}
def replay(name,i,increment=1/56,kgrey=3000,ret=None):
    d=1; k=[kgrey,50,10]; rows={}
    for year in range(2024,2061):
        t=year-2024
        cp=91.8*(1+[.05,.12,.05,.12][i])**t
        ep=.3*(.98 if i<2 else .96)**t
        u=[12000,15000,ep*51200+5400*(.97 if i<2 else .94)**t]
        c=[u[0]+20*cp,u[1]+8*cp-[0,5000,0,3000][i],max(1,u[2]-[3000,500,1000,4000][i])]
        weights=[math.exp(-.0001*v) for v in c]
        inv=[x/sum(weights) for x in weights]
        demand=405*d
        lim=[.7*demand,.2*demand,(188900+37300*t)*1831.66*.00739884/51200]
        q=[min(a,b) for a,b in zip(k,lim)]
        emissions=sum(x*y for x,y in zip(q,[20,8,.6]))
        rows[year]=q+u+c+[ep,cp,emissions,demand]+inv+k
        delta=[[.03,.08,.03,.10][i] if ret is None else ret,.02,0]
        k=[v+(30000*w/cost-v*r) for v,w,cost,r in zip(k,inv,[8000,10000,12000],delta)]
        d=d+(increment+.03*d)
    data=records(name)
    for year,row in rows.items():
        for a,b in zip(row,data[year],strict=True): equal(a,b)
    return rows
names=['S0_BAU','S1_Policy','S2_fix','S3_final']
data={}
for i,n in enumerate(names):
    data[i]=replay(n,i)
    for y,r in data[i].items():
        for a,b in zip(annual[n[:2],y],r[:13],strict=True): equal(a,b)
        q=r[:3];d=r[12];tot=sum(q);s=[v/tot for v in q]
        expected=[d,tot,tot/d,r[11]/tot,s[0],s[0]*d,s[1],s[1]*d,s[2],s[2]*d]
        for a,b in zip(norm[n[:2],y],expected,strict=True): equal(a,b)
def first(rows,test): return next((y for y,r in rows.items() if test(r)),None)
assert [first(data[i],lambda r:r[8]<r[6]) for i in range(4)]==[2032,2033,2031,2027]
assert [first(data[i],lambda r:r[2]>r[0]) for i in range(4)]==[None,None,None,2060]
variants=[
    (data[0],data[3]),
    (replay('S0_sensitivity_2',0,increment=0),replay('S3_sensitivity_2',3,increment=0)),
    (replay('S0_sensitivity_3',0,kgrey=2800),replay('S3_sensitivity_3',3,kgrey=2800)),
    (data[0],replay('S3_sensitivity_4',3,ret=.098)),
]
for row,(base,alt) in zip(list(w['Demand Sensitivity'].values)[1:],variants,strict=True):
    b=base[2060]; a=alt[2060];q=sum(a[:3]);ei=a[11]/q
    for x,y in zip(row[1:7],[a[12],q,q/a[12],ei,1-ei/(b[11]/sum(b[:3])),a[1]/q],strict=True): equal(x,y)
    assert row[7]==first(alt,lambda r:r[2]>r[0])
tables=root/'Manuscript'/'Supplementary_Data_full_tables.tex'
latex=tables.read_text('utf8')
blocks=[
    ('annual-output-demand',annual,[0,1,2,12],[2,2,2,2]),
    ('annual-cost-price',annual,[3,4,5,9,10],[2,2,2,6,2]),
    ('annual-comprehensive-emissions',annual,[6,7,8,11],[2,2,2,2]),
    ('normalized-shares',norm,[0,1,2,3,4,6,8],[2,2,4,2,4,4,4]),
    ('normalized-outputs',norm,[5,7,9],[2,2,2])
]
cells=0
for table,vals,idx,digits in blocks:
    block=latex.split(r'\label{tab:full-'+table+'}',1)[1].split(r'\end{longtable}',1)[0]
    rows=re.findall(r'^(S[0-3]) & (\d{4}) & (.*?) \\\\',block,flags=re.M)
    assert len(rows)==148
    for n,y,body in rows:
        values=vals[n,int(y)]
        for t,k,d in zip(body.split(' & '),idx,digits,strict=True):
            assert abs(float(t)-values[k])<=0.5*10**(-d)+1e-9,(table,n,y,t,values[k])
            cells+=1
extreme=list(w['Extreme Tests'].values)[1:]
block=latex.split(r'\label{tab:full-extreme-tests}',1)[1].split(r'\end{longtable}',1)[0]
rows=re.findall(r'^(\d{4}) & (.*?) \\\\',block,flags=re.M)
assert len(rows)==37
for (y,body),record in zip(rows,extreme,strict=True):
    assert int(y)==record[0]
    for t,x in zip(body.split(' & '),record[1:],strict=True):
        assert abs(float(t)-x)<=.000050001
        cells+=1
w.close()
print(json.dumps({'simulation_workbook_comparisons':n_run,'supplementary_table_cells':cells,'annual_rows':148,'sensitivity_specifications':4,'passed':True},indent=2))
