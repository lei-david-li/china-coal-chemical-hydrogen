"""Run the Vensim-format models with PySD and rebuild the workbook."""
from pathlib import Path
import json, math, sys, tempfile, shutil
import openpyxl
import pysd
ROOT=Path(__file__).resolve().parents[1]
W=ROOT/'Data'/'Supplementary_Data.xlsx'
OUT=ROOT/'Models'/'Run_Outputs'
OUT.mkdir(exist_ok=True)
S=['S0_BAU','S1_Policy','S2_fix','S3_final']
X=['EXT_Baseline','EXT_ZeroSubsidy','EXT_Carbon500pct','SENS_GreenPower010','SENS_GreenPower020','SENS_GreenPower030']
COL=['灰氢产量','蓝氢产量','绿氢产量','灰氢单位成本','蓝氢单位成本','绿氢单位成本','灰氢综合成本','蓝氢综合成本','绿氢综合成本','绿电价','碳价','总碳排放量','氢气需求总量']
INV=[p+'氢投资份额' for p in '灰蓝绿']
CAP=[p+'氢产能' for p in '灰蓝绿']
def run(name, params=None, src=None, initial="original"):
    base=(src or ROOT/'Models')/f'Model_{name}.mdl'
    with tempfile.TemporaryDirectory(prefix='xyy-pysd-') as folder:
        path=Path(folder)/base.name
        shutil.copyfile(base,path)
        m=pysd.read_vensim(path, encoding='utf-8')
        return m.run(params=params or {},initial_condition=initial,return_columns=COL+INV+CAP)
def indicators(a):
    q=list(a.iloc[:3]); demand=float(a.iloc[12]); total=sum(q); s=[v/total for v in q]
    return [demand,total,total/demand,sum(v*ef for v,ef in zip(s,[20,8,.6])),
            s[0],s[0]*demand,s[1],s[1]*demand,s[2],s[2]*demand]
def setrow(sheet,i,values):
    for j,v in enumerate(values,1): sheet.cell(i,j,v)
def run_metrics(a,b):
    n=indicators(a.loc[2060]); z=indicators(b.loc[2060]); q=a.iloc[:,:3]
    return [float(n[0]),float(n[1]),float(n[2]),float(n[3]),float(1-n[3]/z[3]),
            float(n[6]),next((int(y) for y in q.index if q.loc[y].iloc[2]>q.loc[y].iloc[0]),None)]
def main():
    wb=openpyxl.load_workbook(W)
    an,nt,ex=(wb[x] for x in ['Annual Outputs','Normalized Results','Extreme Tests'])
    if len(sys.argv)>2:
        prev=openpyxl.load_workbook(sys.argv[2],read_only=True,data_only=True)
        old_rows=list(prev['Annual Outputs'].values)[1:]
        old_ex=list(prev['Extreme Tests'].values)[1:]
        prev.close()
    else:
        old_rows=list(an.values)[1:]; old_ex=list(ex.values)[1:]
    models={n:run(n) for n in S+X}
    original=Path(sys.argv[1]) if len(sys.argv)>1 else None
    gaps={}; stable=0; checks=0; max_error=0
    for i,n in enumerate(S):
        a=models[n]
        if original:
            b=run(n,src=original)
            for j,y in enumerate(a.index):
                for v,ref in zip(b.loc[y].iloc[:13],old_rows[i*37+j][2:]):
                    e=abs(v-ref)/max(1,abs(ref)); max_error=max(max_error,e); checks+=1
                    assert e<3e-5, (n,y,v,ref,e)
                for k in [3,4,5,6,7,8,9,10,*range(13,19)]:
                    assert a.loc[y].iloc[k]==b.loc[y].iloc[k], (n,y,k)
                    stable+=1
            gaps[n]=[sum(abs(a[c]-b[c])>1e-9) for c in COL]
        for j,(year,row) in enumerate(a.iterrows(),i*37+2):
            setrow(an,j,[n[:2],int(year),*map(float,row.iloc[:13])])
            setrow(nt,j,[n[:2],int(year),*indicators(row)])
    for j,y in enumerate(range(2024,2061),2):
        inv=[models[n].loc[y,INV] for n in X]
        vals=[sum(inv[0].iloc[1:]),sum(inv[1].iloc[1:]),inv[0].iloc[0],inv[2].iloc[0],*[s.iloc[2] for s in inv[3:]]]
        for a,b in zip(vals,old_ex[j-2][1:]):
            assert math.isclose(a,b,rel_tol=2e-6,abs_tol=1e-10), (y,a,b)
        setrow(ex,j,[y,*map(float,vals)])
    for n,a in models.items(): a.to_csv(OUT/f'{n}.csv',index_label='year',encoding='utf-8-sig')
    variants=[
      ('Main specification',models[S[0]],models[S[3]]),
      ('Reference demand: 3% only',run(S[0],{'指数固定增量':0}),run(S[3],{'指数固定增量':0})),
      ('Initial grey stock: 2800',run(S[0],initial=(2024,{'灰氢产能':2800})),run(S[3],initial=(2024,{'灰氢产能':2800}))),
      ('S3 grey retirement: 9.8%',models[S[0]],run(S[3],{'灰氢退出率':.098})),
    ]
    # The workbook supplies field definitions and formatting. Refresh only the results.
    ws = wb['Demand Sensitivity']
    for spec_number, (n,b,a) in enumerate(variants,1):
        values = [n, *run_metrics(a, b)]
        for col, value in enumerate(values, 1):
            ws.cell(spec_number + 1, col).value = value
        if n != 'Main specification':
            a.to_csv(OUT/f'S3_sensitivity_{spec_number}.csv',index_label='year',encoding='utf-8-sig')
        if n in ['Reference demand: 3% only','Initial grey stock: 2800']:
            b.to_csv(OUT/f'S0_sensitivity_{spec_number}.csv',index_label='year',encoding='utf-8-sig')
    wb.save(W)
    print(json.dumps(dict(old_workbook_values_checked=checks,max_old_scaled_error=max_error,identical_cost_stock_investment_values=stable,changed_counts=dict(zip(COL,zip(*gaps.values()))) if gaps else {},diagnostic_values_checked=259,pysd=pysd.__version__),ensure_ascii=False,indent=2))
if __name__=='__main__': main()
