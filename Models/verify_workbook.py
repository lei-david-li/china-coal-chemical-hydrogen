"""Check retained workbook post-processing; does NOT run Vensim.

Usage: python verify_workbook.py [path/to/Supplementary_Data.xlsx]
Requires Python 3 and openpyxl. A failed check exits with a nonzero status.
"""
from pathlib import Path
import sys, math, json
from openpyxl import load_workbook

default=Path(__file__).resolve().parents[1]/'Data'/'Supplementary_Data.xlsx'
p=Path(sys.argv[1]) if len(sys.argv)>1 else default
wb=load_workbook(p,read_only=True,data_only=True)
def rows(name):
    records=list(wb[name].values)
    return {(r[0],r[1]):dict(zip(records[0],r)) for r in records[1:] if r[0] is not None}
annual=rows('Annual Outputs');normalized=rows('Normalized Results')
assert len(annual)==len(normalized)==148
assert set(annual)==set(normalized)
checks=0;maximum_error=0
for key,a in annual.items():
    n=normalized[key]
    q=[a[x+'_hydrogen_output'] for x in ['grey','blue','green']]
    supply=sum(q);demand=a['hydrogen_demand']
    expected={'demand':demand,'original_supply':supply,'coverage_ratio':supply/demand,
              'emission_intensity_tCO2_per_tH2':sum(ef*v/supply for ef,v in zip([20,8,.6],q))}
    for pathway,v in zip(['grey','blue','green'],q):
        expected[pathway+'_h2_share']=v/supply
        expected[pathway+'_h2_demand_normalized_output']=demand*v/supply
    for col,value in expected.items():
        actual=n[col];checks+=1
        error=abs(actual-value)/max(1,abs(value));maximum_error=max(maximum_error,error)
        assert math.isclose(actual,value,rel_tol=1e-9,abs_tol=1e-8),(key,col,actual,value)
wb.close()
print(json.dumps({'annual_records':len(annual),'normalized_records':len(normalized),
 'checks':checks,'maximum_scaled_error':maximum_error,'passed':True,
 'scope':'Retained workbook arithmetic only; no Vensim run or independent raw-export reconstruction.'},indent=2))
