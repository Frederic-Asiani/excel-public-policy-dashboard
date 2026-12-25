"""Independent verification of CSV, cached Excel values and optional Calc recalculation."""
from pathlib import Path
import argparse,csv,json,math,statistics,zipfile
from openpyxl import load_workbook
ROOT=Path(__file__).resolve().parent
P=argparse.ArgumentParser()
P.add_argument('--recalc-dir',type=Path,help='Directory with independently recalculated default.xlsx and filtered.xlsx (as described in README).')
P.add_argument('--output',type=Path,default=ROOT/'verification.json')
A=P.parse_args()
ints=['budget_usd','depenses_usd','cible_physique','realise_physique','sites_cibles','sites_servis']
with (ROOT/'donnees_synthetiques.csv').open(encoding='utf8',newline='') as f:
 rows=list(csv.DictReader(f))
for r in rows:
 for k in ints:r[k]=int(r[k])
assert len(rows)==96
assert len({r['programme_id'] for r in rows})==96
assert len({(r['province'],r['secteur'],r['trimestre']) for r in rows})==96
assert (len({r['province'] for r in rows}),len({r['secteur'] for r in rows}),len({r['trimestre'] for r in rows}))==(6,4,4)
assert all(r['budget_usd']>0 and r['depenses_usd']>=0 and r['cible_physique']>0 and r['realise_physique']>0 and 0<=r['sites_servis']<=r['sites_cibles'] and r['sites_cibles']>0 for r in rows)
assert all(len({r['unite_physique'] for r in rows if r['secteur']==sec})==1 for sec in {r['secteur'] for r in rows})
def independent(rr):
  def sum_(k):return sum(x[k] for x in rr)
  budget=sum_('budget_usd');expense=sum_('depenses_usd')
  ratios=[x['realise_physique']/x['cible_physique'] for x in rr]
  fin=expense/budget;phy=math.fsum(ratios)/len(rr)
  single=len({x['unite_physique'] for x in rr})==1
  return {'budget_usd':budget,'depenses_usd':expense,'ecart_usd':expense-budget,
          'execution_financiere':fin,'realisation_physique_moyenne':phy,
          'objectif_atteint_part':len([x for x in rr if x['realise_physique']>=x['cible_physique']])/len(rr),
          'couverture_sites':sum_('sites_servis')/sum_('sites_cibles'),
          'sites_cibles_trimestres':sum_('sites_cibles'),'sites_servis_trimestres':sum_('sites_servis'),
          'ecart_financier_physique_pp':(fin-phy)*100,'observations':len(rr),
          'cout_par_unite_usd':expense/sum_('realise_physique') if single else None,
          'unite_physique':rr[0]['unite_physique'] if single else None}
def close(a,b):
 if isinstance(a,(int,float)) and isinstance(b,(int,float)):return math.isclose(a,b,rel_tol=1e-10,abs_tol=1e-10)
 return a==b
def check_dict(expected,actual):
 for k,v in expected.items():assert close(v,actual[k]),(k,v,actual[k])
result=json.loads((ROOT/'resultats.json').read_text())
default=independent(rows);check_dict(default,result['global'])
by=[('provinces','province'),('secteurs','secteur'),('trimestres','trimestre')]
for table,key in by:
 for value,actual in result[table].items():
  check_dict(independent([r for r in rows if r[key]==value]),actual)
scenario=result['scenario_filtre'];subset=[r for r in rows if r['province']==scenario['province'] and r['secteur']==scenario['secteur'] and r['trimestre']==scenario['trimestre']]
filtered=independent(subset);check_dict(filtered,scenario['resultats'])
book=ROOT/'Dashboard-Suivi-Programmes-Publics.xlsx'
formula_wb=load_workbook(book,data_only=False)
assert formula_wb.sheetnames==['Dashboard','Donnees','Calculs','Methode']
d=formula_wb['Dashboard'];assert len(d._charts)==2 and len(d.data_validations.dataValidation)==3
assert all(d[c].data_type=='f' for c in ['B10','F10','J10','N10','B14','F14','J14','N14','N16'])
assert all(formula_wb['Donnees'][f'{c}{n}'].data_type=='f' for c in 'LMN' for n in range(2,98))
assert 'Programmes' in formula_wb['Donnees'].tables
def validate_wb(path,expect,filters=None):
 w=load_workbook(path,data_only=True);dash=w['Dashboard'];calc=w['Calculs']
 expect_cells={'B10':'budget_usd','F10':'depenses_usd','J10':'execution_financiere','N10':'ecart_usd','B14':'realisation_physique_moyenne','F14':'objectif_atteint_part','J14':'couverture_sites','N14':'cout_par_unite_usd'}
 for c,k in expect_cells.items():
  expected=expect[k] if expect[k] is not None else 'N/D'
  assert close(dash[c].value,expected),(path.name,c,dash[c].value,expected)
 assert close(calc['B10'].value,expect['observations'])
 assert close(calc['B11'].value,expect['sites_cibles_trimestres'])
 assert close(calc['B12'].value,expect['sites_servis_trimestres'])
 assert dash['N16'].value==(expect['unite_physique'] or 'Secteur unique requis')
 pr,se,qt=filters or (None,None,None)
 for cell_start,dimensions,key,conditions in [
    (18,list(result['trimestres']), 'trimestre',{'province':pr,'secteur':se}),
    (25,list(result['secteurs']), 'secteur',{'province':pr,'trimestre':qt}),
    (32,list(result['provinces']), 'province',{'secteur':se,'trimestre':qt})]:
  for i,v in enumerate(dimensions,cell_start):
   rr=[r for r in rows if r[key]==v and all(x is None or r[k]==x for k,x in conditions.items())]
   exp=independent(rr)
   for col,k in [('B','execution_financiere'),('C','realisation_physique_moyenne'),('D','couverture_sites')]:
    assert close(calc[f'{col}{i}'].value,exp[k]),(path.name,key,v,col,calc[f'{col}{i}'].value,exp[k])
   if key=='province':
    assert close(calc[f'E{i}'].value,exp['ecart_financier_physique_pp'])
 for sheet in w:
  for row in sheet.iter_rows():
   for cell in row:
    assert cell.data_type!='e',(path.name,sheet.title,cell.coordinate,cell.value)
 return True
assert validate_wb(book,default)
# Ensure native chart caches are populated and agree with the independent aggregate.
for ch,(table,xkey) in zip(d._charts,[('trimestres','trimestre'),('secteurs','secteur')]):
 for series,key in zip(ch.series,['execution_financiere','realisation_physique_moyenne']):
  points=series.val.numRef.numCache.pt
  assert len(points)==4
  for pt,v in zip(points,result[table]):
   assert close(float(pt.v),independent([r for r in rows if r[xkey]==v])[key])
qa={'data_quality':{'unique_rows':96,'balanced_grain':[6,4,4],'positive_denominators':True,'sites_servis_le_sites_cibles':True},
    'independent_csv_computation':'PASS: total, all quarter/sector/province metrics and selected scenario',
    'formula_structure':'PASS: 96 × 3 row formulas, all KPI formulas, table, 2 native charts and 3 validated selectors',
    'cached_excel':'PASS: KPI, matrix, charts and no Excel error cells',
    'recalculated_default':'NOT RUN','recalculated_filtered':'NOT RUN'}
if A.recalc_dir:
 assert validate_wb(A.recalc_dir/'default.xlsx',default)
 assert validate_wb(A.recalc_dir/'filtered.xlsx',filtered,('Kinshasa','Santé','T3'))
 qa['recalculated_default']='PASS: independently recalculated with LibreOffice Calc'
 qa['recalculated_filtered']='PASS: Kinshasa / Santé / T3, all eight KPI, auxiliary chart/matrix formulas, no error cells'
 qa['selected_example']=filtered
A.output.write_text(json.dumps(qa,ensure_ascii=False,indent=2)+'\n')
print(json.dumps(qa,ensure_ascii=False,indent=2))
