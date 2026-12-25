"""Build the reproducible, synthetic Excel public-service monitoring case."""
from pathlib import Path
import csv,json,random,statistics,math
import xlsxwriter

OUT=Path(__file__).resolve().parent
SEED=25122026
PROVINCES=['Kinshasa','Kongo Central','Kwilu','Haut-Katanga','Nord-Kivu','Sankuru']
SECTORS=['Éducation','Santé','Eau','Voirie']
QUARTERS=['T1','T2','T3','T4']
PARAM={
 'Éducation':(1200,28,'séances-élèves'),
 'Santé':(2200,18,'consultations'),
 'Eau':(180,210,'raccordements'),
 'Voirie':(500,45,'mètres de voie')
}
HEADER=['programme_id','province','secteur','trimestre','budget_usd','depenses_usd','cible_physique','realise_physique','sites_cibles','sites_servis','unite_physique']
def generate():
 rng=random.Random(SEED);rows=[]
 province_mult=[1.18,1.04,.87,1.12,.90,.77]
 delivery_base=[1.01,.96,.90,.97,.85,.80]
 for pi,prov in enumerate(PROVINCES):
  for si,sec in enumerate(SECTORS):
   base,cost,unit=PARAM[sec]
   for qi,q in enumerate(QUARTERS):
    target=round(base*province_mult[pi]*(.85+qi*.07)*rng.uniform(.87,1.15))
    budget=round(target*cost*rng.uniform(.94,1.08)/100)*100
    fin=rng.uniform(.82,1.13)+(.02 if qi==3 else -.018)
    expense=round(budget*fin)
    achieved=round(target*(delivery_base[pi]+rng.uniform(-.16,.16)+.025*qi-.025*(si==3)))
    sites=rng.randint(8,18)+pi
    served=min(sites,max(0,round(sites*rng.uniform(.70,1.03)*(0.97 if pi in (4,5) else 1.02))))
    rows.append(dict(zip(HEADER,[f'P{pi+1:02}-{si+1:02}-{qi+1:02}',prov,sec,q,budget,expense,target,achieved,sites,served,unit])))
 return rows

def metrics(rows,prov=None,sec=None,q=None):
 sub=[r for r in rows if (prov is None or r['province']==prov) and (sec is None or r['secteur']==sec) and (q is None or r['trimestre']==q)]
 n=len(sub)
 b=sum(r['budget_usd'] for r in sub);d=sum(r['depenses_usd'] for r in sub)
 pct=statistics.mean(r['realise_physique']/r['cible_physique'] for r in sub) if n else None
 cs=sum(r['sites_cibles'] for r in sub);ss=sum(r['sites_servis'] for r in sub)
 target=sum(r['cible_physique'] for r in sub) if sec else None
 actual=sum(r['realise_physique'] for r in sub) if sec else None
 return {'observations':n,'budget_usd':b,'depenses_usd':d,'ecart_usd':d-b,
         'execution_financiere':d/b if b else None,'realisation_physique_moyenne':pct,
         'objectif_atteint_part':sum(r['realise_physique']>=r['cible_physique'] for r in sub)/n if n else None,
         'sites_cibles_trimestres':cs,'sites_servis_trimestres':ss,'couverture_sites':ss/cs if cs else None,
         'ecart_financier_physique_pp':100*(d/b-pct) if b and pct is not None else None,
         'unite_physique':PARAM[sec][2] if sec else None,'cible_physique':target,'realise_physique':actual,
         'cout_par_unite_usd':d/actual if actual else None,'cout_planifie_par_unite_usd':b/target if target else None}
def write_data(rows):
 with (OUT/'donnees_synthetiques.csv').open('w',newline='',encoding='utf-8') as f:
  w=csv.DictWriter(f,fieldnames=HEADER);w.writeheader();w.writerows(rows)
 result={'dataset':'Démonstration synthétique; aucun chiffre institutionnel réel','seed':SEED,'periode':'2026 fictive','grain':'province × secteur × trimestre',
  'global':metrics(rows),'provinces':{p:metrics(rows,prov=p) for p in PROVINCES},
  'secteurs':{s:metrics(rows,sec=s) for s in SECTORS},
  'trimestres':{q:metrics(rows,q=q) for q in QUARTERS},
  'scenario_filtre':{'province':'Kinshasa','secteur':'Santé','trimestre':'T3','resultats':metrics(rows,prov='Kinshasa',sec='Santé',q='T3')}}
 (OUT/'resultats.json').write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n')
 return result

def build_workbook(rows,result):
 path=OUT/'Dashboard-Suivi-Programmes-Publics.xlsx'
 wb=xlsxwriter.Workbook(path)
 wb.set_properties({'title':'Suivi-exécution des programmes publics','author':'Freddy Asiani','company':'Data Analytics Studio','comments':'Données synthétiques. Projet de portfolio en économie appliquée et politiques publiques.'})
 wb.set_calc_mode('auto')
 dash=wb.add_worksheet('Dashboard'); data=wb.add_worksheet('Donnees'); calc=wb.add_worksheet('Calculs'); guide=wb.add_worksheet('Methode')
 # Consistent design
 navy='#132633';night='#0B1822';muted='#526B7A';cyan='#00B9D9';teal='#087E9C';line='#D5E2E8';pale='#EAF5F8';paper='#F4F8FA';white='#FFFFFF';dark='#1B3442';gray='#E2EAEE';amber='#BC660F'
 currency='#,##0" $";-#,##0" $";0" $"'
 percent='0.0%';delta='0.0" pp";-0.0" pp";0.0" pp"';count='#,##0';decimal='0.00" $"'
 def F(**p):
  return wb.add_format({'font_name':'Aptos','font_size':11,'font_color':navy,'valign':'vcenter',**p})
 bg=F(bg_color=paper);head=F(bg_color=night,font_color=white,font_size=25,bold=True)
 kicker=F(bg_color=night,font_color=cyan,bold=True,font_size=10)
 sub=F(bg_color=night,font_color='#B8D0D9',font_size=11)
 descriptor=F(bg_color=paper,font_color=muted,font_size=9)
 filterlabel=F(bg_color=paper,font_color=muted,bold=True,font_size=9)
 selector=F(bg_color=white,border=1,border_color=teal,font_color=navy,bold=True,indent=1)
 cardlabel=F(bg_color=white,font_color=muted,bold=True,font_size=9,top=1,left=1,right=1,border_color=line,indent=1)
 cardnote=F(bg_color=white,font_color=muted,font_size=9,bottom=1,left=1,right=1,border_color=line,indent=1)
 def cardvalue(fmt=None):return F(bg_color=white,font_color=navy,font_size=22,bold=True,num_format=fmt or 'General',left=1,right=1,border_color=line,indent=1)
 title=F(bg_color=paper,bold=True,font_size=15,font_color=navy)
 tableh=F(bg_color=dark,font_color=white,bold=True,font_size=10,align='center')
 tabletxt=F(bg_color=white,bottom=1,border_color=line,indent=1)
 tablepct=F(bg_color=white,bottom=1,border_color=line,num_format=percent,align='center')
 tabledelta=F(bg_color=white,bottom=1,border_color=line,num_format=delta,align='center')
 warn=F(bg_color='#FCE7D4',font_color='#8B3F08',bold=True,num_format=delta,align='center')
 foot=F(bg_color=night,font_color='#B4CCD7',font_size=10)
 basefmt=F(num_format='0'); amt=F(num_format=currency);pctfmt=F(num_format=percent)
 small=F(font_color=muted,font_size=10,text_wrap=True)
 calcnum=F(num_format='0.0000')
 # Worksheet shape
 for sh in [dash,data,calc,guide]:
  sh.hide_gridlines(2)
 dash.set_tab_color(cyan);data.set_tab_color(teal);calc.set_tab_color('#98B6C4');guide.set_tab_color('#98B6C4')
 dash.set_zoom(85);dash.set_column('A:A',2.5);dash.set_column('B:Q',9.0);dash.set_column('R:R',2.5)
 for r in range(46):
  dash.set_row(r,19)
  for c in range(18):dash.write_blank(r,c,None,bg)
 dash.set_row(1,22);dash.set_row(2,36);dash.set_row(3,24)
 dash.merge_range('B2:Q2','DATA ANALYTICS STUDIO   /   EXCEL   /   CAS DÉMONSTRATIF 02',kicker)
 dash.merge_range('B3:Q3','Exécution & résultats des programmes publics',head)
 dash.merge_range('B4:Q4','Suivi-évaluation | Synthèse fictive 2026 | Analyse descriptive, non causale',sub)
 # Filters
 dash.merge_range('B5:E5','PROVINCE',filterlabel);dash.merge_range('H5:K5','SECTEUR',filterlabel);dash.merge_range('N5:Q5','PÉRIODE',filterlabel)
 dash.merge_range('B6:E6','Toutes',selector);dash.merge_range('H6:K6','Tous',selector);dash.merge_range('N6:Q6','Tous',selector)
 for cell,vals in [('B6',['Toutes']+PROVINCES),('H6',['Tous']+SECTORS),('N6',['Tous']+QUARTERS)]:
  dash.data_validation(cell,{'validate':'list','source':vals,'input_title':'Filtrer le tableau','input_message':'Choisissez une valeur dans la liste.','error_type':'stop','error_title':'Choix invalide','error_message':'Sélectionnez une valeur de la liste.'})
 dash.merge_range('B7:Q7','Les cartes répondent aux trois filtres. Les comparaisons conservent une dimension de référence (voir titres).',descriptor)
 # Data table
 data.freeze_panes(1,4);data.set_zoom(90)
 data.set_column('A:A',15);data.set_column('B:C',18);data.set_column('D:D',11);data.set_column('E:F',17,amt);data.set_column('G:J',17,basefmt);data.set_column('K:K',19);data.set_column('L:L',17,pctfmt);data.set_column('M:M',16,basefmt);data.set_column('N:N',18,F(num_format=decimal))
 columns=[{'header':x} for x in HEADER]+[{'header':'taux_physique'},{'header':'objectif_atteint'},{'header':'cout_unitaire_usd'}]
 data.add_table(0,0,len(rows),13,{'name':'Programmes','style':'Table Style Medium 2','columns':columns,'data':[[r[x] for x in HEADER]+[None,None,None] for r in rows]})
 for i,r in enumerate(rows,2):
  data.write_formula(i-1,11,f'=IFERROR(H{i}/G{i},0)',pctfmt,r['realise_physique']/r['cible_physique'])
  data.write_formula(i-1,12,f'=--(H{i}>=G{i})',basefmt,int(r['realise_physique']>=r['cible_physique']))
  data.write_formula(i-1,13,f'=IFERROR(F{i}/H{i},0)',F(num_format=decimal),r['depenses_usd']/r['realise_physique'])
 data.conditional_format(1,11,len(rows),11,{'type':'cell','criteria':'<','value':.8,'format':F(bg_color='#FCE7D4',font_color='#8B3F08',num_format=percent)})
 # technical formula helpers; all formulas use same explicit bounded ranges (up to 1000 records).
 def rng(col):return f"Donnees!${col}$2:${col}$1001"
 def criteria(prov='Dashboard!$B$6',sec='Dashboard!$H$6',quarter='Dashboard!$N$6'):
  return f'{rng("A")},"<>",{rng("B")},IF({prov}="Toutes","*",{prov}),{rng("C")},IF({sec}="Tous","*",{sec}),{rng("D")},IF({quarter}="Tous","*",{quarter})'
 def total(col,crit):return f'SUMIFS({rng(col)},{crit})'
 def avg(col,crit):return f'AVERAGEIFS({rng(col)},{crit})'
 def countf(crit):return 'COUNTIFS('+crit+')'
 def fin(crit):return f'IFERROR({total("F",crit)}/{total("E",crit)},0)'
 def phy(crit):return f'IFERROR({avg("L",crit)},0)'
 def cov(crit):return f'IFERROR({total("J",crit)}/{total("I",crit)},0)'
 crit=criteria();m=result['global']
 calc.set_column('A:A',33);calc.set_column('B:G',22);calc.freeze_panes(1,1)
 calc.write_row('A1',['Indicateur','Valeur','Définition'],tableh)
 drivers=[
 ('Budget programmé',total('E',crit),m['budget_usd'],'Somme USD des lignes filtrées',amt),
 ('Dépenses exécutées',total('F',crit),m['depenses_usd'],'Somme USD des lignes filtrées',amt),
 ('Écart budgétaire',f'{total("F",crit)}-{total("E",crit)}',m['ecart_usd'],'Dépenses moins budget, USD',amt),
 ('Taux financier',fin(crit),m['execution_financiere'],'Somme dépenses / somme budget',pctfmt),
 ('Taux physique moyen',phy(crit),m['realisation_physique_moyenne'],'Moyenne simple des ratios réalisation/cible par ligne',pctfmt),
 ('Objectif atteint',f'IFERROR({total("M",crit)}/{countf(crit)},0)',m['objectif_atteint_part'],'Lignes dont réalisation >= cible / lignes',pctfmt),
 ('Couverture des sites',cov(crit),m['couverture_sites'],'Sites-trimestres desservis / ciblés',pctfmt),
 ('Coût unitaire',f'IF(Dashboard!$H$6="Tous","N/D",IFERROR({total("F",crit)}/{total("H",crit)},"N/D"))','N/D','Disponible uniquement pour un secteur homogène',F(num_format=decimal)),
 ('Nombre de lignes',countf(crit),m['observations'],'Nombre de lignes d’observation',basefmt),
 ('Sites ciblés',total('I',crit),m['sites_cibles_trimestres'],'Sites-trimestres planifiés',basefmt),
 ('Sites servis',total('J',crit),m['sites_servis_trimestres'],'Sites-trimestres couverts',basefmt),
 ('Unité physique',f'IF(Dashboard!$H$6="Tous","Secteur unique requis",IF(Dashboard!$H$6="Éducation","séances-élèves",IF(Dashboard!$H$6="Santé","consultations",IF(Dashboard!$H$6="Eau","raccordements","mètres de voie"))))','Secteur unique requis','Ne pas agréger des unités différentes',small)]
 for j,(label,formula,v,definition,fmt) in enumerate(drivers,1):
  calc.write(j,0,label,tabletxt);calc.write_formula(j,1,'='+formula,fmt,v);calc.write(j,2,definition,small)
 # KPI cards; merged labels/values/notes
 cards=[
 ('B9:E9','B10:E11','B12:E12','BUDGET PROGRAMMÉ','=Calculs!B2',m['budget_usd'],currency,'USD · montant alloué'),
 ('F9:I9','F10:I11','F12:I12','DÉPENSES EXÉCUTÉES','=Calculs!B3',m['depenses_usd'],currency,'USD · montant dépensé'),
 ('J9:M9','J10:M11','J12:M12','EXÉCUTION FINANCIÈRE','=Calculs!B5',m['execution_financiere'],percent,'Dépenses / budget'),
 ('N9:Q9','N10:Q11','N12:Q12','ÉCART BUDGÉTAIRE','=Calculs!B4',m['ecart_usd'],currency,'Positif = dépassement'),
 ('B13:E13','B14:E15','B16:E16','RÉALISATION PHYSIQUE','=Calculs!B6',m['realisation_physique_moyenne'],percent,'Moyenne simple des lignes'),
 ('F13:I13','F14:I15','F16:I16','OBJECTIFS ATTEINTS','=Calculs!B7',m['objectif_atteint_part'],percent,'Part des lignes ≥ 100 %'),
 ('J13:M13','J14:M15','J16:M16','COUVERTURE DES SITES','=Calculs!B8',m['couverture_sites'],percent,'Sites-trimestres servis / ciblés'),
 ('N13:Q13','N14:Q15','N16:Q16','COÛT PAR UNITÉ','=Calculs!B9','N/D',decimal,'=Calculs!B13')
 ]
 for lab,val,note,name,formula,cache,nfmt,caption in cards:
  dash.merge_range(lab,name,cardlabel)
  dash.merge_range(val,'',cardvalue(nfmt))
  dash.write_formula(val.split(':')[0],formula,cardvalue(nfmt),cache)
  dash.merge_range(note,'',cardnote)
  if caption.startswith('='):dash.write_formula(note.split(':')[0],caption,cardnote,'Secteur unique requis')
  else:dash.write(note.split(':')[0],caption,cardnote)
 # quarter & sector blocks in calc, filters as documented.
 calc.write_row('A17',['Trimestre','Financier','Physique','Couverture'],tableh)
 for i,q in enumerate(QUARTERS,17):
  calc.write(i,0,q); cr=criteria(quarter=f'$A{i+1}'); mx=result['trimestres'][q]
  for c,f,k in [(1,fin(cr),'execution_financiere'),(2,phy(cr),'realisation_physique_moyenne'),(3,cov(cr),'couverture_sites')]:
   calc.write_formula(i,c,'='+f,pctfmt,mx[k])
 calc.write_row('A24',['Secteur','Financier','Physique','Couverture'],tableh)
 for i,sec in enumerate(SECTORS,24):
  calc.write(i,0,sec);cr=criteria(sec=f'$A{i+1}');mx=result['secteurs'][sec]
  for c,f,k in [(1,fin(cr),'execution_financiere'),(2,phy(cr),'realisation_physique_moyenne'),(3,cov(cr),'couverture_sites')]:
   calc.write_formula(i,c,'='+f,pctfmt,mx[k])
 calc.write_row('A31',['Province','Financier','Physique','Couverture','Écart (pp)'],tableh)
 for i,prov in enumerate(PROVINCES,31):
  calc.write(i,0,prov);cr=criteria(prov=f'$A{i+1}');mx=result['provinces'][prov]
  for c,f,k in [(1,fin(cr),'execution_financiere'),(2,phy(cr),'realisation_physique_moyenne'),(3,cov(cr),'couverture_sites'),(4,f'100*({fin(cr)}-{phy(cr)})','ecart_financier_physique_pp')]:
   calc.write_formula(i,c,'='+f,pctfmt if c<4 else F(num_format=delta),mx[k])
 # chart style (cached chart values use verified aggregates; formula references update upon editing)
 dash.merge_range('B18:I18','01 / Évolution trimestrielle',title);dash.merge_range('J18:Q18','02 / Comparatif des secteurs',title)
 dash.merge_range('B19:I19','Province + secteur · tous les trimestres',descriptor);dash.merge_range('J19:Q19','Province + période · tous les secteurs',descriptor)
 def chart(start,labels,objects,mode):
  ch=wb.add_chart({'type':'column'})
  for c,key,label,color in [(1,'execution_financiere','Financier',navy),(2,'realisation_physique_moyenne','Physique',cyan)]:
   ch.add_series({'name':label,'categories':['Calculs',start,0,start+len(labels)-1,0],
    'values':['Calculs',start,c,start+len(labels)-1,c],
    'categories_data':labels,'values_data':[objects[x][key] for x in labels],
    'fill':{'color':color},'border':{'none':True},'gap':65,'overlap':0})
  ch.set_chartarea({'fill':{'color':white},'border':{'color':line}})
  ch.set_plotarea({'fill':{'color':white},'border':{'none':True}})
  ch.set_legend({'position':'bottom','font':{'name':'Aptos','size':10,'color':muted}})
  ch.set_y_axis({'min':0,'major_unit':.2,'num_format':'0%','num_font':{'name':'Aptos','size':9,'color':muted},'major_gridlines':{'visible':True,'line':{'color':'#DDE9EF'}},'line':{'none':True}})
  ch.set_x_axis({'num_font':{'name':'Aptos','size':10,'color':navy},'line':{'color':line},'major_tick_mark':'none'})
  ch.set_size({'width':515,'height':265})
  return ch
 dash.insert_chart('B20',chart(17,QUARTERS,result['trimestres'],'quarter'),{'x_offset':1,'y_offset':2,'x_scale':1.055,'y_scale':1.08})
 dash.insert_chart('J20',chart(24,SECTORS,result['secteurs'],'sector'),{'x_offset':1,'y_offset':2,'x_scale':1.055,'y_scale':1.08})
 # territory table
 dash.merge_range('B33:Q33','03 / Matrice territoriale — priorités de revue',title)
 dash.merge_range('B34:Q34','Secteur + période · toutes les provinces | Écart = exécution financière moins réalisation physique (points).',descriptor)
 for range_,label in [('B35:E35','Province'),('F35:H35','Exécution financière'),('I35:K35','Réalisation physique'),('L35:N35','Couverture sites'),('O35:Q35','Écart (points)')]:
  dash.merge_range(range_,label,tableh)
 for i,prov in enumerate(PROVINCES,36):
  idx=i-36; cr=32+idx;mx=result['provinces'][prov]
  dash.merge_range(f'B{i}:E{i}',prov,tabletxt)
  for span,formula,cache,fmt in [(f'F{i}:H{i}',f'=Calculs!B{cr}',mx['execution_financiere'],tablepct),(f'I{i}:K{i}',f'=Calculs!C{cr}',mx['realisation_physique_moyenne'],tablepct),(f'L{i}:N{i}',f'=Calculs!D{cr}',mx['couverture_sites'],tablepct),(f'O{i}:Q{i}',f'=Calculs!E{cr}',mx['ecart_financier_physique_pp'],tabledelta)]:
   dash.merge_range(span,'',fmt);dash.write_formula(span.split(':')[0],formula,fmt,cache)
  dash.conditional_format(f'O{i}:Q{i}',{'type':'formula','criteria':f'=$O{i}>10','format':warn})
 dash.merge_range('B42:Q42','Écart > 10 points : signal pédagogique de revue, pas preuve de gaspillage ni conclusion de performance individuelle.',descriptor)
 dash.merge_range('B43:Q43','Financement : agrégation USD. Physique : moyenne des ratios, sans mélanger les unités. Couverture : sites-trimestres, non uniques.',descriptor)
 dash.merge_range('B45:Q45','FREDDY ASIANI   |   POLITIQUES PUBLIQUES & DATA ANALYTICS   |   DONNÉES EXCLUSIVEMENT SYNTHÉTIQUES',foot)
 dash.set_landscape();dash.set_paper(8);dash.fit_to_pages(1,1);dash.set_margins(0.22,0.22,0.25,0.25);dash.center_horizontally();dash.print_area('A1:R45')
 # Method sheet
 guide.set_column('A:A',3);guide.set_column('B:B',25);guide.set_column('C:H',15)
 guide.set_row(1,30);guide.merge_range('B2:H2','MÉTHODOLOGIE | Lire sans surinterpréter',head)
 guide.merge_range('B3:H3','Cas démonstratif entièrement fictif. Aucun chiffre d’une institution réelle.',sub)
 methodology=[
 ('Grain','Une ligne = 1 province × 1 secteur × 1 trimestre. Six provinces, quatre secteurs, quatre trimestres fictifs = 96 lignes.'),
 ('Exécution financière','Somme des dépenses USD / somme des budgets USD = taux pondéré par budget. Écart USD = dépenses − budget. Ne renseigne ni la légalité ni la qualité de la dépense.'),
 ('Réalisation physique','Moyenne arithmétique non pondérée des ratios réalisation/cible par ligne. Les unités diffèrent entre secteurs : ne pas additionner séances-élèves, consultations, raccordements et mètres.'),
 ('Objectifs atteints','Nombre de lignes dont réalisation ≥ cible / nombre de lignes filtrées. Les taux supérieurs à 100 % restent visibles ; ni performance individuelle ni causalité ne sont établies.'),
 ('Couverture','Nombre de sites-trimestres desservis / nombre de sites-trimestres ciblés. Les sites peuvent être répétés entre périodes ou secteurs ; ce n’est donc ni un nombre de sites uniques ni un taux de couverture de la population.'),
 ('Coût par unité','Somme des dépenses / somme des réalisations, uniquement quand un secteur unique est sélectionné. C’est un ratio descriptif; il ne mesure pas l’effet causal d’un financement. Les unités ne sont pas comparables entre secteurs.'),
 ('Écart financier-physique','Différence (en points de pourcentage) entre taux financier pondéré et taux physique moyen non pondéré. Un écart > 10 points suggère une revue; seuil illustratif et non norme.'),
 ('Filtres','Cellules B6 (province), H6 (secteur), N6 (trimestre). Les cartes répondent aux trois; le graphique trimestre ignore trimestre, le graphique secteur ignore secteur et la matrice territoriale ignore province, pour garder des comparaisons lisibles.'),
 ('Données','Les données et formules sont modifiables et recalculables. La table contient 96 lignes. Les formules couvrent jusqu’à la ligne 1001; si vous ajoutez des lignes, étendre aussi les formules L–N.'),
 ('Reproductibilité','Script build_dashboard.py, CSV et resultats.json inclus. Le script génère les données par graine fixe et pré-calcule les résultats des formules et des graphiques. Les calculs indépendants sont vérifiés via verify_dashboard.py.'),
 ('Limites','Pas de données administratives réelles, pas de comparaison des provinces réelles, pas de renseignement personnel, pas d’analyse causale ni de recommandation budgétaire opérationnelle.'),
 ('English summary','Illustrative Excel dashboard for service-delivery monitoring. Financial execution is weighted by budget; physical achievement is the unweighted mean of row-level ratios. Coverage counts serviced site-quarters, not unique locations. Cost per unit is shown for one sector only. Synthetic data.')
 ]
 wrap=F(bg_color=white,bottom=1,border_color=line,text_wrap=True);left=F(bg_color=pale,bold=True,bottom=1,border_color=line,text_wrap=True)
 for idx,(a,b) in enumerate(methodology,4):
  guide.set_row(idx,47);guide.write(idx,1,a,left);guide.merge_range(idx,2,idx,7,b,wrap)
 guide.freeze_panes(4,2);guide.set_landscape();guide.fit_to_pages(1,1);guide.print_area('B2:H16');guide.set_paper(9)
 data.set_landscape();data.fit_to_pages(1,0)
 calc.set_landscape();calc.fit_to_pages(1,0)
 dash.activate();dash.freeze_panes(7,0)
 wb.close()
 return path

def main():
 rows=generate();results=write_data(rows);path=build_workbook(rows,results)
 print(path.name)
 print(json.dumps(results['global'],ensure_ascii=False,indent=2))
if __name__=='__main__':main()
