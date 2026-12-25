# Réimport Excel -> Supabase : portefeuilles, historique_mensuel, ventes_produit_mensuel, stock grille
import openpyxl, json, re, collections, calendar, sys, warnings
warnings.filterwarnings('ignore')
U='/root/.claude/uploads/8ed6de50-c651-57b9-9f80-c6d7d41fbd2a/'
DIST=U+sys.argv[2]
SUIVI=[(U+'b07763a6-Davidson_Suivi_clientele.xlsx','Davidson'),(U+'833363bf-Macken_Suivi_clientele_.xlsx','Mackenson')]
ASOF=sys.argv[1]
M={'Over40':'over40','Motex-T New':'motext','over 2T':'over2t','Motext Sep':'motext','ATFSUPERS':'atf','Rallye 4T OCT':'rallye4t','Motext Oct':'motext','Motex-T 2':'motext','Rallye 4T':'rallye4t','DOT-3':'dot3','2T':'over2t','Motex-T':'motext','4t':'rallye4t','castrol ':'castrol','American':'american40','10w 30':'havoline10w30','Mobile':'mobil','Ursa 1/4':'ursaqt','Ursa  1/4 new':'ursaqt','Motex':'motext','URSA 40 OCT':'ursahd40','URSA':'ursahd40','Multi':'multi40','HAVOLINE40 new':'havoline40','HAVOLINE40':'havoline40','URSA 15w 40':'ursa15w40',
   'Castrol Novembre':'castrol','Multi Novembre':'multi40','Rallye Decembre':'rallye4t'}
PTS={'rallye4t':2,'ursaqt':2,'multi40':1.5,'motext':0.5,'castrol':2.5,'mobil':2.5,'ursa15w40':2.5,'over2t':2,'ursahd40':3,'over40':3,'american40':3,'havoline40':3,'havoline10w30':0,'atf':0,'dot3':0}
CAT={k:('R' if k in('rallye4t','ursaqt','multi40','motext') else 'M' if k in('castrol','mobil','ursa15w40','over2t') else 'L') for k in PTS}
# Grille du 22 décembre 2026 (Direction), appliquée à partir de décembre 2026
PTS22={**PTS,'castrol':2,'ursa15w40':2,'ursahd40':2}
CAT22={**CAT,'ursahd40':'M'}
G22='2026-12'
VENDORS=['Davidson','Mackenson','Gesmane','Point Vente']
def norm(s):
  s=str(s).lower().strip(); s=re.sub(r'auto[\s\-]*pa?r?a?t?s|autoparts|auto-pats|auto pats','',s); return re.sub(r'[^a-z0-9]','',s)
def pretty(s): s=re.sub(r'\s+',' ',str(s).strip()); return s[:1].upper()+s[1:]
def num(x):
  try: return float(x)
  except: return None
def numc(x):
  f=num(x) or 0; return int(f) if f==int(f) else f
wb=openpyxl.load_workbook(DIST,data_only=True)
rows=[r[1:] for r in wb['Liste Commande'].iter_rows(min_row=4,values_only=True) if r[1]]
unknown=collections.Counter(r[4] for r in rows if r[4] and r[4] not in M); assert not unknown, unknown
badv=collections.Counter(r[2] for r in rows if r[2] not in VENDORS and r[4]); assert not badv, badv
# ---------- portefeuilles ----------
clients={}; sales=[]
for r in rows:
  name,date,vend,art,qty=r[0],r[1],r[2],r[4],r[5]
  if not art or not qty or not date: continue
  k=norm(name)
  c=clients.setdefault(k,{'id':'c_'+k,'name':pretty(name),'phone':'','zone':'','cnt':collections.Counter(),'note':''})
  c['cnt'][vend]+=1
  sales.append({'cid':c['id'],'vend':vend,'date':date.strftime('%Y-%m-%d'),'pid':M[art],'qty':qty,'price':r[16] or 0,'pay':'cash' if r[7]=='Cash' else 'credit','paid':r[11]=='Payé'})
for f,v in SUIVI:
  ws=openpyxl.load_workbook(f,data_only=True)['Liste Prospect']
  for r in ws.iter_rows(min_row=3,values_only=True):
    if not r[1]: continue
    k=norm(r[1]); match=[ck for ck in clients if ck==k or (len(k)>=4 and (ck.startswith(k) or k.startswith(ck)))]
    tel=r[2]; tel=str(int(tel)) if isinstance(tel,float) else (str(tel).replace(' ','') if tel else '')
    c=clients[match[0]] if match else clients.setdefault(k,{'id':'c_'+k,'name':pretty(r[1]),'phone':'','zone':'','cnt':collections.Counter(),'note':''})
    c['cnt'][v]+=0.5 if c['cnt'] else 1
    c['phone']=c['phone'] or tel; c['zone']=c['zone'] or (str(r[4]).strip() if r[4] else ''); c['note']=(str(r[6]).strip() if r[6] else '')
withsale={s['cid'] for s in sales}
orders=collections.OrderedDict()
for s in sales:
  o=orders.setdefault((s['cid'],s['vend'],s['date'],s['pay']),{'cid':s['cid'],'vend':s['vend'],'date':s['date'],'pay':s['pay'],'lines':[],'paid':False})
  o['lines'].append([s['pid'],numc(s['qty']),numc(s['price'])])
  if s['paid']: o['paid']=True
  elif s['pay']=='credit': o['paid']=False
pf={}
for v in VENDORS:
  cl=[[c['id'][2:],c['name'],c['phone'],c['zone'],c['note'],0 if c['id'] in withsale else 1] for c in sorted(clients.values(),key=lambda c:c['name'].lower()) if (c['cnt'].most_common(1)[0][0] if c['cnt'] else 'Point Vente')==v]
  od=[[o['cid'][2:],o['date'][2:].replace('-',''),1 if o['pay']=='credit' else 0,1 if (o['pay']=='cash' or o['paid']) else 0,o['lines']] for o in orders.values() if o['vend']==v]
  pf[v]={'c':cl,'o':od}
# ---------- historique mensuel (à partir de juillet 2026) ; caisses = caisses payées ----------
LENTE={k for k,c in CAT.items() if c=='L'}
H=collections.defaultdict(lambda:collections.defaultdict(float)); CL=collections.defaultdict(lambda:{'L':set(),'A':set()}); VP=collections.defaultdict(float)
for r in rows:
  if not r[4] or not r[5] or not r[1]: continue
  pid=M[r[4]];q=float(r[5]);d=r[1];ym=d.strftime('%Y-%m')
  VP[(ym,pid)]+=q
  pa,pv=num(r[15]),num(r[16])
  if pa is None or pv is None or ym<'2026-07': continue
  a=H[(ym,r[2])];paid=r[7]=='Cash' or r[11]=='Payé';m=q*(pv-pa)
  pts_=PTS22 if ym>=G22 else PTS;cat_=CAT22 if ym>=G22 else CAT
  a['pts']+=q*pts_[pid];a['vente']+=q*pv;a['marge']+=m
  if pid!='motext':a['hm']+=m
  if paid:
    a['cases']+=q;a['c'+cat_[pid]]+=q;a['pv']+=q*pts_[pid];a['mv']+=m;a['paid_amt']+=q*pv;CL[(ym,r[2])]['A'].add(norm(r[0]))
    if d.day>calendar.monthrange(d.year,d.month)[1]-5:a['last5']+=q*pts_[pid]
    if cat_[pid]=='L':a['cashL']+=q*pa;CL[(ym,r[2])]['L'].add(norm(r[0]))
  else: a['np']+=q*pv
cur=ASOF[:7]
hist=[]
for (ym,v),a in sorted(H.items()):
  hist.append(dict(ym=ym,vendor=v,caisses_rapides=a['cR'],caisses_moyennes=a['cM'],caisses_lentes=a['cL'],caisses=a['cases'],points=a['pts'],ventes=round(a['vente']),marge=round(a['marge']),
    marge_hors_motex=round(a['hm']),non_paye=round(a['np']),source='Liste Commande (Excel)',points_valides=a['pv'],marge_validee=round(a['mv']),cash_lentes=round(a['cashL']),
    clients_lentes=len(CL[(ym,v)]['L']),pct_fin_mois=(round(a['last5']/a['pv']*100,1) if a['pv'] else 0) if ym<cur else None,clients_actifs=len(CL[(ym,v)]['A']),pct_paye=round(a['paid_amt']/a['vente']*100,1) if a['vente'] else 0))
vp=[dict(ym=ym,produit=p,caisses=q) for (ym,p),q in sorted(VP.items()) if ym>='2026-07']
# ---------- stock (feuille Stock, colonne Restant) + dernier prix d'achat par produit ----------
ST=collections.defaultdict(float); PA={}; unk=set()
for r in wb['Stock'].iter_rows(min_row=3,values_only=True):
  if not r[2]: continue
  if r[2] not in M: unk.add(r[2]); continue
  if r[6] is not None: ST[M[r[2]]]+=float(r[6])
  if num(r[9]): PA[M[r[2]]]=num(r[9])
stock={k:max(0,v) for k,v in ST.items()}; neg={k:v for k,v in ST.items() if v<0}
json.dump({'pf':pf,'hist':hist,'vp':vp,'stock':stock,'neg':neg,'pa':PA},open('import.json','w'),ensure_ascii=False)
print('stock sheet unknown',unk)
print('clients',{v:len(pf[v]['c']) for v in pf},'orders',{v:len(pf[v]['o']) for v in pf})
print('stock',stock,'neg',neg)
for h in hist:
  if h['ym']>='2026-09' and h['vendor']=='Davidson' or h['ym']>='2026-11': print(h['ym'],h['vendor'],h['caisses'],h['points'],h['points_valides'],h['caisses_lentes'],h['marge_validee'],h['non_paye'],h['pct_paye'])
