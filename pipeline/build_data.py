import pandas as pd, json, openpyxl, datetime, collections
import os
D=os.environ.get('RASHAWL_DATA','data/')
out={}
# ---------------- SALES ----------------
SRC=[('sales2025.xlsx','Detail Item 2025'),('sales2026.xlsx','Detail Item 2026')]
hs=[];its=[]
for f,itsheet in SRC:
    x=pd.read_excel(D+f,'Harian Semua Channel',header=3); hs.append(x[x['Tahun']!='TOTAL'].copy())
    its.append(pd.read_excel(D+f,itsheet,header=3))
h=pd.concat(hs,ignore_index=True)
h['date']=pd.to_datetime(h['Tanggal']).dt.strftime('%Y-%m-%d')
num=['Jumlah Transaksi','Qty Terjual (pcs)','Cash','Debet BCA','QRIS','Debet Mandiri','Transfer','Kredit','Voucher / Diskon','Netto (Rp)','Bruto (Rp)','Ongkir Ditagihkan (Rp)']
h[num]=h[num].fillna(0).astype(float)
R_QRIS,R_DEB,R_KR=0.007,0.0015,0.02
h['mdr_qris']=h['QRIS']*R_QRIS; h['mdr_deb']=(h['Debet BCA']+h['Debet Mandiri'])*R_DEB; h['mdr_kr']=h['Kredit']*R_KR
h['mdr']=h.mdr_qris+h.mdr_deb+h.mdr_kr
g=h.groupby(['date','Channel'],as_index=False)[num+['mdr_qris','mdr_deb','mdr_kr','mdr']].sum()
CH=['Store Mangga','Store Rancakendal','Store PVJ','Online PVJ','Online WhatsApp']
NOITEM='(Rincian item tidak tersedia)'
it=pd.concat(its,ignore_index=True)
it=it[it['Status']=='COMPLETED'].copy()
it['date']=pd.to_datetime(it['Tanggal']).dt.strftime('%Y-%m-%d')
it['Qty']=it['Qty'].astype(float); it['Amount (Rp)']=it['Amount (Rp)'].astype(float)
cat=it.groupby('Nama Barang')['Kategori'].agg(lambda s: s.dropna().mode().iloc[0] if s.dropna().size else '-').to_dict()
ii=it.groupby(['date','Channel','Nama Barang'],as_index=False)[['Qty','Amount (Rp)']].sum()
pd_rows=[]; dropped_days=0
for _,r in g.iterrows():
    sub=ii[(ii.date==r.date)&(ii.Channel==r.Channel)]
    iq,ia=sub.Qty.sum(),sub['Amount (Rp)'].sum()
    lines=[]
    if len(sub) and iq<=r['Qty Terjual (pcs)']+1e-9 and ia<=r['Bruto (Rp)']+1 and ia>0:
        sc=min(1.0, r['Netto (Rp)']/ia)   # item amount bisa sebelum voucher: skala ke netto
        for _,s_ in sub.iterrows(): lines.append([s_['Nama Barang'],s_.Qty,s_['Amount (Rp)']*sc])
        rq,ra=r['Qty Terjual (pcs)']-iq, r['Netto (Rp)']-ia*sc
        if abs(rq)>1e-9 or abs(ra)>1: lines.append([NOITEM,rq,ra])
    else:
        if len(sub): dropped_days+=1
        lines.append([NOITEM,r['Qty Terjual (pcs)'],r['Netto (Rp)']])
    N=r['Netto (Rp)'] or 0
    if lines:
        rs=[round(l[2]) for l in lines]; rs[-1]+=round(N)-sum(rs)
        for l,v in zip(lines,rs): l[2]=v
    shs=[((l[2]/N) if N else (1.0 if l[0]==NOITEM else 0)) for l in lines]
    vs=[round(r['Voucher / Diskon']*x) for x in shs]; 
    if vs: vs[-1]+=round(r['Voucher / Diskon'])-sum(vs)
    for (p,q,a),sh,v in zip(lines,shs,vs):
        fee=-r.mdr*sh
        pd_rows.append([r.date,p,r.Channel,round(q,4),round(a+v),round(a),0,0,round(fee),0,round(q,4),round(a+v),0,0,0])
# cols: date product channel qty bruto netto gp cm fee cogs qty_gross bruto_gross retur_qty retur_nominal retur_bruto  (gp/cm/cogs computed in browser)
cols=["date","product","channel","qty","bruto","netto","gp","cm","fee","cogs","qty_gross","bruto_gross","retur_qty","retur_nominal","retur_bruto"]
# fix rounding residual so per day-channel netto equals harian exactly
dfp=pd.DataFrame(pd_rows,columns=cols)
chk=dfp.groupby(['date','channel']).netto.sum().reset_index().merge(g[['date','Channel','Netto (Rp)']].rename(columns={'Channel':'channel'}))
assert (chk.netto-chk['Netto (Rp)']).abs().max()<1.01, (chk.netto-chk['Netto (Rp)']).abs().max()
prods=sorted(dfp['product'].unique())
out['product']={"cols":["product","channel","bundle_size","kategori"],"rows":[[p,'',1,cat.get(p,'-')] for p in prods]}
out['product_daily']={"cols":cols,"rows":dfp.values.tolist()}
pay=g[['date','Channel','Jumlah Transaksi','Cash','Debet BCA','QRIS','Debet Mandiri','Transfer','Kredit','Ongkir Ditagihkan (Rp)']]
out['pay_daily']={"cols":["date","channel","n_trx","cash","debet_bca","qris","debet_mandiri","transfer","kredit","ongkir"],"rows":[[a,b,int(c)]+[round(x) for x in rest] for a,b,c,*rest in pay.values.tolist()]}
inc=g[['date','Channel','Netto (Rp)','mdr','mdr_qris','mdr_deb','mdr_kr','Ongkir Ditagihkan (Rp)','Jumlah Transaksi']]
out['income_daily']={"cols":["date","channel","total_pendapatan","total_biaya","settlement","mdr_qris","mdr_debet","mdr_kredit","ongkir","n_orders"],
  "rows":[[a,b,round(n),-round(m),round(n)-round(m),-round(q),-round(d),-round(k),round(o),int(t)] for a,b,n,m,q,d,k,o,t in inc.values.tolist()]}
out['meta']={"date_min":g.date.min(),"date_max":g.date.max(),"n_orders":int(g['Jumlah Transaksi'].sum()),"n_products":len([p for p in prods if p!=NOITEM]),
  "channels":[c for c in CH if c in set(g.Channel)],"mdr_rates":{"qris":R_QRIS,"debet":R_DEB,"kredit":R_KR},"dropped_item_days":dropped_days,
  "totals":{c:{"netto":float(g[g.Channel==c]['Netto (Rp)'].sum()),"bruto":float(g[g.Channel==c]['Bruto (Rp)'].sum()),"qty":float(g[g.Channel==c]['Qty Terjual (pcs)'].sum())} for c in CH}}
json.dump(out,open('pipeline/sales.json','w'),ensure_ascii=False,separators=(',',':'))
print(out['meta']); print('rows',len(pd_rows),'products',len(prods))
print(g.groupby('Channel')[['Netto (Rp)','Bruto (Rp)','Qty Terjual (pcs)','mdr']].sum())

# ---------------- KAS & BANK ----------------
wb=openpyxl.load_workbook(D+'cashbank.xlsx',read_only=True,data_only=True)
SHEETS=[('Petty Cash','1.1-2-1 | BCA Petty Cash (Rek 0860296152)'),('Rek CV','1.1-2-2 | BCA Rek CV 777-4160001'),('Rek Online','1.1-2-3 | BCA Rek Online'),('Renni','1.1-2-4 | Rek Renni Andriani'),('Kas Besar','1.1-1-2 | Kas Besar')]
tx=collections.defaultdict(lambda: collections.defaultdict(lambda:[0.0,0.0]))
txrows=[]
lastsaldo={}
for sh,acc in SHEETS:
    rows=list(wb[sh].iter_rows(values_only=True))[2:]
    for r in rows:
        if not isinstance(r[0],datetime.datetime): continue
        d=r[0].strftime('%Y-%m-%d'); dv=r[4] if isinstance(r[4],(int,float)) else 0; kv=r[5] if isinstance(r[5],(int,float)) else 0
        tx[acc][d][0]+=dv; tx[acc][d][1]+=kv
        if (r[7] or '')!='Saldo Awal' and (dv or kv):
            txrows.append([d,acc,str(r[1] or '').strip(),str(r[2] or '').strip(),str(r[8] or '').strip(),str(r[7] or '').strip(),round(dv,2),round(kv,2)])
        if isinstance(r[6],(int,float)): lastsaldo[acc]=r[6]
accs=[a for _,a in SHEETS]; accs=sorted(accs)
alld=[d for a in accs for d in tx[a]]
dmin,dmax=min(alld),max(alld)
days=pd.date_range(dmin,dmax).strftime('%Y-%m-%d')
kr=[]
for a in accs:
    s=0
    for d in days:
        dv,kv=tx[a].get(d,[0,0]); s+=dv-kv
        kr.append([d,a,round(dv,2),round(kv,2),round(s,2)])
    print(a,'calc',round(s,2),'sheet',lastsaldo.get(a))
json.dump({"meta":{"date_min":dmin,"date_max":dmax,"accounts":accs},"account_daily":{"cols":["date","account","debit","kredit","saldo_eod"],"rows":kr},"tx":{"cols":["date","account","ref","ket","akun","catatan","debit","kredit"],"rows":txrows}},open('pipeline/kas.json','w'),separators=(',',':'))

# ---------------- LABA RUGI ----------------
ws=openpyxl.load_workbook(D+'fin.xlsx',read_only=True,data_only=True)['Laba Rugi']
L=[list(r) for r in ws.iter_rows(values_only=True)]
MKT={'6-6000','6-6033','6-6052','6-6598'}
OPS={'6-6031','6-6032','6-6040','6-6041','6-6042','6-6045','6-6019','6-6009','6-6015','6-6035','6-6050','6-6051','6-6022'}
groups={k:{"title":t,"rows":[]} for k,t in [('pendapatan_usaha','Pendapatan Usaha'),('diskon_retur','Diskon & Retur'),('hpp','Harga Pokok Penjualan (HPP)'),('marketing','Biaya Marketing / Penjualan'),('operasional','Biaya Operasional'),('adum','Biaya Administrasi & Umum'),('pendapatan_lain','Pendapatan Lain'),('biaya_lain','Biaya Lain')]}
sec=None; NM=9
for r in L:
    if r[0] in ('PENDAPATAN','HARGA POKOK PENJUALAN','BEBAN OPERASIONAL','PENDAPATAN LAINNYA','BIAYA LAINNYA'): sec=r[0]; continue
    code=r[0]
    if not code or not isinstance(code,str) or '-' not in code: continue
    vals=[float(x or 0) for x in r[2:2+NM]]+[0.0]*(12-NM)
    if sec=='PENDAPATAN': key='pendapatan_usaha' if code=='4-4000' else 'diskon_retur'
    elif sec=='HARGA POKOK PENJUALAN': key='hpp'; vals=[-v for v in vals]
    elif sec=='BEBAN OPERASIONAL': key='marketing' if code in MKT else ('operasional' if code in OPS else 'adum'); vals=[-v for v in vals]
    elif sec=='PENDAPATAN LAINNYA': key='pendapatan_lain'
    elif sec=='BIAYA LAINNYA': key='biaya_lain'; vals=[-v for v in vals]
    else: continue
    groups[key]['rows'].append({"code":code,"label":r[1],"values":[round(v,2) for v in vals]})
S=lambda k:[sum(x['values'][i] for x in groups[k]['rows']) for i in range(12)]
sm={}
sm['pendapatan']=[a+b for a,b in zip(S('pendapatan_usaha'),S('diskon_retur'))]
for k in ['hpp','marketing','operasional','adum','pendapatan_lain','biaya_lain']: sm[k]=S(k)
sm['laba_kotor']=[a+b for a,b in zip(sm['pendapatan'],sm['hpp'])]
sm['laba_operasi']=[a+b+c+d for a,b,c,d in zip(sm['laba_kotor'],sm['marketing'],sm['operasional'],sm['adum'])]
sm['laba_bersih']=[a+b+c for a,b,c in zip(sm['laba_operasi'],sm['pendapatan_lain'],sm['biaya_lain'])]
src_lb=[r for r in L if r[1]=='LABA (RUGI) BERSIH'][0][2:2+NM]
print('LB diff',max(abs(a-b) for a,b in zip(sm['laba_bersih'],src_lb)))
src_lk=[r for r in L if r[1]=='LABA KOTOR'][0][2:2+NM]; print('LK diff',max(abs(a-b) for a,b in zip(sm['laba_kotor'],src_lk)))
prive=[x for x in groups['adum']['rows'] if x['code']=='6-6046'][0]['values']
json.dump({"groups":groups,"summary":sm,"months_with_data":list(range(1,NM+1)),"prive":prive},open('pipeline/lr.json','w'),separators=(',',':'))
for k,v in groups.items(): print(k,len(v['rows']))
