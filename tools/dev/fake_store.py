"""Synthetic test store for the dashboard (fake data only, safe for the public repo).

  python3 tools/dev/fake_store.py <dir>      -> <dir>/data/rilis.csv.gz, so.csv.gz, <dir>/01_TARGET.xlsx
  then: copy the repo to a scratch dir, remove tools/lock.json, write tools/config.json
        {"password": "uji12345", "master_baru": "<dir>"} (scratch copy only, never commit),
        cp tools/master/settings.json <dir>/config/, run python3 tools/build_site_baru.py and serve the copy.
"""
import csv,gzip,random,datetime as dt,sys,openpyxl
random.seed(7);H=sys.argv[1]
PROV={'SUMATERA BARAT':['KOTA PADANG','KAB. AGAM','KAB. SOLOK','KOTA BUKITTINGGI'],'RIAU':['KOTA PEKANBARU','KAB. KAMPAR','KAB. SIAK'],
 'JAMBI':['KOTA JAMBI','KAB. MUARO JAMBI'],'BENGKULU':['KOTA BENGKULU','KAB. BENGKULU UTARA'],'SUMATERA UTARA':['KOTA MEDAN','KAB. DELI SERDANG','KAB. ASAHAN'],
 'SUMATERA SELATAN':['KOTA LUBUK LINGGAU']}
EK=['EK1','EK2','EK3','EK4','EK5','EK6'];DS=['DISTRIBUTOR %s'%c for c in 'ABCDEFGHIJKL']
SRC=['CP INDARUNG','PP TELUK BAYUR','PP BELAWAN SBA']
PRD=['SMN PCC SP 50 KG BBSTD 1P HTM','SMN PCC MDK SP 50 KG BBSTD 1P','SMN PCC AND 40 KG KRAFT 2P','SEMEN CURAH ULTRAPRO','SMN PCC DYX 40 KG BBSTD 1P']
cols=['TGL_SPJ','TONASE','NO_SPJ','INCOTERM','EXPEDITUR_KODE','KODE_TOKO','NAMA_TOKO','ALAMAT_TOKO','NAMA_PROPINSI','NAMA_AREA_DISTRIK','SOURCE_PLANT','DISTRIBUTOR','KEMASAN','PRODUK','NOPOL','DWELL_TIME_JAM','NO_SO','WAKTU_MASUK','WAKTU_KELUAR','NAMA_KEC_SUBDISTRIK','NAMA_KAPAL']
today=dt.date.today();start=today-dt.timedelta(days=75);n=0;so=[]
with gzip.open(H+'/data/rilis.csv.gz','wt',newline='') as f:
  w=csv.writer(f);w.writerow(cols)
  d=start
  while d<today:
    for i in range(random.randint(40,70)):
      p=random.choice(list(PROV));di=random.choice(PROV[p]);prod=random.choice(PRD);kem='CURAH' if 'CURAH' in prod else 'ZAK'
      inc=random.choice(['FRC','FRC','FRC','FOT']);n+=1;sn='SO%d'%n
      ton=random.choice([20,25,30,35]);ek=random.choice(EK)
      w.writerow([d.isoformat(),ton,'SPJ%d'%n,inc,ek if inc=='FRC' else '','T%d'%random.randint(1,40),'TOKO','JL',p,di,random.choice(SRC),random.choice(DS),kem,prod,'BA %d XX'%random.randint(1,90),random.uniform(1,6),sn,d.isoformat()+' 08:00',d.isoformat()+' 10:30','KEC',''])
      if random.random()<0.08:
        poly=random.random()<0.5; ks=random.choice(['UNEI','KIN','SABUK NUSANTARA 68']) if not poly else random.choice(['SINDO PERMAI','OVALE']); n+=1
        w.writerow([d.isoformat(),random.choice([20,25,30]),'SPJ%d'%n,'FOB','','T%d'%random.randint(1,40),'TOKO','JL','SUMATERA UTARA','KAB. NIAS','PP TELUK BAYUR',random.choice(DS),'ZAK','SMN PCC SP 40 KG BBSTD 1P HTM'+(' POLY' if poly else ''),'BM %d LT'%random.randint(1,15),2,'',d.isoformat()+' 08:00',d.isoformat()+' 10:00','KEC',ks])
        n+=1; w.writerow([d.isoformat(),25,'SPJ%d'%n,'FOT CONTAINER','','T%d'%random.randint(50,54),'TOKO','JL','RIAU','KOTA PEKANBARU','PP TELUK BAYUR',random.choice(DS),'ZAK','SMN PCC SP 50 KG BBSTD 1P HTM CON','BK %d CT'%random.randint(1,8),3,'',d.isoformat()+' 08:00',d.isoformat()+' 11:00','KEC',''])
        so.append(['SOK%d'%n,d.isoformat(),(d-dt.timedelta(days=2)).isoformat(),'FOB','SUMATERA UTARA','KAB. NIAS','',random.choice(DS),'ZAK',400])
      so.append([sn,d.isoformat(),(d-dt.timedelta(days=random.choice([0,0,1,2,5]))).isoformat(),inc,p,di,ek if inc=='FRC' else '',random.choice(DS),kem,ton*1.05])
    d+=dt.timedelta(days=1)
with gzip.open(H+'/data/so.csv.gz','wt',newline='') as f:
  w=csv.writer(f);w.writerow(['SALES_ORDER','TGL_KIRIM','TGL_SO','INCOTERM','PROPINSI','NAMA_DISTRIK','EXPEDITUR_KODE','DISTRIBUTOR','KEMASAN','TON_SO'])
  w.writerows(so)
wb=openpyxl.Workbook();ws=wb.active;ws.title='Target Ekspeditur'
ws.append(['TAHUN','BULAN_NO','INCOTERM','PROVINSI','DISTRIK','EXPEDITUR_KODE','SOURCE_PLANT','TARGET_TON_BULAN','KEMASAN']+['D%d'%i for i in range(1,32)])
m=start.replace(day=1)
while m<=today:
  for p,ds in PROV.items():
    if p=='SUMATERA SELATAN': continue
    for di in ds:
      for inc,ek in [('FRC',random.choice(EK)),('FOT',random.choice(DS))]:
        t=random.uniform(800,2500);ws.append([m.year,m.month,inc,p,di,ek,'CP INDARUNG',t,'ZAK']+[t/30]*30+[0])
  t=9000;ws.append([m.year,m.month,'FOB','SUMATERA UTARA','KAB. NIAS','DISTRIBUTOR A','PP TELUK BAYUR',t,'ZAK']+[t/30]*30+[0])
  m=(m+dt.timedelta(days=32)).replace(day=1)
wb.save(H+'/01_TARGET.xlsx');print('rows',n)
