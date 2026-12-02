import json,sys
sys.path.insert(0,'data'); from master import *
FOTO=json.load(open('data/foto.json'))
def link(la,lo): return f"https://www.google.com/maps?q={la},{lo}" if la else ""
def status(f,ups,kep):
    last=ups[-1] if ups else None
    if kep:
        if kep['keputusan']=="Tidak perlu": return "Tidak Perlu"
        if kep['keputusan']=="Tunda": return "Menunggu Keputusan"
        if (kep.get('progres') or 0)>=100: return "Selesai"
        after=[u for u in ups if u['tanggal']>=kep['tanggal']]
        return "Dalam Penanganan" if after else "Ditangani"
    if not last: return "Menunggu Keputusan"
    if last['rusak']=="Tidak" or last['penanganan_lap'] in ("Sudah","Direlokasi/pihak lain"): return "Tidak Perlu"
    return "Menunggu Keputusan"
def build():
    ups=[dict(tanggal=a,id=b,rusak=c,penanganan_lap=d,kondisi=e,usulan=g,kendala=h,catatan=i,perhatian=j) for a,b,c,d,e,g,h,i,j in U]
    keps={k[0]:dict(id=k[0],keputusan=k[1],tanggal=k[2],catatan=k[3],progres=k[4]) for k in K}
    out=[]
    for f in F:
        u=sorted([x for x in ups if x['id']==f['id']],key=lambda x:x['tanggal'])
        d=dict(f); d['link']=link(f['lat'],f['lon']); d['updates']=u; d['keputusan']=keps.get(f['id'])
        d['status']=status(f,u,d['keputusan']); d['perhatian']=any(x['perhatian']=="Ya" for x in u[-1:])
        d['foto']=FOTO[f['id']]; d['update_terakhir']=u[-1]['tanggal'] if u else ""
        out.append(d)
    return dict(kab=KAB,kec=KEC,fasum=out,tanggal_data=max(x['tanggal'] for x in ups))
if __name__=="__main__":
    D=build(); json.dump(D,open('data/data.json','w'),ensure_ascii=False,indent=1)
    from collections import Counter
    for f in D['fasum']: print(f['id'],f['status'],'!' if f['perhatian'] else '',f['nama'])
    print(Counter(f['status'] for f in D['fasum']))
