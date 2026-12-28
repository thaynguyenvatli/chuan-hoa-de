"""Dong goi mot ban moi: sua so trong src/phien-ban.txt, roi chay  python3 phat-hanh.py "Ghi chu ban moi"  va push."""
import sys,os,json,hashlib,zipfile
H=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,H+'/src')
import build
v=open(H+'/src/phien-ban.txt').read().strip(); d=f'{H}/ban/{v}'; os.makedirs(d,exist_ok=True)
rd=lambda p:open(p,encoding='utf8').read().replace('\r\n','\n').replace('\n','\r\n')
build.dotm(d+'/ChuanHoaDe.dotm')
open(d+'/CapNhat.ps1','wb').write(b'\xef\xbb\xbf'+rd(H+'/src/CapNhat.ps1').encode())
sha=lambda p:hashlib.sha256(open(p,'rb').read()).hexdigest().upper()
json.dump({'phienBan':v,'ghiChu':sys.argv[1],'tep':{n:sha(f'{d}/{n}') for n in('ChuanHoaDe.dotm','CapNhat.ps1')}},open(H+'/ban/moi-nhat.json','w',encoding='utf8'),ensure_ascii=False,indent=1)
with zipfile.ZipFile(H+'/ban/Add-in Chuan hoa de Word.zip','w',zipfile.ZIP_DEFLATED) as z:
    T='Add-in Chuan hoa de/'
    for n in('ChuanHoaDe.dotm','CapNhat.ps1'): z.write(f'{d}/{n}',T+n)
    z.writestr(T+'phien-ban.txt',v+'\r\n')
    for n in sorted(os.listdir(H+'/cai-dat')):
        t=rd(f'{H}/cai-dat/{n}'); z.writestr(T+n,t.encode('ascii') if n.endswith('.bat') else b'\xef\xbb\xbf'+t.encode())
print(v)
