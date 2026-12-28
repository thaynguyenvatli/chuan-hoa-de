"""Chay TronDe.bas (dich sang Python) tren file docx: python3 tron.py de.docx thu-muc-ra"""
import os,sys,zipfile,re,random
H=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,H)
import vb2py, run
from mock import *
src=open(H+'/../src/TronDe.bas',encoding='utf8').read().replace('Err.Raise 1001, , "Không đọc được nội dung đề: " & dom.parseError.reason','Exit Sub')
SHARED=['Rong','LaTrang','DemDau','SoDapAn','NhanCau','LaPhan','LaHet']
src=re.sub(r'Err\.Raise (\d+), , ',r'Err.Raise \1, 0, ',src)
src=src.replace('        dom.async = False\n','')
code,und=vb2py.translate(src,skip=('NapMacDinh','Ma_Lay','Ma_Doi','DaoY_Lay','DaoY_Doi','KiemTra_Bam','CoDe','Dep','TronDe_Bam','TenKhongTrung','LayXml','XoaTep','ChenDauDoan','LuuBangDapAn','TepTam','LuuXml','GhiTep','DocTep'),ngoai=SHARED+['Bao','HoiCoKhong'],old=())
open(H+'/gen2.py','w',encoding='utf8').write(code)
for u in und: print('CHUA KHAI BAO',u)
import gen2 as T, gen
for n in SHARED: setattr(T,n,getattr(gen,n))
T.oDaoY=True
W='{%s}'%NSM['w']
def flat(path):
    "docx -> Flat OPC, them dau hieu so tu dong nhu LayXml"
    z=zipfile.ZipFile(path); root=ET.Element('{%s}package'%NSM['pkg'],nsmap={'pkg':NSM['pkg']})
    num={};lv={}
    if 'word/numbering.xml' in z.namelist():
        x=ET.fromstring(z.read('word/numbering.xml'))
        ab={a.get(W+'abstractNumId'):a for a in x.iter(W+'abstractNum')}
        for n in x.iter(W+'num'): num[n.get(W+'numId')]=n.find(W+'abstractNumId').get(W+'val')
    for n in z.namelist():
        if not re.match(r'word/(document|header\d*|footer\d*)\.xml$',n): continue
        p=ET.SubElement(root,'{%s}part'%NSM['pkg'],{'{%s}name'%NSM['pkg']:'/'+n}); d=ET.SubElement(p,'{%s}xmlData'%NSM['pkg']); r=ET.fromstring(z.read(n)); d.append(r)
        if n=='word/document.xml':
            c={}
            for q in r.iter(W+'p'):
                i=q.find(f'{W}pPr/{W}numPr/{W}numId')
                if i is None or i.get(W+'val') not in num: continue
                l=ab[num[i.get(W+'val')]].find(W+'lvl'); t=l.find(W+'lvlText').get(W+'val'); fm=l.find(W+'numFmt').get(W+'val')
                k=c[i.get(W+'val')]=c.get(i.get(W+'val'),0)+1; m=None
                if fm=='upperLetter' and k<5: m='\ue001'+chr(64+k)
                elif fm=='lowerLetter' and k<5: m='\ue001'+chr(96+k)
                elif 'Câu' in t: m=f'\ue002{k}\ue003'
                if m:
                    e=ET.Element(W+'r'); ET.SubElement(e,W+'t').text=m; a=q.find(W+'pPr'); a.addnext(e)
    return ET.tostring(root,encoding='unicode')
def ghi(goc,out):
    z=zipfile.ZipFile(goc); o=zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED)
    pt={p.get('{%s}name'%NSM['pkg'])[1:]:p[0][0] for p in T.dom.e}
    for n in z.namelist(): o.writestr(n,ET.tostring(pt[n],xml_declaration=True,encoding='UTF-8',standalone=True) if n in pt else z.read(n))
    o.close()
def nap(path):
    x=flat(path); T.DocXml(x); T.TimLoi(); return x
if __name__=='__main__':
    x=nap(sys.argv[1]); print(T.BaoCao()); random.seed(1); bang=Arr(); ma=Arr({1:'101',2:'102'})
    for i in (1,2):
        T.DocXml(x) if i>1 else 0
        bang[i]=T.TronMotMa(ma[i]); ghi(sys.argv[1],f'{sys.argv[2]}/{ma[i]}.docx')
    print(T.GhepBang(bang,ma,2))
