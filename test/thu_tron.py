"""Tao de thu (gach chan / do / to nen, so tu dong, dap an trong bang, hinh, nhom cau...), tron va doi chieu tung cau."""
import subprocess,sys,re,random,tempfile
from tron import *
D=tempfile.mkdtemp()
def doc_chu(path,x=None):
    r=[p for p in ET.fromstring(x or flat(path)) if p.get('{%s}name'%NSM['pkg'])=='/word/document.xml'][0]; ps=[]
    for p in r.iter(W+'p'):
        t=''
        for e in p.iter():
            if e.tag in(W+'t','{%s}t'%NSM['m']): t+=e.text or ''
            elif e.tag==W+'tab' and e.getparent().tag==W+'r': t+='\t'
        t=re.sub('\ue002(\\d+)\ue003',r'Câu \1. ',t); t=re.sub('\ue001([A-D])',r'\1. ',t); ps.append(re.sub('\ue001([a-d])',r'\1) ',t))
    return '\n'.join(ps),ET.tostring(r,encoding='unicode')
def doi_chieu(mode,code,key,full,xml):
    assert 'SECRET' not in full and 'Đáp án:' not in full and 'ĐÁP ÁN' not in full,'lo dap an'
    for m in('<w:u ','FF0000','<w:highlight'): assert m not in xml,('con dau',mode,m)
    toks=re.findall(r'(?<![mt])x\dq\d+o\d(?:ok|no)z',full); assert len(toks)==len(set(toks))==88,len(toks)
    assert full.count('extx')==12 and code in full
    secs=re.split(r'PHẦN I+\.',full)[1:]; ki=0; order=[]
    for si,(s,cnt) in enumerate(zip(secs,(18,4,6)),1):
        qs=list(re.finditer(rf'Câu (\d+)[.:]\s*stemS{si}Q(\d+)s(.*?)(?=Câu \d+[.:]\s*stem|\Z)',s,re.S)); assert [int(m[1]) for m in qs]==list(range(1,cnt+1)),(si,[m[1] for m in qs])
        for m in qs:
            order.append(m[2]); b=m[3]; k=key[ki]; ki+=1
            if si==3: assert k==m[2]+',5',k; continue
            a=re.findall(r'(?:(?<=\s)|^)([A-Da-d])[.)]\s*(x\dq\d+o\d(?:ok|no)z)',b)
            assert ''.join(q for q,_ in a)==('ABCD' if si==1 else 'abcd'),(m[1],b); assert all(t.startswith(f'x{si}q{m[2]}o') for _,t in a)
            want=''.join(q for q,t in a if 'ok' in t) if si==1 else ''.join('Đ' if 'ok' in t else 'S' for _,t in a)
            assert k==want,(mode,si,m[2],k,want)
            for e in re.findall(r'ext(x\w+z)',b): assert re.search(e+r'\s*\next'+e,b),b
            for e in re.findall(r'm(x\w+z)',b): assert e+' m'+e in b,b
    q=re.findall(r'stemS1Q(\d+)s',secs[0]); i=q.index('5'); assert q[i+1]=='6'; j=q.index('9'); assert q[j:j+3]==['9','10','11']
    assert f'Câu {i+1}, Câu {i+2}: GRPINTRO56\nGRPBODY56\nCâu {i+1}' in secs[0]; assert f'câu {j+1} đến {j+3}: GRPINTRO911\nCâu {j+1}' in secs[0]
    return tuple(order)
if __name__=='__main__':
    for mode in('u','red','hl'):
        f=f'{D}/{mode}.docx'; subprocess.run([sys.executable,H+'/gen_de.py',f,mode],check=True)
        x=nap(f); print(mode,'|',T.BaoCao().replace('\r','\n')) if mode=='u' else None
        orders=set()
        for lan in range(8):
            random.seed(lan); T.DocXml(x); code=str(500+lan); key=[l.split('\t')[2] for l in T.TronMotMa(code).strip('\r').split('\r')]
            o=f'{D}/{mode}{lan}.docx'; ghi(f,o); full,xml=doc_chu(o)
            orders.add(doi_chieu(mode,code,key,full,xml))
        print(mode,'OK',len(orders))
