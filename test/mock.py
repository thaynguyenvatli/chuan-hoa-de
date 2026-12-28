import re
from PIL import ImageFont
vbCr='\r';vbLf='\n';vbTab='\t'
class Goto(Exception):pass
class _I:
    def __ror__(s,a): r=_I();r.a=a;return r
    def __or__(s,b): return _s(s.a)+_s(b)
def _s(x): return x if isinstance(x,str) else str(x)
amp=_I()
def vrange(a,b,c): return range(a,b+(1 if c>0 else -1),c)
class Arr(dict):
    def __init__(s,o=None): super().__init__(o or {})
    def __missing__(s,k): return 0
    def __call__(s,*k): return s[k if len(k)>1 else k[0]]
_def=lambda n:{'ChuTruoc':'','XuLy':'','DoRong':0}.get(n,0)
Chr=chr;ChrW=chr
def AscW(c): v=ord(c[0]);return v if v<32768 else v-65536
Len=len;Left=lambda s,n:s[:n];CStr=str;Replace=lambda s,a,b:s.replace(a,b)
def Mid(s,i,n=10**9): assert i>0;return s[i-1:i-1+n]
def InStr(s,t): return s.find(t)+1
LCase=str.lower;UCase=str.upper;IIf=lambda c,a,b:a if c else b
def CentimetersToPoints(x): return x*28.3465
_f={}
def font(b,sz):
    k=(b,round(sz*10))
    if k not in _f: _f[k]=ImageFont.truetype('/usr/share/fonts/truetype/liberation/LiberationSerif-%s.ttf'%('Bold' if b else 'Regular'),k[1])
    return _f[k]
class Ch:
    def __init__(s,c,kind='c',text=None,width=0,**f): s.c=c;s.kind=kind;s.text=text if text is not None else c;s.width=width;s.f=dict(b=False,i=False,u=0,col=0,name='Times New Roman',size=12);s.f.update(f);s.shape=0;s.p=None
    def w(s):
        if s.kind!='c': return s.width
        return font(s.f['b'],s.f['size']).getlength(s.c)/10 if s.c>=' ' else 0
def newp(**k): d=dict(li=0,ri=0,fi=0,tabs=[],al=0,list=None);d.update(k);return d
class Doc:
    ProtectionType=-1
    def __init__(s): s.ch=[];s.rs=[];s.lts=[];s.W=510.3;s.auto=[];s.lines=None;s.float=None
    # sua van ban
    def ins(s,at,items):
        n=len(items);s.ch[at:at]=items;s.lines=None
        for r in s.rs:
            if r.a>=at: r.a+=n
            if r.b>at: r.b+=n
    def dele(s,a,b):
        s.lines=None
        if b>=len(s.ch): b=len(s.ch)-1   # dau doan cuoi khong xoa duoc
        assert a<=b
        del s.ch[a:b];n=b-a
        for r in s.rs:
            for k in'ab':
                v=getattr(r,k);setattr(r,k,v if v<=a else max(a,v-n))
    def Range(s,a,b): assert 0<=a<=b<=len(s.ch),(a,b,len(s.ch));return R(s,a,b)
    @property
    def Content(s): return s.Range(0,len(s.ch))
    def pstart(s,i):
        while i>0 and s.ch[i-1].c!='\r':i-=1
        return i
    def pend(s,i):
        while s.ch[i].c!='\r': i+=1
        return i+1
    def paras(s):
        i=0
        while i<len(s.ch): yield P(s,i);i=s.pend(i)
    @property
    def ListParagraphs(s): return Coll([p for p in s.paras() if p.pf['list']])
    @property
    def ListTemplates(s): return LTs(s)
    def Styles(s,i):
        class o:
            class Font:Name='Times New Roman'
        return o
    def Repaginate(s): s.layout()
    def label(s,i):
        pf=s.ch[s.pend(i)-1].p;l=pf['list']
        if not l: return ''
        if isinstance(l,str): # auto kieu cu: ('A' lien tiep) 
            n=0;j=i
            while j>0:
                j=s.pstart(j-1);q=s.ch[s.pend(j)-1].p['list']
                if q!=l: 
                    if l=='A':break
                    continue
                n+=1
            return (chr(65+n)+'.') if l=='A' else l.replace('%1',str(n+1))
        return l.ListLevels(1).NumberFormat.replace('%1',str(s.val(i)))
    def val(s,i):
        n=0;l=s.ch[s.pend(i)-1].p['list'];j=s.pstart(i)
        while 1:
            pf=s.ch[s.pend(j)-1].p
            if pf['list'] is l:
                n+=1
                if pf.get('restart'):break
            if j==0:break
            j=s.pstart(j-1)
        return n
    def layout(s):
        if s.lines: return s.lines
        s.lines={};line=0;i=0
        while i<len(s.ch):
            e=s.pend(i);pf=s.ch[e-1].p;x=pf['li']+pf['fi'];x0=pf['li'];tabs=sorted(pf['tabs']);W=s.W-pf['ri']
            if s.ch[i:e][0].shape or pf.get('narrow'): W-=pf.get('narrow',0)
            if pf['list'] and not isinstance(pf['list'],str):x=pf['list'].ListLevels(1).TabPosition
            line+=1;brk=None;j=i;pos={}
            while j<e:
                c=s.ch[j]
                if c.c=='\t':
                    nx=[t for t in tabs if t>x+.01];nxv=nx[0] if nx else (int(x/36)+1)*36
                    pos[j]=(line,x);x=nxv
                    if x>W: line+=1;x=x0
                    brk=j+1;j+=1;continue
                w=c.w()
                if c.c=='\v': pos[j]=(line,x);line+=1;x=x0;brk=None;j+=1;continue
                if x+w>W+.01 and c.c not in' \r' and x>x0:
                    k=brk if brk and brk>=i and pos.get(brk,(line,))[0]==line and brk<j else j
                    line+=1;x=x0;j=k;brk=None;c=s.ch[j];w=c.w()
                pos[j]=(line,x);x+=w
                if c.c==' ':brk=j+1
                j+=1
            s.lines.update(pos);i=e
        return s.lines
class Coll(list):
    @property
    def Count(s): return len(s)
    def __call__(s,i): return s[i-1]
class Lvl:
    def __init__(s): s.Font=type('F',(),{})()
class LT:
    Name=''
    def __init__(s): s.l=[Lvl()]
    def ListLevels(s,i): return s.l[i-1]
class LTs(Coll):
    def __init__(s,d): super().__init__(d.lts);s.d=d
    def Add(s,o): t=LT();s.d.lts.append(t);return t
def fprop(k):
    def g(s):
        v={c.f[k] for c in s.r.items()} or {s.r.d.ch[s.r.a].f[k]};return v.pop() if len(v)==1 else ('' if k=='name' else 9999999)
    def t(s,v):
        for c in s.r.items(): c.f[k]=v
        s.r.d.lines=None
    return property(g,t)
class F:
    def __init__(s,r): s.r=r
    Bold=fprop('b');Italic=fprop('i');Underline=fprop('u');Color=fprop('col');Name=fprop('name');Size=fprop('size')
class Find:
    def __init__(s,r): s.r=r
    def ClearFormatting(s):pass
    @property
    def Execute(s):
        r=s.r;assert r.a<r.b
        t=''.join(c.c if c.kind=='c' else '\ufffc' for c in r.d.ch[r.a:]);m=re.search(s.Text,t)
        if not m:return False
        a=r.a+m.start();r.a,r.b=a,a+2;return True
class LF:
    def __init__(s,r): s.r=r;s.pf=r.d.ch[r.d.pend(r.a)-1].p
    @property
    def ListString(s): return s.r.d.label(s.r.a)
    @property
    def ListValue(s): return s.r.d.val(s.r.a)
    def RemoveNumbers(s): s.pf['list']=None;s.r.d.lines=None
    def ApplyListTemplate(s,lt,cont,to,beh): s.pf.update(list=lt,restart=not cont);s.r.d.lines=None
class R:
    def __init__(s,d,a,b): s.d=d;s.a=a;s.b=b;d.rs.append(s);s.Font=F(s);s.Find=Find(s)
    Start=property(lambda s:s.a);End=property(lambda s:s.b)
    def items(s): return s.d.ch[s.a:s.b]
    @property
    def Text(s): return ''.join(c.text for c in s.items())
    @Text.setter
    def Text(s,v):
        f=dict(s.d.ch[s.a].f);a=s.a;assert '\r' not in v and '\r' not in [c.c for c in s.items()]
        s.d.dele(s.a,s.b);s.d.ins(a,[Ch(c,**f) for c in v]);s.a,s.b=a,a+len(v)
    def InsertBefore(s,v):
        d=s.d;at=s.a;src=d.ch[at];assert not(src.kind=='eq'),'chen vao cong thuc';it=[]
        for c in v:
            x=Ch(c,**(src.f if src.kind=='c' else {}))
            if c=='\r': x.p=dict(d.ch[d.pend(at)-1].p)
            it.append(x)
        b=s.b;d.ins(at,it);s.a=at;s.b=b+len(it)
    def InsertAfter(s,v):
        d=s.d;b=s.b;f=d.ch[b-1].f;d.ins(b,[Ch(c,**f) for c in v]);s.b=b+len(v)
    def Delete(s): s.d.dele(s.a,s.b)
    def InsertParagraphBefore(s): x=Ch('\r');x.p=dict(s.d.ch[s.d.pend(s.a)-1].p);s.d.ins(s.a,[x])
    def SetRange(s,a,b): s.a,s.b=a,b
    def Characters(s,i): return R(s.d,s.a+i-1,s.a+i)
    def _k(s,k): return Coll([c for c in (s.items() if s.b>s.a else []) if c.kind==k])
    OMaths=property(lambda s:s._k('eq'));InlineShapes=property(lambda s:s._k('pic'))
    ShapeRange=property(lambda s:Coll([c for c in s.items() if c.shape]))
    @property
    def Tables(s):
        p=s.d.ch[s.d.pend(s.a)-1].p.get('tbl')
        if not p:return Coll()
        i=s.d.pstart(s.a);e=i
        while e<len(s.d.ch) and s.d.ch[s.d.pend(e)-1].p.get('tbl')==p:e=s.d.pend(e)
        t=type('T',(),{})();t.Range=R(s.d,i,e);return Coll([t])
    def Paragraphs(s,i): return P(s.d,s.d.pstart(s.a))
    ListFormat=property(LF)
    def Sections(s,i):
        class PS: PageWidth=s.d.W+80;LeftMargin=40;RightMargin=40;GutterPos=0;Gutter=0;TextColumns=Coll([1])
        class o: PageSetup=PS
        return o
    def Information(s,k):
        l=s.d.layout()[s.a];return {10:l[0],3:1,5:l[1]}[k]
class P:
    def __init__(s,d,i): s.d=d;s.Range=R(d,i,d.pend(i));s.Format=s
    pf=property(lambda s:s.d.ch[s.d.pend(s.Range.a)-1].p)
    @property
    def Next(s): return P(s.d,s.Range.b) if s.Range.b<len(s.d.ch) else None
    @property
    def TabStops(s):
        class T:
            def ClearAll(t): s.pf['tabs']=[]
            def Add(t,p,a,l): s.pf['tabs']=s.pf['tabs']+[p]
        return T()
def _pp(k):
    def st(s,v): s.pf[k]=v;s.d.lines=None
    return property(lambda s:s.pf[k],st)
P.LeftIndent=_pp('li');P.RightIndent=_pp('ri');P.FirstLineIndent=_pp('fi');P.Alignment=_pp('al')
class _A: StatusBar=''
Application=_A;ActiveWindow=type('W',(),{'View':type('V',(),{'Type':3})})

# ---- cho TronDe.bas ----
import random,copy
from lxml import etree as ET
Rnd=random.random;Int=int;
class _L(list):
    def __call__(s,i): return s[i]
Split=lambda s,c:_L(s.split(c));Trim=lambda s:s.strip(' ')
def Right(s,n): return s[-n:] if n else ''
def InStrRev(s,t): return s.rfind(t)+1
def CLng(x): return int(x[2:],16) if isinstance(x,str) and x[:2]=='&H' else int(x)
def InStr(*a):
    if len(a)==3: return a[1].find(a[2],a[0]-1)+1
    return a[0].find(a[1])+1
Array=lambda *a:list(a)
class Collection:
    def __init__(s): s.l=[]
    def Add(s,x): s.l.append(x)
    def Remove(s,i): del s.l[i-1]
    Count=property(lambda s:len(s.l))
    def __call__(s,i): assert i>=1;return s.l[i-1]
    def Item(s,i): return s(i)
    def __iter__(s): return iter(list(s.l))
NSM={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','m':'http://schemas.openxmlformats.org/officeDocument/2006/math','pkg':'http://schemas.microsoft.com/office/2006/xmlPackage','xml':'http://www.w3.org/XML/1998/namespace'}
def qn(t):
    a,_,b=t.partition(':');return '{%s}%s'%(NSM[a],b) if b else a
class NL(list):
    length=property(lambda s:len(s))
    def Item(s,i): return s[i]
class N:
    def __init__(s,e): s.e=e
    @property
    def nodeName(s):
        if s.e.tag is ET.Comment: return '#comment'
        q=ET.QName(s.e)
        for p,u in NSM.items():
            if u==q.namespace: return p+':'+q.localname
        return (s.e.prefix or 'x')+':'+q.localname
    nodeType=property(lambda s:8 if s.e.tag is ET.Comment else 1)
    childNodes=property(lambda s:NL(N(c) for c in s.e))
    firstChild=property(lambda s:N(s.e[0]) if len(s.e) else None)
    def _w(e): return None if e is None else N(e)
    nextSibling=property(lambda s:N._w(s.e.getnext()))
    parentNode=property(lambda s:N._w(s.e.getparent()))
    def _g(s): return ''.join(s.e.itertext())
    def _s(s,v): s.e.text=v
    Text=property(_g,_s)
    def getAttribute(s,t): return s.e.get(qn(t)) or ''
    def setAttribute(s,t,v): s.e.set(qn(t),v)
    def insertBefore(s,n,m): assert m.e.getparent() is s.e;m.e.addprevious(n.e)
    def appendChild(s,n): s.e.append(n.e);return n
    def removeChild(s,n): assert n.e.getparent() is s.e;s.e.remove(n.e)
    def replaceChild(s,n,o): assert o.e.getparent() is s.e;s.e.replace(o.e,n.e)
    def cloneNode(s,deep):
        if deep:return N(copy.deepcopy(s.e))
        return N(ET.Element(s.e.tag,s.e.attrib,nsmap=s.e.nsmap))
    def selectNodes(s,x): return NL(N(c) for c in s.e.xpath(x,namespaces={k:v for k,v in NSM.items() if k!='xml'}))
    def selectSingleNode(s,x): r=s.selectNodes(x);return r[0] if r else None
class Dom(N):
    def __init__(s):pass
    def setProperty(s,*a):pass
    def loadXML(s,x): s.e=ET.fromstring(x.encode() if isinstance(x,str) else x);return True
    def createNode(s,t,n,ns): return N(ET.Element(qn(n)))
    def createComment(s,x): return N(ET.Comment(x))
def CreateObject(x): return Dom()
class Err:
    def Raise(*a): raise Exception(a)
def UBound(a): return 10**6
