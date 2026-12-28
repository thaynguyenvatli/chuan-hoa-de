import re,sys
from vb2py import translate
src=open(__import__('os').path.dirname(__import__('os').path.abspath(__file__))+'/../src/ChuanHoa.bas',encoding='utf8').read()
code,und=translate(src);open(__import__('os').path.dirname(__import__('os').path.abspath(__file__))+'/gen.py','w').write(code)
for u in und: print('CHUA KHAI BAO',u)
import gen
from mock import *
def mk(lines,W=510.3):
    "** dam, [[eq]] cong thuc, {{seq}} field, <<pic>>; tien to: @A list A, @Q list cau, @T bang, @S neo hinh, @N hep"
    d=Doc();d.W=W
    for l in lines:
        pf=newp();sh=0;m=re.match('@([AQTSN])',l)
        if m:
            l=l[2:];k=m.group(1)
            if k=='A':pf['list']='A'
            if k=='Q':pf['list']='Câu %1:'
            if k=='T':pf['tbl']=1
            if k=='S':sh=1
            if k=='N':pf['narrow']=100
        b=False;u=0;col=0
        for t in re.findall(r'\*\*|__|~~|\[\[.*?\]\]|\{\{.*?\}\}|<<.*?>>|.',l,re.S):
            if t=='**': b=not b
            elif t=='__': u=1-u
            elif t=='~~': col=255-col
            elif t[:2]=='[[': d.ch.append(Ch('\ufffc','eq',t[2:-2],font(False,12).getlength(t[2:-2])/10+4))
            elif t[:2]=='{{': d.ch.append(Ch('\ufffc','fld',t[2:-2],6))
            elif t[:2]=='<<': d.ch.append(Ch('\ufffc','pic','/',float(t[2:-2])))
            else: d.ch.append(Ch(t,b=b,u=u,col=col))
        x=Ch('\r');x.p=pf;d.ch.append(x)
        if sh:d.ch[d.pstart(len(d.ch)-1)].shape=1
    return d
def show(d):
    o=[]
    for p in d.paras():
        t=''.join(c.text if c.kind!='eq' else '['+c.text+']' for c in p.Range.items()).replace('\t','→').replace('\v','↓').rstrip('\r')
        o.append((d.label(p.Range.a)+' ' if p.pf['list'] else '')+t)
    return o
def go(d,part=False):
    gen.doc=d;gen.Err=None
    msg=gen.XuLy(part);return msg,show(d)
