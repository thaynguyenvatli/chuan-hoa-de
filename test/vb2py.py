import re
OBJ=set()
def split_str(l):  # tach chuoi va comment
    out=[];i=0;cur=''
    while i<len(l):
        if l[i]=='"':
            j=i+1
            while True:
                if l[j]=='"':
                    if l[j+1:j+2]=='"': j+=2;continue
                    break
                j+=1
            out.append((cur,l[i+1:j].replace('""','"')));cur='';i=j+1
        elif l[i]=="'": break
        else: cur+=l[i];i+=1
    return out,cur
def translate(src):
    procs={m.group(2):m for m in re.finditer(r'(?m)^(?:Private|Public) (Sub|Function) (\w+)\((.*?)\)(?: As \w+)?$',src)}
    glob=set(re.findall(r'(\w+)(?:\(\))? As ',' '.join(re.findall(r'(?m)^Private (?!Sub|Function|Const|Declare)(.*)$',src))))|set(re.findall(r'Const (\w+)',src))
    known=set('True False Nothing Not And Or Mod Is Chr ChrW AscW Len Mid Left InStr LCase UCase Replace IIf CStr CLng StrPtr vbCr vbCrLf vbLf vbTab Documents ActiveDocument ActiveWindow Application CentimetersToPoints Err MessageBoxW DoEvents S_'.split())|glob|set(procs)
    out=['from mock import *','from mock import _def'];und=[]
    for c in re.findall(r'(?m)^Private Const (\w+) As \w+ = (.*?)(?:\s*\'.*)?$',src): out.append(f'{c[0]}={c[1]}')
    for g in sorted(glob): out.append(f'{g}=globals().get("{g}")')
    for name,m in procs.items():
        if name in('Bao','U','Chay','BatDauUndo','ChuanHoa_LienTuc','ChuanHoa_TheoPhan','CapNhat_AddIn','ChuanHoaDe'):continue
        body=src[m.end():src.index('\nEnd '+m.group(1),m.end())].split('\n')
        params=[re.sub(r'(ByVal |ByRef )','',p).strip().split(' ')[0].replace('()','') for p in m.group(3).split(',') if p.strip()]
        byref=[p.split()[1] for p in m.group(3).split(',') if 'ByRef' in p]
        decl=set(params)|{name}
        for l in body:
            d=re.match(r'\s*Dim (.*)',l)
            if d:
                for v in re.sub(r'\([^)]*\)','',d.group(1).split("'")[0]).split(','): decl.add(v.split()[0])
        args=[p for p in params if p not in byref] if name!='NhanCau' else params
        ret='return '+','.join(['_ret']+byref) if byref else 'return _ret'
        ind=1;w=[];lines=[f'def {name}({",".join(args)}):',' global '+','.join(sorted(glob)),' _ret=_def('+repr(name)+')']+[f' {b}=0' for b in byref]
        E=lambda s:lines.append(' '*ind+s)
        def ex(l,lhs=False):
            strs,rest=split_str(l);s=''
            lits=[]
            for a,b in strs: s+=a+f' S_[{len(lits)}] ';lits.append(b)
            s+=rest
            for t in re.findall(r'(?<![\w.])([A-Za-z_]\w*)',s):
                if t not in known and t not in decl and t not in('Then',): und.append((name,t,l))
            if w: s=re.sub(r'(?<![\w)\]])\.(?=[A-Za-z])',w[-1]+'.',s)
            if name in decl: s=re.sub(rf'(?<![\w.]){name}(?!\w|\()','_ret',s)
            s=s.replace('<>','!=');s=re.sub(r'(?<![<>!=:])=(?!=)','==',s)
            s=re.sub(r'\bAnd\b',' and ',s);s=re.sub(r'\bOr\b',' or ',s);s=re.sub(r'\bNot\b',' not ',s);s=re.sub(r'\bMod\b','%',s)
            s=re.sub(r'\bIs Nothing\b',' is None',s);s=s.replace('Nothing','None').replace('\\','//')
            s=re.sub(r'(?<![&])&(?!H)','|amp|',s)
            for i,b in enumerate(lits): s=s.replace(f'S_[{i}]',repr(b))
            return s.strip()
        def stmt(l):
            l=l.strip()
            if l=='Exit Do' or l=='Exit For': return E('break')
            if re.match('Exit (Sub|Function)',l): return E(ret)
            if l.startswith('GoTo'): return E('raise Goto')
            if l.startswith('ReDim'):
                for v in re.findall(r'(\w+)\(',l): E(f'{v}=Arr({v if "Preserve" in l else "None"})')
                return
            if l=='DoEvents' or l.startswith('On Error'): return E('pass')
            l=re.sub(r'^Set ','',l)
            a=re.match(r'^([\w.]+(?:\((?:[^()]|\([^()]*\))*\))?(?:\.\w+(?:\((?:[^()]|\([^()]*\))*\))?)*) = (.*)$',l) or (re.match(r'^((?:\.\w+)+) = (.*)$',l))
            if a:
                L=ex(a.group(1));R=ex(a.group(2))
                if re.match(r'^\w+\(.*\)$',L): L=L.replace('(','[',1)[:-1]+']'
                b=re.search(r'\b(TimNhan)\((.*), (.*?(?:\(j\))?)\)$',a.group(2))
                if b:
                    x=b.group(3);x=x.replace('(','[').replace(')',']')
                    return E(f'{L},{x}=TimNhan({ex(b.group(2))})')
                return E(f'{L}={R}')
            c=re.match(r'^([\w.]*(?:\w+\((?:[^()]|\([^()]*\))*\)[\w.]*)*[\w.]+)(?: (.*))?$',l)
            assert c,l
            E(f'{ex(c.group(1))}({ex(c.group(2) or "")})')
        for l in body:
            c=re.sub(r"\s*$",'',''.join(a+'"'+b.replace('"','""')+'"' for a,b in split_str(l)[0])+split_str(l)[1]); s=c.strip()
            if not s: continue
            if s.startswith('Dim '):
                for v in re.findall(r'(\w+)(\([^)]*\))? As (\w+)',s): E(f'{v[0]}='+('Arr()' if v[1] else {'String':"''",'Object':'None','Boolean':'False'}.get(v[2],'0')))
                continue
            if s=='Tiep:': ind-=1;E('except Goto: pass');continue
            mm=re.match(r'(If|ElseIf) (.*) Then(?: (.+))?$',s)
            if mm:
                cond=mm.group(2)
                if mm.group(1)=='ElseIf': ind-=1
                q=re.match(r'LaCau\((.*), a, b\)$',cond)
                if q: E(f'_r,a,b=LaCau({ex(q.group(1))})');E('if _r:')
                else: E(('if ' if mm.group(1)=='If' else 'elif ')+ex(cond)+':')
                ind+=1
                if mm.group(3):
                    p=mm.group(3).split(' Else ');stmt(p[0])
                    if len(p)>1: ind-=1;E('else:');ind+=1;stmt(p[1])
                    ind-=1
                continue
            if s=='Else': ind-=1;E('else:');ind+=1;continue
            if s=='End If': ind-=1;continue
            if s.startswith('Do While'):
                E('while '+ex(s[8:])+':');ind+=1
                if name=='DocDe': E('try:');ind+=1
                continue
            if s=='Loop' or re.match(r'Next( |$)',s): ind-=1;continue
            f=re.match(r'For Each (\w+) In (.*)',s)
            if f: E(f'for {f.group(1)} in {ex(f.group(2))}:');ind+=1;continue
            f=re.match(r'For (\w+) = (.*) To (.*?)(?: Step (.*))?$',s)
            if f: E(f'for {f.group(1)} in vrange({ex(f.group(2))},{ex(f.group(3))},{ex(f.group(4)) if f.group(4) else 1}):');ind+=1;continue
            if s.startswith('With '): v=f'_w{len(lines)}';E(f'{v}={ex(s[5:])}');w.append(v);continue
            if s=='End With': w.pop();continue
            f=re.match('Select Case (.*)',s)
            if f: E(f'_sc={ex(f.group(1))}');continue
            f=re.match('Case (.*?): (.*)',s)
            if f: E(f'if _sc in ({f.group(1)}):');ind+=1;stmt(f.group(2));ind-=1;continue
            if s=='End Select':continue
            stmt(s)
        if name=='DocDe': # sau Exit Do trong LaHet v.v. khong can gi them
            pass
        E(ret);out+=lines
    return '\n'.join(out),und
