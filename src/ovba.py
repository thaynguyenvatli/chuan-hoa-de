"""Tao vbaProject.bin (MS-OVBA) tu ma nguon VBA, khong can Word."""
import struct
def compress(data):
    out=bytearray(b'\x01')
    for o in range(0,len(data),4096):
        ch=data[o:o+4096]; body=bytearray(); i=0
        while i<len(ch):
            fi=len(body); body.append(0); flag=0
            for b in range(8):
                if i>=len(ch): break
                bits=max(4,(i-1).bit_length()) if i>1 else 4
                lm=0xFFFF>>bits; mx=min(lm+3,len(ch)-i); bl=bo=0
                if mx>=3:
                    lo=max(0,i-(1<<bits)); L=3
                    while L<=mx:
                        j=ch.rfind(ch[i:i+L],lo,i+L-1)
                        if j<0: break
                        bl,bo=L,i-j; L+=1
                if bl>=3:
                    body+=struct.pack('<H',((bo-1)<<(16-bits))|(bl-3)); flag|=1<<b; i+=bl
                else: body.append(ch[i]); i+=1
            body[fi]=flag
        if len(body)>4096:
            body=ch.ljust(4096,b'\0'); out+=struct.pack('<H',0x3000|4095)+body
        else: out+=struct.pack('<H',0xB000|(len(body)-1))+body
    return bytes(out)
def rec(i,d): return struct.pack('<HI',i,len(d))+d
def enc(pid,data):
    seed=0x5A; key=sum(map(ord,pid))&255
    e=[seed,seed^2,seed^key]; u1=key; e1=e[2]; e2=e[1]
    def put(b):
        nonlocal u1,e1,e2
        c=b^((e2+u1)&255); e.append(c); e2=e1; e1=c; u1=b
    for _ in range((seed&6)//2): put(7)
    for b in struct.pack('<I',len(data))+data: put(b)
    return ''.join('%02X'%x for x in e)
def build(mods,name='ChuanHoaDe'):
    "mods: list (ten, ma nguon, loai): loai True = document, 'class' = class module, False = module"
    A=lambda s:s.encode('cp1252'); W=lambda s:s.encode('utf-16le')
    d=rec(1,struct.pack('<I',1))+rec(2,struct.pack('<I',0x409))+rec(0x14,struct.pack('<I',0x409))+rec(3,struct.pack('<H',1252))
    d+=rec(4,A(name))+rec(5,b'')+rec(0x40,b'')+rec(6,b'')+rec(0x3D,b'')+rec(7,bytes(4))+rec(8,bytes(4))
    d+=struct.pack('<HIIH',9,4,1,0)+rec(0xC,b'')+rec(0x3C,b'')
    lib=A(r'*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation')
    d+=rec(0x16,b'stdole')+rec(0x3E,W('stdole'))+rec(0xD,struct.pack('<I',len(lib))+lib+bytes(6))
    d+=rec(0xF,struct.pack('<H',len(mods)))+rec(0x13,b'\xff\xff')
    files={}
    for n,src,isdoc in mods:
        d+=rec(0x19,A(n))+rec(0x47,W(n))+rec(0x1A,A(n))+rec(0x32,W(n))+rec(0x1C,b'')+rec(0x48,b'')
        d+=rec(0x31,bytes(4))+rec(0x1E,bytes(4))+rec(0x2C,b'\xff\xff')+rec(0x22 if isdoc else 0x21,b'')+rec(0x2B,b'')
        files['VBA/'+n]=compress(src.replace('\r\n','\n').replace('\n','\r\n').encode('ascii'))
    d+=rec(0x10,b'')
    files['VBA/dir']=compress(d); files['VBA/_VBA_PROJECT']=bytes.fromhex('CC61FFFF000000')
    pid='{6F0B8C52-3D1E-4A77-9C41-2B7E5A90D318}'
    p='ID="%s"\r\n'%pid+''.join(('Class=%s\r\n' if x=='class' else 'Document=%s/&H00000000\r\n' if x else 'Module=%s\r\n')%n for n,_,x in mods)
    p+='Name="%s"\r\nHelpContextID="0"\r\nVersionCompatible32="393222000"\r\nCMG="%s"\r\nDPB="%s"\r\nGC="%s"\r\n'%(name,enc(pid,bytes(4)),enc(pid,b'\0'),enc(pid,b'\xff'))
    p+='\r\n[Host Extender Info]\r\n&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n\r\n[Workspace]\r\n'+''.join(n+'=0, 0, 0, 0, C\r\n' for n,_,_ in mods)
    files['PROJECT']=A(p); files['PROJECTwm']=b''.join(A(n)+b'\0'+W(n)+b'\0\0' for n,_,_ in mods)+b'\0\0'
    return cfb(files)

def cfb(files):
    "Ghi file OLE compound (v3, sector 512); files: {'A/B': bytes}"
    END,FREE,NO=0xFFFFFFFE,0xFFFFFFFF,0xFFFFFFFF
    ent=[['Root Entry',5,NO,NO,NO,b'']]          # ten, loai, trai, phai, con, du lieu
    dirs={'':0}
    for path,data in files.items():
        par,_,n=path.rpartition('/')
        if par not in dirs: dirs[par]=len(ent); ent.append([par,1,NO,NO,NO,b''])
        ent.append([n,2,NO,NO,NO,data]); ent[-1].append(par)
    kids={v:[] for v in dirs.values()}
    for i,e in enumerate(ent):
        if e[1]==1: kids[0].append(i)
        if e[1]==2: kids[dirs[e[6]]].append(i)
    black=set(range(len(ent)))
    def tree(k,depth,h):
        if not k: return NO
        m=len(k)//2; i=k[m]
        if depth==h and h>0: black.discard(i)     # tang cuoi mau do
        ent[i][2]=tree(k[:m],depth+1,h); ent[i][3]=tree(k[m+1:],depth+1,h); return i
    for p,k in kids.items():
        k.sort(key=lambda i:(len(ent[i][0]),ent[i][0].upper())); ent[p][4]=tree(k,0,len(k).bit_length()-1)
    fat=[]; body=bytearray(); mini=bytearray(); mfat=[]
    def put(d):
        if not d: return END
        n=-(-len(d)//512); s=len(fat); fat.extend([*range(s+1,s+n),END]); body.extend(d.ljust(n*512,b'\0')); return s
    start={}
    for i,e in enumerate(ent):
        if e[1]!=2: continue
        d=e[5]
        if len(d)>=4096: start[i]=put(d)
        elif d:
            n=-(-len(d)//64); s=len(mfat); mfat.extend([*range(s+1,s+n),END]); mini.extend(d.ljust(n*64,b'\0')); start[i]=s
    root=put(bytes(mini)); mf=struct.pack('<%dI'%len(mfat),*mfat); mf+=b'\xff'*(-len(mf)%512); mfs=put(mf)
    D=bytearray()
    for i,e in enumerate(ent):
        nm=e[0].encode('utf-16le')+b'\0\0'
        st,sz=(root,len(mini)) if i==0 else (start.get(i,0 if e[1]==1 else END),len(e[5]))
        D+=nm.ljust(64,b'\0')+struct.pack('<HBBIII',len(nm),e[1],i in black,*e[2:5])+bytes(16)+bytes(4)+bytes(16)+struct.pack('<IQ',st,sz)
    while len(D)%512: D+=bytes(68)+b'\xff'*12+bytes(48)
    ds=put(bytes(D)); nf=1
    while (len(fat)+nf)>nf*128: nf+=1
    fs=len(fat); fat+= [0xFFFFFFFD]*nf; F=struct.pack('<%dI'%len(fat),*fat).ljust(nf*512,b'\xff')
    assert nf<=109
    hd=bytes.fromhex('D0CF11E0A1B11AE1')+bytes(16)+struct.pack('<HHHHH6xIIIIIIIIII',0x3E,3,0xFFFE,9,6,0,nf,ds,0,4096,mfs,len(mf)//512,END,0,0)[:-4]
    hd+=b''.join(struct.pack('<I',fs+i if i<nf else FREE) for i in range(109))
    assert len(hd)==512,len(hd)
    return hd+bytes(body)+F
