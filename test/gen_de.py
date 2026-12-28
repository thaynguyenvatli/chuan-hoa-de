# đề thử 18-4-6: mỗi câu/phương án có mã nhận dạng riêng, đáp án đúng chứa "ok"
import sys,copy
from docx import Document
from docx.shared import RGBColor,Cm
from docx.enum.text import WD_COLOR_INDEX as H, WD_BREAK
from docx.oxml import parse_xml
from docx.oxml.ns import qn, nsdecls
mode=sys.argv[2]
d=Document(); num=d.part.numbering_part.element
def newnum(fmt,txt,i):
    a=parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{i}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{txt}"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr><w:b/></w:rPr></w:lvl></w:abstractNum>')
    num.insert(0,a); n=parse_xml(f'<w:num {nsdecls("w")} w:numId="{i}"><w:abstractNumId w:val="{i}"/></w:num>'); num.append(n); return i
def setnum(p,i): p._p.get_or_add_pPr().append(parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="0"/><w:numId w:val="{i}"/></w:numPr>'))
def mark(r):
    if mode=='u': r.underline=True
    if mode=='red': r.font.color.rgb=RGBColor(255,0,0)
    if mode=='hl': r.font.highlight_color=H.YELLOW
nid=[500]
def nn(f,t): nid[0]+=1; return newnum(f,t,nid[0])
def math(p,t): p._p.append(parse_xml(f'<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>{t}</m:t></m:r></m:oMath>'))
def opt(p,L,tok,good,wholemark=False,bold=True):
    r=p.add_run(L[0]); r.bold=bold; r2=p.add_run(L[1]+' '); r2.bold=bold
    b=p.add_run(tok[:3]); c=p.add_run(tok[3:])
    if good:
        mark(r)
        if wholemark: mark(r2);mark(b);mark(c)
T=lambda s,q,i,good: f'x{s}q{q}o{i}'+('ok' if good else 'no')+'z'
d.add_paragraph('ĐỀ THỬ'); 
if mode!='hl': d.add_paragraph('Mã đề thi: 000')
if mode=='red': d.sections[0].header.paragraphs[0].text='Mã đề: 000 trang'
d.add_paragraph('PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn. Thí sinh trả lời từ câu 1 đến câu 18.')
auto=nn('decimal','Câu %1.') if mode=='red' else None
for q in range(1,19):
    if q==5: d.add_paragraph('Dùng thông tin sau cho Câu 5, Câu 6: GRPINTRO56'); d.add_paragraph('GRPBODY56')
    if q==9: d.add_paragraph('Sử dụng các dữ kiện sau để trả lời câu 9 đến 11: GRPINTRO911')
    p=d.add_paragraph()
    if auto: setnum(p,auto); p.add_run(f'stemS1Q{q}s')
    else:
        a,b=str(q)[:1],str(q)[1:]; p.add_run('Câu ').bold=True; p.add_run(a).bold=True; p.add_run(b+': ').bold=True; p.add_run(f'stemS1Q{q}s')
    g=(q*7)%4; k=q%7; toks=[T(1,q,i,i==g) for i in range(4)]
    if k==0:
        p=d.add_paragraph()
        for i in range(4):
            if i: p.add_run('\t')
            opt(p,'ABCD'[i]+'.',toks[i],i==g)
    elif k==1:
        for j in (0,2):
            p=d.add_paragraph('\t')
            for i in (j,j+1):
                if i>j: p.add_run('\t\t')
                opt(p,'ABCD'[i]+'.',toks[i],i==g,True)
    elif k==2:
        for i in range(4): opt(d.add_paragraph(),'ABCD'[i]+'.',toks[i],i==g,i%2==0)
    elif k==3:
        t=d.add_table(2,2)
        for i in range(4): opt(t.cell(i//2,i%2).paragraphs[0],'ABCD'[i]+'.',toks[i],i==g)
    elif k==4: # ảnh/đoạn nối tiếp trong từng phương án
        for i in range(4):
            opt(d.add_paragraph(),'ABCD'[i]+'.',toks[i],i==g); d.add_paragraph('ext'+toks[i])
    elif k==5: # phương án đánh số tự động, tô cả nội dung
        n=nn('upperLetter','%1.')
        for i in range(4):
            p=d.add_paragraph(); setnum(p,n); r=p.add_run(toks[i]); 
            if i==g: mark(r)
    else: # cách bằng 1 dấu cách, đơn vị ampe gây nhiễu, có công thức
        p=d.add_paragraph()
        for i in range(4):
            if i: p.add_run(' ')
            opt(p,'ABCD'[i]+'.',toks[i],i==g); p.add_run(' C. ' if False else ' '); math(p,'m'+toks[i]); p.add_run(' A.')
    if q%5==0: d.add_paragraph('Lời giải'); d.add_paragraph('SECRETsol'); d.add_paragraph('Chọn '+'ABCD'[g]+'.')
    if q==8: d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
d.add_paragraph('PHẦN II. Câu trắc nghiệm đúng sai. Thí sinh trả lời từ câu 1 đến câu 4.')
pat=['1010','1111','0001','0110']
for q in range(1,5):
    d.add_paragraph(f'Câu {q}. stemS2Q{q}s')
    n=nn('lowerLetter','%1)') if q==4 else None
    for i in range(4):
        good=pat[q-1][i]=='1'; p=d.add_paragraph(); tok=T(2,q,i,good)
        if n: setnum(p,n); r=p.add_run(tok); good and mark(r)
        else: opt(p,'abcd'[i]+')',tok,good)
d.add_paragraph('PHẦN III. Câu trắc nghiệm trả lời ngắn. Thí sinh trả lời từ câu 1 đến câu 6.')
for q in range(1,7):
    d.add_paragraph(f'Câu {q}. stemS3Q{q}s'); d.add_paragraph(f'Đáp án: {q},5'); 
d.add_paragraph('-----HẾT-----'); d.add_paragraph('Giám thị không giải thích.')
d.add_paragraph('BẢNG ĐÁP ÁN'); t=d.add_table(1,2); t.cell(0,0).text='SECRETkey'
d.save(sys.argv[1])
