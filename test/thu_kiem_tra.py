from tron import *
import docx,tempfile
from docx.shared import RGBColor
d=docx.Document()
def P(t,dung=None):
    p=d.add_paragraph()
    for s in re.split(r'([A-D]\.)',t):
        r=p.add_run(s)
        if re.fullmatch(r'[A-D]\.',s): r.bold=True; r.font.color.rgb=RGBColor(255,0,0) if s[0]==dung else RGBColor(0,0,255)
P('I. TRẮC NGHIỆM');
P('Câu 1. Vận tốc của vật là bao nhiêu?');P('A. 5 m/s\tB. 6 m/s.\tC. 5 m/s.\tD. 8 m/s','B')
P('Câu 2. Gia tốc của vật là bao nhiêu?');P('A. 1\tB. 2\tC. 3','A')
P('Câu 4. Chu kì dao động của vật là?');P('A. 1\tB. 2\tC. 3\tD. 4')
P('Câu 5. Chọn đáp án trống');P('A. 1\tB. \tC. 3\tD. 4','D');P('Câu 6. Chu kì dao động của vật là?');P('A. 1\tB. 2\tC. 3\tD. 4')
P('Câu 7. Chọn phát biểu đúng');P('A. x\tB. y\tC. Cả A và B\tD. z','C')
P('II. TỰ LUẬN');P('Câu 8. Tính lực.')
f=tempfile.mktemp('.docx');d.save(f);x=nap(f);t=T.BaoCao();print(t.replace('\r','\n'))
for a in('Thiếu đáp án: Câu 2.','để trống: Câu 5.','trùng nhau: Câu 1 (A=C)','Chưa đánh dấu đáp án đúng: Câu 4, 6, 8','giống hệt nhau: Câu 4 và 6','sau Câu 2 là Câu 4'): assert a in t,a
assert T.lGiu=='2, 5, 7',T.lGiu
T.TronMotMa('101');o=f+'2.docx';ghi(f,o)
xml=ET.tostring(docx.Document(o).element,encoding='unicode');assert 'FF0000' not in xml and xml.count('0000FF')==23,xml.count('0000FF')
a=Arr();print(T.TachMa('101, 102;103 101  A/1',a),dict(a))
