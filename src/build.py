import re,zipfile,sys,os
from ovba import build
H=os.path.dirname(os.path.abspath(__file__))
def esc(src):
    out=[]
    for ln in src.split('\n'):
        def f(m):
            t=m.group(0)
            return t if t.isascii() else 'U('+''.join(c if c.isascii() else '\\u%04X'%ord(c) for c in t)+')'
        ln=re.sub(r'"(?:[^"]|"")*"',f,ln) if not ln.lstrip().startswith("'") else ln
        assert ln.isascii(),ln
        out.append(ln)
    return '\n'.join(out)
mod=lambda n:'Attribute VB_Name = "%s"\n'%n+esc(open(f'{H}/{n}.bas',encoding='utf8').read())
bas=mod('ChuanHoa'); bas2=mod('TronDe')
cls='''Attribute VB_Name = "XmlNut"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
'''+esc(open(H+'/XmlNut.cls',encoding='utf8').read())
this='''Attribute VB_Name = "ThisDocument"
Attribute VB_Base = "0{00020906-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
'''
X='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; P='http://schemas.openxmlformats.org/package/2006/'
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
ui=X+'''<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"><ribbon><tabs><tab id="tabChuanHoaDe" label="Chuẩn hóa đề">
<group id="grpChuanHoaDe" label="Đề trắc nghiệm"><splitButton id="spChuanHoaDe" size="large">
<button id="btnChuanHoaDe" label="Chuẩn hóa đề Trắc nghiệm" image="icon" onAction="ChuanHoa_LienTuc" screentip="Chuẩn hóa đề trắc nghiệm" supertip="Đánh số Câu 1, 2, 3... tự động từ 1 đến hết và canh đáp án A, B, C, D thẳng cột."/>
<menu id="mnuChuanHoaDe" itemSize="normal"><button id="mnuLienTuc" label="Đánh số từ 1 đến hết đề" onAction="ChuanHoa_LienTuc"/><button id="mnuTheoPhan" label="Đánh số lại từ 1 ở mỗi PHẦN" onAction="ChuanHoa_TheoPhan"/></menu>
</splitButton></group>
<group id="grpKiemTra" label="Kiểm tra"><button id="btnKiemTra" size="large" label="Kiểm tra đề" image="check" onAction="KiemTra_Bam" screentip="Kiểm tra lỗi đề" supertip="Báo câu thiếu đáp án, đáp án trùng nhau, câu trùng nhau, câu chưa đánh dấu đáp án đúng. Không sửa gì trong đề."/></group>
<group id="grpTronDe" label="Trộn đề"><button id="btnTronDe" size="large" label="Trộn đề" image="shuffle" onAction="TronDe_Bam" screentip="Trộn đề" supertip="Tạo mỗi mã đề một file Word và bảng đáp án, nằm cùng thư mục với đề gốc. Định dạng giữ nguyên, đề gốc không bị sửa."/>
<editBox id="edMaDe" label="Mã đề" sizeString="101, 102, 103, 104, 105" getText="Ma_Lay" onChange="Ma_Doi" screentip="Các mã đề, cách nhau bằng dấu phẩy"/><checkBox id="ckDaoY" label="Đảo ý a, b, c, d câu Đúng/Sai" getPressed="DaoY_Lay" onAction="DaoY_Doi"/></group>
<group id="grpCapNhat" label="Phiên bản PHIENBAN"><button id="btnCapNhat" size="large" label="Cập nhật" image="update" onAction="CapNhat_AddIn" screentip="Cập nhật add-in" supertip="Tải bản mới nhất từ mạng. Đang dùng bản PHIENBAN."/></group></tab></tabs></ribbon></customUI>'''.replace('PHIENBAN',open(H+'/phien-ban.txt').read().strip())
def dotm(path,bas=bas,bas2=bas2,body='<w:p/>',main='application/vnd.ms-word.template.macroEnabledTemplate.main+xml'):
    z=zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED)
    z.writestr('[Content_Types].xml',X+f'<Types xmlns="{P}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/word/document.xml" ContentType="{main}"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/></Types>')
    z.writestr('_rels/.rels',X+f'<Relationships xmlns="{P}relationships"><Relationship Id="rId1" Type="{R}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/></Relationships>')
    z.writestr('customUI/customUI14.xml',ui)
    z.writestr('customUI/_rels/customUI14.xml.rels',X+f'<Relationships xmlns="{P}relationships"><Relationship Id="icon" Type="{R}/image" Target="images/icon.png"/><Relationship Id="update" Type="{R}/image" Target="images/update.png"/><Relationship Id="check" Type="{R}/image" Target="images/check.png"/><Relationship Id="shuffle" Type="{R}/image" Target="images/shuffle.png"/></Relationships>')
    for n in('icon','update','check','shuffle'): z.write(f'{H}/{n}.png',f'customUI/images/{n}.png')
    z.writestr('word/document.xml',X+f'<w:document xmlns:w="{W}"><w:body>{body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="851" w:right="851" w:bottom="851" w:left="851" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>')
    z.writestr('word/styles.xml',X+f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>')
    z.writestr('word/_rels/document.xml.rels',X+f'<Relationships xmlns="{P}relationships"><Relationship Id="rId1" Type="{R}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
    z.writestr('word/_rels/vbaProject.bin.rels',X+f'<Relationships xmlns="{P}relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/wordVbaData" Target="vbaData.xml"/></Relationships>')
    z.writestr('word/vbaData.xml',X+'<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"><wne:mcds><wne:mcd wne:macroName="PROJECT.CHUANHOA.CHUANHOADE" wne:name="Project.ChuanHoa.ChuanHoaDe" wne:bEncrypt="00" wne:cmg="56"/></wne:mcds></wne:vbaSuppData>'.replace('PROJECT.','CHUANHOADE.').replace('Project.','ChuanHoaDe.'))
    z.writestr('word/vbaProject.bin',build([('ThisDocument',this,True),('ChuanHoa',bas,False),('TronDe',bas2,False),('XmlNut',cls,'class')]))
    z.close()
if __name__=='__main__':
    dotm(sys.argv[1] if len(sys.argv)>1 else 'ChuanHoaDe.dotm')
