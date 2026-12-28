Option Explicit

' KIEM TRA DE va TRON DE. Doc de duoi dang Flat OPC XML (Document.WordOpenXML), doi cho cac nut XML
' nen dinh dang, cong thuc, hinh, MathType di nguyen theo cau. File dang mo cua nguoi dung khong bi sua.

Private Const NS_W As String = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
Private Const DAU_CAU As Long = &HE002&      ' danh dau tam: cau dang danh so tu dong
Private Const DAU_DA As Long = &HE001&       ' danh dau tam: dap an dang danh so tu dong
Private Const DAU_HET As Long = &HE003&

Private goc As Object, dom As Object, body As Object
Private xmlRieng As Boolean, dauXml As String      ' True: dung XmlNut thay MSXML (tren Mac)
' cau hoi
Private cN As Long
Private cKhoi() As Collection, cDan() As Collection, cGiai() As Collection
Private cSo() As Long, cTuDong() As Boolean, cPhan() As Long, cNhom() As Long, cNhomN() As Long
Private cLoai() As String, cSl() As Long, cDung() As String, cGiu() As Boolean
' phan
Private pN As Long, pTen() As String, pDau() As Collection
' dap an k cua cau i: doan chua no, cac nut nhan, cac nut noi dung, doan noi tiep
Private sP() As Object, sNhan() As Collection, sND() As Collection, sNoi() As Collection, sSau() As Object
Private truoc As Collection, sauHet As Collection
Private dauHieu As String
' loi
Private lThieu As String, lTrong As String, lTrung As String, lChua As String, lNhieu As String, lCauTrung As String, lSo As String, lGiu As String
' ribbon
Private oMa As String, oDaoY As Boolean, daNap As Boolean

' ========== Ribbon ==========
Private Sub NapMacDinh()
    If daNap Then Exit Sub
    oMa = "101, 102, 103, 104"
    oDaoY = True
    daNap = True
End Sub

Public Sub Ma_Lay(control As Object, ByRef giaTri As Variant)
    NapMacDinh
    giaTri = oMa
End Sub

Public Sub Ma_Doi(control As Object, chu As String)
    NapMacDinh
    oMa = chu
End Sub

Public Sub DaoY_Lay(control As Object, ByRef giaTri As Variant)
    NapMacDinh
    giaTri = oDaoY
End Sub

Public Sub DaoY_Doi(control As Object, bat As Boolean)
    NapMacDinh
    oDaoY = bat
End Sub

Public Sub KiemTra_Bam(control As Object)
    Dim tam As Document, r1 As Range, r2 As Range, x As String
    If Not CoDe() Then Exit Sub
    On Error GoTo Hong
    Application.ScreenUpdating = False
    Application.StatusBar = "Đang kiểm tra đề..."
    Set tam = Documents.Add(, , , False)
    Set r1 = tam.Content
    Set r2 = goc.Content
    r1.FormattedText = r2.FormattedText      ' phai khai bao kieu Range, neu khong VBA chi chep chu
    x = LayXml(tam)
    tam.Close False
    Set tam = Nothing
    DocXml x
    TimLoi
    x = BaoCao()
    Dep
    Bao x, 64
    Exit Sub
Don:
    On Error Resume Next
    If Not tam Is Nothing Then tam.Close False
    Dep
    Bao x, 16
    Exit Sub
Hong:
    x = "Có lỗi khi kiểm tra: " & Err.Description & " (" & Err.Number & "). Đề của thầy không bị thay đổi."
    Resume Don
End Sub

Private Function CoDe() As Boolean
    If Documents.Count = 0 Then
        Bao "Hãy mở file đề trước.", 48
        Exit Function
    End If
    Set goc = ActiveDocument
    CoDe = True
End Function

Private Sub Dep()
    On Error Resume Next
    Application.ScreenUpdating = True
    Application.StatusBar = ""
    If xmlRieng And Not dom Is Nothing Then dom.Huy
    Set dom = Nothing
    Set body = Nothing
    Set goc = Nothing
End Sub

Public Sub TronDe_Bam(control As Object)
    Dim ma() As String, nMa As Long, i As Long, x As String, tam As Object, f As String
    Dim ten As String, bang() As String, kq As String, loi As String
    NapMacDinh
    If Not CoDe() Then Exit Sub
    nMa = TachMa(oMa, ma)
    If nMa = 0 Then
        Bao "Hãy gõ các mã đề vào ô Mã đề, cách nhau bằng dấu phẩy. Ví dụ: 101, 102, 103, 104.", 48
        Exit Sub
    End If
    If goc.Path = "" Then
        Bao "Hãy lưu đề thành file trước, rồi bấm Trộn đề. Các mã đề sẽ nằm cùng thư mục với file đó.", 48
        Exit Sub
    End If
    If Not goc.Saved Then
        If HoiCoKhong("Đề có thay đổi chưa lưu. Lưu lại rồi trộn?") = False Then Exit Sub
        goc.Save
    End If
    On Error GoTo Hong
    Application.ScreenUpdating = False
    Application.StatusBar = "Đang đọc đề..."
    Set tam = Documents.Add(goc.FullName, False, 0, False)
    tam.AttachedTemplate = ""
    x = LayXml(tam)
    tam.Close False
    Set tam = Nothing

    DocXml x
    If cN = 0 Then
        Dep
        Bao "Không tìm thấy câu hỏi nào. Mỗi câu cần bắt đầu bằng ""Câu 1."" hoặc ""Câu 1:"" ở đầu dòng.", 48
        Exit Sub
    End If
    TimLoi
    ten = TenKhongTrung(ma, nMa)
    #If Mac Then
        ' xin quyen ghi vao thu muc cua de mot lan, thay vi Word hoi tung file
        If LCase(Left(goc.Path, 4)) <> "http" Then
            If Not GrantAccessToMultipleFiles(Array(goc.Path)) Then Err.Raise 1003, , "Word chưa được phép ghi vào thư mục chứa đề"
        End If
    #End If
    f = TepTam()
    Randomize
    ReDim bang(1 To nMa)
    For i = 1 To nMa
        Application.StatusBar = "Đang tạo mã đề " & ma(i) & "..."
        If i > 1 Then DocXml x
        bang(i) = TronMotMa(ma(i))
        LuuXml f
        Set tam = Documents.Open(f, False, False, False, , , , , , , , False)
        tam.SaveAs2 ten & " - Mã " & ma(i) & ".docx", 16
        tam.Close False
        Set tam = Nothing
        XoaTep f
        DoEvents
    Next i
    Application.StatusBar = "Đang tạo bảng đáp án..."
    LuuBangDapAn bang, ma, nMa, ten & " - Đáp án.docx"
    kq = "Đã tạo " & nMa & " mã đề (" & cN & " câu) và bảng đáp án, nằm cùng thư mục với đề gốc:" & vbCr & TenFile(ten) & " - Mã " & ma(1) & ".docx..."
    If lGiu <> "" Then kq = kq & vbCr & vbCr & "Giữ nguyên thứ tự đáp án (kiểu ""cả A và B"", hoặc thiếu đáp án): Câu " & lGiu & "."
    If lChua <> "" Then kq = kq & vbCr & vbCr & "Chưa có đáp án đúng, để trống trong bảng đáp án: Câu " & lChua & "."
    If lNhieu <> "" Then kq = kq & vbCr & vbCr & "Có nhiều đáp án cùng được đánh dấu: Câu " & lNhieu & "."
    kq = kq & vbCr & vbCr & "Dấu đáp án đúng và lời giải đã được bỏ khỏi các mã đề."
    Dep
    Bao kq, 64
    Exit Sub
Don:
    On Error Resume Next
    If Not tam Is Nothing Then tam.Close False
    If f <> "" Then XoaTep f
    Dep
    Bao loi, 16
    Exit Sub
Hong:
    loi = "Có lỗi khi trộn đề: " & Err.Description & " (" & Err.Number & "). Đề gốc không bị thay đổi."
    Resume Don
End Sub

' "101, 102; 103" -> mang ma, bo ma trung va ky tu khong dat ten file duoc
Private Function TachMa(ByVal s As String, ma() As String) As Long
    Dim i As Long, j As Long, c As String, t As String, n As Long, trung As Boolean
    ReDim ma(1 To 50)
    s = s & ","
    For i = 1 To Len(s)
        c = Mid(s, i, 1)
        If c = "," Or c = ";" Or c = " " Or c = vbTab Then
            If t <> "" And n < 50 Then
                trung = False
                For j = 1 To n
                    If ma(j) = t Then trung = True
                Next j
                If Not trung Then
                    n = n + 1
                    ma(n) = t
                End If
            End If
            t = ""
        ElseIf InStr("\/:*?""<>|", c) = 0 Then
            t = t & c
        End If
    Next i
    TachMa = n
End Function

Private Function TenKhongTrung(ma() As String, ByVal nMa As Long) As String
    Dim g As String, t As String, i As Long, lan As Long, co As Boolean, fso As Object
    g = goc.FullName
    i = InStrRev(g, ".")
    If i > Len(g) - 6 And i > 0 Then g = Left(g, i - 1)
    co = (LCase(Left(g, 4)) = "http")       ' file tren OneDrive, may Mac: khong hoi duoc file da co chua
    #If Mac Then
        co = True
    #End If
    If co Then
        TenKhongTrung = g & " - " & Format(Now, "yyyymmdd-hhnnss")
        Exit Function
    End If
    Set fso = CreateObject("Scripting.FileSystemObject")
    lan = 1
    Do
        t = g
        If lan > 1 Then t = g & " - lần " & lan
        co = fso.FileExists(t & " - Đáp án.docx")
        For i = 1 To nMa
            If fso.FileExists(t & " - Mã " & ma(i) & ".docx") Then co = True
        Next i
        lan = lan + 1
    Loop While co
    TenKhongTrung = t
End Function

Private Function TenFile(ByVal s As String) As String
    Dim i As Long
    i = InStrRev(s, "\")
    If InStrRev(s, "/") > i Then i = InStrRev(s, "/")
    TenFile = Mid(s, i + 1)
End Function

' Ban sao tam -> XML. So tu dong khong nam trong chu nen ghi them dau hieu o dau doan.
Private Function LayXml(ByVal tam As Object) As String
    Dim lp As Object, r() As Object, nh() As String, n As Long, i As Long, m As Long, s As String, k As Long, f As Object
    tam.TrackRevisions = False
    If tam.Revisions.Count > 0 Then tam.AcceptAllRevisions
    For i = tam.Fields.Count To 1 Step -1
        Set f = tam.Fields(i)
        If f.Type = 12 Then f.Unlink        ' SEQ
    Next i
    m = tam.ListParagraphs.Count
    If m > 0 Then
        ReDim r(1 To m)
        ReDim nh(1 To m)
        For Each lp In tam.ListParagraphs
            s = lp.Range.ListFormat.ListString
            k = SoDapAn(s)
            If k = 0 Then k = -SoY(s)
            If n < m Then
                If k <> 0 Then
                    n = n + 1
                    Set r(n) = lp.Range
                    If k > 0 Then nh(n) = ChrW(DAU_DA) & Chr(64 + k) Else nh(n) = ChrW(DAU_DA) & Chr(96 - k)
                ElseIf NhanCau(s, DemDau(s)) > 0 Then
                    n = n + 1
                    Set r(n) = lp.Range
                    nh(n) = ChrW(DAU_CAU) & SoTrong(s) & ChrW(DAU_HET)
                End If
            End If
        Next lp
        For i = 1 To n
            ChenDauDoan tam, r(i).Start, nh(i)
        Next i
    End If
    #If Mac Then
        On Error Resume Next
        LayXml = tam.WordOpenXML
        On Error GoTo 0
        If InStr(LayXml, "<w:body") = 0 Then        ' Word cho Mac khong tra XML: luu ra file roi doc lai
            s = TepTam()
            tam.SaveAs2 s, 19
            LayXml = DocTep(s)
            XoaTep s
        End If
    #Else
        LayXml = tam.WordOpenXML
    #End If
End Function

' Kill cua Windows khong hieu duong dan co dau tieng Viet nen dung FileSystemObject
Private Sub XoaTep(ByVal f As String)
    #If Mac Then
        Kill f
    #Else
        CreateObject("Scripting.FileSystemObject").DeleteFile f
    #End If
End Sub

Private Function TepTam() As String
    Dim d As String, i As Long
    #If Mac Then
        d = ThisDocument.FullName          ' vung chung cua Office, Word duoc ghi ma khong phai hoi
        i = InStr(d, "UBF8T346G9.Office")
        If i > 0 Then d = Left(d, i + 16) Else d = Environ("HOME")
        d = d & "/"
    #Else
        d = CreateObject("Scripting.FileSystemObject").GetSpecialFolder(2).Path & "\"
    #End If
    Randomize
    TepTam = d & "ChuanHoaDe_" & Format(Now, "hhnnss") & Int(Rnd() * 100000) & ".xml"
End Function

Private Sub LuuXml(ByVal f As String)
    If xmlRieng Then
        GhiTep f, dauXml & dom.Xuat()
    Else
        dom.Save f
    End If
End Sub

' Ghi / doc file UTF-8
Private Sub GhiTep(ByVal f As String, ByVal s As String)
    Dim b() As Byte, i As Long, n As Long, c As Long, d As Long, so As Integer
    ReDim b(0 To 3 * Len(s))
    i = 1
    Do While i <= Len(s)
        c = AscW(Mid(s, i, 1))
        If c < 0 Then c = c + 65536
        If c >= 55296 And c < 56320 And i < Len(s) Then
            d = AscW(Mid(s, i + 1, 1))
            If d < 0 Then d = d + 65536
            c = 65536 + (c - 55296) * 1024 + (d - 56320)
            i = i + 1
        End If
        If c < 128 Then
            b(n) = c
            n = n + 1
        ElseIf c < 2048 Then
            b(n) = 192 + c \ 64
            b(n + 1) = 128 + (c Mod 64)
            n = n + 2
        ElseIf c < 65536 Then
            b(n) = 224 + c \ 4096
            b(n + 1) = 128 + ((c \ 64) Mod 64)
            b(n + 2) = 128 + (c Mod 64)
            n = n + 3
        Else
            b(n) = 240 + c \ 262144
            b(n + 1) = 128 + ((c \ 4096) Mod 64)
            b(n + 2) = 128 + ((c \ 64) Mod 64)
            b(n + 3) = 128 + (c Mod 64)
            n = n + 4
        End If
        i = i + 1
    Loop
    ReDim Preserve b(0 To n - 1)
    so = FreeFile
    Open f For Binary Access Write As #so
    Put #so, , b
    Close #so
End Sub

Private Function DocTep(ByVal f As String) As String
    Dim b() As Byte, s As String, i As Long, n As Long, k As Long, c As Long, so As Integer
    so = FreeFile
    Open f For Binary Access Read As #so
    ReDim b(0 To LOF(so) - 1)
    Get #so, , b
    Close #so
    n = UBound(b)
    s = Space(n + 1)
    If n > 2 Then
        If b(0) = 239 And b(1) = 187 Then i = 3
    End If
    Do While i <= n
        c = b(i)
        If c < 128 Then
            i = i + 1
        ElseIf c < 224 Then
            c = (c - 192) * 64 + (b(i + 1) - 128)
            i = i + 2
        ElseIf c < 240 Then
            c = (c - 224) * 4096& + (b(i + 1) - 128) * 64& + (b(i + 2) - 128)
            i = i + 3
        Else
            c = (c - 240) * 262144 + (b(i + 1) - 128) * 4096& + (b(i + 2) - 128) * 64& + (b(i + 3) - 128) - 65536
            k = k + 1
            Mid(s, k, 1) = ChrW(55296 + c \ 1024)
            c = 56320 + (c Mod 1024)
            i = i + 4
        End If
        k = k + 1
        Mid(s, k, 1) = ChrW(c)
    Loop
    DocTep = Left(s, k)
End Function

Private Sub ChenDauDoan(d As Object, ByVal ps As Long, ByVal s As String)
    If d.Range(ps, ps + 1).OMaths.Count > 0 Then
        d.Range(ps, ps).Paragraphs(1).Range.InsertParagraphBefore
        d.Range(ps, ps).InsertBefore s
        d.Range(ps + Len(s), ps + Len(s) + 1).Delete
    Else
        d.Range(ps, ps).InsertBefore s
    End If
End Sub

Private Function SoTrong(ByVal s As String) As Long
    Dim i As Long, c As String, t As String
    For i = 1 To Len(s)
        c = Mid(s, i, 1)
        If c >= "0" And c <= "9" Then
            t = t & c
        ElseIf t <> "" Then
            Exit For
        End If
    Next i
    If t <> "" And Len(t) < 6 Then SoTrong = CLng(t)
End Function

' ========== XML co ban ==========
Private Sub TaiXml(ByVal x As String)
    Dim i As Long
    If xmlRieng Then
        If Not dom Is Nothing Then dom.Huy
        i = InStr(x, "<pkg:package")
        If i = 0 Then Err.Raise 1001, , "Không đọc được nội dung đề."
        dauXml = Left(x, i - 1)
        Set dom = New XmlNut
        dom.Nap "#document", "", Mid(x, i)
    Else
        Set dom = CreateObject("MSXML2.DOMDocument.6.0")
        dom.async = False
        dom.validateOnParse = False
        dom.preserveWhiteSpace = True
        dom.setProperty "SelectionNamespaces", "xmlns:w='" & NS_W & "'"
        If Not dom.loadXML(x) Then Err.Raise 1001, , "Không đọc được nội dung đề: " & dom.parseError.reason
    End If
End Sub

' Moi nut con chau co ten trong ds, vi du "w:p,w:br"
Private Function TimNut(n As Object, ByVal ds As String) As Collection
    Dim x As Object, kq As Collection
    Set kq = New Collection
    If xmlRieng Then
        n.Tim ds, kq
    Else
        For Each x In n.selectNodes(".//" & Replace(ds, ",", " | .//"))
            kq.Add x
        Next x
    End If
    Set TimNut = kq
End Function

Private Function TaoNut(ByVal t As String) As Object
    Dim n As XmlNut
    If xmlRieng Then
        Set n = New XmlNut
        n.Nap t, "", ""
        Set TaoNut = n
    ElseIf t = "#comment" Then
        Set TaoNut = dom.createComment("m")
    Else
        Set TaoNut = dom.createNode(1, t, NS_W)
    End If
End Function

Private Function Con(n As Object, ByVal t As String) As Object
    Dim c As Object
    Set Con = Nothing
    If n Is Nothing Then Exit Function
    For Each c In n.childNodes
        If c.nodeName = t Then
            Set Con = c
            Exit Function
        End If
    Next c
End Function

Private Function ThuocTinh(n As Object, ByVal t As String) As String
    If n Is Nothing Then Exit Function
    ThuocTinh = "" & n.getAttribute(t)
End Function

Private Sub Bo(n As Object)
    If Not n Is Nothing Then n.parentNode.removeChild n
End Sub

Private Sub ChenTruoc(cha As Object, n As Object, moc As Object)
    If moc Is Nothing Then
        cha.appendChild n
    Else
        cha.insertBefore n, moc
    End If
End Sub

' Chu ma mot nut con cua run dong gop
Private Function ChuTrongRun(c As Object) As String
    Select Case c.nodeName
        Case "w:t": ChuTrongRun = c.Text
        Case "w:rPr", "w:lastRenderedPageBreak", "w:commentReference", "w:annotationRef": ChuTrongRun = ""
        Case "w:tab", "w:ptab": ChuTrongRun = vbTab
        Case "w:br", "w:cr": ChuTrongRun = Chr(11)
        Case "w:noBreakHyphen", "w:softHyphen": ChuTrongRun = "-"
        Case "#text": ChuTrongRun = ""
        Case Else: ChuTrongRun = ChrW(&HFFFC&)
    End Select
End Function

' Chu cua mot nut con truc tiep cua doan
Private Function ChuNut(n As Object) As String
    Dim c As Object, t As String
    Select Case n.nodeName
        Case "w:r"
            For Each c In n.childNodes
                t = t & ChuTrongRun(c)
            Next c
        Case "m:oMath", "m:oMathPara", "w:hyperlink", "w:fldSimple", "w:sdt"
            t = ChrW(&HFFFC&)
    End Select
    ChuNut = t
End Function

Private Function VanBan(p As Object) As String
    Dim c As Object, t As String
    For Each c In p.childNodes
        t = t & ChuNut(c)
    Next c
    VanBan = t
End Function

' Nut bat dau dung tai ky tu thu pos (tu 0) cua doan, tach run neu can; Nothing neu o cuoi doan
Private Function CatTai(p As Object, ByVal pos As Long) As Object
    Dim c As Object, n As Long, L As Long
    Set CatTai = Nothing
    For Each c In p.childNodes
        L = Len(ChuNut(c))
        If L > 0 Then
            If n = pos Then
                Set CatTai = c
                Exit Function
            End If
            If n + L > pos Then
                Set CatTai = TachRun(c, pos - n)
                Exit Function
            End If
            n = n + L
        End If
    Next c
End Function

Private Function TachRun(r As Object, ByVal pos As Long) As Object
    Dim m As Object, c As Object, x As Object, ds As Collection, n As Long, L As Long, t As String, i As Long
    Set m = r.cloneNode(False)
    Set x = Con(r, "w:rPr")
    If Not x Is Nothing Then m.appendChild x.cloneNode(True)
    Set ds = New Collection
    For Each c In r.childNodes
        ds.Add c
    Next c
    For i = 1 To ds.Count
        Set c = ds(i)
        If c.nodeName <> "w:rPr" Then
            t = ChuTrongRun(c)
            L = Len(t)
            If n >= pos Then
                m.appendChild c
            ElseIf n + L > pos Then
                Set x = c.cloneNode(True)
                DatChu x, Mid(t, pos - n + 1)
                m.appendChild x
                DatChu c, Left(t, pos - n)
            End If
            n = n + L
        End If
    Next i
    ChenTruoc r.parentNode, m, r.nextSibling
    Set TachRun = m
End Function

Private Sub DatChu(t As Object, ByVal s As String)
    t.Text = s
    t.setAttribute "xml:space", "preserve"
End Sub

' Thay ky tu [a, b) cua doan bang s, giu dinh dang cua ky tu dau
Private Sub ThayChu(p As Object, ByVal a As Long, ByVal b As Long, ByVal s As String)
    Dim n As Object, k As Object, t As Object, r As Object, dau As Boolean, con1 As Long, L As Long
    Set n = CatTai(p, b)
    Set n = CatTai(p, a)
    dau = True
    con1 = b - a
    Do While con1 > 0
        If n Is Nothing Then Exit Do
        Set k = n.nextSibling
        L = Len(ChuNut(n))
        If L > 0 Then
            If dau And s <> "" And n.nodeName = "w:r" Then
                Set r = n.cloneNode(False)
                If Not Con(n, "w:rPr") Is Nothing Then r.appendChild Con(n, "w:rPr").cloneNode(True)
                Set t = TaoNut("w:t")
                DatChu t, s
                r.appendChild t
                p.insertBefore r, n
                dau = False
            End If
            p.removeChild n
            con1 = con1 - L
        End If
        Set n = k
    Loop
End Sub

' Gom cac nut lien tiep tu n cho du dai ky tu
Private Function Gom(n As Object, ByVal dai As Long) As Collection
    Dim x As Object, kq As Collection
    Set kq = New Collection
    Set x = n
    Do While dai > 0
        If x Is Nothing Then Exit Do
        kq.Add x
        dai = dai - Len(ChuNut(x))
        Set x = x.nextSibling
    Loop
    Set Gom = kq
End Function

' ========== Doc cau truc de ==========
Private Sub DocXml(ByVal x As String)
    Dim n As Object, ds As Collection, i As Long, c As Object
    #If Mac Then
        xmlRieng = True
    #End If
    TaiXml x
    Set ds = TimNut(dom, "w:body")
    Set body = ds(1)
    ' bo cac nut chi co ich khi soan thao, chung lam vo cac run
    For Each n In TimNut(body, "w:commentReference")
        Bo n.parentNode
    Next n
    For Each n In TimNut(body, "w:proofErr,w:bookmarkStart,w:bookmarkEnd,w:lastRenderedPageBreak,w:commentRangeStart,w:commentRangeEnd")
        Bo n
    Next n
    Set ds = TimNut(body, "w:smartTag")
    For i = ds.Count To 1 Step -1
        Set n = ds(i)
        Do While Not n.firstChild Is Nothing
            Set c = n.firstChild
            If c.nodeName = "w:smartTagPr" Then
                n.removeChild c
            Else
                n.parentNode.insertBefore c, n
            End If
        Loop
        Bo n
    Next i
    ChiaKhoi
    For i = 1 To cN
        NhomDan i
    Next i
    For i = 1 To cN
        TachGiai i
        TimDapAn i
    Next i
    TimDung
End Sub

Private Sub ThemCau()
    cN = cN + 1
    ReDim Preserve cKhoi(1 To cN)
    ReDim Preserve cDan(1 To cN)
    ReDim Preserve cGiai(1 To cN)
    ReDim Preserve cSo(1 To cN)
    ReDim Preserve cTuDong(1 To cN)
    ReDim Preserve cPhan(1 To cN)
    ReDim Preserve cNhom(1 To cN)
    ReDim Preserve cNhomN(1 To cN)
    ReDim Preserve cLoai(1 To cN)
    ReDim Preserve cSl(1 To cN)
    ReDim Preserve cDung(1 To cN)
    ReDim Preserve cGiu(1 To cN)
    If cN = 1 Then
        ReDim sP(1 To 4, 1 To cN)
        ReDim sNhan(1 To 4, 1 To cN)
        ReDim sND(1 To 4, 1 To cN)
        ReDim sNoi(1 To 4, 1 To cN)
        ReDim sSau(1 To 4, 1 To cN)
    Else
        ReDim Preserve sP(1 To 4, 1 To cN)
        ReDim Preserve sNhan(1 To 4, 1 To cN)
        ReDim Preserve sND(1 To 4, 1 To cN)
        ReDim Preserve sNoi(1 To 4, 1 To cN)
        ReDim Preserve sSau(1 To 4, 1 To cN)
    End If
    Set cKhoi(cN) = New Collection
    Set cDan(cN) = New Collection
    Set cGiai(cN) = New Collection
    cPhan(cN) = pN
    cNhom(cN) = cN
    cNhomN(cN) = 0
    cLoai(cN) = ""
    cSl(cN) = 0
    cDung(cN) = ""
    cGiu(cN) = False
End Sub

Private Sub ThemPhan(ByVal t As String)
    pN = pN + 1
    ReDim Preserve pTen(1 To pN)
    ReDim Preserve pDau(1 To pN)
    pTen(pN) = t
    Set pDau(pN) = New Collection
End Sub

Private Sub ChiaKhoi()
    Dim ds As Collection, b As Object, t As String, i As Long, coCau As Boolean, het As Boolean, bo1 As Boolean, k As Long
    cN = 0
    pN = 0
    Set truoc = New Collection
    Set sauHet = New Collection
    Set ds = New Collection
    For Each b In body.childNodes
        If b.nodeType = 1 And b.nodeName <> "w:sectPr" Then ds.Add b
    Next b
    For i = 1 To ds.Count
        Set b = ds(i)
        t = ""
        If b.nodeName = "w:p" Then t = VanBan(b)
        If het Then
            If Not bo1 Then bo1 = LaDapAnCuoi(t) Or CauDau(t, k) > 0
            If bo1 Then
                If TimNut(b, "w:sectPr").Count = 0 Then Bo b     ' dap an, loi giai sau dong HET
            Else
                sauHet.Add b
            End If
        ElseIf cN > 0 And LaHet(t) Then
            het = True
            sauHet.Add b
        ElseIf cN > 0 And LaDapAnCuoi(t) And HetCau(ds, i) Then
            het = True
            bo1 = True
            If TimNut(b, "w:sectPr").Count = 0 Then Bo b
        ElseIf LaPhan(t) Then
            ThemPhan t
            coCau = False
            pDau(pN).Add b
        ElseIf CauDau(t, k) > 0 Then
            If pN = 0 Then ThemPhan ""
            ThemCau
            cSo(cN) = k
            cTuDong(cN) = (InStr(t, ChrW(DAU_CAU)) > 0)
            If cTuDong(cN) Then ThayChu b, InStr(t, ChrW(DAU_CAU)) - 1, InStr(t, ChrW(DAU_HET)), ""
            cKhoi(cN).Add b
            coCau = True
        ElseIf coCau Then
            cKhoi(cN).Add b
        ElseIf pN > 0 Then
            pDau(pN).Add b
        Else
            truoc.Add b
        End If
    Next i
End Sub

' Tu khoi i tro di khong con cau hoi moi (chi con loi giai danh so lai tu dau)
Private Function HetCau(ds As Collection, ByVal i As Long) As Boolean
    Dim j As Long, t As String, k As Long
    HetCau = True
    If cN = 0 Then Exit Function
    For j = i + 1 To ds.Count
        If ds(j).nodeName = "w:p" Then
            t = VanBan(ds(j))
            If LaPhan(t) Then HetCau = False
            If CauDau(t, k) > 0 Then
                If k > cSo(cN) Then HetCau = False
                Exit Function
            End If
            If Not HetCau Then Exit Function
        End If
    Next j
End Function

' Tra ve vi tri het nhan cau (0 neu khong phai cau hoi), so = so cau
Private Function CauDau(ByVal t As String, ByRef so As Long) As Long
    Dim a As Long
    a = DemDau(t)
    If Mid(t, a + 1, 1) = ChrW(DAU_CAU) Then
        CauDau = InStr(t, ChrW(DAU_HET))
    Else
        CauDau = NhanCau(t, a)
    End If
    If CauDau > 0 Then so = SoTrong(Mid(t, a + 1))
End Function

' "BANG DAP AN", "HUONG DAN GIAI"... viet hoa, dung rieng mot dong o cuoi de
Private Function LaDapAnCuoi(ByVal t As String) As Boolean
    t = Trim(Mid(t, DemDau(t) + 1))
    If t = "" Or Len(t) > 60 Or UCase(t) <> t Then Exit Function
    LaDapAnCuoi = (Left(t, 11) = "BẢNG ĐÁP ÁN" Or t = "ĐÁP ÁN" Or Left(t, 9) = "HƯỚNG DẪN" Or t = "LỜI GIẢI" Or Left(t, 17) = "LỜI GIẢI CHI TIẾT" Or Left(t, 15) = "ĐÁP ÁN CHI TIẾT" Or Left(t, 10) = "ĐÁP ÁN MÃ ")
End Function

' "Dung thong tin sau cho cau 3 va cau 4" -> 3, 4
Private Function KhoangCau(ByVal t As String, ByRef a As Long, ByRef b As Long, ByRef pa As Long, ByRef pb As Long) As Boolean
    Dim s As String, i As Long, j As Long, k As Long, n As Long
    s = LCase(t)
    If InStr(s, "thí sinh") > 0 Then Exit Function
    i = InStr(s, "câu ")
    Do While i > 0
        j = i + 4
        n = SoTai(s, j)
        If n > 0 Then
            k = j + n
            Do While Mid(s, k, 1) = " "
                k = k + 1
            Loop
            If NoiSo(s, k) Then
                Do While Mid(s, k, 1) = " "
                    k = k + 1
                Loop
                If Mid(s, k, 4) = "câu " Then k = k + 4
                If SoTai(s, k) > 0 Then
                    a = CLng(Mid(s, j, n))
                    b = CLng(Mid(s, k, SoTai(s, k)))
                    pa = j
                    pb = k
                    KhoangCau = (b > a)
                    Exit Function
                End If
            End If
        End If
        i = InStr(i + 4, s, "câu ")
    Loop
End Function

Private Function SoTai(ByVal s As String, ByVal i As Long) As Long
    Dim n As Long
    Do While Mid(s, i + n, 1) >= "0" And Mid(s, i + n, 1) <= "9" And n < 4
        n = n + 1
    Loop
    SoTai = n
End Function

Private Function NoiSo(ByVal s As String, ByRef k As Long) As Boolean
    Dim n As Long
    If Mid(s, k, 2) = "và" Then
        n = 2
    ElseIf Mid(s, k, 3) = "đến" Or Mid(s, k, 3) = "tới" Then
        n = 3
    ElseIf Mid(s, k, 1) = "," Or Mid(s, k, 1) = "-" Or Mid(s, k, 1) = "&" Or Mid(s, k, 1) = ChrW(8211) Then
        n = 1
    End If
    k = k + n
    NoiSo = (n > 0)
End Function

' Phan dan chung nam cuoi cau truoc hoac dau phan -> gan vao cau i, cac cau dung chung di theo nhom
Private Sub NhomDan(ByVal i As Long)
    Dim ds As Collection, j As Long, m As Long, a As Long, b As Long, x As Long, y As Long, tu As Long
    If i > 1 Then
        If cPhan(i - 1) = cPhan(i) Then Set ds = cKhoi(i - 1)
    End If
    If ds Is Nothing Then Set ds = pDau(cPhan(i))
    tu = 1
    If i > 1 Then
        If cPhan(i - 1) = cPhan(i) Then tu = 2
    End If
    For j = tu To ds.Count
        If ds(j).nodeName = "w:p" Then
            If Not LaPhan(VanBan(ds(j))) Then
                If KhoangCau(VanBan(ds(j)), a, b, x, y) Then
                    If a = cSo(i) Then
                        m = j
                        Exit For
                    End If
                End If
            End If
        End If
    Next j
    If m = 0 Then Exit Sub
    Do While ds.Count >= m
        cDan(i).Add ds(m)
        ds.Remove m
    Loop
    cNhomN(i) = b - a + 1
    For j = i + 1 To i + b - a
        If j <= cN Then
            If cPhan(j) = cPhan(i) Then cNhom(j) = i
        End If
    Next j
End Sub

Private Sub TachGiai(ByVal i As Long)
    Dim j As Long
    For j = 2 To cKhoi(i).Count
        If cKhoi(i)(j).nodeName = "w:p" Then
            If LaLoiGiai(VanBan(cKhoi(i)(j))) Then
                Do While cKhoi(i).Count >= j
                    cGiai(i).Add cKhoi(i)(j)
                    cKhoi(i).Remove j
                Loop
                Exit Sub
            End If
        End If
    Next j
End Sub

Private Function LaLoiGiai(ByVal t As String) As Boolean
    Dim s As String, k As String, i As Long
    s = LCase(Mid(t, DemDau(t) + 1))
    If Left(s, 8) = "lời giải" Or Left(s, 9) = "hướng dẫn" Or Left(s, 13) = "giải chi tiết" Or Left(s, 3) = "hdg" Or Left(s, 5) = "giải:" Or Trim(s) = "giải" Then
        LaLoiGiai = True
        Exit Function
    End If
    k = SauKhoa(t)
    For i = 1 To Len(k)          ' "Dap an: ......" la cho trong cho hoc sinh dien
        If InStr(" .…_:" & vbTab & ChrW(160), Mid(k, i, 1)) = 0 Then
            LaLoiGiai = True
            Exit Function
        End If
    Next i
End Function

' "Dap an: B" / "Chon B" -> "B"
Private Function SauKhoa(ByVal t As String) As String
    Dim s As String, l As String
    s = Mid(t, DemDau(t) + 1)
    l = LCase(s)
    If Left(l, 6) = "đáp án" Or Left(l, 6) = "đáp số" Then
        s = Mid(s, 7)
    ElseIf Left(l, 5) = "chọn " Then
        s = Mid(s, 6)
        If LCase(Left(s, 7)) = "đáp án " Then s = Mid(s, 8)
        If ChuCaiDapAn(s) = 0 Then s = ""
        SauKhoa = s
        Exit Function
    Else
        Exit Function
    End If
    If LCase(Left(s, 5)) = " đúng" Then s = Mid(s, 6)
    If LCase(Left(s, 3)) = " là" Then s = Mid(s, 4)
    Do While s <> "" And InStr(" .:" & vbTab & ChrW(160), Left(s & "x", 1)) > 0
        s = Mid(s, 2)
    Loop
    SauKhoa = s
End Function

Private Function ChuCaiDapAn(ByVal s As String) As Long
    Dim k As Long, c As String
    If s = "" Then Exit Function
    k = AscW(s) - 64
    If k < 1 Or k > 4 Then Exit Function
    c = Mid(s, 2, 1)
    If c >= "0" And c <= "9" And c <> "" Then Exit Function
    If LCase(c) <> UCase(c) Then Exit Function
    ChuCaiDapAn = k
End Function

' ---------- Dap an trong mot cau ----------
Private Function SoY(ByVal t As String) As Long
    Dim i As Long, k As Long
    i = DemDau(t) + 1
    If Len(t) < i + 1 Then Exit Function
    k = AscW(Mid(t, i, 1)) - 96
    If k < 1 Or k > 4 Then Exit Function
    If InStr(").", Mid(t, i + 1, 1)) > 0 Then SoY = k
End Function

' Nhan o dau doan: tra ve thu tu (0 khong co), dai = so ky tu cua nhan
Private Function NhanDau(ByVal t As String, ByVal hoa As Boolean, ByRef dai As Long) As Long
    Dim i As Long, k As Long
    i = DemDau(t) + 1
    dai = 2
    If Mid(t, i, 1) = ChrW(DAU_DA) Then
        k = AscW(Mid(t, i + 1, 1)) - IIf(hoa, 64, 96)
        If k >= 1 And k <= 4 Then NhanDau = k
    ElseIf hoa Then
        NhanDau = SoDapAn(t)
    Else
        NhanDau = SoY(t)
    End If
End Function

Private Function TrongHopChu(p As Object) As Boolean
    Dim n As Object
    Set n = p.parentNode
    Do While Not n Is Nothing
        If n.nodeName = "w:body" Then Exit Do
        If n.nodeName = "w:txbxContent" Then TrongHopChu = True
        Set n = n.parentNode
    Loop
End Function

Private Sub TimDapAn(ByVal i As Long)
    Dim ps As Collection, j As Long, p As Object, vK As Collection      ' vK: doan thu may trong cau -> khoi thu may
    Set ps = New Collection
    Set vK = New Collection
    For j = 1 To cKhoi(i).Count
        If cKhoi(i)(j).nodeName = "w:p" Then
            ps.Add cKhoi(i)(j)
            vK.Add j
        ElseIf cKhoi(i)(j).nodeName = "w:tbl" Then      ' dap an nam trong bang van dao duoc giua cac o
            For Each p In TimNut(cKhoi(i)(j), "w:p")
                If Not TrongHopChu(p) Then
                    ps.Add p
                    vK.Add j
                End If
            Next p
        End If
    Next j
    If Not QuetNhan(i, ps, True, vK) Then
        If Not QuetNhan(i, ps, False, vK) Then cLoai(i) = "SA"
    End If
End Sub

Private Function QuetNhan(ByVal i As Long, ps As Collection, ByVal hoa As Boolean, vK As Collection) As Boolean
    Dim dP(1 To 4) As Long, dA(1 To 4) As Long, dL(1 To 4) As Long, n As Long, j As Long, k As Long, m As Long, dai As Long
    Dim t As String, x As Long, s As Long, y As Long, luu As Long, d As Long, p As Object, ketTiep As Long
    For j = 1 To ps.Count
        Set p = ps(j)
        t = VanBan(p)
        If n < 4 Then
            k = NhanDau(t, hoa, dai)
            If j = 1 Then k = 0
            If k = n + 1 Then
                n = k
                dP(n) = j
                dA(n) = DemDau(t)
                dL(n) = dai
                x = dA(n) + dai
            ElseIf n = 0 And hoa Then
                x = 0
            Else
                x = -1
            End If
            If x >= 0 And hoa Then          ' cac dap an con lai nam cung dong
                m = 4
                ketTiep = 0
                For y = j + 1 To ps.Count
                    If Not Rong(VanBan(ps(y))) Then
                        ketTiep = NhanDau(VanBan(ps(y)), hoa, d)
                        Exit For
                    End If
                Next y
                If ketTiep > n Then m = ketTiep - 1
                luu = n
                Do While n < m
                    y = TimTrongDong(p, t, x, n + 1, s)
                    If y = 0 Or (n = 0 And y < 2) Then Exit Do
                    n = n + 1
                    dP(n) = j
                    dA(n) = s
                    dL(n) = 2
                    x = s + 2
                Loop
                If n < m Then
                    If luu = 0 Then
                        n = 0
                    Else                    ' khong du: chi giu cac nhan chac chan
                        x = dA(luu) + dL(luu)
                        m = n
                        n = luu
                        Do While n < m
                            If TimTrongDong(p, t, x, n + 1, s) < 2 Then Exit Do
                            n = n + 1
                            x = s + 2
                        Loop
                    End If
                End If
            End If
        End If
    Next j
    If n < 2 Then Exit Function
    QuetNhan = True
    cLoai(i) = IIf(hoa, "MC", "TF")
    cSl(i) = n
    LapDapAn i, ps, dP, dA, dL, vK
End Function

Private Function TimTrongDong(p As Object, ByVal t As String, ByVal tu As Long, ByVal k As Long, ByRef s As Long) As Long
    Dim i As Long, a As Long, n As Long, manh As Long, w As Long
    w = -1
    For i = tu + 1 To Len(t) - 1
        If Mid(t, i, 1) = Chr(64 + k) And InStr(".:)", Mid(t, i + 1, 1)) > 0 Then
            a = i - 1
            n = 0
            Do While a > tu
                If Not LaTrang(Mid(t, a, 1)) Then Exit Do
                If Mid(t, a, 1) = " " Or Mid(t, a, 1) = ChrW(160) Then n = n + 1 Else n = n + 2
                a = a - 1
            Loop
            manh = 0
            If n >= 2 Then
                manh = 2
            ElseIf a > tu Or n > 0 Then
                If n = 1 Or Mid(t, i - 1, 1) = ChrW(&HFFFC&) Then
                    manh = 1
                    If a > 0 Then
                        If DamTai(p, i - 1) And Not DamTai(p, a - 1) Then manh = 2
                    End If
                    If manh = 1 And Rong(Mid(t, i + 2)) Then manh = 0
                End If
            End If
            If manh = 2 Then
                s = i - 1
                TimTrongDong = 2
                Exit Function
            ElseIf manh = 1 Then
                If w < 0 Then
                    w = i - 1
                ElseIf Rong(Mid(t, w + 3, i - w - 3)) Then
                    w = i - 1
                End If
            End If
        End If
    Next i
    If w >= 0 Then
        s = w
        TimTrongDong = 1
    End If
End Function

Private Function DamTai(p As Object, ByVal pos As Long) As Boolean
    Dim c As Object, n As Long, L As Long
    For Each c In p.childNodes
        L = Len(ChuNut(c))
        If n + L > pos Then
            DamTai = CoDau(c, "b")
            Exit Function
        End If
        n = n + L
    Next c
End Function

Private Sub LapDapAn(ByVal i As Long, ps As Collection, dP() As Long, dA() As Long, dL() As Long, vK As Collection)
    Dim k As Long, t As String, a As Long, b As Long, lim As Long, p As Object, sau As Object, dau As Object, x As Object, j As Long, nL(1 To 4) As Long
    Dim nMin As Long, nMax As Long, c As Long, vt As Long, coND As Boolean
    For k = cSl(i) To 1 Step -1
        Set p = ps(dP(k))
        t = VanBan(p)
        lim = Len(t)
        If k < cSl(i) Then
            If dP(k + 1) = dP(k) Then lim = dA(k + 1)
        End If
        a = dA(k) + dL(k)
        Do While a < lim
            If Not LaTrang(Mid(t, a + 1, 1)) Then Exit Do
            a = a + 1
        Loop
        b = lim
        Do While b > a
            If Not LaTrang(Mid(t, b, 1)) Then Exit Do
            b = b - 1
        Loop
        Set sau = CatTai(p, b)
        Set dau = CatTai(p, a)
        Set p = CatTai(p, dA(k)).parentNode
        Set sP(k, i) = p
        Set sSau(k, i) = sau
        Set sNhan(k, i) = New Collection
        Set sND(k, i) = New Collection
        Set sNoi(k, i) = New Collection
        If a < b Then Set sND(k, i) = Gom(dau, b - a)
        nL(k) = a - dA(k)
    Next k
    ' nut cua nhan: thu lai sau khi moi phep cat da xong
    For k = 1 To cSl(i)
        Set sNhan(k, i) = Gom(CatTai(sP(k, i), dA(k)), nL(k))
        If k < cSl(i) Then          ' doan noi tiep (hinh, dong thu hai cua dap an)
            For j = vK(dP(k)) + 1 To vK(dP(k + 1)) - 1
                Set x = cKhoi(i)(j)
                If CoNoiDung(x) Then sNoi(k, i).Add x
            Next j
            c = sNoi(k, i).Count
            If k = 1 Or c < nMin Then nMin = c
            If c > nMax Then nMax = c
        End If
    Next k
    ' dau tam cua so tu dong; lam tu cuoi len de vi tri con dung
    For k = cSl(i) To 1 Step -1
        If InStr(VanBan(sP(k, i)), ChrW(DAU_DA)) > 0 Then
            vt = InStr(VanBan(sP(k, i)), ChrW(DAU_DA)) - 1
            ThayChu sP(k, i), vt, vt + 2, ""
            Set sNhan(k, i) = New Collection
        End If
    Next k
    k = cSl(i)
    If nMin > 0 Then                ' dap an cuoi chi nhan doan noi tiep khi cac dap an truoc deu co
        For j = vK(dP(k)) + 1 To cKhoi(i).Count
            Set x = cKhoi(i)(j)
            If sNoi(k, i).Count < nMax And CoNoiDung(x) Then sNoi(k, i).Add x
        Next j
    End If
    If cSl(i) < 4 Then cGiu(i) = True
    For k = 1 To cSl(i)
        coND = sND(k, i).Count > 0 Or sNoi(k, i).Count > 0
        If Not coND Then cGiu(i) = True
        If CoPhuThuoc(ChuDapAn(k, i)) And cLoai(i) = "MC" Then cGiu(i) = True
    Next k
End Sub

Private Function CoNoiDung(x As Object) As Boolean
    If x.nodeName = "w:p" Then
        CoNoiDung = Not Rong(VanBan(x))
    Else
        CoNoiDung = (x.nodeName = "w:tbl")
    End If
End Function

Private Function ChuDapAn(ByVal k As Long, ByVal i As Long) As String
    Dim n As Object, t As String
    For Each n In sND(k, i)
        t = t & ChuNut(n)
    Next n
    ChuDapAn = t
End Function

Private Function CoPhuThuoc(ByVal t As String) As Boolean
    Dim s As String, v As Variant
    s = LCase(t)
    For Each v In Array("tất cả", "cả hai", "cả ba", "cả 2", "cả 3", "đáp án trên", "phương án trên", "câu trên", "đều đúng", "đều sai", "đáp án khác", "phương án khác", "không có đáp án", "không có phương án")
        If InStr(s, v) > 0 Then CoPhuThuoc = True
    Next v
    For Each v In Array("Cả A", "Cả B", "cả A", "cả B", "A và B", "A và C", "A và D", "B và C", "B và D", "C và D", "A, B", "B, C", "A hoặc B")
        If InStr(t, v) > 0 Then CoPhuThuoc = True
    Next v
End Function

' ---------- Dau dap an dung: u gach chan, h to nen, r chu do, b in dam ----------
Private Function CoDau(r As Object, ByVal g As String) As Boolean
    Dim rp As Object, v As String, x As Object
    If r.nodeName <> "w:r" Then Exit Function
    Set rp = Con(r, "w:rPr")
    If rp Is Nothing Then Exit Function
    Select Case g
        Case "u"
            Set x = Con(rp, "w:u")
            If Not x Is Nothing Then CoDau = (ThuocTinh(x, "w:val") <> "none")
        Case "h"
            Set x = Con(rp, "w:highlight")
            If Not x Is Nothing Then
                CoDau = (ThuocTinh(x, "w:val") <> "none")
            Else
                v = LCase(ThuocTinh(Con(rp, "w:shd"), "w:fill"))
                CoDau = (v <> "" And v <> "auto" And v <> "ffffff")
            End If
        Case "r"
            CoDau = LaDo(ThuocTinh(Con(rp, "w:color"), "w:val"))
        Case "b"
            Set x = Con(rp, "w:b")
            If Not x Is Nothing Then
                v = ThuocTinh(x, "w:val")
                CoDau = (v <> "0" And v <> "false" And v <> "off")
            End If
    End Select
End Function

Private Function LaDo(ByVal v As String) As Boolean
    If Len(v) <> 6 Then Exit Function
    LaDo = (CLng("&H" & Left(v, 2)) >= 170 And CLng("&H" & Mid(v, 3, 2)) <= 90 And CLng("&H" & Right(v, 2)) <= 90)
End Function

Private Function DanhDau(ByVal k As Long, ByVal i As Long, ByVal g As String) As Boolean
    Dim n As Object, co As Boolean, het As Boolean
    For Each n In sNhan(k, i)
        If CoDau(n, g) And Not Rong(ChuNut(n)) Then
            DanhDau = True
            Exit Function
        End If
    Next n
    het = True
    For Each n In sND(k, i)
        If n.nodeName = "w:r" And Not Rong(ChuNut(n)) Then
            co = True
            If Not CoDau(n, g) Then het = False
        End If
    Next n
    DanhDau = co And het
End Function

Private Function DemDauHieu(ByVal i As Long, ByVal g As String, ByRef dau As String) As Long
    Dim k As Long
    dau = ""
    For k = 1 To cSl(i)
        If DanhDau(k, i, g) Then
            DemDauHieu = DemDauHieu + 1
            dau = dau & Chr(64 + k)
        End If
    Next k
End Function

Private Sub TimDung()
    Dim i As Long, j As Long, g As String, n As Long, d As String, b As Object, kh As String, k As Long, tong(1 To 4) As Long, t As String
    lChua = ""
    lNhieu = ""
    dauHieu = ""
    For j = 1 To 4
        g = Mid("uhrb", j, 1)
        For i = 1 To cN
            If cSl(i) > 1 Then
                n = DemDauHieu(i, g, d)
                If n > 0 And n < cSl(i) And (cLoai(i) = "TF" Or n = 1) Then tong(j) = tong(j) + 1
            End If
        Next i
        If tong(j) > 0 Then dauHieu = dauHieu & g
    Next j
    For i = 1 To cN
        kh = ""
        For Each b In cGiai(i)
            If b.nodeName = "w:p" And kh = "" Then kh = SauKhoa(VanBan(b))
        Next b
        If cLoai(i) = "SA" Then
            cDung(i) = Trim(Replace(kh, ChrW(&HFFFC&), "?"))
        Else
            For j = 1 To Len(dauHieu)
                g = Mid(dauHieu, j, 1)
                n = DemDauHieu(i, g, d)
                If cDung(i) = "" Then
                    If cLoai(i) = "MC" And n = 1 Then cDung(i) = d
                    If cLoai(i) = "MC" And n > 1 And n < cSl(i) And g <> "b" Then cDung(i) = "?"
                    If cLoai(i) = "TF" And n > 0 And (n < cSl(i) Or g <> "b") Then
                        t = ""
                        For k = 1 To cSl(i)
                            t = t & IIf(InStr(d, Chr(64 + k)) > 0, "Đ", "S")
                        Next k
                        cDung(i) = t
                    End If
                End If
            Next j
            If cDung(i) = "" And kh <> "" Then
                If cLoai(i) = "MC" Then
                    If ChuCaiDapAn(kh) > 0 Then cDung(i) = Left(kh, 1)
                Else
                    cDung(i) = DocDungSai(kh, cSl(i))
                End If
            End If
        End If
        If cDung(i) = "?" Then
            Them lNhieu, i
            cDung(i) = ""
        ElseIf cDung(i) = "" Then
            Them lChua, i
        End If
    Next i
End Sub

' "a) Dung, b) Sai..." hoac "D S D S" -> "DSDS"; rong neu khong du
Private Function DocDungSai(ByVal s As String, ByVal n As Long) As String
    Dim i As Long, c As String, t As String
    s = Replace(Replace(LCase(s), "đúng", "đ"), "sai", "s")
    For i = 1 To Len(s)
        c = Mid(s, i, 1)
        If c = "đ" Then t = t & "Đ"
        If c = "s" Then t = t & "S"
    Next i
    If Len(t) = n Then DocDungSai = t
End Function

Private Sub Them(ByRef ds As String, ByVal i As Long)
    ds = ds & IIf(ds = "", "", ", ") & TenCau(i)
End Sub

' So cau; them ten phan khi moi phan danh so lai tu dau
Private Function TenCau(ByVal i As Long) As String
    Dim j As Long
    TenCau = CStr(cSo(i))
    For j = 1 To cN
        If j <> i And cSo(j) = cSo(i) And cPhan(j) <> cPhan(i) Then
            TenCau = cSo(i) & " (" & TenPhan(cPhan(i)) & ")"
            Exit Function
        End If
    Next j
End Function

Private Function TenPhan(ByVal k As Long) As String
    Dim t As String, i As Long
    t = Mid(pTen(k), DemDau(pTen(k)) + 1)
    If UCase(Left(t, 4)) = "PHẦN" Then
        i = 6
        Do While i <= Len(t)
            If InStr("IVX0123456789", Mid(t, i, 1)) = 0 Then Exit Do
            i = i + 1
        Loop
        TenPhan = "Phần " & Mid(t, 6, i - 6)
    ElseIf pN > 1 Then
        TenPhan = "Phần " & k
    End If
End Function

' ========== Kiem tra ==========
Private Sub TimLoi()
    Dim i As Long, j As Long, k As Long, m As Long, a As String, b As String, kh() As String, tr As String
    lThieu = ""
    lTrong = ""
    lTrung = ""
    lCauTrung = ""
    lSo = ""
    lGiu = ""
    If cN = 0 Then Exit Sub
    ReDim kh(1 To cN)
    For i = 1 To cN
        If cLoai(i) = "SA" Then
            If InStr(LCase(pTen(cPhan(i))), "nhiều phương án") > 0 Then Them lThieu, i
        ElseIf cSl(i) < 4 Then
            Them lThieu, i
        End If
        If cGiu(i) Then Them lGiu, i
        For k = 1 To cSl(i)
            If sND(k, i).Count = 0 And sNoi(k, i).Count = 0 Then
                Them lTrong, i
                Exit For
            End If
        Next k
        tr = ""
        For k = 1 To cSl(i) - 1
            a = KhoaSoSanh(k, i)
            If a <> "" Then
                For m = k + 1 To cSl(i)
                    b = KhoaSoSanh(m, i)
                    If a = b Then tr = tr & IIf(tr = "", "", ", ") & Chr(64 + k) & "=" & Chr(64 + m)
                Next m
            End If
        Next k
        If tr <> "" Then lTrung = lTrung & IIf(lTrung = "", "", "; ") & TenCau(i) & " (" & IIf(cLoai(i) = "TF", LCase(tr), tr) & ")"
        ' cau trung nhau
        kh(i) = ""
        For j = 1 To cKhoi(i).Count
            kh(i) = kh(i) & KhoaNut(cKhoi(i)(j))
        Next j
        m = InStr(LCase(Left(kh(i), 12)), "câu")
        If Not cTuDong(i) And m > 0 Then kh(i) = Mid(kh(i), NhanCau(kh(i), m - 1) + 1)
        If Len(kh(i)) > 15 Then
            For j = 1 To i - 1
                If kh(j) = kh(i) Then
                    lCauTrung = lCauTrung & IIf(lCauTrung = "", "", "; ") & TenCau(j) & " và " & TenCau(i)
                    Exit For
                End If
            Next j
        End If
        If i > 1 Then
            If cPhan(i) = cPhan(i - 1) Or cSo(i) <> 1 Then
                If cSo(i) <> cSo(i - 1) + 1 Then lSo = lSo & IIf(lSo = "", "", "; ") & "sau Câu " & cSo(i - 1) & " là Câu " & cSo(i)
            End If
        End If
    Next i
End Sub

' Chuoi dai dien cho noi dung de so trung: chu + cau truc cong thuc + chi so tren/duoi
Private Function KhoaNut(n As Object) As String
    Dim c As Object, t As String, v As String
    Select Case n.nodeName
        Case "w:t", "m:t": t = n.Text
        Case "w:tab", "w:br": t = " "
        Case "w:rPr", "w:pPr", "m:rPr", "m:ctrlPr", "#text": t = ""
        Case "w:drawing", "w:object", "w:pict": t = ChrW(&HFFFC&)
        Case Else
            For Each c In n.childNodes
                t = t & KhoaNut(c)
            Next c
            If Left(n.nodeName, 2) = "m:" And n.nodeName <> "m:r" And t <> "" Then t = "<" & n.nodeName & ">" & t & "</>"
            If n.nodeName = "w:r" And t <> "" Then
                v = ThuocTinh(Con(Con(n, "w:rPr"), "w:vertAlign"), "w:val")
                If v <> "" And v <> "baseline" Then t = "<" & v & ">" & t & "</>"
            End If
    End Select
    KhoaNut = t
End Function

Private Function KhoaSoSanh(ByVal k As Long, ByVal i As Long) As String
    Dim n As Object, t As String
    For Each n In sND(k, i)
        t = t & KhoaNut(n)
    Next n
    For Each n In sNoi(k, i)
        t = t & " " & KhoaNut(n)
    Next n
    If InStr(t, ChrW(&HFFFC&)) > 0 Then Exit Function      ' hinh, MathType: khong so duoc
    t = Trim(Replace(Replace(t, ChrW(160), " "), "  ", " "))
    If Right(t, 1) = "." Then t = Trim(Left(t, Len(t) - 1))
    KhoaSoSanh = t
End Function

Private Function BaoCao() As String
    Dim s As String, i As Long, n(1 To 3) As Long, x As String
    If cN = 0 Then
        BaoCao = "Không tìm thấy câu hỏi nào. Mỗi câu cần bắt đầu bằng ""Câu 1."" hoặc ""Câu 1:"" ở đầu dòng."
        Exit Function
    End If
    For i = 1 To cN
        If cLoai(i) = "MC" Then
            n(1) = n(1) + 1
        ElseIf cLoai(i) = "TF" Then
            n(2) = n(2) + 1
        Else
            n(3) = n(3) + 1
        End If
    Next i
    s = "Đề có " & cN & " câu: " & n(1) & " câu A, B, C, D; " & n(2) & " câu Đúng/Sai; " & n(3) & " câu khác."
    If lThieu <> "" Then x = x & vbCr & "- Thiếu đáp án: Câu " & lThieu & "."
    If lTrong <> "" Then x = x & vbCr & "- Có đáp án để trống: Câu " & lTrong & "."
    If lTrung <> "" Then x = x & vbCr & "- Đáp án trùng nhau: Câu " & lTrung & "."
    If lNhieu <> "" Then x = x & vbCr & "- Có nhiều đáp án cùng được đánh dấu đúng: Câu " & lNhieu & "."
    If lChua <> "" Then x = x & vbCr & "- Chưa đánh dấu đáp án đúng: Câu " & lChua & "."
    If lCauTrung <> "" Then x = x & vbCr & "- Câu giống hệt nhau: Câu " & lCauTrung & "."
    If lSo <> "" Then x = x & vbCr & "- Số câu không liên tục: " & lSo & "."
    If x = "" Then
        BaoCao = s & vbCr & vbCr & "Không thấy lỗi nào."
    Else
        BaoCao = s & vbCr & vbCr & "Cần xem lại:" & x & vbCr & vbCr & "Đáp án đúng được nhận qua gạch chân, tô nền, chữ đỏ, in đậm riêng, hoặc dòng ""Đáp án: B"" dưới câu."
    End If
End Function

' ========== Tron ==========
' Tron de dang nam trong dom, tra ve bang dap an: moi cau mot dong "phan<tab>so<tab>dap an"
Private Function TronMotMa(ByVal ma As String) As String
    Dim ph As Long, kq As String, i As Long, b As Object
    For i = 1 To cN
        XoaDau i
        For Each b In cGiai(i)
            GiuNgatPhan b
            Bo b
        Next b
    Next i
    GhiMa ma
    For ph = 1 To pN
        kq = kq & TronPhan(ph)
    Next ph
    TronMotMa = kq
End Function

' Doan loi giai mang ngat section: chuyen ngat section sang mot doan trong
Private Sub GiuNgatPhan(b As Object)
    Dim s As Object, p As Object, q As Object, ds As Collection
    Set ds = TimNut(b, "w:sectPr")
    If ds.Count = 0 Then Exit Sub
    Set s = ds(1)
    Set p = TaoNut("w:p")
    Set q = TaoNut("w:pPr")
    p.appendChild q
    q.appendChild s
    b.parentNode.insertBefore p, b
End Sub

Private Function TronPhan(ByVal ph As Long) As String
    Dim ds() As Long, n As Long, i As Long, j As Long, k As Long, m As Long, t As Long, dv() As Long, nDv As Long
    Dim so() As Long, np() As Object, moc As Object, b As Object, x As Object, sect As Object, dau As Object, q As Long, kq As String
    For i = 1 To cN
        If cPhan(i) = ph Then n = n + 1
    Next i
    If n = 0 Then Exit Function
    ReDim ds(1 To n)
    ReDim so(1 To n)
    ReDim np(1 To n)
    ReDim dv(1 To n)
    j = 0
    For i = 1 To cN
        If cPhan(i) = ph Then
            j = j + 1
            so(j) = cSo(i)
            Set np(j) = Con(Con(cKhoi(i)(1), "w:pPr"), "w:numPr")
            If cNhom(i) = i Then
                nDv = nDv + 1
                dv(nDv) = i
            End If
            If j = 1 Then
                If cDan(i).Count > 0 Then Set dau = cDan(i)(1) Else Set dau = cKhoi(i)(1)
            End If
        End If
    Next i
    ' doi cho cac nhom cau
    For i = nDv To 2 Step -1
        j = Int(Rnd() * i) + 1
        t = dv(i)
        dv(i) = dv(j)
        dv(j) = t
    Next i
    Set moc = TaoNut("#comment")
    body.insertBefore moc, dau
    ' ngat trang, ngat section khong di theo cau
    For i = 1 To cN
        If cPhan(i) = ph Then
            For Each b In cDan(i)
                Set x = BoNgat(b)
                If Not x Is Nothing Then Set sect = x
            Next b
            For Each b In cKhoi(i)
                Set x = BoNgat(b)
                If Not x Is Nothing Then Set sect = x
            Next b
        End If
    Next i
    m = 0
    For i = 1 To nDv
        For j = dv(i) To cN
            If cNhom(j) = dv(i) And cPhan(j) = ph Then
                m = m + 1
                ds(m) = j
            End If
        Next j
    Next i
    For m = 1 To n
        q = ds(m)
        If cDan(q).Count > 0 Then
            DoiKhoang cDan(q)(1), so(m), so(IIf(m + cNhomN(q) - 1 > n, n, m + cNhomN(q) - 1))
            For Each b In cDan(q)
                body.insertBefore b, moc
            Next b
        End If
        For Each b In cKhoi(q)
            body.insertBefore b, moc
        Next b
        If cTuDong(q) Then
            DatNumPr cKhoi(q)(1), np(m)
        Else
            DoiSoCau cKhoi(q)(1), so(m)
        End If
        kq = kq & TenPhan(ph) & vbTab & so(m) & vbTab & DaoDapAn(q) & vbCr
    Next m
    If Not sect Is Nothing Then
        Set b = TaoNut("w:p")
        Set x = TaoNut("w:pPr")
        b.appendChild x
        x.appendChild sect
        body.insertBefore b, moc
    End If
    Bo moc
    TronPhan = kq
End Function

Private Function BoNgat(b As Object) As Object
    Dim x As Object
    Set BoNgat = Nothing
    For Each x In TimNut(b, "w:sectPr")
        Set BoNgat = x
        Bo x
    Next x
    For Each x In TimNut(b, "w:br,w:pageBreakBefore")
        If x.nodeName <> "w:br" Or ThuocTinh(x, "w:type") = "page" Then Bo x
    Next x
End Function

' So tu dong: so thu tu cua danh sach o lai vi tri cu (de cau dau phan van la cau bat dau lai tu 1)
Private Sub DatNumPr(p As Object, np As Object)
    Dim pp As Object, cu As Object
    If np Is Nothing Then Exit Sub
    Set pp = Con(p, "w:pPr")
    Set cu = Con(pp, "w:numPr")
    If cu Is Nothing Then Exit Sub
    pp.replaceChild np.cloneNode(True), cu
End Sub

Private Sub DoiSoCau(p As Object, ByVal so As Long)
    Dim t As String, i As Long
    t = VanBan(p)
    i = DemDau(t) + 1
    Do While i <= Len(t)
        If SoTai(t, i) > 0 Then
            If Mid(t, i, SoTai(t, i)) <> CStr(so) Then ThayChu p, i - 1, i - 1 + SoTai(t, i), CStr(so)
            Exit Sub
        End If
        i = i + 1
    Loop
End Sub

Private Sub DoiKhoang(p As Object, ByVal a As Long, ByVal b As Long)
    Dim t As String, x As Long, y As Long, pa As Long, pb As Long
    t = VanBan(p)
    If Not KhoangCau(t, x, y, pa, pb) Then Exit Sub
    ThayChu p, pb - 1, pb - 1 + SoTai(t, pb), CStr(b)
    ThayChu p, pa - 1, pa - 1 + SoTai(t, pa), CStr(a)
End Sub

' Dao noi dung dap an, nhan A. B. C. D. va tab dung yen. Tra ve dap an dung moi.
Private Function DaoDapAn(ByVal i As Long) As String
    Dim o(1 To 4) As Long, k As Long, j As Long, t As Long, n As Long, a(1 To 4) As Object, e(1 To 4) As Object, x As Object, s As String
    n = cSl(i)
    If n = 0 Then
        DaoDapAn = cDung(i)
        Exit Function
    End If
    For k = 1 To n
        o(k) = k
    Next k
    If Not cGiu(i) And (cLoai(i) = "MC" Or oDaoY) Then
        For k = n To 2 Step -1
            j = Int(Rnd() * k) + 1
            t = o(k)
            o(k) = o(j)
            o(j) = t
        Next k
        For k = 1 To n
            Set a(k) = TaoNut("#comment")
            If sND(k, i).Count > 0 Then
                sP(k, i).insertBefore a(k), sND(k, i)(1)
            Else
                ChenTruoc sP(k, i), a(k), sSau(k, i)
            End If
            Set e(k) = TaoNut("#comment")
            ChenTruoc sP(k, i).parentNode, e(k), sP(k, i).nextSibling
        Next k
        For k = 1 To n
            For Each x In sND(o(k), i)
                a(k).parentNode.insertBefore x, a(k)
            Next x
            For Each x In sNoi(o(k), i)
                e(k).parentNode.insertBefore x, e(k)
            Next x
        Next k
        For k = 1 To n
            Bo a(k)
            Bo e(k)
        Next k
    End If
    If cDung(i) = "" Then Exit Function
    For k = 1 To n
        If cLoai(i) = "MC" Then
            If o(k) = AscW(cDung(i)) - 64 Then s = Chr(64 + k)
        Else
            s = s & Mid(cDung(i), o(k), 1)
        End If
    Next k
    DaoDapAn = s
End Function

' Xoa dau dap an dung khoi de cho hoc sinh
Private Sub XoaDau(ByVal i As Long)
    Dim j As Long, g As String, n As Long, k As Long, d As String, mau As Object, x As Object, r As Object
    If cSl(i) < 2 Then Exit Sub
    For j = 1 To 4
        g = Mid("uhrb", j, 1)
        n = DemDauHieu(i, g, d)
        If n > 0 And (n < cSl(i) Or (cLoai(i) = "TF" And g <> "b" And InStr(dauHieu, g) > 0)) And (g <> "b" Or n = 1 Or cLoai(i) = "TF") Then
            Set mau = Nothing
            If g = "r" Or g = "b" Then         ' mau chu cua nhan khong danh dau, de nhan tro ve giong cac nhan khac
                For k = 1 To cSl(i)
                    If InStr(d, Chr(64 + k)) = 0 And mau Is Nothing Then
                        If sNhan(k, i).Count > 0 Then Set mau = Con(Con(sNhan(k, i)(1), "w:rPr"), "w:color")
                    End If
                Next k
            End If
            For k = 1 To cSl(i)
                If InStr(d, Chr(64 + k)) > 0 Then
                    For Each r In sNhan(k, i)
                        BoDau r, g, mau
                    Next r
                    For Each r In sND(k, i)
                        BoDau r, g, Nothing
                    Next r
                    For Each x In sNoi(k, i)
                        For Each r In TimNut(x, "w:r")
                            BoDau r, g, Nothing
                        Next r
                    Next x
                    Set x = Con(Con(sP(k, i), "w:pPr"), "w:rPr")
                    If Not x Is Nothing Then BoTrong x, g, Nothing
                End If
            Next k
        End If
    Next j
End Sub

Private Sub BoDau(r As Object, ByVal g As String, mau As Object)
    If r.nodeName = "w:r" Then
        If CoDau(r, g) Then BoTrong Con(r, "w:rPr"), g, mau
    End If
End Sub

Private Sub BoTrong(rp As Object, ByVal g As String, mau As Object)
    Dim c As Object
    Select Case g
        Case "u": Bo Con(rp, "w:u")
        Case "h"
            Bo Con(rp, "w:highlight")
            Bo Con(rp, "w:shd")
        Case "r"
            Set c = Con(rp, "w:color")
            If Not c Is Nothing Then
                If LaDo(ThuocTinh(c, "w:val")) Then
                    If mau Is Nothing Then
                        Bo c
                    Else
                        rp.replaceChild mau.cloneNode(True), c
                    End If
                End If
            End If
        Case "b"
            Bo Con(rp, "w:b")
            Bo Con(rp, "w:bCs")
    End Select
End Sub

' ---------- Ma de ----------
Private Sub GhiMa(ByVal ma As String)
    Dim b As Object, p As Object, n As Long, q As Object, r As Object, t As Object, x As Object
    For Each b In truoc
        n = n + GhiMaTrong(b, ma)
    Next b
    For Each b In TimNut(dom, "w:hdr,w:ftr")
        n = n + GhiMaTrong(b, ma)
    Next b
    For Each b In sauHet
        n = n + GhiMaTrong(b, ma)
    Next b
    If n > 0 Then Exit Sub
    ' de chua co cho ghi ma: them mot dong o dau
    Set p = TaoNut("w:p")
    Set q = TaoNut("w:pPr")
    Set x = TaoNut("w:jc")
    x.setAttribute "w:val", "right"
    q.appendChild x
    p.appendChild q
    Set r = TaoNut("w:r")
    Set q = TaoNut("w:rPr")
    q.appendChild TaoNut("w:b")
    r.appendChild q
    Set t = TaoNut("w:t")
    DatChu t, "Mã đề: " & ma
    r.appendChild t
    p.appendChild r
    If truoc.Count > 0 Then
        Set b = truoc.Item(truoc.Count)
        ChenTruoc body, p, b.nextSibling
    Else
        ChenTruoc body, p, body.firstChild
    End If
End Sub

Private Function GhiMaTrong(b As Object, ByVal ma As String) As Long
    Dim p As Object
    If b.nodeName = "w:p" Then GhiMaTrong = GhiMaDoan(b, ma)
    For Each p In TimNut(b, "w:p")
        GhiMaTrong = GhiMaTrong + GhiMaDoan(p, ma)
    Next p
End Function

Private Function GhiMaDoan(p As Object, ByVal ma As String) As Long
    Dim t As String, s As String, i As Long, a As Long, c As String
    t = VanBan(p)
    s = LCase(t)
    i = InStr(s, "mã đề")
    If i = 0 Then Exit Function
    i = i + 5
    If Mid(s, i, 4) = " thi" Then i = i + 4
    If Mid(s, i, 4) = " gốc" Then i = i + 4
    Do While i <= Len(s)
        c = Mid(s, i, 1)
        If c <> ":" And Not LaTrang(c) Then Exit Do
        i = i + 1
    Loop
    a = i
    Do While i <= Len(s)
        c = Mid(s, i, 1)
        If InStr("0123456789.…_x[]", c) = 0 Then Exit Do
        i = i + 1
    Loop
    If i = a And Not Rong(Mid(t, i)) Then Exit Function      ' "ma de thi gom..." : khong phai cho ghi ma
    If i > a Then
        ThayChu p, a - 1, i - 1, ma
    Else
        ThemCuoi p, IIf(LaTrang(Right(t, 1)), "", " ") & ma
    End If
    GhiMaDoan = 1
End Function

Private Sub ThemCuoi(p As Object, ByVal s As String)
    Dim r As Object, c As Object, t As Object
    For Each c In p.childNodes
        If c.nodeName = "w:r" Then Set r = c
    Next c
    If r Is Nothing Then Exit Sub
    Set c = r.cloneNode(False)
    If Not Con(r, "w:rPr") Is Nothing Then c.appendChild Con(r, "w:rPr").cloneNode(True)
    Set t = TaoNut("w:t")
    DatChu t, s
    c.appendChild t
    p.appendChild c
End Sub

' ---------- Bang dap an ----------
Private Function GhepBang(bang() As String, ma() As String, ByVal nMa As Long) As String
    Dim i As Long, j As Long, d() As String, o() As String, s As String, dong() As String
    s = "Phần" & vbTab & "Câu"
    For i = 1 To nMa
        s = s & vbTab & "Mã " & ma(i)
    Next i
    ReDim dong(0 To cN - 1)
    For i = 1 To nMa
        d = Split(bang(i), vbCr)
        For j = 0 To cN - 1
            o = Split(d(j), vbTab)
            If i = 1 Then dong(j) = o(0) & vbTab & o(1)
            dong(j) = dong(j) & vbTab & o(2)
        Next j
    Next i
    For j = 0 To cN - 1
        s = s & vbCr & dong(j)
    Next j
    GhepBang = s
End Function

Private Sub LuuBangDapAn(bang() As String, ma() As String, ByVal nMa As Long, ByVal f As String)
    Dim d As Object, r As Object, t As Object
    Set d = Documents.Add(, , , False)
    d.Content.Text = "BẢNG ĐÁP ÁN" & vbCr & GhepBang(bang, ma, nMa)
    d.Content.Font.Name = "Times New Roman"
    d.Content.Font.Size = 12
    d.Content.ParagraphFormat.SpaceAfter = 0
    d.Paragraphs(1).Range.Font.Bold = True
    d.Paragraphs(1).Alignment = 1
    Set r = d.Range(d.Paragraphs(2).Range.Start, d.Content.End)
    Set t = r.ConvertToTable(vbTab)
    t.Borders.Enable = True
    t.Range.ParagraphFormat.Alignment = 1
    t.Rows(1).Range.Font.Bold = True
    t.Rows(1).HeadingFormat = True
    d.SaveAs2 f, 16
    d.Close False
End Sub
