Option Explicit

' CHUAN HOA DE TRAC NGHIEM - add-in cho Word (Windows, Mac)
' Chuoi tieng Viet viet truc tiep trong file nay; build.py doi sang U("\uXXXX") vi VBA khong luu duoc Unicode.

#If Mac Then
#ElseIf VBA7 Then
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
#Else
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, ByVal lpCaption As Long, ByVal uType As Long) As Long
#End If

Private Const BLUE As Long = 16711680      ' RGB(0,0,255)
Private Const RED As Long = 255
Private Const LIST_NAME As String = "ChuanHoaDe_Cau"
Private Const GAP_PT As Single = 6         ' khoang trong toi thieu giua hai dap an

Private doc As Object
Private qR() As Object, qPart() As Long, qN As Long
Private gLab() As Object, gCnt() As Long, gSplit() As Boolean, gQ() As Long, gCols() As Long, gN As Long
Private saiSo As Long

' ---------- Nut tren ribbon ----------
Public Sub ChuanHoa_LienTuc(control As Object)
    Chay False
End Sub

Public Sub ChuanHoa_TheoPhan(control As Object)
    Chay True
End Sub

Public Sub ChuanHoaDe()
    Chay False
End Sub

' Mo trinh cap nhat nam ngoai Word (phai dong Word thi moi thay duoc file add-in)
Public Sub CapNhat_AddIn(control As Object)
    On Error GoTo Hong
    #If Mac Then
        If Documents.Count = 0 Then
            Bao "Hãy mở một file Word bất kỳ rồi bấm lại.", 48
        Else
            ActiveDocument.FollowHyperlink "https://github.com/thaynguyenvatli/chuan-hoa-de/raw/main/ban/mac/ChuanHoaDe.dotm"
        End If
        Exit Sub
    #Else
    ' de cmd tu doc %LOCALAPPDATA% vi lenh Shell cua VBA khong nhan duong dan co dau tieng Viet
    Shell "cmd /c ""%LOCALAPPDATA%\ChuanHoaDe\CapNhat.bat""", 1
    #End If
    Exit Sub
Hong:
    #If Mac Then
        Bao "Không mở được trang tải bản mới. Hãy kiểm tra mạng rồi bấm lại.", 48
    #Else
        Bao "Không mở được trình cập nhật. Hãy mở menu Start, gõ ""Cap nhat Chuan hoa de"" rồi bấm Enter.", 48
    #End If
End Sub

Private Sub Chay(ByVal theoPhan As Boolean)
    Dim track As Boolean, thongMinh As Boolean, msg As String, loi As String
    If Documents.Count = 0 Then
        Bao "Hãy mở file đề trước, rồi bấm Chuẩn hóa đề.", 48
        Exit Sub
    End If
    Set doc = ActiveDocument
    If doc.ProtectionType <> -1 Then
        Bao "File này đang bị khóa chỉnh sửa. Hãy bỏ khóa (Review > Restrict Editing) rồi bấm lại.", 48
        Exit Sub
    End If
    track = doc.TrackRevisions
    thongMinh = Application.Options.SmartCutPaste   ' Word tu them/bot dau cach khi xoa chu, phai tat tam
    BatDauUndo
    On Error GoTo Hong
    doc.TrackRevisions = False
    Application.Options.SmartCutPaste = False
    Application.ScreenUpdating = False
    msg = XuLy(theoPhan)
Xong:
    On Error Resume Next
    doc.TrackRevisions = track
    Application.Options.SmartCutPaste = thongMinh
    Application.ScreenUpdating = True
    Application.UndoRecord.EndCustomRecord
    Application.StatusBar = ""
    On Error GoTo 0
    If loi <> "" Then
        Bao loi, 16
    Else
        Bao msg, 64
    End If
    Set doc = Nothing
    Erase qR
    Erase gLab
    Exit Sub
Hong:
    loi = "Có lỗi khi chuẩn hóa: " & Err.Description & " (" & Err.Number & ")." & vbCr & "Hãy bấm Ctrl+Z để trả file về như cũ."
    Resume Xong
End Sub

Private Sub BatDauUndo()
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "Chuẩn hóa đề"
End Sub

Private Function XuLy(ByVal theoPhan As Boolean) As String
    Dim g As Long, n4 As Long, s As String, xem As String, nXem As Long, last As Long
    qN = 0
    gN = 0
    saiSo = 0
    Application.StatusBar = "Đang đọc đề..."
    DoiNhanTuDong
    DocDe
    If qN = 0 Then
        XuLy = "Không tìm thấy câu hỏi nào. Mỗi câu cần bắt đầu bằng ""Câu 1."" hoặc ""Câu 1:"" ở đầu dòng."
        Exit Function
    End If
    Application.StatusBar = "Đang đánh số câu..."
    DanhSo theoPhan
    Application.StatusBar = "Đang canh đáp án..."
    For g = 1 To gN
        If gCnt(g) >= 2 Then DinhDangNhom g
    Next g
    CanhCot
    For g = 1 To gN
        If gCnt(g) = 4 Then
            n4 = n4 + 1
        ElseIf gQ(g) <> last Then
            last = gQ(g)
            nXem = nXem + 1
            If nXem <= 15 Then xem = xem & IIf(xem = "", "", ", ") & doc.Range(qR(last).Start, qR(last).Start).Paragraphs(1).Range.ListFormat.ListString
        End If
    Next g
    s = "Đã chuẩn hóa " & qN & " câu hỏi, trong đó " & n4 & " câu có đủ đáp án A, B, C, D."
    If nXem > 0 Then s = s & vbCr & vbCr & "Nên xem lại vì không tìm đủ 4 đáp án: " & Replace(xem, ".", "") & IIf(nXem > 15, "...", "")
    If saiSo > 0 Then s = s & vbCr & vbCr & "Có " & saiSo & " câu chưa được đánh số liên tục, hãy kiểm tra số câu."
    XuLy = s & vbCr & vbCr & "Muốn quay lại như cũ: bấm Ctrl+Z."
End Function

' ---------- Buoc 1: doc de ----------

' Dap an "A." "B." dang la danh so tu dong cua Word -> chu that (lam tu cuoi len de khong bi nhay so)
Private Sub DoiNhanTuDong()
    Dim lp As Object, r() As Object, k() As Long, n As Long, i As Long, j As Long, m As Long
    m = doc.ListParagraphs.Count
    If m = 0 Then Exit Sub
    ReDim r(1 To m)
    ReDim k(1 To m)
    For Each lp In doc.ListParagraphs
        i = SoDapAn(lp.Range.ListFormat.ListString)
        If i > 0 And n < m Then
            If lp.Range.Tables.Count = 0 Then
                n = n + 1
                Set r(n) = lp.Range
                k(n) = i
            End If
        End If
    Next lp
    ' sap theo vi tri giam dan
    Dim t As Object, tk As Long
    For i = 2 To n
        Set t = r(i)
        tk = k(i)
        j = i - 1
        Do While j >= 1
            If r(j).Start >= t.Start Then Exit Do
            Set r(j + 1) = r(j)
            k(j + 1) = k(j)
            j = j - 1
        Loop
        Set r(j + 1) = t
        k(j + 1) = tk
    Next i
    For i = 1 To n
        r(i).ListFormat.RemoveNumbers
        ChenDau r(i).Start, Chr(64 + k(i)) & ". "
    Next i
End Sub

' Chen chu vao dau doan; neu doan bat dau bang cong thuc thi khong de chu roi vao trong cong thuc
Private Sub ChenDau(ByVal ps As Long, ByVal s As String)
    If doc.Range(ps, ps + 1).OMaths.Count > 0 Then
        doc.Range(ps, ps).Paragraphs(1).Range.InsertParagraphBefore
        doc.Range(ps, ps).InsertBefore s
        doc.Range(ps + Len(s), ps + Len(s) + 1).Delete
    Else
        doc.Range(ps, ps).InsertBefore s
    End If
End Sub

Private Sub DocDe()
    Dim pos As Long, p As Object, t As String, nx As Long, k As Long, m As Long, z As Long
    Dim cho As Long      ' dap an dang cho: 0 chua co cau, 1..4, 5 da du
    Dim part As Long, moi As Long, a As Long, b As Long, ls As String
    pos = doc.Content.Start
    Do While pos < doc.Content.End
        Set p = doc.Range(pos, pos).Paragraphs(1)
        moi = -1
        If p.Range.Tables.Count > 0 Then
            If cho > 1 And cho < 5 Then gSplit(gN) = True
            moi = p.Range.Tables(1).Range.End
            GoTo Tiep
        End If
        t = p.Range.Text
        If Rong(t) Then
            If cho > 0 And p.Range.End < doc.Content.End Then
                nx = LoaiSau(p)
                If (nx >= 1 And nx <= 4 And nx = cho) Or (nx = 9 And cho > 1) Then
                    If XoaDuoc(p, t) Then
                        k = doc.Content.End
                        p.Range.Delete
                        If doc.Content.End < k Then moi = pos
                    End If
                End If
            End If
            GoTo Tiep
        End If
        If LaHet(t) Then Exit Do

        If LaCau(p, t, a, b) Then
            ls = p.Range.ListFormat.ListString
            If ls <> "" Then p.Range.ListFormat.RemoveNumbers
            If b > a Then
                k = SauChu(pos, Left(t, a))
                m = SauChu(pos, Left(t, b))
                If k >= 0 And m > k Then doc.Range(k, m).Delete
            End If
            qN = qN + 1
            ReDim Preserve qR(1 To qN)
            ReDim Preserve qPart(1 To qN)
            Set p = doc.Range(pos, pos).Paragraphs(1)
            Set qR(qN) = doc.Range(pos, pos + 1)
            qPart(qN) = part
            cho = TachTrongCau(p, 1)
            If cho > 1 Then moi = CuoiNhom()
        ElseIf LaPhan(t) Then
            part = part + 1
            cho = 0
        ElseIf cho >= 1 And cho <= 4 Then
            k = SoDapAn(t)
            If k = cho Then
                z = SauChu(pos, Left(t, DemDau(t)))
                If z > pos And InStr(Left(t, DemDau(t)), Chr(8)) = 0 Then
                    doc.Range(pos, z).Delete
                    z = pos
                End If
                Set p = doc.Range(pos, pos).Paragraphs(1)
                If k = 1 Then NhomMoi
                GhiNhan k, z
                cho = TachDong(p, z + 2, k + 1)
                moi = CuoiNhom()
            ElseIf cho = 1 Then
                cho = TachTrongCau(p, cho)
                If cho > 1 Then moi = CuoiNhom()
            Else
                gSplit(gN) = True     ' co hinh hoac dong chu xen giua cac dap an
            End If
        End If
Tiep:
        If moi < 0 Then moi = doc.Range(pos, pos).Paragraphs(1).Range.End
        pos = moi
        If qN Mod 20 = 0 Then DoEvents
    Loop
End Sub

Private Function CuoiNhom() As Long
    Dim s As Long
    s = gLab(gCnt(gN), gN).Start
    CuoiNhom = doc.Range(s, s).Paragraphs(1).Range.End
End Function

Private Sub NhomMoi()
    gN = gN + 1
    If gN = 1 Then
        ReDim gLab(1 To 4, 1 To 1)
    Else
        ReDim Preserve gLab(1 To 4, 1 To gN)
    End If
    ReDim Preserve gCnt(1 To gN)
    ReDim Preserve gSplit(1 To gN)
    ReDim Preserve gQ(1 To gN)
    ReDim Preserve gCols(1 To gN)
    gQ(gN) = qN
    gCnt(gN) = 0
    gSplit(gN) = False      ' mang con giu gia tri cua lan bam truoc
    gCols(gN) = 1
End Sub

Private Sub GhiNhan(ByVal k As Long, ByVal s As Long)
    Set gLab(k, gN) = doc.Range(s, s + 1)
    gCnt(gN) = k
End Sub

' Tach B, C, D nam cung dong voi dap an dau dong. Tra ve dap an dang cho tiep theo.
Private Function TachDong(p As Object, ByVal tu As Long, ByVal k As Long) As Long
    Dim cuoi As Long, st(1 To 4) As Long, manh(1 To 4) As Long, j As Long, last As Long, den As Long, s As Long
    TachDong = k
    If k > 4 Then Exit Function
    last = LoaiSau(p)
    If last >= k And last <= 4 Then last = last - 1 Else last = 4
    If last < k Then Exit Function
    den = p.Range.End - 1
    For j = k To last
        manh(j) = TimNhan(tu, den, j, s)
        If manh(j) = 0 Then Exit For
        st(j) = s
        cuoi = j
        tu = s + 2
    Next j
    If cuoi < last Then          ' khong thay du: chi tin cac nhan ro rang (sau tab, nhieu dau cach, in dam)
        j = k
        Do While j <= cuoi
            If manh(j) < 2 Then Exit Do
            j = j + 1
        Loop
        cuoi = j - 1
    End If
    If cuoi < k Then Exit Function
    Cat st, k, cuoi
    TachDong = cuoi + 1
End Function

' Dap an nam ngay trong doan cau hoi
Private Function TachTrongCau(p As Object, ByVal cho As Long) As Long
    Dim st(1 To 4) As Long, j As Long, last As Long, tu As Long, den As Long, s As Long
    TachTrongCau = cho
    last = LoaiSau(p)
    If last = 1 Then Exit Function
    If last >= 2 And last <= 4 Then last = last - 1 Else last = 4
    tu = p.Range.Start
    den = p.Range.End - 1
    For j = 1 To last
        s = TimNhan(tu, den, j, st(j))
        If s = 0 Or (j = 1 And s < 2) Then Exit Function
        tu = st(j) + 2
    Next j
    NhomMoi
    Cat st, 1, last
    TachTrongCau = last + 1
End Function

Private Sub Cat(st() As Long, ByVal k1 As Long, ByVal k2 As Long)
    Dim j As Long, a As Long
    For j = k2 To k1 Step -1
        a = st(j)
        Do While LaTrang(ChuTruoc(a))
            a = a - 1
        Loop
        ' chen truoc chu cai (khong chen sau cong thuc, keo dau xuong dong lot vao cong thuc)
        doc.Range(st(j), st(j) + 1).InsertBefore vbCr
        If a < st(j) Then doc.Range(a, st(j)).Delete
        GhiNhan j, a + 1
    Next j
    gCnt(gN) = k2
End Sub

' Tim "B." trong khoang [tu, den). 0: khong co, 1: co the, 2: chac chan
Private Function TimNhan(ByVal tu As Long, ByVal den As Long, ByVal k As Long, ByRef s As Long) As Long
    Dim r As Object, m As Long, w As Long, wHet As Long, goc As Long
    If tu >= den Then Exit Function
    goc = tu
    Set r = doc.Range(tu, den)
    With r.Find
        .ClearFormatting
        .Text = "[" & Chr(64 + k) & "][.:\)]"
        .Forward = True
        .Wrap = 0
        .Format = False
        .MatchWildcards = True
    End With
    Do While r.Find.Execute
        If r.Start < tu Or r.End > den Then Exit Do
        m = DoManh(r.Start, goc, den)
        If m = 2 Then
            s = r.Start
            TimNhan = 2
            Exit Function
        ElseIf m = 1 Then
            If w = 0 Then
                w = r.Start + 1
                wHet = r.End
            ElseIf Rong(doc.Range(wHet, r.Start).Text) Then
                w = r.Start + 1        ' "... den B. B. ..." : lay chu sau
                wHet = r.End
            End If
        End If
        tu = r.End
        If tu >= den Then Exit Do
        r.SetRange tu, den
    Loop
    If w > 0 Then
        s = w - 1
        TimNhan = 1
    End If
End Function

Private Function DoManh(ByVal s As Long, ByVal tu As Long, ByVal den As Long) As Long
    Dim a As Long, c As String, n As Long, r As Object
    If doc.Range(s, s + 1).OMaths.Count > 0 Then Exit Function
    a = s
    Do While a > tu
        c = ChuTruoc(a)
        If Not LaTrang(c) Then Exit Do
        If c = vbTab Or c = Chr(11) Then n = n + 2 Else n = n + 1
        a = a - 1
    Loop
    If n >= 2 Then
        DoManh = 2
        Exit Function
    End If
    If a <= tu Then Exit Function
    Set r = doc.Range(a - 1, a)
    If n = 0 Then          ' dinh lien: chi nhan khi dung ngay sau cong thuc hoac hinh
        If r.OMaths.Count = 0 And r.InlineShapes.Count = 0 And r.Text <> "" And r.Text <> Chr(1) And r.Text <> Chr(21) Then Exit Function
    End If
    If doc.Range(s, s + 1).Font.Bold = True And r.Font.Bold = False Then
        DoManh = 2
    ElseIf s + 2 >= den Then
        DoManh = 0         ' "... tu A den B." o cuoi dong
    ElseIf Rong(doc.Range(s + 2, den).Text) Then
        DoManh = 0
    Else
        DoManh = 1
    End If
End Function

' ---------- Nhan dien chu ----------
Private Function ChuTruoc(ByVal pos As Long) As String
    If pos > 0 Then ChuTruoc = doc.Range(pos - 1, pos).Text
End Function

Public Function LaTrang(ByVal c As String) As Boolean
    If Len(c) <> 1 Then Exit Function
    Select Case AscW(c)
        Case 9, 11, 32, 160, 8194, 8195, 8201: LaTrang = True
    End Select
End Function

Public Function Rong(ByVal t As String) As Boolean
    Dim i As Long, c As String
    For i = 1 To Len(t)
        c = Mid(t, i, 1)
        If c <> vbCr And c <> vbLf Then
            If Not LaTrang(c) Then Exit Function
        End If
    Next i
    Rong = True
End Function

Private Function XoaDuoc(p As Object, ByVal t As String) As Boolean
    If p.Range.InlineShapes.Count > 0 Then Exit Function
    If p.Range.ShapeRange.Count > 0 Then Exit Function
    If p.Range.OMaths.Count > 0 Then Exit Function
    XoaDuoc = (p.Range.End - p.Range.Start = Len(t))
End Function

' So ky tu trang (hoac neo hinh) o dau doan
Public Function DemDau(ByVal t As String) As Long
    Dim i As Long, c As String
    i = 1
    Do While i <= Len(t)
        c = Mid(t, i, 1)
        If Not LaTrang(c) And c <> Chr(8) Then Exit Do
        i = i + 1
    Loop
    DemDau = i - 1
End Function

' "A." -> 1 ... "D." -> 4, khac -> 0
Public Function SoDapAn(ByVal t As String) As Long
    Dim i As Long, k As Long
    i = DemDau(t) + 1
    If Len(t) < i + 1 Then Exit Function
    k = AscW(Mid(t, i, 1)) - 64
    If k < 1 Or k > 4 Then Exit Function
    If InStr(".:)", Mid(t, i + 1, 1)) > 0 Then SoDapAn = k
End Function

Private Function LaCau(p As Object, ByVal t As String, ByRef a As Long, ByRef b As Long) As Boolean
    a = DemDau(t)
    b = NhanCau(t, a)
    If b > 0 Then
        LaCau = True
        Exit Function
    End If
    Dim ls As String
    ls = p.Range.ListFormat.ListString
    a = 0
    b = 0
    If ls <> "" Then LaCau = (NhanCau(ls, DemDau(ls)) > 0)
End Function

' Vi tri het nhan "Cau 12. " (ke ca dau cach phia sau); 0 neu khong phai
Public Function NhanCau(ByVal t As String, ByVal i As Long) As Long
    Dim n As Long, c As String, cach As Boolean, dau As Boolean
    If LCase(Mid(t, i + 1, 3)) = "câu" Then
        i = i + 3
    ElseIf LCase(Mid(t, i + 1, 4)) = "ca" & ChrW(770) & "u" Then
        i = i + 4
    Else
        Exit Function
    End If
    Do While LaTrang(Mid(t, i + 1, 1))
        i = i + 1
    Loop
    Do While Mid(t, i + 1, 1) >= "0" And Mid(t, i + 1, 1) <= "9"
        i = i + 1
        n = n + 1
    Loop
    If n = 0 Or n > 4 Then Exit Function
    Do While LaTrang(Mid(t, i + 1, 1))
        i = i + 1
        cach = True
    Loop
    Do While i < Len(t) And InStr(".:)/", Mid(t, i + 1, 1)) > 0
        i = i + 1
        dau = True
    Loop
    c = Mid(t, i + 1, 1)
    If Not dau And c <> "" And c <> vbCr Then
        If Not cach Then Exit Function
        If c <> "(" And c <> "[" Then
            If LCase(c) = c Then Exit Function      ' "Cau 1 va cau 2 dung chung..."
        End If
    End If
    Do While LaTrang(Mid(t, i + 1, 1))
        i = i + 1
    Loop
    NhanCau = i
End Function

Public Function LaPhan(ByVal t As String) As Boolean
    Dim c As String, i As Long
    t = Mid(t, DemDau(t) + 1)
    If UCase(Left(t, 4)) <> "PHẦN" Then       ' "II. TU LUAN", "B. PHAN TRAC NGHIEM"
        i = 1
        Do While i <= Len(t)
            If InStr("IVXABCD", Mid(t, i, 1)) = 0 Then Exit Do
            i = i + 1
        Loop
        If i = 1 Or i > 5 Or i >= Len(t) Then Exit Function
        If InStr(".:)-", Mid(t, i, 1)) = 0 Then Exit Function
        t = Trim(Mid(t, i + 1))
        LaPhan = (Left(t, 4) = "PHẦN" Or Left(t, 11) = "TRẮC NGHIỆM" Or Left(t, 7) = "TỰ LUẬN" Or Left(t, 12) = "TRẢ LỜI NGẮN" Or Left(t, 7) = "CÂU HỎI")
        Exit Function
    End If
    If Not LaTrang(Mid(t, 5, 1)) Then Exit Function
    c = Mid(t, 6, 1)
    If c = "" Then Exit Function
    LaPhan = (InStr("IV123456789", c) > 0)
End Function

' Dong "---- HET ----": phan sau (dap an, loi giai) khong dung toi
Public Function LaHet(ByVal t As String) As Boolean
    Dim i As Long, c As String, s As String
    If Len(t) > 120 Then Exit Function
    For i = 1 To Len(t)
        c = Mid(t, i, 1)
        If Not LaTrang(c) And InStr("-_=*.~()" & ChrW(8211) & ChrW(8212) & ChrW(8230) & vbCr, c) = 0 Then s = s & c
    Next i
    LaHet = (UCase(s) = "HẾT")
End Function

' Doan co chu ke tiep la gi: 1..4 dap an, 9 cau hoi, 0 khac
Private Function LoaiSau(p As Object) As Long
    Dim q As Object, t As String, a As Long, b As Long
    Set q = p.Next
    Do While Not q Is Nothing
        If q.Range.Tables.Count > 0 Then Exit Function
        t = q.Range.Text
        If Not Rong(t) Then
            LoaiSau = SoDapAn(t)
            If LoaiSau = 0 Then
                If LaCau(q, t, a, b) Then LoaiSau = 9
            End If
            Exit Function
        End If
        Set q = q.Next
    Loop
End Function

' Vi tri trong file ung voi doan chu dau s (doan chu va vi tri co the lech nhau khi co field)
Private Function SauChu(ByVal ps As Long, ByVal s As String) As Long
    Dim x As Long, e As Long
    SauChu = ps
    If s = "" Then Exit Function
    x = ps + Len(s)
    If doc.Range(ps, x).Text = s Then
        SauChu = x
        Exit Function
    End If
    e = doc.Range(ps, ps).Paragraphs(1).Range.End - 1
    If e > ps + 400 Then e = ps + 400
    For x = ps + 1 To e
        If doc.Range(ps, x).Text = s Then
            SauChu = x
            Exit Function
        End If
    Next x
    SauChu = -1
End Function

' ---------- Buoc 2: danh so cau ----------
Private Function MauDanhSo(ByVal tabPt As Single) As Object
    Dim lt As Object, x As Object
    For Each x In doc.ListTemplates
        If x.Name = LIST_NAME Then Set lt = x
    Next x
    If lt Is Nothing Then
        Set lt = doc.ListTemplates.Add(True)
        lt.Name = LIST_NAME
    End If
    With lt.ListLevels(1)
        .NumberFormat = "Câu %1."
        .NumberStyle = 0
        .TrailingCharacter = 0
        .Alignment = 0
        .NumberPosition = 0
        .TextPosition = 0
        .TabPosition = tabPt
        .ResetOnHigher = 0
        .StartAt = 1
        With .Font
            .Bold = True
            .Italic = False
            .Underline = 0
            .Color = BLUE
        End With
    End With
    Set MauDanhSo = lt
End Function

Private Sub DanhSo(ByVal theoPhan As Boolean)
    Dim lt As Object, i As Long, p As Object, mk As Object, tabPt As Single, co As Single, dau As Boolean, so As Long, f As Object
    Set p = doc.Range(qR(1).Start, qR(1).Start).Paragraphs(1)
    co = p.Range.Characters(1).Font.Size
    If co < 6 Or co > 40 Then co = 12
    tabPt = co * (2.8 + 0.5 * Len(CStr(qN)))
    If tabPt < 42.5 Then tabPt = 42.5
    Set lt = MauDanhSo(tabPt)
    For i = 1 To qN
        Set p = doc.Range(qR(i).Start, qR(i).Start).Paragraphs(1)
        dau = (i = 1)
        If theoPhan And i > 1 Then
            If qPart(i) <> qPart(i - 1) Then dau = True
        End If
        If dau Then so = 1 Else so = so + 1
        ' so cau lay font va co chu cua dau doan
        Set f = p.Range.Characters(1).Font
        If p.Range.Characters(1).OMaths.Count = 0 And p.Range.End - p.Range.Start > 1 Then
            Set mk = doc.Range(p.Range.End - 1, p.Range.End)
            If f.Name <> "" Then mk.Font.Name = f.Name
            If f.Size > 1 And f.Size < 200 Then mk.Font.Size = f.Size
        End If
        p.Range.ListFormat.ApplyListTemplate lt, Not dau, 0, 2
        If dau And p.Range.ListFormat.ListValue <> 1 Then p.Range.ListFormat.ApplyListTemplate lt, False, 2, 2
        If p.Range.ListFormat.ListValue <> so Then saiSo = saiSo + 1
        With p.Format
            .LeftIndent = 0
            .RightIndent = 0
            .FirstLineIndent = 0
            .TabStops.ClearAll
            .TabStops.Add tabPt, 0, 0
            .Alignment = 3
        End With
    Next i
End Sub

' ---------- Buoc 3: dap an ----------
Private Sub DinhDangNhom(ByVal g As Long)
    Dim i As Long, nDo As Long, nGach As Long, giuDo As Boolean, giuGach As Boolean, s As Long, e As Long, n As Long
    Dim r As Object, p As Object, laDo As Boolean, laGach As Boolean
    For i = 1 To gCnt(g)
        If gLab(i, g).Font.Color = RED Then nDo = nDo + 1
        If gLab(i, g).Font.Underline <> 0 Then nGach = nGach + 1
    Next i
    ' nhan to do / gach chan rieng la dau dap an dung cua giao vien -> giu lai
    giuDo = nDo < gCnt(g)
    giuGach = nGach < gCnt(g)
    For i = 1 To gCnt(g)
        s = gLab(i, g).Start
        laDo = giuDo And gLab(i, g).Font.Color = RED
        laGach = giuGach And gLab(i, g).Font.Underline <> 0
        If doc.Range(s + 1, s + 2).Text <> "." Then doc.Range(s + 1, s + 2).Text = "."
        ' dung mot dau cach sau nhan
        Set p = doc.Range(s, s).Paragraphs(1)
        n = 0
        Do While s + 2 + n < p.Range.End - 1
            If Not LaTrang(doc.Range(s + 2 + n, s + 3 + n).Text) Then Exit Do
            n = n + 1
        Loop
        If n = 0 Then
            doc.Range(s, s + 2).InsertAfter " "
        Else
            If n > 1 Then doc.Range(s + 3, s + 2 + n).Delete
            If doc.Range(s + 2, s + 3).Text <> " " Then doc.Range(s + 2, s + 3).Text = " "
        End If
        Set r = doc.Range(s, s + 2)
        If r.Font.Name = "Cambria Math" Then r.Font.Name = doc.Styles(-1).Font.Name
        r.Font.Bold = True
        r.Font.Italic = False
        r.Font.Color = IIf(laDo, RED, BLUE)
        r.Font.Underline = IIf(laGach, 1, 0)
        With doc.Range(s + 2, s + 3).Font
            .Bold = False
            .Underline = 0
        End With
        gLab(i, g).SetRange s, s + 2
        ' bo dau cach, tab thua o cuoi dong
        Set p = doc.Range(s, s).Paragraphs(1)
        e = p.Range.End - 1
        Do While e > s + 3
            If Not LaTrang(ChuTruoc(e)) Then Exit Do
            e = e - 1
        Loop
        If e < p.Range.End - 1 Then doc.Range(e, p.Range.End - 1).Delete
        DinhDangDong doc.Range(s, s).Paragraphs(1), 1, 0
    Next i
End Sub

Private Function Thut() As Single
    Thut = CentimetersToPoints(0.5)
End Function

Private Function BeRong(ByVal pos As Long) As Single
    With doc.Range(pos, pos).Sections(1).PageSetup
        If .TextColumns.Count > 1 Then
            BeRong = .TextColumns(1).Width
        Else
            BeRong = .PageWidth - .LeftMargin - .RightMargin
            If .GutterPos <> 1 Then BeRong = BeRong - .Gutter
        End If
    End With
End Function

Private Sub DinhDangDong(p As Object, ByVal cot As Long, ByVal w As Single)
    Dim i As Long
    With p.Format
        .LeftIndent = Thut()
        .RightIndent = 0
        .FirstLineIndent = 0
        .TabStops.ClearAll
        For i = 1 To cot - 1
            .TabStops.Add Thut() + i * w / cot, 0, 0
        Next i
        .Alignment = 3
    End With
End Sub

Private Function CungDong(ByVal a As Long, ByVal b As Long) As Boolean
    CungDong = (doc.Range(a, a).Information(10) = doc.Range(b, b).Information(10)) And (doc.Range(a, a).Information(3) = doc.Range(b, b).Information(3))
End Function

' Be rong that cua dap an tren trang (tinh ca cong thuc, hinh); 9999 neu dai qua mot dong
Private Function DoRong(ByVal s As Long) As Single
    Dim e As Long, x1 As Single, x2 As Single
    e = doc.Range(s, s).Paragraphs(1).Range.End - 1
    DoRong = 9999
    If Not CungDong(s, e) Then Exit Function
    x1 = doc.Range(s, s).Information(5)
    x2 = doc.Range(e, e).Information(5)
    If x1 < 0 Or x2 <= x1 Then Exit Function
    DoRong = x2 - x1
End Function

Private Sub CanhCot()
    Dim g As Long, i As Long, w As Single, d As Single, c As Long, r As Long, lap As Long, sua As Boolean
    Dim o4 As Boolean, o2 As Boolean
    If gN = 0 Then Exit Sub
    On Error Resume Next
    If ActiveWindow.View.Type <> 3 Then ActiveWindow.View.Type = 3
    On Error GoTo 0
    doc.Repaginate
    ' do het truoc, roi moi gop dong
    For g = 1 To gN
        gCols(g) = 1
        If gCnt(g) >= 2 And Not gSplit(g) Then
            w = BeRong(gLab(1, g).Start)
            o4 = True
            o2 = True
            For i = 1 To gCnt(g)
                d = DoRong(gLab(i, g).Start)
                If i < 4 Then
                    If d + GAP_PT > w / 4 Then o4 = False
                Else
                    If d > w / 4 - Thut() Then o4 = False
                End If
                If i Mod 2 = 1 Then
                    If d + GAP_PT > w / 2 Then o2 = False
                Else
                    If d > w / 2 - Thut() Then o2 = False
                End If
            Next i
            If o4 Then
                gCols(g) = 4
            ElseIf o2 Then
                gCols(g) = 2
            End If
        End If
    Next g
    For g = 1 To gN
        If gCols(g) > 1 Then XepCot g, gCols(g)
    Next g
    ' kiem tra lai: dong nao bi tran (vi du co hinh ben canh) thi giam so cot
    For lap = 1 To 2
        doc.Repaginate
        sua = False
        For g = 1 To gN
            c = gCols(g)
            If c > 1 Then
                For i = 1 To gCnt(g) Step c
                    r = doc.Range(gLab(i, g).Start, gLab(i, g).Start).Paragraphs(1).Range.End - 1
                    If Not CungDong(gLab(i, g).Start, r) Then
                        gCols(g) = c \ 2
                        sua = True
                        Exit For
                    End If
                Next i
            End If
            If gCols(g) <> c Then XepCot g, gCols(g)
        Next g
        If Not sua Then Exit For
    Next lap
End Sub

' Noi cac dap an bang tab (cung dong) hoac xuong dong, moi lan thay dung mot ky tu
Private Sub XepCot(ByVal g As Long, ByVal cot As Long)
    Dim i As Long, s As Long, muon As String, w As Single
    For i = 2 To gCnt(g)
        s = gLab(i, g).Start
        If (i - 1) Mod cot = 0 Then muon = vbCr Else muon = vbTab
        If doc.Range(s - 1, s).Text <> muon Then
            doc.Range(s, s + 1).InsertBefore muon
            doc.Range(s, s + 1).Font.Underline = 0
            doc.Range(s - 1, s).Delete
            gLab(i, g).SetRange s, s + 2
        End If
    Next i
    w = BeRong(gLab(1, g).Start)
    For i = 1 To gCnt(g) Step cot
        DinhDangDong doc.Range(gLab(i, g).Start, gLab(i, g).Start).Paragraphs(1), cot, w
    Next i
End Sub

' ---------- Tien ich ----------
Public Sub Bao(ByVal s As String, ByVal kieu As Long)
    Dim t As String
    t = "Chuẩn hóa đề trắc nghiệm"
    #If Mac Then
        MsgBox KhongDau(s), kieu, KhongDau(t)
    #Else
        s = Replace(s, vbCr, vbCrLf)
        MessageBoxW 0, StrPtr(s), StrPtr(t), kieu Or &H12000
    #End If
End Sub

Public Function HoiCoKhong(ByVal s As String) As Boolean
    Dim t As String
    t = "Trộn đề"
    #If Mac Then
        HoiCoKhong = (MsgBox(KhongDau(s), 36, KhongDau(t)) = 6)
    #Else
        HoiCoKhong = (MessageBoxW(0, StrPtr(s), StrPtr(t), &H12024) = 6)
    #End If
End Function

' Hop thoai cua VBA tren Mac khong chac hien duoc chu tieng Viet, nen bo dau
Public Function KhongDau(ByVal s As String) As String
    Dim v As Variant, i As Long
    For Each v In Array("aàáảãạăằắẳẵặâầấẩẫậ", "eèéẻẽẹêềếểễệ", "iìíỉĩị", "oòóỏõọôồốổỗộơờớởỡợ", "uùúủũụưừứửữự", "yỳýỷỹỵ", "dđ")
        For i = 2 To Len(v)
            s = Replace(s, Mid(v, i, 1), Left(v, 1))
            s = Replace(s, UCase(Mid(v, i, 1)), UCase(Left(v, 1)))
        Next i
    Next v
    KhongDau = s
End Function

' "C\u00E2u" -> chu tieng Viet
Public Function U(ByVal s As String) As String
    Dim i As Long
    i = InStr(s, "\u")
    Do While i > 0
        U = U & Left(s, i - 1) & ChrW(CLng("&H" & Mid(s, i + 2, 4)))
        s = Mid(s, i + 6)
        i = InStr(s, "\u")
    Loop
    U = U & s
End Function
