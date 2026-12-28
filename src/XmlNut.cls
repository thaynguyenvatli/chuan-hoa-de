Option Explicit

' Nut XML toi gian, cung ten ham voi MSXML, dung tren Mac (Mac khong co MSXML).
' Noi dung giu nguyen dang chu goc, chi tach ra nut con khi can den.

Public nodeName As String
Private tt As String             ' thuoc tinh dang chu goc, ke ca dau cach dau
Private ruot As String           ' noi dung dang chu goc khi chua mo
Private daMo As Boolean
Private mCha As Object, mSau As Object, mTruoc As Object, mDau As Object, mCuoi As Object

Public Sub Nap(ByVal ten As String, ByVal thuoc As String, ByVal noi As String)
    nodeName = ten
    tt = thuoc
    ruot = noi
    daMo = False
End Sub

Public Property Get nodeType() As Long
    nodeType = IIf(nodeName = "#comment", 8, 1)
End Property

Public Property Get parentNode() As Object
    Set parentNode = mCha
End Property

Public Property Get nextSibling() As Object
    Set nextSibling = mSau
End Property

Public Property Get firstChild() As Object
    Mo
    Set firstChild = mDau
End Property

Public Property Get childNodes() As Collection
    Dim c As Object, ds As Collection
    Mo
    Set ds = New Collection
    Set c = mDau
    Do While Not c Is Nothing
        ds.Add c
        Set c = c.nextSibling
    Loop
    Set childNodes = ds
End Property

Public Sub DatLienKet(ByVal pCha As Object, ByVal pTruoc As Object, ByVal pSau As Object)
    Set mCha = pCha
    Set mTruoc = pTruoc
    Set mSau = pSau
End Sub

Public Sub DatSau(ByVal n As Object)
    Set mSau = n
End Sub

Public Sub DatTruoc(ByVal n As Object)
    Set mTruoc = n
End Sub

Public Property Get previousSibling() As Object
    Set previousSibling = mTruoc
End Property

Public Function removeChild(ByVal n As Object) As Object
    Dim a As Object, b As Object
    Set a = n.previousSibling
    Set b = n.nextSibling
    If a Is Nothing Then Set mDau = b Else a.DatSau b
    If b Is Nothing Then Set mCuoi = a Else b.DatTruoc a
    n.DatLienKet Nothing, Nothing, Nothing
    Set removeChild = n
End Function

Public Function appendChild(ByVal n As Object) As Object
    Mo
    If Not n.parentNode Is Nothing Then n.parentNode.removeChild n
    n.DatLienKet Me, mCuoi, Nothing
    If mCuoi Is Nothing Then Set mDau = n Else mCuoi.DatSau n
    Set mCuoi = n
    Set appendChild = n
End Function

Public Function insertBefore(ByVal n As Object, ByVal moc As Object) As Object
    Dim a As Object
    Mo
    If Not n.parentNode Is Nothing Then n.parentNode.removeChild n
    Set a = moc.previousSibling
    n.DatLienKet Me, a, moc
    moc.DatTruoc n
    If a Is Nothing Then Set mDau = n Else a.DatSau n
    Set insertBefore = n
End Function

Public Function replaceChild(ByVal moi As Object, ByVal cu As Object) As Object
    insertBefore moi, cu
    removeChild cu
    Set replaceChild = cu
End Function

Public Function cloneNode(ByVal ca As Boolean) As Object
    Dim n As XmlNut
    Set n = New XmlNut
    n.Nap nodeName, tt, IIf(ca, XuatRuot(), "")
    Set cloneNode = n
End Function

Public Property Get Text() As String
    Dim c As Object, t As String
    If Not daMo And InStr(ruot, "<") = 0 Then
        Text = GiaiMa(ruot)
        Exit Property
    End If
    Mo
    Set c = mDau
    Do While Not c Is Nothing
        t = t & c.Text
        Set c = c.nextSibling
    Loop
    Text = t
End Property

Public Property Let Text(ByVal s As String)
    Set mDau = Nothing
    Set mCuoi = Nothing
    daMo = False
    ruot = MaHoa(s)
End Property

Public Function getAttribute(ByVal t As String) As String
    Dim i As Long, j As Long
    i = InStr(tt, " " & t & "=""")
    If i = 0 Then Exit Function
    i = i + Len(t) + 3
    j = InStr(i, tt, """")
    getAttribute = GiaiMa(Mid(tt, i, j - i))
End Function

Public Sub setAttribute(ByVal t As String, ByVal v As String)
    Dim i As Long, j As Long
    i = InStr(tt, " " & t & "=""")
    If i = 0 Then
        tt = tt & " " & t & "=""" & Replace(MaHoa(v), """", "&quot;") & """"
    Else
        i = i + Len(t) + 3
        j = InStr(i, tt, """")
        tt = Left(tt, i - 1) & Replace(MaHoa(v), """", "&quot;") & Mid(tt, j)
    End If
End Sub

' Gom moi nut con chau co ten trong ds ("w:p,w:br") vao kq, theo thu tu trong van ban
Public Sub Tim(ByVal ds As String, ByVal kq As Collection)
    Dim c As Object, ten() As String, i As Long, co As Boolean
    If Not daMo Then
        ten = Split(ds, ",")
        For i = 0 To UBound(ten)
            If InStr(ruot, "<" & ten(i)) > 0 Then co = True
        Next i
        If Not co Then Exit Sub
        Mo
    End If
    Set c = mDau
    Do While Not c Is Nothing
        If InStr("," & ds & ",", "," & c.nodeName & ",") > 0 Then kq.Add c
        c.Tim ds, kq
        Set c = c.nextSibling
    Loop
End Sub

Public Function Xuat() As String
    Dim kq As Collection
    Set kq = New Collection
    GhiRa kq
    Xuat = Noi(kq)
End Function

Private Function XuatRuot() As String
    Dim kq As Collection
    Set kq = New Collection
    GhiRuot kq
    XuatRuot = Noi(kq)
End Function

Private Function Noi(ByVal kq As Collection) As String
    Dim m() As String, i As Long, v As Variant
    If kq.Count = 0 Then Exit Function
    ReDim m(1 To kq.Count)
    For Each v In kq
        i = i + 1
        m(i) = v
    Next v
    Noi = Join(m, "")
End Function

' Ghi nut nay thanh cac manh chu noi tiep nhau trong kq
Public Sub GhiRa(ByVal kq As Collection)
    If nodeName = "#comment" Then Exit Sub
    If nodeName = "#document" Then
        GhiRuot kq
    ElseIf (daMo And mDau Is Nothing) Or (Not daMo And ruot = "") Then
        kq.Add "<" & nodeName & tt & "/>"
    Else
        kq.Add "<" & nodeName & tt & ">"
        GhiRuot kq
        kq.Add "</" & nodeName & ">"
    End If
End Sub

Private Sub GhiRuot(ByVal kq As Collection)
    Dim c As Object
    If Not daMo Then
        If ruot <> "" Then kq.Add ruot
        Exit Sub
    End If
    Set c = mDau
    Do While Not c Is Nothing
        c.GhiRa kq
        Set c = c.nextSibling
    Loop
End Sub

' Cat cac lien ket vong de VBA giai phong bo nho
Public Sub Huy()
    Dim c As Object, k As Object
    Set c = mDau
    Do While Not c Is Nothing
        Set k = c.nextSibling
        c.Huy
        c.DatLienKet Nothing, Nothing, Nothing
        Set c = k
    Loop
    Set mDau = Nothing
    Set mCuoi = Nothing
End Sub

Private Sub Mo()
    Dim i As Long, j As Long, k As Long, L As Long, ten As String, th As String, n As XmlNut, dong As Boolean
    If daMo Then Exit Sub
    daMo = True
    L = Len(ruot)
    i = InStr(ruot, "<")
    Do While i > 0
        If Mid(ruot, i, 4) = "<!--" Then
            k = InStr(i, ruot, "-->") + 3
        ElseIf Mid(ruot, i, 2) = "<?" Then
            k = InStr(i, ruot, "?>") + 2
        Else
            j = HetThe(i)
            dong = (Mid(ruot, j - 1, 1) = "/")
            th = Mid(ruot, i + 1, j - i - 1)
            If dong Then th = Left(th, Len(th) - 1)
            k = InStr(th, " ")
            If k = 0 Then
                ten = th
                th = ""
            Else
                ten = Left(th, k - 1)
                th = RTrim(Mid(th, k))
            End If
            Set n = New XmlNut
            If dong Then
                n.Nap ten, th, ""
                k = j + 1
            Else
                k = TheDong(ten, j + 1)
                n.Nap ten, th, Mid(ruot, j + 1, k - j - 1)
                k = k + Len(ten) + 3
            End If
            n.DatLienKet Me, mCuoi, Nothing
            If mCuoi Is Nothing Then Set mDau = n Else mCuoi.DatSau n
            Set mCuoi = n
        End If
        If k > L Then Exit Do
        i = InStr(k, ruot, "<")
    Loop
    ruot = ""
End Sub

' Vi tri dau ">" ket thuc the bat dau tai i (bo qua ">" nam trong thuoc tinh)
Private Function HetThe(ByVal i As Long) As Long
    Dim p As Long, q As Long, r As Long
    p = InStr(i, ruot, ">")
    q = InStr(i, ruot, """")
    Do While q > 0 And q < p
        r = InStr(q + 1, ruot, """")
        If r > p Then p = InStr(r + 1, ruot, ">")
        q = InStr(r + 1, ruot, """")
    Loop
    HetThe = p
End Function

' Vi tri "</ten>" ung voi the da mo, noi dung bat dau tai i
Private Function TheDong(ByVal ten As String, ByVal i As Long) As Long
    Dim sau As Long, d As Long, m As Long, j As Long, c As String
    sau = 1
    d = InStr(i, ruot, "</" & ten & ">")
    m = InStr(i, ruot, "<" & ten)
    Do
        If d = 0 Then Err.Raise 1002, , "XML: " & ten
        If m > 0 And m < d Then
            c = Mid(ruot, m + Len(ten) + 1, 1)
            If c = " " Or c = ">" Or c = "/" Then
                j = HetThe(m)
                If Mid(ruot, j - 1, 1) <> "/" Then sau = sau + 1
                m = InStr(j, ruot, "<" & ten)
            Else
                m = InStr(m + 1, ruot, "<" & ten)
            End If
        Else
            sau = sau - 1
            If sau = 0 Then Exit Do
            d = InStr(d + 1, ruot, "</" & ten & ">")
        End If
    Loop
    TheDong = d
End Function

Private Function MaHoa(ByVal s As String) As String
    MaHoa = Replace(Replace(Replace(s, "&", "&amp;"), "<", "&lt;"), ">", "&gt;")
End Function

Private Function GiaiMa(ByVal s As String) As String
    Dim i As Long, j As Long, t As String
    If InStr(s, "&") = 0 Then
        GiaiMa = s
        Exit Function
    End If
    i = InStr(s, "&#")
    Do While i > 0
        j = InStr(i, s, ";")
        t = Mid(s, i + 2, j - i - 2)
        If LCase(Left(t, 1)) = "x" Then t = "&H" & Mid(t, 2) & "&"
        If Val(t) > 0 And Val(t) < 65536 Then s = Left(s, i - 1) & ChrW(CLng(Val(t))) & Mid(s, j + 1)
        i = InStr(i + 1, s, "&#")
    Loop
    s = Replace(Replace(Replace(s, "&lt;", "<"), "&gt;", ">"), "&quot;", """")
    GiaiMa = Replace(Replace(s, "&apos;", "'"), "&amp;", "&")
End Function
