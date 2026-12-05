Attribute VB_Name = "modDashboard"
Option Explicit

' ============================================================
'  XUAT DU LIEU CHO DASHBOARD CONG NO & DOANH THU - AN KHANH
'  - Doc bang CONGNO (sheet CONGNO) va bang TongHop (sheet TongHop)
'  - Ghi ra file dashboard_data.txt (UTF-8, phan cach bang Tab)
'    cung thu muc voi file Excel nay
'  - Sau do mo trang capnhat.html de kiem tra + ma hoa -> data.enc
'  Luu y: bam Data > Refresh All truoc khi chay macro nay.
' ============================================================

Public Sub XuatDuLieuDashboard()
    Dim loC As ListObject, loT As ListObject
    Dim lines() As String, n As Long
    Dim outPath As String, t0 As Double
    Dim soDongT As Long

    On Error GoTo Loi
    t0 = Timer
    Set loC = ThisWorkbook.Worksheets("CONGNO").ListObjects("CONGNO")
    Set loT = ThisWorkbook.Worksheets("TongHop").ListObjects("TongHop")

    Application.ScreenUpdating = False
    Application.Calculate

    ReDim lines(0 To loC.ListRows.Count + loT.ListRows.Count + 20)
    n = 0
    lines(n) = "#AKDATA" & vbTab & "1": n = n + 1
    lines(n) = "#XUAT" & vbTab & Format$(Now, "yyyy\-mm\-dd hh\:nn"): n = n + 1
    lines(n) = "#CONGNO_TU" & vbTab & CellText(ThisWorkbook.Worksheets("CONGNO").Range("C1").Value): n = n + 1
    lines(n) = "#CONGNO_DEN" & vbTab & CellText(ThisWorkbook.Worksheets("CONGNO").Range("E1").Value): n = n + 1
    lines(n) = "#FILE" & vbTab & CleanText(ThisWorkbook.Name): n = n + 1

    lines(n) = "#BANG" & vbTab & "CONGNO": n = n + 1
    AppendTable loC, lines, n

    lines(n) = "#BANG" & vbTab & "TongHop": n = n + 1
    soDongT = n
    AppendTable loT, lines, n
    soDongT = n - soDongT - 1

    lines(n) = "#HET": n = n + 1
    ReDim Preserve lines(0 To n - 1)

    outPath = ThisWorkbook.Path
    If outPath = "" Or LCase$(Left$(outPath, 4)) = "http" Then
        outPath = Environ$("USERPROFILE") & "\Downloads"
    End If
    outPath = outPath & "\dashboard_data.txt"

    WriteUtf8 outPath, Join(lines, vbCrLf)

    Application.ScreenUpdating = True
    MsgBox "Da xuat du lieu dashboard." & vbCrLf & _
           "So dong TongHop: " & soDongT & vbCrLf & _
           "Thoi gian: " & Format$(Timer - t0, "0.0") & " giay" & vbCrLf & vbCrLf & _
           "File: " & outPath & vbCrLf & vbCrLf & _
           "Buoc tiep: mo trang capnhat.html, chon file nay, nhap mat khau de tao data.enc.", _
           vbInformation, "Dashboard cong no"
    Exit Sub
Loi:
    Application.ScreenUpdating = True
    MsgBox "Loi khi xuat du lieu: " & Err.Description, vbCritical, "Dashboard cong no"
End Sub

' Ghi tieu de + cac dong co du lieu (bo qua dong trong o cot dau)
Private Sub AppendTable(ByVal lo As ListObject, ByRef lines() As String, ByRef n As Long)
    Dim hdr As Variant, body As Variant
    Dim r As Long, c As Long, nC As Long
    Dim cells() As String

    hdr = lo.HeaderRowRange.Value
    nC = UBound(hdr, 2)
    ReDim cells(0 To nC - 1)
    For c = 1 To nC
        cells(c - 1) = CleanText(hdr(1, c))
    Next c
    lines(n) = Join(cells, vbTab): n = n + 1

    If lo.DataBodyRange Is Nothing Then Exit Sub
    body = lo.DataBodyRange.Value
    For r = 1 To UBound(body, 1)
        If Len(CellText(body(r, 1))) > 0 Then
            For c = 1 To nC
                cells(c - 1) = CellText(body(r, c))
            Next c
            lines(n) = Join(cells, vbTab): n = n + 1
        End If
    Next r
End Sub

Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            CellText = Format$(v, "yyyy\-mm\-dd")
        Case vbDouble, vbSingle, vbCurrency, vbDecimal, vbInteger, vbLong, vbByte
            CellText = Trim$(Str$(v))
        Case vbBoolean
            If v Then CellText = "TRUE" Else CellText = "FALSE"
        Case Else
            CellText = CleanText(v)
    End Select
End Function

Private Function CleanText(ByVal v As Variant) As String
    Dim s As String
    s = CStr(v)
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    CleanText = Trim$(s)
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile path, 2
    st.Close
End Sub
