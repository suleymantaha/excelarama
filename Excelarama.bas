Attribute VB_Name = "Excelarama"
Option Explicit

Private gTargetWb As Workbook
Private Const CONFIG_NAME As String = "ExcelaramaConfigured"

 

Public Sub Excelarama_Setup()
Dim ok As Boolean
If Application.Workbooks.Count = 0 Then Exit Sub
Set gTargetWb = Application.ActiveWorkbook
ok = CanAccessVBProject()
If Not ok Then
MsgBox "VBA proje erişim izni kapalı. Excel Seçenekler > Güven Merkezi > Güven Merkezi Ayarları > Geliştiriciler için Makro Ayarları içinde 'VBA proje nesne modeline güvenilen erişim' seçeneğini etkinleştirin.", vbCritical
Exit Sub
End If
If Not IsWorkbookConfigured(gTargetWb) Then
EnsureExcelaramaForm
MarkWorkbookConfigured gTargetWb
End If
Application.OnKey "^+f", "Excelarama_Show"
Excelarama_AddContextMenu
End Sub

Public Sub Excelarama_StartProject()
If Application.Workbooks.Count = 0 Then
MsgBox "Aktif çalışma kitabı bulunamadı.", vbExclamation
Exit Sub
End If
Set gTargetWb = Application.ActiveWorkbook
Excelarama_Setup
End Sub

Public Sub Excelarama_Show()
Dim f As Object
If gTargetWb Is Nothing Then Set gTargetWb = Application.ActiveWorkbook
If Application.ActiveWorkbook Is Nothing Then Exit Sub
If Not Application.ActiveWorkbook Is gTargetWb Then
MsgBox "Bu özellik sadece proje başlatılan aktif çalışma kitabında çalışır.", vbExclamation
Exit Sub
End If
On Error Resume Next
Set f = VBA.UserForms.Add("ExcelaramaForm")
On Error GoTo 0
If Not f Is Nothing Then
f.Show vbModeless
Else
Excelarama_Setup
On Error Resume Next
Set f = VBA.UserForms.Add("ExcelaramaForm")
On Error GoTo 0
If Not f Is Nothing Then f.Show vbModeless
End If
End Sub

Private Function CanAccessVBProject() As Boolean
On Error Resume Next
Dim n As String
n = Application.ActiveWorkbook.VBProject.Name
CanAccessVBProject = (Err.Number = 0)
Err.Clear
On Error GoTo 0
End Function

Private Sub Excelarama_AddContextMenu()
Dim cb As Object, btn As Object
Set cb = Application.CommandBars("Cell")
On Error Resume Next
cb.Controls("Gelişmiş Arama").Delete
On Error GoTo 0
Set btn = cb.Controls.Add(Type:=1, Temporary:=True)
btn.Caption = "Gelişmiş Arama"
btn.OnAction = "Excelarama_Show"
End Sub

Private Sub HidePersonalIfVisible()
Dim wb As Workbook
On Error Resume Next
Set wb = Application.Workbooks("PERSONAL.XLSB")
If Not wb Is Nothing Then
Dim w As Window
For Each w In wb.Windows
w.Visible = False
Next w
End If
On Error GoTo 0
End Sub

Private Sub EnsureExcelaramaForm()
Dim wb As Workbook
Dim vbp As Object
Dim vbc As Object
Dim uf As Object
Dim exists As Boolean
Dim i As Long
Set wb = Application.ActiveWorkbook
Set vbp = wb.VBProject
exists = False
For i = 1 To vbp.VBComponents.Count
If vbp.VBComponents(i).Name = "ExcelaramaForm" Then exists = True: Exit For
Next i
If Not exists Then
Set vbc = vbp.VBComponents.Add(3)
vbc.Name = "ExcelaramaForm"
Set uf = vbc.Designer
uf.Caption = "Gelismis Arama"
uf.Width = 800
uf.Height = 600
Dim txt As Object, btnS As Object, lst As Object, lbl As Object
Dim frm As Object, chkCols As Object, chkRows As Object, btnT As Object, btnC As Object
Set txt = uf.Controls.Add("Forms.TextBox.1", "txtQuery", True)
txt.Left = 12
txt.Top = 12
txt.Width = 420
txt.Height = 22
Set btnS = uf.Controls.Add("Forms.CommandButton.1", "btnSearch", True)
btnS.Left = 444
btnS.Top = 12
btnS.Width = 100
btnS.Height = 24
btnS.Caption = "Ara"
Set chkCols = uf.Controls.Add("Forms.CheckBox.1", "chkAllColumns", True)
chkCols.Left = 12
chkCols.Top = 44
chkCols.Width = 150
chkCols.Height = 18
chkCols.Caption = "Tum Basliklari Sec"
Set chkRows = uf.Controls.Add("Forms.CheckBox.1", "chkAllRows", True)
chkRows.Left = 170
chkRows.Top = 44
chkRows.Width = 140
chkRows.Height = 18
chkRows.Caption = "Tum Satirlari Sec"
Set frm = uf.Controls.Add("Forms.Frame.1", "frmHeaders", True)
frm.Left = 12
frm.Top = 70
frm.Width = 760
frm.Height = 60
frm.Caption = "Başlıklar"
Set lst = uf.Controls.Add("Forms.ListBox.1", "lstResults", True)
lst.Left = 12
lst.Top = 140
lst.Width = 760
lst.Height = 360
lst.MultiSelect = 1
Set btnT = uf.Controls.Add("Forms.CommandButton.1", "btnTransfer", True)
btnT.Left = 12
btnT.Top = 506
btnT.Width = 140
btnT.Height = 26
btnT.Caption = "Secilenleri Aktar"
Set btnC = uf.Controls.Add("Forms.CommandButton.1", "btnClose", True)
btnC.Left = 160
btnC.Top = 506
btnC.Width = 100
btnC.Height = 26
btnC.Caption = "Kapat"
Set lbl = uf.Controls.Add("Forms.Label.1", "lblStatus", True)
lbl.Left = 12
lbl.Top = 536
lbl.Width = 760
lbl.Height = 20
lbl.Caption = ""
Dim code As String
code = GetExcelaramaFormCode()
vbc.CodeModule.AddFromString code
End If
If exists Then
Set vbc = vbp.VBComponents("ExcelaramaForm")
Dim cm As Object
Set cm = vbc.CodeModule
Dim total As Long
total = cm.CountOfLines
Dim buf As String
If total > 0 Then buf = cm.Lines(1, total)
If total = 0 Or InStr(1, buf, "UserForm_Initialize", vbTextCompare) = 0 Or InStr(1, buf, "btnSearch_Click", vbTextCompare) = 0 Then
If total > 0 Then cm.DeleteLines 1, total
Dim code2 As String
code2 = GetExcelaramaFormCode()
vbc.CodeModule.AddFromString code2
End If
 Dim d As Object
 Set d = vbc.Designer
 d.Caption = "Gelismis Arama"
 Dim fTxt As Object, fBtnS As Object, fChkC As Object, fChkR As Object
 Dim fFrm As Object, fLst As Object, fBtnT As Object, fBtnC As Object, fLbl As Object
 On Error Resume Next
 Set fTxt = d.Controls("txtQuery")
 Set fBtnS = d.Controls("btnSearch")
 Set fChkC = d.Controls("chkAllColumns")
 Set fChkR = d.Controls("chkAllRows")
 Set fFrm = d.Controls("frmHeaders")
 Set fLst = d.Controls("lstResults")
 Set fBtnT = d.Controls("btnTransfer")
 Set fBtnC = d.Controls("btnClose")
 Set fLbl = d.Controls("lblStatus")
 On Error GoTo 0
 If fTxt Is Nothing Then Set fTxt = d.Controls.Add("Forms.TextBox.1", "txtQuery", True)
 fTxt.Left = 12: fTxt.Top = 12: fTxt.Width = 420: fTxt.Height = 22
 If fBtnS Is Nothing Then Set fBtnS = d.Controls.Add("Forms.CommandButton.1", "btnSearch", True)
 fBtnS.Left = 444: fBtnS.Top = 12: fBtnS.Width = 100: fBtnS.Height = 24: fBtnS.Caption = "Ara"
 If fChkC Is Nothing Then Set fChkC = d.Controls.Add("Forms.CheckBox.1", "chkAllColumns", True)
 fChkC.Left = 12: fChkC.Top = 44: fChkC.Width = 150: fChkC.Height = 18: fChkC.Caption = "Tum Basliklari Sec"
 If fChkR Is Nothing Then Set fChkR = d.Controls.Add("Forms.CheckBox.1", "chkAllRows", True)
 fChkR.Left = 170: fChkR.Top = 44: fChkR.Width = 140: fChkR.Height = 18: fChkR.Caption = "Tum Satirlari Sec"
 If fFrm Is Nothing Then Set fFrm = d.Controls.Add("Forms.Frame.1", "frmHeaders", True)
 fFrm.Left = 12: fFrm.Top = 70: fFrm.Width = 760: fFrm.Height = 60: fFrm.Caption = "Basliklar"
 If fLst Is Nothing Then Set fLst = d.Controls.Add("Forms.ListBox.1", "lstResults", True)
 fLst.Left = 12: fLst.Top = 140: fLst.Width = 760: fLst.Height = 360: fLst.MultiSelect = 1
 If fBtnT Is Nothing Then Set fBtnT = d.Controls.Add("Forms.CommandButton.1", "btnTransfer", True)
 fBtnT.Left = 12: fBtnT.Top = 506: fBtnT.Width = 140: fBtnT.Height = 26: fBtnT.Caption = "Secilenleri Aktar"
 If fBtnC Is Nothing Then Set fBtnC = d.Controls.Add("Forms.CommandButton.1", "btnClose", True)
 fBtnC.Left = 160: fBtnC.Top = 506: fBtnC.Width = 100: fBtnC.Height = 26: fBtnC.Caption = "Kapat"
 If fLbl Is Nothing Then Set fLbl = d.Controls.Add("Forms.Label.1", "lblStatus", True)
 fLbl.Left = 12: fLbl.Top = 536: fLbl.Width = 760: fLbl.Height = 20: fLbl.Caption = ""
End If
End Sub

Private Function IsWorkbookConfigured(wb As Workbook) As Boolean
Dim n As Name
On Error Resume Next
Set n = wb.Names(CONFIG_NAME)
IsWorkbookConfigured = Not n Is Nothing
On Error GoTo 0
End Function

Private Sub MarkWorkbookConfigured(wb As Workbook)
On Error Resume Next
wb.Names.Add Name:=CONFIG_NAME, RefersTo:="=TRUE"
On Error GoTo 0
End Sub

Private Function GetExcelaramaFormCode() As String
Dim s As String
s = s & "Option Explicit" & vbCrLf
s = s & "Private headers As Variant" & vbCrLf
s = s & "Private displayData As Variant" & vbCrLf
    s = s & "Private Sub UserForm_Initialize()" & vbCrLf
    s = s & "EnsureCoreControls Me" & vbCrLf
    s = s & "Me.lblStatus.Caption = vbNullString" & vbCrLf
    s = s & "Me.lstResults.Clear" & vbCrLf
    s = s & "Me.lstResults.MultiSelect = 1" & vbCrLf
    s = s & "Me.chkAllColumns.Value = True" & vbCrLf
    s = s & "Me.chkAllRows.Value = False" & vbCrLf
    s = s & "End Sub" & vbCrLf
s = s & "Private Sub btnSearch_Click()" & vbCrLf
s = s & "Dim q As String" & vbCrLf
s = s & "q = Trim(txtQuery.Text)" & vbCrLf
s = s & "If Len(q) = 0 Then Exit Sub" & vbCrLf
s = s & "Dim dict As Object" & vbCrLf
s = s & "Set dict = CreateObject(""Scripting.Dictionary"")" & vbCrLf
s = s & "Dim res As Object" & vbCrLf
s = s & "Set res = CreateObject(""Scripting.Dictionary"")" & vbCrLf
s = s & "Dim ws As Worksheet" & vbCrLf
s = s & "Dim arr As Variant, hdr As Variant" & vbCrLf
s = s & "Dim i As Long, j As Long, m As Long" & vbCrLf
s = s & "Dim rData As Range, rHdr As Range" & vbCrLf
s = s & "Application.ScreenUpdating = False" & vbCrLf
s = s & "Application.EnableEvents = False" & vbCrLf
s = s & "Dim calc As Long" & vbCrLf
s = s & "calc = Application.Calculation" & vbCrLf
s = s & "Application.Calculation = xlCalculationManual" & vbCrLf
s = s & "For Each ws In Application.ActiveWorkbook.Worksheets" & vbCrLf
s = s & "If ws.Visible = xlSheetVisible Then" & vbCrLf
s = s & "If ws.ListObjects.Count > 0 Then" & vbCrLf
s = s & "Set rHdr = ws.ListObjects(1).HeaderRowRange" & vbCrLf
s = s & "Set rData = ws.ListObjects(1).DataBodyRange" & vbCrLf
s = s & "If Not rData Is Nothing Then" & vbCrLf
s = s & "hdr = rHdr.Value2" & vbCrLf
s = s & "arr = rData.Value2" & vbCrLf
s = s & "Call AccumulateHeaders(dict, hdr)" & vbCrLf
s = s & "Call ScanArrayForQuery res, ws, arr, hdr, q, rData" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "Else" & vbCrLf
s = s & "Dim ur As Range" & vbCrLf
s = s & "Set ur = ws.UsedRange" & vbCrLf
s = s & "If Not ur Is Nothing Then" & vbCrLf
s = s & "If ur.Rows.Count >= 2 And ur.Columns.Count >= 1 Then" & vbCrLf
s = s & "Set rHdr = ur.Rows(1)" & vbCrLf
s = s & "Set rData = ur.Offset(1, 0).Resize(ur.Rows.Count - 1, ur.Columns.Count)" & vbCrLf
s = s & "hdr = rHdr.Value2" & vbCrLf
s = s & "arr = rData.Value2" & vbCrLf
s = s & "Call AccumulateHeaders(dict, hdr)" & vbCrLf
s = s & "Call ScanArrayForQuery res, ws, arr, hdr, q, rData" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "Next ws" & vbCrLf
s = s & "Application.Calculation = calc" & vbCrLf
s = s & "Application.EnableEvents = True" & vbCrLf
s = s & "Application.ScreenUpdating = True" & vbCrLf
s = s & "If dict.Count = 0 Then" & vbCrLf
s = s & "lstResults.Clear" & vbCrLf
s = s & "lblStatus.Caption = ""Aranan kritere uygun sonuç bulunamadı.""" & vbCrLf
s = s & "Exit Sub" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "headers = dict.Keys" & vbCrLf
s = s & "Call BuildDisplay res" & vbCrLf
s = s & "lstResults.Clear" & vbCrLf
s = s & "lstResults.ColumnCount = UBound(displayData, 2) + 1" & vbCrLf
s = s & "lstResults.List = displayData" & vbCrLf
s = s & "Call RenderHeaderCheckboxes" & vbCrLf
s = s & "lblStatus.Caption = ""Toplam "" & CStr(UBound(displayData, 1) + 1) & "" adet sonuç bulundu.""" & vbCrLf
s = s & "End Sub" & vbCrLf
s = s & "Private Sub AccumulateHeaders(d As Object, h As Variant)" & vbCrLf
s = s & "Dim j As Long, n As Long, v As Variant" & vbCrLf
s = s & "On Error Resume Next" & vbCrLf
s = s & "n = UBound(h, 2)" & vbCrLf
s = s & "For j = 1 To n" & vbCrLf
s = s & "v = h(1, j)" & vbCrLf
s = s & "If Len(CStr(v)) = 0 Then v = ""C"" & CStr(j)" & vbCrLf
s = s & "If Not d.Exists(CStr(v)) Then d.Add CStr(v), d.Count" & vbCrLf
s = s & "Next j" & vbCrLf
s = s & "End Sub" & vbCrLf
s = s & "Private Sub ScanArrayForQuery(r As Object, ws As Worksheet, a As Variant, h As Variant, q As String, baseRange As Range)" & vbCrLf
s = s & "Dim i As Long, j As Long, nR As Long, nC As Long" & vbCrLf
s = s & "Dim found As Boolean, txt As String" & vbCrLf
s = s & "Dim firstCol As Long" & vbCrLf
s = s & "nR = UBound(a, 1)" & vbCrLf
s = s & "nC = UBound(a, 2)" & vbCrLf
s = s & "For i = 1 To nR" & vbCrLf
s = s & "found = False: firstCol = 0" & vbCrLf
s = s & "For j = 1 To nC" & vbCrLf
s = s & "txt = CStr(a(i, j))" & vbCrLf
s = s & "If InStr(1, UCase$(txt), UCase$(q), vbTextCompare) > 0 Then" & vbCrLf
s = s & "found = True: If firstCol = 0 Then firstCol = j" & vbCrLf
s = s & "Exit For" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "Next j" & vbCrLf
s = s & "If found Then" & vbCrLf
s = s & "Dim key As String" & vbCrLf
s = s & "key = ws.Name & ""|"" & baseRange.Cells(i, firstCol).Address(0, 0)" & vbCrLf
s = s & "Dim rowVals As Variant" & vbCrLf
s = s & "ReDim rowVals(1 To nC)" & vbCrLf
s = s & "For j = 1 To nC" & vbCrLf
s = s & "rowVals(j) = a(i, j)" & vbCrLf
s = s & "Next j" & vbCrLf
s = s & "If Not r.Exists(key) Then r.Add key, Array(ws.Name, baseRange.Cells(i, firstCol).Address(0, 0), rowVals, h)" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "Next i" & vbCrLf
s = s & "End Sub" & vbCrLf
s = s & "Private Sub BuildDisplay(r As Object)" & vbCrLf
s = s & "Dim rows As Long, cols As Long" & vbCrLf
s = s & "Dim idx As Long, i As Long, j As Long" & vbCrLf
s = s & "rows = r.Count" & vbCrLf
s = s & "cols = 2 + UBound(headers) + 1" & vbCrLf
s = s & "ReDim displayData(0 To rows - 1, 0 To cols - 1)" & vbCrLf
s = s & "idx = 0" & vbCrLf
s = s & "Dim k As Variant" & vbCrLf
s = s & "For Each k In r.Keys" & vbCrLf
s = s & "Dim pk As Variant" & vbCrLf
s = s & "pk = r(k)" & vbCrLf
s = s & "displayData(idx, 0) = pk(0)" & vbCrLf
s = s & "displayData(idx, 1) = pk(1)" & vbCrLf
s = s & "Dim arr As Variant, hdr As Variant" & vbCrLf
s = s & "arr = pk(2): hdr = pk(3)" & vbCrLf
s = s & "Dim nC As Long" & vbCrLf
s = s & "nC = UBound(arr)" & vbCrLf
s = s & "For j = 1 To nC" & vbCrLf
s = s & "Dim name As String" & vbCrLf
s = s & "name = CStr(hdr(1, j))" & vbCrLf
s = s & "If Len(name) = 0 Then name = ""C"" & CStr(j)" & vbCrLf
s = s & "Dim pos As Long" & vbCrLf
s = s & "pos = HeaderIndex(name)" & vbCrLf
s = s & "If pos >= 0 Then displayData(idx, 2 + pos) = arr(j)" & vbCrLf
s = s & "Next j" & vbCrLf
s = s & "idx = idx + 1" & vbCrLf
s = s & "Next k" & vbCrLf
s = s & "End Sub" & vbCrLf
s = s & "Private Function HeaderIndex(n As String) As Long" & vbCrLf
s = s & "Dim j As Long" & vbCrLf
s = s & "For j = LBound(headers) To UBound(headers)" & vbCrLf
s = s & "If CStr(headers(j)) = CStr(n) Then HeaderIndex = j: Exit Function" & vbCrLf
s = s & "Next j" & vbCrLf
s = s & "HeaderIndex = -1" & vbCrLf
s = s & "End Function" & vbCrLf
    s = s & "Private Sub RenderHeaderCheckboxes()" & vbCrLf
    s = s & "Dim c As Object" & vbCrLf
    s = s & "Dim i As Long, x As Long, y As Long, width As Long, perRow As Long" & vbCrLf
    s = s & "width = 120: perRow = Int(Me.frmHeaders.Width / width)" & vbCrLf
    s = s & "Dim idxName As String" & vbCrLf
    s = s & "Dim ctrl As Object" & vbCrLf
    s = s & "For i = 0 To Me.Controls.Count - 1" & vbCrLf
    s = s & "Set ctrl = Me.Controls(i)" & vbCrLf
    s = s & "If TypeName(ctrl) = ""CheckBox"" Then If Left$(ctrl.Name, 4) = ""hdr_"" Then ctrl.Visible = False" & vbCrLf
    s = s & "Next i" & vbCrLf
    s = s & "For i = LBound(headers) To UBound(headers)" & vbCrLf
    s = s & "idxName = ""hdr_"" & CStr(i)" & vbCrLf
    s = s & "On Error Resume Next" & vbCrLf
    s = s & "Set c = Me.Controls(idxName)" & vbCrLf
    s = s & "On Error GoTo 0" & vbCrLf
    s = s & "If c Is Nothing Then Set c = Me.Controls.Add(""Forms.CheckBox.1"", idxName, True)" & vbCrLf
    s = s & "x = (i Mod perRow) * width + Me.frmHeaders.Left + 6" & vbCrLf
    s = s & "y = Int(i / perRow) * 18 + Me.frmHeaders.Top + 16" & vbCrLf
    s = s & "c.Left = x: c.Top = y: c.Width = width - 12: c.Caption = CStr(headers(i))" & vbCrLf
    s = s & "c.Value = True: c.Visible = True" & vbCrLf
    s = s & "Set c = Nothing" & vbCrLf
    s = s & "Next i" & vbCrLf
    s = s & "End Sub" & vbCrLf

    s = s & "Private Sub EnsureCoreControls(f As Object)" & vbCrLf
    s = s & "Dim o As Object" & vbCrLf
    s = s & "On Error Resume Next" & vbCrLf
    s = s & "Set o = f.Controls(""frmHeaders"")" & vbCrLf
    s = s & "If o Is Nothing Then Set o = f.Controls.Add(""Forms.Frame.1"", ""frmHeaders"", True)" & vbCrLf
    s = s & "o.Left = 12: o.Top = 70: o.Width = 760: o.Height = 60: o.Caption = ""Basliklar""" & vbCrLf
    s = s & "Set o = f.Controls(""txtQuery"")" & vbCrLf
    s = s & "If o Is Nothing Then Set o = f.Controls.Add(""Forms.TextBox.1"", ""txtQuery"", True)" & vbCrLf
    s = s & "o.Left = 12: o.Top = 12: o.Width = 420: o.Height = 22" & vbCrLf
    s = s & "Set o = f.Controls(""btnSearch"")" & vbCrLf
    s = s & "If o Is Nothing Then Set o = f.Controls.Add(""Forms.CommandButton.1"", ""btnSearch"", True)" & vbCrLf
    s = s & "o.Left = 444: o.Top = 12: o.Width = 100: o.Height = 24: o.Caption = ""Ara""" & vbCrLf
    s = s & "Set o = f.Controls(""chkAllColumns"")" & vbCrLf
    s = s & "If o Is Nothing Then Set o = f.Controls.Add(""Forms.CheckBox.1"", ""chkAllColumns"", True)" & vbCrLf
    s = s & "o.Left = 12: o.Top = 44: o.Width = 150: o.Height = 18: o.Caption = ""Tum Basliklari Sec""" & vbCrLf
    s = s & "Set o = f.Controls(""chkAllRows"")" & vbCrLf
    s = s & "If o Is Nothing Then Set o = f.Controls.Add(""Forms.CheckBox.1"", ""chkAllRows"", True)" & vbCrLf
    s = s & "o.Left = 170: o.Top = 44: o.Width = 140: o.Height = 18: o.Caption = ""Tum Satirlari Sec""" & vbCrLf
    s = s & "Set o = f.Controls(""lstResults"")" & vbCrLf
    s = s & "If o Is Nothing Then Set o = f.Controls.Add(""Forms.ListBox.1"", ""lstResults"", True)" & vbCrLf
    s = s & "o.Left = 12: o.Top = 140: o.Width = 760: o.Height = 360" & vbCrLf
    s = s & "Set o = f.Controls(""btnTransfer"")" & vbCrLf
    s = s & "If o Is Nothing Then Set o = f.Controls.Add(""Forms.CommandButton.1"", ""btnTransfer"", True)" & vbCrLf
    s = s & "o.Left = 12: o.Top = 506: o.Width = 140: o.Height = 26: o.Caption = ""Secilenleri Aktar""" & vbCrLf
    s = s & "Set o = f.Controls(""btnClose"")" & vbCrLf
    s = s & "If o Is Nothing Then Set o = f.Controls.Add(""Forms.CommandButton.1"", ""btnClose"", True)" & vbCrLf
    s = s & "o.Left = 160: o.Top = 506: o.Width = 100: o.Height = 26: o.Caption = ""Kapat""" & vbCrLf
    s = s & "Set o = f.Controls(""lblStatus"")" & vbCrLf
    s = s & "If o Is Nothing Then Set o = f.Controls.Add(""Forms.Label.1"", ""lblStatus"", True)" & vbCrLf
    s = s & "o.Left = 12: o.Top = 536: o.Width = 760: o.Height = 20" & vbCrLf
    s = s & "On Error GoTo 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkAllColumns_Click()" & vbCrLf
    s = s & "Dim i As Long" & vbCrLf
    s = s & "For i = 0 To Me.Controls.Count - 1" & vbCrLf
    s = s & "If TypeName(Me.Controls(i)) = ""CheckBox"" Then If Left$(Me.Controls(i).Name, 4) = ""hdr_"" Then Me.Controls(i).Value = Me.chkAllColumns.Value" & vbCrLf
    s = s & "Next i" & vbCrLf
    s = s & "End Sub" & vbCrLf
s = s & "Private Sub chkAllRows_Click()" & vbCrLf
s = s & "Dim i As Long" & vbCrLf
s = s & "For i = 0 To lstResults.ListCount - 1" & vbCrLf
s = s & "lstResults.Selected(i) = chkAllRows.Value" & vbCrLf
s = s & "Next i" & vbCrLf
s = s & "End Sub" & vbCrLf
s = s & "Private Sub btnTransfer_Click()" & vbCrLf
s = s & "If lstResults.ListCount = 0 Then Exit Sub" & vbCrLf
s = s & "Dim hasRow As Boolean, hasCol As Boolean" & vbCrLf
s = s & "Dim i As Long, j As Long" & vbCrLf
s = s & "For i = 0 To lstResults.ListCount - 1" & vbCrLf
s = s & "If lstResults.Selected(i) Then hasRow = True: Exit For" & vbCrLf
s = s & "Next i" & vbCrLf
    s = s & "For i = 0 To Me.Controls.Count - 1" & vbCrLf
    s = s & "If TypeName(Me.Controls(i)) = ""CheckBox"" Then If Left$(Me.Controls(i).Name, 4) = ""hdr_"" Then If Me.Controls(i).Value Then hasCol = True: Exit For" & vbCrLf
s = s & "Next i" & vbCrLf
s = s & "If Not hasRow Then MsgBox ""Lütfen aktarmak için en az bir sonuç satırı seçin."", vbExclamation: Exit Sub" & vbCrLf
s = s & "If Not hasCol Then MsgBox ""Lütfen aktarmak için en az bir sütun başlığı seçin."", vbExclamation: Exit Sub" & vbCrLf
s = s & "Dim tgt As Range" & vbCrLf
s = s & "On Error Resume Next" & vbCrLf
s = s & "Set tgt = Application.InputBox(""Verilerin aktarılacağı başlangıç hücresini seçin."", Type:=8)" & vbCrLf
s = s & "On Error GoTo 0" & vbCrLf
s = s & "If tgt Is Nothing Then MsgBox ""Lütfen verilerin aktarılacağı bir başlangıç hücresi seçin."", vbExclamation: Exit Sub" & vbCrLf
s = s & "Dim colIdx() As Long, cnt As Long" & vbCrLf
    s = s & "ReDim colIdx(0 To Me.Controls.Count - 1)" & vbCrLf
s = s & "cnt = 0" & vbCrLf
    s = s & "For i = 0 To Me.Controls.Count - 1" & vbCrLf
    s = s & "If TypeName(Me.Controls(i)) = ""CheckBox"" Then" & vbCrLf
    s = s & "If Left$(Me.Controls(i).Name, 4) = ""hdr_"" Then If Me.Controls(i).Value Then" & vbCrLf
s = s & "Dim nm As String" & vbCrLf
    s = s & "nm = Replace(Me.Controls(i).Name, ""hdr_"", """")" & vbCrLf
s = s & "colIdx(cnt) = CLng(nm)" & vbCrLf
s = s & "cnt = cnt + 1" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "Next i" & vbCrLf
s = s & "If cnt = 0 Then Exit Sub" & vbCrLf
s = s & "Dim k As Long" & vbCrLf
s = s & "For k = 0 To cnt - 1" & vbCrLf
s = s & "tgt.Offset(0, k).Value = headers(colIdx(k))" & vbCrLf
s = s & "Next k" & vbCrLf
s = s & "Dim rowOut As Long" & vbCrLf
s = s & "rowOut = 1" & vbCrLf
s = s & "For i = 0 To lstResults.ListCount - 1" & vbCrLf
s = s & "If lstResults.Selected(i) Then" & vbCrLf
s = s & "For k = 0 To cnt - 1" & vbCrLf
s = s & "tgt.Offset(rowOut, k).Value = displayData(i, 2 + colIdx(k))" & vbCrLf
s = s & "Next k" & vbCrLf
s = s & "rowOut = rowOut + 1" & vbCrLf
s = s & "End If" & vbCrLf
s = s & "Next i" & vbCrLf
s = s & "MsgBox ""Veriler başarıyla aktarıldı."", vbInformation" & vbCrLf
s = s & "End Sub" & vbCrLf
s = s & "Private Sub btnClose_Click()" & vbCrLf
s = s & "Unload Me" & vbCrLf
s = s & "End Sub" & vbCrLf
GetExcelaramaFormCode = s
End Function
