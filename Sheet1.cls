VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Sub SortByName()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim dataRange As Range
    
    ' Ch? d?nh Sheet ch?a d? li?u c?n s?p x?p
    Set ws = ThisWorkbook.Sheets("Sheet1") ' Thay "Sheet1" b?ng tên Sheet c?a b?n
    
    ' Tìm dòng cu?i cùng có ch?a d? li?u ? c?t A
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' Xác d?nh toàn b? vùng d? li?u (T? ô A1 d?n dòng cu?i, c?t cu?i t? d?ng)
    Set dataRange = ws.Range("A1").CurrentRegion
    
    ' Xóa các thi?t l?p s?p x?p cu (n?u có)
    ws.Sort.SortFields.Clear
    
    ' C?u hình s?p x?p theo c?t Tên (C?t A)
    ws.Sort.SortFields.Add2 Key:=ws.Range("A2:A" & lastRow), _
        SortOn:=xlSortOnValues, _
        Order:=xlAscending, _
        DataOption:=xlSortNormal
        
    ' Ti?n hành th?c hi?n s?p x?p b?ng d? li?u
    With ws.Sort
        .SetRange dataRange
        .Header = xlYes ' Ch?n xlYes n?u b?ng có dòng tiêu d?, ch?n xlNo n?u không có
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
        
     End With
     
    
    MsgBox "Ðã s?p x?p d? li?u theo Tên thành công!", vbInformation, "Thông báo"
End Sub

