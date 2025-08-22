Attribute VB_Name = "modCongTo"
Option Explicit

' Yêu cầu: import module này vào file .xlsm, đặt tên các sheet đúng như template.
' Macro: ChonThuMucAnh -> duyệt ảnh và chèn đường dẫn vào sheet DuLieuDoc
' Macro: TinhDinhMucHoi -> chèn công thức mẫu vào cột DinhMucHoi trong sheet TinhToan

Public Sub ChonThuMucAnh()
    Dim fldr As FileDialog
    Dim vrtSelectedItem As Variant
    Dim ws As Worksheet
    Dim r As Long
    Set ws = ThisWorkbook.Worksheets("DuLieuDoc")
    Set fldr = Application.FileDialog(msoFileDialogFolderPicker)
    If fldr.Show <> -1 Then Exit Sub
    Dim folderPath As String
    folderPath = fldr.SelectedItems(1)
    Dim fileName As String
    fileName = Dir(folderPath & "\*.*")
    r = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    Do While fileName <> ""
        If LCase(Right(fileName, 4)) = ".png" Or LCase(Right(fileName, 4)) = ".jpg" Or LCase(Right(fileName, 5)) = ".jpeg" Then
            ws.Cells(r, 1).Value = Now
            ws.Cells(r, 2).Value = Date
            ws.Cells(r, 6).Value = folderPath & "\" & fileName
            r = r + 1
        End If
        fileName = Dir
    Loop
    MsgBox "Đã nạp danh sách ảnh vào sheet DuLieuDoc.", vbInformation
End Sub

Public Sub TinhDinhMucHoi()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("TinhToan")
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    Dim i As Long
    For i = 3 To lastRow
        ws.Cells(i, 4).Formula = "=(B" & i & "-B" & i - 1 & ")/C" & i
    Next i
    MsgBox "Đã chèn công thức định mức hơi mẫu.", vbInformation
End Sub