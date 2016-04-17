Private Sub 运行_Click()
    Application.ScreenUpdating = False
    On Error Resume Next
    Dim i&
    For i = 5 To [B65536].End(xlUp).Row '指定目标起始行至终止行
        Cells(i, 3) = ""
        Range(Cells(i, 5), Cells(i, 8)) = ""
        Range(Cells(i, 11), Cells(i, 17)) = ""
    Next
    操作吨
    燃油发生吨
    材料
    公式
    Application.ScreenUpdating = True
End Sub
