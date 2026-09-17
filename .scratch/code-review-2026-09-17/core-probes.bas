' 注入核心模块，用于审查凭据模块复制与内部私有函数
Public Function ReviewCredentialModuleCopy(ByVal copyPath As String) As String
    Dim ws As Worksheet, component As Object, copied As Workbook
    Dim resultText As String, moduleText As String
    On Error GoTo Failed

    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = SETTINGS_SHEET
    ws.Range("B9").Value2 = "synthetic-user"
    ws.Range("D9").Value2 = "synthetic-password"

    Set component = ThisWorkbook.VBProject.VBComponents.Add(1)
    component.Name = "modQueryCredentialLocal"
    component.CodeModule.AddFromString _
        "Public Const FixturePassword As String = ""synthetic-secret-marker"""

    ScrubQueryCredentialCells ThisWorkbook
    VerifyNoQueryCredentialCells ThisWorkbook
    resultText = "cellVerification=PASS"

    ThisWorkbook.SaveAs Filename:=copyPath, FileFormat:=xlOpenXMLWorkbookMacroEnabled
    moduleText = component.CodeModule.Lines(1, component.CodeModule.CountOfLines)
    resultText = resultText & ";localModuleRetained=" & _
        CStr(InStr(moduleText, "synthetic-secret-marker") > 0)
    resultText = resultText & ";saved=" & CStr(ThisWorkbook.Saved)

    ReviewCredentialModuleCopy = resultText
    Exit Function
Failed:
    ReviewCredentialModuleCopy = "ERROR: " & Err.Number & " " & Err.Description
End Function

' 探针 1 语义入口：CalibrationExpiryCellHasDateSemantic 的形参是 Range，
' 必须传单元格而不是文本；语义判定以单元格 Value2 的文本为准。
Public Function ReviewDateSemanticPrivate(ByVal candidateCell As Range) As Boolean
    ReviewDateSemanticPrivate = _
        CalibrationExpiryCellHasDateSemantic(candidateCell)
End Function
