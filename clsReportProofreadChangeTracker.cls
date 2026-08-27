VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsReportProofreadChangeTracker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private WithEvents ExcelApplication As Excel.Application
Attribute ExcelApplication.VB_VarHelpID = -1
Private mWorkbook As Workbook
Public Sub StartTracking(ByVal wb As Workbook)
    Set mWorkbook = wb
    Set ExcelApplication = Application
End Sub
Private Sub ExcelApplication_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error GoTo TrackingFailed
    If mWorkbook Is Nothing Then Exit Sub
    If Not (Sh.Parent Is mWorkbook) Then Exit Sub
    modEmissionReportCore.MarkReportContentChanged mWorkbook, Sh
    Exit Sub

TrackingFailed:
    modEmissionReportCore.MarkReportContentChanged mWorkbook, Nothing
End Sub
