VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsReportVehicleInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public ReportName As String
Public ReportNumber As String

Public Vin As String
Public VinRaw As String
Public VinAddress As String

Public SendAddress As String
Public SendValid As Boolean
Public SendDate As Date
Public SendText As String
Public SendPrecision As Long

Public ProductionAddress As String
Public ProductionValid As Boolean
Public ProductionDate As Date
Public ProductionText As String
Public ProductionPrecision As Long

Public TestAddress As String
Public TestStartAddress As String
Public TestEndAddress As String
Public TestEligible As Boolean
Public TestValid As Boolean
Public TestStart As Date
Public TestEnd As Date
Public TestText As String
Public TestLocation As String

Public MileageAddress As String
Public MileageParsed As Boolean
Public MileageNegative As Boolean
Public MileageValid As Boolean
Public Mileage As Double
Public MileageText As String
