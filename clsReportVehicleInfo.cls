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

' Zero means the report uses the legacy single-vehicle layout.
Public SlotNumber As Long
Public SlotLabel As String
Public SlotFilled As Boolean
Public SlotMissingFields As String
' True when all four field anchors establish a labeled slot layout.
Public SlotQualified As Boolean

' Result locations use the slot label for labeled layouts and cell addresses otherwise.
Public SendLocation As String
Public ProductionLocation As String
Public VinLocation As String
Public MileageLocation As String
