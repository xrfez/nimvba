Attribute VB_Name = "Worksheet_Usage"
Option Explicit

Public Function DoubleWorksheetNumbers(ByRef values As Variant) As Variant
    DoubleWorksheetNumbers = NimBridge.nimDoubleWorksheetCells(values)
End Function
