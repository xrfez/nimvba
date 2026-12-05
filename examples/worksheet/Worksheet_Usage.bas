Attribute VB_Name = "Worksheet_Usage"
Option Explicit

Private Const CallerError As Long = vbObjectError + 1024
Private Const CallerSource As String = "DoubleWorksheetNumbers"

#If Win64 Then
    Private Declare PtrSafe Function LoadLibraryExW Lib "kernel32" ( _
        ByVal fileName As LongPtr, ByVal reserved As LongPtr, ByVal flags As Long) As LongPtr
    Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" ( _
        ByVal moduleName As LongPtr) As LongPtr
    Private Declare PtrSafe Function GetModuleFileNameW Lib "kernel32" ( _
        ByVal moduleHandle As LongPtr, ByVal buffer As LongPtr, ByVal size As Long) As Long
    Private Declare PtrSafe Function K32EnumProcessModules Lib "kernel32" ( _
        ByVal processHandle As LongPtr, ByRef firstModule As LongPtr, _
        ByVal bufferBytes As Long, ByRef requiredBytes As Long) As Long
    Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" ( _
        ByVal fileName As LongPtr) As Long
    Private Declare PtrSafe Function GetDriveTypeW Lib "kernel32" ( _
        ByVal rootPath As LongPtr) As Long

    Private Const DllName As String = "NimWorksheet.dll"
    Private Const LoadFromDllFolder As Long = &H100
    Private Const LoadFromSystem32 As Long = &H800
    Private Const DirectoryAttribute As Long = &H10
    Private Const RemoteDrive As Long = 4
    Private Const CurrentProcess As Long = -1
    Private Const HandleBytes As Long = 8

    Private worksheetCleanupPending As Boolean
#End If

' Import alongside the generated Worksheet.bas. Keep NimWorksheet.dll beside the workbook.
' The bridge reads values and returns a separate Variant.
' After the DLL loads, closing the workbook or resetting VBA clears the caller state while
' the DLL stays loaded. Quit Excel completely, then reopen the workbook to recover.
Public Function DoubleWorksheetNumbers(ByRef values As Variant) As Variant
#If Win64 Then
    EnsureWorksheetDll
    worksheetCleanupPending = True
    DoubleWorksheetNumbers = NimBridge.nimDoubleWorksheetCells(values)
#Else
    Err.Raise CallerError, CallerSource, "Open this workbook in 64-bit Excel for Windows."
#End If
End Function

' Call once from the common completion path, even if a check failed.
Public Sub FinishWorksheetChecks()
#If Win64 Then
    If Not worksheetCleanupPending Then Exit Sub
    worksheetCleanupPending = False
    NimBridge.nimvbaDeinit
#End If
End Sub

#If Win64 Then
Private Sub EnsureWorksheetDll()
    Static dllModule As LongPtr
    Static nimInitialized As Boolean
    Dim dllPath As String

    dllPath = WorkbookDllPath()
    CheckDllFile dllPath
    If Not nimInitialized Then RefuseOtherCopies dllPath

    ' Keep the loader reference until Excel exits because the Declare calls can cache it.
    If dllModule = 0 Then
        If GetModuleHandleW(StrPtr(dllPath)) <> 0 Then
            Err.Raise CallerError, CallerSource, DllName & " is already loaded. " & _
                "Quit Excel completely, then reopen this workbook."
        End If
        dllModule = LoadLibraryExW(StrPtr(dllPath), 0, LoadFromDllFolder Or LoadFromSystem32)
        If dllModule = 0 Then RaiseLoadError dllPath, Err.LastDllError
    End If
    If dllModule <> GetModuleHandleW(StrPtr(dllPath)) Or _
       dllModule <> GetModuleHandleW(StrPtr(DllName)) Then
        Err.Raise CallerError, CallerSource, "Excel could not bind to " & dllPath & _
            ". Quit Excel completely, then reopen the workbook and try again."
    End If
    If Not nimInitialized Then
        NimBridge.nimvbaInit
        nimInitialized = True
    End If
End Sub

Private Function WorkbookDllPath() As String
    Dim folder As String
    folder = ThisWorkbook.Path
    If Not (folder Like "[A-Za-z]:\*") Then
        Err.Raise CallerError, CallerSource, "Save this workbook as an .xlsm in a local Windows " & _
            "folder (for example, C:\Nim Demo), then run the macro again."
    End If
    If GetDriveTypeW(StrPtr(Left$(folder, 3))) = RemoteDrive Then
        Err.Raise CallerError, CallerSource, "Save this workbook on a local drive, then try again."
    End If
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    WorkbookDllPath = folder & DllName
End Function

Private Sub CheckDllFile(ByVal dllPath As String)
    Dim attributes As Long, status As Long
    attributes = GetFileAttributesW(StrPtr(dllPath))
    If attributes = -1 Then
        status = Err.LastDllError
        Select Case status
        Case 2, 3
            Err.Raise CallerError, CallerSource, "Place the supplied x64 " & DllName & _
                " next to the workbook. Expected file" & vbCrLf & dllPath
        Case Else
            Err.Raise CallerError, CallerSource, "Check that Excel can read " & dllPath & _
                " (Windows error " & status & ")."
        End Select
    End If
    If (attributes And DirectoryAttribute) <> 0 Then
        Err.Raise CallerError, CallerSource, "Replace the folder at " & dllPath & _
            " with the supplied x64 DLL."
    End If
End Sub

Private Sub RefuseOtherCopies(ByVal dllPath As String)
    Dim modules() As LongPtr, count As Long, requiredBytes As Long
    Dim expected As LongPtr, index As Long, loadedPath As String

    ' Windows can map several files with the same basename. Check every loaded copy.
    expected = GetModuleHandleW(StrPtr(dllPath))
    count = 128
    Do
        ReDim modules(0 To count - 1)
        If K32EnumProcessModules(CurrentProcess, modules(0), count * HandleBytes, _
                                 requiredBytes) = 0 Then
            Err.Raise CallerError, CallerSource, "Excel could not check which DLLs are loaded. " & _
                "Quit Excel completely and try again."
        End If
        count = requiredBytes \ HandleBytes
    Loop While count > UBound(modules) + 1

    For index = 0 To count - 1
        If modules(index) <> expected Then
            loadedPath = LoadedModulePath(modules(index))
            If StrComp(Mid$(loadedPath, InStrRev(loadedPath, "\") + 1), _
                       DllName, vbTextCompare) = 0 Then
                Err.Raise CallerError, CallerSource, DllName & " is already loaded from" & _
                    vbCrLf & loadedPath & vbCrLf & "Quit Excel completely, then reopen this workbook."
            End If
        End If
    Next index
End Sub

Private Function LoadedModulePath(ByVal moduleHandle As LongPtr) As String
    Dim pathBuffer As String, length As Long
    pathBuffer = String$(32768, vbNullChar)
    length = GetModuleFileNameW(moduleHandle, StrPtr(pathBuffer), Len(pathBuffer))
    If length = 0 Or length >= Len(pathBuffer) Then
        Err.Raise CallerError, CallerSource, "Excel could not read a loaded DLL's path. " & _
            "Quit Excel completely and try again."
    End If
    LoadedModulePath = Left$(pathBuffer, length)
End Function

Private Sub RaiseLoadError(ByVal dllPath As String, ByVal status As Long)
    Dim action As String
    Select Case status
    Case 2, 3
        action = "Place the supplied x64 DLL next to the workbook."
    Case 193, 216
        action = "Replace the file with the supplied x64 DLL and confirm that Excel is 64-bit."
    Case 126
        action = "Check that the supplied x64 DLL and its Windows runtime dependencies are available."
    Case Else
        action = "Check that Excel can read the supplied x64 DLL."
    End Select
    Err.Raise CallerError, CallerSource, "Could not load " & dllPath & _
        " (Windows error " & status & "). " & action
End Sub
#End If
