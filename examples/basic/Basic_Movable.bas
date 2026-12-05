Attribute VB_Name = "Basic_Movable"
Option Explicit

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

    Private Const DllName As String = "NimBasic.dll"
    Private Const LoadFromDllFolder As Long = &H100
    Private Const LoadFromSystem32 As Long = &H800
    Private Const DirectoryAttribute As Long = &H10
    Private Const RemoteDrive As Long = 4
    Private Const CurrentProcess As Long = -1
    Private Const HandleBytes As Long = 8
    Private Const DemoError As Long = vbObjectError + 1024
#End If

Public Sub RunExample()
#If Win64 Then
    Static dllModule As LongPtr
    Static nimInitialized As Boolean
    Dim dllPath As String, resolvedPath As String, sum As Long
    Dim exampleSheet As Worksheet, failureMessage As String

    On Error GoTo SheetUnavailable
    Set exampleSheet = ThisWorkbook.Worksheets("Example")
    exampleSheet.Range("C11").Value2 = Empty
    exampleSheet.Range("C12").Value2 = Empty
    exampleSheet.Range("C13").Value2 = "Running..."

    On Error GoTo Failed
    dllPath = WorkbookDllPath()
    CheckDllFile dllPath
    RefuseOtherCopies dllPath

    ' Keep the loader reference until Excel exits because the Declare calls can cache it.
    If dllModule = 0 Then
        ' Closing the workbook or resetting VBA can lose the handle while the DLL stays loaded.
        If GetModuleHandleW(StrPtr(dllPath)) <> 0 Then
            Err.Raise DemoError, , DllName & " is already loaded. " & _
                "Quit Excel completely, then reopen this workbook."
        End If
        dllModule = LoadLibraryExW(StrPtr(dllPath), 0, LoadFromDllFolder Or LoadFromSystem32)
        If dllModule = 0 Then RaiseLoadError dllPath, Err.LastDllError
    End If
    If dllModule <> GetModuleHandleW(StrPtr(dllPath)) Or _
       dllModule <> GetModuleHandleW(StrPtr(DllName)) Then
        Err.Raise DemoError, , "Excel could not bind to " & dllPath & _
            ". Quit Excel completely, then reopen the workbook and try again."
    End If
    resolvedPath = LoadedModulePath(dllModule)

    If Not nimInitialized Then
        NimBridge.nimvbaInit
        nimInitialized = True
    End If
    sum = NimBridge.nimAdd(3, 4)
    ' Deinit collects garbage and releases COM resources. Nim remains initialized.
    NimBridge.nimvbaDeinit
    On Error GoTo SheetUnavailable
    exampleSheet.Range("C11").Value2 = sum
    exampleSheet.Range("C12").Value2 = resolvedPath
    exampleSheet.Range("C13").Value2 = "DLL call completed."
    Exit Sub

Failed:
    failureMessage = Err.Description
    Resume ReportFailure

ReportFailure:
    On Error GoTo SheetUnavailable
    exampleSheet.Range("C13").Value2 = failureMessage
    Exit Sub

SheetUnavailable:
    MsgBox "Add a worksheet named Example to this workbook and make sure C11, C12 and C13 can be edited.", _
           vbExclamation, "Nim Basic"
#Else
    MsgBox "Open this workbook in 64-bit desktop Excel for Windows to use the supplied x64 DLL.", _
           vbExclamation, "Nim Basic"
#End If
End Sub

#If Win64 Then
Private Function WorkbookDllPath() As String
    Dim folder As String
    folder = ThisWorkbook.Path
    If Not (folder Like "[A-Za-z]:\*") Then
        Err.Raise DemoError, , "Save this workbook as an .xlsm in a local Windows folder " & _
            "(for example, C:\Nim Demo), then run the macro again."
    End If
    If GetDriveTypeW(StrPtr(Left$(folder, 3))) = RemoteDrive Then
        Err.Raise DemoError, , "Save this workbook on a local drive, then run the macro again."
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
            Err.Raise DemoError, , "Place the supplied x64 " & DllName & _
                " next to the workbook. Expected file" & vbCrLf & dllPath
        Case Else
            Err.Raise DemoError, , "Check that Excel can read " & dllPath & _
                " (Windows error " & status & ")."
        End Select
    End If
    If (attributes And DirectoryAttribute) <> 0 Then
        Err.Raise DemoError, , "Replace the folder at " & dllPath & " with the supplied x64 DLL."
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
            Err.Raise DemoError, , "Excel could not check which DLLs are loaded. " & _
                "Quit Excel completely and try again."
        End If
        count = requiredBytes \ HandleBytes
    Loop While count > UBound(modules) + 1

    For index = 0 To count - 1
        If modules(index) <> expected Then
            loadedPath = LoadedModulePath(modules(index))
            If StrComp(Mid$(loadedPath, InStrRev(loadedPath, "\") + 1), _
                       DllName, vbTextCompare) = 0 Then
                Err.Raise DemoError, , DllName & " is already loaded from" & vbCrLf & _
                    loadedPath & vbCrLf & "Quit Excel completely, then reopen this workbook."
            End If
        End If
    Next index
End Sub

Private Function LoadedModulePath(ByVal moduleHandle As LongPtr) As String
    Dim pathBuffer As String, length As Long
    pathBuffer = String$(32768, vbNullChar)
    length = GetModuleFileNameW(moduleHandle, StrPtr(pathBuffer), Len(pathBuffer))
    If length = 0 Or length >= Len(pathBuffer) Then
        Err.Raise DemoError, , "Excel could not read a loaded DLL's path. " & _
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
    Err.Raise DemoError, , "Could not load " & dllPath & " (Windows error " & status & "). " & action
End Sub
#End If
