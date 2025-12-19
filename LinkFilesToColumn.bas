Attribute VB_Name = "Module1"
Option Explicit

Sub LinkFilesToColumn()
    Dim selectedRange As Range
    Dim folderPath As String
    Dim fso As Object
    Dim fileMap As Object
    Dim cell As Range
    Dim parentFolder As Object
    Dim matchCount As Long
    
    On Error Resume Next
    Set selectedRange = Application.InputBox("Select the column containing the file names (e.g. click column A):", "Select Range", Type:=8)
    On Error GoTo 0
    
    If selectedRange Is Nothing Then Exit Sub
    
    With Application.FileDialog(4)
        .Title = "Select the Head Folder (Macro will search all subfolders)"
        .AllowMultiSelect = False
        If .Show = -1 Then
            folderPath = .SelectedItems(1)
        Else
            MsgBox "No folder selected. Macro cancelled.", vbExclamation
            Exit Sub
        End If
    End With
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Scanning all subfolders... please wait."

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fileMap = CreateObject("Scripting.Dictionary")
    fileMap.CompareMode = 1
    
    On Error Resume Next
    Set parentFolder = fso.GetFolder(folderPath)
    If Not parentFolder Is Nothing Then
        GetAllFiles parentFolder, fileMap, fso
    End If
    On Error GoTo 0
    
    matchCount = 0
    For Each cell In selectedRange
        If Trim(cell.Value) <> "" Then
            Dim fileNameNoExt As String
            fileNameNoExt = Trim(cell.Value)
            
            If fileMap.Exists(fileNameNoExt) Then
                ActiveSheet.Hyperlinks.Add _
                    Anchor:=cell, _
                    Address:=fileMap(fileNameNoExt), _
                    TextToDisplay:=cell.Value
                matchCount = matchCount + 1
            End If
        End If
    Next cell
    
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = False
    
    MsgBox "Process Complete!" & vbCrLf & _
           "Successfully linked " & matchCount & " files.", vbInformation
End Sub

Sub GetAllFiles(ByVal Folder As Object, ByRef fileMap As Object, ByRef fso As Object)
    Dim SubFolder As Object
    Dim File As Object
    Dim baseName As String
    
    For Each File In Folder.Files
        baseName = fso.GetBaseName(File.Name)
        
        If Not fileMap.Exists(baseName) Then
            fileMap.Add baseName, File.Path
        End If
    Next File
    
    For Each SubFolder In Folder.Subfolders
        GetAllFiles SubFolder, fileMap, fso
    Next SubFolder
End Sub

