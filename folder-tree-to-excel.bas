' =============================================================================
' FolderTreeToExcel - Replicates "tree /f" output in Excel with hyperlinks
' =============================================================================
' Prompts for a folder, then recursively walks its contents and writes a
' tree-style listing to the active sheet starting at A1. Mirrors the output
' of the Windows "tree /f" command using Unicode box-drawing characters
' (U+2500, U+2502, U+251C, U+2514) rendered in Consolas for alignment.
'
' Subfolders are listed first at each level, then files.
' Folder names are bold plain text. File names are clickable hyperlinks
' that open the file directly from Excel.
' Column B shows a green checkmark for files whose archive bit is clear
' (i.e., already backed up / processed). Blank if the archive bit is set.
' Column C shows the file's Comments property (from Properties > Details)
' when ENABLE_COMMENTS is True (disabled by default — noticeably slower).
'
' Clears the active sheet before writing. Auto-fits columns A-C on completion.
'
' Uses Scripting.FileSystemObject for filesystem access and Shell.Application
' for file comments (both standard Windows scripting libraries).
'
' INTEGRATION INTO AN XLSM FILE:
'   1. Open your workbook and save as .xlsm (macro-enabled) if not already
'   2. Press Alt+F11 to open the VBA editor
'   3. In the Project Explorer, right-click on your workbook project
'   4. Choose Insert > Module
'   5. Paste the entire contents of this .bas file into the new module
'   6. Close the VBA editor (Alt+Q) and save the workbook
'   7. Run the macro from Alt+F8 > FolderTreeToExcel
'   8. Pick a folder in the dialog that appears
' =============================================================================

Option Explicit

Private row_   As Long          ' current output row (module-level for recursion)
Private ws_    As Worksheet     ' target worksheet
Private shell_ As Object        ' Shell.Application for file comments
Private commentCol_ As Long     ' column index for "Comments" in GetDetailsOf

Public Sub FolderTreeToExcel()
    '==========================================================================
    ' CONFIGURABLE SETTINGS
    '==========================================================================
    ' Set to True to populate column C with file comments (from Properties >
    ' Details). Uses Shell.Application which is noticeably slower on large trees.
    Const ENABLE_COMMENTS As Boolean = False
    '==========================================================================

    Dim fso         As Object
    Dim rootFolder  As Object
    Dim rootPath    As String

    ' --- Let the user pick a folder ---
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Select the root folder to map"
        .AllowMultiSelect = False
        If .Show <> -1 Then Exit Sub        ' user cancelled
        rootPath = .SelectedItems(1)
    End With
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set rootFolder = fso.GetFolder(rootPath)

    ' Initialize Shell.Application for file comments (only if enabled)
    commentCol_ = -1
    Set shell_ = Nothing
    If ENABLE_COMMENTS Then
        Set shell_ = CreateObject("Shell.Application")
        Dim shellFolder As Object
        Dim colIdx As Long
        Dim vPath As Variant
        vPath = rootPath
        Set shellFolder = shell_.Namespace(vPath)
        If Not shellFolder Is Nothing Then
            For colIdx = 0 To 350
                If LCase(shellFolder.GetDetailsOf(Nothing, colIdx)) = "comments" Then
                    commentCol_ = colIdx
                    Exit For
                End If
            Next colIdx
            Set shellFolder = Nothing
        End If
    End If
    
    ' --- Prepare the sheet ---
    Set ws_ = ActiveSheet
    ws_.Cells.Clear
    ws_.Columns("A").NumberFormat = "@"      ' text format so tree chars render
    ws_.Columns("A").Font.Name = "Consolas"  ' monospaced for alignment
    ws_.Columns("A").Font.Size = 10
    
    row_ = 1
    
    ' Header rows (mimic tree /f output)
    ws_.Cells(row_, 1).Value = "Folder PATH listing for: " & rootPath
    ws_.Cells(row_, 1).Font.Bold = True
    row_ = row_ + 1
    row_ = row_ + 1   ' blank line
    
    ' Root line
    ws_.Cells(row_, 1).Value = rootPath
    ws_.Cells(row_, 1).Font.Bold = True
    row_ = row_ + 1
    
    ' --- Walk the tree ---
    WalkFolder rootFolder, ""
    
    ' Auto-fit columns
    ws_.Columns("A").AutoFit
    If ws_.Columns("A").ColumnWidth < 20 Then ws_.Columns("A").ColumnWidth = 20
    ws_.Columns("B").AutoFit
    ws_.Columns("C").AutoFit

    ws_.Cells(1, 1).Select
    MsgBox "Done!  " & (row_ - 1) & " rows written.", vbInformation, "Folder Tree"

    Set rootFolder = Nothing
    Set fso = Nothing
    Set shell_ = Nothing
End Sub

' -----------------------------------------------------------------------------
' Recursively writes one folder's contents (sub-folders first, then files)
' using standard tree-drawing characters.
'
'   prefix   = the "pipe + spaces" string inherited from the parent level
'              e.g.  "|   |   "
' -----------------------------------------------------------------------------
Private Sub WalkFolder(ByVal folder As Object, ByVal prefix As String)
    Dim subFolders  As Object
    Dim files       As Object
    Dim item        As Object
    Dim i           As Long
    Dim total       As Long
    Dim connector   As String
    Dim newPrefix   As String
    
    ' Skip folders we don't have permission to read
    On Error Resume Next
    Set subFolders = folder.subFolders
    Set files = folder.files
    total = subFolders.Count + files.Count
    If Err.Number <> 0 Then
        On Error GoTo 0
        Exit Sub
    End If
    On Error GoTo 0

    i = 0
    
    ' --- Sub-folders ---
    Dim sf As Object
    For Each sf In subFolders
        i = i + 1
        If i = total Then
            connector = ChrW(&H2514) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)  ' "+---"
            newPrefix = prefix & "    "
        Else
            connector = ChrW(&H251C) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)  ' "+---"
            newPrefix = prefix & ChrW(&H2502) & "   "                                 ' "¦   "
        End If
        
        ws_.Cells(row_, 1).Value = prefix & connector & sf.Name
        ws_.Cells(row_, 1).Font.Bold = True
        row_ = row_ + 1
        
        ' Recurse into sub-folder
        WalkFolder sf, newPrefix
    Next sf
    
    ' --- Files ---
    Dim f As Object
    Dim displayText As String
    Dim shellFolder As Object
    Dim shellItem As Object
    Dim fileComment As String

    ' Get Shell namespace for this folder (only if comments enabled)
    Set shellFolder = Nothing
    If Not shell_ Is Nothing Then
        Dim vFolderPath As Variant
        vFolderPath = folder.Path
        Set shellFolder = shell_.Namespace(vFolderPath)
    End If

    For Each f In files
        i = i + 1
        If i = total Then
            connector = ChrW(&H2514) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)  ' "+---"
        Else
            connector = ChrW(&H251C) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)  ' "+---"
        End If

        displayText = prefix & connector & f.Name

        ' Write as a hyperlink so clicking opens the file
        ws_.Hyperlinks.Add _
            Anchor:=ws_.Cells(row_, 1), _
            Address:=f.Path, _
            TextToDisplay:=displayText

        ' Override the default hyperlink style to keep Consolas
        With ws_.Cells(row_, 1).Font
            .Name = "Consolas"
            .Size = 10
            .Underline = xlUnderlineStyleNone
        End With

        ' Column B: green checkmark if archive bit is clear (file has been archived)
        Const ATTR_ARCHIVE As Long = 32
        If (f.Attributes And ATTR_ARCHIVE) = 0 Then
            ws_.Cells(row_, 2).Value = ChrW(&H2713)  ' checkmark
            ws_.Cells(row_, 2).Font.Color = RGB(0, 160, 0)
        End If

        ' Column C: file comments (from Properties > Details)
        If commentCol_ >= 0 And Not shellFolder Is Nothing Then
            Set shellItem = shellFolder.ParseName(f.Name)
            If Not shellItem Is Nothing Then
                fileComment = shellFolder.GetDetailsOf(shellItem, commentCol_)
                If Len(fileComment) > 0 Then
                    ws_.Cells(row_, 3).Value = fileComment
                End If
                Set shellItem = Nothing
            End If
        End If

        row_ = row_ + 1
    Next f

    Set shellFolder = Nothing
End Sub
