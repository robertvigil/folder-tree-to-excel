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
' EXCLUDE_FILE_PATTERNS and EXCLUDE_FOLDER_PATTERNS allow comma-separated
' patterns (VBA Like syntax: *, ?, #, [a-z]) to skip files or folders.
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

'==============================================================================
' CONFIGURABLE SETTINGS
'==============================================================================
' Comma-separated patterns matched against file/folder names using VBA Like.
' Supports: * (any chars), ? (single char), # (single digit), [a-z] (range).
' Leave blank to include everything.
Private Const EXCLUDE_FILE_PATTERNS As String = ""
Private Const EXCLUDE_FOLDER_PATTERNS As String = "$Recycle.Bin,System Volume Information"

' Set to True to populate column C with file comments (from Properties >
' Details). Uses Shell.Application which is noticeably slower on large trees.
Private Const ENABLE_COMMENTS As Boolean = False
'==============================================================================

Private row_   As Long          ' current output row (module-level for recursion)
Private ws_    As Worksheet     ' target worksheet
Private shell_ As Object        ' Shell.Application for file comments
Private commentCol_ As Long     ' column index for "Comments" in GetDetailsOf
Private filePatterns_() As String   ' parsed EXCLUDE_FILE_PATTERNS
Private folderPatterns_() As String ' parsed EXCLUDE_FOLDER_PATTERNS
Private filePatternCount_ As Long
Private folderPatternCount_ As Long

Public Sub FolderTreeToExcel()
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
    
    ' Parse exclude patterns and initialize first-hit tracking
    ParsePatterns EXCLUDE_FILE_PATTERNS, filePatterns_, filePatternCount_
    ParsePatterns EXCLUDE_FOLDER_PATTERNS, folderPatterns_, folderPatternCount_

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

    ' Pre-scan to count visible items (included + first-hit exclusion notices)
    ' so tree connectors (last item gets corner) draw correctly.
    Dim sf As Object
    Dim f As Object
    Dim pat As String
    Dim folderPatsHere As Object  ' patterns matched in this folder (for one notice each)
    Dim filePatsHere As Object
    Set folderPatsHere = CreateObject("Scripting.Dictionary")
    Set filePatsHere = CreateObject("Scripting.Dictionary")

    ' Pre-scan: count included items + one notice per distinct exclude pattern
    total = 0
    For Each sf In subFolders
        pat = MatchingPattern(sf.Name, folderPatterns_, folderPatternCount_)
        If Len(pat) = 0 Then
            total = total + 1   ' included
        ElseIf Not folderPatsHere.Exists(pat) Then
            folderPatsHere.Add pat, True
            total = total + 1   ' notice row
        End If
    Next sf
    For Each f In files
        pat = MatchingPattern(f.Name, filePatterns_, filePatternCount_)
        If Len(pat) = 0 Then
            total = total + 1   ' included
        ElseIf Not filePatsHere.Exists(pat) Then
            filePatsHere.Add pat, True
            total = total + 1   ' notice row
        End If
    Next f

    ' Reset for the main loop (reuse to track which notices we've emitted)
    folderPatsHere.RemoveAll
    filePatsHere.RemoveAll

    i = 0

    ' --- Sub-folders ---
    For Each sf In subFolders
        pat = MatchingPattern(sf.Name, folderPatterns_, folderPatternCount_)
        If Len(pat) > 0 Then
            ' Show one notice per pattern per folder
            If Not folderPatsHere.Exists(pat) Then
                folderPatsHere.Add pat, True
                i = i + 1
                If i = total Then
                    connector = ChrW(&H2514) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)
                Else
                    connector = ChrW(&H251C) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)
                End If
                ws_.Cells(row_, 1).Value = prefix & connector & "(excluding folders: " & pat & ")"
                ws_.Cells(row_, 1).Font.Italic = True
                ws_.Cells(row_, 1).Font.Color = RGB(128, 128, 128)
                row_ = row_ + 1
            End If
            GoTo NextFolder
        End If

        i = i + 1
        If i = total Then
            connector = ChrW(&H2514) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)  ' corner
            newPrefix = prefix & "    "
        Else
            connector = ChrW(&H251C) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)  ' tee
            newPrefix = prefix & ChrW(&H2502) & "   "                                 ' pipe
        End If

        ws_.Cells(row_, 1).Value = prefix & connector & sf.Name
        ws_.Cells(row_, 1).Font.Bold = True
        row_ = row_ + 1

        ' Recurse into sub-folder
        WalkFolder sf, newPrefix
NextFolder:
    Next sf

    ' --- Files ---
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
        pat = MatchingPattern(f.Name, filePatterns_, filePatternCount_)
        If Len(pat) > 0 Then
            ' Show one notice per pattern per folder
            If Not filePatsHere.Exists(pat) Then
                filePatsHere.Add pat, True
                i = i + 1
                If i = total Then
                    connector = ChrW(&H2514) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)
                Else
                    connector = ChrW(&H251C) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)
                End If
                ws_.Cells(row_, 1).Value = prefix & connector & "(excluding files: " & pat & ")"
                ws_.Cells(row_, 1).Font.Italic = True
                ws_.Cells(row_, 1).Font.Color = RGB(128, 128, 128)
                row_ = row_ + 1
            End If
            GoTo NextFile
        End If

        i = i + 1
        If i = total Then
            connector = ChrW(&H2514) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)  ' corner
        Else
            connector = ChrW(&H251C) & ChrW(&H2500) & ChrW(&H2500) & ChrW(&H2500)  ' tee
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
NextFile:
    Next f

    Set shellFolder = Nothing
End Sub

' -----------------------------------------------------------------------------
' Splits a comma-separated pattern string into an array and count.
' -----------------------------------------------------------------------------
Private Sub ParsePatterns(ByVal csv As String, ByRef arr() As String, ByRef cnt As Long)
    Dim parts() As String
    Dim j As Long

    If Len(Trim(csv)) = 0 Then
        cnt = 0
        ReDim arr(0)
        Exit Sub
    End If

    parts = Split(csv, ",")
    cnt = 0
    ReDim arr(UBound(parts))
    For j = 0 To UBound(parts)
        If Len(Trim(parts(j))) > 0 Then
            arr(cnt) = Trim(parts(j))
            cnt = cnt + 1
        End If
    Next j
End Sub

' -----------------------------------------------------------------------------
' Returns the first matching pattern, or "" if no match.
' -----------------------------------------------------------------------------
Private Function MatchingPattern(ByVal name As String, ByRef arr() As String, ByVal cnt As Long) As String
    Dim j As Long
    MatchingPattern = ""
    If cnt = 0 Then Exit Function
    For j = 0 To cnt - 1
        If name Like arr(j) Then
            MatchingPattern = arr(j)
            Exit Function
        End If
    Next j
End Function
