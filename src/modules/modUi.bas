Attribute VB_Name = "modUi"
Option Compare Database
Option Explicit

'==============================================================================
' modUi
'
' Shared presentation helpers used by the unbound screens. The forms are
' unbound on purpose: their list controls are populated from saved QueryDefs,
' never from SQL assembled with user input.
'
' All query parameters are bound by name through modDataAccess, and every
' write goes through a DAO recordset on a table, so no user text ever becomes
' part of an executable statement.
'==============================================================================

'------------------------------------------------------------------------------
' UiOpenQuery
'
' Convenience wrapper: alternating parameter-name / value pairs.
'------------------------------------------------------------------------------
Public Function UiOpenQuery(ByVal QueryName As String, ParamArray Params() As Variant) As DAO.Recordset

    Set UiOpenQuery = OpenParameterisedQuery(QueryName, UiBindParameters(Params))
End Function

'------------------------------------------------------------------------------
' UiBindParameters
'
' Converts the alternating name/value ParamArray into the dictionary that
' OpenParameterisedQuery requires. A ParamArray cannot be forwarded as another
' ParamArray: the callee would receive one Variant array and report an odd
' parameter count.
'------------------------------------------------------------------------------
Public Function UiBindParameters(ByVal Params As Variant) As Object

    Dim parameters As Object
    Dim index As Long
    Dim lowerBound As Long
    Dim upperBound As Long

    Set parameters = CreateObject("Scripting.Dictionary")
    parameters.CompareMode = 1

    On Error GoTo NoParameters
    lowerBound = LBound(Params)
    upperBound = UBound(Params)
    On Error GoTo Failed

    If ((upperBound - lowerBound + 1) Mod 2) <> 0 Then
        Err.Raise vbObjectError + 1402, "modUi.UiBindParameters", _
            "Parameters must be supplied as alternating name/value pairs."
    End If

    For index = lowerBound To upperBound Step 2
        parameters.Add CStr(Params(index)), Params(index + 1)
    Next index

    Set UiBindParameters = parameters
    Exit Function

NoParameters:
    Set UiBindParameters = parameters
    Exit Function

Failed:
    Err.Raise vbObjectError + 1403, "modUi.UiBindParameters", _
        "Could not bind query parameters: " & Err.Description
End Function

'------------------------------------------------------------------------------
' UiCell
'
' One value as a list-box cell. Access value lists are semicolon delimited, so
' semicolons and line breaks in real text must be flattened or they would shift
' every following column.
'------------------------------------------------------------------------------
Public Function UiCell(ByVal Value As Variant) As String

    Dim text As String

    If IsNull(Value) Or IsEmpty(Value) Then
        UiCell = ""
        Exit Function
    End If

    Select Case VarType(Value)
        Case vbBoolean
            If CBool(Value) Then UiCell = "Yes" Else UiCell = "No"
            Exit Function
        Case vbDate
            UiCell = Format$(CDate(Value), "yyyy-mm-dd")
            Exit Function
        Case vbDouble, vbSingle, vbCurrency, vbDecimal
            UiCell = Format$(Value, "0.##")
            Exit Function
    End Select

    text = CStr(Value)
    text = Replace(text, ";", ",")
    text = Replace(text, vbCr, " ")
    text = Replace(text, vbLf, " ")
    UiCell = text
End Function

'------------------------------------------------------------------------------
' UiFillList
'
' Fills a value-list list box from a saved QueryDef. FieldList is a
' semicolon-separated list of column names to display, in order. The caller
' decides which column is hidden (usually the identity column).
'------------------------------------------------------------------------------
Public Sub UiFillList(ByVal Target As Object, ByVal QueryName As String, _
                      ByVal FieldList As String, ParamArray Params() As Variant)

    Dim rs As DAO.Recordset
    Dim fields() As String
    Dim fieldName As Variant
    Dim row As String
    Dim index As Long

    fields = Split(FieldList, ";")

    On Error GoTo Failed

    ' ColumnCount must be right before AddItem runs: with a count of one the
    ' control keeps only the text before the first semicolon and every column
    ' after the key is silently dropped.
    Target.ColumnCount = UBound(fields) - LBound(fields) + 1

    ' RemoveAll blocks Access on combos and list boxes created with the default
    ' Table/Query row source. Clearing RowSource is equivalent and safe.
    Target.RowSourceType = "Value List"
    Target.RowSource = ""

    Set rs = OpenParameterisedQuery(QueryName, UiBindParameters(Params))
    Do While Not rs.EOF
        row = ""
        For index = LBound(fields) To UBound(fields)
            fieldName = Trim$(fields(index))
            If Len(row) > 0 Then row = row & ";"
            row = row & UiCell(rs.Fields(CStr(fieldName)).Value)
        Next index
        Target.AddItem row
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing

    ' No row is preselected on purpose. A selected row in a value list draws as
    ' a dark highlight that hides its own text, and acting on a row the user did
    ' not choose would be wrong: callers read the selection and ask for one.
    Exit Sub

Failed:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 1400, "modUi.UiFillList", _
        "Could not load " & QueryName & ": " & Err.Description
End Sub

'------------------------------------------------------------------------------
' UiFillCombo
'
' Same contract as UiFillList, but ColumnCount is applied to a combo box and no
' row is preselected.
'------------------------------------------------------------------------------
Public Sub UiFillCombo(ByVal Target As Object, ByVal QueryName As String, _
                       ByVal FieldList As String, ParamArray Params() As Variant)

    Dim rs As DAO.Recordset
    Dim fields() As String
    Dim row As String
    Dim index As Long

    fields = Split(FieldList, ";")

    On Error GoTo Failed

    ' ColumnCount must be right before AddItem runs, for the same reason as in
    ' UiFillList: one column would keep only the text up to the first semicolon.
    Target.ColumnCount = UBound(fields) - LBound(fields) + 1

    ' Forms are unbound and their list controls are also unbound: the form
    ' builder must leave ControlSource empty, because CreateControl's fifth
    ' argument is ColumnName. A control bound to a non-existent field raises
    ' runtime error 2424 and leaves Access modal.
    Target.RowSourceType = "Value List"
    Target.RowSource = ""

    ' Params arrives as one Variant array, so it cannot be passed to another
    ' ParamArray: the callee would see a single argument. Bind it here.
    Set rs = OpenParameterisedQuery(QueryName, UiBindParameters(Params))
    Do While Not rs.EOF
        row = ""
        For index = LBound(fields) To UBound(fields)
            If Len(row) > 0 Then row = row & ";"
            row = row & UiCell(rs.Fields(Trim$(fields(index))).Value)
        Next index
        Target.AddItem row
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    Exit Sub

Failed:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 1401, "modUi.UiFillCombo", _
        "Could not load " & QueryName & ": " & Err.Description
End Sub

'------------------------------------------------------------------------------
' UiSelectedId
'
' Reads the identity column of the selected row. Identity columns are rendered
' with zero width, so the first visible column is never the key.
'------------------------------------------------------------------------------
Public Function UiSelectedId(ByVal Target As Object, Optional ByVal Column As Long = 0) As Long

    If Target.ListIndex < 0 Then
        UiSelectedId = 0
        Exit Function
    End If

    If Len(Target.Column(Column)) = 0 Then
        UiSelectedId = 0
    Else
        UiSelectedId = CLng(Target.Column(Column))
    End If
End Function

'------------------------------------------------------------------------------
' UiListHeaders
'
' Captions a value-list list box. A value list cannot use ColumnHeads, so the
' build creates one label per column above the list and this positions them
' against the list's own ColumnWidths: one source of truth, no duplicated
' column layout. A zero-width column hides its caption with the column.
'------------------------------------------------------------------------------
Public Sub UiListHeaders(ByVal Target As Object, ByVal HeaderList As String, _
                         ByVal LabelPrefix As String)

    Dim captions() As String
    Dim widths() As String
    Dim leftTwips As Long
    Dim widthTwips As Long
    Dim index As Long
    Dim caption As Object

    On Error GoTo Failed

    captions = Split(HeaderList, ";")
    widths = Split(Target.ColumnWidths, ";")

    leftTwips = Target.Left
    For index = 0 To UBound(widths)
        widthTwips = UiTwips(widths(index))
        Set caption = Nothing
        On Error Resume Next
        Set caption = Target.Parent.Controls(LabelPrefix & CStr(index + 1))
        On Error GoTo Failed
        If Not caption Is Nothing Then
            If index <= UBound(captions) Then
                caption.Caption = Trim$(captions(index))
            Else
                caption.Caption = ""
            End If
            caption.Left = leftTwips
            caption.Width = widthTwips
            caption.Visible = (widthTwips > 0)
        End If
        leftTwips = leftTwips + widthTwips
    Next index

    Exit Sub

Failed:
    On Error Resume Next
    Dim extra As Long
    For extra = index + 1 To 12
        Set caption = Nothing
        Set caption = Target.Parent.Controls(LabelPrefix & CStr(extra))
        If Not caption Is Nothing Then caption.Visible = False
    Next extra
End Sub

'------------------------------------------------------------------------------
' UiTwips
'
' One ColumnWidths entry as twips. Access accepts cm, in and pt, and cm is what
' the form sources use.
'------------------------------------------------------------------------------
Private Function UiTwips(ByVal Width As String) As Long

    Dim text As String

    text = Trim$(Width)
    If Len(text) = 0 Then Exit Function

    On Error GoTo Unparsable

    If Right$(text, 2) = "cm" Then
        UiTwips = CLng(Val(Left$(text, Len(text) - 2)) * 567)
    ElseIf Right$(text, 2) = "in" Then
        UiTwips = CLng(Val(Left$(text, Len(text) - 2)) * 1440)
    ElseIf Right$(text, 2) = "pt" Then
        UiTwips = CLng(Val(Left$(text, Len(text) - 2)) * 20)
    Else
        UiTwips = CLng(Val(Replace(text, "twip", "")))
    End If
    Exit Function

Unparsable:
    UiTwips = 0
End Function

'------------------------------------------------------------------------------
' UiSelectById
'
' Selects the row whose identity column equals Identity. Assigning a numeric
' Value to a combo that holds a value list is refused by LimitToList because
' the list stores text, so the row is selected by position instead and the
' control derives its own Value from BoundColumn.
'------------------------------------------------------------------------------
Public Sub UiSelectById(ByVal Target As Object, ByVal Identity As Long)

    If Identity <= 0 Then Exit Sub

    ' A value list stores text, so the key is written as the same text the row
    ' was built from: LimitToList accepts it and the control displays column 2.
    ' Neither ListIndex nor a row-less Column read is used here, because both
    ' are refused while no row is selected.
    Target.Value = CStr(Identity)
End Sub

'------------------------------------------------------------------------------
' UiNavigate
'
' Opens another screen and closes the caller. Never used from Form_Load.
'------------------------------------------------------------------------------
Public Sub UiNavigate(ByVal TargetForm As String, ByVal SourceForm As String)

    If TargetForm = SourceForm Then Exit Sub

    DoCmd.OpenForm TargetForm, acNormal
    DoCmd.Close acForm, SourceForm, acSaveNo
End Sub

'------------------------------------------------------------------------------
' UiText
'
' Trimmed text for a control value, safe against Null.
'------------------------------------------------------------------------------
Public Function UiText(ByVal Value As Variant) As String

    If IsNull(Value) Or IsEmpty(Value) Then
        UiText = ""
    Else
        UiText = Trim$(CStr(Value))
    End If
End Function

'------------------------------------------------------------------------------
' UiDateOrNull
'
' Returns Null when the text cannot be parsed, so a bad date is refused by the
' caller rather than written as a wrong date.
'------------------------------------------------------------------------------
Public Function UiDateOrNull(ByVal Value As Variant) As Variant

    Dim text As String

    text = UiText(Value)
    If Len(text) = 0 Then
        UiDateOrNull = Null
    ElseIf IsDate(text) Then
        UiDateOrNull = CDate(text)
    Else
        UiDateOrNull = Empty
    End If
End Function

'------------------------------------------------------------------------------
' UiResolveDocumentFile
'
' FileLocation is stored relative to the document repository. The repository
' lives at data\documents, two levels above the build folder that holds the
' ACCDB, matching build.config.psd1 (DocumentRepositoryRelative).
'------------------------------------------------------------------------------
Public Function UiResolveDocumentFile(ByVal FileLocation As String) As String

    Dim location As String
    Dim repository As String
    Dim fso As Object

    location = Trim$(FileLocation)
    If Len(location) = 0 Then Exit Function

    If InStr(location, ":") > 0 Or Left$(location, 2) = "\\" Or Left$(location, 7) = "http://" _
       Or Left$(location, 8) = "https://" Then
        UiResolveDocumentFile = location
        Exit Function
    End If

    ' GetParentFolderName twice walks build\<timestamp>\ up to the project root.
    ' Normalising here matters because this path is displayed to the reader: an
    ' unnormalised "..\.." is technically correct and unreadable.
    On Error GoTo Unresolved
    Set fso = CreateObject("Scripting.FileSystemObject")
    repository = fso.GetParentFolderName(fso.GetParentFolderName(CurrentProject.Path))
    On Error GoTo 0

    If Len(repository) > 0 Then
        UiResolveDocumentFile = repository & "\data\documents\" & location
    Else
        UiResolveDocumentFile = CurrentProject.Path & "\..\..\data\documents\" & location
    End If
    Exit Function

Unresolved:
    On Error GoTo 0
    UiResolveDocumentFile = CurrentProject.Path & "\..\..\data\documents\" & location
End Function

'------------------------------------------------------------------------------
' UiReadTextFile
'
' Reads a text file as a string, preserving its line breaks. Returns an empty
' string when the file is absent or unreadable, so the caller can present a
' meaningful message instead of a runtime error.
'------------------------------------------------------------------------------
Public Function UiReadTextFile(ByVal FilePath As String) As String

    Dim stream As Object
    Dim fso As Object

    On Error GoTo Failed

    If Len(FilePath) = 0 Then Exit Function
    If Dir$(FilePath) = "" Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set stream = fso.OpenTextFile(FilePath, 1, False)
    UiReadTextFile = stream.ReadAll
    stream.Close
    Exit Function

Failed:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    On Error GoTo 0
    UiReadTextFile = ""
End Function

'------------------------------------------------------------------------------
' UiOpenStoredFile
'
' Opens a stored document with the application registered for it. An external
' link opens in the browser; a local file opens from the document repository.
'------------------------------------------------------------------------------
Public Function UiOpenStoredFile(ByVal StorageType As String, ByVal FileLocation As String) As Boolean

    Dim target As String

    On Error GoTo Failed

    target = Trim$(FileLocation)
    If Len(target) = 0 Then Exit Function

    If StrComp(StorageType, "ExternalLink", vbTextCompare) = 0 Then
        FollowHyperlink target
    Else
        target = UiResolveDocumentFile(target)
        If Dir$(target) = "" Then Exit Function
        FollowHyperlink target
    End If

    UiOpenStoredFile = True
    Exit Function

Failed:
    UiOpenStoredFile = False
End Function

'------------------------------------------------------------------------------
' UiEnsureFolder
'
' MkDir does not create intermediate directories; the export target needs two.
'------------------------------------------------------------------------------
Public Sub UiEnsureFolder(ByVal FolderPath As String)

    Dim parts() As String
    Dim current As String
    Dim index As Long
    Dim separator As String

    If Len(FolderPath) = 0 Then Exit Sub
    If Dir$(FolderPath, vbDirectory) <> "" Then Exit Sub

    separator = "\"
    parts = Split(FolderPath, separator)

    If Left$(FolderPath, 2) = "\\" Then
        current = separator & separator & parts(2)
        index = 3
    ElseIf InStr(parts(0), ":") > 0 Then
        current = parts(0) & separator
        index = 1
    Else
        current = ""
        index = 0
    End If

    For index = index To UBound(parts)
        If Len(parts(index)) > 0 Then
            If Right$(current, 1) <> separator Then current = current & separator
            current = current & parts(index)
            If Dir$(current, vbDirectory) = "" Then MkDir current
        End If
    Next index
End Sub

'------------------------------------------------------------------------------
' UiExportReport
'
' Exports one of the saved reports to PDF under the build's export directory.
'------------------------------------------------------------------------------
Public Function UiExportReport(ByVal ReportName As String, ByRef ExportPath As String) As Boolean

    Dim folder As String
    Dim fileName As String

    On Error GoTo Failed

    folder = CurrentProject.Path & "\exports"
    UiEnsureFolder folder

    fileName = ReportName & "-" & Format$(Now, "yyyymmdd-hhnnss") & ".pdf"
    ExportPath = folder & "\" & fileName

    DoCmd.OutputTo acOutputReport, ReportName, acFormatPDF, ExportPath, False
    UiExportReport = True
    Exit Function

Failed:
    ExportPath = ""
    UiExportReport = False
End Function
