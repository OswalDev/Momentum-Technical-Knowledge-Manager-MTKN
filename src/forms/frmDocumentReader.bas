Option Compare Database
Option Explicit

'==============================================================================
' frmDocumentReader - a readable view of one document version.
'
' The register and the detail screen deliberately stay compact; this screen is
' where the actual content is read. InlineText versions display
' tblDocumentVersions.DocumentContent directly. LocalFile versions resolve
' FileLocation against the document repository: text files are read into the
' content box and other formats are opened with their registered application.
'==============================================================================

Private mDocumentID As Long
Private mVersionID As Long
Private mStorageType As String
Private mFileLocation As String

Private Sub Form_Load()

    If IsNull(TempVars("mtkmVersionID")) Or IsNull(TempVars("mtkmDocumentID")) Then
        Me!lblStatus.Caption = "No document version was selected."
        Exit Sub
    End If

    mVersionID = CLng(TempVars("mtkmVersionID"))
    mDocumentID = CLng(TempVars("mtkmDocumentID"))

    LoadVersionContent
End Sub

Private Sub LoadVersionContent()

    Dim rs As DAO.Recordset
    Dim content As String

    On Error GoTo Failed

    Set rs = UiOpenQuery(QUERY_DOCUMENT_VERSION_CONTENT, "VersionID", mVersionID)
    If rs.EOF Then
        Me!lblStatus.Caption = "The selected version is no longer available."
        rs.Close
        Exit Sub
    End If

    mStorageType = Nz(rs!StorageType, "")
    mFileLocation = Nz(rs!FileLocation, "")

    Me!lblHeader.Caption = Nz(rs!DocumentCode, "") & " - " & Nz(rs!DocumentTitle, "")
    Me!lblVersion.Caption = "Version " & Nz(rs!VersionNumber, "-") & "  |  " & Nz(rs!VersionStatus, "Draft") & _
                            "  |  " & IIf(Nz(rs!IsCurrentPublished, False) = True, "Current published", "Historical")
    Me!lblIdentity.Caption = "Type: " & Nz(rs!DocumentType, "-") & "   |   Category: " & Nz(rs!CategoryName, "-")
    Me!lblPeople.Caption = "Author: " & Nz(rs!AuthorName, "-") & _
                           "   |   Created by: " & Nz(rs!CreatedByName, "-") & _
                           "   |   Reviewed by: " & Nz(rs!ReviewedByName, "-")
    Me!lblDates.Caption = "Created: " & FormatDateValue(rs!CreatedAt) & _
                          "   |   Reviewed: " & FormatDateValue(rs!ReviewedAt) & _
                          "   |   Approved: " & FormatDateValue(rs!ApprovedAt) & _
                          "   |   Review due: " & FormatDateValue(rs!ReviewDueDate)

    Me!txtDescription.Value = Nz(rs!DocumentDescription, "")
    Me!txtSummary.Value = Nz(rs!VersionSummary, "")
    Me!txtKeywords.Value = Nz(rs!Keywords, "")

    Me!lblStorage.Caption = "Storage: " & IIf(Len(mStorageType) = 0, "unknown", mStorageType)
    Me!lblFilePath.Caption = ""

    Select Case mStorageType
        Case "InlineText"
            content = Nz(rs!DocumentContent, "")
            If Len(content) = 0 Then
                content = "No content is stored for this version."
            End If
            Me!txtContent.Value = content
            Me!cmdOpenFile.Enabled = False

        Case "LocalFile"
            Me!txtContent.Value = LoadLocalFile(mFileLocation)
            Me!cmdOpenFile.Enabled = (Len(mFileLocation) > 0)

        Case "ExternalLink"
            Me!txtContent.Value = "This document is stored as an external link." & vbCrLf & vbCrLf & _
                                  mFileLocation & vbCrLf & vbCrLf & _
                                  "Select Open file to follow the link."
            Me!lblFilePath.Caption = mFileLocation
            Me!cmdOpenFile.Enabled = (Len(mFileLocation) > 0)

        Case Else
            Me!txtContent.Value = "The storage type is not recognised."
            Me!cmdOpenFile.Enabled = False
    End Select

    rs.Close
    Me!lblStatus.Caption = ""
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The document content could not be loaded: " & Err.Description
End Sub

Private Function LoadLocalFile(ByVal FileLocation As String) As String

    Dim fullPath As String
    Dim extension As String
    Dim content As String

    If Len(FileLocation) = 0 Then
        LoadLocalFile = "This version has no file location."
        Exit Function
    End If

    fullPath = UiResolveDocumentFile(FileLocation)
    Me!lblFilePath.Caption = fullPath

    If Dir$(fullPath) = "" Then
        LoadLocalFile = "The stored file was not found." & vbCrLf & vbCrLf & _
                        fullPath & vbCrLf & vbCrLf & _
                        "The record is available, but its file is missing from the document repository."
        Exit Function
    End If

    If InStrRev(fullPath, ".") > InStrRev(fullPath, "\") Then
        extension = LCase$(Mid$(fullPath, InStrRev(fullPath, ".") + 1))
    Else
        extension = ""
    End If

    If extension = "txt" Then
        content = UiReadTextFile(fullPath)
        If Len(content) = 0 Then
            LoadLocalFile = "The stored file is empty."
        Else
            LoadLocalFile = content
        End If
    Else
        If Len(extension) = 0 Then
            LoadLocalFile = "This document is stored as an external file." & _
                            vbCrLf & vbCrLf & fullPath & vbCrLf & vbCrLf & _
                            "Select Open file to read it in its application."
        Else
            LoadLocalFile = "This document is stored as a " & UCase$(extension) & " file." & _
                            vbCrLf & vbCrLf & fullPath & vbCrLf & vbCrLf & _
                            "Select Open file to read it in its application."
        End If
    End If
End Function

Private Function FormatDateValue(ByVal Value As Variant) As String

    If IsNull(Value) Or IsEmpty(Value) Then
        FormatDateValue = "-"
    Else
        FormatDateValue = Format$(CDate(Value), "yyyy-mm-dd")
    End If
End Function

Private Sub cmdOpenFile_Click()

    If mStorageType = "InlineText" Then
        Me!lblStatus.Caption = "The content is stored in the database and is shown above."
        Exit Sub
    End If

    If UiOpenStoredFile(mStorageType, mFileLocation) Then
        Me!lblStatus.Caption = "Document opened."
    Else
        Me!lblStatus.Caption = "The stored document could not be opened."
    End If
End Sub

Private Sub cmdBack_Click()

    Dim source As String

    source = Nz(TempVars("mtkmReaderSource"), "")
    If source = "frmDocumentDetails" Then
        OpenDocumentDetails mDocumentID, Me.Name
    Else
        DoCmd.OpenForm "frmDocuments", acNormal
        DoCmd.Close acForm, Me.Name, acSaveNo
    End If
End Sub

Private Sub cmdDashboard_Click()
    OpenDashboard
End Sub

Private Sub cmdDocuments_Click()
    OpenDocuments
End Sub

Private Sub cmdProcedures_Click()
    OpenProcedures
End Sub

Private Sub cmdKnowledgeBase_Click()
    OpenKnowledgeBase
End Sub

Private Sub cmdCases_Click()
    OpenReferenceCases
End Sub

Private Sub cmdVersions_Click()
    OpenVersionControl
End Sub

Private Sub cmdReports_Click()
    OpenReports
End Sub

Private Sub cmdSettings_Click()
    OpenSettings
End Sub
