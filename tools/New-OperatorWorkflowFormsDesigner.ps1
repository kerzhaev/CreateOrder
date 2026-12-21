[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$OutputDirectory,
    [switch]$Overwrite
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm' }
if ([string]::IsNullOrWhiteSpace($OutputDirectory)) { $OutputDirectory = Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules' }

function Set-DefaultFont {
    param([object]$Control, [double]$Size = 9, [bool]$Bold = $false)
    try { $Control.Font.Name = 'Segoe UI' } catch {}
    try { $Control.Font.Size = $Size } catch {}
    try { $Control.Font.Bold = $Bold } catch {}
}

function Add-Label {
    param([object]$Designer, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [string]$Caption)
    $control = $Designer.Controls.Add('Forms.Label.1', $Name, $true)
    $control.Left = $Left; $control.Top = $Top; $control.Width = $Width; $control.Height = $Height
    $control.Caption = $Caption; $control.WordWrap = $true
    if ($Name -eq 'lblTitle') { Set-DefaultFont $control 10 $true }
    elseif ($Name -eq 'lblDateFormat' -or $Name -eq 'lblSummaryTitle') { Set-DefaultFont $control 9 $true }
    else { Set-DefaultFont $control 9 $false }
    $control
}

function Add-Button {
    param([object]$Designer, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [string]$Caption)
    $control = $Designer.Controls.Add('Forms.CommandButton.1', $Name, $true)
    $control.Left = $Left; $control.Top = $Top; $control.Width = $Width; $control.Height = $Height
    $control.Caption = $Caption
    Set-DefaultFont $control 9 $false
    $control
}

function Add-CheckBox {
    param([object]$Designer, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [string]$Caption)
    $control = $Designer.Controls.Add('Forms.CheckBox.1', $Name, $true)
    $control.Left = $Left; $control.Top = $Top; $control.Width = $Width; $control.Height = $Height
    $control.Caption = $Caption
    Set-DefaultFont $control 9 $false
    $control
}

function Add-OptionButton {
    param([object]$Designer, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [string]$Caption)
    $control = $Designer.Controls.Add('Forms.OptionButton.1', $Name, $true)
    $control.Left = $Left; $control.Top = $Top; $control.Width = $Width; $control.Height = $Height
    $control.Caption = $Caption
    Set-DefaultFont $control 9 $false
    $control
}

function Add-TextBox {
    param([object]$Designer, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [bool]$Locked)
    $control = $Designer.Controls.Add('Forms.TextBox.1', $Name, $true)
    $control.Left = $Left; $control.Top = $Top; $control.Width = $Width; $control.Height = $Height
    $control.MultiLine = $true; $control.ScrollBars = 2; $control.WordWrap = $true
    $control.Locked = $Locked; $control.EnterKeyBehavior = $true
    Set-DefaultFont $control 9 $false
    $control
}

function Add-SingleLineTextBox {
    param([object]$Designer, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height)
    $control = $Designer.Controls.Add('Forms.TextBox.1', $Name, $true)
    $control.Left = $Left; $control.Top = $Top; $control.Width = $Width; $control.Height = $Height
    $control.MultiLine = $false; $control.ScrollBars = 0; $control.WordWrap = $false
    $control.Locked = $false; $control.EnterKeyBehavior = $false
    Set-DefaultFont $control 9 $false
    $control
}

function Add-ListBox {
    param([object]$Designer, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [int]$ColumnCount = 9, [int]$MultiSelect = 0)
    $control = $Designer.Controls.Add('Forms.ListBox.1', $Name, $true)
    $control.Left = $Left; $control.Top = $Top; $control.Width = $Width; $control.Height = $Height
    $control.ColumnCount = $ColumnCount; $control.MultiSelect = $MultiSelect; $control.IntegralHeight = $false
    Set-DefaultFont $control 9 $false
    $control
}

if (Get-Process EXCEL -ErrorAction SilentlyContinue) { throw 'Excel is running. Close Excel before generating operator workflow forms.' }
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedOutput = [IO.Path]::GetFullPath($OutputDirectory)
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$buildDirectory = Join-Path $projectRoot "Trash\operator-workflow-forms-designer-$stamp"
$buildWorkbook = Join-Path $buildDirectory 'CreateOrder.operator-workflow-forms-build.xlsm'
New-Item -ItemType Directory -Path $buildDirectory -Force | Out-Null
Copy-Item -LiteralPath $resolvedWorkbook -Destination $buildWorkbook -Force

$previewCode = @'
Option Explicit

Private mStatus As String
Private mFilterMode As String
Private mSearchText As String

Private Sub UserForm_Initialize()
    Me.Caption = t("operator.preview.title", "Journal transfer preview")
    lblTitle.Caption = t("operator.preview.instruction", "Review the proposed transfer before writing to DSO.")
    lblColumns.Caption = t("operator.preview.columns", "Source row | Personal number | Name | Before | After | Days | Action | Result | Reason")
    btnGoToError.Caption = t("operator.preview.go_to_error", "Go to error")
    btnSkip.Caption = t("operator.preview.skip", "Skip row")
    btnOpenDso.Caption = t("operator.preview.open_dso", "Open DSO")
    btnDocuments.Caption = t("operator.preview.documents", "Documents")
    btnClose.Caption = t("operator.preview.close", "Close")
    btnTransfer.Caption = t("operator.preview.transfer", "Transfer to DSO")
    btnFilterAll.Caption = t("operator.preview.filter_all", "All")
    btnFilterErrors.Caption = t("operator.preview.filter_errors", "Errors only")
    btnFilterChanges.Caption = t("operator.preview.filter_changes", "Changes")
    btnFilterUnchanged.Caption = t("operator.preview.filter_unchanged", "No changes")
    lblSearch.Caption = t("operator.preview.search", "Search")
    txtSearch.Text = vbNullString
    mFilterMode = "ALL"
    mSearchText = vbNullString
    btnClose.Cancel = True
    btnTransfer.Default = False
    lstRows.ColumnWidths = "42 pt;70 pt;110 pt;80 pt;80 pt;38 pt;64 pt;92 pt;140 pt"
    btnOpenDso.Enabled = False
    btnDocuments.Enabled = False
    mStatus = mdlOperatorWorkflowV2.GetOperatorJournalPreviewStatus()
    RenderRows
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub RenderRows()
    Dim ws As Worksheet
    Dim rowNumber As Long
    Dim listIndex As Long
    Dim columnNumber As Long
    Dim valueText As String
    Dim sourceRowText As String
    Dim hasPreviewData As Boolean

    lstRows.Clear
    Set ws = ThisWorkbook.Worksheets(mdlOperatorWorkflowV2.JournalSheetName())
    For rowNumber = 306 To 805
        hasPreviewData = False
        For columnNumber = 1 To 8
            If Len(CellText(ws.Cells(rowNumber, columnNumber))) > 0 Then
                hasPreviewData = True
                Exit For
            End If
        Next columnNumber
        If Not hasPreviewData Then Exit For
        valueText = CellText(ws.Cells(rowNumber, 1))
        sourceRowText = CellText(ws.Cells(rowNumber, 9))
        If Len(sourceRowText) = 0 Then sourceRowText = CStr(SourceRowForPersonalNumber(valueText))
        If ShouldShowPreviewRow(valueText, CellText(ws.Cells(rowNumber, 2)), CellText(ws.Cells(rowNumber, 7))) Then
            lstRows.AddItem sourceRowText
            listIndex = lstRows.ListCount - 1
            lstRows.List(listIndex, 1) = valueText
            For columnNumber = 2 To 8
                lstRows.List(listIndex, columnNumber) = CellText(ws.Cells(rowNumber, columnNumber))
            Next columnNumber
        End If
    Next rowNumber
    lblSummary.Caption = BuildSummaryCaption()
    txtDetail.Text = t("operator.preview.choose_row", "Select a row to see its details.")
    btnTransfer.Enabled = (Left$(mStatus, 3) = "OK|" And mStatus <> "OK|EMPTY")
    If lstRows.ListCount > 0 Then
        lstRows.ListIndex = 0
        RenderSelected
    End If
End Sub

Private Function BuildSummaryCaption() As String
    Dim summary As String
    summary = mdlAttractionJournal.GetAttractionJournalPreviewSummary()
    If Len(summary) = 0 Then
        BuildSummaryCaption = FriendlyStatus(mStatus) & " | " & CStr(lstRows.ListCount) & " " & t("operator.preview.rows", "rows")
        Exit Function
    End If
    BuildSummaryCaption = FriendlyStatus(mStatus) & " | " & _
        t("operator.preview.period", "Period") & ": " & SummaryValue(summary, "period") & " | " & _
        t("operator.preview.total", "Total") & ": " & SummaryValue(summary, "total") & " | " & _
        t("operator.preview.add", "add") & ": " & SummaryValue(summary, "add") & "; " & _
        t("operator.preview.change", "change") & ": " & SummaryValue(summary, "change") & "; " & _
        t("operator.preview.unchanged", "unchanged") & ": " & SummaryValue(summary, "unchanged") & "; " & _
        t("operator.preview.skip_count", "skip") & ": " & SummaryValue(summary, "skip") & "; " & _
        t("operator.preview.errors", "errors") & ": " & SummaryValue(summary, "errors")
End Function

Private Function ShouldShowPreviewRow(ByVal personalNumber As String, ByVal fio As String, ByVal resultText As String) As Boolean
    Dim searchableText As String

    Select Case mFilterMode
        Case "ERRORS"
            If Not mdlAttractionJournal.IsAttractionJournalPreviewError(resultText) Then Exit Function
        Case "CHANGES"
            If StrComp(resultText, t("operator.preview.result_change_code", mdlHelper.Ru(1041, 1091, 1076, 1077, 1090, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085)), vbTextCompare) <> 0 Then Exit Function
        Case "UNCHANGED"
            If StrComp(resultText, t("operator.preview.result_no_change_code", mdlHelper.Ru(1041, 1077, 1079, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1081)), vbTextCompare) <> 0 Then Exit Function
    End Select

    searchableText = personalNumber & " " & fio & " " & resultText
    If Len(mSearchText) > 0 And InStr(1, searchableText, mSearchText, vbTextCompare) = 0 Then Exit Function
    ShouldShowPreviewRow = True
End Function

Private Sub SetFilter(ByVal filterMode As String)
    mFilterMode = filterMode
    RenderRows
End Sub

Public Sub SetFilterMode(ByVal filterMode As String)
    SetFilter filterMode
End Sub

Private Sub btnFilterAll_Click()
    SetFilter "ALL"
End Sub

Private Sub btnFilterErrors_Click()
    SetFilter "ERRORS"
End Sub

Private Sub btnFilterChanges_Click()
    SetFilter "CHANGES"
End Sub

Private Sub btnFilterUnchanged_Click()
    SetFilter "UNCHANGED"
End Sub

Private Sub txtSearch_Change()
    mSearchText = Trim$(txtSearch.Text)
    RenderRows
End Sub

Private Function SummaryValue(ByVal summary As String, ByVal key As String) As String
    Dim item As Variant
    Dim prefix As String
    prefix = key & "="
    For Each item In Split(summary, "|")
        If Left$(CStr(item), Len(prefix)) = prefix Then
            SummaryValue = Mid$(CStr(item), Len(prefix) + 1)
            Exit Function
        End If
    Next item
End Function

Private Sub lstRows_Click()
    RenderSelected
End Sub

Private Sub lstRows_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    GoToSelectedRow
End Sub

Private Sub RenderSelected()
    Dim selectedIndex As Long
    Dim detailText As String

    selectedIndex = lstRows.ListIndex
    If selectedIndex < 0 Then Exit Sub
    detailText = t("operator.preview.source_row", "Source row") & ": " & CStr(lstRows.List(selectedIndex, 0)) & vbCrLf
    detailText = detailText & t("operator.preview.name", "Name") & ": " & CStr(lstRows.List(selectedIndex, 2)) & vbCrLf
    detailText = detailText & t("operator.preview.personal_number", "Personal number") & ": " & CStr(lstRows.List(selectedIndex, 1)) & vbCrLf
    detailText = detailText & t("operator.preview.days", "Days") & ": " & CStr(lstRows.List(selectedIndex, 5)) & vbCrLf
    detailText = detailText & t("operator.preview.before", "Before") & ": " & CStr(lstRows.List(selectedIndex, 3)) & vbCrLf
    detailText = detailText & t("operator.preview.after", "After") & ": " & CStr(lstRows.List(selectedIndex, 4)) & vbCrLf
    detailText = detailText & t("operator.preview.result", "Result") & ": " & CStr(lstRows.List(selectedIndex, 7)) & vbCrLf
    detailText = detailText & t("operator.preview.reason", "Reason") & ": " & CStr(lstRows.List(selectedIndex, 8))
    txtDetail.Text = detailText
End Sub

Private Sub btnGoToError_Click()
    Dim i As Long
    For i = 0 To lstRows.ListCount - 1
        If mdlAttractionJournal.IsAttractionJournalPreviewError(CStr(lstRows.List(i, 7))) Then
            lstRows.ListIndex = i
            GoToSelectedRow
            Exit Sub
        End If
    Next i
    If mFilterMode <> "ERRORS" Or Len(mSearchText) > 0 Then
        mFilterMode = "ERRORS"
        mSearchText = vbNullString
        txtSearch.Text = vbNullString
        RenderRows
        For i = 0 To lstRows.ListCount - 1
            If mdlAttractionJournal.IsAttractionJournalPreviewError(CStr(lstRows.List(i, 7))) Then
                lstRows.ListIndex = i
                GoToSelectedRow
                Exit Sub
            End If
        Next i
    End If
    txtDetail.Text = t("operator.preview.no_error", "No error row was found.")
End Sub

Private Sub btnSkip_Click()
    Dim personalNumber As String
    If lstRows.ListIndex < 0 Then Exit Sub
    personalNumber = CStr(lstRows.List(lstRows.ListIndex, 1))
    If mdlOperatorWorkflowV2.SkipJournalRowByPersonalNumber(personalNumber) Then
        mStatus = mdlOperatorWorkflowV2.RebuildOperatorJournalPreview()
        RenderRows
    Else
        txtDetail.Text = t("operator.preview.skip_failed", "The selected row cannot be skipped.")
    End If
End Sub

Private Sub btnTransfer_Click()
    Dim resultText As String
    If Left$(mStatus, 3) <> "OK|" Or mStatus = "OK|EMPTY" Then
        txtDetail.Text = t("operator.preview.transfer_blocked", "Transfer is blocked. Correct the errors and run the check again.")
        Exit Sub
    End If
    resultText = mdlAttractionJournal.CommitAttractionJournalTransfer(False)
    If Left$(resultText, 3) = "OK|" Then
        txtDetail.Text = t("operator.preview.transfer_done", "Transfer completed. The workbook has not been saved.") & vbCrLf & FriendlyTransferResult(resultText)
        btnTransfer.Enabled = False
        btnOpenDso.Enabled = True
        btnDocuments.Enabled = True
    Else
        txtDetail.Text = t("operator.preview.transfer_failed", "Transfer was not completed. Review the result and retry.")
    End If
End Sub

Private Function FriendlyTransferResult(ByVal rawResult As String) As String
    If Left$(rawResult, 3) = "OK|" Then
        FriendlyTransferResult = Mid$(rawResult, 4)
    ElseIf Left$(rawResult, 8) = "INVALID|" Then
        FriendlyTransferResult = t("operator.preview.transfer_blocked", "Transfer is blocked. Correct the errors and run the check again.")
    Else
        FriendlyTransferResult = t("operator.preview.transfer_failed", "Transfer was not completed. Review the result and retry.")
    End If
End Function

Private Sub btnOpenDso_Click()
    ThisWorkbook.Worksheets(mdlOperatorWorkflowV2.DsoSheetName()).Activate
    Application.Goto ThisWorkbook.Worksheets(mdlOperatorWorkflowV2.DsoSheetName()).Cells(2, 1), True
End Sub

Private Sub btnDocuments_Click()
    frmDsoDocumentPackage.Show
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub GoToSelectedRow()
    Dim selectedIndex As Long
    If lstRows.ListIndex < 0 Then Exit Sub
    selectedIndex = lstRows.ListIndex
    Me.Hide
    mdlOperatorWorkflowV2.GoToJournalRowByPersonalNumber CStr(lstRows.List(selectedIndex, 1))
    Unload Me
End Sub

Private Function FriendlyStatus(ByVal rawStatus As String) As String
    If Left$(rawStatus, 3) = "OK|" Then
        FriendlyStatus = t("operator.preview.ready", "Review the proposed changes.")
    ElseIf Left$(rawStatus, 8) = "INVALID|" Then
        FriendlyStatus = t("operator.preview.invalid", "Some rows need attention before transfer.")
    Else
        FriendlyStatus = t("operator.preview.failed", "The preview could not be completed.")
    End If
End Function

Private Function CellText(ByVal cell As Range) As String
    On Error GoTo Failed
    If IsError(cell.Value2) Or IsEmpty(cell.Value2) Then Exit Function
    CellText = Trim$(CStr(cell.Value2))
    Exit Function
Failed:
    CellText = vbNullString
End Function

Private Function SourceRowForPersonalNumber(ByVal personalNumber As String) As Long
    Dim rowNumber As Long
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(mdlOperatorWorkflowV2.JournalSheetName())
    For rowNumber = 8 To 300
        If StrComp(CellText(ws.Cells(rowNumber, 4)), personalNumber, vbTextCompare) = 0 Then
            SourceRowForPersonalNumber = rowNumber
            Exit Function
        End If
    Next rowNumber
End Function
'@

$packageCode = @'
Option Explicit

Private mFailedRoutes As String

Private Sub UserForm_Initialize()
    Me.Caption = t("operator.package.title", "DSO document package")
    lblTitle.Caption = t("operator.package.instruction", "Choose documents to create from the DSO sheet.")
    lblScope.Caption = mdlOperatorWorkflowV2.BuildDsoScopeSummary()
    chkMainOrder.Caption = t("operator.package.main", "Main DSO order")
    chkRiskOrder.Caption = t("operator.package.risk", "Risk order")
    chkDsoReports.Caption = t("operator.package.dso_reports", "DSO reports")
    chkRiskReports.Caption = t("operator.package.risk_reports", "Risk reports")
    chkCertificate.Caption = t("operator.package.certificate", "DSO certificates")
    chkAttractionList.Caption = t("operator.package.attraction_list", "Attraction list")
    lblDateFormat.Caption = t("operator.package.date_format", "Date format for the main order")
    optNumeric.Caption = t("operator.package.numeric", "Numeric dates")
    optWords.Caption = t("operator.package.words", "Months in words")
    lblFolder.Caption = t("operator.package.folder", "Output folder")
    btnBrowse.Caption = t("operator.package.browse", "Browse")
    btnOpenFolder.Caption = t("operator.package.open_folder", "Open last package folder")
    btnRun.Caption = t("operator.package.run", "Create selected")
    btnStop.Caption = t("operator.package.stop", "Stop after current")
    btnRetry.Caption = t("operator.package.retry", "Retry failures")
    btnClose.Caption = t("operator.package.close", "Close")
    lblProgress.Caption = t("operator.package.ready", "Ready")
    txtFolder.Text = mdlOperatorWorkflowV2.BuildDefaultOutputFolder()
    txtResults.Text = t("operator.package.summary", "Select documents and an output folder.")
    chkMainOrder.Value = True
    chkDsoReports.Value = True
    chkCertificate.Value = True
    optNumeric.Value = True
    btnStop.Enabled = False
    btnRetry.Enabled = False
    btnClose.Cancel = True
    btnRun.Default = False
    mFailedRoutes = vbNullString
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If mdlOperatorWorkflowV2.IsPackageRunning() Then
        Cancel = True
        mdlOperatorWorkflowV2.RequestPackageStop
        lblProgress.Caption = t("operator.package.stop_requested", "Stop requested after the current document.")
    End If
End Sub

Public Sub SetProgressText(ByVal progressText As String)
    lblProgress.Caption = progressText
    DoEvents
End Sub

Private Sub btnBrowse_Click()
    Dim dialog As Object
    On Error GoTo Failed
    Set dialog = Application.FileDialog(4)
    dialog.AllowMultiSelect = False
    dialog.Title = t("operator.package.folder_picker", "Choose the output folder")
    If dialog.Show = -1 Then txtFolder.Text = CStr(dialog.SelectedItems(1))
    Exit Sub
Failed:
    lblProgress.Caption = Err.Description
End Sub

Private Sub btnOpenFolder_Click()
    mdlOperatorWorkflowV2.OpenLastPackageFolder
End Sub

Private Sub btnRun_Click()
    RunPackage SelectedRoutes()
End Sub

Private Sub btnRetry_Click()
    If Len(Trim$(mFailedRoutes)) > 0 Then RunPackage mFailedRoutes
End Sub

Private Sub btnStop_Click()
    If mdlOperatorWorkflowV2.IsPackageRunning() Then
        mdlOperatorWorkflowV2.RequestPackageStop
        lblProgress.Caption = t("operator.package.stop_requested", "Stop requested after the current document.")
    End If
End Sub

Private Sub btnClose_Click()
    If mdlOperatorWorkflowV2.IsPackageRunning() Then
        mdlOperatorWorkflowV2.RequestPackageStop
        Exit Sub
    End If
    Unload Me
End Sub

Private Sub RunPackage(ByVal routes As String)
    Dim resultText As String
    If Len(Trim$(routes)) = 0 Then
        lblProgress.Caption = t("operator.package.no_selection", "Select at least one document.")
        Exit Sub
    End If
    If Len(Trim$(txtFolder.Text)) = 0 Then txtFolder.Text = ThisWorkbook.Path
    btnRun.Enabled = False
    btnRetry.Enabled = False
    btnStop.Enabled = True
    lblProgress.Caption = t("operator.package.running_short", "Creating documents...")
    resultText = mdlOperatorWorkflowV2.RunDsoDocumentPackage(routes, Trim$(txtFolder.Text), CBool(optWords.Value))
    mFailedRoutes = mdlOperatorWorkflowV2.GetLastFailedRoutes()
    txtResults.Text = FriendlyPackageReport(mdlOperatorWorkflowV2.GetLastPackageReport())
    btnRun.Enabled = True
    btnStop.Enabled = False
    btnRetry.Enabled = (Len(Trim$(mFailedRoutes)) > 0)
    If Left$(resultText, 3) = "OK|" Then
        lblProgress.Caption = t("operator.package.completed", "Completed")
    ElseIf Left$(resultText, 7) = "CANCEL|" Then
        lblProgress.Caption = t("operator.package.cancelled", "Stopped by the user")
    Else
        lblProgress.Caption = t("operator.package.partial", "Completed with issues")
    End If
End Sub

Private Function FriendlyPackageReport(ByVal rawReport As String) As String
    Dim lineText As Variant
    Dim formattedText As String
    For Each lineText In Split(rawReport, vbCrLf)
        If Len(Trim$(CStr(lineText))) > 0 Then
            If Left$(CStr(lineText), 5) = "PASS|" Then
                formattedText = formattedText & t("operator.package.report_ok", "Ready") & ": " & Mid$(CStr(lineText), 6)
            ElseIf Left$(CStr(lineText), 5) = "FAIL|" Then
                formattedText = formattedText & t("operator.package.report_error", "Error") & ": " & Mid$(CStr(lineText), 6)
            ElseIf Left$(CStr(lineText), 9) = "STOPPED |" Then
                formattedText = formattedText & t("operator.package.report_stopped", "Stopped") & ": " & Mid$(CStr(lineText), 10)
            Else
                formattedText = formattedText & CStr(lineText)
            End If
            formattedText = formattedText & vbCrLf
        End If
    Next lineText
    FriendlyPackageReport = formattedText
End Function

Private Function SelectedRoutes() As String
    If chkMainOrder.Value Then SelectedRoutes = AddRoute(SelectedRoutes, "MAIN")
    If chkRiskOrder.Value Then SelectedRoutes = AddRoute(SelectedRoutes, "RISK")
    If chkDsoReports.Value Then SelectedRoutes = AddRoute(SelectedRoutes, "DSO_REPORTS")
    If chkRiskReports.Value Then SelectedRoutes = AddRoute(SelectedRoutes, "RISK_REPORTS")
    If chkCertificate.Value Then SelectedRoutes = AddRoute(SelectedRoutes, "CERTIFICATE")
    If chkAttractionList.Value Then SelectedRoutes = AddRoute(SelectedRoutes, "ATTRACTION_LIST")
End Function

Private Function AddRoute(ByVal currentText As String, ByVal routeKey As String) As String
    If Len(currentText) > 0 Then currentText = currentText & ","
    AddRoute = currentText & routeKey
End Function
'@

$pickerCode = @'
Option Explicit

Private mStaffCache() As String
Private mStaffCount As Long
Private mStaffLoaded As Boolean

Private Sub UserForm_Initialize()
    Me.Caption = t("operator.picker.title", "Select staff")
    lblTitle.Caption = t("operator.picker.instruction", "Select employees and add them to the current journal month.")
    lblSearch.Caption = t("operator.picker.search", "Search")
    lblColumns.Caption = t("operator.picker.columns", "Personal number | Name | Rank | Position | Unit")
    btnAdd.Caption = t("operator.picker.add", "Add to journal")
    btnCancel.Caption = t("operator.picker.cancel", "Cancel")
    lstStaff.ColumnWidths = "76 pt;190 pt;124 pt;210 pt;140 pt"
    btnCancel.Cancel = True
    btnAdd.Default = False
    btnAdd.Enabled = False
    mStaffLoaded = False
    mStaffCount = 0
    CacheStaffRows
    RenderStaffRows
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub txtSearch_Change()
    RenderStaffRows
End Sub

Private Sub lstStaff_Click()
    UpdateSelectionStatus
End Sub

Private Sub lstStaff_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If lstStaff.ListIndex < 0 Then Exit Sub
    Dim personalNumber As String
    personalNumber = CStr(lstStaff.List(lstStaff.ListIndex, 0))
    If Len(Trim$(personalNumber)) = 0 Then Exit Sub
    mdlAttractionJournal.AddAttractionJournalEmployeesFromList personalNumber
    Unload Me
End Sub

Private Sub btnAdd_Click()
    Dim rowIndex As Long
    Dim selectedNumbers As String
    If CountSelectedRows() = 0 Then
        lblStatus.Caption = t("operator.picker.no_selection", "Select at least one employee.")
        Exit Sub
    End If
    For rowIndex = 0 To lstStaff.ListCount - 1
        If lstStaff.Selected(rowIndex) Then
            If Len(selectedNumbers) > 0 Then selectedNumbers = selectedNumbers & vbCrLf
            selectedNumbers = selectedNumbers & CStr(lstStaff.List(rowIndex, 0))
        End If
    Next rowIndex
    mdlAttractionJournal.AddAttractionJournalEmployeesFromList selectedNumbers
    Unload Me
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub CacheStaffRows()
    Dim ws As Worksheet
    Dim lastRow As Long, rowNumber As Long, lastCol As Long
    Dim colTable As Long
    Dim dataArr As Variant
    Dim personalNumber As String, fio As String, rankText As String
    Dim positionText As String, unitText As String, tableText As String

    On Error GoTo Failed
    mdlHelper.EnsureStaffColumnsInitialized
    Set ws = mdlHelper.GetStaffWorksheet()
    If ws Is Nothing Then Err.Raise 2103, , "Staff sheet is not available."
    If mdlHelper.colLichniyNomer_Global = 0 Or mdlHelper.colFIO_Global = 0 Then Err.Raise 2104, , "Required staff columns are not available."
    colTable = mdlHelper.FindTableNumberColumn(ws)
    lastRow = ws.Cells(ws.Rows.Count, mdlHelper.colLichniyNomer_Global).End(xlUp).Row
    mStaffCount = 0
    If lastRow < 2 Then
        mStaffLoaded = True
        Exit Sub
    End If
    lastCol = mdlHelper.colLichniyNomer_Global
    If mdlHelper.colFIO_Global > lastCol Then lastCol = mdlHelper.colFIO_Global
    If mdlHelper.colZvanie_Global > lastCol Then lastCol = mdlHelper.colZvanie_Global
    If mdlHelper.colDolzhnost_Global > lastCol Then lastCol = mdlHelper.colDolzhnost_Global
    If mdlHelper.colVoinskayaChast_Global > lastCol Then lastCol = mdlHelper.colVoinskayaChast_Global
    If colTable > lastCol Then lastCol = colTable

    dataArr = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol)).Value2
    ReDim mStaffCache(1 To UBound(dataArr, 1), 0 To 5)
    For rowNumber = 1 To UBound(dataArr, 1)
        personalNumber = ArrayCellText(dataArr(rowNumber, mdlHelper.colLichniyNomer_Global))
        If Len(personalNumber) > 0 Then
            fio = ArrayCellText(dataArr(rowNumber, mdlHelper.colFIO_Global))
            rankText = vbNullString
            positionText = vbNullString
            unitText = vbNullString
            tableText = vbNullString
            If mdlHelper.colZvanie_Global > 0 Then rankText = ArrayCellText(dataArr(rowNumber, mdlHelper.colZvanie_Global))
            If mdlHelper.colDolzhnost_Global > 0 Then positionText = ArrayCellText(dataArr(rowNumber, mdlHelper.colDolzhnost_Global))
            If mdlHelper.colVoinskayaChast_Global > 0 Then unitText = ArrayCellText(dataArr(rowNumber, mdlHelper.colVoinskayaChast_Global))
            If colTable > 0 Then tableText = ArrayCellText(dataArr(rowNumber, colTable))
            mStaffCount = mStaffCount + 1
            mStaffCache(mStaffCount, 0) = personalNumber
            mStaffCache(mStaffCount, 1) = fio
            mStaffCache(mStaffCount, 2) = rankText
            mStaffCache(mStaffCount, 3) = positionText
            mStaffCache(mStaffCount, 4) = unitText
            mStaffCache(mStaffCount, 5) = LCase$(personalNumber & " " & fio & " " & rankText & " " & positionText & " " & unitText & " " & tableText)
        End If
    Next rowNumber
    mStaffLoaded = True
    Exit Sub
Failed:
    mStaffLoaded = False
    mStaffCount = 0
    lblStatus.Caption = Err.Description
    btnAdd.Enabled = False
End Sub

Private Sub RenderStaffRows()
    Dim filterText As String
    Dim i As Long
    Dim listIndex As Long

    If Not mStaffLoaded Then Exit Sub
    filterText = LCase$(Trim$(txtSearch.Text))
    lstStaff.Clear
    For i = 1 To mStaffCount
        If Len(filterText) = 0 Or InStr(1, mStaffCache(i, 5), filterText, vbTextCompare) > 0 Then
            lstStaff.AddItem mStaffCache(i, 0)
            listIndex = lstStaff.ListCount - 1
            lstStaff.List(listIndex, 1) = mStaffCache(i, 1)
            lstStaff.List(listIndex, 2) = mStaffCache(i, 2)
            lstStaff.List(listIndex, 3) = mStaffCache(i, 3)
            lstStaff.List(listIndex, 4) = mStaffCache(i, 4)
        End If
    Next i
    UpdateSelectionStatus
    If lstStaff.ListCount = 0 Then lblStatus.Caption = t("operator.picker.no_match", "No matching employees were found.")
End Sub

Private Sub UpdateSelectionStatus()
    Dim selectedCount As Long
    selectedCount = CountSelectedRows()
    lblStatus.Caption = tf("operator.picker.selected", "Selected: {count}", "{count}", CStr(selectedCount))
    btnAdd.Enabled = (selectedCount > 0)
End Sub

Private Function CountSelectedRows() As Long
    Dim rowIndex As Long
    For rowIndex = 0 To lstStaff.ListCount - 1
        If lstStaff.Selected(rowIndex) Then CountSelectedRows = CountSelectedRows + 1
    Next rowIndex
End Function

Private Function ArrayCellText(ByVal rawValue As Variant) As String
    On Error GoTo Failed
    If IsError(rawValue) Or IsEmpty(rawValue) Then Exit Function
    ArrayCellText = Trim$(CStr(rawValue))
    Exit Function
Failed:
    ArrayCellText = vbNullString
End Function
'@

$numberListCode = @'
Option Explicit

Private mPreviewRaw As String
Private mPreviewState As String

Private Sub UserForm_Initialize()
    Me.Caption = t("operator.add_list.title", "Add employees by personal number")
    lblTitle.Caption = t("operator.add_list.instruction", "Paste one or more personal numbers. You can use spaces, commas, semicolons, line breaks, or an Excel column.")
    lblHint.Caption = t("operator.add_list.hint", "Review the preflight summary before adding. Changing the list requires a new check.")
    lblSummaryTitle.Caption = t("operator.add_list.summary.title", "Preflight summary")
    btnPreview.Caption = t("operator.add_list.preview", "Check list")
    btnAdd.Caption = t("operator.add_list.add", "Add to journal")
    btnCancel.Caption = t("operator.add_list.cancel", "Cancel")
    txtSummary.Text = t("operator.add_list.summary.empty", "Paste personal numbers and click Check list.")
    btnCancel.Cancel = True
    btnAdd.Default = False
    btnAdd.Enabled = False
    mPreviewRaw = vbNullString
    mPreviewState = vbNullString
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub txtNumbers_Change()
    mPreviewRaw = vbNullString
    mPreviewState = vbNullString
    btnAdd.Enabled = False
    lblSummaryTitle.Caption = t("operator.add_list.summary.title", "Preflight summary")
End Sub

Private Sub btnPreview_Click()
    Dim resultText As String
    On Error GoTo Failed
    resultText = mdlAttractionJournal.BuildAttractionJournalEmployeeListPreview(txtNumbers.Text)
    mPreviewRaw = txtNumbers.Text
    mPreviewState = ParseState(resultText)
    txtSummary.Text = FormatPreview(resultText)
    btnAdd.Enabled = (mPreviewState = "READY")
    Exit Sub
Failed:
    mPreviewState = "FAIL"
    txtSummary.Text = Err.Description
    btnAdd.Enabled = False
End Sub

Private Sub btnAdd_Click()
    On Error GoTo Failed
    If mPreviewState <> "READY" Or StrComp(txtNumbers.Text, mPreviewRaw, vbBinaryCompare) <> 0 Then
        txtSummary.Text = t("operator.add_list.summary.stale", "The list changed. Check it again before adding.")
        btnAdd.Enabled = False
        Exit Sub
    End If
    mdlAttractionJournal.AddAttractionJournalEmployeesFromList txtNumbers.Text
    Unload Me
    Exit Sub
Failed:
    txtSummary.Text = Err.Description
    btnAdd.Enabled = False
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Function ParseState(ByVal resultText As String) As String
    Dim parts As Variant
    parts = Split(resultText, "|")
    If UBound(parts) >= 0 Then ParseState = CStr(parts(0))
End Function

Private Function FormatPreview(ByVal resultText As String) As String
    Dim parts As Variant
    Dim details As String
    Dim summary As String

    parts = Split(resultText, "|")
    If UBound(parts) < 1 Then
        FormatPreview = resultText
        Exit Function
    End If
    If CStr(parts(0)) = "INVALID" Or CStr(parts(0)) = "FAIL" Then
        FormatPreview = Mid$(resultText, InStr(1, resultText, "|", vbBinaryCompare) + 1)
        Exit Function
    End If
    If UBound(parts) < 10 Then
        FormatPreview = resultText
        Exit Function
    End If

    summary = tf("operator.add_list.summary.period", "Period: {period}", "{period}", CStr(parts(1))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.total", "Input values: {count}", "{count}", CStr(parts(2))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.found", "Found in staff: {count}", "{count}", CStr(parts(3))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.addable", "Will be added: {count}", "{count}", CStr(parts(4))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.already", "Already in journal: {count}", "{count}", CStr(parts(5))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.repeated", "Repeated in input: {count}", "{count}", CStr(parts(6))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.unknown", "Not found in staff: {count}", "{count}", CStr(parts(7))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.ambiguous", "Ambiguous matches: {count}", "{count}", CStr(parts(8))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.full", "No free journal row: {count}", "{count}", CStr(parts(9))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.capacity", "Free journal rows: {count}", "{count}", CStr(parts(10)))

    If UBound(parts) >= 11 Then details = CStr(parts(11))
    If Len(details) > 0 Then
        summary = summary & vbCrLf & vbCrLf & t("operator.add_list.summary.details", "Details:") & vbCrLf & details
    ElseIf CStr(parts(0)) = "READY" Then
        summary = summary & vbCrLf & vbCrLf & t("operator.add_list.summary.ready", "Review the summary and click Add to journal.")
    Else
        summary = summary & vbCrLf & vbCrLf & t("operator.add_list.summary.no_addable", "There are no rows to add. Correct the list or close the form.")
    End If
    FormatPreview = summary
End Function
'@

$excel = $null
$book = $null
$forms = @(
    [pscustomobject]@{ Name = 'frmAttractionTransferPreview'; ComponentName = 'frmOWV2PreviewBuild'; Caption = 'Journal transfer preview'; Width = 780; Height = 524; Code = $previewCode },
    [pscustomobject]@{ Name = 'frmDsoDocumentPackage'; ComponentName = 'frmOWV2PackageBuild'; Caption = 'DSO document package'; Width = 780; Height = 564; Code = $packageCode },
    [pscustomobject]@{ Name = 'frmAttractionJournalStaffPicker'; ComponentName = 'frmOWV2StaffPickerBuild'; Caption = 'Select staff'; Width = 820; Height = 550; Code = $pickerCode },
    [pscustomobject]@{ Name = 'frmAttractionJournalNumberList'; ComponentName = 'frmOWV2NumberListBuild'; Caption = 'Add employees by number'; Width = 652; Height = 524; Code = $numberListCode }
)
$manifests = @{}
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false; $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($buildWorkbook, 0, $false)
    foreach ($form in $forms) {
        $frmPath = Join-Path $resolvedOutput ($form.Name + '.frm')
        $frxPath = Join-Path $resolvedOutput ($form.Name + '.frx')
        $layoutPath = Join-Path $resolvedOutput ($form.Name + '.layout.csv')
        foreach ($path in @($frmPath, $frxPath, $layoutPath)) {
            if (Test-Path -LiteralPath $path) {
                if ($Overwrite) { Remove-Item -LiteralPath $path -Force }
                else { throw "Target artifact already exists: $path" }
            }
        }

        $component = $book.VBProject.VBComponents.Add(3)
        $component.Name = $form.ComponentName
        $designer = $component.Designer
        $component.Properties.Item('Caption').Value = $form.Caption
        $component.Properties.Item('Width').Value = [string]$form.Width
        $component.Properties.Item('Height').Value = [string]$form.Height
        $component.Properties.Item('StartUpPosition').Value = 1

        $layout = [Collections.Generic.List[object]]::new()
        if ($form.Name -eq 'frmAttractionTransferPreview') {
            $controls = @(
                (Add-Label $designer 'lblTitle' 12 10 744 24 'Review the proposed transfer before writing to DSO.'),
                (Add-Label $designer 'lblSummary' 12 38 744 22 'Preview is ready.'),
                (Add-Button $designer 'btnFilterAll' 12 66 62 24 'All'),
                (Add-Button $designer 'btnFilterErrors' 80 66 102 24 'Errors only'),
                (Add-Button $designer 'btnFilterChanges' 188 66 94 24 'Changes'),
                (Add-Button $designer 'btnFilterUnchanged' 288 66 114 24 'No changes'),
                (Add-Label $designer 'lblSearch' 412 68 48 20 'Search'),
                (Add-SingleLineTextBox $designer 'txtSearch' 464 66 292 24),
                (Add-Label $designer 'lblColumns' 12 94 744 20 'Source row | Personal number | Name | Before | After | Days | Action | Result | Reason'),
                (Add-ListBox $designer 'lstRows' 12 118 744 260),
                (Add-TextBox $designer 'txtDetail' 12 386 744 56 $true),
                (Add-Button $designer 'btnGoToError' 12 452 92 28 'Go to error'),
                (Add-Button $designer 'btnSkip' 110 452 118 28 'Skip row'),
                (Add-Button $designer 'btnOpenDso' 234 452 98 28 'Open DSO'),
                (Add-Button $designer 'btnDocuments' 338 452 94 28 'Documents'),
                (Add-Button $designer 'btnClose' 534 452 86 28 'Close'),
                (Add-Button $designer 'btnTransfer' 626 452 130 28 'Transfer')
            )
        } elseif ($form.Name -eq 'frmDsoDocumentPackage') {
            $controls = @(
                (Add-Label $designer 'lblTitle' 12 10 744 24 'Choose documents to create from the DSO sheet.'),
                (Add-Label $designer 'lblScope' 12 38 744 24 'Source: DSO sheet'),
                (Add-CheckBox $designer 'chkMainOrder' 20 76 320 22 'Main DSO order'),
                (Add-CheckBox $designer 'chkRiskOrder' 20 102 320 22 'Risk order'),
                (Add-CheckBox $designer 'chkDsoReports' 20 128 320 22 'DSO reports'),
                (Add-CheckBox $designer 'chkRiskReports' 20 154 320 22 'Risk reports'),
                (Add-CheckBox $designer 'chkCertificate' 20 180 320 22 'DSO certificates'),
                (Add-CheckBox $designer 'chkAttractionList' 20 206 320 22 'Attraction list'),
                (Add-Label $designer 'lblDateFormat' 368 76 388 22 'Date format for the main order'),
                (Add-OptionButton $designer 'optNumeric' 376 104 370 22 'Numeric dates'),
                (Add-OptionButton $designer 'optWords' 376 132 370 22 'Months in words'),
                (Add-Label $designer 'lblFolder' 12 246 100 20 'Output folder'),
                (Add-TextBox $designer 'txtFolder' 116 244 536 24 $false),
                (Add-Button $designer 'btnBrowse' 660 242 96 28 'Browse'),
                (Add-Label $designer 'lblProgress' 12 280 744 22 'Ready'),
                (Add-TextBox $designer 'txtResults' 12 308 744 170 $true),
                (Add-Button $designer 'btnRetry' 12 490 116 28 'Retry failures'),
                (Add-Button $designer 'btnOpenFolder' 134 490 178 28 'Open last package folder'),
                (Add-Button $designer 'btnRun' 324 490 156 28 'Create selected'),
                (Add-Button $designer 'btnStop' 486 490 174 28 'Stop after current'),
                (Add-Button $designer 'btnClose' 666 490 90 28 'Close')
            )
        } elseif ($form.Name -eq 'frmAttractionJournalNumberList') {
            $controls = @(
                (Add-Label $designer 'lblTitle' 12 10 616 28 'Paste personal numbers to add to the current journal month.'),
                (Add-Label $designer 'lblHint' 12 42 616 34 'Use spaces, commas, semicolons, line breaks, or an Excel column. Review the counts before adding.'),
                (Add-TextBox $designer 'txtNumbers' 12 84 616 118 $false),
                (Add-Button $designer 'btnPreview' 12 212 134 28 'Check list'),
                (Add-Label $designer 'lblSummaryTitle' 12 248 616 20 'Preflight summary'),
                (Add-TextBox $designer 'txtSummary' 12 274 616 162 $true),
                (Add-Button $designer 'btnAdd' 394 448 134 28 'Add to journal'),
                (Add-Button $designer 'btnCancel' 536 448 92 28 'Cancel')
            )
        } else {
            $controls = @(
                (Add-Label $designer 'lblTitle' 12 10 784 28 'Select employees and add them to the current journal month.'),
                (Add-Label $designer 'lblSearch' 12 48 54 20 'Search'),
                (Add-SingleLineTextBox $designer 'txtSearch' 72 46 724 22),
                (Add-Label $designer 'lblColumns' 12 76 784 20 'Personal number | Name | Rank | Position | Unit'),
                (Add-ListBox $designer 'lstStaff' 12 100 784 342 5 1),
                (Add-Label $designer 'lblStatus' 12 452 510 22 'Selected: 0'),
                (Add-Button $designer 'btnAdd' 544 478 132 28 'Add to journal'),
                (Add-Button $designer 'btnCancel' 684 478 112 28 'Cancel')
            )
        }
        $codeModule = $component.CodeModule
        [void]$codeModule.AddFromString($form.Code)
        [void]$component.Export($frmPath)
        $frmEncoding = [Text.Encoding]::GetEncoding(1251)
        # Excel exports the temporary Designer form as UTF-8 on this host.
        # Read that temporary artifact explicitly, then normalize the project
        # source to the repository's Windows-1251 VBA convention.
        $exportedFormText = [IO.File]::ReadAllText($frmPath, [Text.Encoding]::UTF8)
        $exportedFormText = [regex]::Replace($exportedFormText, '(?m)^(Begin \{[^}]+\} )\S+', ('$1' + $form.Name), 1)
        $exportedFormText = [regex]::Replace($exportedFormText, 'Attribute VB_Name = "[^"]+"', ('Attribute VB_Name = "' + $form.Name + '"'), 1)
        [IO.File]::WriteAllText($frmPath, $exportedFormText, $frmEncoding)
        if (-not (Test-Path -LiteralPath $frxPath)) { throw "Designer export did not create FRX: $frxPath" }
        $rows = foreach ($control in $controls) {
            $controlName = [string]$control.Name
            $controlType = if ($controlName -like 'lbl*') { 'Label' } elseif ($controlName -like 'lst*') { 'ListBox' } elseif ($controlName -like 'txt*') { 'TextBox' } elseif ($controlName -like 'chk*') { 'CheckBox' } elseif ($controlName -like 'opt*') { 'OptionButton' } else { 'CommandButton' }
            $isLocked = $false
            $isMultiline = $false
            if ($controlType -eq 'TextBox') { $isLocked = [bool]$control.Locked; $isMultiline = [bool]$control.MultiLine }
            [pscustomobject]@{
                designer_name = $controlName; control_type = $controlType; parent = 'root';
                left = [double]$control.Left; top = [double]$control.Top; width = [double]$control.Width; height = [double]$control.Height;
                locked = $isLocked; multiline = $isMultiline
            }
        }
        $rows | Export-Csv -LiteralPath $layoutPath -NoTypeInformation -Encoding UTF8
        $book.VBProject.VBComponents.Remove($component)
    }
    $book.Close($false); $book = $null; $excel.Quit(); $excel = $null
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

for ($attempt = 1; $attempt -le 60 -and (Get-Process EXCEL -ErrorAction SilentlyContinue); $attempt++) { Start-Sleep -Milliseconds 500 }
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { throw 'Office process remained after operator workflow form generation.' }

foreach ($form in $forms) {
    $frmPath = Join-Path $resolvedOutput ($form.Name + '.frm')
    $frmBytes = [IO.File]::ReadAllBytes($frmPath)
    $frmText = [Text.Encoding]::GetEncoding(1251).GetString($frmBytes)
    if ($frmText -notmatch ('Attribute VB_Name = "' + [regex]::Escape($form.Name) + '"')) { throw "Exported form has an unexpected VB_Name: $($form.Name)" }
    if ($frmText -match '(?<!\r)\n') { throw "Exported form must use CRLF line endings: $($form.Name)" }
}
Write-Output "OPERATOR_WORKFLOW_FORMS_DESIGNER_OK|output=$resolvedOutput|forms=$($forms.Name -join ',')|build=$buildWorkbook"

