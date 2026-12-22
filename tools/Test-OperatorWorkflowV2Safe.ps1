[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$WorkbookPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Component-Code([object]$Workbook, [string]$ComponentName) {
    $component = $Workbook.VBProject.VBComponents.Item($ComponentName)
    $module = $component.CodeModule
    if ($module.CountOfLines -le 0) { return '' }
    return $module.Lines(1, $module.CountOfLines)
}

function Cell-Text([object]$Cell) {
    try {
        if ($null -eq $Cell.Value2) { return '' }
        return ([string]$Cell.Value2).Trim()
    } catch { return '' }
}

$source = (Resolve-Path -LiteralPath $WorkbookPath).Path
$testPath = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrder-operator-workflow-v2-test-' + [guid]::NewGuid().ToString('N') + '.xlsm')
Copy-Item -LiteralPath $source -Destination $testPath -Force
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($testPath, 0, $false)

    foreach ($moduleName in @('ModuleLocalization', 'mdlRibbonHandlers', 'mdlWordImport', 'mdlAttractionJournal', 'mdlAttractionJournalRibbon', 'mdlOperatorWorkflowV2', 'mdlMainExport', 'mdlRiskExport', 'mdlRaportExport', 'mdlSpravkaExport')) {
        $component = $book.VBProject.VBComponents.Item($moduleName)
        Assert-True ([int]$component.Type -eq 1) "$moduleName is not a standard module."
    }
    foreach ($formName in @('frmAttractionTransferPreview', 'frmDsoDocumentPackage', 'frmAttractionJournalStaffPicker', 'frmAttractionJournalNumberList')) {
        $component = $book.VBProject.VBComponents.Item($formName)
        Assert-True ([int]$component.Type -eq 3) "$formName is not a UserForm."
    }

    $operatorCode = Component-Code $book 'mdlOperatorWorkflowV2'
    Assert-True ($operatorCode.Contains('BuildAttractionJournalTransferPreviewStatus')) 'Operator preview does not reuse the journal planner.'
    Assert-True ($operatorCode.Contains('EnsureOutputFolder')) 'Package output-folder creation is not recursive/safe.'
    Assert-True ($operatorCode.Contains('SnapshotDocxFiles')) 'Package output verification is missing.'
    Assert-True ($operatorCode.Contains('RequestPackageStop')) 'Package stop control is missing.'
    Assert-True ($operatorCode.Contains('OnOperatorJournalSelectFromStaffClick')) 'Staff-picker routing is missing.'
    Assert-True ($operatorCode.Contains('RemoveSelectedAttractionJournalEmployees')) 'Selected-row removal routing is missing.'
    Assert-True ($operatorCode.Contains('HasExpectedRouteFile')) 'Route-specific DOCX verification is missing.'
    Assert-True ($operatorCode.Contains('BuildDefaultOutputFolder')) 'Default package folder builder is missing.'
    Assert-True ($operatorCode.Contains('OpenLastPackageFolder')) 'Last successful package-folder command is missing.'

    $previewForm = $book.VBProject.VBComponents.Item('frmAttractionTransferPreview')
    foreach ($controlName in @('btnFilterAll', 'btnFilterErrors', 'btnFilterChanges', 'btnFilterUnchanged', 'lblSearch', 'txtSearch')) {
        try { [void]$previewForm.Designer.Controls.Item($controlName) } catch { throw "Preview filter/search control is missing: $controlName" }
    }
    $previewCode = Component-Code $book 'frmAttractionTransferPreview'
    Assert-True ($previewCode.Contains('ShouldShowPreviewRow')) 'Preview does not implement row filtering.'
    Assert-True ($previewCode.Contains('txtSearch_Change')) 'Preview search does not invalidate the visible list.'
    Assert-True ($previewCode.Contains('btnFilterErrors_Click')) 'Preview error filter callback is missing.'

    $mainCode = Component-Code $book 'mdlMainExport'
    Assert-True ($mainCode.Contains('Optional ByVal packageDateFormat As Long = 0')) 'Main export does not expose package date-format control.'
    $riskCode = Component-Code $book 'mdlRiskExport'
    $raportCode = Component-Code $book 'mdlRaportExport'
    $spravkaCode = Component-Code $book 'mdlSpravkaExport'
    Assert-True ($riskCode.Contains('ResolveOutputFolder()')) 'Risk export does not use the package output folder.'
    Assert-True ($raportCode.Contains('ResolveOutputFolder()')) 'Raport export does not use the package output folder.'
    Assert-True ($spravkaCode.Contains('ResolveOutputFolder()')) 'Certificate export does not use the package output folder.'
    $wordImportCode = Component-Code $book 'mdlWordImport'
    Assert-True ($wordImportCode.Contains('BuildWordImportPreviewText')) 'Word import does not expose a pre-write preview summary.'
    Assert-True ($wordImportCode.Contains('operator.word_import.confirm')) 'Word import does not offer cancellation before writing to DSO.'

    $probeComponent = $book.VBProject.VBComponents.Add(1)
    $probeComponent.Name = 'mdlOperatorWorkflowCompileProbe'
    $probeCode = @'
Option Explicit
Public Sub InstantiateOperatorForms()
    Dim previewForm As Object
    Dim packageForm As Object
    Dim pickerForm As Object
    Dim numberListForm As Object
    Set previewForm = VBA.UserForms.Add("frmAttractionTransferPreview")
    Unload previewForm
    Set packageForm = VBA.UserForms.Add("frmDsoDocumentPackage")
    Unload packageForm
    Set pickerForm = VBA.UserForms.Add("frmAttractionJournalStaffPicker")
    Unload pickerForm
    Set numberListForm = VBA.UserForms.Add("frmAttractionJournalNumberList")
    Unload numberListForm
End Sub

Public Function ProbePreviewFilters() As String
    Dim previewForm As Object
    Dim allCount As Long
    Dim errorCount As Long
    Dim changeCount As Long
    Dim unchangedCount As Long
    Dim searchCount As Long
    Set previewForm = VBA.UserForms.Add("frmAttractionTransferPreview")
    allCount = previewForm.Controls("lstRows").ListCount
    previewForm.SetFilterMode "ERRORS"
    errorCount = previewForm.Controls("lstRows").ListCount
    previewForm.SetFilterMode "CHANGES"
    changeCount = previewForm.Controls("lstRows").ListCount
    previewForm.SetFilterMode "UNCHANGED"
    unchangedCount = previewForm.Controls("lstRows").ListCount
    previewForm.Controls("txtSearch").Text = "ZZZ_NOT_FOUND"
    searchCount = previewForm.Controls("lstRows").ListCount
    ProbePreviewFilters = CStr(allCount) & "|" & CStr(errorCount) & "|" & CStr(changeCount) & "|" & CStr(unchangedCount) & "|" & CStr(searchCount)
    Unload previewForm
End Function
'@
    [void]$probeComponent.CodeModule.AddFromString($probeCode)
    [void]$excel.Run("'$($book.Name)'!mdlOperatorWorkflowCompileProbe.InstantiateOperatorForms")
    [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
    $filterProbe = [string]$excel.Run("'$($book.Name)'!mdlOperatorWorkflowCompileProbe.ProbePreviewFilters")
    $filterParts = $filterProbe -split '\|'
    Assert-True ($filterParts.Count -eq 5) "Unexpected preview filter/search result: $filterProbe"
    Assert-True ([int]$filterParts[0] -ge [int]$filterParts[1] -and [int]$filterParts[0] -ge [int]$filterParts[2] -and [int]$filterParts[0] -ge [int]$filterParts[3] -and [int]$filterParts[4] -eq 0) "Unexpected preview filter/search behavior: $filterProbe"
    [void]$book.VBProject.VBComponents.Remove($probeComponent)

    $journal = $book.Worksheets.Item('Журнал привлечения')
    Assert-True ([int]$journal.Rows('305:805').Hidden -ne 0) 'Technical journal preview rows are visible to the operator.'
    $previewStatus = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
    Assert-True ($previewStatus -match '^(OK|INVALID|FAIL)\|') "Unexpected journal preview status: $previewStatus"
    Assert-True ((Cell-Text $journal.Cells.Item(305, 9)) -eq 'SourceRow') 'Technical preview source-row column is missing.'
    Assert-True ((Cell-Text $journal.Cells.Item(305, 1)).Length -gt 0) 'Journal preview header was not written.'
    $previewSummary = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.GetAttractionJournalPreviewSummary")
    Assert-True ($previewSummary -match '^(period=|$)') "Unexpected journal preview summary: $previewSummary"

    $originalMonth = $journal.Range('B4').Value2
    $originalYear = [int]$journal.Range('D4').Value2
    $excel.EnableEvents = $false
    $journal.Range('B4').Value2 = 1
    $journal.Range('D4').Value2 = 2026
    $excel.EnableEvents = $true
    [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.LoadAttractionJournalLastMonth")
    Assert-True (((Cell-Text $journal.Range('B4')) -in @('Декабрь', '12')) -and [int]$journal.Range('D4').Value2 -eq 2025) "Previous-month navigation did not handle January to December of the prior year. Got B4='$(Cell-Text $journal.Range('B4'))' D4=$($journal.Range('D4').Value2)"
    # Verify SkipJournalRowByPersonalNumber writes to column AK (37), not AL (38)
    $skipProbePn = 'SKIP-QA-' + [guid]::NewGuid().ToString('N').Substring(0, 6)
    $excel.EnableEvents = $false
    $skipRow = 299
    $oldSkipD = $journal.Cells.Item($skipRow, 4).Value2
    $oldSkipAK = $journal.Cells.Item($skipRow, 37).Value2
    $oldSkipAL = $journal.Cells.Item($skipRow, 38).Value2
    $journal.Cells.Item($skipRow, 4).Value2 = $skipProbePn
    $journal.Cells.Item($skipRow, 37).ClearContents()
    $journal.Cells.Item($skipRow, 38).ClearContents()
    $excel.EnableEvents = $true
    $skipOk = [bool]$excel.Run("'$($book.Name)'!mdlOperatorWorkflowV2.SkipJournalRowByPersonalNumber", $skipProbePn)
    Assert-True ($skipOk -and (Cell-Text $journal.Cells.Item($skipRow, 37)) -eq 'Пропустить' -and (Cell-Text $journal.Cells.Item($skipRow, 38)) -eq '') 'SkipJournalRowByPersonalNumber did not write to Action column AK (37).'
    $excel.EnableEvents = $false
    if ($null -eq $oldSkipD) { [void]$journal.Cells.Item($skipRow, 4).ClearContents() } else { [void]($journal.Cells.Item($skipRow, 4).Value2 = [string]$oldSkipD) }
    if ($null -eq $oldSkipAK) { [void]$journal.Cells.Item($skipRow, 37).ClearContents() } else { [void]($journal.Cells.Item($skipRow, 37).Value2 = [string]$oldSkipAK) }
    if ($null -eq $oldSkipAL) { [void]$journal.Cells.Item($skipRow, 38).ClearContents() } else { [void]($journal.Cells.Item($skipRow, 38).Value2 = [string]$oldSkipAL) }
    [void]($journal.Range('B4').Value2 = [string]$originalMonth)
    [void]($journal.Range('D4').Value2 = [double]$originalYear)
    $excel.EnableEvents = $true

    $localization = $book.Worksheets.Item('Localization')
    $lastLocalizationRow = [int]$localization.Cells($localization.Rows.Count, 1).End(-4162).Row
    $keys = @{}
    for ($row = 2; $row -le $lastLocalizationRow; $row++) {
        $key = Cell-Text $localization.Cells.Item($row, 1)
        if ($key.Length -gt 0) { $keys[$key] = Cell-Text $localization.Cells.Item($row, 2) }
    }
    foreach ($key in @('ribbon.ui.journalGroup.label', 'ribbon.ui.dsoPreparationGroup.label', 'ribbon.ui.dsoDocumentsGroup.label', 'ribbon.ui.allowancesGroup.label', 'ribbon.ui.dataGroup.label', 'ribbon.ui.systemGroup.label', 'operator.preview.title', 'operator.preview.filter_all', 'operator.preview.result_change_code', 'operator.preview.result_no_change_code', 'operator.package.title', 'operator.picker.title', 'operator.add_list.title', 'operator.add_list.summary.addable', 'operator.word_import.preview_summary')) {
        Assert-True ($keys.ContainsKey($key) -and $keys[$key].Length -gt 0) "Missing workbook localization key: $key"
    }
    Assert-True ($keys['ribbon.ui.journalGroup.label'] -eq 'Журнал привлечения') 'Journal Ribbon localization is incorrect.'
    Assert-True ($keys['ribbon.ui.dsoDocumentPackage.label'] -eq '5. Сформировать документы') 'Package Ribbon localization is incorrect.'

    $book.Close($false); $book = $null
    $excel.Quit(); $excel = $null
    Write-Output "OPERATOR_WORKFLOW_V2_TEST_OK|preview=$previewStatus|summary=$previewSummary|filters=$filterProbe|forms=4|modules=10|rows=305:805-hidden|previous-month=PASS"
}
finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if (Test-Path -LiteralPath $testPath) { Remove-Item -LiteralPath $testPath -Force -ErrorAction SilentlyContinue }
}
