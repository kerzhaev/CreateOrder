[CmdletBinding()]
param([string]$WorkbookPath)

$ErrorActionPreference = 'Stop'

function Assert-Test($Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) {
    $WorkbookPath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm'
}

$office = @(Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue)
if ($office.Count -gt 0) {
    throw 'Excel or Word is running; refusing the isolated export-failure test.'
}

$source = (Resolve-Path -LiteralPath $WorkbookPath).Path
$sourceHash = (Get-FileHash -LiteralPath $source).Hash
$projectRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$work = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrder-office-failures-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
$copy = Join-Path $work 'OfficeFailureTest.xlsm'
Copy-Item -LiteralPath $source -Destination $copy

$templateNames = @('Шаблон_Рапорт.docx', 'Шаблон_РапортРиск.docx', 'Шаблон_Справка.docx')
foreach ($template in $templateNames) {
    $sourceTemplate = Join-Path $projectRoot $template
    Assert-Test (Test-Path -LiteralPath $sourceTemplate -PathType Leaf) "Template missing from project: $template"
    Copy-Item -LiteralPath $sourceTemplate -Destination (Join-Path $work $template)
}

Write-Output "INPUT|sha256=$sourceHash|scratch=$work"

$excel = $null
$book = $null
$movedTemplates = @{}

function Invoke-TestMacro([string]$Name) {
    $excel.Run("'$($book.Name)'!$Name")
}

function Take-Messages {
    (Invoke-TestMacro 'OfficeFailureQa.TakeMessages') -replace '\s+', ' '
}

function Remove-IfExists([string]$Path) {
    if (Test-Path -LiteralPath $Path -PathType Leaf) {
        Remove-Item -LiteralPath $Path -Force
    }
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($copy, 0, $false)

    $compile = $excel.VBE.CommandBars.FindControl(1, 578)
    if ($compile.Enabled) { $compile.Execute(); Start-Sleep -Milliseconds 600 }
    Write-Output "COMPILE_COMMAND_EXECUTED|buttonStateAfter=$($compile.Enabled)|hiddenVbeState=unreliable"

    $probe = $book.VBProject.VBComponents.Add(1)
    $probe.Name = 'OfficeFailureQa'
    $probe.CodeModule.AddFromString(@'
Option Explicit
Private messages As String
Private dateChoice As Long

Public Function MsgBox(ByVal Prompt As Variant, Optional ByVal Buttons As VbMsgBoxStyle = vbOKOnly, Optional ByVal Title As Variant, Optional ByVal HelpFile As Variant, Optional ByVal Context As Variant) As VbMsgBoxResult
    If IsMissing(Title) Then Title = ""
    messages = messages & "[" & CStr(Title) & "] " & CStr(Prompt) & vbLf
    If (Buttons And 15) = vbYesNoCancel Then
        MsgBox = dateChoice
    ElseIf (Buttons And 15) = vbYesNo Then
        MsgBox = vbNo
    Else
        MsgBox = vbOK
    End If
End Function

Public Sub ChooseNumeric()
    dateChoice = vbNo
End Sub

Public Function TakeMessages() As String
    TakeMessages = messages
    messages = ""
End Function

Public Sub MainOrder()
    RunMainExport Nothing
End Sub

Public Sub ReportDso()
    RunRaportDsoClick Nothing
End Sub

Public Sub ReportRisk()
    RunRaportRiskClick Nothing
End Sub

Public Sub Certificate()
    RunSpravkaExport Nothing
End Sub

Public Sub Validate()
    RunSmartValidation Nothing
End Sub

Public Function SaveToMissingPath() As String
    Dim app As Object, doc As Object
    On Error GoTo Failed
    Set app = CreateObject("Word.Application")
    app.Visible = False
    Set doc = app.Documents.Add
    mdlHelper.SaveWordDocumentSafe doc, ThisWorkbook.Path & "\__missing_output_folder__\probe.docx"
    SaveToMissingPath = "NO_ERROR"
    GoTo CleanUp
Failed:
    SaveToMissingPath = "ERR"
CleanUp:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close False
    If Not app Is Nothing Then app.Quit False
    Set doc = Nothing
    Set app = Nothing
    On Error GoTo 0
End Function
'@)

    $dso = $book.Worksheets.Item('ДСО')
    $staff = $book.Worksheets.Item('Штат')
    $lastDso = [int]$dso.Cells.Item($dso.Rows.Count, 3).End(-4162).Row
    if ($lastDso -ge 2) {
        $dso.Range("A2:AZ$lastDso").ClearContents()
        $dso.Range("A2:AZ$lastDso").Interior.ColorIndex = -4142
    }
    $staffRow = [int]$staff.Cells.Item($staff.Rows.Count, 2).End(-4162).Row + 1
    $fio = 'Иванов Иван Иванович'
    $pn = 'ПН-FAIL-777'
    $staff.Cells.Item($staffRow, 2).Value2 = $pn
    $staff.Cells.Item($staffRow, 3).Value2 = 'рядовой'
    $staff.Cells.Item($staffRow, 4).Value2 = $fio
    $staff.Cells.Item($staffRow, 30).Value2 = 'командир взвода'
    $staff.Cells.Item($staffRow, 37).Value2 = 'Войсковая часть 12345'
    $dso.Range('B2').Value2 = $fio
    $dso.Range('C2').Value2 = $pn
    $dso.Range('D2').Value2 = 'Приказ № 777'
    $dso.Range('E2').Value2 = [datetime]'2026-10-01'
    $dso.Range('F2').Value2 = [datetime]'2026-10-03'
    $dso.Range('E2:F2').NumberFormat = 'dd.mm.yyyy'
    $excel.EnableEvents = $true
    $dso.Activate()
    Invoke-TestMacro 'OfficeFailureQa.Validate' | Out-Null
    $validationMessages = Take-Messages
    Assert-Test (-not [bool]$excel.Run("'$($book.Name)'!mdlHelper.hasCriticalErrors")) "Valid failure fixture is blocked: $validationMessages"
    Write-Output "FIXTURE|valid=True|validation=$validationMessages"

    $routeTemplates = @(
        @{ Macro = 'ReportDso'; Template = 'Шаблон_Рапорт.docx'; Output = "Рапорт_Отгулы_${pn}_Иванов_Иван_Иванович_01.10.2026_по_03.10.2026.docx" },
        @{ Macro = 'ReportRisk'; Template = 'Шаблон_РапортРиск.docx'; Output = "Рапорт_Риск_${pn}_Иванов_Иван_Иванович_01.10.2026_по_03.10.2026.docx" },
        @{ Macro = 'Certificate'; Template = 'Шаблон_Справка.docx'; Output = "СправкаДСО_${pn}_Иванов_Иван_Иванович_01.10.2026_по_03.10.2026.docx" }
    )

    foreach ($route in $routeTemplates) {
        $templatePath = Join-Path $work $route.Template
        $missingPath = $templatePath + '.missing'
        $outputPath = Join-Path $work $route.Output
        Remove-IfExists $outputPath
        Move-Item -LiteralPath $templatePath -Destination $missingPath
        $movedTemplates[$route.Template] = $missingPath
        try {
            Invoke-TestMacro "OfficeFailureQa.$($route.Macro)" | Out-Null
            $message = Take-Messages
            Assert-Test ($message.Length -gt 0) "$($route.Macro) produced no diagnostic for a missing template."
            Assert-Test (-not (Test-Path -LiteralPath $outputPath -PathType Leaf)) "$($route.Macro) created output without its template."
            Write-Output "MISSING_TEMPLATE|$($route.Macro)|diagnostic=True|outputCreated=False|$message"
        } finally {
            Move-Item -LiteralPath $missingPath -Destination $templatePath
            $movedTemplates.Remove($route.Template)
        }
    }
    Write-Output 'MISSING_TEMPLATE|MainOrder|not_applicable|main order creates a blank Word document by design'

    $lockedRoutes = @(
        @{ Macro = 'MainOrder'; Output = 'Основной приказ.docx' },
        @{ Macro = 'ReportDso'; Output = "Рапорт_Отгулы_${pn}_Иванов_Иван_Иванович_01.10.2026_по_03.10.2026.docx" },
        @{ Macro = 'ReportRisk'; Output = "Рапорт_Риск_${pn}_Иванов_Иван_Иванович_01.10.2026_по_03.10.2026.docx" },
        @{ Macro = 'Certificate'; Output = "СправкаДСО_${pn}_Иванов_Иван_Иванович_01.10.2026_по_03.10.2026.docx" }
    )
    Invoke-TestMacro 'OfficeFailureQa.ChooseNumeric' | Out-Null
    foreach ($route in $lockedRoutes) {
        $outputPath = Join-Path $work $route.Output
        Remove-IfExists $outputPath
        [IO.File]::WriteAllText($outputPath, "LOCKED-$($route.Macro)", [Text.Encoding]::ASCII)
        $before = (Get-FileHash -LiteralPath $outputPath).Hash
        $lock = $null
        try {
            $lock = [IO.FileStream]::new($outputPath, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::Read)
            Invoke-TestMacro "OfficeFailureQa.$($route.Macro)" | Out-Null
            $message = Take-Messages
        } finally {
            if ($null -ne $lock) { $lock.Dispose() }
        }
        $after = (Get-FileHash -LiteralPath $outputPath).Hash
        Assert-Test ($after -eq $before) "$($route.Macro) changed a locked output file."
        Assert-Test ($message.Length -gt 0) "$($route.Macro) produced no diagnostic for a locked output file."
        Assert-Test ($message -notmatch 'успешно создан|Все рапорты сформированы|Справки созданы') "$($route.Macro) reported success although output was locked: $message"
        Write-Output "LOCKED_OUTPUT|$($route.Macro)|unchanged=True|diagnostic=True|$message"
        Remove-IfExists $outputPath
    }

    $missingDirectoryResult = [string](Invoke-TestMacro 'OfficeFailureQa.SaveToMissingPath')
    Assert-Test ($missingDirectoryResult -eq 'ERR') "SaveWordDocumentSafe did not reject an unavailable output directory: $missingDirectoryResult"
    Write-Output "UNAVAILABLE_OUTPUT_DIRECTORY|diagnostic=True|created=False"
    Write-Output 'OFFICE_EXPORT_FAILURE_SAFETY_OK|missing-templates|locked-files|unavailable-directory|no-false-success'
}
finally {
    foreach ($entry in @($movedTemplates.GetEnumerator())) {
        $templatePath = Join-Path $work $entry.Key
        if ((Test-Path -LiteralPath $entry.Value -PathType Leaf) -and -not (Test-Path -LiteralPath $templatePath -PathType Leaf)) {
            Move-Item -LiteralPath $entry.Value -Destination $templatePath -Force
        }
    }
    if ($book) { try { $book.Close($false) } catch {} }
    if ($excel) { try { $excel.Quit() } catch {} }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Assert-Test ((Get-FileHash -LiteralPath $source).Hash -eq $sourceHash) 'Original workbook hash changed during the failure-safety test.'
    Write-Output "ORIGINAL|sha256=$sourceHash"
}
