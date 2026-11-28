[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$SourceDirectory
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $projectRoot 'CreateOrder.xlsm' }
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) { $SourceDirectory = Join-Path $projectRoot 'CreateOrder.xlsm.modules' }

$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedSource = [IO.Path]::GetFullPath($SourceDirectory)

if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) {
    throw 'Excel or Word is running. Close Office before running Compact-AndCenterUiFormsSafe.ps1.'
}

Add-Type -AssemblyName Microsoft.VisualBasic

if (-not ('UiCompactNativeMethods' -as [type])) {
    Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class UiCompactNativeMethods {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
'@
}

function Release-ComObject {
    param([object]$Value)
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {}
    }
}

function Stop-OwnedExcelProcessIfNeeded {
    param([int]$ProcessId)
    if ($ProcessId -le 0) { return }
    for ($attempt = 1; $attempt -le 10; $attempt++) {
        if (-not (Get-Process -Id $ProcessId -ErrorAction SilentlyContinue)) { return }
        Start-Sleep -Milliseconds 250
    }
    $proc = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if ($proc -and $proc.ProcessName -eq 'EXCEL') { Stop-Process -Id $ProcessId -Force }
}

function Set-CtrlGeom {
    param(
        [Parameter(Mandatory = $true)][object]$Container,
        [Parameter(Mandatory = $true)][string]$Name,
        [Nullable[double]]$Left = $null,
        [Nullable[double]]$Top = $null,
        [Nullable[double]]$Width = $null,
        [Nullable[double]]$Height = $null
    )
    $ctrl = $null
    try {
        $ctrl = $Container.Controls.Item($Name)
        if ($null -ne $Left) { $ctrl.Left = [single]$Left }
        if ($null -ne $Top) { $ctrl.Top = [single]$Top }
        if ($null -ne $Width) { $ctrl.Width = [single]$Width }
        if ($null -ne $Height) { $ctrl.Height = [single]$Height }
    } finally {
        Release-ComObject $ctrl
    }
}

function Shift-CtrlTop {
    param(
        [Parameter(Mandatory = $true)][object]$Container,
        [Parameter(Mandatory = $true)][string]$Name,
        [double]$DeltaTop
    )
    $ctrl = $null
    try {
        $ctrl = $Container.Controls.Item($Name)
        $ctrl.Top = [single]([double]$ctrl.Top + $DeltaTop)
    } finally {
        Release-ComObject $ctrl
    }
}

function Read-Vba1251 {
    param([string]$Path)
    [IO.File]::ReadAllText($Path, [Text.Encoding]::GetEncoding(1251))
}

function Read-VbaModuleBody {
    param([string]$Path)
    $text = Read-Vba1251 -Path $Path
    return [regex]::Replace($text, '(?m)^Attribute\s+[^\r\n]*(?:\r?\n|$)', '')
}

function Read-FormCodeBody {
    param([string]$Path)
    $text = Read-Vba1251 -Path $Path
    $idx = $text.IndexOf('Option Explicit', [StringComparison]::OrdinalIgnoreCase)
    if ($idx -lt 0) { throw "Form source has no Option Explicit: $Path" }
    $body = $text.Substring($idx)
    $body = [regex]::Replace($body, '(?m)^Attribute\s+[^\r\n]*(?:\r?\n|$)', '')
    return $body.TrimStart("`r", "`n")
}

function Export-LayoutManifest {
    param(
        [Parameter(Mandatory = $true)][object]$Component,
        [Parameter(Mandatory = $true)][string]$ManifestPath
    )
    $baseline = @(Import-Csv -LiteralPath $ManifestPath)
    $designer = $Component.Designer
    $rows = [Collections.Generic.List[object]]::new()
    try {
        foreach ($expected in $baseline) {
            $tokens = @(([string]$expected.container_path) -split '/')
            $current = $designer
            for ($i = 1; $i -lt $tokens.Count; $i++) {
                $tok = $tokens[$i]
                $next = $null
                try { $next = $current.Controls.Item($tok) } catch { $next = $current.Pages.Item($tok) }
                $current = $next
            }
            $ctrl = $null
            try {
                if ($expected.control_type -eq 'Page') {
                    $ctrl = $current.Pages.Item($expected.designer_name)
                } else {
                    $ctrl = $current.Controls.Item($expected.designer_name)
                }
                $caption = ''
                try { $caption = [string]$ctrl.Caption } catch {}
                $l = ''
                $t = ''
                $w = ''
                $h = ''
                if ($expected.control_type -ne 'Page') {
                    $l = [string]$ctrl.Left
                    $t = [string]$ctrl.Top
                    $w = [string]$ctrl.Width
                    $h = [string]$ctrl.Height
                }
                $vis = ''
                $ena = ''
                try { $vis = [string]$ctrl.Visible } catch {}
                try { $ena = [string]$ctrl.Enabled } catch {}
                [void]$rows.Add([pscustomobject]@{
                    container_path = $expected.container_path
                    source_name    = $expected.source_name
                    designer_name  = $expected.designer_name
                    control_type   = $expected.control_type
                    caption        = $caption
                    left           = $l
                    top            = $t
                    width          = $w
                    height         = $h
                    visible        = $vis
                    enabled        = $ena
                })
            } finally {
                Release-ComObject $ctrl
            }
        }
    } finally {
        Release-ComObject $designer
    }
    $rows | Export-Csv -LiteralPath $ManifestPath -NoTypeInformation -Encoding UTF8
}

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$backupDir = Join-Path $projectRoot "CreateOrderBackups\ui-center-compact-$stamp"
New-Item -ItemType Directory -Path $backupDir -Force | Out-Null
Copy-Item -LiteralPath $resolvedWorkbook -Destination (Join-Path $backupDir 'CreateOrder.before.xlsm') -Force
Write-Host ("Backup saved to: {0}" -f $backupDir)

$excel = $null
$excelProcessId = 0
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32]$pidOut = 0
    [void][UiCompactNativeMethods]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$pidOut)
    $excelProcessId = [int]$pidOut
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($resolvedWorkbook, 0, $false)

    # 1. Import updated mdlHelper.bas
    $helperComp = $book.VBProject.VBComponents.Item('mdlHelper')
    try {
        $helperCode = Read-VbaModuleBody -Path (Join-Path $resolvedSource 'mdlHelper.bas')
        if ($helperComp.CodeModule.CountOfLines -gt 0) {
            [void]$helperComp.CodeModule.DeleteLines(1, $helperComp.CodeModule.CountOfLines)
        }
        [void]$helperComp.CodeModule.AddFromString($helperCode)
    } finally {
        Release-ComObject $helperComp
    }

    # 2. Import code of non-designer / remaining UserForms updated on disk & set StartUpPosition = 2 where applicable
    foreach ($formName in @(
        'frmAbout', 'frmAttractionPeriodsWordWizard', 'frmDataIntegrityCenter',
        'frmEnrollmentWizard', 'frmEnrollmentWizardV2', 'frmGroupedPersonnelOrderWizard',
        'frmLicenseActions', 'frmPersonnelActionWizard', 'frmPersonnelActionWizardV2',
        'frmPersonnelHistoryCenter', 'frmSearchFIO', 'frmSelectEmployee'
    )) {
        $comp = $book.VBProject.VBComponents.Item($formName)
        try {
            try { $comp.Properties.Item('StartUpPosition').Value = 2 } catch {}
            $frmPath = Join-Path $resolvedSource ($formName + '.frm')
            $codeText = Read-FormCodeBody -Path $frmPath
            if ($comp.CodeModule.CountOfLines -gt 0) {
                [void]$comp.CodeModule.DeleteLines(1, $comp.CodeModule.CountOfLines)
            }
            [void]$comp.CodeModule.AddFromString($codeText)
        } finally {
            Release-ComObject $comp
        }
    }

    # 3. Compact frmEnrollmentWizardV2 Designer geometry
    $ewComp = $book.VBProject.VBComponents.Item('frmEnrollmentWizardV2')
    $ewDes = $ewComp.Designer
    try {
        $ewComp.Properties.Item('Width').Value = 824
        $ewComp.Properties.Item('Height').Value = 626
        # Fine-tune exact InsideWidth/InsideHeight to 814 x 598
        $ewComp.Properties.Item('Width').Value = [single]([double]$ewComp.Properties.Item('Width').Value + (814.0 - [double]$ewDes.InsideWidth))
        $ewComp.Properties.Item('Height').Value = [single]([double]$ewComp.Properties.Item('Height').Value + (598.0 - [double]$ewDes.InsideHeight))
        Write-Host ("frmEnrollmentWizardV2 Designer size: Inside=({0}x{1}), Outer=({2}x{3})" -f $ewDes.InsideWidth, $ewDes.InsideHeight, $ewComp.Properties.Item('Width').Value, $ewComp.Properties.Item('Height').Value)

        # Header & search area aligned to L=18, R=796 (W=778)
        Set-CtrlGeom $ewDes 'lblSearch' -Left 18 -Top 4 -Width 680 -Height 14
        Set-CtrlGeom $ewDes 'Label_NewPeriod' -Left 716 -Top 2 -Width 80 -Height 18
        Set-CtrlGeom $ewDes 'lblStatus' -Left 18 -Top 20 -Width 778 -Height 26
        Set-CtrlGeom $ewDes 'txtSearch' -Left 18 -Top 50 -Width 320 -Height 22
        Set-CtrlGeom $ewDes 'btnLoadFromInlineSearchDynamic' -Left 348 -Top 48 -Width 170 -Height 26
        Set-CtrlGeom $ewDes 'btnSelect' -Left 528 -Top 48 -Width 268 -Height 26
        Set-CtrlGeom $ewDes 'lstResults' -Left 18 -Top 78 -Width 778 -Height 46

        # MultiPage compacted cleanly: L=18, T=130, W=778, H=424 -> B=554
        Set-CtrlGeom $ewDes 'mpWizard' -Left 18 -Top 130 -Width 778 -Height 424

        # Single-row bottom action bar: T=562, H=28 -> B=590
        Set-CtrlGeom $ewDes 'btnCheckDynamic' -Left 18 -Top 562 -Width 136 -Height 28
        Set-CtrlGeom $ewDes 'btnSaveCardDynamic' -Left 162 -Top 562 -Width 116 -Height 28
        Set-CtrlGeom $ewDes 'btnExportPackageDynamic' -Left 286 -Top 562 -Width 152 -Height 28
        Set-CtrlGeom $ewDes 'btnSaveContinueDynamic' -Left 446 -Top 562 -Width 150 -Height 28
        Set-CtrlGeom $ewDes 'btnClose' -Left 712 -Top 562 -Width 84 -Height 28

        $mp = $ewDes.Controls.Item('mpWizard')
        try {
            # Page 0: pgEmployee - expand cleanly across W=744 (R=756) and distribute rows nicely
            $pg = $mp.Pages.Item('pgEmployee')
            try {
                Set-CtrlGeom $pg 'lbl_____1' -Left 12 -Top 14 -Width 744 -Height 14
                Set-CtrlGeom $pg 'txt_____2' -Left 12 -Top 30 -Width 744 -Height 20
                Set-CtrlGeom $pg 'lbl______________3' -Left 12 -Top 62 -Width 140 -Height 14
                Set-CtrlGeom $pg 'txt______________4' -Left 12 -Top 78 -Width 140 -Height 20
                Set-CtrlGeom $pg 'lbl_________________5' -Left 168 -Top 62 -Width 140 -Height 14
                Set-CtrlGeom $pg 'txt_________________6' -Left 168 -Top 78 -Width 140 -Height 20
                Set-CtrlGeom $pg 'lbl_cbo_7' -Left 324 -Top 62 -Width 220 -Height 14
                Set-CtrlGeom $pg 'cbo_8' -Left 324 -Top 78 -Width 220 -Height 20
                Set-CtrlGeom $pg 'lbl_cbo_9' -Left 560 -Top 62 -Width 196 -Height 14
                Set-CtrlGeom $pg 'cbo_10' -Left 560 -Top 78 -Width 196 -Height 20
                Set-CtrlGeom $pg 'lbl______________________________11' -Left 12 -Top 110 -Width 744 -Height 14
                Set-CtrlGeom $pg 'txt______________________________12' -Left 12 -Top 126 -Width 744 -Height 20
                Set-CtrlGeom $pg 'lbl_cbo_13' -Left 12 -Top 158 -Width 140 -Height 14
                Set-CtrlGeom $pg 'cbo_14' -Left 12 -Top 174 -Width 140 -Height 20
                Set-CtrlGeom $pg 'lbl_cbo_15' -Left 168 -Top 158 -Width 588 -Height 14
                Set-CtrlGeom $pg 'cbo_16' -Left 168 -Top 174 -Width 588 -Height 20
                Set-CtrlGeom $pg 'lbl_cbo_17' -Left 12 -Top 206 -Width 744 -Height 14
                Set-CtrlGeom $pg 'cbo_18' -Left 12 -Top 222 -Width 744 -Height 20
                Set-CtrlGeom $pg 'lbl_cbo_19' -Left 12 -Top 254 -Width 160 -Height 14
                Set-CtrlGeom $pg 'cbo_20' -Left 12 -Top 270 -Width 160 -Height 20
                Set-CtrlGeom $pg 'lbl____________________21' -Left 188 -Top 254 -Width 276 -Height 14
                Set-CtrlGeom $pg 'txt____________________22' -Left 188 -Top 270 -Width 276 -Height 20
                Set-CtrlGeom $pg 'lbl_________________23' -Left 480 -Top 254 -Width 276 -Height 14
                Set-CtrlGeom $pg 'txt_________________24' -Left 480 -Top 270 -Width 276 -Height 20
                Set-CtrlGeom $pg 'lbl_hint_25' -Left 12 -Top 306 -Width 744 -Height 28
            } finally { Release-ComObject $pg }

            # Page 1: pgDocs - tighten frames vertically so max B <= 388
            $pg = $mp.Pages.Item('pgDocs')
            try {
                Set-CtrlGeom $pg 'fraDocsOrder' -Left 12 -Top 6 -Width 744 -Height 58
                Set-CtrlGeom $pg 'fraDocsArrival' -Left 12 -Top 70 -Width 360 -Height 154
                Set-CtrlGeom $pg 'fraDocsReport' -Left 384 -Top 70 -Width 372 -Height 154
                Set-CtrlGeom $pg 'fraDocsDates' -Left 12 -Top 230 -Width 744 -Height 92
                Set-CtrlGeom $pg 'fraDocsBasis' -Left 12 -Top 328 -Width 744 -Height 62
                $fb = $pg.Controls.Item('fraDocsBasis')
                try {
                    Set-CtrlGeom $fb 'lbl________________1_1' -Top 12 -Height 14
                    Set-CtrlGeom $fb 'txt________________1_2' -Top 27 -Height 26
                    Set-CtrlGeom $fb 'lbl________________2_3' -Top 12 -Height 14
                    Set-CtrlGeom $fb 'txt________________2_4' -Top 27 -Height 26
                } finally { Release-ComObject $fb }
            } finally { Release-ComObject $pg }

            # Page 2: pgMonthly - eliminate empty bottom void in fraOrder430 (controls end at 148.1!)
            $pg = $mp.Pages.Item('pgMonthly')
            try {
                Set-CtrlGeom $pg 'fraOrder727' -Left 12 -Top 50 -Width 744 -Height 158
                Set-CtrlGeom $pg 'fraOrder430' -Left 12 -Top 214 -Width 744 -Height 162
            } finally { Release-ComObject $pg }

            # Page 3: pgOneTime - pull right-hand bank column in from L=550,W=250 (R=800) to L=544,W=214 (R=758)
            $pg = $mp.Pages.Item('pgOneTime')
            try {
                foreach ($ctrlName in @(
                    'chk_20', 'lbl_cbo_41', 'cbo_42',
                    'lbl______________________43', 'txt______________________44',
                    'lbl___________________________45', 'txt___________________________46',
                    'lbl__________________________47', 'txt__________________________48'
                )) {
                    $w = if ($ctrlName -eq 'chk_20') { 180 } else { 214 }
                    Set-CtrlGeom $pg $ctrlName -Left 544 -Width $w
                }
            } finally { Release-ComObject $pg }

            # Page 6: pgPreview - compact gaps and multiline preview boxes so B <= 389
            $pg = $mp.Pages.Item('pgPreview')
            try {
                Set-CtrlGeom $pg 'pre_lbl_section_1' -Left 12 -Top 4 -Width 520 -Height 16
                Set-CtrlGeom $pg 'lbl________2' -Left 12 -Top 22 -Width 180 -Height 14
                Set-CtrlGeom $pg 'txt________3' -Left 12 -Top 37 -Width 180 -Height 18
                Set-CtrlGeom $pg 'lbl_Word_______4' -Left 210 -Top 22 -Width 120 -Height 14
                Set-CtrlGeom $pg 'txt_Word_______5' -Left 210 -Top 37 -Width 120 -Height 18
                Set-CtrlGeom $pg 'lbl______Word________________6' -Left 348 -Top 22 -Width 408 -Height 14
                Set-CtrlGeom $pg 'txt______Word________________7' -Left 348 -Top 37 -Width 408 -Height 18
                Set-CtrlGeom $pg 'lbl_______________8' -Left 12 -Top 60 -Width 744 -Height 14
                Set-CtrlGeom $pg 'txt_______________9' -Left 12 -Top 75 -Width 744 -Height 60
                Set-CtrlGeom $pg 'lbl________________727_10' -Left 12 -Top 142 -Width 360 -Height 14
                Set-CtrlGeom $pg 'txt________________727_11' -Left 12 -Top 157 -Width 360 -Height 44
                Set-CtrlGeom $pg 'lbl________________430____12' -Left 396 -Top 142 -Width 360 -Height 14
                Set-CtrlGeom $pg 'txt________________430____13' -Left 396 -Top 157 -Width 360 -Height 44
                Set-CtrlGeom $pg 'lbl_______________________1_14' -Left 12 -Top 207 -Width 744 -Height 14
                Set-CtrlGeom $pg 'txt_______________________1_15' -Left 12 -Top 222 -Width 744 -Height 62
                Set-CtrlGeom $pg 'lbl_______________________2_16' -Left 12 -Top 290 -Width 744 -Height 14
                Set-CtrlGeom $pg 'txt_______________________2_17' -Left 12 -Top 305 -Width 744 -Height 84
            } finally { Release-ComObject $pg }
        } finally { Release-ComObject $mp }
    } finally {
        Release-ComObject $ewDes
        Release-ComObject $ewComp
    }

    # 4. Compact frmPersonnelActionWizardV2 Designer geometry
    $paComp = $book.VBProject.VBComponents.Item('frmPersonnelActionWizardV2')
    $paDes = $paComp.Designer
    try {
        $paComp.Properties.Item('Width').Value = 768
        $paComp.Properties.Item('Height').Value = 616
        $paComp.Properties.Item('Width').Value = [single]([double]$paComp.Properties.Item('Width').Value + (758.0 - [double]$paDes.InsideWidth))
        $paComp.Properties.Item('Height').Value = [single]([double]$paComp.Properties.Item('Height').Value + (588.0 - [double]$paDes.InsideHeight))
        Write-Host ("frmPersonnelActionWizardV2 Designer size: Inside=({0}x{1}), Outer=({2}x{3})" -f $paDes.InsideWidth, $paDes.InsideHeight, $paComp.Properties.Item('Width').Value, $paComp.Properties.Item('Height').Value)

        # Compact fraActionMenu placement for ResizeAndCenterUserForm in menu mode
        Set-CtrlGeom $paDes 'fraActionMenu' -Left 10 -Top 10 -Width 468 -Height 282

        $fw = $paDes.Controls.Item('fraWizard')
        try {
            $fw.Left = [single]6
            $fw.Top = [single]6
            $fw.Width = [single]746
            $fw.Height = [single]576

            Set-CtrlGeom $fw 'txt_basis_text' -Top 192 -Height 30
            Set-CtrlGeom $fw 'lbl_comment' -Top 228 -Height 18
            Set-CtrlGeom $fw 'txt_comment' -Top 226 -Height 30
            Set-CtrlGeom $fw 'mpAction' -Left 12 -Top 262 -Width 722 -Height 214
            Set-CtrlGeom $fw 'txt_status' -Left 12 -Top 484 -Width 722 -Height 52
            Set-CtrlGeom $fw 'btnExportRequest' -Top 544 -Height 26
            Set-CtrlGeom $fw 'btnImportResponse' -Top 544 -Height 26
            Set-CtrlGeom $fw 'btnLicenseStatus' -Top 544 -Height 26
            Set-CtrlGeom $fw 'btnClose' -Top 544 -Height 26

            $mpa = $fw.Controls.Item('mpAction')
            try {
                # pgTransfer: remove 64pt gap between 76 and 140 (shift bottom 9 controls by -54)
                $pgT = $mpa.Pages.Item('pgTransfer')
                try {
                    foreach ($c in @(
                        'lbl_new_section', 'txt_new_section', 'lbl_new_military_unit', 'txt_new_military_unit',
                        'lbl_section_dates', 'lbl_transfer_handover_date', 'txt_transfer_handover_date',
                        'lbl_acceptance_date', 'txt_acceptance_date', 'lbl_duty_start_date', 'txt_duty_start_date',
                        'lbl_transfer_destination_unit', 'txt_transfer_destination_unit',
                        'lbl_transfer_destination_location', 'txt_transfer_destination_location'
                    )) {
                        Shift-CtrlTop $pgT $c -54
                    }
                } finally { Release-ComObject $pgT }

                # pgExclusion: remove 68pt gap between 76 and 144 (shift bottom 6 controls by -58)
                $pgE = $mpa.Pages.Item('pgExclusion')
                try {
                    foreach ($c in @(
                        'lbl_material_assistance_status', 'txt_material_assistance_status',
                        'lbl_main_leave_status', 'txt_main_leave_status',
                        'lbl_additional_leave_status', 'txt_additional_leave_status'
                    )) {
                        Shift-CtrlTop $pgE $c -58
                    }
                } finally { Release-ComObject $pgE }

                # pgPreview: remove 62pt gap between 102 and 164 (shift payments/warnings/buttons by -54)
                $pgP = $mpa.Pages.Item('pgPreview')
                try {
                    foreach ($c in @(
                        'lbl_preview_payments', 'txt_preview_payments',
                        'lbl_preview_warnings', 'txt_preview_warnings',
                        'btnPreviewConfirm', 'btnPreviewCancel'
                    )) {
                        Shift-CtrlTop $pgP $c -54
                    }
                } finally { Release-ComObject $pgP }
            } finally { Release-ComObject $mpa }
        } finally { Release-ComObject $fw }
    } finally {
        Release-ComObject $paDes
        Release-ComObject $paComp
    }

    $book.Save()

    # 5. Export updated .frm/.frx and regenerate .layout.csv for all forms modified in COM
    foreach ($formName in @('frmEnrollmentWizardV2', 'frmPersonnelActionWizardV2')) {
        $comp = $book.VBProject.VBComponents.Item($formName)
        try {
            $frmOut = Join-Path $resolvedSource ($formName + '.frm')
            $manifestOut = Join-Path $resolvedSource ($formName + '.layout.csv')
            $comp.Export($frmOut)
            Export-LayoutManifest -Component $comp -ManifestPath $manifestOut
        } finally {
            Release-ComObject $comp
        }
    }

    $book.Close($false)
} finally {
    Release-ComObject $book
    if ($excel) {
        try { $excel.Quit() } catch {}
        Release-ComObject $excel
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Stop-OwnedExcelProcessIfNeeded -ProcessId $excelProcessId
}

Write-Host 'Compact-AndCenterUiFormsSafe completed cleanly.'
