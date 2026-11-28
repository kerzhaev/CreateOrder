[CmdletBinding()]
param(
    [string]$WorkbookPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $projectRoot 'CreateOrder.xlsm' }
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path

if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) {
    throw 'Excel or Word is running. Close Office before running Test-UiCenteringAndCompactLayoutSafe.ps1.'
}

if (-not ('UiCenterTestNativeMethods' -as [type])) {
    Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class UiCenterTestNativeMethods {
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

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$testDir = Join-Path $projectRoot "Trash\ui-center-test-$stamp"
New-Item -ItemType Directory -Path $testDir -Force | Out-Null
$testWorkbook = Join-Path $testDir 'CreateOrder.ui-center-test.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $testWorkbook -Force

$excel = $null
$excelProcessId = 0
$book = $null
$probe = $null
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32]$pidOut = 0
    [void][UiCenterTestNativeMethods]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$pidOut)
    $excelProcessId = [int]$pidOut
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($testWorkbook, 0, $false)

    $probeCode = @'
Option Explicit

Private Sub AssertMonitorCentered(ByVal frm As Object, ByVal labelText As String)
    Dim wL As Double, wT As Double, wW As Double, wH As Double
    Dim expL As Double, expT As Double
    Dim wR As Double, wB As Double
    Dim fW As Double, fH As Double

    mdlHelper.GetActiveMonitorWorkAreaPoints wL, wT, wW, wH
    If wW <= 0# Or wH <= 0# Then Err.Raise 9101, , "Invalid work area for " & labelText

    fW = CDbl(frm.Width)
    fH = CDbl(frm.Height)
    wR = wL + wW
    wB = wT + wH

    expL = wL + (wW - fW) / 2#
    expT = wT + (wH - fH) / 2#
    If expL + fW > wR Then expL = wR - fW
    If expL < wL Then expL = wL
    If expT + fH > wB Then expT = wB - fH
    If expT < wT Then expT = wT

    If Abs(CDbl(frm.Left) - expL) > 2# Or Abs(CDbl(frm.Top) - expT) > 2# Then
        Err.Raise 9102, , labelText & " not centered on monitor work area. actual=(" & _
            Format$(frm.Left, "0.0") & "," & Format$(frm.Top, "0.0") & ") expected=(" & _
            Format$(expL, "0.0") & "," & Format$(expT, "0.0") & ") size=(" & _
            Format$(fW, "0.0") & "x" & Format$(fH, "0.0") & ") work=(" & _
            Format$(wL, "0.0") & "," & Format$(wT, "0.0") & "," & Format$(wW, "0.0") & "x" & Format$(wH, "0.0") & ")"
    End If

    If CDbl(frm.Top) < wT - 0.5 Or CDbl(frm.Left) < wL - 0.5 Then
        Err.Raise 9103, , labelText & " clipped above/left of work area."
    End If
End Sub

Public Function RunUiCenteringAndCompactProbe() As String
    Dim b1 As Object, b2 As Object, b3 As Object, b4 As Object, b5 As Object
    Dim frm As Object

    ' Simulate Excel snapped to top-left 450x350 corner: centering must ignore Excel window box and use monitor work area.
    On Error Resume Next
    Application.WindowState = xlNormal
    Application.Left = 0
    Application.Top = 0
    Application.Width = 450
    Application.Height = 350
    On Error GoTo 0

    mdlEnrollmentWorkflow.EnsureEnrollmentInfrastructure
    mdlPersonnelEvents.EnsurePersonnelEventInfrastructure

    ' 1. frmEnrollmentWizardV2 compact geometry + single-row buttons + monitor center
    Load frmEnrollmentWizardV2
    Set frm = frmEnrollmentWizardV2
    If frm.InsideWidth > 820 Or frm.InsideHeight > 605 Then
        Err.Raise 9104, , "frmEnrollmentWizardV2 too large: " & frm.InsideWidth & "x" & frm.InsideHeight
    End If
    Set b1 = frm.Controls("btnCheckDynamic")
    Set b2 = frm.Controls("btnSaveCardDynamic")
    Set b3 = frm.Controls("btnExportPackageDynamic")
    Set b4 = frm.Controls("btnSaveContinueDynamic")
    Set b5 = frm.Controls("btnClose")
    If Abs(b1.Top - b2.Top) > 0.5 Or Abs(b1.Top - b3.Top) > 0.5 Or Abs(b1.Top - b4.Top) > 0.5 Or Abs(b1.Top - b5.Top) > 0.5 Then
        Err.Raise 9105, , "frmEnrollmentWizardV2 bottom buttons are not on a single row."
    End If
    AssertMonitorCentered frm, "frmEnrollmentWizardV2(Load)"
    frm.Show vbModeless
    DoEvents
    AssertMonitorCentered frm, "frmEnrollmentWizardV2(Show)"
    Unload frm

    ' 2. frmPersonnelActionWizardV2 Menu mode (compact + centered)
    mdlPersonnelEvents.PreparePersonnelActionMenu
    Load frmPersonnelActionWizardV2
    Set frm = frmPersonnelActionWizardV2
    If frm.Width > 510 Or frm.Height > 340 Then
        Err.Raise 9106, , "frmPersonnelActionWizardV2 action menu was not compacted: " & frm.Width & "x" & frm.Height
    End If
    AssertMonitorCentered frm, "frmPersonnelActionWizardV2(Menu)"
    frm.Show vbModeless
    DoEvents
    AssertMonitorCentered frm, "frmPersonnelActionWizardV2(MenuShow)"
    Unload frm

    ' 3. frmPersonnelActionWizardV2 Transfer mode
    mdlPersonnelEvents.PrepareNewPersonnelAction "TRANSFER"
    Load frmPersonnelActionWizardV2
    Set frm = frmPersonnelActionWizardV2
    If frm.InsideHeight > 600 Then
        Err.Raise 9107, , "frmPersonnelActionWizardV2 wizard height too large: " & frm.InsideHeight
    End If
    AssertMonitorCentered frm, "frmPersonnelActionWizardV2(Wizard)"
    Unload frm

    ' 4. Other key user forms
    Load frmDataIntegrityCenter
    AssertMonitorCentered frmDataIntegrityCenter, "frmDataIntegrityCenter"
    Unload frmDataIntegrityCenter

    Load frmPersonnelHistoryCenter
    AssertMonitorCentered frmPersonnelHistoryCenter, "frmPersonnelHistoryCenter"
    Unload frmPersonnelHistoryCenter

    Load frmGroupedPersonnelOrderWizard
    AssertMonitorCentered frmGroupedPersonnelOrderWizard, "frmGroupedPersonnelOrderWizard"
    Unload frmGroupedPersonnelOrderWizard

    Load frmAbout
    AssertMonitorCentered frmAbout, "frmAbout"
    Unload frmAbout

    Load frmSelectEmployee
    AssertMonitorCentered frmSelectEmployee, "frmSelectEmployee"
    Unload frmSelectEmployee

    RunUiCenteringAndCompactProbe = "UI_CENTER_COMPACT_OK"
End Function
'@

    $probe = $book.VBProject.VBComponents.Add(1)
    $probe.Name = 'modUiCenterProbe'
    [void]$probe.CodeModule.AddFromString($probeCode)
    $res = [string]$excel.Run("'$($book.Name)'!modUiCenterProbe.RunUiCenteringAndCompactProbe")
    if ($res -ne 'UI_CENTER_COMPACT_OK') { throw "Unexpected probe result: $res" }
    Write-Host "PASSED: $res"
} finally {
    if ($book) { try { $book.Close($false) } catch {} }
    if ($excel) { try { $excel.Quit() } catch {} }
    Release-ComObject $probe
    Release-ComObject $book
    Release-ComObject $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Stop-OwnedExcelProcessIfNeeded -ProcessId $excelProcessId
    Remove-Item -LiteralPath $testDir -Recurse -Force -ErrorAction SilentlyContinue
}
