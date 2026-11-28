# UI Centering on Active Monitor & Compact Layout Remediation

**Date:** 2026-11-28  
**Branch:** `feature/ui-centering-compact`  
**Status:** Completed & Verified (COM + Release Gate)

## Goal

1. Center **every** user-facing `UserForm` in `CreateOrder.xlsm` on the **center of the user's active monitor work area**, regardless of monitor resolution, DPI scaling, taskbar position, or where/what size the Excel host window happens to be.
2. Eliminate excessive vertical/horizontal overflow and dead whitespace inside oversized wizards — primarily `frmEnrollmentWizardV2` (which currently opens at `867.75 x 772.5 pt` with ~200+ pt of dead space on `pgEmployee`/`fraOrder430` and 2 stacked bottom button rows, nearly overflowing a 24" screen) and `frmPersonnelActionWizardV2` (both wizard mode and oversized `fraActionMenu` menu mode).

## Requirements & Design

### 1. DPI-Aware Monitor Work-Area Centering (`mdlHelper`)

All MSForms `.StartUpPosition` built-in modes have limitations in Office VBA:
- `1 - CenterOwner` centers on the Excel main window, which shifts forms off-center (or clips off-screen) when Excel is unmaximized, snapped to half-screen, or minimized.
- `2 - CenterScreen` always targets the *primary* monitor's full screen ignoring multi-monitor placement and taskbar (`rcWork`).

**Solution in `CreateOrder.xlsm.modules/mdlHelper.bas`:**
- Add Win32 API declarations guarded by `#If VBA7 Then` (64-bit `PtrSafe` + `LongPtr`) and `#Else` (32-bit compatibility):
  - `MonitorFromWindow` (`user32`), `GetMonitorInfoA` (`user32`), `GetForegroundWindow` (`user32`), `GetDC` / `ReleaseDC` (`user32`), `GetDeviceCaps` (`gdi32`, `LOGPIXELSX = 88`, `LOGPIXELSY = 90`), `SystemParametersInfoA` (`user32`, `SPI_GETWORKAREA = 48` fallback).
- `Public Sub CenterUserFormOnMonitor(ByVal targetForm As Object)`:
  - Resolves anchor HWND via `Application.Hwnd` (fallback `GetForegroundWindow()`).
  - Retrieves monitor `rcWork` (taskbar-safe work area in pixels) via `MonitorFromWindow(hWnd, MONITOR_DEFAULTTONEAREST)` + `GetMonitorInfo` (fallback `SystemParametersInfo(SPI_GETWORKAREA)`).
  - Converts `rcWork` pixels to VBA points using actual system/monitor logical DPI (`72# / dpiX`, `72# / dpiY`).
  - Sets `targetForm.StartUpPosition = 0` and computes:
    - `targetLeft = workLeftPt + (workWidthPt - formWidthPt) / 2#`
    - `targetTop = workTopPt + (workHeightPt - formHeightPt) / 2#`
  - Clamps `targetLeft >= workLeftPt` (and not overflowing right edge when smaller than work area) and `targetTop >= workTopPt` (so top title bar is never hidden above screen edge).
- `Public Sub ResizeAndCenterUserForm(ByVal targetForm As Object, ByVal targetWidthPt As Single, ByVal targetHeightPt As Single)`:
  - Adjusts `targetForm.Width` and `targetForm.Height` outside `.frm` source (preserving the `Test-*Designer.ps1` invariant that `.frm` code never directly assigns `.(Left|Top|Width|Height) =`) and calls `CenterUserFormOnMonitor targetForm`.
- **Design-time & lifecycle hooks across all 12 UserForms**:
  - Set design-time `StartUpPosition = 2 'CenterScreen'` as safe default across all UserForms.
  - Call `mdlHelper.CenterUserFormOnMonitor Me` in `UserForm_Initialize` AND guarded once on `UserForm_Activate` (`Private mMonitorCenteredOnActivate As Boolean`) so that Excel/MSForms final non-client frame sizing is accounted for without re-centering if the user manually drags the form later during the session:
    - `frmEnrollmentWizardV2`
    - `frmPersonnelActionWizardV2` (uses `ResizeAndCenterUserForm Me, 492, 314` in `mSelectionMode` menu mode and `CenterUserFormOnMonitor Me` in wizard mode)
    - `frmDataIntegrityCenter`
    - `frmPersonnelHistoryCenter`
    - `frmGroupedPersonnelOrderWizard`
    - `frmAttractionPeriodsWordWizard`
    - `frmSearchFIO`
    - `frmSelectEmployee` (called after `ConfigureLayout`)
    - `frmAbout`
    - `frmLicenseActions`
    - `frmEnrollmentWizard` (V1 fallback)
    - `frmPersonnelActionWizard` (V1 fallback)

### 2. Compact Layout Without Dead Space or Clipping

#### `frmEnrollmentWizardV2` (target client size: ~`814 x 596 pt`, down from `867.75 x 772.5 pt`)
1. **Header & search area (`root`)**:
   - Align right edge across `Label_NewPeriod`, `lblStatus`, `btnSelect`, `lstResults`, `mpWizard`, and `btnClose` at `R = 796` (`L = 18`, `W = 778`).
   - Tighten vertical stack: `lblSearch` (`T=4`), `lblStatus` (`T=18, H=26`), `txtSearch` / `btnLoadFromInlineSearchDynamic` / `btnSelect` (`T=48, H=24`), `lstResults` (`T=78, W=778, H=46 -> B=124`).
2. **`mpWizard` (`L=18, T=130, W=778, H=424 -> R=796, B=554`)**:
   - Inner usable area ~`770 x 398 pt`.
   - **Single-row bottom action bar** (`T=562, H=26 -> B=588`):
     - `btnCheckDynamic` (`L=18, W=136`)
     - `btnSaveCardDynamic` (`L=162, W=116`)
     - `btnExportPackageDynamic` (`L=286, W=152`)
     - `btnSaveContinueDynamic` (`L=446, W=150`)
     - `btnClose` (`L=712, W=84`, right-aligned to `R=796`)
   - **Page cleanups inside `mpWizard`** (removing empty gaps, keeping `0` sibling overlaps):
     - `pgEmployee`: widen long text/combo fields (`txt_ФИО_2`, `cbo_10`, `txt_Основание_12`, `cbo_16`, `cbo_18`, `lbl_hint_25`) cleanly to `R=750`, distribute vertical gaps nicely up to `B~326` so the opening screen looks full and proportional.
     - `pgDocs`: tighten vertical gaps/frame heights (`fraDocsOrder`, `fraDocsArrival`, `fraDocsReport`, `fraDocsDates`, `fraDocsBasis`) so all fit within `B <= 392 pt`.
     - `pgMonthly`: eliminate ~80 pt empty void at bottom of `fraOrder430` (`H=236 -> 160`) and tighten `fraOrder727` (`H=168 -> 156`), fitting within `B <= 364 pt`.
     - `pgOneTime`: pull right-hand bank column (`L=550, W=250 -> R=800`) to `L=542, W=214 -> R=756` (clean 10 pt gutter after `txt_Кем_выдан_40` ending at `532`) so everything fits cleanly within `W=778` (`B=388.5 <= 398`).
     - `pgPreview`: remove extra vertical dead air above `lbl_Приказ_МО_РФ_№_727_10` and compact multiline preview boxes (`H=84.8->62`, `72->58`, `107.2->82`) so all controls fit cleanly within `B <= 390 pt`.
     - `pgAdvanced` (`R=756, B=318`) and `pgExtras` (`R=742, B=380`) already fit cleanly inside `770 x 398 pt`.

#### `frmPersonnelActionWizardV2`
- Eliminate 62–68 pt mid-page empty voids in `pgTransfer`, `pgExclusion`, and `pgPreview` (ensuring `pgPreview`'s `btnPreviewConfirm`/`btnPreviewCancel` fit completely inside `mpAction` without clipping!), tighten `txt_basis_text`/`txt_comment` height slightly (`38 -> 30`) so total wizard height fits comfortably under `604 pt` (works even at 125% DPI on 1080p).
- In `mSelectionMode` (`ConfigureActionMenu`), size & center window tightly around `fraActionMenu` (`~492 x 314 pt`) via `mdlHelper.ResizeAndCenterUserForm` instead of leaving a `778 x 665` mostly blank window.

#### Test Threshold Alignment
- Update `tools/Test-EnrollmentWizardV2Designer.ps1` `InsideWidth`/`InsideHeight` minimum assertions from `850 x 680` to `790 x 580` (matching the new intentional compact target ~`814 x 596 pt`).
- Update `tools/Test-PersonnelActionWizardV2Designer.ps1` `InsideHeight` assertion if compacted below `500` (expected ~`590–605 pt`, so `>= 500` remains valid).

## Verification Plan
1. `python` geometry overlap check across all `.layout.csv` files (`0` sibling overlaps, all child bounds inside parent containers).
2. Automated PowerShell + Excel COM checks:
   - `tools/Test-EnrollmentWizardV2Designer.ps1`
   - `tools/Test-PersonnelActionWizardV2Designer.ps1`
   - `tools/Test-DataIntegrityCenterDesigner.ps1`
   - `tools/Test-PersonnelHistoryCenterDesigner.ps1`
   - `tools/Test-StageBUiSafe.ps1`
   - Dedicated COM runtime probe verifying `CenterUserFormOnMonitor` centers `frmEnrollmentWizardV2`, `frmPersonnelActionWizardV2` (both menu & wizard mode), `frmAbout`, and `frmDataIntegrityCenter` inside the monitor `rcWork` work area with zero clipping, plus single-row button alignment on `frmEnrollmentWizardV2`.
   - `tools/Test-ComCompileAndLegacyExportsSafe.ps1` (VBE full compile + modal popup watchdog + 4 legacy exports).
   - `tools/Invoke-CreateOrderReleaseGate.ps1 -Mode Verify -SkipManual`.
