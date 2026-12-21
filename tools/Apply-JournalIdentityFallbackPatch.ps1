[CmdletBinding()]
param(
    [string]$Path = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules\mdlAttractionJournal.bas')
)

$resolvedPath = (Resolve-Path -LiteralPath $Path).Path
$encoding = [Text.Encoding]::GetEncoding(1251)
$source = [IO.File]::ReadAllText($resolvedPath, $encoding)

$old = @'
    If NormalizeText(plan("rank")) <> NormalizeText(staffInfo("rank")) Or NormalizeText(plan("fio")) <> NormalizeText(staffInfo("fio")) Then
        plan("error") = True
        plan("reason") = JText("staff_identity_mismatch")
        Set BuildTransferPlanItem = plan
        Exit Function
    End If
'@

$new = @'
    ' Personal number is the canonical key. A manually pasted journal row may
    ' omit rank or FIO; use the authoritative Staff value for the plan, while
    ' still blocking a non-empty conflicting value.
    If Len(Trim$(CStr(plan("rank")))) = 0 Then plan("rank") = CStr(staffInfo("rank"))
    If Len(Trim$(CStr(plan("fio")))) = 0 Then plan("fio") = CStr(staffInfo("fio"))
    If NormalizeText(plan("rank")) <> NormalizeText(staffInfo("rank")) Or NormalizeText(plan("fio")) <> NormalizeText(staffInfo("fio")) Then
        plan("error") = True
        plan("reason") = JText("staff_identity_mismatch")
        Set BuildTransferPlanItem = plan
        Exit Function
    End If
'@

$old = $old.Trim() -replace "`r?`n", "`r`n"
$new = $new.Trim() -replace "`r?`n", "`r`n"
$count = ([regex]::Matches($source, [regex]::Escape($old))).Count
if ($count -ne 1) { throw "Expected one identity validation block, found $count." }
$updated = $source.Replace($old, $new)
[IO.File]::WriteAllText($resolvedPath, $updated, $encoding)
$hash = (Get-FileHash -LiteralPath $resolvedPath -Algorithm SHA256).Hash
Write-Output "JOURNAL_IDENTITY_FALLBACK_SOURCE_UPDATED|path=$resolvedPath|sha256=$hash"
