[CmdletBinding()]
param(
    [string]$XmlPath,
    [string]$LocalizationPath,
    [string]$HandlersPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$workspace = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($XmlPath)) { $XmlPath = Join-Path $workspace 'resources\customUI14.xml' }
if ([string]::IsNullOrWhiteSpace($LocalizationPath)) { $LocalizationPath = Join-Path $workspace 'CreateOrder.xlsm.modules\ModuleLocalization.bas' }
if ([string]::IsNullOrWhiteSpace($HandlersPath)) { $HandlersPath = Join-Path $workspace 'CreateOrder.xlsm.modules\mdlRibbonHandlers.bas' }

function Read-Utf8([string]$Path) {
    [IO.File]::ReadAllText((Resolve-Path -LiteralPath $Path).Path, [Text.UTF8Encoding]::new($false))
}

function Read-Vba1251([string]$Path) {
    [IO.File]::ReadAllText((Resolve-Path -LiteralPath $Path).Path, [Text.Encoding]::GetEncoding(1251))
}

function Assert-Condition([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Get-ChildIds($Node, [string]$NamespaceUri) {
    @($Node.ChildNodes | Where-Object { $_.NamespaceURI -eq $NamespaceUri -and $_.HasAttribute('id') } | ForEach-Object { [string]$_.id })
}

function Get-CodePointText([string]$Csv) {
    $chars = foreach ($token in $Csv -split ',') {
        $trimmed = $token.Trim()
        if ($trimmed.Length -gt 0) { [char][int]$trimmed }
    }
    -join $chars
}

function Get-LocalizationCodePoints([string]$Source, [string]$Key) {
    $escaped = [regex]::Escape($Key)
    $match = [regex]::Match($Source, 'AddSafe\s+"' + $escaped + '"\s*,\s*"([^"]*)"')
    if (-not $match.Success) { throw "Missing localization key: $Key" }
    Get-CodePointText $match.Groups[1].Value
}

$namespaceUri = 'http://schemas.microsoft.com/office/2009/07/customui'
$xmlText = Read-Utf8 $XmlPath
[xml]$xml = $xmlText
$namespace = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
$namespace.AddNamespace('c', $namespaceUri)

$tab = $xml.SelectSingleNode('/c:customUI/c:ribbon/c:tabs/c:tab[@id="customTab"]', $namespace)
Assert-Condition ($null -ne $tab) 'Custom СВО tab is missing.'

$groups = @($tab.SelectNodes('./c:group', $namespace))
$expectedGroupIds = @('docsGroup', 'paymentsGroup', 'staffGroup', 'dataGroup', 'systemGroup')
$groupIds = @($groups | ForEach-Object { [string]$_.id })
$groupOrder = $groupIds -join '|'
$expectedGroupOrder = $expectedGroupIds -join '|'
Assert-Condition ($groupOrder -eq $expectedGroupOrder) 'Ribbon group order does not match the clarity contract.'
Assert-Condition ($groups.Count -eq 5) 'Ribbon must contain exactly five task-oriented groups.'

$allIdNodes = @($xml.SelectNodes("//*[@id]"))
$allIds = @($allIdNodes | ForEach-Object { [string]$_.id })
$duplicateIds = @($allIds | Group-Object | Where-Object { $_.Count -gt 1 })
$duplicateNames = @($duplicateIds | ForEach-Object { [string]$_.Name })
Assert-Condition ($duplicateIds.Count -eq 0) ("Duplicate Ribbon IDs: " + ($duplicateNames -join ', '))

$expectedChildren = @{
    docsGroup = @('attractionListExport', 'documentOtherMenu')
    paymentsGroup = @('openPaymentsSheet', 'paymentsCreatePackage', 'paymentsOperationsMenu', 'allowancesMenu')
    staffGroup = @('openEnrollmentForm', 'enrollmentOperationsMenu', 'personnelActionsMenu')
    dataGroup = @('importData', 'importWordRaport', 'reportsMenu')
    systemGroup = @('smartValidate', 'systemToolsMenu')
}
foreach ($group in $groups) {
    if (-not $expectedChildren.ContainsKey([string]$group.id)) { continue }
    $actual = Get-ChildIds $group $namespaceUri
    $expected = $expectedChildren[[string]$group.id]
    $actualOrder = $actual -join '|'
    $expectedOrder = $expected -join '|'
    $actualNames = $actual -join ', '
    Assert-Condition ($actualOrder -eq $expectedOrder) "Unexpected top-level children in $($group.id): $actualNames"
}

$handlerSource = Read-Vba1251 $HandlersPath
$actionNodes = @($xml.SelectNodes("//*[@onAction]"))
$actionNames = @($actionNodes | ForEach-Object { [string]$_.onAction } | Sort-Object -Unique)
foreach ($action in $actionNames) {
    Assert-Condition ($handlerSource -match [regex]::Escape($action)) "Ribbon action has no handler in mdlRibbonHandlers.bas: $action"
}

$staticLabels = @($xml.SelectNodes("//*[@label]"))
Assert-Condition ($staticLabels.Count -eq 0) 'Ribbon contains static label attributes; use localization callbacks.'
$labelCallbackNodes = @($xml.SelectNodes("//*[@getLabel]"))
$labelCallbacks = @($labelCallbackNodes | Where-Object { $_.getLabel -ne 'GetRibbonLabel' })
Assert-Condition ($labelCallbacks.Count -eq 0) 'Ribbon contains a non-standard label callback.'

$localizationSource = Read-Vba1251 $LocalizationPath
$localizedIds = @($labelCallbackNodes | ForEach-Object { [string]$_.id } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)
foreach ($id in $localizedIds) {
    $key = "ribbon.ui.$id.label"
    $actualLabel = Get-LocalizationCodePoints $localizationSource $key
    Assert-Condition ($actualLabel -ne $id) "Ribbon label falls back to technical ID: $id"
}
$expectedLabels = @{
    docsGroup = 'Документы'
    paymentsGroup = 'Выплаты'
    documentOtherMenu = 'Другие документы'
    allowancesMenu = 'Надбавки'
    paymentsOperationsMenu = 'Операции выплат'
    staffGroup = 'Кадры'
    enrollmentOperationsMenu = 'Операции зачисления'
    personnelActionsMenu = 'Кадровые действия'
    openPersonnelHistoryCenter = 'История сотрудника'
    personnelDocumentsMenu = 'Кадровые документы'
    reportsMenu = 'Отчёты'
    systemGroup = 'Проверка и сервис'
    systemToolsMenu = 'Сервис'
}
foreach ($entry in $expectedLabels.GetEnumerator()) {
    $key = "ribbon.ui.$($entry.Key).label"
    $actualLabel = Get-LocalizationCodePoints $localizationSource $key
    Assert-Condition ($actualLabel -eq $entry.Value) "Unexpected localization for ${key}: ${actualLabel}"
}

Assert-Condition ([string]$tab.SelectSingleNode('./c:group[@id="docsGroup"]/*[1]', $namespace).id -eq 'attractionListExport') 'Attraction list is not the first document command.'

Write-Output "RIBBON_CLARITY_OK|groups=$($groups.Count)|ids=$($allIds.Count)|actions=$($actionNames.Count)|primaryAttraction=first"
