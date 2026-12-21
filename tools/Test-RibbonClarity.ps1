[CmdletBinding()]
param(
    [string]$XmlPath,
    [string]$LocalizationPath,
    [string]$HandlersPath,
    [string]$AttractionHandlersPath,
    [string]$OperatorWorkflowPath,
    [string]$WorkbookPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$workspace = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($XmlPath)) { $XmlPath = Join-Path $workspace 'resources\customUI14.xml' }
if ([string]::IsNullOrWhiteSpace($LocalizationPath)) { $LocalizationPath = Join-Path $workspace 'CreateOrder.xlsm.modules\ModuleLocalization.bas' }
if ([string]::IsNullOrWhiteSpace($HandlersPath)) { $HandlersPath = Join-Path $workspace 'CreateOrder.xlsm.modules\mdlRibbonHandlers.bas' }
if ([string]::IsNullOrWhiteSpace($AttractionHandlersPath)) { $AttractionHandlersPath = Join-Path $workspace 'CreateOrder.xlsm.modules\mdlAttractionJournalRibbon.bas' }
if ([string]::IsNullOrWhiteSpace($OperatorWorkflowPath)) { $OperatorWorkflowPath = Join-Path $workspace 'CreateOrder.xlsm.modules\mdlOperatorWorkflowV2.bas' }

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

function Get-ZipEntryBytes([string]$ArchivePath, [string]$EntryName) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead((Resolve-Path -LiteralPath $ArchivePath).Path)
    try {
        $entry = $archive.GetEntry($EntryName)
        if ($null -eq $entry) { throw "Archive entry is missing: $EntryName" }
        $stream = $entry.Open()
        $memory = [IO.MemoryStream]::new()
        try { $stream.CopyTo($memory); return $memory.ToArray() }
        finally { $memory.Dispose(); $stream.Dispose() }
    } finally { $archive.Dispose() }
}

function Test-ByteArrayEqual([byte[]]$Left, [byte[]]$Right) {
    if ($Left.Length -ne $Right.Length) { return $false }
    for ($index = 0; $index -lt $Left.Length; $index++) {
        if ($Left[$index] -ne $Right[$index]) { return $false }
    }
    return $true
}

$namespaceUri = 'http://schemas.microsoft.com/office/2009/07/customui'
$xmlPathResolved = (Resolve-Path -LiteralPath $XmlPath).Path
$xmlText = Read-Utf8 $xmlPathResolved
[xml]$xml = $xmlText
$namespace = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
$namespace.AddNamespace('c', $namespaceUri)

$tab = $xml.SelectSingleNode('/c:customUI/c:ribbon/c:tabs/c:tab[@id="customTab"]', $namespace)
Assert-Condition ($null -ne $tab) 'Custom СВО tab is missing.'
$groups = @($tab.SelectNodes('./c:group', $namespace))
$expectedGroupIds = @('journalGroup', 'dsoPreparationGroup', 'dsoDocumentsGroup', 'allowancesGroup', 'dataGroup', 'systemGroup')
$actualGroupIds = @($groups | ForEach-Object { [string]$_.id })
Assert-Condition (($actualGroupIds -join '|') -eq ($expectedGroupIds -join '|')) 'Ribbon group order does not match the operator workflow contract.'
Assert-Condition ($groups.Count -eq 6) 'Ribbon must contain exactly six operator groups.'

$expectedChildren = [ordered]@{
    journalGroup = @('journalOpen', 'journalFillMenu', 'journalCheck', 'journalTransfer')
    dsoPreparationGroup = @('dsoOpen', 'dsoImportWord', 'dsoCheck')
    dsoDocumentsGroup = @('dsoDocumentPackageSplit', 'dsoOpenFolder')
    allowancesGroup = @('allowancesPrepareMenu', 'allowancesExport')
    dataGroup = @('dataReportsMenu', 'dataChecksMenu', 'dataServiceMenu')
    systemGroup = @('personnelOperationsMenu', 'paymentPackagesMenu')
}
foreach ($group in $groups) {
    $groupId = [string]$group.id
    $actual = Get-ChildIds $group $namespaceUri
    Assert-Condition (($actual -join '|') -eq ($expectedChildren[$groupId] -join '|')) "Unexpected top-level children in $groupId."
}

$journalFillMenu = $xml.SelectSingleNode('//c:menu[@id="journalFillMenu"]', $namespace)
Assert-Condition ($null -ne $journalFillMenu) 'Journal fill menu is missing.'
$journalFillChildren = Get-ChildIds $journalFillMenu $namespaceUri
Assert-Condition (($journalFillChildren -join '|') -eq ('journalAddEmployees|journalSelectFromStaff|journalFillSeparator|journalLoadLastMonth|journalRemoveSeparator|journalRemoveSelected|journalCancelPreview')) 'Journal fill menu does not expose the required operator actions.'
$packageSplit = $xml.SelectSingleNode('//c:splitButton[@id="dsoDocumentPackageSplit"]', $namespace)
Assert-Condition ($null -ne $packageSplit) 'DSO document split button is missing.'
$splitButtonForbiddenAttributes = @('label', 'getLabel', 'screentip', 'getScreentip', 'supertip', 'getSupertip', 'image', 'getImage', 'imageMso', 'showImage', 'getShowImage')
foreach ($attributeName in $splitButtonForbiddenAttributes) {
    Assert-Condition (-not $packageSplit.HasAttribute($attributeName)) "Split button must not define inherited primary-button attribute: $attributeName."
}
$packageSplitChildren = Get-ChildIds $packageSplit $namespaceUri
Assert-Condition (($packageSplitChildren -join '|') -eq ('dsoDocumentPackage|dsoDocumentQuickMenu')) 'DSO document split button children are incorrect.'
$quickMenu = $xml.SelectSingleNode('//c:menu[@id="dsoDocumentQuickMenu"]', $namespace)
Assert-Condition ($null -ne $quickMenu) 'DSO quick-command menu is missing.'
$quickChildren = Get-ChildIds $quickMenu $namespaceUri
Assert-Condition (($quickChildren -join '|') -eq ('mainExport|riskOrder|raportDsoExport|raportRiskExport|spravkaExport|attractionListExport')) 'DSO quick-command menu is incomplete.'

$allIdNodes = @($xml.SelectNodes('//*[@id]'))
$allIds = @($allIdNodes | ForEach-Object { [string]$_.id })
$duplicateIds = @($allIds | Group-Object | Where-Object { $_.Count -gt 1 })
Assert-Condition ($duplicateIds.Count -eq 0) ('Duplicate Ribbon IDs: ' + (($duplicateIds | ForEach-Object { $_.Name }) -join ', '))

$forbiddenIds = @('docsGroup', 'paymentsGroup', 'staffGroup', 'importWordRaport', 'attractionJournalMenu', 'documentOtherMenu', 'allowancesMenu', 'reportsMenu', 'systemToolsMenu', 'paymentsOperationsMenu', 'paymentsToolsMenu', 'personnelActionsMenu')
foreach ($forbiddenId in $forbiddenIds) { Assert-Condition ($allIds -notcontains $forbiddenId) "Obsolete Ribbon node is still present: $forbiddenId" }

$invalidImageMsos = @('WorksheetMove', 'ContactInsert', 'ContactInsertFromOutlook', 'CreateListFromSelection', 'GroupSmartArtAdd', 'History', 'PasteAsText', 'ReviewShowMarkupBalloonMenu')
$usedImageMsos = @($xml.SelectNodes('//*[@imageMso]') | ForEach-Object { [string]$_.imageMso } | Sort-Object -Unique)
foreach ($badIcon in $invalidImageMsos) { Assert-Condition ($usedImageMsos -notcontains $badIcon) "Invalid Excel imageMso icon used in Ribbon XML: $badIcon" }

$staticLabels = @($xml.SelectNodes('//*[@label]'))
Assert-Condition ($staticLabels.Count -eq 0) 'Ribbon contains static label attributes; use localization callbacks.'
$labelCallbacks = @($xml.SelectNodes('//*[@getLabel]') | ForEach-Object { [string]$_.getLabel } | Sort-Object -Unique)
foreach ($callback in $labelCallbacks) { Assert-Condition (@('GetRibbonLabel', 'GetOperatorRibbonLabel') -contains $callback) "Unexpected label callback: $callback" }

$handlerSource = (Read-Vba1251 $HandlersPath) + "`r`n" + (Read-Vba1251 $AttractionHandlersPath) + "`r`n" + (Read-Vba1251 $OperatorWorkflowPath)
$actionNodes = @($xml.SelectNodes('//*[@onAction]'))
$actionNames = @($actionNodes | ForEach-Object { [string]$_.onAction } | Sort-Object -Unique)
foreach ($action in $actionNames) { Assert-Condition ($handlerSource.Contains('Sub ' + $action)) "Ribbon action has no handler: $action" }

$operatorIds = @('journalGroup', 'journalOpen', 'journalFillMenu', 'journalAddEmployees', 'journalSelectFromStaff', 'journalLoadLastMonth', 'journalRemoveSelected', 'journalCancelPreview', 'journalCheck', 'journalTransfer', 'dsoPreparationGroup', 'dsoOpen', 'dsoImportWord', 'dsoCheck', 'dsoDocumentsGroup', 'dsoDocumentPackageSplit', 'dsoDocumentPackage', 'dsoDocumentQuickMenu', 'mainExport', 'riskOrder', 'raportDsoExport', 'raportRiskExport', 'spravkaExport', 'attractionListExport', 'dsoOpenFolder', 'allowancesGroup', 'allowancesPrepareMenu', 'allowancesExport', 'dataReportsMenu', 'dataChecksMenu', 'dataServiceMenu')
$operatorSource = Read-Vba1251 $OperatorWorkflowPath
foreach ($id in $operatorIds) { Assert-Condition ($operatorSource.Contains('Case "' + $id + '"')) "Operator localization mapping is missing: $id" }
foreach ($callback in @('OnOperatorJournalOpenClick', 'OnOperatorJournalFillClick', 'OnOperatorJournalSelectFromStaffClick', 'OnOperatorJournalLoadLastMonthClick', 'OnOperatorJournalRemoveSelectedClick', 'OnOperatorJournalCheckClick', 'OnOperatorJournalTransferClick', 'OnOperatorJournalCancelClick', 'OnOperatorDsoOpenClick', 'OnOperatorDsoImportWordClick', 'OnOperatorDsoCheckClick', 'OnDsoDocumentPackageClick', 'OnOperatorOpenOutputFolderClick')) {
    Assert-Condition ($operatorSource.Contains('Sub ' + $callback)) "Operator callback is missing: $callback"
}
Assert-Condition ($operatorSource.Contains('BuildAttractionJournalTransferPreviewStatus')) 'The operator preview must reuse the existing journal planner.'
Assert-Condition ($operatorSource.Contains('mdlMainExport.ExportToWordFromStaffByLichniyNomer')) 'The package is missing the main-order route.'
Assert-Condition ($operatorSource.Contains('mdlRiskExport.ExportRiskAllowanceOrder')) 'The package is missing the risk-order route.'
Assert-Condition ($operatorSource.Contains('ExportToWordRaportFromTemplateByLichniyNomer "DSO"')) 'The package is missing the DSO report route.'
Assert-Condition ($operatorSource.Contains('ExportToWordRaportFromTemplateByLichniyNomer "Risk"')) 'The package is missing the risk report route.'
Assert-Condition ($operatorSource.Contains('mdlSpravkaExport.ExportToWordSpravkaFromTemplate')) 'The package is missing the certificate route.'
Assert-Condition ($operatorSource.Contains('mdlAttractionPeriodsWordExport.ExportAttractionListFromTableToFolder')) 'The package is missing the attraction-list route.'
Assert-Condition ($operatorSource.Contains('RunWordRaportImport control')) 'The operator Word-import command does not reuse the existing import route.'

$embeddedSync = 'not-run'
if (-not [string]::IsNullOrWhiteSpace($WorkbookPath)) {
    $sourceBytes = [IO.File]::ReadAllBytes($xmlPathResolved)
    $embeddedBytes = Get-ZipEntryBytes $WorkbookPath 'customUI/customUI14.xml'
    Assert-Condition (Test-ByteArrayEqual $sourceBytes $embeddedBytes) 'Workbook customUI14.xml is not byte-identical to the Ribbon source.'

    $contentTypesBytes = Get-ZipEntryBytes $WorkbookPath '[Content_Types].xml'
    $contentTypesText = [Text.Encoding]::UTF8.GetString($contentTypesBytes).TrimStart([char]0xFEFF)
    [xml]$contentTypes = $contentTypesText
    $contentTypesNs = New-Object System.Xml.XmlNamespaceManager($contentTypes.NameTable)
    $contentTypesNs.AddNamespace('ct', 'http://schemas.openxmlformats.org/package/2006/content-types')
    $customUiContentType = $contentTypes.SelectSingleNode("//ct:Override[@PartName='/customUI/customUI14.xml']", $contentTypesNs)
    if ($null -ne $customUiContentType) {
        Assert-Condition ([string]$customUiContentType.ContentType -eq 'application/xml') 'Workbook customUI14 override content type must be application/xml.'
    } else {
        $defaultXmlContentType = $contentTypes.SelectSingleNode("//ct:Default[@Extension='xml']", $contentTypesNs)
        Assert-Condition ($null -ne $defaultXmlContentType -and [string]$defaultXmlContentType.ContentType -eq 'application/xml') 'Workbook customUI14 content type must be application/xml (Override or Default xml).'
    }

    $relsBytes = Get-ZipEntryBytes $WorkbookPath '_rels/.rels'
    $relsText = [Text.Encoding]::UTF8.GetString($relsBytes).TrimStart([char]0xFEFF)
    [xml]$rels = $relsText
    $relsNs = New-Object System.Xml.XmlNamespaceManager($rels.NameTable)
    $relsNs.AddNamespace('r', 'http://schemas.openxmlformats.org/package/2006/relationships')
    $customUiRelationship = $rels.SelectSingleNode("//r:Relationship[@Target='customUI/customUI14.xml' and @Type='http://schemas.microsoft.com/office/2007/relationships/ui/extensibility']", $relsNs)
    Assert-Condition ($null -ne $customUiRelationship) 'Workbook is missing the customUI14 package relationship.'
    $embeddedSync = 'ok'
}

Write-Output "RIBBON_CLARITY_OK|groups=$($groups.Count)|ids=$($allIds.Count)|actions=$($actionNames.Count)|primaryCommands=journalOpen,dsoDocumentPackage|embeddedSync=$embeddedSync"
