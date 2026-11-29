<#
.SYNOPSIS
  Idempotent PnP.PowerShell provisioner for the Two-SharePoint-List FM Public-Evidence Risk Assessment architecture.
.PARAMETER SiteUrl
  Target SharePoint Online site URL (e.g., https://contoso.sharepoint.com/sites/AIGovernance).
.PARAMETER SchemaPath
  Path to sharepoint_schema.json (defaults to script directory).
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SiteUrl,

    [Parameter(Mandatory = $false)]
    [string]$SchemaPath = (Join-Path $PSScriptRoot "sharepoint_schema.json")
)

$ErrorActionPreference = "Stop"

if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
    throw "PnP.PowerShell module not found. Install with: Install-Module PnP.PowerShell -Scope CurrentUser"
}

$schema = Get-Content -Raw -Path $SchemaPath -Encoding UTF8 | ConvertFrom-Json

Write-Host "Connecting to $SiteUrl ..." -ForegroundColor Cyan
Connect-PnPOnline -Url $SiteUrl -Interactive

function Ensure-List {
    param(
        [string]$InternalName,
        [string]$DisplayName,
        [string]$Description,
        [int]$Template = 100
    )
    $list = Get-PnPList -Identity $InternalName -ErrorAction SilentlyContinue
    if (-not $list) {
        Write-Host "Creating list '$InternalName' ($DisplayName)..." -ForegroundColor Green
        # Create with internal name first so URL and internal name stay clean without spaces
        $list = New-PnPList -Title $InternalName -Template $Template -OnQuickLaunch
        Set-PnPList -Identity $InternalName -Title $DisplayName -Description $Description
    } else {
        Write-Host "List '$InternalName' already exists. Verifying fields..." -ForegroundColor Yellow
    }
    return $list
}

function Ensure-Field {
    param(
        [string]$ListName,
        $Col
    )
    $existing = Get-PnPField -List $ListName -Identity $Col.internal_name -ErrorAction SilentlyContinue
    if ($existing) {
        Write-Host "  [OK] Field '$($Col.internal_name)' exists on $ListName" -ForegroundColor DarkGray
        return
    }

    Write-Host "  [+] Adding field '$($Col.internal_name)' ($($Col.type)) to $ListName..." -ForegroundColor Cyan
    $commonParams = @{
        List         = $ListName
        DisplayName  = $Col.display_name
        InternalName = $Col.internal_name
        Required     = [bool]$Col.required
    }

    switch ($Col.type) {
        "Text" {
            $f = Add-PnPField @commonParams -Type Text
        }
        "Note" {
            $f = Add-PnPField @commonParams -Type Note
        }
        "Number" {
            $f = Add-PnPField @commonParams -Type Number
        }
        "URL" {
            $f = Add-PnPField @commonParams -Type URL
        }
        "Boolean" {
            $f = Add-PnPField @commonParams -Type Boolean
        }
        "DateTime" {
            $f = Add-PnPField @commonParams -Type DateTime
            Set-PnPField -List $ListName -Identity $Col.internal_name -Values @{ DisplayFormat = 0 } # DateOnly
        }
        "Choice" {
            $choices = @($Col.choices)
            $f = Add-PnPField @commonParams -Type Choice -Choices $choices
            if ($Col.default) {
                Set-PnPField -List $ListName -Identity $Col.internal_name -Values @{ DefaultValue = [string]$Col.default }
            }
        }
        "User" {
            $fieldType = if ($Col.allow_multiple) { "UserMulti" } else { "User" }
            $allowMultiXml = if ($Col.allow_multiple) { "TRUE" } else { "FALSE" }
            $reqXml = if ($Col.required) { "TRUE" } else { "FALSE" }
            $xml = "<Field Type='$fieldType' DisplayName='$($Col.display_name)' Name='$($Col.internal_name)' StaticName='$($Col.internal_name)' Required='$reqXml' Mult='$allowMultiXml' UserSelectionMode='PeopleOnly' />"
            $f = Add-PnPFieldFromXml -List $ListName -FieldXml $xml
        }
        default {
            throw "Unsupported field type '$($Col.type)' for '$($Col.internal_name)'."
        }
    }

    if ($Col.indexed -or $Col.unique) {
        $vals = @{ Indexed = $true }
        if ($Col.unique) { $vals["EnforceUniqueValues"] = $true }
        Set-PnPField -List $ListName -Identity $Col.internal_name -Values $vals
    }
}

# 1. Provision List 1 & List 2
foreach ($listProp in $schema.lists.PSObject.Properties) {
    $listDef = $listProp.Value
    Ensure-List -InternalName $listDef.internal_list_name -DisplayName $listDef.display_name -Description $listDef.description -Template 100 | Out-Null
    foreach ($col in $listDef.columns) {
        Ensure-Field -ListName $listDef.internal_list_name -Col $col
    }
}

# 2. Provision Document Library & 5 Folders
$libDef = $schema.document_library
Ensure-List -InternalName $libDef.internal_name -DisplayName $libDef.display_name -Description "Foundation Model Assessment files, JSON audit trail, PDFs, and Office Scripts." -Template 101 | Out-Null

foreach ($folder in $libDef.folders) {
    Write-Host "Ensuring folder '$($libDef.internal_name)/$($folder.path)'..." -ForegroundColor Cyan
    Resolve-PnPFolder -SiteRelativePath "$($libDef.internal_name)/$($folder.path)" | Out-Null
}

# 3. Permission Hardening (List 2 & /_Master read-only for general users)
Write-Host "Breaking role inheritance on '$($schema.lists.FM_Published_Catalogue.internal_list_name)'..." -ForegroundColor Yellow
Set-PnPList -Identity $schema.lists.FM_Published_Catalogue.internal_list_name -BreakRoleInheritance -CopyRoleAssignments

# TODO: Replace group/account names with your tenant's actual Entra/SharePoint groups before enforcing:
# Set-PnPListPermission -Identity "FM_Published_Catalogue" -Group "FM Governance Assessors" -RemoveRole "Contribute"
# Set-PnPListPermission -Identity "FM_Published_Catalogue" -Group "FM Governance Assessors" -AddRole "Read"
# Set-PnPListPermission -Identity "FM_Published_Catalogue" -Group "FM Catalogue Consumers" -AddRole "Read"
# Set-PnPListPermission -Identity "FM_Published_Catalogue" -User "svc-powerautomate-fm@contoso.com" -AddRole "Contribute"

Write-Host "Breaking role inheritance on '$($libDef.internal_name)/_Master' folder..." -ForegroundColor Yellow
$masterFolder = Get-PnPFolder -Url "$($libDef.internal_name)/_Master" -Includes ListItemAllFields
$masterItem = $masterFolder.ListItemAllFields
$masterItem.BreakRoleInheritance($true, $false)
Invoke-PnPQuery

# TODO: Lock /_Master to Read for assessors and Contribute only for Governance Admins / Service Account:
# Set-PnPListItemPermission -List $libDef.internal_name -Identity $masterItem.Id -Group "FM Governance Assessors" -RemoveRole "Contribute"
# Set-PnPListItemPermission -List $libDef.internal_name -Identity $masterItem.Id -Group "FM Governance Assessors" -AddRole "Read"

Write-Host "`nProvisioning complete." -ForegroundColor Green
Disconnect-PnPOnline
