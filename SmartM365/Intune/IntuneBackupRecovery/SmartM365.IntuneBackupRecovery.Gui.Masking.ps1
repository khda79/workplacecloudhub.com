#Requires -Version 7.5
<#
.SYNOPSIS
    Text of a saved object for display, without secret values.

.DESCRIPTION
    Dot-sourced by the windows that show backup objects. Works on a copy: the opened backup is never
    changed. Two levels:
    - secret values (passwords, keys, tokens, encrypted OMA-URI values, Settings Catalog secrets and
      every path the backup lists as a secret) are always replaced;
    - content typed by an administrator that can hold a secret nobody can recognize (scripts, OMA-URI
      values, app configuration values, command lines) is replaced unless -ShowContent is given.

.VERSION
    0.4.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

$script:IbrGuiSecretText = '(secret value, hidden)'
$script:IbrGuiSecretName = '(?i)(password|passphrase|passcode|secret|secretKey|preSharedKey|sharedKey|privateKey|apiKey|accessKey|accountKey|licenseKey|token|pfxBlob)$'
$script:IbrGuiContentName = '(?i)(^content$|^payload$|^payloadJson$|scriptContent$|settingXml$|^appConfigKeyValue$|commandLine$)'

function ConvertTo-IbrGuiMaskedValue {
    <#
    .SYNOPSIS
        Copies a value and replaces what must not be shown. Count receives the number of
        replacements of each level.
    #>
    param(
        [AllowNull()]$Value,
        [string]$Path = '',
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][Collections.Generic.HashSet[string]]$SecretPath,
        [Parameter(Mandatory = $true)][hashtable]$Count,
        [switch]$ShowContent
    )
    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return $Value }
    if ($Value -is [Collections.IEnumerable] -and $Value -isnot [Collections.IDictionary]) {
        $list = [Collections.Generic.List[object]]::new()
        $index = 0
        foreach ($element in $Value) { $list.Add((ConvertTo-IbrGuiMaskedValue -Value $element -Path ('{0}[{1}]' -f $Path, $index) -SecretPath $SecretPath -Count $Count -ShowContent:$ShowContent)); $index++ }
        return , $list.ToArray()
    }
    # Plain loops: this runs for every value of every object of an opened backup.
    $dictionary = $Value -is [Collections.IDictionary]
    $properties = if ($dictionary) { $Value.GetEnumerator() } else { $Value.PSObject.Properties }
    $odataType = ''
    $encrypted = $false
    foreach ($property in $properties) {
        $name = if ($dictionary) { [string]$property.Key } else { $property.Name }
        if ($name -eq '@odata.type') { $odataType = [string]$property.Value }
        elseif ($name -eq 'isEncrypted' -and $property.Value -eq $true) { $encrypted = $true }
    }
    # A listed path can point to the object that holds the value (Settings Catalog).
    $secretHolder = $encrypted -or $odataType -like '*SecretSettingValue' -or ($Path -and $SecretPath.Contains($Path))
    $contentHolder = $odataType -like '*.omaSetting*' -or $Path -match '(^|\.)customSettings\[\d+\]$'
    $result = [ordered]@{}
    if ($dictionary) { $properties = $Value.GetEnumerator() }
    foreach ($property in $properties) {
        $name = if ($dictionary) { [string]$property.Key } else { $property.Name }
        $child = if ($Path) { '{0}.{1}' -f $Path, $name } else { $name }
        $current = $property.Value
        $isText = $current -is [string] -and $current -ne ''
        $isScalar = $isText -or ($current -is [ValueType] -and $current -isnot [bool])
        if ($isScalar -and (($secretHolder -and $name -eq 'value') -or $SecretPath.Contains($child) -or ($isText -and $name -match $script:IbrGuiSecretName))) {
            $result[$name] = $script:IbrGuiSecretText
            $Count.Secret++
            $Count.SecretPaths.Add($child)
        }
        elseif (-not $ShowContent -and $isScalar -and (($contentHolder -and $name -eq 'value') -or ($isText -and $name -match $script:IbrGuiContentName))) {
            $result[$name] = '(content hidden, {0} characters)' -f ([string]$current).Length
            $Count.Content++
        }
        elseif ($null -eq $current -or $current -is [string] -or $current -is [ValueType]) { $result[$name] = $current }
        else { $result[$name] = ConvertTo-IbrGuiMaskedValue -Value $current -Path $child -SecretPath $SecretPath -Count $Count -ShowContent:$ShowContent }
    }
    return [pscustomobject]$result
}

function Get-IbrGuiDisplayObject {
    <#
    .SYNOPSIS
        Masked copy of the object of a backup envelope, with the number of hidden values and the
        paths of the secret ones.
    #>
    param([Parameter(Mandatory = $true)]$Envelope, [switch]$ShowContent)
    $paths = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($name in 'secretsIncluded', 'secretsNotExported') {
        $property = $Envelope.ibr.PSObject.Properties[$name]
        if ($null -eq $property) { continue }
        foreach ($entry in @($property.Value)) { if ($entry) { [void]$paths.Add(([string]$entry -replace ' \(.*$', '')) } }
    }
    $count = @{ Secret = 0; Content = 0; SecretPaths = [Collections.Generic.List[string]]::new() }
    $masked = ConvertTo-IbrGuiMaskedValue -Value $Envelope.object -SecretPath $paths -Count $count -ShowContent:$ShowContent
    return [pscustomobject]@{ Object = $masked; HiddenSecrets = $count.Secret; HiddenContents = $count.Content; SecretPaths = $count.SecretPaths.ToArray() }
}
