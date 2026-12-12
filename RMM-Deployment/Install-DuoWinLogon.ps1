<#
.SYNOPSIS
    Installs (or upgrades to) the latest Duo Authentication for Windows Logon on a
    NON-DOMAIN PC, with FailOpen ON (if Duo's cloud can't be reached, users can still log in).

.NOTES
    Run from Atera as SYSTEM. Atera prompts for three script variables at run time:
        {[IKEY]}   Integration key  (DIxxxxxxxxxxxxxxxxxx)
        {[SKEY]}   Secret key       (40 characters, the plain one from the Duo admin panel)
        {[HOST]}   API hostname     (api-xxxxxxxx.duosecurity.com)

    Domain PCs are skipped on purpose: they get Duo from the DeployDuo GPO.

    Installer: https://dl.duosecurity.com/duo-win-login-latest.exe, run silently with
        /S /V" /qn IKEY=.. SKEY=.. HOST=.. AUTOPUSH=#1 FAILOPEN=#1 SMARTCARD=#0 RDPONLY=#0 UAC_PROTECTMODE=#2"
    UAC_PROTECTMODE=#2 = Duo prompts at BOTH logon (console + RDP) and UAC elevation (needs 4.1.0+).
    FAILOPEN is always passed because the .exe resets upgrades to fail-closed (Duo 4.3.0+ default),
    FailOpen=1 and ElevationProtectionMode=2 are re-checked in the registry afterwards, and
    HKLM\SOFTWARE\Duo Security\DuoCredProv is locked to SYSTEM + Administrators (same ACL as the Duo GPO).

    Logs: C:\ProgramData\TRCS\Duo\atera-install.log and duo-msi.log (secret key scrubbed).
    Exit codes: 0 = installed/up to date, 1 = failed, 3010 = installed, reboot needed.
#>

#region ---- CONFIG (Atera fills these in) ----
$IKey = '{[IKEY]}'
$SKey = '{[SKEY]}'
$ApiHost = '{[HOST]}'
#endregion

$DownloadUrl = 'https://dl.duosecurity.com/duo-win-login-latest.exe'
$Root        = 'C:\ProgramData\TRCS\Duo'
$LogFile     = Join-Path $Root 'atera-install.log'
$MsiLog      = Join-Path $Root 'duo-msi.log'          # no spaces: it goes inside /V"..." unquoted
$Installer   = Join-Path $Root 'duo-win-login-latest.exe'
$RegKey      = 'HKLM:\SOFTWARE\Duo Security\DuoCredProv'
$ProductName = 'Duo Authentication for Windows Logon*'

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'

New-Item -Path $Root -ItemType Directory -Force | Out-Null

function Write-Log {
    param([string]$Message, [ValidateSet('INFO','WARN','ERROR')][string]$Level = 'INFO')
    if ((Test-Path $LogFile) -and (Get-Item $LogFile).Length -gt 1MB) { Move-Item $LogFile "$LogFile.old" -Force }
    $line = '{0:yyyy-MM-dd HH:mm:ss} [{1}] {2}' -f (Get-Date), $Level, $Message
    Add-Content -Path $LogFile -Value $line
    Write-Output $line      # shows in the Atera script output
}

function Get-DuoInstall {
    $paths = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
             'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
    Get-ItemProperty $paths -ErrorAction SilentlyContinue |
        Where-Object { $_.DisplayName -like $ProductName } |
        Sort-Object { [version]($_.DisplayVersion -replace '[^\d\.].*$','') } -Descending |
        Select-Object -First 1
}

function ConvertTo-Version([string]$v) {
    $v = ($v -replace '[^\d\.].*$','').Trim('.')
    try { [version]$v } catch { $null }
}

function Set-DuoSettings {
    # FailOpen=1: allow login when Duo can't be reached. ElevationProtectionMode=2: Duo on logon AND UAC.
    if (-not (Test-Path $RegKey)) { New-Item -Path $RegKey -Force | Out-Null }
    Set-ItemProperty -Path $RegKey -Name 'FailOpen' -Value 1 -Type DWord
    Set-ItemProperty -Path $RegKey -Name 'ElevationProtectionMode' -Value 2 -Type DWord
    Protect-DuoRegistry
}

function Protect-DuoRegistry {
    # Same lock-down as the "DUO Windows Login" GPO (Computer > Security Settings > Registry):
    # inheritance off; Full Control for SYSTEM and Administrators (this key + subkeys) and
    # CREATOR OWNER (subkeys only); Users get nothing, so non-admins can't read the keys.
    # "Replace permissions on all subkeys" = subkeys drop explicit ACEs and inherit from this key.
    $sddl = 'D:PAR(A;CIIO;KA;;;CO)(A;CI;KA;;;SY)(A;CI;KA;;;BA)'
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', 'Registry64')
    $key  = $base.OpenSubKey('SOFTWARE\Duo Security\DuoCredProv', [Microsoft.Win32.RegistryKeyPermissionCheck]::ReadWriteSubTree, ([System.Security.AccessControl.RegistryRights]'ReadKey, ChangePermissions'))
    if (-not $key) { throw "Can't open $RegKey to secure it." }
    try {
        $acl = New-Object System.Security.AccessControl.RegistrySecurity
        $acl.SetSecurityDescriptorSddlForm($sddl, 'Access')
        $key.SetAccessControl($acl)
        foreach ($name in $key.GetSubKeyNames()) { Reset-SubKeyAcl $key $name }
    } finally { $key.Close(); $base.Close() }

    # Check by SID (names are localized): only CREATOR OWNER, SYSTEM, Administrators allowed
    $allowed = 'S-1-3-0', 'S-1-5-18', 'S-1-5-32-544'
    $now = (Get-Acl $RegKey).GetAccessRules($true, $true, [System.Security.Principal.SecurityIdentifier]) |
        Where-Object { $allowed -notcontains $_.IdentityReference.Value }
    if ($now) { throw "Registry ACL still grants: $(($now.IdentityReference.Value | Sort-Object -Unique) -join ', ')" }
    Write-Log 'Registry permissions locked down (SYSTEM + Administrators only), matching the Duo GPO.'
}

function Reset-SubKeyAcl($parent, [string]$name) {
    $k = $parent.OpenSubKey($name, [Microsoft.Win32.RegistryKeyPermissionCheck]::ReadWriteSubTree, ([System.Security.AccessControl.RegistryRights]'ReadKey, ChangePermissions'))
    if (-not $k) { return }
    try {
        $a = $k.GetAccessControl()
        $a.SetAccessRuleProtection($false, $false)       # inherit from parent
        foreach ($r in @($a.GetAccessRules($true, $false, [System.Security.Principal.SecurityIdentifier]))) {
            [void]$a.RemoveAccessRuleSpecific($r)          # drop explicit ACEs
        }
        $k.SetAccessControl($a)
        foreach ($n in $k.GetSubKeyNames()) { Reset-SubKeyAcl $k $n }
    } finally { $k.Close() }
}

try {
    Write-Log "---- Duo Windows Logon install on $env:COMPUTERNAME ----"

    # --- Validate the Atera variables ---
    $IKey    = "$IKey".Trim().Trim('"').Trim("'")
    $SKey    = "$SKey".Trim().Trim('"').Trim("'")
    $ApiHost = ("$ApiHost".Trim().Trim('"').Trim("'") -replace '^https?://','').TrimEnd('/')

    foreach ($pair in @(@('IKEY',$IKey), @('SKEY',$SKey), @('HOST',$ApiHost))) {
        if ([string]::IsNullOrWhiteSpace($pair[1]) -or $pair[1] -match '\{\[\w+\]\}') {
            Write-Log "$($pair[0]) variable was blank or not substituted by Atera." 'ERROR'; exit 1
        }
    }
    if ($IKey -notmatch '^DI[A-Z0-9]{18}$') {
        Write-Log "IKEY doesn't look like a Duo integration key (DI + 18 characters): $IKey" 'ERROR'; exit 1
    }
    if ($SKey -notmatch '^[A-Za-z0-9]{40}$') {
        Write-Log 'SKEY must be the 40-character plain secret key from the Duo admin panel.' 'ERROR'; exit 1
    }
    if ($ApiHost -notmatch '^api-[a-z0-9]+\.duo(security|federal)\.com$') {
        Write-Log "HOST doesn't look like a Duo API hostname (api-xxxxxxxx.duosecurity.com): $ApiHost" 'ERROR'; exit 1
    }

    # --- Non-domain PCs only ---
    $cs = Get-CimInstance Win32_ComputerSystem
    if ($cs.PartOfDomain) {
        Write-Log "This PC is joined to domain '$($cs.Domain)'. Domain PCs get Duo from the GPO; nothing done." 'WARN'
        exit 0
    }

    # --- Download the latest installer ---
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    Write-Log "Downloading $DownloadUrl"
    Remove-Item $Installer -Force -ErrorAction SilentlyContinue
    Invoke-WebRequest -Uri $DownloadUrl -OutFile $Installer -UseBasicParsing

    $sig = Get-AuthenticodeSignature -FilePath $Installer
    if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Duo Security|Cisco') {
        Write-Log "Installer signature check failed: $($sig.Status) / $($sig.SignerCertificate.Subject)" 'ERROR'
        exit 1
    }
    $newVer = ConvertTo-Version (Get-Item $Installer).VersionInfo.ProductVersion
    Write-Log "Downloaded version $newVer, signed by $($sig.SignerCertificate.Subject)"

    # --- Already current? ---
    $existing = Get-DuoInstall
    if ($existing) {
        $curVer = ConvertTo-Version $existing.DisplayVersion
        Write-Log "Installed: $($existing.DisplayName) $($existing.DisplayVersion)"
        if ($curVer -and $newVer -and $curVer -ge $newVer) {
            $reg = Get-ItemProperty $RegKey -ErrorAction SilentlyContinue
            if ($reg -and ($reg.IKey -ne $IKey -or $reg.Host -ne $ApiHost)) {
                Write-Log "Duo is current but configured for IKEY $($reg.IKey) / HOST $($reg.Host). Uninstall Duo first to change the application." 'ERROR'
                exit 1
            }
            Set-DuoSettings
            Write-Log 'Duo is already up to date. FailOpen on and UAC + logon protection confirmed. Nothing else to do.'
            exit 0
        }
        Write-Log "Upgrading $curVer -> $newVer"
    }

    # --- Install ---
    # Values have no spaces (validated above), so no inner quotes inside /V"...":
    # nested quotes are what breaks this command when launched from PowerShell.
    $msiProps = "/qn /norestart IKEY=$IKey SKEY=$SKey HOST=$ApiHost AUTOPUSH=#1 FAILOPEN=#1 SMARTCARD=#0 RDPONLY=#0 UAC_PROTECTMODE=#2 /L*v $MsiLog"
    $instArgs = "/S /V`"$msiProps`""
    Write-Log ("Running: duo-win-login-latest.exe " + ($instArgs -replace [regex]::Escape($SKey), '********'))
    $p = Start-Process -FilePath $Installer -ArgumentList $instArgs -Wait -PassThru -WindowStyle Hidden
    $rc = $p.ExitCode
    Write-Log "Installer exit code: $rc"

    # Scrub the secret key out of the MSI verbose log
    if (Test-Path $MsiLog) {
        (Get-Content $MsiLog -Raw) -replace [regex]::Escape($SKey), '********' | Set-Content $MsiLog -Encoding Unicode
    }

    # --- Verify (never trust the exit code alone) ---
    Start-Sleep -Seconds 5
    $after = Get-DuoInstall
    $reg   = Get-ItemProperty $RegKey -ErrorAction SilentlyContinue
    if (-not $after -or ($newVer -and (ConvertTo-Version $after.DisplayVersion) -lt $newVer)) {
        Write-Log "Duo $newVer is not installed after the run (exit $rc). See $MsiLog" 'ERROR'
        exit 1
    }
    if (-not $reg -or $reg.IKey -ne $IKey -or $reg.Host -ne $ApiHost) {
        Write-Log "Duo installed but IKEY/HOST in $RegKey don't match what was passed. Check $MsiLog" 'ERROR'
        exit 1
    }
    if ($reg.FailOpen -ne 1) {
        Write-Log 'FailOpen was not 1 after install; setting it now.' 'WARN'
    }
    if ($reg.ElevationProtectionMode -ne 2) {
        Write-Log 'ElevationProtectionMode was not 2 (logon + UAC) after install; setting it now.' 'WARN'
    }
    Set-DuoSettings

    Write-Log "SUCCESS: $($after.DisplayName) $($after.DisplayVersion) installed, FailOpen on, Duo on logon (console + RDP) and UAC, AutoPush on, registry locked down."
    Remove-Item $Installer -Force -ErrorAction SilentlyContinue
    if ($rc -eq 3010) { Write-Log 'Reboot required to finish.' 'WARN'; exit 3010 }
    exit 0
}
catch {
    Write-Log "FAILED: $($_.Exception.Message)" 'ERROR'
    exit 1
}
