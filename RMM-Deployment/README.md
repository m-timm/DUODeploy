# RMM Deployment: Duo Windows Logon for non-domain PCs

`Install-DuoWinLogon.ps1` is an RMM script (written for Atera) for PCs that aren't joined to a domain and so can't get Duo from the GPO in the root of this repo.

Installs or upgrades to the latest Duo Authentication for Windows Logon on a workgroup / Entra-only PC, with **FailOpen on** (no internet means users still log in without Duo).

## Add it to Atera

1. **Admin > Scripts > Create script**: paste `Install-DuoWinLogon.ps1`, type **PowerShell**, run as **System**, timeout about 10 minutes.
2. In the script's **Variables** section, add three variables. Names must match exactly (case-sensitive):

   | Variable | Value the tech enters | Where to find it |
   |---|---|---|
   | `IKEY` | `DIxxxxxxxxxxxxxxxxxx` | Duo Admin Panel > Applications > the Microsoft RDP / Windows Logon app |
   | `SKEY` | 40-character secret key | Same page (click to reveal). Use the plain key, not an encrypted one |
   | `HOST` | `api-xxxxxxxx.duosecurity.com` | Same page |

   The script references them as `{[IKEY]}`, `{[SKEY]}` and `{[HOST]}`, the same pattern as the Watchdog's `{[InstallerURL]}`. Atera prompts for them on each run (or set defaults per customer, if you prefer).
3. Leave **Arguments** blank.

## What it does

- Validates the three values (format checks) and refuses to run with blanks or unsubstituted placeholders.
- **Skips domain-joined PCs** (exit 0 with a warning). Those get Duo from the DeployDuo GPO (root of this repo).
- Downloads `https://dl.duosecurity.com/duo-win-login-latest.exe` and checks that its Authenticode signature is valid and from Duo / Cisco.
- If the same or a newer version is already installed with the same IKEY/HOST, it confirms `FailOpen=1` and `ElevationProtectionMode=2` and exits. If it is installed for a different IKEY/HOST, it stops with an error (uninstall first).
- Otherwise it runs:
  `duo-win-login-latest.exe /S /V"/qn /norestart IKEY=.. SKEY=.. HOST=.. AUTOPUSH=#1 FAILOPEN=#1 SMARTCARD=#0 RDPONLY=#0 UAC_PROTECTMODE=#2 /L*v <log>"`
  `UAC_PROTECTMODE=#2` makes Duo prompt at both logon (console and RDP) and UAC elevation.
  FAILOPEN is passed every time because the .exe resets an upgrade to fail closed (the default since 4.3.0).
- Verifies the product version and `HKLM\SOFTWARE\Duo Security\DuoCredProv` (IKey, Host, FailOpen=1, ElevationProtectionMode=2) afterwards, instead of trusting the exit code.
- Locks down `HKLM\SOFTWARE\Duo Security\DuoCredProv`, the same way the DUO Windows Login GPO does (`DUO_Windows_Login_GPO.zip` in the repo root) (its Computer > Security Settings > Registry entry). Inheritance is turned off, and only SYSTEM, Administrators and CREATOR OWNER (subkeys) get Full Control. Users get nothing, so standard users can't read the IKEY/SKEY/HOST or change FailOpen. Subkeys are reset to inherit from the key. This also runs on PCs that are already up to date, and the script fails (exit 1) if anyone else is still on the ACL.

## Results

- Exit **0**: installed or already current. Exit **3010**: installed, reboot needed. Exit **1**: failed (see the log).
- Logs: `C:\ProgramData\TRCS\Duo\atera-install.log` (also echoed into Atera's output) and `duo-msi.log` (MSI verbose log, with the secret key replaced by `********`).

## Change the options

AutoPush on, RDP-only off, smart card off and UAC + logon protection (`UAC_PROTECTMODE=#2`) are hard-coded in the `$msiProps` line. Edit it if a client needs RDP-only (`RDPONLY=#1`).

Heads-up: with FailOpen on, Duo's password-based **offline access** doesn't apply (Duo requires FailOpen off for it).

> Same disclaimer as the rest of this repo: unofficial, not affiliated with or supported by Duo Security or Cisco. Test before production use.
