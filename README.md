# MS365 Toolkit

![PowerShell](https://img.shields.io/badge/PowerShell-7%2B-blue.svg)
![Exchange Online](https://img.shields.io/badge/Exchange-Online-blueviolet.svg)
![SharePoint Online](https://img.shields.io/badge/SharePoint-Online-blueviolet.svg)
![Languages](https://img.shields.io/badge/UI-NL%20%7C%20EN-orange.svg)
![License](https://img.shields.io/badge/License-MIT-green.svg)

An interactive PowerShell toolkit for Microsoft 365 admins, in Dutch and English.
One script, one menu: onboard and offboard colleagues, manage mailbox and calendar
permissions, run security checks and fix SharePoint settings, without having to remember
a single cmdlet.

Every change asks for a typed confirmation and is written to a CSV audit log.

> **About this project**
> This is a hobby project, built with the help of AI. It started as a way to make
> onboarding and offboarding colleagues in our own organization quick and consistent:
> giving a new colleague the right mailboxes in one go, and cleaning everything up when
> someone leaves. It is shared as-is in case it helps other admins too. Test it on a test
> account first, and feel free to open an issue or a pull request.

Made by Koen Smulders in the Netherlands.

------------------------------------------------------------------------

## 🚀 Quick start

``` powershell
git clone https://github.com/ksmulders/MS365-toolkit.git
cd MS365-toolkit
pwsh -File .\M365AdminToolkit.ps1
```

That's it. Missing modules (`ExchangeOnlineManagement`, `PnP.PowerShell`) are installed
for the current user. After a short start animation (any key skips it), you pick the
language (NL/EN) and land in the main menu.

> Download the **whole** repository: the script needs `lib/` and `Translations.psd1`.

------------------------------------------------------------------------

## 🧭 The menu

    EXCHANGE ONLINE · MANAGE
      [1]  User          onboarding, offboarding, copy or remove permissions
      [2]  Mailbox       permissions, calendar, sent items
    EXCHANGE ONLINE · CHECK
      [3]  Forwarding overview (security check)
      [4]  Export all permissions                      CSV
      [5]  Clean up permissions of deleted accounts
    EXCHANGE ONLINE · ORGANIZATION
      [6]  Create a shared mailbox
      [7]  Send From Alias on/off                      now: off
    SHAREPOINT ONLINE
      [8]  Set a site homepage
      [9]  Reset unique permissions in a library
    ──────────────────────────────
      [0]  Exit

Most tasks start with either a **person** or a **mailbox**. Pick one and you see its
current permissions first, then what you can do with it.

### 1 · User

Pick a colleague and see their permissions on every mailbox. From there:

-   **Give permissions on several mailboxes** (onboarding), for example Full Access + Send As
    on info, planning and warehouse in one go. Existing permissions are skipped
-   **Copy permissions** to a colleague
-   **Remove permissions** on the mailboxes you pick
-   **Remove permissions on other people's calendars**
-   **Offboarding wizard**: forward mail, Full Access for a colleague, automatic reply,
    convert to a shared mailbox, hide from the address book, then remove the user from other
    mailboxes and calendars. One plan, one confirmation

### 2 · Mailbox

Pick a mailbox and see who has which permission. From there:

-   Add or remove **Send As**, **Send on Behalf** and **Full Access** (with an AutoMapping choice)
-   **Calendar permissions**, from free/busy up to Editor and Delegate (incl. private items)
-   **Keep sent items** of Send As / Send on Behalf in the shared mailbox itself
-   **Clean up**: all permissions of one user, or everyone's permissions (incl. deleted accounts)

### 3–7 · Checks and organization

-   **Forwarding overview**: mailbox forwarding and inbox rules, external addresses flagged
-   **Export all permissions** of all mailboxes to CSV
-   **Clean up leftovers of deleted accounts** across all mailboxes
-   **Create a shared mailbox** with users, permissions and sent-items setting in one go
-   **Send From Alias** on/off for the whole organization, with the current state in the menu

### 8–9 · SharePoint Online

-   **Set a site homepage**: pick a site (full URL, or search all sites), see the current
    homepage, choose a modern page or document library, preview, confirm
-   **Reset unique permissions** in a library: a quick scan finds only the items with unique
    permissions, saves that list to CSV, then resets them in batches with automatic retry on
    throttling. Optionally resets the library itself too

------------------------------------------------------------------------

## 🛡 Safe by design

-   Nothing changes without a preview and a typed `YES` / `JA`
-   Before a bulk removal, a CSV of what is about to go is saved, so you can restore it
-   Every action (OK, failed or cancelled) is logged with date, admin and result
-   Permissions of deleted accounts are only removed when they are real orphaned SIDs,
    never because a lookup happened to fail
-   Tenant-wide data is re-read before a bulk change, so you never act on stale data

------------------------------------------------------------------------

## ⚙ Parameters (all optional)

| Parameter            | Description |
|----------------------|-------------|
| `-Tool`              | Start directly in `User`, `Mailbox`, `HomePage` or `ResetPermissions`. |
| `-Language NL\|EN`   | UI language. Asked at startup when omitted (default follows your OS). |
| `-LoginMethod`       | `Auto` (default), `Browser`, `DeviceCode`; `NoWAM` for Exchange Online. |
| `-UserPrincipalName` | Exchange admin account to sign in with. |
| `-ClientId`          | Client ID of your Entra ID app for PnP.PowerShell (see Sign-in). |
| `-Tenant`            | `contoso`, `contoso.onmicrosoft.com` or any SharePoint URL. |
| `-SiteUrl`           | SharePoint site to start with. |
| `-LibraryName`       | Library to start with (title or ID), for the permission reset. |
| `-BatchSize`         | Items per request for the permission reset, 1-1000. Default 200. |
| `-LogFolder`         | Folder for audit logs and exports. Default: `Downloads`. |
| `-DebugMode`         | Show Debug + Verbose output. |
| `-NoClear`           | Do not clear the screen between menus. |
| `-NoIntro`           | Skip the start animation. |

``` powershell
.\M365AdminToolkit.ps1 -Language NL -Tenant contoso -ClientId <guid>
.\M365AdminToolkit.ps1 -Tool User -UserPrincipalName admin@contoso.com
.\M365AdminToolkit.ps1 -Tool ResetPermissions -SiteUrl https://contoso.sharepoint.com/sites/Klant -LibraryName Documenten
```

------------------------------------------------------------------------

## 🔐 Sign-in

**Exchange Online** uses Microsoft's built-in Exchange Online PowerShell app:
no app registration needed. With `-LoginMethod Auto` the order is
Browser → NoWAM (browser without the Windows broker) → DeviceCode.
Without a graphical session (SSH, Linux without desktop) it goes straight to device code.

**SharePoint Online** uses PnP.PowerShell, which requires **your own Entra ID app
registration** (since September 2024). Create it once:

``` powershell
Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP PowerShell" -Tenant contoso.onmicrosoft.com -Interactive
```

Pass its Client ID with `-ClientId`, or set it once so you are never asked again:

``` powershell
[Environment]::SetEnvironmentVariable('ENTRAID_APP_ID', '<client-id>', 'User')
```

You sign in to each service at most once per session.

------------------------------------------------------------------------

## 📄 Output

All files go to `-LogFolder` (default `Downloads`).

| File | Contents |
|------|----------|
| `Exchange_Rights_Audit_<timestamp>.csv` | Audit log of every Exchange action |
| `Exchange_Full_Rights_Report_<timestamp>.csv` | All mailbox permissions in the tenant |
| `Exchange_Rights_Removed_<user-or-mailbox>_<timestamp>.csv` | Record of a bulk removal |
| `Exchange_CalendarRights_Removed_<user>_<timestamp>.csv` | Record of removed calendar permissions |
| `SPO_HomePage_Audit_<timestamp>.csv` | Audit log of homepage changes |
| `SPO_UniquePermissions_<library>_<timestamp>.csv` | Items that had unique permissions |
| `SPO_ResetPermissions_Audit_<timestamp>.csv` | Audit log of the permission reset |

------------------------------------------------------------------------

## 📁 Structure

    M365AdminToolkit.ps1               Start here: main menu + all parameters
    Translations.psd1                  All texts, NL + EN, in one file
    lib/
      Common.ps1                       Prompts, settings, logging, modules, retry
      UI.ps1                           Console look: boxes, menus, start animation
      SharePoint.ps1                   SharePoint sign-in, site + library picker
      EXORightsManager.Functions.ps1   Exchange Online: users, mailboxes, checks
      SPOHomeManager.Functions.ps1     SharePoint: site homepage
      SPOResetUniquePermissions.Functions.ps1   SharePoint: permission reset

------------------------------------------------------------------------

## 🌍 Translations

Every text lives in [`Translations.psd1`](Translations.psd1): an `EN` block and an `NL`
block with the same keys. Keep the `{0}`, `{1}` placeholders. A key missing in NL falls back
to EN.

To add a language, copy the `EN` block, rename it (e.g. `DE`), translate it and add the code
to the `-Language` `ValidateSet` in `M365AdminToolkit.ps1`.

------------------------------------------------------------------------

## ⚙ Requirements

-   PowerShell 7+ (PnP.PowerShell 3.x needs 7.4 or newer); Windows, macOS or Linux
-   ExchangeOnlineManagement 3.10.1+ and PnP.PowerShell (installed by the script)
-   An Entra ID app registration for the SharePoint tasks
-   Exchange Administrator and/or SharePoint Administrator role
    (site owner is enough for one site when you enter its full URL)

------------------------------------------------------------------------

## 🧠 Changelog

### v0.9.0 – First public release (beta)

-   One script with one menu, organized around users, mailboxes, checks and SharePoint
-   New user screen: onboarding, copy, remove, calendar clean-up and offboarding in one place
-   Offboarding wizard also removes the user's permissions on other people's calendars
-   Start animation (skip with any key or `-NoIntro`)

This project continues and replaces
[EXORightsManager](https://github.com/ksmulders/EXORightsManager),
[SPOHomeManager](https://github.com/ksmulders/SPOHomeManager) and SPOResetUniquePermissions.

------------------------------------------------------------------------

## 📄 License

[MIT](LICENSE)
