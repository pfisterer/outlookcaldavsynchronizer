# Auto discovery

> **Status: untested alpha code.** Not yet used in production. Try it with a test Outlook profile before rolling it out.

This fork of [Outlook CalDav Synchronizer](https://github.com/aluxnimm/outlookcaldavsynchronizer) adds automatic discovery: the add-in keeps its synchronization profiles in step with the calendars and address books the server offers to the user. Calendars shared with the user later appear in Outlook on their own, renamed ones are renamed, removed ones disappear. It is the Outlook counterpart of the Thunderbird add-on [DAV Autosync](https://github.com/pfisterer/thunderbird-dav-autosync) and follows the same rules. Tested against Nextcloud; any CalDAV/CardDAV server that lists the user's collections should work.

The original add-in can discover the collections only once, in the "multiple profiles" dialog, and the user has to assign every Outlook folder by hand.

## How it works

- At Outlook start-up (after 20 seconds), then every `IntervalMinutes`, and before every "Synchronize now", the add-in looks up the user's principal, the calendar and address book home sets and lists all collections, own and shared.
- A new collection gets an Outlook folder below the default calendar, contacts or tasks folder (contact folders are shown as Outlook address books) and a profile with the add-in's Nextcloud or generic defaults. Read-only collections are synchronized from the server into Outlook only; for calendars shared with write access, Outlook acts as delegate of the owner.
- A renamed collection renames its profile, and its folder too as long as the folder still has the name auto discovery gave it.
- When the server grants or takes away write access, the profile switches between "merge in both directions" and "replicate server into Outlook" (a mode the user chose stays).
- The login of the managed profiles follows the credential source, so a password change reaches all profiles.
- Profiles created by hand are never changed. A hand-made profile for the same collection and user is taken over instead of creating a second one; its folder is never moved or removed.
- When the user deletes a managed profile in the options dialog, it is not created again as long as the server still offers the collection.
- A managed folder the user deleted is replaced by a new one.

Safety rules:

- nothing is removed when a listing fails;
- a profile is removed only after its collection was missing from `RemoveAfterMissing` consecutive successful listings;
- if the server suddenly reports no collections at all, nothing is removed;
- removing deletes the profile and moves the folder auto discovery created to Deleted Items; nothing is ever deleted on the server;
- after a rejected login the add-in stops trying with that login until it changes, so the server's brute-force protection does not lock the office IP;
- nothing is changed while the options dialog is open.

What it did is in the add-in's log (`%LOCALAPPDATA%\CalDavSynchronizer\log.txt`, lines starting with "Auto discovery"); its state is in `<profile file>.autodiscovery.xml` next to the profile file.

Only classic Outlook (Microsoft 365 Apps, Office 2016–2024) runs COM/VSTO add-ins; the "new Outlook" does not.

## Configuration

Registry values, read value by value from

1. `HKLM\SOFTWARE\Policies\CalDavSynchronizer\AutoDiscovery`
2. `HKCU\SOFTWARE\Policies\CalDavSynchronizer\AutoDiscovery`
3. `HKCU\Software\CalDavSynchronizer\AutoDiscovery`

The first key that has a value wins, so group policy overrides the user. The ADMX template in `Installer/PolicyDefinitions` (English and German) covers all values; copy it to the central store (`\\<domain>\SYSVOL\<domain>\Policies\PolicyDefinitions`).

| Value | Type | Default | Meaning |
|---|---|---|---|
| `Enabled` | DWORD | 0 | 1 switches auto discovery on |
| `ServerUrl` | SZ | – | DAV root, e.g. `https://cloud.example.org/remote.php/dav/` |
| `CredentialSource` | SZ | `outlook` | `file` or `outlook` |
| `CredentialFile` | SZ/EXPAND_SZ | – | JSON file with the login, e.g. `\\server\share$\%USERNAME%.json` |
| `CredentialUserNamePath` | SZ | `nextcloud.username` | dotted path of the user name in the file |
| `CredentialPasswordPath` | SZ | `nextcloud.password` | dotted path of the password in the file |
| `UserName` | SZ | account user name | user name for `outlook` |
| `OutlookAccount` | SZ | default account | Outlook account whose password is used |
| `IntervalMinutes` | DWORD | 15 | check interval, at least 5 |
| `RemoveAfterMissing` | DWORD | 2 | see safety rules |
| `SynchronizationIntervalMinutes` | DWORD | 15 | synchronization interval of new profiles |
| `DaysToSynchronizeInThePast`, `DaysToSynchronizeInTheFuture` | DWORD | profile defaults (60/365) | time range of new calendar profiles |
| `Calendars`, `AddressBooks`, `TaskLists` | DWORD | 1, 1, 0 | which kinds to manage |
| `IncludeShared` | DWORD | 1 | include collections shared with the user |
| `RemindersForShared` | DWORD | 1 | 0 = no reminders from calendars shared by others |
| `ExcludeCalendars`, `ExcludeAddressBooks`, `ExcludeTaskLists` | SZ (`;`-separated) or MULTI_SZ | – | patterns with `*`, matched against the last URL segment or the display name, e.g. `contact_birthdays`, `z-*-generated--*` |
| `ManagedProfilesOnly` | DWORD | 0 | 1 = only profiles auto discovery manages are kept: a hand-made profile for an offered collection is taken over whatever its user name, every other profile (other servers, Google, no URL) is removed once all listings succeeded and returned collections; its folder moves to Deleted Items unless it is a default folder, not a calendar/contact/task folder, or still used |
| `FolderSuffix` | SZ | – | appended to new folder names, e.g. ` (Nextcloud)` |

Example (Nextcloud, login from a per-user file on a share):

```reg
Windows Registry Editor Version 5.00

[HKEY_LOCAL_MACHINE\SOFTWARE\Policies\CalDavSynchronizer\AutoDiscovery]
"Enabled"=dword:00000001
"ServerUrl"="https://cloud.example.org/remote.php/dav/"
"CredentialSource"="file"
"CredentialFile"="\\\\server\\share$\\%USERNAME%.json"
"ExcludeCalendars"="contact_birthdays"
"ExcludeAddressBooks"="z-*-generated--*"
"RemindersForShared"=dword:00000000
```

with a file like `{"nextcloud": {"username": "anna", "password": "…"}}` that only the user can read. If Nextcloud requires two-factor authentication, use an app password.

Policy "Do not check for newer versions" (value `CheckForNewerVersions` = 0 under `HKCU\Software\CalDavSynchronizer`) stops the add-in from offering the original version as an update.

## Installation

The releases contain an MSI (per machine, Program Files, registers the add-in for 32- and 64-bit Outlook under HKLM) and the ADMX template. It needs the .NET Framework 4.8 and the Visual Studio 2010 Tools for Office Runtime, like the original. It has its own upgrade code: uninstall an existing original installation first.

```
msiexec /i CalDavSynchronizer-AutoDiscovery-<version>.msi /qn
```

The manifests are signed with the certificate in the repository secret `CODESIGN_PFX` (base64 PFX, password in `CODESIGN_PFX_PASSWORD`); without it the build uses a throw-away self-signed certificate.

## Building

GitHub Actions (`.github/workflows/build.yml`) builds the add-in on `windows-2022` with MSBuild, runs the auto discovery unit tests, builds the MSI with WiX 5 and, for a tag `v4.7.NNNN`, publishes a release. The original Visual Studio setup project (`CalDavSynchronizer.Setup`) is not used.
