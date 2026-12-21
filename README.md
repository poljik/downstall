# Downstall

Automatic silent download and installation of the latest versions of Windows applications.

![PowerShell 5.1+](https://img.shields.io/badge/PowerShell-5.1%2B-blue)
![Windows](https://img.shields.io/badge/Windows-10%2B-0078D6)

## Features

- Always fetches the latest versions (GitHub releases, Yandex Disk, Google Drive, direct links, vendor pages)
- Skips files that are already up to date (size check)
- Silent installation with per-app arguments and post-install steps
- Tab completion for application names

## Requirements

- Windows 10+ with PowerShell 5.1 or newer
- Run as Administrator
- `soft.json` (and optionally `soft+.json`) next to the script

## Usage

```powershell
./downstall.ps1                          # download all applications (no install)
./downstall.ps1 anydesk                  # download and install one
./downstall.ps1 aimp, chrome, winrar     # several at once
./downstall.ps1 -Install aimp, chrome    # same, explicit parameter
```

Press **TAB** to list available names.

| Parameter       | Description                                  |
| --------------- | -------------------------------------------- |
| `-Install`      | Applications to process (positional)         |
| `-DownloadOnly` | Download without installing                  |
| `-InstallOnly`  | Install from already downloaded files        |

```powershell
./downstall.ps1 -DownloadOnly chrome, firefox
./downstall.ps1 -InstallOnly chrome, firefox
```

## Configuration

Create `.env` next to the script (values without quotes):

```
GITHUB_TOKEN=ghp_xxxxxxxx
```

A GitHub token (no scopes needed) raises the API limit from 60 to 5000 requests per hour.

Each entry in `soft.json` looks like this:

```json
{
  "SoftwareName": "anydesk",
  "DirectoryName": "internet/anydesk",
  "SearchPattern": "anydesk.exe",
  "DownloadUrl": "https://download.anydesk.com/AnyDesk.exe",
  "InstallArgs": "/silent"
}
```

## Notes

- Servers that do not report file size (e.g. Azure DevOps) are not re-checked: delete the local file to update it.
- Keep `.env` out of version control.
