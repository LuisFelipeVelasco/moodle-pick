# moodle-pick

An interactive command-line tool to browse Moodle courses and selectively download files, pages, external links, assignments, workshops, submissions, and forums into any local folder. Available in both English (`en_version/moodle_pick.py`) and Spanish (`es_version/moodle_pick.py`) for Windows, macOS, and Linux.

<p align="center">
  <img width="100%" alt="moodle-pick" src="moodle_pick_banner.png" />
</p>

## Objective

Most Moodle downloaders mirror entire courses into a fixed directory tree or rely on the Moodle Mobile API, which many institutions disable. `moodle-pick` takes a different approach:

- Works through standard web login and HTML parsing, so no Moodle API token is required.
- Lets you pick exactly what you need—single files, ranges, whole sections, or the latest uploads—instead of syncing everything.
- Navigates nested tabbed courses like folders, hiding empty tabs and opening leaf sections directly.
- Loads course listings quickly without resolving every file extension upfront, while letting you inspect real extensions on demand (`e -<sel>`) before downloading.
- Exports rich Moodle activities into structured local files: assignments, workshops, and submissions as folders (`instructions.md`/`submission.md`, `links.md`, attachments, and images), forums as clean Markdown with locally downloaded attachments and embedded images, pages as styled HTML, and external URLs into `links.md`.
- Includes an interactive local folder navigator (`cd`, `cd ..`, create subfolders on the fly) and only creates new folders once files are confirmed for download.

## Setup

Python 3.10 or newer is recommended.

```bash
git clone https://github.com/LuisFelipeVelasco/moodle-pick.git
cd moodle-pick
```

Create and activate the virtual environment on Windows:

```powershell
python -m venv venv
venv\Scripts\activate
```

Or on macOS/Linux (using `python3`):

```bash
python3 -m venv venv
source venv/bin/activate
```

Install the dependencies:

```bash
pip install -r requirements.txt
```

### Run from Anywhere as `moodle`

Set up a `moodle` launcher once so you can type `moodle` from any directory without activating `venv` or typing the script path (swap `en_version` for `es_version` if you prefer Spanish).

On **Windows** (PowerShell, run from inside the `moodle-pick` folder):

```powershell
$py = if (Test-Path "$PWD\venv\Scripts\python.exe") { "$PWD\venv\Scripts\python.exe" } else { (Get-Command python).Source }
New-Item -ItemType Directory -Force -Path "$env:USERPROFILE\bin" | Out-Null
@"
@echo off
"$py" "$PWD\en_version\moodle_pick.py" %*
"@ | Set-Content -Encoding Default "$env:USERPROFILE\bin\moodle.cmd"
$userPath = [Environment]::GetEnvironmentVariable("Path", "User")
if ($userPath -notlike "*$env:USERPROFILE\bin*") { [Environment]::SetEnvironmentVariable("Path", "$userPath;$env:USERPROFILE\bin", "User") }
$env:PATH += ";$env:USERPROFILE\bin"
```

On **macOS / Linux**, make sure you are inside the `moodle-pick` folder, then create the `moodle` command:

```bash
PY="$(pwd)/venv/bin/python"; [ -x "$PY" ] || PY="$(command -v python3)"
mkdir -p ~/.local/bin
printf '#!/usr/bin/env bash\nexec "%s" "%s/en_version/moodle_pick.py" "$@"\n' "$PY" "$(pwd)" > ~/.local/bin/moodle
chmod +x ~/.local/bin/moodle
```

Next, register `~/.local/bin` in your shell and reload it so the `moodle` command is recognized:

- On **Linux** (`bash`):

```bash
echo 'export PATH="$HOME/.local/bin:$PATH"' >> ~/.bashrc
source ~/.bashrc
```

- On **macOS** (`zsh`):

```bash
echo 'export PATH="$HOME/.local/bin:$PATH"' >> ~/.zshrc
source ~/.zshrc
```

Once configured, run `moodle` from any directory:

```bash
moodle
```

### Automatic Login and Configuration

On first run, `moodle-pick` automatically creates a JSON configuration file next to the script (`en_version/moodle_config.json` or `es_version/moodle_config_es.json`). Any field left as `null` is prompted interactively.

To save your Moodle URL, username, password, thread count, default download root, or per-course download folders for automatic login, launch the configuration menu:

```bash
moodle -config
```

You can also edit `en_version/moodle_config.json` directly:

```json
{
  "credentials": {
    "user": "your_username",
    "password": "your_password"
  },
  "default": {
    "base_url": "url_moodle", // e.g., https://campusvirtual.univalle.edu.co/moodle
    "download_root": null,
    "threads": 6
  },
  "courses": {}
}
```

Or `es_version/moodle_config_es.json` for the Spanish version:

```json
{
  "credenciales": {
    "usuario": "tu_usuario",
    "contrasena": "tu_contrasena"
  },
  "por_defecto": {
    "url_base": "url_moodle", // p. ej., https://campusvirtual.univalle.edu.co/moodle
    "carpeta_raiz": null,
    "hilos": 6
  },
  "cursos": {}
}
```

## Commands

| Command | Context | Description |
| --- | --- | --- |
| `-config` | CLI flag | Open the interactive menu to edit credentials, defaults (`base_url`, download root, `threads`), and per-course folders. |
| `-last -f` | CLI flag | Automatically select the last file in the chosen course/section and jump straight to folder selection. |
| `-last -f -N` | CLI flag | Automatically select the last `N` files (for example, `-last -f -3`). |
| `-last -s` | CLI flag | Automatically select all items from the last section. |
| `-last -s -N` | CLI flag | Automatically select all items from the last `N` sections (for example, `-last -s -2`). |
| `Enter` | File list / Folder navigator | Select all displayed files, or confirm the current folder as the download destination. |
| `1 2` | File list | Select specific files by their index numbers separated by spaces. |
| `1-3` | File list | Select an inclusive range of files by index (`1`, `2`, `3`). |
| `3..` | File list | Select file `3` and every file listed after it. |
| `a` | File list | Select all files inside section `[a]`. |
| `a-c` | File list | Select all files from section `[a]` through section `[c]`. |
| `b..` | File list | Select all files from section `[b]` through the last section. |
| `e -<sel>` | File list | Resolve and preview real file extensions for any selection (`e -1 2`, `e -1-4`, `e -a`, `e -b..`). |
| `cd ..` | Tabbed course / Folder navigator | Move up to the parent course tab or parent local directory. |
| `<folder name>` | Folder navigator | Navigate into a new or existing subfolder (supports nested paths like `week1/slides`; created only on download). |
| `more` / `mas` | Course list | Show enrolled courses outside the current semester view. |
| `courses` / `cursos` | Any prompt | Jump directly back to the course list (or return to current-semester courses from `more`). |
| `back` / `atras` | Nested menus | Return to the previous menu or view. |
| `none` | `-config` prompts | Clear an optional setting (credential, default root, or per-course folder) back to `null`. |
| `1` | Post-download menu | Open the destination folder in the system file manager (Windows Explorer, macOS Finder, or Linux/WSL). |
| `exit` / `salir` | Any prompt | Clear in-memory caches and session cookies and quit the program. |

## References

moodle_pick has features inspired on the following repositories:

- moodle-resource-downloader - by : subhamonsey (Subhamon Supantha) : A Python web crawler that logs into Moodle via its login URL and scrapes course pages to download course files directly into the current working directory. Inspired moodle-pick's session-based web login and direct HTML course scraping without requiring Moodle Mobile API tokens, as well as running from any working directory . [https://github.com/subhamonsey/moodle-resource-downloader](https://github.com/subhamonsey/moodle-resource-downloader)
- Moodle-DL - by : C0D3D3V : A Python CLI application that downloads and organizes course content from Moodle using a JSON configuration file and interactive setup wizard across many Moodle activity types. Inspired moodle-pick's JSON configuration layout, interactive `-config` workflow, per-course custom download roots, and support for structured Moodle activities such as assignments, forums, workshops, submissions, pages, and external links . [https://github.com/C0D3D3V/Moodle-DL](https://github.com/C0D3D3V/Moodle-DL)
