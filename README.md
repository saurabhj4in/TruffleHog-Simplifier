<div align="center">

# 🔍 TruffleHog Scanner

```
  ████████╗██████╗ ██╗   ██╗███████╗███████╗██╗     ███████╗██╗  ██╗ ██████╗  ██████╗
  ╚══██╔══╝██╔══██╗██║   ██║██╔════╝██╔════╝██║     ██╔════╝██║  ██║██╔═══██╗██╔════╝
     ██║   ██████╔╝██║   ██║█████╗  █████╗  ██║     █████╗  ███████║██║   ██║██║  ███╗
     ██║   ██╔══██╗██║   ██║██╔══╝  ██╔══╝  ██║     ██╔══╝  ██╔══██║██║   ██║██║   ██║
     ██║   ██║  ██║╚██████╔╝██║     ██║     ███████╗███████╗██║  ██║╚██████╔╝╚██████╔╝
     ╚═╝   ╚═╝  ╚═╝ ╚═════╝ ╚═╝     ╚═╝     ╚══════╝╚══════╝╚═╝  ╚═╝ ╚═════╝  ╚═════╝

███████╗ ██████╗ █████╗ ███╗   ██╗███╗   ██╗███████╗██████╗
██╔════╝██╔════╝██╔══██╗████╗  ██║████╗  ██║██╔════╝██╔══██╗
███████╗██║     ███████║██╔██╗ ██║██╔██╗ ██║█████╗  ██████╔╝
╚════██║██║     ██╔══██║██║╚██╗██║██║╚██╗██║██╔══╝  ██╔══██╗
███████║╚██████╗██║  ██║██║ ╚████║██║ ╚████║███████╗██║  ██║
╚══════╝ ╚═════╝╚═╝  ╚═╝╚═╝  ╚═══╝╚═╝  ╚═══╝╚══════╝╚═╝  ╚═╝
```

**GitHub Organisation Secret Scanner · Powered by TruffleHog v3+**

*Scan every repo across your GitHub orgs — find leaked secrets, API keys, and credentials before attackers do.*

![Python](https://img.shields.io/badge/Python-3.9%2B-3776AB?style=flat-square&logo=python&logoColor=white)
![TruffleHog](https://img.shields.io/badge/TruffleHog-v3%2B-EF3B2D?style=flat-square)
![GitHub CLI](https://img.shields.io/badge/GitHub_CLI-required-181717?style=flat-square&logo=github)
![Rich](https://img.shields.io/badge/Rich-Terminal_UI-7B2FBE?style=flat-square)
![Excel](https://img.shields.io/badge/Excel-Export-217346?style=flat-square&logo=microsoft-excel&logoColor=white)

</div>

---

## ✨ What it does

Automates TruffleHog secret scanning across every repository in one or more GitHub organisations. For each repo it:

1. **Fetches** the full repository list via the `gh` CLI
2. **Scans** each repo with `trufflehog git` and saves raw JSON output
3. **Repairs** malformed JSON output automatically
4. **Exports** all findings to a timestamped Excel workbook — one sheet per repo plus a consolidated summary

Results are displayed live in a colour-coded Rich terminal UI and every run is resumable — repos with existing cached JSON are skipped automatically.

---

## 📋 Quick reference

| | Detail |
|---|---|
| **Script** | `trufflehog_scanner.py` |
| **Language** | Python 3.9+ |
| **External tools** | TruffleHog v3+, GitHub CLI (`gh`) |
| **Python packages** | `pandas`, `openpyxl`, `rich` |
| **Output** | `YYYY-MM-DD_<org>_Full_Report.xlsx` |
| **Default orgs** | `carter-rmn`, `shyftlabs` (configurable) |

---

## ⚙️ Prerequisites

### 1 · Python 3.9+

```bash
python3 --version   # must be 3.9 or higher
```

> 💡 On macOS and Linux, use `python3` explicitly if `python` resolves to Python 2.

---

### 2 · TruffleHog v3+

TruffleHog is the core scanning engine.

```bash
# macOS
brew install trufflesecurity/trufflehog/trufflehog

# Linux
curl -sSfL https://raw.githubusercontent.com/trufflesecurity/trufflehog/main/scripts/install.sh \
  | sh -s -- -b /usr/local/bin

# Windows — download latest binary from:
# https://github.com/trufflesecurity/trufflehog/releases
```

Verify:
```bash
trufflehog --version   # should show v3.x.x
```

---

### 3 · GitHub CLI (`gh`)

The `gh` CLI enumerates repositories inside each organisation.

```bash
# macOS
brew install gh

# Ubuntu / Debian
sudo apt install gh

# Fedora / RHEL
sudo dnf install gh
```

Authenticate once:
```bash
gh auth login
```

> 📝 Select **GitHub.com** and **HTTPS** when prompted. The token requires at least **read** access to organisation repositories.

---

## 🚀 Installation

### Step 1 — Place the script

```bash
mkdir trufflehog-scanner
cd trufflehog-scanner
# copy trufflehog_scanner.py and requirements.txt here
```

### Step 2 — Create a virtual environment

```bash
python3 -m venv venv

# Activate — macOS / Linux
source venv/bin/activate

# Activate — Windows
venv\Scripts\activate
```

### Step 3 — Install Python dependencies

```bash
pip install -r requirements.txt
```

### Step 4 — Verify everything

```bash
python3 --version          # 3.9+
trufflehog --version       # v3+
gh --version
pip show pandas openpyxl rich
```

---

## 📦 requirements.txt

```text
pandas>=2.0.0      # Data normalisation and Excel export
openpyxl>=3.1.0    # xlsx writing backend used by pandas
rich>=13.7.0       # Styled terminal output, progress bars, panels, tables
```

> ⚠️ `tqdm` is **not** required — it was replaced entirely by Rich's `Progress` component.

---

## 🔧 Configuration

Open `trufflehog_scanner.py` and edit the block near the top:

```python
# ── Configuration ────────────────────────────────────────────────
TOOL_NAME      = "TruffleHog Scanner"
ORGANIZATIONS  = ["carter-rmn", "shyftlabs"]   # default orgs
TRUFFLEHOG_BIN = "trufflehog"                  # full path if not on PATH
```

| Setting | Description |
|---|---|
| `ORGANIZATIONS` | List of GitHub org names scanned when `--org` is not passed on the command line. Add or remove orgs freely. |
| `TRUFFLEHOG_BIN` | Set to the absolute path (e.g. `/usr/local/bin/trufflehog`) if the binary is not on your PATH. |

---

## ▶️ Running the script

### Scan all configured orgs

```bash
python trufflehog_scanner.py
```

Runs TruffleHog against every repository in every org listed in `ORGANIZATIONS`.

---

### What the pipeline does

```
1  📋  Fetch repos  — calls  gh repo list <org>  for each organisation
2  🔍  Scan         — runs   trufflehog git <url> --json  per repo
                     saves raw output to  JSON_<org>/<repo>.json
                     skips repos whose JSON already exists (unless --force)
3  🔧  Parse        — each output file is parsed and auto-repaired if malformed
4  📊  Export       — findings written to  YYYY-MM-DD_<org>_Full_Report.xlsx
                     one sheet per repo + consolidated  SUMMARY_<org>  sheet
```

---

## 📁 Output files

| File / Folder | Description |
|---|---|
| `JSON_<org>/` | Raw TruffleHog JSON, one file per repo. Kept between runs to enable resumption. |
| `YYYY-MM-DD_<org>_Full_Report.xlsx` | Final report — one sheet per repo plus a `SUMMARY_<org>` sheet. |

### Summary sheet columns

| Column | Description |
|---|---|
| `DetectorName` | Type of secret detected (e.g. AWS, GitHub token) |
| `DetectorDescription` | Human-readable description of the detector |
| `Raw` / `RawV2` | Raw secret value found in the codebase |
| `Redacted` | Partially masked secret for safe sharing |
| `SourceMetadata.Data.Git.file` | File path where the secret was found |
| `Commit_Link_Custom` | Direct clickable link to the commit on GitHub |
| `Repository` | Source repository name |

---

## 🎯 Selective scanning

Three optional flags let you narrow exactly what gets scanned — combine them freely.

| Flag | Syntax | Description |
|---|---|---|
| `--org` | `--org <name>` | Scan a single org. Repeat the flag for multiple orgs. Overrides `ORGANIZATIONS` in the script. |
| `--repos` | `--repos r1,r2,...` | Comma-separated repo names to scan within the org(s). All others are skipped. |
| `--force` | `--force` | Ignore cached JSON and re-scan every repo in scope from scratch. |

### Examples

```bash
# Scan all configured orgs (default)
python trufflehog_scanner.py

# Scan a single org
python trufflehog_scanner.py --org carter-rmn

# Scan multiple specific orgs
python trufflehog_scanner.py --org carter-rmn --org shyftlabs

# Scan specific repos within an org
python trufflehog_scanner.py --org carter-rmn --repos api-service,auth-service

# Scan a single repo
python trufflehog_scanner.py --org carter-rmn --repos api-service

# Force re-scan of everything (ignore cache)
python trufflehog_scanner.py --force

# Most targeted — one org, specific repos, fresh scan
python trufflehog_scanner.py \
  --org carter-rmn \
  --repos api-service,auth-service \
  --force

# Show built-in help
python trufflehog_scanner.py --help
```

> 💡 Use `--repos` when you only need to re-check a handful of repos after a code push, without waiting for a full org scan.

---

## ♻️ Resuming an interrupted scan

Re-running is safe. Any repo whose JSON file already exists and is non-empty is **skipped automatically**:

```bash
python trufflehog_scanner.py   # previously scanned repos are skipped
```

Use `--force` to override this behaviour and re-scan everything from scratch.

---

## 🛠️ Troubleshooting

<details>
<summary><strong>trufflehog: command not found</strong></summary>

Install TruffleHog and ensure it is on PATH, or set `TRUFFLEHOG_BIN` in the script to the full binary path:

```python
TRUFFLEHOG_BIN = "/usr/local/bin/trufflehog"
```
</details>

<details>
<summary><strong>gh: command not found</strong></summary>

Install the GitHub CLI and authenticate before running:

```bash
brew install gh   # macOS
gh auth login
```
</details>

<details>
<summary><strong>No repositories found for &lt;org&gt;</strong></summary>

Your token lacks org read permissions. Re-run `gh auth login` and grant organisation access when prompted.
</details>

<details>
<summary><strong>Timeout: &lt;repo&gt;</strong></summary>

The repo exceeded the 20-minute scan limit. Simply re-run the script — it resumes from where it left off and skips already-scanned repos.
</details>

<details>
<summary><strong>Broken JSON: &lt;repo&gt;</strong></summary>

TruffleHog produced unparseable output for that repo. It is skipped in the Excel report but the raw file is kept in `JSON_<org>/` for manual inspection.
</details>

<details>
<summary><strong>No valid scan data to export</strong></summary>

All repos returned no findings or empty JSON files. Inspect the `JSON_<org>/` directory manually to confirm scans ran correctly.
</details>

<details>
<summary><strong>"Repos not found" warning with --repos</strong></summary>

One or more names in `--repos` do not match any repo in the org. Check spelling — repo names are case-sensitive.
</details>

---

## 📁 Project structure

```
trufflehog-scanner/
│
├── 🐍  trufflehog_scanner.py   ← main script
├── 📦  requirements.txt
├── 📖  README.md
│
├── JSON_carter-rmn/            ← raw scan output (auto-created)
│   ├── api-service.json
│   ├── auth-service.json
│   └── ...
│
├── JSON_shyftlabs/             ← raw scan output (auto-created)
│   └── ...
│
└── 2025-05-12_carter-rmn_Full_Report.xlsx   ← Excel report (auto-created)
```

---

<div align="center">

🐍 Python · 🎨 Rich · 🔍 TruffleHog v3+ · 🐙 GitHub CLI

</div>
