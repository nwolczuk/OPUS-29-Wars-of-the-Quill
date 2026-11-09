# OPUS backup script
## Google Drive → ZIP / TAR.GZ → SFTP

A Python 3.10+ command-line tool for **on-demand** use on Windows and Linux. It recursively downloads a Google Drive folder and supports three commands:

- `download` — download a folder and its subfolders to a local directory, without creating an archive or using SFTP;
- `archive` — download a folder and create a local ZIP or TAR.GZ archive;
- `run` — download a folder, compress it, and upload the archive to a remote server via SFTP.

Each archive includes the root folder and its full directory tree. Existing output paths are not overwritten. Archive names include a UTC timestamp and a random identifier. SFTP uploads initially use a temporary `.part-...` filename, which is renamed only after the transfer has completed and the remote file size has been checked.

## 1. Set up Python

Place `opus_backup.py` and `requirements.txt` in the same directory.

**Windows (PowerShell):**

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

**Linux:**

```bash
python3 -m venv .venv
./.venv/bin/python -m pip install -r requirements.txt
```

The following examples use `python`. If needed, replace it with `py -3`, `.\.venv\Scripts\python.exe`, or `./.venv/bin/python`, depending on your environment.

## 2. Configure Google Drive access

1. Open [Google Cloud Console](https://console.cloud.google.com/) and select or create a project.
2. Enable the **Google Drive API** for that project.
3. Configure **Google Auth Platform** (Branding and Audience). For initial testing with a personal account, you can select `External` and add your email address under **Test users**; Google Workspace organizations may be able to select `Internal`.
4. In **Google Auth Platform → Clients**, create an OAuth client of type **Desktop app**.
5. Download its JSON file and save it as `credentials.json` alongside the script.
6. On the first execution, the script opens a browser for Google sign-in and consent to **read-only Google Drive access**. It saves the authorization details to `token.json`. Later executions reuse or refresh this token when possible.

**Note:** An `External` OAuth app in `Testing` status may issue refresh tokens that expire after **7 days**, depending on Google's current policies. You may have to sign in again. For operation on a headless Linux server, plan a suitable OAuth workflow in advance; the built-in interactive sign-in requires a browser.

### Find the folder ID

For a URL such as:

`https://drive.google.com/drive/folders/ABC123xyz`

The folder ID is `ABC123xyz`. The signed-in Google account must be able to access the source content. Folders located on shared drives are also supported, provided the account has the necessary permissions.

## 3. Test a download without SFTP

```bash
python opus_backup.py download --folder-id ABC123xyz --output-dir ./download_test
```

Example directory structure:

```text
download_test/
└── MyDriveFolder/
    ├── report.docx
    ├── spreadsheet.xlsx
    ├── photo.jpg
    └── Subfolder/
        └── another_file.pdf
```

The script does not overwrite an existing destination folder. Use a new `--output-dir` for another test or manually remove the previous output.

### Test archive creation without SFTP

```bash
python opus_backup.py archive --folder-id ABC123xyz --output-dir ./archives --format zip
```

To create TAR.GZ instead:

```bash
python opus_backup.py archive --folder-id ABC123xyz --output-dir ./archives --format tar.gz
```

## 4. Configure the SFTP connection

**SSH key authentication** is preferred. The server's trusted host key must already be available in `~/.ssh/known_hosts`, or be supplied using `--known-hosts`. **The script does not automatically trust unknown server keys.**

You can establish an initial SSH connection from the computer that will run the script:

```bash
ssh -p 22 backup@sftp.example.com
```

Before accepting a new server host key, verify its fingerprint with the server administrator. On Windows, you can use the built-in OpenSSH client. Alternatively, provide an existing trusted host-key file with `--known-hosts`.

Example SFTP settings: host `sftp.example.com`, port `22`, user `backup`, destination `/home/backup/drive-archives`. The script creates missing remote directories if the account has permission. **Remote paths use POSIX `/` separators even when the client runs on Windows.**

**Windows (PowerShell) — SSH key:**

```powershell
$env:SFTP_HOST = "sftp.example.com"
$env:SFTP_USER = "backup"
$env:SFTP_KEY_FILE = "$HOME\.ssh\id_ed25519"

python opus_backup.py run --folder-id ABC123xyz --remote-dir /home/backup/drive-archives --keep-archive-dir .\archives
```

**Linux — SSH key:**

```bash
export SFTP_HOST="sftp.example.com"
export SFTP_USER="backup"
export SFTP_KEY_FILE="$HOME/.ssh/id_ed25519"

python3 opus_backup.py run --folder-id ABC123xyz --remote-dir /home/backup/drive-archives --keep-archive-dir ./archives
```

If your SSH agent already provides the correct key, `SFTP_KEY_FILE` may not be necessary. For an encrypted private key, you can set `SFTP_KEY_PASSPHRASE` or use an SSH agent.

**Alternative: SFTP password authentication.** Set `SFTP_PASSWORD` as an environment variable for the current session. Do not embed passwords in the script.

```powershell
# PowerShell: example only; avoid saving secrets in scripts or shell history.
$env:SFTP_PASSWORD = "YOUR_PASSWORD"
```

```bash
# Linux: read the password without echoing it to the terminal.
read -rs SFTP_PASSWORD && export SFTP_PASSWORD
```

You can also supply the connection settings directly as CLI arguments:

```bash
python opus_backup.py run --folder-id ABC123xyz --host sftp.example.com --port 22 --user backup --remote-dir /home/backup/drive-archives
```

`--keep-archive-dir` is optional. Without it, temporary files are removed after the operation or after an error; the remote archive remains after a successful upload. With it, a local archive is saved **before upload**, allowing you to reuse it manually if SFTP fails.

## 5. Additional options and data protection

```bash
python opus_backup.py --help
python opus_backup.py run --help
python opus_backup.py --verbose download --folder-id ABC123xyz --output-dir ./download_test
```

- `--format zip|tar.gz` — compression format for `archive` and `run`; ZIP by default.
- `--credentials` and `--token` — custom paths for the OAuth credential and token files.
- `--skip-unsupported` — skip Google Drive shortcuts and unsupported Google file types, and report the number of skipped items. Without this option, the operation **fails rather than silently producing an incomplete copy**.
- `--known-hosts` — path to an additional SSH known-hosts file.
- `--verbose` — log each file and folder; place this global option **before** the command (`download`, `archive`, or `run`).

Google Docs, Google Sheets, and Google Slides are exported as **DOCX**, **XLSX**, and **PPTX**, respectively. Google Drawings are exported as PNG, and Apps Script projects as JSON. Regular files retain their native format. Google Drive `files.export` is limited to **10 MB of exported content**; exceeding the limit causes an error. Shortcuts and certain native Google file types, such as Forms, are not downloaded by default. Source files can change during a transfer: the result is **not an atomic snapshot** of Google Drive.

File names containing characters invalid on Windows are normalized. When different source names resolve to the same local filename (for example, `A.txt` and `a.txt`), the script stops with an error. Empty folders are preserved. Chunked downloading reduces memory consumption, but you still need enough disk space for the downloaded folder and its archive.

**Security:** Never publish `credentials.json`, `token.json`, private SSH keys, or archives containing sensitive information. The included `.gitignore` excludes OAuth files. SFTP encrypts data **in transit**, but does not encrypt the stored archive on the remote server. For sensitive datasets, consider adding `age` or GPG encryption before upload.


## Limitations

The script does not provide resumable transfers, incremental synchronization, remote cryptographic checksums, or Google Drive shortcut resolution. Every execution downloads the entire source folder again. Large folders require adequate disk space. For unattended runs on a headless server, configure a reliable OAuth authorization process separately.
