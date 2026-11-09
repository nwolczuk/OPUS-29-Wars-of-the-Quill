#!/usr/bin/env python3
"""Download a Google Drive folder, create an archive, and upload it via SFTP.

Python 3.10+. Commands: download, archive, run. See README.md.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from datetime import datetime, timezone
import logging
import os
from pathlib import Path
import posixpath
import re
import shutil
import stat
import sys
import tarfile
import tempfile
import uuid
import zipfile


LOG = logging.getLogger("opus_backup")
SCOPES = ["https://www.googleapis.com/auth/drive.readonly"]
FOLDER_MIME = "application/vnd.google-apps.folder"
SHORTCUT_MIME = "application/vnd.google-apps.shortcut"
GOOGLE_MIME_PREFIX = "application/vnd.google-apps."
EXPORT_FORMATS = {
    "application/vnd.google-apps.document": (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document", ".docx"
    ),
    "application/vnd.google-apps.spreadsheet": (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx"
    ),
    "application/vnd.google-apps.presentation": (
        "application/vnd.openxmlformats-officedocument.presentationml.presentation", ".pptx"
    ),
    "application/vnd.google-apps.drawing": ("image/png", ".png"),
    "application/vnd.google-apps.script": (
        "application/vnd.google-apps.script+json", ".json"
    ),
}
RESERVED_WINDOWS_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


class UnsupportedDriveItem(RuntimeError):
    """A Google Drive item cannot be downloaded with a supported method."""


@dataclass
class DownloadStats:
    files: int = 0
    folders: int = 0
    skipped: int = 0
    bytes_downloaded: int = 0


def safe_name(original: str) -> str:
    """Replace characters unsafe on Windows/Linux without creating path components."""
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", original).rstrip(" .")
    if not name:
        name = "unnamed"
    if name.split(".", 1)[0].upper() in RESERVED_WINDOWS_NAMES:
        name = "_" + name
    return name


def exported_name(item: dict) -> str:
    name = safe_name(item["name"])
    format_info = EXPORT_FORMATS.get(item["mimeType"])
    if format_info:
        extension = format_info[1]
        if not name.casefold().endswith(extension.casefold()):
            name += extension
    return name


def credentials_service(credentials_file: Path, token_file: Path):
    """Use browser-based OAuth initially and refresh the stored token when possible."""
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build

    creds = None
    if token_file.exists():
        creds = Credentials.from_authorized_user_file(str(token_file), SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
            except Exception:
                LOG.warning("Token refresh failed. Starting a new OAuth login.")
                creds = None
        if not creds or not creds.valid:
            if not credentials_file.is_file():
                raise FileNotFoundError(
                    f"Missing {credentials_file}. Download OAuth credentials for a Desktop app "
                    "from Google Cloud Console."
                )
            flow = InstalledAppFlow.from_client_secrets_file(str(credentials_file), SCOPES)
            creds = flow.run_local_server(port=0)
        token_file.parent.mkdir(parents=True, exist_ok=True)
        # Store the OAuth token with mode 0600 on POSIX systems.
        fd = os.open(str(token_file), os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(creds.to_json())
        if os.name != "nt":
            token_file.chmod(0o600)
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def get_source_folder(service, folder_id: str) -> dict:
    meta = service.files().get(
        fileId=folder_id,
        supportsAllDrives=True,
        fields="id,name,mimeType,driveId",
    ).execute(num_retries=3)
    if meta.get("mimeType") != FOLDER_MIME:
        raise ValueError("The supplied --folder-id does not identify a Google Drive folder.")
    return meta


def list_children(service, folder_id: str, drive_id: str | None):
    """List all child items, including results beyond the first page."""
    token = None
    # Escape folder IDs for the Google Drive query syntax.
    escaped_id = folder_id.replace("\\", "\\\\").replace("'", "\\'")
    while True:
        params = {
            "q": f"'{escaped_id}' in parents and trashed = false",
            "spaces": "drive",
            "pageSize": 1000,
            "pageToken": token,
            "supportsAllDrives": True,
            "includeItemsFromAllDrives": True,
            "fields": "nextPageToken,incompleteSearch,files(id,name,mimeType,size)",
        }
        if drive_id:
            params.update(corpora="drive", driveId=drive_id)
        else:
            params.update(corpora="user")
        response = service.files().list(**params).execute(num_retries=3)
        if response.get("incompleteSearch"):
            raise RuntimeError("Google Drive returned incomplete search results.")
        yield from response.get("files", [])
        token = response.get("nextPageToken")
        if not token:
            break


def media_to_path(request, target: Path) -> int:
    """Download in chunks without loading the entire file into memory."""
    from googleapiclient.http import MediaIoBaseDownload

    with target.open("wb") as handle:
        downloader = MediaIoBaseDownload(handle, request, chunksize=4 * 1024 * 1024)
        done = False
        while not done:
            _, done = downloader.next_chunk(num_retries=3)
    return target.stat().st_size


def download_tree(
    service,
    folder_id: str,
    destination: Path,
    drive_id: str | None,
    stats: DownloadStats,
    skip_unsupported: bool,
) -> None:
    """Recreate the directory tree recursively; stop on filename collisions."""
    stats.folders += 1
    used_names: set[str] = set()
    for item in list_children(service, folder_id, drive_id):
        mime = item["mimeType"]
        if mime == SHORTCUT_MIME or (
            mime.startswith(GOOGLE_MIME_PREFIX)
            and mime != FOLDER_MIME
            and mime not in EXPORT_FORMATS
        ):
            description = f"{item['name']} (type: {mime})"
            if skip_unsupported:
                stats.skipped += 1
                LOG.warning("Skipped unsupported item: %s", description)
                continue
            raise UnsupportedDriveItem(
                f"Cannot export: {description}. "
                "Use --skip-unsupported to explicitly skip unsupported items."
            )

        filename = exported_name(item)
        collision_key = filename.casefold()
        if collision_key in used_names:
            raise RuntimeError(
                f"Filename collision in {destination}: {filename}. "
                "Google Drive permits names that conflict on the local filesystem."
            )
        used_names.add(collision_key)
        target = destination / filename
        if target.exists():
            raise FileExistsError(f"Destination path already exists: {target}")

        if mime == FOLDER_MIME:
            target.mkdir()
            LOG.info("Folder: %s", target)
            download_tree(service, item["id"], target, drive_id, stats, skip_unsupported)
        else:
            if mime in EXPORT_FORMATS:
                export_mime = EXPORT_FORMATS[mime][0]
                request = service.files().export_media(fileId=item["id"], mimeType=export_mime)
            else:
                request = service.files().get_media(fileId=item["id"], supportsAllDrives=True)
            size = media_to_path(request, target)
            stats.files += 1
            stats.bytes_downloaded += size
            LOG.info("File: %s (%d bytes)", target, size)


def download_to(service, meta: dict, output_dir: Path, skip_unsupported: bool) -> tuple[Path, DownloadStats]:
    """Finalize a successful download by renaming the staging directory."""
    output_dir.mkdir(parents=True, exist_ok=True)
    folder_name = safe_name(meta["name"])
    final = output_dir / folder_name
    if final.exists():
        raise FileExistsError(
            f"Folder {final} already exists. Choose a different --output-dir "
            "(the script does not overwrite existing files)."
        )
    with tempfile.TemporaryDirectory(prefix=".gdrive-staging-", dir=output_dir) as temp:
        staging = Path(temp) / folder_name
        staging.mkdir()
        stats = DownloadStats()
        download_tree(
            service, meta["id"], staging, meta.get("driveId"), stats, skip_unsupported
        )
        if final.exists():
            raise FileExistsError(f"Destination folder appeared during download: {final}")
        staging.rename(final)
    return final, stats


def archive_name(folder_name: str, fmt: str) -> str:
    now = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    short_uuid = uuid.uuid4().hex[:8]
    return f"{safe_name(folder_name)}_{now}_{short_uuid}.{fmt}"


def create_archive(root: Path, archive_file: Path, fmt: str) -> None:
    """Preserve the source folder name and empty directories in the archive."""
    if fmt == "zip":
        with zipfile.ZipFile(
            archive_file, "w", compression=zipfile.ZIP_DEFLATED,
            compresslevel=6, allowZip64=True
        ) as archive:
            archive.write(root, arcname=root.name + "/")
            for path in sorted(root.rglob("*")):
                arcname = path.relative_to(root.parent).as_posix()
                if path.is_dir():
                    arcname += "/"
                archive.write(path, arcname=arcname)
    elif fmt == "tar.gz":
        with tarfile.open(archive_file, "w:gz") as archive:
            archive.add(root, arcname=root.name)
    else:
        raise ValueError(f"Unsupported archive format: {fmt}")
    LOG.info("Archive created: %s (%d bytes)", archive_file, archive_file.stat().st_size)


def ensure_remote_directory(sftp, remote_dir: str) -> str:
    """Create missing remote directories using POSIX path syntax."""
    if not remote_dir or "\\" in remote_dir or any(part == ".." for part in remote_dir.split("/")):
        raise ValueError("--remote-dir must be a POSIX path without '..' or Windows backslashes.")
    norm = posixpath.normpath(remote_dir)
    current = "/" if norm.startswith("/") else "."
    for component in norm.split("/"):
        if component in ("", "."):
            continue
        current = posixpath.join(current, component)
        try:
            attributes = sftp.stat(current)
        except OSError as exc:
            if getattr(exc, "errno", None) != 2:
                raise
            sftp.mkdir(current)
        else:
            if not stat.S_ISDIR(attributes.st_mode):
                raise NotADirectoryError(f"Remote path is not a directory: {current}")
    return current


def upload_sftp(
    archive_file: Path,
    host: str,
    port: int,
    user: str,
    remote_dir: str,
    key_file: str | None,
    known_hosts: str | None,
) -> str:
    """Upload to a temporary file, verify size, then rename on completion."""
    import paramiko

    ssh = paramiko.SSHClient()
    ssh.load_system_host_keys()  # ~/.ssh/known_hosts (Windows and Linux)
    if known_hosts:
        ssh.load_host_keys(str(Path(known_hosts).expanduser()))
    ssh.set_missing_host_key_policy(paramiko.RejectPolicy())
    options = {
        "hostname": host,
        "port": port,
        "username": user,
        "timeout": 30,
        "auth_timeout": 30,
        "banner_timeout": 30,
        "allow_agent": True,
        "look_for_keys": True,
    }
    if key_file:
        options["key_filename"] = str(Path(key_file).expanduser())
    if os.environ.get("SFTP_PASSWORD"):
        options["password"] = os.environ["SFTP_PASSWORD"]
    if os.environ.get("SFTP_KEY_PASSPHRASE"):
        options["passphrase"] = os.environ["SFTP_KEY_PASSPHRASE"]

    try:
        ssh.connect(**options)
        with ssh.open_sftp() as sftp:
            directory = ensure_remote_directory(sftp, remote_dir)
            final = posixpath.join(directory, archive_file.name)
            temporary = final + ".part-" + uuid.uuid4().hex[:8]
            try:
                LOG.info("Uploading via SFTP: %s:%s", host, temporary)
                sftp.put(str(archive_file), temporary, confirm=True)
                local_size = archive_file.stat().st_size
                remote_size = sftp.stat(temporary).st_size
                if local_size != remote_size:
                    raise OSError(
                        f"SFTP file size mismatch: local {local_size} bytes, "
                        f"remote {remote_size} bytes."
                    )
                sftp.rename(temporary, final)
                LOG.info("Upload completed: %s:%s (%d bytes)", host, final, local_size)
            except Exception:
                try:
                    sftp.remove(temporary)
                except OSError:
                    pass
                raise
            return final
    finally:
        ssh.close()


def add_drive_arguments(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--folder-id", required=True, help="Folder ID from a Google Drive URL")
    parser.add_argument(
        "--credentials", type=Path, default=Path("credentials.json"),
        help="Desktop app OAuth credentials file (default: credentials.json)"
    )
    parser.add_argument(
        "--token", type=Path, default=Path("token.json"),
        help="OAuth token file (default: token.json)"
    )
    parser.add_argument(
        "--skip-unsupported", action="store_true",
        help="Skip shortcuts and unsupported Google files (default: fail)"
    )


def make_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Google Drive to local folder / ZIP / SFTP (Windows and Linux)"
    )
    parser.add_argument("--verbose", action="store_true", help="Show individual file and folder operations")
    subs = parser.add_subparsers(dest="command", required=True)

    download = subs.add_parser("download", help="Download a folder locally without ZIP or SFTP")
    add_drive_arguments(download)
    download.add_argument(
        "--output-dir", type=Path, required=True,
        help="Parent directory for the downloaded folder (no overwrites)"
    )

    archive = subs.add_parser("archive", help="Download and create a local archive")
    add_drive_arguments(archive)
    archive.add_argument("--output-dir", type=Path, required=True)
    archive.add_argument("--format", choices=("zip", "tar.gz"), default="zip")

    run = subs.add_parser("run", help="Download, compress, and upload via SFTP")
    add_drive_arguments(run)
    run.add_argument("--format", choices=("zip", "tar.gz"), default="zip")
    run.add_argument("--host", default=os.getenv("SFTP_HOST"), help="SFTP hostname / SFTP_HOST")
    run.add_argument("--port", type=int, default=os.getenv("SFTP_PORT", "22"))
    run.add_argument("--user", default=os.getenv("SFTP_USER"), help="SFTP username / SFTP_USER")
    run.add_argument("--remote-dir", required=True, help="Remote directory, e.g. /backups/drive")
    run.add_argument("--key-file", default=os.getenv("SFTP_KEY_FILE"),
                     help="SSH private key / SFTP_KEY_FILE")
    run.add_argument("--known-hosts", default=os.getenv("SFTP_KNOWN_HOSTS"),
                     help="Optional known_hosts file / SFTP_KNOWN_HOSTS")
    run.add_argument("--keep-archive-dir", type=Path,
                     help="Keep an additional local copy of the archive in this directory")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = make_parser()
    args = parser.parse_args(argv)
    logging.basicConfig(
        level=logging.INFO if args.verbose else logging.WARNING,
        format="%(levelname)s: %(message)s",
    )
    if args.command == "run" and (not args.host or not args.user):
        parser.error("The run command requires --host and --user (or SFTP_HOST/SFTP_USER).")
    if args.command == "run" and not 1 <= args.port <= 65535:
        parser.error("SFTP port must be between 1 and 65535.")
    if args.command == "run" and ("\\" in args.remote_dir or ".." in args.remote_dir.split("/")):
        parser.error("--remote-dir must be a POSIX path without '..' or Windows backslashes.")

    try:
        service = credentials_service(args.credentials, args.token)
        meta = get_source_folder(service, args.folder_id)
        LOG.warning("Google Drive source: %s (ID: %s)", meta["name"], meta["id"])

        if args.command == "download":
            final, stats = download_to(
                service, meta, args.output_dir.expanduser(), args.skip_unsupported
            )
            print(f"Downloaded to: {final.resolve()}")
        else:
            with tempfile.TemporaryDirectory(prefix="gdrive-sftp-") as temp:
                workdir = Path(temp)
                root = workdir / safe_name(meta["name"])
                root.mkdir()
                stats = DownloadStats()
                download_tree(
                    service, meta["id"], root, meta.get("driveId"),
                    stats, args.skip_unsupported
                )
                archive_path = workdir / archive_name(meta["name"], args.format)
                create_archive(root, archive_path, args.format)

                if args.command == "archive":
                    output = args.output_dir.expanduser()
                    output.mkdir(parents=True, exist_ok=True)
                    local_path = output / archive_path.name
                    if local_path.exists():
                        raise FileExistsError(f"Archive already exists: {local_path}")
                    shutil.copy2(archive_path, local_path)
                    print(f"Local archive: {local_path.resolve()}")
                else:
                    # Keep a local copy BEFORE uploading, so a failed SFTP transfer
                    # does not require downloading the Google Drive folder again.
                    if args.keep_archive_dir:
                        local_dir = args.keep_archive_dir.expanduser()
                        local_dir.mkdir(parents=True, exist_ok=True)
                        kept = local_dir / archive_path.name
                        if kept.exists():
                            raise FileExistsError(f"Local archive already exists: {kept}")
                        shutil.copy2(archive_path, kept)
                        print(f"Local copy: {kept.resolve()}")
                    remote_path = upload_sftp(
                        archive_path, args.host, args.port, args.user, args.remote_dir,
                        args.key_file, args.known_hosts
                    )
                    print(f"Uploaded to: {args.host}:{remote_path} (port {args.port})")

        print(
            f"Summary: {stats.folders} folders, {stats.files} files, "
            f"{stats.bytes_downloaded} bytes downloaded, {stats.skipped} skipped."
        )
        if stats.skipped:
            print("WARNING: Unsupported items were skipped (--skip-unsupported).")
        return 0
    except KeyboardInterrupt:
        print("Interrupted by user.", file=sys.stderr)
        return 130
    except Exception as exc:
        LOG.error("Operation failed: %s", exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())
