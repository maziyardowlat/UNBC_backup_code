"""
NHG Data Backup Script
======================

Creates timestamped, compressed (.zip) backups of NHG OneDrive folders, along
with SHA256 checksums, human-readable manifests, and run logs. Designed to be
run manually or via Windows Task Scheduler.

Two backup "sections" are supported:
    - field : NHG Field - Data Management        (single folder)
    - group : NHG Group - General + Resources +
              Administration Documents +
              Data Management Documents (excluding 02_MECHE) +
              Field Work                          (5 folders, one combined zip)

Backup Strategy Context (3-2-1 rule):
    - Copy 1: Live working files in OneDrive (already exists)
    - Copy 2: This zipped snapshot in 14_backups/ (created here)
    - Copy 3: External drive copy (manual, by dragging the zip out)

Outputs per section (all written to that section's destination folder):
    - <PREFIX>_YYYY-MM-DD_HHMM.zip               -> the archive
    - <PREFIX>_YYYY-MM-DD_HHMM.sha256            -> integrity checksum
    - <PREFIX>_YYYY-MM-DD_HHMM_manifest.txt      -> file listing for humans
    - <PREFIX>_YYYY-MM-DD_HHMM.log               -> run log

  where <PREFIX> is "NHG_Backup" for field, "NHG_Group_Backup" for group.

Usage:
    python backup_code.py                       # both sections (field + group)
    python backup_code.py --section group       # group only
    python backup_code.py --section field       # field only
    python backup_code.py --section all         # explicit "both" (same as default)
    python backup_code.py --dry-run             # preview without creating zip
    python backup_code.py --verbose             # extra logging detail
    python backup_code.py --force               # overwrite if today's backup exists
    python backup_code.py --allow-cloud         # bypass cloud-only file check (NOT recommended)

Flags combine: e.g. `python backup_code.py --section group --dry-run`.

Author: NHG Lab
"""

# ----------------------------------------------------------------------------
# Imports
# ----------------------------------------------------------------------------
import argparse           # parse command-line flags (--dry-run, etc.)
import getpass            # get the current Windows username portably
import hashlib            # compute SHA256 checksum of the finished zip
import logging            # structured logging to both file and console
import os                 # path operations and environment access
import shutil             # check free disk space at the destination
import stat               # interpret file attributes (used for cloud detection)
import sys                # exit codes and platform detection
import time               # timing the run for reporting
import zipfile            # the actual zipping (standard library; no pip needed)
from datetime import datetime
from pathlib import Path  # modern, OS-agnostic path handling

# tqdm gives us a nice progress bar for the zip step. It's a small dependency
# but a big UX win for manual runs over 12+ GB. If it's missing, we fall back
# to plain logging so the script still works.
try:
    from tqdm import tqdm
    HAS_TQDM = True
except ImportError:
    HAS_TQDM = False


# ----------------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------------
# All knobs live here so future maintainers can tweak behavior without
# hunting through the code. Paths use forward slashes; Path() handles
# Windows backslash conversion for us.

# Section configuration. Each section is one logical backup run that produces
# one zip + sidecars. Username is auto-detected at runtime so paths are
# portable across lab members' machines.
#
# Per-section keys:
#   archive_root_subpath
#       The path used as the BASE for arcnames (paths stored inside the zip)
#       and for relative-path display. Files appear in the zip with paths
#       relative to this root. Must be an ancestor of every entry in
#       source_subpaths.
#   source_subpaths
#       List of folders to actually walk. For single-folder sections this is
#       just the archive root; for multi-folder sections the archive root is
#       a common parent and the sources are siblings under it.
#   dest_subpath
#       Where the zip + sidecars get written. Lives INSIDE one of the source
#       folders per lab convention; recursion is prevented because "14_backups"
#       is in EXCLUDED_DIRS (matched by component name).
#   output_prefix
#       Filename stem for outputs. Final names: <prefix>_<timestamp>.{zip,sha256,log}
#       and <prefix>_<timestamp>_manifest.txt.
#   extra_excluded_relpaths
#       Path-prefix exclusions evaluated relative to archive_root_subpath. Use
#       this for path-specific skips (e.g. "skip 02_MECHE only inside the
#       Data Management folder, not anywhere else"). Names in EXCLUDED_DIRS
#       still apply globally on top of these.
SECTIONS = {
    "field": {
        "archive_root_subpath": "OneDrive - UNBC/NHG Field - Data Management",
        "source_subpaths": [
            "OneDrive - UNBC/NHG Field - Data Management",
        ],
        "dest_subpath": "OneDrive - UNBC/NHG Field - Data Management/14_backups",
        "output_prefix": "NHG_Backup",
        "extra_excluded_relpaths": [],
    },
    "group": {
        # Archive root is the OneDrive - UNBC parent so the 5 NHG Group folders
        # appear at the top of the zip with their full names (e.g.
        # "NHG Group - General/...", "NHG Group-💾Data Management - Documents/...").
        "archive_root_subpath": "OneDrive - UNBC",
        "source_subpaths": [
            "OneDrive - UNBC/NHG Group - General",
            "OneDrive - UNBC/NHG Group - Resources",
            "OneDrive - UNBC/NHG Group-📃Administration - Documents",
            "OneDrive - UNBC/NHG Group-💾Data Management - Documents",
            "OneDrive - UNBC/NHG Group - 🚁Field Work",
        ],
        # Group's zip lands inside the Data Management folder's 14_backups,
        # mirroring the field convention. The 14_backups name is in
        # EXCLUDED_DIRS so we won't recurse into ourselves.
        "dest_subpath": "OneDrive - UNBC/NHG Group-💾Data Management - Documents/14_backups",
        "output_prefix": "NHG_Group_Backup",
        # Skip 02_MECHE ONLY when it appears under the Data Management folder.
        # Path-specific (rather than a global EXCLUDED_DIRS entry) so an
        # unrelated 02_MECHE folder elsewhere wouldn't be silently dropped.
        "extra_excluded_relpaths": [
            "NHG Group-💾Data Management - Documents/02_MECHE",
        ],
    },
}

# Folders / files / patterns to exclude from the zip. These are matched
# against path components (case-insensitive) -- if any component of a file's
# path matches one of these, the file is skipped.
EXCLUDED_DIRS = {
    "13_gdrive_10_8_2025",   # already-archived G drive backup, 664 GB, static
    "14_backups",            # CRITICAL: exclude ourselves to prevent recursion
    "__pycache__",           # Python bytecode cache
    ".git",                  # git internals
    ".rproj.user",           # RStudio project state
    "node_modules",          # npm cache (just in case)
    ".ipynb_checkpoints",    # Jupyter autosave
}

# Specific filenames to exclude wherever they appear. Mostly OS-generated junk
# that bloats archives without adding value.
EXCLUDED_FILES = {
    "thumbs.db",             # Windows thumbnail cache
    ".ds_store",             # macOS metadata (in case anyone synced from a Mac)
    "desktop.ini",           # Windows folder customization metadata
    ".rhistory",             # R command history
    ".rapp.history",         # R GUI history
}

# Compression level for the zip. ZIP_DEFLATED with level 6 is the standard
# balance: good compression ratio without spending forever on it. Level 9
# would shave a few percent at the cost of significantly more CPU time.
COMPRESSION_LEVEL = 6

# Minimum free space required at destination before we'll start. Keeps us
# from filling the disk and corrupting OneDrive sync. 20 GB is generous for
# a ~12 GB source, but disk-full mid-zip is a bad failure mode worth avoiding.
MIN_FREE_SPACE_GB = 20

# Buffer size for streaming the SHA256 hash of the finished zip. 8 MB is a
# good chunk size on modern hardware -- big enough to amortize syscall
# overhead, small enough not to spike memory.
HASH_CHUNK_SIZE = 8 * 1024 * 1024


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------

def get_user_home() -> Path:
    """
    Return the current user's home directory (e.g. C:/Users/jdoe).

    We use getpass.getuser() rather than os.getlogin() because getlogin()
    can fail in non-interactive contexts like Task Scheduler. getpass falls
    back through several environment variables and is more reliable.
    """
    username = getpass.getuser()
    # On Windows, USERPROFILE is the canonical home directory env var. We
    # prefer it over Path.home() because Path.home() can occasionally resolve
    # to OneDrive-redirected paths under some Windows configurations, which
    # is exactly NOT what we want here.
    profile = os.environ.get("USERPROFILE")
    if profile:
        return Path(profile)
    # Fallback: construct it manually. This is the standard Windows layout.
    return Path(f"C:/Users/{username}")


def is_cloud_only_file(file_path: Path) -> bool:
    """
    Detect whether a file is a OneDrive cloud-only placeholder (not actually
    on disk). If we read these blindly, OneDrive silently downloads them,
    which is what blew up the user's earlier attempt (20-hour estimate).

    Detection uses Windows file attribute flags. The two relevant ones are:
        FILE_ATTRIBUTE_RECALL_ON_OPEN          (0x00040000) - cloud placeholder
        FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS   (0x00400000) - dehydrated file

    If either is set, reading the file would trigger a network download.
    Returns True if the file is cloud-only, False if it's locally available.

    On non-Windows systems this always returns False (those systems don't
    have OneDrive cloud-only semantics in the same way).
    """
    if sys.platform != "win32":
        return False

    try:
        # os.stat() returns a stat_result; on Windows, st_file_attributes
        # exposes the raw Win32 file attribute bitmask.
        attrs = os.stat(file_path).st_file_attributes
    except (AttributeError, OSError):
        # AttributeError: older Python without st_file_attributes
        # OSError: file disappeared, permission denied, etc.
        # Either way, we can't tell -- assume it's fine and let the zip
        # step fail loudly if it's actually a problem.
        return False

    # The two flags that mean "this file's data lives in the cloud."
    FILE_ATTRIBUTE_RECALL_ON_OPEN = 0x00040000
    FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS = 0x00400000

    return bool(attrs & (FILE_ATTRIBUTE_RECALL_ON_OPEN
                         | FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS))


def should_exclude(path: Path, archive_root: Path,
                   extra_excluded_relpaths: list[str] | None = None) -> bool:
    """
    Decide whether a given file path should be excluded from the backup.

    Three layers of exclusion (a hit on any one excludes the file):
        1. Component-name match against EXCLUDED_DIRS (anywhere in the path,
           case-insensitive). This is how 14_backups, .git, etc. are skipped
           regardless of where they appear.
        2. Filename match against EXCLUDED_FILES (case-insensitive). OS junk
           files like Thumbs.db, .DS_Store, desktop.ini.
        3. Path-prefix match against extra_excluded_relpaths (relative to
           archive_root). Use for path-specific skips that should NOT apply
           globally -- e.g. "skip 02_MECHE only when under the Data
           Management folder, not anywhere else".

    All matching is case-insensitive because Windows paths are
    case-insensitive in practice.
    """
    try:
        rel = path.relative_to(archive_root)
    except ValueError:
        # Path isn't under archive_root somehow -- exclude defensively.
        return True

    # Layer 1: component-name match. (e.g. "foo/bar/baz.txt" -> ["foo", "bar"])
    for part in rel.parts[:-1]:
        if part.lower() in EXCLUDED_DIRS:
            return True

    # Layer 2: filename match
    if rel.name.lower() in EXCLUDED_FILES:
        return True

    # Layer 3: path-prefix match. We compare lowercased POSIX strings so
    # comparisons are stable across Windows backslashes and case differences.
    # A file is excluded if its relative path equals an entry OR is a
    # descendant of one (i.e. starts with "<entry>/").
    if extra_excluded_relpaths:
        rel_str = rel.as_posix().lower()
        for entry in extra_excluded_relpaths:
            entry_norm = entry.replace("\\", "/").strip("/").lower()
            if rel_str == entry_norm or rel_str.startswith(entry_norm + "/"):
                return True

    return False


def format_size(num_bytes: int) -> str:
    """Format a byte count as a human-readable string (e.g. '12.5 GB')."""
    for unit in ["B", "KB", "MB", "GB", "TB"]:
        if num_bytes < 1024.0:
            return f"{num_bytes:.2f} {unit}"
        num_bytes /= 1024.0
    return f"{num_bytes:.2f} PB"


def setup_logging(log_file: Path, verbose: bool) -> logging.Logger:
    """
    Configure logging to write to BOTH a file (permanent record) and the
    console (live feedback). The log file becomes one of the sidecar
    artifacts of each run.
    """
    logger = logging.getLogger("nhg_backup")
    logger.setLevel(logging.DEBUG if verbose else logging.INFO)

    # Clear any handlers from previous runs (matters if this gets imported)
    logger.handlers.clear()

    fmt = logging.Formatter(
        "%(asctime)s | %(levelname)-7s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    # File handler: captures everything for posterity
    fh = logging.FileHandler(log_file, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    # Console handler: respects --verbose flag
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.DEBUG if verbose else logging.INFO)
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    return logger


# ----------------------------------------------------------------------------
# Core steps
# ----------------------------------------------------------------------------

def scan_sources(sources: list[Path], archive_root: Path,
                 extra_excluded_relpaths: list[str],
                 logger: logging.Logger) -> tuple[list[Path], list[Path], int]:
    """
    Walk one or more source folders and produce three things:
        1. files_to_backup   -- list of files we WILL include in the zip
        2. cloud_only_files  -- list of files that are OneDrive cloud-only
                                (we abort if this list is non-empty unless
                                --allow-cloud is set)
        3. total_size_bytes  -- sum of sizes for files_to_backup

    All exclusions and arcname-relative paths are computed against
    archive_root, which must be an ancestor of every source. For single-folder
    sections, archive_root and the lone source are the same path.

    Done in one combined pass so totals and progress reporting cover the
    whole zip, not per-source slices.
    """
    files_to_backup: list[Path] = []
    cloud_only_files: list[Path] = []
    total_size = 0

    for source in sources:
        logger.info(f"Scanning source folder: {source}")

        # Path.rglob('*') is the simplest recursive walk. We could use os.walk
        # for slightly better performance on very deep trees, but for this
        # size of dataset the difference is negligible and rglob is more
        # readable.
        for path in source.rglob("*"):
            # Skip directories themselves; we only care about files. Empty
            # directories will not be preserved in the zip, but that's fine
            # for research data -- empty folders carry no information.
            if not path.is_file():
                continue

            # Apply exclusion rules before doing the (more expensive)
            # cloud-only check. No point checking attributes on files we'll
            # skip anyway.
            if should_exclude(path, archive_root, extra_excluded_relpaths):
                logger.debug(f"Excluded: {path.relative_to(archive_root)}")
                continue

            # Cloud-only check. This is the critical safety gate.
            if is_cloud_only_file(path):
                cloud_only_files.append(path)
                continue  # Don't add to backup list; we'll abort later

            files_to_backup.append(path)
            try:
                total_size += path.stat().st_size
            except OSError as e:
                # File vanished between rglob and stat (rare but possible if
                # OneDrive is actively syncing). Log and skip.
                logger.warning(f"Could not stat {path}: {e}")

    logger.info(f"Found {len(files_to_backup):,} files to back up "
                f"({format_size(total_size)})")
    if cloud_only_files:
        logger.warning(f"Found {len(cloud_only_files):,} cloud-only files")

    return files_to_backup, cloud_only_files, total_size


def create_zip(files: list[Path], archive_root: Path, zip_path: Path,
               total_size: int, logger: logging.Logger) -> tuple[int, list[Path]]:
    """
    Create the zip archive. Returns (count_succeeded, list_of_failed_files).

    Per the user's preference (#10), we use a forgiving error policy for
    individual file errors: if a single file fails (e.g. locked because
    Excel has it open), we log the failure and continue. The zip is still
    produced; the manifest and log will reflect what was actually included.
    """
    logger.info(f"Creating zip: {zip_path}")
    failed: list[Path] = []
    succeeded = 0

    # ZIP_DEFLATED uses standard zlib compression. compresslevel was added
    # in Python 3.7; we assume 3.8+ per the project requirements.
    with zipfile.ZipFile(
        zip_path,
        mode="w",
        compression=zipfile.ZIP_DEFLATED,
        compresslevel=COMPRESSION_LEVEL,
        # allowZip64=True handles archives over 4 GB. Mandatory here because
        # our source is ~12 GB and the zip will likely exceed 4 GB even
        # after compression.
        allowZip64=True,
    ) as zf:
        # Progress bar over total bytes (more meaningful than file count
        # since file sizes vary wildly -- a 2 GB raster vs a 4 KB script).
        if HAS_TQDM:
            pbar = tqdm(
                total=total_size,
                unit="B",
                unit_scale=True,
                unit_divisor=1024,
                desc="Zipping",
            )
        else:
            pbar = None

        for file_path in files:
            try:
                # arcname is the path stored INSIDE the zip. We make it
                # relative to archive_root so the zip extracts cleanly without
                # recreating the entire C:/Users/.../OneDrive/... prefix.
                # For multi-source sections the archive_root is the common
                # parent, so each top-level folder appears under it inside
                # the zip.
                arcname = file_path.relative_to(archive_root)
                zf.write(file_path, arcname=arcname)
                succeeded += 1

                if pbar is not None:
                    try:
                        pbar.update(file_path.stat().st_size)
                    except OSError:
                        pass  # Don't let a stat failure break progress display

            except (OSError, zipfile.BadZipFile, PermissionError) as e:
                # Common cause: file locked by another process (Excel, R session)
                logger.warning(f"Failed to add {file_path.relative_to(archive_root)}: {e}")
                failed.append(file_path)
                continue

        if pbar is not None:
            pbar.close()

    logger.info(f"Zip complete: {succeeded:,} files added, {len(failed):,} failed")
    return succeeded, failed


def compute_sha256(file_path: Path, logger: logging.Logger) -> str:
    """
    Compute the SHA256 checksum of the finished zip. This is the integrity
    anchor for the backup -- years from now, you can recompute this and
    compare against the .sha256 sidecar file to verify the archive hasn't
    silently corrupted (bit rot on external drives is real, especially HDDs
    sitting in drawers for years).
    """
    logger.info(f"Computing SHA256 of {file_path.name}...")
    h = hashlib.sha256()
    with open(file_path, "rb") as f:
        # Stream in chunks; we don't want to load a multi-GB zip into RAM
        while chunk := f.read(HASH_CHUNK_SIZE):
            h.update(chunk)
    digest = h.hexdigest()
    logger.info(f"SHA256: {digest}")
    return digest


def write_manifest(files: list[Path], archive_root: Path,
                   sources: list[Path], section_label: str,
                   manifest_path: Path, failed: list[Path],
                   logger: logging.Logger) -> None:
    """
    Write a human-readable manifest of what's in the backup. This is the
    "professor opens it in Notepad" artifact -- plain text, sorted, with
    sizes and modification dates so non-technical users can verify contents
    without unpacking the zip.

    Paths in the manifest are relative to archive_root, matching how they
    appear inside the zip itself.
    """
    logger.info(f"Writing manifest: {manifest_path}")

    # Sort by relative path for predictable, browsable output
    sorted_files = sorted(files, key=lambda p: str(p.relative_to(archive_root)).lower())

    with open(manifest_path, "w", encoding="utf-8") as f:
        f.write(f"NHG {section_label} Backup Manifest\n")
        f.write(f"Generated: {datetime.now().isoformat(timespec='seconds')}\n")
        f.write(f"Archive root: {archive_root}\n")
        for src in sources:
            f.write(f"Source: {src}\n")
        f.write(f"Files included: {len(sorted_files):,}\n")
        f.write(f"Files failed: {len(failed):,}\n")
        f.write("=" * 100 + "\n")
        f.write(f"{'Size':>15}  {'Modified':<20}  {'Path'}\n")
        f.write("-" * 100 + "\n")

        for fp in sorted_files:
            try:
                st = fp.stat()
                size = format_size(st.st_size)
                mtime = datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
                rel = fp.relative_to(archive_root)
                f.write(f"{size:>15}  {mtime:<20}  {rel}\n")
            except OSError as e:
                f.write(f"{'?':>15}  {'?':<20}  {fp.relative_to(archive_root)}  [ERROR: {e}]\n")

        if failed:
            f.write("\n" + "=" * 100 + "\n")
            f.write("FAILED FILES (NOT included in zip):\n")
            f.write("-" * 100 + "\n")
            for fp in sorted(failed, key=lambda p: str(p)):
                f.write(f"  {fp.relative_to(archive_root)}\n")


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------

def run_section(section_key: str, args: argparse.Namespace, home: Path) -> int:
    """
    Execute one backup section end-to-end. Returns the exit code for this
    section (see main() for codes). This is the body of the old main(),
    parameterized over a SECTIONS entry.

    Each section gets its own zip, sidecars, log, and timestamp. Running
    multiple sections in one invocation produces independent artifact sets.
    """
    cfg = SECTIONS[section_key]

    # Resolve all paths against the current user's home directory.
    archive_root = home / cfg["archive_root_subpath"]
    sources = [home / sp for sp in cfg["source_subpaths"]]
    dest_dir = home / cfg["dest_subpath"]
    extra_excludes = cfg["extra_excluded_relpaths"]
    output_prefix = cfg["output_prefix"]
    section_label = section_key.capitalize()

    # Build timestamped output filenames. Including HHMM allows multiple
    # runs per day without collision (per user request).
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M")
    base_name = f"{output_prefix}_{timestamp}"
    zip_path = dest_dir / f"{base_name}.zip"
    sha_path = dest_dir / f"{base_name}.sha256"
    manifest_path = dest_dir / f"{base_name}_manifest.txt"
    log_path = dest_dir / f"{base_name}.log"

    # Create destination if it doesn't exist. parents=True handles the case
    # where 14_backups doesn't exist yet on a fresh setup.
    dest_dir.mkdir(parents=True, exist_ok=True)

    # Set up logging now that we know where the log file goes. setup_logging
    # clears prior handlers, so when we run multiple sections in sequence
    # each section's log file gets only its own messages (no leakage from
    # a previous section's run).
    logger = setup_logging(log_path, verbose=args.verbose)

    logger.info("=" * 70)
    logger.info(f"NHG {section_label} Backup")
    logger.info("=" * 70)
    logger.info(f"Section:      {section_key}")
    logger.info(f"Archive root: {archive_root}")
    for src in sources:
        logger.info(f"Source:       {src}")
    logger.info(f"Destination:  {dest_dir}")
    logger.info(f"Mode:         {'DRY RUN' if args.dry_run else 'LIVE'}")
    start_time = time.time()

    # -- Pre-flight check 1: archive root + every source exists -----------
    if not archive_root.is_dir():
        logger.error(f"Archive root does not exist: {archive_root}")
        logger.error("Is OneDrive synced? Is the path correct?")
        return 1
    missing = [s for s in sources if not s.is_dir()]
    if missing:
        for s in missing:
            logger.error(f"Source folder does not exist: {s}")
        logger.error("Aborting this section. Verify OneDrive sync and folder names.")
        return 1

    # -- Pre-flight check 2: zip doesn't already exist (unless --force) ---
    if zip_path.exists() and not args.force:
        logger.error(f"Backup already exists for this timestamp: {zip_path.name}")
        logger.error("Wait a minute and rerun, or use --force to overwrite.")
        return 1

    # -- Pre-flight check 3: enough free space ----------------------------
    try:
        free_bytes = shutil.disk_usage(dest_dir).free
        free_gb = free_bytes / (1024 ** 3)
        logger.info(f"Free space at destination: {free_gb:.1f} GB")
        if free_gb < MIN_FREE_SPACE_GB:
            logger.error(f"Insufficient free space (need at least {MIN_FREE_SPACE_GB} GB)")
            return 1
    except OSError as e:
        logger.warning(f"Could not check free space: {e}")

    # -- Scan: find files, detect cloud-only ------------------------------
    files, cloud_only, total_size = scan_sources(
        sources, archive_root, extra_excludes, logger,
    )

    # -- Pre-flight check 4: no cloud-only files (unless --allow-cloud) ---
    if cloud_only and not args.allow_cloud:
        logger.error("=" * 70)
        logger.error(f"ABORTING: Found {len(cloud_only):,} OneDrive cloud-only files.")
        logger.error("These files are not actually on disk -- reading them would")
        logger.error("trigger downloads (slow, bandwidth-intensive, can fail).")
        logger.error("")
        logger.error("To fix: in File Explorer, right-click the source folder and")
        logger.error("select 'Always keep on this device'. Wait for sync, then rerun.")
        logger.error("")
        logger.error("First 10 offending files:")
        for fp in cloud_only[:10]:
            logger.error(f"  {fp.relative_to(archive_root)}")
        if len(cloud_only) > 10:
            logger.error(f"  ... and {len(cloud_only) - 10:,} more")
        logger.error("=" * 70)
        return 1
    elif cloud_only and args.allow_cloud:
        logger.warning(f"Proceeding with {len(cloud_only):,} cloud-only files "
                       "(--allow-cloud set). This may be very slow.")
        # Add them to the backup list since user opted in
        files.extend(cloud_only)
        for fp in cloud_only:
            try:
                total_size += fp.stat().st_size
            except OSError:
                pass

    if not files:
        logger.error("No files to back up. Aborting.")
        return 1

    # -- Dry run: report and exit -----------------------------------------
    if args.dry_run:
        logger.info("=" * 70)
        logger.info("DRY RUN SUMMARY")
        logger.info(f"Would back up {len(files):,} files ({format_size(total_size)})")
        logger.info(f"Would create:  {zip_path.name}")
        logger.info(f"Would create:  {sha_path.name}")
        logger.info(f"Would create:  {manifest_path.name}")
        logger.info("Re-run without --dry-run to create the actual backup.")
        logger.info("=" * 70)
        return 0

    # -- Create the zip ---------------------------------------------------
    try:
        succeeded, failed = create_zip(files, archive_root, zip_path, total_size, logger)
    except Exception as e:
        # Catch-all for systemic failures (disk full, OneDrive disconnect,
        # etc.) Per error-handling policy, individual file errors are
        # caught inside create_zip; anything reaching here is fatal.
        logger.exception(f"Fatal error during zip creation: {e}")
        # Try to clean up the partial zip so we don't leave a corrupt file
        # masquerading as a valid backup.
        if zip_path.exists():
            try:
                zip_path.unlink()
                logger.info(f"Removed partial zip: {zip_path.name}")
            except OSError:
                logger.warning("Could not remove partial zip; please delete manually.")
        return 2

    # -- Compute checksum of finished zip ---------------------------------
    digest = compute_sha256(zip_path, logger)
    with open(sha_path, "w", encoding="utf-8") as f:
        # Format matches the standard `sha256sum` tool output, so the
        # checksum is verifiable with off-the-shelf utilities later.
        f.write(f"{digest}  {zip_path.name}\n")

    # -- Write the manifest -----------------------------------------------
    write_manifest(
        # Manifest reflects what actually made it into the zip
        [f for f in files if f not in failed],
        archive_root, sources, section_label, manifest_path, failed, logger,
    )

    # -- Summary ----------------------------------------------------------
    elapsed = time.time() - start_time
    zip_size = zip_path.stat().st_size
    ratio = (1 - zip_size / total_size) * 100 if total_size > 0 else 0

    logger.info("=" * 70)
    logger.info(f"BACKUP COMPLETE ({section_label})")
    logger.info(f"Files included:     {succeeded:,}")
    logger.info(f"Files failed:       {len(failed):,}")
    logger.info(f"Original size:      {format_size(total_size)}")
    logger.info(f"Compressed size:    {format_size(zip_size)}")
    logger.info(f"Compression ratio:  {ratio:.1f}%")
    logger.info(f"Elapsed:            {elapsed/60:.1f} minutes")
    logger.info(f"Output:             {zip_path}")
    logger.info("=" * 70)

    # Non-zero exit if any files failed -- lets Task Scheduler flag the
    # run as problematic without hiding partial successes.
    return 0 if not failed else 2


def main() -> int:
    """
    Top-level orchestration. Parses arguments, decides which section(s) to
    run, and aggregates exit codes across them.

    Exit codes:
        0 = all selected sections succeeded
        1 = pre-flight check failure in at least one section
        2 = run failure (zip crash or per-file failures) in at least one section
    Higher codes win when multiple sections are selected, so a 0+2 combo
    surfaces as 2 and gets flagged by Task Scheduler.
    """
    parser = argparse.ArgumentParser(
        description="Create timestamped backups of NHG OneDrive folders.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--section",
        choices=["field", "group", "all"],
        default="all",
        help="Which section to back up. Default: all (runs every section).",
    )
    parser.add_argument("--dry-run", action="store_true",
                        help="Scan and report, but don't create the zip.")
    parser.add_argument("--verbose", action="store_true",
                        help="Show debug-level logging on console.")
    parser.add_argument("--force", action="store_true",
                        help="Overwrite if a backup with this exact timestamp exists.")
    parser.add_argument("--allow-cloud", action="store_true",
                        help="Proceed even if cloud-only files are found "
                             "(NOT recommended -- will trigger huge downloads).")
    args = parser.parse_args()

    home = get_user_home()

    # Decide which sections to run. Order matters: field first (historical
    # default), then group. "all" runs both; sections run independently so
    # a failure in one does not abort the other.
    if args.section == "all":
        section_keys = ["field", "group"]
    else:
        section_keys = [args.section]

    worst_code = 0
    for key in section_keys:
        # We deliberately do not catch exceptions here: if run_section throws
        # an unexpected error, we want the traceback visible (Task Scheduler
        # will capture stderr). Expected failures inside run_section already
        # return a non-zero exit code.
        code = run_section(key, args, home)
        if code > worst_code:
            worst_code = code

    return worst_code


if __name__ == "__main__":
    sys.exit(main())
