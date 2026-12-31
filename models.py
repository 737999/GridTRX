"""
GridTRX — Data Model & Database Layer
Report-driven double-entry architecture: reports contain ordered items.
Items can be posting accounts, total accounts, labels, or separators.
6 total-to columns enable flexible report arithmetic.
All amounts stored as integers (cents). Double-entry enforced.
One data layer — CLI, MCP server, and browser UI all call these functions.
"""
import sqlite3, os, sys, re as _re
from datetime import datetime, date, timedelta
from contextlib import contextmanager

# ─── GIFI: the CRA's list (v170) ─────────────────────────────────────
# gifi.py is RC4088 Rev. 23 Appendix A in full (766 codes) — the authority.
# It replaced a 264-code partial table that carried wrong titles (9270 read
# "Motor vehicle", 9275 "CCA") and 42 codes that are not in the guide.
import gifi as _gifi
GIFI_CODES = _gifi.CODES

# ─── Which GridTRX, which book ───────────────────────────────────────
# GRID_RELEASE is this program's release number. Bump it with every cut.
#
# BOOK_FORMAT is the shape of the books THIS program writes. It is stamped in
# the file itself (SQLite's own user_version slot), and a program whose
# BOOK_FORMAT is LOWER than the stamp refuses to open the book: older code
# would post to it without knowing what has been added since (a new column it
# leaves blank, a log it doesn't write, a rule it doesn't hold), and nothing
# would say so. Bump BOOK_FORMAT when older code must not write a book this
# code has touched: any change to SCHEMA or _ensure_columns, or a new rule
# the books must keep. Not for a report, a door or a fix that leaves the
# file's shape alone.
#   0  unstamped: legacy books
#   1  current stamped format
GRID_RELEASE = 204
BOOK_FORMAT = 1

DB_PATH = None
_READ_ONLY = False      # v202: open_readonly() — zero writes, no lock file, mode=ro
_wal_set = set()        # db paths already switched to WAL this process (WAL is persistent on the file)
_balances_cache = {}    # {'gen':, 'path':, 'by_args': {(from,to,side): {acct_id: cents}}}
BALANCE_CACHE_MAX = 24  # statement columns per book; plenty, and bounded
def get_db_path(): return DB_PATH
def is_read_only(): return _READ_ONLY
def set_db_path(path):
    global DB_PATH, _READ_ONLY
    if not path:
        release_books_lock()   # closing the books frees the single-instance lock
    DB_PATH = path
    _READ_ONLY = False
    # Any open/close/switch drops the generation mirror: while the books were
    # closed another process may have written them (the lock only guards the
    # OPEN books), so the counters must be re-read from the file.
    _gens_mirror['path'] = None
    # v182: and every cache keyed by PATH. A restore (or any copy) can put a
    # different file at the same path; its counters can even repeat ones a
    # cache saw, with different books behind them. A stale balance on a
    # statement is the worst kind of wrong, so opening always starts cold.
    _balances_cache.clear()
    _trace_cache.clear()
    if path:
        _wal_set.discard(path)

def _ro_uri(path):
    """v203: SQLite URI for strict read-only access.
    When neither -wal nor .lock exists beside the file, adds immutable=1 so
    SQLite leaves ZERO sidecar (-wal/-shm) files even on WAL-mode books
    (critical for uploaded evidence files). When a live writer or -wal file
    exists, uses mode=ro so live WAL frames are read accurately."""
    from urllib.parse import quote
    abspath = os.path.abspath(os.path.expanduser(path))
    q = quote(abspath, safe='/')
    if not os.path.exists(abspath + '-wal') and not os.path.exists(abspath + '.lock'):
        return f"file:{q}?mode=ro&immutable=1"
    return f"file:{q}?mode=ro"

@contextmanager
def get_db():
    if _READ_ONLY:
        conn = sqlite3.connect(_ro_uri(DB_PATH), uri=True)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA busy_timeout=5000")
        try:
            yield conn
        finally:
            conn.close()
        return
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    # WAL mode is persistent on the db FILE — setting it once per process is enough.
    # Re-running it per connection costs ~0.2ms each (a WAL re-negotiation) for no benefit.
    if DB_PATH not in _wal_set:
        # CHECK the answer. `PRAGMA journal_mode=WAL` reports the mode it ended
        # up in, and it does NOT switch while another connection holds the file
        # — it just returns 'delete' and raises nothing. Marking the path done
        # regardless meant one failed attempt left the book in rollback-journal
        # mode for the whole session, and there a long write transaction BLOCKS
        # READERS: a conversion would lock out the very progress poll meant to
        # show it running. Only remember it once it is really WAL; otherwise the
        # next connection tries again.
        mode = conn.execute("PRAGMA journal_mode=WAL").fetchone()
        if mode and str(mode[0]).lower() == 'wal':
            _wal_set.add(DB_PATH)
    conn.execute("PRAGMA foreign_keys=ON")   # per-connection — required for FK enforcement
    conn.execute("PRAGMA busy_timeout=5000")
    try:
        yield conn
        conn.commit()
    except:
        conn.rollback()
        raise
    finally:
        # Refresh the in-process generation mirror after any block that wrote,
        # so warm cache asks stay connection-free (the v148 guarantee). Safe as
        # in-process state ONLY because db.lock guarantees a single opener per
        # set of books: nothing else can move them behind us. On any doubt the
        # mirror is dropped and the next ask reads the file.
        if conn.total_changes:
            try:
                rows = conn.execute("SELECT key, value FROM meta WHERE key IN "
                                    "('balance_gen','chain_gen')").fetchall()
                d = {r[0]: int(r[1] or 0) for r in rows}
                _gens_mirror.update({'path': DB_PATH,
                                     'gens': (d.get('balance_gen', 0),
                                              d.get('chain_gen', 0))})
            except Exception:
                _gens_mirror['path'] = None
        conn.close()

def init_db(path, force_lock=False):
    """THE single way to open a set of books — all three interfaces call this.
    Open discipline, in order: Check Books (integrity gate), Backup Books
    (daily snapshot of the file exactly as it was opened, BEFORE any migration
    touches it), then open/migrate.

    force_lock=True takes the books from a stale lock. It is never automatic:
    something must have shown the operator who holds them and been told to go
    in anyway (the F3 door on the web lock screen, --force on the CLI)."""
    global _backup_note, _re_repair
    _backup_note = ''
    _re_repair = []
    # v182: a books.db of 0 bytes is not "new books" — it is books that are
    # missing (a sync still landing, a failed copy). Building a fresh schema
    # into it would overwrite the path with empty books, and a sync would carry
    # the empty shell up as the truth. New books come from a path that does not
    # exist yet (create_starter_books, the converters).
    if os.path.exists(path) and os.path.getsize(path) == 0:
        snaps = list_backups(path)
        raise ValueError(
            f"'{os.path.basename(path)}' is EMPTY (0 bytes), so these are not "
            f"books Grid can open, and Grid will not build fresh books over it. "
            f"If the folder is still syncing, wait and try again. Otherwise "
            + (f"restore the newest snapshot ({os.path.basename(snaps[-1])}) with "
               f"the restore command." if snaps else
               "recover the file from your own backups."))
    acquire_books_lock(path, force=force_lock)   # ONE opener per set of books
    set_db_path(path)
    existing = os.path.exists(path) and os.path.getsize(path) > 0
    if existing:
        # Integrity gate: a damaged file must be refused BEFORE
        # anything writes to it — working on it makes recovery worse. Badly
        # mangled files make quick_check itself raise — same refusal.
        try:
            with get_db() as db:
                ok = db.execute("PRAGMA quick_check").fetchone()[0]
        except sqlite3.OperationalError as e:
            # COULD NOT OPEN — SQLite never got as far as reading the contents,
            # so this says NOTHING about whether the books are healthy. Telling
            # the operator to restore a snapshot here would be a lie, and the
            # dangerous kind: it invites replacing good books with older ones.
            # OperationalError must be caught BEFORE DatabaseError, its parent.
            set_db_path(None)
            raise ValueError(
                f"'{os.path.basename(path)}' could not be OPENED: {e}. "
                f"The books themselves have NOT been checked and may be "
                f"perfectly healthy — this is about reaching the file, not its "
                f"contents. Close anything else that has it open, check the "
                f"folder still exists and is writable, then try again. "
                f"(SQLite also reports this when the volume cannot host the "
                f"-wal/-shm files it must create beside the books.)")
        except sqlite3.DatabaseError as e:
            ok = str(e)          # genuinely damaged: 'file is not a database' &c
        if ok != 'ok':
            set_db_path(None)
            snaps = list_backups(path)
            where = (f"restore the newest snapshot ({os.path.basename(snaps[-1])}) "
                     f"with the restore command (CLI: restore <snapshot>), which "
                     f"sets this file aside. Never copy a snapshot over books.db "
                     f"by hand while books.db-wal sits beside it" if snaps else
                     "there is NO snapshot beside it yet — recover this file "
                     "from your own backups")
            raise ValueError(
                f"'{os.path.basename(path)}' FAILED its integrity check: {ok}. "
                f"Do NOT keep working on this file — {where}.")
        # v198 version gate: a book a NEWER Grid has worked is refused here,
        # before the snapshot or any migration writes to it.
        fmt, made_by = book_stamp()
        if fmt > BOOK_FORMAT:
            set_db_path(None)
            raise ValueError(
                f"'{os.path.basename(path)}' was last worked by a NEWER GridTRX "
                f"(release {made_by or '?'}, book format {fmt}). This program is "
                f"GridTRX release {GRID_RELEASE} (book format {BOOK_FORMAT}) and would "
                f"post to it without knowing what has changed since. Nothing was "
                f"written. Open it with the current GridTRX release.")
        try:
            snap = backup_books()          # daily; no-op if today's exists
            if snap:
                _backup_note = f"Snapshot taken: backups/{os.path.basename(snap)}"
        except Exception as e:
            # A failed backup must be LOUD but must not brick the books —
            # they are still healthy; the operator just isn't protected today.
            _backup_note = f"BACKUP FAILED: {e}"
    try:
        with get_db() as db:
            db.executescript(SCHEMA)
        _ensure_columns()
        _ensure_data_gens()
        migrate_re_computed()   # Perpetual RE rewire; idempotent, no-op once clean / on a fresh db.
                                # Lives here so MCP/CLI/Flask all see the SAME migrated structure.
        with get_db() as db:
            pack_report_item_slots(db)  # v201: repack any sparse total_to_2..6 gaps (no-op when packed)
        ensure_engagement_folders()   # Engagement File root (+ standard sections on fresh files)
        drop_empty_duplicate_reports()  # v173: the empty 2nd AJE/TRX that `new` used to make
        ensure_trx_layout()           # TRX head: heading, TRX.OPEN, RE.OB — forced, self-healing
        ensure_fiscal_settings()      # ceiling derived from the year-end; legacy fy_end_date folded in
        ensure_aje_layout()           # AJE head: the heading; year journals below, operator's order
        ensure_users()                # v189: the unnamed agent; the log's first line
        _stamp_book()                 # v198: this book is now BOOK_FORMAT, seen by GRID_RELEASE
        try:
            current_actor()           # register who this process is, now, not mid-write
        except ValueError:
            pass                      # a refused name surfaces on its first write
    except sqlite3.OperationalError as e:
        if 'readonly' in str(e).lower() or 'locked' in str(e).lower():
            set_db_path(None)
            raise ValueError(
                f"'{os.path.basename(path)}' cannot be written ({e}). If this file is on a "
                f"network mount (SMB/gvfs), open the books on the machine where the folder is "
                f"LOCAL — SQLite locking is not reliable over network shares.")
        raise

def open_readonly(path):
    """v202: open an existing books.db strictly READ-ONLY (SQLite mode=ro).
    Takes NO .lock file, takes NO snapshot, runs NO migrations, creates NO
    -wal/-shm, and writes ZERO bytes — so an agent can inspect a book even
    while another process holds the write lock. Still enforces the integrity
    and BOOK_FORMAT gates."""
    global DB_PATH, _READ_ONLY
    path = os.path.abspath(os.path.expanduser(path))
    if not os.path.exists(path):
        raise ValueError(f"Books file not found: '{path}'")
    if DB_PATH and DB_PATH != path:
        set_db_path(None)
    # Check readability, quick_check, and BOOK_FORMAT without touching disk
    try:
        conn = sqlite3.connect(_ro_uri(path), uri=True)
        try:
            ok = conn.execute("PRAGMA quick_check").fetchone()[0]
            fmt = conn.execute("PRAGMA user_version").fetchone()[0]
            row = conn.execute("SELECT value FROM meta WHERE key='grid_release'").fetchone()
            made_by = int(row[0]) if row and str(row[0]).isdigit() else 0
        finally:
            conn.close()
    except sqlite3.DatabaseError as e:
        raise ValueError(f"'{os.path.basename(path)}' cannot be opened read-only: {e}")
    if ok != 'ok':
        raise ValueError(f"'{os.path.basename(path)}' FAILED its integrity check: {ok}.")
    if fmt > BOOK_FORMAT:
        raise ValueError(
            f"'{os.path.basename(path)}' was last worked by a NEWER GridTRX "
            f"(release {made_by or '?'}, book format {fmt}). This program is "
            f"GridTRX release {GRID_RELEASE} (book format {BOOK_FORMAT}). Nothing was written."
        )
    set_db_path(path)
    _READ_ONLY = True
    return path


def snapshot_to(src_path, dst_path):
    """v203: online, zero-sidecar copy of a books.db to dst_path via SQLite's
    backup() API. Captures live WAL frames safely without taking the books lock
    or mutating src_path, and leaves zero -wal/-shm sidecars on idle files."""
    src_path = os.path.abspath(os.path.expanduser(src_path))
    dst_path = os.path.abspath(os.path.expanduser(dst_path))
    if not os.path.exists(src_path):
        raise ValueError(f"Books file not found: '{src_path}'")
    if os.path.getsize(src_path) == 0:
        raise ValueError(f"'{os.path.basename(src_path)}' is EMPTY (0 bytes).")
    os.makedirs(os.path.dirname(dst_path), exist_ok=True)
    try:
        src = sqlite3.connect(_ro_uri(src_path), uri=True)
        try:
            dst = sqlite3.connect(dst_path)
            try:
                src.backup(dst)
            finally:
                dst.close()
        finally:
            src.close()
    except sqlite3.DatabaseError as e:
        if os.path.exists(dst_path):
            try:
                os.remove(dst_path)
            except OSError:
                pass
        raise ValueError(f"'{os.path.basename(src_path)}' could not be snapshotted: {e}")
    return dst_path

# ─── Optional pinned dependency check ────────────────────────────────
LOCK_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                         'requirements.lock')

def parts_check(lock_file=None):
    """Compare installed packages against an optional pinned lock file if one
    is present beside the program. Standard library only: the CLI needs no
    third-party installs.

    Returns {'lock': path or '', 'proven': header note,
             'differs': [(name, pinned, installed)],
             'missing': [(name, pinned)], 'ok': no differs}."""
    import re as _r
    from importlib import metadata as _md
    path = lock_file or LOCK_FILE
    out = {'lock': '', 'proven': '', 'differs': [], 'missing': [], 'ok': True}
    try:
        lines = open(path, encoding='utf-8').read().splitlines()
    except OSError:
        return out
    out['lock'] = path
    for ln in lines:
        ln = ln.strip()
        if ln.startswith('# proven:'):
            out['proven'] = ln[len('# proven:'):].strip()
        if not ln or ln.startswith('#') or '==' not in ln:
            continue
        name, want = (s.strip() for s in ln.split('==', 1))
        try:
            have = _md.version(name)
        except _md.PackageNotFoundError:
            out['missing'].append((name, want))
            continue
        if _r.sub(r'[-_.]+', '-', have).lower() != _r.sub(r'[-_.]+', '-', want).lower():
            out['differs'].append((name, want, have))
    out['ok'] = not out['differs']
    return out


def parts_warning():
    """One line for a startup banner when the installed set is not the proven
    one; '' when it is (or there is no lock file to compare against)."""
    pc = parts_check()
    if pc['ok']:
        return ''
    shown = ', '.join(f"{n} {h} (proven {w})" for n, w, h in pc['differs'][:4])
    more = f" and {len(pc['differs']) - 4} more" if len(pc['differs']) > 4 else ''
    return (f"Installed packages differ from the pinned set: {shown}{more}. "
            f"CLI `version` lists every difference.")


# ─── The book's stamp ─────────────────────────────────────────────────
def book_stamp():
    """(book_format, newest GridTRX release that opened it) for the OPEN path.
    (0, 0) on an unstamped book. Reads only."""
    with get_db() as db:
        fmt = db.execute("PRAGMA user_version").fetchone()[0]
        try:
            row = db.execute("SELECT value FROM meta WHERE key='grid_release'").fetchone()
        except sqlite3.OperationalError:      # no meta table: not a Grid book yet
            row = None
    try:
        rel = int(row[0]) if row else 0
    except (TypeError, ValueError):
        rel = 0
    return fmt, rel


def _stamp_book():
    """Raise the stamp to this program's, never lower it. Writes only when it
    moves, so an open by the same release changes nothing here."""
    fmt, rel = book_stamp()
    with get_db() as db:
        if fmt < BOOK_FORMAT:
            db.execute(f"PRAGMA user_version = {int(BOOK_FORMAT)}")
        if rel < GRID_RELEASE:
            db.execute("INSERT OR REPLACE INTO meta(key, value) VALUES('grid_release', ?)",
                       (str(GRID_RELEASE),))


# ─── Single-instance lock ("books already in use") ───────────────────
# DOS-style: ONE opener per set of books, ever. A plain-text lock file sits
# beside the db while it is open; a second opener — another Grid window,
# the CLI, an MCP agent, another machine — is refused with an error that
# says exactly who holds it. Same-host stale locks (crashed process) self-
# heal; locks from another machine must be removed by hand, because their
# liveness cannot be verified — and that is precisely the dangerous case.
_lock_held = None    # path of the lock file THIS process holds

def _lock_path_for(db_path):
    return os.path.abspath(db_path) + '.lock'

def _read_lock(lp):
    try:
        info = {}
        for line in open(lp):
            if '=' in line:
                k, v = line.split('=', 1)
                info[k.strip()] = v.strip()
        return info
    except OSError:
        return {}

def _pid_alive(pid):
    """Is this PID still running? ASKS ONLY — never signals or touches it.
    Unknown answer = alive: refusing to open books that might be live is safe,
    stealing them is not. Windows has no signal 0 (os.kill THERE terminates the
    target with that exit code), so it gets its own OpenProcess probe."""
    try:
        pid = int(pid)
    except (TypeError, ValueError):
        return False
    if pid <= 0:
        return False
    if os.name == 'nt':
        import ctypes
        PROCESS_QUERY_LIMITED_INFORMATION, STILL_ACTIVE, ACCESS_DENIED = 0x1000, 259, 5
        try:
            k = ctypes.WinDLL('kernel32', use_last_error=True)
            k.OpenProcess.restype = ctypes.c_void_p
            k.OpenProcess.argtypes = [ctypes.c_ulong, ctypes.c_int, ctypes.c_ulong]
            k.GetExitCodeProcess.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_ulong)]
            k.CloseHandle.argtypes = [ctypes.c_void_p]
            h = k.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
            if not h:
                # 5 = someone else's process (exists); anything else = no such process.
                return ctypes.get_last_error() == ACCESS_DENIED
            try:
                code = ctypes.c_ulong()
                if k.GetExitCodeProcess(h, ctypes.byref(code)):
                    return code.value == STILL_ACTIVE
                return True
            finally:
                k.CloseHandle(h)
        except OSError:
            return True
    try:
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return True

def books_lock_info(db_path):
    """Holder info for a books file, or None if not locked (or locked by us)."""
    lp = _lock_path_for(db_path)
    if not os.path.exists(lp) or lp == _lock_held:
        return None
    return _read_lock(lp) or {'prog': 'unknown'}

# What a locked file may be, and what actually fixes each one. A refusal with
# no door is what sends staff to delete files by hand over a phone, so every
# state here names the ONE thing that gets the operator in.
LOCK_RUNNING = 'running'   # live PID, this machine → close that session properly
LOCK_FOREIGN = 'foreign'   # another machine's lock (incl. one synced in by Box)
# A dead PID on this machine is not a state: it self-heals and never reaches here.

class BooksLocked(ValueError):
    """These books are held by someone else — WITH the way in.

    Still a ValueError, so every existing caller keeps catching it; the extra
    fields let an interface draw the lock screen instead of a dead end."""
    def __init__(self, headline, detail, door, state, info, lock_path, warn=''):
        pid, host = info.get('pid', '?'), info.get('host', '?')
        prog, started = info.get('prog', 'Grid'), info.get('started', '?')
        # The flat message carries the holder too. The screen shows that on its
        # own line, so the sentences stay clean — but anything that only ever
        # sees str(e) still learns exactly who has the books.
        super().__init__(' '.join(x for x in (
            headline, f"[{prog} · PID {pid} · {host} · since {started}]",
            detail, door, warn) if x))
        self.headline, self.detail, self.door, self.warn = headline, detail, door, warn
        self.state, self.info, self.lock_path = state, info, lock_path
        self.pid, self.host, self.prog, self.started = pid, host, prog, started
        try:
            self.port = int(info.get('port', 0)) or None
        except ValueError:
            self.port = None

def _locked_error(info, lp, host):
    """Build the refusal for a lock we cannot take. ONE place, so the browser,
    the CLI and an agent all tell the operator exactly the same story."""
    prog = info.get('prog') or 'Grid'
    pid = info.get('pid', '?')
    started = info.get('started', '?')
    who = info.get('host', '?')
    if who != host:
        return BooksLocked(
            headline=f"These books show as OPEN on another computer ({who}).",
            detail=f"Grid cannot see across machines, so it cannot tell whether {who} "
                   f"is really in them or crashed and left this behind. Check that "
                   f"nobody is working in them.",
            door="Nobody is in them — clear the lock and open the books.",
            warn="If someone IS in them, you will each be working on your own copy, and "
                 "your file sync will keep one and rename the other.",
            state=LOCK_FOREIGN, info=info, lock_path=lp)
    return BooksLocked(
        headline="These books are already open on this computer.",
        detail="Another Grid session still has them. Closing it puts the books away "
               "properly first — nothing is lost.",
        door="Close that session and open the books here.",
        state=LOCK_RUNNING, info=info, lock_path=lp)

def books_lock_state(db_path):
    """Who is in the way of opening these books, or None if nothing is.

    READ-ONLY: takes no lock, heals nothing, touches no file. A crash leftover
    (this machine, dead PID) answers None because acquiring WILL self-heal it —
    the operator should never see a screen for the ordinary crash."""
    import socket
    lp = _lock_path_for(db_path)
    if not os.path.exists(lp) or lp == _lock_held:
        return None
    host = socket.gethostname()
    info = _read_lock(lp)
    if info.get('host', host) == host and not _pid_alive(info.get('pid', -1)):
        return None
    return _locked_error(info, lp, host)

def clear_books_lock(db_path):
    """Remove someone else's lock file, deliberately. Returns what it removed.

    The ONE door — nothing calls this on its own. Its caller has already shown
    the operator who holds the books and been told to go in anyway."""
    lp = _lock_path_for(db_path)
    info = _read_lock(lp) if os.path.exists(lp) else {}
    try:
        os.remove(lp)
    except FileNotFoundError:
        pass
    except OSError as e:
        raise ValueError(f"Could not clear the lock file ({e}): {lp}")
    return info

LOCK_EXTRA = {}   # extra lines an interface wants in its lock file (app.py: port=)

def acquire_books_lock(path, force=False):
    """Take the exclusive lock on a set of books, or raise BooksLocked with who
    has it AND the way in. Acquiring books B while holding books A releases A
    first — one set of books per process, always.

    force=True takes a lock that is not ours. Only ever reached because someone
    was shown the holder and said go in anyway."""
    import socket
    global _lock_held
    lp = _lock_path_for(path)
    if _lock_held == lp and os.path.exists(lp):
        return   # already ours (re-open of the same books in this process)
    host = socket.gethostname()
    if os.path.exists(lp):
        # ONE question, asked in ONE place — so the lock screen and the open
        # that follows it can never disagree about who holds the books.
        # None means nothing is in the way: free, or a crash leftover from this
        # machine, which self-heals here, silently, as it always has.
        blocked = books_lock_state(path)
        if blocked is not None and not force:
            raise blocked
        try: os.remove(lp)
        except OSError: pass
    release_books_lock()   # one set of books per process
    prog = os.path.basename(sys.argv[0] or 'grid') if hasattr(sys, 'argv') else 'grid'
    extra = ''.join(f"{k}={v}\n" for k, v in LOCK_EXTRA.items())
    try:
        fd = os.open(lp, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        with os.fdopen(fd, 'w') as f:
            f.write(f"pid={os.getpid()}\nhost={host}\nprog={prog}\n"
                    f"started={datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n{extra}")
    except FileExistsError:
        raise ValueError(f"These books were just opened by another instance. Try again, "
                         f"or check the lock file: {lp}")
    except OSError as e:
        raise ValueError(f"Cannot create the lock file beside the books ({e}). "
                         f"Read-only folder or network mount? Open the books on the "
                         f"machine where the folder is local.")
    _lock_held = lp

def release_books_lock():
    """Drop the lock this process holds (close, switch, or exit)."""
    global _lock_held
    if _lock_held:
        try:
            info = _read_lock(_lock_held)
            if str(info.get('pid')) == str(os.getpid()):   # only ever delete our own
                os.remove(_lock_held)
        except OSError:
            pass
        _lock_held = None

import atexit as _atexit
_atexit.register(release_books_lock)

# ─── Backups ("Backup Books" / "Check Books") ────────────────────────
# Every snapshot is a complete, checkpointed, integrity-verified, SINGLE-FILE
# copy of the books in backups/ beside the db. Restore = open (or copy back)
# a snapshot; snapshots are the local restore points.
# that don't depend on Box catching the db+WAL pair at a consistent moment.
BACKUP_KEEP = 30        # ≈ a month of daily restore points per set of books
_backup_note = ''       # set at open; UIs surface it as a status line

# A repair to RETAINED EARNINGS must never be silent. migrate_re_computed runs
# on every open and heals a file from any earlier shape — which is right — but
# rewiring RE can MOVE THE NUMBER ON A CLIENT'S BALANCE SHEET. That is not a
# housekeeping detail to slip in quietly; it is the single figure a reader
# checks. So the migration records what it did and every interface says so.
_re_repair = []         # [] = nothing to report; else lines describing the repair

def _backup_dir(db_path):
    return os.path.join(os.path.dirname(os.path.abspath(db_path)), 'backups')

def list_backups(db_path=None):
    """Snapshot paths for a set of books, oldest→newest."""
    path = db_path or DB_PATH
    if not path:
        return []
    base = os.path.splitext(os.path.basename(path))[0]
    bdir = _backup_dir(path)
    if not os.path.isdir(bdir):
        return []
    paths = [os.path.join(bdir, fn) for fn in os.listdir(bdir)
             if fn.startswith(base + '.') and fn.endswith('.db')]
    # mtime order, name as tiebreak — collision-suffixed same-second snapshots
    # would otherwise sort as older than they are
    return sorted(paths, key=lambda p: (os.path.getmtime(p), p))

def backup_books(force=False):
    """Snapshot the open books to backups/<name>.<yyyymmdd-hhmmss>.db.

    Checkpoints the WAL first (so the copy is the WHOLE state, not the state
    minus recent commits), snapshots via VACUUM INTO (compact + consistent),
    verifies the snapshot with quick_check before keeping it, then rotates to
    the newest BACKUP_KEEP. Auto-runs once per day at open; force=True for a
    manual backup. Returns the snapshot path, or None if today's exists."""
    path = DB_PATH
    if not path:
        raise ValueError("No books open")
    base = os.path.splitext(os.path.basename(path))[0]
    stamp = datetime.now().strftime('%Y%m%d-%H%M%S')
    if not force:
        today_prefix = f"{base}.{stamp[:8]}"
        if any(os.path.basename(p).startswith(today_prefix) for p in list_backups(path)):
            return None
    bdir = _backup_dir(path)
    os.makedirs(bdir, exist_ok=True)
    dest = os.path.join(bdir, f"{base}.{stamp}.db")
    n = 1
    while os.path.exists(dest):   # two snapshots in one second must not collide
        dest = os.path.join(bdir, f"{base}.{stamp}-{n}.db")
        n += 1
    tmp = dest + '.tmp'
    if os.path.exists(tmp):
        os.remove(tmp)
    try:
        with get_db() as db:
            db.execute("PRAGMA wal_checkpoint(TRUNCATE)")
            db.execute("VACUUM INTO ?", (tmp,))
        chk = sqlite3.connect(tmp)
        ok = chk.execute("PRAGMA quick_check").fetchone()[0]
        chk.close()
        if ok != 'ok':
            raise ValueError(f"snapshot failed its integrity check ({ok})")
        os.replace(tmp, dest)
    except Exception:
        if os.path.exists(tmp):
            try: os.remove(tmp)
            except OSError: pass
        raise
    # Rotate — newest BACKUP_KEEP stay
    snaps = list_backups(path)
    for old in snaps[:-BACKUP_KEEP]:
        try: os.remove(old)
        except OSError: pass
    return dest

def re_repair_note():
    """What the retained-earnings repair did when this file was opened, if it
    ran. Empty list = nothing to report. Cleared on every open."""
    return list(_re_repair)


def backup_status():
    """Status line data for the UIs: last snapshot, count, any open-time error."""
    snaps = list_backups()
    return {
        'last': os.path.basename(snaps[-1]) if snaps else '',
        'count': len(snaps),
        'note': _backup_note,
        'error': _backup_note.startswith('BACKUP FAILED'),
    }

def restore_backup(db_path, snapshot):
    """v182 — put a snapshot back as the books: the ONE safe way.

    Copying a snapshot over books.db by hand is NOT a restore while a
    books.db-wal sits beside it: SQLite replays that WAL onto the copy, so the
    "restored" books come back WITH the work the restore was meant to remove,
    and pass every check (the outside review, 2026-10-25). This door closes the
    books if this process has them open, refuses if anything else holds them,
    checks the snapshot in full, MOVES the current books.db and its -wal/-shm
    into backups/before-restore-<stamp>/ (nothing is deleted, so the restore
    itself can be undone), then copies the snapshot in with nothing beside it.

    snapshot: a file name from backups/ (or its full path). It must be one of
    THESE books' snapshots. Returns {'restored', 'from', 'set_aside', 'moved'}."""
    import shutil
    path = os.path.abspath(db_path)
    snaps = [os.path.abspath(p) for p in list_backups(path)]
    snap = os.path.abspath(snapshot if os.path.isabs(snapshot)
                           else os.path.join(_backup_dir(path), snapshot))
    if snap not in snaps:
        have = ', '.join(os.path.basename(p) for p in snaps[-5:]) or 'none yet'
        raise ValueError(f"'{snapshot}' is not a snapshot of these books "
                         f"(newest: {have}).")
    # immutable: read it without creating -wal/-shm beside the snapshot
    chk = sqlite3.connect(f'file:{snap}?mode=ro&immutable=1', uri=True)
    try:
        ok = chk.execute('PRAGMA integrity_check').fetchone()[0]
    except sqlite3.DatabaseError as e:
        ok = str(e)
    finally:
        chk.close()
    if ok != 'ok':
        raise ValueError(f"{os.path.basename(snap)} failed its integrity check "
                         f"({ok}). Pick another snapshot.")
    who = None
    if DB_PATH and os.path.abspath(DB_PATH) == path:
        try:
            who = current_actor()
        except ValueError:
            pass
    if DB_PATH and os.path.abspath(DB_PATH) == path:
        checkpoint_books()
        set_db_path(None)                 # releases this process's lock
    held = books_lock_state(path)
    if held is not None:
        raise ValueError(f"These books are open somewhere else, so they cannot "
                         f"be restored now. {held}")
    stamp = datetime.now().strftime('%Y%m%d-%H%M%S')
    aside = os.path.join(_backup_dir(path), f'before-restore-{stamp}')
    n = 1
    while os.path.exists(aside):
        aside = os.path.join(_backup_dir(path), f'before-restore-{stamp}-{n}')
        n += 1
    os.makedirs(aside)
    moved = []
    for suffix in ('', '-wal', '-shm'):
        if os.path.exists(path + suffix):
            shutil.move(path + suffix, os.path.join(aside, os.path.basename(path + suffix)))
            moved.append(os.path.basename(path + suffix))
    tmp = path + '.restoring'
    shutil.copy2(snap, tmp)
    os.replace(tmp, path)
    _carry_audit(path, os.path.join(aside, os.path.basename(path)), who, os.path.basename(snap))
    return {'restored': path, 'from': os.path.basename(snap),
            'set_aside': aside, 'moved': moved}

def _carry_audit(path, prior_path, who, snap_name):
    """v189: a restore rewinds the books, never the log. The snapshot's log
    is a prefix of the log being set aside (rows are only ever appended), so
    the rows after it are carried across, the users with them, and the
    restore itself is the next line."""
    con = sqlite3.connect(path)
    note = ''
    try:
        con.executescript(SCHEMA)
        if os.path.exists(prior_path):
            try:
                con.execute("ATTACH DATABASE ? AS prior", (prior_path,))
                names = {r[0] for r in con.execute("SELECT name FROM prior.sqlite_master")}
                if 'audit' in names:
                    top = con.execute("SELECT COALESCE(MAX(id), 0) FROM main.audit").fetchone()[0]
                    con.execute("INSERT INTO main.audit SELECT * FROM prior.audit WHERE id > ?", (top,))
                if 'users' in names:
                    con.execute("INSERT OR IGNORE INTO main.users SELECT * FROM prior.users")
                con.commit()
            except sqlite3.DatabaseError as e:
                # Books too damaged to read are exactly when a restore happens.
                # The restore must still work; the gap is said, not hidden.
                con.rollback()
                note = (f" The log after the snapshot could NOT be carried across: the books "
                        f"set aside are unreadable ({e}).")
            finally:
                try:
                    con.execute("DETACH DATABASE prior")
                except sqlite3.DatabaseError:
                    pass
        w = who or {'id': '', 'initials': '', 'role': ''}
        con.execute("INSERT INTO audit(user_id, initials, role, door, action, summary) "
                    "VALUES(?,?,?,?,'restore',?)",
                    (w['id'], w['initials'], w['role'], _actor['door'],
                     f"books restored from snapshot {snap_name}; the books before it are in "
                     f"backups/{os.path.basename(os.path.dirname(prior_path))}/." + note))
        con.commit()
    finally:
        con.close()

def checkpoint_books():
    """Fold the WAL into the main db file (best-effort). Called on close so the
    cloud-synced single .db file is complete at rest."""
    if not DB_PATH:
        return
    try:
        with get_db() as db:
            db.execute("PRAGMA wal_checkpoint(TRUNCATE)")
    except Exception:
        pass

def _ensure_columns():
    """Add columns that may be missing from older database files."""
    with get_db() as db:
        cols = {r[1] for r in db.execute("PRAGMA table_info(lines)").fetchall()}
        if 'doc_on_file' not in cols:
            db.execute("ALTER TABLE lines ADD COLUMN doc_on_file INTEGER DEFAULT 0")
        txn_cols = {r[1] for r in db.execute("PRAGMA table_info(transactions)").fetchall()}
        if 'import_batch' not in txn_cols:
            # '' = manual entry; 'imp-YYYYMMDD-HHMMSS' = tagged file import.
            # The tag is what makes an import a deletable unit (delete-and-redo).
            db.execute("ALTER TABLE transactions ADD COLUMN import_batch TEXT DEFAULT ''")
        if 'created_by' not in txn_cols:
            # v189: user ids (users.id). '' = posted before the log started.
            db.execute("ALTER TABLE transactions ADD COLUMN created_by TEXT DEFAULT ''")
            db.execute("ALTER TABLE transactions ADD COLUMN changed_by TEXT DEFAULT ''")
            db.execute("ALTER TABLE transactions ADD COLUMN changed_at TEXT DEFAULT ''")
        # Indexed HERE, not in SCHEMA: the column arrives by ALTER above, and a
        # CREATE INDEX on a column that does not exist yet aborts the whole
        # schema script. opening_batch() probes this on every home page load.
        db.execute("CREATE INDEX IF NOT EXISTS idx_txn_batch "
                   "ON transactions(import_batch)")
        acct_cols = {r[1] for r in db.execute("PRAGMA table_info(accounts)").fetchall()}
        if 'gifi_code' not in acct_cols:
            db.execute("ALTER TABLE accounts ADD COLUMN gifi_code TEXT DEFAULT ''")
        if 'gifi_code_else' not in acct_cols:
            # v171: the second code of an asset/liability PAIR, for a balance
            # that can sit on either side (due to/from related, shareholder
            # loan, bank overdraft). The export files a debit balance on the
            # pair's asset code and a credit on its liability code.
            # '' = one code whatever the balance.
            db.execute("ALTER TABLE accounts ADD COLUMN gifi_code_else TEXT DEFAULT ''")
        if 'interco_book' not in acct_cols:
            # The related company's books (its ID, e.g. ACME001, or a
            # path) and the matching account there. A linked pair must agree.
            db.execute("ALTER TABLE accounts ADD COLUMN interco_book TEXT DEFAULT ''")
            db.execute("ALTER TABLE accounts ADD COLUMN interco_account TEXT DEFAULT ''")
        if 'next_ref' not in acct_cols:
            # Auto-numbered references [Next Ref#]: >0 = auto-numbered for manual entry on
            # this account (cheque/invoice numbers); 0 = off (random refs).
            db.execute("ALTER TABLE accounts ADD COLUMN next_ref INTEGER DEFAULT 0")
        if 'leadsheet' not in acct_cols:
            # Working-paper lead-sheet code (CaseWare-style: A, B-1, E-1…) —
            # groups accounts under a lead sheet; mirrors the GIFI mapping idea.
            db.execute("ALTER TABLE accounts ADD COLUMN leadsheet TEXT DEFAULT ''")
        wp_cols = {r[1] for r in db.execute("PRAGMA table_info(workpapers)").fetchall()}
        if wp_cols and 'folder_id' not in wp_cols:
            db.execute("ALTER TABLE workpapers ADD COLUMN folder_id INTEGER DEFAULT 0")
        ri_cols = {r[1] for r in db.execute("PRAGMA table_info(report_items)").fetchall()}
        if 'ref_mark' not in ri_cols:
            # The red pencil: working-paper index mark (E-1, B-2.1) shown beside
            # the numbers on statements.
            db.execute("ALTER TABLE report_items ADD COLUMN ref_mark TEXT DEFAULT ''")
        if 'system' not in acct_cols:
            # Grid MAINTAINS this account: it is created, positioned and posted
            # to by a module (conversion, opening RE), not by the operator. Not a
            # lock — you can still open it and read it — but the interface says
            # so, because casually posting to one corrupts what it represents.
            db.execute("ALTER TABLE accounts ADD COLUMN system INTEGER DEFAULT 0")
        if 'computed' not in acct_cols:
            # '' = normal; 'open:<ACCT>'/'close:<ACCT>' = a derived, off-book line whose
            # value is the perpetual balance of <ACCT> as of the report period start/end
            # (used for the computed Opening/Closing Retained Earnings lines).
            db.execute("ALTER TABLE accounts ADD COLUMN computed TEXT DEFAULT ''")
        lh_cols = {r[1] for r in db.execute("PRAGMA table_info(lock_history)").fetchall()}
        if lh_cols and 'accepted_fp' not in lh_cols:
            # v175: the operator's "this window's change was meant", recorded
            # like the reopen itself (lock <date> --accept "<reason>").
            for col, typ in (('accepted_at', "TEXT DEFAULT ''"), ('accepted_note', "TEXT DEFAULT ''"),
                             ('accepted_fp', "TEXT DEFAULT ''"), ('accepted_count', 'INTEGER DEFAULT 0')):
                db.execute(f"ALTER TABLE lock_history ADD COLUMN {col} {typ}")

def _ensure_data_gens():
    """Two in-file generation counters, bumped by TRIGGERS so no write path can
    forget them: 'balance_gen' moves when MONEY moves (lines, transaction
    dates/deletes), 'chain_gen' when the accumulation WIRING moves (total-tos,
    what sits on a report, an account's name/side/computed mode). The balance
    cache invalidates on balance_gen alone — so moving a line on a statement,
    saving a column layout or pencilling a ref mark no longer throws away every
    computed column and re-adds the book (on a 318k-transaction file that was
    seconds of dead time per click). Position-only moves deliberately bump
    NEITHER: an UPDATE that only sets position/indent/description is furniture."""
    with get_db() as db:
        existing_gens = {r[0] for r in db.execute(
            "SELECT key FROM meta WHERE key IN ('balance_gen','chain_gen')").fetchall()}
        if 'balance_gen' not in existing_gens:
            db.execute("INSERT OR IGNORE INTO meta(key, value) VALUES('balance_gen','0')")
        if 'chain_gen' not in existing_gens:
            db.execute("INSERT OR IGNORE INTO meta(key, value) VALUES('chain_gen','0')")
        bump_b = ("UPDATE meta SET value = CAST(value AS INTEGER) + 1 "
                  "WHERE key='balance_gen';")
        bump_c = ("UPDATE meta SET value = CAST(value AS INTEGER) + 1 "
                  "WHERE key='chain_gen';")
        for name, when in (
            ('trg_balgen_lines_i', 'AFTER INSERT ON lines'),
            ('trg_balgen_lines_u', 'AFTER UPDATE ON lines'),
            ('trg_balgen_lines_d', 'AFTER DELETE ON lines'),
            ('trg_balgen_txn_u',   'AFTER UPDATE OF date ON transactions'),
            ('trg_balgen_txn_d',   'AFTER DELETE ON transactions'),
        ):
            db.execute(f"CREATE TRIGGER IF NOT EXISTS {name} {when} "
                       f"BEGIN {bump_b} END")
        for name, when in (
            ('trg_chaingen_ri_i', 'AFTER INSERT ON report_items'),
            ('trg_chaingen_ri_d', 'AFTER DELETE ON report_items'),
            ('trg_chaingen_ri_u', 'AFTER UPDATE OF account_id, item_type, '
             'total_to_1, total_to_2, total_to_3, total_to_4, total_to_5, '
             'total_to_6 ON report_items'),
            ('trg_chaingen_acct_u', 'AFTER UPDATE OF name, normal_balance, '
             'computed, account_type ON accounts'),
        ):
            db.execute(f"CREATE TRIGGER IF NOT EXISTS {name} {when} "
                       f"BEGIN {bump_c} END")


_gens_mirror = {'path': None, 'gens': (0, 0)}

def _data_gens():
    """(balance_gen, chain_gen) as ints. Served from the in-process mirror when
    it is current (warm cache asks open no connection); read from the file and
    mirrored otherwise."""
    if _gens_mirror['path'] == DB_PATH:
        return _gens_mirror['gens']
    with get_db() as db:
        rows = db.execute("SELECT key, value FROM meta WHERE key IN "
                          "('balance_gen','chain_gen')").fetchall()
    d = {r[0]: int(r[1] or 0) for r in rows}
    gens = (d.get('balance_gen', 0), d.get('chain_gen', 0))
    _gens_mirror.update({'path': DB_PATH, 'gens': gens})
    return gens


SCHEMA = """
CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT);

CREATE TABLE IF NOT EXISTS reports (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    description TEXT DEFAULT '',
    sort_order INTEGER DEFAULT 0,
    period_begin TEXT DEFAULT '',
    period_end TEXT DEFAULT ''
);

CREATE TABLE IF NOT EXISTS report_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    report_id INTEGER NOT NULL REFERENCES reports(id),
    position INTEGER NOT NULL DEFAULT 0,
    item_type TEXT NOT NULL DEFAULT 'account'
        CHECK(item_type IN ('account','total','label','separator')),
    description TEXT DEFAULT '',
    account_id INTEGER REFERENCES accounts(id),
    indent INTEGER DEFAULT 0,
    total_to_1 TEXT DEFAULT '',
    total_to_2 TEXT DEFAULT '',
    total_to_3 TEXT DEFAULT '',
    total_to_4 TEXT DEFAULT '',
    total_to_5 TEXT DEFAULT '',
    total_to_6 TEXT DEFAULT '',
    sep_style TEXT DEFAULT '' CHECK(sep_style IN ('','single','double','blank'))
);

CREATE TABLE IF NOT EXISTS accounts (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT UNIQUE NOT NULL,
    description TEXT DEFAULT '',
    normal_balance TEXT NOT NULL CHECK(normal_balance IN ('D','C')),
    account_type TEXT DEFAULT 'posting' CHECK(account_type IN ('posting','total')),
    account_number TEXT DEFAULT '',
    notes TEXT DEFAULT '',
    computed TEXT DEFAULT ''
);

CREATE TABLE IF NOT EXISTS transactions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    date TEXT NOT NULL,
    reference TEXT DEFAULT '',
    description TEXT DEFAULT '',
    created_at TEXT DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS lines (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    transaction_id INTEGER NOT NULL REFERENCES transactions(id) ON DELETE CASCADE,
    account_id INTEGER NOT NULL REFERENCES accounts(id),
    amount INTEGER NOT NULL,
    description TEXT DEFAULT '',
    reconciled INTEGER DEFAULT 0,
    doc_on_file INTEGER DEFAULT 0,
    sort_order INTEGER DEFAULT 0
);

CREATE INDEX IF NOT EXISTS idx_lines_txn ON lines(transaction_id);
CREATE INDEX IF NOT EXISTS idx_lines_acct_amount ON lines(account_id, amount);
-- superseded by the covering index above, which serves everything it did
DROP INDEX IF EXISTS idx_lines_acct;
CREATE INDEX IF NOT EXISTS idx_txn_date ON transactions(date);

CREATE TABLE IF NOT EXISTS tax_codes (
    id TEXT PRIMARY KEY,
    description TEXT DEFAULT '',
    rate_percent REAL NOT NULL DEFAULT 0,
    collected_account TEXT DEFAULT '',
    paid_account TEXT DEFAULT ''
);

CREATE TABLE IF NOT EXISTS import_rules (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    keyword TEXT NOT NULL,
    account_name TEXT NOT NULL,
    tax_code TEXT DEFAULT '',
    priority INTEGER DEFAULT 0,
    notes TEXT DEFAULT ''
);
CREATE INDEX IF NOT EXISTS idx_rules_kw ON import_rules(keyword);

CREATE TABLE IF NOT EXISTS workpapers (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    fy TEXT DEFAULT '',
    ref TEXT NOT NULL,
    description TEXT DEFAULT '',
    path TEXT DEFAULT '',
    prep_by TEXT DEFAULT '',
    rev_by TEXT DEFAULT '',
    to_print INTEGER DEFAULT 0,
    folder_id INTEGER DEFAULT 0,
    UNIQUE(fy, ref)
);

CREATE TABLE IF NOT EXISTS wp_folders (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    parent_id INTEGER,
    sort INTEGER DEFAULT 0
);

CREATE TABLE IF NOT EXISTS lock_history (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    at TEXT DEFAULT (datetime('now','localtime')),
    from_date TEXT DEFAULT '',
    to_date TEXT DEFAULT '',
    via TEXT DEFAULT '',
    fingerprint TEXT DEFAULT '',
    txn_count INTEGER DEFAULT 0,
    accepted_at TEXT DEFAULT '',
    accepted_note TEXT DEFAULT '',
    accepted_fp TEXT DEFAULT '',
    accepted_count INTEGER DEFAULT 0
);

-- v188: pinned balances. A sticky note on one line's running balance; posts
-- nothing. No foreign key to lines on purpose: a pin outlives its line so a
-- deletion shows as 'gone' instead of the pin quietly vanishing. date and
-- description record where it sat, for that case.
CREATE TABLE IF NOT EXISTS pins (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account_id INTEGER NOT NULL,
    line_id INTEGER NOT NULL UNIQUE,
    amount INTEGER NOT NULL,
    memo TEXT DEFAULT '',
    date TEXT DEFAULT '',
    description TEXT DEFAULT '',
    created_at TEXT DEFAULT (datetime('now','localtime')),
    updated_at TEXT DEFAULT (datetime('now','localtime'))
);
CREATE INDEX IF NOT EXISTS idx_pins_acct ON pins(account_id);

-- v189: who did what. A user is a permanent random id (never reused: a user
-- who leaves is retired, not deleted), a role, a name and unique initials.
-- Slots 1-3 are people, 4-6 agents; slot 0 is the unnamed agent ('AI').
-- edit_date: this user cannot add, change or delete anything dated on or
-- before it (the lock date is the floor for everyone).
CREATE TABLE IF NOT EXISTS users (
    id TEXT PRIMARY KEY,
    slot INTEGER NOT NULL DEFAULT 0,
    role TEXT NOT NULL CHECK(role IN ('human','ai')),
    name TEXT NOT NULL,
    initials TEXT NOT NULL,
    edit_date TEXT DEFAULT '',
    password_hash TEXT DEFAULT '',
    active INTEGER DEFAULT 1,
    created_at TEXT DEFAULT (datetime('now','localtime'))
);

-- v189: the audit log. One row per change, written in the SAME database
-- transaction as the change, so a row exists exactly when the change does.
-- Initials and role are copied in so a row reads the same forever.
CREATE TABLE IF NOT EXISTS audit (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    at TEXT DEFAULT (datetime('now','localtime')),
    user_id TEXT DEFAULT '',
    initials TEXT DEFAULT '',
    role TEXT DEFAULT '',
    door TEXT DEFAULT '',
    action TEXT NOT NULL,
    txn_id INTEGER,
    batch TEXT DEFAULT '',
    summary TEXT DEFAULT '',
    detail TEXT DEFAULT ''
);
CREATE INDEX IF NOT EXISTS idx_audit_txn ON audit(txn_id);
-- Append-only through every connection, ours or anyone's.
CREATE TRIGGER IF NOT EXISTS audit_no_update BEFORE UPDATE ON audit
BEGIN SELECT RAISE(ABORT, 'The audit log is append-only.'); END;
CREATE TRIGGER IF NOT EXISTS audit_no_delete BEFORE DELETE ON audit
BEGIN SELECT RAISE(ABORT, 'The audit log is append-only.'); END;
"""

# ─── Users and the audit log ───────────────────────────────────────
# "Who made this change" — answered on every row, through every door.
#
# WHO is decided by the DOOR, never by what a caller says about itself: the
# browser is the person at this machine (the install's "signs as" name, e.g.
# Jane Doe → JD); the CLI and MCP are agents. An agent may NAME itself (GRID_AGENT,
# e.g. "Claude"), which registers it as an AI user the first time it acts, but
# it can never be a person: initials are unique, so an agent calling itself
# "Jane Doe" is refused rather than stamped JD. An agent that names nobody is
# the unnamed agent, 'AI'. Users live in the books (users table), each with a
# permanent random id; the log stores the id, the initials are the label.
#
# WHAT is the audit table, written in the same database transaction as the
# change it records, append-only by trigger. Every transaction also carries
# created_by / changed_by / changed_at, so "who posted this" is on the row.
#
# The honest limit (README says it too): this guards GridTRX's doors, not the
# file. Anyone who can write the books file directly can go around it.
ROLE_HUMAN, ROLE_AI = 'human', 'ai'
UNNAMED_AI = 'u-ai'
USER_SLOTS = {ROLE_HUMAN: (1, 2, 3), ROLE_AI: (4, 5, 6)}

# The actor this PROCESS acts as: one door per process (the browser server,
# a CLI run, an MCP server), so a module setting, not per-thread. Resolved to
# a users row lazily, per set of books (ids belong to the books).
_actor = {'name': '', 'role': ROLE_AI, 'door': 'direct'}
_actor_user = {'path': None, 'user': None}

def act_as(name='', role=ROLE_AI, door='direct'):
    """Set who this process acts as. role 'human' only from the browser door;
    name '' with role 'ai' = the unnamed agent."""
    if role not in (ROLE_HUMAN, ROLE_AI):
        raise ValueError(f"role must be 'human' or 'ai', not {role!r}")
    name = ' '.join((name or '').split())
    if (name, role, door) != (_actor['name'], _actor['role'], _actor['door']):
        _actor.update({'name': name, 'role': role, 'door': door})
        _actor_user.update({'path': None, 'user': None})

def initials_for(name):
    """'Jane Doe' → JD, 'Alex S' → AS, one word 'Claude' → CL."""
    words = [w for w in (name or '').replace('.', ' ').split() if w[:1].isalnum()]
    if len(words) >= 2:
        return ''.join(w[0] for w in words)[:3].upper()
    return (words[0][:2] if words else '').upper()

def _new_user_id(db):
    import secrets
    while True:
        uid = 'u-' + secrets.token_hex(3)
        if not db.execute("SELECT 1 FROM users WHERE id=?", (uid,)).fetchone():
            return uid

def _ensure_unnamed_ai(db):
    if not db.execute("SELECT 1 FROM users WHERE id=?", (UNNAMED_AI,)).fetchone():
        db.execute("INSERT INTO users(id, slot, role, name, initials) VALUES(?,0,'ai',"
                   "'Unnamed agent','AI')", (UNNAMED_AI,))

def _register(db, name, role):
    """The users row for (name, role), created on first use. Refused when the
    initials belong to someone else, or every slot for that role is taken."""
    _ensure_unnamed_ai(db)
    if role == ROLE_AI and not name:
        return dict(db.execute("SELECT * FROM users WHERE id=?", (UNNAMED_AI,)).fetchone())
    if role == ROLE_HUMAN and not name:
        name = 'Operator'
    row = db.execute("SELECT * FROM users WHERE active=1 AND role=? AND lower(name)=lower(?)",
                     (role, name)).fetchone()
    if row:
        return dict(row)
    ini = initials_for(name)
    if not ini:
        raise ValueError(f"'{name}' has no initials to sign with. Use a name with letters in it.")
    clash = db.execute("SELECT * FROM users WHERE active=1 AND initials=?", (ini,)).fetchone()
    if clash:
        who = 'a person' if clash['role'] == ROLE_HUMAN else 'an agent'
        raise ValueError(f"Refused: the initials {ini} already belong to {clash['name']} "
                         f"({who}, {clash['id']}). "
                         + ("An agent cannot sign as a person. " if role == ROLE_AI
                            and clash['role'] == ROLE_HUMAN else '')
                         + "Use a different name (GRID_AGENT for an agent).")
    used = {r['slot'] for r in db.execute("SELECT slot FROM users WHERE active=1 AND role=?", (role,))}
    free = [s for s in USER_SLOTS[role] if s not in used]
    if not free:
        kind = 'people' if role == ROLE_HUMAN else 'agents'
        raise ValueError(f"Refused: all {len(USER_SLOTS[role])} slots for {kind} are taken in these "
                         f"books. Retire one in Options > Users first.")
    uid = _new_user_id(db)
    db.execute("INSERT INTO users(id, slot, role, name, initials) VALUES(?,?,?,?,?)",
               (uid, free[0], role, name, ini))
    _audit(db, 'user', summary=f"user added: {ini} {name} ({role}, slot {free[0]}, {uid})",
           detail={'user': uid}, who={'id': uid, 'initials': ini, 'role': role})
    return dict(db.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone())

def current_actor(db=None):
    """The users row this process acts as, plus 'door'. Registers it on first
    use in these books (needs `db` to write; any write path has one)."""
    if _actor_user['path'] != DB_PATH or not _actor_user['user']:
        if db is not None:
            u = _register(db, _actor['name'], _actor['role'])
        else:
            with get_db() as db2:
                u = _register(db2, _actor['name'], _actor['role'])
        _actor_user.update({'path': DB_PATH, 'user': u})
    return {**_actor_user['user'], 'door': _actor['door']}

def _forget_actor():
    _actor_user.update({'path': None, 'user': None})

def _audit(db, action, txn_id=None, batch='', summary='', detail=None, who=None):
    """Write one audit row on the caller's connection: it commits or rolls
    back WITH the change it records."""
    import json as _json
    a = who or current_actor(db)
    db.execute("INSERT INTO audit(user_id, initials, role, door, action, txn_id, batch, summary, detail) "
               "VALUES(?,?,?,?,?,?,?,?,?)",
               (a['id'], a['initials'], a['role'], _actor['door'], action, txn_id, batch or '',
                summary, _json.dumps(detail, default=str) if detail else ''))

def _txn_snapshot(db, txn_id):
    """A transaction as words and numbers, for before/after."""
    t = db.execute("SELECT id, date, reference, description FROM transactions WHERE id=?",
                   (txn_id,)).fetchone()
    if not t:
        return None
    lines = [[r['name'], r['amount'], r['description'] or '']
             for r in db.execute("""SELECT a.name, l.amount, l.description FROM lines l
                                    JOIN accounts a ON a.id=l.account_id
                                    WHERE l.transaction_id=? ORDER BY l.sort_order, l.id""",
                                 (txn_id,))]
    return {'date': t['date'], 'ref': t['reference'] or '', 'desc': t['description'] or '',
            'lines': lines}

def _snap_words(s):
    if not s:
        return '(none)'
    legs = ' / '.join(f"{n} {fmt_amount_plain(c)}" for n, c, _ in s['lines'])
    return f"{s['date']} {s['ref']} {s['desc'][:40]}: {legs}"

def _audit_post(db, txn_id, action='post'):
    s = _txn_snapshot(db, txn_id)
    _audit(db, action, txn_id, summary=f"{action} #{txn_id} {_snap_words(s)}", detail={'after': s})

def _audit_edit(db, txn_id, before, action='edit'):
    """Stamp changed_by and log before/after — only when something changed."""
    after = _txn_snapshot(db, txn_id)
    if after == before:
        return False
    a = current_actor(db)
    db.execute("UPDATE transactions SET changed_by=?, changed_at=datetime('now','localtime') WHERE id=?",
               (a['id'], txn_id))
    _audit(db, action, txn_id, summary=f"{action} #{txn_id} was {_snap_words(before)}; "
                                       f"now {_snap_words(after)}",
           detail={'before': before, 'after': after})
    return True

def _audit_delete(db, txn_id, before, action='delete', batch=''):
    _audit(db, action, txn_id, batch=batch,
           summary=f"{action} #{txn_id} {_snap_words(before)}", detail={'before': before})

# v197: an account's own fields, the ones a person or an agent sets on purpose.
# Field name -> the word the log uses for it.
ACCOUNT_FIELDS = {
    'description': 'description',
    'account_number': 'number',
    'gifi_code': 'GIFI',
    'gifi_code_else': 'GIFI else',
    'leadsheet': 'lead sheet',
    'normal_balance': 'normal balance',
    'interco_book': 'related-company book',
    'interco_account': 'related-company account',
}

def _set_account_fields(db, account_id, **fields):
    """v197: THE write for an account's own fields (ACCOUNT_FIELDS). Every door
    that changes one comes here, on its own connection, so the change and its
    audit row commit or roll back together. One 'account' row per field that
    actually changes: who (the actor), the account, the field, before, after.
    A value of None means leave that field alone; a write that changes nothing
    writes nothing and logs nothing. Returns the fields changed."""
    bad = set(fields) - set(ACCOUNT_FIELDS)
    if bad:
        raise ValueError(f"Not an account field this door sets: {', '.join(sorted(bad))}")
    row = db.execute("SELECT * FROM accounts WHERE id=?", (account_id,)).fetchone()
    if not row:
        raise ValueError(f"Account not found: id {account_id}")
    changed = [(f, str(row[f] or ''), str(v)) for f, v in fields.items()
               if v is not None and str(row[f] or '') != str(v)]
    if not changed:
        return []
    db.execute(f"UPDATE accounts SET {', '.join(f + '=?' for f, _, _ in changed)} WHERE id=?",
               [new for _, _, new in changed] + [account_id])
    said = lambda v: f'"{v}"' if v else '(none)'
    for f, old, new in changed:
        _audit(db, 'account', summary=f"{row['name']} {ACCOUNT_FIELDS[f]}: {said(old)} -> {said(new)}",
               detail={'account': row['name'], 'account_id': account_id, 'field': f,
                       'before': old, 'after': new})
    return [f for f, _, _ in changed]

# Every action the log writes, for the doors that filter by one.
AUDIT_ACTIONS = ('post', 'memo', 'post-batch', 'edit', 'recode', 'move', 'delete', 'delete-aje',
                 'delete-batch', 'account', 'lock', 'lock-accept', 'pin', 'user', 'delete-report',
                 'unlink-total', 'delete-total', 'restore', 'start')

def _audit_batch_delete(db, batch_id, n):
    r = db.execute("SELECT MIN(id) a, MAX(id) b, MIN(date) d1, MAX(date) d2 FROM transactions "
                   "WHERE import_batch=?", (batch_id,)).fetchone()
    _audit(db, 'delete-batch', batch=batch_id,
           summary=f"deleted batch {batch_id}: {n} entr{'y' if n == 1 else 'ies'}, "
                   f"#{r['a']}-#{r['b']}, dated {r['d1']} to {r['d2']}",
           detail={'count': n, 'first_txn': r['a'], 'last_txn': r['b']})

# Public names for the browser routes that edit on their own connection.
txn_snapshot = _txn_snapshot
audit_edit = _audit_edit

def ensure_users():
    """On every open: the unnamed agent exists, and a log that has never run
    starts with one honest line about what was already there."""
    with get_db() as db:
        _ensure_unnamed_ai(db)
        if not db.execute("SELECT 1 FROM audit LIMIT 1").fetchone():
            n = db.execute("SELECT COUNT(*) FROM transactions").fetchone()[0]
            _audit(db, 'start', summary=f"audit log started; {n} transaction(s) already on file "
                                        f"(posted before the log, no author recorded)",
                   who={'id': '', 'initials': '', 'role': ''})

def get_users(include_retired=False):
    with get_db() as db:
        sql = "SELECT * FROM users" + ("" if include_retired else " WHERE active=1")
        return [dict(r) for r in db.execute(sql + " ORDER BY slot, created_at")]

def user_by_id(uid):
    with get_db() as db:
        r = db.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
    return dict(r) if r else None

def _require_person(db):
    a = current_actor(db)
    if a['role'] != ROLE_HUMAN:
        raise ValueError("Refused: only a person changes users (Options > Users in the browser). "
                         "An agent cannot change who may do what.")
    return a

def set_user_edit_date(uid, edit_date):
    """A person sets anyone's edit date ('' = none, only the lock applies)."""
    edit_date = (edit_date or '').strip()
    if edit_date:
        nd = normalize_date(edit_date)
        if not nd:
            raise ValueError(f"'{edit_date}' is not a date. Use YYYY-MM-DD, or leave it blank.")
        edit_date = nd
    with get_db() as db:
        _require_person(db)
        u = db.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
        if not u:
            raise ValueError(f"No user {uid}.")
        if (u['edit_date'] or '') == edit_date:
            return dict(u)
        db.execute("UPDATE users SET edit_date=? WHERE id=?", (edit_date, uid))
        _audit(db, 'user', summary=f"edit date for {u['initials']} ({uid}): "
                                   f"{u['edit_date'] or '(none)'} -> {edit_date or '(none)'}",
               detail={'user': uid, 'before': u['edit_date'] or '', 'after': edit_date})
    _forget_actor()
    return user_by_id(uid)

def set_user_active(uid, active):
    """Retire (or bring back) a user. The id is never reused or deleted, so
    every log line keeps pointing at the right person."""
    with get_db() as db:
        me = _require_person(db)
        u = db.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
        if not u:
            raise ValueError(f"No user {uid}.")
        if uid == UNNAMED_AI:
            raise ValueError("The unnamed agent cannot be retired; give it an edit date instead.")
        if uid == me['id'] and not active:
            raise ValueError("You cannot retire yourself.")
        if active and not u['active']:
            if db.execute("SELECT 1 FROM users WHERE active=1 AND initials=?", (u['initials'],)).fetchone():
                raise ValueError(f"{u['initials']} is in use by another user now.")
            used = {r['slot'] for r in db.execute("SELECT slot FROM users WHERE active=1 AND role=?",
                                                  (u['role'],))}
            if u['slot'] in used:
                free = [s for s in USER_SLOTS[u['role']] if s not in used]
                if not free:
                    raise ValueError("Every slot for that role is taken; retire someone first.")
                db.execute("UPDATE users SET slot=? WHERE id=?", (free[0], uid))
        db.execute("UPDATE users SET active=? WHERE id=?", (1 if active else 0, uid))
        _audit(db, 'user', summary=f"{'reinstated' if active else 'retired'} {u['initials']} "
                                   f"{u['name']} ({uid})", detail={'user': uid})
    _forget_actor()
    return user_by_id(uid)

def _agent_floor(db):
    """v190: the strictest edit date of any active agent, and whose it is.
    An agent names itself (GRID_AGENT), so a date that held only one name
    would be escaped by dropping or changing the name. One floor holds them all."""
    r = db.execute("SELECT initials, edit_date FROM users WHERE role='ai' AND active=1 "
                   "AND edit_date != '' ORDER BY edit_date DESC LIMIT 1").fetchone()
    return (r['edit_date'], r['initials']) if r else ('', '')

def effective_lock(db=None):
    """The date this actor cannot write on or before: the later of the books'
    lock date and the actor's edit date (for an agent, the strictest edit date
    of ANY agent, v190). (date, words for a refusal)."""
    if db is None:
        with get_db() as db2:
            return effective_lock(db2)
    lock = _meta_on(db, 'lock_date') or ''
    a = current_actor(db)
    if a['role'] == ROLE_AI:
        ed, owner = _agent_floor(db)
        if ed and ed > lock:
            return ed, (f"{a['initials']}'s edit date ({ed})" if owner == a['initials']
                        else f"agents' edit date ({ed}, set on {owner}; it holds every agent)")
        return lock, f"lock date ({lock})"
    ed = a.get('edit_date') or ''
    if ed and ed > lock:
        return ed, f"{a['initials']}'s edit date ({ed})"
    return lock, f"lock date ({lock})"

def get_audit(limit=200, txn_id=None, initials=None, since=None, action=None):
    """The log, newest first. Filters: one transaction, one user (initials),
    on/after a date, one action."""
    sql, params = "SELECT * FROM audit WHERE 1=1", []
    if txn_id is not None:
        sql += " AND txn_id=?"; params.append(int(txn_id))
    if initials:
        sql += " AND initials=?"; params.append(initials.upper())
    if since:
        sql += " AND at >= ?"; params.append(since)
    if action:
        sql += " AND action=?"; params.append(action)
    sql += " ORDER BY id DESC LIMIT ?"; params.append(int(limit))
    with get_db() as db:
        return [dict(r) for r in db.execute(sql, params)]

def txn_authors(txn_id):
    """Who posted and who last changed a transaction: {'posted_by', 'changed_by',
    'changed_at', 'created_at'} as initials ('' = before the log)."""
    with get_db() as db:
        t = db.execute("SELECT created_by, changed_by, changed_at, created_at FROM transactions "
                       "WHERE id=?", (txn_id,)).fetchone()
        if not t:
            return None
        names = {r['id']: r['initials'] for r in db.execute("SELECT id, initials FROM users")}
    return {'posted_by': names.get(t['created_by'], ''), 'posted_by_id': t['created_by'] or '',
            'created_at': t['created_at'] or '',
            'changed_by': names.get(t['changed_by'], ''), 'changed_by_id': t['changed_by'] or '',
            'changed_at': t['changed_at'] or ''}

# ─── Meta ──────────────────────────────────────────────────────────
def get_meta(key, default=''):
    with get_db() as db:
        row = db.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
        return row['value'] if row else default

def set_meta(key, value):
    with get_db() as db:
        db.execute("INSERT OR REPLACE INTO meta(key,value) VALUES(?,?)", (key, value))

def fiscal_anchor():
    """Single source of truth for the current/prior fiscal-year boundaries,
    derived from the BOOK's settings (fiscal_year + fiscal_year_end) — NOT from
    wall-clock time. Returns a dict of ISO date strings, or None if fiscal_year
    is unusable (callers should fall back).

      CY = the fiscal year that ENDS on <fiscal_year>-<fiscal_year_end>.
      PY = the prior fiscal year (the comparative).
    Post-YE activity is anything dated after cy_end — still valid, just after cutoff.
    """
    try:
        fy = int(get_meta('fiscal_year', ''))
    except (ValueError, TypeError):
        return None
    return fiscal_anchor_for(fy)


def fiscal_anchor_for(fy):
    """The same boundaries as fiscal_anchor(), for ANY fiscal year of the book
    (its own month and day). Pure read of fiscal_year_end; writes nothing.
    v195: lets the write-up export read an earlier year end of a perpetual book."""
    from datetime import date, timedelta
    import calendar
    fye_md = get_meta('fiscal_year_end', '') or '12-31'
    try:
        m, d = int(fye_md.split('-')[0]), int(fye_md.split('-')[1])
    except (ValueError, IndexError):
        m, d = 12, 31

    def year_end(y):
        last = calendar.monthrange(y, m)[1]  # clamp (e.g. Feb-29 on a non-leap year)
        return date(y, m, min(d, last))

    def year_start(y):
        return year_end(y - 1) + timedelta(days=1)  # day after prior year-end

    return {
        'fy': fy,
        'cy_start': year_start(fy).isoformat(),
        'cy_end':   year_end(fy).isoformat(),
        'py_start': year_start(fy - 1).isoformat(),
        'py_end':   year_end(fy - 1).isoformat(),
        'next_end': year_end(fy + 1).isoformat(),
    }

# ─── Fiscal dates: two knobs, not one ─────────────────────────────────────
# The year-end being WORKED ON (fiscal_year + fiscal_year_end) is what the
# statements report. How far posting stays open past it is a separate choice
# with exactly two settings: the same year-end, or one year ahead. The
# ceiling is DERIVED from those, never keyed — a free-form ceiling drifts
# away from the year-end the moment either one is edited on its own.

def year_end_on(y, m, d):
    """The year-end date in year <y>, clamped for short months (Feb-29)."""
    import calendar
    return date(y, m, min(d, calendar.monthrange(y, m)[1]))

def _fye_md():
    """(month, day) of the fiscal year end, defaulting to 31 December."""
    try:
        md = (get_meta('fiscal_year_end', '') or '12-31').split('-')
        return int(md[0]), int(md[1])
    except (ValueError, IndexError):
        return 12, 31

def ceiling_for(fy, m, d, mode):
    """The ceiling a given fiscal setting would produce. Pure — no reads."""
    return year_end_on(fy + (1 if mode == 'next' else 0), m, d).isoformat()

def fiscal_ceiling():
    """The last date that may be posted."""
    a = fiscal_anchor()
    if not a:
        return get_meta('fy_end_date', '')   # no usable fiscal year: legacy value stands
    m, d = _fye_md()
    return ceiling_for(a['fy'], m, d, get_meta('fy_ceiling_mode', 'cy'))

def latest_transaction_date():
    """MAX posted date, or '' on empty books."""
    with get_db() as db:
        row = db.execute("SELECT MAX(date) FROM transactions").fetchone()
    return (row[0] or '') if row else ''

def transactions_after(date_str):
    """How many postings sit past a proposed ceiling."""
    with get_db() as db:
        return db.execute("SELECT COUNT(*) FROM transactions WHERE date > ?", (date_str,)).fetchone()[0]

def ensure_fiscal_settings():
    """Migration + healer for the fiscal dates, run from the init_db funnel so
    web/CLI/MCP converge on one answer.

    The legacy `fy_end_date` key held a free-form ceiling stamped ONCE from the
    wall clock when the file was created and never recomputed, so it drifted
    away from the year-end being worked on (a 31-May-2026 file carrying a
    31-Dec-2026 ceiling). It is folded into `fy_ceiling_mode` here and the key
    deleted — one stored fact, not two that can disagree."""
    legacy = get_meta('fy_end_date', '')

    # A file with no fiscal year but a legacy ceiling: adopt the ceiling's date.
    if not get_meta('fiscal_year', '') and legacy:
        try:
            y, m, d = (int(x) for x in legacy.split('-'))
            date(y, m, d)
            set_meta('fiscal_year', str(y))
            if not get_meta('fiscal_year_end', ''):
                set_meta('fiscal_year_end', '%02d-%02d' % (m, d))
        except (ValueError, TypeError):
            pass

    a = fiscal_anchor()
    if not a:
        return   # nothing to derive from; leave the legacy value alone

    if not get_meta('fy_ceiling_mode', ''):
        # NEVER narrow an existing book on migration. A legacy ceiling past the
        # year-end, or postings already dated past it, both mean the operator is
        # working a year ahead.
        mode = 'cy'
        if legacy and legacy > a['cy_end']:
            mode = 'next'
        latest = latest_transaction_date()
        if latest and latest > a['cy_end']:
            mode = 'next'
        set_meta('fy_ceiling_mode', mode)

    if legacy:
        with get_db() as db:
            db.execute("DELETE FROM meta WHERE key='fy_end_date'")

def period_fingerprint(after, through):
    """A hash of every transaction dated after `after` (exclusive; '' = from the
    start) through `through` (inclusive): its id, date, description and every
    leg. Any post, edit or delete in that window changes it. Returns (hash, n)."""
    import hashlib
    h = hashlib.sha256()
    with get_db() as db:
        rows = db.execute(
            "SELECT t.id, t.date, t.description, l.account_id, l.amount, l.description AS ld "
            "FROM transactions t JOIN lines l ON l.transaction_id=t.id "
            "WHERE t.date > ? AND t.date <= ? ORDER BY t.id, l.id",
            (after or '', through)).fetchall()
    ids = set()
    for r in rows:
        ids.add(r['id'])
        h.update(repr(tuple(r)).encode())
    return h.hexdigest(), len(ids)

def lock_history():
    with get_db() as db:
        return [dict(r) for r in db.execute("SELECT * FROM lock_history ORDER BY id")]

def reopened_periods():
    """Every time the lock went BACK: when, from/to, which door, how many
    entries the reopened window held then and now, and whether its contents
    have CHANGED since (fingerprint). An ACCEPTED window (v175) is compared
    with what it held when the operator accepted it instead, so a change made
    after the acceptance is 'changed' again. Read-only."""
    out = []
    for r in lock_history():
        if not r['from_date'] or (r['to_date'] and r['to_date'] >= r['from_date']):
            continue
        fp, n = period_fingerprint(r['to_date'], r['from_date'])
        accepted = bool(r.get('accepted_fp'))
        out.append({**r, 'txn_count_now': n, 'accepted': accepted,
                    'changed': fp != (r['accepted_fp'] if accepted else r['fingerprint'])})
    return out

def set_fiscal_settings(company_name=None, working_ye=None, ceiling_mode=None, lock_date=None,
                        reopen=False, via='', accept=''):
    """THE guarded writer for the fiscal dates — every interface goes through it.
    The whole set is validated together and NOTHING is written unless it all
    holds, so a refused save can never leave half a fiscal year behind.

    working_ye   the year-end being worked on, YYYY-MM-DD
    ceiling_mode 'cy' (posting stops at that year-end) or 'next' (one year on)
    lock_date    moves FORWARD freely. Moving it BACK (or clearing it) reopens
                 a locked period and is refused unless reopen=True — the
                 operator's deliberate act — and every change is recorded in
                 lock_history (see reopened_periods / check_books).
    via          which door made the change ('cli', 'web', 'mcp'), for the record
    accept       v175: the reason a reopened window's change was MEANT (a late
                 AJE year). With a lock date at or past the current one, every
                 reopened window that window covers and that shows CHANGED is
                 accepted: its contents now are recorded with the reason, and
                 check reads it as ok until something in it changes again.
                 Refused with reopen, or when there is nothing to accept.
    Omitted arguments keep their current value."""
    a = fiscal_anchor()
    cur_m, cur_d = _fye_md()

    if not (working_ye or '').strip():
        working_ye = None
    if working_ye is None:
        if not a:
            raise ValueError("This file has no fiscal year end set. Enter the year-end being worked on.")
        fy, m, d = a['fy'], cur_m, cur_d
    else:
        working_ye = (working_ye or '').strip()
        try:
            y, m, d = (int(x) for x in working_ye.split('-'))
            ye = date(y, m, d)
        except (ValueError, TypeError):
            raise ValueError(f"'{working_ye}' is not a date. Enter the year-end as YYYY-MM-DD, e.g. 2026-05-31.")
        fy, m, d = ye.year, ye.month, ye.day

    if ceiling_mode is None:
        ceiling_mode = get_meta('fy_ceiling_mode', 'cy') or 'cy'
    if ceiling_mode not in ('cy', 'next'):
        raise ValueError("System fiscal year must be 'cy' (same as the year-end) or 'next' (one year ahead).")

    ceiling = ceiling_for(fy, m, d, ceiling_mode)

    if lock_date is None:
        lock_date = get_meta('lock_date', '')
    lock_date = (lock_date or '').strip()
    if lock_date:
        try:
            date(*(int(x) for x in lock_date.split('-')))
        except (ValueError, TypeError):
            raise ValueError(f"'{lock_date}' is not a date. Enter the lock date as YYYY-MM-DD, or leave it blank.")

    # THE self-check: a ceiling can move forward freely, but never back behind
    # postings that already exist — those entries would fall outside the system.
    latest = latest_transaction_date()
    if latest and latest > ceiling:
        n = transactions_after(ceiling)
        raise ValueError(
            f"Refused: that setting ends the fiscal system at {ceiling}, but "
            f"{n} transaction{'s' if n != 1 else ''} {'are' if n != 1 else 'is'} dated after it "
            f"(latest {latest}). Move the year-end forward, set the system fiscal year one year "
            f"ahead, or remove those entries first.")

    if lock_date and lock_date >= ceiling:
        raise ValueError(
            f"Refused: a lock date of {lock_date} closes everything up to the ceiling "
            f"({ceiling}), leaving nothing postable.")

    # v168 — the lock moves forward freely and BACK only on purpose, with a
    # record. Unlock-post-relock was silent: the ghost entry in a closed year.
    old_lock = get_meta('lock_date', '') or ''
    reopening = bool(old_lock) and (not lock_date or lock_date < old_lock)
    if reopening and not reopen:
        raise ValueError(
            f"Refused: the books are locked through {old_lock}. "
            f"{'Clearing the lock' if not lock_date else f'Moving it back to {lock_date}'} "
            f"reopens a closed period. That is the operator's decision, and it is "
            f"recorded: confirm it to go ahead (CLI: lock {lock_date or 'none'} --reopen).")
    accept = (accept or '').strip()
    to_accept = []
    if accept:
        if reopen or reopening:
            raise ValueError("Refused: --accept closes a reopened window; it cannot also reopen one. "
                             "Re-lock first, then accept.")
        if not lock_date:
            raise ValueError("Refused: --accept needs a lock date. The window is accepted when it is locked again.")
        to_accept = [r for r in reopened_periods() if r['changed'] and r['from_date'] <= lock_date]
        if not to_accept:
            raise ValueError(f"Refused: nothing to accept. No reopened window ending on or before "
                             f"{lock_date} has changed since it was reopened or last accepted.")

    if company_name is not None:
        set_meta('company_name', company_name)
    set_meta('fiscal_year', str(fy))
    set_meta('fiscal_year_end', '%02d-%02d' % (m, d))
    set_meta('fy_ceiling_mode', ceiling_mode)
    set_meta('lock_date', lock_date)
    if lock_date != old_lock:
        fp, n = ('', 0)
        if reopening:
            # Fingerprint what the reopened window holds NOW, so check_books
            # can say later whether anything in it changed.
            fp, n = period_fingerprint(lock_date, old_lock)
        with get_db() as db:
            db.execute("INSERT INTO lock_history(from_date, to_date, via, fingerprint, txn_count) "
                       "VALUES(?,?,?,?,?)", (old_lock, lock_date, via or '', fp, n))
            _audit(db, 'lock', summary=f"lock date {old_lock or '(none)'} -> {lock_date or '(none)'}"
                                       + (' (REOPENED a closed period)' if reopening else ''),
                   detail={'before': old_lock, 'after': lock_date, 'reopened': reopening})
    for r in to_accept:
        fp, n = period_fingerprint(r['to_date'], r['from_date'])
        with get_db() as db:
            db.execute("UPDATE lock_history SET accepted_at=datetime('now','localtime'), "
                       "accepted_note=?, accepted_fp=?, accepted_count=? WHERE id=?",
                       (accept, fp, n, r['id']))
            _audit(db, 'lock-accept', summary=f"accepted the change in reopened window "
                                              f"{r['to_date'] or 'start'}..{r['from_date']}: {accept}")
    # v188 — locking over a pin that does not tie is WARNED, never refused.
    pins_off = (pins_off_through(lock_date)
                if lock_date and lock_date != old_lock and not reopening else [])
    return {'fy': fy, 'working_ye': year_end_on(fy, m, d).isoformat(),
            'ceiling': ceiling, 'ceiling_mode': ceiling_mode, 'lock_date': lock_date,
            'accepted': len(to_accept), 'pins_off': pins_off}

# ─── Reports ──────────────────────────────────────────────────────
def get_reports():
    with get_db() as db:
        return db.execute("SELECT * FROM reports ORDER BY sort_order, id").fetchall()

def get_report(report_id):
    with get_db() as db:
        return db.execute("SELECT * FROM reports WHERE id=?", (report_id,)).fetchone()

def add_report(name, description='', sort_order=0):
    with get_db() as db:
        cur = db.execute("INSERT INTO reports(name, description, sort_order) VALUES(?,?,?)",
            (name, description, sort_order))
        return cur.lastrowid

def update_report(report_id, description=None, sort_order=None):
    """Update a report's description and/or sort order."""
    with get_db() as db:
        rpt = db.execute("SELECT * FROM reports WHERE id=?", (report_id,)).fetchone()
        if not rpt:
            raise ValueError(f"Report ID {report_id} not found.")
        new_desc = description if description is not None else rpt['description']
        new_sort = sort_order if sort_order is not None else rpt['sort_order']
        db.execute("UPDATE reports SET description=?, sort_order=? WHERE id=?",
                   (new_desc, new_sort, report_id))
        return dict(db.execute("SELECT * FROM reports WHERE id=?", (report_id,)).fetchone())

# ─── Accounts ─────────────────────────────────────────────────────
def get_account(account_id):
    with get_db() as db:
        return db.execute("SELECT * FROM accounts WHERE id=?", (account_id,)).fetchone()

def get_account_by_name(name):
    with get_db() as db:
        return db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE", (name,)).fetchone()

def get_accounts():
    with get_db() as db:
        return db.execute("SELECT * FROM accounts ORDER BY name").fetchall()

def add_account(name, normal_balance='D', description='', account_type='posting', account_number=''):
    with get_db() as db:
        cur = db.execute(
            "INSERT INTO accounts(name, normal_balance, description, account_type, account_number) VALUES(?,?,?,?,?)",
            (name, normal_balance, description, account_type, account_number))
        return cur.lastrowid

def search_accounts(query):
    with get_db() as db:
        q = f"%{query}%"
        return db.execute("SELECT * FROM accounts WHERE name LIKE ? OR description LIKE ? ORDER BY name", (q, q)).fetchall()

def accounts_on_any_report():
    """Set of account ids that appear on at least one report. The post autocomplete uses
    this to avoid offering orphan accounts (on no report = not a real chart account, so
    posting to it would never show on a statement)."""
    with get_db() as db:
        return {r['account_id'] for r in db.execute(
            "SELECT DISTINCT account_id FROM report_items WHERE account_id IS NOT NULL")}


# ─── GIFI Mapping ─────────────────────────────────────────────────
def validate_gifi(gifi_code):
    """The ONE GIFI check — every door (web, CLI, MCP) goes through it.

    v170: checked against gifi.CODES, the CRA's full list (RC4088 Rev. 23,
    766 codes). v167 checked shape only because the old lookup held 264 codes
    and refused codes this firm files every year; all of those are on the full
    list. A total the CRA computes (gifi.TOTALS: 2599, 8299, 9368 ...) is not
    a place to put an account and is refused. Returns the code; '' clears."""
    code = (gifi_code or '').strip()
    if not code:
        return ''
    if not (code.isdigit() and len(code) == 4):
        raise ValueError(
            f"Invalid GIFI code '{gifi_code}'. A GIFI code is four digits.")
    if code not in GIFI_CODES:
        raise ValueError(
            f"{code} is not on the CRA's GIFI list (RC4088). Use the exact item, "
            f"else the most appropriate one, else the block's generic item.")
    if code in _gifi.TOTALS:
        raise ValueError(
            f"{code} ({GIFI_CODES[code]}) is a total the CRA works out from the "
            f"items under it. Code each account with the item it belongs to.")
    return code


def _gifi_side(code):
    """'asset' (1000-2599), 'liability' (2600-3599: liabilities and equity), or
    '' for retained earnings and the income statement."""
    c = int(code)
    return 'asset' if c < 2600 else 'liability' if c < 3600 else ''


def _check_gifi_pair(code, code_else):
    """v171: a second code is for an account whose balance can sit on either
    side — due to (from) a related company (1403 / 2860), a shareholder loan
    (2781 / 1301), a bank account in overdraft (1000 / 2600). So it is a
    balance sheet pair, one asset and one liability; anything else is refused."""
    if not code_else:
        return
    if not code:
        raise ValueError("A second (else) code needs a main GIFI code first.")
    sides = {_gifi_side(code), _gifi_side(code_else)}
    if sides != {'asset', 'liability'}:
        raise ValueError(
            f"{code} / {code_else}: the else code is for a balance that can sit on "
            f"either side, so the pair must be one asset code (1000-2599) and one "
            f"liability code (2600-3599).")


def _set_gifi_db(db, acct, code, code_else=None):
    """Write one account's code(s) on an open connection. code_else None =
    leave it as it is (absent means unchanged); clearing the main code clears
    both."""
    # v170: only a real (posting) account carries a code. A total's figure
    # is the sum of the codes under it; coding it as well counts it twice.
    if code and acct['account_type'] != 'posting':
        raise ValueError(f"{acct['name']} is a total account and takes no GIFI code: "
                         f"code the accounts that roll into it.")
    if code_else is None:
        code_else = (acct['gifi_code_else'] or '') if code else ''
    _check_gifi_pair(code, code_else)
    _set_account_fields(db, acct['id'], gifi_code=code, gifi_code_else=code_else)
    return code, code_else


def set_gifi(account_name, gifi_code, account_id=None, gifi_code_else=None):
    """Set the GIFI code on an account (by name, or by account_id).
    gifi_code_else (v171): the other half of an asset/liability pair, for a
    balance that can sit on either side; the export files a debit balance on
    the pair's asset code and a credit balance on its liability code. None
    leaves it unchanged; '' removes it."""
    code = validate_gifi(gifi_code)
    code_else = None if gifi_code_else is None else validate_gifi(gifi_code_else)
    with get_db() as db:
        if account_id is not None:
            acct = db.execute("SELECT * FROM accounts WHERE id = ?",
                              (account_id,)).fetchone()
            if not acct:
                raise ValueError(f"Account not found: id {account_id}")
        else:
            acct = db.execute("SELECT * FROM accounts WHERE name = ? "
                              "COLLATE NOCASE", (account_name,)).fetchone()
            if not acct:
                raise ValueError(f"Account not found: {account_name}")
        code, _ = _set_gifi_db(db, acct, code, code_else)
    return code


def load_gifi_map(rows):
    """v171 — apply a GIFI mapping in ONE step, all or nothing: the prior-year
    T2's codes, which take precedence over a fresh choice (the filed return is
    the precedent; comparatives stay consistent).

    rows: (account, code[, code_else]) — account is the account's name, or its
    account_number when no name matches (a CaseWare/T2 map is keyed by number).
    Every row is checked first; one bad row refuses the whole file, naming
    every problem. Returns {'set', 'unchanged', 'accounts'}."""
    problems, plan = [], []
    with get_db() as db:
        for i, row in enumerate(rows, 1):
            row = [str(x or '').strip() for x in row] + ['', '']
            ref, code, code_else = row[0], row[1], row[2]
            if not ref and not code:
                continue
            acct = db.execute("SELECT * FROM accounts WHERE name = ? COLLATE NOCASE",
                              (ref,)).fetchone()
            if not acct and ref:
                hits = db.execute("SELECT * FROM accounts WHERE account_number = ? "
                                  "AND account_number != ''", (ref,)).fetchall()
                if len(hits) > 1:
                    problems.append(f"row {i}: account number {ref} is on "
                                    f"{len(hits)} accounts")
                    continue
                acct = hits[0] if hits else None
            if not acct:
                problems.append(f"row {i}: no account '{ref}'")
                continue
            try:
                code = validate_gifi(code)
                code_else = validate_gifi(code_else)
                if not code:
                    raise ValueError("no code given")
                if acct['account_type'] != 'posting':
                    raise ValueError("a total account takes no code")
                if not code_else:
                    # A one-code map (a filed T2 shows one code per account)
                    # keeps the account's pair: if the map's code is the pair's
                    # other side, the two swap roles; nothing is thrown away.
                    old, old_else = acct['gifi_code'] or '', acct['gifi_code_else'] or ''
                    keep = old if old_else == code else old_else
                    if keep and keep != code:
                        try:
                            _check_gifi_pair(code, keep)
                            code_else = keep
                        except ValueError:
                            code_else = ''
                _check_gifi_pair(code, code_else)
            except ValueError as e:
                problems.append(f"row {i} ({acct['name']}): {e}")
                continue
            plan.append((acct, code, code_else))
        if problems:
            raise ValueError(f"GIFI map refused, nothing was set. {len(problems)} "
                             f"problem(s): " + '; '.join(problems))
        changed, same = [], 0
        for acct, code, code_else in plan:
            if (acct['gifi_code'] or '') == code and (acct['gifi_code_else'] or '') == code_else:
                same += 1
                continue
            _set_gifi_db(db, acct, code, code_else)
            changed.append(f"{acct['name']} {(acct['gifi_code'] or '-')} -> {code}"
                           + (f"/{code_else}" if code_else else ''))
    return {'set': len(changed), 'unchanged': same, 'accounts': changed}


def get_gifi_map():
    """Return all accounts with GIFI codes set."""
    with get_db() as db:
        return db.execute(
            "SELECT name, description, gifi_code, gifi_code_else FROM accounts "
            "WHERE gifi_code != '' ORDER BY name"
        ).fetchall()


def _gifi_part(code):
    """Where a coded account's balance goes on the T2. 'bs' = balance sheet
    proper, valued AT the year-end; 're' = retained earnings and its schedule
    (3600-3849), and 'is' = income statement (7000 up): both valued for the
    PERIOD, and both make up retained earnings."""
    c = int(code)
    if c < 3600:
        return 'bs'
    return 're' if c <= 3849 else 'is'


def gifi_export(date_from=None, date_to=None):
    """Roll the ledger up by GIFI code for the T2 (S100 balance sheet with its
    retained-earnings schedule, S125 income statement).

    v170. Balance sheet items are balances AT date_to; income statement items
    are the PERIOD date_from..date_to (default: the fiscal year ending
    date_to; date_to defaults to the working year-end). Before v170 one date
    range was applied to both, so a period export showed the bank's change for
    the year, not its balance, and no retained earnings at all.

    Retained earnings is computed, never keyed: the books have no closing
    entry, so 3600 = every RE and income-statement balance to date_to, and the
    schedule reconciles by arithmetic:
        3660 start + 3680 net income + schedule items (3700 ...) = 3849 end.
    A movement on an account coded 3600 itself (RE.OB) goes to 3740.

    REFUSES (ValueError, naming every account) rather than file a short
    return: an account with money in it and no code, or with a code that is
    not a place to put an account. Sign: debit positive (standard GIFI sign:
    assets and expenses positive; liabilities, equity, revenue negative)."""
    if not date_to:
        anchor = fiscal_anchor()
        if not anchor:
            raise ValueError("Give a year-end date: no working year is set.")
        date_to = anchor['cy_end']
    date_to = normalize_date(date_to) or date_to
    if not date_from:
        d = date.fromisoformat(date_to)
        try:
            prior = d.replace(year=d.year - 1)
        except ValueError:                 # Feb 29
            prior = d.replace(year=d.year - 1, day=28)
        date_from = (prior + timedelta(days=1)).isoformat()
    date_from = normalize_date(date_from) or date_from
    if date_from > date_to:
        raise ValueError(f"Period starts {date_from}, after it ends {date_to}.")

    with get_db() as db:
        rows = db.execute("""
            SELECT a.id, a.name, a.description, a.normal_balance, a.gifi_code,
                   a.gifi_code_else,
                   COALESCE(SUM(CASE WHEN t.date < ? THEN l.amount END), 0) AS before,
                   COALESCE(SUM(CASE WHEN t.date BETWEEN ? AND ? THEN l.amount END), 0) AS period
            FROM accounts a
            LEFT JOIN lines l ON l.account_id = a.id
            LEFT JOIN transactions t ON t.id = l.transaction_id
            WHERE a.account_type = 'posting'
            GROUP BY a.id ORDER BY a.name""", (date_from, date_from, date_to)).fetchall()

    problems = []
    susp = {a['id'] for a in suspense_accounts()}
    for r in rows:
        if not (r['before'] + r['period']) and not r['period']:
            continue
        code = (r['gifi_code'] or '').strip()
        if r['id'] in susp:
            # v177: suspense stops the export by being suspense, not by being
            # uncoded — a code on it would file the unknown as a real line.
            # What counts is what would file: the year-end balance on the
            # balance sheet (or uncoded), the year's movement on the S125.
            amt = r['period'] if code and _gifi_part(code) != 'bs' else r['before'] + r['period']
            if amt:
                problems.append(f"{r['name']} is suspense holding {amt / 100:,.2f}: clear "
                                f"it first (a GIFI code on it does not file it)")
            continue
        if not code:
            problems.append(f"{r['name']} has no GIFI code")
        elif code not in GIFI_CODES or code in _gifi.TOTALS:
            problems.append(f"{r['name']} carries {code}, which is not an item an "
                            f"account can be coded to")
    if problems:
        raise ValueError(
            f"GIFI export refused: {len(problems)} account(s) with a balance would "
            f"drop off or misstate the T2. " + '; '.join(problems) + '.')

    results = {}
    def put(code, cents, acct=None, nb='D'):
        if code not in results:
            results[code] = {'gifi': code, 'description': GIFI_CODES.get(code, ''),
                             'amount': 0, 'amount_natural': 0, 'cents': 0,
                             'accounts': []}
        results[code]['cents'] += cents
        results[code]['amount'] += cents / 100
        results[code]['amount_natural'] += cents / 100 * (1 if nb == 'D' else -1)
        if acct:
            results[code]['accounts'].append(acct)

    re_start = re_end = net_income = 0
    for r in rows:
        code = (r['gifi_code'] or '').strip()
        if not code:
            continue
        part = _gifi_part(code)
        at_end = r['before'] + r['period']
        if part == 'bs':
            alt = (r['gifi_code_else'] or '').strip()
            if alt and at_end:
                # v171: a pair files by the side the balance is on.
                want = 'asset' if at_end > 0 else 'liability'
                code = code if _gifi_side(code) == want else alt
            if at_end:
                put(code, at_end, r['name'], r['normal_balance'])
            continue
        re_start += r['before']
        re_end += at_end
        if not r['period']:
            continue
        if part == 'is':
            net_income += r['period']
            put(code, r['period'], r['name'], r['normal_balance'])
        elif code == '3600':
            put('3740', r['period'], r['name'], 'C')
        else:
            put(code, r['period'], r['name'], 'C')
    if re_start or re_end or net_income:
        put('3600', re_end, nb='C')
        put('3660', re_start, nb='C')
        put('3680', net_income, nb='C')
        put('3849', re_end, nb='C')

    for v in results.values():
        v['amount'] = round(v['amount'], 2)
        v['amount_natural'] = round(v['amount_natural'], 2)

    rounding = _gifi_whole_dollars(results, re_start, re_end)

    s100 = [v for k, v in sorted(results.items()) if int(k) < 7000]
    s125 = [v for k, v in sorted(results.items()) if int(k) >= 7000]

    # Whole-dollar GIFI map: {gifi_code: whole_dollars, ...}
    gifi_json = {k: v['filed'] for k, v in results.items() if v['filed']}

    return {
        'schedule_100': s100,
        'schedule_125': s125,
        'period': f'{date_from} to {date_to}',
        'date_from': date_from,
        'date_to': date_to,
        'gifi_json': gifi_json,
        'rounding': rounding,
    }


def _whole(cents):
    """Cents to whole dollars, a half rounded UP (away from zero), as the T2 does."""
    return (abs(cents) + 50) // 100 * (1 if cents >= 0 else -1)


def _gifi_whole_dollars(results, re_start, re_end):
    """The whole-dollar figures the T2 files, footing by construction.

    Rule: "Retained earnings should always be correct, and then
    you plug service charges or cash to make everything balance." So the
    export is built DOWN from retained earnings, never up from the items:
      3849 = 3600 = the book's closing RE, rounded once from cents (the
                    anchor; never moves)
      3660        = the opening RE, rounded once
      3680        = 3849 - 3660 - the other schedule items (3700 ...)
    Every other item rounds once, half up. Then two plugs, each a dollar or
    two, each printed: the S125 items must net to 3680 (the difference goes
    on SERVICE CHARGES: 8710, else 8715, else the farm 9805, else a new
    8710 line — 9805 on an all-farm S125), and the S100 must balance (the difference goes on CASH: the
    biggest cash line, else 1000). Sets v['filed'] (and v['rounding']) on
    every entry; returns the plugs."""
    for k, v in results.items():
        v['filed'] = _whole(v['cents'])
        v['rounding'] = 0
    out = []
    def plug(code, dollars, why):
        if not dollars:
            return
        if code not in results:
            results[code] = {'gifi': code, 'description': GIFI_CODES.get(code, ''),
                             'amount': 0, 'amount_natural': 0, 'cents': 0,
                             'accounts': [], 'filed': 0, 'rounding': 0}
        results[code]['filed'] += dollars
        results[code]['rounding'] += dollars
        out.append({'gifi': code, 'dollars': dollars, 'why': why})

    if '3600' in results:
        end = _whole(re_end)
        results['3600']['filed'] = results['3849']['filed'] = end
        results['3660']['filed'] = _whole(re_start)
        sched = sum(v['filed'] for k, v in results.items()
                    if 3600 < int(k) < 3849 and k not in ('3660', '3680'))
        results['3680']['filed'] = end - results['3660']['filed'] - sched
        is_codes = [k for k in results if int(k) >= 7000]
        farm = (any(9370 <= int(k) <= 9899 for k in is_codes)
                and not any(8300 <= int(k) <= 9367 for k in is_codes))
        sc = next((c for c in ('8710', '8715', '9805') if c in results),
                  '9805' if farm else '8710')
        plug(sc, results['3680']['filed'] - sum(results[k]['filed'] for k in is_codes),
             'S125 items to net income (3680)')
    bs = sum(v['filed'] for k, v in results.items() if int(k) <= 3600)
    if bs:
        cash = [k for k in results if 1000 <= int(k) <= 1007]
        plug(max(cash, key=lambda k: abs(results[k]['cents'])) if cash else '1000',
             -bs, 'S100 assets to liabilities + equity')
    return out


# ─── Intercompany (v171) ──────────────────────────────────────────
# A due to (from) a related company is one account per company, and it must
# agree with the matching account in THAT company's books: equal and
# opposite. Both sets of books usually live side by side in the library, so
# the pair is linked and checked by reading the other book — read-only, never
# opened through get_db, never migrated, never locked.

def _library_dirs():
    """Where other books are looked for: the folder holding this book's own
    folder (the client bucket), then the library_path in grid.json."""
    dirs = []
    if DB_PATH:
        dirs.append(os.path.dirname(os.path.dirname(os.path.abspath(DB_PATH))))
    cfg = os.environ.get('GRID_CONFIG') or os.path.join(
        os.path.dirname(os.path.abspath(__file__)), 'grid.json')
    try:
        import json as _json
        with open(cfg) as f:
            lib = _json.load(f).get('library_path', '')
        if lib:
            dirs.append(lib)
    except (OSError, ValueError):
        pass
    out = []
    for d in dirs:
        d = os.path.realpath(d)
        if os.path.isdir(d) and d not in out:
            out.append(d)
    return out


def find_book(ref):
    """The books.db a reference names: a path to a .db file, a folder holding
    books.db, or a client ID matched to a library folder named '... (<ID>)'.
    Raises ValueError naming what was searched."""
    ref = (ref or '').strip()
    if not ref:
        raise ValueError("No book named.")
    p = os.path.expanduser(ref)
    if os.path.isfile(p):
        return os.path.realpath(p)
    if os.path.isfile(os.path.join(p, 'books.db')):
        return os.path.realpath(os.path.join(p, 'books.db'))
    hits = set()
    tag = f'({ref.lower()})'
    for d in _library_dirs():
        for name in os.listdir(d):
            db = os.path.join(d, name, 'books.db')
            if tag in name.lower() and os.path.isfile(db):
                hits.add(os.path.realpath(db))
    if len(hits) == 1:
        return hits.pop()
    where = ', '.join(_library_dirs()) or '(no library set)'
    if hits:
        raise ValueError(f"'{ref}' matches {len(hits)} books: " + ', '.join(sorted(hits)))
    raise ValueError(f"No books found for '{ref}': not a file or folder, and no folder "
                     f"named '... ({ref})' with a books.db in {where}.")


def _read_other_book(path, account_name, as_of=None):
    """Company name, the account row and its lines, from ANOTHER book, read-only."""
    con = sqlite3.connect(f'file:{path}?mode=ro', uri=True)
    con.row_factory = sqlite3.Row
    try:
        meta = con.execute("SELECT value FROM meta WHERE key='company_name'").fetchone()
        acct = con.execute("SELECT id, name, description, account_type FROM accounts "
                           "WHERE name=? COLLATE NOCASE", (account_name,)).fetchone()
        lines = []
        if acct:
            sql = ("SELECT t.date, t.reference, t.description, l.amount FROM lines l "
                   "JOIN transactions t ON t.id = l.transaction_id WHERE l.account_id=?")
            args = [acct['id']]
            if as_of:
                sql += " AND t.date <= ?"; args.append(as_of)
            lines = [dict(r) for r in con.execute(sql + " ORDER BY t.date, t.id", args)]
        return (meta['value'] if meta else ''), acct, lines
    finally:
        con.close()


def link_interco(account_name, book_ref, their_account):
    """Pair a due to (from) account with the matching account in the related
    company's books. Checked now: the book must open and the account must be a
    posting account there. Store the ID when you have one; it survives the
    folder being renamed."""
    acct = get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: {account_name}")
    if acct['account_type'] != 'posting':
        raise ValueError(f"{acct['name']} is a total account; link the posting account.")
    path = find_book(book_ref)
    if DB_PATH and os.path.realpath(path) == os.path.realpath(DB_PATH):
        raise ValueError("That is this company's own books: a related company is a "
                         "different set of books.")
    company, theirs, _ = _read_other_book(path, their_account)
    if not theirs:
        raise ValueError(f"No account '{their_account}' in {company or path}.")
    if theirs['account_type'] != 'posting':
        raise ValueError(f"{theirs['name']} in {company or path} is a total account.")
    with get_db() as db:
        _set_account_fields(db, acct['id'], interco_book=book_ref.strip(),
                            interco_account=theirs['name'])
    return {'account': acct['name'], 'book': book_ref.strip(), 'path': path,
            'company': company, 'their_account': theirs['name']}


def unlink_interco(account_name):
    acct = get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: {account_name}")
    with get_db() as db:
        _set_account_fields(db, acct['id'], interco_book='', interco_account='')


def interco_reconcile(account_name=None, as_of=None, window_days=7):
    """Reconcile every linked intercompany pair (or one): the two balances must
    be equal and opposite. Each entry is matched to one on the other side for
    the opposite amount within window_days; what is left is listed as the
    reconciling items (a transfer in transit, or a posting one side is missing).
    Returns one dict per pair; a book that cannot be read is reported, not raised."""
    as_of = normalize_date(as_of) if as_of else None
    with get_db() as db:
        sql = "SELECT * FROM accounts WHERE COALESCE(interco_book,'') != ''"
        args = []
        if account_name:
            sql += " AND name = ? COLLATE NOCASE"; args.append(account_name)
        pairs = db.execute(sql + " ORDER BY name", args).fetchall()
    if account_name and not pairs:
        raise ValueError(f"{account_name} is not linked to a related company "
                         f"(interco link <account> <book> <their account>).")
    out = []
    for a in pairs:
        r = {'account': a['name'], 'description': a['description'] or '',
             'book': a['interco_book'], 'their_account': a['interco_account'],
             'as_of': as_of or '(all dates)', 'company': '', 'error': ''}
        try:
            path = find_book(a['interco_book'])
            company, theirs, their_lines = _read_other_book(path, a['interco_account'], as_of)
            if not theirs:
                raise ValueError(f"no account '{a['interco_account']}' there any more")
        except (ValueError, sqlite3.Error) as e:
            r.update(error=str(e), agrees=False)
            out.append(r)
            continue
        with get_db() as db:
            sql = ("SELECT t.date, t.reference, t.description, l.amount FROM lines l "
                   "JOIN transactions t ON t.id = l.transaction_id WHERE l.account_id=?")
            args = [a['id']]
            if as_of:
                sql += " AND t.date <= ?"; args.append(as_of)
            our_lines = [dict(x) for x in db.execute(sql + " ORDER BY t.date, t.id", args)]
        ours_open, theirs_open = list(our_lines), list(their_lines)
        for o in list(ours_open):
            od = date.fromisoformat(o['date'])
            cands = [t for t in theirs_open if t['amount'] == -o['amount']
                     and abs((date.fromisoformat(t['date']) - od).days) <= window_days]
            if cands:
                best = min(cands, key=lambda t: abs((date.fromisoformat(t['date']) - od).days))
                theirs_open.remove(best)
                ours_open.remove(o)
        ours_bal = sum(x['amount'] for x in our_lines)
        theirs_bal = sum(x['amount'] for x in their_lines)
        r.update(company=company, path=path,
                 our_balance=ours_bal, their_balance=theirs_bal,
                 difference=ours_bal + theirs_bal, agrees=(ours_bal + theirs_bal == 0),
                 unmatched_ours=ours_open, unmatched_theirs=theirs_open)
        out.append(r)
    return out


# ─── Report Items ─────────────────────────────────────────────────
def get_report_items(report_id):
    with get_db() as db:
        return db.execute(
            "SELECT ri.*, a.name as acct_name, a.description as acct_desc, "
            "a.normal_balance, a.account_type, a.account_number, a.computed, "
            "COALESCE(a.system,0) AS system "
            "FROM report_items ri LEFT JOIN accounts a ON ri.account_id = a.id "
            "WHERE ri.report_id=? ORDER BY ri.position", (report_id,)).fetchall()

def add_report_item(report_id, item_type='account', description='', account_id=None,
                    indent=0, position=None, total_to_1='', total_to_2='',
                    total_to_3='', total_to_4='', total_to_5='', total_to_6='',
                    sep_style=''):
    if item_type == 'total' and account_id is None:
        raise ValueError(
            f"Total report items require an account_id (the total account that accumulates). "
            f"Description: '{description}'. Create a total-type account first, then pass its id.")
    with get_db() as db:
        if position is None:
            row = db.execute("SELECT MAX(position) as mx FROM report_items WHERE report_id=?", (report_id,)).fetchone()
            position = (row['mx'] or 0) + 10
        cur = db.execute(
            "INSERT INTO report_items(report_id, position, item_type, description, account_id, "
            "indent, total_to_1, total_to_2, total_to_3, total_to_4, total_to_5, total_to_6, sep_style) "
            "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (report_id, position, item_type, description, account_id,
             indent, total_to_1, total_to_2, total_to_3, total_to_4, total_to_5, total_to_6, sep_style))
        new_id = cur.lastrowid
        # Resequence to clean up any collisions
        _resequence(db, report_id)
        return new_id

def _resequence(db, report_id):
    """Resequence all items in a report to positions 10, 20, 30, ..."""
    items = db.execute(
        "SELECT id FROM report_items WHERE report_id=? ORDER BY position, id",
        (report_id,)).fetchall()
    for i, item in enumerate(items):
        db.execute("UPDATE report_items SET position=? WHERE id=?", ((i + 1) * 10, item['id']))

def resequence_report(report_id):
    """Public wrapper for resequencing."""
    with get_db() as db:
        _resequence(db, report_id)

def move_report_item(item_id, direction):
    """Move a report item up (-1) or down (+1). Returns True if moved."""
    with get_db() as db:
        item = db.execute("SELECT id, report_id, position FROM report_items WHERE id=?", (item_id,)).fetchone()
        if not item:
            return False
        report_id = item['report_id']
        # Get all items in order
        items = db.execute(
            "SELECT id, position FROM report_items WHERE report_id=? ORDER BY position, id",
            (report_id,)).fetchall()
        # Find current index
        idx = None
        for i, it in enumerate(items):
            if it['id'] == item_id:
                idx = i
                break
        if idx is None:
            return False
        swap_idx = idx + direction
        if swap_idx < 0 or swap_idx >= len(items):
            return False
        # Swap the two items' positions
        my_pos = items[idx]['position']
        other_pos = items[swap_idx]['position']
        other_id = items[swap_idx]['id']
        # If positions are the same (collision), assign distinct values first
        if my_pos == other_pos:
            # Resequence everything, then re-find and swap
            _resequence(db, report_id)
            items = db.execute(
                "SELECT id, position FROM report_items WHERE report_id=? ORDER BY position, id",
                (report_id,)).fetchall()
            for i, it in enumerate(items):
                if it['id'] == item_id:
                    idx = i
                    break
            swap_idx = idx + direction
            if swap_idx < 0 or swap_idx >= len(items):
                return False
            my_pos = items[idx]['position']
            other_pos = items[swap_idx]['position']
            other_id = items[swap_idx]['id']
        db.execute("UPDATE report_items SET position=? WHERE id=?", (other_pos, item_id))
        db.execute("UPDATE report_items SET position=? WHERE id=?", (my_pos, other_id))
        return True

def update_report_item(item_id, **kwargs):
    """Update any fields on a report item. Pass field=value pairs.
    v201: when any total_to_1..6 slot is written, repack non-empty targets into
    slot 1 up so no blank gap sits before a populated slot."""
    allowed = {'description','indent','total_to_1','total_to_2','total_to_3',
               'total_to_4','total_to_5','total_to_6','sep_style','position','item_type'}
    fields = {k: v for k, v in kwargs.items() if k in allowed}
    if not fields:
        return
    with get_db() as db:
        sets = ', '.join(f'{k}=?' for k in fields)
        vals = list(fields.values()) + [item_id]
        db.execute(f"UPDATE report_items SET {sets} WHERE id=?", vals)
        if any(k in SLOTS for k in fields):
            row = db.execute("SELECT total_to_1,total_to_2,total_to_3,total_to_4,total_to_5,total_to_6 "
                             "FROM report_items WHERE id=?", (item_id,)).fetchone()
            if row:
                raw = [(row[s] or '').strip() for s in SLOTS]
                packed = []
                for v in raw:
                    if v and v not in packed:
                        packed.append(v)
                packed += [''] * (6 - len(packed))
                if packed != raw:
                    _set_slots(db, item_id, packed)

def delete_report_item(item_id):
    """Delete a report item. Refuses if it's a total account that other items reference."""
    with get_db() as db:
        item = db.execute("SELECT ri.*, a.name as acct_name FROM report_items ri "
            "LEFT JOIN accounts a ON ri.account_id=a.id WHERE ri.id=?", (item_id,)).fetchone()
        if not item:
            raise ValueError("Item not found")
        check_trx_pinned(item_id)
        # If it's an account/total with a name, check if anything totals TO it
        if item['acct_name']:
            refs = db.execute("SELECT COUNT(*) as cnt FROM report_items WHERE "
                "total_to_1=? OR total_to_2=? OR total_to_3=? OR total_to_4=? OR total_to_5=? OR total_to_6=?",
                tuple([item['acct_name']] * 6)).fetchone()
            if refs['cnt'] > 0:
                raise ValueError(f"Cannot delete: {refs['cnt']} item(s) total to {item['acct_name']}")
        # If it's a posting account with transactions, refuse
        if item['account_id'] and item['item_type'] == 'account':
            acct = db.execute("SELECT account_type FROM accounts WHERE id=?", (item['account_id'],)).fetchone()
            if acct and acct['account_type'] == 'posting':
                txns = db.execute("SELECT COUNT(*) as cnt FROM lines WHERE account_id=?", (item['account_id'],)).fetchone()
                if txns['cnt'] > 0:
                    raise ValueError(f"Cannot delete: account has {txns['cnt']} transaction line(s)")
        db.execute("DELETE FROM report_items WHERE id=?", (item_id,))
        # If that was the account's last appearance on ANY report and it carries no
        # transactions, delete the account record too — so a "deleted" account is truly
        # gone: no orphan lingering as a post option, and its name can be re-added.
        if item['account_id']:
            still = db.execute("SELECT COUNT(*) AS c FROM report_items WHERE account_id=?",
                               (item['account_id'],)).fetchone()['c']
            ntxn = db.execute("SELECT COUNT(*) AS c FROM lines WHERE account_id=?",
                              (item['account_id'],)).fetchone()['c']
            if still == 0 and ntxn == 0:
                db.execute("DELETE FROM accounts WHERE id=?", (item['account_id'],))

def clear_report_items(report_id):
    """Delete ALL items from a report. Used by bulk_report_layout replace mode."""
    with get_db() as db:
        db.execute("DELETE FROM report_items WHERE report_id=?", (report_id,))

def update_account(account_id, description=None, account_number=None, normal_balance=None):
    """Change an account's description, number and/or normal balance (None =
    leave it). Logged field by field (v197); returns the fields changed."""
    with get_db() as db:
        return _set_account_fields(db, account_id, description=description,
                                   account_number=account_number, normal_balance=normal_balance)

def find_report_for_account(account_id):
    """Find which report contains this account (returns first match)."""
    with get_db() as db:
        row = db.execute("""
            SELECT r.* FROM reports r
            JOIN report_items ri ON ri.report_id = r.id
            WHERE ri.account_id = ? AND ri.item_type = 'account'
            ORDER BY r.id LIMIT 1
        """, (account_id,)).fetchone()
        return dict(row) if row else None

def get_report_accounts(report_id):
    """Get all posting accounts belonging to a report, in position order."""
    with get_db() as db:
        return db.execute("""
            SELECT a.id, a.name, a.description, a.normal_balance
            FROM report_items ri
            JOIN accounts a ON ri.account_id = a.id
            WHERE ri.report_id = ? AND ri.item_type = 'account'
              AND a.account_type = 'posting'
            ORDER BY ri.position
        """, (report_id,)).fetchall()

def find_report_by_name(name):
    """Find a report by name: the EXACT name first (case-insensitive), and a
    partial match only when no report carries that exact name.

    Exact match takes precedence over partial match, so if a book has both
    FS-IS and IS, searching for 'IS' always returns IS rather than FS-IS."""
    with get_db() as db:
        row = db.execute("SELECT * FROM reports WHERE name = ? COLLATE NOCASE "
                         "ORDER BY id LIMIT 1", (name,)).fetchone()
        if not row:
            row = db.execute("SELECT * FROM reports WHERE name LIKE ? COLLATE NOCASE "
                             "ORDER BY id LIMIT 1", (f'%{name}%',)).fetchone()
        return dict(row) if row else None

# ─── Placing an account on a statement (v168: ONE door, CLI + MCP) ──
def _plan_placement(db, report_name, account_name, after_account='', total_to='',
                    indent=None):
    """Work out where an account line goes, refusing anything that would leave
    it on the report rolling into nothing. Reads only; returns the plan.

    - after_account given: the line sits directly below that neighbour and,
      unless total_to says otherwise, rolls into the SAME total the neighbour
      does (and takes its indent). Before v168 the MCP door left total_to_1
      blank here, so the line showed on the statement and added into nothing.
    - total_to only: the line goes after the last line already rolling into
      that total. A total with nothing in it yet takes it directly above itself,
      over any rule or blank line there.
    - neither: refused — an account line must say where it rolls.

    after_account can be `line:<id>` (see report_lines), for a heading. A TOTAL
    account goes on as a total line, on one report only, and takes no GIFI code."""
    rpt = db.execute("SELECT * FROM reports WHERE name=? COLLATE NOCASE",
                     ((report_name or '').strip(),)).fetchone()
    if not rpt:
        names = ', '.join(r['name'] for r in db.execute("SELECT name FROM reports ORDER BY id"))
        raise ValueError(f"Report not found: '{report_name}'. Reports: {names}")
    acct = db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE",
                      ((account_name or '').strip(),)).fetchone()
    if not acct:
        raise ValueError(f"Account not found: '{account_name}'")
    items = db.execute(
        "SELECT ri.*, a.name AS acct_name FROM report_items ri "
        "LEFT JOIN accounts a ON ri.account_id=a.id "
        "WHERE ri.report_id=? ORDER BY ri.position", (rpt['id'],)).fetchall()
    if any(it['account_id'] == acct['id'] for it in items):
        raise ValueError(f"{acct['name']} is already on {rpt['name']}.")
    is_total = acct['account_type'] == 'total'
    if is_total:
        other = db.execute("SELECT r.name FROM report_items ri JOIN reports r ON r.id=ri.report_id "
                           "WHERE ri.account_id=?", (acct['id'],)).fetchone()
        if other:
            raise ValueError(f"{acct['name']} is already on {other['name']}. A total goes on "
                             f"one report; a second line would count it twice.")
    total_to = (total_to or '').strip().upper()
    after_account = (after_account or '').strip()
    if total_to:
        tt = db.execute("SELECT id, name, account_type FROM accounts WHERE name=? COLLATE NOCASE",
                        (total_to,)).fetchone()
        if not tt:
            raise ValueError(f"Total account not found: '{total_to}'")
        if tt['account_type'] != 'total':
            raise ValueError(f"{tt['name']} is a {tt['account_type']} account — "
                             f"a line can only roll into a total account.")
        if not db.execute("SELECT 1 FROM report_items WHERE account_id=?", (tt['id'],)).fetchone():
            raise ValueError(f"{tt['name']} is on no report, so nothing would add it up. "
                             f"Put it on a report first.")
        total_to = tt['name']
    position = None
    if after_account:
        if after_account.lower().startswith('line:'):
            nb = _resolve_line(db, rpt, after_account)
            nb = next(it for it in items if it['id'] == nb['id'])
        else:
            nb = next((it for it in items
                       if (it['acct_name'] or '').upper() == after_account.upper()), None)
        if not nb:
            raise ValueError(f"'{after_account}' is not on report {rpt['name']} — "
                             f"nothing to place it after.")
        position = nb['position'] + 5
        if not total_to:
            # v201: read the FIRST non-blank total-to slot (not only total_to_1)
            total_to = next(((nb[s] or '').strip() for s in SLOTS if (nb[s] or '').strip()), '')
            if not total_to:
                raise ValueError(
                    f"{nb['acct_name'] or 'That line'} rolls into no total on {rpt['name']}, so "
                    f"{acct['name']} would inherit nothing. Name the total it rolls into.")
        if indent is None and nb['acct_name'] and not is_total:
            indent = nb['indent']
    elif total_to:
        last = [it['position'] for it in items if it['total_to_1'] == total_to]
        at = next((i for i, it in enumerate(items) if it['acct_name'] == total_to), None)
        if last:
            position = max(last) + 5
        elif at is not None:
            while at > 0 and not items[at - 1]['acct_name'] and not items[at - 1]['description']:
                at -= 1
            position = items[at]['position'] - 5
    else:
        raise ValueError(
            f"Say where {acct['name']} goes on {rpt['name']}: after a neighbouring "
            f"account (it rolls into the same total) or into a named total account. "
            f"A line that rolls into nothing drops off the statement totals.")
    # v170: a new line takes the GIFI code of its group only when EVERY account
    # already rolling into that total carries the SAME one — a customer list
    # (all 1060) passes on its code; a mixed expense list passes on nothing,
    # because the code of the line above (Rent) is a guess for the new one.
    codes = {((r['gifi_code'] or ''), (r['gifi_code_else'] or '')) for r in db.execute(
        "SELECT a.gifi_code, a.gifi_code_else FROM report_items ri "
        "JOIN accounts a ON a.id = ri.account_id "
        "WHERE ri.report_id=? AND ri.item_type='account' AND a.account_type='posting' "
        "AND ri.total_to_1=? AND a.id != ?", (rpt['id'], total_to, acct['id']))}
    group_gifi, group_else = codes.pop() if len(codes) == 1 and not is_total else ('', '')
    return {'report_id': rpt['id'], 'report': rpt['name'], 'account_id': acct['id'],
            'account': acct['name'], 'position': position, 'total_to': total_to,
            'indent': (3 if is_total else 2) if indent is None else int(indent),
            'gifi': group_gifi, 'gifi_else': group_else if group_gifi else '',
            'item_type': 'total' if is_total else 'account'}

def _apply_placement(db, plan, description=''):
    position = plan['position']
    if position is None:
        row = db.execute("SELECT MAX(position) AS mx FROM report_items WHERE report_id=?",
                         (plan['report_id'],)).fetchone()
        position = (row['mx'] or 0) + 10
    cur = db.execute(
        "INSERT INTO report_items(report_id, position, item_type, description, account_id, "
        "indent, total_to_1) VALUES(?,?,?,?,?,?,?)",
        (plan['report_id'], position, plan.get('item_type', 'account'), description or '',
         plan['account_id'], plan['indent'], plan['total_to']))
    _resequence(db, plan['report_id'])
    if plan.get('gifi') and not db.execute(
            "SELECT 1 FROM accounts WHERE id=? AND COALESCE(gifi_code,'')!=''",
            (plan['account_id'],)).fetchone():
        _set_account_fields(db, plan['account_id'], gifi_code=plan['gifi'],
                            gifi_code_else=plan.get('gifi_else', ''))
    return cur.lastrowid

def _chain_cycle(db):
    """A total that ends up rolling into itself, by name, or ''."""
    feeds = {}
    for r in db.execute("SELECT a.name, ri.total_to_1, ri.total_to_2, ri.total_to_3, ri.total_to_4, "
                        "ri.total_to_5, ri.total_to_6 FROM report_items ri JOIN accounts a "
                        "ON a.id=ri.account_id"):
        feeds.setdefault(r[0].upper(), set()).update(str(t).upper() for t in tuple(r)[1:] if t)
    for start in feeds:
        seen, todo = set(), list(feeds[start])
        while todo:
            t = todo.pop()
            if t == start:
                return start
            if t not in seen:
                seen.add(t)
                todo.extend(feeds.get(t, ()))
    return ''

def _total_lines():
    """Every total line's all-time figure, by account name."""
    out = {}
    with get_db() as db:
        ids = [r['id'] for r in db.execute("SELECT id FROM reports")]
    for rid in ids:
        for item, bal in compute_report_column(rid):
            if item.get('item_type') == 'total' and item.get('acct_name'):
                out[item['acct_name']] = bal
    return out

def _layout_guard(what, change):
    """One layout change, guarded: change(db) runs in a transaction (raising
    leaves nothing changed), then the report check runs. A NEW error puts every
    report line and account back exactly, and refuses. No posting is touched.

    Adds to change's result: validate (new report-check items; empty = clean) and
    totals_moved ([{account, was, now}], the total lines whose figure changed)."""
    before = {i['message'] for i in validate_report_chain()}
    totals_before = _total_lines()
    with get_db() as db:
        lines_before = [dict(r) for r in db.execute("SELECT * FROM report_items")]
        accts_before = [dict(r) for r in db.execute("SELECT * FROM accounts")]
        reports_before = [dict(r) for r in db.execute("SELECT * FROM reports")]
        meta_before = [dict(r) for r in db.execute("SELECT * FROM meta WHERE key LIKE 'columns_%'")]
        result = change(db)
        name = _chain_cycle(db)
        if name:
            raise ValueError(f"{what} refused, nothing changed: {name} would roll into itself.")
    try:
        issues = validate_report_chain()
        totals_after = _total_lines()
        new_errors = [i['message'] for i in issues
                      if i['level'] == 'error' and i['message'] not in before]
    except Exception as e:
        new_errors = [f"the report check could not run ({e})"]
    if new_errors:
        with get_db() as db:
            db.execute("DELETE FROM report_items")
            have = {r['id'] for r in db.execute("SELECT id FROM accounts")}
            have_r = {r['id'] for r in db.execute("SELECT id FROM reports")}
            for table, rows in (('accounts', [a for a in accts_before if a['id'] not in have]),
                                ('reports', [r for r in reports_before if r['id'] not in have_r]),
                                ('report_items', lines_before)):
                for row in rows:
                    db.execute(f"INSERT INTO {table}({','.join(row)}) VALUES"
                               f"({','.join('?' * len(row))})", tuple(row.values()))
            for m in meta_before:
                db.execute("INSERT OR REPLACE INTO meta(key, value) VALUES(?,?)",
                           (m['key'], m['value']))
        raise ValueError(f"{what} refused, nothing changed: it would leave: "
                         + '; '.join(new_errors))
    # v196: a door that wants an audit row hands it back as '_audit'; it is
    # written only once the change has stood the report check (the log is
    # append-only, so a row for a change that was put back could never go).
    audit = result.pop('_audit', None)
    if audit:
        with get_db() as db:
            _audit(db, audit['action'], summary=audit['summary'], detail=audit.get('detail'))
    result['validate'] = [i for i in issues if i['message'] not in before]
    result['totals_moved'] = [{'account': k, 'was': v, 'now': totals_after[k]}
                              for k, v in totals_before.items()
                              if k in totals_after and totals_after[k] != v]
    return result

def place_account(report_name, account_name, after_account='', total_to='',
                  indent=None, description=''):
    """Put an existing account on a report. The one placement door — CLI
    `placeaccount`, MCP `add_to_report` and `add_account` all come here."""
    def change(db):
        plan = _plan_placement(db, report_name, account_name, after_account,
                               total_to, indent)
        item_id = _apply_placement(db, plan, description)
        return {'item_id': item_id, 'report': plan['report'], 'account': plan['account'],
                'total_to': plan['total_to'], 'indent': plan['indent'], 'account_id': plan['account_id']}
    result = _layout_guard('Placement', change)
    result['gifi_code'] = db_gifi(result.pop('account_id'))
    return result

def _line_place(db, report_id, item):
    """Where a line sits, in words: the total it rolls into and the line above."""
    above = db.execute(
        "SELECT ri.description, a.name AS acct_name, a.description AS acct_desc "
        "FROM report_items ri LEFT JOIN accounts a ON ri.account_id=a.id "
        "WHERE ri.report_id=? AND ri.position < ? AND (a.name IS NOT NULL "
        "OR COALESCE(ri.description,'') != '') ORDER BY ri.position DESC LIMIT 1",
        (report_id, item['position'])).fetchone()
    return {'total_to': item['total_to_1'] or '',
            'after': (above['acct_name'] or above['description'] or '') if above else '',
            'indent': item['indent']}

def move_account_line(report_name, account_name, after_account='', total_to=''):
    """v172: move an account's EXISTING line on a report to sit directly after
    another account, rolling into that neighbour's total (and indent) — the
    placement rule of placeaccount --after, for a line already there. v194:
    total_to names the total instead, which may have nothing in it yet; with no
    after_account the line goes where placement would put it.

    Layout only: no posting changes, so every balance, the trial balance and
    the lock fingerprint stay as they were; only the total the line rolls into
    changes. Refused, with nothing changed, when either account is not on the
    report, the line is a total (what rolls into it would be left behind), it
    rolls into a second total (no way to know where that goes now), or the
    report check finds a NEW problem afterwards (the old line is put back)."""
    account_name = (account_name or '').strip()
    after_account = (after_account or '').strip()
    total_to = (total_to or '').strip()
    if not after_account and not total_to:
        raise ValueError("Say which account the line goes after, or the total it rolls into.")
    if account_name.upper() == after_account.upper():
        raise ValueError("An account cannot go after itself.")
    tt = ['total_to_2', 'total_to_3', 'total_to_4', 'total_to_5', 'total_to_6']
    def change(db):
        rpt = _report_named(db, report_name)
        acct = db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE",
                          (account_name,)).fetchone()
        if not acct:
            raise ValueError(f"Account not found: '{account_name}'")
        if acct['account_type'] != 'posting':
            raise ValueError(f"{acct['name']} is a total: the lines rolling into it would "
                             f"stay where they are. Move a total on the browser report screen.")
        old = db.execute("SELECT * FROM report_items WHERE report_id=? AND account_id=?",
                         (rpt['id'], acct['id'])).fetchall()
        if not old:
            raise ValueError(f"{acct['name']} is not on {rpt['name']} — nothing to move. "
                             f"Use placeaccount to put it there.")
        if len(old) > 1:
            raise ValueError(f"{acct['name']} is on {rpt['name']} {len(old)} times — "
                             f"move it on the browser report screen.")
        old = old[0]
        extra = [old[f] for f in tt if old[f]]
        if extra:
            raise ValueError(f"{acct['name']} also rolls into {', '.join(extra)}; a move "
                             f"cannot tell where that goes now. Move it on the browser "
                             f"report screen.")
        check_trx_pinned(old['id'])
        was = _line_place(db, rpt['id'], old)
        db.execute("DELETE FROM report_items WHERE id=?", (old['id'],))
        plan = _plan_placement(db, rpt['name'], acct['name'], after_account, total_to)
        plan['gifi'] = ''               # a move never codes an account
        item_id = _apply_placement(db, plan, old['description'] or '')
        db.execute("UPDATE report_items SET sep_style=? WHERE id=?",
                   (old['sep_style'], item_id))
        now = _line_place(db, rpt['id'], db.execute(
            "SELECT * FROM report_items WHERE id=?", (item_id,)).fetchone())
        return {'account': acct['name'], 'report': rpt['name'], 'item_id': item_id,
                'was': was, 'now': now}
    return _layout_guard('Move', change)

# ─── A statement's other lines (v194): headings, rules, totals ──────
# Layout only, through the same guard as a move: no posting changes, and a new
# report-check error puts everything back.
CHAIN_TOTALS = ('RE', 'NI', 'NETINC', 'TA', 'TL', 'TLE')   # the report check stands on these

def _report_named(db, report_name):
    rpt = db.execute("SELECT * FROM reports WHERE name=? COLLATE NOCASE",
                     ((report_name or '').strip(),)).fetchone()
    if not rpt:
        names = ', '.join(r['name'] for r in db.execute("SELECT name FROM reports ORDER BY id"))
        raise ValueError(f"Report not found: '{report_name}'. Reports: {names}")
    return rpt

def _resolve_line(db, rpt, ref):
    """One line on this report, from `line:<id>`, a bare id, or an account name."""
    ref = str(ref or '').strip()
    bare = ref[5:].strip() if ref.lower().startswith('line:') else ref
    sql = ("SELECT ri.*, a.name AS acct_name, a.description AS acct_desc FROM report_items ri "
           "LEFT JOIN accounts a ON a.id=ri.account_id WHERE ri.report_id=? ")
    rows = []
    if ref.lower().startswith('line:') or bare.isdigit():
        rows = db.execute(sql + "AND ri.id=?", (rpt['id'], bare)).fetchall()
    if not rows and not ref.lower().startswith('line:'):
        rows = db.execute(sql + "AND a.name=? COLLATE NOCASE", (rpt['id'], bare)).fetchall()
    if not rows:
        raise ValueError(f"No line '{ref}' on {rpt['name']}. `reportlines {rpt['name']}` lists them.")
    if len(rows) > 1:
        raise ValueError(f"{bare} is on {rpt['name']} {len(rows)} times. Name the line by its id: "
                         f"`reportlines {rpt['name']}`.")
    return rows[0]

def _line_kind(item):
    if item['acct_name']:
        return 'total' if item['item_type'] == 'total' else 'account'
    if item['description']:
        return 'heading'
    if item['sep_style'] in ('single', 'double'):
        return 'rule'
    return 'blank'

def report_lines(report_name):
    """Every line on a report, in order, with the id the line doors take."""
    with get_db() as db:
        rpt = _report_named(db, report_name)
        rows = db.execute(
            "SELECT ri.*, a.name AS acct_name, a.description AS acct_desc FROM report_items ri "
            "LEFT JOIN accounts a ON a.id=ri.account_id WHERE ri.report_id=? ORDER BY ri.position",
            (rpt['id'],)).fetchall()
    return {'report': rpt['name'], 'lines': [
        {'id': r['id'], 'kind': _line_kind(r), 'account': r['acct_name'] or '',
         'line_text': r['description'] or '', 'account_text': r['acct_desc'] or '',
         'style': r['sep_style'] or '', 'indent': r['indent'] or 0,
         'rolls_into': [r[f'total_to_{n}'] for n in range(1, 7) if r[f'total_to_{n}']]}
        for r in rows]}

def add_report_line(report_name, after, text='', rule=''):
    """Add a heading (text), a rule (single/double), or a blank line (neither)
    directly after a line on a report."""
    text, rule = (text or '').strip(), (rule or '').strip().lower()
    if text and rule:
        raise ValueError("A line is a heading or a rule, not both.")
    if rule and rule not in ('single', 'double'):
        raise ValueError(f"A rule is single or double, not '{rule}'.")
    def change(db):
        rpt = _report_named(db, report_name)
        nb = _resolve_line(db, rpt, after)
        check_trx_pinned(nb['id'])
        cur = db.execute(
            "INSERT INTO report_items(report_id, position, item_type, description, indent, sep_style) "
            "VALUES(?,?,?,?,0,?)", (rpt['id'], nb['position'] + 5,
                                    'separator' if rule else 'label', text, rule))
        _resequence(db, rpt['id'])
        return {'report': rpt['name'], 'item_id': cur.lastrowid,
                'kind': 'rule' if rule else 'heading' if text else 'blank'}
    return _layout_guard('Adding the line', change)

def remove_report_line(report_name, line_id):
    """Remove a heading, rule or blank line, by id. Account lines and totals
    have their own doors, which look after what rolls through them."""
    def change(db):
        rpt = _report_named(db, report_name)
        item = _resolve_line(db, rpt, f'line:{line_id}')
        kind = _line_kind(item)
        if kind == 'account':
            raise ValueError(f"{item['acct_name']} is an account line. Its door is delaccount, "
                             f"or moveaccount to put it elsewhere.")
        if kind == 'total':
            raise ValueError(f"{item['acct_name']} is a total. Its door is deltotal, which "
                             f"says where its lines roll instead.")
        check_trx_pinned(item['id'])
        db.execute("DELETE FROM report_items WHERE id=?", (item['id'],))
        _resequence(db, rpt['id'])
        return {'report': rpt['name'], 'kind': kind, 'text': item['description'] or ''}
    return _layout_guard('Removing the line', change)

def edit_report_line(report_name, line, text):
    """Set a line's own text on a report. Blank clears it, and the line then reads
    the account's description. Headings can be reworded, not blanked."""
    text = (text or '').strip()
    def change(db):
        rpt = _report_named(db, report_name)
        item = _resolve_line(db, rpt, line)
        kind = _line_kind(item)
        if kind in ('rule', 'blank'):
            raise ValueError(f"That line is a {kind}; it has no text to edit.")
        if kind == 'heading' and not text:
            raise ValueError("A heading with no text is a blank line. Use delline to remove it.")
        check_trx_pinned(item['id'])
        db.execute("UPDATE report_items SET description=? WHERE id=?", (text, item['id']))
        return {'report': rpt['name'], 'kind': kind, 'account': item['acct_name'] or '',
                'was': item['description'] or '', 'now': text,
                'account_text': item['acct_desc'] or ''}
    return _layout_guard('Editing the line', change)

def remove_total(report_name, total, into='', unlink=False):
    """Take a total off a report; whatever rolled into it rolls into `into`
    instead, on every report. An account record left on no report goes too.

    v196 unlink=True: the lines rolling into it simply stop (that one link comes
    off each, every other link it has stays), then the total goes. Its own
    figure stops reaching whatever it rolled into.

    Refused, nothing changed: not a total on this report; on another report too;
    one the report check stands on, or a system or computed line; it carries
    transaction lines; (into) it rolls into a second total, lines roll into it
    and no `into` is named, `into` is not a total on a report, a line already
    rolls into `into`; (unlink) a line would be left rolling into nothing; the
    chain would loop; or a NEW report-check error results."""
    into = (into or '').strip()
    if into and unlink:
        raise ValueError("Either --into <TOTAL> (the lines roll there instead) or --unlink "
                         "(they stop rolling into it), not both.")
    slots = [f'total_to_{n}' for n in range(1, 7)]
    def change(db):
        rpt = _report_named(db, report_name)
        acct = db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE",
                          ((total or '').strip(),)).fetchone()
        if not acct:
            raise ValueError(f"Account not found: '{total}'")
        name = acct['name']
        if acct['account_type'] != 'total':
            raise ValueError(f"{name} is not a total. Its door is delaccount.")
        lines = db.execute("SELECT ri.*, r.name AS report FROM report_items ri JOIN reports r "
                           "ON r.id=ri.report_id WHERE ri.account_id=?", (acct['id'],)).fetchall()
        here = [l for l in lines if l['report_id'] == rpt['id']]
        if not here:
            raise ValueError(f"{name} is not on {rpt['name']}.")
        if len(lines) > 1:
            raise ValueError(f"{name} is on {', '.join(sorted({l['report'] for l in lines}))}, "
                             f"{len(lines)} lines. Removing it here would leave the rest behind.")
        item = here[0]
        if (name.upper() in CHAIN_TOTALS or name.upper().startswith('RE.') or acct['system']
                or (acct['computed'] or '')):
            raise ValueError(f"{name} is a system total; the statements stand on it.")
        if db.execute("SELECT COUNT(*) FROM lines WHERE account_id=?", (acct['id'],)).fetchone()[0]:
            raise ValueError(f"{name} carries transaction lines; recode them first.")
        check_trx_pinned(item['id'])
        out = [item[f] for f in slots if item[f]]
        if len(out) > 1 and not unlink:
            raise ValueError(f"{name} rolls into {', '.join(out)}. Removing it cannot tell "
                             f"where each of those goes.")
        feeders = db.execute(
            "SELECT ri.*, a.name AS acct_name, r.name AS report FROM report_items ri "
            "LEFT JOIN accounts a ON a.id=ri.account_id JOIN reports r ON r.id=ri.report_id "
            "WHERE " + ' OR '.join(f"ri.{f}=? COLLATE NOCASE" for f in slots),
            (name,) * 6).fetchall()
        if unlink:
            stranded = [f"{f['acct_name'] or 'line ' + str(f['id'])} on {f['report']}"
                        for f in feeders
                        if not [t for t in _slots(f) if t.upper() != name.upper()]]
            if stranded:
                raise ValueError(
                    f"{name} is the only total {len(stranded)} line(s) roll into: "
                    f"{', '.join(stranded[:12])}{' ...' if len(stranded) > 12 else ''}. "
                    f"Unlinked, they would roll into nothing and drop out of the statement. "
                    f"Take those first (deltotal, moveaccount --total), or use --into.")
            unlinked = []
            for f in feeders:
                _set_slots(db, f['id'], [t for t in _slots(f) if t.upper() != name.upper()])
                unlinked.append(f"{f['report']}:{f['acct_name'] or f['id']}")
            db.execute("DELETE FROM report_items WHERE id=?", (item['id'],))
            _resequence(db, rpt['id'])
            db.execute("DELETE FROM accounts WHERE id=?", (acct['id'],))
            return {'report': rpt['name'], 'total': name, 'into': '', 'rolled_into': ','.join(out),
                    'moved': [], 'unlinked': unlinked,
                    '_audit': {'action': 'delete-total',
                               'summary': f"deleted total {name} from {rpt['name']}, "
                                          f"{len(unlinked)} link(s) into it taken off",
                               'detail': {'report': rpt['name'], 'line': dict(item),
                                          'account': dict(acct), 'unlinked': unlinked}}}
        target = ''
        if feeders and not into:
            raise ValueError(f"{len(feeders)} line(s) roll into {name}. Name the total they "
                             f"roll into instead: --into" + (f" {out[0]}" if out else " <TOTAL>")
                             + f", or --unlink to have them stop rolling into {name}.")
        if into:
            tgt = db.execute("SELECT id, name, account_type FROM accounts WHERE name=? COLLATE NOCASE",
                             (into,)).fetchone()
            if not tgt:
                raise ValueError(f"Total account not found: '{into}'")
            if tgt['account_type'] != 'total':
                raise ValueError(f"{tgt['name']} is a {tgt['account_type']} account; lines can "
                                 f"only roll into a total.")
            if tgt['id'] == acct['id']:
                raise ValueError(f"{name} cannot roll into itself.")
            if not db.execute("SELECT 1 FROM report_items WHERE account_id=?", (tgt['id'],)).fetchone():
                raise ValueError(f"{tgt['name']} is on no report, so nothing would add it up.")
            target = tgt['name']
        moved = []
        for f in feeders:
            names = [(f[s] or '').upper() for s in slots]
            if target.upper() in names:
                raise ValueError(f"{f['acct_name']} already rolls into {target}; it would count twice.")
            for s in slots:
                if (f[s] or '').upper() == name.upper():
                    db.execute(f"UPDATE report_items SET {s}=? WHERE id=?", (target, f['id']))
            moved.append(f['acct_name'] or f['description'] or str(f['id']))
        db.execute("DELETE FROM report_items WHERE id=?", (item['id'],))
        _resequence(db, rpt['id'])
        db.execute("DELETE FROM accounts WHERE id=?", (acct['id'],))
        return {'report': rpt['name'], 'total': name, 'into': target, 'rolled_into': out[0] if out else '',
                'moved': moved, 'unlinked': [],
                '_audit': {'action': 'delete-total',
                           'summary': f"deleted total {name} from {rpt['name']}"
                                      + (f", {len(moved)} line(s) now roll into {target}" if moved else ''),
                           'detail': {'report': rpt['name'], 'line': dict(item),
                                      'account': dict(acct), 'into': target, 'moved': moved}}}
    return _layout_guard('Removing the total', change)

# ─── Taking links, totals and whole reports off ──────────────────────────
# Converted or customized books may carry extra presentation reports (e.g.
# FS-BS, FS-IS): caption accounts that nothing posts to, and a second total-to
# slot on the working lines rolling into them. These doors take that layer off
# without touching posted entries.
# touching a posting. Same guard as every layout door; each writes an audit row.
SLOTS = tuple(f'total_to_{n}' for n in range(1, 7))
PROTECTED_REPORTS = ('BS', 'IS', 'TRX', 'AJE')   # the statements, the journals

def _slots(item):
    """The totals a line rolls into, in slot order."""
    return [item[s] for s in SLOTS if item[s]]

def _set_slots(db, item_id, names):
    """Write a line's totals back packed into slot 1 up: slot 1 stays the line's
    own chain for every door that reads it."""
    packed = []
    for n in names:
        v = (n or '').strip()
        if v and v not in packed:
            packed.append(v)
    packed = packed[:6] + [''] * (6 - len(packed[:6]))
    db.execute("UPDATE report_items SET " + ', '.join(f"{s}=?" for s in SLOTS)
               + " WHERE id=?", (*packed, item_id))


def pack_report_item_slots(db):
    """v201: repack any report_items row whose total_to_1..6 has a blank gap
    before a populated slot (e.g. NETINC/DIVPAID with total_to_1='' and
    total_to_2='RE'). Conditional: writes ZERO rows when already packed."""
    fixed = 0
    rows = db.execute(
        "SELECT id, total_to_1, total_to_2, total_to_3, total_to_4, total_to_5, total_to_6 "
        "FROM report_items WHERE COALESCE(total_to_2,'')!='' OR COALESCE(total_to_3,'')!='' "
        "OR COALESCE(total_to_4,'')!='' OR COALESCE(total_to_5,'')!='' OR COALESCE(total_to_6,'')!=''"
    ).fetchall()
    for r in rows:
        raw = [(r[s] or '').strip() for s in SLOTS]
        packed = []
        for v in raw:
            if v and v not in packed:
                packed.append(v)
        packed = packed[:6] + [''] * (6 - len(packed[:6]))
        if packed != raw:
            _set_slots(db, r['id'], packed)
            fixed += 1
    return fixed

def _flows(items, live):
    """Which posting accounts with entries reach each account, by how many
    paths: exactly what compute_report_column adds up, at every date. Two
    layouts with the same flows into a line show the same figure on it."""
    from collections import Counter
    tt, posting = {}, set()
    for it in items:
        n = it['acct_name']
        if not n or (it['computed'] or ''):
            continue
        tt.setdefault(n, set()).update(_slots(it))
        if it['account_type'] == 'posting':
            posting.add(n)
    memo = {}
    def reach(n, stack):
        if n in memo:
            return memo[n]
        out = Counter()
        if n in stack:
            return out
        for t in tt.get(n, ()):
            out[t] += 1
            out.update(reach(t, stack | {n}))
        memo[n] = out
        return out
    flows = {}
    for p in posting & live:
        flows.setdefault(p, Counter())[p] += 1
        for t, k in reach(p, frozenset()).items():
            flows.setdefault(t, Counter())[p] += k
    return flows

def unlink_total(report_name, line, total):
    """Take ONE total-to link off a line on a report: the line stops rolling
    into `total` and keeps every other total it rolls into (packed into slot 1
    up). Any line, a total line included. `line` is an account or line:<id>.

    Refused, nothing changed: the line does not roll into `total`; it is the
    only total the line rolls into (the line would roll into nothing and its
    figure drop out of the statement: moveaccount --total, deltotal or
    delreport are the doors for that); a TRX-pinned line; or a NEW
    report-check error. Layout only: no posting moves."""
    total = (total or '').strip()
    if not total:
        raise ValueError("Name the total the line is to stop rolling into.")
    def change(db):
        rpt = _report_named(db, report_name)
        item = _resolve_line(db, rpt, line)
        if not item['acct_name']:
            raise ValueError(f"Line {item['id']} on {rpt['name']} is a {_line_kind(item)}; "
                             f"it rolls into nothing.")
        name, have = item['acct_name'], _slots(item)
        keep = [t for t in have if t.upper() != total.upper()]
        if len(keep) == len(have):
            raise ValueError(f"{name} on {rpt['name']} does not roll into {total.upper()}; it "
                             f"rolls into {', '.join(have) or 'nothing'}.")
        gone = next(t for t in have if t.upper() == total.upper())
        if not keep:
            raise ValueError(f"{gone} is the only total {name} rolls into on {rpt['name']}. "
                             f"Unlinked, the line would roll into nothing and its figure "
                             f"would drop out of the statement. Use moveaccount --total to "
                             f"send it elsewhere, or deltotal / delreport to take it off.")
        check_trx_pinned(item['id'])
        _set_slots(db, item['id'], keep)
        return {'report': rpt['name'], 'account': name, 'line_id': item['id'],
                'unlinked': gone, 'was': have, 'now': keep,
                '_audit': {'action': 'unlink-total',
                           'summary': f"{name} on {rpt['name']} (line {item['id']}) no longer "
                                      f"rolls into {gone}; rolls into {', '.join(keep)}",
                           'detail': {'report': rpt['name'], 'line_id': item['id'],
                                      'account': name, 'was': have, 'now': keep}}}
    return _layout_guard('Unlinking', change)

def _report_delete_plan(db, report_name, unlink):
    """What deleting a report takes with it, or the refusal. Reads only."""
    rpt = _report_named(db, report_name)
    rname = rpt['name']
    if rname.upper() in PROTECTED_REPORTS:
        raise ValueError(f"{rname} is one of the books' own reports "
                         f"({', '.join(PROTECTED_REPORTS)}); it cannot be deleted.")
    items = [dict(r) for r in db.execute(
        "SELECT ri.*, a.name AS acct_name, a.account_type, a.computed, r.name AS report "
        "FROM report_items ri LEFT JOIN accounts a ON a.id=ri.account_id "
        "JOIN reports r ON r.id=ri.report_id ORDER BY r.id, ri.position")]
    mine = [i for i in items if i['report_id'] == rpt['id']]
    others = [i for i in items if i['report_id'] != rpt['id']]
    pinned = trx_pinned_item_ids()
    if any(i['id'] in pinned for i in mine):
        raise ValueError(PINNED_MSG)
    elsewhere = {i['account_id'] for i in others if i['account_id']}
    only_ids = list(dict.fromkeys(i['account_id'] for i in mine
                                  if i['account_id'] and i['account_id'] not in elsewhere))
    only = [dict(r) for r in db.execute(
        f"SELECT * FROM accounts WHERE id IN ({','.join('?' * len(only_ids))}) ORDER BY name",
        only_ids)] if only_ids else []
    nlines = {r[0]: r[1] for r in db.execute(
        "SELECT account_id, COUNT(*) FROM lines GROUP BY account_id")}
    posted = [f"{a['name']} ({nlines[a['id']]} line(s))" for a in only if nlines.get(a['id'])]
    if posted:
        raise ValueError(f"{len(posted)} account(s) with postings sit only on {rname}: "
                         f"{', '.join(posted[:12])}{' ...' if len(posted) > 12 else ''}. "
                         f"Deleting {rname} would orphan their posted history. Put them on "
                         f"another report first (placeaccount), or recode their entries.")
    system = [a['name'] for a in only
              if a['system'] or (a['computed'] or '') or a['name'].upper() in CHAIN_TOTALS
              or a['name'].upper().startswith('RE.') or a['name'].upper() in OPENING_BLOCKED
              or a['name'].upper() in (CONVERSION_ACCT, OPENING_RE_ACCT) + CONTROL_ACCTS
              or is_aje_journal(a['id'])]
    if system:
        raise ValueError(f"{', '.join(system)} live(s) only on {rname} and the books stand on "
                         f"them; {rname} cannot be deleted.")
    names = {a['name'].upper() for a in only}
    held = []
    for r in db.execute("SELECT id, account_name FROM import_rules"):
        if (r['account_name'] or '').upper() in names:
            held.append(f"import rule {r['id']} posts to {r['account_name']} (delrule it)")
    for t in db.execute("SELECT id, collected_account, paid_account FROM tax_codes"):
        for acc in (t['collected_account'], t['paid_account']):
            if (acc or '').upper() in names:
                held.append(f"tax code {t['id']} posts to {acc}")
    held += [f"{a['name']} is linked to {a['interco_account']} in {a['interco_book']} "
             f"(interco unlink it)" for a in only if (a['interco_book'] or '').strip()]
    if held:
        raise ValueError(f"Accounts living only on {rname} are still in use: "
                         f"{'; '.join(held)}.")
    unlinks, after = [], []
    for i in others:
        have = _slots(i)
        drop = [t for t in have if t.upper() in names]
        if drop:
            keep = [t for t in have if t.upper() not in names]
            unlinks.append({'report': i['report'], 'line_id': i['id'],
                            'account': i['acct_name'] or '', 'drop': drop, 'keep': keep})
            i = {**i, **dict(zip(SLOTS, keep + [''] * (6 - len(keep))))}
        after.append(i)
    if unlinks and not unlink:
        per = {}
        for u in unlinks:
            per[u['report']] = per.get(u['report'], 0) + 1
        raise ValueError(f"{len(unlinks)} line(s) on other reports roll into accounts that live "
                         f"only on {rname} ({', '.join(f'{k} {v}' for k, v in per.items())}). "
                         f"`delreport {rname} --unlink` lists them; add --apply to take those "
                         f"links off and delete {rname}.")
    stranded = [f"{u['account'] or 'line ' + str(u['line_id'])} on {u['report']}"
                for u in unlinks if not u['keep']]
    if stranded:
        raise ValueError(f"{len(stranded)} line(s) on other reports roll ONLY into accounts on "
                         f"{rname}: {', '.join(stranded[:12])}{' ...' if len(stranded) > 12 else ''}. "
                         f"Unlinked they would roll into nothing; move them first "
                         f"(moveaccount --total).")
    live = {a['name'] for a in db.execute(
        "SELECT name FROM accounts WHERE id IN (SELECT DISTINCT account_id FROM lines)")}
    fb, fa = _flows(items, live), _flows(after, live)
    changed = sorted({i['acct_name'] for i in after if i['acct_name']
                      and fb.get(i['acct_name']) != fa.get(i['acct_name'])})
    if changed:
        raise ValueError(f"Deleting {rname} would change the figure on {len(changed)} line(s) "
                         f"on other reports: {', '.join(changed[:12])}"
                         f"{' ...' if len(changed) > 12 else ''}. They draw on {rname}; "
                         f"rewire them first.")
    kinds = {}
    for i in mine:
        k = _line_kind(i)
        kinds[k] = kinds.get(k, 0) + 1
    return {'report': rname, 'report_id': rpt['id'], 'lines': len(mine), 'line_kinds': kinds,
            'accounts_removed': [{'account': a['name'], 'type': a['account_type'],
                                  'description': a['description'] or '',
                                  'gifi_code': a['gifi_code'] or ''} for a in only],
            'accounts_kept': sorted({i['acct_name'] for i in mine
                                     if i['account_id'] in elsewhere}),
            'unlinks': unlinks, '_items': mine, '_accounts': only}

def delete_report(report_name, unlink=False, apply=True):
    """v196: delete a report and every line on it. An account left on no report
    goes with it (it has no postings: that is a refusal); an account also on
    another report keeps its record and its other lines.

    unlink=False: refused while any line on another report rolls into an
    account that lives only here. unlink=True: those links come off too (each
    line keeps its other totals); with apply=False nothing changes and the
    answer is the plan, the same refusals included.

    Refused, nothing changed: BS, IS, TRX or AJE; a TRX-pinned line; an account
    with postings that sits only here (its posted history would be orphaned); a
    system account, the AR/AP control, or one an import rule, tax code or
    intercompany link uses, living only here; a line elsewhere that would roll
    into nothing; ANY figure on another report that would change (the flows
    into every remaining line are compared, so no date can differ); or a NEW
    report-check error. Layout only: no posting moves. One audit row."""
    if unlink and not apply:
        with get_db() as db:
            plan = _report_delete_plan(db, report_name, unlink)
        plan.pop('_items'); plan.pop('_accounts'); plan.pop('report_id')
        plan['applied'] = False
        return plan
    def change(db):
        plan = _report_delete_plan(db, report_name, unlink)
        for u in plan['unlinks']:
            _set_slots(db, u['line_id'], u['keep'])
        db.execute("DELETE FROM report_items WHERE report_id=?", (plan['report_id'],))
        for a in plan['_accounts']:
            db.execute("DELETE FROM accounts WHERE id=?", (a['id'],))
        db.execute("DELETE FROM meta WHERE key=?", (f"columns_{plan['report_id']}",))
        db.execute("DELETE FROM reports WHERE id=?", (plan['report_id'],))
        n_t = sum(1 for a in plan['_accounts'] if a['account_type'] == 'total')
        detail = {'report': plan['report'], 'report_id': plan['report_id'],
                  'lines': plan.pop('_items'), 'accounts': plan.pop('_accounts'),
                  'unlinks': plan['unlinks']}
        plan.pop('report_id')
        plan['applied'] = True
        plan['_audit'] = {'action': 'delete-report',
                          'summary': f"deleted report {plan['report']}: {plan['lines']} line(s), "
                                     f"{len(detail['accounts'])} account(s) removed ({n_t} total, "
                                     f"{len(detail['accounts']) - n_t} posting, none with entries), "
                                     f"{len(plan['unlinks'])} link(s) taken off other reports",
                          'detail': detail}
        return plan
    return _layout_guard('Deleting the report', change)

CONTROL_ACCTS = ('AR', 'AP')     # the receivable / payable control the subledgers feed

def delete_account(account_name):
    """v176: remove an EMPTY posting account: its line on every report, then
    the account record (its GIFI codes go with the row). One db transaction.

    Refused, with nothing changed, when the account has any transaction line
    in any year, is a total or anything totals to it, is a system account
    (RE chain, suspense, conversion, a year journal, computed lines) or the
    AR/AP control, an import rule or a tax code points at it, it carries an
    intercompany link, or a line is TRX-pinned. The report check runs after;
    a NEW error puts everything back."""
    account_name = (account_name or '').strip()
    with get_db() as db:
        acct = db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE",
                          (account_name,)).fetchone()
        if not acct:
            raise ValueError(f"Account not found: '{account_name}'")
        name = acct['name']
        if acct['account_type'] != 'posting':
            raise ValueError(f"{name} is a total account. Only an empty posting account "
                             f"can be removed.")
        feeds = db.execute(
            "SELECT COUNT(*) FROM report_items WHERE " + ' OR '.join(
                f"total_to_{n}=? COLLATE NOCASE" for n in range(1, 7)),
            (name,) * 6).fetchone()[0]
        if feeds:
            raise ValueError(f"{feeds} line(s) total to {name}; it cannot be removed.")
        up = name.upper()
        if (acct['system'] or (acct['computed'] or '') or up in OPENING_BLOCKED
                or up in (CONVERSION_ACCT, OPENING_RE_ACCT) or up.startswith('RE.')
                or is_aje_journal(acct['id'])):
            raise ValueError(f"{name} is a system account; it cannot be removed.")
        if up in CONTROL_ACCTS:
            raise ValueError(f"{name} is the {'receivable' if up == 'AR' else 'payable'} "
                             f"control account; it cannot be removed.")
        n = db.execute("SELECT COUNT(*) FROM lines WHERE account_id=?",
                       (acct['id'],)).fetchone()[0]
        if n:
            raise ValueError(f"{name} has {n} transaction line(s). Only an account with "
                             f"no entries in any year can be removed; recode them first.")
        rules = [r['id'] for r in db.execute(
            "SELECT id FROM import_rules WHERE account_name=? COLLATE NOCASE ORDER BY id",
            (name,))]
        if rules:
            raise ValueError(f"Import rule(s) {', '.join(map(str, rules))} post to {name}; "
                             f"delrule them first.")
        taxes = [t['id'] for t in db.execute(
            "SELECT id FROM tax_codes WHERE collected_account=? COLLATE NOCASE "
            "OR paid_account=? COLLATE NOCASE ORDER BY id", (name, name))]
        if taxes:
            raise ValueError(f"Tax code(s) {', '.join(taxes)} post to {name}; it cannot "
                             f"be removed.")
        if (acct['interco_book'] or '').strip():
            raise ValueError(f"{name} is linked to {acct['interco_account']} in "
                             f"{acct['interco_book']}; interco unlink first.")
        items = db.execute(
            "SELECT ri.*, r.name AS report FROM report_items ri JOIN reports r "
            "ON r.id=ri.report_id WHERE ri.account_id=? ORDER BY r.id, ri.position",
            (acct['id'],)).fetchall()
        for it in items:
            check_trx_pinned(it['id'])
    before = {i['message'] for i in validate_report_chain()}
    with get_db() as db:
        for it in items:
            db.execute("DELETE FROM report_items WHERE id=?", (it['id'],))
            _resequence(db, it['report_id'])
        db.execute("DELETE FROM accounts WHERE id=?", (acct['id'],))
    issues = validate_report_chain()
    new_errors = [i['message'] for i in issues
                  if i['level'] == 'error' and i['message'] not in before]
    if new_errors:
        with get_db() as db:            # put the account and its lines back exactly
            cols = list(acct.keys())
            db.execute(f"INSERT INTO accounts({','.join(cols)}) VALUES"
                       f"({','.join('?' * len(cols))})", tuple(acct[c] for c in cols))
            for it in items:
                cols = [c for c in it.keys() if c != 'report']
                db.execute(f"INSERT INTO report_items({','.join(cols)}) VALUES"
                           f"({','.join('?' * len(cols))})", tuple(it[c] for c in cols))
                _resequence(db, it['report_id'])
        raise ValueError("Removal refused, nothing changed — it would leave: "
                         + '; '.join(new_errors))
    return {'account': name, 'description': acct['description'] or '',
            'gifi_code': acct['gifi_code'] or '',
            'lines': [{'report': it['report'], 'description': it['description'] or '',
                       'total_to': it['total_to_1'] or ''} for it in items],
            'validate': [i for i in issues if i['message'] not in before]}

def db_gifi(account_id):
    with get_db() as db:
        r = db.execute("SELECT gifi_code FROM accounts WHERE id=?", (account_id,)).fetchone()
    return (r['gifi_code'] or '') if r else ''

def add_account_placed(name, normal_balance, description='', report_name='',
                       after_account='', total_to='', account_number='', gifi_code=''):
    """Create a POSTING account and put it on a statement in ONE transaction:
    either both happen or neither does — no orphan account left behind by a
    placement that was refused."""
    name = (name or '').strip().upper()
    normal_balance = (normal_balance or '').strip().upper()
    if not name:
        raise ValueError("Account name is required.")
    if normal_balance not in ('D', 'C'):
        raise ValueError("normal_balance must be 'D' or 'C'.")
    if not (report_name or '').strip():
        raise ValueError("A posting account must be placed on a report (e.g. BS or IS) "
                         "or its postings drop off the statements.")
    gifi_code = validate_gifi(gifi_code)     # explicit code wins; else the group's
    with get_db() as db:
        if db.execute("SELECT 1 FROM accounts WHERE name=? COLLATE NOCASE", (name,)).fetchone():
            raise ValueError(f"Account '{name}' already exists.")
        cur = db.execute(
            "INSERT INTO accounts(name, normal_balance, description, account_type, account_number, "
            "gifi_code) VALUES(?,?,?,?,?,?)", (name, normal_balance, description or '', 'posting',
                                               account_number or '', gifi_code))
        account_id = cur.lastrowid
        plan = _plan_placement(db, report_name, name, after_account, total_to)
        item_id = _apply_placement(db, plan)
        gifi_now = db.execute("SELECT gifi_code FROM accounts WHERE id=?",
                              (account_id,)).fetchone()['gifi_code'] or ''
    return {'account_id': account_id, 'name': name, 'report_item_id': item_id,
            'report': plan['report'], 'total_to': plan['total_to'], 'indent': plan['indent'],
            'gifi_code': gifi_now}

# ─── Transactions & Lines ─────────────────────────────────────────

def generate_ref():
    """Generate a random 5-char alphanumeric reference (lowercase + digits)."""
    import random, string
    chars = string.ascii_lowercase + string.digits
    return ''.join(random.choice(chars) for _ in range(5))

def _meta_on(db, key, default=''):
    """get_meta() against an ALREADY-OPEN connection.

    get_meta() opens its own connection, which is right for a one-off read and
    ruinous inside a posting loop: a fresh sqlite3.connect + two PRAGMAs +
    commit + close for EVERY transaction. Profiled on a 12,000-row batch it was
    88% of the entire cost of the import, and connection-open is far dearer on
    Windows than it is here — a real conversion measured 20x slower per row on
    the operator's machine than on this one."""
    row = db.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
    return row['value'] if row else default


def _entry_error(date_str, lines, totals, lock, ceiling, lock_words=''):
    """The posting rules, as pure checks over data already in hand.

    ONE definition, called by BOTH doors — the single-entry door
    (_post_transaction_db) and the bulk door (post_bulk_batch) — so the fast
    path and the careful path can never drift apart on what is allowed.
    Returns the refusal text, or None if the entry may be posted.

    totals: {account_id: name} for total accounts. It only ever needs to cover
    the ids in `lines`; the single door looks up just those, the bulk door
    fetches the whole chart once.
    """
    total = sum(l[1] for l in lines)
    if total != 0:
        return f"Transaction does not balance: off by {total/100:.2f}"
    if len(lines) < 2:
        return "Transaction must have at least 2 lines"
    for acct_id, amount, desc in lines:
        if acct_id in totals:
            return (f"Cannot post to '{totals[acct_id]}' — it is a total account. "
                    f"Post to a detail account instead.")
    if lock and date_str <= lock:
        return (f"Date {date_str} is on or before the {lock_words or f'lock date ({lock})'}. "
                f"Posting is not allowed.")
    if ceiling and date_str > ceiling:
        return (f"Date {date_str} is after the fiscal year end ({ceiling}). "
                f"Check the date, or open the next year in Options → System Fiscal Year.")
    return None


def _post_transaction_db(db, date_str, reference, description, lines, _bypass_ceiling=False, batch=''):
    """Validate and insert ONE transaction on an already-open connection.
    No commit here — the caller owns the transaction boundary, which is what
    makes batch imports atomic. Every posting guard lives here so all paths
    (single post, batch import) share identical rules."""
    total = sum(l[1] for l in lines)
    if total != 0:
        raise ValueError(f"Transaction does not balance: off by {total/100:.2f}")
    if len(lines) < 2:
        raise ValueError("Transaction must have at least 2 lines")
    # Auto-assign reference if blank
    if not reference or not reference.strip():
        reference = generate_ref()
    # Block posting to total accounts
    # ONE question for the whole entry, not one per line. Restricted to the ids
    # actually being posted — _entry_error only ever looks up those — so this is
    # the same dict the bulk door builds from the whole chart.
    slots = ','.join('?' * len(lines))
    totals = {r['id']: r['name'] for r in db.execute(
        f"SELECT id, name FROM accounts WHERE id IN ({slots}) AND account_type='total'",
        [l[0] for l in lines])}
    lock, words = effective_lock(db)
    err = _entry_error(date_str, lines, totals, lock,
                       '' if _bypass_ceiling else fiscal_ceiling(), words)
    if err:
        raise ValueError(err)
    cur = db.execute("INSERT INTO transactions(date, reference, description, import_batch, created_by) "
                     "VALUES(?,?,?,?,?)",
        (date_str, reference, description, batch, current_actor(db)['id']))
    txn_id = cur.lastrowid
    for i, (acct_id, amount, desc) in enumerate(lines):
        db.execute("INSERT INTO lines(transaction_id, account_id, amount, description, sort_order) VALUES(?,?,?,?,?)",
            (txn_id, acct_id, amount, desc, i))
    return txn_id

def add_transaction(date_str, reference, description, lines, _bypass_ceiling=False):
    with get_db() as db:
        tid = _post_transaction_db(db, date_str, reference, description, lines, _bypass_ceiling)
        _audit_post(db, tid)
        return tid

def add_memo_line(account_id, date_str, reference, description):
    """A dated memo line in a ledger: ONE line, zero amount.
    By design it is the one transaction with a single line (it moves nothing).
    The browser wrote it with its own INSERTs; now one door, with the date
    fence and no total account (a note on a total would sit on a line the
    statements build from other lines)."""
    acct = get_account(account_id)
    if not acct:
        raise ValueError(f"Account not found: id {account_id}")
    if acct['account_type'] == 'total':
        raise ValueError(f"'{acct['name']}' is a total account; a memo line goes on a detail account.")
    err = date_fence_error(date_str)
    if err:
        raise ValueError(err)
    with get_db() as db:
        tid = db.execute("INSERT INTO transactions(date, reference, description, created_by) "
                         "VALUES(?,?,?,?)", (date_str, reference or generate_ref(), description,
                                             current_actor(db)['id'])).lastrowid
        db.execute("INSERT INTO lines(transaction_id, account_id, amount, description, sort_order) "
                   "VALUES(?,?,0,?,0)", (tid, account_id, description))
        _audit_post(db, tid, 'memo')
    return tid

def add_simple_transaction(date_str, reference, description, debit_acct_id, credit_acct_id, amount_cents):
    return add_transaction(date_str, reference, description, [
        (debit_acct_id, amount_cents, description),
        (credit_acct_id, -amount_cents, description)])

# ─── Import batches ────────────────────────────────────────────────
# An import is a UNIT: it lands whole or not at all, and it can be deleted
# whole. That is the entire robustness story for bulk data — any mistake
# (wrong file, wrong account, wrong mapping) is cured by delete-and-redo,
# never by hand-picking rows out of a half-landed import.

def _post_batch_db(db, txns, prefix='imp', avoid=''):
    """Post a batch on an ALREADY-OPEN connection. No commit — the caller owns
    the transaction boundary, which is what lets a conversion be REPLACED
    (delete + repost) without a window where the client has no opening position."""
    if not txns:
        raise ValueError("Nothing to import")
    batch_id = prefix + '-' + datetime.now().strftime('%Y%m%d-%H%M%S')
    # Two batches inside the same second must not share a tag
    n = db.execute("SELECT COUNT(*) FROM transactions WHERE import_batch=?", (batch_id,)).fetchone()[0]
    if n or (avoid and batch_id == avoid):
        # `avoid` is the batch being REPLACED in this same transaction: its rows
        # are already gone, so a row count cannot see the clash.
        batch_id += '-' + generate_ref()[:3]
    ids = []
    for row_num, (d, ref, desc, lines) in enumerate(txns, start=1):
        try:
            ids.append(_post_transaction_db(db, d, ref, desc, lines, batch=batch_id))
        except ValueError as e:
            raise ValueError(f"row {row_num} ('{str(desc)[:40]}'): {e}")
    # v189: ONE log line for the batch (each entry carries created_by itself).
    dates = sorted(t[0] for t in txns)
    span = f"#{ids[0]}-#{ids[-1]}" if len(ids) > 1 else f"#{ids[0]}"
    if prefix == AJE_PREFIX:
        # v191: an adjustment is laid down one 2-line transaction per LEG, all
        # sharing its reference. Counting transactions read as N postings to
        # anyone auditing (one 2-leg AJE would read as "2 entries").
        # Count the adjustments; the legs are the detail.
        refs = list(dict.fromkeys(str(t[1] or '') for t in txns))
        what = (f"posted {len(refs)} adjusting entr{'y' if len(refs) == 1 else 'ies'} "
                f"({', '.join(refs[:6])}{', ...' if len(refs) > 6 else ''}) in batch {batch_id}: "
                f"{len(ids)} leg{'s' if len(ids) != 1 else ''} as transactions {span}")
    else:
        what = (f"posted batch {batch_id}: {len(ids)} entr{'y' if len(ids) == 1 else 'ies'}, "
                f"{span}")
    _audit(db, 'post-batch', batch=batch_id,
           summary=f"{what}, dated {dates[0]} to {dates[-1]}",
           detail={'count': len(ids), 'first_txn': ids[0], 'last_txn': ids[-1]}
                  | ({'adjustments': refs} if prefix == AJE_PREFIX else {}))
    return batch_id, ids


BULK_CHUNK = 5000        # rows per executemany; keeps memory flat on a big book


def post_bulk_batch(txns, batch, bypass_ceiling=False, progress=None, total=0):
    """Post a whole prepared batch in ONE pass. The bulk door.

    Same rules as the single-entry door — they share `_entry_error` — but asked
    with the chart and the lock date read ONCE, and the rows written with
    executemany instead of a round trip per line. Still one db transaction, so
    it is still all-or-nothing: a row that breaks a rule refuses the WHOLE
    batch, naming the row, with nothing written.

    Why it exists: the per-entry door re-read `meta` for every transaction, and
    `get_meta` opens its own connection. On a large converted book that was a
    million fresh OS handles on books.db — profiled at 88% of import cost even
    on a quiet machine, and far worse on Windows, where a scanner inspects each
    open. Bulk data gets a bulk door. See [feedback] GridTRX is a bulk data
    processor; the audit log (v189) records a bulk batch as ONE line.

    txns: an iterable of (date_str, reference, description,
          [(account_id, amount_cents, line_desc), ...]). Consumed lazily, so a
          caller may hand over a generator and never build the second list.
    total: how many rows are coming, when the caller knows — a generator cannot
          be measured, and a counter with no denominator reads as a hang.
    Returns (batch, n_posted).
    """
    tell = progress or (lambda *a: None)
    posted = 0
    with get_db() as db:
      try:
        totals = {r['id']: r['name'] for r in
                  db.execute("SELECT id, name FROM accounts WHERE account_type='total'")}
        known = {r['id'] for r in db.execute("SELECT id FROM accounts")}
        lock, words = effective_lock(db)
        me = current_actor(db)['id']
        ceiling = '' if bypass_ceiling else fiscal_ceiling()
        # AUTOINCREMENT keeps its own counter, which sits ABOVE max(id) once rows
        # have been deleted. Take the higher of the two or the explicit ids
        # collide with a rowid SQLite has already handed out.
        base = db.execute("SELECT COALESCE(MAX(id), 0) FROM transactions").fetchone()[0]
        seq = db.execute("SELECT seq FROM sqlite_sequence WHERE name='transactions'").fetchone()
        base = max(base, seq[0] if seq else 0)

        tbuf, lbuf = [], []
        def flush():
            if tbuf:
                db.executemany("INSERT INTO transactions(id, date, reference, "
                               "description, import_batch, created_by) VALUES(?,?,?,?,?,?)", tbuf)
                db.executemany("INSERT INTO lines(transaction_id, account_id, "
                               "amount, description, sort_order) VALUES(?,?,?,?,?)", lbuf)
                tbuf.clear(); lbuf.clear()
                # COMMIT each chunk. Holding one transaction over a million rows
                # meant nothing could fold out of the write-ahead log until the
                # very end: on a real conversion the -wal reached 211 MB, and the
                # commit-plus-checkpoint that followed took an exclusive lock for
                # minutes, freezing every page in the app with no counter moving.
                # Committing as we go keeps the log small and the writes steady.
                db.commit()

        for ix, (date_str, reference, description, lines) in enumerate(txns):
            for acct_id, amount, desc in lines:
                if acct_id not in known:
                    raise ValueError(
                        f"Row {ix + 1} ({date_str}): account id {acct_id} is not "
                        f"in this chart. Nothing was posted.")
            err = _entry_error(date_str, lines, totals, lock, ceiling, words)
            if err:
                raise ValueError(f"Row {ix + 1} ({date_str}): {err} Nothing was posted.")
            if not reference or not str(reference).strip():
                reference = generate_ref()
            base += 1
            tbuf.append((base, date_str, reference, description, batch, me))
            for i, (acct_id, amount, desc) in enumerate(lines):
                lbuf.append((base, acct_id, amount, desc, i))
            posted += 1
            if len(tbuf) >= BULK_CHUNK:
                tell('Posting transactions', posted, total)
                flush()
        flush()
        _audit(db, 'post-batch', batch=batch,
               summary=f"posted batch {batch}: {posted} entries (bulk)", detail={'count': posted})
      except BaseException:
        # Chunked commits mean earlier chunks are already on disk, so
        # "nothing was posted" has to be MADE true rather than left to a
        # rollback. The batch tag is what makes that a single sweep — the same
        # tag Undo uses. Anything short of the process being killed outright
        # still leaves the books exactly as they were.
        db.rollback()
        db.execute("DELETE FROM lines WHERE transaction_id IN "
                   "(SELECT id FROM transactions WHERE import_batch=?)", (batch,))
        db.execute("DELETE FROM transactions WHERE import_batch=?", (batch,))
        db.commit()
        raise
    return batch, posted


def import_grid_data(transactions):
    """v185 — bring in transactions from a Grid data export (Tools → Import
    data), through the door: every row checked first (accounts by name, not a
    total, balanced, two lines or more, the date fence), ONE problem refuses
    the file naming it, then ONE transaction tagged data-..., with each line's
    reconciled tag carried across. It used to INSERT row by row, skip the bad
    ones and post the rest, past the ceiling included.
    Returns (batch, count)."""
    by_name = {a['name'].upper(): a for a in get_accounts()}
    problems, plan = [], []
    for i, t in enumerate(transactions or [], start=1):
        what = f"txn {i} {t.get('date', '')} '{str(t.get('description', ''))[:30]}'"
        d = normalize_date(t.get('date', ''))
        if not d:
            problems.append(f"{what}: bad date"); continue
        err = date_fence_error(d)
        if err:
            problems.append(f"{what}: {err}"); continue
        lines, recs, bad = [], [], []
        for ln in t.get('lines', []):
            a = by_name.get(str(ln.get('account_name', '')).upper())
            if not a:
                bad.append(f"no account {ln.get('account_name')}")
            elif a['account_type'] == 'total':
                bad.append(f"{a['name']} is a total account")
            else:
                lines.append((a['id'], int(ln['amount']), ln.get('description', '') or ''))
                recs.append(ln.get('reconciled', 0) or 0)
        if bad:
            problems.append(f"{what}: {'; '.join(bad)}"); continue
        if len(lines) < 2 or sum(l[1] for l in lines):
            problems.append(f"{what}: does not balance or has fewer than two lines"); continue
        plan.append(((d, t.get('reference', '') or '', t.get('description', '') or '', lines), recs))
    if problems:
        raise ValueError(f"{len(problems)} transaction(s) cannot go in, so NOTHING was imported: "
                         + '; '.join(problems[:8]) + ('; ...' if len(problems) > 8 else ''))
    if not plan:
        raise ValueError("No transactions in the file.")
    with get_db() as db:
        batch, ids = _post_batch_db(db, [p[0] for p in plan], 'data')
        for tid, (_, recs) in zip(ids, plan):
            lids = [r[0] for r in db.execute(
                "SELECT id FROM lines WHERE transaction_id=? ORDER BY sort_order, id", (tid,))]
            for lid, rec in zip(lids, recs):
                if rec:
                    db.execute("UPDATE lines SET reconciled=? WHERE id=?", (rec, lid))
    return batch, len(ids)

def post_import_batch(txns, prefix='imp'):
    """Atomically post a prepared list of transactions as one tagged batch.

    txns: [(date_str, reference, description, lines), ...]
    Returns (batch_id, txn_ids). ANY row failing rolls back the ENTIRE batch,
    so a re-run after fixing the file can never create partial duplicates.
    """
    with get_db() as db:
        return _post_batch_db(db, txns, prefix)

# SQL predicate: is a line reconciled? The reconciled column holds 0 (open) or a
# TAG (statement date, payment ref, or plain 1). Text tags mean
# `reconciled=1` no longer matches; use this expression instead.
REC_SQL = "(l.reconciled IS NOT NULL AND l.reconciled NOT IN (0,''))"

def list_import_batches(limit=10):
    """Recent import batches with enough context to recognize and undo them."""
    with get_db() as db:
        return db.execute(f"""
            SELECT t.import_batch AS batch_id,
                   COUNT(*) AS txn_count,
                   MIN(t.date) AS date_from, MAX(t.date) AS date_to,
                   MAX(t.created_at) AS imported_at,
                   (SELECT a.name FROM lines l JOIN accounts a ON a.id = l.account_id
                      JOIN transactions t2 ON t2.id = l.transaction_id
                     WHERE t2.import_batch = t.import_batch
                     GROUP BY a.name ORDER BY COUNT(*) DESC, a.name LIMIT 1) AS main_account,
                   (SELECT COUNT(*) FROM lines l JOIN transactions t3 ON t3.id = l.transaction_id
                     WHERE t3.import_batch = t.import_batch AND {REC_SQL}) AS reconciled_count
            FROM transactions t
            WHERE t.import_batch != ''
            GROUP BY t.import_batch
            ORDER BY imported_at DESC, batch_id DESC LIMIT ?""", (limit,)).fetchall()

def delete_import_batch(batch_id):
    """Delete every transaction in an import batch, atomically. The undo half of
    delete-and-redo: fix the file or the rules, wipe the batch, import again.
    Refuses if any line is reconciled or any date is on/before the lock —
    at that point it's no longer 'just an import'."""
    if not batch_id or not str(batch_id).strip():
        raise ValueError("No batch id given")
    with get_db() as db:
        n = db.execute("SELECT COUNT(*) FROM transactions WHERE import_batch=?", (batch_id,)).fetchone()[0]
        if not n:
            raise ValueError(f"No transactions found for batch '{batch_id}'")
        rec = db.execute(
            "SELECT COUNT(*) FROM lines l JOIN transactions t ON t.id = l.transaction_id "
            f"WHERE t.import_batch=? AND {REC_SQL}", (batch_id,)).fetchone()[0]
        if rec:
            raise ValueError(f"Batch has {rec} reconciled line(s) — unreconcile them first if you really mean to delete it.")
        lock, words = effective_lock(db)
        if lock:
            locked = db.execute("SELECT COUNT(*) FROM transactions WHERE import_batch=? AND date<=?",
                                (batch_id, lock)).fetchone()[0]
            if locked:
                raise ValueError(f"Batch has {locked} transaction(s) on or before the {words}.")
        _audit_batch_delete(db, batch_id, n)
        db.execute("DELETE FROM lines WHERE transaction_id IN "
                   "(SELECT id FROM transactions WHERE import_batch=?)", (batch_id,))
        db.execute("DELETE FROM transactions WHERE import_batch=?", (batch_id,))
        return n

def post_entries(entries, dry_run=False):
    """v184 — post a list of entries in ONE transaction, tagged as one batch:
    the batch door for an agent that would otherwise call `post` 200 times.

    entries: [{'date', 'reference'?, 'description', 'lines': [{'account',
    'cents'} ...]}]: account by name (or id), cents signed (+ debit,
    - credit). Every entry must balance and pass the same guards as `post`
    (_post_transaction_db). ALL OR NOTHING: an unknown account, a bad date or
    one entry that breaks a rule refuses the whole list, naming the entry, and
    nothing is posted. dry_run = all of it, then rolled back.
    Returns {'batch', 'txn_ids', 'posted', 'dry_run'}; delete_import_batch
    removes the batch whole."""
    if not isinstance(entries, list) or not entries:
        raise ValueError("No entries given: expected a list of {date, description, lines}.")
    by_name = {a['name'].upper(): a for a in get_accounts()}
    by_id = {a['id']: a for a in by_name.values()}
    txns, problems = [], []
    for i, e in enumerate(entries, start=1):
        if not isinstance(e, dict):
            problems.append(f"entry {i}: not an object"); continue
        d = normalize_date(str(e.get('date', '')))
        if not d:
            problems.append(f"entry {i}: bad date '{e.get('date', '')}'"); continue
        lines, bad = [], False
        for j, ln in enumerate(e.get('lines') or [], start=1):
            ref = ln.get('account') if isinstance(ln, dict) else None
            acct = by_id.get(ref) if isinstance(ref, int) else by_name.get(str(ref or '').strip().upper())
            cents = ln.get('cents') if isinstance(ln, dict) else None
            if not acct:
                problems.append(f"entry {i} line {j}: no account '{ref}'"); bad = True; continue
            if not isinstance(cents, int) or isinstance(cents, bool):
                problems.append(f"entry {i} line {j}: cents must be a whole number of cents, got {cents!r}")
                bad = True; continue
            line_desc = str(ln.get('description') or e.get('description') or '')
            tax_code = str(ln.get('tax') or ln.get('tax_code') or '').strip()
            if tax_code:
                tc = get_tax_code(tax_code)
                if not tc:
                    problems.append(f"entry {i} line {j}: tax code '{tax_code}' not found")
                    bad = True; continue
                sp = tax_split(cents, tc, _tax_side_for_account(acct, cents))
                if sp and sp['tax']:
                    tacct = by_name.get(sp['tax_account'].upper())
                    if not tacct:
                        problems.append(f"entry {i} line {j}: tax account '{sp['tax_account']}' not found")
                        bad = True; continue
                    sign = 1 if cents > 0 else -1
                    tax_signed = sp['tax'] * sign
                    net_signed = cents - tax_signed
                    lines.append((acct['id'], net_signed, line_desc))
                    lines.append((tacct['id'], tax_signed, f"{tc['id']} on {line_desc[:30]}"))
                else:
                    lines.append((acct['id'], cents, line_desc))
            else:
                lines.append((acct['id'], cents, line_desc))
        if bad:
            continue
        txns.append((d, str(e.get('reference') or ''), str(e.get('description') or ''), lines))
    if problems:
        raise ValueError(f"{len(problems)} problem(s), so NOTHING was posted: "
                         + '; '.join(problems[:10]) + ('; ...' if len(problems) > 10 else ''))
    out = {'dry_run': bool(dry_run)}
    try:
        with get_db() as db:
            try:
                batch, ids = _post_batch_db(db, txns, 'post')
            except ValueError as e:
                raise ValueError(f"{str(e).replace('row ', 'entry ', 1)} Nothing was posted.") from None
            out.update(batch=batch, txn_ids=ids, posted=len(ids))
            if dry_run:
                raise _DryRun()
    except _DryRun:
        out.update(batch=None, txn_ids=[])
    return out


def state_snapshot():
    """v184 — everything an agent needs to decide its next move, in ONE call
    (it used to take info + lock + ledger EX.SUSP + reconcile + check, stitched
    together, and could act on something read three commands ago). Cents."""
    anchor = fiscal_anchor() or {}
    chk = check_books()
    statuses = [c['status'] for c in chk['checks']]
    susp = {}
    with get_db() as db:
        for a in suspense_accounts():
            r = db.execute("SELECT COUNT(*), COALESCE(SUM(amount), 0) FROM lines "
                           "WHERE account_id = ?", (a['id'],)).fetchone()
            if r[0]:
                susp[a['name']] = {'lines': r[0], 'cents': r[1]}
        unrec = {}
        for r in db.execute(f"""SELECT a.name,
                     SUM(CASE WHEN {REC_SQL} THEN 0 ELSE 1 END) AS n,
                     COALESCE(SUM(CASE WHEN {REC_SQL} THEN 0 ELSE l.amount END), 0) AS c
                   FROM lines l JOIN accounts a ON a.id = l.account_id
                   WHERE a.id IN (SELECT DISTINCT l2.account_id FROM lines l2 WHERE
                                  {REC_SQL.replace('l.', 'l2.')})
                   GROUP BY a.id ORDER BY a.name"""):
            unrec[r['name']] = {'lines': r['n'], 'cents': r['c']}
        txns = db.execute("SELECT COUNT(*) FROM transactions").fetchone()[0]
    last = list_import_batches(1)
    return {
        'company': get_meta('company_name', ''),
        'working_year_end': anchor.get('cy_end', ''),
        'working_year_start': anchor.get('cy_start', ''),
        'ceiling': fiscal_ceiling() or '',
        'lock_date': get_meta('lock_date', '') or '',
        'transactions': txns,
        'openings': openings_state()['status'],
        'suspense': susp,
        'unreconciled': unrec,
        'check': {'ok': 'error' not in statuses, 'errors': statuses.count('error'),
                  'attention': statuses.count('attention'), 'summary': chk['summary'],
                  'outstanding': [{'name': c['name'], 'status': c['status'], 'detail': c['detail']}
                                  for c in chk['checks'] if c['status'] != 'ok']},
        'last_import': ({'batch': last[0]['batch_id'], 'transactions': last[0]['txn_count'],
                         'date_from': last[0]['date_from'], 'date_to': last[0]['date_to'],
                         'account': last[0]['main_account']} if last else None),
    }


# ─── Opening balances (conversion) ─────────────────────────────────
# ONE door for putting a client's opening position into Grid. Before this, the
# conversion was a written procedure (create TRX.OPEN, hand-post a 2-line entry
# per account, work out retained earnings yourself, post it to RE.OB, check
# TRX.OPEN nets to zero) — and every one of those steps is a place to drift.
# Staff were skipping TRX.OPEN, keying retained earnings by hand, and parking
# the whole conversion in EX.SUSP and clearing it down. None of that is possible
# through here: retained earnings is COMPUTED as the residual and never keyed,
# TRX.OPEN is created and used for you, and the whole conversion lands as ONE
# atomic batch that deletes and redoes in a single action.

OPENING_PREFIX  = 'open'      # transactions.import_batch tag → 'open-<stamp>'
OPENING_REF     = 'OPEN'      # every conversion entry carries this reference
OPENING_DESC    = 'Opening balance'
CONVERSION_ACCT = 'TRX.OPEN'
OPENING_RE_ACCT = 'RE.OB'

# Accounts that may never appear in a conversion grid, and why. The message is
# the whole point: it teaches the rule at the moment the rule is broken.
OPENING_BLOCKED = {
    'RE':       "Retained earnings is a total account — it accumulates, you cannot post to it.",
    'RE.OB':    "Opening retained earnings is COMPUTED for you from the balances you enter — "
                "check the figure at the bottom against the prior-year statements.",
    'RE.OPEN':  "That is a computed display line on the income statement, not a posting account.",
    'RE.CLOSE': "That is a computed display line on the income statement, not a posting account.",
    'EX.SUSP':  "Suspense is for transactions you cannot identify yet — never for opening "
                "balances. Enter the real account this balance belongs to.",
    CONVERSION_ACCT: "Grid posts the conversion contra for you — just enter the real accounts.",
}


def opening_batch():
    """The conversion batch tag, or '' if opening balances were never posted.
    Derived from the data, not a flag: delete the batch and the books are back
    to needing openings, with nothing left over to contradict that."""
    # A prefix RANGE, not LIKE: SQLite will not use an index for LIKE, so the
    # old form scanned every transaction — on a large historical book that is a
    # million rows, on EVERY home page load. Same rows, 700x less work.
    lo = OPENING_PREFIX + '-'
    hi = OPENING_PREFIX + '.'      # '.' is the next byte up from '-', so
                                   # [lo, hi) is exactly the lo-prefixed tags
    with get_db() as db:
        r = db.execute("SELECT import_batch FROM transactions "
                       "WHERE import_batch >= ? AND import_batch < ? "
                       "ORDER BY id LIMIT 1", (lo, hi)).fetchone()
    return r['import_batch'] if r else ''


def openings_state():
    """Where this set of books stands on opening balances.

      needed   — nothing posted at all; these are new books (offer the module)
      posted   — a conversion batch is in place
      declined — brand-new client, told us to start at zero
      later    — has activity but no conversion (don't nag; the TRX report has
                 a permanent way in)
    """
    batch = opening_batch()
    with get_db() as db:
        txns = db.execute("SELECT COUNT(*) FROM transactions").fetchone()[0]
        conv = date = ''
        lines = 0
        if batch:
            row = db.execute("SELECT MIN(date) d, COUNT(*) n FROM transactions "
                             "WHERE import_batch=?", (batch,)).fetchone()
            date, lines = row['d'] or '', row['n'] or 0
    if batch:
        status = 'posted'
    elif get_meta('openings_declined', '') == '1':
        status = 'declined'
    elif txns == 0:
        status = 'needed'
    else:
        status = 'later'
    return {'status': status, 'batch': batch, 'conversion_date': date,
            'entry_count': lines, 'txn_count': txns,
            'default_date': default_conversion_date()}


def default_conversion_date():
    """Opening balances are the PRIOR year's closing balances, so the default is
    the prior fiscal year end — from the book's fiscal settings, never the clock."""
    a = fiscal_anchor()
    return a['py_end'] if a else ''


def ensure_conversion_account():
    """TRX.OPEN — the contra every conversion entry posts against. It nets to
    ZERO once the trial balance is complete, which is exactly why it totals to
    nothing and lives off-statement. Its existence and its place on the TRX
    report are the healer's job, so this just makes sure the head is in shape
    and hands the account back."""
    ensure_trx_layout()
    return get_account_by_name(CONVERSION_ACCT)


def opening_account_choices():
    """The accounts offerable in a conversion grid: real posting accounts that
    live on a report, minus the ones the module owns or forbids. Same rule as
    the validator, in one place, so the picker can never suggest a dead end."""
    on_report = accounts_on_any_report()
    out = []
    with get_db() as db:
        for a in db.execute("SELECT id, name, description FROM accounts "
                            "WHERE account_type='posting' AND COALESCE(computed,'')='' "
                            "ORDER BY name"):
            if a['id'] in on_report and a['name'].upper() not in OPENING_BLOCKED:
                out.append({'name': a['name'], 'description': a['description'] or ''})
    return out


# ─── The TRX report: fixed head, open body ─────────────────────────
# TRX is NOT the conversion report, whatever its old title said. It is the
# off-statement workings ledger: the place for anything that
# belongs on no statement and in no subledger — recurring postings like
# "25.SHTRX Expenses paid by shareholder 2025", holding accounts, workings. The
# conversion happens to live at the top of it because it had nowhere better to
# be, not because TRX belongs to it.
#
# So the head is fixed and the body is the operator's:
#   1  Transactions Ledger          (heading)
#   2  Opening conversion balances  (TRX.OPEN)   — pinned
#   3  System Opening Retained Earnings (RE.OB)  — pinned
#   4  … everything else, in whatever order the operator wants
# These print. A report line is not the place for an explanation — the account
# says WHAT it is in as few words as carry the meaning, and the ledger banner and
# tooltip carry the WHY. Keep every one of these short enough to read at a glance
# in a column beside a number.
TRX_HEADING     = 'Transactions Ledger'
TRX_REPORT_DESC = 'Transactions Ledger'
CONVERSION_DESC = 'Opening conversion balances'
OPENING_RE_DESC = 'System Opening RE'
TRX_BODY_LABEL  = 'Workings — recurring entries'
TRX_PINNED_POS  = {'heading': 10, CONVERSION_ACCT: 20, OPENING_RE_ACCT: 30}
TRX_BODY_START  = 40

# ─── Adjusting entries ────────────────────────────────────────────────────
# An AJE is ONE accountant's adjustment — a reference, a date, a description and
# two or more account legs. It lands as N separate 2-line transactions, each leg
# paired against the year's JOURNAL account, which therefore nets to zero and
# shows every leg of every adjustment in one ledger. That shape is not special to
# AJE: it is how the reports and the ledger read everywhere, which is exactly why
# the AJE module must produce it rather than invent its own.
#
# The description is the load-bearing field — it prints on EVERY leg — so it is
# capped at report-line length, the [[feedback-security-identity]] "a name is a
# report line" rule applied to an entry.
AJE_HEADING     = 'Adjusting Entries'
AJE_REPORT_DESC = 'Adjusting Entries'
AJE_DESC_MAX    = 50          # prints on every leg — keep it to a report line
AJE_PREFIX      = 'aje'       # transactions.import_batch tag → 'aje-<stamp>'
AJE_PINNED_POS  = {'heading': 10}
AJE_BODY_START  = 20
AJE_REF_RE      = _re.compile(r'^(\d{2})AJE(\d+)$', _re.I)

def aje_report(db=None):
    """The AJE report row, created if a very old file somehow lacks it."""
    def _get(d):
        r = d.execute("SELECT * FROM reports WHERE name='AJE'").fetchone()
        if not r:
            d.execute("INSERT INTO reports(name, description, sort_order) VALUES('AJE',?,30)",
                      (AJE_REPORT_DESC,))
            r = d.execute("SELECT * FROM reports WHERE name='AJE'").fetchone()
        return r
    if db is not None:
        return _get(db)
    with get_db() as d:
        return _get(d)

def ensure_aje_layout():
    """Force the AJE head into shape on EVERY open, for every file however old.

    Line 1 is the heading. Everything below is the operator's own year journals,
    in their existing order — Grid never reorders them, exactly as with TRX.
    Idempotent; runs from init_db so web, CLI and MCP converge."""
    with get_db() as db:
        rpt = aje_report(db)
        if (rpt['description'] or '') != AJE_REPORT_DESC:
            db.execute("UPDATE reports SET description=? WHERE id=?", (AJE_REPORT_DESC, rpt['id']))

        items = db.execute("SELECT * FROM report_items WHERE report_id=? ORDER BY position, id",
                           (rpt['id'],)).fetchall()
        # Identify the heading by IDENTITY (a label carrying the heading text),
        # never by position — an operator's own line may already sit at 10.
        hits = [i for i in items if i['item_type'] == 'label'
                and (i['description'] or '').strip().lower() == AJE_HEADING.lower()]
        for extra in hits[1:]:
            db.execute("DELETE FROM report_items WHERE id=?", (extra['id'],))
        pinned = set()
        if hits:
            h0 = hits[0]
            if (h0['position'] != AJE_PINNED_POS['heading']
                    or (h0['description'] or '') != AJE_HEADING
                    or (h0['indent'] or 0) != 0):
                db.execute("UPDATE report_items SET position=?, description=?, indent=0 WHERE id=?",
                           (AJE_PINNED_POS['heading'], AJE_HEADING, h0['id']))
            pinned.add(h0['id'])
        else:
            cur = db.execute("INSERT INTO report_items(report_id, position, item_type, description, indent) "
                             "VALUES(?,?,'label',?,0)", (rpt['id'], AJE_PINNED_POS['heading'], AJE_HEADING))
            pinned.add(cur.lastrowid)

        pos = AJE_BODY_START
        for it in db.execute("SELECT id, position FROM report_items WHERE report_id=? ORDER BY position, id",
                             (rpt['id'],)).fetchall():
            if it['id'] in pinned:
                continue
            if it['position'] != pos:
                db.execute("UPDATE report_items SET position=? WHERE id=?", (pos, it['id']))
            pos += 10

def aje_journals():
    """The year journal accounts on the AJE report, in report order."""
    rpt = aje_report()
    out = []
    with get_db() as db:
        rows = db.execute(
            "SELECT ri.id AS item_id, a.* FROM report_items ri JOIN accounts a ON a.id=ri.account_id "
            "WHERE ri.report_id=? AND ri.account_id IS NOT NULL AND a.account_type='posting' "
            "ORDER BY ri.position, ri.id", (rpt['id'],)).fetchall()
    return [dict(r) for r in rows]

def is_aje_journal(account_id):
    """Is this account a year journal on the AJE report?"""
    return any(j['id'] == account_id for j in aje_journals())

def suggest_aje_batch():
    """What to pre-fill the 'new year of adjustments' box with. Suggestions only —
    the operator retypes either of them if the house style differs."""
    a = fiscal_anchor()
    y = a['fy'] if a else date.today().year
    name = f"{str(y)[-2:]}AJE"
    n, suffix = name, 1
    while get_account_by_name(n) and not is_aje_journal(get_account_by_name(n)['id']):
        suffix += 1
        n = f"{name}-{suffix}"          # the plain name is taken by something else
    return {'account': n, 'description': f"{y} Adjusting Entries", 'year': y}

def create_aje_batch(account_name, description=''):
    """Create a year's journal account and put it on the AJE report.

    This is the ONE door — it guarantees the account is a posting account, is
    credit-normal (it nets to zero, so the side is arbitrary; C matches the
    existing import path), and actually appears on the report where the operator
    will look for it."""
    name = (account_name or '').strip().upper()
    desc = (description or '').strip()
    if not name:
        raise ValueError("Give the year's entries an account name (e.g. 26AJE).")
    if len(name) > 20:
        raise ValueError("Account name is too long — keep it short, like 26AJE.")
    if not desc:
        raise ValueError("Give the year's entries a description (e.g. 2026 Adjusting Entries).")
    if len(desc) > 40:
        raise ValueError(f"Description is {len(desc)} characters — keep it to 40 or fewer; "
                         f"it prints beside a number.")
    existing = get_account_by_name(name)
    if existing:
        if existing['account_type'] != 'posting':
            raise ValueError(f"'{name}' already exists and is a {existing['account_type']} account.")
        if not is_aje_journal(existing['id']):
            raise ValueError(f"'{name}' is already an account in this file, and it is not on the "
                             f"AJE report. Pick another name.")
        raise ValueError(f"'{name}' already exists on the AJE report — open it, or pick another name.")
    rpt = aje_report()
    acct_id = add_account(name, 'C', desc, 'posting')
    add_report_item(rpt['id'], 'account', desc, acct_id, indent=1)
    ensure_aje_layout()
    return get_account(acct_id)

def next_aje_ref(journal_id):
    """The next reference in this journal's own sequence — 26AJE01, 26AJE02, …

    Sequence is per JOURNAL, so each year numbers from 01 and a reference names
    the year it belongs to without anyone having to remember which."""
    acct = get_account(journal_id)
    if not acct:
        raise ValueError("Journal account not found")
    name = (acct['name'] or '').strip().upper()
    # A journal named 26AJE numbers its own entries 26AJE01, 26AJE02, … A journal
    # the operator named something else still gets a house-format reference, taken
    # from the fiscal year.
    if _re.match(r'^\d{2}AJE$', name):
        stem = name
    else:
        a = fiscal_anchor()
        stem = f"{str(a['fy'])[-2:]}AJE" if a else '00AJE'
    top = 0
    with get_db() as db:
        rows = db.execute(
            "SELECT DISTINCT t.reference FROM transactions t JOIN lines l ON l.transaction_id=t.id "
            "WHERE l.account_id=?", (journal_id,)).fetchall()
    for r in rows:
        mm = AJE_REF_RE.match((r['reference'] or '').strip())
        if mm and mm.group(1) == stem[:2]:
            top = max(top, int(mm.group(2)))
    return f"{stem}{top + 1:02d}"

def validate_aje(journal_id, ref, entry_date, description, rows):
    """Check one adjusting entry WITHOUT posting it.

    rows: [{'account': name, 'amount': cents}, ...] — blank rows ignored.
    Returns per-row errors plus the totals the screen renders. Errors block;
    the entry must balance, because an adjustment that does not balance is not
    an adjustment.
    """
    out = {'ok': False, 'rows': [], 'errors': [], 'debit_cents': 0, 'credit_cents': 0,
           'net_cents': 0, 'entry_count': 0, 'ref': (ref or '').strip().upper(),
           'description': (description or '').strip()}

    journal = get_account(journal_id)
    if not journal:
        out['errors'].append("Journal account not found — open the year's entries again.")
        return out
    if not is_aje_journal(journal_id):
        out['errors'].append(f"'{journal['name']}' is not a year journal on the AJE report.")
        return out

    if not out['ref']:
        out['errors'].append('Enter a reference (e.g. %s).' % next_aje_ref(journal_id))
    elif not AJE_REF_RE.match(out['ref']):
        out['errors'].append(f"'{out['ref']}' is not an AJE reference. Use the house format "
                             f"xxAJEyy — two-digit year, then the sequence, e.g. "
                             f"{next_aje_ref(journal_id)}.")

    if not entry_date:
        out['errors'].append('Enter the date the adjustment is posted at.')
    else:
        try:
            date.fromisoformat(entry_date)
        except ValueError:
            out['errors'].append(f"'{entry_date}' is not a date (use yyyy-mm-dd).")

    if not out['description']:
        out['errors'].append('Enter a description — it prints on every line of the entry.')
    elif len(out['description']) > AJE_DESC_MAX:
        out['errors'].append(f"The description is {len(out['description'])} characters. "
                             f"Keep it to {AJE_DESC_MAX} — it prints on every line of the entry.")

    for i, raw in enumerate(rows):
        name = (raw.get('account') or '').strip()
        amt = int(raw.get('amount') or 0)
        if not name and not amt:
            continue
        r = {'index': i, 'account': name, 'amount': amt, 'error': '', 'account_id': None}
        if not name:
            r['error'] = 'Amount with no account — which account is this leg?'
        elif not amt:
            r['error'] = 'Account with no amount — enter the debit or credit, or clear the line.'
        else:
            acct = get_account_by_name(name)
            if not acct:
                r['error'] = (f"'{name}' is not in the chart of accounts. Add it first, "
                              f"then come back — the entry keeps what you typed.")
            elif acct['account_type'] == 'total':
                r['error'] = (f"'{name}' is a total account — it accumulates other accounts and "
                              f"cannot be posted to. Post to the account underneath it.")
            elif acct['id'] == journal_id:
                r['error'] = (f"'{name}' is the journal itself — Grid posts that side for you. "
                              f"Enter only the accounts being adjusted.")
            elif is_aje_journal(acct['id']):
                r['error'] = f"'{name}' is another year's AJE journal, not an account to adjust."
            else:
                r['account_id'] = acct['id']
        out['rows'].append(r)

    live = [r for r in out['rows'] if not r['error']]
    out['entry_count'] = len(live)
    out['debit_cents'] = sum(r['amount'] for r in live if r['amount'] > 0)
    out['credit_cents'] = -sum(r['amount'] for r in live if r['amount'] < 0)
    out['net_cents'] = sum(r['amount'] for r in live)

    if any(r['error'] for r in out['rows']):
        out['errors'].append(f"{sum(1 for r in out['rows'] if r['error'])} line(s) need fixing "
                             f"before this entry can be posted.")
    elif not out['rows']:
        out['errors'].append('Nothing to post yet — enter the accounts being adjusted.')
    elif len(live) < 2:
        out['errors'].append('An adjusting entry needs at least two lines.')
    elif out['net_cents'] != 0:
        out['errors'].append(
            f"The entry is out of balance by {fmt_amount_plain(out['net_cents'])} — "
            f"debits {fmt_amount_plain(out['debit_cents'])}, "
            f"credits {fmt_amount_plain(out['credit_cents'])}.")
    out['ok'] = not out['errors']
    return out

def aje_error_text(v):
    """A failed AJE flattened into ONE actionable string, per-row reasons and all
    — the interfaces with no grid to paint into see only this."""
    parts = list(v['errors'])
    for r in v['rows']:
        if r['error']:
            parts.append(f"Line {r['index'] + 1} ({r['account'] or 'no account'}): {r['error']}")
    return ' '.join(parts)

def _aje_txn_ids(db, journal_id, ref):
    return [r['id'] for r in db.execute(
        "SELECT DISTINCT t.id FROM transactions t JOIN lines l ON l.transaction_id=t.id "
        "WHERE t.reference=? COLLATE NOCASE AND l.account_id=? ORDER BY t.id",
        ((ref or '').strip(), journal_id)).fetchall()]

def _delete_aje_db(db, journal_id, ref):
    """Remove every leg of one adjustment on an ALREADY-OPEN connection."""
    ids = _aje_txn_ids(db, journal_id, ref)
    legs = []
    for tid in ids:
        rec = db.execute("SELECT COUNT(*) FROM lines WHERE transaction_id=? AND reconciled=1",
                         (tid,)).fetchone()[0]
        if rec:
            raise ValueError(f"{ref} has a reconciled line — unreconcile it before changing the entry.")
        d = db.execute("SELECT date FROM transactions WHERE id=?", (tid,)).fetchone()['date']
        lock, words = effective_lock(db)
        if lock and d <= lock:
            raise ValueError(f"{ref} is dated {d}, on or before the {words}.")
        legs.append((tid, _txn_snapshot(db, tid)))
        db.execute("DELETE FROM lines WHERE transaction_id=?", (tid,))
        db.execute("DELETE FROM transactions WHERE id=?", (tid,))
    if legs:
        # ONE audit line per adjustment, its legs as the detail (one line per
        # leg would read as several deletions).
        span = f"#{ids[0]}-#{ids[-1]}" if len(ids) > 1 else f"#{ids[0]}"
        _audit(db, 'delete-aje', ids[0],
               summary=f"deleted adjusting entry {ref}: {len(legs)} leg{'s' if len(legs) != 1 else ''} "
                       f"as transactions {span}; was " + '; '.join(_snap_words(s) for _, s in legs),
               detail={'ref': ref, 'legs': [{'txn': t, 'before': s} for t, s in legs]})
    return len(ids)

def post_aje(journal_id, ref, entry_date, description, rows, replace_ref=None):
    """Post ONE adjusting entry as the house shape, atomically.

    Each leg becomes its own 2-line transaction — the account being adjusted, and
    the year journal on the other side — all sharing the reference, the date and
    the description. The journal nets to zero; the ledger and every report read
    it as ordinary postings, because that is what they are.

    replace_ref re-posts over an existing entry in ONE transaction (old legs
    deleted and new ones written together), so an edit never leaves the books
    holding half an adjustment.
    """
    v = validate_aje(journal_id, ref, entry_date, description, rows)
    if not v['ok']:
        raise ValueError(aje_error_text(v))

    ref = v['ref']
    desc = v['description']
    if not replace_ref:
        with get_db() as db:
            if _aje_txn_ids(db, journal_id, ref):
                raise ValueError(f"{ref} already exists in this journal. Edit that entry, or "
                                 f"use the next reference ({next_aje_ref(journal_id)}).")

    txns = [(entry_date, ref, desc,
             [(r['account_id'], r['amount'], desc), (journal_id, -r['amount'], desc)])
            for r in v['rows'] if not r['error']]

    with get_db() as db:
        replaced = _delete_aje_db(db, journal_id, replace_ref) if replace_ref else 0
        batch, ids = _post_batch_db(db, txns, prefix=AJE_PREFIX)
    v['batch'], v['txn_ids'], v['replaced'] = batch, ids, replaced
    return v

def aje_groups(journal_id):
    """Every adjustment in one journal, grouped the way an accountant reads them:
    one block per reference, each block carrying its legs."""
    groups, order = {}, []
    # A leg's cross-account by NAME → its row, so each leg can carry the full
    # account name and the client's own number, not just Grid's code.
    by_name = {(a['name'] or '').upper(): a for a in get_accounts()}
    for e in get_ledger(journal_id):
        ref = (e['reference'] or '').strip()
        key = ref or f"__{e['txn_id']}"
        if key not in groups:
            groups[key] = {'ref': ref, 'date': e['date'], 'description': e['description'],
                           'lines': [], 'debit_cents': 0, 'credit_cents': 0}
            order.append(key)
        g = groups[key]
        # The journal's own leg is C-normal, so get_ledger has already flipped it:
        # e['amount'] IS the debit/credit of the account being adjusted.
        xa = by_name.get((e['cross_accounts'] or '').strip().upper())
        g['lines'].append({'txn_id': e['txn_id'], 'line_id': e['line_id'],
                           'account': e['cross_accounts'], 'amount': e['amount'],
                           'reconciled': e['reconciled'],
                           # What a CLIENT can read comes first; Grid's own code
                           # is reference, and sits out on the right.
                           'account_id': xa['id'] if xa else None,
                           'account_desc': (xa['description'] or '') if xa else '',
                           'account_number': (xa['account_number'] or '') if xa else ''})
        if e['amount'] > 0: g['debit_cents'] += e['amount']
        else:               g['credit_cents'] -= e['amount']
        if e['date'] < g['date']:
            g['date'] = e['date']
    out = []
    for k in order:
        g = groups[k]
        g['balanced'] = g['debit_cents'] == g['credit_cents']
        out.append(g)
    return out

def aje_rows_from_ref(journal_id, ref):
    """Read one posted adjustment back into entry rows, so it can be edited
    instead of re-keyed."""
    for g in aje_groups(journal_id):
        if g['ref'].upper() == (ref or '').strip().upper():
            return {'ref': g['ref'], 'date': g['date'], 'description': g['description'],
                    'rows': [{'account': l['account'], 'amount': l['amount']} for l in g['lines']]}
    return None

def delete_aje(journal_id, ref):
    """Remove one adjustment entirely — all of its legs, or none of them."""
    with get_db() as db:
        n = _delete_aje_db(db, journal_id, ref)
    if not n:
        raise ValueError(f"No entry {ref} in this journal.")
    return n



def drop_empty_duplicate_reports():
    """v173: before v173 `new` made AJE and TRX twice — the second copy of each
    EMPTY. Two reports with one name: every lookup by name finds the first, so
    the second is dead weight that shows twice in every list. Drop a duplicate
    only when it holds NO lines; the one with lines (or else the oldest) stays.
    Two populated reports with one name are left alone — that is a human's call.
    Returns the names/ids dropped. Idempotent; runs from init_db."""
    dropped = []
    with get_db() as db:
        for (name,) in db.execute("SELECT name FROM reports GROUP BY name "
                                  "HAVING COUNT(*) > 1").fetchall():
            reps = db.execute(
                "SELECT r.id, (SELECT COUNT(*) FROM report_items i WHERE i.report_id=r.id) n "
                "FROM reports r WHERE r.name=? ORDER BY r.id", (name,)).fetchall()
            keep = next((r['id'] for r in reps if r['n']), reps[0]['id'])
            for r in reps:
                if r['id'] != keep and r['n'] == 0:
                    db.execute("DELETE FROM reports WHERE id=?", (r['id'],))
                    dropped.append(f"{name} #{r['id']}")
    return dropped

def ensure_trx_layout():
    """Force the TRX head into shape, on EVERY open, for every file however old.

    Idempotent, and it never touches the body: whatever the operator has added
    below line 3 keeps its order and simply sits after it. Runs from init_db, so
    web, CLI and MCP all converge on the identical layout."""
    with get_db() as db:
        trx = db.execute("SELECT * FROM reports WHERE name='TRX'").fetchone()
        if not trx:
            db.execute("INSERT INTO reports(name, description, sort_order) VALUES('TRX',?,40)",
                       (TRX_REPORT_DESC,))
            trx = db.execute("SELECT * FROM reports WHERE name='TRX'").fetchone()
        elif (trx['description'] or '') != TRX_REPORT_DESC:
            # One name for one thing. Older files carry titles like "Conversion &
            # workings" (which framed the whole report as conversion-only) or
            # "Transactions Journal" (which then contradicted the heading on line
            # 1). TRX is a system report with a fixed head, so Grid owns what it
            # is called — the operator owns everything below line 3.
            db.execute("UPDATE reports SET description=? WHERE id=?", (TRX_REPORT_DESC, trx['id']))

        # The two system accounts. TRX.OPEN used to appear only once a conversion
        # had been posted; it is part of the furniture now, so it always exists.
        for name, desc, bal in ((CONVERSION_ACCT, CONVERSION_DESC, 'C'),
                                (OPENING_RE_ACCT, OPENING_RE_DESC, 'C')):
            row = db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE", (name,)).fetchone()
            if not row:
                db.execute("INSERT INTO accounts(name, description, normal_balance, account_type, system) "
                           "VALUES(?,?,?,'posting',1)", (name, desc, bal))
            else:
                if (row['description'] or '') != desc or (row['system'] or 0) != 1:
                    db.execute("UPDATE accounts SET description=?, system=1 WHERE id=?", (desc, row['id']))
        conv = db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE", (CONVERSION_ACCT,)).fetchone()
        reob = db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE", (OPENING_RE_ACCT,)).fetchone()

        items = db.execute("SELECT * FROM report_items WHERE report_id=? ORDER BY position, id",
                           (trx['id'],)).fetchall()

        def pinned_row(kind):
            """The existing line for a pinned slot, if any — extras are pruned."""
            if kind == 'heading':
                hits = [i for i in items if i['item_type'] == 'label'
                        and (i['description'] or '').strip().lower() == TRX_HEADING.lower()]
            else:
                hits = [i for i in items if i['account_id'] == kind['id']]
            for extra in hits[1:]:
                db.execute("DELETE FROM report_items WHERE id=?", (extra['id'],))
            return hits[0] if hits else None

        # Track the head's ids as they are written. Deriving "pinned" from the
        # POSITION afterwards is wrong: an operator's own line may already be
        # sitting at 10 or 30, and it would be mistaken for part of the head and
        # left there — stranded on top of the line that belongs in that slot.
        pinned_ids = set()

        head = pinned_row('heading')
        if head:
            if (head['position'] != TRX_PINNED_POS['heading']
                    or (head['description'] or '') != TRX_HEADING
                    or (head['indent'] or 0) != 0):
                db.execute("UPDATE report_items SET position=?, description=?, indent=0 WHERE id=?",
                           (TRX_PINNED_POS['heading'], TRX_HEADING, head['id']))
            pinned_ids.add(head['id'])
        else:
            cur = db.execute("INSERT INTO report_items(report_id, position, item_type, description, indent) "
                             "VALUES(?,?,'label',?,0)", (trx['id'], TRX_PINNED_POS['heading'], TRX_HEADING))
            pinned_ids.add(cur.lastrowid)

        for acct, desc in ((conv, CONVERSION_DESC), (reob, OPENING_RE_DESC)):
            row = pinned_row(acct)
            pos = TRX_PINNED_POS[acct['name'].upper()]
            # RE.OB feeds retained earnings; TRX.OPEN totals to nothing — it nets
            # to zero when a conversion is complete, which is the whole point.
            tt = 'RE' if acct['name'].upper() == OPENING_RE_ACCT else ''
            if row:
                if (row['position'] != pos or (row['description'] or '') != desc
                        or (row['indent'] or 0) != 1 or (row['total_to_1'] or '') != tt):
                    db.execute("UPDATE report_items SET position=?, description=?, indent=1, total_to_1=? "
                               "WHERE id=?", (pos, desc, tt, row['id']))
                pinned_ids.add(row['id'])
            else:
                cur = db.execute("INSERT INTO report_items(report_id, position, item_type, account_id, "
                                 "indent, description, total_to_1) VALUES(?,?,'account',?,1,?,?)",
                                 (trx['id'], pos, acct['id'], desc, tt))
                pinned_ids.add(cur.lastrowid)

        # Everything else keeps its relative order and sits below the head.
        pos = TRX_BODY_START
        for it in db.execute("SELECT id, position FROM report_items WHERE report_id=? ORDER BY position, id",
                             (trx['id'],)).fetchall():
            if it['id'] in pinned_ids:
                continue
            if it['position'] != pos:
                db.execute("UPDATE report_items SET position=? WHERE id=?", (pos, it['id']))
            pos += 10

    # A one-time nudge about what the body is FOR. Seeded once and remembered, so
    # deleting it sticks (same rule as the engagement folders).
    if get_meta('trx_body_seeded', '') != '1':
        with get_db() as db:
            trx = db.execute("SELECT * FROM reports WHERE name='TRX'").fetchone()
            n = db.execute("SELECT COUNT(*) FROM report_items WHERE report_id=? AND position>=?",
                           (trx['id'], TRX_BODY_START)).fetchone()[0]
            if not n:
                db.execute("INSERT INTO report_items(report_id, position, item_type, description, indent) "
                           "VALUES(?,?,'separator','',0)", (trx['id'], TRX_BODY_START))
                db.execute("INSERT INTO report_items(report_id, position, item_type, description, indent) "
                           "VALUES(?,?,'label',?,0)",
                           (trx['id'], TRX_BODY_START + 10, TRX_BODY_LABEL))
        set_meta('trx_body_seeded', '1')


def trx_pinned_item_ids():
    """The TRX head — the lines that may not be moved, renamed or deleted.
    Identified by WHAT they are, never by where they sit."""
    with get_db() as db:
        trx = db.execute("SELECT id FROM reports WHERE name='TRX'").fetchone()
        if not trx:
            return set()
        out = {r['id'] for r in db.execute(
            "SELECT ri.id FROM report_items ri JOIN accounts a ON a.id = ri.account_id "
            "WHERE ri.report_id=? AND a.name IN (?,?) COLLATE NOCASE",
            (trx['id'], CONVERSION_ACCT, OPENING_RE_ACCT)).fetchall()}
        head = db.execute("SELECT id FROM report_items WHERE report_id=? AND item_type='label' "
                          "AND description=? ORDER BY position LIMIT 1",
                          (trx['id'], TRX_HEADING)).fetchone()
        if head:
            out.add(head['id'])
        return out


PINNED_MSG = ('That line is part of the fixed head of the Transactions Ledger — the heading, '
              'the opening conversion account and system opening retained earnings always sit '
              'at the top, in that order. Everything below it is yours to arrange.')


def check_trx_pinned(item_id):
    """Raise if this report item is part of the TRX head."""
    if item_id in trx_pinned_item_ids():
        raise ValueError(PINNED_MSG)


def validate_opening_rows(conversion_date, rows, expected_re_cents=None):
    """Check a conversion grid WITHOUT posting anything.

    rows: [{'account': name, 'description': text, 'amount': cents}, ...] — blank
    rows are ignored, so a 25-line grid with 6 entries is normal.

    Returns a dict the entry screen renders directly: per-row errors and
    warnings, the running totals, and the computed opening retained earnings.
    Errors block the post; warnings never do — they are the things that are
    usually wrong but legitimately might not be.
    """
    from datetime import date as _date
    out = {'ok': False, 'rows': [], 'errors': [], 'warnings': [],
           'debit_cents': 0, 'credit_cents': 0, 'net_cents': 0,
           're_line_cents': 0, 're_credit_cents': 0, 'entry_count': 0}

    if not conversion_date:
        out['errors'].append('Enter the conversion date — the balances are as at that date.')
    else:
        try:
            _date.fromisoformat(conversion_date)
        except ValueError:
            out['errors'].append(f"'{conversion_date}' is not a date (use yyyy-mm-dd).")
    lock, words = effective_lock()
    if conversion_date and lock and conversion_date <= lock:
        out['errors'].append(
            f"The conversion date ({conversion_date}) is on or before the {words}. "
            f"Move it back before posting opening balances.")

    # Which accounts report on the income statement — one scan, memoised for
    # this call, used only for the "that belongs inside opening RE" warning.
    _stmt_cache = {}
    def _stmt_of():
        if not _stmt_cache:
            _stmt_cache.update(statement_type_map() or {'': ''})
        return _stmt_cache

    seen = {}
    for i, raw in enumerate(rows):
        name = (raw.get('account') or '').strip()
        desc = (raw.get('description') or '').strip()
        amt  = int(raw.get('amount') or 0)
        if not name and not amt:
            continue                      # an untouched line on the grid
        r = {'index': i, 'account': name, 'description': desc, 'amount': amt,
             'error': '', 'warning': '', 'account_id': None}
        if not name:
            r['error'] = 'Amount with no account — which account is this balance?'
        elif not amt:
            r['error'] = 'Account with no amount — enter the balance, or clear the line.'
        else:
            acct = get_account_by_name(name)
            blocked = OPENING_BLOCKED.get(name.upper())
            if blocked:
                r['error'] = blocked
            elif not acct:
                r['error'] = (f"'{name}' is not in the chart of accounts. Add it first "
                              f"(+ Account), then come back — the grid keeps what you typed.")
            elif acct['account_type'] == 'total':
                r['error'] = (f"'{name}' is a total account — it accumulates other accounts "
                              f"and cannot be posted to. Enter the accounts underneath it.")
            elif (acct['computed'] if 'computed' in acct.keys() else ''):
                r['error'] = f"'{name}' is a computed display line, not a posting account."
            else:
                r['account_id'] = acct['id']
                r['account'] = acct['name']          # canonical case
                if not desc:
                    r['description'] = acct['description'] or OPENING_DESC
                if name.upper() in seen:
                    r['warning'] = (f"{acct['name']} is on line {seen[name.upper()] + 1} as well — "
                                    f"two balances for one account will be added together.")
                seen[name.upper()] = i
                # The sign nudge. Not an error: a bank account CAN be overdrawn
                # and a shareholder loan CAN swing the other way.
                if not r['warning']:
                    if acct['normal_balance'] == 'C' and amt > 0:
                        r['warning'] = (f"{acct['name']} normally carries a credit balance — "
                                        f"you entered a debit. Correct?")
                    elif acct['normal_balance'] == 'D' and amt < 0:
                        r['warning'] = (f"{acct['name']} normally carries a debit balance — "
                                        f"you entered a credit. Correct?")
        out['rows'].append(r)

    live = [r for r in out['rows'] if not r['error']]
    out['entry_count'] = len(live)
    out['debit_cents']  = sum(r['amount'] for r in live if r['amount'] > 0)
    out['credit_cents'] = -sum(r['amount'] for r in live if r['amount'] < 0)
    out['net_cents']    = sum(r['amount'] for r in live)
    # Retained earnings is the residual — the figure that makes the entry balance.
    # It is NEVER typed. Positive re_credit_cents = a credit balance = the normal
    # case; negative = an accumulated deficit.
    out['re_line_cents']   = -out['net_cents']
    out['re_credit_cents'] =  out['net_cents']

    # What the residual means depends on WHAT was entered, and the difference is
    # worth stating plainly:
    #   balance sheet only        → retained earnings brought forward
    #   full trial balance (+ IS) → retained earnings at the START of that year,
    #                               because the year's income is in the grid and
    #                               flows to closing RE through the IS chain
    stmt = _stmt_of()
    out['is_count'] = sum(1 for r in live if stmt.get(r['account']) == 'IS')
    if out['is_count']:
        out['re_note'] = (
            f"{out['is_count']} income-statement account(s) are included, so this is the whole "
            f"trial balance for that year — the figure above is retained earnings at the START "
            f"of it. The year's income flows through to closing retained earnings on its own. "
            f"(On a T2 that is line 3660, not 3600.)")
    else:
        out['re_note'] = ("Balance-sheet accounts only, so this is retained earnings brought "
                          "forward — the closing figure from the prior-year statements.")

    if any(r['error'] for r in out['rows']):
        out['errors'].append(f"{sum(1 for r in out['rows'] if r['error'])} line(s) need fixing "
                             f"before this can be posted.")
    if not live and not out['rows']:
        out['errors'].append('Nothing to post yet — enter the balances as at the conversion date.')
    # A check figure measured against the SURVIVING rows reads as "your balances
    # are wrong" when the real problem is a rejected line. Say the one true thing.
    if expected_re_cents is not None and live and not any(r['error'] for r in out['rows']):
        diff = out['re_credit_cents'] - int(expected_re_cents)
        if diff:
            out['errors'].append(
                f"Opening retained earnings comes to {fmt_amount_plain(out['re_credit_cents'])} but the "
                f"prior-year statements say {fmt_amount_plain(int(expected_re_cents))} — "
                f"a difference of {fmt_amount_plain(diff)}. Something in the balances above is wrong, "
                f"missing, or on the wrong side.")
    out['ok'] = not out['errors']
    return out


def opening_error_text(v):
    """Flatten a failed validation into ONE actionable string.

    The entry screen paints each row's reason beside the row, so a human sees
    exactly which line is wrong and why. CLI and MCP callers have no grid — they
    only ever see the exception text, and a bare "3 line(s) need fixing" leaves a
    headless agent with nothing to act on. So the per-row reasons travel with it.
    """
    parts = list(v['errors'])
    for r in v['rows']:
        if r['error']:
            parts.append(f"Line {r['index'] + 1} ({r['account'] or 'no account'}): {r['error']}")
    return ' '.join(parts)


def post_opening_balances(conversion_date, rows, expected_re_cents=None, replace=False):
    """Post a whole conversion as ONE atomic batch — the only supported way to
    put opening balances into a set of books.

    What lands: one 2-line entry per account against TRX.OPEN (same date, same
    reference OPEN, so the TRX ledger reads as a clean conversion list), then the
    computed residual as Cr RE.OB / Dr TRX.OPEN — which leaves TRX.OPEN at zero
    and feeds opening retained earnings up to the balance sheet the way the
    engine expects. Any row failing rolls the whole thing back.

    replace=True re-posts over an existing conversion in ONE transaction (the old
    one is deleted and the new one written together) — that is what the Edit path
    on the opening-balances screen uses.

    Returns the validation dict with 'batch', 'txn_ids' and 'replaced' added.
    """
    existing = opening_batch()
    if existing and not replace:
        raise ValueError(
            "Opening balances have already been posted for these books. Edit them, or "
            "delete the existing conversion and re-enter it — Grid does not layer a "
            "second set of openings on top of the first.")

    v = validate_opening_rows(conversion_date, rows, expected_re_cents)
    if not v['ok']:
        raise ValueError(opening_error_text(v))

    conv = ensure_conversion_account()
    re_ob = get_account_by_name(OPENING_RE_ACCT)
    if not re_ob:
        raise ValueError(
            f"{OPENING_RE_ACCT} (opening retained earnings) is missing from these books. "
            f"Close and reopen them — the chart repairs itself on open — then try again.")

    txns = []
    for r in v['rows']:
        if r['error']:
            continue
        txns.append((conversion_date, OPENING_REF, r['description'],
                     [(r['account_id'], r['amount'], r['description']),
                      (conv['id'], -r['amount'], r['description'])]))
    if v['re_line_cents']:
        desc = 'Opening retained earnings (b/f)'
        txns.append((conversion_date, OPENING_REF, desc,
                     [(re_ob['id'], v['re_line_cents'], desc),
                      (conv['id'], -v['re_line_cents'], desc)]))

    # Replacing is ONE transaction: the old conversion goes and the new one lands
    # together, or neither does. There is never a moment where the client has no
    # opening position because a repost failed halfway.
    with get_db() as db:
        replaced = _delete_batch_db(db, existing) if existing else 0
        batch, ids = _post_batch_db(db, txns, prefix=OPENING_PREFIX, avoid=existing)
    set_meta('openings_declined', '')       # they clearly weren't starting at zero
    v['batch'], v['txn_ids'], v['replaced'] = batch, ids, replaced
    return v


def opening_rows_from_batch():
    """Read a posted conversion back into grid rows, so the operator can EDIT it
    instead of re-keying 40 lines. The TRX.OPEN contra legs are dropped (Grid
    owns those) and so is the RE.OB line (retained earnings is recomputed from
    whatever the edited grid says — it is never carried forward as a number)."""
    batch = opening_batch()
    if not batch:
        return []
    skip = {CONVERSION_ACCT.upper(), OPENING_RE_ACCT.upper()}
    out = []
    with get_db() as db:
        for r in db.execute(
                "SELECT a.name, l.description, l.amount FROM lines l "
                "JOIN transactions t ON t.id = l.transaction_id "
                "JOIN accounts a ON a.id = l.account_id "
                "WHERE t.import_batch=? ORDER BY t.id, l.sort_order", (batch,)):
            if r['name'].upper() in skip:
                continue
            out.append({'account': r['name'], 'description': r['description'] or '',
                        'amount': r['amount']})
    return out


def _delete_batch_db(db, batch_id):
    """Delete a batch on an open connection, with the same refusals as
    delete_import_batch. Returns the number of transactions removed."""
    n = db.execute("SELECT COUNT(*) FROM transactions WHERE import_batch=?", (batch_id,)).fetchone()[0]
    if not n:
        raise ValueError(f"No transactions found for batch '{batch_id}'")
    rec = db.execute(
        "SELECT COUNT(*) FROM lines l JOIN transactions t ON t.id = l.transaction_id "
        f"WHERE t.import_batch=? AND {REC_SQL}", (batch_id,)).fetchone()[0]
    if rec:
        raise ValueError(f"{rec} line(s) in this conversion are reconciled — unreconcile them first.")
    lock, words = effective_lock(db)
    if lock:
        locked = db.execute("SELECT COUNT(*) FROM transactions WHERE import_batch=? AND date<=?",
                            (batch_id, lock)).fetchone()[0]
        if locked:
            raise ValueError(f"{locked} entry(s) in this conversion are on or before the "
                             f"{words}. Move it back first.")
    _audit_batch_delete(db, batch_id, n)
    db.execute("DELETE FROM lines WHERE transaction_id IN "
               "(SELECT id FROM transactions WHERE import_batch=?)", (batch_id,))
    db.execute("DELETE FROM transactions WHERE import_batch=?", (batch_id,))
    return n


def delete_opening_balances():
    """Delete the whole conversion — the redo half of delete-and-redo. Refuses
    for the same reasons any batch does (reconciled lines, locked dates)."""
    batch = opening_batch()
    if not batch:
        raise ValueError('No opening balances have been posted for these books.')
    return delete_import_batch(batch)


def decline_openings():
    """Brand-new client: no history, everything starts at zero. Remembered so
    the prompt stops asking."""
    set_meta('openings_declined', '1')


def is_opening_txn(txn_id, db=None):
    """Is this transaction part of the conversion? Drives the soft lock."""
    def _q(d):
        r = d.execute("SELECT import_batch FROM transactions WHERE id=?", (txn_id,)).fetchone()
        return bool(r and (r['import_batch'] or '').startswith(OPENING_PREFIX + '-'))
    if db is not None:
        return _q(db)
    with get_db() as d:
        return _q(d)


# The soft lock's message. Recognisable by its prefix so the browser can turn it
# into "are you sure?" rather than a dead end — the operator is allowed to edit
# opening balances, they just may not do it by accident.
OPENING_EDIT_WARNING = (
    'OPENING: This is an opening balance from the conversion. Changing it moves the '
    "client's opening position, and retained earnings moves with it.")


def get_transaction(txn_id):
    with get_db() as db:
        txn = db.execute("SELECT * FROM transactions WHERE id=?", (txn_id,)).fetchone()
        if not txn: return None, []
        lines = db.execute(
            "SELECT l.*, a.name as account_name, a.normal_balance, a.description as acct_desc "
            "FROM lines l JOIN accounts a ON l.account_id=a.id WHERE l.transaction_id=? ORDER BY l.sort_order",
            (txn_id,)).fetchall()
        return txn, lines

def update_transaction(txn_id, date_str, reference, description, lines, allow_opening=False):
    """Update a transaction. lines = [(acct_id, amount, desc), ...] or
    [(acct_id, amount, desc, reconciled, doc_on_file), ...] to preserve flags.

    allow_opening: opening balances are editable, but never by accident — the
    caller must have asked the operator first (see OPENING_EDIT_WARNING)."""
    total = sum(l[1] for l in lines)
    if total != 0:
        raise ValueError(f"Transaction does not balance: off by {total/100:.2f}")
    # v185: the new date gets the whole fence (it had the lock but not the
    # ceiling), and the CURRENT date must not be locked either: checking only
    # the new date let a locked entry be edited by moving it out of the period.
    err = date_fence_error(date_str)
    if err:
        raise ValueError(err)
    with get_db() as db:
        lock, words = effective_lock(db)
        cur = db.execute("SELECT date FROM transactions WHERE id=?", (txn_id,)).fetchone()
        if not cur:
            raise ValueError(f"Transaction {txn_id} not found.")
        if lock and cur['date'] <= lock:
            raise ValueError(f"Transaction {txn_id} ({cur['date']}) is in the locked period "
                             f"(on or before the {words}); it cannot be edited.")
        before = _txn_snapshot(db, txn_id)
        if not allow_opening and is_opening_txn(txn_id, db):
            raise ValueError(OPENING_EDIT_WARNING)
        # Reconciled lines are settled against an external statement — changing
        # them silently breaks the reconciliation (unreconcile first).
        rec = reconciled_count(txn_id, db)
        if rec:
            raise ValueError(f"Transaction has {rec} reconciled line(s) — "
                             "unreconcile them first (Reconcile screen or the ✓ flag on the ledger).")
        # Block posting to total accounts
        for line in lines:
            acct_id = line[0]
            acct = db.execute("SELECT name, account_type FROM accounts WHERE id=?",
                              (acct_id,)).fetchone()
            if acct and acct['account_type'] == 'total':
                raise ValueError(
                    f"Cannot post to '{acct['name']}' — it is a total account. "
                    "Post to a detail account instead.")
        db.execute("UPDATE transactions SET date=?, reference=?, description=? WHERE id=?",
            (date_str, reference, description, txn_id))
        db.execute("DELETE FROM lines WHERE transaction_id=?", (txn_id,))
        for i, line in enumerate(lines):
            acct_id, amount, desc = line[0], line[1], line[2]
            reconciled = line[3] if len(line) > 3 else 0
            doc_flag = line[4] if len(line) > 4 else 0
            db.execute("INSERT INTO lines(transaction_id, account_id, amount, description, reconciled, doc_on_file, sort_order) VALUES(?,?,?,?,?,?,?)",
                (txn_id, acct_id, amount, desc, reconciled, doc_flag, i))
        _audit_edit(db, txn_id, before)

def recode_transaction(txn_id, from_account, to_account, tax_code=''):
    """v172: change the account on ONE line of a posted transaction, in place.
    The transaction keeps its number, date and every other line — the bank
    line keeps its reconciliation tick, because it does not change. The lock
    and the conversion's soft lock are obeyed, a reconciled line is never the
    one recoded, and a total cannot be posted to.

    tax_code: the line's amount is GROSS and is split into net + tax, the way
    reclass does it (tax paid on a debit, tax collected on a credit). Refused
    when the transaction already has a line on that tax account: the tax was
    split once, and splitting it again would count it twice."""
    with get_db() as db:
        txn = db.execute("SELECT * FROM transactions WHERE id=?", (txn_id,)).fetchone()
        if not txn:
            raise ValueError(f"Transaction #{txn_id} not found.")
        lock, words = effective_lock(db)
        if lock and txn['date'] <= lock:
            raise ValueError(f"Transaction #{txn_id} is dated {txn['date']}, on or before "
                             f"the {words}.")
        before = _txn_snapshot(db, txn_id)
        if is_opening_txn(txn_id, db):
            raise ValueError(OPENING_EDIT_WARNING + ' Recode refuses it; change it on the '
                             'opening-balances screen.')
        src = db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE",
                         ((from_account or '').strip(),)).fetchone()
        if not src:
            raise ValueError(f"Account not found: '{from_account}'")
        dst = db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE",
                         ((to_account or '').strip(),)).fetchone()
        if not dst:
            raise ValueError(f"Account not found: '{to_account}'")
        if dst['account_type'] == 'total':
            raise ValueError(f"Cannot post to '{dst['name']}' — it is a total account.")
        if dst['id'] == src['id'] and not tax_code:
            raise ValueError("From and to are the same account — nothing to change.")
        hits = db.execute("SELECT l.* FROM lines l WHERE l.transaction_id=? AND l.account_id=?",
                          (txn_id, src['id'])).fetchall()
        if not hits:
            raise ValueError(f"Transaction #{txn_id} has no line on {src['name']}.")
        if len(hits) > 1:
            raise ValueError(f"Transaction #{txn_id} has {len(hits)} lines on {src['name']} — "
                             f"change it on the browser edit screen.")
        line = hits[0]
        if db.execute(f"SELECT 1 FROM lines l WHERE l.id=? AND {REC_SQL}",
                      (line['id'],)).fetchone():
            raise ValueError(f"The {src['name']} line is reconciled — it is settled against "
                             f"a statement. Reopen it first (reconcile {src['name']} reopen).")
        tax = None
        if tax_code:
            tc = db.execute("SELECT * FROM tax_codes WHERE id=? COLLATE NOCASE",
                            (tax_code.strip(),)).fetchone()
            if not tc:
                raise ValueError(f"Tax code not found: '{tax_code}'")
            sp = tax_split(line['amount'], tc, _tax_side_for_account(dst, line['amount']))
            if sp:
                tname = sp['tax_account']
                tacct = db.execute("SELECT * FROM accounts WHERE name=? COLLATE NOCASE",
                                   (tname,)).fetchone()
                if not tacct:
                    raise ValueError(f"Tax account '{tname}' not found.")
                if db.execute("SELECT 1 FROM lines WHERE transaction_id=? AND account_id=?",
                              (txn_id, tacct['id'])).fetchone():
                    raise ValueError(f"Transaction #{txn_id} already has a {tacct['name']} "
                                     f"line — the tax was split once. Recode without a tax code.")
                tax_cents = sp['tax']
                sign = 1 if line['amount'] > 0 else -1
                tax = (tacct, tax_cents * sign, line['amount'] - tax_cents * sign, tc['id'])
            elif dst['id'] == src['id']:
                raise ValueError(f"Tax code '{tc['id']}' has 0% rate and from/to are the same account — nothing to change.")
        if tax:
            db.execute("UPDATE lines SET account_id=?, amount=? WHERE id=?",
                       (dst['id'], tax[2], line['id']))
            db.execute("UPDATE lines SET sort_order=sort_order+1 WHERE transaction_id=? "
                       "AND sort_order>?", (txn_id, line['sort_order']))
            db.execute("INSERT INTO lines(transaction_id, account_id, amount, description, "
                       "reconciled, doc_on_file, sort_order) VALUES(?,?,?,?,0,?,?)",
                       (txn_id, tax[0]['id'], tax[1], line['description'] or '',
                        line['doc_on_file'], line['sort_order'] + 1))
        else:
            db.execute("UPDATE lines SET account_id=? WHERE id=?", (dst['id'], line['id']))
        _audit_edit(db, txn_id, before, 'recode')
    return {'txn_id': txn_id, 'date': txn['date'], 'from': src['name'], 'to': dst['name'],
            'amount_cents': line['amount'],
            'net_cents': tax[2] if tax else line['amount'],
            'tax_code': tax[3] if tax else '', 'tax_account': tax[0]['name'] if tax else '',
            'tax_cents': tax[1] if tax else 0}

def delete_transaction(txn_id, allow_opening=False):
    with get_db() as db:
        if not allow_opening and is_opening_txn(txn_id, db):
            raise ValueError(OPENING_EDIT_WARNING + ' To replace the whole conversion, '
                             'delete it from the opening-balances screen and re-enter it.')
        lock, words = effective_lock(db)
        if lock:
            txn = db.execute("SELECT date FROM transactions WHERE id=?", (txn_id,)).fetchone()
            if txn and txn['date'] <= lock:
                raise ValueError(f"Cannot delete: transaction date {txn['date']} is on or before the {words}.")
        rec = reconciled_count(txn_id, db)
        if rec:
            raise ValueError(f"Cannot delete: {rec} reconciled line(s) — unreconcile them first.")
        before = _txn_snapshot(db, txn_id)
        if before:
            _audit_delete(db, txn_id, before)
        db.execute("DELETE FROM transactions WHERE id=?", (txn_id,))

def bulk_delete_transactions(txn_ids, allow_opening=False):
    """Delete multiple transactions at once. Skips locked, reconciled, and
    conversion entries — a sweep selection must never take the client's opening
    position with it."""
    with get_db() as db:
        lock, _words = effective_lock(db)
        skipped = 0
        deleted = 0
        for tid in txn_ids:
            if not allow_opening and is_opening_txn(tid, db):
                skipped += 1
                continue
            if lock:
                txn = db.execute("SELECT date FROM transactions WHERE id=?", (tid,)).fetchone()
                if txn and txn['date'] <= lock:
                    skipped += 1
                    continue
            if reconciled_count(tid, db):
                skipped += 1
                continue
            before = _txn_snapshot(db, tid)
            if before:
                _audit_delete(db, tid, before)
            db.execute("DELETE FROM transactions WHERE id=?", (tid,))
            deleted += 1
        return deleted, skipped

def _rec_tag(tag):
    """Normalize a reconcile tag: blank/0 → plain 1, else the tag itself
    (the value groups items by statement or payment application)."""
    tag = str(tag).strip() if tag is not None else ''
    return tag if tag not in ('', '0', '1') else 1

def toggle_reconcile(line_id, tag=None):
    """Toggle a line open/closed. Closing stamps `tag` (statement date, payment
    ref) into the reconciled field; opening sets it back to 0."""
    with get_db() as db:
        row = db.execute("SELECT reconciled FROM lines WHERE id=?", (line_id,)).fetchone()
        new_val = 0 if row['reconciled'] else _rec_tag(tag)
        db.execute("UPDATE lines SET reconciled=? WHERE id=?", (new_val, line_id))
        return new_val

def reconciled_count(txn_id, db=None):
    """How many lines of this transaction are reconciled (tag or 1)."""
    sql = f"SELECT COUNT(*) FROM lines l WHERE l.transaction_id=? AND {REC_SQL}"
    if db is not None:
        return db.execute(sql, (txn_id,)).fetchone()[0]
    with get_db() as db2:
        return db2.execute(sql, (txn_id,)).fetchone()[0]

def toggle_doc_on_file(line_id):
    """Toggle doc_on_file for ALL lines in the same transaction."""
    with get_db() as db:
        row = db.execute("SELECT doc_on_file, transaction_id FROM lines WHERE id=?", (line_id,)).fetchone()
        new_val = 0 if row['doc_on_file'] else 1
        db.execute("UPDATE lines SET doc_on_file=? WHERE transaction_id=?", (new_val, row['transaction_id']))
        return new_val

def batch_reconcile(line_ids, value=1):
    """Set reconciled flag/tag on multiple lines at once (0 = reopen)."""
    value = 0 if str(value).strip() in ('', '0') else _rec_tag(value)
    with get_db() as db:
        for lid in line_ids:
            db.execute("UPDATE lines SET reconciled=? WHERE id=?", (value, lid))

def reconcile_lines(account_id, line_ids, tag='', reopen=False):
    """Mark lines on ONE account cleared against a statement (tag = the
    statement date or reference), or reopen them. Every id must be a
    line on that account — a stray id is refused, never silently skipped, and
    nothing is marked unless all of them are. Returns {count, value}."""
    ids = []
    for x in line_ids or []:
        try:
            ids.append(int(x))
        except (TypeError, ValueError):
            raise ValueError(f"'{x}' is not a line id.")
    if not ids:
        raise ValueError("No line ids given. List the uncleared lines first.")
    value = 0 if reopen else _rec_tag(tag)
    with get_db() as db:
        q = ','.join('?' * len(ids))
        found = {r['id'] for r in db.execute(
            f"SELECT id FROM lines WHERE account_id=? AND id IN ({q})", [account_id] + ids)}
        stray = [i for i in ids if i not in found]
        if stray:
            name = db.execute("SELECT name FROM accounts WHERE id=?", (account_id,)).fetchone()
            raise ValueError(f"Not lines on {name['name'] if name else account_id}: "
                             f"{', '.join(map(str, stray))}. Nothing marked.")
        for lid in ids:
            db.execute("UPDATE lines SET reconciled=? WHERE id=?", (value, lid))
    return {'count': len(ids), 'value': value}

def cleared_lines(account_id, date_from=None, date_to=None):
    """v173: the lines on an account that ARE marked reconciled — the other half
    of the uncleared list — each with its line id and its tag (the statement
    date it cleared on; '' for a plain tick with no statement). What
    `reconcile <account> reopen <ids>` takes."""
    with get_db() as db:
        rows = db.execute(f"""
            SELECT l.id AS line_id, t.id AS txn_id, t.date, t.description,
                   l.description AS line_desc, l.amount, l.reconciled
            FROM lines l JOIN transactions t ON t.id = l.transaction_id
            WHERE l.account_id=? AND {REC_SQL}
              AND (? IS NULL OR t.date >= ?) AND (? IS NULL OR t.date <= ?)
            ORDER BY t.date, l.id""",
            (account_id, date_from, date_from, date_to, date_to)).fetchall()
    out = []
    for r in rows:
        tag = r['reconciled']
        out.append({'line_id': r['line_id'], 'txn_id': r['txn_id'], 'date': r['date'],
                    'description': r['line_desc'] or r['description'] or '',
                    'amount': r['amount'],
                    'tag': '' if str(tag) in ('1', '1.0') else str(tag)})
    return out

def get_reconcile_summary(account_id):
    """Get reconciliation totals for an account."""
    with get_db() as db:
        acct = get_account(account_id)
        sign = 1 if acct['normal_balance'] == 'D' else -1
        # Total of all lines (= book balance)
        book = db.execute(
            "SELECT COALESCE(SUM(l.amount),0) FROM lines l JOIN transactions t ON l.transaction_id=t.id WHERE l.account_id=?",
            (account_id,)).fetchone()[0] * sign
        # Total of reconciled lines
        cleared = db.execute(
            f"SELECT COALESCE(SUM(l.amount),0) FROM lines l JOIN transactions t ON l.transaction_id=t.id WHERE l.account_id=? AND {REC_SQL}",
            (account_id,)).fetchone()[0] * sign
        return {'book_balance': book, 'cleared_balance': cleared, 'uncleared': book - cleared}

# ─── Pinned balances ──────────────────────────────────────────────
# A statement check-sum pin, done properly. Keying a bank ledger, you can pin
# the statement closing balance on its last row so any fat-fingered date that
# slides an entry in ahead of it shows up immediately as an off-balance pin.
#
# A pin is a sticky note on ONE line's running balance: the figure it should
# be, and a memo. It posts nothing. The running balance at that line is
# recomputed from the book every time it is asked for, so anything that
# disturbs the history up to that line (a back-dated entry, a changed amount,
# a deletion, a same-day entry slipped in ahead) turns the pin OFF. A real
# error gets found and the pin goes back to ok by itself; a legitimate edit
# gets the pin updated or removed. Anyone may do either: it is a bookkeeping
# aid, not a control (the bank rec is the control).
#
# Amounts are stored RAW (+Dr / -Cr) like every line, and compared with the
# RAW running balance, so the pin means the same thing at every door; the
# browser shows it in the account's display sign.
PIN_OK, PIN_OFF, PIN_GONE = 'ok', 'off', 'gone'

def _running_at_lines(db, account_id, line_ids):
    """The raw running balance at each of `line_ids` on the account, in ledger
    order (date, transaction, line order, line id), from the first entry ever.
    {line_id: cents}; a line not on the account is absent."""
    want = set(line_ids)
    out, run = {}, 0
    if not want:
        return out
    for r in db.execute("""SELECT l.id, l.amount FROM lines l
                           JOIN transactions t ON t.id = l.transaction_id
                           WHERE l.account_id=?
                           ORDER BY t.date, t.id, l.sort_order, l.id""", (account_id,)):
        run += r['amount']
        if r['id'] in want:
            out[r['id']] = run
    return out

def _pin_row(p, now):
    """One pin with its status. `now` = current raw running balance, or None
    when the line is gone (deleted, or moved off the account)."""
    if now is None:
        status, diff = PIN_GONE, None
    else:
        diff = now - p['amount']
        status = PIN_OK if diff == 0 else PIN_OFF
    return {'id': p['id'], 'account_id': p['account_id'],
            'account': p['account_name'] or '', 'line_id': p['line_id'],
            'date': p['date'] or '', 'description': p['description'] or '',
            'pinned': p['amount'], 'current': now, 'diff': diff,
            'status': status, 'memo': p['memo'] or '',
            'updated_at': p['updated_at'] or ''}

def get_pins(account_id=None, only_off=False):
    """Every pin (or one account's), with its status: 'ok' (ties), 'off' (the
    running balance moved; `diff` = current - pinned) or 'gone' (the pinned
    line was deleted or moved to another account). Ledger order. only_off keeps
    the ones needing attention: off AND gone."""
    with get_db() as db:
        sql = """SELECT p.*, a.name AS account_name FROM pins p
                 LEFT JOIN accounts a ON a.id = p.account_id"""
        params = []
        if account_id is not None:
            sql += " WHERE p.account_id=?"
            params.append(account_id)
        pins = db.execute(sql + " ORDER BY p.account_id, p.date, p.line_id", params).fetchall()
        by_acct = {}
        for p in pins:
            by_acct.setdefault(p['account_id'], []).append(p['line_id'])
        now = {}
        for aid, lids in by_acct.items():
            now.update({(aid, k): v for k, v in _running_at_lines(db, aid, lids).items()})
    out = [_pin_row(p, now.get((p['account_id'], p['line_id']))) for p in pins]
    if only_off:
        out = [p for p in out if p['status'] != PIN_OK]
    return out

def pin_balance(line_id, amount=None, memo=None):
    """Pin the running balance at a line. amount = the raw figure it should be
    (cents, +Dr/-Cr); None = take the running balance as it stands now (the
    snapshot). One pin per line: pinning a pinned line updates it. memo=None
    keeps an existing memo. Returns the pin with its status."""
    try:
        line_id = int(line_id)
    except (TypeError, ValueError):
        raise ValueError(f"'{line_id}' is not a line id.")
    if amount is not None and not isinstance(amount, int):
        raise ValueError("A pinned balance is a whole number of cents.")
    with get_db() as db:
        ln = db.execute("""SELECT l.id, l.account_id, l.description AS ld,
                                  t.date, t.description AS td
                           FROM lines l JOIN transactions t ON t.id = l.transaction_id
                           WHERE l.id=?""", (line_id,)).fetchone()
        if not ln:
            raise ValueError(f"No line {line_id}. List the ledger to see line ids.")
        if amount is None:
            amount = _running_at_lines(db, ln['account_id'], [line_id])[line_id]
        old = db.execute("SELECT memo FROM pins WHERE line_id=?", (line_id,)).fetchone()
        if memo is None:
            memo = old['memo'] if old else ''
        memo = str(memo).strip()
        desc = ln['ld'] or ln['td'] or ''
        if old:
            db.execute("""UPDATE pins SET account_id=?, amount=?, memo=?, date=?, description=?,
                          updated_at=datetime('now','localtime') WHERE line_id=?""",
                       (ln['account_id'], amount, memo, ln['date'], desc, line_id))
        else:
            db.execute("""INSERT INTO pins(account_id, line_id, amount, memo, date, description)
                          VALUES(?,?,?,?,?,?)""",
                       (ln['account_id'], line_id, amount, memo, ln['date'], desc))
        pid = db.execute("SELECT id FROM pins WHERE line_id=?", (line_id,)).fetchone()['id']
        acct_name = db.execute("SELECT name FROM accounts WHERE id=?", (ln['account_id'],)).fetchone()
        _audit(db, 'pin', summary=f"{'changed' if old else 'added'} pin #{pid} on {acct_name['name']} "
                                  f"{ln['date']} line {line_id}: {fmt_amount_plain(amount)}"
                                  + (f" ({memo})" if memo else ''),
               detail={'pin': pid, 'line': line_id, 'amount': amount, 'memo': memo})
    return next(p for p in get_pins(ln['account_id']) if p['id'] == pid)

def line_for(account_id, txn_id):
    """The one line a transaction has on an account: how the CLI names an entry
    (the ledger shows transaction numbers). 'L<n>' names line n directly.
    Refused when there is none, or more than one (a boomerang): then name the
    line, L<n>."""
    ref = str(txn_id).strip()
    by_line = ref[:1] in ('L', 'l')
    try:
        n = int(ref[1:] if by_line else ref)
    except (TypeError, ValueError):
        raise ValueError(f"'{ref}' is not a transaction number (or L<line id>).")
    with get_db() as db:
        col = 'id' if by_line else 'transaction_id'
        ids = [r['id'] for r in db.execute(
            f"SELECT id FROM lines WHERE {col}=? AND account_id=?", (n, account_id))]
        name = db.execute("SELECT name FROM accounts WHERE id=?", (account_id,)).fetchone()
    name = name['name'] if name else account_id
    if not ids:
        raise ValueError(f"Line {n} is not on {name}." if by_line
                         else f"Transaction {n} has no line on {name}.")
    if len(ids) > 1:
        raise ValueError(f"Transaction {n} has {len(ids)} lines on {name}; "
                         f"name one: {', '.join('L' + str(i) for i in ids)}.")
    return ids[0]

def unpin(pin_id=None, line_id=None):
    """Remove a pin, by its id or by the line it sits on. Returns True, or
    raises when there is no such pin."""
    with get_db() as db:
        col, val = ('id', pin_id) if pin_id is not None else ('line_id', line_id)
        p = db.execute(f"SELECT p.*, a.name FROM pins p LEFT JOIN accounts a ON a.id=p.account_id "
                       f"WHERE p.{col}=?", (val,)).fetchone()
        n = db.execute(f"DELETE FROM pins WHERE {col}=?", (val,)).rowcount
        if n:
            _audit(db, 'pin', summary=f"removed pin #{p['id']} on {p['name'] or '?'} {p['date']} "
                                      f"line {p['line_id']} ({fmt_amount_plain(p['amount'])})",
                   detail={'pin': p['id'], 'line': p['line_id']})
    if not n:
        raise ValueError(f"No pin {'#' + str(pin_id) if pin_id is not None else 'on line ' + str(line_id)}.")
    return True

def pins_off_through(as_of):
    """Pins dated on or before `as_of` that do not tie: what locking a period
    with a red pin in it should warn about. A warning, never a refusal."""
    return [p for p in get_pins(only_off=True) if p['date'] and p['date'] <= as_of]

def pins_off_warning(pins):
    """The one sentence every door prints when a lock covers red pins."""
    if not pins:
        return ''
    where = ', '.join(f"{p['account']} {p['date']}" for p in pins[:3])
    more = f' and {len(pins) - 3} more' if len(pins) > 3 else ''
    return (f"Warning: {len(pins)} pinned balance{'s' if len(pins) != 1 else ''} in the "
            f"locked period no longer tie{'s' if len(pins) == 1 else ''} ({where}{more}). "
            f"Locked anyway.")

def account_history(account_id):
    """Account history: per-month debits, credits, net and cumulative
    balance (display sign), gap months filled, oldest first. Also flags fiscal
    year-end months so the view can rule them off."""
    acct = get_account(account_id)
    sign = 1 if acct['normal_balance'] == 'D' else -1
    with get_db() as db:
        rows = db.execute("""
            SELECT substr(t.date,1,7) AS ym,
                   COALESCE(SUM(CASE WHEN l.amount > 0 THEN l.amount END),0) AS dr,
                   COALESCE(SUM(CASE WHEN l.amount < 0 THEN -l.amount END),0) AS cr
            FROM lines l JOIN transactions t ON l.transaction_id = t.id
            WHERE l.account_id = ?
            GROUP BY ym ORDER BY ym""", (account_id,)).fetchall()
    if not rows:
        return []
    by_ym = {r['ym']: (r['dr'], r['cr']) for r in rows}
    fye_mm = (get_meta('fiscal_year_end', '') or '-').split('-')[0]

    def next_ym(ym):
        y, m = int(ym[:4]), int(ym[5:7])
        return f"{y + (m == 12):04d}-{(m % 12) + 1:02d}"

    out, cum = [], 0
    ym, last = rows[0]['ym'], rows[-1]['ym']
    while ym <= last:
        dr, cr = by_ym.get(ym, (0, 0))
        net = (dr - cr) * sign
        cum += net
        out.append({'ym': ym, 'dr': dr, 'cr': cr, 'net': net, 'cum': cum,
                    'fye': ym[5:7] == fye_mm})
        ym = next_ym(ym)
    return out

# ─── Working papers (the weave: index ↔ client-folder documents) ────
# Grid NEVER stores documents. The client folder is the stack of paper; the
# workpapers table is the map: index ref → RELATIVE path inside the folder
# (relative is the fix for CaseWare's absolute-path fragility — archive or
# move the whole folder, links survive; works the same on Linux/Windows).

WP_DOC_EXTS = {'.pdf', '.xlsx', '.xls', '.docx', '.doc', '.csv', '.txt',
               '.jpg', '.jpeg', '.png', '.eml', '.msg', '.rtf'}

def client_dir():
    return os.path.dirname(os.path.abspath(DB_PATH)) if DB_PATH else ''

def wp_base():
    """The containment root for every workpaper link — the client folder with
    symlinks resolved, so it compares equal to the realpath of anything inside
    it (a books folder reached through a symlinked home must not read as an
    escape)."""
    b = client_dir()
    return os.path.realpath(b) if b else ''

def wp_resolve(rel_path):
    """Absolute path of a workpaper link, REFUSED if it escapes the client
    folder (containment is what makes serving/opening these safe)."""
    base = wp_base()
    if not base:
        raise ValueError("No books open")
    p = os.path.realpath(os.path.join(base, str(rel_path)))
    if not (p == base or p.startswith(base + os.sep)):
        raise ValueError(f"Path escapes the client folder: {rel_path}")
    return p

def wp_relativize(abs_path):
    """Turn an absolute path — what the OS file navigator hands back — into the
    client-folder-relative link we store. Refuses anything outside the client
    folder: links are relative BY DESIGN so the engagement can be moved,
    archived or synced whole (avoiding absolute-path fragility), and a file
    living elsewhere has no such link.
    Stored with forward slashes on every platform."""
    base = wp_base()
    if not base:
        raise ValueError("No books open")
    p = os.path.realpath(str(abs_path))
    if not p.startswith(base + os.sep):
        raise ValueError(
            "That file is outside the client folder, so there is no stable "
            "link to store.\n\n"
            f"Client folder:  {base}\n"
            f"You picked:     {p}\n\n"
            "Working-paper links are kept relative to the client folder so the "
            "whole engagement can be moved or archived without breaking. Copy "
            "the file into the client folder (a WPFdocs sub-folder is the usual "
            "spot) and browse to it there.")
    return os.path.relpath(p, base).replace(os.sep, '/')

# ─── The OS file navigator ──────────────────────────────────────────
# Browse pops the operating system's OWN file chooser (Explorer/Finder/GTK)
# on the machine running Grid, and gets back a real path. Always as a
# SUBPROCESS, never an in-process GUI toolkit: a dialog the operator leaves
# open must never wedge the Flask worker or fight it for a UI main loop.
# Same localhost/single-operator premise that lets Open call xdg-open.

FILE_DIALOG_TIMEOUT = 600      # 10 min, then the child is killed

# A chooser that cannot reach a display exits exactly like Cancel does
# (rc=1, nothing on stdout) — only stderr tells them apart, so we read it.
_NO_DISPLAY = ('cannot open display', 'unable to init server', 'no display',
               'failed to open display', 'could not open display',
               'cannot connect to wayland', 'no protocol specified')

def _file_dialog_cmds(start, title, directory=False):
    """Native file-chooser command lines for this platform, best first, with a
    tkinter subprocess as the portable last resort.

    directory=True picks a FOLDER instead of a file — how an operator points at
    an old client's books rather than hunting for the right file inside them."""
    import platform
    sysname = platform.system()
    if sysname == 'Windows':
        d = start.replace("'", "''")
        t = title.replace("'", "''")
        if directory:
            ps = ("Add-Type -AssemblyName System.Windows.Forms;"
                  "$d = New-Object System.Windows.Forms.FolderBrowserDialog;"
                  f"$d.Description = '{t}';"
                  f"$d.SelectedPath = '{d}';"
                  "if ($d.ShowDialog() -eq 'OK') { [Console]::Out.Write($d.SelectedPath) }")
        else:
            ps = ("Add-Type -AssemblyName System.Windows.Forms;"
                  "$d = New-Object System.Windows.Forms.OpenFileDialog;"
                  f"$d.Title = '{t}';"
                  f"$d.InitialDirectory = '{d}';"
                  "$d.Filter = 'Documents|*.pdf;*.xlsx;*.xls;*.docx;*.doc;*.csv;"
                  "*.txt;*.jpg;*.jpeg;*.png;*.eml;*.msg;*.rtf|All files (*.*)|*.*';"
                  "if ($d.ShowDialog() -eq 'OK') { [Console]::Out.Write($d.FileName) }")
        cmds = [['powershell', '-NoProfile', '-STA', '-Command', ps]]
    elif sysname == 'Darwin':
        loc = start.replace('\\', '\\\\').replace('"', '\\"')
        t = title.replace('\\', '\\\\').replace('"', '\\"')
        what = 'choose folder' if directory else 'choose file'
        cmds = [['osascript', '-e',
                 f'POSIX path of ({what} with prompt "{t}" '
                 f'default location POSIX file "{loc}")']]
    else:
        zen = ['--file-selection', f'--title={title}',
               '--filename=' + start.rstrip(os.sep) + os.sep]
        if directory:
            zen.append('--directory')
        kd = '--getexistingdirectory' if directory else '--getopenfilename'
        cmds = [['zenity'] + zen, ['qarma'] + zen,
                ['kdialog', '--title', title, kd, start]]
    cmds.append([sys.executable, '-c',
                 _TK_PICK_DIR if directory else _TK_PICK, title, start])
    return cmds


_TK_PICK_DIR = """
import sys
try:
    import tkinter
    from tkinter import filedialog
except Exception:
    sys.exit(2)
r = tkinter.Tk(); r.withdraw()
try: r.attributes('-topmost', True)
except Exception: pass
sys.stdout.write(filedialog.askdirectory(title=sys.argv[1],
                                         initialdir=sys.argv[2]) or '')
"""

_TK_PICK = """
import sys
try:
    import tkinter
    from tkinter import filedialog
except Exception:
    sys.exit(2)
r = tkinter.Tk(); r.withdraw()
try: r.attributes('-topmost', True)
except Exception: pass
sys.stdout.write(filedialog.askopenfilename(title=sys.argv[1],
                                            initialdir=sys.argv[2]) or '')
"""

def pick_file_dialog(start_dir=None, title='Select a document', directory=False):
    """Pop the OS file navigator and return the absolute path chosen, or ''
    if the operator cancelled. Raises if no chooser exists on this machine."""
    import subprocess
    start = start_dir or wp_base() or os.path.expanduser('~')
    if not os.path.isdir(start):
        start = os.path.expanduser('~')
    tried = []
    for cmd in _file_dialog_cmds(start, title, directory=directory):
        try:
            r = subprocess.run(cmd, capture_output=True, text=True,
                               timeout=FILE_DIALOG_TIMEOUT)
        except FileNotFoundError:
            continue                       # chooser not installed — try the next
        except subprocess.TimeoutExpired:
            raise RuntimeError("The file dialog sat open too long and was "
                               "closed. Click Browse again.")
        out = (r.stdout or '').strip()
        if out:
            return out.splitlines()[0].strip()
        err = (r.stderr or '').strip()
        if r.returncode in (0, 1) and not any(m in err.lower() for m in _NO_DISPLAY):
            return ''                      # Cancel
        tried.append(f"{os.path.basename(cmd[0])}: {err.splitlines()[-1][:90]}"
                     if err else f"{os.path.basename(cmd[0])}: rc={r.returncode}")
    detail = ('\n\nTried — ' + '; '.join(tried)) if tried else ''
    raise RuntimeError(
        "No file navigator could be opened on the machine running Grid. Type "
        "the path into the Link box instead (relative to the client folder), "
        "or install a file chooser — on Linux: sudo apt install zenity." + detail)

def wp_fy(fy=None):
    return str(fy or get_meta('fiscal_year', '') or '')

def ensure_engagement_folders():
    """Every file always has the 'Engagement File' root folder; a FRESH file
    also gets the three standard sections (Assets / Liabilities and Equity /
    Income Statement — user's standing order). User deletions of the three
    stick: they are only seeded when the root itself is created. Orphan papers
    are adopted into the root (error anticipation: no selection = root)."""
    with get_db() as db:
        root = db.execute("SELECT id FROM wp_folders WHERE parent_id IS NULL "
                          "AND name='Engagement File'").fetchone()
        if not root:
            cur = db.execute("INSERT INTO wp_folders(name, parent_id, sort) "
                             "VALUES('Engagement File', NULL, 0)")
            rid = cur.lastrowid
            for i, n in enumerate(('Assets', 'Liabilities and Equity', 'Income Statement'), 1):
                db.execute("INSERT INTO wp_folders(name, parent_id, sort) VALUES(?,?,?)",
                           (n, rid, i))
        else:
            rid = root['id']
        orphan = db.execute("SELECT 1 FROM workpapers WHERE folder_id IS NULL OR folder_id=0 "
                            "OR folder_id NOT IN (SELECT id FROM wp_folders) LIMIT 1").fetchone()
        if orphan:
            db.execute("UPDATE workpapers SET folder_id=? WHERE folder_id IS NULL OR folder_id=0 "
                       "OR folder_id NOT IN (SELECT id FROM wp_folders)", (rid,))
        return rid

def wp_root_id():
    with get_db() as db:
        r = db.execute("SELECT id FROM wp_folders WHERE parent_id IS NULL "
                       "AND name='Engagement File'").fetchone()
    return r['id'] if r else ensure_engagement_folders()

def list_wp_folders():
    with get_db() as db:
        return [dict(r) for r in db.execute(
            "SELECT * FROM wp_folders ORDER BY parent_id IS NOT NULL, parent_id, sort, name")]

def add_wp_folder(name, parent_id=None):
    name = str(name or '').strip()
    if not name:
        raise ValueError("Folder name required")
    parent = int(parent_id) if parent_id else wp_root_id()
    with get_db() as db:
        if not db.execute("SELECT 1 FROM wp_folders WHERE id=?", (parent,)).fetchone():
            parent = wp_root_id()
        cur = db.execute("INSERT INTO wp_folders(name, parent_id, sort) VALUES(?,?,99)",
                         (name, parent))
        return cur.lastrowid

def rename_wp_folder(folder_id, name):
    name = str(name or '').strip()
    if not name:
        raise ValueError("Folder name required")
    with get_db() as db:
        row = db.execute("SELECT parent_id FROM wp_folders WHERE id=?", (folder_id,)).fetchone()
        if not row:
            raise ValueError("Folder not found")
        if row['parent_id'] is None:
            raise ValueError("The Engagement File root cannot be renamed")
        db.execute("UPDATE wp_folders SET name=? WHERE id=?", (name, folder_id))

def delete_wp_folder(folder_id):
    """Analog rule: empty it first. Refuses the root, non-empty folders,
    and folders with subfolders."""
    with get_db() as db:
        row = db.execute("SELECT parent_id FROM wp_folders WHERE id=?", (folder_id,)).fetchone()
        if not row:
            raise ValueError("Folder not found")
        if row['parent_id'] is None:
            raise ValueError("The Engagement File root cannot be deleted")
        if db.execute("SELECT 1 FROM wp_folders WHERE parent_id=?", (folder_id,)).fetchone():
            raise ValueError("Folder has subfolders — remove them first")
        if db.execute("SELECT 1 FROM workpapers WHERE folder_id=?", (folder_id,)).fetchone():
            raise ValueError("Folder has working papers — move or remove them first")
        db.execute("DELETE FROM wp_folders WHERE id=?", (folder_id,))

def find_workpaper_by_ref(ref, fy=None):
    with get_db() as db:
        return db.execute("SELECT * FROM workpapers WHERE fy=? AND ref=? COLLATE NOCASE",
                          (wp_fy(fy), str(ref or '').strip())).fetchone()

def list_workpapers(fy=None):
    fy = wp_fy(fy)
    with get_db() as db:
        rows = db.execute("SELECT * FROM workpapers WHERE fy=? "
                          "ORDER BY ref COLLATE NOCASE", (fy,)).fetchall()
    out = []
    for r in rows:
        d = dict(r)
        d['file_exists'] = False
        if d['path']:
            try:
                d['file_exists'] = os.path.exists(wp_resolve(d['path']))
            except ValueError:
                pass
        out.append(d)
    return out

def workpaper_fys():
    with get_db() as db:
        return [r[0] for r in db.execute(
            "SELECT DISTINCT fy FROM workpapers ORDER BY fy DESC")]

def add_workpaper(ref, description='', path='', fy=None, folder_id=None):
    ref = str(ref or '').strip()
    if not ref:
        raise ValueError("Reference required (e.g. E-1, B-2.1)")
    path = str(path or '').strip()
    if path:
        wp_resolve(path)          # containment check up front
    fy = wp_fy(fy)
    fid = int(folder_id) if folder_id else wp_root_id()
    with get_db() as db:
        if not db.execute("SELECT 1 FROM wp_folders WHERE id=?", (fid,)).fetchone():
            fid = wp_root_id()    # no selection / dead folder → Engagement File root
        try:
            cur = db.execute(
                "INSERT INTO workpapers(fy, ref, description, path, folder_id) VALUES(?,?,?,?,?)",
                (fy, ref, str(description or '').strip(), path, fid))
            return cur.lastrowid
        except sqlite3.IntegrityError:
            raise ValueError(f"Reference {ref} already exists for FY{fy}")

def update_workpaper(wp_id, field, value):
    if field not in ('ref', 'description', 'path', 'to_print', 'prep_by', 'rev_by', 'folder_id'):
        raise ValueError(f"Field not editable: {field}")
    if field == 'path':
        value = str(value or '').strip()
        if value:
            wp_resolve(value)
    if field == 'to_print':
        value = 1 if str(value).strip().lower() in ('1', 'true', 'on') else 0
    if field == 'ref':
        value = str(value).strip()
        if not value:
            raise ValueError("Reference cannot be blank")
    with get_db() as db:
        if not db.execute("SELECT 1 FROM workpapers WHERE id=?", (wp_id,)).fetchone():
            raise ValueError("Working paper not found")
        try:
            db.execute(f"UPDATE workpapers SET {field}=? WHERE id=?", (value, wp_id))
        except sqlite3.IntegrityError:
            raise ValueError("That reference already exists for this year")

def delete_workpaper(wp_id):
    with get_db() as db:
        db.execute("DELETE FROM workpapers WHERE id=?", (wp_id,))

def get_workpaper(wp_id):
    with get_db() as db:
        return db.execute("SELECT * FROM workpapers WHERE id=?", (wp_id,)).fetchone()

def scan_client_docs(include_linked=False):
    """Document files in the client folder. Default: only those not linked by
    ANY workpaper (the unindexed pile). include_linked=True returns everything
    (the Browse picker). Skips backups/, book/lock files, hidden files."""
    base = wp_base()
    if not base or not os.path.isdir(base):
        return []
    linked = set()
    with get_db() as db:
        for r in db.execute("SELECT path FROM workpapers WHERE path != ''"):
            linked.add(os.path.normpath(r['path']).lower())
    out = []
    for root, dirs, files in os.walk(base):
        dirs[:] = [d for d in dirs if not d.startswith('.')
                   and d.lower() not in ('backups', '__pycache__')]
        for fn in files:
            if fn.startswith('.') or fn.startswith('$'):
                continue
            if os.path.splitext(fn)[1].lower() not in WP_DOC_EXTS:
                continue
            rel = os.path.relpath(os.path.join(root, fn), base).replace(os.sep, '/')
            if not include_linked and os.path.normpath(rel).lower() in linked:
                continue
            out.append(rel)
    return sorted(out)

def verify_workpapers(fy=None):
    """The old-school completeness discipline as one call: every statement mark
    has a paper, every paper has a present file, every doc file is indexed,
    every paper is prepared. (Sub-papers like E-1.1 need no statement mark —
    the check is marks ⊆ papers, not the reverse.)"""
    fy = wp_fy(fy)
    papers = list_workpapers(fy)
    refs = {p['ref'].strip().upper() for p in papers}
    with get_db() as db:
        marks = {r[0].strip().upper() for r in db.execute(
            "SELECT DISTINCT ref_mark FROM report_items WHERE ref_mark != ''")}
    return {
        'fy': fy,
        'marks_without_paper': sorted(marks - refs),
        'papers_without_file': sorted(p['ref'] for p in papers
                                      if not p['path'] or not p['file_exists']),
        'unindexed_files': scan_client_docs(),
        'unprepared': sorted(p['ref'] for p in papers if not p['prep_by']),
    }

# ─── Working-paper references & lead sheets ────────────────────────

def set_ref_mark(item_id, mark):
    """Set/clear the working-paper index mark on a report line (the red pencil)."""
    with get_db() as db:
        if not db.execute("SELECT 1 FROM report_items WHERE id=?", (item_id,)).fetchone():
            raise ValueError(f"Report line {item_id} not found")
        db.execute("UPDATE report_items SET ref_mark=? WHERE id=?",
                   (str(mark or '').strip(), item_id))

LEADSHEET_MAX = 3          # 'A', 'B-1', '20', '30' — an index mark, not a name

def set_leadsheet(account_name, code):
    """Assign an account to a lead sheet (blank clears). Deliberately dumb: any
    three characters the operator wants — a letter (A, B, V) or the old section
    numbers (20 revenue, 30 cost of sales). Upper-cased so 'a' and 'A' are the
    same sheet."""
    code = str(code or '').strip().upper()
    if len(code) > LEADSHEET_MAX:
        raise ValueError(f"Lead sheet code is at most {LEADSHEET_MAX} characters: {code!r}")
    with get_db() as db:
        acct = db.execute("SELECT id FROM accounts WHERE name=? COLLATE NOCASE",
                          (account_name,)).fetchone()
        if not acct:
            raise ValueError(f"Account not found: {account_name}")
        _set_account_fields(db, acct['id'], leadsheet=code)

def statement_type_map():
    """account name → 'BS' | 'IS' | '' by walking total-to chains to the
    statement reports. Decides whether a lead-sheet number is a closing balance
    (BS: perpetual) or period activity (IS: fiscal-year window)."""
    rpt_of, feeds = {}, {}
    with get_db() as db:
        for r in db.execute("""SELECT a.name an, rp.name rn,
                    ri.total_to_1 t1, ri.total_to_2 t2, ri.total_to_3 t3,
                    ri.total_to_4 t4, ri.total_to_5 t5, ri.total_to_6 t6
                FROM report_items ri
                JOIN accounts a ON a.id = ri.account_id
                JOIN reports rp ON rp.id = ri.report_id
                WHERE ri.account_id IS NOT NULL"""):
            if r['rn'] in ('BS', 'IS') or r['an'] not in rpt_of:
                rpt_of[r['an']] = r['rn']
            s = feeds.setdefault(r['an'], set())
            for k in ('t1', 't2', 't3', 't4', 't5', 't6'):
                if r[k]:
                    s.add(r[k])

    resolved = {}
    def resolve(name, seen):
        if name in resolved:
            return resolved[name]
        if rpt_of.get(name) in ('BS', 'IS'):
            return rpt_of[name]
        for t in feeds.get(name, ()):
            if t not in seen:
                r = resolve(t, seen | {t})
                if r:
                    return r
        return ''
    for n in rpt_of:
        resolved[n] = resolve(n, {n})
    return resolved

def leadsheet_index():
    """All lead-sheet codes with account counts (for the index page)."""
    with get_db() as db:
        return db.execute(
            "SELECT leadsheet AS code, COUNT(*) AS n FROM accounts "
            "WHERE leadsheet != '' GROUP BY leadsheet ORDER BY leadsheet").fetchall()

def leadsheet_data(code):
    """One lead sheet: its accounts with CY / PY / $chg / %chg (display sign),
    BS accounts as closing balances, IS accounts as fiscal-year activity."""
    anchor = fiscal_anchor()
    stypes = statement_type_map()
    with get_db() as db:
        accts = db.execute(
            "SELECT * FROM accounts WHERE leadsheet=? COLLATE NOCASE "
            "AND account_type != 'total' ORDER BY name", (code,)).fetchall()
    rows = []
    for a in accts:
        sign = 1 if a['normal_balance'] == 'D' else -1
        st = stypes.get(a['name'], '') or 'BS'
        if anchor and st == 'IS':
            cy = get_account_balance(a['id'], anchor['cy_start'], anchor['cy_end'])
            py = get_account_balance(a['id'], anchor['py_start'], anchor['py_end'])
        elif anchor:
            cy = get_account_balance(a['id'], None, anchor['cy_end'])
            py = get_account_balance(a['id'], None, anchor['py_end'])
        else:
            cy, py = get_account_balance(a['id']), 0
        cy, py = cy * sign, py * sign
        chg = cy - py
        rows.append({'id': a['id'], 'name': a['name'], 'description': a['description'],
                     'type': st, 'cy': cy, 'py': py, 'chg': chg,
                     'pct': (chg / py * 100) if py else None})
    tcy = sum(r['cy'] for r in rows)
    tpy = sum(r['py'] for r in rows)
    return {'code': code, 'rows': rows, 'cy': tcy, 'py': tpy, 'chg': tcy - tpy,
            'pct': ((tcy - tpy) / tpy * 100) if tpy else None, 'anchor': anchor}

def chart_classification():
    """v180 — every posting account with its two classifications side by side
    (lead-sheet letter + GIFI code): the Chart screen, where both are assigned
    together so each checks the other. An account the statements never show
    (a subledger customer, an orphan) is listed too — no screen may be the
    only way to reach a code.

    Grouped by the first report each account appears on (report order, then
    line order), then the accounts no report places. 'balance' is raw cents
    the way the account's statement shows it: a balance-sheet account at the
    working year-end, an income-statement account for the working year (the
    lead-sheet rule). 'need' is check_books' 'GIFI coded' rule exactly: money
    in it in any year, no code, not suspense; 'bad' is a code the T2 cannot
    use."""
    anchor = fiscal_anchor()
    stypes = statement_type_map()
    susp = {a['name'] for a in suspense_accounts()}
    if anchor:
        at_ye = get_all_account_balances(None, anchor['cy_end'])
        in_fy = get_all_account_balances(anchor['cy_start'], anchor['cy_end'])
    else:
        at_ye = in_fy = get_all_account_balances()
    ever = get_all_account_balances()
    with get_db() as db:
        accts = db.execute(
            "SELECT * FROM accounts WHERE account_type != 'total' "
            "AND COALESCE(computed, '') = '' ORDER BY name").fetchall()
        placed = db.execute(
            "SELECT ri.account_id, rp.id rid, rp.name rn, rp.description rd "
            "FROM report_items ri JOIN reports rp ON rp.id = ri.report_id "
            "WHERE ri.account_id IS NOT NULL "
            "ORDER BY rp.sort_order, rp.id, ri.position").fetchall()
    sections, home = {}, {}
    for p in placed:
        sections.setdefault(p['rid'], {'title': p['rd'] or p['rn'], 'report': p['rn'],
                                       'report_id': p['rid'], 'rows': []})
        home.setdefault(p['account_id'], (p['rid'], len(home)))
    loose = {'title': 'Not on any report', 'report': '', 'report_id': None, 'rows': []}
    for a in sorted(accts, key=lambda a: home.get(a['id'], (0, 0))[1]):
        code, alt = a['gifi_code'] or '', a['gifi_code_else'] or ''
        st = stypes.get(a['name'], '')
        bal = (in_fy if st == 'IS' else at_ye).get(a['id'], 0)
        money = bool(ever.get(a['id'], 0))
        row = {'id': a['id'], 'name': a['name'], 'description': a['description'] or '',
               'type': st, 'balance': bal, 'leadsheet': a['leadsheet'] or '',
               'gifi_code': code, 'gifi_code_else': alt,
               'gifi_title': GIFI_CODES.get(code, '') if code else '',
               'gifi_else_title': GIFI_CODES.get(alt, '') if alt else '',
               'money': money, 'suspense': a['name'] in susp,
               'need': money and not code and a['name'] not in susp,
               'bad': bool(code) and (code not in GIFI_CODES or code in _gifi.TOTALS)}
        (sections[home[a['id']][0]] if a['id'] in home else loose)['rows'].append(row)
    out = [s for s in sections.values() if s['rows']] + ([loose] if loose['rows'] else [])
    rows = [r for s in out for r in s['rows']]
    return {'sections': out, 'anchor': anchor, 'accounts': len(rows),
            'need': sum(r['need'] for r in rows), 'bad': sum(r['bad'] for r in rows),
            'uncoded': sum(not r['gifi_code'] for r in rows),
            'no_leadsheet': sum(not r['leadsheet'] for r in rows)}

def normalize_csv(rows_raw):
    """THE CSV pre-processor for the CLI and MCP import paths (one copy — the
    interfaces used to carry diverging duplicates). Detects the header by
    CONTENT (row 0's date cell isn't a date ⇒ header), repairs rows with extra
    fields from unquoted commas, normalizes >4-column bank exports to
    [date, description, amount] — and nets separate Debit/Credit columns into
    ONE SIGNED amount (a credit is not just 'the other column').

    Returns (has_header, data_rows, repairs)."""
    if not rows_raw:
        return False, [], []
    first_row = rows_raw[0]
    header = [str(h).strip().lower() for h in first_row]
    has_header, sniff_date, sniff_desc, sniff_amt = sniff_csv_columns(rows_raw)
    start = 1 if has_header else 0
    data_rows = [list(r) for r in rows_raw[start:]]
    expected = len(first_row)
    repairs = []

    if expected > 4:
        # ── Multi-column bank export → 3 columns ──
        date_col, amt_cols, desc_cols = None, [], []
        dr_col = cr_col = None
        if has_header:
            for i, h in enumerate(header):
                if 'date' in h and date_col is None:
                    date_col = i
                elif '$' in h or h in ('amount', 'debit', 'credit'):
                    amt_cols.append(i)
                    if h == 'debit': dr_col = i
                    elif h == 'credit': cr_col = i
                elif any(kw in h for kw in ['description', 'desc', 'memo',
                                            'payee', 'detail', 'narrative']):
                    desc_cols.append(i)
        if date_col is None or not amt_cols:
            # No usable header names — fall back to content-sniffed columns
            if sniff_date < 0 or sniff_amt < 0:
                return has_header, data_rows, repairs
            date_col, amt_cols = sniff_date, [sniff_amt]
            desc_cols = [sniff_desc] if sniff_desc >= 0 else []
            dr_col = cr_col = None

        def _amount(vals_by_col):
            if dr_col is not None and cr_col is not None:
                try:
                    dr = parse_amount(vals_by_col.get(dr_col, '') or '0')
                    cr = parse_amount(vals_by_col.get(cr_col, '') or '0')
                    return f"{(dr - cr) / 100:.2f}"
                except ValueError:
                    pass   # unparseable → fall through; downstream flags the row
            for c in amt_cols:
                v = str(vals_by_col.get(c, '') or '').strip()
                if v:
                    return v
            return ''

        normalized = []
        for idx, row in enumerate(data_rows):
            n = len(row)
            row_num = idx + start + 1
            date_val = str(row[date_col]).strip() if date_col < n else ''
            if n > expected:
                # Repair: unquoted commas split the description; amounts sit at
                # the row's END in amt_cols order.
                extra = n - expected
                amt_start = n - len(amt_cols)
                vals = {amt_cols[k]: row[amt_start + k] for k in range(len(amt_cols))
                        if amt_start + k < n}
                desc_parts = [str(row[i]).strip() for i in range(date_col + 1, amt_start)
                              if str(row[i]).strip()]
                desc_joined = ': '.join(desc_parts)
                repairs.append((row_num, extra, desc_joined[:50]))
            else:
                vals = {c: row[c] for c in amt_cols if c < n}
                desc_parts = [str(row[c]).strip() for c in desc_cols
                              if c < n and str(row[c]).strip()]
                desc_joined = ': '.join(desc_parts)
            normalized.append([date_val, desc_joined, _amount(vals)])
        return has_header, normalized, repairs

    # ── 3-4 column Grid format: repair rows with extra fields ──
    for i, row in enumerate(data_rows):
        if len(row) > expected:
            row_num = i + start + 1
            extra = len(row) - expected
            amt_count = expected - 2
            date_val = row[0]
            desc_fields = row[1: len(row) - amt_count]
            amt_fields = row[len(row) - amt_count:]
            merged = ', '.join(str(f).strip() for f in desc_fields)
            data_rows[i] = [date_val, merged] + amt_fields
            repairs.append((row_num, extra, merged[:50]))
    return has_header, data_rows, repairs

def bump_next_ref(account_id):
    """Increment [Next Ref#] after a successful auto-numbered post. Manual
    references never bump the counter."""
    with get_db() as db:
        db.execute("UPDATE accounts SET next_ref = next_ref + 1 WHERE id=? AND next_ref > 0",
                   (account_id,))

def set_account_next_ref(account_id, value):
    with get_db() as db:
        db.execute("UPDATE accounts SET next_ref=? WHERE id=?", (max(0, int(value)), account_id))

# ─── Ledger ───────────────────────────────────────────────────────
def get_ledger(account_id, date_from=None, date_to=None, opening_balance=0):
    with get_db() as db:
        sql = """
            WITH txn_counts AS (
                SELECT transaction_id, COUNT(*) as line_count
                FROM lines
                WHERE transaction_id IN (SELECT transaction_id FROM lines WHERE account_id = ?)
                GROUP BY transaction_id
            )
            SELECT t.id as txn_id, t.date, t.reference, t.description as txn_desc,
                   l.amount, l.description as line_desc, l.id as line_id, l.reconciled,
                   l.doc_on_file,
                   GROUP_CONCAT(DISTINCT a2.name) as cross_accounts,
                   tc.line_count
            FROM lines l
            JOIN transactions t ON l.transaction_id = t.id
            JOIN txn_counts tc ON tc.transaction_id = t.id
            LEFT JOIN lines l2 ON l2.transaction_id = t.id AND l2.account_id != ?
            LEFT JOIN accounts a2 ON l2.account_id = a2.id
            WHERE l.account_id = ?"""
        params = [account_id, account_id, account_id]   # CTE subquery, l2 != filter, WHERE l.account_id
        if date_from: sql += " AND t.date >= ?"; params.append(date_from)
        if date_to: sql += " AND t.date <= ?"; params.append(date_to)
        sql += " GROUP BY l.id ORDER BY t.date, t.id, l.sort_order, l.id"
        rows = db.execute(sql, params).fetchall()
        acct = get_account(account_id)
        sign = 1 if acct['normal_balance'] == 'D' else -1
        result, balance = [], opening_balance
        for row in rows:
            display_amount = row['amount'] * sign  # Flip for credit-normal accounts
            balance += display_amount
            result.append({
                'txn_id': row['txn_id'], 'line_id': row['line_id'],
                'date': row['date'], 'reference': row['reference'],
                'description': row['line_desc'] or row['txn_desc'],
                'amount': display_amount, 'raw_amount': row['amount'],
                'cross_accounts': row['cross_accounts'] or '',
                'running_balance': balance, 'reconciled': row['reconciled'],
                'doc_on_file': row['doc_on_file'],
                'line_count': row['line_count']})
        return result

# ─── Balance Computation ──────────────────────────────────────────
def get_account_balance(account_id, date_from=None, date_to=None):
    """Raw sum of lines (D positive, C negative) in date range."""
    with get_db() as db:
        if not date_from and not date_to:
            # No date filter — skip the JOIN to transactions (much faster on large files)
            return db.execute(
                "SELECT COALESCE(SUM(amount),0) as total FROM lines WHERE account_id=?",
                (account_id,)).fetchone()['total']
        sql = "SELECT COALESCE(SUM(l.amount),0) as total FROM lines l JOIN transactions t ON l.transaction_id=t.id WHERE l.account_id=?"
        params = [account_id]
        if date_from: sql += " AND t.date >= ?"; params.append(date_from)
        if date_to: sql += " AND t.date <= ?"; params.append(date_to)
        return db.execute(sql, params).fetchone()['total']

# ─── Flows: one side of the account, not the net ───────────────────
# Debits and credits ARE the flows: the DEBIT side of AR is
# sales by customer; the CREDIT side of AP is purchases by supplier; the debit
# side of inventory is purchases and the credit side is COGS. Netting throws
# all of that away, which is why a net-only report cannot answer the questions
# people actually ask of a sub-ledger.
FLOW_DEBIT, FLOW_CREDIT = 'D', 'C'

# A boomerang (an item and its cross-item on the SAME account — how a partial
# payment leaves the invoice remainder open, ai.txt "BOOMERANG") nets to zero on
# the account and is NOT a flow. It is excluded from the debit and credit views
# so counting it never inflates both sides by the same invented amount.
# Detected structurally: within ONE transaction, the same account carrying both signs.
_NOT_A_BOOMERANG = ("""
        AND NOT EXISTS (SELECT 1 FROM lines x
                        WHERE x.transaction_id = l.transaction_id
                          AND x.account_id = l.account_id
                          AND (x.amount > 0) <> (l.amount > 0))""")


def get_all_account_balances(date_from=None, date_to=None, side=None):
    """Bulk fetch: raw balance for ALL accounts in one query. Returns {account_id: balance}.

    side=None  the net balance (what a statement column shows)
    side='D'   debits only  — the flow IN, boomerangs excluded
    side='C'   credits only — the flow OUT, boomerangs excluded (stays negative;
               the caller's normal-balance sign flip presents it)"""
    if side not in (None, FLOW_DEBIT, FLOW_CREDIT):
        raise ValueError(f"side must be None, 'D' or 'C' — got {side!r}")
    whole_book = not date_from and not date_to and not side
    # A statement column is "as at" a date — no floor. Expressed as `t.date <= ?`
    # alone, SQLite plans it as a scan of every LINE with a primary-key probe
    # into transactions for each one: 1.9M random lookups. Given a lower bound
    # it uses idx_txn_date as a range instead. Measured on a 973k-row book:
    # 3.57s -> 1.07s. '' is the safe floor — every string sorts at or above it,
    # so the result set cannot change (verified identical).
    if date_to and not date_from:
        date_from = ''
    # Cached against the BALANCE generation (trigger-maintained, v155):
    # recomputed the moment money moves, free until then — and a layout edit
    # (move a line, save columns, ref-mark) no longer discards it. Covers the
    # dated statement columns too, which is what made opening a balance sheet
    # cost seconds every single time.
    key = (date_from or '', date_to or '', side or '')
    bal_gen, _chain = _data_gens()
    if _balances_cache.get('gen') != bal_gen or _balances_cache.get('path') != DB_PATH:
        _balances_cache.clear()
        _balances_cache.update({'gen': bal_gen, 'path': DB_PATH, 'by_args': {}})
    hit = _balances_cache['by_args'].get(key)
    if hit is not None:
        return dict(hit)
    with get_db() as db:
        if whole_book:
            # No date filter — skip the JOIN to transactions (12x faster on large files)
            sql = "SELECT account_id, COALESCE(SUM(amount),0) as total FROM lines GROUP BY account_id"
            rows = db.execute(sql).fetchall()
        else:
            sql = ("SELECT l.account_id, COALESCE(SUM(l.amount),0) as total "
                   "FROM lines l JOIN transactions t ON l.transaction_id=t.id WHERE 1=1")
            params = []
            # `is not None`, not truthiness: '' is a deliberate floor (see above)
            # and it is falsy, so testing truth silently dropped the predicate
            # that makes SQLite choose the range plan.
            if date_from is not None: sql += " AND t.date >= ?"; params.append(date_from)
            if date_to: sql += " AND t.date <= ?"; params.append(date_to)
            if side:
                sql += " AND l.amount > 0" if side == FLOW_DEBIT else " AND l.amount < 0"
                sql += _NOT_A_BOOMERANG
            sql += " GROUP BY l.account_id"
            rows = db.execute(sql, params).fetchall()
        out = {r['account_id']: r['total'] for r in rows}
    # Bounded: a report with many columns must not grow this without limit.
    if len(_balances_cache['by_args']) < BALANCE_CACHE_MAX:
        _balances_cache['by_args'][key] = dict(out)   # a copy — callers must not edit it
    return out


def proof_cents():
    """The PROOF line: every line amount in the book, added up. Zero, always.

    Derived from the cached whole-book balances rather than its own
    `SELECT SUM(amount) FROM lines`, so the header costs ONE scan of the book
    per write instead of two per page render."""
    return sum(get_all_account_balances().values())


def get_all_report_items():
    """Get all report items across ALL reports. Used for building the global total-to chain."""
    with get_db() as db:
        return db.execute(
            "SELECT ri.*, a.name as acct_name, a.description as acct_desc, "
            "a.normal_balance, a.account_type, a.account_number, a.computed "
            "FROM report_items ri LEFT JOIN accounts a ON ri.account_id = a.id "
            "ORDER BY ri.report_id, ri.position").fetchall()

def compute_report_column(report_id, date_from=None, date_to=None,
                          _display_items=None, _all_items=None, side=None):
    """
    Compute one analysis column for a report.
    The total-to chain is GLOBAL across all reports (BS, IS, TRX all cross-talk).
    Uses raw DB balances for accumulation, applies display sign at the end.
    Each account is processed ONCE (first occurrence with total-to wins) to avoid
    double-counting when the same account appears on multiple reports.
    """
    display_items = _display_items or get_report_items(report_id)
    all_items = _all_items or get_all_report_items()
    tt_fields = ['total_to_1','total_to_2','total_to_3','total_to_4','total_to_5','total_to_6']

    # Step 1: Get RAW balances for all posting accounts in ONE query.
    # side='D'/'C' makes this a FLOWS column — one side of each account instead
    # of the net. The total-to arithmetic below is untouched: a flow ripples up
    # the chain exactly as a net balance does, so "sales by customer" totals to
    # the same controlling account its net would.
    bulk_bal = get_all_account_balances(date_from, date_to, side=side)
    raw_bal = {}
    seen = set()
    for it in all_items:
        if it['account_id'] and it['account_type'] == 'posting' and it['acct_name'] not in seen:
            seen.add(it['acct_name'])
            raw_bal[it['acct_name']] = bulk_bal.get(it['account_id'], 0)

    # Step 2: Deduplicate items by account name.
    # For each account name, we only process it ONCE for total-to purposes.
    # If the same account appears on multiple reports with different total-to's,
    # merge all total-to targets from all occurrences.
    # For items without an account name (labels, separators), skip.
    acct_tt = {}  # name -> set of (field, target) pairs
    acct_meta = {}  # name -> first item's metadata
    keys0 = all_items[0].keys() if all_items else ()
    for it in all_items:
        name = it['acct_name']
        if not name:
            continue
        # A COMPUTED line (Opening/Closing RE) is PRESENTATION. Its value is read
        # off another account as at a date; it owns no postings and it must never
        # feed the chain. Enforced here, structurally, rather than relying on
        # every migration to have blanked its total-to: a legacy file whose
        # RE.OPEN still pointed at RE went on double-counting the opening balance
        # right through the repair, because the repair only knew how to unhook
        # the one target it expected.
        if ('computed' in keys0) and (it['computed'] or ''):
            continue
        if name not in acct_meta:
            acct_meta[name] = it
        # Collect all total-to targets from all occurrences
        if name not in acct_tt:
            acct_tt[name] = set()
        for ttf in tt_fields:
            target = it[ttf]
            if target:
                acct_tt[name].add(target)

    # Step 3: Multi-pass accumulation until stable.
    # An account's value = its own raw balance (if posting) + anything accumulated into it.
    # This handles posting accounts that are also accumulation targets
    # (e.g., AR receives from AR.ALL sub-ledger but also has its own postings).
    accumulated = {}
    
    for _pass in range(100):  # iterate to convergence; cap guards a cyclic total_to misconfig
        prev = dict(accumulated)
        accumulated = {}
        
        for name, targets in acct_tt.items():
            if not targets:
                continue
            # Value = own raw balance + anything accumulated into this account
            own_raw = raw_bal.get(name, 0)
            acc_into = prev.get(name, 0)
            val = own_raw + acc_into
            
            # Dump into each unique target
            for target in targets:
                accumulated[target] = accumulated.get(target, 0) + val
        
        if accumulated == prev:
            break

    # Step 4: Merge — each account's display value is raw + accumulated
    merged = {}
    all_names = set(raw_bal.keys()) | set(accumulated.keys())
    for name in all_names:
        merged[name] = raw_bal.get(name, 0) + accumulated.get(name, 0)

    # Build normal_balance map
    nb_map = {}
    for it in all_items:
        if it['acct_name'] and it['normal_balance']:
            nb_map[it['acct_name']] = it['normal_balance']

    # Step 5: Return display items with sign-adjusted balances.
    # Computed lines (Opening/Closing RE) are OFF-BOOK: their value is the perpetual
    # balance of a source account as of the period start/end — not their own postings,
    # and they total_to nothing, so they never feed the balance sheet.
    def _day_before(iso):
        if not iso: return None
        y, m, d = (int(x) for x in iso.split('-'))
        return (date(y, m, d) - timedelta(days=1)).isoformat()
    result = []
    for it in display_items:
        keys = it.keys()
        comp = (it['computed'] if 'computed' in keys else '') or ''
        if comp:
            mode, _, src = comp.partition(':')
            src = src or 'RE'
            asof = _day_before(date_from) if mode == 'open' else date_to
            val = trace_account(src, date_from=None, date_to=asof)['display'] if asof else 0
            result.append((dict(it), val))
            continue
        name = it['acct_name']
        raw = merged.get(name, 0) if name else 0
        nb = nb_map.get(name, it['normal_balance'] or 'D')
        sign = 1 if nb == 'D' else -1
        result.append((dict(it), raw * sign))
    return result


_trace_cache = {}   # (gens, path, name, from, to) -> result; bounded below

def trace_account(account_name, date_from=None, date_to=None):
    """Trace the full accumulation tree for a report account.

    Returns a dict with:
      name, normal_balance, own_raw, accumulated, merged, display,
      contributors: [{name, own_raw, accumulated, value_dumped, display, targets, report}]

    The contributors list shows every account that feeds into this one
    (directly via total_to), with the amounts from the current accumulation pass.

    Memoised on (balance_gen, chain_gen): the computed Opening/Closing RE lines
    call this once per statement column, and each call re-ran the full-chart
    accumulation. A layout move bumps neither generation, so re-rendering after
    one is cache hits all the way down.
    """
    key = (_data_gens(), DB_PATH, account_name, date_from or '', date_to or '')
    hit = _trace_cache.get(key)
    if hit is not None:
        return {**hit, 'contributors': [dict(c) for c in hit['contributors']]}
    all_items = get_all_report_items()
    tt_fields = ['total_to_1','total_to_2','total_to_3','total_to_4','total_to_5','total_to_6']

    bulk_bal = get_all_account_balances(date_from, date_to)
    raw_bal = {}
    seen = set()
    for it in all_items:
        if it['account_id'] and it['account_type'] == 'posting' and it['acct_name'] not in seen:
            seen.add(it['acct_name'])
            raw_bal[it['acct_name']] = bulk_bal.get(it['account_id'], 0)

    acct_tt = {}
    for it in all_items:
        name = it['acct_name']
        if not name:
            continue
        if name not in acct_tt:
            acct_tt[name] = set()
        for ttf in tt_fields:
            target = it[ttf]
            if target:
                acct_tt[name].add(target)

    # Multi-pass accumulation (same as compute_report_column)
    accumulated = {}
    for _pass in range(100):  # iterate to convergence; cap guards a cyclic total_to misconfig
        prev = dict(accumulated)
        accumulated = {}
        for name, targets in acct_tt.items():
            if not targets:
                continue
            val = raw_bal.get(name, 0) + prev.get(name, 0)
            for target in targets:
                accumulated[target] = accumulated.get(target, 0) + val
        if accumulated == prev:
            break

    # Build normal_balance map and report map
    nb_map = {}
    report_map = {}
    for it in all_items:
        if it['acct_name']:
            if it['normal_balance']:
                nb_map[it['acct_name']] = it['normal_balance']
            if it['acct_name'] not in report_map:
                report_map[it['acct_name']] = it['report_id']

    target_name = account_name.upper()
    target_nb = nb_map.get(target_name, 'D')
    sign = 1 if target_nb == 'D' else -1
    own_raw = raw_bal.get(target_name, 0)
    acc_into = accumulated.get(target_name, 0)
    merged = own_raw + acc_into
    display = merged * sign

    # Find direct contributors: accounts whose total_to includes target_name
    contributors = []
    for name, targets in sorted(acct_tt.items()):
        if target_name in targets:
            c_own = raw_bal.get(name, 0)
            c_acc = accumulated.get(name, 0)
            c_val = c_own + c_acc  # value dumped into target
            c_nb = nb_map.get(name, 'D')
            c_sign = 1 if c_nb == 'D' else -1
            # Get report name for this account
            rpt_id = report_map.get(name)
            rpt_name = ''
            if rpt_id:
                rpt = get_report(rpt_id)
                if rpt:
                    rpt_name = rpt['name']
            contributors.append({
                'name': name,
                'normal_balance': c_nb,
                'own_raw': c_own,
                'accumulated': c_acc,
                'value_dumped': c_val,
                'display': c_val * sign,  # show in target's sign convention
                'targets': sorted(targets),
                'report': rpt_name,
            })

    out = {
        'name': target_name,
        'normal_balance': target_nb,
        'own_raw': own_raw,
        'accumulated': acc_into,
        'merged': merged,
        'display': display,
        'date_from': date_from,
        'date_to': date_to,
        'contributors': sorted(contributors, key=lambda c: abs(c['value_dumped']), reverse=True),
        'feeds_into': sorted(acct_tt.get(target_name, set())),
    }
    if len(_trace_cache) >= BALANCE_CACHE_MAX * 2:
        _trace_cache.clear()   # bounded; stale keys die with their generations
    _trace_cache[key] = {**out, 'contributors': [dict(c) for c in out['contributors']]}
    return out


def subledger_report_for_total(account_name):
    """For a TOTAL (accumulator) account, return the report_id that holds its detail —
    the report whose accounts total_to this account. Returns that report_id only if
    exactly ONE such report exists; otherwise None (caller shows a read-only notice
    instead of jumping). Matches the engine's total_to_1..6 accumulation fields.
    Lets a click on e.g. 'Detailed AR' jump straight to the AR subledger."""
    with get_db() as db:
        rows = db.execute(
            "SELECT DISTINCT ri.report_id FROM report_items ri "
            "WHERE ? IN (ri.total_to_1, ri.total_to_2, ri.total_to_3, "
            "             ri.total_to_4, ri.total_to_5, ri.total_to_6)",
            (account_name,)).fetchall()
        rids = [r['report_id'] for r in rows]
        return rids[0] if len(rids) == 1 else None


def migrate_re_computed():
    """One-time, idempotent rewire to perpetual retained earnings.

    Target (perpetual retained-earnings model — one perpetual RE figure, no closing):
      - ONE Retained Earnings line on the BS (the perpetual `RE` total). No separate
        balance-sheet "CONVERSION" section.
      - A SINGLE opening-balance posting account `RE.OB` ("Opening Retained
        Earnings") holds the conversion opening RE and totals into `RE` from the
        off-statement TRX workings report.
      - NI / DIVPAID feed `RE` directly (change to retained earnings -> BS-RE).
      - RE.OPEN / RE.CLOSE become computed display-only IS lines (open:RE / close:RE)
        that total_to nothing, so the BS RE stays independent & perpetual.
      - The obsolete RE.OFS "totals-to-nothing" plug and its self-cancelling pickup
        transactions are deleted whole (balanced txns), and the legacy conversion
        cruft (PY.CONV section, PY.CLOSE, RE.CONV, RE.WORK, TRX.OPNE typo) is pruned.

    Self-healing & idempotent: runs from any prior state (un-migrated, or an older
    v92/v93 RE.CONV/RE.WORK migration) and is a no-op once the clean shape is in place.
    Returns True if it changed anything. (prune-don't-layer)
    """
    # Accounts that are pure RE/conversion presentation scaffolding — a transaction
    # built only from these is a self-cancelling plug we can delete whole.
    RE_SCAFFOLD = {'RE.OFS', 'RE.OPEN', 'RE.CLOSE', 'RE', 'RE.CONV', 'RE.OB',
                   'PY.CLOSE', 'PY.CONV'}

    global _re_repair

    def _re_now():
        """Retained earnings as the balance sheet currently reports it."""
        try:
            return trace_account('RE')['display']
        except Exception:
            return None

    before = _re_now()
    changed = _migrate_re_body(RE_SCAFFOLD)
    if not changed:
        return False

    after = _re_now()
    lines = ['Retained earnings wiring was REPAIRED when this file was opened '
             '(it was in an older shape).']
    if before is None or after is None:
        lines.append('Retained earnings could not be read before the repair — check the '
                     'balance sheet against your last statements.')
    elif before == after:
        lines.append(f'Retained earnings is UNCHANGED at {fmt_amount_plain(after)}.')
    else:
        lines.append(f'Retained earnings MOVED: {fmt_amount_plain(before)} -> '
                     f'{fmt_amount_plain(after)} '
                     f'(a difference of {fmt_amount_plain(after - before)}). '
                     f'This is the figure the old wiring was reporting wrongly — but '
                     f'check it against your last statements before you rely on it.')
    _re_repair = lines
    return True


def _migrate_re_body(RE_SCAFFOLD):
    """The repair itself. Called only by migrate_re_computed, which measures
    retained earnings either side of it so the change can be reported."""
    with get_db() as db:
        def acct(name):
            return db.execute("SELECT * FROM accounts WHERE name=?", (name,)).fetchone()
        def report(name):
            return db.execute("SELECT * FROM reports WHERE name=?", (name,)).fetchone()

        re, re_open, re_close = acct('RE'), acct('RE.OPEN'), acct('RE.CLOSE')
        if not (re and re_open and re_close):
            return False                       # not the standard RE chain — leave it alone

        # Already in the clean perpetual RE shape? -> nothing to do.
        #
        # This must test for the TARGET SHAPE, not merely for the absence of the
        # legacy cruft. It used to test only the latter, and since v95 built
        # starter books lean — RE.OB created directly, no RE.OFS/PY.CONV zoo —
        # a brand-new file matched "clean" on its very first migration and left
        # here with RE.OPEN still an ordinary posting account. The wiring never
        # happened, on that open or any later one, so the Statement of Retained
        # Earnings opening line stayed dead and the balance sheet's RE differed
        # from the income statement's closing RE by the whole opening balance.
        # Found by check_books the first time it was ever run, on a file one
        # function call old. Every set of books created since v95 has it.
        if (acct('RE.OB') and not acct('RE.OFS') and not acct('RE.CONV')
                and not acct('PY.CONV') and not acct('PY.CLOSE')
                and not acct('TRX.OPNE') and not report('RE.WORK') and not report('RE.OFS')
                and (re_open['computed'] or '') == 'open:RE'
                and (re_close['computed'] or '') == 'close:RE'):
            return False

        def repoint(account_id, old, new):
            """Replace total-to target `old` with `new` ('' drops it) in every slot,
            and pack non-empty targets from slot 1 up (v201)."""
            for r in db.execute("SELECT id,total_to_1,total_to_2,total_to_3,total_to_4,total_to_5,total_to_6 "
                                "FROM report_items WHERE account_id=?", (account_id,)).fetchall():
                vals = [r['total_to_1'], r['total_to_2'], r['total_to_3'],
                        r['total_to_4'], r['total_to_5'], r['total_to_6']]
                if old in vals:
                    vals = [new if v == old else v for v in vals]
                    _set_slots(db, r['id'], vals)

        def ensure_susp():
            s = acct('EX.SUSP')
            if not s:
                db.execute("INSERT INTO accounts(name,description,normal_balance,account_type) "
                           "VALUES('EX.SUSP','Suspense — needs clearing','D','posting')")
                s = acct('EX.SUSP')
            return s

        # 1. Retire the RE.OFS plug. Every txn touching RE.OFS is obsolete presentation
        #    scaffolding. If the whole txn is RE-family (the standard self-cancelling
        #    pickup, e.g. RE.OFS/RE.OPEN), delete the WHOLE balanced transaction (this
        #    removes the double-counted opening RE). If RE.OFS is mixed with real
        #    accounts, don't guess — strand just the RE.OFS leg to Suspense for review.
        ofs = acct('RE.OFS')
        if ofs:
            txn_ids = [r['transaction_id'] for r in db.execute(
                "SELECT DISTINCT transaction_id FROM lines WHERE account_id=?", (ofs['id'],)).fetchall()]
            for tid in txn_ids:
                names = [r['name'] for r in db.execute(
                    "SELECT a.name FROM lines l JOIN accounts a ON a.id=l.account_id "
                    "WHERE l.transaction_id=?", (tid,)).fetchall()]
                if all(n in RE_SCAFFOLD for n in names):
                    db.execute("DELETE FROM transactions WHERE id=?", (tid,))   # cascades its lines
                else:
                    susp = ensure_susp()
                    db.execute("UPDATE lines SET account_id=? WHERE transaction_id=? AND account_id=?",
                               (susp['id'], tid, ofs['id']))

        # 2. Single opening-RE account RE.OB ("Opening Retained Earnings").
        ob = acct('RE.OB')
        if not ob:
            db.execute("INSERT INTO accounts(name,description,normal_balance,account_type) "
                       "VALUES('RE.OB','Opening retained earnings (b/f)','C','posting')")
            ob = acct('RE.OB')
        # Genuine opening pickups (remaining RE.OPEN postings + any legacy RE.CONV) -> RE.OB
        db.execute("UPDATE lines SET account_id=? WHERE account_id=?", (ob['id'], re_open['id']))
        conv = acct('RE.CONV')
        if conv:
            db.execute("UPDATE lines SET account_id=? WHERE account_id=?", (ob['id'], conv['id']))

        # 3. RE.OB feeds RE from the off-statement TRX workings report (not the BS face).
        feeds = db.execute("SELECT 1 FROM report_items WHERE account_id=? AND 'RE' IN "
                           "(total_to_1,total_to_2,total_to_3,total_to_4,total_to_5) LIMIT 1",
                           (ob['id'],)).fetchone()
        if not feeds:
            trx = report('TRX')
            if not trx:
                db.execute("INSERT INTO reports(name,description,sort_order) "
                           "VALUES('TRX','Conversion workings (off-statement)',99)")
                trx = report('TRX')
            pos = db.execute("SELECT COALESCE(MAX(position),0)+10 p FROM report_items WHERE report_id=?",
                             (trx['id'],)).fetchone()['p']
            db.execute("INSERT INTO report_items(report_id,position,item_type,account_id,indent,total_to_1,description) "
                       "VALUES(?,?,'account',?,2,'RE','Opening retained earnings (b/f)')", (trx['id'], pos, ob['id']))

        # 4. NI / DIVPAID feed RE directly (were feeding the presentation RE.CLOSE).
        for nm in ('NI', 'DIVPAID'):
            a = acct(nm)
            if a:
                repoint(a['id'], 'RE.CLOSE', 'RE')

        # 5. Decouple the presentation lines from the BS chain + mark them computed.
        # Clear EVERY total-to slot on both presentation lines — not just the one
        # target this migration happens to expect. They feed nothing, ever.
        for _pid in (re_open['id'], re_close['id']):
            db.execute("UPDATE report_items SET total_to_1='',total_to_2='',total_to_3='',"
                       "total_to_4='',total_to_5='',total_to_6='' WHERE account_id=?", (_pid,))
        db.execute("UPDATE accounts SET computed='open:RE', account_type='total' WHERE id=?", (re_open['id'],))
        db.execute("UPDATE accounts SET computed='close:RE' WHERE id=?", (re_close['id'],))

        # 6. Prune the conversion zoo. report_items FIRST (FK has no cascade), then the
        #    account/report. A doomed account with unexpected postings is stranded to
        #    Suspense rather than silently destroyed.
        def drop_account(name):
            a = acct(name)
            if not a:
                return
            n = db.execute("SELECT COUNT(*) c FROM lines WHERE account_id=?", (a['id'],)).fetchone()['c']
            if n:
                susp = ensure_susp()
                db.execute("UPDATE lines SET account_id=? WHERE account_id=?", (susp['id'], a['id']))
            db.execute("DELETE FROM report_items WHERE account_id=?", (a['id'],))
            db.execute("DELETE FROM accounts WHERE id=?", (a['id'],))

        def drop_report(name):
            r = report(name)
            if not r:
                return
            db.execute("DELETE FROM report_items WHERE report_id=?", (r['id'],))
            db.execute("DELETE FROM reports WHERE id=?", (r['id'],))

        bs = report('BS')
        if bs:                                   # drop the BS "CONVERSION" section label
            db.execute("DELETE FROM report_items WHERE report_id=? AND item_type='label' "
                       "AND UPPER(TRIM(description))='CONVERSION'", (bs['id'],))
        drop_account('PY.CONV')                  # was the BS CONVERSION section line
        drop_account('PY.CLOSE')                 # was on TRX -> RE
        drop_account('TRX.OPNE')                 # typo orphan
        drop_account('RE.CONV')                  # legacy v92 opening holder (lines already moved)
        drop_report('RE.WORK')                   # legacy v92 off-statement report
        drop_report('RE.OFS')                    # obsolete plug report
        drop_account('RE.OFS')                   # now empty (or stranded) -> safe to delete

        # 7. Tidy the gap the CONVERSION section left between Total Equity and the
        #    TOTAL L&E grand total: keep a single rule, drop redundant blanks.
        if bs:
            def _pos(name):
                r = db.execute("SELECT position FROM report_items WHERE report_id=? AND item_type='total' "
                               "AND account_id=(SELECT id FROM accounts WHERE name=?)", (bs['id'], name)).fetchone()
                return r['position'] if r else None
            eqp, tlp = _pos('EQ'), _pos('TL')
            if eqp is not None and tlp is not None:
                kept_sep = False
                for g in db.execute("SELECT id,item_type,description FROM report_items WHERE report_id=? "
                                    "AND position>? AND position<? ORDER BY position",
                                    (bs['id'], eqp, tlp)).fetchall():
                    if g['item_type'] == 'separator' and not kept_sep:
                        kept_sep = True
                        continue
                    if g['item_type'] in ('separator', 'label') and not (g['description'] or '').strip():
                        db.execute("DELETE FROM report_items WHERE id=?", (g['id'],))
        return True


# ─── Trial Balance & Subledger Control Graph ─────────────────────
def get_subledger_controls():
    """v204: Discover every BS/IS control total account whose entire feeder tree
    lives on off-statement subledger report(s) (e.g. AR -> ARDET -> AR.DET on BS,
    AP.SUB -> APDET -> AP.DET on BS, or any custom WIP/INV/SHL subledger).

    Pure graph walk over report_items.total_to_1..6 — zero schema flags needed.
    Excludes statement subtotals (TOTBANK, CA, AR.TOT, NI, RE, etc.) that
    aggregate lines already sitting on BS, IS, or TRX. Guarantees no leaf
    posting account is claimed by more than one control."""
    with get_db() as db:
        reports = {r['id']: dict(r) for r in db.execute(
            "SELECT id, name, description, sort_order FROM reports").fetchall()}
        accts = {a['id']: dict(a) for a in db.execute(
            "SELECT id, name, description, account_number, normal_balance, account_type, computed "
            "FROM accounts").fetchall()}
        items = db.execute("""
            SELECT ri.id, ri.report_id, ri.position, ri.account_id,
                   ri.total_to_1, ri.total_to_2, ri.total_to_3,
                   ri.total_to_4, ri.total_to_5, ri.total_to_6,
                   r.name AS report_name, r.description AS report_desc, r.sort_order AS report_sort
            FROM report_items ri
            JOIN reports r ON r.id = ri.report_id
            WHERE ri.account_id IS NOT NULL
            ORDER BY r.sort_order, r.id, ri.position, ri.id
        """).fetchall()

    # Reverse total_to map: TARGET_NAME -> list of feeder item rows
    feeders = {}
    stmt_items = {'BS': [], 'IS': []}
    for it in items:
        rname = (it['report_name'] or '').upper()
        if rname in stmt_items:
            stmt_items[rname].append(it)
        for slot in ('total_to_1', 'total_to_2', 'total_to_3',
                     'total_to_4', 'total_to_5', 'total_to_6'):
            tgt = (it[slot] or '').strip().upper()
            if tgt:
                feeders.setdefault(tgt, []).append(it)

    controls = []
    claimed_leaf_ids = set()
    seen_control_ids = set()

    for stmt_name in ('BS', 'IS'):
        for it in stmt_items[stmt_name]:
            aid = it['account_id']
            if aid in seen_control_ids:
                continue
            acct = accts.get(aid)
            if not acct or acct['account_type'] != 'total':
                continue
            if (acct.get('computed') or '').strip():
                continue
            cname_u = (acct['name'] or '').upper()
            if cname_u == 'RE':
                continue

            # Walk feeder graph backwards from cname_u
            stack = [cname_u]
            visited_targets = {cname_u}
            valid_subledger = True
            leaf_map = {}   # aid -> (sort_key, leaf_dict)
            sub_reports = []  # ordered distinct (rid, rname, rdesc)
            seen_rids = set()

            while stack and valid_subledger:
                tgt = stack.pop()
                for fit in feeders.get(tgt, []):
                    frname = (fit['report_name'] or '').upper()
                    if frname in ('BS', 'IS', 'TRX'):
                        valid_subledger = False
                        break
                    faid = fit['account_id']
                    facct = accts.get(faid)
                    if not facct:
                        continue
                    if fit['report_id'] not in seen_rids:
                        seen_rids.add(fit['report_id'])
                        sub_reports.append((fit['report_id'], fit['report_name'], fit['report_desc'] or ''))
                    if facct['account_type'] == 'posting':
                        skey = (fit['report_sort'] or 0, fit['report_id'], fit['position'] or 0, fit['id'])
                        if faid not in leaf_map or skey < leaf_map[faid][0]:
                            leaf_map[faid] = (skey, {
                                'id': facct['id'],
                                'name': facct['name'],
                                'description': facct['description'] or '',
                                'account_number': facct['account_number'] or '',
                                'normal_balance': facct['normal_balance'] or 'D',
                                'report_name': fit['report_name'],
                                'report_id': fit['report_id'],
                            })
                    elif facct['account_type'] == 'total':
                        fn_u = (facct['name'] or '').upper()
                        if fn_u not in visited_targets:
                            visited_targets.add(fn_u)
                            stack.append(fn_u)

            if not valid_subledger or not leaf_map:
                continue
            # Refuse to double-claim a leaf posting account across two controls
            if any(lid in claimed_leaf_ids for lid in leaf_map):
                continue

            seen_control_ids.add(aid)
            claimed_leaf_ids.update(leaf_map.keys())
            ordered_leaves = [v[1] for v in sorted(leaf_map.values(), key=lambda x: x[0])]
            primary_rid, primary_rname, primary_rdesc = sub_reports[0]
            controls.append({
                'control_id': acct['id'],
                'control_name': acct['name'],
                'control_desc': acct['description'] or '',
                'control_number': acct['account_number'] or '',
                'normal_balance': acct['normal_balance'] or 'D',
                'statement': stmt_name,
                'subledger_report_id': primary_rid,
                'subledger_reports': [sr[1] for sr in sub_reports],
                'schedule_label': primary_rname,
                'schedule_desc': primary_rdesc,
                'leaf_accounts': ordered_leaves,
            })

    return controls


def get_control_trial_balance(as_of_date=None):
    """v204: Statement-ordered Control Trial Balance + attached Subledger Summary
    Schedules.

    Lists BS accounts -> RE.OB -> IS accounts in statement order, collapsing each
    off-statement subledger (AR, AP.SUB, WIP, etc.) into its single BS/IS control
    line with a matching Subledger Summary Schedule that foots to the control line.
    Any remaining non-zero posting accounts not on BS/IS/subledger appear in an
    explicit UNPLACED section so total_dr == total_cr ALWAYS holds."""
    controls = get_subledger_controls()
    ctrl_by_id = {c['control_id']: c for c in controls}
    claimed_leaf_ids = {la['id'] for c in controls for la in c['leaf_accounts']}

    with get_db() as db:
        accts = {a['id']: dict(a) for a in db.execute("SELECT * FROM accounts").fetchall()}
        report_map = {}
        for row in db.execute("""
            SELECT ri.account_id, GROUP_CONCAT(DISTINCT r.name) AS report_names
            FROM report_items ri JOIN reports r ON ri.report_id = r.id
            WHERE ri.account_id IS NOT NULL
            GROUP BY ri.account_id""").fetchall():
            report_map[row['account_id']] = row['report_names']

        stmt_items = {}
        for rname in ('BS', 'IS', 'TRX'):
            stmt_items[rname] = db.execute("""
                SELECT ri.account_id, ri.position
                FROM report_items ri JOIN reports r ON r.id = ri.report_id
                WHERE UPPER(r.name) = ? AND ri.account_id IS NOT NULL
                ORDER BY ri.position, ri.id
            """, (rname,)).fetchall()

    rows = []
    subledgers = []
    emitted_ids = set()
    total_dr = 0
    total_cr = 0

    def _emit_posting(acct, section, rpt_label=None):
        nonlocal total_dr, total_cr
        aid = acct['id']
        if aid in emitted_ids or aid in claimed_leaf_ids:
            return
        emitted_ids.add(aid)
        raw = get_account_balance(aid, date_to=as_of_date)
        if raw == 0:
            return
        nb = acct['normal_balance'] or 'D'
        sign = 1 if nb == 'D' else -1
        bal = raw * sign
        dr = raw if raw > 0 else 0
        cr = -raw if raw < 0 else 0
        total_dr += dr
        total_cr += cr
        rows.append({
            'id': aid,
            'name': acct['name'],
            'description': acct['description'] or '',
            'normal_balance': nb,
            'account_number': acct['account_number'] or '',
            'raw_cents': raw,
            'balance': bal,
            'debit': dr,
            'credit': cr,
            'report_name': rpt_label if rpt_label is not None else report_map.get(aid, ''),
            'section': section,
            'is_control': False,
            'schedule_label': '',
            'subledger_report_id': None,
            'leaf_count': 0,
        })

    def _emit_control(ctrl):
        nonlocal total_dr, total_cr
        cid = ctrl['control_id']
        if cid in emitted_ids:
            return
        emitted_ids.add(cid)
        leaf_rows = []
        net_raw = 0
        sub_dr = 0
        sub_cr = 0
        for la in ctrl['leaf_accounts']:
            lraw = get_account_balance(la['id'], date_to=as_of_date)
            if lraw == 0:
                continue
            net_raw += lraw
            ldr = lraw if lraw > 0 else 0
            lcr = -lraw if lraw < 0 else 0
            sub_dr += ldr
            sub_cr += lcr
            lnb = la['normal_balance'] or 'D'
            leaf_rows.append({
                'id': la['id'],
                'name': la['name'],
                'description': la['description'] or '',
                'account_number': la['account_number'] or '',
                'normal_balance': lnb,
                'raw_cents': lraw,
                'balance': lraw * (1 if lnb == 'D' else -1),
                'debit': ldr,
                'credit': lcr,
                'report_name': la['report_name'],
            })
        if net_raw == 0 and not leaf_rows:
            return
        nb = ctrl['normal_balance'] or 'D'
        dr = net_raw if net_raw > 0 else 0
        cr = -net_raw if net_raw < 0 else 0
        total_dr += dr
        total_cr += cr
        rows.append({
            'id': cid,
            'name': ctrl['control_name'],
            'description': ctrl['control_desc'],
            'normal_balance': nb,
            'account_number': ctrl['control_number'],
            'raw_cents': net_raw,
            'balance': net_raw * (1 if nb == 'D' else -1),
            'debit': dr,
            'credit': cr,
            'report_name': f"Subledger: {ctrl['schedule_label']}",
            'section': ctrl['statement'],
            'is_control': True,
            'schedule_label': ctrl['schedule_label'],
            'subledger_report_id': ctrl['subledger_report_id'],
            'leaf_count': len(leaf_rows),
        })
        subledgers.append({
            'control_id': cid,
            'control_name': ctrl['control_name'],
            'control_desc': ctrl['control_desc'],
            'statement': ctrl['statement'],
            'schedule_label': ctrl['schedule_label'],
            'schedule_desc': ctrl['schedule_desc'],
            'subledger_report_id': ctrl['subledger_report_id'],
            'rows': leaf_rows,
            'total_dr': sub_dr,
            'total_cr': sub_cr,
            'net_raw_cents': net_raw,
            'control_debit': dr,
            'control_credit': cr,
            'ties': sum(r['raw_cents'] for r in leaf_rows) == net_raw,
        })

    # 1. Balance Sheet in statement order
    for it in stmt_items['BS']:
        aid = it['account_id']
        if aid in ctrl_by_id:
            _emit_control(ctrl_by_id[aid])
        else:
            a = accts.get(aid)
            if a and a['account_type'] == 'posting':
                _emit_posting(a, 'BS', 'BS')

    # 2. Opening RE / TRX posting accounts (e.g. RE.OB) right after BS Equity
    for it in stmt_items['TRX']:
        a = accts.get(it['account_id'])
        if a and a['account_type'] == 'posting':
            _emit_posting(a, 'BS', 'TRX')

    # 3. Income Statement in statement order
    for it in stmt_items['IS']:
        aid = it['account_id']
        if aid in ctrl_by_id:
            _emit_control(ctrl_by_id[aid])
        else:
            a = accts.get(aid)
            if a and a['account_type'] == 'posting':
                _emit_posting(a, 'IS', 'IS')

    # 4. Any remaining non-zero posting accounts not on BS/IS/TRX/subledger
    for a in sorted(accts.values(), key=lambda x: x['name']):
        if a['account_type'] == 'posting':
            _emit_posting(a, 'UNPLACED')

    return {
        'as_of': as_of_date or '',
        'rows': rows,
        'total_dr': total_dr,
        'total_cr': total_cr,
        'balanced': total_dr == total_cr,
        'subledgers': subledgers,
    }


def get_trial_balance(as_of_date=None):
    with get_db() as db:
        accounts = db.execute("SELECT * FROM accounts WHERE account_type='posting' ORDER BY name").fetchall()
        # Build map of account_id -> report names
        report_map = {}
        rows = db.execute("""
            SELECT ri.account_id, GROUP_CONCAT(DISTINCT r.name) as report_names
            FROM report_items ri JOIN reports r ON ri.report_id = r.id
            WHERE ri.account_id IS NOT NULL
            GROUP BY ri.account_id""").fetchall()
        for row in rows:
            report_map[row['account_id']] = row['report_names']
        result, total_dr, total_cr = [], 0, 0
        for acct in accounts:
            raw = get_account_balance(acct['id'], date_to=as_of_date)
            if raw == 0: continue
            sign = 1 if acct['normal_balance'] == 'D' else -1
            bal = raw * sign
            dr = bal if bal > 0 and acct['normal_balance'] == 'D' else (abs(bal) if bal < 0 and acct['normal_balance'] == 'C' else 0)
            cr = bal if bal > 0 and acct['normal_balance'] == 'C' else (abs(bal) if bal < 0 and acct['normal_balance'] == 'D' else 0)
            total_dr += dr; total_cr += cr
            result.append({'id': acct['id'], 'name': acct['name'], 'description': acct['description'],
                'normal_balance': acct['normal_balance'], 'account_number': acct['account_number'] or '',
                'balance': bal, 'debit': dr, 'credit': cr,
                'report_name': report_map.get(acct['id'], '')})
        return result, total_dr, total_cr

# ─── Search ───────────────────────────────────────────────────────
def search_transactions(query, limit=100):
    """Matching transactions, newest first. limit None/0 = every match; a
    caller that caps must say so (v177: search_count gives the whole count)."""
    limit = limit or -1                     # SQLite: LIMIT -1 = no limit
    with get_db() as db:
        q = f"%{query}%"
        return db.execute("""
            SELECT DISTINCT t.id as txn_id, t.date, t.reference, t.description,
                   GROUP_CONCAT(DISTINCT a.name) as accounts,
                   (SELECT SUM(ABS(l2.amount)) FROM lines l2 WHERE l2.transaction_id=t.id AND l2.amount > 0) as total_amount
            FROM transactions t JOIN lines l ON l.transaction_id = t.id
            JOIN accounts a ON l.account_id = a.id
            WHERE t.description LIKE ? OR t.reference LIKE ? OR a.name LIKE ? OR l.description LIKE ?
            GROUP BY t.id ORDER BY t.date DESC LIMIT ?""", (q, q, q, q, limit)).fetchall()

def search_count(query):
    """How many transactions search_transactions would match, uncapped."""
    with get_db() as db:
        q = f"%{query}%"
        return db.execute("""
            SELECT COUNT(DISTINCT t.id) FROM transactions t
            JOIN lines l ON l.transaction_id = t.id
            JOIN accounts a ON l.account_id = a.id
            WHERE t.description LIKE ? OR t.reference LIKE ? OR a.name LIKE ? OR l.description LIKE ?""",
            (q, q, q, q)).fetchone()[0]

# ─── Tax Codes ───────────────────────────────────────────────────
def get_tax_codes():
    with get_db() as db:
        return db.execute("SELECT * FROM tax_codes ORDER BY id").fetchall()

def get_tax_code(code_id):
    with get_db() as db:
        return db.execute("SELECT * FROM tax_codes WHERE id=? COLLATE NOCASE",
                          (str(code_id or '').strip(),)).fetchone()

def _tax_side_for_account(acct, line_amount_cents):
    """v201: decide 'paid' (ITC) vs 'collected' (sales tax) from the ACCOUNT's
    nature, not only the row's sign. A refund on a debit-normal expense/asset
    account is a purchase return (reverses ITC / paid_account), NOT a sale;
    a credit note on a credit-normal revenue account reverses sales tax
    (collected_account). Suspense / unknown falls back to sign."""
    if acct:
        name = (acct['name'] or '').upper()
        desc = (acct['description'] or '').upper()
        is_susp = (name == 'EX.SUSP' or '.SUSP' in name or name.startswith('SUSP')
                   or any(w in (name + ' ' + desc) for w in SUSPENSE_WORDS))
        if not is_susp:
            nb = (acct['normal_balance'] or '').upper()
            if nb == 'D':
                return 'paid'
            if nb == 'C':
                return 'collected'
    return 'paid' if line_amount_cents > 0 else 'collected'


def tax_split(gross_cents, tax_code, side):
    """THE sales-tax split (v186). Every door splits GST/HST here, from the TAX
    CODE the rules use: the rules, recode, suspense reclassify, and the
    browser's F8/F9 and GST tick. There were five copies and two rate sources
    (the tax code, and a separate Options rate), so two doors could disagree
    about the same invoice. The operator: GST is the rules' job, one rate.

    gross_cents is tax-INCLUSIVE; tax = gross x rate / (100 + rate), rounded to
    the cent (unchanged from every copy it replaces). side: 'paid' (an ITC on a
    purchase: the code's paid account, GST.IN if blank) or 'collected' (on a
    sale: its collected account, GST.OUT if blank). tax_code: a code id or a
    tax_codes row. Returns {'code', 'rate', 'tax', 'net', 'tax_account'} with
    tax and net positive, or None when the code carries no tax (E, 0%)."""
    tc = tax_code if hasattr(tax_code, 'keys') else get_tax_code(tax_code)
    if not tc:
        raise ValueError(f"Tax code not found: '{tax_code}'")
    rate = tc['rate_percent'] or 0
    if rate <= 0:
        return None
    if side not in ('paid', 'collected'):
        raise ValueError(f"side must be 'paid' or 'collected', not {side!r}")
    g = abs(gross_cents)
    tax = round(g * rate / (100 + rate))
    acct = (tc['paid_account'] or 'GST.IN') if side == 'paid' else (tc['collected_account'] or 'GST.OUT')
    return {'code': tc['id'], 'rate': rate, 'tax': tax, 'net': g - tax, 'tax_account': acct}

def gst_code():
    """The tax code the browser's GST shortcuts use (F8/F9 on the ledger, the
    GST tick on quick entry): Options → Sales tax. Not chosen yet = the code
    that matches the rate Options used to keep (5/105 = 5%), else G5, else the
    first code that carries tax. '' when the books have none."""
    chosen = get_meta('gst_code', '')
    if chosen and get_tax_code(chosen):
        return get_tax_code(chosen)['id']
    codes = [c for c in get_tax_codes() if (c['rate_percent'] or 0) > 0]
    try:
        num, den = int(get_meta('gst_rate_num', '5')), int(get_meta('gst_rate_den', '105'))
        old_rate = round(100 * num / (den - num), 4)
    except (ValueError, ZeroDivisionError):
        old_rate = None
    for pick in ([c for c in codes if round(c['rate_percent'], 4) == old_rate],
                 [c for c in codes if c['id'].upper() == 'G5'], codes):
        if pick:
            return pick[0]['id']
    return ''

def _ensure_tax_account(acct_name, desc_fallback=''):
    """Create a posting Current Liability tax account on BS (rolling into CL)
    if it does not already exist. Used when save_tax_code(..., auto_create=True)
    lets a user define a new tax rate + shorthand account name in one step."""
    name = str(acct_name or '').strip().upper()
    if not name:
        return ''
    existing = get_account_by_name(name)
    if existing:
        if existing['account_type'] != 'posting':
            raise ValueError(f"'{existing['name']}' is a total account; tax posts to a detail account.")
        return existing['name']
    desc = (desc_fallback or '').strip() or name
    aid = add_account(name, 'C', desc, 'posting')
    bs = find_report_by_name('BS')
    if bs:
        # Place under Current Liabilities (CL) right after AP if present
        cl = get_account_by_name('CL')
        ap = get_account_by_name('AP')
        pos = None
        if ap:
            items = get_report_items(bs['id'])
            for it in items:
                if it['account_id'] == ap['id']:
                    pos = int(it['position']) + 1
                    break
        if pos is not None:
            with get_db() as db:
                db.execute("UPDATE report_items SET position = position + 1 "
                           "WHERE report_id=? AND position >= ?", (bs['id'], pos))
        add_report_item(
            bs['id'], 'account', account_id=aid, description=desc,
            indent=1, position=pos, total_to_1=cl['name'] if cl else '',
        )
    return name


def save_tax_code(code_id, description, rate_percent, collected_account='', paid_account='',
                  auto_create=False):
    """Add or change a tax code: THE door (web Rules → Tax codes, CLI taxcode,
    MCP save_tax_code). Each tax account must be a posting account in the chart.

    Pass auto_create=True to automatically create any named tax account that
    does not exist yet as a Current Liability on BS so a user can define a tax
    rate + shorthand account name in one step."""
    code = str(code_id or '').strip().upper()
    if not code:
        raise ValueError("A tax code needs a name (G5, H13, TX, VAT, E).")
    try:
        rate = float(rate_percent)
    except (TypeError, ValueError):
        raise ValueError(f"Rate '{rate_percent}' is not a number.")
    if not 0 <= rate <= 100:
        raise ValueError(f"Rate {rate} is not a percentage between 0 and 100.")
    names = []
    for what, name in (('collected', collected_account), ('paid', paid_account)):
        name = str(name or '').strip()
        if name:
            a = get_account_by_name(name)
            if not a:
                if auto_create:
                    lbl = f"{description} ({what})".strip() if description else f"Sales Tax ({what})"
                    name = _ensure_tax_account(name, lbl)
                else:
                    raise ValueError(f"The {what} account '{name}' is not in the chart.")
            else:
                if a['account_type'] != 'posting':
                    raise ValueError(f"'{a['name']}' is a total account; tax posts to a detail account.")
                name = a['name']
        names.append(name)
    with get_db() as db:
        db.execute("INSERT OR REPLACE INTO tax_codes(id, description, rate_percent, collected_account, paid_account) VALUES(?,?,?,?,?)",
            (code, description or '', rate, names[0], names[1]))
    return code

def delete_tax_code(code_id):
    """Remove a tax code. Refused while an import rule names it: those rules
    would quietly stop splitting the tax (apply_rules finds no code)."""
    with get_db() as db:
        tc = db.execute("SELECT id FROM tax_codes WHERE id=? COLLATE NOCASE",
                        (str(code_id or '').strip(),)).fetchone()
        if not tc:
            raise ValueError(f"Tax code not found: '{code_id}'")
        used = [str(r[0]) for r in db.execute(
            "SELECT id FROM import_rules WHERE tax_code=? COLLATE NOCASE", (tc['id'],))]
        if used:
            raise ValueError(f"Tax code {tc['id']} is used by import rule(s) {', '.join(used)}; "
                             f"change or delete those rules first.")
        db.execute("DELETE FROM tax_codes WHERE id=?", (tc['id'],))

# ─── Import Rules ────────────────────────────────────────────────
def get_import_rules():
    with get_db() as db:
        # Ties break by LONGEST keyword first — "cpc scp" must beat "cpc";
        # alphabetical was letting less-specific rules win.
        return db.execute("SELECT * FROM import_rules "
                          "ORDER BY priority DESC, LENGTH(keyword) DESC, keyword").fetchall()

def save_import_rule(rule_id, keyword, account_name, tax_code='', priority=0, notes=''):
    with get_db() as db:
        if rule_id:
            db.execute("UPDATE import_rules SET keyword=?, account_name=?, tax_code=?, priority=?, notes=? WHERE id=?",
                (keyword, account_name, tax_code, priority, notes, rule_id))
        else:
            db.execute("INSERT INTO import_rules(keyword, account_name, tax_code, priority, notes) VALUES(?,?,?,?,?)",
                (keyword, account_name, tax_code, priority, notes))

def check_rule_target(account_name, tax_code=''):
    """v173: a rule must point at a posting account and, if it names one, a
    tax code that exist — else every row it matches lands in suspense later.
    Raises ValueError; returns the account's stored name."""
    acct = get_account_by_name((account_name or '').strip())
    if not acct:
        raise ValueError(f"Account not found: '{account_name}'. Rule not saved.")
    if acct['account_type'] == 'total':
        raise ValueError(f"{acct['name']} is a total account — a rule must post to a "
                         f"detail account. Rule not saved.")
    if tax_code and not get_tax_code(tax_code):
        raise ValueError(f"Tax code not found: '{tax_code}'. Rule not saved.")
    return acct['name']

def delete_import_rule(rule_id):
    with get_db() as db:
        db.execute("DELETE FROM import_rules WHERE id=?", (rule_id,))

def apply_rules(description, amount_cents):
    """Apply import rules to a description. Returns (account_name, tax_code, lines).
    lines is the list of (account_id, amount, desc) tuples ready for posting.
    If no rule matches, returns ('EX.SUSP', '', simple_lines)."""
    rules = get_import_rules()
    desc_lower = description.lower()
    desc_norm = desc_lower.replace('-', ' ')

    matched_rule = None
    for rule in rules:
        kw = rule['keyword'].lower().replace('-', ' ')
        if len(kw) <= 4:
            # Short keywords require word boundary match to avoid
            # false positives like NSF matching traNSFer
            if _re.search(r'(?<![a-z])' + _re.escape(kw) + r'(?![a-z])', desc_norm):
                matched_rule = rule
                break
        elif kw in desc_norm:
            matched_rule = rule
            break  # rules are priority-sorted, first match wins
    
    if not matched_rule:
        return 'EX.SUSP', '', None
    
    acct_name = matched_rule['account_name']
    tax_id = matched_rule['tax_code']
    
    if tax_id:
        tc = get_tax_code(tax_id)
        # v201: use the target account's nature so a purchase refund (credit to
        # an expense/asset) reverses ITC (paid_account) instead of GST.OUT.
        target_acct = get_account_by_name(acct_name)
        side = _tax_side_for_account(target_acct, -amount_cents)
        sp = tax_split(amount_cents, tc, side) if tc else None
        if sp:
            return acct_name, tax_id, {'net': sp['net'], 'tax': sp['tax'], 'tax_acct': sp['tax_account']}
    
    return acct_name, tax_id, None

# ─── Suspense Reclassification ────────────────────────────────────

GENERIC_TERMS = {
    # Banking operations
    'cheque', 'check', 'chq', 'transfer', 'trf', 'tfr', 'xfer',
    'deposit', 'payment', 'withdrawal', 'debit', 'credit',
    'e-transfer', 'etransfer', 'interac', 'eft',
    'wire', 'draft', 'preauthorized', 'pre-authorized', 'pap',
    'pos', 'point of sale',
    # Generic descriptors
    'invoice', 'inv', 'receipt', 'refund', 'reversal',
    'fee', 'charge', 'interest', 'service charge',
    'monthly', 'annual', 'quarterly', 'weekly',
    'personal', 'business', 'commercial',
    'online', 'mobile', 'telephone', 'phone',
    # Catch-all banking
    'misc', 'miscellaneous', 'sundry', 'other', 'general',
    'adjustment', 'correction', 'void', 'acct', 'account',
    # Payroll
    'payroll', 'salary', 'wages', 'pay',
    # Too common
    'purchase', 'buy', 'sale', 'order',
    # Shareholder / owner (case-by-case)
    'sh draw', 'shareholder', 'owner', 'director',
    'draw', 'advance', 'loan',
    # Ambiguous
    'rent', 'lease',
    # Locations (not vendors)
    'downtown', 'uptown', 'midtown', 'core', 'central',
    'north', 'south', 'east', 'west', 'northwest', 'northeast',
    'southwest', 'southeast', 'sent', 'received',
}

def _extract_rule_keyword(description):
    """Extract a specific vendor/trade keyword from a transaction description.
    Returns the keyword string or '' if too generic."""
    if not description:
        return ''
    s = description.upper().strip()
    # Remove noise suffixes: terminal IDs, store numbers, dates, cities
    s = _re.sub(r'\s+STN\s*\d+', '', s)
    s = _re.sub(r'\s+STORE\s*\d+', '', s)
    s = _re.sub(r'\s+UNIT\s*\d+', '', s)
    s = _re.sub(r'\s*#\d+', '', s)
    s = _re.sub(r'\s+-\s+[A-Z]{2,3}$', '', s)  # trailing province codes
    s = _re.sub(r'\s+-\s+[A-Z]+\s+[A-Z]{2}$', '', s)  # "- CITY PR"
    s = _re.sub(r'\s+(JANUARY|FEBRUARY|MARCH|APRIL|MAY|JUNE|JULY|AUGUST|SEPTEMBER|OCTOBER|NOVEMBER|DECEMBER)\s*\d*', '', s)
    s = _re.sub(r'\s+(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)\s*\d*', '', s)
    s = _re.sub(r'\s+Q[1-4]$', '', s)
    s = _re.sub(r'\s+(MONTHLY|ANNUAL|QUARTERLY|WEEKLY|ONLINE|MOBILE)$', '', s)
    s = _re.sub(r'\s+\d{4,}$', '', s)  # trailing long numbers
    # v168: a token carrying 4+ digits anywhere is a one-time reference
    # (6WW472252243040, a confirmation no., a year), never the vendor — a rule
    # keyed on it can never match again.
    s = ' '.join(w for w in s.split() if sum(c.isdigit() for c in w) < 4)
    # Strip generic prefix/suffix words and separators
    s = _re.sub(r'\s*-\s*', ' ', s)  # normalize dashes to spaces
    s = s.strip()
    if not s or len(s) < 3:
        return ''
    # Strip leading generic/short words (POS PURCHASE, E-TRANSFER DEPOSIT, etc.)
    words = s.split()
    while words and (words[0].lower() in GENERIC_TERMS or len(words[0]) <= 2):
        words.pop(0)
    # Strip trailing generic/short words
    while words and (words[-1].lower() in GENERIC_TERMS or len(words[-1]) <= 2):
        words.pop()
    # If nothing left after stripping generic words, reject
    if not words:
        return ''
    s = ' '.join(words)
    if len(s) < 3:
        return ''
    # Check if every remaining word is generic or too short
    remaining = s.lower().split()
    if all(w in GENERIC_TERMS or len(w) <= 2 for w in remaining):
        return ''
    # Check if the whole phrase is generic
    if s.lower() in GENERIC_TERMS:
        return ''
    return s

def _rule_already_exists(keyword):
    """Check if a rule exists that would cover this keyword."""
    kw_lower = keyword.lower()
    rules = get_import_rules()
    for rule in rules:
        rk = rule['keyword'].lower()
        if rk == kw_lower:
            return True
        if rk in kw_lower or kw_lower in rk:
            return True
    return False

def learn_rules_from_history(source_account=None, date_from=None, date_to=None,
                             min_count=3, min_share=0.80, limit=200,
                             include_weak=False):
    """Mine POSTED HISTORY for description -> account patterns and propose import rules.

    The junior-accountant heuristic, encoded: look at what we did last year and
    copy it. If PETROCAN always went to EX.FUEL, that is a rule. If 'TSF 5112952'
    always landed in AP.SHARE, that is a rule too.

    `reclassify_suspense` already learns ONE rule at a time, AFTER a person has
    made the call. This mines years of accumulated judgement in a single pass —
    which is what turns a converted book or a previous accountant's GL into
    posted books instead of four hundred suspense rows.

    Only two-line transactions are mined: that is the shape an import produces,
    and it is the only shape where "the other side" is unambiguous. Multi-leg
    entries — a converted book is full of them — are COUNTED and reported as
    transactions_not_mined, never filtered away in silence.

      source_account  mine transactions touching this account (a bank account);
                      the target is the OTHER side. Omitted, the target is
                      whichever side is on the INCOME STATEMENT — the ordinary
                      categorise-the-bank-activity case. A transaction with two
                      IS sides, or none, is skipped rather than guessed at.
      min_count       how many times a keyword must appear to be called a rule
      min_share       how concentrated it must be (0.80 = 4 of 5 to one account)
      include_weak    also return the ones that fall short, marked 'suggestion'

    JUDGEMENT STAYS WITH THE PERSON. This returns proposals and shows its work —
    the competing accounts and their counts. Writing them is a separate call.
    """
    keyword_of = _extract_rule_keyword
    stypes = statement_type_map() if not source_account else {}
    src = None
    if source_account:
        src = get_account_by_name(source_account)
        if not src:
            raise ValueError(f"Account not found: {source_account}")

    sql = """
        WITH two AS (
            SELECT l.transaction_id AS tid
            FROM lines l JOIN transactions t ON t.id = l.transaction_id
            WHERE 1=1 {dw}
            GROUP BY l.transaction_id HAVING COUNT(*) = 2
        )
        SELECT t.id AS tid, t.description AS txn_desc,
               l.description AS line_desc, l.amount AS amount, a.name AS acct
        FROM two JOIN transactions t ON t.id = two.tid
        JOIN lines l ON l.transaction_id = t.id
        JOIN accounts a ON a.id = l.account_id
        ORDER BY t.id"""
    dw, params = '', []
    if date_from: dw += ' AND t.date >= ?'; params.append(date_from)
    if date_to:   dw += ' AND t.date <= ?'; params.append(date_to)

    with get_db() as db:
        rows = db.execute(sql.format(dw=dw), params).fetchall()

    # Pair the two legs back up, then decide which side is the TARGET.
    # What we are NOT mining has to be COUNTED, not filtered away in silence:
    # a converted book carries grouped multi-leg entries, and "scanned 4,000"
    # reads as complete when it was 4,000 of 12,000.
    with get_db() as db:
        legs = db.execute("""
            SELECT n, COUNT(*) c FROM (
                SELECT l.transaction_id, COUNT(*) n
                FROM lines l JOIN transactions t ON t.id = l.transaction_id
                WHERE 1=1 {dw} GROUP BY l.transaction_id) GROUP BY n""".format(dw=dw),
            params).fetchall()
    multi_leg = sum(r['c'] for r in legs if r['n'] != 2)

    tally, sums, scanned, skipped = {}, {}, 0, {
        'no_keyword': 0, 'ambiguous_side': 0, 'suspense': 0, 'not_source': 0,
        'multi_leg_not_mined': multi_leg}
    pairs = {}
    for r in rows:
        pairs.setdefault(r['tid'], []).append(r)

    for tid, legs in pairs.items():
        if len(legs) != 2:
            continue
        scanned += 1
        if src:
            tgt = [l for l in legs if l['acct'] != src['name']]
            if len(tgt) != 1 or all(l['acct'] != src['name'] for l in legs):
                skipped['not_source'] += 1
                continue
            leg = tgt[0]
        else:
            is_legs = [l for l in legs if stypes.get(l['acct']) == 'IS']
            if len(is_legs) != 1:
                skipped['ambiguous_side'] += 1
                continue
            leg = is_legs[0]
        if leg['acct'].upper() == 'EX.SUSP':
            skipped['suspense'] += 1
            continue
        kw = keyword_of(leg['line_desc'] or leg['txn_desc'] or '')
        if not kw:
            skipped['no_keyword'] += 1
            continue
        tally.setdefault(kw, {}).setdefault(leg['acct'], 0)
        tally[kw][leg['acct']] += 1
        sums[kw] = sums.get(kw, 0) + abs(leg['amount'])

    proposals = []
    for kw, accts in tally.items():
        total = sum(accts.values())
        ranked = sorted(accts.items(), key=lambda kv: (-kv[1], kv[0]))
        top_acct, top_n = ranked[0]
        share = top_n / total if total else 0
        if top_n >= min_count and share >= min_share:
            verdict = 'rule'
        elif total >= 2 and share >= 0.50:
            verdict = 'suggestion'
        else:
            verdict = 'noise'
        if verdict == 'noise' or (verdict == 'suggestion' and not include_weak):
            continue
        proposals.append({
            'keyword': kw,
            'account': top_acct,
            'count': top_n,
            'seen': total,
            'share': round(share, 3),
            'total_cents': sums.get(kw, 0),
            'verdict': verdict,
            'covered_by_existing': _rule_already_exists(kw),
            'competing': [{'account': a, 'count': n} for a, n in ranked[1:6]],
        })

    proposals.sort(key=lambda p: (-p['count'], -p['share'], p['keyword']))
    dropped = len(proposals) - limit if len(proposals) > limit else 0
    return {
        'source_account': src['name'] if src else '',
        'basis': 'the other side of every two-line entry on ' + src['name']
                 if src else 'the income-statement side of every two-line entry',
        'window': {'from': date_from or '', 'to': date_to or ''},
        'transactions_scanned': scanned,
        'transactions_not_mined': multi_leg,
        'keywords_found': len(tally),
        'proposals': proposals[:limit],
        'not_listed': dropped,
        'skipped': skipped,
        'thresholds': {'min_count': min_count, 'min_share': min_share},
    }


def create_rules_from_history(accepted, priority=5, notes='learned from history'):
    """Write the proposals a PERSON accepted. The other half of
    learn_rules_from_history — deliberately separate, because accepting a rule
    is judgement and mining for one is not.

    accepted: [{'keyword':.., 'account':.., 'tax_code':..(optional)}, ...]
    Refuses an unknown account and a keyword an existing rule already covers,
    naming each — a rule pointing nowhere silently sends money to suspense.
    """
    if not accepted:
        raise ValueError("Nothing accepted. Run learn_rules_from_history first "
                         "and pass the proposals a person approved.")
    written, refused = [], []
    for a in accepted:
        kw = (a.get('keyword') or '').strip()
        acct_name = (a.get('account') or '').strip().upper()
        tax = (a.get('tax_code') or '').strip()
        if not kw or not acct_name:
            refused.append({'keyword': kw, 'reason': 'keyword and account are both required'})
            continue
        acct = get_account_by_name(acct_name)
        if not acct:
            refused.append({'keyword': kw, 'reason': f"no account '{acct_name}'"})
            continue
        if acct['account_type'] != 'posting':
            refused.append({'keyword': kw, 'reason': f"'{acct_name}' is a total account — you cannot post to it"})
            continue
        if _rule_already_exists(kw):
            refused.append({'keyword': kw, 'reason': 'an existing rule already covers this keyword'})
            continue
        save_import_rule(None, kw, acct_name, tax, priority, notes)
        written.append({'keyword': kw, 'account': acct_name, 'tax_code': tax})
    return {'written': written, 'refused': refused,
            'counts': {'written': len(written), 'refused': len(refused)}}


def reclassify_suspense(txn_id, target_account_name, tax_code=''):
    """Reclassify a suspense transaction to the correct account in-place.

    Args:
        txn_id: Transaction ID to reclassify
        target_account_name: Account name to reclassify to (e.g. 'EX.OFFICE')
        tax_code: Optional tax code (e.g. 'G5'). Splits amount into net + tax.

    Returns:
        dict with: txn_id, old_account, new_account, amount_cents, amount_display,
        tax_applied, tax_amount_cents, net_amount_cents, rule_created, rule_keyword, warning
    """
    if target_account_name.upper() == 'EX.SUSP':
        raise ValueError("Cannot reclassify to EX.SUSP — that's a no-op.")

    txn, lines = get_transaction(txn_id)
    if not txn:
        raise ValueError(f"Transaction {txn_id} not found.")
    if len(lines) != 2:
        raise ValueError(
            f"Transaction has {len(lines)} lines — expected 2. "
            "Use update_transaction() directly for complex reclassifications.")

    # Find the EX.SUSP line and the bank line
    susp_line = bank_line = None
    for line in lines:
        if line['account_name'].upper() == 'EX.SUSP':
            susp_line = line
        else:
            bank_line = line
    if not susp_line:
        raise ValueError(f"Transaction {txn_id} has no EX.SUSP line — not a suspense transaction.")
    if not bank_line:
        raise ValueError(f"Transaction {txn_id} has no bank line.")

    # Resolve target account
    target_acct = get_account_by_name(target_account_name)
    if not target_acct:
        raise ValueError(f"Account '{target_account_name}' not found.")

    susp_amount = susp_line['amount']  # signed cents
    line_desc = susp_line['description'] or ''

    # Preserve bank line flags
    bank_tuple = (bank_line['account_id'], bank_line['amount'], bank_line['description'] or '',
                  bank_line['reconciled'], bank_line['doc_on_file'])

    # Build new lines
    tax_applied = ''
    tax_amount_cents = 0
    net_amount_cents = susp_amount

    if tax_code:
        tc = get_tax_code(tax_code)
        # Bank credit = money out = expense = ITC paid; bank debit = collected
        sp = tax_split(susp_amount, tc, 'paid' if bank_line['amount'] < 0 else 'collected') if tc else None
        if sp:
            sign = 1 if susp_amount > 0 else -1
            net_signed = sp['net'] * sign
            tax_signed = sp['tax'] * sign
            tax_acct_name = sp['tax_account']
            tax_acct = get_account_by_name(tax_acct_name)
            if not tax_acct:
                raise ValueError(f"Tax account '{tax_acct_name}' not found.")

            new_lines = [
                bank_tuple,
                (target_acct['id'], net_signed, line_desc, 0, 0),
                (tax_acct['id'], tax_signed, line_desc, 0, 0),
            ]
            tax_applied = tax_code
            tax_amount_cents = tax_signed
            net_amount_cents = net_signed
        else:
            # Tax code exists but rate is 0 (exempt) — no split
            new_lines = [
                bank_tuple,
                (target_acct['id'], susp_amount, line_desc, 0, 0),
            ]
    else:
        new_lines = [
            bank_tuple,
            (target_acct['id'], susp_amount, line_desc, 0, 0),
        ]

    # Update transaction in place
    try:
        update_transaction(txn_id, txn['date'], txn['reference'] or '', txn['description'] or '', new_lines)
    except ValueError as e:
        if 'lock date' in str(e).lower():
            raise ValueError(f"Cannot reclassify: transaction is in a locked period.")
        raise

    # Auto-rule learning
    rule_created = False
    rule_keyword = ''
    txn_desc = txn['description'] or ''
    candidate = _extract_rule_keyword(txn_desc)
    if candidate and not _rule_already_exists(candidate):
        save_import_rule(None, candidate, target_account_name, tax_code, 0, 'auto')
        rule_created = True
        rule_keyword = candidate

    # Check if target account is on a report
    warning = ''
    rpt = find_report_for_account(target_acct['id'])
    if not rpt:
        warning = f"{target_account_name} is not on any report. Add it to IS so it appears on reports."

    return {
        'txn_id': txn_id,
        'old_account': 'EX.SUSP',
        'new_account': target_account_name,
        'amount_cents': susp_amount,
        'amount_display': f"{abs(susp_amount)/100:,.2f}",
        'tax_applied': tax_applied,
        'tax_amount_cents': tax_amount_cents,
        'net_amount_cents': net_amount_cents,
        'rule_created': rule_created,
        'rule_keyword': rule_keyword,
        'warning': warning,
    }


def batch_reclassify_suspense(items):
    """Reclassify multiple suspense transactions.

    Args:
        items: list of dicts, each with:
            - txn_id: int
            - target_account: str
            - tax_code: str (optional, default '')

    Returns:
        dict with: processed, failed, rules_created, results
    """
    processed = failed = rules_created = 0
    results = []
    for item in items:
        try:
            r = reclassify_suspense(
                item['txn_id'],
                item['target_account'],
                item.get('tax_code', '')
            )
            processed += 1
            if r['rule_created']:
                rules_created += 1
            results.append(r)
        except (ValueError, Exception) as e:
            failed += 1
            results.append({
                'txn_id': item.get('txn_id'),
                'error': str(e),
            })
    return {
        'processed': processed,
        'failed': failed,
        'rules_created': rules_created,
        'results': results,
    }

# ─── Formatting ───────────────────────────────────────────────────
def fmt_amount(cents):
    if cents == 0: return '—'
    neg = cents < 0; c = abs(cents)
    s = f"{c // 100:,}.{c % 100:02d}"
    return f"({s})" if neg else s

def fmt_amount_plain(cents):
    if cents == 0: return '0.00'
    neg = cents < 0; c = abs(cents)
    s = f"{c // 100:,}.{c % 100:02d}"
    return f"-{s}" if neg else s

def parse_amount(s):
    """Parse a money string to integer cents. Accepts commas, $, parentheses or a
    trailing '-' for negatives. Raises ValueError on malformed strings ('1.2.3',
    '--5') instead of silently guessing — an import surfaces that as a row error,
    which beats posting wrong money. 3+ decimals round half-up (1.005 → 1.01)."""
    s = str(s).strip().replace(',', '').replace('$', '').replace('−', '-')
    neg = False
    if s.startswith('(') and s.endswith(')'): neg = True; s = s[1:-1]
    if s.startswith('-'): neg = not neg; s = s[1:]
    if s.endswith('-'): neg = not neg; s = s[:-1]
    s = s.strip()
    if not s: return 0
    if not _re.match(r'^(?:\d+\.?\d*|\.\d+)$', s):
        raise ValueError(f"Not a valid amount: '{s}'")
    from decimal import Decimal, ROUND_HALF_UP
    cents = int((Decimal(s) * 100).quantize(Decimal('1'), rounding=ROUND_HALF_UP))
    return -cents if neg else cents

def normalize_date(s, fmt='auto'):
    """THE date reader, for every door (v185: the browser carried its own,
    app._parse_date, and the two disagreed: '05/06/55' was 2055 at the CLI and
    1955 in the browser; '31/12/2025' read only at the CLI, '2025.12.31' only
    in the browser). Returns YYYY-MM-DD, or None when the string is not a date —
    callers report that as a bad row, so guessing here is worse than failing.

    fmt: 'auto', or the file's own order for numeric dates: 'MDY', 'DMY',
    'YMD'. In auto, nn/nn/yyyy is month-first, and day-first only when
    month-first is impossible (31/12/2025). Two-digit years: 00-68 = 2000s,
    69-99 = 1900s (Python's rule, the one the agent doors always used).
    Handles ISO with - / . separators, YYYYMMDD (OFX, plausible years only),
    spelled-out months, and spreadsheet timestamps."""
    s = str(s or '').strip().strip('"').strip("'")
    if not s or s.lower() in ('none', 'nat', 'null'):
        return None
    # Drop a trailing time component: xlsx/xls cells and some bank exports
    # carry one ("2026-07-16 00:00:00", "7/16/2026 2:30 PM").
    m = _re.match(r'^(.*?)[ T]\d{1,2}:\d{2}(?::\d{2})?(?:\.\d+)?\s*(?:[AaPp]\.?[Mm]\.?)?$', s)
    if m and m.group(1).strip():
        s = m.group(1).strip()

    def ok(y, mo, d):
        try:
            return date(y, mo, d).strftime('%Y-%m-%d')
        except ValueError:
            return None

    def year(y):
        return y if y >= 100 else (2000 + y if y <= 68 else 1900 + y)

    # yyyy-mm-dd, yyyy/mm/dd, yyyy.mm.dd
    m = _re.match(r'^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$', s)
    if m:
        return ok(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    # YYYYMMDD[HHMMSS] (OFX). Only a plausible year: "06012025" (an 8-digit
    # MMDDYYYY) used to be sliced into the year 0601.
    if len(s) >= 8 and s[:8].isdigit() and 1950 <= int(s[:4]) <= 2099:
        return ok(int(s[:4]), int(s[4:6]), int(s[6:8]))
    # nn/nn/nn[nn] with - / . separators: the order is the file's
    m = _re.match(r'^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$', s)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), year(int(m.group(3)))
        if fmt == 'DMY':
            return ok(y, b, a)
        if fmt == 'YMD':                     # yy/mm/dd
            return ok(year(a), b, int(m.group(3))) if len(m.group(3)) == 2 else None
        return ok(y, a, b) or (ok(y, b, a) if fmt == 'auto' else None)
    # spelled-out months: 16-Jul-26, 31 May 2025, May 31, 2025, 2025 May 31
    for f in ('%d-%b-%y', '%d-%b-%Y', '%d %b %Y', '%d %b %y', '%d/%b/%Y', '%d.%b.%Y',
              '%d-%B-%y', '%d-%B-%Y', '%d %B %Y', '%d %B %y',
              '%b %d, %Y', '%B %d, %Y', '%b %d %Y', '%B %d %Y', '%b-%d-%Y', '%b-%d-%y',
              '%Y-%b-%d', '%Y %b %d', '%Y %B %d'):
        try:
            return datetime.strptime(s, f).strftime('%Y-%m-%d')
        except ValueError:
            continue
    return None


def detect_date_format(date_strings):
    """ONE reading for a whole file (v185: moved here from the browser so the
    CLI and MCP imports read a file one way too; they used to decide each row
    alone, so a day-first file could read day-first on the 31st and
    month-first on the 5th). Returns (fmt, confidence, detail); fmt is only
    meaningful for ambiguous numeric dates (MDY vs DMY). Month-name and ISO
    dates are always unambiguous."""
    import re
    if not date_strings:
        return 'MDY', 'low', 'no dates found'
    
    # Count how many parse successfully with auto
    auto_ok = sum(1 for d in date_strings if normalize_date(d, 'auto') is not None)
    
    # YMD: year comes first
    ymd_count = sum(1 for d in date_strings if re.match(r'^\d{4}[/\-.]', str(d)))
    if ymd_count > len(date_strings) * 0.8:
        return 'YMD', 'high', f'{ymd_count}/{len(date_strings)} start with 4-digit year'
    
    # Month names are unambiguous
    month_count = sum(1 for d in date_strings if re.search(r'[A-Za-z]{3,}', str(d)))
    if month_count > len(date_strings) * 0.8:
        return 'auto', 'high', f'month names detected — dates are unambiguous ({auto_ok}/{len(date_strings)} parsed OK)'
    
    # MDY vs DMY: check if first or second component > 12
    firsts, seconds = [], []
    for d in date_strings:
        m = re.match(r'^(\d{1,2})[/\-.](\d{1,2})[/\-.]', str(d))
        if m:
            firsts.append(int(m.group(1)))
            seconds.append(int(m.group(2)))
    
    if not firsts:
        return 'MDY', 'low', 'could not parse date components'
    
    first_over_12 = any(v > 12 for v in firsts)
    second_over_12 = any(v > 12 for v in seconds)
    
    if first_over_12 and not second_over_12:
        return 'DMY', 'high', f'first component goes up to {max(firsts)} (must be day)'
    if second_over_12 and not first_over_12:
        return 'MDY', 'high', f'second component goes up to {max(seconds)} (must be day)'
    
    return 'MDY', 'ambiguous', 'all values ≤ 12 — could be MDY or DMY. Defaulting to MDY (North American).'


def date_fence_error(date_str):
    """Why a transaction may not sit on this date, or '' if it may: on or
    before the lock date, or past the fiscal ceiling. THE fence for every
    path that sets a date (v185: the browser's edits and memo lines each
    carried their own copy, and the edit door had no ceiling at all)."""
    lock, words = effective_lock()
    if lock and date_str <= lock:
        return f"Date {date_str} is on or before the {words}."
    ceiling = fiscal_ceiling()
    if ceiling and date_str > ceiling:
        return (f"Date {date_str} is after the fiscal year end ({ceiling}). "
                f"Check the date, or open the next year in Options → System Fiscal Year.")
    return ''


def sniff_csv_columns(rows):
    """Find the date / description / amount columns in a bank export by looking at
    the DATA, not the header names. Returns (has_header, date_col, desc_col, amount_col)
    with -1 for anything not found.

    Header names are unreliable — a headerless export makes row 1 look like a
    header, and a description containing the word "Amount" makes a data row look
    like one. Content decides: a header row is simply a first row whose date
    column does not hold a date."""
    if not rows: return False, -1, -1, -1
    ncols = max(len(r) for r in rows[:51])

    def cells(ci, source):
        return [str(r[ci]).strip() for r in source if ci < len(r) and str(r[ci]).strip()]

    # Date column = most values that parse as a date, scored over rows 2+ so a
    # header row cannot influence the choice.
    body = rows[1:51] if len(rows) > 1 else rows[:1]
    date_col, best = -1, 0
    for ci in range(ncols):
        score = sum(1 for v in cells(ci, body) if normalize_date(v))
        if score > best: best, date_col = score, ci
    if date_col < 0: return True, -1, -1, -1

    row0 = rows[0]
    has_header = not (date_col < len(row0) and normalize_date(str(row0[date_col]).strip()))
    body = rows[1:51] if has_header else rows[:51]

    # Amount column: mostly numeric and not constant (rules out account/card
    # numbers). Prefer a column carrying negatives over a running balance.
    amount_col, amount_key = -1, None
    for ci in range(ncols):
        if ci == date_col: continue
        vals = cells(ci, body)
        if not vals: continue
        nums = []
        for v in vals:
            try: nums.append(float(v.replace(',', '').replace('$', '')))
            except ValueError: pass
        if len(nums) < len(vals) * 0.8 or len(set(nums)) < 2: continue
        key = (any(n < 0 for n in nums), any(abs(n) % 1 for n in nums), -ci)
        if amount_key is None or key > amount_key:
            amount_key, amount_col = key, ci

    # Description column: the wordiest remaining column.
    desc_col, best_len = -1, 0.0
    for ci in range(ncols):
        if ci in (date_col, amount_col): continue
        vals = cells(ci, body)
        if not vals: continue
        wordy = [v for v in vals if any(ch.isalpha() for ch in v)]
        if len(wordy) < len(vals) * 0.5: continue
        avg = sum(len(v) for v in wordy) / len(vals)
        if avg > best_len: best_len, desc_col = avg, ci

    return has_header, date_col, desc_col, amount_col

def _ofx_sgml_to_xml(content):
    """Convert OFX SGML to valid XML by closing unclosed tags."""
    import re
    # Container/aggregate tags that wrap children — do NOT self-close these
    aggregates = {
        'OFX', 'SIGNONMSGSRSV1', 'SONRS', 'STATUS', 'FI',
        'BANKMSGSRSV1', 'STMTTRNRS', 'STMTRS', 'BANKACCTFROM',
        'BANKTRANLIST', 'STMTTRN', 'LEDGERBAL', 'AVAILBAL',
        'CREDITCARDMSGSRSV1', 'CCSTMTTRNRS', 'CCSTMTRS', 'CCACCTFROM',
    }
    agg_lower = {t.lower() for t in aggregates}

    def close_tags(match):
        tag = match.group(1)
        value = match.group(2).strip()
        if tag.lower() in agg_lower:
            return match.group(0)  # leave aggregates alone
        return f"<{tag}>{value}</{tag}>"

    # Match <TAG>value where value is non-empty text (not starting with <)
    return re.sub(r'<([A-Za-z0-9_.]+)>([^<\r\n]+)', close_tags, content)

def parse_ofx(file_path):
    """Parse an OFX/QBO file and return a list of row dicts for import_rows().

    Each dict has: date, description, amount_cents, reference (FITID).
    Uses stdlib only (xml.etree.ElementTree).
    """
    import xml.etree.ElementTree as ET

    with open(file_path, 'r', encoding='utf-8', errors='replace') as f:
        content = f.read()

    # Strip OFX headers (everything before <OFX>)
    idx = content.upper().find('<OFX>')
    if idx < 0:
        raise ValueError("Not a valid OFX file: no <OFX> tag found")
    content = content[idx:]

    # Try parsing as valid XML first, then fall back to SGML conversion
    root = None
    for attempt_content in [content, _ofx_sgml_to_xml(content)]:
        for suffix in ['', '</OFX>']:
            try:
                root = ET.fromstring(attempt_content + suffix)
                break
            except ET.ParseError:
                continue
        if root is not None:
            break
    if root is None:
        raise ValueError("Cannot parse OFX file: invalid XML/SGML structure")

    # Find all STMTTRN elements (works for both bank and credit card statements)
    transactions = root.iter('STMTTRN')

    rows = []
    for txn in transactions:
        dt_el = txn.find('DTPOSTED')
        amt_el = txn.find('TRNAMT')
        name_el = txn.find('NAME')
        memo_el = txn.find('MEMO')
        fitid_el = txn.find('FITID')

        if dt_el is None or amt_el is None:
            continue

        # Build description from NAME + MEMO
        name = (name_el.text or '').strip() if name_el is not None else ''
        memo = (memo_el.text or '').strip() if memo_el is not None else ''
        if memo and memo.lower() != name.lower():
            description = f"{name} — {memo}" if name else memo
        else:
            description = name or memo

        if not description:
            continue

        amount_cents = parse_amount(amt_el.text)
        fitid = (fitid_el.text or '').strip() if fitid_el is not None else ''

        rows.append({
            'date': (dt_el.text or '').strip(),
            'description': description,
            'amount_cents': amount_cents,
            'reference': fitid,
        })

    if not rows:
        raise ValueError("No transactions found in OFX file")

    return rows

class ImportRefused(ValueError):
    """An import that did not go in, with everything an agent needs to fix it:
    .problems (rows that cannot post), .likely_duplicates (when the bank does
    not tie), .difference (cents, display sign), .summary (what WOULD have
    happened). Still a ValueError, so every existing caller's refusal path
    catches it."""
    def __init__(self, message, problems=(), likely_duplicates=(), difference=None,
                 summary=None):
        super().__init__(message)
        self.problems = list(problems)
        self.likely_duplicates = list(likely_duplicates)
        self.difference = difference
        self.summary = dict(summary or {})


def csv_bank_rows(rows_raw, gl=False):
    """THE CSV reader for the CLI and MCP import doors (they each carried a copy).

    Bank file (gl=False): Date, Description, Amount, or Date, Description,
    Debit, Credit (debit - credit), or a multi-column bank export
    (normalize_csv). GL file (gl=True): Date, Description, Amount, CrossAccount.
    Positive = money INTO the account. Returns (rows, problems, repairs):
    rows [{'row', 'date', 'description', 'amount_cents'[, 'cross_account']}],
    problems [{'row', 'reason'}] for lines that cannot be read at all."""
    rows, problems, repairs = [], [], []
    if gl:
        has_header = bool(rows_raw) and any(
            h.strip().lower() in ('date', 'description', 'amount', 'crossaccount', 'cross_account')
            for h in rows_raw[0])
        data_rows = rows_raw[1:] if has_header else rows_raw
    else:
        has_header, data_rows, repairs = normalize_csv(rows_raw)
    for row_num, row in enumerate(data_rows, start=2 if has_header else 1):
        need = 4 if gl else 3
        if len(row) < need:
            problems.append({'row': row_num, 'reason': f"Need {need} columns, got {len(row)}"})
            continue
        desc = str(row[1]).strip()
        if not desc:
            problems.append({'row': row_num, 'reason': 'Missing description'})
            continue
        try:
            if not gl and len(row) >= 4 and (str(row[2]).strip() or str(row[3]).strip()):
                dr = parse_amount(row[2]) if str(row[2]).strip() else 0
                cr = parse_amount(row[3]) if str(row[3]).strip() else 0
                amount = dr - cr
            else:
                amount = parse_amount(row[2])
        except ValueError:
            shown = '/'.join(str(x).strip() for x in row[2:4 if not gl else 3])
            problems.append({'row': row_num, 'reason': f"Bad amount '{shown}'"})
            continue
        r = {'row': row_num, 'date': str(row[0]).strip(), 'description': desc,
             'amount_cents': amount}
        if gl:
            r['cross_account'] = str(row[3]).strip()
            if not r['cross_account']:
                problems.append({'row': row_num, 'reason': 'Missing cross-account'})
                continue
            if len(row) >= 5 and str(row[4]).strip():
                r['tax_code'] = str(row[4]).strip()
        rows.append(r)
    return rows, problems, repairs


def _dup_key(date_str, amount, desc):
    return (date_str, amount, ' '.join(str(desc or '').upper().split()))


def plan_import(account_id, rows):
    """Work out, WITHOUT posting, what a bank/GL file would post and every
    reason it cannot. Rows: [{'date', 'description', 'amount_cents'[,
    'reference'][, 'cross_account'][, 'row']}]. With 'cross_account' the row is
    pre-categorised (a GL file); without, the import rules decide and an
    unmatched row goes to suspense.

    Not problems (the row is simply not a new bank transaction): a zero amount,
    and a bank id (OFX FITID / reference) already in the books or repeated in
    the file. Everything else that stops a row is a problem, and ONE problem
    refuses the whole file (import_bank_rows)."""
    acct = get_account(account_id)
    if not acct:
        raise ValueError(f"Account not found: id {account_id}")
    lock, _words = effective_lock()
    ceiling = fiscal_ceiling()
    from collections import Counter
    on_books, refs = Counter(), set()
    with get_db() as db:
        for r in db.execute("SELECT t.date, t.reference, t.description, l.amount FROM lines l "
                            "JOIN transactions t ON l.transaction_id = t.id "
                            "WHERE l.account_id = ?", (account_id,)):
            on_books[_dup_key(r['date'], r['amount'], r['description'])] += 1
            if r['reference'] and r['reference'].strip():
                refs.add(r['reference'].strip())
    in_file = Counter()
    susp = get_account_by_name('EX.SUSP')
    out = {'txns': [], 'problems': [], 'notes': [], 'likely_duplicates': [],
           'to_suspense': 0, 'fitid_skipped': 0, 'zero_skipped': 0, 'rows_read': len(rows),
           'date_from': '', 'date_to': '', 'net_cents': 0}
    fmt = detect_date_format([r.get('date', '') for r in rows])[0]
    for i, row in enumerate(rows, start=1):
        rn = row.get('row', i)
        date_str = normalize_date(row.get('date', ''), fmt)
        desc = str(row.get('description') or '').strip()
        amt = row.get('amount_cents', 0)
        ref = str(row.get('reference') or '').strip()
        if not desc:
            out['problems'].append({'row': rn, 'reason': 'Missing description'}); continue
        if not date_str:
            out['problems'].append({'row': rn, 'reason': f"Bad date '{row.get('date', '')}'"}); continue
        if lock and date_str <= lock:
            out['problems'].append({'row': rn, 'reason': f'Before lock date {lock}'}); continue
        if ceiling and date_str > ceiling:
            out['problems'].append({'row': rn, 'reason': f'After fiscal year end {ceiling}'}); continue
        if not amt:
            out['zero_skipped'] += 1; continue
        if ref and ref in refs:
            out['fitid_skipped'] += 1; continue
        key = _dup_key(date_str, amt, desc)
        if on_books[key]:
            on_books[key] -= 1
            out['likely_duplicates'].append({'row': rn, 'date': date_str, 'amount_cents': amt,
                                             'description': desc, 'why': 'already in the books'})
        elif in_file[key]:
            out['likely_duplicates'].append({'row': rn, 'date': date_str, 'amount_cents': amt,
                                             'description': desc, 'why': 'repeated in this file'})
        in_file[key] += 1
        if 'cross_account' in row:
            target = get_account_by_name(row['cross_account'])
            if not target:
                out['problems'].append({'row': rn, 'reason': f"Cross-account '{row['cross_account']}' not found"})
                continue
            tax_code = str(row.get('tax_code') or '').strip()
            tax_info = None
            if tax_code:
                tc = get_tax_code(tax_code)
                if not tc:
                    out['problems'].append({'row': rn, 'reason': f"Tax code '{tax_code}' not found"})
                    continue
                sp = tax_split(amt, tc, _tax_side_for_account(target, -amt))
                if sp:
                    tax_info = {'net': sp['net'], 'tax': sp['tax'], 'tax_acct': sp['tax_account']}
                    tax_code = tc['id']
        else:
            matched, tax_code, tax_info = apply_rules(desc, amt)
            target = get_account_by_name(matched)
            if not target:
                # A rule pointing at a dead account must not DROP the row: it
                # lands in suspense, visibly (money always arrives; a human
                # clears it). Said in the notes, counted as suspense.
                if not susp:
                    out['problems'].append({'row': rn, 'reason': f"Rule account '{matched}' not found and no EX.SUSP to fall back to"})
                    continue
                out['notes'].append({'row': rn, 'reason': f"Rule account '{matched}' not found — posted to EX.SUSP instead"})
                target, tax_info = susp, None
            if susp and target['id'] == susp['id']:
                out['to_suspense'] += 1
        if target['account_type'] == 'total':
            out['problems'].append({'row': rn, 'reason': f"{target['name']} is a total account; a row cannot post to it"})
            continue
        if tax_info and tax_info.get('tax'):
            tax_acct = get_account_by_name(tax_info['tax_acct'])
            if not tax_acct:
                # v183: this used to post the GROSS to the expense, GST split
                # silently dropped. A broken tax code stops the file instead.
                out['problems'].append({'row': rn, 'reason': f"Tax code {tax_code} posts to "
                                        f"'{tax_info['tax_acct']}', which is not in the chart"})
                continue
            net, tax = tax_info['net'], tax_info['tax']
            if amt < 0:
                lines = [(target['id'], net, desc), (tax_acct['id'], tax, f"{tax_code} on {desc[:30]}"),
                         (account_id, -(net + tax), desc)]
            else:
                lines = [(account_id, net + tax, desc), (target['id'], -net, desc),
                         (tax_acct['id'], -tax, f"{tax_code} on {desc[:30]}")]
        elif amt < 0:
            lines = [(target['id'], -amt, desc), (account_id, amt, desc)]
        else:
            lines = [(account_id, amt, desc), (target['id'], -amt, desc)]
        out['txns'].append((date_str, ref, desc, lines))
        out['net_cents'] += amt
        if ref:
            refs.add(ref)
        out['date_from'] = min(out['date_from'] or date_str, date_str)
        out['date_to'] = max(out['date_to'], date_str)
    return out


class _DryRun(Exception):
    pass


def import_bank_rows(account_id, rows, expect=None, as_of=None, dry_run=False,
                     problems=(), prefix='imp'):
    """THE import door for the CLI and MCP (v183). All or nothing:

      1. plan_import works out every row first. ONE problem (bad date, locked
         or past year-end, missing account, broken tax code) refuses the whole
         file: ImportRefused naming every problem row, NOTHING posted.
      2. Every transaction posts as ONE database transaction, tagged as one
         batch (list_import_batches / delete_import_batch undo it whole).
      3. expect (cents, the statement's closing balance as the statement shows
         it: positive = the account's normal side, so money in the bank, or a
         card balance owing) is checked INSIDE that transaction, as at `as_of`
         (default: the file's last date). No tie = rolled back, ImportRefused
         with the difference and the rows that look like duplicates. The bank
         tie is the gate: duplicates show up as a bank that
         does not tie, so no duplicate rule can refuse a real pair of
         identical coffees.
      4. dry_run: all of the above, then rolled back. The summary says what
         would have happened, including whether it ties.

    problems: rows a caller could not even read (csv_bank_rows) — they refuse
    the file the same way. Returns the summary dict."""
    acct = get_account(account_id)
    plan = plan_import(account_id, rows)
    bad = list(problems) + plan['problems']
    sign = 1 if acct['normal_balance'] == 'D' else -1
    summary = {'account': acct['name'], 'rows_read': plan['rows_read'] + len(problems),
               'posted': 0, 'batch': None, 'to_suspense': plan['to_suspense'],
               'fitid_skipped': plan['fitid_skipped'], 'zero_skipped': plan['zero_skipped'],
               'notes': plan['notes'], 'date_from': plan['date_from'], 'date_to': plan['date_to'],
               'dry_run': bool(dry_run), 'expected': expect, 'tied': None,
               'possible_duplicates': plan['likely_duplicates']}
    if bad:
        bad.sort(key=lambda p: p['row'])
        raise ImportRefused(
            f"{len(bad)} of {summary['rows_read']} row(s) cannot go in, so NOTHING was "
            f"posted: " + '; '.join(f"row {p['row']}: {p['reason']}" for p in bad[:8])
            + (f"; ... and {len(bad) - 8} more" if len(bad) > 8 else ''),
            problems=bad, summary=summary)
    if not plan['txns']:
        raise ImportRefused(
            f"Nothing new in this file ({summary['rows_read']} row(s): "
            f"{plan['fitid_skipped']} already in the books by bank id, "
            f"{plan['zero_skipped']} zero). Nothing was posted.", summary=summary)
    as_of = normalize_date(as_of) if as_of else plan['date_to']
    summary['as_of'] = as_of
    try:
        with get_db() as db:
            batch, ids = _post_batch_db(db, plan['txns'], prefix)
            raw = db.execute("SELECT COALESCE(SUM(l.amount), 0) FROM lines l "
                             "JOIN transactions t ON t.id = l.transaction_id "
                             "WHERE l.account_id = ? AND t.date <= ?",
                             (account_id, as_of)).fetchone()[0]
            summary.update(batch=batch, posted=len(ids), balance=raw * sign)
            if expect is not None:
                summary['tied'] = raw * sign == expect
                if not summary['tied']:
                    diff = raw * sign - expect
                    likely = plan['likely_duplicates']
                    exact = bool(likely) and sum(d['amount_cents'] for d in likely) * sign == diff
                    summary.update(batch=None, posted=0)
                    raise ImportRefused(
                        f"The bank does not tie, so NOTHING was posted. {acct['name']} at "
                        f"{as_of} would be {fmt_amount_plain(raw * sign)}; the statement "
                        f"says {fmt_amount_plain(expect)}; off by {fmt_amount_plain(diff)}."
                        + (f" {len(likely)} row(s) match a transaction already in the books "
                           f"or earlier in this file (same date, description and amount)"
                           + (", and together they are EXACTLY the difference" if exact else '')
                           + ": " + '; '.join(f"row {d['row']} {d['date']} "
                                              f"{fmt_amount_plain(d['amount_cents'])} {d['description'][:40]}"
                                              for d in likely[:8])
                           + ". If they are duplicates, take them out of the file and run it again."
                           if likely else
                           " No row matches anything already in the books: check the file "
                           "covers the whole statement, and the closing balance and date."),
                        likely_duplicates=likely, difference=diff, summary=summary)
            if dry_run:
                raise _DryRun()
    except _DryRun:
        summary['batch'] = None              # rolled back: nothing was posted
    return summary


# ─── Report Chain Validation ──────────────────────────────────────
# ─── Check Books: one question, one answer ─────────────────────────
# Correctness should be visible and checkable in one call: the PROOF chip
# verifies balance continuously, quick_check checks SQLite integrity on open,
# and check_books audits everything that can be wrong or outstanding.
# in them, answered in one call for a person or an agent.
#
# Three states, and the difference matters:
#   error      the books are WRONG. Fix this before doing anything else.
#   attention  real work outstanding. Not a fault — a to-do.
#   ok         nothing to say.
CHECK_ERROR, CHECK_ATTENTION, CHECK_OK = 'error', 'attention', 'ok'


SUSPENSE_WORDS = ('SUSPENSE', 'UNCATEGORI', 'UNCLASSIFIED', 'UNIDENTIFIED',
                  'ASK MY ACCOUNTANT')

def suspense_accounts():
    """Every posting account that is a suspense account: EX.SUSP, plus any whose
    NAME or DESCRIPTION says so (a converted book brings its own). One list —
    check_books and anything gating on "suspense zero" read it here."""
    out = []
    for a in get_accounts():
        if a['account_type'] != 'posting':
            continue
        name = (a['name'] or '').upper()
        text = name + ' ' + (a['description'] or '').upper()
        if name == 'EX.SUSP' or '.SUSP' in name or name.startswith('SUSP') \
                or any(w in text for w in SUSPENSE_WORDS):
            out.append(a)
    return out

def check_books():
    """Everything that can be wrong with these books, or waiting in them.

    Returns {ok, errors, attention, summary, checks: [{name, status, detail}]}.
    Read-only: it opens nothing, posts nothing and heals nothing."""
    checks = []

    def add(name, status, detail=''):
        checks.append({'name': name, 'status': status, 'detail': detail})

    # 1. The file itself. Everything below is meaningless if this fails.
    try:
        # v182: integrity_check, not quick_check. quick_check skips index
        # contents, so a book with torn index pages passed it while queries
        # through that index returned wrong rows (the outside review). The
        # full check is the one that would see it; open keeps the fast one.
        with get_db() as db:
            rows = [r[0] for r in db.execute('PRAGMA integrity_check').fetchall()]
            fks = db.execute('PRAGMA foreign_key_check').fetchall()
        integrity = 'ok' if rows == ['ok'] and not fks else '; '.join(
            [r for r in rows if r != 'ok'][:5]
            + ([f'{len(fks)} row(s) point at a record that is not there '
                f'(first: {fks[0][0]} row {fks[0][1]} -> {fks[0][2]})'] if fks else []))
        add('File integrity', CHECK_OK if integrity == 'ok' else CHECK_ERROR,
            'sqlite integrity_check: ok' if integrity == 'ok' else str(integrity))
    except Exception as e:
        add('File integrity', CHECK_ERROR, str(e))

    # 2. The trial balance. Every transaction balances, so the whole file must
    #    sum to zero — this is the PROOF line, asked as a question.
    with get_db() as db:
        proof = db.execute('SELECT COALESCE(SUM(amount),0) FROM lines').fetchone()[0]
        txns = db.execute('SELECT COUNT(*) FROM transactions').fetchone()[0]
        unbal = db.execute("""SELECT t.id, t.date, t.description, SUM(l.amount) AS off
                              FROM transactions t JOIN lines l ON l.transaction_id=t.id
                              GROUP BY t.id HAVING off != 0 LIMIT 10""").fetchall()
    add('Trial balance ties', CHECK_OK if proof == 0 else CHECK_ERROR,
        'PROOF 0.00' if proof == 0 else f'out by {fmt_amount_plain(proof)}')
    if unbal:
        add('Every transaction balances', CHECK_ERROR,
            '; '.join(f"#{r['id']} {r['date']} {r['description'][:30]} off by "
                      f"{fmt_amount_plain(r['off'])}" for r in unbal))
    else:
        add('Every transaction balances', CHECK_OK, f'{txns} transactions')

    # v182: whatever the posting door refuses, the checkup must be able to SEE.
    # A line on a total account is counted twice (once on the line, once in
    # the total built from the lines under it); the outside review put one
    # there through a browser path and check_books still said sound.
    with get_db() as db:
        on_tot = db.execute("""SELECT a.name, COUNT(*) AS n, MIN(l.transaction_id) AS first
                               FROM lines l JOIN accounts a ON a.id = l.account_id
                               WHERE a.account_type = 'total'
                               GROUP BY a.id ORDER BY a.name LIMIT 10""").fetchall()
    add('No postings on totals', CHECK_ERROR if on_tot else CHECK_OK,
        '; '.join(f"{r['name']}: {r['n']} line(s), first in #{r['first']}" for r in on_tot)
        if on_tot else 'no line sits on a total account')

    # 2b. Did opening this file REPAIR it? A silent repair to retained earnings
    #     is exactly the thing that must not be silent.
    for line in re_repair_note():
        add('Retained earnings repaired on open', CHECK_ATTENTION, line)

    # 3. Was this file ever SET UP? Empty books have nothing wrong with them,
    #    which is exactly the trap: an import that landed nothing leaves a file
    #    that passes every other check and prints a confident blank statement.
    #    "Sound" and "finished" are not the same word.
    have = {r['name'] for r in get_reports()}
    missing = [n for n in ('BS', 'IS') if n not in have]
    if missing:
        add('Set up as a client', CHECK_ERROR,
            f"no {' or '.join(missing)} report — this file has no chart of accounts. "
            f"It was opened, not created. Build it with create_starter_books "
            f"(MCP: create_books) rather than working in it.")
    elif txns == 0:
        add('Set up as a client', CHECK_ATTENTION,
            'the chart is in place but NOTHING has been posted — no opening '
            'balances and no transactions. Statements will print blank.')
    else:
        add('Set up as a client', CHECK_OK, f'{len(have)} reports, {txns} transactions')

    # 4. The report chain — do the statements actually add up to each other.
    try:
        # validate_report_chain reports its own clean bill of health as a
        # level 'ok' issue — that is a result, not something outstanding.
        LEVELS = {'error': CHECK_ERROR, 'warning': CHECK_ATTENTION, 'ok': CHECK_OK}
        for issue in validate_report_chain():
            add('Report chain', LEVELS.get(issue.get('level'), CHECK_ATTENTION),
                issue.get('message', ''))
    except Exception as e:
        add('Report chain', CHECK_ERROR, f'could not be validated: {e}')

    # 4. Suspense — the whole point of the import pipeline is that nothing is
    #    guessed; what it could not place is sitting here waiting for a human.
    #    EVERY suspense account, not just EX.SUSP. A converted book may keep
    #    its old suspense ("Suspense/Uncategorized", QBO's "Ask My Accountant")
    #    and a balance parked there must never report green.
    #    Money in suspense never reports ok.
    parked = []
    for a in suspense_accounts():
        bal = get_account_balance(a['id'])
        if bal:
            with get_db() as db:
                n = db.execute('SELECT COUNT(*) FROM lines WHERE account_id=?',
                               (a['id'],)).fetchone()[0]
            parked.append(f"{a['name']} {fmt_amount_plain(bal)} across {n} lines")
    add('Suspense cleared', CHECK_ATTENTION if parked else CHECK_OK,
        ('; '.join(parked) + ' still to classify') if parked else 'nothing parked')

    # v188 — pinned balances. Only books that use pins get the line. A pin that
    # no longer ties is attention, never an error: it is a bookkeeping aid.
    pins = get_pins()
    if pins:
        bad = [p for p in pins if p['status'] != PIN_OK]
        add('Pinned balances', CHECK_ATTENTION if bad else CHECK_OK,
            ('; '.join(f"{p['account']} {p['date']} "
                       + ('line deleted' if p['status'] == PIN_GONE
                          else f"off {fmt_amount_plain(p['diff'])}")
                       for p in bad[:5])
             + (f' (+{len(bad) - 5} more)' if len(bad) > 5 else '')
             + ' (pins <account> --off)')
            if bad else f'{len(pins)} pin(s), all tie')

    # v169 — statements print the plain-English name and never the code, so an
    # account with postings and no name would print an amount with no label.
    # An unnamed TOTAL is fine: a number under a rule is a subtotal.
    with get_db() as db:
        unnamed = [r['name'] for r in db.execute("""
            SELECT DISTINCT a.name FROM report_items ri
            JOIN accounts a ON a.id = ri.account_id
            WHERE ri.item_type = 'account' AND a.account_type = 'posting'
              AND TRIM(COALESCE(a.description,'')) = ''
              AND TRIM(COALESCE(ri.description,'')) = ''
              AND EXISTS (SELECT 1 FROM lines l WHERE l.account_id = a.id)
            ORDER BY a.name""")]
    add('Statement line names', CHECK_ATTENTION if unnamed else CHECK_OK,
        (f"{len(unnamed)} account(s) with postings print with no name: "
         + ', '.join(unnamed) + ' (editaccount to name them)') if unnamed
        else 'every account with postings has a plain-English name')

    # v170 — GIFI. A code is never forced (posting goes on uncoded), but an
    # account with money in it and no code drops off the T2 — so the checkup
    # names it, and the GIFI export refuses until it is coded. Suspense has its
    # own check above; a clearing account that nets to zero needs no code.
    susp = {a['name'] for a in suspense_accounts()}
    with get_db() as db:
        rows = db.execute("""
            SELECT a.name, a.account_type, COALESCE(a.gifi_code,'') AS gifi,
                   (SELECT COALESCE(SUM(amount),0) FROM lines WHERE account_id=a.id) AS bal
            FROM accounts a ORDER BY a.name""").fetchall()
    uncoded = [r['name'] for r in rows if r['account_type'] == 'posting'
               and not r['gifi'].strip() and r['bal'] and r['name'] not in susp]
    badcode = [f"{r['name']} {r['gifi']}" for r in rows if r['gifi'].strip()
               and r['account_type'] == 'posting' and r['bal']
               and (r['gifi'] not in GIFI_CODES or r['gifi'] in _gifi.TOTALS)]
    if uncoded or badcode:
        parts = []
        if uncoded:
            parts.append(f"{len(uncoded)} account(s) with a balance have no GIFI code: "
                         + ', '.join(uncoded))
        if badcode:
            parts.append(f"{len(badcode)} code(s) the T2 cannot use (not an item on "
                         f"the CRA list, or a CRA total): " + ', '.join(badcode))
        add('GIFI coded', CHECK_ATTENTION, '; '.join(parts) + ' (gifi <account> <code>)')
    else:
        add('GIFI coded', CHECK_OK, 'every account with a balance carries a usable GIFI code')

    # v171 — intercompany. A linked due to (from) must agree with the related
    # company's books, equal and opposite. A difference is attention, not an
    # error: a transfer in transit is a reconciling item, like a bank rec.
    for r in interco_reconcile():
        label = f"Intercompany {r['account']}"
        if r['error']:
            add(label, CHECK_ATTENTION, f"cannot check against {r['book']}: {r['error']}")
        elif r['agrees']:
            add(label, CHECK_OK, f"agrees with {r['their_account']} in {r['company']} "
                                 f"({fmt_amount_plain(r['our_balance'])})")
        else:
            add(label, CHECK_ATTENTION,
                f"differs from {r['their_account']} in {r['company']} by "
                f"{fmt_amount_plain(r['difference'])}: {len(r['unmatched_ours'])} of our "
                f"entries and {len(r['unmatched_theirs'])} of theirs unmatched "
                f"(interco {r['account']})")

    # 5. The posting window. Rows outside it are how a year quietly goes wrong.
    ceiling = fiscal_ceiling()
    if ceiling:
        after = transactions_after(ceiling)
        add('Nothing posted past the year-end', CHECK_OK if not after else CHECK_ATTENTION,
            f'ceiling {ceiling}' if not after
            else f'{after} transaction(s) dated after {ceiling}')
    lock = get_meta('lock_date', '')
    if lock:
        with get_db() as db:
            inside = db.execute('SELECT COUNT(*) FROM transactions WHERE date <= ?',
                                (lock,)).fetchone()[0]
        add('Locked period', CHECK_OK, f'{inside} transaction(s) locked on or before {lock}')
    # v168 — a locked period that was reopened is never quiet: say when, and
    # whether anything in it changed while it was open.
    for r in reopened_periods():
        if r['accepted']:
            what = (f"changed, accepted {r['accepted_at']}: {r['accepted_note']}; "
                    + (f"entries dated after {r['to_date'] or 'the start'} through {r['from_date']} "
                       f"CHANGED since the acceptance ({r['accepted_count']} then, "
                       f"{r['txn_count_now']} now)" if r['changed'] else "unchanged since"))
        else:
            what = (f"entries dated after {r['to_date'] or 'the start'} through {r['from_date']} "
                    f"CHANGED since ({r['txn_count']} then, {r['txn_count_now']} now)"
                    if r['changed'] else "nothing in that window has changed since")
        add('Locked period reopened', CHECK_ATTENTION if r['changed'] else CHECK_OK,
            f"lock moved back from {r['from_date']} to {r['to_date'] or '(none)'} on "
            f"{r['at']}{' via ' + r['via'] if r['via'] else ''}; {what}")

    # 6. Opening balances — new books with nothing brought forward.
    st = openings_state()
    add('Opening balances',
        CHECK_ATTENTION if st.get('status') == 'needed' else CHECK_OK,
        {'needed': 'no conversion posted — these books start from nothing',
         'posted': f"conversion posted {st.get('conversion_date') or ''}".strip(),
         'declined': 'client starts at zero (declined)',
         'later': 'has activity, no conversion on file'}.get(st.get('status'), str(st.get('status'))))

    # 7. Reconciliation continuity. An item dated inside a period
    #    you already reconciled, still open, was missed — the statement and the
    #    ledger have quietly stopped agreeing.
    with get_db() as db:
        rows = db.execute(f"""
            SELECT a.name,
                   MAX(CASE WHEN {REC_SQL} THEN t.date END) AS last_rec,
                   SUM(CASE WHEN NOT {REC_SQL} THEN 1 ELSE 0 END) AS open_items
            FROM lines l
            JOIN accounts a ON a.id = l.account_id
            JOIN transactions t ON t.id = l.transaction_id
            GROUP BY a.id HAVING last_rec IS NOT NULL""").fetchall()
        missed = []
        for r in rows:
            n = db.execute(f"""SELECT COUNT(*) FROM lines l
                               JOIN transactions t ON t.id=l.transaction_id
                               JOIN accounts a ON a.id=l.account_id
                               WHERE a.name=? AND t.date <= ? AND NOT {REC_SQL}""",
                           (r['name'], r['last_rec'])).fetchone()[0]
            if n:
                missed.append(f"{r['name']}: {n} item(s) on or before {r['last_rec']}")
    if rows:
        add('Reconciliation continuity', CHECK_OK if not missed else CHECK_ATTENTION,
            f'{len(rows)} account(s) reconciled' if not missed
            else 'unreconciled items inside a reconciled period — ' + '; '.join(missed))

    # 8. Accounts on no report cannot appear on a statement. Usually harmless
    #    leftovers, occasionally a real account nobody can see.
    on_report = accounts_on_any_report()          # ids, not names
    with get_db() as db:
        orphans = [r['name'] for r in db.execute(
            """SELECT a.id, a.name FROM accounts a
               WHERE a.account_type!='total'
                 AND EXISTS (SELECT 1 FROM lines l WHERE l.account_id = a.id)""").fetchall()
            if r['id'] not in on_report]
    add('Every account with postings is on a report',
        CHECK_OK if not orphans else CHECK_ATTENTION,
        'yes' if not orphans else 'off every statement: ' + ', '.join(sorted(orphans)[:10]))

    # 9. Today's snapshot.
    try:
        bs = backup_status()
        add('Snapshot on file', CHECK_ERROR if bs.get('error') else CHECK_OK,
            bs.get('note', ''))
    except Exception as e:
        add('Snapshot on file', CHECK_ERROR, str(e))

    errors = sum(1 for c in checks if c['status'] == CHECK_ERROR)
    attention = sum(1 for c in checks if c['status'] == CHECK_ATTENTION)
    if errors:
        summary = f"{errors} thing(s) WRONG with these books" + (
            f", {attention} outstanding" if attention else "")
    elif attention:
        summary = f"The books are sound. {attention} thing(s) outstanding."
    else:
        summary = "The books are sound and there is nothing outstanding."
    return {'ok': errors == 0, 'errors': errors, 'attention': attention,
            'summary': summary, 'checks': checks}


def validate_report_chain():
    """Validate the total-to chain across all reports.

    Checks:
      1. Every total report item has an account_id linked
      2. IS net-income chain reaches the perpetual RE on the BS (IS totals → NI → RE)
      3. RE is a total accumulator; RE.OB (opening) totals into it; RE.OPEN/RE.CLOSE
         are computed display-only lines (open:RE / close:RE)
      4. BS balances (Total Assets = Total L&E) and BS RE == IS Closing RE
      5. No orphan total accounts (accounts referenced by total_to but not on any report)

    Returns: list of {level: 'error'|'warning', message: str}
    """
    issues = []

    all_items = get_all_report_items()
    if not all_items:
        issues.append({'level': 'error', 'message': 'No report items found. Run create_starter_books() first.'})
        return issues

    # 1. Total items without account_id
    for it in all_items:
        if it['item_type'] == 'total' and not it['account_id']:
            rpt = it['report_id']
            issues.append({'level': 'error',
                'message': f"Total item '{it['description']}' (report {rpt}) has no account_id linked. "
                           f"It will always show zero."})

    # 2. Collect the total-to graph
    tt_fields = ['total_to_1','total_to_2','total_to_3','total_to_4','total_to_5','total_to_6']
    # Map: account_name -> set of target names
    feeds_into = {}
    all_acct_names = set()
    for it in all_items:
        name = it['acct_name'] if 'acct_name' in it.keys() else None
        if not name:
            continue
        all_acct_names.add(name)
        for ttf in tt_fields:
            target = it[ttf] if ttf in it.keys() else ''
            if target:
                feeds_into.setdefault(name, set()).add(target)
                all_acct_names.add(target)

    # 3. Check IS net-income chain reaches the perpetual RE on the BS.
    #    Perpetual model: NI/DIVPAID and the single opening account RE.OB total
    #    straight into RE; RE.OPEN/RE.CLOSE are computed display-only lines.
    bs_report = find_report_by_name('BS')
    is_report = find_report_by_name('IS')

    # RE total accumulator on the BS
    re_acct = get_account_by_name('RE')
    if not re_acct:
        issues.append({'level': 'error',
            'message': "RE total account missing. Retained earnings has no accumulator on BS."})
    elif re_acct['account_type'] != 'total':
        issues.append({'level': 'warning',
            'message': "RE is a posting account, not a total. It won't accumulate the IS net-income chain."})

    # Opening retained earnings: single posting account RE.OB totalling into RE
    re_ob = get_account_by_name('RE.OB')
    if re_ob and 'RE' not in feeds_into.get('RE.OB', set()):
        issues.append({'level': 'warning',
            'message': "RE.OB (opening retained earnings) does not total-to RE. Opening RE won't reach the BS."})

    # RE.OPEN / RE.CLOSE should be computed display lines, not posting accounts
    for nm in ('RE.OPEN', 'RE.CLOSE'):
        a = get_account_by_name(nm)
        if a and a['account_type'] == 'posting':
            issues.append({'level': 'warning',
                'message': f"{nm} is a posting account; expected a computed open:/close:RE display "
                           f"line. Open the file once to run the RE migration."})

    # NI net-income accumulator must exist
    ni_acct = get_account_by_name('NI') or get_account_by_name('NETINC')
    if not ni_acct:
        issues.append({'level': 'error',
            'message': "NI (or NETINC) total account missing. No net income accumulator."})

    # Check that at least one IS total feeds through to RE on the BS
    if is_report:
        is_items = get_report_items(is_report['id'])
        is_totals = [it['acct_name'] for it in is_items
                     if it['item_type'] == 'total' and it['acct_name']]
        # Trace from each IS total to see if it reaches RE
        def reaches(name, target, visited=None):
            if visited is None:
                visited = set()
            if name in visited:
                return False
            visited.add(name)
            targets = feeds_into.get(name, set())
            if target in targets:
                return True
            return any(reaches(t, target, visited) for t in targets)

        chain_ok = any(reaches(t, 'RE') for t in is_totals)
        if not chain_ok:
            issues.append({'level': 'error',
                'message': "IS total-to chain does not reach RE on BS. "
                           "Net income won't flow to equity. Need: IS totals → NI → RE."})

    # 4. Check BS balances
    if bs_report:
        data = compute_report_column(bs_report['id'])
        ta_bal = tle_bal = None
        for item, bal in data:
            name = item.get('acct_name')
            if name == 'TA':
                ta_bal = bal
            elif name == 'TLE' or name == 'TL':
                tle_bal = bal
        if ta_bal is not None and tle_bal is not None:
            diff = ta_bal - tle_bal
            if diff != 0:
                issues.append({'level': 'error',
                    'message': f"BS out of balance: Total Assets ({fmt_amount(ta_bal)}) != "
                               f"Liabilities & Equity ({fmt_amount(tle_bal)}). "
                               f"Difference: {fmt_amount(diff)}."})
        elif ta_bal is None:
            issues.append({'level': 'warning',
                'message': "Cannot find TA (Total Assets) on BS to verify balance."})

    # 5. BS RE vs IS RE.CLOSE cross-check
    #    Computes both values for the current FY and flags any discrepancy.
    #    This catches duplicate transactions, chain wiring mismatches, and
    #    conversion artifacts — the single most valuable data-integrity check.
    if bs_report and is_report and re_acct:
        try:
            # FY dates come from fiscal_anchor() — the single source of truth,
            # which already clamps oddities like a Feb-29 year end (the old
            # hand-rolled math here raised on those and silently disabled
            # this whole cross-check).
            anchor = fiscal_anchor()
            if anchor:
                fy_start, fy_end = anchor['cy_start'], anchor['cy_end']

                # BS RE: all-time up to FY end
                bs_data = compute_report_column(bs_report['id'], date_to=fy_end)
                bs_re_val = None
                for item, bal in bs_data:
                    if item.get('acct_name') == 'RE':
                        bs_re_val = bal
                        break

                # IS RE.CLOSE: for the FY period
                is_data = compute_report_column(is_report['id'],
                                                date_from=fy_start, date_to=fy_end)
                is_reclose_val = None
                # Try RE.CLOSE first, fall back to any account containing 'RE' at IS tail
                for item, bal in is_data:
                    if item.get('acct_name') == 'RE.CLOSE':
                        is_reclose_val = bal
                        break
                if is_reclose_val is None:
                    for item, bal in is_data:
                        if item.get('acct_name') == 'RE':
                            is_reclose_val = bal
                            break

                if bs_re_val is not None and is_reclose_val is not None:
                    diff = bs_re_val - is_reclose_val
                    if diff != 0:
                        issues.append({'level': 'error',
                            'message': f"BS Retained Earnings ({fmt_amount(bs_re_val)}) != "
                                       f"IS Closing RE ({fmt_amount(is_reclose_val)}) "
                                       f"for FY ending {fy_end}. "
                                       f"Difference: {fmt_amount(diff)}. "
                                       f"Check for duplicate transactions or chain wiring issues."})
                elif bs_re_val is None:
                    issues.append({'level': 'warning',
                        'message': "Cannot find RE on BS to cross-check against IS."})
                elif is_reclose_val is None:
                    issues.append({'level': 'warning',
                        'message': "Cannot find RE.CLOSE (or RE) on IS to cross-check against BS."})
        except (ValueError, IndexError, TypeError):
            pass  # FY dates not configured — skip this check

    # 6. Orphan total-to targets (referenced but not on any report)
    on_report = set()
    for it in all_items:
        if it['acct_name']:
            on_report.add(it['acct_name'])
    for name, targets in feeds_into.items():
        for t in targets:
            if t not in on_report:
                acct = get_account_by_name(t)
                if not acct:
                    issues.append({'level': 'error',
                        'message': f"'{name}' total-to '{t}' but account '{t}' does not exist."})
                else:
                    issues.append({'level': 'warning',
                        'message': f"'{name}' total-to '{t}' but '{t}' is not on any report. "
                                   f"Balance will accumulate but never display."})

    # 7. Orphan posting accounts — non-zero balance but not on any report
    all_balances = get_all_account_balances()
    accounts_on_reports = set()
    with get_db() as db:
        rows = db.execute(
            "SELECT DISTINCT account_id FROM report_items WHERE account_id IS NOT NULL"
        ).fetchall()
        for r in rows:
            accounts_on_reports.add(r['account_id'])
    all_accts = get_accounts()
    for acct in all_accts:
        if acct['account_type'] != 'posting':
            continue
        bal = all_balances.get(acct['id'], 0)
        if bal != 0 and acct['id'] not in accounts_on_reports:
            issues.append({'level': 'warning',
                'message': f"Account '{acct['name']}' has a non-zero balance but is not on any report. "
                           f"It will not appear on BS or IS."})

    if not issues:
        issues.append({'level': 'ok', 'message': 'Report chain is valid. BS balances.'})

    return issues


# ─── Export to write-up / working-paper handoff ────────────────────
# The handoff to a working-paper program: ONE JSON-ready dict, frozen-
# snapshot discipline — downstream tools import it and never reach back into
# these books. Contents: TWO full years itemized (CY + PY, so an agent or
# reviewer can compare this year's postings against last year's) + FIVE fiscal
# years of per-account comparatives + the chart + the statement layouts + the
# check_books verdict. Nothing is silently excluded: the meta block counts
# what fell outside the itemized window.

def export_writeup(as_at=None):
    """Build the write-up handoff payload. Raises if no fiscal year is set —
    the export is anchored to the book's own year, never wall-clock.

    as_at: 'YYYY-MM-DD', one of the book's own year
    ends on or before its working year end. The export is then anchored on the
    fiscal year ending that day: window, before/after counts, five
    comparatives and every printed CY/PY figure follow from it. READ-ONLY: no
    meta, lock, ceiling or audit row is touched, so a perpetual book never has
    to be rolled back or cut to read an earlier year."""
    working = fiscal_anchor()
    if not working:
        raise ValueError(
            "Set the fiscal year first (Settings) — the write-up export is "
            "anchored to the book's working year-end.")
    m, d = _fye_md()
    anchor = working
    if as_at:
        try:
            asked = date.fromisoformat(str(as_at).strip())
        except ValueError:
            raise ValueError(f"--as-at must be a date, YYYY-MM-DD; got '{as_at}'.")
        if asked != year_end_on(asked.year, m, d):
            raise ValueError(
                f"{asked.isoformat()} is not one of this book's year ends "
                f"(they fall on {m:02d}-{d:02d}); try "
                f"{year_end_on(asked.year, m, d).isoformat()}.")
        if asked.isoformat() > working['cy_end']:
            raise ValueError(
                f"{asked.isoformat()} is after the book's working year end "
                f"{working['cy_end']}. --as-at reads an earlier year end only.")
        anchor = fiscal_anchor_for(asked.year)
    fy = anchor['fy']
    company = get_meta('company_name', 'My Books')

    with get_db() as db:
        accounts = [{
            'name': a['name'],
            'description': a['description'] or '',
            'normal_balance': a['normal_balance'],
            'account_type': a['account_type'],
            'account_number': a['account_number'] or '',
            # Both classifications travel: the letter picks the working
            # paper, the GIFI code files the T2. The book owns the chart.
            'leadsheet': (a['leadsheet'] if 'leadsheet' in a.keys() else '') or '',
            'gifi_code': (a['gifi_code'] if 'gifi_code' in a.keys() else '') or '',
            # v171: the other half of an asset/liability pair ('' if none).
            'gifi_code_else': (a['gifi_code_else'] if 'gifi_code_else' in a.keys() else '') or '',
            'computed': a['computed'] if 'computed' in a.keys() else '',
            'system': a['system'] if 'system' in a.keys() else 0,
        } for a in db.execute(
            "SELECT * FROM accounts ORDER BY name").fetchall()]
        acct_name = {a['id']: a['name'] for a in
                     db.execute("SELECT id, name FROM accounts").fetchall()}

        # CY + PY, fully itemized. Window = [py_start, cy_end]; anything
        # outside is COUNTED so the reader knows it exists.
        txns = []
        for t in db.execute(
                "SELECT * FROM transactions WHERE date >= ? AND date <= ? "
                "ORDER BY date, id",
                (anchor['py_start'], anchor['cy_end'])).fetchall():
            lines = [{
                'account_name': acct_name.get(ln['account_id'],
                                              f"UNKNOWN_{ln['account_id']}"),
                'amount': ln['amount'],
                'description': ln['description'] or '',
                'reconciled': ln['reconciled'],
            } for ln in db.execute(
                "SELECT * FROM lines WHERE transaction_id=? ORDER BY sort_order",
                (t['id'],)).fetchall()]
            txns.append({
                'date': t['date'],
                'reference': t['reference'] or '',
                'description': t['description'] or '',
                'fiscal_year': fy if t['date'] > anchor['py_end'] else fy - 1,
                'import_batch': (t['import_batch']
                                 if 'import_batch' in t.keys() else '') or '',
                'lines': lines,
            })
        n_before = db.execute(
            "SELECT COUNT(*) FROM transactions WHERE date < ?",
            (anchor['py_start'],)).fetchone()[0]
        n_after = db.execute(
            "SELECT COUNT(*) FROM transactions WHERE date > ?",
            (anchor['cy_end'],)).fetchone()[0]

        # Five fiscal years of comparatives: per-account balance AT each
        # year-end (the BS view) and activity WITHIN each year (the IS view).
        # Downstream working-paper tools derive whatever they need from the pair.
        comparatives = []
        for k in range(5):
            y = fy - k
            ye = year_end_on(y, m, d).isoformat()
            ys = (year_end_on(y - 1, m, d) + timedelta(days=1)).isoformat()
            bal = {acct_name[r['account_id']]: r['s'] for r in db.execute(
                "SELECT l.account_id, SUM(l.amount) AS s FROM lines l "
                "JOIN transactions t ON t.id = l.transaction_id "
                "WHERE t.date <= ? GROUP BY l.account_id HAVING s != 0",
                (ye,)).fetchall() if r['account_id'] in acct_name}
            act = {acct_name[r['account_id']]: r['s'] for r in db.execute(
                "SELECT l.account_id, SUM(l.amount) AS s FROM lines l "
                "JOIN transactions t ON t.id = l.transaction_id "
                "WHERE t.date >= ? AND t.date <= ? GROUP BY l.account_id "
                "HAVING s != 0", (ys, ye)).fetchall()
                if r['account_id'] in acct_name}
            comparatives.append({'fiscal_year': y, 'year_end': ye,
                                 'balances': bal, 'activity': act})

        # Statement layouts: every report, rows in position order — AND THE
        # FIGURE EACH ROW PRINTS. The write-up file freezes the unadjusted
        # column off the client's own statement and works against figures that
        # cannot move underneath it; without them the reader has no choice but
        # to re-derive, and a re-derivation gets the presentation wrong the
        # moment a contra is involved: accumulated amortisation prints positive
        # while net capital assets SUBTRACTS it, so summing the printed members
        # gives 12,419.81 where this report says 10,679.81. The chain already
        # knows. Send what it knows.
        stmt_of = statement_type_map()
        reports = []
        for rep in db.execute(
                "SELECT * FROM reports ORDER BY sort_order, id").fetchall():
            raw_items = db.execute(
                "SELECT * FROM report_items WHERE report_id=? ORDER BY position",
                (rep['id'],)).fetchall()
            # How the report is dated is a property of what it CARRIES: a
            # report of balance-sheet accounts states a balance at a date, one
            # of income-statement accounts states a period's activity.
            kinds = [stmt_of.get(acct_name.get(ri['account_id'], ''), '')
                     for ri in raw_items if ri['account_id']]
            flows = kinds.count('IS') > kinds.count('BS')
            cy = compute_report_column(
                rep['id'], anchor['cy_start'] if flows else None, anchor['cy_end'])
            py = compute_report_column(
                rep['id'], anchor['py_start'] if flows else None, anchor['py_end'])
            printed = {it['id']: v for it, v in cy}
            printed_py = {it['id']: v for it, v in py}
            items = [{
                'type': ri['item_type'],
                'description': ri['description'] or '',
                'account_name': acct_name.get(ri['account_id'], ''),
                'indent': ri['indent'],
                'ref_mark': (ri['ref_mark']
                             if 'ref_mark' in ri.keys() else '') or '',
                'total_tos': [ri[f'total_to_{i}'] or ''
                              for i in range(1, 7)
                              if (f'total_to_{i}' in ri.keys())],
                'printed': printed.get(ri['id']),
                'printed_py': printed_py.get(ri['id']),
            } for ri in raw_items]
            reports.append({'name': rep['name'],
                            'description': rep['description'] or '',
                            'dated': 'period' if flows else 'as_at',
                            'items': items})

    return {
        '_grid_export': 'writeup',
        '_version': 1,
        '_exported': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'meta': {
            'company_name': company,
            'fiscal_year': fy,
            'fiscal_year_end': get_meta('fiscal_year_end', '') or '12-31',
            # v195: which year was exported vs the year the book is working.
            # as_at is '' on a plain export. lock_date stays the book's REAL
            # lock: an as-at export reads, it never pretends a lock moved.
            'as_at': anchor['cy_end'] if as_at else '',
            'working_fiscal_year': working['fy'],
            'lock_date': get_meta('lock_date', ''),
            'cy_start': anchor['cy_start'], 'cy_end': anchor['cy_end'],
            'py_start': anchor['py_start'], 'py_end': anchor['py_end'],
            'itemized_transactions': len(txns),
            'transactions_before_window': n_before,
            'transactions_after_window': n_after,
        },
        'accounts': accounts,
        'transactions': txns,
        'comparatives': comparatives,
        'reports': reports,
        'check': check_books(),
    }


# ─── Starter Books ───────────────────────────────────────────────






# ─── Starter Template ─────────────────────────────────────────────
# ─── The three shapes a set of books comes in ──────────────────────
# The first question anyone asks opening a new client: what KIND of business is
# this? It decides one thing and one thing only — how the top of the income
# statement is built, and what current assets go with it.
#
#   services      no cost of sales at all. Revenue goes straight to expenses;
#                 there is no gross profit line because there is no gross profit.
#   retail        goods bought and resold: purchases, freight-in, and the
#                 inventory adjustment, against Inventory on the balance sheet.
#   construction  jobs: materials, subcontractors, direct labour, equipment,
#                 against Work in Progress and holdbacks both ways.
#
# Everything below the gross profit line is the same in all three. This is NOT a
# template SYSTEM — it is three shapes, because those are the three the firm
# actually takes on.
BUSINESS_TYPES = ('services', 'retail', 'construction')

BUSINESS_TYPE_NOTE = {
    'services': 'No cost of sales — revenue less operating expenses.',
    'retail': 'Goods bought and resold — purchases, freight-in and the inventory '
              'adjustment give gross profit, against Inventory on the balance sheet.',
    'construction': 'Jobs — materials, subcontract, direct labour and equipment give '
                    'gross profit, against Work in Progress and holdbacks.',
}


def client_folder_name(legal_name, fiscal_year):
    """THE house name for a new client folder: LegalNameCompact-YYYYgx.

    The operator keys the legal name and the fiscal year; the folder name is
    DERIVED — never typed. Letters and digits only (spaces and punctuation are
    trouble on Linux and in shells); 'gx' marks the folder as a GridTRX
    client. 'Acme Holdings Inc' + 2026 ->
    'AcmeHoldingsInc-2026gx'."""
    compact = _re.sub(r'[^A-Za-z0-9]', '', legal_name or '')
    if not compact:
        raise ValueError('The legal name needs at least one letter or digit.')
    year = str(fiscal_year).strip()
    if not _re.fullmatch(r'\d{4}', year):
        raise ValueError('Give the fiscal year as YYYY.')
    return f'{compact}-{year}gx'


def create_starter_books(path, company_name='My Company', fiscal_ye='12-31',
                         business_type='services', working_year=None,
                         tax_preset='canada', custom_tax=None):
    init_db(path)
    set_meta('company_name', company_name)
    set_meta('fiscal_year_end', fiscal_ye)
    business_type = (business_type or 'services').strip().lower()
    if business_type not in BUSINESS_TYPES:
        raise ValueError(
            f"business_type must be one of {', '.join(BUSINESS_TYPES)} — got "
            f"'{business_type}'. {' '.join(f'{k}: {v}' for k, v in BUSINESS_TYPE_NOTE.items())}")
    set_meta('business_type', business_type)

    # The year-end being worked on = the most recent one that has PASSED. A file
    # opened in August for a 31-May client is that May's engagement, not next
    # May's. Posting stops at that year-end until the operator opens the next.
    if working_year:
        # The operator SAID which year-end is being worked on — the same year
        # that names the client folder. The books agree with the label.
        fy_end = year_end_on(int(working_year), int(fiscal_ye.split('-')[0]),
                             int(fiscal_ye.split('-')[1]))
    else:
        today = date.today()
        fy_mm, fy_dd = int(fiscal_ye.split('-')[0]), int(fiscal_ye.split('-')[1])
        fy_end = year_end_on(today.year, fy_mm, fy_dd)
        if fy_end > today:
            fy_end = year_end_on(today.year - 1, fy_mm, fy_dd)
    set_meta('fiscal_year', str(fy_end.year))
    set_meta('fy_ceiling_mode', 'cy')

    # v173: init_db (above) has already made AJE and TRX — their heads are
    # forced on every open. Adding them again left every new book with an
    # empty second AJE and TRX. Each report is made ONCE.
    def report_once(name, desc, order):
        with get_db() as db:
            r = db.execute("SELECT id FROM reports WHERE name=? ORDER BY id", (name,)).fetchone()
        return r['id'] if r else add_report(name, desc, order)
    bs = report_once('BS', 'Balance Sheet', 10)
    is_ = report_once('IS', 'Income Statement', 20)
    aje = report_once('AJE', AJE_REPORT_DESC, 30)
    trx = report_once('TRX', TRX_REPORT_DESC, 40)

    a = {}
    def ac(name, bal, desc, atype='posting'):
        a[name] = add_account(name, bal, desc, atype)

    # ── BS accounts ──
    ac('CASH','D','Petty Cash'); ac('BANK.CHQ','D','Bank - Chequing'); ac('BANK.SAV','D','Bank - Savings')
    ac('CLR.TSF','D','Clearing - Account Transfers')
    ac('TOTBANK','D','Total Bank Accounts','total')
    ac('AR','D','Accounts Receivable'); ac('AR.TOT','D','Total AR','total')
    ac('PREPAIDS','D','Prepaid Expenses'); ac('DEP','D','Deposits')
    if business_type == 'retail':
        ac('INVENTORY','D','Inventory')
    elif business_type == 'construction':
        ac('WIP','D','Work in Progress')
        ac('HOLDBACK.AR','D','Holdbacks Receivable')
        ac('HOLDBACK.AP','C','Holdbacks Payable')
    ac('CA','D','Total Current Assets','total')
    ac('EQUIP','D','Equipment'); ac('FURN','D','Furniture'); ac('COMP','D','Computer Equipment')
    ac('TOTFA','D','Total Capital Assets','total')
    ac('EQUIP.DEP','C','Accum Amort - Equipment'); ac('FURN.DEP','C','Accum Amort - Furniture'); ac('COMP.DEP','C','Accum Amort - Computer')
    ac('TOTDEP','C','Total Accum Amortization','total')
    ac('NETFA','D','Net Capital Assets','total')
    ac('TA','D','TOTAL ASSETS','total')
    ac('AP','C','Accounts Payable'); ac('AP.CC','C','Credit Card Payable')
    ac('GST.OUT','C','GST Collected'); ac('GST.IN','D','GST Paid (ITCs)')
    ac('GST.REMIT','C','GST Remittance'); ac('GST.PAY','C','GST Payable')
    ac('TOTGST','C','Total GST','total')
    ac('FEDTAX','C','Federal Tax Payable'); ac('PROTAX','C','Provincial Tax Payable')
    ac('TOT.TAX','C','Total Tax Payable','total')
    ac('CL','C','Total Current Liabilities','total')
    ac('LOAN','C','Bank Loan'); ac('SH.LOAN','C','Shareholder Loan'); ac('TOTTERM','C','Total LT Debt','total')
    ac('LTL','C','Total Long-Term Liabilities','total')
    ac('CAPITAL','C','Share Capital'); ac('RE','C','Retained Earnings','total')
    ac('EQ','C','Total Equity','total')
    ac('TL','C','TOTAL LIABILITIES & EQUITY','total')

    # ── IS accounts ──
    ac('REV','C','Revenue - Sales'); ac('REV.SVC','C','Revenue - Services')
    ac('TOTREV','C','Total Revenue','total')
    # Cost of sales — the part that depends on what the business DOES.
    COST_ACCOUNTS = {
        'services': [],
        'retail': [('CS.PURCH','Purchases'), ('CS.FREIGHT','Freight-in'),
                   ('CS.INVADJ','Inventory Adjustment')],
        'construction': [('CS.MAT','Materials'), ('CS.SUB','Subcontractors'),
                         ('CS.LAB','Direct Labour'), ('CS.EQUIP','Equipment & Rentals'),
                         ('CS.WIPADJ','Work in Progress Adjustment')],
    }[business_type]
    for cname, cdesc in COST_ACCOUNTS:
        ac(cname, 'D', f'Cost of Sales - {cdesc}')
    if COST_ACCOUNTS:
        ac('GROSS','C','Gross Profit','total')
    ac('EX.SAL','D','Salaries & Wages'); ac('EX.RENT','D','Rent'); ac('EX.OFFICE','D','Office & General')
    ac('EX.COMP','D','Computer & IT'); ac('EX.ADV','D','Advertising'); ac('EX.INS','D','Insurance')
    ac('EX.PHONE','D','Telephone'); ac('EX.TRAVEL','D','Travel'); ac('EX.MEALS','D','Meals & Entertainment')
    ac('EX.AUTO','D','Vehicle'); ac('EX.POST','D','Postage & Courier'); ac('EX.FEES','D','Professional Fees')
    ac('EX.SC','D','Service Charges'); ac('EX.AMORT','D','Amortization'); ac('EX.SUSP','D','Suspense')
    ac('TOTEX','D','Total Operating Expenses','total')
    ac('OPINC','C','Operating Income','total')
    ac('EX.LIFE','D','Life Insurance'); ac('EX.LTINT','D','Interest on LT Debt'); ac('EX.INTAX','D','Income Tax Expense')
    ac('TAXINC','C','Income Before Taxes','total'); ac('NETINC','C','Net Income','total')
    ac('NI','C','Net Income for Year','total')
    ac('RE.OPEN','C','Retained Earnings - Open'); ac('DIVPAID','C','Dividends Paid')
    ac('RE.CLOSE','C','Retained Earnings - Close','total')

    # ── BS report items ──
    p = [0]
    def bi(itype, desc='', an=None, ind=0, tt1='', sep=''):
        p[0] += 10
        add_report_item(bs, itype, desc, a.get(an), ind, p[0], tt1, sep_style=sep)

    bi('label','CURRENT ASSETS')
    bi('label','Bank Accounts:')
    bi('account','','CASH',2,'TOTBANK'); bi('account','','BANK.CHQ',2,'TOTBANK'); bi('account','','BANK.SAV',2,'TOTBANK')
    bi('account','','CLR.TSF',2,'TOTBANK')
    bi('separator',sep='single'); bi('total','','TOTBANK',3,'CA')
    bi('label','')
    bi('label','Accounts Receivable:')
    bi('account','','AR',2,'AR.TOT')
    bi('separator',sep='single'); bi('total','','AR.TOT',3,'CA')
    bi('label','')
    if business_type == 'retail':
        bi('label',''); bi('label','Inventory:')
        bi('account','','INVENTORY',2,'CA')
    elif business_type == 'construction':
        bi('label',''); bi('label','Work in Progress:')
        bi('account','','WIP',2,'CA'); bi('account','','HOLDBACK.AR',2,'CA')
    bi('label','')
    bi('label','Other Current Assets:')
    bi('account','','PREPAIDS',2,'CA'); bi('account','','DEP',2,'CA')
    bi('separator',sep='single'); bi('total','Total Current Assets','CA',3,'TA')
    bi('separator',sep='single'); bi('label','')
    bi('label','Capital Assets')
    bi('account','','EQUIP',2,'TOTFA'); bi('account','','FURN',2,'TOTFA'); bi('account','','COMP',2,'TOTFA')
    bi('separator',sep='single'); bi('total','','TOTFA',3,'NETFA')
    bi('label','')
    bi('label','Accumulated Amortization')
    bi('account','','EQUIP.DEP',2,'TOTDEP'); bi('account','','FURN.DEP',2,'TOTDEP'); bi('account','','COMP.DEP',2,'TOTDEP')
    bi('separator',sep='single'); bi('total','','TOTDEP',3,'NETFA')
    bi('separator',sep='single'); bi('total','Net Capital Assets','NETFA',3,'TA')
    bi('separator',sep='single'); bi('label','')
    bi('total','TOTAL ASSETS','TA',0); bi('separator',sep='double'); bi('label','')
    bi('label','CURRENT LIABILITIES')
    bi('account','','AP',2,'CL'); bi('account','','AP.CC',2,'CL')
    if business_type == 'construction':
        bi('account','','HOLDBACK.AP',2,'CL')
    bi('label',''); bi('label','GST:')
    bi('account','','GST.OUT',2,'TOTGST'); bi('account','','GST.IN',2,'TOTGST')
    bi('account','','GST.REMIT',2,'TOTGST'); bi('account','','GST.PAY',2,'TOTGST')
    bi('separator',sep='single'); bi('total','','TOTGST',3,'CL')
    bi('label','')
    bi('account','','FEDTAX',2,'TOT.TAX'); bi('account','','PROTAX',2,'TOT.TAX')
    bi('separator',sep='single'); bi('total','','TOT.TAX',3,'CL')
    bi('separator',sep='single'); bi('total','Total Current Liabilities','CL',3,'TL')
    bi('separator',sep='single'); bi('label','')
    bi('label','Long-Term Liabilities')
    bi('account','','LOAN',2,'TOTTERM')
    bi('account','','SH.LOAN',2,'TOTTERM')
    bi('separator',sep='single'); bi('total','','TOTTERM',3,'LTL')
    bi('total','Total Long-Term Liabilities','LTL',3,'TL')
    bi('separator',sep='single'); bi('label','')
    bi('label','Equity')
    bi('account','','CAPITAL',2,'EQ'); bi('account','','RE',2,'EQ')
    bi('separator',sep='single'); bi('total','Total Equity','EQ',3,'TL')
    bi('separator',sep='single'); bi('label','')
    bi('total','TOTAL LIABILITIES & EQUITY','TL',0); bi('separator',sep='double')

    # ── IS report items ──
    p[0] = 0
    def ii(itype, desc='', an=None, ind=0, tt1='', sep=''):
        p[0] += 10
        add_report_item(is_, itype, desc, a.get(an), ind, p[0], tt1, sep_style=sep)

    ii('label','REVENUE')
    ii('account','','REV',2,'TOTREV'); ii('account','','REV.SVC',2,'TOTREV')
    # With no cost of sales there is no gross profit line to total INTO, so
    # revenue totals straight to operating income. The arithmetic must follow
    # the shape of the business, not be papered over with an empty section.
    if COST_ACCOUNTS:
        ii('separator',sep='single'); ii('total','Total Revenue','TOTREV',3,'GROSS'); ii('label','')
        ii('label','COST OF SALES')
        for cname, _ in COST_ACCOUNTS:
            ii('account','',cname,2,'GROSS')
        ii('separator',sep='single'); ii('label','')
        ii('total','Gross Profit','GROSS',3,'OPINC'); ii('separator',sep='single'); ii('label','')
    else:
        ii('separator',sep='single'); ii('total','Total Revenue','TOTREV',3,'OPINC')
        ii('separator',sep='single'); ii('label','')
    ii('label','EXPENSES')
    ii('account','','EX.SAL',2,'TOTEX'); ii('account','','EX.RENT',2,'TOTEX'); ii('account','','EX.OFFICE',2,'TOTEX')
    ii('account','','EX.COMP',2,'TOTEX'); ii('account','','EX.ADV',2,'TOTEX'); ii('account','','EX.INS',2,'TOTEX')
    ii('account','','EX.PHONE',2,'TOTEX'); ii('account','','EX.TRAVEL',2,'TOTEX'); ii('account','','EX.MEALS',2,'TOTEX')
    ii('account','','EX.AUTO',2,'TOTEX'); ii('account','','EX.POST',2,'TOTEX'); ii('account','','EX.FEES',2,'TOTEX')
    ii('account','','EX.SC',2,'TOTEX'); ii('account','','EX.AMORT',2,'TOTEX'); ii('account','','EX.SUSP',2,'TOTEX')
    ii('separator',sep='single'); ii('total','Total Operating Expenses','TOTEX',3,'OPINC')
    ii('separator',sep='single'); ii('label','')
    ii('total','Operating Income','OPINC',3,'TAXINC'); ii('separator',sep='single'); ii('label','')
    ii('label','Other Items:')
    ii('account','','EX.LIFE',2,'TAXINC'); ii('account','','EX.LTINT',2,'TAXINC')
    ii('separator',sep='single')
    ii('total','Income Before Taxes','TAXINC',3,'NETINC'); ii('label','')
    ii('account','','EX.INTAX',2,'NETINC')
    ii('separator',sep='single'); ii('total','Net Income (Loss)','NETINC',3,'NI'); ii('separator',sep='double')
    ii('label','')
    ii('account','Retained Earnings - Open','RE.OPEN',2,'RE.CLOSE')
    ii('total','Net Income for Year','NI',2,'RE.CLOSE')
    ii('account','Dividends Paid','DIVPAID',2,'RE.CLOSE')
    ii('separator',sep='single'); ii('total','Retained Earnings - Close','RE.CLOSE',3,'RE'); ii('separator',sep='double')

    # Retained-earnings finalization (perpetual model): the opening account RE.OB — which
    # totals into RE from the off-statement TRX report — and the computed open:/close:RE
    # display lines are created by migrate_re_computed() at the end of this function,
    # the SINGLE source of truth for the RE structure. No RE.OFS / PY.CONV / PY.CLOSE.

    # AJE and TRX start empty — the user adds TRX.OPEN during onboarding; the backslash
    # menu builds AJE entries.

    # ── Default import rules (minimal set — shows naming conventions) ──
    # Add client-specific rules via add_rule or reclassify_suspense (auto-learns).
    rules = [
        # Banking — always EX.SC
        ('SERVICE CHARGE','EX.SC',  'E',  10, ''),
        ('BANK FEE',   'EX.SC',     'E',  10, ''),
        ('NSF',        'EX.SC',     'E',  10, ''),
        ('MONTHLY FEE','EX.SC',     'E',  10, ''),
        # Transfers — through clearing
        ('TRANSFER IN','CLR.TSF',   'E',  12, 'Account transfer'),
        ('TRANSFER OUT','CLR.TSF',  'E',  12, 'Account transfer'),
        # Payroll
        ('PAYROLL',    'EX.SAL',    'E',  5,  ''),
        # Rent
        ('RENT',       'EX.RENT',   'E',  5,  ''),
    ]
    for kw, acct, tax, pri, notes in rules:
        save_import_rule(None, kw, acct, tax, pri, notes)

    # Tax codes by preset (default 'canada' keeps backward compatibility)
    preset = (tax_preset or 'canada').strip().lower()
    if preset == 'canada':
        save_tax_code('G5', 'GST 5%', 5.0, 'GST.OUT', 'GST.IN')
        save_tax_code('H13', 'HST 13% (Ontario)', 13.0, 'GST.OUT', 'GST.IN')
        save_tax_code('H15', 'HST 15% (Atlantic)', 15.0, 'GST.OUT', 'GST.IN')
    save_tax_code('E', 'Exempt (no tax)', 0, '', '')
    if custom_tax:
        taxes = custom_tax if isinstance(custom_tax, list) else [custom_tax]
        for t in taxes:
            if not isinstance(t, dict) or not str(t.get('code', '')).strip():
                continue
            save_tax_code(
                t.get('code', ''),
                t.get('description', '') or f"{t.get('code', '')} {t.get('rate', 0)}%",
                t.get('rate', 0),
                collected_account=t.get('account', '') or t.get('collected_account', ''),
                paid_account=t.get('paid_account', ''),
                auto_create=True,
            )

    # Default GIFI codes for the starter chart (v170), every one checked against
    # gifi.CODES (RC4088): the exact item, else the block's generic. Before v170
    # this table filed rent as 9270 Other expenses, amortization as 9275
    # Delivery, meals as 9284 G&A, office as 8760 Business taxes, equipment as
    # 1680 Buildings — and coded the RE.OPEN total. Deliberately UNCODED:
    # EX.SUSP (suspense never reaches a T2), CLR.TSF and TRX.OPEN (they net to
    # zero; the export refuses them if they ever do not).
    gifi_defaults = {
        'CASH': '1000', 'BANK.CHQ': '1000', 'BANK.SAV': '1000',
        'AR': '1060', 'HOLDBACK.AR': '1068', 'INVENTORY': '1120', 'WIP': '1125',
        'PREPAIDS': '1484', 'DEP': '1480',
        'EQUIP': '1740', 'FURN': '1740', 'COMP': '1774',
        'EQUIP.DEP': '1741', 'FURN.DEP': '1741', 'COMP.DEP': '1775',
        'AP': '2620', 'AP.CC': '2620', 'HOLDBACK.AP': '2623',
        'GST.IN': '2680', 'GST.OUT': '2680', 'GST.PAY': '2680', 'GST.REMIT': '2680',
        'FEDTAX': '2680', 'PROTAX': '2680',
        'LOAN': '3140', 'SH.LOAN': '3261',
        'CAPITAL': '3500', 'RE.OB': '3600', 'DIVPAID': '3700',
        'REV': '8000', 'REV.SVC': '8000',
        'CS.PURCH': '8320', 'CS.MAT': '8320', 'CS.LAB': '8340', 'CS.SUB': '8360',
        'CS.FREIGHT': '8457', 'CS.EQUIP': '8450', 'CS.INVADJ': '8450', 'CS.WIPADJ': '8450',
        'EX.ADV': '8520', 'EX.MEALS': '8523', 'EX.AMORT': '8670', 'EX.INS': '8690',
        'EX.LIFE': '8690', 'EX.LTINT': '8714', 'EX.SC': '8715', 'EX.OFFICE': '8810',
        'EX.POST': '8810', 'EX.FEES': '8860', 'EX.RENT': '8910', 'EX.SAL': '9060',
        'EX.COMP': '9150', 'EX.TRAVEL': '9200', 'EX.PHONE': '9225', 'EX.AUTO': '9281',
        'EX.INTAX': '9990',
    }
    with get_db() as db:
        for acct_name, gifi in gifi_defaults.items():
            db.execute("UPDATE accounts SET gifi_code = ? WHERE name = ? "
                       "AND account_type = 'posting'", (validate_gifi(gifi), acct_name))

    # The chart above is built in the initial shape; converge it to the canonical
    # perpetual structure (RE.OB + computed open:/close:RE; no RE.OFS / PY.CONV / PY.CLOSE)
    # so new files are born clean. Both are idempotent.
    migrate_re_computed()
    # Building a file is not REPAIRING one. The migration is what wires a fresh
    # chart into the modern RE shape, so it always reports a change here — and
    # telling an operator their brand-new books were repaired is alarming and
    # untrue. Only a file that arrived already built can have been repaired.
    global _re_repair
    _re_repair = []
    ensure_trx_layout()     # heading / TRX.OPEN / RE.OB, in that order, from birth
    return path


# ─── Setup Detailed AR Subledger ─────────────────────────────────
def setup_detailed_ar():
    """Scaffold a Detailed Accounts Receivable subledger report.

    Creates:
      - AR report on the home screen with 3 sample client accounts
      - ARDET total account that accumulates client balances
      - AR.DET total account on the BS that receives the cross-report total
      - Cross-report link: client R. accounts → ARDET → AR.DET → AR.TOT → CA → TA

    Raises ValueError if the AR report already exists or BS report is missing.
    Returns a summary string on success.
    """
    # ── Guard: AR report must not already exist ──
    existing = find_report_by_name('AR')
    if existing:
        raise ValueError("AR report already exists. Cannot create duplicate.")

    # ── Guard: BS report must exist ──
    bs = find_report_by_name('BS')
    if not bs:
        raise ValueError("Balance Sheet (BS) report not found. Create books first.")

    # ── Create accounts ──
    samples = [
        ('R.GREWAY', 'D', 'Gretzky, Wayne'),
        ('R.LEMMAR', 'D', 'Lemieux, Mario'),
        ('R.ORRBOB', 'D', 'Orr, Bobby'),
    ]
    sample_ids = {}
    for name, nb, desc in samples:
        ex = get_account_by_name(name)
        if ex:
            sample_ids[name] = ex['id']
        else:
            sample_ids[name] = add_account(name, nb, desc, 'posting')
            set_gifi(None, '2620', account_id=sample_ids[name])   # v170
            set_gifi(None, '1060', account_id=sample_ids[name])   # v170

    # ARDET — total account on AR report (receives client balances)
    ex = get_account_by_name('ARDET')
    if ex:
        ardet_id = ex['id']
    else:
        ardet_id = add_account('ARDET', 'D', 'Detailed AR - Total', 'total')

    # AR.DET — total account on BS (receives cross-report total from ARDET)
    ex = get_account_by_name('AR.DET')
    if ex:
        ardet_bs_id = ex['id']
    else:
        ardet_bs_id = add_account('AR.DET', 'D', 'Detailed AR', 'total')

    # ── Create the AR report ──
    # Sort after BS(10), IS(20), before AJE(30) — use 25
    ar_report = add_report('AR', 'Accounts Receivable - Detailed', 25)

    # ── Populate AR report items ──
    p = [0]
    def ai(itype, desc='', acct_id=None, ind=0, tt1='', sep=''):
        p[0] += 10
        add_report_item(ar_report, itype, desc, acct_id, ind, p[0], tt1, sep_style=sep)

    ai('label', 'Accounts Receivable - Detailed')
    ai('label', '')
    ai('label', 'Client Receivables:', ind=1)
    ai('account', '', sample_ids['R.GREWAY'], 2, 'ARDET')
    ai('account', '', sample_ids['R.LEMMAR'], 2, 'ARDET')
    ai('account', '', sample_ids['R.ORRBOB'], 2, 'ARDET')
    ai('separator', sep='single')
    ai('total', '', ardet_id, 3, 'AR.DET')  # cross-report link
    ai('separator', sep='double')

    # ── Insert AR.DET on the BS near existing AR account ──
    bs_items = get_report_items(bs['id'])

    # Find existing AR account on BS
    ar_item = None
    ar_position = None
    ar_total_to = 'CA'  # fallback
    for item in bs_items:
        if item['acct_name'] and item['acct_name'].upper() == 'AR':
            ar_item = item
            ar_position = item['position']
            ar_total_to = item['total_to_1'] or 'AR.TOT'
            break

    if ar_item:
        # Insert AR.DET just after the existing AR account
        insert_pos = ar_position + 1
    else:
        # No AR account found — look for Current Assets total (CA) and insert before it
        for item in bs_items:
            if item['acct_name'] and item['acct_name'].upper() == 'CA':
                insert_pos = item['position'] - 1
                ar_total_to = 'CA'
                break
        else:
            # Last resort: append to end of BS
            insert_pos = None
            ar_total_to = 'CA'

    # AR.DET totals to the same target as AR (typically AR.TOT)
    add_report_item(bs['id'], 'account', '', ardet_bs_id, 2, insert_pos, ar_total_to)

    created = ', '.join(s[0] for s in samples)
    return (f"Detailed AR subledger created. "
            f"Report: AR ({len(samples)} sample clients: {created}). "
            f"Total account ARDET → AR.DET on BS → {ar_total_to}.")


# ─── Setup Detailed AP Subledger ─────────────────────────────────
def setup_detailed_ap():
    """Scaffold a Detailed Accounts Payable subledger report.

    Creates:
      - AP.SUB report on the home screen with 3 sample vendor accounts
      - APDET total account that accumulates vendor balances
      - AP.DET total account on the BS that receives the cross-report total
      - AP.TOT total account on the BS that subtotals AP + AP.CC + AP.DET → CL
      - Cross-report link: vendor P. accounts → APDET → AP.DET → AP.TOT → CL → TL

    Raises ValueError if the AP.SUB report already exists or BS report is missing.
    Returns a summary string on success.
    """
    # ── Guard: AP.SUB report must not already exist ──
    existing = find_report_by_name('AP.SUB')
    if existing:
        raise ValueError("AP.SUB report already exists. Cannot create duplicate.")

    # ── Guard: BS report must exist ──
    bs = find_report_by_name('BS')
    if not bs:
        raise ValueError("Balance Sheet (BS) report not found. Create books first.")

    # ── Create vendor accounts ──
    samples = [
        ('P.BAUEQU', 'C', 'Bauer, Equipment'),
        ('P.CCMSPO', 'C', 'CCM, Sports'),
        ('P.WARHOC', 'C', 'Warrior, Hockey'),
    ]
    sample_ids = {}
    for name, nb, desc in samples:
        ex = get_account_by_name(name)
        if ex:
            sample_ids[name] = ex['id']
        else:
            sample_ids[name] = add_account(name, nb, desc, 'posting')

    # APDET — total account on AP.SUB report (receives vendor balances)
    ex = get_account_by_name('APDET')
    if ex:
        apdet_id = ex['id']
    else:
        apdet_id = add_account('APDET', 'C', 'Detailed AP - Total', 'total')

    # AP.DET — total account on BS (receives cross-report total from APDET)
    ex = get_account_by_name('AP.DET')
    if ex:
        apdet_bs_id = ex['id']
    else:
        apdet_bs_id = add_account('AP.DET', 'C', 'Detailed AP', 'total')

    # AP.TOT — total account on BS (subtotals AP + AP.CC + AP.DET → CL)
    ex = get_account_by_name('AP.TOT')
    if ex:
        aptot_id = ex['id']
    else:
        aptot_id = add_account('AP.TOT', 'C', 'Total Accounts Payable', 'total')

    # ── Create the AP.SUB report ──
    # Sort after AR(25), before AJE(30) — use 26
    ap_report = add_report('AP.SUB', 'Accounts Payable - Detailed', 26)

    # ── Populate AP.SUB report items ──
    p = [0]
    def ai(itype, desc='', acct_id=None, ind=0, tt1='', sep=''):
        p[0] += 10
        add_report_item(ap_report, itype, desc, acct_id, ind, p[0], tt1, sep_style=sep)

    ai('label', 'Accounts Payable - Detailed')
    ai('label', '')
    ai('label', 'Vendor Payables:', ind=1)
    ai('account', '', sample_ids['P.BAUEQU'], 2, 'APDET')
    ai('account', '', sample_ids['P.CCMSPO'], 2, 'APDET')
    ai('account', '', sample_ids['P.WARHOC'], 2, 'APDET')
    ai('separator', sep='single')
    ai('total', '', apdet_id, 3, 'AP.DET')  # cross-report link
    ai('separator', sep='double')

    # ── Restructure BS: add AP.DET and AP.TOT near existing AP accounts ──
    bs_items = get_report_items(bs['id'])

    # Find existing AP accounts on BS and the target they total to
    ap_item = None
    ap_cc_item = None
    ap_total_to = 'CL'  # fallback
    for item in bs_items:
        name = (item['acct_name'] or '').upper()
        if name == 'AP':
            ap_item = item
            ap_total_to = item['total_to_1'] or 'CL'
        elif name == 'AP.CC':
            ap_cc_item = item

    # Re-point existing AP and AP.CC to total to AP.TOT instead of CL
    if ap_item:
        update_report_item(ap_item['id'], total_to_1='AP.TOT')
    if ap_cc_item:
        update_report_item(ap_cc_item['id'], total_to_1='AP.TOT')

    # Determine insertion position — after AP.CC (or after AP if no AP.CC)
    # _resequence() runs after each add_report_item, so re-read positions between inserts.
    def _pos_after(acct_name):
        """Find current position of an account on the BS and return pos+1."""
        for it in get_report_items(bs['id']):
            if (it['acct_name'] or '').upper() == acct_name.upper():
                return it['position'] + 1
        return None

    last_ap = ap_cc_item or ap_item
    last_ap_name = last_ap['acct_name'] if last_ap else ''

    # Insert AP.DET after last AP account
    pos = _pos_after(last_ap_name) if last_ap_name else None
    add_report_item(bs['id'], 'account', '', apdet_bs_id, 2, pos, 'AP.TOT')

    # Insert separator after AP.DET (re-read position since resequence ran)
    pos = _pos_after('AP.DET')
    add_report_item(bs['id'], 'separator', '', None, 0, pos, sep_style='single')

    # Insert AP.TOT after the separator — find AP.DET pos, skip 2 (AP.DET + sep)
    items_now = get_report_items(bs['id'])
    for i, it in enumerate(items_now):
        if (it['acct_name'] or '').upper() == 'AP.DET':
            # AP.DET is at index i, separator is i+1, insert AP.TOT at i+2
            pos = items_now[i + 1]['position'] + 1 if i + 1 < len(items_now) else None
            break
    else:
        pos = None
    add_report_item(bs['id'], 'total', '', aptot_id, 3, pos, ap_total_to)

    created = ', '.join(s[0] for s in samples)
    return (f"Detailed AP subledger created. "
            f"Report: AP.SUB ({len(samples)} sample vendors: {created}). "
            f"Total account APDET → AP.DET on BS → AP.TOT → {ap_total_to}.")


# ─── CaseWare AJE Import ────────────────────────────────────────

def parse_csw_aje(file_path):
    """Parse CaseWare AJE export (IIF or Venice format).

    Auto-detects format from file content.
    Returns:
      {
        'format': 'iif' | 'venice',
        'entries': [
          {
            'num': '01',
            'date': '2024-12-01',
            'description': '...',
            'lines': [
              {'csw_account': 'Dividends paid-taxable', 'csw_number': '', 'amount_cents': 10000},
              ...
            ]
          }, ...
        ],
        'csw_accounts': [
          {'name': 'Dividends paid-taxable', 'number': ''}, ...
        ]
      }
    """
    with open(file_path, 'r', encoding='utf-8-sig') as f:
        raw = f.read()

    if '!TRNS' in raw or 'ENDTRNS' in raw:
        return _parse_iif_aje(raw)
    elif 'STOP' in raw:
        return _parse_venice_aje(raw)
    else:
        raise ValueError("Unrecognized file format. Expected IIF (TRNS/ENDTRNS) or Venice (STOP delimited).")


def _parse_iif_aje(raw):
    """Parse QuickBooks IIF format AJE export."""
    import re
    lines = raw.split('\n')
    entries = []
    current_lines = []
    seen_accounts = {}

    for line in lines:
        stripped = line.strip()
        if not stripped or stripped.startswith('!'):
            continue
        cols = stripped.split('\t')
        marker = cols[0].strip().upper() if cols else ''

        if marker == 'TRNS' or marker == 'SPL':
            # Col indices: 0=marker, 1=ID, 2=TYPE, 3=DATE, 4=ACCNT, 5=NAME, 6=CLASS, 7=AMOUNT, 8=DOCNUM, 9=MEMO
            acct_name = cols[4].strip() if len(cols) > 4 else ''
            amount_str = cols[7].strip() if len(cols) > 7 else '0'
            docnum = cols[8].strip() if len(cols) > 8 else ''
            memo = cols[9].strip() if len(cols) > 9 else ''
            date_str = cols[3].strip() if len(cols) > 3 else ''

            amount_cents = parse_amount(amount_str)

            current_lines.append({
                'csw_account': acct_name,
                'csw_number': '',
                'amount_cents': amount_cents,
                'date': date_str,
                'docnum': docnum,
                'memo': memo,
                'is_trns': marker == 'TRNS',
            })

            if acct_name and acct_name not in seen_accounts:
                seen_accounts[acct_name] = {'name': acct_name, 'number': ''}

        elif marker == 'ENDTRNS':
            if current_lines:
                # Extract entry info from the TRNS line
                trns = current_lines[0]
                # Parse AJE number from DOCNUM (e.g. "AJE01" -> "01")
                num_match = re.search(r'AJE\s*(\d+)', trns['docnum'], re.IGNORECASE)
                aje_num = num_match.group(1) if num_match else trns['docnum']

                # Normalize date (IIF uses M/D/YY or M/D/YYYY)
                entry_date = normalize_date(trns['date'])
                if not entry_date:
                    entry_date = trns['date']

                entries.append({
                    'num': aje_num,
                    'date': entry_date,
                    'description': trns['memo'],
                    'lines': [{'csw_account': l['csw_account'],
                               'csw_number': l['csw_number'],
                               'amount_cents': l['amount_cents']}
                              for l in current_lines],
                })
            current_lines = []

    return {
        'format': 'iif',
        'entries': entries,
        'csw_accounts': list(seen_accounts.values()),
    }


def _parse_venice_aje(raw):
    """Parse Venice/MYOB format AJE export."""
    import re
    blocks = raw.split('STOP')
    entries = []
    seen_accounts = {}

    for block in blocks:
        block = block.strip()
        if not block:
            continue
        lines = block.split('\n')
        if not lines:
            continue

        # Header line: chars 0-10 = date (DD/MM/YYYY), chars 10-15 = ref (AJEnn), rest = description
        header = lines[0]
        if len(header) < 15:
            continue

        date_str = header[0:10].strip()
        ref_str = header[10:15].strip()
        description = header[15:].strip()

        # Parse date explicitly as DD/MM/YYYY (Venice format)
        try:
            entry_date = datetime.strptime(date_str, '%d/%m/%Y').strftime('%Y-%m-%d')
        except ValueError:
            entry_date = normalize_date(date_str) or date_str

        # Parse AJE number
        num_match = re.search(r'AJE\s*(\d+)', ref_str, re.IGNORECASE)
        aje_num = num_match.group(1) if num_match else ref_str

        # Detail lines: account name, account number, amount
        entry_lines = []
        for dline in lines[1:]:
            dline = dline.rstrip()
            if not dline.strip():
                continue
            # Pattern: account name (with spaces), then 2+ spaces, then 4-digit number, then spaces, then signed amount
            m = re.match(r'^(.+?)\s{2,}(\d{4})\s+([-\d,.]+)\s*$', dline)
            if m:
                acct_name = m.group(1).strip()
                acct_num = m.group(2).strip()
                amount_cents = parse_amount(m.group(3))

                entry_lines.append({
                    'csw_account': acct_name,
                    'csw_number': acct_num,
                    'amount_cents': amount_cents,
                })

                if acct_name not in seen_accounts:
                    seen_accounts[acct_name] = {'name': acct_name, 'number': acct_num}

        if entry_lines:
            entries.append({
                'num': aje_num,
                'date': entry_date,
                'description': description,
                'lines': entry_lines,
            })

    return {
        'format': 'venice',
        'entries': entries,
        'csw_accounts': list(seen_accounts.values()),
    }


def auto_match_accounts(csw_accounts):
    """Try to match CsW account names to Grid accounts.

    Match strategies (in order):
      1. Exact name match (case-insensitive)
      2. Grid account description contains CsW name (case-insensitive)
      3. CsW number matches Grid account_number field
      4. None — user must assign

    Args:
        csw_accounts: list of {'name': str, 'number': str}

    Returns:
        dict: {csw_name: {'id': int, 'name': str} or None}
    """
    all_accounts = get_accounts()
    suggestions = {}

    for csw in csw_accounts:
        csw_name = csw['name']
        csw_num = csw.get('number', '')
        match = None

        # Strategy 1: exact name match
        for a in all_accounts:
            if a['name'].lower() == csw_name.lower():
                match = {'id': a['id'], 'name': a['name']}
                break

        # Strategy 2: Grid description contains CsW name
        if not match:
            csw_lower = csw_name.lower()
            for a in all_accounts:
                if csw_lower in (a['description'] or '').lower():
                    match = {'id': a['id'], 'name': a['name']}
                    break

        # Strategy 3: CsW number matches Grid account_number
        if not match and csw_num:
            for a in all_accounts:
                if a['account_number'] and a['account_number'] == csw_num:
                    match = {'id': a['id'], 'name': a['name']}
                    break

        suggestions[csw_name] = match

    return suggestions


def ensure_journal_account(name, report_name):
    """Ensure a journal account exists and is on the given report.
    Creates the account (C-normal, posting) and places it if needed.
    Returns account_id.
    """
    acct = get_account_by_name(name)
    if acct:
        acct_id = acct['id']
    else:
        acct_id = add_account(name, 'C', f'Journal - {name}', 'posting')

    # Check if already on the report
    reports = get_reports()
    report = None
    for r in reports:
        if r['name'] == report_name:
            report = r
            break
    if report:
        items = get_report_items(report['id'])
        already_on = any(item['account_id'] == acct_id for item in items)
        if not already_on:
            add_report_item(report['id'], 'account', '', acct_id, indent=2)

    return acct_id


def import_aje_entries(entries, account_map, ref_prefix, journal_account=None):
    """Post parsed AJE entries as transactions, routing through a journal account.

    Each CaseWare AJE with N lines becomes N separate 2-line transactions:
    one line to the real account, one to the journal account (opposite sign).
    The journal account nets to zero but shows every entry in one ledger.

    Args:
        entries: list from parse_csw_aje()['entries']
        account_map: {csw_account_name: grid_account_id}
        ref_prefix: e.g. '25AJE'
        journal_account: name of journal account (e.g. '25AJE'). If provided,
            routes all legs through this account. If None, posts as compound txns.

    ALL OR NOTHING (v187): every entry is checked first (each CaseWare
    account mapped, each entry balanced); one problem refuses the whole file
    with every problem named, and nothing is posted. Then every leg posts in
    ONE transaction, tagged as one aje- batch (unimport removes it whole). It
    used to post entry by entry and skip the bad ones, and with journal
    routing a leg failing part way left the earlier legs of that entry posted
    and the journal account no longer netting to zero.

    Returns:
        dict: {posted: entries, skipped: 0, errors: [], batch: id}
    """
    problems, built = [], []
    for entry in entries:
        ref = f"{ref_prefix}{entry['num']}"
        lines = []
        for line in entry['lines']:
            grid_acct_id = account_map.get(line['csw_account'])
            if not grid_acct_id:
                problems.append(f"{ref}: unmapped account {line['csw_account']}")
                lines = None
                break
            lines.append((grid_acct_id, line['amount_cents'], entry['description']))
        if lines is None:
            continue
        total = sum(l[1] for l in lines)
        if total != 0:
            problems.append(f"{ref}: does not balance, off by {total/100:.2f}")
            continue
        built.append((ref, entry['date'], entry['description'], lines))
    if problems:
        raise ValueError(f"{len(problems)} of {len(entries)} AJE(s) cannot post, so NOTHING "
                         f"was posted: " + '; '.join(problems[:10])
                         + ('; ...' if len(problems) > 10 else ''))
    if not built:
        raise ValueError("No AJEs in the file.")
    journal_acct_id = ensure_journal_account(journal_account, 'AJE') if journal_account else None
    txns = []
    for ref, d, desc, lines in built:
        if journal_acct_id:
            # Route each leg through the journal account as its own 2-line txn
            txns += [(d, ref, desc, [(a, amt, ld), (journal_acct_id, -amt, ld)])
                     for a, amt, ld in lines]
        else:
            txns.append((d, ref, desc, lines))       # legacy: one compound txn
    with get_db() as db:
        batch, _ = _post_batch_db(db, txns, 'aje')
    return {'posted': len(built), 'skipped': 0, 'errors': [], 'batch': batch}


def process_aje_file(file_path, ref_prefix, journal_account=None, ye_date=None):
    """Full AJE pipeline: detect format, parse native entries, map accounts, post.

    Native QuickBooks IIF (.iif) and Venice/MYOB (.txt, .ven) files are parsed
    directly and locally via parse_csw_aje() with zero external API calls.
    For PDF, image, Excel, or CSV adjusting entries, have your AI agent read
    the document locally and post via post_aje / post_transaction.
    No year-end rollforward: the perpetual RE model re-derives opening/closing RE
    automatically, so prior-period AJEs are just ordinary dated postings.

    Args:
        file_path: Path to the native AJE document (.iif, .txt, .ven)
        ref_prefix: Reference prefix for posted entries (e.g. '25AJE')
        journal_account: Journal account name (defaults to ref_prefix)
        ye_date: Accepted for backward compatibility; ignored (no rollforward).

    Returns:
        dict with: extraction_result, mapping, posting_result, reroll_result
    """
    if journal_account is None:
        journal_account = ref_prefix

    ext = os.path.splitext(file_path)[1].lower()
    native_formats = {'.iif', '.txt', '.ven'}

    # Step 1: Extract entries (100% local, native formats only)
    if ext in native_formats:
        parsed = parse_csw_aje(file_path)
        entries = parsed['entries']
        csw_accounts = parsed['csw_accounts']
        extraction_result = {'format': parsed['format'], 'entry_count': len(entries)}
    else:
        raise ValueError(
            f"Unsupported AJE file format '{ext or '(none)'}'. "
            "Native QuickBooks IIF (.iif) and Venice/MYOB (.txt, .ven) files are "
            "supported directly and locally without any external API calls. "
            "For PDF, image, Excel, or CSV adjusting entries, have your AI agent "
            "read the document and post via post_aje / post_transaction."
        )

    if not entries:
        return {'extraction_result': extraction_result, 'mapping': {},
                'posting_result': {'posted': 0, 'skipped': 0, 'errors': []},
                'reroll_result': None}

    # Step 2: Map accounts
    mapping = auto_match_accounts(csw_accounts)

    # Build account_map: csw_name -> grid_account_id
    account_map = {}
    unmatched = []
    for csw_name, match in mapping.items():
        if match:
            account_map[csw_name] = match['id']
        else:
            unmatched.append(csw_name)

    # Step 3: Post AJEs. No year-end rollforward in the perpetual model — prior-period
    # adjustments are ordinary dated postings that auto-re-derive opening/closing RE.
    posting_result = import_aje_entries(entries, account_map, ref_prefix, journal_account)
    reroll_result = None

    return {
        'extraction_result': extraction_result,
        'mapping': {k: v for k, v in mapping.items()},
        'unmatched_accounts': unmatched,
        'posting_result': posting_result,
        'reroll_result': reroll_result,
    }


# ─── Invoicing (posted AR entry -> PDF + handoff) ───────────────────
# An invoice is NOT a separate database that can drift from the ledger.
# It is a posted AR transaction rendered to PDF with the customer's contact
# block, company header, optional payment URL, and a structured email_draft
# so a human can attach the PDF or an AI agent can hand it to Stripe/Gmail.
# Stored in meta (no schema change; BOOK_FORMAT stays 1).

INVOICE_META_KEY = 'invoice_settings'
_INVOICE_DEFAULTS = {
    'address': '',
    'email': '',
    'tax_number': '',
    'pay_url': '',
    'payment_note': '',
    'terms_days': 30,
    'currency': '',
}


def _validate_pay_url(url):
    u = str(url or '').strip()
    if not u:
        return ''
    if not (u.startswith('https://') or u.startswith('http://')):
        raise ValueError("Payment URL must start with https:// or http:// (or be blank).")
    if any(ch.isspace() for ch in u):
        raise ValueError("Payment URL must not contain spaces.")
    return u


def _validate_terms_days(val, allow_none=False):
    if val is None or str(val).strip() == '':
        if allow_none:
            return None
        return 30
    try:
        n = int(str(val).strip())
    except ValueError:
        raise ValueError(f"Invalid terms_days '{val}': must be a whole number of days (0 or more).")
    if n < 0 or n > 3650:
        raise ValueError(f"terms_days must be between 0 and 3650 (got {n}).")
    return n


def get_invoice_settings():
    """Company-level invoice header and payment defaults (stored in meta)."""
    import json
    raw = get_meta(INVOICE_META_KEY, '')
    out = dict(_INVOICE_DEFAULTS)
    if raw:
        try:
            saved = json.loads(raw)
            if isinstance(saved, dict):
                for k in out:
                    if k in saved and saved[k] is not None:
                        out[k] = saved[k]
        except ValueError:
            pass
    out['terms_days'] = _validate_terms_days(out.get('terms_days', 30))
    return out


def set_invoice_settings(address=None, email=None, tax_number=None,
                         pay_url=None, payment_note=None, terms_days=None,
                         currency=None):
    """Update company invoice defaults. Absent/None fields stay unchanged."""
    import json
    cur = get_invoice_settings()
    if address is not None:
        cur['address'] = str(address).strip()
    if email is not None:
        cur['email'] = str(email).strip()
    if tax_number is not None:
        cur['tax_number'] = str(tax_number).strip()
    if pay_url is not None:
        cur['pay_url'] = _validate_pay_url(pay_url)
    if payment_note is not None:
        cur['payment_note'] = str(payment_note).strip()
    if terms_days is not None:
        cur['terms_days'] = _validate_terms_days(terms_days)
    if currency is not None:
        cur['currency'] = str(currency).strip().upper()[:10]
    set_meta(INVOICE_META_KEY, json.dumps(cur))
    return cur


def get_contact(account_name):
    """Return customer/vendor contact block for an account (defaults from account)."""
    import json
    acct = get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: '{account_name}'")
    raw = get_meta(f"contact_{acct['id']}", '')
    saved = {}
    if raw:
        try:
            parsed = json.loads(raw)
            if isinstance(parsed, dict):
                saved = parsed
        except ValueError:
            pass
    return {
        'account': acct['name'],
        'account_id': acct['id'],
        'name': (saved.get('name') or '').strip() or acct['description'] or acct['name'],
        'email': (saved.get('email') or '').strip(),
        'address': (saved.get('address') or '').strip(),
        'terms_days': saved.get('terms_days', None),
        'pay_url': (saved.get('pay_url') or '').strip(),
    }


def set_contact(account_name, name=None, email=None, address=None,
                terms_days=None, pay_url=None):
    """Save contact details for a posting account (e.g. AR.ACME). None = unchanged."""
    import json
    acct = get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: '{account_name}'")
    if acct['account_type'] == 'total':
        raise ValueError(f"Cannot set a contact on total account '{acct['name']}'.")
    raw = get_meta(f"contact_{acct['id']}", '')
    cur = {}
    if raw:
        try:
            parsed = json.loads(raw)
            if isinstance(parsed, dict):
                cur = parsed
        except ValueError:
            pass
    if name is not None:
        cur['name'] = str(name).strip()
    if email is not None:
        cur['email'] = str(email).strip()
    if address is not None:
        cur['address'] = str(address).strip()
    if terms_days is not None:
        cur['terms_days'] = _validate_terms_days(terms_days, allow_none=True)
    if pay_url is not None:
        cur['pay_url'] = _validate_pay_url(pay_url)
    set_meta(f"contact_{acct['id']}", json.dumps(cur))
    return get_contact(acct['name'])


def list_contacts():
    """Return all accounts that have saved contact info, sorted by account name."""
    import json
    with get_db() as db:
        rows = db.execute("SELECT key, value FROM meta WHERE key LIKE 'contact_%'").fetchall()
        accts = {r['id']: dict(r) for r in db.execute("SELECT id, name, description FROM accounts").fetchall()}
    out = []
    for r in rows:
        suffix = r['key'][8:]
        if not suffix.isdigit():
            continue
        aid = int(suffix)
        acct = accts.get(aid)
        if not acct:
            continue
        try:
            saved = json.loads(r['value']) if r['value'] else {}
        except ValueError:
            saved = {}
        out.append({
            'account': acct['name'],
            'account_id': aid,
            'name': (saved.get('name') or '').strip() or acct['description'] or acct['name'],
            'email': (saved.get('email') or '').strip(),
            'address': (saved.get('address') or '').strip(),
            'terms_days': saved.get('terms_days', None),
            'pay_url': (saved.get('pay_url') or '').strip(),
        })
    out.sort(key=lambda c: c['account'].upper())
    return out


def _invoice_tax_accounts(db):
    names = set()
    for r in db.execute("SELECT collected_account, paid_account FROM tax_codes").fetchall():
        for col in ('collected_account', 'paid_account'):
            if r[col]:
                names.add(r[col].strip().upper())
    return names


def _is_ar_like(acct_name, acct_id, db):
    up = (acct_name or '').upper()
    if up == 'AR' or up.startswith('AR.'):
        return True
    if db.execute("SELECT 1 FROM meta WHERE key=?", (f"contact_{acct_id}",)).fetchone():
        return True
    rows = db.execute(
        "SELECT total_to_1, total_to_2, total_to_3, total_to_4, total_to_5, total_to_6 "
        "FROM report_items WHERE account_id=?", (acct_id,)
    ).fetchall()
    for r in rows:
        for i in range(1, 7):
            t = (r[f'total_to_{i}'] or '').upper()
            if t in ('AR', 'ARDET', 'TOTAR'):
                return True
    return False


def build_invoice_data(txn_id, pay_url=None, due_date=None, note=None,
                       customer_account=None):
    """Build structured invoice data from a posted transaction (read-only).

    An invoice is a posted transaction with a positive debit leg to a customer
    AR account (or a single debit leg for cash/custom accounts). Returns all
    data needed by pdf_reports.invoice_pdf() plus an email_draft dict for
    agent or human delivery.
    """
    txn, lines = get_transaction(int(txn_id))
    if not txn:
        raise ValueError(f"Transaction #{txn_id} not found.")
    if not lines:
        raise ValueError(f"Transaction #{txn_id} has no lines.")

    with get_db() as db:
        tax_accts = _invoice_tax_accounts(db)
        if customer_account:
            target = customer_account.strip().upper()
            matches = [l for l in lines if l['account_name'].upper() == target]
            if not matches:
                raise ValueError(
                    f"Account '{customer_account}' is not on transaction #{txn_id}."
                )
            pos = [l for l in matches if l['amount'] > 0]
            if not pos:
                raise ValueError(
                    f"Account '{customer_account}' on transaction #{txn_id} is not a positive debit "
                    f"(invoices require a debit to the customer account)."
                )
            ar_line = pos[0]
        else:
            pos_lines = [l for l in lines if l['amount'] > 0]
            if not pos_lines:
                raise ValueError(f"Transaction #{txn_id} has no positive debit line.")
            ar_candidates = [l for l in pos_lines
                             if _is_ar_like(l['account_name'], l['account_id'], db)]
            if len(ar_candidates) == 1:
                ar_line = ar_candidates[0]
            elif len(ar_candidates) > 1:
                names = ', '.join(l['account_name'] for l in ar_candidates)
                raise ValueError(
                    f"Transaction #{txn_id} has multiple customer/AR debit lines ({names}). "
                    f"Pass customer_account to pick one."
                )
            elif len(pos_lines) == 1:
                ar_line = pos_lines[0]
            else:
                names = ', '.join(l['account_name'] for l in pos_lines)
                raise ValueError(
                    f"Transaction #{txn_id} has multiple debit lines ({names}) and none is an AR/contact account. "
                    f"Pass customer_account to pick the customer leg."
                )

    company = get_meta('company_name', 'My Books')
    settings = get_invoice_settings()
    contact = get_contact(ar_line['account_name'])

    line_items = []
    tax_lines = []
    for l in lines:
        if l['id'] == ar_line['id']:
            continue
        amt = -int(l['amount'])   # credit to revenue/tax = positive invoice charge
        up = (l['account_name'] or '').upper()
        if up in tax_accts or up.startswith(('GST.', 'HST.', 'TAX.')):
            tax_lines.append({
                'account': l['account_name'],
                'label': (l['acct_desc'] or '').strip() or l['account_name'],
                'amount_cents': amt,
            })
        else:
            desc = ((l['description'] or '').strip()
                    or (txn['description'] or '').strip()
                    or (l['acct_desc'] or '').strip()
                    or l['account_name'])
            line_items.append({
                'account': l['account_name'],
                'description': desc,
                'amount_cents': amt,
            })

    subtotal_cents = sum(i['amount_cents'] for i in line_items)
    tax_cents = sum(t['amount_cents'] for t in tax_lines)
    total_cents = int(ar_line['amount'])
    if subtotal_cents + tax_cents != total_cents:
        raise ValueError(
            f"Transaction #{txn_id} lines do not foot to customer debit "
            f"({subtotal_cents} + {tax_cents} != {total_cents})."
        )

    inv_num = (txn['reference'] or '').strip() or f"INV-{txn['id']}"
    inv_date = txn['date']
    terms_days = contact['terms_days'] if contact['terms_days'] is not None else settings['terms_days']
    if due_date and str(due_date).strip():
        dd = normalize_date(str(due_date).strip())
        if not dd:
            raise ValueError(f"Invalid due_date '{due_date}'. Use YYYY-MM-DD.")
        due_str = dd
    else:
        dt = datetime.strptime(inv_date[:10], '%Y-%m-%d') + timedelta(days=terms_days)
        due_str = dt.strftime('%Y-%m-%d')

    if pay_url is not None and str(pay_url).strip() != '':
        final_pay_url = _validate_pay_url(pay_url)
    elif contact['pay_url']:
        final_pay_url = contact['pay_url']
    else:
        final_pay_url = settings['pay_url']

    currency = settings['currency']
    total_fmt = f"${total_cents / 100:,.2f}" + (f" {currency}" if currency else "")
    payment_note = settings['payment_note']
    memo = str(note or '').strip()

    body_lines = [
        f"Hello {contact['name']},",
        "",
        f"Please find attached invoice {inv_num} dated {inv_date} for {total_fmt}.",
        f"Due date: {due_str}" + (f" (Net {terms_days})" if terms_days else " (Due on receipt)"),
    ]
    if final_pay_url:
        body_lines.extend(["", f"Pay online: {final_pay_url}"])
    if payment_note:
        body_lines.extend(["", payment_note])
    if memo:
        body_lines.extend(["", memo])
    body_lines.extend(["", "Thank you,", company])

    return {
        'txn_id': txn['id'],
        'invoice_number': inv_num,
        'date': inv_date,
        'due_date': due_str,
        'terms_days': terms_days,
        'company': {
            'name': company,
            'address': settings['address'],
            'email': settings['email'],
            'tax_number': settings['tax_number'],
        },
        'customer': contact,
        'line_items': line_items,
        'tax_lines': tax_lines,
        'subtotal_cents': subtotal_cents,
        'tax_cents': tax_cents,
        'total_cents': total_cents,
        'total_formatted': total_fmt,
        'currency': currency,
        'pay_url': final_pay_url,
        'payment_note': payment_note,
        'note': memo,
        'email_draft': {
            'to': contact['email'],
            'subject': f"Invoice {inv_num} from {company} ({total_fmt})",
            'body': "\n".join(body_lines),
        },
    }


def default_invoice_path(inv_number):
    """Default PDF output path: <book_dir>/invoices/INV-<safe_ref>.pdf."""
    base = client_dir() or os.getcwd()
    safe = _re.sub(r'[^A-Za-z0-9._-]+', '-', str(inv_number or 'invoice')).strip('-') or 'invoice'
    if not safe.upper().startswith('INV-'):
        safe = f"INV-{safe}"
    return os.path.join(base, 'invoices', f"{safe}.pdf")


def _next_invoice_number(customer_acct=None):
    """Pick next invoice reference: customer account's next_ref if set, else
    auto-increment INV-1001 above existing numeric/INV- refs."""
    if customer_acct and customer_acct['next_ref']:
        return str(customer_acct['next_ref'])
    highest = 1000
    with get_db() as db:
        for (ref,) in db.execute("SELECT reference FROM transactions WHERE reference != ''").fetchall():
            m = _re.match(r'^(?:INV-)?(\d+)$', (ref or '').strip(), _re.I)
            if m:
                n = int(m.group(1))
                if n > highest:
                    highest = n
    return f"INV-{highest + 1}"


def _make_customer_code(name):
    """Derive a clean unique AR.<CODE> account name from a customer name."""
    cleaned = _re.sub(r'[^A-Za-z0-9]+', '', (name or '').upper())[:12] or 'CUST'
    base = f"AR.{cleaned}"
    cand = base
    n = 2
    while get_account_by_name(cand):
        cand = f"{base}{n}"
        n += 1
    return cand


def create_invoice(customer_account=None, date_str=None, items=None,
                   reference=None, pay_url=None, due_date=None, note=None,
                   new_customer_name=None, new_customer_email=None,
                   new_customer_address=None):
    """Post a balanced AR invoice transaction and return build_invoice_data().

    Single model door for GUI, MCP, and CLI manual invoice creation:
    - Either pick an existing customer_account (e.g. AR.ACME) OR pass
      new_customer_name (auto-creates AR.<CODE> on the AR subledger + saves contact).
    - items: list of {'description': str, 'account': str (default REV.SVC),
      'amount_cents': int (>0, net before tax), 'tax_code': str (optional)}.
    - Tax is tax-EXCLUSIVE on customer invoices: tax = round(net * rate / 100),
      posted to the tax code's collected_account (fallback GST.OUT).
    - Posts through add_transaction() so lock dates, fiscal ceiling, and audit
      trail apply identically on every door.
    """
    if not items or not isinstance(items, list):
        raise ValueError("An invoice requires at least one line item.")

    d_norm = normalize_date(str(date_str or '').strip()) if date_str else date.today().isoformat()
    if not d_norm:
        raise ValueError(f"Invalid invoice date '{date_str}'. Use YYYY-MM-DD.")

    # Resolve or create customer AR account
    cust_acct = None
    if customer_account and str(customer_account).strip():
        cust_acct = get_account_by_name(str(customer_account).strip())
        if not cust_acct:
            raise ValueError(f"Customer account not found: '{customer_account}'")
        if cust_acct['account_type'] == 'total':
            raise ValueError(f"'{cust_acct['name']}' is a total account; pick a customer detail account.")
    elif new_customer_name and str(new_customer_name).strip():
        cname = str(new_customer_name).strip()
        # Ensure AR subledger report exists so customer rolls cleanly into BS
        ar_rpt = find_report_by_name('AR')
        if not ar_rpt:
            setup_detailed_ar()
            ar_rpt = find_report_by_name('AR')
        code = _make_customer_code(cname)
        aid = add_account(code, 'D', cname, 'posting')
        if ar_rpt:
            ardet = get_account_by_name('ARDET')
            add_report_item(ar_rpt['id'], 'account', account_id=aid,
                            description=cname, indent=1,
                            total_to_1=ardet['name'] if ardet else '')
        cust_acct = get_account(aid)
        set_contact(code, name=cname,
                    email=(new_customer_email or '').strip() if new_customer_email is not None else '',
                    address=(new_customer_address or '').strip() if new_customer_address is not None else '')
    else:
        raise ValueError("Choose a customer account or enter a new customer name.")

    # Build double-entry lines: credit revenue lines + credit tax lines, debit AR total
    rev_lines = []
    tax_totals = {}   # tax_acct_id -> [tax_acct_name, cents, label]
    subtotal = 0
    for idx, it in enumerate(items, 1):
        desc = str(it.get('description', '') or '').strip()
        if not desc:
            raise ValueError(f"Line {idx}: description is required.")
        amt = int(it.get('amount_cents', 0))
        if amt == 0:
            raise ValueError(f"Line {idx}: amount cannot be zero.")
        acct_name = str(it.get('account', '') or 'REV.SVC').strip()
        acct = get_account_by_name(acct_name)
        if not acct:
            raise ValueError(f"Line {idx}: revenue account '{acct_name}' not found.")
        if acct['account_type'] == 'total':
            raise ValueError(f"Line {idx}: '{acct['name']}' is a total account.")
        rev_lines.append((acct['id'], -amt, desc))
        subtotal += amt

        tc_id = str(it.get('tax_code', '') or '').strip()
        if tc_id:
            tc = get_tax_code(tc_id)
            if not tc:
                raise ValueError(f"Line {idx}: tax code '{tc_id}' not found.")
            rate = float(tc['rate_percent'] or 0)
            if rate > 0:
                tax_cents = int(round(amt * rate / 100.0))
                if tax_cents:
                    t_acct_name = (tc['collected_account'] or '').strip() or 'GST.OUT'
                    t_acct = get_account_by_name(t_acct_name)
                    if not t_acct:
                        raise ValueError(
                            f"Line {idx}: tax account '{t_acct_name}' for code '{tc['id']}' not found in chart."
                        )
                    prev = tax_totals.get(t_acct['id'])
                    if prev:
                        prev[1] += tax_cents
                    else:
                        tax_totals[t_acct['id']] = [t_acct['name'], tax_cents, tc['description'] or tc['id']]

    total_tax = sum(v[1] for v in tax_totals.values())
    total_due = subtotal + total_tax
    if total_due <= 0:
        raise ValueError("Invoice total must be greater than zero.")

    # Validate pay_url & due_date BEFORE posting so nothing posts on bad input
    if pay_url is not None and str(pay_url).strip() != '':
        _validate_pay_url(pay_url)
    if due_date and str(due_date).strip():
        if not normalize_date(str(due_date).strip()):
            raise ValueError(f"Invalid due_date '{due_date}'. Use YYYY-MM-DD.")

    ref = str(reference or '').strip() or _next_invoice_number(cust_acct)
    first_desc = items[0].get('description', '').strip()
    txn_desc = f"Invoice {ref} — {cust_acct['description'] or cust_acct['name']}"
    if first_desc:
        txn_desc = first_desc[:80]

    txn_lines = [(cust_acct['id'], total_due, f"Invoice {ref}")]
    txn_lines.extend(rev_lines)
    for t_aid, (_tname, t_cents, t_lbl) in tax_totals.items():
        txn_lines.append((t_aid, -t_cents, t_lbl))

    txn_id = add_transaction(d_norm, ref, txn_desc, txn_lines)
    # Bump customer next_ref if we consumed it
    if cust_acct['next_ref'] and ref == str(cust_acct['next_ref']):
        bump_next_ref(cust_acct['id'])

    return build_invoice_data(txn_id, pay_url=pay_url, due_date=due_date,
                              note=note, customer_account=cust_acct['name'])


def list_invoices(limit=100):
    """List posted AR/customer debit transactions (newest first) for /invoices."""
    with get_db() as db:
        rows = db.execute("""
            SELECT t.id as txn_id, t.date, t.reference, t.description,
                   l.amount as total_cents, a.id as acct_id, a.name as acct_name,
                   a.description as acct_desc
            FROM transactions t
            JOIN lines l ON l.transaction_id = t.id
            JOIN accounts a ON l.account_id = a.id
            WHERE l.amount > 0
              AND (UPPER(a.name) = 'AR'
                   OR UPPER(a.name) LIKE 'AR.%'
                   OR EXISTS (SELECT 1 FROM meta m WHERE m.key = 'contact_' || a.id))
            ORDER BY t.date DESC, t.id DESC
            LIMIT ?
        """, (int(limit),)).fetchall()
    settings = get_invoice_settings()
    currency = settings['currency']
    out = []
    seen = set()
    for r in rows:
        if r['txn_id'] in seen:
            continue
        seen.add(r['txn_id'])
        contact = get_contact(r['acct_name'])
        inv_num = (r['reference'] or '').strip() or f"INV-{r['txn_id']}"
        total_cents = int(r['total_cents'])
        out.append({
            'txn_id': r['txn_id'],
            'invoice_number': inv_num,
            'date': r['date'],
            'description': r['description'] or '',
            'customer_account': r['acct_name'],
            'customer_name': contact['name'],
            'customer_email': contact['email'],
            'total_cents': total_cents,
            'total_formatted': f"${total_cents / 100:,.2f}" + (f" {currency}" if currency else ""),
        })
    return out


def create_demo_books(path, tax_preset='none'):
    """Build a realistic, self-contained demo company so first-time users see
    live Balance Sheet, Income Statement, Ledgers, and printable PDF invoices
    in 5 seconds."""
    create_starter_books(path, 'Apex Advisory Studio', '12-31',
                         business_type='services', working_year=2026,
                         tax_preset=tax_preset,
                         custom_tax={'code': 'TX', 'description': 'Sales Tax 5%',
                                     'rate': 5.0, 'account': 'TAX.OUT'} if tax_preset == 'none' else None)
    set_invoice_settings(
        address='200 Market Street, Suite 400',
        email='billing@apexadvisory.example',
        tax_number='TAX-904812',
        pay_url='https://pay.example.com/apex-advisory',
        payment_note='Bank transfer or online card payment accepted. Thank you!',
        terms_days=30,
        currency='USD',
    )
    setup_detailed_ar()
    ar_rpt = find_report_by_name('AR')
    ar1 = add_account('AR.NORTHWOOD', 'D', 'Northwood Logistics Inc')
    ar2 = add_account('AR.BRIGHTLINE', 'D', 'Brightline Design Co')
    if ar_rpt:
        add_report_item(ar_rpt['id'], 'account', account_id=ar1, description='Northwood Logistics Inc', indent=1, total_to_1='ARDET')
        add_report_item(ar_rpt['id'], 'account', account_id=ar2, description='Brightline Design Co', indent=1, total_to_1='ARDET')
    set_contact('AR.NORTHWOOD', name='Northwood Logistics Inc', email='ap@northwood.example',
                address='850 Harbor Blvd\nSeattle, WA 98101', terms_days=30)
    set_contact('AR.BRIGHTLINE', name='Brightline Design Co', email='finance@brightline.example',
                address='410 Oak Ave\nAustin, TX 78701', terms_days=15)

    bank = get_account_by_name('BANK.CHQ')['id']
    cap = get_account_by_name('CAPITAL')['id']
    rent = get_account_by_name('EX.RENT')['id']
    comp = get_account_by_name('EX.COMP')['id']
    office = get_account_by_name('EX.OFFICE')['id']
    sc = get_account_by_name('EX.SC')['id']
    phone = get_account_by_name('EX.PHONE')['id']
    tax_code = 'G5' if tax_preset == 'canada' else 'TX'

    add_transaction('2026-01-02', 'INIT', 'Founder initial capital', [(bank, 2500000, ''), (cap, -2500000, '')])
    first_inv = create_invoice(
        customer_account='AR.NORTHWOOD', date_str='2026-01-15', reference='INV-1001',
        items=[{'description': 'January Operations Advisory Retainer', 'account': 'REV.SVC',
                'amount_cents': 650000, 'tax_code': tax_code}],
    )
    add_transaction('2026-01-29', 'PMT-1001', 'Payment — Northwood INV-1001',
                    [(bank, first_inv['total_cents'], ''), (ar1, -first_inv['total_cents'], '')])
    add_transaction('2026-02-01', 'RENT-02', 'Studio office rent — February', [(rent, 220000, ''), (bank, -220000, '')])
    add_transaction('2026-02-05', 'SW-01', 'Cloud & accounting tools', [(comp, 18500, ''), (bank, -18500, '')])
    add_transaction('2026-02-10', 'OFF-01', 'Monitor & desk supplies', [(office, 42000, ''), (bank, -42000, '')])
    add_transaction('2026-02-14', 'TEL-01', 'Business fiber & mobile', [(phone, 14500, ''), (bank, -14500, '')])
    add_transaction('2026-02-28', 'FEE-02', 'Monthly business banking fee', [(sc, 1995, ''), (bank, -1995, '')])
    create_invoice(
        customer_account='AR.BRIGHTLINE', date_str='2026-03-01', reference='INV-1002',
        items=[
            {'description': 'Q1 Financial Systems Architecture', 'account': 'REV.SVC',
             'amount_cents': 480000, 'tax_code': tax_code},
            {'description': 'Executive Workshop (2 hrs)', 'account': 'REV.SVC',
             'amount_cents': 60000, 'tax_code': tax_code},
        ],
    )
    return path





