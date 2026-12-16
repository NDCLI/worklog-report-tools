import concurrent.futures
import json
import os
import shutil
import threading
import time
import urllib.parse
from typing import Callable, Dict, List, Optional, Tuple

import requests
from requests.adapters import HTTPAdapter
from PyQt6.QtCore import Qt, QThread, QTimer, QUrl, pyqtSignal
from PyQt6.QtWidgets import (
    QDialog,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
)


_SHARED_PROFILE = None
_META_LOCK = threading.Lock()
_UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
_MULTIPART_MIN_BYTES = 1_500_000
_RANGE_PARTS = 6
_CHUNK_SIZE = 262144


def get_sp_profile(cache_dir: str):
    """Return a singleton persistent QWebEngineProfile for SharePoint login."""
    global _SHARED_PROFILE
    if _SHARED_PROFILE is None:
        from PyQt6.QtWebEngineCore import QWebEngineProfile

        os.makedirs(cache_dir, exist_ok=True)
        prof_dir = os.path.join(cache_dir, "sp_web_profile")
        http_dir = os.path.join(cache_dir, "sp_web_cache")
        os.makedirs(prof_dir, exist_ok=True)
        os.makedirs(http_dir, exist_ok=True)
        prof = QWebEngineProfile("WorklogSharePointProfile")
        prof.setPersistentStoragePath(prof_dir)
        prof.setCachePath(http_dir)
        prof.setPersistentCookiesPolicy(QWebEngineProfile.PersistentCookiesPolicy.ForcePersistentCookies)
        _SHARED_PROFILE = prof
    return _SHARED_PROFILE


def _cookies_path(cache_dir: str) -> str:
    return os.path.join(cache_dir, "sp_cookies.json")


def load_saved_sp_cookies(cache_dir: str) -> Dict[str, str]:
    p = _cookies_path(cache_dir)
    if not os.path.isfile(p):
        return {}
    try:
        data = json.load(open(p, "r", encoding="utf-8"))
        return data.get("cookies") or {}
    except Exception:
        return {}


def save_sp_cookies(cache_dir: str, host: str, cookies: Dict[str, str]):
    os.makedirs(cache_dir, exist_ok=True)
    try:
        with open(_cookies_path(cache_dir), "w", encoding="utf-8") as f:
            json.dump({"host": host, "cookies": cookies}, f, indent=2)
    except Exception:
        pass


def has_saved_sp_session(cache_dir: str) -> Optional[str]:
    p = _cookies_path(cache_dir)
    if not os.path.isfile(p):
        return None
    try:
        data = json.load(open(p, "r", encoding="utf-8"))
        ck = data.get("cookies") or {}
        if ck.get("FedAuth") or ck.get("rtFa"):
            return data.get("host") or "SharePoint"
    except Exception:
        pass
    return None


def clear_sp_session(cache_dir: str):
    if _SHARED_PROFILE is not None:
        try:
            _SHARED_PROFILE.cookieStore().deleteAllCookies()
        except Exception:
            pass
    for d in ("sp_web_profile", "sp_web_cache"):
        dp = os.path.join(cache_dir, d)
        if os.path.isdir(dp):
            shutil.rmtree(dp, ignore_errors=True)
    for fn in ("sp_cookies.json", "sp_session.txt", "sp_cache_meta.json"):
        p = os.path.join(cache_dir, fn)
        if os.path.isfile(p):
            try:
                os.remove(p)
            except Exception:
                pass


def _atomic_replace(src: str, dst: str, retries: int = 10, base_delay: float = 0.08):
    """Replace dst with src, retrying briefly on transient Windows Defender/AV locks."""
    for attempt in range(retries):
        try:
            os.replace(src, dst)
            return
        except PermissionError:
            if attempt == retries - 1:
                raise
            time.sleep(base_delay * (attempt + 1))


def _meta_path(cache_dir: str) -> str:
    return os.path.join(cache_dir, "sp_cache_meta.json")


def load_sp_cache_meta(cache_dir: str) -> Dict[str, dict]:
    p = _meta_path(cache_dir)
    with _META_LOCK:
        if not os.path.isfile(p):
            return {}
        try:
            with open(p, "r", encoding="utf-8") as f:
                data = json.load(f)
            return data if isinstance(data, dict) else {}
        except Exception:
            return {}


def _update_sp_cache_meta(cache_dir: str, updates: Dict[str, dict]):
    if not updates:
        return
    os.makedirs(cache_dir, exist_ok=True)
    p = _meta_path(cache_dir)
    with _META_LOCK:
        current: Dict[str, dict] = {}
        if os.path.isfile(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, dict):
                    current = loaded
            except Exception:
                current = {}
        current.update(updates)
        tmp = f"{p}.tmp.{threading.get_ident()}"
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(current, f, ensure_ascii=False, indent=2)
            _atomic_replace(tmp, p)
        except Exception:
            try:
                if os.path.exists(tmp):
                    os.remove(tmp)
            except Exception:
                pass


def extract_sp_site_url(*urls: str) -> str:
    """Return the SharePoint site URL (NOT Excel Online) to open for clean sign-in."""
    for u in urls:
        u = (u or "").strip()
        if not u.startswith("http"):
            continue
        parsed = urllib.parse.urlparse(u)
        if not parsed.netloc:
            continue
        decoded = urllib.parse.unquote(parsed.path or "")
        idx = decoded.lower().find("/sites/")
        if idx >= 0:
            parts = [p for p in decoded[idx:].split("/") if p]
            if len(parts) >= 2:
                return f"{parsed.scheme}://{parsed.netloc}/sites/{parts[1]}"
        return f"{parsed.scheme}://{parsed.netloc}"
    return "https://www.office.com/login"


def build_download_candidates(raw_url: str):
    """Return ordered list of direct download URLs for a SharePoint link (including Doc.aspx?sourcedoc=...)."""
    url = (raw_url or "").strip()
    if not url:
        return []
    parsed = urllib.parse.urlparse(url)
    decoded_path = urllib.parse.unquote(parsed.path or "")
    qs = urllib.parse.parse_qs(parsed.query, keep_blank_values=True)
    candidates = []

    idx = decoded_path.lower().find("/sites/")
    site_prefix = ""
    site_rel = ""
    if idx >= 0:
        site_rel = decoded_path[idx:]
        parts = [p for p in site_rel.split("/") if p]
        if len(parts) >= 2 and parts[0].lower() == "sites":
            site_prefix = f"/sites/{parts[1]}"

    # Handle _layouts/15/Doc.aspx?sourcedoc={GUID}&file=... links
    sourcedoc_vals = qs.get("sourcedoc") or qs.get("UniqueId") or []
    sourcedoc = (sourcedoc_vals[0] if sourcedoc_vals else "").strip()
    guid = sourcedoc.strip("{}").strip()
    file_vals = qs.get("file") or []
    file_name = (file_vals[0] if file_vals else "").strip()

    if site_prefix and guid:
        # 1. SharePoint REST API GetFileById (works regardless of folder path)
        candidates.append(
            f"{parsed.scheme}://{parsed.netloc}{site_prefix}/_api/web/GetFileById('{guid}')/$value"
        )
        # 2. Classic SharePoint download.aspx with UniqueId
        uid_q = urllib.parse.urlencode({"UniqueId": guid})
        candidates.append(
            f"{parsed.scheme}://{parsed.netloc}{site_prefix}/_layouts/15/download.aspx?{uid_q}"
        )

    if site_prefix and site_rel and "_layouts/" not in site_rel.lower():
        # Standard direct path link: /sites/<site>/Shared Documents/file.xlsx
        escaped_rel = urllib.parse.quote(site_rel.replace("'", "''"), safe="/")
        candidates.append(
            f"{parsed.scheme}://{parsed.netloc}{site_prefix}/_api/web/"
            f"GetFileByServerRelativeUrl('{escaped_rel}')/$value"
        )
        src_q = urllib.parse.urlencode({"SourceUrl": site_rel}, quote_via=urllib.parse.quote)
        candidates.append(
            f"{parsed.scheme}://{parsed.netloc}{site_prefix}/_layouts/15/download.aspx?{src_q}"
        )
    elif site_prefix and file_name:
        # Fallback: try Shared Documents/<file_name>
        rel_guess = f"{site_prefix}/Shared Documents/{file_name}"
        escaped_rel = urllib.parse.quote(rel_guess.replace("'", "''"), safe="/")
        candidates.append(
            f"{parsed.scheme}://{parsed.netloc}{site_prefix}/_api/web/"
            f"GetFileByServerRelativeUrl('{escaped_rel}')/$value"
        )

    # Final fallback: Sharing link with download=1
    qs_dl = {k: list(v) for k, v in qs.items()}
    qs_dl.pop("web", None)
    qs_dl["download"] = ["1"]
    candidates.append(urllib.parse.urlunparse(parsed._replace(query=urllib.parse.urlencode(qs_dl, doseq=True))))
    return candidates


class SessionExpiredError(RuntimeError):
    """Raised when SharePoint cookies are missing or expired and re-login is needed."""


def _is_login_redirect(resp: requests.Response) -> bool:
    loc = (resp.headers.get("Location") or "").lower()
    return resp.status_code in (401, 403) or (
        resp.status_code in (301, 302, 303, 307, 308)
        and ("login.microsoftonline.com" in loc or "authenticate.aspx" in loc or "login.live.com" in loc)
    )


def _create_sp_session(cookies: Dict[str, str], pool_size: int = 16) -> requests.Session:
    sess = requests.Session()
    adapter = HTTPAdapter(pool_connections=pool_size, pool_maxsize=pool_size)
    sess.mount("https://", adapter)
    sess.mount("http://", adapter)
    sess.cookies.update(cookies)
    sess._sp_cookies_loaded = True  # type: ignore[attr-defined]
    return sess


def _is_valid_cached_xlsx(path: str, expected_length: int) -> bool:
    if expected_length <= 0 or not os.path.isfile(path):
        return False
    try:
        if os.path.getsize(path) != expected_length:
            return False
        with open(path, "rb") as f:
            return f.read(2) == b"PK"
    except OSError:
        return False


def _query_sp_file_metadata(
    raw_url: str,
    cookies: Dict[str, str],
    session: Optional[requests.Session] = None,
) -> Dict[str, object]:
    """Query SharePoint REST metadata or download.aspx HEAD for ETag, Length, and LastModified."""
    candidates = build_download_candidates(raw_url)
    if not candidates:
        return {"etag": "", "length": 0, "last_modified": ""}

    own_sess = session is None
    sess = session or _create_sp_session(cookies, pool_size=4)
    req_cookies = None if getattr(sess, "_sp_cookies_loaded", False) else cookies
    timeout = (15, 30)
    try:
        for cand in candidates:
            if not cand.endswith("/$value"):
                continue
            meta_url = cand[:-7] + "?$select=ETag,Length,TimeLastModified"
            for attempt in range(2):
                if attempt > 0:
                    time.sleep(0.5)
                resp = None
                try:
                    resp = sess.get(
                        meta_url,
                        cookies=req_cookies,
                        headers={"User-Agent": _UA, "Accept": "application/json;odata=nometadata"},
                        timeout=timeout,
                        allow_redirects=False,
                    )
                    if _is_login_redirect(resp):
                        raise SessionExpiredError("Phiên đăng nhập SharePoint đã hết hạn, cần đăng nhập lại.")
                    if resp.status_code in (429, 500, 502, 503, 504):
                        continue
                    if resp.status_code == 200:
                        data = resp.json()
                        etag = str(data.get("ETag") or "").strip()
                        length = int(data.get("Length") or 0)
                        last_mod = str(data.get("TimeLastModified") or "").strip()
                        if etag and length > 0:
                            return {"etag": etag, "length": length, "last_modified": last_mod}
                    break
                except SessionExpiredError:
                    raise
                except (requests.RequestException, ValueError, TypeError):
                    continue
                finally:
                    if resp is not None:
                        try:
                            resp.close()
                        except Exception:
                            pass

        for cand in candidates:
            if "/_layouts/15/download.aspx" not in cand.lower():
                continue
            resp = None
            try:
                resp = sess.head(
                    cand,
                    cookies=req_cookies,
                    headers={"User-Agent": _UA, "Accept": "*/*"},
                    timeout=timeout,
                    allow_redirects=False,
                )
                if _is_login_redirect(resp):
                    raise SessionExpiredError("Phiên đăng nhập SharePoint đã hết hạn, cần đăng nhập lại.")
                if resp.status_code in (301, 302, 303, 307, 308):
                    loc = resp.headers.get("Location") or ""
                    if loc:
                        redir = urllib.parse.urljoin(cand, loc)
                        resp.close()
                        resp = sess.head(
                            redir,
                            cookies=req_cookies,
                            headers={"User-Agent": _UA, "Accept": "*/*"},
                            timeout=timeout,
                            allow_redirects=True,
                        )
                        if _is_login_redirect(resp):
                            raise SessionExpiredError("Phiên đăng nhập SharePoint đã hết hạn, cần đăng nhập lại.")
                if resp.status_code == 200:
                    etag = str(resp.headers.get("ETag") or "").strip()
                    length = int(resp.headers.get("Content-Length") or 0)
                    last_mod = str(resp.headers.get("Last-Modified") or "").strip()
                    if etag and length > 0:
                        return {"etag": etag, "length": length, "last_modified": last_mod}
            except SessionExpiredError:
                raise
            except (requests.RequestException, ValueError, TypeError):
                continue
            finally:
                if resp is not None:
                    try:
                        resp.close()
                    except Exception:
                        pass

        return {"etag": "", "length": 0, "last_modified": ""}
    finally:
        if own_sess:
            sess.close()


def _download_sp_file_ranged(
    raw_url: str,
    dest_path: str,
    cookies: Dict[str, str],
    total_length: int,
    progress_cb: Optional[Callable[[int], None]] = None,
    session: Optional[requests.Session] = None,
    num_parts: int = _RANGE_PARTS,
    abort_event: Optional[threading.Event] = None,
) -> bool:
    """Download large files via parallel HTTP Range requests on download.aspx. Returns False to fall back."""
    if total_length < _MULTIPART_MIN_BYTES or num_parts < 2:
        return False

    dl_urls = [c for c in build_download_candidates(raw_url) if "/_layouts/15/download.aspx" in c.lower()]
    if not dl_urls:
        return False

    os.makedirs(os.path.dirname(dest_path), exist_ok=True)
    own_sess = session is None
    sess = session or _create_sp_session(cookies, pool_size=max(8, num_parts + 2))
    req_cookies = None if getattr(sess, "_sp_cookies_loaded", False) else cookies

    part_size = (total_length + num_parts - 1) // num_parts
    ranges: List[Tuple[int, int]] = []
    for i in range(num_parts):
        s = i * part_size
        if s >= total_length:
            break
        e = min(total_length - 1, (i + 1) * part_size - 1)
        ranges.append((s, e))

    tmp_path = f"{dest_path}.tmp.{threading.get_ident()}"
    file_lock = threading.Lock()
    prog_lock = threading.Lock()
    written_total = 0
    last_pct = -1
    sp_timeout = (20, 90)
    retryable_statuses = {429, 500, 502, 503, 504}

    class _FallbackToStream(Exception):
        pass

    try:
        for dl_url in dl_urls:
            written_total = 0
            last_pct = -1
            try:
                with open(tmp_path, "wb") as f:
                    f.truncate(total_length)

                    def fetch_part(rng: Tuple[int, int]):
                        nonlocal written_total, last_pct
                        start, end = rng
                        expected = end - start + 1
                        hdrs = {
                            "User-Agent": _UA,
                            "Accept": "*/*",
                            "Range": f"bytes={start}-{end}",
                        }
                        for attempt in range(3):
                            if abort_event is not None and abort_event.is_set():
                                raise _FallbackToStream("aborted")
                            if attempt > 0:
                                time.sleep(0.8 * attempt)
                            resp = None
                            part_written = 0
                            try:
                                resp = sess.get(
                                    dl_url,
                                    cookies=req_cookies,
                                    headers=hdrs,
                                    stream=True,
                                    timeout=sp_timeout,
                                    allow_redirects=False,
                                )
                                if _is_login_redirect(resp):
                                    raise SessionExpiredError("Phiên đăng nhập SharePoint đã hết hạn, cần đăng nhập lại.")
                                if resp.status_code in (301, 302, 303, 307, 308):
                                    loc = resp.headers.get("Location") or ""
                                    if not loc:
                                        raise _FallbackToStream("empty redirect")
                                    redir = urllib.parse.urljoin(dl_url, loc)
                                    resp.close()
                                    resp = sess.get(
                                        redir,
                                        cookies=req_cookies,
                                        headers=hdrs,
                                        stream=True,
                                        timeout=sp_timeout,
                                        allow_redirects=True,
                                    )
                                    if _is_login_redirect(resp):
                                        raise SessionExpiredError("Phiên đăng nhập SharePoint đã hết hạn, cần đăng nhập lại.")
                                if resp.status_code in retryable_statuses:
                                    continue
                                if resp.status_code != 206:
                                    raise _FallbackToStream(f"HTTP {resp.status_code}")

                                pos = start
                                for chunk in resp.iter_content(chunk_size=_CHUNK_SIZE):
                                    if abort_event is not None and abort_event.is_set():
                                        raise _FallbackToStream("aborted")
                                    if not chunk:
                                        continue
                                    if pos == 0 and not chunk[:2].startswith(b"PK"):
                                        raise _FallbackToStream("invalid xlsx magic")
                                    with file_lock:
                                        f.seek(pos)
                                        f.write(chunk)
                                    clen = len(chunk)
                                    pos += clen
                                    part_written += clen
                                    if progress_cb:
                                        with prog_lock:
                                            written_total += clen
                                            pct = min(99, int(written_total * 100 / total_length))
                                            if pct > last_pct:
                                                last_pct = pct
                                                progress_cb(pct)
                                if part_written != expected:
                                    if part_written and progress_cb:
                                        with prog_lock:
                                            written_total = max(0, written_total - part_written)
                                    raise requests.RequestException(
                                        f"Incomplete range part ({part_written}/{expected})"
                                    )
                                return
                            except (SessionExpiredError, _FallbackToStream):
                                raise
                            except requests.RequestException:
                                if part_written and progress_cb:
                                    with prog_lock:
                                        written_total = max(0, written_total - part_written)
                                if attempt == 2:
                                    raise
                            finally:
                                if resp is not None:
                                    try:
                                        resp.close()
                                    except Exception:
                                        pass

                    with concurrent.futures.ThreadPoolExecutor(max_workers=len(ranges)) as pool:
                        futures = [pool.submit(fetch_part, r) for r in ranges]
                        for fut in futures:
                            fut.result()

                if os.path.getsize(tmp_path) == total_length:
                    with open(tmp_path, "rb") as vf:
                        is_pk = vf.read(2) == b"PK"
                    if is_pk:
                        _atomic_replace(tmp_path, dest_path)
                        if progress_cb:
                            progress_cb(100)
                        return True
            except SessionExpiredError:
                raise
            except Exception:
                pass
            finally:
                try:
                    if os.path.exists(tmp_path):
                        os.remove(tmp_path)
                except Exception:
                    pass
        return False
    finally:
        if own_sess:
            sess.close()


def _stream_download_sp_file(
    raw_url: str,
    dest_path: str,
    cookies: Dict[str, str],
    progress_cb: Optional[Callable[[int], None]] = None,
    session: Optional[requests.Session] = None,
    abort_event: Optional[threading.Event] = None,
) -> str:
    """Stream-download an Excel file from SharePoint using captured FedAuth/rtFa cookies."""
    if not cookies or not (cookies.get("FedAuth") or cookies.get("rtFa")):
        raise SessionExpiredError("Chưa có phiên đăng nhập SharePoint.")

    candidates = build_download_candidates(raw_url)
    if not candidates:
        raise ValueError("Link SharePoint không hợp lệ.")

    os.makedirs(os.path.dirname(dest_path), exist_ok=True)
    headers = {
        "User-Agent": _UA,
        "Accept": "*/*",
        "Cache-Control": "no-cache, no-store, must-revalidate",
        "Pragma": "no-cache",
    }

    own_sess = session is None
    sess = session or _create_sp_session(cookies, pool_size=4)
    req_cookies = None if getattr(sess, "_sp_cookies_loaded", False) else cookies

    last_err = ""
    sp_timeout = (20, 120)
    max_retries = 3
    retryable_statuses = {429, 500, 502, 503, 504}

    try:
        for url in candidates:
            for attempt in range(max_retries):
                if abort_event is not None and abort_event.is_set():
                    raise RuntimeError("Đã hủy tải SharePoint.")
                if attempt > 0:
                    time.sleep(1.5 * attempt)
                resp = None
                tmp_path = f"{dest_path}.tmp.{threading.get_ident()}"
                try:
                    resp = sess.get(
                        url,
                        cookies=req_cookies,
                        headers=headers,
                        stream=True,
                        timeout=sp_timeout,
                        allow_redirects=False,
                    )

                    if _is_login_redirect(resp):
                        resp.close()
                        raise SessionExpiredError("Phiên đăng nhập SharePoint đã hết hạn, cần đăng nhập lại.")

                    loc = resp.headers.get("Location") or ""
                    if resp.status_code in (301, 302, 303, 307, 308) and loc:
                        redir_url = urllib.parse.urljoin(url, loc)
                        resp.close()
                        resp = sess.get(
                            redir_url,
                            cookies=req_cookies,
                            headers=headers,
                            stream=True,
                            timeout=sp_timeout,
                            allow_redirects=True,
                        )
                        if _is_login_redirect(resp):
                            resp.close()
                            raise SessionExpiredError("Phiên đăng nhập SharePoint đã hết hạn, cần đăng nhập lại.")

                    if resp.status_code in retryable_statuses:
                        last_err = f"HTTP {resp.status_code}"
                        resp.close()
                        continue

                    if resp.status_code != 200:
                        last_err = f"HTTP {resp.status_code}"
                        resp.close()
                        break

                    total = int(resp.headers.get("Content-Length") or 0)
                    written = 0
                    first_chunk = b""
                    last_pct = -1
                    with open(tmp_path, "wb") as f:
                        for chunk in resp.iter_content(chunk_size=_CHUNK_SIZE):
                            if abort_event is not None and abort_event.is_set():
                                raise RuntimeError("Đã hủy tải SharePoint.")
                            if not chunk:
                                continue
                            if not first_chunk:
                                first_chunk = chunk[:4]
                            f.write(chunk)
                            written += len(chunk)
                            if progress_cb and total > 0:
                                pct = min(99, int(written * 100 / total))
                                if pct > last_pct:
                                    last_pct = pct
                                    progress_cb(pct)
                    resp.close()
                    resp = None

                    if first_chunk.startswith(b"PK"):
                        _atomic_replace(tmp_path, dest_path)
                        if progress_cb:
                            progress_cb(100)
                        return dest_path

                    try:
                        os.remove(tmp_path)
                    except Exception:
                        pass
                    last_err = "Phản hồi không phải file .xlsx"
                    break
                except SessionExpiredError:
                    raise
                except requests.RequestException as exc:
                    last_err = str(exc)
                    if resp is not None:
                        try:
                            resp.close()
                        except Exception:
                            pass
                    try:
                        if os.path.exists(tmp_path):
                            os.remove(tmp_path)
                    except Exception:
                        pass
                    continue
                finally:
                    if os.path.exists(tmp_path):
                        try:
                            os.remove(tmp_path)
                        except Exception:
                            pass

        raise RuntimeError(f"Không tải được file từ SharePoint ({last_err or 'lỗi không xác định'}).")
    finally:
        if own_sess:
            sess.close()


def download_sp_file_with_cookies(
    raw_url: str,
    dest_path: str,
    cookies: Dict[str, str],
    progress_cb: Optional[Callable[[int], None]] = None,
    session: Optional[requests.Session] = None,
) -> str:
    """Stream-download an Excel file from SharePoint using captured FedAuth/rtFa cookies."""
    return _stream_download_sp_file(
        raw_url,
        dest_path,
        cookies,
        progress_cb=progress_cb,
        session=session,
    )


class SharePointLoginDialog(QDialog):
    """Embedded browser login window that captures SharePoint FedAuth/rtFa cookies and auto-closes."""

    def __init__(self, start_url: str, cache_dir: str, parent=None):
        super().__init__(parent)
        from PyQt6.QtWebEngineCore import QWebEnginePage
        from PyQt6.QtWebEngineWidgets import QWebEngineView

        self.setWindowTitle("Đăng nhập SharePoint / Microsoft 365")
        self.resize(960, 680)
        self.cache_dir = cache_dir
        self.captured_cookies: Dict[str, str] = {}
        self.logged_in_host = ""
        self._auto_closed = False

        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 10, 10, 10)
        lay.setSpacing(8)

        top = QHBoxLayout()
        self.lbl_info = QLabel("Đăng nhập tài khoản Microsoft công ty. Cửa sổ sẽ tự đóng ngay khi xác thực xong.")
        self.lbl_info.setStyleSheet("font-weight: 600; font-size: 12.5px;")
        top.addWidget(self.lbl_info, 1)

        self.btn_done = QPushButton("✓ Hoàn tất")
        self.btn_done.setObjectName("SuccessBtn")
        self.btn_done.clicked.connect(self._finish)
        top.addWidget(self.btn_done)
        lay.addLayout(top)

        self.prof = get_sp_profile(cache_dir)
        self.prof.cookieStore().cookieAdded.connect(self._on_cookie_added)
        self.prof.cookieStore().loadAllCookies()

        self.web = QWebEngineView(self)
        self.page = QWebEnginePage(self.prof, self.web)
        self.web.setPage(self.page)
        self.web.urlChanged.connect(self._on_url_changed)
        lay.addWidget(self.web, 1)

        self.web.setUrl(QUrl(start_url))

    def _on_cookie_added(self, cookie):
        dom = cookie.domain().lower()
        if "sharepoint.com" not in dom:
            return
        name = bytes(cookie.name()).decode("utf-8", "ignore")
        val = bytes(cookie.value()).decode("utf-8", "ignore")
        if name and val:
            self.captured_cookies[name] = val
            if not self.logged_in_host:
                self.logged_in_host = dom.lstrip(".")
            if self.captured_cookies.get("FedAuth") and self.captured_cookies.get("rtFa"):
                save_sp_cookies(self.cache_dir, self.logged_in_host, self.captured_cookies)
                self.lbl_info.setText(f"✓ Đã đăng nhập thành công ({self.logged_in_host})! Đang quay lại app...")
                self.lbl_info.setStyleSheet("font-weight: 700; font-size: 12.5px; color: #059669;")
                if not self._auto_closed:
                    self._auto_closed = True
                    QTimer.singleShot(500, self._finish)

    def _on_url_changed(self, qurl: QUrl):
        host = qurl.host().lower()
        if "sharepoint.com" in host:
            self.logged_in_host = qurl.host()

    def _finish(self):
        try:
            self.prof.cookieStore().cookieAdded.disconnect(self._on_cookie_added)
        except Exception:
            pass
        if self.captured_cookies.get("FedAuth") or self.captured_cookies.get("rtFa"):
            save_sp_cookies(self.cache_dir, self.logged_in_host or "SharePoint", self.captured_cookies)
            self.accept()
        else:
            self.reject()

    def closeEvent(self, event):
        try:
            self.prof.cookieStore().cookieAdded.disconnect(self._on_cookie_added)
        except Exception:
            pass
        super().closeEvent(event)


class SharePointDownloadThread(QThread):
    """Background HTTP downloader for 1-3 SharePoint .xlsx files using captured session cookies."""

    progress = pyqtSignal(int, str)
    finished_ok = pyqtSignal(str, str, str)
    need_login = pyqtSignal()
    failed = pyqtSignal(str)

    def __init__(self, wl_url: str, rw_url: str, cache_dir: str, dist_url: str = "", force_download: bool = False):
        super().__init__()
        self.wl_url = wl_url
        self.rw_url = rw_url
        self.dist_url = dist_url
        self.cache_dir = cache_dir
        self.force_download = force_download
        self.changed_files: List[str] = []
        self.any_updated: bool = False

    def run(self):
        self.changed_files = []
        self.any_updated = False
        sess: Optional[requests.Session] = None
        try:
            cookies = load_saved_sp_cookies(self.cache_dir)
            if not cookies or not (cookies.get("FedAuth") or cookies.get("rtFa")):
                self.need_login.emit()
                return

            specs = [
                ("wl", self.wl_url.strip(), os.path.join(self.cache_dir, "Work_log_SharePoint.xlsx"), "Work_log", 0.50),
                ("rw", self.rw_url.strip(), os.path.join(self.cache_dir, "Inspection_And_Rework_SharePoint.xlsx"), "Inspection & Rework", 0.35),
                ("dist", self.dist_url.strip(), os.path.join(self.cache_dir, "Distribution_Sheet_SharePoint.xlsx"), "Distribution Sheet", 0.15),
            ]
            active = [(k, u, d, lbl, w) for (k, u, d, lbl, w) in specs if u]
            if not active:
                self.progress.emit(100, "Đã tải xong từ SharePoint!")
                self.finished_ok.emit("", "", "")
                return

            os.makedirs(self.cache_dir, exist_ok=True)
            total_w = sum(item[4] for item in active)
            saved_meta = load_sp_cache_meta(self.cache_dir)
            sess = _create_sp_session(cookies, pool_size=24)

            pct_map = {item[0]: 0 for item in active}
            prog_lock = threading.Lock()
            last_emitted = 5
            abort_event = threading.Event()
            self.progress.emit(5, "Đang kiểm tra phiên bản mới từ SharePoint...")

            def emit_overall(msg: str):
                nonlocal last_emitted
                with prog_lock:
                    weighted = sum(pct_map[k] * w for (k, _, _, _, w) in active) / total_w
                    overall = min(99, max(5, 5 + int(weighted * 0.94)))
                    if overall > last_emitted:
                        last_emitted = overall
                        self.progress.emit(overall, msg)

            def process_one(item):
                key, raw_url, dest_path, label, _w = item
                if abort_event.is_set():
                    return key, dest_path, False, None

                meta = _query_sp_file_metadata(raw_url, cookies, session=sess)
                remote_etag = str(meta.get("etag") or "")
                remote_len = int(meta.get("length") or 0)
                remote_lm = str(meta.get("last_modified") or "")

                fname = os.path.basename(dest_path)
                prev = saved_meta.get(fname) or {}
                if (
                    not self.force_download
                    and remote_etag
                    and remote_len > 0
                    and prev.get("url") == raw_url
                    and prev.get("etag") == remote_etag
                    and _is_valid_cached_xlsx(dest_path, remote_len)
                ):
                    with prog_lock:
                        pct_map[key] = 100
                    emit_overall(f"{label} không thay đổi (dùng bản cache)...")
                    return key, dest_path, False, None

                def on_file_progress(p: int):
                    with prog_lock:
                        if p > pct_map[key]:
                            pct_map[key] = p
                    emit_overall(f"Đang tải {label} ({p}%)...")

                emit_overall(f"Đang tải {label} từ SharePoint...")
                used_ranged = False
                if remote_len >= _MULTIPART_MIN_BYTES:
                    used_ranged = _download_sp_file_ranged(
                        raw_url,
                        dest_path,
                        cookies,
                        remote_len,
                        progress_cb=on_file_progress,
                        session=sess,
                        abort_event=abort_event,
                    )
                if not used_ranged:
                    _stream_download_sp_file(
                        raw_url,
                        dest_path,
                        cookies,
                        progress_cb=on_file_progress,
                        session=sess,
                        abort_event=abort_event,
                    )

                with prog_lock:
                    pct_map[key] = 100
                final_len = remote_len or (os.path.getsize(dest_path) if os.path.isfile(dest_path) else 0)
                meta_entry = None
                if remote_etag and final_len > 0:
                    meta_entry = {
                        "url": raw_url,
                        "etag": remote_etag,
                        "length": final_len,
                        "last_modified": remote_lm,
                    }
                return key, dest_path, True, meta_entry

            results = {}
            meta_updates: Dict[str, dict] = {}
            changed: List[str] = []
            with concurrent.futures.ThreadPoolExecutor(max_workers=len(active)) as pool:
                future_map = {pool.submit(process_one, item): item for item in active}
                for fut in concurrent.futures.as_completed(future_map):
                    try:
                        key, dest_path, updated, meta_entry = fut.result()
                    except SessionExpiredError:
                        abort_event.set()
                        raise
                    except Exception:
                        abort_event.set()
                        raise
                    results[key] = dest_path
                    if updated:
                        changed.append(dest_path)
                        if meta_entry is not None:
                            meta_updates[os.path.basename(dest_path)] = meta_entry

            if meta_updates:
                _update_sp_cache_meta(self.cache_dir, meta_updates)

            self.changed_files = changed
            self.any_updated = bool(changed)
            self.progress.emit(
                100,
                "Dữ liệu SharePoint đã là bản mới nhất!" if not self.any_updated else "Đã tải xong từ SharePoint!",
            )
            self.finished_ok.emit(
                results.get("wl", ""),
                results.get("rw", ""),
                results.get("dist", ""),
            )
        except SessionExpiredError:
            self.need_login.emit()
        except Exception as exc:
            self.failed.emit(str(exc))
        finally:
            if sess is not None:
                try:
                    sess.close()
                except Exception:
                    pass
