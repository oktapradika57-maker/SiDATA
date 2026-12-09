# -*- coding: utf-8 -*-
"""
safe_json_fetch.py
==================
Pengambilan ``data.json`` yang aman untuk aplikasi Streamlit.

Yang dijamin
------------
* Timeout berlapis (connect / read / total) -> halaman Streamlit tidak pernah "menggantung".
* Retry otomatis (exponential backoff + jitter, menghormati header Retry-After) HANYA untuk
  error sementara: timeout, koneksi putus, HTTP 408/425/429/500/502/503/504.
  Error permanen (401/403/404, SSL, JSON rusak, struktur salah) langsung dilaporkan.
* Aman: HTTPS wajib, verifikasi SSL TIDAK PERNAH dimatikan otomatis, daftar host yang
  diizinkan (juga untuk redirect), batas ukuran respons, kredensial tidak pernah masuk ke
  URL / log / pesan error.
* Validasi struktur: tipe root, lokasi daftar record, tiap record harus objek, field wajib
  (opsional), jumlah record minimal.
* Semua kegagalan menjadi ``FetchError`` (``kind`` + pesan Indonesia + saran perbaikan),
  jadi tidak ada traceback mentah di layar pengguna.

Contoh (Streamlit)
------------------
    try:
        with st.spinner("Menarik data..."):
            records, meta = fetch_records_safe(
                "https://portal.example.com/data.json",
                username=user, password=pwd,
                allowed_hosts={"portal.example.com"},
                required_fields={"Site ID": ["site_id", "siteid", "site id"]},
            )
    except FetchError as err:
        render_fetch_error(err)
    else:
        st.success(f"{len(records)} record ({meta.elapsed_s:.1f} dtk, {meta.attempts}x percobaan)")
"""
from __future__ import annotations

import email.utils
import json
import logging
import random
import re
import time
import urllib.parse
from collections import Counter
from dataclasses import dataclass, field
from typing import Any, Callable, Dict, List, Mapping, Optional, Sequence, Tuple, Union

import requests

__all__ = [
    "FetchError", "FetchMeta", "fetch_json_safe", "fetch_records_safe",
    "locate_records", "validate_records", "fetch_sitedown_df",
    "render_fetch_error", "credentials_from_secrets", "safe_url_for_display",
]

_logger = logging.getLogger("safe_json_fetch")

DEFAULT_MAX_BYTES = 10 * 1024 * 1024  # 10 MB
DEFAULT_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)
RETRYABLE_STATUS = frozenset({408, 425, 429, 500, 502, 503, 504})
DEFAULT_RECORD_KEYS = ("data", "items", "records", "rows", "result", "results", "list", "sites")
_REDIRECT_STATUS = frozenset({301, 302, 303, 307, 308})

_QS_RE = re.compile(r"\?[^\s'\")]*")           # ?token=... -> disembunyikan
_USERINFO_RE = re.compile(r"(?<=//)[^/\s@]+@")  # user:pass@host -> dibuang


# =============================================================================
# 1. Error terstruktur
# =============================================================================
class FetchError(Exception):
    """Semua kegagalan pengambilan/validasi data. Aman ditampilkan ke pengguna.

    kind: config | timeout | connection | tls | auth | forbidden | not_found | rate_limit |
          server | http | redirect | empty | html | not_json | too_large | schema | unexpected
    """

    def __init__(self, kind: str, message: str, *, hint: str = "", detail: str = "",
                 status_code: Optional[int] = None, retryable: bool = False,
                 retry_after: Optional[float] = None):
        super().__init__(message)
        self.kind = kind
        self.message = message
        self.hint = hint
        self.detail = detail
        self.status_code = status_code
        self.retryable = retryable
        self.retry_after = retry_after
        # diisi oleh fetch_json_safe
        self.attempts = 0
        self.elapsed_s = 0.0
        self.url = ""
        self.log: List[str] = []

    def to_diag(self) -> Dict[str, Any]:
        """Kamus diagnosa. Kunci lama (ok/message/tried/preview/source_url/logged_in) dipertahankan."""
        return {
            "ok": False,
            "logged_in": False,
            "source_url": self.url,
            "message": self.message + (f" {self.hint}" if self.hint else ""),
            "user_message": self.message,
            "hint": self.hint,
            "tried": list(self.log),
            "preview": self.detail,
            "error_kind": self.kind,
            "status_code": self.status_code,
            "attempts": self.attempts,
            "elapsed_s": round(self.elapsed_s, 2),
        }


@dataclass
class FetchMeta:
    url: str            # sudah disanitasi (tanpa query / userinfo)
    status_code: int
    attempts: int
    elapsed_s: float
    size_bytes: int
    content_type: str
    log: List[str] = field(default_factory=list)


# =============================================================================
# 2. Utilitas keamanan URL & penyamaran rahasia
# =============================================================================
def safe_url_for_display(url: Any) -> str:
    """URL tanpa userinfo, query, dan fragment -> aman untuk log / UI."""
    try:
        p = urllib.parse.urlsplit(str(url))
        port = f":{p.port}" if p.port else ""
        return f"{p.scheme}://{p.hostname or ''}{port}{p.path}"
    except ValueError:
        return "(URL tidak valid)"


def _scrub(text: Any, secret: str = "", limit: int = 400) -> str:
    t = _QS_RE.sub("?…", _USERINFO_RE.sub("", str(text)))
    if secret and len(secret) >= 4:
        t = t.replace(secret, "***")
    return t[:limit]


def _preview(body: bytes, n: int = 300, secret: str = "") -> str:
    txt = body[:n].decode("utf-8", "replace")
    txt = re.sub(r"[\x00-\x08\x0b-\x1f\x7f]", "", re.sub(r"\s+", " ", txt)).strip()
    if secret and len(secret) >= 4:
        txt = txt.replace(secret, "***")
    return txt


def _fmt_secs(x: float) -> str:
    return f"{x:.1f}".rstrip("0").rstrip(".")


def _fmt_bytes(n: float) -> str:
    return f"{n / 1e6:.1f} MB" if n >= 1e6 else f"{n / 1e3:.0f} KB"


def _host_of(url: str) -> str:
    try:
        return (urllib.parse.urlsplit(url).hostname or "").lower()
    except ValueError:
        return ""


def _host_allowed(host: str, allowed: Optional[Sequence[str]]) -> bool:
    """allowed=None -> bebas. Entri berawalan '.' berarti semua subdomain (".example.com")."""
    if allowed is None:
        return True
    for a in allowed:
        a = str(a).strip().lower()
        if not a:
            continue
        if host == a or (a.startswith(".") and (host == a[1:] or host.endswith(a))):
            return True
    return False


def _check_url(url: Any, allowed_hosts: Optional[Sequence[str]], allow_http: bool) -> str:
    raw = str(url or "").strip()
    if not raw:
        raise FetchError("config", "Alamat (URL) data.json belum diisi.",
                         hint="Isi URL endpoint, contoh: https://portal.example.com/data.json")
    try:
        p = urllib.parse.urlsplit(raw)
        _ = p.port  # memicu ValueError bila port rusak
    except ValueError:
        raise FetchError("config", "Format URL tidak valid.", hint="Periksa penulisan URL (skema, host, port).") from None
    host = (p.hostname or "").lower()
    if p.scheme == "http" and not allow_http:
        raise FetchError("config", "URL memakai http:// (tidak terenkripsi) sehingga data dan login bisa disadap.",
                         hint="Gunakan alamat https://.")
    if p.scheme not in ("https", "http") or not host:
        raise FetchError("config", "URL harus diawali https:// dan memuat nama host.",
                         hint="Contoh: https://portal.example.com/data.json")
    if p.username or p.password:
        raise FetchError("config", "URL tidak boleh memuat username/password.",
                         hint="Berikan kredensial lewat parameter terpisah (idealnya dari st.secrets).")
    if not _host_allowed(host, allowed_hosts):
        raise FetchError("config", f"Host '{host}' tidak ada dalam daftar host yang diizinkan.",
                         hint="Pastikan URL benar. Jika host ini memang sah, tambahkan ke allowed_hosts.")
    return raw


# =============================================================================
# 3. Satu kali percobaan HTTP (tanpa retry)
# =============================================================================
def _parse_retry_after(value: Optional[str]) -> Optional[float]:
    if not value:
        return None
    v = str(value).strip()
    if v.isdigit():
        return float(v)
    try:
        dt = email.utils.parsedate_to_datetime(v)
        return max(0.0, dt.timestamp() - time.time()) if dt else None
    except (TypeError, ValueError):
        return None


def _map_requests_exc(e: Exception, timeout: Tuple[float, float], password: str) -> FetchError:
    detail = _scrub(e, password)
    ct, rt = timeout
    ex = requests.exceptions
    if isinstance(e, ex.SSLError):
        return FetchError("tls", "Sertifikat keamanan (SSL) server tidak dapat diverifikasi.",
                          hint="Sertifikat kedaluwarsa, self-signed, atau tidak cocok dengan nama host. "
                               "Minta admin portal memperbaikinya — verifikasi SSL sengaja tidak dimatikan.",
                          detail=detail)
    if isinstance(e, ex.ConnectTimeout):
        return FetchError("timeout", f"Tidak bisa tersambung ke server dalam {_fmt_secs(ct)} detik.",
                          hint="Server mungkin sedang down atau jaringan lambat. Coba lagi beberapa saat.",
                          detail=detail, retryable=True)
    if isinstance(e, ex.Timeout):
        return FetchError("timeout", f"Server tersambung tetapi tidak mengirim data dalam {_fmt_secs(rt)} detik.",
                          hint="Server sedang lambat/sibuk. Coba lagi beberapa saat.",
                          detail=detail, retryable=True)
    if isinstance(e, ex.TooManyRedirects):
        return FetchError("redirect", "Terlalu banyak pengalihan (redirect) dari server.",
                          hint="Periksa URL; kemungkinan terjadi redirect berulang.", detail=detail)
    if isinstance(e, (ex.MissingSchema, ex.InvalidSchema, ex.InvalidURL)):
        return FetchError("config", "URL tidak valid.", hint="Periksa penulisan URL.", detail=detail)
    if isinstance(e, ex.ChunkedEncodingError):
        return FetchError("connection", "Koneksi terputus saat data sedang dikirim.",
                          hint="Biasanya sementara. Coba lagi.", detail=detail, retryable=True)
    if isinstance(e, ex.ConnectionError):
        return FetchError("connection",
                          "Tidak dapat terhubung ke server (DNS gagal, koneksi ditolak, atau jaringan terputus).",
                          hint="Periksa alamat host dan koneksi internet server aplikasi. "
                               "Jika portal sedang down, coba lagi beberapa menit.",
                          detail=detail, retryable=True)
    return FetchError("unexpected", f"Permintaan gagal ({type(e).__name__}).", detail=detail)


def _http_error(status: int, resp: requests.Response, has_auth: bool, password: str) -> FetchError:
    retry_after = _parse_retry_after(resp.headers.get("Retry-After"))
    try:
        body_peek = _preview(next(resp.iter_content(chunk_size=300), b""), 300, password)
    except Exception:
        body_peek = ""
    if status == 401:
        msg = ("Login ditolak server (HTTP 401)." if has_auth
               else "Server meminta login (HTTP 401), tetapi username/password belum diisi.")
        return FetchError("auth", msg, status_code=status, detail=body_peek,
                          hint="Periksa username & password. Simpan kredensial di st.secrets, bukan di kode.")
    if status == 403:
        return FetchError("forbidden", "Akses ditolak server (HTTP 403).", status_code=status, detail=body_peek,
                          hint="Akun tidak punya hak ke endpoint ini, atau IP server aplikasi diblokir/belum di-whitelist.")
    if status == 404:
        return FetchError("not_found", "Alamat data.json tidak ditemukan (HTTP 404).", status_code=status,
                          detail=body_peek, hint="Periksa URL endpoint — path atau nama file mungkin berubah.")
    if status == 429:
        wait = f" Server meminta menunggu ±{retry_after:.0f} detik." if retry_after else ""
        return FetchError("rate_limit", f"Server membatasi jumlah permintaan (HTTP 429).{wait}", status_code=status,
                          detail=body_peek, retryable=True, retry_after=retry_after,
                          hint="Jangan menekan tombol tarik berulang kali; tunggu sebentar lalu coba lagi.")
    if status in RETRYABLE_STATUS:
        return FetchError("server", f"Server sedang bermasalah atau sibuk (HTTP {status}).", status_code=status,
                          detail=body_peek, retryable=True, retry_after=retry_after,
                          hint="Masalah ada di sisi server portal. Coba lagi beberapa menit.")
    return FetchError("http", f"Server membalas dengan error HTTP {status}.", status_code=status,
                      detail=body_peek, hint="Periksa URL dan hak akses akun.")


def _parse_json_bytes(body: bytes, content_type: str, password: str) -> Any:
    if not body.strip():
        raise FetchError("empty", "Server mengirim respons kosong.",
                         hint="Endpoint hidup tetapi tidak mengirim isi. Coba lagi atau hubungi admin portal.")
    head = body[:400].lstrip(b"\xef\xbb\xbf \t\r\n")
    if head[:1] == b"<":
        raise FetchError("html", "Server mengirim halaman HTML/XML, bukan JSON.",
                         hint="Biasanya halaman login atau halaman error. Pastikan URL langsung ke data.json, "
                              "akun punya akses, atau gunakan upload file manual.",
                         detail=_preview(body, 300, password))
    try:
        return json.loads(body)
    except (json.JSONDecodeError, UnicodeDecodeError, RecursionError) as e:
        where = f" (baris {e.lineno}, kolom {e.colno})" if isinstance(e, json.JSONDecodeError) else ""
        raise FetchError("not_json", f"Isi respons bukan JSON yang valid{where}.",
                         hint="File mungkin terpotong atau rusak di sisi server. Coba tarik ulang.",
                         detail=f"{type(e).__name__}: {_scrub(e)} | awal respons: {_preview(body, 200, password)}") from None


def _fetch_once(sess: requests.Session, url: str, *, auth: Optional[Tuple[str, str]], headers: Dict[str, str],
                timeout: Tuple[float, float], deadline: float, max_bytes: int, verify: Union[bool, str],
                allowed_hosts: Optional[Sequence[str]], allow_http: bool, max_redirects: int,
                password: str) -> Tuple[bytes, int, str]:
    """Satu percobaan. Redirect diikuti manual agar host & skema tiap lompatan diperiksa dan
    kredensial tidak ikut terkirim ke host lain."""
    cur_url, cur_auth, cur_headers = url, auth, dict(headers)
    has_auth = auth is not None
    for _ in range(max_redirects + 1):
        resp: Optional[requests.Response] = None
        try:
            resp = sess.get(cur_url, headers=cur_headers, auth=cur_auth, timeout=timeout,
                            stream=True, allow_redirects=False, verify=verify)
            status = resp.status_code

            if status in _REDIRECT_STATUS:
                loc = resp.headers.get("Location")
                if not loc:
                    raise FetchError("http", f"Server mengalihkan (HTTP {status}) tanpa alamat tujuan.")
                nxt = urllib.parse.urljoin(cur_url, loc)
                try:
                    nxt = _check_url(nxt, allowed_hosts, allow_http)
                except FetchError:
                    raise FetchError("redirect",
                                     f"Server mengalihkan ke alamat yang tidak diizinkan ({safe_url_for_display(nxt)}).",
                                     hint="Perbarui URL ke alamat final yang benar, atau tambahkan host tujuan ke "
                                          "allowed_hosts bila memang sah.") from None
                if _host_of(nxt) != _host_of(cur_url):
                    cur_auth = None
                    cur_headers.pop("Authorization", None)
                cur_url = nxt
                continue

            if not (200 <= status < 300):
                raise _http_error(status, resp, has_auth, password)

            cl = resp.headers.get("Content-Length", "")
            if cl.isdigit() and int(cl) > max_bytes:
                raise FetchError("too_large", f"Respons terlalu besar ({_fmt_bytes(int(cl))}; batas {_fmt_bytes(max_bytes)}).",
                                 hint="Endpoint tidak sesuai harapan. Periksa URL atau naikkan max_bytes bila memang wajar.")
            buf = bytearray()
            for chunk in resp.iter_content(chunk_size=65536):
                buf.extend(chunk)
                if len(buf) > max_bytes:
                    raise FetchError("too_large", f"Respons melebihi batas {_fmt_bytes(max_bytes)}.",
                                     hint="Endpoint tidak sesuai harapan. Periksa URL atau naikkan max_bytes bila memang wajar.")
                if time.monotonic() > deadline:
                    raise FetchError("timeout", "Batas waktu total terlampaui saat mengunduh data.",
                                     hint="Server terlalu lambat mengirim data.")
            return bytes(buf), status, resp.headers.get("Content-Type", "")
        except FetchError:
            raise
        except UnicodeEncodeError:
            raise FetchError("config", "Username/password memuat karakter yang tidak didukung Basic Auth (hanya Latin-1).",
                             hint="Periksa kredensial.") from None
        except requests.exceptions.RequestException as e:
            raise _map_requests_exc(e, timeout, password) from None
        finally:
            if resp is not None:
                resp.close()
    raise FetchError("redirect", f"Terlalu banyak pengalihan (lebih dari {max_redirects}).",
                     hint="Periksa URL; kemungkinan terjadi redirect berulang.")


# =============================================================================
# 4. API utama: fetch dengan retry + timeout
# =============================================================================
def _backoff_delay(attempt: int, base: float, cap: float, retry_after: Optional[float]) -> float:
    if retry_after is not None:
        return min(max(retry_after, 0.0), 30.0)  # hormati server, tapi jangan membekukan UI > 30 dtk
    return min(cap, base * (2 ** (attempt - 1))) * random.uniform(0.7, 1.0)


def fetch_json_safe(
    url: str,
    *,
    username: Optional[str] = None,
    password: Optional[str] = None,
    headers: Optional[Mapping[str, str]] = None,
    connect_timeout: float = 5.0,
    read_timeout: float = 15.0,
    total_timeout: float = 45.0,
    max_attempts: int = 3,
    backoff_base: float = 1.0,
    backoff_max: float = 8.0,
    max_bytes: int = DEFAULT_MAX_BYTES,
    max_redirects: int = 3,
    verify_ssl: Union[bool, str] = True,
    allowed_hosts: Optional[Sequence[str]] = None,
    allow_http: bool = False,
    on_retry: Optional[Callable[[int, int, FetchError, float], None]] = None,
) -> Tuple[Any, FetchMeta]:
    """Ambil & parse JSON dari ``url``. Mengembalikan ``(payload, FetchMeta)`` atau melempar ``FetchError``.

    * ``total_timeout``  : batas keras seluruh proses (semua percobaan + jeda).
    * ``max_attempts``   : total percobaan (bukan jumlah retry). 1 = tanpa retry.
    * ``verify_ssl``     : True (default) atau path file CA bundle untuk sertifikat internal.
                           Tidak pernah dimatikan otomatis.
    * ``allowed_hosts``  : mis. {"portal.example.com", ".example.org"}; berlaku juga untuk redirect.
    * ``on_retry``       : callback(attempt, max_attempts, error, delay_detik) untuk menampilkan progres.
    * Basic Auth dipakai bila ``username`` dan ``password`` keduanya terisi.
    """
    url = _check_url(url, allowed_hosts, allow_http)
    shown_url = safe_url_for_display(url)
    pwd = password or ""
    auth = (username, pwd) if (username and pwd) else None
    hdrs = {"User-Agent": DEFAULT_USER_AGENT, "Accept": "application/json, */*;q=0.5"}
    hdrs.update(dict(headers or {}))
    max_attempts = max(1, int(max_attempts))

    started = time.monotonic()
    deadline = started + max(1.0, float(total_timeout))
    lines: List[str] = []
    last_err: Optional[FetchError] = None
    done = 0

    with requests.Session() as sess:
        for attempt in range(1, max_attempts + 1):
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                last_err = last_err or FetchError("timeout", f"Batas waktu total ({_fmt_secs(total_timeout)} detik) terlampaui.",
                                                  hint="Server terlalu lambat. Coba lagi nanti.")
                lines.append(f"Berhenti: batas waktu total {_fmt_secs(total_timeout)} dtk habis.")
                break
            timeout = (max(0.5, min(connect_timeout, remaining)), max(0.5, min(read_timeout, remaining)))
            t0 = time.monotonic()
            done = attempt
            try:
                body, status, ctype = _fetch_once(
                    sess, url, auth=auth, headers=hdrs, timeout=timeout, deadline=deadline, max_bytes=max_bytes,
                    verify=verify_ssl, allowed_hosts=allowed_hosts, allow_http=allow_http,
                    max_redirects=max_redirects, password=pwd)
                payload = _parse_json_bytes(body, ctype, pwd)
            except FetchError as e:
                last_err = e
                lines.append(f"Percobaan {attempt}/{max_attempts}: {e.kind} — {e.message} ({time.monotonic() - t0:.1f} dtk)")
                _logger.warning("fetch %s gagal [%s] percobaan %d/%d", shown_url, e.kind, attempt, max_attempts)
                if not e.retryable or attempt >= max_attempts:
                    break
                delay = _backoff_delay(attempt, backoff_base, backoff_max, e.retry_after)
                if delay >= deadline - time.monotonic():
                    lines.append("Berhenti: sisa waktu tidak cukup untuk percobaan ulang.")
                    break
                if on_retry:
                    try:
                        on_retry(attempt, max_attempts, e, delay)
                    except Exception:  # callback UI tidak boleh menggagalkan fetch
                        _logger.debug("on_retry error", exc_info=True)
                time.sleep(delay)
                continue

            elapsed = time.monotonic() - started
            lines.append(f"Percobaan {attempt}/{max_attempts}: OK HTTP {status}, {len(body):,} byte, {time.monotonic() - t0:.1f} dtk")
            return payload, FetchMeta(url=shown_url, status_code=status, attempts=attempt, elapsed_s=elapsed,
                                      size_bytes=len(body), content_type=(ctype or "").split(";")[0].strip().lower(),
                                      log=lines)

    err = last_err or FetchError("unexpected", "Pengambilan data gagal tanpa penyebab yang jelas.")
    err.url, err.attempts, err.elapsed_s, err.log = shown_url, done, time.monotonic() - started, lines
    if done > 1 and err.retryable:
        err.message += f" (sudah dicoba {done}x)"
    raise err


# =============================================================================
# 5. Validasi struktur
# =============================================================================
def _norm_key(s: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(s).lower())


def _describe_shape(payload: Any) -> str:
    if isinstance(payload, dict):
        return f"Objek JSON dengan kunci: {list(payload.keys())[:15]}"
    if isinstance(payload, list):
        t = type(payload[0]).__name__ if payload else "-"
        return f"Daftar JSON berisi {len(payload)} elemen (tipe elemen pertama: {t})"
    return f"Nilai JSON bertipe {type(payload).__name__}"


def locate_records(payload: Any, *, records_key: Optional[str] = None,
                   candidate_keys: Sequence[str] = DEFAULT_RECORD_KEYS) -> Tuple[list, str]:
    """Temukan daftar record di dalam JSON. Mengembalikan ``(records, path)``.

    Mendukung: list-of-objek, {"data": [...]} (atau kunci umum lain / ``records_key`` bertitik
    "a.b.c"), satu-satunya list-of-objek di root, dan peta {"PLK001": {...}, ...}.
    """
    node, path = payload, "(root)"
    if records_key:
        for part in records_key.split("."):
            if isinstance(node, dict) and part in node:
                node = node[part]
            else:
                raise FetchError("schema", f"Kunci '{records_key}' tidak ditemukan di JSON.",
                                 hint="Periksa nama kunci. " + _describe_shape(payload), detail=_describe_shape(payload))
        path = records_key
    if isinstance(node, list):
        return node, path
    if isinstance(node, dict):
        lower = {str(k).lower(): k for k in node}
        for ck in candidate_keys:
            k = lower.get(ck.lower())
            if k is not None and isinstance(node[k], list):
                return node[k], f"{path}.{k}"
        lists = [(k, v) for k, v in node.items() if isinstance(v, list) and v and isinstance(v[0], dict)]
        if len(lists) == 1:
            return lists[0][1], f"{path}.{lists[0][0]}"
        if node and all(isinstance(v, dict) for v in node.values()):
            return [{"_key": k, **v} for k, v in node.items()], f"{path} (peta id→record)"
    elif not records_key:
        raise FetchError("schema", "Root JSON harus berupa objek atau daftar.", detail=_describe_shape(payload),
                         hint="Respons valid sebagai JSON tetapi bukan data tabular.")
    raise FetchError("schema", "Struktur JSON tidak dikenali: daftar record tidak ditemukan.",
                     hint="Jika strukturnya berubah, isi records_key (mis. 'payload.sites').",
                     detail=_describe_shape(payload))


def validate_records(records: Any, *, required_fields: Optional[Mapping[str, Sequence[str]]] = None,
                     min_records: int = 1, min_valid_ratio: float = 0.8, sample_size: int = 200,
                     max_records: int = 200_000) -> List[dict]:
    """Pastikan ``records`` berupa daftar objek yang masuk akal. Mengembalikan daftar dict.

    ``required_fields``: {"Label": [alias1, alias2, ...]} — nama kunci dibandingkan tanpa
    memperhatikan huruf besar/kecil, spasi, garis bawah, atau tanda baca. Minimal
    ``min_valid_ratio`` dari sampel harus memiliki SEMUA field wajib dengan isi tidak kosong.
    ``min_records=0`` bila daftar kosong dianggap sah (mis. "tidak ada site down").
    """
    if not isinstance(records, list):
        raise FetchError("schema", "Data record harus berupa daftar.", detail=_describe_shape(records))
    n = len(records)
    if n < min_records:
        msg = "Data kosong (0 record)." if n == 0 else f"Hanya {n} record (minimal {min_records})."
        raise FetchError("schema", msg, hint="Endpoint hidup tetapi isinya kosong. Jika kosong memang sah, set min_records=0.")
    if n > max_records:
        raise FetchError("schema", f"Jumlah record tidak wajar ({n:,}; batas {max_records:,}).",
                         hint="Periksa apakah URL mengarah ke file yang benar.")
    sample = records[:sample_size]
    if sample:
        bad = sum(1 for r in sample if not isinstance(r, dict))
        if bad / len(sample) > (1 - min_valid_ratio):
            raise FetchError("schema", f"{bad} dari {len(sample)} elemen sampel bukan objek (record).",
                             hint="Struktur data tidak sesuai harapan.", detail=_describe_shape(records))
    if required_fields and sample:
        aliases = {label: {_norm_key(a) for a in als} for label, als in required_fields.items()}
        missing: Counter = Counter()
        valid = 0
        for r in sample:
            if not isinstance(r, dict):
                continue
            present = {_norm_key(k) for k, v in r.items() if v not in (None, "", [], {})}
            ok = True
            for label, als in aliases.items():
                if not (present & als):
                    missing[label] += 1
                    ok = False
            valid += ok
        if valid / len(sample) < min_valid_ratio:
            worst = ", ".join(f"{k} (hilang di {v})" for k, v in missing.most_common(3))
            first = next((r for r in sample if isinstance(r, dict)), {})
            raise FetchError("schema", f"Hanya {valid} dari {len(sample)} record sampel yang memuat field wajib: {worst}.",
                             hint="Nama kolom di portal mungkin berubah.",
                             detail=f"Kunci pada record pertama: {list(first.keys())[:20]}")
    return [r for r in records if isinstance(r, dict)]


def fetch_records_safe(url: str, *, records_key: Optional[str] = None,
                       required_fields: Optional[Mapping[str, Sequence[str]]] = None,
                       min_records: int = 1, min_valid_ratio: float = 0.8,
                       **fetch_kwargs: Any) -> Tuple[List[dict], FetchMeta]:
    """fetch_json_safe + locate_records + validate_records dalam satu panggilan."""
    payload, meta = fetch_json_safe(url, **fetch_kwargs)
    try:
        recs, _path = locate_records(payload, records_key=records_key)
        return validate_records(recs, required_fields=required_fields, min_records=min_records,
                                min_valid_ratio=min_valid_ratio), meta
    except FetchError as e:
        e.url, e.attempts, e.elapsed_s, e.log = meta.url, meta.attempts, meta.elapsed_s, meta.log
        raise


# =============================================================================
# 6. Adapter SiDATA: pengganti drop-in sihd_fetch_enom_sitedown -> (DataFrame, diag)
# =============================================================================
def fetch_sitedown_df(
    url: str,
    *,
    username: str = "",
    password: str = "",
    find_records: Callable[[Any], Tuple[list, str]],
    to_dataframe: Callable[[list], Any],
    min_records: int = 1,
    **fetch_kwargs: Any,
) -> Tuple[Any, Dict[str, Any]]:
    """Tarik data.json lalu ubah menjadi DataFrame Site Down. TIDAK PERNAH melempar exception.

    ``find_records``  : fungsi pencari record milik aplikasi (``_sihd_find_best_records_in_json``).
    ``to_dataframe``  : fungsi normalisasi milik aplikasi (``_sihd_extract_sitedown_from_records``).
    Kembalian ``(df, diag)`` memakai kunci diag yang sama dengan fungsi lama
    (ok, logged_in, source_url, message, tried, preview) + user_message, hint, error_kind,
    status_code, attempts, elapsed_s.
    Catatan: ``min_records=1`` menjaga perilaku lama (kosong = gagal). Set 0 bila daftar kosong
    boleh dianggap "tidak ada site down".
    """
    import pandas as pd  # lazy; pandas sudah ada di aplikasi

    meta: Optional[FetchMeta] = None
    try:
        payload, meta = fetch_json_safe(url, username=username, password=password, **fetch_kwargs)
        try:
            try:
                recs, path = find_records(payload)
            except Exception as e:
                raise FetchError("schema", "Gagal mencari daftar Site Down di dalam JSON.",
                                 detail=f"{type(e).__name__}: {_scrub(e, password)}") from None
            if not recs:
                raise FetchError("schema", "JSON valid, tetapi daftar Site Down tidak ditemukan.",
                                 hint="Struktur data.json mungkin berubah. Kirim contoh isinya ke admin aplikasi.",
                                 detail=_describe_shape(payload))
            recs = validate_records(recs, min_records=min_records)
            try:
                df = to_dataframe(recs)
            except Exception as e:
                raise FetchError("schema", "Gagal menormalisasi data Site Down.",
                                 detail=f"{type(e).__name__}: {_scrub(e, password)}") from None
            if df is None or getattr(df, "empty", True):
                raise FetchError("schema", f"{len(recs)} record terbaca, tetapi tidak ada Site ID yang valid.",
                                 hint="Pastikan kolom Site ID ada (pola 3 huruf + 3 angka, contoh PLK001).",
                                 detail=f"Kunci pada record pertama: {list(recs[0].keys())[:20]}")
        except FetchError as e:
            e.url, e.attempts, e.elapsed_s, e.log = meta.url, meta.attempts, meta.elapsed_s, meta.log
            raise
        n = len(df)
        return df, {
            "ok": True, "logged_in": True, "source_url": meta.url,
            "message": f"Berhasil menarik {n} Site Down dari {meta.url} (struktur: {path}).",
            "user_message": f"Berhasil menarik {n} Site Down.", "hint": "",
            "tried": list(meta.log), "preview": "", "error_kind": "", "status_code": meta.status_code,
            "attempts": meta.attempts, "elapsed_s": round(meta.elapsed_s, 2),
        }
    except FetchError as e:
        return pd.DataFrame(), e.to_diag()
    except Exception as e:  # jaring pengaman terakhir: jangan pernah menjatuhkan halaman
        _logger.exception("fetch_sitedown_df: error tak terduga")
        err = FetchError("unexpected", "Terjadi kesalahan tak terduga saat memproses data.",
                         hint="Coba lagi. Jika terulang, laporkan ke admin aplikasi dengan detail teknis di bawah.",
                         detail=f"{type(e).__name__}: {_scrub(e, password)}")
        if meta is not None:
            err.url, err.attempts, err.elapsed_s, err.log = meta.url, meta.attempts, meta.elapsed_s, meta.log
        return pd.DataFrame(), err.to_diag()


# =============================================================================
# 7. Helper Streamlit
# =============================================================================
_KIND_TITLES = {
    "config": "⚙️ Pengaturan tidak valid",
    "timeout": "⏱️ Server tidak merespons tepat waktu",
    "connection": "🔌 Tidak dapat terhubung ke server",
    "tls": "🔒 Sertifikat keamanan server bermasalah",
    "auth": "🔑 Login ditolak",
    "forbidden": "⛔ Akses ditolak",
    "not_found": "🔎 Endpoint tidak ditemukan",
    "rate_limit": "🚦 Terlalu banyak permintaan",
    "server": "🛠️ Server portal sedang bermasalah",
    "http": "⚠️ Server membalas dengan error",
    "redirect": "↪️ Pengalihan tidak diizinkan",
    "empty": "📭 Respons kosong",
    "html": "🔐 Server mengirim halaman web, bukan JSON",
    "not_json": "📄 Respons bukan JSON yang valid",
    "too_large": "📦 Respons terlalu besar",
    "schema": "🧩 Struktur data tidak sesuai",
    "unexpected": "❗ Kesalahan tak terduga",
}


def credentials_from_secrets(section: str = "enom") -> Tuple[str, str]:
    """Baca (username, password) dari ``st.secrets[section]``; ("", "") bila tidak ada.

    .streamlit/secrets.toml:
        [enom]
        username = "..."
        password = "..."
    """
    try:
        import streamlit as st
        sec = st.secrets.get(section, {})
        return str(sec.get("username", "") or ""), str(sec.get("password", "") or "")
    except Exception:
        return "", ""


def render_fetch_error(err_or_diag: Union[FetchError, Mapping[str, Any]], *, show_details: bool = True) -> None:
    """Tampilkan error pengambilan data di Streamlit: judul, penjelasan, saran, dan detail teknis.

    Menerima ``FetchError`` atau kamus ``diag`` dari ``fetch_sitedown_df``. Aman dipanggil di dalam
    ``st.expander`` (Streamlit melarang expander bersarang, jadi detail ditampilkan inline).
    """
    import streamlit as st

    d: Dict[str, Any] = err_or_diag.to_diag() if isinstance(err_or_diag, FetchError) else dict(err_or_diag or {})
    kind = d.get("error_kind") or "unexpected"
    st.error(f"**{_KIND_TITLES.get(kind, _KIND_TITLES['unexpected'])}**\n\n"
             f"{d.get('user_message') or d.get('message') or 'Terjadi kesalahan.'}")
    if d.get("hint"):
        st.info(f"💡 {d['hint']}")
    if not show_details or not (d.get("tried") or d.get("preview") or d.get("source_url")):
        return
    try:
        box = st.expander("🔍 Detail teknis (untuk admin)")
    except Exception:  # sedang berada di dalam expander lain
        st.caption("🔍 Detail teknis (untuk admin)")
        box = st.container()
    with box:
        bits = []
        if d.get("source_url"):
            bits.append(f"Endpoint: `{d['source_url']}`")
        if d.get("status_code"):
            bits.append(f"HTTP: `{d['status_code']}`")
        if d.get("attempts"):
            bits.append(f"Percobaan: `{d['attempts']}`")
        if d.get("elapsed_s"):
            bits.append(f"Durasi: `{d['elapsed_s']} dtk`")
        if bits:
            st.markdown(" · ".join(bits))
        if d.get("tried"):
            st.code("\n".join(str(x) for x in d["tried"]), language="text")
        if d.get("preview"):
            st.caption("Cuplikan respons / detail:")
            st.code(str(d["preview"]), language="text")
