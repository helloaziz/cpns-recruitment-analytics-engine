"""Pengambilan data BKN, penjadwalan pengecekan berkala, dan pengiriman notifikasi."""

import gzip
import hashlib
import json
import random
import shutil
import subprocess
import sys
import threading
import time
import urllib.error
import re
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

from .store import iso, normalize_rows, parse_iso, utcnow

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/133.0.0.0 Safari/537.36 Edg/133.0.0.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/132.0.0.0 Safari/537.36",
]
UA = USER_AGENTS[0]

COOLDOWN_SECONDS = 1800  # 30 menit anti-double run
WAF_LOCK_MIN_SECONDS = 3 * 3600  # 3 jam
WAF_LOCK_MAX_SECONDS = 4 * 3600  # 4 jam
WIB = timezone(timedelta(hours=7))

HTTP_STATUS_NOTES = {
    403: "HTTP 403 Forbidden (Kemungkinan blokir WAF/IP sementara)",
    429: "HTTP 429 Too Many Requests (Terkena rate limit BKN)",
    502: "HTTP 502 Bad Gateway (Server BKN sedang padat/gangguan)",
    503: "HTTP 503 Service Unavailable (Server BKN sedang sibuk/maintenance)",
    504: "HTTP 504 Gateway Timeout (Server BKN lambat merespons)",
}


def _pick_user_agent():
    return random.choice(USER_AGENTS)


def _format_bar(pct, width=24):
    filled = int(round((pct / 100.0) * width))
    return "[" + ("█" * filled) + ("░" * (width - filled)) + "]"


def _sleep_countdown(seconds, prefix, show_progress=False):
    if not show_progress:
        time.sleep(seconds)
        return
    end_time = time.time() + seconds
    while True:
        rem = end_time - time.time()
        if rem <= 0:
            break
        sys.stdout.write(f"\r\033[K{prefix} (sisa {rem:4.1f} detik)")
        sys.stdout.flush()
        time.sleep(min(0.2, rem))
    sys.stdout.write(f"\r\033[K{prefix} (selesai)\n")
    sys.stdout.flush()


def _load_http_cache(cache_path):
    if not cache_path:
        return {}
    try:
        p = Path(cache_path)
        if p.exists():
            return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        pass
    return {}


def _save_http_cache(cache_path, cache_data):
    if not cache_path:
        return
    try:
        p = Path(cache_path)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(cache_data, indent=2), encoding="utf-8")
    except Exception:
        pass


def _check_waf_lock(lock_path):
    if not lock_path:
        return {"active": False}
    p = Path(lock_path)
    if not p.exists():
        return {"active": False}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        until = float(data.get("until", 0))
        rem = until - time.time()
        if rem > 0:
            return {
                "active": True,
                "remaining_seconds": int(rem),
                "until_wib": data.get("until_wib", "-"),
                "code": data.get("code", 403),
                "reason": data.get("reason", "WAF/Rate Limit"),
            }
        p.unlink(missing_ok=True)
    except Exception:
        try:
            p.unlink(missing_ok=True)
        except Exception:
            pass
    return {"active": False}


def _activate_waf_lock(lock_path, status_code, reason):
    duration = random.randint(WAF_LOCK_MIN_SECONDS, WAF_LOCK_MAX_SECONDS)
    until_ts = time.time() + duration
    until_wib = datetime.fromtimestamp(until_ts, tz=WIB).strftime("%d %b %Y %H:%M WIB")
    if lock_path:
        try:
            p = Path(lock_path)
            p.parent.mkdir(parents=True, exist_ok=True)
            payload = {
                "until": until_ts,
                "until_wib": until_wib,
                "duration_seconds": duration,
                "code": status_code,
                "reason": reason,
                "created_at": datetime.now(WIB).strftime("%d %b %Y %H:%M:%S WIB"),
            }
            p.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        except Exception:
            pass
    return duration, until_wib


def _clear_waf_lock(lock_path):
    if not lock_path:
        return
    try:
        Path(lock_path).unlink(missing_ok=True)
    except Exception:
        pass


def _discover_latest_spf_url(session_ua):
    portal_url = "https://sscasn.bkn.go.id/daftar-formasi/"
    req = urllib.request.Request(
        portal_url,
        headers={
            "User-Agent": session_ua,
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        },
    )
    with urllib.request.urlopen(req, timeout=30) as resp:
        html = resp.read().decode("utf-8", errors="ignore")

    m_url = re.search(r"https://api-rekrutmen\.bkn\.go\.id/portal/api/spf/[a-zA-Z0-9-]+", html)
    if m_url:
        return m_url.group(0)

    js_paths = re.findall(r"""(?:src|href)=["']([^"']*DaftarFormasi[^"']*\.js)["']""", html)
    for jp in js_paths:
        full_js = urllib.parse.urljoin(portal_url, jp)
        req_js = urllib.request.Request(
            full_js,
            headers={"User-Agent": session_ua, "Accept": "*/*", "Referer": portal_url},
        )
        with urllib.request.urlopen(req_js, timeout=30) as resp_js:
            js_body = resp_js.read()
            if resp_js.headers.get("Content-Encoding") == "gzip":
                js_body = gzip.decompress(js_body)
            js_text = js_body.decode("utf-8", errors="ignore")
        m_js = re.search(r"https://api-rekrutmen\.bkn\.go\.id/portal/api/spf/[a-zA-Z0-9-]+", js_text)
        if m_js:
            return m_js.group(0)
    return None


def fetch(url, timeout=300, show_progress=False, cache_path=None, use_cache=True, waf_lock_path=None):
    """Unduh JSON formasi dengan rotasi User-Agent, circuit breaker WAF, dan retry aman."""
    is_http = url.startswith(("http://", "https://"))
    session_ua = _pick_user_agent()
    if is_http:
        jitter = random.uniform(1.5, 4.0)
        _sleep_countdown(jitter, "[1/4] Jeda aman anti-bot", show_progress=show_progress)

    cache_all = _load_http_cache(cache_path) if (is_http and use_cache) else {}
    entry = cache_all.get(url, {}) if isinstance(cache_all, dict) else {}

    max_retries = 4
    last_err = None
    spinner = "|/-\\"

    for attempt in range(1, max_retries + 1):
        try:
            headers = {
                "User-Agent": session_ua,
                "Accept": "application/json, text/plain, */*",
                "Accept-Language": "id-ID,id;q=0.9,en-US;q=0.8,en;q=0.7",
                "Accept-Encoding": "gzip",
                "Origin": "https://sscasn.bkn.go.id",
                "Referer": "https://sscasn.bkn.go.id/daftar-formasi/",
            }
            if is_http and use_cache:
                if entry.get("etag"):
                    headers["If-None-Match"] = entry["etag"]
                if entry.get("last_modified"):
                    headers["If-Modified-Since"] = entry["last_modified"]

            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                total_bytes = int(resp.headers.get("Content-Length") or 0)
                is_gzip = resp.headers.get("Content-Encoding") == "gzip"
                new_etag = resp.headers.get("ETag")
                new_last_mod = resp.headers.get("Last-Modified")

                chunks = []
                downloaded = 0
                t_dl = time.time()
                last_draw = 0.0
                spin_idx = 0

                while True:
                    chunk = resp.read(65536)
                    if not chunk:
                        break
                    chunks.append(chunk)
                    downloaded += len(chunk)
                    now = time.time()
                    if show_progress and (now - last_draw >= 0.15):
                        elapsed = max(0.001, now - t_dl)
                        dl_mb = downloaded / (1024 * 1024)
                        speed_mb = dl_mb / elapsed
                        if total_bytes > 0:
                            pct = min(100.0, (downloaded / total_bytes) * 100.0)
                            tot_mb = total_bytes / (1024 * 1024)
                            bar = _format_bar(pct)
                            sys.stdout.write(
                                f"\r\033[K[2/4] Unduh API BKN : {bar} {pct:5.1f}% ({dl_mb:.2f}/{tot_mb:.2f} MB | {speed_mb:.2f} MB/s)"
                            )
                        else:
                            ch = spinner[spin_idx % len(spinner)]
                            spin_idx += 1
                            sys.stdout.write(
                                f"\r\033[K[2/4] Unduh API BKN : [{ch}] {dl_mb:.2f} MB terunduh ({speed_mb:.2f} MB/s | {elapsed:.1f}d)"
                            )
                        sys.stdout.flush()
                        last_draw = now

                body = b"".join(chunks)
                if show_progress:
                    elapsed = max(0.001, time.time() - t_dl)
                    dl_mb = downloaded / (1024 * 1024)
                    speed_mb = dl_mb / elapsed
                    bar = _format_bar(100.0)
                    sys.stdout.write(
                        f"\r\033[K[2/4] Unduh API BKN : {bar} 100.0% ({dl_mb:.2f} MB | {speed_mb:.2f} MB/s)\n"
                    )
                    sys.stdout.flush()

                if is_http and cache_path and (new_etag or new_last_mod):
                    full_cache = _load_http_cache(cache_path)
                    full_cache[url] = {
                        "etag": new_etag or entry.get("etag"),
                        "last_modified": new_last_mod or entry.get("last_modified"),
                    }
                    _save_http_cache(cache_path, full_cache)

                if is_gzip:
                    body = gzip.decompress(body)

            data = json.loads(body)
            if not isinstance(data, dict) or data.get("error") is not False or not isinstance(data.get("data"), list):
                msg = data.get("message") if isinstance(data, dict) else None
                raise ValueError(f"Respons BKN tidak valid: {msg or 'format tidak dikenali'}")
            return hashlib.sha256(body).hexdigest(), data["data"]

        except urllib.error.HTTPError as e:
            if e.code == 304:
                if show_progress:
                    sys.stdout.write("\r\033[K[2/4] Unduh API BKN : HTTP 304 Not Modified (0.00 MB - hemat bandwidth!)\n")
                    sys.stdout.flush()
                return "NOT_MODIFIED", []

            last_err = e
            status_desc = HTTP_STATUS_NOTES.get(e.code, f"HTTP {e.code}")
            if show_progress:
                sys.stdout.write("\n")
                sys.stdout.flush()
            if e.code in (429, 403, 502, 503, 504) and attempt < max_retries:
                wait_sec = 20 * attempt + random.uniform(1.0, 5.0)
                print(f"[WARN] {status_desc} saat percobaan {attempt}/{max_retries}.")
                _sleep_countdown(
                    wait_sec,
                    f"[BACKOFF] Menunggu jeda aman sebelum ulang ({attempt}/{max_retries})",
                    show_progress=show_progress,
                )
                continue
            if e.code in (403, 429) and is_http:
                dur, until_wib = _activate_waf_lock(waf_lock_path, e.code, status_desc)
                jam = dur // 3600
                menit = (dur % 3600) // 60
                print(
                    f"[CIRCUIT BREAKER] {status_desc} setelah {max_retries}x percobaan. "
                    f"Mengunci pengecekan otomatis selama {jam} jam {menit} menit (hingga {until_wib}).",
                    file=sys.stderr,
                )
            raise

        except Exception as e:
            last_err = e
            if show_progress:
                sys.stdout.write("\n")
                sys.stdout.flush()
            if attempt < max_retries and is_http:
                wait_sec = 10 * attempt + random.uniform(1.0, 3.0)
                print(f"[WARN] Gangguan koneksi ({e}) saat percobaan {attempt}/{max_retries}.")
                _sleep_countdown(
                    wait_sec,
                    f"[BACKOFF] Menunggu ulang koneksi ({attempt}/{max_retries})",
                    show_progress=show_progress,
                )
                continue
            raise

    raise last_err


def send_notification(cfg, title, message):
    """Kirim lewat agy-notify (bila ada) dan/atau webhook. Kegagalan tidak boleh menghentikan monitor."""
    if cfg.get("notify_command", True) and shutil.which("agy-notify"):
        try:
            subprocess.run(["agy-notify", "post", "-t", title, "-m", message, "--tag", "pemantau-cpns"],
                           timeout=20, capture_output=True)
        except Exception:
            pass
    url = cfg.get("webhook_url") or ""
    if url.startswith(("http://", "https://")):
        try:
            req = urllib.request.Request(
                url, data=json.dumps({"title": title, "message": message}).encode(),
                headers={"Content-Type": "application/json", "User-Agent": _pick_user_agent()})
            urllib.request.urlopen(req, timeout=15).read()
        except Exception:
            pass


def rupiah_n(n):
    return f"{n:,}".replace(",", ".")


class Monitor:
    def __init__(self, store, cfg):
        self.store, self.cfg = store, cfg
        self.interval = cfg["interval_minutes"]
        self.running = False
        self.next_check = None
        self._run_lock = threading.Lock()
        self._stop = threading.Event()
        self._wake = threading.Event()
        self._thread = None
        db_p = getattr(store, "path", None) or getattr(store, "db_path", None)
        base_data = Path(db_p).parent if db_p else (Path(__file__).resolve().parent.parent / "data")
        self._cache_path = base_data / "http_cache.json"
        self._waf_lock_path = base_data / ".waf_lock"

    # ----- satu siklus -----
    def run_once(self, source="jadwal", force=False):
        url = self.cfg["source_url"]
        is_http = url.startswith(("http://", "https://"))

        if is_http:
            if force:
                _clear_waf_lock(self._waf_lock_path)
            else:
                lock_info = _check_waf_lock(self._waf_lock_path)
                if lock_info.get("active"):
                    return {
                        "ok": True,
                        "skipped_waf_lock": True,
                        "remaining_seconds": lock_info["remaining_seconds"],
                        "until_wib": lock_info["until_wib"],
                        "code": lock_info["code"],
                        "reason": lock_info["reason"],
                    }

        if is_http and not force and source in ("cli", "manual"):
            last_any = self.store.last_run()
            if last_any and last_any.get("ok"):
                elapsed = (utcnow() - parse_iso(last_any["ts"])).total_seconds()
                if elapsed < COOLDOWN_SECONDS:
                    return {
                        "ok": True,
                        "skipped_cooldown": True,
                        "elapsed_seconds": int(elapsed),
                        "remaining_seconds": int(COOLDOWN_SECONDS - elapsed),
                    }

        if not self._run_lock.acquire(blocking=False):
            return {"busy": True}
        self.running = True
        t0 = time.time()
        show_progress = (source == "cli")
        try:
            last = self.store.last_ok_run()
            body_hash, raw = fetch(
                url,
                self.cfg.get("fetch_timeout_seconds", 300),
                show_progress=show_progress,
                cache_path=self._cache_path,
                use_cache=(not force and last is not None),
                waf_lock_path=self._waf_lock_path if is_http else None,
            )
            ms = int((time.time() - t0) * 1000)

            if body_hash == "NOT_MODIFIED" and last:
                if show_progress:
                    print("[3/4] Server mengonfirmasi data belum berubah (HTTP 304).", flush=True)
                    print("[4/4] Menggunakan snapshot database terakhir (100%).", flush=True)
                self.store.record_unchanged(last, source, ms)
                return {"ok": True, "unchanged": True, "not_modified": True}

            if show_progress:
                print(f"[3/4] JSON terbaca ({len(raw):,} baris formasi). Mengecek perubahan...", flush=True)
            if last and last["body_hash"] == body_hash:
                if show_progress:
                    print("[4/4] Data identik dengan snapshot terakhir (100%).", flush=True)
                self.store.record_unchanged(last, source, ms)
                return {"ok": True, "unchanged": True}
            if show_progress:
                print("[4/4] Normalisasi & menyimpan ke database SQLite...", flush=True)
            records, syarat = normalize_rows(raw)
            res = self.store.ingest(records, syarat, {
                "source": source, "body_hash": body_hash, "ms": int((time.time() - t0) * 1000)})
            self._after_run(res)
            self.store.prune()
            if show_progress:
                print(f"[4/4] Database SQLite selesai diperbarui (100% | {(time.time() - t0):.1f} detik).", flush=True)
            return {"ok": True, **res}
        except urllib.error.HTTPError as e:
            if e.code == 404 and is_http and "/portal/api/spf" in url:
                try:
                    if show_progress:
                        print("[INFO] Endpoint API BKN 404. Mencari URL endpoint terbaru dari portal SSCASN...", flush=True)
                    discovered = _discover_latest_spf_url(_pick_user_agent())
                    if discovered and discovered != url:
                        self.cfg["source_url"] = discovered
                        cfg_file = Path(__file__).resolve().parent.parent / "config.json"
                        try:
                            cur_cfg = json.loads(cfg_file.read_text(encoding="utf-8")) if cfg_file.exists() else {}
                            cur_cfg["source_url"] = discovered
                            cfg_file.write_text(json.dumps(cur_cfg, indent=2), encoding="utf-8")
                        except Exception:
                            pass
                        if show_progress:
                            print(f"[AUTO-UPDATE] URL API BKN baru ditemukan: {discovered}", flush=True)
                        body_hash, raw = fetch(
                            discovered,
                            self.cfg.get("fetch_timeout_seconds", 300),
                            show_progress=show_progress,
                            cache_path=self._cache_path,
                            use_cache=False,
                            waf_lock_path=self._waf_lock_path,
                        )
                        ms = int((time.time() - t0) * 1000)
                        if show_progress:
                            print(f"[3/4] JSON terbaca ({len(raw):,} baris formasi). Mengecek perubahan...", flush=True)
                        if last and last["body_hash"] == body_hash:
                            if show_progress:
                                print("[4/4] Data identik dengan snapshot terakhir (100%).", flush=True)
                            self.store.record_unchanged(last, source, ms)
                            return {"ok": True, "unchanged": True}
                        if show_progress:
                            print("[4/4] Normalisasi & menyimpan ke database SQLite...", flush=True)
                        records, syarat = normalize_rows(raw)
                        res = self.store.ingest(records, syarat, {
                            "source": source, "body_hash": body_hash, "ms": int((time.time() - t0) * 1000)})
                        self._after_run(res)
                        self.store.prune()
                        if show_progress:
                            print(f"[4/4] Database SQLite selesai diperbarui (100% | {(time.time() - t0):.1f} detik).", flush=True)
                        return {"ok": True, **res}
                except Exception as disc_err:
                    if show_progress:
                        print(f"[WARN] Pencarian otomatis URL API baru gagal: {disc_err}", flush=True)
            if e.code in (403, 429) and is_http:
                lock_info = _check_waf_lock(self._waf_lock_path)
                if lock_info.get("active"):
                    send_notification(
                        self.cfg,
                        "Pemantau CPNS: Circuit Breaker Aktif",
                        f"Terkena HTTP {e.code}. Pengecekan dijeda otomatis hingga {lock_info['until_wib']}.",
                    )
            self.store.record_error(f"{type(e).__name__}: {e}", source, int((time.time() - t0) * 1000))
            return {"ok": False, "error": str(e)}
        except Exception as e:
            self.store.record_error(f"{type(e).__name__}: {e}", source, int((time.time() - t0) * 1000))
            return {"ok": False, "error": str(e)}
        finally:
            self.running = False
            self._run_lock.release()

    def _after_run(self, res):
        if res["baseline"]:
            return
        lines = []
        for name, jumlah, rows in res["instansi_baru"]:
            title = f"Instansi baru: {name}"
            msg = f"{rupiah_n(jumlah)} formasi ({rows} baris) kini terbuka di SSCASN."
            self.store.add_alert(res["run_id"], "instansi", title, msg, rows, jumlah,
                                 {"instansi": name})
            lines.append(f"{name}: {rupiah_n(jumlah)} formasi")
        for w in self.store.list_watches_raw():
            n, j = self.store.count_matching(w["params"], res["run_id"])
            if n:
                title = f"Pantauan \"{w['label']}\": {n} formasi baru"
                msg = f"{rupiah_n(j)} posisi baru cocok dengan pantauanmu."
                self.store.add_alert(res["run_id"], "watch", title, msg, n, j, w["params"], w["id"])
                lines.append(f"{w['label']}: +{n} formasi")
        if lines:
            send_notification(self.cfg, "Pemantau CPNS: ada pembaruan", "; ".join(lines)[:300])

    # ----- penjadwalan -----
    def trigger(self):
        """Jalankan pengecekan manual di thread terpisah. False jika sedang berjalan."""
        if self.running:
            return False

        def job():
            self.run_once("manual")
            self._wake.set()

        threading.Thread(target=job, daemon=True).start()
        return True

    def _seconds_until_due(self):
        lock_info = _check_waf_lock(self._waf_lock_path)
        if lock_info.get("active"):
            return lock_info["remaining_seconds"]
        last = self.store.last_run()
        if not last:
            return 0
        wait = self.interval * 60 if last["ok"] else min(self.interval * 60, 300)
        elapsed = (utcnow() - parse_iso(last["ts"])).total_seconds()
        return max(0, wait - elapsed)

    def _loop(self):
        while not self._stop.is_set():
            wait = self._seconds_until_due()
            self.next_check = iso(utcnow() + timedelta(seconds=wait))
            woke = self._wake.wait(wait)
            self._wake.clear()
            if self._stop.is_set():
                break
            if woke:
                continue
            self.run_once("jadwal")

    def start(self):
        self._thread = threading.Thread(target=self._loop, daemon=True, name="monitor")
        self._thread.start()

    def stop(self):
        self._stop.set()
        self._wake.set()

    def status(self):
        un = self.store.unseen_alerts()
        return {
            "running": self.running,
            "interval_minutes": self.interval,
            "next_check": self.next_check,
            "last_run": self.store.last_run(),
            "last_ok": self.store.last_ok_run(),
            "unseen_alerts": un["n"],
            "latest_alert": self.store.latest_alert(),
            "waf_lock": _check_waf_lock(self._waf_lock_path),
        }
