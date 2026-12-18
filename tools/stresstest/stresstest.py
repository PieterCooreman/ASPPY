"""ASPPY stresstest - een kleine webapp om ASPPY onder belasting te zien.

    python tools/stresstest/stresstest.py            # opent http://127.0.0.1:8190
    python tools/stresstest/stresstest.py --port 8290   # andere poort

De app start zelf een APARTE ASPPY-instantie (standaard op 127.0.0.1:8197) met
de testpagina's uit tools/stresstest/www, plus een trage nep-backend voor de
I/O-pagina. Ze raakt geen andere servers aan. Alles draait op localhost.

Alleen de standaardbibliotheek. CPU- en geheugenmetingen gebruiken de Win32 API
en tonen niets op andere systemen.
"""
import argparse
import asyncio
import json
import multiprocessing as mp
import os
import queue
import re
import subprocess
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(os.path.dirname(HERE))
HOST = "127.0.0.1"


# ---------------------------------------------------------------------------
# Lastgenerator (draait in aparte processen, één asyncio-lus per proces)
# ---------------------------------------------------------------------------

async def _worker(port, path, deadline, opts, stats):
    reader = writer = None
    cookie = ""
    timeout = opts["timeout"]
    while time.perf_counter() < deadline:
        t0 = time.perf_counter()
        try:
            if writer is None:
                reader, writer = await asyncio.wait_for(asyncio.open_connection(HOST, port), timeout)
            hdr = f"GET {path} HTTP/1.1\r\nHost: localhost\r\n"
            if cookie and opts["cookies"]:
                hdr += f"Cookie: {cookie}\r\n"
            if not opts["keepalive"]:
                hdr += "Connection: close\r\n"
            writer.write((hdr + "\r\n").encode())
            await writer.drain()
            head = (await asyncio.wait_for(reader.readuntil(b"\r\n\r\n"), timeout)).decode("latin-1")
            status = int(head.split(" ", 2)[1])
            m = re.search(r"(?i)content-length:\s*(\d+)", head)
            body = b""
            if m:
                body = await asyncio.wait_for(reader.readexactly(int(m.group(1))), timeout)
            elif re.search(r"(?i)transfer-encoding:\s*chunked", head):
                while True:
                    ln = await asyncio.wait_for(reader.readuntil(b"\r\n"), timeout)
                    n = int(ln.strip().split(b";")[0], 16)
                    body += (await asyncio.wait_for(reader.readexactly(n + 2), timeout))[:-2]
                    if n == 0:
                        break
            else:
                body = await asyncio.wait_for(reader.read(), timeout)
                writer.close()
                writer = None
            c = re.search(r"(?i)set-cookie:\s*([^;\r\n]+)", head)
            if c:
                cookie = c.group(1)
            if writer is not None and (not opts["keepalive"] or re.search(r"(?i)connection:\s*close", head)):
                writer.close()
                writer = None
            if status == 200:
                stats["lat"].append(time.perf_counter() - t0)
            else:
                k = f"HTTP {status}"
                stats["err"][k] = stats["err"].get(k, 0) + 1
                if k not in stats["sample"]:
                    txt = re.sub(r"<[^>]+>", " ", body.decode("utf-8", "replace"))
                    stats["sample"][k] = re.sub(r"\s+", " ", txt).strip()[:300]
        except asyncio.TimeoutError:
            stats["err"]["timeout"] = stats["err"].get("timeout", 0) + 1
            if writer is not None:
                writer.close()
            writer = None
        except Exception as e:  # verbinding geweigerd, reset, ...
            k = type(e).__name__
            stats["err"][k] = stats["err"].get(k, 0) + 1
            stats["sample"].setdefault(k, str(e)[:300])
            if writer is not None:
                try:
                    writer.close()
                except Exception:
                    pass
            writer = None
            await asyncio.sleep(0.05)
    if writer is not None:
        writer.close()


def load_process(port, path, conns, start_at, dur, opts, out_q):
    """Eén lastproces: `conns` verbindingen; stuurt elke seconde een tussenstand."""
    async def main():
        while time.time() < start_at:
            await asyncio.sleep(0.005)
        deadline = time.perf_counter() + dur
        stats = {"lat": [], "err": {}, "sample": {}}

        async def reporter():
            while time.perf_counter() < deadline:
                await asyncio.sleep(1.0)
                lat, err = stats["lat"], stats["err"]
                stats["lat"], stats["err"] = [], {}
                out_q.put(("tick", lat, err, dict(stats["sample"])))

        tasks = [_worker(port, path, deadline, opts, stats) for _ in range(conns)]
        await asyncio.gather(reporter(), *tasks)
        out_q.put(("done", stats["lat"], stats["err"], dict(stats["sample"])))
    asyncio.run(main())


# ---------------------------------------------------------------------------
# Win32-metingen: CPU en geheugen van de ASPPY-server, en CPU van het hele systeem
# ---------------------------------------------------------------------------

class ProcMeter:
    def __init__(self, pid):
        self.ok = sys.platform == "win32"
        if not self.ok:
            return
        import ctypes
        import ctypes.wintypes as wt
        self.ct, self.wt = ctypes, wt
        self.k32 = ctypes.windll.kernel32
        self.h = self.k32.OpenProcess(0x1000 | 0x0400, False, pid)

        class PMC(ctypes.Structure):
            _fields_ = [("cb", wt.DWORD), ("PageFaultCount", wt.DWORD)] + [
                (n, ctypes.c_size_t) for n in (
                    "PeakWorkingSetSize", "WorkingSetSize", "QuotaPeakPagedPoolUsage",
                    "QuotaPagedPoolUsage", "QuotaPeakNonPagedPoolUsage", "QuotaNonPagedPoolUsage",
                    "PagefileUsage", "PeakPagefileUsage")]
        self.PMC = PMC
        self.last = None

    def _ft(self, f):
        return ((f.dwHighDateTime << 32) | f.dwLowDateTime) / 1e7

    def sample(self):
        """-> dict met server-CPU (% van één kern), geheugen (MB), handles, systeem-CPU (%)."""
        if not self.ok:
            return {}
        ct, wt = self.ct, self.wt
        c, e, k, u = (wt.FILETIME() for _ in range(4))
        self.k32.GetProcessTimes(self.h, ct.byref(c), ct.byref(e), ct.byref(k), ct.byref(u))
        pcpu = self._ft(k) + self._ft(u)
        pmc = self.PMC()
        pmc.cb = ct.sizeof(self.PMC)
        ct.windll.psapi.GetProcessMemoryInfo(self.h, ct.byref(pmc), pmc.cb)
        hc = wt.DWORD()
        self.k32.GetProcessHandleCount(self.h, ct.byref(hc))
        si, sk, su = (wt.FILETIME() for _ in range(3))
        self.k32.GetSystemTimes(ct.byref(si), ct.byref(sk), ct.byref(su))
        idle, busy = self._ft(si), self._ft(sk) + self._ft(su)  # kernel bevat idle
        now = time.perf_counter()
        out = {"mem_mb": round(pmc.WorkingSetSize / 2**20, 1), "handles": hc.value}
        if self.last:
            dt = now - self.last[0]
            out["cpu_pct"] = round((pcpu - self.last[1]) / dt * 100)
            dbusy, didle = busy - self.last[2], idle - self.last[3]
            out["sys_pct"] = round((dbusy - didle) / dbusy * 100) if dbusy > 0 else 0
        self.last = (now, pcpu, busy, idle)
        return out


def pct(sorted_lat, p):
    if not sorted_lat:
        return None
    return round(sorted_lat[min(len(sorted_lat) - 1, int(len(sorted_lat) * p))] * 1000, 1)


# ---------------------------------------------------------------------------
# Toestand van de app
# ---------------------------------------------------------------------------

class State:
    def __init__(self):
        self.lock = threading.Lock()
        self.server = None          # subprocess.Popen van ASPPY
        self.server_cfg = {}
        self.backend = None         # ThreadingHTTPServer (nep-backend)
        self.log = []               # laatste regels uit de ASPPY-console
        self.run = None             # dict met de lopende/laatste test
        self.stop_flag = threading.Event()

    def snapshot(self):
        with self.lock:
            return {
                "server": {
                    "running": bool(self.server and self.server.poll() is None),
                    "pid": self.server.pid if self.server else None,
                    "cfg": self.server_cfg,
                    "exit": self.server.poll() if self.server else None,
                },
                "log": self.log[-60:],
                "run": self.run,
            }


ST = State()


# --- nep-backend voor io.asp ------------------------------------------------

class SlowHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def do_GET(self):
        q = parse_qs(urlparse(self.path).query)
        time.sleep(int(q.get("ms", ["100"])[0]) / 1000)
        b = b"ok"
        self.send_response(200)
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def log_message(self, *a):
        pass


class Backend(ThreadingHTTPServer):
    daemon_threads = True
    request_queue_size = 1024


# --- ASPPY starten/stoppen ---------------------------------------------------

def port_in_use(port):
    import socket
    try:
        socket.create_connection((HOST, port), 0.3).close()
        return True
    except OSError:
        return False


def start_server(cfg):
    """Start een aparte ASPPY-instantie. -> (ok, foutmelding)"""
    stop_server()
    port = int(cfg.get("port", 8197))
    bport = int(cfg.get("backend_port", 8195))
    # Nooit een bestaande server (bv. een live service) belasten.
    if port_in_use(port):
        return False, f"poort {port} is al in gebruik door een ander programma; kies een vrije poort"
    if port == bport:
        return False, "de ASPPY-poort en de backend-poort moeten verschillen"
    if (ST.backend is None or ST.backend.server_address[1] != bport) and port_in_use(bport):
        return False, f"backend-poort {bport} is al in gebruik; kies een vrije poort"
    env = dict(os.environ)
    env["ASP_PY_ALLOW_LOCALHOST"] = "1"
    env["STRESS_BACKLOG"] = str(int(cfg.get("backlog", 128)))
    env["PYTHONUNBUFFERED"] = "1"
    for line in (cfg.get("env") or "").splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    docroot = cfg.get("docroot") or os.path.join(HERE, "www")
    # De testserver stopt mee wanneer deze app stopt, ook als het venster
    # gewoon gesloten wordt (anders bleef ze op de achtergrond draaien).
    launcher = (
        "import os, sys, threading\n"
        "sys.path.insert(0, sys.argv[1])\n"
        "def watch_parent(pid):\n"
        "    if sys.platform == 'win32':\n"
        "        import ctypes\n"
        "        k = ctypes.windll.kernel32\n"
        "        h = k.OpenProcess(0x00100000, False, pid)\n"
        "        if h: k.WaitForSingleObject(h, 0xFFFFFFFF)\n"
        "    else:\n"
        "        import time\n"
        "        while os.getppid() == pid: time.sleep(1)\n"
        "    os._exit(0)\n"
        "threading.Thread(target=watch_parent, args=(int(sys.argv[5]),), daemon=True).start()\n"
        "import ASPPY.server as s\n"
        "s.ASPHTTPServer.request_queue_size = int(os.environ['STRESS_BACKLOG'])\n"
        "s.run(sys.argv[2], int(sys.argv[3]), sys.argv[4])\n"
    )
    proc = subprocess.Popen(
        [sys.executable, "-c", launcher, REPO, HOST, str(port), docroot, str(os.getpid())],
        cwd=REPO, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    with ST.lock:
        ST.server = proc
        ST.server_cfg = {"port": port, "backend_port": bport, "docroot": docroot,
                         "backlog": int(env["STRESS_BACKLOG"])}
        ST.log = []

    def pump():
        for raw in proc.stdout:
            line = raw.decode("utf-8", "replace").rstrip()
            with ST.lock:
                ST.log.append(time.strftime("%H:%M:%S ") + line)
                del ST.log[:-500]
    threading.Thread(target=pump, daemon=True).start()

    if ST.backend is None or ST.backend.server_address[1] != bport:
        if ST.backend is not None:
            ST.backend.shutdown()
            ST.backend.server_close()
        ST.backend = Backend((HOST, bport), SlowHandler)
        threading.Thread(target=ST.backend.serve_forever, daemon=True).start()

    # wachten tot de poort antwoordt
    for _ in range(50):
        if proc.poll() is not None:
            break
        if port_in_use(port):
            return True, None
        time.sleep(0.1)
    if proc.poll() is None:
        return True, None
    return False, "ASPPY stopte meteen; zie de console hieronder"


def stop_server():
    with ST.lock:
        proc = ST.server
    if proc and proc.poll() is None:
        proc.kill()
        proc.wait(5)


# --- testloop ---------------------------------------------------------------

def run_test(cfg):
    port = ST.server_cfg["port"]
    path = cfg["path"]
    if not path.startswith("/"):
        path = "/" + path
    levels = [int(x) for x in cfg["levels"]]
    dur = float(cfg["duration"])
    opts = {"keepalive": bool(cfg.get("keepalive", True)),
            "cookies": bool(cfg.get("cookies", True)),
            "timeout": float(cfg.get("timeout", 10))}
    run = {"cfg": cfg, "path": path, "state": "running", "started": time.time(),
           "steps": [], "current": None}
    with ST.lock:
        ST.run = run
    meter = ProcMeter(ST.server.pid)
    meter.sample()
    try:
        for conc in levels:
            if ST.stop_flag.is_set() or ST.server.poll() is not None:
                break
            step = {"conc": conc, "ticks": [], "summary": None}
            with ST.lock:
                run["current"] = step
                run["last"] = step
            nproc = 1 if conc <= 8 else min(8, conc // 8 + 1)
            split = [conc // nproc + (1 if i < conc % nproc else 0) for i in range(nproc)]
            q = mp.Queue()
            start_at = time.time() + 1.0
            ps = [mp.Process(target=load_process, args=(port, path, n, start_at, dur, opts, q), daemon=True)
                  for n in split if n]
            for p in ps:
                p.start()
            while time.time() < start_at:
                time.sleep(0.01)
            meter.sample()
            all_lat, all_err, samples = [], {}, {}
            done, sec_lat, sec_err, last_tick = 0, [], {}, time.perf_counter()
            peak = {"mem_mb": 0, "handles": 0}
            cpu_samples = []
            while done < len(ps):
                try:
                    kind, lat, err, smp = q.get(timeout=0.2)
                    sec_lat += lat
                    for k, v in err.items():
                        sec_err[k] = sec_err.get(k, 0) + v
                    samples.update(smp)
                    if kind == "done":
                        done += 1
                except queue.Empty:
                    pass
                if time.perf_counter() - last_tick >= 1.0 or done == len(ps):
                    dt = time.perf_counter() - last_tick
                    last_tick = time.perf_counter()
                    m = meter.sample()
                    sec_lat.sort()
                    tick = {"t": round(time.time() - start_at, 1), "rps": round(len(sec_lat) / dt, 1),
                            "p50": pct(sec_lat, .5), "p95": pct(sec_lat, .95),
                            "errors": sum(sec_err.values()), **m}
                    full = dt >= 0.5  # een kort restje na de laatste seconde niet als punt tonen
                    if "cpu_pct" in m and full:
                        cpu_samples.append(m["cpu_pct"])
                    peak["mem_mb"] = max(peak["mem_mb"], m.get("mem_mb", 0))
                    peak["handles"] = max(peak["handles"], m.get("handles", 0))
                    all_lat += sec_lat
                    for k, v in sec_err.items():
                        all_err[k] = all_err.get(k, 0) + v
                    sec_lat, sec_err = [], {}
                    with ST.lock:
                        if full:
                            step["ticks"].append(tick)
                        step["errors"] = dict(all_err)
                        step["samples"] = dict(samples)
                if ST.stop_flag.is_set():
                    for p in ps:
                        p.terminate()
                    break
            for p in ps:
                p.join(2)
            all_lat.sort()
            summary = {"conc": conc, "rps": round(len(all_lat) / dur, 1), "ok": len(all_lat),
                       "p50": pct(all_lat, .5), "p95": pct(all_lat, .95), "p99": pct(all_lat, .99),
                       "max": round(all_lat[-1] * 1000, 1) if all_lat else None,
                       "errors": all_err, "error_total": sum(all_err.values()),
                       "cpu_pct": round(sum(cpu_samples) / len(cpu_samples)) if cpu_samples else None,
                       "sys_pct": None, "mem_mb": peak["mem_mb"], "handles": peak["handles"],
                       "samples": samples}
            sys_s = [t.get("sys_pct") for t in step["ticks"] if t.get("sys_pct") is not None]
            if sys_s:
                summary["sys_pct"] = round(sum(sys_s) / len(sys_s))
            with ST.lock:
                step["summary"] = summary
                run["steps"].append(summary)
            time.sleep(float(cfg.get("pause", 2)))
    finally:
        with ST.lock:
            run["state"] = "stopped" if ST.stop_flag.is_set() else "done"
            if ST.server and ST.server.poll() is not None:
                run["state"] = "server_crashed"
            run["current"] = None
        ST.stop_flag.clear()


# ---------------------------------------------------------------------------
# HTTP-interface van de app
# ---------------------------------------------------------------------------

class AppHandler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _json(self, obj, code=200):
        b = json.dumps(obj).encode()
        self.send_response(code)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            with open(os.path.join(HERE, "index.html"), "rb") as f:
                b = f.read()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(b)))
            self.end_headers()
            self.wfile.write(b)
        elif self.path == "/api/status":
            self._json(ST.snapshot())
        else:
            self._json({"error": "niet gevonden"}, 404)

    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        body = json.loads(self.rfile.read(n) or b"{}")
        if self.path == "/api/server/start":
            if ST.run and ST.run.get("state") == "running":
                return self._json({"error": "er loopt nog een test"}, 409)
            ok, err = start_server(body)
            self._json({"ok": ok, "error": err, **ST.snapshot()}, 200 if ok else 409)
        elif self.path == "/api/server/stop":
            stop_server()
            self._json(ST.snapshot())
        elif self.path == "/api/run":
            if not (ST.server and ST.server.poll() is None):
                return self._json({"error": "start eerst de ASPPY-testserver"}, 409)
            if ST.run and ST.run.get("state") == "running":
                return self._json({"error": "er loopt al een test"}, 409)
            threading.Thread(target=run_test, args=(body,), daemon=True).start()
            time.sleep(0.1)
            self._json(ST.snapshot())
        elif self.path == "/api/run/stop":
            ST.stop_flag.set()
            self._json(ST.snapshot())
        else:
            self._json({"error": "niet gevonden"}, 404)


def main():
    ap = argparse.ArgumentParser(description="ASPPY stresstest-webapp")
    ap.add_argument("--port", type=int, default=8190, help="poort van deze app (standaard 8190)")
    ap.add_argument("--no-browser", action="store_true", help="browser niet automatisch openen")
    a = ap.parse_args()
    httpd = ThreadingHTTPServer((HOST, a.port), AppHandler)
    httpd.daemon_threads = True
    url = f"http://{HOST}:{a.port}/"
    print(f"ASPPY stresstest draait op {url}  (Ctrl+C om te stoppen)")
    if not a.no_browser:
        webbrowser.open(url)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        ST.stop_flag.set()
        stop_server()
        print("Gestopt; de ASPPY-testserver is ook gestopt.")


if __name__ == "__main__":
    main()
