"""Two-release PWA test: temporary app copies, synthetic data, stdlib + CI Chrome.

The repository files are never rewritten. A new release is published only in a
temporary HTTP directory while two controlled tabs keep separate active jobs.
"""

import json
import os
from pathlib import Path
import re
import shutil
import socket
import subprocess
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer


ROOT = Path(__file__).resolve().parents[1]
APP_PATH = "/excel-mask-app/"
ANCHOR_PATH = "/update-test-anchor.html"
OTHER_CACHE = "unrelated-app-update-test"
OTHER_MARKER = "/update-test-other-cache-marker"
SAMPLE_ORG = "架空みどり商事"
CSV_ORG = "UPDATE_TEST_PRIVATE_ORG"
CSV_ITEM = "UPDATE_TEST_PRIVATE_ITEM"


class Handler(SimpleHTTPRequestHandler):
    def do_GET(self):
        path = urllib.parse.urlsplit(self.path).path
        if path == ANCHOR_PATH:
            body = b"<!doctype html><title>Update test anchor</title><p>Outside app scope</p>"
            self.send_response(200)
            self.send_header("Content-Type", "text/html;charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return
        if not path.startswith(APP_PATH):
            self.send_error(404)
            return
        self.path = "/" + self.path[len(APP_PATH):]
        # Update requests must see the changed script even if the two test
        # releases happen to have filesystem timestamps in the same second.
        if "If-Modified-Since" in self.headers:
            del self.headers["If-Modified-Since"]
        super().do_GET()

    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def log_message(self, *args):
        pass


def wait(fn, label, timeout=25):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            value = fn()
            if value:
                return value
        except (RuntimeError, urllib.error.URLError):
            pass
        time.sleep(0.15)
    raise AssertionError("Timeout: " + label)


def prepare_releases(site):
    """Make both immutable asset directories; initially publish only old shell."""
    shutil.copytree(ROOT / "releases", site / "releases")
    for name in ("index.html", "manifest.webmanifest", "sw.js"):
        shutil.copy2(ROOT / name, site / name)
    source = (site / "sw.js").read_text(encoding="utf-8")
    prefix_match = re.search(r'const\s+PREFIX\s*=\s*"([^"]+)"', source)
    version_match = re.search(r'const\s+VERSION\s*=\s*PREFIX\s*\+\s*"([^"]+)"', source)
    assert prefix_match and version_match, "SW cache prefix/version must be explicit"
    prefix, old = prefix_match.group(1), version_match.group(1)
    new = old + "-update-test"
    shutil.copytree(site / "releases" / old, site / "releases" / new)
    replacements = {}
    for name in ("index.html", "manifest.webmanifest", "sw.js"):
        old_text = (site / name).read_text(encoding="utf-8")
        assert old in old_text, name + " must identify its release"
        replacements[name] = old_text.replace(old, new)
    return old, new, prefix + old, prefix + new, replacements


def publish(site, replacements):
    # Assets already exist. Publish the shell before the new worker so its
    # install event caches the matching new shell and matching release paths.
    for name in ("index.html", "manifest.webmanifest", "sw.js"):
        temp = site / (name + ".next")
        temp.write_text(replacements[name], encoding="utf-8")
        os.replace(temp, site / name)


def run():
    driver_path = shutil.which("chromedriver")
    browser_path = shutil.which("google-chrome") or shutil.which("chromium")
    assert driver_path and browser_path, "Chrome and ChromeDriver are required"
    with tempfile.TemporaryDirectory(prefix="excel-mask-update-") as tmp:
        site = Path(tmp) / "site"
        site.mkdir()
        old, new, old_cache, new_cache, replacements = prepare_releases(site)
        csv_path = Path(tmp) / "synthetic-update-check.csv"
        csv_path.write_text(
            "日付,取引先,品目,数量,金額\n"
            f"2026-11-01,{CSV_ORG},{CSV_ITEM},2,2500\n",
            encoding="utf-8",
        )
        server = ThreadingHTTPServer(("127.0.0.1", 0), partial(Handler, directory=str(site)))
        threading.Thread(target=server.serve_forever, daemon=True).start()
        origin = f"http://127.0.0.1:{server.server_address[1]}"
        app_url = origin + APP_PATH
        with socket.socket() as sock:
            sock.bind(("127.0.0.1", 0))
            driver_port = sock.getsockname()[1]
        base = f"http://127.0.0.1:{driver_port}"
        proc = subprocess.Popen(
            [driver_path, f"--port={driver_port}", "--allowed-ips=127.0.0.1"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        session = None
        passed = 0

        def http(method, path, data=None):
            body = None if data is None else json.dumps(data).encode()
            request = urllib.request.Request(
                base + path,
                data=body,
                headers={"Content-Type": "application/json"},
                method=method,
            )
            try:
                with urllib.request.urlopen(request, timeout=35) as response:
                    return json.load(response)["value"]
            except urllib.error.HTTPError as error:
                value = json.load(error).get("value", {})
                kind = value.get("error", "webdriver error")
                detail = "" if kind == "unexpected alert open" else ": " + value.get("message", "")[:1000]
                raise RuntimeError(kind + detail) from None

        def wd(method, path="", data=None):
            return http(method, "/session/" + session + path, data)

        def js(script, *args):
            return wd("POST", "/execute/sync", {"script": script, "args": list(args)})

        def cdp(command, params):
            return wd("POST", "/goog/cdp/execute", {"cmd": command, "params": params})

        def promise(expression):
            result = cdp("Runtime.evaluate", {
                "expression": expression, "awaitPromise": True, "returnByValue": True,
            })
            if result.get("exceptionDetails"):
                raise RuntimeError("Browser promise rejected")
            return result.get("result", {}).get("value")

        def find(selector):
            return wd("POST", "/element", {
                "using": "css selector", "value": selector,
            })["element-6066-11e4-a52e-4f735466cecf"]

        def click(selector):
            wd("POST", "/element/" + find(selector) + "/click", {})

        def check(value, label):
            nonlocal passed
            if not value:
                raise AssertionError(label)
            passed += 1
            print("PASS", label, flush=True)

        def switch(handle):
            wd("POST", "/window", {"handle": handle})

        def new_tab(url):
            handle = wd("POST", "/window/new", {"type": "tab"})["handle"]
            switch(handle)
            wd("POST", "/url", {"url": url})
            return handle

        def app_ready():
            wait(lambda: js("return !!document.querySelector('#sample')"), "app ready")

        def sw_state():
            return promise(
                "navigator.serviceWorker.getRegistration(" + json.dumps(app_url) + ")"
                ".then(r=>({active:r?.active?.state,waiting:r?.waiting?.state,"
                "controlled:!!navigator.serviceWorker.controller}))"
            )

        def cache_keys():
            return promise("caches.keys()")

        def mark_document(label):
            js(
                "window.updateTestDocument=arguments[0];window.updateTestControllerChanges=0;"
                "navigator.serviceWorker.addEventListener('controllerchange',"
                "()=>window.updateTestControllerChanges++);",
                label,
            )

        def document_unchanged(label):
            return js(
                "return window.updateTestDocument===arguments[0] && "
                "window.updateTestControllerChanges===0;", label,
            )

        def approve():
            preview = js("return document.querySelector('#preview')?.value || ''")
            data = json.loads(preview.split("\n")[-1])
            token = data["rows"][0][data["columns"].index("取引先")]
            click("#approve-check")
            click("#approve")
            wait(
                lambda: js("return !!document.querySelector('#answer') || !!document.querySelector('#manual-copy')"),
                "copy completion",
            )
            if js("return !!document.querySelector('#manual-copy')"):
                assert js("return document.querySelector('#manual-copy').value") == preview
                click("#manual-done")
            wait(lambda: js("return !!document.querySelector('#answer')"), "answer entry")
            return token

        def sample_job():
            click("#sample")
            click('[data-col="7"][data-decision="omit"]')
            return approve()

        def restored(token):
            js(
                "const e=document.querySelector('#answer');e.value=arguments[0];"
                "e.dispatchEvent(new Event('input',{bubbles:true}));", token,
            )
            click("#restore")
            return js("return document.querySelector('#result')?.value")

        def end_job():
            try:
                click("#end")
            except RuntimeError as error:
                if str(error) != "unexpected alert open":
                    raise
            wait(lambda: wd("GET", "/alert/text"), "end confirmation")
            wd("POST", "/alert/accept", {})
            app_ready()

        def import_csv():
            wd("POST", "/element/" + find("#pick") + "/value", {
                "text": str(csv_path), "value": list(str(csv_path)),
            })
            return wait(
                lambda: js("return document.querySelector('#preview')?.value || ''"),
                "CSV worker import",
            )

        try:
            wait(lambda: http("GET", "/status"), "ChromeDriver")
            result = http("POST", "/session", {
                "capabilities": {"alwaysMatch": {
                    "browserName": "chrome",
                    "unhandledPromptBehavior": "ignore",
                    "goog:chromeOptions": {
                        "binary": browser_path,
                        "args": ["--headless=new", "--no-sandbox", "--disable-dev-shm-usage",
                                 "--disable-background-networking", "--disable-sync", "--no-first-run"],
                    },
                }},
            })
            session = result["sessionId"]
            wd("POST", "/timeouts", {"script": 25000, "pageLoad": 30000})
            wd("POST", "/url", {"url": origin + ANCHOR_PATH})
            anchor = wd("GET", "/window")
            cdp("Browser.grantPermissions", {
                "origin": origin, "permissions": ["clipboardReadWrite", "clipboardSanitizedWrite"],
            })
            promise(
                "caches.open(" + json.dumps(OTHER_CACHE) + ").then(c=>c.put("
                + json.dumps(origin + OTHER_MARKER) + ",new Response('keep-me')))"
            )

            tab_a = new_tab(app_url)
            app_ready()
            if os.environ.get("REVIEW_SCREENSHOTS") == "1":
                encoded=cdp("Page.captureScreenshot",{"format":"png","captureBeyondViewport":False})["data"]
                print("REVIEW_SCREENSHOT short-idle",encoded,flush=True)
            wait(lambda: sw_state().get("active") == "activated", "initial SW activation")
            # The app deliberately does not claim its first, uncontrolled page.
            wd("POST", "/refresh", {})
            app_ready()
            wait(lambda: sw_state().get("controlled"), "old SW control in tab A")
            mark_document("old-A")
            token_a = sample_job()

            tab_b = new_tab(app_url)
            app_ready()
            wait(lambda: sw_state().get("controlled"), "old SW control in tab B")
            mark_document("old-B")
            token_b = sample_job()
            check(token_a != token_b, "two tabs have separate masking sessions")
            switch(tab_a)
            check(restored(token_a) == SAMPLE_ORG, "tab switch retains tab A mapping")
            switch(tab_b)
            check(restored(token_b) == SAMPLE_ORG, "tab switch retains tab B mapping")

            publish(site, replacements)
            promise("navigator.serviceWorker.getRegistration().then(r=>r.update()).then(()=>true)")
            wait(lambda: sw_state().get("waiting") == "installed", "new SW waits for old tabs")
            check(sw_state().get("active") == "activated", "old worker stays active while new release waits")
            keys = cache_keys()
            check(old_cache in keys and new_cache in keys, "both release caches remain while old clients work")
            check(document_unchanged("old-B") and restored(token_b) == SAMPLE_ORG,
                  "new release does not reload or invalidate tab B")
            check(js("return !document.querySelector('#update').hidden"), "waiting update is visible to user")
            switch(tab_a)
            check(document_unchanged("old-A") and restored(token_a) == SAMPLE_ORG,
                  "new release does not reload or invalidate tab A")

            switch(tab_b)
            end_job()
            preview = import_csv()
            check(CSV_ORG not in preview and CSV_ITEM not in preview and '"2500"' in preview,
                  "old release can still load its reader worker after new release installs")
            new_token_b = approve()
            check(restored(new_token_b) == CSV_ORG, "old release can finish a fresh job while update waits")
            end_job()
            wd("DELETE", "/window")
            switch(tab_a)
            check(sw_state().get("waiting") == "installed" and document_unchanged("old-A")
                  and restored(token_a) == SAMPLE_ORG,
                  "closing one tab preserves the other job and keeps update waiting")

            end_job()
            wd("DELETE", "/window")
            switch(anchor)
            check(not sw_state().get("controlled"), "anchor tab remains outside app scope")
            wait(lambda: sw_state().get("active") == "activated" and not sw_state().get("waiting")
                 and new_cache in cache_keys() and old_cache not in cache_keys(),
                 "new release activates after last app tab closes")
            check(old_cache not in cache_keys() and new_cache in cache_keys(),
                  "new activation removes old app cache only after old clients close")
            marker = promise(
                "caches.open(" + json.dumps(OTHER_CACHE) + ").then(c=>c.match("
                + json.dumps(origin + OTHER_MARKER) + ")).then(r=>r?.text())"
            )
            check(marker == "keep-me", "unrelated app cache survives update")

            new_tab(app_url)
            app_ready()
            check(sw_state().get("controlled") and new in js("return document.querySelector('.brand small').textContent"),
                  "reopening starts the new release under its worker")
            cdp("Network.emulateNetworkConditions", {
                "offline": True, "latency": 0, "downloadThroughput": 0, "uploadThroughput": 0,
            })
            wd("POST", "/url", {"url": app_url + "?update-offline=1"})
            app_ready()
            check(new in js("return document.querySelector('.brand small').textContent"),
                  "new release shell launches offline")
            preview = import_csv()
            check(CSV_ORG not in preview and CSV_ITEM not in preview and '"2500"' in preview,
                  "new release reader and dependencies work offline")
            end_job()
            cdp("Network.emulateNetworkConditions", {
                "offline": False, "latency": 0, "downloadThroughput": -1, "uploadThroughput": -1,
            })
            print(f"PASS {passed} update and multi-tab checks", flush=True)
        except Exception:
            if session and os.environ.get("REVIEW_SCREENSHOTS") == "1":
                try:
                    encoded=cdp("Page.captureScreenshot",{"format":"png","captureBeyondViewport":False})["data"]
                    print("REVIEW_SCREENSHOT update-failure",encoded,flush=True)
                except Exception:
                    pass
            raise
        finally:
            if session:
                try:
                    wd("DELETE")
                except Exception:
                    pass
            proc.terminate()
            try:
                proc.wait(timeout=10)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.wait(timeout=5)
            server.shutdown()
            server.server_close()


if __name__ == "__main__":
    run()
