"""Drive the distributed app through its browser and loopback HTTP interfaces."""
import base64
import csv
import hashlib
import html
import io
import json
import os
import re
import shutil
import subprocess
import sys
import time
from functools import partial
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from playwright.sync_api import sync_playwright

work, evidence, skill = map(Path, sys.argv[1:4])
tier, version = sys.argv[4:6]
fixtures = skill / "fixtures"


def wait_until(read, seconds, name):
    deadline = time.monotonic() + seconds
    while time.monotonic() < deadline:
        value = read()
        if value:
            return value
        time.sleep(0.3)
    raise TimeoutError(name)


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def check_install():
    dist = work / "配布 テスト (1)" / "ECM資料英訳ツール" / version
    manifest = dist / "manifest.json"
    local = work / "install" / "versions" / f"{version}-{sha(manifest)[:8]}"
    metadata = json.loads(manifest.read_text(encoding="utf-8-sig"))
    entries = metadata["files"]
    assert metadata["build_id"] == version and metadata["file_count"] == len(entries) > 0
    paths = {Path(entry["path"]) for entry in entries}
    assert len(paths) == len(entries)
    assert paths == {p.relative_to(dist) for p in dist.rglob("*") if p.is_file() and p != manifest}
    assert all(path.parts[0].lower() not in {"dev", "v91.60", "v92.00"} for path in paths)
    for entry in entries:
        relative = Path(entry["path"])
        assert not relative.anchor and ".." not in relative.parts
        copied = local / relative
        assert copied.stat().st_size == entry["size"]
        assert sha(copied) == entry["sha256"].lower(), relative
    shutil.copyfile(manifest, evidence / "distribution-manifest.json")
    return local, len(entries)


def assert_clean_workbook(payload):
    personal_path = re.compile(r"(?i)\busers[\\/]+(?!(?:public|default)\b)[^\\/\s<>\"']+")
    tenant = re.compile(r"(?i)\b[a-z0-9-]+\.(?:sharepoint|onmicrosoft)\.com\b")
    email = re.compile(r"(?i)[a-z0-9._%+-]+@([a-z0-9.-]+\.[a-z]{2,})")
    example_domain = re.compile(r"(?i)(?:[a-z0-9-]+\.)*example\.(?:com|org|net|co\.jp)")

    with ZipFile(io.BytesIO(payload)) as package:
        assert package.testzip() is None
        assert {"xl/workbook.xml", "xl/styles.xml", "xl/worksheets/sheet1.xml"} <= set(package.namelist())
        for entry in package.infolist():
            data = package.read(entry)
            samples = [entry.filename, data.decode("utf-8", errors="replace").replace("\x00", "")]
            if entry.filename.lower().endswith((".xml", ".rels")):
                root = ElementTree.fromstring(data)
                samples.extend(root.itertext())
                samples.extend(value for node in root.iter() for value in node.attrib.values())
            for sample in samples:
                decoded = unquote(html.unescape(sample))
                assert not personal_path.search(decoded), "Personal profile path in XLSX"
                assert not tenant.search(decoded), "Tenant domain in XLSX"
                assert all(example_domain.fullmatch(domain) for domain in email.findall(decoded)), "Non-example email in XLSX"


def make_workbook(path, rows):
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Synthetic"
    for name, value in rows:
        sheet.append([name, int(value)])
    sheet["A1"].font = Font(bold=True, color="FFFFFF")
    sheet["A1"].fill = PatternFill("solid", fgColor="236495")
    sheet["B5"].number_format = "0.00"
    sheet.column_dimensions["A"].width = 30
    sheet["C5"] = "=SUM(B1:B5)"
    wb.save(path)
    wb.close()


def report(feature_id, name, started, checks, screenshots, outputs):
    return {
        "id": feature_id, "name": name, "status": "PASS",
        "duration_ms": round((time.monotonic() - started) * 1000),
        "assertions_passed": checks, "evidence_files": screenshots, "outputs": outputs,
    }


def server(data_root):
    path = data_root / "runtime/server.json"
    wait_until(path.is_file, 35, "server startup")
    runtime = json.loads(path.read_text(encoding="utf-8-sig"))
    port, token, pid = runtime["port"], runtime["token"], runtime["pid"]
    assert type(port) is int and 0 < port < 65536
    assert type(pid) is int and pid > 0
    assert re.fullmatch("[0-9a-f]{64}", token)
    return f"http://127.0.0.1:{port}", token, pid


def request(client, origin, token, path, data=None):
    headers = {"X-Yaku-Session": token, "Origin": origin, "Referer": origin + "/"}
    response = client.fetch(origin + path, method="GET" if data is None else "POST",
                            headers=headers, data=data, max_redirects=0, timeout=12000)
    assert response.ok, f"{path}: HTTP {response.status}"
    return response.json()


def check_browser(pw, origin, token):
    screenshots = evidence / "screenshots"
    screenshots.mkdir()
    context = pw.chromium.launch_persistent_context(
        str(work / "ui-edge"), channel="msedge", headless=True,
        args=["--disable-background-networking", "--no-first-run"],
        viewport={"width": 1280, "height": 900},
    )
    try:
        page = context.pages[0]
        errors = []
        page.on("pageerror", lambda error: errors.append(str(error)))
        page.on("console", lambda message: errors.append(message.text) if message.type == "error" else None)
        page.route("**/*", lambda route: route.continue_() if route.request.url.startswith(origin + "/") else route.abort())
        response = page.goto(origin + "/?token=" + token, wait_until="networkidle")
        assert response.ok
        # app.js consumes and removes the meta element during initialization.
        session = page.evaluate("""source => new DOMParser().parseFromString(source, 'text/html')
            .querySelector('meta[name="session"]').content""", response.text())
        assert session == token and page.url == origin + "/"
        state = request(context.request, origin, session, "/api/ready")
        assert state["version"] == version.removeprefix("v") and not state["settingsNotice"]
        settings = request(context.request, origin, session, "/api/settings")
        assert settings["onboarding"] == "done" and settings["unitMode"] == "bn"
        terms = request(context.request, origin, session, "/api/glossary")["terms"]
        assert {"Source": "星雫計", "Target": "Stardew Gauge"} in terms
        assert page.locator("#source").is_visible() and page.locator("#onboarding").is_hidden()
        page.screenshot(path=screenshots / "01-start.png", animations="disabled")
        page.locator('button[data-view="4"]').click()
        term = page.locator("#terms").get_by_text("星雫計 → Stardew Gauge", exact=True)
        term.wait_for(state="visible", timeout=5000)
        term.screenshot(path=screenshots / "02-glossary.png", animations="disabled")
        units = page.locator("#units")
        units.evaluate("el => el.scrollIntoView({block: 'center'})")
        assert units.is_visible() and units.input_value() == "bn"
        assert page.locator("#ocrConfirm").is_checked()
        page.screenshot(path=screenshots / "03-settings.png", animations="disabled")
        assert not errors, errors
    finally:
        context.close()


def translate(api, kind, payload):
    path = "/api/jobs/" + kind
    job_id = api(path, {"direction": "ja_to_en", "unitMode": "oku", "style": "full", **payload})["id"]
    assert re.fullmatch("[a-f0-9]{32}", job_id)

    def completed():
        result = api("/api/jobs/" + job_id)
        if result["status"] == "running":
            return None
        assert result["status"] == "succeeded", f"{kind}: {result['status']}"
        return result

    return wait_until(completed, 110 if tier == "fast" else 540, kind + " job deadline")


def check_translations(api):
    outputs = []
    if tier == "fast":
        source = (fixtures / "text.txt").read_text(encoding="utf-8-sig").strip()
        text = translate(api, "text", {"text": source, "back_check": False})["displayText"]
        assert text == "Result。", text
        (evidence / "translation.txt").write_text(text + "\n", encoding="utf-8")
        outputs.append("translation.txt")
    csv_path = next(fixtures.glob("架空*.csv"))
    rows = list(csv.reader(csv_path.read_text(encoding="utf-8-sig").splitlines()))
    assert len(rows) == 5 and rows[0][0] == "星雫計"
    if tier == "live":
        # Keep fast-only row identifiers out of the English translation check.
        rows = [(re.sub(r"^[A-D]: ", "", label), value) for label, value in rows]
    xlsx_path = work / csv_path.with_suffix(".xlsx").name
    make_workbook(xlsx_path, rows)
    for file in ([csv_path, xlsx_path] if tier == "fast" else [xlsx_path]):
        job = translate(api, "file", {"name": file.name, "data": base64.b64encode(file.read_bytes()).decode("ascii")})
        payload = base64.b64decode(job["data"], validate=True)
        name = "translated" + file.suffix
        if file.suffix == ".csv":
            result_rows = list(csv.reader(io.StringIO(payload.decode("utf-8-sig"))))
            assert all(len(row) == 2 for row in result_rows)
            assert [row[1] for row in result_rows] == [row[1] for row in rows]
            translated = [row[0] for row in result_rows]
        else:
            assert_clean_workbook(payload)
            wb = load_workbook(io.BytesIO(payload))
            try:
                assert wb.sheetnames == ["Synthetic"]
                sheet = wb.active
                assert [sheet.cell(i, 2).value for i in range(1, 6)] == list(range(1, 6))
                assert sheet["A1"].font.bold and sheet["A1"].fill.fgColor.rgb.endswith("236495")
                assert sheet["B5"].number_format == "0.00" and sheet["C5"].value == "=SUM(B1:B5)"
                assert sheet.column_dimensions["A"].width == 30
                translated = [sheet.cell(i, 1).value for i in range(1, 6)]
            finally:
                wb.close()
        assert translated[0] == "Stardew Gauge", translated
        if tier == "fast":
            assert translated[1:] == [f"{label}: Result。" for label in "ABCD"], translated
        else:
            for value in translated[1:]:
                assert re.search(r"[a-zA-Z]", value) and not re.search(r"[\u3040-\u30ff\u3400-\u9fff]", value)
        (evidence / name).write_bytes(payload)
        outputs.append(name)
        print(name, "verified")
    return outputs


def run_host(pw, data_root, process=None):
    origin, token, pid = server(data_root)
    if process is not None:
        assert pid == process.pid
    client = pw.request.new_context()
    api = partial(request, client, origin, token)
    try:
        if process is None:
            installed, count = check_install()
            check_browser(pw, origin, token)
            print("Verified installed files:", count)
            if tier == "fast":
                return installed, count
        return check_translations(api)
    finally:
        try:
            shutdown = api("/api/shutdown", {})
            assert shutdown["ok"] is True
            wait_until(lambda: not (data_root / "runtime/server.json").exists(), 10, "server shutdown")
        finally:
            client.dispose()


def run_test_host(pw, installed):
    data = work / "translation-data"
    data.mkdir()
    shutil.copyfile(work / "data/glossary.tsv", data / "glossary.tsv")
    host = skill.parents[2] / version / "dev/tests/Start-TestHost.ps1"
    command = ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
               "-File", str(host), "-AppRoot", str(installed / "app"), "-NoBrowser"]
    process = subprocess.Popen(command, cwd=work, env={**os.environ, "YAKULINGO_V0_DATA_ROOT": str(data)},
                               creationflags=subprocess.CREATE_NO_WINDOW)
    try:
        outputs = run_host(pw, data, process)
        exit_code = process.wait(timeout=12)
        assert exit_code == 0, f"Test host exit {exit_code}"
        return outputs
    finally:
        if process.poll() is None:
            process.terminate()
            process.wait(timeout=10)


def main():
    if not __debug__ or tier not in ("fast", "live"):
        raise RuntimeError("Verification requires assertions and a valid tier")
    started = time.monotonic()
    reports = []
    with sync_playwright() as pw:
        result = run_host(pw, work / "data")
        if tier == "fast":
            installed, count = result
            reports.append(report("F-01", "MOTW, bootstrap and browser transitions", started, count + 7,
                                  ["screenshots/01-start.png", "screenshots/02-glossary.png",
                                   "screenshots/03-settings.png"], ["distribution-manifest.json"]))
            started = time.monotonic()
            outputs = run_test_host(pw, installed)
        else:
            outputs = result
        reports.append(report("F-02", "HTTP translation and file structure", started, 26 if tier == "fast" else 16,
                              ["screenshots/03-settings.png"], outputs))
    (evidence / "results.json").write_text(json.dumps(reports, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main()
