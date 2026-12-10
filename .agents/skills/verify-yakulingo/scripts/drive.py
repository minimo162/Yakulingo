"""Drive the distributed app through its browser and loopback HTTP interfaces."""
import csv
import hashlib
import html
import io
import json
import re
import shutil
import sys
import time
from pathlib import Path
from urllib.parse import quote, unquote, urlsplit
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


def check_install(runtime):
    dist = work / "配布 テスト (1)" / "ECM資料英訳ツール" / version
    manifest = dist / "manifest.json"
    local = Path(runtime["root"]).parent.resolve()
    assert local.parent == work.resolve() / "install" / "versions"
    assert local.name.lower() == f"{version}-{sha(manifest)[:8]}".lower()
    entries = json.loads(manifest.read_text(encoding="utf-8-sig"))["files"]
    assert entries
    for entry in entries:
        relative = Path(entry["path"])
        assert not relative.is_absolute() and ".." not in relative.parts
        copied = local / relative
        assert copied.stat().st_size == entry["size"]
        assert sha(copied) == entry["sha256"].lower(), relative
    shutil.copyfile(manifest, evidence / "distribution-manifest.json")
    return len(entries)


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


def main():
    started = time.monotonic()
    runtime = json.loads((work / "data/runtime/server.json").read_text(encoding="utf-8-sig"))
    entries = check_install(runtime)
    origin = runtime["url"].rstrip("/")
    address = urlsplit(origin)
    assert address.scheme == "http" and address.hostname == "127.0.0.1" and address.port == runtime["port"]
    screenshots = evidence / "screenshots"
    screenshots.mkdir()
    reports = []

    with sync_playwright() as pw:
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
            page.goto(origin + "/", wait_until="networkidle")
            session = page.locator('meta[name="yaku-session"]').get_attribute("content")
            assert session and not session.startswith("__YAKU_")
            headers = {"X-Yaku-Session": session, "Origin": origin, "Referer": origin + "/"}

            def request(path, method="GET", data=None, more=None):
                hdr = headers | (more or {})
                response = context.request.fetch(origin + path, method=method, data=data,
                                                 headers=hdr, timeout=12000, max_redirects=0)
                assert response.ok, f"{method} {path.split('?')[0]}: HTTP {response.status} {response.text()[:400]}"
                return response

            def ready():
                state = request("/api/ready-state").json()
                assert state["mode"] not in {"login", "error"}, "Copilot readiness failed"
                return state if state["canTranslate"] else None

            state = wait_until(ready, 80 if tier == "live" else 15, "translation readiness")
            assert (state["mode"] == "mock") == (tier == "fast")
            page.screenshot(path=screenshots / "01-start.png", animations="disabled")
            page.locator("#glossary-details > summary").click()
            page.get_by_text("Stardew Gauge", exact=True).first.wait_for(state="visible", timeout=5000)
            page.screenshot(path=screenshots / "02-glossary.png", animations="disabled")
            page.locator("#settings-details > summary").click()
            page.locator("#settings-panel .settings-advanced > summary").click()
            setting = page.locator('#settings-panel input[type="checkbox"][name="use_bundled_glossary"]')
            assert setting.is_visible() and setting.is_checked()
            assert page.locator('#settings-panel input[type="number"][name="max_retries"]').input_value() == "1"
            page.screenshot(path=screenshots / "03-settings.png", animations="disabled")
            assert not errors, errors
            if tier == "fast":
                reports.append(report("F-01", "MOTW, bootstrap and browser transitions", started, entries + 7,
                                      ["screenshots/" + p.name for p in sorted(screenshots.glob("*.png"))],
                                      ["distribution-manifest.json"]))
            print("Distribution, isolated installation, glossary and settings checked")
            started = time.monotonic()

            def translate(path, payload):
                start = request(path, "POST", payload).text()
                job = re.search(r"data-yaku-job-id=['\"]([a-f0-9]{32})", start)
                assert job, "No job ID"
                job_id = job[1]
                last_mode = ""

                def completed():
                    nonlocal last_mode
                    state = request("/api/jobs/" + job_id).json()
                    if state["mode"] != last_mode:
                        print(f"{path} mode={state['mode']}")
                        last_mode = state["mode"]
                    if state["mode"] == "done":
                        return state
                    assert state["mode"] in {"queued", "opening", "extracting", "translating", "writing", "validating", "publishing", "working"}, f"job state: {state['mode']} {state.get('detail')}"
                    return None

                return job_id, wait_until(completed, 110 if tier == "fast" else 540, "translation job deadline")

            outputs = []
            if tier == "fast":
                source = (fixtures / "text.txt").read_text(encoding="utf-8-sig").strip()
                _, text_job = translate("/api/translate-text", {"input_text": source, "direction": "to_en"})
                result = html.unescape(re.sub(r"<[^>]+>", "", text_job["html"]))
                assert "[EN] " + source in result, result
                (evidence / "translation.txt").write_text("[EN] " + source + "\n", encoding="utf-8")
                outputs.append("translation.txt")

            csv_path = next(fixtures.glob("架空*.csv"))
            rows = list(csv.reader(csv_path.read_text(encoding="utf-8-sig").splitlines()))
            xlsx_path = work / csv_path.with_suffix(".xlsx").name
            make_workbook(xlsx_path, rows)
            for file in ([csv_path, xlsx_path] if tier == "fast" else [xlsx_path]):
                upload = request("/api/upload", "POST", file.read_bytes(), {
                    "Content-Type": "application/octet-stream", "X-Yaku-File-Name": quote(file.name),
                }).json()
                assert upload["file_name"] == file.name
                info = request("/api/file-info", "POST", {"file_handle": upload["file_handle"]}).json()
                assert info["FileHandle"] == upload["file_handle"]
                job_id, _ = translate("/api/translate-file", {
                    "file_handle": upload["file_handle"], "direction": "to_en",
                })
                name = "translated" + file.suffix
                output = evidence / name
                payload = request("/api/download?job_id=" + job_id).body()
                if file.suffix == ".xlsx":
                    assert_clean_workbook(payload)
                output.write_bytes(payload)
                if file.suffix == ".csv":
                    result_rows = list(csv.reader(io.StringIO(output.read_text(encoding="utf-8-sig"))))
                    assert [row[1] for row in result_rows] == [row[1] for row in rows]
                    translated = [row[0] for row in result_rows]
                else:
                    wb = load_workbook(output)
                    assert wb.sheetnames == ["Synthetic"]
                    sheet = wb.active
                    assert [sheet.cell(i, 2).value for i in range(1, 6)] == list(range(1, 6))
                    assert sheet["A1"].font.bold and sheet["A1"].fill.fgColor.rgb.endswith("236495")
                    assert sheet["B5"].number_format == "0.00" and sheet["C5"].value == "=SUM(B1:B5)"
                    assert sheet.column_dimensions["A"].width == 30
                    translated = [sheet.cell(i, 1).value for i in range(1, 6)]
                    wb.close()
                assert translated[0] == "Stardew Gauge", translated
                for value in translated[1:]:
                    if tier == "fast":
                        assert re.fullmatch(r"\[EN\] Mock translation \d+", value), translated
                    else:
                        assert re.search(r"[a-zA-Z]", value) and not re.search(r"[\u3040-\u30ff\u3400-\u9fff]", value)
                outputs.append(name)
            reports.append(report("F-02", "HTTP translation and file structure", started, 26 if tier == "fast" else 16,
                                  ["screenshots/03-settings.png"], outputs))
            assert not errors, errors
            page.once("dialog", lambda dialog: dialog.accept())
            with page.expect_response(lambda response: response.url == origin + "/shutdown") as shutdown:
                page.get_by_role("button", name="終了", exact=True).click()
            assert shutdown.value.ok
        finally:
            try:
                if "session" in locals() and session:
                    context.request.post(origin + "/shutdown", headers=headers, data={}, timeout=3000)
            except Exception:
                # The normal exit button already stops the listener.
                pass
            context.close()

    (evidence / "results.json").write_text(json.dumps(reports, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main()
