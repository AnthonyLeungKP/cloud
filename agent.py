"""Employment Hero Payroll Tax report-pack downloader — cloud edition.

Differences from the local PC version:
  - Uses Playwright bundled Chromium (no Edge dependency; works on GitHub Actions Linux).
  - Reads credentials from environment variables only (no .env / no 1Password share).
  - Generates fresh TOTP codes from EH_TOTP_SECRET (no single-use code fallback).
  - Saves files to a temp dir, then uploads each zip + extracted contents to SharePoint
    via Microsoft Graph (no OneDrive sync dependency).

Required environment variables:
  EH_USERNAME            EH login email
  EH_PASSWORD            EH login password
  EH_TOTP_SECRET         base32 TOTP secret (for 2FA)
  GRAPH_TENANT_ID        usually 'common'
  GRAPH_CLIENT_ID        Azure CLI public client id by default
  GRAPH_REFRESH_TOKEN    long-lived refresh token from setup_auth.py
  GRAPH_SITE_ID          SharePoint site id (from setup_auth.py)
  GRAPH_DRIVE_ID         SharePoint drive id (from setup_auth.py)

Usage:
  python agent.py                           # all entities
  python agent.py --entity "KDA Partnership"
  python agent.py --debug                   # save screenshots
"""
import argparse
import json
import os
import re
import sys
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path

import pyotp
from playwright.sync_api import sync_playwright, Page, BrowserContext, TimeoutError as PWTimeout

from sharepoint import GraphClient

HERE = Path(__file__).parent
CONFIG_PATH = HERE / "config.json"
DEBUG_DIR = HERE / "debug_screenshots"


def log(msg: str):
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


def load_config() -> dict:
    return json.loads(CONFIG_PATH.read_text(encoding="utf-8-sig"))


def screenshot(page: Page, name: str, debug: bool):
    if not debug:
        return
    DEBUG_DIR.mkdir(exist_ok=True)
    ts = datetime.now().strftime("%H%M%S")
    path = DEBUG_DIR / f"{ts}_{name}.png"
    try:
        page.screenshot(path=str(path), full_page=True)
        log(f"  [debug] saved {path.name}")
    except Exception as e:
        log(f"  [debug] screenshot failed: {e}")


def require_env(*names) -> dict:
    missing = [n for n in names if not os.environ.get(n)]
    if missing:
        log(f"[ERR] Missing required env vars: {', '.join(missing)}")
        sys.exit(2)
    return {n: os.environ[n] for n in names}


def login(page: Page, eh_url: str, username: str, password: str, totp_secret: str, debug: bool):
    log(f"Navigating to {eh_url}")
    page.goto(eh_url, wait_until="domcontentloaded")
    page.wait_for_load_state("networkidle")
    screenshot(page, "01_landing", debug)

    # Detect already-logged-in
    if "dashboard" in page.url.lower() or "businesses" in page.url.lower():
        log("Already logged in (session reused).")
        return

    # Detect 'username remembered' (welcome-back page, password only)
    already_on_password_page = False
    try:
        if page.locator('input[type="password"]').first.is_visible(timeout=1500):
            already_on_password_page = True
            log("Username pre-filled (session-remembered); jumping to password step")
    except Exception:
        pass

    username_field = None
    if not already_on_password_page:
        log("Filling username")
        for selector in [
            'input[name="Email"]',
            'input[type="email"]',
            'input[name="username"]',
            'input[autocomplete="username"]',
            'input[placeholder*="email" i]',
        ]:
            try:
                loc = page.locator(selector).first
                if loc.is_visible(timeout=2000):
                    username_field = loc
                    break
            except Exception:
                continue
        if username_field is None:
            screenshot(page, "01b_no_username_field", True)
            raise RuntimeError("Could not find username field on login page")
        username_field.fill(username)

    # Find password field (may need to click Next first)
    password_field = None
    for selector in ['input[type="password"]', 'input[name="Password"]', 'input[name="password"]']:
        try:
            loc = page.locator(selector).first
            if loc.is_visible(timeout=1000):
                password_field = loc
                break
        except Exception:
            continue

    if password_field is None and not already_on_password_page:
        # Click Next/arrow button or press Enter
        clicked = False
        for label in ["Next", "Continue", "Submit", "Sign in", "Log in"]:
            try:
                btn = page.get_by_role("button", name=re.compile(label, re.I))
                if btn.count() > 0 and btn.first.is_visible(timeout=800):
                    btn.first.click()
                    clicked = True
                    break
            except Exception:
                continue
        if not clicked:
            for selector in ['button[type="submit"]', 'button[aria-label*="next" i]', 'form button']:
                try:
                    loc = page.locator(selector).first
                    if loc.is_visible(timeout=600):
                        loc.click()
                        clicked = True
                        break
                except Exception:
                    continue
        if not clicked and username_field is not None:
            username_field.press("Enter")
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(1500)
        for selector in ['input[type="password"]', 'input[name="Password"]', 'input[name="password"]']:
            try:
                loc = page.locator(selector).first
                if loc.is_visible(timeout=5000):
                    password_field = loc
                    break
            except Exception:
                continue

    if password_field is None:
        screenshot(page, "02_no_password_field", True)
        raise RuntimeError("Could not find password field after submitting username")

    log("Filling password")
    password_field.fill(password)
    screenshot(page, "02_password_filled", debug)

    submitted = False
    for label in ["Sign in", "Log in", "Login", "Submit", "Continue"]:
        try:
            btn = page.get_by_role("button", name=re.compile(f"^{label}$", re.I))
            if btn.count() > 0 and btn.first.is_visible(timeout=1000):
                btn.first.click()
                submitted = True
                break
        except Exception:
            continue
    if not submitted:
        password_field.press("Enter")
    page.wait_for_load_state("networkidle")
    screenshot(page, "03_after_login", debug)

    # TOTP step
    try:
        page.wait_for_selector('input[autocomplete="one-time-code"], input[name="Code"]', timeout=5000)
        log("TOTP prompt detected")
        code = pyotp.TOTP(totp_secret).now()
        log(f"  generated code: {code}")

        code_field = page.locator('input[autocomplete="one-time-code"], input[name="Code"]').first
        code_field.click()
        # Knockout binding needs explicit input/change events
        code_field.evaluate(
            "(el, v) => { el.value = v; el.dispatchEvent(new Event('input', {bubbles:true})); el.dispatchEvent(new Event('change', {bubbles:true})); }",
            code,
        )
        screenshot(page, "04_totp_filled", debug)

        # Tick Remember Browser
        try:
            remember = page.locator('input[name="RememberBrowser"]')
            if remember.count() > 0:
                label = page.locator('label[for="RememberBrowser"]').first
                if label.is_visible(timeout=500):
                    label.click()
                else:
                    remember.first.check()
                log("  ticked Remember Browser")
        except Exception:
            pass

        # Submit
        verify_btn = page.locator('button[type="submit"]:has-text("Verify")').first
        if verify_btn.is_visible(timeout=2000):
            verify_btn.click()
        else:
            page.evaluate("() => { const f = document.querySelector('form'); if (f) f.submit(); }")

        try:
            page.locator('input[autocomplete="one-time-code"], input[name="Code"]').first.wait_for(
                state="detached", timeout=20000
            )
            log(f"  TOTP passed. URL: {page.url}")
        except PWTimeout:
            screenshot(page, "04b_totp_failed", True)
            raise RuntimeError("TOTP verification did not advance")
        page.wait_for_load_state("networkidle")
    except PWTimeout:
        log("No TOTP prompt (session may already be trusted)")

    screenshot(page, "05_post_login", debug)
    log(f"Login complete. URL: {page.url}")


def switch_to_business(page: Page, entity_name: str, debug: bool):
    log(f"Switching to business: {entity_name}")
    page.goto("https://employmenthero.yourpayroll.com.au/Dashboard", wait_until="domcontentloaded")
    page.wait_for_load_state("networkidle")

    try:
        search = page.locator('input[type="search"], input[placeholder*="search" i]').first
        if search.is_visible(timeout=3000):
            search.fill(entity_name)
            page.wait_for_timeout(800)
    except Exception:
        pass
    screenshot(page, f"10_business_picker_{entity_name}", debug)

    link = page.locator(f'a:visible:text-is("{entity_name}")').first
    try:
        link.wait_for(state="visible", timeout=8000)
    except PWTimeout:
        link = page.locator(f'a:visible:has-text("{entity_name}")').first
        link.wait_for(state="visible", timeout=5000)
    link.click()
    page.wait_for_load_state("networkidle")
    screenshot(page, f"11_inside_{entity_name}", debug)
    log(f"Inside business: {entity_name} (URL: {page.url})")


def verify_inside_correct_business(page: Page, expected_name: str) -> bool:
    try:
        nav_with_name = page.locator('nav, ol, ul').filter(has_text=expected_name).first
        return nav_with_name.count() > 0
    except Exception:
        return False


def goto_report_packs(page: Page, debug: bool):
    log("Navigating to Reports > Report Packs")
    m = re.match(r"(https://[^/]+/Business/\d+)", page.url)
    if m:
        page.goto(f"{m.group(1)}/ReportPacks", wait_until="domcontentloaded")
        page.wait_for_load_state("networkidle")
    else:
        for label in ["Reports", "Reporting"]:
            try:
                link = page.get_by_role("link", name=re.compile(f"^{label}$", re.I)).first
                if link.is_visible(timeout=2000):
                    link.click()
                    page.wait_for_load_state("networkidle")
                    break
            except Exception:
                continue
        for label in ["Report Packs", "Report Pack"]:
            try:
                link = page.get_by_role("link", name=re.compile(label, re.I)).first
                if link.is_visible(timeout=2000):
                    link.click()
                    page.wait_for_load_state("networkidle")
                    break
            except Exception:
                continue
    screenshot(page, "21_report_packs_page", debug)


def download_pack(
    page: Page,
    pack_name_match: str,
    save_zip_path: Path,
    current_month_preference: str,
    debug: bool,
):
    log(f"Looking for report pack(s) containing: '{pack_name_match}'")
    page.wait_for_selector('text=/Download now/i', timeout=20000)
    screenshot(page, "30_pack_list_loaded", debug)

    pack_links = page.locator(f'a:visible:has-text("{pack_name_match}")').all()
    candidates = []
    for link in pack_links:
        try:
            text = link.inner_text().strip()
            if pack_name_match.lower() in text.lower():
                candidates.append((text, link))
        except Exception:
            continue
    log(f"  Visible matches ({len(candidates)}): {[c[0] for c in candidates]}")

    if not candidates:
        raise RuntimeError(f"No report pack matching '{pack_name_match}' found")

    chosen_text, chosen_link = candidates[0]
    if len(candidates) > 1:
        pref = current_month_preference.lower()
        cm = [c for c in candidates if pref in c[0].lower()]
        if cm:
            chosen_text, chosen_link = cm[0]
            log(f"  Multiple matches; chose one with '{current_month_preference}': '{chosen_text}'")
        else:
            log(f"  Multiple matches; no '{current_month_preference}' tag found; using first: '{chosen_text}'")
    else:
        log(f"  Single match: '{chosen_text}'")
    screenshot(page, "31_pack_chosen", debug)

    download_btn = chosen_link.locator(
        'xpath=ancestor::*[self::tr or self::li or self::div][1]'
    ).get_by_role("button", name=re.compile(r"download now", re.I)).first
    if not download_btn.is_visible(timeout=2000):
        safe_text = chosen_text.replace('"', '\\"')
        download_btn = page.locator(
            f'xpath=//*[normalize-space(.)="{safe_text}"]'
            f'/ancestor-or-self::*//button[contains(translate(., "ABCDEFGHIJKLMNOPQRSTUVWXYZ", "abcdefghijklmnopqrstuvwxyz"), "download now")]'
        ).first
        download_btn.wait_for(state="visible", timeout=5000)

    log(f"  Clicking 'Download now' for: {chosen_text}")
    save_zip_path.parent.mkdir(parents=True, exist_ok=True)
    with page.expect_download(timeout=180000) as dl_info:
        download_btn.click()
    dl_info.value.save_as(str(save_zip_path))
    log(f"  Saved -> {save_zip_path.name}")


def upload_zip_and_extracted(
    graph: GraphClient,
    site_id: str,
    drive_id: str,
    sharepoint_dir: str,
    zip_path: Path,
    short_code: str,
):
    """Upload the zip + each extracted file into SharePoint under <sharepoint_dir>/<short_code>/.
    The zip itself sits at <sharepoint_dir>/<short_code>.zip.
    """
    # Ensure the parent dir exists, then the per-entity subfolder
    graph.ensure_folder(site_id, drive_id, sharepoint_dir)
    graph.ensure_folder(site_id, drive_id, f"{sharepoint_dir}/{short_code}")

    # Upload zip
    graph.upload_file(site_id, drive_id, f"{sharepoint_dir}/{short_code}.zip", zip_path)
    log(f"  Uploaded {short_code}.zip")

    # Extract + upload each member
    with zipfile.ZipFile(zip_path) as zf:
        for name in zf.namelist():
            with tempfile.NamedTemporaryFile(delete=False, suffix=Path(name).suffix) as tmp:
                tmp.write(zf.read(name))
                tmp_path = Path(tmp.name)
            try:
                graph.upload_file(
                    site_id, drive_id,
                    f"{sharepoint_dir}/{short_code}/{name}",
                    tmp_path,
                )
                log(f"    uploaded {short_code}/{name}")
            finally:
                tmp_path.unlink(missing_ok=True)


def run_for_entity(
    page: Page,
    ctx: BrowserContext,
    cfg: dict,
    entity: dict,
    tmp_root: Path,
    graph: GraphClient,
    site_id: str,
    drive_id: str,
    sharepoint_dir: str,
    debug: bool,
):
    short_code = entity["folder"]
    save_zip = tmp_root / f"{short_code}.zip"

    switch_to_business(page, entity["name"], debug)
    if not verify_inside_correct_business(page, entity["name"]):
        screenshot(page, f"ERR_wrong_business_{short_code}", True)
        raise RuntimeError(f"Breadcrumb doesn't confirm we entered '{entity['name']}'")
    goto_report_packs(page, debug)
    download_pack(
        page,
        cfg["report_pack_match"],
        save_zip,
        cfg.get("current_month_preference", "(current month)"),
        debug,
    )
    upload_zip_and_extracted(graph, site_id, drive_id, sharepoint_dir, save_zip, short_code)
    save_zip.unlink(missing_ok=True)  # cleanup local zip after upload
    return f"sharepoint:{sharepoint_dir}/{short_code}.zip"


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--entity", help="Run only this entity name")
    parser.add_argument("--debug", action="store_true", help="Save screenshots")
    parser.add_argument("--headed", action="store_true", help="Run with visible browser")
    args = parser.parse_args()

    env = require_env(
        "EH_USERNAME", "EH_PASSWORD", "EH_TOTP_SECRET",
        "GRAPH_TENANT_ID", "GRAPH_CLIENT_ID", "GRAPH_REFRESH_TOKEN",
        "GRAPH_SITE_ID", "GRAPH_DRIVE_ID",
    )
    cfg = load_config()

    entities = cfg["entities"]
    if args.entity:
        entities = [e for e in entities if e["name"].lower() == args.entity.lower()]
        if not entities:
            log(f"[ERR] Entity not found: {args.entity}")
            sys.exit(3)

    month = datetime.now().strftime("%Y-%m")
    sharepoint_dir = f"{cfg['sharepoint_base_path']}/{month}"
    log(f"SharePoint target: drive {env['GRAPH_DRIVE_ID']}, path '{sharepoint_dir}/'")

    graph = GraphClient(
        tenant_id=env["GRAPH_TENANT_ID"],
        client_id=env["GRAPH_CLIENT_ID"],
        refresh_token=env["GRAPH_REFRESH_TOKEN"],
    )

    with tempfile.TemporaryDirectory() as tmp_root_str:
        tmp_root = Path(tmp_root_str)
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=not args.headed)
            ctx = browser.new_context(accept_downloads=True)
            page = ctx.new_page()
            try:
                login(page, cfg["eh_url"], env["EH_USERNAME"], env["EH_PASSWORD"], env["EH_TOTP_SECRET"], args.debug)
            except Exception as e:
                log(f"[ERR] Login failed: {e}")
                screenshot(page, "ERR_login", True)
                raise

            successes, failures = [], []
            for i, entity in enumerate(entities, 1):
                log(f"\n[{i}/{len(entities)}] {entity['name']} -> {entity['folder']}")
                try:
                    out = run_for_entity(
                        page, ctx, cfg, entity,
                        tmp_root, graph,
                        env["GRAPH_SITE_ID"], env["GRAPH_DRIVE_ID"],
                        sharepoint_dir, args.debug,
                    )
                    successes.append((entity["name"], out))
                except Exception as e:
                    log(f"[ERR] {entity['name']}: {e}")
                    screenshot(page, f"ERR_{entity['folder']}", True)
                    failures.append((entity["name"], str(e)))
            try:
                browser.close()
            except Exception:
                pass

    print("\n=== SUMMARY ===")
    for name, path in successes:
        print(f"  OK    {name}  ->  {path}")
    for name, err in failures:
        print(f"  FAIL  {name}  ->  {err}")
    print(f"\nTotal: {len(successes)} OK, {len(failures)} FAIL")
    sys.exit(0 if not failures else 1)


if __name__ == "__main__":
    main()
