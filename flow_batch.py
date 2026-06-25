from __future__ import annotations

import argparse
import json
import re
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
import yaml
from playwright.sync_api import BrowserContext, Page, TimeoutError, sync_playwright


DEFAULT_CONFIG = Path("config.yaml")


@dataclass
class PromptItem:
    index: int
    cell: str
    text: str


def load_config(path: Path) -> dict[str, Any]:
    if not path.exists():
        raise SystemExit(f"Config file not found: {path}. Copy config.example.yaml to config.yaml first.")
    with path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def load_prompts(config: dict[str, Any]) -> list[PromptItem]:
    prompt_cfg = config.get("prompts", {})
    workbook_path = Path(config["excel_path"])
    if not workbook_path.exists():
        raise SystemExit(f"Excel file not found: {workbook_path}")

    wb = openpyxl.load_workbook(workbook_path, data_only=True)
    sheet_name = prompt_cfg.get("sheet")
    ws = wb[sheet_name] if sheet_name else wb.active

    mode = prompt_cfg.get("mode", "english_cells")
    items: list[PromptItem] = []

    if mode == "english_cells":
        start_row = int(prompt_cfg.get("start_row", 1))
        for row in ws.iter_rows(min_row=start_row):
            for cell in row:
                text = normalize_cell(cell.value)
                if is_english_prompt(text):
                    items.append(PromptItem(len(items) + 1, cell.coordinate, text))
    elif mode == "column":
        column = prompt_cfg.get("column", "A")
        start_row = int(prompt_cfg.get("start_row", 1))
        for row in range(start_row, ws.max_row + 1):
            cell = ws[f"{column}{row}"]
            text = normalize_cell(cell.value)
            if text:
                items.append(PromptItem(len(items) + 1, cell.coordinate, text))
    elif mode == "all_cells":
        rows = ws.iter_rows() if prompt_cfg.get("all_cells_order", "row") == "row" else iter_columns(ws)
        for group in rows:
            for cell in group:
                text = normalize_cell(cell.value)
                if text:
                    items.append(PromptItem(len(items) + 1, cell.coordinate, text))
    else:
        raise SystemExit("prompts.mode must be 'english_cells', 'column', or 'all_cells'.")

    if not items:
        raise SystemExit("No prompts found in the Excel file.")
    return items


def iter_columns(ws: Any):
    for col in range(1, ws.max_column + 1):
        yield [ws.cell(row=row, column=col) for row in range(1, ws.max_row + 1)]


def normalize_cell(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def is_english_prompt(text: str) -> bool:
    if not text:
        return False
    if re.search(r"[가-힣]", text):
        return False
    letters = re.findall(r"[A-Za-z]", text)
    words = re.findall(r"[A-Za-z]{2,}", text)
    return len(letters) >= 20 and len(words) >= 4


def load_state(path: Path) -> set[str]:
    if not path.exists():
        return set()
    with path.open("r", encoding="utf-8") as f:
        data = json.load(f)
    return set(data.get("completed_cells", []))


def save_state(path: Path, completed_cells: set[str]) -> None:
    path.write_text(
        json.dumps({"completed_cells": sorted(completed_cells)}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def setup_browser(config: dict[str, Any]) -> None:
    with sync_playwright() as p:
        context = launch_context(p, config)
        page = context.new_page()
        page.goto(config["flow_url"], wait_until="domcontentloaded")
        print("Browser opened. Log in to Google Flow, then press Enter here to close setup.")
        input()
        context.close()


def run_batch(config: dict[str, Any]) -> None:
    prompts = load_prompts(config)
    output_dir = Path(config["output_dir"])
    output_dir.mkdir(parents=True, exist_ok=True)

    state_path = Path(config.get("generation", {}).get("resume_state_path", ".flow-batch-state.json"))
    completed = load_state(state_path)
    pending = [item for item in prompts if item.cell not in completed]

    print(f"Loaded {len(prompts)} prompts. Pending: {len(pending)}.")
    if not pending:
        return

    with sync_playwright() as p:
        context = launch_context(p, config)
        page = context.pages[0] if context.pages else context.new_page()
        page.goto(config["flow_url"], wait_until="domcontentloaded")

        for item in pending:
            print(f"[{item.index}/{len(prompts)}] {item.cell}: generating...")
            submit_prompt(page, config, item.text)
            downloaded = wait_and_download(page, config, output_dir, item)
            completed.add(item.cell)
            save_state(state_path, completed)
            print(f"Saved: {downloaded}")
            time.sleep(float(config.get("generation", {}).get("delay_between_prompts_seconds", 2)))

        context.close()


def launch_context(playwright: Any, config: dict[str, Any]) -> BrowserContext:
    browser_cfg = config.get("browser", {})
    profile_dir = Path(browser_cfg.get("profile_dir", ".flow-browser-profile"))
    profile_dir.mkdir(parents=True, exist_ok=True)
    launch_options = {
        "headless": bool(browser_cfg.get("headless", False)),
        "slow_mo": int(browser_cfg.get("slow_mo_ms", 0)),
        "accept_downloads": True,
    }
    browser_path = browser_cfg.get("executable_path") or find_system_browser()
    if browser_path:
        launch_options["executable_path"] = browser_path

    return playwright.chromium.launch_persistent_context(str(profile_dir), **launch_options)


def find_system_browser() -> str | None:
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return candidate
    return None


def submit_prompt(page: Page, config: dict[str, Any], prompt: str) -> None:
    selectors = config.get("selectors", {})
    prompt_input = selectors.get("prompt_input")
    create_button = selectors.get("create_button")

    input_locator = page.locator(prompt_input).first() if prompt_input else find_prompt_input(page)
    input_locator.wait_for(state="visible", timeout=30_000)
    input_locator.click()
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")
    input_locator.fill(prompt)

    if create_button:
        button = page.locator(create_button).first()
        button.wait_for(state="visible", timeout=30_000)
        button.click()
        return

    click_create_button(page, config, input_locator)


def find_prompt_input(page: Page):
    candidates = [
        "textarea[placeholder*='무엇을']",
        "textarea[placeholder*='만들']",
        "[role='textbox'][aria-label*='prompt' i]",
        "[role='textbox'][aria-label*='프롬프트']",
        "textarea",
        "[contenteditable='true']",
        "input[type='text']",
        "[role='textbox']",
    ]
    for selector in candidates:
        locator = page.locator(selector).first()
        try:
            locator.wait_for(state="visible", timeout=2_000)
            return locator
        except TimeoutError:
            continue
    raise RuntimeError("Could not find the prompt input. Set selectors.prompt_input in config.yaml.")


def click_create_button(page: Page, config: dict[str, Any], input_locator: Any) -> None:
    names = config.get("fallback_text", {}).get("create_buttons", [])
    try:
        button = find_button_by_text(page, names, timeout_ms=1_000)
        button.click()
        return
    except RuntimeError:
        pass

    box = input_locator.bounding_box()
    if not box:
        raise RuntimeError("Could not read prompt input position.")

    candidates = page.locator("button").all()
    best = None
    best_score = float("inf")
    input_center_y = box["y"] + box["height"] / 2
    input_right = box["x"] + box["width"]

    for candidate in candidates:
        try:
            if not candidate.is_visible() or not candidate.is_enabled():
                continue
            button_box = candidate.bounding_box()
        except Exception:
            continue
        if not button_box:
            continue

        button_center_x = button_box["x"] + button_box["width"] / 2
        button_center_y = button_box["y"] + button_box["height"] / 2

        inside_or_near_input_y = box["y"] - 10 <= button_center_y <= box["y"] + box["height"] + 10
        near_input_right = box["x"] + box["width"] * 0.65 <= button_center_x <= input_right + 40
        if not inside_or_near_input_y or not near_input_right:
            continue

        score = abs(input_right - button_center_x) + abs(input_center_y - button_center_y)
        if score < best_score:
            best = candidate
            best_score = score

    if best:
        best.click()
        return

    # On this Flow screen, Enter in the prompt box normally triggers the same arrow button.
    page.keyboard.press("Enter")


def find_button_by_text(page: Page, names: list[str], timeout_ms: int = 2_000):
    for name in names:
        locator = page.get_by_role("button", name=re.compile(re.escape(name), re.I)).first()
        try:
            locator.wait_for(state="visible", timeout=timeout_ms)
            return locator
        except TimeoutError:
            continue
    joined = ", ".join(names)
    raise RuntimeError(f"Could not find a matching button. Tried: {joined}")


def wait_and_download(page: Page, config: dict[str, Any], output_dir: Path, item: PromptItem) -> Path:
    selectors = config.get("selectors", {})
    timeout_ms = int(float(config.get("generation", {}).get("timeout_minutes", 12)) * 60 * 1000)
    download_selector = selectors.get("download_button")

    deadline = time.monotonic() + timeout_ms / 1000
    last_error: Exception | None = None
    while time.monotonic() < deadline:
        try:
            button = page.locator(download_selector).first() if download_selector else find_button_by_text(
                page, config.get("fallback_text", {}).get("download_buttons", [])
            )
            with page.expect_download(timeout=10_000) as download_info:
                button.click()
            download = download_info.value
            target = unique_path(output_dir / output_name(item, download.suggested_filename))
            download.save_as(target)
            return target
        except Exception as exc:
            last_error = exc
            time.sleep(3)

    raise RuntimeError(
        "Generation finished too late or the download button was not found. "
        "Set selectors.download_button in config.yaml after inspecting the Flow page."
    ) from last_error


def output_name(item: PromptItem, suggested: str) -> str:
    suffix = Path(suggested).suffix or ".png"
    short_prompt = sanitize_filename(item.text[:48])
    return f"{item.index:04d}_{item.cell}_{short_prompt}{suffix}"


def sanitize_filename(value: str) -> str:
    value = re.sub(r"[<>:\"/\\|?*\x00-\x1f]", "_", value)
    value = re.sub(r"\s+", " ", value).strip()
    return value[:80] or "prompt"


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem, suffix = path.stem, path.suffix
    for i in range(2, 1000):
        candidate = path.with_name(f"{stem}_{i}{suffix}")
        if not candidate.exists():
            return candidate
    raise RuntimeError(f"Could not find a unique file name for {path}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Batch-generate Google Flow images from Excel prompts.")
    parser.add_argument("--config", default=str(DEFAULT_CONFIG), help="Path to config.yaml")
    parser.add_argument("--setup", action="store_true", help="Open a persistent browser for Google login/setup")
    args = parser.parse_args()

    config = load_config(Path(args.config))
    if args.setup:
        setup_browser(config)
    else:
        run_batch(config)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit("\nStopped by user.")
