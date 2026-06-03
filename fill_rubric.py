#!/usr/bin/env python3
"""Move the real mouse to apply imported rubric scores.

Captures positions, waits 3 seconds, then performs real clicks.
"""

from __future__ import annotations
import json
import sys
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable
import pyautogui
from pynput import keyboard, mouse

CLICK_DELAY_SECONDS = 0.2
MOVE_DURATION_SECONDS = 0.03
COUNTDOWN_SECONDS = 3.0
TOLERANCE_PX = 8.0

CAPTURE_LABELS = (
    "first row A circle center",
    "first row B circle center",
    "second row A circle center",
    "last row A circle center",
)

@dataclass(frozen=True)
class ScoreRow:
    index: int
    a_pass: bool
    b_pass: bool

@dataclass(frozen=True)
class Point:
    x: float
    y: float

@dataclass(frozen=True)
class Calibration:
    first_a: Point
    first_b: Point
    second_a: Point
    last_a: Point

@dataclass(frozen=True)
class ClickTarget:
    row_index: int
    model: str
    x: int
    y: int

class ConfigError(ValueError):pass

def parse_pass(value: Any) -> bool:
    if value is True:
        return True
    if value is False or value is None:
        return False
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value) >= 1
    text = str(value).strip().lower()
    return text in {"1", "pass", "p", "true", "yes", "y", "ok", "passed"}


def _read_json(path: Path) -> Any:
    try:
        with path.open("r", encoding="utf-8") as fh:
            return json.load(fh)
    except FileNotFoundError as exc:
        raise ConfigError(f"File not found: {path}") from exc
    except json.JSONDecodeError as exc:
        raise ConfigError(f"Invalid JSON in {path}: {exc}") from exc


def _items_from_json(obj: Any, path: Path) -> list[dict[str, Any]]:
    items = obj.get("items") if isinstance(obj, dict) else obj
    if not isinstance(items, list) or not items:
        raise ConfigError(f"{path} does not contain a non-empty items list")
    if not all(isinstance(item, dict) for item in items):
        raise ConfigError(f"{path} items must be JSON objects")
    return items


def _first_present(item: dict[str, Any], names: Iterable[str]) -> Any:
    for name in names:
        if name in item:
            return item[name]
    return None


def load_combined_rubric(path: Path) -> list[ScoreRow]:
    obj = _read_json(path)
    items = _items_from_json(obj, path)
    rows: list[ScoreRow] = []
    for pos, item in enumerate(items, start=1):
        a = _first_present(item, ("grok", "Grok", "a", "A"))
        b = _first_present(item, ("claude", "Claude", "opus", "Opus", "b", "B"))
        if a is None and b is None:
            raise ConfigError(
                f"{path} item {pos} has neither grok/claude nor A/B score fields"
            )
        rows.append(ScoreRow(index=pos, a_pass=parse_pass(a), b_pass=parse_pass(b)))
    return rows


def load_score_file(path: Path) -> dict[int, bool]:
    obj = _read_json(path)
    items = _items_from_json(obj, path)
    scores: dict[int, bool] = {}
    for pos, item in enumerate(items, start=1):
        idx = item.get("index", pos)
        try:
            idx = int(idx)
        except (TypeError, ValueError) as exc:
            raise ConfigError(f"{path} item {pos} has invalid index {idx!r}") from exc
        scores[idx] = parse_pass(item.get("score"))
    return scores


def load_pair_scores(grok_path: Path, claude_path: Path) -> list[ScoreRow]:
    grok = load_score_file(grok_path)
    claude = load_score_file(claude_path)
    if set(grok) != set(claude):
        missing_g = sorted(set(claude) - set(grok))
        missing_c = sorted(set(grok) - set(claude))
        raise ConfigError(
            "Score files have different indexes. "
            f"Missing in Grok: {missing_g}; missing in Claude: {missing_c}"
        )
    return [
        ScoreRow(index=idx, a_pass=grok[idx], b_pass=claude[idx])
        for idx in sorted(grok)
    ]


def load_excel_rubric(path: Path) -> list[ScoreRow]:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise ConfigError(
            "Missing dependency. Run: py -m pip install pyautogui pynput openpyxl"
        ) from exc

    try:
        wb = load_workbook(path, data_only=True)
    except FileNotFoundError as exc:
        raise ConfigError(f"File not found: {path}") from exc
    except Exception as exc:
        raise ConfigError(f"Could not read Excel file {path}: {exc}") from exc

    if "Difficulty Pre-Check" in wb.sheetnames:
        ws = wb["Difficulty Pre-Check"]
    else:
        ws = wb.active

    rows: list[ScoreRow] = []
    for excel_row in range(2, ws.max_row + 1):
        label = ws.cell(excel_row, 1).value
        rule_text = ws.cell(excel_row, 2).value
        grok_score = ws.cell(excel_row, 3).value
        claude_score = ws.cell(excel_row, 4).value

        if label is None and rule_text is None and grok_score is None and claude_score is None:
            continue
        if grok_score is None and claude_score is None:
            continue

        if isinstance(label, str) and label.strip().upper().startswith("C"):
            try:
                index = int(label.strip()[1:])
            except ValueError:
                index = len(rows) + 1
        else:
            index = len(rows) + 1

        rows.append(
            ScoreRow(
                index=index,
                a_pass=parse_pass(grok_score),
                b_pass=parse_pass(claude_score),
            )
        )

    if not rows:
        raise ConfigError(
            f"{path} has no score rows. Expected Pass/Fail values in columns C and D."
        )
    return rows


def load_selected_rubric(path: Path) -> list[ScoreRow]:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        return load_excel_rubric(path)
    if suffix == ".json":
        return load_combined_rubric(path)
    raise ConfigError("Please select a .json or .xlsx rubric file")


def score_summary(rows: list[ScoreRow]) -> str:
    a = sum(row.a_pass for row in rows)
    b = sum(row.b_pass for row in rows)
    return f"{len(rows)} rules; A/Grok pass clicks: {a}; B/Claude pass clicks: {b}"


def parse_calibration(points: list[Point]) -> Calibration:
    if len(points) != 4:
        raise ConfigError("Exactly four calibration points are required")
    return Calibration(points[0], points[1], points[2], points[3])


def capture_calibration() -> Calibration:

    mouse_controller = mouse.Controller()
    captured: list[Point] = []
    done = threading.Event()
    cancelled = threading.Event()

    print("")
    print("Capture mode")
    print("Move the mouse to each requested circle center and press q.")
    print("Press Esc to cancel.")
    print(f"Waiting for {CAPTURE_LABELS[0]} ...")

    def on_press(key: keyboard.Key | keyboard.KeyCode) -> bool | None:
        if key == keyboard.Key.esc:
            cancelled.set()
            done.set()
            return False
        char = getattr(key, "char", None)
        if char and char.lower() == "q":
            x, y = mouse_controller.position
            captured.append(Point(float(x), float(y)))
            print(f"  captured {len(captured)}/4: ({int(x)}, {int(y)})")
            if len(captured) >= 4:
                done.set()
                return False
            print(f"Waiting for {CAPTURE_LABELS[len(captured)]} ...")
        return None

    with keyboard.Listener(on_press=on_press) as listener:
        done.wait()
        listener.stop()

    if cancelled.is_set():
        raise ConfigError("Capture cancelled")
    return parse_calibration(captured)


def validate_calibration(
    calibration: Calibration,
    rule_count: int,
    tolerance_px: float,
) -> float:
    if rule_count < 2:
        raise ConfigError("At least two rules are required for four-point calibration")

    first_a = calibration.first_a
    first_b = calibration.first_b
    second_a = calibration.second_a
    last_a = calibration.last_a

    if abs(first_a.y - first_b.y) > tolerance_px:
        raise ConfigError(
            "First-row A and B are not horizontally aligned: "
            f"delta y={abs(first_a.y - first_b.y):.1f}px"
        )
    if abs(first_a.x - second_a.x) > tolerance_px:
        raise ConfigError(
            "First-row A and second-row A are not vertically aligned: "
            f"delta x={abs(first_a.x - second_a.x):.1f}px"
        )
    if abs(first_a.x - last_a.x) > tolerance_px:
        raise ConfigError(
            "First-row A and last-row A are not vertically aligned: "
            f"delta x={abs(first_a.x - last_a.x):.1f}px"
        )
    if last_a.y <= first_a.y:
        raise ConfigError("Last-row A must be below first-row A")

    row_step = (last_a.y - first_a.y) / (rule_count - 1)
    observed_second_step = second_a.y - first_a.y
    step_tolerance = max(tolerance_px, abs(row_step) * 0.25)
    if abs(observed_second_step - row_step) > step_tolerance:
        raise ConfigError(
            "Second-row A spacing does not match first-to-last spacing: "
            f"observed {observed_second_step:.1f}px, expected {row_step:.1f}px"
        )
    if row_step < 4:
        raise ConfigError(f"Computed row spacing is too small: {row_step:.1f}px")
    return row_step


def build_clicks(
    rows: list[ScoreRow],
    calibration: Calibration,
    tolerance_px: float,
) -> list[ClickTarget]:
    row_step = validate_calibration(calibration, len(rows), tolerance_px)
    clicks: list[ClickTarget] = []
    for pos, row in enumerate(rows):
        y = int(round(calibration.first_a.y + pos * row_step))
        if row.a_pass:
            clicks.append(
                ClickTarget(row_index=row.index, model="A", x=int(round(calibration.first_a.x)), y=y)
            )
        if row.b_pass:
            clicks.append(
                ClickTarget(row_index=row.index, model="B", x=int(round(calibration.first_b.x)), y=y)
            )
    return clicks


def preview_clicks(clicks: list[ClickTarget], delay: float) -> None:
    total = len(clicks)
    print("")
    print(f"Click preview: {total} click(s), estimated {total * delay:.1f}s")
    if not clicks:
        print("No pass scores found, so there is nothing to click.")
        return
    shown = clicks[:8]
    for click in shown:
        print(f"  row {click.row_index:>3} {click.model}: ({click.x}, {click.y})")
    if total > len(shown):
        last = clicks[-1]
        print(f"  ... {total - len(shown)} more")
        print(f"  last row {last.row_index:>3} {last.model}: ({last.x}, {last.y})")


def make_cancel_listener():
    cancel = threading.Event()

    def on_press(key: keyboard.Key | keyboard.KeyCode) -> bool | None:
        if key == keyboard.Key.esc:
            cancel.set()
            return False
        return None

    listener = keyboard.Listener(on_press=on_press)
    listener.start()
    return listener, cancel


def run_clicks(
    clicks: list[ClickTarget],
    delay: float,
    move_duration: float,
    countdown: float,
) -> None:
    

    pyautogui.FAILSAFE = True

    if countdown > 0:
        print("")
        print(f"Starting in {countdown:.1f}s. Press Esc to cancel.")
        time.sleep(countdown)

    listener, cancel = make_cancel_listener()
    try:
        for pos, click in enumerate(clicks, start=1):
            if cancel is not None and cancel.is_set():
                raise ConfigError("Replay cancelled")
            pyautogui.moveTo(click.x, click.y, duration=move_duration)
            pyautogui.click()
            print(f"clicked {pos}/{len(clicks)}: row {click.row_index} {click.model}")
            time.sleep(delay)
    finally:
        if listener is not None:
            listener.stop()


def select_rubric_path() -> Path:
    script_dir = Path(__file__).resolve().parent
    simple_candidates = [
        script_dir / "Rubric.json",
        script_dir / "Rubric.xlsx",
        Path.cwd() / "Rubric.json",
        Path.cwd() / "Rubric.xlsx",
    ]
    for candidate in simple_candidates:
        if candidate.exists():
            print(f"Using rubric file: {candidate}")
            return candidate

    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        selected = filedialog.askopenfilename(
            title="Select Rubric.json or Rubric.xlsx",
            initialdir=str(script_dir.parent),
            filetypes=(
                ("Rubric files", "*.json *.xlsx *.xlsm"),
                ("JSON files", "*.json"),
                ("Excel files", "*.xlsx *.xlsm"),
                ("All files", "*.*"),
            ),
        )
        root.destroy()
        if selected:
            return Path(selected)
    except Exception:
        pass

    typed = input("Enter path to Rubric.json or Rubric.xlsx: ").strip().strip('"')
    if not typed:
        raise ConfigError("No rubric file selected")
    return Path(typed)


def main() -> int:
    if len(sys.argv) > 1:
        print("This script does not use command-line arguments. Just run it and choose the JSON file.")

    try:
        rubric_path = select_rubric_path()
        rows = load_selected_rubric(rubric_path)
        print(score_summary(rows))

        calibration = capture_calibration()
        clicks = build_clicks(rows, calibration, TOLERANCE_PX)
        preview_clicks(clicks, CLICK_DELAY_SECONDS)

        run_clicks(clicks, CLICK_DELAY_SECONDS, MOVE_DURATION_SECONDS, COUNTDOWN_SECONDS)
        print("Done.")
        return 0
    except ConfigError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
