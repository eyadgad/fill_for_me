from __future__ import annotations
import json
import sys
import threading
import time
from collections import deque
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

import numpy as np
import pyautogui
from openpyxl import load_workbook
from pynput import keyboard
   
CLICK_DELAY_SECONDS = 0.2
MOVE_DURATION_SECONDS = 0.03
COUNTDOWN_SECONDS = 3.0
CAPTURE_KEY = "q"
MIN_RED_VALUE = 150
MIN_RED_DOMINANCE = 40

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
class CircleCandidate:
    center: Point
    width: int
    height: int
    area: int


@dataclass(frozen=True)
class CircleGrid:
    a_centers: tuple[Point, ...]
    b_centers: tuple[Point, ...]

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


def capture_screenshot():
    done = threading.Event()
    cancelled = threading.Event()

    print("")
    print("Screenshot capture mode")
    print("Put the browser rubric in the foreground, then press q once.")
    print("Press Esc to cancel.")

    def on_press(key: keyboard.Key | keyboard.KeyCode) -> bool | None:
        if key == keyboard.Key.esc:
            cancelled.set()
            done.set()
            return False
        char = getattr(key, "char", None)
        if char and char.lower() == CAPTURE_KEY:
            done.set()
            return False
        return None

    with keyboard.Listener(on_press=on_press) as listener:
        done.wait()
        listener.stop()

    if cancelled.is_set():
        raise ConfigError("Capture cancelled")
    try:
        screenshot = pyautogui.screenshot()
    except Exception as exc:
        raise ConfigError(f"Could not capture the screen: {exc}") from exc
    print("Screenshot captured. Detecting circle centers...")
    return screenshot


def _red_mask(rgb: np.ndarray) -> np.ndarray:
    red = rgb[:, :, 0].astype(np.int16)
    green = rgb[:, :, 1].astype(np.int16)
    blue = rgb[:, :, 2].astype(np.int16)
    return (
        (red >= MIN_RED_VALUE)
        & ((red - green) >= MIN_RED_DOMINANCE)
        & ((red - blue) >= MIN_RED_DOMINANCE)
    )


def _connected_components(mask: np.ndarray) -> list[tuple[int, int, int, int, int]]:
    """Return (left, top, right, bottom, area) for each 8-connected component."""
    remaining = mask.copy()
    components: list[tuple[int, int, int, int, int]] = []
    height, width = remaining.shape

    for start_y, start_x in np.argwhere(remaining):
        y = int(start_y)
        x = int(start_x)
        if not remaining[y, x]:
            continue
        remaining[y, x] = False
        pending: deque[tuple[int, int]] = deque([(x, y)])
        left = right = x
        top = bottom = y
        area = 0

        while pending:
            current_x, current_y = pending.pop()
            area += 1
            left = min(left, current_x)
            right = max(right, current_x)
            top = min(top, current_y)
            bottom = max(bottom, current_y)

            for next_y in range(max(0, current_y - 1), min(height, current_y + 2)):
                for next_x in range(max(0, current_x - 1), min(width, current_x + 2)):
                    if remaining[next_y, next_x]:
                        remaining[next_y, next_x] = False
                        pending.append((next_x, next_y))

        components.append((left, top, right, bottom, area))
    return components


def _circle_candidates(screenshot) -> list[CircleCandidate]:
    rgb = np.asarray(screenshot.convert("RGB"))
    screen_height, screen_width = rgb.shape[:2]
    top_offset = int(round(screen_height * 0.05))
    bottom = int(round(screen_height * 0.95))
    mask = _red_mask(rgb[top_offset:bottom])

    shortest_side = min(screen_width, screen_height)
    min_size = max(4, int(round(shortest_side * 0.0035)))
    max_size = max(22, int(round(shortest_side * 0.03)))
    candidates: list[CircleCandidate] = []

    for left, top, right, component_bottom, area in _connected_components(mask):
        width = right - left + 1
        height = component_bottom - top + 1
        if not (min_size <= width <= max_size and min_size <= height <= max_size):
            continue
        aspect_ratio = width / height
        fill_ratio = area / (width * height)
        if not (0.55 <= aspect_ratio <= 1.8 and 0.12 <= fill_ratio <= 1.0):
            continue
        candidates.append(
            CircleCandidate(
                center=Point((left + right) / 2.0, top_offset + (top + component_bottom) / 2.0),
                width=width,
                height=height,
                area=area,
            )
        )
    return candidates


def _cluster_columns(
    candidates: list[CircleCandidate],
    tolerance: float,
) -> list[list[CircleCandidate]]:
    columns: list[list[CircleCandidate]] = []
    for candidate in sorted(candidates, key=lambda item: item.center.x):
        if not columns:
            columns.append([candidate])
            continue
        column_x = sum(item.center.x for item in columns[-1]) / len(columns[-1])
        if candidate.center.x - column_x <= tolerance:
            columns[-1].append(candidate)
        else:
            columns.append([candidate])
    return columns


def _match_column_rows(
    left: list[CircleCandidate],
    right: list[CircleCandidate],
    tolerance: float,
) -> list[tuple[CircleCandidate, CircleCandidate]]:
    left_sorted = sorted(left, key=lambda item: item.center.y)
    right_sorted = sorted(right, key=lambda item: item.center.y)
    matches: list[tuple[CircleCandidate, CircleCandidate]] = []
    right_pos = 0

    for left_item in left_sorted:
        while (
            right_pos < len(right_sorted)
            and right_sorted[right_pos].center.y < left_item.center.y - tolerance
        ):
            right_pos += 1
        if right_pos >= len(right_sorted):
            break
        right_item = right_sorted[right_pos]
        if abs(right_item.center.y - left_item.center.y) <= tolerance:
            matches.append((left_item, right_item))
            right_pos += 1
    return matches


def detect_circle_grid(screenshot, rule_count: int) -> CircleGrid:
    if rule_count < 2:
        raise ConfigError("At least two rubric rows are required for automatic circle detection")

    candidates = _circle_candidates(screenshot)
    if not candidates:
        raise ConfigError(
            "No red circle candidates were found. Make sure the entire rubric is visible "
            "and its A/B circles are red when q is pressed."
        )

    median_size = float(np.median([max(item.width, item.height) for item in candidates]))
    x_tolerance = max(2.5, median_size * 0.35)
    y_tolerance = max(3.0, median_size * 0.45)
    columns = [
        column
        for column in _cluster_columns(candidates, x_tolerance)
        if len(column) >= rule_count
    ]

    possible_grids: list[tuple[float, CircleGrid]] = []
    for left_index, left in enumerate(columns):
        left_x = float(np.median([item.center.x for item in left]))
        for right in columns[left_index + 1 :]:
            right_x = float(np.median([item.center.x for item in right]))
            column_gap = right_x - left_x
            if not (median_size * 0.45 <= column_gap <= median_size * 6.0):
                continue

            matches = _match_column_rows(left, right, y_tolerance)
            if len(matches) < rule_count:
                continue

            for start in range(len(matches) - rule_count + 1):
                sequence = matches[start : start + rule_count]
                row_y = np.array(
                    [
                        (left_item.center.y + right_item.center.y) / 2.0
                        for left_item, right_item in sequence
                    ],
                    dtype=float,
                )
                row_step = (row_y[-1] - row_y[0]) / (rule_count - 1)
                if row_step < max(4.0, median_size * 0.5):
                    continue
                expected_y = row_y[0] + np.arange(rule_count) * row_step
                residuals = np.abs(row_y - expected_y)
                allowed_residual = max(2.5, row_step * 0.18)
                if float(np.max(residuals)) > allowed_residual:
                    continue

                a_centers = tuple(left_item.center for left_item, _ in sequence)
                b_centers = tuple(right_item.center for _, right_item in sequence)
                alignment_error = sum(
                    abs(a.center.y - b.center.y) for a, b in sequence
                ) / rule_count
                size_error = float(
                    np.std(
                        [
                            max(item.width, item.height)
                            for pair in sequence
                            for item in pair
                        ]
                    )
                )
                score = float(np.mean(residuals)) + alignment_error + size_error * 0.25
                possible_grids.append((score, CircleGrid(a_centers, b_centers)))

    if not possible_grids:
        column_counts = sorted((len(column) for column in columns), reverse=True)
        raise ConfigError(
            f"Found {len(candidates)} red circle-like shape(s), but could not validate "
            f"a two-column grid with {rule_count} rows. Candidate column counts: "
            f"{column_counts or 'none'}. Make sure all rubric rows are visible."
        )

    possible_grids.sort(key=lambda item: item[0])
    grid = possible_grids[0][1]
    first = grid.a_centers[0]
    last = grid.a_centers[-1]
    print(
        f"Detected {rule_count} A/B rows: "
        f"A x={first.x:.1f}, B x={grid.b_centers[0].x:.1f}, "
        f"y={first.y:.1f}..{last.y:.1f}"
    )
    return grid


def build_clicks(
    rows: list[ScoreRow],
    grid: CircleGrid,
) -> list[ClickTarget]:
    if len(grid.a_centers) != len(rows) or len(grid.b_centers) != len(rows):
        raise ConfigError("Detected circle count does not match the rubric row count")

    clicks: list[ClickTarget] = []
    for pos, row in enumerate(rows):
        if row.a_pass:
            point = grid.a_centers[pos]
            clicks.append(
                ClickTarget(
                    row_index=row.index,
                    model="A",
                    x=int(round(point.x)),
                    y=int(round(point.y)),
                )
            )
        if row.b_pass:
            point = grid.b_centers[pos]
            clicks.append(
                ClickTarget(
                    row_index=row.index,
                    model="B",
                    x=int(round(point.x)),
                    y=int(round(point.y)),
                )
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
    ds_raw = input("Enter DS number (e.g., 6 or DS006): ").strip()

    if ds_raw:
        ds_digits = "".join(ch for ch in ds_raw if ch.isdigit())
        if ds_digits:
            ds_folder = f"DS{int(ds_digits):03d}"
            ds_path = script_dir / ds_folder
            ds_rubric = ds_path / "Rubric.json"
            if ds_rubric.exists():
                print(f"Using rubric file: {ds_rubric}")
                return ds_rubric
            print(
                f"{ds_folder} not found with Rubric.json under {script_dir}. "
                "Opening file browser..."
            )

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
        print(
            "This script does not use command-line arguments. "
            "Just run it and choose the rubric file."
        )

    try:
        rubric_path = select_rubric_path()
        rows = load_selected_rubric(rubric_path)
        print(score_summary(rows))

        screenshot = capture_screenshot()
        grid = detect_circle_grid(screenshot, len(rows))
        clicks = build_clicks(rows, grid)
        preview_clicks(clicks, CLICK_DELAY_SECONDS)

        run_clicks(clicks, CLICK_DELAY_SECONDS, MOVE_DURATION_SECONDS, COUNTDOWN_SECONDS)
        print("Done.")
        return 0
    except ConfigError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
