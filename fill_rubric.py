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
MIN_ACCENT_VALUE = 120
MIN_ACCENT_RANGE = 45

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
class CapturedPage:
    start_index: int
    grid: CircleGrid
    fingerprints: tuple[np.ndarray, ...]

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


def capture_screenshot(capture_number: int):
    done = threading.Event()
    cancelled = threading.Event()

    print("")
    print(f"Screenshot {capture_number}")
    if capture_number == 1:
        print("Show the first rubric row in the browser, then press q once.")
    else:
        print("Scroll down, leave at least two previous rows visible, then press q once.")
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


def _circle_color_mask(rgb: np.ndarray) -> np.ndarray:
    red = rgb[:, :, 0].astype(np.int16)
    green = rgb[:, :, 1].astype(np.int16)
    blue = rgb[:, :, 2].astype(np.int16)
    red_circle = (
        (red >= MIN_RED_VALUE)
        & ((red - green) >= MIN_RED_DOMINANCE)
        & ((red - blue) >= MIN_RED_DOMINANCE)
    )
    brightest = np.maximum(np.maximum(red, green), blue)
    darkest = np.minimum(np.minimum(red, green), blue)
    status_circle = (brightest >= MIN_ACCENT_VALUE) & (
        (brightest - darkest) >= MIN_ACCENT_RANGE
    )
    return red_circle | status_circle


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
    mask = _circle_color_mask(rgb[top_offset:bottom])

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


def detect_circle_grid(screenshot, rule_count: int | None = None) -> CircleGrid:
    if rule_count is not None and rule_count < 2:
        raise ConfigError("At least two rubric rows are required for automatic circle detection")

    minimum_rows = rule_count if rule_count is not None else 2
    candidates = _circle_candidates(screenshot)
    if not candidates:
        raise ConfigError(
            "No colored circle candidates were found. Make sure at least two rubric "
            "rows and their A/B circles are visible when q is pressed."
        )

    median_size = float(np.median([max(item.width, item.height) for item in candidates]))
    x_tolerance = max(2.5, median_size * 0.35)
    y_tolerance = max(3.0, median_size * 0.45)
    columns = [
        column
        for column in _cluster_columns(candidates, x_tolerance)
        if len(column) >= minimum_rows
    ]

    possible_grids: list[tuple[int, float, CircleGrid]] = []
    for left_index, left in enumerate(columns):
        left_x = float(np.median([item.center.x for item in left]))
        for right in columns[left_index + 1 :]:
            right_x = float(np.median([item.center.x for item in right]))
            column_gap = right_x - left_x
            if not (median_size * 0.45 <= column_gap <= median_size * 6.0):
                continue

            matches = _match_column_rows(left, right, y_tolerance)
            if len(matches) < minimum_rows:
                continue

            lengths = [rule_count] if rule_count is not None else range(len(matches), 1, -1)
            pair_found = False
            for sequence_length in lengths:
                if sequence_length is None:
                    continue
                for start in range(len(matches) - sequence_length + 1):
                    sequence = matches[start : start + sequence_length]
                    row_y = np.array(
                        [
                            (left_item.center.y + right_item.center.y) / 2.0
                            for left_item, right_item in sequence
                        ],
                        dtype=float,
                    )
                    row_step = (row_y[-1] - row_y[0]) / (sequence_length - 1)
                    if row_step < max(4.0, median_size * 0.5):
                        continue
                    expected_y = row_y[0] + np.arange(sequence_length) * row_step
                    residuals = np.abs(row_y - expected_y)
                    allowed_residual = max(2.5, row_step * 0.18)
                    if float(np.max(residuals)) > allowed_residual:
                        continue

                    a_centers = tuple(left_item.center for left_item, _ in sequence)
                    b_centers = tuple(right_item.center for _, right_item in sequence)
                    alignment_error = sum(
                        abs(a.center.y - b.center.y) for a, b in sequence
                    ) / sequence_length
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
                    possible_grids.append(
                        (-sequence_length, score, CircleGrid(a_centers, b_centers))
                    )
                    pair_found = True

                if pair_found and rule_count is None:
                    # The result ordering favors the longest valid grid, so shorter
                    # sequences from this same column pair cannot improve it.
                    break

    if not possible_grids:
        column_counts = sorted((len(column) for column in columns), reverse=True)
        expected_text = (
            f"with {rule_count} rows" if rule_count is not None else "with at least two rows"
        )
        raise ConfigError(
            f"Found {len(candidates)} colored circle-like shape(s), but could not validate "
            f"a two-column grid {expected_text}. Candidate column counts: "
            f"{column_counts or 'none'}. Make sure at least two complete rows are visible."
        )

    possible_grids.sort(key=lambda item: (item[0], item[1]))
    grid = possible_grids[0][2]
    first = grid.a_centers[0]
    last = grid.a_centers[-1]
    print(
        f"Detected {len(grid.a_centers)} visible A/B rows: "
        f"A x={first.x:.1f}, B x={grid.b_centers[0].x:.1f}, "
        f"y={first.y:.1f}..{last.y:.1f}"
    )
    return grid


def row_fingerprints(screenshot, grid: CircleGrid) -> tuple[np.ndarray, ...]:
    """Create text-only row signatures so captures can be aligned after scrolling."""
    rgb = np.asarray(screenshot.convert("RGB"))
    screen_height, screen_width = rgb.shape[:2]
    row_y = np.array(
        [(a.y + b.y) / 2.0 for a, b in zip(grid.a_centers, grid.b_centers)]
    )
    if len(row_y) > 1:
        row_step = float(np.median(np.diff(row_y)))
    else:
        row_step = 30.0
    half_height = max(5, min(18, int(round(row_step * 0.33))))

    a_x = float(np.median([point.x for point in grid.a_centers]))
    b_x = float(np.median([point.x for point in grid.b_centers]))
    x_start = int(round(b_x + max(18.0, (b_x - a_x) * 0.75)))
    x_end = int(round(screen_width * 0.90))
    if x_end - x_start < 100:
        raise ConfigError("The detected rubric text area is too narrow for page matching")

    sample_x = np.linspace(0.0, 1.0, 512)
    fingerprints: list[np.ndarray] = []
    for center_y in row_y:
        top = max(0, int(round(center_y)) - half_height)
        bottom = min(screen_height, int(round(center_y)) + half_height + 1)
        crop = rgb[top:bottom, x_start:x_end]
        gray = (
            crop[:, :, 0].astype(np.float32) * 0.299
            + crop[:, :, 1].astype(np.float32) * 0.587
            + crop[:, :, 2].astype(np.float32) * 0.114
        )
        light_pixels = gray >= 135.0
        band_features = [light_pixels.mean(axis=0)]
        band_features.extend(
            band.mean(axis=0) for band in np.array_split(light_pixels, 4, axis=0)
        )
        original_x = np.linspace(0.0, 1.0, crop.shape[1])
        fingerprints.append(
            np.stack(
                [np.interp(sample_x, original_x, feature) for feature in band_features]
            ).astype(np.float32)
        )
    return tuple(fingerprints)


def _fingerprint_distance(left: np.ndarray, right: np.ndarray) -> float:
    return float(np.mean(np.abs(left - right)))


def infer_page_start(previous: CapturedPage, fingerprints: tuple[np.ndarray, ...]) -> int:
    minimum_overlap = 2
    if len(previous.fingerprints) < minimum_overlap or len(fingerprints) < minimum_overlap:
        raise ConfigError("At least two visible rows are needed to align scrolled screenshots")

    alignments: list[tuple[float, float, int, int]] = []
    for previous_position in range(len(previous.fingerprints) - minimum_overlap + 1):
        overlap = min(
            len(previous.fingerprints) - previous_position,
            len(fingerprints),
        )
        if overlap < minimum_overlap:
            continue
        distances = [
            _fingerprint_distance(
                previous.fingerprints[previous_position + offset],
                fingerprints[offset],
            )
            for offset in range(overlap)
        ]
        mean_distance = float(np.mean(distances))
        ranking_score = mean_distance + 0.01 / overlap
        alignments.append((ranking_score, mean_distance, previous_position, overlap))

    if not alignments:
        raise ConfigError("Could not compare this screenshot with the previous one")

    alignments.sort(key=lambda item: item[0])
    _, distance, previous_position, overlap = alignments[0]
    if distance > 0.08:
        raise ConfigError(
            "Could not find matching rows from the previous screenshot. "
            "Scroll back slightly so at least two previously captured rows remain visible."
        )

    start_index = previous.start_index + previous_position
    print(
        f"Matched {overlap} overlapping row(s); "
        f"this screen starts at C{start_index + 1}."
    )
    return start_index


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


def build_page_clicks(
    rows: list[ScoreRow],
    grid: CircleGrid,
    start_index: int,
    processed_indexes: set[int],
) -> tuple[list[ClickTarget], set[int]]:
    end_index = start_index + len(grid.a_centers)
    if start_index < 0 or end_index > len(rows):
        raise ConfigError(
            f"The visible rows map to C{start_index + 1}..C{end_index}, "
            f"outside the rubric's C1..C{len(rows)} range."
        )

    clicks: list[ClickTarget] = []
    newly_processed: set[int] = set()
    for visible_position, row_index in enumerate(range(start_index, end_index)):
        if row_index in processed_indexes:
            continue
        row = rows[row_index]
        newly_processed.add(row_index)
        if row.a_pass:
            point = grid.a_centers[visible_position]
            clicks.append(
                ClickTarget(row.index, "A", int(round(point.x)), int(round(point.y)))
            )
        if row.b_pass:
            point = grid.b_centers[visible_position]
            clicks.append(
                ClickTarget(row.index, "B", int(round(point.x)), int(round(point.y)))
            )
    return clicks, newly_processed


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
    try:
        import tkinter as tk
        from tkinter import filedialog
    except ImportError as exc:
        raise ConfigError("The rubric file picker is unavailable") from exc

    root = None
    try:
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        selected = filedialog.askopenfilename(
            parent=root,
            title="Upload rubric file",
            initialdir=str(script_dir),
            filetypes=(
                ("Rubric files", "*.json *.xlsx *.xlsm"),
                ("JSON files", "*.json"),
                ("Excel files", "*.xlsx *.xlsm"),
            ),
        )
    except Exception as exc:
        raise ConfigError(f"Could not open the rubric file picker: {exc}") from exc
    finally:
        if root is not None:
            root.destroy()

    if not selected:
        raise ConfigError("No rubric file selected")
    return Path(selected)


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

        processed_indexes: set[int] = set()
        previous_page: CapturedPage | None = None
        capture_number = 1

        while len(processed_indexes) < len(rows):
            screenshot = capture_screenshot(capture_number)
            try:
                grid = detect_circle_grid(screenshot)
                fingerprints = row_fingerprints(screenshot, grid)
                start_index = (
                    0
                    if previous_page is None
                    else infer_page_start(previous_page, fingerprints)
                )
                clicks, newly_processed = build_page_clicks(
                    rows,
                    grid,
                    start_index,
                    processed_indexes,
                )
            except ConfigError as exc:
                print(f"Capture not usable: {exc}", file=sys.stderr)
                print("Adjust the rubric view and press q to capture it again.")
                continue

            end_index = start_index + len(grid.a_centers)
            print(
                f"Visible range: C{start_index + 1}..C{end_index}; "
                f"{len(newly_processed)} new row(s)."
            )
            preview_clicks(clicks, CLICK_DELAY_SECONDS)
            if clicks:
                run_clicks(
                    clicks,
                    CLICK_DELAY_SECONDS,
                    MOVE_DURATION_SECONDS,
                    COUNTDOWN_SECONDS,
                )
            else:
                print("This screen has no new pass circles to click.")

            processed_indexes.update(newly_processed)
            previous_page = CapturedPage(start_index, grid, fingerprints)
            capture_number += 1
            print(f"Progress: {len(processed_indexes)}/{len(rows)} rubric rows processed.")

        print("Done.")
        return 0
    except ConfigError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
