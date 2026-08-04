# Rubric Mouse Automation

This Python file reads the rubric scores from the selected rubric file, and clicks the A/B circles for you, ONLY YOOOOOOOOOOOOOOU

It expects the target page to start with all circles red/fail. It only clicks the circles that should become green/pass.

## Usage
Install the needed Python packages:

```powershell
pip install pyautogui pynput openpyxl
```

Start the program:

```powershell
py .\fill_rubric.py
```

1. Select a `.json`, `.xlsx`, or `.xlsm` rubric in the file picker.
2. In SF, show the first rubric row and at least two complete A/B rows.
3. Press `q`. The tool captures the screen, detects the circles, waits three seconds, and clicks the passing scores.
4. If more rows remain, scroll down while keeping at least two previous rows visible, then press `q` again.
5. Repeat until the tool reports `Done`.

Keep the browser zoom low enough for the circles to be clearly visible. Press `Esc` to cancel.
