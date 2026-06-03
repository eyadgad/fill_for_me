# Rubric Mouse Automation

This Python file reads the rubric scores from the selected `Rubric.json` or `Rubric.xlsx` file, and clicks the A/B circles for you, ONLY YOOOOOOOOOOOOOOU

It expects the target page to start with all circles red/fail. It only clicks the circles that should become green/pass.

In the task portal, zoom out until you can see all rubric rows and their A/B circles clearly.

Make sure each rubric row stays on one line. The tool needs the rows to have equal spacing.

If a rubric text wraps into multiple lines, shorten or cut half of the text first. After the circles are filled, you can add the full text back.

## Usage

Install the needed Python packages:

```powershell
pip install pyautogui pynput openpyxl
```

Start the program:

```powershell
py .\fill_rubric.py
```

Choose your `Rubric.json` or `Rubric.xlsx` file when the file window opens.

After you run the command, move your mouse to each circle center and press `q`.

Press `q` in this order:

1. First row A circle
2. First row B circle
3. Second row A circle
4. Last row A circle

After the 4th `q`, LEAVE the MOUSE.
The program waits 3 SECONDS and then starts clicking.
Each click has a `0.2` second pause.

To cancel: press `Esc` to cancel while recording or clicking.
