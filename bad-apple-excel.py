import os
import subprocess
import cv2
import win32com.client as win32

path = os.path.join(os.path.expanduser("~"), "Downloads", "bad-apple.mp4")
W, H = 48, 36

xl = win32.Dispatch("Excel.Application")
xl.Visible = True
wb = xl.Workbooks.Add()
ws = wb.ActiveSheet

rng = ws.Range(ws.Cells(1, 1), ws.Cells(H, W))
rng.ColumnWidth = 1.2
rng.RowHeight = 9
rng.NumberFormat = ";;;"

scale = rng.FormatConditions.AddColorScale(2)
scale.ColorScaleCriteria(1).Type = 0
scale.ColorScaleCriteria(1).Value = 0
scale.ColorScaleCriteria(1).FormatColor.Color = 0x000000
scale.ColorScaleCriteria(2).Type = 0
scale.ColorScaleCriteria(2).Value = 255
scale.ColorScaleCriteria(2).FormatColor.Color = 0xFFFFFF

subprocess.Popen(["ffplay", "-nodisp", "-autoexit", "-loglevel", "quiet", path])

import time

cap = cv2.VideoCapture(path)
fps = cap.get(cv2.CAP_PROP_FPS) or 30
start = time.time() + 0.9
frame_no = 0
while True:
    ok, frame = cap.read()
    if not ok:
        break
    frame_no += 1
    due = start + frame_no / fps
    now = time.time()
    if now > due:
        continue
    time.sleep(due - now)
    gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
    small = cv2.resize(gray, (W, H))
    rng.Value = tuple(tuple(int(v) for v in row) for row in small)
cap.release()