import cv2
import numpy as np
from datetime import datetime
import platform
from pathlib import Path
import subprocess
import time

device = "/dev/video0"
vm = subprocess.check_output(["systemd-detect-virt"], text=True).strip()
usb = subprocess.check_output(["lsusb", "-d", "4c4a:4a55"], text=True).strip()
if not Path(device).exists() or not usb:
    raise RuntimeError("The USB camera is not attached to this guest")
cap = cv2.VideoCapture(device, cv2.CAP_V4L2)
if not cap.isOpened():
    raise RuntimeError(f"Cannot open {device}")
cap.set(cv2.CAP_PROP_FOURCC, cv2.VideoWriter_fourcc(*"MJPG"))
cap.set(cv2.CAP_PROP_FRAME_WIDTH, 640)
cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 480)
cap.set(cv2.CAP_PROP_FPS, 25)
title = "LR8 | live USB capture inside Debian"
cv2.namedWindow(title, cv2.WINDOW_AUTOSIZE)
cv2.moveWindow(title, 112, 80)
start = time.monotonic()
count = failures = 0
try:
    while time.monotonic() - start < 25:
        ok, frame = cap.read()
        if not ok:
            failures += 1
            continue
        count += 1
        height, width = frame.shape[:2]
        panel = np.full((637, 1030, 3), 245, dtype=np.uint8)
        lines = [
            f"{platform.node()} | VM {vm} | {platform.system()} {platform.machine()} | {device} | {cap.getBackendName()}",
            usb,
            f"Frame {count:05d} | {datetime.now().astimezone().isoformat(timespec='seconds')} | {width} x {height}",
            f"USB device in guest | Driver: {cap.get(cv2.CAP_PROP_FPS):g} fps | Read errors: {failures}",
        ]
        for idx, line in enumerate(lines):
            cv2.putText(panel, line, (25,30+31*idx), cv2.FONT_HERSHEY_SIMPLEX, .68, (22,22,22), 1, cv2.LINE_AA)
        x = (panel.shape[1] - width) // 2
        panel[145:145+height,x:x+width] = frame
        cv2.imshow(title, panel)
        if cv2.waitKey(1) & 255 == 27:
            break
finally:
    print(f"device={device} backend={cap.getBackendName()} captured={count} errors={failures} usb={usb}", flush=True)
    cap.release()
    cv2.destroyAllWindows()