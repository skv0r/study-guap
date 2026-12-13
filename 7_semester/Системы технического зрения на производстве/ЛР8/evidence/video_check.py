"""LR 8: common video or optional USB camera, no preview during timing."""
import argparse
import csv
import hashlib
import json
import math
import platform
import sys
import time
from pathlib import Path

import cv2
import numpy as np


def arguments():
    p = argparse.ArgumentParser(description=__doc__)
    src = p.add_mutually_exclusive_group(required=True)
    src.add_argument("--video", type=Path)
    src.add_argument("--camera", help="Device index or /dev/videoN")
    p.add_argument("--width", type=int, default=640)
    p.add_argument("--height", type=int, default=480)
    p.add_argument("--seconds", type=float, default=60)
    p.add_argument("--rate", type=float, default=30,
                   help="File playback pacing / reference deadline for camera")
    p.add_argument("--pace", choices=["realtime", "fast"], default="realtime")
    p.add_argument("--mode", choices=["gray", "blur", "canny"], default="blur")
    p.add_argument("--kernel", type=int, default=5)
    p.add_argument("--threads", type=int, default=1)
    p.add_argument("--camera-fps", type=float, default=30)
    p.add_argument("--fourcc", default=None)
    p.add_argument("--out", type=Path, required=True)
    a = p.parse_args()
    if min(a.width, a.height, a.seconds, a.rate, a.camera_fps, a.threads) <= 0:
        p.error("Sizes, rates, threads and duration must be positive")
    if not all(map(math.isfinite, [a.seconds, a.rate, a.camera_fps])):
        p.error("Duration and rates must be finite")
    if a.kernel < 1 or a.kernel % 2 == 0:
        p.error("Kernel must be positive and odd")
    if a.fourcc is not None and len(a.fourcc) != 4:
        p.error("FOURCC must have four characters")
    if a.video and not a.video.is_file():
        p.error("Video file not found")
    if a.camera is not None and a.pace != "realtime":
        p.error("Camera timing is controlled by the camera; use realtime")
    if a.out.exists() and any(a.out.iterdir()):
        p.error("Use a new, empty output directory")
    return a


def sha256(path):
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def main():
    a = arguments()
    cv2.setNumThreads(a.threads)
    info = {"arguments": {k: str(v) if isinstance(v, Path) else v
                           for k, v in vars(a).items()},
            "python": platform.python_version(), "opencv": cv2.__version__,
            "numpy": np.__version__, "machine": platform.machine(),
            "platform": platform.platform(),
            "opencv_threads": cv2.getNumThreads(),
            "source_type": "file" if a.video else "camera"}
    if a.video:
        info["video_sha256"] = sha256(a.video)
        cap = cv2.VideoCapture(str(a.video))
    else:
        device = int(a.camera) if a.camera.isdecimal() else a.camera
        cap = cv2.VideoCapture(device)
        if a.fourcc:
            cap.set(cv2.CAP_PROP_FOURCC, cv2.VideoWriter_fourcc(*a.fourcc))
        cap.set(cv2.CAP_PROP_FRAME_WIDTH, a.width)
        cap.set(cv2.CAP_PROP_FRAME_HEIGHT, a.height)
        cap.set(cv2.CAP_PROP_FPS, a.camera_fps)
    if not cap.isOpened():
        cap.release()
        raise RuntimeError("Cannot open source")
    info["source_properties"] = {
        "backend": cap.getBackendName(),
        "width": cap.get(cv2.CAP_PROP_FRAME_WIDTH),
        "height": cap.get(cv2.CAP_PROP_FRAME_HEIGHT),
        "fps_reported": cap.get(cv2.CAP_PROP_FPS),
        "frame_count_reported": cap.get(cv2.CAP_PROP_FRAME_COUNT),
        "fourcc": int(cap.get(cv2.CAP_PROP_FOURCC))}
    rows, cycles, processes, raw_shapes = [], [], [], set()
    completed_loops = 0
    last_frame = last_processed = sample_frame = sample_processed = None
    begin = None
    interrupted, stop_reason = False, "duration"
    camera_errors = 0
    try:
        for _ in range(30):
            ok, frame = cap.read()
            if not ok:
                raise RuntimeError("Source must provide at least 30 warm-up frames")
        # Reopen after warm-up: every measured file run starts at frame zero.
        if a.video:
            cap.release()
            cap = cv2.VideoCapture(str(a.video))
            if not cap.isOpened():
                raise RuntimeError("Cannot reopen video")
        begin, cpu_begin = time.perf_counter(), time.process_time()
        try:
            while time.perf_counter() - begin < a.seconds:
                t0 = time.perf_counter()
                ok, frame = cap.read()
                if not ok and a.video:
                    # Clean EOF is a loop boundary, never a camera read error.
                    expected = info["source_properties"]["frame_count_reported"]
                    position = cap.get(cv2.CAP_PROP_POS_FRAMES)
                    if expected > 0 and position < expected - 1:
                        raise RuntimeError("Video ended before the reported frame count")
                    cap.release()
                    cap = cv2.VideoCapture(str(a.video))
                    completed_loops += 1
                    ok, frame = cap.read()
                    if not ok:
                        raise RuntimeError("Cannot read video after EOF")
                t1 = time.perf_counter()
                if not ok or frame is None:
                    camera_errors += 1
                    rows.append([len(rows), t0 - begin, 0,
                                 (t1-t0)*1000, "", "", "", "", ""])
                    if camera_errors >= 10:
                        stop_reason = "camera_read_errors"
                        break
                    continue
                raw_shapes.add((frame.shape[1], frame.shape[0]))
                resized = cv2.resize(frame, (a.width, a.height),
                                     interpolation=cv2.INTER_AREA)
                gray = cv2.cvtColor(resized, cv2.COLOR_BGR2GRAY)
                if a.mode == "gray":
                    processed = gray
                else:
                    processed = cv2.GaussianBlur(gray, (a.kernel, a.kernel), 0)
                    if a.mode == "canny":
                        processed = cv2.Canny(processed, 80, 160)
                mean_gray = float(processed.mean())
                t2 = time.perf_counter()
                cycle, process = (t2-t0)*1000, (t2-t1)*1000
                rows.append([len(rows), t0-begin, 1, (t1-t0)*1000,
                             process, cycle, a.width, a.height, mean_gray])
                cycles.append(cycle)
                processes.append(process)
                last_frame, last_processed = resized, processed
                if sample_frame is None:
                    sample_frame, sample_processed = resized.copy(), processed.copy()
                if a.video and a.pace == "realtime":
                    target = begin + len(cycles) / a.rate
                    delay = min(target, begin + a.seconds) - time.perf_counter()
                    if delay > 0:
                        time.sleep(delay)
        except KeyboardInterrupt:
            interrupted, stop_reason = True, "interrupted"
        elapsed, cpu_s = time.perf_counter()-begin, time.process_time()-cpu_begin
    finally:
        cap.release()
    if not cycles:
        raise RuntimeError("No frames were processed")
    deadline = 1000/a.rate
    info.update({"elapsed_s": elapsed, "requested_seconds": a.seconds,
                 "completed": not interrupted and stop_reason == "duration"
                              and elapsed >= a.seconds,
                 "interrupted": interrupted, "stop_reason": stop_reason,
                 "valid_frames": len(cycles), "read_errors": camera_errors,
                 "file_restarts": completed_loops,
                 "source_shapes": sorted(raw_shapes),
                 "processed_shape": [a.width, a.height],
                 "fps_effective": len(cycles)/elapsed,
                 "process_median_ms": float(np.median(processes)),
                 "process_p95_ms": float(np.percentile(processes, 95)),
                 "cycle_median_ms": float(np.median(cycles)),
                 "cycle_p95_ms": float(np.percentile(cycles, 95)),
                 "reference_deadline_ms": deadline,
                 "cycles_over_deadline_pct":
                     100*sum(x > deadline for x in cycles)/len(cycles),
                 "process_cpu_percent": 100*cpu_s/elapsed})
    try:
        import resource
        info["process_peak_rss_kib_linux"] = (
            resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
            if sys.platform.startswith("linux") else None)
    except ImportError:
        info["process_peak_rss_kib_linux"] = None
    a.out.mkdir(parents=True, exist_ok=True)
    for name, img in [("frame.png", last_frame),
                      ("processed.png", last_processed),
                      ("sample.png", sample_frame),
                      ("sample_processed.png", sample_processed)]:
        if not cv2.imwrite(str(a.out/name), img):
            raise RuntimeError("Cannot save " + name)
    with (a.out/"timings.csv").open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["index", "t_s", "ok", "read_ms", "process_ms",
                         "cycle_ms", "width", "height", "mean_gray"])
        writer.writerows(rows)
    (a.out/"summary.json").write_text(
        json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(info, ensure_ascii=False, indent=2))
    return 0 if info["completed"] else 2


if __name__ == "__main__":
    raise SystemExit(main())
