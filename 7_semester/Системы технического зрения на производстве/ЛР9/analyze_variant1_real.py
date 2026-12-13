"""Variant 1: compare QR and Code 128 decoding on public real photographs."""
from __future__ import annotations

import csv
import json
import platform
import time
from collections import Counter, defaultdict
from importlib.metadata import version
from pathlib import Path

import cv2
import numpy as np
import zxingcpp


ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data" / "Dynamsoft_challenging"
IMAGE_DIR = DATA / "images"
ANNOTATIONS = DATA / "annotations_qr_code128.json"
OUT = ROOT / "results" / "real_variant1_final"
ALLOWED = {"QR", "Code128"}


def normalize_format(value: str) -> str:
    key = value.lower().replace(" ", "").replace("_", "").replace("-", "")
    return {"qrcode": "QR", "code128": "Code128"}.get(key, value)


def repair_annotation_encoding(value: str) -> str:
    """Repair UTF-8 bytes that one source annotation was decoded as Latin-1."""
    try:
        repaired = value.encode("latin-1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return value
    return repaired


def read_image(path: Path) -> np.ndarray:
    image = cv2.imdecode(np.fromfile(path, dtype=np.uint8), cv2.IMREAD_COLOR)
    if image is None:
        raise ValueError(f"Не удалось прочитать изображение: {path}")
    return image


def polygon_iou(a: list[list[float]], b: list[list[float]]) -> float:
    pa = cv2.convexHull(np.asarray(a, dtype=np.float32))
    pb = cv2.convexHull(np.asarray(b, dtype=np.float32))
    area_a = float(cv2.contourArea(pa))
    area_b = float(cv2.contourArea(pb))
    if area_a <= 0 or area_b <= 0:
        return 0.0
    intersection, _ = cv2.intersectConvexConvex(pa, pb)
    union = area_a + area_b - float(intersection)
    return float(intersection) / union if union > 0 else 0.0


def barcode_polygon(barcode) -> list[list[float]]:
    pos = barcode.position
    return [[float(pos.top_left.x), float(pos.top_left.y)],
            [float(pos.top_right.x), float(pos.top_right.y)],
            [float(pos.bottom_right.x), float(pos.bottom_right.y)],
            [float(pos.bottom_left.x), float(pos.bottom_left.y)]]


def payload_matches(target: dict, prediction: dict) -> tuple[bool, str]:
    if target["format"] != prediction["format"]:
        return False, ""
    if target["text"] == prediction["text"]:
        return True, "exact"
    # The source writes an FNC1/GS1 prefix as the literal token {GS}; ZXing
    # reports this as symbology identifier ]C1 and omits the control marker
    # from .text/.bytes. Treat the marker and the machine-readable metadata
    # together as the same payload, rather than a false text error.
    if (target["format"] == "Code128" and target["text"].startswith("{GS}")
            and target["text"][4:] == prediction["text"]
            and prediction.get("symbology_identifier") == "]C1"):
        return True, "GS1 FNC1 marker confirmed by ]C1"
    return False, ""


def annotate(image: np.ndarray, ground_truth: list[dict], predictions: list[dict],
             statuses: dict[int, str]) -> np.ndarray:
    canvas = image.copy()
    # Ground-truth polygons are yellow; decoded polygons use outcome colors.
    for item in ground_truth:
        poly = np.rint(np.asarray(item["points"], dtype=np.float32)).astype(np.int32)
        cv2.polylines(canvas, [poly], True, (0, 220, 255), 2, cv2.LINE_AA)
        x, y = poly[0]
        cv2.putText(canvas, f"GT {item['format']}", (int(x), max(18, int(y)-5)),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.48, (0, 150, 190), 1, cv2.LINE_AA)
    colors = {"correct": (40, 170, 40), "mislocalized": (0, 145, 245),
              "wrong": (0, 0, 220), "unmatched": (180, 0, 180)}
    for index, item in enumerate(predictions):
        poly = np.rint(np.asarray(item["points"], dtype=np.float32)).astype(np.int32)
        color = colors[statuses.get(index, "unmatched")]
        cv2.polylines(canvas, [poly], True, color, 3, cv2.LINE_AA)
        x, y = poly[0]
        label = f"{item['format']} {statuses.get(index, 'unmatched')}"
        cv2.putText(canvas, label[:38], (int(x), min(canvas.shape[0]-5, int(y)+18)),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.48, color, 1, cv2.LINE_AA)
    return canvas


def main() -> None:
    if OUT.exists():
        raise FileExistsError(f"Папка результата уже существует: {OUT}")
    records = json.loads(ANNOTATIONS.read_text(encoding="utf-8"))["files"]
    OUT.mkdir(parents=True)
    (OUT / "annotated").mkdir()
    rows: list[dict] = []
    predictions_rows: list[dict] = []
    by_group: dict[str, list[dict]] = defaultdict(list)
    image_times: list[float] = []
    image_counts = Counter()
    total_fp = Counter()

    for image_record in records:
        image_path = IMAGE_DIR / image_record["file"]
        image = read_image(image_path)
        gt = [{**item, "format": normalize_format(item["format"]),
               "text": repair_annotation_encoding(item["text"])}
              for item in image_record.get("barcodes", [])
              if normalize_format(item.get("format", "")) in ALLOWED]
        if not gt:
            continue

        t0 = time.perf_counter()
        decoded = zxingcpp.read_barcodes(image)
        elapsed_ms = (time.perf_counter() - t0) * 1000
        image_times.append(elapsed_ms)
        predictions = [{"format": normalize_format(str(item.format)),
                        "text": item.text,
                        "symbology_identifier": getattr(item, "symbology_identifier", ""),
                        "content_type": str(getattr(item, "content_type", "")),
                        "points": barcode_polygon(item)}
                       for item in decoded
                       if normalize_format(str(item.format)) in ALLOWED]

        unused_pred = set(range(len(predictions)))
        gt_status: dict[int, str] = {}
        gt_match: dict[int, int | None] = {}
        gt_iou: dict[int, float | None] = {}
        pred_status: dict[int, str] = {}

        # Pair exact decoded values one-to-one, preferring the strongest polygon overlap.
        exact_pairs = []
        for gi, target in enumerate(gt):
            for pi, prediction in enumerate(predictions):
                if payload_matches(target, prediction)[0]:
                    exact_pairs.append((polygon_iou(target["points"], prediction["points"]), gi, pi))
        used_gt: set[int] = set()
        for overlap, gi, pi in sorted(exact_pairs, reverse=True):
            if gi in used_gt or pi not in unused_pred:
                continue
            used_gt.add(gi)
            unused_pred.remove(pi)
            gt_status[gi] = "correct"
            gt_match[gi] = pi
            gt_iou[gi] = overlap
            pred_status[pi] = "correct" if overlap >= 0.50 else "mislocalized"

        # Non-exact local detections are errors; no nearby detector output is a refusal.
        for gi, target in enumerate(gt):
            if gi in used_gt:
                continue
            overlaps = [(polygon_iou(target["points"], predictions[pi]["points"]), pi)
                        for pi in unused_pred]
            overlaps = [(iou, pi) for iou, pi in overlaps if iou >= 0.20]
            if overlaps:
                overlap, pi = max(overlaps)
                unused_pred.remove(pi)
                gt_status[gi] = "wrong"
                gt_match[gi] = pi
                gt_iou[gi] = overlap
                pred_status[pi] = "wrong"
            else:
                gt_status[gi] = "no_read"
                gt_match[gi] = None
                gt_iou[gi] = None

        for pi in unused_pred:
            pred_status[pi] = "unmatched"
            total_fp[predictions[pi]["format"]] += 1

        for gi, target in enumerate(gt):
            status = gt_status[gi]
            matched_prediction = predictions[gt_match[gi]] if gt_match[gi] is not None else None
            row = {"image": image_record["file"], "format": target["format"],
                   "expected": target["text"], "status": status,
                   "decoded": matched_prediction["text"] if matched_prediction else "",
                   "match_basis": payload_matches(target, matched_prediction)[1] if matched_prediction else "",
                   "polygon_iou": gt_iou[gi],
                   "box_status": ("localized" if status == "correct" and gt_iou[gi] >= 0.50
                                  else "mislocalized" if status == "correct"
                                  else "not_localized"),
                   "image_decode_ms": elapsed_ms}
            rows.append(row)
            by_group[target["format"]].append(row)
            image_counts[target["format"]] += 1

        for pi, prediction in enumerate(predictions):
            predictions_rows.append({"image": image_record["file"],
                                     "format": prediction["format"],
                                     "decoded": prediction["text"],
                                     "status": pred_status.get(pi, "unmatched"),
                                     "polygon": json.dumps(prediction["points"]),
                                     "image_decode_ms": elapsed_ms})

        overlay = annotate(image, gt, predictions, pred_status)
        name = Path(image_record["file"]).stem + ".png"
        ok, encoded = cv2.imencode(".png", overlay)
        if not ok:
            raise RuntimeError(f"Не удалось сохранить аннотированный кадр {name}")
        encoded.tofile(OUT / "annotated" / name)

    group_summary = {}
    for group, items in sorted(by_group.items()):
        n = len(items)
        correct = sum(x["status"] == "correct" for x in items)
        wrong = sum(x["status"] == "wrong" for x in items)
        no_read = sum(x["status"] == "no_read" for x in items)
        overlaps = [x["polygon_iou"] for x in items
                    if x["status"] == "correct" and x["polygon_iou"] is not None]
        localized = sum(x["box_status"] == "localized" for x in items)
        mislocalized = sum(x["box_status"] == "mislocalized" for x in items)
        group_summary[group] = {
            "annotated_codes": n, "correct": correct,
            "correct_rate": correct / n if n else None,
            "wrong": wrong, "no_read": no_read,
            "false_positive_decodes": total_fp[group],
            "correct_and_localized_iou_ge_0_50": localized,
            "correct_but_mislocalized_iou_lt_0_50": mislocalized,
            "correct_box_iou_median": float(np.median(overlaps)) if overlaps else None,
            "correct_box_iou_mean": float(np.mean(overlaps)) if overlaps else None,
        }

    with (OUT / "results.csv").open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=list(rows[0]))
        writer.writeheader(); writer.writerows(rows)
    with (OUT / "predictions.csv").open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=list(predictions_rows[0]))
        writer.writeheader(); writer.writerows(predictions_rows)

    summary = {
        "source": "Dynamsoft datasets-from-dynamsoft/challenging-images",
        "images": len(image_times), "decoded_code_instances": len(rows),
        "groups": group_summary,
        "image_macro_accuracy": {
            group: float(np.mean([
                sum(r["status"] == "correct" for r in items) / len(items)
                for items in {
                    image: [r for r in by_group[group] if r["image"] == image]
                    for image in {r["image"] for r in by_group[group]}
                }.values()
            ]))
            for group in sorted(by_group)
        },
        "image_decode_ms_median": float(np.median(image_times)),
        "image_decode_ms_p95": float(np.percentile(image_times, 95)),
        "opencv": cv2.__version__, "zxing_cpp": version("zxing-cpp"),
        "python": platform.python_version(),
        "matching": "exact payload and symbology; the dataset token {GS} is accepted only when ZXing reports GS1 symbology identifier ]C1; polygon IoU is a separate localization check; IoU >= 0.20 spatially associates a non-exact local detection with an erroneous reading",
        "limitations": ["real photos are from a public mixed-domain collection, not this student's conveyor",
                        "QR instances are concentrated in a few multi-code images; instances are not all independent",
                        "only QR and Code 128 instances are scored; this subset is not a negative-only benchmark"],
    }
    (OUT / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
