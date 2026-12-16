#!/usr/bin/env python3
"""
Автономный OCR-модуль для сканированных PDF-перечней прямых продаж bankrot.gov.by.
Использует RapidOCR detector + PP-OCRv5 eslav ONNX recognizer (кириллица).
При первом запуске автоматически скачивает веса модели (~8 МБ) в папку ocr_model/.
"""

import gc
import math
import os
import re
import time
import urllib.request

import cv2
import numpy as np
import onnxruntime as ort
import pymupdf
from rapidocr_onnxruntime import RapidOCR

from parse_direct_sales import classify, clean_str, is_junk_name

MODEL_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ocr_model")
REC_ONNX = os.path.join(MODEL_DIR, "rec.onnx")
DICT_TXT = os.path.join(MODEL_DIR, "dict.txt")
HF_BASE = "https://huggingface.co/monkt/paddleocr-onnx/resolve/main/languages/eslav"

UNIT_OCR_FIX = {
    "wt": "шт", "шt": "шт", "wт": "шт", "uт": "шт", "ит": "шт", "шт.": "шт",
    "ш": "шт", "ki": "кг", "kr": "кг", "xr": "кг", "kг": "кг", "кr": "кг",
    "ar": "л", "yп": "уп", "yn": "уп", "пap": "пар", "nap": "пар",
    "к-т": "к-т", "компл": "компл", "компл.": "компл", "м": "м", "м2": "м²", "м3": "м³",
}


def ensure_models():
    os.makedirs(MODEL_DIR, exist_ok=True)
    for fname in ("rec.onnx", "dict.txt"):
        dst = os.path.join(MODEL_DIR, fname)
        if os.path.exists(dst) and os.path.getsize(dst) > 1000:
            continue
        url = f"{HF_BASE}/{fname}"
        print(f"[ocr] Скачивание {fname}...", flush=True)
        req = urllib.request.Request(url, headers={"User-Agent": "egrsb-direct-updater/1.0"})
        with urllib.request.urlopen(req, timeout=60) as resp, open(dst + ".tmp", "wb") as out:
            out.write(resp.read())
        os.replace(dst + ".tmp", dst)


def fix_ocr_text(s):
    s = clean_str(s)
    s = re.sub(r"\bМТ3\b", "МТЗ", s)
    s = re.sub(r"\bMТ3\b", "МТЗ", s)
    s = re.sub(r"\bpy6\.?\b", "руб.", s, flags=re.I)
    s = re.sub(r"\bNo\b", "№", s)
    return s


def fix_unit(u):
    ul = clean_str(u).lower().rstrip(".")
    if ul in UNIT_OCR_FIX:
        return UNIT_OCR_FIX[ul]
    if ul in ("шт", "кг", "г", "т", "л", "м", "м2", "м3", "уп", "пар", "пара", "рул", "компл", "к-т", "наб", "пог.м", "п.м"):
        return ul
    return ""


def parse_ocr_price(s):
    s = clean_str(s)
    if not s:
        return None
    s = re.sub(r"[OoОо]", "0", s)
    s = re.sub(r"\s*(руб\.?|р\.?|byn|бел\.?\s*руб\.?)$", "", s, flags=re.I).strip()
    s = s.replace(" ", "").replace("\xa0", "")
    s = re.sub(r"[^0-9,.\-]", "", s)
    if not s or s.startswith("-"):
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) in (1, 2, 3):
            s = parts[0] + "." + parts[1]
        else:
            s = "".join(parts)
    elif s.count(".") > 1:
        parts = s.split(".")
        if len(parts[-1]) in (1, 2):
            s = "".join(parts[:-1]) + "." + parts[-1]
        else:
            s = "".join(parts)
    try:
        v = float(s)
        return v if 0 < v < 1e9 else None
    except ValueError:
        return None


def get_crop(img, box):
    pts = np.array(box, dtype=np.float32)
    w = int(max(np.linalg.norm(pts[0] - pts[1]), np.linalg.norm(pts[2] - pts[3])))
    h = int(max(np.linalg.norm(pts[0] - pts[3]), np.linalg.norm(pts[1] - pts[2])))
    w, h = max(w, 8), max(h, 8)
    dst = np.array([[0, 0], [w, 0], [w, h], [0, h]], dtype=np.float32)
    M = cv2.getPerspectiveTransform(pts, dst)
    crop = cv2.warpPerspective(img, M, (w, h), borderMode=cv2.BORDER_REPLICATE)
    if h / max(w, 1) >= 1.5:
        crop = np.rot90(crop)
    return crop


class EslavOCR:
    def __init__(self):
        ensure_models()
        self.det = RapidOCR(use_angle_cls=False, use_text_rec=False)
        try:
            self.det.text_recognizer = None
            self.det.text_cls = None
        except Exception:
            pass
        gc.collect()
        so = ort.SessionOptions()
        so.graph_optimization_level = ort.GraphOptimizationLevel.ORT_ENABLE_ALL
        so.enable_cpu_mem_arena = False
        so.enable_mem_pattern = False
        so.intra_op_num_threads = 2
        self.sess = ort.InferenceSession(REC_ONNX, sess_options=so, providers=["CPUExecutionProvider"])
        self.inp_name = self.sess.get_inputs()[0].name
        self.out_name = self.sess.get_outputs()[0].name
        self.chars = ["blank"] + [l.rstrip("\r\n") for l in open(DICT_TXT, encoding="utf-8")]
        if self.chars[-1] != " ":
            self.chars.append(" ")
        self.img_h = 48

    def ocr_page(self, img):
        boxes, _ = self.det.text_detector(img)
        if boxes is None or len(boxes) == 0:
            return []
        blist = list(boxes)
        crops = [get_crop(img, b) for b in blist]
        order = sorted(range(len(crops)), key=lambda i: crops[i].shape[1] / max(crops[i].shape[0], 1))
        texts = [""] * len(crops)
        batch_sz = 8
        for start in range(0, len(order), batch_sz):
            idxs = order[start:start + batch_sz]
            ratios = [crops[k].shape[1] / max(crops[k].shape[0], 1) for k in idxs]
            max_w = max(32, min(960, int(math.ceil(self.img_h * max(ratios) / 32.0) * 32)))
            batch = np.zeros((len(idxs), 3, self.img_h, max_w), dtype=np.float32)
            for j, k in enumerate(idxs):
                c = crops[k]
                rw = max(1, min(max_w, int(math.ceil(self.img_h * (c.shape[1] / max(c.shape[0], 1))))))
                resized = cv2.resize(c, (rw, self.img_h)).astype(np.float32)
                resized = (resized / 255.0 - 0.5) / 0.5
                batch[j, :, :, :rw] = resized.transpose(2, 0, 1)
            preds = self.sess.run([self.out_name], {self.inp_name: batch})[0]
            for j, k in enumerate(idxs):
                am = preds[j].argmax(axis=1)
                out_ch, prev = [], 0
                for id_ in am:
                    if id_ != 0 and id_ != prev and id_ < len(self.chars):
                        out_ch.append(self.chars[id_])
                    prev = id_
                texts[k] = fix_ocr_text("".join(out_ch))
            del batch, preds
        del crops

        rows = []
        for b, txt in zip(blist, texts):
            if not txt:
                continue
            yc = float((b[0][1] + b[2][1]) / 2.0)
            x0, x1 = float(b[0][0]), float(b[1][0])
            h = max(8.0, float(abs(b[2][1] - b[0][1])))
            for r in rows:
                if abs(yc - r["y"]) < max(h, r["h"]) * 0.55:
                    r["items"].append((x0, x1, txt))
                    r["y"] = (r["y"] * (len(r["items"]) - 1) + yc) / len(r["items"])
                    break
            else:
                rows.append({"y": yc, "h": h, "items": [(x0, x1, txt)]})
        rows.sort(key=lambda r: r["y"])
        return [sorted(r["items"], key=lambda it: it[0]) for r in rows]


def extract_items_from_ocr_rows(all_page_rows, meta):
    items = []
    # Check if document has NO price column (only inventory numbers)
    hdr_blob = " ".join(t for pg in all_page_rows[:2] for r in pg[:30] for _, _, t in r).lower()
    if "инв номер" in hdr_blob or "инв. номер" in hdr_blob:
        if not re.search(r"(стоим|цен[аы]|сумм)", hdr_blob):
            return []

    bad_total = re.compile(r"^\s*(ит[оo]г[оo]|вс[еe]г[оo])\b", re.I)
    for page_rows in all_page_rows:
        for row in page_rows:
            cells = [t.strip() for _, _, t in row if t.strip()]
            if len(cells) < 2:
                continue
            joined = " ".join(cells)
            if re.search(r"(наименование|единиц\w*\s+изм|итого|всего|утверждаю|протокол|управляющ|директор|комиссия|страница|подпись)", joined, re.I):
                if len(cells) <= 6 or joined.lower().startswith(("итого", "всего", "№", "n ")):
                    continue

            rem = list(cells)
            if re.fullmatch(r"\d{1,5}\.?", rem[0]) and len(rem) >= 3:
                rem = rem[1:]

            up_val = tp_val = qty_val = None
            unit_val = ""
            name_parts = []

            if len(rem) >= 4:
                p_last = parse_ocr_price(rem[-1])
                p_prev = parse_ocr_price(rem[-2])
                u_cand = fix_unit(rem[-3])
                p_q = parse_ocr_price(rem[-4])
                if p_last is not None and p_prev is not None and u_cand:
                    up_val, unit_val = p_prev, u_cand
                    qty_val = p_q if (p_q and 0 < p_q < 100000) else None
                    tp_val = p_last
                    name_parts = rem[:-4]
                elif p_last is not None and u_cand and len(rem) >= 3:
                    tp_val, unit_val, qty_val = p_last, u_cand, p_q
                    up_val = round(tp_val / qty_val, 2) if (qty_val and qty_val > 0) else tp_val
                    name_parts = rem[:-3]

            if up_val is None and tp_val is None:
                last_clean = re.sub(r"\s*(руб\.?|р\.?|byn)$", "", rem[-1], flags=re.I).strip()
                p_last = parse_ocr_price(last_clean)
                if p_last is None:
                    continue
                if "," not in last_clean and "." not in last_clean:
                    if not re.fullmatch(r"\d{2,7}", last_clean.replace(" ", "")):
                        continue
                cut = len(rem) - 1
                if cut > 0 and re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", rem[cut - 1].replace(" ", "")):
                    cut -= 1
                if cut >= 2 and fix_unit(rem[cut - 2]):
                    qv = parse_ocr_price(rem[cut - 1])
                    if qv and 0 < qv < 100000:
                        unit_val, qty_val = fix_unit(rem[cut - 2]), qv
                        cut -= 2
                elif cut >= 1 and fix_unit(rem[cut - 1]):
                    unit_val = fix_unit(rem[cut - 1])
                    cut -= 1
                if cut >= 1:
                    prev_p = parse_ocr_price(rem[cut - 1])
                    if prev_p is not None and ("," in rem[cut - 1] or "." in rem[cut - 1]):
                        up_val, tp_val = prev_p, p_last
                        cut -= 1
                    else:
                        up_val = tp_val = p_last
                else:
                    up_val = tp_val = p_last
                name_parts = rem[:cut]

            nm_tokens = [tok for tok in name_parts if not re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", tok.replace(" ", ""))]
            name = re.sub(r"^\d{1,4}\.\s*", "", clean_str(" ".join(nm_tokens))).strip()
            if len(name) < 3 or is_junk_name(name) or bad_total.search(name):
                continue
            if len(re.findall(r"[А-Яа-яЁё]", name)) < 3:
                continue
            if up_val is not None and (up_val <= 0 or (up_val in (2024, 2025, 2026) and "," not in rem[-1])):
                continue
            if tp_val is None:
                tp_val = up_val
            if up_val is None:
                up_val = tp_val
            price_note = "OCR скана (проверьте цену в файле)"
            # Safeguard against dividing by fractional qty (e.g. 0.01 тыс. шт.)
            if up_val and tp_val and tp_val > 0 and up_val > tp_val * 3:
                up_val = tp_val
                price_note = "Сумма строки (OCR — ед. изм. может быть тыс. шт./кг)"

            items.append({
                "category": classify(name),
                "name": name[:260],
                "unitPrice": round(float(up_val), 2),
                "totalPrice": round(float(tp_val), 2),
                "qty": round(float(qty_val), 3) if qty_val is not None else None,
                "unit": unit_val,
                "priceNote": price_note,
                "source": "PDF (OCR)",
                "fileName": meta["fileName"],
                "uid": meta["uid"],
                "region": meta["region"],
                "debtor": meta["debtor"],
                "manager": meta.get("manager") or "",
                "phone": meta.get("phone") or "",
                "email": meta.get("email") or "",
                "published": meta.get("published") or "",
                "siteUrl": meta["siteUrl"],
            })
    return items


def ocr_pdf_file(pdf_path, meta, ocr_engine=None, max_pages=25):
    t0 = time.time()
    ocr = ocr_engine or EslavOCR()
    doc = pymupdf.open(pdf_path)
    pages = min(len(doc), max_pages)
    all_page_rows = []
    for pi in range(pages):
        pix = doc[pi].get_pixmap(dpi=120)
        arr = np.frombuffer(pix.tobytes("png"), np.uint8)
        img = cv2.imdecode(arr, cv2.IMREAD_COLOR)
        del pix, arr
        all_page_rows.append(ocr.ocr_page(img))
        del img
        gc.collect()
    doc.close()
    items = extract_items_from_ocr_rows(all_page_rows, meta)
    dt = time.time() - t0
    if items:
        return "OK (OCR)", f"Распознано OCR: {len(items)} поз. ({pages} стр., {dt:.0f}с) — сверяйте цены", items
    return "OCR без таблиц цен", f"Распознано {pages} стр., но табличные цены не выделены", []
