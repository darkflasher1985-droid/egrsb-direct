#!/usr/bin/env python3
"""
Инкрементальный обновлятор каталога прямых продаж bankrot.gov.by.
Использует проверенный клиент/нормализатор из bankrot_api.py (100% совпадение с приложением).
- Забирает актуальные прямые продажи с api.bankrot.gov.by (через публичный гостевой OIDC-токен).
- Убирает позиции закрытых/завершённых объявлений.
- Скачивает и разбирает/OCR-ит ТОЛЬКО новые doc_id, которых ещё нет в cache/docs_cache.json.gz.
- Сохраняет:
    dist/direct_items.json          (компактный формат для TorgiEGRSB.apk v1.2+)
    dist/direct_items.json.gz       (~350 КБ gzip)
    dist/direct_sales_catalog.xlsx  (3 листа: Сводка, Позиции, Статус файлов)
    dist/meta.json                  (дата, счётчики, SHA-256)
    cache/docs_cache.json.gz        (кэш по doc_id для быстрых запусков)
"""

import gzip
import hashlib
import json
import os
import sys
import tempfile
from collections import Counter
from datetime import datetime, timedelta, timezone

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)

from bankrot_api import BankrotClient, normalize_listing
from parse_direct_sales import API_CAT_MAP, build_xlsx, classify, clean_str, parse_file

CACHE_GZ = os.path.join(ROOT, "cache", "docs_cache.json.gz")
DIST_DIR = os.path.join(ROOT, "dist")
OUT_JSON = os.path.join(DIST_DIR, "direct_items.json")
OUT_JSON_GZ = os.path.join(DIST_DIR, "direct_items.json.gz")
OUT_XLSX = os.path.join(DIST_DIR, "direct_sales_catalog.xlsx")
OUT_META = os.path.join(DIST_DIR, "meta.json")

BY_TZ = timezone(timedelta(hours=3))


def pack_compact(payload):
    cats, cat_idx = [], {}
    regs, reg_idx = [], {}
    srcs, src_idx = [], {}
    files, file_idx = [""], {"": 0}
    notes, note_idx = [""], {"": 0}
    anns, ann_idx = [], {}

    def get_id(arr, mp, val):
        s = val or ""
        if s not in mp:
            mp[s] = len(arr)
            arr.append(s)
        return mp[s]

    rows = []
    for it in payload["items"]:
        ci = get_id(cats, cat_idx, it.get("category") or "Иное")
        ri = get_id(regs, reg_idx, it.get("region") or "")
        si = get_id(srcs, src_idx, it.get("source") or "")
        fi = get_id(files, file_idx, it.get("fileName") or "")
        ni = get_id(notes, note_idx, it.get("priceNote") or "")
        uid = it.get("uid") or ""
        if uid not in ann_idx:
            ann_idx[uid] = len(anns)
            anns.append([
                uid, ri,
                it.get("debtor") or "",
                it.get("manager") or "",
                it.get("phone") or "",
                it.get("email") or "",
                it.get("published") or "",
                it.get("siteUrl") or "",
            ])
        rows.append([
            ci, it.get("name") or "", it.get("unitPrice"), it.get("totalPrice"),
            it.get("qty"), it.get("unit") or "", ni, si, fi, ann_idx[uid],
        ])

    return {
        "generatedAt": payload["generatedAt"],
        "announcementsCount": payload["announcementsCount"],
        "filesTotal": payload["filesTotal"],
        "filesParsedOk": payload["filesParsedOk"],
        "cats": cats, "regs": regs, "srcs": srcs,
        "files": files, "notes": notes, "anns": anns, "rows": rows,
    }


def fetch_detail(client, s):
    linked = s.get("linkedId")
    if linked:
        try:
            return client.get_json(f"/direct-sales/{linked}/message")
        except Exception:
            pass
    try:
        return client.get_json(f"/messages/{s['id']}")
    except Exception:
        return None


def main():
    now = datetime.now(BY_TZ)
    os.makedirs(DIST_DIR, exist_ok=True)
    os.makedirs(os.path.dirname(CACHE_GZ), exist_ok=True)

    docs_cache = {}
    if os.path.exists(CACHE_GZ):
        try:
            with gzip.open(CACHE_GZ, "rt", encoding="utf-8") as f:
                docs_cache = json.load(f)
            print(f"[cache] Загружен кэш: {len(docs_cache)} файлов", flush=True)
        except Exception as e:
            print(f"[warn] Ошибка чтения кэша: {e}", flush=True)

    client = BankrotClient()
    max_scan = int(os.environ.get("MAX_DIRECT_SCAN", "160"))
    offset = 0
    summaries = []
    while offset < max_scan:
        cnt = min(100, max_scan - offset)
        resp = client.post_json(
            "/direct-sales",
            {"pagination": {"offset": offset, "count": cnt}, "sort": {"sortOrder": 1}, "filters": {}},
        )
        batch = resp.get("items") or []
        if not batch:
            break
        summaries.extend(batch)
        offset += len(batch)
        if len(batch) < cnt:
            break
    print(f"[api] Получено последних прямых продаж: {len(summaries)}", flush=True)

    from concurrent.futures import ThreadPoolExecutor

    def _check_one(s):
        if s.get("resultMessage"):
            return None
        detail = fetch_detail(client, s)
        norm = normalize_listing("direct", s, detail)
        return norm if norm.get("isActive") else None

    active_items = []
    with ThreadPoolExecutor(max_workers=6) as ex:
        for res in ex.map(_check_one, summaries):
            if res:
                active_items.append(res)
    print(f"[api] Активных прямых продаж сейчас: {len(active_items)}", flush=True)

    all_items = []
    file_reports = []
    new_docs_cache = {}
    new_parsed = 0
    reused = 0
    ocr_engine = None
    dry_run = os.environ.get("DRY_RUN", "") == "1"

    with tempfile.TemporaryDirectory(prefix="egrsb_dl_") as tmpdir:
        for ann in active_items:
            uid = ann["uid"]
            region = ann.get("regionName") or ""
            debtor = ann.get("debtorName") or ""
            mgr_name = ann.get("managerName") or ""
            contacts = ann.get("contacts") or {}
            phone = ", ".join((contacts.get("phones") or [])[:3])
            email = ", ".join((contacts.get("emails") or [])[:2])
            published = (ann.get("published") or "")[:10]
            site_url = ann.get("siteUrl") or ""

            # 1. Structured API lots
            for lt in ann.get("lots") or []:
                nm = clean_str(lt.get("name") or lt.get("description") or "")
                if not nm:
                    continue
                cat_names = lt.get("categoryNames") or ann.get("categoryNames") or ["Иное"]
                fb = API_CAT_MAP.get(cat_names[0], "Иное") if cat_names else "Иное"
                cat = classify(nm, fallback=fb)
                p = lt.get("startPrice")
                if p is None:
                    p = lt.get("minPrice")
                if p is None:
                    p = lt.get("price")
                try:
                    up = round(float(p), 2) if p is not None else None
                except (ValueError, TypeError):
                    up = None
                all_items.append({
                    "category": cat, "name": nm[:260], "unitPrice": up, "totalPrice": up,
                    "qty": 1.0, "unit": "", "priceNote": "API ЕГРСБ", "source": "API ЕГРСБ",
                    "fileName": "", "uid": uid, "region": region, "debtor": debtor,
                    "manager": mgr_name, "phone": phone, "email": email,
                    "published": published, "siteUrl": site_url,
                })

            # 2. Attached files (incremental by doc_id!)
            for d in ann.get("documents") or []:
                doc_id = d.get("id")
                if not doc_id:
                    continue
                place = int(d.get("place") or 1)
                fname = clean_str(d.get("name") or f"doc_{doc_id}")
                did_s = str(doc_id)

                if did_s in docs_cache:
                    rec = docs_cache[did_s]
                    cached_items = []
                    for it in rec.get("items") or []:
                        x = dict(it)
                        x["uid"] = uid
                        if region:
                            x["region"] = region
                        if debtor:
                            x["debtor"] = debtor
                        if mgr_name:
                            x["manager"] = mgr_name
                        if phone:
                            x["phone"] = phone
                        if email:
                            x["email"] = email
                        x["siteUrl"] = site_url
                        cached_items.append(x)
                    all_items.extend(cached_items)
                    fr = dict(rec["report"])
                    fr["uid"] = uid
                    fr["siteUrl"] = site_url
                    file_reports.append(fr)
                    new_docs_cache[did_s] = {"report": fr, "items": cached_items}
                    reused += 1
                    continue

                if dry_run:
                    print(f"[dry-run] Новый файл к загрузке: {doc_id} ({fname[:55]})", flush=True)
                    continue

                ext = os.path.splitext(fname)[1].lower().lstrip(".") or "bin"
                dst = os.path.join(tmpdir, f"{doc_id}.{ext}")
                meta = {
                    "uid": uid, "doc_id": doc_id, "name": fname, "fileName": fname,
                    "ext": ext, "ok": True, "path": dst,
                    "region": region, "regionName": region,
                    "debtor": debtor, "debtorName": debtor,
                    "manager": mgr_name, "managerName": mgr_name,
                    "phone": phone, "phones": phone,
                    "email": email, "emails": email,
                    "published": published, "siteUrl": site_url,
                }
                try:
                    with client.open_file(int(doc_id), place) as remote, open(dst, "wb") as out:
                        out.write(remote.read())
                    size_kb = round(os.path.getsize(dst) / 1024.0, 1)
                except Exception as e:
                    fr = {
                        "uid": uid, "doc_id": doc_id, "fileName": fname, "ext": ext.upper(),
                        "sizeKb": 0, "status": "Ошибка загрузки", "itemsCount": 0,
                        "note": str(e)[:120], "debtor": debtor, "region": region,
                        "phone": phone, "siteUrl": site_url,
                    }
                    file_reports.append(fr)
                    continue

                print(f"[new] Разбор {doc_id} ({ext.upper()}, {size_kb} KB): {fname[:55]}", flush=True)
                items, status, note = parse_file(meta)
                if ext == "pdf" and not items and any(w in (status + note).lower() for w in ("скан", "ocr", "не выделен", "пуст")):
                    try:
                        from ocr_scans import EslavOCR, ocr_pdf_file
                        if ocr_engine is None:
                            ocr_engine = EslavOCR()
                        status, note, items = ocr_pdf_file(dst, meta, ocr_engine=ocr_engine)
                    except Exception as e:
                        note = f"{note}; OCR ошибка: {str(e)[:80]}"

                fr = {
                    "uid": uid, "doc_id": doc_id, "fileName": fname, "ext": ext.upper(),
                    "sizeKb": size_kb, "status": status, "itemsCount": len(items),
                    "note": note, "debtor": debtor, "region": region,
                    "phone": phone, "siteUrl": site_url,
                }
                file_reports.append(fr)
                all_items.extend(items)
                new_docs_cache[did_s] = {"report": fr, "items": items}
                new_parsed += 1

    if dry_run:
        print(f"[dry-run] Итого: активных={len(active_items)}, позиций={len(all_items)}, из кэша={reused}, новых файлов={sum(1 for a in active_items for d in (a.get('documents') or []) if str(d.get('id')) not in docs_cache)}", flush=True)
        return

    with gzip.open(CACHE_GZ, "wt", encoding="utf-8", compresslevel=6) as f:
        json.dump(new_docs_cache, f, ensure_ascii=False, separators=(",", ":"))

    parsed_ok = sum(1 for fr in file_reports if fr["status"].startswith("OK"))
    by_cat = Counter(it["category"] for it in all_items)
    by_reg = Counter(it["region"] for it in all_items)
    gen_at = now.isoformat(timespec="seconds")

    payload = {
        "generatedAt": gen_at,
        "announcementsCount": len(active_items),
        "filesTotal": len(file_reports),
        "filesParsedOk": parsed_ok,
        "itemsCount": len(all_items),
        "byCategory": [{"name": k, "count": v} for k, v in by_cat.most_common()],
        "byRegion": [{"name": k, "count": v} for k, v in by_reg.most_common()],
        "files": file_reports,
        "items": all_items,
    }

    compact = pack_compact(payload)
    raw_compact = json.dumps(compact, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    sha = hashlib.sha256(raw_compact).hexdigest()

    with open(OUT_JSON, "wb") as f:
        f.write(raw_compact)
    gz_bytes = gzip.compress(raw_compact, compresslevel=9)
    with open(OUT_JSON_GZ, "wb") as f:
        f.write(gz_bytes)

    build_xlsx(payload, OUT_XLSX)

    meta_out = {
        "generatedAt": gen_at,
        "announcementsCount": len(active_items),
        "filesTotal": len(file_reports),
        "filesParsedOk": parsed_ok,
        "totalItems": len(all_items),
        "sha256": sha,
        "jsonSizeBytes": len(raw_compact),
        "gzSizeBytes": len(gz_bytes),
        "newDocsParsed": new_parsed,
        "cachedDocsReused": reused,
    }
    with open(OUT_META, "w", encoding="utf-8") as f:
        json.dump(meta_out, f, ensure_ascii=False, indent=2)

    print(
        f"[done] Итого: {len(all_items)} поз. | {parsed_ok}/{len(file_reports)} файлов OK | "
        f"кэш={reused}, новых={new_parsed} | gz={len(gz_bytes)/1024:.1f} KB | xlsx={os.path.getsize(OUT_XLSX)/1024:.1f} KB",
        flush=True,
    )


if __name__ == "__main__":
    main()
