#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ЕГРСБ Имущество — лёгкий прокси-сервер и PWA для удобного просмотра
объявлений о продаже имущества с bankrot.gov.by на Android и ПК.

Работает на стандартной библиотеке Python 3 (openpyxl используется
опционально для выгрузки в Excel .xlsx; без него работает выгрузка в .csv).
"""

from __future__ import annotations

import argparse
import csv
import html
import http.client
import io
import json
import mimetypes
import os
import re
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

ROOT_DIR = Path(__file__).resolve().parent
STATIC_DIR = ROOT_DIR / "static"
DATA_DIR = ROOT_DIR / "data"
CACHE_FILE = DATA_DIR / "cache.json"

BY_TZ = timezone(timedelta(hours=3))
API_BASE = "https://api.bankrot.gov.by/v1"
SITE_BASE = "https://bankrot.gov.by"
CONFIG_FALLBACK_SCAN_LIMIT = 40

REGIONS = {
    1: "Минск",
    2: "Минская область",
    3: "Гомельская область",
    5: "Брестская область",
    6: "Витебская область",
    7: "Гродненская область",
    8: "Могилевская область",
}

REGION_SHORT = {
    1: "Минск",
    2: "Минская обл.",
    3: "Гомельская обл.",
    5: "Брестская обл.",
    6: "Витебская обл.",
    7: "Гродненская обл.",
    8: "Могилевская обл.",
}

CATEGORIES = {
    72: "Недвижимость",
    73: "Транспорт и запчасти",
    75: "Оборудование",
    76: "Компьютеры и оргтехника",
    77: "Телефоны и связь",
    78: "Фото, видео, оптика",
    79: "Мебель и интерьер",
    80: "Бытовая техника",
    81: "Одежда и товары",
    82: "Книги и издания",
    83: "Животные и растения",
    84: "Строительство и ремонт",
    172: "Дебиторская задолженность",
    173: "Иное",
}

SALE_TYPES = {
    "online": {
        "endpoint": "/online-auctions",
        "label": "Электронные торги",
        "short": "Онлайн",
        "url_tpl": "/online/{id}/message",
    },
    "auction": {
        "endpoint": "/auctions",
        "label": "Обычные торги",
        "short": "Торги",
        "url_tpl": "/auction/{id}/message",
    },
    "direct": {
        "endpoint": "/direct-sales",
        "label": "Прямая продажа",
        "short": "Прямая",
        "url_tpl": "/direct/{id}/message",
    },
}

STATUS_LABELS = {
    "accepting": "Приём заявок",
    "upcoming": "Скоро старт",
    "today": "Торги сегодня",
    "direct_open": "В продаже",
    "done": "Завершены",
    "sold": "Завершена",
    "cancelled": "Отменены",
}

ACTIVE_STATUSES = {"accepting", "upcoming", "today", "direct_open"}


def now_by() -> datetime:
    return datetime.now(BY_TZ)


def clean_date(val: Any) -> str | None:
    if not val or not isinstance(val, str):
        return None
    if val.startswith("0001-") or val.startswith("1900-"):
        return None
    return val[:19]


def parse_dt(val: str | None) -> datetime | None:
    if not val:
        return None
    try:
        dt = datetime.fromisoformat(val.replace("Z", "+00:00"))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=BY_TZ)
        return dt.astimezone(BY_TZ)
    except Exception:
        return None


def strip_html(raw: Any) -> str:
    if not raw or not isinstance(raw, str):
        return ""
    text = raw
    text = re.sub(r"<\s*br\s*/?>", "\n", text, flags=re.I)
    text = re.sub(r"</\s*(p|div|li|tr|h[1-6])\s*>", "\n", text, flags=re.I)
    text = re.sub(r"<\s*li[^>]*>", "• ", text, flags=re.I)
    text = re.sub(r"<[^>]+>", "", text)
    text = html.unescape(text)
    text = text.replace("\xa0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n\s*\n+", "\n\n", text)
    return text.strip()


def format_address(addr: Any) -> str:
    if not addr or not isinstance(addr, dict):
        return ""
    parts = []
    reg = addr.get("region")
    if reg in REGION_SHORT:
        parts.append(REGION_SHORT[reg])
    area = (addr.get("area") or "").strip()
    loc = (addr.get("locality") or "").strip()
    loc_type = (addr.get("localityType") or "").strip()
    if area and loc and area.lower() not in loc.lower():
        if "минск" not in loc.lower() or "минск" not in area.lower():
            parts.append(f"{area} р-н")
    if loc:
        parts.append(f"{loc_type} {loc}".strip() if loc_type else loc)
    street = (addr.get("street") or "").strip()
    if street:
        parts.append(street)
    # Deduplicate while preserving order
    seen = set()
    clean = []
    for p in parts:
        key = p.lower()
        if key not in seen:
            seen.add(key)
            clean.append(p)
    return ", ".join(clean)


def extract_domain(url: str | None) -> str | None:
    if not url or not isinstance(url, str):
        return None
    try:
        parsed = urllib.parse.urlparse(url.strip())
        host = (parsed.netloc or "").lower()
        if host.startswith("www."):
            host = host[4:]
        return host or None
    except Exception:
        return None


def safe_url(url: Any) -> str | None:
    if not url or not isinstance(url, str):
        return None
    u = url.strip()
    if u.startswith(("https://", "http://")):
        return u
    return None


def extract_contacts(org: dict[str, Any] | None, details: dict[str, Any] | None = None) -> dict[str, list[str]]:
    phones: list[str] = []
    emails: list[str] = []

    def add_phone(v: Any) -> None:
        if v and isinstance(v, str):
            val = v.strip()
            if val and val not in phones:
                phones.append(val)

    def add_email(v: Any) -> None:
        if v and isinstance(v, str):
            val = v.strip()
            if val and "@" in val and val not in emails:
                emails.append(val)

    if isinstance(details, dict):
        add_phone(details.get("sellerPhone"))
        add_email(details.get("sellerEmail"))

    if isinstance(org, dict):
        for c in org.get("contacts") or []:
            if not isinstance(c, dict):
                continue
            ctype = c.get("type")
            val = c.get("value")
            if ctype == 1:
                add_phone(val)
            elif ctype == 2:
                add_email(val)

    return {"phones": phones, "emails": emails}


class BankrotClient:
    """Клиент для публичного JSON-API bankrot.gov.by (анонимный гостевой доступ, как в браузере)."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._local = threading.local()
        self._token: str = ""
        self._expires_at: float = 0.0
        self._ua = "Mozilla/5.0 (Linux; Android 14) EgrsbMobileViewer/1.0"

    def _get_conn(self) -> http.client.HTTPSConnection:
        conn = getattr(self._local, "conn", None)
        if conn is None:
            conn = http.client.HTTPSConnection("api.bankrot.gov.by", 443, timeout=25)
            self._local.conn = conn
        return conn

    def _reset_conn(self) -> None:
        conn = getattr(self._local, "conn", None)
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass
            self._local.conn = None

    def _api_request(
        self,
        method: str,
        path: str,
        body_bytes: bytes | None = None,
        extra_headers: dict[str, str] | None = None,
        retry: bool = True,
        redirects: int = 5,
    ) -> tuple[int, bytes]:
        token = self.get_token()
        headers = {
            "Accept": "application/json",
            "Authorization": f"Bearer {token}",
            "User-Agent": self._ua,
            "Connection": "keep-alive",
        }
        if body_bytes is not None:
            headers["Content-Type"] = "application/json"
        if extra_headers:
            headers.update(extra_headers)
        full_path = path if path.startswith("/v1/") else "/v1" + path
        try:
            conn = self._get_conn()
            conn.request(method, full_path, body=body_bytes, headers=headers)
            resp = conn.getresponse()
            data = resp.read()
            status = resp.status
            location = resp.getheader("Location")
        except Exception:
            self._reset_conn()
            if retry:
                return self._api_request(method, path, body_bytes, extra_headers, retry=False, redirects=redirects)
            raise
        if status in (301, 302, 303, 307, 308) and location and redirects > 0:
            parsed = urllib.parse.urlparse(location)
            next_path = parsed.path + (f"?{parsed.query}" if parsed.query else "")
            next_method = "GET" if status in (301, 302, 303) else method
            next_body = None if next_method == "GET" else body_bytes
            return self._api_request(next_method, next_path, next_body, extra_headers, retry=retry, redirects=redirects - 1)
        if status == 401 and retry:
            self.get_token(force=True)
            return self._api_request(method, path, body_bytes, extra_headers, retry=False, redirects=redirects)
        return status, data

    def _http_get_text(self, url: str, timeout: int = 20) -> str:
        req = urllib.request.Request(url, headers={"User-Agent": self._ua})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.read().decode("utf-8", errors="replace")

    def get_token(self, force: bool = False) -> str:
        with self._lock:
            if not force and self._token and time.time() < self._expires_at - 60:
                return self._token

            # 1. Discover current config JS filename from main HTML
            index_html = self._http_get_text(SITE_BASE + "/", timeout=20)
            m_cfg = re.search(r'(/assets/config\.release-[A-Za-z0-9_-]+\.js)', index_html)
            if not m_cfg:
                raise RuntimeError("Не удалось найти файл конфигурации на bankrot.gov.by")
            cfg_js = self._http_get_text(SITE_BASE + m_cfg.group(1), timeout=20)

            authority = re.search(r'Authority:"([^"]+)"', cfg_js)
            client_id = re.search(r'ClientId:"([^"]+)"', cfg_js)
            client_secret = re.search(r'ClientSecret:"([^"]+)"', cfg_js)
            if not (authority and client_id and client_secret):
                raise RuntimeError("Не удалось прочитать параметры публичного API из конфигурации")

            oidc_url = f"{authority.group(1)}/.well-known/openid-configuration"
            oidc = json.loads(self._http_get_text(oidc_url, timeout=20))
            token_url = oidc["token_endpoint"]

            body = urllib.parse.urlencode({
                "grant_type": "client_credentials",
                "client_id": client_id.group(1),
                "client_secret": client_secret.group(1),
                "scope": "ersb_backend.api",
            }).encode("utf-8")
            req = urllib.request.Request(
                token_url,
                data=body,
                headers={
                    "Content-Type": "application/x-www-form-urlencoded",
                    "User-Agent": self._ua,
                },
            )
            with urllib.request.urlopen(req, timeout=20) as resp:
                data = json.loads(resp.read().decode("utf-8"))

            self._token = data["access_token"]
            self._expires_at = time.time() + int(data.get("expires_in", 3600))
            return self._token

    def post_json(self, path: str, body: dict[str, Any], retry: bool = True) -> dict[str, Any]:
        status, data = self._api_request("POST", path, json.dumps(body).encode("utf-8"), retry=retry)
        if status >= 400:
            raise RuntimeError(f"HTTP {status} on POST {path}: {data[:200].decode('utf-8', 'ignore')}")
        return json.loads(data.decode("utf-8"))

    def get_json(self, path: str, retry: bool = True) -> dict[str, Any]:
        status, data = self._api_request("GET", path, None, retry=retry)
        if status >= 400:
            raise RuntimeError(f"HTTP {status} on GET {path}: {data[:200].decode('utf-8', 'ignore')}")
        return json.loads(data.decode("utf-8"))

    def open_file(self, doc_id: int, place: int) -> Any:
        token = self.get_token()
        req = urllib.request.Request(
            f"{API_BASE}/files/{doc_id}",
            headers={
                "Authorization": f"Bearer {token}",
                "place": str(place),
                "User-Agent": self._ua,
            },
        )
        return urllib.request.urlopen(req, timeout=45)


def compute_status(
    sale_type: str,
    list_status: Any,
    entity_status: Any,
    has_result: bool,
    accept_from: str | None,
    accept_to: str | None,
    trade_date: str | None,
    now: datetime | None = None,
) -> tuple[str, str]:
    """Возвращает реальный (человекопонятный) код статуса и подпись на основе дат и данных карточки."""
    ref = now or now_by()
    today_date = ref.date()

    if sale_type == "direct":
        if has_result or list_status == 2 or entity_status == 2:
            return "sold", "Завершена"
        return "direct_open", "В продаже"

    # Auctions / Online auctions
    if has_result:
        return "done", "Завершены"

    if sale_type == "auction" and (list_status == 5 or entity_status == 5):
        return "cancelled", "Отменены"
    if sale_type == "auction" and list_status == 4:
        return "done", "Завершены"

    dt_trade = parse_dt(trade_date)
    dt_from = parse_dt(accept_from)
    dt_to = parse_dt(accept_to)

    if dt_trade:
        if dt_trade.date() < today_date:
            return "done", "Завершены"
        if dt_trade.date() == today_date:
            return "today", "Торги сегодня"

    if dt_from and ref < dt_from:
        return "upcoming", "Скоро старт"

    if dt_to and ref > dt_to and (not dt_trade or dt_trade.date() <= today_date):
        return "done", "Завершены"

    if dt_to and ref <= dt_to:
        return "accepting", "Приём заявок"

    if dt_trade and dt_trade.date() > today_date:
        return "accepting", "Приём заявок"

    if sale_type == "auction" and list_status == 1:
        return "accepting", "Объявлены"

    return "done", "Завершены"


def normalize_listing(sale_type: str, summary: dict[str, Any], detail: dict[str, Any] | None) -> dict[str, Any]:
    meta = SALE_TYPES[sale_type]
    msg_id = int(summary["id"])
    msg = (detail or {}).get("message") or summary.get("message") or {}
    entity = (detail or {}).get("entity") or {}
    result_msg = (detail or {}).get("resultMessage") or summary.get("resultMessage")
    has_result = bool(result_msg)

    debtor_obj = msg.get("debtor") or {}
    debtor_org = debtor_obj.get("organization") or {}
    summary_debtor = summary.get("debtor") or {}
    debtor_name = (
        debtor_org.get("shortName")
        or debtor_org.get("fullName")
        or summary_debtor.get("value")
        or "Не указан"
    )
    debtor_id = debtor_obj.get("id") or summary_debtor.get("id")
    debtor_unp = debtor_org.get("unp") or ""
    case_number = msg.get("debtorFileNumber") or ""

    manager_obj = msg.get("manager") or {}
    summary_manager = summary.get("manager") or {}
    manager_name = manager_obj.get("name") or summary_manager.get("value") or "Не указан"
    manager_id = manager_obj.get("id") or summary_manager.get("id")

    details = entity.get("details") or {}
    contacts = extract_contacts(debtor_org, details)
    # Also check manager contacts if available
    if isinstance(manager_obj, dict):
        m_org = manager_obj.get("organization") or {}
        mc = extract_contacts(m_org, None)
        for p in mc["phones"]:
            if p not in contacts["phones"]:
                contacts["phones"].append(p)
        for e in mc["emails"]:
            if e not in contacts["emails"]:
                contacts["emails"].append(e)
        if manager_obj.get("phone") and manager_obj["phone"] not in contacts["phones"]:
            contacts["phones"].append(str(manager_obj["phone"]).strip())
        if manager_obj.get("email") and manager_obj["email"] not in contacts["emails"]:
            contacts["emails"].append(str(manager_obj["email"]).strip())

    # Flatten lots from entity.items
    lots: list[dict[str, Any]] = []
    cat_ids: list[int] = []
    cat_names: list[str] = []
    etp_domains: list[str] = []
    city_hint = ""

    for group in entity.get("items") or []:
        g_cat_id = group.get("categoryId")
        g_cat_name = group.get("categoryName")
        for lot in group.get("lots") or []:
            cid = lot.get("categoryId") or g_cat_id
            cname = CATEGORIES.get(cid) or lot.get("categoryName") or g_cat_name or "Иное"
            if cid and cid not in cat_ids:
                cat_ids.append(int(cid))
            if cname and cname not in cat_names:
                cat_names.append(cname)

            addr = lot.get("address") or {}
            addr_str = format_address(addr)
            if not city_hint and isinstance(addr, dict):
                loc = (addr.get("locality") or "").strip()
                if loc:
                    city_hint = loc

            link = safe_url(lot.get("link"))
            dom = extract_domain(link)
            if dom and dom not in etp_domains:
                etp_domains.append(dom)

            lot_price = lot.get("startPrice")
            lot_min = lot.get("minimalPrice")
            lot_dep = lot.get("deposit")
            lot_best = lot.get("bestPrice")

            lots.append({
                "id": lot.get("id"),
                "name": (lot.get("name") or "Без названия").strip(),
                "categoryId": int(cid) if cid else 173,
                "categoryName": cname,
                "startPrice": float(lot_price) if isinstance(lot_price, (int, float)) else None,
                "minimalPrice": float(lot_min) if isinstance(lot_min, (int, float)) else None,
                "deposit": float(lot_dep) if isinstance(lot_dep, (int, float)) else None,
                "bestPrice": float(lot_best) if isinstance(lot_best, (int, float)) else None,
                "address": addr_str,
                "region": addr.get("region") if isinstance(addr, dict) else None,
                "comment": strip_html(lot.get("comment")),
                "link": link,
                "domain": dom,
                "status": lot.get("status"),
                "buyerName": lot.get("buyerName"),
            })

    # Determine region
    region_id = entity.get("region") or summary.get("region")
    if not region_id and lots and lots[0].get("region"):
        region_id = lots[0]["region"]
    region_id = int(region_id) if region_id else None
    region_name = REGION_SHORT.get(region_id, "Не указан") if region_id else "Не указан"

    # Price summary
    init_price = entity.get("initialPrice") or entity.get("price") or summary.get("initialPrice") or summary.get("price")
    min_price = entity.get("minimalPrice") or summary.get("minimalPrice")
    deposit = entity.get("deposit")
    lot_prices = [l["startPrice"] for l in lots if l["startPrice"] is not None]
    min_lot_price = min(lot_prices) if lot_prices else (float(init_price) if isinstance(init_price, (int, float)) else None)
    max_lot_price = max(lot_prices) if lot_prices else (float(init_price) if isinstance(init_price, (int, float)) else None)
    total_price = float(init_price) if isinstance(init_price, (int, float)) else (sum(lot_prices) if lot_prices else None)

    lot_deps = [l["deposit"] for l in lots if l["deposit"] is not None and l["deposit"] > 0]
    total_deposit = float(deposit) if isinstance(deposit, (int, float)) and deposit > 0 else (lot_deps[0] if len(lot_deps) == 1 else (sum(lot_deps) if lot_deps else None))

    # Dates
    published = clean_date(msg.get("published") or (summary.get("message") or {}).get("published"))
    trade_date = clean_date(entity.get("date") or summary.get("date"))
    app_win = entity.get("acceptingApplications") or summary.get("acceptingApplications") or {}
    accept_from = clean_date(app_win.get("from"))
    accept_to = clean_date(app_win.get("to"))

    status_code, status_label = compute_status(
        sale_type=sale_type,
        list_status=summary.get("status"),
        entity_status=entity.get("status"),
        has_result=has_result,
        accept_from=accept_from,
        accept_to=accept_to,
        trade_date=trade_date,
    )

    # Platform
    platform_name = (details.get("tradePlatformName") or "").strip()
    if not platform_name and etp_domains:
        platform_name = etp_domains[0]
    if platform_name and platform_name.startswith(("http://", "https://")):
        platform_name = extract_domain(platform_name) or platform_name

    # Documents
    docs = []
    for d in msg.get("documents") or []:
        if not isinstance(d, dict) or not d.get("id"):
            continue
        docs.append({
            "id": int(d["id"]),
            "name": (d.get("fileName") or f"document_{d['id']}").strip(),
            "place": int(d.get("documentPlace") or 1),
        })

    # Clean descriptive text sections
    extra_sections: list[dict[str, str]] = []
    section_map = [
        ("tradePlatformInfo", "Торговая площадка"),
        ("propertyInfo", "Сведения об имуществе и обременениях"),
        ("terms", "Условия продажи"),
        ("rules", "Порядок участия"),
        ("auctionRules", "Правила торгов"),
        ("step", "Шаг аукциона"),
        ("expensesInformation", "Расходы победителя"),
        ("contestConditions", "Условия конкурса"),
        ("paymentInformation", "Порядок оплаты"),
        ("comment", "Комментарий"),
    ]
    for key, label in section_map:
        val = details.get(key)
        if val:
            cleaned = strip_html(val)
            if cleaned:
                extra_sections.append({"label": label, "text": cleaned})

    # Step numeric percentage for online auctions
    auction_step = (details.get("auctionStep") or "").strip()
    if auction_step and auction_step.replace(".", "").isdigit():
        extra_sections.append({"label": "Шаг аукциона", "text": f"{auction_step}%"})

    bank_details = strip_html(details.get("paymentBankDetails"))

    # Title preview
    if lots:
        first_name = lots[0]["name"]
        if len(first_name) > 150:
            title = first_name[:147].rstrip() + "…"
        else:
            title = first_name
    else:
        title = f"{meta['label']} №{msg_id}"

    result_id = result_msg.get("id") if isinstance(result_msg, dict) else None
    result_url = None
    if result_id:
        r_tpl = {
            "online": "/online-result/{id}/message",
            "auction": "/auction-result/{id}/message",
            "direct": "/direct-result/{id}/message",
        }[sale_type]
        result_url = SITE_BASE + r_tpl.format(id=result_id)

    search_blob = " ".join([
        title,
        debtor_name,
        debtor_unp,
        case_number,
        manager_name,
        region_name,
        city_hint,
        platform_name,
        " ".join(cat_names),
        " ".join(l["name"] + " " + l["address"] for l in lots[:30]),
    ]).lower()

    lots_count = int(summary.get("lotsCount") or len(lots) or 0)

    return {
        "uid": f"{sale_type}:{msg_id}",
        "id": msg_id,
        "type": sale_type,
        "typeLabel": meta["label"],
        "typeShort": meta["short"],
        "title": title,
        "status": status_code,
        "statusLabel": status_label,
        "isActive": status_code in ACTIVE_STATUSES,
        "hasResult": has_result,
        "listStatus": summary.get("status"),
        "entityStatus": entity.get("status"),
        "published": published,
        "tradeDate": trade_date,
        "acceptFrom": accept_from,
        "acceptTo": accept_to,
        "totalPrice": total_price,
        "minPrice": float(min_price) if isinstance(min_price, (int, float)) else None,
        "minLotPrice": min_lot_price,
        "maxLotPrice": max_lot_price,
        "deposit": total_deposit,
        "includeNds": entity.get("includeNds"),
        "numberOfTrades": entity.get("numberOfTrades") or summary.get("numberOfTrades"),
        "lotsCount": lots_count,
        "regionId": region_id,
        "regionName": region_name,
        "city": city_hint,
        "categoryIds": cat_ids or [173],
        "categoryNames": cat_names or ["Иное"],
        "platform": platform_name or None,
        "hasDirectLink": any(bool(l.get("link")) for l in lots),
        "debtorId": debtor_id,
        "debtorName": debtor_name,
        "debtorUnp": debtor_unp,
        "caseNumber": case_number,
        "managerId": manager_id,
        "managerName": manager_name,
        "contacts": contacts,
        "bankDetails": bank_details,
        "sections": extra_sections,
        "documents": docs,
        "lots": lots,
        "siteUrl": SITE_BASE + meta["url_tpl"].format(id=msg_id),
        "debtorUrl": f"{SITE_BASE}/debtors/debtor/{debtor_id}" if debtor_id else None,
        "resultUrl": result_url,
        "detailLoaded": detail is not None,
        "search": search_blob,
    }


def make_list_summary(item: dict[str, Any]) -> dict[str, Any]:
    """Компактное представление карточки для быстрой ленты."""
    first_lot_link = None
    for l in item.get("lots") or []:
        if l.get("link"):
            first_lot_link = l["link"]
            break
    return {
        "uid": item["uid"],
        "id": item["id"],
        "type": item["type"],
        "typeLabel": item["typeLabel"],
        "typeShort": item["typeShort"],
        "title": item["title"],
        "status": item["status"],
        "statusLabel": item["statusLabel"],
        "isActive": item["isActive"],
        "published": item["published"],
        "tradeDate": item["tradeDate"],
        "acceptFrom": item["acceptFrom"],
        "acceptTo": item["acceptTo"],
        "totalPrice": item["totalPrice"],
        "minPrice": item["minPrice"],
        "minLotPrice": item["minLotPrice"],
        "maxLotPrice": item["maxLotPrice"],
        "deposit": item["deposit"],
        "lotsCount": item["lotsCount"],
        "numberOfTrades": item.get("numberOfTrades"),
        "regionId": item["regionId"],
        "regionName": item["regionName"],
        "city": item["city"],
        "categoryIds": item["categoryIds"],
        "categoryNames": item["categoryNames"],
        "platform": item["platform"],
        "hasDirectLink": item["hasDirectLink"],
        "firstLotLink": first_lot_link,
        "debtorName": item["debtorName"],
        "docsCount": len(item.get("documents") or []),
        "hasContacts": bool(item.get("contacts", {}).get("phones") or item.get("contacts", {}).get("emails")),
        "detailLoaded": bool(item.get("detailLoaded", True)),
        "siteUrl": item["siteUrl"],
    }


class DataStore:
    def __init__(self) -> None:
        self._lock = threading.RLock()
        self.items: dict[str, dict[str, Any]] = {}
        self.total_remote: dict[str, int] = {}
        self.last_sync: str | None = None
        self.sync_running: bool = False
        self.sync_progress: str = ""
        self.sync_error: str | None = None
        self.sync_done_count: int = 0
        self.sync_total_count: int = 0
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        self.load()

    def load(self) -> None:
        if not CACHE_FILE.exists():
            return
        try:
            with CACHE_FILE.open("r", encoding="utf-8") as f:
                data = json.load(f)
            with self._lock:
                self.items = {it["uid"]: it for it in data.get("items", []) if isinstance(it, dict) and "uid" in it}
                self.total_remote = data.get("total_remote", {})
                self.last_sync = data.get("last_sync")
                self._refresh_statuses()
        except Exception as e:
            print(f"[warn] Failed to load cache: {e}", file=sys.stderr)

    def _refresh_statuses(self) -> None:
        ref = now_by()
        for it in self.items.values():
            st, lbl = compute_status(
                sale_type=it["type"],
                list_status=it.get("listStatus"),
                entity_status=it.get("entityStatus"),
                has_result=bool(it.get("hasResult")),
                accept_from=it.get("acceptFrom"),
                accept_to=it.get("acceptTo"),
                trade_date=it.get("tradeDate"),
                now=ref,
            )
            it["status"] = st
            it["statusLabel"] = lbl
            it["isActive"] = st in ACTIVE_STATUSES

    def save(self) -> None:
        with self._lock:
            payload = {
                "last_sync": self.last_sync,
                "total_remote": self.total_remote,
                "items": list(self.items.values()),
            }
        tmp = CACHE_FILE.with_suffix(".tmp")
        with tmp.open("w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        tmp.replace(CACHE_FILE)

    def sync(
        self,
        client: BankrotClient,
        limits: dict[str, int] | None = None,
        force: bool = False,
        verbose: bool = False,
    ) -> dict[str, Any]:
        if limits is None:
            limits = {"online": 60, "auction": 40, "direct": 50}

        with self._lock:
            if self.sync_running:
                return self.sync_status()
            self.sync_running = True
            self.sync_error = None
            self.sync_done_count = 0
            self.sync_total_count = 0
            self.sync_progress = "Подключение к ЕГРСБ…"

        try:
            summaries: list[tuple[str, dict[str, Any]]] = []
            remote_totals: dict[str, int] = {}

            for stype, limit in limits.items():
                meta = SALE_TYPES[stype]
                with self._lock:
                    self.sync_progress = f"Загрузка списка: {meta['label']}…"
                if verbose:
                    print(f"[sync] {meta['label']} (limit={limit})…", flush=True)
                offset = 0
                fetched = 0
                while fetched < limit:
                    batch_size = min(100, limit - fetched)
                    resp = client.post_json(
                        meta["endpoint"],
                        {"pagination": {"offset": offset, "count": batch_size}, "sort": {"sortOrder": 1}, "filters": {}},
                    )
                    remote_totals[stype] = int(resp.get("count") or 0)
                    batch = resp.get("items") or []
                    if not batch:
                        break
                    for s in batch:
                        summaries.append((stype, s))
                    fetched += len(batch)
                    offset += len(batch)
                    if len(batch) < batch_size:
                        break

            # Determine which active announcements need full /messages/{id} fetch
            # Completed records (with resultMessage) are indexed from summary immediately
            # and loaded lazily if a user opens their card.
            to_fetch: list[tuple[str, dict[str, Any]]] = []
            skipped_done = 0
            updated_existing = 0
            new_items: dict[str, dict[str, Any]] = {}
            with self._lock:
                existing = dict(self.items)

            for stype, s in summaries:
                uid = f"{stype}:{int(s['id'])}"
                old = existing.get(uid)
                has_res = bool(s.get("resultMessage"))
                if not force and old and old.get("hasResult") == has_res and old.get("listStatus") == s.get("status"):
                    if old.get("detailLoaded") or has_res:
                        updated_existing += 1
                        continue
                if has_res and not (old and old.get("detailLoaded")):
                    # Store lightweight completed entry immediately without wasting API calls
                    item = normalize_listing(stype, s, None)
                    new_items[uid] = item
                    skipped_done += 1
                    continue
                to_fetch.append((stype, s))

            with self._lock:
                self.items.update(new_items)
                self.total_remote.update(remote_totals)
                self.sync_total_count = len(to_fetch)
                self.sync_progress = f"Загрузка карточек и лотов (0/{len(to_fetch)})…"
            if verbose:
                print(f"[sync] summaries={len(summaries)}, to_fetch_active={len(to_fetch)}, light_done={skipped_done}, cached={updated_existing}", flush=True)

            errors = 0

            def fetch_one(pair: tuple[str, dict[str, Any]]) -> dict[str, Any]:
                stype, s = pair
                time.sleep(0.03)
                try:
                    linked = s.get("linkedId")
                    if linked and stype in ("online", "auction", "direct"):
                        ep = SALE_TYPES[stype]["endpoint"]
                        det = client.get_json(f"{ep}/{int(linked)}/message")
                    else:
                        det = client.get_json(f"/messages/{int(s['id'])}")
                except Exception:
                    try:
                        det = client.get_json(f"/messages/{int(s['id'])}")
                    except Exception:
                        det = None
                return normalize_listing(stype, s, det)

            if to_fetch:
                with ThreadPoolExecutor(max_workers=6) as pool:
                    futures = [pool.submit(fetch_one, pair) for pair in to_fetch]
                    batch_since_save = 0
                    for fut in as_completed(futures):
                        try:
                            item = fut.result()
                            with self._lock:
                                self.items[item["uid"]] = item
                            new_items[item["uid"]] = item
                            batch_since_save += 1
                        except Exception:
                            errors += 1
                        with self._lock:
                            self.sync_done_count += 1
                            done_c = self.sync_done_count
                            tot_c = self.sync_total_count
                            self.sync_progress = f"Загрузка карточек и лотов ({done_c}/{tot_c})…"
                        if verbose and (done_c % 20 == 0 or done_c == tot_c):
                            print(f"[sync] progress {done_c}/{tot_c}", flush=True)
                        if batch_since_save >= 20:
                            self.save()
                            batch_since_save = 0

            with self._lock:
                self._refresh_statuses()
                self.last_sync = now_by().isoformat(timespec="seconds")
                self.sync_progress = f"Готово: обновлено {len(new_items)}, из кэша {updated_existing}"
            self.save()
            return {
                "ok": True,
                "fetched": len(new_items),
                "light_done": skipped_done,
                "cached": updated_existing,
                "errors": errors,
                "total": len(self.items),
                "last_sync": self.last_sync,
            }
        except Exception as e:
            with self._lock:
                self.sync_error = str(e)
                self.sync_progress = f"Ошибка: {e}"
            return {"ok": False, "error": str(e)}
        finally:
            with self._lock:
                self.sync_running = False

    def sync_status(self) -> dict[str, Any]:
        with self._lock:
            return {
                "running": self.sync_running,
                "progress": self.sync_progress,
                "error": self.sync_error,
                "done": self.sync_done_count,
                "total": self.sync_total_count,
                "last_sync": self.last_sync,
                "cachedCount": len(self.items),
            }

    def query(self, params: dict[str, list[str]]) -> dict[str, Any]:
        def pget(key: str, default: str = "") -> str:
            vals = params.get(key)
            return vals[0].strip() if vals else default

        q = pget("q").lower()
        stype = pget("type")
        status = pget("status")
        only_active = pget("only_active") in ("1", "true", "yes")
        region = pget("region")
        category = pget("category")
        price_min_s = pget("price_min")
        price_max_s = pget("price_max")
        hide_other = pget("hide_other") in ("1", "true", "yes")
        with_link = pget("with_link") in ("1", "true", "yes")
        ids_param = pget("ids")
        sort_by = pget("sort", "newest")
        try:
            offset = max(0, int(pget("offset", "0")))
        except ValueError:
            offset = 0
        try:
            limit = min(200, max(1, int(pget("limit", "30"))))
        except ValueError:
            limit = 30

        id_filter: set[str] | None = None
        if ids_param is not None and "ids" in params:
            id_filter = {x.strip() for x in ids_param.split(",") if x.strip()}

        price_min = None
        price_max = None
        try:
            if price_min_s:
                price_min = float(price_min_s.replace(" ", "").replace(",", "."))
        except ValueError:
            pass
        try:
            if price_max_s:
                price_max = float(price_max_s.replace(" ", "").replace(",", "."))
        except ValueError:
            pass

        reg_int = int(region) if region.isdigit() else None
        cat_int = int(category) if category.isdigit() else None

        q_tokens = [t for t in re.split(r"\s+", q) if t] if q else []

        with self._lock:
            self._refresh_statuses()
            pool = list(self.items.values())

        matched: list[dict[str, Any]] = []
        for it in pool:
            if id_filter is not None and it["uid"] not in id_filter:
                continue
            if stype and stype != "all" and it["type"] != stype:
                continue
            if only_active and not it["isActive"]:
                continue
            if status and status != "all" and it["status"] != status:
                continue
            if reg_int is not None and it.get("regionId") != reg_int:
                continue
            if cat_int is not None and cat_int not in (it.get("categoryIds") or []):
                continue
            if hide_other and (it.get("categoryIds") == [173]):
                continue
            if with_link and not it.get("hasDirectLink"):
                continue

            # Price check against minLotPrice or totalPrice
            eff_price = it.get("minLotPrice")
            if eff_price is None:
                eff_price = it.get("totalPrice")
            if price_min is not None:
                if eff_price is None or eff_price < price_min:
                    # Also allow if any lot matches
                    if not any((l.get("startPrice") or 0) >= price_min for l in it.get("lots") or []):
                        continue
            if price_max is not None:
                if eff_price is None or eff_price > price_max:
                    if not any(l.get("startPrice") is not None and l["startPrice"] <= price_max for l in it.get("lots") or []):
                        continue

            if q_tokens:
                blob = it.get("search", "")
                if not all(tok in blob for tok in q_tokens):
                    continue

            matched.append(it)

        def sort_key(it: dict[str, Any]) -> Any:
            if sort_by == "soonest":
                dt = it.get("acceptTo") or it.get("tradeDate") or "9999-12-31"
                # Active items first
                return (0 if it["isActive"] else 1, dt if it["isActive"] else "9999", -(int(it["id"])))
            if sort_by == "price_asc":
                p = it.get("minLotPrice")
                if p is None:
                    p = it.get("totalPrice")
                return (0 if (p is not None and p > 0) else 1, p if (p is not None and p > 0) else float("inf"))
            if sort_by == "price_desc":
                p = it.get("totalPrice")
                if p is None:
                    p = it.get("maxLotPrice")
                return (0 if p is not None else 1, -(p or 0))
            if sort_by == "lots_desc":
                return (-(it.get("lotsCount") or 0), -(int(it["id"])))
            # default: newest published first
            return (it.get("published") or "", int(it["id"]))

        reverse = sort_by == "newest"
        matched.sort(key=sort_key, reverse=reverse)

        total = len(matched)
        page_items = [make_list_summary(it) for it in matched[offset : offset + limit]]
        return {
            "total": total,
            "offset": offset,
            "limit": limit,
            "items": page_items,
            "full_matched": matched,  # used internally for export
        }

    def stats(self) -> dict[str, Any]:
        with self._lock:
            self._refresh_statuses()
            pool = list(self.items.values())
            last_sync = self.last_sync
            total_remote = dict(self.total_remote)

        by_type: dict[str, dict[str, int]] = {}
        for t in ("online", "auction", "direct"):
            by_type[t] = {"total": 0, "active": 0}
        by_region: dict[int, int] = {}
        by_category: dict[int, int] = {}
        by_status: dict[str, int] = {}
        active_count = 0
        total_lots = 0
        active_lots = 0

        for it in pool:
            t = it["type"]
            if t in by_type:
                by_type[t]["total"] += 1
                if it["isActive"]:
                    by_type[t]["active"] += 1
            st = it["status"]
            by_status[st] = by_status.get(st, 0) + 1
            lc = it.get("lotsCount") or len(it.get("lots") or [])
            total_lots += lc
            if it["isActive"]:
                active_count += 1
                active_lots += lc
                rid = it.get("regionId")
                if rid:
                    by_region[rid] = by_region.get(rid, 0) + 1
                for cid in set(it.get("categoryIds") or []):
                    by_category[cid] = by_category.get(cid, 0) + 1

        # Top cheapest active direct sales
        cheap_direct = sorted(
            [
                it for it in pool
                if it["type"] == "direct" and it["isActive"] and (it.get("minLotPrice") or 0) > 0
            ],
            key=lambda x: x["minLotPrice"],
        )[:5]

        # Nearest deadlines
        soonest = sorted(
            [
                it for it in pool
                if it["isActive"] and it["type"] in ("online", "auction") and (it.get("acceptTo") or it.get("tradeDate"))
            ],
            key=lambda x: x.get("acceptTo") or x.get("tradeDate") or "9999",
        )[:5]

        return {
            "cachedTotal": len(pool),
            "activeTotal": active_count,
            "totalLots": total_lots,
            "activeLots": active_lots,
            "lastSync": last_sync,
            "remoteTotal": total_remote,
            "byType": by_type,
            "byStatus": by_status,
            "byRegion": [
                {"id": rid, "name": REGION_SHORT.get(rid, str(rid)), "count": cnt}
                for rid, cnt in sorted(by_region.items(), key=lambda x: -x[1])
            ],
            "byCategory": [
                {"id": cid, "name": CATEGORIES.get(cid, "Иное"), "count": cnt}
                for cid, cnt in sorted(by_category.items(), key=lambda x: -x[1])
            ],
            "cheapDirect": [make_list_summary(it) for it in cheap_direct],
            "soonest": [make_list_summary(it) for it in soonest],
            "regions": [{"id": k, "name": v} for k, v in REGION_SHORT.items()],
            "categories": [{"id": k, "name": v} for k, v in CATEGORIES.items()],
        }

    def get_item(self, uid: str, client: BankrotClient | None = None) -> dict[str, Any] | None:
        with self._lock:
            it = self.items.get(uid)
            if not it:
                return None
            needs_lazy = not it.get("detailLoaded", True)
            sale_type = it["type"]
            msg_id = it["id"]
            list_status = it.get("listStatus")
            has_result = it.get("hasResult")
            lots_count = it.get("lotsCount")
            region_id = it.get("regionId")
            trade_date = it.get("tradeDate")
            accept_from = it.get("acceptFrom")
            accept_to = it.get("acceptTo")
            total_price = it.get("totalPrice")
            min_price = it.get("minPrice")
            debtor_id = it.get("debtorId")
            debtor_name = it.get("debtorName")
            manager_id = it.get("managerId")
            manager_name = it.get("managerName")
            published = it.get("published")
            result_url = it.get("resultUrl")

        if needs_lazy and client is not None:
            try:
                det = client.get_json(f"/messages/{msg_id}")
                synth_summary = {
                    "id": msg_id,
                    "status": list_status,
                    "resultMessage": {"id": 1} if has_result else None,
                    "lotsCount": lots_count,
                    "region": region_id,
                    "date": trade_date,
                    "acceptingApplications": {"from": accept_from, "to": accept_to},
                    "price": total_price,
                    "initialPrice": total_price,
                    "minimalPrice": min_price,
                    "debtor": {"id": debtor_id, "value": debtor_name},
                    "manager": {"id": manager_id, "value": manager_name},
                    "message": {"published": published},
                }
                enriched = normalize_listing(sale_type, synth_summary, det)
                if result_url and not enriched.get("resultUrl"):
                    enriched["resultUrl"] = result_url
                with self._lock:
                    self.items[uid] = enriched
                self.save()
                it = enriched
            except Exception as e:
                print(f"[warn] lazy fetch failed for {uid}: {e}", file=sys.stderr)

        with self._lock:
            it = self.items.get(uid)
            if not it:
                return None
            return {k: v for k, v in it.items() if k != "search"}


def build_export_bytes(items: list[dict[str, Any]]) -> tuple[bytes, str, str]:
    """Строит .xlsx через openpyxl (или .csv в качестве запасного варианта)."""
    headers = [
        "Тип",
        "Статус",
        "Дата публикации",
        "Приём заявок до",
        "Дата торгов",
        "Регион",
        "Категория",
        "Наименование лота",
        "Начальная цена (BYN)",
        "Мин. цена (BYN)",
        "Задаток (BYN)",
        "Адрес имущества",
        "Площадка",
        "Ссылка на лот",
        "Должник",
        "УНП",
        "Управляющий",
        "Телефон",
        "Email",
        "Ссылка ЕГРСБ",
    ]

    rows: list[list[Any]] = []
    for it in items:
        phones = ", ".join(it.get("contacts", {}).get("phones") or [])
        emails = ", ".join(it.get("contacts", {}).get("emails") or [])
        lots = it.get("lots") or [None]
        for lot in lots:
            if lot:
                rows.append([
                    it["typeLabel"],
                    it["statusLabel"],
                    (it.get("published") or "")[:10],
                    (it.get("acceptTo") or "")[:16].replace("T", " "),
                    (it.get("tradeDate") or "")[:16].replace("T", " "),
                    it["regionName"],
                    lot.get("categoryName") or "",
                    lot.get("name") or "",
                    lot.get("startPrice"),
                    lot.get("minimalPrice"),
                    lot.get("deposit"),
                    lot.get("address") or "",
                    it.get("platform") or lot.get("domain") or "",
                    lot.get("link") or "",
                    it["debtorName"],
                    it.get("debtorUnp") or "",
                    it["managerName"],
                    phones,
                    emails,
                    it["siteUrl"],
                ])
            else:
                rows.append([
                    it["typeLabel"],
                    it["statusLabel"],
                    (it.get("published") or "")[:10],
                    (it.get("acceptTo") or "")[:16].replace("T", " "),
                    (it.get("tradeDate") or "")[:16].replace("T", " "),
                    it["regionName"],
                    ", ".join(it.get("categoryNames") or []),
                    it["title"],
                    it.get("totalPrice"),
                    it.get("minPrice"),
                    it.get("deposit"),
                    it.get("city") or "",
                    it.get("platform") or "",
                    "",
                    it["debtorName"],
                    it.get("debtorUnp") or "",
                    it["managerName"],
                    phones,
                    emails,
                    it["siteUrl"],
                ])

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter

        wb = Workbook()
        ws = wb.active
        ws.title = "Лоты ЕГРСБ"

        header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=10)
        ws.append(headers)
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws.row_dimensions[1].height = 28
        link_font = Font(color="1D4ED8", underline="single", size=10)

        for r_idx, row in enumerate(rows, start=2):
            ws.append(row)
            for c_idx in (9, 10, 11):
                cell = ws.cell(row=r_idx, column=c_idx)
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "#,##0.00"
            for c_idx in (14, 20):
                cell = ws.cell(row=r_idx, column=c_idx)
                if isinstance(cell.value, str) and cell.value.startswith(("http://", "https://")):
                    cell.hyperlink = cell.value
                    cell.font = link_font

        widths = [18, 15, 13, 16, 16, 16, 20, 48, 16, 16, 15, 36, 16, 24, 28, 13, 28, 19, 24, 24]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"

        buf = io.BytesIO()
        wb.save(buf)
        stamp = now_by().strftime("%Y-%m-%d")
        return buf.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", f"egrsb_lots_{stamp}.xlsx"
    except ImportError:
        buf_s = io.StringIO()
        writer = csv.writer(buf_s, delimiter=";")
        writer.writerow(headers)
        writer.writerows(rows)
        stamp = now_by().strftime("%Y-%m-%d")
        return ("\ufeff" + buf_s.getvalue()).encode("utf-8"), "text/csv; charset=utf-8", f"egrsb_lots_{stamp}.csv"


class DirectStore:
    """Компактное хранилище позиций из прайс-файлов и API прямых продаж."""
    def __init__(self) -> None:
        self.path = DATA_DIR / "direct_items_compact.json"
        self.loaded = False
        self.data: dict[str, Any] = {}
        self.cat_counts: list[int] = []
        self.reg_counts: list[int] = []
        self.src_counts: list[int] = []
        self.search_blobs: list[str] = []

    def ensure(self) -> None:
        if self.loaded or not self.path.exists():
            return
        self.loaded = True
        d = json.loads(self.path.read_text(encoding="utf-8"))
        self.data = d
        self.cat_counts = [0] * len(d.get("cats", []))
        self.reg_counts = [0] * len(d.get("regs", []))
        self.src_counts = [0] * len(d.get("srcs", []))
        anns = d.get("anns", [])
        files = d.get("files", [])
        blobs = []
        for rw in d.get("rows", []):
            ci, nm, _up, _tp, _qt, _un, _ni, si, fi, ai = rw
            if 0 <= ci < len(self.cat_counts):
                self.cat_counts[ci] += 1
            if 0 <= ai < len(anns):
                ri = anns[ai][1]
                if 0 <= ri < len(self.reg_counts):
                    self.reg_counts[ri] += 1
                debtor = anns[ai][2]
            else:
                debtor = ""
            if 0 <= si < len(self.src_counts):
                self.src_counts[si] += 1
            fname = files[fi] if 0 <= fi < len(files) else ""
            blobs.append(f"{nm} {debtor} {fname}".lower())
        self.search_blobs = blobs

    def meta(self) -> dict[str, Any]:
        self.ensure()
        d = self.data
        return {
            "generatedAt": d.get("generatedAt", ""),
            "announcementsCount": d.get("announcementsCount", 0),
            "filesTotal": d.get("filesTotal", 0),
            "filesParsedOk": d.get("filesParsedOk", 0),
            "totalItems": len(d.get("rows", [])),
            "categories": [{"id": i, "name": n, "count": self.cat_counts[i]} for i, n in enumerate(d.get("cats", [])) if self.cat_counts[i] > 0],
            "regions": [{"id": i, "name": n, "count": self.reg_counts[i]} for i, n in enumerate(d.get("regs", [])) if n and self.reg_counts[i] > 0],
            "sources": [{"id": i, "name": n, "count": self.src_counts[i]} for i, n in enumerate(d.get("srcs", [])) if self.src_counts[i] > 0],
        }

    def query(self, params: dict[str, list[str]]) -> dict[str, Any]:
        self.ensure()
        d = self.data
        rows = d.get("rows", [])
        anns = d.get("anns", [])
        cats = d.get("cats", [])
        regs = d.get("regs", [])
        srcs = d.get("srcs", [])
        files = d.get("files", [])
        notes = d.get("notes", [])

        q = (params.get("q") or [""])[0].strip().lower()
        tokens = [t for t in q.split() if t]
        cat_s = (params.get("category") or [""])[0].strip()
        reg_s = (params.get("region") or [""])[0].strip()
        src_grp = (params.get("src") or ["all"])[0].strip()
        sort_by = (params.get("sort") or ["price_asc"])[0].strip()
        pmin_s = (params.get("price_min") or [""])[0].strip().replace(" ", "").replace(",", ".")
        pmax_s = (params.get("price_max") or [""])[0].strip().replace(" ", "").replace(",", ".")
        offset = max(0, int((params.get("offset") or ["0"])[0] or 0))
        limit = min(5000, max(1, int((params.get("limit") or ["40"])[0] or 40)))

        cat_f = int(cat_s) if cat_s.isdigit() else -1
        reg_f = int(reg_s) if reg_s.isdigit() else -1
        try:
            pmin = float(pmin_s) if pmin_s else None
        except ValueError:
            pmin = None
        try:
            pmax = float(pmax_s) if pmax_s else None
        except ValueError:
            pmax = None

        matched_idxs = []
        for i, rw in enumerate(rows):
            if cat_f >= 0 and rw[0] != cat_f:
                continue
            ai = rw[9]
            if reg_f >= 0 and (ai < 0 or ai >= len(anns) or anns[ai][1] != reg_f):
                continue
            if src_grp and src_grp != "all":
                sn = srcs[rw[7]] if 0 <= rw[7] < len(srcs) else ""
                if src_grp == "api" and "API" not in sn:
                    continue
                if src_grp == "office" and sn not in ("XLSX", "XLS", "DOCX"):
                    continue
                if src_grp == "pdf" and not (sn.startswith("PDF") and "OCR" not in sn):
                    continue
                if src_grp == "ocr" and "OCR" not in sn:
                    continue
            p = rw[2]
            if pmin is not None and (p is None or p < pmin):
                continue
            if pmax is not None and (p is None or p > pmax):
                continue
            if tokens:
                blob = self.search_blobs[i]
                if not all(t in blob for t in tokens):
                    continue
            matched_idxs.append(i)

        if sort_by == "price_desc":
            matched_idxs.sort(key=lambda i: (rows[i][2] is None or rows[i][2] <= 0, -(rows[i][2] or 0), rows[i][1].lower()))
        elif sort_by == "name":
            matched_idxs.sort(key=lambda i: rows[i][1].lower())
        else:
            matched_idxs.sort(key=lambda i: (rows[i][2] is None or rows[i][2] <= 0, rows[i][2] or 0, rows[i][1].lower()))

        out = []
        for i in matched_idxs[offset:offset + limit]:
            ci, nm, up, tp, qt, un, ni, si, fi, ai = rows[i]
            a = anns[ai] if 0 <= ai < len(anns) else ["", 0, "", "", "", "", "", ""]
            out.append({
                "category": cats[ci] if 0 <= ci < len(cats) else "Иное",
                "name": nm,
                "unitPrice": up,
                "totalPrice": tp,
                "qty": qt,
                "unit": un,
                "priceNote": notes[ni] if 0 <= ni < len(notes) else "",
                "source": srcs[si] if 0 <= si < len(srcs) else "",
                "fileName": files[fi] if 0 <= fi < len(files) else "",
                "uid": a[0],
                "region": regs[a[1]] if 0 <= a[1] < len(regs) else "",
                "debtor": a[2],
                "manager": a[3],
                "phone": a[4],
                "email": a[5],
                "published": a[6],
                "siteUrl": a[7],
            })
        return {"total": len(matched_idxs), "offset": offset, "limit": limit, "items": out}


CLIENT = BankrotClient()
STORE = DataStore()
DIRECT = DirectStore()


class AppHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, format: str, *args: Any) -> None:
        # Compact access log
        sys.stdout.write(f"[{now_by().strftime('%H:%M:%S')}] {format % args}\n")
        sys.stdout.flush()

    def send_json(self, payload: Any, status: int = 200) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(data)

    def send_bytes(self, data: bytes, ctype: str, extra_headers: dict[str, str] | None = None, status: int = 200) -> None:
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def do_OPTIONS(self) -> None:
        self.send_response(HTTPStatus.NO_CONTENT)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        params = urllib.parse.parse_qs(parsed.query, keep_blank_values=True)

        if path == "/api/listings":
            res = STORE.query(params)
            res.pop("full_matched", None)
            self.send_json(res)
            return

        if path.startswith("/api/listings/"):
            uid = urllib.parse.unquote(path[len("/api/listings/"):])
            item = STORE.get_item(uid, client=CLIENT)
            if not item:
                self.send_json({"error": "Объявление не найдено"}, status=404)
                return
            self.send_json(item)
            return

        if path == "/api/stats":
            self.send_json(STORE.stats())
            return

        if path == "/api/sync/status":
            self.send_json(STORE.sync_status())
            return

        if path == "/api/direct-items/meta":
            self.send_json(DIRECT.meta())
            return

        if path == "/api/direct-items":
            self.send_json(DIRECT.query(params))
            return

        if path == "/api/direct-items/export.xlsx":
            ep = dict(params)
            ep["offset"] = ["0"]
            ep["limit"] = ["5000"]
            items = DIRECT.query(ep)["items"]
            from openpyxl import Workbook
            from openpyxl.styles import Alignment, Font, PatternFill
            from openpyxl.utils import get_column_letter
            wb = Workbook()
            ws = wb.active
            ws.title = "Прямые позиции"
            hdrs = ["Категория", "Наименование", "Цена за ед. (BYN)", "Кол-во", "Ед. изм.", "Сумма строки (BYN)", "Откуда цена", "Регион", "Должник", "Управляющий", "Телефон", "Источник", "Файл", "Дата публ.", "Ссылка ЕГРСБ"]
            ws.append(hdrs)
            hfill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
            hfont = Font(color="FFFFFF", bold=True, size=10)
            for ci in range(1, len(hdrs) + 1):
                c = ws.cell(1, ci)
                c.fill = hfill
                c.font = hfont
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for ri, it in enumerate(items, 2):
                ws.append([it["category"], it["name"], it["unitPrice"], it["qty"], it["unit"], it["totalPrice"], it["priceNote"], it["region"], it["debtor"], it["manager"], it["phone"], it["source"], it["fileName"], it["published"], it["siteUrl"]])
                if isinstance(it["unitPrice"], (int, float)):
                    ws.cell(ri, 3).number_format = "#,##0.00"
                if isinstance(it["totalPrice"], (int, float)):
                    ws.cell(ri, 6).number_format = "#,##0.00"
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = f"A1:{get_column_letter(len(hdrs))}{len(items)+1}"
            buf = io.BytesIO()
            wb.save(buf)
            stamp = now_by().strftime("%Y-%m-%d")
            self.send_bytes(buf.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", {"Content-Disposition": f'attachment; filename="egrsb_direct_items_{stamp}.xlsx"', "Cache-Control": "no-store"})
            return

        if path in ("/api/export.xlsx", "/api/export"):
            export_params = dict(params)
            export_params["offset"] = ["0"]
            export_params["limit"] = ["5000"]
            res = STORE.query(export_params)
            data, ctype, fname = build_export_bytes(res["full_matched"])
            self.send_bytes(
                data,
                ctype,
                extra_headers={
                    "Content-Disposition": f"attachment; filename=\"{fname}\"",
                    "Cache-Control": "no-store",
                },
            )
            return

        if path.startswith("/api/file/"):
            doc_id_str = path[len("/api/file/"):]
            if not doc_id_str.isdigit():
                self.send_json({"error": "Неверный ID файла"}, status=400)
                return
            place_str = (params.get("place") or ["1"])[0]
            place = int(place_str) if place_str.isdigit() else 1
            raw_name = (params.get("name") or [f"document_{doc_id_str}"])[0]
            safe_name = os.path.basename(raw_name).replace('"', "").replace("\r", "").replace("\n", "") or f"doc_{doc_id_str}"
            try:
                remote = CLIENT.open_file(int(doc_id_str), place)
                with remote:
                    body = remote.read()
                    ctype = remote.headers.get("Content-Type") or "application/octet-stream"
                encoded_name = urllib.parse.quote(safe_name)
                ascii_name = re.sub(r"[^A-Za-z0-9._-]", "_", safe_name) or f"doc_{doc_id_str}"
                self.send_bytes(
                    body,
                    ctype,
                    extra_headers={
                        "Content-Disposition": f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{encoded_name}",
                        "Cache-Control": "private, max-age=3600",
                    },
                )
            except Exception as e:
                self.send_json({"error": f"Не удалось скачать файл: {e}"}, status=502)
            return

        # Static PWA files
        self.serve_static(path)

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/api/sync":
            length = int(self.headers.get("Content-Length") or 0)
            body = {}
            if length > 0:
                try:
                    body = json.loads(self.rfile.read(length).decode("utf-8"))
                except Exception:
                    body = {}
            force = bool(body.get("force", False))
            mode = body.get("mode", "quick")
            if mode == "deep":
                limits = {"online": 150, "auction": 100, "direct": 120}
            else:
                limits = {"online": 60, "auction": 40, "direct": 50}

            if STORE.sync_status()["running"]:
                self.send_json({"started": False, "status": STORE.sync_status()})
                return

            t = threading.Thread(target=STORE.sync, args=(CLIENT, limits, force), daemon=True)
            t.start()
            time.sleep(0.05)
            self.send_json({"started": True, "status": STORE.sync_status()}, status=202)
            return

        self.send_json({"error": "Not found"}, status=404)

    def serve_static(self, req_path: str) -> None:
        rel = req_path.lstrip("/")
        if not rel or rel == "/":
            rel = "index.html"
        target = (STATIC_DIR / rel).resolve()
        if not str(target).startswith(str(STATIC_DIR.resolve())) or not target.is_file():
            # SPA fallback for routes without file extension
            if "." not in Path(rel).name:
                target = STATIC_DIR / "index.html"
            else:
                self.send_json({"error": "Not found"}, status=404)
                return

        mime, _ = mimetypes.guess_type(str(target))
        if target.suffix == ".webmanifest" or target.name == "manifest.json":
            mime = "application/manifest+json; charset=utf-8"
        elif target.suffix == ".js":
            mime = "application/javascript; charset=utf-8"
        elif target.suffix == ".css":
            mime = "text/css; charset=utf-8"
        elif target.suffix == ".html":
            mime = "text/html; charset=utf-8"
        elif not mime:
            mime = "application/octet-stream"

        data = target.read_bytes()
        cache = "no-cache" if target.name in ("index.html", "sw.js", "manifest.json", "styles.css", "app.js") else "public, max-age=3600"
        extra = {"Cache-Control": cache}
        if target.name == "sw.js":
            extra["Service-Worker-Allowed"] = "/"
        self.send_bytes(data, mime, extra_headers=extra)


def main() -> None:
    parser = argparse.ArgumentParser(description="ЕГРСБ Имущество — PWA сервер")
    parser.add_argument("--host", default=os.environ.get("HOST", "0.0.0.0"))
    parser.add_argument("--port", type=int, default=int(os.environ.get("PORT", "8000")))
    parser.add_argument("--sync-only", action="store_true", help="Только обновить кэш и выйти")
    parser.add_argument("--deep", action="store_true", help="Расширенная загрузка объявлений")
    args = parser.parse_args()

    if args.sync_only:
        limits = {"online": 150, "auction": 100, "direct": 120} if args.deep else {"online": 60, "auction": 40, "direct": 50}
        res = STORE.sync(CLIENT, limits=limits, force=False, verbose=True)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    if not STORE.items:
        print("[init] Кэш пуст — запускаю первичную фоновую загрузку из ЕГРСБ…")
        threading.Thread(
            target=STORE.sync,
            args=(CLIENT, {"online": 60, "auction": 40, "direct": 50}, False, True),
            daemon=True,
        ).start()

    server = ThreadingHTTPServer((args.host, args.port), AppHandler)
    print(f"[ready] ЕГРСБ Имущество запущен: http://{args.host}:{args.port} (кэш: {len(STORE.items)} объявл.)")
    sys.stdout.flush()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n[stop] Остановка сервера…")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
