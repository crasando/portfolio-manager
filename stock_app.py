"""
내 포트폴리오 매니저 (Windows 데스크톱 앱)
여러 개의 포트폴리오에 주식 / ETF / 금 / 채권을 한국·미국 시장으로 구분해 관리하고,
지연 시세로 손익과 배당을 확인합니다.
데이터는 설치폴더\\DB\\portfolio.db 에 저장됩니다.
"""
import csv
import html
import io
import json
import math
import os
import re
import shutil
import sqlite3
import sys
import time
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta, timezone
from datetime import time as dtime

from PySide6.QtCharts import (QBarCategoryAxis, QBarSet, QChart, QChartView, QDateTimeAxis,
                              QLineSeries, QPieSeries, QPieSlice, QStackedBarSeries, QValueAxis)
from PySide6.QtCore import QByteArray, QDateTime, Qt, QThread, QTimer, Signal
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QFileDialog, QMenu, QProgressBar,
                               QSpinBox)
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import (
    QApplication, QComboBox, QDialog, QDialogButtonBox, QDoubleSpinBox,
    QFormLayout, QHBoxLayout, QHeaderView, QInputDialog, QLabel, QLineEdit, QMainWindow,
    QMessageBox, QPushButton, QSplitter, QTableWidget, QTableWidgetItem,
    QTabWidget, QVBoxLayout, QWidget,
)

# 1. 프로그램이 PyInstaller로 빌드된 엑셀(.exe) 실행 파일인지, 일반 파이썬 실행인지 판별
if getattr(sys, 'frozen', False):
    # .exe로 빌드된 경우: 실행 파일이 위치한 폴더 기준
    base_dir = os.path.dirname(sys.executable)
else:
    # 파이썬 스크립트로 직접 실행하는 경우: 현재 스크립트 파일이 위치한 폴더 기준
    base_dir = os.path.dirname(os.path.abspath(__file__))

# 2~3. 설치 폴더 안의 'DB' 폴더를 쓰되, 쓰기 권한이 없으면(예: Program Files) 내 계정 폴더로 대체
def _pick_app_dir():
    import tempfile

    candidates = [
        os.path.join(base_dir, "DB"),
        os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"),
                     "PortfolioManager"),
    ]
    for d in candidates:
        try:
            os.makedirs(d, exist_ok=True)
            probe = os.path.join(d, ".write_test")
            with open(probe, "w") as f:
                f.write("ok")
            os.remove(probe)
            return d
        except Exception:
            continue
    return tempfile.gettempdir()


APP_DIR = _pick_app_dir()

# 4. 최종 DB 파일 경로 설정 (DB/portfolio.db)
DB_PATH = os.path.join(APP_DIR, "portfolio.db")

CATS = ["주식", "ETF/ETN", "금", "채권", "현금/기타"]
MARKETS = ["한국", "미국", "기타"]
UP, DOWN = QColor("#d32f2f"), QColor("#1976d2")  # 상승 빨강 / 하락 파랑
PALETTE = ["#4E79A7", "#F28E2B", "#E15759", "#76B7B2", "#59A14F", "#EDC948",
           "#B07AA1", "#FF9DA7", "#9C755F", "#BAB0AC", "#1F77B4", "#D62728"]
UA = {"User-Agent": "Mozilla/5.0"}

SCHEMA = """
CREATE TABLE IF NOT EXISTS portfolios(
  id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT);
CREATE TABLE IF NOT EXISTS holdings(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  category TEXT, market TEXT, name TEXT, ticker TEXT, currency TEXT,
  qty REAL, avg REAL, manual_price REAL, portfolio_id INTEGER, sort INTEGER,
  note TEXT, target REAL, stop REAL);
CREATE TABLE IF NOT EXISTS asset_history(
  date TEXT, pf INTEGER, total REAL, invested REAL, fx REAL, PRIMARY KEY(date, pf));
CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT);
"""


# ---------------- 저장소 ----------------
class DB:
    def __init__(self):
        self.c = sqlite3.connect(DB_PATH)
        self.c.row_factory = sqlite3.Row
        self.c.executescript(SCHEMA)
        # 예전 버전 DB 이전: 포트폴리오 구분 칸을 추가하고 기존 종목을 첫 포트폴리오로 묶음
        cols = [r["name"] for r in self.q("PRAGMA table_info(holdings)")]
        if "portfolio_id" not in cols:
            try:
                shutil.copy(DB_PATH, DB_PATH + ".bak")  # 만약을 위한 백업
            except Exception:
                pass
            self.c.execute("ALTER TABLE holdings ADD COLUMN portfolio_id INTEGER")
        if "sort" not in cols:  # 사용자 지정 순서
            self.c.execute("ALTER TABLE holdings ADD COLUMN sort INTEGER")
        for col, typ in (("note", "TEXT"), ("target", "REAL"), ("stop", "REAL")):
            if col not in cols:  # 메모 · 목표가 · 손절가
                self.c.execute(f"ALTER TABLE holdings ADD COLUMN {col} {typ}")
        self.c.execute("UPDATE holdings SET sort=id WHERE sort IS NULL")
        if not self.q("SELECT id FROM portfolios"):
            self.c.execute("INSERT INTO portfolios(name) VALUES('내 포트폴리오')")
        first = self.q("SELECT id FROM portfolios ORDER BY id LIMIT 1")[0]["id"]
        self.c.execute("UPDATE holdings SET portfolio_id=? WHERE portfolio_id IS NULL", (first,))
        self.c.commit()

    def q(self, sql, args=()):
        return self.c.execute(sql, args).fetchall()

    def x(self, sql, args=()):
        self.c.execute(sql, args)
        self.c.commit()

    def get_setting(self, key, default=""):
        r = self.q("SELECT value FROM settings WHERE key=?", (key,))
        return r[0]["value"] if r else default

    def set_setting(self, key, value):
        self.x("INSERT OR REPLACE INTO settings(key,value) VALUES(?,?)", (key, value))


# ---------------- 시세 ----------------
def yahoo_quote(ticker):
    """야후 파이낸스 지연 시세 + 최근 2년 배당 기록 + 52주·기간 수익률.
    반환: (가격 또는 None, [(배당락일, 주당 배당금), ...], 통계 dict, [(날짜, 종가), ...])"""
    try:
        url = ("https://query1.finance.yahoo.com/v8/finance/chart/"
               + urllib.parse.quote(ticker) + "?range=2y&interval=1d&events=div")
        with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=15) as r:
            res = json.load(r)["chart"]["result"][0]
    except Exception:
        return None, [], {}, []
    price = None
    try:
        price = res["meta"].get("regularMarketPrice")
        if not price:
            closes = [c for c in res["indicators"]["quote"][0]["close"] if c is not None]
            price = closes[-1]
        price = float(price)
    except Exception:
        price = None
    divs = []
    try:
        for d in (res.get("events", {}).get("dividends", {})).values():
            day = datetime.fromtimestamp(d["date"], timezone.utc).strftime("%Y-%m-%d")
            divs.append((day, float(d["amount"])))
    except Exception:
        pass
    stats = {}
    try:  # 52주 최고/최저, 1개월·6개월·1년 수익률 (이미 받은 일별 종가로 계산)
        pts = [(t, c) for t, c in zip(res.get("timestamp") or [],
                                      res["indicators"]["quote"][0]["close"]) if c is not None]
        if pts:
            last_ts = pts[-1][0]
            last = price or pts[-1][1]
            yr = [c for t, c in pts if t >= last_ts - 365 * 86400] + [last]
            stats["hi52"], stats["lo52"] = max(yr), min(yr)

            def back(days):
                prev = [c for t, c in pts if t <= last_ts - days * 86400]
                return (last / prev[-1] - 1) * 100 if prev and prev[-1] else None

            stats["ret1m"], stats["ret6m"], stats["ret1y"] = back(30), back(182), back(365)
    except Exception:
        stats = {}
    series = []
    try:  # 위험·벤치마크 계산용 일별 종가 (최근 약 1년)
        pts = [(t, c) for t, c in zip(res.get("timestamp") or [],
                                      res["indicators"]["quote"][0]["close"]) if c is not None]
        by_day = {}
        for t, c in pts[-262:]:
            by_day[datetime.fromtimestamp(t, timezone.utc).strftime("%Y-%m-%d")] = float(c)
        series = sorted(by_day.items())
    except Exception:
        series = []
    return price, sorted(divs), stats, series


def yahoo_price(ticker):
    return yahoo_quote(ticker)[0]


def sheet_prices(url):
    """게시된 구글 시트(CSV): A열=티커, C열=가격."""
    out = {}
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=10) as r:
            text = r.read().decode("utf-8-sig")
        for row in list(csv.reader(io.StringIO(text)))[1:]:
            if len(row) >= 3:
                try:
                    out[row[0].strip()] = float(row[2].replace(",", ""))
                except ValueError:
                    pass
    except Exception:
        pass
    return out


KR_CODE = r"(?=[0-9A-Z]*\d)[0-9A-Z]{6}"  # 한국 종목 코드: 6자리 (숫자, 일부 ETF는 영문 섞임)


def _naver_items(q):
    """네이버 증권 검색 자동완성 원본 결과 (공개 JSON 주소). 실패하면 []."""
    try:
        url = ("https://m.stock.naver.com/front-api/search/autoComplete?"
               + urllib.parse.urlencode(
                   {"query": q, "target": "stock,index,marketindicator,coin,ipo"}))
        with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=10) as r:
            return (json.load(r).get("result") or {}).get("items") or []
    except Exception:
        return []


def _naver_front(q):
    """한국 종목: [(코드, 이름, 시장이름), ...]"""
    out = []
    for it in _naver_items(q):
        code = str(it.get("code") or "").upper()
        path = str(it.get("url") or "")
        if re.fullmatch(KR_CODE, code) and (not path or "/domestic/" in path):
            out.append((code, it.get("name"), str(it.get("typeName") or "")))
    return out


US_SYM = r"[A-Za-z]{1,5}([.\-][A-Za-z])?"  # 미국 티커 모양 (예: AAPL, BRK.B)


def _naver_world(q):
    """해외(미국) 종목 후보: [(티커 후보, 이름), ...] — 한글 이름(예: 애플)도 찾아요."""
    out, seen = [], set()
    for it in _naver_items(q):
        if "/worldstock/" not in str(it.get("url") or ""):
            continue
        base = str(it.get("reutersCode") or "").split(".")[0].upper()
        code = str(it.get("code") or "").upper()
        for sym in (base, code):
            if sym and re.fullmatch(US_SYM, sym) and sym not in seen:
                seen.add(sym)
                out.append((sym, it.get("name")))
    return out


def _yahoo_search(q):
    """야후 종목 검색 (영문 이름용): [(티커, 이름), ...] 미국 상장만."""
    try:
        url = "https://query1.finance.yahoo.com/v1/finance/search?" + urllib.parse.urlencode(
            {"q": q, "quotesCount": 8, "newsCount": 0, "lang": "en-US", "region": "US"})
        with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=10) as r:
            quotes = json.load(r).get("quotes") or []
    except Exception:
        return []
    out = []
    for it in quotes:
        sym = str(it.get("symbol") or "")
        if it.get("quoteType") in ("EQUITY", "ETF") and sym and "." not in sym:
            out.append((sym.upper(), it.get("shortname") or it.get("longname")))
    return out


def resolve_us(q):
    """미국 종목 티커/이름 → (티커, 이름). 이름(한글·영문)으로도 찾아요. 못 찾으면 (None, None)."""
    q = q.strip()
    ticker_like = re.fullmatch(US_SYM, q) is not None
    if ticker_like:
        t = q.upper().replace(".", "-")  # BRK.B → BRK-B (야후 표기)
        if yahoo_price(t) is not None:
            return t, None
    seen = []
    hangul = re.search(r"[가-힣]", q) is not None
    cands = (_naver_world(q) + _yahoo_search(q)) if hangul else (_yahoo_search(q) + _naver_world(q))
    for sym, name in cands:  # 한글 이름은 네이버, 영문 이름은 야후 결과를 먼저 확인
        if sym in seen:
            continue
        seen.append(sym)
        if len(seen) > 6:
            break
        if yahoo_price(sym) is not None:  # 야후에서 실제 시세가 나오는 것만
            return sym, name
    if ticker_like:  # 시세를 못 받아도 티커로는 추가할 수 있게 (예전 동작 유지)
        return q.upper().replace(".", "-"), None
    return None, None


def _naver_legacy(q):
    """예전 자동완성 주소 (위가 안 될 때의 예비). 응답 모양이 달라도 읽도록 느슨하게 해석."""
    try:
        url = "https://ac.stock.naver.com/ac?" + urllib.parse.urlencode(
            {"q": q, "target": "stock,index,marketindicator,coin,ipo", "st": "111"})
        with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=10) as r:
            data = json.load(r)
    except Exception:
        return []

    def strings(x):
        if isinstance(x, str):
            yield x
        elif isinstance(x, list):
            for e in x:
                yield from strings(e)
        elif isinstance(x, dict):
            for e in x.values():
                yield from strings(e)

    def rows(x):
        """코드가 정확히 하나 들어 있는 가장 작은 묶음 = 종목 한 줄."""
        if isinstance(x, (list, dict)):
            codes = [t for t in strings(x) if re.fullmatch(KR_CODE, t)]
            if len(codes) == 1:
                yield x
            elif len(codes) > 1:
                for e in (x.values() if isinstance(x, dict) else x):
                    yield from rows(e)

    skip = {"KOSPI", "KOSDAQ", "KONEX", "KR", "stock", "STOCK", "ETF", "ETN"}
    root = data.get("items", data) if isinstance(data, dict) else data
    out = []
    for row in rows(root):
        ss = list(strings(row))
        code = next(t for t in ss if re.fullmatch(KR_CODE, t))
        name = next((t for t in ss if t != code and t not in skip and not t.isdigit()), None)
        out.append((code, name, ""))
    return out


def naver_search(q):
    """한국 종목·ETF 이름 → (코드, 이름, 시장이름). 못 찾으면 (None, None, "")."""
    found = _naver_front(q) or _naver_legacy(q)
    if not found:
        return None, None, ""
    for item in found:  # 이름이 정확히 같은 종목 우선
        if item[1] == q:
            return item
    return found[0]


def resolve_kr(q):
    """한국 종목 코드/이름 → (티커, 이름). 못 찾으면 (None, None)."""
    q = q.strip()
    typ = ""
    if re.fullmatch(r"\d{1,6}", q):
        code, name = q.zfill(6), None
    elif re.fullmatch(r"[0-9][0-9A-Za-z]{5}", q):  # 영문이 섞인 새 코드(일부 ETF)
        code, name = q.upper(), None
    elif "." in q:
        return q.upper(), None
    else:
        code, name, typ = naver_search(q)
        if not code:
            return None, None
    order = (".KQ", ".KS") if "코스닥" in typ else (".KS", ".KQ")
    for suf in order:  # 야후에서 실제로 시세가 나오는 쪽을 선택
        if yahoo_price(code + suf) is not None:
            return code + suf, name
    return code + order[0], name


def normalize(market, q):
    q = q.strip()
    if not q:
        return "", None
    if market == "미국":
        return resolve_us(q)
    if market == "한국":
        return resolve_kr(q)
    return q, None


_UPCOMING_CACHE = {}  # {티커: (조회 시각, [(배당락일, 주당 금액 또는 None, 지급일 또는 None)])}
_PAY_LAG = {}  # {티커: 과거 '배당락일 → 지급일' 간격(일)의 중앙값}
NASDAQ_HDR = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/120.0 Safari/537.36"),
    "Accept": "application/json, text/plain, */*",
    "Origin": "https://www.nasdaq.com",
    "Referer": "https://www.nasdaq.com/",
}


def _mdy(text):
    try:
        return datetime.strptime(str(text), "%m/%d/%Y").date()
    except ValueError:
        return None


def nasdaq_upcoming(symbol):
    """미국 종목의 이미 발표된 배당 일정(오늘 이후)과, 과거 기록으로 구한 지급 간격.
    반환: ([(배당락일, 주당 금액, 지급일), ...], 지급 간격(일) 또는 None)"""
    rows = []
    for cls in ("stocks", "etf"):
        try:
            url = (f"https://api.nasdaq.com/api/quote/{urllib.parse.quote(symbol)}"
                   f"/dividends?assetclass={cls}")
            with urllib.request.urlopen(urllib.request.Request(url, headers=NASDAQ_HDR),
                                        timeout=10) as r:
                d = json.load(r)
            rows = (((d.get("data") or {}).get("dividends") or {}).get("rows")) or []
        except Exception:
            rows = []
        if rows:
            break
    out, lags = [], []
    for r in rows:
        ex, pay = _mdy(r.get("exOrEffDate")), _mdy(r.get("paymentDate"))
        if ex and pay and 0 <= (pay - ex).days <= 120:
            lags.append((ex, (pay - ex).days))
        try:
            amt = float(str(r.get("amount") or "").replace("$", "").replace(",", ""))
        except ValueError:
            continue
        if ex and ex >= date.today():
            out.append((ex.isoformat(), amt, pay.isoformat() if pay else None))
    lags.sort(key=lambda t: t[0], reverse=True)
    vals = sorted(v for _, v in lags[:8])  # 최근 8건의 중앙값
    return out, (vals[len(vals) // 2] if vals else None)


def yahoo_calendar(ys, ticker):
    """야후에 발표된 다음 배당락일/지급일 (금액은 모름 → None). 실패하면 []."""
    if not ys._get_crumb():
        return []
    try:
        url = ("https://query1.finance.yahoo.com/v10/finance/quoteSummary/"
               + urllib.parse.quote(ticker) + "?modules=calendarEvents&crumb="
               + urllib.parse.quote(ys.crumb))
        with ys.op.open(url, timeout=15) as r:
            ce = json.load(r)["quoteSummary"]["result"][0].get("calendarEvents") or {}

        def day(key):
            v = ce.get(key)
            raw = v.get("raw") if isinstance(v, dict) else None
            return datetime.fromtimestamp(raw, timezone.utc).date() if raw else None

        ex, pay = day("exDividendDate"), day("dividendDate")
        if ex and ex >= date.today():
            return [(ex.isoformat(), None, pay.isoformat() if pay else None)]
    except Exception:
        pass
    return []


def get_upcoming(ticker, ys):
    """6시간 동안은 저장해 둔 결과를 재사용 (서버에 너무 자주 묻지 않게)."""
    hit = _UPCOMING_CACHE.get(ticker)
    if hit and time.time() - hit[0] < 6 * 3600:
        return hit[1]
    rows, lag = ([], None) if ticker.endswith((".KS", ".KQ")) else nasdaq_upcoming(ticker)
    if not rows:
        rows = yahoo_calendar(ys, ticker)
    if lag is None and rows and rows[0][2]:  # 야후가 알려 준 한 건으로라도 간격을 구함
        try:
            lag = (date.fromisoformat(rows[0][2]) - date.fromisoformat(rows[0][0])).days
        except ValueError:
            lag = None
    if lag is not None:
        _PAY_LAG[ticker] = lag
    _UPCOMING_CACHE[ticker] = (time.time(), rows)
    return rows


class PriceWorker(QThread):
    done = Signal(dict, dict, dict, dict, dict)  # (시세, 배당기록, 발표 일정, 통계, 일별 종가)

    def __init__(self, tickers, sheet_url):
        super().__init__()
        self.tickers, self.sheet_url = tickers, sheet_url

    def run(self):
        sp = sheet_prices(self.sheet_url) if self.sheet_url else {}
        prices, divs, upcoming, stats, series = {}, {}, {}, {}, {}
        ys = YahooSession()
        for t in list(self.tickers) + ["KRW=X"]:
            price, d, st, ser = yahoo_quote(t)
            prices[t] = sp.get(t) or price
            divs[t] = d
            stats[t] = st
            series[t] = ser
            if t != "KRW=X":
                upcoming[t] = get_upcoming(t, ys)
                if t in _PAY_LAG:
                    stats[t]["pay_lag"] = _PAY_LAG[t]  # 지급일 추정에 쓰임
        for b in ("^GSPC", "^KS11"):  # 벤치마크: S&P500, 코스피
            series[b] = yahoo_quote(b)[3]
        self.done.emit(prices, divs, upcoming, stats, series)


def _num(x):
    """'15.20배', '1,234원', 'N/A' 같은 글자에서 숫자만 뽑기."""
    if x is None:
        return None
    m = re.search(r"-?[\d,]+\.?\d*", str(x))
    if not m:
        return None
    try:
        return float(m.group().replace(",", ""))
    except ValueError:
        return None


def naver_fund(code6):
    """한국 종목 PER·PBR·ROE(=EPS/BPS) — 네이버 증권. 실패하면 {}."""
    try:
        url = f"https://m.stock.naver.com/api/stock/{code6}/integration"
        with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=10) as r:
            d = json.load(r)
        info = {i.get("code"): i.get("value") for i in d.get("totalInfos", [])}
        per, pbr = _num(info.get("per")), _num(info.get("pbr"))
        eps, bps = _num(info.get("eps")), _num(info.get("bps"))
        roe = eps / bps * 100 if eps is not None and bps else None
        return {"per": per, "pbr": pbr, "roe": roe, "fwd_per": _num(info.get("cnsPer")),
                "eps": eps, "bps": bps}
    except Exception:
        return {}


class YahooSession:
    """야후 quoteSummary는 쿠키+crumb이 필요해서 세션을 유지해 조회."""

    def __init__(self):
        import http.cookiejar

        self.op = urllib.request.build_opener(
            urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))
        self.op.addheaders = list(UA.items())
        self.crumb = None

    def _get_crumb(self):
        if self.crumb:
            return True
        try:
            try:
                self.op.open("https://fc.yahoo.com", timeout=10)  # 404여도 쿠키는 받음
            except Exception:
                pass
            with self.op.open("https://query1.finance.yahoo.com/v1/test/getcrumb",
                              timeout=10) as r:
                self.crumb = r.read().decode("utf-8").strip()
        except Exception:
            self.crumb = None
        return bool(self.crumb)

    def fund(self, ticker):
        """PER·PBR·ROE. 실패하면 {}."""
        if not self._get_crumb():
            return {}
        try:
            url = ("https://query1.finance.yahoo.com/v10/finance/quoteSummary/"
                   + urllib.parse.quote(ticker)
                   + "?modules=summaryDetail,defaultKeyStatistics,financialData&crumb="
                   + urllib.parse.quote(self.crumb))
            with self.op.open(url, timeout=15) as r:
                res = json.load(r)["quoteSummary"]["result"][0]

            def raw(sec, key):
                v = (res.get(sec) or {}).get(key)
                return v.get("raw") if isinstance(v, dict) else None

            def pct(sec, key):
                v = raw(sec, key)
                return v * 100 if v is not None else None

            return {"per": raw("summaryDetail", "trailingPE"),
                    "fwd_per": raw("summaryDetail", "forwardPE")
                    or raw("defaultKeyStatistics", "forwardPE"),
                    "pbr": raw("defaultKeyStatistics", "priceToBook"),
                    "roe": pct("financialData", "returnOnEquity"),
                    "eps": raw("defaultKeyStatistics", "trailingEps"),
                    "bps": raw("defaultKeyStatistics", "bookValue"),
                    "payout": pct("summaryDetail", "payoutRatio"),
                    "margin": pct("financialData", "operatingMargins"),
                    "debt": raw("financialData", "debtToEquity"),
                    "target": raw("financialData", "targetMeanPrice")}
        except Exception:
            return {}


class FundWorker(QThread):
    done = Signal(dict)

    def __init__(self, tickers):
        super().__init__()
        self.tickers = tickers

    def run(self):
        ys = YahooSession()
        out = {}
        for t in self.tickers:
            f = naver_fund(t[:6]) if t.endswith((".KS", ".KQ")) else {}
            if not any(v is not None for v in f.values()):
                f = ys.fund(t)
            out[t] = f
        self.done.emit(out)


# ---------------- 대화상자 ----------------
def spin(dec=2):
    s = QDoubleSpinBox()
    s.setDecimals(dec)
    s.setRange(0, 1e12)
    return s


class HoldingDialog(QDialog):
    """종목 추가 / 수정 공용 대화상자. h가 있으면 수정 모드."""
    HINTS = {
        "한국": "예: 005930, 삼성전자, KODEX 200",
        "미국": "예: AAPL, 애플, Tesla, TLT",
        "기타": "티커가 없으면 비워 두세요",
    }

    def __init__(self, parent, portfolios, default_pid=None, h=None):
        super().__init__(parent)
        editing = h is not None
        self.setWindowTitle("종목 수정" if editing else "종목 추가")
        self.pf = QComboBox()
        for pid, pname in portfolios:
            self.pf.addItem(pname, pid)
        target = h["portfolio_id"] if editing else default_pid
        for i in range(self.pf.count()):
            if self.pf.itemData(i) == target:
                self.pf.setCurrentIndex(i)
        self.market = QComboBox()
        self.market.addItems(MARKETS)
        self.cat = QComboBox()
        self.cat.addItems(CATS)
        self.query = QLineEdit()
        self.name = QLineEdit()
        self.name.setPlaceholderText("선택 (티커 없는 자산은 필수)")
        self.qty, self.price, self.manual = spin(4), spin(4), spin(4)
        self.target, self.stop = spin(4), spin(4)
        self.note = QLineEdit()
        self.note.setPlaceholderText("예: 매수 이유, 투자 계획")
        self.cur = QComboBox()
        self.cur.addItems(["KRW", "USD"])
        form = QFormLayout(self)
        form.addRow("포트폴리오", self.pf)
        form.addRow("시장", self.market)
        form.addRow("분류", self.cat)
        form.addRow("종목 (코드/이름/티커)", self.query)
        form.addRow("표시 이름", self.name)
        form.addRow("수량", self.qty)
        form.addRow("평균 매수단가" if editing else "매수 단가", self.price)
        form.addRow("통화 (기타 시장만)", self.cur)
        form.addRow("수동 현재가 (선택)", self.manual)
        form.addRow("목표가 (선택, 0=없음)", self.target)
        form.addRow("손절가 (선택, 0=없음)", self.stop)
        form.addRow("메모 (선택)", self.note)
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        form.addRow(btns)
        self.market.currentTextChanged.connect(self.on_market)
        self.on_market(self.market.currentText())
        if editing:  # 기존 값 채우기 (시장을 먼저 → 통화는 그 다음에)
            self.market.setCurrentText(h["market"])
            self.cat.setCurrentText(h["category"])
            self.query.setText(h["ticker"] or "")
            self.name.setText(h["name"] or "")
            self.qty.setValue(h["qty"])
            self.price.setValue(h["avg"])
            self.cur.setCurrentText(h["currency"])
            self.manual.setValue(h["manual_price"] or 0)
            self.target.setValue(h["target"] or 0)
            self.stop.setValue(h["stop"] or 0)
            self.note.setText(h["note"] or "")

    def on_market(self, m):
        self.query.setPlaceholderText(self.HINTS[m])
        self.cur.setEnabled(m == "기타")
        if m in ("한국", "미국"):
            self.cur.setCurrentText("KRW" if m == "한국" else "USD")

    def values(self):
        return dict(
            pf=self.pf.currentData(),
            market=self.market.currentText(), cat=self.cat.currentText(),
            query=self.query.text(), name=self.name.text().strip(),
            qty=self.qty.value(), price=self.price.value(),
            cur=self.cur.currentText(), manual=self.manual.value(),
            target=self.target.value(), stop=self.stop.value(), note=self.note.text().strip(),
        )


# ---------------- 메인 창 ----------------
def weights(values):
    tot = sum(v for v in values if v) or 0.0
    if tot <= 0:
        return [0.0] * len(values)
    return [(v or 0.0) / tot for v in values]


def hhi(vals):
    """허핀달지수(집중도). 1=한 종목 몰빵, 낮을수록 분산."""
    return sum(x * x for x in weights(vals))


def effective_holdings(vals):
    """유효 종목 수 = 1/HHI (분산 정도를 '실질 종목 개수'로)."""
    h = hhi(vals)
    return (1.0 / h) if h > 0 else 0.0


def top_concentration(vals, n=3):
    """상위 n개 비중 합(%)."""
    return sum(sorted(weights(vals), reverse=True)[:n]) * 100.0


def weighted_average(pairs):
    """[(가중치, 지표)] → 가중평균. 지표가 None인 종목은 제외."""
    num = den = 0.0
    for wv, m in pairs:
        if m is None or wv is None or wv <= 0:
            continue
        num += wv * m
        den += wv
    return (num / den) if den > 0 else None


def harmonic_weighted(pairs):
    """PER·PBR처럼 '가격÷이익'인 지표는 조화평균이 포트폴리오 전체 값과 맞아요."""
    den = tot = 0.0
    for wv, m in pairs:
        if m is None or wv is None or wv <= 0 or m <= 0:
            continue
        tot += wv
        den += wv / m
    return (tot / den) if den > 0 else None


def price_text(v, cur):
    """종목 자체 통화로 단가 표기 (USD는 $, KRW는 원)."""
    if v is None:
        return "-"
    return f"${v:,.2f}" if cur == "USD" else f"{v:,.0f}원"


def ro(item):
    """표 칸을 수정할 수 없게 (목표 비중 칸만 수정 가능하게 둘 때 사용)."""
    item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
    return item


def cell(text, right=True, color=None):
    it = QTableWidgetItem(text)
    if right:
        it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
    if color:
        it.setForeground(color)
    return it


# ---------------- 위험·성과 계산 (참고 코드 analytics.py에서 필요한 것만) ----------------
def series_returns(series):
    """[(날짜, 종가)] → [(날짜, 일간 수익률)]"""
    out = []
    for i in range(1, len(series)):
        p0, p1 = series[i - 1][1], series[i][1]
        if p0:
            out.append((series[i][0], p1 / p0 - 1.0))
    return out


def _mean(xs):
    return sum(xs) / len(xs) if xs else 0.0


def _std(xs):
    if len(xs) < 2:
        return 0.0
    m = _mean(xs)
    return math.sqrt(sum((x - m) ** 2 for x in xs) / (len(xs) - 1))


def ann_vol(rets):
    """연율화 변동성(%). rets=일간 수익률 목록."""
    return _std(rets) * math.sqrt(252) * 100.0


def max_dd(values):
    """최대낙폭(%, 음수). values=가치(또는 가격) 시계열."""
    peak, mdd = None, 0.0
    for v in values:
        peak = v if peak is None or v > peak else peak
        if peak and peak > 0:
            mdd = min(mdd, v / peak - 1.0)
    return mdd * 100.0


def sharpe_ratio(rets):
    """샤프지수(연율화, 무위험수익률 0 가정)."""
    sd = _std(rets)
    return (_mean(rets) / sd) * math.sqrt(252) if len(rets) >= 2 and sd else None


def beta_of(a, b):
    """b(벤치마크) 대비 a의 베타. 두 목록은 같은 날짜끼리 맞춰져 있어야 해요."""
    n = min(len(a), len(b))
    if n < 20:
        return None
    a, b = a[-n:], b[-n:]
    ma, mb = _mean(a), _mean(b)
    var = sum((x - mb) ** 2 for x in b) / (n - 1)
    cov = sum((a[i] - ma) * (b[i] - mb) for i in range(n)) / (n - 1)
    return cov / var if var else None


def corr_of(a, b):
    n = min(len(a), len(b))
    if n < 20:
        return None
    a, b = a[-n:], b[-n:]
    ma, mb = _mean(a), _mean(b)
    sa = math.sqrt(sum((x - ma) ** 2 for x in a))
    sb = math.sqrt(sum((x - mb) ** 2 for x in b))
    if sa == 0 or sb == 0:
        return None
    return sum((a[i] - ma) * (b[i] - mb) for i in range(n)) / (sa * sb)


def align_returns(ra, rb):
    """[(날짜, 수익률)] 두 목록을 공통 날짜로 맞춰 (a 값들, b 값들)로."""
    mb = dict(rb)
    xs, ys = [], []
    for d, x in ra:
        if d in mb:
            xs.append(x)
            ys.append(mb[d])
    return xs, ys


def blend_returns(parts):
    """[(가중치, [(날짜, 수익률)])] → 날짜별 가중평균. 그날 거래된 자산끼리 가중치를 다시 맞춰요."""
    acc = {}
    for w, rets in parts:
        if not w or w <= 0:
            continue
        for d, r in rets:
            a = acc.setdefault(d, [0.0, 0.0])
            a[0] += w * r
            a[1] += w
    return [(d, a[0] / a[1]) for d, a in sorted(acc.items()) if a[1] > 0]


def cum_index(rets, base=100.0):
    v, out = base, []
    for d, r in rets:
        v *= 1 + r
        out.append((d, v))
    return out


def rebalance_plan(items, targets, cash=0.0):
    """items=[(키, 현재금액)], targets={키: 목표%} →
    [(키, 현재금액, 현재%, 목표% 또는 None, 차이%p 또는 None, 조정금액 또는 None)]
    조정금액 > 0 이면 더 사야 하는 금액, < 0 이면 줄여야 하는 금액 (추가 투자금 cash 반영)."""
    total = sum(v for _, v in items)
    base = total + cash
    out = []
    for k, v in items:
        cur = v / total * 100.0 if total else 0.0
        t = targets.get(k)
        if t is None:
            out.append((k, v, cur, None, None, None))
        else:
            out.append((k, v, cur, t, t - cur, base * t / 100.0 - v))
    return out


def scenario_values(holds, fx_pct, mkt_pct):
    """holds=[dict(market, currency, value, cost)] (원화 기준). fx_pct=환율 변화(%), mkt_pct={시장: 주가 변화%}.
    반환: [(원본, 시나리오 평가금액, 시나리오 투자금)]"""
    out = []
    for h in holds:
        fxm = 1 + fx_pct / 100.0 if h["currency"] == "USD" else 1.0
        v = h["value"] * (1 + mkt_pct.get(h["market"], 0.0) / 100.0) * fxm
        out.append((h, v, h["cost"] * fxm))
    return out


def simulate_dividends(v0, d0, years, g, dg, contrib, reinvest):
    """배당 재투자 시뮬레이션(단위 모델). v0=현재 평가금액, d0=현재 연 배당금, g=연 주가 상승률,
    dg=연 배당 성장률, contrib=매년 추가 투자금. 반환: [(연차, 평가금액, 연 배당금, 누적 배당)]"""
    if v0 <= 0 or years <= 0:
        return []
    y0 = d0 / v0
    units, cum, rows = v0, 0.0, []
    for t in range(1, years + 1):
        div = units * y0 * (1 + dg) ** (t - 1)
        cum += div
        price_end = (1 + g) ** t
        units += (contrib + (div if reinvest else 0.0)) / price_end
        rows.append((t, units * price_end, div, cum))
    return rows


WD = ["월", "화", "수", "목", "금", "토", "일"]
KST = timezone(timedelta(hours=9))

# 한국 휴장일: 2026년은 한국거래소 기준(확정), 2027년은 공휴일(월력요항) 기준 예상이에요.
KR_HOLIDAYS = {
    "2026-01-01": "신정", "2026-02-16": "설날 연휴", "2026-02-17": "설날", "2026-02-18": "설날 연휴",
    "2026-03-02": "삼일절 대체공휴일", "2026-05-01": "노동절", "2026-05-05": "어린이날",
    "2026-05-25": "부처님오신날 대체공휴일", "2026-06-03": "전국동시지방선거", "2026-07-17": "제헌절",
    "2026-08-17": "광복절 대체공휴일", "2026-09-24": "추석 연휴", "2026-09-25": "추석",
    "2026-10-05": "개천절 대체공휴일", "2026-10-09": "한글날", "2026-12-25": "성탄절",
    "2026-12-31": "연말 휴장",
    "2027-01-01": "신정", "2027-02-08": "설날 연휴", "2027-02-09": "설날 대체공휴일",
    "2027-03-01": "삼일절", "2027-05-05": "어린이날", "2027-05-13": "부처님오신날",
    "2027-08-16": "광복절 대체공휴일", "2027-09-14": "추석 연휴", "2027-09-15": "추석",
    "2027-09-16": "추석 연휴", "2027-10-04": "개천절 대체공휴일", "2027-10-11": "한글날 대체공휴일",
    "2027-12-27": "성탄절 대체공휴일", "2027-12-31": "연말 휴장",
}
KR_ESTIMATE_FROM = 2027  # 이 해부터는 '예상' 표시

# 미국(NYSE·나스닥) 휴장일: NYSE가 발표한 2026~2028년 일정
US_HOLIDAYS = {
    "2026-01-01": "새해 첫날", "2026-01-19": "마틴 루터 킹 데이", "2026-02-16": "대통령의 날",
    "2026-04-03": "성금요일", "2026-05-25": "메모리얼 데이", "2026-06-19": "준틴스",
    "2026-07-03": "독립기념일(대체)", "2026-09-07": "노동절", "2026-11-26": "추수감사절",
    "2026-12-25": "성탄절",
    "2027-01-01": "새해 첫날", "2027-01-18": "마틴 루터 킹 데이", "2027-02-15": "대통령의 날",
    "2027-03-26": "성금요일", "2027-05-31": "메모리얼 데이", "2027-06-18": "준틴스(대체)",
    "2027-07-05": "독립기념일(대체)", "2027-09-06": "노동절", "2027-11-25": "추수감사절",
    "2027-12-24": "성탄절(대체)",
    "2028-01-17": "마틴 루터 킹 데이", "2028-02-21": "대통령의 날", "2028-04-14": "성금요일",
    "2028-05-29": "메모리얼 데이", "2028-06-19": "준틴스", "2028-07-04": "독립기념일",
    "2028-09-04": "노동절", "2028-11-23": "추수감사절", "2028-12-25": "성탄절",
}
US_EARLY = {  # 오후 1시(미국 동부) 조기 마감일
    "2026-11-27": "추수감사절 다음 날", "2026-12-24": "크리스마스 이브",
    "2027-11-26": "추수감사절 다음 날", "2028-07-03": "독립기념일 전날",
    "2028-11-24": "추수감사절 다음 날",
}

# (시작, 끝, 이름, 종류) — 종류: open=정규장, ext=프리/애프터 등, 시간은 각 시장의 현지 시각
KR_SESSIONS = [
    (dtime(8, 0), dtime(8, 50), "프리마켓", "ext"),
    (dtime(8, 50), dtime(9, 0), "시가 단일가", "ext"),
    (dtime(9, 0), dtime(15, 30), "정규장", "open"),
    (dtime(15, 30), dtime(20, 0), "애프터마켓", "ext"),
]
US_SESSIONS = [
    (dtime(4, 0), dtime(9, 30), "프리마켓", "ext"),
    (dtime(9, 30), dtime(16, 0), "정규장", "open"),
    (dtime(16, 0), dtime(20, 0), "애프터마켓", "ext"),
]
US_EARLY_SESSIONS = [
    (dtime(4, 0), dtime(9, 30), "프리마켓", "ext"),
    (dtime(9, 30), dtime(13, 0), "정규장", "open"),
    (dtime(13, 0), dtime(17, 0), "애프터마켓", "ext"),
]


def _nth_weekday(year, month, weekday, n):
    """month의 n번째 weekday(월=0 … 일=6) 날짜."""
    d = date(year, month, 1)
    return d + timedelta(days=(weekday - d.weekday()) % 7 + 7 * (n - 1))


def us_eastern(utc_dt):
    """미국 동부시간 (서머타임 자동 계산, 별도 설치 없이). 반환: (현지 시각, 서머타임 여부)"""
    y = utc_dt.year
    start = datetime.combine(_nth_weekday(y, 3, 6, 2), dtime(7, 0), tzinfo=timezone.utc)  # 3월 둘째 일요일
    end = datetime.combine(_nth_weekday(y, 11, 6, 1), dtime(6, 0), tzinfo=timezone.utc)   # 11월 첫째 일요일
    dst = start <= utc_dt < end
    return utc_dt.astimezone(timezone(timedelta(hours=-4 if dst else -5))), dst


def fmt_delta(td):
    m = int(td.total_seconds() // 60)
    if m >= 24 * 60:
        return f"{m // 1440}일 {m % 1440 // 60}시간"
    if m >= 60:
        return f"{m // 60}시간 {m % 60}분" if m % 60 else f"{m // 60}시간"
    return f"{max(m, 1)}분"


def market_status(sessions, local, holidays, early_sessions=None, early=None):
    """지금 시장 상태. 반환: (이름, 종류('open'/'ext'/'closed'), 자세히)"""
    d = local.date()
    iso = d.isoformat()

    def nxt():
        for i in range(1, 15):
            n = d + timedelta(days=i)
            if n.weekday() < 5 and n.isoformat() not in holidays:
                return f"다음 개장 {n:%m/%d}({WD[n.weekday()]})"
        return "다음 개장일은 확인 필요"

    if d.weekday() >= 5:
        return "휴장", "closed", "주말 · " + nxt()
    if iso in holidays:
        return "휴장", "closed", f"{holidays[iso]} · " + nxt()
    is_early = bool(early and early_sessions and iso in early)
    ses = early_sessions if is_early else sessions
    t = local.time()
    now_dt = datetime.combine(d, t)
    for s, e, name, kind in ses:
        if s <= t < e:
            tail = " · 조기 마감일" if is_early else ""
            return name, kind, f"{fmt_delta(datetime.combine(d, e) - now_dt)} 남음{tail}"
    if t < ses[0][0]:
        return ("장 시작 전", "closed",
                f"{ses[0][2]}까지 {fmt_delta(datetime.combine(d, ses[0][0]) - now_dt)}")
    return "장 마감", "closed", nxt()


def _shift_text(t, hours):
    m = t.hour * 60 + t.minute + int(hours * 60)
    day, m = divmod(m, 24 * 60)
    return f"{'익일 ' if day else ''}{m // 60:02d}:{m % 60:02d}"


class ColumnConfig:
    """표의 열 너비 조절 · 순서 이동 · 보이기/숨기기를 돕고 설정을 저장해요."""

    def __init__(self, table, db, key, names, keep=(0,), hidden=()):
        self.table, self.db, self.key = table, db, key
        self.keep = tuple(keep)
        h = table.horizontalHeader()
        h.setSectionResizeMode(QHeaderView.Interactive)
        h.setStretchLastSection(False)
        h.setSectionsMovable(True)
        h.setMinimumSectionSize(40)
        self.default_hidden = tuple(hidden)
        self.timer = QTimer(table)
        self.timer.setSingleShot(True)
        self.timer.setInterval(600)
        self.timer.timeout.connect(self.save)
        self.need_autosize = True
        restored = False
        saved = db.get_setting(key, "")
        if saved:
            try:
                restored = bool(h.restoreState(QByteArray.fromHex(saved.encode("ascii"))))
            except Exception:
                restored = False
        if restored:
            self.need_autosize = False
        else:
            for i in self.default_hidden:
                table.setColumnHidden(i, True)
        h.sectionResized.connect(lambda *_: self.timer.start())
        h.sectionMoved.connect(lambda *_: self.timer.start())
        self.menu = QMenu(table)
        self.actions = []
        for i, t in enumerate(names):
            act = self.menu.addAction(t.replace("(원)", ""))
            act.setCheckable(True)
            act.setChecked(not table.isColumnHidden(i))
            act.toggled.connect(lambda checked, i=i: self.set_visible(i, checked))
            self.actions.append(act)
        self.menu.addSeparator()
        self.menu.addAction("열 너비 자동 맞춤", self.autosize)
        self.menu.addAction("기본값으로 되돌리기", self.reset)

    def set_visible(self, i, visible):
        if i in self.keep and not visible:  # 종목 이름 열 같은 필수 열은 항상 보이게
            self.actions[i].blockSignals(True)
            self.actions[i].setChecked(True)
            self.actions[i].blockSignals(False)
            return
        self.table.setColumnHidden(i, not visible)
        if visible and self.table.columnWidth(i) < 60:
            self.table.setColumnWidth(i, 90)
        self.save()

    def autosize(self):
        self.table.resizeColumnsToContents()
        for i in range(self.table.columnCount()):
            if not self.table.isColumnHidden(i):
                self.table.setColumnWidth(i, max(self.table.columnWidth(i) + 14, 70))
        self.need_autosize = False
        self.save()

    def reset(self):
        h = self.table.horizontalHeader()
        for v in range(h.count()):  # 열 순서 원래대로
            h.moveSection(h.visualIndex(v), v)
        for i in range(self.table.columnCount()):
            hide = i in self.default_hidden
            self.table.setColumnHidden(i, hide)
            self.actions[i].blockSignals(True)
            self.actions[i].setChecked(not hide)
            self.actions[i].blockSignals(False)
        self.autosize()

    def save(self):
        try:
            state = self.table.horizontalHeader().saveState().toHex().data().decode("ascii")
            self.db.set_setting(self.key, state)
        except Exception:
            pass


class ReorderTable(QTableWidget):
    """행을 마우스로 끌어서 원하는 위치에 놓을 수 있는 표."""
    rowMoved = Signal(int, int)  # (옮길 행, 끼워 넣을 위치)

    def __init__(self, rows, cols):
        super().__init__(rows, cols)
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.viewport().setAcceptDrops(True)
        self.setDropIndicatorShown(True)
        self.setDragDropMode(QAbstractItemView.InternalMove)
        self.setDragDropOverwriteMode(False)

    def dropEvent(self, e):
        src = self.currentRow()
        idx = self.indexAt(e.position().toPoint())
        if idx.isValid():
            below = self.dropIndicatorPosition() == QAbstractItemView.DropIndicatorPosition.BelowItem
            ins = idx.row() + (1 if below else 0)
        else:
            ins = self.rowCount()  # 표 아래 빈 곳 = 맨 끝
        e.setDropAction(Qt.IgnoreAction)  # 셀 내용이 덮어써지는 기본 동작은 막고
        e.accept()
        if src >= 0:
            self.rowMoved.emit(src, ins)  # 실제 이동은 DB 순서를 바꾸고 다시 그림


class MainWindow(QMainWindow):
    HEAD = ["포트폴리오", "분류", "시장", "이름", "티커", "수량", "평균단가", "현재가",
            "투자금(원)", "평가금액(원)", "손익(원)", "수익률(%)",
            "통화", "비중(%)", "배당수익률(%)", "PER", "PBR", "ROE(%)",
            "목표가", "목표가까지(%)", "손절가", "메모"]
    VAL_HEAD = ["종목", "평가금액(원)", "비중(%)", "PER", "선행PER", "PBR", "ROE(%)", "EPS", "BPS",
                "배당수익률(%)", "배당성향(%)", "영업이익률(%)", "부채비율(%)",
                "52주 고점 대비(%)", "52주 범위 위치(%)", "1개월(%)", "6개월(%)", "1년(%)",
                "목표주가 여력(%)", "손익(원)", "손익 기여(%p)"]
    MON_HEAD = ["월 (배당락일 기준)", "배당금(원)", "배당 주는 종목 (✔ = 확정)"]
    DIV_HEAD = ["배당락일", "구분", "종목", "주당 배당금", "수량", "수령액(원)", "지급일", "근거"]
    HOL_HEAD = ["날짜", "요일", "시장", "구분", "사유", "남은 날"]
    NAME_COL = 3  # 이름 열은 숨길 수 없게 고정
    COL_DEFAULT_HIDDEN = (12, 13, 14, 15, 16, 17, 18, 19, 20, 21)

    def __init__(self):
        super().__init__()
        self.setWindowTitle("내 포트폴리오 매니저")
        self.resize(1300, 780)
        self.db = DB()
        self.prices, self.worker, self.row_ids = {}, None, []
        self.fund_worker = None
        self.upcoming = {}
        self.stats = {}
        self.series = {}  # 일별 종가 (위험·벤치마크 계산용)
        self.last_rows, self.last_fx, self.last_tv, self.last_tc = [], 1400.0, 0.0, 0.0
        self.div_pre_total = self.div_post_total = 0.0  # 향후 12개월 배당 합계 (세전/세후, 원)
        try:
            self.fund = json.loads(self.db.get_setting("fund_cache", "{}"))
        except Exception:
            self.fund = {}

        root = QWidget()
        lay = QVBoxLayout(root)
        lay.setSpacing(8)
        pbar = QHBoxLayout()
        pbar.setSpacing(8)
        pf_title = QLabel("포트폴리오")
        pf_title.setStyleSheet("font-weight:600;")
        pbar.addWidget(pf_title)
        self.pf = QComboBox()
        self.pf.setMinimumWidth(220)
        pbar.addWidget(self.pf)
        mbtn = QPushButton("포트폴리오 관리 ▾")  # 새로 만들기 · 이름 변경 · 삭제를 한 곳에 모음
        pm = QMenu(self)
        pm.addAction("새 포트폴리오…", self.on_pf_new)
        pm.addAction("이름 변경…", self.on_pf_rename)
        pm.addSeparator()
        pm.addAction("삭제…", self.on_pf_delete)
        mbtn.setMenu(pm)
        pbar.addWidget(mbtn)
        saved = self.db.get_setting("pf_id", "")
        first_id = self.db.q("SELECT id FROM portfolios ORDER BY id LIMIT 1")[0]["id"]
        try:
            sel = first_id if saved == "" else (None if saved == "all" else int(saved))
        except ValueError:
            sel = first_id
        self.load_portfolios(sel)
        self.pf.currentIndexChanged.connect(self.on_pf_changed)

        bar = pbar  # 포트폴리오 선택 줄 오른쪽에 표시 통화 · 시트 · 새로고침을 이어 붙임
        bar.addStretch()
        self.fx_label = QLabel("USD/KRW -")
        self.fx_label.setStyleSheet(
            "font-weight:600; color:#1565c0; background:#e3f2fd; border-radius:10px; padding:3px 10px;")
        self.fx_label.setToolTip("달러/원 환율 (새로고침할 때 갱신되는 지연 시세)")
        bar.addWidget(self.fx_label)
        bar.addWidget(QLabel("표시 통화"))
        self.cur_mode = QComboBox()
        self.cur_mode.addItems(["원 (KRW)", "달러 (USD)"])
        self.cur_mode.setCurrentIndex(1 if self.db.get_setting("disp_cur") == "USD" else 0)
        self.cur_mode.currentIndexChanged.connect(self.on_cur_mode)
        bar.addWidget(self.cur_mode)
        # 구글 시트 시세 주소는 자주 안 바꾸니 화면에서는 빼고 '설정' 메뉴에서 바꿔요
        self.sheet = QLineEdit(self.db.get_setting("sheet_url"))
        self.sheet.hide()
        rb = QPushButton("⟳ 새로고침")
        rb.clicked.connect(self.refresh)
        bar.addWidget(rb)
        lay.addLayout(bar)

        srow = QHBoxLayout()
        self.sums = {}
        srow.setSpacing(10)
        for key in ["총 평가금액", "총 투자금", "평가 손익"]:
            lb = QLabel()
            lb.setTextFormat(Qt.RichText)
            lb.setStyleSheet(
                "background:#f6f8fa; border:1px solid #d0d7de; border-radius:10px; padding:8px 14px;")
            srow.addWidget(lb, 1)
            self.sums[key] = lb
        lay.addLayout(srow)

        self.table = ReorderTable(0, len(self.HEAD))
        self.table.setHorizontalHeaderLabels(self.HEAD)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.cellDoubleClicked.connect(lambda *_: self.on_edit())  # 더블클릭 = 수정
        self.init_columns()
        self.build_col_menu()
        self.table.rowMoved.connect(
            lambda src, ins: QTimer.singleShot(0, lambda: self.reorder(src, ins)))
        self.chartview = QChartView()
        self.chartview.setRenderHint(QPainter.Antialiasing)
        self.chart_data = ({}, {}, 0.0)
        self.chart_mode = QComboBox()
        self.chart_mode.addItems(["자산군 비중", "종목별 비중"])
        self.chart_mode.currentIndexChanged.connect(self.draw_chart)
        panel = QWidget()
        pl = QVBoxLayout(panel)
        pl.setContentsMargins(0, 0, 0, 0)
        pl.addWidget(self.chart_mode)
        pl.addWidget(self.chartview)
        left = QWidget()
        ll = QVBoxLayout(left)
        ll.setContentsMargins(0, 0, 0, 0)
        hb = QHBoxLayout()
        for text, fn in [("종목 추가", self.on_buy), ("종목 수정", self.on_edit),
                         ("종목 삭제", self.on_delete), ("분류 변경", self.on_category)]:
            b = QPushButton(text)
            b.clicked.connect(fn)
            hb.addWidget(b)
        for text, fn in [("▲ 위로", lambda: self.move_selected(-1)),
                         ("▼ 아래로", lambda: self.move_selected(1))]:
            b = QPushButton(text)
            b.clicked.connect(fn)
            b.setToolTip("표에서 행을 마우스로 끌어서 옮길 수도 있어요")
            hb.addWidget(b)
        sortbtn = QPushButton("정렬")
        sortmenu = QMenu(self)
        sortmenu.addAction("사용자 순서로 보기", self.clear_sort)
        sortmenu.addAction("현재 정렬을 사용자 순서로 저장", self.fix_sort)
        sortmenu.addSeparator()
        sortmenu.addAction("평가금액 큰 순", lambda: self.set_sort(9, True))
        sortmenu.addAction("수익률 높은 순", lambda: self.set_sort(11, True))
        sortmenu.addAction("이름순", lambda: self.set_sort(3, False))
        sortbtn.setMenu(sortmenu)
        hb.addWidget(sortbtn)
        hb.addStretch()
        colbtn = QPushButton("열 설정")
        colbtn.setMenu(self.col_menu)
        hb.addWidget(colbtn)
        ll.addLayout(hb)
        ll.addWidget(self.table)
        split = QSplitter(Qt.Horizontal)
        split.addWidget(left)
        split.addWidget(panel)
        split.setSizes([760, 540])

        self.divs = {}
        divw = QWidget()
        dl = QVBoxLayout(divw)
        # 긴 설명은 'ⓘ 보는 법' 버튼으로 빼고, 화면에는 한 줄 범례만 둬서 표가 넓게 보이게 해요
        self.div_note = QLabel("✔ = 발표된 확정 일정 · 그 외는 과거 기록으로 추정한 예상 · 금액은 기본 세전")
        self.div_note.setStyleSheet("color:#666; font-size:12px;")
        self.div_total = QLabel("배당 정보를 불러오는 중…")
        self.div_total.setTextFormat(Qt.RichText)
        self.div_total.setStyleSheet(
            "background:#f6f8fa; border:1px solid #d0d7de; border-radius:10px; padding:8px 14px;")
        self.mtable = QTableWidget(0, len(self.MON_HEAD))
        self.mtable.setHorizontalHeaderLabels(self.MON_HEAD)
        self.dtable = QTableWidget(0, len(self.DIV_HEAD))
        self.dtable.setHorizontalHeaderLabels(self.DIV_HEAD)
        for t in (self.mtable, self.dtable):
            t.setEditTriggers(QTableWidget.NoEditTriggers)
            t.setStyleSheet("QTableWidget { font-size: 13px; }")
        # 두 표 모두 열 너비 조절 · 순서 이동 · 보이기/숨기기 (설정은 저장돼요)
        self.mon_cols = ColumnConfig(self.mtable, self.db, "mon_col_state", self.MON_HEAD, keep=(0,))
        self.det_cols = ColumnConfig(self.dtable, self.db, "det_col_state", self.DIV_HEAD, keep=(0,))
        self.divchart = QChartView()
        self.divchart.setRenderHint(QPainter.Antialiasing)
        self.divbar = QChartView()
        self.divbar.setRenderHint(QPainter.Antialiasing)
        chart_tabs = QTabWidget()
        chart_tabs.addTab(self.divchart, "종목별 비중")
        chart_tabs.addTab(self.divbar, "월별 배당금")
        top = QSplitter(Qt.Horizontal)  # '월별 요약' 화면: 왼쪽 표 + 오른쪽 그래프
        top.addWidget(self.mtable)
        top.addWidget(chart_tabs)
        top.setSizes([620, 620])
        div_inner = QTabWidget()  # 월별 요약 / 상세 일정을 따로 탭으로 나눠 각자 넓게 보여요
        div_inner.setDocumentMode(True)
        div_inner.addTab(top, "월별 요약")
        div_inner.addTab(self.dtable, "상세 일정")
        divw.inner_tabs = div_inner
        dl.setSpacing(8)
        dl.addWidget(self.div_total)
        dbar = QHBoxLayout()
        self.tax_chk = QCheckBox("세후로 보기")
        self.tax_chk.setToolTip("미국 15%, 한국 15.4% 원천징수를 가정한 추정값이에요")
        self.tax_chk.setChecked(self.db.get_setting("div_aftertax", "0") == "1")
        self.tax_chk.stateChanged.connect(self.on_tax_changed)
        dbar.addWidget(self.tax_chk)
        self.pay_chk = QCheckBox("지급 예상월 기준으로 보기")
        self.pay_chk.setChecked(self.db.get_setting("div_paybasis", "0") == "1")
        self.pay_chk.setToolTip("돈이 실제로 들어오는 달 기준으로 월별 표와 막대 그래프를 보여요 "
                                "(지급일을 알 수 없는 종목은 배당락일 달로 표시)")
        self.pay_chk.stateChanged.connect(self.on_pay_basis_changed)
        dbar.addWidget(self.pay_chk)
        help_btn = QPushButton("ⓘ 보는 법")
        help_btn.clicked.connect(self.show_div_help)
        dbar.addWidget(help_btn)
        dbar.addStretch()
        for text, cfg in (("월별 표 열 설정", self.mon_cols), ("상세 표 열 설정", self.det_cols)):
            b = QPushButton(text)
            b.setMenu(cfg.menu)
            dbar.addWidget(b)
        dl.addLayout(dbar)
        dl.addWidget(self.div_note)
        dl.addWidget(div_inner, 1)

        # ----- 분석 탭 (배분·집중도 / 밸류에이션) -----
        alloc = QWidget()
        av = QVBoxLayout(alloc)
        prow = QHBoxLayout()
        self.pie_cat, self.pie_mkt, self.pie_cur = QChartView(), QChartView(), QChartView()
        for v in (self.pie_cat, self.pie_mkt, self.pie_cur):
            v.setRenderHint(QPainter.Antialiasing)
            v.setMinimumHeight(300)
            prow.addWidget(v)
        av.addLayout(prow)
        self.conc_label = QLabel()
        self.conc_label.setTextFormat(Qt.RichText)
        self.conc_label.setWordWrap(True)
        self.conc_label.setStyleSheet(
            "background:#f6f8fa; border:1px solid #d0d7de; border-radius:8px; padding:10px;")
        av.addWidget(self.conc_label)
        av.addStretch()

        valw = QWidget()
        vv = QVBoxLayout(valw)
        vbar = QHBoxLayout()
        self.fund_btn = QPushButton("📥 PER·PBR·ROE 불러오기")
        self.fund_btn.clicked.connect(self.on_fund)
        self.an_status = QLabel("")
        self.an_status.setStyleSheet("color:#666;")
        vbar.addWidget(self.fund_btn)
        vbar.addWidget(self.an_status)
        vbar.addStretch()
        vv.addLayout(vbar)
        self.val_label = QLabel()
        self.val_label.setTextFormat(Qt.RichText)
        self.val_label.setWordWrap(True)
        self.val_label.setStyleSheet(
            "background:#f6f8fa; border:1px solid #d0d7de; border-radius:8px; padding:10px;"
            " font-size:15px;")
        vv.addWidget(self.val_label)
        self.vtable = QTableWidget(0, len(self.VAL_HEAD))
        self.vtable.setEditTriggers(QTableWidget.NoEditTriggers)
        self.vtable.setHorizontalHeaderLabels(self.VAL_HEAD)
        self.val_cols = ColumnConfig(self.vtable, self.db, "val_col_state", self.VAL_HEAD,
                                     keep=(0,))
        colbtn2 = QPushButton("열 설정")
        colbtn2.setMenu(self.val_cols.menu)
        vbar.addWidget(colbtn2)
        vv.addWidget(self.vtable, 1)
        vnote = QLabel("참고용 분석이며 투자 권유가 아니에요. PER·PBR은 평가금액 비중으로 합산한 값이고, "
                       "적자 종목·ETF·금처럼 값이 없는 자산은 제외돼요. 배당수익률은 최근 12개월 "
                       "배당금 ÷ 현재가로 계산해요.")
        vnote.setWordWrap(True)
        vnote.setStyleSheet("color:#666; font-size:11px;")
        vv.addWidget(vnote)

        sub = QTabWidget()
        sub.addTab(alloc, "배분·집중도")
        sub.addTab(valw, "밸류에이션")

        # ----- 휴장일 탭 -----
        holw = QWidget()
        hv = QVBoxLayout(holw)
        self.hol_info = QLabel()
        self.hol_info.setTextFormat(Qt.RichText)
        self.hol_info.setWordWrap(True)
        self.hol_info.setStyleSheet(
            "background:#f6f8fa; border:1px solid #d0d7de; border-radius:8px; padding:10px;")
        hv.addWidget(self.hol_info)
        hbar = QHBoxLayout()
        hbar.addWidget(QLabel("시장"))
        self.hol_filter = QComboBox()
        self.hol_filter.addItems(["한국 + 미국", "한국만", "미국만"])
        hbar.addWidget(self.hol_filter)
        self.hol_past = QCheckBox("지난 일정도 보기")
        hbar.addWidget(self.hol_past)
        hbar.addStretch()
        self.htable = QTableWidget(0, len(self.HOL_HEAD))
        self.htable.setHorizontalHeaderLabels(self.HOL_HEAD)
        self.htable.setEditTriggers(QTableWidget.NoEditTriggers)
        self.hol_cols = ColumnConfig(self.htable, self.db, "hol_col_state", self.HOL_HEAD, keep=(0,))
        hcol = QPushButton("열 설정")
        hcol.setMenu(self.hol_cols.menu)
        hbar.addWidget(hcol)
        hv.addLayout(hbar)
        hv.addWidget(self.htable, 1)
        hnote = QLabel(
            "한국: 2026년은 한국거래소 기준, 2027년은 공휴일 기준 '예상'이에요(한국거래소가 연말에 확정하고, "
            "토요일과 겹친 노동절·제헌절의 대체공휴일 여부는 자료마다 달라 넣지 않았어요). "
            "미국: NYSE가 발표한 2026~2028년 일정이고 나스닥도 같아요. 이후 연도는 업데이트 때 추가돼요. "
            "거래 시간은 거래소·증권사·종목마다 다를 수 있으니 참고용으로 봐 주세요.")
        hnote.setWordWrap(True)
        hnote.setStyleSheet("color:#666; font-size:11px;")
        hv.addWidget(hnote)
        self.hol_filter.currentIndexChanged.connect(lambda *_: self.render_holidays())
        self.hol_past.stateChanged.connect(lambda *_: self.render_holidays())

        # ----- 아래 상태 표시줄 오른쪽: 한국장·미국장 현재 상태 -----
        self.market_label = QLabel()
        self.market_label.setTextFormat(Qt.RichText)
        self.statusBar().addPermanentWidget(self.market_label)
        self._hol_date = None
        self.market_timer = QTimer(self)
        self.market_timer.timeout.connect(self.update_market_status)
        self.market_timer.start(30 * 1000)

        # ----- 새 기능 탭들 (큰 탭 안의 작은 탭으로 정리) -----
        sub.addTab(self.build_risk_tab(), "리스크")
        sub.addTab(self.build_trend_tab(), "자산 추이")
        sub.addTab(self.build_bench_tab(), "벤치마크 비교")
        div_tabs = QTabWidget()
        div_tabs.addTab(divw, "일정")
        div_tabs.addTab(self.build_goal_tab(), "목표·재투자")
        tool_tabs = QTabWidget()
        tool_tabs.addTab(self.build_rebalance_tab(), "리밸런싱")
        tool_tabs.addTab(self.build_scenario_tab(), "시나리오")
        self.nested_tabs = (sub, div_tabs, tool_tabs, div_inner)
        for nt in self.nested_tabs:
            nt.setDocumentMode(True)

        tabs = QTabWidget()
        tabs.addTab(split, "포트폴리오")
        tabs.addTab(sub, "분석")
        tabs.addTab(div_tabs, "배당")
        tabs.addTab(tool_tabs, "도구")
        tabs.addTab(holw, "휴장일")
        lay.addWidget(tabs)

        # 탭 오른쪽 끝 버튼 하나로, 지금 보고 있는 탭의 오른쪽 그래프 창을 숨기거나 보여요.
        # 탭마다 상태를 따로 기억해요 (포트폴리오 탭에서 숨겨도 배당 탭은 그대로 보여요).
        self.tabs = tabs
        self.side_panels = {split: ("pf", panel), top: ("div", chart_tabs)}
        self.panel_btn = QPushButton()
        self.panel_btn.clicked.connect(self.toggle_panel)
        tabs.setCornerWidget(self.panel_btn, Qt.TopRightCorner)
        for _w, (_key, _p) in self.side_panels.items():
            _p.setVisible(self.db.get_setting(f"hide_panel_{_key}", "0") != "1")
        tabs.currentChanged.connect(lambda *_: self.update_panel_btn())
        for nt in self.nested_tabs:
            nt.currentChanged.connect(lambda *_: self.update_panel_btn())
        self.update_panel_btn()
        self.setCentralWidget(root)

        menu = self.menuBar().addMenu("파일")
        menu.addAction("보유 목록 내보내기 (CSV)…", self.export_csv)
        menu.addSeparator()
        menu.addAction("데이터 백업 만들기…", self.backup_db)
        menu.addAction("백업에서 복원…", self.restore_db)
        menu.addSeparator()
        menu.addAction("종료", self.close)
        smenu = self.menuBar().addMenu("설정")
        smenu.addAction("구글 시트 시세 주소…", self.on_sheet_dialog)

        self.timer = QTimer(self)
        self.timer.timeout.connect(self.refresh)
        self.timer.start(5 * 60 * 1000)
        self.render()
        self.update_market_status()
        self.refresh()

    # ----- 시세 -----
    def refresh(self):
        if self.worker and self.worker.isRunning():
            return
        tickers = sorted({r["ticker"] for r in self.db.q("SELECT ticker FROM holdings")
                          if r["ticker"]})
        self.statusBar().showMessage("시세 불러오는 중…")
        self.worker = PriceWorker(tickers, self.sheet.text().strip())
        self.worker.done.connect(self.on_prices)
        self.worker.start()

    def on_prices(self, prices, divs, upcoming, stats, series):
        self.prices = prices
        self.divs = divs
        self.upcoming = upcoming
        self.stats = stats
        self.series = series
        try:
            self.save_snapshot()  # 자산 추이: 하루 한 번 기록
        except Exception:
            pass
        self.render()
        if self.need_autosize and self.table.rowCount():
            self.autosize_cols()
            self.need_autosize = False
        self.statusBar().showMessage(
            f"지연 시세 · 마지막 갱신 {datetime.now():%H:%M:%S} · 5분마다 자동 갱신")

    # ----- 정렬 / 순서 이동 -----
    NUMERIC_COLS = (5, 6, 7, 8, 9, 10, 11, 13, 14, 15, 16, 17, 18, 19, 20)

    def calc(self, h, fx):
        """정렬용 계산값 (render와 같은 방식)."""
        if h["manual_price"] and h["manual_price"] > 0:
            price = h["manual_price"]
        else:
            price = self.prices.get(h["ticker"]) if h["ticker"] else None
        rate = fx if h["currency"] == "USD" else 1.0
        cost = h["qty"] * h["avg"] * rate
        value = h["qty"] * price * rate if price else cost
        fd = (self.fund.get(h["ticker"]) or {}) if h["ticker"] else {}
        ds = self.divs.get(h["ticker"]) if h["ticker"] else None
        yld = None
        if ds is not None and price:
            cutoff = (date.today() - timedelta(days=365)).isoformat()
            yld = sum(a for d, a in ds if d >= cutoff) / price * 100
        return dict(price=price, rate=rate, cost=cost, value=value, pl=value - cost,
                    ret=(value / cost - 1) * 100 if cost else 0.0, yld=yld,
                    per=fd.get("per"), pbr=fd.get("pbr"), roe=fd.get("roe"))

    def sorted_holdings(self, holdings, fx):
        col = self.sort_col
        if col is None:
            return holdings  # 사용자 지정 순서 그대로

        def val(h, c):
            return {
                0: self.pf_names.get(h["portfolio_id"], ""), 1: h["category"] or "",
                2: h["market"] or "", 3: (h["name"] or "").lower(), 4: h["ticker"] or "",
                5: h["qty"], 6: h["avg"] * c["rate"],
                7: c["price"] * c["rate"] if c["price"] else None,
                8: c["cost"], 9: c["value"], 10: c["pl"], 11: c["ret"],
                12: h["currency"] or "", 13: c["value"], 14: c["yld"],
                15: c["per"], 16: c["pbr"], 17: c["roe"],
                18: h["target"] or None,
                19: (h["target"] / c["price"] - 1) * 100 if h["target"] and c["price"] else None,
                20: h["stop"] or None, 21: h["note"] or "",
            }[col]

        keyed = [(val(h, self.calc(h, fx)), h) for h in holdings]
        real = sorted([t for t in keyed if t[0] is not None],
                      key=lambda t: t[0], reverse=self.sort_desc)
        return [h for _, h in real] + [h for v, h in keyed if v is None]

    def update_sort_indicator(self):
        h = self.table.horizontalHeader()
        if self.sort_col is None:
            h.setSortIndicatorShown(False)
        else:
            h.setSortIndicatorShown(True)
            h.setSortIndicator(
                self.sort_col, Qt.DescendingOrder if self.sort_desc else Qt.AscendingOrder)

    def on_header_click(self, col):
        first = col in self.NUMERIC_COLS  # 숫자 열은 큰 값부터(내림차순), 글자 열은 가나다순부터
        if self.sort_col == col:
            if self.sort_desc == first:  # 첫 방향이었다면 반대 방향으로
                self.sort_desc = not first
            else:
                self.sort_col = None  # 세 번째 클릭 = 사용자 순서로 복귀
        else:
            self.sort_col = col
            self.sort_desc = first
        self.update_sort_indicator()
        self.render()
        self.statusBar().showMessage(
            "열 제목을 누르면 정렬돼요 (같은 열을 세 번 누르면 사용자 순서로 돌아가요).", 5000)

    def set_sort(self, col, desc):
        self.sort_col, self.sort_desc = col, desc
        self.update_sort_indicator()
        self.render()

    def clear_sort(self):
        self.sort_col = None
        self.update_sort_indicator()
        self.render()

    def fix_sort(self):
        """지금 보이는 정렬 순서를 사용자 순서로 저장."""
        if self.sort_col is None:
            self.statusBar().showMessage("이미 사용자 순서로 보고 있어요.", 4000)
            return
        self.apply_order(list(self.row_ids))
        self.clear_sort()
        self.statusBar().showMessage("정렬된 순서를 사용자 순서로 저장했어요.", 4000)

    def apply_order(self, ids):
        """ids(화면 순서)대로 저장. 다른 포트폴리오 행의 상대 순서는 그대로 둠."""
        if not ids:
            return
        marks = ",".join("?" * len(ids))
        slots = sorted(r["sort"] for r in
                       self.db.q(f"SELECT sort FROM holdings WHERE id IN ({marks})", ids))
        for hid, slot in zip(ids, slots):
            self.db.c.execute("UPDATE holdings SET sort=? WHERE id=?", (slot, hid))
        self.db.c.commit()

    def reorder(self, src, ins):
        """src번 행을 ins 위치(원래 목록 기준 끼워 넣을 자리)로 옮김."""
        ids = list(self.row_ids)
        if not (0 <= src < len(ids)):
            return
        if self.sort_col is not None:  # 정렬 중이면 지금 순서를 먼저 사용자 순서로 고정
            self.apply_order(ids)
            self.sort_col = None
            self.update_sort_indicator()
            self.statusBar().showMessage("정렬된 순서를 사용자 순서로 저장했어요.", 4000)
        item = ids.pop(src)
        if ins > src:
            ins -= 1
        ins = max(0, min(ins, len(ids)))
        ids.insert(ins, item)
        self.apply_order(ids)
        self.render()
        self.table.selectRow(ins)

    def move_selected(self, delta):
        r = self.table.currentRow()
        if r < 0 or r >= len(self.row_ids):
            QMessageBox.information(self, "안내", "표에서 옮길 종목을 먼저 선택해 주세요.")
            return
        new = r + delta
        if not (0 <= new < len(self.row_ids)):
            return
        self.reorder(r, new + 1 if delta > 0 else new)

    def show_div_help(self):
        QMessageBox.information(
            self, "배당 화면 보는 법",
            "✔ 표시는 회사가 이미 발표한 '확정' 배당 일정이에요 (지급일도 발표된 날짜).\n\n"
            "아직 발표되지 않은 달은 과거 12개월 기록을 1년 뒤로 옮긴 '예상치'이고, 지급일은 그 종목의 "
            "과거 '배당락일→지급일' 간격으로 추정해요.\n\n"
            "한국 종목은 지급일 자료를 구할 수 없어 '발표 후 확인'으로 표시돼요.\n\n"
            "금액은 기본 세전이에요. '세후로 보기'를 켜면 미국 15%, 한국 15.4%를 뺀 추정값을 보여 줘요.\n\n"
            "'지급 예상월 기준으로 보기'를 켜면 월별 표와 막대 그래프가 돈이 들어오는 달 기준으로 바뀌어요.")

    def on_pay_basis_changed(self, *_):
        self.db.set_setting("div_paybasis", "1" if self.pay_chk.isChecked() else "0")
        self.render()

    def on_tax_changed(self, *_):
        self.db.set_setting("div_aftertax", "1" if self.tax_chk.isChecked() else "0")
        self.render()

    # ----- 장 상태 / 휴장일 -----
    def update_market_status(self, now=None):
        now = now or datetime.now(timezone.utc)
        kst = now.astimezone(KST)
        et, dst = us_eastern(now)
        kr = market_status(KR_SESSIONS, kst, KR_HOLIDAYS)
        us = market_status(US_SESSIONS, et, US_HOLIDAYS, US_EARLY_SESSIONS, US_EARLY)
        color = {"open": "#2e7d32", "ext": "#ef6c00", "closed": "#9e9e9e"}

        def seg(title, st):
            name, kind, detail = st
            return (f"<span style='color:{color[kind]}'>●</span> <b>{title}</b> {name}"
                    f"<span style='color:#666'> ({detail})</span>")

        self.market_label.setText(seg("한국장", kr) + " &nbsp;│&nbsp; " + seg("미국장", us))
        zone = "서머타임" if dst else "표준시"
        self.market_label.setToolTip(
            f"한국 {kst:%m/%d %H:%M}({WD[kst.weekday()]}) · 미국 동부 {et:%m/%d %H:%M}"
            f"({WD[et.weekday()]}, {zone})")
        shift = 9 - (-4 if dst else -5)  # 미국 동부 → 한국 시각 차이
        us_hours = " · ".join(
            f"{n} {_shift_text(s, shift)}–{_shift_text(e, shift)}" for s, e, n, _ in US_SESSIONS)
        kr_hours = " · ".join(
            f"{n} {s:%H:%M}–{e:%H:%M}" for s, e, n, _ in KR_SESSIONS if n != "시가 단일가")
        self.hol_info.setText(
            f"<b>지금</b> 한국 {kst:%H:%M}({WD[kst.weekday()]}) · 미국 동부 {et:%H:%M}"
            f"({WD[et.weekday()]}, {zone})<br>"
            f"{seg('한국장', kr)} &nbsp;&nbsp; {seg('미국장', us)}<br>"
            f"<span style='color:#666; font-size:12px'>한국 거래 시간: {kr_hours}<br>"
            f"미국 거래 시간(한국 시각, {zone} 기준): {us_hours}</span>")
        if self._hol_date != kst.date():  # 날짜가 바뀌면 '남은 날'을 새로 계산
            self._hol_date = kst.date()
            self.render_holidays(now)

    def render_holidays(self, now=None):
        now = now or datetime.now(timezone.utc)
        today_kr = now.astimezone(KST).date()
        today_us = us_eastern(now)[0].date()
        mode = self.hol_filter.currentIndex()  # 0=한국+미국, 1=한국, 2=미국
        show_past = self.hol_past.isChecked()
        kr_map = {date.fromisoformat(k): v for k, v in KR_HOLIDAYS.items()}
        us_map = {date.fromisoformat(k): v for k, v in US_HOLIDAYS.items()}
        entries = []  # (날짜, 시장, 구분, 사유, 기준일)
        for d in sorted(set(kr_map) | set(us_map)):
            kr = kr_map.get(d) if mode in (0, 1) else None
            us = us_map.get(d) if mode in (0, 2) else None
            if kr and d.year >= KR_ESTIMATE_FROM:
                kr += " (예상)"
            if kr and us:
                same = kr.replace(" (예상)", "") == us
                entries.append((d, "한국·미국", "휴장", kr if same else f"{kr} / {us}", today_kr))
            elif kr:
                entries.append((d, "한국", "휴장", kr, today_kr))
            elif us:
                entries.append((d, "미국", "휴장", us, today_us))
        if mode in (0, 2):
            for k, v in US_EARLY.items():
                entries.append((date.fromisoformat(k), "미국", "조기 마감 (오후 1시, 미국 동부)", v, today_us))
        entries.sort(key=lambda e: e[0])
        if not show_past:
            entries = [e for e in entries if (e[0] - e[4]).days >= 0]
        colors = {"한국": QColor("#1565c0"), "미국": QColor("#c62828"), "한국·미국": QColor("#6a1b9a")}
        self.htable.setRowCount(len(entries))
        for i, (d, mk, kind, reason, ref) in enumerate(entries):
            diff = (d - ref).days
            left = "오늘" if diff == 0 else f"D-{diff}" if diff > 0 else f"{-diff}일 전"
            row = [cell(d.isoformat(), False), cell(WD[d.weekday()], False),
                   cell(mk, False, colors[mk]), cell(kind, False), cell(reason, False),
                   cell(left, False)]
            for j, c in enumerate(row):
                self.htable.setItem(i, j, c)
        if entries and self.hol_cols.need_autosize:
            self.hol_cols.autosize()

    # ===================== 새 기능: 공통 그래프 도우미 =====================
    def make_line_chart(self, title, lines, y_fmt="%.0f"):
        """lines=[(이름, [(날짜 'YYYY-MM-DD', 값), ...], 색)] → 날짜 축 선 그래프"""
        chart = QChart()
        chart.setTitle(title)
        xs, ys = [], []
        for name, pts, color in lines:
            ser = QLineSeries()
            ser.setName(name)
            pen = ser.pen()
            pen.setColor(QColor(color))
            pen.setWidth(2)
            ser.setPen(pen)
            for d, v in pts:
                ms = int(datetime.strptime(d, "%Y-%m-%d").replace(
                    hour=12, tzinfo=timezone.utc).timestamp() * 1000)
                ser.append(ms, float(v))
                xs.append(ms)
                ys.append(float(v))
            chart.addSeries(ser)
        ax = QDateTimeAxis()
        ax.setFormat("yy.MM.dd")
        ax.setTickCount(6)
        ay = QValueAxis()
        ay.setLabelFormat(y_fmt)
        chart.addAxis(ax, Qt.AlignBottom)
        chart.addAxis(ay, Qt.AlignLeft)
        for ser in chart.series():
            ser.attachAxis(ax)
            ser.attachAxis(ay)
        if xs:
            lo, hi = min(xs), max(xs)
            if hi == lo:
                hi = lo + 86400000
            ax.setRange(QDateTime.fromMSecsSinceEpoch(lo), QDateTime.fromMSecsSinceEpoch(hi))
        if ys:
            lo, hi = min(ys), max(ys)
            pad = (hi - lo) * 0.08 or max(abs(hi) * 0.05, 1.0)
            ay.setRange(lo - pad, hi + pad)
        chart.legend().setAlignment(Qt.AlignBottom)
        return chart

    def make_xy_chart(self, title, lines, y_fmt="%.0f", x_title="연차"):
        """lines=[(이름, [(x, y), ...], 색)] → 숫자 축 선 그래프 (x는 연차 등)"""
        chart = QChart()
        chart.setTitle(title)
        xs, ys = [], []
        for name, pts, color in lines:
            ser = QLineSeries()
            ser.setName(name)
            pen = ser.pen()
            pen.setColor(QColor(color))
            pen.setWidth(2)
            ser.setPen(pen)
            for x, y in pts:
                ser.append(float(x), float(y))
                xs.append(float(x))
                ys.append(float(y))
            chart.addSeries(ser)
        ax = QValueAxis()
        ax.setLabelFormat("%d")
        ax.setTitleText(x_title)
        ay = QValueAxis()
        ay.setLabelFormat(y_fmt)
        chart.addAxis(ax, Qt.AlignBottom)
        chart.addAxis(ay, Qt.AlignLeft)
        for ser in chart.series():
            ser.attachAxis(ax)
            ser.attachAxis(ay)
        if xs:
            lo, hi = min(xs), max(xs)
            ax.setRange(lo, hi if hi > lo else lo + 1)
            ax.setTickCount(int(min(max(hi - lo + 1, 2), 11)))
        if ys:
            lo, hi = min(ys), max(ys)
            pad = (hi - lo) * 0.08 or max(abs(hi) * 0.05, 1.0)
            ay.setRange(max(lo - pad, 0) if lo >= 0 else lo - pad, hi + pad)
        chart.legend().setAlignment(Qt.AlignBottom)
        return chart

    # ===================== 자산 추이 =====================
    def build_trend_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        bar = QHBoxLayout()
        bar.addWidget(QLabel("기간"))
        self.trend_period = QComboBox()
        self.trend_period.addItems(["1개월", "3개월", "6개월", "1년", "전체"])
        self.trend_period.setCurrentIndex(4)
        bar.addWidget(self.trend_period)
        bar.addStretch()
        v.addLayout(bar)
        self.trend_label = QLabel()
        self.trend_label.setTextFormat(Qt.RichText)
        self.trend_label.setWordWrap(True)
        self.trend_label.setStyleSheet(
            "background:#f6f8fa; border:1px solid #d0d7de; border-radius:8px; padding:10px;")
        v.addWidget(self.trend_label)
        self.trend_view = QChartView()
        self.trend_view.setRenderHint(QPainter.Antialiasing)
        self.trend_view.setMinimumHeight(260)
        v.addWidget(self.trend_view, 3)
        self.trend_table = QTableWidget(0, 5)
        self.trend_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.trend_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        v.addWidget(self.trend_table, 2)
        note = QLabel("시세를 불러올 때 하루에 한 번(같은 날은 덮어쓰기) 자동으로 기록돼요. 총 평가금액의 변화에는 "
                      "추가로 넣은 투자금도 포함되니, 투자금 선과 함께 보면 '내가 넣은 돈'과 '불어난 금액'을 구분할 수 있어요.")
        note.setWordWrap(True)
        note.setStyleSheet("color:#666; font-size:11px;")
        v.addWidget(note)
        self.trend_period.currentIndexChanged.connect(lambda *_: self.render_trend())
        return w

    def save_snapshot(self):
        """시세를 정상으로 받았을 때 하루 한 번(같은 날은 덮어쓰기) 자산을 기록해요."""
        fx = self.prices.get("KRW=X")
        rows = self.db.q("SELECT * FROM holdings")
        if not fx or not rows:
            return
        for h in rows:  # 시세를 못 받은 종목이 있으면 기록하지 않음 (값이 잘못 떨어져 보이는 것을 방지)
            if h["ticker"] and not ((h["manual_price"] or 0) > 0) and not self.prices.get(h["ticker"]):
                return
        by = {}
        for h in rows:
            c = self.calc(h, fx)
            for key in (h["portfolio_id"], 0):
                a = by.setdefault(key, [0.0, 0.0])
                a[0] += c["value"]
                a[1] += c["cost"]
        today = date.today().isoformat()
        for key, (val, cost) in by.items():
            self.db.c.execute(
                "INSERT OR REPLACE INTO asset_history(date,pf,total,invested,fx) VALUES(?,?,?,?,?)",
                (today, key, val, cost, fx))
        self.db.c.commit()

    def render_trend(self):
        pf = 0 if self.pid() is None else self.pid()
        rows = self.db.q("SELECT date,total,invested,fx FROM asset_history WHERE pf=? ORDER BY date", (pf,))
        days = {0: 30, 1: 91, 2: 182, 3: 365}.get(self.trend_period.currentIndex())
        if days:
            cutoff = (date.today() - timedelta(days=days)).isoformat()
            rows = [r for r in rows if r["date"] >= cutoff]
        usd = self.usd()
        unit = "USD" if usd else "원"

        def cv(r, key):
            return r[key] / r["fx"] if usd and r["fx"] else r[key]

        self.trend_table.setHorizontalHeaderLabels(
            ["날짜", f"총 평가금액({unit})", f"투자금({unit})", f"평가 손익({unit})", "수익률(%)"])
        if not rows:
            self.trend_label.setText("아직 기록이 없어요. 시세를 불러오면 오늘 값이 기록되고, 매일 쌓여요.")
            self.trend_view.setChart(self.make_line_chart("자산 추이", []))
            self.trend_table.setRowCount(0)
            return
        tot = [(r["date"], cv(r, "total")) for r in rows]
        inv = [(r["date"], cv(r, "invested")) for r in rows]
        first, last = tot[0][1], tot[-1][1]
        diff = last - first
        pct = diff / first * 100 if first else 0.0
        hi = max(tot, key=lambda t: t[1])
        lo = min(tot, key=lambda t: t[1])
        fm = (lambda x: f"${x:,.2f}") if usd else (lambda x: f"{x:,.0f}원")
        self.trend_label.setText(
            f"<b>기록 {len(rows)}일</b> ({rows[0]['date']} ~ {rows[-1]['date']}) &nbsp;·&nbsp; "
            f"<b>시작</b> {fm(first)} → <b>현재</b> {fm(last)} ({'+' if diff >= 0 else '-'}{fm(abs(diff))}, "
            f"{pct:+.1f}%)<br><b>최고</b> {fm(hi[1])} ({hi[0]}) &nbsp;·&nbsp; <b>최저</b> {fm(lo[1])} ({lo[0]})")
        self.trend_view.setChart(self.make_line_chart(
            f"자산 추이 ({unit})", [("총 평가금액", tot, "#4E79A7"), ("투자금", inv, "#BAB0AC")],
            "%.0f" if not usd else "%.0f"))
        show = rows[::-1][:120]
        self.trend_table.setRowCount(len(show))
        for i, r in enumerate(show):
            t, c = cv(r, "total"), cv(r, "invested")
            pl = t - c
            rr = pl / c * 100 if c else 0.0
            col = UP if pl > 0 else DOWN if pl < 0 else None
            vals = [cell(r["date"], False), cell(f"{t:,.2f}" if usd else f"{t:,.0f}"),
                    cell(f"{c:,.2f}" if usd else f"{c:,.0f}"),
                    cell(f"{pl:,.2f}" if usd else f"{pl:,.0f}", color=col), cell(f"{rr:+.2f}", color=col)]
            for j, it in enumerate(vals):
                self.trend_table.setItem(i, j, it)

    # ===================== 리스크 분석 =====================
    RISK_HEAD = ["종목", "비중(%)", "변동성(연,%)", "최대낙폭(%)", "샤프", "베타(시장 대비)", "1년 수익률(%)"]

    def build_risk_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        self.risk_label = QLabel()
        self.risk_label.setTextFormat(Qt.RichText)
        self.risk_label.setWordWrap(True)
        self.risk_label.setStyleSheet(
            "background:#f6f8fa; border:1px solid #d0d7de; border-radius:8px; padding:10px; font-size:14px;")
        v.addWidget(self.risk_label)
        self.risk_table = QTableWidget(0, len(self.RISK_HEAD))
        self.risk_table.setHorizontalHeaderLabels(self.RISK_HEAD)
        self.risk_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.risk_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        v.addWidget(self.risk_table, 3)
        v.addWidget(QLabel("종목 간 상관관계 (빨강=같이 움직임, 파랑=반대로 움직임, 흰색=무관)"))
        self.corr_table = QTableWidget(0, 0)
        self.corr_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.corr_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        v.addWidget(self.corr_table, 3)
        note = QLabel("최근 약 1년 일별 종가 기준의 참고용 지표예요(환율 변동은 반영하지 않음). 베타는 미국 종목은 S&P500, "
                      "한국 종목은 코스피 대비예요. 포트폴리오 값은 현재 보유 비중을 그대로 가정해 계산해요.")
        note.setWordWrap(True)
        note.setStyleSheet("color:#666; font-size:11px;")
        v.addWidget(note)
        return w

    @staticmethod
    def heat_color(c):
        if c is None:
            return None
        c = max(-1.0, min(1.0, c))
        if c >= 0:
            return QColor(255, int(255 - 130 * c), int(255 - 130 * c))
        return QColor(int(255 + 130 * c), int(255 + 130 * c), 255)

    def render_risk(self):
        agg = {}
        for r in self.last_rows:
            t = r["ticker"]
            ser = self.series.get(t) if t else None
            if not ser or len(ser) < 40:
                continue
            a = agg.setdefault(t, dict(name=r["name"], value=0.0, market=r["market"], ser=ser))
            a["value"] += r["value"]
        items = sorted(agg.items(), key=lambda kv: -kv[1]["value"])
        tv = self.last_tv
        if not items:
            self.risk_label.setText("시세를 불러오면 계산돼요. (티커가 있고 시세 기록이 충분한 종목만 대상이에요.)")
            self.risk_table.setRowCount(0)
            self.corr_table.setRowCount(0)
            self.corr_table.setColumnCount(0)
            return
        bench = {"미국": series_returns(self.series.get("^GSPC") or []),
                 "한국": series_returns(self.series.get("^KS11") or [])}
        cov = sum(a["value"] for _, a in items)
        parts, rows_out, wvol = [], [], 0.0
        for t, a in items:
            rets = series_returns(a["ser"])
            a["rets"] = rets
            vals = [x for _, x in rets]
            vol = ann_vol(vals)
            a["vol"] = vol
            wvol += a["value"] * vol
            bt = None
            if bench.get(a["market"]):
                xs, ys = align_returns(rets, bench[a["market"]])
                bt = beta_of(xs, ys)
            r1y = (self.stats.get(t) or {}).get("ret1y")
            rows_out.append((a["name"], a["value"] / tv * 100 if tv else 0.0, vol,
                             max_dd([c for _, c in a["ser"]]), sharpe_ratio(vals), bt, r1y))
            parts.append((a["value"], rets))
        wvol /= cov if cov else 1
        port = blend_returns(parts)
        pv = [x for _, x in port]
        pvol = ann_vol(pv)
        pidx = cum_index(port)
        pmdd = max_dd([100.0] + [x for _, x in pidx])
        psh = sharpe_ratio(pv)
        pb = {}
        for k, key in (("S&P500", "미국"), ("코스피", "한국")):
            xs, ys = align_returns(port, bench[key]) if bench[key] else ([], [])
            pb[k] = beta_of(xs, ys)

        def f2(x):
            return f"{x:.2f}" if x is not None else "-"

        self.risk_label.setText(
            f"<b>포트폴리오 변동성(연)</b> {pvol:.1f}% &nbsp;·&nbsp; <b>최대낙폭</b> {pmdd:.1f}% &nbsp;·&nbsp; "
            f"<b>샤프</b> {f2(psh)} &nbsp;·&nbsp; <b>베타</b> S&P500 {f2(pb['S&P500'])} / 코스피 {f2(pb['코스피'])}"
            f"<br>개별 종목 평균 변동성 {wvol:.1f}% → 합친 변동성 {pvol:.1f}% "
            f"(<b>분산 효과 {wvol - pvol:+.1f}%p</b>) &nbsp;·&nbsp; "
            f"<span style='color:#666'>계산에 포함된 자산: 평가금액의 {cov / tv * 100 if tv else 0:.0f}%</span>")
        self.risk_table.setRowCount(len(rows_out))
        for i, (nm, wt, vol, mdd, sh, bt, r1y) in enumerate(rows_out):
            col = UP if r1y and r1y > 0 else DOWN if r1y and r1y < 0 else None
            vals = [cell(nm, False), cell(f"{wt:.1f}"), cell(f"{vol:.1f}"), cell(f"{mdd:.1f}", color=DOWN),
                    cell(f2(sh)), cell(f2(bt)), cell(f"{r1y:+.1f}" if r1y is not None else "-", color=col)]
            for j, it in enumerate(vals):
                self.risk_table.setItem(i, j, it)
        top = items[:12]
        names = [(a["name"] if len(a["name"]) <= 7 else a["name"][:6] + "…") for _, a in top]
        n = len(top)
        self.corr_table.setRowCount(n)
        self.corr_table.setColumnCount(n)
        self.corr_table.setHorizontalHeaderLabels(names)
        self.corr_table.setVerticalHeaderLabels(names)
        for i in range(n):
            for j in range(n):
                if i == j:
                    c = 1.0
                else:
                    xs, ys = align_returns(top[i][1]["rets"], top[j][1]["rets"])
                    c = corr_of(xs, ys)
                it = cell(f"{c:.2f}" if c is not None else "-", False)
                hc = self.heat_color(c)
                if hc is not None:
                    it.setBackground(hc)
                self.corr_table.setItem(i, j, it)

    # ===================== 벤치마크 비교 =====================
    def build_bench_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        bar = QHBoxLayout()
        bar.addWidget(QLabel("기간"))
        self.bench_period = QComboBox()
        self.bench_period.addItems(["1개월", "3개월", "6개월", "1년"])
        self.bench_period.setCurrentIndex(3)
        bar.addWidget(self.bench_period)
        bar.addStretch()
        v.addLayout(bar)
        self.bench_view = QChartView()
        self.bench_view.setRenderHint(QPainter.Antialiasing)
        self.bench_view.setMinimumHeight(280)
        v.addWidget(self.bench_view, 3)
        self.bench_table = QTableWidget(0, 5)
        self.bench_table.setHorizontalHeaderLabels(["", "1개월(%)", "3개월(%)", "6개월(%)", "1년(%)"])
        self.bench_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.bench_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        v.addWidget(self.bench_table, 1)
        note = QLabel("내 포트폴리오는 '지금 보유한 종목과 비중을 과거에도 그대로 들고 있었다면'이라고 가정한 참고용 값이에요. "
                      "실제 매매 시점, 환율 변동, 배당은 반영하지 않아요. 벤치마크는 S&P500과 코스피예요.")
        note.setWordWrap(True)
        note.setStyleSheet("color:#666; font-size:11px;")
        v.addWidget(note)
        self.bench_period.currentIndexChanged.connect(lambda *_: self.render_bench())
        return w

    @staticmethod
    def period_return(series, days):
        """[(날짜, 값)]에서 최근 days일 수익률(%)."""
        if len(series) < 2:
            return None
        last_d = datetime.strptime(series[-1][0], "%Y-%m-%d")
        target = (last_d - timedelta(days=days)).strftime("%Y-%m-%d")
        prev = [v for d, v in series if d <= target]
        return (series[-1][1] / prev[-1] - 1) * 100 if prev and prev[-1] else None

    def render_bench(self):
        days = {0: 30, 1: 91, 2: 182, 3: 365}[self.bench_period.currentIndex()]
        cutoff = (date.today() - timedelta(days=days)).isoformat()
        parts = []
        for r in self.last_rows:
            t = r["ticker"]
            ser = self.series.get(t) if t else None
            if ser and len(ser) > 20:
                parts.append((r["value"], series_returns(ser)))
        full = cum_index(blend_returns(parts))
        lines, rows = [], []
        names = [("내 포트폴리오", full, "#4E79A7"),
                 ("S&P500", self.series.get("^GSPC") or [], "#E15759"),
                 ("코스피", self.series.get("^KS11") or [], "#59A14F")]
        for nm, ser, color in names:
            win = [(d, v) for d, v in ser if d >= cutoff]
            if len(win) >= 2:
                base = win[0][1]
                lines.append((nm, [(d, v / base * 100) for d, v in win], color))
            rows.append((nm, [self.period_return(ser, dd) for dd in (30, 91, 182, 365)]))
        self.bench_view.setChart(self.make_line_chart("기간 수익률 비교 (시작=100)", lines, "%.0f"))
        self.bench_table.setRowCount(len(rows))
        for i, (nm, rets) in enumerate(rows):
            cells = [cell(nm, False)]
            for x in rets:
                col = UP if x and x > 0 else DOWN if x and x < 0 else None
                cells.append(cell(f"{x:+.1f}" if x is not None else "-", color=col))
            for j, it in enumerate(cells):
                self.bench_table.setItem(i, j, it)

    # ===================== 리밸런싱 도우미 =====================
    REB_HEAD = ["항목", "현재 금액(원)", "현재 비중(%)", "목표 비중(%) ✎", "차이(%p)",
                "조정 금액(원) (+매수 / -매도)", "조정 수량"]

    def build_rebalance_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        bar = QHBoxLayout()
        bar.addWidget(QLabel("기준"))
        self.reb_mode = QComboBox()
        self.reb_mode.addItems(["자산군별", "종목별"])
        bar.addWidget(self.reb_mode)
        bar.addWidget(QLabel("추가 투자금"))
        self.reb_cash = QDoubleSpinBox()
        self.reb_cash.setRange(0, 1e12)
        self.reb_cash.setDecimals(2)
        self.reb_cash.setToolTip("이번에 새로 넣을 돈이 있으면 입력하세요 (표시 통화 기준)")
        bar.addWidget(self.reb_cash)
        for text, how in (("현재 비중으로 채우기", "cur"), ("동일 비중", "eq"), ("목표 비우기", "clear")):
            b = QPushButton(text)
            b.clicked.connect(lambda _=False, how=how: self.reb_fill(how))
            bar.addWidget(b)
        bar.addStretch()
        v.addLayout(bar)
        self.reb_label = QLabel()
        self.reb_label.setTextFormat(Qt.RichText)
        self.reb_label.setWordWrap(True)
        v.addWidget(self.reb_label)
        self.reb_table = QTableWidget(0, len(self.REB_HEAD))
        self.reb_table.setHorizontalHeaderLabels(self.REB_HEAD)
        self.reb_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        v.addWidget(self.reb_table, 1)
        note = QLabel("'목표 비중' 칸을 더블클릭해서 숫자(%)를 입력하세요. 조정 금액이 +면 더 사야 하고, -면 줄여야 해요. "
                      "추가 투자금을 넣으면 그 돈까지 포함해서 계산해요. 참고용 계산이며 세금·수수료는 반영하지 않아요.")
        note.setWordWrap(True)
        note.setStyleSheet("color:#666; font-size:11px;")
        v.addWidget(note)
        self._reb_busy = False
        self.reb_table.itemChanged.connect(self.on_reb_edit)
        self.reb_mode.currentIndexChanged.connect(lambda *_: self.render_rebalance())
        self.reb_cash.valueChanged.connect(lambda *_: self.render_rebalance())
        return w

    def reb_key(self):
        return f"reb_{'all' if self.pid() is None else self.pid()}_{self.reb_mode.currentIndex()}"

    def reb_items(self):
        mode = self.reb_mode.currentIndex()
        fx = self.last_fx
        agg = {}
        for r in self.last_rows:
            k = r["category"] if mode == 0 else r["name"]
            a = agg.setdefault(k, dict(value=0.0, price=None, rate=1.0))
            a["value"] += r["value"]
            a["price"] = r["price"]
            a["rate"] = fx if r["currency"] == "USD" else 1.0
        items = sorted(((k, a["value"]) for k, a in agg.items()), key=lambda kv: -kv[1])
        return items, agg

    def reb_targets_load(self):
        try:
            return json.loads(self.db.get_setting(self.reb_key(), "{}"))
        except Exception:
            return {}

    def render_rebalance(self):
        fx = self.last_fx
        mode = self.reb_mode.currentIndex()
        items, agg = self.reb_items()
        targets = self.reb_targets_load()
        cash_krw = self.reb_cash.value() * (fx if self.usd() else 1.0)
        plan = rebalance_plan(items, targets, cash_krw)
        unit = "USD" if self.usd() else "원"
        heads = [t.replace("(원)", f"({unit})") for t in self.REB_HEAD]
        heads[0] = "자산군" if mode == 0 else "종목"
        self._reb_busy = True
        try:
            self.reb_table.setHorizontalHeaderLabels(heads)
            self.reb_table.setRowCount(len(plan))
            for i, (k, val, cur, t, diff, adj) in enumerate(plan):
                row = [ro(cell(k, False)), ro(cell(self.num(val, fx))), ro(cell(f"{cur:.1f}")),
                       cell(f"{t:.1f}" if t is not None else "")]
                if diff is None:
                    row += [ro(cell("-")), ro(cell("-")), ro(cell("-"))]
                else:
                    col = UP if adj > 0 else DOWN if adj < 0 else None
                    sign = "+" if adj > 0 else ""
                    qty_txt = "-"
                    a = agg.get(k)
                    if mode == 1 and a and a["price"]:
                        qty_txt = f"{adj / (a['price'] * a['rate']):+,.2f}"
                    row += [ro(cell(f"{diff:+.1f}", color=col)), ro(cell(f"{sign}{self.num(adj, fx)}", color=col)),
                            ro(cell(qty_txt))]
                for j, it in enumerate(row):
                    self.reb_table.setItem(i, j, it)
        finally:
            self._reb_busy = False
        tsum = sum(targets.get(k, 0.0) for k, _ in items)
        if not items:
            self.reb_label.setText("보유 종목을 추가하면 계산할 수 있어요.")
        else:
            ok = abs(tsum - 100) < 0.05
            color = "#2e7d32" if ok else "#c62828"
            hint = "합계가 맞아요" if ok else ("합계가 100%가 되도록 맞춰 주세요" if targets else "목표 비중을 입력해 보세요")
            self.reb_label.setText(f"<b>목표 비중 합계</b> <span style='color:{color}'>{tsum:.1f}%</span> ({hint})")

    def on_reb_edit(self, item):
        if self._reb_busy or item.column() != 3:
            return
        key_item = self.reb_table.item(item.row(), 0)
        if key_item is None:
            return
        targets = self.reb_targets_load()
        text = item.text().replace("%", "").strip()
        if text == "":
            targets.pop(key_item.text(), None)
        else:
            try:
                targets[key_item.text()] = float(text)
            except ValueError:
                QTimer.singleShot(0, self.render_rebalance)
                return
        self.db.set_setting(self.reb_key(), json.dumps(targets))
        QTimer.singleShot(0, self.render_rebalance)

    def reb_fill(self, how):
        items, _ = self.reb_items()
        total = sum(v for _, v in items)
        if how == "cur" and total:
            targets = {k: round(v / total * 100, 1) for k, v in items}
        elif how == "eq" and items:
            targets = {k: round(100.0 / len(items), 1) for k, _ in items}
        else:
            targets = {}
        self.db.set_setting(self.reb_key(), json.dumps(targets))
        self.render_rebalance()

    # ===================== 시나리오 시뮬레이션 =====================
    def build_scenario_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        form = QFormLayout()
        self.sc_fx, self.sc_us, self.sc_kr, self.sc_ot = (QDoubleSpinBox() for _ in range(4))
        for sp, label in ((self.sc_fx, "환율(달러/원) 변화"), (self.sc_us, "미국 종목 주가 변화"),
                          (self.sc_kr, "한국 종목 주가 변화"), (self.sc_ot, "기타(금·채권 등) 변화")):
            sp.setRange(-90, 500)
            sp.setDecimals(1)
            sp.setSuffix(" %")
            sp.setSingleStep(1.0)
            sp.valueChanged.connect(lambda *_: self.render_scenario())
            form.addRow(label, sp)
        v.addLayout(form)
        bar = QHBoxLayout()
        for text, args in (("환율 +10%", dict(fxp=10)), ("환율 -10%", dict(fxp=-10)),
                           ("미국 -20%", dict(us=-20)), ("한국 -20%", dict(kr=-20)),
                           ("모두 -10%", dict(us=-10, kr=-10, ot=-10)), ("초기화", {})):
            b = QPushButton(text)
            b.clicked.connect(lambda _=False, args=args: self.scen_preset(**args))
            bar.addWidget(b)
        bar.addStretch()
        v.addLayout(bar)
        self.sc_label = QLabel()
        self.sc_label.setTextFormat(Qt.RichText)
        self.sc_label.setWordWrap(True)
        self.sc_label.setStyleSheet(
            "background:#f6f8fa; border:1px solid #d0d7de; border-radius:8px; padding:10px; font-size:15px;")
        v.addWidget(self.sc_label)
        self.sc_table = QTableWidget(0, 5)
        self.sc_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.sc_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        v.addWidget(self.sc_table, 1)
        note = QLabel("'만약 ~라면' 가정으로 계산한 참고용 값이에요. 달러 자산은 환율이 오르면 원화 가치가 같이 올라가요. "
                      "예측이 아니라 내 자산이 어디에 민감한지 보는 용도예요.")
        note.setWordWrap(True)
        note.setStyleSheet("color:#666; font-size:11px;")
        v.addWidget(note)
        return w

    def scen_preset(self, fxp=0, us=0, kr=0, ot=0):
        for sp, val in ((self.sc_fx, fxp), (self.sc_us, us), (self.sc_kr, kr), (self.sc_ot, ot)):
            sp.blockSignals(True)
            sp.setValue(val)
            sp.blockSignals(False)
        self.render_scenario()

    def render_scenario(self):
        fx = self.last_fx
        fxp = self.sc_fx.value()
        mk = {"미국": self.sc_us.value(), "한국": self.sc_kr.value(), "기타": self.sc_ot.value()}
        res = scenario_values(self.last_rows, fxp, mk)
        t0 = sum(h["value"] for h, _, _ in res)
        t1 = sum(v for _, v, _ in res)
        c0 = sum(h["cost"] for h, _, _ in res)
        c1 = sum(c for _, _, c in res)
        diff = t1 - t0
        pct = diff / t0 * 100 if t0 else 0.0
        col = "#d32f2f" if diff > 0 else "#1976d2" if diff < 0 else "#000"
        sign = "+" if diff >= 0 else "-"
        self.sc_label.setText(
            f"환율 {fx:,.0f}원 → <b>{fx * (1 + fxp / 100):,.0f}원</b><br>"
            f"총 평가금액 {self.money(t0, fx)} → <b>{self.money(t1, fx)}</b> "
            f"<span style='color:{col}'>({sign}{self.money(abs(diff), fx)}, {pct:+.1f}%)</span><br>"
            f"평가 손익 {self.money(t0 - c0, fx)} → <b>{self.money(t1 - c1, fx)}</b>")
        unit = "USD" if self.usd() else "원"
        self.sc_table.setHorizontalHeaderLabels(
            ["시장", f"현재({unit})", f"시나리오({unit})", f"변화({unit})", "비중 (현재 → 시나리오)"])
        by = {}
        for h, v, _ in res:
            a = by.setdefault(h["market"], [0.0, 0.0])
            a[0] += h["value"]
            a[1] += v
        order = [m for m in ("미국", "한국", "기타") if m in by] + [m for m in by if m not in ("미국", "한국", "기타")]
        self.sc_table.setRowCount(len(order))
        for i, m in enumerate(order):
            a0, a1 = by[m]
            d = a1 - a0
            c = UP if d > 0 else DOWN if d < 0 else None
            vals = [cell(m, False), cell(self.num(a0, fx)), cell(self.num(a1, fx)),
                    cell(("+" if d > 0 else "") + self.num(d, fx), color=c),
                    cell(f"{(a0 / t0 * 100 if t0 else 0):.1f}% → {(a1 / t1 * 100 if t1 else 0):.1f}%", False)]
            for j, it in enumerate(vals):
                self.sc_table.setItem(i, j, it)

    # ===================== 배당 목표 · 재투자 시뮬레이션 =====================
    GOAL_HEAD = ["연차", "평가금액(원)", "연 배당금(원)", "월 평균(원)", "누적 배당(원)",
                 "연 배당금 · 재투자 안 함(원)", "누적 배당 · 재투자 안 함(원)"]

    def build_goal_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        row = QHBoxLayout()
        row.addWidget(QLabel("월 목표 배당금"))
        self.goal_spin = QDoubleSpinBox()
        self.goal_spin.setRange(0, 1e12)
        self.goal_spin.setDecimals(2)
        self.goal_spin.valueChanged.connect(self.on_goal_changed)
        row.addWidget(self.goal_spin)
        self.goal_bar = QProgressBar()
        self.goal_bar.setRange(0, 100)
        row.addWidget(self.goal_bar, 1)
        v.addLayout(row)
        self.goal_label = QLabel()
        self.goal_label.setTextFormat(Qt.RichText)
        self.goal_label.setWordWrap(True)
        self.goal_label.setStyleSheet(
            "background:#f6f8fa; border:1px solid #d0d7de; border-radius:8px; padding:10px;")
        v.addWidget(self.goal_label)
        form = QHBoxLayout()
        self.sim_years = QSpinBox()
        self.sim_years.setRange(1, 40)
        self.sim_years.setValue(10)
        self.sim_g, self.sim_dg, self.sim_contrib = QDoubleSpinBox(), QDoubleSpinBox(), QDoubleSpinBox()
        for sp, val in ((self.sim_g, 5.0), (self.sim_dg, 3.0)):
            sp.setRange(-50, 100)
            sp.setDecimals(1)
            sp.setSuffix(" %")
            sp.setValue(val)
        self.sim_contrib.setRange(0, 1e12)
        self.sim_contrib.setDecimals(2)
        for label, wd in (("기간(년)", self.sim_years), ("연 주가 상승률", self.sim_g),
                          ("연 배당 성장률", self.sim_dg), ("매년 추가 투자금", self.sim_contrib)):
            form.addWidget(QLabel(label))
            form.addWidget(wd)
        form.addStretch()
        v.addLayout(form)
        self.goal_view = QChartView()
        self.goal_view.setRenderHint(QPainter.Antialiasing)
        self.goal_view.setMinimumHeight(240)
        v.addWidget(self.goal_view, 2)
        self.goal_table = QTableWidget(0, len(self.GOAL_HEAD))
        self.goal_table.setHorizontalHeaderLabels(self.GOAL_HEAD)
        self.goal_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.goal_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        v.addWidget(self.goal_table, 2)
        note = QLabel("현재 보유 종목의 향후 12개월 배당 합계(배당 일정 탭의 세전/세후 선택을 따라요)를 출발점으로, 위 가정이 "
                      "매년 그대로 이어진다고 보고 계산한 참고용 시뮬레이션이에요. 실제 결과는 달라질 수 있어요.")
        note.setWordWrap(True)
        note.setStyleSheet("color:#666; font-size:11px;")
        v.addWidget(note)
        for sp in (self.sim_years, self.sim_g, self.sim_dg, self.sim_contrib):
            sp.valueChanged.connect(lambda *_: self.render_goal())
        return w

    def on_goal_changed(self, val):
        fx = self.last_fx
        krw = val * (fx if self.usd() else 1.0)
        self.db.set_setting("goal_monthly_krw", str(krw))
        self.render_goal()

    def render_goal(self):
        fx, tv = self.last_fx, self.last_tv
        post = self.tax_chk.isChecked()
        d_year = self.div_post_total if post else self.div_pre_total
        monthly = d_year / 12.0
        try:
            goal = float(self.db.get_setting("goal_monthly_krw", "0") or 0)
        except ValueError:
            goal = 0.0
        self.goal_spin.blockSignals(True)
        self.goal_spin.setValue(goal / fx if self.usd() else goal)
        self.goal_spin.blockSignals(False)
        tag = "세후" if post else "세전"
        if goal > 0:
            pct = monthly / goal * 100
            self.goal_bar.setValue(int(max(0, min(100, pct))))
            msg = (f"현재 예상 월 평균 배당금({tag}) <b>{self.money(monthly, fx)}</b> / 목표 "
                   f"<b>{self.money(goal, fx)}</b> → <b>{pct:.0f}%</b> 달성")
            yld = d_year / tv if tv else 0
            if monthly < goal and yld > 0:
                need = (goal - monthly) * 12 / yld
                msg += (f"<br>월 {self.money(goal - monthly, fx)}이 더 필요해요. 지금 배당수익률({yld * 100:.1f}%) "
                        f"그대로라면 약 <b>{self.money(need, fx)}</b>을 더 투자해야 해요.")
            self.goal_label.setText(msg)
        else:
            self.goal_bar.setValue(0)
            self.goal_label.setText(f"현재 예상 월 평균 배당금({tag}) <b>{self.money(monthly, fx)}</b> "
                                    f"— 월 목표 배당금을 입력해 보세요.")
        years = self.sim_years.value()
        contrib = self.sim_contrib.value() * (fx if self.usd() else 1.0)
        args = (tv, d_year, years, self.sim_g.value() / 100, self.sim_dg.value() / 100, contrib)
        a1 = simulate_dividends(*args, True)
        a0 = simulate_dividends(*args, False)
        unit = "USD" if self.usd() else "원"
        self.goal_table.setHorizontalHeaderLabels([t.replace("(원)", f"({unit})") for t in self.GOAL_HEAD])
        self.goal_table.setRowCount(len(a1))
        for i, ((t, val, div, cum), (_, _, div0, cum0)) in enumerate(zip(a1, a0)):
            vals = [cell(f"{t}년 후", False), cell(self.num(val, fx)), cell(self.num(div, fx)),
                    cell(self.num(div / 12, fx)), cell(self.num(cum, fx)),
                    cell(self.num(div0, fx)), cell(self.num(cum0, fx))]
            for j, it in enumerate(vals):
                self.goal_table.setItem(i, j, it)
        conv = (lambda x: x / fx) if self.usd() else (lambda x: x)
        self.goal_view.setChart(self.make_xy_chart(
            f"연 배당금 전망 ({unit}, {tag})",
            [("재투자", [(t, conv(d)) for t, _, d, _ in a1], "#4E79A7"),
             ("재투자 안 함", [(t, conv(d)) for t, _, d, _ in a0], "#BAB0AC")]))

    # ===================== 파일: 내보내기 · 백업 · 복원 =====================
    def export_csv(self):
        path, _ = QFileDialog.getSaveFileName(
            self, "보유 목록 내보내기", f"portfolio_{date.today():%Y%m%d}.csv", "CSV 파일 (*.csv)")
        if not path:
            return
        rows = self.db.q("SELECT * FROM holdings ORDER BY portfolio_id, sort, id")
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:  # 엑셀에서 한글이 안 깨지게
                w = csv.writer(f)
                w.writerow(["포트폴리오", "분류", "시장", "이름", "티커", "통화", "수량", "평균단가",
                            "수동현재가", "목표가", "손절가", "메모"])
                for h in rows:
                    w.writerow([self.pf_names.get(h["portfolio_id"], ""), h["category"], h["market"],
                                h["name"], h["ticker"] or "", h["currency"], h["qty"], h["avg"],
                                h["manual_price"] or "", h["target"] or "", h["stop"] or "",
                                h["note"] or ""])
            QMessageBox.information(self, "내보내기", f"{len(rows)}개 종목을 저장했어요.\n{path}")
        except Exception as ex:
            QMessageBox.warning(self, "내보내기 실패", str(ex))

    def backup_db(self):
        path, _ = QFileDialog.getSaveFileName(
            self, "데이터 백업 만들기", f"portfolio_backup_{date.today():%Y%m%d}.db", "백업 파일 (*.db)")
        if not path:
            return
        try:
            dst = sqlite3.connect(path)
            self.db.c.backup(dst)
            dst.close()
            QMessageBox.information(self, "백업", f"백업을 만들었어요.\n{path}")
        except Exception as ex:
            QMessageBox.warning(self, "백업 실패", str(ex))

    def restore_db(self):
        path, _ = QFileDialog.getOpenFileName(self, "백업에서 복원", "", "백업 파일 (*.db)")
        if not path:
            return
        try:
            chk = sqlite3.connect(path)
            ok = chk.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name='holdings'").fetchone()
            chk.close()
        except Exception:
            ok = None
        if not ok:
            QMessageBox.warning(self, "복원", "포트폴리오 백업 파일이 아니에요.")
            return
        if QMessageBox.question(
                self, "복원", "지금 데이터를 이 백업으로 바꿀까요?\n(현재 데이터는 '.before_restore' 파일로 남겨 둬요.)"
        ) != QMessageBox.Yes:
            return
        try:
            self.timer.stop()
            self.market_timer.stop()
            self.save_cols()
            self.db.c.close()
            shutil.copy(DB_PATH, DB_PATH + ".before_restore")
            shutil.copy(path, DB_PATH)
        except Exception as ex:
            QMessageBox.warning(self, "복원 실패", str(ex))
            return
        QMessageBox.information(self, "복원 완료", "복원했어요. 프로그램을 다시 켜 주세요.")
        QApplication.quit()

    # ----- 그래프 창 숨기기 / 보이기 -----
    def current_leaf(self):
        """지금 보고 있는 가장 안쪽 탭의 화면 (큰 탭 안에 작은 탭이 있어도 찾아요)."""
        w = self.tabs.currentWidget()
        while True:
            if isinstance(w, QTabWidget):
                w = w.currentWidget()
            elif getattr(w, "inner_tabs", None) is not None:  # 배당 일정 화면 안쪽 탭
                w = w.inner_tabs.currentWidget()
            else:
                break
        return w

    def update_panel_btn(self):
        info = self.side_panels.get(self.current_leaf())
        if not info:
            self.panel_btn.setEnabled(False)
            self.panel_btn.setText("그래프 창")
            self.panel_btn.setToolTip("이 탭에는 숨길 그래프 창이 없어요")
            return
        shown = not info[1].isHidden()
        self.panel_btn.setEnabled(True)
        self.panel_btn.setText("그래프 창 숨기기 ▶" if shown else "◀ 그래프 창 보이기")
        self.panel_btn.setToolTip("이 탭의 오른쪽 그래프 창을 숨기거나 다시 보여요 (탭마다 따로 기억해요)")

    def toggle_panel(self):
        info = self.side_panels.get(self.current_leaf())
        if not info:
            return
        key, p = info
        p.setVisible(p.isHidden())
        self.db.set_setting(f"hide_panel_{key}", "1" if p.isHidden() else "0")
        self.update_panel_btn()

    # ----- 표 열 설정 -----
    def init_columns(self):
        h = self.table.horizontalHeader()
        self.sort_col, self.sort_desc = None, False  # None = 사용자 지정 순서
        h.setSectionsClickable(True)
        h.setSortIndicatorShown(False)
        h.sectionClicked.connect(self.on_header_click)
        h.setSectionResizeMode(QHeaderView.Interactive)  # 열 경계를 끌어서 너비 조절
        h.setStretchLastSection(False)
        h.setSectionsMovable(True)  # 열 머리글을 끌어서 순서 이동
        h.setMinimumSectionSize(40)
        self.col_save = QTimer(self)
        self.col_save.setSingleShot(True)
        self.col_save.setInterval(600)
        self.col_save.timeout.connect(self.save_cols)
        self.need_autosize = True
        restored = False
        saved = self.db.get_setting("col_state", "")
        if saved:
            try:
                restored = bool(h.restoreState(QByteArray.fromHex(saved.encode("ascii"))))
            except Exception:
                restored = False
        if restored:
            self.need_autosize = False
        else:
            for i in self.COL_DEFAULT_HIDDEN:
                self.table.setColumnHidden(i, True)
        h.sectionResized.connect(lambda *_: self.col_save.start())
        h.sectionMoved.connect(lambda *_: self.col_save.start())

    def build_col_menu(self):
        self.col_menu = QMenu(self)
        self.col_actions = []
        for i, t in enumerate(self.HEAD):
            act = self.col_menu.addAction(t.replace("(원)", ""))
            act.setCheckable(True)
            act.setChecked(not self.table.isColumnHidden(i))
            act.toggled.connect(lambda checked, i=i: self.set_col_visible(i, checked))
            self.col_actions.append(act)
        self.col_menu.addSeparator()
        self.col_menu.addAction("열 너비 자동 맞춤", self.autosize_cols)
        self.col_menu.addAction("기본값으로 되돌리기", self.reset_cols)

    def set_col_visible(self, i, visible):
        if i == self.NAME_COL and not visible:  # 이름 열은 항상 보이게
            self.col_actions[i].blockSignals(True)
            self.col_actions[i].setChecked(True)
            self.col_actions[i].blockSignals(False)
            return
        self.table.setColumnHidden(i, not visible)
        if visible and self.table.columnWidth(i) < 60:
            self.table.setColumnWidth(i, 90)
        self.save_cols()

    def autosize_cols(self):
        self.table.resizeColumnsToContents()
        for i in range(self.table.columnCount()):
            if not self.table.isColumnHidden(i):
                self.table.setColumnWidth(i, self.table.columnWidth(i) + 14)
        self.save_cols()

    def reset_cols(self):
        h = self.table.horizontalHeader()
        for v in range(h.count()):  # 열 순서 원래대로
            h.moveSection(h.visualIndex(v), v)
        for i in range(self.table.columnCount()):
            hide = i in self.COL_DEFAULT_HIDDEN
            self.table.setColumnHidden(i, hide)
            self.col_actions[i].blockSignals(True)
            self.col_actions[i].setChecked(not hide)
            self.col_actions[i].blockSignals(False)
        self.autosize_cols()

    def save_cols(self):
        try:
            state = self.table.horizontalHeader().saveState().toHex().data().decode("ascii")
            self.db.set_setting("col_state", state)
        except Exception:
            pass

    def usd(self):
        return self.cur_mode.currentIndex() == 1

    def num(self, krw, fx):
        """표 안의 숫자 (단위는 머리글에 표시)."""
        return f"{krw / fx:,.2f}" if self.usd() else f"{krw:,.0f}"

    def money(self, krw, fx):
        """요약 문구용 (기호 포함)."""
        if self.usd():
            v = krw / fx
            return f"{'-' if v < 0 else ''}${abs(v):,.2f}"
        return f"{krw:,.0f}원"

    def on_cur_mode(self):
        self.db.set_setting("disp_cur", "USD" if self.usd() else "KRW")
        self.render()

    def on_sheet_dialog(self):
        url, ok = QInputDialog.getText(
            self, "구글 시트 시세 주소", "게시된 CSV 주소 (비워 두면 야후 시세만 써요):",
            QLineEdit.Normal, self.sheet.text())
        if ok:
            self.sheet.setText(url.strip())
            self.on_sheet()

    def on_sheet(self):
        self.db.set_setting("sheet_url", self.sheet.text().strip())
        self.refresh()

    # ----- 화면 -----
    def render(self):
        fx_real = self.prices.get("KRW=X")
        fx = fx_real or 1400.0
        self.fx_label.setText(
            f"USD/KRW {fx:,.2f}" if fx_real else f"USD/KRW {fx:,.0f} (임시값)")
        holdings = self.sorted_holdings(self.holdings(), fx)
        self.row_ids = [h["id"] for h in holdings]
        self.table.setRowCount(len(holdings))
        unit = "USD" if self.usd() else "원"
        self.table.setHorizontalHeaderLabels([t.replace("(원)", f"({unit})") for t in self.HEAD])
        tv = tc = 0.0
        by_cat, by_name = {}, {}
        by_mkt, by_cur, rows_calc = {}, {}, []
        values_list = []
        cutoff = (date.today() - timedelta(days=365)).isoformat()

        def f1(v):
            return f"{v:,.1f}" if v is not None else "-"
        for i, h in enumerate(holdings):
            if h["manual_price"] and h["manual_price"] > 0:
                price = h["manual_price"]
            else:
                price = self.prices.get(h["ticker"]) if h["ticker"] else None
            rate = fx if h["currency"] == "USD" else 1.0
            cost = h["qty"] * h["avg"] * rate
            value = h["qty"] * price * rate if price else cost
            pl = value - cost
            ret = (value / cost - 1) * 100 if cost else 0.0
            tv += value
            tc += cost
            by_cat[h["category"]] = by_cat.get(h["category"], 0) + value
            by_name[h["name"]] = by_name.get(h["name"], 0) + value
            by_mkt[h["market"]] = by_mkt.get(h["market"], 0) + value
            by_cur[h["currency"]] = by_cur.get(h["currency"], 0) + value
            rows_calc.append(dict(name=h["name"], ticker=h["ticker"] or "", price=price,
                                  value=value, cost=cost, pl=pl, market=h["market"],
                                  currency=h["currency"], category=h["category"], qty=h["qty"]))
            values_list.append(value)
            fd = (self.fund.get(h["ticker"]) or {}) if h["ticker"] else {}
            ds = self.divs.get(h["ticker"]) if h["ticker"] else None
            ylds = None
            if ds is not None and price:
                ylds = sum(a for d, a in ds if d >= cutoff) / price * 100
            color = UP if pl > 0 else DOWN if pl < 0 else None
            vals = [
                cell(self.pf_names.get(h["portfolio_id"], "-"), False),
                cell(h["category"], False), cell(h["market"], False),
                cell(h["name"], False), cell(h["ticker"] or "-", False),
                cell(f"{h['qty']:,.4g}"), cell(price_text(h["avg"], h["currency"])),
                cell(price_text(price, h["currency"])),
                cell(self.num(cost, fx)), cell(self.num(value, fx)),
                cell(self.num(pl, fx), color=color), cell(f"{ret:.2f}", color=color),
                cell(h["currency"], False), cell("-"),  # 비중은 합계를 알고 난 뒤 채움
                cell(f"{ylds:.2f}" if ylds is not None else "-"),
                cell(f1(fd.get("per"))), cell(f1(fd.get("pbr"))), cell(f1(fd.get("roe"))),
                cell(price_text(h["target"], h["currency"]) if h["target"] else "-"),
                cell(f"{(h['target'] / price - 1) * 100:+.1f}" if h["target"] and price else "-"),
                cell(price_text(h["stop"], h["currency"]) if h["stop"] else "-"),
                cell(h["note"] or "", False),
            ]
            if price and h["target"] and price >= h["target"] * 0.98:  # 목표가 도달·근접
                vals[3].setBackground(QColor("#e8f5e9"))
                vals[3].setToolTip("목표가에 도달했거나 거의 다 왔어요")
            elif price and h["stop"] and price <= h["stop"] * 1.02:  # 손절가 도달·근접
                vals[3].setBackground(QColor("#ffebee"))
                vals[3].setToolTip("손절가에 도달했거나 거의 다 왔어요")
            for j, it in enumerate(vals):
                self.table.setItem(i, j, it)

        for i, v in enumerate(values_list):  # 비중(%) 열
            self.table.setItem(i, 13, cell(f"{v / tv * 100:.1f}" if tv else "-"))

        pl_total = tv - tc
        pct = pl_total / tc * 100 if tc else 0.0
        
        small = "<span style='color:#666; font-size:12px'>{}</span><br>"
        big = "<span style='font-size:22px; font-weight:600; color:{}'>{}</span>"
        self.sums["총 평가금액"].setText(small.format("총 평가금액") + big.format("#000", self.money(tv, fx)))
        self.sums["총 투자금"].setText(small.format("총 투자금") + big.format("#000", self.money(tc, fx)))
        col = "#d32f2f" if pl_total > 0 else "#1976d2" if pl_total < 0 else "#000"  # 상승 빨강 / 하락 파랑
        self.sums["평가 손익"].setText(
            small.format("평가 손익") + big.format(col, self.money(pl_total, fx))
            + f" <span style='font-size:15px; color:{col}'>({pct:+.2f}%)</span>")

        self.chart_data = (by_cat, by_name, tv)
        self.draw_chart()
        self.render_dividends(holdings, fx)
        try:  # 분석 탭에 문제가 생겨도 메인 화면은 계속 동작하게
            self.render_analysis(rows_calc, by_cat, by_mkt, by_cur, by_name, tv, tc, fx)
        except Exception as ex:
            self.an_status.setText(f"분석 표시 오류: {ex}")
        self.last_rows, self.last_fx, self.last_tv, self.last_tc = rows_calc, fx, tv, tc
        for fn in (self.render_trend, self.render_risk, self.render_bench, self.render_rebalance,
                   self.render_scenario, self.render_goal):
            try:  # 한 탭에 문제가 생겨도 나머지는 계속 동작하게
                fn()
            except Exception as ex:
                self.an_status.setText(f"{fn.__name__} 오류: {ex}")

    def make_pie(self, data, title):
        items = [(k, v) for k, v in sorted(data.items(), key=lambda kv: -kv[1]) if v > 0]
        total = sum(v for _, v in items)
        series = QPieSeries()
        series.setHoleSize(0.35)
        for n, (k, v) in enumerate(items):
            pct = v / total * 100
            short = k if len(k) <= 14 else k[:13] + "…"
            sl = series.append(f"{short}", v)
            sl.setBrush(QColor(PALETTE[n % len(PALETTE)]))  # 조각마다 다른 색
            sl.setLabelVisible(pct >= 2)  # 너무 작은 조각은 범례로만 표시
            sl.setLabelPosition(QPieSlice.LabelOutside)
        chart = QChart()
        chart.addSeries(series)
        chart.setTitle(title)
        chart.legend().setAlignment(Qt.AlignBottom)
        for marker, (k, v) in zip(chart.legend().markers(), items):
            short = k if len(k) <= 14 else k[:13] + "…"
            marker.setLabel(f"{short} {v / total * 100:.1f}%")
        return chart

    def draw_chart(self):
        by_cat, by_name, tv = self.chart_data
        data = by_cat if self.chart_mode.currentIndex() == 0 else by_name
        self.chartview.setChart(self.make_pie(data, self.chart_mode.currentText()))

    def render_analysis(self, rows, by_cat, by_mkt, by_cur, by_name, tv, tc, fx):
        # ----- 배분·집중도 -----
        self.pie_cat.setChart(self.make_pie(by_cat, "자산군"))
        self.pie_mkt.setChart(self.make_pie(by_mkt, "시장"))
        self.pie_cur.setChart(self.make_pie(by_cur, "통화"))
        vals = list(by_name.values())
        if not vals or tv <= 0:
            self.conc_label.setText("보유 종목을 추가하면 집중도가 계산돼요.")
        else:
            hh, eff, top3 = hhi(vals), effective_holdings(vals), top_concentration(vals, 3)
            top_name, top_v = max(by_name.items(), key=lambda kv: kv[1])
            if hh < 0.15:
                msg = "분산이 잘 되어 있는 편이에요."
            elif hh < 0.25:
                msg = "보통 수준의 집중도예요."
            else:
                msg = "소수 종목에 많이 몰려 있어요."
            self.conc_label.setText(
                f"<b>종목 수</b> {len(vals)}개 &nbsp;·&nbsp; <b>HHI</b> {hh:.3f} &nbsp;·&nbsp; "
                f"<b>유효 종목 수</b> {eff:.1f}개 &nbsp;·&nbsp; <b>상위 3개 비중</b> {top3:.1f}% "
                f"&nbsp;·&nbsp; <b>최대 종목</b> {html.escape(top_name)} {top_v / tv * 100:.1f}%"
                f"<br>→ {msg} <span style='color:#666'>(HHI는 1에 가까울수록 한 종목에 "
                f"몰려 있다는 뜻이에요. 0.15 미만 분산 / 0.25 이상 집중은 일반적인 참고 기준이에요.)</span>")

        # ----- 밸류에이션 -----
        unit = "USD" if self.usd() else "원"
        self.vtable.setHorizontalHeaderLabels(
            [t.replace("(원)", f"({unit})") for t in self.VAL_HEAD])
        cutoff = (date.today() - timedelta(days=365)).isoformat()
        ent = []
        for r in rows:
            f = (self.fund.get(r["ticker"]) or {}) if r["ticker"] else {}
            st = (self.stats.get(r["ticker"]) or {}) if r["ticker"] else {}
            ds = self.divs.get(r["ticker"]) if r["ticker"] else None
            px = r["price"]
            yld = None
            if ds is not None and px:
                yld = sum(a for d, a in ds if d >= cutoff) / px * 100
            hi, lo = st.get("hi52"), st.get("lo52")
            ent.append(dict(
                r, per=f.get("per"), fwd=f.get("fwd_per"), pbr=f.get("pbr"), roe=f.get("roe"),
                eps=f.get("eps"), bps=f.get("bps"), yld=yld, payout=f.get("payout"),
                margin=f.get("margin"), debt=f.get("debt"),
                off_high=(px / hi - 1) * 100 if px and hi else None,
                pos52=(px - lo) / (hi - lo) * 100 if px and hi and lo is not None and hi > lo else None,
                r1m=st.get("ret1m"), r6m=st.get("ret6m"), r1y=st.get("ret1y"),
                upside=(f["target"] / px - 1) * 100 if px and f.get("target") else None))
        ent.sort(key=lambda e: -e["value"])

        def wa(key):
            return weighted_average([(e["value"], e[key]) for e in ent])

        per = harmonic_weighted([(e["value"], e["per"]) for e in ent])
        fwd = harmonic_weighted([(e["value"], e["fwd"]) for e in ent])
        pbr = harmonic_weighted([(e["value"], e["pbr"]) for e in ent])

        def f1(v, suf=""):
            return f"{v:,.1f}{suf}" if v is not None else "-"

        def f2(v):
            return f"{v:,.2f}" if v is not None else "-"

        def sg(v):  # 부호를 붙인 퍼센트
            return f"{v:+.1f}%" if v is not None else "-"

        cov = sum(e["value"] for e in ent
                  if e["per"] is not None or e["pbr"] is not None or e["roe"] is not None)
        if not ent:
            self.val_label.setText("보유 종목을 추가하면 밸류에이션이 계산돼요.")
        else:
            tail = ""
            if self.fund and tv > 0:
                tm = self.db.get_setting("fund_time", "")
                tail = (f"<br><span style='color:#666; font-size:12px'>PER·PBR·ROE 등 재무 정보가 있는 "
                        f"종목이 평가금액의 {cov / tv * 100:.0f}%예요 · 마지막 불러온 시각 {tm}</span>")
            elif not self.fund:
                tail = ("<br><span style='color:#666; font-size:12px'>PER·PBR 같은 재무 정보는 위의 "
                        "‘불러오기’를 눌러야 채워져요. 52주·수익률은 바로 보여요.</span>")
            self.val_label.setText(
                f"<b>PER</b> {f1(per, '배')} &nbsp;·&nbsp; <b>선행PER</b> {f1(fwd, '배')} "
                f"&nbsp;·&nbsp; <b>PBR</b> {f1(pbr, '배')} &nbsp;·&nbsp; <b>ROE</b> {f1(wa('roe'), '%')} "
                f"&nbsp;·&nbsp; <b>배당수익률</b> {f1(wa('yld'), '%')} &nbsp;·&nbsp; "
                f"<b>배당성향</b> {f1(wa('payout'), '%')}"
                f"<br><b>영업이익률</b> {f1(wa('margin'), '%')} &nbsp;·&nbsp; "
                f"<b>부채비율</b> {f1(wa('debt'), '%')} &nbsp;·&nbsp; "
                f"<b>52주 고점 대비</b> {sg(wa('off_high'))} &nbsp;·&nbsp; "
                f"<b>수익률</b> 1개월 {sg(wa('r1m'))} / 6개월 {sg(wa('r6m'))} / 1년 {sg(wa('r1y'))}"
                f" &nbsp;·&nbsp; <b>목표주가 여력</b> {sg(wa('upside'))}{tail}")

        self.vtable.setRowCount(len(ent))
        for i, e in enumerate(ent):
            def sc(v):  # 부호 색: 상승 빨강 / 하락 파랑
                return UP if v and v > 0 else DOWN if v and v < 0 else None

            share = e["value"] / tv * 100 if tv else 0.0
            contrib = e["pl"] / tc * 100 if tc else 0.0
            row = [cell(e["name"], False), cell(self.num(e["value"], fx)), cell(f"{share:.1f}"),
                   cell(f1(e["per"])), cell(f1(e["fwd"])), cell(f1(e["pbr"])), cell(f1(e["roe"])),
                   cell(f2(e["eps"])), cell(f2(e["bps"])),
                   cell(f1(e["yld"])), cell(f1(e["payout"])), cell(f1(e["margin"])),
                   cell(f1(e["debt"])),
                   cell(f1(e["off_high"]), color=sc(e["off_high"])), cell(f1(e["pos52"])),
                   cell(f1(e["r1m"]), color=sc(e["r1m"])), cell(f1(e["r6m"]), color=sc(e["r6m"])),
                   cell(f1(e["r1y"]), color=sc(e["r1y"])), cell(f1(e["upside"]), color=sc(e["upside"])),
                   cell(self.num(e["pl"], fx), color=sc(e["pl"])),
                   cell(f"{contrib:+.2f}", color=sc(e["pl"]))]
            for j, it in enumerate(row):
                self.vtable.setItem(i, j, it)
        if self.val_cols.need_autosize and ent:
            self.val_cols.autosize()
        if self.fund:
            self.an_status.setText("")

    def on_fund(self):
        if self.fund_worker and self.fund_worker.isRunning():
            return
        tickers = sorted({h["ticker"] for h in self.holdings() if h["ticker"]})
        if not tickers:
            self.an_status.setText("티커가 있는 종목을 먼저 추가해 주세요.")
            return
        self.fund_btn.setEnabled(False)
        self.an_status.setText("불러오는 중… (종목당 1~2초 걸려요)")
        self.fund_worker = FundWorker(tickers)
        self.fund_worker.done.connect(self.on_fund_done)
        self.fund_worker.start()

    def on_fund_done(self, out):
        self.fund.update(out)
        self.db.set_setting("fund_cache", json.dumps(self.fund))
        self.db.set_setting("fund_time", datetime.now().strftime("%Y-%m-%d %H:%M"))
        self.fund_btn.setEnabled(True)
        got = sum(1 for f in out.values() if any(v is not None for v in f.values()))
        self.render()
        self.an_status.setText(f"{len(out)}개 중 {got}개 종목의 정보를 받았어요.")

    def make_bar(self, conf12, est12, unit):
        """1월~12월 막대 그래프 (확정 + 예상을 쌓아서)."""
        series = QStackedBarSeries()
        sc, se = QBarSet("확정 (발표됨)"), QBarSet("예상")
        sc.append(conf12)
        se.append(est12)
        sc.setColor(QColor("#4E79A7"))
        se.setColor(QColor("#A0CBE8"))
        series.append(sc)
        series.append(se)
        chart = QChart()
        chart.addSeries(series)
        tag = "세후" if self.tax_chk.isChecked() else "세전"
        chart.setTitle(f"월별 배당금 ({unit}, 앞으로 12개월 · {tag})")
        cats = []
        for m in range(1, 13):
            tot = conf12[m - 1] + est12[m - 1]
            cats.append(f"{m}월\n{tot:,.0f}" if tot > 0 else f"{m}월")
        ax = QBarCategoryAxis()
        ax.append(cats)
        chart.addAxis(ax, Qt.AlignBottom)
        series.attachAxis(ax)
        top = max([c + e for c, e in zip(conf12, est12)] + [0.0])
        ay = QValueAxis()
        ay.setRange(0, top * 1.15 if top > 0 else 1)
        ay.setLabelFormat("%.0f")
        chart.addAxis(ay, Qt.AlignLeft)
        series.attachAxis(ay)
        chart.legend().setAlignment(Qt.AlignBottom)
        return chart

    def render_dividends(self, holdings, fx):
        today = date.today()
        unit = "USD" if self.usd() else "원"
        by_pay = self.pay_chk.isChecked()
        heads = [t.replace("(원)", f"({unit})") for t in self.MON_HEAD]
        heads[0] = "월 (지급 예상일 기준)" if by_pay else "월 (배당락일 기준)"
        self.mtable.setHorizontalHeaderLabels(heads)
        self.dtable.setHorizontalHeaderLabels(
            [t.replace("(원)", f"({unit})") for t in self.DIV_HEAD])
        months = []
        y, m = today.year, today.month
        for _ in range(12):
            months.append((y, m))
            m += 1
            if m == 13:
                y, m = y + 1, 1
        mset = set(months)

        items = []  # 한 건 = {d, h, amt, krw, status, note}
        for h in holdings:
            if not h["ticker"]:
                continue
            rate = fx if h["currency"] == "USD" else 1.0
            hist = self.divs.get(h["ticker"], [])
            last_amt = hist[-1][1] if hist else None
            lag = (self.stats.get(h["ticker"]) or {}).get("pay_lag")  # 과거 배당락일→지급일 간격(일)
            confirmed = []
            # 1) 이미 발표된(확정) 일정
            for exs, amt, pay in (self.upcoming.get(h["ticker"]) or []):
                try:
                    exd = date.fromisoformat(exs)
                except ValueError:
                    continue
                a = amt if amt else last_amt
                if a is None or exd < today or (exd.year, exd.month) not in mset:
                    continue
                confirmed.append(exd)
                pay_d, pay_est = None, False
                if pay:
                    try:
                        pay_d = date.fromisoformat(pay)
                    except ValueError:
                        pay_d = None
                if pay_d is None and lag is not None:
                    pay_d, pay_est = exd + timedelta(days=lag), True
                note = "발표됨" + ("" if amt else " (금액은 직전 배당 기준)")
                items.append(dict(d=exd, h=h, amt=a, krw=a * h["qty"] * rate,
                                  status="확정", note=note, pay=pay_d, pay_est=pay_est))
            # 2) 아직 발표되지 않은 달은 작년 기록으로 예상
            for ds, amt in hist:
                d0 = date.fromisoformat(ds)
                try:
                    nxt = d0.replace(year=d0.year + 1)
                except ValueError:  # 2월 29일
                    nxt = d0.replace(year=d0.year + 1, day=28)
                if nxt < today or (nxt.year, nxt.month) not in mset:
                    continue
                if any(abs((nxt - c).days) <= 45 for c in confirmed):
                    continue  # 같은 배당이 확정 일정으로 이미 잡혀 있음
                items.append(dict(d=nxt, h=h, amt=amt, krw=amt * h["qty"] * rate,
                                  status="예상", note=f"작년 {d0:%Y-%m-%d}",
                                  pay=(nxt + timedelta(days=lag)) if lag is not None else None,
                                  pay_est=True))
        items.sort(key=lambda x: x["d"])
        taxed = self.tax_chk.isChecked()
        for it in items:  # 세후 추정: 미국 15%, 한국 15.4% 원천징수를 가정
            it["pre"] = it["krw"]
            it["post"] = it["krw"] * (0.85 if it["h"]["currency"] == "USD" else 0.846)
            if taxed:
                it["krw"] = it["post"]
        self.div_pre_total = sum(it["pre"] for it in items)
        self.div_post_total = sum(it["post"] for it in items)

        agg = {k: [0.0, {}] for k in months}
        conf12, est12 = [0.0] * 12, [0.0] * 12
        conf_sum = est_sum = 0.0
        by_div = {}
        for it in items:
            bd = it["pay"] if (by_pay and it["pay"]) else it["d"]  # 월별로 묶는 기준 날짜
            k = (bd.year, bd.month)
            by_div[it["h"]["name"]] = by_div.get(it["h"]["name"], 0) + it["krw"]
            val = it["krw"] / fx if self.usd() else it["krw"]
            if it["status"] == "확정":
                conf_sum += it["krw"]
            else:
                est_sum += it["krw"]
            if k not in agg:  # 지급월 기준에서 12개월 밖으로 넘어가는 건은 월별 표에서만 제외
                continue
            agg[k][0] += it["krw"]
            names = agg[k][1]
            names[it["h"]["name"]] = names.get(it["h"]["name"], False) or it["status"] == "확정"
            if it["status"] == "확정":
                conf12[bd.month - 1] += val
            else:
                est12[bd.month - 1] += val
        self.divchart.setChart(self.make_pie(by_div, "종목별 배당 비중 (향후 12개월)"))
        self.divbar.setChart(self.make_bar(conf12, est12, unit))

        self.mtable.setRowCount(len(months))
        for i, k in enumerate(months):
            tot, names = agg[k]
            label = ", ".join(n + ("✔" if c else "") for n, c in names.items()) or "-"
            self.mtable.setItem(i, 0, cell(f"{k[0]}년 {k[1]}월", False))
            self.mtable.setItem(i, 1, cell(self.num(tot, fx) if tot else "-"))
            self.mtable.setItem(i, 2, cell(label, False))

        self.dtable.setRowCount(len(items))
        green = QColor("#2e7d32")
        for i, it in enumerate(items):
            h = it["h"]
            per = (f"{it['amt']:,.2f} USD" if h["currency"] == "USD"
                   else f"{it['amt']:,.0f} KRW")
            if it["pay"] and not it["pay_est"]:
                pay_txt, pay_color = f"{it['pay']:%Y-%m-%d} (확정)", green
            elif it["pay"]:
                pay_txt, pay_color = f"약 {it['pay']:%m/%d} (예상)", None
            else:
                pay_txt, pay_color = "발표 후 확인", None
            row = [cell(it["d"].strftime("%Y-%m-%d"), False),
                   cell(it["status"], False, green if it["status"] == "확정" else None),
                   cell(h["name"], False), cell(per), cell(f"{h['qty']:,.4g}"),
                   cell(self.num(it["krw"], fx)), cell(pay_txt, False, pay_color),
                   cell(it["note"], False)]
            for j, c in enumerate(row):
                self.dtable.setItem(i, j, c)

        if items:  # 데이터가 처음 채워졌을 때 한 번 열 너비를 내용에 맞춤
            for cfg in (self.mon_cols, self.det_cols):
                if cfg.need_autosize:
                    cfg.autosize()

        year_total = sum(it["krw"] for it in items)
        if not holdings:
            self.div_total.setText("보유 종목을 추가하면 배당 일정이 나타나요.")
        elif not self.divs:
            self.div_total.setText("배당 정보를 불러오는 중…")
        elif not items:
            self.div_total.setText("향후 12개월 배당이 없어요 (무배당 종목이거나 데이터가 없어요).")
        else:
            tag = "세후" if taxed else "세전"
            small = "<span style='color:#666; font-size:12px'>{}</span><br>"
            big = "<span style='font-size:20px; font-weight:600'>{}</span>"
            t1 = small.format(f"향후 12개월 배당금 ({tag})") + big.format(self.money(year_total, fx))
            t2 = small.format("월 평균") + big.format(self.money(year_total / 12, fx))
            t3 = small.format("확정 / 예상") + big.format(
                f"{self.money(conf_sum, fx)} / {self.money(est_sum, fx)}")
            self.div_total.setText(
                f"<table width='100%'><tr><td>{t1}</td><td>{t2}</td><td>{t3}</td></tr></table>")

    # ----- 포트폴리오 -----
    def pid(self):
        """현재 선택된 포트폴리오 id (전체 합산이면 None)."""
        return self.pf.currentData()

    def holdings(self):
        if self.pid() is None:
            return self.db.q("SELECT * FROM holdings ORDER BY sort, id")
        return self.db.q(
            "SELECT * FROM holdings WHERE portfolio_id=? ORDER BY sort, id", (self.pid(),))

    def load_portfolios(self, select=None):
        rows = self.db.q("SELECT id, name FROM portfolios ORDER BY id")
        self.pf_names = {r["id"]: r["name"] for r in rows}
        self.pf.blockSignals(True)
        self.pf.clear()
        self.pf.addItem("전체 합산", None)
        idx = 0
        for r in rows:
            self.pf.addItem(r["name"], r["id"])
            if select is not None and r["id"] == select:
                idx = self.pf.count() - 1
        self.pf.setCurrentIndex(idx)
        self.pf.blockSignals(False)

    def on_pf_changed(self):
        self.db.set_setting("pf_id", "all" if self.pid() is None else str(self.pid()))
        self.render()

    def on_pf_new(self):
        name, ok = QInputDialog.getText(
            self, "새 포트폴리오", "포트폴리오 이름", QLineEdit.Normal, "")
        name = name.strip()
        if not ok or not name:
            return
        if name in self.pf_names.values():
            QMessageBox.warning(self, "확인", "같은 이름의 포트폴리오가 이미 있어요.")
            return
        self.db.x("INSERT INTO portfolios(name) VALUES(?)", (name,))
        new_id = self.db.q("SELECT MAX(id) AS m FROM portfolios")[0]["m"]
        self.load_portfolios(new_id)
        self.on_pf_changed()

    def on_pf_rename(self):
        pid = self.pid()
        if pid is None:
            QMessageBox.information(self, "안내", "이름을 바꿀 포트폴리오를 먼저 선택해 주세요.")
            return
        name, ok = QInputDialog.getText(
            self, "이름 변경", "새 이름", QLineEdit.Normal, self.pf_names.get(pid, ""))
        name = name.strip()
        if not ok or not name or name == self.pf_names.get(pid):
            return
        if name in self.pf_names.values():
            QMessageBox.warning(self, "확인", "같은 이름의 포트폴리오가 이미 있어요.")
            return
        self.db.x("UPDATE portfolios SET name=? WHERE id=?", (name, pid))
        self.load_portfolios(pid)
        self.on_pf_changed()

    def on_pf_delete(self):
        pid = self.pid()
        if pid is None:
            QMessageBox.information(self, "안내", "삭제할 포트폴리오를 먼저 선택해 주세요.")
            return
        if len(self.pf_names) <= 1:
            QMessageBox.warning(self, "확인", "마지막 하나 남은 포트폴리오는 삭제할 수 없어요.")
            return
        n = self.db.q("SELECT COUNT(*) AS c FROM holdings WHERE portfolio_id=?", (pid,))[0]["c"]
        ok = QMessageBox.question(
            self, "포트폴리오 삭제",
            f"'{self.pf_names.get(pid)}' 포트폴리오와 그 안의 종목 {n}개를 삭제할까요?")
        if ok == QMessageBox.Yes:
            self.db.x("DELETE FROM holdings WHERE portfolio_id=?", (pid,))
            self.db.x("DELETE FROM portfolios WHERE id=?", (pid,))
            self.load_portfolios(None)
            self.on_pf_changed()

    # ----- 종목 -----
    def on_buy(self):  # 추가
        dlg = HoldingDialog(self, list(self.pf_names.items()), self.pid())
        if not dlg.exec():
            return
        v = dlg.values()
        if v["qty"] <= 0:
            QMessageBox.warning(self, "확인", "수량을 입력해 주세요.")
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            ticker, auto = normalize(v["market"], v["query"])
        finally:
            QApplication.restoreOverrideCursor()
        if ticker is None:
            QMessageBox.warning(self, "확인", "종목을 찾지 못했어요.\n"
                                "한국은 종목명이나 6자리 코드, 미국은 티커나 이름(한글·영문)을 넣어 보세요.")
            return
        name = v["name"] or auto or ticker
        if not name:
            QMessageBox.warning(self, "확인", "티커가 없으면 표시 이름이 필요해요.")
            return
        cur = {"한국": "KRW", "미국": "USD"}.get(v["market"], v["cur"])
        found = self.db.q(
            "SELECT * FROM holdings WHERE portfolio_id=? AND "
            + ("ticker=?" if ticker else "name=?"),
            (v["pf"], ticker or name),
        )
        if found:  # 같은 포트폴리오에 이미 있으면 합치고 평균단가 재계산
            h = found[0]
            q0, a0 = h["qty"], h["avg"]
            new_avg = (q0 * a0 + v["qty"] * v["price"]) / (q0 + v["qty"])
            self.db.x("UPDATE holdings SET qty=?, avg=?, manual_price=COALESCE(?, manual_price),"
                      " target=COALESCE(?, target), stop=COALESCE(?, stop), note=COALESCE(?, note)"
                      " WHERE id=?",
                      (q0 + v["qty"], new_avg, v["manual"] or None, v["target"] or None,
                       v["stop"] or None, v["note"] or None, h["id"]))
        else:
            self.db.x(
                "INSERT INTO holdings(category,market,name,ticker,currency,qty,avg,"
                "manual_price,portfolio_id,note,target,stop,sort) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,"
                "(SELECT COALESCE(MAX(sort),0)+1 FROM holdings))",
                (v["cat"], v["market"], name, ticker, cur, v["qty"], v["price"],
                 v["manual"] or None, v["pf"], v["note"] or None, v["target"] or None,
                 v["stop"] or None),
            )
        self.render()
        self.refresh()

    def selected(self):
        r = self.table.currentRow()
        if r < 0 or r >= len(self.row_ids):
            QMessageBox.information(self, "안내", "표에서 종목을 먼저 선택해 주세요.")
            return None
        return self.db.q("SELECT * FROM holdings WHERE id=?", (self.row_ids[r],))[0]

    def on_edit(self):  # 수정
        h = self.selected()
        if not h:
            return
        dlg = HoldingDialog(self, list(self.pf_names.items()), None, h)
        if not dlg.exec():
            return
        v = dlg.values()
        if v["qty"] <= 0:
            QMessageBox.warning(self, "확인", "수량을 입력해 주세요.")
            return
        q = v["query"].strip()
        if q == (h["ticker"] or ""):  # 티커를 안 바꿨으면 그대로 사용
            ticker, auto = q, None
        else:
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                ticker, auto = normalize(v["market"], v["query"])
            finally:
                QApplication.restoreOverrideCursor()
        if ticker is None:
            QMessageBox.warning(self, "확인", "종목을 찾지 못했어요.\n"
                                "한국은 종목명이나 6자리 코드, 미국은 티커나 이름(한글·영문)을 넣어 보세요.")
            return
        name = v["name"] or auto or ticker
        if not name:
            QMessageBox.warning(self, "확인", "티커가 없으면 표시 이름이 필요해요.")
            return
        cur = {"한국": "KRW", "미국": "USD"}.get(v["market"], v["cur"])
        self.db.x(
            "UPDATE holdings SET portfolio_id=?, category=?, market=?, name=?, ticker=?,"
            " currency=?, qty=?, avg=?, manual_price=?, note=?, target=?, stop=? WHERE id=?",
            (v["pf"], v["cat"], v["market"], name, ticker, cur, v["qty"], v["price"],
             v["manual"] or None, v["note"] or None, v["target"] or None, v["stop"] or None,
             h["id"]),
        )
        self.render()
        self.refresh()

    def on_category(self):
        h = self.selected()
        if not h:
            return
        cur = CATS.index(h["category"]) if h["category"] in CATS else 0
        item, ok = QInputDialog.getItem(
            self, "분류 변경", f"'{h['name']}'의 분류를 선택하세요", CATS, cur, False)
        if ok:
            self.db.x("UPDATE holdings SET category=? WHERE id=?", (item, h["id"]))
            self.render()

    def on_delete(self):
        h = self.selected()
        if not h:
            return
        ok = QMessageBox.question(self, "삭제", f"'{h['name']}'을(를) 목록에서 삭제할까요?")
        if ok == QMessageBox.Yes:
            self.db.x("DELETE FROM holdings WHERE id=?", (h["id"],))
            self.render()

    def closeEvent(self, e):
        self.save_cols()
        if self.worker and self.worker.isRunning():
            self.worker.wait(3000)
        if self.fund_worker and self.fund_worker.isRunning():
            self.fund_worker.wait(3000)
        super().closeEvent(e)


def main():
    import traceback

    def log_error(text):
        try:
            with open(os.path.join(APP_DIR, "error.log"), "a", encoding="utf-8") as f:
                f.write(f"\n[{datetime.now():%Y-%m-%d %H:%M:%S}]\n{text}")
        except Exception:
            pass

    def hook(t, v, tb):  # 창이 갑자기 닫히지 않고 원인을 보여 주도록
        log_error("".join(traceback.format_exception(t, v, tb)))
        try:
            QMessageBox.critical(
                None, "오류",
                f"예상치 못한 오류가 났어요.\n\n{v}\n\n"
                f"자세한 내용은 아래 파일에 저장했어요.\n{os.path.join(APP_DIR, 'error.log')}")
        except Exception:
            pass

    sys.excepthook = hook
    app = QApplication(sys.argv)
    w = MainWindow()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
