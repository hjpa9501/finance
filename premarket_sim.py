import time
import threading
import requests
from bs4 import BeautifulSoup
import yfinance as yf
import pandas as pd
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
import os

# ==========================================
# [사용자 설정 구역 - 3차 튜닝 반영]
# ==========================================
MAX_STOCKS = 10            # 최대 동시 감시 종목 수 (10개)
INVEST_PER_STOCK = 500.0   # 종목당 매수 한도 ($500)
MIN_PRICE = 2.0            # 최소 주가 ($2.0 이상)
MAX_PRICE = 20.0           # 최대 주가 ($20.0 이하 - 고가주 호가 갭 손실 방지)
WAIT_SECONDS = 120         # 선별 후 지켜보는 시간 (2분 = 120초)
DROP_CANCEL_PCT = -3.0     # 2분 대기 중 하락 매수 포기 기준 (-3.0%)
MIN_RISE_PCT = 0.2         # 2분 경과 후 최소 상승 기준 (+0.2%)
MAX_RISE_PCT = 6.5         # 2분 경과 후 최대 추격 허용 상한선 (+6.5%)
TAKE_PROFIT_PCT = 6.0      # 익절 기준 (+6.0%)
STOP_LOSS_PCT = -4.5       # 손절 기준 (-4.5%)
CHECK_INTERVAL = 5         # 주가 감시 주기 (5초)
FORCE_EXIT_HOUR = 3        # 최종 강제 청산 시각 (한국 시간 새벽 3시)
FORCE_EXIT_MINUTE = 0

# GitHub Actions 6시간 제한 회피용 (5시간 20분 가동 후 안전 종료)
MAX_RUN_SECONDS = 19200

def get_korea_now():
    return datetime.now(ZoneInfo("Asia/Seoul"))

def get_us_now():
    return datetime.now(ZoneInfo("America/New_York"))

def get_session_excel_filename():
    kr_now = get_korea_now()
    session_date = kr_now - timedelta(days=1) if kr_now.hour < 12 else kr_now
    return f"trade_log_{session_date.strftime('%Y%m%d')}.xlsx"

EXCEL_FILENAME = get_session_excel_filename()

active_tickers = set()
completed_tickers = set()
trade_records = []
lock = threading.Lock()
stop_event = threading.Event()
exit_reason = "SESSION_END"

if os.path.exists(EXCEL_FILENAME):
    try:
        existing_df = pd.read_excel(EXCEL_FILENAME)
        trade_records = existing_df.to_dict("records")
        for r in trade_records:
            completed_tickers.add(r.get("티커"))
        print(f"📂 기존 매매 기록({EXCEL_FILENAME}) {len(trade_records)}건을 불러왔습니다.")
    except Exception as e:
        print(f"⚠️ 기존 엑셀 불러오기 실패: {e}")


def wait_until_premarket_open():
    """미국 동부시간 오전 04:02 (프리장 개장 2분 후)까지 자동 대기"""
    while True:
        us_now = get_us_now()
        kr_now = get_korea_now()

        if us_now.weekday() >= 5:
            print("💤 현재 미국 주말입니다. 종료합니다.")
            return False

        premarket_open_us = us_now.replace(hour=4, minute=2, second=0, microsecond=0)

        if us_now >= premarket_open_us:
            if kr_now.hour < FORCE_EXIT_HOUR or kr_now.hour >= 16:
                return True

        if us_now < premarket_open_us:
            remaining = (premarket_open_us - us_now).total_seconds()
            open_kr_time = premarket_open_us.astimezone(ZoneInfo("Asia/Seoul"))
            mins, secs = divmod(int(remaining), 60)
            hours, mins = divmod(mins, 60)
            print(f"⏳ 프리장 개장 대기 중... [스캔 시작: 한국시간 {open_kr_time.strftime('%H:%M:%S')}] (남은 시간: {hours}시간 {mins}분)")
            time.sleep(min(30, remaining))
        else:
            print("💤 오늘 장은 이미 마감(새벽 3시 이후)되었습니다. 종료합니다.")
            return False


def is_no_entry_time():
    """한국 시간 21:30 ~ 익일 18:01 사이 신규 진입 및 스캔 전면 금지 (18:02 ~ 21:29 골든타임만 허용)"""
    kr_now = get_korea_now()
    # 18시 이전이거나 18:00~18:01인 경우 금지
    if kr_now.hour < 18:
        return True
    if kr_now.hour == 18 and kr_now.minute < 2:
        return True
    # 21:30 이후(자정 넘어 새벽 시간대 포함) 신규 진입 금지
    if kr_now.hour == 21 and kr_now.minute >= 30:
        return True
    if kr_now.hour >= 22:
        return True
    return False


def is_force_exit_time():
    kr_now = get_korea_now()
    if kr_now.hour >= 16 or kr_now.hour < FORCE_EXIT_HOUR:
        return False
    if kr_now.hour == FORCE_EXIT_HOUR and kr_now.minute < FORCE_EXIT_MINUTE:
        return False
    return True


def get_realtime_premarket_price(ticker):
    try:
        stock = yf.Ticker(ticker)
        info = stock.info
        price = info.get("preMarketPrice") or info.get("regularMarketPrice") or info.get("currentPrice")
        return float(price) if price else None
    except Exception:
        return None


def save_to_excel(record):
    with lock:
        trade_records.append(record)
        df = pd.DataFrame(trade_records)
        df.to_excel(EXCEL_FILENAME, index=False, engine='openpyxl')
        print(f"💾 [엑셀 기록] {record['티커']} ({record['상태']}) -> {EXCEL_FILENAME}")


def scan_premarket_top10():
    url = "https://stockanalysis.com/markets/premarket/gainers/"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    }
    try:
        res = requests.get(url, headers=headers, timeout=10)
        soup = BeautifulSoup(res.text, "lxml")
        table = soup.find("table")
        if not table:
            return []

        rows = table.find_all("tr")[1:30]
        candidates = []

        for row in rows:
            cols = [col.text.strip() for col in row.find_all("td")]
            if len(cols) < 6:
                continue

            symbol = cols[1]
            price_str = cols[4].replace("$", "").replace(",", "")
            vol_str = cols[5].replace(",", "")

            try:
                price = float(price_str)
                volume = int(vol_str) if vol_str.isdigit() else 0
            except ValueError:
                continue

            # $2.0 ~ $20.0 사이 중소형주 및 거래량 10만 주 이상 필터
            if MIN_PRICE <= price <= MAX_PRICE and volume >= 100000:
                candidates.append(symbol)
                if len(candidates) >= MAX_STOCKS:
                    break
        return candidates
    except Exception as e:
        print(f"⚠️ 급등주 스캔 오류: {e}")
        return []


def trade_worker(ticker):
    initial_price = get_realtime_premarket_price(ticker)
    if not initial_price or not (MIN_PRICE <= initial_price <= MAX_PRICE):
        with lock:
            active_tickers.discard(ticker)
            completed_tickers.add(ticker)
        return

    print(f"👀 [{ticker}] 선별 완료 (기준가: ${initial_price:.2f})! 2분 관찰 시작...")
    detect_time = get_korea_now().strftime("%H:%M:%S")
    elapsed = 0
    current_price = initial_price

    # 1. 2분간 관찰
    while elapsed < WAIT_SECONDS:
        if stop_event.is_set() or is_no_entry_time():
            with lock:
                active_tickers.discard(ticker)
            return

        time.sleep(CHECK_INTERVAL)
        elapsed += CHECK_INTERVAL
        
        latest = get_realtime_premarket_price(ticker)
        if latest:
            current_price = latest
            diff_pct = ((current_price - initial_price) / initial_price) * 100
            if diff_pct <= DROP_CANCEL_PCT:
                print(f"🚫 [{ticker}] 2분 내 급락({diff_pct:.2f}%) 매수 포기")
                save_to_excel({
                    "날짜": get_korea_now().strftime("%Y-%m-%d"),
                    "티커": ticker,
                    "상태": "매수포기(2분내하락)",
                    "첫감시가($)": round(initial_price, 2),
                    "매수가($)": 0,
                    "매도가($)": 0,
                    "매수수량": 0,
                    "투자금($)": 0,
                    "손익금($)": 0,
                    "수익률(%)": round(diff_pct, 2),
                    "진입시각": detect_time,
                    "종료시각": get_korea_now().strftime("%H:%M:%S")
                })
                with lock:
                    active_tickers.discard(ticker)
                    completed_tickers.add(ticker)
                return

    if stop_event.is_set() or is_no_entry_time():
        with lock:
            active_tickers.discard(ticker)
        return

    # 2. 2분 경과 후 적정 상승 구간 검증 (+0.2% ~ +6.5%)
    buy_price = get_realtime_premarket_price(ticker) or current_price
    rise_pct = ((buy_price - initial_price) / initial_price) * 100

    if rise_pct < MIN_RISE_PCT:
        print(f"⏸️ [{ticker}] 2분간 상승 탄력 부족({rise_pct:+.2f}% < +{MIN_RISE_PCT}%) 매수 보류")
        save_to_excel({
            "날짜": get_korea_now().strftime("%Y-%m-%d"),
            "티커": ticker,
            "상태": "매수포기(탄력부족)",
            "첫감시가($)": round(initial_price, 2),
            "매수가($)": 0,
            "매도가($)": 0,
            "매수수량": 0,
            "투자금($)": 0,
            "손익금($)": 0,
            "수익률(%)": round(rise_pct, 2),
            "진입시각": detect_time,
            "종료시각": get_korea_now().strftime("%H:%M:%S")
        })
        with lock:
            active_tickers.discard(ticker)
            completed_tickers.add(ticker)
        return

    if rise_pct > MAX_RISE_PCT:
        print(f"🔥 [{ticker}] 2분 내 과열 급등({rise_pct:+.2f}% > +{MAX_RISE_PCT}%) 추격 매수 포기")
        save_to_excel({
            "날짜": get_korea_now().strftime("%Y-%m-%d"),
            "티커": ticker,
            "상태": "매수포기(과열추격)",
            "첫감시가($)": round(initial_price, 2),
            "매수가($)": 0,
            "매도가($)": 0,
            "매수수량": 0,
            "투자금($)": 0,
            "손익금($)": 0,
            "수익률(%)": round(rise_pct, 2),
            "진입시각": detect_time,
            "종료시각": get_korea_now().strftime("%H:%M:%S")
        })
        with lock:
            active_tickers.discard(ticker)
            completed_tickers.add(ticker)
        return

    shares = int(INVEST_PER_STOCK // buy_price)
    if shares <= 0:
        with lock:
            active_tickers.discard(ticker)
            completed_tickers.add(ticker)
        return

    actual_invest = round(shares * buy_price, 2)
    buy_time = get_korea_now().strftime("%H:%M:%S")
    print(f"🛒 [{ticker}] 적정 상승 확인({rise_pct:+.2f}%) 가상 매수: {shares}주 @ ${buy_price:.2f}")

    # 3. 감시 및 청산
    while True:
        time.sleep(CHECK_INTERVAL)
        now_price = get_realtime_premarket_price(ticker) or buy_price
        profit_pct = ((now_price - buy_price) / buy_price) * 100

        if stop_event.is_set():
            sell_time = get_korea_now().strftime("%H:%M:%S")
            pnl_dollar = round((now_price - buy_price) * shares, 2)
            label = "강제청산(03:00)" if exit_reason == "FORCE_3AM" else "세션전환청산"
            print(f"⏰ [{ticker}] {label} | 매도: ${now_price:.2f} | 손익: ${pnl_dollar:+.2f}")
            save_to_excel({
                "날짜": get_korea_now().strftime("%Y-%m-%d"),
                "티커": ticker,
                "상태": label,
                "첫감시가($)": round(initial_price, 2),
                "매수가($)": round(buy_price, 2),
                "매도가($)": round(now_price, 2),
                "매수수량": shares,
                "투자금($)": actual_invest,
                "손익금($)": pnl_dollar,
                "수익률(%)": round(profit_pct, 2),
                "진입시각": buy_time,
                "종료시각": sell_time
            })
            break

        if profit_pct >= TAKE_PROFIT_PCT or profit_pct <= STOP_LOSS_PCT:
            status = f"익절매도(+{TAKE_PROFIT_PCT}%)" if profit_pct >= TAKE_PROFIT_PCT else f"손절매도({STOP_LOSS_PCT}%)"
            sell_time = get_korea_now().strftime("%H:%M:%S")
            pnl_dollar = round((now_price - buy_price) * shares, 2)
            print(f"🔔 [{ticker}] {status} | 매도: ${now_price:.2f} | 손익: ${pnl_dollar:+.2f}")
            save_to_excel({
                "날짜": get_korea_now().strftime("%Y-%m-%d"),
                "티커": ticker,
                "상태": status,
                "첫감시가($)": round(initial_price, 2),
                "매수가($)": round(buy_price, 2),
                "매도가($)": round(now_price, 2),
                "매수수량": shares,
                "투자금($)": actual_invest,
                "손익금($)": pnl_dollar,
                "수익률(%)": round(profit_pct, 2),
                "진입시각": buy_time,
                "종료시각": sell_time
            })
            break

    with lock:
        active_tickers.discard(ticker)
        completed_tickers.add(ticker)


def main():
    global exit_reason
    print(f"🚀 시뮬레이터 초기화 (한국시간: {get_korea_now().strftime('%Y-%m-%d %H:%M:%S')})")

    if not wait_until_premarket_open():
        return

    start_ts = time.time()
    print(f"🔥 프리장 가동 시작! (한국시간: {get_korea_now().strftime('%H:%M:%S')})")
    workers = []

    while True:
        if is_force_exit_time():
            print("⏰ 새벽 3시 강제 청산 시각 도달!")
            exit_reason = "FORCE_3AM"
            stop_event.set()
            for w in workers:
                w.join(timeout=15)
            break

        if time.time() - start_ts >= MAX_RUN_SECONDS:
            print("🔄 세션 최대 가동 시간(5시간 20분) 도달! 기록 저장을 위해 안전 종료합니다.")
            exit_reason = "SESSION_END"
            stop_event.set()
            for w in workers:
                w.join(timeout=15)
            break

        with lock:
            current_count = len(active_tickers)

        # 18:02 ~ 21:29 골든타임에만 신규 종목 스캔 및 진입
        if not is_no_entry_time() and current_count < MAX_STOCKS:
            top_tickers = scan_premarket_top10()
            for ticker in top_tickers:
                with lock:
                    if len(active_tickers) >= MAX_STOCKS:
                        break
                    if ticker not in active_tickers and ticker not in completed_tickers:
                        active_tickers.add(ticker)
                        t = threading.Thread(target=trade_worker, args=(ticker,), daemon=True)
                        t.start()
                        workers.append(t)
                        time.sleep(1)

        time.sleep(30)

    print(f"✅ 세션 종료 완료. 결과 파일: {EXCEL_FILENAME}")

if __name__ == "__main__":
    main()
