import time
import threading
import requests
from bs4 import BeautifulSoup
import yfinance as yf
import pandas as pd
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

# ==========================================
# [사용자 설정 구역]
# ==========================================
MAX_STOCKS = 10            # 최대 동시 감시 종목 수 (10개)
INVEST_PER_STOCK = 500.0   # 종목당 매수 한도 ($500)
WAIT_SECONDS = 180         # 선별 후 지켜보는 시간 (3분 = 180초)
DROP_CANCEL_PCT = -3.0     # 3분 대기 중 하락 매수 포기 기준 (-3%)
TAKE_PROFIT_PCT = 5.0      # 익절 기준 (+5%)
STOP_LOSS_PCT = -3.0       # 손절 기준 (-3%)
CHECK_INTERVAL = 20         # 주가 감시 주기 (20초)
FORCE_EXIT_HOUR = 3        # 강제 청산 시각 (한국 시간 새벽 3시)
FORCE_EXIT_MINUTE = 0      # 강제 청산 분 (0분 -> 03:00)

EXCEL_FILENAME = f"premarket_trade_log_{datetime.now().strftime('%Y%m%d')}.xlsx"

# 전역 상태 관리 변수
active_tickers = set()
completed_tickers = set()  # 당일 이미 매수/포기한 종목 중복 진입 방지
trade_records = []
lock = threading.Lock()
stop_event = threading.Event()  # 새벽 3시 강제 종료 신호


def get_korea_now():
    return datetime.now(ZoneInfo("Asia/Seoul"))


def get_us_now():
    return datetime.now(ZoneInfo("America/New_York"))


def wait_until_premarket_open():
    """미국 동부시간 오전 04:00 (프리장 개장)까지 자동 대기하는 함수"""
    while True:
        us_now = get_us_now()
        kr_now = get_korea_now()

        # 주말(토요일=5, 일요일=6) 체크 (미국 시간 기준)
        if us_now.weekday() >= 5:
            print(f"💤 현재 미국 주말입니다. (미국시간: {us_now.strftime('%Y-%m-%d %H:%M:%S')}) 1시간 후 다시 확인합니다.")
            time.sleep(3600)
            continue

        # 미국 프리장 개장 시각: 미국 동부시간 04:00:00
        premarket_open_us = us_now.replace(hour=4, minute=0, second=0, microsecond=0)

        # 이미 오늘 프리장이 열렸고, 한국 시간 새벽 3시 이전이라면 즉시 시작
        if us_now >= premarket_open_us:
            if kr_now.hour < FORCE_EXIT_HOUR or kr_now.hour >= 16:
                print(f"✅ 이미 프리장 운영 시간입니다! 즉시 스캔을 시작합니다. (한국시간: {kr_now.strftime('%H:%M:%S')})")
                return

        # 프리장 개장 전이라면 남은 시간 계산 후 카운트다운 대기
        if us_now < premarket_open_us:
            remaining = (premarket_open_us - us_now).total_seconds()
            open_kr_time = premarket_open_us.astimezone(ZoneInfo("Asia/Seoul"))
            mins, secs = divmod(int(remaining), 60)
            hours, mins = divmod(mins, 60)
            print(f"⏳ 프리장 개장 대기 중... [예정: 한국시간 {open_kr_time.strftime('%H:%M:%S')}] (남은 시간: {hours}시간 {mins}분 {secs}초)", end="\r")
            time.sleep(min(10, remaining))
        else:
            # 새벽 3시 강제청산 이후 당일 낮 시간대인 경우 내일 프리장까지 대기
            next_open_us = premarket_open_us + timedelta(days=1)
            remaining = (next_open_us - us_now).total_seconds()
            open_kr_time = next_open_us.astimezone(ZoneInfo("Asia/Seoul"))
            print(f"⏳ 다음 프리장 개장 대기 중... [예정: {open_kr_time.strftime('%Y-%m-%d %H:%M:%S')}]", end="\r")
            time.sleep(60)


def is_force_exit_time():
    """현재 한국 시간이 새벽 3시(03:00 ~ 15:59 사이)인지 확인"""
    kr_now = get_korea_now()
    # 오후 4시(16시) 이후 ~ 자정(23시)까지는 당일 저녁이므로 False
    if kr_now.hour >= 16:
        return False
    # 새벽 0시 ~ 2시 59분까지는 아직 청산 전이므로 False
    if kr_now.hour < FORCE_EXIT_HOUR:
        return False
    if kr_now.hour == FORCE_EXIT_HOUR and kr_now.minute < FORCE_EXIT_MINUTE:
        return False
    return True


def get_realtime_premarket_price(ticker):
    """야후 파이낸스에서 실시간 프리장(또는 정규장) 주가를 가져옵니다."""
    try:
        stock = yf.Ticker(ticker)
        info = stock.info
        price = info.get("preMarketPrice") or info.get("regularMarketPrice") or info.get("currentPrice")
        return float(price) if price else None
    except Exception:
        return None


def save_to_excel(record):
    """매매 결과를 엑셀 파일에 실시간 저장합니다."""
    with lock:
        trade_records.append(record)
        df = pd.DataFrame(trade_records)
        df.to_excel(EXCEL_FILENAME, index=False, engine='openpyxl')
        print(f"💾 [엑셀 기록] {record['티커']} ({record['상태']}) -> {EXCEL_FILENAME}")


def scan_premarket_top10():
    """프리장 상승률 상위 종목 중 조건에 맞는 최대 10개 티커 추출"""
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

            if price >= 2.0 and volume >= 100000:
                candidates.append(symbol)
                if len(candidates) >= MAX_STOCKS:
                    break
        return candidates
    except Exception as e:
        print(f"⚠️ 급등주 스캔 오류: {e}")
        return []


def trade_worker(ticker):
    """개별 종목 3분 관찰 -> 매수 -> 익절/손절/새벽3시 강제청산"""
    print(f"👀 [{ticker}] 선별 완료! 첫 감시가 측정 및 3분 관찰 시작...")
    
    initial_price = get_realtime_premarket_price(ticker)
    if not initial_price:
        print(f"❌ [{ticker}] 초기 가격 조회 실패로 종료")
        with lock:
            active_tickers.discard(ticker)
            completed_tickers.add(ticker)
        return

    detect_time = get_korea_now().strftime("%H:%M:%S")
    print(f"📌 [{ticker}] 첫 감시가: ${initial_price:.2f} (시각: {detect_time})")

    # 1. 3분간 관찰
    elapsed = 0
    current_price = initial_price

    while elapsed < WAIT_SECONDS:
        if stop_event.is_set():
            print(f"🛑 [{ticker}] 새벽 3시 도달로 관찰 중단 (미매수)")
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
                print(f"🚫 [{ticker}] 3분 내 급락({diff_pct:.2f}%) 발생! 매수 포기")
                save_to_excel({
                    "날짜": get_korea_now().strftime("%Y-%m-%d"),
                    "티커": ticker,
                    "상태": "매수포기(3분내하락)",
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

    # 2. 3분 방어 성공 시 가상 매수 ($500 한도)
    if stop_event.is_set():
        with lock:
            active_tickers.discard(ticker)
        return

    buy_price = get_realtime_premarket_price(ticker) or current_price
    shares = int(INVEST_PER_STOCK // buy_price)
    
    if shares <= 0:
        print(f"⚠️ [{ticker}] 주가(${buy_price:.2f})가 $500 초과로 매수 불가")
        with lock:
            active_tickers.discard(ticker)
            completed_tickers.add(ticker)
        return

    actual_invest = round(shares * buy_price, 2)
    buy_time = get_korea_now().strftime("%H:%M:%S")
    print(f"🛒 [{ticker}] 가상 매수 체결: {shares}주 @ ${buy_price:.2f} (총 ${actual_invest})")

    # 3. 연속 감시 (익절 +5% / 손절 -3% / 새벽 3시 강제청산)
    while True:
        time.sleep(CHECK_INTERVAL)
        now_price = get_realtime_premarket_price(ticker) or buy_price
        profit_pct = ((now_price - buy_price) / buy_price) * 100

        # 새벽 3시 강제 청산 신호 확인
        if stop_event.is_set():
            sell_time = get_korea_now().strftime("%H:%M:%S")
            pnl_dollar = round((now_price - buy_price) * shares, 2)
            print(f"⏰ [{ticker}] 새벽 3시 강제청산! 매도가: ${now_price:.2f} | 손익: ${pnl_dollar:+.2f} ({profit_pct:+.2f}%)")
            save_to_excel({
                "날짜": get_korea_now().strftime("%Y-%m-%d"),
                "티커": ticker,
                "상태": "강제청산(03:00)",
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

        print(f"   📊 [{ticker}] 보유 중 | 매수: ${buy_price:.2f} -> 현재: ${now_price:.2f} ({profit_pct:+.2f}%)")

        # 익절 또는 손절 도달 시 매도
        if profit_pct >= TAKE_PROFIT_PCT or profit_pct <= STOP_LOSS_PCT:
            status = "익절매도(+5%)" if profit_pct >= TAKE_PROFIT_PCT else "손절매도(-3%)"
            sell_time = get_korea_now().strftime("%H:%M:%S")
            pnl_dollar = round((now_price - buy_price) * shares, 2)
            
            print(f"🔔 [{ticker}] {status} 완료! 매도가: ${now_price:.2f} | 손익: ${pnl_dollar:+.2f} ({profit_pct:+.2f}%)")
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
    print("==========================================================")
    print("🚀 미국 프리장 급등주 자동 대기 & 가상 매매 시뮬레이터")
    print(f"   - 자동 시작: 미국 프리장 개장 정각 (미국 동부 04:00)")
    print(f"   - 강제 청산: 한국 시간 새벽 {FORCE_EXIT_HOUR:02d}:{FORCE_EXIT_MINUTE:02d}")
    print(f"   - 매매 규칙: 최대 {MAX_STOCKS}종목 / 종목당 ${INVEST_PER_STOCK} / 익절 +{TAKE_PROFIT_PCT}% / 손절 {STOP_LOSS_PCT}%")
    print("==========================================================\n")

    # 1. 프리장 열리기 전이면 자동 대기
    wait_until_premarket_open()
    print("\n🔥 프리장 개장! 급등주 스캔 및 가상 매매를 시작합니다.\n")

    workers = []

    try:
        while True:
            # 2. 새벽 3시 강제 청산 시간 체크
            if is_force_exit_time():
                print(f"\n⏰ 한국 시간 새벽 {FORCE_EXIT_HOUR:02d}:{FORCE_EXIT_MINUTE:02d} 도달! 보유 중인 모든 종목을 강제 청산합니다...")
                stop_event.set()
                # 실행 중인 모든 감시 스레드가 엑셀 기록을 마칠 때까지 최대 15초 대기
                for w in workers:
                    w.join(timeout=15)
                print(f"\n✅ 오늘의 모든 매매 및 강제 청산이 완료되었습니다. 결과 파일: '{EXCEL_FILENAME}'")
                break

            with lock:
                current_count = len(active_tickers)

            # 3. 빈자리가 있으면 신규 급등주 스캔 (당일 이미 매매/포기한 종목은 제외)
            if current_count < MAX_STOCKS:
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

    except KeyboardInterrupt:
        print("\n🛑 사용자에 의해 수동 종료되었습니다.")
        stop_event.set()


if __name__ == "__main__":
    main()