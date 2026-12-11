# -*- coding: utf-8 -*-
"""
눌림목 추적 (V2.0)
-----------------------------------------------------------------------
 눌림목 후보(사이트 기본 조건)에 처음 올라온 종목을 기억해 두고,
 그날부터 1주마다 종가를 기록합니다. 매수금지 패턴(No Demand)은 뺍니다.

   후보일  : 눌림목 후보에 처음 올라온 날 (스크리너 기준일)
   매수가  : 그날 기준 '신호 캔들 고가 + 1호가' (사이트·텔레그램과 같은 계산)
   1주~N주 : 후보일 + 7일, +14일 ... 의 종가 (그날 장이 쉬면 그 전 거래일 종가)

 저장 파일: docs/data/tracking.json  (매일 스크리너가 자동으로 고침)
-----------------------------------------------------------------------
"""
import datetime
import json
import os

from notify import pick_rows, price_plan, WARN_PATTERNS

추적_주수 = 8          # 후보일부터 몇 주 동안 기록할지
보관_일수 = 180        # 추적이 끝난 종목을 사이트에 남겨 둘 기간(후보일 기준)

TRACK_PATH = "docs/data/tracking.json"


def load(path=TRACK_PATH):
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    return {"items": []}


def save(state, path=TRACK_PATH):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=1)


def _d(s):
    return datetime.date.fromisoformat(s)


def _active(item, base_day):
    return (_d(base_day) - _d(item["후보일"])).days < 추적_주수 * 7


def add_candidates(state, data):
    """그날 눌림목 후보 중 처음 올라온 종목(매수금지 패턴 제외)을 추가. 추가한 개수를 돌려줌"""
    day = data["meta"]["기준일"]
    tracking_now = {it["종목코드"] for it in state["items"] if _active(it, day) or it["후보일"] == day}
    added = 0
    for s in pick_rows(data):
        code = s["종목코드"]
        if s.get("패턴") in WARN_PATTERNS or code in tracking_now:
            continue
        plan = price_plan(s, data["candles"].get(code))
        if not plan:
            continue
        state["items"].append({
            "종목코드": code, "종목명": s["종목명"], "업종명": s.get("업종명"),
            "후보일": day, "패턴": s.get("패턴"), "매칭일": s.get("매칭일"), "점수": s.get("점수"),
            "후보일 종가": plan["last"], "매수가": plan["buy"], "주간": [],
        })
        tracking_now.add(code)
        added += 1
    return added


def fill_weeks(state, base_day, series_of):
    """주간 종가 채우기. series_of(code, 후보일) -> {'YYYY-MM-DD': 종가} (없으면 None)"""
    end = _d(base_day)
    for it in state["items"]:
        start = _d(it["후보일"])
        have = {w["주"] for w in it["주간"]}
        need = [k for k in range(1, 추적_주수 + 1)
                if k not in have and start + datetime.timedelta(days=7 * k) <= end]
        want_now = _active(it, base_day)
        if not need and not want_now:
            continue
        ser = series_of(it["종목코드"], it["후보일"])
        if not ser:
            continue
        days = sorted(d for d in ser if d > it["후보일"] and d <= base_day)
        complete = bool(days) and days[-1] == base_day   # 오늘까지 시세가 다 있는지
        for k in need:
            target = (start + datetime.timedelta(days=7 * k)).isoformat()
            on = [d for d in days if d <= target]
            # 시세가 중간에 끊긴 종목은 그 주 종가를 알 수 없으므로 비워 두고 다음 실행 때 다시 채움
            if on and (complete or days[-1] >= target):
                it["주간"].append({"주": k, "일자": on[-1], "종가": int(round(ser[on[-1]]))})
        it["주간"].sort(key=lambda w: w["주"])
        if want_now and complete:
            it["현재일"], it["현재가"] = days[-1], int(round(ser[days[-1]]))
    for it in state["items"]:
        it["상태"] = "추적 중" if _active(it, base_day) else "추적 끝"
    keep_from = end - datetime.timedelta(days=보관_일수)
    state["items"] = [it for it in state["items"] if _d(it["후보일"]) >= keep_from]
    state["items"].sort(key=lambda it: (it["후보일"], it["종목명"]), reverse=True)
    state["기준일"] = base_day
    state["추적_주수"] = 추적_주수
    return state


def update(data, series_of, path=TRACK_PATH):
    """스크리너가 매일 부르는 함수: 오늘 후보 추가 → 주간 종가 채우기 → 저장"""
    state = load(path)
    added = add_candidates(state, data)
    fill_weeks(state, data["meta"]["기준일"], series_of)
    save(state, path)
    active = sum(1 for it in state["items"] if it["상태"] == "추적 중")
    print(f"  눌림목 추적: 오늘 새로 {added}종목, 추적 중 {active}종목 (전체 {len(state['items'])}종목)")
    return state
