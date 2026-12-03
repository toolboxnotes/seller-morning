"""
재고 흐름 점검(SP-API, 조회만) — 정상 고객 판매 말고 FBA 재고가 어디로 나가고 들어왔는지

정리하는 것
  · 고객 출고(판매)          재고 원장 Shipments(비교 기준)
  · 2차 판매(Grade and Resell) 반품된 상품을 Amazon이 중고로 다시 판매(SKU가 amzn.gr. 로 시작)
  · 고객 반품 입고            판매 가능 / 판매 불가(고객 파손·불량)로 나눔 + 반품 처리 결과(재고로 돌아옴·즉시 기부·보상)
  · 제거·폐기                제거 주문(폐기 Disposal · 반송 Return · 청산 Liquidation) 수량·상태·수수료, 자동 생성 여부
  · 창고 조정                분실 · 창고 파손 · 찾음 · Amazon 폐기(D) · 재고 정정 · 판매 가능↔불가 상태 변경 · SKU 재정의
  · 입고 수량 정정(−)         입고 후 줄어든 수량
  · 교체 발송                고객에게 무료로 다시 보낸 상품
  · 보상                     분실·파손·반품 보상과 보상 되돌림
  · 폐기 예정 가능            재고 기간 365일 초과 · 제거 대기 수량(‘자동 제거’ 설정이면 대상일 수 있음)

자료(모두 SP-API 보고서, 같은 날 이미 받은 보고서는 다시 받지 않음)
  재고 원장 GET_LEDGER_DETAIL_VIEW_DATA(18개월) · 제거 주문 GET_FBA_FULFILLMENT_REMOVAL_ORDER_DETAIL_DATA
  · 제거 배송 GET_FBA_FULFILLMENT_REMOVAL_SHIPMENT_DETAIL_DATA · 반품 GET_FBA_FULFILLMENT_CUSTOMER_RETURNS_DATA
  · 교체 GET_FBA_FULFILLMENT_CUSTOMER_SHIPMENT_REPLACEMENT_DATA · 보상 GET_FBA_REIMBURSEMENTS_DATA
  · FBA 재고 GET_FBA_INVENTORY_PLANNING_DATA
필요 권한: Amazon Fulfillment(FBA 재고 보고서가 되면 있음)
결과: reports/inv_flow/inv_flow_날짜.xlsx · Amazon의 ‘자동 제거(폐기)’ 설정 자체는 API로 읽을 수 없음
"""

from collections import defaultdict
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Dict, List, Optional, Tuple

BASE_DIR = Path(__file__).resolve().parent.parent
OUT_DIR = BASE_DIR / "reports" / "inv_flow"
RAW_DIR = BASE_DIR / "reports" / "api_raw"
LONG_DAYS = 540            # 재고 원장·보상·제거는 18개월
WINDOWS = (30, 90)         # 요약 기간

# ---------------------------------------------------------------- 분류

ADJ = {  # Amazon 재고 조정 사유 코드 → 분류
    "M": "분실(창고)", "5": "분실(창고)",
    "E": "파손(창고)", "H": "파손(창고)", "K": "파손(창고)", "U": "파손(창고)", "6": "파손(창고)", "7": "파손(창고)",
    "G": "파손·기타(G)",
    "F": "찾음", "N": "찾음",
    "D": "폐기(Amazon 처리, 조정)",
    "O": "재고 정정(O)",
    "3": "SKU 재정의(+)", "4": "SKU 재정의(−)",
}
SELLABLE = "SELLABLE"

# 요약 표 순서와 설명
CATS = [
    ("고객 출고(판매)", "Shipments — 고객 주문 출고(다채널 배송 MCF 포함). 비교 기준"),
    ("2차 판매(Grade and Resell)", "반품된 상품을 Amazon이 등급을 매겨 중고로 다시 판매(SKU amzn.gr.…)"),
    ("반품 입고 · 판매 가능", "고객 반품이 다시 판매 가능 재고로 들어옴(다시 팔림)"),
    ("반품 입고 · 판매 불가", "고객 파손·불량으로 판매 불가 재고로 들어옴(제거·폐기 대상)"),
    ("제거·폐기 출고", "재고 원장 VendorReturns — 제거 주문으로 창고에서 나감(폐기·반송·청산은 ‘제거·폐기 주문’ 시트)"),
    ("폐기(Amazon 처리, 조정)", "재고 조정 D — Amazon이 폐기 처리"),
    ("분실(창고)", "재고 조정 M·5 — 창고 분실(보상 여부는 ‘재무·보상 점검’)"),
    ("파손(창고)", "재고 조정 E·H·K·U·6·7 — 창고에서 파손"),
    ("파손·기타(G)", "재고 조정 G"),
    ("찾음", "재고 조정 F·N — 분실로 잡혔다가 다시 찾음"),
    ("재고 정정(O)", "재고 조정 O — 수량 정정"),
    ("판매 불가로 바뀜", "재고 조정 P(+) — 상태가 판매 불가(창고 파손·불량 등)로 바뀜(같은 수량이 Q(−)로 원래 상태에서 빠짐)"),
    ("판매 가능으로 바뀜", "재고 조정 P(+) — 판매 불가였던 상품이 판매 가능으로 바뀜"),
    ("SKU 재정의(+)", "재고 조정 3 — 다른 SKU(예: Grade and Resell)로 옮겨져 들어옴"),
    ("SKU 재정의(−)", "재고 조정 4 — 다른 SKU로 옮겨져 나감"),
    ("입고", "Receipts(+) — 입고 배송으로 들어옴"),
    ("입고 수량 정정(−)", "Receipts(−) — 입고 후 수량이 줄어듦(입고 배송 수량 차이 확인)"),
    ("창고 간 이동(순)", "WhseTransfers 합계 — 보통 0에 가까움"),
    ("기타 조정", "위에 없는 조정 코드"),
]


def _g(r: Dict, *names, default=""):
    low = {str(k).strip().lower().replace("_", "-").replace(" ", "-"): v for k, v in r.items()}
    for n in names:
        v = low.get(n.lower().replace("_", "-").replace(" ", "-"))
        if v not in (None, ""):
            return v
    return default


def _num(v) -> float:
    try:
        return float(str(v).replace(",", "").replace("$", "") or 0)
    except ValueError:
        return 0.0


def _d(v) -> Optional[date]:
    s = str(v or "").strip()
    for f, n in (("%Y-%m-%d", 10), ("%m/%d/%Y", 10), ("%Y/%m/%d", 10), ("%d.%m.%Y", 10)):
        try:
            return datetime.strptime(s[:n], f).date()
        except ValueError:
            continue
    return None


def _is_gr(sku: str) -> bool:
    return str(sku or "").lower().startswith("amzn.gr.")


def classify(r: Dict) -> Tuple[str, float]:
    """재고 원장 한 줄 → (분류, 수량(재고 증감, 부호 있음))."""
    et = str(_g(r, "Event Type", "event-type")).strip().lower()
    q = _num(_g(r, "Quantity", "quantity"))
    disp = str(_g(r, "Disposition", "disposition")).strip().upper()
    sku = str(_g(r, "MSKU", "msku", "sku"))
    if et == "shipments":
        return ("2차 판매(Grade and Resell)" if _is_gr(sku) else "고객 출고(판매)"), q
    if et == "customerreturns":
        return ("반품 입고 · 판매 가능" if disp == SELLABLE else "반품 입고 · 판매 불가"), q
    if et == "vendorreturns":
        return "제거·폐기 출고", q
    if et == "receipts":
        return ("입고" if q >= 0 else "입고 수량 정정(−)"), q
    if et == "whsetransfers":
        return "창고 간 이동(순)", q
    if et == "adjustments":
        rs = str(_g(r, "Reason", "reason")).strip().upper()
        if rs == "P":      # 상태 변경(+): 바뀐 뒤의 상태로 들어옴 → 이 줄로 셈
            return ("판매 불가로 바뀜" if disp != SELLABLE else "판매 가능으로 바뀜"), q
        if rs == "Q":      # 상태 변경(−): P와 짝(같은 수량이 원래 상태에서 빠짐) → 요약에서는 세지 않음
            return "상태 변경(−, P와 짝)", q
        return ADJ.get(rs, "기타 조정"), q
    return "기타 조정", q


# ---------------------------------------------------------------- 보고서 받기(같은 날 받은 것은 재사용)

def _cached(tag: str) -> Optional[Path]:
    for ext in (".txt", ".json"):
        p = RAW_DIR / f"{tag}_{date.today()}{ext}"
        if p.exists() and p.stat().st_size > 0:
            return p
    return None


def get_report(c, rtype: str, days, tag: str) -> List[Dict]:
    """days는 숫자 또는 (540, 365, 90)처럼 여러 개(긴 기간이 거절되면 짧게 다시)."""
    import inventory as inv
    p = _cached(tag)
    if p:
        print(f"   (오늘 받은 {p.name} 다시 사용)")
        return inv.read_report(p)[1]
    last = None
    for dd in (days if isinstance(days, (list, tuple)) else (days,)):
        end = datetime.now(timezone.utc) - timedelta(minutes=5)
        try:
            p = c.report(rtype, end - timedelta(days=dd), end, save_as=f"{tag}_{date.today()}")
            return inv.read_report(p)[1] if p else []
        except Exception as e:          # 기간이 너무 길다는 등 → 짧게
            last = e
            if getattr(e, "status", 0) == 403:
                raise
            print(f"     {dd}일로 실패 → 더 짧게 다시: {str(e)[:120]}")
    raise last


def get_snapshot(c, rtype: str, tag: str) -> List[Dict]:
    import inventory as inv
    p = _cached(tag)
    if p:
        print(f"   (오늘 받은 {p.name} 다시 사용)")
        return inv.read_report(p)[1]
    p = c.report(rtype, save_as=f"{tag}_{date.today()}")
    return inv.read_report(p)[1] if p else []


# ---------------------------------------------------------------- 정리

def aged_buckets(r: Dict) -> Tuple[float, float]:
    """FBA 재고(Inventory Planning) 한 줄 → (181일 이상, 365일 초과). 열 이름이 바뀐 보고서도 처리."""
    keys = {str(k).strip().lower() for k in r}
    n = lambda k: _num(_g(r, k))
    if "inv-age-181-to-270-days" in keys:
        mid = n("inv-age-181-to-270-days") + n("inv-age-271-to-365-days")
    else:
        mid = n("inv-age-181-to-330-days") + n("inv-age-331-to-365-days")
    over = n("inv-age-366-to-455-days") + n("inv-age-456-plus-days") + n("inv-age-365-plus-days")
    return mid + over, over


def ledger_flow(ledger: List[Dict], today: date):
    """→ 기간별 분류 합계, SKU별(90일), 월별(18개월), 상세 줄(90일, 고객 출고·입고·이동 제외)."""
    tot = {w: defaultdict(float) for w in WINDOWS + (LONG_DAYS,)}
    by_sku: Dict[str, Dict] = {}
    by_month: Dict[str, Dict[str, float]] = defaultdict(lambda: defaultdict(float))
    detail, gr = [], []
    first = None
    for r in ledger:
        d = _d(_g(r, "Date", "date"))
        if not d:
            continue
        first = d if first is None or d < first else first
        cat, q = classify(r)
        age = (today - d).days
        for w in tot:
            if age < w:
                tot[w][cat] += q
        by_month[d.strftime("%Y-%m")][cat] += q
        sku = str(_g(r, "MSKU", "msku", "sku"))
        if _is_gr(sku):
            gr.append({"날짜": d.isoformat(), "Grade and Resell SKU": sku, "FNSKU": _g(r, "FNSKU", "fnsku"),
                       "ASIN": _g(r, "ASIN", "asin"), "이벤트": _g(r, "Event Type"), "수량": q,
                       "상태": _g(r, "Disposition"), "사유 코드": _g(r, "Reason"), "물류 센터": _g(r, "Fulfillment Center")})
        if age >= 90:
            continue
        key = sku or str(_g(r, "FNSKU", "fnsku"))
        s = by_sku.setdefault(key, {"SKU": key, "ASIN": _g(r, "ASIN", "asin"), "상품명": str(_g(r, "Title", "title"))[:60]})
        s[cat] = s.get(cat, 0) + q
        if cat not in ("고객 출고(판매)", "입고", "창고 간 이동(순)"):
            detail.append({"날짜": d.isoformat(), "분류": cat, "SKU": sku, "FNSKU": _g(r, "FNSKU", "fnsku"),
                           "ASIN": _g(r, "ASIN", "asin"), "상품명": str(_g(r, "Title", "title"))[:50], "수량": q,
                           "상태(Disposition)": _g(r, "Disposition"), "사유 코드": _g(r, "Reason"),
                           "Reference ID": _g(r, "Reference ID", "reference-id"), "물류 센터": _g(r, "Fulfillment Center")})
    detail.sort(key=lambda x: x["날짜"], reverse=True)
    gr.sort(key=lambda x: x["날짜"], reverse=True)
    return tot, by_sku, by_month, detail, gr, first


SOURCES = (  # 제거 주문 출처(order-source) → 설명. 위에서부터 먼저 맞는 것
    ("aged", "자동 · Amazon 장기 재고 제거"),
    ("stranded", "자동 · 판매 중지(Stranded) 재고 제거"),
    ("unfulfillable", "자동 · 판매 불가 재고 제거(내 설정)"),
    ("manual", "직접 요청"),
    ("seller-initiated", "직접 요청"),
)


def source_label(v: str) -> str:
    s = str(v or "").lower()
    for k, lab in SOURCES:
        if k in s:
            return lab
    return "자동 · 기타" if ("auto" in s or "amazon" in s) else (str(v or "") or "알 수 없음")


def removal_type(v: str) -> str:
    t = str(v or "").lower()
    if "dispos" in t:
        return "폐기"
    if "liquid" in t:
        return "청산(Liquidation)"
    if "donat" in t:
        return "기부"
    if "return" in t:
        return "반송(내게 돌려받음)"
    return str(v or "")


def removals(orders: List[Dict], today: date) -> List[Dict]:
    out = []
    for r in orders:
        req = _d(_g(r, "request-date"))
        upd = _d(_g(r, "last-updated-date"))
        src = str(_g(r, "order-source"))
        out.append({
            "요청일": req.isoformat() if req else "", "최근 변경": upd.isoformat() if upd else "",
            "구분": removal_type(_g(r, "order-type")),
            "자동 생성": "예(자동)" if source_label(src).startswith("자동") else ("" if not src else "아니오"),
            "출처 설명": source_label(src),
            "주문 출처": src, "상태": _g(r, "order-status"), "주문 ID": _g(r, "order-id"),
            "SKU": _g(r, "sku"), "FNSKU": _g(r, "fnsku"), "재고 상태": _g(r, "disposition"),
            "요청": _num(_g(r, "requested-quantity")), "취소": _num(_g(r, "cancelled-quantity")),
            "폐기됨": _num(_g(r, "disposed-quantity")), "발송됨": _num(_g(r, "shipped-quantity")),
            "처리 중": _num(_g(r, "in-process-quantity")), "수수료": round(_num(_g(r, "removal-fee")), 2),
            "통화": _g(r, "currency"), "_req": req, "_upd": upd or req})
    out.sort(key=lambda x: (x["_upd"] or date.min), reverse=True)
    return out


def removal_shipments(rows: List[Dict]) -> List[Dict]:
    out = [{"제거일": str(_g(r, "removal-date"))[:10], "발송일": str(_g(r, "shipment-date"))[:10], "주문 ID": _g(r, "order-id"),
            "구분": removal_type(_g(r, "removal-order-type")), "SKU": _g(r, "sku"), "FNSKU": _g(r, "fnsku"),
            "재고 상태": _g(r, "disposition"), "발송 수량": _num(_g(r, "shipped-quantity")),
            "택배사": _g(r, "carrier"), "운송장": _g(r, "tracking-number")} for r in rows]
    out.sort(key=lambda x: x["발송일"] or x["제거일"], reverse=True)
    return out


RETURN_STATUS = {"unit returned to inventory": "재고로 돌아옴", "immediate_donation": "즉시 기부(재고로 안 들어옴)",
                 "reimbursed": "보상됨", "repackaged successfully": "재포장 후 재고로", "disposed of": "폐기",
                 "pending": "처리 중"}


def returns_rows(rows: List[Dict], today: date) -> List[Dict]:
    out = []
    for r in rows:
        d = _d(_g(r, "return-date"))
        st = str(_g(r, "status"))
        out.append({"반품일": d.isoformat() if d else "", "처리 결과": RETURN_STATUS.get(st.strip().lower(), st),
                    "반품 후 상태": _g(r, "detailed-disposition"), "사유": _g(r, "reason"), "수량": _num(_g(r, "quantity")) or 1,
                    "SKU": _g(r, "sku"), "ASIN": _g(r, "asin"), "상품명": str(_g(r, "product-name"))[:50],
                    "주문": _g(r, "order-id"), "물류 센터": _g(r, "fulfillment-center-id"),
                    "고객 의견": str(_g(r, "customer-comments"))[:120], "_d": d})
    out.sort(key=lambda x: x["반품일"], reverse=True)
    return out


def replacements(rows: List[Dict]) -> List[Dict]:
    out = [{"발송일": str(_g(r, "shipment-date"))[:10], "SKU": _g(r, "sku"), "ASIN": _g(r, "asin"),
            "수량": _num(_g(r, "quantity")) or 1, "사유 코드": _g(r, "replacement-reason-code"),
            "교체 주문": _g(r, "replacement-amazon-order-id"), "원래 주문": _g(r, "original-amazon-order-id"),
            "물류 센터": _g(r, "fulfillment-center-id")} for r in rows]
    out.sort(key=lambda x: x["발송일"], reverse=True)
    return out


REIMB = {"lost_warehouse": "창고 분실", "damaged_warehouse": "창고 파손", "customerreturn": "반품 안 옴·반품 파손",
         "customerserviceissue": "고객 서비스 처리", "reimbursement_reversal": "보상 되돌림(다시 찾음 등)",
         "lost_inbound": "입고 분실", "damaged_inbound": "입고 파손", "removal_order_lost": "제거 중 분실",
         "removal_order_damaged": "제거 중 파손", "fee_correction": "수수료 정정"}


def reimb_rows(rows: List[Dict], today: date, days: int = 90) -> List[Dict]:
    out = []
    for r in rows:
        d = _d(_g(r, "approval-date"))
        if not d or (today - d).days >= days:
            continue
        why = str(_g(r, "reason"))
        out.append({"승인일": d.isoformat(), "사유": REIMB.get(why.lower(), why), "SKU": _g(r, "sku"), "ASIN": _g(r, "asin"),
                    "수량": _num(_g(r, "quantity-reimbursed-total")), "금액($)": round(_num(_g(r, "amount-total")), 2),
                    "주문": _g(r, "amazon-order-id"), "보상 ID": _g(r, "reimbursement-id")})
    out.sort(key=lambda x: x["승인일"], reverse=True)
    return out


def at_risk(inv_rows: List[Dict]) -> List[Dict]:
    out = []
    for r in inv_rows:
        a181, a365 = aged_buckets(r)
        pend = abs(_num(_g(r, "pending-removal-quantity")))
        unf = _num(_g(r, "unfulfillable-quantity"))
        if a365 <= 0 and pend <= 0 and unf <= 0:
            continue
        out.append({"SKU": _g(r, "sku"), "ASIN": _g(r, "asin"), "상품명": str(_g(r, "product-name"))[:50],
                    "판매 가능": _num(_g(r, "available")), "365일 초과": a365,
                    "366~455일": _num(_g(r, "inv-age-366-to-455-days")), "456일 이상": _num(_g(r, "inv-age-456-plus-days")),
                    "제거 대기": pend, "판매 불가": unf, "최근 90일 판매": _num(_g(r, "units-shipped-t90")),
                    "Amazon 제안": _g(r, "recommended-action"), "다음 달 보관료 추정($)": round(_num(_g(r, "estimated-storage-cost-next-month")), 2)})
    out.sort(key=lambda x: (-(x["365일 초과"] + x["제거 대기"]), -x["365일 초과"]))
    return out


# ---------------------------------------------------------------- 실행

def run(open_report: bool = False) -> Optional[Path]:
    import sp_api
    import daily_bus as bus
    cfg = sp_api.load_config()
    if not sp_api.ready(cfg):
        print("❌ SP-API 설정이 필요합니다(⚙ 설정). 재고 흐름 점검은 API로만 합니다.")
        return None
    c = sp_api.Client(cfg)
    today = date.today()
    src, data = {}, {}

    def get(label, fn):
        try:
            print(f"   ▶ {label}...")
            data[label] = fn()
            src[label] = f"SP-API {len(data[label])}행"
        except Exception as e:
            data[label] = []
            st = getattr(e, "status", 0)
            src[label] = "권한 없음(Amazon Fulfillment 역할 필요)" if st == 403 else f"실패: {str(e)[:150]}"
            print(f"   ⚠ {label}: {src[label]}")
        sp_api._src(f"재고 흐름 {label}", "API" if not src[label].startswith(("권한", "실패")) else "API 실패", src[label])

    print("【1】 데이터 받기(보고서마다 1~5분, 오늘 이미 받은 것은 다시 사용)")
    get("재고 원장(18개월)", lambda: get_report(c, "GET_LEDGER_DETAIL_VIEW_DATA", LONG_DAYS, "ledger"))
    get("제거 주문", lambda: get_report(c, "GET_FBA_FULFILLMENT_REMOVAL_ORDER_DETAIL_DATA", (LONG_DAYS, 365, 90), "removal_orders"))
    get("제거 배송", lambda: get_report(c, "GET_FBA_FULFILLMENT_REMOVAL_SHIPMENT_DETAIL_DATA", (LONG_DAYS, 365, 90), "removal_shipments"))
    get("반품(180일)", lambda: get_report(c, "GET_FBA_FULFILLMENT_CUSTOMER_RETURNS_DATA", 180, "returns_long"))
    get("교체 발송(180일)", lambda: get_report(c, "GET_FBA_FULFILLMENT_CUSTOMER_SHIPMENT_REPLACEMENT_DATA", (180, 90), "replacements"))
    get("보상(18개월)", lambda: get_report(c, "GET_FBA_REIMBURSEMENTS_DATA", LONG_DAYS, "reimbursements"))
    get("FBA 재고", lambda: get_snapshot(c, "GET_FBA_INVENTORY_PLANNING_DATA", "fba_inventory"))

    print("\n【2】 정리")
    res = analyze(data, today)
    out = OUT_DIR / f"inv_flow_{today}.xlsx"
    write(out, res, src, today)
    bus.record("재고 흐름", res["kpis"], res["alerts"], report=out)
    print("   " + " · ".join(f"{k} {v}" for k, v in res["kpis"].items()))
    print(f"✅ 재고 흐름 점검 → {out}")
    if open_report:
        try:
            __import__("platform_util").open_path(str(out))
        except Exception:
            pass
    return out


def analyze(data: Dict[str, List[Dict]], today: date) -> Dict:
    tot, by_sku, by_month, detail, gr, first = ledger_flow(data.get("재고 원장(18개월)", []), today)
    rem = removals(data.get("제거 주문", []), today)
    rship = removal_shipments(data.get("제거 배송", []))
    ret = returns_rows(data.get("반품(180일)", []), today)
    rep = replacements(data.get("교체 발송(180일)", []))
    reimb = reimb_rows(data.get("보상(18개월)", []), today)
    risk = at_risk(data.get("FBA 재고", []))

    def within(d, n):
        return d is not None and (today - d).days < n
    disp30 = [r for r in rem if r["구분"] == "폐기" and within(r["_upd"], 30) and r["폐기됨"] > 0]
    disp_sell30 = [r for r in disp30 if str(r["재고 상태"]).strip().upper() == SELLABLE]
    in_proc = [r for r in rem if r["처리 중"] > 0 or str(r["상태"]).lower() in ("pending", "planned", "in progress", "processing")]
    auto90 = [r for r in rem if r["자동 생성"].startswith("예") and within(r["_req"], 90)]
    donate90 = [r for r in ret if r["처리 결과"].startswith("즉시 기부") and within(r["_d"], 90)]
    over365 = sum(r["365일 초과"] for r in risk)
    pend = sum(r["제거 대기"] for r in risk)
    t90 = tot[90]

    # 요약 표
    summary = []
    for cat, why in CATS:
        vals = [round(tot[w].get(cat, 0), 0) for w in (30, 90, LONG_DAYS)]
        if not any(vals):
            continue
        summary.append({"구분": cat, "최근 30일": vals[0], "최근 90일": vals[1], "18개월": vals[2],
                        "설명": why})
    rem90 = [r for r in rem if within(r["_req"], 90)]
    for label, rows in (("제거 주문 · 폐기 완료 수량", [r for r in rem90 if r["구분"] == "폐기"]),
                        ("제거 주문 · 반송 발송 수량", [r for r in rem90 if r["구분"].startswith("반송")]),
                        ("제거 주문 · 청산 수량", [r for r in rem90 if r["구분"].startswith("청산")])):
        q = sum(r["폐기됨"] if r["구분"] == "폐기" else r["발송됨"] for r in rows)
        if rows:
            summary.append({"구분": label, "최근 30일": "", "최근 90일": q, "18개월": "",
                            "설명": f"제거 주문 {len(rows)}줄(요청일 기준 90일), 수수료 ${sum(r['수수료'] for r in rows):,.2f}"})
    if donate90:
        summary.append({"구분": "반품 · 즉시 기부", "최근 30일": "", "최근 90일": sum(r["수량"] for r in donate90), "18개월": "",
                        "설명": "고객 반품이 재고로 들어오지 않고 바로 기부 처리됨(반품 보고서 status)"})
    if rep:
        summary.append({"구분": "교체 발송", "최근 30일": "", "최근 90일": sum(r["수량"] for r in rep if within(_d(r["발송일"]), 90)),
                        "18개월": "", "설명": "고객에게 무료로 다시 보낸 상품(교체 보고서, 180일까지)"})
    if reimb:
        summary.append({"구분": "보상 받음(90일)", "최근 30일": "", "최근 90일": sum(r["수량"] for r in reimb if not r["사유"].startswith("보상 되돌림")),
                        "18개월": "", "설명": f"보상 금액 ${sum(r['금액($)'] for r in reimb):,.2f}(되돌림 포함 합계)"})

    # 제거 주문 출처별(받은 기간 전체, 보통 18개월)
    src_agg: Dict[Tuple[str, str], Dict] = {}
    for r in rem:
        k = (r["출처 설명"], r["구분"])
        a = src_agg.setdefault(k, {"출처": k[0], "구분": k[1], "주문 수": set(), "요청": 0, "폐기됨": 0, "발송됨(청산·반송)": 0,
                                    "처리 중": 0, "취소": 0, "그중 판매 가능 재고": 0, "수수료($)": 0.0, "기간": [None, None]})
        a["주문 수"].add(r["주문 ID"])
        for f in ("요청", "폐기됨", "처리 중", "취소"):
            a[f] += r[f]
        a["발송됨(청산·반송)"] += r["발송됨"]
        if str(r["재고 상태"]).strip().upper() == SELLABLE:
            a["그중 판매 가능 재고"] += r["폐기됨"] + r["발송됨"] + r["처리 중"]
        a["수수료($)"] += r["수수료"]
        d = r["_req"]
        if d:
            a["기간"][0] = d if not a["기간"][0] or d < a["기간"][0] else a["기간"][0]
            a["기간"][1] = d if not a["기간"][1] or d > a["기간"][1] else a["기간"][1]
    by_source = []
    for a in sorted(src_agg.values(), key=lambda x: (-(x["폐기됨"] + x["발송됨(청산·반송)"] + x["처리 중"]))):
        by_source.append({**{k: v for k, v in a.items() if k not in ("주문 수", "기간")}, "주문 수": len(a["주문 수"]),
                          "수수료($)": round(a["수수료($)"], 2),
                          "기간": f"{a['기간'][0]} ~ {a['기간'][1]}" if a["기간"][0] else ""})

    alerts = []
    if disp_sell30:
        alerts.append(("P1", "판매 가능 재고 폐기", f"최근 30일 판매 가능 상태 재고 {sum(r['폐기됨'] for r in disp_sell30):.0f}개 폐기 "
                       f"({', '.join(sorted({r['SKU'] for r in disp_sell30})[:5])})",
                       "자동 제거 설정 확인: 설정(⚙) → Fulfillment by Amazon → 자동 제거(Automated removals) 설정"))
    if disp30:
        alerts.append(("P2", "최근 30일 폐기", f"{sum(r['폐기됨'] for r in disp30):.0f}개 · {len({r['SKU'] for r in disp30})}개 SKU "
                       f"· 수수료 ${sum(r['수수료'] for r in disp30):,.2f}", "‘제거·폐기 주문’ 시트"))
    if in_proc:
        alerts.append(("P2", "진행 중인 제거·폐기 주문", f"{len({r['주문 ID'] for r in in_proc})}건({len(in_proc)}줄, "
                       f"{', '.join(sorted({r['구분'] for r in in_proc}))}) · 처리 중 {sum(r['처리 중'] for r in in_proc):.0f}개 "
                       f"({', '.join(sorted({r['SKU'] for r in in_proc})[:5])})",
                       "원하지 않으면 Seller Central → 재고 관리 → 제거 주문에서 취소(처리 전일 때만)"))
    auto_sell = [r for r in rem if r["자동 생성"].startswith("예") and r["구분"] == "폐기" and within(r["_upd"], 180)
                 and str(r["재고 상태"]).strip().upper() == SELLABLE and r["폐기됨"] > 0]
    if auto_sell:
        alerts.append(("P2", "판매 가능 재고가 자동 폐기됨(180일)",
                       f"{sum(r['폐기됨'] for r in auto_sell):.0f}개 · {', '.join(sorted({r['출처 설명'] for r in auto_sell}))} "
                       f"({', '.join(sorted({r['SKU'] for r in auto_sell})[:5])})",
                       "판매 중지(Stranded) 상품은 리스팅을 고치면 다시 팔 수 있습니다. 자동 폐기를 원하지 않으면 "
                       "설정(⚙) → Fulfillment by Amazon → 자동 제거 설정을 ‘반송’으로 바꾸거나 끄세요."))
    if auto90:
        alerts.append(("P2", "자동 생성 제거 주문(90일)", f"{len(auto90)}줄 · {', '.join(sorted({r['출처 설명'] + ' ' + r['구분'] for r in auto90}))}",
                       "자동 제거 설정 때문에 생긴 주문입니다. 설정을 유지할지 확인하세요."))
    if over365 or pend:
        alerts.append(("P2", "폐기·제거 대상일 수 있는 재고", f"365일 초과 {over365:.0f}개 · 제거 대기 {pend:.0f}개",
                       "자동 제거(폐기)를 켜 두었다면 이 재고가 대상일 수 있습니다. 남길 상품은 할인·아웃렛 딜로 먼저 정리하세요. ‘폐기 예정 가능’ 시트"))
    if donate90:
        alerts.append(("P3", "반품 즉시 기부", f"최근 90일 {sum(r['수량'] for r in donate90):.0f}개", "반품이 재고로 안 돌아오고 기부됨 — ‘반품 상세’"))
    neg_rcpt = -t90.get("입고 수량 정정(−)", 0)
    if neg_rcpt > 0:
        alerts.append(("P3", "입고 수량 정정(−)", f"최근 90일 {neg_rcpt:.0f}개", "입고 후 줄어든 수량 — 입고 배송 수량 차이를 확인"))
    to_un = t90.get("판매 불가로 바뀜", 0)
    if to_un > 0:
        alerts.append(("P3", "판매 불가로 바뀜", f"최근 90일 {to_un:.0f}개", "창고 파손·불량 판정 — 보상 여부는 ‘재무·보상 점검’"))

    kpis = {"고객 출고(90일)": -round(t90.get("고객 출고(판매)", 0)),
            "2차 판매(90일)": -round(t90.get("2차 판매(Grade and Resell)", 0)),
            "반품 입고(90일)": round(t90.get("반품 입고 · 판매 가능", 0) + t90.get("반품 입고 · 판매 불가", 0)),
            "제거·폐기 출고(90일)": -round(t90.get("제거·폐기 출고", 0)),
            "폐기 완료(30일, 제거 주문)": sum(r["폐기됨"] for r in disp30),
            "분실·파손(90일)": -round(t90.get("분실(창고)", 0) + t90.get("파손(창고)", 0) + t90.get("파손·기타(G)", 0)),
            "365일 초과 재고": over365, "제거 대기": pend,
            "재고 원장 기간": f"{first} ~" if first else "자료 없음"}

    # 월별
    months = sorted(by_month)
    month_rows = []
    for m in months:
        row = {"월": m}
        for cat, _ in CATS:
            v = round(by_month[m].get(cat, 0))
            if v:
                row[cat] = v
        month_rows.append(row)
    cols = ["월"] + [c for c, _ in CATS if any(c in r for r in month_rows)]
    month_rows = [{k: r.get(k, "") for k in cols} for r in month_rows]

    # SKU별(90일): 고객 출고 말고 다른 흐름이 있는 SKU만
    sku_cols = [c for c, _ in CATS if c not in ("입고", "창고 간 이동(순)")]
    sku_rows = []
    for s in by_sku.values():
        other = sum(abs(s.get(c, 0)) for c in sku_cols if c != "고객 출고(판매)")
        if not other:
            continue
        row = {"SKU": s["SKU"], "ASIN": s["ASIN"], "상품명": s["상품명"], "정상 외 합계(수량)": other}
        for c in sku_cols:
            if s.get(c):
                row[c] = round(s[c])
        sku_rows.append(row)
    sku_rows.sort(key=lambda r: -r["정상 외 합계(수량)"])
    scols = ["SKU", "ASIN", "상품명", "정상 외 합계(수량)"] + [c for c in sku_cols if any(c in r for r in sku_rows)]
    sku_rows = [{k: r.get(k, "") for k in scols} for r in sku_rows]

    strip = lambda rows: [{k: v for k, v in r.items() if not k.startswith("_")} for r in rows]
    return {"kpis": kpis, "alerts": alerts, "summary": summary, "by_source": by_source, "months": month_rows, "skus": sku_rows,
            "detail": detail, "removals": strip(rem), "rship": rship, "returns": strip(ret), "gr": gr,
            "replacements": rep, "reimb": reimb, "risk": risk}


def write(out: Path, res: Dict, src: Dict, today: date) -> None:
    import inventory as inv
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    F = inv.FONT
    wb = Workbook()
    ws = wb.active
    ws.title = "요약"
    ws.cell(1, 1, f"재고 흐름 점검 · {today}").font = Font(name=F, size=15, bold=True, color="1F3864")
    ws.cell(2, 1, "정상 고객 판매 말고 FBA 재고가 나가고 들어온 모든 경로입니다(수량: + 재고 늘어남, − 줄어듦). 조회만 합니다.").font = Font(name=F, color="6B6B6B")
    r = 4
    ws.cell(r, 1, "조치·확인").font = Font(name=F, size=12, bold=True, color="1F3864")
    fills = {"P1": PatternFill("solid", fgColor="FFE8CC"), "P2": PatternFill("solid", fgColor="FFF6D6")}
    for a in res["alerts"]:
        r += 1
        for i, v in enumerate(a, 1):
            c = ws.cell(r, i, v)
            c.font = Font(name=F)
            if a[0] in fills:
                c.fill = fills[a[0]]
    if not res["alerts"]:
        r += 1
        ws.cell(r, 1, "특별히 확인할 것이 없습니다.").font = Font(name=F)
    r += 2
    ws.cell(r, 1, "흐름 요약").font = Font(name=F, size=12, bold=True, color="1F3864")
    heads = ["구분", "최근 30일", "최근 90일", "18개월", "설명"]
    r += 1
    for i, h in enumerate(heads, 1):
        c = ws.cell(r, i, h)
        c.font = Font(name=F, bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for row in res["summary"]:
        r += 1
        for i, h in enumerate(heads, 1):
            ws.cell(r, i, row.get(h, "")).font = Font(name=F, bold=(h == "구분" and row["구분"] == "고객 출고(판매)"))
    if res.get("by_source"):
        r += 2
        ws.cell(r, 1, "제거·폐기 주문 출처별(받은 기간 전체)").font = Font(name=F, size=12, bold=True, color="1F3864")
        hs = list(res["by_source"][0].keys())
        r += 1
        for i, h in enumerate(hs, 1):
            c = ws.cell(r, i, h)
            c.font = Font(name=F, bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
        for row in res["by_source"]:
            r += 1
            for i, h in enumerate(hs, 1):
                ws.cell(r, i, row.get(h, "")).font = Font(name=F)
    r += 2
    ws.cell(r, 1, "주요 숫자").font = Font(name=F, size=12, bold=True, color="1F3864")
    for k, v in res["kpis"].items():
        r += 1
        ws.cell(r, 1, k).font = Font(name=F, bold=True)
        ws.cell(r, 2, v).font = Font(name=F)
    r += 2
    ws.cell(r, 1, "데이터 출처").font = Font(name=F, size=12, bold=True, color="1F3864")
    for k, v in src.items():
        r += 1
        ws.cell(r, 1, k).font = Font(name=F)
        ws.cell(r, 2, v).font = Font(name=F, color="6B6B6B")
    for col, w in zip("ABCDE", (30, 22, 60, 60, 70)):
        ws.column_dimensions[col].width = w

    def sheet(name, rows, empty, widths=None):
        s = wb.create_sheet(name)
        if rows:
            inv.write_table_sheet(s, list(rows[0].keys()), rows, widths or {})
        else:
            s.append([empty])
            s.column_dimensions["A"].width = 100
    sheet("월별 추이", res["months"], "재고 원장 자료가 없습니다.")
    sheet("SKU별(90일)", res["skus"], "최근 90일 정상 판매 외 흐름이 있는 SKU가 없습니다.", {"상품명": 36})
    sheet("제거·폐기 주문", res["removals"], "제거 주문이 없습니다(또는 보고서를 받지 못함 — 요약의 데이터 출처 확인).")
    sheet("제거 배송", res["rship"], "제거 배송 기록이 없습니다.")
    sheet("폐기 예정 가능", res["risk"], "365일 초과·제거 대기·판매 불가 재고가 없습니다.", {"상품명": 36})
    sheet("반품 상세", res["returns"], "반품 기록이 없습니다.", {"상품명": 36, "고객 의견": 50})
    sheet("2차 판매(G&R)", res["gr"], "Grade and Resell 기록이 없습니다.", {"Grade and Resell SKU": 44})
    sheet("창고 조정·기타 상세(90일)", res["detail"], "최근 90일 정상 판매·입고 외 기록이 없습니다.", {"상품명": 36})
    sheet("교체 발송", res["replacements"], "교체 발송 기록이 없습니다.")
    sheet("보상(90일)", res["reimb"], "최근 90일 보상 기록이 없습니다.")
    g = wb.create_sheet("설명")
    for line in [f"{c}: {w}" for c, w in CATS] + [
        "",
        "자동 제거(폐기) 설정은 API로 읽을 수 없습니다. Seller Central → 설정(⚙) → Fulfillment by Amazon → "
        "‘Automated long-term storage removals’ · ‘Automated unfulfillable removals’에서 확인하세요.",
        "제거 주문 출처(order-source): Seller-initiated Manual Removal = 직접 요청 · Automated Stranded Removal System = 판매 중지 재고 자동 제거 · "
        "Seller-configured Automated Unfulfillable Removal System = 내가 설정한 판매 불가 재고 자동 제거 · "
        "Amazon-initiated Automated Aged fulfillable Removal System = Amazon의 장기 재고 자동 제거. ‘제거·폐기 주문’ 시트의 ‘출처 설명’ 열.",
        "재고 원장의 제거(VendorReturns)에는 폐기인지 반송인지 표시가 없어, 구분은 제거 주문 보고서로 합니다.",
        "2차 판매(Grade and Resell): 반품 상품이 amzn.gr. 로 시작하는 SKU로 옮겨진 뒤(조정 3·4) 중고로 팔린 기록입니다.",
        "분실·파손 보상 신청은 ‘재무·보상 점검’에서 합니다.",
        "Seller Central에서 확인: 공급망(Supply chain) → 보고서 → FBA 재고 보고서 → Inventory Ledger · Removal Order Detail · "
        "Removal Shipment Detail · Customer Returns · Replacements · Reimbursements",
    ]:
        g.append([line])
    g.column_dimensions["A"].width = 150
    wb.save(out)


def run_weekly(open_report: bool = False) -> Optional[Path]:
    """매일 자동 실행용: 월요일이거나 마지막 점검이 7일 넘었을 때만(재무·보상 점검과 같은 날 → 보고서 재사용)."""
    files = sorted(OUT_DIR.glob("inv_flow_*.xlsx")) if OUT_DIR.exists() else []
    last = _d(files[-1].stem.replace("inv_flow_", "")) if files else None
    if last and date.today().weekday() != 0 and (date.today() - last).days < 7:
        print(f"   재고 흐름 점검은 주 1회(월요일) — 마지막 점검 {last}. 이번에는 건너뜁니다.")
        return None
    return run(open_report)


def status_text() -> str:
    files = sorted(OUT_DIR.glob("inv_flow_*.xlsx")) if OUT_DIR.exists() else []
    return f"마지막 점검: {files[-1].stem.replace('inv_flow_', '')}" if files else "아직 실행하지 않음"
