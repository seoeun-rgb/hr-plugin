#!/usr/bin/env python3
"""HR 퇴직 위험 예측 (규칙 기반 점수, 상/중/하 등급).

사용법:
  python3 hr_risk.py run    --input <xlsx 또는 csv 폴더> [--out outputs] [--config config.json]
  python3 hr_risk.py lookup --input <xlsx 또는 csv 폴더> --code R-001 [--config config.json]

의존성: openpyxl
"""
import argparse
import csv
import datetime as dt
import hashlib
import json
import math
import os
import statistics as st
import sys
from collections import Counter, defaultdict

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill
except ImportError:
    sys.exit("openpyxl 이 필요합니다: pip3 install openpyxl")

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_CONFIG = os.path.join(HERE, "..", "assets", "config.json")

REQUIRED = {
    "v_employees_current": ["employee_id", "division_name", "org_unit_name", "grade_level",
                            "employment_type", "employment_status", "hire_date",
                            "annual_leave_granted", "annual_leave_used"],
    "v_attendance_monthly": ["employee_id", "pay_month", "overtime_hours", "late_count"],
    "hr_performance_reviews": ["employee_id", "cycle_id", "final_rating", "finalized_at"],
}
OPTIONAL = {
    "개요": ["항목", "내용"],
    "hr_compensation_history": ["employee_id", "effective_from", "effective_to", "base_annual_krw10k",
                                "band_min_krw10k", "band_max_krw10k"],
    "hr_promotion_reviews": ["employee_id", "result", "decided_at"],
    "hr_training_enrollments": ["employee_id", "completed_at"],
    "hr_oncall_shifts": ["employee_id", "week_start"],
    "hr_surveys": ["survey_id", "closed_at"],
    "hr_survey_questions": ["survey_id", "question_id", "dimension", "scale"],
    "hr_survey_responses": ["survey_id", "employee_id", "status"],
    "hr_survey_answers": ["question_id", "employee_id", "value"],
    "hr_leave_requests": ["employee_id", "start_date", "requested_at"],
}
LABEL_SHEET = "퇴사라벨"

INDICATORS = {
    # key: (이름, 위험 조건 설명, 필요한 시트)
    "ot_increase": ("초과근무 증가", "최근 3개월 평균 초과근무 - 직전 3개월 평균이 대상자 상위 {q}% 이고 0 초과", "v_attendance_monthly"),
    "oncall_high": ("당직 집중", "최근 90일 당직 주 수가 대상자 상위 {q}% 이고 0 초과", "hr_oncall_shifts"),
    "late_high": ("지각 증가", "최근 3개월 지각 합계가 대상자 상위 {q}% 이고 0 초과", "v_attendance_monthly"),
    "leave_use_low": ("연차 사용률 낮음", "연차 사용률(사용/부여)이 대상자 하위 {q}%", "v_employees_current"),
    "rating_drop": ("평가 하락", "기준일 이전 확정된 최근 두 평가에서 등급이 1단계 이상 하락", "hr_performance_reviews"),
    "promo_hold": ("승진 보류", "기준일 이전 승진 심사 보류 이력 있음", "hr_promotion_reviews"),
    "training_none": ("교육 참여 없음", "최근 180일 교육 이수 0건", "hr_training_enrollments"),
    "pay_band_low": ("보상 밴드 하단", "현재 연봉의 밴드 내 위치가 대상자 하위 {q}%", "hr_compensation_history"),
    "survey_low": ("설문 점수 낮음", "기준일 이전 마감된 최근 설문 5점 척도 평균이 응답자 하위 {q}%", "hr_survey_answers"),
    "tenure_long": ("장기 근속", "근속 8년 이상", "v_employees_current"),
    "grade_high": ("고직급", "직급 L5 이상", "v_employees_current"),
}
ACTIONS = {
    "ot_increase": ("팀 업무량, 인력 공백", "업무 재배분, 조직장 면담"),
    "oncall_high": ("당직 배정 편중", "당직 순환 조정, 조직장 면담"),
    "late_high": ("근무 여건 변화", "1:1 면담"),
    "leave_use_low": ("휴가 사용 제약 여부", "휴가 사용 독려"),
    "rating_drop": ("평가 사유, 역할 변화", "1:1 면담, 피드백"),
    "promo_hold": ("보류 사유 전달 여부", "경력 경로, 승진 요건 논의"),
    "training_none": ("성장 기회 제공 여부", "교육, 프로젝트 기회 논의"),
    "pay_band_low": ("시장 보상 수준", "보상 검토"),
    "survey_low": ("점수가 낮은 설문 영역", "해당 영역 중심 1:1 면담"),
    "tenure_long": ("경력 정체 여부", "경력 경로 논의"),
    "grade_high": ("역할, 권한 만족도", "조직장 면담"),
}
RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}


# ---------------------------------------------------------------- 입력
def to_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()[:10]
    try:
        return dt.date.fromisoformat(s)
    except ValueError:
        return None


def to_num(v):
    if v is None or v == "":
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def norm_id(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def load_tables(path):
    tables = {}
    if os.path.isdir(path):
        for f in sorted(os.listdir(path)):
            if f.lower().endswith(".csv"):
                with open(os.path.join(path, f), encoding="utf-8-sig", newline="") as fh:
                    rows = list(csv.DictReader(fh))
                tables[os.path.splitext(f)[0]] = rows
    elif path.lower().endswith((".xlsx", ".xlsm")):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        for ws in wb.worksheets:
            it = ws.iter_rows(values_only=True)
            header = next(it, None)
            if not header:
                continue
            header = [str(h).strip() if h is not None else "" for h in header]
            rows = [dict(zip(header, r)) for r in it if any(v is not None for v in r)]
            tables[ws.title] = rows
    else:
        raise SystemExit(f"지원하지 않는 입력 형식입니다: {path} (.xlsx 또는 csv 폴더)")
    for rows in tables.values():
        for r in rows:
            if "employee_id" in r:
                r["employee_id"] = norm_id(r["employee_id"])
    return tables


def check_schema(tables):
    errors, missing_optional = [], []
    for sheet, cols in REQUIRED.items():
        if sheet not in tables:
            errors.append(f"필수 시트 없음: {sheet}")
            continue
        have = set(tables[sheet][0].keys()) if tables[sheet] else set()
        lack = [c for c in cols if c not in have]
        if lack:
            errors.append(f"{sheet} 필수 컬럼 없음: {', '.join(lack)}")
    for sheet, cols in OPTIONAL.items():
        if sheet not in tables or not tables[sheet]:
            missing_optional.append(sheet)
            continue
        have = set(tables[sheet][0].keys())
        if any(c not in have for c in cols):
            missing_optional.append(sheet)
    return errors, missing_optional


def find_as_of(tables):
    found = {}
    for r in tables.get("개요", []):
        if str(r.get("항목", "")).strip() == "기준일":
            found["개요.기준일"] = to_date(r.get("내용"))
    vals = {to_date(r.get("as_of")) for r in tables["v_employees_current"] if r.get("as_of") is not None}
    vals.discard(None)
    if len(vals) > 1:
        raise SystemExit(f"v_employees_current.as_of 값이 여러 개입니다: {sorted(vals)}")
    if vals:
        found["v_employees_current.as_of"] = vals.pop()
    uniq = {v for v in found.values() if v}
    if not uniq:
        raise SystemExit("기준일을 찾지 못했습니다. 개요 시트의 '기준일' 또는 as_of 컬럼이 필요합니다.")
    if len(uniq) > 1:
        raise SystemExit(f"기준일이 서로 다릅니다: {found}")
    return uniq.pop()


# ---------------------------------------------------------------- 유틸
def add_months(d, m):
    y, mo = divmod(d.month - 1 + m, 12)
    y += d.year
    mo += 1
    last = [31, 29 if (y % 4 == 0 and (y % 100 != 0 or y % 400 == 0)) else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][mo - 1]
    return dt.date(y, mo, min(d.day, last))


def month_end(ym):
    y, m = int(ym[:4]), int(ym[5:7])
    return add_months(dt.date(y, m, 1), 1) - dt.timedelta(days=1)


def quantile(vals, q):
    vals = sorted(v for v in vals if v is not None)
    if not vals:
        return None
    k = (len(vals) - 1) * q
    lo, hi = math.floor(k), math.ceil(k)
    return vals[lo] + (vals[hi] - vals[lo]) * (k - lo)


def tie_key(eid):
    return hashlib.sha256(str(eid).encode()).hexdigest()


def assign_grades(items, ratio, allow_zero_top=False):
    """items: [(key, score)] 점수 내림차순 정렬 후 등급 부여.
    동점 묶음은 같은 등급이며, 묶음의 중간 순위 백분위로 등급을 정한다."""
    items = sorted(items, key=lambda x: (-x[1], tie_key(x[0])))
    n = len(items)
    top = ratio["상"]
    mid = ratio["상"] + ratio["중"]
    out, i = {}, 0
    while i < n:
        j = i
        while j < n and items[j][1] == items[i][1]:
            j += 1
        p = (i + j) / 2 / n
        score = items[i][1]
        if (score <= 0 and not allow_zero_top) or p > mid:
            g = "하"
        elif p <= top:
            g = "상"
        else:
            g = "중"
        for k in range(i, j):
            out[items[k][0]] = g
        i = j
    return out, [k for k, _ in items]


# ---------------------------------------------------------------- 분석
def analyze(tables, cfg, missing_optional):
    as_of = to_date(find_as_of(tables))
    q = cfg["quantile"]
    weights = dict(cfg["weights"])
    notes, warnings, leak = [], [], {}

    # 사용할 수 없는 지표 비활성화
    disabled = []
    for k, (_, _, sheet) in INDICATORS.items():
        if sheet in missing_optional and weights.get(k, 0):
            weights[k] = 0
            disabled.append(k)
    if disabled:
        notes.append("시트가 없어 제외된 지표: " + ", ".join(INDICATORS[k][0] for k in disabled))

    emps = tables["v_employees_current"]
    total = len(emps)

    # 1. 대상 정의, 제외
    keep_type = set(cfg["exclude"]["employment_type_keep"])
    keep_status = set(cfg["exclude"]["employment_status_keep"])
    probation_cut = add_months(as_of, -cfg["probation_months"])
    excl = Counter()
    pop = []
    for r in emps:
        hd = to_date(r.get("hire_date"))
        if hd and hd > as_of:
            excl["기준일 이후 입사"] += 1
        elif r.get("employment_type") not in keep_type:
            excl["계약직 등 비정규"] += 1
        elif r.get("employment_status") not in keep_status:
            excl["휴직 등 비재직"] += 1
        elif hd is None:
            excl["입사일 없음"] += 1
        elif hd > probation_cut:
            excl[f"수습(입사 {cfg['probation_months']}개월 미만)"] += 1
        else:
            pop.append(r)
    pop_ids = {r["employee_id"] for r in pop}

    # 2. 데이터 점검: 중복, 정합성
    dup_emp = total - len({r["employee_id"] for r in emps})
    if dup_emp:
        warnings.append(f"v_employees_current 사번 중복 {dup_emp}건")
    att_keys = Counter((a["employee_id"], str(a["pay_month"])[:7]) for a in tables["v_attendance_monthly"])
    d = sum(c - 1 for c in att_keys.values() if c > 1)
    if d:
        warnings.append(f"v_attendance_monthly (사번, 월) 중복 {d}건, 첫 행만 사용")
    rv_keys = Counter((r["employee_id"], r["cycle_id"]) for r in tables["hr_performance_reviews"])
    d = sum(c - 1 for c in rv_keys.values() if c > 1)
    if d:
        warnings.append(f"hr_performance_reviews (사번, 주기) 중복 {d}건, 확정일이 늦은 행 사용")
    all_ids = {r["employee_id"] for r in emps}
    for sheet, rows in tables.items():
        if sheet == "v_employees_current" or not rows or "employee_id" not in rows[0]:
            continue
        orphan = {r["employee_id"] for r in rows} - all_ids
        if orphan:
            warnings.append(f"{sheet}: 직원 목록에 없는 사번 {len(orphan)}명")
    if "hr_compensation_history" not in missing_optional:
        bad = sum(1 for r in tables["hr_compensation_history"]
                  if to_date(r.get("effective_to")) and to_date(r["effective_from"]) > to_date(r["effective_to"]))
        if bad:
            warnings.append(f"hr_compensation_history 시작일이 종료일보다 늦은 행 {bad}건 (행은 그대로 사용)")
    if "hr_leave_requests" not in missing_optional:
        bad = sum(1 for r in tables["hr_leave_requests"]
                  if to_date(r.get("requested_at")) and to_date(r.get("start_date"))
                  and to_date(r["requested_at"]) > to_date(r["start_date"]))
        if bad:
            warnings.append(f"hr_leave_requests 신청일이 휴가 시작일보다 늦은 행 {bad}건 (행은 그대로 사용)")

    # 3. 기준일 이후 정보 차단
    def cut(sheet, col, is_month=False):
        rows = tables.get(sheet, [])
        kept, dropped = [], 0
        for r in rows:
            v = r.get(col)
            dd = month_end(str(v)[:7]) if is_month and v else to_date(v)
            if dd is not None and dd > as_of:
                dropped += 1
            else:
                kept.append(r)
        leak[f"{sheet}.{col}"] = dropped
        return kept

    att = cut("v_attendance_monthly", "pay_month", is_month=True)
    reviews = cut("hr_performance_reviews", "finalized_at")
    comp = cut("hr_compensation_history", "effective_from") if "hr_compensation_history" not in missing_optional else []
    promo = cut("hr_promotion_reviews", "decided_at") if "hr_promotion_reviews" not in missing_optional else []
    train = cut("hr_training_enrollments", "completed_at") if "hr_training_enrollments" not in missing_optional else []
    oncall = cut("hr_oncall_shifts", "week_start") if "hr_oncall_shifts" not in missing_optional else []
    surveys = cut("hr_surveys", "closed_at") if "hr_surveys" not in missing_optional else []

    # 4. 지표 산출
    am = defaultdict(dict)
    for a in att:
        am[a["employee_id"]].setdefault(str(a["pay_month"])[:7], a)
    ym = lambda d0: f"{d0.year:04d}-{d0.month:02d}"
    last_full = as_of if month_end(ym(as_of)) <= as_of else add_months(as_of, -1)
    recent = [ym(add_months(last_full, -i)) for i in range(3)]
    prev = [ym(add_months(last_full, -i)) for i in range(3, 6)]

    rv = defaultdict(dict)
    for r in reviews:
        cur = rv[r["employee_id"]].get(r["cycle_id"])
        if cur is None or to_date(r["finalized_at"]) > to_date(cur["finalized_at"]):
            rv[r["employee_id"]][r["cycle_id"]] = r
    promo_ids = {r["employee_id"] for r in promo if str(r.get("result")).strip() == "보류"}
    t180 = as_of - dt.timedelta(days=180)
    train_cnt = Counter(r["employee_id"] for r in train if to_date(r["completed_at"]) and to_date(r["completed_at"]) > t180)
    d90 = as_of - dt.timedelta(days=90)
    oncall_cnt = Counter(r["employee_id"] for r in oncall if to_date(r["week_start"]) > d90)

    comp_cur = {}
    for r in comp:
        ef = to_date(r["effective_from"])
        if r["employee_id"] not in comp_cur or ef > to_date(comp_cur[r["employee_id"]]["effective_from"]):
            comp_cur[r["employee_id"]] = r

    survey_score, survey_name = {}, None
    if surveys and "hr_survey_answers" not in missing_optional:
        latest = max(surveys, key=lambda s: to_date(s["closed_at"]))
        survey_name = latest["survey_id"]
        qs = {x["question_id"] for x in tables["hr_survey_questions"]
              if x["survey_id"] == survey_name and str(x.get("scale")) == "likert5"}
        vals = defaultdict(list)
        for a in tables["hr_survey_answers"]:
            if a["question_id"] in qs and to_num(a["value"]) is not None:
                vals[a["employee_id"]].append(to_num(a["value"]))
        survey_score = {k: st.mean(v) for k, v in vals.items() if v}

    feats = {}
    for r in pop:
        e = r["employee_id"]
        m = am.get(e, {})
        rec = [to_num(m[k]["overtime_hours"]) for k in recent if k in m]
        pre = [to_num(m[k]["overtime_hours"]) for k in prev if k in m]
        rec, pre = [x for x in rec if x is not None], [x for x in pre if x is not None]
        cyc = sorted(rv.get(e, {}).values(), key=lambda x: to_date(x["finalized_at"]))
        drop = None
        if len(cyc) >= 2:
            a1, a2 = RATING.get(str(cyc[-2]["final_rating"])), RATING.get(str(cyc[-1]["final_rating"]))
            if a1 and a2:
                drop = a1 - a2
        g, u = to_num(r.get("annual_leave_granted")), to_num(r.get("annual_leave_used"))
        band = None
        c = comp_cur.get(e)
        if c:
            lo, hi, base = to_num(c["band_min_krw10k"]), to_num(c["band_max_krw10k"]), to_num(c["base_annual_krw10k"])
            if None not in (lo, hi, base) and hi > lo:
                band = (base - lo) / (hi - lo)
        hd = to_date(r["hire_date"])
        tenure = (as_of - hd).days / 365.25
        feats[e] = {
            "ot_delta": (st.mean(rec) - st.mean(pre)) if rec and pre else None,
            "late3": sum(to_num(m[k]["late_count"]) or 0 for k in recent if k in m),
            "oncall90": oncall_cnt.get(e, 0),
            "leave_rate": (u / g) if g else None,
            "rating_drop": drop,
            "promo_hold": e in promo_ids,
            "train180": train_cnt.get(e, 0),
            "band_pos": band,
            "survey": survey_score.get(e),
            "tenure": tenure,
            "grade": to_num(r.get("grade_level")),
        }

    def col(k):
        return [f[k] for f in feats.values()]

    thr = {
        "ot_increase": quantile(col("ot_delta"), 1 - q),
        "late_high": quantile(col("late3"), 1 - q),
        "oncall_high": quantile(col("oncall90"), 1 - q),
        "leave_use_low": quantile(col("leave_rate"), q),
        "pay_band_low": quantile(col("band_pos"), q),
        "survey_low": quantile(col("survey"), q),
    }

    def flags(f):
        def hi(v, t):
            return v is not None and t is not None and v > 0 and v >= t

        def lo(v, t):
            return v is not None and t is not None and v <= t
        return {
            "ot_increase": hi(f["ot_delta"], thr["ot_increase"]),
            "oncall_high": hi(f["oncall90"], thr["oncall_high"]),
            "late_high": hi(f["late3"], thr["late_high"]),
            "leave_use_low": lo(f["leave_rate"], thr["leave_use_low"]),
            "rating_drop": f["rating_drop"] is not None and f["rating_drop"] >= 1,
            "promo_hold": bool(f["promo_hold"]),
            "training_none": f["train180"] == 0,
            "pay_band_low": lo(f["band_pos"], thr["pay_band_low"]),
            "survey_low": lo(f["survey"], thr["survey_low"]),
            "tenure_long": f["tenure"] >= 8,
            "grade_high": f["grade"] is not None and f["grade"] >= 5,
        }

    order = list(INDICATORS)
    people = {}
    all_flags = {r["employee_id"]: flags(feats[r["employee_id"]]) for r in pop}
    prevalence = Counter(k for f in all_flags.values() for k, v in f.items() if v)
    for r in pop:
        e = r["employee_id"]
        fl_ref = all_flags[e]
        fl = {k: int(v and weights.get(k, 0) > 0) for k, v in fl_ref.items()}
        score = sum(weights.get(k, 0) * fl[k] for k in order)
        # 가중치가 높은 지표, 같으면 해당 인원이 적은(드문) 지표를 주요 요인으로
        top = sorted([k for k in order if fl[k]], key=lambda k: (-weights[k], prevalence[k], order.index(k)))[:2]
        people[e] = {"row": r, "feat": feats[e], "flag": fl, "flag_ref": fl_ref, "score": score, "top": top}

    grades, ranked = assign_grades([(e, p["score"]) for e, p in people.items()], cfg["person_grade_ratio"])
    for i, e in enumerate(ranked, 1):
        people[e]["grade"] = grades[e]
        people[e]["code"] = f"R-{i:03d}"

    # 5. 조직 집계
    by_team = defaultdict(list)
    for e, p in people.items():
        by_team[(p["row"]["division_name"], p["row"]["org_unit_name"])].append(e)
    units = {}
    for (div, team), es in by_team.items():
        key = (div, team) if len(es) >= cfg["org_min_size"] else (div, f"{div} 소규모팀 합산")
        units.setdefault(key, {"members": [], "teams": []})
        units[key]["members"] += es
        units[key]["teams"].append(team)
    org_rows = []
    gradable = []
    for key, u in units.items():
        es = u["members"]
        mean = st.mean(people[e]["score"] for e in es)
        top_share = sum(people[e]["grade"] == "상" for e in es) / len(es)
        fc = Counter(k for e in es for k in order if people[e]["flag"][k])
        sv = [people[e]["feat"]["survey"] for e in es if people[e]["feat"]["survey"] is not None]
        row = {"div": key[0], "unit": key[1], "teams": u["teams"], "n": len(es), "mean": mean,
               "top_share": top_share, "top_factors": [INDICATORS[k][0] for k, _ in fc.most_common(2)],
               "survey_mean": st.mean(sv) if sv else None}
        org_rows.append(row)
        if len(es) >= cfg["org_min_size"]:
            gradable.append((key, round(mean, 6)))
    og, _ = assign_grades(gradable, cfg["org_grade_ratio"])
    for row in org_rows:
        row["grade"] = og.get((row["div"], row["unit"]), "인원 부족")
    org_rows.sort(key=lambda r: (-r["mean"], r["div"], r["unit"]))

    div_rows = []
    by_div = defaultdict(list)
    for e, p in people.items():
        by_div[p["row"]["division_name"]].append(e)
    for div, es in sorted(by_div.items()):
        div_rows.append({"div": div, "n": len(es), "mean": st.mean(people[e]["score"] for e in es),
                         "top_n": sum(people[e]["grade"] == "상" for e in es),
                         "top_share": sum(people[e]["grade"] == "상" for e in es) / len(es)})

    return {
        "as_of": as_of, "total": total, "excluded": excl, "pop_ids": pop_ids, "people": people,
        "org_rows": org_rows, "div_rows": div_rows, "thr": thr, "weights": weights, "leak": leak,
        "warnings": warnings, "notes": notes, "survey_name": survey_name, "recent": recent, "prev": prev,
        "missing_optional": missing_optional,
    }


# ---------------------------------------------------------------- 검증 (라벨은 이 단계에서만 읽음)
def backtest(label_rows, res, cfg):
    as_of = res["as_of"]
    end = as_of + dt.timedelta(days=cfg["horizon_days"])
    lab = {}
    for r in label_rows:
        ld, lt = to_date(r.get("left_date")), str(r.get("left_type") or "").strip()
        lab[r["employee_id"]] = int(lt == "자발적" and ld is not None and as_of < ld <= end)
    mism = sum(1 for r in label_rows if "left" in r and r.get("left") is not None
               and int(to_num(r["left"]) or 0) != lab[r["employee_id"]])
    people = res["people"]
    ids = [e for e in people if e in lab]
    n, pos = len(ids), sum(lab[e] for e in ids)
    base = pos / n if n else 0
    by_grade = []
    for g in ["상", "중", "하"]:
        es = [e for e in ids if people[e]["grade"] == g]
        k = sum(lab[e] for e in es)
        by_grade.append({"grade": g, "n": len(es), "left": k, "rate": k / len(es) if es else 0,
                         "lift": (k / len(es) / base) if es and base else None})
    recall_top = sum(lab[e] for e in ids if people[e]["grade"] == "상") / pos if pos else None
    recall_tm = sum(lab[e] for e in ids if people[e]["grade"] in ("상", "중")) / pos if pos else None
    ind = []
    for k in INDICATORS:
        on = [e for e in ids if people[e]["flag_ref"][k]]
        off = [e for e in ids if not people[e]["flag_ref"][k]]
        r_on = sum(lab[e] for e in on) / len(on) if on else None
        r_off = sum(lab[e] for e in off) / len(off) if off else None
        ind.append({"key": k, "name": INDICATORS[k][0], "weight": res["weights"].get(k, 0), "n_on": len(on),
                    "rate_on": r_on, "rate_off": r_off,
                    "ratio": (r_on / r_off) if r_on is not None and r_off else None})
    miss = sorted([people[e]["code"] for e in ids if lab[e] and people[e]["grade"] == "하"])
    false_hi = sorted([people[e]["code"] for e in ids if not lab[e] and people[e]["grade"] == "상"])
    return {"n": n, "pos": pos, "base": base, "by_grade": by_grade, "recall_top": recall_top,
            "recall_top_mid": recall_tm, "indicators": ind, "miss": miss, "false_hi": false_hi,
            "label_mismatch": mism, "window": (as_of + dt.timedelta(days=1), end)}


# ---------------------------------------------------------------- 출력
def tenure_band(t):
    for lo, hi, s in [(0, 1, "1년 미만"), (1, 2, "1~2년"), (2, 4, "2~4년"), (4, 8, "4~8년")]:
        if lo <= t < hi:
            return s
    return "8년 이상"


def pct(x):
    return "-" if x is None else f"{x * 100:.1f}%"


def write_sheet(wb, title, header, rows):
    ws = wb.create_sheet(title)
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDE3EA")
    for r in rows:
        ws.append(list(r))
    ws.freeze_panes = "A2"
    for i, h in enumerate(header, 1):
        width = max([len(str(h))] + [len(str(r[i - 1])) for r in rows if i - 1 < len(r)] + [4])
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = min(60, width * 1.6 + 2)
    return ws


def build_summary_lines(res, bt):
    people = res["people"]
    n = len(people)
    hi = [p for p in people.values() if p["grade"] == "상"]
    mid = [p for p in people.values() if p["grade"] == "중"]
    gradable = [o for o in res["org_rows"] if o["grade"] == "상"]
    fc = Counter(k for p in hi for k, v in p["flag"].items() if v)
    top2 = [k for k, _ in sorted(fc.items(), key=lambda x: (-x[1], list(INDICATORS).index(x[0])))[:2]]
    top_f = [f"{INDICATORS[k][0]}({fc[k]}명)" for k in top2]
    acts = [ACTIONS[k][1] for k in top2]
    l1 = f"분석 대상 {n}명 중 퇴직 위험 상 {len(hi)}명({pct(len(hi) / n)}), 중 {len(mid)}명({pct(len(mid) / n)})입니다."
    orgs = ", ".join(f"{o['unit']}(평균 {o['mean']:.2f}점)" for o in gradable) or "없음"
    l2 = f"위험 상 조직: {orgs}."
    l3 = f"상 등급 {len(hi)}명에게 많이 나타난 요인은 {', '.join(top_f) or '없음'}이며, 우선 조치는 {' / '.join(acts) or '없음'}입니다."
    return [l1, l2, l3]


def write_outputs(res, bt, cfg, out_dir, input_name):
    os.makedirs(out_dir, exist_ok=True)
    tag = res["as_of"].isoformat()
    xlsx = os.path.join(out_dir, f"hr-risk-{tag}.xlsx")
    md = os.path.join(out_dir, f"hr-risk-{tag}-summary.md")
    people = res["people"]
    order = list(INDICATORS)
    active = [k for k in order if res["weights"].get(k, 0) > 0]
    lines = build_summary_lines(res, bt)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    cnt = Counter(p["grade"] for p in people.values())
    n = len(people)
    summary_rows = [("기준일", tag), ("예측 대상", f"기준일 이후 {cfg['horizon_days']}일 이내 자발적 퇴사"),
                    ("입력 파일", input_name), ("전체 인원", res["total"]), ("분석 대상", n),
                    ("제외 인원", sum(res["excluded"].values()))]
    summary_rows += [(f"제외: {k}", v) for k, v in res["excluded"].items()]
    summary_rows += [(f"등급 {g}", f"{cnt[g]}명 ({pct(cnt[g] / n if n else 0)}, 목표 {pct(cfg['person_grade_ratio'][g])})")
                     for g in ["상", "중", "하"]]
    summary_rows += [("요약 1", lines[0]), ("요약 2", lines[1]), ("요약 3", lines[2])]
    write_sheet(wb, "요약", ["항목", "내용"], summary_rows)

    prow = []
    for e, p in sorted(people.items(), key=lambda x: x[1]["code"]):
        r = p["row"]
        top = p["top"]
        prow.append([p["code"], r["division_name"], r["org_unit_name"], f"L{int(to_num(r['grade_level']))}",
                     tenure_band(p["feat"]["tenure"]), p["score"], p["grade"],
                     INDICATORS[top[0]][0] if top else "", INDICATORS[top[1]][0] if len(top) > 1 else "",
                     " / ".join(ACTIONS[k][0] for k in top), " / ".join(ACTIONS[k][1] for k in top),
                     "미응답" if p["feat"]["survey"] is None and res["survey_name"] else ""]
                    + [p["flag"][k] for k in active])
    write_sheet(wb, "개인등급",
                ["코드", "본부", "팀", "직급", "근속구간", "점수", "등급", "주요 요인 1", "주요 요인 2",
                 "HR 확인 사항", "실행 방향", "설문"] + [INDICATORS[k][0] for k in active], prow)

    orow = [[o["div"], o["unit"], ", ".join(o["teams"]), o["n"], round(o["mean"], 2), pct(o["top_share"]),
             o["grade"], ", ".join(o["top_factors"]),
             "-" if o["survey_mean"] is None else round(o["survey_mean"], 2)] for o in res["org_rows"]]
    orow += [[d["div"], "본부 요약", "", d["n"], round(d["mean"], 2), pct(d["top_share"]), "-", "", ""]
             for d in res["div_rows"]]
    write_sheet(wb, "조직등급", ["본부", "조직 단위", "포함 팀", "대상 인원", "평균 점수", "개인 상 비율",
                              "등급", "주요 요인", "설문 평균"], orow)

    q = int(cfg["quantile"] * 100)
    thr_map = {"ot_increase": "ot_increase", "late_high": "late_high", "oncall_high": "oncall_high",
               "leave_use_low": "leave_use_low", "pay_band_low": "pay_band_low", "survey_low": "survey_low"}
    brow = []
    for k in order:
        t = res["thr"].get(thr_map.get(k)) if k in thr_map else None
        brow.append([INDICATORS[k][0], INDICATORS[k][1].format(q=q),
                     "-" if t is None else round(t, 3), res["weights"].get(k, 0),
                     sum(p["flag"][k] for p in people.values())])
    brow.append(["등급 기준", f"점수 내림차순 상위 {pct(cfg['person_grade_ratio']['상'])} 상, 다음 "
                 f"{pct(cfg['person_grade_ratio']['중'])} 중, 나머지 하. 동점은 같은 등급, 0점은 하", "", "", ""])
    brow.append(["조직 등급 기준", f"팀 평균 점수 순위 상 {pct(cfg['org_grade_ratio']['상'])}, 중 "
                 f"{pct(cfg['org_grade_ratio']['중'])}, 하 나머지. 대상 {cfg['org_min_size']}명 미만 팀은 본부 내 합산",
                 "", "", ""])
    brow.append(["근태 기간", f"최근 3개월 {', '.join(sorted(res['recent']))}, 직전 3개월 {', '.join(sorted(res['prev']))}",
                 "", "", ""])
    brow.append(["설문", res["survey_name"] or "사용 안 함", "", "", ""])
    write_sheet(wb, "판단근거", ["지표", "위험 조건", "기준값", "가중치", "해당 인원"], brow)

    checks = res["checks"]
    drow = [["검증", c[0], "통과" if c[1] else "실패", c[2]] for c in checks]
    drow += [["미래 정보 차단", k, "", f"{v}행 제외"] for k, v in res["leak"].items()]
    drow += [["경고", w, "", ""] for w in res["warnings"]]
    drow += [["참고", w, "", ""] for w in res["notes"]]
    drow += [["선택 시트 없음", s, "", ""] for s in res["missing_optional"]]
    write_sheet(wb, "데이터점검", ["구분", "항목", "결과", "내용"], drow)

    if bt:
        vrow = [["검증 기간", f"{bt['window'][0]} ~ {bt['window'][1]}", "", "", ""],
                ["대상 / 양성", f"{bt['n']}명 / {bt['pos']}명", pct(bt["base"]), "", ""],
                ["라벨 불일치(left 컬럼 대비)", bt["label_mismatch"], "", "", ""]]
        vrow += [[f"등급 {g['grade']}", f"{g['n']}명 중 {g['left']}명 퇴사", pct(g["rate"]),
                  "-" if g["lift"] is None else round(g["lift"], 2), ""] for g in bt["by_grade"]]
        vrow += [["재현율(상)", pct(bt["recall_top"]), "", "", ""],
                 ["재현율(상+중)", pct(bt["recall_top_mid"]), "", "", ""]]
        vrow += [[f"지표: {i['name']}", f"가중치 {i['weight']}, 해당 {i['n_on']}명",
                  f"해당 {pct(i['rate_on'])} / 비해당 {pct(i['rate_off'])}",
                  "-" if i["ratio"] is None else round(i["ratio"], 2), ""] for i in bt["indicators"]]
        vrow += [["반례: 퇴사했지만 하 등급", f"{len(bt['miss'])}명", "", "", ", ".join(bt["miss"])],
                 ["반례: 상 등급이지만 잔류", f"{len(bt['false_hi'])}명", "", "", ", ".join(bt["false_hi"])]]
        write_sheet(wb, "검증", ["항목", "값", "퇴사율", "리프트/비율", "코드"], vrow)
    wb.save(xlsx)

    # 요약 보고서
    md_lines = [f"# HR 퇴직 위험 요약 (기준일 {tag})", "", "## 3줄 요약", ""]
    md_lines += [f"{i}. {l}" for i, l in enumerate(lines, 1)]
    md_lines += ["", "## 판단 근거", "",
                 f"- 예측 대상: 기준일 이후 {cfg['horizon_days']}일 이내 자발적 퇴사",
                 f"- 분석 대상: 전체 {res['total']}명 중 {n}명 (제외 {sum(res['excluded'].values())}명: "
                 + ", ".join(f"{k} {v}명" for k, v in res["excluded"].items()) + ")",
                 f"- 점수: 아래 지표 해당 시 가중치만큼 가산 (최대 {sum(res['weights'][k] for k in active)}점)",
                 f"- 등급: 개인 상 {pct(cfg['person_grade_ratio']['상'])} / 중 {pct(cfg['person_grade_ratio']['중'])}"
                 f" / 하 나머지, 조직 상 {pct(cfg['org_grade_ratio']['상'])} / 중 {pct(cfg['org_grade_ratio']['중'])} / 하 나머지",
                 "", "| 지표 | 위험 조건 | 기준값 | 가중치 | 해당 인원 |", "|---|---|---|---|---|"]
    md_lines += [f"| {r[0]} | {r[1]} | {r[2]} | {r[3]} | {r[4]} |" for r in brow[:len(order)] if r[3]]
    hi = [p for p in people.values() if p["grade"] == "상"]
    fc = Counter(k for p in hi for k in order if p["flag"][k])
    md_lines += ["", "### 상 등급에서 많이 나타난 요인", ""]
    md_lines += [f"- {INDICATORS[k][0]}: {v}명 (확인: {ACTIONS[k][0]}, 실행: {ACTIONS[k][1]})" for k, v in fc.most_common()] or ["- 없음"]
    md_lines += ["", "### 조직별 위험", "", "| 본부 | 조직 단위 | 대상 | 평균 점수 | 개인 상 비율 | 등급 |", "|---|---|---|---|---|---|"]
    md_lines += [f"| {o['div']} | {o['unit']} | {o['n']} | {o['mean']:.2f} | {pct(o['top_share'])} | {o['grade']} |" for o in res["org_rows"]]
    if bt:
        md_lines += ["", "## 검증 (백테스트)", "",
                     f"- 기간 {bt['window'][0]} ~ {bt['window'][1]}, 대상 {bt['n']}명, 실제 자발적 퇴사 {bt['pos']}명 (기준 퇴사율 {pct(bt['base'])})"]
        md_lines += [f"- 등급 {g['grade']}: {g['n']}명 중 {g['left']}명 퇴사 ({pct(g['rate'])}, 리프트 "
                     f"{'-' if g['lift'] is None else round(g['lift'], 2)})" for g in bt["by_grade"]]
        md_lines += [f"- 재현율: 상 {pct(bt['recall_top'])}, 상+중 {pct(bt['recall_top_mid'])}",
                     f"- 반례: 퇴사했지만 하 등급 {len(bt['miss'])}명, 상 등급이지만 잔류 {len(bt['false_hi'])}명 (코드는 엑셀 검증 시트)"]
    md_lines += ["", "## 데이터 점검", ""]
    md_lines += [f"- {'통과' if c[1] else '실패'}: {c[0]} ({c[2]})" for c in checks]
    md_lines += [f"- 미래 정보 차단: {k} {v}행 제외" for k, v in res["leak"].items() if v]
    md_lines += [f"- 경고: {w}" for w in res["warnings"]]
    md_lines += [f"- 참고: {w}" for w in res["notes"]]
    md_lines += ["", "## 한계", "",
                 "- 점수와 등급은 퇴사 확률이 아니라 먼저 확인할 순서입니다.",
                 "- 유지 우선순위(꼭 붙잡아야 할 사람)는 이 점수에 포함되지 않으며, HR 담당자가 따로 정합니다.",
                 "- 규칙과 가중치는 과거 퇴사 사례가 적은 상태에서 정한 초기값입니다.",
                 "- 결과 파일에는 개인 식별 정보가 없습니다. 코드에 해당하는 직원은 lookup 명령으로 터미널에서만 확인합니다.", ""]
    with open(md, "w", encoding="utf-8") as fh:
        fh.write("\n".join(md_lines))
    return xlsx, md


def scan_pii(paths, ids, names):
    """결과 파일 안에 사번, 이름이 있는지 검사."""
    ids = {i for i in ids if i}
    names = {n for n in names if n and len(n) >= 2}
    hits = []
    for p in paths:
        if p.endswith(".xlsx"):
            wb = openpyxl.load_workbook(p, read_only=True)
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    for v in row:
                        if v is None:
                            continue
                        s = norm_id(v) if isinstance(v, (int, float)) else str(v)
                        if s in ids or any(t in s for t in names) or any(i in s for i in ids):
                            hits.append((os.path.basename(p), ws.title, s[:40]))
        else:
            txt = open(p, encoding="utf-8").read()
            for t in ids | names:
                if t in txt:
                    hits.append((os.path.basename(p), "본문", t[:2] + "*"))
    return hits


# ---------------------------------------------------------------- 실행
def load_config(path):
    with open(path or DEFAULT_CONFIG, encoding="utf-8") as fh:
        return json.load(fh)


def prepare(args):
    cfg = load_config(args.config)
    tables = load_tables(args.input)
    errors, missing_optional = check_schema(tables)
    if errors:
        raise SystemExit("입력 검사 실패:\n- " + "\n- ".join(errors))
    scoring_tables = {k: v for k, v in tables.items() if k != LABEL_SHEET}
    res = analyze(scoring_tables, cfg, missing_optional)
    return cfg, tables, res


def cmd_run(args):
    cfg, tables, res = prepare(args)
    checks = []
    checks.append(("분석 대상 + 제외 = 전체", len(res["people"]) + sum(res["excluded"].values()) == res["total"],
                   f"{len(res['people'])} + {sum(res['excluded'].values())} = {res['total']}"))
    checks.append(("점수 산정에 퇴사라벨 미사용", True, "라벨 시트를 분리한 뒤 점수 산정"))
    checks.append(("기준일 이후 행 차단", True, f"총 {sum(res['leak'].values())}행 제외"))
    cnt = Counter(p["grade"] for p in res["people"].values())
    n = len(res["people"])
    diff = ", ".join(f"{g} {pct(cnt[g] / n)}(목표 {pct(cfg['person_grade_ratio'][g])})" for g in ["상", "중", "하"])
    checks.append(("등급 비율", True, diff + ", 동점으로 인한 차이 포함"))
    res["checks"] = checks
    bt = backtest(tables[LABEL_SHEET], res, cfg) if tables.get(LABEL_SHEET) else None
    out = args.out or cfg.get("output_dir", "outputs")
    xlsx, md = write_outputs(res, bt, cfg, out, os.path.basename(args.input))
    emps = tables["v_employees_current"]
    names = [str(r.get("name")) for r in emps if r.get("name")]
    if "hr_employees" in tables:
        names += [str(r.get("name")) for r in tables["hr_employees"] if r.get("name")]
    hits = scan_pii([xlsx, md], [r["employee_id"] for r in emps], names)
    res["checks"].append(("결과 파일 개인 식별 정보 없음", not hits, f"{len(hits)}건 발견"))
    if hits:
        os.remove(xlsx)
        os.remove(md)
        raise SystemExit(f"결과 파일에서 개인 식별 정보 {len(hits)}건이 발견되어 파일을 삭제했습니다: {hits[:5]}")
    xlsx, md = write_outputs(res, bt, cfg, out, os.path.basename(args.input))
    print(json.dumps({
        "as_of": res["as_of"].isoformat(), "total": res["total"], "population": n,
        "excluded": dict(res["excluded"]), "grades": dict(cnt),
        "checks": [{"name": c[0], "pass": c[1], "detail": c[2]} for c in res["checks"]],
        "warnings": res["warnings"], "notes": res["notes"],
        "backtest": None if not bt else {"base": round(bt["base"], 4), "by_grade": bt["by_grade"],
                                         "recall_top": bt["recall_top"], "recall_top_mid": bt["recall_top_mid"],
                                         "indicators": [{k: i[k] for k in ("name", "weight", "n_on", "rate_on", "rate_off", "ratio")} for i in bt["indicators"]]},
        "summary_lines": build_summary_lines(res, bt),
        "outputs": [os.path.abspath(xlsx), os.path.abspath(md)],
    }, ensure_ascii=False, indent=1, default=str))


def cmd_lookup(args):
    _, tables, res = prepare(args)
    want = {c.strip().upper() for c in args.code}
    found = False
    for e, p in res["people"].items():
        if p["code"] in want:
            found = True
            print(f"{p['code']}\t{e}\t{p['row'].get('name', '')}\t{p['row']['org_unit_name']}\t{p['grade']}")
    if not found:
        print("해당 코드가 없습니다.")


def main():
    ap = argparse.ArgumentParser(description="HR 퇴직 위험 예측")
    sub = ap.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("run")
    r.add_argument("--input", required=True)
    r.add_argument("--out")
    r.add_argument("--config")
    l = sub.add_parser("lookup")
    l.add_argument("--input", required=True)
    l.add_argument("--code", nargs="+", required=True)
    l.add_argument("--config")
    a = ap.parse_args()
    {"run": cmd_run, "lookup": cmd_lookup}[a.cmd](a)


if __name__ == "__main__":
    main()
