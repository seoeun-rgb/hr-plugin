#!/usr/bin/env python3
"""hr-risk 결과 엑셀로 단일 HTML 대시보드 두 개를 만든다.

사용법:
  python3 build_dashboard.py --result <hr-risk 결과.xlsx> [--source <원본 인사 데이터.xlsx 또는 csv 폴더>]
                             [--out outputs/<기준일>] [--hr-risk-dir <hr-risk 스킬 폴더>]

종료 코드: 0 성공, 1 입력 오류, 2 기준일 불일치, 3 코드 연결 불일치, 4 생성 점검 실패
의존성: openpyxl
"""
import argparse
import datetime as dt
import importlib.util
import json
import os
import re
import statistics as st
import sys
from collections import Counter, defaultdict

try:
    import openpyxl
except ImportError:
    sys.exit("openpyxl 이 필요합니다: pip3 install openpyxl")

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(HERE)
TEMPLATE = os.path.join(SKILL_DIR, "assets", "template.html")
RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}
NO_SOURCE = "원본 인사 데이터가 입력되지 않아 표시할 수 없습니다."

METRICS = [
    {"key": "ot", "label": "야근 시간(최근 3개월 평균)", "short": "야근(h/월)", "unit": "h", "digits": 1, "dir": 1,
     "missing_label": "기록 없음", "sheet": "v_attendance_monthly"},
    {"key": "rating", "label": "평가 등급", "short": "평가(S=5)", "unit": "", "digits": 2, "dir": -1,
     "missing_label": "이력 없음", "sheet": "hr_performance_reviews"},
    {"key": "raise", "label": "인상률(최근 정기인상)", "short": "인상률", "unit": "%", "digits": 1, "dir": -1,
     "missing_label": "이력 없음", "sheet": "hr_compensation_history"},
    {"key": "leave", "label": "연차 사용률", "short": "연차 사용률", "unit": "%", "digits": 0, "dir": -1,
     "missing_label": "값 없음", "sheet": "v_employees_current"},
    {"key": "promo", "label": "승진 보류", "short": "승진 보류", "unit": "", "digits": 0, "dir": 1,
     "missing_label": "값 없음", "sheet": "hr_promotion_reviews"},
    {"key": "survey", "label": "설문 점수(5점)", "short": "설문(5점)", "unit": "", "digits": 2, "dir": -1,
     "missing_label": "미응답", "sheet": "hr_survey_answers"},
]
LIMITS = [
    "점수와 등급은 먼저 확인할 순서이며 퇴사 확률이 아닙니다.",
    "필터는 보여줄 대상만 바꾸며 점수, 등급, 순위, 회사 평균은 다시 계산하지 않습니다.",
    "유지 우선순위(꼭 붙잡아야 할 사람)는 점수에 포함되지 않으며 담당자가 정합니다.",
    "규칙과 가중치는 과거 퇴사 사례가 적은 상태에서 정한 초기값입니다.",
    "가명 코드는 그달의 위험 순위로 매기므로 다음 달에는 다른 직원을 가리킬 수 있습니다.",
]


def fail(code, msg):
    print(msg, file=sys.stderr)
    sys.exit(code)


# ---------------------------------------------------------------- 결과 엑셀
def read_result(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sheets = {}
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]
        if rows:
            sheets[ws.title] = rows
    need = ["요약", "개인등급"]
    lack = [s for s in need if s not in sheets]
    if lack:
        fail(1, f"hr-risk 결과 엑셀이 아닙니다. 없는 시트: {', '.join(lack)}")
    kv = {str(r[0]).strip(): r[1] for r in sheets["요약"][1:] if r and r[0] is not None}
    as_of = str(kv.get("기준일") or "").strip()[:10]
    try:
        dt.date.fromisoformat(as_of)
    except ValueError:
        fail(1, "결과 엑셀 요약 시트에서 기준일을 찾지 못했습니다.")
    hdr = [str(h) for h in sheets["개인등급"][0]]
    people = [dict(zip(hdr, r)) for r in sheets["개인등급"][1:]]
    fixed = {"코드", "본부", "팀", "직급", "근속구간", "점수", "등급", "주요 요인 1", "주요 요인 2",
             "HR 확인 사항", "실행 방향", "설문"}
    flag_cols = [h for h in hdr if h not in fixed]
    return {"sheets": sheets, "kv": kv, "as_of": as_of, "people": people, "flag_cols": flag_cols}


def table_of(sheets, name):
    rows = sheets.get(name)
    if not rows:
        return None
    return {"header": ["" if h is None else str(h) for h in rows[0]],
            "rows": [["" if v is None else (f"{v:g}" if isinstance(v, float) else str(v)) for v in r] for r in rows[1:]]}


# ---------------------------------------------------------------- hr-risk 연결
def find_hr_risk(arg):
    cands = [arg] if arg else []
    cands += [os.path.join(SKILL_DIR, "..", "hr-risk"), os.path.join(os.getcwd(), ".claude", "skills", "hr-risk"),
              os.path.join(os.getcwd(), "hr-risk"), os.path.expanduser("~/.claude/skills/hr-risk")]
    for c in cands:
        if c and os.path.isfile(os.path.join(c, "scripts", "hr_risk.py")):
            return os.path.abspath(c)
    return None


def load_hr_risk(skill_dir):
    path = os.path.join(skill_dir, "scripts", "hr_risk.py")
    spec = importlib.util.spec_from_file_location("hr_risk_mod", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def ym(d):
    return f"{d.year:04d}-{d.month:02d}"


def connect_source(R, src_path, hr_dir, cfg_path):
    """원본을 다시 계산해 코드와 직원을 연결하고 원본 지표를 만든다."""
    H = load_hr_risk(hr_dir)
    tables = H.load_tables(src_path)
    errors, missing = H.check_schema(tables)
    if errors:
        fail(1, "원본 인사 데이터 입력 검사 실패:\n- " + "\n- ".join(errors))
    src_as_of = H.find_as_of(tables).isoformat()
    if src_as_of != R["as_of"]:
        fail(2, "기준일 불일치: 결과 엑셀의 기준일은 {r}, 원본 인사 데이터의 기준일은 {s}입니다.\n"
                "서로 다른 달의 파일이 섞이면 직원 연결과 지표가 틀어지므로 대시보드를 만들지 않았습니다.\n"
                "같은 기준일의 결과 엑셀과 원본 인사 데이터를 함께 넣어 주세요.".format(r=R["as_of"], s=src_as_of))
    cfg = H.load_config(cfg_path or os.path.join(hr_dir, "assets", "config.json"))
    res = H.analyze({k: v for k, v in tables.items() if k != H.LABEL_SHEET}, cfg, missing)

    # 코드 연결 검사
    by_code = {p["code"]: (e, p) for e, p in res["people"].items()}
    mism = []
    for r in R["people"]:
        hit = by_code.get(r["코드"])
        if not hit:
            mism.append(r["코드"])
            continue
        e, p = hit
        if (int(H.to_num(r["점수"])), r["등급"], r["팀"], r["본부"]) != (
                p["score"], p["grade"], p["row"]["org_unit_name"], p["row"]["division_name"]):
            mism.append(r["코드"])
    if mism or len(by_code) != len(R["people"]):
        fail(3, f"코드 연결 불일치 {len(mism)}건 (결과 {len(R['people'])}명, 재계산 {len(by_code)}명). "
                "결과 엑셀을 만든 원본 파일, 설정과 같은지 확인해 주세요. 대시보드를 만들지 않았습니다.")

    as_of = dt.date.fromisoformat(R["as_of"])
    avail = {m["key"]: True for m in METRICS}
    reasons = {}
    for m in METRICS:
        if m["sheet"] in missing or m["sheet"] not in tables:
            avail[m["key"]] = False
            reasons[m["key"]] = f"원본에 {m['sheet']} 시트가 없어 표시할 수 없습니다."
    if avail["survey"] and not res.get("survey_name"):
        avail["survey"] = False
        reasons["survey"] = "기준일 이전에 마감된 설문이 없어 표시할 수 없습니다."
    comp_rows = tables.get("hr_compensation_history") or []
    if avail["raise"] and comp_rows and not {"change_reason", "change_pct"} <= set(comp_rows[0].keys()):
        avail["raise"] = False
        reasons["raise"] = "hr_compensation_history 에 change_reason, change_pct 컬럼이 없어 표시할 수 없습니다."

    # 근태: 기준월까지 최대 12개월
    latest = sorted(res["recent"])[-1]
    y, mo = int(latest[:4]), int(latest[5:7])
    months = [ym(H.add_months(dt.date(y, mo, 1), -i)) for i in range(11, -1, -1)]
    att = defaultdict(dict)
    for a in tables["v_attendance_monthly"]:
        k = str(a["pay_month"])[:7]
        if k <= latest:
            att[a["employee_id"]].setdefault(k, H.to_num(a["overtime_hours"]))
    have = [m for m in months if any(m in v for v in att.values())]
    months = months[months.index(have[0]):] if have else []

    rv = {}
    for r in tables["hr_performance_reviews"]:
        f = H.to_date(r["finalized_at"])
        if f and f <= as_of and str(r["final_rating"]) in RATING:
            if r["employee_id"] not in rv or f > rv[r["employee_id"]][0]:
                rv[r["employee_id"]] = (f, str(r["final_rating"]))
    raise_pct = {}
    if avail["raise"]:
        for r in comp_rows:
            f = H.to_date(r["effective_from"])
            if f and f <= as_of and str(r.get("change_reason")).strip() == "정기인상" and H.to_num(r.get("change_pct")) is not None:
                if r["employee_id"] not in raise_pct or f > raise_pct[r["employee_id"]][0]:
                    raise_pct[r["employee_id"]] = (f, H.to_num(r["change_pct"]))

    info = {}
    for code, (e, p) in by_code.items():
        series = [att.get(e, {}).get(m) for m in months]
        rec = [att.get(e, {}).get(m) for m in res["recent"]]
        rec = [x for x in rec if x is not None]
        lr = p["feat"]["leave_rate"]
        info[code] = {
            "name": str(p["row"].get("name") or ""), "id": e, "series": series,
            "m": {
                "ot": round(st.mean(rec), 2) if rec else None,
                "rating": RATING[rv[e][1]] if e in rv else None,
                "rating_letter": rv[e][1] if e in rv else None,
                "raise": raise_pct[e][1] if e in raise_pct else None,
                "leave": round(lr * 100, 1) if lr is not None else None,
                "promo": bool(p["feat"]["promo_hold"]) if avail["promo"] else None,
                "survey": round(p["feat"]["survey"], 2) if p["feat"]["survey"] is not None else None,
            },
        }
        for k in list(info[code]["m"]):
            if k in avail and not avail[k]:
                info[code]["m"][k] = None
    names = [str(r.get("name")) for r in tables["v_employees_current"] if r.get("name")]
    if "hr_employees" in tables:
        names += [str(r.get("name")) for r in tables["hr_employees"] if r.get("name")]
    ids = [r["employee_id"] for r in tables["v_employees_current"]]
    return {"info": info, "avail": avail, "reasons": reasons, "months": months,
            "warnings": res["warnings"], "names": names, "ids": ids}


# ---------------------------------------------------------------- 데이터 조립
def build_data(R, S, mode, result_name, prechecks):
    full = mode == "full"
    org = table_of(R["sheets"], "조직등급")
    unit_of_team, unit_grade, unit_div = {}, {}, {}
    if org:
        h = org["header"]
        for r in org["rows"]:
            row = dict(zip(h, r))
            if row.get("조직 단위") == "본부 요약":
                continue
            u = row["조직 단위"]
            unit_grade[u] = row.get("등급", "")
            unit_div[u] = row.get("본부", "")
            for t in [x.strip() for x in str(row.get("포함 팀", "")).split(",") if x.strip()]:
                unit_of_team[t] = u

    people = []
    for r in R["people"]:
        code = r["코드"]
        team = r["팀"]
        unit = team if full else unit_of_team.get(team, team)
        flags = [c for c in R["flag_cols"] if str(r.get(c)) in ("1", "1.0", "True")]
        p = {"code": code, "div": r["본부"], "unit": unit, "level": r["직급"], "tenure": r["근속구간"],
             "score": int(float(r["점수"])), "grade": r["등급"], "f1": r.get("주요 요인 1") or "",
             "f2": r.get("주요 요인 2") or "", "flags": flags,
             "m": {m["key"]: None for m in METRICS}, "series": None}
        p["m"]["rating_letter"] = None
        if S:
            inf = S["info"][code]
            p["m"] = inf["m"]
            p["series"] = inf["series"]
            if full:
                p["name"], p["id"] = inf["name"], inf["id"]
        people.append(p)

    divisions = sorted({p["div"] for p in people})
    units = []
    for dv in divisions:
        for u in sorted({p["unit"] for p in people if p["div"] == dv}):
            if full:
                g = unit_grade.get(u)
                if g is None:
                    merged = unit_of_team.get(u)
                    g = f"합산 단위 {unit_grade.get(merged, '')}".strip() if merged else "등급 없음"
            else:
                g = unit_grade.get(u, "등급 없음")
            units.append({"name": u, "div": dv, "org_grade": g})

    metrics = []
    for m in METRICS:
        mm = {k: v for k, v in m.items() if k != "sheet"}
        if not S:
            mm["available"], mm["reason"] = False, NO_SOURCE
        else:
            mm["available"] = S["avail"][m["key"]]
            mm["reason"] = S["reasons"].get(m["key"], "")
        metrics.append(mm)

    avg, scale = {}, {}
    for m in METRICS:
        k = m["key"]
        vals = [p["m"][k] for p in people if p["m"].get(k) is not None]
        vals = [(1 if v else 0) if isinstance(v, bool) else v for v in vals]
        avg[k] = round(st.mean(vals), 4) if vals else None
        scale[k] = round(st.pstdev(vals), 4) if len(vals) > 1 and st.pstdev(vals) > 0 else 1
    letters = [p["m"].get("rating_letter") for p in people if p["m"].get("rating_letter")]
    avg["rating_letter"] = Counter(letters).most_common(1)[0][0] if letters else None
    if avg.get("promo") is not None:
        scale["promo"] = 0.5

    trend = {"available": False, "reason": NO_SOURCE}
    if S:
        if not S["months"]:
            trend = {"available": False, "reason": "기준월 이전 근태 기록이 없어 표시할 수 없습니다."}
        else:
            def mser(ps):
                out = []
                for i in range(len(S["months"])):
                    v = [p["series"][i] for p in ps if p["series"] and p["series"][i] is not None]
                    out.append(round(st.mean(v), 2) if v else None)
                return out
            trend = {"available": True, "company": mser(people),
                     "div": {dv: mser([p for p in people if p["div"] == dv]) for dv in divisions},
                     "note": (f"기준월 이전 근태 기록이 {len(S['months'])}개월뿐입니다." if len(S["months"]) < 12 else "")}

    kv = R["kv"]
    gc = Counter(p["grade"] for p in people)

    def kvint(k):
        try:
            return int(float(kv.get(k)))
        except (TypeError, ValueError):
            return None
    summary = {"as_of": R["as_of"], "total": kvint("전체 인원"), "population": len(people),
               "excluded": kvint("제외 인원"), "grades": {g: gc.get(g, 0) for g in ["상", "중", "하"]},
               "lines": [str(kv.get(f"요약 {i}") or "") for i in (1, 2, 3) if kv.get(f"요약 {i}")]}

    rules = table_of(R["sheets"], "판단근거") or {"header": ["내용"], "rows": [["판단근거 시트가 없습니다."]]}
    checks = table_of(R["sheets"], "데이터점검") or {"header": ["내용"], "rows": [["데이터점검 시트가 없습니다."]]}
    val = table_of(R["sheets"], "검증")
    details = {"rules": rules, "checks": checks, "validation": val,
               "validation_reason": "결과 엑셀에 검증 시트가 없습니다. 퇴사 기록이 없어 검증을 수행하지 않았습니다.",
               "build_checks": prechecks, "limits": LIMITS}
    return {"mode": mode, "result_name": result_name,
            "generated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
            "summary": summary, "people": people, "divisions": divisions, "units": units,
            "metrics": metrics, "avg": avg, "scale": scale, "months": S["months"] if S else [],
            "trend": trend, "details": details,
            "source": {"available": bool(S), "reason": NO_SOURCE if not S else ""}}


def render(data, title):
    tpl = open(TEMPLATE, encoding="utf-8").read()
    payload = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    return tpl.replace("__TITLE__", title).replace("__DATA__", payload)


# ---------------------------------------------------------------- 점검
URL_RE = re.compile(r"https?://", re.I)


def pii_hits(html, names, ids):
    hits = []
    for t in set(ids):
        if t and re.search(r"(?<!\d)" + re.escape(t) + r"(?!\d)", html):
            hits.append("사번")
    for n in set(names):
        if n and len(n) >= 2 and n in html:
            hits.append("이름")
    return Counter(hits)


def main():
    ap = argparse.ArgumentParser(description="hr-risk 결과 대시보드 생성")
    ap.add_argument("--result", required=True)
    ap.add_argument("--source")
    ap.add_argument("--out")
    ap.add_argument("--hr-risk-dir")
    ap.add_argument("--hr-risk-config")
    a = ap.parse_args()

    R = read_result(a.result)
    notes = []
    S = None
    if a.source:
        hr_dir = find_hr_risk(a.hr_risk_dir)
        if not hr_dir:
            fail(1, "hr-risk 스킬 폴더를 찾지 못해 원본을 연결할 수 없습니다. --hr-risk-dir 로 위치를 지정해 주세요.")
        S = connect_source(R, a.source, hr_dir, a.hr_risk_config)
    else:
        notes.append(NO_SOURCE + " 결과 엑셀만으로 생성합니다.")

    pre = []
    kv_pop = R["kv"].get("분석 대상")
    pop_ok = kv_pop is not None and int(float(kv_pop)) == len(R["people"])
    pre.append(["인원 합계 (결과 엑셀 요약 = 직원 목록)", "통과" if pop_ok else "실패", f"{kv_pop} / {len(R['people'])}"])
    pre.append(["코드 연결 (재계산 결과와 일치)", "통과" if S else "해당 없음",
                f"{len(R['people'])}명 일치" if S else "원본 미입력"])
    if S:
        fut = [m for m in S["months"] if m > R["as_of"][:7]]
        pre.append(["기준월 이후 데이터 0건", "통과" if not fut else "실패", f"추이 {S['months'][0]} ~ {S['months'][-1]}" if S["months"] else "추이 없음"])
    pre.append(["외부 리소스 요청 0건", "통과", "생성 후 검사"])
    pre.append(["공유용 개인 식별 정보 0건", "통과", "생성 후 검사"])
    pre.append(["점수 고정 (화면에서 재계산 없음)", "통과", "데이터 동결, 점수 계산 코드 없음"])

    out = a.out or os.path.join("outputs", R["as_of"])
    result_name = os.path.basename(a.result)
    full = render(build_data(R, S, "full", result_name, pre), f"퇴직 위험 대시보드 {R['as_of']} (담당자용)")
    share = render(build_data(R, S, "share", result_name, pre), f"퇴직 위험 대시보드 {R['as_of']} (공유용)")

    problems = []
    for nm, html in (("dashboard.html", full), ("dashboard-share.html", share)):
        if URL_RE.search(html):
            problems.append(f"{nm}: 외부 주소 포함")
    tpl = open(TEMPLATE, encoding="utf-8").read()
    if re.search(r"\.score\s*=(?!=)|\.grade\s*=(?!=)", tpl):
        problems.append("템플릿에 점수 또는 등급 대입 코드가 있음")
    if not pop_ok:
        problems.append("결과 엑셀 요약 인원과 직원 목록 인원이 다름")
    if S:
        hits = pii_hits(share, S["names"], S["ids"])
        if hits:
            problems.append(f"dashboard-share.html: 개인 식별 정보 {dict(hits)}")
        if any(m > R["as_of"][:7] for m in S["months"]):
            problems.append("추이에 기준월 이후 월 포함")
    if problems:
        fail(4, "생성 점검 실패, 파일을 저장하지 않았습니다:\n- " + "\n- ".join(problems))

    os.makedirs(out, exist_ok=True)
    p_full, p_share = os.path.join(out, "dashboard.html"), os.path.join(out, "dashboard-share.html")
    with open(p_full, "w", encoding="utf-8") as fh:
        fh.write(full)
    with open(p_share, "w", encoding="utf-8") as fh:
        fh.write(share)

    print(json.dumps({
        "as_of": R["as_of"], "people": len(R["people"]),
        "grades": dict(Counter(p["등급"] for p in R["people"])),
        "source_connected": bool(S),
        "metrics_unavailable": {} if not S else {k: S["reasons"][k] for k in S["reasons"]},
        "trend_months": S["months"] if S else [],
        "checks": [{"name": c[0], "result": c[1], "detail": c[2]} for c in pre],
        "notes": notes + ([f"원본 경고: {w}" for w in S["warnings"]] if S else []),
        "outputs": [os.path.abspath(p_full), os.path.abspath(p_share)],
    }, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
