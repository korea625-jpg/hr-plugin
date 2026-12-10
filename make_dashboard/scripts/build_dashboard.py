#!/usr/bin/env python3
"""make-dashboard: hr-risk 결과 엑셀(+ 같은 달 원본 인사데이터)로 dashboard.html, dashboard_share.html을 만든다.

사용:
  python build_dashboard.py --result <퇴직위험_결과_YYYYMM.xlsx> [--source <원본.xlsx>]
                            [--records <확인기록.json>] [--thresholds <thresholds.md>] [--out <폴더>]

원칙(DASHBOARD_PLAN.md):
- 점수·등급은 결과 엑셀 값을 쓴다. 원본 재계산은 이름·사번을 잇기 위한 대조용이며, 하나라도 다르면 멈춘다.
- 민감 칸(병가·설문·성별·나이 등)은 읽지 않는다. 필요한 칸만 메모리에 올린다.
- 기준일 이후 자료는 뺀다.
- 공유본에는 이름·사번을 넣지 않는다. 가명은 만들 때마다 새로 섞고, 잇는 표는 만들지 않는다.

필요한 것: Python 3.8+, openpyxl (pip install openpyxl)
"""
import argparse
import json
import random
import re
import sys
from datetime import date, datetime
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:  # pragma: no cover
    print("중단: openpyxl이 없습니다. 먼저 `pip install openpyxl`을 실행하세요.", file=sys.stderr)
    sys.exit(1)

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
# hr-risk 기준값 기본 위치: 스킬로 등록돼 hr-risk와 나란히 있을 때(.claude/skills/<이 스킬>) → 작업 폴더 바로 아래 있을 때 순서로 찾는다
_TH_CANDIDATES = [
    ROOT.parent / "hr-risk" / "references" / "thresholds.md",
    ROOT.parent / ".claude" / "skills" / "hr-risk" / "references" / "thresholds.md",
]
DEFAULT_THRESHOLDS = next((p for p in _TH_CANDIDATES if p.exists()), _TH_CANDIDATES[-1])
MARKER = '<script id="dash-data" type="application/json">{}</script>'
RATING_ORDER = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}


def fail(msg):
    print("중단: " + msg, file=sys.stderr)
    sys.exit(1)


def r1(x):
    """JS의 Math.round(x*10)/10과 같은 표시용 반올림(0.5는 올림)."""
    import math
    v = math.floor(x * 10 + 0.5) / 10
    return int(v) if v == int(v) else v


def avg(a):
    return sum(a) / len(a) if a else None


def to_dt(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, str):
        m = re.match(r"(\d{4})-(\d{2})-(\d{2})", v.strip())
        if m:
            return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return None


def iso(v):
    d = to_dt(v)
    return d.strftime("%Y-%m-%d") if d else (None if v is None else str(v))


def month_str(v):
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m")
    return str(v).strip()[:7]


def sheet_rows(ws, keep=None):
    it = ws.iter_rows(values_only=True)
    try:
        header = [str(h).strip() if h is not None else "" for h in next(it)]
    except StopIteration:
        return [], []
    idx = [(i, h) for i, h in enumerate(header) if h and (keep is None or h in keep)]
    rows = []
    for row in it:
        o = {h: (row[i] if i < len(row) else None) for i, h in idx}
        if any(v not in (None, "") for v in o.values()):
            rows.append(o)
    return header, rows


# ---------- 1. 결과 엑셀 ----------
def read_result(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    for s in ("개인", "팀", "기준"):
        if s not in wb.sheetnames:
            fail(f"결과 엑셀에 '{s}' 시트가 없습니다: {path}")
    header, rows = sheet_rows(wb["개인"])

    def col(prefix):
        return next((h for h in header if h.startswith(prefix)), None)

    C = {
        "anon": col("익명 번호"), "team": col("팀"), "grade": col("등급"),
        "score": col("확인 순서 점수") or col("점수"), "why": col("위험하다고 본 근거"),
        "need": col("확인 필요"), "hr": col("HR 확인 사항"),
    }
    for k, v in C.items():
        if not v:
            fail(f"결과 엑셀 '개인' 시트에 칸이 없습니다: {k}")
    text = lambda v: "" if v in (None, "") else str(v)
    people = [{
        "anon": str(r[C["anon"]]), "team": str(r[C["team"]]), "grade": str(r[C["grade"]]),
        "score": int(float(r[C["score"]])), "why": text(r[C["why"]]), "need": text(r[C["need"]]),
        "hr": text(r[C["hr"]]),
    } for r in rows]

    ch, crow = sheet_rows(wb["기준"])
    criteria = [{"k": text(r.get(ch[0])), "v": text(r.get(ch[1]) if len(ch) > 1 else "")} for r in crow]
    as_of_row = next((c for c in criteria if c["k"] == "기준일"), None)
    m = re.search(r"(\d{4}-\d{2}-\d{2})", as_of_row["v"]) if as_of_row else None
    if not m:
        fail("결과 엑셀 '기준' 시트에서 기준일을 찾지 못했습니다.")

    # HR 확인 사항 문구(가설별): "H1 ...: 문구 / H2 ...: 문구"
    hr_text = {}
    for p in people:
        for seg in p["hr"].split(" / "):
            mm = re.match(r"^(H\d)[^:]*:\s*(.+)$", seg.strip())
            if mm:
                hr_text[mm.group(1)] = seg.strip()
        p["hits"] = sorted(set(re.findall(r"H\d", p["hr"])))
    wb.close()
    return {"asOf": m.group(1), "people": people, "criteria": criteria, "hrText": hr_text, "scoreHeader": C["score"]}


# ---------- 2. 기준값(thresholds.md) ----------
def read_thresholds(path):
    path = Path(path)
    if not path.exists():
        return None
    t = path.read_text(encoding="utf-8")
    if not re.search(r"상태:\s*\*\*정함\*\*", t):
        return None

    def row(h):
        return next((l for l in t.split("\n") if l.startswith("| " + h)), "")

    h1 = re.search(r"(\d+(?:\.\d+)?)시간 이상 늘어남", row("H1"))
    h4 = re.search(r"(\d+(?:\.\d+)?)% 이하", row("H4"))
    h3off = "쓰지 않음" in row("H3")
    top = re.search(r"\|\s*상\s*\|\s*(\d+)~\d+점", t)
    mid = re.search(r"\|\s*중\s*\|\s*(\d+)점", t)
    if not (h1 and h4 and h3off and top and mid):
        return {"error": "thresholds.md 형식을 읽지 못했습니다(H1 증가 시간, H4 인상률, H3 쓰지 않음, 상·중 구간이 필요)."}
    num = lambda s: int(s) if re.fullmatch(r"\d+", s) else float(s)
    return {"H1inc": num(h1.group(1)), "H4": num(h4.group(1)), "top": int(top.group(1)), "mid": int(mid.group(1))}


# ---------- 3. 원본 인사데이터 ----------
NEED = {
    "v_employees_current": ["employee_id", "as_of", "org_unit_name", "hire_date"],
    "hr_employees": ["employee_id", "name"],
    "hr_performance_reviews": ["employee_id", "cycle_id", "final_rating", "finalized_at", "status"],
    "v_attendance_monthly": ["employee_id", "pay_month", "overtime_hours"],
    "hr_compensation_history": ["employee_id", "effective_from", "change_pct"],
}


def months_back(as_of_month, n):
    y, m = map(int, as_of_month.split("-"))
    out = []
    for k in range(n):
        mm = m - 1 - k
        yy = y + mm // 12
        out.append(f"{yy:04d}-{mm % 12 + 1:02d}")
    return out


def read_source(path, as_of, TH):
    wb = load_workbook(path, read_only=True, data_only=True)
    D = {}
    for s, cols in NEED.items():
        if s not in wb.sheetnames:
            fail(f"원본에 '{s}' 시트가 없습니다.")
        header, rows = sheet_rows(wb[s], cols)  # 필요한 칸만 읽음: 민감 칸은 메모리에도 올리지 않는다
        miss = [c for c in cols if c not in header]
        if miss:
            fail(f"원본 '{s}' 시트에 칸이 없습니다: {', '.join(miss)}")
        D[s] = rows
    wb.close()

    src_as_of = sorted({iso(r["as_of"]) for r in D["v_employees_current"]}, key=str)
    if len(src_as_of) != 1 or src_as_of[0] != as_of:
        fail(f"원본 기준일({', '.join(map(str, src_as_of))})이 결과 엑셀 기준일({as_of})과 다릅니다. 같은 달 파일을 넣어 주세요.")
    as_of_dt = to_dt(as_of)
    as_of_month = as_of[:7]
    m6 = months_back(as_of_month, 6)
    months12 = list(reversed(months_back(as_of_month, 12)))

    # 기준일 이후 자료 빼기
    att = [r for r in D["v_attendance_monthly"] if month_str(r["pay_month"]) <= as_of_month]
    perf = [r for r in D["hr_performance_reviews"]
            if to_dt(r["finalized_at"]) and to_dt(r["finalized_at"]) <= as_of_dt and r["status"] == "확정"]
    comp = [r for r in D["hr_compensation_history"]
            if to_dt(r["effective_from"]) and to_dt(r["effective_from"]) <= as_of_dt]
    removed = {
        "v_attendance_monthly": len(D["v_attendance_monthly"]) - len(att),
        "hr_performance_reviews": len(D["hr_performance_reviews"]) - len(perf),
        "hr_compensation_history": len(D["hr_compensation_history"]) - len(comp),
    }
    latest_month = max((month_str(r["pay_month"]) for r in att), default=None)
    if latest_month and latest_month > as_of_month:
        fail("시점 일관성 점검 실패(근태)")

    name_by = {str(r["employee_id"]): r["name"] for r in D["hr_employees"]}
    att_by, perf_by, comp_by = {}, {}, {}
    for r in att:
        att_by.setdefault(str(r["employee_id"]), {})[month_str(r["pay_month"])] = float(r["overtime_hours"])
    for r in perf:
        perf_by.setdefault(str(r["employee_id"]), []).append(r)
    for r in comp:
        comp_by.setdefault(str(r["employee_id"]), []).append(r)

    people = []
    for e in D["v_employees_current"]:
        pid = str(e["employee_id"])
        a = att_by.get(pid, {})
        rec = [a[m] for m in m6[:3] if a.get(m) is not None]
        pri = [a[m] for m in m6[3:] if a.get(m) is not None]
        ot3 = avg(rec) if len(rec) == 3 else None
        ot_prior = avg(pri) if len(pri) == 3 else None
        rv = sorted(perf_by.get(pid, []), key=lambda x: to_dt(x["finalized_at"]))
        cv = sorted(comp_by.get(pid, []), key=lambda x: to_dt(x["effective_from"]))
        last_c = cv[-1] if cv else None
        p = {
            "id": pid, "name": name_by.get(pid) or "", "team": str(e["org_unit_name"]),
            "ot3": ot3, "otPrior": ot_prior, "inc": (ot3 - ot_prior) if ot3 is not None and ot_prior is not None else None,
            "ratPrev": rv[-2]["final_rating"] if len(rv) >= 2 else None,
            "ratLast": rv[-1]["final_rating"] if rv else None,
            "ratCount": len(rv),
            "raise": float(last_c["change_pct"]) if last_c and last_c["change_pct"] not in (None, "") else None,
            "monthly": [a.get(m) for m in months12],
        }
        if p["ratPrev"]:
            lo, pr = RATING_ORDER.get(p["ratLast"]), RATING_ORDER.get(p["ratPrev"])
            p["drop"] = bool(lo is not None and pr is not None and lo < pr)
        else:
            p["drop"] = None
        hits = []
        if p["inc"] is not None and p["inc"] >= TH["H1inc"]:
            hits.append("H1")
        if p["drop"] is True:
            hits.append("H2")
        if p["raise"] is not None and p["raise"] <= TH["H4"]:
            hits.append("H4")
        p["hits"] = hits
        p["score"] = len(hits)
        p["grade"] = "상" if p["score"] >= TH["top"] else ("중" if p["score"] >= TH["mid"] else "하")
        need = []
        if p["inc"] is None:
            need.append("H1 초과근무 증가: 최근 6개월 근태 부족")
        if not p["ratPrev"]:
            need.append(f"H2 평가: 기준일 전 확정 평가가 {len(rv)}번뿐")
        if p["raise"] is None:
            need.append("H4 인상률: 입사 후 인상 이력 없음")
        p["needList"] = need
        people.append(p)

    with_drop = [p for p in people if p["drop"] is not None]
    company = {
        "ot3": avg([p["ot3"] for p in people if p["ot3"] is not None]),
        "inc": avg([p["inc"] for p in people if p["inc"] is not None]),
        "dropRatio": (sum(1 for p in with_drop if p["drop"]) / len(with_drop)) if with_drop else None,
        "raise": avg([p["raise"] for p in people if p["raise"] is not None]),
        "monthly": [avg([p["monthly"][i] for p in people if p["monthly"][i] is not None]) for i in range(len(months12))],
    }
    return {"people": people, "company": company, "months12": months12, "removed": removed, "latestMonth": latest_month}


# ---------- 4. 대조: 다시 계산한 묶음이 결과 엑셀과 같은가 ----------
def reconcile(res_people, src_people):
    key = lambda p: f"{p['team']}|{p['grade']}|{p['score']}|{','.join(p['hits'])}"
    a, b = {}, {}
    for p in res_people:
        a[key(p)] = a.get(key(p), 0) + 1
    for p in src_people:
        b[key(p)] = b.get(key(p), 0) + 1
    diff = sum(abs(a.get(k, 0) - b.get(k, 0)) for k in set(a) | set(b))
    return {"ok": len(res_people) == len(src_people) and diff == 0, "diff": diff,
            "nRes": len(res_people), "nSrc": len(src_people)}


def why_text(p, TH):
    w = []
    if "H1" in p["hits"]:
        w.append(f"최근 3개월 월평균 야근 {r1(p['ot3'])}시간, 그 전 3개월 {r1(p['otPrior'])}시간보다 +{r1(p['inc'])}시간(기준 +{TH['H1inc']}시간 이상)")
    if "H2" in p["hits"]:
        w.append(f"평가 {p['ratPrev']}→{p['ratLast']}")
    if "H4" in p["hits"]:
        w.append(f"최근 인상률 {r1(p['raise'])}%(기준 {TH['H4']}% 이하)")
    return "; ".join(w)


def embed(template, data):
    js = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    js = (js.replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
            .replace("\u2028", "\\u2028").replace("\u2029", "\\u2029"))
    if MARKER not in template:
        fail("템플릿에서 데이터 자리를 찾지 못했습니다.")
    return template.replace(MARKER, f'<script id="dash-data" type="application/json">{js}</script>', 1)


def main():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    ap = argparse.ArgumentParser(description="hr-risk 결과로 퇴직 위험 대시보드 HTML 두 개를 만든다.")
    ap.add_argument("--result", required=True, help="퇴직위험_결과_YYYYMM.xlsx (필수)")
    ap.add_argument("--source", help="같은 달 원본 인사데이터 엑셀 (선택)")
    ap.add_argument("--records", help="내부용 화면에서 내보낸 확인기록_YYYYMM.json (선택, 공유본에 상태만 넣음)")
    ap.add_argument("--thresholds", help="hr-risk의 thresholds.md 경로 (원본을 쓸 때 필요)")
    ap.add_argument("--out", help="저장 폴더 (기본: make_dashboard/output)")
    args = ap.parse_args()

    result_file = Path(args.result).resolve()
    if not result_file.exists():
        fail(f"결과 엑셀이 없습니다: {result_file}")
    out_dir = Path(args.out).resolve() if args.out else ROOT / "output"
    out_dir.mkdir(parents=True, exist_ok=True)

    R = read_result(result_file)
    notes = []
    company = months12 = src_info = None
    has_source = False

    if args.source:
        src_file = Path(args.source).resolve()
        if not src_file.exists():
            fail(f"원본 인사데이터가 없습니다: {src_file}")
        TH = read_thresholds(args.thresholds or DEFAULT_THRESHOLDS)
        if not TH:
            fail("thresholds.md에 정해진 기준값이 없어 원본에서 같은 점수를 다시 이을 수 없습니다. "
                 "--thresholds로 경로를 주거나, --source 없이 결과 엑셀만으로 만들 수 있습니다.")
        if "error" in TH:
            fail(TH["error"])
        S = read_source(src_file, R["asOf"], TH)
        rc = reconcile(R["people"], S["people"])
        if not rc["ok"]:
            fail(f"원본에서 다시 계산한 결과가 결과 엑셀과 다릅니다(결과 {rc['nRes']}명 / 원본 {rc['nSrc']}명, "
                 f"다른 묶음 {rc['diff']}건). 기준값이 바뀌었거나 다른 파일일 수 있습니다. "
                 "--source 없이 결과 엑셀만으로 만들 수 있습니다.")
        has_source = True
        company, months12 = S["company"], S["months12"]
        src_info = {"removed": S["removed"], "latestMonth": S["latestMonth"], "reconciled": rc["nRes"]}
        people = [{
            "key": p["id"], "id": p["id"], "name": p["name"], "team": p["team"], "grade": p["grade"],
            "score": p["score"], "hits": p["hits"], "ot3": p["ot3"], "otPrior": p["otPrior"], "inc": p["inc"],
            "ratPrev": p["ratPrev"], "ratLast": p["ratLast"], "ratCount": p["ratCount"], "drop": p["drop"],
            "raise": p["raise"], "monthly": p["monthly"], "why": why_text(p, TH) or "걸린 가설 없음",
            "need": "; ".join(p["needList"]),
            "hr": " / ".join(R["hrText"][h] for h in p["hits"] if h in R["hrText"]),
        } for p in S["people"]]
        notes.append(f"원본에서 같은 기준으로 다시 계산해 결과 엑셀과 {rc['nRes']}명 모두 대조함(점수·등급은 결과 엑셀과 같음)")
    else:
        people = [{
            "key": p["anon"], "id": None, "name": None, "team": p["team"], "grade": p["grade"], "score": p["score"],
            "hits": p["hits"], "why": p["why"] or "걸린 가설 없음", "need": p["need"], "hr": p["hr"],
        } for p in R["people"]]
        notes.append("원본 인사데이터 없이 결과 엑셀만으로 만듦")

    m = re.search(r"\((\d+)~(\d+)\)", R["scoreHeader"] or "")
    score_max = int(m.group(2)) if m else max((p["score"] for p in people), default=0)

    base = {
        "asOf": R["asOf"], "generatedAt": date.today().isoformat(), "hasSource": has_source, "scoreMax": score_max,
        "company": company, "months12": months12, "criteria": R["criteria"], "srcInfo": src_info, "notes": notes,
    }
    template = (ROOT / "assets" / "dashboard_template.html").read_text(encoding="utf-8")

    # 내부용
    internal = dict(base, mode="internal", people=people)
    (out_dir / "dashboard.html").write_text(embed(template, internal), encoding="utf-8")

    # 공유용: 이름·사번 제거, 가명은 매번 새로 섞음, 5명 미만 팀은 '소규모 팀'
    snapshot = None
    if args.records:
        rec = json.loads(Path(args.records).read_text(encoding="utf-8"))
        if rec.get("asOf") != R["asOf"]:
            fail(f"확인 기록의 기준일({rec.get('asOf')})이 결과 엑셀 기준일({R['asOf']})과 다릅니다.")
        snapshot = {str(x.get("key")): x.get("status") for x in rec.get("records", [])}
    team_size = {}
    for p in people:
        team_size[p["team"]] = team_size.get(p["team"], 0) + 1
    shuffled = [dict(p) for p in people]
    random.SystemRandom().shuffle(shuffled)
    shared = []
    for i, p in enumerate(shuffled):
        o = dict(p)
        o["status"] = (snapshot.get(p["key"]) or "미확인") if snapshot is not None else None
        o["key"] = f"P-{i + 1:03d}"
        o["team"] = "소규모 팀" if team_size[p["team"]] < 5 else p["team"]
        o.pop("id", None)
        o.pop("name", None)
        shared.append(o)
    share = dict(base, mode="share", people=shared, statusSnapshot=snapshot is not None)
    (out_dir / "dashboard_share.html").write_text(embed(template, share), encoding="utf-8")

    cnt = lambda g: sum(1 for p in people if p["grade"] == g)
    print(f"만듦: {out_dir / 'dashboard.html'}")
    print(f"만듦: {out_dir / 'dashboard_share.html'}")
    print(f"- 기준일 {R['asOf']}, {len(people)}명 (상 {cnt('상')} / 중 {cnt('중')} / 하 {cnt('하')})")
    for n in notes:
        print("- " + n)
    if snapshot is not None:
        print("- 공유본에 확인 상태(그 시점 값)만 넣음")
    if has_source:
        print("- dashboard.html에는 이름·사번이 들어 있습니다. HR 담당자만 접근하는 곳에 두세요.")


if __name__ == "__main__":
    main()
