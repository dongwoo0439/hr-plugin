# -*- coding: utf-8 -*-
"""make_dashboard: hr-risk 결과 엑셀 → 단일 HTML 대시보드 2개(내부용·공유용).

사용법 (make_dashboard 폴더 기준):
    python scripts/build_dashboard.py [--work 작업폴더] [--result 결과.xlsx] [--source 원본.xlsx]
                                      [--map 대응표.xlsx] [--out 출력폴더]
인자를 빼면 작업폴더(= make_dashboard의 상위 폴더)와 make_dashboard/input/에서 자동으로 찾는다.
점수·등급은 결과 엑셀 값을 그대로 쓰며 다시 계산하지 않는다.
"""
import argparse, collections, datetime as dt, glob, json, os, re, sys
from statistics import mean
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(HERE)
TEMPLATE = os.path.join(SKILL_DIR, "templates", "dashboard.html.tmpl")
RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}
STATUSES = ["미확인", "면담 예정", "면담 완료", "조치 중", "종결"]


# ---------------------------------------------------------------- 공통
def D(x):
    if x is None:
        return None
    if isinstance(x, dt.datetime):
        return x.date()
    if isinstance(x, dt.date):
        return x
    s = str(x).strip()
    if re.fullmatch(r"\d{4}-\d{2}", s):
        return dt.date(int(s[:4]), int(s[5:]), 1)
    return dt.date.fromisoformat(s[:10])


def rows(wb, name):
    return [list(r) for r in wb[name].iter_rows(values_only=True)]


def table(wb, name):
    r = rows(wb, name)
    out = []
    for v in r[1:]:
        d = dict(zip(r[0], v))
        if d.get("employee_id") is not None:
            d["employee_id"] = str(d["employee_id"])
        out.append(d)
    return out


def month_add(d, n):
    y, m = d.year, d.month + n
    while m <= 0:
        m += 12; y -= 1
    while m > 12:
        m -= 12; y += 1
    return dt.date(y, m, 1)


def clean(v):
    if isinstance(v, float):
        return round(v, 3)
    if isinstance(v, (dt.date, dt.datetime)):
        return D(v).isoformat()
    return v


# ---------------------------------------------------------------- 입력 찾기
RESULT_PATTERNS = [
    (re.compile(r"퇴직위험_결과_(\d{4})(\d{2})\.xlsx$"), lambda m: dt.date(int(m[1]), int(m[2]), 1)),
    (re.compile(r"HR리스크_(\d{4})-(\d{2})-01\.xlsx$"), lambda m: dt.date(int(m[1]), int(m[2]), 1)),
]


def name_date(path):
    base = os.path.basename(path)
    for pat, fn in RESULT_PATTERNS:
        m = pat.search(base)
        if m:
            return fn(m)
    return None


def find_result(work):
    cands = [p for p in glob.glob(os.path.join(work, "*.xlsx")) if name_date(p)]
    if not cands:
        sys.exit("결과 엑셀을 찾지 못했습니다 (퇴직위험_결과_YYYYMM.xlsx 또는 HR리스크_YYYY-MM-01.xlsx).")
    return max(cands, key=name_date)


def find_source(work, base):
    found = None
    for p in sorted(glob.glob(os.path.join(work, "*.xlsx"))):
        if name_date(p) or os.path.basename(p).startswith("~$"):
            continue
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        except Exception:
            continue
        if "개요" in wb.sheetnames and "v_employees_current" in wb.sheetnames:
            info = {r[0]: r[1] for r in rows(wb, "개요")[1:] if r and r[0]}
            if D(info.get("기준일")) == base - dt.timedelta(days=1):
                return p          # 같은 달 원본이 있으면 그것을 쓴다
            found = found or p    # 없으면 첫 원본을 넘겨 기준일 불일치로 멈추게 한다
    return found


# ---------------------------------------------------------------- 결과 엑셀
def read_result(path, log):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    need = ["위험등급표", "조직등급표", "판단근거", "데이터점검"]
    miss = [s for s in need if s not in wb.sheetnames]
    if miss:
        sys.exit(f"결과 엑셀에 시트가 없습니다: {miss}")
    # 기준일: 데이터점검의 "분석 기준일 YYYY-MM-DD" 문장
    base = None
    for r in rows(wb, "데이터점검"):
        for c in r:
            m = re.search(r"분석 기준일 (\d{4}-\d{2}-\d{2})", str(c or ""))
            if m:
                base = D(m[1])
    nd = name_date(path)
    if base is None:
        base = nd
        log.append(f"데이터점검 시트에서 기준일 문장을 찾지 못해 파일 이름의 연월({nd})을 사용")
    elif nd and (nd.year, nd.month) != (base.year, base.month):
        log.append(f"파일 이름 연월({nd:%Y-%m})과 시트 기준일({base})이 달라 시트 기준일을 사용")
    log.append(f"결과 엑셀: {os.path.basename(path)} · 분석 기준일 {base}")

    rr = rows(wb, "위험등급표")
    h = next(i for i, r in enumerate(rr) if r and r[0] == "익명ID")
    notes = [r[0] for r in rr[:h] if r and r[0]]
    hdr = rr[h]
    idx = {k: hdr.index(k) for k in hdr if k}
    emps = []
    for r in rr[h + 1:]:
        if not r or not r[0]:
            continue
        g = lambda k: r[idx[k]] if k in idx else None
        emps.append(dict(aid=g("익명ID"), div=g("본부"), team=g("팀"), fam=g("직군"), lvl=g("직급"),
                         grade=g("등급"), score=g("점수"),
                         top=[t.strip() for t in str(g("판단 근거(상위 3개)") or "").split(",")
                              if t.strip() and t.strip() != "해당 요인 없음"],
                         action=g("권장 조치"), flags=g("특이 표시")))

    org_rows = rows(wb, "조직등급표")
    oh = org_rows[0]
    orgs = [dict(zip(oh, [clean(v) for v in r])) for r in org_rows[1:] if r and r[0]]

    jr = rows(wb, "판단근거")
    jh = next(i for i, r in enumerate(jr) if r and r[0] == "요인")
    rules = [str(r[0]) for r in jr[:jh] if r and r[0] and r[0] not in notes]
    factors = [dict(zip(jr[jh], [clean(v) for v in r])) for r in jr[jh + 1:] if r and r[0]]

    dc = [[clean(v) for v in r if v is not None] for r in rows(wb, "데이터점검")]
    dc = [r for r in dc if r]
    val = [[clean(v) for v in r if v is not None] for r in rows(wb, "검증")] if "검증" in wb.sheetnames else None
    if val is not None:
        val = [r for r in val if r]
    return base, notes, emps, orgs, rules, factors, dc, val


# ---------------------------------------------------------------- 원본
def read_source(path, base, log):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    info = {r[0]: r[1] for r in rows(wb, "개요")[1:] if r and r[0]}
    sbase = D(info.get("기준일"))
    if sbase != base - dt.timedelta(days=1):
        # 기준일 불일치: 서로 다른 달 데이터가 한 화면에 섞이지 않도록 아무 파일도 만들지 않고 멈춘다
        sys.exit(f"[기준일 불일치] 원본 인사데이터 {os.path.basename(path)}의 기준일({sbase})이 "
                 f"결과 엑셀 분석 기준일({base})의 전날({base - dt.timedelta(days=1)})과 다릅니다. "
                 "혼선을 막기 위해 대시보드를 만들지 않았습니다. 같은 달 원본으로 바꾸거나, "
                 "원본 없이 만들려면 --no-source를 붙여 다시 실행하세요.")
    cut = sbase
    emp = table(wb, "v_employees_current")
    att = collections.defaultdict(dict)
    removed = 0
    for r in table(wb, "v_attendance_monthly"):
        m = D(r["pay_month"])
        if m > cut:
            removed += 1
            continue
        att[r["employee_id"]][m] = r["overtime_hours"] or 0
    raise_ = {}
    for r in sorted(table(wb, "hr_compensation_history"), key=lambda r: D(r["effective_from"])):
        if D(r["effective_from"]) <= cut and r["change_pct"] is not None:
            raise_[r["employee_id"]] = r["change_pct"]
    log.append(f"원본: {os.path.basename(path)} · 기준일 {sbase} (결과 기준일 전날과 일치) · 근태 기준일 이후 {removed}건 제외")
    months = [month_add(base, -k) for k in range(12, 0, -1)]
    rec = months[-3:]
    per = {}
    for e in emp:
        i = e["employee_id"]
        a = att.get(i, {})
        r3 = [a[m] for m in rec if m in a]
        per[i] = dict(
            name=e.get("name"), div=e["division_name"], team=e["org_unit_name"],
            ot=round(mean(r3), 1) if r3 else None, otn=len(r3),
            rating=e.get("last_rating"), raise_=raise_.get(i),
            series={m: a[m] for m in months if m in a})
    return dict(per=per, months=months, cut=cut), None


def read_map(path, base, aids, log):
    if not path or not os.path.exists(path):
        return None, "익명ID와 사번을 잇는 대응표가 없어 개인 지표·메모를 쓸 수 없습니다."
    m = re.search(r"(\d{4}-\d{2}-\d{2})", os.path.basename(path))
    if not m or D(m[1]) != base:
        return None, f"대응표 날짜({m[1] if m else '없음'})가 결과 기준일({base})과 달라 쓰지 않았습니다."
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rr = rows(wb, wb.sheetnames[0])
    h = next(i for i, r in enumerate(rr) if r and r[0] == "익명ID")
    mp = {r[0]: str(r[1]) for r in rr[h + 1:] if r and r[0]}
    if set(mp) != set(aids):
        return None, "대응표의 익명ID 목록이 결과 엑셀과 달라(다른 달 대응표일 수 있음) 쓰지 않았습니다."
    log.append(f"대응표: {os.path.basename(path)} · {len(mp)}명 · 결과 엑셀 익명ID와 일치")
    return mp, None


# ---------------------------------------------------------------- 조립
def build(args):
    work = os.path.abspath(args.work or os.path.dirname(SKILL_DIR))
    log = []
    result = args.result or find_result(work)
    base, notes, emps, orgs, rules, factors, dc, val = read_result(result, log)

    src_path = args.source or find_source(work, base)
    src, src_reason = (None, "같은 달 원본 인사데이터가 없어 표시할 수 없습니다. 결과 엑셀에는 개인정보 규칙상 원값이 없습니다.")
    if src_path and os.path.exists(src_path):
        src, src_reason = read_source(src_path, base, log)
    if src_reason:
        log.append("원본 미사용: " + src_reason)

    # 작업 폴더의 make_dashboard/ 아래를 기준으로 한다 (스킬이 다른 곳에 설치돼 있어도 같은 위치)
    proj = os.path.join(work, "make_dashboard")
    map_path = args.map or os.path.join(proj, "input", f"익명ID_대응표_{base.isoformat()}.xlsx")
    mp, map_reason = read_map(map_path, base, [e["aid"] for e in emps], log)
    if map_reason:
        log.append("대응표 미사용: " + map_reason)

    # 회사 평균: 원본 기준일 재직자 전체
    avg = None
    if src:
        P = list(src["per"].values())
        ots = [p["ot"] for p in P if p["ot"] is not None]
        rts = [RATING[p["rating"]] for p in P if p["rating"] in RATING]
        rss = [p["raise_"] for p in P if p["raise_"] is not None]
        avg = dict(n=len(P), ot=round(mean(ots), 1), rating=round(mean(rts), 2), raise_=round(mean(rss), 2))

    # 직원 행 (점수·등급은 결과 엑셀 그대로)
    for e in emps:
        sab = mp.get(e["aid"]) if mp else None
        p = src["per"].get(sab) if (src and sab) else None
        e["sab"] = sab
        e["name"] = p["name"] if p else None
        e["ot"] = p["ot"] if p else None
        e["otn"] = p["otn"] if p else None
        e["rating"] = p["rating"] if p else None
        e["raise"] = p["raise_"] if p else None

    # 팀 지표 (원본 전체 인원 기준, 대응표 없어도 계산 가능)
    team_metrics, trend = {}, None
    if src:
        byteam = collections.defaultdict(list)
        for p in src["per"].values():
            byteam[p["team"]].append(p)
        for t, ps in byteam.items():
            ots = [p["ot"] for p in ps if p["ot"] is not None]
            rts = [RATING[p["rating"]] for p in ps if p["rating"] in RATING]
            rss = [p["raise_"] for p in ps if p["raise_"] is not None]
            masked = len(ps) < 5
            team_metrics[t] = dict(n=len(ps), masked=masked,
                                   ot=None if masked or not ots else round(mean(ots), 1),
                                   rating=None if masked or not rts else round(mean(rts), 2),
                                   raise_=None if masked or not rss else round(mean(rss), 2))
        months = src["months"]
        series = {}
        for t, ps in byteam.items():
            if len(ps) < 5:
                continue
            series[t] = [round(mean([p["series"][m] for p in ps if m in p["series"]]), 1)
                         if any(m in p["series"] for p in ps) else None for m in months]
        allp = list(src["per"].values())
        comp = [round(mean([p["series"][m] for p in allp if m in p["series"]]), 1) for m in months]
        trend = dict(months=[m.strftime("%Y-%m") for m in months], teams=series, company=comp)

    team_n = collections.Counter(e["team"] for e in emps)
    org_out = []
    for o in orgs:
        t = o.get("팀")
        tm = team_metrics.get(t, {})
        org_out.append(dict(div=o.get("본부"), team=t, n=o.get("인원"), hi=o.get("상 등급 비율"),
                            avgScore=o.get("평균 점수"), grade=o.get("조직 등급"),
                            masked=(o.get("인원") or team_n.get(t, 0)) < 5,
                            ot=tm.get("ot"), rating=tm.get("rating"), raise_=tm.get("raise_"),
                            sv={k.replace("설문 ", ""): o.get(k) for k in ("설문 워라밸", "설문 관리자", "설문 성장")}))

    meta = dict(base=base.isoformat(), cut=(base - dt.timedelta(days=1)).isoformat(),
                ym=base.strftime("%Y%m"), total=len(emps),
                generated=dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                resultFile=os.path.basename(result),
                hasSource=bool(src), srcReason=src_reason,
                hasMap=bool(mp), mapReason=map_reason,
                trendMonths=trend["months"] if trend else None)
    common = dict(meta=meta, notes=notes, avg=avg, orgs=org_out, trend=trend, rules=rules,
                  factors=factors, validation=val, datacheck=dc, statuses=STATUSES)

    out_dir = args.out or os.path.join(proj, "output", base.strftime("%Y%m"))
    os.makedirs(out_dir, exist_ok=True)
    tmpl = open(TEMPLATE, encoding="utf-8").read()

    # 내부용
    internal_emps = [dict(e, disp=(e["name"] or e["aid"]), key=e["sab"]) for e in emps]
    internal = dict(common, mode="internal", emps=internal_emps)
    write(tmpl, internal, os.path.join(out_dir, "dashboard.html"), "HR 퇴직 위험 대시보드 (HR 내부용)")

    # 공유용: 직원별 행을 넣지 않는다. 필터·집계에 필요한 본부·팀·등급만 남기고(5명 미만 팀은 본부로 합침),
    # 익명ID·점수·근거·지표·반례처럼 개인을 가리킬 수 있는 값은 데이터에서도 뺀다.
    tsize = collections.Counter(e["team"] for e in emps)
    share_emps = [dict(div=e["div"], team=e["team"] if tsize[e["team"]] >= 5 else f"{e['div']} 기타(5명 미만 팀 합산)",
                       grade=e["grade"]) for e in emps]
    share_val = [r for r in (val or []) if not re.search(r"R-\d{3}", " ".join(map(str, r)))] if val is not None else None
    share_meta = dict(meta, hasMap=bool(mp), mapReason=map_reason)
    share = dict(common, meta=share_meta, mode="share", emps=share_emps, validation=share_val)
    share_path = os.path.join(out_dir, "dashboard_share.html")
    html = write(tmpl, share, None, "HR 퇴직 위험 대시보드 (공유용 · 팀 집계)")

    # 공유본 식별 정보 검사
    ids, names = set(), set()
    if src:
        for i, p in src["per"].items():
            ids.add(i)
            if p["name"]:
                names.add(p["name"])
    if mp:
        ids |= set(mp.values())
    text = html
    hits = [i for i in ids if i in text] + [n for n in names if n in text]
    seven = re.findall(r"(?<![\d.])\d{7}(?![\d.])", text)
    rids = re.findall(r"R-\d{3}", text)  # 익명ID도 공유본에는 없어야 한다
    hits += rids[:5]
    ok = not hits and not seven
    age = (dt.date.today() - base).days
    if age > 90:
        log.append(f"주의: 분석 기준일에서 {age}일 지나 예측 구간(90일)이 끝난 결과입니다. 대시보드에 경고가 표시되며, 최신 데이터로 hr-risk 재실행을 권합니다.")
    if ok:
        open(share_path, "w", encoding="utf-8").write(html)
    log.append(f"공유본 식별 정보 검사: 사번 {len(ids)}개·이름 {len(names)}개·7자리 숫자 대조 → "
               + ("발견 0건, 통과" if ok else f"발견 {len(hits) + len(seven)}건, 저장 안 함"))
    ext = re.findall(r"<(?:script|link)[^>]+(?:src|href)=\"https?:", open(os.path.join(out_dir, "dashboard.html"), encoding="utf-8").read() + html)
    log.append(f"외부 URL 참조(script·link): {len(ext)}개")

    with open(os.path.join(out_dir, "점검기록.md"), "w", encoding="utf-8") as f:
        f.write(f"# 대시보드 생성 점검기록 ({meta['generated']})\n\n")
        f.write("\n".join(f"- {l}" for l in log) + "\n")
        f.write(f"\n- 출력: dashboard.html{'' if not ok else ', dashboard_share.html'}\n")
    print("\n".join(log))
    print("OUT", out_dir)
    if not ok:
        sys.exit("공유본에서 식별 정보가 발견되어 dashboard_share.html을 저장하지 않았습니다.")


def write(tmpl, data, path, title):
    blob = json.dumps(data, ensure_ascii=False, default=clean).replace("</", "<\\/")
    html = tmpl.replace("__TITLE__", title).replace("__DATA__", blob)
    if path:
        open(path, "w", encoding="utf-8").write(html)
    return html


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    for a in ("--work", "--result", "--source", "--map", "--out"):
        ap.add_argument(a)
    ap.add_argument("--no-source", action="store_true", help="원본 없이 생성(점검용)")
    ap.add_argument("--no-map", action="store_true", help="대응표 없이 생성(점검용)")
    a = ap.parse_args()
    if a.no_source:
        a.source = os.devnull + ".none"
    if a.no_map:
        a.map = os.devnull + ".none"
    build(a)
