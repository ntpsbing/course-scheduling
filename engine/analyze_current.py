"""第 1 期：唯讀分析現行課表 → 灰階 Excel 白話報告。

只「讀」《課表系統_主資料庫》匯出的資料，不改任何一格。
真實資料（老師姓名）只放在執行者的暫存區或 Bing 的雲端，**不要把輸入檔或輸出檔放進這個 repo**。

輸入（擇一）：
  1. 主資料庫下載成 Excel（檔案 → 下載 → Microsoft Excel），需有「課表資料」「課表資料_班級」兩個分頁
  2. 兩個 JSON 檔（Google Sheets API 讀出的 {"values": [[...]]}）：課表資料.json、課表資料_班級.json

用法：
  python engine/analyze_current.py 主資料庫.xlsx  輸出報告.xlsx
  python engine/analyze_current.py 課表資料.json 課表資料_班級.json 輸出報告.xlsx

產出分頁：
  0 白話報告｜1 科任節數與課表指標｜2 導師公平紀錄｜3 課程計畫節數草稿｜4 老師專長草稿｜5 課表資料問題
指標定義都寫在各分頁第一列下方的說明；「暫定分數」只是先看趨勢用，第 3 期老師投票後換成正式評分。
"""
import json
import re
import sys
from collections import Counter, defaultdict

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

WD = {"星期一": 1, "星期二": 2, "星期三": 3, "星期四": 4, "星期五": 5}
DN = "一二三四五"
# 學校作息：每天上午 1～4 節；下午 5～7 節只有星期一、二、四、五（星期三下午全校不上課）
HALVES = [(d, "上") for d in range(1, 6)] + [(d, "下") for d in (1, 2, 4, 5)]
LANG = {"閩南語", "客語", "原住民語", "新住民語"}       # 本土語兼課：不算進「2 種科目」
# 同一個科目的不同叫法 → 算成同一種專長（例：小小世界通是校訂英語課）
MERGE = {"小小世界通": "英語", "小小世界通英語": "英語", "生活(音)": "音樂", "生活(美)": "視覺",
         "表演/視覺": "視覺", "雙語表演": "表演", "專業課程協同": "專業課程"}
FULLTIME = 15        # 每週 15 節以上才算「專任科任」，列入排名比較；以下多半是兼行政減授


def half(p):
    return "上" if p <= 4 else "下"


def band(g):
    return "低" if g <= 2 else ("中" if g <= 4 else "高")


def norm_subj(s):
    s = re.sub(r"\s+", "", str(s or ""))
    ov = "(超)" in s or "（超）" in s
    return s.replace("(超)", "").replace("（超）", "").replace("(校訂)", ""), ov


def period(s):
    return int(re.sub(r"\D", "", str(s)) or 0)


def cls_code(c):        # 「6年2班」→「602」
    g, n = re.match(r"(\d)年(\d+)班", c).groups()
    return g + "%02d" % int(n)


# ───────────── 讀資料 ─────────────
def load(args):
    if args[0].endswith(".xlsx"):
        wb = load_workbook(args[0], read_only=True, data_only=True)
        rows = lambda name: [[("" if v is None else str(v)) for v in r] for r in wb[name].iter_rows(values_only=True)]
        return rows("課表資料")[1:], rows("課表資料_班級")[1:]
    return json.load(open(args[0]))["values"][1:], json.load(open(args[1]))["values"][1:]


def parse(t_rows, c_rows):
    CL, TS = [], []
    for r in c_rows:
        r = list(r) + [""] * 5
        if not r[0] or r[1] not in WD:
            continue
        s, ov = norm_subj(r[4])
        CL.append(dict(cls=cls_code(r[0]), d=WD[r[1]], p=period(r[2]), t=r[3].strip(), s=s, ov=ov))
    for r in t_rows:
        r = list(r) + [""] * 6
        m = re.match(r"^(\d)(\d{2})(.*)$", re.sub(r"\s+", "", r[4]))
        if not m or r[2] not in WD:
            continue
        s, ov = norm_subj(m.group(3))
        TS.append(dict(t=r[1].strip(), cls=m.group(1) + m.group(2), d=WD[r[2]], p=period(r[3]), s=s, ov=ov, room=r[5].strip()))
    # 導師＝這班國語、數學上最多節的老師
    hr = {}
    for c in sorted({x["cls"] for x in CL}):
        cnt = Counter(x["t"] for x in CL if x["cls"] == c and x["s"] in ("國語", "數學"))
        if cnt:
            hr[c] = cnt.most_common(1)[0][0]
    return CL, TS, hr


# ───────────── 分析 ─────────────
def teacher_metrics(TS, hr):
    byT = defaultdict(list)
    for x in TS:
        byT[x["t"]].append(x)
    out = []
    for t, L in byT.items():
        slots = {}
        for x in L:
            slots.setdefault((x["d"], x["p"]), []).append(x)
        per_day = {d: sorted(p for (dd, p) in slots if dd == d) for d in range(1, 6)}
        free_half = [f"{DN[d-1]}{h}" for d, h in HALVES if not any(half(p) == h for p in per_day[d])]
        gaps = maxrun = heavy = run4 = 0
        for d, ps in per_day.items():
            heavy += len(ps) >= 6
            for h in ("上", "下"):
                q = [p for p in ps if half(p) == h]
                if q:
                    gaps += (q[-1] - q[0] + 1) - len(q)
            run, prev, best = 0, None, 0
            for p in ps:
                run = run + 1 if prev is not None and p == prev + 1 and not (prev == 4 and p == 5) else 1
                prev, best = p, max(best, run)
            maxrun = max(maxrun, best)
            run4 += best >= 4
        subj, bands, rooms = Counter(), Counter(), Counter()
        for x in L:
            subj[x["s"]] += 1
            bands[band(int(x["cls"][0]))] += 1
            rooms[x["room"] or "（空白）"] += 1
        merged = Counter()
        for s, n in subj.items():
            merged[MERGE.get(s, s)] += n
        core = [s for s in merged if s not in LANG] or list(merged)
        teaches_high = bands.get("高", 0) > 0
        fri_pm = sum(1 for p in per_day[5] if p >= 5)
        n = len(slots)
        score = None
        if n >= FULLTIME:
            score = 60 + 5 * min(len(free_half), 4) - 5 * heavy - 3 * gaps - 3 * run4 + (5 if teaches_high and fri_pm == 0 else 0)
        out.append(dict(name=t, hr_cls=next((c for c, v in hr.items() if v == t), ""), n=n,
                        ov=sum(1 for v in slots.values() if any(y["ov"] for y in v)),
                        per_day=[len(per_day[d]) for d in range(1, 6)], free_half=free_half, fri_pm=fri_pm,
                        teaches_high=teaches_high, first=sum(1 for d in per_day if 1 in per_day[d]),
                        seventh=sum(1 for d in per_day if 7 in per_day[d]), gaps=gaps, heavy=heavy, run4=run4,
                        subj=subj, merged=merged, n_subj=len(core), bands=bands, rooms=rooms, score=score))
    out.sort(key=lambda r: (-r["n"], r["name"]))
    return out


def homeroom_metrics(CL, TS, hr):
    TSslot = defaultdict(set)
    for x in TS:
        TSslot[x["t"]].add((x["d"], x["p"]))
    out = []
    for c in sorted(hr, key=lambda c: (int(c[0]), int(c[1:]))):
        me, L = hr[c], [x for x in CL if x["cls"] == c]
        own = [x for x in L if x["t"] == me]
        oth = [x for x in L if x["t"] != me]
        outside = TSslot.get(me, set()) - {(x["d"], x["p"]) for x in own}
        busy = {(x["d"], x["p"]) for x in own} | outside
        halves = sorted({(x["d"], half(x["p"])) for x in L})
        free = [f"{DN[d-1]}{h}" for d, h in halves
                if not any((d, p) in busy for p in (range(1, 5) if h == "上" else range(5, 8)))]
        fri = [x for x in L if x["d"] == 5 and x["p"] >= 5]
        fri_free = None if not fri else not any((5, p) in busy for p in (5, 6, 7))
        first_free = sum(1 for d in range(1, 6) if any(x["d"] == d and x["p"] == 1 for x in L) and (d, 1) not in busy)
        out.append(dict(cls=c, name=me, total=len(L), own=len(own), outside=len(outside), kr=len(oth),
                        own_subj=Counter(x["s"] for x in own), kr_subj=Counter(x["s"] for x in oth),
                        free_half=free, fri_free=fri_free, first_free=first_free))
    # 和同年級平均比：導師自己上的節數多幾節（多＝科任節數少）
    for g in range(1, 7):
        rows = [r for r in out if r["cls"][0] == str(g)]
        if rows:
            avg = sum(r["own"] + r["outside"] for r in rows) / len(rows)
            for r in rows:
                r["vs_avg"] = round(r["own"] + r["outside"] - avg, 1)
                r["score"] = 60 + 5 * len(r["free_half"]) + (5 if r["fri_free"] else 0) + 2 * r["first_free"]   # 導師自己多上是自願的（12/4 Bing 確認），不扣分
    return out


def course_plan(CL, hr):
    plan = {}
    for g in range(1, 7):
        cs = [c for c in hr if c[0] == str(g)]
        if not cs:
            continue
        rows = []
        for s in sorted({x["s"] for x in CL if x["cls"][0] == str(g)}):
            cnt = {c: sum(1 for x in CL if x["cls"] == c and x["s"] == s) for c in cs}
            mode = Counter(cnt.values()).most_common(1)[0][0]
            who = Counter("導師" if x["t"] == hr[x["cls"]] else "科任" for x in CL if x["cls"][0] == str(g) and x["s"] == s)
            rows.append(dict(s=s, mode=mode, odd={c: v for c, v in cnt.items() if v != mode}, hr=who["導師"], kr=who["科任"]))
        plan[g] = dict(classes=cs, rows=rows, total=Counter(sum(1 for x in CL if x["cls"] == c) for c in cs))
    return plan


def issues(CL, TS, hr):
    out = []
    where = lambda c, d, p: f"{c} 星期{DN[d-1]} 第{p}節"
    CLk = defaultdict(list)
    for x in CL:
        CLk[(x["cls"], x["d"], x["p"])].append(x)
    TSk = {(x["t"], x["cls"], x["d"], x["p"]) for x in TS}
    for k, v in CLk.items():
        if len(v) > 1:
            out.append(("高", "班級課表同一節有兩筆", where(*k), "、".join(f"{y['t']} {y['s']}" for y in v)))
    for x in CL:
        if x["t"] != hr.get(x["cls"]) and (x["t"], x["cls"], x["d"], x["p"]) not in TSk:
            out.append(("中", "只在班級課表、老師課表沒有", where(x["cls"], x["d"], x["p"]), f"{x['t']} {x['s']}"))
    label_swap = Counter()
    for x in TS:
        v = CLk.get((x["cls"], x["d"], x["p"]), [])
        if not v:
            out.append(("高", "只在老師課表、班級課表沒有", where(x["cls"], x["d"], x["p"]), f"{x['t']} {x['s']}"))
            continue
        same = [y for y in v if y["t"] == x["t"]]
        if not same:
            # 藝才班（X12 班）專業課程老師常是「協同」：老師課表記專業課程，班級課表記主課老師（12/4 Bing 確認）
            lvl = "低" if x["s"].startswith("專業課程") and x["cls"].endswith("12") else "高"
            kind = "藝才班專業課程協同：班級課表只記主課老師" if lvl == "低" else "同一節兩邊的老師、科目不一樣"
            out.append((lvl, kind, where(x["cls"], x["d"], x["p"]), f"老師課表：{x['t']} {x['s']}／班級課表：{v[0]['t']} {v[0]['s']}"))
            continue
        y = same[0]
        if MERGE.get(y["s"], y["s"]) != MERGE.get(x["s"], x["s"]) and y["s"] not in x["s"].split("/") and x["s"] not in y["s"].split("/"):
            out.append(("高", "同一節兩邊的科目不一樣", where(x["cls"], x["d"], x["p"]), f"{x['t']}：老師課表「{x['s']}」／班級課表「{y['s']}」"))
        elif y["s"] != x["s"] and not x["s"].startswith(y["s"]):
            label_swap[(x["t"], x["cls"])] += 1
        if y["ov"] != x["ov"]:
            out.append(("中", "「(超)」只標在其中一份", where(x["cls"], x["d"], x["p"]),
                        f"{x['t']} {x['s']}：老師課表{'有' if x['ov'] else '沒有'}、班級課表{'有' if y['ov'] else '沒有'}"))
    for (t, c), n in sorted(label_swap.items()):
        out.append(("低", "英語／小小世界通：兩份課表標在不同節（節數相同）", c, f"{t}：{n} 節名稱對調"))
    tb, rb = defaultdict(set), defaultdict(set)
    for x in TS:
        tb[(x["t"], x["d"], x["p"])].add(x["cls"])
        if x["room"] and x["room"] not in ("原班教室", "室外空間"):
            rb[(x["room"], x["d"], x["p"])].add(x["cls"])
    for k, v in tb.items():
        if len(v) > 1:
            out.append(("高", "同一位老師同一節排兩班", f"星期{DN[k[1]-1]} 第{k[2]}節", f"{k[0]}：{'、'.join(sorted(v))}"))
    for k, v in rb.items():
        if len(v) > 1:
            out.append(("高", "同一間專科教室同一節排兩班", f"{k[0]} 星期{DN[k[1]-1]} 第{k[2]}節", "、".join(sorted(v))))
    blank = Counter(f"{x['t']} {x['s']}" for x in TS if not x["room"])
    for k, n in blank.items():
        out.append(("低", "老師課表的「備註（教室）」空白", f"共 {n} 節", k))
    names = Counter(x["s"] for x in CL)
    for a in names:
        for b in names:
            if a < b and a.replace("技能", "知能") == b.replace("技能", "知能"):
                out.append(("中", "科目名稱打錯字（會讓班級日誌對不到科目）", f"「{a}」{names[a]} 節／「{b}」{names[b]} 節", "建議統一成多數的寫法"))
    order = {"高": 0, "中": 1, "低": 2}
    out.sort(key=lambda r: (order[r[0]], r[1]))
    return out


# ───────────── 輸出 Excel（灰階） ─────────────
THIN = Side(style="thin", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD = PatternFill("solid", fgColor="D9D9D9")
MARK = PatternFill("solid", fgColor="EDEDED")
WRAP = Alignment(vertical="top", wrap_text=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def sheet(wb, title, note, header, rows, widths, mark=None, landscape=True):
    ws = wb.create_sheet(title)
    ws.append([title])
    ws["A1"].font = Font(size=16, bold=True)
    ws.append([note])
    ws["A2"].alignment = WRAP
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(header))
    ws.row_dimensions[2].height = 15 * (1 + note.count("\n") + len(note) // 90)
    ws.append(header)
    for i, _ in enumerate(header, 1):
        c = ws.cell(row=3, column=i)
        c.font, c.fill, c.border, c.alignment = Font(bold=True), HEAD, BOX, CENTER
    for r in rows:
        ws.append(r)
        for i in range(1, len(header) + 1):
            c = ws.cell(row=ws.max_row, column=i)
            c.border, c.alignment = BOX, WRAP
            if mark and mark(r):
                c.fill = MARK
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B4"
    ws.print_title_rows = "3:3"
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def fmt_counter(c, merge=False):
    return "、".join(f"{k} {v}" for k, v in sorted(c.items(), key=lambda kv: -kv[1]))


def summary(T, H, plan, iss):
    full = [r for r in T if r["n"] >= FULLTIME]
    hi = [r for r in H if r["fri_free"] is not None]
    fri = [r for r in hi if r["fri_free"]]
    multi = [r for r in full if r["n_subj"] > 2 or len(r["bands"]) > 2]
    lines = [
        "【結論】",
        f"・全校 {len(H)} 班、科任課表上共 {len(T)} 位老師（每週 {FULLTIME} 節以上的專任科任 {len(full)} 位）。",
        f"・高年級（含藝才班有星期五下午課的班）{len(hi)} 班中，有 {len(fri)} 班的導師「星期五下午整個是科任」＝今年拿到這個好時段；明年這幾位導師的順位往後。",
        f"・同年級的導師，自己要上的節數不一樣：差距最大的年級差到 {max(max(r['own'] + r['outside'] for r in H if r['cls'][0] == str(g)) - min(r['own'] + r['outside'] for r in H if r['cls'][0] == str(g)) for g in plan)} 節（多半是導師自己上生活美勞／音樂、視覺、健康）。Bing 12/4 確認：這是導師自願，不算進公平紀錄。",
        f"・專任科任中，有 {len(multi)} 位教超過 2 種科目或 3 個年段（116 學年度規則：最多 2 種科目、2 個年段）。",
        f"・兩份課表（依老師／依班級）有 {sum(1 for i in iss if i[0] == '高')} 筆「高」優先的不一致，請先看「5 課表資料問題」。",
        "",
        "【這份報告怎麼用】",
        "1 科任節數與課表指標：每位老師今年的節數、每天幾節、空堂、整個半天沒課、星期五下午。",
        "2 導師公平紀錄：116 學年度排課「參考前一年」就用這張；第一年由現行課表反推。",
        "3 課程計畫節數草稿：每個年級每科每週幾節（從今年課表數出來），第 2 期師資試算要用；和課程計畫不同的地方請改。",
        "4 老師專長草稿：每位老師今年教的科目與年段，第 2 期算「現有老師可上節數」要用；有專長但今年沒教的請補上。",
        "5 課表資料問題：兩份課表對不上的地方，改主資料庫前先確認。",
        "",
        "【注意】",
        "・「暫定分數」只是先看趨勢；正式的「好課表」評分要第 3 期請老師投票決定。",
        "・本報告以今天主資料庫的上學期課表為準；1/21 下學期異動（視覺／雙語表演互換）尚未套用。",
        "・只讀不改：主資料庫沒有任何一格被修改。報告含老師姓名，請勿上傳到公開網站。",
    ]
    return lines


def write(T, H, plan, iss, out):
    wb = Workbook()
    ws = wb.active
    ws.title = "0 白話報告"
    ws.column_dimensions["A"].width = 95
    for i, line in enumerate(summary(T, H, plan, iss), 1):
        c = ws.cell(row=i, column=1, value=line)
        c.alignment = WRAP
        if line.startswith("【"):
            c.font = Font(size=14, bold=True)
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    sheet(wb, "1 科任節數與課表指標",
          f"來源：主資料庫「課表資料」。整個半天沒課：一週 9 個半天（星期三下午不算）中完全沒課的。空堂：同一個半天裡，課和課中間空出來的節數。"
          f"暫定分數（只有每週 {FULLTIME} 節以上的才算）＝60＋5×空半天（最多4個）−5×上6節以上的天數−3×空堂−3×有4節連上的天數＋5（教高年級但星期五下午沒課）。灰底＝教超過 2 種科目或 3 個年段。",
          ["姓名", "兼導師", "每週節數", "其中超鐘點", "一", "二", "三", "四", "五", "整個半天沒課", "星期五下午節數", "第1節天數", "第7節天數", "空堂", "上6節以上天數", "科目（節數）", "科目種類（合併同科）", "年段", "暫定分數"],
          [[r["name"], r["hr_cls"], r["n"], r["ov"], *r["per_day"], "、".join(r["free_half"]) or "—", r["fri_pm"], r["first"], r["seventh"], r["gaps"], r["heavy"],
            fmt_counter(r["subj"]), r["n_subj"], fmt_counter(r["bands"]), r["score"] if r["score"] is not None else "—"] for r in T],
          [9, 7, 7, 7, 4, 4, 4, 4, 4, 22, 8, 7, 7, 6, 8, 30, 8, 14, 8],
          mark=lambda r: r[2] >= FULLTIME and (r[16] > 2 or r[17].count("、") >= 2))
    sheet(wb, "2 導師公平紀錄",
          "來源：主資料庫「課表資料_班級」。導師自己上＝本班由導師上的節數＋到別班兼課。科任節數＝本班由別的老師上的節數（導師可以休息或處理班務）。"
          "好時段：①整個半天都是科任（只算本班有課的半天）②星期五下午整個是科任（只有高年級／有星期五下午課的班）。和同年級平均比：正數＝自己上得比同年級多。"
          "暫定分數＝60＋5×整個半天空＋5×星期五下午空＋2×第1節空的天數（導師自願多上的節數不扣分）。灰底＝今年拿到星期五下午。",
          ["班級", "導師", "本班每週節數", "導師自己上", "到別班兼課", "科任節數", "和同年級平均比", "導師自己上的科目", "科任上的科目", "整個半天都是科任", "星期五下午整個是科任", "第1節是科任的天數", "暫定分數"],
          [[r["cls"], r["name"], r["total"], r["own"], r["outside"], r["kr"], r["vs_avg"], fmt_counter(r["own_subj"]), fmt_counter(r["kr_subj"]),
            "、".join(r["free_half"]) or "—", {True: "有", False: "沒有", None: "（無此時段）"}[r["fri_free"]], r["first_free"], round(r["score"], 1)] for r in H],
          [6, 9, 7, 7, 7, 7, 8, 34, 40, 14, 10, 8, 8], mark=lambda r: r[10] == "有")
    prow = []
    for g, v in plan.items():
        for r in v["rows"]:
            odd = "、".join(f"{c}班 {n} 節" for c, n in sorted(r["odd"].items()))
            prow.append([f"{g} 年級", r["s"], r["mode"], r["hr"], r["kr"], ("科任" if r["kr"] > r["hr"] else "導師") if r["hr"] or r["kr"] else "", odd or "—", ""])
        prow.append([f"{g} 年級", "（合計）", "、".join(f"{n} 節 × {k} 班" for n, k in sorted(v["total"].items())), "", "", "", "", ""])
    sheet(wb, "3 課程計畫節數草稿",
          "從今年課表「數」出來的每班每週節數（取同年級多數班的節數）。「和多數班不同」多半是藝才班（X12 班）或特殊安排。"
          "請對照課程計畫：數字不對就直接改「每班每週節數」，在「Bing 備註」寫原因；第 2 期師資試算會用這張。",
          ["年級", "科目", "每班每週節數", "全年級導師上（節）", "全年級科任上（節）", "多半由誰上", "和多數班不同的班", "Bing 備註"],
          prow, [8, 20, 12, 10, 10, 8, 34, 24], mark=lambda r: r[1] == "（合計）", landscape=False)
    sheet(wb, "4 老師專長草稿",
          "今年課表上實際教的科目（同一科的不同叫法已合併：小小世界通→英語、生活(音)→音樂、生活(美)→視覺）。本土語兼課不算進科目種類。"
          "請補上「有專長但今年沒教」的科目，第 2 期算「現有老師可上節數」要用。灰底＝超過 2 種科目或 3 個年段（116 規則：最多 2 種、2 個年段）。",
          ["姓名", "每週節數", "專長科目（今年教，節數）", "科目種類", "年段（節數）", "年段數", "其他專長（請補）", "基本授課節數（請補）", "減授節數與原因（請補）"],
          [[r["name"], r["n"], fmt_counter(r["merged"]), r["n_subj"], fmt_counter(r["bands"]), len(r["bands"]), "", "", ""] for r in T],
          [9, 7, 34, 7, 20, 6, 18, 10, 18], mark=lambda r: r[1] >= FULLTIME and (r[3] > 2 or r[5] > 2), landscape=False)
    sheet(wb, "5 課表資料問題",
          "比對「課表資料」（依老師）和「課表資料_班級」（依班級）兩份課表。代課系統、班級日誌各讀其中一份，兩份不一致時會出現不同結果。"
          "優先：高＝可能排錯或撞課，請先確認；中＝會影響超鐘點或班級日誌；低＝名稱或備註問題。改主資料庫前先備份。",
          ["優先", "問題", "在哪裡", "內容", "確認結果（請填）"],
          [list(i) + [""] for i in iss], [6, 34, 30, 52, 16], mark=lambda r: r[0] == "高")
    wb.save(out)


def main(argv):
    if len(argv) not in (2, 3):
        print(__doc__)
        sys.exit(1)
    t_rows, c_rows = load(argv[:-1])
    CL, TS, hr = parse(t_rows, c_rows)
    T, H, plan, iss = teacher_metrics(TS, hr), homeroom_metrics(CL, TS, hr), course_plan(CL, hr), issues(CL, TS, hr)
    write(T, H, plan, iss, argv[-1])
    print("\n".join(summary(T, H, plan, iss)[:7]))
    print("已輸出：", argv[-1])


if __name__ == "__main__":
    main(sys.argv[1:])
