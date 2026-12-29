import json
import math
import re
from pathlib import Path
from datetime import datetime, timedelta, timezone

import pandas as pd

SAMPLE_EXCEL = Path("sample.xlsx")
OUTPUT = Path("data/data.json")
OUTPUT.parent.mkdir(parents=True, exist_ok=True)


def to_num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
            return None
        return float(v)
    s = str(v).strip().replace(",", "")
    if s in ("", "/", "-", "—", "nan", "None"):
        return None
    if s.startswith("="):
        return None
    s = s.replace("%", "")
    try:
        return float(s)
    except Exception:
        return None


def clean_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and math.isnan(v):
        return ""
    return str(v).strip()


def cell(rows, r, c):
    if r < 0 or r >= len(rows) or c < 0 or c >= len(rows[r]):
        return ""
    return clean_str(rows[r][c])


def row_joined(rows, r):
    if r < 0 or r >= len(rows):
        return ""
    return " ".join(clean_str(x) for x in rows[r])


def find_col_kw(header, keywords, exclude=(), start=0, end=None):
    if isinstance(keywords, str):
        keywords = [keywords]
    if end is None or end < 0:
        end = len(header) - 1
    for idx in range(max(0, start), min(len(header), end + 1)):
        s = clean_str(header[idx])
        if not s:
            continue
        if any(k in s for k in keywords) and not any(ex in s for ex in exclude):
            return idx
    return -1


def find_exact_col(header, target, start=0, end=None):
    if end is None or end < 0:
        end = len(header) - 1
    for idx in range(max(0, start), min(len(header), end + 1)):
        if clean_str(header[idx]) == target:
            return idx
    return -1


def contiguous_end(header, start):
    if start < 0 or start >= len(header):
        return start
    end = start
    while end + 1 < len(header) and clean_str(header[end + 1]) != "":
        end += 1
    return end


def parse_sheet_rows(xls, sheet_name):
    df = pd.read_excel(SAMPLE_EXCEL, sheet_name=sheet_name, header=None)
    return df.fillna("").astype(object).values.tolist()


# ===================== 小组整体工作情况 =====================
def parse_group_overall(rows, warnings):
    out = {
        "group_scores": [],
        "attendance": [],
        "full_attendance": None,
        "person_scores": [],
        "mom_table": [],
        "mom_total": None,
        "mom_month_label": "本月/上月环比",
        "daily_demand": [],
        "monthly_trend": {"abs": {}, "norm": {}},
        "work_47": [],
    }

    # 1. 小组综合得分
    hr = -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        if (
            any("小组名称" in v for v in vals)
            and any(v == "临时" or v.startswith("临时") for v in vals)
            and any(v.startswith("周期") for v in vals)
            and any(v.startswith("高频") for v in vals)
            and not any("组员" in v for v in vals)
        ):
            hr = r
            break
    if hr >= 0:
        header = [clean_str(x) for x in rows[hr]]
        c_name = find_col_kw(header, ["小组名称"])
        if c_name < 0:
            c_name = 0
        c_end = contiguous_end(header, c_name)
        c_temp = find_col_kw(header, ["临时"], start=c_name + 1, end=c_end)
        c_cycle = find_col_kw(header, ["周期"], start=c_name + 1, end=c_end)
        c_hf = find_col_kw(header, ["高频"], start=c_name + 1, end=c_end)
        for r in range(hr + 1, len(rows)):
            name = cell(rows, r, c_name)
            if not name or "个人综合得分" in name:
                break
            temp_v = to_num(cell(rows, r, c_temp)) if c_temp >= 0 else None
            cycle_v = to_num(cell(rows, r, c_cycle)) if c_cycle >= 0 else None
            hf_v = to_num(cell(rows, r, c_hf)) if c_hf >= 0 else None
            if temp_v is None and cycle_v is None and hf_v is None:
                continue
            out["group_scores"].append({
                "name": name,
                "temp": temp_v,
                "cycle": cycle_v,
                "hf": hf_v,
            })

    # 2. 小组出勤统计（兼容新版：人数 + 累计天数 + 占比，无“休假类型”/“合计”）
    hr, c_people, c_days = -1, -1, -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        if any("人数" in v for v in vals) and any(("累计天数" in v or "天数" in v) for v in vals):
            hr = r
            c_people = find_col_kw(vals, ["人数"])
            c_days = find_col_kw(vals, ["累计天数", "天数"], start=c_people + 1)
            break
    if hr >= 0:
        header = [clean_str(x) for x in rows[hr]]
        c_end = contiguous_end(header, max(0, c_people - 1))
        c_type = -1
        # 优先找“休假类型”，否则取“人数”左侧一列（如“小组出勤统计”）
        for c in range(c_people - 1, -1, -1):
            if "休假类型" in clean_str(header[c]):
                c_type = c
                break
        if c_type < 0:
            c_type = max(0, c_people - 1)
        c_ratio = find_col_kw(header, ["占比", "比例"], start=c_days + 1, end=c_end + 2)
        c_full = find_col_kw(header, ["全勤", "在岗"], start=c_days + 1, end=c_end + 2)

        temp_rows = []
        total_row = None
        found_full = None
        for r in range(hr + 1, len(rows)):
            name = cell(rows, r, c_type)
            if not name:
                # 可能出勤表右侧就是空白，结束
                break
            if "个人综合得分" in name or "个人" == name:
                break
            people = to_num(cell(rows, r, c_people))
            days = to_num(cell(rows, r, c_days))
            ratio = to_num(cell(rows, r, c_ratio)) if c_ratio >= 0 else None
            if c_full >= 0:
                fv = to_num(cell(rows, r, c_full))
                if fv is not None:
                    found_full = fv
            if people is None and days is None:
                continue
            if name == "合计":
                total_row = {
                    "name": name,
                    "people": people,
                    "days": days,
                    "ratio": ratio,
                }
            else:
                temp_rows.append({
                    "name": name,
                    "people": people,
                    "days": days,
                    "ratio": ratio,
                })

        # 计算休假合计（排除“工作日”）
        leave_rows = [x for x in temp_rows if x["name"] != "工作日" and "工作" not in x["name"]]
        if total_row is None and leave_rows:
            sum_people = sum((x["people"] or 0) for x in leave_rows)
            sum_days = sum((x["days"] or 0) for x in leave_rows)
            total_row = {
                "name": "合计",
                "people": round(sum_people, 2),
                "days": round(sum_days, 2),
                "ratio": None,
            }

        # 如果有占比列且某些项无值，可按休假总天数补算
        if total_row and total_row.get("days"):
            total_days = total_row["days"]
            for item in temp_rows:
                if item.get("ratio") is None and item.get("days") is not None:
                    item["ratio"] = round(item["days"] / total_days, 4)

        out["attendance"] = temp_rows
        if total_row:
            out["attendance"].append(total_row)
        out["full_attendance"] = found_full

    # 3. 个人综合得分
    hr = -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        if (
            any("组员" in v for v in vals)
            and any(("总分" in v or v == "合计" or "总得分" in v) for v in vals)
            and not any("需求分值" in v for v in vals)
        ):
            hr = r
            break
    if hr >= 0:
        header = [clean_str(x) for x in rows[hr]]
        c_name = find_col_kw(header, ["组员"])
        if c_name < 0:
            c_name = 0
        c_end = contiguous_end(header, c_name)
        c_temp = find_col_kw(header, ["临时"], start=c_name + 1, end=c_end)
        c_cycle = find_col_kw(header, ["周期"], start=c_name + 1, end=c_end)
        c_hf = find_col_kw(header, ["高频"], start=c_name + 1, end=c_end)
        c_total = find_col_kw(header, ["总分", "总得分", "合计"], start=c_name + 1, end=c_end)
        for r in range(hr + 1, len(rows)):
            name = cell(rows, r, c_name)
            if not name:
                break
            temp_v = to_num(cell(rows, r, c_temp)) if c_temp >= 0 else None
            cycle_v = to_num(cell(rows, r, c_cycle)) if c_cycle >= 0 else None
            hf_v = to_num(cell(rows, r, c_hf)) if c_hf >= 0 else None
            total = to_num(cell(rows, r, c_total)) if c_total >= 0 else None
            if temp_v is None and cycle_v is None and hf_v is None and total is None:
                continue
            if total is None:
                total = round((temp_v or 0) + (cycle_v or 0) + (hf_v or 0), 2)
            out["person_scores"].append({
                "name": name,
                "temp": temp_v,
                "cycle": cycle_v,
                "hf": hf_v,
                "total": total,
            })

    # 4. 月份环比表
    hr = -1
    for r in range(len(rows) - 1):
        vals = [clean_str(x) for x in rows[r]]
        subvals = [clean_str(x) for x in rows[r + 1]]
        if (
            any("组员" in v for v in vals)
            and any("台账" in v and any(k in v for k in ("临时", "周期", "高频")) for v in vals)
            and any("分值" in v for v in subvals)
        ):
            hr = r
            break
    if hr < 0:
        for r, row in enumerate(rows):
            vals = [clean_str(x) for x in row]
            if any("组员" in v for v in vals) and "环比" in row_joined(rows, r + 1):
                hr = r
                break

    for rr in range(max(0, hr - 2) if hr >= 0 else 0, min(len(rows), (hr + 4) if hr >= 0 else len(rows))):
        for v in rows[rr]:
            s = clean_str(v)
            m = re.search(r"(\d+\s*月\s*/\s*\d+\s*月)", s)
            if m:
                out["mom_month_label"] = m.group(1).replace(" ", "") + "环比"
                break
        if out["mom_month_label"] != "本月/上月环比":
            break

    if hr >= 0:
        top = [clean_str(x) for x in rows[hr]]
        sub = [clean_str(x) for x in rows[hr + 1]]
        n = max(len(top), len(sub))
        comb = []
        for i in range(n):
            t = top[i] if i < len(top) else ""
            s = sub[i] if i < len(sub) else ""
            comb.append((t + " " + s).strip())
        c_group = find_col_kw(comb, ["小组名称"])
        if c_group < 0:
            c_group = 0
        c_member = find_col_kw(comb, ["组员"])
        c_end = c_group
        while c_end + 1 < n and comb[c_end + 1] != "":
            c_end += 1
        c_remark = find_col_kw(comb, ["备注"], start=c_member + 1, end=c_end)

        score_cols = [c for c in range(c_member + 1, c_end + 1) if "分值" in comb[c] and "环比" not in comb[c]]
        temp_score = cycle_score = hf_score = -1
        for c in score_cols:
            label = comb[c]
            if "需求分值" in label:
                temp_score = c
            elif "工作分值" in label:
                top_label = ""
                for k in range(c, -1, -1):
                    if k < len(top) and top[k]:
                        top_label = top[k]
                        break
                if "周期" in top_label:
                    cycle_score = c
                elif "高频" in top_label:
                    hf_score = c
        if len(score_cols) >= 3 and (temp_score < 0 or cycle_score < 0 or hf_score < 0):
            temp_score, cycle_score, hf_score = score_cols[0], score_cols[1], score_cols[2]

        mom_cols = [c for c in range(c_member + 1, c_end + 1) if "环比" in comb[c]]
        temp_mom = cycle_mom = hf_mom = -1
        for c in mom_cols:
            top_label = ""
            for k in range(c, -1, -1):
                if k < len(top) and top[k]:
                    top_label = top[k]
                    break
            if "临时" in top_label:
                temp_mom = c
            elif "周期" in top_label:
                cycle_mom = c
            elif "高频" in top_label:
                hf_mom = c
        if len(mom_cols) >= 3 and (temp_mom < 0 or cycle_mom < 0 or hf_mom < 0):
            temp_mom, cycle_mom, hf_mom = mom_cols[0], mom_cols[1], mom_cols[2]

        started = False
        empty_streak = 0
        last_group = ""
        for r in range(hr + 2, len(rows)):
            joined = row_joined(rows, r)
            if any(k in joined for k in ("离散程度", "人均绝对得分", "人均绝对归一值")):
                break
            group = cell(rows, r, c_group)
            member = cell(rows, r, c_member)

            if "总计" in group or "总计" in member:
                out["mom_total"] = {
                    "temp_score": to_num(cell(rows, r, temp_score)) if temp_score >= 0 else None,
                    "temp_mom": to_num(cell(rows, r, temp_mom)) if temp_mom >= 0 else None,
                    "cycle_score": to_num(cell(rows, r, cycle_score)) if cycle_score >= 0 else None,
                    "cycle_mom": to_num(cell(rows, r, cycle_mom)) if cycle_mom >= 0 else None,
                    "hf_score": to_num(cell(rows, r, hf_score)) if hf_score >= 0 else None,
                    "hf_mom": to_num(cell(rows, r, hf_mom)) if hf_mom >= 0 else None,
                }
                break

            if not member:
                if started:
                    empty_streak += 1
                    if empty_streak >= 2:
                        break
                continue
            empty_streak = 0
            started = True
            if group and group != "总计":
                last_group = group
            out["mom_table"].append({
                "group": last_group,
                "member": member,
                "temp_score": to_num(cell(rows, r, temp_score)) if temp_score >= 0 else None,
                "temp_mom": to_num(cell(rows, r, temp_mom)) if temp_mom >= 0 else None,
                "cycle_score": to_num(cell(rows, r, cycle_score)) if cycle_score >= 0 else None,
                "cycle_mom": to_num(cell(rows, r, cycle_mom)) if cycle_mom >= 0 else None,
                "hf_score": to_num(cell(rows, r, hf_score)) if hf_score >= 0 else None,
                "hf_mom": to_num(cell(rows, r, hf_mom)) if hf_mom >= 0 else None,
                "note": cell(rows, r, c_remark) if c_remark >= 0 else "",
            })

    # 5. 47项工作落地执行情况
    hr, biz_cols = -1, []
    for r, row in enumerate(rows):
        cols = [c for c, v in enumerate(row) if "业务名称" in clean_str(v)]
        if cols and any(
            c + 1 < len(row) and "运行次数" in clean_str(row[c + 1]) for c in cols
        ):
            hr = r
            biz_cols = cols
            break
    if hr >= 0:
        started = False
        empty_streak = 0
        for r in range(hr + 1, len(rows)):
            any_val = False
            for c in biz_cols:
                name = cell(rows, r, c)
                if not name or "业务名称" in name:
                    continue
                raw_cnt = cell(rows, r, c + 1)
                cnt = to_num(raw_cnt)
                if cnt is None and raw_cnt.strip() in ("", "/", "—", "-"):
                    cnt = 0
                if cnt is None:
                    continue
                any_val = True
                out["work_47"].append({"name": name, "count": cnt})
            if any_val:
                started = True
                empty_streak = 0
            elif started:
                empty_streak += 1
                if empty_streak >= 2:
                    break

    # 6. 需求离散程度
    hr, c_date, c_cnt = -1, -1, -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        if any("日期" in v for v in vals) and any(("条数" in v or "数量" in v) for v in vals):
            hr = r
            c_date = find_col_kw(vals, ["日期"])
            c_cnt = find_col_kw(vals, ["条数", "数量"], start=c_date + 1)
            break
    if hr >= 0:
        for r in range(hr + 1, len(rows)):
            d = cell(rows, r, c_date)
            if not d:
                break
            cnt = to_num(cell(rows, r, c_cnt))
            if cnt is None:
                break
            d_str = d[:10] if len(d) >= 10 else d
            out["daily_demand"].append({"date": d_str, "count": cnt})

    # 7. 月度走势
    for key, label in (("abs", "人均绝对得分"), ("norm", "人均绝对归一值")):
        r0, c0 = -1, -1
        for r, row in enumerate(rows):
            for c, v in enumerate(row):
                if label in clean_str(v):
                    r0, c0 = r, c
                    break
            if r0 >= 0:
                break
        if r0 >= 0:
            month_r = -1
            for rr in range(r0 + 1, min(r0 + 6, len(rows))):
                vals = [clean_str(x) for x in rows[rr]]
                if sum(1 for v in vals if v) >= 2 and any(re.search(r"\d+\s*月", v) for v in vals):
                    month_r = rr
                    break
            if month_r >= 0 and month_r + 1 < len(rows):
                mrow = rows[month_r]
                vrow = rows[month_r + 1]
                for c in range(c0, len(mrow)):
                    m = clean_str(mrow[c])
                    if not m:
                        continue
                    v = to_num(vrow[c] if c < len(vrow) else None)
                    if v is not None:
                        out["monthly_trend"][key][m] = v

    return out


# ===================== 临时 / 周期 =====================
def parse_grade_table(rows, is_person=False):
    res = []
    target_name = "组员" if is_person else "小组名称"
    hr, c_name = -1, -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        has_grades = all(any(v == g for v in vals) for g in ("S", "A", "B"))
        has_name = any(v == target_name or target_name in v for v in vals)
        if has_grades and has_name:
            hr = r
            c_name = find_col_kw(vals, [target_name])
            break
    if hr < 0:
        return res
    header = [clean_str(x) for x in rows[hr]]
    if c_name < 0:
        c_name = 0
    c_end = contiguous_end(header, c_name)
    grade_cols = {}
    for g in ("S", "A", "B", "C", "D"):
        c = find_exact_col(header, g, start=c_name + 1, end=c_end)
        if c >= 0:
            grade_cols[g] = c
    c_total = find_col_kw(header, ["个人总和", "小组总和", "总和", "合计"], exclude=["总值"], start=c_name + 1, end=c_end)
    c_total_val = find_col_kw(header, ["总值"], start=c_name + 1, end=c_end)
    for r in range(hr + 1, len(rows)):
        name = cell(rows, r, c_name)
        if not name or name in ("合计", "总计", "小组名称", "组员"):
            if res:
                break
            continue
        vals_in = [
            to_num(cell(rows, r, c))
            for c in list(grade_cols.values()) + [c_total, c_total_val]
            if c >= 0
        ]
        if all(v is None for v in vals_in):
            if res:
                break
            continue
        item = {"name": name}
        for g, c in grade_cols.items():
            item[g] = to_num(cell(rows, r, c))
        item["total"] = to_num(cell(rows, r, c_total)) if c_total >= 0 else None
        if c_total_val >= 0:
            item["total_value"] = to_num(cell(rows, r, c_total_val))
        res.append(item)
    return res


def parse_work_dist(rows):
    res = []
    hr, c_group, c_member = -1, 0, -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        has_member = any("组员" in v for v in vals)
        has_total = any(("个人总和" in v or v == "总和" or v == "合计") for v in vals)
        has_grades = all(any(v == g for v in vals) for g in ("S", "A", "B"))
        if has_member and has_total and not has_grades:
            hr = r
            c_member = find_col_kw(vals, ["组员"])
            c_group = find_col_kw(vals, ["小组名称"])
            if c_group < 0:
                c_group = 0
            break
    if hr < 0:
        return res
    header = [clean_str(x) for x in rows[hr]]
    c_end = contiguous_end(header, c_group)
    total_col = find_col_kw(header, ["个人总和", "总和", "合计"], start=c_member + 1, end=c_end)
    work_cols = [c for c in range(c_member + 1, c_end + 1) if c != total_col and header[c]]
    last_group = ""
    started = False
    empty_streak = 0
    for r in range(hr + 1, len(rows)):
        group = cell(rows, r, c_group)
        member = cell(rows, r, c_member)
        if group and group not in ("合计", "总计"):
            last_group = group
        if not member:
            if started:
                empty_streak += 1
                if empty_streak >= 2:
                    break
            continue
        empty_streak = 0
        started = True
        item = {"group": last_group, "member": member}
        for c in work_cols:
            item[header[c]] = to_num(cell(rows, r, c))
        if total_col >= 0:
            total_val = to_num(cell(rows, r, total_col))
            if total_val is None:
                total_val = round(sum((item[header[c]] or 0) for c in work_cols), 2)
            item["个人总和"] = total_val
        res.append(item)
    return res


def parse_temp(rows):
    return {
        "group_grade": parse_grade_table(rows, is_person=False),
        "person_grade": parse_grade_table(rows, is_person=True),
        "work_dist": parse_work_dist(rows),
    }


def parse_cycle(rows):
    return {
        "group_grade": parse_grade_table(rows, is_person=False),
        "person_grade": parse_grade_table(rows, is_person=True),
        "work_dist": parse_work_dist(rows),
    }


# ===================== 高频 =====================
def parse_hf_block(rows, name_col_name, label, warnings):
    res = []
    hr, c_name = -1, -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        if any(v == name_col_name or name_col_name in v for v in vals):
            cand = [v for v in vals if v]
            if len(cand) >= 3:
                hr = r
                c_name = find_col_kw(vals, [name_col_name])
                break
    if hr < 0:
        return res
    header = [clean_str(x) for x in rows[hr]]
    c_end = contiguous_end(header, c_name)
    c_total = -1
    for c in range(c_name + 1, c_end + 1):
        h = header[c]
        if any(k in h for k in ("总分", "总得分", "个人得分", "合计")):
            c_total = c
            break
    if c_total < 0:
        c_total = c_end
    score_cols = []
    for c in range(c_name + 1, c_end + 1):
        if c == c_total:
            continue
        h = header[c]
        if not h or any(ex in h for ex in ("备注", "说明", "序号")):
            continue
        score_cols.append((c, h))

    seen = set()
    for r in range(hr + 1, len(rows)):
        name = cell(rows, r, c_name)
        if not name or name in ("合计", "总计"):
            if res:
                break
            continue
        if name in seen:
            warnings.append(f"{label}存在重复名称「{name}」，已按首次出现读取")
            continue
        seen.add(name)
        scores = {}
        for c, h in score_cols:
            v = to_num(cell(rows, r, c))
            scores[h] = v if v is not None else 0
        total = to_num(cell(rows, r, c_total))
        if total is None:
            total = round(sum(scores.values()), 2)
        item = {"name": name, "scores": scores, "total": total}
        for old_key, kws in (
            ("standard", ["标准策略"]),
            ("personalized", ["个性化", "5G"]),
            ("nuisance", ["骚扰"]),
            ("malware", ["恶意软件"]),
        ):
            vals = [v for k, v in scores.items() if any(w in k for w in kws)]
            item[old_key] = vals[0] if vals else 0
        res.append(item)
    return res


def parse_hf(rows, warnings):
    return {
        "group_score": parse_hf_block(rows, "小组名称", "高频工作小组得分", warnings),
        "person_score": parse_hf_block(rows, "组员", "高频工作个人得分", warnings),
    }


# ===================== 集团 =====================
def parse_group(rows):
    out = {
        "source_type": [],
        "requester": [],
        "requester_categories": [],
        "content_ratio": [],
        "content_type": [],
    }

    hr, c_name = -1, -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        if any("需求方类别" in v for v in vals):
            hr = r
            c_name = find_col_kw(vals, ["需求方类别"])
            break
    if hr >= 0:
        header = [clean_str(x) for x in rows[hr]]
        c_end = contiguous_end(header, c_name)
        c_cnt = find_col_kw(header, ["数量"], start=c_name + 1, end=c_end)
        c_ratio = find_col_kw(header, ["占比"], start=c_name + 1, end=c_end)
        c_req = find_col_kw(header, ["需求方个数"], start=c_name + 1, end=c_end)
        c_main = find_col_kw(header, ["主要构成"], start=c_name + 1, end=c_end)
        c_sum = find_col_kw(header, ["工作内容总结"], start=c_name + 1, end=c_end)
        for r in range(hr + 1, len(rows)):
            name = cell(rows, r, c_name)
            if not name:
                break
            out["source_type"].append({
                "name": name,
                "count": to_num(cell(rows, r, c_cnt)) if c_cnt >= 0 else None,
                "ratio": to_num(cell(rows, r, c_ratio)) if c_ratio >= 0 else None,
                "requester_count": to_num(cell(rows, r, c_req)) if c_req >= 0 else None,
                "main_members": cell(rows, r, c_main) if c_main >= 0 else "",
                "summary": cell(rows, r, c_sum) if c_sum >= 0 else "",
            })

    hr, c_name, c_total = -1, -1, -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        if (
            any(v == "需求方" or ("需求方" in v and "类别" not in v and "个数" not in v) for v in vals)
            and any("合计" in v for v in vals)
        ):
            hr = r
            c_name = find_col_kw(vals, ["需求方"], exclude=["类别", "个数"])
            c_total = find_col_kw(vals, ["合计"], start=c_name + 1)
            break
    if hr >= 0:
        header = [clean_str(x) for x in rows[hr]]
        categories = []
        end_c = c_total if c_total > c_name else contiguous_end(header, c_name)
        for c in range(c_name + 1, end_c):
            h = header[c]
            if h and "合计" not in h:
                categories.append((c, h))
        out["requester_categories"] = [h for _, h in categories]
        for r in range(hr + 1, len(rows)):
            name = cell(rows, r, c_name)
            if not name:
                break
            values = {}
            for c, h in categories:
                v = to_num(cell(rows, r, c))
                values[h] = v if v is not None else 0
            total = to_num(cell(rows, r, c_total)) if c_total >= 0 else None
            if total is None:
                total = round(sum(values.values()), 2)
            item = {"name": name, "values": values, "total": total}

            def pick(kws):
                vals = [v for h, v in values.items() if any(k in h for k in kws)]
                return vals[0] if vals else None

            item["emergency"] = pick(["应急"])
            item["sms_fraud"] = pick(["短信引流", "涉诈"])
            item["system_test"] = pick(["系统升级", "测试"])
            item["project"] = pick(["项目管理"])
            item["standard"] = pick(["标准策略"])
            item["report"] = pick(["报告撰写"])
            item["account"] = pick(["账号管理"])
            item["whitelist"] = pick(["白名单"])
            out["requester"].append(item)

    hr, c_name = -1, -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        if any("既定流程名称" in v for v in vals):
            hr = r
            c_name = find_col_kw(vals, ["既定流程名称"])
            break
    if hr >= 0:
        header = [clean_str(x) for x in rows[hr]]
        c_end = contiguous_end(header, c_name)
        c_ratio = find_col_kw(header, ["占比"], start=c_name + 1, end=c_end)
        c_cnt = find_col_kw(header, ["数量", "条数"], start=c_name + 1, end=c_end)
        for r in range(hr + 1, len(rows)):
            name = cell(rows, r, c_name)
            if not name:
                break
            out["content_ratio"].append({
                "name": name,
                "ratio": to_num(cell(rows, r, c_ratio)) if c_ratio >= 0 else None,
                "count": to_num(cell(rows, r, c_cnt)) if c_cnt >= 0 else None,
            })

    hr, c_name = -1, -1
    for r, row in enumerate(rows):
        vals = [clean_str(x) for x in row]
        if any("内容类型" in v for v in vals) and any(("条数" in v or "数量" in v) for v in vals):
            hr = r
            c_name = find_col_kw(vals, ["内容类型"])
            break
    if hr >= 0:
        header = [clean_str(x) for x in rows[hr]]
        c_end = contiguous_end(header, c_name)
        c_cnt = find_col_kw(header, ["条数", "数量"], start=c_name + 1, end=c_end)
        c_ratio = find_col_kw(header, ["占比"], start=c_name + 1, end=c_end)
        c_typ = find_col_kw(header, ["典型工作", "典型事项"], start=c_name + 1, end=c_end)
        for r in range(hr + 1, len(rows)):
            name = cell(rows, r, c_name)
            if not name or name == "合计":
                break
            out["content_type"].append({
                "name": name,
                "count": to_num(cell(rows, r, c_cnt)) if c_cnt >= 0 else None,
                "ratio": to_num(cell(rows, r, c_ratio)) if c_ratio >= 0 else None,
                "typical": cell(rows, r, c_typ) if c_typ >= 0 else "",
            })

    return out


def main():
    warnings = []
    if SAMPLE_EXCEL.exists():
        xls = pd.ExcelFile(SAMPLE_EXCEL)
        sheet_names = xls.sheet_names
        for s in ["小组整体工作情况", "临时", "周期", "高频", "集团"]:
            if s not in sheet_names:
                warnings.append(f"缺少工作表「{s}」，请检查 Sheet 名是否被修改")

        def get_rows(name):
            return parse_sheet_rows(xls, name) if name in sheet_names else []

        overview = parse_group_overall(get_rows("小组整体工作情况"), warnings)
        temp = parse_temp(get_rows("临时"))
        cycle = parse_cycle(get_rows("周期"))
        hf = parse_hf(get_rows("高频"), warnings)
        group = parse_group(get_rows("集团"))

        checks = [
            ("小组综合得分", overview.get("group_scores")),
            ("小组出勤统计", overview.get("attendance")),
            ("个人综合得分", overview.get("person_scores")),
            ("月份环比工作情况", overview.get("mom_table")),
            ("47项工作落地执行情况", overview.get("work_47")),
            ("需求离散程度", overview.get("daily_demand")),
            ("人均绝对得分", overview.get("monthly_trend", {}).get("abs")),
            ("人均绝对归一值", overview.get("monthly_trend", {}).get("norm")),
            ("临时-小组等级分布", temp.get("group_grade")),
            ("临时-个人等级分布", temp.get("person_grade")),
            ("临时-工作分布", temp.get("work_dist")),
            ("周期-小组等级分布", cycle.get("group_grade")),
            ("周期-个人等级分布", cycle.get("person_grade")),
            ("周期-工作分布", cycle.get("work_dist")),
            ("高频-小组得分", hf.get("group_score")),
            ("高频-个人得分", hf.get("person_score")),
            ("集团-需求来源类型", group.get("source_type")),
            ("集团-需求方需求量", group.get("requester")),
            ("集团-需求内容占比", group.get("content_ratio")),
            ("集团-应急响应类型分析", group.get("content_type")),
        ]
        for label, val in checks:
            if not val:
                warnings.append(f"未识别到「{label}」，请检查标题/表头关键词或表间空列分隔")

        beijing_now = datetime.now(timezone.utc) + timedelta(hours=8)
        data = {
            "updated_at": beijing_now.strftime("%Y-%m-%d %H:%M:%S"),
            "overview": overview,
            "temp": temp,
            "cycle": cycle,
            "hf": hf,
            "group": group,
            "analysis": [],
            "warnings": warnings,
        }
    else:
        beijing_now = datetime.now(timezone.utc) + timedelta(hours=8)
        data = {
            "updated_at": beijing_now.strftime("%Y-%m-%d %H:%M:%S"),
            "overview": {},
            "temp": {},
            "cycle": {},
            "hf": {},
            "group": {},
            "analysis": [],
            "warnings": ["未找到 sample.xlsx，请先上传表格到仓库根目录。"],
        }

    with open(OUTPUT, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    print("data.json generated:", OUTPUT)
    if warnings:
        print("WARNINGS:")
        for w in warnings:
            print("-", w)


if __name__ == "__main__":
    main()
