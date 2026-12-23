import json
import math
from pathlib import Path
from datetime import datetime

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


def find_row(rows, keyword, col=0):
    for i, r in enumerate(rows):
        if len(r) > col and keyword in clean_str(r[col]):
            return i
    return -1


def find_any_row(rows, keywords):
    for kw in keywords:
        idx = find_row(rows, kw)
        if idx >= 0:
            return idx
    return -1


def parse_sheet_rows(xls, sheet_name):
    df = pd.read_excel(SAMPLE_EXCEL, sheet_name=sheet_name, header=None)
    return df.fillna("").astype(object).values.tolist()


def parse_group_overall(rows):
    out = {
        "group_scores": [],
        "attendance": [],
        "person_scores": [],
        "mom_table": [],
        "daily_demand": [],
        "monthly_trend": {"abs": {}, "norm": {}},
        "work_47": [],
    }

    # 1. 小组综合得分
    idx = find_row(rows, "小组综合得分")
    if idx >= 0:
        header_idx = find_row(rows[idx:], "小组名称")
        if header_idx >= 0:
            header_idx += idx
            for r in rows[header_idx + 1:]:
                name = clean_str(r[0]) if len(r) > 0 else ""
                if not name or name == "个人综合得分":
                    break
                if to_num(r[1] if len(r) > 1 else None) is None and to_num(r[2] if len(r) > 2 else None) is None:
                    continue
                out["group_scores"].append({
                    "name": name,
                    "temp": to_num(r[1] if len(r) > 1 else None),
                    "cycle": to_num(r[2] if len(r) > 2 else None),
                    "hf": to_num(r[3] if len(r) > 3 else None),
                })

    # 2. 小组出勤统计（位于同一行右侧列）
    idx = -1
    for i, r in enumerate(rows):
        if any("休假类型" in clean_str(x) for x in r):
            idx = i
            break
    if idx >= 0:
        cols = [c for c, x in enumerate(rows[idx]) if "休假类型" in clean_str(x)]
        c0 = cols[0] if cols else 5
        for r in rows[idx + 1:]:
            if len(r) <= c0:
                break
            name = clean_str(r[c0])
            if not name:
                break
            out["attendance"].append({
                "name": name,
                "people": to_num(r[c0 + 1] if len(r) > c0 + 1 else None),
                "days": to_num(r[c0 + 2] if len(r) > c0 + 2 else None),
            })

    # 3. 个人综合得分
    idx = find_row(rows, "个人综合得分")
    if idx >= 0:
        header_idx = find_row(rows[idx:], "组员")
        if header_idx >= 0:
            header_idx += idx
            for r in rows[header_idx + 1:]:
                name = clean_str(r[0]) if len(r) > 0 else ""
                if not name:
                    break
                total = to_num(r[4] if len(r) > 4 else None)
                if total is None:
                    continue
                out["person_scores"].append({
                    "name": name,
                    "temp": to_num(r[1] if len(r) > 1 else None),
                    "cycle": to_num(r[2] if len(r) > 2 else None),
                    "hf": to_num(r[3] if len(r) > 3 else None),
                    "total": total,
                })

    # 4. 动态月份环比子表（匹配“环比”+下一行含“组员”）
    idx = -1
    for i, r in enumerate(rows):
        joined = " ".join(clean_str(x) for x in r)
        if "环比" in joined and i + 1 < len(rows):
            if any("组员" in clean_str(x) for x in rows[i + 1]):
                idx = i
                break
    if idx < 0:
        idx = find_row(rows, "环比")
    if idx >= 0:
        header_idx = -1
        for j in range(idx, min(idx + 5, len(rows))):
            if any("组员" in clean_str(x) for x in rows[j]):
                header_idx = j
                break
        if header_idx >= 0:
            last_group = ""
            for r in rows[header_idx + 1:]:
                group = clean_str(r[0]) if len(r) > 0 else ""
                member = clean_str(r[1]) if len(r) > 1 else ""
                if group and group != "总计":
                    last_group = group
                if group == "总计":
                    break
                if not member:
                    continue
                out["mom_table"].append({
                    "group": last_group,
                    "member": member,
                    "temp_score": to_num(r[2] if len(r) > 2 else None),
                    "temp_mom": to_num(r[3] if len(r) > 3 else None),
                    "cycle_score": to_num(r[4] if len(r) > 4 else None),
                    "cycle_mom": to_num(r[5] if len(r) > 5 else None),
                    "hf_score": to_num(r[6] if len(r) > 6 else None),
                    "hf_mom": to_num(r[7] if len(r) > 7 else None),
                    "note": clean_str(r[8] if len(r) > 8 else ""),
                })

    # 5. 动态月份“xx项工作落地执行情况”（左右两对列合并）
    idx = -1
    for i, r in enumerate(rows):
        joined = " ".join(clean_str(x) for x in r)
        if ("项工作" in joined and "落地执行" in joined) or "落地执行情况" in joined:
            idx = i
            break
    if idx >= 0:
        header_idx = -1
        for j in range(idx, min(idx + 4, len(rows))):
            if any("业务名称" in clean_str(x) for x in rows[j]):
                header_idx = j
                break
        if header_idx >= 0:
            biz_cols = [c for c, v in enumerate(rows[header_idx]) if "业务名称" in clean_str(v)]
            for r in rows[header_idx + 1:]:
                if not any(clean_str(x) for x in r):
                    continue
                for c in biz_cols:
                    if c + 1 < len(r):
                        name = clean_str(r[c])
                        if not name or "业务名称" in name:
                            continue
                        cnt = to_num(r[c + 1])
                        out["work_47"].append({
                            "name": name,
                            "count": cnt if cnt is not None else 0
                        })

    # 6. 动态月份需求离散程度
    idx = -1
    for i, r in enumerate(rows):
        joined = " ".join(clean_str(x) for x in r)
        if "离散程度" in joined:
            idx = i
            break
    if idx >= 0:
        for r in rows[idx + 2:]:
            d = clean_str(r[0]) if len(r) > 0 else ""
            cnt = to_num(r[1] if len(r) > 1 else None)
            if not d or cnt is None:
                break
            d_str = d[:10] if len(d) >= 10 else d
            out["daily_demand"].append({"date": d_str, "count": cnt})

    # 7. 月度走势：人均绝对得分 / 人均绝对归一值（动态任意月份列）
    for key, label in (("abs", "人均绝对得分"), ("norm", "人均绝对归一值")):
        idx = -1
        for i, r in enumerate(rows):
            if any(label in clean_str(x) for x in r):
                idx = i
                break
        if idx >= 0:
            months = [clean_str(x) for x in rows[idx + 1] if clean_str(x)] if idx + 1 < len(rows) else []
            vals = [to_num(x) for x in rows[idx + 2] if to_num(x) is not None] if idx + 2 < len(rows) else []
            for m, v in zip(months, vals):
                out["monthly_trend"][key][m] = v

    return out


def parse_grade_table(rows, title_kw, name_col_label, extra_cols):
    res = []
    idx = -1
    for i, r in enumerate(rows):
        if any(title_kw in clean_str(x) for x in r):
            idx = i
            break
    if idx < 0:
        return res
    header_idx = -1
    for j in range(idx, min(idx + 6, len(rows))):
        if any(name_col_label in clean_str(x) for x in rows[j]):
            header_idx = j
            break
    if header_idx < 0:
        return res
    for r in rows[header_idx + 1:]:
        name = clean_str(r[0]) if len(r) > 0 else ""
        if not name or name in ("合计", "小组名称", "组员"):
            if res:
                break
            continue
        if to_num(r[1] if len(r) > 1 else None) is None and to_num(r[2] if len(r) > 2 else None) is None:
            if res:
                break
            continue
        item = {"name": name}
        for col_idx, col_name in enumerate(extra_cols, start=1):
            item[col_name] = to_num(r[col_idx] if len(r) > col_idx else None)
        res.append(item)
    return res


def parse_work_dist(rows, title_kw):
    res = []
    idx = -1
    for i, r in enumerate(rows):
        if title_kw in " ".join(clean_str(x) for x in r):
            idx = i
            break
    if idx < 0:
        return res
    header_idx = -1
    for j in range(idx, min(idx + 4, len(rows))):
        if any("组员" in clean_str(x) for x in rows[j]):
            header_idx = j
            break
    if header_idx < 0:
        return res
    headers = [clean_str(x) for x in rows[header_idx]]
    valid_cols = [i for i, h in enumerate(headers) if h]
    if len(valid_cols) < 3:
        return res
    last_group = ""
    for r in rows[header_idx + 1:]:
        group = clean_str(r[0]) if len(r) > 0 else ""
        member = clean_str(r[1]) if len(r) > 1 else ""
        if group:
            last_group = group
        if not member:
            if res:
                break
            continue
        item = {"group": last_group, "member": member}
        for i in valid_cols[2:]:
            h = headers[i]
            item[h] = to_num(r[i] if len(r) > i else None)
        res.append(item)
    return res


def parse_temp(rows):
    return {
        "group_grade": parse_grade_table(rows, "小组 S/A/B/C等级分布", "小组名称", ["S", "A", "B", "C", "total"]),
        "person_grade": parse_grade_table(rows, "个人S/A/B/C等级分布", "组员", ["S", "A", "B", "C", "total"]),
        "work_dist": parse_work_dist(rows, "临时工作分布"),
    }


def parse_cycle(rows):
    return {
        "group_grade": parse_grade_table(rows, "小组 S/A/B/C/D等级分布", "小组名称", ["S", "A", "B", "C", "D", "total", "total_value"]),
        "person_grade": parse_grade_table(rows, "个人 S/A/B/C/D等级分布", "组员", ["S", "A", "B", "C", "D", "total"]),
        "work_dist": parse_work_dist(rows, "周期工作分布"),
    }


def parse_hf(rows):
    group = []
    # 兼容“高频小组得分”与“高频工作小组得分”
    idx = -1
    for i, r in enumerate(rows):
        joined = " ".join(clean_str(x) for x in r)
        if "高频" in joined and "小组得分" in joined:
            idx = i
            break
    if idx >= 0:
        header_idx = find_row(rows[idx:], "小组名称")
        if header_idx >= 0:
            header_idx += idx
            seen = set()
            for r in rows[header_idx + 1:]:
                name = clean_str(r[0]) if len(r) > 0 else ""
                if not name:
                    break
                if name in seen:
                    continue
                seen.add(name)
                group.append({
                    "name": name,
                    "standard": to_num(r[1] if len(r) > 1 else None),
                    "personalized": to_num(r[2] if len(r) > 2 else None),
                    "nuisance": to_num(r[3] if len(r) > 3 else None),
                    "malware": to_num(r[4] if len(r) > 4 else None),
                    "total": to_num(r[5] if len(r) > 5 else None),
                })

    person = []
    # 兼容“高频个人得分”与“高频工作个人得分”
    idx = -1
    for i, r in enumerate(rows):
        joined = " ".join(clean_str(x) for x in r)
        if "高频" in joined and "个人得分" in joined:
            idx = i
            break
    if idx >= 0:
        header_idx = find_row(rows[idx:], "组员")
        if header_idx >= 0:
            header_idx += idx
            for r in rows[header_idx + 1:]:
                name = clean_str(r[0]) if len(r) > 0 else ""
                if not name:
                    break
                person.append({
                    "name": name,
                    "standard": to_num(r[1] if len(r) > 1 else None),
                    "personalized": to_num(r[2] if len(r) > 2 else None),
                    "nuisance": to_num(r[3] if len(r) > 3 else None),
                    "malware": to_num(r[4] if len(r) > 4 else None),
                    "total": to_num(r[5] if len(r) > 5 else None),
                })
    return {"group_score": group, "person_score": person}


def parse_group(rows):
    out = {"source_type": [], "requester": [], "content_ratio": [], "content_type": []}

    idx = find_row(rows, "需求方类别")
    if idx >= 0:
        for r in rows[idx + 1:]:
            name = clean_str(r[0]) if len(r) > 0 else ""
            if not name:
                break
            out["source_type"].append({
                "name": name,
                "count": to_num(r[1] if len(r) > 1 else None),
                "ratio": to_num(r[2] if len(r) > 2 else None),
                "requester_count": to_num(r[3] if len(r) > 3 else None),
                "main_members": clean_str(r[4] if len(r) > 4 else ""),
                "summary": clean_str(r[5] if len(r) > 5 else ""),
            })

    idx = -1
    for i, r in enumerate(rows):
        joined = " ".join(clean_str(x) for x in r)
        if "需求方" in joined and "合计" in joined:
            idx = i
            break
    if idx >= 0:
        for r in rows[idx + 1:]:
            name = clean_str(r[7]) if len(r) > 7 else ""
            if not name:
                break
            out["requester"].append({
                "name": name,
                "emergency": to_num(r[8] if len(r) > 8 else None),
                "sms_fraud": to_num(r[9] if len(r) > 9 else None),
                "system_test": to_num(r[10] if len(r) > 10 else None),
                "project": to_num(r[11] if len(r) > 11 else None),
                "standard": to_num(r[12] if len(r) > 12 else None),
                "report": to_num(r[13] if len(r) > 13 else None),
                "account": to_num(r[14] if len(r) > 14 else None),
                "whitelist": to_num(r[15] if len(r) > 15 else None),
                "total": to_num(r[16] if len(r) > 16 else None),
            })

    idx = -1
    for i, r in enumerate(rows):
        if "既定流程名称" in " ".join(clean_str(x) for x in r):
            idx = i
            break
    if idx >= 0:
        for r in rows[idx + 1:]:
            vals = [clean_str(x) for x in r]
            name = vals[19] if len(vals) > 19 else ""
            ratio = to_num(r[20] if len(r) > 20 else None)
            cnt = to_num(r[21] if len(r) > 21 else None)
            if not name:
                for c in range(18, min(len(vals), 24)):
                    if vals[c]:
                        name = vals[c]
                        nums = [to_num(r[k]) for k in range(c + 1, min(len(r), c + 3))]
                        nums = [n for n in nums if n is not None]
                        if len(nums) >= 2:
                            ratio, cnt = nums[0], nums[1]
                        break
            if not name:
                break
            out["content_ratio"].append({"name": name, "ratio": ratio, "count": cnt})

    idx = -1
    for i, r in enumerate(rows):
        if "内容类型" in " ".join(clean_str(x) for x in r):
            idx = i
            break
    if idx >= 0:
        for r in rows[idx + 1:]:
            vals = [clean_str(x) for x in r]
            name = vals[19] if len(vals) > 19 else ""
            cnt = to_num(r[20] if len(r) > 20 else None)
            ratio = to_num(r[21] if len(r) > 21 else None)
            typical = vals[22] if len(vals) > 22 else ""
            if not name:
                for c in range(18, min(len(vals), 24)):
                    if vals[c]:
                        name = vals[c]
                        nums = [to_num(r[k]) for k in range(c + 1, min(len(r), c + 3))]
                        nums = [n for n in nums if n is not None]
                        if len(nums) >= 2:
                            cnt, ratio = nums[0], nums[1]
                        break
            if not name or name == "合计":
                break
            out["content_type"].append({
                "name": name,
                "count": cnt,
                "ratio": ratio,
                "typical": typical,
            })

    return out


def build_analysis(data):
    lines = []

    gs = [g for g in data.get("overview", {}).get("group_scores", []) if g.get("name")]
    if gs:
        top = max(gs, key=lambda x: (x.get("temp") or 0) + (x.get("cycle") or 0) + (x.get("hf") or 0))
        lines.append(f"小组综合得分中，{top['name']}在三类台账合计表现领先（临时 {top['temp']}、周期 {top['cycle']}、高频 {top['hf']}）。")

    att = data.get("overview", {}).get("attendance", [])
    if att:
        total_row = next((x for x in att if x["name"] == "合计"), att[-1])
        lines.append(f"本月出勤统计：休假合计 {total_row.get('people', 0):.0f} 人，累计 {total_row.get('days', 0):.0f} 天。")

    ps = data.get("overview", {}).get("person_scores", [])
    if ps:
        top3 = sorted(ps, key=lambda x: x.get("total") or 0, reverse=True)[:3]
        lines.append("个人综合得分前列：" + "、".join(f"{p['name']}({p['total']})" for p in top3) + "。")

    abs_trend = data.get("overview", {}).get("monthly_trend", {}).get("abs", {})
    if len(abs_trend) >= 2:
        items = list(abs_trend.items())
        lines.append(f"人均绝对得分由 {items[0][0]} 的 {items[0][1]} 变化至 {items[-1][0]} 的 {items[-1][1]}。")

    mom = data.get("overview", {}).get("mom_table", [])
    if mom:
        valid_moms = [x for x in mom if x.get("temp_mom") is not None]
        if valid_moms:
            max_temp = max(valid_moms, key=lambda x: x["temp_mom"])
            lines.append(f"临时需求环比增幅最高为 {max_temp['member']}（{max_temp['temp_mom']*100:.1f}%）。")

    return lines


def main():
    if SAMPLE_EXCEL.exists():
        xls = pd.ExcelFile(SAMPLE_EXCEL)
        sheet_names = xls.sheet_names

        def get_rows(name):
            return parse_sheet_rows(xls, name) if name in sheet_names else []

        data = {
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "overview": parse_group_overall(get_rows("小组整体工作情况")),
            "temp": parse_temp(get_rows("临时")),
            "cycle": parse_cycle(get_rows("周期")),
            "hf": parse_hf(get_rows("高频")),
            "group": parse_group(get_rows("集团")),
        }
        data["analysis"] = build_analysis(data)
    else:
        data = {
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "overview": {},
            "temp": {},
            "cycle": {},
            "hf": {},
            "group": {},
            "analysis": ["未找到 sample.xlsx，请先上传表格到仓库根目录。"],
        }

    with open(OUTPUT, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    print("data.json generated:", OUTPUT)


if __name__ == "__main__":
    main()
