import json
import math
import re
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
        "person_scores": [],
        "mom_table": [],
        "daily_demand": [],
        "monthly_trend": {"abs": {}, "norm": {}},
        "work_47": [],
    }

    # 1. 小组综合得分
    idx = find_row(rows, "小组综合得分")
    if idx >= 0:
        header_idx = find_row(rows[idx:], "小组名称") + idx
        for r in rows[header_idx + 1:]:
            name = clean_str(r[0])
            if not name or name in ("个人综合得分", "小组名称"):
                break
            if to_num(r[1]) is None and to_num(r[2]) is None:
                continue
            out["group_scores"].append({
                "name": name,
                "temp": to_num(r[1]),
                "cycle": to_num(r[2]),
                "hf": to_num(r[3]),
            })

    # 2. 个人综合得分
    idx = find_row(rows, "个人综合得分")
    if idx >= 0:
        header_idx = find_row(rows[idx:], "组员") + idx
        for r in rows[header_idx + 1:]:
            name = clean_str(r[0])
            if not name:
                break
            total = to_num(r[4])
            if total is None:
                continue
            out["person_scores"].append({
                "name": name,
                "temp": to_num(r[1]),
                "cycle": to_num(r[2]),
                "hf": to_num(r[3]),
                "total": total,
            })

        # 3. 环比子表（自动适应任意月份/上月）
    idx = -1
    for i, r in enumerate(rows):
        joined = " ".join(clean_str(x) for x in r)
        if "环比" in joined and "组员" in " ".join(clean_str(x) for x in rows[i + 1] if i + 1 < len(rows)):
            idx = i
            break
    if idx < 0:
        idx = find_row(rows, "环比")
    if idx >= 0:
        # 找“小组名称 / 组员”表头
        header_idx = -1
        for j in range(idx, min(idx + 8, len(rows))):
            if "组员" in " ".join(clean_str(x) for x in rows[j]):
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
            # 如果遇到全是数字或空行跳过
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
    # 4. xx项工作落地执行情况（自动识别月份和列位置）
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
                        cnt = to_num(r[c + 1])
                        if name and "业务名称" not in name:
                            out["work_47"].append({
                                "name": name,
                                "count": cnt if cnt is not None else 0
                            })

    # 5. 需求离散程度（自动识别月份）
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

    # 6. 月度走势：人均绝对得分 / 人均绝对归一值
    for key, label in (("abs", "人均绝对得分"), ("norm", "人均绝对归一值")):
        idx = find_row(rows, label)
        if idx >= 0:
            # 下一行是月份表头
            months = [clean_str(x) for x in rows[idx + 1] if clean_str(x)]
            vals = [to_num(x) for x in rows[idx + 2] if to_num(x) is not None]
            for m, v in zip(months, vals):
                out["monthly_trend"][key][m] = v

    return out


def parse_grade_table(rows, title_kw, name_col_label, extra_cols):
    res = []
    idx = find_row(rows, title_kw)
    if idx < 0:
        for i, r in enumerate(rows):
            if any(title_kw in clean_str(x) for x in r):
                idx = i
                break
    if idx < 0:
        return res
    header_idx = -1
    for j in range(idx, min(idx + 5, len(rows))):
        if any(name_col_label in clean_str(x) for x in rows[j]):
            header_idx = j
            break
    if header_idx < 0:
        return res
    for r in rows[header_idx + 1:]:
        name = clean_str(r[0])
        if not name or name in ("合计", "小组名称", "组员"):
            if res:
                break
            continue
        if to_num(r[1]) is None and to_num(r[2]) is None:
            if res:
                break
            continue
        item = {"name": name}
        for col_idx, col_name in enumerate(extra_cols, start=1):
            item[col_name] = to_num(r[col_idx])
        res.append(item)
    return res


def parse_work_dist(rows, title_kw):
    res = []
    idx = find_row(rows, title_kw)
    if idx < 0:
        for i, r in enumerate(rows):
            if title_kw in " ".join(clean_str(x) for x in r):
                idx = i
                break
    if idx < 0:
        return res
    header_idx = -1
    for j in range(idx, min(idx + 4, len(rows))):
        if "组员" in " ".join(clean_str(x) for x in rows[j]) or "组员" in clean_str(rows[j][0]):
            header_idx = j
            break
        if len(rows[j]) > 1 and "组员" in clean_str(rows[j][1]):
            header_idx = j
            break
    if header_idx < 0:
        return res
    headers = [clean_str(x) for x in rows[header_idx]]
    # 去掉空表头
    valid_cols = [i for i, h in enumerate(headers) if h]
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
            if h in ("个人总和", "小组总和", "合计"):
                item[h] = to_num(r[i])
            else:
                item[h] = to_num(r[i])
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
    idx = find_row(rows, "高频小组得分")
    if idx >= 0:
        header_idx = find_row(rows[idx:], "小组名称") + idx
        seen = set()
        for r in rows[header_idx + 1:]:
            name = clean_str(r[0])
            if not name:
                break
            if name in seen:
                continue
            seen.add(name)
            group.append({
                "name": name,
                "standard": to_num(r[1]),
                "personalized": to_num(r[2]),
                "nuisance": to_num(r[3]),
                "malware": to_num(r[4]),
                "total": to_num(r[5]),
            })

    person = []
    idx = find_row(rows, "高频个人得分")
    if idx >= 0:
        header_idx = find_row(rows[idx:], "组员") + idx
        for r in rows[header_idx + 1:]:
            name = clean_str(r[0])
            if not name:
                break
            person.append({
                "name": name,
                "standard": to_num(r[1]),
                "personalized": to_num(r[2]),
                "nuisance": to_num(r[3]),
                "malware": to_num(r[4]),
                "total": to_num(r[5]),
            })
    return {"group_score": group, "person_score": person}


def parse_group(rows):
    out = {"source_type": [], "requester": [], "content_ratio": [], "content_type": []}

    # 1. 需求来源类型分析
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

    # 2. 11月需求方需求量分析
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

    # 3. 11月需求内容占比（既定流程名称 / 占比 / 数量）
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

            # 容错：如果列位置有微调，从第18列起找第一个非空文本及后续数字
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

    # 4. 内容类型（号码核查与溯源等，位于右下角）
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

    # 总体
    gs = sorted([g for g in data["overview"]["group_scores"] if g["name"]], key=lambda x: (x["temp"] or 0) + (x["cycle"] or 0) + (x["hf"] or 0), reverse=True)
    if gs:
        top = gs[0]
        lines.append(f"小组综合得分中，{top['name']}在三类台账合计表现领先（临时{top['temp']}、周期{top['cycle']}、高频{top['hf']}）。")

    ps = data["overview"]["person_scores"]
    if ps:
        top3 = sorted(ps, key=lambda x: x["total"] or 0, reverse=True)[:3]
        lines.append("个人综合得分前列：" + "、".join(f"{p['name']}({p['total']})" for p in top3) + "。")

    trend = data["overview"]["monthly_trend"]["abs"]
    if len(trend) >= 2:
        items = sorted(trend.items())
        first_k, first_v = items[0]
        last_k, last_v = items[-1]
        if first_v and last_v is not None:
            lines.append(f"人均绝对得分由{first_k}的{first_v}变化至{last_k}的{last_v}。")

    # 临时
    tg = data["temp"]["group_grade"]
    if tg:
        total_tasks = sum((x.get("total") or 0) for x in tg)
        high_grade = sum((x.get("S") or 0) + (x.get("A") or 0) for x in tg)
        if total_tasks:
            lines.append(f"临时台账共约{total_tasks:.0f}项，S+A高等级合计约{high_grade:.0f}项。")

    # 周期
    cg = data["cycle"]["group_grade"]
    if cg:
        total_c = sum((x.get("total") or 0) for x in cg)
        lines.append(f"周期台账共约{total_c:.0f}项，各小组中S+A高等级任务分布差异明显。")

    # 高频
    hg = data["hf"]["group_score"]
    if hg:
        top_hf = max(hg, key=lambda x: x.get("total") or 0)
        lines.append(f"高频台账中，{top_hf['name']}总分最高（{top_hf.get('total')}）。")

    # 集团
    st = data["group"]["source_type"]
    if st:
        top_src = max(st, key=lambda x: x.get("count") or 0)
        lines.append(f"临时需求来源以{top_src['name']}为主，数量{top_src.get('count')}，占比约{(top_src.get('ratio') or 0)*100:.1f}%。")

    return lines


def main():
    if SAMPLE_EXCEL.exists():
        xls = pd.ExcelFile(SAMPLE_EXCEL)
        sheet_names = xls.sheet_names

        def get_rows(name):
            if name in sheet_names:
                return parse_sheet_rows(xls, name)
            return []

        overview = parse_group_overall(get_rows("小组整体工作情况"))
        temp = parse_temp(get_rows("临时"))
        cycle = parse_cycle(get_rows("周期"))
        hf = parse_hf(get_rows("高频"))
        group = parse_group(get_rows("集团"))

        data = {
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "overview": overview,
            "temp": temp,
            "cycle": cycle,
            "hf": hf,
            "group": group,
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
