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


def find_col(header, keywords, exclude=(), start=0, end=None):
    if end is None:
        end = len(header)
    for idx in range(start, min(end, len(header))):
        s = clean_str(header[idx])
        if not s:
            continue
        if any(k in s for k in keywords) and not any(ex in s for ex in exclude):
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
            header = rows[header_idx]
            c_name = find_col(header, ["小组名称"]) or 0
            c_temp = find_col(header, ["临时"], start=c_name + 1, end=c_name + 8)
            c_cycle = find_col(header, ["周期"], start=c_name + 1, end=c_name + 8)
            c_hf = find_col(header, ["高频"], start=c_name + 1, end=c_name + 8)
            for r in rows[header_idx + 1:]:
                name = clean_str(r[c_name]) if len(r) > c_name else ""
                if not name or name == "个人综合得分":
                    break
                if to_num(r[c_temp] if c_temp >= 0 and len(r) > c_temp else None) is None and \
                   to_num(r[c_cycle] if c_cycle >= 0 and len(r) > c_cycle else None) is None:
                    continue
                out["group_scores"].append({
                    "name": name,
                    "temp": to_num(r[c_temp] if c_temp >= 0 and len(r) > c_temp else None),
                    "cycle": to_num(r[c_cycle] if c_cycle >= 0 and len(r) > c_cycle else None),
                    "hf": to_num(r[c_hf] if c_hf >= 0 and len(r) > c_hf else None),
                })

    # 2. 小组出勤统计
    idx = -1
    for i, r in enumerate(rows):
        if any("休假类型" in clean_str(x) for x in r):
            idx = i
            break
    if idx >= 0:
        header = rows[idx]
        c0 = find_col(header, ["休假类型"])
        c_people = find_col(header, ["人数"], start=c0 + 1, end=c0 + 4) if c0 >= 0 else -1
        c_days = find_col(header, ["累计天数", "天数"], start=c0 + 1, end=c0 + 4) if c0 >= 0 else -1
        if c0 >= 0:
            for r in rows[idx + 1:]:
                if len(r) <= c0:
                    break
                name = clean_str(r[c0])
                if not name or name == "休假类型":
                    continue
                people = to_num(r[c_people] if c_people >= 0 and len(r) > c_people else None)
                days = to_num(r[c_days] if c_days >= 0 and len(r) > c_days else None)
                if people is None and days is None:
                    continue
                out["attendance"].append({
                    "name": name,
                    "people": people,
                    "days": days,
                })
                if name == "合计":
                    break

    # 3. 个人综合得分
    idx = find_row(rows, "个人综合得分")
    if idx >= 0:
        header_idx = find_row(rows[idx:], "组员")
        if header_idx >= 0:
            header_idx += idx
            header = rows[header_idx]
            c_name = find_col(header, ["组员"]) or 0
            c_temp = find_col(header, ["临时"], start=c_name + 1, end=c_name + 6)
            c_cycle = find_col(header, ["周期"], start=c_name + 1, end=c_name + 6)
            c_hf = find_col(header, ["高频"], start=c_name + 1, end=c_name + 6)
            c_total = find_col(header, ["总分", "合计", "总得分"], start=c_name + 1, end=c_name + 6)
            for r in rows[header_idx + 1:]:
                name = clean_str(r[c_name]) if len(r) > c_name else ""
                if not name:
                    break
                total = to_num(r[c_total] if c_total >= 0 and len(r) > c_total else None)
                if total is None:
                    continue
                out["person_scores"].append({
                    "name": name,
                    "temp": to_num(r[c_temp] if c_temp >= 0 and len(r) > c_temp else None),
                    "cycle": to_num(r[c_cycle] if c_cycle >= 0 and len(r) > c_cycle else None),
                    "hf": to_num(r[c_hf] if c_hf >= 0 and len(r) > c_hf else None),
                    "total": total,
                })

    # 4. 动态月份环比子表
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
            header_row = rows[header_idx]
            sub_row = rows[header_idx + 1] if header_idx + 1 < len(rows) else []
            c_group = find_col(header_row, ["小组名称"]) if find_col(header_row, ["小组名称"]) >= 0 else 0
            c_member = find_col(header_row, ["组员"])
            c_note = find_col(header_row, ["备注"])

            # 先找到三个“台账/工作”表头块，再在下面子行里找“分值”和“环比”
            block_starts = []
            for c, v in enumerate(header_row):
                s = clean_str(v)
                if any(k in s for k in ["临时", "周期性", "周期工作", "高频"]) and "台账" in s or "临时需求台账" in s:
                    block_starts.append(c)
            # 兜底：如果没匹配到，按子行“分值”列推断
            score_cols = [i for i, v in enumerate(sub_row) if "分值" in clean_str(v)]
            mom_cols = [i for i, v in enumerate(sub_row) if "环比" in clean_str(v)]
            if len(score_cols) >= 3:
                c_temp_score, c_cycle_score, c_hf_score = score_cols[0], score_cols[1], score_cols[2]
                c_temp_mom, c_cycle_mom, c_hf_mom = mom_cols[0], mom_cols[1], mom_cols[2]
            else:
                c_temp_score, c_temp_mom = 2, 3
                c_cycle_score, c_cycle_mom = 4, 5
                c_hf_score, c_hf_mom = 6, 7

            last_group = ""
            for r in rows[header_idx + 2:]:
                group = clean_str(r[c_group]) if c_group >= 0 and len(r) > c_group else ""
                member = clean_str(r[c_member]) if c_member >= 0 and len(r) > c_member else ""
                if group and group != "总计":
                    last_group = group
                if group == "总计":
                    break
                if not member:
                    continue
                out["mom_table"].append({
                    "group": last_group,
                    "member": member,
                    "temp_score": to_num(r[c_temp_score] if c_temp_score >= 0 and len(r) > c_temp_score else None),
                    "temp_mom": to_num(r[c_temp_mom] if c_temp_mom >= 0 and len(r) > c_temp_mom else None),
                    "cycle_score": to_num(r[c_cycle_score] if c_cycle_score >= 0 and len(r) > c_cycle_score else None),
                    "cycle_mom": to_num(r[c_cycle_mom] if c_cycle_mom >= 0 and len(r) > c_cycle_mom else None),
                    "hf_score": to_num(r[c_hf_score] if c_hf_score >= 0 and len(r) > c_hf_score else None),
                    "hf_mom": to_num(r[c_hf_mom] if c_hf_mom >= 0 and len(r) > c_hf_mom else None),
                    "note": clean_str(r[c_note] if c_note >= 0 and len(r) > c_note else ""),
                })

    # 5. 动态月份“xx项工作落地执行情况”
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
            header_row = rows[header_idx]
            biz_cols = [c for c, v in enumerate(header_row) if "业务名称" in clean_str(v)]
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
        header_idx = -1
        for j in range(idx, min(idx + 4, len(rows))):
            if any("日期" in clean_str(x) for x in rows[j]):
                header_idx = j
                break
        if header_idx >= 0:
            header = rows[header_idx]
            c_date = find_col(header, ["日期"]) or 0
            c_cnt = find_col(header, ["条数", "数量"]) or 1
            for r in rows[header_idx + 1:]:
                d = clean_str(r[c_date] if len(r) > c_date else "")
                cnt = to_num(r[c_cnt] if len(r) > c_cnt else None)
                if not d or cnt is None:
                    break
                d_str = d[:10] if len(d) >= 10 else d
                out["daily_demand"].append({"date": d_str, "count": cnt})

    # 7. 月度走势：人均绝对得分 / 人均绝对归一值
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


def parse_grade_table(rows, title_kw, name_col_label):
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
    header = rows[header_idx]
    c_name = find_col(header, [name_col_label]) or 0
    col_map = {}
    for g in ("S", "A", "B", "C", "D"):
        c = find_col(header, [g], start=c_name + 1, end=c_name + 8)
        if c >= 0:
            col_map[g] = c
    c_total = find_col(header, ["总和", "合计", "个人总和", "小组总和"], exclude=["总值"], start=c_name + 1)
    c_total_val = find_col(header, ["总值"], start=c_name + 1)
    for r in rows[header_idx + 1:]:
        name = clean_str(r[c_name]) if len(r) > c_name else ""
        if not name or name in ("合计", "小组名称", "组员"):
            if res:
                break
            continue
        if to_num(r[1] if len(r) > 1 else None) is None and to_num(r[2] if len(r) > 2 else None) is None:
            if res:
                break
            continue
        item = {"name": name}
        for g in ("S", "A", "B", "C", "D"):
            if g in col_map:
                item[g] = to_num(r[col_map[g]] if len(r) > col_map[g] else None)
        item["total"] = to_num(r[c_total] if c_total >= 0 and len(r) > c_total else None)
        if c_total_val >= 0:
            item["total_value"] = to_num(r[c_total_val] if len(r) > c_total_val else None)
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
    c_group = find_col(headers, ["小组名称"]) if find_col(headers, ["小组名称"]) >= 0 else 0
    c_member = find_col(headers, ["组员"]) if find_col(headers, ["组员"]) >= 0 else 1
    last_group = ""
    for r in rows[header_idx + 1:]:
        group = clean_str(r[c_group]) if len(r) > c_group else ""
        member = clean_str(r[c_member]) if len(r) > c_member else ""
        if group:
            last_group = group
        if not member:
            if res:
                break
            continue
        item = {"group": last_group, "member": member}
        for i in valid_cols:
            if i in (c_group, c_member):
                continue
            h = headers[i]
            item[h] = to_num(r[i] if len(r) > i else None)
        res.append(item)
    return res


def parse_temp(rows):
    return {
        "group_grade": parse_grade_table(rows, "小组 S/A/B/C等级分布", "小组名称"),
        "person_grade": parse_grade_table(rows, "个人S/A/B/C等级分布", "组员"),
        "work_dist": parse_work_dist(rows, "临时工作分布"),
    }


def parse_cycle(rows):
    return {
        "group_grade": parse_grade_table(rows, "小组 S/A/B/C/D等级分布", "小组名称"),
        "person_grade": parse_grade_table(rows, "个人 S/A/B/C/D等级分布", "组员"),
        "work_dist": parse_work_dist(rows, "周期工作分布"),
    }


def parse_hf(rows):
    group = []
    person = []

    def parse_block(title_keywords, name_keywords, total_keywords):
        res = []
        title_idx = -1
        for i, r in enumerate(rows):
            joined = " ".join(clean_str(x) for x in r)
            if all(k in joined for k in title_keywords):
                title_idx = i
                break
        if title_idx < 0:
            return res
        header_idx = -1
        for j in range(title_idx, min(title_idx + 5, len(rows))):
            if any(k in " ".join(clean_str(x) for x in rows[j]) for k in name_keywords):
                header_idx = j
                break
        if header_idx < 0:
            return res

        header = [clean_str(x) for x in rows[header_idx]]
        c_name = find_col(header, name_keywords) or 0
        c_total = find_col(header, total_keywords, start=c_name + 1)
        if c_total < 0:
            c_total = find_col(header, ["总分", "总得分", "合计"], start=c_name + 1)
        if c_total < 0 and len(header) > 1:
            c_total = len(header) - 1

        exclude_headers = ("备注", "说明", "序号")
        score_cols = []
        for c in range(c_name + 1, len(header)):
            h = header[c]
            if c == c_total or not h:
                continue
            if any(ex in h for ex in exclude_headers):
                continue
            score_cols.append((c, h))

        seen = set()
        for r in rows[header_idx + 1:]:
            name = clean_str(r[c_name]) if len(r) > c_name else ""
            if not name or name in ("合计", "总计"):
                if res and (not name or name in ("合计", "总计")):
                    break
                continue
            if not any(to_num(r[c]) is not None for c, _ in score_cols) and \
               to_num(r[c_total] if len(r) > c_total else None) is None:
                continue
            if name in seen:
                continue
            seen.add(name)

            scores = {}
            for c, h in score_cols:
                val = to_num(r[c] if len(r) > c else None)
                scores[h] = val if val is not None else 0

            total = to_num(r[c_total] if len(r) > c_total else None)
            if total is None:
                total = round(sum(scores.values()), 2)

            item = {
                "name": name,
                "scores": scores,
                "total": total,
            }
            for old_key, kw in (
                ("standard", ["标准策略"]),
                ("personalized", ["个性化", "5G"]),
                ("nuisance", ["骚扰"]),
                ("malware", ["恶意软件"]),
            ):
                matched = [v for k, v in scores.items() if any(w in k for w in kw)]
                item[old_key] = matched[0] if matched else 0
            res.append(item)
        return res

    group = parse_block(
        ["高频", "小组得分"],
        ["小组名称"],
        ["小组总分", "总分", "合计"]
    )
    person = parse_block(
        ["高频", "个人得分"],
        ["组员"],
        ["个人得分", "总分", "合计"]
    )
    return {"group_score": group, "person_score": person}


def parse_group(rows):
    out = {"source_type": [], "requester": [], "content_ratio": [], "content_type": []}

    # 1. 需求来源类型分析（左侧表）
    idx = find_row(rows, "需求方类别")
    if idx >= 0:
        header = rows[idx]
        c_name = find_col(header, ["需求方类别"]) or 0
        c_cnt = find_col(header, ["数量"], start=c_name + 1, end=c_name + 4)
        c_ratio = find_col(header, ["占比"], start=c_name + 1, end=c_name + 4)
        c_req_cnt = find_col(header, ["需求方个数"], start=c_name + 1, end=c_name + 5)
        c_main = find_col(header, ["主要构成"], start=c_name + 1, end=c_name + 6)
        c_summary = find_col(header, ["工作内容总结"], start=c_name + 1, end=c_name + 6)
        for r in rows[idx + 1:]:
            name = clean_str(r[c_name]) if len(r) > c_name else ""
            if not name:
                break
            out["source_type"].append({
                "name": name,
                "count": to_num(r[c_cnt] if c_cnt >= 0 and len(r) > c_cnt else None),
                "ratio": to_num(r[c_ratio] if c_ratio >= 0 and len(r) > c_ratio else None),
                "requester_count": to_num(r[c_req_cnt] if c_req_cnt >= 0 and len(r) > c_req_cnt else None),
                "main_members": clean_str(r[c_main] if c_main >= 0 and len(r) > c_main else ""),
                "summary": clean_str(r[c_summary] if c_summary >= 0 and len(r) > c_summary else ""),
            })

    # 2. 需求方需求量分析（中间表）
    idx = -1
    for i, r in enumerate(rows):
        joined = " ".join(clean_str(x) for x in r)
        if "需求方" in joined and "合计" in joined:
            idx = i
            break
    if idx >= 0:
        header = rows[idx]
        c_name = find_col(header, ["需求方"], exclude=["类别", "个数"], start=6)
        if c_name < 0:
            c_name = 7
        c_total = find_col(header, ["合计"], exclude=["需求方"], start=c_name + 1)
        col_keys = {
            "emergency": find_col(header, ["应急响应"], start=c_name + 1, end=c_total if c_total > 0 else len(header)),
            "sms_fraud": find_col(header, ["短信引流", "涉诈"], start=c_name + 1, end=c_total if c_total > 0 else len(header)),
            "system_test": find_col(header, ["系统升级", "测试"], start=c_name + 1, end=c_total if c_total > 0 else len(header)),
            "project": find_col(header, ["项目管理"], start=c_name + 1, end=c_total if c_total > 0 else len(header)),
            "standard": find_col(header, ["标准策略"], start=c_name + 1, end=c_total if c_total > 0 else len(header)),
            "report": find_col(header, ["报告撰写"], start=c_name + 1, end=c_total if c_total > 0 else len(header)),
            "account": find_col(header, ["账号管理"], start=c_name + 1, end=c_total if c_total > 0 else len(header)),
            "whitelist": find_col(header, ["白名单"], start=c_name + 1, end=c_total if c_total > 0 else len(header)),
            "total": c_total,
        }
        for r in rows[idx + 1:]:
            name = clean_str(r[c_name]) if len(r) > c_name else ""
            if not name:
                break
            item = {"name": name}
            for k, c in col_keys.items():
                item[k] = to_num(r[c] if c >= 0 and len(r) > c else None)
            out["requester"].append(item)

    # 3. 需求内容占比（右侧表：从“既定流程名称”列往右找占比和数量，避免匹配到左侧表）
    idx = -1
    for i, r in enumerate(rows):
        joined = " ".join(clean_str(x) for x in r)
        if "既定流程名称" in joined:
            idx = i
            break
    if idx >= 0:
        header = rows[idx]
        c_name = find_col(header, ["既定流程名称"])
        c_ratio = -1
        c_cnt = -1
        if c_name >= 0:
            for c in range(c_name + 1, len(header)):
                h = clean_str(header[c])
                if not h:
                    continue
                if "占比" in h and c_ratio < 0:
                    c_ratio = c
                elif ("数量" in h or "条数" in h) and c_cnt < 0:
                    c_cnt = c
            for r in rows[idx + 1:]:
                name = clean_str(r[c_name]) if len(r) > c_name else ""
                if not name:
                    break
                out["content_ratio"].append({
                    "name": name,
                    "ratio": to_num(r[c_ratio] if c_ratio >= 0 and len(r) > c_ratio else None),
                    "count": to_num(r[c_cnt] if c_cnt >= 0 and len(r) > c_cnt else None),
                })

    # 4. 应急响应类型分析（底部独立表：内容类型 | 条数 | 占比 | 典型工作事项）
    idx = -1
    for i, r in enumerate(rows):
        if any("内容类型" in clean_str(x) for x in r):
            idx = i
            break
    if idx >= 0:
        header = rows[idx]
        c_name = find_col(header, ["内容类型"]) or 0
        c_cnt = find_col(header, ["条数", "数量"], start=c_name + 1, end=c_name + 5)
        c_ratio = find_col(header, ["占比"], start=c_name + 1, end=c_name + 5)
        c_typical = find_col(header, ["典型工作", "典型事项"], start=c_name + 1, end=c_name + 8)
        for r in rows[idx + 1:]:
            name = clean_str(r[c_name]) if len(r) > c_name else ""
            if not name or name == "合计":
                break
            out["content_type"].append({
                "name": name,
                "count": to_num(r[c_cnt] if c_cnt >= 0 and len(r) > c_cnt else None),
                "ratio": to_num(r[c_ratio] if c_ratio >= 0 and len(r) > c_ratio else None),
                "typical": clean_str(r[c_typical] if c_typical >= 0 and len(r) > c_typical else ""),
            })

    return out


def build_analysis(data):
    lines = []
    gs = [g for g in data.get("overview", {}).get("group_scores", []) if g.get("name")]
    if gs:
        top = max(gs, key=lambda x: (x.get("temp") or 0) + (x.get("cycle") or 0) + (x.get("hf") or 0))
        lines.append(f"小组综合得分中，{top['name']}在三类台账合计表现领先（临时 {top['temp']}、周期 {top['cycle']}、高频 {top['hf']}）。")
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
