import json
from pathlib import Path
from datetime import datetime

SAMPLE_EXCEL = Path("sample.xlsx")
OUTPUT = Path("data/data.json")
OUTPUT.parent.mkdir(parents=True, exist_ok=True)

if SAMPLE_EXCEL.exists():
    import pandas as pd
    df = pd.read_excel(SAMPLE_EXCEL)
    records = df.to_dict(orient="records")
else:
    # 表格还没定结构时，先用占位数据跑通流水线
    records = [
        {"month": "2026-01", "category": "示例A", "value": 100},
        {"month": "2026-02", "category": "示例B", "value": 200},
        {"month": "2026-03", "category": "示例C", "value": 150},
    ]

payload = {
    "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    "rows": records,
}

with open(OUTPUT, "w", encoding="utf-8") as f:
    json.dump(payload, f, ensure_ascii=False, indent=2)

print("data.json generated:", OUTPUT)
