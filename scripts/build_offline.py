import re
from pathlib import Path

def build_offline():
    html = Path("index.html").read_text(encoding="utf-8")
    data_text = Path("data/data.json").read_text(encoding="utf-8").replace("</", "<\\/")
    echarts_js = Path("echarts.min.js").read_text(encoding="utf-8").replace("</script>", "<\\/script>")

    echarts_pattern = r'<script\s+src=["\']https?://cdn\.jsdelivr\.net/npm/echarts@5/dist/echarts\.min\.js["\']\s*></script>'
    html, n_echarts = re.subn(
        echarts_pattern,
        lambda m: f"<script>{echarts_js}</script>",  # 使用 lambda 避免转义解析
        html,
        count=1,
    )
    if n_echarts == 0:
        raise RuntimeError("未找到 ECharts CDN 标签，请检查 index.html")

    inline_data_script = f"<script>window.__INLINE_DATA__ = {data_text};</script>\n"
    if "</head>" in html:
        html = html.replace("</head>", inline_data_script + "</head>", 1)
    else:
        html = inline_data_script + html

    fetch_pattern = r"fetch\(['\"]\.\/data\/data\.json\?t=['\"]\s*\+\s*Date\.now\(\)\)\s*\.then\(\s*\w+\s*=>\s*\w+\.json\(\)\s*\)"
    html, n_fetch = re.subn(
        fetch_pattern,
        lambda m: "Promise.resolve(window.__INLINE_DATA__)",  # 同样使用 lambda
        html,
    )
    if n_fetch == 0:
        raise RuntimeError("未匹配到 index.html 中的 fetch 逻辑，请检查 index.html 是否被改动")

    Path("_site/offline.html").write_text(html, encoding="utf-8")
    print("offline.html generated successfully")

if __name__ == "__main__":
    build_offline()
