#!/usr/bin/env python3
"""
半导体行业深度分析 PDF 转换脚本 (WeasyPrint版)
用法: python md_to_pdf.py input.md output.pdf [--title "报告标题"] [--author "作者"]

依赖: pip install weasyprint markdown --break-system-packages
"""

import ctypes, sys, os, re, argparse, markdown

# Patch: macOS Homebrew cffi dlopen fix
if sys.platform == 'darwin' and os.path.exists('/opt/homebrew/lib/libgobject-2.0.0.dylib'):
    import cffi
    _orig_dlopen = cffi.FFI.dlopen
    def _patched_dlopen(self, name, flags=0):
        try:
            return _orig_dlopen(self, name, flags)
        except OSError:
            brew_path = f'/opt/homebrew/lib/{name}'
            if os.path.exists(brew_path):
                return _orig_dlopen(self, brew_path, flags)
            brew_path2 = f'/opt/homebrew/lib/{name}.dylib'
            if os.path.exists(brew_path2):
                return _orig_dlopen(self, brew_path2, flags)
            raise
    cffi.FFI.dlopen = _patched_dlopen

# ── CSS 样式（精美升级版）──
CSS_TEMPLATE = """
@page {
    size: A4;
    margin: 22mm 18mm 22mm 18mm;

    @top-left {
        content: "HEADER_TEXT";
        font-family: "Droid Sans Fallback", "Noto Sans SC", Helvetica, Arial, sans-serif;
        font-size: 7.5pt;
        color: #b0b8c1;
        border-bottom: 0.5pt solid #e8ecf0;
        padding-bottom: 2.5mm;
    }

    @top-right {
        content: "";
        font-family: "Droid Sans Fallback", "Noto Sans SC", Helvetica, Arial, sans-serif;
        font-size: 7.5pt;
        color: #b0b8c1;
        border-bottom: 0.5pt solid #e8ecf0;
        padding-bottom: 2.5mm;
    }

    @bottom-center {
        content: "—  " counter(page) "  —";
        font-family: "Droid Sans Fallback", "Noto Sans SC", Helvetica, Arial, sans-serif;
        font-size: 8pt;
        color: #95a5a6;
        border-top: 0.5pt solid #e8ecf0;
        padding-top: 2mm;
    }
}

@page :first {
    @top-left { content: none; border: none; }
    @top-right { content: none; border: none; }
    @bottom-center { content: none; }
    margin: 0;
}

/* ========== 封面 ========== */
.cover-wrapper {
    display: flex;
    flex-direction: column;
    justify-content: center;
    align-items: center;
    height: 297mm;
    width: 210mm;
    page-break-after: always;
    background: linear-gradient(160deg, #0a1628 0%, #1a2a4a 40%, #1a3a5c 70%, #0d2137 100%);
    color: #ffffff;
    text-align: center;
    padding: 0 30mm;
    box-sizing: border-box;
}

.cover-wrapper .cover-accent-top {
    width: 80px;
    height: 3px;
    background: #4a90d9;
    margin-bottom: 30mm;
    border-radius: 2px;
}

.cover-wrapper h1 {
    font-size: 28pt;
    font-weight: 700;
    color: #ffffff;
    margin: 0 0 10mm 0;
    letter-spacing: 3pt;
    line-height: 1.3;
    border: none;
    page-break-before: avoid;
}

.cover-wrapper .subtitle {
    font-size: 12pt;
    color: #8ab4f8;
    margin-bottom: 8mm;
    letter-spacing: 4pt;
    font-weight: 300;
}

.cover-wrapper .cover-divider {
    width: 50%;
    border: none;
    border-top: 1pt solid rgba(138, 180, 248, 0.4);
    margin: 6mm auto;
}

.cover-wrapper .meta {
    font-size: 9.5pt;
    color: #8ab4f8;
    margin-bottom: 3mm;
    letter-spacing: 1pt;
}

.cover-wrapper .cover-footer {
    position: absolute;
    bottom: 20mm;
    font-size: 7.5pt;
    color: rgba(255,255,255,0.3);
    letter-spacing: 1pt;
}

/* ========== TOC（目录页） ========== */
.toc-page {
    page-break-after: always;
    padding-top: 10mm;
}

.toc-page h2 {
    font-size: 18pt;
    color: #1a3a5c;
    border-bottom: 2pt solid #1a3a5c;
    padding-bottom: 3mm;
    margin-bottom: 8mm;
    text-align: center;
}

.toc-entry {
    display: flex;
    justify-content: space-between;
    padding: 3mm 0;
    border-bottom: 0.5pt dotted #dce1e6;
    font-size: 10.5pt;
    color: #2c3e50;
    line-height: 1.6;
}

.toc-entry .toc-num {
    color: #4a90d9;
    font-weight: 600;
    min-width: 8mm;
}

.toc-entry .toc-title {
    flex: 1;
    margin-left: 3mm;
}

.toc-entry .toc-page-num {
    color: #95a5a6;
    font-size: 9.5pt;
    min-width: 10mm;
    text-align: right;
}

/* ========== 正文 ========== */
body {
    font-family: "Droid Sans Fallback", "Noto Sans SC", "Source Han Sans SC", Helvetica, Arial, sans-serif;
    font-size: 10pt;
    line-height: 1.8;
    color: #2c3e50;
    text-align: justify;
    orphans: 3;
    widows: 3;
}

/* ========== 标题层级 ========== */
h1 {
    font-size: 18pt;
    color: #1a3a5c;
    margin-top: 14mm;
    margin-bottom: 5mm;
    padding-bottom: 3mm;
    border-bottom: 2pt solid #1a3a5c;
    page-break-before: always;
    font-weight: 700;
    letter-spacing: 1pt;
}

h1:first-of-type {
    page-break-before: avoid;
}

h2 {
    font-size: 13.5pt;
    color: #1a5c3a;
    margin-top: 8mm;
    margin-bottom: 4mm;
    padding-left: 3mm;
    border-left: 3pt solid #1a5c3a;
    font-weight: 600;
}

h3 {
    font-size: 11.5pt;
    color: #2c6b9e;
    margin-top: 5mm;
    margin-bottom: 3mm;
    font-weight: 600;
}

h4 {
    font-size: 10.5pt;
    color: #5b2c6f;
    margin-top: 4mm;
    margin-bottom: 2mm;
    font-weight: 600;
}

/* ========== 段落 ========== */
p {
    margin-top: 1.5mm;
    margin-bottom: 1.5mm;
    text-indent: 2em;
}

/* ========== 关键数据高亮 ========== */
strong {
    color: #c0392b;
    font-weight: 700;
}

/* ========== 引用框 ========== */
blockquote {
    margin: 4mm 0;
    padding: 3mm 4mm 3mm 10mm;
    background: linear-gradient(90deg, #f0f4f8 0%, #f8fafc 100%);
    border-left: 3pt solid #4a90d9;
    color: #3d4f5f;
    font-size: 9.5pt;
    border-radius: 0 3pt 3pt 0;
}
blockquote p {
    margin: 1mm 0;
    text-indent: 0;
}

/* ========== 行内代码 ========== */
code {
    font-family: "JetBrains Mono", "Fira Code", "Courier New", Courier, monospace;
    background: #f0f2f5;
    color: #c0392b;
    padding: 0.5mm 1.5mm;
    border-radius: 2pt;
    font-size: 8.5pt;
}

/* ========== 代码块 ========== */
pre {
    background: #f5f7fa;
    border-left: 2pt solid #4a90d9;
    padding: 4mm;
    font-size: 8.5pt;
    overflow-x: auto;
    border-radius: 0 3pt 3pt 0;
    line-height: 1.5;
}

/* ========== 表格（精美版） ========== */
table {
    width: 100%;
    border-collapse: separate;
    border-spacing: 0;
    margin: 4mm 0;
    font-size: 9pt;
    border-radius: 4pt;
    overflow: hidden;
    box-shadow: 0 1pt 3pt rgba(0,0,0,0.08);
}

thead th {
    background: linear-gradient(135deg, #1a3a5c 0%, #2a5a7c 100%);
    color: white;
    padding: 3mm 3.5mm;
    text-align: left;
    font-weight: 600;
    font-size: 8.5pt;
    letter-spacing: 0.5pt;
}

thead th:first-child {
    border-top-left-radius: 4pt;
}

thead th:last-child {
    border-top-right-radius: 4pt;
}

tbody td {
    padding: 2.5mm 3.5mm;
    border-bottom: 0.5pt solid #e8ecf0;
    font-size: 9pt;
}

tbody tr:nth-child(even) {
    background: #f8fafc;
}

tbody tr:last-child td:first-child {
    border-bottom-left-radius: 4pt;
}

tbody tr:last-child td:last-child {
    border-bottom-right-radius: 4pt;
}

tbody tr:hover {
    background: #edf2f7;
}

/* ========== 关键指标卡片 ========== */
.metric-card {
    display: inline-block;
    background: linear-gradient(135deg, #f0f4f8 0%, #e8ecf0 100%);
    border-left: 3pt solid #4a90d9;
    padding: 3mm 5mm;
    margin: 2mm 0;
    border-radius: 0 4pt 4pt 0;
    font-size: 9.5pt;
}

/* ========== 分割线 ========== */
hr {
    border: none;
    border-top: 0.5pt solid #dce1e6;
    margin: 6mm 0;
}

/* ========== 列表 ========== */
ul, ol {
    margin: 2mm 0;
    padding-left: 8mm;
}
li {
    margin-bottom: 1mm;
    line-height: 1.7;
}

/* ========== 链接 ========== */
a {
    color: #2c6b9e;
    text-decoration: none;
}

/* ========== 图片 ========== */
img {
    max-width: 100%;
    height: auto;
    display: block;
    margin: 4mm auto;
    border-radius: 3pt;
    box-shadow: 0 1pt 4pt rgba(0,0,0,0.1);
}
"""


def generate_toc_html(md_text):
    """从 Markdown 生成目录 HTML"""
    toc_lines = []
    toc_lines.append('<div class="toc-page">')
    toc_lines.append('<h2>目 录</h2>')

    chapter_num = 0
    for line in md_text.split("\n"):
        stripped = line.strip()
        if stripped.startswith("## ") and not stripped.startswith("### "):
            chapter_num += 1
            title = stripped.lstrip("#").strip()
            # 跳过封面标题（第一个 h1 已在 md_to_html 中提取）
            toc_lines.append(
                f'<div class="toc-entry">'
                f'<span class="toc-title">{title}</span>'
                f'</div>'
            )
    toc_lines.append('</div>')
    return "\n".join(toc_lines)


def md_to_html(md_text, title="半导体深度分析", subtitle="半导体行业深度分析报告",
               meta_line="", author="张小曼"):
    """将 Markdown 转为带封面的 HTML"""

    html_body = markdown.markdown(
        md_text,
        extensions=['tables', 'fenced_code', 'nl2br', 'sane_lists'],
        output_format='html5'
    )

    # 提取第一个 h1 作为封面标题
    first_h1_match = re.search(r'<h1>(.*?)</h1>', html_body)
    if first_h1_match:
        extracted_title = first_h1_match.group(1)
        if not title or title == "半导体深度分析":
            title = extracted_title
        html_body = html_body.replace(first_h1_match.group(0), '', 1)

    # 提取元信息行
    if not meta_line:
        for line in md_text.split("\n"):
            stripped = line.strip().lstrip(">").strip()
            if "研究时间" in stripped or "代码" in stripped or "行业" in stripped:
                meta_line = stripped
                break

    # 只提取研究时间和行业信息用于封面展示
    cover_meta_parts = []
    if meta_line:
        for part in re.split(r'[|｜]', meta_line):
            part = part.strip()
            if part.startswith("研究时间") or part.startswith("行业"):
                cover_meta_parts.append(part)
    cover_display = " | ".join(cover_meta_parts) if cover_meta_parts else meta_line

    # 生成目录
    toc_html = generate_toc_html(md_text)

    css = CSS_TEMPLATE.replace("HEADER_TEXT", f"{title}  |  半导体行业深度分析")

    cover_html = f"""
    <div class="cover-wrapper">
        <div class="cover-accent-top"></div>
        <h1>{title}</h1>
        <div class="subtitle">{subtitle}</div>
        {"<div class='meta'>" + cover_display + "</div>" if cover_display else ""}
        <hr class="cover-divider">
        <div class="cover-footer">作者：{author} | {chr(169)} 半导体行业深度分析 | 仅供研究参考</div>
    </div>
    """

    full_html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <style>{css}</style>
</head>
<body>
{cover_html}
{toc_html}
{html_body}
</body>
</html>"""

    return full_html


def main():
    parser = argparse.ArgumentParser(description="半导体行业深度分析 Markdown → PDF")
    parser.add_argument("input", help="输入的 Markdown 文件路径")
    parser.add_argument("output", help="输出的 PDF 文件路径")
    parser.add_argument("--title", default=None, help="报告标题")
    parser.add_argument("--author", default="张小曼", help="作者名")
    args = parser.parse_args()

    with open(args.input, "r", encoding="utf-8") as f:
        md_text = f.read()

    meta_line = ""
    for line in md_text.split("\n"):
        stripped = line.strip().lstrip(">").strip()
        if "研究时间" in stripped or "代码" in stripped or "行业" in stripped:
            meta_line = stripped
            break

    html = md_to_html(md_text, title=args.title or "半导体深度分析", meta_line=meta_line, author=args.author)

    html_path = args.output.replace('.pdf', '.html')
    with open(html_path, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f"[OK] HTML 已生成: {html_path}")

    from weasyprint import HTML
    HTML(string=html).write_pdf(args.output)
    size_kb = os.path.getsize(args.output) / 1024
    print(f"[OK] PDF 已生成: {args.output} ({size_kb:.1f} KB)")


if __name__ == "__main__":
    main()
