#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Axure RP 10 原型功能清单提取工具

从 Axure 发布的 HTML 原型中提取站点地图，生成结构化的 Excel 功能清单。
支持在线 URL 和本地文件夹两种输入方式。

Usage:
    python axure_extractor.py --url "http://example.com/start.html"
    python axure_extractor.py --path "./prototype_folder"
    python axure_extractor.py --url "http://example.com/start.html" --depth 3 --output "功能清单.xlsx"
"""

import argparse
import json
import os
import re
import sys
from pathlib import Path
from urllib.parse import quote, urljoin

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ─────────────────────────────────────────────
# 1. Sitemap Data Extraction
# ─────────────────────────────────────────────

def extract_sitemap_from_url(url: str) -> tuple[dict, str]:
    """
    通过 Playwright 浏览器自动化从在线 Axure 原型提取 sitemap 数据。
    
    Returns:
        (sitemap_data, base_url) - sitemap JSON 和基础 URL
    """
    from playwright.sync_api import sync_playwright

    # 确保 URL 指向 start.html 或 index.html
    base_url = _normalize_base_url(url)
    target_url = base_url + "start.html" if not base_url.endswith(".html") else url

    print(f"[INFO] 正在通过浏览器访问: {target_url}")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()

        try:
            page.goto(target_url, wait_until="networkidle", timeout=30000)
            # 等待 Axure 框架加载完成
            page.wait_for_function(
                "() => window.$axure && window.$axure.document && window.$axure.document.sitemap",
                timeout=15000,
            )

            # 提取 sitemap 数据
            sitemap_data = page.evaluate(
                """() => {
                    const sitemap = window.$axure.document.sitemap;
                    return JSON.parse(JSON.stringify(sitemap));
                }"""
            )

            print(f"[INFO] 成功提取 sitemap 数据")
            return sitemap_data, base_url

        except Exception as e:
            print(f"[ERROR] 浏览器提取失败: {e}")
            raise
        finally:
            browser.close()


def extract_sitemap_from_local(folder_path: str) -> tuple[dict, str]:
    """
    从本地 Axure 发布文件夹中解析 data/document.js 提取 sitemap 数据。
    
    Returns:
        (sitemap_data, base_url) - sitemap JSON 和本地基础路径(file:// URL)
    """
    folder = Path(folder_path).resolve()
    document_js = folder / "data" / "document.js"

    if not document_js.exists():
        raise FileNotFoundError(f"找不到 data/document.js 文件: {document_js}")

    print(f"[INFO] 正在解析本地文件: {document_js}")

    content = document_js.read_text(encoding="utf-8")

    # Axure RP 10 的 document.js 格式:
    # $axure.loadDocument(function() { return { ... }; });
    # 我们需要提取 return 的 JSON 对象

    # 方法1: 用正则提取 sitemap 部分
    sitemap_data = _parse_document_js(content)

    if sitemap_data is None:
        raise ValueError("无法从 document.js 中解析 sitemap 数据")

    # 构建本地 file:// URL 作为基础链接
    start_html = folder / "start.html"
    if start_html.exists():
        base_url = start_html.as_uri().rsplit("start.html", 1)[0]
    else:
        base_url = folder.as_uri() + "/"

    print(f"[INFO] 成功从本地文件解析 sitemap 数据")
    return sitemap_data, base_url


def _normalize_base_url(url: str) -> str:
    """从 Axure URL 中提取基础 URL（去掉 hash 和文件名）"""
    # 去掉 hash
    url = url.split("#")[0]
    # 去掉查询参数
    url = url.split("?")[0]
    # 获取目录部分
    if url.endswith(".html"):
        url = url.rsplit("/", 1)[0] + "/"
    elif not url.endswith("/"):
        url += "/"
    return url


def _parse_document_js(content: str) -> dict | None:
    """
    解析 Axure RP 10 的 document.js 文件，提取 sitemap 数据。
    
    document.js 的一般结构:
    $axure.loadDocument(function() { return { sitemap: {...}, ... }; });
    """
    # 尝试匹配完整的 document 对象
    # 策略: 找到 return 后面的 JSON 对象
    match = re.search(r"return\s*(\{[\s\S]*\})\s*;?\s*\}\s*\)\s*;?\s*$", content)
    if not match:
        # 备选: 尝试直接找 sitemap 对象
        match = re.search(r'"sitemap"\s*:\s*(\{[\s\S]*?\})\s*,\s*"', content)
        if match:
            try:
                return json.loads(match.group(1))
            except json.JSONDecodeError:
                pass
        return None

    json_str = match.group(1)

    # Axure 的 JS 对象可能不是严格 JSON（键名无引号等）
    # 尝试直接解析
    try:
        doc = json.loads(json_str)
        return doc.get("sitemap", doc)
    except json.JSONDecodeError:
        pass

    # 如果直接解析失败，使用 JS 引擎执行
    # 回退方案：使用正则提取 sitemap 部分中的节点信息
    return _parse_sitemap_regex(content)


def _parse_sitemap_regex(content: str) -> dict | None:
    """
    正则回退方案：从 document.js 中提取 sitemap rootNodes。
    适用于 JS 对象无法直接当 JSON 解析的情况。
    """
    # 使用 Playwright 的 JS 引擎来解析（更可靠）
    try:
        from playwright.sync_api import sync_playwright

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page()

            # 使用空白页面执行 JS
            page.goto("about:blank")

            # 在浏览器中模拟 Axure 的加载过程
            sitemap_data = page.evaluate(
                """(jsContent) => {
                    let result = null;
                    const $axure = {
                        loadDocument: function(fn) {
                            const doc = fn();
                            result = doc.sitemap || doc;
                        }
                    };
                    eval(jsContent);
                    // 如果 loadDocument 没被调用，尝试其他方式
                    if (!result) {
                        try {
                            const fn = new Function('$axure', jsContent);
                            fn({ loadDocument: function(f) { result = f().sitemap; } });
                        } catch(e) {}
                    }
                    return result ? JSON.parse(JSON.stringify(result)) : null;
                }""",
                content,
            )

            browser.close()
            return sitemap_data
    except Exception as e:
        print(f"[WARN] JS 引擎解析失败: {e}")
        return None


# ─────────────────────────────────────────────
# 2. Sitemap Tree Traversal
# ─────────────────────────────────────────────

class SitemapNode:
    """表示站点地图中的一个节点"""

    def __init__(self, name: str, page_id: str, page_url: str, level: int, parent: str = ""):
        self.name = name
        self.page_id = page_id
        self.page_url = page_url
        self.level = level  # 0-based depth
        self.parent = parent  # 父节点名称

    def __repr__(self):
        indent = "  " * self.level
        return f"{indent}├── {self.name} (ID: {self.page_id})"


def flatten_sitemap(sitemap_data: dict, max_depth: int = 2) -> list[SitemapNode]:
    """
    将站点地图树扁平化为有序列表。
    
    Args:
        sitemap_data: Axure 的 sitemap 对象
        max_depth: 最大提取深度（1-based，2 表示提取到二级）
    
    Returns:
        扁平化的节点列表（按树的前序遍历顺序）
    """
    nodes = []
    skipped = []

    root_nodes = sitemap_data.get("rootNodes", [])

    def _traverse(node_list: list, level: int, parent_name: str):
        for node in node_list:
            if level >= max_depth:
                return

            try:
                # Axure RP 10 节点结构
                name = node.get("pageName", node.get("name", "未命名"))
                page_id = node.get("id", "")
                page_url = node.get("url", "")
                children = node.get("children", [])

                nodes.append(SitemapNode(
                    name=name,
                    page_id=page_id,
                    page_url=page_url,
                    level=level,
                    parent=parent_name,
                ))

                # 递归处理子节点
                if children:
                    _traverse(children, level + 1, name)

            except Exception as e:
                skipped.append({"node": str(node)[:100], "error": str(e)})

    _traverse(root_nodes, 0, "")

    if skipped:
        print(f"\n[WARN] 跳过了 {len(skipped)} 个异常节点:")
        for s in skipped:
            print(f"  - {s['error']}: {s['node']}")

    return nodes


# ─────────────────────────────────────────────
# 3. Excel Generation
# ─────────────────────────────────────────────

# 样式配置
HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
HEADER_FONT = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
CONTENT_FONT = Font(name="微软雅黑", size=10)
LINK_FONT = Font(name="微软雅黑", size=10, color="0563C1", underline="single")
LEVEL_FONTS = [
    Font(name="微软雅黑", size=11, bold=True),        # Level 0: 一级模块
    Font(name="微软雅黑", size=10, bold=True),         # Level 1: 二级模块
    Font(name="微软雅黑", size=10),                    # Level 2: 三级模块
    Font(name="微软雅黑", size=10, italic=True),       # Level 3+
]
LEVEL_FILLS = [
    PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid"),  # Level 0
    PatternFill(start_color="E9EFF7", end_color="E9EFF7", fill_type="solid"),  # Level 1
    PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid"),  # Level 2
    PatternFill(fill_type=None),                                                # Level 3+
]
THIN_BORDER = Border(
    left=Side(style="thin", color="B4C6E7"),
    right=Side(style="thin", color="B4C6E7"),
    top=Side(style="thin", color="B4C6E7"),
    bottom=Side(style="thin", color="B4C6E7"),
)

# Excel 列定义
COLUMNS = [
    {"header": "序号", "width": 8},
    {"header": "功能模块", "width": 40},
    {"header": "所属页面", "width": 20},
    {"header": "层级", "width": 10},
    {"header": "原型链接", "width": 50},
    {"header": "负责人", "width": 12},
    {"header": "预估工时(h)", "width": 14},
    {"header": "优先级", "width": 10},
    {"header": "状态", "width": 10},
]


def generate_excel(
    nodes: list[SitemapNode],
    base_url: str,
    output_path: str,
    is_local: bool = False,
):
    """
    生成格式化的 Excel 功能清单。
    
    Args:
        nodes: 扁平化的站点地图节点列表
        base_url: Axure 原型的基础 URL（用于构造超链接）
        output_path: Excel 输出路径
        is_local: 是否为本地模式
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "功能清单"

    # ── 设置列宽 ──
    for i, col in enumerate(COLUMNS, 1):
        ws.column_dimensions[get_column_letter(i)].width = col["width"]

    # ── 写入标题行 ──
    for i, col in enumerate(COLUMNS, 1):
        cell = ws.cell(row=1, column=i, value=col["header"])
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    ws.row_dimensions[1].height = 28

    # ── 写入数据行 ──
    for idx, node in enumerate(nodes, 1):
        row = idx + 1  # 第1行是表头

        # 序号
        ws.cell(row=row, column=1, value=idx).border = THIN_BORDER
        ws.cell(row=row, column=1).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row, column=1).font = CONTENT_FONT

        # 功能模块名称（带层级缩进）
        indent = "    " * node.level  # 4 spaces per level
        cell_name = ws.cell(row=row, column=2, value=f"{indent}{node.name}")
        cell_name.font = LEVEL_FONTS[min(node.level, len(LEVEL_FONTS) - 1)]
        cell_name.fill = LEVEL_FILLS[min(node.level, len(LEVEL_FILLS) - 1)]
        cell_name.alignment = Alignment(vertical="center", wrap_text=True)
        cell_name.border = THIN_BORDER

        # 所属页面（父节点名称）
        ws.cell(row=row, column=3, value=node.parent if node.parent else "（根级）").border = THIN_BORDER
        ws.cell(row=row, column=3).font = CONTENT_FONT
        ws.cell(row=row, column=3).alignment = Alignment(vertical="center")

        # 层级
        level_label = f"L{node.level + 1}"
        ws.cell(row=row, column=4, value=level_label).border = THIN_BORDER
        ws.cell(row=row, column=4).font = CONTENT_FONT
        ws.cell(row=row, column=4).alignment = Alignment(horizontal="center", vertical="center")

        # 原型链接（超链接）
        link_url = _build_page_url(base_url, node, is_local)
        cell_link = ws.cell(row=row, column=5, value=node.name)
        cell_link.hyperlink = link_url
        cell_link.font = LINK_FONT
        cell_link.alignment = Alignment(vertical="center")
        cell_link.border = THIN_BORDER

        # 预留空列：负责人、预估工时、优先级、状态
        for col in range(6, 10):
            cell = ws.cell(row=row, column=col, value="")
            cell.border = THIN_BORDER
            cell.font = CONTENT_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.row_dimensions[row].height = 24

    # ── 冻结表头 ──
    ws.freeze_panes = "A2"

    # ── 自动筛选 ──
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{len(nodes) + 1}"

    # ── 保存 ──
    wb.save(output_path)
    print(f"\n[SUCCESS] Excel 已生成: {os.path.abspath(output_path)}")
    print(f"[INFO] 共提取 {len(nodes)} 个功能模块")


def _build_page_url(base_url: str, node: SitemapNode, is_local: bool) -> str:
    """构造 Axure 页面的可跳转链接"""
    encoded_name = quote(node.name, safe="")
    # Axure RP 10 链接格式: start.html#id={id}&p={encoded_name}
    if is_local:
        # 本地模式：使用 file:// URL
        return f"{base_url}start.html#id={node.page_id}&p={encoded_name}"
    else:
        return f"{base_url}start.html#id={node.page_id}&p={encoded_name}"


# ─────────────────────────────────────────────
# 4. CLI Entry Point
# ─────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Axure RP 10 原型功能清单提取工具 — 自动提取站点地图并生成 Excel",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python axure_extractor.py --url "http://server/prototype/start.html"
  python axure_extractor.py --path "./my_prototype" --depth 3
  python axure_extractor.py --url "http://server/prototype/start.html" -o "功能清单.xlsx"
        """,
    )

    # 输入源（二选一）
    input_group = parser.add_mutually_exclusive_group(required=True)
    input_group.add_argument(
        "--url", "-u",
        help="Axure 原型的在线 URL（指向 start.html 或 index.html）",
    )
    input_group.add_argument(
        "--path", "-p",
        help="本地 Axure 发布文件夹的路径",
    )

    # 可选参数
    parser.add_argument(
        "--depth", "-d",
        type=int,
        default=2,
        help="提取深度（默认: 2，即提取到二级模块）",
    )
    parser.add_argument(
        "--output", "-o",
        default="功能清单.xlsx",
        help="输出 Excel 文件路径（默认: 功能清单.xlsx）",
    )

    args = parser.parse_args()

    # 参数验证
    if args.depth < 1:
        print("[ERROR] --depth 必须 >= 1")
        sys.exit(1)

    print("=" * 60)
    print("  Axure RP 10 原型功能清单提取工具")
    print("=" * 60)

    try:
        # Step 1: 提取 sitemap 数据
        is_local = False
        if args.url:
            print(f"\n[MODE] 在线模式")
            print(f"[URL]  {args.url}")
            sitemap_data, base_url = extract_sitemap_from_url(args.url)
        else:
            print(f"\n[MODE] 本地模式")
            print(f"[PATH] {args.path}")
            is_local = True
            sitemap_data, base_url = extract_sitemap_from_local(args.path)

        # Step 2: 扁平化站点地图树
        print(f"\n[INFO] 提取深度: {args.depth} 级")
        nodes = flatten_sitemap(sitemap_data, max_depth=args.depth)

        if not nodes:
            print("[WARN] 未提取到任何功能模块，请检查原型是否包含页面")
            sys.exit(0)

        # 打印提取结果预览
        print(f"\n[INFO] 提取到 {len(nodes)} 个功能模块:")
        print("-" * 40)
        for node in nodes:
            print(repr(node))
        print("-" * 40)

        # Step 3: 生成 Excel
        generate_excel(nodes, base_url, args.output, is_local=is_local)

        # Step 4: 汇总报告
        level_counts = {}
        for node in nodes:
            lvl = f"L{node.level + 1}"
            level_counts[lvl] = level_counts.get(lvl, 0) + 1

        print(f"\n[SUMMARY] 层级分布:")
        for lvl, count in sorted(level_counts.items()):
            print(f"  {lvl}: {count} 个模块")

    except FileNotFoundError as e:
        print(f"\n[ERROR] 文件未找到: {e}")
        sys.exit(1)
    except Exception as e:
        print(f"\n[ERROR] 提取失败: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
