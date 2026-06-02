# Axure Extractor

从 Axure RP 10 发布的 HTML 原型中自动提取功能清单，生成结构化的 Excel 文件，方便查看所有功能模块并分配给开发。

## 功能特性

- ✅ 支持**在线 URL** 和**本地文件夹**两种输入方式
- ✅ 自动解析 Axure RP 10 站点地图树
- ✅ 可配置提取深度（默认二级模块）
- ✅ Excel 中生成**可点击的超链接**，直接跳转到原型页面
- ✅ 层级缩进显示，清晰展示模块父子关系
- ✅ 预留空列（负责人、预估工时、优先级、状态），方便项目管理

## 安装

```bash
pip install -r requirements.txt
python -m playwright install chromium
```

## 使用方法

```bash
# 从在线 URL 提取（默认二级深度）
python axure_extractor.py --url "http://your-server/prototype/start.html"

# 从本地文件夹提取
python axure_extractor.py --path "./prototype_folder"

# 指定提取深度为 3 级
python axure_extractor.py --url "http://your-server/prototype/start.html" --depth 3

# 指定输出文件名
python axure_extractor.py --url "http://your-server/prototype/start.html" --output "我的功能清单.xlsx"
```

## 参数说明

| 参数 | 缩写 | 说明 | 默认值 |
|------|------|------|--------|
| `--url` | `-u` | Axure 原型的在线 URL | — |
| `--path` | `-p` | 本地 Axure 发布文件夹路径 | — |
| `--depth` | `-d` | 提取深度 | 2 |
| `--output` | `-o` | 输出 Excel 文件路径 | `功能清单.xlsx` |

> `--url` 和 `--path` 二选一，必须提供其中一个。

## 输出示例

生成的 Excel 包含以下列：

| 序号 | 功能模块 | 所属页面 | 层级 | 原型链接 | 负责人 | 预估工时(h) | 优先级 | 状态 |
|------|---------|---------|------|---------|--------|------------|--------|------|
| 1 | 系统管理 | （根级） | L1 | [链接] | | | | |
| 2 | &nbsp;&nbsp;&nbsp;&nbsp;用户管理 | 系统管理 | L2 | [链接] | | | | |

## 技术栈

- Python 3.x
- Playwright（浏览器自动化，在线模式）
- openpyxl（Excel 生成）
