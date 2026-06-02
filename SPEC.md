# SPEC：Axure 原型功能清单提取工具

## Problem Statement（问题陈述）

产品经理使用 Axure RP 10 设计原型并发布为 HTML，但项目管理时需要一份功能模块清单（Excel）来分配开发任务。目前这个清单完全依赖**人工梳理**——逐页浏览原型、手动记录功能名称和层级关系，效率低下且容易遗漏。需要一个自动化工具来解决这个问题。

## Proposed Solution（方案描述）

开发一个 **Python CLI 命令行工具**，能够自动解析 Axure RP 10 发布的 HTML 原型，提取站点地图中的功能模块树，并输出为格式化的 Excel 文件。

### 核心能力

| 能力 | 描述 |
|------|------|
| **输入方式** | 支持在线 URL 和本地文件夹两种方式 |
| **数据源** | 解析 `data/document.js` 中的 `$axure.document.sitemap` 对象 |
| **提取内容** | 功能模块名称、所属页面、层级关系（父子模块）、页面路径（Excel 超链接） |
| **提取深度** | 可配置，默认提取到二级模块 |
| **过滤规则** | 不过滤，全部提取 |
| **异常处理** | 静默跳过问题页面，最后汇总报告跳过项 |

### Excel 输出格式

- **层级缩进**显示功能模块名称（大纲效果）
- 页面路径为**可点击的 Excel 超链接**
- 预留空列：**负责人、预估工时、优先级、状态**

### 命令示例

```bash
# 从在线 URL 提取（默认二级深度）
python axure_extractor.py --url "http://10.3.4.221:3400/AI/考点AI/考点行为分析_v3.0.1/start.html"

# 从本地文件夹提取，指定深度为3
python axure_extractor.py --path "./prototype_folder" --depth 3

# 指定输出文件名
python axure_extractor.py --url "http://example.com/start.html" --output "功能清单.xlsx"
```

## Technical Constraints（技术约束）

- **语言**：Python 3.x
- **Axure 版本**：Axure RP 10（数据来自 `data/document.js`）
- **在线模式**：需要通过浏览器自动化（Playwright/Selenium）执行 JS 来获取 `$axure.document.sitemap`
- **本地模式**：直接解析 `data/document.js` 文件提取 sitemap JSON 数据
- **依赖库**：openpyxl（Excel 生成）、Playwright（浏览器自动化，仅在线模式需要）
- **运行环境**：Windows

## Non-goals（明确不做的事）

- ❌ 不提取页面截图/缩略图
- ❌ 不提取交互逻辑（点击跳转等）
- ❌ 不做自动分配开发人员的智能推荐
- ❌ 不生成甘特图/项目计划
- ❌ 不做版本差异对比（归入后续迭代）

## Success Criteria（成功标准）

1. **准确率 100%**：提取的功能清单与 Axure 站点地图中的内容完全一致——不遗漏、不重复
2. **层级正确**：父子关系与原型中的站点地图树结构完全匹配
3. **链接可用**：Excel 中的超链接点击后能正确跳转到对应原型页面
4. **深度可控**：`--depth` 参数能正确控制提取层级，默认值为 2
5. **双模式可用**：在线 URL 和本地文件夹两种输入方式均能正常工作

## Technical Analysis（技术分析）

### Axure RP 10 HTML 结构

通过分析样例原型 `http://10.3.4.221:3400/AI/考点AI/考点行为分析_v3.0.1/start.html`，确认以下结构：

#### 站点地图数据源
- 数据存储在 `data/document.js` 文件中
- 通过 `window.$axure.document.sitemap.rootNodes` 可访问完整的站点地图树
- 每个节点包含：`id`、`pageName`（页面名称）、`url`（文件名）、`children`（子节点数组）

#### HTML DOM 结构
```html
<div id="sitemapTreeContainer">
  <ul class="sitemapTree">
    <li class="sitemapNode sitemapLeafNode">      <!-- 叶子节点 -->
      <a class="sitemapPageLink" nodeurl="页面.html">
        <span class="sitemapPageName">页面名称</span>
      </a>
    </li>
    <li class="sitemapNode sitemapExpandableNode"> <!-- 可展开节点 -->
      <a class="sitemapPageLink" nodeurl="父页面.html">
        <span class="sitemapPageName">父页面名称</span>
      </a>
      <ul> <!-- 子节点列表 --> </ul>
    </li>
  </ul>
</div>
```

#### 页面链接格式
```
{base_url}/start.html#id={node.id}&p={url_encoded_page_name}
```

#### 样例原型站点地图
```
├── 版本迭代 (ID: v51wn4)
├── 考点_验证异常记录 (ID: 4245fv)
│   ├── 新增和删除 (ID: koyah5)
│   └── 问题修改 (ID: 8innw8)
├── 考点网页端_审核页面 (ID: 0aahe3)
├── 上级_验证异常记录 (ID: mhecuv)
├── 上级_字段取消 (ID: a9lfnx)
└── 视频上传端口(考点、私有云) (ID: qslfgm)
```
