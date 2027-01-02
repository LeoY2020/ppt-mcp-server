# PPT MCP Server

基于 [Model Context Protocol (MCP)](https://modelcontextprotocol.io) 的 PowerPoint（`.pptx`）解析服务器，让 AI 助手能够直接读取演示文稿中的文本、样式、表格、演讲者备注和文档结构。

[![npm version](https://img.shields.io/npm/v/ppt-mcp-server.svg)](https://www.npmjs.com/package/ppt-mcp-server)
[![License](https://img.shields.io/badge/license-MIT-blue.svg)](./LICENSE)
[![Node](https://img.shields.io/badge/node-%3E%3D18-green.svg)](https://nodejs.org)
[![MCP](https://img.shields.io/badge/MCP-stdio-purple.svg)](https://modelcontextprotocol.io)

## 功能特性

- **多种读取粒度**：读取整个演示文稿、指定幻灯片，或仅获取元数据与摘要
- **文本与样式**：提取段落、列表层级、对齐方式，以及粗体、斜体、下划线、字号、字体、颜色等文本样式
- **丰富元素**：支持表格（`a:tbl`）、图片、图表以及组合形状（`grpSp`，自动展开）
- **演讲者备注与版式**：解析每页的演讲者备注和幻灯片版式名称
- **正确排序**：依据 `presentation.xml` 关系映射输出幻灯片，而非仅按文件名排序
- **文档元数据**：标题、作者、主题、创建时间、修改时间
- **双输出格式**：`markdown`（人类可读）与 `json`（机器可读）
- **解析缓存**：同一文件在未修改时会复用解析结果，重复调用更快

## 工具一览

| 工具 | 说明 |
| --- | --- |
| `ppt_read_presentation` | 读取整个 PPTX 文件，返回所有幻灯片的内容与结构 |
| `ppt_get_slide` | 获取指定幻灯片（1-based 索引）的详细内容 |
| `ppt_get_info` | 仅获取文档元数据与每页内容摘要，开销最小 |

### `ppt_read_presentation`

| 参数 | 类型 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `file_path` | `string` | 必填 | PPTX 文件的绝对路径 |
| `include_styles` | `boolean` | `true` | 是否包含文本样式信息 |
| `include_positions` | `boolean` | `false` | 是否包含形状位置与尺寸（单位：pt） |
| `response_format` | `'markdown' \| 'json'` | `'markdown'` | 输出格式 |

### `ppt_get_slide`

| 参数 | 类型 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `file_path` | `string` | 必填 | PPTX 文件的绝对路径 |
| `slide_index` | `number` | 必填 | 幻灯片序号（从 1 开始） |
| `include_styles` | `boolean` | `true` | 是否包含文本样式信息 |
| `include_positions` | `boolean` | `true` | 是否包含形状位置与尺寸（单位：pt） |
| `response_format` | `'markdown' \| 'json'` | `'markdown'` | 输出格式 |

### `ppt_get_info`

| 参数 | 类型 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `file_path` | `string` | 必填 | PPTX 文件的绝对路径 |
| `response_format` | `'markdown' \| 'json'` | `'markdown'` | 输出格式 |

## 环境要求

- Node.js >= 18
- 仅支持 `.pptx` 格式（不支持旧版二进制 `.ppt`）

## 安装

### 通过 npm 使用（推荐）

无需手动安装，直接在 MCP 客户端中通过 `npx` 运行：

```bash
npx -y ppt-mcp-server@latest
```

也可以全局安装：

```bash
npm install -g ppt-mcp-server
ppt-mcp-server
```

### 从源码构建

```bash
git clone https://github.com/LeoY2020/ppt-mcp-server.git
cd ppt-mcp-server
npm install
npm run build
```

构建产物位于 `dist/index.js`。

### 通过 GitHub 直接运行

无需发布到 npm，`npx` 会自动拉取仓库并执行构建：

```bash
npx -y github:LeoY2020/ppt-mcp-server
```

> 该方式需要本机已安装 `git`。

## 配置 MCP 客户端

在 Claude Desktop、Cursor 或其他支持 MCP 的客户端配置文件中添加：

```json
{
  "mcpServers": {
    "ppt-mcp-server": {
      "command": "npx",
      "args": ["-y", "ppt-mcp-server@latest"]
    }
  }
}
```

使用本地源码构建产物：

```json
{
  "mcpServers": {
    "ppt-mcp-server": {
      "command": "node",
      "args": ["D:/path/to/ppt-mcp-server/dist/index.js"]
    }
  }
}
```

或者使用 `npx` 直接运行 GitHub 仓库：

```json
{
  "mcpServers": {
    "ppt-mcp-server": {
      "command": "npx",
      "args": ["-y", "github:LeoY2020/ppt-mcp-server"]
    }
  }
}
```

> Windows 路径请使用正斜杠（`/`）或双反斜杠（`\\`）。

## 使用示例

```json
{
  "file_path": "D:/docs/report.pptx",
  "response_format": "json"
}
```

读取第 2 页：

```json
{
  "file_path": "D:/docs/report.pptx",
  "slide_index": 2,
  "include_styles": true,
  "include_positions": true
}
```

Markdown 输出示例（节选）：

```markdown
## Slide 2

> **Notes:** 演讲者备注内容

### Title 1

**加粗文本** 与 *斜体文本*

### Table 2
| Name | Value |
| --- | --- |
| A | 1 |

*[Image: Picture 3 at (504, 72), size 72x72]*
```

## 输出格式

### Markdown

面向阅读的格式化文本，包含幻灯片标题、演讲者备注、段落样式、Markdown 表格以及图片/图表占位标记。

### JSON

```json
{
  "info": {
    "title": "Test Deck",
    "author": "Tester",
    "subject": "Parser verification",
    "created": "2026-01-01T00:00:00.000Z",
    "modified": "2026-01-01T00:00:00.000Z",
    "slideCount": 3
  },
  "slides": [
    {
      "index": 1,
      "id": "slide1",
      "layout": "Title Slide",
      "notes": "演讲者备注",
      "shapes": [
        {
          "id": "2",
          "name": "Title 1",
          "type": "text",
          "position": { "x": 0, "y": 0, "width": 0, "height": 0 },
          "paragraphs": [
            {
              "text": "Hello PPTX",
              "alignment": "center",
              "bullet": false,
              "runs": [
                {
                  "text": "Hello PPTX",
                  "bold": false,
                  "italic": false,
                  "underline": false,
                  "fontSize": 44,
                  "fontName": "Calibri",
                  "color": "000000"
                }
              ]
            }
          ]
        }
      ]
    }
  ]
}
```

## 项目结构

```text
ppt-mcp-server/
├── src/
│   ├── index.ts                  # MCP 服务器入口与工具定义
│   ├── services/
│   │   └── pptParser.ts          # PPTX 解析与缓存
│   └── types/
│       └── unzipper.d.ts         # unzipper 类型声明
├── package.json
├── tsconfig.json
└── README.md
```

## 开发

```bash
npm run dev     # 使用 tsx 监听源码变化
npm run build   # 编译 TypeScript 到 dist/
npm run start   # 运行编译后的服务器（stdio 传输）
npm run clean   # 清理 dist/
```

## 已知限制

- 仅支持 `.pptx`，不支持 `.ppt`、`.pptm` 等格式
- `file_path` 必须为绝对路径
- 占位符（Placeholder）形状若未在幻灯片内单独定义坐标，其 `position` 可能为 `0`（未继承版式/母版坐标）
- 不解析图表内部数据点，也不读取图片二进制内容
- 单次响应超过 50,000 字符会被截断，建议使用 `ppt_get_slide` 逐页读取大型演示文稿

## 许可证

[MIT](./LICENSE)

---

[![lastseen](https://img.shields.io/endpoint?url=https://lastseen.dev/badge/leoy2020/ppt-mcp-server)](https://lastseen.dev/entity/mcp/leoy2020/ppt-mcp-server)