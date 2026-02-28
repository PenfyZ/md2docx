# md2docx

将 Markdown 文件转换为格式精美的 Word 文档（`.docx`），支持 Markdown 语法与 HTML 标签混合内容，无需 Pandoc 或 LibreOffice，纯 Node.js 实现。

---

## 特性

- ✅ 支持完整 Markdown 语法（标题、列表、表格、代码块、引用、链接等）
- ✅ 支持 HTML 标签（`<b>`、`<table>`、`<ul>`、`<span style>` 等）
- ✅ 支持 HTML 实体解码（`&amp;`、`&nbsp;`、`&#x4E2D;` 等）
- ✅ 支持竖向键值对表格（常见于测试文档、需求文档）
- ✅ 支持内联颜色（`<font color>`、`<span style="color:...">`、CSS 颜色名/十六进制/rgb）
- ✅ 支持本地图片嵌入（`![alt](path)` 或 `<img src="...">`）
- ✅ 自动添加页码页脚
- ✅ A4 纸张、1 英寸页边距，开箱即用

---

## 效果预览

| Markdown 元素 | 转换效果 |
|---|---|
| `# 标题` | Word 标题样式（H1–H6，含颜色） |
| `**粗体**` / `<b>` | 粗体 |
| `*斜体*` / `<i>` | 斜体 |
| `<u>下划线</u>` | 下划线 |
| `~~删除线~~` / `<s>` | 删除线 |
| `<mark>高亮</mark>` | 黄色高亮 |
| `<sup>` / `<sub>` | 上标 / 下标 |
| `` `代码` `` | 灰底等宽字体 |
| 代码块 | 蓝色左边框 + 灰色背景 |
| `> 引用` | 灰色左竖线 + 缩进 |
| `---` | 水平分割线 |
| Markdown 表格 | 蓝色表头 + 斑马纹，居左对齐 |
| 竖向键值表格 | 浅蓝左列 + 白色右列 |
| HTML `<table>` | 完整渲染，支持 `colspan` |
| `[链接](url)` / `<a>` | 蓝色下划线超链接 |
| `![图片](path)` | 嵌入本地图片 |
| `<details>/<summary>` | 折叠内容展开显示 |

---

## 快速开始

### 环境要求

- [Node.js](https://nodejs.org) v14 或以上版本（安装后自带 npm）

### 安装

```bash
# 克隆项目
git clone https://github.com/PenfyZ/md2docx.git
cd md2docx

# 安装依赖
npm init -y
npm install docx
```

### 使用

```bash
# 基本用法（输出与输入文件同名）
node md2docx.js 你的文档.md

# 指定输出文件名
node md2docx.js 你的文档.md 输出文档.docx

# 查看帮助
node md2docx.js --help
```
---

## 支持的语法

### Markdown 标准语法

```markdown
# 一级标题
## 二级标题

**粗体**  *斜体*  ~~删除线~~  `行内代码`

[链接文字](https://example.com)
![图片描述](./image.png)

> 引用块

- 无序列表
  - 嵌套列表

1. 有序列表

---

| 列1 | 列2 | 列3 |
|-----|-----|-----|
| 内容 | 内容 | 内容 |
```

### 支持的 HTML 标签

**块级标签**

| 标签 | 说明 |
|------|------|
| `<h1>`~`<h6>` | 标题 |
| `<p>` `<div>` | 段落，支持 `align` 属性 |
| `<ul>` `<ol>` `<li>` | 列表，支持多级嵌套 |
| `<table>` `<thead>` `<tbody>` `<tr>` `<th>` `<td>` | 表格，支持 `colspan` |
| `<blockquote>` | 引用块 |
| `<pre>` `<pre><code>` | 代码块 |
| `<hr>` `<br>` | 分割线 / 换行 |
| `<details>` `<summary>` | 折叠块 |

**内联标签**

| 标签 | 说明 |
|------|------|
| `<b>` `<strong>` | 粗体 |
| `<i>` `<em>` | 斜体 |
| `<u>` | 下划线 |
| `<s>` `<del>` `<strike>` | 删除线 |
| `<mark>` | 高亮 |
| `<sup>` `<sub>` | 上标 / 下标 |
| `<code>` | 行内代码 |
| `<a href="">` | 超链接 |
| `<img src="">` | 本地图片 |
| `<font color="">` | 文字颜色 |
| `<span style="">` | 内联样式（color / font-weight / font-style / text-decoration） |

### 竖向键值对表格

适用于测试文档、需求文档中常见的竖向格式：

```markdown
测试编号 | TC-001
|----------|------|
测试项    | 登录功能
预期结果  | 登录成功
判定      | □通过 □不通过
```

转换后左列（字段名）浅蓝色背景加粗，右列（值）白色背景。

---

## 项目结构

```
md2docx/
├── md2docx.js          # 主程序
├── md2docx_setup.bat   # Windows 一键运行脚本
├── README.md           # 说明文档
└── example/
    └── sample.md       # 示例 Markdown 文件
```

---

## 依赖

| 包 | 版本 | 用途 |
|----|------|------|
| [docx](https://github.com/dolanmiu/docx) | ^9.x | 生成 .docx 文件 |

---

## 已知限制

- 不支持在线图片（`http://` / `https://` 开头的图片 URL 会显示为占位文字）
- 不支持 Markdown 脚注
- 复杂嵌套 HTML（如表格内嵌套表格）可能渲染为纯文本

---

## License

MIT
