# 邮件链接爬取项目

## 项目简介

这是一个用于从邮件中提取链接、抓取网页正文、整理结果并导出报表的爬虫项目。

项目整体流程是：

1. 从邮件表格中提取可爬取链接
2. 对每个链接进行网页抓取
3. 先尝试普通 HTTP 抓取，再用浏览器渲染兜底
4. 抽取正文内容并保存
5. 汇总为 Excel、PDF，并对失败链接发送告警邮件

---

## 技术栈

- **Python**：项目主语言
- **pandas**：读取和处理 Excel 数据
- **openpyxl**：Excel 文件读写
- **httpx**：异步 HTTP 请求
- **trafilatura**：网页正文提取
- **Playwright**：动态页面渲染、PDF 生成
- **asyncio**：并发抓取
- **win32com / Outlook COM**：失败链接邮件通知
- **hashlib / urllib.parse**：URL 清洗、SafeLinks 还原、ID 生成

---

## 文件说明

### 1. `1.clean.py`

负责从邮件正文中提取链接，并清洗成可爬取的目标地址。

主要功能：

- 读取 `Email_Index0.xlsx` 和 `Email_Index1.xlsx`
- 只处理 `clawling = N` 的邮件
- 从 `email_body` 中抽取链接
- 过滤无效链接、图片链接、目录页、黑名单域名等
- 处理 Outlook SafeLinks
- 输出：
  - `Email_Index_with_links.xlsx`
  - `links.xlsx`
- 同时把已处理记录标记为 `clawling = Y`

### 2. `2.clawing.py`

负责抓取 `links.xlsx` 中的链接正文，是项目的核心爬虫脚本。

主要功能：

- 读取 `links.xlsx`
- 对每个链接先做 HTTP 抓取
- 如果正文过短或抓取失败，再用 Playwright 渲染页面兜底
- 用 `trafilatura` 提取正文内容
- 保存成功结果到 `output/articles.ndjson`
- 保存失败结果到 `output/failures.ndjson`
- 支持重新重试失败链接
- 支持 SafeLinks 还原、URL 规范化、内容长度判断

### 3. `3.jsontoexcel.py`

负责把爬虫输出的 NDJSON 结果转成 Excel，并生成最终汇总表。

主要功能：

- 读取 `output/articles.ndjson`
- 生成 `output/articles.xlsx`
- 将 `extracted` 字段展开成多个列
- 合并 `Email_Index0.xlsx` 和爬取结果
- 生成最终文件 `Z_Final_email_with_links.xlsx`
- 清理中间临时文件

### 4. `4.sendemails.py`

负责把失败链接通过 Outlook 发送通知邮件。

主要功能：

- 读取 `output/failures.ndjson`
- 过滤指定黑名单域名
- 生成失败链接邮件内容
- 通过 Outlook COM 发送告警邮件
- 如果没有有效失败记录，则不发送

### 5. `5.outputpdf.py`

负责把邮件正文和爬取正文合并后导出为 PDF。

主要功能：

- 读取 `Z_Final_email_with_links.xlsx`
- 读取邮件正文和抓取正文
- 合并生成一个完整 HTML 页面
- 使用 Playwright 导出 PDF
- 生成文件到 `Email body and clean clawing/`
- 使用 ledger 记录已处理邮件，避免重复生成

---

## 处理流程

建议按下面顺序执行：

1. **提取链接**
   - 运行 `1.clean.py`
   - 生成 `links.xlsx`

2. **抓取正文**
   - 运行 `2.clawing.py`
   - 生成 `output/articles.ndjson` 和 `output/failures.ndjson`

3. **转成 Excel**
   - 运行 `3.jsontoexcel.py`
   - 生成 `output/articles.xlsx` 和 `Z_Final_email_with_links.xlsx`

4. **发送失败告警**
   - 运行 `4.sendemails.py`
   - 把失败链接发到 Outlook 邮箱

5. **生成 PDF**
   - 运行 `5.outputpdf.py`
   - 生成邮件正文与爬取正文合并后的 PDF 文件

---

## 输入文件

项目主要依赖以下输入文件：

- `Email_Index0.xlsx`
- `Email_Index1.xlsx`

其中常见字段包括：

- `email_subject`
- `email_time`
- `email_body`
- `clawling`

---

## 输出文件

常见输出如下：

- `Email_Index_with_links.xlsx`
- `links.xlsx`
- `output/articles.ndjson`
- `output/failures.ndjson`
- `output/articles.xlsx`
- `Z_Final_email_with_links.xlsx`
- `Email body and clean clawing/*.pdf`
- `Email_Index3_ledger.xlsx`

---

## 运行环境要求

- Python 3.x
- 已安装以下依赖：
  - `pandas`
  - `openpyxl`
  - `httpx`
  - `trafilatura`
  - `playwright`
  - `pywin32`
- 如果要生成 PDF 或使用浏览器兜底抓取，需要安装 Playwright 对应浏览器
- 如果要发送失败邮件，需要本机配置 Outlook

---

## 运行顺序示例

```bash
python 1.clean.py
python 2.clawing.py
python 3.jsontoexcel.py
python 4.sendemails.py
python 5.outputpdf.py
```

---

## 配置说明

### 浏览器选择

脚本默认优先使用系统安装的 Edge，失败后会回退到 Playwright 自带 Chromium。

如需手动指定浏览器，可设置环境变量：

- Windows：`set BROWSER_CHANNEL=chrome`
- Mac / Linux：`export BROWSER_CHANNEL=chrome`

可选值：

- `msedge`
- `chrome`
- 空字符串：使用 Playwright 自带 Chromium

---

## 常见问题

### 1. 为什么有些链接抓取失败？

可能原因：

- 页面需要浏览器渲染
- 链接已失效
- 网站有反爬限制
- 页面正文太短或结构异常

### 2. 为什么失败邮件没有发送？

可能原因：

- `output/failures.ndjson` 为空
- 失败记录全部被黑名单过滤
- 本机 Outlook 未配置好

### 3. 为什么 PDF 没有生成？

可能原因：

- `Z_Final_email_with_links.xlsx` 不存在
- 对应行的正文为空
- Playwright 浏览器未正确安装

---

## 维护建议

- 保持 `Email_Index0.xlsx` 和 `Email_Index1.xlsx` 的字段一致
- 每次跑完先看 `output/failures.ndjson`
- 如果网页结构变化大，优先检查 `trafilatura` 抽取结果
- 如果动态页面多，考虑增加浏览器渲染命中率

---

## 项目目标

这个项目的目标是：

- 自动从邮件中抽取链接
- 自动抓取网页正文
- 自动生成可查看、可分享、可归档的结果
- 自动把失败项发出来，方便人工处理

