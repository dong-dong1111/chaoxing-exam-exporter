# 学习通试题导出器（chaoxing-exam-exporter）

把学习通里的**考试详情（查看详情）**和**作业详情**页面一键导出成：

- **Word（.docx）打印版**：标题、大题、题干、选项、答案、解析、知识点排版好，**简答题的图片答案会自动下载并嵌入**，可直接打印复习
- **Excel（.xlsx）题库表**：含「试卷信息 / 题目与答案 / 仅题目（自测卷）」三张表，可按题型、作答结果筛选

> 支持的两种页面：
> 1. 考试详情：`https://mooc1.chaoxing.com/exam-ans/exam/test/reVersionPaperMarkContentNew?...`
> 2. 作业详情：`https://mooc1.chaoxing.com/mooc-ans/mooc2/work/view?...`

> 同系列工具：
> - 章节 PPT 下载：[chaoxing-ppt-downloader](https://github.com/dong-dong1111/chaoxing-ppt-downloader)
> - 课程「资料」区文件下载：[chaoxing-ziliao-downloader](https://github.com/dong-dong1111/chaoxing-ziliao-downloader)

## 下载即用（推荐）

到本仓库 [Releases](../../releases/latest) 下载 `chaoxing-exam-exporter-v1.0.1-win64.zip`（约 23 MB）：

1. 解压 → 双击 **`学习通试题导出器.exe`**（免安装 Python，Win10/11 64 位）
2. 浏览器登录学习通，打开「考试详情（查看详情）」或「作业详情」页面
3. 复制地址栏**完整网址** → 粘到程序里（或点「从剪贴板读取」）
4. Cookie 一栏：手动填写 —— 浏览器 F12 → 网络(Network) → 刷新页面 → 点任一请求 → 复制请求头里 `Cookie` 的整段值，粘贴到输入框（或先复制再点「粘贴」）
5. 点 **开始导出**，结果保存在程序目录的 `导出试题\` 下（可自行改目录）

> 注意：程序不再自动读取浏览器 Cookie，Cookie 仅由你手动粘贴，且只保存在本机 `.exam_config.json` 中用于下次自动填入，不要把这个文件发给别人。

## 导出内容

**Word（.docx）**
- 顶部：名称、题量、满分、时间、得分、导出时间
- 每题：`序号.（题型）题干` + 选项（A/B/C/D…）
- 答案区：`【正确答案】`、`【我的答案】（正确/错误/部分正确/未作答）`、`【得分】`、`【难易度】`、`【知识点】`、`【答案解析】`
- 简答题的图片答案自动嵌入；填空题 / 程序题的答案按行保留格式（代码用等宽字体）
- 试卷有多个大题时按 `一. 单选题`、`二. 判断题`、`三. 填空题`、`四. 简答题` 分节

**Excel（.xlsx）**
- `试卷信息`：页面类型、名称、题量、满分、时间、得分、各大题题数
- `题目与答案`：序号 / 大题 / 题型 / 题干 / 选项A–F / 我的答案 / 正确答案 / 作答结果 / 得分 / 答案解析 / 知识点 / 难易度 / 题干图片 / 答案图片；表头冻结、可筛选，答对答错有底色
- `仅题目`：去掉答案的自测卷

答案图片会下载到 `导出试题\图片\` 下，Excel 中填的是相对路径，Word 里直接嵌入。

## 命令行用法（可选）

```bash
pip install -r requirements.txt

# 导出考试详情页
python chaoxing_paper.py "https://mooc1.chaoxing.com/exam-ans/exam/test/reVersionPaperMarkContentNew?..." -o "导出试题"

# 导出作业详情页
python chaoxing_paper.py "https://mooc1.chaoxing.com/mooc-ans/mooc2/work/view?..." -o "导出试题"

# 手动指定 Cookie / 只要一种格式
python chaoxing_paper.py "<网址>" --cookie "..." --no-docx
```

打包好的 exe 同样支持命令行（会写日志到同目录 `last_export_log.txt`）：

```bat
学习通试题导出器.exe "<网址>" -o "D:\导出试题"
```

Cookie 获取方式：仅手动提供 —— 程序界面输入框或 `--cookie` 参数；不填写时会按匿名访问尝试，多数页面会跳转登录页。

## 常见问题

**Q：提示「被重定向到登录页」或「没解析到题目」？**
Cookie 失效或复制的不是详情页网址。先在浏览器重新登录学习通，打开「作业详情」或「考试详情（查看详情）」再复制地址栏完整网址；Cookie 需重新按 F12 复制粘贴。

**Q：怎么获取 Cookie？**
浏览器登录学习通并打开目标页面后按 F12 → 网络(Network) → 刷新页面 → 点任一请求 → 在请求头里找到 `Cookie`，复制冒号后的整段值，粘贴到程序输入框（可先复制再点「粘贴」按钮，带 `Cookie:` 前缀也能自动去掉）。Cookie 有时效，失效后重新复制一次即可。

**Q：「我的答案」全是「未作答」？**
考试详情页本身没有提交过答案时（例如考前预览/查看试卷），页面里「我的答案」为空，导出会如实标为「未作答」，正确答案不受影响。

**Q：简答题的正确答案是一张图？**
程序会自动下载答案图片并嵌入 Word，同时保存到 `图片\` 文件夹；Excel「答案图片」列记录对应文件。

**Q：没有「难易度」/「解析」？**
作业详情页可能不提供难易度或解析，页面没有的字段导出后为空，不会出错。

## 项目结构

```
chaoxing-exam-exporter/
├── chaoxing_paper.py      # 核心：抓取 + 解析（考试/作业两种页）+ 导出 Excel/Word
├── paper_exporter.pyw     # 图形界面（也可命令行调用）
├── 一键导出试题.bat        # Windows 双击启动 GUI（有 exe 时优先启动 exe）
├── 安装依赖.bat            # 一键 pip install -r requirements.txt
├── build_exe.bat          # 用 PyInstaller 重新打包 exe
├── requirements.txt
├── app.ico
├── LICENSE                # MIT
└── .gitignore             # 已排除 Cookie 配置、导出产物、打包目录
```

## 说明

- 仅用于个人学习、复习时整理自己账号内可见的题目，请勿传播他人课程内容或用于商业用途。
- 页面结构升级可能导致解析失败；届时可提 Issue 或自行调整 `chaoxing_paper.py` 里的选择器。
