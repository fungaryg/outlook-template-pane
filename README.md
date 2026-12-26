# Outlook 邮件模板助手（GitHub Pages 版）

纯静态零后端的 Outlook Classic 邮件模板与常用短语插入面板，已配置指向：
`https://fungaryg.github.io/outlook-template-pane/`

> 本仓库 **不包含任何预设模板内容**（`seed.js` 为空数组），模板数据仅保存在使用者本机 Outlook 加载项的 `localStorage` 中，互不混淆。

## 主要功能

- **模板与短语分区**：区分 `tpl`（模板）与 `snip`（短语），支持标签与关键词实时搜索、置顶收藏。
- **用户可配置插入字体样式**：右上角「设置」中可自定义字体、字号、颜色、行距、段间距，带实时效果预览；也可随时关闭自定义样式、跟随 Outlook 默认字体。
- **占位符填写**：自动识别 `{变量名}`（兼容 `{{变量名}}`），例如 `{NAME}`、`{DATE}`（自动预填当天日期，支持 `YYYY-MM-DD` / `DD MMM YYYY` / `DD/MM/YYYY`）。
- **多种插入方式**：光标处插入、插入到开头（适合回复长邮件）、替换全文（带二次确认）；支持可选联动填入默认主题和抄送。
- **备份与同步**：本地增删改存于 `localStorage`，支持一键导出 / 导入 **JSON**，也支持导入 `window.SEED = [...]` 形式的 **.js** 文件。

## 导入自己的模板

1. 打开面板右上角「设置」→「导入 JSON / JS」，选择自己的 `.json` 备份或 `.js` 模板文件。
2. 支持两种格式：
   - 导出的 JSON 备份：`{ "items": [...], "prefs": {...} }` 或直接是模板数组 `[...]`；
   - JS 文件：`window.SEED = [ { "name": "...", "tag": "...", "kind": "tpl", "subject": "", "body": "..." } ];`
3. 导入会覆盖当前列表；建议先「导出 JSON」备份。

## 部署到 GitHub Pages

1. 将本目录所有文件推送到 `https://github.com/fungaryg/outlook-template-pane` 仓库根目录（包含 `assets/` 文件夹）。
2. 在仓库 **Settings → Pages** 中，Source 选择 `Deploy from a branch`，分支选 `main`、目录选 `/ (root)`，保存。
3. 等待约 1 分钟，访问 `https://fungaryg.github.io/outlook-template-pane/` 确认能正常打开预览界面。

## 加载到 Outlook Classic

> 说明：Outlook 网页加载项需要 Microsoft 365 / Exchange / Outlook.com 账户；纯本地 IMAP/POP 账户通常不支持加载。

1. 浏览器打开 `https://aka.ms/olksideload`，几秒后弹出 **Outlook 加载项** 对话框（也可在经典 Outlook 里点 **文件 → 信息 → 管理加载项**）。
2. 左侧选择 **我的加载项** → 页面底部「自定义加载项」点击 **添加自定义外接程序 → 从文件添加…**。
3. 上传本仓库中的 `manifest.xml` 并确认安装。
4. 重启 **Outlook Classic** 客户端，新建或回复邮件时，在顶部功能区即可看到 **「插入模板」** 按钮。