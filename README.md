# S1 Sheets

把 Stage1st 论坛（`stage1st.com/2b/`）伪装成一个 Excel 工作簿的 Tampermonkey 脚本。
打开论坛时看到的是「2026年度预算_终稿v7.xlsx」：功能区、名称框、公式栏、网格、工作表标签、状态栏一应俱全，
打开的那一页论坛内容被放进最后的 `S1论坛` 工作表，帖子被放进以楼层为行的新工作表。

## 安装

1. 浏览器装 [Tampermonkey](https://www.tampermonkey.net/)。
2. Tampermonkey 面板 → 添加新脚本，粘贴 `stage1st-sheets.user.js` 全文，保存。
3. 打开 <https://stage1st.com/2b/>。首次加载会看到预算工作簿。

命令行安装：`curl -sL <raw-url> | pbcopy`，再粘贴到面板。

## 操作

| 操作 | 效果 |
| --- | --- |
| 点击「S1论坛」标签 | 当前页面的帖子列表变成工作表（列：序号/标题/作者/回复/查看/最后回复/最后发表） |
| 双击标题单元格，或 Ctrl/Cmd+单击，或选中后回车 | 用该帖内容新建工作表（列：楼层/作者/时间/内容），不离开表格界面 |
| 点击「下一页 →」单元格（同样双击/⌘+单击） | 抓取下一页帖子列表，新增「论坛 第N页」工作表 |
| 拖动选择区域 | 状态栏实时显示 `平均值 / 计数 / 求和`，名称框显示 `A3:E7`，公式栏显示公式或原文 |
| 方向键 / Tab / Enter / Home / End / PageDown | 移动活动单元格 |
| Ctrl/Cmd+C | 以 TSV 复制选区（可直接粘进真表格） |
| **Alt+Shift+X** | 切回原论坛页面；再按一次回到表格 |

## 实现

- 单文件、无依赖、无网络资源，`@grant none`。
- 数据模型：`Workbook { file, sheets[], active }`，`Sheet { id, name, columns[], rows[], next }`，`Row { cells[], formulas?, href? }`。
  页面解析只在两个边界函数里发生（`readForum` / `readThread`），渲染层不接触论坛 DOM。
- 伪造的预算数据在代码里计算派生列（剩余、使用率、差异），数字自洽，不是硬编码的合计。
- 论坛原内容整个移出视图（`hidden` 容器），不删除；`Alt+Shift+X` 用 `localStorage` 标记 + 重载恢复。
- 抓取新页面用同源 `fetch` + `DOMParser`，沿用登录态；失败时状态栏报错，工作簿保持可用。

## 演示与验证

```sh
node demo/harness.mjs                     # 生成 dist/harness/，把脚本内联进示例页
python3 -m http.server 8899 -d dist/harness
```

`demo/forum.html`、`demo/thread.html` 按 Discuz 模板手写的示例页（选择器取自 RSSHub 的 `saraba1st` 路由，
该路由能稳定抓取本站）。打开 `http://127.0.0.1:8899/forum.html` 即可离线复现整个界面。

## 已知限制

- 只覆盖 `stage1st.com/2b/` 下的论坛列表与帖子页；搜索页、个人中心、发帖表单仍走原页面（会被隐藏）。
- **不绕过站点的人机验证**。站点前置阿里云 ESA 滑块，脚本遇到验证页时什么都不做（不覆盖页面、不改标题），抓到验证页时状态栏提示「站点要求人机验证」，不会生成空工作表。正常浏览时你的浏览器已通过验证，脚本的同源 `fetch` 复用同一份 cookie，因此无需额外处理。
- 站点的 WAF 对无头浏览器不友好，本项目只在本地示例页上做过自动化验证；真实页面依赖上述选择器。
- 单元格不可编辑，复制、选择、翻页、开帖可用；这是伪装壳，不是真表格。

## 免责

仅用于让本机屏幕在上班时间看起来像在处理表格。不绕过任何权限、不批量抓取、不修改站点数据。
