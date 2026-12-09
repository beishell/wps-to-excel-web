# WPS 表格转 Microsoft Excel 兼容版（Win / Mac 跨平台 + Office 加载项）

纯前端本地转换工具，解决 WPS 表格在 Microsoft Office Excel 中的两大常见兼容性问题：
1. **图片不显示 / 变成 `=DISPIMG("ID_...", 1)` 公式**：无损将 WPS 嵌入单元格图片转换为 Excel 标准浮动图片，保持原图比例居中贴合单元格并随单元格大小/位置变化。
2. **报错「未启用宏，但包含启用宏的内容」打不开**：自动清理 `.xlsx` 中残留的 Excel 4.0 宏名称定义（如 `EVALUATE(#REF!)`、`GET.CELL(...)` 等）以及 WPS 私有 XML 部件。

> **100% 本地离线处理**：所有解压与转换均在你的电脑浏览器内存中完成，报价单与表格文件不会上传至任何服务器。

---

## 用法一：单文件离线版（OneDrive 双端同步，零配置，最推荐）

直接使用仓库中的单文件 [WPS转Excel兼容版.html](./WPS转Excel兼容版.html)：
- 放进你的 **OneDrive** 文件夹，Windows、Mac、iPad 随时双击用浏览器打开即可使用。
- 支持拖入单个或多个 `.xlsx`/`.xlsm` 文件，也支持选择整个文件夹一键批量转换并打包下载 `.zip`。

---

## 用法二：部署到 GitHub Pages 并作为 Office Web Add-in 装进 Win / Mac Excel

### 1. 上传到 GitHub 并开启 GitHub Pages
1. 在 GitHub 上新建一个公开仓库，例如 `wps-to-excel-web`。
2. 在本目录打开终端，推送代码（将 `beishell` 换成你的 GitHub 用户名）：
   ```bash
   git remote add origin https://github.com/beishell/wps-to-excel-web.git
   git branch -M main
   git push -u origin main
   ```
3. 打开仓库的 **Settings → Pages → Build and deployment → Source** 选择 **Deploy from a branch**，分支选 **`main` / `/ (root)`**，点 **Save**。
4. 等待约 1 分钟，即可获得 HTTPS 访问地址：`https://beishell.github.io/wps-to-excel-web/`。
5. 用文本编辑器打开 `manifest.xml`，将里面所有的 `beishell` 替换为你的 GitHub 用户名并保存。

### 2. 在 Mac 版 Excel 中安装加载项（一次性操作）
1. 打开访达（Finder），按 `Cmd + Shift + G`，前往目录：
   ```text
   ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef
   ```
   （如果 `wef` 文件夹不存在，手动新建一个名为 `wef` 的文件夹）
2. 将修改好地址的 `manifest.xml` 复制进 `wef` 文件夹。
3. 重启 Mac Excel，在顶部 **「开始」** 选项卡右侧点击 **「WPS 转 Excel」** 即可弹出转换侧边栏！

### 3. 在 Windows 版 Excel 中安装加载项（一次性操作）
1. 在本地新建一个文件夹（如 `C:\OfficeAddins`）放入 `manifest.xml`，右键该文件夹 → **属性 → 共享 → 共享**（获取网络共享路径 `\\你的电脑名\OfficeAddins`）。
2. 打开 Excel → **文件 → 选项 → 信任中心 → 信任中心设置 → 受信任的加载项目录** → 填入上述共享路径 → 勾选 **「在菜单中显示」** → 确定并重启 Excel。
3. 在 Excel 中点击 **开始 → 加载项 → 更多加载项 → 共享文件夹**，选择 **「WPS 兼容转换」** 添加即可。
