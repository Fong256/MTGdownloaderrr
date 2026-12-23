# 项目规则（必读）

本项目的完整规则说明见 `README.md`（唯一规则文档）。改动代码前先完整阅读 `README.md`，规则以其中对应函数为准；本文与 README 冲突时以 README 为准并同步更新。

## 底层规则：每次修改完代码必须依次执行

凡是改动了 `main.py`、`main.spec` 等代码/打包相关文件，交付前必须自动完成以下三步，不需要再询问用户：

1. **重新打包 exe**
   ```bash
   python -m PyInstaller --clean --noconfirm main.spec
   ```
   产物：`dist\MTGCardDownloader.exe`
2. **运行 exe 验证**
   - 用 `Start-Process dist\MTGCardDownloader.exe` 后台启动（避免阻塞），确认进程正常启动。
3. **更新 GitHub**
   - 提交本次改动并推送到 `origin main`（仓库：https://github.com/Fong256/MTGdownloaderrr.git）。
   - 本机 `git` 不在 PATH 时，使用 GitHub Desktop 自带的 git：
     `C:\Users\Lenovo\AppData\Local\GitHubDesktop\app-2.9.6\resources\app\git\cmd\git.exe`
   - 提交信息用英文简述本次改动。

说明：仅修改文档（`README.md`、`CLAUDE.md`）时可跳过第 1、2 步，但仍需提交并推送到 GitHub。
