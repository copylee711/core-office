# Core Office

- 本项目采用 AGPL-3.0-only。以中文桌面 Office 的截图与文件规范为交互依据，独立实现。不得搬运第三方编辑器实现、商标、字体或私有文档。保留开源依赖声明。
- 产品优先级见 docs/05-collaboration.md。作者和权限由宿主决定。内容与历史同事务，持久化成功才可确认；幂等重试、冲突与撤权必须覆盖自动测试。光标与选区不得写入永久历史。请勿把正文、会话或真实团队数据提交到仓库。
- 前端采用 Vue 3、TypeScript、Vite，保持工具带紧凑、图标可辨、快捷键与中文输入可用。用桌面和窄屏实测，对齐 docs/03-editor.md。禁止将内部草稿伪装成已完成的 OOXML 文件。
- 后端使用 Python 3.12+、FastAPI 和 SQLite。演示身份只允许回环地址，主站须使用真实会话及团队授权。保持原有协作文档和云盘行为。
- 前端运行 npm ci、npm run build；后端运行 uv sync、uv run pytest、uv run ruff check。按 README 用 Playwright 回归多人、只读及重新加载场景。改接口同时更新两端和验收用例。
- 变更前检查 git status，保留用户工作。主站集成遵守相邻 homepage/AGENTS.md。发布前核实对应源码、权限、存储和回滚方案。提交不署 AI 名。
