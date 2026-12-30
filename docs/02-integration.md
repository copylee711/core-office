# 02 · 主站接入与协议草案 v0

所有新增路由、表和字段均为提案。首版仅对获准的团队开启，现有文档独立运行。**写入必须同时产生可追溯的变更事件**，具体规则见 [协作与留痕](05-collaboration.md)。

## 主站代码核对

基线为相邻 homepage 本地 main 的 10a3cdf1，未核验线上配置。下表路径相对该仓库。

| 已核实的位置与行为 | 最小改动 |
| --- | --- |
| src/App.vue、src/navigation.ts、src/teams.ts | 主站 /teams 进 cloud.copylee.cn/t/{team}。增加云盘域 /office/{id} 独立全屏入口，原生跳转，返回团队及原目录。保留 /docs、/doc/{id} 和 /d/{token} |
| src/components/teams/TeamPage.vue、TeamTree.vue、src/components/drive/DriveFiles.vue、fileKinds.ts | 文件树与列表、移动端菜单都接入。保留 entry.doc 优先分支。当前 doc 分类还含旧格式和 EPUB，不能整体开启编辑。PDF 保留快速预览，增加团队批注 |
| backend/app/teams.py、drive/vfs.py | 沿用 require、usable、open_drive、路径规范化和 TeamDrive。现有 tree 含 path、doc 和 partial，需增加 officeId、format 与可用动作，同时处理当前目录分页和树截断 |
| backend/app/docs.py、src/docs-live.ts、backend/app/models.py | 现有 y-websocket + pycrdt 房间有权限刷新、空闲落库和手动版本。借鉴连接管理；不可直接复用 Doc.state、Markdown 投影、链接权限或快照作者作为逐项留痕 |
| backend/app/database.py、backend/migrations | 当前 SQLite。先用独立表、短事务和单写队列。验证与主站请求并发、备份恢复和写锁等待后再决定是否拆库 |
| deploy/Caddyfile.example、backend/app/main.py | 示例云盘域已代理 /api/* 并提供 SPA 回退。增加主域 /office/* 到云盘的规范跳转，开发环境补刷新路由。验证实际代理的 WS 升级、缓存、WASM MIME 和资源路径 |

### 打开方式

- 在团队目录新增“新建文字 / 表格 / 演示”。直接打开已有文件默认预览，编辑成员点“创建协作副本”，同一源版本已有副本时优先“继续协作”。PDF 点“团队批注”进入共用批注层。只读成员可预览和加入已有会话，不能创建持久副本。
- 团队文件夹内用独立的“协作文档”条目列出逻辑文档，文件列表和树通过同一接口合并；与普通文件区分图标与操作。源文件仍是原件。首版 WebDAV 只见原件和显式导出件。移动父目录同步调整逻辑路径，删除非空目录先提示迁移，外部删除目录时逻辑文档回根目录并记事件。
- 分享复制站内链接，登录后仍需团队权限。禁用匿名协作和已有公开链接复用。团队外成员打开不暴露标题。未来如加单文档限制，只能收窄团队权限。

## 文件与数据归属

团队拥有文档，创建人离队不会删库或改变作者。逻辑 ID 随重命名保持稳定。不可变源包、插图、快照、事件载荷按团队隔离，放在 Web 根目录及 DAV 挂载之外。主站独占身份、配额和文件写入权。浏览器不持有云盘服务凭据。

| 表或存储 | 核心字段及约束 |
| --- | --- |
| office_document | id、team_id、folder、title、format、source_blob、schema_version、epoch、head_seq、content_rev、acl_rev、status。所有读取均校验团队归属 |
| office_blob | team_id、digest、size、kind、ref_count。导入时从文件句柄复制并核对版本与摘要，先预留配额再固化。禁止跨团队通过摘要探测文件 |
| office_checkpoint | doc_id、epoch、seq、state_blob、model_version、label、creator、created_at。精确重放的加速点，与人工命名版本分开 |
| office_event、office_thread、office_suggestion、office_review | 事件及投影见 [05](05-collaboration.md)。正文、历史、评论均受当前权限约束 |
| office_job、office_outbox | job_id、actor、idempotency_key、pinned_rev、status、result_digest。事务提交后派发导出、通知与完整性校验任务 |

主站现有 TeamDrive.charge 自建事务。新增存储预留需要与现有文件写入共享配额检查，不能在已持有 SQLite 写锁时嵌套调用。建议增加 reservation 表，统一检查 used + reserved + delta；任务结束按实际大小结算，失败回收。源副本、历史、附件和导出件的计费分别可见。定时对账，团队删除同步关闭房间、取消任务、失效下载并按保留策略清理。

## HTTP 与连接

相对 cloud.copylee.cn，同源 Cookie、写操作 CSRF。响应私有且 no-store。以下 D 代表 /api/office/{id}。创建与变更携带客户端生成的 Idempotency-Key，重试须保持相同请求内容。

| 方法和路径 | 请求 → 结果 |
| --- | --- |
| GET /api/teams/{team}/office?folder=… | 目录内有权限的协作条目和游标 |
| POST /api/teams/{team}/office | 新建传 format、folder、title；导入传 path、expectedVersion、intent。返回 201 或 202 + jobId。预览不自动建档 |
| GET D | 返回 teamId、format、epoch、headSeq、contentRev、aclRev、capabilities、schemaVersion、warnings。客户端用 capabilities 控制按钮，服务器逐次鉴权 |
| GET D/snapshot?epoch=…&seq=… | 有权读取的快照、资源清单和后续事件起点。大文件按授权取资源，避免 JSON 内嵌整包 |
| WS /api/office/ws/{id} | 校验 Origin、会话、团队状态。握手携带协议版本、epoch、lastSeq。先补缺失事件再订阅实时更新，缺口过大换快照 |
| GET D/events?after=…&target=…&actor=… | 分页返回可见事件及差异引用，详见 05。查询权限与实时订阅一致 |
| POST D/threads、D/suggestions、D/reviews、D/versions | 同一命令处理器，返回事件序号。创建命名版本前刷新本地待确认队列 |
| POST D/exports、GET D/jobs/{jobId} | 指定 contentRev、format、目标目录和新名称。202 后轮询或推送完成状态。获取结果时重新鉴权 |
| POST D/restores | owner 提交目标检查点或序号、expectedHead、reason。校验后新建 epoch，保留原分支并要求所有连接重新载入 |

实时同步、查阅历史和审计导出使用三种不同的数据投影。view 只接收当前可见内容和获准的讨论，禁止下发包含已删文本、内部差异或隐藏建议的原始 CRDT 快照。只读重连使用当前干净快照和投影增量。每个订阅使用独立连续游标，避免隐藏事件造成反复补拉。edit 的历史查询受可见起点约束。审计导出另行校验 owner，并留下载记录。角色变化后旧游标作废。

建议状态码为 401 未登录、403 能力不足、404 不可见、409 版本或幂等冲突、413 超限、415 格式不支持、422 不安全回写、429 限流、507 配额不足。WS 4401/4403 停止重连，版本错误先拉取新状态。接口不接受客户端指定作者、审批人身份或文件系统绝对路径。

### 保存与导出时序

~~~mermaid
sequenceDiagram
    participant A as 编辑者
    participant H as 主站房间
    participant DB as 事件库
    participant B as 队友
    participant W as 导出进程
    A->>H: opId + epoch + 基线 + 变更
    H->>H: 鉴权、校验、在候选状态计算差异
    H->>DB: 事务写事件、版本、投影与通知
    DB-->>H: 已提交 seq
    H-->>A: ACK(seq, contentRev)
    H-->>B: 同一事件和可见差异
    A->>H: 将指定版本导出为新文件
    H->>W: 只读源包、快照与增量
    W-->>H: 候选包、差异和校验结果
    H->>H: 复核当前权限、配额、目标名
    H-->>A: 新文件路径、版本及导出事件
~~~

- 服务端按文档串行处理。候选状态失败即丢弃，事务成功后才替换房间状态。提交与广播之间崩溃时重放。重试按 doc、actor、opId 查回既有 ACK。相同键不同载荷拒绝。首版单实例房间，扩容前必须解决唯一写者和失效广播。
- 浏览器只发送语义命令或受约束的增量。正文先由服务端基于锚点生成规范 Yjs 更新，客户端以临时输入层显示未确认内容。禁止客户端任意合并离线文档后宣称全部由自己创作。详见 05。
- 导出钉住版本，即使队友继续输入也只导出所选版本。系统用独占新建语义落入团队盘，重名返回冲突。主站记录导出任务、摘要与可恢复完成标记，防止崩溃重试重复计费。导出失败不影响已提交编辑。
- 将来若提供覆盖保存，需要覆盖所有写入口的版本比较与原子替换、回滚副本和竞态测试。当前文本接口的版本预检不足以证明跨协议原子性。首版完全关闭覆盖。外部替换原件后显示“源文件已变化”，可继续编辑副本或另建新版，PDF 锚点绝不自动跨摘要迁移。

## 安全边界

参照 [OWASP 文件上传](https://cheatsheetseries.owasp.org/cheatsheets/File_Upload_Cheat_Sheet.html) 和 [WebSocket 安全](https://cheatsheetseries.owasp.org/cheatsheets/WebSocket_Security_Cheat_Sheet.html)。使用扩展名、签名和包结构联合判型。拒绝路径穿越、重复部件、异常压缩、外部实体、超深 XML；解析器无网络、无宏、无嵌入脚本执行，外部关系不自动抓取。文档链接经协议白名单和用户确认打开，评论按文本渲染。限制帧大小、频率、解压实际字节、图像像素及进程时间。

成员变更、会话过期、团队停用、退出登录时使连接和任务失效。写入事务再核对最新权限版本，避免排队期间被撤权仍写入。默认不把团队正文放入公共缓存或持久离线数据库。已下载的数据无法远程收回，界面要明确说明。
