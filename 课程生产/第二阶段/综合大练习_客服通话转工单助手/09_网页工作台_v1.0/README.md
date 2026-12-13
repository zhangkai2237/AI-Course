# Coze 最简文件调用

只做三件事：上传录音、调用已发布的扣子工作流、原样显示结束节点返回的数据。文件和结果均不在本地持久化。

## 启动

需要 Node.js 22 或更新版本。首次运行先执行 `npm install`，安装扣子官方 SDK `@coze/api`。

1. 将 `.env.example` 复制为 `.env.local`。
2. 填写扣子 PAT 令牌 `COZE_TOKEN`、已发布工作流的数字ID `COZE_WORKFLOW_ID`。令牌需授权目标空间并具备 `uploadFile`、`run` 权限。
3. `COZE_INPUT_NAME` 默认 `audio`，必须与开始节点的 File 类型参数名一致。应用内工作流填写 `COZE_APP_ID`；需要关联智能体时填写 `COZE_BOT_ID`，二者只填一个。
4. 在本目录运行 `npm start`，或在 Finder 中双击 `启动工作台.command`。
5. 浏览器打开 <http://127.0.0.1:4318>，选择录音并点击“上传并调用 Coze”。

令牌保存在后端环境变量，不填入网页JS。文件不超过50MB，格式需符合你的ASR节点设置。修改环境变量后需重启服务。

## 代码

- `public/app.js`：向本地 `/api/run` 发送录音，显示返回的 `data`。
- `server.mjs`：接收文件，读取环境变量，调用 `uploadAndRun`，返回 `{data: ...}`。
- `src/coze.mjs`：通过官方 SDK 上传录音、运行工作流、返回数据。

官方 SDK 负责流式传输和解析，应用代码只负责上传、调用和收集结果。保留流式调用，以接收包含语音识别轮询的较长工作流，无需启用 `is_async`。请先在扣子试运行并发布，并确认该接口能返回结束节点的输出。

当前代码按课堂最简流程编写：工作流仅由结束节点输出最终结果，其他节点不要额外输出消息。已省去多节点消息分组和Done完整性检查，保留调用错误、执行中断和空结果提示。

网页只展示工作流原始结束输出，JSON会格式化显示，纯文本直接显示；不解析工单字段、不保存记录、不生成示例。扣子返回的业务状态也原样保留，由你自己的工作流决定。

若之前用过完整版，旧的 `.local` 数据不再读取，也不会被新版本删除。凭证现在从 `.env.local` 配置。

## 验证

`npm test` 使用模拟扣子接口验证上传、调用及异常情况，不访问真实扣子，不消耗额度。真实账号的链路需配置后实测。

接口文档：[文件上传](https://docs.coze.cn/developer_guides_upload_files)、[工作流流式执行](https://docs.coze.cn/developer_guides_workflow_stream_run)。
