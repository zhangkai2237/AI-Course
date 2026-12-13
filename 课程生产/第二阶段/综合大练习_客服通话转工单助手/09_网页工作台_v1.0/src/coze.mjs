// Node.js 自带的工具：把内存中的录音数据包装成可上传的流。
import { Readable } from 'node:stream';
// 扣子官方 SDK，负责发送请求和解析流式返回。
import { CozeAPI } from '@coze/api';

// file：录音内容 bytes、文件名 name；config：令牌和工作流等配置。
// async 表示函数中可以等待上传和网络调用；未传 client 时自动创建客户端。
export async function uploadAndRun(file, config, client = new CozeAPI({
  // 使用扣子访问令牌，以及国内版扣子的接口地址。
  token: config.token, baseURL: 'https://api.coze.cn',
  // 请求超时时间：600000 毫秒，即10分钟；扣子平台另有执行限制。
  axiosOptions: { timeout: 600_000 }
})) {
  // 1. 上传录音：将二进制数据转为流，并给它标上文件名。
  const audio = Readable.from([file.bytes]);
  audio.path = file.name;
  // await 等待上传完成；{ id } 取出 SDK 返回的文件编号，也就是 file_id。
  const { id } = await client.files.upload({ file: audio });

  // 2. 准备工作流参数。
  const input = {
    // 指定要运行的已发布工作流。
    workflow_id: config.workflowId,
    // 参数名默认 audio，需与开始节点一致，类型为 File。
    // JSON.stringify 将文件编号包装为扣子要求的 JSON 字符串。
    parameters: { [config.inputName || 'audio']: JSON.stringify({ file_id: id }) }
  };
  // 如工作流需要关联扣子应用或智能体，则附加对应 ID；两者只填一个。
  if (config.appId) input.app_id = config.appId;
  if (config.botId) input.bot_id = config.botId;

  // 3. 调用工作流，并将分次返回的内容拼接起来。
  // 此精简版约定：工作流仅由结束节点输出最终结果。
  // 说明：官方 SDK 的 runs.stream() 会丢弃 Done 事件的 data（含 debug_url），
  // 因此优先通过 client.post 流式读取原始 SSE 事件，以便在终端打印扣子调试日志链接。
  let output = '';
  const stream = typeof client.post === 'function'
    ? await client.post('/v1/workflow/stream_run', input, true)
    : client.workflows.runs.stream(input);
  for await (const msg of stream) {
    const event = msg.event;
    let data = msg.data;
    if (typeof data === 'string' && data.trim()) {
      try { data = JSON.parse(data); } catch { /* 保留原始字符串 */ }
    }
    if (data?.debug_url) console.log('Coze 调试日志：', data.debug_url);
    // 工作流报错或等待额外输入时，停止执行，把错误交给后端显示。
    if (event === 'Error' || event === 'Interrupt') {
      throw new Error(data?.error_message || '工作流执行中断');
    }
    // Message 表示输出内容；+= 将本次文字接到之前的文字后面。
    if (event === 'Message') output += data.content;
  }
  // 没有收到内容时提示错误。
  if (!output) throw new Error('工作流没有返回数据');
  // 返回内容是 JSON 时转成对象；是普通文字时就原样返回。
  try { return JSON.parse(output); } catch { return output; }
}
