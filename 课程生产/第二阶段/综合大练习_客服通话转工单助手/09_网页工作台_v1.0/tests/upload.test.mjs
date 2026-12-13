import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import { CozeAPI } from '@coze/api';
import { createApp } from '../server.mjs';
import { uploadAndRun } from '../src/coze.mjs';

const env = { COZE_TOKEN: 'pat_fake_test_only', COZE_WORKFLOW_ID: '12345' };

async function listen(server) {
  await new Promise((resolve, reject) => { server.once('error', reject); server.listen(0, '127.0.0.1', resolve); });
  return `http://127.0.0.1:${server.address().port}`;
}
async function close(server) { server.closeAllConnections(); await new Promise(resolve => server.close(resolve)); }

test('通过真实官方SDK验证文件上传、File参数、中文流式分片和最终返回', async () => {
  let uploads = 0, runs = 0;
  const upstream = http.createServer(async (req, res) => {
    assert.equal(req.headers.authorization, `Bearer ${env.COZE_TOKEN}`);
    const chunks = [];
    for await (const chunk of req) chunks.push(chunk);
    const body = Buffer.concat(chunks).toString();
    if (req.url === '/v1/files/upload') {
      uploads++;
      assert.match(req.headers['content-type'], /multipart\/form-data/);
      assert.match(body, /name="file"/);
      assert.match(body, /filename=/);
      assert.match(body, /fake_audio/);
      res.writeHead(200, { 'Content-Type': 'application/json' });
      return res.end(JSON.stringify({ code: 0, data: { id: 'file_123' } }));
    }
    assert.equal(req.url, '/v1/workflow/stream_run'); runs++;
    const payload = JSON.parse(body);
    assert.equal(payload.workflow_id, '12345');
    assert.deepEqual(JSON.parse(payload.parameters.audio), { file_id: 'file_123' });
    const output = JSON.stringify({ 任意字段: '中文结果', items: [{ 数量: 1 }] });
    const events = [
      `id: 0\nevent: Message\ndata: ${JSON.stringify({ content: output.slice(0, 9), node_id: 'end', node_seq_id: '0', node_is_finish: false })}\n\n`,
      `id: 1\nevent: Message\ndata: ${JSON.stringify({ content: output.slice(9), node_id: 'end', node_seq_id: '1', node_is_finish: true })}\n\n`,
      'id: 2\nevent: Done\ndata: {}\n\n'
    ].join('');
    const bytes = Buffer.from(events);
    res.writeHead(200, { 'Content-Type': 'text/event-stream' });
    for (let i = 0; i < bytes.length; i += 7) res.write(bytes.subarray(i, i + 7));
    res.end();
  });
  let server;
  try {
    const url = await listen(upstream);
    const client = new CozeAPI({ token: env.COZE_TOKEN, baseURL: url, axiosOptions: { timeout: 5000, proxy: false } });
    server = createApp({ env, run: (file, config) => uploadAndRun(file, config, client) });
    const base = await listen(server);
    const response = await fetch(base + '/api/run', { method: 'POST', headers: { 'X-Filename': encodeURIComponent('测试.wav') }, body: 'fake_audio' });
    const result = await response.json();
    assert.equal(response.status, 200, JSON.stringify(result));
    assert.deepEqual(result, { data: { 任意字段: '中文结果', items: [{ 数量: 1 }] } });
    assert.equal(uploads, 1); assert.equal(runs, 1);
    assert.equal((await fetch(base)).status, 200);
    assert.equal((await fetch(base + '/.env.local')).status, 404);
    const forbidden = await fetch(base + '/api/run', { method: 'POST', headers: { Origin: 'https://evil.example' }, body: 'test' });
    assert.equal(forbidden.status, 403);
  } finally { if (server?.listening) await close(server); await close(upstream); }
});

test('显示SDK错误，空结果报错，普通文字原样返回', async () => {
  const file = { bytes: Buffer.from('audio'), name: '测试.wav' };
  const client = event => ({ files: { upload: async () => ({ id: '123' }) }, workflows: { runs: { async *stream() { yield event; } } } });
  await assert.rejects(uploadAndRun(file, {}, client({ event: 'Error', data: { error_message: '工作流无权限' } })), /无权限/);
  await assert.rejects(uploadAndRun(file, {}, client({ event: 'Done' })), /没有返回数据/);
  assert.equal(await uploadAndRun(file, {}, client({ event: 'Message', data: { content: '识别完成' } })), '识别完成');
});

test('未配置令牌时不调用扣子', async () => {
  const server = createApp({ env: {}, run: () => { throw new Error('不应该调用'); } });
  const base = await listen(server);
  try {
    const response = await fetch(base + '/api/run', { method: 'POST', body: 'audio' });
    assert.equal(response.status, 409);
    assert.match((await response.json()).error, /COZE_TOKEN/);
  } finally { await close(server); }
});
