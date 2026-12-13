import http from 'node:http';
import { readFile } from 'node:fs/promises';
import { dirname, join, resolve, basename, extname } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { uploadAndRun } from './src/coze.mjs';

const ROOT = dirname(fileURLToPath(import.meta.url));
const MAX_BYTES = 50 * 1024 * 1024;
const TYPES = { '.wav': 'audio/wav', '.mp3': 'audio/mpeg', '.m4a': 'audio/mp4', '.ogg': 'audio/ogg', '.flac': 'audio/flac', '.aac': 'audio/aac' };

export function createApp({ env = process.env, run = uploadAndRun } = {}) {
  let running = false;
  return http.createServer(async (req, res) => {
    const json = (status, data) => {
      res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
      res.end(JSON.stringify(data));
    };
    const host = req.headers.host || '';
    if (!/^(localhost|127\.0\.0\.1)(:\d+)?$/.test(host) ||
        (req.headers.origin && req.headers.origin !== `http://${host}`)) {
      return json(403, { error: '请从本机网页访问。' });
    }
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Content-Security-Policy', "default-src 'self'; frame-ancestors 'none'");
    const path = new URL(req.url, `http://${host}`).pathname;
    if (path === '/api/run' && req.method === 'POST') {
      const config = {
        token: env.COZE_TOKEN?.trim(), workflowId: env.COZE_WORKFLOW_ID?.trim(),
        inputName: env.COZE_INPUT_NAME?.trim() || 'audio',
        appId: env.COZE_APP_ID?.trim(), botId: env.COZE_BOT_ID?.trim()
      };
      if (!config.token || !config.workflowId) return json(409, { error: '请先在 .env.local 填写 COZE_TOKEN 和 COZE_WORKFLOW_ID，再重启服务。' });
      if (config.appId && config.botId) return json(400, { error: 'COZE_APP_ID 和 COZE_BOT_ID 只能填写一个。' });
      if (running) return json(429, { error: '已有请求正在处理，请等待返回结果。' });
      running = true;
      try {
        const name = basename(decodeURIComponent(req.headers['x-filename'] || '录音.wav'));
        const type = TYPES[extname(name).toLowerCase()];
        if (!type) return json(400, { error: '请选择 WAV、MP3、M4A、OGG、FLAC 或 AAC 文件。' });
        if (Number(req.headers['content-length']) > MAX_BYTES) return json(413, { error: '录音不能超过50MB。' });
        const chunks = [];
        let size = 0;
        for await (const chunk of req) {
          size += chunk.length;
          if (size > MAX_BYTES) return json(413, { error: '录音不能超过50MB。' });
          chunks.push(chunk);
        }
        if (!size) return json(400, { error: '录音文件为空。' });
        const data = await run({ bytes: Buffer.concat(chunks), name, type }, config);
        return json(200, { data });
      } catch (error) {
        const message = String(error.message || error).replaceAll(config.token, '[已隐藏]');
        return json(502, { error: message });
      } finally { running = false; }
    }
    if (req.method === 'GET') {
      const assets = { '/': ['index.html', 'text/html'], '/app.js': ['app.js', 'text/javascript'], '/style.css': ['style.css', 'text/css'], '/favicon.svg': ['favicon.svg', 'image/svg+xml'] };
      if (assets[path]) {
        try {
          const [name, type] = assets[path];
          const bytes = await readFile(join(ROOT, 'public', name));
          res.writeHead(200, { 'Content-Type': `${type}; charset=utf-8`, 'Cache-Control': 'no-cache' });
          return res.end(bytes);
        } catch { return json(500, { error: '网页文件读取失败。' }); }
      }
      if (path === '/favicon.ico') { res.writeHead(204); return res.end(); }
    }
    return json(404, { error: '接口或页面不存在。' });
  });
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const port = Number(process.env.PORT || 4318);
  const server = createApp();
  server.requestTimeout = 180_000;
  server.listen(port, '127.0.0.1', () => console.log(`Coze 文件调用：http://127.0.0.1:${port}`));
  server.on('error', error => { console.error(`启动失败：${error.code}，请检查端口是否被占用。`); process.exitCode = 1; });
}
