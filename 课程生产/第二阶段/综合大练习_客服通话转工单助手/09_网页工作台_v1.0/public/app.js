const form = document.querySelector('#upload-form');
const fileInput = document.querySelector('#file');
const button = document.querySelector('#submit');
const status = document.querySelector('#status');
const result = document.querySelector('#result');

form.addEventListener('submit', async event => {
  event.preventDefault();
  const file = fileInput.files[0];
  if (!file) return;
  if (!file.size || file.size > 50 * 1024 * 1024) {
    status.textContent = '请选择非空且不超过50MB的录音文件。';
    return;
  }
  button.disabled = true;
  fileInput.disabled = true;
  button.textContent = '正在调用…';
  status.textContent = '正在上传并等待工作流返回，请勿重复提交。';
  status.className = '';
  result.textContent = '等待返回数据…';
  try {
    const response = await fetch('/api/run', {
      method: 'POST',
      headers: {
        'Content-Type': file.type || 'application/octet-stream',
        'X-Filename': encodeURIComponent(file.name)
      },
      body: file
    });
    const body = await response.json();
    if (!response.ok) throw new Error(body.error || `请求失败：${response.status}`);
    result.textContent = typeof body.data === 'string' ? body.data : JSON.stringify(body.data, null, 2);
    status.textContent = '调用完成。';
  } catch (error) {
    status.textContent = `调用失败：${error.message}`;
    status.className = 'error';
    result.textContent = '未获取到返回数据。';
  } finally {
    button.disabled = false;
    fileInput.disabled = false;
    button.textContent = '上传并调用 Coze';
  }
});
