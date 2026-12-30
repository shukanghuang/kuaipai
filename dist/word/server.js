/*
 * server.js —— 快排助手 Word 加载项本地 HTTPS 静态服务器（仅监听 127.0.0.1:3443）
 * 用法：node server.js
 */
const https = require('https');
const http = require('http');
const fs = require('fs');
const path = require('path');

const ROOT = __dirname;
const PORT = 3443;
const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.xml': 'application/xml; charset=utf-8',
  '.txt': 'text/plain; charset=utf-8'
};

function handle(req, res) {
  let urlPath = decodeURIComponent((req.url || '/').split('?')[0]);
  if (urlPath === '/') urlPath = '/taskpane.html';
  const filePath = path.normalize(path.join(ROOT, urlPath));
  if (!filePath.startsWith(ROOT)) {
    res.writeHead(403); res.end('Forbidden'); return;
  }
  fs.readFile(filePath, (err, data) => {
    if (err) {
      res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
      res.end('Not found: ' + urlPath);
      return;
    }
    res.writeHead(200, { 'Content-Type': MIME[path.extname(filePath).toLowerCase()] || 'application/octet-stream', 'Cache-Control': 'no-store' });
    res.end(data);
  });
}

try {
  const options = {
    key: fs.readFileSync(path.join(ROOT, 'certs', 'localhost.key')),
    cert: fs.readFileSync(path.join(ROOT, 'certs', 'localhost.crt'))
  };
  https.createServer(options, handle).listen(PORT, '127.0.0.1', () => {
    console.log('快排助手 Word 加载项已启动：https://localhost:' + PORT + '/taskpane.html');
    console.log('保持本窗口开启，然后在 Word 中打开「快排助手」任务窗格。按 Ctrl+C 停止。');
  });
} catch (e) {
  console.log('HTTPS 启动失败，降级为 HTTP（仅本机）：' + e.message);
  http.createServer(handle).listen(PORT, '127.0.0.1', () => {
    console.log('快排助手 Word 加载项（HTTP）已启动：http://localhost:' + PORT + '/taskpane.html');
  });
}
