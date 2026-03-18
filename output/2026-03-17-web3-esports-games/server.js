const http = require('http');
const fs = require('fs');
const path = require('path');

const PORT = 3456;
const DIR = __dirname;

const MIME = {
  '.html': 'text/html',
  '.css': 'text/css',
  '.js': 'application/javascript',
  '.json': 'application/json',
  '.csv': 'text/csv',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.md': 'text/markdown',
};

const server = http.createServer((req, res) => {
  let url = req.url === '/' ? '/dashboard.html' : req.url;
  const filePath = path.join(DIR, decodeURIComponent(url));
  const ext = path.extname(filePath);

  fs.readFile(filePath, (err, data) => {
    if (err) {
      // Directory listing
      if (url === '/' || url === '') {
        res.writeHead(302, { Location: '/dashboard.html' });
        res.end();
        return;
      }
      res.writeHead(404, { 'Content-Type': 'text/plain' });
      res.end('Not found');
      return;
    }
    res.writeHead(200, {
      'Content-Type': MIME[ext] || 'application/octet-stream',
      'Content-Disposition': ext === '.xlsx' || ext === '.csv' ? `attachment; filename="${path.basename(filePath)}"` : 'inline'
    });
    res.end(data);
  });
});

server.listen(PORT, () => {
  console.log(`Dashboard server running at http://localhost:${PORT}`);
});
