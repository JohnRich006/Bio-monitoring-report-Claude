#!/usr/bin/env node
// server.js — Local server for BioReport PWA + Word export
// Usage: node server.js
// Then open: http://localhost:3000

const http = require('http');
const fs = require('fs');
const path = require('path');
const { execFile } = require('child_process');
const os = require('os');

const PORT = 3000;
const DIR = __dirname;

const MIME = {
  '.html': 'text/html',
  '.js':   'application/javascript',
  '.json': 'application/json',
  '.png':  'image/png',
  '.jpg':  'image/jpeg',
  '.css':  'text/css',
};

const server = http.createServer((req, res) => {
  // CORS for local use
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') { res.writeHead(200); res.end(); return; }

  // ── Word export endpoint ──
  if (req.method === 'POST' && req.url === '/export-docx') {
    let body = '';
    req.on('data', chunk => body += chunk);
    req.on('end', () => {
      const tmpJson = path.join(os.tmpdir(), `bioreport_${Date.now()}.json`);
      const tmpDocx = path.join(os.tmpdir(), `bioreport_${Date.now()}.docx`);

      try {
        // Validate JSON
        JSON.parse(body);
        fs.writeFileSync(tmpJson, body);
      } catch(e) {
        res.writeHead(400); res.end('Invalid JSON');
        return;
      }

      const scriptPath = path.join(DIR, 'generate_docx.js');
      execFile('node', [scriptPath, body, tmpDocx], (err, stdout, stderr) => {
        if (err || !fs.existsSync(tmpDocx)) {
          console.error('Generation error:', err, stderr);
          res.writeHead(500); res.end('Generation failed: ' + (stderr || err?.message));
          return;
        }
        const docBuf = fs.readFileSync(tmpDocx);
        fs.unlinkSync(tmpDocx);
        try { fs.unlinkSync(tmpJson); } catch(e) {}

        const dateStr = new Date().toISOString().split('T')[0];
        res.writeHead(200, {
          'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          'Content-Disposition': `attachment; filename="BioMonitoring_Report_${dateStr}.docx"`,
          'Content-Length': docBuf.length
        });
        res.end(docBuf);
        console.log(`[${new Date().toLocaleTimeString()}] Generated report: ${docBuf.length} bytes`);
      });
    });
    return;
  }

  // ── Static file serving ──
  let filePath = path.join(DIR, req.url === '/' ? 'index.html' : req.url);
  // Security: prevent path traversal
  if (!filePath.startsWith(DIR)) { res.writeHead(403); res.end(); return; }

  fs.readFile(filePath, (err, data) => {
    if (err) { res.writeHead(404); res.end('Not found'); return; }
    const ext = path.extname(filePath);
    res.writeHead(200, { 'Content-Type': MIME[ext] || 'application/octet-stream' });
    res.end(data);
  });
});

server.listen(PORT, '127.0.0.1', () => {
  console.log('');
  console.log('  🌿 BioReport PWA Server running!');
  console.log(`  ➜  Open in browser: http://localhost:${PORT}`);
  console.log('');
  console.log('  The app works offline after first load.');
  console.log('  Press Ctrl+C to stop the server.');
  console.log('');

  // Auto-open browser
  const open = process.platform === 'darwin' ? 'open' :
               process.platform === 'win32'  ? 'start' : 'xdg-open';
  require('child_process').exec(`${open} http://localhost:${PORT}`);
});
