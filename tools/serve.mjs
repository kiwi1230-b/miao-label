import { createServer } from 'node:http';
import { createReadStream } from 'node:fs';
import { realpath, stat } from 'node:fs/promises';
import { extname, isAbsolute, join, relative, resolve } from 'node:path';

const root = await realpath(resolve(process.argv[2] || '.'));
const port = Number(process.argv[3] || 8080);
const mime = {
  '.html':'text/html; charset=utf-8', '.css':'text/css; charset=utf-8', '.js':'text/javascript; charset=utf-8',
  '.mjs':'text/javascript; charset=utf-8', '.mp4':'video/mp4', '.webm':'video/webm', '.png':'image/png', '.jpg':'image/jpeg',
  '.xlsx':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', '.md':'text/plain; charset=utf-8'
};
createServer(async (req, res) => {
  try {
    if (!['GET', 'HEAD'].includes(req.method)) { res.writeHead(405, { Allow:'GET, HEAD' }).end(); return; }
    const pathname = decodeURIComponent(new URL(req.url, 'http://localhost').pathname);
    const path = await realpath(join(root, pathname.endsWith('/') ? pathname + 'index.html' : pathname));
    const local = relative(root, path);
    if (isAbsolute(local) || /^\.\.(?:[/\\]|$)/.test(local)) { res.writeHead(403).end(); return; }
    const file = await stat(path);
    if (!file.isFile()) { res.writeHead(404).end(); return; }
    const headers = { 'Content-Type':mime[extname(path).toLowerCase()] || 'application/octet-stream',
      'Content-Length':file.size, 'Accept-Ranges':'bytes' };
    let start = 0, end = file.size - 1, status = 200;
    if (req.headers.range) {
      const range = /^bytes=(\d*)-(\d*)$/.exec(req.headers.range);
      if (range && (range[1] || range[2])) {
        start = range[1] ? Number(range[1]) : Math.max(0, file.size - Number(range[2]));
        end = range[1] && range[2] ? Math.min(Number(range[2]), end) : end;
      }
      if (!range || !(range[1] || range[2]) || start > end) {
        res.writeHead(416, { 'Content-Range':'bytes */' + file.size }).end();
        return;
      }
      status = 206;
      headers['Content-Length'] = end - start + 1;
      headers['Content-Range'] = 'bytes ' + start + '-' + end + '/' + file.size;
    }
    res.writeHead(status, headers);
    if (req.method === 'HEAD' || end < 0) { res.end(); return; }
    const stream = createReadStream(path, { start, end });
    stream.on('error', () => res.destroy());
    res.on('close', () => stream.destroy());
    stream.pipe(res);
  } catch {
    if (!res.headersSent) res.writeHead(404).end();
    else res.destroy();
  }
}).listen(port, '127.0.0.1', () => console.log('http://127.0.0.1:' + port));
