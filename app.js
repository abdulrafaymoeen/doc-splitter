import { createServer } from 'node:http';
import { readFile } from 'node:fs/promises';

const html = ['index.html', 'text/html'];
const assets = new Map([
    ['/', html],
    ['/index.html', html],
    ['/styles.css', ['styles.css', 'text/css']],
    ['/split.js', ['split.js', 'text/javascript']],
    ['/config.js', ['config.js', 'text/javascript']],
    ['/vendor/mammoth.js', ['node_modules/mammoth/mammoth.browser.min.js', 'text/javascript']],
    ['/vendor/jszip.js', ['node_modules/jszip/dist/jszip.min.js', 'text/javascript']]
]);
const headers = {
    'Content-Security-Policy': "default-src 'none'; script-src 'self'; style-src 'self' 'unsafe-inline'; connect-src 'none'; img-src 'self' data:; base-uri 'none'; form-action 'none'; frame-ancestors 'none'",
    'X-Content-Type-Options': 'nosniff'
};

const server = createServer(async (request, response) => {
    const pathname = request.url.split('?', 1)[0];
    if (pathname === '/favicon.ico') {
        response.writeHead(204, headers).end();
        return;
    }

    const asset = assets.get(pathname);
    if (!asset || !['GET', 'HEAD'].includes(request.method)) {
        response.writeHead(404, headers).end();
        return;
    }

    try {
        const [file, contentType] = asset;
        const content = await readFile(new URL(file, import.meta.url));
        response.writeHead(200, { ...headers, 'Content-Type': `${contentType}; charset=utf-8` });
        response.end(request.method === 'HEAD' ? undefined : content);
    } catch {
        response.writeHead(500, headers).end('Unable to load the preview asset.');
    }
});

server.listen(Number(process.env.PORT ?? 3000), '127.0.0.1', () => {
    console.log(`Console Document Splitter is running at http://127.0.0.1:${server.address().port}/`);
});
