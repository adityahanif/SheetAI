// Static HTTPS server for local development (Office add-ins require HTTPS).
const https = require('https');
const fs = require('fs');
const path = require('path');
const { getHttpsServerOptions } = require('office-addin-dev-certs');

const PORT = 3000;
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.png': 'image/png', '.xml': 'application/xml' };

getHttpsServerOptions().then((options) => {
  https.createServer(options, (req, res) => {
    const file = path.join(__dirname, decodeURIComponent(new URL(req.url, 'https://localhost').pathname));
    if (!file.startsWith(__dirname + path.sep)) return res.writeHead(403).end();
    fs.readFile(file, (err, data) => {
      if (err) return res.writeHead(404).end();
      res.writeHead(200, { 'Content-Type': TYPES[path.extname(file)] || 'application/octet-stream' }).end(data);
    });
  }).listen(PORT, 'localhost', () => console.log(`Serving https://localhost:${PORT}/taskpane.html`));
});
