// Builds a copy of SheetAI for other people:
//   dist/site     -> upload to any static HTTPS host (GitHub Pages, Netlify, Cloudflare Pages...)
//   dist/install  -> give to users (manifest + one-click Windows installer)
// Usage: npm run build -- https://your-host/path
const fs = require('fs');
const path = require('path');

const base = (process.argv[2] || '').replace(/\/+$/, '');
if (!/^https:\/\/[^/\s]+/.test(base)) {
  console.error('Usage: npm run build -- https://your-host/path   (the URL where dist/site will be hosted; must be HTTPS)');
  process.exit(1);
}

const src = (...p) => path.join(__dirname, ...p);
const out = src('dist');
const site = path.join(out, 'site');
const install = path.join(out, 'install');

fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(site, { recursive: true });
fs.cpSync(src('installer'), install, { recursive: true });
for (const file of ['taskpane.html', 'taskpane.js']) fs.copyFileSync(src(file), path.join(site, file));
fs.cpSync(src('assets'), path.join(site, 'assets'), { recursive: true });

const manifest = fs.readFileSync(src('manifest.xml'), 'utf8').replaceAll('https://localhost:3000', base);
fs.writeFileSync(path.join(install, 'manifest.xml'), manifest);
fs.writeFileSync(path.join(site, 'manifest.xml'), manifest); // for Excel on the web or a Microsoft 365 admin upload

console.log(`Built for ${base}
  1. Upload everything in dist/site so that ${base}/taskpane.html opens in a browser.
  2. Zip dist/install and share it. Users unzip, double-click install.cmd, and restart Excel.`);
