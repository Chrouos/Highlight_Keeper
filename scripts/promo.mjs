// Draw the two store promo tiles, shared by every language.
// Usage: node scripts/promo.mjs
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { launch, root } from './demo/chrome.mjs';

const output = join(root, 'docs/images/promo');
mkdirSync(output, { recursive: true });
const browser = await launch({ locale: 'en-US', extension: false, serve: (request, response) => {
  const icon = request.url === '/icon.png';
  response.setHeader('content-type', icon ? 'image/png' : 'text/html; charset=utf-8');
  response.end(readFileSync(join(root, icon ? 'Icon/Icon.png' : 'scripts/screenshots/promo.html')));
} });
try {
  for (const [name, width, height] of [['small-440x280.png', 440, 280], ['marquee-1400x560.png', 1400, 560]]) {
    const tab = await browser.openTab('http://reading.example/', { width, height, settle: 800 });
    writeFileSync(join(output, name), await browser.capture(tab.session));
    console.log(name);
  }
} finally { await browser.close(); }
