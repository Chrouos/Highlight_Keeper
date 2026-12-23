// Make the introduction video (1920x1080, 30 fps) from the real extension. Needs Chrome and ffmpeg.
// Usage: node scripts/video.mjs [zh|en] [output folder] [--frames=folder with an earlier recording] [--stills=1000,5000]
import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { launch, root } from './demo/chrome.mjs';
import { record } from './video/record.mjs';
import { soundtrack } from './video/soundtrack.mjs';

const FPS = 30, WORKERS = 4;
const args = process.argv.slice(2), option = (name) => args.find((arg) => arg.startsWith(`--${name}=`))?.split('=')[1];
const [lang = 'zh', folder = join(root, 'docs/video')] = args.filter((arg) => !arg.startsWith('--'));
if (!['zh', 'en'].includes(lang)) { console.error('Usage: node scripts/video.mjs [zh|en] [output folder]'); process.exit(1); }
if (spawnSync('ffmpeg', ['-version']).status !== 0) { console.error('ffmpeg not found.'); process.exit(1); }
const output = resolve(folder), work = mkdtempSync(join(tmpdir(), 'hk-video-'));
mkdirSync(output, { recursive: true });

let browser;
try {
  const frames = option('frames') ? resolve(option('frames')) : join(work, 'frames');
  if (!existsSync(join(frames, 'clips.json'))) { console.log(`${lang}: recording the extension`); await record(lang, frames); }

  browser = await launch({ extension: false, serve: ({ url }, response) => {
    const path = new URL(url, 'http://reading.example').pathname;
    const file = path === '/' ? join(root, 'scripts/video/stage.html') : path.startsWith('/frames/') ? join(frames, basename(path)) : path === '/Icon/Icon.png' ? join(root, 'Icon/Icon.png') : null;
    if (!file || !existsSync(file)) { response.statusCode = 404; return response.end(); }
    if (path === '/') response.setHeader('content-type', 'text/html; charset=utf-8');
    response.end(readFileSync(file));
  } });
  const openStage = async () => {
    const { session } = await browser.openTab(`http://reading.example/?lang=${lang}`, { width: 1920, height: 1080, settle: 800 });
    return { session, cues: await browser.evaluate(session, 'stage.setup()') };
  };
  const draw = async (session, t, file) => { await browser.evaluate(session, `stage.render(${t})`); writeFileSync(file, await browser.capture(session, { format: 'jpeg', quality: 96, optimizeForSpeed: true })); };
  const first = await openStage(), stills = option('stills');
  if (stills) {
    for (const t of stills.split(',')) await draw(first.session, Number(t), join(output, `${lang}-${t.padStart(6, '0')}.jpg`));
    console.log(JSON.stringify(first.cues));
  } else {
    const count = Math.round(first.cues.total / 1000 * FPS), share = Math.ceil(count / WORKERS);
    const tabs = [first]; while (tabs.length < WORKERS) tabs.push(await openStage());
    console.log(`${lang}: drawing ${count} frames`);
    await Promise.all(tabs.map(async ({ session }, worker) => {
      for (let i = worker * share; i < Math.min(count, (worker + 1) * share); i++) await draw(session, i * 1000 / FPS, join(work, `${String(i).padStart(5, '0')}.jpg`));
    }));
    writeFileSync(join(work, 'sound.wav'), soundtrack(first.cues));
    const target = join(output, `highlight-keeper-${lang}.mp4`);
    const encoded = spawnSync('ffmpeg', ['-v', 'error', '-y', '-framerate', String(FPS), '-i', join(work, '%05d.jpg'), '-i', join(work, 'sound.wav'),
      '-vf', 'scale=in_range=full:in_color_matrix=bt601:out_range=tv:out_color_matrix=bt709,format=yuv420p', '-c:v', 'libx264', '-preset', 'medium', '-crf', '17', '-colorspace', 'bt709', '-color_primaries', 'bt709', '-color_trc', 'bt709',
      '-af', 'loudnorm=I=-16:TP=-1.5', '-ar', '48000', '-c:a', 'aac', '-b:a', '192k', '-movflags', '+faststart', '-shortest', target], { encoding: 'utf8' });
    if (encoded.status !== 0) throw new Error(encoded.stderr);
    console.log(target);
  }
  if (browser.errors.length) throw new Error(browser.errors.join('\n'));
} catch (error) { console.error(error.message); process.exitCode = 1; }
finally { await browser?.close(); rmSync(work, { recursive: true, force: true }); }
process.exit();
