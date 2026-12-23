// Synthesizes the whole soundtrack, so the video carries no third-party audio.
const RATE = 44100, BEAT = 60 / 84;
const note = (n) => 440 * 2 ** ((n - 69) / 12);

// cues: { total, title, end, sweeps, clicks, keys } in milliseconds. Returns a stereo 16-bit WAV.
export function soundtrack({ total, title, end, sweeps, clicks, keys }) {
  const length = Math.ceil(total / 1000 * RATE), left = new Float32Array(length), right = new Float32Array(length);
  let seed = 7; const noise = () => (seed = (seed * 16807) % 2147483647) / 1073741823.5 - 1;
  const add = (at, seconds, pan, voice) => {
    const start = Math.round(at * RATE), l = Math.cos((pan + 1) * Math.PI / 4), r = Math.sin((pan + 1) * Math.PI / 4);
    for (let i = 0; i < seconds * RATE && start + i < length; i++) { const v = voice(i / RATE); left[start + i] += v * l; right[start + i] += v * r; }
  };
  const pluck = (at, n, gain, pan) => { const w = 2 * Math.PI * note(n); add(at, 2.2, pan, (t) => gain * Math.min(1, t / .004) * Math.exp(-t * 3) * (Math.sin(w * t + 1.1 * Math.exp(-t * 7) * Math.sin(w * 2 * t)) + .18 * Math.sin(w * 3 * t) * Math.exp(-t * 9))); };
  const pad = (at, n, seconds, pan) => { const w = 2 * Math.PI * note(n); add(at, seconds + .9, pan, (t) => .02 * Math.min(1, t / .9) * Math.min(1, Math.max(0, (seconds + .9 - t) / .9)) * (Math.sin(w * t) + Math.sin(w * 1.003 * t) + .35 * Math.sin(w * 2 * t))); };

  const chords = [[53, 60, 64, 67, 69], [55, 59, 62, 67, 71], [52, 59, 62, 67, 71], [57, 60, 64, 67, 72]], bar = BEAT * 4;
  const pattern = [1, 3, 2, 4, 1, 3, 4, 2], from = title / 1000;
  pad(0, 57, from - .3, -.2); pad(0, 64, from - .3, .3);
  for (let i = 0, at = from; at < end / 1000 - .2; i++, at += bar) {
    const chord = chords[i % 4], span = Math.min(bar, end / 1000 - at);
    chord.forEach((n, k) => pad(at, n, span, (k - 2) * .3));
    add(at, 2.4, 0, (t) => .13 * Math.min(1, t / .01) * Math.exp(-t * 1.5) * Math.sin(2 * Math.PI * note(chord[0] - 12) * t));
    pattern.forEach((k, step) => { const when = at + step * BEAT / 2; if (when < end / 1000 - .2) pluck(when, chord[k] + 12, step % 4 ? .055 : .08, step % 2 ? .4 : -.35); });
    if (i > 1) for (let beat = 0; beat < 4; beat++) { const when = at + beat * BEAT; if (when > end / 1000 - .2) break;
      if (beat % 2 === 0) add(when, .3, 0, (t) => .2 * Math.exp(-t * 16) * Math.sin(2 * Math.PI * (48 * t + 4 * (1 - Math.exp(-t * 30)))));
      let last = 0; add(when + BEAT / 2, .05, .2, (t) => { const n = noise(), v = n - last; last = n; return .012 * Math.exp(-t * 90) * v; }); }
  }
  [53, 60, 64, 67, 72, 76].forEach((n, i) => { pluck(end / 1000 + i * .09, n + (i ? 12 : 0), .1, (i - 2.5) * .2); pad(end / 1000, n, 3, (i - 2.5) * .2); });

  // Interface sounds: marker sweep, click, key.
  for (const at of sweeps) { let low = 0; add(at / 1000, .5, 0, (t) => { low += (noise() - low) * (.12 + t * .5); return .09 * Math.sin(Math.PI * Math.min(1, t / .5)) ** 2 * low; }); }
  for (const at of clicks) add(at / 1000, .06, .1, (t) => .16 * Math.exp(-t * 130) * (Math.sin(2 * Math.PI * 1900 * t) + .5 * noise()));
  for (const at of keys) { const tone = 900 + 250 * noise(); add(at / 1000, .04, -.1, (t) => .035 * Math.exp(-t * 170) * (Math.sin(2 * Math.PI * tone * t) + noise())); }

  const wav = Buffer.alloc(44 + length * 4);
  wav.write('RIFF', 0); wav.writeUInt32LE(36 + length * 4, 4); wav.write('WAVEfmt ', 8); wav.writeUInt32LE(16, 16); wav.writeUInt16LE(1, 20); wav.writeUInt16LE(2, 22);
  wav.writeUInt32LE(RATE, 24); wav.writeUInt32LE(RATE * 4, 28); wav.writeUInt16LE(4, 32); wav.writeUInt16LE(16, 34); wav.write('data', 36); wav.writeUInt32LE(length * 4, 40);
  for (let i = 0; i < length; i++) {
    const fade = Math.min(1, (length - i) / RATE / 1.6);
    wav.writeInt16LE(Math.round(Math.tanh(left[i] * 1.2) * fade * 32000), 44 + i * 4); wav.writeInt16LE(Math.round(Math.tanh(right[i] * 1.2) * fade * 32000), 46 + i * 4);
  }
  return wav;
}
