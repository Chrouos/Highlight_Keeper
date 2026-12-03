const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const source = fs.readFileSync(require.resolve('../sidepanel.js'), 'utf8');
const start = source.indexOf('const tabConnections =');
const end = source.indexOf('const saveNote =', start);
const manifest = require('../manifest.json');

(async () => {
  let sends = 0;
  let gets = 0;
  let injections = 0;
  const missingReceiver = new Error('Could not establish connection. Receiving end does not exist.');
  const context = {
    wait: async () => {},
    chrome: {
      tabs: {
        get: async () => ({ url: 'https://example.test/article', status: gets++ === 0 ? 'loading' : 'complete' }),
        sendMessage: async () => {
          if (++sends < 3) throw missingReceiver;
          return { success: true };
        },
      },
      runtime: { getManifest: () => manifest },
      scripting: {
        insertCSS: async ({ files }) => assert.deepEqual(files, manifest.content_scripts[0].css),
        executeScript: async ({ files }) => {
          injections++;
          assert.deepEqual(files, manifest.content_scripts[0].js);
        },
      },
    },
  };
  const send = vm.runInNewContext(source.slice(start, end) + 'sendToTab', context);
  assert.deepEqual(await send(12, { type: 'TOGGLE_READING_DESK' }), { success: true });
  assert.equal(injections, 1);

  const closedPort = new Error('The message port closed before a response was received.');
  context.chrome.tabs.sendMessage = async () => { throw closedPort; };
  await assert.rejects(send(12, { type: 'TOGGLE_READING_DESK' }), error => error === closedPort);
  assert.equal(injections, 1, 'A request that reached its listener must not be replayed');
  console.log('Sidebar reconnects to a tab that just finished loading and avoids replaying delivered messages');
})().catch(error => { console.error(error); process.exitCode = 1; });
