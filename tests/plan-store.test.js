const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, '..', 'plan-store.js'), 'utf8');
const PlanStore = vm.runInNewContext(source + '\nPlanStore', { setTimeout, clearTimeout, console });

test('autosave and undo use the current plan after it is replaced', () => {
  let saved;
  const store = new PlanStore('plan', [], () => ({
    setItem: (key, value) => { saved = JSON.parse(value) }
  }));
  const files = { handle: null, markDirty() {} };
  store.connectFiles(files);
  store.replace({ terms: [], topics: [], events: [], school: 'Original' });
  store.snapshot(store.plan);
  store.replace({ terms: [], topics: [], events: [], school: 'Replacement' });

  store.save();
  store.flush();
  assert.equal(saved.school, 'Replacement');

  store.undo();
  store.save();
  store.flush();
  assert.equal(saved.school, 'Original');
  assert.equal(store.undo(), null);
});

test('flushing an autosave writes once even after repeated edits', async () => {
  let writes = 0;
  const store = new PlanStore('plan', [], () => ({ setItem: () => { writes++ } }));
  store.connectFiles({ handle: null, markDirty() {} });
  store.replace({ terms: [], topics: [], events: [] });

  store.save();
  store.save();
  store.flush();
  await new Promise(resolve => setTimeout(resolve, 350));
  assert.equal(writes, 1);
});
