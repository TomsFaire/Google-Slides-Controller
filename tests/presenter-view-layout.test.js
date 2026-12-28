const { test } = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const {
  HIDE_SIDE_PANEL_CSS,
  applyPresenterLayout,
  buildShrinkSidePanelScript
} = require('../src/presenter-view-layout');

const GOOGLE_MIN_WIDTH = 331;

/** Minimal presenter view: a side panel whose divider behaves like Google's. */
function fakePresenterPage({ viewport = 1920, readyAfter = 0, dragWorksAfter = 0, clampTo = GOOGLE_MIN_WIDTH } = {}) {
  const state = { width: viewport / 2, dragging: false, queries: 0, drags: 0 };
  const panel = { getBoundingClientRect: () => ({ width: state.width }) };
  const onEvent = (event) => {
    if (event.type === 'mousedown') state.dragging = true;
    if (event.type === 'mousemove' && state.dragging && state.drags >= dragWorksAfter) {
      state.width = Math.max(clampTo, event.clientX);
    }
    if (event.type === 'mouseup') {
      state.dragging = false;
      state.drags += 1;
    }
  };
  const dragger = {
    getBoundingClientRect: () => ({ left: state.width - 5, width: 9, top: 0, height: 1080 }),
    dispatchEvent: onEvent
  };
  const context = vm.createContext({
    setTimeout,
    MouseEvent: class { constructor(type, init) { Object.assign(this, init, { type }); } },
    document: {
      dispatchEvent: onEvent,
      querySelector: (selector) => {
        state.queries += 1;
        if (state.queries <= readyAfter) return null;
        return selector.includes('dragger') ? dragger : panel;
      }
    }
  });
  context.window = context;
  context.innerWidth = viewport;
  return { state, run: (options) => vm.runInContext(buildShrinkSidePanelScript({ pollMs: 1, ...options }), context) };
}

test('shrinks the 50% side panel to Google\'s minimum at common display widths', async () => {
  for (const viewport of [1024, 1280, 1920, 2560, 3840]) {
    const page = fakePresenterPage({ viewport });
    const result = await page.run();
    assert.equal(result.ok, true);
    assert.equal(result.width, GOOGLE_MIN_WIDTH);
    assert.equal(page.state.dragging, false);
  }
});

test('waits for the presenter view to render', async () => {
  const result = await fakePresenterPage({ readyAfter: 6 }).run();
  assert.equal(result.ok, true);
});

test('retries when the divider exists before Google has wired it up', async () => {
  const page = fakePresenterPage({ dragWorksAfter: 3 });
  assert.equal((await page.run()).ok, true);
  assert.equal(page.state.drags, 4);
});

test('reports failure instead of looping forever when the panel will not shrink', async () => {
  const result = await fakePresenterPage({ clampTo: 900 }).run({ timeoutMs: 30 });
  assert.equal(result.ok, false);
  assert.equal(result.width, 900);
});

test('hide mode injects CSS only; default mode drives the divider only', async () => {
  const calls = [];
  const webContents = {
    insertCSS: async (css) => { calls.push(['css', css]); },
    executeJavaScript: async () => { calls.push(['js']); return { ok: true, width: 331 }; }
  };
  assert.deepEqual(await applyPresenterLayout(webContents, 'hide'), { ok: true, mode: 'hide' });
  assert.deepEqual(await applyPresenterLayout(webContents, 'default'), { ok: true, width: 331, mode: 'compact' });
  assert.deepEqual(calls, [['css', HIDE_SIDE_PANEL_CSS], ['js']]);
});
