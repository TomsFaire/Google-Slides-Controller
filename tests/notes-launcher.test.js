const { test } = require('node:test');
const assert = require('node:assert/strict');

const { classifyPresentationPage, createNotesLauncher } = require('../src/notes-launcher');

const DECK = 'https://docs.google.com/presentation/d/1qKhywpFhjG4tAtA1e2Rk9dB2lVk_uu5_Ol5TaBhvvPo';
// What Slides really reports after loading toPresentUrl() (captured from a live launch).
const LIVE_PRESENT_URL = `${DECK}/present?slide=id.p2`;
const SIGN_IN_URL = 'https://accounts.google.com/v3/signin/identifier?continue=x';

/** Deterministic clock: timers only run when advance() is called. */
function fakeClock() {
  let time = 0;
  let nextId = 1;
  const timers = new Map();
  return {
    now: () => time,
    setTimer: (fn, ms) => {
      const id = nextId++;
      timers.set(id, { fn, at: time + ms });
      return id;
    },
    clearTimer: id => timers.delete(id),
    pending: () => timers.size,
    advance(ms) {
      const end = time + ms;
      for (;;) {
        const due = [...timers].filter(([, t]) => t.at <= end).sort((a, b) => a[1].at - b[1].at)[0];
        if (!due) break;
        timers.delete(due[0]);
        time = due[1].at;
        due[1].fn();
      }
      time = end;
    }
  };
}

function fakeWindow({ url = LIVE_PRESENT_URL, loading = false } = {}) {
  const win = { url, loading, destroyed: false };
  win.isDestroyed = () => win.destroyed;
  win.webContents = { getURL: () => win.url, isLoadingMainFrame: () => win.loading };
  return win;
}

/** Harness: `opensOnPress` is the press number that makes Slides open notes (0 = never). */
function setup({ opensOnPress = 1 } = {}) {
  const clock = fakeClock();
  const state = { notesOpen: false, presses: [], warnings: [] };
  const launcher = createNotesLauncher({
    isNotesOpen: () => state.notesOpen,
    pressKey: win => {
      state.presses.push(win);
      if (state.presses.length === opensOnPress) {
        state.notesOpen = true;
        launcher.notifyOpened();
      }
    },
    log: { info: () => {}, warn: msg => state.warnings.push(msg) },
    now: clock.now,
    setTimer: clock.setTimer,
    clearTimer: clock.clearTimer
  });
  return { clock, state, launcher };
}

// ── page classification ──────────────────────────────────────────────────────

test('recognises the real present URL, which has no slash after "present"', () => {
  for (const url of [
    LIVE_PRESENT_URL,
    `${DECK}/present`,
    `${DECK}/present#slide=id.p4`,
    `${DECK}/present/`,
    `${DECK}/localpresent?slide=id.p`,
    'https://docs.google.com/presentation/u/1/d/abc/present?slide=id.p',
    'https://docs.google.com/a/example.com/presentation/d/abc/present'
  ]) {
    assert.equal(classifyPresentationPage(url), 'present', url);
  }
});

test('does not mistake other pages for present mode', () => {
  assert.equal(classifyPresentationPage(`${DECK}/edit?x=/present/`), 'editor');
  assert.equal(classifyPresentationPage(SIGN_IN_URL), 'sign-in');
  assert.equal(classifyPresentationPage(`${DECK}/newviewer`), 'slides-other');
  assert.equal(classifyPresentationPage('https://example.com/present'), 'other');
  assert.equal(classifyPresentationPage(''), 'other');
});

// ── opening ──────────────────────────────────────────────────────────────────

test('regression: opens notes on the real present URL', async () => {
  const { clock, state, launcher } = setup();
  const result = launcher.open({ win: fakeWindow(), trigger: 'launch' });
  clock.advance(5000);
  assert.equal(state.presses.length, 1);
  assert.deepEqual(await result, { opened: true, reason: null });
  assert.equal(launcher.status().state, 'open');
});

test('waits for loading without using up key presses', () => {
  const { clock, state, launcher } = setup();
  const win = fakeWindow({ loading: true });
  launcher.open({ win, trigger: 'launch' });
  clock.advance(18000);
  assert.equal(state.presses.length, 0);
  win.loading = false;
  clock.advance(2000);
  assert.equal(state.presses.length, 1);
  assert.equal(launcher.status().state, 'open');
});

test('presses again when Slides ignored the first press, then stops', () => {
  const { clock, state, launcher } = setup({ opensOnPress: 3 });
  launcher.open({ win: fakeWindow(), trigger: 'launch' });
  clock.advance(60000);
  assert.equal(state.presses.length, 3);
  assert.equal(clock.pending(), 0);
});

test('does nothing when notes are already open', async () => {
  const { state, launcher } = setup();
  state.notesOpen = true;
  assert.deepEqual(await launcher.open({ win: fakeWindow(), trigger: 'manual' }), { opened: true, reason: null });
  assert.equal(state.presses.length, 0);
});

test('does not reopen notes the operator closed right after they opened', () => {
  const { clock, state, launcher } = setup();
  launcher.open({ win: fakeWindow(), trigger: 'launch' });
  clock.advance(600);
  assert.equal(state.presses.length, 1);
  state.notesOpen = false;
  clock.advance(60000);
  assert.equal(state.presses.length, 1);
});

test('still presses if Google renames the present URL', () => {
  const { clock, state, launcher } = setup();
  launcher.open({ win: fakeWindow({ url: `${DECK}/newviewer` }), trigger: 'launch' });
  clock.advance(15000);
  assert.equal(state.presses.length, 1);
});

test('manual open presses even on an unrecognised page, but only once', () => {
  const { clock, state, launcher } = setup({ opensOnPress: 0 });
  launcher.open({ win: fakeWindow({ url: `${DECK}/edit` }), trigger: 'manual', force: true });
  clock.advance(60000);
  assert.equal(state.presses.length, 1);
});

// ── visible failure ──────────────────────────────────────────────────────────

for (const [name, winOptions, reason] of [
  ['the sign-in page is showing', { url: SIGN_IN_URL }, 'sign-in-required'],
  ['the deck is in the editor', { url: `${DECK}/edit` }, 'not-in-present-mode'],
  ['the page never finishes loading', { loading: true }, 'page-still-loading'],
  ['Slides ignores every press', {}, 'no-response-to-key']
]) {
  test(`reports ${reason} when ${name}`, async () => {
    const { clock, state, launcher } = setup({ opensOnPress: 0 });
    const result = launcher.open({ win: fakeWindow(winOptions), trigger: 'launch' });
    clock.advance(60000);
    assert.deepEqual(await result, { opened: false, reason });
    assert.equal(launcher.status().state, 'failed');
    assert.equal(launcher.status().reason, reason);
    assert.equal(launcher.status().trigger, 'launch');
    assert.equal(state.warnings.length, 1);
    assert.match(state.warnings[0], new RegExp(reason));
    if (winOptions.url) assert.equal(state.presses.length, 0);
  });
}

test('reports presentation-closed when the window goes away', async () => {
  const { clock, launcher } = setup();
  const win = fakeWindow({ loading: true });
  const result = launcher.open({ win, trigger: 'launch' });
  win.destroyed = true;
  clock.advance(2000);
  assert.deepEqual(await result, { opened: false, reason: 'presentation-closed' });
});

test('reports presentation-closed when there is no window, instead of throwing', async () => {
  const { clock, state, launcher } = setup();
  const result = launcher.open({ win: null, trigger: 'relaunch', force: true });
  clock.advance(2000);
  assert.deepEqual(await result, { opened: false, reason: 'presentation-closed' });
  assert.equal(state.presses.length, 0);
  assert.equal(clock.pending(), 0);
});

// ── stale launches ───────────────────────────────────────────────────────────

test('a cancelled launch never presses, even before its first check', async () => {
  const { clock, state, launcher } = setup();
  const result = launcher.open({ win: fakeWindow(), trigger: 'launch' });
  launcher.cancel();
  clock.advance(60000);
  assert.equal(state.presses.length, 0);
  assert.equal(clock.pending(), 0);
  assert.deepEqual(await result, { opened: false, reason: 'cancelled' });
});

test('a stale launch cannot act for the launch that replaced it', () => {
  const { clock, state, launcher } = setup();
  const oldWin = fakeWindow();
  const newWin = fakeWindow();
  launcher.open({ win: oldWin, trigger: 'launch' });
  launcher.cancel();
  launcher.open({ win: newWin, trigger: 'launch' });
  clock.advance(60000);
  assert.deepEqual(state.presses, [newWin]);
});

test('launch ids are never reused after a cancel', () => {
  const { launcher } = setup();
  launcher.open({ win: fakeWindow(), trigger: 'launch' });
  const first = launcher.status().id;
  launcher.cancel();
  launcher.open({ win: fakeWindow(), trigger: 'reload' });
  assert.ok(launcher.status().id > first);
});

// ── reload ───────────────────────────────────────────────────────────────────

test('reload: notes stay wanted while the deck loads, so a second reload keeps them', () => {
  const { clock, state, launcher } = setup();
  launcher.expect('reload');
  assert.equal(launcher.isPending(), true);
  clock.advance(10000);
  assert.equal(state.presses.length, 0); // nothing is pressed until the slide is restored
  launcher.open({ win: fakeWindow(), trigger: 'reload' });
  assert.equal(launcher.isPending(), true);
  clock.advance(5000);
  assert.equal(state.presses.length, 1);
  assert.equal(launcher.isPending(), false);
});

test('a plain launch during a reload drops the pending notes', () => {
  const { launcher } = setup();
  launcher.expect('reload');
  launcher.cancel();
  assert.equal(launcher.isPending(), false);
});

test('a page that fails to load ends as a visible failure, not an endless wait', () => {
  const { state, launcher } = setup();
  const id = launcher.expect('launch');
  launcher.fail(id, 'page-load-failed');
  assert.equal(launcher.isPending(), false);
  assert.equal(launcher.status().state, 'failed');
  assert.equal(launcher.status().reason, 'page-load-failed');
  assert.equal(state.warnings.length, 1);
});

test('a late failure from an old window does not end the newer launch', () => {
  const { launcher } = setup();
  const oldId = launcher.expect('launch');
  launcher.expect('reload');
  launcher.fail(oldId, 'presentation-closed');
  assert.equal(launcher.isPending(), true);
  assert.equal(launcher.status().trigger, 'reload');
});
