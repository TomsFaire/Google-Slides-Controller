'use strict';

/**
 * Speaker-notes launcher: the one routine that opens notes for launch, manual
 * open, relaunch, reload and crash recovery.
 *
 * Google Slides has no API for this, so the app presses "s" in the presentation
 * window and Slides opens a popup. This module decides when to press, checks
 * that notes really opened, and always ends in a state that can be reported.
 */

const DEFAULT_TIMINGS = Object.freeze({
  settleMs: 250, // pause before the first check, and between "ready" and the first press
  pollMs: 250, // how often to re-check a page that is not ready
  verifyMs: 1000, // time Slides gets to open the popup before pressing again
  readyTimeoutMs: 20000, // longest wait for the page to become ready
  unknownPageGraceMs: 5000, // wait before trusting a Slides URL we do not recognise
  maxPresses: 15
});

/**
 * What kind of page the presentation window is showing.
 *
 * Match on the path segment, not on "/present/": the live URL is
 * ".../present?slide=id.p2", with no slash after "present".
 *
 * @returns {'present'|'editor'|'slides-other'|'sign-in'|'other'}
 */
function classifyPresentationPage(url) {
  let parsed;
  try {
    parsed = new URL(url);
  } catch (e) {
    return 'other';
  }
  if (parsed.hostname === 'accounts.google.com') return 'sign-in';
  if (parsed.hostname !== 'docs.google.com') return 'other';
  if (!/\/presentation\//.test(parsed.pathname)) return 'other';
  if (/\/(present|localpresent)(\/|$)/.test(parsed.pathname)) return 'present';
  if (/\/edit(\/|$)/.test(parsed.pathname)) return 'editor';
  return 'slides-other';
}

function isPresentModeUrl(url) {
  return classifyPresentationPage(url) === 'present';
}

/**
 * @param {object} deps
 * @param {() => boolean} deps.isNotesOpen
 * @param {(win: object) => void} deps.pressKey Sends the "s" shortcut to the window.
 * @param {{ info: Function, warn: Function }} deps.log
 */
function createNotesLauncher({
  isNotesOpen,
  pressKey,
  log,
  timings = {},
  now = Date.now,
  setTimer = setTimeout,
  clearTimer = clearTimeout
}) {
  const t = { ...DEFAULT_TIMINGS, ...timings };
  let lastId = 0; // only ever goes up, so an old launch can never match a new one
  let current = null; // the launch in progress, or null
  let last = { id: 0, state: 'idle', trigger: null, presses: 0, reason: null };

  function publish(launch, state, reason = null) {
    last = { id: launch.id, state, trigger: launch.trigger, presses: launch.presses, reason };
  }

  function settle(launch, state, reason = null) {
    if (launch !== current) return;
    if (launch.timer !== null) clearTimer(launch.timer);
    current = null;
    publish(launch, state, reason);
    const summary = `[NotesLaunch] #${launch.id} (${launch.trigger}) ${state}`;
    if (state === 'failed') log.warn(`${summary}: ${reason} after ${launch.presses} key press(es)`);
    else log.info(summary);
    launch.resolve({ opened: state === 'open', reason });
  }

  function begin(trigger) {
    cancel();
    const launch = { id: ++lastId, trigger, presses: 0, timer: null, resolve: () => {} };
    current = launch;
    return launch;
  }

  function schedule(launch, ms) {
    launch.timer = setTimer(() => {
      launch.timer = null;
      if (launch === current) check(launch);
    }, ms);
  }

  /** null when it is safe to press, otherwise why not. */
  function blockedReason(launch) {
    const { webContents } = launch.win;
    // Main frame only: an embedded video or iframe may load for as long as it likes.
    if (webContents.isLoadingMainFrame()) return 'page-still-loading';
    const page = classifyPresentationPage(webContents.getURL());
    if (page === 'present') return null;
    if (page === 'sign-in') return 'sign-in-required';
    // Google may rename the present URL again. Trust an unknown Slides page after a
    // short wait, but never the editor: there "s" would be typed into the deck.
    const waited = now() - launch.waitingSince;
    if (page === 'slides-other' && waited >= t.unknownPageGraceMs) return null;
    return 'not-in-present-mode';
  }

  function press(launch) {
    launch.presses++;
    publish(launch, 'opening');
    log.info(`[NotesLaunch] #${launch.id} (${launch.trigger}) pressing s, attempt ${launch.presses}`);
    pressKey(launch.win);
    if (launch === current) schedule(launch, t.verifyMs);
  }

  function check(launch) {
    if (isNotesOpen()) return settle(launch, 'open');
    if (!launch.win || launch.win.isDestroyed()) return settle(launch, 'failed', 'presentation-closed');

    // An explicit request gets one press whatever the page looks like.
    if (launch.force && launch.presses === 0) return press(launch);

    const reason = blockedReason(launch);
    if (reason) {
      launch.settled = false;
      if (now() - launch.waitingSince >= t.readyTimeoutMs) return settle(launch, 'failed', reason);
      return schedule(launch, t.pollMs);
    }
    if (!launch.settled) {
      launch.settled = true;
      return schedule(launch, t.settleMs);
    }
    if (launch.presses >= t.maxPresses) return settle(launch, 'failed', 'no-response-to-key');
    return press(launch);
  }

  /**
   * Record that notes are wanted but the page is not ready to be driven yet.
   * Keeps isPending() true through a load, so a reload during it keeps notes too.
   * @returns {number} launch id, for fail()
   */
  function expect(trigger) {
    const launch = begin(trigger);
    publish(launch, 'waiting');
    return launch.id;
  }

  /** End launch `id` as failed. Ignored if a newer launch has replaced it. */
  function fail(id, reason) {
    if (current && current.id === id) settle(current, 'failed', reason);
  }

  /**
   * Open notes in `win`, replacing any launch in progress. Never rejects.
   * @returns {Promise<{ opened: boolean, reason: string|null }>}
   */
  function open({ win, trigger, force = false }) {
    const launch = begin(trigger);
    Object.assign(launch, { win, force, waitingSince: now(), settled: false });
    publish(launch, 'opening');
    const result = new Promise(resolve => {
      launch.resolve = resolve;
    });
    if (isNotesOpen()) settle(launch, 'open');
    else schedule(launch, force ? 50 : t.settleMs);
    return result;
  }

  function cancel() {
    if (current) settle(current, 'cancelled', 'cancelled');
  }

  /** Call as soon as the notes window is captured. */
  function notifyOpened() {
    if (current) settle(current, 'open');
  }

  return {
    expect,
    fail,
    open,
    cancel,
    notifyOpened,
    isPending: () => current !== null,
    status: () => ({ ...last })
  };
}

module.exports = { classifyPresentationPage, isPresentModeUrl, createNotesLauncher };
