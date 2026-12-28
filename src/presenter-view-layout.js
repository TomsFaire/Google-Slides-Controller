'use strict';

/**
 * Layout control for the Google Slides presenter view (speaker notes window).
 *
 * Google sizes the left side panel (timer + slide previews) ONCE, when the
 * window opens, to exactly 50% of the viewport, and then keeps that pixel width
 * through every later resize. Chrome opens a 730px popup, so its panel starts at
 * 365px and stays there when the window is enlarged. This app opens the popup at
 * full display size, so it gets half of the display instead.
 *
 * Google does not persist the split, but the divider is live: dragging it to the
 * left edge clamps at Google's own minimum (331px, 17% of a 1920px display) and
 * Google's code then repositions the notes text and rescales both previews.
 * Driving the divider is therefore sturdier than overriding widths with CSS,
 * which leaves the inline `left` offsets and preview sizes out of step.
 */

const HIDE_SIDE_PANEL_CSS = `
  /* Hide the slide preview panel and dragger. The previews inside stay live in
     the DOM, which is what src/slide-previews.js reads. */
  td.punch-viewer-speakernotes-side-panel {
    display: none !important;
  }
  div.punch-viewer-speakernotes-dragger {
    display: none !important;
  }

  /* Notes text takes full width */
  div.punch-viewer-speakernotes-text-body-scrollable {
    left: 0 !important;
  }
  div.punch-viewer-speakernotes-text-header-container {
    left: 0 !important;
  }
  div.punch-viewer-speaker-qanda-content {
    left: 0 !important;
  }
`;

const SHRINK_OPTIONS = Object.freeze({
  timeoutMs: 20000,
  pollMs: 200,
  // Google's minimum is 331px today. Anything at or below this counts as
  // "already compact", so a panel that cannot shrink further is a success.
  compactMaxPx: 420
});

/**
 * Runs INSIDE the notes page (serialized with toString), so it may only use its
 * argument and page globals. Waits for the divider, drags it fully left, and
 * retries until the panel has actually settled at its minimum width.
 */
async function shrinkSidePanelInPage(options) {
  const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
  const find = () => ({
    panel: document.querySelector('td.punch-viewer-speakernotes-side-panel'),
    dragger: document.querySelector('div.punch-viewer-speakernotes-dragger')
  });
  const widthOf = (el) => Math.round(el.getBoundingClientRect().width);

  if (window.__gsoShrinkingSidePanel) return { ok: true, skipped: true };
  window.__gsoShrinkingSidePanel = true;
  try {
    const deadline = Date.now() + options.timeoutMs;
    let width = null;
    while (Date.now() < deadline) {
      const { panel, dragger } = find();
      if (panel && dragger && widthOf(panel) > 0) {
        const rect = dragger.getBoundingClientRect();
        const startX = rect.left + rect.width / 2;
        const y = rect.top + rect.height / 2;
        const fire = (type, target, x, buttons) => target.dispatchEvent(new MouseEvent(type, {
          bubbles: true, cancelable: true, view: window,
          clientX: x, clientY: y, screenX: x, screenY: y, button: 0, buttons
        }));
        fire('mousedown', dragger, startX, 1);
        fire('mousemove', document, startX / 2, 1);
        fire('mousemove', document, 0, 1);
        fire('mouseup', document, 0, 0);
        await sleep(options.pollMs);
        width = widthOf(panel);
        if (width > 0 && width <= options.compactMaxPx) {
          return { ok: true, width, viewport: window.innerWidth };
        }
      } else {
        await sleep(options.pollMs);
      }
    }
    return { ok: false, width, viewport: window.innerWidth };
  } finally {
    window.__gsoShrinkingSidePanel = false;
  }
}

function buildShrinkSidePanelScript(options = {}) {
  return `(${shrinkSidePanelInPage.toString()})(${JSON.stringify({ ...SHRINK_OPTIONS, ...options })})`;
}

/**
 * Apply the notesLayout preference to a loaded presenter view.
 * 'hide' removes the side panel; anything else shows it at its minimum width.
 */
async function applyPresenterLayout(webContents, mode) {
  if (mode === 'hide') {
    await webContents.insertCSS(HIDE_SIDE_PANEL_CSS);
    return { ok: true, mode: 'hide' };
  }
  const result = await webContents.executeJavaScript(buildShrinkSidePanelScript());
  return { ...result, mode: 'compact' };
}

module.exports = {
  HIDE_SIDE_PANEL_CSS,
  applyPresenterLayout,
  buildShrinkSidePanelScript,
  shrinkSidePanelInPage
};
