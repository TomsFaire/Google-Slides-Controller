const { test } = require('node:test');
const assert = require('node:assert/strict');
const {
  buildRenderPreviewsScript,
  parseSlidePosition,
  toPreviewResponse
} = require('../src/slide-previews');

const JPEG = 'data:image/jpeg;base64,AAAA';
const raw = (over = {}) => ({
  ok: true, current: { dataUrl: JPEG }, next: { dataUrl: JPEG }, posInSet: '3', setSize: '25', ...over
});

test('the in-page script is self-contained, valid JavaScript', () => {
  assert.doesNotThrow(() => new Function(`return ${buildRenderPreviewsScript()}`));
});

test('slide position prefers ARIA, then falls back to the header in any word order', () => {
  assert.deepEqual(parseSlidePosition({ posInSet: '3', setSize: '25', headerText: 'Slide 9 of 9' }), { current: 3, total: 25 });
  assert.deepEqual(parseSlidePosition({ headerText: 'Slide 7 of 25' }), { current: 7, total: 25 });
  assert.deepEqual(parseSlidePosition({ headerText: '25 / 7' }), { current: 7, total: 25 });
  assert.deepEqual(parseSlidePosition({ headerText: 'Notes' }), { current: null, total: null });
  assert.deepEqual(parseSlidePosition(), { current: null, total: null });
});

test('mid-deck response carries both images and numbers', () => {
  assert.deepEqual(toPreviewResponse(raw()), {
    success: true, currentSlide: 3, nextSlide: 4, totalSlides: 25,
    current: { dataUrl: JPEG }, next: { dataUrl: JPEG }
  });
});

test('last slide succeeds with no next preview', () => {
  const res = toPreviewResponse(raw({ posInSet: '25', next: null }));
  assert.equal(res.success, true);
  assert.equal(res.next, null);
  assert.equal(res.nextSlide, null);
});

test('falls back to the tracked slide number when the page exposes none', () => {
  const res = toPreviewResponse(raw({ posInSet: null, setSize: null }), 5);
  assert.equal(res.currentSlide, 5);
  assert.equal(res.nextSlide, 6);
  assert.equal(res.totalSlides, null);
});

test('missing or non-JPEG current image is a failure', () => {
  assert.equal(toPreviewResponse(null).success, false);
  assert.deepEqual(toPreviewResponse({ ok: false, error: 'nope' }), { success: false, error: 'nope' });
  assert.equal(toPreviewResponse(raw({ current: { dataUrl: 'javascript:alert(1)' } })).success, false);
});
