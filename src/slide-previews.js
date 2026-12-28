'use strict';

/**
 * Current / next slide previews for the web remote.
 *
 * Presenter view draws both previews as inline SVG: the current slide in the
 * page, the next slide in a same-origin iframe. Google keeps both up to date even
 * when the side panel is display:none. Rasterizing that SVG (rather than taking
 * a screenshot of the window) makes previews independent of the notes layout and
 * of the panel's width, and sharp at any output size.
 */

const PREVIEW_OPTIONS = Object.freeze({
  currentWidth: 1280,
  nextWidth: 800,
  jpegQuality: 0.85,
  imageTimeoutMs: 5000,
  maxCachedImages: 40
});

const JPEG_PREFIX = 'data:image/jpeg;base64,';

/**
 * Runs INSIDE the notes page (serialized with toString), so it may only use its
 * argument and page globals.
 */
async function renderPreviewsInPage(options) {
  const XLINK = 'http://www.w3.org/1999/xlink';
  const cache = window.__gsoPreviewCache || (window.__gsoPreviewCache = { images: new Map(), renders: {} });

  const toDataUrl = (blob) => new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });

  async function inlineImage(url) {
    if (cache.images.has(url)) return cache.images.get(url);
    const res = await fetch(url, { signal: AbortSignal.timeout(options.imageTimeoutMs) });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const dataUrl = await toDataUrl(await res.blob());
    if (cache.images.size >= options.maxCachedImages) {
      cache.images.delete(cache.images.keys().next().value);
    }
    cache.images.set(url, dataUrl);
    return dataUrl;
  }

  // An SVG loaded as an image may not fetch anything, so embed its images first.
  async function selfContainedSvg(svg, width, height) {
    const clone = svg.cloneNode(true);
    let missingImages = 0;
    await Promise.all(Array.from(clone.querySelectorAll('image')).map(async (node) => {
      const url = node.getAttribute('href') || node.getAttributeNS(XLINK, 'href');
      if (!url || url.startsWith('data:')) return;
      try {
        const dataUrl = await inlineImage(url);
        node.removeAttributeNS(XLINK, 'href');
        node.setAttribute('href', dataUrl);
      } catch (e) {
        missingImages += 1;
      }
    }));
    clone.removeAttribute('style');
    clone.setAttribute('width', String(width));
    clone.setAttribute('height', String(height));
    return { markup: new XMLSerializer().serializeToString(clone), missingImages };
  }

  async function render(slot, svg, width) {
    const box = svg.viewBox && svg.viewBox.baseVal;
    const ratio = box && box.width > 0 && box.height > 0 ? box.height / box.width : 9 / 16;
    const height = Math.round(width * ratio);
    const key = width + ':' + svg.outerHTML;
    const cached = cache.renders[slot];
    if (cached && cached.key === key) return cached.result;

    const { markup, missingImages } = await selfContainedSvg(svg, width, height);
    const img = new Image();
    img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(markup);
    await img.decode();
    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, width, height);
    ctx.drawImage(img, 0, 0, width, height);
    const result = { dataUrl: canvas.toDataURL('image/jpeg', options.jpegQuality), missingImages };
    // Do not cache an incomplete render: the next poll should retry the image.
    if (!missingImages) cache.renders[slot] = { key, result };
    return result;
  }

  const currentSvg = document.querySelector('.punch-viewer-speakernotes-page-container svg');
  if (!currentSvg) return { ok: false, error: 'Could not locate the current slide in presenter view' };

  // On the last slide Google hides the next-slide frame but may leave old content in it.
  const nextFrame = document.querySelector('.punch-viewer-speakernotes-page-next iframe');
  const nextShown = nextFrame && nextFrame.style.display !== 'none';
  const nextSvg = nextShown && nextFrame.contentDocument
    ? nextFrame.contentDocument.querySelector('svg')
    : null;

  const header = document.querySelector('.punch-viewer-speakernotes-text-header');
  const position = document.querySelector('[aria-posinset]');
  const [current, next] = await Promise.all([
    render('current', currentSvg, options.currentWidth),
    nextSvg ? render('next', nextSvg, options.nextWidth) : null
  ]);
  return {
    ok: true,
    current,
    next,
    headerText: header ? header.textContent : '',
    posInSet: position ? position.getAttribute('aria-posinset') : null,
    setSize: position ? position.getAttribute('aria-setsize') : null
  };
}

function buildRenderPreviewsScript(options = {}) {
  return `(${renderPreviewsInPage.toString()})(${JSON.stringify({ ...PREVIEW_OPTIONS, ...options })})`;
}

function toPositiveInt(value) {
  const n = parseInt(value, 10);
  return Number.isInteger(n) && n > 0 ? n : null;
}

/** Slide position from ARIA attributes, else from the "Slide 3 of 25" header (any language). */
function parseSlidePosition({ posInSet, setSize, headerText } = {}) {
  const current = toPositiveInt(posInSet);
  const total = toPositiveInt(setSize);
  if (current && total) return { current, total };
  const numbers = String(headerText || '').match(/\d+/g) || [];
  if (numbers.length !== 2) return { current, total };
  // Some languages put the total first; the total is never the smaller number.
  const [a, b] = numbers.map(Number);
  return { current: Math.min(a, b) || null, total: Math.max(a, b) || null };
}

function isJpegDataUrl(value) {
  return typeof value === 'string' && value.startsWith(JPEG_PREFIX) && value.length > JPEG_PREFIX.length;
}

/** Turn the in-page result into the /api/get-slide-previews response body. */
function toPreviewResponse(raw, trackedSlide = null) {
  if (!raw || !raw.ok || !raw.current || !isJpegDataUrl(raw.current.dataUrl)) {
    return { success: false, error: (raw && raw.error) || 'Failed to render slide previews' };
  }
  const position = parseSlidePosition(raw);
  const currentSlide = position.current ?? trackedSlide;
  const totalSlides = position.total;
  const hasNext = Boolean(raw.next && isJpegDataUrl(raw.next.dataUrl));
  const isLast = currentSlide !== null && totalSlides !== null && currentSlide >= totalSlides;
  return {
    success: true,
    currentSlide,
    nextSlide: currentSlide !== null && !isLast ? currentSlide + 1 : null,
    totalSlides,
    current: { dataUrl: raw.current.dataUrl },
    next: hasNext ? { dataUrl: raw.next.dataUrl } : null
  };
}

module.exports = {
  buildRenderPreviewsScript,
  parseSlidePosition,
  renderPreviewsInPage,
  toPreviewResponse
};
