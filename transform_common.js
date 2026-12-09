'use strict';

/**
 * Shared transformation utilities for ep_docx_html_customizer.
 *
 * The function exported here receives a DOM `document` (real browser DOM or jsdom) and mutates it
 * in-place, applying the same set of conversions we perform for DOCX import:
 *   • Line-break insertion around headings.
 *   • Alignment wrapper (<center>, <right>, etc.).
 *   • Ordered-list flattening.
 *   • Image span replacement compatible with ep_image_insert.
 *   • Hyperlink <a> → <span class="hyperlink-…"> conversion.
 *   • Basic colour & size mapping.
 *   • Table → tbljson-… lines (compatible with ep_tables5).
 *
 * The implementation is a trimmed copy of the logic that already existed in index.js, but stripped
 * of Node-only APIs so that it can run in the browser as well.  Where file-system access was
 * required (e.g., converting relative image src into data URIs) the behaviour now depends on the
 * options.env flag – it is executed only on the server side.
 */

// We intentionally avoid unconditional `require()` of Node modules so that this file can be
// bundled for the browser without pulling in heavy stubs.
let fs, path, mime;
if (typeof window === 'undefined') {
  const _req = eval('require'); // avoid static analysis by bundlers
  fs = _req('fs');
  path = _req('path');
  mime = _req('mime');
}

const logger = (() => {
  // Use log4js in Node, console in browser.
  if (typeof window === 'undefined') {
    try {
      const _req = eval('require');
      return _req('log4js').getLogger('ep_docx_html_customizer');
    } catch (_) { /* fall through */ }
  }
  return {
    debug: console.debug.bind(console),
    info: console.info.bind(console),
    warn: console.warn.bind(console),
    error: console.error.bind(console),
  };
})();

// Helper for stable random ids (client and server)
const rand = () => Math.random().toString(36).slice(2, 8);

// Base64 encode helper (URL-safe) reused by table logic
const enc = (s) => {
  if (typeof btoa === 'function') {
    return btoa(s).replace(/\+/g, '-').replace(/\//g, '_');
  } else if (typeof Buffer === 'function') {
    return Buffer.from(s).toString('base64').replace(/\+/g, '-').replace(/\//g, '_');
  }
  return s;
};

// Same delimiter used by ep_tables5
const DELIMITER = '\u241F';
const ZWSP = '\u200B';

/**
 * True when a pasted image already lives in this deployment's own image store.
 *
 * With signed-cookie delivery (ep_images_extended) the store is private: a
 * script fetch sends no CloudFront cookies and the server-side proxy has none,
 * so such an image can never be downloaded for re-upload. It is already where
 * an upload would put it, so the paste keeps the reference unchanged.
 *
 * @param {string} url - The decoded image URL from the clipboard span
 * @param {object} delivery - clientVars.ep_images_extended.delivery
 * @returns {boolean}
 */
function isOwnHostedImage(url, delivery) {
  if (!delivery || delivery.mode !== 'signed_cookie' || typeof url !== 'string') return false;
  let parsed;
  try { parsed = new URL(url); } catch (_) { return false; }
  if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') return false;
  const legacy = Array.isArray(delivery.legacyBaseURLs) ? delivery.legacyBaseURLs : [];
  return [delivery.baseURL, ...legacy].some((value) => {
    let base;
    try { base = new URL(value); } catch (_) { return false; }
    const prefix = base.pathname.endsWith('/') ? base.pathname : `${base.pathname}/`;
    return parsed.origin === base.origin && parsed.pathname.startsWith(prefix);
  });
}

/**
 * Upload an image to S3 using the existing ep_images_extended endpoint (browser environment)
 * @param {Blob} blob - The image blob
 * @param {string} filename - The filename to use
 * @param {string} padId - The pad ID
 * @returns {Promise<string|null>} - The public URL or null if failed
 */
async function uploadImageToS3Browser(blob, filename, padId) {
  try {
    // Check if we're in browser environment and S3 is configured
    if (typeof window === 'undefined') {
      throw new Error('Not in browser environment');
    }
    
    // Prefer capability detection over strict config checks: try presign endpoint first.
    // If it fails, return null so callers can fall back gracefully.
    const queryParams = new URLSearchParams({ name: filename, type: blob.type });
    const basePath = window.location.pathname.split('/p/')[0] || '';
    const candidates = [
      `${basePath}/p/${padId}/pluginfw/ep_images_extended/s3_presign?${queryParams}`,
      `/p/${padId}/pluginfw/ep_images_extended/s3_presign?${queryParams}`,
    ];
    
    let presignData = null;
    let lastErrText = '';
    for (const url of candidates) {
      try {
        const resp = await fetch(url);
        if (!resp.ok) {
          lastErrText = await resp.text().catch(() => '');
          continue;
        }
        const json = await resp.json();
        if (json && json.signedUrl && json.publicUrl) {
          presignData = json;
          break;
        }
      } catch (e) {
        lastErrText = String(e && e.message || e);
      }
    }

    if (!presignData) {
      console.warn('[transform_common] presign not available, falling back (reason):', lastErrText);
      return null;
    }

    if (!presignData.signedUrl || !presignData.publicUrl) {
      throw new Error('Invalid presign response');
    }

    // Upload to S3
    const uploadResp = await fetch(presignData.signedUrl, {
      method: 'PUT',
      headers: { 'Content-Type': blob.type },
      body: blob,
    });

    if (!uploadResp.ok) {
      throw new Error(`S3 upload failed: ${uploadResp.status}`);
    }

    return presignData.publicUrl;
  } catch (error) {
    console.warn('[transform_common] S3 upload failed:', error);
    return null;
  }
}

// Add a helper that performs a CORS fetch with automatic same-origin proxy fallback.
// It mirrors the logic previously duplicated in clipboard.js so other plugins (for
// example ep_images_extended) can reuse it without copy-pasting.
async function fetchWithCorsProxy(url, opts = {}) {
  const timeoutMs = opts.timeoutMs || 10000;
  const controller = (typeof AbortController === 'function') ? new AbortController() : null;
  const timer = controller ? setTimeout(() => controller.abort(), timeoutMs) : null;

  const tryFetch = async (fetchUrl) => {
    const resp = await fetch(fetchUrl, controller ? { signal: controller.signal } : {});
    if (resp.ok) return resp;
    throw new Error(`status ${resp.status}`);
  };

  try {
    // First attempt: regular CORS request.
    return await tryFetch(url);
  } catch (e) {
    // Fall back to the same-origin proxy that ep_docx_html_customizer registers.
    const basePath = (typeof window !== 'undefined') ? (window.location.pathname.split('/p/')[0] || '') : '';
    const origin   = (typeof window !== 'undefined') ? window.location.origin : '';
    const candidateUrls = [
      `${basePath}/ep_docx_image_proxy?url=${encodeURIComponent(url)}`,
      `/ep_docx_image_proxy?url=${encodeURIComponent(url)}`,
      `${origin}${basePath}/ep_docx_image_proxy?url=${encodeURIComponent(url)}`,
    ];
    for (const proxy of candidateUrls) {
      try {
        return await tryFetch(proxy);
      } catch (_) { /* keep trying */ }
    }
    throw e; // Nothing worked – propagate original error
  } finally {
    if (timer) clearTimeout(timer);
  }
}

// Expose globally so that other plugins (e.g. ep_images_extended) can use it without
// complex cross-plugin require paths.
if (typeof window !== 'undefined' && typeof window.fetchWithCorsProxy !== 'function') {
  window.fetchWithCorsProxy = fetchWithCorsProxy;
}

function customizeDocument(document, options = {}) {
  let modified = false;

  /* ───────────── Headings ───────────── */
  const headingElements = Array.from(document.querySelectorAll('h1, h2, h3, h4, h5, h6'));
  headingElements.forEach((heading) => {
    const parent = heading.parentNode;
    const brBefore = document.createElement('br');
    parent.insertBefore(brBefore, heading);
    const brAfter = document.createElement('br');
    if (heading.nextSibling) parent.insertBefore(brAfter, heading.nextSibling);
    else parent.appendChild(brAfter);
    modified = true;
  });

  /* ───────────── Alignment ───────────── */
  const ALIGN_MAP = {center: 'center', right: 'right', justify: 'justify', left: 'left'};
  const alignedBlocks = Array.from(document.querySelectorAll('[style*="text-align"], [align]'));
  alignedBlocks.forEach((blk) => {
    const tagName = blk.tagName.toLowerCase();
    if (['center', 'left', 'right', 'justify'].includes(tagName)) return;
    if (blk.closest('table')) return; // ignore inside tables

    let alignVal = (blk.getAttribute('align') || '').toLowerCase();
    if (!alignVal) {
      const m = /text-align\s*:\s*(left|right|center|justify)/i.exec(blk.getAttribute('style') || '');
      if (m) alignVal = m[1].toLowerCase();
    }
    if (!ALIGN_MAP[alignVal] || alignVal === 'left') return;

    const wrapper = document.createElement(ALIGN_MAP[alignVal]);
    const parent = blk.parentNode;
    const isHeading = /^h[1-6]$/i.test(blk.tagName);
    if (isHeading) {
      parent.replaceChild(wrapper, blk);
      wrapper.appendChild(blk);
      blk.removeAttribute('align');
      blk.style.removeProperty && blk.style.removeProperty('text-align');
    } else {
      wrapper.innerHTML = blk.innerHTML;
      parent.replaceChild(wrapper, blk);
    }
    const br = document.createElement('br');
    if (wrapper.nextSibling) parent.insertBefore(br, wrapper.nextSibling);
    else parent.appendChild(br);
    modified = true;
  });

  /* ───────────── Ordered-list flattening ───────────── */
  const processOrderedList = (olNode, depth = 0) => {
    const startAttr = parseInt(olNode.getAttribute('start') || '1', 10);
    let counter = isNaN(startAttr) ? 1 : startAttr;
    const frag = document.createDocumentFragment();
    Array.from(olNode.children).forEach((child) => {
      if (child.tagName && child.tagName.toLowerCase() === 'li') {
        const prefixSpan = document.createElement('span');
        prefixSpan.textContent = `${counter}. `;
        const p = document.createElement('div');
        const liClone = child.cloneNode(true);
        const nestedOLs = liClone.querySelectorAll('ol');
        nestedOLs.forEach((nested) => {
          const replacement = processOrderedList(nested, depth + 1);
          nested.parentNode.replaceChild(replacement, nested);
        });
        if (liClone.childNodes.length === 1 && liClone.firstChild.tagName && liClone.firstChild.tagName.toLowerCase() === 'p') {
          const innerP = liClone.firstChild;
          while (innerP.firstChild) p.appendChild(innerP.firstChild);
        } else {
          while (liClone.firstChild) p.appendChild(liClone.firstChild);
        }
        p.insertBefore(prefixSpan, p.firstChild);
        if (depth > 0) p.style.marginLeft = `${depth * 1.5}em`;
        frag.appendChild(p);
        counter += 1;
      }
    });
    modified = true;
    return frag;
  };
  Array.from(document.querySelectorAll('ol')).forEach((ol) => {
    const replacement = processOrderedList(ol);
    ol.parentNode.replaceChild(replacement, ol);
  });

  /* ───────────── Images ───────────── */
  const cssImageSizeMap = {};
  try {
    document.querySelectorAll('style').forEach((styleNode) => {
      const cssText = styleNode.textContent || '';
      cssText.split('}').forEach((rule) => {
        const m = rule.match(/\.([^,{\s]+)\s*\{([^}]*)/); // .classname { ... }
        if (!m) return;
        const cls = m[1].trim();
        const decls = m[2] || '';
        const wMatch = /width\s*:\s*([^;]+)/i.exec(decls);
        const hMatch = /height\s*:\s*([^;]+)/i.exec(decls);
        if (wMatch || hMatch) {
          cssImageSizeMap[cls] = {
            w: wMatch ? wMatch[1].trim() : null,
            h: hMatch ? hMatch[1].trim() : null,
          };
        }
      });
    });
  } catch (e) { /* swallow but log */ console.warn('[transform_common] CSS parse error', e); }

  const images = document.querySelectorAll('img');
  images.forEach((img) => {
    let src = img.getAttribute('src');
    if (!src) return;

    if (typeof window === 'undefined' && fs && !src.startsWith('http') && !src.startsWith('data:') && !src.startsWith('/')) {
      // Node env: try to inline relative image as data URI
      try {
        const imagePath = path.resolve(options.destDir || process.cwd(), src);
        if (fs.existsSync(imagePath)) {
          const buffer = fs.readFileSync(imagePath);
          const mimeType = mime.getType(imagePath) || 'application/octet-stream';
          src = `data:${mimeType};base64,${buffer.toString('base64')}`;
        }
      } catch (e) {
        logger.warn('Image inlining failed', e);
      }
    }

    const outerSpan = document.createElement('span');
    outerSpan.textContent = ZWSP;
    let classes = 'inline-image character image-placeholder';
    classes += ` image:${encodeURIComponent(src)}`;

    // Preserve explicit width/height from the source HTML so that ep_images_extended can
    // recreate the original size immediately after the paste (even before remote inlining
    // occurs).  This mirrors the logic already present in the server-side import path
    // (index.js) so both clipboard and document import behave identically.

    let imgWidthAttr  = img.getAttribute('width')  || (img.style && img.style.width)  || '';
    let imgHeightAttr = img.getAttribute('height') || (img.style && img.style.height) || '';

    // Fallback to CSS rule–declared sizes if direct attrs missing
    if (!imgWidthAttr || !imgHeightAttr) {
      const classesImg = (img.className || '').split(/\s+/).filter(Boolean);
      for (const c of classesImg) {
        const entry = cssImageSizeMap[c];
        if (entry) {
          if (!imgWidthAttr && entry.w)  imgWidthAttr  = entry.w;
          if (!imgHeightAttr && entry.h) imgHeightAttr = entry.h;
          if (imgWidthAttr && imgHeightAttr) break;
        }
      }
    }

    // Helper: returns a pixel value string with "px" suffix when the input is a plain number.
    const _normaliseDim = (val) => {
      if (!val) return null;
      const trimmed = String(val).trim();
      // Accept formats like "123", "123px", "123.4", "123.4px" (case-insensitive)
      const m = /^([0-9]+(?:\.[0-9]+)?)(px)?$/i.exec(trimmed);
      if (m) return `${m[1]}px`;
      return trimmed; // keep original (e.g. "%", "pt", etc.)
    };

    const imgWidthPx  = _normaliseDim(imgWidthAttr);
    const imgHeightPx = _normaliseDim(imgHeightAttr);

    if (imgWidthPx)  classes += ` image-width:${imgWidthPx}`;
    if (imgHeightPx) classes += ` image-height:${imgHeightPx}`;

    // Add CSS aspect ratio helper if both dimensions are numeric.
    const numW = parseFloat(imgWidthPx);
    const numH = parseFloat(imgHeightPx);
    if (!isNaN(numW) && numW > 0 && !isNaN(numH) && numH > 0) {
      classes += ` imageCssAspectRatio:${(numW / numH).toFixed(4)}`;
    }

    const imageId = rand() + rand();
    classes += ` image-id-${imageId}`;
    outerSpan.setAttribute('data-image-id', imageId);
    outerSpan.className = classes;
    const frag = document.createDocumentFragment();
    frag.appendChild(document.createTextNode(ZWSP));
    frag.appendChild(outerSpan);
    frag.appendChild(document.createTextNode(ZWSP));
    img.parentNode.replaceChild(frag, img);
    modified = true;

  });

  /* ───────────── Hyperlinks ───────────── */
  const anchors = document.querySelectorAll('a[href]');
  anchors.forEach((a) => {
    if (a.closest('[class*="hyperlink-"]')) return;
    let href = (a.getAttribute('href') || '').trim();
    if (!href) return;
    if (!/^(https?:\/\/|mailto:|ftp:|file:|#|\/)/i.test(href)) href = `http://${href}`;
    const encodedHref = encodeURIComponent(href);
    const span = document.createElement('span');
    span.className = `hyperlink hyperlink-${encodedHref}`;
    span.innerHTML = a.innerHTML || href;
    const frag = document.createDocumentFragment();
    frag.appendChild(document.createTextNode(ZWSP));
    frag.appendChild(span);
    frag.appendChild(document.createTextNode(ZWSP));
    a.parentNode.replaceChild(frag, a);
    modified = true;
  });

  /* ───────────── Font color & size ───────────── */
  const parseColorToRgb = (str) => {
    if (!str) return null;
    const s = str.toLowerCase().trim();
    const named = {
      black:[0,0,0], white:[255,255,255], red:[255,0,0], green:[0,128,0],
      blue:[0,0,255], yellow:[255,255,0], orange:[255,165,0],
      purple:[128,0,128], gray:[128,128,128], grey:[128,128,128],
      lime:[0,255,0], cyan:[0,255,255], magenta:[255,0,255],
      maroon:[128,0,0], navy:[0,0,128],
    };
    if (named[s]) return named[s];
    const hex = s.match(/^#?([0-9a-f]{3}|[0-9a-f]{6})$/i);
    if (hex) {
      let h = hex[1];
      if (h.length===3) h = h[0]+h[0]+h[1]+h[1]+h[2]+h[2];
      return [parseInt(h.slice(0,2),16),parseInt(h.slice(2,4),16),parseInt(h.slice(4,6),16)];
    }
    const rgb = s.match(/rgb\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)/);
    if (rgb) return [parseInt(rgb[1]),parseInt(rgb[2]),parseInt(rgb[3])];
    return null;
  };

  const rgbToHexColor = (rgb) => {
    if (!rgb) return null;
    const parts = rgb.map((value) => Math.max(0, Math.min(255, Number(value) || 0)));
    return `#${parts.map((value) => value.toString(16).padStart(2, '0')).join('')}`;
  };

  // Check if a color is a known theme color that should be skipped.
  // These are colors from the Colibris/Etherpad theme that get computed by Chrome
  // when copying content, and should not be treated as user-applied formatting.
  const isThemeColor = (rgb) => {
    if (!rgb) return false;
    // Theme colors that Chrome may compute when copying Etherpad content:
    const themeColors = [
      [100, 210, 155],  // #64d29b - Colibris primary/heading color
      [16, 53, 114],    // #103572 - Colibris tweaked h1 color
      [72, 83, 101],    // #485365 - Colibris default text color (--text-color)
      [87, 98, 115],    // #576273 - Colibris dark color (--dark-color)
      [55, 66, 86],     // #374256 - Colibris super-dark color variant
    ];
    const TOLERANCE = 30; // Allow colors within this distance
    for (const tc of themeColors) {
      const d = Math.sqrt((rgb[0]-tc[0])**2 + (rgb[1]-tc[1])**2 + (rgb[2]-tc[2])**2);
      if (d <= TOLERANCE) return true;
    }
    return false;
  };

  const parsePx = (val)=>{
    if(!val) return null;
    const m=/([0-9.]+)(px|pt)?/i.exec(val);
    if(!m) return null;
    let num=parseFloat(m[1]);
    if(isNaN(num)) return null;
    if(m[2]&&m[2].toLowerCase()==='pt') num=Math.round(num*1.333);
    return Math.round(num);
  };

  // Heading font sizes in px (ep_headings2 uses em values that compute to these at 16px base):
  // h1: 2.5em ≈ 40px, h2: 1.8em ≈ 29px, h3: 1.5em ≈ 24px, h4: 1.2em ≈ 19px
  // Chrome computes and serializes these when copying headings, which then get mapped to:
  // h1→40, h2→26/28, h3→22/24, h4→18/20. We skip these "heading-like" sizes.
  const HEADING_FONT_SIZES = new Set([18, 19, 20, 22, 24, 26, 28, 29, 40]);

  const styledNodes = Array.from(document.querySelectorAll('[style*="color"], font[color], [style*="font-size"]'));
  styledNodes.forEach((el)=>{
    // Skip elements inside headings - their color/font-size comes from heading CSS,
    // not user-applied formatting. Chrome computes these styles when copying, which
    // causes spurious color:green/font-size:26 classes to appear on pasted headings.
    const insideHeading = el.closest && el.closest('h1, h2, h3, h4, h5, h6');
    if (insideHeading) return;

    const classes=(el.className||'').split(/\s+/).filter(Boolean);
    let changed=false;
    
    const colorAttr=el.getAttribute('color')||el.style.color;
    if(colorAttr){
      const rgb=parseColorToRgb(colorAttr);
      // Skip theme colors (like Colibris heading color #64d29b) - these are computed
      // by Chrome when copying and should not be treated as user-applied formatting
      if (isThemeColor(rgb)) {
        el.style.color = '';
        el.removeAttribute('color');
        // Don't add color class - continue to check font-size
      } else {
        const nativeColor=rgbToHexColor(rgb);
        if(nativeColor){
          const cls=`color:${nativeColor}`;
          if(!classes.includes(cls)){classes.push(cls);changed=true;}
        }
      }
    }
    // Skip font-size mapping for <sup>/<sub> to preserve normal baseline sizing
    const isSuperOrSub = el.tagName && (el.tagName.toUpperCase()==='SUP' || el.tagName.toUpperCase()==='SUB');
    const sizeStyle=isSuperOrSub ? '' : el.style.fontSize;
    if(sizeStyle){
      const px=parsePx(sizeStyle);
      if(px){
        // Skip heading-like font sizes - these are computed from heading CSS
        // by Chrome when copying, not user-applied formatting.
        // ep_headings2 sizes: h1=2.5em(~40px), h2=1.8em(~29px), h3=1.5em(~24px), h4=1.2em(~19px)
        if (HEADING_FONT_SIZES.has(px)) {
          el.style.fontSize = '';
          // Don't add font-size class, but continue processing
        } else {
          const palette=[8,9,10,11,12,14,16,18,20,22,24,26,28,30,35,40];
          let best=palette[0],bestDiff=Math.abs(px-best);
          for(const s of palette){ const d=Math.abs(px-s); if(d<bestDiff){best=s;bestDiff=d;} }
          if(best!==14){
            const cls=`font-size:${best}`;
            if(!classes.includes(cls)){classes.push(cls);changed=true;}
          }
        }
      }
    }
    if(changed){
      el.className=classes.join(' ');
      el.removeAttribute('color');
      el.style.color='';
      el.style.fontSize='';
      modified=true;
    }
  });

  /* ───────────── Strip heading-derived classes from existing content ─────────────
   * When copying from Etherpad, Chrome may preserve existing class-based styling
   * (color:green, font-size:26, etc.) that was derived from heading CSS in a previous
   * paste cycle. We need to strip these to prevent style accumulation.
   */
  const headingFontSizeClasses = new Set([
    'font-size:18', 'font-size:19', 'font-size:20', 'font-size:22', 
    'font-size:24', 'font-size:26', 'font-size:28', 'font-size:29', 'font-size:40'
  ]);
  
  // Strip heading-derived classes from spans inside headings
  document.querySelectorAll('h1 span, h2 span, h3 span, h4 span, h5 span, h6 span').forEach((span) => {
    const classes = (span.className || '').split(/\s+/).filter(Boolean);
    const filtered = classes.filter((c) => {
      // Remove heading-like font sizes
      if (headingFontSizeClasses.has(c)) return false;
      // Remove green color (Colibris heading color)
      if (c === 'color:green') return false;
      return true;
    });
    if (filtered.length !== classes.length) {
      span.className = filtered.join(' ');
      modified = true;
    }
  });
  
  // Also strip from Etherpad content (author-* class) that has heading-like styling
  // but lost its heading wrapper during copy
  document.querySelectorAll('[class*="author-"]').forEach((el) => {
    const classes = (el.className || '').split(/\s+/).filter(Boolean);
    const hasAuthorClass = classes.some(c => c.startsWith('author-'));
    if (!hasAuthorClass) return;
    
    // Check if element is inside a heading - if so, strip all heading-derived classes
    const insideHeading = el.closest && el.closest('h1, h2, h3, h4, h5, h6');
    
    const filtered = classes.filter((c) => {
      if (insideHeading) {
        // Remove heading-like font sizes
        if (headingFontSizeClasses.has(c)) return false;
        // Remove green color
        if (c === 'color:green') return false;
      }
      return true;
    });
    
    if (filtered.length !== classes.length) {
      el.className = filtered.join(' ');
      modified = true;
    }
  });

  /* ───────────── Table → tbljson conversion ───────────── */
  const tables = document.querySelectorAll('table');
  if (tables.length) {
    const tblIdBase = rand();
    
    // Group tables by data-tblid attribute (for Etherpad copy/paste where each row is a separate <table>)
    // Tables without data-tblid get grouped by their index
    const tableGroups = new Map(); // groupKey -> { tables: [] }
    tables.forEach((tableNode, tableIdx) => {
      const existingTblId = tableNode.getAttribute('data-tblid') || tableNode.getAttribute('data-tblId');
      const groupKey = existingTblId || `new-${tableIdx}`;
      if (!tableGroups.has(groupKey)) {
        tableGroups.set(groupKey, { tables: [] });
      }
      tableGroups.get(groupKey).tables.push(tableNode);
    });
    
    let groupIdx = 0;
    tableGroups.forEach((group) => {
      const { tables: groupTables } = group;
      
      // Sort by data-row if present to ensure correct row order
      groupTables.sort((a, b) => {
        const rowA = parseInt(a.getAttribute('data-row') || '0', 10);
        const rowB = parseInt(b.getAttribute('data-row') || '0', 10);
        return rowA - rowB;
      });

      const sourceLineWrappers = groupTables.map((table) => {
        const wrapper = table.parentElement;
        if (!table.classList.contains('dataTable') || !table.hasAttribute('data-row') ||
            !wrapper || !wrapper.matches('div.ace-line')) return null;
        return wrapper;
      });
      const replaceWholeEtherpadLines = sourceLineWrappers.every(Boolean) &&
        new Set(sourceLineWrappers).size === groupTables.length;
      
      // Collect all rows from all tables in this group
      const allRows = [];
      groupTables.forEach((tn) => {
        const trs = tn.querySelectorAll('tr');
        trs.forEach((tr) => allRows.push({ row: tr, tableNode: tn }));
      });
      
      if (!allRows.length) {
        groupIdx++;
        return;
      }
      
      const tableNode = groupTables[0]; // Use first table for replacement anchor
      const rows = allRows.map((r) => r.row);
      if (!rows.length) {
        groupIdx++;
        return;
      }

      // helper to get logical column count taking colspan into account
      const getLogicalCols = (tr) => Array.from(tr.querySelectorAll('td, th')).reduce((cnt, c) => {
        const span = parseInt(c.getAttribute('colspan') || '1', 10);
        return cnt + (isNaN(span) || span < 1 ? 1 : span);
      }, 0);

      const numCols = Array.from(rows).reduce((max, tr) => {
        const cols = getLogicalCols(tr);
        return cols > max ? cols : max;
      }, 0);
      if (!numCols) {
        groupIdx++;
        return;
      }

      const pendingRowspan = Array(numCols).fill(0);
      const newLines = [];

      rows.forEach((rowNode, rowIdx) => {
        const rawCells = Array.from(rowNode.querySelectorAll('td, th'));
        let rawPtr = 0;
        const cellHTMLs = [];

        for (let col = 0; col < numCols; col++) {
          if (pendingRowspan[col] > 0) {
            pendingRowspan[col]--;
            cellHTMLs.push('<span>&nbsp;</span>');
            continue;
          }

          const cell = rawCells[rawPtr++];
          if (!cell) {
            cellHTMLs.push('<span>&nbsp;</span>');
            continue;
          }

          let colspan = parseInt(cell.getAttribute('colspan') || '1', 10);
          let rowspan = parseInt(cell.getAttribute('rowspan') || '1', 10);
          if (isNaN(colspan) || colspan < 1) colspan = 1;
          if (isNaN(rowspan) || rowspan < 1) rowspan = 1;

          let html = cell.innerHTML.replace(/\r?\n/g, replaceWholeEtherpadLines ? '' : ' ');
          if (!replaceWholeEtherpadLines) {
            html = html.trim();
            const tmp = document.createElement('div');
            tmp.innerHTML = html;
            const heading = tmp.querySelector('h1, h2, h3, h4, h5, h6');
            if (heading) {
              const cls = (heading.className || '').split(/\s+/).filter(Boolean);
              if (!cls.includes('bold')) cls.push('bold');
              const span = document.createElement('span');
              span.className = cls.join(' ');
              span.innerHTML = heading.innerHTML.replace(/\r?\n/g, ' ').trim();
              heading.parentNode.replaceChild(span, heading);
            }

            const flatten = (div) => {
              const parts = [];
              div.childNodes.forEach((n) => {
                if (n.nodeType === 3) {
                  const t = n.textContent.replace(/\r?\n/g, ' ').trim(); if (t) parts.push(t);
                } else if (n.tagName && n.tagName.toLowerCase() === 'p') {
                  const inner = n.innerHTML.replace(/\r?\n/g, ' ').trim(); if (inner) parts.push(inner);
                } else if (n.outerHTML) { parts.push(n.outerHTML.replace(/\r?\n/g, ' ').trim()); }
              });
              return parts.join(' ').trim();
            };

            html = flatten(tmp);
            if (/^<br\/?>(\s*)?$/i.test(html)) html = '';
            if (html) {
              html = html.replace(/(<br\s*\/?>\s*)+$/gi, '')
                .replace(/<br\s*\/?>/gi, ' ').trim();
            }
          }
          
          // CRITICAL: Strip any existing tbljson-* and tblCell-* classes from nested content.
          // This prevents double-wrapping when copying a table from Etherpad and pasting it back.
          // Without this fix, old tbljson spans get nested inside new ones, causing:
          // - Multiple tblIds per row (each cell gets different tblId during regeneration)
          // - Segment/column mismatches during rendering
          if (html) {
            const stripDiv = document.createElement('div');
            stripDiv.innerHTML = html;
            const tbljsonSpans = stripDiv.querySelectorAll('[class*="tbljson-"], [class*="tblCell-"]');
            tbljsonSpans.forEach((sp) => {
              // Remove tbljson-* and tblCell-* classes but keep other classes
              const newClasses = (sp.className || '').split(/\s+/).filter((c) => {
                return c && !c.startsWith('tbljson-') && !c.startsWith('tblCell-');
              });
              if (newClasses.length > 0) {
                sp.className = newClasses.join(' ');
              } else {
                // No classes left - unwrap the span, keeping its content
                const parent = sp.parentNode;
                while (sp.firstChild) {
                  parent.insertBefore(sp.firstChild, sp);
                }
                parent.removeChild(sp);
              }
            });
            // Also remove delimiter characters and UI elements that might be in the cell content
            stripDiv.querySelectorAll('.ep-data_tables-delim, .ep-data_tables-caret-anchor, .ep-data_tables-resize-handle').forEach((d) => d.remove());
            html = stripDiv.innerHTML.replace(/\u241F/g, '').trim();
          }

          let visiblyEmpty = false;
          if (!html) {
            visiblyEmpty = true;
          } else {
            const probeDiv = document.createElement('div');
            probeDiv.innerHTML = html;
            const txt = (probeDiv.textContent || '').replace(/\u00A0/g, '').trim();
            visiblyEmpty = txt === '';
          }

          if (visiblyEmpty) html = '<span>&nbsp;</span>';

          cellHTMLs.push(html);

          if (rowspan > 1) pendingRowspan[col] = rowspan - 1;
          for (let extra = 1; extra < colspan && col + extra < numCols; extra++) {
            cellHTMLs.push('<span>&nbsp;</span>');
            if (rowspan > 1) pendingRowspan[col + extra] = rowspan - 1;
          }
          col += colspan - 1;
        }

        const meta = {tblId: `${tblIdBase}-${groupIdx}`, row: rowIdx, cols: numCols};
        const encodedMeta = enc(JSON.stringify(meta));
        const lineDiv = document.createElement('div');
        
        cellHTMLs.forEach((cellHTML, cellIdx) => {
          const container = document.createElement('div');
          container.innerHTML = cellHTML;
          const contentNodes = Array.from(container.childNodes);
          if (!contentNodes.length) {
            contentNodes.push(document.createTextNode('\u00A0'));
          }

          contentNodes.forEach((contentNode) => {
            let span = contentNode.nodeType === 1 &&
              contentNode.tagName.toLowerCase() === 'span' ? contentNode : null;
            if (!span) {
              span = document.createElement('span');
              span.appendChild(contentNode);
            }
            const classes = (span.className || '').split(/\s+/).filter(Boolean)
              .filter((cls) => !cls.startsWith('tbljson-') && !cls.startsWith('tblCell-'));
            classes.unshift(`tbljson-${encodedMeta}`, `tblCell-${cellIdx}`);
            span.className = classes.join(' ');
            lineDiv.appendChild(span);
          });

          if (cellIdx < cellHTMLs.length - 1) {
            lineDiv.appendChild(document.createTextNode(DELIMITER));
          }
        });
        
        // Add the final, empty span that ep_tables5 expects to exist at the end
        // of the line. This span will hold line-level attributes and eventually the caret anchor.
        const finalSpan = document.createElement('span');
        finalSpan.className = `tbljson-${encodedMeta}`;
        lineDiv.appendChild(finalSpan);

        newLines.push(lineDiv);
      });

      if (newLines.length) {
        const frag = document.createDocumentFragment();
        newLines.forEach(d=>frag.appendChild(d));
        const replacementAnchor = replaceWholeEtherpadLines ? sourceLineWrappers[0] : tableNode;
        replacementAnchor.parentNode.replaceChild(frag, replacementAnchor);
        // Remove any additional tables in this group (they're now combined into one)
        for (let i = 1; i < groupTables.length; i++) {
          const extraNode = replaceWholeEtherpadLines ? sourceLineWrappers[i] : groupTables[i];
          if (extraNode.parentNode) {
            extraNode.parentNode.removeChild(extraNode);
          }
        }
        modified = true;
      }
      groupIdx++;
    });
  }

  /* ───────────── Superscript / Subscript (vertical-align) ───────────── */
  const vaElements = Array.from(document.querySelectorAll('[style*="vertical-align" ]'));
  vaElements.forEach((el) => {
    const vAlign = (el.style && el.style.verticalAlign || '').toLowerCase();
    if (vAlign !== 'super' && vAlign !== 'sub') return;

    const tagNameTarget = vAlign === 'super' ? 'sup' : 'sub';
    const newTag = document.createElement(tagNameTarget);

    // Preserve existing classes (excluding sup/sub to avoid duplication later)
    newTag.className = (el.className || '').replace(/\b(sup|sub)\b/g, '').trim();
    newTag.innerHTML = el.innerHTML;

    el.parentNode.replaceChild(newTag, el);
    modified = true;
  });

  return modified;
}

module.exports = {customizeDocument, uploadImageToS3Browser, isOwnHostedImage, DELIMITER, ZWSP, fetchWithCorsProxy}; 
