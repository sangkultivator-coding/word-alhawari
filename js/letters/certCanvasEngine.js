/**
 * certCanvasEngine.js — Professional Document-Space Canvas Engine for CertiPro
 * Pure, zoom-independent object model, 13 shapes, vector Bezier paths, non-destructive image crop,
 * 8-point resize + rotation handles, marquee selection, group/ungroup, lock/hide, layer z-order,
 * alignment/distribution, smart guides & snapping, and transaction-based undo/redo history.
 */

export const CANVAS_SHAPE_TYPES = Object.freeze([
  { id: 'rect', label: 'Persegi Panjang', icon: 'square', wPx: 280, hPx: 140, borderRadius: 0 },
  { id: 'rounded-rect', label: 'Persegi Membulat', icon: 'roundedSquare', wPx: 300, hPx: 120, borderRadius: 24 },
  { id: 'circle', label: 'Lingkaran', icon: 'circle', wPx: 160, hPx: 160, borderRadius: 0 },
  { id: 'ellipse', label: 'Elips / Oval', icon: 'ellipse', wPx: 260, hPx: 140, borderRadius: 0 },
  { id: 'triangle', label: 'Segitiga', icon: 'triangle', wPx: 180, hPx: 160, borderRadius: 0 },
  { id: 'star', label: 'Bintang', icon: 'star', wPx: 170, hPx: 170, borderRadius: 0 },
  { id: 'polygon', label: 'Segi Lima (Polygon)', icon: 'pentagon', wPx: 170, hPx: 170, borderRadius: 0 },
  { id: 'hexagon', label: 'Segi Enam (Hexagon)', icon: 'hexagon', wPx: 180, hPx: 160, borderRadius: 0 },
  { id: 'line', label: 'Garis Pembatas', icon: 'minus', wPx: 420, hPx: 6, borderRadius: 0 },
  { id: 'arrow', label: 'Panah', icon: 'arrowLine', wPx: 300, hPx: 48, borderRadius: 0 },
  { id: 'custom-shape', label: 'Berlian / Badge', icon: 'diamond', wPx: 170, hPx: 170, borderRadius: 0 }
]);

export const IMAGE_MASK_SHAPES = Object.freeze([
  { id: 'none', label: 'Tanpa Masking' },
  { id: 'rounded', label: 'Sudut Membulat' },
  { id: 'circle', label: 'Lingkaran / Oval' },
  { id: 'diamond', label: 'Berlian' },
  { id: 'hexagon', label: 'Segi Enam' },
  { id: 'star', label: 'Bintang' }
]);

export function getDocDimensions(config = {}) {
  const size = String(config?.paperSize || 'a4').toLowerCase();
  const orientation = String(config?.orientation || 'landscape').toLowerCase() === 'portrait' ? 'portrait' : 'landscape';
  const base = size === 'f4'
    ? { W: 1949, H: 1270, mmW: 330, mmH: 215 }
    : (size === 'a5'
      ? { W: 1240, H: 874, mmW: 210, mmH: 148 }
      : { W: 1754, H: 1240, mmW: 297, mmH: 210 });
  if (orientation === 'portrait') {
    return { W: base.H, H: base.W, mmW: base.mmH, mmH: base.mmW, orientation, paperSize: size };
  }
  return { W: base.W, H: base.H, mmW: base.mmW, mmH: base.mmH, orientation, paperSize: size };
}

export function createShapeObject(kind = 'rect', overrides = {}) {
  const meta = CANVAS_SHAPE_TYPES.find(s => s.id === kind) || CANVAS_SHAPE_TYPES[0];
  return {
    id: `shape_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    kind: meta.id,
    label: meta.label,
    xPct: 50,
    yPct: 50,
    wPx: meta.wPx,
    hPx: meta.hPx,
    color: '#d97706', // strokeColor alias for backward compat
    strokeColor: '#d97706',
    strokeWidth: meta.id === 'line' || meta.id === 'arrow' ? 5 : 3,
    strokeStyle: 'solid', // 'solid' | 'dashed' | 'dotted'
    fillColor: meta.id === 'line' || meta.id === 'arrow' ? 'transparent' : '#fef3c7',
    gradientEnabled: false,
    gradientColor2: '#f59e0b',
    gradientAngle: 135,
    borderRadius: meta.borderRadius || 0,
    opacity: 1,
    shadowBlur: 0,
    shadowColor: 'rgba(15, 23, 42, 0.25)',
    rotationDeg: 0,
    flipX: false,
    flipY: false,
    locked: false,
    visible: true,
    groupId: '',
    ...overrides
  };
}

export function createVectorPathObject(points = [], overrides = {}) {
  const pts = (Array.isArray(points) ? points : []).map(p => ({
    x: Number(p.x) || 0,
    y: Number(p.y) || 0,
    type: p.type === 'smooth' ? 'smooth' : 'corner',
    cpIn: p.cpIn ? { x: Number(p.cpIn.x) || 0, y: Number(p.cpIn.y) || 0 } : null,
    cpOut: p.cpOut ? { x: Number(p.cpOut.x) || 0, y: Number(p.cpOut.y) || 0 } : null
  }));
  return {
    id: `path_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    isVectorPath: true,
    label: overrides.isFreehand ? 'Coretan Bebas' : 'Path Vektor',
    points: pts,
    closed: Boolean(overrides.closed),
    strokeColor: '#1e3a8a',
    strokeWidth: 4,
    strokeStyle: 'solid',
    fillColor: 'transparent',
    opacity: 1,
    shadowBlur: 0,
    shadowColor: 'rgba(15, 23, 42, 0.25)',
    rotationDeg: 0,
    flipX: false,
    flipY: false,
    locked: false,
    visible: true,
    groupId: '',
    isFreehand: Boolean(overrides.isFreehand),
    ...overrides,
    points: pts
  };
}

export function normalizeImageObject(imgObj = {}) {
  return {
    lockAspect: true,
    fitMode: 'contain', // 'contain' | 'cover' | 'fill'
    borderWidth: 0,
    borderColor: '#d97706',
    borderRadius: 0,
    shadowBlur: 0,
    shadowColor: 'rgba(15, 23, 42, 0.28)',
    maskShape: 'none',
    rotationDeg: 0,
    flipX: false,
    flipY: false,
    opacity: 1,
    locked: false,
    visible: true,
    groupId: '',
    crop: null, // { x:0..1, y:0..1, w:0..1, h:0..1, zoom:1, offsetX:0, offsetY:0 }
    ...imgObj
  };
}

// =========================================================================
// OBJECT REGISTRY & LAYER ORDERING
// =========================================================================
export function getAllObjectMap(config = {}) {
  const map = new Map();
  if (config.elements && typeof config.elements === 'object') {
    for (const [k, v] of Object.entries(config.elements)) {
      if (v && typeof v === 'object') map.set(v.id || k, v);
    }
  }
  for (const arr of [config.customShapes, config.customImages, config.customPaths, config.customTexts]) {
    if (Array.isArray(arr)) {
      for (const item of arr) {
        if (item?.id) map.set(item.id, item);
      }
    }
  }
  return map;
}

export function getObjectRef(config, id) {
  if (!config || !id) return null;
  if (config.elements?.[id]) return config.elements[id];
  for (const arr of [config.customShapes, config.customImages, config.customPaths, config.customTexts]) {
    if (Array.isArray(arr)) {
      const hit = arr.find(it => it?.id === id);
      if (hit) return hit;
    }
  }
  return null;
}

export function ensureLayerOrder(config) {
  const allMap = getAllObjectMap(config);
  const existing = Array.isArray(config.layerOrder) ? config.layerOrder.filter(id => allMap.has(id)) : [];
  const seen = new Set(existing);
  const defaults = [
    'logoLeft', 'logoRight', 'headerFoundation', 'headerSchool', 'headerAddress',
    'title', 'nomor', 'subtitle', 'recipientName', 'preRole', 'roleBadge', 'bodyText',
    'sigDate', 'sigTitle', 'sigImage', 'sigName', 'sigNip', 'qrBlock'
  ];
  for (const id of defaults) {
    if (allMap.has(id) && !seen.has(id)) { existing.push(id); seen.add(id); }
  }
  for (const id of allMap.keys()) {
    if (!seen.has(id)) { existing.push(id); seen.add(id); }
  }
  config.layerOrder = existing;
  return existing;
}

export function reorderLayers(config, ids = [], action = 'forward') {
  const order = ensureLayerOrder(config);
  const targetSet = new Set(ids.filter(id => order.includes(id)));
  if (targetSet.size === 0) return order;

  if (action === 'front') {
    const rest = order.filter(id => !targetSet.has(id));
    const moved = order.filter(id => targetSet.has(id));
    config.layerOrder = [...rest, ...moved];
  } else if (action === 'back') {
    const rest = order.filter(id => !targetSet.has(id));
    const moved = order.filter(id => targetSet.has(id));
    config.layerOrder = [...moved, ...rest];
  } else if (action === 'forward') {
    const next = [...order];
    for (let i = next.length - 2; i >= 0; i -= 1) {
      if (targetSet.has(next[i]) && !targetSet.has(next[i + 1])) {
        [next[i], next[i + 1]] = [next[i + 1], next[i]];
      }
    }
    config.layerOrder = next;
  } else if (action === 'backward') {
    const next = [...order];
    for (let i = 1; i < next.length; i += 1) {
      if (targetSet.has(next[i]) && !targetSet.has(next[i - 1])) {
        [next[i], next[i - 1]] = [next[i - 1], next[i]];
      }
    }
    config.layerOrder = next;
  }
  return config.layerOrder;
}

/**
 * Mengembalikan daftar layer berurutan dari PALING DEPAN (atas) ke PALING BELAKANG (bawah)
 * untuk ditampilkan pada Panel Layer visual ala Canva/Figma.
 */
export function getVisualLayerList(config = {}) {
  const order = ensureLayerOrder(config);
  const allMap = getAllObjectMap(config);
  const customTextIds = new Set((config.customTexts || []).map(x => x.id));
  const customShapeIds = new Set((config.customShapes || []).map(x => x.id));
  const customImageIds = new Set((config.customImages || []).map(x => x.id));
  const customPathIds = new Set((config.customPaths || []).map(x => x.id));

  const classifyKind = (id, ref) => {
    if (customImageIds.has(id) || ref?.type === 'image') return 'image';
    if (customShapeIds.has(id) || ref?.type === 'shape') return 'shape';
    if (customPathIds.has(id) || ref?.type === 'path') return 'path';
    if (id === 'logoLeft' || id === 'logoRight') return 'logo';
    if (id === 'sigImage') return 'signature';
    if (id === 'qrBlock') return 'qr';
    if (customTextIds.has(id)) return 'text';
    return 'text';
  };

  const out = [];
  for (let i = order.length - 1; i >= 0; i -= 1) {
    const id = order[i];
    const ref = allMap.get(id);
    if (!ref) continue;
    const isCustom = customTextIds.has(id) || customShapeIds.has(id) || customImageIds.has(id) || customPathIds.has(id);
    const kind = classifyKind(id, ref);
    const visible = id === 'qrBlock'
      ? (config.showQr === true && ref.visible !== false)
      : (ref.visible !== false);
    out.push({
      id,
      label: String(ref.label || ref.text || id).trim().slice(0, 42),
      kind,
      visible,
      locked: Boolean(ref.locked),
      groupId: ref.groupId || '',
      isCustom,
      zIndex: i
    });
  }
  return out;
}

/**
 * Memindahkan satu layer (`sourceId`) ke posisi layer target (`targetId`) berdasarkan urutan visual (atas = depan).
 */
export function moveLayerInVisualOrder(config, sourceId, targetId) {
  const order = ensureLayerOrder(config);
  if (!sourceId || !targetId || sourceId === targetId) return order;
  const visual = [...order].reverse();
  const fromIdx = visual.indexOf(sourceId);
  const toIdx = visual.indexOf(targetId);
  if (fromIdx < 0 || toIdx < 0) return order;
  const [moved] = visual.splice(fromIdx, 1);
  visual.splice(toIdx, 0, moved);
  config.layerOrder = visual.reverse();
  return config.layerOrder;
}

// =========================================================================
// GROUPING, LOCK, HIDE, RENAME, RESET TRANSFORM
// =========================================================================
export function expandSelectionWithGroups(config, ids = []) {
  const out = new Set();
  const allMap = getAllObjectMap(config);
  for (const id of ids) {
    const ref = allMap.get(id);
    if (!ref || ref.visible === false) continue;
    out.add(id);
    if (ref.groupId) {
      for (const [otherId, otherRef] of allMap.entries()) {
        if (otherRef?.groupId === ref.groupId && otherRef.visible !== false) {
          out.add(otherId);
        }
      }
    }
  }
  return [...out];
}

export function groupObjects(config, ids = []) {
  const valid = ids.map(id => getObjectRef(config, id)).filter(el => el && !el.locked);
  if (valid.length < 2) return '';
  const gid = `grp_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`;
  for (const el of valid) el.groupId = gid;
  return gid;
}

export function ungroupObjects(config, ids = []) {
  const expanded = expandSelectionWithGroups(config, ids);
  let count = 0;
  for (const id of expanded) {
    const el = getObjectRef(config, id);
    if (el && el.groupId) {
      el.groupId = '';
      count += 1;
    }
  }
  return count;
}

export function setObjectsLocked(config, ids = [], locked = true) {
  let count = 0;
  for (const id of ids) {
    const el = getObjectRef(config, id);
    if (el) { el.locked = Boolean(locked); count += 1; }
  }
  return count;
}

export function setObjectsVisible(config, ids = [], visible = true) {
  let count = 0;
  for (const id of ids) {
    const el = getObjectRef(config, id);
    if (el && !el.locked) { el.visible = Boolean(visible); count += 1; }
  }
  return count;
}

export function renameCanvasObject(config, id, nextName) {
  const el = getObjectRef(config, id);
  if (!el) return false;
  const clean = String(nextName || '').trim().slice(0, 60);
  if (!clean) return false;
  el.label = clean;
  return true;
}

export function resetObjectsTransform(config, ids = []) {
  let count = 0;
  for (const id of ids) {
    const el = getObjectRef(config, id);
    if (!el || el.locked) continue;
    el.rotationDeg = 0;
    el.flipX = false;
    el.flipY = false;
    el.opacity = 1;
    if (el.src) {
      el.crop = null;
      el.wPx = undefined;
      el.hPx = undefined;
    }
    count += 1;
  }
  return count;
}

// =========================================================================
// CLIPBOARD: COPY, CUT, PASTE, DUPLICATE, DELETE
// =========================================================================
export function serializeClipboardObjects(config, ids = [], configTextLookup = {}) {
  const entries = [];
  for (const id of ids) {
    const el = getObjectRef(config, id);
    if (!el) continue;
    const clone = JSON.parse(JSON.stringify(el));
    let bucket = 'text';
    if (el.isVectorPath || String(id).startsWith('path_')) bucket = 'path';
    else if (el.kind && String(id).startsWith('shape_')) bucket = 'shape';
    else if (el.src || String(id).startsWith('img_')) bucket = 'image';
    else if (el.isCustomText || String(id).startsWith('custom_')) bucket = 'text';
    else {
      // Built-in text/element cloned as customText so paste creates a true independent duplicate
      const txtKey = configTextLookup[id];
      const txtVal = txtKey ? String(config[txtKey] || '') : '';
      if (!txtVal) continue;
      clone.text = txtVal;
      clone.isCustomText = true;
      bucket = 'text';
    }
    entries.push({ bucket, data: clone });
  }
  return entries;
}

export function pasteClipboardObjects(config, clipboardEntries = [], offsetPct = 2.2) {
  if (!Array.isArray(clipboardEntries) || clipboardEntries.length === 0) return [];
  const { W, H } = getDocDimensions(config);
  const newIds = [];
  const groupRemap = new Map();

  for (const item of clipboardEntries) {
    const clone = JSON.parse(JSON.stringify(item.data));
    clone.locked = false;
    clone.visible = true;
    if (clone.groupId) {
      if (!groupRemap.has(clone.groupId)) {
        groupRemap.set(clone.groupId, `grp_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`);
      }
      clone.groupId = groupRemap.get(clone.groupId);
    }

    const suffix = `${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    if (item.bucket === 'shape') {
      clone.id = `shape_${suffix}`;
      clone.xPct = Math.min(96, (Number(clone.xPct) || 50) + offsetPct);
      clone.yPct = Math.min(96, (Number(clone.yPct) || 50) + offsetPct);
      config.customShapes = [...(config.customShapes || []), clone];
    } else if (item.bucket === 'image') {
      clone.id = `img_${suffix}`;
      clone.xPct = Math.min(96, (Number(clone.xPct) || 50) + offsetPct);
      clone.yPct = Math.min(96, (Number(clone.yPct) || 50) + offsetPct);
      config.customImages = [...(config.customImages || []), clone];
    } else if (item.bucket === 'path') {
      clone.id = `path_${suffix}`;
      const dx = (offsetPct / 100) * W;
      const dy = (offsetPct / 100) * H;
      clone.points = (clone.points || []).map(pt => ({
        ...pt,
        x: pt.x + dx,
        y: pt.y + dy,
        cpIn: pt.cpIn ? { x: pt.cpIn.x + dx, y: pt.cpIn.y + dy } : null,
        cpOut: pt.cpOut ? { x: pt.cpOut.x + dx, y: pt.cpOut.y + dy } : null
      }));
      config.customPaths = [...(config.customPaths || []), clone];
    } else {
      clone.id = `custom_${suffix}`;
      clone.isCustomText = true;
      clone.xPct = Math.min(96, (Number(clone.xPct) || 50) + offsetPct);
      clone.yPct = Math.min(96, (Number(clone.yPct) || 50) + offsetPct);
      config.customTexts = [...(config.customTexts || []), clone];
    }
    newIds.push(clone.id);
  }
  ensureLayerOrder(config);
  return newIds;
}

export function deleteCanvasObjects(config, ids = []) {
  const deleted = [];
  for (const id of ids) {
    const ref = getObjectRef(config, id);
    if (!ref || ref.locked) continue;
    if (String(id).startsWith('custom_')) {
      config.customTexts = (config.customTexts || []).filter(c => c.id !== id);
    } else if (String(id).startsWith('shape_')) {
      config.customShapes = (config.customShapes || []).filter(s => s.id !== id);
    } else if (String(id).startsWith('img_')) {
      config.customImages = (config.customImages || []).filter(im => im.id !== id);
    } else if (String(id).startsWith('path_')) {
      config.customPaths = (config.customPaths || []).filter(p => p.id !== id);
    } else {
      ref.visible = false;
    }
    deleted.push(id);
  }
  ensureLayerOrder(config);
  return deleted;
}

// =========================================================================
// VECTOR PATH GEOMETRY & EDITING OPERATIONS
// =========================================================================
export function getVectorPathBounds(pathObj) {
  const pts = Array.isArray(pathObj?.points) ? pathObj.points : [];
  if (pts.length === 0) return { x: 0, y: 0, w: 0, h: 0, cx: 0, cy: 0 };
  let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
  for (const p of pts) {
    minX = Math.min(minX, p.x); minY = Math.min(minY, p.y);
    maxX = Math.max(maxX, p.x); maxY = Math.max(maxY, p.y);
    if (p.cpIn) { minX = Math.min(minX, p.cpIn.x); minY = Math.min(minY, p.cpIn.y); maxX = Math.max(maxX, p.cpIn.x); maxY = Math.max(maxY, p.cpIn.y); }
    if (p.cpOut) { minX = Math.min(minX, p.cpOut.x); minY = Math.min(minY, p.cpOut.y); maxX = Math.max(maxX, p.cpOut.x); maxY = Math.max(maxY, p.cpOut.y); }
  }
  const pad = Math.max(10, (Number(pathObj.strokeWidth) || 4) + 6);
  const w = Math.max(24, maxX - minX + pad * 2);
  const h = Math.max(24, maxY - minY + pad * 2);
  return { x: minX - pad, y: minY - pad, w, h, cx: (minX + maxX) / 2, cy: (minY + maxY) / 2 };
}

export function translateVectorPath(pathObj, dx, dy) {
  if (!pathObj || !Array.isArray(pathObj.points)) return;
  for (const pt of pathObj.points) {
    pt.x += dx;
    pt.y += dy;
    if (pt.cpIn) { pt.cpIn.x += dx; pt.cpIn.y += dy; }
    if (pt.cpOut) { pt.cpOut.x += dx; pt.cpOut.y += dy; }
  }
}

export function scaleVectorPath(pathObj, scaleX, scaleY, originX, originY) {
  if (!pathObj || !Array.isArray(pathObj.points)) return;
  for (const pt of pathObj.points) {
    pt.x = originX + (pt.x - originX) * scaleX;
    pt.y = originY + (pt.y - originY) * scaleY;
    if (pt.cpIn) {
      pt.cpIn.x = originX + (pt.cpIn.x - originX) * scaleX;
      pt.cpIn.y = originY + (pt.cpIn.y - originY) * scaleY;
    }
    if (pt.cpOut) {
      pt.cpOut.x = originX + (pt.cpOut.x - originX) * scaleX;
      pt.cpOut.y = originY + (pt.cpOut.y - originY) * scaleY;
    }
  }
}

export function convertVectorPointType(pathObj, pointIndex, forceType = '') {
  const pts = pathObj?.points;
  if (!Array.isArray(pts) || pointIndex < 0 || pointIndex >= pts.length) return false;
  const pt = pts[pointIndex];
  const nextType = forceType || (pt.type === 'smooth' ? 'corner' : 'smooth');
  pt.type = nextType;
  if (nextType === 'corner') {
    pt.cpIn = null;
    pt.cpOut = null;
  } else {
    const prev = pts[(pointIndex - 1 + pts.length) % pts.length] || pt;
    const next = pts[(pointIndex + 1) % pts.length] || pt;
    const vx = (next.x - prev.x) * 0.22;
    const vy = (next.y - prev.y) * 0.22;
    const fallback = (Math.hypot(vx, vy) < 12) ? { x: 42, y: 0 } : { x: vx, y: vy };
    pt.cpIn = { x: pt.x - fallback.x, y: pt.y - fallback.y };
    pt.cpOut = { x: pt.x + fallback.x, y: pt.y + fallback.y };
  }
  return true;
}

export function addVectorAnchorPoint(pathObj, insertIndex, x, y) {
  if (!pathObj || !Array.isArray(pathObj.points)) return -1;
  const idx = Math.max(0, Math.min(pathObj.points.length, Number(insertIndex)));
  pathObj.points.splice(idx, 0, { x, y, type: 'corner', cpIn: null, cpOut: null });
  return idx;
}

export function deleteVectorAnchorPoint(pathObj, pointIndex) {
  if (!pathObj || !Array.isArray(pathObj.points) || pathObj.points.length <= 2) return false;
  if (pointIndex < 0 || pointIndex >= pathObj.points.length) return false;
  pathObj.points.splice(pointIndex, 1);
  return true;
}

export function moveVectorAnchorPoint(pathObj, pointIndex, nx, ny) {
  const pt = pathObj?.points?.[pointIndex];
  if (!pt) return false;
  const dx = nx - pt.x;
  const dy = ny - pt.y;
  pt.x = nx;
  pt.y = ny;
  if (pt.cpIn) { pt.cpIn.x += dx; pt.cpIn.y += dy; }
  if (pt.cpOut) { pt.cpOut.x += dx; pt.cpOut.y += dy; }
  return true;
}

export function moveVectorBezierHandle(pathObj, pointIndex, handleKind, hx, hy) {
  const pt = pathObj?.points?.[pointIndex];
  if (!pt) return false;
  if (handleKind === 'cpIn') {
    pt.cpIn = { x: hx, y: hy };
    if (pt.type === 'smooth') {
      pt.cpOut = { x: pt.x - (hx - pt.x), y: pt.y - (hy - pt.y) };
    }
  } else if (handleKind === 'cpOut') {
    pt.cpOut = { x: hx, y: hy };
    if (pt.type === 'smooth') {
      pt.cpIn = { x: pt.x - (hx - pt.x), y: pt.y - (hy - pt.y) };
    }
  }
  return true;
}

export function joinVectorPaths(config, idA, idB) {
  const list = Array.isArray(config.customPaths) ? config.customPaths : [];
  const pA = list.find(p => p.id === idA);
  const pB = list.find(p => p.id === idB);
  if (!pA || !pB || pA.id === pB.id || pA.locked || pB.locked) return null;
  pA.points = [...pA.points, ...pB.points.map(pt => JSON.parse(JSON.stringify(pt)))];
  pA.closed = false;
  config.customPaths = list.filter(p => p.id !== idB);
  ensureLayerOrder(config);
  return pA.id;
}

export function splitVectorPath(config, pathId, splitIndex) {
  const list = Array.isArray(config.customPaths) ? config.customPaths : [];
  const p = list.find(it => it.id === pathId);
  if (!p || p.locked || !Array.isArray(p.points) || p.points.length < 4) return null;
  const idx = Math.max(1, Math.min(p.points.length - 2, Number(splitIndex) || Math.floor(p.points.length / 2)));
  const firstPts = p.points.slice(0, idx + 1);
  const secondPts = p.points.slice(idx).map(pt => JSON.parse(JSON.stringify(pt)));
  p.points = firstPts;
  p.closed = false;
  const created = createVectorPathObject(secondPts, {
    label: `${p.label || 'Path'} (Bagian 2)`,
    strokeColor: p.strokeColor,
    strokeWidth: p.strokeWidth,
    strokeStyle: p.strokeStyle,
    fillColor: p.fillColor,
    opacity: p.opacity,
    closed: false
  });
  config.customPaths = [...list, created];
  ensureLayerOrder(config);
  return created.id;
}

export function simplifyFreehandPoints(rawPts = [], minDist = 18) {
  if (!Array.isArray(rawPts) || rawPts.length < 2) return [];
  const kept = [rawPts[0]];
  for (let i = 1; i < rawPts.length - 1; i += 1) {
    const prev = kept[kept.length - 1];
    if (Math.hypot(rawPts[i].x - prev.x, rawPts[i].y - prev.y) >= minDist) {
      kept.push(rawPts[i]);
    }
  }
  kept.push(rawPts[rawPts.length - 1]);
  return kept.map((p, idx) => {
    const prev = kept[Math.max(0, idx - 1)];
    const next = kept[Math.min(kept.length - 1, idx + 1)];
    const vx = (next.x - prev.x) * 0.2;
    const vy = (next.y - prev.y) * 0.2;
    return {
      x: Math.round(p.x),
      y: Math.round(p.y),
      type: idx === 0 || idx === kept.length - 1 ? 'corner' : 'smooth',
      cpIn: idx === 0 ? null : { x: Math.round(p.x - vx), y: Math.round(p.y - vy) },
      cpOut: idx === kept.length - 1 ? null : { x: Math.round(p.x + vx), y: Math.round(p.y + vy) }
    };
  });
}

// =========================================================================
// 8-POINT RESIZE HANDLES + ROTATION HANDLE + MARQUEE INTERSECTION
// =========================================================================
export function getCombinedBounds(boxes = []) {
  if (!Array.isArray(boxes) || boxes.length === 0) return null;
  const minX = Math.min(...boxes.map(b => b.x));
  const minY = Math.min(...boxes.map(b => b.y));
  const maxX = Math.max(...boxes.map(b => b.x + b.w));
  const maxY = Math.max(...boxes.map(b => b.y + b.h));
  return { x: minX, y: minY, w: maxX - minX, h: maxY - minY, cx: (minX + maxX) / 2, cy: (minY + maxY) / 2 };
}

export function getSelectionHandles(box) {
  if (!box) return [];
  const mx = box.x + box.w / 2;
  const my = box.y + box.h / 2;
  return [
    { name: 'nw', x: box.x, y: box.y, cursor: 'nwse-resize' },
    { name: 'n', x: mx, y: box.y, cursor: 'ns-resize' },
    { name: 'ne', x: box.x + box.w, y: box.y, cursor: 'nesw-resize' },
    { name: 'e', x: box.x + box.w, y: my, cursor: 'ew-resize' },
    { name: 'se', x: box.x + box.w, y: box.y + box.h, cursor: 'nwse-resize' },
    { name: 's', x: mx, y: box.y + box.h, cursor: 'ns-resize' },
    { name: 'sw', x: box.x, y: box.y + box.h, cursor: 'nesw-resize' },
    { name: 'w', x: box.x, y: my, cursor: 'ew-resize' },
    { name: 'rotate', x: mx, y: box.y - 36, cursor: 'grab' }
  ];
}

export function hitTestSelectionHandle(pt, box, tolerance = 20) {
  const handles = getSelectionHandles(box);
  for (const h of handles) {
    if (Math.hypot(pt.x - h.x, pt.y - h.y) <= tolerance) return h;
  }
  return null;
}

export function findMarqueeHits(rect, hitBoxes = [], config = {}) {
  const rx = Math.min(rect.x1, rect.x2);
  const ry = Math.min(rect.y1, rect.y2);
  const rw = Math.abs(rect.x2 - rect.x1);
  const rh = Math.abs(rect.y2 - rect.y1);
  const hits = [];
  for (const b of hitBoxes) {
    const ref = getObjectRef(config, b.id);
    if (!ref || ref.visible === false || ref.locked) continue;
    const overlap = !(b.x + b.w < rx || b.x > rx + rw || b.y + b.h < ry || b.y > ry + rh);
    if (overlap) hits.push(b.id);
  }
  return hits;
}

// =========================================================================
// ALIGNMENT, DISTRIBUTION, EQUAL SIZE & SMART GUIDES / SNAPPING
// =========================================================================
export function alignCanvasObjects(config, ids = [], hitBoxes = [], W = 1754, H = 1240, mode = 'center') {
  const boxes = ids
    .map(id => ({ id, ref: getObjectRef(config, id), box: hitBoxes.find(b => b.id === id) }))
    .filter(e => e.ref && e.box && !e.ref.locked);
  if (boxes.length === 0) return false;

  const usePage = boxes.length === 1 || mode === 'center-page';
  const refBounds = usePage
    ? { x: 80, y: 80, w: W - 160, h: H - 160, cx: W / 2, cy: H / 2 }
    : getCombinedBounds(boxes.map(e => e.box));

  for (const { ref, box } of boxes) {
    let dx = 0;
    let dy = 0;
    if (mode === 'left') dx = refBounds.x - box.x;
    else if (mode === 'center') dx = refBounds.cx - (box.x + box.w / 2);
    else if (mode === 'right') dx = (refBounds.x + refBounds.w) - (box.x + box.w);
    else if (mode === 'top') dy = refBounds.y - box.y;
    else if (mode === 'middle') dy = refBounds.cy - (box.y + box.h / 2);
    else if (mode === 'bottom') dy = (refBounds.y + refBounds.h) - (box.y + box.h);
    else if (mode === 'center-page') {
      dx = W / 2 - (box.x + box.w / 2);
      dy = H / 2 - (box.y + box.h / 2);
    }

    if (ref.isVectorPath) {
      translateVectorPath(ref, dx, dy);
    } else {
      if (dx) ref.xPct = Number(Math.max(2, Math.min(98, (Number(ref.xPct) || 50) + (dx / W) * 100)).toFixed(2));
      if (dy) ref.yPct = Number(Math.max(2, Math.min(98, (Number(ref.yPct) || 50) + (dy / H) * 100)).toFixed(2));
    }
  }
  return true;
}

export function distributeCanvasObjects(config, ids = [], hitBoxes = [], W = 1754, H = 1240, axis = 'horizontal') {
  const items = ids
    .map(id => ({ id, ref: getObjectRef(config, id), box: hitBoxes.find(b => b.id === id) }))
    .filter(e => e.ref && e.box && !e.ref.locked);
  if (items.length < 3) return false;

  if (axis === 'horizontal') {
    items.sort((a, b) => (a.box.x + a.box.w / 2) - (b.box.x + b.box.w / 2));
    const firstC = items[0].box.x + items[0].box.w / 2;
    const lastC = items[items.length - 1].box.x + items[items.length - 1].box.w / 2;
    const step = (lastC - firstC) / (items.length - 1);
    for (let i = 1; i < items.length - 1; i += 1) {
      const targetC = firstC + step * i;
      const dx = targetC - (items[i].box.x + items[i].box.w / 2);
      if (items[i].ref.isVectorPath) translateVectorPath(items[i].ref, dx, 0);
      else items[i].ref.xPct = Number(Math.max(2, Math.min(98, (Number(items[i].ref.xPct) || 50) + (dx / W) * 100)).toFixed(2));
    }
  } else {
    items.sort((a, b) => (a.box.y + a.box.h / 2) - (b.box.y + b.box.h / 2));
    const firstC = items[0].box.y + items[0].box.h / 2;
    const lastC = items[items.length - 1].box.y + items[items.length - 1].box.h / 2;
    const step = (lastC - firstC) / (items.length - 1);
    for (let i = 1; i < items.length - 1; i += 1) {
      const targetC = firstC + step * i;
      const dy = targetC - (items[i].box.y + items[i].box.h / 2);
      if (items[i].ref.isVectorPath) translateVectorPath(items[i].ref, 0, dy);
      else items[i].ref.yPct = Number(Math.max(2, Math.min(98, (Number(items[i].ref.yPct) || 50) + (dy / H) * 100)).toFixed(2));
    }
  }
  return true;
}

export function equalizeCanvasObjects(config, ids = [], hitBoxes = [], dim = 'width') {
  const items = ids
    .map(id => ({ id, ref: getObjectRef(config, id), box: hitBoxes.find(b => b.id === id) }))
    .filter(e => e.ref && e.box && !e.ref.locked);
  if (items.length < 2) return false;
  const targetVal = dim === 'width'
    ? Math.max(...items.map(i => i.box.w))
    : Math.max(...items.map(i => i.box.h));

  for (const { ref } of items) {
    if (ref.kind) {
      if (dim === 'width') ref.wPx = Math.round(targetVal);
      else ref.hPx = Math.round(targetVal);
    } else if (ref.src || ['logoLeft', 'logoRight', 'sigImage', 'qrBlock'].includes(ref.id)) {
      ref.sizePx = Math.round(Math.max(40, Math.min(520, targetVal)));
    }
  }
  return true;
}

export function computeSnapAndSmartGuides({
  movingBox,
  otherBoxes = [],
  W = 1754,
  H = 1240,
  snapToGrid = false,
  gridSize = 40,
  snapToObject = true,
  smartGuidesEnabled = true,
  threshold = 12
}) {
  let snapDx = 0;
  let snapDy = 0;
  const guides = [];
  if (!movingBox) return { snapDx: 0, snapDy: 0, guides };

  const mLeft = movingBox.x;
  const mRight = movingBox.x + movingBox.w;
  const mCx = movingBox.x + movingBox.w / 2;
  const mTop = movingBox.y;
  const mBottom = movingBox.y + movingBox.h;
  const mCy = movingBox.y + movingBox.h / 2;

  let bestDx = threshold + 1;
  let bestDy = threshold + 1;
  let vGuide = null;
  let hGuide = null;

  // 1. Page Center Lines
  if (snapToObject || smartGuidesEnabled) {
    if (Math.abs(mCx - W / 2) < bestDx) {
      bestDx = Math.abs(mCx - W / 2);
      snapDx = W / 2 - mCx;
      vGuide = { type: 'v', pos: W / 2, from: 20, to: H - 20, label: 'Tengah' };
    }
    if (Math.abs(mCy - H / 2) < bestDy) {
      bestDy = Math.abs(mCy - H / 2);
      snapDy = H / 2 - mCy;
      hGuide = { type: 'h', pos: H / 2, from: 20, to: W - 20, label: 'Tengah' };
    }
  }

  // 2. Other Objects Edges & Centers
  if (snapToObject) {
    for (const ob of otherBoxes) {
      const oLeft = ob.x;
      const oRight = ob.x + ob.w;
      const oCx = ob.x + ob.w / 2;
      const oTop = ob.y;
      const oBottom = ob.y + ob.h;
      const oCy = ob.y + ob.h / 2;

      const xPairs = [
        [mLeft, oLeft], [mLeft, oRight], [mRight, oRight], [mRight, oLeft], [mCx, oCx]
      ];
      for (const [mVal, oVal] of xPairs) {
        const d = Math.abs(mVal - oVal);
        if (d < bestDx) {
          bestDx = d;
          snapDx = oVal - mVal;
          vGuide = { type: 'v', pos: oVal, from: Math.min(mTop, oTop) - 24, to: Math.max(mBottom, oBottom) + 24 };
        }
      }

      const yPairs = [
        [mTop, oTop], [mTop, oBottom], [mBottom, oBottom], [mBottom, oTop], [mCy, oCy]
      ];
      for (const [mVal, oVal] of yPairs) {
        const d = Math.abs(mVal - oVal);
        if (d < bestDy) {
          bestDy = d;
          snapDy = oVal - mVal;
          hGuide = { type: 'h', pos: oVal, from: Math.min(mLeft, oLeft) - 24, to: Math.max(mRight, oRight) + 24 };
        }
      }
    }
  }

  // 3. Snap to Grid (when no tighter object/page snap matched)
  if (snapToGrid && gridSize > 4) {
    if (bestDx > threshold) {
      const gx = Math.round(mCx / gridSize) * gridSize;
      snapDx = gx - mCx;
    }
    if (bestDy > threshold) {
      const gy = Math.round(mCy / gridSize) * gridSize;
      snapDy = gy - mCy;
    }
  }

  if (smartGuidesEnabled) {
    if (vGuide && bestDx <= threshold) guides.push(vGuide);
    if (hGuide && bestDy <= threshold) guides.push(hGuide);

    // Distance guide to nearest aligned neighbor
    const adjLeft = mLeft + snapDx;
    const adjRight = mRight + snapDx;
    const adjTop = mTop + snapDy;
    const adjBottom = mBottom + snapDy;
    let nearestDist = null;
    for (const ob of otherBoxes) {
      const vOverlap = !(adjBottom < ob.y || adjTop > ob.y + ob.h);
      if (vOverlap) {
        if (adjLeft > ob.x + ob.w) {
          const gap = Math.round(adjLeft - (ob.x + ob.w));
          if (gap > 8 && gap < 420 && (!nearestDist || gap < nearestDist.gap)) {
            nearestDist = { type: 'dist-h', x1: ob.x + ob.w, x2: adjLeft, y: (Math.max(adjTop, ob.y) + Math.min(adjBottom, ob.y + ob.h)) / 2, gap };
          }
        } else if (ob.x > adjRight) {
          const gap = Math.round(ob.x - adjRight);
          if (gap > 8 && gap < 420 && (!nearestDist || gap < nearestDist.gap)) {
            nearestDist = { type: 'dist-h', x1: adjRight, x2: ob.x, y: (Math.max(adjTop, ob.y) + Math.min(adjBottom, ob.y + ob.h)) / 2, gap };
          }
        }
      }
    }
    if (nearestDist) guides.push(nearestDist);
  }

  return {
    snapDx: bestDx <= threshold || snapToGrid ? snapDx : 0,
    snapDy: bestDy <= threshold || snapToGrid ? snapDy : 0,
    guides
  };
}

// =========================================================================
// TRANSACTION-BASED UNDO / REDO HISTORY MANAGER (1 DRAG = 1 ENTRY)
// =========================================================================
export function createHistoryManager(maxEntries = 50) {
  const undoStack = [];
  const redoStack = [];
  let activeTxBefore = null;

  return {
    beginTransaction(beforeSnapshot) {
      if (activeTxBefore === null) {
        activeTxBefore = beforeSnapshot;
      }
    },
    commitTransaction(afterSnapshot) {
      if (activeTxBefore === null) return false;
      const before = activeTxBefore;
      activeTxBefore = null;
      if (before === afterSnapshot) return false;
      undoStack.push(before);
      if (undoStack.length > maxEntries) undoStack.shift();
      redoStack.length = 0;
      return true;
    },
    cancelTransaction() {
      activeTxBefore = null;
    },
    pushSnapshot(beforeSnapshot) {
      if (activeTxBefore !== null) return false;
      if (undoStack[undoStack.length - 1] === beforeSnapshot) return false;
      undoStack.push(beforeSnapshot);
      if (undoStack.length > maxEntries) undoStack.shift();
      redoStack.length = 0;
      return true;
    },
    undo(currentSnapshot) {
      if (undoStack.length === 0) return null;
      const prev = undoStack.pop();
      redoStack.push(currentSnapshot);
      return prev;
    },
    redo(currentSnapshot) {
      if (redoStack.length === 0) return null;
      const next = redoStack.pop();
      undoStack.push(currentSnapshot);
      return next;
    },
    canUndo() { return undoStack.length > 0; },
    canRedo() { return redoStack.length > 0; },
    size() { return undoStack.length; }
  };
}
