import test from 'node:test';
import assert from 'node:assert/strict';
import {
  CANVAS_SHAPE_TYPES,
  IMAGE_MASK_SHAPES,
  addVectorAnchorPoint,
  alignCanvasObjects,
  computeSnapAndSmartGuides,
  convertVectorPointType,
  createHistoryManager,
  createShapeObject,
  createVectorPathObject,
  deleteCanvasObjects,
  deleteVectorAnchorPoint,
  distributeCanvasObjects,
  ensureLayerOrder,
  equalizeCanvasObjects,
  expandSelectionWithGroups,
  findMarqueeHits,
  getCombinedBounds,
  getDocDimensions,
  getSelectionHandles,
  getVectorPathBounds,
  getVisualLayerList,
  groupObjects,
  hitTestSelectionHandle,
  joinVectorPaths,
  moveLayerInVisualOrder,
  moveVectorAnchorPoint,
  moveVectorBezierHandle,
  normalizeImageObject,
  pasteClipboardObjects,
  renameCanvasObject,
  reorderLayers,
  resetObjectsTransform,
  scaleVectorPath,
  serializeClipboardObjects,
  setObjectsLocked,
  setObjectsVisible,
  simplifyFreehandPoints,
  splitVectorPath,
  translateVectorPath,
  ungroupObjects
} from '../js/letters/certCanvasEngine.js';

function makeMockConfig() {
  return {
    paperSize: 'a4',
    title: 'PIAGAM PENGHARGAAN',
    recipientName: 'Budi Santoso',
    elements: {
      title: { id: 'title', label: 'Judul', xPct: 50, yPct: 30, fontSize: 42, visible: true },
      recipientName: { id: 'recipientName', label: 'Nama', xPct: 50, yPct: 54, fontSize: 72, visible: true }
    },
    customShapes: [],
    customImages: [],
    customPaths: [],
    customTexts: [],
    layerOrder: []
  };
}

test('creates all 11 primitive shape types plus 6 image mask definitions', () => {
  assert.equal(CANVAS_SHAPE_TYPES.length, 11);
  assert.equal(IMAGE_MASK_SHAPES.length, 6);
  for (const st of CANVAS_SHAPE_TYPES) {
    const obj = createShapeObject(st.id);
    assert.equal(obj.kind, st.id);
    assert.ok(obj.id.startsWith('shape_'));
    assert.equal(obj.visible, true);
    assert.equal(obj.locked, false);
  }
  const norm = normalizeImageObject({ id: 'img_1', src: 'data:image/png;base64,AA==' });
  assert.equal(norm.lockAspect, true);
  assert.equal(norm.fitMode, 'contain');
  assert.equal(norm.maskShape, 'none');
});

test('layer ordering supports bring to front, send to back, forward, and backward', () => {
  const cfg = makeMockConfig();
  const s1 = createShapeObject('rect', { id: 'shape_1' });
  const s2 = createShapeObject('circle', { id: 'shape_2' });
  const s3 = createShapeObject('star', { id: 'shape_3' });
  cfg.customShapes = [s1, s2, s3];
  ensureLayerOrder(cfg);

  reorderLayers(cfg, ['shape_1'], 'front');
  assert.equal(cfg.layerOrder[cfg.layerOrder.length - 1], 'shape_1');

  reorderLayers(cfg, ['shape_1'], 'back');
  assert.equal(cfg.layerOrder[0], 'shape_1');

  reorderLayers(cfg, ['shape_1'], 'forward');
  assert.equal(cfg.layerOrder[1], 'shape_1');

  reorderLayers(cfg, ['shape_1'], 'backward');
  assert.equal(cfg.layerOrder[0], 'shape_1');
});

test('group, ungroup, lock, hide, rename, and reset transform obey lock rules', () => {
  const cfg = makeMockConfig();
  const s1 = createShapeObject('rect', { id: 'shape_a', rotationDeg: 35, flipX: true, opacity: 0.5 });
  const s2 = createShapeObject('triangle', { id: 'shape_b' });
  cfg.customShapes = [s1, s2];

  const gid = groupObjects(cfg, ['shape_a', 'shape_b']);
  assert.ok(gid.startsWith('grp_'));
  assert.deepEqual(expandSelectionWithGroups(cfg, ['shape_a']).sort(), ['shape_a', 'shape_b']);

  assert.equal(renameCanvasObject(cfg, 'shape_a', 'Bingkai Emas'), true);
  assert.equal(s1.label, 'Bingkai Emas');

  resetObjectsTransform(cfg, ['shape_a']);
  assert.equal(s1.rotationDeg, 0);
  assert.equal(s1.flipX, false);
  assert.equal(s1.opacity, 1);

  setObjectsLocked(cfg, ['shape_a'], true);
  assert.equal(s1.locked, true);
  // Locked object cannot be hidden or deleted
  setObjectsVisible(cfg, ['shape_a'], false);
  assert.equal(s1.visible, true);
  const deletedLocked = deleteCanvasObjects(cfg, ['shape_a']);
  assert.equal(deletedLocked.length, 0);

  setObjectsLocked(cfg, ['shape_a'], false);
  assert.equal(ungroupObjects(cfg, ['shape_a']), 2);
  assert.equal(s1.groupId, '');
  assert.equal(s2.groupId, '');
});

test('clipboard copy, paste, duplicate, and delete work across shapes, images, paths, and texts', () => {
  const cfg = makeMockConfig();
  const sh = createShapeObject('hexagon', { id: 'shape_hex', xPct: 40, yPct: 40 });
  const vp = createVectorPathObject([{ x: 100, y: 100 }, { x: 240, y: 180 }], { id: 'path_1' });
  cfg.customShapes = [sh];
  cfg.customPaths = [vp];

  const clip = serializeClipboardObjects(cfg, ['shape_hex', 'path_1', 'title'], { title: 'title' });
  assert.equal(clip.length, 3);

  const pastedIds = pasteClipboardObjects(cfg, clip, 3);
  assert.equal(pastedIds.length, 3);
  assert.equal(cfg.customShapes.length, 2);
  assert.equal(cfg.customPaths.length, 2);
  assert.equal(cfg.customTexts.length, 1);

  const deleted = deleteCanvasObjects(cfg, pastedIds);
  assert.equal(deleted.length, 3);
  assert.equal(cfg.customShapes.length, 1);
  assert.equal(cfg.customPaths.length, 1);
  assert.equal(cfg.customTexts.length, 0);
});

test('8 resize handles + rotation handle hit-testing and marquee selection', () => {
  const box = { x: 200, y: 300, w: 400, h: 200 };
  const handles = getSelectionHandles(box);
  assert.equal(handles.length, 9);
  assert.equal(hitTestSelectionHandle({ x: 200, y: 300 }, box)?.name, 'nw');
  assert.equal(hitTestSelectionHandle({ x: 400, y: 264 }, box)?.name, 'rotate');
  assert.equal(hitTestSelectionHandle({ x: 600, y: 400 }, box)?.name, 'e');

  const cfg = makeMockConfig();
  cfg.customShapes = [
    createShapeObject('rect', { id: 'shape_in', locked: false, visible: true }),
    createShapeObject('rect', { id: 'shape_locked', locked: true, visible: true })
  ];
  const hitBoxes = [
    { id: 'shape_in', x: 120, y: 120, w: 100, h: 80 },
    { id: 'shape_locked', x: 140, y: 140, w: 100, h: 80 },
    { id: 'title', x: 900, y: 900, w: 200, h: 60 }
  ];
  const found = findMarqueeHits({ x1: 100, y1: 100, x2: 300, y2: 300 }, hitBoxes, cfg);
  assert.deepEqual(found, ['shape_in']); // locked & outside excluded
  assert.deepEqual(getCombinedBounds([{ x: 10, y: 20, w: 50, h: 30 }, { x: 100, y: 10, w: 20, h: 80 }]), {
    x: 10, y: 10, w: 110, h: 80, cx: 65, cy: 50
  });
});

test('alignment, distribution, equal size, and smart guides snapping', () => {
  const cfg = makeMockConfig();
  const s1 = createShapeObject('rect', { id: 'shape_1', xPct: 20, yPct: 30, wPx: 100, hPx: 80 });
  const s2 = createShapeObject('rect', { id: 'shape_2', xPct: 45, yPct: 50, wPx: 160, hPx: 120 });
  const s3 = createShapeObject('rect', { id: 'shape_3', xPct: 80, yPct: 70, wPx: 120, hPx: 60 });
  cfg.customShapes = [s1, s2, s3];
  const hitBoxes = [
    { id: 'shape_1', x: 300, y: 332, w: 100, h: 80 },
    { id: 'shape_2', x: 709, y: 560, w: 160, h: 120 },
    { id: 'shape_3', x: 1343, y: 838, w: 120, h: 60 }
  ];

  assert.equal(distributeCanvasObjects(cfg, ['shape_1', 'shape_2', 'shape_3'], hitBoxes, 1754, 1240, 'horizontal'), true);
  assert.ok(s2.xPct > 45); // moved toward exact midpoint between s1 & s3

  assert.equal(equalizeCanvasObjects(cfg, ['shape_1', 'shape_2'], hitBoxes, 'width'), true);
  assert.equal(s1.wPx, 160);

  assert.equal(alignCanvasObjects(cfg, ['shape_1'], hitBoxes, 1754, 1240, 'center-page'), true);

  const snapRes = computeSnapAndSmartGuides({
    movingBox: { x: 877 - 50 + 4, y: 620 - 40 - 3, w: 100, h: 80 },
    otherBoxes: [{ id: 'other', x: 100, y: 580, w: 100, h: 80 }],
    W: 1754,
    H: 1240,
    snapToObject: true,
    smartGuidesEnabled: true,
    threshold: 12
  });
  assert.equal(snapRes.snapDx, -4);
  assert.equal(snapRes.snapDy, 3);
  assert.ok(snapRes.guides.some(g => g.type === 'v' && g.pos === 877));
  assert.ok(snapRes.guides.some(g => g.type === 'h' && g.pos === 620));
});

test('vector path editor supports add/delete/move anchor, bezier handles, smooth/corner, join, split, and simplify', () => {
  const cfg = makeMockConfig();
  const p1 = createVectorPathObject([
    { x: 100, y: 100 }, { x: 200, y: 120 }, { x: 300, y: 200 }, { x: 400, y: 140 }
  ], { id: 'path_a' });
  cfg.customPaths = [p1];

  const insIdx = addVectorAnchorPoint(p1, 2, 250, 160);
  assert.equal(insIdx, 2);
  assert.equal(p1.points.length, 5);

  convertVectorPointType(p1, 2, 'smooth');
  assert.equal(p1.points[2].type, 'smooth');
  assert.ok(p1.points[2].cpIn && p1.points[2].cpOut);

  moveVectorBezierHandle(p1, 2, 'cpOut', 290, 180);
  assert.deepEqual(p1.points[2].cpOut, { x: 290, y: 180 });
  assert.deepEqual(p1.points[2].cpIn, { x: 210, y: 140 }); // mirrored for smooth point

  moveVectorAnchorPoint(p1, 2, 260, 170);
  assert.equal(p1.points[2].x, 260);
  assert.equal(p1.points[2].cpOut.x, 300);

  translateVectorPath(p1, 10, -5);
  assert.equal(p1.points[0].x, 110);
  scaleVectorPath(p1, 2, 2, 110, 95);
  assert.ok(getVectorPathBounds(p1).w > 400);

  const splitId = splitVectorPath(cfg, 'path_a', 2);
  assert.ok(splitId);
  assert.equal(cfg.customPaths.length, 2);

  const joinedId = joinVectorPaths(cfg, 'path_a', splitId);
  assert.equal(joinedId, 'path_a');
  assert.equal(cfg.customPaths.length, 1);

  assert.equal(deleteVectorAnchorPoint(p1, 1), true);

  const rawStroke = Array.from({ length: 30 }, (_, i) => ({ x: 50 + i * 8, y: 100 + Math.sin(i * 0.4) * 20 }));
  const simplified = simplifyFreehandPoints(rawStroke, 20);
  assert.ok(simplified.length >= 4 && simplified.length < rawStroke.length);
});

test('transaction-based history records 1 drag = 1 entry (not hundreds of frames)', () => {
  const hist = createHistoryManager(20);
  assert.equal(hist.canUndo(), false);

  // Simulate pointerdown -> 200 pointermove frames -> pointerup
  hist.beginTransaction('{"x":10}');
  for (let i = 1; i <= 200; i += 1) {
    // Intermediate pushSnapshot calls during active transaction must be ignored
    hist.pushSnapshot(`{"x":${10 + i}}`);
  }
  const committed = hist.commitTransaction('{"x":210}');
  assert.equal(committed, true);
  assert.equal(hist.size(), 1);

  // No-op drag produces zero history entries
  hist.beginTransaction('{"x":210}');
  assert.equal(hist.commitTransaction('{"x":210}'), false);
  assert.equal(hist.size(), 1);

  const prev = hist.undo('{"x":210}');
  assert.equal(prev, '{"x":10}');
  assert.equal(hist.canRedo(), true);
  const next = hist.redo('{"x":10}');
  assert.equal(next, '{"x":210}');
});

test('Paket B Visual Layers Panel: urutan depan-ke-belakang, klasifikasi tipe & drag-reorder', () => {
  const cfg = makeMockConfig();
  const s1 = createShapeObject('rect', { id: 'shape_bg', label: 'Kotak Latar' });
  const p1 = createVectorPathObject([{ x: 10, y: 10 }, { x: 80, y: 80 }], { id: 'path_line', label: 'Garis Vektor' });
  cfg.customShapes = [s1];
  cfg.customPaths = [p1];
  cfg.elements.qrBlock = { id: 'qrBlock', label: 'Cap Legal QR', visible: true, xPct: 89, yPct: 85 };
  cfg.showQr = false;

  const visual = getVisualLayerList(cfg);
  assert.ok(visual.length >= 4);
  // Layer terakhir di layerOrder berada di indeks 0 pada daftar visual (paling depan)
  assert.equal(visual[0].id, cfg.layerOrder[cfg.layerOrder.length - 1]);
  const shapeEntry = visual.find(v => v.id === 'shape_bg');
  const pathEntry = visual.find(v => v.id === 'path_line');
  const qrEntry = visual.find(v => v.id === 'qrBlock');
  assert.equal(shapeEntry.kind, 'shape');
  assert.equal(pathEntry.kind, 'path');
  assert.equal(qrEntry.kind, 'qr');
  assert.equal(qrEntry.visible, false, 'QR yang belum disahkan harus tampil tidak aktif di daftar layer');

  // Drag-and-drop: pindahkan shape_bg ke posisi teratas (target visual[0].id)
  const topId = visual[0].id;
  moveLayerInVisualOrder(cfg, 'shape_bg', topId);
  const after = getVisualLayerList(cfg);
  assert.equal(after[0].id, 'shape_bg');
  assert.equal(cfg.layerOrder[cfg.layerOrder.length - 1], 'shape_bg');
});

test('Paket C Dimensi Kertas & Orientasi: A4, F4, A5 x Landscape & Portrait', () => {
  const a4L = getDocDimensions({ paperSize: 'a4', orientation: 'landscape' });
  const a4P = getDocDimensions({ paperSize: 'a4', orientation: 'portrait' });
  assert.equal(a4L.W, 1754);
  assert.equal(a4L.H, 1240);
  assert.equal(a4P.W, 1240);
  assert.equal(a4P.H, 1754);
  assert.equal(a4P.mmW, 210);
  assert.equal(a4P.mmH, 297);

  const f4P = getDocDimensions({ paperSize: 'f4', orientation: 'portrait' });
  assert.equal(f4P.W, 1270);
  assert.equal(f4P.H, 1949);
  assert.equal(f4P.mmW, 215);
  assert.equal(f4P.mmH, 330);

  const a5L = getDocDimensions({ paperSize: 'a5', orientation: 'landscape' });
  const a5P = getDocDimensions({ paperSize: 'a5', orientation: 'portrait' });
  assert.equal(a5L.W, 1240);
  assert.equal(a5L.H, 874);
  assert.equal(a5P.W, 874);
  assert.equal(a5P.H, 1240);
  assert.equal(a5P.mmW, 148);
  assert.equal(a5P.mmH, 210);
});
