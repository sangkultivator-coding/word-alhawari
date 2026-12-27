/**
 * certificatesView.js — CertiPro: Platform Pembuatan Sertifikat Profesional (Halaman Khusus ?app=sertifikat)
 * 3 Layar Terpadu:
 * 1. Galeri Template Sertifikat (Banner Hero, Filter Kategori, Pencarian, Proyek Saya, & Riwayat)
 * 2. Preview Sertifikat (Pratinjau Resolusi Tinggi, Zoom, Fullscreen, Informasi Template, Favorit)
 * 3. Editor Sertifikat 3-Panel ala Canva (Panel Tambah Elemen/Massal Excel/AI | Kanvas + Penggaris + Grid + Floating Bar | Properti Elemen)
 */

import { store } from '../state.js';
import { uiIcon } from './icons.js';
import { showToast } from './notification.js';
import { attachCanvasPinchAndWheelZoom } from './workspaceShellHelper.js';
import { downloadFile } from '../utils/download.js';
import { buildPdfFromJpegPages } from '../utils/pdfExport.js';
import { buildSampleXlsxBytes } from '../letters/mailMerge.js';
import { resolveSchoolProfileForUnit } from '../letters/schoolProfile.js';
import { canSignWithRole, getSelectableSignerRoles } from '../auth/permissions.js';
import { getStoredAuthToken, recordOutgoingCloud } from '../sync/workspaceClient.js';
import { setLastKnownSyncRev } from '../sync/liveSync.js';
import {
  generateQrPngDataUrl,
  registerBatchVerificationsInCloud,
  registerVerificationInCloud
} from '../letters/verification.js';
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
  getObjectRef,
  getSelectionHandles,
  getVectorPathBounds,
  groupObjects,
  hitTestSelectionHandle,
  joinVectorPaths,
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
} from '../letters/certCanvasEngine.js';
import {
  CERTIFICATE_ASSET_CATEGORIES,
  CERTIFICATE_ASSET_LIBRARY,
  CERTIFICATE_BG_PATTERNS,
  CERTIFICATE_BG_PRESETS,
  CERTIFICATE_CATEGORIES,
  CERTIFICATE_COLOR_PRESETS,
  CERTIFICATE_FONTS,
  CERTIFICATE_FRAME_FINISHES,
  CERTIFICATE_FRAME_PRESETS,
  CERTIFICATE_FRAME_PRESET_CATEGORIES,
  CERTIFICATE_FRAME_STYLES,
  CERTIFICATE_FRAME_TEXTURES,
  CERTIFICATE_TEMPLATES,
  CERTIFICATE_TEXT_EFFECTS,
  SAMPLE_CERTIFICATE_ROWS,
  buildCertificateBatchItems,
  buildCertificateVerificationRecord,
  buildConfigFromTemplate,
  createCertificateImageElement,
  createCertificateShapeElement,
  createDefaultCertificateConfig,
  createDefaultCertificateElements,
  formatCertificateNomor,
  generateCertificateCopyWithAi,
  getCertificateTemplateById,
  guessCertificateColumnMapping,
  parseCertificateSpreadsheet
} from '../letters/certificates.js';

const CERT_PREFS_KEY = 'ai_docbuilder_cert_config_v4';
const CERT_PROJECTS_KEY = 'ai_docbuilder_cert_projects_v1';
const CERT_FAVS_KEY = 'ai_docbuilder_cert_favs_v1';

const imageCache = new Map();
function loadCanvasImage(src) {
  const clean = String(src || '').trim();
  if (!clean || /^file:/i.test(clean)) return Promise.resolve(null);
  if (imageCache.has(clean)) return imageCache.get(clean);
  const prom = new Promise((resolve) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => resolve(img);
    img.onerror = () => { imageCache.delete(clean); resolve(null); };
    img.src = clean;
  });
  imageCache.set(clean, prom);
  return prom;
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getWrappedLines(ctx, text, maxWidth) {
  const paragraphs = String(text || '').split(/\r?\n/);
  const lines = [];
  for (const para of paragraphs) {
    const words = para.trim().split(/\s+/).filter(Boolean);
    if (words.length === 0) { lines.push(''); continue; }
    let current = words[0];
    for (let i = 1; i < words.length; i += 1) {
      const testLine = `${current} ${words[i]}`;
      if (ctx.measureText(testLine).width <= maxWidth) current = testLine;
      else { lines.push(current); current = words[i]; }
    }
    lines.push(current);
  }
  return lines;
}

function tracePolygonPath(ctx, cx, cy, rx, ry, sides, startAngle = -Math.PI / 2) {
  ctx.beginPath();
  for (let i = 0; i < sides; i += 1) {
    const a = startAngle + (i * Math.PI * 2) / sides;
    const x = cx + Math.cos(a) * rx;
    const y = cy + Math.sin(a) * ry;
    if (i === 0) ctx.moveTo(x, y); else ctx.lineTo(x, y);
  }
  ctx.closePath();
}

function traceStarPath(ctx, cx, cy, outerRx, outerRy, points = 5) {
  ctx.beginPath();
  const total = points * 2;
  for (let i = 0; i < total; i += 1) {
    const rFactor = i % 2 === 0 ? 1 : 0.44;
    const a = -Math.PI / 2 + (i * Math.PI) / points;
    const x = cx + Math.cos(a) * outerRx * rFactor;
    const y = cy + Math.sin(a) * outerRy * rFactor;
    if (i === 0) ctx.moveTo(x, y); else ctx.lineTo(x, y);
  }
  ctx.closePath();
}

function applyStrokeStyle(ctx, styleName, lineWidth) {
  if (styleName === 'dashed') ctx.setLineDash([Math.max(8, lineWidth * 3), Math.max(5, lineWidth * 2)]);
  else if (styleName === 'dotted') ctx.setLineDash([Math.max(2, lineWidth), Math.max(4, lineWidth * 2)]);
  else ctx.setLineDash([]);
}

function drawShapeGeometry(ctx, sh, W, H) {
  const sx = ((Number(sh.xPct) || 50) / 100) * W;
  const sy = ((Number(sh.yPct) || 50) / 100) * H;
  const sw = Math.max(16, Number(sh.wPx) || 260);
  const shH = Math.max(4, Number(sh.hPx) || 120);
  const rotRad = ((Number(sh.rotationDeg) || 0) * Math.PI) / 180;
  const strokeCol = sh.strokeColor || sh.color || '#d97706';
  const strokeW = Math.max(0, Number(sh.strokeWidth ?? 3));

  ctx.save();
  ctx.globalAlpha = Number.isFinite(Number(sh.opacity)) ? Number(sh.opacity) : 1;
  ctx.translate(sx, sy);
  if (rotRad) ctx.rotate(rotRad);
  ctx.scale(sh.flipX ? -1 : 1, sh.flipY ? -1 : 1);

  if (Number(sh.shadowBlur) > 0) {
    ctx.shadowColor = sh.shadowColor || 'rgba(15, 23, 42, 0.28)';
    ctx.shadowBlur = Number(sh.shadowBlur);
    ctx.shadowOffsetY = Math.round(Number(sh.shadowBlur) * 0.25);
  }

  let fillPaint = sh.fillColor || 'transparent';
  if (sh.gradientEnabled && sh.fillColor !== 'transparent') {
    const ang = (((Number(sh.gradientAngle) || 135) - 90) * Math.PI) / 180;
    const gx = Math.cos(ang) * sw * 0.55;
    const gy = Math.sin(ang) * shH * 0.55;
    const grad = ctx.createLinearGradient(-gx, -gy, gx, gy);
    grad.addColorStop(0, sh.fillColor || '#fef3c7');
    grad.addColorStop(1, sh.gradientColor2 || '#f59e0b');
    fillPaint = grad;
  }

  const kind = sh.kind || 'rect';
  ctx.strokeStyle = strokeCol;
  ctx.lineWidth = strokeW;
  applyStrokeStyle(ctx, sh.strokeStyle || 'solid', strokeW);

  if (kind === 'line') {
    ctx.beginPath();
    ctx.moveTo(-sw / 2, 0);
    ctx.lineTo(sw / 2, 0);
    ctx.lineWidth = Math.max(2, Number(sh.strokeWidth) || shH);
    ctx.stroke();
  } else if (kind === 'arrow') {
    const head = Math.min(sw * 0.32, Math.max(20, shH * 0.72));
    ctx.beginPath();
    ctx.moveTo(-sw / 2, 0);
    ctx.lineTo(sw / 2 - head * 0.55, 0);
    ctx.lineWidth = Math.max(3, Number(sh.strokeWidth) || 5);
    ctx.stroke();
    ctx.setLineDash([]);
    ctx.fillStyle = strokeCol;
    ctx.beginPath();
    ctx.moveTo(sw / 2, 0);
    ctx.lineTo(sw / 2 - head, -head * 0.58);
    ctx.lineTo(sw / 2 - head * 0.78, 0);
    ctx.lineTo(sw / 2 - head, head * 0.58);
    ctx.closePath();
    ctx.fill();
  } else {
    if (kind === 'circle') {
      const r = Math.min(sw, shH) / 2;
      ctx.beginPath(); ctx.arc(0, 0, r, 0, Math.PI * 2);
    } else if (kind === 'ellipse') {
      ctx.beginPath(); ctx.ellipse(0, 0, sw / 2, shH / 2, 0, 0, Math.PI * 2);
    } else if (kind === 'triangle') {
      ctx.beginPath();
      ctx.moveTo(0, -shH / 2); ctx.lineTo(sw / 2, shH / 2); ctx.lineTo(-sw / 2, shH / 2);
      ctx.closePath();
    } else if (kind === 'star') {
      traceStarPath(ctx, 0, 0, sw / 2, shH / 2, 5);
    } else if (kind === 'polygon') {
      tracePolygonPath(ctx, 0, 0, sw / 2, shH / 2, 5);
    } else if (kind === 'hexagon') {
      tracePolygonPath(ctx, 0, 0, sw / 2, shH / 2, 6, 0);
    } else if (kind === 'custom-shape') {
      tracePolygonPath(ctx, 0, 0, sw / 2, shH / 2, 4);
    } else {
      const rad = kind === 'rounded-rect' ? Math.max(8, Number(sh.borderRadius) || 20) : Math.max(0, Number(sh.borderRadius) || 0);
      if (rad > 0) drawRoundedRect(ctx, -sw / 2, -shH / 2, sw, shH, rad);
      else { ctx.beginPath(); ctx.rect(-sw / 2, -shH / 2, sw, shH); }
    }
    if (sh.fillColor && sh.fillColor !== 'transparent') {
      ctx.fillStyle = fillPaint;
      ctx.fill();
    }
    if (strokeW > 0) ctx.stroke();
  }
  ctx.restore();

  const bh = kind === 'line' ? Math.max(24, shH + 16) : shH + 12;
  return { id: sh.id, x: sx - sw / 2 - 6, y: sy - bh / 2, w: sw + 12, h: bh };
}

function drawVectorPathGeometry(ctx, pathObj) {
  const pts = Array.isArray(pathObj?.points) ? pathObj.points : [];
  if (pts.length < 2) return null;
  const bounds = getVectorPathBounds(pathObj);
  const rotRad = ((Number(pathObj.rotationDeg) || 0) * Math.PI) / 180;

  ctx.save();
  ctx.globalAlpha = Number.isFinite(Number(pathObj.opacity)) ? Number(pathObj.opacity) : 1;
  ctx.translate(bounds.cx, bounds.cy);
  if (rotRad) ctx.rotate(rotRad);
  ctx.scale(pathObj.flipX ? -1 : 1, pathObj.flipY ? -1 : 1);
  ctx.translate(-bounds.cx, -bounds.cy);

  if (Number(pathObj.shadowBlur) > 0) {
    ctx.shadowColor = pathObj.shadowColor || 'rgba(15, 23, 42, 0.28)';
    ctx.shadowBlur = Number(pathObj.shadowBlur);
  }

  ctx.beginPath();
  ctx.moveTo(pts[0].x, pts[0].y);
  for (let i = 1; i < pts.length; i += 1) {
    const prev = pts[i - 1];
    const curr = pts[i];
    if (prev.cpOut || curr.cpIn) {
      const c1 = prev.cpOut || { x: prev.x, y: prev.y };
      const c2 = curr.cpIn || { x: curr.x, y: curr.y };
      ctx.bezierCurveTo(c1.x, c1.y, c2.x, c2.y, curr.x, curr.y);
    } else {
      ctx.lineTo(curr.x, curr.y);
    }
  }
  if (pathObj.closed && pts.length >= 3) {
    const last = pts[pts.length - 1];
    const first = pts[0];
    if (last.cpOut || first.cpIn) {
      const c1 = last.cpOut || { x: last.x, y: last.y };
      const c2 = first.cpIn || { x: first.x, y: first.y };
      ctx.bezierCurveTo(c1.x, c1.y, c2.x, c2.y, first.x, first.y);
    } else {
      ctx.closePath();
    }
  }

  if (pathObj.closed && pathObj.fillColor && pathObj.fillColor !== 'transparent') {
    ctx.fillStyle = pathObj.fillColor;
    ctx.fill();
  }
  const sw = Math.max(1, Number(pathObj.strokeWidth) || 4);
  ctx.strokeStyle = pathObj.strokeColor || '#1e3a8a';
  ctx.lineWidth = sw;
  ctx.lineCap = 'round';
  ctx.lineJoin = 'round';
  applyStrokeStyle(ctx, pathObj.strokeStyle || 'solid', sw);
  ctx.stroke();
  ctx.restore();

  return { id: pathObj.id, x: bounds.x, y: bounds.y, w: bounds.w, h: bounds.h };
}

function drawImageObjectOnCanvas(ctx, rawCi, cImg, W, H) {
  const ci = normalizeImageObject(rawCi);
  const natW = Math.max(1, cImg.naturalWidth || cImg.width || 100);
  const natH = Math.max(1, cImg.naturalHeight || cImg.height || 100);
  const ratio = natW / natH;
  const size = Math.max(32, Number(ci.sizePx) || 130);
  const dw = Number(ci.wPx) > 16 ? Number(ci.wPx) : (ratio >= 1 ? size : size * ratio);
  const dh = Number(ci.hPx) > 16 ? Number(ci.hPx) : (ratio >= 1 ? size / ratio : size);
  const cx = ((Number(ci.xPct) || 50) / 100) * W;
  const cy = ((Number(ci.yPct) || 50) / 100) * H;
  const rotRad = ((Number(ci.rotationDeg) || 0) * Math.PI) / 180;

  // Store natural resolution for quality upscaling warning (non-destructive)
  rawCi.naturalWidth = natW;
  rawCi.naturalHeight = natH;

  const traceMaskPath = () => {
    const mask = ci.maskShape || 'none';
    const br = Math.max(0, Number(ci.borderRadius) || 0);
    if (mask === 'circle') {
      ctx.beginPath(); ctx.ellipse(0, 0, dw / 2, dh / 2, 0, 0, Math.PI * 2);
    } else if (mask === 'diamond') {
      tracePolygonPath(ctx, 0, 0, dw / 2, dh / 2, 4);
    } else if (mask === 'hexagon') {
      tracePolygonPath(ctx, 0, 0, dw / 2, dh / 2, 6, 0);
    } else if (mask === 'star') {
      traceStarPath(ctx, 0, 0, dw / 2, dh / 2, 5);
    } else if (mask === 'rounded' || br > 0) {
      drawRoundedRect(ctx, -dw / 2, -dh / 2, dw, dh, mask === 'rounded' ? Math.max(18, br) : br);
    } else {
      ctx.beginPath(); ctx.rect(-dw / 2, -dh / 2, dw, dh);
    }
  };

  ctx.save();
  ctx.globalAlpha = Number.isFinite(Number(ci.opacity)) ? Number(ci.opacity) : 1;
  ctx.translate(cx, cy);
  if (rotRad) ctx.rotate(rotRad);
  ctx.scale(ci.flipX ? -1 : 1, ci.flipY ? -1 : 1);

  if (Number(ci.shadowBlur) > 0) {
    ctx.save();
    ctx.shadowColor = ci.shadowColor || 'rgba(15, 23, 42, 0.34)';
    ctx.shadowBlur = Number(ci.shadowBlur);
    ctx.shadowOffsetY = Math.round(Number(ci.shadowBlur) * 0.25);
    traceMaskPath();
    ctx.fillStyle = 'rgba(255,255,255,0.01)';
    ctx.fill();
    ctx.restore();
  }

  ctx.save();
  traceMaskPath();
  ctx.clip();

  // Non-destructive crop & fit/fill calculation
  const crop = ci.crop;
  if (crop && crop.w > 0.05 && crop.h > 0.05) {
    const zoom = Math.max(1, Number(crop.zoom) || 1);
    const sx = Math.max(0, Math.min(natW - 1, (crop.x + (crop.offsetX || 0)) * natW));
    const sy = Math.max(0, Math.min(natH - 1, (crop.y + (crop.offsetY || 0)) * natH));
    const sw = Math.max(1, Math.min(natW - sx, (crop.w / zoom) * natW));
    const sh = Math.max(1, Math.min(natH - sy, (crop.h / zoom) * natH));
    ctx.drawImage(cImg, sx, sy, sw, sh, -dw / 2, -dh / 2, dw, dh);
  } else if (ci.fitMode === 'cover') {
    const imgR = natW / natH;
    const boxR = dw / dh;
    let rw = dw, rh = dh;
    if (imgR > boxR) rw = dh * imgR;
    else rh = dw / imgR;
    ctx.drawImage(cImg, -rw / 2, -rh / 2, rw, rh);
  } else if (ci.fitMode === 'contain') {
    const imgR = natW / natH;
    const boxR = dw / dh;
    let rw = dw, rh = dh;
    if (imgR > boxR) rh = dw / imgR;
    else rw = dh * imgR;
    ctx.drawImage(cImg, -rw / 2, -rh / 2, rw, rh);
  } else {
    ctx.drawImage(cImg, -dw / 2, -dh / 2, dw, dh);
  }
  ctx.restore();

  if (Number(ci.borderWidth) > 0) {
    traceMaskPath();
    ctx.strokeStyle = ci.borderColor || '#d97706';
    ctx.lineWidth = Number(ci.borderWidth);
    ctx.stroke();
  }
  ctx.restore();

  return { id: rawCi.id, x: cx - dw / 2 - 6, y: cy - dh / 2 - 6, w: dw + 12, h: dh + 12 };
}

function drawInteractiveOverlays(ctx, W, H, hitBoxes, config, options) {
  if (!options.interactive || options.previewMode) return;

  // 1. Smart Guides & Distance Measurements (disappear automatically when idle)
  if (Array.isArray(options.smartGuides) && options.smartGuides.length > 0) {
    ctx.save();
    for (const g of options.smartGuides) {
      if (g.type === 'v') {
        ctx.strokeStyle = '#ec4899';
        ctx.lineWidth = 1.6;
        ctx.setLineDash([6, 4]);
        ctx.beginPath(); ctx.moveTo(g.pos, g.from); ctx.lineTo(g.pos, g.to); ctx.stroke();
      } else if (g.type === 'h') {
        ctx.strokeStyle = '#ec4899';
        ctx.lineWidth = 1.6;
        ctx.setLineDash([6, 4]);
        ctx.beginPath(); ctx.moveTo(g.from, g.pos); ctx.lineTo(g.to, g.pos); ctx.stroke();
      } else if (g.type === 'dist-h') {
        ctx.setLineDash([]);
        ctx.strokeStyle = '#f43f5e';
        ctx.lineWidth = 1.6;
        ctx.beginPath();
        ctx.moveTo(g.x1, g.y); ctx.lineTo(g.x2, g.y);
        ctx.moveTo(g.x1, g.y - 7); ctx.lineTo(g.x1, g.y + 7);
        ctx.moveTo(g.x2, g.y - 7); ctx.lineTo(g.x2, g.y + 7);
        ctx.stroke();
        const midX = (g.x1 + g.x2) / 2;
        ctx.fillStyle = '#f43f5e';
        drawRoundedRect(ctx, midX - 24, g.y - 24, 48, 18, 4);
        ctx.fill();
        ctx.fillStyle = '#ffffff';
        ctx.font = '700 11px "Montserrat", sans-serif';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(`${g.gap}px`, midX, g.y - 15);
      }
    }
    ctx.restore();
  }

  // 2. Crop Mode Dimmed Overlay & Crop Frame
  if (options.cropState?.imageId) {
    const cBox = hitBoxes.find(b => b.id === options.cropState.imageId);
    if (cBox) {
      const fx = cBox.x + 6 + (options.cropState.x || 0) * (cBox.w - 12);
      const fy = cBox.y + 6 + (options.cropState.y || 0) * (cBox.h - 12);
      const fw = Math.max(24, (options.cropState.w || 1) * (cBox.w - 12));
      const fh = Math.max(24, (options.cropState.h || 1) * (cBox.h - 12));
      ctx.save();
      ctx.fillStyle = 'rgba(15, 23, 42, 0.54)';
      ctx.beginPath();
      ctx.rect(0, 0, W, H);
      ctx.rect(fx + fw, fy, -fw, fh);
      ctx.fill('evenodd');
      ctx.strokeStyle = '#38bdf8';
      ctx.lineWidth = 2.5;
      ctx.strokeRect(fx, fy, fw, fh);
      // Rule of thirds lines
      ctx.strokeStyle = 'rgba(255,255,255,0.45)';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(fx + fw / 3, fy); ctx.lineTo(fx + fw / 3, fy + fh);
      ctx.moveTo(fx + (fw * 2) / 3, fy); ctx.lineTo(fx + (fw * 2) / 3, fy + fh);
      ctx.moveTo(fx, fy + fh / 3); ctx.lineTo(fx + fw, fy + fh / 3);
      ctx.moveTo(fx, fy + (fh * 2) / 3); ctx.lineTo(fx + fw, fy + (fh * 2) / 3);
      ctx.stroke();
      // Crop corner handles
      ctx.fillStyle = '#ffffff'; ctx.strokeStyle = '#0284c7'; ctx.lineWidth = 2.5;
      for (const [hx, hy] of [[fx, fy], [fx + fw, fy], [fx, fy + fh], [fx + fw, fy + fh]]) {
        ctx.fillRect(hx - 7, hy - 7, 14, 14);
        ctx.strokeRect(hx - 7, hy - 7, 14, 14);
      }
      ctx.restore();
      return;
    }
  }

  // 3. Vector Path Editing Mode Overlay (Anchors + Bezier Handles)
  if (options.vectorEditState?.pathId) {
    const pathObj = getObjectRef(config, options.vectorEditState.pathId);
    if (pathObj && Array.isArray(pathObj.points)) {
      const pts = pathObj.points;
      ctx.save();
      ctx.strokeStyle = '#2563eb';
      ctx.lineWidth = 1.6;
      ctx.beginPath();
      if (pts.length > 0) ctx.moveTo(pts[0].x, pts[0].y);
      for (let i = 1; i < pts.length; i += 1) {
        const p0 = pts[i - 1], p1 = pts[i];
        if (p0.cpOut || p1.cpIn) {
          const c1 = p0.cpOut || p0, c2 = p1.cpIn || p1;
          ctx.bezierCurveTo(c1.x, c1.y, c2.x, c2.y, p1.x, p1.y);
        } else ctx.lineTo(p1.x, p1.y);
      }
      if (pathObj.closed && pts.length >= 3) ctx.closePath();
      ctx.stroke();

      pts.forEach((pt, idx) => {
        const isSel = idx === options.vectorEditState.selectedPointIdx;
        // Bezier handles
        for (const hKey of ['cpIn', 'cpOut']) {
          const cp = pt[hKey];
          if (!cp) continue;
          ctx.strokeStyle = '#38bdf8';
          ctx.lineWidth = 1.4;
          ctx.beginPath(); ctx.moveTo(pt.x, pt.y); ctx.lineTo(cp.x, cp.y); ctx.stroke();
          ctx.fillStyle = '#ffffff'; ctx.strokeStyle = '#0284c7'; ctx.lineWidth = 2;
          ctx.beginPath(); ctx.arc(cp.x, cp.y, 5.5, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
        }
        // Anchor point (circle for smooth, square for corner)
        ctx.fillStyle = isSel ? '#2563eb' : '#ffffff';
        ctx.strokeStyle = '#2563eb';
        ctx.lineWidth = 2.4;
        if (pt.type === 'smooth') {
          ctx.beginPath(); ctx.arc(pt.x, pt.y, 7, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
        } else {
          ctx.fillRect(pt.x - 6.5, pt.y - 6.5, 13, 13);
          ctx.strokeRect(pt.x - 6.5, pt.y - 6.5, 13, 13);
        }
      });
      ctx.restore();
      return;
    }
  }

  // 4. Draft Pen / Free Draw Preview
  if (options.draftPath && Array.isArray(options.draftPath.points) && options.draftPath.points.length > 0) {
    const pts = options.draftPath.points;
    ctx.save();
    ctx.strokeStyle = '#2563eb';
    ctx.lineWidth = 3;
    ctx.setLineDash([6, 4]);
    ctx.beginPath();
    ctx.moveTo(pts[0].x, pts[0].y);
    for (let i = 1; i < pts.length; i += 1) ctx.lineTo(pts[i].x, pts[i].y);
    ctx.stroke();
    ctx.setLineDash([]);
    for (const pt of pts) {
      ctx.fillStyle = '#ffffff'; ctx.strokeStyle = '#2563eb'; ctx.lineWidth = 2;
      ctx.beginPath(); ctx.arc(pt.x, pt.y, 5, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
    }
    ctx.restore();
  }

  // 5. Selection Bounding Box + 8 Resize Handles + Top Rotation Handle
  const activeSelIds = Array.isArray(options.selectedIds)
    ? options.selectedIds
    : (options.selectedIds instanceof Set ? [...options.selectedIds] : (options.selectedId ? [options.selectedId] : []));
  if (activeSelIds.length > 0) {
    const selBoxes = activeSelIds.map(id => hitBoxes.find(b => b.id === id)).filter(Boolean);
    const isMulti = selBoxes.length > 1;
    const allLocked = activeSelIds.every(id => Boolean(getObjectRef(config, id)?.locked));
    const groupBox = getCombinedBounds(selBoxes);

    for (const selBox of selBoxes) {
      const refLocked = Boolean(getObjectRef(config, selBox.id)?.locked);
      ctx.save();
      if (isMulti) {
        ctx.fillStyle = refLocked ? 'rgba(217, 119, 6, 0.06)' : 'rgba(37, 99, 235, 0.05)';
        ctx.fillRect(selBox.x, selBox.y, selBox.w, selBox.h);
      }
      ctx.strokeStyle = refLocked ? '#d97706' : '#2563eb';
      ctx.lineWidth = isMulti ? 1.8 : 2.4;
      if (refLocked) ctx.setLineDash([5, 4]);
      ctx.strokeRect(selBox.x, selBox.y, selBox.w, selBox.h);
      ctx.restore();
    }

    if (groupBox) {
      ctx.save();
      if (isMulti) {
        ctx.strokeStyle = allLocked ? '#d97706' : '#2563eb';
        ctx.lineWidth = 2.2;
        ctx.setLineDash([7, 5]);
        ctx.strokeRect(groupBox.x, groupBox.y, groupBox.w, groupBox.h);
        ctx.setLineDash([]);
      }
      if (!allLocked) {
        const handles = getSelectionHandles(groupBox);
        const rotH = handles.find(h => h.name === 'rotate');
        if (rotH) {
          ctx.strokeStyle = '#2563eb';
          ctx.lineWidth = 2;
          ctx.beginPath();
          ctx.moveTo(groupBox.x + groupBox.w / 2, groupBox.y);
          ctx.lineTo(rotH.x, rotH.y);
          ctx.stroke();
          ctx.fillStyle = '#ffffff';
          ctx.strokeStyle = '#2563eb';
          ctx.lineWidth = 2.4;
          ctx.beginPath();
          ctx.arc(rotH.x, rotH.y, 8, 0, Math.PI * 2);
          ctx.fill();
          ctx.stroke();
        }
        for (const h of handles) {
          if (h.name === 'rotate') continue;
          ctx.fillStyle = '#ffffff';
          ctx.strokeStyle = '#2563eb';
          ctx.lineWidth = 2.2;
          ctx.fillRect(h.x - 6, h.y - 6, 12, 12);
          ctx.strokeRect(h.x - 6, h.y - 6, 12, 12);
        }
      }
      ctx.restore();
    }
  }

  // 6. Marquee Selection Box
  if (options.marqueeRect) {
    const m = options.marqueeRect;
    const rx = Math.min(m.x1, m.x2);
    const ry = Math.min(m.y1, m.y2);
    const rw = Math.abs(m.x2 - m.x1);
    const rh = Math.abs(m.y2 - m.y1);
    ctx.save();
    ctx.fillStyle = 'rgba(37, 99, 235, 0.12)';
    ctx.strokeStyle = '#2563eb';
    ctx.lineWidth = 2;
    ctx.setLineDash([6, 4]);
    ctx.fillRect(rx, ry, rw, rh);
    ctx.strokeRect(rx, ry, rw, rh);
    ctx.restore();
  }
}
function drawRoundedRect(ctx, x, y, w, h, r) {
  const radius = Math.min(r, w / 2, h / 2);
  ctx.beginPath();
  ctx.moveTo(x + radius, y);
  ctx.arcTo(x + w, y, x + w, y + h, radius);
  ctx.arcTo(x + w, y + h, x, y + h, radius);
  ctx.arcTo(x, y + h, x, y, radius);
  ctx.arcTo(x, y, x + w, y, radius);
  ctx.closePath();
}

function drawGuillocheRosette(ctx, cx, cy, outerR, color) {
  ctx.save();
  ctx.translate(cx, cy);
  ctx.strokeStyle = color;
  ctx.globalAlpha = 0.055;
  ctx.lineWidth = 1.6;
  for (let i = 0; i < 18; i += 1) {
    ctx.rotate((Math.PI * 2) / 18);
    ctx.beginPath();
    ctx.ellipse(outerR * 0.42, 0, outerR * 0.46, outerR * 0.16, 0, 0, Math.PI * 2);
    ctx.stroke();
  }
  ctx.beginPath(); ctx.arc(0, 0, outerR * 0.72, 0, Math.PI * 2); ctx.stroke();
  ctx.beginPath(); ctx.arc(0, 0, outerR * 0.92, 0, Math.PI * 2); ctx.stroke();
  ctx.restore();
}

function drawFleuronOrnament(ctx, cx, cy, scale, primaryColor, goldColor) {
  ctx.save();
  ctx.translate(cx, cy);
  ctx.scale(scale, scale);
  for (const dir of [-1, 1]) {
    ctx.save();
    ctx.scale(dir, 1);
    const grad = ctx.createLinearGradient(0, -18, 95, 18);
    grad.addColorStop(0, goldColor);
    grad.addColorStop(0.5, '#fbbf24');
    grad.addColorStop(1, primaryColor);
    ctx.fillStyle = grad;
    ctx.beginPath();
    ctx.moveTo(14, 0); ctx.quadraticCurveTo(45, -24, 86, -6); ctx.quadraticCurveTo(48, 8, 14, 4); ctx.closePath(); ctx.fill();
    ctx.beginPath();
    ctx.moveTo(22, 6); ctx.quadraticCurveTo(50, 24, 76, 10); ctx.quadraticCurveTo(44, 10, 22, 6); ctx.closePath(); ctx.fill();
    ctx.beginPath();
    ctx.moveTo(96, 0); ctx.lineTo(106, -6); ctx.lineTo(116, 0); ctx.lineTo(106, 6); ctx.closePath(); ctx.fill();
    ctx.restore();
  }
  const cGrad = ctx.createLinearGradient(0, -34, 0, 22);
  cGrad.addColorStop(0, '#fde68a'); cGrad.addColorStop(0.5, goldColor); cGrad.addColorStop(1, primaryColor);
  ctx.fillStyle = cGrad;
  ctx.beginPath();
  ctx.moveTo(0, -34); ctx.quadraticCurveTo(18, -10, 12, 16); ctx.lineTo(0, 24); ctx.lineTo(-12, 16); ctx.quadraticCurveTo(-18, -10, 0, -34); ctx.closePath(); ctx.fill();
  ctx.restore();
}

function drawLaurelBranch(ctx, x, y, angleRad, scale, goldColor, accentColor) {
  ctx.save();
  ctx.translate(x, y);
  ctx.rotate(angleRad);
  ctx.scale(scale, scale);
  ctx.strokeStyle = goldColor;
  ctx.lineWidth = 3;
  ctx.beginPath(); ctx.moveTo(0, 0); ctx.quadraticCurveTo(55, -20, 120, -45); ctx.stroke();
  for (let i = 1; i <= 5; i += 1) {
    const t = i / 5.5;
    const bx = t * 115;
    const by = -t * 42;
    for (const side of [-1, 1]) {
      ctx.save();
      ctx.translate(bx, by);
      ctx.rotate(side * 0.65 - 0.35);
      const lGrad = ctx.createLinearGradient(0, 0, 26, 0);
      lGrad.addColorStop(0, accentColor); lGrad.addColorStop(0.5, '#fbbf24'); lGrad.addColorStop(1, goldColor);
      ctx.fillStyle = lGrad;
      ctx.beginPath(); ctx.ellipse(14, 0, 14, 5.5, 0, 0, Math.PI * 2); ctx.fill();
      ctx.restore();
    }
  }
  ctx.restore();
}

function drawBackgroundPattern(ctx, w, h, patternId, color, opacityPct = 10) {
  const alpha = Math.max(0.01, Math.min(0.45, (Number(opacityPct) || 10) / 100));
  if (patternId === 'none') return;
  ctx.save();
  if (patternId === 'guilloche') {
    ctx.globalAlpha = 1;
    drawGuillocheRosette(ctx, w / 2, h / 2 + 10, 355, color);
    if (alpha > 0.08) {
      ctx.save();
      ctx.globalAlpha = Math.min(0.35, alpha * 0.65);
      ctx.strokeStyle = color;
      ctx.lineWidth = 1.4;
      ctx.beginPath(); ctx.arc(w / 2, h / 2 + 10, 390, 0, Math.PI * 2); ctx.stroke();
      ctx.restore();
    }
  } else if (patternId === 'islamic-geo') {
    ctx.strokeStyle = color;
    ctx.globalAlpha = alpha * 0.7;
    ctx.lineWidth = 1.2;
    const step = 110;
    for (let y = 40; y < h; y += step) {
      for (let x = 40; x < w; x += step) {
        ctx.save();
        ctx.translate(x, y);
        ctx.strokeRect(-22, -22, 44, 44);
        ctx.rotate(Math.PI / 4);
        ctx.strokeRect(-22, -22, 44, 44);
        ctx.restore();
      }
    }
  } else if (patternId === 'sunburst') {
    ctx.save();
    ctx.translate(w / 2, h / 2);
    ctx.fillStyle = color;
    ctx.globalAlpha = alpha * 0.45;
    const rays = 36;
    const rMax = Math.hypot(w, h) * 0.65;
    for (let i = 0; i < rays; i += 2) {
      const a1 = (i / rays) * Math.PI * 2;
      const a2 = ((i + 0.9) / rays) * Math.PI * 2;
      ctx.beginPath();
      ctx.moveTo(0, 0);
      ctx.arc(0, 0, rMax, a1, a2);
      ctx.closePath();
      ctx.fill();
    }
    ctx.restore();
  } else if (patternId === 'dots-luxury') {
    ctx.fillStyle = color;
    ctx.globalAlpha = alpha * 0.85;
    const step = 46;
    for (let y = 30; y < h; y += step) {
      for (let x = 30; x < w; x += step) {
        ctx.beginPath();
        ctx.arc(x, y, 2.2, 0, Math.PI * 2);
        ctx.fill();
      }
    }
  } else if (patternId === 'diagonal-lines') {
    ctx.strokeStyle = color;
    ctx.globalAlpha = alpha * 0.55;
    ctx.lineWidth = 1.2;
    const step = 28;
    for (let x = -h; x < w + h; x += step) {
      ctx.beginPath();
      ctx.moveTo(x, 0);
      ctx.lineTo(x + h, h);
      ctx.stroke();
    }
  } else if (patternId === 'paper-grain') {
    ctx.strokeStyle = color;
    ctx.globalAlpha = alpha * 0.32;
    ctx.lineWidth = 1;
    for (let y = 12; y < h; y += 14) {
      ctx.beginPath(); ctx.moveTo(0, y); ctx.lineTo(w, y); ctx.stroke();
    }
    for (let x = 12; x < w; x += 18) {
      ctx.beginPath(); ctx.moveTo(x, 0); ctx.lineTo(x, h); ctx.stroke();
    }
  }
  ctx.restore();
}

function drawBackgroundLightingAndShimmer(ctx, w, h, config) {
  const glow = Math.max(0, Math.min(100, Number(config.bgLightGlow) || 0));
  const shimmer = Math.max(0, Math.min(100, Number(config.bgShimmer) || 0));
  const vignette = Math.max(0, Math.min(100, Number(config.bgVignette) || 0));
  const lightColor = config.bgLightColor || '#fffbeb';

  // 1. Cahaya / Spotlight Tengah
  if (glow > 0) {
    ctx.save();
    const alpha = (glow / 100) * 0.58;
    const rg = ctx.createRadialGradient(w * 0.5, h * 0.42, 20, w * 0.5, h * 0.45, Math.max(w, h) * 0.52);
    rg.addColorStop(0, lightColor);
    rg.addColorStop(0.55, lightColor);
    rg.addColorStop(1, 'rgba(255,255,255,0)');
    ctx.globalAlpha = alpha;
    ctx.fillStyle = rg;
    ctx.fillRect(0, 0, w, h);
    ctx.restore();
  }

  // 2. Kilau Sutra Diagonal + Sparkle Bintang Halus
  if (shimmer > 0) {
    ctx.save();
    const sRatio = shimmer / 100;
    const sheen = ctx.createLinearGradient(0, 0, w, h);
    sheen.addColorStop(0, 'rgba(255,255,255,0)');
    sheen.addColorStop(0.28, `rgba(255,250,230,${(0.22 * sRatio).toFixed(3)})`);
    sheen.addColorStop(0.46, 'rgba(255,255,255,0)');
    sheen.addColorStop(0.68, `rgba(254,240,138,${(0.2 * sRatio).toFixed(3)})`);
    sheen.addColorStop(1, 'rgba(255,255,255,0)');
    ctx.fillStyle = sheen;
    ctx.fillRect(0, 0, w, h);

    // Kilau bintik bintang 4-sudut deterministik di area tepi/sudut (tidak menutupi teks utama)
    const glints = [
      [0.12, 0.14, 18], [0.88, 0.15, 16], [0.16, 0.86, 15], [0.84, 0.82, 14],
      [0.28, 0.11, 11], [0.73, 0.12, 12], [0.09, 0.46, 12], [0.91, 0.48, 12],
      [0.34, 0.9, 10], [0.66, 0.9, 10], [0.22, 0.28, 9], [0.79, 0.29, 9]
    ];
    for (const [gx, gy, r] of glints) {
      const px = gx * w;
      const py = gy * h;
      const rad = r * (0.65 + sRatio * 0.7);
      ctx.save();
      ctx.translate(px, py);
      ctx.globalAlpha = Math.min(0.9, 0.25 + sRatio * 0.65);
      const sg = ctx.createRadialGradient(0, 0, 1, 0, 0, rad * 1.4);
      sg.addColorStop(0, '#ffffff');
      sg.addColorStop(0.4, '#fef08a');
      sg.addColorStop(1, 'rgba(254,240,138,0)');
      ctx.fillStyle = sg;
      ctx.beginPath(); ctx.arc(0, 0, rad * 1.4, 0, Math.PI * 2); ctx.fill();
      ctx.fillStyle = '#ffffff';
      ctx.beginPath();
      ctx.moveTo(0, -rad); ctx.quadraticCurveTo(2, -2, rad, 0);
      ctx.quadraticCurveTo(2, 2, 0, rad); ctx.quadraticCurveTo(-2, 2, -rad, 0);
      ctx.quadraticCurveTo(-2, -2, 0, -rad); ctx.closePath();
      ctx.fill();
      ctx.restore();
    }
    ctx.restore();
  }

  // 3. Vignette Tepi (Kedalaman Sinematik)
  if (vignette > 0) {
    ctx.save();
    const vAlpha = (vignette / 100) * 0.52;
    const vg = ctx.createRadialGradient(w / 2, h / 2, Math.min(w, h) * 0.28, w / 2, h / 2, Math.hypot(w, h) * 0.56);
    vg.addColorStop(0, 'rgba(15, 23, 42, 0)');
    vg.addColorStop(1, `rgba(15, 23, 42, ${vAlpha.toFixed(3)})`);
    ctx.fillStyle = vg;
    ctx.fillRect(0, 0, w, h);
    ctx.restore();
  }
}

function fillBaseBackground(ctx, w, h, config, tpl) {
  const mode = config.bgMode || 'solid';
  const c1 = config.bgColor1 || tpl.bgColor || '#ffffff';
  const c2 = config.bgColor2 || '#fef3c7';
  const c3 = config.bgColor3 || c1;
  const angleRad = (((Number(config.bgAngle) || 135) - 90) * Math.PI) / 180;

  ctx.save();
  const bright = Math.max(50, Math.min(150, Number(config.bgBrightness) || 100));
  const contr = Math.max(60, Math.min(150, Number(config.bgContrast) || 100));
  if ((bright !== 100 || contr !== 100) && 'filter' in ctx) {
    ctx.filter = `brightness(${bright}%) contrast(${contr}%)`;
  }

  if (mode === 'linear') {
    const dx = Math.cos(angleRad) * w * 0.6;
    const dy = Math.sin(angleRad) * h * 0.6;
    const g = ctx.createLinearGradient(w / 2 - dx, h / 2 - dy, w / 2 + dx, h / 2 + dy);
    g.addColorStop(0, c1);
    g.addColorStop(0.5, c2);
    g.addColorStop(1, c3);
    ctx.fillStyle = g;
  } else if (mode === 'radial') {
    const g = ctx.createRadialGradient(w / 2, h / 2, 40, w / 2, h / 2, Math.hypot(w, h) * 0.56);
    g.addColorStop(0, c1);
    g.addColorStop(0.58, c2);
    g.addColorStop(1, c3);
    ctx.fillStyle = g;
  } else if (mode === 'silk') {
    const dx = Math.cos(angleRad) * w * 0.65;
    const dy = Math.sin(angleRad) * h * 0.65;
    const g = ctx.createLinearGradient(w / 2 - dx, h / 2 - dy, w / 2 + dx, h / 2 + dy);
    g.addColorStop(0, c1);
    g.addColorStop(0.24, c2);
    g.addColorStop(0.5, c3);
    g.addColorStop(0.76, c2);
    g.addColorStop(1, c1);
    ctx.fillStyle = g;
  } else {
    ctx.fillStyle = c1;
  }
  ctx.fillRect(0, 0, w, h);
  ctx.restore();
}

function resolveFramePaint(ctx, w, h, config, accent, secondary) {
  const finish = config.frameFinish || 'solid';
  const c3 = config.frameColor3 || '#fef08a';
  const mk = (stops) => {
    const g = ctx.createLinearGradient(0, 0, w, h);
    stops.forEach(([p, c]) => g.addColorStop(p, c));
    return g;
  };
  if (finish === 'gold-metallic') return mk([[0, '#78350f'], [0.18, '#f59e0b'], [0.4, '#fef9c3'], [0.58, '#b45309'], [0.8, '#fde047'], [1, '#78350f']]);
  if (finish === 'gold-champagne') return mk([[0, '#a16207'], [0.25, '#fde68a'], [0.5, '#fffbeb'], [0.75, '#eab308'], [1, '#854d0e']]);
  if (finish === 'bronze-antique') return mk([[0, '#451a03'], [0.24, '#92400e'], [0.48, '#fcd34d'], [0.72, '#78350f'], [1, '#3b1506']]);
  if (finish === 'silver-metallic') return mk([[0, '#334155'], [0.24, '#cbd5e1'], [0.48, '#ffffff'], [0.7, '#64748b'], [1, '#e2e8f0']]);
  if (finish === 'chrome-mirror') return mk([[0, '#0f172a'], [0.16, '#e2e8f0'], [0.3, '#475569'], [0.5, '#ffffff'], [0.68, '#334155'], [0.84, '#f8fafc'], [1, '#1e293b']]);
  if (finish === 'rose-gold') return mk([[0, '#881337'], [0.25, '#fb7185'], [0.5, '#ffe4e6'], [0.76, '#be123c'], [1, '#fda4af']]);
  if (finish === 'emerald-metallic') return mk([[0, '#064e3b'], [0.25, '#10b981'], [0.5, '#a7f3d0'], [0.76, '#047857'], [1, '#34d399']]);
  if (finish === 'sapphire-metallic') return mk([[0, '#0f172a'], [0.24, '#1d4ed8'], [0.5, '#93c5fd'], [0.76, '#1e3a8a'], [1, '#3b82f6']]);
  if (finish === 'ruby-metallic') return mk([[0, '#4c0519'], [0.26, '#be123c'], [0.5, '#fda4af'], [0.76, '#881337'], [1, '#e11d48']]);
  if (finish === 'obsidian-gold') return mk([[0, '#09090b'], [0.22, '#27272a'], [0.46, '#fde047'], [0.54, '#18181b'], [0.8, '#3f3f46'], [1, '#09090b']]);
  if (finish === 'pearl-iridescent') return mk([[0, '#e2e8f0'], [0.25, '#fef3c7'], [0.5, '#ffffff'], [0.75, '#dbeafe'], [1, '#f1f5f9']]);
  if (finish === 'royal-copper') return mk([[0, '#431407'], [0.25, '#c2410c'], [0.5, '#fed7aa'], [0.75, '#9a3412'], [1, '#ea580c']]);
  if (finish === 'gradient') return mk([[0, accent], [0.5, secondary], [1, c3]]);
  return accent;
}

function drawFrameTextureAndLighting(ctx, w, h, config, inset, lw, radius, secondary) {
  const tex = config.frameTexture || 'none';
  const glow = Math.max(0, Math.min(100, Number(config.frameGlow) || 0));
  const sheen = Math.max(0, Math.min(100, Number(config.frameSheen) || 0));
  const glowColor = config.frameGlowColor || '#fde68a';
  const rx = inset;
  const ry = inset;
  const rw = w - inset * 2;
  const rh = h - inset * 2;

  const traceRect = (x, y, ww, hh, rr) => {
    if (rr > 1) drawRoundedRect(ctx, x, y, ww, hh, rr);
    else { ctx.beginPath(); ctx.rect(x, y, ww, hh); }
  };

  // 1. Pencahayaan / Aura Glow Bingkai
  if (glow > 0) {
    ctx.save();
    ctx.shadowColor = glowColor;
    ctx.shadowBlur = 10 + (glow / 100) * 34;
    ctx.strokeStyle = glowColor;
    ctx.globalAlpha = Math.min(0.85, 0.2 + (glow / 100) * 0.55);
    ctx.lineWidth = Math.max(2, lw * 0.34);
    traceRect(rx, ry, rw, rh, radius);
    ctx.stroke();
    ctx.restore();
  }

  // 2. 12 Serat & Tekstur Bingkai
  if (tex === 'brushed') {
    ctx.save();
    ctx.strokeStyle = 'rgba(255,255,255,0.46)';
    ctx.lineWidth = 1.2;
    traceRect(rx - lw * 0.26, ry - lw * 0.26, rw + lw * 0.52, rh + lw * 0.52, Math.max(0, radius));
    ctx.stroke();
    ctx.strokeStyle = 'rgba(15,23,42,0.24)';
    traceRect(rx + lw * 0.26, ry + lw * 0.26, rw - lw * 0.52, rh - lw * 0.52, Math.max(0, radius - 2));
    ctx.stroke();
    ctx.restore();
  } else if (tex === 'engraved') {
    ctx.save();
    ctx.strokeStyle = 'rgba(255,251,235,0.78)';
    ctx.lineWidth = Math.max(1.5, lw * 0.16);
    ctx.setLineDash([14, 7, 4, 7]);
    traceRect(rx, ry, rw, rh, radius);
    ctx.stroke();
    ctx.restore();
  } else if (tex === 'dotted') {
    ctx.save();
    ctx.fillStyle = '#fffbeb';
    ctx.strokeStyle = secondary;
    ctx.lineWidth = 1;
    const step = 26;
    const dotR = Math.max(2.2, Math.min(4.2, lw * 0.18));
    for (let x = rx + 20; x <= rx + rw - 20; x += step) {
      ctx.beginPath(); ctx.arc(x, ry, dotR, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
      ctx.beginPath(); ctx.arc(x, ry + rh, dotR, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
    }
    for (let y = ry + 20; y <= ry + rh - 20; y += step) {
      ctx.beginPath(); ctx.arc(rx, y, dotR, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
      ctx.beginPath(); ctx.arc(rx + rw, y, dotR, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
    }
    ctx.restore();
  } else if (tex === 'weave') {
    ctx.save();
    ctx.strokeStyle = 'rgba(255,255,255,0.52)';
    ctx.lineWidth = 1.6;
    const half = Math.max(4, lw * 0.35);
    const step = 18;
    for (let x = rx + 8; x < rx + rw - 8; x += step) {
      ctx.beginPath(); ctx.moveTo(x - half, ry - half); ctx.lineTo(x + half, ry + half); ctx.stroke();
      ctx.beginPath(); ctx.moveTo(x - half, ry + rh - half); ctx.lineTo(x + half, ry + rh + half); ctx.stroke();
    }
    for (let y = ry + 8; y < ry + rh - 8; y += step) {
      ctx.beginPath(); ctx.moveTo(rx - half, y - half); ctx.lineTo(rx + half, y + half); ctx.stroke();
      ctx.beginPath(); ctx.moveTo(rx + rw - half, y - half); ctx.lineTo(rx + rw + half, y + half); ctx.stroke();
    }
    ctx.restore();
  } else if (tex === 'diamond-mesh') {
    ctx.save();
    ctx.strokeStyle = 'rgba(255,251,235,0.55)';
    ctx.lineWidth = 1.4;
    const half = Math.max(4, lw * 0.32);
    const step = 22;
    for (let x = rx + 14; x < rx + rw - 14; x += step) {
      for (const y0 of [ry, ry + rh]) {
        ctx.beginPath();
        ctx.moveTo(x, y0 - half); ctx.lineTo(x + half, y0); ctx.lineTo(x, y0 + half); ctx.lineTo(x - half, y0);
        ctx.closePath(); ctx.stroke();
      }
    }
    for (let y = ry + 14; y < ry + rh - 14; y += step) {
      for (const x0 of [rx, rx + rw]) {
        ctx.beginPath();
        ctx.moveTo(x0, y - half); ctx.lineTo(x0 + half, y); ctx.lineTo(x0, y + half); ctx.lineTo(x0 - half, y);
        ctx.closePath(); ctx.stroke();
      }
    }
    ctx.restore();
  } else if (tex === 'wood-grain') {
    ctx.save();
    for (let i = -2; i <= 2; i += 1) {
      const off = i * (lw * 0.14);
      ctx.strokeStyle = i % 2 === 0 ? 'rgba(255,235,200,0.28)' : 'rgba(30,10,0,0.34)';
      ctx.lineWidth = 1.4;
      traceRect(rx + off, ry + off, rw - off * 2, rh - off * 2, Math.max(0, radius));
      ctx.stroke();
    }
    ctx.restore();
  } else if (tex === 'stitch-gold') {
    ctx.save();
    ctx.strokeStyle = '#fef08a';
    ctx.lineWidth = 1.8;
    ctx.setLineDash([8, 6]);
    traceRect(rx, ry, rw, rh, radius);
    ctx.stroke();
    ctx.restore();
  } else if (tex === 'scallop-lace') {
    ctx.save();
    ctx.strokeStyle = 'rgba(255,255,255,0.68)';
    ctx.lineWidth = 1.8;
    const r = Math.max(5, lw * 0.32);
    const step = r * 2.1;
    for (let x = rx + r; x < rx + rw - r; x += step) {
      ctx.beginPath(); ctx.arc(x, ry + lw * 0.45, r, 0, Math.PI); ctx.stroke();
      ctx.beginPath(); ctx.arc(x, ry + rh - lw * 0.45, r, Math.PI, Math.PI * 2); ctx.stroke();
    }
    for (let y = ry + r; y < ry + rh - r; y += step) {
      ctx.beginPath(); ctx.arc(rx + lw * 0.45, y, r, -Math.PI / 2, Math.PI / 2); ctx.stroke();
      ctx.beginPath(); ctx.arc(rx + rw - lw * 0.45, y, r, Math.PI / 2, Math.PI * 1.5); ctx.stroke();
    }
    ctx.restore();
  } else if (tex === 'fluted-3d') {
    ctx.save();
    for (const [f, col] of [[-0.32, 'rgba(255,255,255,0.65)'], [-0.1, 'rgba(15,23,42,0.28)'], [0.1, 'rgba(255,255,255,0.52)'], [0.32, 'rgba(15,23,42,0.34)']]) {
      const off = lw * f;
      ctx.strokeStyle = col;
      ctx.lineWidth = Math.max(1.2, lw * 0.09);
      traceRect(rx + off, ry + off, rw - off * 2, rh - off * 2, Math.max(0, radius));
      ctx.stroke();
    }
    ctx.restore();
  } else if (tex === 'guilloche-band') {
    ctx.save();
    ctx.strokeStyle = 'rgba(255,251,235,0.65)';
    ctx.lineWidth = 1.4;
    const amp = Math.max(3, lw * 0.24);
    const step = 12;
    for (const y0 of [ry, ry + rh]) {
      ctx.beginPath();
      for (let x = rx; x <= rx + rw; x += step) {
        const yy = y0 + Math.sin((x - rx) * 0.14) * amp;
        if (x === rx) ctx.moveTo(x, yy); else ctx.lineTo(x, yy);
      }
      ctx.stroke();
    }
    for (const x0 of [rx, rx + rw]) {
      ctx.beginPath();
      for (let y = ry; y <= ry + rh; y += step) {
        const xx = x0 + Math.sin((y - ry) * 0.14) * amp;
        if (y === ry) ctx.moveTo(xx, y); else ctx.lineTo(xx, y);
      }
      ctx.stroke();
    }
    ctx.restore();
  } else if (tex === 'star-studs') {
    ctx.save();
    ctx.fillStyle = '#fffbeb';
    const step = 56;
    const drawMiniStar = (cx, cy, r) => {
      ctx.beginPath();
      ctx.moveTo(cx, cy - r); ctx.lineTo(cx + r * 0.35, cy - r * 0.35); ctx.lineTo(cx + r, cy);
      ctx.lineTo(cx + r * 0.35, cy + r * 0.35); ctx.lineTo(cx, cy + r); ctx.lineTo(cx - r * 0.35, cy + r * 0.35);
      ctx.lineTo(cx - r, cy); ctx.lineTo(cx - r * 0.35, cy - r * 0.35); ctx.closePath(); ctx.fill();
    };
    const sr = Math.max(4, Math.min(7, lw * 0.28));
    for (let x = rx + 36; x <= rx + rw - 36; x += step) {
      drawMiniStar(x, ry, sr);
      drawMiniStar(x, ry + rh, sr);
    }
    for (let y = ry + 36; y <= ry + rh - 36; y += step) {
      drawMiniStar(rx, y, sr);
      drawMiniStar(rx + rw, y, sr);
    }
    ctx.restore();
  }

  // 3. Kilau Metalik & Sparkle pada Sudut Bingkai
  if (sheen > 0) {
    ctx.save();
    const sRatio = sheen / 100;
    const sg = ctx.createLinearGradient(0, 0, w, h);
    sg.addColorStop(0, 'rgba(255,255,255,0)');
    sg.addColorStop(0.22, `rgba(255,255,255,${(0.75 * sRatio).toFixed(2)})`);
    sg.addColorStop(0.32, 'rgba(255,255,255,0)');
    sg.addColorStop(0.68, `rgba(254,249,195,${(0.7 * sRatio).toFixed(2)})`);
    sg.addColorStop(0.78, 'rgba(255,255,255,0)');
    ctx.strokeStyle = sg;
    ctx.lineWidth = Math.max(3, lw * 0.55);
    traceRect(rx, ry, rw, rh, radius);
    ctx.stroke();

    const corners = [[rx, ry], [rx + rw, ry], [rx, ry + rh], [rx + rw, ry + rh]];
    for (const [cx, cy] of corners) {
      const r = 14 + sRatio * 18;
      ctx.save();
      ctx.translate(cx, cy);
      ctx.globalAlpha = Math.min(0.95, 0.35 + sRatio * 0.6);
      const rg = ctx.createRadialGradient(0, 0, 1, 0, 0, r * 1.4);
      rg.addColorStop(0, '#ffffff');
      rg.addColorStop(0.4, '#fef08a');
      rg.addColorStop(1, 'rgba(254,240,138,0)');
      ctx.fillStyle = rg;
      ctx.beginPath(); ctx.arc(0, 0, r * 1.4, 0, Math.PI * 2); ctx.fill();
      ctx.fillStyle = '#ffffff';
      ctx.beginPath();
      ctx.moveTo(0, -r); ctx.quadraticCurveTo(2.5, -2.5, r, 0);
      ctx.quadraticCurveTo(2.5, 2.5, 0, r); ctx.quadraticCurveTo(-2.5, 2.5, -r, 0);
      ctx.quadraticCurveTo(-2.5, -2.5, 0, -r); ctx.closePath();
      ctx.fill();
      ctx.restore();
    }
    ctx.restore();
  }
}

function drawMitered3DBevelFrame(ctx, w, h, inset, thickness, framePaint, secondary) {
  const x0 = inset - thickness / 2;
  const y0 = inset - thickness / 2;
  const x1 = w - x0;
  const y1 = h - y0;
  const ix0 = x0 + thickness;
  const iy0 = y0 + thickness;
  const ix1 = x1 - thickness;
  const iy1 = y1 - thickness;

  // Base metallic fill
  ctx.fillStyle = framePaint;
  ctx.beginPath();
  ctx.rect(x0, y0, x1 - x0, y1 - y0);
  ctx.rect(ix1, iy0, -(ix1 - ix0), iy1 - iy0);
  ctx.fill('evenodd');

  // 4 Mitered 3D Bevel Facets (atas terang, kiri sedang-terang, kanan gelap, bawah paling gelap)
  const facet = (pts, fill) => {
    ctx.fillStyle = fill;
    ctx.beginPath();
    ctx.moveTo(pts[0][0], pts[0][1]);
    for (let i = 1; i < pts.length; i += 1) ctx.lineTo(pts[i][0], pts[i][1]);
    ctx.closePath();
    ctx.fill();
  };
  facet([[x0, y0], [x1, y0], [ix1, iy0], [ix0, iy0]], 'rgba(255, 255, 255, 0.34)');
  facet([[x0, y0], [ix0, iy0], [ix0, iy1], [x0, y1]], 'rgba(255, 255, 255, 0.16)');
  facet([[x1, y0], [x1, y1], [ix1, iy1], [ix1, iy0]], 'rgba(15, 23, 42, 0.24)');
  facet([[x0, y1], [ix0, iy1], [ix1, iy1], [x1, y1]], 'rgba(15, 23, 42, 0.38)');

  // Crisp inner & outer specular ridge lines
  ctx.strokeStyle = 'rgba(255,255,255,0.65)';
  ctx.lineWidth = 2;
  ctx.strokeRect(x0 + 1, y0 + 1, x1 - x0 - 2, y1 - y0 - 2);
  ctx.strokeStyle = secondary;
  ctx.lineWidth = 2.4;
  ctx.strokeRect(ix0 - 1, iy0 - 1, ix1 - ix0 + 2, iy1 - iy0 + 2);
}

function drawCustomFrameStyle(ctx, w, h, config, tpl) {
  const style = config.frameStyle || 'auto';
  if (style === 'none') return;

  const accent = config.accentColor || tpl.accentColor;
  const secondary = config.secondaryColor || tpl.secondaryColor;
  const framePaint = resolveFramePaint(ctx, w, h, config, accent, secondary);
  const inset = Math.max(16, Math.min(92, Number(config.frameInset) || 38));
  const lw = Math.max(4, Math.min(44, Number(config.frameWidth) || 16));
  const rad = Math.max(0, Math.min(54, Number(config.frameRadius) || 0));
  const shadowPct = Math.max(0, Math.min(100, Number(config.frameShadow) || 0));
  const showOrn = config.frameOrnaments !== false;

  const applyShadow = () => {
    if (shadowPct > 0) {
      ctx.shadowColor = `rgba(15, 23, 42, ${(0.16 + (shadowPct / 100) * 0.42).toFixed(2)})`;
      ctx.shadowBlur = 8 + (shadowPct / 100) * 24;
      ctx.shadowOffsetX = 1 + (shadowPct / 100) * 4;
      ctx.shadowOffsetY = 3 + (shadowPct / 100) * 10;
    }
  };

  const traceRect = (x, y, ww, hh, rr) => {
    if (rr > 1) drawRoundedRect(ctx, x, y, ww, hh, rr);
    else { ctx.beginPath(); ctx.rect(x, y, ww, hh); }
  };

  ctx.save();
  applyShadow();

  if (style === 'bevel-3d') {
    const thick = Math.max(16, lw * 1.15);
    drawMitered3DBevelFrame(ctx, w, h, inset, thick, framePaint, secondary);
    ctx.shadowColor = 'transparent';
    const in2 = inset + thick * 0.65 + 10;
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.5;
    ctx.strokeRect(in2, in2, w - in2 * 2, h - in2 * 2);
    if (showOrn) {
      drawFleuronOrnament(ctx, w / 2, in2 + 18, 1.05, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - in2 - 18, 1.05, accent, secondary);
    }
  } else if (style === 'double-3d') {
    const thick = Math.max(14, lw);
    drawMitered3DBevelFrame(ctx, w, h, inset, thick, framePaint, secondary);
    ctx.shadowColor = 'transparent';
    const innerInset = inset + thick + 12;
    drawMitered3DBevelFrame(ctx, w, h, innerInset, Math.max(8, thick * 0.45), secondary, accent);
    if (showOrn) {
      drawFleuronOrnament(ctx, w / 2, innerInset + 22, 1.0, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - innerInset - 22, 1.0, accent, secondary);
    }
  } else if (style === 'classic-double') {
    ctx.strokeStyle = framePaint; ctx.lineWidth = lw;
    traceRect(inset, inset, w - inset * 2, h - inset * 2, rad); ctx.stroke();
    ctx.shadowColor = 'transparent';
    const in2 = inset + lw * 0.95 + 6;
    ctx.strokeStyle = secondary; ctx.lineWidth = Math.max(2, lw * 0.24);
    traceRect(in2, in2, w - in2 * 2, h - in2 * 2, Math.max(0, rad - 6)); ctx.stroke();
    const in3 = in2 + 10;
    ctx.strokeStyle = accent; ctx.lineWidth = 1.5;
    traceRect(in3, in3, w - in3 * 2, h - in3 * 2, Math.max(0, rad - 10)); ctx.stroke();
    if (showOrn) {
      drawFleuronOrnament(ctx, w / 2, inset + lw + 18, 0.95, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - inset - lw - 18, 0.95, accent, secondary);
    }
  } else if (style === 'royal-bevel') {
    const drawOcta = (ins, bev, stroke, widthPx) => {
      ctx.strokeStyle = stroke; ctx.lineWidth = widthPx;
      ctx.beginPath();
      ctx.moveTo(ins + bev, ins); ctx.lineTo(w - ins - bev, ins);
      ctx.lineTo(w - ins, ins + bev); ctx.lineTo(w - ins, h - ins - bev);
      ctx.lineTo(w - ins - bev, h - ins); ctx.lineTo(ins + bev, h - ins);
      ctx.lineTo(ins, h - ins - bev); ctx.lineTo(ins, ins + bev);
      ctx.closePath(); ctx.stroke();
    };
    drawOcta(inset, 78, framePaint, lw);
    ctx.shadowColor = 'transparent';
    drawOcta(inset + lw + 8, 70, secondary, Math.max(2.5, lw * 0.25));
    drawOcta(inset + lw + 18, 64, accent, 1.5);
    if (showOrn) {
      drawFleuronOrnament(ctx, w / 2, inset + lw + 16, 1.1, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - inset - lw - 16, 1.1, accent, secondary);
      drawLaurelBranch(ctx, w - 160, inset + 52, 0.45, 0.85, '#fef08a', secondary);
      drawLaurelBranch(ctx, 160, h - inset - 52, -2.68, 0.85, '#fef08a', secondary);
    }
  } else if (style === 'luxury-ribbon') {
    const drawWave = (isTL) => {
      ctx.save();
      if (!isTL) { ctx.translate(w, h); ctx.rotate(Math.PI); }
      ctx.fillStyle = framePaint;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(410, 0); ctx.quadraticCurveTo(175, 110, 0, 330); ctx.closePath(); ctx.fill();
      ctx.strokeStyle = secondary; ctx.lineWidth = Math.max(8, lw * 0.85);
      ctx.beginPath(); ctx.moveTo(426, 0); ctx.quadraticCurveTo(188, 120, 0, 352); ctx.stroke();
      ctx.restore();
    };
    drawWave(true); drawWave(false);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = Math.max(3, lw * 0.3);
    traceRect(inset, inset, w - inset * 2, h - inset * 2, rad); ctx.stroke();
    ctx.strokeStyle = accent; ctx.lineWidth = 1.6;
    traceRect(inset + 14, inset + 14, w - (inset + 14) * 2, h - (inset + 14) * 2, Math.max(0, rad - 4)); ctx.stroke();
    if (showOrn) drawFleuronOrnament(ctx, w / 2, inset + 26, 0.95, accent, secondary);
  } else if (style === 'islamic-ornate') {
    ctx.strokeStyle = framePaint; ctx.lineWidth = lw;
    traceRect(inset, inset, w - inset * 2, h - inset * 2, rad); ctx.stroke();
    ctx.shadowColor = 'transparent';
    const in2 = inset + lw + 6;
    ctx.strokeStyle = secondary; ctx.lineWidth = 3;
    traceRect(in2, in2, w - in2 * 2, h - in2 * 2, Math.max(0, rad - 4)); ctx.stroke();
    if (showOrn) {
      for (const [cx, cy] of [[in2 + 26, in2 + 26], [w - in2 - 26, in2 + 26], [in2 + 26, h - in2 - 26], [w - in2 - 26, h - in2 - 26]]) {
        ctx.save(); ctx.translate(cx, cy);
        ctx.strokeStyle = secondary; ctx.lineWidth = 2.5;
        ctx.strokeRect(-14, -14, 28, 28);
        ctx.rotate(Math.PI / 4);
        ctx.strokeRect(-14, -14, 28, 28);
        ctx.restore();
      }
      drawFleuronOrnament(ctx, w / 2, in2 + 22, 1.0, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - in2 - 22, 1.0, accent, secondary);
    }
  } else if (style === 'baroque-gold') {
    ctx.strokeStyle = framePaint; ctx.lineWidth = lw;
    traceRect(inset, inset, w - inset * 2, h - inset * 2, 0); ctx.stroke();
    ctx.shadowColor = 'transparent';
    const in2 = inset + lw + 8;
    ctx.strokeStyle = secondary; ctx.lineWidth = 3.5;
    traceRect(in2, in2, w - in2 * 2, h - in2 * 2, 0); ctx.stroke();
    if (showOrn) {
      const cs = 56;
      for (const [cx, cy, sx, sy] of [[in2, in2, 1, 1], [w - in2, in2, -1, 1], [in2, h - in2, 1, -1], [w - in2, h - in2, -1, -1]]) {
        ctx.save(); ctx.translate(cx, cy); ctx.scale(sx, sy);
        ctx.strokeStyle = framePaint; ctx.lineWidth = 5;
        ctx.beginPath(); ctx.moveTo(0, cs); ctx.quadraticCurveTo(cs * 0.45, cs * 0.45, cs, 0); ctx.stroke();
        ctx.fillStyle = secondary;
        ctx.beginPath(); ctx.arc(16, 16, 7, 0, Math.PI * 2); ctx.fill();
        ctx.restore();
      }
      drawFleuronOrnament(ctx, w / 2, in2 + 20, 1.15, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - in2 - 20, 1.15, accent, secondary);
    }
  } else if (style === 'art-deco') {
    ctx.strokeStyle = framePaint; ctx.lineWidth = lw * 0.85;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 3;
    ctx.strokeRect(inset + 14, inset + 14, w - (inset + 14) * 2, h - (inset + 14) * 2);
    ctx.strokeStyle = framePaint; ctx.lineWidth = 2;
    ctx.strokeRect(inset + 26, inset + 26, w - (inset + 26) * 2, h - (inset + 26) * 2);
    for (const [cx, cy, sx, sy] of [[inset, inset, 1, 1], [w - inset, inset, -1, 1], [inset, h - inset, 1, -1], [w - inset, h - inset, -1, -1]]) {
      ctx.save(); ctx.translate(cx, cy); ctx.scale(sx, sy);
      ctx.strokeStyle = secondary; ctx.lineWidth = 3.5;
      ctx.strokeRect(0, 0, 74, 74);
      ctx.strokeRect(14, 14, 46, 46);
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(74, 74); ctx.stroke();
      ctx.restore();
    }
  } else if (style === 'laurel-arch') {
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(6, lw * 0.75);
    traceRect(inset, inset, w - inset * 2, h - inset * 2, rad); ctx.stroke();
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.5;
    traceRect(inset + 14, inset + 14, w - (inset + 14) * 2, h - (inset + 14) * 2, Math.max(0, rad - 4)); ctx.stroke();
    if (showOrn) {
      drawLaurelBranch(ctx, inset + 90, inset + 82, 0.35, 1.05, '#fef08a', secondary);
      drawLaurelBranch(ctx, w - inset - 90, inset + 82, Math.PI - 0.35, 1.05, '#fef08a', secondary);
      drawLaurelBranch(ctx, inset + 90, h - inset - 82, -0.35, 1.05, '#fef08a', secondary);
      drawLaurelBranch(ctx, w - inset - 90, h - inset - 82, Math.PI + 0.35, 1.05, '#fef08a', secondary);
      drawFleuronOrnament(ctx, w / 2, inset + 24, 1.1, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - inset - 24, 1.1, accent, secondary);
    }
  } else if (style === 'diamond-corner') {
    drawMitered3DBevelFrame(ctx, w, h, inset, Math.max(12, lw * 0.85), framePaint, secondary);
    ctx.shadowColor = 'transparent';
    const in2 = inset + lw + 10;
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.5;
    ctx.strokeRect(in2, in2, w - in2 * 2, h - in2 * 2);
    for (const [cx, cy] of [[inset, inset], [w - inset, inset], [inset, h - inset], [w - inset, h - inset]]) {
      ctx.save(); ctx.translate(cx, cy);
      ctx.fillStyle = framePaint; ctx.strokeStyle = '#fffbeb'; ctx.lineWidth = 3;
      ctx.beginPath(); ctx.moveTo(0, -28); ctx.lineTo(28, 0); ctx.lineTo(0, 28); ctx.lineTo(-28, 0); ctx.closePath();
      ctx.fill(); ctx.stroke();
      ctx.fillStyle = '#fffbeb';
      ctx.beginPath(); ctx.moveTo(0, -12); ctx.lineTo(12, 0); ctx.lineTo(0, 12); ctx.lineTo(-12, 0); ctx.closePath();
      ctx.fill();
      ctx.restore();
    }
  } else if (style === 'wave-modern') {
    const drawWaveEdge = (flip) => {
      ctx.save();
      if (flip) { ctx.translate(w, h); ctx.rotate(Math.PI); }
      ctx.fillStyle = framePaint;
      ctx.beginPath();
      ctx.moveTo(0, 0); ctx.lineTo(w * 0.42, 0);
      ctx.bezierCurveTo(w * 0.28, h * 0.12, w * 0.14, h * 0.1, 0, h * 0.36);
      ctx.closePath(); ctx.fill();
      ctx.fillStyle = secondary; ctx.globalAlpha = 0.85;
      ctx.beginPath();
      ctx.moveTo(0, 0); ctx.lineTo(w * 0.32, 0);
      ctx.bezierCurveTo(w * 0.2, h * 0.08, w * 0.09, h * 0.09, 0, h * 0.24);
      ctx.closePath(); ctx.fill();
      ctx.restore();
    };
    drawWaveEdge(false); drawWaveEdge(true);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.5;
    traceRect(inset, inset, w - inset * 2, h - inset * 2, Math.max(8, rad)); ctx.stroke();
  } else if (style === 'greek-key') {
    ctx.strokeStyle = framePaint; ctx.lineWidth = lw * 0.85;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.5;
    ctx.strokeRect(inset + 18, inset + 18, w - (inset + 18) * 2, h - (inset + 18) * 2);
    for (const [cx, cy, sx, sy] of [[inset + 6, inset + 6, 1, 1], [w - inset - 6, inset + 6, -1, 1], [inset + 6, h - inset - 6, 1, -1], [w - inset - 6, h - inset - 6, -1, -1]]) {
      ctx.save(); ctx.translate(cx, cy); ctx.scale(sx, sy);
      ctx.strokeStyle = '#fffbeb'; ctx.lineWidth = 3.5;
      ctx.beginPath();
      ctx.moveTo(0, 48); ctx.lineTo(0, 0); ctx.lineTo(48, 0); ctx.lineTo(48, 34);
      ctx.lineTo(18, 34); ctx.lineTo(18, 16); ctx.lineTo(34, 16);
      ctx.stroke();
      ctx.restore();
    }
  } else if (style === 'royal-crest') {
    const step = 42;
    const drawStepped = (ins, stroke, widthPx) => {
      ctx.strokeStyle = stroke; ctx.lineWidth = widthPx;
      ctx.beginPath();
      ctx.moveTo(ins + step, ins); ctx.lineTo(w - ins - step, ins);
      ctx.lineTo(w - ins - step, ins + step); ctx.lineTo(w - ins, ins + step);
      ctx.lineTo(w - ins, h - ins - step); ctx.lineTo(w - ins - step, h - ins - step);
      ctx.lineTo(w - ins - step, h - ins); ctx.lineTo(ins + step, h - ins);
      ctx.lineTo(ins + step, h - ins - step); ctx.lineTo(ins, h - ins - step);
      ctx.lineTo(ins, ins + step); ctx.lineTo(ins + step, ins + step);
      ctx.closePath(); ctx.stroke();
    };
    drawStepped(inset, framePaint, lw);
    ctx.shadowColor = 'transparent';
    drawStepped(inset + lw * 0.7 + 8, secondary, 3);
    if (showOrn) {
      drawFleuronOrnament(ctx, w / 2, inset + 12, 1.15, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - inset - 12, 1.15, accent, secondary);
    }
  } else if (style === 'modern-minimal') {
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(4, lw * 0.65);
    traceRect(inset, inset, w - inset * 2, h - inset * 2, Math.max(12, rad)); ctx.stroke();
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.8;
    traceRect(inset + 14, inset + 14, w - (inset + 14) * 2, h - (inset + 14) * 2, Math.max(6, rad - 6)); ctx.stroke();
  } else if (style === 'ribbon-stripe') {
    ctx.fillStyle = framePaint; ctx.fillRect(0, 0, Math.max(28, lw * 2.4), h);
    ctx.fillStyle = secondary; ctx.fillRect(Math.max(28, lw * 2.4), 0, Math.max(6, lw * 0.55), h);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.5;
    traceRect(inset + lw * 2, inset, w - inset * 2 - lw * 2, h - inset * 2, rad); ctx.stroke();
  } else if (style === 'neon-frame') {
    ctx.shadowColor = config.frameGlowColor || secondary;
    ctx.shadowBlur = 24;
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(4, lw * 0.5);
    traceRect(inset, inset, w - inset * 2, h - inset * 2, Math.max(8, rad)); ctx.stroke();
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    traceRect(inset + 12, inset + 12, w - (inset + 12) * 2, h - (inset + 12) * 2, Math.max(4, rad - 4)); ctx.stroke();
  }
  ctx.restore();

  drawFrameTextureAndLighting(ctx, w, h, config, inset, lw, rad, secondary);
}

/**
 * Merender pratinjau visual mini (kartu popup) untuk Preset, Model, Material, atau Serat Bingkai
 * sehingga pengguna memilih berdasarkan tampilan visual nyata (bukan teks/warna polos).
 */
function renderFrameVisualThumb(cv, kind, item, baseConfig) {
  if (!cv) return;
  const W = 220;
  const H = 152;
  if (cv.width !== W) cv.width = W;
  if (cv.height !== H) cv.height = H;
  const ctx = cv.getContext('2d');
  if (!ctx) return;

  const isDarkPreset = kind === 'preset' && item.category === 'VIP Gelap';
  const simCfg = {
    ...baseConfig,
    bgMode: isDarkPreset ? 'radial' : 'solid',
    bgColor1: isDarkPreset ? '#18181b' : '#fffdf7',
    bgColor2: isDarkPreset ? '#09090b' : '#fef3c7',
    bgColor3: isDarkPreset ? '#020617' : '#fffdf7',
    bgLightGlow: isDarkPreset ? 28 : 0,
    bgShimmer: 0,
    bgVignette: isDarkPreset ? 30 : 0,
    bgPattern: 'none'
  };

  if (kind === 'preset') {
    Object.assign(simCfg, item);
  } else if (kind === 'style') {
    simCfg.frameStyle = item.id;
    simCfg.frameFinish = item.id === 'bevel-3d' || item.id === 'double-3d' ? 'gold-metallic' : (baseConfig.frameFinish === 'solid' ? 'gold-metallic' : baseConfig.frameFinish);
    simCfg.frameWidth = 22;
    simCfg.frameInset = 38;
    simCfg.frameShadow = 42;
    simCfg.frameSheen = 45;
  } else if (kind === 'finish') {
    simCfg.frameStyle = 'bevel-3d';
    simCfg.frameFinish = item.id;
    simCfg.frameTexture = 'none';
    simCfg.frameWidth = 34;
    simCfg.frameInset = 34;
    simCfg.frameShadow = 52;
    simCfg.frameSheen = 56;
    simCfg.frameOrnaments = false;
  } else if (kind === 'texture') {
    simCfg.frameStyle = 'bevel-3d';
    simCfg.frameFinish = 'gold-metallic';
    simCfg.frameTexture = item.id;
    simCfg.frameWidth = 36;
    simCfg.frameInset = 32;
    simCfg.frameShadow = 46;
    simCfg.frameSheen = 28;
    simCfg.frameOrnaments = false;
  }

  ctx.save();
  ctx.clearRect(0, 0, W, H);
  // Render scaled down from full certificate coordinate space (1754x1240 -> 220x152)
  const sx = W / 1754;
  const sy = H / 1240;
  ctx.scale(sx, sy);
  drawTemplateBackdrop(ctx, 1754, 1240, simCfg);

  // Subtle decorative placeholder lines inside thumbnail so it reads immediately as a certificate
  ctx.fillStyle = isDarkPreset ? 'rgba(254, 249, 195, 0.36)' : 'rgba(100, 116, 139, 0.25)';
  ctx.fillRect(540, 420, 674, 48);
  ctx.fillStyle = isDarkPreset ? 'rgba(253, 224, 71, 0.45)' : 'rgba(180, 83, 9, 0.3)';
  ctx.fillRect(620, 560, 514, 72);
  ctx.fillStyle = isDarkPreset ? 'rgba(255, 255, 255, 0.22)' : 'rgba(148, 163, 184, 0.26)';
  ctx.fillRect(510, 710, 734, 26);
  ctx.fillRect(580, 765, 594, 26);
  ctx.restore();
}

function drawTemplateBackdrop(ctx, w, h, config) {
  const tpl = getCertificateTemplateById(config.templateId);
  const accent = config.accentColor || tpl.accentColor;
  const secondary = config.secondaryColor || tpl.secondaryColor;

  fillBaseBackground(ctx, w, h, config, tpl);

  const chosenPattern = config.bgPattern || 'auto';
  if (chosenPattern === 'auto') {
    if (['piagam-emas-klasik', 'classic-emerald', 'prestasi-gold', 'tahfidz-islami', 'crimson-nusantara'].includes(config.templateId)) {
      drawGuillocheRosette(ctx, w / 2, h / 2 + 10, 340, secondary);
    }
  } else {
    drawBackgroundPattern(ctx, w, h, chosenPattern, secondary, config.bgPatternOpacity ?? 10);
  }

  drawBackgroundLightingAndShimmer(ctx, w, h, config);

  // Jika pengguna memilih gaya bingkai khusus (selain 'auto'), gunakan Studio Bingkai penuh
  const frameStyle = config.frameStyle || 'auto';
  if (frameStyle !== 'auto') {
    drawCustomFrameStyle(ctx, w, h, config, tpl);
    return;
  }

  // Mode 'auto': bingkai bawaan template, tetap diperkaya dengan material/bayangan/cahaya/serat/kilau bingkai
  const framePaint = resolveFramePaint(ctx, w, h, config, accent, secondary);
  const shadowPct = Math.max(0, Math.min(100, Number(config.frameShadow) || 0));
  const showOrn = config.frameOrnaments !== false;
  ctx.save();
  if (shadowPct > 0) {
    ctx.shadowColor = `rgba(15, 23, 42, ${(0.14 + (shadowPct / 100) * 0.34).toFixed(2)})`;
    ctx.shadowBlur = 6 + (shadowPct / 100) * 20;
    ctx.shadowOffsetY = 2 + (shadowPct / 100) * 8;
  }

  if (config.templateId === 'piagam-emas-klasik') {
    const frameGrad = config.frameFinish && config.frameFinish !== 'solid'
      ? framePaint
      : (() => {
          const g = ctx.createLinearGradient(0, 0, w, h);
          g.addColorStop(0, accent); g.addColorStop(0.35, '#f59e0b');
          g.addColorStop(0.7, secondary); g.addColorStop(1, accent);
          return g;
        })();
    ctx.fillStyle = frameGrad;
    ctx.fillRect(0, 0, w, 24); ctx.fillRect(0, h - 24, w, 24);
    ctx.fillRect(0, 0, 24, h); ctx.fillRect(w - 24, 0, 24, h);

    const drawCornerRibbon = (isTopLeft) => {
      ctx.save();
      if (!isTopLeft) { ctx.translate(w, h); ctx.rotate(Math.PI); }
      const rGrad = ctx.createLinearGradient(0, 0, 420, 300);
      rGrad.addColorStop(0, accent); rGrad.addColorStop(0.55, '#ea580c'); rGrad.addColorStop(1, secondary);
      ctx.fillStyle = config.frameFinish && config.frameFinish !== 'solid' ? framePaint : rGrad;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(395, 0); ctx.lineTo(0, 285); ctx.closePath(); ctx.fill();

      const goldBand = ctx.createLinearGradient(0, 0, 360, 240);
      goldBand.addColorStop(0, '#fef08a'); goldBand.addColorStop(0.5, secondary); goldBand.addColorStop(1, accent);
      ctx.fillStyle = goldBand;
      ctx.beginPath(); ctx.moveTo(0, 200); ctx.lineTo(285, 0); ctx.lineTo(345, 0); ctx.lineTo(0, 248); ctx.closePath(); ctx.fill();
      ctx.restore();
    };
    drawCornerRibbon(true);
    drawCornerRibbon(false);

    ctx.fillStyle = accent;
    ctx.beginPath(); ctx.moveTo(w, 0); ctx.lineTo(w - 210, 0); ctx.lineTo(w, 160); ctx.closePath(); ctx.fill();
    ctx.beginPath(); ctx.moveTo(0, h); ctx.lineTo(210, h); ctx.lineTo(0, h - 160); ctx.closePath(); ctx.fill();

    const drawOctaFrame = (inset, bevel, color, lineW) => {
      ctx.strokeStyle = color; ctx.lineWidth = lineW;
      ctx.beginPath();
      ctx.moveTo(inset + bevel, inset); ctx.lineTo(w - inset - bevel, inset);
      ctx.lineTo(w - inset, inset + bevel); ctx.lineTo(w - inset, h - inset - bevel);
      ctx.lineTo(w - inset - bevel, h - inset); ctx.lineTo(inset + bevel, h - inset);
      ctx.lineTo(inset, h - inset - bevel); ctx.lineTo(inset, inset + bevel);
      ctx.closePath(); ctx.stroke();
    };
    drawOctaFrame(52, 85, secondary, 5);
    drawOctaFrame(68, 78, framePaint, 2.5);
    if (showOrn) {
      drawFleuronOrnament(ctx, w / 2, 74, 1.15, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - 74, 1.15, accent, secondary);
      drawLaurelBranch(ctx, w - 165, 95, 0.45, 0.9, '#fef08a', secondary);
      drawLaurelBranch(ctx, 165, h - 95, -2.68, 0.9, '#fef08a', secondary);
    }
  } else if (config.templateId === 'classic-emerald') {
    ctx.strokeStyle = framePaint; ctx.lineWidth = Number(config.frameWidth) || 16; ctx.strokeRect(34, 34, w - 68, h - 68);
    ctx.strokeStyle = secondary; ctx.lineWidth = 3.5; ctx.strokeRect(54, 54, w - 108, h - 108);
    ctx.strokeStyle = accent; ctx.lineWidth = 1.5; ctx.strokeRect(64, 64, w - 128, h - 128);
    if (showOrn) {
      drawFleuronOrnament(ctx, w / 2, 78, 0.95, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - 78, 0.95, accent, secondary);
    }
  } else if (config.templateId === 'modern-royal') {
    ctx.fillStyle = framePaint; ctx.fillRect(0, 0, 44, h);
    ctx.fillStyle = secondary; ctx.fillRect(44, 0, 10, h);
    ctx.strokeStyle = '#cbd5e1'; ctx.lineWidth = 2; ctx.strokeRect(76, 40, w - 116, h - 80);
    ctx.fillStyle = accent; ctx.globalAlpha = 0.08;
    ctx.beginPath(); ctx.moveTo(w - 380, 0); ctx.lineTo(w, 0); ctx.lineTo(w, 280); ctx.closePath(); ctx.fill();
    ctx.globalAlpha = 1;
  } else if (config.templateId === 'prestasi-gold') {
    const drawWaveCorner = (isTopLeft) => {
      ctx.save();
      if (!isTopLeft) { ctx.translate(w, h); ctx.rotate(Math.PI); }
      ctx.fillStyle = framePaint;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(420, 0); ctx.quadraticCurveTo(180, 110, 0, 340); ctx.closePath(); ctx.fill();
      ctx.strokeStyle = secondary; ctx.lineWidth = 16;
      ctx.beginPath(); ctx.moveTo(435, 0); ctx.quadraticCurveTo(190, 120, 0, 360); ctx.stroke();
      ctx.restore();
    };
    drawWaveCorner(true);
    drawWaveCorner(false);
    ctx.strokeStyle = secondary; ctx.lineWidth = 4; ctx.strokeRect(42, 42, w - 84, h - 84);
    ctx.strokeStyle = accent; ctx.lineWidth = 1.5; ctx.strokeRect(56, 56, w - 112, h - 112);
    if (showOrn) drawFleuronOrnament(ctx, w / 2, 78, 1.0, accent, secondary);
  } else if (config.templateId === 'tahfidz-islami') {
    ctx.strokeStyle = framePaint; ctx.lineWidth = Number(config.frameWidth) || 14; ctx.strokeRect(36, 36, w - 72, h - 72);
    ctx.strokeStyle = secondary; ctx.lineWidth = 3; ctx.strokeRect(56, 56, w - 112, h - 112);
    ctx.strokeStyle = accent; ctx.globalAlpha = 0.28; ctx.lineWidth = 2; ctx.strokeRect(72, 72, w - 144, h - 144);
    ctx.globalAlpha = 1;
    if (showOrn) drawFleuronOrnament(ctx, w / 2, 82, 0.95, accent, secondary);
  } else if (config.templateId === 'modern-teal-ribbon') {
    ctx.fillStyle = framePaint;
    ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(360, 0); ctx.lineTo(0, 240); ctx.closePath(); ctx.fill();
    ctx.fillStyle = secondary;
    ctx.beginPath(); ctx.moveTo(w, h); ctx.lineTo(w - 360, h); ctx.lineTo(w, h - 240); ctx.closePath(); ctx.fill();
    ctx.strokeStyle = '#cbd5e1'; ctx.lineWidth = 2; ctx.strokeRect(42, 42, w - 84, h - 84);
  } else if (config.templateId === 'crimson-nusantara') {
    ctx.strokeStyle = framePaint; ctx.lineWidth = Number(config.frameWidth) || 18; ctx.strokeRect(30, 30, w - 60, h - 60);
    ctx.strokeStyle = secondary; ctx.lineWidth = 4; ctx.strokeRect(52, 52, w - 104, h - 104);
    if (showOrn) {
      drawFleuronOrnament(ctx, w / 2, 78, 1.05, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - 78, 1.05, accent, secondary);
    }
  }
  ctx.restore();

  if (config.frameTexture !== 'none' || Number(config.frameGlow) > 0 || Number(config.frameSheen) > 0) {
    drawFrameTextureAndLighting(ctx, w, h, config, Number(config.frameInset) || 38, Number(config.frameWidth) || 16, Number(config.frameRadius) || 0, secondary);
  }
}

function buildFontString(elMeta, fallbackFont) {
  const weight = elMeta?.bold ? '700' : '400';
  const style = elMeta?.italic ? 'italic' : 'normal';
  const size = Math.max(10, Number(elMeta?.fontSize) || 24);
  const fam = elMeta?.fontFamily || fallbackFont || 'Georgia, serif';
  return `${style} ${weight} ${size}px ${fam}`;
}

function drawStyledTextLine(ctx, line, x, ly, fontSize, meta, config) {
  const eff = meta?.textEffect || 'none';
  const baseColor = meta?.color || config?.textColor || '#1e293b';
  const goldAccent = config?.secondaryColor || '#d97706';

  ctx.save();
  ctx.shadowColor = 'transparent';
  ctx.shadowBlur = 0;
  ctx.shadowOffsetX = 0;
  ctx.shadowOffsetY = 0;
  ctx.lineJoin = 'round';

  const makeVerticalGrad = (stops) => {
    const g = ctx.createLinearGradient(0, ly - fontSize * 0.55, 0, ly + fontSize * 0.55);
    stops.forEach(([p, c]) => g.addColorStop(p, c));
    return g;
  };

  if (eff === 'shadow') {
    ctx.shadowColor = 'rgba(15, 23, 42, 0.28)';
    ctx.shadowBlur = Math.max(6, fontSize * 0.14);
    ctx.shadowOffsetX = 0;
    ctx.shadowOffsetY = Math.max(2, fontSize * 0.06);
    ctx.fillStyle = baseColor;
    ctx.fillText(line, x, ly);
  } else if (eff === 'deep-shadow') {
    ctx.fillStyle = 'rgba(15, 23, 42, 0.28)';
    const off = Math.max(3, fontSize * 0.08);
    ctx.fillText(line, x + off, ly + off);
    ctx.shadowColor = 'rgba(15, 23, 42, 0.32)';
    ctx.shadowBlur = Math.max(10, fontSize * 0.18);
    ctx.shadowOffsetY = Math.max(4, fontSize * 0.09);
    ctx.fillStyle = baseColor;
    ctx.fillText(line, x, ly);
  } else if (eff === 'gold-foil') {
    ctx.shadowColor = 'rgba(120, 53, 15, 0.26)';
    ctx.shadowBlur = 6;
    ctx.shadowOffsetY = 2;
    ctx.fillStyle = makeVerticalGrad([[0, '#fef08a'], [0.28, '#f59e0b'], [0.55, '#b45309'], [0.8, '#fde047'], [1, '#78350f']]);
    ctx.fillText(line, x, ly);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = 'rgba(120, 53, 15, 0.45)';
    ctx.lineWidth = Math.max(1, fontSize * 0.022);
    ctx.strokeText(line, x, ly);
  } else if (eff === 'rose-gold') {
    ctx.shadowColor = 'rgba(136, 19, 55, 0.22)';
    ctx.shadowBlur = 6;
    ctx.shadowOffsetY = 2;
    ctx.fillStyle = makeVerticalGrad([[0, '#ffe4e6'], [0.35, '#fb7185'], [0.65, '#be123c'], [1, '#881337']]);
    ctx.fillText(line, x, ly);
  } else if (eff === 'silver-foil') {
    ctx.shadowColor = 'rgba(15, 23, 42, 0.26)';
    ctx.shadowBlur = 5;
    ctx.shadowOffsetY = 2;
    ctx.fillStyle = makeVerticalGrad([[0, '#f8fafc'], [0.32, '#cbd5e1'], [0.58, '#64748b'], [0.82, '#e2e8f0'], [1, '#334155']]);
    ctx.fillText(line, x, ly);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = 'rgba(51, 65, 85, 0.4)';
    ctx.lineWidth = Math.max(1, fontSize * 0.02);
    ctx.strokeText(line, x, ly);
  } else if (eff === 'royal-grad') {
    ctx.shadowColor = 'rgba(30, 58, 138, 0.22)';
    ctx.shadowBlur = 6;
    ctx.shadowOffsetY = 2;
    ctx.fillStyle = makeVerticalGrad([[0, '#3b82f6'], [0.45, '#1d4ed8'], [1, '#0f172a']]);
    ctx.fillText(line, x, ly);
  } else if (eff === 'emerald-grad') {
    ctx.shadowColor = 'rgba(6, 78, 59, 0.22)';
    ctx.shadowBlur = 6;
    ctx.shadowOffsetY = 2;
    ctx.fillStyle = makeVerticalGrad([[0, '#34d399'], [0.45, '#059669'], [1, '#064e3b']]);
    ctx.fillText(line, x, ly);
  } else if (eff === 'outline') {
    ctx.strokeStyle = goldAccent;
    ctx.lineWidth = Math.max(2, fontSize * 0.06);
    ctx.strokeText(line, x, ly);
    ctx.fillStyle = baseColor;
    ctx.fillText(line, x, ly);
  } else if (eff === 'outline-white') {
    ctx.strokeStyle = '#ffffff';
    ctx.lineWidth = Math.max(3, fontSize * 0.085);
    ctx.strokeText(line, x, ly);
    ctx.fillStyle = baseColor;
    ctx.fillText(line, x, ly);
  } else if (eff === 'emboss') {
    const d = Math.max(1.5, fontSize * 0.032);
    ctx.fillStyle = 'rgba(255, 255, 255, 0.85)';
    ctx.fillText(line, x - d, ly - d);
    ctx.fillStyle = 'rgba(15, 23, 42, 0.35)';
    ctx.fillText(line, x + d, ly + d);
    ctx.fillStyle = baseColor;
    ctx.fillText(line, x, ly);
  } else if (eff === 'hollow') {
    ctx.strokeStyle = baseColor;
    ctx.lineWidth = Math.max(1.6, fontSize * 0.042);
    ctx.strokeText(line, x, ly);
  } else if (eff === 'glow') {
    ctx.shadowColor = 'rgba(245, 158, 11, 0.72)';
    ctx.shadowBlur = Math.max(14, fontSize * 0.32);
    ctx.fillStyle = baseColor;
    ctx.fillText(line, x, ly);
    ctx.shadowBlur = Math.max(6, fontSize * 0.14);
    ctx.fillText(line, x, ly);
  } else if (eff === 'double-stroke') {
    ctx.shadowColor = 'rgba(15, 23, 42, 0.28)';
    ctx.shadowBlur = 8;
    ctx.shadowOffsetY = 3;
    ctx.strokeStyle = goldAccent;
    ctx.lineWidth = Math.max(3.5, fontSize * 0.09);
    ctx.strokeText(line, x, ly);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = '#ffffff';
    ctx.lineWidth = Math.max(1.8, fontSize * 0.045);
    ctx.strokeText(line, x, ly);
    ctx.fillStyle = baseColor;
    ctx.fillText(line, x, ly);
  } else {
    ctx.fillStyle = baseColor;
    ctx.fillText(line, x, ly);
  }
  ctx.restore();
}

export async function renderCertificateToCanvas(canvas, config, item, schoolProfile, options = {}) {
  if (!canvas) return [];
  const isF4 = config.paperSize === 'f4';
  const W = isF4 ? 1949 : 1754;
  const H = isF4 ? 1270 : 1240;
  const rScale = (!options.interactive && Number(options.renderScale) > 0 && Number(options.renderScale) < 1)
    ? Number(options.renderScale)
    : 1;
  const targetW = Math.round(W * rScale);
  const targetH = Math.round(H * rScale);
  if (canvas.width !== targetW) canvas.width = targetW;
  if (canvas.height !== targetH) canvas.height = targetH;

  const ctx = canvas.getContext('2d');
  if (!ctx) return [];
  ctx.save();
  if (rScale !== 1) ctx.scale(rScale, rScale);
  try {

  const tpl = getCertificateTemplateById(config.templateId);
  const isDarkTheme = Boolean(config.isDark || tpl?.isDark);
  const elements = config.elements || createDefaultCertificateElements(tpl);
  const hitBoxes = [];

  if (config.templateId === 'custom-bg' && config.customBgDataUrl) {
    fillBaseBackground(ctx, W, H, config, tpl);
    const bgImg = await loadCanvasImage(config.customBgDataUrl);
    if (bgImg) {
      ctx.save();
      const bright = Math.max(50, Math.min(150, Number(config.bgBrightness) || 100));
      const contr = Math.max(60, Math.min(150, Number(config.bgContrast) || 100));
      if ((bright !== 100 || contr !== 100) && 'filter' in ctx) {
        ctx.filter = `brightness(${bright}%) contrast(${contr}%)`;
      }
      ctx.drawImage(bgImg, 0, 0, W, H);
      ctx.restore();
      if (config.bgPattern && config.bgPattern !== 'auto' && config.bgPattern !== 'none') {
        drawBackgroundPattern(ctx, W, H, config.bgPattern, config.secondaryColor || '#d97706', config.bgPatternOpacity ?? 10);
      }
      drawBackgroundLightingAndShimmer(ctx, W, H, config);
      if (config.frameStyle && config.frameStyle !== 'auto' && config.frameStyle !== 'none') {
        drawCustomFrameStyle(ctx, W, H, config, tpl);
      }
    } else {
      drawTemplateBackdrop(ctx, W, H, { ...config, templateId: 'piagam-emas-klasik' });
    }
  } else {
    drawTemplateBackdrop(ctx, W, H, config);
  }

  // Optional Alignment Grid Overlay (Editor only)
  if (options.interactive && options.showGrid) {
    ctx.save();
    ctx.strokeStyle = 'rgba(37, 99, 235, 0.14)';
    ctx.lineWidth = 1;
    const step = 80;
    for (let gx = step; gx < W; gx += step) {
      ctx.beginPath(); ctx.moveTo(gx, 0); ctx.lineTo(gx, H); ctx.stroke();
    }
    for (let gy = step; gy < H; gy += step) {
      ctx.beginPath(); ctx.moveTo(0, gy); ctx.lineTo(W, gy); ctx.stroke();
    }
    ctx.strokeStyle = 'rgba(37, 99, 235, 0.28)';
    ctx.setLineDash([6, 6]);
    ctx.beginPath(); ctx.moveTo(W / 2, 0); ctx.lineTo(W / 2, H); ctx.stroke();
    ctx.beginPath(); ctx.moveTo(0, H / 2); ctx.lineTo(W, H / 2); ctx.stroke();
    ctx.restore();
  }

  // Dual Logos
  if (config.showSchoolLogo !== false) {
    const logoLeftMeta = elements.logoLeft || { xPct: 20, yPct: 19, sizePx: 104, visible: true };
    if (logoLeftMeta.visible !== false) {
      const lImg = await loadCanvasImage(config.customLogoLeftUrl || 'img/logo.png');
      if (lImg) {
        const s = Number(logoLeftMeta.sizePx) || 104;
        const lx = (logoLeftMeta.xPct / 100) * W - s / 2;
        const ly = (logoLeftMeta.yPct / 100) * H - s / 2;
        ctx.drawImage(lImg, lx, ly, s, s);
        hitBoxes.push({ id: 'logoLeft', x: lx, y: ly, w: s, h: s });
      }
    }
    const logoRightMeta = elements.logoRight || { xPct: 80, yPct: 19, sizePx: 104, visible: true };
    if (logoRightMeta.visible !== false) {
      const rImg = await loadCanvasImage(config.customLogoRightUrl || 'img/icon-192.png');
      if (rImg) {
        const s = Number(logoRightMeta.sizePx) || 104;
        const rx = (logoRightMeta.xPct / 100) * W - s / 2;
        const ry = (logoRightMeta.yPct / 100) * H - s / 2;
        ctx.drawImage(rImg, rx, ry, s, s);
        hitBoxes.push({ id: 'logoRight', x: rx, y: ry, w: s, h: s });
      }
    }
  }

  const drawTextElement = (elId, text, fallbackMeta = {}) => {
    const meta = { ...fallbackMeta, ...(elements[elId] || {}) };
    if (meta.visible === false || !String(text || '').trim()) return;
    const x = ((Number(meta.xPct) || 50) / 100) * W;
    const y = ((Number(meta.yPct) || 50) / 100) * H;
    const align = meta.align || 'center';
    const fontSize = Number(meta.fontSize) || 24;

    ctx.save();
    ctx.textAlign = align;
    ctx.textBaseline = 'middle';
    ctx.globalAlpha = Number.isFinite(Number(meta.opacity)) ? Number(meta.opacity) : 1;
    ctx.fillStyle = meta.color || config.textColor || '#1e293b';
    ctx.font = buildFontString(meta, config.fontFamily);
    if (meta.letterSpacing && 'letterSpacing' in ctx) {
      ctx.letterSpacing = `${Number(meta.letterSpacing)}px`;
    }

    const lines = getWrappedLines(ctx, text, W - 260);
    const lineHeight = Math.round(fontSize * 1.28);
    const totalH = lines.length * lineHeight;
    let maxW = 60;
    const startY = y - ((lines.length - 1) * lineHeight) / 2;

    lines.forEach((line, idx) => {
      const ly = startY + idx * lineHeight;
      drawStyledTextLine(ctx, line, x, ly, fontSize, meta, config);
      const lw = ctx.measureText(line).width;
      maxW = Math.max(maxW, lw);
      if (meta.underline) {
        const ux = align === 'center' ? x - lw / 2 : (align === 'right' ? x - lw : x);
        ctx.strokeStyle = meta.color || config.textColor || '#1e293b';
        ctx.lineWidth = Math.max(1.5, fontSize * 0.045);
        ctx.beginPath();
        ctx.moveTo(ux, ly + fontSize * 0.45);
        ctx.lineTo(ux + lw, ly + fontSize * 0.45);
        ctx.stroke();
      }
    });
    ctx.restore();

    const boxX = align === 'center' ? x - maxW / 2 : (align === 'right' ? x - maxW : x);
    hitBoxes.push({ id: elId, x: boxX - 10, y: y - totalH / 2 - 6, w: maxW + 20, h: totalH + 12 });
  };

  // Header Instansi
  const hdrMeta = elements.headerOrg || {};
  if (hdrMeta.visible !== false) {
    const hx = ((Number(hdrMeta.xPct) || 50) / 100) * W;
    const hy = ((Number(hdrMeta.yPct) || 16.5) / 100) * H;
    const hSize = Number(hdrMeta.fontSize) || 27;
    ctx.save();
    ctx.textAlign = hdrMeta.align || 'center';
    ctx.textBaseline = 'middle';
    const foundation = String(schoolProfile?.foundation || 'YAYASAN NUNUK KARTINI AL-IRSYAD').toUpperCase();
    ctx.fillStyle = config.secondaryColor || '#b45309';
    ctx.font = `600 ${Math.round(hSize * 0.58)}px "Montserrat", sans-serif`;
    ctx.fillText(foundation, hx, hy - hSize * 0.95);
    ctx.fillStyle = hdrMeta.color || config.textColor || '#431407';
    ctx.font = buildFontString(hdrMeta, tpl.titleFont);
    const instName = String(schoolProfile?.schoolName || 'SMP & SMK IT AL-HAWARI').toUpperCase();
    ctx.fillText(instName, hx, hy);
    const instW = ctx.measureText(instName).width;
    const addr = String(schoolProfile?.address ? `${schoolProfile.address}, ${schoolProfile.city || ''}` : 'Garut, Jawa Barat');
    ctx.fillStyle = isDarkTheme ? (config.mutedColor || '#cbd5e1') : '#64748b';
    ctx.font = `italic ${Math.round(hSize * 0.56)}px "Cormorant Garamond", Georgia, serif`;
    ctx.fillText(addr, hx, hy + hSize * 0.95);
    ctx.restore();
    hitBoxes.push({ id: 'headerOrg', x: hx - Math.max(300, instW) / 2 - 12, y: hy - hSize * 1.4, w: Math.max(300, instW) + 24, h: hSize * 2.9 });
  }

  drawTextElement('title', String(config.title || 'PIAGAM PENGHARGAAN').toUpperCase());
  const nomorVal = String(item?.nomorSertifikat || config.nomorSertifikat || '').trim();
  if (nomorVal) drawTextElement('nomor', `Nomor: ${nomorVal}`);
  drawTextElement('subtitle', config.subtitle);

  const nameMeta = elements.recipientName || {};
  if (nameMeta.visible !== false) {
    const recName = String(item?.recipientName || config.recipientName || '').trim();
    drawTextElement('recipientName', recName);
    const nx = ((Number(nameMeta.xPct) || 50) / 100) * W;
    const ny = ((Number(nameMeta.yPct) || 53.5) / 100) * H;
    const nSize = Number(nameMeta.fontSize) || 78;
    ctx.save();
    ctx.font = buildFontString(nameMeta, tpl.nameFont);
    const lineW = Math.min(W - 340, Math.max(380, ctx.measureText(recName).width + 80));
    ctx.strokeStyle = config.secondaryColor || '#d97706';
    ctx.lineWidth = 2.5;
    ctx.beginPath(); ctx.moveTo(nx - lineW / 2, ny + nSize * 0.56); ctx.lineTo(nx + lineW / 2, ny + nSize * 0.56); ctx.stroke();
    ctx.restore();
  }

  drawTextElement('preRole', config.preRoleText);

  const roleText = String(item?.roleBadge ?? config.roleBadge ?? '').trim();
  if (roleText) {
    if (config.rolePillStyle) {
      const rMeta = elements.roleBadge || {};
      if (rMeta.visible !== false) {
        const rx = ((Number(rMeta.xPct) || 50) / 100) * W;
        const ry = ((Number(rMeta.yPct) || 66.2) / 100) * H;
        const rSize = Number(rMeta.fontSize) || 26;
        ctx.save();
        ctx.font = `700 ${Math.round(rSize * 0.65)}px "Montserrat", sans-serif`;
        const bw = Math.min(640, ctx.measureText(roleText).width + 72);
        const bh = Math.round(rSize * 1.15) + 12;
        ctx.fillStyle = config.accentColor || tpl.accentColor;
        drawRoundedRect(ctx, rx - bw / 2, ry - bh / 2, bw, bh, bh / 2);
        ctx.fill();
        ctx.fillStyle = '#ffffff';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(roleText, rx, ry);
        ctx.restore();
        hitBoxes.push({ id: 'roleBadge', x: rx - bw / 2 - 6, y: ry - bh / 2 - 6, w: bw + 12, h: bh + 12 });
      }
    } else {
      drawTextElement('roleBadge', roleText);
    }
  }

  const extraLine = String(item?.extraInfo || '').trim();
  const bodyDisplay = extraLine && !String(item?.bodyText || '').includes(extraLine)
    ? `${extraLine}\n${item?.bodyText ?? config.bodyText ?? ''}`
    : (item?.bodyText ?? config.bodyText ?? '');
  drawTextElement('bodyText', bodyDisplay);

  // Blok Tanda Tangan
  const sigMeta = elements.signatureBlock || { xPct: 62, yPct: 78.5, fontSize: 21, visible: true };
  if (sigMeta.visible !== false) {
    const sx = ((Number(sigMeta.xPct) || 62) / 100) * W;
    const sy = ((Number(sigMeta.yPct) || 78.5) / 100) * H;
    const sSize = Number(sigMeta.fontSize) || 21;
    ctx.save();
    ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
    ctx.fillStyle = sigMeta.color || config.textColor || '#1e293b';
    ctx.font = `400 ${sSize}px ${sigMeta.fontFamily || tpl.bodyFont}`;
    ctx.fillText(String(config.eventDatePlace || ''), sx, sy);
    ctx.font = `700 ${sSize}px ${sigMeta.fontFamily || tpl.bodyFont}`;
    ctx.fillText(String(config.signerTitle || 'Kepala Sekolah'), sx, sy + sSize * 1.3);
    if (config.showSignatureImage !== false) {
      const sigSrc = config.signerRole === 'tata_usaha'
        ? (schoolProfile?.adminFinanceSignatureImage || '')
        : (schoolProfile?.principalSignatureImage || '');
      if (sigSrc) {
        const sigImg = await loadCanvasImage(sigSrc);
        if (sigImg) {
          const ratio = Math.min(200 / sigImg.width, 82 / sigImg.height);
          ctx.drawImage(sigImg, sx - (sigImg.width * ratio) / 2, sy + sSize * 1.65, sigImg.width * ratio, sigImg.height * ratio);
        }
      }
    }
    const sName = String(config.signerName || schoolProfile?.principalName || '');
    const nameY = sy + sSize * 5.8;
    ctx.font = `700 ${Math.round(sSize * 1.05)}px ${sigMeta.fontFamily || tpl.bodyFont}`;
    ctx.fillText(sName, sx, nameY);
    const sw = Math.max(190, ctx.measureText(sName).width + 16);
    ctx.strokeStyle = sigMeta.color || config.textColor || '#1e293b'; ctx.lineWidth = 1.5;
    ctx.beginPath(); ctx.moveTo(sx - sw / 2, nameY + sSize * 0.6); ctx.lineTo(sx + sw / 2, nameY + sSize * 0.6); ctx.stroke();
    const nip = String(config.signerNip || '').trim();
    if (nip && nip !== '-') {
      ctx.fillStyle = isDarkTheme ? (config.mutedColor || '#cbd5e1') : '#475569';
      ctx.font = `400 ${Math.round(sSize * 0.8)}px "Montserrat", sans-serif`;
      ctx.fillText(`NIP. ${nip}`, sx, nameY + sSize * 1.45);
    }
    ctx.restore();
    hitBoxes.push({ id: 'signatureBlock', x: sx - 150, y: sy - 20, w: 300, h: sSize * 7.2 });
  }

  // Cap Legal QR Asli (Pojok Kanan Bawah — hanya tampil jika sudah diaktifkan via Sahkan QR)
  const qrMeta = elements.qrBlock || { xPct: 89.5, yPct: 84.5, sizePx: 108, visible: true };
  if (config.showQr === true && qrMeta.visible !== false && item?.qrDataUrl) {
    const qSize = Math.max(82, Math.min(180, Number(qrMeta.sizePx) || 108));
    const qx = ((Number(qrMeta.xPct) || 89.5) / 100) * W - qSize / 2;
    const qy = ((Number(qrMeta.yPct) || 84.5) / 100) * H - qSize / 2;
    const qrImg = await loadCanvasImage(item.qrDataUrl);
    if (qrImg) {
      ctx.save();
      ctx.fillStyle = '#ffffff';
      drawRoundedRect(ctx, qx - 8, qy - 8, qSize + 16, qSize + 30, 8);
      ctx.fill();
      ctx.strokeStyle = '#cbd5e1'; ctx.lineWidth = 1.5; ctx.stroke();
      ctx.drawImage(qrImg, qx, qy, qSize, qSize);
      ctx.fillStyle = '#15803d';
      ctx.font = 'italic 700 10.5px "Montserrat", sans-serif';
      ctx.textAlign = 'center';
      ctx.fillText('Cap Legal Asli', qx + qSize / 2, qy + qSize + 14);
      ctx.restore();
      hitBoxes.push({ id: 'qrBlock', x: qx - 10, y: qy - 10, w: qSize + 20, h: qSize + 34 });
    }
  }

  // Layer-ordered Custom Objects (Shapes, Vector Paths, Images, Texts) — Bring Forward / Send Backward bekerja nyata!
  const customRenderList = [];
  for (const sh of (Array.isArray(config.customShapes) ? config.customShapes : [])) {
    if (sh && sh.visible !== false) customRenderList.push({ kind: 'shape', obj: sh });
  }
  for (const vp of (Array.isArray(config.customPaths) ? config.customPaths : [])) {
    if (vp && vp.visible !== false) customRenderList.push({ kind: 'path', obj: vp });
  }
  for (const ci of (Array.isArray(config.customImages) ? config.customImages : [])) {
    if (ci && ci.visible !== false && ci.src) customRenderList.push({ kind: 'image', obj: ci });
  }
  for (const ct of (Array.isArray(config.customTexts) ? config.customTexts : [])) {
    if (ct && ct.visible !== false && String(ct.text || '').trim()) customRenderList.push({ kind: 'text', obj: ct });
  }
  const layerOrder = ensureLayerOrder(config);
  const zRank = new Map(layerOrder.map((id, idx) => [id, idx]));
  customRenderList.sort((a, b) => (zRank.get(a.obj.id) ?? 999) - (zRank.get(b.obj.id) ?? 999));

  for (const entry of customRenderList) {
    if (entry.kind === 'shape') {
      const box = drawShapeGeometry(ctx, entry.obj, W, H);
      if (box) hitBoxes.push(box);
    } else if (entry.kind === 'path') {
      const box = drawVectorPathGeometry(ctx, entry.obj);
      if (box) hitBoxes.push(box);
    } else if (entry.kind === 'image') {
      const cImg = await loadCanvasImage(entry.obj.src);
      if (!cImg) continue;
      const box = drawImageObjectOnCanvas(ctx, entry.obj, cImg, W, H);
      if (box) hitBoxes.push(box);
    } else if (entry.kind === 'text') {
      const ct = entry.obj;
      const cx = ((Number(ct.xPct) || 50) / 100) * W;
      const cy = ((Number(ct.yPct) || 50) / 100) * H;
      const align = ct.align || 'center';
      const cFontSize = Number(ct.fontSize) || 22;
      const rotRad = ((Number(ct.rotationDeg) || 0) * Math.PI) / 180;
      ctx.save();
      ctx.translate(cx, cy);
      if (rotRad) ctx.rotate(rotRad);
      ctx.scale(ct.flipX ? -1 : 1, ct.flipY ? -1 : 1);
      ctx.textAlign = align; ctx.textBaseline = 'middle';
      ctx.globalAlpha = Number.isFinite(Number(ct.opacity)) ? Number(ct.opacity) : 1;
      ctx.font = buildFontString(ct, tpl.bodyFont);
      if (ct.letterSpacing && 'letterSpacing' in ctx) {
        ctx.letterSpacing = `${Number(ct.letterSpacing)}px`;
      }
      drawStyledTextLine(ctx, ct.text, 0, 0, cFontSize, ct, config);
      const mw = Math.max(60, ctx.measureText(ct.text).width);
      if (ct.underline) {
        const ux = align === 'center' ? -mw / 2 : (align === 'right' ? -mw : 0);
        ctx.strokeStyle = ct.color || '#1e293b';
        ctx.lineWidth = Math.max(1.5, cFontSize * 0.045);
        ctx.beginPath();
        ctx.moveTo(ux, cFontSize * 0.45);
        ctx.lineTo(ux + mw, cFontSize * 0.45);
        ctx.stroke();
      }
      ctx.restore();
      const bx = align === 'center' ? cx - mw / 2 : (align === 'right' ? cx - mw : cx);
      hitBoxes.push({ id: ct.id, x: bx - 10, y: cy - cFontSize * 0.7, w: mw + 20, h: cFontSize * 1.4 });
    }
  }

  // Sort hitBoxes by layerOrder so topmost layers win pointer hit-testing
  hitBoxes.sort((a, b) => (zRank.get(a.id) ?? 999) - (zRank.get(b.id) ?? 999));

  // Separated Interactive Overlay Layer (handles, marquee, smart guides, crop, vector edit — NEVER exported!)
  drawInteractiveOverlays(ctx, W, H, hitBoxes, config, options);
  return hitBoxes;
  } finally {
    ctx.restore();
  }
}

function loadSavedProjects() {
  try {
    const raw = localStorage.getItem(CERT_PROJECTS_KEY);
    return raw ? JSON.parse(raw) : [];
  } catch { return []; }
}
function saveProjectsList(list) {
  try { localStorage.setItem(CERT_PROJECTS_KEY, JSON.stringify(list.slice(0, 30))); } catch {}
}
function loadFavorites() {
  try {
    const raw = localStorage.getItem(CERT_FAVS_KEY);
    return new Set(raw ? JSON.parse(raw) : []);
  } catch { return new Set(); }
}
function saveFavorites(favSet) {
  try { localStorage.setItem(CERT_FAVS_KEY, JSON.stringify([...favSet])); } catch {}
}

/**
 * Portal CertiPro 3-Layar Fullscreen (Galeri Template, Preview Sertifikat, & Editor 3-Panel Canva-Style)
 */
export function renderCertificatesPortal(container, { onExitToWord = null } = {}) {
  if (!container) return;

  const st = store.getState();
  const user = st.authUser || null;
  const baseSchool = store.getSchoolProfile();
  const nextSeq = store.getNextOutgoingSequenceNumber?.() || ((st.outgoingLetters || []).length + 1);

  let config = (() => {
    const def = createDefaultCertificateConfig(baseSchool, nextSeq);
    try {
      const raw = localStorage.getItem(CERT_PREFS_KEY);
      if (raw) {
        const saved = JSON.parse(raw);
        const mergedEls = { ...def.elements, ...(saved.elements || {}) };
        // Auto-migrasi posisi QR lama (pojok kiri bawah) ke pojok kanan bawah sebagai Cap Legal Asli
        if (mergedEls.qrBlock && Number(mergedEls.qrBlock.xPct) < 35 && Number(mergedEls.qrBlock.yPct) > 70) {
          mergedEls.qrBlock = { ...mergedEls.qrBlock, label: 'Cap Legal QR Asli', xPct: 89.5, yPct: 84.5, sizePx: 108 };
          if (mergedEls.signatureBlock && Number(mergedEls.signatureBlock.xPct) === 68) {
            mergedEls.signatureBlock = { ...mergedEls.signatureBlock, xPct: 62 };
          }
        }
        return {
          ...def,
          ...saved,
          // Barcode Cap Legal selalu tersembunyi dulu sampai pengguna klik tombol Sahkan QR
          showQr: false,
          elements: mergedEls,
          customTexts: Array.isArray(saved.customTexts) ? saved.customTexts : [],
          customShapes: Array.isArray(saved.customShapes) ? saved.customShapes : [],
          customImages: Array.isArray(saved.customImages) ? saved.customImages : [],
          customPaths: Array.isArray(saved.customPaths) ? saved.customPaths : [],
          layerOrder: Array.isArray(saved.layerOrder) ? saved.layerOrder : [],
          nomorSertifikat: saved.nomorSertifikat || def.nomorSertifikat
        };
      }
    } catch {}
    return def;
  })();

  // Cache Cap Legal QR yang sudah terdaftar resmi di server untuk sertifikat satuan / massal
  let activeAuthorizedQr = null; // { key, verification, qrDataUrl, verificationId }
  let activeAuthorizedBatchItems = null; // Array item massal yang sudah terdaftar QR resmi
  const getSingleQrCacheKey = () => `${config.unitId || 'smk'}|${String(config.recipientName || '').trim()}|${String(config.nomorSertifikat || '').trim()}`;
  const isCurrentCertAuthorized = () => {
    if (batchRows.length > 0) {
      return Boolean(Array.isArray(activeAuthorizedBatchItems) && activeAuthorizedBatchItems.length === batchRows.length && config.showQr === true);
    }
    return Boolean(activeAuthorizedQr && activeAuthorizedQr.key === getSingleQrCacheKey() && config.showQr === true);
  };

  let activeScreen = 'gallery'; // 'gallery' | 'preview' | 'editor' | 'projects' | 'history'
  let activeCategory = 'Semua';
  let searchQuery = '';
  let sortMode = 'default';
  let previewTemplateId = config.templateId || CERTIFICATE_TEMPLATES[0].id;
  let previewZoom = 100;
  let editorZoom = 100;
  let showGrid = false;
  let showRuler = true;
  let snapToGrid = false;
  let snapToObject = true;
  let smartGuidesEnabled = true;
  let canvasPreviewMode = false;
  let activeTool = 'select'; // 'select' | 'pan' | 'pen' | 'freedraw'
  let clipboardEntries = [];
  let sidebarCollapsed = false;
  let edLeftOpen = true;
  let edRightOpen = true;
  let leftTab = 'elements'; // 'elements' | 'assets' | 'bg' | 'batch' | 'settings'
  let bgSubTab = 'backdrop'; // 'backdrop' | 'frame'
  let assetCategory = 'Semua';
  let framePopupOpen = false;
  let framePopupTab = 'preset'; // 'preset' | 'style' | 'finish' | 'texture'
  let framePresetCategory = 'Semua';
  let framePopupPos = { left: 268, top: 68 };
  let activeFramePresetId = '';
  let rightTab = 'text'; // 'text' | 'style' | 'position'
  let selectedId = 'recipientName';
  let selectedIds = new Set(['recipientName']);
  const setSingleSelection = (id) => {
    selectedId = id || '';
    selectedIds = id ? new Set([id]) : new Set();
  };
  const toggleSelectionId = (id) => {
    if (!id) return;
    if (selectedIds.has(id)) {
      selectedIds.delete(id);
      if (selectedId === id) {
        const rest = [...selectedIds];
        selectedId = rest.length > 0 ? rest[rest.length - 1] : '';
      }
    } else {
      selectedIds.add(id);
      selectedId = id;
    }
  };
  const getActiveSelectedIds = () => {
    if (selectedIds.size > 0) return [...selectedIds];
    return selectedId ? [selectedId] : [];
  };
  let favorites = loadFavorites();

  // Batch Excel state
  let batchSheetNames = [];
  let batchActiveSheet = '';
  let batchRawBuffer = null;
  let batchFileName = '';
  let batchHeaders = [];
  let batchRows = [];
  let batchMapping = { nameCol: '', roleCol: '', extraCol: '', nomorCol: '' };
  let batchPreviewIdx = 0;

  // Transaction-Based History Manager (1 drag = 1 entry, 1 resize = 1 entry, 1 rotate = 1 entry)
  const historyMgr = createHistoryManager(60);
  const snapshotConfigState = () => JSON.stringify({
    templateId: config.templateId,
    accentColor: config.accentColor,
    secondaryColor: config.secondaryColor,
    textColor: config.textColor,
    bgMode: config.bgMode,
    bgColor1: config.bgColor1,
    bgColor2: config.bgColor2,
    bgColor3: config.bgColor3,
    bgAngle: config.bgAngle,
    bgLightGlow: config.bgLightGlow,
    bgLightColor: config.bgLightColor,
    bgShimmer: config.bgShimmer,
    bgVignette: config.bgVignette,
    bgPattern: config.bgPattern,
    bgPatternOpacity: config.bgPatternOpacity,
    bgBrightness: config.bgBrightness,
    bgContrast: config.bgContrast,
    frameColor3: config.frameColor3,
    frameStyle: config.frameStyle,
    frameFinish: config.frameFinish,
    frameTexture: config.frameTexture,
    frameWidth: config.frameWidth,
    frameInset: config.frameInset,
    frameRadius: config.frameRadius,
    frameGlow: config.frameGlow,
    frameGlowColor: config.frameGlowColor,
    frameSheen: config.frameSheen,
    frameShadow: config.frameShadow,
    frameOrnaments: config.frameOrnaments,
    title: config.title,
    subtitle: config.subtitle,
    recipientName: config.recipientName,
    preRoleText: config.preRoleText,
    roleBadge: config.roleBadge,
    bodyText: config.bodyText,
    nomorSertifikat: config.nomorSertifikat,
    eventDatePlace: config.eventDatePlace,
    elements: config.elements,
    customTexts: config.customTexts,
    customShapes: config.customShapes,
    customImages: config.customImages,
    customPaths: config.customPaths || [],
    layerOrder: config.layerOrder || []
  });
  const pushUndo = () => {
    historyMgr.pushSnapshot(snapshotConfigState());
  };
  const persistConfig = () => {
    try {
      const { customBgDataUrl, customLogoLeftUrl, customLogoRightUrl, ...rest } = config;
      localStorage.setItem(CERT_PREFS_KEY, JSON.stringify(rest));
    } catch {}
  };

  const getActiveUnitSchool = () => resolveSchoolProfileForUnit(store.getSchoolProfile(), config.unitId || 'smk');
  const getElementRefById = (id) => getObjectRef(config, id);
  const getCurrentItem = () => {
    const school = getActiveUnitSchool();
    if (batchRows.length > 0) {
      if (Array.isArray(activeAuthorizedBatchItems) && activeAuthorizedBatchItems.length === batchRows.length) {
        const idx = Math.max(0, Math.min(batchPreviewIdx, activeAuthorizedBatchItems.length - 1));
        batchPreviewIdx = idx;
        return activeAuthorizedBatchItems[idx] || null;
      }
      const items = buildCertificateBatchItems(config, batchRows, batchMapping, {
        startSequence: store.getNextOutgoingSequenceNumber?.() || 1,
        schoolProfile: school,
        authorizeQr: false
      });
      const idx = Math.max(0, Math.min(batchPreviewIdx, items.length - 1));
      batchPreviewIdx = idx;
      return items[idx] || null;
    }
    const cacheMatch = activeAuthorizedQr && activeAuthorizedQr.key === getSingleQrCacheKey()
      ? activeAuthorizedQr
      : null;
    return {
      index: 0,
      sequenceNumber: store.getNextOutgoingSequenceNumber?.() || 1,
      recipientName: config.recipientName,
      roleBadge: config.roleBadge,
      extraInfo: '',
      nomorSertifikat: config.nomorSertifikat,
      bodyText: config.bodyText,
      verification: cacheMatch?.verification || null,
      qrDataUrl: (config.showQr === true && cacheMatch?.qrDataUrl) ? cacheMatch.qrDataUrl : ''
    };
  };

  const applyTemplateToConfig = (tplId) => {
    const tpl = getCertificateTemplateById(tplId);
    config = buildConfigFromTemplate(config, tpl, { applySampleCopy: false });
    persistConfig();
  };

  const CONFIG_KEY_BY_EL_ID = {
    title: 'title',
    subtitle: 'subtitle',
    preRole: 'preRoleText',
    recipientName: 'recipientName',
    roleBadge: 'roleBadge',
    bodyText: 'bodyText',
    nomor: 'nomorSertifikat'
  };

  const renderItemToJpegPage = async (item, school) => {
    const off = document.createElement('canvas');
    await renderCertificateToCanvas(off, config, item, school, { interactive: false });
    const jpegUrl = off.toDataURL('image/jpeg', 0.92);
    const b64 = jpegUrl.split(',')[1] || '';
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
    return {
      jpegBytes: bytes,
      widthPx: off.width,
      heightPx: off.height,
      paperSize: config.paperSize || 'a4',
      orientation: 'landscape'
    };
  };

  const registerCapLegalItems = async (items, school, { progText, progFill } = {}) => {
    const isBatch = items.length > 1 || batchRows.length > 0;
    const token = getStoredAuthToken();
    if (!token) {
      throw new Error('Silakan login resmi terlebih dahulu agar Cap Legal QR terdaftar di server cloud dan muncul ASLI saat di-scan.');
    }

    if (progText) progText.textContent = `Mendaftarkan ${items.length} Cap Legal QR Asli ke server...`;
    if (progFill) progFill.style.width = '22%';
    const payloads = items.map(it => it.verification).filter(Boolean);
    if (payloads.length === 1) {
      const regRes = await registerVerificationInCloud(payloads[0]);
      if (!regRes?.ok) {
        throw new Error(regRes?.error || 'Gagal mendaftarkan Cap Legal QR ke server verifikasi.');
      }
    } else if (payloads.length > 1) {
      const batchRes = await registerBatchVerificationsInCloud(payloads, {
        onProgress: (p) => { if (progText) progText.textContent = `Mendaftarkan Cap Legal QR (${p.processed}/${p.total})...`; }
      });
      if (!batchRes?.ok) {
        throw new Error(batchRes?.error || `Pendaftaran Cap Legal QR massal belum lengkap (${batchRes?.registeredCount || 0}/${payloads.length}).`);
      }
    }

    const first = items[0];
    if (isBatch) {
      activeAuthorizedBatchItems = items;
    } else if (first?.verification?.verificationId) {
      activeAuthorizedQr = {
        key: getSingleQrCacheKey(),
        verification: first.verification,
        qrDataUrl: first.qrDataUrl,
        verificationId: first.verification.verificationId
      };
    }
    config.showQr = true;
    if (config.elements?.qrBlock) config.elements.qrBlock.visible = true;
    persistConfig();

    if (progText) progText.textContent = 'Mencatat arsip ke Surat Keluar...';
    if (progFill) progFill.style.width = '94%';
    const outgoingEntry = {
      id: `out-cert-${Date.now()}`,
      unitId: config.unitId || 'smk',
      sequenceNumber: first.sequenceNumber,
      typeCode: 'SERT',
      nomorSurat: isBatch ? `${first.nomorSertifikat} s.d. ${items[items.length - 1].nomorSertifikat}` : first.nomorSertifikat,
      title: isBatch ? `${config.title} (${items.length} Peserta — ${config.eventName})` : `${config.title} — ${first.recipientName}`,
      recipientName: isBatch ? `Gabungan ${items.length} Peserta (${first.recipientName} dkk.)` : first.recipientName,
      perihal: config.eventName || 'Penerbitan Sertifikat',
      tanggalSurat: config.eventDatePlace || '',
      signerRole: config.signerRole || 'kepala_sekolah',
      signerTitle: config.signerTitle || school.principalTitle,
      signerName: config.signerName || school.principalName,
      signerNip: config.signerNip || school.principalNip || '-',
      verificationId: first.verification?.verificationId || '',
      verificationUrl: first.verification?.verificationUrl || '',
      verificationStatement: first.verification?.verificationStatement || '',
      verificationDetails: first.verification?.details || [],
      qrDataUrl: first.qrDataUrl || '',
      cloudSynced: true,
      isVerifiedSah: true,
      verificationStatus: 'sah',
      isMailMergeBatch: isBatch,
      mailMergeCount: items.length,
      mailMergeVerifications: isBatch
        ? items.map(it => ({
            recipientName: it.recipientName,
            nomorSurat: it.nomorSertifikat,
            verificationId: it.verification?.verificationId || '',
            verificationUrl: it.verification?.verificationUrl || ''
          }))
        : []
    };

    const cloudRes = await recordOutgoingCloud({
      entry: outgoingEntry,
      authorizeSah: true,
      signerRole: config.signerRole || 'kepala_sekolah',
      verificationPayload: first.verification,
      qrDataUrl: first.qrDataUrl,
      schoolProfile: school,
      unitId: config.unitId || 'smk'
    });
    if (cloudRes?.ok) {
      if (cloudRes.syncRev) setLastKnownSyncRev(cloudRes.syncRev);
      if (cloudRes.item) store.addOutgoingLetter({ ...outgoingEntry, ...cloudRes.item, cloudSynced: true });
    } else {
      // Tetap simpan catatan lokal karena QR sudah terverifikasi terdaftar di /verify-letter
      store.addOutgoingLetter(outgoingEntry);
    }

    // Aktifkan menu cek hasil scan & perbarui tombol Sahkan di topbar
    const testBtn = container.querySelector('#act-cpro-test-scan');
    if (testBtn && first?.verification?.verificationId) {
      testBtn.classList.remove('hidden');
      testBtn.dataset.vid = first.verification.verificationId;
    }
    const sahkanBtn = container.querySelector('#btn-cpro-finish-sahkan');
    if (sahkanBtn) {
      sahkanBtn.innerHTML = `${uiIcon('checkCircle', 13)} <span>Cap Legal Aktif</span>`;
    }
    const chkQr = container.querySelector('#cpro-chk-qr');
    if (chkQr) chkQr.checked = true;
    return first?.verification?.verificationId || '';
  };

  /**
   * Tombol "Sahkan QR": HANYA menerbitkan & memunculkan Cap Legal QR Asli di kanvas (TIDAK langsung mengunduh).
   */
  const authorizeCapLegalOnlyAction = async () => {
    const curState = store.getState();
    if (curState.authUser && !['admin', 'kepsek', 'tu'].includes(curState.authUser.role)) {
      const signPerm = canSignWithRole(curState.authUser, curState.authPermissions, config.signerRole || 'kepala_sekolah');
      if (!signPerm.allowed) {
        showToast(signPerm.reason || 'Akun Anda tidak memiliki hak menerbitkan Cap Legal QR sertifikat.', 'error');
        return false;
      }
    }
    if (isCurrentCertAuthorized()) {
      setSingleSelection('qrBlock');
      showToast('Cap Legal QR Asli sudah aktif & muncul di pojok kanan bawah. Silakan klik Unduh / Cetak jika pekerjaan selesai.', 'info');
      return true;
    }

    // Jika sudah pernah disahkan untuk peserta/batch yang sama dan sempat disembunyikan, tampilkan ulang tanpa duplikat arsip
    const isBatchMode = batchRows.length > 0;
    const hasExistingSingle = !isBatchMode && activeAuthorizedQr && activeAuthorizedQr.key === getSingleQrCacheKey();
    const hasExistingBatch = isBatchMode && Array.isArray(activeAuthorizedBatchItems) && activeAuthorizedBatchItems.length === batchRows.length;
    if (hasExistingSingle || hasExistingBatch) {
      config.showQr = true;
      if (config.elements?.qrBlock) config.elements.qrBlock.visible = true;
      persistConfig();
      setSingleSelection('qrBlock');
      const sahkanBtn = container.querySelector('#btn-cpro-finish-sahkan');
      if (sahkanBtn) sahkanBtn.innerHTML = `${uiIcon('checkCircle', 13)} <span>Cap Legal Aktif</span>`;
      const chkQr = container.querySelector('#cpro-chk-qr');
      if (chkQr) chkQr.checked = true;
      showToast('Cap Legal QR Asli ditampilkan kembali di pojok kanan bawah.', 'success');
      return true;
    }

    const school = getActiveUnitSchool();
    const startSeq = store.getNextOutgoingSequenceNumber?.() || 1;
    const isBatch = batchRows.length > 0;
    const items = isBatch
      ? buildCertificateBatchItems(config, batchRows, batchMapping, {
          startSequence: startSeq,
          schoolProfile: school,
          authorizeQr: true
        })
      : (() => {
          const single = getCurrentItem();
          const rec = buildCertificateVerificationRecord(config, single, school);
          return [{ ...single, verification: rec.payload, qrDataUrl: rec.qrDataUrl }];
        })();

    if (items.length === 0) {
      showToast('Tidak ada peserta valid untuk disahkan.', 'warning');
      return false;
    }

    const progWrap = container.querySelector('#cpro-progress-wrap');
    const progText = container.querySelector('#cpro-progress-text');
    const progFill = container.querySelector('#cpro-progress-fill');
    progWrap?.classList.remove('hidden');

    try {
      const vid = await registerCapLegalItems(items, school, { progText, progFill });
      if (progFill) progFill.style.width = '100%';
      setSingleSelection('qrBlock');
      showToast(
        isBatch
          ? `${items.length} Cap Legal QR Asli berhasil diterbitkan & muncul di kanvas! Silakan cek posisi lalu klik Unduh / Cetak.`
          : `Cap Legal QR Asli (${vid}) berhasil diterbitkan & muncul di pojok kanan bawah! Silakan cek posisi lalu klik Unduh / Cetak.`,
        'success'
      );
      return true;
    } catch (err) {
      showToast(`Gagal menerbitkan Cap Legal QR: ${err?.message || 'error'}`, 'error');
      return false;
    } finally {
      progWrap?.classList.add('hidden');
    }
  };

  /**
   * Tombol "Unduh PNG": Ekspor persis seperti tampilan kanvas saat ini (tanpa QR jika belum disahkan, atau dengan Cap Legal QR jika sudah disahkan).
   */
  const exportPngAction = async () => {
    const school = getActiveUnitSchool();
    const item = getCurrentItem();
    try {
      const off = document.createElement('canvas');
      await renderCertificateToCanvas(off, config, item, school, { interactive: false });
      off.toBlob((blob) => {
        if (!blob) return;
        const safe = String(item?.recipientName || 'Sertifikat').replace(/[^a-zA-Z0-9_-]+/g, '_');
        const hasQr = config.showQr === true && Boolean(item?.verification?.verificationId);
        const prefix = hasQr ? 'Sertifikat_CapLegal' : 'Sertifikat';
        downloadFile(blob, `${prefix}_${safe}.png`, 'image/png');
        showToast(
          hasQr
            ? `PNG resolusi tinggi + Cap Legal QR Asli (${item.verification.verificationId}) berhasil diunduh.`
            : 'Sertifikat PNG resolusi tinggi berhasil diunduh (tanpa barcode QR).',
          'success'
        );
      }, 'image/png');
    } catch (err) {
      showToast(`Gagal mengekspor PNG: ${err?.message || 'error'}`, 'error');
    }
  };

  const resolveItemsForOutput = (school) => {
    const isBatch = batchRows.length > 0;
    if (isBatch) {
      if (config.showQr === true && Array.isArray(activeAuthorizedBatchItems) && activeAuthorizedBatchItems.length === batchRows.length) {
        return activeAuthorizedBatchItems;
      }
      return buildCertificateBatchItems(config, batchRows, batchMapping, {
        startSequence: store.getNextOutgoingSequenceNumber?.() || 1,
        schoolProfile: school,
        authorizeQr: false
      });
    }
    return [getCurrentItem()];
  };

  /**
   * Tombol "Unduh PDF": Ekspor persis sesuai kondisi kanvas (tanpa QR jika belum disahkan, atau dengan Cap Legal QR jika sudah disahkan).
   */
  const exportPdfAction = async () => {
    const school = getActiveUnitSchool();
    const isBatch = batchRows.length > 0;
    const items = resolveItemsForOutput(school);
    if (items.length === 0) {
      showToast('Tidak ada peserta valid untuk diekspor.', 'warning');
      return;
    }

    const progWrap = container.querySelector('#cpro-progress-wrap');
    const progText = container.querySelector('#cpro-progress-text');
    const progFill = container.querySelector('#cpro-progress-fill');
    progWrap?.classList.remove('hidden');

    try {
      const pages = [];
      for (let i = 0; i < items.length; i += 1) {
        if (progText) progText.textContent = `Merender PDF halaman ${i + 1} / ${items.length}...`;
        if (progFill) progFill.style.width = `${15 + Math.round(((i + 1) / items.length) * 80)}%`;
        pages.push(await renderItemToJpegPage(items[i], school));
      }

      const pdfBlob = buildPdfFromJpegPages(pages, 'blob');
      const hasQr = config.showQr === true && Boolean(items[0]?.verification?.verificationId);
      const prefix = hasQr ? 'Sertifikat_CapLegal' : 'Sertifikat';
      const fname = isBatch
        ? `${prefix}_Massal_${items.length}_Peserta.pdf`
        : `${prefix}_${String(items[0].recipientName).replace(/[^a-zA-Z0-9_-]+/g, '_')}.pdf`;
      downloadFile(pdfBlob, fname, 'application/pdf');

      if (progFill) progFill.style.width = '100%';
      showToast(
        hasQr
          ? `PDF (${items.length} hal) dengan Cap Legal QR Asli berhasil diunduh.`
          : `PDF (${items.length} hal Landscape) berhasil diunduh (tanpa barcode QR).`,
        'success'
      );
    } catch (err) {
      showToast(`Gagal mengekspor PDF: ${err?.message || 'error'}`, 'error');
    } finally {
      progWrap?.classList.add('hidden');
    }
  };

  /**
   * Tombol "Cetak Sertifikat": Membuka dialog cetak presisi ukuran penuh Landscape (A4/F4).
   */
  const printCertificatesAction = async () => {
    const school = getActiveUnitSchool();
    const items = resolveItemsForOutput(school);
    if (items.length === 0) {
      showToast('Tidak ada sertifikat untuk dicetak.', 'warning');
      return;
    }
    const progWrap = container.querySelector('#cpro-progress-wrap');
    const progText = container.querySelector('#cpro-progress-text');
    const progFill = container.querySelector('#cpro-progress-fill');
    progWrap?.classList.remove('hidden');
    try {
      const dataUrls = [];
      for (let i = 0; i < items.length; i += 1) {
        if (progText) progText.textContent = `Menyiapkan cetak halaman ${i + 1} / ${items.length}...`;
        if (progFill) progFill.style.width = `${15 + Math.round(((i + 1) / items.length) * 80)}%`;
        const off = document.createElement('canvas');
        await renderCertificateToCanvas(off, config, items[i], school, { interactive: false });
        dataUrls.push(off.toDataURL('image/jpeg', 0.94));
      }
      const win = window.open('', '_blank', 'width=1100,height=780');
      if (!win) {
        showToast('Popup cetak diblokir browser. Izinkan popup atau gunakan Unduh PDF.', 'warning');
        return;
      }
      const pageSizeCss = config.paperSize === 'f4' ? '330mm 215mm' : 'A4 landscape';
      win.document.write(`<!doctype html><html><head><title>Cetak Sertifikat</title><style>
        @page { size: ${pageSizeCss}; margin: 0; }
        html, body { margin: 0; padding: 0; background: #fff; }
        .sheet { width: 100vw; height: 100vh; page-break-after: always; display: flex; align-items: center; justify-content: center; overflow: hidden; }
        .sheet:last-child { page-break-after: auto; }
        img { width: 100%; height: 100%; object-fit: contain; display: block; }
      </style></head><body>
        ${dataUrls.map(src => `<div class="sheet"><img src="${src}"></div>`).join('')}
        <script>window.onload = () => setTimeout(() => { window.focus(); window.print(); }, 250);</script>
      </body></html>`);
      win.document.close();
    } catch (err) {
      showToast(`Gagal menyiapkan cetak: ${err?.message || 'error'}`, 'error');
    } finally {
      progWrap?.classList.add('hidden');
    }
  };

  const saveCurrentProject = () => {
    const projects = loadSavedProjects();
    const { customBgDataUrl, customLogoLeftUrl, customLogoRightUrl, ...cleanCfg } = config;
    const proj = {
      id: `proj-${Date.now()}`,
      name: `${config.title} — ${config.eventName || config.recipientName}`.slice(0, 80),
      templateId: config.templateId,
      updatedAt: new Date().toISOString(),
      config: cleanCfg
    };
    saveProjectsList([proj, ...projects]);
    showToast('Proyek sertifikat berhasil disimpan ke "Proyek Saya".', 'success');
  };

  // =========================================================================
  // RENDER SHELL UTAMA CERTIPRO
  // =========================================================================
  const renderApp = () => {
    const displayName = user?.displayName || user?.username || 'Administrator';
    const initials = displayName.split(/\s+/).slice(0, 2).map(w => w[0] || '').join('').toUpperCase() || 'AD';
    const isEditorScreen = activeScreen === 'editor';
    const activeTpl = getCertificateTemplateById(config.templateId);

    container.innerHTML = `
      <div class="cpro-shell">
        <!-- LEFT ROYAL NAVY SIDEBAR (COLLAPSIBLE) -->
        <aside class="cpro-sidebar ${sidebarCollapsed ? 'is-collapsed' : ''}" id="cpro-sidebar">
          <div class="cpro-brand">
            <div class="cpro-brand-icon" title="CertiPro">${uiIcon('award', 19)}</div>
            <div class="cpro-brand-text">
              <strong>CertiPro</strong>
              <small>Design · Create · Print</small>
            </div>
            <button type="button" id="btn-cpro-toggle-sidebar" class="cpro-collapse-btn" title="${sidebarCollapsed ? 'Buka Sidebar' : 'Ciutkan Sidebar'}" aria-label="Buka/Tutup Sidebar">
              ${uiIcon(sidebarCollapsed ? 'panelLeftOpen' : 'panelLeftClose', 15)}
            </button>
          </div>

          <nav class="cpro-nav" aria-label="Menu CertiPro">
            <button type="button" class="cpro-nav-item ${activeScreen === 'gallery' ? 'is-active' : ''}" data-cpro-nav="gallery" title="Galeri Template">
              ${uiIcon('grid', 15)} <span>Template</span>
            </button>
            <button type="button" class="cpro-nav-item ${activeScreen === 'editor' ? 'is-active' : ''}" data-cpro-nav="editor" title="Editor Studio">
              ${uiIcon('edit', 15)} <span>Editor Studio</span>
            </button>
            <button type="button" class="cpro-nav-item ${activeScreen === 'projects' ? 'is-active' : ''}" data-cpro-nav="projects" title="Proyek Saya">
              ${uiIcon('folder', 15)} <span>Proyek Saya</span>
            </button>
            <button type="button" class="cpro-nav-item ${activeScreen === 'history' ? 'is-active' : ''}" data-cpro-nav="history" title="Riwayat Sertifikat SAH">
              ${uiIcon('history', 15)} <span>Riwayat SAH</span>
            </button>
            <button type="button" class="cpro-nav-item" id="btn-cpro-open-batch" title="Generate Massal Excel">
              ${uiIcon('spreadsheet', 15)} <span>Massal Excel</span>
            </button>
          </nav>

          <div class="cpro-sidebar-spacer"></div>

          <div class="cpro-ai-promo-card">
            <div class="cpro-ai-promo-icon">${uiIcon('sparkle', 17)}</div>
            <strong>AI &amp; QR SAH</strong>
            <p>Redaksi otomatis &amp; cetak massal ber-QR.</p>
            <button type="button" id="btn-cpro-quick-ai" class="cpro-gold-btn">Buat AI →</button>
          </div>

          ${onExitToWord ? `
            <button type="button" id="btn-cpro-back-word-side" class="cpro-back-word-btn" title="Kembali ke Word Pro">
              ${uiIcon('chevronLeft', 14)} <span>Ke Word Pro</span>
            </button>
          ` : ''}
        </aside>

        <!-- RIGHT MAIN AREA -->
        <div class="cpro-main">
          <!-- UNIFIED COMPACT TOP HEADER BAR -->
          <header class="cpro-topbar ${isEditorScreen ? 'is-editor-bar' : ''}">
            <div class="cpro-topbar-left">
              <button type="button" id="btn-cpro-top-sidebar" class="btn btn-xs btn-secondary" title="Buka/Tutup Sidebar" aria-label="Buka/Tutup Sidebar">${uiIcon(sidebarCollapsed ? 'panelLeftOpen' : 'panelLeftClose', 14)}</button>
              <button type="button" id="btn-cpro-mobile-nav" class="btn btn-xs btn-secondary cpro-mobile-only" aria-label="Menu">${uiIcon('list', 14)}</button>
              ${isEditorScreen ? `
                <button type="button" id="btn-cpro-ed-back" class="btn btn-xs btn-secondary" title="Kembali ke Galeri Template">← Kembali</button>
                <div class="cpro-topbar-ed-title" title="${escapeHtml(activeTpl.name)}">
                  <strong>${escapeHtml(activeTpl.name)}</strong>
                  <span>· Editor</span>
                </div>
              ` : `
                <div class="cpro-search-box">
                  ${uiIcon('search', 14)}
                  <input type="text" id="cpro-global-search" placeholder="Cari template sertifikat (lomba, seminar, tahfidz)..." value="${escapeHtml(searchQuery)}">
                </div>
              `}
            </div>
            <div class="cpro-topbar-right">
              ${isEditorScreen ? `
                <button type="button" id="btn-cpro-reset-all" class="btn btn-xs btn-secondary" title="Reset Desain ke Awal Template">${uiIcon('reset', 13)} <span class="cpro-hide-md">Reset</span></button>
                <button type="button" id="btn-cpro-save-proj" class="btn btn-xs btn-secondary" title="Simpan Draft / Proyek">${uiIcon('save', 13)} <span class="cpro-hide-md">Simpan</span></button>
                <button type="button" id="btn-cpro-ed-preview" class="btn btn-xs btn-secondary" title="Preview Sertifikat">${uiIcon('eye', 13)} <span class="cpro-hide-md">Preview</span></button>
                <button type="button" id="btn-cpro-top-batch" class="btn btn-xs btn-secondary" title="Generate Massal Excel">${uiIcon('spreadsheet', 13)} <span class="cpro-hide-md">${batchRows.length > 0 ? `Massal (${batchRows.length})` : 'Massal'}</span></button>
                <button type="button" id="btn-cpro-finish-sahkan" class="btn btn-xs cpro-sahkan-btn" title="Terbitkan & Munculkan Cap Legal QR Asli di Pojok Kanan Bawah (Tidak Langsung Unduh)">${uiIcon(isCurrentCertAuthorized() ? 'checkCircle' : 'shieldCheck', 13)} <span>${isCurrentCertAuthorized() ? 'Cap Legal Aktif' : 'Sahkan QR'}</span></button>
                <div class="cpro-dl-dropdown-wrap">
                  <button type="button" id="btn-cpro-dl-toggle" class="btn btn-xs btn-primary">${uiIcon('download', 13)} <span>Unduh / Cetak ▾</span></button>
                  <div id="cpro-dl-menu" class="cpro-dl-menu hidden">
                    <button type="button" id="act-cpro-dl-png">${uiIcon('image', 14)} Unduh PNG Resolusi Tinggi</button>
                    <button type="button" id="act-cpro-dl-pdf">${uiIcon('filePdf', 14)} Unduh PDF Landscape (${batchRows.length > 0 ? `${batchRows.length} Hal` : '1 Hal'})</button>
                    <button type="button" id="act-cpro-print">${uiIcon('print', 14)} Cetak Sertifikat (Print)</button>
                    <div class="cpro-dl-sep"></div>
                    <button type="button" id="act-cpro-test-scan" class="${(activeAuthorizedQr?.verificationId || activeAuthorizedBatchItems?.[0]?.verification?.verificationId) ? '' : 'hidden'}" data-vid="${escapeHtml(activeAuthorizedQr?.verificationId || activeAuthorizedBatchItems?.[0]?.verification?.verificationId || '')}">${uiIcon('eye', 14)} Cek Halaman Hasil Scan QR ↗</button>
                  </div>
                </div>
              ` : ''}
              ${onExitToWord ? `<button type="button" id="btn-cpro-back-word" class="btn btn-xs btn-secondary" title="Kembali ke Word Pro">${uiIcon('doc', 13)} <span class="${isEditorScreen ? 'cpro-hide-lg' : ''}">Word Pro</span></button>` : ''}
              <div class="cpro-user-pill ${isEditorScreen ? 'is-compact' : ''}" title="${escapeHtml(displayName)}">
                <span class="cpro-user-avatar">${escapeHtml(initials)}</span>
                ${isEditorScreen ? '' : `<span class="cpro-user-name">${escapeHtml(displayName)}</span>`}
              </div>
            </div>
          </header>

          <!-- SCREEN CONTENT HOST -->
          <div class="cpro-content" id="cpro-screen-host"></div>
        </div>
      </div>
    `;

    // Bind Shell Navigation
    const toggleMainSidebar = () => {
      sidebarCollapsed = !sidebarCollapsed;
      const sb = container.querySelector('#cpro-sidebar');
      sb?.classList.toggle('is-collapsed', sidebarCollapsed);
      const iconHtml = uiIcon(sidebarCollapsed ? 'panelLeftOpen' : 'panelLeftClose', 15);
      const b1 = container.querySelector('#btn-cpro-toggle-sidebar');
      const b2 = container.querySelector('#btn-cpro-top-sidebar');
      if (b1) b1.innerHTML = iconHtml;
      if (b2) b2.innerHTML = iconHtml;
    };
    container.querySelector('#btn-cpro-toggle-sidebar')?.addEventListener('click', toggleMainSidebar);
    container.querySelector('#btn-cpro-top-sidebar')?.addEventListener('click', toggleMainSidebar);

    container.querySelectorAll('[data-cpro-nav]').forEach(btn => {
      btn.addEventListener('click', () => {
        activeScreen = btn.dataset.cproNav;
        if (activeScreen === 'editor') sidebarCollapsed = true;
        renderApp();
      });
    });
    container.querySelector('#btn-cpro-open-batch')?.addEventListener('click', () => {
      leftTab = 'batch';
      sidebarCollapsed = true;
      edLeftOpen = true;
      activeScreen = 'editor';
      renderApp();
    });
    container.querySelector('#btn-cpro-quick-ai')?.addEventListener('click', () => {
      leftTab = 'batch';
      sidebarCollapsed = true;
      edLeftOpen = true;
      activeScreen = 'editor';
      renderApp();
      setTimeout(() => container.querySelector('#cpro-ai-prompt')?.focus(), 100);
    });
    container.querySelector('#btn-cpro-back-word')?.addEventListener('click', () => onExitToWord?.());
    container.querySelector('#btn-cpro-back-word-side')?.addEventListener('click', () => onExitToWord?.());
    container.querySelector('#btn-cpro-mobile-nav')?.addEventListener('click', () => {
      container.querySelector('#cpro-sidebar')?.classList.toggle('is-open');
    });
    container.querySelector('#cpro-global-search')?.addEventListener('input', (e) => {
      searchQuery = e.target.value;
      if (activeScreen !== 'gallery') {
        activeScreen = 'gallery';
        renderApp();
        const inp = container.querySelector('#cpro-global-search');
        if (inp) { inp.focus(); inp.setSelectionRange(searchQuery.length, searchQuery.length); }
      } else {
        renderGalleryScreen(container.querySelector('#cpro-screen-host'));
      }
    });

    const host = container.querySelector('#cpro-screen-host');
    if (activeScreen === 'gallery') renderGalleryScreen(host);
    else if (activeScreen === 'preview') renderPreviewScreen(host);
    else if (activeScreen === 'editor') renderEditorScreen(host);
    else if (activeScreen === 'projects') renderProjectsScreen(host);
    else if (activeScreen === 'history') renderHistoryScreen(host);
  };

  // =========================================================================
  // SCREEN 1: GALERI TEMPLATE SERTIFIKAT (IMAGE 1)
  // =========================================================================
  const renderGalleryScreen = (host) => {
    const q = searchQuery.trim().toLowerCase();
    let list = CERTIFICATE_TEMPLATES.filter(t => {
      const catOk = activeCategory === 'Semua' || t.category === activeCategory;
      const qOk = !q || `${t.name} ${t.category} ${t.description}`.toLowerCase().includes(q);
      return catOk && qOk;
    });
    if (sortMode === 'az') list = [...list].sort((a, b) => a.name.localeCompare(b.name));

    host.innerHTML = `
      <div class="cpro-gallery-page">
        <!-- HERO BANNER -->
        <section class="cpro-hero-banner">
          <div class="cpro-hero-copy">
            <h1>Buat Sertifikat <span>Profesional</span><br>dengan <span>Mudah &amp; Cepat</span></h1>
            <p>Pilih template mewah, sesuaikan posisi &amp; font bebas seperti Canva, generate massal dari Excel &amp; terbitkan Barcode QR SAH dalam hitungan menit.</p>
            <div class="cpro-hero-actions">
              <button type="button" id="btn-cpro-hero-start" class="cpro-gold-btn">Mulai Sekarang →</button>
              <button type="button" id="btn-cpro-hero-batch" class="btn btn-sm cpro-hero-ghost-btn">${uiIcon('spreadsheet', 14)} Massal Excel + QR</button>
            </div>
          </div>
          <div class="cpro-hero-visual">
            <canvas id="cpro-hero-canvas" class="cpro-hero-preview-canvas"></canvas>
          </div>
        </section>

        <!-- HEADER & KATEGORI -->
        <div class="cpro-section-head">
          <div>
            <h2>Template Sertifikat (${list.length})</h2>
            <p>${CERTIFICATE_TEMPLATES.length} desain premium siap pakai untuk pendidikan, peringkat, keagamaan, kompetisi, pelatihan, seminar, atau upload sendiri.</p>
          </div>
          <button type="button" id="btn-cpro-new-blank" class="btn btn-primary">${uiIcon('plus', 15)} <span>Buat Baru</span></button>
        </div>

        <div class="cpro-filter-bar">
          <div class="cpro-cat-pills">
            ${CERTIFICATE_CATEGORIES.map(cat => `
              <button type="button" class="cpro-cat-pill ${cat === activeCategory ? 'is-active' : ''}" data-cpro-cat="${escapeHtml(cat)}">${escapeHtml(cat)}</button>
            `).join('')}
          </div>
          <select id="cpro-sort-select" class="form-control cpro-sort-select">
            <option value="default" ${sortMode === 'default' ? 'selected' : ''}>Terbaru</option>
            <option value="az" ${sortMode === 'az' ? 'selected' : ''}>Nama A–Z</option>
          </select>
        </div>

        <!-- 4-COLUMN LIVE THUMBNAIL GRID -->
        <div class="cpro-template-grid">
          ${list.map(t => `
            <article class="cpro-tpl-card" data-cpro-open-preview="${t.id}">
              <div class="cpro-tpl-thumb-wrap">
                <canvas class="cpro-tpl-thumb-canvas" data-thumb-tpl="${t.id}"></canvas>
                <div class="cpro-tpl-hover-overlay">
                  <span class="cpro-tpl-hover-pill">${uiIcon('eye', 14)} Preview Template</span>
                </div>
              </div>
              <div class="cpro-tpl-card-foot">
                <div style="min-width:0;">
                  <strong title="${escapeHtml(t.name)}">${escapeHtml(t.name)}</strong>
                  <small style="display:block;font-size:10.5px;color:#64748b;">${escapeHtml(t.category)}</small>
                </div>
                <span class="cpro-tpl-badge ${['Unggulan', 'VIP', 'Premium'].includes(t.badge) ? 'is-gold' : ''}">${escapeHtml(t.badge || t.category)}</span>
              </div>
            </article>
          `).join('')}
        </div>
      </div>
    `;

    // Render Hero Preview & Semua Thumbnail Template Secara Bertahap (Cepat & Ringan)
    const school = getActiveUnitSchool();
    const heroCanvas = host.querySelector('#cpro-hero-canvas');
    if (heroCanvas) {
      const heroCfg = buildConfigFromTemplate(createDefaultCertificateConfig(school, 1), 'peringkat-juara-emas', { applySampleCopy: true });
      void renderCertificateToCanvas(heroCanvas, heroCfg, { recipientName: 'Ahmad Fauzi', roleBadge: 'PERINGKAT 1 TERBAIK' }, school, { interactive: false, renderScale: 0.45 });
    }
    const thumbQueue = [...host.querySelectorAll('[data-thumb-tpl]')];
    const renderNextThumbChunk = () => {
      if (!host.isConnected || thumbQueue.length === 0) return;
      const chunk = thumbQueue.splice(0, 6);
      for (const cv of chunk) {
        if (!cv.isConnected) continue;
        const tid = cv.dataset.thumbTpl;
        const tpl = getCertificateTemplateById(tid);
        const tCfg = buildConfigFromTemplate(createDefaultCertificateConfig(school, 1), tpl, { applySampleCopy: true });
        void renderCertificateToCanvas(cv, tCfg, {
          recipientName: tpl.sampleRecipient || 'Budi Santoso',
          roleBadge: tpl.sampleRole || 'PESERTA TERBAIK'
        }, school, { interactive: false, renderScale: 0.32 });
      }
      if (thumbQueue.length > 0) requestAnimationFrame(renderNextThumbChunk);
    };
    requestAnimationFrame(renderNextThumbChunk);

    host.querySelector('#btn-cpro-hero-start')?.addEventListener('click', () => {
      previewTemplateId = config.templateId || 'piagam-emas-klasik';
      activeScreen = 'preview';
      renderApp();
    });
    host.querySelector('#btn-cpro-hero-batch')?.addEventListener('click', () => {
      leftTab = 'batch';
      activeScreen = 'editor';
      renderApp();
    });
    host.querySelector('#btn-cpro-new-blank')?.addEventListener('click', () => {
      activeScreen = 'editor';
      renderApp();
    });
    host.querySelectorAll('[data-cpro-cat]').forEach(btn => {
      btn.addEventListener('click', () => {
        activeCategory = btn.dataset.cproCat;
        renderGalleryScreen(host);
      });
    });
    host.querySelector('#cpro-sort-select')?.addEventListener('change', (e) => {
      sortMode = e.target.value;
      renderGalleryScreen(host);
    });
    host.querySelectorAll('[data-cpro-open-preview]').forEach(card => {
      card.addEventListener('click', () => {
        previewTemplateId = card.dataset.cproOpenPreview;
        previewZoom = 100;
        activeScreen = 'preview';
        renderApp();
      });
    });
  };

  // =========================================================================
  // SCREEN 2: PREVIEW SERTIFIKAT (IMAGE 2)
  // =========================================================================
  const renderPreviewScreen = (host) => {
    const tpl = getCertificateTemplateById(previewTemplateId);
    const isFav = favorites.has(tpl.id);
    const school = getActiveUnitSchool();

    host.innerHTML = `
      <div class="cpro-preview-page">
        <div class="cpro-breadcrumb-bar">
          <div class="cpro-breadcrumb-left">
            <button type="button" id="btn-cpro-prev-back" class="btn btn-sm btn-secondary">← Kembali</button>
            <span class="cpro-crumb-trail">Template &rsaquo; <strong>${escapeHtml(tpl.name)}</strong> &rsaquo; Preview</span>
          </div>
          <div class="cpro-mode-pills">
            <button type="button" class="cpro-pill-tab is-active">${uiIcon('eye', 14)} Preview</button>
            <button type="button" id="btn-cpro-prev-to-edit" class="cpro-pill-tab">${uiIcon('edit', 14)} Edit Template</button>
          </div>
        </div>

        <div class="cpro-page-title-row">
          <div>
            <h2>Preview Sertifikat</h2>
            <p>Pastikan desain sudah sesuai sebelum digunakan untuk sertifikat satuan atau massal Excel.</p>
          </div>
        </div>

        <div class="cpro-preview-grid">
          <!-- LARGE PREVIEW CARD -->
          <div class="cpro-preview-main-card">
            <div class="cpro-preview-canvas-box" id="cpro-prev-canvas-box">
              <canvas id="cpro-prev-large-canvas" class="cpro-prev-large-canvas" style="transform: scale(${previewZoom / 100});"></canvas>
            </div>
            <div class="cpro-preview-zoom-bar">
              <div class="cpro-zoom-pill">
                <button type="button" id="btn-cpro-prev-zout" class="btn btn-xs btn-secondary">−</button>
                <span id="cpro-prev-zlbl">${previewZoom}%</span>
                <button type="button" id="btn-cpro-prev-zin" class="btn btn-xs btn-secondary">+</button>
              </div>
              <button type="button" id="btn-cpro-prev-fs" class="btn btn-xs btn-secondary">${uiIcon('maximize', 13)} Lihat Fullscreen</button>
            </div>
          </div>

          <!-- RIGHT INFO SIDEBAR CARD -->
          <aside class="cpro-info-card">
            <h3>Informasi Template</h3>
            <div class="cpro-info-head">
              <canvas id="cpro-info-mini-canvas" class="cpro-info-mini-thumb"></canvas>
              <div>
                <strong>${escapeHtml(tpl.name)}</strong>
                <span class="cpro-tpl-badge is-gold">${escapeHtml(tpl.badge || 'Resmi')}</span>
              </div>
            </div>

            <div class="cpro-info-meta-list">
              <div><span>Kategori</span><strong>${escapeHtml(tpl.category)}</strong></div>
              <div><span>Ukuran</span><strong>A4 (297 × 210 mm) / F4</strong></div>
              <div><span>Orientasi</span><strong>Landscape</strong></div>
            </div>

            <p class="cpro-info-desc">${escapeHtml(tpl.description)}</p>

            <div class="cpro-info-features">
              <h4>Fitur Unggulan</h4>
              <ul>
                <li>${uiIcon('checkCircle', 14)} Desain resolusi tinggi siap cetak</li>
                <li>${uiIcon('checkCircle', 14)} Edit bebas posisi, font &amp; warna ala Canva</li>
                <li>${uiIcon('checkCircle', 14)} Mendukung Massal Excel &amp; QR SAH resmi</li>
              </ul>
            </div>

            <button type="button" id="btn-cpro-use-tpl" class="btn btn-primary cpro-full-btn">
              ${uiIcon('download', 15)} <span>Gunakan Template Ini →</span>
            </button>
            <button type="button" id="btn-cpro-toggle-fav" class="btn btn-secondary cpro-full-btn">
              ${isFav ? '♥ Tersimpan di Favorit' : '♡ Simpan ke Favorit'}
            </button>
          </aside>
        </div>
      </div>
    `;

    const previewCfg = buildConfigFromTemplate(createDefaultCertificateConfig(school, nextSeq), tpl, { applySampleCopy: true });
    const sampleItem = { recipientName: tpl.sampleRecipient || 'Budi Santoso', roleBadge: tpl.sampleRole || 'JUARA I' };
    void renderCertificateToCanvas(host.querySelector('#cpro-prev-large-canvas'), previewCfg, sampleItem, school, { interactive: false });
    void renderCertificateToCanvas(host.querySelector('#cpro-info-mini-canvas'), previewCfg, sampleItem, school, { interactive: false, renderScale: 0.25 });

    host.querySelector('#btn-cpro-prev-back')?.addEventListener('click', () => { activeScreen = 'gallery'; renderApp(); });
    const prevBox = host.querySelector('#cpro-prev-canvas-box');
    const prevCanvas = host.querySelector('#cpro-prev-large-canvas');
    const applyPrevZoom = (pct) => {
      previewZoom = Math.max(40, Math.min(250, Math.round(pct)));
      const lbl = host.querySelector('#cpro-prev-zlbl');
      if (lbl) lbl.textContent = `${previewZoom}%`;
      if (prevCanvas) {
        prevCanvas.style.transform = 'none';
        prevCanvas.style.width = `${previewZoom}%`;
        prevCanvas.style.maxWidth = previewZoom > 100 ? 'none' : '100%';
      }
    };
    const openInEditor = () => {
      applyTemplateToConfig(tpl.id);
      sidebarCollapsed = true;
      activeScreen = 'editor';
      renderApp();
    };
    host.querySelector('#btn-cpro-prev-to-edit')?.addEventListener('click', openInEditor);
    host.querySelector('#btn-cpro-use-tpl')?.addEventListener('click', openInEditor);
    host.querySelector('#btn-cpro-toggle-fav')?.addEventListener('click', () => {
      if (favorites.has(tpl.id)) favorites.delete(tpl.id); else favorites.add(tpl.id);
      saveFavorites(favorites);
      renderPreviewScreen(host);
    });
    host.querySelector('#btn-cpro-prev-zout')?.addEventListener('click', () => applyPrevZoom(previewZoom - 15));
    host.querySelector('#btn-cpro-prev-zin')?.addEventListener('click', () => applyPrevZoom(previewZoom + 15));
    host.querySelector('#btn-cpro-prev-fs')?.addEventListener('click', () => {
      if (prevBox?.requestFullscreen) prevBox.requestFullscreen().catch(() => {});
    });
    attachCanvasPinchAndWheelZoom({
      deskEl: prevBox,
      minZoom: 0.4,
      maxZoom: 2.5,
      getZoom: () => previewZoom / 100,
      onZoomChange: (z) => applyPrevZoom(z * 100)
    });
  };

  // =========================================================================
  // SCREEN 3: EDITOR SERTIFIKAT 3-PANEL ALA CANVA (IMAGE 3)
  // =========================================================================
  const renderEditorScreen = (host) => {
    const tpl = getCertificateTemplateById(config.templateId);
    const selectableSigners = getSelectableSignerRoles(store.getState().authUser, store.getState().authPermissions);
    let lastHitBoxes = [];
    let interactionMode = 'none'; // 'none' | 'drag' | 'resize' | 'rotate' | 'marquee' | 'pan' | 'crop-move' | 'crop-resize' | 'vec-anchor' | 'vec-handle' | 'freedraw' | 'pen-handle'
    let resizeCorner = 'se';
    let dragStartCanvas = { x: 0, y: 0 };
    let dragOrigState = {};
    let activeSmartGuides = [];
    let marqueeRect = null;
    let cropState = null; // { imageId, x, y, w, h, zoom, offsetX, offsetY, origCrop }
    let vectorEditState = null; // { pathId, selectedPointIdx, dragHandle }
    let draftPath = null; // { mode: 'pen'|'freedraw', points: [] }
    let spacePanHeld = false;
    let panStart = { clientX: 0, clientY: 0, scrollLeft: 0, scrollTop: 0 };
    let renderSeq = 0;

    host.innerHTML = `
      <div class="cpro-editor-page">
        <!-- 3-PANEL STUDIO BODY (FULL HEIGHT, TANPA HEADER/FOOTER BOROS) -->
        <div class="cpro-studio-3col ${!edLeftOpen ? 'is-left-closed' : ''} ${!edRightOpen ? 'is-right-closed' : ''}" id="cpro-studio-3col">
          <!-- LEFT PANEL: ELEMEN | ASET | LATAR | MASSAL | ATUR -->
          <aside class="cpro-ed-left ${!edLeftOpen ? 'hidden' : ''}" id="cpro-ed-left">
            <div class="cpro-panel-tabs">
              <button type="button" class="cpro-ptab ${leftTab === 'elements' ? 'is-active' : ''}" data-ltab="elements" title="Tambah Elemen">Elemen</button>
              <button type="button" class="cpro-ptab ${leftTab === 'assets' ? 'is-active' : ''}" data-ltab="assets" title="Piala, Pita, Medali & Ornamen">Aset</button>
              <button type="button" class="cpro-ptab ${leftTab === 'bg' ? 'is-active' : ''}" data-ltab="bg" title="Warna, Kombinasi, Cahaya & Kilau Latar">Latar</button>
              <button type="button" class="cpro-ptab ${leftTab === 'batch' ? 'is-active' : ''}" data-ltab="batch" title="Massal Excel & AI">Massal</button>
              <button type="button" class="cpro-ptab ${leftTab === 'settings' ? 'is-active' : ''}" data-ltab="settings" title="Pengaturan Dokumen">Atur</button>
            </div>

            <!-- TAB 1: TAMBAH ELEMEN (PERSIS IMAGE 3) -->
            <div class="cpro-panel-scroll ${leftTab === 'elements' ? '' : 'hidden'}" data-lpanel="elements">
              <div class="cpro-el-btn-list">
                <button type="button" class="cpro-el-tool-btn" id="tool-add-text"><span class="cpro-tool-ico">T</span> <span>Teks Bebas</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="recipientName"><span class="cpro-tool-ico">${uiIcon('user', 15)}</span> <span>Nama Penerima</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="logoLeft"><span class="cpro-tool-ico">${uiIcon('image', 15)}</span> <span>Logo Sekolah</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="signatureBlock"><span class="cpro-tool-ico">${uiIcon('penTool', 15)}</span> <span>Tanda Tangan</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="nomor"><span class="cpro-tool-ico">${uiIcon('hash', 15)}</span> <span>Nomor Sertifikat</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="qrBlock"><span class="cpro-tool-ico">${uiIcon('qrCode', 15)}</span> <span>Cap Legal QR Asli</span></button>
                <label class="cpro-el-tool-btn" style="cursor:pointer;">
                  <span class="cpro-tool-ico">${uiIcon('upload', 15)}</span> <span>Upload Gambar / Stempel</span>
                  <input type="file" id="cpro-upload-img" accept="image/*" class="hidden">
                </label>
                <label class="cpro-el-tool-btn" style="cursor:pointer;">
                  <span class="cpro-tool-ico">${uiIcon('gallery', 15)}</span> <span>Upload Background Canva</span>
                  <input type="file" id="cpro-upload-bg" accept="image/png,image/jpeg,image/webp" class="hidden">
                </label>
              </div>

              <!-- 13 SHAPE & VECTOR CREATOR (ICON-ONLY PALETTE) -->
              <div class="cpro-color-theme-box" style="margin-top:10px;padding-top:10px;">
                <div class="cpro-sub-label">${uiIcon('shapes', 13)} Bentuk &amp; Vektor (13 Alat)</div>
                <div class="cpro-shape-icon-grid">
                  ${CANVAS_SHAPE_TYPES.map(sh => `
                    <button type="button" class="cpro-shape-ico-btn" data-add-shape="${sh.id}" title="${escapeHtml(sh.label)}" aria-label="${escapeHtml(sh.label)}">
                      ${uiIcon(sh.icon, 16)}
                    </button>
                  `).join('')}
                  <button type="button" class="cpro-shape-ico-btn" id="tool-shape-pen" title="Pen Tool (Buat Path Vektor Bezier)" aria-label="Pen Tool">${uiIcon('penTool', 16)}</button>
                  <button type="button" class="cpro-shape-ico-btn" id="tool-shape-freedraw" title="Free Draw (Coretan Vektor Bebas)" aria-label="Free Draw">${uiIcon('pencil', 16)}</button>
                </div>
              </div>

              <div class="cpro-color-theme-box">
                <div class="cpro-sub-label">Template Warna</div>
                <div class="cpro-swatch-row">
                  ${CERTIFICATE_COLOR_PRESETS.map(p => `
                    <button type="button" class="cpro-color-dot" data-color-preset="${p.id}" style="background:${p.accent}; box-shadow: inset 0 0 0 3px ${p.secondary};" title="${escapeHtml(p.label)}"></button>
                  `).join('')}
                </div>
                <button type="button" id="btn-cpro-reset-color" class="btn btn-xs btn-secondary cpro-full-btn" style="margin-top:8px;">Reset Warna</button>
              </div>
            </div>

            <!-- TAB ASET: 20 PIALA, MEDALI, PITA, ORNAMEN & IKON SIAP PAKAI -->
            <div class="cpro-panel-scroll ${leftTab === 'assets' ? '' : 'hidden'}" data-lpanel="assets">
              <div class="cpro-sub-label">${uiIcon('award', 13)} Aset Sertifikat (Klik Pasang)</div>
              <div class="cpro-asset-cats" id="cpro-asset-cats">
                ${CERTIFICATE_ASSET_CATEGORIES.map(c => `
                  <button type="button" class="cpro-asset-cat-pill ${c === assetCategory ? 'is-active' : ''}" data-asset-cat="${escapeHtml(c)}">${escapeHtml(c)}</button>
                `).join('')}
              </div>
              <div class="cpro-asset-grid" id="cpro-asset-grid">
                ${CERTIFICATE_ASSET_LIBRARY.filter(a => assetCategory === 'Semua' || a.category === assetCategory).map(a => `
                  <button type="button" class="cpro-asset-card" data-add-asset="${escapeHtml(a.id)}" title="Pasang ${escapeHtml(a.name)} ke kanvas">
                    <img src="${escapeHtml(a.src)}" alt="${escapeHtml(a.name)}" loading="lazy">
                    <span>${escapeHtml(a.name)}</span>
                  </button>
                `).join('')}
              </div>
            </div>

            <!-- TAB LATAR & BINGKAI: STUDIO BACKGROUND + STUDIO BINGKAI -->
            <div class="cpro-panel-scroll ${leftTab === 'bg' ? '' : 'hidden'}" data-lpanel="bg">
              <div class="cpro-subtabs" style="margin-bottom:8px;">
                <button type="button" class="cpro-subtab ${bgSubTab === 'backdrop' ? 'is-active' : ''}" data-bgsub="backdrop">Latar Belakang</button>
                <button type="button" class="cpro-subtab ${bgSubTab === 'frame' ? 'is-active' : ''}" data-bgsub="frame">Bingkai &amp; Efek</button>
              </div>

              <!-- SUB-PANEL 1: LATAR BELAKANG -->
              <div data-bgsubpanel="backdrop" class="${bgSubTab === 'backdrop' ? '' : 'hidden'}" style="display:flex;flex-direction:column;gap:8px;">
                <div>
                  <div class="cpro-sub-label">${uiIcon('sparkle', 13)} Preset Kombinasi Latar</div>
                  <div class="cpro-bg-preset-grid">
                    ${CERTIFICATE_BG_PRESETS.map(bp => `
                      <button type="button" class="cpro-bg-preset-btn" data-bg-preset="${escapeHtml(bp.id)}" title="${escapeHtml(bp.label)}">
                        <div class="cpro-bg-swatch" style="background: linear-gradient(${bp.bgAngle}deg, ${bp.bgColor1}, ${bp.bgColor2}, ${bp.bgColor3});"></div>
                        <span>${escapeHtml(bp.label)}</span>
                      </button>
                    `).join('')}
                  </div>
                </div>

                <label class="cert-field">
                  <span>Mode Warna Latar</span>
                  <select id="bg-mode" class="form-control">
                    <option value="solid" ${(config.bgMode || 'solid') === 'solid' ? 'selected' : ''}>Warna Polos</option>
                    <option value="linear" ${config.bgMode === 'linear' ? 'selected' : ''}>Gradasi Linear (3 Warna)</option>
                    <option value="radial" ${config.bgMode === 'radial' ? 'selected' : ''}>Gradasi Radial / Cahaya Tengah</option>
                    <option value="silk" ${config.bgMode === 'silk' ? 'selected' : ''}>Sutra Metalik (Kilau Diagonal)</option>
                  </select>
                </label>

                <div class="cpro-bg-colors-3">
                  <label><span>Warna 1</span><input type="color" id="bg-c1" value="${escapeHtml(config.bgColor1 || '#fffdf7')}"></label>
                  <label><span>Warna 2</span><input type="color" id="bg-c2" value="${escapeHtml(config.bgColor2 || '#fef3c7')}"></label>
                  <label><span>Warna 3</span><input type="color" id="bg-c3" value="${escapeHtml(config.bgColor3 || '#ffffff')}"></label>
                </div>

                <label class="cpro-range-field">
                  <div><span>Sudut Gradasi</span><span id="bg-angle-lbl">${Number(config.bgAngle) || 135}°</span></div>
                  <input type="range" id="bg-angle" min="0" max="360" step="5" value="${Number(config.bgAngle) || 135}">
                </label>

                <label class="cpro-range-field">
                  <div><span>Cahaya / Spotlight</span><span id="bg-glow-lbl">${Number(config.bgLightGlow) || 0}%</span></div>
                  <input type="range" id="bg-glow" min="0" max="100" step="2" value="${Number(config.bgLightGlow) || 0}">
                </label>

                <div class="cpro-prop-row">
                  <span>Warna Cahaya</span>
                  <input type="color" id="bg-light-color" class="cpro-color-pill-input" value="${escapeHtml(config.bgLightColor || '#fffbeb')}">
                </div>

                <label class="cpro-range-field">
                  <div><span>Kilau &amp; Sparkle</span><span id="bg-shimmer-lbl">${Number(config.bgShimmer) || 0}%</span></div>
                  <input type="range" id="bg-shimmer" min="0" max="100" step="2" value="${Number(config.bgShimmer) || 0}">
                </label>

                <label class="cpro-range-field">
                  <div><span>Vignette Tepi</span><span id="bg-vig-lbl">${Number(config.bgVignette) || 0}%</span></div>
                  <input type="range" id="bg-vig" min="0" max="100" step="2" value="${Number(config.bgVignette) || 0}">
                </label>

                <label class="cert-field">
                  <span>Pola Tekstur Latar</span>
                  <select id="bg-pattern" class="form-control">
                    ${CERTIFICATE_BG_PATTERNS.map(p => `<option value="${p.id}" ${(config.bgPattern || 'auto') === p.id ? 'selected' : ''}>${escapeHtml(p.label)}</option>`).join('')}
                  </select>
                </label>

                <label class="cpro-range-field">
                  <div><span>Intensitas Pola</span><span id="bg-patop-lbl">${Number(config.bgPatternOpacity ?? 10)}%</span></div>
                  <input type="range" id="bg-patop" min="2" max="40" step="1" value="${Number(config.bgPatternOpacity ?? 10)}">
                </label>

                <label class="cpro-range-field">
                  <div><span>Kecerahan Latar</span><span id="bg-bright-lbl">${Number(config.bgBrightness ?? 100)}%</span></div>
                  <input type="range" id="bg-bright" min="60" max="140" step="2" value="${Number(config.bgBrightness ?? 100)}">
                </label>

                <label class="cpro-range-field">
                  <div><span>Kontras Latar</span><span id="bg-contrast-lbl">${Number(config.bgContrast ?? 100)}%</span></div>
                  <input type="range" id="bg-contrast" min="70" max="140" step="2" value="${Number(config.bgContrast ?? 100)}">
                </label>

                <button type="button" id="btn-bg-reset" class="btn btn-xs btn-secondary cpro-full-btn">↻ Reset Efek Latar</button>
              </div>

              <!-- SUB-PANEL 2: STUDIO BINGKAI (PEMICU POPUP VISUAL DRAGGABLE + KONTROL HALUS) -->
              <div data-bgsubpanel="frame" class="${bgSubTab === 'frame' ? '' : 'hidden'}" style="display:flex;flex-direction:column;gap:8px;">
                <div class="cpro-vlaunch-list">
                  <button type="button" class="cpro-vlaunch-btn" data-open-fpop="preset">
                    <canvas class="cpro-vlaunch-thumb" id="fr-thumb-preset"></canvas>
                    <div class="cpro-vlaunch-meta">
                      <small>Preset Bingkai (${CERTIFICATE_FRAME_PRESETS.length})</small>
                      <strong id="fr-lbl-preset">${escapeHtml((CERTIFICATE_FRAME_PRESETS.find(p => p.id === activeFramePresetId)?.label) || 'Pilih 32 Preset 3D')}</strong>
                    </div>
                    <span class="cpro-vlaunch-go">Pilih</span>
                  </button>

                  <button type="button" class="cpro-vlaunch-btn" data-open-fpop="style">
                    <canvas class="cpro-vlaunch-thumb" id="fr-thumb-style"></canvas>
                    <div class="cpro-vlaunch-meta">
                      <small>Model Bingkai (${CERTIFICATE_FRAME_STYLES.length})</small>
                      <strong id="fr-lbl-style">${escapeHtml((CERTIFICATE_FRAME_STYLES.find(s => s.id === (config.frameStyle || 'auto'))?.label) || 'Bawaan Template')}</strong>
                    </div>
                    <span class="cpro-vlaunch-go">Pilih</span>
                  </button>

                  <button type="button" class="cpro-vlaunch-btn" data-open-fpop="finish">
                    <canvas class="cpro-vlaunch-thumb" id="fr-thumb-finish"></canvas>
                    <div class="cpro-vlaunch-meta">
                      <small>Material Permukaan (${CERTIFICATE_FRAME_FINISHES.length})</small>
                      <strong id="fr-lbl-finish">${escapeHtml((CERTIFICATE_FRAME_FINISHES.find(f => f.id === (config.frameFinish || 'solid'))?.label) || 'Warna Solid Rapi')}</strong>
                    </div>
                    <span class="cpro-vlaunch-go">Pilih</span>
                  </button>

                  <button type="button" class="cpro-vlaunch-btn" data-open-fpop="texture">
                    <canvas class="cpro-vlaunch-thumb" id="fr-thumb-texture"></canvas>
                    <div class="cpro-vlaunch-meta">
                      <small>Serat &amp; Tekstur (${CERTIFICATE_FRAME_TEXTURES.length})</small>
                      <strong id="fr-lbl-texture">${escapeHtml((CERTIFICATE_FRAME_TEXTURES.find(t => t.id === (config.frameTexture || 'none'))?.label) || 'Halus Polos')}</strong>
                    </div>
                    <span class="cpro-vlaunch-go">Pilih</span>
                  </button>
                </div>

                <div class="cpro-bg-colors-3">
                  <label><span>Bingkai 1</span><input type="color" id="bg-accent" value="${escapeHtml(config.accentColor || '#9a3412')}"></label>
                  <label><span>Aksen 2</span><input type="color" id="bg-secondary" value="${escapeHtml(config.secondaryColor || '#d97706')}"></label>
                  <label><span>Highlight 3</span><input type="color" id="fr-c3" value="${escapeHtml(config.frameColor3 || '#fef08a')}"></label>
                </div>

                <label class="cpro-range-field">
                  <div><span>Ketebalan Bingkai</span><span id="fr-width-lbl">${Number(config.frameWidth) || 16}px</span></div>
                  <input type="range" id="fr-width" min="4" max="40" step="1" value="${Number(config.frameWidth) || 16}">
                </label>

                <label class="cpro-range-field">
                  <div><span>Jarak dari Tepi</span><span id="fr-inset-lbl">${Number(config.frameInset) || 38}px</span></div>
                  <input type="range" id="fr-inset" min="16" max="86" step="2" value="${Number(config.frameInset) || 38}">
                </label>

                <label class="cpro-range-field">
                  <div><span>Kelengkungan Sudut</span><span id="fr-rad-lbl">${Number(config.frameRadius) || 0}px</span></div>
                  <input type="range" id="fr-rad" min="0" max="48" step="2" value="${Number(config.frameRadius) || 0}">
                </label>

                <label class="cpro-range-field">
                  <div><span>Pencahayaan / Glow</span><span id="fr-glow-lbl">${Number(config.frameGlow) || 0}%</span></div>
                  <input type="range" id="fr-glow" min="0" max="100" step="2" value="${Number(config.frameGlow) || 0}">
                </label>

                <div class="cpro-prop-row">
                  <span>Warna Cahaya Bingkai</span>
                  <input type="color" id="fr-glow-color" class="cpro-color-pill-input" value="${escapeHtml(config.frameGlowColor || '#fde68a')}">
                </div>

                <label class="cpro-range-field">
                  <div><span>Kilau Metalik &amp; Sudut</span><span id="fr-sheen-lbl">${Number(config.frameSheen) || 0}%</span></div>
                  <input type="range" id="fr-sheen" min="0" max="100" step="2" value="${Number(config.frameSheen) || 0}">
                </label>

                <label class="cpro-range-field">
                  <div><span>Bayangan 3D / Timbul</span><span id="fr-shadow-lbl">${Number(config.frameShadow) || 0}%</span></div>
                  <input type="range" id="fr-shadow" min="0" max="100" step="2" value="${Number(config.frameShadow) || 0}">
                </label>

                <label style="display:flex;align-items:center;gap:6px;font-size:11.5px;font-weight:600;color:#334155;">
                  <input type="checkbox" id="fr-ornaments" ${config.frameOrnaments !== false ? 'checked' : ''}> Tampilkan Ornamen Ukiran Bingkai
                </label>

                <button type="button" id="btn-fr-reset" class="btn btn-xs btn-secondary cpro-full-btn">↻ Reset Efek Bingkai</button>
              </div>
            </div>

            <!-- TAB 2: MASSAL EXCEL & AI -->
            <div class="cpro-panel-scroll ${leftTab === 'batch' ? '' : 'hidden'}" data-lpanel="batch">
              <div class="cpro-mini-section">
                <div class="cpro-sub-label">${uiIcon('sparkle', 13)} AI Generator Redaksi</div>
                <textarea id="cpro-ai-prompt" class="form-control" rows="2" placeholder="Mis. Piagam Juara 1 Lomba Adzan tingkat SMP..."></textarea>
                <button type="button" id="btn-cpro-ai-run" class="btn btn-sm btn-primary cpro-full-btn" style="margin-top:6px;">
                  ${uiIcon('sparkle', 14)} <span>Buat Redaksi AI</span>
                </button>
              </div>

              <div class="cpro-mini-section" style="margin-top:12px;">
                <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px;">
                  <span class="cpro-sub-label" style="margin:0;">${uiIcon('spreadsheet', 13)} Massal Excel / CSV</span>
                  <button type="button" id="btn-cpro-sample-xlsx" class="btn btn-xs btn-secondary">Contoh .xlsx</button>
                </div>
                <label class="cert-dropzone">
                  ${uiIcon('upload', 16)}
                  <span id="cpro-excel-lbl">${batchFileName ? `<strong>${escapeHtml(batchFileName)}</strong> (${batchRows.length} baris)` : 'Upload file .xlsx / .csv peserta'}</span>
                  <input type="file" id="cpro-excel-file" accept=".xlsx,.csv,.txt" class="hidden">
                </label>

                <div id="cpro-sheet-wrap" class="cert-field ${batchSheetNames.length > 1 ? '' : 'hidden'}" style="margin-top:6px;">
                  <span>Sheet Excel</span>
                  <select id="cpro-sheet-sel" class="form-control">
                    ${batchSheetNames.map(s => `<option value="${escapeHtml(s)}" ${s === batchActiveSheet ? 'selected' : ''}>${escapeHtml(s)}</option>`).join('')}
                  </select>
                </div>

                <div id="cpro-map-wrap" class="${batchHeaders.length > 0 ? '' : 'hidden'}" style="margin-top:6px;display:flex;flex-direction:column;gap:5px;">
                  <label class="cert-field"><span>Kolom Nama</span><select id="cpro-map-name" class="form-control"></select></label>
                  <label class="cert-field"><span>Kolom Predikat / Juara</span><select id="cpro-map-role" class="form-control"></select></label>
                  <label class="cert-field"><span>Kolom Kelas / Asal</span><select id="cpro-map-extra" class="form-control"></select></label>
                  <label class="cert-field"><span>Kolom Nomor (Opsional)</span><select id="cpro-map-nomor" class="form-control"></select></label>
                  <button type="button" id="btn-cpro-clear-batch" class="btn btn-xs btn-secondary" style="margin-top:4px;">Kosongkan Data Massal</button>
                </div>
              </div>
            </div>

            <!-- TAB 3: PENGATURAN DOKUMEN -->
            <div class="cpro-panel-scroll ${leftTab === 'settings' ? '' : 'hidden'}" data-lpanel="settings">
              <div style="display:flex;flex-direction:column;gap:7px;">
                <label class="cert-field">
                  <span>Unit Sekolah</span>
                  <select id="cpro-set-unit" class="form-control">
                    <option value="smk" ${config.unitId === 'smk' ? 'selected' : ''}>SMK IT Al-Hawari</option>
                    <option value="smp" ${config.unitId === 'smp' ? 'selected' : ''}>SMP IT Al-Hawari</option>
                  </select>
                </label>
                <label class="cert-field">
                  <span>Ukuran Kertas</span>
                  <select id="cpro-set-paper" class="form-control">
                    <option value="a4" ${config.paperSize === 'a4' ? 'selected' : ''}>A4 Landscape</option>
                    <option value="f4" ${config.paperSize === 'f4' ? 'selected' : ''}>F4 Landscape</option>
                  </select>
                </label>
                <label class="cert-field">
                  <span>Penanda Tangan</span>
                  <select id="cpro-set-signer" class="form-control">
                    ${selectableSigners.map(opt => `<option value="${opt.id}" ${opt.id === config.signerRole ? 'selected' : ''} ${opt.allowed ? '' : 'disabled'}>${escapeHtml(opt.label)}</option>`).join('')}
                  </select>
                </label>
                <label class="cert-field"><span>Jabatan Pejabat</span><input type="text" id="cpro-set-stitle" class="form-control" value="${escapeHtml(config.signerTitle)}"></label>
                <label class="cert-field"><span>Nama Pejabat</span><input type="text" id="cpro-set-sname" class="form-control" value="${escapeHtml(config.signerName)}"></label>
                <label class="cert-field"><span>Tempat &amp; Tanggal</span><input type="text" id="cpro-set-date" class="form-control" value="${escapeHtml(config.eventDatePlace)}"></label>
                <label class="cert-field"><span>Nomor Sertifikat</span><input type="text" id="cpro-set-nomor" class="form-control" value="${escapeHtml(config.nomorSertifikat)}"></label>
                <label class="cert-field"><span>Nama Kegiatan (Arsip QR)</span><input type="text" id="cpro-set-event" class="form-control" value="${escapeHtml(config.eventName)}"></label>
                <div class="cert-toggles" style="margin-top:4px;">
                  <label><input type="checkbox" id="cpro-chk-logo" ${config.showSchoolLogo !== false ? 'checked' : ''}> Dual Logo</label>
                  <label><input type="checkbox" id="cpro-chk-sig" ${config.showSignatureImage !== false ? 'checked' : ''}> TTD</label>
                  <label><input type="checkbox" id="cpro-chk-qr" ${config.showQr === true ? 'checked' : ''}> Cap Legal QR</label>
                </div>
              </div>
            </div>
          </aside>

          <!-- CENTER CANVAS STAGE WITH ICON-ONLY TOOLBAR, RULERS & CUSTOM CONTEXT MENU -->
          <section class="cpro-ed-center" id="cpro-ed-center" tabindex="0">
            <div class="cpro-stage-toolbar" role="toolbar" aria-label="Toolbar Kanvas CertiPro">
              <!-- Panel & History -->
              <div class="cpro-st-group">
                <button type="button" id="btn-ed-toggle-left" class="cpro-tb-btn ${edLeftOpen ? 'is-active' : ''}" title="Buka/Tutup Panel Kiri" aria-label="Buka/Tutup Panel Kiri">${uiIcon('panelLeft', 17)}</button>
                <button type="button" id="btn-ed-undo" class="cpro-tb-btn" title="Undo (Ctrl+Z)" aria-label="Undo" ${historyMgr.canUndo() ? '' : 'disabled'}>${uiIcon('undo', 17)}</button>
                <button type="button" id="btn-ed-redo" class="cpro-tb-btn" title="Redo (Ctrl+Y)" aria-label="Redo" ${historyMgr.canRedo() ? '' : 'disabled'}>${uiIcon('redo', 17)}</button>
              </div>
              <span class="cpro-tb-sep" role="separator"></span>

              <!-- Interaction Tools -->
              <div class="cpro-st-group">
                <button type="button" class="cpro-tb-btn ${activeTool === 'select' ? 'is-active' : ''}" data-ctool="select" title="Pilih & Transformasi (V)" aria-label="Alat Pilih">${uiIcon('mousePointer', 17)}</button>
                <button type="button" class="cpro-tb-btn ${activeTool === 'pan' ? 'is-active' : ''}" data-ctool="pan" title="Geser Kanvas / Pan (Space+Drag)" aria-label="Geser Kanvas">${uiIcon('hand', 17)}</button>
                <button type="button" class="cpro-tb-btn ${activeTool === 'pen' ? 'is-active' : ''}" data-ctool="pen" title="Pen Tool (Buat Vector Path Bezier)" aria-label="Pen Tool">${uiIcon('spline', 17)}</button>
                <button type="button" class="cpro-tb-btn ${activeTool === 'freedraw' ? 'is-active' : ''}" data-ctool="freedraw" title="Free Draw (Coretan Vektor Bebas)" aria-label="Free Draw">${uiIcon('pencil', 17)}</button>
              </div>
              <span class="cpro-tb-sep" role="separator"></span>

              <!-- Zoom & View -->
              <div class="cpro-st-group">
                <button type="button" id="btn-ed-zout" class="cpro-tb-btn" title="Zoom Out (Ctrl+Scroll)" aria-label="Perkecil Zoom">${uiIcon('zoomOut', 17)}</button>
                <button type="button" id="btn-ed-z100" class="cpro-tb-btn" title="Zoom 100%" aria-label="Zoom 100 Persen">${uiIcon('zoomReset', 17)}</button>
                <button type="button" id="btn-ed-zin" class="cpro-tb-btn" title="Zoom In (Ctrl+Scroll)" aria-label="Perbesar Zoom">${uiIcon('zoomIn', 17)}</button>
                <button type="button" id="btn-ed-zfit" class="cpro-tb-btn" title="Fit to Screen (Sesuaikan Layar)" aria-label="Sesuaikan Layar">${uiIcon('maximize', 17)}</button>
                <button type="button" id="btn-ed-fullscreen" class="cpro-tb-btn" title="Layar Penuh (Fullscreen)" aria-label="Layar Penuh">${uiIcon('expand', 17)}</button>
                <button type="button" id="btn-ed-preview-mode" class="cpro-tb-btn ${canvasPreviewMode ? 'is-active' : ''}" title="Mode Pratinjau Bersih (Sembunyikan Panduan)" aria-label="Mode Pratinjau">${uiIcon('eye', 17)}</button>
              </div>
              <span class="cpro-tb-sep" role="separator"></span>

              <!-- Grid, Ruler & Snapping -->
              <div class="cpro-st-group">
                <button type="button" id="btn-ed-grid" class="cpro-tb-btn ${showGrid ? 'is-active' : ''}" title="Tampilkan / Sembunyikan Grid" aria-label="Toggle Grid">${uiIcon('grid', 17)}</button>
                <button type="button" id="btn-ed-ruler" class="cpro-tb-btn ${showRuler ? 'is-active' : ''}" title="Tampilkan / Sembunyikan Penggaris (Ruler)" aria-label="Toggle Penggaris">${uiIcon('ruler', 17)}</button>
                <button type="button" id="btn-ed-snap-grid" class="cpro-tb-btn ${snapToGrid ? 'is-active' : ''}" title="Snap to Grid" aria-label="Snap ke Grid">${uiIcon('magnet', 17)}</button>
                <button type="button" id="btn-ed-snap-obj" class="cpro-tb-btn ${snapToObject ? 'is-active' : ''}" title="Snap to Object" aria-label="Snap ke Objek">${uiIcon('magnetObj', 17)}</button>
                <button type="button" id="btn-ed-smart-guides" class="cpro-tb-btn ${smartGuidesEnabled ? 'is-active' : ''}" title="Smart Guides (Garis Bantu Otomatis)" aria-label="Smart Guides">${uiIcon('smartGuides', 17)}</button>
              </div>
              <span class="cpro-tb-sep" role="separator"></span>

              <!-- Alignment & Distribution -->
              <div class="cpro-st-group">
                <button type="button" class="cpro-tb-btn" data-calign="left" title="Rata Kiri (Align Left)" aria-label="Rata Kiri">${uiIcon('alignObjLeft', 17)}</button>
                <button type="button" class="cpro-tb-btn" data-calign="center" title="Rata Tengah Horizontal (Align Center)" aria-label="Rata Tengah Horizontal">${uiIcon('alignObjCenter', 17)}</button>
                <button type="button" class="cpro-tb-btn" data-calign="right" title="Rata Kanan (Align Right)" aria-label="Rata Kanan">${uiIcon('alignObjRight', 17)}</button>
                <button type="button" class="cpro-tb-btn" data-calign="top" title="Rata Atas (Align Top)" aria-label="Rata Atas">${uiIcon('alignObjTop', 17)}</button>
                <button type="button" class="cpro-tb-btn" data-calign="middle" title="Rata Tengah Vertikal (Align Middle)" aria-label="Rata Tengah Vertikal">${uiIcon('alignObjMiddle', 17)}</button>
                <button type="button" class="cpro-tb-btn" data-calign="bottom" title="Rata Bawah (Align Bottom)" aria-label="Rata Bawah">${uiIcon('alignObjBottom', 17)}</button>
                <button type="button" class="cpro-tb-btn" data-cdist="horizontal" title="Distribusi Horizontal Merata (Min 3 Objek)" aria-label="Distribusi Horizontal">${uiIcon('distributeH', 17)}</button>
                <button type="button" class="cpro-tb-btn" data-cdist="vertical" title="Distribusi Vertikal Merata (Min 3 Objek)" aria-label="Distribusi Vertikal">${uiIcon('distributeV', 17)}</button>
                <button type="button" class="cpro-tb-btn" data-cequal="width" title="Samakan Lebar (Equal Width)" aria-label="Samakan Lebar">${uiIcon('equalWidth', 17)}</button>
                <button type="button" class="cpro-tb-btn" data-cequal="height" title="Samakan Tinggi (Equal Height)" aria-label="Samakan Tinggi">${uiIcon('equalHeight', 17)}</button>
                <button type="button" class="cpro-tb-btn" data-calign="center-page" title="Pusatkan ke Halaman (Center to Page)" aria-label="Pusatkan ke Halaman">${uiIcon('target', 17)}</button>
              </div>

              <!-- Batch & Right Panel -->
              <div class="cpro-st-group cpro-st-right">
                <div class="cert-batch-nav ${batchRows.length > 0 ? '' : 'hidden'}" id="cpro-batch-nav">
                  <button type="button" id="btn-cpro-bprev" class="cpro-tb-btn" title="Peserta Sebelumnya" aria-label="Peserta Sebelumnya">${uiIcon('chevronLeft', 16)}</button>
                  <span id="cpro-batch-lbl" class="cpro-batch-counter" title="Nomor Peserta Massal">${batchPreviewIdx + 1}/${Math.max(1, batchRows.length)}</span>
                  <button type="button" id="btn-cpro-bnext" class="cpro-tb-btn" title="Peserta Berikutnya" aria-label="Peserta Berikutnya">${uiIcon('chevronRight', 16)}</button>
                </div>
                <button type="button" id="btn-ed-toggle-right" class="cpro-tb-btn ${edRightOpen ? 'is-active' : ''}" title="Buka/Tutup Panel Properti" aria-label="Buka/Tutup Panel Properti">${uiIcon('panelRight', 17)}</button>
              </div>
            </div>

            <!-- FLOATING MODE BAR: IMAGE CROP (ICON-ONLY) -->
            <div id="cpro-crop-bar" class="cpro-mode-bar hidden" role="toolbar" aria-label="Mode Potong Gambar">
              <span class="cpro-mode-ico" title="Mode Potong Gambar (Geser gambar atau tarik sudut)">${uiIcon('crop', 16)}</span>
              <input type="range" id="cpro-crop-zoom" min="1" max="3" step="0.05" value="1" title="Perbesar / Perkecil Gambar di Dalam Frame" aria-label="Zoom Crop">
              <button type="button" id="btn-crop-confirm" class="cpro-tb-btn is-active" title="Terapkan Potongan (Enter)" aria-label="Konfirmasi Crop">${uiIcon('check', 17)}</button>
              <button type="button" id="btn-crop-cancel" class="cpro-tb-btn is-danger" title="Batal Crop (Escape)" aria-label="Batal Crop">${uiIcon('x', 17)}</button>
            </div>

            <!-- FLOATING MODE BAR: VECTOR PATH EDITOR (ICON-ONLY) -->
            <div id="cpro-vec-bar" class="cpro-mode-bar hidden" role="toolbar" aria-label="Mode Edit Vector Path">
              <button type="button" id="btn-vec-add" class="cpro-tb-btn" title="Tambah Anchor Point" aria-label="Tambah Anchor Point">${uiIcon('plus', 17)}</button>
              <button type="button" id="btn-vec-del" class="cpro-tb-btn is-danger" title="Hapus Anchor Point Terpilih" aria-label="Hapus Anchor Point">${uiIcon('trash', 17)}</button>
              <button type="button" id="btn-vec-convert" class="cpro-tb-btn" title="Ubah Smooth ↔ Corner Point" aria-label="Konversi Titik Smooth atau Corner">${uiIcon('anchorConvert', 17)}</button>
              <span class="cpro-tb-sep" role="separator"></span>
              <button type="button" id="btn-vec-toggle-close" class="cpro-tb-btn" title="Tutup / Buka Path (Close/Open)" aria-label="Tutup atau Buka Path">${uiIcon('closePath', 17)}</button>
              <button type="button" id="btn-vec-join" class="cpro-tb-btn" title="Gabungkan Path (Join Path)" aria-label="Gabungkan Path">${uiIcon('joinPath', 17)}</button>
              <button type="button" id="btn-vec-split" class="cpro-tb-btn" title="Pisahkan Path di Titik Terpilih (Split Path)" aria-label="Pisahkan Path">${uiIcon('splitPath', 17)}</button>
              <span class="cpro-tb-sep" role="separator"></span>
              <button type="button" id="btn-vec-exit" class="cpro-tb-btn is-active" title="Selesai Edit Path (Escape)" aria-label="Keluar Mode Vector">${uiIcon('check', 17)}</button>
            </div>

            <div class="cpro-ruler-stage-wrap">
              <div id="cpro-ruler-h" class="cpro-ruler-h ${showRuler ? '' : 'hidden'}"></div>
              <div class="cpro-ruler-body-row">
                <div id="cpro-ruler-v" class="cpro-ruler-v ${showRuler ? '' : 'hidden'}"></div>
                <div class="cpro-canvas-wrap" id="cpro-canvas-wrap">
                  <div class="cpro-canvas-inner" id="cpro-canvas-inner">
                    <canvas id="cpro-editor-canvas" class="cert-live-canvas is-interactive"></canvas>
                    <!-- FLOATING QUICK FORMAT PILL -->
                    <div id="cpro-float-pill" class="cpro-float-pill hidden">
                      <button type="button" id="fp-bold" title="Tebal" aria-label="Tebal"><strong>B</strong></button>
                      <button type="button" id="fp-italic" title="Miring" aria-label="Miring"><em>I</em></button>
                      <button type="button" id="fp-underline" title="Garis Bawah" aria-label="Garis Bawah"><u>U</u></button>
                      <button type="button" id="fp-center" title="Tengah Kanvas" aria-label="Tengah Kanvas">${uiIcon('alignObjCenter', 15)}</button>
                      <button type="button" id="fp-dup" title="Duplikat (Ctrl+D)" aria-label="Duplikat">${uiIcon('duplicate', 15)}</button>
                      <button type="button" id="fp-lock" title="Kunci / Buka Kunci" aria-label="Kunci Objek">${uiIcon('lock', 15)}</button>
                      <button type="button" id="fp-del" class="is-danger" title="Hapus / Sembunyikan (Delete)" aria-label="Hapus">${uiIcon('trash', 15)}</button>
                    </div>
                    <input type="text" id="cpro-inline-input" class="cert-inline-editor hidden" aria-label="Edit teks langsung">
                  </div>
                  <div id="cpro-zoom-hud" class="cpro-zoom-hud hidden">100%</div>
                </div>
              </div>
            </div>

            <!-- CUSTOM CANVAS RIGHT-CLICK CONTEXT MENU (ICON-ONLY, SCOPED TO CANVAS ONLY) -->
            <div id="cpro-ctx-menu" class="cpro-ctx-menu hidden" role="menu" aria-label="Menu Konteks Kanvas CertiPro"></div>

            <div id="cpro-progress-wrap" class="cert-progress-wrap hidden">
              <div class="cert-progress-text" id="cpro-progress-text">Memproses...</div>
              <div class="cert-progress-track"><div class="cert-progress-fill" id="cpro-progress-fill" style="width:0%"></div></div>
            </div>
          </section>

          <!-- RIGHT PANEL: PROPERTI ELEMEN (TEXT, IMAGE, SHAPE, VECTOR, LAYER & TRANSFORM) -->
          <aside class="cpro-ed-right ${!edRightOpen ? 'hidden' : ''}" id="cpro-ed-right">
            <div class="cpro-right-head">
              <span>Properti Elemen</span>
              <span id="rp-multi-badge" class="cpro-multi-badge hidden" title="Klik untuk batalkan pilihan banyak"></span>
            </div>
            <div class="cpro-panel-tabs">
              <button type="button" class="cpro-ptab ${rightTab === 'text' ? 'is-active' : ''}" data-rtab="text">Konten</button>
              <button type="button" class="cpro-ptab ${rightTab === 'style' ? 'is-active' : ''}" data-rtab="style">Gaya</button>
              <button type="button" class="cpro-ptab ${rightTab === 'position' ? 'is-active' : ''}" data-rtab="position">Posisi</button>
            </div>

            <!-- TAB KONTEN / TEKS / GAMBAR / SHAPE / VECTOR -->
            <div class="cpro-panel-scroll ${rightTab === 'text' ? '' : 'hidden'}" data-rpanel="text">
              <label class="cert-field">
                <span>Elemen Terpilih</span>
                <select id="rp-el-select" class="form-control"></select>
              </label>

              <label class="cert-field" id="rp-rename-wrap" style="margin-top:6px;">
                <span>Nama Objek (Layer)</span>
                <input type="text" id="rp-name-val" class="form-control" placeholder="Nama elemen...">
              </label>

              <!-- Quick Object Actions (Icon-Only: Group, Ungroup, Lock, Hide, Layers) -->
              <div class="cpro-obj-action-strip" role="toolbar" aria-label="Aksi Objek & Layer">
                <button type="button" id="rp-act-group" class="cpro-tb-btn" title="Grup Objek (Ctrl+G)" aria-label="Grup Objek">${uiIcon('group', 16)}</button>
                <button type="button" id="rp-act-ungroup" class="cpro-tb-btn" title="Pisahkan Grup (Ctrl+Shift+G)" aria-label="Pisahkan Grup">${uiIcon('ungroup', 16)}</button>
                <button type="button" id="rp-act-lock" class="cpro-tb-btn" title="Kunci / Buka Kunci Objek" aria-label="Kunci Objek">${uiIcon('lock', 16)}</button>
                <button type="button" id="rp-act-hide" class="cpro-tb-btn" title="Sembunyikan / Tampilkan" aria-label="Sembunyikan Objek">${uiIcon('eyeOff', 16)}</button>
                <button type="button" id="rp-act-front" class="cpro-tb-btn" title="Bawa Paling Depan (Bring to Front)" aria-label="Bawa Paling Depan">${uiIcon('bringToFront', 16)}</button>
                <button type="button" id="rp-act-forward" class="cpro-tb-btn" title="Maju 1 Layer (Bring Forward)" aria-label="Maju 1 Layer">${uiIcon('moveForward', 16)}</button>
                <button type="button" id="rp-act-backward" class="cpro-tb-btn" title="Mundur 1 Layer (Send Backward)" aria-label="Mundur 1 Layer">${uiIcon('moveBackward', 16)}</button>
                <button type="button" id="rp-act-back" class="cpro-tb-btn" title="Kirim Paling Belakang (Send to Back)" aria-label="Kirim Paling Belakang">${uiIcon('sendToBack', 16)}</button>
              </div>

              <!-- IMAGE EDITOR CONTROLS (shown when image selected) -->
              <div id="rp-image-wrap" class="cpro-prop-section hidden">
                <div id="rp-img-quality-warn" class="cpro-quality-warn hidden">${uiIcon('alertTriangle', 14)} Resolusi gambar melebihi batas ideal — berisiko pecah saat cetak.</div>
                <div class="cpro-obj-action-strip">
                  <button type="button" id="rp-img-crop" class="cpro-tb-btn" title="Mode Crop Gambar" aria-label="Crop Gambar">${uiIcon('crop', 16)}</button>
                  <button type="button" id="rp-img-replace" class="cpro-tb-btn" title="Ganti Gambar (Pertahankan Posisi & Ukuran)" aria-label="Ganti Gambar">${uiIcon('replaceImg', 16)}</button>
                  <button type="button" id="rp-img-fliph" class="cpro-tb-btn" title="Balik Horizontal" aria-label="Balik Horizontal">${uiIcon('flipH', 16)}</button>
                  <button type="button" id="rp-img-flipv" class="cpro-tb-btn" title="Balik Vertikal" aria-label="Balik Vertikal">${uiIcon('flipV', 16)}</button>
                  <button type="button" id="rp-img-reset" class="cpro-tb-btn" title="Reset Transformasi & Crop Gambar" aria-label="Reset Gambar">${uiIcon('rotateCcw', 16)}</button>
                </div>
                <input type="file" id="rp-img-replace-file" accept="image/*" class="hidden">
                <label class="cert-field">
                  <span>Mode Isi Frame</span>
                  <select id="rp-img-fit" class="form-control">
                    <option value="contain">Fit Image (Utuh)</option>
                    <option value="cover">Fill Image (Penuh)</option>
                    <option value="fill">Free Transform (Bebas)</option>
                  </select>
                </label>
                <label style="display:flex;align-items:center;gap:6px;font-size:11.5px;margin-top:4px;">
                  <input type="checkbox" id="rp-img-lock-ratio" checked> Kunci Rasio Aspek (Lock Aspect)
                </label>
                <label class="cert-field">
                  <span>Masking Bentuk</span>
                  <select id="rp-img-mask" class="form-control">
                    ${IMAGE_MASK_SHAPES.map(m => `<option value="${m.id}">${escapeHtml(m.label)}</option>`).join('')}
                  </select>
                </label>
                <div class="cert-row-2">
                  <label class="cert-field"><span>Border (px)</span><input type="number" id="rp-img-bw" class="form-control" min="0" max="40" value="0"></label>
                  <label class="cert-field"><span>Warna Border</span><input type="color" id="rp-img-bc" class="cpro-color-pill-input" value="#d97706"></label>
                </div>
                <div class="cert-row-2">
                  <label class="cert-field"><span>Radius (px)</span><input type="number" id="rp-img-rad" class="form-control" min="0" max="200" value="0"></label>
                  <label class="cert-field"><span>Shadow (px)</span><input type="number" id="rp-img-shd" class="form-control" min="0" max="60" value="0"></label>
                </div>
              </div>

              <!-- SHAPE & VECTOR PATH CONTROLS (shown when shape or vector path selected) -->
              <div id="rp-shape-wrap" class="cpro-prop-section hidden">
                <div id="rp-vec-enter-wrap" class="cpro-obj-action-strip hidden">
                  <button type="button" id="rp-vec-edit-btn" class="cpro-tb-btn is-active" title="Masuk Mode Edit Vector Path (Anchor & Bezier)" aria-label="Edit Vector Path">${uiIcon('spline', 16)}</button>
                  <button type="button" id="rp-vec-close-btn" class="cpro-tb-btn" title="Tutup / Buka Path" aria-label="Tutup atau Buka Path">${uiIcon('closePath', 16)}</button>
                </div>
                <div class="cert-row-2">
                  <label class="cert-field"><span>Warna Isi (Fill)</span><input type="color" id="rp-sh-fill" class="cpro-color-pill-input" value="#fef3c7"></label>
                  <label class="cert-field"><span>Garis (Stroke)</span><input type="color" id="rp-sh-stroke" class="cpro-color-pill-input" value="#d97706"></label>
                </div>
                <label style="display:flex;align-items:center;gap:6px;font-size:11.5px;">
                  <input type="checkbox" id="rp-sh-nofill"> Tanpa Isi (Transparan)
                </label>
                <label style="display:flex;align-items:center;gap:6px;font-size:11.5px;">
                  <input type="checkbox" id="rp-sh-grad"> Isi Gradien (Gradient Fill)
                </label>
                <div class="cert-row-2" id="rp-sh-grad-opts">
                  <label class="cert-field"><span>Warna 2</span><input type="color" id="rp-sh-grad2" class="cpro-color-pill-input" value="#f59e0b"></label>
                  <label class="cert-field"><span>Sudut (°)</span><input type="number" id="rp-sh-gdeg" class="form-control" min="0" max="360" value="135"></label>
                </div>
                <div class="cert-row-2">
                  <label class="cert-field"><span>Tebal Garis</span><input type="number" id="rp-sh-sw" class="form-control" min="0" max="40" value="3"></label>
                  <label class="cert-field">
                    <span>Gaya Garis</span>
                    <select id="rp-sh-sstyle" class="form-control">
                      <option value="solid">Solid</option>
                      <option value="dashed">Putus-putus</option>
                      <option value="dotted">Titik-titik</option>
                    </select>
                  </label>
                </div>
                <div class="cert-row-2">
                  <label class="cert-field"><span>Sudut (px)</span><input type="number" id="rp-sh-rad" class="form-control" min="0" max="200" value="0"></label>
                  <label class="cert-field"><span>Shadow (px)</span><input type="number" id="rp-sh-shd" class="form-control" min="0" max="60" value="0"></label>
                </div>
              </div>

              <label class="cert-field" id="rp-text-wrap" style="margin-top:8px;">
                <span>Isi Teks</span>
                <textarea id="rp-text-val" class="form-control" rows="2"></textarea>
              </label>

              <div id="rp-typo-wrap" style="margin-top:8px;display:flex;flex-direction:column;gap:8px;">
                <label class="cert-field">
                  <span>Font</span>
                  <select id="rp-font" class="form-control">
                    ${CERTIFICATE_FONTS.map(f => `<option value='${escapeHtml(f.family)}'>${escapeHtml(f.label)}</option>`).join('')}
                  </select>
                </label>

                <div class="cert-field">
                  <span>Ukuran Font / Elemen</span>
                  <div class="cpro-stepper">
                    <button type="button" id="rp-size-dec">−</button>
                    <input type="number" id="rp-size-val" min="10" max="1600" value="48">
                    <button type="button" id="rp-size-inc">+</button>
                  </div>
                </div>

                <div class="cpro-prop-row">
                  <span>Warna Teks</span>
                  <input type="color" id="rp-color" class="cpro-color-pill-input" value="#1e293b">
                </div>

                <div class="cpro-prop-row">
                  <span>Tebal Huruf</span>
                  <div class="cpro-seg-btns">
                    <button type="button" id="rp-bold"><strong>B</strong></button>
                    <button type="button" id="rp-italic"><em>I</em></button>
                    <button type="button" id="rp-underline"><u>U</u></button>
                  </div>
                </div>

                <div class="cpro-prop-row">
                  <span>Perataan</span>
                  <div class="cpro-seg-btns">
                    <button type="button" data-rp-align="left">${uiIcon('alignLeft', 13)}</button>
                    <button type="button" data-rp-align="center">${uiIcon('alignCenter', 13)}</button>
                    <button type="button" data-rp-align="right">${uiIcon('alignRight', 13)}</button>
                  </div>
                </div>

                <label class="cert-field">
                  <span>Efek Teks (${CERTIFICATE_TEXT_EFFECTS.length} Gaya)</span>
                  <select id="rp-effect" class="form-control">
                    ${CERTIFICATE_TEXT_EFFECTS.map(ef => `<option value="${ef.id}">${escapeHtml(ef.label)}</option>`).join('')}
                  </select>
                </label>

                <div class="cert-field">
                  <span>Jarak Huruf (px)</span>
                  <div class="cpro-stepper">
                    <button type="button" id="rp-ls-dec">−</button>
                    <input type="number" id="rp-ls-val" min="-4" max="24" value="0">
                    <button type="button" id="rp-ls-inc">+</button>
                  </div>
                </div>
              </div>
            </div>

            <!-- TAB GAYA -->
            <div class="cpro-panel-scroll ${rightTab === 'style' ? '' : 'hidden'}" data-rpanel="style">
              <div style="display:flex;flex-direction:column;gap:10px;">
                <label class="cert-field">
                  <span>Gaya Predikat / Juara</span>
                  <select id="rp-role-style" class="form-control">
                    <option value="text" ${!config.rolePillStyle ? 'selected' : ''}>Teks Klasik Tegas</option>
                    <option value="pill" ${config.rolePillStyle ? 'selected' : ''}>Lencana Kapsul</option>
                  </select>
                </label>
                <label class="cert-field">
                  <span>Transparansi Elemen (<span id="rp-op-lbl">100%</span>)</span>
                  <input type="range" id="rp-opacity" min="0.1" max="1" step="0.05" value="1">
                </label>
                <label class="cert-field">
                  <span>Warna Utama Bingkai</span>
                  <input type="color" id="rp-accent" class="cert-color-input" value="${escapeHtml(config.accentColor)}">
                </label>
                <label class="cert-field">
                  <span>Warna Emas / Sekunder</span>
                  <input type="color" id="rp-secondary" class="cert-color-input" value="${escapeHtml(config.secondaryColor)}">
                </label>
              </div>
            </div>

            <!-- TAB POSISI & TRANSFORMASI -->
            <div class="cpro-panel-scroll ${rightTab === 'position' ? '' : 'hidden'}" data-rpanel="position">
              <div style="display:flex;flex-direction:column;gap:8px;">
                <div class="cert-row-2">
                  <label class="cert-field"><span>Koordinat X (%)</span><input type="number" id="rp-pos-x" class="form-control" min="0" max="100" step="0.5"></label>
                  <label class="cert-field"><span>Koordinat Y (%)</span><input type="number" id="rp-pos-y" class="form-control" min="0" max="100" step="0.5"></label>
                </div>
                <div class="cert-row-2">
                  <label class="cert-field"><span>Lebar W (px)</span><input type="number" id="rp-dim-w" class="form-control" min="16" max="1900" step="2"></label>
                  <label class="cert-field"><span>Tinggi H (px)</span><input type="number" id="rp-dim-h" class="form-control" min="4" max="1250" step="2"></label>
                </div>
                <label class="cpro-range-field" id="rp-rot-wrap">
                  <div><span>Rotasi Objek</span><span id="rp-rot-lbl">0°</span></div>
                  <input type="range" id="rp-rot" min="-180" max="180" step="1" value="0">
                </label>
                <div class="cpro-obj-action-strip">
                  <button type="button" id="rp-flip-x-btn" class="cpro-tb-btn" title="Balik Horizontal (Flip H)" aria-label="Balik Horizontal">${uiIcon('flipH', 16)}</button>
                  <button type="button" id="rp-flip-y-btn" class="cpro-tb-btn" title="Balik Vertikal (Flip V)" aria-label="Balik Vertikal">${uiIcon('flipV', 16)}</button>
                  <button type="button" id="rp-center-x" class="cpro-tb-btn" title="Pusatkan ke Halaman" aria-label="Pusatkan ke Halaman">${uiIcon('target', 16)}</button>
                  <button type="button" id="rp-reset-tx" class="cpro-tb-btn" title="Reset Transformasi (Rotasi/Flip/Crop)" aria-label="Reset Transformasi">${uiIcon('rotateCcw', 16)}</button>
                </div>
                <label style="display:flex;align-items:center;gap:6px;font-size:12px;margin-top:4px;">
                  <input type="checkbox" id="rp-visible" checked> Tampilkan Elemen Ini
                </label>
                <label style="display:flex;align-items:center;gap:6px;font-size:12px;">
                  <input type="checkbox" id="rp-locked"> Kunci Elemen (Tidak Bisa Digeser)
                </label>
                <button type="button" id="rp-reset-pos" class="btn btn-sm btn-secondary cpro-full-btn" style="margin-top:6px;">Reset Semua Posisi Standar</button>
              </div>
            </div>
          </aside>
        </div>

        <!-- FLOATING DRAGGABLE VISUAL POPUP: STUDIO BINGKAI (32 PRESET, 18 MODEL, 14 MATERIAL, 12 SERAT) -->
        <div id="cpro-frame-popup" class="cpro-vpop ${framePopupOpen ? '' : 'hidden'}" style="left:${framePopupPos.left}px; top:${framePopupPos.top}px;">
          <div class="cpro-vpop-head" id="cpro-vpop-drag" title="Tahan & geser popup ke posisi nyaman">
            <div class="cpro-vpop-title">
              <span class="cpro-vpop-grip">⋮⋮</span>
              <strong>Studio Visual Bingkai</strong>
              <small>Geser popup bebas</small>
            </div>
            <button type="button" id="btn-cpro-vpop-close" class="cpro-vpop-close" title="Tutup">✕</button>
          </div>
          <div class="cpro-vpop-tabs">
            <button type="button" class="cpro-vpop-tab ${framePopupTab === 'preset' ? 'is-active' : ''}" data-fpoptab="preset">Preset (${CERTIFICATE_FRAME_PRESETS.length})</button>
            <button type="button" class="cpro-vpop-tab ${framePopupTab === 'style' ? 'is-active' : ''}" data-fpoptab="style">Model (${CERTIFICATE_FRAME_STYLES.length})</button>
            <button type="button" class="cpro-vpop-tab ${framePopupTab === 'finish' ? 'is-active' : ''}" data-fpoptab="finish">Material (${CERTIFICATE_FRAME_FINISHES.length})</button>
            <button type="button" class="cpro-vpop-tab ${framePopupTab === 'texture' ? 'is-active' : ''}" data-fpoptab="texture">Serat (${CERTIFICATE_FRAME_TEXTURES.length})</button>
          </div>
          <div id="cpro-vpop-cats" class="cpro-vpop-cats ${framePopupTab === 'preset' ? '' : 'hidden'}">
            ${CERTIFICATE_FRAME_PRESET_CATEGORIES.map(c => `
              <button type="button" class="cpro-asset-cat-pill ${c === framePresetCategory ? 'is-active' : ''}" data-fpopcat="${escapeHtml(c)}">${escapeHtml(c)}</button>
            `).join('')}
          </div>
          <div class="cpro-vpop-body" id="cpro-vpop-grid"></div>
        </div>
      </div>
    `;

    const canvas = host.querySelector('#cpro-editor-canvas');
    const floatPill = host.querySelector('#cpro-float-pill');
    const inlineInput = host.querySelector('#cpro-inline-input');
    const ctxMenuEl = host.querySelector('#cpro-ctx-menu');
    const cropBarEl = host.querySelector('#cpro-crop-bar');
    const vecBarEl = host.querySelector('#cpro-vec-bar');
    const rulerHEl = host.querySelector('#cpro-ruler-h');
    const rulerVEl = host.querySelector('#cpro-ruler-v');

    const syncHistoryButtons = () => {
      const uBtn = host.querySelector('#btn-ed-undo');
      const rBtn = host.querySelector('#btn-ed-redo');
      if (uBtn) uBtn.disabled = !historyMgr.canUndo();
      if (rBtn) rBtn.disabled = !historyMgr.canRedo();
    };

    const syncBatchSelectOptions = () => {
      if (batchHeaders.length === 0) return;
      const opts = `<option value="">(Tidak dipakai)</option>` + batchHeaders.map(h => `<option value="${escapeHtml(h)}">${escapeHtml(h)}</option>`).join('');
      const setMap = (id, val) => { const el = host.querySelector(id); if (el) { el.innerHTML = opts; el.value = val || ''; } };
      setMap('#cpro-map-name', batchMapping.nameCol);
      setMap('#cpro-map-role', batchMapping.roleCol);
      setMap('#cpro-map-extra', batchMapping.extraCol);
      setMap('#cpro-map-nomor', batchMapping.nomorCol);
    };
    syncBatchSelectOptions();

    const closeContextMenu = () => {
      if (ctxMenuEl) ctxMenuEl.classList.add('hidden');
    };

    const positionFloatPill = () => {
      if (!floatPill || !canvas) return;
      if (canvasPreviewMode || cropState || vectorEditState || activeTool === 'pen' || activeTool === 'freedraw') {
        floatPill.classList.add('hidden');
        return;
      }
      const selIds = getActiveSelectedIds();
      const selBoxes = selIds.map(id => lastHitBoxes.find(b => b.id === id)).filter(Boolean);
      if (selBoxes.length === 0) { floatPill.classList.add('hidden'); return; }
      const minX = Math.min(...selBoxes.map(b => b.x));
      const maxX = Math.max(...selBoxes.map(b => b.x + b.w));
      const minY = Math.min(...selBoxes.map(b => b.y));
      const rect = canvas.getBoundingClientRect();
      const wrapRect = canvas.parentElement.getBoundingClientRect();
      const sx = rect.width / Math.max(1, canvas.width);
      const sy = rect.height / Math.max(1, canvas.height);
      const leftPx = (rect.left - wrapRect.left) + ((minX + maxX) / 2) * sx;
      const topPx = Math.max(6, (rect.top - wrapRect.top) + minY * sy - 46);
      floatPill.style.left = `${leftPx}px`;
      floatPill.style.top = `${topPx}px`;
      const primaryRef = getElementRefById(selectedId || selIds[0]);
      const lockBtn = host.querySelector('#fp-lock');
      if (lockBtn) {
        lockBtn.innerHTML = uiIcon(primaryRef?.locked ? 'unlock' : 'lock', 15);
        lockBtn.classList.toggle('is-active', Boolean(primaryRef?.locked));
      }
      floatPill.classList.remove('hidden');
    };

    const syncRightInspector = () => {
      syncHistoryButtons();
      const elSel = host.querySelector('#rp-el-select');
      const allEls = [
        ...Object.values(config.elements || {}),
        ...(config.customShapes || []),
        ...(config.customPaths || []),
        ...(config.customImages || []),
        ...(config.customTexts || [])
      ];
      const activeIds = getActiveSelectedIds();
      const isMulti = activeIds.length > 1;
      const multiBadge = host.querySelector('#rp-multi-badge');
      if (multiBadge) {
        if (isMulti) {
          multiBadge.textContent = `${activeIds.length} dipilih ✕`;
          multiBadge.classList.remove('hidden');
        } else {
          multiBadge.classList.add('hidden');
        }
      }
      if (elSel) {
        const multiOpt = isMulti ? `<option value="__multi__" selected>✓ ${activeIds.length} Elemen Dipilih (Edit Massal)</option>` : '';
        elSel.innerHTML = multiOpt + allEls.map(e => {
          const prefix = e.locked ? '🔒 ' : (e.visible === false ? '🙈 ' : '');
          return `<option value="${escapeHtml(e.id)}" ${!isMulti && e.id === selectedId ? 'selected' : ''}>${prefix}${escapeHtml(e.label || e.text || e.id)}</option>`;
        }).join('');
      }
      const primaryId = selectedId || activeIds[0] || '';
      const cur = getElementRefById(primaryId);

      // Update action strip states
      const hasGroup = activeIds.some(id => Boolean(getElementRefById(id)?.groupId));
      const allLocked = activeIds.length > 0 && activeIds.every(id => Boolean(getElementRefById(id)?.locked));
      const grpBtn = host.querySelector('#rp-act-group');
      const ungrpBtn = host.querySelector('#rp-act-ungroup');
      const lockBtn = host.querySelector('#rp-act-lock');
      const hideBtn = host.querySelector('#rp-act-hide');
      if (grpBtn) grpBtn.disabled = activeIds.length < 2;
      if (ungrpBtn) ungrpBtn.disabled = !hasGroup;
      if (lockBtn) {
        lockBtn.innerHTML = uiIcon(allLocked ? 'unlock' : 'lock', 16);
        lockBtn.classList.toggle('is-active', allLocked);
      }
      if (hideBtn && cur) {
        hideBtn.innerHTML = uiIcon(cur.visible === false ? 'eye' : 'eyeOff', 16);
        hideBtn.classList.toggle('is-active', cur.visible === false);
      }

      if (!cur) return;

      const isImage = Boolean(cur.src);
      const isBoxOnly = ['logoLeft', 'logoRight', 'qrBlock'].includes(cur.id) || isImage;
      const isShape = Boolean(cur.kind && String(cur.id).startsWith('shape_'));
      const isVectorPath = Boolean(cur.isVectorPath || String(cur.id).startsWith('path_'));
      const cfgKey = CONFIG_KEY_BY_EL_ID[cur.id];
      const isCustomTxt = Boolean(cur.isCustomText || String(cur.id).startsWith('custom_'));
      const isTextLike = Boolean(cfgKey || isCustomTxt || cur.id === 'headerOrg' || cur.id === 'signatureBlock');

      // Rename field
      const nameWrap = host.querySelector('#rp-rename-wrap');
      const nameVal = host.querySelector('#rp-name-val');
      if (nameWrap && nameVal) {
        nameWrap.classList.toggle('hidden', isMulti);
        if (!isMulti && document.activeElement !== nameVal) {
          nameVal.value = cur.label || cur.id || '';
        }
      }

      // Toggle contextual property sections
      const imgWrap = host.querySelector('#rp-image-wrap');
      const shapeWrap = host.querySelector('#rp-shape-wrap');
      const vecEnterWrap = host.querySelector('#rp-vec-enter-wrap');
      const typoWrap = host.querySelector('#rp-typo-wrap');
      const textWrap = host.querySelector('#rp-text-wrap');
      const textVal = host.querySelector('#rp-text-val');

      if (imgWrap) {
        imgWrap.classList.toggle('hidden', !isImage);
        if (isImage) {
          const norm = normalizeImageObject(cur);
          const fitEl = host.querySelector('#rp-img-fit');
          if (fitEl) fitEl.value = norm.fitMode || 'contain';
          const lockRatioEl = host.querySelector('#rp-img-lock-ratio');
          if (lockRatioEl) lockRatioEl.checked = norm.lockAspect !== false;
          const maskEl = host.querySelector('#rp-img-mask');
          if (maskEl) maskEl.value = norm.maskShape || 'none';
          const bwEl = host.querySelector('#rp-img-bw');
          if (bwEl) bwEl.value = Number(norm.borderWidth) || 0;
          const bcEl = host.querySelector('#rp-img-bc');
          if (bcEl) bcEl.value = norm.borderColor || '#d97706';
          const radEl = host.querySelector('#rp-img-rad');
          if (radEl) radEl.value = Number(norm.borderRadius) || 0;
          const shdEl = host.querySelector('#rp-img-shd');
          if (shdEl) shdEl.value = Number(norm.shadowBlur) || 0;
          // Upscaling quality warning (>1.5x native image resolution)
          const warnEl = host.querySelector('#rp-img-quality-warn');
          if (warnEl) {
            const natW = Number(cur.naturalWidth) || 0;
            const natH = Number(cur.naturalHeight) || 0;
            const curBox = lastHitBoxes.find(b => b.id === cur.id);
            const isUpscaled = natW > 0 && natH > 0 && curBox && ((curBox.w > natW * 1.5) || (curBox.h > natH * 1.5));
            warnEl.classList.toggle('hidden', !isUpscaled);
          }
        }
      }

      if (shapeWrap) {
        shapeWrap.classList.toggle('hidden', !(isShape || isVectorPath));
        if (vecEnterWrap) vecEnterWrap.classList.toggle('hidden', !isVectorPath);
        if (isShape || isVectorPath) {
          const fillVal = cur.fillColor && cur.fillColor !== 'transparent' ? cur.fillColor : '#fef3c7';
          const fEl = host.querySelector('#rp-sh-fill');
          if (fEl) fEl.value = fillVal;
          const nfEl = host.querySelector('#rp-sh-nofill');
          if (nfEl) nfEl.checked = !cur.fillColor || cur.fillColor === 'transparent';
          const stEl = host.querySelector('#rp-sh-stroke');
          if (stEl) stEl.value = cur.strokeColor || cur.color || '#d97706';
          const swEl = host.querySelector('#rp-sh-sw');
          if (swEl) swEl.value = Number(cur.strokeWidth ?? 3);
          const ssEl = host.querySelector('#rp-sh-sstyle');
          if (ssEl) ssEl.value = cur.strokeStyle || 'solid';
          const radEl = host.querySelector('#rp-sh-rad');
          if (radEl) radEl.value = Number(cur.borderRadius) || 0;
          const shdEl = host.querySelector('#rp-sh-shd');
          if (shdEl) shdEl.value = Number(cur.shadowBlur) || 0;
          const grEl = host.querySelector('#rp-sh-grad');
          if (grEl) grEl.checked = Boolean(cur.gradientEnabled);
          const grOpts = host.querySelector('#rp-sh-grad-opts');
          if (grOpts) grOpts.classList.toggle('hidden', !cur.gradientEnabled || isVectorPath);
          const g2El = host.querySelector('#rp-sh-grad2');
          if (g2El) g2El.value = cur.gradientColor2 || '#f59e0b';
          const gdEl = host.querySelector('#rp-sh-gdeg');
          if (gdEl) gdEl.value = Number(cur.gradientAngle) || 135;
        }
      }

      if (textWrap && textVal) {
        const editableText = !isMulti && Boolean(cfgKey || isCustomTxt);
        textWrap.classList.toggle('hidden', !editableText);
        if (editableText && document.activeElement !== textVal) {
          textVal.value = isCustomTxt ? (cur.text || '') : String(config[cfgKey] || '');
        }
      }
      if (typoWrap) typoWrap.classList.toggle('hidden', !isTextLike && !isMulti && (isImage || isShape || isVectorPath));

      const fontEl = host.querySelector('#rp-font');
      if (fontEl && cur.fontFamily) fontEl.value = cur.fontFamily;
      const sizeEl = host.querySelector('#rp-size-val');
      if (sizeEl) sizeEl.value = isShape ? (cur.wPx || 280) : (isBoxOnly ? (cur.sizePx || 104) : (cur.fontSize || 24));
      const colEl = host.querySelector('#rp-color');
      if (colEl && cur.color) colEl.value = cur.color;

      host.querySelector('#rp-bold')?.classList.toggle('is-active', Boolean(cur.bold));
      host.querySelector('#rp-italic')?.classList.toggle('is-active', Boolean(cur.italic));
      host.querySelector('#rp-underline')?.classList.toggle('is-active', Boolean(cur.underline));
      host.querySelectorAll('[data-rp-align]').forEach(b => b.classList.toggle('is-active', b.dataset.rpAlign === (cur.align || 'center')));
      const effEl = host.querySelector('#rp-effect');
      if (effEl) effEl.value = cur.textEffect || 'none';
      const lsEl = host.querySelector('#rp-ls-val');
      if (lsEl) lsEl.value = Number(cur.letterSpacing) || 0;
      const opEl = host.querySelector('#rp-opacity');
      if (opEl) {
        const op = Number.isFinite(Number(cur.opacity)) ? Number(cur.opacity) : 1;
        opEl.value = op;
        const opLbl = host.querySelector('#rp-op-lbl');
        if (opLbl) opLbl.textContent = `${Math.round(op * 100)}%`;
      }

      const curBox = lastHitBoxes.find(b => b.id === cur.id);
      const posX = host.querySelector('#rp-pos-x');
      const posY = host.querySelector('#rp-pos-y');
      if (posX) posX.value = isVectorPath && curBox ? ((curBox.x + curBox.w / 2) / Math.max(1, canvas.width || 1754) * 100).toFixed(1) : Number(cur.xPct ?? 50).toFixed(1);
      if (posY) posY.value = isVectorPath && curBox ? ((curBox.y + curBox.h / 2) / Math.max(1, canvas.height || 1240) * 100).toFixed(1) : Number(cur.yPct ?? 50).toFixed(1);
      const dimW = host.querySelector('#rp-dim-w');
      const dimH = host.querySelector('#rp-dim-h');
      if (dimW) dimW.value = Math.round(cur.wPx || cur.sizePx || curBox?.w || 120);
      if (dimH) dimH.value = Math.round(cur.hPx || cur.sizePx || curBox?.h || 80);

      const rotEl = host.querySelector('#rp-rot');
      const rotLbl = host.querySelector('#rp-rot-lbl');
      const deg = Math.round(Number(cur.rotationDeg) || 0);
      if (rotEl) rotEl.value = deg;
      if (rotLbl) rotLbl.textContent = `${deg}°`;
      host.querySelector('#rp-flip-x-btn')?.classList.toggle('is-active', Boolean(cur.flipX));
      host.querySelector('#rp-flip-y-btn')?.classList.toggle('is-active', Boolean(cur.flipY));

      const visEl = host.querySelector('#rp-visible');
      if (visEl) visEl.checked = cur.visible !== false;
      const lockChk = host.querySelector('#rp-locked');
      if (lockChk) lockChk.checked = Boolean(cur.locked);
    };

    const redrawEditor = async () => {
      const seq = ++renderSeq;
      const item = getCurrentItem();
      const school = getActiveUnitSchool();
      if (seq !== renderSeq) return;
      lastHitBoxes = await renderCertificateToCanvas(canvas, config, item, school, {
        interactive: true,
        previewMode: canvasPreviewMode,
        selectedId,
        selectedIds,
        showGrid: showGrid && !canvasPreviewMode,
        smartGuides: activeSmartGuides,
        marqueeRect,
        cropState,
        vectorEditState,
        draftPath
      });
      positionFloatPill();
    };

    const mutateSelected = (fn, recordUndo = true) => {
      const ids = getActiveSelectedIds();
      const refs = ids.map(id => getElementRefById(id)).filter(el => el && !el.locked);
      if (refs.length === 0) return;
      if (recordUndo) pushUndo();
      for (const el of refs) {
        fn(el, refs);
      }
      persistConfig();
      syncRightInspector();
      void redrawEditor();
    };

    const selectAllElementsOnCanvas = () => {
      const allIds = lastHitBoxes
        .map(b => b.id)
        .filter(id => {
          const r = getElementRefById(id);
          return r && r.visible !== false && !r.locked;
        });
      if (allIds.length === 0) return;
      selectedIds = new Set(allIds);
      selectedId = allIds[0];
      syncRightInspector();
      void redrawEditor();
    };

    host.querySelector('#rp-multi-badge')?.addEventListener('click', () => {
      setSingleSelection(selectedId || 'recipientName');
      syncRightInspector();
      void redrawEditor();
    });

    // Panel Tab Switches
    host.querySelectorAll('[data-ltab]').forEach(btn => {
      btn.addEventListener('click', () => {
        leftTab = btn.dataset.ltab;
        host.querySelectorAll('[data-ltab]').forEach(b => b.classList.toggle('is-active', b === btn));
        host.querySelectorAll('[data-lpanel]').forEach(p => p.classList.toggle('hidden', p.dataset.lpanel !== leftTab));
      });
    });
    host.querySelectorAll('[data-rtab]').forEach(btn => {
      btn.addEventListener('click', () => {
        rightTab = btn.dataset.rtab;
        host.querySelectorAll('[data-rtab]').forEach(b => b.classList.toggle('is-active', b === btn));
        host.querySelectorAll('[data-rpanel]').forEach(p => p.classList.toggle('hidden', p.dataset.rpanel !== rightTab));
      });
    });

    // Unified Topbar Editor Actions & Download Dropdown (pakai .onclick agar idempotent saat renderEditorScreen dipanggil ulang)
    const dlMenu = container.querySelector('#cpro-dl-menu');
    const shellEl = container.querySelector('.cpro-shell');
    if (shellEl) {
      shellEl.ondragover = (e) => {
        e.preventDefault();
      };
      shellEl.ondrop = (e) => {
        e.preventDefault();
        const file = e.dataTransfer?.files?.[0];
        if (file && /^image\//i.test(file.type)) {
          const r = new FileReader();
          r.onload = () => {
            pushUndo();
            const im = createCertificateImageElement(String(r.result || ''), { label: file.name.slice(0, 22) });
            config.customImages = [...(config.customImages || []), im];
            setSingleSelection(im.id);
            persistConfig(); syncRightInspector(); void redrawEditor();
            showToast(`Gambar "${file.name}" ditambahkan ke kanvas.`, 'success');
          };
          r.readAsDataURL(file);
        }
      };
    }
    const bindTopClick = (sel, fn) => {
      const el = container.querySelector(sel);
      if (el) el.onclick = fn;
    };
    bindTopClick('#btn-cpro-ed-back', () => { activeScreen = 'gallery'; renderApp(); });
    bindTopClick('#btn-cpro-ed-preview', () => { previewTemplateId = config.templateId; activeScreen = 'preview'; renderApp(); });
    bindTopClick('#btn-cpro-save-proj', saveCurrentProject);
    bindTopClick('#btn-cpro-dl-toggle', (e) => {
      e.stopPropagation();
      dlMenu?.classList.toggle('hidden');
    });
    if (shellEl) {
      shellEl.onclick = (e) => {
        if (dlMenu && !dlMenu.classList.contains('hidden') && !e.target.closest('.cpro-dl-dropdown-wrap')) {
          dlMenu.classList.add('hidden');
        }
      };
    }
    bindTopClick('#act-cpro-dl-png', async () => { dlMenu?.classList.add('hidden'); await exportPngAction(); });
    bindTopClick('#act-cpro-dl-pdf', async () => { dlMenu?.classList.add('hidden'); await exportPdfAction(); });
    bindTopClick('#act-cpro-print', async () => { dlMenu?.classList.add('hidden'); await printCertificatesAction(); });
    bindTopClick('#act-cpro-test-scan', (e) => {
      dlMenu?.classList.add('hidden');
      const vid = e.currentTarget?.dataset?.vid
        || activeAuthorizedQr?.verificationId
        || activeAuthorizedBatchItems?.[batchPreviewIdx]?.verification?.verificationId
        || activeAuthorizedBatchItems?.[0]?.verification?.verificationId
        || '';
      if (!vid) { showToast('Belum ada Cap Legal QR yang diterbitkan.', 'warning'); return; }
      window.open(`${window.location.origin}/?v=${encodeURIComponent(vid)}`, '_blank', 'noopener');
    });
    bindTopClick('#btn-cpro-finish-sahkan', async () => {
      const ok = await authorizeCapLegalOnlyAction();
      if (ok) {
        syncRightInspector();
        void redrawEditor();
      }
    });
    bindTopClick('#btn-cpro-top-batch', () => {
      leftTab = 'batch';
      if (!edLeftOpen) {
        edLeftOpen = true;
        host.querySelector('#cpro-ed-left')?.classList.remove('hidden');
        host.querySelector('#cpro-studio-3col')?.classList.remove('is-left-closed');
        host.querySelector('#btn-ed-toggle-left')?.classList.add('is-active');
        requestAnimationFrame(() => applyEditorZoom(editorZoom));
      }
      host.querySelector('[data-ltab="batch"]')?.click();
    });
    bindTopClick('#btn-cpro-reset-all', () => {
      pushUndo();
      applyTemplateToConfig(config.templateId);
      config.customTexts = []; config.customShapes = []; config.customImages = []; config.customPaths = []; config.layerOrder = [];
      syncRightInspector();
      void redrawEditor();
      showToast('Desain dikembalikan ke kondisi awal template.', 'info');
    });

    // Left Panel: Add Elements & Color Swatches (mendukung Ctrl+Klik untuk multi-select/deselect)
    host.querySelectorAll('[data-select-el]').forEach(btn => {
      btn.addEventListener('click', (e) => {
        const targetId = btn.dataset.selectEl;
        if (targetId === 'qrBlock' && !isCurrentCertAuthorized()) {
          showToast('Barcode belum muncul secara default. Klik tombol hijau "Sahkan QR" di atas bila panitia ingin menambahkan Cap Legal QR Asli.', 'info');
          return;
        }
        if (e.ctrlKey || e.metaKey) {
          toggleSelectionId(targetId);
        } else {
          setSingleSelection(targetId);
        }
        const ref = getElementRefById(targetId);
        if (ref && ref.visible === false && selectedIds.has(targetId)) ref.visible = true;
        syncRightInspector();
        void redrawEditor();
      });
    });
    host.querySelector('#tool-add-text')?.addEventListener('click', () => {
      pushUndo();
      const id = `custom_${Date.now()}`;
      config.customTexts = [...(config.customTexts || []), {
        id, label: `Teks Bebas ${(config.customTexts?.length || 0) + 1}`,
        text: 'Klik 2x untuk mengedit teks', xPct: 50, yPct: 48, fontSize: 28,
        fontFamily: '"Cormorant Garamond", Georgia, serif', color: config.textColor || '#1e293b',
        bold: false, italic: false, align: 'center', visible: true, isCustomText: true
      }];
      setSingleSelection(id);
      persistConfig(); syncRightInspector(); void redrawEditor();
    });
    host.querySelectorAll('[data-add-shape]').forEach(btn => {
      btn.addEventListener('click', () => {
        pushUndo();
        const kind = btn.dataset.addShape || 'rect';
        const sh = createShapeObject(kind, {
          color: config.secondaryColor,
          strokeColor: config.secondaryColor,
          fillColor: (kind === 'line' || kind === 'arrow') ? 'transparent' : '#fef3c7'
        });
        config.customShapes = [...(config.customShapes || []), sh];
        ensureLayerOrder(config);
        setSingleSelection(sh.id);
        persistConfig(); syncRightInspector(); void redrawEditor();
      });
    });
    const setActiveTool = (tool) => {
      activeTool = tool;
      draftPath = null;
      host.querySelectorAll('[data-ctool]').forEach(b => b.classList.toggle('is-active', b.dataset.ctool === tool));
      host.querySelector('#tool-shape-pen')?.classList.toggle('is-active', tool === 'pen');
      host.querySelector('#tool-shape-freedraw')?.classList.toggle('is-active', tool === 'freedraw');
      if (canvas) {
        canvas.style.cursor = tool === 'pan' ? 'grab' : (tool === 'pen' || tool === 'freedraw' ? 'crosshair' : 'default');
      }
      void redrawEditor();
    };
    host.querySelector('#tool-shape-pen')?.addEventListener('click', () => {
      setActiveTool(activeTool === 'pen' ? 'select' : 'pen');
      if (activeTool === 'pen') showToast('Pen Tool aktif: Klik untuk menambah titik, seret untuk kurva Bezier, tekan Enter atau Klik 2x untuk selesai.', 'info');
    });
    host.querySelector('#tool-shape-freedraw')?.addEventListener('click', () => {
      setActiveTool(activeTool === 'freedraw' ? 'select' : 'freedraw');
      if (activeTool === 'freedraw') showToast('Free Draw aktif: Tahan & gambar langsung di kanvas menjadi Vector Path.', 'info');
    });
    host.querySelector('#cpro-upload-img')?.addEventListener('change', (e) => {
      const f = e.target.files?.[0];
      if (!f) return;
      const r = new FileReader();
      r.onload = () => {
        pushUndo();
        const im = createCertificateImageElement(String(r.result || ''), { label: f.name.slice(0, 22) });
        config.customImages = [...(config.customImages || []), im];
        setSingleSelection(im.id);
        persistConfig(); syncRightInspector(); void redrawEditor();
      };
      r.readAsDataURL(f);
    });
    host.querySelector('#cpro-upload-bg')?.addEventListener('change', (e) => {
      const f = e.target.files?.[0];
      if (!f) return;
      const r = new FileReader();
      r.onload = () => {
        pushUndo();
        config.customBgDataUrl = String(r.result || '');
        config.templateId = 'custom-bg';
        void redrawEditor();
        showToast('Background desain kustom diterapkan.', 'success');
      };
      r.readAsDataURL(f);
    });
    host.querySelectorAll('[data-color-preset]').forEach(dot => {
      dot.addEventListener('click', () => {
        const preset = CERTIFICATE_COLOR_PRESETS.find(p => p.id === dot.dataset.colorPreset);
        if (!preset) return;
        pushUndo();
        config.accentColor = preset.accent;
        config.secondaryColor = preset.secondary;
        config.textColor = preset.text;
        if (config.elements?.recipientName) config.elements.recipientName.color = preset.accent;
        if (config.elements?.title) config.elements.title.color = preset.text;
        persistConfig(); syncRightInspector(); void redrawEditor();
      });
    });
    host.querySelector('#btn-cpro-reset-color')?.addEventListener('click', () => {
      pushUndo();
      const t = getCertificateTemplateById(config.templateId);
      config.accentColor = t.accentColor; config.secondaryColor = t.secondaryColor; config.textColor = t.textColor;
      persistConfig(); syncRightInspector(); void redrawEditor();
    });

    // Left Panel: Aset Sertifikat Gallery (Klik Pasang Piala, Medali, Pita, Ornamen & Ikon)
    const bindAssetCards = () => {
      host.querySelectorAll('[data-add-asset]').forEach(btn => {
        btn.addEventListener('click', () => {
          const asset = CERTIFICATE_ASSET_LIBRARY.find(a => a.id === btn.dataset.addAsset);
          if (!asset) return;
          pushUndo();
          const im = createCertificateImageElement(asset.src, {
            label: asset.name,
            sizePx: asset.defaultSizePx || 140,
            xPct: asset.xPct ?? 50,
            yPct: asset.yPct ?? 50
          });
          config.customImages = [...(config.customImages || []), im];
          setSingleSelection(im.id);
          persistConfig();
          syncRightInspector();
          void redrawEditor();
          showToast(`Aset "${asset.name}" dipasang! Geser, ubah ukuran dari sudut, atau putar di panel Properti.`, 'success');
        });
      });
    };
    bindAssetCards();
    host.querySelectorAll('[data-asset-cat]').forEach(btn => {
      btn.addEventListener('click', () => {
        assetCategory = btn.dataset.assetCat;
        host.querySelectorAll('[data-asset-cat]').forEach(b => b.classList.toggle('is-active', b === btn));
        const grid = host.querySelector('#cpro-asset-grid');
        if (grid) {
          grid.innerHTML = CERTIFICATE_ASSET_LIBRARY
            .filter(a => assetCategory === 'Semua' || a.category === assetCategory)
            .map(a => `
              <button type="button" class="cpro-asset-card" data-add-asset="${escapeHtml(a.id)}" title="Pasang ${escapeHtml(a.name)} ke kanvas">
                <img src="${escapeHtml(a.src)}" alt="${escapeHtml(a.name)}" loading="lazy">
                <span>${escapeHtml(a.name)}</span>
              </button>
            `).join('');
          bindAssetCards();
        }
      });
    });

    // Left Panel: Studio Background (Warna, Kombinasi, Cahaya, Kilau, Vignette, Pola, Kecerahan & Kontras)
    const syncBgControlInputs = () => {
      const setVal = (sel, v) => { const el = host.querySelector(sel); if (el) el.value = v; };
      const setTxt = (sel, t) => { const el = host.querySelector(sel); if (el) el.textContent = t; };
      setVal('#bg-mode', config.bgMode || 'solid');
      setVal('#bg-c1', config.bgColor1 || '#fffdf7');
      setVal('#bg-c2', config.bgColor2 || '#fef3c7');
      setVal('#bg-c3', config.bgColor3 || '#ffffff');
      setVal('#bg-angle', Number(config.bgAngle) || 135);
      setTxt('#bg-angle-lbl', `${Number(config.bgAngle) || 135}°`);
      setVal('#bg-accent', config.accentColor || '#9a3412');
      setVal('#bg-secondary', config.secondaryColor || '#d97706');
      setVal('#bg-glow', Number(config.bgLightGlow) || 0);
      setTxt('#bg-glow-lbl', `${Number(config.bgLightGlow) || 0}%`);
      setVal('#bg-light-color', config.bgLightColor || '#fffbeb');
      setVal('#bg-shimmer', Number(config.bgShimmer) || 0);
      setTxt('#bg-shimmer-lbl', `${Number(config.bgShimmer) || 0}%`);
      setVal('#bg-vig', Number(config.bgVignette) || 0);
      setTxt('#bg-vig-lbl', `${Number(config.bgVignette) || 0}%`);
      setVal('#bg-pattern', config.bgPattern || 'auto');
      setVal('#bg-patop', Number(config.bgPatternOpacity ?? 10));
      setTxt('#bg-patop-lbl', `${Number(config.bgPatternOpacity ?? 10)}%`);
      setVal('#bg-bright', Number(config.bgBrightness ?? 100));
      setTxt('#bg-bright-lbl', `${Number(config.bgBrightness ?? 100)}%`);
      setVal('#bg-contrast', Number(config.bgContrast ?? 100));
      setTxt('#bg-contrast-lbl', `${Number(config.bgContrast ?? 100)}%`);
      setVal('#fr-c3', config.frameColor3 || '#fef08a');
      setVal('#fr-width', Number(config.frameWidth) || 16);
      setTxt('#fr-width-lbl', `${Number(config.frameWidth) || 16}px`);
      setVal('#fr-inset', Number(config.frameInset) || 38);
      setTxt('#fr-inset-lbl', `${Number(config.frameInset) || 38}px`);
      setVal('#fr-rad', Number(config.frameRadius) || 0);
      setTxt('#fr-rad-lbl', `${Number(config.frameRadius) || 0}px`);
      setVal('#fr-glow', Number(config.frameGlow) || 0);
      setTxt('#fr-glow-lbl', `${Number(config.frameGlow) || 0}%`);
      setVal('#fr-glow-color', config.frameGlowColor || '#fde68a');
      setVal('#fr-sheen', Number(config.frameSheen) || 0);
      setTxt('#fr-sheen-lbl', `${Number(config.frameSheen) || 0}%`);
      setVal('#fr-shadow', Number(config.frameShadow) || 0);
      setTxt('#fr-shadow-lbl', `${Number(config.frameShadow) || 0}%`);
      const ornEl = host.querySelector('#fr-ornaments');
      if (ornEl) ornEl.checked = config.frameOrnaments !== false;

      // Perbarui label & mini thumbnail visual di 4 tombol pemicu sidebar
      const curPreset = CERTIFICATE_FRAME_PRESETS.find(p => p.id === activeFramePresetId);
      const curStyle = CERTIFICATE_FRAME_STYLES.find(s => s.id === (config.frameStyle || 'auto')) || CERTIFICATE_FRAME_STYLES[0];
      const curFinish = CERTIFICATE_FRAME_FINISHES.find(f => f.id === (config.frameFinish || 'solid')) || CERTIFICATE_FRAME_FINISHES[0];
      const curTex = CERTIFICATE_FRAME_TEXTURES.find(t => t.id === (config.frameTexture || 'none')) || CERTIFICATE_FRAME_TEXTURES[0];
      setTxt('#fr-lbl-preset', curPreset ? curPreset.label : 'Pilih 32 Preset 3D');
      setTxt('#fr-lbl-style', curStyle.label);
      setTxt('#fr-lbl-finish', curFinish.label);
      setTxt('#fr-lbl-texture', curTex.label);
      renderFrameVisualThumb(host.querySelector('#fr-thumb-preset'), 'preset', curPreset || CERTIFICATE_FRAME_PRESETS[0], config);
      renderFrameVisualThumb(host.querySelector('#fr-thumb-style'), 'style', curStyle, config);
      renderFrameVisualThumb(host.querySelector('#fr-thumb-finish'), 'finish', curFinish, config);
      renderFrameVisualThumb(host.querySelector('#fr-thumb-texture'), 'texture', curTex, config);
    };

    // ---- DRAGGABLE FLOATING VISUAL POPUP BINGKAI ----
    const vPopEl = host.querySelector('#cpro-frame-popup');
    const vPopGrid = host.querySelector('#cpro-vpop-grid');
    const vPopCats = host.querySelector('#cpro-vpop-cats');

    const renderFramePopupGrid = () => {
      if (!vPopGrid) return;
      let items = [];
      let activeId = '';
      if (framePopupTab === 'preset') {
        items = CERTIFICATE_FRAME_PRESETS.filter(p => framePresetCategory === 'Semua' || p.category === framePresetCategory);
        activeId = activeFramePresetId;
      } else if (framePopupTab === 'style') {
        items = CERTIFICATE_FRAME_STYLES;
        activeId = config.frameStyle || 'auto';
      } else if (framePopupTab === 'finish') {
        items = CERTIFICATE_FRAME_FINISHES;
        activeId = config.frameFinish || 'solid';
      } else if (framePopupTab === 'texture') {
        items = CERTIFICATE_FRAME_TEXTURES;
        activeId = config.frameTexture || 'none';
      }

      vPopCats?.classList.toggle('hidden', framePopupTab !== 'preset');
      host.querySelectorAll('[data-fpoptab]').forEach(b => b.classList.toggle('is-active', b.dataset.fpoptab === framePopupTab));
      host.querySelectorAll('[data-fpopcat]').forEach(b => b.classList.toggle('is-active', b.dataset.fpopcat === framePresetCategory));

      vPopGrid.innerHTML = items.map(it => `
        <button type="button" class="cpro-vpop-card ${it.id === activeId ? 'is-active' : ''}" data-fpop-pick="${escapeHtml(it.id)}" title="${escapeHtml(it.label)}">
          <div class="cpro-vpop-thumb-box">
            <canvas class="cpro-vpop-canvas" data-vthumb-id="${escapeHtml(it.id)}"></canvas>
            ${(it.category || it.tag) ? `<span class="cpro-vpop-tag">${escapeHtml(it.tag || it.category)}</span>` : ''}
          </div>
          <span class="cpro-vpop-card-lbl">${escapeHtml(it.label)}</span>
        </button>
      `).join('');

      // Render semua visual thumbnail nyata ke mini canvas
      requestAnimationFrame(() => {
        vPopGrid.querySelectorAll('[data-vthumb-id]').forEach(cv => {
          const item = items.find(i => i.id === cv.dataset.vthumbId);
          if (item) renderFrameVisualThumb(cv, framePopupTab, item, config);
        });
      });

      // Bind klik pilihan langsung menerapkan ke kanvas live
      vPopGrid.querySelectorAll('[data-fpop-pick]').forEach(btn => {
        btn.addEventListener('click', () => {
          const id = btn.dataset.fpopPick;
          pushUndo();
          if (framePopupTab === 'preset') {
            const fp = CERTIFICATE_FRAME_PRESETS.find(p => p.id === id);
            if (!fp) return;
            activeFramePresetId = fp.id;
            Object.assign(config, {
              frameStyle: fp.frameStyle,
              frameFinish: fp.frameFinish,
              frameTexture: fp.frameTexture,
              frameWidth: fp.frameWidth,
              frameInset: fp.frameInset,
              frameRadius: fp.frameRadius,
              frameGlow: fp.frameGlow,
              frameGlowColor: fp.frameGlowColor,
              frameSheen: fp.frameSheen,
              frameShadow: fp.frameShadow,
              frameOrnaments: fp.frameOrnaments,
              accentColor: fp.accentColor,
              secondaryColor: fp.secondaryColor,
              frameColor3: fp.frameColor3
            });
            showToast(`Preset bingkai "${fp.label}" diterapkan.`, 'success');
          } else if (framePopupTab === 'style') {
            config.frameStyle = id;
            activeFramePresetId = '';
          } else if (framePopupTab === 'finish') {
            config.frameFinish = id;
            activeFramePresetId = '';
          } else if (framePopupTab === 'texture') {
            config.frameTexture = id;
            activeFramePresetId = '';
          }
          persistConfig();
          syncBgControlInputs();
          void redrawEditor();
          vPopGrid.querySelectorAll('[data-fpop-pick]').forEach(c => c.classList.toggle('is-active', c.dataset.fpopPick === id));
        });
      });
    };

    const openFramePopup = (tabName) => {
      framePopupTab = tabName || 'preset';
      framePopupOpen = true;
      if (vPopEl) {
        // Pastikan posisi aman dalam viewport saat dibuka
        const maxL = Math.max(12, window.innerWidth - 490);
        const maxT = Math.max(52, window.innerHeight - 420);
        framePopupPos.left = Math.max(12, Math.min(maxL, framePopupPos.left));
        framePopupPos.top = Math.max(52, Math.min(maxT, framePopupPos.top));
        vPopEl.style.left = `${framePopupPos.left}px`;
        vPopEl.style.top = `${framePopupPos.top}px`;
        vPopEl.classList.remove('hidden');
      }
      renderFramePopupGrid();
    };

    host.querySelectorAll('[data-open-fpop]').forEach(btn => {
      btn.addEventListener('click', () => openFramePopup(btn.dataset.openFpop));
    });
    host.querySelector('#btn-cpro-vpop-close')?.addEventListener('click', () => {
      framePopupOpen = false;
      vPopEl?.classList.add('hidden');
    });
    host.querySelectorAll('[data-fpoptab]').forEach(btn => {
      btn.addEventListener('click', () => {
        framePopupTab = btn.dataset.fpoptab;
        renderFramePopupGrid();
      });
    });
    host.querySelectorAll('[data-fpopcat]').forEach(btn => {
      btn.addEventListener('click', () => {
        framePresetCategory = btn.dataset.fpopcat;
        renderFramePopupGrid();
      });
    });

    // Drag-and-drop bebas pada header popup agar pengguna bisa menggeser popup ke mana saja
    const dragHead = host.querySelector('#cpro-vpop-drag');
    if (dragHead && vPopEl) {
      let dragging = false;
      let startX = 0;
      let startY = 0;
      let origL = 0;
      let origT = 0;
      dragHead.addEventListener('pointerdown', (e) => {
        if (e.target.closest('button')) return;
        dragging = true;
        startX = e.clientX;
        startY = e.clientY;
        const rect = vPopEl.getBoundingClientRect();
        origL = rect.left;
        origT = rect.top;
        dragHead.setPointerCapture?.(e.pointerId);
        dragHead.classList.add('is-dragging');
      });
      dragHead.addEventListener('pointermove', (e) => {
        if (!dragging) return;
        const rect = vPopEl.getBoundingClientRect();
        const maxL = Math.max(8, window.innerWidth - rect.width - 8);
        const maxT = Math.max(8, window.innerHeight - 64);
        framePopupPos.left = Math.round(Math.max(8, Math.min(maxL, origL + (e.clientX - startX))));
        framePopupPos.top = Math.round(Math.max(8, Math.min(maxT, origT + (e.clientY - startY))));
        vPopEl.style.left = `${framePopupPos.left}px`;
        vPopEl.style.top = `${framePopupPos.top}px`;
      });
      const stopDrag = () => {
        if (!dragging) return;
        dragging = false;
        dragHead.classList.remove('is-dragging');
      };
      dragHead.addEventListener('pointerup', stopDrag);
      dragHead.addEventListener('pointercancel', stopDrag);
    }

    host.querySelectorAll('[data-bgsub]').forEach(btn => {
      btn.addEventListener('click', () => {
        bgSubTab = btn.dataset.bgsub;
        host.querySelectorAll('[data-bgsub]').forEach(b => b.classList.toggle('is-active', b === btn));
        host.querySelectorAll('[data-bgsubpanel]').forEach(p => p.classList.toggle('hidden', p.dataset.bgsubpanel !== bgSubTab));
        if (bgSubTab === 'frame') requestAnimationFrame(syncBgControlInputs);
      });
    });

    if (framePopupOpen) renderFramePopupGrid();
    requestAnimationFrame(syncBgControlInputs);

    host.querySelectorAll('[data-bg-preset]').forEach(btn => {
      btn.addEventListener('click', () => {
        const bp = CERTIFICATE_BG_PRESETS.find(p => p.id === btn.dataset.bgPreset);
        if (!bp) return;
        pushUndo();
        config.bgMode = bp.bgMode;
        config.bgColor1 = bp.bgColor1;
        config.bgColor2 = bp.bgColor2;
        config.bgColor3 = bp.bgColor3;
        config.bgAngle = bp.bgAngle;
        config.bgLightGlow = bp.bgLightGlow;
        config.bgLightColor = bp.bgLightColor;
        config.bgShimmer = bp.bgShimmer;
        config.bgVignette = bp.bgVignette;
        config.bgPattern = bp.bgPattern;
        if (bp.textColor) {
          config.textColor = bp.textColor;
          ['headerOrg', 'title', 'subtitle', 'preRole', 'roleBadge', 'bodyText', 'signatureBlock'].forEach(k => {
            if (config.elements?.[k]) config.elements[k].color = bp.textColor;
          });
        }
        if (bp.accentColor) {
          config.accentColor = bp.accentColor;
          if (config.elements?.recipientName) config.elements.recipientName.color = bp.accentColor;
        }
        if (bp.secondaryColor) config.secondaryColor = bp.secondaryColor;
        persistConfig();
        syncBgControlInputs();
        syncRightInspector();
        void redrawEditor();
        showToast(`Preset latar "${bp.label}" diterapkan.`, 'success');
      });
    });

    const bindBgInput = (sel, key, { isNum = false, lblSel = '', unit = '', onChangeEvent = 'input' } = {}) => {
      host.querySelector(sel)?.addEventListener(onChangeEvent, (e) => {
        const v = isNum ? Number(e.target.value) : e.target.value;
        config[key] = v;
        if (lblSel) {
          const lEl = host.querySelector(lblSel);
          if (lEl) lEl.textContent = `${v}${unit}`;
        }
        persistConfig();
        void redrawEditor();
      });
    };
    bindBgInput('#bg-mode', 'bgMode', { onChangeEvent: 'change' });
    bindBgInput('#bg-c1', 'bgColor1');
    bindBgInput('#bg-c2', 'bgColor2');
    bindBgInput('#bg-c3', 'bgColor3');
    bindBgInput('#bg-angle', 'bgAngle', { isNum: true, lblSel: '#bg-angle-lbl', unit: '°' });
    bindBgInput('#bg-accent', 'accentColor');
    bindBgInput('#bg-secondary', 'secondaryColor');
    bindBgInput('#bg-glow', 'bgLightGlow', { isNum: true, lblSel: '#bg-glow-lbl', unit: '%' });
    bindBgInput('#bg-light-color', 'bgLightColor');
    bindBgInput('#bg-shimmer', 'bgShimmer', { isNum: true, lblSel: '#bg-shimmer-lbl', unit: '%' });
    bindBgInput('#bg-vig', 'bgVignette', { isNum: true, lblSel: '#bg-vig-lbl', unit: '%' });
    bindBgInput('#bg-pattern', 'bgPattern', { onChangeEvent: 'change' });
    bindBgInput('#bg-patop', 'bgPatternOpacity', { isNum: true, lblSel: '#bg-patop-lbl', unit: '%' });
    bindBgInput('#bg-bright', 'bgBrightness', { isNum: true, lblSel: '#bg-bright-lbl', unit: '%' });
    bindBgInput('#bg-contrast', 'bgContrast', { isNum: true, lblSel: '#bg-contrast-lbl', unit: '%' });
    bindBgInput('#fr-c3', 'frameColor3');
    bindBgInput('#fr-width', 'frameWidth', { isNum: true, lblSel: '#fr-width-lbl', unit: 'px' });
    bindBgInput('#fr-inset', 'frameInset', { isNum: true, lblSel: '#fr-inset-lbl', unit: 'px' });
    bindBgInput('#fr-rad', 'frameRadius', { isNum: true, lblSel: '#fr-rad-lbl', unit: 'px' });
    bindBgInput('#fr-glow', 'frameGlow', { isNum: true, lblSel: '#fr-glow-lbl', unit: '%' });
    bindBgInput('#fr-glow-color', 'frameGlowColor');
    bindBgInput('#fr-sheen', 'frameSheen', { isNum: true, lblSel: '#fr-sheen-lbl', unit: '%' });
    bindBgInput('#fr-shadow', 'frameShadow', { isNum: true, lblSel: '#fr-shadow-lbl', unit: '%' });
    host.querySelector('#fr-ornaments')?.addEventListener('change', (e) => {
      config.frameOrnaments = e.target.checked;
      persistConfig();
      void redrawEditor();
    });
    host.querySelector('#btn-fr-reset')?.addEventListener('click', () => {
      pushUndo();
      activeFramePresetId = '';
      const t = getCertificateTemplateById(config.templateId);
      Object.assign(config, {
        frameStyle: 'auto',
        frameFinish: 'solid',
        frameTexture: 'none',
        frameWidth: 16,
        frameInset: 38,
        frameRadius: 0,
        frameGlow: 0,
        frameGlowColor: '#fde68a',
        frameSheen: 0,
        frameShadow: 0,
        frameOrnaments: true,
        accentColor: t.accentColor,
        secondaryColor: t.secondaryColor,
        frameColor3: '#fef08a'
      });
      persistConfig();
      syncBgControlInputs();
      void redrawEditor();
      showToast('Efek bingkai dikembalikan ke default template.', 'info');
    });
    host.querySelector('#btn-bg-reset')?.addEventListener('click', () => {
      pushUndo();
      const t = getCertificateTemplateById(config.templateId);
      config.bgMode = 'solid';
      config.bgColor1 = t.bgColor || '#fffdf7';
      config.bgColor2 = '#fef3c7';
      config.bgColor3 = '#ffffff';
      config.bgAngle = 135;
      config.bgLightGlow = 0;
      config.bgLightColor = '#fffbeb';
      config.bgShimmer = 0;
      config.bgVignette = 0;
      config.bgPattern = 'auto';
      config.bgPatternOpacity = 10;
      config.bgBrightness = 100;
      config.bgContrast = 100;
      config.accentColor = t.accentColor;
      config.secondaryColor = t.secondaryColor;
      persistConfig();
      syncBgControlInputs();
      void redrawEditor();
      showToast('Efek background dikembalikan ke default template.', 'info');
    });

    // Left Panel: AI & Massal Excel
    const aiRunBtn = host.querySelector('#btn-cpro-ai-run');
    aiRunBtn?.addEventListener('click', async () => {
      const promptTxt = host.querySelector('#cpro-ai-prompt')?.value?.trim() || '';
      if (!promptTxt) { showToast('Tulis dulu deskripsi sertifikat untuk AI.', 'warning'); return; }
      aiRunBtn.disabled = true;
      aiRunBtn.innerHTML = `${uiIcon('loader', 14)} Menyusun...`;
      try {
        const res = await generateCertificateCopyWithAi(promptTxt, getActiveUnitSchool());
        pushUndo();
        config.title = res.title;
        config.subtitle = res.subtitle;
        config.roleBadge = res.roleBadge;
        config.eventName = res.eventName;
        config.bodyText = res.bodyText;
        persistConfig(); syncRightInspector(); void redrawEditor();
        showToast(res.fromAi ? 'Redaksi sertifikat disusun oleh AI!' : 'Redaksi disusun otomatis.', 'success');
      } catch (err) {
        showToast(err?.message || 'Gagal menyusun redaksi.', 'error');
      } finally {
        aiRunBtn.disabled = false;
        aiRunBtn.innerHTML = `${uiIcon('sparkle', 14)} <span>Buat Redaksi AI</span>`;
      }
    });

    host.querySelector('#btn-cpro-sample-xlsx')?.addEventListener('click', async () => {
      const bytes = await buildSampleXlsxBytes(SAMPLE_CERTIFICATE_ROWS, 'uint8array');
      downloadFile(bytes, 'Contoh_Daftar_Peserta_Sertifikat.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });

    const loadExcelIntoBatch = async (buf, fname, sheet = '') => {
      const parsed = await parseCertificateSpreadsheet(buf, fname, sheet);
      batchSheetNames = parsed.sheetNames;
      batchActiveSheet = parsed.activeSheetName;
      batchHeaders = parsed.headers;
      batchRows = parsed.rows;
      batchMapping = guessCertificateColumnMapping(batchHeaders);
      batchPreviewIdx = 0;
      activeAuthorizedBatchItems = null;
      config.showQr = false;
      renderApp();
      showToast(`Memuat ${batchRows.length} peserta dari ${fname}.`, 'success');
    };
    host.querySelector('#cpro-excel-file')?.addEventListener('change', async (e) => {
      const f = e.target.files?.[0];
      if (!f) return;
      try {
        batchFileName = f.name;
        batchRawBuffer = /\.(csv|txt)$/i.test(f.name) ? await f.text() : await f.arrayBuffer();
        await loadExcelIntoBatch(batchRawBuffer, f.name);
      } catch (err) { showToast(`Gagal membaca Excel: ${err?.message}`, 'error'); }
    });
    host.querySelector('#cpro-sheet-sel')?.addEventListener('change', async (e) => {
      if (!batchRawBuffer) return;
      try { await loadExcelIntoBatch(batchRawBuffer, batchFileName, e.target.value); } catch (err) { showToast(err?.message, 'error'); }
    });
    const bindBatchMap = (sel, key) => {
      host.querySelector(sel)?.addEventListener('change', (e) => { batchMapping[key] = e.target.value; void redrawEditor(); });
    };
    bindBatchMap('#cpro-map-name', 'nameCol');
    bindBatchMap('#cpro-map-role', 'roleCol');
    bindBatchMap('#cpro-map-extra', 'extraCol');
    bindBatchMap('#cpro-map-nomor', 'nomorCol');
    host.querySelector('#btn-cpro-clear-batch')?.addEventListener('click', () => {
      batchRows = []; batchHeaders = []; batchFileName = ''; batchRawBuffer = null;
      activeAuthorizedBatchItems = null;
      renderApp();
    });

    // Left Panel: Settings
    host.querySelector('#cpro-set-unit')?.addEventListener('change', (e) => {
      config.unitId = e.target.value === 'smp' ? 'smp' : 'smk';
      const sc = getActiveUnitSchool();
      config.signerName = config.signerRole === 'tata_usaha' ? sc.tuName : sc.principalName;
      config.nomorSertifikat = formatCertificateNomor({ sequenceNumber: store.getNextOutgoingSequenceNumber?.() || 1, schoolProfile: sc });
      persistConfig(); renderEditorScreen(host);
    });
    host.querySelector('#cpro-set-paper')?.addEventListener('change', (e) => { config.paperSize = e.target.value === 'f4' ? 'f4' : 'a4'; persistConfig(); void redrawEditor(); });
    host.querySelector('#cpro-set-signer')?.addEventListener('change', (e) => {
      config.signerRole = e.target.value;
      const sc = getActiveUnitSchool();
      config.signerTitle = config.signerRole === 'tata_usaha' ? sc.tuTitle : sc.principalTitle;
      config.signerName = config.signerRole === 'tata_usaha' ? sc.tuName : sc.principalName;
      persistConfig(); renderEditorScreen(host);
    });
    const bindSettingTxt = (sel, key) => host.querySelector(sel)?.addEventListener('input', (e) => { config[key] = e.target.value; persistConfig(); void redrawEditor(); });
    bindSettingTxt('#cpro-set-stitle', 'signerTitle');
    bindSettingTxt('#cpro-set-sname', 'signerName');
    bindSettingTxt('#cpro-set-date', 'eventDatePlace');
    bindSettingTxt('#cpro-set-nomor', 'nomorSertifikat');
    bindSettingTxt('#cpro-set-event', 'eventName');
    host.querySelector('#cpro-chk-logo')?.addEventListener('change', (e) => { config.showSchoolLogo = e.target.checked; persistConfig(); void redrawEditor(); });
    host.querySelector('#cpro-chk-sig')?.addEventListener('change', (e) => { config.showSignatureImage = e.target.checked; persistConfig(); void redrawEditor(); });
    host.querySelector('#cpro-chk-qr')?.addEventListener('change', async (e) => {
      if (e.target.checked) {
        if (!isCurrentCertAuthorized()) {
          const ok = await authorizeCapLegalOnlyAction();
          if (!ok) { e.target.checked = false; return; }
        } else {
          config.showQr = true;
        }
      } else {
        config.showQr = false;
        const sahkanBtn = container.querySelector('#btn-cpro-finish-sahkan');
        if (sahkanBtn) sahkanBtn.innerHTML = `${uiIcon('shieldCheck', 13)} <span>Sahkan QR</span>`;
      }
      persistConfig();
      syncRightInspector();
      void redrawEditor();
    });

    // =========================================================================
    // CENTER STAGE: TRANSACTION UNDO/REDO, ICON-ONLY TOOLBAR, RULERS & ZOOM
    // =========================================================================
    const doUndo = () => {
      const prev = historyMgr.undo(snapshotConfigState());
      if (!prev) return;
      Object.assign(config, JSON.parse(prev));
      ensureLayerOrder(config);
      persistConfig(); syncRightInspector(); void redrawEditor();
    };
    const doRedo = () => {
      const next = historyMgr.redo(snapshotConfigState());
      if (!next) return;
      Object.assign(config, JSON.parse(next));
      ensureLayerOrder(config);
      persistConfig(); syncRightInspector(); void redrawEditor();
    };
    host.querySelector('#btn-ed-undo')?.addEventListener('click', doUndo);
    host.querySelector('#btn-ed-redo')?.addEventListener('click', doRedo);

    const studio3Col = host.querySelector('#cpro-studio-3col');
    const leftPanelEl = host.querySelector('#cpro-ed-left');
    const rightPanelEl = host.querySelector('#cpro-ed-right');
    const canvasWrapEl = host.querySelector('#cpro-canvas-wrap');
    const canvasInnerEl = host.querySelector('#cpro-canvas-inner');
    const zoomHudEl = host.querySelector('#cpro-zoom-hud');

    const renderRulers = () => {
      if (!rulerHEl || !rulerVEl) return;
      rulerHEl.classList.toggle('hidden', !showRuler || canvasPreviewMode);
      rulerVEl.classList.toggle('hidden', !showRuler || canvasPreviewMode);
      if (!showRuler || canvasPreviewMode) return;
      const isF4 = config.paperSize === 'f4';
      const maxMmW = isF4 ? 330 : 297;
      const maxMmH = isF4 ? 215 : 210;
      const step = editorZoom >= 140 ? 25 : 50;
      const hTicks = [];
      for (let m = 0; m <= maxMmW; m += step) hTicks.push(`<span>${m === maxMmW ? `${m}mm` : m}</span>`);
      const vTicks = [];
      for (let m = 0; m <= maxMmH; m += step) vTicks.push(`<span>${m}</span>`);
      rulerHEl.innerHTML = hTicks.join('');
      rulerVEl.innerHTML = vTicks.join('');
    };

    const applyEditorZoom = (pct, focalClient = null) => {
      const prevZoom = editorZoom;
      editorZoom = Math.max(35, Math.min(300, Math.round(pct)));
      if (canvas && canvasWrapEl && canvasInnerEl) {
        const prevRect = canvas.getBoundingClientRect();
        const relX = focalClient && prevRect.width > 0 ? (focalClient.x - prevRect.left) / prevRect.width : 0.5;
        const relY = focalClient && prevRect.height > 0 ? (focalClient.y - prevRect.top) / prevRect.height : 0.5;

        const availW = Math.max(320, canvasWrapEl.clientWidth - 36);
        const availH = Math.max(220, canvasWrapEl.clientHeight - 36);
        const aspect = (canvas.width || 1754) / Math.max(1, canvas.height || 1240);
        const fitW = Math.min(availW, availH * aspect);
        const targetW = Math.round(fitW * (editorZoom / 100));
        canvas.style.transform = 'none';
        canvas.style.width = `${targetW}px`;
        canvas.style.maxWidth = 'none';
        canvas.style.maxHeight = 'none';
        canvas.style.height = 'auto';
        canvasInnerEl.style.width = `${targetW}px`;

        if (focalClient && prevZoom !== editorZoom) {
          const newRect = canvas.getBoundingClientRect();
          const newPtX = newRect.left + relX * newRect.width;
          const newPtY = newRect.top + relY * newRect.height;
          canvasWrapEl.scrollLeft += (newPtX - focalClient.x);
          canvasWrapEl.scrollTop += (newPtY - focalClient.y);
        }
      }
      if (zoomHudEl && prevZoom !== editorZoom) {
        zoomHudEl.textContent = `${editorZoom}%`;
        zoomHudEl.classList.remove('hidden');
        clearTimeout(zoomHudEl._t);
        zoomHudEl._t = setTimeout(() => zoomHudEl.classList.add('hidden'), 1100);
      }
      renderRulers();
      positionFloatPill();
    };

    // Icon-only Panel & Tool buttons
    host.querySelector('#btn-ed-toggle-left')?.addEventListener('click', (e) => {
      edLeftOpen = !edLeftOpen;
      leftPanelEl?.classList.toggle('hidden', !edLeftOpen);
      studio3Col?.classList.toggle('is-left-closed', !edLeftOpen);
      e.currentTarget.classList.toggle('is-active', edLeftOpen);
      requestAnimationFrame(() => applyEditorZoom(editorZoom));
    });
    host.querySelector('#btn-ed-toggle-right')?.addEventListener('click', (e) => {
      edRightOpen = !edRightOpen;
      rightPanelEl?.classList.toggle('hidden', !edRightOpen);
      studio3Col?.classList.toggle('is-right-closed', !edRightOpen);
      e.currentTarget.classList.toggle('is-active', edRightOpen);
      requestAnimationFrame(() => applyEditorZoom(editorZoom));
    });
    host.querySelectorAll('[data-ctool]').forEach(btn => {
      btn.addEventListener('click', () => setActiveTool(btn.dataset.ctool));
    });

    // Zoom & View Icon Buttons
    host.querySelector('#btn-ed-zout')?.addEventListener('click', () => applyEditorZoom(editorZoom - 15));
    host.querySelector('#btn-ed-zin')?.addEventListener('click', () => applyEditorZoom(editorZoom + 15));
    host.querySelector('#btn-ed-z100')?.addEventListener('click', () => applyEditorZoom(100));
    host.querySelector('#btn-ed-zfit')?.addEventListener('click', () => applyEditorZoom(100));
    host.querySelector('#btn-ed-fullscreen')?.addEventListener('click', () => {
      const stage = host.querySelector('#cpro-ed-center');
      if (document.fullscreenElement) {
        document.exitFullscreen?.().catch(() => {});
      } else {
        stage?.requestFullscreen?.().catch(() => {});
      }
    });
    host.querySelector('#btn-ed-preview-mode')?.addEventListener('click', (e) => {
      canvasPreviewMode = !canvasPreviewMode;
      e.currentTarget.classList.toggle('is-active', canvasPreviewMode);
      closeContextMenu();
      renderRulers();
      void redrawEditor();
    });

    // Grid, Ruler, Snapping & Smart Guides Toggles
    host.querySelector('#btn-ed-grid')?.addEventListener('click', (e) => {
      showGrid = !showGrid;
      e.currentTarget.classList.toggle('is-active', showGrid);
      void redrawEditor();
    });
    host.querySelector('#btn-ed-ruler')?.addEventListener('click', (e) => {
      showRuler = !showRuler;
      e.currentTarget.classList.toggle('is-active', showRuler);
      renderRulers();
    });
    host.querySelector('#btn-ed-snap-grid')?.addEventListener('click', (e) => {
      snapToGrid = !snapToGrid;
      e.currentTarget.classList.toggle('is-active', snapToGrid);
    });
    host.querySelector('#btn-ed-snap-obj')?.addEventListener('click', (e) => {
      snapToObject = !snapToObject;
      e.currentTarget.classList.toggle('is-active', snapToObject);
    });
    host.querySelector('#btn-ed-smart-guides')?.addEventListener('click', (e) => {
      smartGuidesEnabled = !smartGuidesEnabled;
      e.currentTarget.classList.toggle('is-active', smartGuidesEnabled);
    });

    // Alignment, Distribution & Equal Size Toolbar Actions
    host.querySelectorAll('[data-calign]').forEach(btn => {
      btn.addEventListener('click', () => {
        const ids = getActiveSelectedIds();
        if (ids.length === 0) return;
        pushUndo();
        const { W, H } = getDocDimensions(config);
        alignCanvasObjects(config, ids, lastHitBoxes, W, H, btn.dataset.calign);
        persistConfig(); syncRightInspector(); void redrawEditor();
      });
    });
    host.querySelectorAll('[data-cdist]').forEach(btn => {
      btn.addEventListener('click', () => {
        const ids = getActiveSelectedIds();
        if (ids.length < 3) {
          showToast('Pilih minimal 3 objek (Shift+Klik atau tarik kotak seleksi) untuk distribusi merata.', 'info');
          return;
        }
        pushUndo();
        const { W, H } = getDocDimensions(config);
        distributeCanvasObjects(config, ids, lastHitBoxes, W, H, btn.dataset.cdist);
        persistConfig(); syncRightInspector(); void redrawEditor();
      });
    });
    host.querySelectorAll('[data-cequal]').forEach(btn => {
      btn.addEventListener('click', () => {
        const ids = getActiveSelectedIds();
        if (ids.length < 2) {
          showToast('Pilih minimal 2 objek untuk menyamakan ukuran.', 'info');
          return;
        }
        pushUndo();
        equalizeCanvasObjects(config, ids, lastHitBoxes, btn.dataset.cequal);
        persistConfig(); syncRightInspector(); void redrawEditor();
      });
    });

    // Pointer-centered Ctrl+Wheel Zoom + Touchpad Pinch Zoom
    if (canvasWrapEl) {
      canvasWrapEl.addEventListener('wheel', (e) => {
        if (!(e.ctrlKey || e.metaKey)) return;
        e.preventDefault();
        const factor = e.deltaY < 0 ? 1.12 : 0.89;
        applyEditorZoom(editorZoom * factor, { x: e.clientX, y: e.clientY });
      }, { passive: false });
      canvasWrapEl.addEventListener('scroll', positionFloatPill);
    }
    if (typeof ResizeObserver !== 'undefined' && canvasWrapEl) {
      const ro = new ResizeObserver(() => applyEditorZoom(editorZoom));
      ro.observe(canvasWrapEl);
    }
    requestAnimationFrame(() => applyEditorZoom(editorZoom));

    host.querySelector('#btn-cpro-bprev')?.addEventListener('click', () => {
      if (batchPreviewIdx > 0) { batchPreviewIdx -= 1; const bl = host.querySelector('#cpro-batch-lbl'); if (bl) bl.textContent = `${batchPreviewIdx + 1}/${batchRows.length}`; void redrawEditor(); }
    });
    host.querySelector('#btn-cpro-bnext')?.addEventListener('click', () => {
      if (batchPreviewIdx < batchRows.length - 1) { batchPreviewIdx += 1; const bl = host.querySelector('#cpro-batch-lbl'); if (bl) bl.textContent = `${batchPreviewIdx + 1}/${batchRows.length}`; void redrawEditor(); }
    });

    // =========================================================================
    // OBJECT CRUD ACTIONS (COPY, CUT, PASTE, DUPLICATE, DELETE, GROUP, LOCK, LAYER, RESET)
    // =========================================================================
    const copySelectedObjects = () => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return false;
      clipboardEntries = serializeClipboardObjects(config, ids, CONFIG_KEY_BY_EL_ID);
      if (clipboardEntries.length > 0) showToast(`${clipboardEntries.length} objek disalin.`, 'info');
      return clipboardEntries.length > 0;
    };
    const pasteSelectedObjects = () => {
      if (!clipboardEntries || clipboardEntries.length === 0) return false;
      pushUndo();
      const created = pasteClipboardObjects(config, clipboardEntries, 2.5);
      if (created.length > 0) {
        selectedIds = new Set(created);
        selectedId = created[created.length - 1];
        persistConfig(); syncRightInspector(); void redrawEditor();
      }
      return created.length > 0;
    };
    const duplicateSelectedObjects = () => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return;
      const entries = serializeClipboardObjects(config, ids, CONFIG_KEY_BY_EL_ID);
      if (entries.length === 0) return;
      pushUndo();
      const created = pasteClipboardObjects(config, entries, 2.5);
      if (created.length > 0) {
        selectedIds = new Set(created);
        selectedId = created[created.length - 1];
        persistConfig(); syncRightInspector(); void redrawEditor();
      }
    };
    const deleteAllSelected = () => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return;
      const unlocked = ids.filter(id => !getElementRefById(id)?.locked);
      if (unlocked.length === 0) {
        showToast('Objek terkunci — buka kunci terlebih dahulu untuk menghapus.', 'warning');
        return;
      }
      pushUndo();
      deleteCanvasObjects(config, unlocked);
      if (vectorEditState && unlocked.includes(vectorEditState.pathId)) exitVectorEditMode();
      if (cropState && unlocked.includes(cropState.imageId)) exitCropMode(false);
      setSingleSelection('');
      persistConfig(); syncRightInspector(); void redrawEditor();
    };
    const cutSelectedObjects = () => {
      if (copySelectedObjects()) deleteAllSelected();
    };
    const doGroupSelected = () => {
      const ids = getActiveSelectedIds();
      if (ids.length < 2) return;
      pushUndo();
      const gid = groupObjects(config, ids);
      if (gid) {
        persistConfig(); syncRightInspector(); void redrawEditor();
        showToast(`${ids.length} objek berhasil digabungkan ke grup.`, 'success');
      }
    };
    const doUngroupSelected = () => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return;
      pushUndo();
      const count = ungroupObjects(config, ids);
      if (count > 0) {
        persistConfig(); syncRightInspector(); void redrawEditor();
        showToast('Grup berhasil dipisahkan.', 'info');
      }
    };
    const doToggleLockSelected = (forceVal = null) => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return;
      const allLocked = ids.every(id => Boolean(getElementRefById(id)?.locked));
      const nextLock = forceVal === null ? !allLocked : Boolean(forceVal);
      pushUndo();
      setObjectsLocked(config, ids, nextLock);
      persistConfig(); syncRightInspector(); void redrawEditor();
    };
    const doHideSelected = () => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return;
      pushUndo();
      setObjectsVisible(config, ids, false);
      setSingleSelection('');
      persistConfig(); syncRightInspector(); void redrawEditor();
    };
    const doReorderSelected = (dir) => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return;
      pushUndo();
      reorderLayers(config, ids, dir);
      persistConfig(); syncRightInspector(); void redrawEditor();
    };
    const doResetTransformSelected = () => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return;
      pushUndo();
      resetObjectsTransform(config, ids);
      persistConfig(); syncRightInspector(); void redrawEditor();
    };

    // =========================================================================
    // IMAGE CROP MODE (NON-DESTRUCTIVE, DIMMED OUTSIDE, ICON-ONLY CONFIRM/CANCEL)
    // =========================================================================
    const enterCropMode = (imageId) => {
      const imgObj = getElementRefById(imageId);
      if (!imgObj || !imgObj.src || imgObj.locked) return;
      exitVectorEditMode();
      setSingleSelection(imageId);
      const curCrop = imgObj.crop || { x: 0, y: 0, w: 1, h: 1, zoom: 1, offsetX: 0, offsetY: 0 };
      cropState = {
        imageId,
        x: Number(curCrop.x) || 0,
        y: Number(curCrop.y) || 0,
        w: Number(curCrop.w) || 1,
        h: Number(curCrop.h) || 1,
        zoom: Number(curCrop.zoom) || 1,
        offsetX: Number(curCrop.offsetX) || 0,
        offsetY: Number(curCrop.offsetY) || 0,
        origCrop: imgObj.crop ? JSON.parse(JSON.stringify(imgObj.crop)) : null
      };
      const cz = host.querySelector('#cpro-crop-zoom');
      if (cz) cz.value = cropState.zoom;
      cropBarEl?.classList.remove('hidden');
      void redrawEditor();
    };
    const exitCropMode = (commit = true) => {
      if (!cropState) return;
      const imgObj = getElementRefById(cropState.imageId);
      if (imgObj) {
        if (commit) {
          pushUndo();
          imgObj.crop = {
            x: Number(cropState.x.toFixed(4)),
            y: Number(cropState.y.toFixed(4)),
            w: Number(cropState.w.toFixed(4)),
            h: Number(cropState.h.toFixed(4)),
            zoom: Number(cropState.zoom.toFixed(3)),
            offsetX: Number(cropState.offsetX.toFixed(4)),
            offsetY: Number(cropState.offsetY.toFixed(4))
          };
          persistConfig();
        } else {
          imgObj.crop = cropState.origCrop;
        }
      }
      cropState = null;
      cropBarEl?.classList.add('hidden');
      syncRightInspector();
      void redrawEditor();
    };
    host.querySelector('#cpro-crop-zoom')?.addEventListener('input', (e) => {
      if (!cropState) return;
      cropState.zoom = Math.max(1, Math.min(3, Number(e.target.value) || 1));
      const imgObj = getElementRefById(cropState.imageId);
      if (imgObj) imgObj.crop = { ...cropState };
      void redrawEditor();
    });
    host.querySelector('#btn-crop-confirm')?.addEventListener('click', () => exitCropMode(true));
    host.querySelector('#btn-crop-cancel')?.addEventListener('click', () => exitCropMode(false));

    // =========================================================================
    // VECTOR PATH EDIT MODE (ANCHORS, BEZIER HANDLES, SMOOTH/CORNER, JOIN/SPLIT)
    // =========================================================================
    const enterVectorEditMode = (pathId) => {
      const pathObj = getElementRefById(pathId);
      if (!pathObj || !pathObj.isVectorPath || pathObj.locked) return;
      exitCropMode(false);
      setActiveTool('select');
      setSingleSelection(pathId);
      vectorEditState = { pathId, selectedPointIdx: 0, dragHandle: '' };
      vecBarEl?.classList.remove('hidden');
      void redrawEditor();
    };
    const exitVectorEditMode = () => {
      if (!vectorEditState) return;
      vectorEditState = null;
      vecBarEl?.classList.add('hidden');
      syncRightInspector();
      void redrawEditor();
    };
    const commitDraftPenPath = (closed = false) => {
      if (!draftPath || draftPath.points.length < 2) {
        draftPath = null;
        void redrawEditor();
        return;
      }
      pushUndo();
      const vp = createVectorPathObject(draftPath.points, {
        label: `Path Vektor ${(config.customPaths?.length || 0) + 1}`,
        strokeColor: config.accentColor || '#1e3a8a',
        strokeWidth: 4,
        closed
      });
      config.customPaths = [...(config.customPaths || []), vp];
      ensureLayerOrder(config);
      draftPath = null;
      setActiveTool('select');
      setSingleSelection(vp.id);
      persistConfig(); syncRightInspector(); void redrawEditor();
    };
    host.querySelector('#btn-vec-add')?.addEventListener('click', () => {
      if (!vectorEditState) return;
      const p = getElementRefById(vectorEditState.pathId);
      if (!p || !Array.isArray(p.points) || p.points.length < 2) return;
      const idx = Math.max(0, Math.min(p.points.length - 1, vectorEditState.selectedPointIdx || 0));
      const a = p.points[idx];
      const b = p.points[(idx + 1) % p.points.length];
      pushUndo();
      const newIdx = addVectorAnchorPoint(p, idx + 1, Math.round((a.x + b.x) / 2), Math.round((a.y + b.y) / 2));
      vectorEditState.selectedPointIdx = newIdx;
      persistConfig(); void redrawEditor();
    });
    host.querySelector('#btn-vec-del')?.addEventListener('click', () => {
      if (!vectorEditState) return;
      const p = getElementRefById(vectorEditState.pathId);
      if (!p) return;
      pushUndo();
      if (deleteVectorAnchorPoint(p, vectorEditState.selectedPointIdx)) {
        vectorEditState.selectedPointIdx = Math.max(0, vectorEditState.selectedPointIdx - 1);
        persistConfig(); void redrawEditor();
      } else {
        showToast('Minimal 2 anchor point harus dipertahankan.', 'warning');
      }
    });
    host.querySelector('#btn-vec-convert')?.addEventListener('click', () => {
      if (!vectorEditState) return;
      const p = getElementRefById(vectorEditState.pathId);
      if (!p) return;
      pushUndo();
      convertVectorPointType(p, vectorEditState.selectedPointIdx);
      persistConfig(); void redrawEditor();
    });
    host.querySelector('#btn-vec-toggle-close')?.addEventListener('click', () => {
      if (!vectorEditState) return;
      const p = getElementRefById(vectorEditState.pathId);
      if (!p) return;
      pushUndo();
      p.closed = !p.closed;
      persistConfig(); void redrawEditor();
    });
    host.querySelector('#btn-vec-join')?.addEventListener('click', () => {
      if (!vectorEditState) return;
      const others = (config.customPaths || []).filter(it => it.id !== vectorEditState.pathId && !it.locked);
      if (others.length === 0) {
        showToast('Butuh minimal 2 Vector Path di kanvas untuk digabungkan (Join Path).', 'info');
        return;
      }
      pushUndo();
      joinVectorPaths(config, vectorEditState.pathId, others[others.length - 1].id);
      persistConfig(); syncRightInspector(); void redrawEditor();
      showToast('Dua Vector Path berhasil digabungkan.', 'success');
    });
    host.querySelector('#btn-vec-split')?.addEventListener('click', () => {
      if (!vectorEditState) return;
      pushUndo();
      const newId = splitVectorPath(config, vectorEditState.pathId, vectorEditState.selectedPointIdx);
      if (newId) {
        persistConfig(); syncRightInspector(); void redrawEditor();
        showToast('Path berhasil dipisahkan menjadi 2 objek independen.', 'success');
      } else {
        showToast('Path membutuhkan minimal 4 titik untuk dipisahkan.', 'info');
      }
    });
    host.querySelector('#btn-vec-exit')?.addEventListener('click', exitVectorEditMode);

    // =========================================================================
    // CUSTOM RIGHT-CLICK CANVAS CONTEXT MENU (SCOPED STRICTLY TO #cpro-canvas-wrap)
    // =========================================================================
    const showCustomCanvasContextMenu = (clientX, clientY, targetIds) => {
      if (!ctxMenuEl) return;
      const hasTarget = targetIds.length > 0;
      const primaryRef = hasTarget ? getElementRefById(targetIds[0]) : null;
      const isLocked = hasTarget && targetIds.every(id => Boolean(getElementRefById(id)?.locked));
      const hasGroup = hasTarget && targetIds.some(id => Boolean(getElementRefById(id)?.groupId));
      const isImg = hasTarget && targetIds.length === 1 && Boolean(primaryRef?.src);
      const isVec = hasTarget && targetIds.length === 1 && Boolean(primaryRef?.isVectorPath);

      const mkBtn = (act, iconName, tip, { disabled = false, danger = false, active = false } = {}) =>
        `<button type="button" class="cpro-ctx-btn ${danger ? 'is-danger' : ''} ${active ? 'is-active' : ''}" data-ctx="${act}" title="${escapeHtml(tip)}" aria-label="${escapeHtml(tip)}" role="menuitem" ${disabled ? 'disabled' : ''}>${uiIcon(iconName, 17)}</button>`;
      const sep = `<span class="cpro-ctx-sep" role="separator"></span>`;

      if (hasTarget) {
        const items = [
          mkBtn('copy', 'copy', 'Copy (Ctrl+C)'),
          mkBtn('cut', 'scissors', 'Cut (Ctrl+X)', { disabled: isLocked }),
          mkBtn('paste', 'clipboardPaste', 'Paste (Ctrl+V)', { disabled: clipboardEntries.length === 0 }),
          mkBtn('duplicate', 'duplicate', 'Duplicate (Ctrl+D)'),
          mkBtn('delete', 'trash', 'Delete (Del)', { disabled: isLocked, danger: true }),
          sep,
          mkBtn('group', 'group', 'Group (Ctrl+G)', { disabled: isLocked || targetIds.length < 2 }),
          mkBtn('ungroup', 'ungroup', 'Ungroup (Ctrl+Shift+G)', { disabled: isLocked || !hasGroup }),
          mkBtn(isLocked ? 'unlock' : 'lock', isLocked ? 'unlock' : 'lock', isLocked ? 'Unlock Objek' : 'Lock Objek', { active: isLocked }),
          mkBtn('hide', 'eyeOff', 'Hide Objek', { disabled: isLocked }),
          sep,
          mkBtn('front', 'bringToFront', 'Bring to Front', { disabled: isLocked }),
          mkBtn('forward', 'moveForward', 'Bring Forward', { disabled: isLocked }),
          mkBtn('backward', 'moveBackward', 'Send Backward', { disabled: isLocked }),
          mkBtn('back', 'sendToBack', 'Send to Back', { disabled: isLocked }),
          sep,
          mkBtn('reset', 'rotateCcw', 'Reset Transform', { disabled: isLocked })
        ];
        if (isImg) items.push(mkBtn('crop', 'crop', 'Crop Gambar', { disabled: isLocked }));
        if (isVec) items.push(mkBtn('edit-path', 'spline', 'Edit Vector Path', { disabled: isLocked }));
        ctxMenuEl.innerHTML = items.join('');
      } else {
        ctxMenuEl.innerHTML = [
          mkBtn('paste', 'clipboardPaste', 'Paste (Ctrl+V)', { disabled: clipboardEntries.length === 0 }),
          mkBtn('select-all', 'selectAll', 'Select All (Ctrl+A)'),
          mkBtn('deselect', 'deselect', 'Deselect (Esc)', { disabled: getActiveSelectedIds().length === 0 }),
          sep,
          mkBtn('grid', 'grid', 'Toggle Grid', { active: showGrid }),
          sep,
          mkBtn('zoom-in', 'zoomIn', 'Zoom In'),
          mkBtn('zoom-out', 'zoomOut', 'Zoom Out'),
          mkBtn('zoom-fit', 'maximize', 'Fit to Screen')
        ].join('');
      }

      ctxMenuEl.classList.remove('hidden');
      // Position at pointer & clamp inside viewport so it never overflows
      const mw = ctxMenuEl.offsetWidth || 280;
      const mh = ctxMenuEl.offsetHeight || 48;
      const left = Math.max(8, Math.min(window.innerWidth - mw - 8, clientX));
      const top = Math.max(8, Math.min(window.innerHeight - mh - 8, clientY));
      ctxMenuEl.style.left = `${left}px`;
      ctxMenuEl.style.top = `${top}px`;

      ctxMenuEl.querySelectorAll('[data-ctx]').forEach(btn => {
        btn.addEventListener('click', (ev) => {
          ev.stopPropagation();
          const act = btn.dataset.ctx;
          closeContextMenu();
          if (act === 'copy') copySelectedObjects();
          else if (act === 'cut') cutSelectedObjects();
          else if (act === 'paste') pasteSelectedObjects();
          else if (act === 'duplicate') duplicateSelectedObjects();
          else if (act === 'delete') deleteAllSelected();
          else if (act === 'group') doGroupSelected();
          else if (act === 'ungroup') doUngroupSelected();
          else if (act === 'lock') doToggleLockSelected(true);
          else if (act === 'unlock') doToggleLockSelected(false);
          else if (act === 'hide') doHideSelected();
          else if (act === 'front') doReorderSelected('front');
          else if (act === 'forward') doReorderSelected('forward');
          else if (act === 'backward') doReorderSelected('backward');
          else if (act === 'back') doReorderSelected('back');
          else if (act === 'reset') doResetTransformSelected();
          else if (act === 'crop' && primaryRef) enterCropMode(primaryRef.id);
          else if (act === 'edit-path' && primaryRef) enterVectorEditMode(primaryRef.id);
          else if (act === 'select-all') selectAllElementsOnCanvas();
          else if (act === 'deselect') { setSingleSelection(''); syncRightInspector(); void redrawEditor(); }
          else if (act === 'grid') {
            showGrid = !showGrid;
            host.querySelector('#btn-ed-grid')?.classList.toggle('is-active', showGrid);
            void redrawEditor();
          }
          else if (act === 'zoom-in') applyEditorZoom(editorZoom + 20);
          else if (act === 'zoom-out') applyEditorZoom(editorZoom - 20);
          else if (act === 'zoom-fit') applyEditorZoom(100);
        });
      });
    };

    // IMPORTANT: preventDefault() ONLY on canvas workspace (#cpro-canvas-wrap), NEVER on whole app/sidebar/inputs!
    if (canvasWrapEl) {
      canvasWrapEl.addEventListener('contextmenu', (e) => {
        e.preventDefault();
        e.stopPropagation();
        if (canvasPreviewMode) return;
        const pt = toCanvasCoords(e);
        let hit = null;
        for (let i = lastHitBoxes.length - 1; i >= 0; i -= 1) {
          const b = lastHitBoxes[i];
          if (pt.x >= b.x && pt.x <= b.x + b.w && pt.y >= b.y && pt.y <= b.y + b.h) { hit = b; break; }
        }
        if (hit) {
          if (!selectedIds.has(hit.id)) {
            const expanded = expandSelectionWithGroups(config, [hit.id]);
            selectedIds = new Set(expanded);
            selectedId = hit.id;
            syncRightInspector();
            void redrawEditor();
          }
          showCustomCanvasContextMenu(e.clientX, e.clientY, getActiveSelectedIds());
        } else {
          showCustomCanvasContextMenu(e.clientX, e.clientY, []);
        }
      });
    }
    if (container._cproOutsideCtxClick) {
      document.removeEventListener('pointerdown', container._cproOutsideCtxClick);
    }
    container._cproOutsideCtxClick = (e) => {
      if (ctxMenuEl && !ctxMenuEl.classList.contains('hidden') && !ctxMenuEl.contains(e.target)) {
        closeContextMenu();
      }
    };
    document.addEventListener('pointerdown', container._cproOutsideCtxClick);

    // Floating Pill Actions
    const toggleStyleAcrossSelected = (prop) => {
      const primary = getElementRefById(selectedId || getActiveSelectedIds()[0]);
      const nextVal = !Boolean(primary?.[prop]);
      mutateSelected(el => { el[prop] = nextVal; });
    };
    host.querySelector('#fp-bold')?.addEventListener('click', () => toggleStyleAcrossSelected('bold'));
    host.querySelector('#fp-italic')?.addEventListener('click', () => toggleStyleAcrossSelected('italic'));
    host.querySelector('#fp-underline')?.addEventListener('click', () => toggleStyleAcrossSelected('underline'));
    host.querySelector('#fp-center')?.addEventListener('click', () => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return;
      pushUndo();
      const { W, H } = getDocDimensions(config);
      alignCanvasObjects(config, ids, lastHitBoxes, W, H, 'center');
      persistConfig(); syncRightInspector(); void redrawEditor();
    });
    host.querySelector('#fp-dup')?.addEventListener('click', duplicateSelectedObjects);
    host.querySelector('#fp-lock')?.addEventListener('click', () => doToggleLockSelected());
    host.querySelector('#fp-del')?.addEventListener('click', deleteAllSelected);

    // =========================================================================
    // RIGHT PANEL: INSPECTOR BINDINGS (RENAME, LAYER, IMAGE, SHAPE, VECTOR, TYPO, POS)
    // =========================================================================
    host.querySelector('#rp-el-select')?.addEventListener('change', (e) => {
      if (e.target.value === '__multi__') return;
      const expanded = expandSelectionWithGroups(config, [e.target.value]);
      selectedIds = new Set(expanded.length > 0 ? expanded : [e.target.value]);
      selectedId = e.target.value;
      syncRightInspector();
      void redrawEditor();
    });
    host.querySelector('#rp-name-val')?.addEventListener('change', (e) => {
      if (!selectedId) return;
      pushUndo();
      renameCanvasObject(config, selectedId, e.target.value);
      persistConfig(); syncRightInspector();
    });
    host.querySelector('#rp-act-group')?.addEventListener('click', doGroupSelected);
    host.querySelector('#rp-act-ungroup')?.addEventListener('click', doUngroupSelected);
    host.querySelector('#rp-act-lock')?.addEventListener('click', () => doToggleLockSelected());
    host.querySelector('#rp-act-hide')?.addEventListener('click', () => {
      const cur = getElementRefById(selectedId);
      if (cur && cur.visible === false) {
        pushUndo();
        setObjectsVisible(config, [cur.id], true);
        persistConfig(); syncRightInspector(); void redrawEditor();
      } else {
        doHideSelected();
      }
    });
    host.querySelector('#rp-act-front')?.addEventListener('click', () => doReorderSelected('front'));
    host.querySelector('#rp-act-forward')?.addEventListener('click', () => doReorderSelected('forward'));
    host.querySelector('#rp-act-backward')?.addEventListener('click', () => doReorderSelected('backward'));
    host.querySelector('#rp-act-back')?.addEventListener('click', () => doReorderSelected('back'));

    // Image Editor Panel Controls
    host.querySelector('#rp-img-crop')?.addEventListener('click', () => {
      if (selectedId) enterCropMode(selectedId);
    });
    const replaceFileInp = host.querySelector('#rp-img-replace-file');
    host.querySelector('#rp-img-replace')?.addEventListener('click', () => replaceFileInp?.click());
    replaceFileInp?.addEventListener('change', (e) => {
      const f = e.target.files?.[0];
      const cur = getElementRefById(selectedId);
      if (!f || !cur || !cur.src || cur.locked) return;
      const r = new FileReader();
      r.onload = () => {
        pushUndo();
        cur.src = String(r.result || '');
        cur.crop = null;
        persistConfig(); syncRightInspector(); void redrawEditor();
        showToast(`Gambar "${cur.label || 'Objek'}" diganti sambil mempertahankan posisi & ukuran.`, 'success');
      };
      r.readAsDataURL(f);
      e.target.value = '';
    });
    host.querySelector('#rp-img-fliph')?.addEventListener('click', () => mutateSelected(el => { el.flipX = !el.flipX; }));
    host.querySelector('#rp-img-flipv')?.addEventListener('click', () => mutateSelected(el => { el.flipY = !el.flipY; }));
    host.querySelector('#rp-img-reset')?.addEventListener('click', doResetTransformSelected);
    host.querySelector('#rp-img-fit')?.addEventListener('change', (e) => mutateSelected(el => { el.fitMode = e.target.value; }));
    host.querySelector('#rp-img-lock-ratio')?.addEventListener('change', (e) => mutateSelected(el => { el.lockAspect = e.target.checked; }));
    host.querySelector('#rp-img-mask')?.addEventListener('change', (e) => mutateSelected(el => { el.maskShape = e.target.value; }));
    host.querySelector('#rp-img-bw')?.addEventListener('input', (e) => mutateSelected(el => { el.borderWidth = Math.max(0, Number(e.target.value) || 0); }, false));
    host.querySelector('#rp-img-bc')?.addEventListener('input', (e) => mutateSelected(el => { el.borderColor = e.target.value; }, false));
    host.querySelector('#rp-img-rad')?.addEventListener('input', (e) => mutateSelected(el => { el.borderRadius = Math.max(0, Number(e.target.value) || 0); }, false));
    host.querySelector('#rp-img-shd')?.addEventListener('input', (e) => mutateSelected(el => { el.shadowBlur = Math.max(0, Number(e.target.value) || 0); }, false));

    // Shape & Vector Panel Controls
    host.querySelector('#rp-vec-edit-btn')?.addEventListener('click', () => {
      if (selectedId) enterVectorEditMode(selectedId);
    });
    host.querySelector('#rp-vec-close-btn')?.addEventListener('click', () => mutateSelected(el => { el.closed = !el.closed; }));
    host.querySelector('#rp-sh-fill')?.addEventListener('input', (e) => mutateSelected(el => { el.fillColor = e.target.value; }, false));
    host.querySelector('#rp-sh-nofill')?.addEventListener('change', (e) => mutateSelected(el => {
      el.fillColor = e.target.checked ? 'transparent' : (host.querySelector('#rp-sh-fill')?.value || '#fef3c7');
    }));
    host.querySelector('#rp-sh-stroke')?.addEventListener('input', (e) => mutateSelected(el => { el.strokeColor = e.target.value; el.color = e.target.value; }, false));
    host.querySelector('#rp-sh-grad')?.addEventListener('change', (e) => mutateSelected(el => { el.gradientEnabled = e.target.checked; }));
    host.querySelector('#rp-sh-grad2')?.addEventListener('input', (e) => mutateSelected(el => { el.gradientColor2 = e.target.value; }, false));
    host.querySelector('#rp-sh-gdeg')?.addEventListener('input', (e) => mutateSelected(el => { el.gradientAngle = Number(e.target.value) || 0; }, false));
    host.querySelector('#rp-sh-sw')?.addEventListener('input', (e) => mutateSelected(el => { el.strokeWidth = Math.max(0, Number(e.target.value) || 0); }, false));
    host.querySelector('#rp-sh-sstyle')?.addEventListener('change', (e) => mutateSelected(el => { el.strokeStyle = e.target.value; }));
    host.querySelector('#rp-sh-rad')?.addEventListener('input', (e) => mutateSelected(el => { el.borderRadius = Math.max(0, Number(e.target.value) || 0); }, false));
    host.querySelector('#rp-sh-shd')?.addEventListener('input', (e) => mutateSelected(el => { el.shadowBlur = Math.max(0, Number(e.target.value) || 0); }, false));

    // Text, Typography & Position Controls
    host.querySelector('#rp-text-val')?.addEventListener('input', (e) => {
      const cur = getElementRefById(selectedId);
      if (cur?.locked) return;
      const cfgKey = CONFIG_KEY_BY_EL_ID[selectedId];
      if (cur && (cur.isCustomText || String(selectedId).startsWith('custom_'))) cur.text = e.target.value;
      else if (cfgKey) config[cfgKey] = e.target.value;
      persistConfig(); void redrawEditor();
    });
    host.querySelector('#rp-font')?.addEventListener('change', (e) => mutateSelected(el => { el.fontFamily = e.target.value; }));
    const adjustSize = (delta) => mutateSelected(el => {
      if (el.kind) el.wPx = Math.max(24, Math.min(1600, (el.wPx || 260) + delta * 10));
      else if (['logoLeft', 'logoRight', 'qrBlock'].includes(el.id) || el.src) el.sizePx = Math.max(40, Math.min(640, (el.sizePx || 104) + delta * 4));
      else el.fontSize = Math.max(10, Math.min(180, (el.fontSize || 24) + delta));
    });
    host.querySelector('#rp-size-dec')?.addEventListener('click', () => adjustSize(-2));
    host.querySelector('#rp-size-inc')?.addEventListener('click', () => adjustSize(2));
    host.querySelector('#rp-size-val')?.addEventListener('input', (e) => {
      const v = Math.max(10, Math.min(1600, Number(e.target.value) || 24));
      mutateSelected(el => {
        if (el.kind) el.wPx = v;
        else if (['logoLeft', 'logoRight', 'qrBlock'].includes(el.id) || el.src) el.sizePx = v;
        else el.fontSize = Math.min(240, v);
      }, false);
    });
    host.querySelector('#rp-color')?.addEventListener('input', (e) => mutateSelected(el => { el.color = e.target.value; }, false));
    host.querySelector('#rp-bold')?.addEventListener('click', () => toggleStyleAcrossSelected('bold'));
    host.querySelector('#rp-italic')?.addEventListener('click', () => toggleStyleAcrossSelected('italic'));
    host.querySelector('#rp-underline')?.addEventListener('click', () => toggleStyleAcrossSelected('underline'));
    host.querySelectorAll('[data-rp-align]').forEach(b => b.addEventListener('click', () => mutateSelected(el => { el.align = b.dataset.rpAlign; })));
    host.querySelector('#rp-effect')?.addEventListener('change', (e) => mutateSelected(el => { el.textEffect = e.target.value; }));
    host.querySelector('#rp-ls-dec')?.addEventListener('click', () => mutateSelected(el => { el.letterSpacing = Math.max(-4, (Number(el.letterSpacing) || 0) - 1); }));
    host.querySelector('#rp-ls-inc')?.addEventListener('click', () => mutateSelected(el => { el.letterSpacing = Math.min(24, (Number(el.letterSpacing) || 0) + 1); }));
    host.querySelector('#rp-ls-val')?.addEventListener('input', (e) => mutateSelected(el => { el.letterSpacing = Number(e.target.value) || 0; }, false));
    host.querySelector('#rp-role-style')?.addEventListener('change', (e) => { config.rolePillStyle = e.target.value === 'pill'; persistConfig(); void redrawEditor(); });
    host.querySelector('#rp-opacity')?.addEventListener('input', (e) => mutateSelected(el => { el.opacity = Number(e.target.value); }, false));
    host.querySelector('#rp-accent')?.addEventListener('input', (e) => { config.accentColor = e.target.value; persistConfig(); void redrawEditor(); });
    host.querySelector('#rp-secondary')?.addEventListener('input', (e) => { config.secondaryColor = e.target.value; persistConfig(); void redrawEditor(); });
    host.querySelector('#rp-pos-x')?.addEventListener('input', (e) => mutateSelected(el => {
      const nextX = Math.max(1, Math.min(99, Number(e.target.value) || 50));
      if (el.isVectorPath) {
        const b = getVectorPathBounds(el);
        const targetCx = (nextX / 100) * (canvas.width || 1754);
        translateVectorPath(el, targetCx - b.cx, 0);
      } else el.xPct = nextX;
    }, false));
    host.querySelector('#rp-pos-y')?.addEventListener('input', (e) => mutateSelected(el => {
      const nextY = Math.max(1, Math.min(99, Number(e.target.value) || 50));
      if (el.isVectorPath) {
        const b = getVectorPathBounds(el);
        const targetCy = (nextY / 100) * (canvas.height || 1240);
        translateVectorPath(el, 0, targetCy - b.cy);
      } else el.yPct = nextY;
    }, false));
    host.querySelector('#rp-dim-w')?.addEventListener('input', (e) => mutateSelected(el => {
      const v = Math.max(16, Math.min(1850, Number(e.target.value) || 120));
      if (el.kind) el.wPx = v;
      else if (el.src) { el.wPx = v; el.sizePx = v; }
      else if (['logoLeft', 'logoRight', 'qrBlock'].includes(el.id)) el.sizePx = v;
    }, false));
    host.querySelector('#rp-dim-h')?.addEventListener('input', (e) => mutateSelected(el => {
      const v = Math.max(4, Math.min(1200, Number(e.target.value) || 80));
      if (el.kind) el.hPx = v;
      else if (el.src) el.hPx = v;
    }, false));
    host.querySelector('#rp-rot')?.addEventListener('input', (e) => mutateSelected(el => { el.rotationDeg = Number(e.target.value) || 0; }, false));
    host.querySelector('#rp-flip-x-btn')?.addEventListener('click', () => mutateSelected(el => { el.flipX = !el.flipX; }));
    host.querySelector('#rp-flip-y-btn')?.addEventListener('click', () => mutateSelected(el => { el.flipY = !el.flipY; }));
    host.querySelector('#rp-center-x')?.addEventListener('click', () => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return;
      pushUndo();
      const { W, H } = getDocDimensions(config);
      alignCanvasObjects(config, ids, lastHitBoxes, W, H, 'center-page');
      persistConfig(); syncRightInspector(); void redrawEditor();
    });
    host.querySelector('#rp-reset-tx')?.addEventListener('click', doResetTransformSelected);
    host.querySelector('#rp-visible')?.addEventListener('change', (e) => {
      const ids = getActiveSelectedIds();
      if (ids.length === 0) return;
      pushUndo();
      setObjectsVisible(config, ids, e.target.checked);
      persistConfig(); syncRightInspector(); void redrawEditor();
    });
    host.querySelector('#rp-locked')?.addEventListener('change', (e) => doToggleLockSelected(e.target.checked));
    host.querySelector('#rp-reset-pos')?.addEventListener('click', () => {
      pushUndo();
      config.elements = createDefaultCertificateElements(getCertificateTemplateById(config.templateId));
      persistConfig(); syncRightInspector(); void redrawEditor();
    });

    // =========================================================================
    // PROFESSIONAL DOCUMENT-SPACE POINTER ENGINE
    // (Pan, Pen, FreeDraw, Crop, Vector Path Edit, 8-Handle Resize, Rotation,
    //  Multi-Object Transform, Smart Guides, Marquee Selection, 1-Drag=1-History)
    // =========================================================================
    let pendingNarrowId = '';
    let didDragMove = false;
    const toCanvasCoords = (evt) => {
      const rect = canvas.getBoundingClientRect();
      return {
        x: (evt.clientX - rect.left) * (canvas.width / Math.max(1, rect.width)),
        y: (evt.clientY - rect.top) * (canvas.height / Math.max(1, rect.height))
      };
    };

    const getSelectionGroupBox = () => {
      const ids = getActiveSelectedIds();
      const boxes = ids.map(id => lastHitBoxes.find(b => b.id === id)).filter(Boolean);
      return getCombinedBounds(boxes);
    };

    canvas.addEventListener('pointerdown', (e) => {
      if (e.button === 2) return; // Right-click handled exclusively by contextmenu
      closeContextMenu();
      if (canvasPreviewMode) return;

      // 1. Pan Canvas (Space+Drag, Pan Tool, or Middle Mouse)
      if (activeTool === 'pan' || spacePanHeld || e.button === 1) {
        interactionMode = 'pan';
        panStart = {
          clientX: e.clientX,
          clientY: e.clientY,
          scrollLeft: canvasWrapEl?.scrollLeft || 0,
          scrollTop: canvasWrapEl?.scrollTop || 0
        };
        canvas.style.cursor = 'grabbing';
        canvas.setPointerCapture?.(e.pointerId);
        return;
      }

      const pt = toCanvasCoords(e);

      // 2. Free Draw Tool
      if (activeTool === 'freedraw') {
        interactionMode = 'freedraw';
        draftPath = { mode: 'freedraw', points: [{ x: pt.x, y: pt.y }] };
        canvas.setPointerCapture?.(e.pointerId);
        void redrawEditor();
        return;
      }

      // 3. Pen Tool (Click anchor, drag to pull Bezier handle)
      if (activeTool === 'pen') {
        if (!draftPath || draftPath.mode !== 'pen') {
          draftPath = { mode: 'pen', points: [] };
        }
        // Close path if clicking near first point (>= 3 pts)
        if (draftPath.points.length >= 3) {
          const first = draftPath.points[0];
          if (Math.hypot(pt.x - first.x, pt.y - first.y) <= 18) {
            commitDraftPenPath(true);
            return;
          }
        }
        draftPath.points.push({ x: Math.round(pt.x), y: Math.round(pt.y), type: 'corner', cpIn: null, cpOut: null });
        interactionMode = 'pen-handle';
        dragStartCanvas = pt;
        canvas.setPointerCapture?.(e.pointerId);
        void redrawEditor();
        return;
      }

      // 4. Image Crop Mode
      if (cropState) {
        const cBox = lastHitBoxes.find(b => b.id === cropState.imageId);
        if (cBox) {
          const bx = cBox.x + 6, by = cBox.y + 6, bw = Math.max(1, cBox.w - 12), bh = Math.max(1, cBox.h - 12);
          const fx = bx + cropState.x * bw, fy = by + cropState.y * bh;
          const fw = cropState.w * bw, fh = cropState.h * bh;
          const corners = [
            ['nw', fx, fy], ['ne', fx + fw, fy], ['sw', fx, fy + fh], ['se', fx + fw, fy + fh]
          ];
          const hitCorner = corners.find(([, cx, cy]) => Math.hypot(pt.x - cx, pt.y - cy) <= 18);
          dragStartCanvas = pt;
          dragOrigState = { ...cropState, bw, bh };
          if (hitCorner) {
            interactionMode = 'crop-resize';
            resizeCorner = hitCorner[0];
          } else {
            interactionMode = 'crop-move';
          }
          canvas.setPointerCapture?.(e.pointerId);
        }
        return;
      }

      // 5. Vector Path Edit Mode (Anchors & Bezier Handles)
      if (vectorEditState) {
        const p = getElementRefById(vectorEditState.pathId);
        if (p && Array.isArray(p.points)) {
          // Check Bezier handles first
          for (let i = 0; i < p.points.length; i += 1) {
            const anchor = p.points[i];
            for (const hKey of ['cpIn', 'cpOut']) {
              const cp = anchor[hKey];
              if (cp && Math.hypot(pt.x - cp.x, pt.y - cp.y) <= 14) {
                historyMgr.beginTransaction(snapshotConfigState());
                vectorEditState.selectedPointIdx = i;
                vectorEditState.dragHandle = hKey;
                interactionMode = 'vec-handle';
                canvas.setPointerCapture?.(e.pointerId);
                void redrawEditor();
                return;
              }
            }
          }
          // Check Anchor points
          for (let i = 0; i < p.points.length; i += 1) {
            const anchor = p.points[i];
            if (Math.hypot(pt.x - anchor.x, pt.y - anchor.y) <= 16) {
              historyMgr.beginTransaction(snapshotConfigState());
              vectorEditState.selectedPointIdx = i;
              interactionMode = 'vec-anchor';
              canvas.setPointerCapture?.(e.pointerId);
              void redrawEditor();
              return;
            }
          }
          // Click on a segment to add anchor point
          for (let i = 0; i < p.points.length - (p.closed ? 0 : 1); i += 1) {
            const a = p.points[i];
            const b = p.points[(i + 1) % p.points.length];
            const abx = b.x - a.x, aby = b.y - a.y;
            const len2 = abx * abx + aby * aby;
            if (len2 < 1) continue;
            const t = Math.max(0.05, Math.min(0.95, ((pt.x - a.x) * abx + (pt.y - a.y) * aby) / len2));
            const px = a.x + t * abx, py = a.y + t * aby;
            if (Math.hypot(pt.x - px, pt.y - py) <= 12) {
              pushUndo();
              const ins = addVectorAnchorPoint(p, i + 1, Math.round(px), Math.round(py));
              vectorEditState.selectedPointIdx = ins;
              persistConfig(); void redrawEditor();
              return;
            }
          }
          // Clicked outside -> exit vector edit mode
          exitVectorEditMode();
        }
      }

      const isMultiModifier = Boolean(e.shiftKey || e.ctrlKey || e.metaKey);
      const activeIds = getActiveSelectedIds();
      const allLocked = activeIds.length > 0 && activeIds.every(id => Boolean(getElementRefById(id)?.locked));
      const groupBox = activeIds.length > 0 ? getSelectionGroupBox() : null;

      // 6. Check 8 Resize Handles + Top Rotation Handle (Single & Multi-Object!)
      if (!isMultiModifier && groupBox && !allLocked) {
        const handleHit = hitTestSelectionHandle(pt, groupBox, 22);
        if (handleHit) {
          historyMgr.beginTransaction(snapshotConfigState());
          dragStartCanvas = pt;
          const origMap = {};
          for (const id of activeIds) {
            const ref = getElementRefById(id);
            const box = lastHitBoxes.find(b => b.id === id);
            if (!ref || ref.locked) continue;
            origMap[id] = {
              xPct: Number(ref.xPct) || 50,
              yPct: Number(ref.yPct) || 50,
              wPx: Number(ref.wPx) || (box?.w || 160),
              hPx: Number(ref.hPx) || (box?.h || 100),
              sizePx: Number(ref.sizePx) || 104,
              fontSize: Number(ref.fontSize) || 24,
              rotationDeg: Number(ref.rotationDeg) || 0,
              cx: box ? box.x + box.w / 2 : ((Number(ref.xPct) || 50) / 100) * canvas.width,
              cy: box ? box.y + box.h / 2 : ((Number(ref.yPct) || 50) / 100) * canvas.height,
              points: ref.isVectorPath ? JSON.parse(JSON.stringify(ref.points || [])) : null
            };
          }
          if (handleHit.name === 'rotate') {
            interactionMode = 'rotate';
            const startAng = Math.atan2(pt.y - groupBox.cy, pt.x - groupBox.cx);
            dragOrigState = { groupBox, startAng, map: origMap };
          } else {
            interactionMode = 'resize';
            resizeCorner = handleHit.name;
            dragOrigState = { groupBox, map: origMap };
          }
          canvas.setPointerCapture?.(e.pointerId);
          return;
        }
      }

      // 7. Hit Test Objects (Topmost first; hidden objects not in hitBoxes)
      let hit = null;
      for (let i = lastHitBoxes.length - 1; i >= 0; i -= 1) {
        const b = lastHitBoxes[i];
        if (pt.x >= b.x && pt.x <= b.x + b.w && pt.y >= b.y && pt.y <= b.y + b.h) { hit = b; break; }
      }

      if (hit) {
        const hitGroup = expandSelectionWithGroups(config, [hit.id]);
        if (isMultiModifier) {
          // Shift+Click or Ctrl+Click: multi-select add/toggle
          if (selectedIds.has(hit.id)) {
            for (const gid of hitGroup) selectedIds.delete(gid);
            selectedId = [...selectedIds].pop() || '';
          } else {
            for (const gid of hitGroup) selectedIds.add(gid);
            selectedId = hit.id;
          }
          syncRightInspector();
          void redrawEditor();
          return;
        }

        pendingNarrowId = '';
        if (selectedIds.size > 1 && selectedIds.has(hit.id)) {
          selectedId = hit.id;
          pendingNarrowId = hit.id;
        } else {
          selectedIds = new Set(hitGroup.length > 0 ? hitGroup : [hit.id]);
          selectedId = hit.id;
        }

        const dragIds = getActiveSelectedIds();
        const origMap = {};
        for (const id of dragIds) {
          const r = getElementRefById(id);
          if (!r || r.locked) continue;
          origMap[id] = {
            xPct: Number(r.xPct) || 50,
            yPct: Number(r.yPct) || 50,
            points: r.isVectorPath ? JSON.parse(JSON.stringify(r.points || [])) : null
          };
        }
        const origGroupBox = getSelectionGroupBox();
        if (Object.keys(origMap).length > 0) {
          historyMgr.beginTransaction(snapshotConfigState());
          interactionMode = 'drag';
          didDragMove = false;
          dragStartCanvas = pt;
          dragOrigState = { map: origMap, origGroupBox };
          canvas.setPointerCapture?.(e.pointerId);
        }
        syncRightInspector();
        void redrawEditor();
      } else {
        // 8. Empty Canvas -> Start Marquee Selection Box!
        if (!isMultiModifier) {
          setSingleSelection('');
        }
        interactionMode = 'marquee';
        marqueeRect = { x1: pt.x, y1: pt.y, x2: pt.x, y2: pt.y };
        dragStartCanvas = pt;
        canvas.setPointerCapture?.(e.pointerId);
        syncRightInspector();
        void redrawEditor();
      }
    });

    canvas.addEventListener('pointermove', (e) => {
      if (interactionMode === 'pan') {
        if (canvasWrapEl) {
          canvasWrapEl.scrollLeft = panStart.scrollLeft - (e.clientX - panStart.clientX);
          canvasWrapEl.scrollTop = panStart.scrollTop - (e.clientY - panStart.clientY);
        }
        return;
      }

      const pt = toCanvasCoords(e);

      if (interactionMode === 'none') {
        if (activeTool === 'pan' || spacePanHeld) { canvas.style.cursor = 'grab'; return; }
        if (activeTool === 'pen' || activeTool === 'freedraw') { canvas.style.cursor = 'crosshair'; return; }
        if (cropState || vectorEditState) { canvas.style.cursor = 'crosshair'; return; }
        const gBox = getSelectionGroupBox();
        const h = gBox ? hitTestSelectionHandle(pt, gBox, 22) : null;
        canvas.style.cursor = h ? h.cursor : 'default';
        return;
      }

      if (interactionMode === 'freedraw' && draftPath) {
        const last = draftPath.points[draftPath.points.length - 1];
        if (!last || Math.hypot(pt.x - last.x, pt.y - last.y) >= 8) {
          draftPath.points.push({ x: Math.round(pt.x), y: Math.round(pt.y) });
          void redrawEditor();
        }
        return;
      }

      if (interactionMode === 'pen-handle' && draftPath && draftPath.points.length > 0) {
        const curPt = draftPath.points[draftPath.points.length - 1];
        if (Math.hypot(pt.x - curPt.x, pt.y - curPt.y) > 8) {
          curPt.type = 'smooth';
          curPt.cpOut = { x: Math.round(pt.x), y: Math.round(pt.y) };
          curPt.cpIn = { x: Math.round(curPt.x - (pt.x - curPt.x)), y: Math.round(curPt.y - (pt.y - curPt.y)) };
          void redrawEditor();
        }
        return;
      }

      if (interactionMode === 'crop-move' && cropState) {
        const dx = (pt.x - dragStartCanvas.x) / Math.max(1, dragOrigState.bw);
        const dy = (pt.y - dragStartCanvas.y) / Math.max(1, dragOrigState.bh);
        cropState.offsetX = Math.max(-0.45, Math.min(0.45, dragOrigState.offsetX - dx));
        cropState.offsetY = Math.max(-0.45, Math.min(0.45, dragOrigState.offsetY - dy));
        const imgObj = getElementRefById(cropState.imageId);
        if (imgObj) imgObj.crop = { ...cropState };
        void redrawEditor();
        return;
      }

      if (interactionMode === 'crop-resize' && cropState) {
        const dx = (pt.x - dragStartCanvas.x) / Math.max(1, dragOrigState.bw);
        const dy = (pt.y - dragStartCanvas.y) / Math.max(1, dragOrigState.bh);
        let { x, y, w, h } = dragOrigState;
        if (resizeCorner.includes('w')) { x = Math.max(0, Math.min(x + w - 0.15, x + dx)); w = (dragOrigState.x + dragOrigState.w) - x; }
        if (resizeCorner.includes('e')) { w = Math.max(0.15, Math.min(1 - x, w + dx)); }
        if (resizeCorner.includes('n')) { y = Math.max(0, Math.min(y + h - 0.15, y + dy)); h = (dragOrigState.y + dragOrigState.h) - y; }
        if (resizeCorner.includes('s')) { h = Math.max(0.15, Math.min(1 - y, h + dy)); }
        cropState.x = x; cropState.y = y; cropState.w = w; cropState.h = h;
        const imgObj = getElementRefById(cropState.imageId);
        if (imgObj) imgObj.crop = { ...cropState };
        void redrawEditor();
        return;
      }

      if (interactionMode === 'vec-anchor' && vectorEditState) {
        const p = getElementRefById(vectorEditState.pathId);
        if (p) {
          moveVectorAnchorPoint(p, vectorEditState.selectedPointIdx, Math.round(pt.x), Math.round(pt.y));
          void redrawEditor();
        }
        return;
      }

      if (interactionMode === 'vec-handle' && vectorEditState) {
        const p = getElementRefById(vectorEditState.pathId);
        if (p) {
          moveVectorBezierHandle(p, vectorEditState.selectedPointIdx, vectorEditState.dragHandle, Math.round(pt.x), Math.round(pt.y));
          void redrawEditor();
        }
        return;
      }

      if (interactionMode === 'marquee' && marqueeRect) {
        marqueeRect.x2 = pt.x;
        marqueeRect.y2 = pt.y;
        void redrawEditor();
        return;
      }

      // ROTATE (Single & Multi-Object Group Rotation; Shift = 15° snap)
      if (interactionMode === 'rotate') {
        const { groupBox, startAng, map } = dragOrigState;
        const curAng = Math.atan2(pt.y - groupBox.cy, pt.x - groupBox.cx);
        let deltaDeg = ((curAng - startAng) * 180) / Math.PI;
        if (e.shiftKey) deltaDeg = Math.round(deltaDeg / 15) * 15;
        const rad = (deltaDeg * Math.PI) / 180;
        const entries = Object.entries(map || {});
        const isMulti = entries.length > 1;
        for (const [id, orig] of entries) {
          const ref = getElementRefById(id);
          if (!ref || ref.locked) continue;
          ref.rotationDeg = Math.round(((orig.rotationDeg + deltaDeg + 180) % 360 + 360) % 360 - 180);
          if (isMulti && !ref.isVectorPath) {
            const ox = orig.cx - groupBox.cx;
            const oy = orig.cy - groupBox.cy;
            const rx = groupBox.cx + ox * Math.cos(rad) - oy * Math.sin(rad);
            const ry = groupBox.cy + ox * Math.sin(rad) + oy * Math.cos(rad);
            ref.xPct = Number(Math.max(2, Math.min(98, (rx / canvas.width) * 100)).toFixed(2));
            ref.yPct = Number(Math.max(2, Math.min(98, (ry / canvas.height) * 100)).toFixed(2));
          }
        }
        syncRightInspector(); void redrawEditor();
        return;
      }

      // 8-HANDLE RESIZE (Single & Multi-Object, Shift = Lock Aspect, Alt = Scale from Center)
      if (interactionMode === 'resize') {
        const { groupBox, map } = dragOrigState;
        const entries = Object.entries(map || {});
        if (entries.length === 0) return;
        const hName = resizeCorner;
        const fromCenter = Boolean(e.altKey);
        const origW = Math.max(16, groupBox.w);
        const origH = Math.max(16, groupBox.h);
        const mul = fromCenter ? 2 : 1;

        let dx = 0, dy = 0;
        if (hName.includes('e')) dx = (pt.x - dragStartCanvas.x) * mul;
        else if (hName.includes('w')) dx = (dragStartCanvas.x - pt.x) * mul;
        if (hName.includes('s')) dy = (pt.y - dragStartCanvas.y) * mul;
        else if (hName.includes('n')) dy = (dragStartCanvas.y - pt.y) * mul;

        let scaleX = hName === 'n' || hName === 's' ? 1 : Math.max(0.15, (origW + dx) / origW);
        let scaleY = hName === 'e' || hName === 'w' ? 1 : Math.max(0.15, (origH + dy) / origH);

        const singleRef = entries.length === 1 ? getElementRefById(entries[0][0]) : null;
        const forceAspect = Boolean(e.shiftKey) || (singleRef?.src && singleRef.lockAspect !== false && hName.length === 2);
        if (forceAspect && hName.length === 2) {
          const uni = Math.max(0.15, (scaleX + scaleY) / 2);
          scaleX = uni;
          scaleY = uni;
        }
        const uniScale = hName.length === 2 ? (scaleX + scaleY) / 2 : (hName === 'e' || hName === 'w' ? scaleX : scaleY);
        const anchorX = fromCenter ? groupBox.cx : (hName.includes('w') ? groupBox.x + groupBox.w : (hName.includes('e') ? groupBox.x : groupBox.cx));
        const anchorY = fromCenter ? groupBox.cy : (hName.includes('n') ? groupBox.y + groupBox.h : (hName.includes('s') ? groupBox.y : groupBox.cy));

        for (const [id, orig] of entries) {
          const ref = getElementRefById(id);
          if (!ref || ref.locked) continue;
          if (ref.isVectorPath && orig.points) {
            ref.points = JSON.parse(JSON.stringify(orig.points));
            scaleVectorPath(ref, scaleX, scaleY, anchorX, anchorY);
          } else if (ref.kind) {
            ref.wPx = Math.round(Math.max(24, Math.min(1800, orig.wPx * scaleX)));
            if (ref.kind !== 'line') ref.hPx = Math.round(Math.max(16, Math.min(1200, orig.hPx * scaleY)));
          } else if (ref.src) {
            if (forceAspect) {
              ref.sizePx = Math.round(Math.max(36, Math.min(820, orig.sizePx * uniScale)));
              ref.wPx = undefined; ref.hPx = undefined;
            } else {
              ref.wPx = Math.round(Math.max(32, Math.min(1400, orig.wPx * scaleX)));
              ref.hPx = Math.round(Math.max(32, Math.min(1100, orig.hPx * scaleY)));
              ref.sizePx = Math.max(ref.wPx, ref.hPx);
            }
          } else if (['logoLeft', 'logoRight', 'qrBlock'].includes(ref.id)) {
            ref.sizePx = Math.round(Math.max(40, Math.min(480, orig.sizePx * uniScale)));
          } else {
            ref.fontSize = Math.round(Math.max(10, Math.min(180, orig.fontSize * uniScale)));
          }
          if (entries.length > 1 && !ref.isVectorPath) {
            const ncx = anchorX + (orig.cx - anchorX) * scaleX;
            const ncy = anchorY + (orig.cy - anchorY) * scaleY;
            ref.xPct = Number(Math.max(2, Math.min(98, (ncx / canvas.width) * 100)).toFixed(2));
            ref.yPct = Number(Math.max(2, Math.min(98, (ncy / canvas.height) * 100)).toFixed(2));
          }
        }
        syncRightInspector(); void redrawEditor();
        return;
      }

      // DRAG (Single & Multi-Object + Smart Guides & Snapping)
      if (interactionMode === 'drag') {
        const origMap = dragOrigState?.map || {};
        const entries = Object.entries(origMap);
        let rawDx = pt.x - dragStartCanvas.x;
        let rawDy = pt.y - dragStartCanvas.y;
        if (Math.hypot(rawDx, rawDy) > 3) didDragMove = true;

        const origG = dragOrigState.origGroupBox;
        let guides = [];
        if (origG && (snapToGrid || snapToObject || smartGuidesEnabled)) {
          const movingBox = { x: origG.x + rawDx, y: origG.y + rawDy, w: origG.w, h: origG.h };
          const selSet = new Set(Object.keys(origMap));
          const others = lastHitBoxes.filter(b => !selSet.has(b.id));
          const res = computeSnapAndSmartGuides({
            movingBox,
            otherBoxes: others,
            W: canvas.width,
            H: canvas.height,
            snapToGrid,
            gridSize: 40,
            snapToObject,
            smartGuidesEnabled,
            threshold: 12
          });
          rawDx += res.snapDx;
          rawDy += res.snapDy;
          guides = res.guides;
        }
        activeSmartGuides = guides;

        const dxPct = (rawDx / canvas.width) * 100;
        const dyPct = (rawDy / canvas.height) * 100;
        for (const [id, orig] of entries) {
          const r = getElementRefById(id);
          if (!r || r.locked) continue;
          if (r.isVectorPath && orig.points) {
            r.points = JSON.parse(JSON.stringify(orig.points));
            translateVectorPath(r, rawDx, rawDy);
          } else {
            r.xPct = Number(Math.max(2, Math.min(98, orig.xPct + dxPct)).toFixed(2));
            r.yPct = Number(Math.max(2, Math.min(98, orig.yPct + dyPct)).toFixed(2));
          }
        }
        syncRightInspector(); void redrawEditor();
      }
    });

    const endPtr = () => {
      if (interactionMode === 'none') return;
      const mode = interactionMode;
      interactionMode = 'none';
      activeSmartGuides = [];

      if (mode === 'pan') {
        canvas.style.cursor = activeTool === 'pan' || spacePanHeld ? 'grab' : 'default';
        return;
      }
      if (mode === 'freedraw' && draftPath) {
        const simplified = simplifyFreehandPoints(draftPath.points, 18);
        draftPath = null;
        if (simplified.length >= 2) {
          pushUndo();
          const vp = createVectorPathObject(simplified, {
            label: `Coretan Bebas ${(config.customPaths?.length || 0) + 1}`,
            strokeColor: config.accentColor || '#1e3a8a',
            strokeWidth: 4,
            isFreehand: true
          });
          config.customPaths = [...(config.customPaths || []), vp];
          ensureLayerOrder(config);
          setActiveTool('select');
          setSingleSelection(vp.id);
          persistConfig(); syncRightInspector();
        }
        void redrawEditor();
        return;
      }
      if (mode === 'pen-handle') {
        void redrawEditor();
        return;
      }
      if (mode === 'crop-move' || mode === 'crop-resize') {
        void redrawEditor();
        return;
      }
      if (mode === 'marquee' && marqueeRect) {
        const hitIds = findMarqueeHits(marqueeRect, lastHitBoxes, config);
        marqueeRect = null;
        if (hitIds.length > 0) {
          const expanded = expandSelectionWithGroups(config, hitIds);
          selectedIds = new Set(expanded);
          selectedId = expanded[0] || '';
        }
        syncRightInspector(); void redrawEditor();
        return;
      }

      // Commit ONE single history transaction for the entire drag/resize/rotate/vector-node edit!
      historyMgr.commitTransaction(snapshotConfigState());
      if (mode === 'drag' && !didDragMove && pendingNarrowId) {
        setSingleSelection(pendingNarrowId);
      }
      pendingNarrowId = '';
      persistConfig(); syncRightInspector(); void redrawEditor();
    };
    canvas.addEventListener('pointerup', endPtr);
    canvas.addEventListener('pointercancel', endPtr);

    canvas.addEventListener('dblclick', (e) => {
      if (canvasPreviewMode) return;
      if (activeTool === 'pen' && draftPath && draftPath.points.length >= 2) {
        commitDraftPenPath(false);
        return;
      }
      const pt = toCanvasCoords(e);
      if (vectorEditState) {
        const p = getElementRefById(vectorEditState.pathId);
        if (p && Array.isArray(p.points)) {
          for (let i = 0; i < p.points.length; i += 1) {
            if (Math.hypot(pt.x - p.points[i].x, pt.y - p.points[i].y) <= 16) {
              pushUndo();
              convertVectorPointType(p, i);
              persistConfig(); void redrawEditor();
              return;
            }
          }
        }
        return;
      }

      let hit = null;
      for (let i = lastHitBoxes.length - 1; i >= 0; i -= 1) {
        const b = lastHitBoxes[i];
        if (pt.x >= b.x && pt.x <= b.x + b.w && pt.y >= b.y && pt.y <= b.y + b.h) { hit = b; break; }
      }
      if (!hit) return;
      const ref = getElementRefById(hit.id);
      if (ref?.locked) return;

      // Double-click Vector Path -> Enter Vector Edit Mode
      if (ref?.isVectorPath) {
        enterVectorEditMode(ref.id);
        return;
      }
      // Double-click Image -> Enter Crop Mode
      if (ref?.src) {
        enterCropMode(ref.id);
        return;
      }

      // Double-click Text -> Inline Edit
      const cfgKey = CONFIG_KEY_BY_EL_ID[hit.id];
      const isCustom = Boolean(ref?.isCustomText || String(hit.id).startsWith('custom_'));
      if (!cfgKey && !isCustom) return;
      setSingleSelection(hit.id);
      const rect = canvas.getBoundingClientRect();
      const wrapRect = canvas.parentElement.getBoundingClientRect();
      inlineInput.style.left = `${(rect.left - wrapRect.left) + hit.x * (rect.width / canvas.width)}px`;
      inlineInput.style.top = `${(rect.top - wrapRect.top) + hit.y * (rect.height / canvas.height)}px`;
      inlineInput.style.width = `${Math.max(220, hit.w * (rect.width / canvas.width))}px`;
      inlineInput.value = isCustom ? (ref.text || '') : String(config[cfgKey] || '');
      inlineInput.dataset.targetId = hit.id;
      inlineInput.classList.remove('hidden');
      inlineInput.focus(); inlineInput.select();
    });

    const commitInline = () => {
      if (inlineInput.classList.contains('hidden')) return;
      const tid = inlineInput.dataset.targetId || '';
      const val = inlineInput.value;
      inlineInput.classList.add('hidden');
      const ref = getElementRefById(tid);
      const cfgKey = CONFIG_KEY_BY_EL_ID[tid];
      if (ref && (ref.isCustomText || String(tid).startsWith('custom_'))) { pushUndo(); ref.text = val; }
      else if (cfgKey) { pushUndo(); config[cfgKey] = val; }
      persistConfig(); syncRightInspector(); void redrawEditor();
    };
    inlineInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); commitInline(); } if (e.key === 'Escape') inlineInput.classList.add('hidden'); });
    inlineInput.addEventListener('blur', commitInline);

    // =========================================================================
    // FULL KEYBOARD SHORTCUTS (Guarded while typing in inputs/inline editor)
    // =========================================================================
    if (container._cproKeyHandler) document.removeEventListener('keydown', container._cproKeyHandler);
    if (container._cproKeyUpHandler) document.removeEventListener('keyup', container._cproKeyUpHandler);

    const editorKeyHandler = (e) => {
      if (!container.isConnected || activeScreen !== 'editor') return;
      const tag = e.target?.tagName || '';
      if (['INPUT', 'TEXTAREA', 'SELECT'].includes(tag) || e.target?.isContentEditable) return;
      const keyLower = String(e.key || '').toLowerCase();
      const mod = Boolean(e.ctrlKey || e.metaKey);

      if (e.code === 'Space' && !mod) {
        e.preventDefault();
        if (!spacePanHeld) {
          spacePanHeld = true;
          if (canvas) canvas.style.cursor = 'grab';
        }
        return;
      }
      if (mod && keyLower === 'z') { e.preventDefault(); if (e.shiftKey) doRedo(); else doUndo(); return; }
      if (mod && keyLower === 'y') { e.preventDefault(); doRedo(); return; }
      if (mod && keyLower === 'c') { e.preventDefault(); copySelectedObjects(); return; }
      if (mod && keyLower === 'v') { e.preventDefault(); pasteSelectedObjects(); return; }
      if (mod && keyLower === 'x') { e.preventDefault(); cutSelectedObjects(); return; }
      if (mod && keyLower === 'd') { e.preventDefault(); duplicateSelectedObjects(); return; }
      if (mod && keyLower === 'a') { e.preventDefault(); selectAllElementsOnCanvas(); return; }
      if (mod && keyLower === 'g') {
        e.preventDefault();
        if (e.shiftKey) doUngroupSelected(); else doGroupSelected();
        return;
      }
      if (e.key === 'Enter') {
        if (cropState) { e.preventDefault(); exitCropMode(true); return; }
        if (activeTool === 'pen' && draftPath && draftPath.points.length >= 2) {
          e.preventDefault(); commitDraftPenPath(false); return;
        }
      }
      if (e.key === 'Escape') {
        if (ctxMenuEl && !ctxMenuEl.classList.contains('hidden')) { closeContextMenu(); return; }
        if (cropState) { exitCropMode(false); return; }
        if (vectorEditState) { exitVectorEditMode(); return; }
        if (draftPath) { draftPath = null; setActiveTool('select'); return; }
        if (activeTool !== 'select') { setActiveTool('select'); return; }
        if (framePopupOpen) { framePopupOpen = false; vPopEl?.classList.add('hidden'); return; }
        if (getActiveSelectedIds().length > 0) {
          setSingleSelection('');
          syncRightInspector();
          void redrawEditor();
        }
        return;
      }
      if (keyLower === 'v' && !mod) { setActiveTool('select'); return; }

      if (getActiveSelectedIds().length === 0) return;
      if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        if (vectorEditState) {
          host.querySelector('#btn-vec-del')?.click();
        } else {
          deleteAllSelected();
        }
        return;
      }
      const stepPct = e.shiftKey ? 2 : 0.4;
      const stepPx = e.shiftKey ? 24 : 5;
      if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(e.key)) {
        e.preventDefault();
        const sx = e.key === 'ArrowLeft' ? -1 : (e.key === 'ArrowRight' ? 1 : 0);
        const sy = e.key === 'ArrowUp' ? -1 : (e.key === 'ArrowDown' ? 1 : 0);
        mutateSelected(el => {
          if (el.isVectorPath) translateVectorPath(el, sx * stepPx, sy * stepPx);
          else {
            if (sx) el.xPct = Math.max(2, Math.min(98, Number((el.xPct + sx * stepPct).toFixed(2))));
            if (sy) el.yPct = Math.max(2, Math.min(98, Number((el.yPct + sy * stepPct).toFixed(2))));
          }
        });
      }
    };
    const editorKeyUpHandler = (e) => {
      if (e.code === 'Space') {
        spacePanHeld = false;
        if (canvas && interactionMode === 'none') {
          canvas.style.cursor = activeTool === 'pan' ? 'grab' : 'default';
        }
      }
    };
    container._cproKeyHandler = editorKeyHandler;
    container._cproKeyUpHandler = editorKeyUpHandler;
    document.addEventListener('keydown', editorKeyHandler);
    document.addEventListener('keyup', editorKeyUpHandler);

    if (typeof document !== 'undefined' && document.fonts?.ready) {
      void document.fonts.ready.then(() => { void redrawEditor(); });
    }
    renderRulers();
    syncRightInspector();
    void redrawEditor();
  };

  // =========================================================================
  // SCREEN 4: PROYEK SAYA (DRAF TERSIMPAN)
  // =========================================================================
  const renderProjectsScreen = (host) => {
    const projects = loadSavedProjects();
    host.innerHTML = `
      <div class="cpro-gallery-page">
        <div class="cpro-section-head">
          <div><h2>Proyek Sertifikat Saya</h2><p>Draf desain sertifikat yang Anda simpan di perangkat ini.</p></div>
          <button type="button" id="btn-cpro-proj-new" class="btn btn-primary">${uiIcon('plus', 15)} Buat Sertifikat Baru</button>
        </div>
        ${projects.length === 0 ? `<div class="cpro-empty-box">Belum ada proyek sertifikat tersimpan. Buka Editor lalu klik <strong>Simpan Proyek</strong>.</div>` : `
          <div class="cpro-list-cards">
            ${projects.map(p => `
              <div class="cpro-list-row">
                <div>
                  <strong>${escapeHtml(p.name)}</strong>
                  <small>Template: ${escapeHtml(getCertificateTemplateById(p.templateId).name)} · Diperbarui ${new Date(p.updatedAt).toLocaleString('id-ID')}</small>
                </div>
                <div style="display:flex;gap:6px;">
                  <button type="button" class="btn btn-xs btn-primary" data-open-proj="${p.id}">Buka di Editor</button>
                  <button type="button" class="btn btn-xs btn-secondary" data-del-proj="${p.id}">Hapus</button>
                </div>
              </div>
            `).join('')}
          </div>
        `}
      </div>
    `;
    host.querySelector('#btn-cpro-proj-new')?.addEventListener('click', () => { activeScreen = 'gallery'; renderApp(); });
    host.querySelectorAll('[data-open-proj]').forEach(btn => {
      btn.addEventListener('click', () => {
        const hit = projects.find(p => p.id === btn.dataset.openProj);
        if (hit?.config) {
          config = { ...config, ...hit.config };
          persistConfig();
          activeScreen = 'editor';
          renderApp();
        }
      });
    });
    host.querySelectorAll('[data-del-proj]').forEach(btn => {
      btn.addEventListener('click', () => {
        saveProjectsList(projects.filter(p => p.id !== btn.dataset.delProj));
        renderProjectsScreen(host);
      });
    });
  };

  // =========================================================================
  // SCREEN 5: RIWAYAT SERTIFIKAT SAH (DARI SURAT KELUAR SERT)
  // =========================================================================
  const renderHistoryScreen = (host) => {
    const issued = (store.getState().outgoingLetters || []).filter(o => o?.typeCode === 'SERT' || /sertifikat|piagam/i.test(o?.title || ''));
    host.innerHTML = `
      <div class="cpro-gallery-page">
        <div class="cpro-section-head">
          <div><h2>Riwayat Sertifikat SAH</h2><p>Daftar sertifikat yang telah disahkan dengan Barcode QR resmi dan tercatat di Surat Keluar.</p></div>
        </div>
        ${issued.length === 0 ? `<div class="cpro-empty-box">Belum ada sertifikat yang disahkan dengan QR SAH.</div>` : `
          <div class="cpro-list-cards">
            ${issued.map(o => `
              <div class="cpro-list-row">
                <div>
                  <strong>${escapeHtml(o.title || 'Sertifikat')}</strong>
                  <small>No: ${escapeHtml(o.nomorSurat || '-')} · Penerima: ${escapeHtml(o.recipientName || '-')} · ${escapeHtml(o.tanggalSurat || '')}</small>
                </div>
                <span class="badge badge-success">SAH QR</span>
              </div>
            `).join('')}
          </div>
        `}
      </div>
    `;
  };

  renderApp();
}

// Alias kompatibilitas jika dipanggil langsung
export function renderCertificatesView(container, opts = {}) {
  return renderCertificatesPortal(container, opts);
}
