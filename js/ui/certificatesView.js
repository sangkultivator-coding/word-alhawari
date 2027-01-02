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
import { getJSZip } from '../utils/zip.js';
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
} from '../letters/certCanvasEngine.js';
import {
  CERTIFICATE_ASSET_CATEGORIES,
  CERTIFICATE_ASSET_LIBRARY,
  CERTIFICATE_BG_PATTERNS,
  CERTIFICATE_BG_PRESETS,
  CERTIFICATE_BG_PRESET_CATEGORIES,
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
  buildBatchExportFilename,
  buildCertificateBatchItems,
  buildCertificateBatchRecapCsv,
  buildCertificateBatchRecapRows,
  buildCertificateVerificationRecord,
  buildConfigFromTemplate,
  buildParticipantWhatsAppMessage,
  computeAutoFitFontSize,
  computeBackPageSummary,
  createCertificateImageElement,
  createCertificateShapeElement,
  createDefaultBackPageConfig,
  createDefaultCertificateConfig,
  createDefaultCertificateElements,
  findLongestBatchParticipantIndex,
  formatCertificateNomor,
  generateCertificateCopyWithAi,
  getCertificateTemplateById,
  guessCertificateColumnMapping,
  migrateLegacyGroupedElements,
  parseCertProjectPayload,
  parseCertificateSpreadsheet,
  runCertificatePreflightChecks,
  sanitizeCertificateFilename,
  serializeCertProjectPayload
} from '../letters/certificates.js';
import {
  AI_COPILOT_QUICK_PROMPTS,
  applyCertificateAiPlan,
  auditAndFixCertificateLayout,
  buildRankMedalSvgDataUrl,
  runArtDirectorVisualReview,
  runCertificateAiCopilot
} from '../letters/certAiCopilot.js';

const CERT_PREFS_KEY = 'ai_docbuilder_cert_config_v4';
const CERT_PROJECTS_KEY = 'ai_docbuilder_cert_projects_v1';
const CERT_FAVS_KEY = 'ai_docbuilder_cert_favs_v1';
const CERT_CUSTOM_TPLS_KEY = 'ai_docbuilder_cert_custom_templates_v1';
const CERT_CUSTOM_FONTS_KEY = 'ai_docbuilder_cert_custom_fonts_v1';

const loadedCustomFontNames = new Set();
function loadCustomFontsList() {
  try {
    const raw = localStorage.getItem(CERT_CUSTOM_FONTS_KEY);
    const arr = raw ? JSON.parse(raw) : [];
    return Array.isArray(arr) ? arr : [];
  } catch { return []; }
}
function saveCustomFontsList(list) {
  try { localStorage.setItem(CERT_CUSTOM_FONTS_KEY, JSON.stringify((list || []).slice(0, 12))); } catch {}
}
async function registerCustomFontFace(entry) {
  if (!entry?.familyName || !entry?.dataUrl || typeof FontFace === 'undefined') return false;
  if (loadedCustomFontNames.has(entry.familyName)) return true;
  try {
    const ff = new FontFace(entry.familyName, `url(${entry.dataUrl})`);
    const loaded = await ff.load();
    document.fonts.add(loaded);
    loadedCustomFontNames.add(entry.familyName);
    return true;
  } catch {
    return false;
  }
}
function getAllCertificateFonts() {
  const custom = loadCustomFontsList().map(f => ({
    id: f.id,
    label: `${f.label} (Kustom)`,
    family: `"${f.familyName}", serif`,
    isCustom: true
  }));
  return [...custom, ...CERTIFICATE_FONTS];
}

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

  // Filter kustom warna/hue/saturasi/kecerahan non-destruktif untuk elemen & gambar
  const hue = Number(ci.hueRotate) || 0;
  const sat = Number.isFinite(Number(ci.saturate)) ? Number(ci.saturate) : 100;
  const bri = Number.isFinite(Number(ci.brightness)) ? Number(ci.brightness) : 100;
  if ((hue !== 0 || sat !== 100 || bri !== 100) && 'filter' in ctx) {
    ctx.filter = `hue-rotate(${hue}deg) saturate(${sat}%) brightness(${bri}%)`;
  }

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
  } else if (patternId === 'batik-kawung') {
    // Corak Batik Kawung klasik: 4 kelopak oval simetris + titik inti
    ctx.strokeStyle = color;
    ctx.fillStyle = color;
    const step = 104;
    for (let y = step / 2; y < h + step; y += step) {
      for (let x = step / 2; x < w + step; x += step) {
        const cx = ((Math.round(y / step) % 2) * step) / 2 + x - step / 2;
        ctx.save();
        ctx.translate(cx, y);
        ctx.globalAlpha = alpha * 0.55;
        ctx.lineWidth = 1.6;
        for (let k = 0; k < 4; k += 1) {
          ctx.save();
          ctx.rotate((k * Math.PI) / 2 + Math.PI / 4);
          ctx.beginPath();
          ctx.ellipse(0, -24, 15, 25, 0, 0, Math.PI * 2);
          ctx.stroke();
          ctx.globalAlpha = alpha * 0.22;
          ctx.fill();
          ctx.globalAlpha = alpha * 0.65;
          ctx.beginPath();
          ctx.arc(0, -34, 2.6, 0, Math.PI * 2);
          ctx.fill();
          ctx.restore();
        }
        ctx.globalAlpha = alpha * 0.7;
        ctx.beginPath();
        ctx.arc(0, 0, 4.5, 0, Math.PI * 2);
        ctx.fill();
        ctx.restore();
      }
    }
  } else if (patternId === 'batik-parang') {
    // Corak Batik Parang diagonal berirama dengan aksen mlinjon
    ctx.save();
    ctx.translate(w / 2, h / 2);
    ctx.rotate(-Math.PI / 4);
    ctx.strokeStyle = color;
    ctx.fillStyle = color;
    const span = Math.hypot(w, h);
    const bandH = 82;
    for (let y = -span / 2; y <= span / 2; y += bandH) {
      ctx.globalAlpha = alpha * 0.45;
      ctx.lineWidth = 1.5;
      ctx.beginPath();
      ctx.moveTo(-span / 2, y);
      ctx.lineTo(span / 2, y);
      ctx.stroke();
      ctx.globalAlpha = alpha * 0.55;
      ctx.lineWidth = 2.6;
      for (let x = -span / 2; x <= span / 2; x += 68) {
        ctx.beginPath();
        ctx.moveTo(x, y + 18);
        ctx.bezierCurveTo(x + 18, y + 6, x + 36, y + bandH - 12, x + 54, y + bandH - 22);
        ctx.stroke();
        ctx.beginPath();
        ctx.ellipse(x + 28, y + bandH / 2, 7, 3.5, 0.45, 0, Math.PI * 2);
        ctx.fill();
      }
    }
    ctx.restore();
  } else if (patternId === 'batik-mega-mendung') {
    // Awan Mega Mendung berlapis khas Cirebon (halus di area tepi & sudut)
    const drawCloud = (cx, cy, sc, flip = 1) => {
      ctx.save();
      ctx.translate(cx, cy);
      ctx.scale(sc * flip, sc);
      for (const [layer, lw, aMul] of [[1, 3.2, 0.65], [0.74, 2.2, 0.48], [0.48, 1.5, 0.35]]) {
        ctx.save();
        ctx.scale(layer, layer);
        ctx.strokeStyle = color;
        ctx.fillStyle = color;
        ctx.lineWidth = lw;
        ctx.globalAlpha = alpha * aMul * 0.55;
        ctx.beginPath();
        ctx.moveTo(-140, 26);
        ctx.bezierCurveTo(-150, -18, -95, -42, -55, -18);
        ctx.bezierCurveTo(-30, -68, 42, -70, 62, -22);
        ctx.bezierCurveTo(106, -40, 152, -8, 138, 26);
        ctx.quadraticCurveTo(0, 42, -140, 26);
        ctx.closePath();
        ctx.fill();
        ctx.globalAlpha = alpha * aMul;
        ctx.stroke();
        ctx.restore();
      }
      ctx.restore();
    };
    drawCloud(210, 150, 1.25, 1);
    drawCloud(w - 220, 145, 1.15, -1);
    drawCloud(240, h - 140, 1.2, 1);
    drawCloud(w - 220, h - 150, 1.3, -1);
    drawCloud(w / 2, 115, 0.9, 1);
    drawCloud(w / 2, h - 115, 0.9, -1);
  } else if (patternId === 'batik-truntum') {
    // Taburan bunga bintang Batik Truntum (melati 8 kelopak)
    ctx.fillStyle = color;
    ctx.strokeStyle = color;
    const step = 96;
    for (let y = 48; y < h; y += step) {
      for (let x = 48; x < w; x += step) {
        const cx = x + (Math.round(y / step) % 2 ? step / 2 : 0);
        if (cx > w) continue;
        ctx.save();
        ctx.translate(cx, y);
        ctx.globalAlpha = alpha * 0.55;
        for (let k = 0; k < 8; k += 1) {
          ctx.save();
          ctx.rotate((k * Math.PI) / 4);
          ctx.beginPath();
          ctx.ellipse(0, -13, 3.2, 8.5, 0, 0, Math.PI * 2);
          ctx.fill();
          ctx.restore();
        }
        ctx.globalAlpha = alpha * 0.8;
        ctx.beginPath();
        ctx.arc(0, 0, 3.2, 0, Math.PI * 2);
        ctx.fill();
        ctx.restore();
      }
    }
  } else if (patternId === 'botanical-leaves') {
    // Ranting daun eucalyptus & zaitun lembut di tepi kiri/kanan & sudut
    const drawSprig = (cx, cy, rot, sc) => {
      ctx.save();
      ctx.translate(cx, cy);
      ctx.rotate(rot);
      ctx.scale(sc, sc);
      ctx.strokeStyle = color;
      ctx.fillStyle = color;
      ctx.globalAlpha = alpha * 0.72;
      ctx.lineWidth = 2.6;
      ctx.beginPath();
      ctx.moveTo(0, 120);
      ctx.quadraticCurveTo(22, 0, 0, -130);
      ctx.stroke();
      for (let i = -3; i <= 3; i += 1) {
        const ly = i * 32;
        const side = i % 2 === 0 ? 1 : -1;
        ctx.save();
        ctx.translate(6 - Math.abs(i), ly);
        ctx.rotate(side * 0.72);
        ctx.globalAlpha = alpha * 0.48;
        ctx.beginPath();
        ctx.ellipse(side * 24, 0, 26, 12, 0, 0, Math.PI * 2);
        ctx.fill();
        ctx.globalAlpha = alpha * 0.72;
        ctx.lineWidth = 1.4;
        ctx.stroke();
        ctx.restore();
      }
      ctx.restore();
    };
    drawSprig(130, 280, 0.45, 1.35);
    drawSprig(w - 130, 280, -0.45, 1.35);
    drawSprig(145, h - 250, 2.55, 1.25);
    drawSprig(w - 145, h - 250, -2.55, 1.25);
    drawSprig(w / 2 - 420, 120, 1.15, 0.9);
    drawSprig(w / 2 + 420, 120, -1.15, 0.9);
  } else if (patternId === 'sakura-floral') {
    // Cluster bunga sakura 5 kelopak + kelopak beterbangan halus
    const drawBlossom = (cx, cy, r) => {
      ctx.save();
      ctx.translate(cx, cy);
      for (let k = 0; k < 5; k += 1) {
        ctx.save();
        ctx.rotate((k * Math.PI * 2) / 5);
        ctx.fillStyle = color;
        ctx.globalAlpha = alpha * 0.42;
        ctx.beginPath();
        ctx.moveTo(0, 0);
        ctx.bezierCurveTo(-r * 0.45, -r * 0.45, -r * 0.4, -r * 1.1, 0, -r);
        ctx.bezierCurveTo(r * 0.4, -r * 1.1, r * 0.45, -r * 0.45, 0, 0);
        ctx.fill();
        ctx.restore();
      }
      ctx.fillStyle = color;
      ctx.globalAlpha = alpha * 0.85;
      ctx.beginPath();
      ctx.arc(0, 0, r * 0.16, 0, Math.PI * 2);
      ctx.fill();
      ctx.restore();
    };
    const spots = [
      [140, 160, 42], [230, 110, 26], [110, 270, 28],
      [w - 140, 160, 44], [w - 240, 115, 25], [w - 110, 280, 27],
      [145, h - 165, 42], [245, h - 110, 24], [115, h - 275, 26],
      [w - 145, h - 160, 40], [w - 255, h - 115, 28], [w - 115, h - 270, 22],
      [420, 220, 16], [w - 430, 230, 15], [460, h - 210, 14], [w - 470, h - 220, 16]
    ];
    for (const [bx, by, br] of spots) drawBlossom(bx, by, br);
  } else if (patternId === 'tropical-fern') {
    // Pelepah pakis & daun tropis melengkung di sudut
    const drawFern = (ox, oy, angle, len) => {
      ctx.save();
      ctx.translate(ox, oy);
      ctx.rotate(angle);
      ctx.strokeStyle = color;
      ctx.fillStyle = color;
      ctx.globalAlpha = alpha * 0.72;
      ctx.lineWidth = 3;
      ctx.beginPath();
      ctx.moveTo(0, 0);
      ctx.quadraticCurveTo(len * 0.5, -len * 0.14, len, 0);
      ctx.stroke();
      const pairs = 11;
      for (let i = 1; i <= pairs; i += 1) {
        const t = i / (pairs + 1);
        const px = len * t;
        const py = -Math.sin(t * Math.PI) * (len * 0.08);
        const lSize = (1 - Math.abs(t - 0.38) * 1.1) * (len * 0.2);
        if (lSize < 8) continue;
        for (const side of [-1, 1]) {
          ctx.save();
          ctx.translate(px, py);
          ctx.rotate(side * (0.9 - t * 0.25));
          ctx.globalAlpha = alpha * 0.44;
          ctx.beginPath();
          ctx.ellipse(lSize * 0.55, 0, lSize * 0.65, lSize * 0.22, 0, 0, Math.PI * 2);
          ctx.fill();
          ctx.restore();
        }
      }
      ctx.restore();
    };
    drawFern(20, 40, 0.55, 430);
    drawFern(20, 140, 0.92, 340);
    drawFern(w - 20, 40, Math.PI - 0.55, 420);
    drawFern(20, h - 40, -0.55, 400);
    drawFern(w - 20, h - 40, Math.PI + 0.55, 430);
    drawFern(w - 20, h - 140, Math.PI + 0.92, 330);
  } else if (patternId === 'watercolor-wash') {
    // Gumpalan sapuan cat air lembut transparan di sudut & tepi
    const blobs = [
      [190, 170, 340, 210],
      [w - 210, 180, 360, 220],
      [210, h - 170, 340, 210],
      [w - 190, h - 160, 380, 240],
      [w * 0.5, 90, 310, 120],
      [w * 0.5, h - 90, 310, 120]
    ];
    for (const [bx, by, rx, ry] of blobs) {
      ctx.save();
      ctx.translate(bx, by);
      const rg = ctx.createRadialGradient(0, 0, 10, 0, 0, Math.max(rx, ry));
      rg.addColorStop(0, color);
      rg.addColorStop(0.58, color);
      rg.addColorStop(1, 'rgba(255,255,255,0)');
      ctx.globalAlpha = alpha * 0.42;
      ctx.fillStyle = rg;
      ctx.scale(rx / Math.max(rx, ry), ry / Math.max(rx, ry));
      ctx.beginPath();
      ctx.arc(0, 0, Math.max(rx, ry), 0, Math.PI * 2);
      ctx.fill();
      ctx.restore();
    }
  } else if (patternId === 'stained-mosaic') {
    // Kisi mozaik kaca patri geometris berlian & segitiga
    ctx.strokeStyle = color;
    ctx.fillStyle = color;
    const step = 96;
    for (let y = 0; y < h + step; y += step) {
      for (let x = 0; x < w + step; x += step) {
        const isEdge = x < 240 || x > w - 240 || y < 180 || y > h - 180;
        ctx.save();
        ctx.translate(x, y);
        ctx.globalAlpha = alpha * (isEdge ? 0.58 : 0.16);
        ctx.beginPath();
        ctx.moveTo(0, -step / 2); ctx.lineTo(step / 2, 0); ctx.lineTo(0, step / 2); ctx.lineTo(-step / 2, 0);
        ctx.closePath();
        if (((x + y) / step) % 2 === 0) ctx.fill();
        ctx.globalAlpha = alpha * (isEdge ? 0.8 : 0.25);
        ctx.lineWidth = 1.4;
        ctx.stroke();
        ctx.restore();
      }
    }
  } else if (patternId === 'constellation') {
    // Rasi bintang malam & titik bintang berkilau
    const stars = [
      [140, 180], [260, 120], [340, 240], [210, 320],
      [w - 150, 170], [w - 290, 130], [w - 360, 260], [w - 200, 330],
      [160, h - 180], [290, h - 130], [380, h - 250], [210, h - 320],
      [w - 160, h - 170], [w - 280, h - 120], [w - 370, h - 250], [w - 220, h - 330],
      [w * 0.5 - 240, 140], [w * 0.5, 95], [w * 0.5 + 240, 145],
      [w * 0.5 - 210, h - 135], [w * 0.5 + 210, h - 135]
    ];
    ctx.strokeStyle = color;
    ctx.fillStyle = color;
    ctx.lineWidth = 1.2;
    ctx.globalAlpha = alpha * 0.55;
    for (let g = 0; g < 16; g += 4) {
      ctx.beginPath();
      ctx.moveTo(stars[g][0], stars[g][1]);
      ctx.lineTo(stars[g + 1][0], stars[g + 1][1]);
      ctx.lineTo(stars[g + 2][0], stars[g + 2][1]);
      ctx.lineTo(stars[g + 3][0], stars[g + 3][1]);
      ctx.closePath();
      ctx.stroke();
    }
    for (const [sx, sy] of stars) {
      ctx.globalAlpha = alpha * 0.9;
      ctx.beginPath();
      ctx.arc(sx, sy, 3.6, 0, Math.PI * 2);
      ctx.fill();
      ctx.globalAlpha = alpha * 0.3;
      ctx.beginPath();
      ctx.arc(sx, sy, 10, 0, Math.PI * 2);
      ctx.fill();
    }
  } else if (patternId === 'origami-facets') {
    // Segitiga lipatan origami modern di tepi kanvas
    ctx.fillStyle = color;
    ctx.strokeStyle = color;
    const tris = [
      [[0, 0], [340, 0], [160, 210], 0.55],
      [[0, 0], [160, 210], [0, 320], 0.35],
      [[w, 0], [w - 360, 0], [w - 180, 200], 0.55],
      [[w, 0], [w - 180, 200], [w, 300], 0.32],
      [[0, h], [320, h], [150, h - 190], 0.52],
      [[0, h], [150, h - 190], [0, h - 310], 0.3],
      [[w, h], [w - 340, h], [w - 170, h - 210], 0.55],
      [[w, h], [w - 170, h - 210], [w, h - 320], 0.34]
    ];
    for (const [p1, p2, p3, mul] of tris) {
      ctx.globalAlpha = alpha * mul;
      ctx.beginPath();
      ctx.moveTo(p1[0], p1[1]); ctx.lineTo(p2[0], p2[1]); ctx.lineTo(p3[0], p3[1]);
      ctx.closePath();
      ctx.fill();
      ctx.globalAlpha = alpha * 0.85;
      ctx.lineWidth = 1.2;
      ctx.stroke();
    }
  } else if (patternId === 'arabesque-wave') {
    // Kisi lengkung arabesque / ubin Maroko yang elegan
    ctx.strokeStyle = color;
    ctx.lineWidth = 1.3;
    ctx.globalAlpha = alpha * 0.55;
    const r = 46;
    const dx = r * 1.9;
    const dy = r * 1.1;
    for (let row = 0; row * dy < h + r; row += 1) {
      for (let col = 0; col * dx < w + r; col += 1) {
        const cx = col * dx + (row % 2 === 1 ? dx / 2 : 0);
        const cy = row * dy;
        ctx.beginPath();
        ctx.arc(cx, cy, r, Math.PI * 0.15, Math.PI * 0.85);
        ctx.stroke();
        ctx.beginPath();
        ctx.arc(cx, cy + 8, r * 0.68, Math.PI * 0.2, Math.PI * 0.8);
        ctx.stroke();
      }
    }
  } else if (patternId === 'tenun-songket') {
    // Motif tenun songket Nusantara belah ketupat bertumpuk halus
    ctx.strokeStyle = color;
    ctx.lineWidth = 1.15;
    ctx.globalAlpha = alpha * 0.52;
    const step = 68;
    for (let y = 0; y < h + step; y += step) {
      for (let x = 0; x < w + step; x += step) {
        const cx = x + (Math.round(y / step) % 2 === 1 ? step / 2 : 0);
        ctx.beginPath();
        ctx.moveTo(cx, y - 20); ctx.lineTo(cx + 20, y);
        ctx.lineTo(cx, y + 20); ctx.lineTo(cx - 20, y); ctx.closePath();
        ctx.stroke();
        ctx.beginPath();
        ctx.moveTo(cx, y - 8); ctx.lineTo(cx + 8, y);
        ctx.lineTo(cx, y + 8); ctx.lineTo(cx - 8, y); ctx.closePath();
        ctx.stroke();
      }
    }
  } else if (patternId === 'warm-linen-weave') {
    // Anyaman kain linen hangat horizontal & vertikal super halus
    ctx.strokeStyle = color;
    ctx.lineWidth = 0.85;
    ctx.globalAlpha = alpha * 0.34;
    for (let x = 0; x < w; x += 22) {
      ctx.beginPath(); ctx.moveTo(x, 0); ctx.lineTo(x, h); ctx.stroke();
    }
    for (let y = 0; y < h; y += 22) {
      ctx.beginPath(); ctx.moveTo(0, y); ctx.lineTo(w, y); ctx.stroke();
    }
  } else if (patternId === 'celestial-arcs') {
    // Busur orbit cakrawala tipis konsentris di latar belakang
    ctx.strokeStyle = color;
    ctx.lineWidth = 1.2;
    ctx.globalAlpha = alpha * 0.42;
    for (let r = 240; r <= Math.max(w, h) * 0.85; r += 115) {
      ctx.beginPath(); ctx.arc(w / 2, h / 2, r, 0, Math.PI * 2); ctx.stroke();
    }
  } else if (patternId === 'art-nouveau-fan') {
    // Pola kipas Art Nouveau elegan berlapis
    ctx.strokeStyle = color;
    ctx.lineWidth = 1.1;
    ctx.globalAlpha = alpha * 0.46;
    const rad = 52;
    for (let row = 0; row * rad < h + rad; row += 1) {
      for (let col = 0; col * rad * 2 < w + rad * 2; col += 1) {
        const cx = col * rad * 2 + (row % 2 === 1 ? rad : 0);
        const cy = row * rad;
        for (const scale of [1, 0.72, 0.44]) {
          ctx.beginPath();
          ctx.arc(cx, cy, rad * scale, Math.PI, 0);
          ctx.stroke();
        }
      }
    }
  } else if (patternId === 'batik-sekar-jagad') {
    // Motif batik Sekar Jagad — pulau bunga organik berangkai
    ctx.strokeStyle = color;
    ctx.lineWidth = 1.2;
    ctx.globalAlpha = alpha * 0.48;
    const step = 92;
    for (let y = 0; y < h + step; y += step) {
      for (let x = 0; x < w + step; x += step) {
        const cx = x + (Math.round(y / step) % 2 === 1 ? step / 2 : 0);
        ctx.beginPath(); ctx.ellipse(cx, y, 32, 22, 0.4, 0, Math.PI * 2); ctx.stroke();
        for (let k = 0; k < 6; k += 1) {
          const a = (k * Math.PI) / 3;
          ctx.beginPath(); ctx.arc(cx + Math.cos(a) * 12, y + Math.sin(a) * 8, 4, 0, Math.PI * 2); ctx.stroke();
        }
      }
    }
  } else if (patternId === 'soft-marble') {
    // Urat marmer lembut diagonal organik
    ctx.strokeStyle = color;
    ctx.globalAlpha = alpha * 0.38;
    for (let i = 0; i < 9; i += 1) {
      const sy = (i / 8) * h;
      ctx.lineWidth = i % 3 === 0 ? 2.2 : 1.1;
      ctx.beginPath();
      ctx.moveTo(-20, sy);
      ctx.bezierCurveTo(w * 0.28, sy - 65 + (i % 3) * 40, w * 0.65, sy + 75 - (i % 2) * 55, w + 20, sy - 30);
      ctx.stroke();
    }
  } else if (patternId === 'silk-waves') {
    // Garis sutra gelombang halus bertumpuk
    ctx.strokeStyle = color;
    ctx.lineWidth = 1.1;
    ctx.globalAlpha = alpha * 0.42;
    for (let i = 0; i < 16; i += 1) {
      const baseY = 60 + i * (h / 15);
      ctx.beginPath();
      for (let x = 0; x <= w; x += 28) {
        const y = baseY + Math.sin(x * 0.008 + i * 0.55) * 26;
        if (x === 0) ctx.moveTo(x, y); else ctx.lineTo(x, y);
      }
      ctx.stroke();
    }
  } else if (patternId === 'honeycomb-hex') {
    // Kisi heksagon sarang lebah modern
    ctx.strokeStyle = color;
    ctx.lineWidth = 1.05;
    ctx.globalAlpha = alpha * 0.44;
    const r = 34;
    const dx = r * 1.5;
    const dy = r * Math.sqrt(3);
    for (let col = 0; col * dx < w + r; col += 1) {
      for (let row = 0; row * dy < h + r; row += 1) {
        const cx = col * dx;
        const cy = row * dy + (col % 2 === 1 ? dy / 2 : 0);
        ctx.beginPath();
        for (let k = 0; k < 6; k += 1) {
          const a = (k * Math.PI) / 3;
          const px = cx + Math.cos(a) * r;
          const py = cy + Math.sin(a) * r;
          if (k === 0) ctx.moveTo(px, py); else ctx.lineTo(px, py);
        }
        ctx.closePath(); ctx.stroke();
      }
    }
  } else if (patternId === 'islamic-octagram') {
    // Kisi bintang 8 sudut Islami (Rub el Hizb)
    ctx.strokeStyle = color;
    ctx.lineWidth = 1.15;
    ctx.globalAlpha = alpha * 0.46;
    const step = 96;
    for (let y = 0; y < h + step; y += step) {
      for (let x = 0; x < w + step; x += step) {
        ctx.save();
        ctx.translate(x, y);
        ctx.strokeRect(-22, -22, 44, 44);
        ctx.rotate(Math.PI / 4);
        ctx.strokeRect(-22, -22, 44, 44);
        ctx.restore();
      }
    }
  } else if (patternId === 'lotus-bloom') {
    // Kelopak teratai simetris berulang halus
    ctx.strokeStyle = color;
    ctx.lineWidth = 1.1;
    ctx.globalAlpha = alpha * 0.44;
    const step = 110;
    for (let y = 0; y < h + step; y += step) {
      for (let x = 0; x < w + step; x += step) {
        const cx = x + (Math.round(y / step) % 2 === 1 ? step / 2 : 0);
        for (let k = 0; k < 6; k += 1) {
          ctx.save();
          ctx.translate(cx, y);
          ctx.rotate((k * Math.PI) / 3);
          ctx.beginPath(); ctx.ellipse(0, -16, 7, 16, 0, 0, Math.PI * 2); ctx.stroke();
          ctx.restore();
        }
      }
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
  } else if (mode === 'aurora') {
    ctx.fillStyle = c1;
    ctx.fillRect(0, 0, w, h);
    const r1 = ctx.createRadialGradient(w * 0.18, h * 0.2, 20, w * 0.18, h * 0.2, Math.max(w, h) * 0.65);
    r1.addColorStop(0, c2); r1.addColorStop(1, 'rgba(255,255,255,0)');
    ctx.fillStyle = r1;
    ctx.fillRect(0, 0, w, h);
    const r2 = ctx.createRadialGradient(w * 0.84, h * 0.8, 20, w * 0.84, h * 0.8, Math.max(w, h) * 0.65);
    r2.addColorStop(0, c3); r2.addColorStop(1, 'rgba(255,255,255,0)');
    ctx.fillStyle = r2;
    ctx.fillRect(0, 0, w, h);
    ctx.restore();
    return;
  } else if (mode === 'duotone') {
    const g = ctx.createLinearGradient(0, 0, w, h);
    g.addColorStop(0, c1);
    g.addColorStop(0.49, c2);
    g.addColorStop(0.51, c3);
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
  if (finish === 'amber-honey') return mk([[0, '#713f12'], [0.25, '#f59e0b'], [0.5, '#fef3c7'], [0.75, '#d97706'], [1, '#92400e']]);
  if (finish === 'warm-terracotta') return mk([[0, '#7c2d12'], [0.28, '#c26d3a'], [0.52, '#fed7aa'], [0.78, '#9a3412'], [1, '#5c210b']]);
  if (finish === 'sogan-bronze') return mk([[0, '#3b1c08'], [0.25, '#854d0e'], [0.5, '#f5e1b8'], [0.75, '#6b3410'], [1, '#2b1305']]);
  if (finish === 'midnight-sapphire') return mk([[0, '#09152b'], [0.26, '#1e3a5f'], [0.5, '#93c5fd'], [0.76, '#172554'], [1, '#0f172a']]);
  if (finish === 'satin-champagne') return mk([[0, '#926c31'], [0.26, '#e7cf9b'], [0.5, '#fffdf5'], [0.76, '#c89b4b'], [1, '#7a5620']]);
  if (finish === 'velvet-plum') return mk([[0, '#3b0764'], [0.28, '#7e22ce'], [0.52, '#e9d5ff'], [0.76, '#581c87'], [1, '#2e1065']]);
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
  } else if (tex === 'songket-weave') {
    ctx.save();
    ctx.strokeStyle = 'rgba(254, 240, 138, 0.72)';
    ctx.lineWidth = 1.5;
    const step = Math.max(14, lw * 0.9);
    for (let x = rx; x < rx + rw - step; x += step) {
      for (const y0 of [ry, ry + rh]) {
        ctx.beginPath(); ctx.moveTo(x, y0 - lw * 0.3); ctx.lineTo(x + step / 2, y0 + lw * 0.3); ctx.lineTo(x + step, y0 - lw * 0.3); ctx.stroke();
      }
    }
    ctx.restore();
  } else if (tex === 'pearl-border') {
    ctx.save();
    ctx.fillStyle = '#fffbeb';
    const r = Math.max(2.6, Math.min(4.8, lw * 0.2));
    for (let x = rx + 18; x <= rx + rw - 18; x += 20) {
      ctx.beginPath(); ctx.arc(x, ry, r, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(x, ry + rh, r, 0, Math.PI * 2); ctx.fill();
    }
    for (let y = ry + 18; y <= ry + rh - 18; y += 20) {
      ctx.beginPath(); ctx.arc(rx, y, r, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(rx + rw, y, r, 0, Math.PI * 2); ctx.fill();
    }
    ctx.restore();
  } else if (tex === 'double-fillet') {
    ctx.save();
    ctx.strokeStyle = 'rgba(255,255,255,0.72)';
    ctx.lineWidth = 1.3;
    const off = Math.max(3, lw * 0.28);
    traceRect(rx - off, ry - off, rw + off * 2, rh + off * 2, Math.max(0, radius)); ctx.stroke();
    traceRect(rx + off, ry + off, rw - off * 2, rh - off * 2, Math.max(0, radius)); ctx.stroke();
    ctx.restore();
  } else if (tex === 'batik-engrave') {
    ctx.save();
    ctx.strokeStyle = 'rgba(254, 243, 199, 0.62)';
    ctx.lineWidth = 1.3;
    for (let x = rx + 24; x < rx + rw - 24; x += 30) {
      for (const y0 of [ry, ry + rh]) {
        ctx.beginPath(); ctx.ellipse(x, y0, 9, 4, 0, 0, Math.PI * 2); ctx.stroke();
      }
    }
    ctx.restore();
  } else if (tex === 'linen-hatch') {
    ctx.save();
    ctx.strokeStyle = 'rgba(255,255,255,0.42)';
    ctx.lineWidth = 1;
    ctx.setLineDash([4, 4]);
    traceRect(rx - 2, ry - 2, rw + 4, rh + 4, radius); ctx.stroke();
    ctx.setLineDash([2, 6]);
    traceRect(rx + 2, ry + 2, rw - 4, rh - 4, radius); ctx.stroke();
    ctx.restore();
  } else if (tex === 'aurora-sheen') {
    ctx.save();
    const ag = ctx.createLinearGradient(rx, ry, rx + rw, ry + rh);
    ag.addColorStop(0, 'rgba(254, 240, 138, 0.55)');
    ag.addColorStop(0.5, 'rgba(255, 255, 255, 0.72)');
    ag.addColorStop(1, 'rgba(251, 113, 133, 0.45)');
    ctx.strokeStyle = ag;
    ctx.lineWidth = Math.max(2, lw * 0.35);
    traceRect(rx, ry, rw, rh, radius); ctx.stroke();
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
  } else if (style === 'batik-border') {
    // Bingkai pita batik Nusantara lebar berisi medali kawung + lis emas ganda
    const bW = Math.max(28, lw * 1.15);
    ctx.fillStyle = framePaint;
    ctx.beginPath();
    ctx.rect(inset - bW / 2, inset - bW / 2, w - (inset - bW / 2) * 2, h - (inset - bW / 2) * 2);
    ctx.rect(w - inset - bW / 2, inset + bW / 2, -(w - (inset + bW / 2) * 2), h - (inset + bW / 2) * 2);
    ctx.fill('evenodd');
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = '#fef08a';
    ctx.lineWidth = 2.4;
    ctx.strokeRect(inset - bW / 2, inset - bW / 2, w - (inset - bW / 2) * 2, h - (inset - bW / 2) * 2);
    ctx.strokeRect(inset + bW / 2, inset + bW / 2, w - (inset + bW / 2) * 2, h - (inset + bW / 2) * 2);
    // Deretan motif kawung emas di sepanjang pita bingkai
    const drawMiniKawung = (kx, ky, kr) => {
      ctx.save();
      ctx.translate(kx, ky);
      ctx.strokeStyle = '#fef9c3';
      ctx.fillStyle = 'rgba(254, 240, 138, 0.35)';
      ctx.lineWidth = 1.4;
      for (let k = 0; k < 4; k += 1) {
        ctx.save();
        ctx.rotate((k * Math.PI) / 2 + Math.PI / 4);
        ctx.beginPath(); ctx.ellipse(0, -kr * 0.62, kr * 0.35, kr * 0.56, 0, 0, Math.PI * 2);
        ctx.fill(); ctx.stroke();
        ctx.restore();
      }
      ctx.fillStyle = '#fffbeb';
      ctx.beginPath(); ctx.arc(0, 0, kr * 0.22, 0, Math.PI * 2); ctx.fill();
      ctx.restore();
    };
    const step = Math.max(40, bW * 1.65);
    const kr = bW * 0.34;
    for (let x = inset + step * 0.7; x < w - inset - step * 0.4; x += step) {
      drawMiniKawung(x, inset, kr);
      drawMiniKawung(x, h - inset, kr);
    }
    for (let y = inset + step * 0.7; y < h - inset - step * 0.4; y += step) {
      drawMiniKawung(inset, y, kr);
      drawMiniKawung(w - inset, y, kr);
    }
    // Roset sudut batik
    for (const [cx, cy] of [[inset, inset], [w - inset, inset], [inset, h - inset], [w - inset, h - inset]]) {
      ctx.fillStyle = secondary;
      ctx.beginPath(); ctx.arc(cx, cy, bW * 0.58, 0, Math.PI * 2); ctx.fill();
      drawMiniKawung(cx, cy, kr * 1.15);
    }
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
    ctx.strokeRect(inset + bW / 2 + 12, inset + bW / 2 + 12, w - (inset + bW / 2 + 12) * 2, h - (inset + bW / 2 + 12) * 2);
  } else if (style === 'mega-mendung-frame') {
    // Bingkai awan Mega Mendung berlapis di sudut & garis ganda halus
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(6, lw * 0.5);
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.2;
    ctx.strokeRect(inset + 14, inset + 14, w - (inset + 14) * 2, h - (inset + 14) * 2);
    const drawCornerCloud = (cx, cy, sx, sy) => {
      ctx.save();
      ctx.translate(cx, cy);
      ctx.scale(sx, sy);
      for (const [col, sc] of [[accent, 1], [secondary, 0.76], [config.frameColor3 || '#dbeafe', 0.52]]) {
        ctx.save();
        ctx.scale(sc, sc);
        ctx.fillStyle = col;
        ctx.beginPath();
        ctx.moveTo(0, 0); ctx.lineTo(250, 0);
        ctx.bezierCurveTo(240, 56, 178, 72, 134, 48);
        ctx.bezierCurveTo(106, 108, 42, 118, 28, 168);
        ctx.lineTo(0, 185); ctx.closePath();
        ctx.fill();
        ctx.restore();
      }
      ctx.restore();
    };
    drawCornerCloud(0, 0, 1, 1);
    drawCornerCloud(w, 0, -1, 1);
    drawCornerCloud(0, h, 1, -1);
    drawCornerCloud(w, h, -1, -1);
  } else if (style === 'botanical-vine') {
    // Bingkai sulur daun eucalyptus / zaitun lembut mengitari sertifikat
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = accent; ctx.lineWidth = 2.4;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.2;
    ctx.strokeRect(inset + 12, inset + 12, w - (inset + 12) * 2, h - (inset + 12) * 2);
    const drawVineLeaf = (lx, ly, rot, size) => {
      ctx.save();
      ctx.translate(lx, ly);
      ctx.rotate(rot);
      ctx.fillStyle = secondary;
      ctx.globalAlpha = 0.85;
      ctx.beginPath(); ctx.ellipse(size * 0.6, 0, size * 0.7, size * 0.28, 0, 0, Math.PI * 2); ctx.fill();
      ctx.strokeStyle = accent; ctx.lineWidth = 1; ctx.globalAlpha = 0.9;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(size * 1.15, 0); ctx.stroke();
      ctx.restore();
    };
    const step = 92;
    for (let x = inset + 70; x < w - inset - 50; x += step) {
      drawVineLeaf(x, inset, -0.55, 22);
      drawVineLeaf(x, inset, 0.55, 19);
      drawVineLeaf(x, h - inset, Math.PI - 0.55, 22);
      drawVineLeaf(x, h - inset, Math.PI + 0.55, 19);
    }
    for (let y = inset + 70; y < h - inset - 50; y += step) {
      drawVineLeaf(inset, y, Math.PI / 2 - 0.55, 22);
      drawVineLeaf(inset, y, Math.PI / 2 + 0.55, 19);
      drawVineLeaf(w - inset, y, -Math.PI / 2 - 0.55, 22);
      drawVineLeaf(w - inset, y, -Math.PI / 2 + 0.55, 19);
    }
    for (const [cx, cy, a0] of [[inset, inset, 0.78], [w - inset, inset, 2.35], [inset, h - inset, -0.78], [w - inset, h - inset, -2.35]]) {
      drawVineLeaf(cx, cy, a0, 32);
      drawVineLeaf(cx, cy, a0 - 0.55, 24);
      drawVineLeaf(cx, cy, a0 + 0.55, 24);
      ctx.fillStyle = config.frameColor3 || '#fef08a';
      ctx.strokeStyle = accent; ctx.lineWidth = 1.6;
      ctx.beginPath(); ctx.arc(cx, cy, 8, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
    }
  } else if (style === 'floral-corner') {
    // Bingkai halus + buket bunga 5-kelopak & daun di empat sudut
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(3, lw * 0.36);
    traceRect(inset, inset, w - inset * 2, h - inset * 2, rad); ctx.stroke();
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.5;
    traceRect(inset + 12, inset + 12, w - (inset + 12) * 2, h - (inset + 12) * 2, Math.max(0, rad - 4)); ctx.stroke();
    const drawFlower = (fx, fy, fr, petalCol) => {
      ctx.save();
      ctx.translate(fx, fy);
      for (let k = 0; k < 5; k += 1) {
        ctx.save();
        ctx.rotate((k * Math.PI * 2) / 5);
        ctx.fillStyle = petalCol;
        ctx.beginPath();
        ctx.moveTo(0, 0);
        ctx.bezierCurveTo(-fr * 0.45, -fr * 0.45, -fr * 0.4, -fr * 1.15, 0, -fr);
        ctx.bezierCurveTo(fr * 0.4, -fr * 1.15, fr * 0.45, -fr * 0.45, 0, 0);
        ctx.fill();
        ctx.restore();
      }
      ctx.fillStyle = '#fef08a';
      ctx.strokeStyle = accent; ctx.lineWidth = 1.2;
      ctx.beginPath(); ctx.arc(0, 0, fr * 0.24, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
      ctx.restore();
    };
    const drawBouquet = (bx, by, rot) => {
      ctx.save();
      ctx.translate(bx, by);
      ctx.rotate(rot);
      // Daun penyangga
      ctx.fillStyle = '#4d7c0f';
      for (const [lx, ly, lr] of [[52, 18, 0.2], [18, 52, 1.3], [72, 48, 0.75]]) {
        ctx.save();
        ctx.translate(lx, ly); ctx.rotate(lr);
        ctx.beginPath(); ctx.ellipse(18, 0, 30, 11, 0, 0, Math.PI * 2); ctx.fill();
        ctx.restore();
      }
      drawFlower(28, 28, 36, secondary);
      drawFlower(78, 18, 24, config.frameColor3 || '#fce7f3');
      drawFlower(20, 82, 24, config.frameColor3 || '#fce7f3');
      drawFlower(64, 62, 18, accent);
      ctx.restore();
    };
    drawBouquet(inset - 6, inset - 6, 0);
    drawBouquet(w - inset + 6, inset - 6, Math.PI / 2);
    drawBouquet(w - inset + 6, h - inset + 6, Math.PI);
    drawBouquet(inset - 6, h - inset + 6, -Math.PI / 2);
  } else if (style === 'tropical-canopy') {
    // Bingkai tipis + pelepah daun tropis rindang di diagonal sudut
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(4, lw * 0.4);
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    const drawLeafCluster = (ox, oy, baseAng) => {
      ctx.save();
      ctx.translate(ox, oy);
      ctx.rotate(baseAng);
      for (const [ang, len, col] of [[-0.25, 250, accent], [0.18, 290, '#16a34a'], [0.62, 230, accent], [0.95, 195, secondary]]) {
        ctx.save();
        ctx.rotate(ang);
        ctx.fillStyle = col;
        ctx.globalAlpha = 0.82;
        ctx.beginPath();
        ctx.moveTo(0, 0);
        ctx.bezierCurveTo(len * 0.25, -len * 0.22, len * 0.72, -len * 0.18, len, 0);
        ctx.bezierCurveTo(len * 0.72, len * 0.18, len * 0.25, len * 0.22, 0, 0);
        ctx.fill();
        ctx.strokeStyle = 'rgba(255,255,255,0.45)';
        ctx.lineWidth = 2;
        ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(len * 0.9, 0); ctx.stroke();
        ctx.restore();
      }
      ctx.restore();
    };
    drawLeafCluster(-10, -10, 0.25);
    drawLeafCluster(w + 10, h + 10, Math.PI + 0.25);
    drawLeafCluster(w + 10, -10, Math.PI - 0.55);
    drawLeafCluster(-10, h + 10, -0.55);
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    ctx.strokeRect(inset + 14, inset + 14, w - (inset + 14) * 2, h - (inset + 14) * 2);
  } else if (style === 'watercolor-brush') {
    // Sapuan cat air organik artistik di sepanjang sisi + garis emas tipis
    ctx.shadowColor = 'transparent';
    const strokes = [
      [0, 0, w * 0.45, 76, accent, 0.35],
      [w * 0.55, 0, w * 0.45, 68, config.frameColor3 || secondary, 0.3],
      [0, h - 78, w * 0.48, 78, config.frameColor3 || secondary, 0.3],
      [w * 0.52, h - 72, w * 0.48, 72, accent, 0.35],
      [0, 0, 74, h * 0.52, accent, 0.28],
      [w - 74, h * 0.46, 74, h * 0.54, accent, 0.28]
    ];
    for (const [sx, sy, sw, sh, col, al] of strokes) {
      ctx.save();
      ctx.fillStyle = col;
      ctx.globalAlpha = al;
      drawRoundedRect(ctx, sx - 18, sy - 18, sw + 36, sh + 36, 48);
      ctx.fill();
      ctx.restore();
    }
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.6;
    traceRect(inset, inset, w - inset * 2, h - inset * 2, Math.max(8, rad)); ctx.stroke();
    ctx.strokeStyle = accent; ctx.lineWidth = 1.2; ctx.globalAlpha = 0.65;
    traceRect(inset + 10, inset + 10, w - (inset + 10) * 2, h - (inset + 10) * 2, Math.max(4, rad - 2)); ctx.stroke();
  } else if (style === 'manuscript-scroll') {
    // Bingkai naskah gulungan kuno dengan silinder tepi kiri-kanan & sudut paku keling
    ctx.shadowColor = 'rgba(45, 22, 8, 0.28)'; ctx.shadowBlur = 16;
    const rollW = 36;
    for (const rx of [14, w - 14 - rollW]) {
      const rg = ctx.createLinearGradient(rx, 0, rx + rollW, 0);
      rg.addColorStop(0, '#5c2d16'); rg.addColorStop(0.35, '#d97706'); rg.addColorStop(0.65, '#fde68a'); rg.addColorStop(1, '#451a03');
      ctx.fillStyle = rg;
      drawRoundedRect(ctx, rx, 22, rollW, h - 44, 16);
      ctx.fill();
    }
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = 4;
    ctx.strokeRect(inset + 26, inset, w - (inset + 26) * 2, h - inset * 2);
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.8;
    ctx.strokeRect(inset + 38, inset + 12, w - (inset + 38) * 2, h - (inset + 12) * 2);
    if (showOrn) {
      drawFleuronOrnament(ctx, w / 2, inset + 20, 1.05, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - inset - 20, 1.05, accent, secondary);
    }
  } else if (style === 'stained-glass-frame') {
    // Bingkai mozaik kaca patri berlian berwarna permata di dalam rangka logam
    const bW = Math.max(24, lw);
    const cols = [accent, secondary, config.frameColor3 || '#be123c', '#0f766e'];
    const tile = Math.max(28, bW * 1.15);
    ctx.shadowColor = 'transparent';
    let idx = 0;
    for (let x = inset - bW / 2; x < w - inset + bW / 2 - 4; x += tile) {
      for (const y0 of [inset - bW / 2, h - inset - bW / 2]) {
        ctx.fillStyle = cols[idx % cols.length]; idx += 1;
        ctx.fillRect(x, y0, Math.min(tile, w - inset + bW / 2 - x), bW);
        ctx.strokeStyle = '#fef9c3'; ctx.lineWidth = 1.6;
        ctx.strokeRect(x, y0, Math.min(tile, w - inset + bW / 2 - x), bW);
      }
    }
    for (let y = inset + bW / 2; y < h - inset - bW / 2 - 4; y += tile) {
      for (const x0 of [inset - bW / 2, w - inset - bW / 2]) {
        ctx.fillStyle = cols[idx % cols.length]; idx += 1;
        ctx.fillRect(x0, y, bW, Math.min(tile, h - inset - bW / 2 - y));
        ctx.strokeStyle = '#fef9c3'; ctx.lineWidth = 1.6;
        ctx.strokeRect(x0, y, bW, Math.min(tile, h - inset - bW / 2 - y));
      }
    }
    ctx.strokeStyle = framePaint; ctx.lineWidth = 4;
    ctx.strokeRect(inset - bW / 2, inset - bW / 2, w - (inset - bW / 2) * 2, h - (inset - bW / 2) * 2);
    ctx.strokeRect(inset + bW / 2, inset + bW / 2, w - (inset + bW / 2) * 2, h - (inset + bW / 2) * 2);
  } else if (style === 'islamic-mihrab') {
    // Bingkai kubah mihrab runcing Islami yang anggun & simetris
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(8, lw * 0.65);
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 3;
    const ix = inset + 22;
    const iy = inset + 22;
    ctx.beginPath();
    ctx.moveTo(ix, h - iy);
    ctx.lineTo(ix, iy + 185);
    ctx.quadraticCurveTo(ix, iy + 40, w * 0.34, iy + 32);
    ctx.quadraticCurveTo(w * 0.45, iy + 24, w / 2, iy - 12);
    ctx.quadraticCurveTo(w * 0.55, iy + 24, w * 0.66, iy + 32);
    ctx.quadraticCurveTo(w - ix, iy + 40, w - ix, iy + 185);
    ctx.lineTo(w - ix, h - iy);
    ctx.closePath();
    ctx.stroke();
    // Bintang 8-sudut di sudut atas & bawah
    for (const [cx, cy] of [[ix + 44, iy + 44], [w - ix - 44, iy + 44], [ix + 44, h - iy - 44], [w - ix - 44, h - iy - 44]]) {
      ctx.save();
      ctx.translate(cx, cy);
      ctx.fillStyle = secondary;
      ctx.strokeStyle = accent; ctx.lineWidth = 1.6;
      ctx.fillRect(-16, -16, 32, 32); ctx.strokeRect(-16, -16, 32, 32);
      ctx.rotate(Math.PI / 4);
      ctx.fillRect(-16, -16, 32, 32); ctx.strokeRect(-16, -16, 32, 32);
      ctx.restore();
    }
  } else if (style === 'origami-corners') {
    // Lipatan origami segitiga geometris modern di keempat sudut
    ctx.shadowColor = 'rgba(15,23,42,0.18)'; ctx.shadowBlur = 12;
    const c3 = config.frameColor3 || '#be123c';
    const fold = (cx, cy, sx, sy) => {
      ctx.save();
      ctx.translate(cx, cy); ctx.scale(sx, sy);
      ctx.fillStyle = accent;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(290, 0); ctx.lineTo(0, 210); ctx.closePath(); ctx.fill();
      ctx.fillStyle = secondary;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(190, 0); ctx.lineTo(95, 145); ctx.closePath(); ctx.fill();
      ctx.fillStyle = c3;
      ctx.beginPath(); ctx.moveTo(0, 120); ctx.lineTo(130, 88); ctx.lineTo(0, 250); ctx.closePath(); ctx.fill();
      ctx.restore();
    };
    fold(0, 0, 1, 1);
    fold(w, 0, -1, 1);
    fold(0, h, 1, -1);
    fold(w, h, -1, -1);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.4;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
  } else if (style === 'diagonal-ribbon-gold') {
    // Pita diagonal ganda tebal di pojok kiri-atas & kanan-bawah (gaya Canva modern)
    ctx.shadowColor = 'rgba(15,23,42,0.16)'; ctx.shadowBlur = 10;
    const drawBand = (flip) => {
      ctx.save();
      if (flip) { ctx.translate(w, h); ctx.rotate(Math.PI); }
      ctx.fillStyle = framePaint;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(390, 0); ctx.lineTo(0, 290); ctx.closePath(); ctx.fill();
      ctx.fillStyle = secondary;
      ctx.beginPath(); ctx.moveTo(0, 195); ctx.lineTo(260, 0); ctx.lineTo(318, 0); ctx.lineTo(0, 238); ctx.closePath(); ctx.fill();
      ctx.fillStyle = config.frameColor3 || '#fef08a';
      ctx.beginPath(); ctx.moveTo(0, 130); ctx.lineTo(175, 0); ctx.lineTo(212, 0); ctx.lineTo(0, 158); ctx.closePath(); ctx.fill();
      ctx.restore();
    };
    drawBand(false);
    drawBand(true);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.8;
    ctx.strokeRect(inset + 8, inset + 8, w - (inset + 8) * 2, h - (inset + 8) * 2);
    ctx.strokeStyle = accent; ctx.lineWidth = 1.4;
    ctx.strokeRect(inset + 18, inset + 18, w - (inset + 18) * 2, h - (inset + 18) * 2);
  } else if (style === 'hex-corner-cluster') {
    // Klaster sarang heksagon geometris modern di sudut (gaya Canva top-pick)
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = 4;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    const drawHex = (cx, cy, r, fill, stroke) => {
      ctx.beginPath();
      for (let k = 0; k < 6; k += 1) {
        const a = (k * Math.PI) / 3 - Math.PI / 6;
        const hx = cx + Math.cos(a) * r;
        const hy = cy + Math.sin(a) * r;
        if (k === 0) ctx.moveTo(hx, hy); else ctx.lineTo(hx, hy);
      }
      ctx.closePath();
      if (fill) { ctx.fillStyle = fill; ctx.fill(); }
      if (stroke) { ctx.strokeStyle = stroke; ctx.lineWidth = 2.2; ctx.stroke(); }
    };
    const drawCluster = (ox, oy, sx, sy) => {
      ctx.save(); ctx.translate(ox, oy); ctx.scale(sx, sy);
      drawHex(72, 68, 56, accent, '#ffffff');
      drawHex(170, 56, 44, secondary, '#ffffff');
      drawHex(66, 166, 42, config.frameColor3 || '#fef08a', accent);
      drawHex(160, 148, 36, 'rgba(255,255,255,0.2)', accent);
      drawHex(248, 44, 28, accent, secondary);
      ctx.restore();
    };
    drawCluster(0, h, 1, -1);
    drawCluster(w, 0, -1, 1);
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
    ctx.strokeRect(inset + 12, inset + 12, w - (inset + 12) * 2, h - (inset + 12) * 2);
  } else if (style === 'curved-wave-split') {
    // Gelombang lengkung ganda dramatis di atas-kanan & bawah-kiri (ala Canva korporat/seminar)
    ctx.shadowColor = 'rgba(15,23,42,0.12)'; ctx.shadowBlur = 10;
    const sweep = (flip) => {
      ctx.save();
      if (flip) { ctx.translate(w, h); ctx.rotate(Math.PI); }
      ctx.fillStyle = framePaint;
      ctx.beginPath();
      ctx.moveTo(0, 0); ctx.lineTo(w * 0.52, 0);
      ctx.bezierCurveTo(w * 0.36, 95, w * 0.14, 70, 0, 290);
      ctx.closePath(); ctx.fill();
      ctx.strokeStyle = secondary; ctx.lineWidth = 10;
      ctx.beginPath();
      ctx.moveTo(w * 0.52 + 8, -4);
      ctx.bezierCurveTo(w * 0.36, 108, w * 0.14, 86, -4, 312);
      ctx.stroke();
      ctx.strokeStyle = config.frameColor3 || '#fef08a'; ctx.lineWidth = 3.5;
      ctx.beginPath();
      ctx.moveTo(w * 0.52 + 24, -4);
      ctx.bezierCurveTo(w * 0.36, 126, w * 0.15, 106, -4, 338);
      ctx.stroke();
      ctx.restore();
    };
    sweep(false); sweep(true);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    ctx.strokeRect(inset + 6, inset + 6, w - (inset + 6) * 2, h - (inset + 6) * 2);
  } else if (style === 'gold-arch-pillar') {
    // Pilar samping vertikal arsitektural + garis tipis emas bersih
    ctx.shadowColor = 'transparent';
    ctx.fillStyle = framePaint;
    ctx.fillRect(0, 0, 26, h);
    ctx.fillRect(w - 26, 0, 26, h);
    ctx.fillStyle = secondary;
    ctx.fillRect(26, 0, 8, h);
    ctx.fillRect(w - 34, 0, 8, h);
    // Lengkung aksen sudut halus
    ctx.strokeStyle = secondary; ctx.lineWidth = 3;
    ctx.beginPath();
    ctx.moveTo(58, inset); ctx.lineTo(w - 58, inset);
    ctx.moveTo(58, h - inset); ctx.lineTo(w - 58, h - inset);
    ctx.stroke();
    ctx.strokeStyle = accent; ctx.lineWidth = 1.6;
    ctx.strokeRect(64, inset + 12, w - 128, h - (inset + 12) * 2);
    if (showOrn) {
      drawFleuronOrnament(ctx, w / 2, inset + 2, 1.0, accent, secondary);
      drawFleuronOrnament(ctx, w / 2, h - inset - 2, 1.0, accent, secondary);
    }
  } else if (style === 'vintage-corner-bracket') {
    // Bingkai ganda klasik dengan siku ornamen vintage di keempat sudut
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = 5;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    ctx.strokeRect(inset + 14, inset + 14, w - (inset + 14) * 2, h - (inset + 14) * 2);
    const drawBracket = (cx, cy, sx, sy) => {
      ctx.save(); ctx.translate(cx, cy); ctx.scale(sx, sy);
      ctx.strokeStyle = accent; ctx.lineWidth = 4;
      ctx.beginPath();
      ctx.moveTo(0, 86); ctx.lineTo(0, 0); ctx.lineTo(86, 0);
      ctx.stroke();
      ctx.fillStyle = secondary;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(36, 0); ctx.lineTo(0, 36); ctx.closePath(); ctx.fill();
      ctx.strokeStyle = secondary; ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.arc(38, 38, 16, Math.PI, Math.PI * 1.5);
      ctx.stroke();
      ctx.beginPath(); ctx.arc(24, 24, 5, 0, Math.PI * 2); ctx.fill();
      ctx.restore();
    };
    drawBracket(inset - 8, inset - 8, 1, 1);
    drawBracket(w - inset + 8, inset - 8, -1, 1);
    drawBracket(inset - 8, h - inset + 8, 1, -1);
    drawBracket(w - inset + 8, h - inset + 8, -1, -1);
  } else if (style === 'multi-pastel-blocks') {
    // Blok bulat pastel ceria di tepi kiri-kanan (cocok PAUD / TK / SD / anak)
    ctx.shadowColor = 'transparent';
    const colors = [accent, secondary, config.frameColor3 || '#f472b6', '#34d399', '#fbbf24'];
    const radii = [64, 48, 56, 44, 52];
    for (let i = 0; i < 5; i += 1) {
      const y = 130 + i * 245;
      ctx.fillStyle = colors[i % colors.length];
      ctx.globalAlpha = 0.85;
      ctx.beginPath(); ctx.arc(16, y, radii[i], 0, Math.PI * 2); ctx.fill();
      ctx.fillStyle = colors[(i + 2) % colors.length];
      ctx.beginPath(); ctx.arc(w - 16, y, radii[(i + 1) % radii.length], 0, Math.PI * 2); ctx.fill();
    }
    ctx.globalAlpha = 1;
    ctx.strokeStyle = accent; ctx.lineWidth = 3;
    drawRoundedRect(ctx, inset + 34, inset, w - (inset + 34) * 2, h - inset * 2, 24);
    ctx.stroke();
  } else if (style === 'geometric-triangle-mosaic') {
    // Sudut segitiga geometris tajam warna bertingkat ala Canva modern
    ctx.shadowColor = 'rgba(15,23,42,0.14)'; ctx.shadowBlur = 8;
    const c3 = config.frameColor3 || '#fef08a';
    const triCorner = (ox, oy, sx, sy) => {
      ctx.save(); ctx.translate(ox, oy); ctx.scale(sx, sy);
      ctx.fillStyle = accent;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(320, 0); ctx.lineTo(0, 220); ctx.closePath(); ctx.fill();
      ctx.fillStyle = secondary;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(220, 0); ctx.lineTo(155, 115); ctx.closePath(); ctx.fill();
      ctx.fillStyle = c3;
      ctx.beginPath(); ctx.moveTo(0, 90); ctx.lineTo(155, 115); ctx.lineTo(0, 245); ctx.closePath(); ctx.fill();
      ctx.restore();
    };
    triCorner(0, 0, 1, 1);
    triCorner(w, 0, -1, 1);
    triCorner(0, h, 1, -1);
    triCorner(w, h, -1, -1);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = accent; ctx.lineWidth = 2.4;
    ctx.strokeRect(inset + 8, inset + 8, w - (inset + 8) * 2, h - (inset + 8) * 2);
  } else if (style === 'circular-mandala-corner') {
    // Medali seperempat mandala emas simetris mengintip di keempat sudut
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = 6;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    const drawMandala = (cx, cy) => {
      ctx.save();
      ctx.translate(cx, cy);
      ctx.strokeStyle = secondary; ctx.fillStyle = accent; ctx.lineWidth = 2;
      ctx.beginPath(); ctx.arc(0, 0, 128, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
      ctx.strokeStyle = '#fef9c3'; ctx.lineWidth = 1.6;
      for (let k = 0; k < 12; k += 1) {
        ctx.save();
        ctx.rotate((k * Math.PI) / 6);
        ctx.beginPath(); ctx.ellipse(0, -82, 16, 36, 0, 0, Math.PI * 2); ctx.stroke();
        ctx.restore();
      }
      ctx.fillStyle = secondary;
      ctx.beginPath(); ctx.arc(0, 0, 42, 0, Math.PI * 2); ctx.fill();
      ctx.restore();
    };
    ctx.save();
    ctx.beginPath(); ctx.rect(inset, inset, w - inset * 2, h - inset * 2); ctx.clip();
    drawMandala(inset, inset);
    drawMandala(w - inset, inset);
    drawMandala(inset, h - inset);
    drawMandala(w - inset, h - inset);
    ctx.restore();
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    ctx.strokeRect(inset + 14, inset + 14, w - (inset + 14) * 2, h - (inset + 14) * 2);
  } else if (style === 'ribbon-sash-top') {
    // Pita selempang diagonal mewah melintang sudut kiri atas & kanan bawah + garis emas ganda
    const c3 = config.frameColor3 || '#fef08a';
    const drawSash = (ox, oy, sx, sy) => {
      ctx.save(); ctx.translate(ox, oy); ctx.scale(sx, sy);
      ctx.fillStyle = accent;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(440, 0); ctx.lineTo(0, 310); ctx.closePath(); ctx.fill();
      ctx.fillStyle = secondary;
      ctx.beginPath(); ctx.moveTo(0, 265); ctx.lineTo(380, 0); ctx.lineTo(408, 0); ctx.lineTo(0, 286); ctx.closePath(); ctx.fill();
      ctx.fillStyle = c3;
      ctx.beginPath(); ctx.moveTo(0, 225); ctx.lineTo(320, 0); ctx.lineTo(334, 0); ctx.lineTo(0, 236); ctx.closePath(); ctx.fill();
      ctx.restore();
    };
    drawSash(0, 0, 1, 1);
    drawSash(w, h, -1, -1);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(3, lw * 0.28);
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
    ctx.strokeRect(inset + 12, inset + 12, w - (inset + 12) * 2, h - (inset + 12) * 2);
  } else if (style === 'split-column-luxe') {
    // Pilar samping vertikal asimetris bergaya eksekutif + pembatas garis logam emas
    const colW = Math.round(w * 0.115);
    ctx.fillStyle = accent;
    ctx.fillRect(0, 0, colW, h);
    ctx.fillStyle = secondary;
    ctx.fillRect(colW, 0, 10, h);
    ctx.fillStyle = config.frameColor3 || '#fef08a';
    ctx.fillRect(colW + 14, 0, 3, h);
    ctx.shadowColor = 'transparent';
    // Ornamen berlian halus sepanjang pilar
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    for (let y = 120; y < h - 80; y += 160) {
      ctx.beginPath();
      ctx.moveTo(colW / 2, y - 22); ctx.lineTo(colW / 2 + 18, y);
      ctx.lineTo(colW / 2, y + 22); ctx.lineTo(colW / 2 - 18, y);
      ctx.closePath(); ctx.stroke();
    }
    ctx.strokeStyle = accent; ctx.lineWidth = 3;
    ctx.strokeRect(colW + 32, inset, w - colW - 32 - inset, h - inset * 2);
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.5;
    ctx.strokeRect(colW + 42, inset + 10, w - colW - 42 - (inset + 10), h - (inset + 10) * 2);
  } else if (style === 'royal-crest-arch') {
    // Kubah mahkota istana runcing di puncak dengan pilar samping kembar
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(8, lw * 0.65);
    const topY = inset + 26;
    const archSpan = Math.min(340, w * 0.22);
    ctx.beginPath();
    ctx.moveTo(inset, h - inset);
    ctx.lineTo(inset, topY);
    ctx.lineTo(w / 2 - archSpan, topY);
    ctx.quadraticCurveTo(w / 2 - archSpan * 0.4, topY, w / 2, inset - 6);
    ctx.quadraticCurveTo(w / 2 + archSpan * 0.4, topY, w / 2 + archSpan, topY);
    ctx.lineTo(w - inset, topY);
    ctx.lineTo(w - inset, h - inset);
    ctx.closePath();
    ctx.stroke();
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.2;
    ctx.strokeRect(inset + 16, topY + 14, w - (inset + 16) * 2, h - topY - inset - 30);
    // Pilar kiri & kanan
    ctx.fillStyle = secondary;
    ctx.fillRect(inset + 24, topY + 46, 5, h - topY - inset - 92);
    ctx.fillRect(w - inset - 29, topY + 46, 5, h - topY - inset - 92);
  } else if (style === 'scallop-wave-frame') {
    // Gelombang kerang baroque melingkar penuh keempat sisi + mutiara emas
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = 4;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    const r = 24;
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.6;
    for (let x = inset + r; x <= w - inset - r; x += r * 2) {
      ctx.beginPath(); ctx.arc(x, inset + 4, r, 0, Math.PI, false); ctx.stroke();
      ctx.beginPath(); ctx.arc(x, h - inset - 4, r, Math.PI, 0, false); ctx.stroke();
      ctx.fillStyle = accent;
      ctx.beginPath(); ctx.arc(x, inset + 12, 3.2, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(x, h - inset - 12, 3.2, 0, Math.PI * 2); ctx.fill();
    }
    for (let y = inset + r; y <= h - inset - r; y += r * 2) {
      ctx.beginPath(); ctx.arc(inset + 4, y, r, -Math.PI / 2, Math.PI / 2, false); ctx.stroke();
      ctx.beginPath(); ctx.arc(w - inset - 4, y, r, Math.PI / 2, -Math.PI / 2, false); ctx.stroke();
    }
  } else if (style === 'diamond-lattice-border') {
    // Rantai berlian geometris mengelilingi seluruh tepi di antara rel logam kembar
    ctx.shadowColor = 'transparent';
    const band = Math.max(20, lw);
    ctx.strokeStyle = framePaint; ctx.lineWidth = 3.5;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.strokeRect(inset + band, inset + band, w - (inset + band) * 2, h - (inset + band) * 2);
    const step = band * 1.4;
    const mid = band / 2;
    for (let x = inset + step / 2; x < w - inset - step / 4; x += step) {
      ctx.fillStyle = ((Math.round(x / step)) % 2 === 0) ? accent : secondary;
      for (const cy of [inset + mid, h - inset - mid]) {
        ctx.beginPath();
        ctx.moveTo(x, cy - mid + 3); ctx.lineTo(x + mid - 2, cy);
        ctx.lineTo(x, cy + mid - 3); ctx.lineTo(x - mid + 2, cy);
        ctx.closePath(); ctx.fill();
      }
    }
    for (let y = inset + step / 2; y < h - inset - step / 4; y += step) {
      ctx.fillStyle = ((Math.round(y / step)) % 2 === 0) ? secondary : accent;
      for (const cx of [inset + mid, w - inset - mid]) {
        ctx.beginPath();
        ctx.moveTo(cx, y - mid + 2); ctx.lineTo(cx + mid - 3, y);
        ctx.lineTo(cx, y + mid - 2); ctx.lineTo(cx - mid + 3, y);
        ctx.closePath(); ctx.fill();
      }
    }
  } else if (style === 'sunburst-corner-rays') {
    // Sinar matahari Art Deco memancar dari keempat sudut + bingkai tangga geometris
    ctx.shadowColor = 'transparent';
    ctx.save();
    ctx.beginPath(); ctx.rect(inset, inset, w - inset * 2, h - inset * 2); ctx.clip();
    const drawRays = (cx, cy, startAng, endAng) => {
      for (let i = 0; i < 9; i += 1) {
        const a1 = startAng + (endAng - startAng) * (i / 9);
        const a2 = startAng + (endAng - startAng) * ((i + 0.45) / 9);
        ctx.fillStyle = i % 2 === 0 ? accent : secondary;
        ctx.globalAlpha = 0.24;
        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.lineTo(cx + Math.cos(a1) * 320, cy + Math.sin(a1) * 320);
        ctx.lineTo(cx + Math.cos(a2) * 320, cy + Math.sin(a2) * 320);
        ctx.closePath(); ctx.fill();
      }
    };
    drawRays(inset, inset, 0, Math.PI / 2);
    drawRays(w - inset, inset, Math.PI / 2, Math.PI);
    drawRays(w - inset, h - inset, Math.PI, Math.PI * 1.5);
    drawRays(inset, h - inset, Math.PI * 1.5, Math.PI * 2);
    ctx.restore();
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(6, lw * 0.48);
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    ctx.strokeRect(inset + 14, inset + 14, w - (inset + 14) * 2, h - (inset + 14) * 2);
  } else if (style === 'double-curve-banner') {
    // Pita lengkung S-wave ganda mengalir elegan di atas & bawah
    const c3 = config.frameColor3 || '#fef08a';
    ctx.fillStyle = accent;
    ctx.beginPath();
    ctx.moveTo(0, 0); ctx.lineTo(w, 0); ctx.lineTo(w, 96);
    ctx.bezierCurveTo(w * 0.72, 165, w * 0.28, 22, 0, 128);
    ctx.closePath(); ctx.fill();
    ctx.fillStyle = secondary;
    ctx.beginPath();
    ctx.moveTo(0, 118);
    ctx.bezierCurveTo(w * 0.28, 18, w * 0.72, 155, w, 86);
    ctx.lineTo(w, 102);
    ctx.bezierCurveTo(w * 0.72, 174, w * 0.28, 34, 0, 138);
    ctx.closePath(); ctx.fill();

    ctx.fillStyle = accent;
    ctx.beginPath();
    ctx.moveTo(0, h); ctx.lineTo(w, h); ctx.lineTo(w, h - 128);
    ctx.bezierCurveTo(w * 0.72, h - 22, w * 0.28, h - 165, 0, h - 96);
    ctx.closePath(); ctx.fill();
    ctx.fillStyle = c3;
    ctx.beginPath();
    ctx.moveTo(0, h - 88);
    ctx.bezierCurveTo(w * 0.28, h - 154, w * 0.72, h - 14, w, h - 118);
    ctx.lineTo(w, h - 134);
    ctx.bezierCurveTo(w * 0.72, h - 30, w * 0.28, h - 172, 0, h - 104);
    ctx.closePath(); ctx.fill();

    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    ctx.strokeRect(inset, inset + 26, w - inset * 2, h - (inset + 26) * 2);
  } else if (style === 'chevron-band-frame') {
    // Pita chevron modern tajam pada sudut kanan atas & kiri bawah
    const c3 = config.frameColor3 || '#fef08a';
    const drawChevrons = (ox, oy, sx, sy) => {
      ctx.save(); ctx.translate(ox, oy); ctx.scale(sx, sy);
      const bands = [
        { d: 0, thick: 56, col: accent },
        { d: 68, thick: 26, col: secondary },
        { d: 106, thick: 12, col: c3 }
      ];
      for (const b of bands) {
        ctx.fillStyle = b.col;
        ctx.beginPath();
        ctx.moveTo(b.d, 0); ctx.lineTo(b.d + b.thick, 0);
        ctx.lineTo(0, b.d + b.thick); ctx.lineTo(0, b.d);
        ctx.closePath(); ctx.fill();
      }
      ctx.restore();
    };
    drawChevrons(w, 0, -1, 1);
    drawChevrons(0, h, 1, -1);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = 4;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
  } else if (style === 'laurel-medallion-frame') {
    // Karangan daun salam melengkung simetris di tepi kiri & kanan + bingkai halus
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = 5;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
    ctx.strokeRect(inset + 12, inset + 12, w - (inset + 12) * 2, h - (inset + 12) * 2);
    const drawSideLaurel = (isRight) => {
      ctx.save();
      ctx.translate(isRight ? w - inset - 28 : inset + 28, h / 2);
      if (isRight) ctx.scale(-1, 1);
      ctx.strokeStyle = secondary; ctx.lineWidth = 2.6;
      ctx.beginPath(); ctx.moveTo(0, -h * 0.34); ctx.quadraticCurveTo(32, 0, 0, h * 0.34); ctx.stroke();
      for (let i = -7; i <= 7; i += 1) {
        const t = (i + 7) / 14;
        const py = -h * 0.32 + t * (h * 0.64);
        const px = Math.sin(t * Math.PI) * 16;
        ctx.fillStyle = i % 2 === 0 ? accent : secondary;
        ctx.save(); ctx.translate(px, py); ctx.rotate(-0.55);
        ctx.beginPath(); ctx.ellipse(10, 0, 14, 5.5, 0, 0, Math.PI * 2); ctx.fill();
        ctx.restore();
        ctx.save(); ctx.translate(px, py); ctx.rotate(0.55);
        ctx.beginPath(); ctx.ellipse(-10, 0, 14, 5.5, 0, 0, Math.PI * 2); ctx.fill();
        ctx.restore();
      }
      ctx.restore();
    };
    drawSideLaurel(false);
    drawSideLaurel(true);
  } else if (style === 'calligraphy-panel-frame') {
    // Panel manuskrip tazhib Islami dengan kartus puncak & bawah serta medali samping
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(7, lw * 0.55);
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    ctx.strokeRect(inset + 14, inset + 14, w - (inset + 14) * 2, h - (inset + 14) * 2);
    const drawCartouche = (cx, cy, rw, rh) => {
      ctx.fillStyle = accent;
      ctx.strokeStyle = secondary; ctx.lineWidth = 2.5;
      ctx.beginPath();
      ctx.moveTo(cx - rw, cy);
      ctx.quadraticCurveTo(cx - rw * 0.72, cy - rh, cx, cy - rh);
      ctx.quadraticCurveTo(cx + rw * 0.72, cy - rh, cx + rw, cy);
      ctx.quadraticCurveTo(cx + rw * 0.72, cy + rh, cx, cy + rh);
      ctx.quadraticCurveTo(cx - rw * 0.72, cy + rh, cx - rw, cy);
      ctx.closePath(); ctx.fill(); ctx.stroke();
    };
    drawCartouche(w / 2, inset + 8, 140, 20);
    drawCartouche(w / 2, h - inset - 8, 140, 20);
    drawCartouche(inset + 8, h / 2, 18, 92);
    drawCartouche(w - inset - 8, h / 2, 18, 92);
  } else if (style === 'prism-crystal-edge') {
    // Fragmen prisma kristal geometris mengkilap di sudut + garis tepi tipis presisi
    const c3 = config.frameColor3 || '#bae6fd';
    const drawPrism = (ox, oy, sx, sy) => {
      ctx.save(); ctx.translate(ox, oy); ctx.scale(sx, sy);
      ctx.fillStyle = accent; ctx.globalAlpha = 0.9;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(290, 0); ctx.lineTo(130, 120); ctx.lineTo(0, 240); ctx.closePath(); ctx.fill();
      ctx.fillStyle = secondary; ctx.globalAlpha = 0.78;
      ctx.beginPath(); ctx.moveTo(290, 0); ctx.lineTo(130, 120); ctx.lineTo(210, 180); ctx.closePath(); ctx.fill();
      ctx.fillStyle = c3; ctx.globalAlpha = 0.75;
      ctx.beginPath(); ctx.moveTo(0, 240); ctx.lineTo(130, 120); ctx.lineTo(100, 280); ctx.closePath(); ctx.fill();
      ctx.restore();
    };
    drawPrism(0, 0, 1, 1);
    drawPrism(w, h, -1, -1);
    ctx.globalAlpha = 1;
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.4;
    ctx.strokeRect(inset + 6, inset + 6, w - (inset + 6) * 2, h - (inset + 6) * 2);
  } else if (style === 'floating-card-matte') {
    // Papan matte luar berbingkai mewah dengan kartu kertas melayang + bayangan halus
    const pad = Math.max(48, inset + 14);
    ctx.save();
    ctx.fillStyle = accent;
    ctx.globalAlpha = config.isDark ? 0.35 : 0.14;
    ctx.fillRect(0, 0, w, pad);
    ctx.fillRect(0, h - pad, w, pad);
    ctx.fillRect(0, pad, pad, h - pad * 2);
    ctx.fillRect(w - pad, pad, pad, h - pad * 2);
    ctx.restore();
    ctx.shadowColor = 'rgba(15, 23, 42, 0.22)';
    ctx.shadowBlur = 22; ctx.shadowOffsetY = 6;
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(4, lw * 0.32);
    drawRoundedRect(ctx, pad, pad, w - pad * 2, h - pad * 2, Math.max(10, rad));
    ctx.stroke();
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
    drawRoundedRect(ctx, pad + 10, pad + 10, w - (pad + 10) * 2, h - (pad + 10) * 2, Math.max(6, rad - 4));
    ctx.stroke();
  } else if (style === 'arch-gallery-frame') {
    // Galeri lengkungan klasik museum dengan fillet emas ganda & medali sudut hangat
    const archR = Math.min(260, w * 0.16);
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(7, lw * 0.52);
    ctx.beginPath();
    ctx.moveTo(inset, h - inset);
    ctx.lineTo(inset, inset + archR * 0.48);
    ctx.quadraticCurveTo(inset, inset, inset + archR * 0.48, inset);
    ctx.lineTo(w - inset - archR * 0.48, inset);
    ctx.quadraticCurveTo(w - inset, inset, w - inset, inset + archR * 0.48);
    ctx.lineTo(w - inset, h - inset);
    ctx.closePath(); ctx.stroke();
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    drawRoundedRect(ctx, inset + 15, inset + 15, w - (inset + 15) * 2, h - (inset + 15) * 2, 28);
    ctx.stroke();
    // Lengkungan mahkota lembut di atas tengah
    ctx.strokeStyle = accent; ctx.lineWidth = 2.4;
    ctx.beginPath();
    ctx.arc(w / 2, inset + 58, 120, Math.PI * 1.15, Math.PI * 1.85);
    ctx.stroke();
  } else if (style === 'warm-parchment-seal') {
    // Perkamen hangat dengan batas anyaman halus & segel roset timbul di 4 sudut
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(5, lw * 0.4);
    drawRoundedRect(ctx, inset, inset, w - inset * 2, h - inset * 2, 16);
    ctx.stroke();
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.4;
    ctx.setLineDash([8, 6]);
    drawRoundedRect(ctx, inset + 12, inset + 12, w - (inset + 12) * 2, h - (inset + 12) * 2, 12);
    ctx.stroke();
    ctx.setLineDash([]);
    const corners = [[inset + 26, inset + 26], [w - inset - 26, inset + 26], [inset + 26, h - inset - 26], [w - inset - 26, h - inset - 26]];
    for (const [cx, cy] of corners) {
      ctx.fillStyle = accent;
      ctx.beginPath(); ctx.arc(cx, cy, 16, 0, Math.PI * 2); ctx.fill();
      ctx.strokeStyle = secondary; ctx.lineWidth = 2;
      ctx.beginPath(); ctx.arc(cx, cy, 11, 0, Math.PI * 2); ctx.stroke();
      ctx.fillStyle = config.frameColor3 || '#fef08a';
      ctx.beginPath(); ctx.arc(cx, cy, 4, 0, Math.PI * 2); ctx.fill();
    }
  } else if (style === 'editorial-asymmetric-ribbon') {
    // Gaya editorial majalah pro: blok pita atas-kiri + blok kanan-bawah + hairline presisi
    const c3 = config.frameColor3 || '#fde68a';
    ctx.fillStyle = accent;
    ctx.fillRect(0, 0, Math.round(w * 0.34), 28);
    ctx.fillRect(0, 0, 28, Math.round(h * 0.36));
    ctx.fillStyle = secondary;
    ctx.fillRect(w - Math.round(w * 0.34), h - 28, Math.round(w * 0.34), 28);
    ctx.fillRect(w - 28, h - Math.round(h * 0.36), 28, Math.round(h * 0.36));
    ctx.fillStyle = c3;
    ctx.fillRect(Math.round(w * 0.34), 0, 96, 10);
    ctx.fillRect(w - Math.round(w * 0.34) - 96, h - 10, 96, 10);
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    ctx.strokeRect(inset + 10, inset + 10, w - (inset + 10) * 2, h - (inset + 10) * 2);
  } else if (style === 'botanical-arch-wreath') {
    // Rangkaian ranting daun zaitun/botani melengkung hangat di atas & bawah
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = 3.5;
    drawRoundedRect(ctx, inset, inset, w - inset * 2, h - inset * 2, 10);
    ctx.stroke();
    const drawSprigRow = (cy, dir) => {
      ctx.save(); ctx.translate(w / 2, cy); ctx.scale(1, dir);
      ctx.strokeStyle = accent; ctx.lineWidth = 2.4;
      ctx.beginPath(); ctx.moveTo(-290, 6); ctx.quadraticCurveTo(0, -14, 290, 6); ctx.stroke();
      for (const s of [-1, 1]) {
        for (let k = 1; k <= 7; k += 1) {
          const px = s * (k * 36);
          const py = -2 + k * 1.1;
          ctx.fillStyle = k % 2 === 0 ? accent : secondary;
          ctx.save(); ctx.translate(px, py); ctx.rotate(s * (-0.55));
          ctx.beginPath(); ctx.ellipse(0, -7, 13, 4.8, 0, 0, Math.PI * 2); ctx.fill();
          ctx.restore();
          ctx.save(); ctx.translate(px, py); ctx.rotate(s * 0.55);
          ctx.beginPath(); ctx.ellipse(0, 7, 11, 4.2, 0, 0, Math.PI * 2); ctx.fill();
          ctx.restore();
        }
      }
      ctx.restore();
    };
    drawSprigRow(inset + 18, 1);
    drawSprigRow(h - inset - 18, -1);
  } else if (style === 'art-nouveau-whiplash') {
    // Lengkungan organik Art Nouveau bergaya elegan dengan tetes permata sudut
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = 4.5;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    const drawNouveau = (ox, oy, sx, sy) => {
      ctx.save(); ctx.translate(ox, oy); ctx.scale(sx, sy);
      ctx.strokeStyle = secondary; ctx.lineWidth = 3;
      ctx.beginPath();
      ctx.moveTo(0, 150); ctx.bezierCurveTo(18, 90, 90, 18, 150, 0);
      ctx.moveTo(16, 128); ctx.bezierCurveTo(32, 68, 68, 32, 128, 16);
      ctx.stroke();
      ctx.fillStyle = accent;
      ctx.beginPath(); ctx.ellipse(38, 38, 12, 22, -Math.PI / 4, 0, Math.PI * 2); ctx.fill();
      ctx.fillStyle = secondary;
      ctx.beginPath(); ctx.arc(38, 38, 5, 0, Math.PI * 2); ctx.fill();
      ctx.restore();
    };
    drawNouveau(inset, inset, 1, 1);
    drawNouveau(w - inset, inset, -1, 1);
    drawNouveau(inset, h - inset, 1, -1);
    drawNouveau(w - inset, h - inset, -1, -1);
  } else if (style === 'mosaic-tile-terracotta') {
    // Ubin keramik mozaik hangat bergantian di rel atas & bawah
    ctx.shadowColor = 'transparent';
    const tileH = 22;
    const tileW = 44;
    const c3 = config.frameColor3 || '#fed7aa';
    const palette3 = [accent, secondary, c3];
    for (let x = inset; x < w - inset - tileW; x += tileW) {
      const idx = Math.floor((x - inset) / tileW);
      ctx.fillStyle = palette3[idx % 3];
      ctx.globalAlpha = 0.85;
      ctx.fillRect(x + 2, inset, tileW - 4, tileH);
      ctx.fillStyle = palette3[(idx + 1) % 3];
      ctx.fillRect(x + 2, h - inset - tileH, tileW - 4, tileH);
    }
    ctx.globalAlpha = 1;
    ctx.strokeStyle = framePaint; ctx.lineWidth = 3;
    ctx.strokeRect(inset, inset + tileH + 6, w - inset * 2, h - (inset + tileH + 6) * 2);
  } else if (style === 'ribbon-bookmark-crest') {
    // Pita pembatas vertikal eksklusif di kanan atas + bingkai ganda presisi
    const rx = w - inset - 110;
    ctx.fillStyle = accent;
    ctx.beginPath();
    ctx.moveTo(rx, 0); ctx.lineTo(rx + 74, 0); ctx.lineTo(rx + 74, 195);
    ctx.lineTo(rx + 37, 160); ctx.lineTo(rx, 195); ctx.closePath(); ctx.fill();
    ctx.strokeStyle = secondary; ctx.lineWidth = 3;
    ctx.beginPath();
    ctx.moveTo(rx + 9, 0); ctx.lineTo(rx + 9, 176);
    ctx.moveTo(rx + 65, 0); ctx.lineTo(rx + 65, 176); ctx.stroke();
    ctx.fillStyle = secondary;
    ctx.beginPath(); ctx.arc(rx + 37, 108, 18, 0, Math.PI * 2); ctx.fill();
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(5, lw * 0.42);
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
    ctx.strokeRect(inset + 12, inset + 12, w - (inset + 12) * 2, h - (inset + 12) * 2);
  } else if (style === 'celestial-arc-luxury') {
    // Busur cakrawala emas melengkung halus di puncak & dasar + kilau bintang kecil
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = framePaint; ctx.lineWidth = 4;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.save();
    ctx.beginPath(); ctx.rect(inset, inset, w - inset * 2, h - inset * 2); ctx.clip();
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    ctx.beginPath(); ctx.ellipse(w / 2, inset - 30, w * 0.36, 95, 0, 0, Math.PI); ctx.stroke();
    ctx.beginPath(); ctx.ellipse(w / 2, h - inset + 30, w * 0.36, 95, 0, Math.PI, Math.PI * 2); ctx.stroke();
    ctx.fillStyle = secondary;
    for (const [sx, sy] of [[w * 0.25, inset + 34], [w * 0.75, inset + 34], [w * 0.25, h - inset - 34], [w * 0.75, h - inset - 34]]) {
      ctx.beginPath();
      ctx.moveTo(sx, sy - 9); ctx.lineTo(sx + 3, sy - 3); ctx.lineTo(sx + 9, sy);
      ctx.lineTo(sx + 3, sy + 3); ctx.lineTo(sx, sy + 9); ctx.lineTo(sx - 3, sy + 3);
      ctx.lineTo(sx - 9, sy); ctx.lineTo(sx - 3, sy - 3); ctx.closePath(); ctx.fill();
    }
    ctx.restore();
  } else if (style === 'woven-linen-border') {
    // Bingkai tenun songket Nusantara dengan jahitan silang benang emas
    ctx.shadowColor = 'transparent';
    const band = Math.max(20, lw);
    ctx.fillStyle = accent;
    ctx.globalAlpha = 0.16;
    ctx.fillRect(inset, inset, w - inset * 2, band);
    ctx.fillRect(inset, h - inset - band, w - inset * 2, band);
    ctx.fillRect(inset, inset + band, band, h - (inset + band) * 2);
    ctx.fillRect(w - inset - band, inset + band, band, h - (inset + band) * 2);
    ctx.globalAlpha = 1;
    ctx.strokeStyle = framePaint; ctx.lineWidth = 3.2;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    ctx.strokeRect(inset + band, inset + band, w - (inset + band) * 2, h - (inset + band) * 2);
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
    for (let x = inset; x < w - inset - band; x += band) {
      ctx.beginPath();
      ctx.moveTo(x, inset); ctx.lineTo(x + band, inset + band);
      ctx.moveTo(x + band, inset); ctx.lineTo(x, inset + band);
      ctx.moveTo(x, h - inset - band); ctx.lineTo(x + band, h - inset);
      ctx.moveTo(x + band, h - inset - band); ctx.lineTo(x, h - inset);
      ctx.stroke();
    }
  } else if (style === 'layered-wave-sunset') {
    // Gelombang senja 3 lapis transparan hangat di kiri atas & kanan bawah + garis puncak emas
    const c3 = config.frameColor3 || '#fed7aa';
    const drawSunset = (ox, oy, sx, sy) => {
      ctx.save(); ctx.translate(ox, oy); ctx.scale(sx, sy);
      ctx.fillStyle = c3; ctx.globalAlpha = 0.72;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(520, 0); ctx.bezierCurveTo(340, 120, 160, 220, 0, 320); ctx.closePath(); ctx.fill();
      ctx.fillStyle = secondary; ctx.globalAlpha = 0.78;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(420, 0); ctx.bezierCurveTo(270, 95, 130, 175, 0, 255); ctx.closePath(); ctx.fill();
      ctx.fillStyle = accent; ctx.globalAlpha = 0.92;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(310, 0); ctx.bezierCurveTo(200, 72, 95, 132, 0, 195); ctx.closePath(); ctx.fill();
      ctx.restore();
    };
    drawSunset(0, 0, 1, 1);
    drawSunset(w, h, -1, -1);
    ctx.globalAlpha = 1;
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.4;
    ctx.strokeRect(inset + 8, inset + 8, w - (inset + 8) * 2, h - (inset + 8) * 2);
  } else if (style === 'monogram-pillar-suite') {
    // Pilar arsitektur kembar kiri & kanan dengan kapitel klasik & lintel tipis
    ctx.shadowColor = 'transparent';
    const pxL = inset + 20;
    const pxR = w - inset - 20;
    ctx.strokeStyle = framePaint; ctx.lineWidth = 3.6;
    ctx.strokeRect(inset, inset, w - inset * 2, h - inset * 2);
    for (const px of [pxL, pxR]) {
      ctx.fillStyle = accent;
      ctx.fillRect(px - 10, inset + 36, 20, h - (inset + 36) * 2);
      ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
      ctx.beginPath();
      ctx.moveTo(px - 4, inset + 42); ctx.lineTo(px - 4, h - inset - 42);
      ctx.moveTo(px + 4, inset + 42); ctx.lineTo(px + 4, h - inset - 42);
      ctx.stroke();
      ctx.fillStyle = secondary;
      ctx.fillRect(px - 16, inset + 26, 32, 10);
      ctx.fillRect(px - 16, h - inset - 36, 32, 10);
    }
    ctx.strokeStyle = secondary; ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(pxL + 16, inset + 31); ctx.lineTo(pxR - 16, inset + 31);
    ctx.moveTo(pxL + 16, h - inset - 31); ctx.lineTo(pxR - 16, h - inset - 31);
    ctx.stroke();
  } else if (style === 'jewel-cut-octagram') {
    // Potongan permata oktagram di sudut + garis tepi dalam berkilau
    const cut = 64;
    const traceCut = (ins, c) => {
      ctx.beginPath();
      ctx.moveTo(ins + c, ins); ctx.lineTo(w - ins - c, ins);
      ctx.lineTo(w - ins, ins + c); ctx.lineTo(w - ins, h - ins - c);
      ctx.lineTo(w - ins - c, h - ins); ctx.lineTo(ins + c, h - ins);
      ctx.lineTo(ins, h - ins - c); ctx.lineTo(ins, ins + c);
      ctx.closePath();
    };
    ctx.strokeStyle = framePaint; ctx.lineWidth = Math.max(8, lw * 0.56);
    traceCut(inset, cut); ctx.stroke();
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = secondary; ctx.lineWidth = 2.4;
    traceCut(inset + 14, cut - 6); ctx.stroke();
    ctx.strokeStyle = config.frameColor3 || '#fef08a'; ctx.lineWidth = 1.4;
    traceCut(inset + 22, cut - 10); ctx.stroke();
  }
  ctx.restore();

  drawFrameBlueprintOverlay(ctx, w, h, config, tpl, inset, lw);
  drawFrameTextureAndLighting(ctx, w, h, config, inset, lw, rad, secondary);
}

/**
 * Arsitektur Komposisi Bingkai 5-Dimensi (Parametrik) — memastikan setiap template dari 900 desain
 * memiliki siluet bingkai, ukiran sudut, tepi, mahkota puncak, & simetri yang benar-benar unik.
 */
function drawFrameBlueprintOverlay(ctx, w, h, config, tpl, inset = 38, lw = 18) {
  const bp = config.frameBlueprint !== undefined ? config.frameBlueprint : tpl?.frameBlueprint;
  if (!bp || typeof bp !== 'object') return;
  const accent = config.accentColor || tpl?.accentColor || '#1e3a8a';
  const secondary = config.secondaryColor || tpl?.secondaryColor || '#d97706';
  const c3 = config.frameColor3 || '#fef08a';
  const inner = inset + Math.max(16, Math.round(lw * 0.95));
  const iw = w - inner * 2;
  const ih = h - inner * 2;
  if (iw < 120 || ih < 120) return;

  ctx.save();

  // 1. Inner Contour Silhouette (8 distinct geometries)
  const contour = bp.innerContour || 'rect';
  ctx.strokeStyle = secondary;
  ctx.lineWidth = 1.8;
  ctx.globalAlpha = 0.82;
  if (contour === 'chamfered') {
    const ch = 46;
    ctx.beginPath();
    ctx.moveTo(inner + ch, inner); ctx.lineTo(w - inner - ch, inner);
    ctx.lineTo(w - inner, inner + ch); ctx.lineTo(w - inner, h - inner - ch);
    ctx.lineTo(w - inner - ch, h - inner); ctx.lineTo(inner + ch, h - inner);
    ctx.lineTo(inner, h - inner - ch); ctx.lineTo(inner, inner + ch);
    ctx.closePath(); ctx.stroke();
  } else if (contour === 'notched') {
    const n = 36;
    ctx.beginPath();
    ctx.moveTo(inner + n, inner); ctx.lineTo(w - inner - n, inner);
    ctx.arc(w - inner, inner, n, Math.PI, Math.PI / 2, true);
    ctx.lineTo(w - inner, h - inner - n);
    ctx.arc(w - inner, h - inner, n, -Math.PI / 2, Math.PI, true);
    ctx.lineTo(inner + n, h - inner);
    ctx.arc(inner, h - inner, n, 0, -Math.PI / 2, true);
    ctx.lineTo(inner, inner + n);
    ctx.arc(inner, inner, n, Math.PI / 2, 0, true);
    ctx.closePath(); ctx.stroke();
  } else if (contour === 'rounded-pill') {
    drawRoundedRect(ctx, inner, inner, iw, ih, 32);
    ctx.stroke();
  } else if (contour === 'double-inset') {
    ctx.strokeRect(inner, inner, iw, ih);
    ctx.strokeStyle = accent; ctx.lineWidth = 1.1;
    ctx.strokeRect(inner + 8, inner + 8, iw - 16, ih - 16);
  } else if (contour === 'arched-top') {
    ctx.beginPath();
    ctx.moveTo(inner, h - inner); ctx.lineTo(inner, inner + 42);
    ctx.quadraticCurveTo(w / 2, inner - 20, w - inner, inner + 42);
    ctx.lineTo(w - inner, h - inner); ctx.closePath(); ctx.stroke();
  } else if (contour === 'open-sides') {
    const seg = Math.min(260, iw * 0.24);
    ctx.lineWidth = 2.4;
    ctx.beginPath();
    ctx.moveTo(inner, inner); ctx.lineTo(inner + seg, inner);
    ctx.moveTo(w - inner - seg, inner); ctx.lineTo(w - inner, inner);
    ctx.moveTo(inner, h - inner); ctx.lineTo(inner + seg, h - inner);
    ctx.moveTo(w - inner - seg, h - inner); ctx.lineTo(w - inner, h - inner);
    ctx.stroke();
  } else if (contour === 'asymmetric-l') {
    ctx.lineWidth = 2.8;
    ctx.beginPath();
    ctx.moveTo(inner, inner + 180); ctx.lineTo(inner, inner); ctx.lineTo(inner + 260, inner);
    ctx.moveTo(w - inner, h - inner - 180); ctx.lineTo(w - inner, h - inner); ctx.lineTo(w - inner - 260, h - inner);
    ctx.stroke();
  } else if (contour === 'soft-arch-both') {
    ctx.beginPath();
    ctx.moveTo(inner, inner + 34); ctx.quadraticCurveTo(w / 2, inner - 14, w - inner, inner + 34);
    ctx.lineTo(w - inner, h - inner - 34); ctx.quadraticCurveTo(w / 2, h - inner + 14, inner, h - inner - 34);
    ctx.closePath(); ctx.stroke();
  } else if (contour === 'frame-in-frame') {
    drawRoundedRect(ctx, inner, inner, iw, ih, 18); ctx.stroke();
    ctx.strokeStyle = accent; ctx.lineWidth = 1.2;
    ctx.strokeRect(inner + 12, inner + 12, iw - 24, ih - 24);
  }

  // 2. Corner Sculptures (15 motifs x 4 symmetries)
  const motif = bp.cornerMotif || 'none';
  if (motif !== 'none') {
    const sym = bp.cornerMirror || 'all-4';
    const corners = sym === 'diag-tl-br'
      ? [[inner, inner, 1, 1], [w - inner, h - inner, -1, -1]]
      : (sym === 'diag-tr-bl'
        ? [[w - inner, inner, -1, 1], [inner, h - inner, 1, -1]]
        : (sym === 'top-bottom'
          ? [[inner, inner, 1, 1], [w - inner, inner, -1, 1]]
          : [[inner, inner, 1, 1], [w - inner, inner, -1, 1], [inner, h - inner, 1, -1], [w - inner, h - inner, -1, -1]]));

    for (const [ox, oy, sx, sy] of corners) {
      ctx.save();
      ctx.translate(ox, oy);
      ctx.scale(sx, sy);
      ctx.globalAlpha = 0.88;
      ctx.strokeStyle = secondary;
      ctx.fillStyle = accent;
      ctx.lineWidth = 2.2;

      if (motif === 'filigree-scroll') {
        ctx.beginPath();
        ctx.moveTo(0, 74); ctx.bezierCurveTo(6, 22, 22, 6, 74, 0);
        ctx.moveTo(14, 58); ctx.quadraticCurveTo(22, 22, 58, 14);
        ctx.stroke();
        ctx.fillStyle = secondary;
        ctx.beginPath(); ctx.arc(24, 24, 5, 0, Math.PI * 2); ctx.fill();
      } else if (motif === 'stepped-deco') {
        ctx.beginPath();
        ctx.moveTo(0, 76); ctx.lineTo(14, 76); ctx.lineTo(14, 46); ctx.lineTo(46, 46);
        ctx.lineTo(46, 14); ctx.lineTo(76, 14); ctx.lineTo(76, 0);
        ctx.stroke();
      } else if (motif === 'bevel-diamond') {
        ctx.beginPath(); ctx.moveTo(28, 8); ctx.lineTo(48, 28); ctx.lineTo(28, 48); ctx.lineTo(8, 28); ctx.closePath();
        ctx.fill(); ctx.stroke();
      } else if (motif === 'botanical-leaf') {
        ctx.fillStyle = secondary;
        for (const [ang, px, py] of [[0.35, 36, 14], [1.15, 14, 36], [0.75, 28, 28]]) {
          ctx.save(); ctx.translate(px, py); ctx.rotate(ang);
          ctx.beginPath(); ctx.ellipse(0, 0, 18, 6.5, 0, 0, Math.PI * 2); ctx.fill();
          ctx.restore();
        }
      } else if (motif === 'lotus-petal') {
        for (let k = 0; k < 5; k += 1) {
          ctx.save(); ctx.rotate(0.15 + k * 0.31);
          ctx.fillStyle = k % 2 === 0 ? accent : secondary;
          ctx.beginPath(); ctx.ellipse(38, 0, 22, 7, 0, 0, Math.PI * 2); ctx.fill();
          ctx.restore();
        }
      } else if (motif === 'hex-cluster') {
        const hex = (hx, hy, hr, col) => {
          ctx.fillStyle = col;
          ctx.beginPath();
          for (let i = 0; i < 6; i += 1) {
            const a = (i * Math.PI) / 3;
            const px = hx + Math.cos(a) * hr;
            const py = hy + Math.sin(a) * hr;
            if (i === 0) ctx.moveTo(px, py); else ctx.lineTo(px, py);
          }
          ctx.closePath(); ctx.fill();
        };
        hex(26, 26, 16, accent); hex(54, 18, 11, secondary); hex(18, 54, 11, c3);
      } else if (motif === 'diagonal-sash') {
        ctx.beginPath(); ctx.moveTo(0, 56); ctx.lineTo(56, 0); ctx.lineTo(74, 0); ctx.lineTo(0, 74); ctx.closePath();
        ctx.fill();
        ctx.fillStyle = secondary;
        ctx.beginPath(); ctx.moveTo(0, 82); ctx.lineTo(82, 0); ctx.lineTo(90, 0); ctx.lineTo(0, 90); ctx.closePath();
        ctx.fill();
      } else if (motif === 'curved-swoosh') {
        ctx.fillStyle = secondary;
        ctx.beginPath();
        ctx.moveTo(0, 0); ctx.lineTo(96, 0); ctx.quadraticCurveTo(26, 26, 0, 96); ctx.closePath();
        ctx.fill();
        ctx.fillStyle = accent;
        ctx.beginPath();
        ctx.moveTo(0, 0); ctx.lineTo(66, 0); ctx.quadraticCurveTo(18, 18, 0, 66); ctx.closePath();
        ctx.fill();
      } else if (motif === 'bracket-double') {
        ctx.lineWidth = 3.2; ctx.strokeStyle = accent;
        ctx.beginPath(); ctx.moveTo(0, 68); ctx.lineTo(0, 0); ctx.lineTo(68, 0); ctx.stroke();
        ctx.lineWidth = 1.6; ctx.strokeStyle = secondary;
        ctx.beginPath(); ctx.moveTo(12, 54); ctx.lineTo(12, 12); ctx.lineTo(54, 12); ctx.stroke();
      } else if (motif === 'starburst-fan') {
        ctx.strokeStyle = secondary; ctx.lineWidth = 1.8;
        for (let k = 0; k <= 6; k += 1) {
          const a = (k / 6) * (Math.PI / 2);
          ctx.beginPath(); ctx.moveTo(4, 4); ctx.lineTo(4 + Math.cos(a) * 66, 4 + Math.sin(a) * 66); ctx.stroke();
        }
      } else if (motif === 'arabesque-knot') {
        ctx.strokeStyle = secondary; ctx.lineWidth = 2;
        ctx.beginPath(); ctx.arc(28, 28, 20, 0, Math.PI * 2); ctx.stroke();
        ctx.beginPath(); ctx.rect(14, 14, 28, 28); ctx.stroke();
        ctx.save(); ctx.translate(28, 28); ctx.rotate(Math.PI / 4);
        ctx.strokeRect(-14, -14, 28, 28);
        ctx.restore();
      } else if (motif === 'origami-fold') {
        ctx.fillStyle = accent;
        ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(74, 0); ctx.lineTo(24, 24); ctx.closePath(); ctx.fill();
        ctx.fillStyle = secondary;
        ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(24, 24); ctx.lineTo(0, 74); ctx.closePath(); ctx.fill();
      } else if (motif === 'pearl-arc') {
        ctx.fillStyle = secondary;
        for (let k = 0; k <= 6; k += 1) {
          const a = (k / 6) * (Math.PI / 2);
          ctx.beginPath(); ctx.arc(8 + Math.cos(a) * 50, 8 + Math.sin(a) * 50, 3.8, 0, Math.PI * 2); ctx.fill();
        }
      } else if (motif === 'ribbon-tail') {
        ctx.fillStyle = accent;
        ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(84, 0); ctx.lineTo(68, 16); ctx.lineTo(84, 30); ctx.lineTo(0, 30); ctx.closePath(); ctx.fill();
      } else if (motif === 'crest-shield') {
        ctx.fillStyle = accent; ctx.strokeStyle = secondary; ctx.lineWidth = 2;
        ctx.beginPath();
        ctx.moveTo(10, 10); ctx.lineTo(44, 10); ctx.lineTo(44, 30);
        ctx.quadraticCurveTo(27, 48, 10, 30); ctx.closePath(); ctx.fill(); ctx.stroke();
      } else if (motif === 'wax-rosette') {
        ctx.fillStyle = accent;
        for (let k = 0; k < 8; k += 1) {
          const a = (k * Math.PI) / 4;
          ctx.beginPath(); ctx.arc(28 + Math.cos(a) * 14, 28 + Math.sin(a) * 14, 7, 0, Math.PI * 2); ctx.fill();
        }
        ctx.fillStyle = secondary;
        ctx.beginPath(); ctx.arc(28, 28, 11, 0, Math.PI * 2); ctx.fill();
      } else if (motif === 'nouveau-drop') {
        ctx.strokeStyle = secondary; ctx.lineWidth = 2.2;
        ctx.beginPath(); ctx.moveTo(4, 72); ctx.bezierCurveTo(10, 26, 26, 10, 72, 4); ctx.stroke();
        ctx.fillStyle = accent;
        ctx.beginPath(); ctx.ellipse(26, 26, 8, 15, -Math.PI / 4, 0, Math.PI * 2); ctx.fill();
      }
      ctx.restore();
    }
  }

  // 3. Edge / Perimeter Accents (11 distinct edge treatments)
  const edge = bp.edgeAccent || 'none';
  ctx.globalAlpha = 0.78;
  if (edge === 'double-hairline') {
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.2;
    ctx.strokeRect(inner + 5, inner + 5, iw - 10, ih - 10);
  } else if (edge === 'dotted-bead') {
    ctx.fillStyle = secondary;
    for (let x = inner + 90; x <= w - inner - 90; x += 28) {
      ctx.beginPath(); ctx.arc(x, inner + 6, 2.5, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(x, h - inner - 6, 2.5, 0, Math.PI * 2); ctx.fill();
    }
  } else if (edge === 'greek-key-mini') {
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
    for (let x = inner + 110; x <= w - inner - 130; x += 36) {
      for (const y of [inner + 4, h - inner - 14]) {
        ctx.strokeRect(x, y, 20, 10);
        ctx.strokeRect(x + 6, y + 3, 8, 4);
      }
    }
  } else if (edge === 'wave-crest') {
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.8;
    for (const y of [inner + 8, h - inner - 8]) {
      ctx.beginPath();
      for (let x = inner + 110; x <= w - inner - 110; x += 32) {
        ctx.moveTo(x, y); ctx.quadraticCurveTo(x + 16, y + (y < h / 2 ? 10 : -10), x + 32, y);
      }
      ctx.stroke();
    }
  } else if (edge === 'side-pillars') {
    ctx.fillStyle = accent;
    ctx.fillRect(inner + 8, h * 0.24, 5, h * 0.52);
    ctx.fillRect(w - inner - 13, h * 0.24, 5, h * 0.52);
  } else if (edge === 'top-bottom-bars') {
    ctx.fillStyle = accent;
    ctx.fillRect(w * 0.26, inner - 3, w * 0.48, 6);
    ctx.fillRect(w * 0.26, h - inner - 3, w * 0.48, 6);
  } else if (edge === 'center-medallions') {
    for (const [mx, my] of [[inner, h / 2], [w - inner, h / 2]]) {
      ctx.fillStyle = accent; ctx.strokeStyle = secondary; ctx.lineWidth = 2;
      ctx.beginPath(); ctx.arc(mx, my, 12, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
    }
  } else if (edge === 'dashed-gold') {
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.8;
    ctx.setLineDash([12, 8]);
    ctx.strokeRect(inner + 7, inner + 7, iw - 14, ih - 14);
    ctx.setLineDash([]);
  } else if (edge === 'diamond-chain') {
    ctx.fillStyle = secondary;
    for (let y = inner + 120; y <= h - inner - 120; y += 34) {
      for (const x of [inner + 8, w - inner - 8]) {
        ctx.beginPath(); ctx.moveTo(x, y - 6); ctx.lineTo(x + 5, y); ctx.lineTo(x, y + 6); ctx.lineTo(x - 5, y); ctx.closePath(); ctx.fill();
      }
    }
  } else if (edge === 'scallop-trim') {
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
    for (let x = inner + 120; x <= w - inner - 120; x += 26) {
      ctx.beginPath(); ctx.arc(x, inner + 2, 13, 0, Math.PI); ctx.stroke();
      ctx.beginPath(); ctx.arc(x, h - inner - 2, 13, Math.PI, 0); ctx.stroke();
    }
  } else if (edge === 'stepped-notch') {
    ctx.strokeStyle = accent; ctx.lineWidth = 2.4;
    ctx.beginPath();
    ctx.moveTo(w * 0.34, inner + 8); ctx.lineTo(w * 0.66, inner + 8);
    ctx.moveTo(w * 0.34, h - inner - 8); ctx.lineTo(w * 0.66, h - inner - 8);
    ctx.stroke();
  } else if (edge === 'woven-stitch') {
    ctx.strokeStyle = secondary; ctx.lineWidth = 1.6;
    ctx.setLineDash([4, 6]);
    ctx.strokeRect(inner + 10, inner + 10, iw - 20, ih - 20);
    ctx.setLineDash([]);
  } else if (edge === 'celestial-dots') {
    ctx.fillStyle = secondary;
    for (let x = inner + 140; x <= w - inner - 140; x += 64) {
      for (const y of [inner + 7, h - inner - 7]) {
        ctx.beginPath(); ctx.arc(x, y, 3.2, 0, Math.PI * 2); ctx.fill();
        ctx.beginPath(); ctx.arc(x + 12, y, 1.6, 0, Math.PI * 2); ctx.fill();
        ctx.beginPath(); ctx.arc(x - 12, y, 1.6, 0, Math.PI * 2); ctx.fill();
      }
    }
  }

  // 4. Header & Footer Crown Crest (9 sculptural crowns)
  const crest = bp.headerCrest || 'none';
  if (crest !== 'none') {
    ctx.globalAlpha = 0.88;
    for (const [cy, dir] of [[inner + 12, 1], [h - inner - 12, -1]]) {
      ctx.save();
      ctx.translate(w / 2, cy);
      ctx.scale(1, dir);
      ctx.fillStyle = secondary;
      ctx.strokeStyle = accent;
      ctx.lineWidth = 2;
      if (crest === 'fleuron-crown') {
        drawFleuronOrnament(ctx, 0, 6, 0.88, accent, secondary);
      } else if (crest === 'arch-halo') {
        ctx.beginPath(); ctx.arc(0, 14, 48, Math.PI * 1.12, Math.PI * 1.88); ctx.stroke();
        ctx.beginPath(); ctx.arc(0, -14, 5, 0, Math.PI * 2); ctx.fill();
      } else if (crest === 'ribbon-banner') {
        ctx.fillStyle = accent;
        ctx.beginPath(); ctx.moveTo(-78, -6); ctx.lineTo(78, -6); ctx.lineTo(66, 10); ctx.lineTo(-66, 10); ctx.closePath(); ctx.fill();
        ctx.strokeStyle = secondary; ctx.stroke();
      } else if (crest === 'diamond-star') {
        ctx.beginPath();
        ctx.moveTo(0, -12); ctx.lineTo(14, 2); ctx.lineTo(0, 16); ctx.lineTo(-14, 2); ctx.closePath();
        ctx.fill(); ctx.stroke();
        ctx.beginPath(); ctx.moveTo(-54, 2); ctx.lineTo(-18, 2); ctx.moveTo(18, 2); ctx.lineTo(54, 2); ctx.stroke();
      } else if (crest === 'laurel-arc') {
        for (const s of [-1, 1]) {
          for (let k = 0; k < 4; k += 1) {
            ctx.save(); ctx.translate(s * (18 + k * 14), 4 + k * 1.5); ctx.rotate(s * (-0.35 + k * 0.1));
            ctx.beginPath(); ctx.ellipse(0, 0, 9, 3.6, 0, 0, Math.PI * 2); ctx.fill();
            ctx.restore();
          }
        }
      } else if (crest === 'crescent-dome') {
        ctx.fillStyle = accent;
        ctx.beginPath(); ctx.arc(0, 4, 15, Math.PI, 0); ctx.closePath(); ctx.fill();
        ctx.strokeStyle = secondary; ctx.stroke();
      } else if (crest === 'geometric-chevron') {
        ctx.strokeStyle = secondary; ctx.lineWidth = 2.6;
        ctx.beginPath(); ctx.moveTo(-44, -2); ctx.lineTo(0, 12); ctx.lineTo(44, -2); ctx.stroke();
        ctx.strokeStyle = accent; ctx.lineWidth = 1.6;
        ctx.beginPath(); ctx.moveTo(-26, -4); ctx.lineTo(0, 5); ctx.lineTo(26, -4); ctx.stroke();
      } else if (crest === 'sun-emblem') {
        ctx.beginPath(); ctx.arc(0, 2, 9, 0, Math.PI * 2); ctx.fill();
        for (let k = 0; k < 8; k += 1) {
          const a = (k * Math.PI) / 4;
          ctx.beginPath(); ctx.moveTo(Math.cos(a) * 12, 2 + Math.sin(a) * 12); ctx.lineTo(Math.cos(a) * 20, 2 + Math.sin(a) * 20); ctx.stroke();
        }
      } else if (crest === 'shield-seal') {
        ctx.fillStyle = accent; ctx.strokeStyle = secondary;
        ctx.beginPath(); ctx.moveTo(-14, -8); ctx.lineTo(14, -8); ctx.lineTo(14, 4); ctx.quadraticCurveTo(0, 18, -14, 4); ctx.closePath();
        ctx.fill(); ctx.stroke();
      } else if (crest === 'olive-branch') {
        ctx.strokeStyle = accent; ctx.lineWidth = 1.8;
        ctx.beginPath(); ctx.moveTo(-58, 4); ctx.quadraticCurveTo(0, -4, 58, 4); ctx.stroke();
        ctx.fillStyle = secondary;
        for (const s of [-1, 1]) {
          for (let k = 1; k <= 3; k += 1) {
            ctx.beginPath(); ctx.ellipse(s * k * 16, 2, 7, 3, s * 0.3, 0, Math.PI * 2); ctx.fill();
          }
        }
      } else if (crest === 'crown-medallion') {
        ctx.fillStyle = accent; ctx.strokeStyle = secondary; ctx.lineWidth = 2;
        ctx.beginPath(); ctx.arc(0, 2, 13, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
        ctx.fillStyle = c3;
        ctx.beginPath(); ctx.arc(0, 2, 5, 0, Math.PI * 2); ctx.fill();
      }
      ctx.restore();
    }
  }

  ctx.restore();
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
    frameBlueprint: null,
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
  } else if (kind === 'bg-preset') {
    Object.assign(simCfg, item);
    simCfg.frameStyle = 'classic-double';
    simCfg.frameWidth = 10;
    simCfg.frameInset = 44;
    simCfg.frameOrnaments = false;
    simCfg.bgPatternOpacity = 18;
  } else if (kind === 'bg-pattern') {
    simCfg.bgMode = 'radial';
    simCfg.bgColor1 = '#fffdf7';
    simCfg.bgColor2 = '#fef3c7';
    simCfg.bgColor3 = '#fde68a';
    simCfg.bgPattern = item.id;
    simCfg.bgPatternOpacity = 32;
    simCfg.frameStyle = 'classic-double';
    simCfg.frameWidth = 8;
    simCfg.frameInset = 38;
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
  const patternColor = config.bgPatternColor || secondary;
  if (chosenPattern === 'auto') {
    if (['piagam-emas-klasik', 'classic-emerald', 'prestasi-gold', 'tahfidz-islami', 'crimson-nusantara'].includes(config.templateId)) {
      drawGuillocheRosette(ctx, w / 2, h / 2 + 10, 340, patternColor);
    }
  } else {
    drawBackgroundPattern(ctx, w, h, chosenPattern, patternColor, config.bgPatternOpacity ?? 10);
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

function drawSafeMarginOverlay(ctx, W, H) {
  const bleedPad = Math.round(Math.min(W, H) * 0.014);
  const safePad = Math.round(Math.min(W, H) * 0.036);
  ctx.save();
  // Bleed / Trim edge warning guide
  ctx.strokeStyle = 'rgba(239, 68, 68, 0.5)';
  ctx.lineWidth = 1.5;
  ctx.setLineDash([7, 5]);
  ctx.strokeRect(bleedPad, bleedPad, W - bleedPad * 2, H - bleedPad * 2);

  // Safe print margin guide
  ctx.strokeStyle = 'rgba(16, 185, 129, 0.72)';
  ctx.lineWidth = 1.8;
  ctx.setLineDash([10, 6]);
  ctx.strokeRect(safePad, safePad, W - safePad * 2, H - safePad * 2);

  // Corner pill label
  ctx.setLineDash([]);
  ctx.fillStyle = 'rgba(16, 185, 129, 0.9)';
  drawRoundedRect(ctx, safePad + 8, safePad + 8, 178, 22, 5);
  ctx.fill();
  ctx.fillStyle = '#ffffff';
  ctx.font = '700 11px "Montserrat", sans-serif';
  ctx.textAlign = 'left';
  ctx.textBaseline = 'middle';
  ctx.fillText('AREA AMAN CETAK (SAFE)', safePad + 16, safePad + 19);
  ctx.restore();
}

export async function renderCertificateBackPageToCanvas(canvas, config, item, schoolProfile, options = {}) {
  if (!canvas) return [];
  const { W, H } = getDocDimensions(config);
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
    const isDark = Boolean(config.isDark || tpl?.isDark);
    const bp = { ...createDefaultBackPageConfig(), ...(config.backPage || {}) };
    const rows = Array.isArray(bp.rows) ? bp.rows : [];
    const summary = computeBackPageSummary(rows);

    if (config.templateId === 'custom-bg' && config.customBgDataUrl) {
      const bgImg = await loadCanvasImage(config.customBgDataUrl);
      if (bgImg) ctx.drawImage(bgImg, 0, 0, W, H);
      else drawTemplateBackdrop(ctx, W, H, config);
    } else {
      drawTemplateBackdrop(ctx, W, H, config);
    }

    const padX = Math.round(W * 0.085);
    const padY = Math.round(H * 0.085);
    const innerW = W - padX * 2;
    const accent = config.accentColor || tpl.accentColor || '#1e3a8a';
    const textMain = isDark ? '#f8fafc' : (config.textColor || '#1e293b');
    const textMuted = isDark ? '#cbd5e1' : '#475569';
    const tableBg = isDark ? 'rgba(15, 23, 42, 0.65)' : 'rgba(255, 255, 255, 0.92)';
    const altRowBg = isDark ? 'rgba(255, 255, 255, 0.05)' : 'rgba(241, 245, 249, 0.78)';
    const borderCol = isDark ? 'rgba(255, 255, 255, 0.22)' : 'rgba(148, 163, 184, 0.45)';

    let curY = padY + 14;
    const scaleBase = Math.min(W, H) / 1240;

    // Header Transkrip
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    if (bp.showHeader !== false) {
      ctx.fillStyle = isDark ? (config.secondaryColor || '#fde047') : accent;
      ctx.font = `700 ${Math.round(32 * scaleBase)}px "Montserrat", sans-serif`;
      ctx.fillText(String(bp.title || 'TRANSKRIP NILAI & MATERI KEGIATAN').toUpperCase(), W / 2, curY);
      curY += Math.round(36 * scaleBase);

      if (bp.subtitle) {
        ctx.fillStyle = textMuted;
        ctx.font = `500 ${Math.round(18 * scaleBase)}px "Montserrat", sans-serif`;
        ctx.fillText(String(bp.subtitle), W / 2, curY);
        curY += Math.round(28 * scaleBase);
      }

      // Garis pemisah tipis
      ctx.strokeStyle = config.secondaryColor || '#d97706';
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(W / 2 - Math.min(280, innerW * 0.3), curY);
      ctx.lineTo(W / 2 + Math.min(280, innerW * 0.3), curY);
      ctx.stroke();
      curY += Math.round(26 * scaleBase);
    }

    // Identitas Peserta Ringkas
    const recName = String(item?.recipientName || config.recipientName || '-').trim();
    const recNo = String(item?.nomorSertifikat || config.nomorSertifikat || '-').trim();
    const eventNm = String(config.eventName || '-').trim();
    ctx.textAlign = 'left';
    ctx.fillStyle = textMain;
    ctx.font = `600 ${Math.round(17 * scaleBase)}px "Montserrat", sans-serif`;
    ctx.fillText(`Nama Peserta : ${recName}`, padX, curY);
    ctx.textAlign = 'right';
    ctx.fillStyle = textMuted;
    ctx.font = `500 ${Math.round(15 * scaleBase)}px "Montserrat", sans-serif`;
    ctx.fillText(`No. Sertifikat : ${recNo}`, W - padX, curY);
    curY += Math.round(26 * scaleBase);

    ctx.textAlign = 'left';
    ctx.fillStyle = textMuted;
    ctx.font = `500 ${Math.round(15 * scaleBase)}px "Montserrat", sans-serif`;
    ctx.fillText(`Kegiatan : ${eventNm}`, padX, curY);
    curY += Math.round(26 * scaleBase);

    // Tabel Transkrip Nilai / Materi / JP
    const colNoW = Math.round(innerW * 0.07);
    const colJpW = Math.round(innerW * 0.12);
    const colNilaiW = Math.round(innerW * 0.13);
    const colPredW = Math.round(innerW * 0.22);
    const colMatW = innerW - colNoW - colJpW - colNilaiW - colPredW;

    const headH = Math.round(42 * scaleBase);
    const rowH = Math.round(Math.max(30, Math.min(44, (H * 0.42) / Math.max(4, rows.length + 1))) * scaleBase);
    const fontRow = Math.round(Math.max(13, Math.min(16, 15.5 * scaleBase)));

    // Header Row
    ctx.fillStyle = accent;
    drawRoundedRect(ctx, padX, curY, innerW, headH, 6);
    ctx.fill();
    ctx.fillStyle = '#ffffff';
    ctx.font = `700 ${fontRow}px "Montserrat", sans-serif`;
    ctx.textBaseline = 'middle';
    const hy = curY + headH / 2;
    ctx.textAlign = 'center';
    ctx.fillText('No', padX + colNoW / 2, hy);
    ctx.textAlign = 'left';
    ctx.fillText('Materi / Kompetensi', padX + colNoW + 14, hy);
    ctx.textAlign = 'center';
    ctx.fillText('JP', padX + colNoW + colMatW + colJpW / 2, hy);
    ctx.fillText('Nilai', padX + colNoW + colMatW + colJpW + colNilaiW / 2, hy);
    ctx.fillText('Predikat', padX + colNoW + colMatW + colJpW + colNilaiW + colPredW / 2, hy);
    curY += headH;

    // Data Rows
    const maxVisibleRows = Math.min(rows.length, 14);
    for (let i = 0; i < maxVisibleRows; i += 1) {
      const r = rows[i] || {};
      ctx.fillStyle = i % 2 === 1 ? altRowBg : tableBg;
      ctx.fillRect(padX, curY, innerW, rowH);
      ctx.strokeStyle = borderCol;
      ctx.lineWidth = 1;
      ctx.strokeRect(padX, curY, innerW, rowH);

      const ry = curY + rowH / 2;
      ctx.fillStyle = textMain;
      ctx.font = `500 ${fontRow}px "Montserrat", sans-serif`;
      ctx.textAlign = 'center';
      ctx.fillText(String(i + 1), padX + colNoW / 2, ry);

      ctx.textAlign = 'left';
      const matText = String(r.materi || '-').slice(0, 72);
      ctx.fillText(matText, padX + colNoW + 14, ry);

      ctx.textAlign = 'center';
      ctx.fillText(String(r.jp || '-'), padX + colNoW + colMatW + colJpW / 2, ry);
      ctx.font = `700 ${fontRow}px "Montserrat", sans-serif`;
      ctx.fillText(String(r.nilai || '-'), padX + colNoW + colMatW + colJpW + colNilaiW / 2, ry);
      ctx.font = `500 ${fontRow}px "Montserrat", sans-serif`;
      ctx.fillText(String(r.predikat || '-').slice(0, 24), padX + colNoW + colMatW + colJpW + colNilaiW + colPredW / 2, ry);

      curY += rowH;
    }

    // Summary Row (Total JP & Rata-rata)
    if (bp.showSummaryRow !== false) {
      ctx.fillStyle = isDark ? 'rgba(255, 255, 255, 0.12)' : '#eff6ff';
      ctx.fillRect(padX, curY, innerW, headH);
      ctx.strokeStyle = accent;
      ctx.lineWidth = 1.4;
      ctx.strokeRect(padX, curY, innerW, headH);

      const sy = curY + headH / 2;
      ctx.fillStyle = isDark ? '#ffffff' : accent;
      ctx.font = `700 ${fontRow}px "Montserrat", sans-serif`;
      ctx.textAlign = 'left';
      ctx.fillText(`TOTAL / RATA-RATA (${summary.rowCount} Materi)`, padX + colNoW + 14, sy);
      ctx.textAlign = 'center';
      ctx.fillText(summary.totalJp > 0 ? `${summary.totalJp} JP` : '-', padX + colNoW + colMatW + colJpW / 2, sy);
      ctx.fillText(summary.avgScore !== null ? String(summary.avgScore) : '-', padX + colNoW + colMatW + colJpW + colNilaiW / 2, sy);
      ctx.fillText(summary.overallGrade, padX + colNoW + colMatW + colJpW + colNilaiW + colPredW / 2, sy);
      curY += headH + Math.round(18 * scaleBase);
    }

    // Catatan Kaki
    if (bp.notes) {
      ctx.textAlign = 'left';
      ctx.fillStyle = textMuted;
      ctx.font = `italic ${Math.round(13.5 * scaleBase)}px "Montserrat", sans-serif`;
      ctx.fillText(String(bp.notes), padX, curY);
      curY += Math.round(28 * scaleBase);
    }

    // Tanda Tangan Halaman Belakang
    if (bp.showSignature !== false) {
      const sigX = W - padX - Math.round(innerW * 0.22);
      const sigTopY = Math.max(curY + 12, H - padY - Math.round(165 * scaleBase));
      ctx.textAlign = 'center';
      ctx.fillStyle = textMain;
      ctx.font = `500 ${Math.round(15 * scaleBase)}px "Montserrat", sans-serif`;
      ctx.fillText(String(config.eventDatePlace || ''), sigX, sigTopY);
      ctx.fillText(String(config.signerTitle || 'Kepala Sekolah'), sigX, sigTopY + Math.round(22 * scaleBase));

      if (config.showSignatureImage !== false) {
        const sigSrc = config.signerRole === 'tata_usaha'
          ? (schoolProfile?.adminFinanceSignatureImage || '')
          : (schoolProfile?.principalSignatureImage || '');
        if (sigSrc) {
          const sImg = await loadCanvasImage(sigSrc);
          if (sImg) {
            const sh = Math.round(70 * scaleBase);
            const sw = Math.min(Math.round(180 * scaleBase), sh * ((sImg.naturalWidth || 200) / Math.max(1, sImg.naturalHeight || 90)));
            ctx.drawImage(sImg, sigX - sw / 2, sigTopY + Math.round(30 * scaleBase), sw, sh);
          }
        }
      }

      ctx.font = `700 ${Math.round(16 * scaleBase)}px "Montserrat", sans-serif`;
      ctx.fillText(String(config.signerName || ''), sigX, sigTopY + Math.round(115 * scaleBase));
      if (config.signerNip && config.signerNip !== '-') {
        ctx.fillStyle = textMuted;
        ctx.font = `500 ${Math.round(13 * scaleBase)}px "Montserrat", sans-serif`;
        ctx.fillText(`NIP/NIY. ${config.signerNip}`, sigX, sigTopY + Math.round(135 * scaleBase));
      }
    }

    if (options.interactive && options.showSafeMargin && !options.previewMode) {
      drawSafeMarginOverlay(ctx, W, H);
    }
    return [];
  } finally {
    ctx.restore();
  }
}

export async function renderCertificateToCanvas(canvas, config, item, schoolProfile, options = {}) {
  if (!canvas) return [];
  const { W, H } = getDocDimensions(config);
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
  // Pastikan elemen terpisah (tidak tergabung di headerOrg / signatureBlock) saat merender proyek lama
  if (config.elements?.headerOrg || config.elements?.signatureBlock || !config.elements?.headerFoundation || !config.elements?.sigName) {
    migrateLegacyGroupedElements(config, schoolProfile);
  }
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

  // Layer Belakang Teks (behindText: true — Watermark SVG kustom AI, sudut geometris, panel editorial)
  const behindItems = [];
  for (const sh of (Array.isArray(config.customShapes) ? config.customShapes : [])) {
    if (sh && sh.visible !== false && sh.behindText) behindItems.push({ kind: 'shape', obj: sh });
  }
  for (const vp of (Array.isArray(config.customPaths) ? config.customPaths : [])) {
    if (vp && vp.visible !== false && vp.behindText) behindItems.push({ kind: 'path', obj: vp });
  }
  for (const ci of (Array.isArray(config.customImages) ? config.customImages : [])) {
    if (ci && ci.visible !== false && ci.src && ci.behindText) behindItems.push({ kind: 'image', obj: ci });
  }
  for (const entry of behindItems) {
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
    }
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

  // Optional Print Safe Margin & Bleed Overlay (Editor only, never exported)
  if (options.interactive && options.showSafeMargin && !options.previewMode) {
    drawSafeMarginOverlay(ctx, W, H);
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

  const drawTextElement = (elId, text, fallbackMeta = {}, overrideMeta = null) => {
    const meta = { ...fallbackMeta, ...(elements[elId] || {}), ...(overrideMeta || {}) };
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

    const wrapFactor = Number(meta.maxWidthPct) > 0
      ? Math.max(0.35, Math.min(0.92, Number(meta.maxWidthPct) / 100))
      : (elId === 'bodyText' ? 0.68 : 0.84);
    const safeWrapW = Math.max(260, Math.round(W * wrapFactor));
    const lines = getWrappedLines(ctx, text, safeWrapW);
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

  // Header Instansi (3 elemen teks terpisah & bebas diedit satu per satu: Yayasan, Nama Sekolah, Alamat)
  const foundationVal = String(
    config.foundationText !== undefined
      ? config.foundationText
      : (schoolProfile?.foundation || 'YAYASAN NUNUK KARTINI AL-IRSYAD').toUpperCase()
  );
  const schoolNameVal = String(
    config.schoolNameText !== undefined
      ? config.schoolNameText
      : (schoolProfile?.schoolName || 'SMP & SMK IT AL-HAWARI').toUpperCase()
  );
  const schoolAddrVal = String(
    config.schoolAddressText !== undefined
      ? config.schoolAddressText
      : (schoolProfile?.address ? `${schoolProfile.address}, ${schoolProfile.city || ''}` : 'Garut, Jawa Barat')
  );
  drawTextElement('headerFoundation', foundationVal);
  drawTextElement('headerSchool', schoolNameVal);
  drawTextElement('headerAddress', schoolAddrVal);

  drawTextElement('title', String(config.title || 'PIAGAM PENGHARGAAN').toUpperCase());
  const nomorVal = String(item?.nomorSertifikat || config.nomorSertifikat || '').trim();
  if (nomorVal) drawTextElement('nomor', `Nomor: ${nomorVal}`);
  drawTextElement('subtitle', config.subtitle);

  const nameMeta = elements.recipientName || {};
  let nameAutoFitInfo = { fitted: false, fontSize: Number(nameMeta.fontSize) || 78, baseFontSize: Number(nameMeta.fontSize) || 78 };
  if (nameMeta.visible !== false) {
    const recName = String(item?.recipientName || config.recipientName || '').trim();
    const baseNameSize = Number(nameMeta.fontSize) || 78;
    let fittedNameSize = baseNameSize;
    if (config.autoFitLongName !== false && recName) {
      const fitRes = computeAutoFitFontSize({
        text: recName,
        baseFontSize: baseNameSize,
        maxWidthPx: Math.max(280, W - Math.round(W * 0.16)),
        minFontSize: 22,
        minScale: 0.4,
        measureWidthFn: (sz) => {
          ctx.save();
          ctx.font = buildFontString({ ...nameMeta, fontSize: sz }, tpl.nameFont);
          if (nameMeta.letterSpacing && 'letterSpacing' in ctx) {
            ctx.letterSpacing = `${Number(nameMeta.letterSpacing)}px`;
          }
          const w = ctx.measureText(recName).width;
          ctx.restore();
          return w;
        }
      });
      fittedNameSize = fitRes.fontSize;
      nameAutoFitInfo = { fitted: fitRes.fitted, fontSize: fittedNameSize, baseFontSize: baseNameSize };
    }
    drawTextElement('recipientName', recName, {}, { fontSize: fittedNameSize });
    const nx = ((Number(nameMeta.xPct) || 50) / 100) * W;
    const ny = ((Number(nameMeta.yPct) || 53.5) / 100) * H;
    ctx.save();
    ctx.font = buildFontString({ ...nameMeta, fontSize: fittedNameSize }, tpl.nameFont);
    const lineW = Math.min(W - 300, Math.max(380, ctx.measureText(recName).width + 80));
    ctx.strokeStyle = config.secondaryColor || '#d97706';
    ctx.lineWidth = 2.5;
    ctx.beginPath(); ctx.moveTo(nx - lineW / 2, ny + fittedNameSize * 0.56); ctx.lineTo(nx + lineW / 2, ny + fittedNameSize * 0.56); ctx.stroke();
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
        const rSize = Number(rMeta.fontSize) || 28;
        const basePillFont = Math.round(rSize * 0.78);
        const pillFit = computeAutoFitFontSize({
          text: roleText,
          baseFontSize: basePillFont,
          maxWidthPx: 680,
          minFontSize: 15,
          minScale: 0.55,
          measureWidthFn: (sz) => {
            ctx.save();
            ctx.font = `800 ${sz}px "Montserrat", sans-serif`;
            const w = ctx.measureText(roleText).width;
            ctx.restore();
            return w;
          }
        });
        ctx.save();
        ctx.font = `800 ${pillFit.fontSize}px "Montserrat", sans-serif`;
        if ('letterSpacing' in ctx) ctx.letterSpacing = '2px';
        const bw = Math.min(760, Math.max(260, ctx.measureText(roleText).width + 92));
        const bh = Math.round(rSize * 1.24) + 18;
        ctx.shadowColor = 'rgba(15, 23, 42, 0.14)';
        ctx.shadowBlur = 12;
        ctx.shadowOffsetY = 4;
        ctx.fillStyle = config.accentColor || tpl.accentColor;
        drawRoundedRect(ctx, rx - bw / 2, ry - bh / 2, bw, bh, bh / 2);
        ctx.fill();
        ctx.shadowColor = 'transparent';
        ctx.shadowBlur = 0;
        ctx.shadowOffsetY = 0;
        ctx.strokeStyle = 'rgba(255, 255, 255, 0.42)';
        ctx.lineWidth = 2;
        drawRoundedRect(ctx, rx - bw / 2 + 5, ry - bh / 2 + 5, bw - 10, bh - 10, (bh - 10) / 2);
        ctx.stroke();
        ctx.fillStyle = '#ffffff';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(roleText, rx, ry + 1);
        ctx.restore();
        hitBoxes.push({ id: 'roleBadge', x: rx - bw / 2 - 6, y: ry - bh / 2 - 6, w: bw + 12, h: bh + 12 });
      }
    } else {
      drawTextElement('roleBadge', roleText);
    }
  }

  const hasCustomClassField = (Array.isArray(config.customTexts) ? config.customTexts : []).some(
    ct => ct && ct.visible !== false && /\{\{\s*(kelas|asal|keterangan)\s*\}\}/i.test(String(ct.text || ''))
  );
  const extraLine = String(item?.extraInfo || '').trim();
  const bodyDisplay = extraLine && !hasCustomClassField && !String(item?.bodyText || '').includes(extraLine)
    ? `${extraLine}\n${item?.bodyText ?? config.bodyText ?? ''}`
    : (item?.bodyText ?? config.bodyText ?? '');
  drawTextElement('bodyText', bodyDisplay);

  // Blok Tanda Tangan (5 elemen terpisah & bebas diedit satu per satu: Tanggal, Jabatan, Gambar TTD, Nama, NIP)
  drawTextElement('sigDate', String(config.eventDatePlace || ''));
  drawTextElement('sigTitle', String(config.signerTitle || 'Kepala Sekolah'));
  const sigImgMeta = elements.sigImage || { id: 'sigImage', xPct: 62, yPct: 84.8, sizePx: 165, visible: true };
  if (config.showSignatureImage !== false && sigImgMeta.visible !== false) {
    const sigSrc = config.signerRole === 'tata_usaha'
      ? (schoolProfile?.adminFinanceSignatureImage || '')
      : (schoolProfile?.principalSignatureImage || '');
    if (sigSrc) {
      const sigImg = await loadCanvasImage(sigSrc);
      if (sigImg) {
        const targetW = Math.max(60, Math.min(420, Number(sigImgMeta.sizePx) || 165));
        const ratio = Math.min(targetW / Math.max(1, sigImg.width), (targetW * 0.5) / Math.max(1, sigImg.height));
        const dw = sigImg.width * ratio;
        const dh = sigImg.height * ratio;
        const cx = ((Number(sigImgMeta.xPct) || 62) / 100) * W;
        const cy = ((Number(sigImgMeta.yPct) || 84.8) / 100) * H;
        const rotRad = ((Number(sigImgMeta.rotationDeg) || 0) * Math.PI) / 180;
        ctx.save();
        ctx.globalAlpha = Number.isFinite(Number(sigImgMeta.opacity)) ? Number(sigImgMeta.opacity) : 1;
        ctx.translate(cx, cy);
        if (rotRad) ctx.rotate(rotRad);
        ctx.scale(sigImgMeta.flipX ? -1 : 1, sigImgMeta.flipY ? -1 : 1);
        ctx.drawImage(sigImg, -dw / 2, -dh / 2, dw, dh);
        ctx.restore();
        hitBoxes.push({ id: 'sigImage', x: cx - dw / 2 - 6, y: cy - dh / 2 - 6, w: dw + 12, h: dh + 12 });
      }
    }
  }
  const sNameVal = String(config.signerName || schoolProfile?.principalName || '');
  drawTextElement('sigName', sNameVal);
  const nipVal = String(config.signerNip || '').trim();
  if (nipVal && nipVal !== '-') {
    drawTextElement('sigNip', /^NIP\b/i.test(nipVal) ? nipVal : `NIP. ${nipVal}`);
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
    if (sh && sh.visible !== false && !sh.behindText) customRenderList.push({ kind: 'shape', obj: sh });
  }
  for (const vp of (Array.isArray(config.customPaths) ? config.customPaths : [])) {
    if (vp && vp.visible !== false && !vp.behindText) customRenderList.push({ kind: 'path', obj: vp });
  }
  for (const ci of (Array.isArray(config.customImages) ? config.customImages : [])) {
    if (ci && ci.visible !== false && ci.src && !ci.behindText) customRenderList.push({ kind: 'image', obj: ci });
  }
  for (const ct of (Array.isArray(config.customTexts) ? config.customTexts : [])) {
    if (ct && ct.visible !== false && String(ct.text || '').trim()) customRenderList.push({ kind: 'text', obj: ct });
  }
  const layerOrder = ensureLayerOrder(config);
  const zRank = new Map(layerOrder.map((id, idx) => [id, idx]));
  customRenderList.sort((a, b) => (zRank.get(a.obj.id) ?? 999) - (zRank.get(b.obj.id) ?? 999));

  const resolveCustomPlaceholderText = (rawText = '') => {
    const rec = String(item?.recipientName || config.recipientName || '').trim();
    const role = String(item?.roleBadge ?? config.roleBadge ?? '').trim();
    const extra = String(item?.extraInfo || '').trim();
    const num = String(item?.nomorSertifikat || config.nomorSertifikat || '').trim();
    return String(rawText || '')
      .replace(/\{\{\s*nama\s*\}\}/gi, rec)
      .replace(/\{\{\s*(predikat|peringkat|peran)\s*\}\}/gi, role)
      .replace(/\{\{\s*(kelas|asal|keterangan)\s*\}\}/gi, extra)
      .replace(/\{\{\s*nomor\s*\}\}/gi, num)
      .trim();
  };

  for (const entry of customRenderList) {
    if (entry.kind === 'shape') {
      const box = drawShapeGeometry(ctx, entry.obj, W, H);
      if (box) hitBoxes.push(box);
    } else if (entry.kind === 'path') {
      const box = drawVectorPathGeometry(ctx, entry.obj);
      if (box) hitBoxes.push(box);
    } else if (entry.kind === 'image') {
      let imgSrc = entry.obj.src;
      if (entry.obj.rankDynamicMedal) {
        const rTxt = String(item?.roleBadge ?? config.roleBadge ?? '').toUpperCase();
        const isRank2 = /\b(2|II|KEDUA)\b/.test(rTxt);
        const isRank3 = /\b(3|III|KETIGA)\b/.test(rTxt);
        const tier = isRank2 ? 'silver' : (isRank3 ? 'bronze' : 'gold');
        const num = isRank2 ? '2' : (isRank3 ? '3' : (/\b(1|I|PERTAMA)\b/.test(rTxt) ? '1' : ''));
        imgSrc = buildRankMedalSvgDataUrl({
          tier,
          ribbonPrimary: entry.obj.medalRibbonPrimary || config.accentColor || '#881337',
          ribbonSecondary: entry.obj.medalRibbonSecondary || config.secondaryColor || '#ea580c',
          rankNumber: num
        });
      }
      const cImg = await loadCanvasImage(imgSrc);
      if (!cImg) continue;
      const box = drawImageObjectOnCanvas(ctx, entry.obj, cImg, W, H);
      if (box) hitBoxes.push(box);
    } else if (entry.kind === 'text') {
      const ct = entry.obj;
      const resolvedCtText = resolveCustomPlaceholderText(ct.text);
      if (!resolvedCtText) continue;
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
      drawStyledTextLine(ctx, resolvedCtText, 0, 0, cFontSize, ct, config);
      const mw = Math.max(60, ctx.measureText(resolvedCtText).width);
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
  hitBoxes.autoFitInfo = nameAutoFitInfo;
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
function loadCustomTemplates() {
  try {
    const raw = localStorage.getItem(CERT_CUSTOM_TPLS_KEY);
    const arr = raw ? JSON.parse(raw) : [];
    return Array.isArray(arr) ? arr : [];
  } catch { return []; }
}
function saveCustomTemplates(list) {
  try { localStorage.setItem(CERT_CUSTOM_TPLS_KEY, JSON.stringify((list || []).slice(0, 40))); } catch {}
}

/**
 * Portal CertiPro 3-Layar Fullscreen (Galeri Template, Preview Sertifikat, & Editor 3-Panel Canva-Style)
 */
export function renderCertificatesPortal(container, { onExitToWord = null, onExitToHub = null } = {}) {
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
        }
        const hydrated = {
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
          backPage: { ...createDefaultBackPageConfig(), ...(saved.backPage || {}) },
          nomorSertifikat: saved.nomorSertifikat || def.nomorSertifikat
        };
        return migrateLegacyGroupedElements(hydrated, baseSchool);
      }
    } catch {}
    return def;
  })();

  // Auto-muat font kustom yang pernah diunggah user (persisted di localStorage)
  loadCustomFontsList().forEach(f => { void registerCustomFontFace(f); });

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
  let editorMode = 'studio'; // 'studio' | 'ai'
  let aiPaneOpen = true;
  let aiChatMessages = [];
  let aiComposerMode = 'auto'; // 'auto' | 'scratch' | 'edit' | 'batch'
  let aiSelectedApiId = ''; // '' | '__local__' | apiId
  let aiSending = false;
  let aiProgressText = 'Merancang desain di kanvas...';
  let activeCategory = 'Semua';
  let searchQuery = '';
  let sortMode = 'pro-warm';
  let galleryLimit = 24;
  let galleryRenderGen = 0;
  let previewTemplateId = config.templateId || CERTIFICATE_TEMPLATES[0].id;
  let previewZoom = 100;
  let editorZoom = 100;
  let showGrid = false;
  let showSafeMargin = false;
  let showRuler = true;
  let activeCertSide = 'front'; // 'front' | 'back'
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
  let assetSearchQuery = '';
  let framePopupOpen = false;
  let framePopupTab = 'preset'; // 'preset' | 'style' | 'finish' | 'texture' | 'bg-preset' | 'bg-pattern'
  let framePresetCategory = 'Semua';
  let bgPresetCategory = 'Semua';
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
  let batchPagesGridOpen = false;
  let batchPagesFilter = '';
  let batchPagesRenderGen = 0;

  // Transaction-Based History Manager (1 drag = 1 entry, 1 resize = 1 entry, 1 rotate = 1 entry)
  const historyMgr = createHistoryManager(60);
  const snapshotConfigState = () => JSON.stringify({
    templateId: config.templateId,
    paperSize: config.paperSize || 'A4',
    orientation: config.orientation || 'landscape',
    accentColor: config.accentColor,
    secondaryColor: config.secondaryColor,
    textColor: config.textColor,
    rolePillStyle: Boolean(config.rolePillStyle),
    showQr: Boolean(config.showQr),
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
    bgPatternColor: config.bgPatternColor,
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
    frameBlueprint: config.frameBlueprint ?? null,
    foundationText: config.foundationText,
    schoolNameText: config.schoolNameText,
    schoolAddressText: config.schoolAddressText,
    title: config.title,
    subtitle: config.subtitle,
    recipientName: config.recipientName,
    preRoleText: config.preRoleText,
    roleBadge: config.roleBadge,
    bodyText: config.bodyText,
    nomorSertifikat: config.nomorSertifikat,
    eventDatePlace: config.eventDatePlace,
    signerTitle: config.signerTitle,
    signerName: config.signerName,
    signerNip: config.signerNip,
    backPage: config.backPage || null,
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
  let activeProjectId = null;
  let lastSavedTimeLabel = '';
  let autoSaveTimer = null;
  let layerSearchQuery = '';

  const formatShortClock = (d = new Date()) =>
    `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;

  const updateAutoSavePill = (text, saving = false) => {
    const pill = container.querySelector('#cpro-autosave-pill');
    if (!pill) return;
    pill.textContent = text;
    pill.classList.toggle('is-saving', Boolean(saving));
  };

  const getAllTemplatesCombined = () => [...loadCustomTemplates(), ...CERTIFICATE_TEMPLATES];
  const resolveTemplateEntryById = (tplId) => {
    const customHit = loadCustomTemplates().find(t => t.id === tplId);
    return customHit || getCertificateTemplateById(tplId);
  };

  const persistConfig = () => {
    try {
      const { customBgDataUrl, customLogoLeftUrl, customLogoRightUrl, ...rest } = config;
      localStorage.setItem(CERT_PREFS_KEY, JSON.stringify(rest));
      lastSavedTimeLabel = `Tersimpan · ${formatShortClock()}`;
      updateAutoSavePill('Menyimpan...', true);
      clearTimeout(autoSaveTimer);
      autoSaveTimer = setTimeout(() => {
        // Jika sedang membuka proyek tersimpan, sinkronkan proyek secara otomatis (auto-save)
        if (activeProjectId) {
          const projects = loadSavedProjects();
          const idx = projects.findIndex(p => p.id === activeProjectId);
          if (idx >= 0) {
            const { customBgDataUrl: _b, customLogoLeftUrl: _l, customLogoRightUrl: _r, ...cleanCfg } = config;
            projects[idx] = {
              ...projects[idx],
              templateId: config.templateId,
              updatedAt: new Date().toISOString(),
              config: cleanCfg
            };
            saveProjectsList(projects);
          }
        }
        updateAutoSavePill(lastSavedTimeLabel, false);
      }, 650);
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
    const entry = resolveTemplateEntryById(tplId);
    if (entry?.isCustomTemplate && entry?.config) {
      const cloned = JSON.parse(JSON.stringify(entry.config));
      config = {
        ...config,
        ...cloned,
        showQr: false
      };
      migrateLegacyGroupedElements(config, getActiveUnitSchool());
      ensureLayerOrder(config);
      activeProjectId = null;
      persistConfig();
      return;
    }
    config = buildConfigFromTemplate(config, entry, { applySampleCopy: false });
    activeProjectId = null;
    persistConfig();
  };

  const CONFIG_KEY_BY_EL_ID = {
    headerFoundation: 'foundationText',
    headerSchool: 'schoolNameText',
    headerAddress: 'schoolAddressText',
    title: 'title',
    subtitle: 'subtitle',
    preRole: 'preRoleText',
    recipientName: 'recipientName',
    roleBadge: 'roleBadge',
    bodyText: 'bodyText',
    nomor: 'nomorSertifikat',
    sigDate: 'eventDatePlace',
    sigTitle: 'signerTitle',
    sigName: 'signerName',
    sigNip: 'signerNip'
  };

  const renderItemToJpegPage = async (item, school, side = 'front') => {
    const off = document.createElement('canvas');
    if (side === 'back') {
      await renderCertificateBackPageToCanvas(off, config, item, school, { interactive: false });
    } else {
      await renderCertificateToCanvas(off, config, item, school, { interactive: false });
    }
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
      orientation: config.orientation === 'portrait' ? 'portrait' : 'landscape'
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

  let exportAbortRequested = false;

  const canvasToBlobAsync = (canvasEl, mime = 'image/png', quality = 0.92) =>
    new Promise((resolve) => canvasEl.toBlob((blob) => resolve(blob), mime, quality));

  const bindProgressCancelBtn = () => {
    const cancelBtn = container.querySelector('#btn-cpro-prog-cancel');
    if (cancelBtn) {
      cancelBtn.classList.remove('hidden');
      cancelBtn.onclick = () => {
        exportAbortRequested = true;
        const progText = container.querySelector('#cpro-progress-text');
        if (progText) progText.textContent = 'Membatalkan proses ekspor...';
      };
    }
  };

  /**
   * Tombol "Unduh PNG": Ekspor persis seperti tampilan kanvas saat ini (tanpa QR jika belum disahkan, atau dengan Cap Legal QR jika sudah disahkan).
   */
  const exportPngAction = async () => {
    const school = getActiveUnitSchool();
    const item = getCurrentItem();
    const isBack = activeCertSide === 'back' && config.backPage?.enabled;
    try {
      const off = document.createElement('canvas');
      if (isBack) await renderCertificateBackPageToCanvas(off, config, item, school, { interactive: false });
      else await renderCertificateToCanvas(off, config, item, school, { interactive: false });
      const blob = await canvasToBlobAsync(off, 'image/png');
      if (!blob) return;
      const safe = sanitizeCertificateFilename(item?.recipientName || 'Sertifikat');
      const hasQr = !isBack && config.showQr === true && Boolean(item?.verification?.verificationId);
      const prefix = hasQr ? 'Sertifikat_CapLegal' : (isBack ? 'Transkrip_Belakang' : 'Sertifikat');
      downloadFile(blob, `${prefix}_${safe}.png`, 'image/png');
      showToast(
        isBack
          ? 'Halaman Belakang (Transkrip Nilai) PNG berhasil diunduh.'
          : (hasQr
            ? `PNG resolusi tinggi + Cap Legal QR Asli (${item.verification.verificationId}) berhasil diunduh.`
            : 'Sertifikat PNG resolusi tinggi berhasil diunduh (tanpa barcode QR).'),
        'success'
      );
    } catch (err) {
      showToast(`Gagal mengekspor PNG: ${err?.message || 'error'}`, 'error');
    }
  };

  /**
   * Tombol "Unduh JPG Ringan": Ekspor halaman aktif sebagai JPEG 90% (ukuran ringan untuk WhatsApp / unggah cepat).
   */
  const exportJpgAction = async () => {
    const school = getActiveUnitSchool();
    const item = getCurrentItem();
    const isBack = activeCertSide === 'back' && config.backPage?.enabled;
    try {
      const off = document.createElement('canvas');
      if (isBack) await renderCertificateBackPageToCanvas(off, config, item, school, { interactive: false });
      else await renderCertificateToCanvas(off, config, item, school, { interactive: false });
      const blob = await canvasToBlobAsync(off, 'image/jpeg', 0.9);
      if (!blob) return;
      const safe = sanitizeCertificateFilename(item?.recipientName || 'Sertifikat');
      const hasQr = !isBack && config.showQr === true && Boolean(item?.verification?.verificationId);
      const prefix = hasQr ? 'Sertifikat_CapLegal' : (isBack ? 'Transkrip_Belakang' : 'Sertifikat');
      downloadFile(blob, `${prefix}_${safe}.jpg`, 'image/jpeg');
      showToast(
        isBack
          ? 'Halaman Belakang (Transkrip Nilai) JPG ringan berhasil diunduh.'
          : (hasQr
            ? `JPG ringan + Cap Legal QR Asli (${item.verification.verificationId}) berhasil diunduh.`
            : 'Sertifikat JPG ringan berhasil diunduh.'),
        'success'
      );
    } catch (err) {
      showToast(`Gagal mengekspor JPG: ${err?.message || 'error'}`, 'error');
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

    exportAbortRequested = false;
    const progWrap = container.querySelector('#cpro-progress-wrap');
    const progText = container.querySelector('#cpro-progress-text');
    const progFill = container.querySelector('#cpro-progress-fill');
    progWrap?.classList.remove('hidden');
    bindProgressCancelBtn();

    try {
      const includeBack = Boolean(config.backPage?.enabled);
      const pages = [];
      for (let i = 0; i < items.length; i += 1) {
        if (exportAbortRequested) {
          showToast('Ekspor PDF dibatalkan.', 'info');
          return;
        }
        if (progText) progText.textContent = `Merender PDF peserta ${i + 1} / ${items.length}: ${items[i].recipientName}...`;
        if (progFill) progFill.style.width = `${10 + Math.round(((i + 1) / items.length) * 85)}%`;
        pages.push(await renderItemToJpegPage(items[i], school, 'front'));
        if (includeBack) {
          pages.push(await renderItemToJpegPage(items[i], school, 'back'));
        }
        await new Promise(r => setTimeout(r, 0));
      }

      const pdfBlob = buildPdfFromJpegPages(pages, 'blob');
      const hasQr = config.showQr === true && Boolean(items[0]?.verification?.verificationId);
      const prefix = hasQr ? 'Sertifikat_CapLegal' : 'Sertifikat';
      const orientLbl = config.orientation === 'portrait' ? 'Portrait' : 'Landscape';
      const fname = isBatch
        ? `${prefix}_Massal_${items.length}_Peserta.pdf`
        : `${prefix}_${sanitizeCertificateFilename(items[0].recipientName)}.pdf`;
      downloadFile(pdfBlob, fname, 'application/pdf');

      if (progFill) progFill.style.width = '100%';
      showToast(
        hasQr
          ? `PDF (${pages.length} hal ${orientLbl}) dengan Cap Legal QR Asli berhasil diunduh.`
          : `PDF (${pages.length} hal ${orientLbl}) berhasil diunduh${includeBack ? ' (Depan + Belakang)' : ''}.`,
        'success'
      );
    } catch (err) {
      showToast(`Gagal mengekspor PDF: ${err?.message || 'error'}`, 'error');
    } finally {
      exportAbortRequested = false;
      progWrap?.classList.add('hidden');
    }
  };

  /**
   * Ekspor Massal ZIP: 1 file sertifikat terpisah per peserta (PDF / PNG / JPG) + file rekap CSV di dalam ZIP.
   */
  const exportBatchZipAction = async (format = 'pdf') => {
    const school = getActiveUnitSchool();
    const items = resolveItemsForOutput(school);
    if (items.length === 0) {
      showToast('Tidak ada peserta valid untuk diekspor ke ZIP.', 'warning');
      return;
    }

    const fmt = format === 'png' ? 'png' : (format === 'jpg' ? 'jpg' : 'pdf');
    exportAbortRequested = false;
    const progWrap = container.querySelector('#cpro-progress-wrap');
    const progText = container.querySelector('#cpro-progress-text');
    const progFill = container.querySelector('#cpro-progress-fill');
    progWrap?.classList.remove('hidden');
    bindProgressCancelBtn();

    try {
      const JSZip = await getJSZip();
      const zip = new JSZip();
      const folderName = fmt === 'pdf' ? 'Sertifikat_PDF' : (fmt === 'png' ? 'Sertifikat_PNG' : 'Sertifikat_JPG');
      const off = document.createElement('canvas');

      const includeBack = Boolean(config.backPage?.enabled);
      for (let i = 0; i < items.length; i += 1) {
        if (exportAbortRequested) {
          showToast('Ekspor ZIP dibatalkan.', 'info');
          return;
        }
        const it = items[i];
        const fileLabel = buildBatchExportFilename(it, i, items.length, fmt);
        if (progText) progText.textContent = `Merender ${fmt.toUpperCase()} (${i + 1}/${items.length}): ${it.recipientName}...`;
        if (progFill) progFill.style.width = `${Math.round(((i + 1) / items.length) * 82)}%`;

        if (fmt === 'pdf') {
          const frontPage = await renderItemToJpegPage(it, school, 'front');
          const perUserPages = [frontPage];
          if (includeBack) perUserPages.push(await renderItemToJpegPage(it, school, 'back'));
          const pdfBytes = buildPdfFromJpegPages(perUserPages, 'uint8array');
          zip.file(`${folderName}/${fileLabel}`, pdfBytes);
        } else {
          const mime = fmt === 'png' ? 'image/png' : 'image/jpeg';
          const quality = fmt === 'png' ? undefined : 0.9;
          await renderCertificateToCanvas(off, config, it, school, { interactive: false });
          const blobFront = await canvasToBlobAsync(off, mime, quality);
          if (blobFront) {
            const frontName = includeBack ? fileLabel.replace(/(\.[^.]+)$/, '_Depan$1') : fileLabel;
            zip.file(`${folderName}/${frontName}`, new Uint8Array(await blobFront.arrayBuffer()));
          }
          if (includeBack) {
            await renderCertificateBackPageToCanvas(off, config, it, school, { interactive: false });
            const blobBack = await canvasToBlobAsync(off, mime, quality);
            if (blobBack) {
              const backName = fileLabel.replace(/(\.[^.]+)$/, '_Belakang$1');
              zip.file(`${folderName}/${backName}`, new Uint8Array(await blobBack.arrayBuffer()));
            }
          }
        }
        await new Promise(r => setTimeout(r, 0));
      }

      if (exportAbortRequested) {
        showToast('Ekspor ZIP dibatalkan.', 'info');
        return;
      }

      // Sertakan rekap peserta & link QR langsung di dalam arsip ZIP
      const csvText = buildCertificateBatchRecapCsv(config, items);
      zip.file('00_Rekap_Peserta_dan_QR.csv', csvText);

      if (progText) progText.textContent = `Mengompresi arsip ZIP (${items.length} sertifikat)...`;
      const zipBlob = await zip.generateAsync(
        {
          type: 'blob',
          mimeType: 'application/zip',
          compression: 'DEFLATE',
          compressionOptions: { level: 5 }
        },
        (meta) => {
          if (progFill) progFill.style.width = `${82 + Math.round((meta.percent || 0) * 0.18)}%`;
        }
      );

      const hasQr = config.showQr === true && Boolean(items[0]?.verification?.verificationId);
      const prefix = hasQr ? 'Sertifikat_CapLegal' : 'Sertifikat';
      const zipName = `${prefix}_Massal_${fmt.toUpperCase()}_${items.length}_Peserta.zip`;
      downloadFile(zipBlob, zipName, 'application/zip');

      if (progFill) progFill.style.width = '100%';
      showToast(
        `Arsip ZIP berisi ${items.length} file ${fmt.toUpperCase()} per peserta + rekap CSV berhasil diunduh.`,
        'success'
      );
    } catch (err) {
      showToast(`Gagal mengekspor ZIP ${fmt.toUpperCase()}: ${err?.message || 'error'}`, 'error');
    } finally {
      exportAbortRequested = false;
      progWrap?.classList.add('hidden');
    }
  };

  /**
   * Ekspor Rekap Daftar Peserta, Nomor Sertifikat, Link Verifikasi QR, & Pesan WA (.xlsx / .csv).
   */
  const exportBatchRecapAction = async (format = 'xlsx') => {
    const school = getActiveUnitSchool();
    const items = resolveItemsForOutput(school);
    if (items.length === 0) {
      showToast('Tidak ada data peserta untuk direkap.', 'warning');
      return;
    }
    try {
      const hasQr = config.showQr === true && Boolean(items[0]?.verification?.verificationId);
      const suffix = hasQr ? '_QR_SAH' : '';
      if (format === 'csv') {
        const csv = buildCertificateBatchRecapCsv(config, items);
        downloadFile(csv, `Rekap_Sertifikat${suffix}_${items.length}_Peserta.csv`, 'text/csv;charset=utf-8');
        showToast(`Rekap CSV (${items.length} peserta) berhasil diunduh.`, 'success');
      } else {
        const rows = buildCertificateBatchRecapRows(config, items);
        const bytes = await buildSampleXlsxBytes(rows, 'uint8array');
        downloadFile(
          bytes,
          `Rekap_Sertifikat${suffix}_${items.length}_Peserta.xlsx`,
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        );
        showToast(`Rekap Excel .xlsx (${items.length} peserta + pesan WA & link QR) berhasil diunduh.`, 'success');
      }
    } catch (err) {
      showToast(`Gagal mengekspor rekap: ${err?.message || 'error'}`, 'error');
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
      const includeBack = Boolean(config.backPage?.enabled);
      const dataUrls = [];
      for (let i = 0; i < items.length; i += 1) {
        if (progText) progText.textContent = `Menyiapkan cetak peserta ${i + 1} / ${items.length}...`;
        if (progFill) progFill.style.width = `${15 + Math.round(((i + 1) / items.length) * 80)}%`;
        const off = document.createElement('canvas');
        await renderCertificateToCanvas(off, config, items[i], school, { interactive: false });
        dataUrls.push(off.toDataURL('image/jpeg', 0.94));
        if (includeBack) {
          await renderCertificateBackPageToCanvas(off, config, items[i], school, { interactive: false });
          dataUrls.push(off.toDataURL('image/jpeg', 0.94));
        }
      }
      const win = window.open('', '_blank', 'width=1100,height=780');
      if (!win) {
        showToast('Popup cetak diblokir browser. Izinkan popup atau gunakan Unduh PDF.', 'warning');
        return;
      }
      const { mmW, mmH } = getDocDimensions(config);
      const pageSizeCss = `${mmW}mm ${mmH}mm`;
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
    const defaultName = `${config.title} — ${config.eventName || config.recipientName}`.slice(0, 80);
    const nowIso = new Date().toISOString();
    const existingIdx = activeProjectId ? projects.findIndex(p => p.id === activeProjectId) : -1;
    if (existingIdx >= 0) {
      projects[existingIdx] = {
        ...projects[existingIdx],
        name: projects[existingIdx].name || defaultName,
        templateId: config.templateId,
        updatedAt: nowIso,
        config: cleanCfg
      };
      saveProjectsList(projects);
      lastSavedTimeLabel = `Tersimpan · ${formatShortClock()}`;
      updateAutoSavePill(lastSavedTimeLabel, false);
      showToast(`Proyek "${projects[existingIdx].name}" berhasil diperbarui.`, 'success');
      return;
    }
    const proj = {
      id: `proj-${Date.now()}`,
      name: defaultName,
      templateId: config.templateId,
      updatedAt: nowIso,
      config: cleanCfg
    };
    activeProjectId = proj.id;
    saveProjectsList([proj, ...projects]);
    lastSavedTimeLabel = `Tersimpan · ${formatShortClock()}`;
    updateAutoSavePill(lastSavedTimeLabel, false);
    showToast('Proyek sertifikat berhasil disimpan ke "Proyek Saya" (Auto-save aktif).', 'success');
  };

  const saveConfigAsCustomTemplate = (sourceCfg, suggestedName = '') => {
    const defaultTitle = String(suggestedName || `${sourceCfg?.title || 'Template'} Pribadi`).trim().slice(0, 60);
    const pickedName = window.prompt('Nama Template Pribadi (akan tampil di Galeri → Template Saya):', defaultTitle);
    if (!pickedName || !pickedName.trim()) return false;
    const { customBgDataUrl, customLogoLeftUrl, customLogoRightUrl, ...cleanCfg } = sourceCfg || config;
    const tplEntry = {
      id: `custom-tpl-${Date.now()}`,
      name: pickedName.trim().slice(0, 64),
      category: 'Template Saya',
      badge: 'Pribadi',
      description: `Template pribadi buatan Anda (${cleanCfg.title || 'Sertifikat'}). Siap dipakai ulang kapan saja.`,
      isCustomTemplate: true,
      createdAt: new Date().toISOString(),
      sampleRecipient: cleanCfg.recipientName || 'Ahmad Fauzi Ramadhan',
      sampleRole: cleanCfg.roleBadge || 'PESERTA TERBAIK',
      config: JSON.parse(JSON.stringify({ ...cleanCfg, showQr: false }))
    };
    const existing = loadCustomTemplates();
    saveCustomTemplates([tplEntry, ...existing]);
    showToast(`Template pribadi "${tplEntry.name}" disimpan ke Galeri → Template Saya.`, 'success');
    return true;
  };

  const exportCurrentProjectJson = () => {
    const { customBgDataUrl, customLogoLeftUrl, customLogoRightUrl, ...cleanCfg } = config;
    const projName = `${config.title || 'Sertifikat'} — ${config.eventName || config.recipientName || 'Draft'}`.slice(0, 80);
    const jsonStr = serializeCertProjectPayload({
      name: projName,
      templateId: config.templateId,
      config: cleanCfg
    });
    const fname = `${sanitizeCertificateFilename(projName, 'Proyek_CertiPro')}.certipro.json`;
    downloadFile(jsonStr, fname, 'application/json;charset=utf-8');
    showToast(`File proyek "${fname}" berhasil diekspor (.json).`, 'success');
  };

  // =========================================================================
  // RENDER SHELL UTAMA CERTIPRO
  // =========================================================================
  const renderApp = () => {
    const displayName = user?.displayName || user?.username || 'Administrator';
    const initials = displayName.split(/\s+/).slice(0, 2).map(w => w[0] || '').join('').toUpperCase() || 'AD';
    const isEditorScreen = activeScreen === 'editor';
    const activeTpl = resolveTemplateEntryById(config.templateId);
    const totalTplCount = loadCustomTemplates().length + CERTIFICATE_TEMPLATES.length;
    const savedProjCount = loadSavedProjects().length;
    const issuedSahCount = (store.getState().outgoingLetters || []).filter(o => o?.typeCode === 'SERT' || /sertifikat|piagam/i.test(o?.title || '')).length;
    const isGalleryNavActive = activeScreen === 'gallery' || activeScreen === 'preview';
    const isAiNavActive = activeScreen === 'editor' && editorMode === 'ai';
    const isStudioNavActive = activeScreen === 'editor' && editorMode === 'studio' && leftTab !== 'batch';
    const isBatchNavActive = activeScreen === 'editor' && editorMode === 'studio' && leftTab === 'batch';
    const hasHubExit = typeof onExitToHub === 'function' || typeof onExitToWord === 'function';

    container.innerHTML = `
      <div class="cpro-shell">
        <div class="cpro-sidebar-backdrop" id="cpro-sidebar-backdrop" aria-hidden="true"></div>
        <!-- LEFT ROYAL NAVY SIDEBAR (GROUPED WORKFLOW + COLLAPSIBLE) -->
        <aside class="cpro-sidebar ${sidebarCollapsed ? 'is-collapsed' : ''}" id="cpro-sidebar" aria-label="Navigasi CertiPro">
          <div class="cpro-brand">
            <button type="button" class="cpro-brand-home" id="btn-cpro-brand-home" title="Ke Galeri Template" aria-label="CertiPro Galeri Template">
              <span class="cpro-brand-icon">${uiIcon('award', 18)}</span>
              <span class="cpro-brand-text">
                <strong>CertiPro</strong>
                <small>Studio Sertifikat</small>
              </span>
            </button>
            <button type="button" id="btn-cpro-toggle-sidebar" class="cpro-collapse-btn" title="${sidebarCollapsed ? 'Perluas Sidebar' : 'Ciutkan Sidebar'}" aria-label="${sidebarCollapsed ? 'Perluas Sidebar' : 'Ciutkan Sidebar'}" aria-expanded="${sidebarCollapsed ? 'false' : 'true'}">
              ${uiIcon(sidebarCollapsed ? 'panelLeftOpen' : 'panelLeftClose', 15)}
            </button>
          </div>

          <nav class="cpro-nav" aria-label="Alur Kerja CertiPro">
            <div class="cpro-nav-group">
              <span class="cpro-nav-label">Mulai</span>
              <button type="button" class="cpro-nav-item ${isGalleryNavActive ? 'is-active' : ''}" data-cpro-nav="gallery" data-tip="Galeri Template" title="Galeri Template" aria-current="${isGalleryNavActive ? 'page' : 'false'}">
                <span class="cpro-nav-ico">${uiIcon('grid', 15)}</span>
                <span class="cpro-nav-text">Galeri Template</span>
                <span class="cpro-nav-badge">${totalTplCount.toLocaleString('id-ID')}</span>
              </button>
              <button type="button" class="cpro-nav-item is-ai-item ${isAiNavActive ? 'is-active' : ''}" id="btn-cpro-open-ai-mode" data-tip="Mode AI" title="Mode AI + Kanvas Cerdas (Buat dari 0 & Paste Massal)" aria-current="${isAiNavActive ? 'page' : 'false'}">
                <span class="cpro-nav-ico">${uiIcon('sparkle', 15)}</span>
                <span class="cpro-nav-text">Mode AI</span>
                <span class="cpro-nav-badge is-gold">AI</span>
              </button>
            </div>

            <div class="cpro-nav-group">
              <span class="cpro-nav-label">Ruang Kerja</span>
              <button type="button" class="cpro-nav-item ${isStudioNavActive ? 'is-active' : ''}" data-cpro-nav="editor" data-tip="Editor Studio" title="Editor Studio Manual 3-Panel" aria-current="${isStudioNavActive ? 'page' : 'false'}">
                <span class="cpro-nav-ico">${uiIcon('edit', 15)}</span>
                <span class="cpro-nav-text">Editor Studio</span>
              </button>
              <button type="button" class="cpro-nav-item ${isBatchNavActive ? 'is-active' : ''}" id="btn-cpro-open-batch" data-tip="Massal Excel" title="Generate Massal dari Excel / Daftar Nama" aria-current="${isBatchNavActive ? 'page' : 'false'}">
                <span class="cpro-nav-ico">${uiIcon('spreadsheet', 15)}</span>
                <span class="cpro-nav-text">Massal Excel</span>
                ${batchRows.length > 0 ? `<span class="cpro-nav-badge is-sky">${batchRows.length}</span>` : ''}
              </button>
            </div>

            <div class="cpro-nav-group">
              <span class="cpro-nav-label">Arsip &amp; Bukti</span>
              <button type="button" class="cpro-nav-item ${activeScreen === 'projects' ? 'is-active' : ''}" data-cpro-nav="projects" data-tip="Proyek Saya" title="Proyek Saya" aria-current="${activeScreen === 'projects' ? 'page' : 'false'}">
                <span class="cpro-nav-ico">${uiIcon('folder', 15)}</span>
                <span class="cpro-nav-text">Proyek Saya</span>
                ${savedProjCount > 0 ? `<span class="cpro-nav-badge">${savedProjCount}</span>` : ''}
              </button>
              <button type="button" class="cpro-nav-item ${activeScreen === 'history' ? 'is-active' : ''}" data-cpro-nav="history" data-tip="Riwayat SAH" title="Riwayat Sertifikat SAH" aria-current="${activeScreen === 'history' ? 'page' : 'false'}">
                <span class="cpro-nav-ico">${uiIcon('history', 15)}</span>
                <span class="cpro-nav-text">Riwayat SAH</span>
                ${issuedSahCount > 0 ? `<span class="cpro-nav-badge is-ok">${issuedSahCount}</span>` : ''}
              </button>
            </div>
          </nav>

          <div class="cpro-sidebar-spacer"></div>

          <div class="cpro-side-foot">
            <div class="cpro-side-status" title="Perubahan desain tersimpan otomatis di perangkat ini">
              <span class="cpro-status-dot" aria-hidden="true"></span>
              <span>${escapeHtml(lastSavedTimeLabel || 'Auto-save aktif')}</span>
            </div>
            ${hasHubExit ? `
              <button type="button" id="btn-cpro-back-hub-side" class="cpro-back-word-btn" data-tip="Beranda Portal" title="Kembali ke Beranda Portal">
                <span class="cpro-nav-ico">${uiIcon('chevronLeft', 15)}</span>
                <span class="cpro-nav-text">Beranda Portal</span>
              </button>
            ` : ''}
          </div>
        </aside>

        <!-- RIGHT MAIN AREA -->
        <div class="cpro-main">
          <!-- UNIFIED COMPACT TOP HEADER BAR -->
          <header class="cpro-topbar ${isEditorScreen ? 'is-editor-bar' : ''}">
            <div class="cpro-topbar-left">
              <button type="button" id="btn-cpro-mobile-nav" class="btn btn-xs btn-secondary cpro-mobile-only" aria-label="Menu">${uiIcon('list', 14)}</button>
              ${isEditorScreen ? `
                <button type="button" id="btn-cpro-ed-back" class="btn btn-xs btn-secondary" title="Kembali ke Galeri Template">← Kembali</button>
                <div class="cpro-mode-switch" role="tablist" aria-label="Pilih Mode Editor">
                  <button type="button" id="btn-cpro-mode-ai" class="cpro-mode-sw-btn ${editorMode === 'ai' ? 'is-active' : ''}" title="Mode AI + Kanvas Cerdas (Buat dari 0, Edit Bahasa Santai & Paste Massal)">${uiIcon('sparkle', 13)} <span>Mode AI</span></button>
                  <button type="button" id="btn-cpro-mode-studio" class="cpro-mode-sw-btn ${editorMode === 'studio' ? 'is-active' : ''}" title="Editor Studio Manual 3-Panel">${uiIcon('sliders', 13)} <span>Studio</span></button>
                </div>
                <div class="cpro-topbar-ed-title" title="${escapeHtml(activeTpl.name)}">
                  <strong>${escapeHtml(activeTpl.name)}</strong>
                  <span id="cpro-autosave-pill" class="cpro-autosave-pill" title="Draft tersimpan otomatis di perangkat ini">${escapeHtml(lastSavedTimeLabel || 'Auto-save aktif')}</span>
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
                <button type="button" id="btn-cpro-save-tpl" class="btn btn-xs btn-secondary" title="Simpan Desain Ini sebagai Template Pribadi di Galeri" aria-label="Simpan sebagai Template Pribadi">${uiIcon('star', 13)}</button>
                <button type="button" id="btn-cpro-ed-preview" class="btn btn-xs btn-secondary" title="Preview Sertifikat">${uiIcon('eye', 13)} <span class="cpro-hide-md">Preview</span></button>
                <button type="button" id="btn-cpro-top-batch" class="btn btn-xs btn-secondary" title="Generate Massal Excel">${uiIcon('spreadsheet', 13)} <span class="cpro-hide-md">${batchRows.length > 0 ? `Massal (${batchRows.length})` : 'Massal'}</span></button>
                <button type="button" id="btn-cpro-preflight" class="btn btn-xs btn-secondary" title="Audit Pra-Cetak (Cek Placeholder, Safe Margin & Resolusi Gambar)">${uiIcon('fileCheck', 13)} <span class="cpro-hide-lg">Cek Cetak</span></button>
                <button type="button" id="btn-cpro-finish-sahkan" class="btn btn-xs cpro-sahkan-btn" title="Terbitkan & Munculkan Cap Legal QR Asli di Pojok Kanan Bawah (Tidak Langsung Unduh)">${uiIcon(isCurrentCertAuthorized() ? 'checkCircle' : 'shieldCheck', 13)} <span>${isCurrentCertAuthorized() ? 'Cap Legal Aktif' : 'Sahkan QR'}</span></button>
                <div class="cpro-dl-dropdown-wrap">
                  <button type="button" id="btn-cpro-dl-toggle" class="btn btn-xs btn-primary">${uiIcon('download', 13)} <span>Unduh / Cetak ▾</span></button>
                  <div id="cpro-dl-menu" class="cpro-dl-menu hidden">
                    <button type="button" id="act-cpro-dl-png">${uiIcon('image', 14)} Unduh PNG HD (Halaman Aktif)</button>
                    <button type="button" id="act-cpro-dl-jpg">${uiIcon('image', 14)} Unduh JPG Ringan (WhatsApp / Web)</button>
                    <button type="button" id="act-cpro-dl-pdf">${uiIcon('filePdf', 14)} Unduh PDF Gabungan (${batchRows.length > 0 ? `${batchRows.length} Hal` : '1 Hal'})</button>
                    ${batchRows.length > 0 ? `
                      <div class="cpro-dl-sep"></div>
                      <div class="cpro-dl-group-lbl">Ekspor Massal Per Peserta (${batchRows.length})</div>
                      <button type="button" id="act-cpro-dl-zip-pdf">${uiIcon('packageZip', 14)} ZIP — PDF per Peserta (${batchRows.length} File)</button>
                      <button type="button" id="act-cpro-dl-zip-png">${uiIcon('packageZip', 14)} ZIP — PNG HD per Peserta (${batchRows.length} File)</button>
                      <button type="button" id="act-cpro-dl-zip-jpg">${uiIcon('packageZip', 14)} ZIP — JPG Ringan per Peserta (${batchRows.length} File)</button>
                      <button type="button" id="act-cpro-dl-recap-xlsx">${uiIcon('fileSpreadsheet', 14)} Rekap Excel (.xlsx) + Link QR &amp; WA</button>
                      <button type="button" id="act-cpro-dl-recap-csv">${uiIcon('spreadsheet', 14)} Rekap CSV (.csv) + Link QR</button>
                    ` : ''}
                    <div class="cpro-dl-sep"></div>
                    <button type="button" id="act-cpro-dl-json">${uiIcon('save', 14)} Export File Proyek (.json)</button>
                    <button type="button" id="act-cpro-print">${uiIcon('print', 14)} Cetak Sertifikat (Print)</button>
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
    const closeMobileDrawer = () => {
      container.querySelector('#cpro-sidebar')?.classList.remove('is-open');
      container.querySelector('#cpro-sidebar-backdrop')?.classList.remove('is-open');
    };
    const toggleMainSidebar = () => {
      sidebarCollapsed = !sidebarCollapsed;
      const sb = container.querySelector('#cpro-sidebar');
      sb?.classList.toggle('is-collapsed', sidebarCollapsed);
      const b1 = container.querySelector('#btn-cpro-toggle-sidebar');
      if (b1) {
        const label = sidebarCollapsed ? 'Perluas Sidebar' : 'Ciutkan Sidebar';
        b1.innerHTML = uiIcon(sidebarCollapsed ? 'panelLeftOpen' : 'panelLeftClose', 15);
        b1.setAttribute('title', label);
        b1.setAttribute('aria-label', label);
        b1.setAttribute('aria-expanded', sidebarCollapsed ? 'false' : 'true');
      }
    };
    container.querySelector('#btn-cpro-toggle-sidebar')?.addEventListener('click', toggleMainSidebar);
    container.querySelector('#btn-cpro-brand-home')?.addEventListener('click', () => {
      closeMobileDrawer();
      activeScreen = 'gallery';
      renderApp();
    });

    container.querySelectorAll('[data-cpro-nav]').forEach(btn => {
      btn.addEventListener('click', () => {
        closeMobileDrawer();
        activeScreen = btn.dataset.cproNav;
        if (activeScreen === 'editor') {
          editorMode = 'studio';
          if (leftTab === 'batch') leftTab = 'elements';
          sidebarCollapsed = true;
        }
        renderApp();
      });
    });
    const openAiModeScreen = () => {
      closeMobileDrawer();
      editorMode = 'ai';
      aiPaneOpen = true;
      edRightOpen = false;
      sidebarCollapsed = true;
      activeScreen = 'editor';
      renderApp();
      setTimeout(() => container.querySelector('#cpro-ai-chat-input')?.focus(), 100);
    };
    container.querySelector('#btn-cpro-open-ai-mode')?.addEventListener('click', openAiModeScreen);
    container.querySelector('#btn-cpro-mode-ai')?.addEventListener('click', () => {
      if (editorMode === 'ai') return;
      openAiModeScreen();
    });
    container.querySelector('#btn-cpro-mode-studio')?.addEventListener('click', () => {
      if (editorMode === 'studio') return;
      editorMode = 'studio';
      edLeftOpen = true;
      edRightOpen = true;
      renderApp();
    });
    container.querySelector('#btn-cpro-open-batch')?.addEventListener('click', () => {
      closeMobileDrawer();
      editorMode = 'studio';
      leftTab = 'batch';
      sidebarCollapsed = true;
      edLeftOpen = true;
      activeScreen = 'editor';
      renderApp();
    });
    container.querySelector('#btn-cpro-back-word')?.addEventListener('click', () => onExitToWord?.());
    container.querySelector('#btn-cpro-back-hub-side')?.addEventListener('click', () => {
      closeMobileDrawer();
      if (typeof onExitToHub === 'function') onExitToHub();
      else onExitToWord?.();
    });
    container.querySelector('#btn-cpro-mobile-nav')?.addEventListener('click', () => {
      const sb = container.querySelector('#cpro-sidebar');
      const bd = container.querySelector('#cpro-sidebar-backdrop');
      const willOpen = !sb?.classList.contains('is-open');
      sb?.classList.toggle('is-open', willOpen);
      bd?.classList.toggle('is-open', willOpen);
    });
    container.querySelector('#cpro-sidebar-backdrop')?.addEventListener('click', closeMobileDrawer);
    if (!container.__cproEscDrawerBound) {
      container.__cproEscDrawerBound = true;
      document.addEventListener('keydown', (ev) => {
        if (ev.key === 'Escape') closeMobileDrawer();
      });
    }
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
    const customTpls = loadCustomTemplates();
    const allTemplates = [...customTpls, ...CERTIFICATE_TEMPLATES];
    const favCount = allTemplates.filter(t => favorites.has(t.id)).length;
    const q = searchQuery.trim().toLowerCase();
    let list = allTemplates.filter(t => {
      let catOk = true;
      if (activeCategory === '__favorites__') catOk = favorites.has(t.id);
      else if (activeCategory === '__custom__') catOk = Boolean(t.isCustomTemplate);
      else if (activeCategory !== 'Semua') catOk = t.category === activeCategory;
      const qOk = !q || `${t.name} ${t.category} ${t.description}`.toLowerCase().includes(q);
      return catOk && qOk;
    });
    if (sortMode === 'az') list = [...list].sort((a, b) => a.name.localeCompare(b.name));
    else if (sortMode === 'pro-warm') list = [...list].sort((a, b) => (b.edition === 'pro-warm' ? 1 : 0) - (a.edition === 'pro-warm' ? 1 : 0));
    const totalMatches = list.length;
    const visibleList = list.slice(0, galleryLimit);
    const remainingCount = Math.max(0, totalMatches - visibleList.length);
    const shownPct = totalMatches > 0 ? Math.round((visibleList.length / totalMatches) * 100) : 100;

    host.innerHTML = `
      <div class="cpro-gallery-page">
        <!-- HERO BANNER -->
        <section class="cpro-hero-banner">
          <div class="cpro-hero-copy">
            <h1>Buat Sertifikat <span>Profesional</span><br>dengan <span>Mudah &amp; Cepat</span></h1>
            <p>Pilih template mewah, sesuaikan posisi &amp; font bebas seperti Canva, generate massal dari Excel &amp; terbitkan Barcode QR SAH dalam hitungan menit.</p>
            <div class="cpro-hero-actions">
              <button type="button" id="btn-cpro-hero-ai" class="cpro-gold-btn">${uiIcon('sparkle', 14)} Mode AI (Buat dari 0)</button>
              <button type="button" id="btn-cpro-hero-start" class="btn btn-sm cpro-hero-ghost-btn">Mulai dari Template →</button>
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
            <h2>Template Sertifikat (${totalMatches})</h2>
            <p>${CERTIFICATE_TEMPLATES.length - 1} desain bingkai unik (200 per kategori) tanpa pengulangan bentuk${customTpls.length > 0 ? ` + ${customTpls.length} Template Saya` : ''}: koleksi Pro Hangat, batik, tenun, botani, Art Nouveau, mihrab, kubah &amp; lainnya.</p>
          </div>
          <button type="button" id="btn-cpro-new-blank" class="btn btn-primary">${uiIcon('plus', 15)} <span>Buat Baru</span></button>
        </div>

        <div class="cpro-filter-bar">
          <div class="cpro-cat-pills">
            <button type="button" class="cpro-cat-pill ${activeCategory === 'Semua' ? 'is-active' : ''}" data-cpro-cat="Semua">Semua (${allTemplates.length})</button>
            <button type="button" class="cpro-cat-pill cpro-cat-fav ${activeCategory === '__favorites__' ? 'is-active' : ''}" data-cpro-cat="__favorites__">♥ Favorit${favCount > 0 ? ` (${favCount})` : ''}</button>
            ${customTpls.length > 0 ? `<button type="button" class="cpro-cat-pill cpro-cat-custom ${activeCategory === '__custom__' ? 'is-active' : ''}" data-cpro-cat="__custom__">★ Template Saya (${customTpls.length})</button>` : ''}
            ${CERTIFICATE_CATEGORIES.filter(c => c !== 'Semua').map(cat => {
              const catCnt = allTemplates.filter(t => t.category === cat).length;
              return `<button type="button" class="cpro-cat-pill ${cat === activeCategory ? 'is-active' : ''}" data-cpro-cat="${escapeHtml(cat)}">${escapeHtml(cat)} (${catCnt})</button>`;
            }).join('')}
          </div>
          <select id="cpro-sort-select" class="form-control cpro-sort-select">
            <option value="pro-warm" ${sortMode === 'pro-warm' ? 'selected' : ''}>Terbaru (Pro Hangat)</option>
            <option value="default" ${sortMode === 'default' ? 'selected' : ''}>Koleksi Utama</option>
            <option value="az" ${sortMode === 'az' ? 'selected' : ''}>Nama A–Z</option>
          </select>
        </div>

        ${visibleList.length === 0 ? `
          <div class="cpro-empty-box">
            ${activeCategory === '__favorites__'
              ? 'Belum ada template favorit. Klik ikon <strong>♡</strong> di kartu template atau tombol <strong>Simpan ke Favorit</strong> pada layar Preview.'
              : 'Tidak ada template yang cocok dengan pencarian atau filter saat ini.'}
          </div>
        ` : `
          <!-- 4-COLUMN LIVE THUMBNAIL GRID -->
          <div class="cpro-template-grid">
            ${visibleList.map(t => {
              const isFav = favorites.has(t.id);
              return `
              <article class="cpro-tpl-card" data-cpro-open-preview="${escapeHtml(t.id)}">
                <div class="cpro-tpl-thumb-wrap">
                  <canvas class="cpro-tpl-thumb-canvas" data-thumb-tpl="${escapeHtml(t.id)}"></canvas>
                  <button type="button" class="cpro-tpl-fav-btn ${isFav ? 'is-fav' : ''}" data-cpro-fav-toggle="${escapeHtml(t.id)}" title="${isFav ? 'Hapus dari Favorit' : 'Simpan ke Favorit'}" aria-label="Favorit">${isFav ? '♥' : '♡'}</button>
                  <div class="cpro-tpl-hover-overlay">
                    <span class="cpro-tpl-hover-pill">${uiIcon('eye', 14)} Preview Template</span>
                  </div>
                </div>
                <div class="cpro-tpl-card-foot">
                  <div style="min-width:0;">
                    <strong title="${escapeHtml(t.name)}">${escapeHtml(t.name)}</strong>
                    <small style="display:block;font-size:10.5px;color:#64748b;">${escapeHtml(t.category)}</small>
                  </div>
                  <div style="display:flex;align-items:center;gap:4px;flex-shrink:0;">
                    <span class="cpro-tpl-badge ${['Unggulan', 'VIP', 'Premium', 'Artistik', 'Estetik', 'Pribadi', 'Pro Hangat', 'Elegan', 'Kreatif', 'Eksklusif'].includes(t.badge) ? 'is-gold' : ''}">${escapeHtml(t.badge || t.category)}</span>
                    ${t.isCustomTemplate ? `<button type="button" class="cpro-tpl-del-btn" data-cpro-del-custom="${escapeHtml(t.id)}" title="Hapus Template Pribadi" aria-label="Hapus Template">×</button>` : ''}
                  </div>
                </div>
              </article>
            `;
            }).join('')}
          </div>
        `}

        ${totalMatches > 24 ? `
          <div class="cpro-load-more-bar">
            <div class="cpro-load-meta">Menampilkan <strong>${visibleList.length}</strong> dari <strong>${totalMatches}</strong> template</div>
            <div class="cpro-load-progress"><span style="width:${shownPct}%"></span></div>
            ${remainingCount > 0 ? `
              <div class="cpro-load-actions">
                <button type="button" id="btn-cpro-load-more" class="btn btn-primary btn-sm">Tampilkan Lebih Banyak (+${Math.min(24, remainingCount)})</button>
                <button type="button" id="btn-cpro-load-all" class="btn btn-secondary btn-sm">${remainingCount <= 100 ? `Tampilkan Semua (${totalMatches})` : 'Tampilkan +76 Lagi'}</button>
              </div>
            ` : `
              <div class="cpro-load-meta" style="color:#16a34a;font-weight:600;">✓ Semua ${totalMatches} template ditampilkan</div>
            `}
          </div>
        ` : ''}
      </div>
    `;

    // Render Hero Preview & Semua Thumbnail Template Secara Bertahap (Cepat, Ringan & Bisa Dibatalkan Saat Ganti Kategori)
    const school = getActiveUnitSchool();
    const myGen = ++galleryRenderGen;
    const heroCanvas = host.querySelector('#cpro-hero-canvas');
    if (heroCanvas) {
      const heroCfg = buildConfigFromTemplate(createDefaultCertificateConfig(school, 1), 'peringkat-juara-emas', { applySampleCopy: true });
      void renderCertificateToCanvas(heroCanvas, heroCfg, { recipientName: 'Ahmad Fauzi', roleBadge: 'PERINGKAT 1 TERBAIK' }, school, { interactive: false, renderScale: 0.45 });
    }
    const thumbQueue = [...host.querySelectorAll('[data-thumb-tpl]')];
    const renderNextThumbChunk = () => {
      if (myGen !== galleryRenderGen || !host.isConnected || thumbQueue.length === 0) return;
      const chunk = thumbQueue.splice(0, 6);
      for (const cv of chunk) {
        if (!cv.isConnected) continue;
        const tid = cv.dataset.thumbTpl;
        const tpl = resolveTemplateEntryById(tid);
        const tCfg = tpl?.isCustomTemplate && tpl?.config
          ? { ...createDefaultCertificateConfig(school, 1), ...tpl.config, showQr: false }
          : buildConfigFromTemplate(createDefaultCertificateConfig(school, 1), tpl, { applySampleCopy: true });
        void renderCertificateToCanvas(cv, tCfg, {
          recipientName: tpl.sampleRecipient || 'Budi Santoso',
          roleBadge: tpl.sampleRole || 'PESERTA TERBAIK'
        }, school, { interactive: false, renderScale: 0.28 });
      }
      if (myGen === galleryRenderGen && thumbQueue.length > 0) requestAnimationFrame(renderNextThumbChunk);
    };
    requestAnimationFrame(renderNextThumbChunk);

    host.querySelector('#btn-cpro-hero-ai')?.addEventListener('click', () => {
      editorMode = 'ai';
      aiPaneOpen = true;
      edRightOpen = false;
      sidebarCollapsed = true;
      activeScreen = 'editor';
      renderApp();
      setTimeout(() => container.querySelector('#cpro-ai-chat-input')?.focus(), 100);
    });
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
        galleryLimit = 24;
        renderGalleryScreen(host);
      });
    });
    host.querySelector('#cpro-sort-select')?.addEventListener('change', (e) => {
      sortMode = e.target.value;
      renderGalleryScreen(host);
    });
    host.querySelector('#btn-cpro-load-more')?.addEventListener('click', () => {
      galleryLimit += 24;
      renderGalleryScreen(host);
    });
    host.querySelector('#btn-cpro-load-all')?.addEventListener('click', () => {
      galleryLimit = remainingCount <= 100 ? totalMatches : Math.min(totalMatches, galleryLimit + 76);
      renderGalleryScreen(host);
    });
    host.querySelectorAll('[data-cpro-fav-toggle]').forEach(btn => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const tid = btn.dataset.cproFavToggle;
        if (favorites.has(tid)) favorites.delete(tid); else favorites.add(tid);
        saveFavorites(favorites);
        renderGalleryScreen(host);
      });
    });
    host.querySelectorAll('[data-cpro-del-custom]').forEach(btn => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const tid = btn.dataset.cproDelCustom;
        const remaining = loadCustomTemplates().filter(t => t.id !== tid);
        saveCustomTemplates(remaining);
        if (favorites.has(tid)) { favorites.delete(tid); saveFavorites(favorites); }
        if (activeCategory === '__custom__' && remaining.length === 0) activeCategory = 'Semua';
        renderGalleryScreen(host);
        showToast('Template pribadi dihapus.', 'info');
      });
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
    const allTemplates = getAllTemplatesCombined();
    const tpl = resolveTemplateEntryById(previewTemplateId);
    const isFav = favorites.has(tpl.id);
    const school = getActiveUnitSchool();

    // Daftar navigasi mengikuti filter galeri aktif (fallback ke semua template jika di luar filter)
    const q = searchQuery.trim().toLowerCase();
    let navList = allTemplates.filter(t => {
      let catOk = true;
      if (activeCategory === '__favorites__') catOk = favorites.has(t.id);
      else if (activeCategory === '__custom__') catOk = Boolean(t.isCustomTemplate);
      else if (activeCategory !== 'Semua') catOk = t.category === activeCategory;
      const qOk = !q || `${t.name} ${t.category} ${t.description}`.toLowerCase().includes(q);
      return catOk && qOk;
    });
    if (sortMode === 'az') navList = [...navList].sort((a, b) => a.name.localeCompare(b.name));
    else if (sortMode === 'pro-warm') navList = [...navList].sort((a, b) => (b.edition === 'pro-warm' ? 1 : 0) - (a.edition === 'pro-warm' ? 1 : 0));
    if (!navList.some(t => t.id === tpl.id)) navList = [...allTemplates];
    const navIdx = Math.max(0, navList.findIndex(t => t.id === tpl.id));
    const prevTpl = navList.length > 1 ? navList[(navIdx - 1 + navList.length) % navList.length] : null;
    const nextTpl = navList.length > 1 ? navList[(navIdx + 1) % navList.length] : null;

    const goToTemplateByOffset = (offset) => {
      if (navList.length <= 1) return;
      const target = navList[(navIdx + offset + navList.length) % navList.length];
      if (!target) return;
      previewTemplateId = target.id;
      previewZoom = 100;
      renderPreviewScreen(host);
    };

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
            <p>Gunakan panah kiri/kanan (atau keyboard ← / →) untuk menjelajahi ${navList.length} template sebelum digunakan.</p>
          </div>
        </div>

        <div class="cpro-preview-grid">
          <!-- LARGE PREVIEW CARD -->
          <div class="cpro-preview-main-card">
            <div class="cpro-preview-stage-wrap">
              ${prevTpl ? `<button type="button" id="btn-cpro-prev-slide-l" class="cpro-prev-nav-arrow is-prev" title="Template Sebelumnya: ${escapeHtml(prevTpl.name)} (←)" aria-label="Template Sebelumnya">${uiIcon('chevronLeft', 22)}</button>` : ''}
              <div class="cpro-preview-canvas-box" id="cpro-prev-canvas-box">
                <canvas id="cpro-prev-large-canvas" class="cpro-prev-large-canvas" style="transform: scale(${previewZoom / 100});"></canvas>
              </div>
              ${nextTpl ? `<button type="button" id="btn-cpro-prev-slide-r" class="cpro-prev-nav-arrow is-next" title="Template Berikutnya: ${escapeHtml(nextTpl.name)} (→)" aria-label="Template Berikutnya">${uiIcon('chevronRight', 22)}</button>` : ''}
            </div>
            <div class="cpro-preview-zoom-bar">
              ${navList.length > 1 ? `
                <div class="cpro-zoom-pill cpro-tpl-nav-pill">
                  <button type="button" id="btn-cpro-prev-tpl-prev" class="btn btn-xs btn-secondary" title="Sebelumnya: ${escapeHtml(prevTpl?.name || '')}" aria-label="Template Sebelumnya">${uiIcon('chevronLeft', 14)}</button>
                  <span class="cpro-prev-counter" title="${escapeHtml(activeCategory === 'Semua' ? 'Semua Template' : `Kategori: ${activeCategory}`)}">${navIdx + 1} / ${navList.length}</span>
                  <button type="button" id="btn-cpro-prev-tpl-next" class="btn btn-xs btn-secondary" title="Berikutnya: ${escapeHtml(nextTpl?.name || '')}" aria-label="Template Berikutnya">${uiIcon('chevronRight', 14)}</button>
                </div>
              ` : ''}
              <div class="cpro-zoom-pill">
                <button type="button" id="btn-cpro-prev-zout" class="btn btn-xs btn-secondary" aria-label="Perkecil">−</button>
                <span id="cpro-prev-zlbl">${previewZoom}%</span>
                <button type="button" id="btn-cpro-prev-zin" class="btn btn-xs btn-secondary" aria-label="Perbesar">+</button>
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

    const previewCfg = tpl?.isCustomTemplate && tpl?.config
      ? { ...createDefaultCertificateConfig(school, nextSeq), ...tpl.config, showQr: false }
      : buildConfigFromTemplate(createDefaultCertificateConfig(school, nextSeq), tpl, { applySampleCopy: true });
    const sampleItem = { recipientName: tpl.sampleRecipient || 'Budi Santoso', roleBadge: tpl.sampleRole || 'JUARA I' };
    void renderCertificateToCanvas(host.querySelector('#cpro-prev-large-canvas'), previewCfg, sampleItem, school, { interactive: false });
    void renderCertificateToCanvas(host.querySelector('#cpro-info-mini-canvas'), previewCfg, sampleItem, school, { interactive: false, renderScale: 0.25 });

    host.querySelector('#btn-cpro-prev-back')?.addEventListener('click', () => { activeScreen = 'gallery'; renderApp(); });
    host.querySelector('#btn-cpro-prev-slide-l')?.addEventListener('click', () => goToTemplateByOffset(-1));
    host.querySelector('#btn-cpro-prev-slide-r')?.addEventListener('click', () => goToTemplateByOffset(1));
    host.querySelector('#btn-cpro-prev-tpl-prev')?.addEventListener('click', () => goToTemplateByOffset(-1));
    host.querySelector('#btn-cpro-prev-tpl-next')?.addEventListener('click', () => goToTemplateByOffset(1));

    // Navigasi keyboard ← / → saat di layar Preview
    if (container._cproPrevKeyHandler) {
      document.removeEventListener('keydown', container._cproPrevKeyHandler);
    }
    const prevKeyHandler = (e) => {
      if (!container.isConnected || activeScreen !== 'preview') return;
      const tag = e.target?.tagName || '';
      if (['INPUT', 'TEXTAREA', 'SELECT'].includes(tag) || e.target?.isContentEditable) return;
      if (e.key === 'ArrowLeft') { e.preventDefault(); goToTemplateByOffset(-1); }
      else if (e.key === 'ArrowRight') { e.preventDefault(); goToTemplateByOffset(1); }
      else if (e.key === 'Escape') { activeScreen = 'gallery'; renderApp(); }
    };
    container._cproPrevKeyHandler = prevKeyHandler;
    document.addEventListener('keydown', prevKeyHandler);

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
    const batchPreviewItems = batchRows.length > 0 ? resolveItemsForOutput(getActiveUnitSchool()) : [];
    const longestBatchInfo = findLongestBatchParticipantIndex(batchPreviewItems);
    const activeBatchItem = batchPreviewItems[Math.max(0, Math.min(batchPreviewIdx, Math.max(0, batchPreviewItems.length - 1)))] || null;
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
    const isAiMode = editorMode === 'ai';
    const apiVault = (store.getApiVault?.() || []).filter(v => (v.apiKey && v.apiKey.trim()) || String(v.provider || '').toLowerCase() === 'ollama');

    host.innerHTML = `
      <div class="cpro-editor-page ${isAiMode ? 'is-ai-workspace' : ''}">
        <!-- 3-PANEL STUDIO / MODE AI WORKSPACE BODY -->
        <div class="cpro-studio-3col ${isAiMode ? 'is-ai-mode' : ''} ${isAiMode && !aiPaneOpen ? 'is-ai-closed' : ''} ${!isAiMode && !edLeftOpen ? 'is-left-closed' : ''} ${!edRightOpen ? 'is-right-closed' : ''}" id="cpro-studio-3col">
          ${isAiMode ? `
            <!-- CORA-STYLE AI COPILOT LEFT PANE -->
            <aside class="cpro-ai-pane ${aiPaneOpen ? '' : 'is-collapsed'}" id="cpro-ai-pane" aria-label="Asisten Desain AI CertiPro">
              <div class="cpro-ai-pane-head">
                <div class="cpro-ai-pane-brand">
                  <span class="cpro-ai-brand-dot">${uiIcon('sparkle', 14)}</span>
                  <strong>AI CertiPro</strong>
                  <span class="cpro-ai-engine-pill" id="cpro-ai-engine-pill">${aiSelectedApiId === '__local__' ? 'Cepat Lokal' : 'Cerdas'}</span>
                </div>
                <div class="cpro-ai-pane-head-acts">
                  <button type="button" id="btn-cpro-ai-newchat" class="cpro-ai-icon-btn" title="Mulai Obrolan Baru" aria-label="Obrolan Baru">${uiIcon('rotateCcw', 14)}</button>
                  <button type="button" id="btn-cpro-ai-to-studio" class="cpro-ai-icon-btn" title="Buka Panel Manual (Studio)" aria-label="Buka Studio Manual">${uiIcon('sliders', 14)}</button>
                </div>
              </div>

              <!-- SCROLLABLE CONVERSATION FEED / WELCOME HERO -->
              <div class="cpro-ai-feed" id="cpro-ai-feed"></div>

              <!-- BOTTOM CORA-STYLE COMPOSER -->
              <div class="cpro-ai-composer-wrap">
                <!-- ACTIVE SELECTION & BATCH CONTEXT CHIPS -->
                <div class="cpro-ai-context-row" id="cpro-ai-context-row">
                  <div class="cpro-ai-ctx-chip hidden" id="cpro-ai-sel-chip">
                    <span class="cpro-ai-ctx-ico">${uiIcon('edit', 12)}</span>
                    <span class="cpro-ai-ctx-lbl" id="cpro-ai-sel-lbl">Nama Penerima</span>
                    <button type="button" id="btn-cpro-ai-clear-sel" class="cpro-ai-ctx-x" title="Batal pilih (terapkan ke seluruh sertifikat)" aria-label="Batal pilih elemen">×</button>
                  </div>
                  <div class="cpro-ai-ctx-chip is-batch ${batchRows.length > 0 ? '' : 'hidden'}" id="cpro-ai-batch-chip">
                    <span class="cpro-ai-ctx-ico">${uiIcon('users', 12)}</span>
                    <span class="cpro-ai-ctx-lbl" id="cpro-ai-batch-lbl">Massal: ${batchRows.length} peserta</span>
                    <button type="button" id="btn-cpro-ai-clear-batch" class="cpro-ai-ctx-x" title="Kosongkan daftar peserta massal" aria-label="Hapus daftar massal">×</button>
                  </div>
                </div>

                <!-- PLUS QUICK MENU POPOVER -->
                <div class="cpro-ai-plus-menu hidden" id="cpro-ai-plus-menu" role="menu">
                  <button type="button" data-ai-quick="paste-sample">${uiIcon('users', 14)} Tempel Contoh Daftar Nama (Mail Merge)</button>
                  <button type="button" data-ai-quick="scratch-blank">${uiIcon('sparkle', 14)} Buat Sertifikat Baru dari 0</button>
                  <button type="button" data-ai-quick="upload-img">${uiIcon('upload', 14)} Sisipkan Gambar / Logo ke Kanvas</button>
                  <button type="button" data-ai-quick="open-studio">${uiIcon('sliders', 14)} Beralih ke Panel Manual (Studio)</button>
                </div>

                <div class="cpro-ai-composer-box">
                  <textarea id="cpro-ai-chat-input" class="cpro-ai-textarea" rows="2" placeholder="Edit desain pakai bahasa sendiri, buat dari 0, atau paste langsung daftar nama peserta..."></textarea>
                  <div class="cpro-ai-composer-bar">
                    <div class="cpro-ai-bar-left">
                      <button type="button" id="btn-cpro-ai-plus" class="cpro-ai-bar-btn" title="Aksi Cepat (Paste Contoh, Upload Gambar)" aria-label="Menu Tambah">${uiIcon('plus', 16)}</button>
                      <select id="cpro-ai-mode-sel" class="cpro-ai-mini-sel" title="Mode Pemrosesan AI" aria-label="Mode Pemrosesan AI">
                        <option value="auto" ${aiComposerMode === 'auto' ? 'selected' : ''}>Otomatis</option>
                        <option value="scratch" ${aiComposerMode === 'scratch' ? 'selected' : ''}>Buat dari 0</option>
                        <option value="edit" ${aiComposerMode === 'edit' ? 'selected' : ''}>Edit Desain</option>
                        <option value="batch" ${aiComposerMode === 'batch' ? 'selected' : ''}>Mail Merge</option>
                      </select>
                      <select id="cpro-ai-model-sel" class="cpro-ai-mini-sel" title="Pilih Mesin AI" aria-label="Pilih Mesin AI">
                        <option value="" ${aiSelectedApiId === '' ? 'selected' : ''}>Standar AI</option>
                        ${apiVault.map(api => `<option value="${escapeHtml(api.id)}" ${aiSelectedApiId === api.id ? 'selected' : ''}>${escapeHtml((api.label || api.model || api.provider).slice(0, 22))}</option>`).join('')}
                        <option value="__local__" ${aiSelectedApiId === '__local__' ? 'selected' : ''}>Cepat Lokal</option>
                      </select>
                    </div>
                    <button type="button" id="btn-cpro-ai-send" class="cpro-ai-send-btn" title="Kirim Perintah (Enter)" aria-label="Kirim ke AI">
                      ${uiIcon('arrowUp', 16)}
                    </button>
                  </div>
                </div>
              </div>
            </aside>
            <button type="button" id="btn-cpro-ai-collapse" class="cpro-ai-grip-toggle ${aiPaneOpen ? '' : 'is-closed'}" title="${aiPaneOpen ? 'Sembunyikan Panel AI' : 'Tampilkan Panel AI'}" aria-label="Buka/Tutup Panel AI">
              <span class="cpro-ai-grip-dots">⋮⋮</span>
              ${uiIcon(aiPaneOpen ? 'chevronLeft' : 'chevronRight', 13)}
            </button>
          ` : ''}

          <!-- LEFT PANEL: ELEMEN | ASET | LATAR | MASSAL | ATUR -->
          <aside class="cpro-ed-left ${isAiMode || !edLeftOpen ? 'hidden' : ''}" id="cpro-ed-left">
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
                <button type="button" class="cpro-el-tool-btn" data-select-el="headerFoundation"><span class="cpro-tool-ico">${uiIcon('building', 15)}</span> <span>Nama Yayasan</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="headerSchool"><span class="cpro-tool-ico">${uiIcon('school', 15)}</span> <span>Nama Sekolah</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="headerAddress"><span class="cpro-tool-ico">${uiIcon('mapPin', 15)}</span> <span>Alamat Sekolah</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="recipientName"><span class="cpro-tool-ico">${uiIcon('user', 15)}</span> <span>Nama Penerima</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="logoLeft"><span class="cpro-tool-ico">${uiIcon('image', 15)}</span> <span>Logo Sekolah</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="sigDate"><span class="cpro-tool-ico">${uiIcon('calendar', 15)}</span> <span>Tanggal TTD</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="sigTitle"><span class="cpro-tool-ico">${uiIcon('briefcase', 15)}</span> <span>Jabatan Pejabat</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="sigImage"><span class="cpro-tool-ico">${uiIcon('penTool', 15)}</span> <span>Gambar TTD</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="sigName"><span class="cpro-tool-ico">${uiIcon('userCheck', 15)}</span> <span>Nama Pejabat</span></button>
                <button type="button" class="cpro-el-tool-btn" data-select-el="sigNip"><span class="cpro-tool-ico">${uiIcon('hash', 15)}</span> <span>NIP Pejabat</span></button>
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

            <!-- TAB ASET / ELEMEN ALA CANVA (55 ELEMEN VEKTOR SIAP PAKAI) -->
            <div class="cpro-panel-scroll ${leftTab === 'assets' ? '' : 'hidden'}" data-lpanel="assets">
              <div class="cpro-sub-label">${uiIcon('award', 13)} Elemen Desain (${CERTIFICATE_ASSET_LIBRARY.length} Aset)</div>
              <input type="search" id="cpro-asset-search" class="form-control" style="margin:6px 0;font-size:11.5px;height:30px;" placeholder="Cari elemen (pita, sudut, garis, emas)..." value="${escapeHtml(assetSearchQuery)}">
              <div class="cpro-asset-cats" id="cpro-asset-cats">
                ${CERTIFICATE_ASSET_CATEGORIES.map(c => `
                  <button type="button" class="cpro-asset-cat-pill ${c === assetCategory ? 'is-active' : ''}" data-asset-cat="${escapeHtml(c)}">${escapeHtml(c)}</button>
                `).join('')}
              </div>
              <div class="cpro-asset-grid" id="cpro-asset-grid">
                ${CERTIFICATE_ASSET_LIBRARY.filter(a => {
                  const catOk = assetCategory === 'Semua' || a.category === assetCategory;
                  const q = assetSearchQuery.trim().toLowerCase();
                  return catOk && (!q || `${a.name} ${a.category}`.toLowerCase().includes(q));
                }).map(a => `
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
                  <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">
                    <span class="cpro-sub-label" style="margin:0;">${uiIcon('sparkle', 13)} Preset Latar (${CERTIFICATE_BG_PRESETS.length})</span>
                    <button type="button" class="cpro-link-btn" data-open-fpop="bg-preset" title="Buka Studio Visual Preset Latar & Pola">Popup Visual ↗</button>
                  </div>
                  <div class="cpro-asset-cats" id="cpro-bg-preset-cats" style="margin-bottom:5px;">
                    ${CERTIFICATE_BG_PRESET_CATEGORIES.map(c => `
                      <button type="button" class="cpro-asset-cat-pill ${c === bgPresetCategory ? 'is-active' : ''}" data-bg-pcat="${escapeHtml(c)}">${escapeHtml(c)}</button>
                    `).join('')}
                  </div>
                  <div class="cpro-bg-preset-grid" id="cpro-bg-preset-grid">
                    ${CERTIFICATE_BG_PRESETS.filter(bp => bgPresetCategory === 'Semua' || bp.category === bgPresetCategory).slice(0, 12).map(bp => `
                      <button type="button" class="cpro-bg-preset-btn" data-bg-preset="${escapeHtml(bp.id)}" title="${escapeHtml(bp.label)} (${escapeHtml(bp.category)})">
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
                    <option value="aurora" ${config.bgMode === 'aurora' ? 'selected' : ''}>Aurora / Mesh Hangat</option>
                    <option value="duotone" ${config.bgMode === 'duotone' ? 'selected' : ''}>Dua Nada Diagonal Modern</option>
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

                <div class="cert-field">
                  <div style="display:flex;justify-content:space-between;align-items:center;">
                    <span>Pola Tekstur Latar (${CERTIFICATE_BG_PATTERNS.length})</span>
                    <button type="button" class="cpro-link-btn" data-open-fpop="bg-pattern">Visual ↗</button>
                  </div>
                  <select id="bg-pattern" class="form-control">
                    ${CERTIFICATE_BG_PATTERNS.map(p => `<option value="${p.id}" ${(config.bgPattern || 'auto') === p.id ? 'selected' : ''}>${escapeHtml(p.label)}</option>`).join('')}
                  </select>
                </div>

                <div class="cpro-prop-row">
                  <span>Warna Pola Latar</span>
                  <input type="color" id="bg-pat-color" class="cpro-color-pill-input" value="${escapeHtml(config.bgPatternColor || config.secondaryColor || '#d97706')}">
                </div>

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
                      <strong id="fr-lbl-preset">${escapeHtml((CERTIFICATE_FRAME_PRESETS.find(p => p.id === activeFramePresetId)?.label) || `Pilih ${CERTIFICATE_FRAME_PRESETS.length} Preset Mewah`)}</strong>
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
                </div>

                <label class="cpro-autofit-toggle" title="Otomatis mengecilkan ukuran huruf nama peserta yang sangat panjang agar tidak keluar bingkai saat cetak massal">
                  <input type="checkbox" id="cpro-chk-autofit" ${config.autoFitLongName !== false ? 'checked' : ''}>
                  <span>Auto-fit nama panjang (anti kepotong)</span>
                </label>

                <div style="display:flex;gap:5px;margin-top:6px;">
                  <button type="button" id="btn-cpro-add-batch-row" class="btn btn-xs btn-secondary" style="flex:1;">${uiIcon('plus', 12)} Tambah 1 Peserta</button>
                  ${batchRows.length > 0 ? `<button type="button" id="btn-cpro-clear-batch" class="btn btn-xs btn-secondary" title="Kosongkan Data Massal">Reset</button>` : ''}
                </div>

                ${batchRows.length > 0 ? `
                  <div class="cpro-batch-pro-card">
                    <div class="cpro-batch-pro-head">
                      <span><strong>${batchRows.length} Peserta</strong> siap ekspor</span>
                      <button type="button" id="btn-cpro-jump-longest-left" class="cpro-link-btn" title="Cek tata letak peserta dengan nama terpanjang: ${escapeHtml(longestBatchInfo.recipientName)}">
                        Cek Terpanjang (${longestBatchInfo.length} huruf)
                      </button>
                    </div>
                    <div class="cpro-batch-pro-grid">
                      <button type="button" id="btn-cpro-quick-zip-pdf" class="btn btn-xs btn-primary" title="Unduh ZIP berisi 1 file PDF per peserta + rekap CSV">${uiIcon('packageZip', 12)} ZIP PDF</button>
                      <button type="button" id="btn-cpro-quick-zip-png" class="btn btn-xs btn-secondary" title="Unduh ZIP berisi 1 file PNG HD per peserta + rekap CSV">${uiIcon('packageZip', 12)} ZIP PNG</button>
                      <button type="button" id="btn-cpro-quick-zip-jpg" class="btn btn-xs btn-secondary" title="Unduh ZIP berisi 1 file JPG ringan per peserta + rekap CSV">${uiIcon('packageZip', 12)} ZIP JPG</button>
                      <button type="button" id="btn-cpro-quick-recap-xlsx" class="btn btn-xs btn-secondary" title="Export rekap Excel (.xlsx) berisi nomor sertifikat, link QR, & pesan WhatsApp">${uiIcon('fileSpreadsheet', 12)} Rekap .xlsx</button>
                    </div>
                  </div>
                ` : ''}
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
                <div class="cert-row-2">
                  <label class="cert-field">
                    <span>Ukuran Kertas</span>
                    <select id="cpro-set-paper" class="form-control">
                      <option value="a4" ${config.paperSize === 'a4' ? 'selected' : ''}>A4 (297×210 mm)</option>
                      <option value="f4" ${config.paperSize === 'f4' ? 'selected' : ''}>F4 / Folio (330×215 mm)</option>
                      <option value="a5" ${config.paperSize === 'a5' ? 'selected' : ''}>A5 (210×148 mm)</option>
                    </select>
                  </label>
                  <label class="cert-field">
                    <span>Orientasi</span>
                    <select id="cpro-set-orient" class="form-control">
                      <option value="landscape" ${config.orientation !== 'portrait' ? 'selected' : ''}>Landscape</option>
                      <option value="portrait" ${config.orientation === 'portrait' ? 'selected' : ''}>Portrait</option>
                    </select>
                  </label>
                </div>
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

                <!-- HALAMAN BELAKANG (2 SISI — TRANSKRIP NILAI / MATERI / JP) -->
                <div class="cpro-bp-card">
                  <label class="cpro-bp-toggle">
                    <input type="checkbox" id="cpro-bp-enabled" ${config.backPage?.enabled ? 'checked' : ''}>
                    <span><strong>Halaman 2 (Belakang)</strong> · Transkrip Nilai</span>
                  </label>
                  <div id="cpro-bp-editor" class="${config.backPage?.enabled ? '' : 'hidden'}" style="display:flex;flex-direction:column;gap:6px;margin-top:6px;">
                    <div style="display:flex;gap:4px;">
                      <button type="button" id="btn-cpro-bp-view-front" class="btn btn-xs ${activeCertSide === 'front' ? 'btn-primary' : 'btn-secondary'}" style="flex:1;">Hal 1 (Depan)</button>
                      <button type="button" id="btn-cpro-bp-view-back" class="btn btn-xs ${activeCertSide === 'back' ? 'btn-primary' : 'btn-secondary'}" style="flex:1;">Hal 2 (Belakang)</button>
                    </div>
                    <label class="cert-field"><span>Judul Transkrip</span><input type="text" id="cpro-bp-title" class="form-control" value="${escapeHtml(config.backPage?.title || 'TRANSKRIP NILAI & MATERI KEGIATAN')}"></label>
                    <label class="cert-field"><span>Subjudul</span><input type="text" id="cpro-bp-sub" class="form-control" value="${escapeHtml(config.backPage?.subtitle || '')}"></label>
                    <div class="cert-toggles">
                      <label><input type="checkbox" id="cpro-bp-sum" ${config.backPage?.showSummaryRow !== false ? 'checked' : ''}> Total &amp; Rata-rata</label>
                      <label><input type="checkbox" id="cpro-bp-sig" ${config.backPage?.showSignature !== false ? 'checked' : ''}> TTD Belakang</label>
                    </div>
                    <div style="display:flex;justify-content:space-between;align-items:center;">
                      <span style="font-size:11px;font-weight:700;color:#334155;">Daftar Materi &amp; Nilai (${(config.backPage?.rows || []).length})</span>
                      <button type="button" id="btn-cpro-bp-add-row" class="btn btn-xs btn-secondary">${uiIcon('plus', 11)} Baris</button>
                    </div>
                    <div id="cpro-bp-rows-list" class="cpro-bp-rows-list">
                      ${(config.backPage?.rows || []).map((r, idx) => `
                        <div class="cpro-bp-row-item" data-bp-row="${idx}">
                          <input type="text" class="form-control cpro-bp-inp-mat" data-bp-field="materi" value="${escapeHtml(r.materi || '')}" placeholder="Nama materi / kompetensi...">
                          <div class="cpro-bp-row-sub">
                            <input type="text" class="form-control" data-bp-field="jp" value="${escapeHtml(r.jp || '')}" placeholder="JP" title="Jam Pelajaran">
                            <input type="text" class="form-control" data-bp-field="nilai" value="${escapeHtml(r.nilai || '')}" placeholder="Nilai" title="Nilai Angka">
                            <input type="text" class="form-control" data-bp-field="predikat" value="${escapeHtml(r.predikat || '')}" placeholder="Predikat" title="Predikat">
                            <button type="button" class="cpro-bp-del-row" data-bp-del="${idx}" title="Hapus baris">×</button>
                          </div>
                        </div>
                      `).join('')}
                    </div>
                    <label class="cert-field"><span>Catatan Kaki</span><input type="text" id="cpro-bp-notes" class="form-control" value="${escapeHtml(config.backPage?.notes || '')}"></label>
                  </div>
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

              <!-- Grid, Ruler, Safe Margin & Snapping -->
              <div class="cpro-st-group">
                <button type="button" id="btn-ed-grid" class="cpro-tb-btn ${showGrid ? 'is-active' : ''}" title="Tampilkan / Sembunyikan Grid" aria-label="Toggle Grid">${uiIcon('grid', 17)}</button>
                <button type="button" id="btn-ed-ruler" class="cpro-tb-btn ${showRuler ? 'is-active' : ''}" title="Tampilkan / Sembunyikan Penggaris (Ruler)" aria-label="Toggle Penggaris">${uiIcon('ruler', 17)}</button>
                <button type="button" id="btn-ed-safe-margin" class="cpro-tb-btn ${showSafeMargin ? 'is-active' : ''}" title="Panduan Area Aman Cetak (Bleed / Safe Margin)" aria-label="Toggle Area Aman Cetak">${uiIcon('borders', 17)}</button>
                <button type="button" id="btn-ed-snap-grid" class="cpro-tb-btn ${snapToGrid ? 'is-active' : ''}" title="Snap to Grid" aria-label="Snap ke Grid">${uiIcon('magnet', 17)}</button>
                <button type="button" id="btn-ed-snap-obj" class="cpro-tb-btn ${snapToObject ? 'is-active' : ''}" title="Snap to Object" aria-label="Snap ke Objek">${uiIcon('magnetObj', 17)}</button>
                <button type="button" id="btn-ed-smart-guides" class="cpro-tb-btn ${smartGuidesEnabled ? 'is-active' : ''}" title="Smart Guides (Garis Bantu Otomatis)" aria-label="Smart Guides">${uiIcon('smartGuides', 17)}</button>
              </div>
              <span class="cpro-tb-sep" role="separator"></span>

              ${config.backPage?.enabled ? `
                <div class="cpro-page-switcher" id="cpro-page-switcher" role="tablist" aria-label="Pilih Sisi Sertifikat">
                  <button type="button" class="cpro-pg-btn ${activeCertSide === 'front' ? 'is-active' : ''}" data-cpro-side="front" title="Edit Halaman 1 (Depan)">Hal 1</button>
                  <button type="button" class="cpro-pg-btn ${activeCertSide === 'back' ? 'is-active' : ''}" data-cpro-side="back" title="Pratinjau Halaman 2 (Transkrip Belakang)">Hal 2</button>
                </div>
                <span class="cpro-tb-sep" role="separator"></span>
              ` : ''}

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
                  <button type="button" id="btn-cpro-pages-grid" class="cpro-tb-btn ${batchPagesGridOpen ? 'is-active' : ''}" title="Lihat Semua Halaman Sertifikat (Grid View)" aria-label="Lihat Semua Halaman">${uiIcon('grid', 16)}</button>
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

            <!-- LIVE MULTI-PAGE MAIL MERGE GRID VIEW (SEMUA HALAMAN SERTIFIKAT ALA CANVA) -->
            <div id="cpro-pages-grid-overlay" class="cpro-pages-grid-overlay ${batchPagesGridOpen && batchRows.length > 0 ? '' : 'hidden'}" aria-label="Tampilan Semua Halaman Sertifikat">
              <div class="cpro-pages-grid-head">
                <div class="cpro-pages-grid-title">
                  <strong>${uiIcon('grid', 15)} Semua Halaman Sertifikat (<span id="cpro-pages-count">${batchRows.length}</span>)</strong>
                  <small>Setiap halaman dirender live secara individual — klik kartu mana saja untuk mengedit di kanvas.</small>
                </div>
                <div class="cpro-pages-grid-tools">
                  <input type="search" id="cpro-pages-search" class="form-control cpro-pages-search" placeholder="Filter kelas / nama (cth: X DPIB)..." value="${escapeHtml(batchPagesFilter)}">
                  <button type="button" id="btn-cpro-pages-pdf" class="btn btn-xs btn-primary">${uiIcon('filePdf', 13)} Unduh PDF (${batchRows.length} Hal)</button>
                  <button type="button" id="btn-cpro-pages-zip" class="btn btn-xs btn-secondary">${uiIcon('packageZip', 13)} ZIP PDF</button>
                  <button type="button" id="btn-cpro-pages-close" class="btn btn-xs btn-secondary">${uiIcon('x', 13)} Tutup Grid</button>
                </div>
              </div>
              <div class="cpro-pages-grid-body" id="cpro-pages-grid-body"></div>
            </div>

            <!-- CUSTOM CANVAS RIGHT-CLICK CONTEXT MENU (ICON-ONLY, SCOPED TO CANVAS ONLY) -->
            <div id="cpro-ctx-menu" class="cpro-ctx-menu hidden" role="menu" aria-label="Menu Konteks Kanvas CertiPro"></div>

            <!-- PREFLIGHT PRA-CETAK MODAL OVERLAY -->
            <div id="cpro-preflight-pop" class="cpro-preflight-pop hidden" role="dialog" aria-label="Audit Pra-Cetak CertiPro">
              <div class="cpro-preflight-head">
                <strong>${uiIcon('fileCheck', 15)} Audit Pra-Cetak (Preflight)</strong>
                <button type="button" id="btn-cpro-pf-close" class="cpro-dock-btn" aria-label="Tutup">${uiIcon('x', 13)}</button>
              </div>
              <div id="cpro-preflight-body" class="cpro-preflight-body"></div>
              <div class="cpro-preflight-foot">
                <button type="button" id="btn-cpro-pf-safe" class="btn btn-xs btn-secondary">${uiIcon('borders', 12)} Toggle Safe Margin</button>
                <button type="button" id="btn-cpro-pf-pdf" class="btn btn-xs btn-primary">${uiIcon('filePdf', 12)} Lanjut Unduh PDF</button>
              </div>
            </div>

            <!-- INLINE QUICK-EDIT BAR FOR ACTIVE BATCH PARTICIPANT -->
            <div id="cpro-batch-edit-pop" class="cpro-batch-edit-pop hidden" aria-label="Edit Cepat Peserta Massal">
              <div class="cpro-batch-edit-grid">
                <label class="cert-field"><span>Nama Peserta</span><input type="text" id="cpro-qedit-name" class="form-control" placeholder="Nama lengkap..."></label>
                <label class="cert-field"><span>Predikat / Peran</span><input type="text" id="cpro-qedit-role" class="form-control" placeholder="JUARA I / PESERTA..."></label>
                <label class="cert-field"><span>Kelas / Asal</span><input type="text" id="cpro-qedit-extra" class="form-control" placeholder="XI TKJ 1..."></label>
                <label class="cert-field"><span>Nomor Sertifikat (Opsional)</span><input type="text" id="cpro-qedit-nomor" class="form-control" placeholder="Kosongkan untuk nomor otomatis..."></label>
              </div>
              <div class="cpro-batch-edit-actions">
                <button type="button" id="btn-cpro-qedit-del" class="btn btn-xs btn-secondary cpro-danger-text" title="Hapus peserta ini dari daftar massal">${uiIcon('trash', 12)} Hapus Baris</button>
                <div style="display:flex;gap:6px;">
                  <button type="button" id="btn-cpro-qedit-cancel" class="btn btn-xs btn-secondary">Batal</button>
                  <button type="button" id="btn-cpro-qedit-save" class="btn btn-xs btn-primary">${uiIcon('check', 12)} Simpan Perubahan</button>
                </div>
              </div>
            </div>

            <!-- BOTTOM PARTICIPANT PREVIEW & NAVIGATION DOCK (BATCH MODE) -->
            <div id="cpro-batch-dock" class="cpro-batch-dock ${batchRows.length > 0 ? '' : 'hidden'}" aria-label="Navigasi Preview Peserta Massal">
              <div class="cpro-dock-nav">
                <button type="button" id="btn-cpro-dock-prev" class="cpro-dock-btn" title="Peserta Sebelumnya" aria-label="Peserta Sebelumnya">${uiIcon('chevronLeft', 14)}</button>
                <span id="cpro-dock-counter" class="cpro-dock-counter">${batchPreviewIdx + 1} / ${Math.max(1, batchRows.length)}</span>
                <button type="button" id="btn-cpro-dock-next" class="cpro-dock-btn" title="Peserta Berikutnya" aria-label="Peserta Berikutnya">${uiIcon('chevronRight', 14)}</button>
              </div>
              <div class="cpro-dock-info">
                <strong id="cpro-dock-name" title="${escapeHtml(activeBatchItem?.recipientName || '')}">${escapeHtml(activeBatchItem?.recipientName || '-')}</strong>
                <span id="cpro-dock-meta">${escapeHtml([activeBatchItem?.roleBadge, activeBatchItem?.nomorSertifikat].filter(Boolean).join(' · '))}</span>
                <span id="cpro-dock-autofit" class="cpro-autofit-badge hidden" title="Ukuran font nama otomatis diperkecil agar muat rapi di dalam bingkai"></span>
              </div>
              <div class="cpro-dock-tools">
                <input type="search" id="cpro-dock-jump" class="cpro-dock-jump" list="cpro-dock-datalist" placeholder="Cari nama / #no..." title="Ketik nama atau nomor urut peserta lalu tekan Enter">
                <datalist id="cpro-dock-datalist">
                  ${batchPreviewItems.slice(0, 300).map((it, idx) => `<option value="${idx + 1}. ${escapeHtml(it.recipientName)}"></option>`).join('')}
                </datalist>
                <button type="button" id="btn-cpro-dock-pages" class="cpro-dock-chip is-accent" title="Tampilkan semua halaman sertifikat dalam tampilan grid visual">${uiIcon('grid', 13)} <span>Semua (${batchRows.length})</span></button>
                <button type="button" id="btn-cpro-dock-longest" class="cpro-dock-chip" title="Lompat ke peserta dengan nama terpanjang (${escapeHtml(longestBatchInfo.recipientName)})">${uiIcon('expandText', 13)} <span>Terpanjang</span></button>
                <button type="button" id="btn-cpro-dock-edit" class="cpro-dock-chip" title="Edit cepat data peserta ini tanpa upload ulang Excel">${uiIcon('edit', 13)} <span>Edit</span></button>
                <button type="button" id="btn-cpro-dock-wa" class="cpro-dock-chip" title="Salin pesan WhatsApp + link verifikasi QR untuk peserta ini">${uiIcon('copy', 13)} <span>Salin WA</span></button>
              </div>
            </div>

            <div id="cpro-progress-wrap" class="cert-progress-wrap hidden">
              <div class="cert-progress-head">
                <div class="cert-progress-text" id="cpro-progress-text">Memproses...</div>
                <button type="button" id="btn-cpro-prog-cancel" class="btn btn-xs btn-secondary hidden">Batal</button>
              </div>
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
              <button type="button" class="cpro-ptab ${rightTab === 'layers' ? 'is-active' : ''}" data-rtab="layers" title="Daftar Susunan Layer">Layer</button>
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
                <div class="cpro-sub-label" style="margin-top:4px;">Ubah Warna / Nuansa Elemen</div>
                <div class="cpro-tint-row">
                  <button type="button" class="cpro-tint-dot" data-img-tint="0,100,100" title="Warna Asli" style="background:linear-gradient(135deg,#cbd5e1,#64748b);">↺</button>
                  <button type="button" class="cpro-tint-dot" data-img-tint="38,140,105" title="Nuansa Emas" style="background:#eab308;"></button>
                  <button type="button" class="cpro-tint-dot" data-img-tint="130,130,96" title="Nuansa Zamrud" style="background:#059669;"></button>
                  <button type="button" class="cpro-tint-dot" data-img-tint="335,145,92" title="Nuansa Marun / Rubi" style="background:#be123c;"></button>
                  <button type="button" class="cpro-tint-dot" data-img-tint="210,135,98" title="Nuansa Biru Royal" style="background:#1d4ed8;"></button>
                  <button type="button" class="cpro-tint-dot" data-img-tint="265,130,98" title="Nuansa Ungu" style="background:#7c3aed;"></button>
                  <button type="button" class="cpro-tint-dot" data-img-tint="0,0,42" title="Nuansa Hitam Elegan" style="background:#18181b;"></button>
                </div>
                <label class="cpro-range-field">
                  <div><span>Geser Warna (Hue)</span><span id="rp-img-hue-lbl">0°</span></div>
                  <input type="range" id="rp-img-hue" min="0" max="360" step="2" value="0">
                </label>
                <div class="cert-row-2">
                  <label class="cert-field"><span>Saturasi (%)</span><input type="number" id="rp-img-sat" class="form-control" min="0" max="250" step="5" value="100"></label>
                  <label class="cert-field"><span>Kecerahan (%)</span><input type="number" id="rp-img-bri" class="form-control" min="30" max="180" step="5" value="100"></label>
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
                <div class="cert-field">
                  <div style="display:flex;justify-content:space-between;align-items:center;">
                    <span>Font &amp; Preview</span>
                    <label class="cpro-font-upload-btn" title="Unggah file font lokal (.ttf, .otf, .woff2, .woff)">
                      ${uiIcon('upload', 11)} <span>Upload Font</span>
                      <input type="file" id="rp-font-upload-inp" accept=".ttf,.otf,.woff2,.woff" class="hidden">
                    </label>
                  </div>
                  <select id="rp-font" class="form-control">
                    ${getAllCertificateFonts().map(f => `<option value='${escapeHtml(f.family)}' style='font-family:${escapeHtml(f.family)};'>${escapeHtml(f.label)}</option>`).join('')}
                  </select>
                  <div id="rp-font-preview-sample" class="cpro-font-preview-sample">Ahmad Fauzi · Piagam 2026</div>
                  ${loadCustomFontsList().length > 0 ? `
                    <div class="cpro-custom-fonts-chips" id="rp-custom-fonts-chips">
                      ${loadCustomFontsList().map(cf => `
                        <span class="cpro-font-chip">
                          <span style='font-family:"${escapeHtml(cf.familyName)}", serif;'>${escapeHtml(cf.label)}</span>
                          <button type="button" data-del-cfont="${escapeHtml(cf.id)}" title="Hapus font kustom">×</button>
                        </span>
                      `).join('')}
                    </div>
                  ` : ''}
                </div>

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

            <!-- TAB LAYER VISUAL (ALA CANVA / FIGMA) -->
            <div class="cpro-panel-scroll ${rightTab === 'layers' ? '' : 'hidden'}" data-rpanel="layers">
              <div class="cpro-layers-head-tools">
                <input type="search" id="rp-layer-search" class="form-control" style="height:28px;font-size:11.5px;" placeholder="Cari layer..." value="${escapeHtml(layerSearchQuery)}">
                <button type="button" id="btn-rp-layers-show-all" class="btn btn-xs btn-secondary hidden" title="Tampilkan semua elemen tersembunyi">Tampilkan</button>
              </div>
              <div class="cpro-layers-hint">Seret baris atau klik ↑↓ untuk ubah urutan. Klik 2× nama untuk ubah label.</div>
              <div id="rp-layer-list" class="cpro-layer-list" role="list" aria-label="Daftar Layer Kanvas"></div>
            </div>
          </aside>
        </div>

        <!-- FLOATING DRAGGABLE VISUAL POPUP: STUDIO BINGKAI (32 PRESET, 18 MODEL, 14 MATERIAL, 12 SERAT) -->
        <div id="cpro-frame-popup" class="cpro-vpop ${framePopupOpen ? '' : 'hidden'}" style="left:${framePopupPos.left}px; top:${framePopupPos.top}px;">
          <div class="cpro-vpop-head" id="cpro-vpop-drag" title="Tahan & geser popup ke posisi nyaman">
            <div class="cpro-vpop-title">
              <span class="cpro-vpop-grip">⋮⋮</span>
              <strong>Studio Visual Latar &amp; Bingkai</strong>
              <small>Geser popup bebas</small>
            </div>
            <button type="button" id="btn-cpro-vpop-close" class="cpro-vpop-close" title="Tutup">✕</button>
          </div>
          <div class="cpro-vpop-tabs">
            <button type="button" class="cpro-vpop-tab ${framePopupTab === 'preset' ? 'is-active' : ''}" data-fpoptab="preset">Bingkai (${CERTIFICATE_FRAME_PRESETS.length})</button>
            <button type="button" class="cpro-vpop-tab ${framePopupTab === 'style' ? 'is-active' : ''}" data-fpoptab="style">Model (${CERTIFICATE_FRAME_STYLES.length})</button>
            <button type="button" class="cpro-vpop-tab ${framePopupTab === 'finish' ? 'is-active' : ''}" data-fpoptab="finish">Material (${CERTIFICATE_FRAME_FINISHES.length})</button>
            <button type="button" class="cpro-vpop-tab ${framePopupTab === 'texture' ? 'is-active' : ''}" data-fpoptab="texture">Serat (${CERTIFICATE_FRAME_TEXTURES.length})</button>
            <button type="button" class="cpro-vpop-tab ${framePopupTab === 'bg-preset' ? 'is-active' : ''}" data-fpoptab="bg-preset">Latar (${CERTIFICATE_BG_PRESETS.length})</button>
            <button type="button" class="cpro-vpop-tab ${framePopupTab === 'bg-pattern' ? 'is-active' : ''}" data-fpoptab="bg-pattern">Pola (${CERTIFICATE_BG_PATTERNS.length})</button>
          </div>
          <div id="cpro-vpop-cats" class="cpro-vpop-cats ${framePopupTab === 'preset' || framePopupTab === 'bg-preset' ? '' : 'hidden'}"></div>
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

      // Sinkronkan context chip Mode AI agar selalu menampilkan elemen aktif di kanvas
      const aiSelChip = host.querySelector('#cpro-ai-sel-chip');
      const aiSelLbl = host.querySelector('#cpro-ai-sel-lbl');
      if (aiSelChip && aiSelLbl) {
        if (isMulti) {
          aiSelLbl.textContent = `${activeIds.length} elemen dipilih`;
          aiSelChip.classList.remove('hidden');
        } else if (cur) {
          aiSelLbl.textContent = cur.label || cur.text || cur.id;
          aiSelChip.classList.remove('hidden');
        } else {
          aiSelChip.classList.add('hidden');
        }
      }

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
      const isBoxOnly = ['logoLeft', 'logoRight', 'sigImage', 'qrBlock'].includes(cur.id) || isImage;
      const isShape = Boolean(cur.kind && String(cur.id).startsWith('shape_'));
      const isVectorPath = Boolean(cur.isVectorPath || String(cur.id).startsWith('path_'));
      const cfgKey = CONFIG_KEY_BY_EL_ID[cur.id];
      const isCustomTxt = Boolean(cur.isCustomText || String(cur.id).startsWith('custom_'));
      const isTextLike = Boolean(cfgKey || isCustomTxt);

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
          const hueEl = host.querySelector('#rp-img-hue');
          const hueLbl = host.querySelector('#rp-img-hue-lbl');
          const satEl = host.querySelector('#rp-img-sat');
          const briEl = host.querySelector('#rp-img-bri');
          const hVal = Number(cur.hueRotate) || 0;
          if (hueEl) hueEl.value = hVal;
          if (hueLbl) hueLbl.textContent = `${hVal}°`;
          if (satEl) satEl.value = Number.isFinite(Number(cur.saturate)) ? Number(cur.saturate) : 100;
          if (briEl) briEl.value = Number.isFinite(Number(cur.brightness)) ? Number(cur.brightness) : 100;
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
      const fontPreview = host.querySelector('#rp-font-preview-sample');
      if (fontPreview) {
        fontPreview.style.fontFamily = cur.fontFamily || config.fontFamily || 'serif';
        fontPreview.style.fontWeight = cur.bold ? '700' : '400';
        fontPreview.style.fontStyle = cur.italic ? 'italic' : 'normal';
      }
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

      renderLayersPanel();
    };

    const layerKindIcon = (kind) => {
      if (kind === 'image') return uiIcon('image', 13);
      if (kind === 'shape') return uiIcon('shapes', 13);
      if (kind === 'path') return uiIcon('spline', 13);
      if (kind === 'logo') return uiIcon('award', 13);
      if (kind === 'signature') return uiIcon('signature', 13);
      if (kind === 'qr') return uiIcon('qrCode', 13);
      return uiIcon('doc', 13);
    };

    const renderLayersPanel = () => {
      const listEl = host.querySelector('#rp-layer-list');
      if (!listEl) return;
      const allLayers = getVisualLayerList(config);
      const hiddenCount = allLayers.filter(l => !l.visible && l.id !== 'qrBlock').length;
      const showAllBtn = host.querySelector('#btn-rp-layers-show-all');
      if (showAllBtn) {
        showAllBtn.classList.toggle('hidden', hiddenCount === 0);
        showAllBtn.textContent = `Tampil (${hiddenCount})`;
      }
      const q = layerSearchQuery.trim().toLowerCase();
      const filtered = q ? allLayers.filter(l => `${l.label} ${l.kind} ${l.id}`.toLowerCase().includes(q)) : allLayers;
      if (filtered.length === 0) {
        listEl.innerHTML = `<div class="cpro-layer-empty">Tidak ada layer yang cocok.</div>`;
        return;
      }

      listEl.innerHTML = filtered.map((l, idx) => {
        const isSel = selectedIds.has(l.id) || selectedId === l.id;
        return `
          <div class="cpro-layer-row ${isSel ? 'is-selected' : ''} ${!l.visible ? 'is-hidden-layer' : ''} ${l.locked ? 'is-locked-layer' : ''}"
               draggable="true" data-layer-id="${escapeHtml(l.id)}" role="listitem">
            <span class="cpro-layer-ico" title="${escapeHtml(l.kind)}">${layerKindIcon(l.kind)}</span>
            <span class="cpro-layer-name" data-layer-rename="${escapeHtml(l.id)}" title="${escapeHtml(l.label)} (Klik 2× untuk ganti nama)">${escapeHtml(l.label)}</span>
            ${l.groupId ? `<span class="cpro-layer-grp" title="Objek dalam Grup">G</span>` : ''}
            <div class="cpro-layer-acts">
              <button type="button" class="cpro-layer-btn" data-layer-up="${escapeHtml(l.id)}" ${idx === 0 ? 'disabled' : ''} title="Naik 1 Layer (Maju)" aria-label="Naik 1 Layer">${uiIcon('chevronUp', 12)}</button>
              <button type="button" class="cpro-layer-btn" data-layer-down="${escapeHtml(l.id)}" ${idx === filtered.length - 1 ? 'disabled' : ''} title="Turun 1 Layer (Mundur)" aria-label="Turun 1 Layer">${uiIcon('chevronDown', 12)}</button>
              <button type="button" class="cpro-layer-btn ${!l.visible ? 'is-flagged' : ''}" data-layer-vis="${escapeHtml(l.id)}" title="${l.visible ? 'Sembunyikan' : 'Tampilkan'}" aria-label="Tampilkan atau Sembunyikan">${uiIcon(l.visible ? 'eye' : 'eyeOff', 12)}</button>
              <button type="button" class="cpro-layer-btn ${l.locked ? 'is-flagged' : ''}" data-layer-lock="${escapeHtml(l.id)}" title="${l.locked ? 'Buka Kunci' : 'Kunci Objek'}" aria-label="Kunci atau Buka Kunci">${uiIcon(l.locked ? 'lock' : 'unlock', 12)}</button>
            </div>
          </div>
        `;
      }).join('');

      let draggingLayerId = null;
      listEl.querySelectorAll('.cpro-layer-row').forEach(row => {
        const lid = row.dataset.layerId;
        row.addEventListener('click', (e) => {
          if (e.target.closest('button, input')) return;
          if (e.shiftKey || e.ctrlKey || e.metaKey) {
            toggleElementInSelection(lid);
          } else {
            setSingleSelection(lid);
          }
          syncRightInspector();
          void redrawEditor();
        });
        row.addEventListener('dragstart', (e) => {
          draggingLayerId = lid;
          row.classList.add('is-dragging');
          if (e.dataTransfer) {
            e.dataTransfer.effectAllowed = 'move';
            e.dataTransfer.setData('text/plain', lid);
          }
        });
        row.addEventListener('dragend', () => {
          draggingLayerId = null;
          listEl.querySelectorAll('.cpro-layer-row').forEach(r => r.classList.remove('is-dragging', 'is-drag-over'));
        });
        row.addEventListener('dragover', (e) => {
          e.preventDefault();
          if (draggingLayerId && draggingLayerId !== lid) row.classList.add('is-drag-over');
        });
        row.addEventListener('dragleave', () => row.classList.remove('is-drag-over'));
        row.addEventListener('drop', (e) => {
          e.preventDefault();
          row.classList.remove('is-drag-over');
          const srcId = draggingLayerId || e.dataTransfer?.getData('text/plain');
          if (!srcId || srcId === lid) return;
          pushUndo();
          moveLayerInVisualOrder(config, srcId, lid);
          persistConfig();
          syncRightInspector();
          void redrawEditor();
        });
      });

      // Double-click inline rename pada nama layer
      listEl.querySelectorAll('[data-layer-rename]').forEach(span => {
        span.addEventListener('dblclick', (e) => {
          e.stopPropagation();
          const lid = span.dataset.layerRename;
          const ref = getElementRefById(lid);
          if (!ref) return;
          const inp = document.createElement('input');
          inp.type = 'text';
          inp.className = 'cpro-layer-rename-inp';
          inp.value = String(ref.label || lid);
          span.replaceWith(inp);
          inp.focus();
          inp.select();
          const commit = () => {
            const nextVal = inp.value.trim();
            if (nextVal && nextVal !== ref.label) {
              pushUndo();
              renameCanvasObject(config, lid, nextVal);
              persistConfig();
            }
            syncRightInspector();
          };
          inp.addEventListener('blur', commit);
          inp.addEventListener('keydown', (ev) => {
            if (ev.key === 'Enter') { ev.preventDefault(); inp.blur(); }
            else if (ev.key === 'Escape') { ev.preventDefault(); syncRightInspector(); }
          });
        });
      });

      listEl.querySelectorAll('[data-layer-up]').forEach(btn => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          pushUndo();
          reorderLayers(config, [btn.dataset.layerUp], 'forward');
          persistConfig(); syncRightInspector(); void redrawEditor();
        });
      });
      listEl.querySelectorAll('[data-layer-down]').forEach(btn => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          pushUndo();
          reorderLayers(config, [btn.dataset.layerDown], 'backward');
          persistConfig(); syncRightInspector(); void redrawEditor();
        });
      });
      listEl.querySelectorAll('[data-layer-vis]').forEach(btn => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          const lid = btn.dataset.layerVis;
          const ref = getElementRefById(lid);
          if (!ref) return;
          pushUndo();
          if (lid === 'qrBlock') {
            if (config.showQr !== true) {
              void authorizeCapLegalOnlyAction().then(() => { syncRightInspector(); void redrawEditor(); });
              return;
            }
            setObjectsVisible(config, [lid], ref.visible === false);
          } else {
            setObjectsVisible(config, [lid], ref.visible === false);
          }
          persistConfig(); syncRightInspector(); void redrawEditor();
        });
      });
      listEl.querySelectorAll('[data-layer-lock]').forEach(btn => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          const lid = btn.dataset.layerLock;
          const ref = getElementRefById(lid);
          if (!ref) return;
          pushUndo();
          setObjectsLocked(config, [lid], !ref.locked);
          persistConfig(); syncRightInspector(); void redrawEditor();
        });
      });
    };

    host.querySelector('#rp-layer-search')?.addEventListener('input', (e) => {
      layerSearchQuery = e.target.value;
      renderLayersPanel();
    });
    host.querySelector('#btn-rp-layers-show-all')?.addEventListener('click', () => {
      pushUndo();
      const hiddenIds = getVisualLayerList(config).filter(l => !l.visible && l.id !== 'qrBlock').map(l => l.id);
      setObjectsVisible(config, hiddenIds, true);
      persistConfig(); syncRightInspector(); void redrawEditor();
      showToast(`${hiddenIds.length} elemen tersembunyi ditampilkan kembali.`, 'info');
    });

    const syncBatchDockUi = (item, autoFitInfo = null) => {
      if (batchRows.length === 0) return;
      const total = batchRows.length;
      const idx = Math.max(0, Math.min(batchPreviewIdx, total - 1));
      const bl = host.querySelector('#cpro-batch-lbl');
      if (bl) bl.textContent = `${idx + 1}/${total}`;
      const dc = host.querySelector('#cpro-dock-counter');
      if (dc) dc.textContent = `${idx + 1} / ${total}`;
      const dn = host.querySelector('#cpro-dock-name');
      if (dn) {
        dn.textContent = item?.recipientName || '-';
        dn.title = item?.recipientName || '';
      }
      const dm = host.querySelector('#cpro-dock-meta');
      if (dm) dm.textContent = [item?.roleBadge, item?.nomorSertifikat].filter(Boolean).join(' · ');
      const prevBtn = host.querySelector('#btn-cpro-dock-prev');
      const nextBtn = host.querySelector('#btn-cpro-dock-next');
      if (prevBtn) prevBtn.disabled = idx <= 0;
      if (nextBtn) nextBtn.disabled = idx >= total - 1;
      const afEl = host.querySelector('#cpro-dock-autofit');
      if (afEl) {
        if (autoFitInfo?.fitted) {
          afEl.textContent = `Auto-fit ${autoFitInfo.fontSize}px`;
          afEl.classList.remove('hidden');
        } else {
          afEl.classList.add('hidden');
        }
      }
      const testScanBtn = container.querySelector('#act-cpro-test-scan');
      if (testScanBtn && item?.verification?.verificationId) {
        testScanBtn.dataset.vid = item.verification.verificationId;
      }
    };

    const redrawEditor = async () => {
      const seq = ++renderSeq;
      const item = getCurrentItem();
      const school = getActiveUnitSchool();
      if (seq !== renderSeq) return;
      if (activeCertSide === 'back' && config.backPage?.enabled) {
        lastHitBoxes = await renderCertificateBackPageToCanvas(canvas, config, item, school, {
          interactive: true,
          previewMode: canvasPreviewMode,
          showSafeMargin
        });
        host.querySelector('#cpro-float-pill')?.classList.add('hidden');
      } else {
        activeCertSide = 'front';
        lastHitBoxes = await renderCertificateToCanvas(canvas, config, item, school, {
          interactive: true,
          previewMode: canvasPreviewMode,
          selectedId,
          selectedIds,
          showGrid: showGrid && !canvasPreviewMode,
          showSafeMargin,
          smartGuides: activeSmartGuides,
          marqueeRect,
          cropState,
          vectorEditState,
          draftPath
        });
        positionFloatPill();
      }
      syncBatchDockUi(item, lastHitBoxes?.autoFitInfo || null);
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
    bindTopClick('#btn-cpro-save-tpl', () => {
      saveConfigAsCustomTemplate(config, `${config.title || 'Sertifikat'} Pribadi`);
    });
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
    bindTopClick('#act-cpro-dl-jpg', async () => { dlMenu?.classList.add('hidden'); await exportJpgAction(); });
    bindTopClick('#act-cpro-dl-pdf', async () => { dlMenu?.classList.add('hidden'); await exportPdfAction(); });
    bindTopClick('#act-cpro-dl-zip-pdf', async () => { dlMenu?.classList.add('hidden'); await exportBatchZipAction('pdf'); });
    bindTopClick('#act-cpro-dl-zip-png', async () => { dlMenu?.classList.add('hidden'); await exportBatchZipAction('png'); });
    bindTopClick('#act-cpro-dl-zip-jpg', async () => { dlMenu?.classList.add('hidden'); await exportBatchZipAction('jpg'); });
    bindTopClick('#act-cpro-dl-recap-xlsx', async () => { dlMenu?.classList.add('hidden'); await exportBatchRecapAction('xlsx'); });
    bindTopClick('#act-cpro-dl-recap-csv', async () => { dlMenu?.classList.add('hidden'); await exportBatchRecapAction('csv'); });
    bindTopClick('#act-cpro-dl-json', () => { dlMenu?.classList.add('hidden'); exportCurrentProjectJson(); });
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
    bindTopClick('#btn-cpro-preflight', async () => {
      const pfPop = host.querySelector('#cpro-preflight-pop');
      const pfBody = host.querySelector('#cpro-preflight-body');
      if (!pfPop || !pfBody) return;
      // Pastikan hitBoxes halaman depan segar
      const school = getActiveUnitSchool();
      const item = getCurrentItem();
      const { W, H } = getDocDimensions(config);
      let frontBoxes = lastHitBoxes;
      if (activeCertSide === 'back') {
        const off = document.createElement('canvas');
        frontBoxes = await renderCertificateToCanvas(off, config, item, school, { interactive: false });
      }
      const res = runCertificatePreflightChecks(config, frontBoxes, W, H, {
        item,
        isBatch: batchRows.length > 0
      });
      const badgeCls = res.errorCount > 0 ? 'is-error' : (res.warnCount > 0 ? 'is-warn' : 'is-ok');
      const badgeTxt = res.errorCount > 0
        ? `${res.errorCount} Masalah Kritis · ${res.warnCount} Peringatan`
        : (res.warnCount > 0 ? `${res.warnCount} Peringatan Pra-Cetak` : 'Semua Pemeriksaan Siap Cetak ✓');
      pfBody.innerHTML = `
        <div class="cpro-pf-summary ${badgeCls}">${escapeHtml(badgeTxt)}</div>
        <div class="cpro-pf-meta">Kertas: <strong>${escapeHtml((config.paperSize || 'a4').toUpperCase())} ${config.orientation === 'portrait' ? 'Portrait' : 'Landscape'}</strong> · ${config.backPage?.enabled ? '2 Sisi (Depan + Belakang)' : '1 Sisi'}${batchRows.length > 0 ? ` · ${batchRows.length} Peserta` : ''}</div>
        ${res.issues.length === 0 ? `<div class="cpro-pf-ok-msg">Tidak ditemukan kendala tata letak, placeholder, maupun resolusi gambar.</div>` : `
          <div class="cpro-pf-list">
            ${res.issues.map(iss => `
              <div class="cpro-pf-item is-${iss.severity}">
                <strong>${iss.severity === 'error' ? '✕' : (iss.severity === 'warn' ? '⚠' : 'ℹ')} ${escapeHtml(iss.title)}</strong>
                <p>${escapeHtml(iss.detail)}</p>
              </div>
            `).join('')}
          </div>
        `}
      `;
      pfPop.classList.remove('hidden');
    });
    host.querySelector('#btn-cpro-pf-close')?.addEventListener('click', () => host.querySelector('#cpro-preflight-pop')?.classList.add('hidden'));
    host.querySelector('#btn-cpro-pf-safe')?.addEventListener('click', () => {
      showSafeMargin = !showSafeMargin;
      host.querySelector('#btn-ed-safe-margin')?.classList.toggle('is-active', showSafeMargin);
      void redrawEditor();
    });
    host.querySelector('#btn-cpro-pf-pdf')?.addEventListener('click', async () => {
      host.querySelector('#cpro-preflight-pop')?.classList.add('hidden');
      await exportPdfAction();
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
    const renderAssetGridFiltered = () => {
      const grid = host.querySelector('#cpro-asset-grid');
      if (!grid) return;
      const q = assetSearchQuery.trim().toLowerCase();
      const filtered = CERTIFICATE_ASSET_LIBRARY.filter(a => {
        const catOk = assetCategory === 'Semua' || a.category === assetCategory;
        return catOk && (!q || `${a.name} ${a.category}`.toLowerCase().includes(q));
      });
      grid.innerHTML = filtered.length === 0
        ? `<div style="grid-column:1/-1;text-align:center;font-size:11.5px;color:#64748b;padding:18px 8px;">Elemen tidak ditemukan. Coba kata kunci lain (mis. pita, sudut, garis, emas).</div>`
        : filtered.map(a => `
            <button type="button" class="cpro-asset-card" data-add-asset="${escapeHtml(a.id)}" title="Pasang ${escapeHtml(a.name)} ke kanvas">
              <img src="${escapeHtml(a.src)}" alt="${escapeHtml(a.name)}" loading="lazy">
              <span>${escapeHtml(a.name)}</span>
            </button>
          `).join('');
      bindAssetCards();
    };
    host.querySelector('#cpro-asset-search')?.addEventListener('input', (e) => {
      assetSearchQuery = e.target.value;
      renderAssetGridFiltered();
    });
    host.querySelectorAll('[data-asset-cat]').forEach(btn => {
      btn.addEventListener('click', () => {
        assetCategory = btn.dataset.assetCat;
        host.querySelectorAll('[data-asset-cat]').forEach(b => b.classList.toggle('is-active', b === btn));
        renderAssetGridFiltered();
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
      setVal('#bg-pat-color', config.bgPatternColor || config.secondaryColor || '#d97706');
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
      } else if (framePopupTab === 'bg-preset') {
        items = CERTIFICATE_BG_PRESETS.filter(p => bgPresetCategory === 'Semua' || p.category === bgPresetCategory);
        activeId = '';
      } else if (framePopupTab === 'bg-pattern') {
        items = CERTIFICATE_BG_PATTERNS;
        activeId = config.bgPattern || 'auto';
      }

      const showCats = framePopupTab === 'preset' || framePopupTab === 'bg-preset';
      vPopCats?.classList.toggle('hidden', !showCats);
      if (vPopCats && showCats) {
        const catList = framePopupTab === 'bg-preset' ? CERTIFICATE_BG_PRESET_CATEGORIES : CERTIFICATE_FRAME_PRESET_CATEGORIES;
        const activeCat = framePopupTab === 'bg-preset' ? bgPresetCategory : framePresetCategory;
        vPopCats.innerHTML = catList.map(c => `
          <button type="button" class="cpro-asset-cat-pill ${c === activeCat ? 'is-active' : ''}" data-fpopcat="${escapeHtml(c)}">${escapeHtml(c)}</button>
        `).join('');
        vPopCats.querySelectorAll('[data-fpopcat]').forEach(btn => {
          btn.addEventListener('click', () => {
            if (framePopupTab === 'bg-preset') bgPresetCategory = btn.dataset.fpopcat;
            else framePresetCategory = btn.dataset.fpopcat;
            renderFramePopupGrid();
          });
        });
      }
      host.querySelectorAll('[data-fpoptab]').forEach(b => b.classList.toggle('is-active', b.dataset.fpoptab === framePopupTab));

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
              frameBlueprint: null,
              accentColor: fp.accentColor,
              secondaryColor: fp.secondaryColor,
              frameColor3: fp.frameColor3
            });
            showToast(`Preset bingkai "${fp.label}" diterapkan.`, 'success');
          } else if (framePopupTab === 'style') {
            config.frameStyle = id;
            config.frameBlueprint = null;
            activeFramePresetId = '';
          } else if (framePopupTab === 'finish') {
            config.frameFinish = id;
            activeFramePresetId = '';
          } else if (framePopupTab === 'texture') {
            config.frameTexture = id;
            activeFramePresetId = '';
          } else if (framePopupTab === 'bg-preset') {
            const bp = CERTIFICATE_BG_PRESETS.find(p => p.id === id);
            if (!bp) return;
            applyBgPresetObj(bp);
            vPopGrid.querySelectorAll('[data-fpop-pick]').forEach(c => c.classList.toggle('is-active', c.dataset.fpopPick === id));
            return;
          } else if (framePopupTab === 'bg-pattern') {
            config.bgPattern = id;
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

    const applyBgPresetObj = (bp) => {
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
        [
          'headerFoundation', 'headerSchool', 'headerAddress',
          'title', 'subtitle', 'preRole', 'roleBadge', 'bodyText',
          'sigDate', 'sigTitle', 'sigName', 'sigNip'
        ].forEach(k => {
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
    };

    const bindSidebarBgPresets = () => {
      host.querySelectorAll('#cpro-bg-preset-grid [data-bg-preset]').forEach(btn => {
        btn.addEventListener('click', () => {
          const bp = CERTIFICATE_BG_PRESETS.find(p => p.id === btn.dataset.bgPreset);
          applyBgPresetObj(bp);
        });
      });
    };
    bindSidebarBgPresets();

    host.querySelectorAll('[data-bg-pcat]').forEach(btn => {
      btn.addEventListener('click', () => {
        bgPresetCategory = btn.dataset.bgPcat;
        host.querySelectorAll('[data-bg-pcat]').forEach(b => b.classList.toggle('is-active', b === btn));
        const grid = host.querySelector('#cpro-bg-preset-grid');
        if (grid) {
          const list = CERTIFICATE_BG_PRESETS.filter(bp => bgPresetCategory === 'Semua' || bp.category === bgPresetCategory).slice(0, 12);
          grid.innerHTML = list.map(bp => `
            <button type="button" class="cpro-bg-preset-btn" data-bg-preset="${escapeHtml(bp.id)}" title="${escapeHtml(bp.label)} (${escapeHtml(bp.category)})">
              <div class="cpro-bg-swatch" style="background: linear-gradient(${bp.bgAngle}deg, ${bp.bgColor1}, ${bp.bgColor2}, ${bp.bgColor3});"></div>
              <span>${escapeHtml(bp.label)}</span>
            </button>
          `).join('');
          bindSidebarBgPresets();
        }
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
    bindBgInput('#bg-pat-color', 'bgPatternColor');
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
      config.bgPatternColor = '';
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
      batchPreviewIdx = 0;
      renderApp();
    });

    host.querySelector('#cpro-chk-autofit')?.addEventListener('change', (e) => {
      config.autoFitLongName = e.target.checked;
      persistConfig();
      void redrawEditor();
    });

    host.querySelector('#btn-cpro-add-batch-row')?.addEventListener('click', () => {
      if (batchHeaders.length === 0) {
        batchHeaders = ['Nama', 'Predikat', 'Kelas_Asal', 'Nomor_Sertifikat'];
        batchMapping = { nameCol: 'Nama', roleCol: 'Predikat', extraCol: 'Kelas_Asal', nomorCol: 'Nomor_Sertifikat' };
        batchFileName = 'Daftar_Manual.xlsx';
      }
      const newRow = {};
      for (const h of batchHeaders) newRow[h] = '';
      const nameKey = batchMapping.nameCol || batchHeaders[0];
      const roleKey = batchMapping.roleCol || '';
      newRow[nameKey] = `Peserta Baru ${batchRows.length + 1}`;
      if (roleKey) newRow[roleKey] = config.roleBadge || 'PESERTA';
      batchRows = [...batchRows, newRow];
      batchPreviewIdx = batchRows.length - 1;
      activeAuthorizedBatchItems = null;
      config.showQr = false;
      renderApp();
      // Langsung buka bar edit cepat untuk mengisi nama peserta baru
      setTimeout(() => {
        container.querySelector('#btn-cpro-dock-edit')?.click();
      }, 30);
    });

    const jumpToLongestParticipant = () => {
      if (batchRows.length === 0) return;
      const items = resolveItemsForOutput(getActiveUnitSchool());
      const info = findLongestBatchParticipantIndex(items);
      batchPreviewIdx = info.index;
      void redrawEditor();
      showToast(`Menampilkan peserta nama terpanjang (#${info.index + 1}: ${info.recipientName}, ${info.length} karakter).`, 'info');
    };

    host.querySelector('#btn-cpro-jump-longest-left')?.addEventListener('click', jumpToLongestParticipant);
    host.querySelector('#btn-cpro-quick-zip-pdf')?.addEventListener('click', () => void exportBatchZipAction('pdf'));
    host.querySelector('#btn-cpro-quick-zip-png')?.addEventListener('click', () => void exportBatchZipAction('png'));
    host.querySelector('#btn-cpro-quick-zip-jpg')?.addEventListener('click', () => void exportBatchZipAction('jpg'));
    host.querySelector('#btn-cpro-quick-recap-xlsx')?.addEventListener('click', () => void exportBatchRecapAction('xlsx'));

    // Left Panel: Settings
    host.querySelector('#cpro-set-unit')?.addEventListener('change', (e) => {
      config.unitId = e.target.value === 'smp' ? 'smp' : 'smk';
      const sc = getActiveUnitSchool();
      config.foundationText = String(sc.foundation || 'YAYASAN NUNUK KARTINI AL-IRSYAD').toUpperCase();
      config.schoolNameText = String(sc.schoolName || 'SMP & SMK IT AL-HAWARI').toUpperCase();
      config.schoolAddressText = String(sc.address ? `${sc.address}, ${sc.city || ''}` : 'Garut, Jawa Barat');
      config.signerTitle = config.signerRole === 'tata_usaha' ? sc.tuTitle : sc.principalTitle;
      config.signerName = config.signerRole === 'tata_usaha' ? sc.tuName : sc.principalName;
      config.signerNip = config.signerRole === 'tata_usaha' ? (sc.tuNip || '-') : (sc.principalNip || '-');
      config.nomorSertifikat = formatCertificateNomor({ sequenceNumber: store.getNextOutgoingSequenceNumber?.() || 1, schoolProfile: sc });
      persistConfig(); renderEditorScreen(host);
    });
    host.querySelector('#cpro-set-paper')?.addEventListener('change', (e) => {
      const v = String(e.target.value || 'a4').toLowerCase();
      config.paperSize = ['a4', 'f4', 'a5'].includes(v) ? v : 'a4';
      persistConfig();
      renderRulers();
      void redrawEditor().then(() => applyEditorZoom(editorZoom));
    });
    host.querySelector('#cpro-set-orient')?.addEventListener('change', (e) => {
      config.orientation = e.target.value === 'portrait' ? 'portrait' : 'landscape';
      persistConfig();
      renderRulers();
      void redrawEditor().then(() => applyEditorZoom(100));
    });

    // Halaman Belakang (Transkrip Nilai / Materi / JP) Controls
    const ensureBackPageCfg = () => {
      if (!config.backPage || typeof config.backPage !== 'object') config.backPage = createDefaultBackPageConfig();
      if (!Array.isArray(config.backPage.rows)) config.backPage.rows = [];
      return config.backPage;
    };
    host.querySelector('#cpro-bp-enabled')?.addEventListener('change', (e) => {
      const bp = ensureBackPageCfg();
      bp.enabled = e.target.checked;
      if (!bp.enabled) activeCertSide = 'front';
      persistConfig();
      renderEditorScreen(host);
    });
    host.querySelector('#btn-cpro-bp-view-front')?.addEventListener('click', () => { activeCertSide = 'front'; renderEditorScreen(host); });
    host.querySelector('#btn-cpro-bp-view-back')?.addEventListener('click', () => { activeCertSide = 'back'; renderEditorScreen(host); });
    host.querySelectorAll('[data-cpro-side]').forEach(btn => {
      btn.addEventListener('click', () => {
        activeCertSide = btn.dataset.cproSide === 'back' ? 'back' : 'front';
        renderEditorScreen(host);
      });
    });
    host.querySelector('#cpro-bp-title')?.addEventListener('input', (e) => { ensureBackPageCfg().title = e.target.value; persistConfig(); if (activeCertSide === 'back') void redrawEditor(); });
    host.querySelector('#cpro-bp-sub')?.addEventListener('input', (e) => { ensureBackPageCfg().subtitle = e.target.value; persistConfig(); if (activeCertSide === 'back') void redrawEditor(); });
    host.querySelector('#cpro-bp-notes')?.addEventListener('input', (e) => { ensureBackPageCfg().notes = e.target.value; persistConfig(); if (activeCertSide === 'back') void redrawEditor(); });
    host.querySelector('#cpro-bp-sum')?.addEventListener('change', (e) => { ensureBackPageCfg().showSummaryRow = e.target.checked; persistConfig(); if (activeCertSide === 'back') void redrawEditor(); });
    host.querySelector('#cpro-bp-sig')?.addEventListener('change', (e) => { ensureBackPageCfg().showSignature = e.target.checked; persistConfig(); if (activeCertSide === 'back') void redrawEditor(); });
    host.querySelector('#btn-cpro-bp-add-row')?.addEventListener('click', () => {
      const bp = ensureBackPageCfg();
      bp.rows.push({ materi: `Materi ${bp.rows.length + 1}`, jp: '4', nilai: '90', predikat: 'A (Sangat Baik)' });
      persistConfig();
      renderEditorScreen(host);
    });
    host.querySelectorAll('.cpro-bp-row-item').forEach(rowEl => {
      const idx = Number(rowEl.dataset.bpRow);
      rowEl.querySelectorAll('[data-bp-field]').forEach(inp => {
        inp.addEventListener('input', (e) => {
          const bp = ensureBackPageCfg();
          if (bp.rows[idx]) {
            bp.rows[idx][inp.dataset.bpField] = e.target.value;
            persistConfig();
            if (activeCertSide === 'back') void redrawEditor();
          }
        });
      });
    });
    host.querySelectorAll('[data-bp-del]').forEach(btn => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.dataset.bpDel);
        const bp = ensureBackPageCfg();
        bp.rows = bp.rows.filter((_, i) => i !== idx);
        persistConfig();
        renderEditorScreen(host);
      });
    });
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
      const { mmW: maxMmW, mmH: maxMmH } = getDocDimensions(config);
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
      if (isAiMode) {
        aiPaneOpen = !aiPaneOpen;
        host.querySelector('#cpro-ai-pane')?.classList.toggle('is-collapsed', !aiPaneOpen);
        studio3Col?.classList.toggle('is-ai-closed', !aiPaneOpen);
        const grip = host.querySelector('#btn-cpro-ai-collapse');
        if (grip) {
          grip.classList.toggle('is-closed', !aiPaneOpen);
          grip.innerHTML = `<span class="cpro-ai-grip-dots">⋮⋮</span>${uiIcon(aiPaneOpen ? 'chevronLeft' : 'chevronRight', 13)}`;
        }
        e.currentTarget.classList.toggle('is-active', aiPaneOpen);
        requestAnimationFrame(() => applyEditorZoom(editorZoom));
        return;
      }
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
    host.querySelector('#btn-ed-safe-margin')?.addEventListener('click', (e) => {
      showSafeMargin = !showSafeMargin;
      e.currentTarget.classList.toggle('is-active', showSafeMargin);
      void redrawEditor();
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

    const navigateBatchBy = (delta) => {
      if (batchRows.length === 0) return;
      const next = Math.max(0, Math.min(batchRows.length - 1, batchPreviewIdx + delta));
      if (next === batchPreviewIdx) return;
      batchPreviewIdx = next;
      host.querySelector('#cpro-batch-edit-pop')?.classList.add('hidden');
      void redrawEditor();
    };
    host.querySelector('#btn-cpro-bprev')?.addEventListener('click', () => navigateBatchBy(-1));
    host.querySelector('#btn-cpro-bnext')?.addEventListener('click', () => navigateBatchBy(1));
    host.querySelector('#btn-cpro-dock-prev')?.addEventListener('click', () => navigateBatchBy(-1));
    host.querySelector('#btn-cpro-dock-next')?.addEventListener('click', () => navigateBatchBy(1));
    host.querySelector('#btn-cpro-dock-longest')?.addEventListener('click', jumpToLongestParticipant);

    const dockJumpInput = host.querySelector('#cpro-dock-jump');
    const performDockJump = () => {
      const raw = String(dockJumpInput?.value || '').trim();
      if (!raw || batchRows.length === 0) return;
      const items = resolveItemsForOutput(getActiveUnitSchool());
      // Cocokkan awalan angka "#12" atau "12." atau "12"
      const numMatch = raw.match(/^#?(\d+)(?:\.\s*|$)/);
      if (numMatch) {
        const target = Math.max(1, Math.min(items.length, Number(numMatch[1]))) - 1;
        batchPreviewIdx = target;
        host.querySelector('#cpro-batch-edit-pop')?.classList.add('hidden');
        void redrawEditor();
        return;
      }
      const q = raw.toLowerCase();
      const foundIdx = items.findIndex(it =>
        String(it.recipientName || '').toLowerCase().includes(q)
        || String(it.roleBadge || '').toLowerCase().includes(q)
        || String(it.nomorSertifikat || '').toLowerCase().includes(q)
      );
      if (foundIdx >= 0) {
        batchPreviewIdx = foundIdx;
        host.querySelector('#cpro-batch-edit-pop')?.classList.add('hidden');
        void redrawEditor();
      } else {
        showToast(`Peserta "${raw}" tidak ditemukan.`, 'warning');
      }
    };
    dockJumpInput?.addEventListener('change', performDockJump);
    dockJumpInput?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        performDockJump();
      }
    });

    // Quick-Edit 1 Baris Peserta langsung di atas dock
    const qEditPop = host.querySelector('#cpro-batch-edit-pop');
    const openQuickEditParticipant = () => {
      if (batchRows.length === 0 || !qEditPop) return;
      const row = batchRows[batchPreviewIdx] || {};
      const curItem = getCurrentItem();
      const nameInput = host.querySelector('#cpro-qedit-name');
      const roleInput = host.querySelector('#cpro-qedit-role');
      const extraInput = host.querySelector('#cpro-qedit-extra');
      const nomorInput = host.querySelector('#cpro-qedit-nomor');
      if (nameInput) nameInput.value = String((batchMapping.nameCol ? row[batchMapping.nameCol] : '') || curItem?.recipientName || '');
      if (roleInput) roleInput.value = String((batchMapping.roleCol ? row[batchMapping.roleCol] : '') || curItem?.roleBadge || '');
      if (extraInput) extraInput.value = String((batchMapping.extraCol ? row[batchMapping.extraCol] : '') || curItem?.extraInfo || '');
      if (nomorInput) nomorInput.value = String((batchMapping.nomorCol ? row[batchMapping.nomorCol] : '') || '');
      qEditPop.classList.remove('hidden');
      nameInput?.focus();
      nameInput?.select();
    };
    host.querySelector('#btn-cpro-dock-edit')?.addEventListener('click', () => {
      if (!qEditPop) return;
      if (qEditPop.classList.contains('hidden')) openQuickEditParticipant();
      else qEditPop.classList.add('hidden');
    });
    host.querySelector('#btn-cpro-qedit-cancel')?.addEventListener('click', () => {
      qEditPop?.classList.add('hidden');
    });
    host.querySelector('#btn-cpro-qedit-save')?.addEventListener('click', () => {
      if (batchRows.length === 0) return;
      const row = { ...(batchRows[batchPreviewIdx] || {}) };
      const newName = String(host.querySelector('#cpro-qedit-name')?.value || '').trim();
      const newRole = String(host.querySelector('#cpro-qedit-role')?.value || '').trim();
      const newExtra = String(host.querySelector('#cpro-qedit-extra')?.value || '').trim();
      const newNomor = String(host.querySelector('#cpro-qedit-nomor')?.value || '').trim();
      if (!newName) {
        showToast('Nama peserta tidak boleh kosong.', 'warning');
        return;
      }

      if (!batchMapping.nameCol) {
        batchMapping.nameCol = 'Nama';
        if (!batchHeaders.includes('Nama')) batchHeaders = ['Nama', ...batchHeaders];
      }
      row[batchMapping.nameCol] = newName;

      if (newRole) {
        if (!batchMapping.roleCol) {
          batchMapping.roleCol = 'Predikat';
          if (!batchHeaders.includes('Predikat')) batchHeaders = [...batchHeaders, 'Predikat'];
        }
        row[batchMapping.roleCol] = newRole;
      } else if (batchMapping.roleCol) {
        row[batchMapping.roleCol] = '';
      }

      if (newExtra) {
        if (!batchMapping.extraCol) {
          batchMapping.extraCol = 'Kelas_Asal';
          if (!batchHeaders.includes('Kelas_Asal')) batchHeaders = [...batchHeaders, 'Kelas_Asal'];
        }
        row[batchMapping.extraCol] = newExtra;
      } else if (batchMapping.extraCol) {
        row[batchMapping.extraCol] = '';
      }

      if (newNomor) {
        if (!batchMapping.nomorCol) {
          batchMapping.nomorCol = 'Nomor_Sertifikat';
          if (!batchHeaders.includes('Nomor_Sertifikat')) batchHeaders = [...batchHeaders, 'Nomor_Sertifikat'];
        }
        row[batchMapping.nomorCol] = newNomor;
      } else if (batchMapping.nomorCol) {
        row[batchMapping.nomorCol] = '';
      }

      batchRows[batchPreviewIdx] = row;
      const hadAuthorizedQr = Boolean(activeAuthorizedBatchItems && config.showQr === true);
      activeAuthorizedBatchItems = null;
      if (hadAuthorizedQr) config.showQr = false;

      qEditPop?.classList.add('hidden');
      renderApp();
      showToast(
        hadAuthorizedQr
          ? `Data "${newName}" diperbarui. Klik "Sahkan QR" ulang agar Cap Legal QR sinkron dengan perubahan.`
          : `Data peserta #${batchPreviewIdx + 1} ("${newName}") berhasil diperbarui.`,
        'success'
      );
    });
    host.querySelector('#btn-cpro-qedit-del')?.addEventListener('click', () => {
      if (batchRows.length === 0) return;
      const curItem = getCurrentItem();
      batchRows = batchRows.filter((_, idx) => idx !== batchPreviewIdx);
      batchPreviewIdx = Math.max(0, Math.min(batchPreviewIdx, Math.max(0, batchRows.length - 1)));
      activeAuthorizedBatchItems = null;
      if (batchRows.length === 0) {
        batchHeaders = [];
        batchFileName = '';
        batchRawBuffer = null;
      }
      renderApp();
      showToast(`Peserta "${curItem?.recipientName || ''}" dihapus dari daftar massal.`, 'info');
    });

    host.querySelector('#btn-cpro-dock-wa')?.addEventListener('click', async () => {
      const item = getCurrentItem();
      const msg = buildParticipantWhatsAppMessage(config, config.showQr === true ? item : { ...item, verification: null });
      try {
        await navigator.clipboard.writeText(msg);
        showToast(`Pesan WhatsApp untuk "${item?.recipientName || 'Peserta'}" disalin ke clipboard.`, 'success');
      } catch {
        showToast('Clipboard diblokir browser. Gunakan Export Rekap Excel untuk menyalin pesan WA.', 'warning');
      }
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
    host.querySelector('#rp-img-hue')?.addEventListener('input', (e) => mutateSelected(el => { el.hueRotate = Number(e.target.value) || 0; }, false));
    host.querySelector('#rp-img-sat')?.addEventListener('input', (e) => mutateSelected(el => { el.saturate = Math.max(0, Math.min(250, Number(e.target.value))); }, false));
    host.querySelector('#rp-img-bri')?.addEventListener('input', (e) => mutateSelected(el => { el.brightness = Math.max(30, Math.min(180, Number(e.target.value))); }, false));
    host.querySelectorAll('[data-img-tint]').forEach(btn => {
      btn.addEventListener('click', () => {
        const [h, s, b] = btn.dataset.imgTint.split(',').map(Number);
        mutateSelected(el => { el.hueRotate = h; el.saturate = s; el.brightness = b; });
      });
    });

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
    host.querySelector('#rp-font-upload-inp')?.addEventListener('change', async (e) => {
      const f = e.target.files?.[0];
      if (!f) return;
      if (f.size > 2.2 * 1024 * 1024) {
        showToast('Ukuran font maksimal 2.2 MB agar tetap ringan disimpan.', 'warning');
        e.target.value = '';
        return;
      }
      const reader = new FileReader();
      reader.onload = async () => {
        const dataUrl = String(reader.result || '');
        const cleanBase = f.name.replace(/\.[^.]+$/, '').replace(/[^a-zA-Z0-9\s_-]+/g, '').trim() || 'CustomFont';
        const familyName = `CertiCustom_${cleanBase.replace(/\s+/g, '_')}_${Date.now().toString(36).slice(-3)}`;
        const entry = { id: `cfont-${Date.now()}`, label: cleanBase.slice(0, 26), familyName, dataUrl };
        const ok = await registerCustomFontFace(entry);
        if (!ok) {
          showToast('File font tidak valid atau tidak didukung browser.', 'error');
          return;
        }
        const curList = loadCustomFontsList();
        saveCustomFontsList([entry, ...curList]);
        mutateSelected(el => { el.fontFamily = `"${familyName}", serif`; });
        renderEditorScreen(host);
        showToast(`Font "${entry.label}" berhasil diunggah & diterapkan.`, 'success');
      };
      reader.readAsDataURL(f);
      e.target.value = '';
    });
    host.querySelectorAll('[data-del-cfont]').forEach(btn => {
      btn.addEventListener('click', () => {
        const fid = btn.dataset.delCfont;
        saveCustomFontsList(loadCustomFontsList().filter(f => f.id !== fid));
        renderEditorScreen(host);
        showToast('Font kustom dihapus.', 'info');
      });
    });
    const adjustSize = (delta) => mutateSelected(el => {
      if (el.kind) el.wPx = Math.max(24, Math.min(1600, (el.wPx || 260) + delta * 10));
      else if (['logoLeft', 'logoRight', 'sigImage', 'qrBlock'].includes(el.id) || el.src) el.sizePx = Math.max(40, Math.min(640, (el.sizePx || 104) + delta * 4));
      else el.fontSize = Math.max(10, Math.min(180, (el.fontSize || 24) + delta));
    });
    host.querySelector('#rp-size-dec')?.addEventListener('click', () => adjustSize(-2));
    host.querySelector('#rp-size-inc')?.addEventListener('click', () => adjustSize(2));
    host.querySelector('#rp-size-val')?.addEventListener('input', (e) => {
      const v = Math.max(10, Math.min(1600, Number(e.target.value) || 24));
      mutateSelected(el => {
        if (el.kind) el.wPx = v;
        else if (['logoLeft', 'logoRight', 'sigImage', 'qrBlock'].includes(el.id) || el.src) el.sizePx = v;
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
      else if (['logoLeft', 'logoRight', 'sigImage', 'qrBlock'].includes(el.id)) el.sizePx = v;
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
        // Alt+Klik: pilih 1 elemen saja meskipun berada di dalam grup (tetap fleksibel tanpa ungroup)
        const hitGroup = e.altKey ? [hit.id] : expandSelectionWithGroups(config, [hit.id]);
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
          } else if (['logoLeft', 'logoRight', 'sigImage', 'qrBlock'].includes(ref.id)) {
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

      // Double-click Text -> Inline Edit (bisa diedit langsung meski di dalam grup, kecuali dikunci)
      const cfgKey = CONFIG_KEY_BY_EL_ID[hit.id];
      const isCustom = Boolean(ref?.isCustomText || String(hit.id).startsWith('custom_'));
      if (!cfgKey && !isCustom) return;
      if (ref?.locked) {
        showToast('Elemen sedang terkunci — buka kunci terlebih dahulu untuk mengedit teks.', 'info');
        return;
      }
      setSingleSelection(hit.id);
      syncRightInspector();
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

    // =========================================================================
    // MULTI-PAGE MAIL MERGE GRID VIEW CONTROLLER (SEMUA HALAMAN SERTIFIKAT)
    // =========================================================================
    const pagesOverlayEl = host.querySelector('#cpro-pages-grid-overlay');
    const pagesBodyEl = host.querySelector('#cpro-pages-grid-body');
    const pagesSearchEl = host.querySelector('#cpro-pages-search');
    const pagesCountEl = host.querySelector('#cpro-pages-count');
    const pagesPdfBtn = host.querySelector('#btn-cpro-pages-pdf');
    const pagesToolbarBtn = host.querySelector('#btn-cpro-pages-grid');
    const dockPagesBtn = host.querySelector('#btn-cpro-dock-pages');

    const renderBatchPagesGrid = () => {
      if (!pagesOverlayEl || !pagesBodyEl) return;
      const shouldShow = batchPagesGridOpen && batchRows.length > 0;
      pagesOverlayEl.classList.toggle('hidden', !shouldShow);
      pagesToolbarBtn?.classList.toggle('is-active', shouldShow);
      if (dockPagesBtn) {
        const sp = dockPagesBtn.querySelector('span');
        if (sp) sp.textContent = `Semua (${batchRows.length})`;
      }
      if (!shouldShow) return;

      const school = getActiveUnitSchool();
      const allItems = resolveItemsForOutput(school);
      const q = batchPagesFilter.trim().toLowerCase();
      const filtered = allItems
        .map((it, idx) => ({ item: it, origIdx: idx }))
        .filter(({ item }) => !q || `${item.recipientName} ${item.roleBadge} ${item.extraInfo} ${item.nomorSertifikat}`.toLowerCase().includes(q));

      if (pagesCountEl) pagesCountEl.textContent = String(allItems.length);
      if (pagesPdfBtn) pagesPdfBtn.innerHTML = `${uiIcon('filePdf', 13)} Unduh PDF (${allItems.length} Hal)`;

      if (filtered.length === 0) {
        pagesBodyEl.innerHTML = `<div class="cpro-pages-empty">Tidak ada halaman sertifikat yang cocok dengan filter "${escapeHtml(batchPagesFilter)}".</div>`;
        return;
      }

      pagesBodyEl.innerHTML = `
        <div class="cpro-pages-grid">
          ${filtered.map(({ item, origIdx }) => `
            <article class="cpro-page-card ${origIdx === batchPreviewIdx ? 'is-current' : ''}" data-page-idx="${origIdx}">
              <div class="cpro-page-thumb-wrap">
                <span class="cpro-page-num-pill">Hal ${origIdx + 1}</span>
                <canvas class="cpro-page-thumb-cv" data-page-cv="${origIdx}"></canvas>
              </div>
              <div class="cpro-page-card-meta">
                <strong title="${escapeHtml(item.recipientName)}">${escapeHtml(item.recipientName)}</strong>
                <div class="cpro-page-card-sub">
                  ${item.roleBadge ? `<span class="cpro-page-role-pill">${escapeHtml(item.roleBadge)}</span>` : ''}
                  ${item.extraInfo ? `<span class="cpro-page-extra-txt" title="${escapeHtml(item.extraInfo)}">${escapeHtml(item.extraInfo)}</span>` : ''}
                </div>
                <div class="cpro-page-card-acts">
                  <button type="button" class="btn btn-xs btn-primary" data-page-open="${origIdx}">${uiIcon('edit', 11)} Edit di Kanvas</button>
                  <button type="button" class="btn btn-xs btn-secondary" data-page-dl-png="${origIdx}" title="Unduh halaman ini sebagai PNG HD">${uiIcon('download', 11)} PNG</button>
                </div>
              </div>
            </article>
          `).join('')}
        </div>
      `;

      // Bind klik kartu / tombol edit & unduh PNG individual
      pagesBodyEl.querySelectorAll('[data-page-open]').forEach(btn => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          batchPreviewIdx = Number(btn.dataset.pageOpen) || 0;
          batchPagesGridOpen = false;
          renderBatchPagesGrid();
          void redrawEditor();
        });
      });
      pagesBodyEl.querySelectorAll('.cpro-page-thumb-wrap').forEach(wrap => {
        wrap.addEventListener('click', () => {
          const card = wrap.closest('[data-page-idx]');
          batchPreviewIdx = Number(card?.dataset.pageIdx) || 0;
          batchPagesGridOpen = false;
          renderBatchPagesGrid();
          void redrawEditor();
        });
      });
      pagesBodyEl.querySelectorAll('[data-page-dl-png]').forEach(btn => {
        btn.addEventListener('click', async (e) => {
          e.stopPropagation();
          const idx = Number(btn.dataset.pageDlPng) || 0;
          const targetItem = allItems[idx];
          if (!targetItem) return;
          const off = document.createElement('canvas');
          await renderCertificateToCanvas(off, config, targetItem, school, { interactive: false, renderScale: 1 });
          const blob = await new Promise(res => off.toBlob(res, 'image/png'));
          if (blob) {
            const fname = buildBatchExportFilename(targetItem, idx, allItems.length, 'png');
            downloadFile(blob, fname);
            showToast(`Berhasil mengunduh ${fname}`, 'success');
          }
        });
      });

      // Render thumbnail live secara bertahap (4 kartu per frame agar halus & anti-lag)
      const myGen = ++batchPagesRenderGen;
      const queue = [...pagesBodyEl.querySelectorAll('canvas[data-page-cv]')];
      const renderChunk = () => {
        if (myGen !== batchPagesRenderGen) return;
        const batch = queue.splice(0, 4);
        for (const cv of batch) {
          if (!cv.isConnected) continue;
          const idx = Number(cv.dataset.pageCv);
          const item = allItems[idx];
          if (!item) continue;
          void renderCertificateToCanvas(cv, config, item, school, { interactive: false, renderScale: 0.34 });
        }
        if (myGen === batchPagesRenderGen && queue.length > 0) {
          requestAnimationFrame(renderChunk);
        }
      };
      requestAnimationFrame(renderChunk);
    };

    const openBatchPagesGrid = (open = true) => {
      if (open && batchRows.length === 0) {
        showToast('Belum ada daftar peserta Mail Merge. Tempel daftar nama di Mode AI atau unggah Excel terlebih dahulu.', 'info');
        return;
      }
      batchPagesGridOpen = Boolean(open);
      renderBatchPagesGrid();
    };

    pagesToolbarBtn?.addEventListener('click', () => openBatchPagesGrid(!batchPagesGridOpen));
    dockPagesBtn?.addEventListener('click', () => openBatchPagesGrid(!batchPagesGridOpen));
    host.querySelector('#btn-cpro-pages-close')?.addEventListener('click', () => openBatchPagesGrid(false));
    pagesSearchEl?.addEventListener('input', (e) => {
      batchPagesFilter = e.target.value;
      renderBatchPagesGrid();
    });
    pagesPdfBtn?.addEventListener('click', () => { void exportPdfAction(); });
    host.querySelector('#btn-cpro-pages-zip')?.addEventListener('click', () => { void exportBatchZipAction('pdf'); });

    // =========================================================================
    // MODE AI COPILOT CONTROLLER (CORA-STYLE CHAT + LIVE CANVAS + PASTE MERGE)
    // =========================================================================
    if (isAiMode) {
      const aiFeedEl = host.querySelector('#cpro-ai-feed');
      const aiInputEl = host.querySelector('#cpro-ai-chat-input');
      const aiSendBtn = host.querySelector('#btn-cpro-ai-send');
      const aiPlusBtn = host.querySelector('#btn-cpro-ai-plus');
      const aiPlusMenu = host.querySelector('#cpro-ai-plus-menu');
      const aiGripBtn = host.querySelector('#btn-cpro-ai-collapse');
      const aiPaneEl = host.querySelector('#cpro-ai-pane');

      const formatAiBubbleHtml = (text = '') =>
        escapeHtml(String(text || ''))
          .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
          .replace(/\*([^*\n]+)\*/g, '<em>$1</em>')
          .replace(/\n/g, '<br>');

      const syncBatchUiAfterAiPaste = () => {
        const hasBatch = batchRows.length > 0;
        const dockEl = host.querySelector('#cpro-batch-dock');
        const bNavEl = host.querySelector('#cpro-batch-nav');
        const aiBatchChip = host.querySelector('#cpro-ai-batch-chip');
        const aiBatchLbl = host.querySelector('#cpro-ai-batch-lbl');
        const topBatchBtn = container.querySelector('#btn-cpro-top-batch');
        const dlPdfBtn = container.querySelector('#act-cpro-dl-pdf');

        if (dockEl) dockEl.classList.toggle('hidden', !hasBatch);
        if (bNavEl) bNavEl.classList.toggle('hidden', !hasBatch);
        if (aiBatchChip) aiBatchChip.classList.toggle('hidden', !hasBatch);
        if (aiBatchLbl) aiBatchLbl.textContent = `Massal: ${batchRows.length} peserta`;
        const dockPgSp = host.querySelector('#btn-cpro-dock-pages span');
        if (dockPgSp) dockPgSp.textContent = `Semua (${batchRows.length})`;
        if (topBatchBtn) {
          const sp = topBatchBtn.querySelector('span');
          if (sp) sp.textContent = hasBatch ? `Massal (${batchRows.length})` : 'Massal';
        }
        if (dlPdfBtn) {
          dlPdfBtn.innerHTML = `${uiIcon('filePdf', 14)} Unduh PDF Gabungan (${hasBatch ? `${batchRows.length} Hal` : '1 Hal'})`;
        }

        // Perbarui datalist pencarian peserta di dock bawah
        const dl = host.querySelector('#cpro-dock-datalist');
        if (dl && hasBatch) {
          const items = resolveItemsForOutput(getActiveUnitSchool());
          dl.innerHTML = items.slice(0, 300).map((it, idx) => `<option value="${idx + 1}. ${escapeHtml(it.recipientName)}"></option>`).join('');
        }
        syncBatchSelectOptions();
      };

      const renderAiFeed = () => {
        if (!aiFeedEl) return;
        if (aiChatMessages.length === 0) {
          aiFeedEl.innerHTML = `
            <div class="cpro-ai-welcome">
              <h2 class="cpro-ai-welcome-title">Hai, <span class="cpro-ai-wave">👋</span>. Aku AI CertiPro</h2>
              <p class="cpro-ai-welcome-sub">Asisten desain sertifikat cerdas &amp; Mail Merge instan.<br><strong>Cukup ketik pakai bahasa sendiri</strong> — buat dari 0, edit desain langsung, atau tempel daftar nama peserta tanpa upload Excel.</p>
              <div class="cpro-ai-starter-list">
                ${AI_COPILOT_QUICK_PROMPTS.map(qp => `
                  <button type="button" class="cpro-ai-starter-chip" data-ai-starter="${escapeHtml(qp.id)}">
                    <span class="cpro-ai-starter-ico">${qp.id === 'sample-batch' ? uiIcon('users', 13) : uiIcon('sparkle', 13)}</span>
                    <span>${escapeHtml(qp.label)}</span>
                  </button>
                `).join('')}
              </div>
            </div>
          `;
          aiFeedEl.querySelectorAll('[data-ai-starter]').forEach(btn => {
            btn.addEventListener('click', () => {
              const qp = AI_COPILOT_QUICK_PROMPTS.find(q => q.id === btn.dataset.aiStarter);
              if (!qp) return;
              if (aiInputEl) {
                aiInputEl.value = qp.prompt;
                autoResizeAiTextarea();
              }
              void submitAiPrompt(qp.prompt);
            });
          });
          return;
        }

        aiFeedEl.innerHTML = `
          <div class="cpro-ai-msg-list">
            ${aiChatMessages.map(msg => {
              if (msg.role === 'user') {
                const lines = String(msg.text || '').split('\n');
                const isLongPaste = lines.length >= 5;
                const displayHtml = isLongPaste
                  ? `<div class="cpro-ai-paste-summary">${uiIcon('users', 13)} <strong>${lines.length} baris ditempel</strong></div><div class="cpro-ai-paste-preview">${escapeHtml(lines.slice(0, 4).join('\n'))}${lines.length > 4 ? `\n… (+${lines.length - 4} baris lainnya)` : ''}</div>`
                  : formatAiBubbleHtml(msg.text);
                return `<div class="cpro-ai-msg is-user"><div class="cpro-ai-bubble is-user">${displayHtml}</div></div>`;
              }
              return `
                <div class="cpro-ai-msg is-assistant">
                  <div class="cpro-ai-bubble is-assistant">
                    <div class="cpro-ai-bubble-meta">
                      <span class="cpro-ai-src-tag ${msg.source === 'llm' ? 'is-llm' : ''}">${msg.source === 'llm' ? (msg.visionReviewed ? '✦ AI Vision Art Director' : '✦ AI Cloud') : '⚡ Cerdas Lokal'}</span>
                      <div style="display:inline-flex;align-items:center;gap:5px;">
                        ${msg.aestheticScore ? `<span class="cpro-ai-score-pill" title="Skor Audit Visual Art Director">★ ${msg.aestheticScore}/100</span>` : ''}
                        ${msg.beforeSnapshot && !msg.undone ? `<button type="button" class="cpro-ai-undo-btn" data-ai-undo="${escapeHtml(msg.id)}" title="Batalkan perubahan dari pesan AI ini">${uiIcon('undo', 12)} Batalkan</button>` : ''}
                        ${msg.undone ? `<span class="cpro-ai-undone-tag">Dibatalkan</span>` : ''}
                      </div>
                    </div>
                    <div class="cpro-ai-bubble-text">${formatAiBubbleHtml(msg.text)}</div>
                    ${msg.visionCritique ? `<div class="cpro-ai-critique-note">${uiIcon('eye', 12)} <span>${escapeHtml(msg.visionCritique)}</span></div>` : ''}
                    ${Array.isArray(msg.changes) && msg.changes.length > 0 ? `
                      <div class="cpro-ai-change-tags">
                        ${msg.changes.slice(0, 6).map(c => `<span class="cpro-ai-chg-pill">${escapeHtml(c)}</span>`).join('')}
                      </div>
                    ` : ''}
                    ${msg.presetName ? `
                      <div class="cpro-ai-save-preset-row">
                        <button type="button" class="btn btn-xs btn-secondary" data-ai-save-preset="${escapeHtml(msg.presetName)}" title="Simpan desain ciptaan AI ini sebagai Preset Pribadi di Galeri Template Saya">${uiIcon('star', 12)} Simpan "${escapeHtml(msg.presetName.slice(0, 28))}" Jadi Preset</button>
                      </div>
                    ` : ''}
                    ${msg.batchCount > 0 ? `
                      <div class="cpro-ai-batch-card">
                        <div class="cpro-ai-batch-card-head">
                          <strong>${uiIcon('users', 13)} Mail Merge Siap (${msg.batchCount} Peserta)</strong>
                          <small>${escapeHtml((msg.batchPreviewNames || []).slice(0, 3).join(', '))}${msg.batchCount > 3 ? `, +${msg.batchCount - 3} lainnya` : ''}</small>
                        </div>
                        <div class="cpro-ai-batch-actions">
                          <button type="button" class="btn btn-xs btn-primary" data-ai-bact="pages">${uiIcon('grid', 12)} Lihat Semua ${msg.batchCount} Halaman</button>
                          <button type="button" class="btn btn-xs btn-secondary" data-ai-bact="pdf">${uiIcon('filePdf', 12)} PDF Massal</button>
                          <button type="button" class="btn btn-xs btn-secondary" data-ai-bact="zip-pdf">${uiIcon('packageZip', 12)} ZIP PDF</button>
                          <button type="button" class="btn btn-xs btn-secondary" data-ai-bact="zip-png">${uiIcon('packageZip', 12)} ZIP PNG</button>
                          <button type="button" class="btn btn-xs btn-secondary" data-ai-bact="recap">${uiIcon('spreadsheet', 12)} Rekap .xlsx</button>
                          <button type="button" class="btn btn-xs btn-secondary" data-ai-bact="sahkan">${uiIcon('shieldCheck', 12)} Sahkan QR</button>
                        </div>
                      </div>
                    ` : ''}
                  </div>
                </div>
              `;
            }).join('')}
            ${aiSending ? `
              <div class="cpro-ai-msg is-assistant">
                <div class="cpro-ai-bubble is-assistant is-thinking">
                  <span class="cpro-ai-dots"><span></span><span></span><span></span></span>
                  <span id="cpro-ai-progress-lbl">${escapeHtml(aiProgressText || 'Merancang desain di kanvas...')}</span>
                </div>
              </div>
            ` : ''}
          </div>
        `;

        // Scroll ke pesan terbaru
        aiFeedEl.scrollTop = aiFeedEl.scrollHeight;

        // Bind Undo per-pesan AI
        aiFeedEl.querySelectorAll('[data-ai-undo]').forEach(btn => {
          btn.addEventListener('click', () => {
            const target = aiChatMessages.find(m => m.id === btn.dataset.aiUndo);
            if (!target || !target.beforeSnapshot || target.undone) return;
            pushUndo();
            Object.assign(config, JSON.parse(target.beforeSnapshot));
            ensureLayerOrder(config);
            target.undone = true;
            persistConfig();
            syncRightInspector();
            renderRulers();
            void redrawEditor().then(() => applyEditorZoom(editorZoom));
            renderAiFeed();
            showToast('Perubahan AI dibatalkan.', 'info');
          });
        });

        // Bind 1-klik simpan desain ciptaan AI sebagai Preset Pribadi di Galeri Template Saya
        aiFeedEl.querySelectorAll('[data-ai-save-preset]').forEach(btn => {
          btn.addEventListener('click', () => {
            const pName = btn.dataset.aiSavePreset || 'Preset AI Kustom';
            const customList = loadCustomTemplates();
            const { customBgDataUrl: _b, customLogoLeftUrl: _l, customLogoRightUrl: _r, ...cleanCfg } = config;
            const newTpl = {
              id: `custom_ai_${Date.now().toString(36)}`,
              name: pName,
              category: 'Penghargaan',
              badge: 'Preset AI',
              description: 'Preset desain kustom yang dirancang langsung oleh AI CertiPro.',
              isCustomTemplate: true,
              accentColor: config.accentColor || '#ea580c',
              secondaryColor: config.secondaryColor || '#9a3412',
              bgColor: config.bgColor1 || '#ffffff',
              config: JSON.parse(JSON.stringify({ ...cleanCfg, showQr: false }))
            };
            customList.unshift(newTpl);
            saveCustomTemplates(customList);
            showToast(`Preset "${pName}" disimpan ke Galeri → Template Saya!`, 'success');
          });
        });

        // Bind aksi Mail Merge instan di dalam bubble AI
        aiFeedEl.querySelectorAll('[data-ai-bact]').forEach(btn => {
          btn.addEventListener('click', () => {
            if (batchRows.length === 0) {
              showToast('Daftar peserta massal sudah kosong. Tempel daftar nama lagi di chat AI.', 'warning');
              return;
            }
            const act = btn.dataset.aiBact;
            if (act === 'pages') openBatchPagesGrid(true);
            else if (act === 'pdf') void exportPdfAction();
            else if (act === 'zip-pdf') void exportBatchZipAction('pdf');
            else if (act === 'zip-png') void exportBatchZipAction('png');
            else if (act === 'recap') void exportBatchRecapAction('xlsx');
            else if (act === 'sahkan') void authorizeCapLegalOnlyAction();
          });
        });
      };

      const autoResizeAiTextarea = () => {
        if (!aiInputEl) return;
        aiInputEl.style.height = 'auto';
        aiInputEl.style.height = `${Math.min(140, Math.max(44, aiInputEl.scrollHeight))}px`;
      };

      const captureCanvasVisionBase64 = () => {
        try {
          if (!canvas || !canvas.width || !canvas.height) return '';
          const scale = Math.min(1, 680 / Math.max(canvas.width, canvas.height));
          const tmp = document.createElement('canvas');
          tmp.width = Math.max(160, Math.round(canvas.width * scale));
          tmp.height = Math.max(120, Math.round(canvas.height * scale));
          const tctx = tmp.getContext('2d');
          tctx.fillStyle = '#ffffff';
          tctx.fillRect(0, 0, tmp.width, tmp.height);
          tctx.drawImage(canvas, 0, 0, tmp.width, tmp.height);
          const dataUrl = tmp.toDataURL('image/jpeg', 0.72);
          return dataUrl.split(',')[1] || '';
        } catch {
          return '';
        }
      };

      const updateAiProgressStatus = (stepText) => {
        aiProgressText = stepText;
        const lbl = host.querySelector('#cpro-ai-progress-lbl');
        if (lbl) lbl.textContent = stepText;
      };

      const submitAiPrompt = async (overrideText = '') => {
        if (aiSending) return;
        const text = String(overrideText || aiInputEl?.value || '').trim();
        if (!text) return;

        if (aiInputEl) {
          aiInputEl.value = '';
          autoResizeAiTextarea();
        }
        aiPlusMenu?.classList.add('hidden');

        aiChatMessages.push({
          id: `u_${Date.now().toString(36)}`,
          role: 'user',
          text
        });
        aiSending = true;
        aiProgressText = '① Menganalisis brief & melihat kondisi kanvas...';
        if (aiSendBtn) aiSendBtn.disabled = true;
        renderAiFeed();

        try {
          const school = getActiveUnitSchool();
          const preferOffline = aiSelectedApiId === '__local__';
          const preferredApiId = aiSelectedApiId && aiSelectedApiId !== '__local__' ? aiSelectedApiId : '';
          const beforeCanvasB64 = preferOffline ? '' : captureCanvasVisionBase64();

          const plan = await runCertificateAiCopilot(text, {
            config,
            schoolProfile: school,
            selectedIds: getActiveSelectedIds(),
            hitBoxes: lastHitBoxes,
            canvasSnapshotBase64: beforeCanvasB64,
            modeHint: aiComposerMode,
            preferredApiId,
            preferOffline,
            conversationHistory: aiChatMessages.slice(-8),
            onProgress: updateAiProgressStatus
          });

          const beforeSnapshot = snapshotConfigState();
          const prevOrient = config.orientation;
          const prevPaper = config.paperSize;
          const prevBackEnabled = Boolean(config.backPage?.enabled);

          const applied = applyCertificateAiPlan(config, plan, school);
          const didMutateDesign = plan.mode !== 'chat' || applied.changesSummary.length > 0;

          if (didMutateDesign) {
            pushUndo();
            const preservedLogoL = config.customLogoLeftUrl;
            const preservedLogoR = config.customLogoRightUrl;
            const preservedBg = plan.mode === 'scratch' ? '' : config.customBgDataUrl;
            Object.assign(config, applied.nextConfig);
            if (preservedLogoL && !config.customLogoLeftUrl) config.customLogoLeftUrl = preservedLogoL;
            if (preservedLogoR && !config.customLogoRightUrl) config.customLogoRightUrl = preservedLogoR;
            if (preservedBg && !config.customBgDataUrl) config.customBgDataUrl = preservedBg;
            ensureLayerOrder(config);
            if (applied.focusElementId) setSingleSelection(applied.focusElementId);
          }

          if (applied.batchData?.detected) {
            batchHeaders = applied.batchData.headers;
            batchRows = applied.batchData.rows;
            batchMapping = applied.batchData.mapping;
            batchPreviewIdx = 0;
            batchFileName = 'Paste-Chat-AI';
            activeAuthorizedBatchItems = null;
            syncBatchUiAfterAiPaste();
          }

          // Render Pass 1 ke kanvas agar AI Art Director bisa MELIHAT hasil nyatanya!
          renderRulers();
          await redrawEditor();

          let visionReview = null;
          if (didMutateDesign && plan.needsVisualReview) {
            updateAiProgressStatus('③ Menginspeksi hasil visual di kanvas (AI Art Director)...');
            const renderedB64 = preferOffline ? '' : captureCanvasVisionBase64();
            visionReview = await runArtDirectorVisualReview({
              config,
              hitBoxes: lastHitBoxes,
              renderedSnapshotBase64: renderedB64,
              originalPrompt: text,
              preferredApiId,
              preferOffline
            });

            if (visionReview?.needsRefinement && ((visionReview.elementOps?.length || 0) > 0 || visionReview.configPatch)) {
              updateAiProgressStatus('④ Menyempurnakan detail visual & proporsi akhir...');
              const refined = applyCertificateAiPlan(config, {
                mode: 'edit',
                configPatch: visionReview.configPatch,
                elementOps: visionReview.elementOps
              }, school);
              Object.assign(config, refined.nextConfig);
              auditAndFixCertificateLayout(config);
              ensureLayerOrder(config);
              await redrawEditor();
            }
          }

          if (batchPagesGridOpen) renderBatchPagesGrid();

          aiChatMessages.push({
            id: `a_${Date.now().toString(36)}`,
            role: 'assistant',
            text: plan.reply || 'Perubahan sudah diterapkan ke kanvas.',
            source: plan.source || 'local',
            presetName: applied.presetName || '',
            aestheticScore: visionReview?.score || 0,
            visionReviewed: Boolean(visionReview?.inspectedWithVision),
            visionCritique: visionReview?.critique || applied.designRationale || '',
            changes: applied.changesSummary || [],
            batchCount: applied.batchData?.count || 0,
            batchPreviewNames: applied.batchData?.previewNames || [],
            beforeSnapshot: didMutateDesign ? beforeSnapshot : null,
            undone: false
          });

          persistConfig();
          syncRightInspector();

          const layoutSizeChanged = prevOrient !== config.orientation || prevPaper !== config.paperSize;
          if (layoutSizeChanged) {
            applyEditorZoom(editorZoom);
          }
          if (prevBackEnabled !== Boolean(config.backPage?.enabled)) {
            if (config.backPage?.enabled) activeCertSide = 'front';
            renderApp();
            return;
          }
        } catch (err) {
          aiChatMessages.push({
            id: `e_${Date.now().toString(36)}`,
            role: 'assistant',
            text: `Maaf, terjadi kendala: ${err?.message || 'Gagal memproses perintah'}. Coba lagi atau pilih mesin "Cepat Lokal".`,
            source: 'local',
            changes: []
          });
        } finally {
          aiSending = false;
          if (aiSendBtn) aiSendBtn.disabled = false;
          renderAiFeed();
          aiInputEl?.focus();
        }
      };

      // Bind AI Composer Events
      aiInputEl?.addEventListener('input', autoResizeAiTextarea);
      aiInputEl?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
          e.preventDefault();
          void submitAiPrompt();
        }
      });
      aiSendBtn?.addEventListener('click', () => { void submitAiPrompt(); });

      host.querySelector('#btn-cpro-ai-newchat')?.addEventListener('click', () => {
        aiChatMessages = [];
        renderAiFeed();
        aiInputEl?.focus();
      });
      host.querySelector('#btn-cpro-ai-to-studio')?.addEventListener('click', () => {
        editorMode = 'studio';
        edLeftOpen = true;
        edRightOpen = true;
        renderApp();
      });
      host.querySelector('#cpro-ai-mode-sel')?.addEventListener('change', (e) => {
        aiComposerMode = e.target.value;
      });
      host.querySelector('#cpro-ai-model-sel')?.addEventListener('change', (e) => {
        aiSelectedApiId = e.target.value;
        const pill = host.querySelector('#cpro-ai-engine-pill');
        if (pill) pill.textContent = aiSelectedApiId === '__local__' ? 'Cepat Lokal' : 'Cerdas';
      });
      host.querySelector('#btn-cpro-ai-clear-sel')?.addEventListener('click', () => {
        setSingleSelection('');
        syncRightInspector();
        void redrawEditor();
      });
      host.querySelector('#btn-cpro-ai-clear-batch')?.addEventListener('click', () => {
        batchRows = [];
        batchHeaders = [];
        batchMapping = { nameCol: '', roleCol: '', extraCol: '', nomorCol: '' };
        batchPreviewIdx = 0;
        activeAuthorizedBatchItems = null;
        syncBatchUiAfterAiPaste();
        void redrawEditor();
        showToast('Daftar peserta massal dikosongkan.', 'info');
      });

      aiPlusBtn?.addEventListener('click', (e) => {
        e.stopPropagation();
        aiPlusMenu?.classList.toggle('hidden');
      });
      aiPlusMenu?.querySelectorAll('[data-ai-quick]').forEach(btn => {
        btn.addEventListener('click', () => {
          aiPlusMenu.classList.add('hidden');
          const q = btn.dataset.aiQuick;
          if (q === 'paste-sample') {
            const sample = AI_COPILOT_QUICK_PROMPTS.find(p => p.id === 'sample-batch');
            if (sample && aiInputEl) {
              aiInputEl.value = sample.prompt;
              autoResizeAiTextarea();
              aiInputEl.focus();
            }
          } else if (q === 'scratch-blank') {
            if (aiInputEl) {
              aiInputEl.value = 'Buat dari 0 sertifikat penghargaan tema hangat mewah untuk ';
              autoResizeAiTextarea();
              aiInputEl.focus();
            }
          } else if (q === 'upload-img') {
            host.querySelector('#cpro-upload-img')?.click();
          } else if (q === 'open-studio') {
            editorMode = 'studio';
            edLeftOpen = true;
            edRightOpen = true;
            renderApp();
          }
        });
      });

      aiGripBtn?.addEventListener('click', () => {
        aiPaneOpen = !aiPaneOpen;
        aiPaneEl?.classList.toggle('is-collapsed', !aiPaneOpen);
        studio3Col?.classList.toggle('is-ai-closed', !aiPaneOpen);
        aiGripBtn.classList.toggle('is-closed', !aiPaneOpen);
        aiGripBtn.title = aiPaneOpen ? 'Sembunyikan Panel AI' : 'Tampilkan Panel AI';
        aiGripBtn.innerHTML = `<span class="cpro-ai-grip-dots">⋮⋮</span>${uiIcon(aiPaneOpen ? 'chevronLeft' : 'chevronRight', 13)}`;
        host.querySelector('#btn-ed-toggle-left')?.classList.toggle('is-active', aiPaneOpen);
        requestAnimationFrame(() => applyEditorZoom(editorZoom));
      });

      renderAiFeed();
    }

    renderRulers();
    syncRightInspector();
    if (batchPagesGridOpen && batchRows.length > 0) renderBatchPagesGrid();
    void redrawEditor();
  };

  // =========================================================================
  // SCREEN 4: PROYEK SAYA (DRAF TERSIMPAN, DUPLIKAT, TEMPLATE & EXPORT/IMPORT JSON)
  // =========================================================================
  const renderProjectsScreen = (host) => {
    const projects = loadSavedProjects();
    host.innerHTML = `
      <div class="cpro-gallery-page">
        <div class="cpro-section-head">
          <div>
            <h2>Proyek Sertifikat Saya (${projects.length})</h2>
            <p>Draf desain tersimpan otomatis saat diedit. Bisa diduplikat, dijadikan Template Pribadi, atau di-export/import sebagai file <code>.json</code> antar perangkat.</p>
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <label class="btn btn-secondary" style="cursor:pointer;">
              ${uiIcon('upload', 15)} <span>Import Proyek (.json)</span>
              <input type="file" id="cpro-proj-import-file" accept=".json,application/json" class="hidden">
            </label>
            <button type="button" id="btn-cpro-proj-new" class="btn btn-primary">${uiIcon('plus', 15)} Buat Sertifikat Baru</button>
          </div>
        </div>
        ${projects.length === 0 ? `<div class="cpro-empty-box">Belum ada proyek sertifikat tersimpan. Buka Editor lalu klik <strong>Simpan</strong>, atau klik <strong>Import Proyek (.json)</strong>.</div>` : `
          <div class="cpro-list-cards">
            ${projects.map(p => `
              <div class="cpro-list-row ${p.id === activeProjectId ? 'is-active-proj' : ''}">
                <div style="min-width:0;">
                  <strong>${escapeHtml(p.name)} ${p.id === activeProjectId ? '<span class="cpro-proj-active-tag">Aktif · Auto-save</span>' : ''}</strong>
                  <small>Template: ${escapeHtml(resolveTemplateEntryById(p.templateId).name)} · Diperbarui ${new Date(p.updatedAt).toLocaleString('id-ID')}</small>
                </div>
                <div class="cpro-proj-actions">
                  <button type="button" class="btn btn-xs btn-primary" data-open-proj="${escapeHtml(p.id)}">Buka di Editor</button>
                  <button type="button" class="btn btn-xs btn-secondary" data-dup-proj="${escapeHtml(p.id)}" title="Buat salinan proyek ini">${uiIcon('duplicate', 12)} Duplikat</button>
                  <button type="button" class="btn btn-xs btn-secondary" data-tpl-proj="${escapeHtml(p.id)}" title="Simpan ke Galeri → Template Saya">${uiIcon('star', 12)} Template</button>
                  <button type="button" class="btn btn-xs btn-secondary" data-exp-proj="${escapeHtml(p.id)}" title="Unduh file cadangan proyek (.json)">${uiIcon('download', 12)} .json</button>
                  <button type="button" class="btn btn-xs btn-secondary cpro-danger-text" data-del-proj="${escapeHtml(p.id)}">Hapus</button>
                </div>
              </div>
            `).join('')}
          </div>
        `}
      </div>
    `;
    host.querySelector('#btn-cpro-proj-new')?.addEventListener('click', () => { activeProjectId = null; activeScreen = 'gallery'; renderApp(); });
    host.querySelector('#cpro-proj-import-file')?.addEventListener('change', async (e) => {
      const f = e.target.files?.[0];
      if (!f) return;
      try {
        const text = await f.text();
        const imported = parseCertProjectPayload(text);
        const cur = loadSavedProjects();
        saveProjectsList([imported, ...cur]);
        showToast(`Proyek "${imported.name}" berhasil diimpor.`, 'success');
        renderProjectsScreen(host);
      } catch (err) {
        showToast(`Gagal mengimpor file proyek: ${err?.message || 'Format JSON tidak valid'}`, 'error');
      } finally {
        e.target.value = '';
      }
    });
    host.querySelectorAll('[data-open-proj]').forEach(btn => {
      btn.addEventListener('click', () => {
        const hit = projects.find(p => p.id === btn.dataset.openProj);
        if (hit?.config) {
          activeProjectId = hit.id;
          config = { ...config, ...JSON.parse(JSON.stringify(hit.config)), showQr: false };
          migrateLegacyGroupedElements(config, getActiveUnitSchool());
          ensureLayerOrder(config);
          persistConfig();
          sidebarCollapsed = true;
          activeScreen = 'editor';
          renderApp();
        }
      });
    });
    host.querySelectorAll('[data-dup-proj]').forEach(btn => {
      btn.addEventListener('click', () => {
        const hit = projects.find(p => p.id === btn.dataset.dupProj);
        if (!hit) return;
        const copy = {
          ...JSON.parse(JSON.stringify(hit)),
          id: `proj-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
          name: `${hit.name} (Salinan)`.slice(0, 90),
          updatedAt: new Date().toISOString()
        };
        saveProjectsList([copy, ...projects]);
        showToast(`Proyek diduplikat menjadi "${copy.name}".`, 'success');
        renderProjectsScreen(host);
      });
    });
    host.querySelectorAll('[data-tpl-proj]').forEach(btn => {
      btn.addEventListener('click', () => {
        const hit = projects.find(p => p.id === btn.dataset.tplProj);
        if (!hit?.config) return;
        saveConfigAsCustomTemplate(hit.config, hit.name);
      });
    });
    host.querySelectorAll('[data-exp-proj]').forEach(btn => {
      btn.addEventListener('click', () => {
        const hit = projects.find(p => p.id === btn.dataset.expProj);
        if (!hit) return;
        const jsonStr = serializeCertProjectPayload(hit);
        const fname = `${sanitizeCertificateFilename(hit.name, 'Proyek_CertiPro')}.certipro.json`;
        downloadFile(jsonStr, fname, 'application/json;charset=utf-8');
        showToast(`Proyek diekspor ke "${fname}".`, 'success');
      });
    });
    host.querySelectorAll('[data-del-proj]').forEach(btn => {
      btn.addEventListener('click', () => {
        const delId = btn.dataset.delProj;
        if (activeProjectId === delId) activeProjectId = null;
        saveProjectsList(projects.filter(p => p.id !== delId));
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
