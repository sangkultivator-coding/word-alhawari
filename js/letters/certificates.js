/**
 * certificates.js — Engine Sertifikat & Piagam Digital (Satuan, Massal Excel, AI & QR Verifikasi)
 * Mendukung 8 template mewah (termasuk ornamen emas & guilloche), font kaligrafi/display lengkap,
 * tata letak bebas per elemen (x/y/font/ukuran/warna), generasi AI, & pengesahan QR Batch.
 */

import { DEFAULT_SCHOOL_PROFILE, resolveSchoolProfileForUnit } from './schoolProfile.js';
import { buildOrderedNomorSurat, toRomanMonth } from './numbering.js';
import { resolveRowValue, parseSpreadsheetInput } from './mailMerge.js';
import {
  buildVerificationId,
  buildVerificationPayload,
  generateQrPngDataUrl
} from './verification.js';
import { callAiApi } from '../ai/client.js';

export const CERTIFICATE_FONTS = Object.freeze([
  { id: 'cinzel', label: 'Cinzel (Judul Klasik Mewah)', family: '"Cinzel", Georgia, serif', category: 'Display' },
  { id: 'playfair', label: 'Playfair Display (Editorial Elegan)', family: '"Playfair Display", Georgia, serif', category: 'Display' },
  { id: 'cormorant', label: 'Cormorant Garamond (Halus Klasik)', family: '"Cormorant Garamond", Georgia, serif', category: 'Display' },
  { id: 'great-vibes', label: 'Great Vibes (Kaligrafi Nama)', family: '"Great Vibes", "Brush Script MT", cursive', category: 'Kaligrafi' },
  { id: 'alex-brush', label: 'Alex Brush (Kaligrafi Tegas)', family: '"Alex Brush", "Brush Script MT", cursive', category: 'Kaligrafi' },
  { id: 'dancing-script', label: 'Dancing Script (Tulis Tangan Modern)', family: '"Dancing Script", cursive', category: 'Kaligrafi' },
  { id: 'montserrat', label: 'Montserrat (Modern Geometris)', family: '"Montserrat", "Segoe UI", sans-serif', category: 'Modern' },
  { id: 'poppins', label: 'Poppins (Bersih Kontemporer)', family: '"Poppins", "Segoe UI", sans-serif', category: 'Modern' },
  { id: 'inter', label: 'Inter (Enterprise Minimalis)', family: 'Inter, "Segoe UI", sans-serif', category: 'Modern' },
  { id: 'georgia', label: 'Georgia (Serif Standar)', family: 'Georgia, "Times New Roman", serif', category: 'Formal' },
  { id: 'times', label: 'Times New Roman (Resmi Dinas)', family: '"Times New Roman", Times, serif', category: 'Formal' }
]);

export const CERTIFICATE_TEXT_EFFECTS = Object.freeze([
  { id: 'none', label: 'Tanpa Efek' },
  { id: 'shadow', label: 'Bayangan Halus' },
  { id: 'deep-shadow', label: 'Bayangan 3D Tebal' },
  { id: 'gold-foil', label: 'Foil Emas Metalik' },
  { id: 'rose-gold', label: 'Foil Rose Gold' },
  { id: 'silver-foil', label: 'Foil Perak / Platinum' },
  { id: 'royal-grad', label: 'Gradasi Biru Royal' },
  { id: 'emerald-grad', label: 'Gradasi Hijau Zamrud' },
  { id: 'outline', label: 'Garis Tepi Emas' },
  { id: 'outline-white', label: 'Garis Tepi Putih (Kontras)' },
  { id: 'emboss', label: 'Timbul / Emboss Klasik' },
  { id: 'hollow', label: 'Garis Tepi Kosong (Hollow)' },
  { id: 'glow', label: 'Cahaya Emas Lembut' },
  { id: 'double-stroke', label: 'Bingkai Emas + Bayangan' }
]);

export const CERTIFICATE_ASSET_CATEGORIES = Object.freeze([
  'Semua',
  'Piala & Medali',
  'Pita & Banner',
  'Ornamen',
  'Ikon & Stempel'
]);

export const CERTIFICATE_ASSET_LIBRARY = Object.freeze([
  { id: 'trophy-gold', name: 'Piala Emas', category: 'Piala & Medali', src: 'img/cert-assets/trophy-gold.svg', defaultSizePx: 145, xPct: 18, yPct: 52 },
  { id: 'medal-gold-ribbon', name: 'Medali Pita', category: 'Piala & Medali', src: 'img/cert-assets/medal-gold-ribbon.svg', defaultSizePx: 135, xPct: 82, yPct: 52 },
  { id: 'medal-star-seal', name: 'Segel Emas Pita', category: 'Piala & Medali', src: 'img/cert-assets/medal-star-seal.svg', defaultSizePx: 150, xPct: 24, yPct: 81 },
  { id: 'seal-wax-red', name: 'Segel Lilin Merah', category: 'Piala & Medali', src: 'img/cert-assets/seal-wax-red.svg', defaultSizePx: 135, xPct: 24, yPct: 81 },
  { id: 'crown-gold', name: 'Mahkota Emas', category: 'Piala & Medali', src: 'img/cert-assets/crown-gold.svg', defaultSizePx: 120, xPct: 50, yPct: 26 },

  { id: 'ribbon-banner-gold', name: 'Pita Banner Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-banner-gold.svg', defaultSizePx: 340, xPct: 50, yPct: 66 },
  { id: 'ribbon-banner-navy', name: 'Pita Banner Navy', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-banner-navy.svg', defaultSizePx: 340, xPct: 50, yPct: 66 },
  { id: 'ribbon-corner-gold', name: 'Pita Sudut Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-corner-gold.svg', defaultSizePx: 190, xPct: 8, yPct: 12 },
  { id: 'badge-shield-gold', name: 'Perisai Kehormatan', category: 'Pita & Banner', src: 'img/cert-assets/badge-shield-gold.svg', defaultSizePx: 125, xPct: 18, yPct: 80 },

  { id: 'laurel-wreath-gold', name: 'Daun Salam Emas', category: 'Ornamen', src: 'img/cert-assets/laurel-wreath-gold.svg', defaultSizePx: 140, xPct: 50, yPct: 24 },
  { id: 'laurel-star-crest', name: 'Lambang Bintang', category: 'Ornamen', src: 'img/cert-assets/laurel-star-crest.svg', defaultSizePx: 210, xPct: 50, yPct: 24 },
  { id: 'divider-fleuron-gold', name: 'Pembatas Klasik', category: 'Ornamen', src: 'img/cert-assets/divider-fleuron-gold.svg', defaultSizePx: 340, xPct: 50, yPct: 59 },
  { id: 'divider-islamic-arch', name: 'Ornamen Kubah Islami', category: 'Ornamen', src: 'img/cert-assets/divider-islamic-arch.svg', defaultSizePx: 280, xPct: 50, yPct: 24 },
  { id: 'corner-ornament-gold', name: 'Ukiran Sudut Emas', category: 'Ornamen', src: 'img/cert-assets/corner-ornament-gold.svg', defaultSizePx: 150, xPct: 10, yPct: 14 },

  { id: 'grad-cap-gold', name: 'Toga Wisuda', category: 'Ikon & Stempel', src: 'img/cert-assets/grad-cap-gold.svg', defaultSizePx: 125, xPct: 50, yPct: 25 },
  { id: 'open-book-gold', name: 'Buku & Ilmu', category: 'Ikon & Stempel', src: 'img/cert-assets/open-book-gold.svg', defaultSizePx: 130, xPct: 50, yPct: 25 },
  { id: 'quran-rehal-gold', name: 'Al-Quran & Rehal', category: 'Ikon & Stempel', src: 'img/cert-assets/quran-rehal-gold.svg', defaultSizePx: 135, xPct: 50, yPct: 25 },
  { id: 'star-burst-gold', name: 'Tiga Bintang Emas', category: 'Ikon & Stempel', src: 'img/cert-assets/star-burst-gold.svg', defaultSizePx: 150, xPct: 50, yPct: 25 },
  { id: 'quill-scroll-gold', name: 'Pena & Piagam', category: 'Ikon & Stempel', src: 'img/cert-assets/quill-scroll-gold.svg', defaultSizePx: 130, xPct: 18, yPct: 80 },
  { id: 'verified-stamp-green', name: 'Stempel Resmi Hijau', category: 'Ikon & Stempel', src: 'img/cert-assets/verified-stamp-green.svg', defaultSizePx: 135, xPct: 54, yPct: 82 }
]);

export const CERTIFICATE_FRAME_STYLES = Object.freeze([
  { id: 'auto', label: 'Bawaan Template', tag: 'Default' },
  { id: 'bevel-3d', label: 'Bingkai 3D Bevel Timbul', tag: '3D' },
  { id: 'double-3d', label: 'Ganda 3D Relief Mewah', tag: '3D' },
  { id: 'classic-double', label: 'Ganda Klasik Resmi', tag: 'Klasik' },
  { id: 'royal-bevel', label: 'Oktagon Potong Sudut', tag: 'Kerajaan' },
  { id: 'luxury-ribbon', label: 'Pita Gelombang Diagonal', tag: 'Mewah' },
  { id: 'islamic-ornate', label: 'Ornamen Bintang Islami', tag: 'Islami' },
  { id: 'baroque-gold', label: 'Ukiran Baroque Sudut', tag: 'Kerajaan' },
  { id: 'art-deco', label: 'Art Deco Geometris', tag: 'Mewah' },
  { id: 'laurel-arch', label: 'Bingkai Daun Salam', tag: 'Prestasi' },
  { id: 'diamond-corner', label: 'Sudut Berlian & Medali', tag: '3D' },
  { id: 'wave-modern', label: 'Gelombang Pita Modern', tag: 'Modern' },
  { id: 'greek-key', label: 'Sudut Meander Klasik', tag: 'Klasik' },
  { id: 'royal-crest', label: 'Lencana Sudut Bertingkat', tag: 'Kerajaan' },
  { id: 'modern-minimal', label: 'Modern Minimalis Rounded', tag: 'Modern' },
  { id: 'ribbon-stripe', label: 'Pita Samping Eksekutif', tag: 'Modern' },
  { id: 'neon-frame', label: 'Garis Bercahaya Elegan', tag: 'Glow' },
  { id: 'none', label: 'Tanpa Bingkai', tag: 'Polos' }
]);

export const CERTIFICATE_FRAME_FINISHES = Object.freeze([
  { id: 'solid', label: 'Warna Solid Rapi' },
  { id: 'gradient', label: 'Gradasi 3 Warna' },
  { id: 'gold-metallic', label: 'Logam Emas 24K' },
  { id: 'gold-champagne', label: 'Emas Sampanye Halus' },
  { id: 'bronze-antique', label: 'Perunggu Antik 3D' },
  { id: 'silver-metallic', label: 'Perak / Platinum Kilap' },
  { id: 'chrome-mirror', label: 'Krom Cermin 3D' },
  { id: 'rose-gold', label: 'Rose Gold Elegan' },
  { id: 'emerald-metallic', label: 'Zamrud Al-Hawari' },
  { id: 'sapphire-metallic', label: 'Biru Safir Kerajaan' },
  { id: 'ruby-metallic', label: 'Merah Rubi Kehormatan' },
  { id: 'obsidian-gold', label: 'Obsidian Hitam Emas' },
  { id: 'pearl-iridescent', label: 'Mutiara Berkilau' },
  { id: 'royal-copper', label: 'Tembaga Hangat Klasik' }
]);

export const CERTIFICATE_FRAME_TEXTURES = Object.freeze([
  { id: 'none', label: 'Halus Polos' },
  { id: 'brushed', label: 'Serat Logam Sikat' },
  { id: 'engraved', label: 'Ukiran Garis Halus' },
  { id: 'dotted', label: 'Manik / Mutiara Tepi' },
  { id: 'weave', label: 'Serat Anyaman Klasik' },
  { id: 'diamond-mesh', label: 'Serat Berlian Silang' },
  { id: 'wood-grain', label: 'Serat Kayu Mahoni' },
  { id: 'stitch-gold', label: 'Jahitan Benang Emas' },
  { id: 'scallop-lace', label: 'Renda Gelombang Halus' },
  { id: 'fluted-3d', label: 'Alur Garis 3D Timbul' },
  { id: 'guilloche-band', label: 'Pita Guilloche Halus' },
  { id: 'star-studs', label: 'Bertabur Bintang Mikro' }
]);

export const CERTIFICATE_FRAME_PRESET_CATEGORIES = Object.freeze([
  'Semua',
  '3D Mewah',
  'Klasik',
  'Islami',
  'Modern',
  'VIP Gelap'
]);

export const CERTIFICATE_FRAME_PRESETS = Object.freeze([
  // 3D MEWAH (8 preset dengan bevel & relief 3D tegas)
  { id: 'gold-bevel-3d', label: 'Emas Bevel 3D', category: '3D Mewah', frameStyle: 'bevel-3d', frameFinish: 'gold-metallic', frameTexture: 'fluted-3d', frameWidth: 26, frameInset: 36, frameRadius: 0, frameGlow: 34, frameGlowColor: '#fde68a', frameSheen: 68, frameShadow: 62, frameOrnaments: true, accentColor: '#92400e', secondaryColor: '#f59e0b', frameColor3: '#fef9c3' },
  { id: 'double-relief-gold', label: 'Relief Emas Ganda 3D', category: '3D Mewah', frameStyle: 'double-3d', frameFinish: 'gold-champagne', frameTexture: 'engraved', frameWidth: 24, frameInset: 38, frameRadius: 0, frameGlow: 28, frameGlowColor: '#fef08a', frameSheen: 58, frameShadow: 58, frameOrnaments: true, accentColor: '#b45309', secondaryColor: '#eab308', frameColor3: '#fffbeb' },
  { id: 'platinum-bevel-3d', label: 'Platinum Bevel 3D', category: '3D Mewah', frameStyle: 'bevel-3d', frameFinish: 'chrome-mirror', frameTexture: 'brushed', frameWidth: 24, frameInset: 36, frameRadius: 0, frameGlow: 32, frameGlowColor: '#e2e8f0', frameSheen: 74, frameShadow: 56, frameOrnaments: true, accentColor: '#334155', secondaryColor: '#94a3b8', frameColor3: '#ffffff' },
  { id: 'mahogany-gold-3d', label: 'Kayu Mahoni 3D Emas', category: '3D Mewah', frameStyle: 'bevel-3d', frameFinish: 'bronze-antique', frameTexture: 'wood-grain', frameWidth: 28, frameInset: 34, frameRadius: 0, frameGlow: 20, frameGlowColor: '#fde68a', frameSheen: 38, frameShadow: 68, frameOrnaments: true, accentColor: '#5c2d16', secondaryColor: '#d97706', frameColor3: '#fcd34d' },
  { id: 'diamond-royal-3d', label: 'Berlian Kerajaan 3D', category: '3D Mewah', frameStyle: 'diamond-corner', frameFinish: 'gold-metallic', frameTexture: 'diamond-mesh', frameWidth: 22, frameInset: 40, frameRadius: 0, frameGlow: 38, frameGlowColor: '#fef08a', frameSheen: 64, frameShadow: 55, frameOrnaments: true, accentColor: '#78350f', secondaryColor: '#f59e0b', frameColor3: '#fef9c3' },
  { id: 'sapphire-relief-3d', label: 'Safir Relief 3D', category: '3D Mewah', frameStyle: 'double-3d', frameFinish: 'sapphire-metallic', frameTexture: 'fluted-3d', frameWidth: 24, frameInset: 38, frameRadius: 4, frameGlow: 34, frameGlowColor: '#93c5fd', frameSheen: 60, frameShadow: 56, frameOrnaments: true, accentColor: '#1e3a8a', secondaryColor: '#f59e0b', frameColor3: '#93c5fd' },
  { id: 'rosegold-bevel-3d', label: 'Rose Gold 3D', category: '3D Mewah', frameStyle: 'bevel-3d', frameFinish: 'rose-gold', frameTexture: 'dotted', frameWidth: 24, frameInset: 36, frameRadius: 0, frameGlow: 34, frameGlowColor: '#fecdd3', frameSheen: 64, frameShadow: 54, frameOrnaments: true, accentColor: '#9f1239', secondaryColor: '#fb7185', frameColor3: '#ffe4e6' },
  { id: 'emerald-bevel-3d', label: 'Zamrud 3D Al-Hawari', category: '3D Mewah', frameStyle: 'double-3d', frameFinish: 'emerald-metallic', frameTexture: 'engraved', frameWidth: 24, frameInset: 38, frameRadius: 0, frameGlow: 30, frameGlowColor: '#86efac', frameSheen: 54, frameShadow: 56, frameOrnaments: true, accentColor: '#065f46', secondaryColor: '#d97706', frameColor3: '#a7f3d0' },

  // KLASIK & KERAJAAN (7 preset)
  { id: 'royal-gold-metal', label: 'Oktagon Emas Klasik', category: 'Klasik', frameStyle: 'royal-bevel', frameFinish: 'gold-metallic', frameTexture: 'engraved', frameWidth: 20, frameInset: 44, frameRadius: 0, frameGlow: 32, frameGlowColor: '#fde68a', frameSheen: 58, frameShadow: 44, frameOrnaments: true, accentColor: '#9a3412', secondaryColor: '#d97706', frameColor3: '#fef08a' },
  { id: 'baroque-imperial', label: 'Ukiran Baroque Emas', category: 'Klasik', frameStyle: 'baroque-gold', frameFinish: 'gold-metallic', frameTexture: 'weave', frameWidth: 22, frameInset: 42, frameRadius: 0, frameGlow: 36, frameGlowColor: '#fef08a', frameSheen: 52, frameShadow: 48, frameOrnaments: true, accentColor: '#78350f', secondaryColor: '#f59e0b', frameColor3: '#fef9c3' },
  { id: 'laurel-prestige', label: 'Mahkota Daun Salam', category: 'Klasik', frameStyle: 'laurel-arch', frameFinish: 'gold-champagne', frameTexture: 'stitch-gold', frameWidth: 18, frameInset: 42, frameRadius: 0, frameGlow: 26, frameGlowColor: '#fef08a', frameSheen: 46, frameShadow: 40, frameOrnaments: true, accentColor: '#92400e', secondaryColor: '#d97706', frameColor3: '#fef9c3' },
  { id: 'greek-heritage', label: 'Meander Akademik', category: 'Klasik', frameStyle: 'greek-key', frameFinish: 'bronze-antique', frameTexture: 'fluted-3d', frameWidth: 18, frameInset: 40, frameRadius: 0, frameGlow: 20, frameGlowColor: '#fcd34d', frameSheen: 42, frameShadow: 44, frameOrnaments: true, accentColor: '#78350f', secondaryColor: '#b45309', frameColor3: '#fde68a' },
  { id: 'royal-crest-gold', label: 'Lencana Bertingkat', category: 'Klasik', frameStyle: 'royal-crest', frameFinish: 'royal-copper', frameTexture: 'guilloche-band', frameWidth: 20, frameInset: 40, frameRadius: 0, frameGlow: 28, frameGlowColor: '#fed7aa', frameSheen: 50, frameShadow: 46, frameOrnaments: true, accentColor: '#9a3412', secondaryColor: '#f59e0b', frameColor3: '#ffedd5' },
  { id: 'ruby-honor-classic', label: 'Marun Rubi Kehormatan', category: 'Klasik', frameStyle: 'classic-double', frameFinish: 'ruby-metallic', frameTexture: 'dotted', frameWidth: 20, frameInset: 38, frameRadius: 0, frameGlow: 28, frameGlowColor: '#fecaca', frameSheen: 48, frameShadow: 46, frameOrnaments: true, accentColor: '#881337', secondaryColor: '#d97706', frameColor3: '#fda4af' },
  { id: 'pearl-ivory-lace', label: 'Mutiara Renda Halus', category: 'Klasik', frameStyle: 'classic-double', frameFinish: 'pearl-iridescent', frameTexture: 'scallop-lace', frameWidth: 18, frameInset: 40, frameRadius: 8, frameGlow: 24, frameGlowColor: '#fef9c3', frameSheen: 44, frameShadow: 32, frameOrnaments: true, accentColor: '#92400e', secondaryColor: '#d97706', frameColor3: '#ffffff' },

  // ISLAMI & SYAHADAH (5 preset)
  { id: 'emerald-islamic', label: 'Zamrud Islami Resmi', category: 'Islami', frameStyle: 'islamic-ornate', frameFinish: 'emerald-metallic', frameTexture: 'dotted', frameWidth: 18, frameInset: 40, frameRadius: 6, frameGlow: 28, frameGlowColor: '#86efac', frameSheen: 42, frameShadow: 40, frameOrnaments: true, accentColor: '#065f46', secondaryColor: '#d97706', frameColor3: '#34d399' },
  { id: 'tahfidz-gold-star', label: 'Tahfidz Bintang Emas', category: 'Islami', frameStyle: 'islamic-ornate', frameFinish: 'gold-metallic', frameTexture: 'star-studs', frameWidth: 20, frameInset: 40, frameRadius: 0, frameGlow: 36, frameGlowColor: '#fef08a', frameSheen: 56, frameShadow: 44, frameOrnaments: true, accentColor: '#064e3b', secondaryColor: '#f59e0b', frameColor3: '#fef08a' },
  { id: 'madinah-teal-gold', label: 'Teal Madinah Emas', category: 'Islami', frameStyle: 'royal-bevel', frameFinish: 'gradient', frameTexture: 'guilloche-band', frameWidth: 18, frameInset: 42, frameRadius: 0, frameGlow: 28, frameGlowColor: '#99f6e4', frameSheen: 44, frameShadow: 38, frameOrnaments: true, accentColor: '#0f766e', secondaryColor: '#eab308', frameColor3: '#5eead4' },
  { id: 'pesantren-classic', label: 'Syahadah Zamrud 3D', category: 'Islami', frameStyle: 'bevel-3d', frameFinish: 'emerald-metallic', frameTexture: 'weave', frameWidth: 24, frameInset: 36, frameRadius: 0, frameGlow: 24, frameGlowColor: '#bbf7d0', frameSheen: 46, frameShadow: 54, frameOrnaments: true, accentColor: '#14532d', secondaryColor: '#eab308', frameColor3: '#86efac' },
  { id: 'andalusia-copper', label: 'Andalusia Tembaga', category: 'Islami', frameStyle: 'islamic-ornate', frameFinish: 'royal-copper', frameTexture: 'engraved', frameWidth: 20, frameInset: 40, frameRadius: 4, frameGlow: 26, frameGlowColor: '#fed7aa', frameSheen: 48, frameShadow: 42, frameOrnaments: true, accentColor: '#7c2d12', secondaryColor: '#f59e0b', frameColor3: '#fde68a' },

  // MODERN & EKSEKUTIF (7 preset)
  { id: 'navy-gold-exec', label: 'Navy Pita Eksekutif', category: 'Modern', frameStyle: 'luxury-ribbon', frameFinish: 'sapphire-metallic', frameTexture: 'brushed', frameWidth: 16, frameInset: 38, frameRadius: 6, frameGlow: 24, frameGlowColor: '#93c5fd', frameSheen: 48, frameShadow: 40, frameOrnaments: true, accentColor: '#0f172a', secondaryColor: '#d97706', frameColor3: '#1e40af' },
  { id: 'art-deco-gold', label: 'Art Deco Emas Modern', category: 'Modern', frameStyle: 'art-deco', frameFinish: 'gold-metallic', frameTexture: 'brushed', frameWidth: 18, frameInset: 40, frameRadius: 0, frameGlow: 30, frameGlowColor: '#fde68a', frameSheen: 60, frameShadow: 42, frameOrnaments: true, accentColor: '#0f172a', secondaryColor: '#f59e0b', frameColor3: '#fef08a' },
  { id: 'wave-ocean-pro', label: 'Gelombang Biru Pro', category: 'Modern', frameStyle: 'wave-modern', frameFinish: 'sapphire-metallic', frameTexture: 'none', frameWidth: 16, frameInset: 38, frameRadius: 10, frameGlow: 26, frameGlowColor: '#bfdbfe', frameSheen: 42, frameShadow: 34, frameOrnaments: false, accentColor: '#1d4ed8', secondaryColor: '#eab308', frameColor3: '#60a5fa' },
  { id: 'wave-emerald-pro', label: 'Gelombang Hijau Segar', category: 'Modern', frameStyle: 'wave-modern', frameFinish: 'emerald-metallic', frameTexture: 'stitch-gold', frameWidth: 16, frameInset: 38, frameRadius: 10, frameGlow: 24, frameGlowColor: '#bbf7d0', frameSheen: 38, frameShadow: 34, frameOrnaments: false, accentColor: '#0f766e', secondaryColor: '#f59e0b', frameColor3: '#34d399' },
  { id: 'platinum-modern', label: 'Perak Minimalis', category: 'Modern', frameStyle: 'modern-minimal', frameFinish: 'silver-metallic', frameTexture: 'brushed', frameWidth: 14, frameInset: 42, frameRadius: 18, frameGlow: 28, frameGlowColor: '#e2e8f0', frameSheen: 62, frameShadow: 32, frameOrnaments: false, accentColor: '#334155', secondaryColor: '#94a3b8', frameColor3: '#f8fafc' },
  { id: 'stripe-royal-blue', label: 'Pita Samping Biru', category: 'Modern', frameStyle: 'ribbon-stripe', frameFinish: 'sapphire-metallic', frameTexture: 'fluted-3d', frameWidth: 18, frameInset: 36, frameRadius: 6, frameGlow: 20, frameGlowColor: '#93c5fd', frameSheen: 40, frameShadow: 36, frameOrnaments: false, accentColor: '#1e3a8a', secondaryColor: '#eab308', frameColor3: '#60a5fa' },
  { id: 'rosegold-chic', label: 'Rose Gold Minimalis', category: 'Modern', frameStyle: 'modern-minimal', frameFinish: 'rose-gold', frameTexture: 'dotted', frameWidth: 14, frameInset: 42, frameRadius: 16, frameGlow: 32, frameGlowColor: '#fecdd3', frameSheen: 54, frameShadow: 30, frameOrnaments: false, accentColor: '#9f1239', secondaryColor: '#fb7185', frameColor3: '#ffe4e6' },

  // VIP GELAP & GLOW (5 preset)
  { id: 'obsidian-vip-3d', label: 'Obsidian Emas 3D VIP', category: 'VIP Gelap', frameStyle: 'bevel-3d', frameFinish: 'obsidian-gold', frameTexture: 'diamond-mesh', frameWidth: 26, frameInset: 34, frameRadius: 0, frameGlow: 48, frameGlowColor: '#fde047', frameSheen: 72, frameShadow: 64, frameOrnaments: true, accentColor: '#09090b', secondaryColor: '#eab308', frameColor3: '#fef08a' },
  { id: 'neon-gold-aura', label: 'Aura Emas Bercahaya', category: 'VIP Gelap', frameStyle: 'neon-frame', frameFinish: 'gold-metallic', frameTexture: 'star-studs', frameWidth: 16, frameInset: 40, frameRadius: 14, frameGlow: 72, frameGlowColor: '#fde047', frameSheen: 68, frameShadow: 38, frameOrnaments: false, accentColor: '#d97706', secondaryColor: '#fef08a', frameColor3: '#ffffff' },
  { id: 'neon-sapphire-aura', label: 'Aura Safir Elektrik', category: 'VIP Gelap', frameStyle: 'neon-frame', frameFinish: 'sapphire-metallic', frameTexture: 'brushed', frameWidth: 16, frameInset: 40, frameRadius: 14, frameGlow: 74, frameGlowColor: '#60a5fa', frameSheen: 64, frameShadow: 38, frameOrnaments: false, accentColor: '#1d4ed8', secondaryColor: '#93c5fd', frameColor3: '#ffffff' },
  { id: 'obsidian-artdeco', label: 'Art Deco Hitam VIP', category: 'VIP Gelap', frameStyle: 'art-deco', frameFinish: 'obsidian-gold', frameTexture: 'engraved', frameWidth: 22, frameInset: 38, frameRadius: 0, frameGlow: 42, frameGlowColor: '#fde68a', frameSheen: 64, frameShadow: 52, frameOrnaments: true, accentColor: '#18181b', secondaryColor: '#f59e0b', frameColor3: '#fef08a' },
  { id: 'imperial-diamond-vip', label: 'Berlian Krom VIP', category: 'VIP Gelap', frameStyle: 'diamond-corner', frameFinish: 'chrome-mirror', frameTexture: 'star-studs', frameWidth: 22, frameInset: 38, frameRadius: 0, frameGlow: 52, frameGlowColor: '#f8fafc', frameSheen: 78, frameShadow: 56, frameOrnaments: true, accentColor: '#1e293b', secondaryColor: '#e2e8f0', frameColor3: '#ffffff' }
]);

export const CERTIFICATE_BG_PATTERNS = Object.freeze([
  { id: 'auto', label: 'Bawaan Template' },
  { id: 'none', label: 'Tanpa Pola' },
  { id: 'guilloche', label: 'Roset Guilloche Klasik' },
  { id: 'islamic-geo', label: 'Geometris Islami' },
  { id: 'sunburst', label: 'Sinar Cahaya Radial' },
  { id: 'dots-luxury', label: 'Titik Halus Minimalis' },
  { id: 'diagonal-lines', label: 'Garis Sutra Diagonal' },
  { id: 'paper-grain', label: 'Serat Kertas Piagam' }
]);

export const CERTIFICATE_BG_PRESETS = Object.freeze([
  { id: 'ivory-classic', label: 'Krem Gading', bgMode: 'radial', bgColor1: '#fffdf7', bgColor2: '#fef3c7', bgColor3: '#fde68a', bgAngle: 135, bgLightGlow: 35, bgLightColor: '#ffffff', bgShimmer: 18, bgVignette: 12, bgPattern: 'guilloche' },
  { id: 'pearl-white', label: 'Putih Mutiara', bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#f1f5f9', bgColor3: '#e2e8f0', bgAngle: 135, bgLightGlow: 28, bgLightColor: '#ffffff', bgShimmer: 22, bgVignette: 8, bgPattern: 'diagonal-lines' },
  { id: 'champagne-gold', label: 'Emas Sampanye', bgMode: 'silk', bgColor1: '#fef9c3', bgColor2: '#fde68a', bgColor3: '#fffbeb', bgAngle: 125, bgLightGlow: 45, bgLightColor: '#fffbeb', bgShimmer: 42, bgVignette: 18, bgPattern: 'sunburst' },
  { id: 'sky-formal', label: 'Biru Langit', bgMode: 'linear', bgColor1: '#f0f9ff', bgColor2: '#e0f2fe', bgColor3: '#ffffff', bgAngle: 150, bgLightGlow: 38, bgLightColor: '#ffffff', bgShimmer: 24, bgVignette: 10, bgPattern: 'dots-luxury' },
  { id: 'mint-alhawari', label: 'Zamrud Lembut', bgMode: 'radial', bgColor1: '#f0fdf4', bgColor2: '#dcfce7', bgColor3: '#fef9c3', bgAngle: 135, bgLightGlow: 32, bgLightColor: '#ffffff', bgShimmer: 20, bgVignette: 12, bgPattern: 'islamic-geo' },
  { id: 'royal-midnight', label: 'Navy Malam VIP', bgMode: 'radial', bgColor1: '#1e3a8a', bgColor2: '#0f172a', bgColor3: '#020617', bgAngle: 135, bgLightGlow: 40, bgLightColor: '#fde68a', bgShimmer: 48, bgVignette: 35, bgPattern: 'sunburst', textColor: '#f8fafc', accentColor: '#f59e0b', secondaryColor: '#fde047' },
  { id: 'obsidian-gold', label: 'Hitam Emas VIP', bgMode: 'silk', bgColor1: '#18181b', bgColor2: '#27272a', bgColor3: '#09090b', bgAngle: 135, bgLightGlow: 36, bgLightColor: '#fef08a', bgShimmer: 55, bgVignette: 42, bgPattern: 'guilloche', textColor: '#fef9c3', accentColor: '#eab308', secondaryColor: '#fef08a' },
  { id: 'maroon-royal', label: 'Marun Elegan', bgMode: 'radial', bgColor1: '#fff1f2', bgColor2: '#ffe4e6', bgColor3: '#fef3c7', bgAngle: 135, bgLightGlow: 30, bgLightColor: '#ffffff', bgShimmer: 24, bgVignette: 14, bgPattern: 'paper-grain' }
]);

export const CERTIFICATE_CATEGORIES = Object.freeze([
  'Semua',
  'Pendidikan',
  'Peringkat',
  'Keagamaan',
  'Penghargaan',
  'Kompetisi',
  'Pelatihan',
  'Seminar',
  'Kustom'
]);

export const CERTIFICATE_COLOR_PRESETS = Object.freeze([
  { id: 'navy-gold', label: 'Navy Emas', accent: '#1e3a8a', secondary: '#d97706', text: '#0f172a' },
  { id: 'amber-gold', label: 'Emas Klasik', accent: '#9a3412', secondary: '#d97706', text: '#431407' },
  { id: 'emerald-gold', label: 'Zamrud Al-Hawari', accent: '#15803d', secondary: '#b45309', text: '#14532d' },
  { id: 'slate-dark', label: 'Hitam Elegan', accent: '#0f172a', secondary: '#eab308', text: '#0f172a' },
  { id: 'purple-tech', label: 'Ungu Modern', accent: '#5b21b6', secondary: '#a855f7', text: '#1e1b4b' },
  { id: 'teal-modern', label: 'Teal Segar', accent: '#0f766e', secondary: '#eab308', text: '#0f172a' }
]);

export const CERTIFICATE_TEMPLATES = Object.freeze([
  // ==================== A. PENDIDIKAN (6) ====================
  {
    id: 'classic-emerald',
    name: 'Resmi Al-Hawari',
    category: 'Pendidikan',
    badge: 'Resmi',
    description: 'Bingkai ganda klasik hijau zamrud & aksen emas formal identitas SMP & SMK IT Al-Hawari.',
    accentColor: '#15803d',
    secondaryColor: '#b45309',
    bgColor: '#fffdf7',
    textColor: '#1e293b',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Playfair Display", Georgia, serif',
    sampleTitle: 'SERTIFIKAT PENDIDIKAN',
    sampleRole: 'SISWA BERPRESTASI',
    bgMode: 'radial', bgColor1: '#fffdf7', bgColor2: '#f0fdf4', bgColor3: '#fef3c7', bgLightGlow: 30, bgPattern: 'auto', bgPatternOpacity: 10
  },
  {
    id: 'kelulusan-royal-gold',
    name: 'Kelulusan Royal Emas',
    category: 'Pendidikan',
    badge: 'Premium',
    description: 'Bingkai relief ganda 3D emas berukir dengan latar gading hangat untuk kelulusan & pelepasan siswa.',
    accentColor: '#92400e',
    secondaryColor: '#d97706',
    bgColor: '#fffdf7',
    textColor: '#431407',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'double-3d', frameFinish: 'gold-metallic', frameTexture: 'engraved', frameWidth: 24, frameInset: 38, frameGlow: 28, frameGlowColor: '#fef08a', frameSheen: 58, frameShadow: 58, frameColor3: '#fef9c3', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef9', bgColor2: '#fef3c7', bgColor3: '#fde68a', bgLightGlow: 36, bgShimmer: 22, bgVignette: 10, bgPattern: 'guilloche', bgPatternOpacity: 10,
    sampleTitle: 'SERTIFIKAT KELULUSAN',
    sampleRole: 'LULUS PREDIKAT SANGAT BAIK'
  },
  {
    id: 'wisuda-navy-platinum',
    name: 'Wisuda Navy Platinum',
    category: 'Pendidikan',
    badge: 'Premium',
    description: 'Bingkai bevel 3D biru safir beralur & sutra biru muda elegan untuk wisuda & purnawiyata.',
    accentColor: '#1e3a8a',
    secondaryColor: '#d97706',
    bgColor: '#f8fafc',
    textColor: '#0f172a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Playfair Display", Georgia, serif',
    titleEffect: 'royal-grad',
    frameStyle: 'bevel-3d', frameFinish: 'sapphire-metallic', frameTexture: 'fluted-3d', frameWidth: 24, frameInset: 36, frameGlow: 28, frameGlowColor: '#93c5fd', frameSheen: 58, frameShadow: 54, frameColor3: '#bfdbfe', frameOrnaments: true,
    bgMode: 'silk', bgColor1: '#ffffff', bgColor2: '#eff6ff', bgColor3: '#fefce8', bgAngle: 135, bgLightGlow: 32, bgShimmer: 24, bgVignette: 8, bgPattern: 'diagonal-lines', bgPatternOpacity: 9,
    sampleTitle: 'IJAZAH & SERTIFIKAT WISUDA',
    sampleRole: 'WISUDAWAN TERBAIK'
  },
  {
    id: 'pkl-industri-modern',
    name: 'Kompetensi PKL Industri',
    category: 'Pendidikan',
    badge: 'Premium',
    description: 'Pita samping biru safir eksekutif untuk sertifikat Prakerin/PKL, uji kompetensi & sertifikasi keahlian SMK.',
    accentColor: '#1e3a8a',
    secondaryColor: '#eab308',
    bgColor: '#ffffff',
    textColor: '#0f172a',
    titleFont: '"Montserrat", "Segoe UI", sans-serif',
    nameFont: '"Playfair Display", Georgia, serif',
    bodyFont: '"Poppins", "Segoe UI", sans-serif',
    rolePillStyle: true,
    frameStyle: 'ribbon-stripe', frameFinish: 'sapphire-metallic', frameTexture: 'brushed', frameWidth: 18, frameInset: 36, frameRadius: 6, frameGlow: 18, frameGlowColor: '#93c5fd', frameSheen: 42, frameShadow: 38, frameColor3: '#60a5fa', frameOrnaments: false,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#f0f9ff', bgColor3: '#ffffff', bgAngle: 145, bgLightGlow: 25, bgShimmer: 16, bgPattern: 'dots-luxury', bgPatternOpacity: 9,
    sampleTitle: 'SERTIFIKAT UJI KOMPETENSI',
    sampleRole: 'KOMPETEN · SANGAT BAIK'
  },
  {
    id: 'guru-teladan-ivory',
    name: 'Pendidik & Guru Teladan',
    category: 'Pendidikan',
    badge: 'Premium',
    description: 'Bingkai daun salam emas sampanye dengan jahitan benang emas untuk apresiasi guru & tenaga kependidikan.',
    accentColor: '#92400e',
    secondaryColor: '#d97706',
    bgColor: '#fffdf7',
    textColor: '#431407',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    frameStyle: 'laurel-arch', frameFinish: 'gold-champagne', frameTexture: 'stitch-gold', frameWidth: 20, frameInset: 40, frameGlow: 24, frameGlowColor: '#fef08a', frameSheen: 46, frameShadow: 42, frameColor3: '#fef9c3', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef8', bgColor2: '#fef9c3', bgColor3: '#ffedd5', bgLightGlow: 30, bgShimmer: 18, bgPattern: 'paper-grain', bgPatternOpacity: 11,
    sampleTitle: 'PIAGAM PENDIDIK TELADAN',
    sampleRole: 'DEDIKASI TERBAIK'
  },
  {
    id: 'akademik-mahogany-3d',
    name: 'Akademik Mahoni 3D',
    category: 'Pendidikan',
    badge: 'Premium',
    description: 'Bingkai kayu mahoni perunggu antik 3D tebal berkesan diploma universitas klasik berwibawa.',
    accentColor: '#5c2d16',
    secondaryColor: '#d97706',
    bgColor: '#fffdf7',
    textColor: '#3b1506',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Cormorant Garamond", Georgia, serif',
    bodyFont: '"Georgia", serif',
    titleEffect: 'emboss',
    frameStyle: 'bevel-3d', frameFinish: 'bronze-antique', frameTexture: 'wood-grain', frameWidth: 28, frameInset: 34, frameGlow: 20, frameGlowColor: '#fde68a', frameSheen: 38, frameShadow: 68, frameColor3: '#fcd34d', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffdf5', bgColor2: '#fef3c7', bgColor3: '#fed7aa', bgLightGlow: 28, bgVignette: 14, bgPattern: 'guilloche', bgPatternOpacity: 9,
    sampleTitle: 'DIPLOMA PRESTASI AKADEMIK',
    sampleRole: 'CUMLAUDE'
  },

  // ==================== B. PERINGKAT (6) ====================
  {
    id: 'peringkat-juara-emas',
    name: 'Peringkat I Emas 3D',
    category: 'Peringkat',
    badge: 'Unggulan',
    description: 'Desain eksklusif Juara/Peringkat 1 dengan bingkai bevel emas 24K 3D berkilau & efek foil metalik.',
    accentColor: '#92400e',
    secondaryColor: '#f59e0b',
    bgColor: '#fffdf7',
    textColor: '#431407',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'bevel-3d', frameFinish: 'gold-metallic', frameTexture: 'fluted-3d', frameWidth: 26, frameInset: 36, frameGlow: 38, frameGlowColor: '#fde68a', frameSheen: 68, frameShadow: 64, frameColor3: '#fef9c3', frameOrnaments: true,
    bgMode: 'silk', bgColor1: '#fef9c3', bgColor2: '#fffbeb', bgColor3: '#fde68a', bgAngle: 125, bgLightGlow: 42, bgShimmer: 42, bgVignette: 14, bgPattern: 'sunburst', bgPatternOpacity: 11,
    sampleTitle: 'PIAGAM PERINGKAT I',
    sampleRole: 'PERINGKAT 1 TERBAIK'
  },
  {
    id: 'peringkat-perak-platinum',
    name: 'Peringkat II Perak Kilap',
    category: 'Peringkat',
    badge: 'Premium',
    description: 'Bingkai ganda 3D krom perak cermin modern untuk peraih Peringkat 2 / Runner-Up terbaik.',
    accentColor: '#334155',
    secondaryColor: '#64748b',
    bgColor: '#f8fafc',
    textColor: '#0f172a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Montserrat", "Segoe UI", sans-serif',
    titleEffect: 'silver-foil',
    frameStyle: 'double-3d', frameFinish: 'chrome-mirror', frameTexture: 'brushed', frameWidth: 24, frameInset: 36, frameGlow: 32, frameGlowColor: '#e2e8f0', frameSheen: 74, frameShadow: 56, frameColor3: '#ffffff', frameOrnaments: true,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#f1f5f9', bgColor3: '#e2e8f0', bgAngle: 135, bgLightGlow: 36, bgShimmer: 32, bgVignette: 10, bgPattern: 'sunburst', bgPatternOpacity: 8,
    sampleTitle: 'PIAGAM PERINGKAT II',
    sampleRole: 'PERINGKAT 2 TERBAIK'
  },
  {
    id: 'peringkat-perunggu-klasik',
    name: 'Peringkat III Perunggu',
    category: 'Peringkat',
    badge: 'Premium',
    description: 'Bingkai oktagon tembaga hangat klasik berukir halus untuk peraih Peringkat 3 / Harapan.',
    accentColor: '#7c2d12',
    secondaryColor: '#c2410c',
    bgColor: '#fffbf7',
    textColor: '#431407',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    frameStyle: 'royal-bevel', frameFinish: 'royal-copper', frameTexture: 'engraved', frameWidth: 22, frameInset: 42, frameGlow: 26, frameGlowColor: '#fed7aa', frameSheen: 50, frameShadow: 48, frameColor3: '#ffedd5', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffdf7', bgColor2: '#ffedd5', bgColor3: '#fed7aa', bgLightGlow: 30, bgShimmer: 24, bgVignette: 12, bgPattern: 'guilloche', bgPatternOpacity: 10,
    sampleTitle: 'PIAGAM PERINGKAT III',
    sampleRole: 'PERINGKAT 3 TERBAIK'
  },
  {
    id: 'bintang-kelas-vip',
    name: 'Bintang Kelas VIP Gelap',
    category: 'Peringkat',
    badge: 'VIP',
    isDark: true,
    description: 'Edisi gelap obsidian mewah dengan serat berlian silang & kilau emas 24K untuk Juara Umum / Bintang Kelas.',
    accentColor: '#eab308',
    secondaryColor: '#fde047',
    bgColor: '#09090b',
    textColor: '#fef9c3',
    mutedColor: '#d4d4d8',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    nameEffect: 'glow',
    frameStyle: 'bevel-3d', frameFinish: 'obsidian-gold', frameTexture: 'diamond-mesh', frameWidth: 26, frameInset: 34, frameGlow: 48, frameGlowColor: '#fde047', frameSheen: 72, frameShadow: 64, frameColor3: '#fef08a', frameOrnaments: true,
    bgMode: 'silk', bgColor1: '#18181b', bgColor2: '#27272a', bgColor3: '#09090b', bgAngle: 135, bgLightGlow: 40, bgLightColor: '#fef08a', bgShimmer: 56, bgVignette: 42, bgPattern: 'sunburst', bgPatternOpacity: 11,
    sampleTitle: 'JUARA UMUM PARALEL',
    sampleRole: 'BINTANG PRESTASI 2026'
  },
  {
    id: 'ranking-paralel-royal',
    name: 'Ranking Paralel Sekolah',
    category: 'Peringkat',
    badge: 'Premium',
    description: 'Lencana sudut bertingkat kerajaan dengan pita guilloche emas untuk pemeringkatan semester & rapor.',
    accentColor: '#78350f',
    secondaryColor: '#d97706',
    bgColor: '#fffdf7',
    textColor: '#431407',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Playfair Display", Georgia, serif',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    rolePillStyle: true,
    frameStyle: 'royal-crest', frameFinish: 'gold-metallic', frameTexture: 'guilloche-band', frameWidth: 22, frameInset: 40, frameGlow: 30, frameGlowColor: '#fde68a', frameSheen: 54, frameShadow: 48, frameColor3: '#fef9c3', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef9', bgColor2: '#fef3c7', bgColor3: '#fde68a', bgLightGlow: 34, bgShimmer: 24, bgPattern: 'guilloche', bgPatternOpacity: 10,
    sampleTitle: 'PIAGAM PERINGKAT KELAS',
    sampleRole: 'PERINGKAT 1 SEMESTER GANJIL'
  },
  {
    id: 'best-student-rosegold',
    name: 'Siswa Terbaik Rose Gold',
    category: 'Peringkat',
    badge: 'Premium',
    description: 'Bingkai ganda 3D rose gold dengan taburan mutiara tepi lembut untuk Student of the Year & duta sekolah.',
    accentColor: '#9f1239',
    secondaryColor: '#e11d48',
    bgColor: '#fff1f2',
    textColor: '#4c0519',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Poppins", "Segoe UI", sans-serif',
    titleEffect: 'rose-gold',
    frameStyle: 'double-3d', frameFinish: 'rose-gold', frameTexture: 'dotted', frameWidth: 22, frameInset: 38, frameGlow: 32, frameGlowColor: '#fecdd3', frameSheen: 62, frameShadow: 50, frameColor3: '#ffe4e6', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#fff1f2', bgColor3: '#ffe4e6', bgLightGlow: 36, bgShimmer: 28, bgPattern: 'dots-luxury', bgPatternOpacity: 9,
    sampleTitle: 'STUDENT OF THE YEAR',
    sampleRole: 'SISWA TELADAN TERBAIK'
  },

  // ==================== C. KEAGAMAAN (6) ====================
  {
    id: 'tahfidz-islami',
    name: 'Syahadah & Tahfidz',
    category: 'Keagamaan',
    badge: 'Resmi',
    description: 'Bingkai geometris hijau tua & ornamen Islami untuk Tahfidz Al-Quran, PHBI & pesantren.',
    accentColor: '#065f46',
    secondaryColor: '#b45309',
    bgColor: '#f8faf8',
    textColor: '#14532d',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    sampleTitle: 'SYAHADAH TAHFIDZ AL-QURAN',
    sampleRole: 'MUMTAZ · JUZ 30',
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#f0fdf4', bgColor3: '#dcfce7', bgLightGlow: 28, bgPattern: 'islamic-geo', bgPatternOpacity: 10
  },
  {
    id: 'khatam-quran-emas',
    name: 'Khatam Al-Quran Emas',
    category: 'Keagamaan',
    badge: 'Unggulan',
    description: 'Ornamen bintang Islami emas 24K bertabur bintang mikro untuk Khataman, Wisuda Tahfidz & Haflah.',
    accentColor: '#064e3b',
    secondaryColor: '#d97706',
    bgColor: '#f0fdf4',
    textColor: '#064e3b',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'islamic-ornate', frameFinish: 'gold-metallic', frameTexture: 'star-studs', frameWidth: 22, frameInset: 40, frameGlow: 36, frameGlowColor: '#fef08a', frameSheen: 58, frameShadow: 48, frameColor3: '#fef9c3', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef8', bgColor2: '#dcfce7', bgColor3: '#fef3c7', bgLightGlow: 38, bgShimmer: 30, bgPattern: 'islamic-geo', bgPatternOpacity: 12,
    sampleTitle: 'SYAHADAH KHATAM AL-QURAN',
    sampleRole: 'HAFIDZ / HAFIDZAH'
  },
  {
    id: 'syahadah-madinah-teal',
    name: 'Syahadah Madinah Teal',
    category: 'Keagamaan',
    badge: 'Premium',
    description: 'Bingkai oktagon gradasi teal Madinah & emas dengan pita guilloche untuk BTQ, tartil & tilawah.',
    accentColor: '#0f766e',
    secondaryColor: '#eab308',
    bgColor: '#f0fdfa',
    textColor: '#134e4a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'emerald-grad',
    frameStyle: 'royal-bevel', frameFinish: 'gradient', frameTexture: 'guilloche-band', frameWidth: 20, frameInset: 42, frameGlow: 28, frameGlowColor: '#99f6e4', frameSheen: 46, frameShadow: 40, frameColor3: '#5eead4', frameOrnaments: true,
    bgMode: 'silk', bgColor1: '#f0fdfa', bgColor2: '#ccfbf1', bgColor3: '#fef9c3', bgAngle: 135, bgLightGlow: 32, bgShimmer: 22, bgPattern: 'islamic-geo', bgPatternOpacity: 11,
    sampleTitle: 'SYAHADAH KELULUSAN BTQ',
    sampleRole: 'PREDIKAT JAYYID JIDDAN'
  },
  {
    id: 'phbi-andalusia-tembaga',
    name: 'PHBI Andalusia Klasik',
    category: 'Keagamaan',
    badge: 'Premium',
    description: 'Bingkai Islami tembaga hangat klasik berukir halus untuk lomba adzan, MTQ, Maulid & Isra Miraj.',
    accentColor: '#7c2d12',
    secondaryColor: '#d97706',
    bgColor: '#fffbf2',
    textColor: '#431407',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Playfair Display", Georgia, serif',
    frameStyle: 'islamic-ornate', frameFinish: 'royal-copper', frameTexture: 'engraved', frameWidth: 22, frameInset: 40, frameGlow: 26, frameGlowColor: '#fed7aa', frameSheen: 48, frameShadow: 44, frameColor3: '#fde68a', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffdf7', bgColor2: '#fef3c7', bgColor3: '#fed7aa', bgLightGlow: 30, bgShimmer: 20, bgPattern: 'islamic-geo', bgPatternOpacity: 11,
    sampleTitle: 'PIAGAM KEGIATAN PHBI',
    sampleRole: 'JUARA I MUSABAQAH'
  },
  {
    id: 'sanlat-ramadhan-malam',
    name: 'Pesantren Kilat VIP',
    category: 'Keagamaan',
    badge: 'VIP',
    isDark: true,
    description: 'Nuansa malam Ramadhan hijau zamrud gelap dengan aura bintang emas untuk Sanlat, Mabit & Itikaf.',
    accentColor: '#10b981',
    secondaryColor: '#fde047',
    bgColor: '#022c22',
    textColor: '#fef9c3',
    mutedColor: '#a7f3d0',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    nameEffect: 'glow',
    frameStyle: 'islamic-ornate', frameFinish: 'emerald-metallic', frameTexture: 'star-studs', frameWidth: 22, frameInset: 40, frameGlow: 48, frameGlowColor: '#fde047', frameSheen: 62, frameShadow: 58, frameColor3: '#a7f3d0', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#065f46', bgColor2: '#064e3b', bgColor3: '#022c22', bgLightGlow: 38, bgLightColor: '#fde68a', bgShimmer: 48, bgVignette: 38, bgPattern: 'islamic-geo', bgPatternOpacity: 13,
    sampleTitle: 'SERTIFIKAT PESANTREN KILAT',
    sampleRole: 'PESERTA TELADAN RAMADHAN'
  },
  {
    id: 'akhlak-mulia-mutiara',
    name: 'Akhlak Mulia Mutiara',
    category: 'Keagamaan',
    badge: 'Premium',
    description: 'Bingkai 3D bevel zamrud beranyaman klasik di atas latar putih mutiara untuk apresiasi adab & akhlak.',
    accentColor: '#14532d',
    secondaryColor: '#eab308',
    bgColor: '#fffdf7',
    textColor: '#14532d',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    frameStyle: 'bevel-3d', frameFinish: 'emerald-metallic', frameTexture: 'weave', frameWidth: 24, frameInset: 36, frameGlow: 24, frameGlowColor: '#bbf7d0', frameSheen: 48, frameShadow: 54, frameColor3: '#86efac', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#f0fdf4', bgColor3: '#fef9c3', bgLightGlow: 32, bgShimmer: 22, bgPattern: 'paper-grain', bgPatternOpacity: 10,
    sampleTitle: 'PIAGAM AKHLAK MULIA',
    sampleRole: 'TELADAN IBADAH & ADAB'
  },

  // ==================== D. PENGHARGAAN (5) ====================
  {
    id: 'piagam-emas-klasik',
    name: 'Piagam Emas Klasik',
    category: 'Penghargaan',
    badge: 'Unggulan',
    description: 'Bingkai sudut pita emas/oranye, ornamen daun & roset guilloche mewah untuk piagam resmi.',
    accentColor: '#9a3412',
    secondaryColor: '#d97706',
    bgColor: '#fffdf7',
    textColor: '#431407',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    sampleTitle: 'PIAGAM PENGHARGAAN',
    sampleRole: 'JUARA I'
  },
  {
    id: 'apresiasi-baroque-gold',
    name: 'Baroque Imperial Emas',
    category: 'Penghargaan',
    badge: 'Premium',
    description: 'Ukiran sudut Baroque kerajaan berlapis emas logam & serat anyaman untuk penghargaan kehormatan.',
    accentColor: '#78350f',
    secondaryColor: '#f59e0b',
    bgColor: '#fffdf5',
    textColor: '#431407',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'baroque-gold', frameFinish: 'gold-metallic', frameTexture: 'weave', frameWidth: 22, frameInset: 42, frameGlow: 34, frameGlowColor: '#fef08a', frameSheen: 54, frameShadow: 48, frameColor3: '#fef9c3', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef9', bgColor2: '#fef3c7', bgColor3: '#fde68a', bgLightGlow: 38, bgShimmer: 32, bgPattern: 'sunburst', bgPatternOpacity: 10,
    sampleTitle: 'PENGHARGAAN KEHORMATAN',
    sampleRole: 'KONTRIBUSI LUAR BIASA'
  },
  {
    id: 'penghargaan-ruby-kehormatan',
    name: 'Rubi Kehormatan',
    category: 'Penghargaan',
    badge: 'Premium',
    description: 'Bingkai ganda merah rubi metalik beraksen manik emas untuk dedikasi & pengabdian istimewa.',
    accentColor: '#881337',
    secondaryColor: '#d97706',
    bgColor: '#fff5f5',
    textColor: '#4c0519',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Playfair Display", Georgia, serif',
    frameStyle: 'classic-double', frameFinish: 'ruby-metallic', frameTexture: 'dotted', frameWidth: 22, frameInset: 38, frameGlow: 28, frameGlowColor: '#fecaca', frameSheen: 50, frameShadow: 48, frameColor3: '#fda4af', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#fff1f2', bgColor3: '#fef3c7', bgLightGlow: 30, bgShimmer: 24, bgPattern: 'paper-grain', bgPatternOpacity: 10,
    sampleTitle: 'PIAGAM DEDIKASI',
    sampleRole: 'PENGABDIAN TERBAIK'
  },
  {
    id: 'lifetime-obsidian-gold',
    name: 'Obsidian Emas VIP',
    category: 'Penghargaan',
    badge: 'VIP',
    isDark: true,
    description: 'Desain hitam obsidian & emas 3D bertabur bintang mikro untuk penghargaan prestisius tingkat yayasan.',
    accentColor: '#eab308',
    secondaryColor: '#fef08a',
    bgColor: '#09090b',
    textColor: '#fef9c3',
    mutedColor: '#d4d4d8',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    nameEffect: 'glow',
    frameStyle: 'bevel-3d', frameFinish: 'obsidian-gold', frameTexture: 'star-studs', frameWidth: 26, frameInset: 34, frameGlow: 44, frameGlowColor: '#fde047', frameSheen: 70, frameShadow: 64, frameColor3: '#fef08a', frameOrnaments: true,
    bgMode: 'silk', bgColor1: '#18181b', bgColor2: '#27272a', bgColor3: '#09090b', bgAngle: 135, bgLightGlow: 34, bgLightColor: '#fef08a', bgShimmer: 52, bgVignette: 42, bgPattern: 'guilloche', bgPatternOpacity: 11,
    sampleTitle: 'AWARD OF EXCELLENCE',
    sampleRole: 'TOKOH INSPIRATIF 2026'
  },
  {
    id: 'dedikasi-mutiara-renda',
    name: 'Dedikasi Mutiara Renda',
    category: 'Penghargaan',
    badge: 'Premium',
    description: 'Bingkai mutiara berkilau berenda gelombang halus yang anggun untuk panitia, relawan & orang tua.',
    accentColor: '#92400e',
    secondaryColor: '#d97706',
    bgColor: '#fffef9',
    textColor: '#334155',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Dancing Script", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    frameStyle: 'classic-double', frameFinish: 'pearl-iridescent', frameTexture: 'scallop-lace', frameWidth: 18, frameInset: 40, frameRadius: 8, frameGlow: 24, frameGlowColor: '#fef9c3', frameSheen: 44, frameShadow: 34, frameColor3: '#ffffff', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#f8fafc', bgColor3: '#fef3c7', bgLightGlow: 30, bgShimmer: 20, bgPattern: 'dots-luxury', bgPatternOpacity: 8,
    sampleTitle: 'SERTIFIKAT APRESIASI',
    sampleRole: 'TERIMA KASIH & DEDIKASI'
  },

  // ==================== E. KOMPETISI (5) ====================
  {
    id: 'prestasi-gold',
    name: 'Modern Elegan Navy',
    category: 'Kompetisi',
    badge: 'Unggulan',
    description: 'Bingkai navy pekat & garis emas ganda elegan untuk kejuaraan, olimpiade & apresiasi.',
    accentColor: '#0f172a',
    secondaryColor: '#d97706',
    bgColor: '#fffef9',
    textColor: '#0f172a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Playfair Display", Georgia, serif',
    sampleTitle: 'PIAGAM KEJUARAAN',
    sampleRole: 'JUARA I'
  },
  {
    id: 'crimson-nusantara',
    name: 'Merah Marun Kehormatan',
    category: 'Kompetisi',
    badge: 'Klasik',
    description: 'Bingkai merah marun & emas elegan untuk HUT RI, Paskibra, Pramuka & lomba antar sekolah.',
    accentColor: '#991b1b',
    secondaryColor: '#d97706',
    bgColor: '#fffcfb',
    textColor: '#450a0a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Playfair Display", Georgia, serif',
    sampleTitle: 'PIAGAM LOMBA NASIONAL',
    sampleRole: 'JUARA UMUM'
  },
  {
    id: 'olimpiade-sains-aura',
    name: 'Olimpiade Sains Aura',
    category: 'Kompetisi',
    badge: 'VIP',
    isDark: true,
    description: 'Garis bercahaya safir elektrik futuristik di atas navy malam untuk OSN, robotik, IT & esports.',
    accentColor: '#3b82f6',
    secondaryColor: '#93c5fd',
    bgColor: '#0f172a',
    textColor: '#f8fafc',
    mutedColor: '#cbd5e1',
    titleFont: '"Montserrat", "Segoe UI", sans-serif',
    nameFont: '"Poppins", "Segoe UI", sans-serif',
    bodyFont: '"Montserrat", "Segoe UI", sans-serif',
    titleEffect: 'glow',
    rolePillStyle: true,
    frameStyle: 'neon-frame', frameFinish: 'sapphire-metallic', frameTexture: 'brushed', frameWidth: 16, frameInset: 40, frameRadius: 14, frameGlow: 74, frameGlowColor: '#60a5fa', frameSheen: 64, frameShadow: 38, frameColor3: '#ffffff', frameOrnaments: false,
    bgMode: 'radial', bgColor1: '#1e3a8a', bgColor2: '#0f172a', bgColor3: '#020617', bgLightGlow: 42, bgLightColor: '#60a5fa', bgShimmer: 44, bgVignette: 34, bgPattern: 'sunburst', bgPatternOpacity: 10,
    sampleTitle: 'OLIMPIADE SAINS & IT',
    sampleRole: 'MEDALI EMAS'
  },
  {
    id: 'lomba-artdeco-hitam',
    name: 'Juara Art Deco VIP',
    category: 'Kompetisi',
    badge: 'VIP',
    isDark: true,
    description: 'Bingkai Art Deco hitam arang berukir emas glamor untuk grand final, festival seni & kompetisi kreatif.',
    accentColor: '#f59e0b',
    secondaryColor: '#fde047',
    bgColor: '#18181b',
    textColor: '#fef9c3',
    mutedColor: '#d4d4d8',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Montserrat", "Segoe UI", sans-serif',
    titleEffect: 'gold-foil',
    frameStyle: 'art-deco', frameFinish: 'obsidian-gold', frameTexture: 'engraved', frameWidth: 22, frameInset: 38, frameGlow: 42, frameGlowColor: '#fde68a', frameSheen: 64, frameShadow: 52, frameColor3: '#fef08a', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#27272a', bgColor2: '#18181b', bgColor3: '#09090b', bgLightGlow: 36, bgLightColor: '#fde68a', bgShimmer: 46, bgVignette: 38, bgPattern: 'diagonal-lines', bgPatternOpacity: 9,
    sampleTitle: 'GRAND FINAL CHAMPION',
    sampleRole: 'JUARA FAVORIT'
  },
  {
    id: 'kejuaraan-berlian-3d',
    name: 'Kejuaraan Berlian 3D',
    category: 'Kompetisi',
    badge: 'Premium',
    description: 'Sudut berlian & medali 3D emas 24K berpola berlian silang untuk turnamen olahraga & kejuruan.',
    accentColor: '#78350f',
    secondaryColor: '#f59e0b',
    bgColor: '#fffdf7',
    textColor: '#431407',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'diamond-corner', frameFinish: 'gold-metallic', frameTexture: 'diamond-mesh', frameWidth: 22, frameInset: 40, frameGlow: 36, frameGlowColor: '#fef08a', frameSheen: 64, frameShadow: 55, frameColor3: '#fef9c3', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef8', bgColor2: '#fef3c7', bgColor3: '#fde68a', bgLightGlow: 36, bgShimmer: 32, bgPattern: 'guilloche', bgPatternOpacity: 10,
    sampleTitle: 'PIAGAM KEJUARAAN',
    sampleRole: 'JUARA I PUTRA / PUTRI'
  },

  // ==================== F. PELATIHAN (4) ====================
  {
    id: 'modern-royal',
    name: 'Profesional Biru',
    category: 'Pelatihan',
    badge: 'Populer',
    description: 'Desain minimalis korporat dengan pita biru royal & aksen emas untuk diklat & workshop.',
    accentColor: '#1d4ed8',
    secondaryColor: '#ca8a04',
    bgColor: '#ffffff',
    textColor: '#0f172a',
    titleFont: '"Montserrat", "Segoe UI", sans-serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Poppins", "Segoe UI", sans-serif',
    sampleTitle: 'SERTIFIKAT PELATIHAN',
    sampleRole: 'PESERTA AKTIF'
  },
  {
    id: 'workshop-eksekutif-navy',
    name: 'Workshop Eksekutif Navy',
    category: 'Pelatihan',
    badge: 'Premium',
    description: 'Pita gelombang diagonal navy & emas eksekutif untuk pelatihan leadership, MGMP & bimtek.',
    accentColor: '#0f172a',
    secondaryColor: '#d97706',
    bgColor: '#ffffff',
    textColor: '#0f172a',
    titleFont: '"Montserrat", "Segoe UI", sans-serif',
    nameFont: '"Playfair Display", Georgia, serif',
    bodyFont: '"Poppins", "Segoe UI", sans-serif',
    rolePillStyle: true,
    frameStyle: 'luxury-ribbon', frameFinish: 'sapphire-metallic', frameTexture: 'brushed', frameWidth: 18, frameInset: 38, frameRadius: 6, frameGlow: 24, frameGlowColor: '#93c5fd', frameSheen: 48, frameShadow: 42, frameColor3: '#1e40af', frameOrnaments: true,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#f0f9ff', bgColor3: '#fefce8', bgAngle: 135, bgLightGlow: 28, bgShimmer: 18, bgPattern: 'diagonal-lines', bgPatternOpacity: 8,
    sampleTitle: 'SERTIFIKAT WORKSHOP',
    sampleRole: 'LULUS · 32 JP'
  },
  {
    id: 'bootcamp-karya-chrome',
    name: 'Bootcamp Teknologi VIP',
    category: 'Pelatihan',
    badge: 'VIP',
    isDark: true,
    description: 'Estetika dark slate & berlian krom cermin untuk bootcamp coding, AI, desain & digital marketing.',
    accentColor: '#94a3b8',
    secondaryColor: '#e2e8f0',
    bgColor: '#0f172a',
    textColor: '#f8fafc',
    mutedColor: '#cbd5e1',
    titleFont: '"Poppins", "Segoe UI", sans-serif',
    nameFont: '"Montserrat", "Segoe UI", sans-serif',
    bodyFont: '"Inter", "Segoe UI", sans-serif',
    titleEffect: 'silver-foil',
    rolePillStyle: true,
    frameStyle: 'diamond-corner', frameFinish: 'chrome-mirror', frameTexture: 'star-studs', frameWidth: 22, frameInset: 38, frameGlow: 44, frameGlowColor: '#e2e8f0', frameSheen: 76, frameShadow: 56, frameColor3: '#ffffff', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#1e293b', bgColor2: '#0f172a', bgColor3: '#020617', bgLightGlow: 38, bgLightColor: '#cbd5e1', bgShimmer: 42, bgVignette: 34, bgPattern: 'dots-luxury', bgPatternOpacity: 10,
    sampleTitle: 'CERTIFICATE OF COMPLETION',
    sampleRole: 'GRADUATE DEVELOPER'
  },
  {
    id: 'diklat-minimalis-perak',
    name: 'Diklat Minimalis Perak',
    category: 'Pelatihan',
    badge: 'Premium',
    description: 'Bingkai minimalis membulat perak modern bersih bergaya korporat internasional.',
    accentColor: '#334155',
    secondaryColor: '#2563eb',
    bgColor: '#ffffff',
    textColor: '#0f172a',
    titleFont: '"Inter", "Segoe UI", sans-serif',
    nameFont: '"Playfair Display", Georgia, serif',
    bodyFont: '"Inter", "Segoe UI", sans-serif',
    rolePillStyle: true,
    frameStyle: 'modern-minimal', frameFinish: 'silver-metallic', frameTexture: 'brushed', frameWidth: 14, frameInset: 42, frameRadius: 18, frameGlow: 22, frameGlowColor: '#cbd5e1', frameSheen: 56, frameShadow: 30, frameColor3: '#f8fafc', frameOrnaments: false,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#f8fafc', bgColor3: '#eff6ff', bgAngle: 150, bgLightGlow: 24, bgPattern: 'dots-luxury', bgPatternOpacity: 7,
    sampleTitle: 'SERTIFIKAT DIKLAT',
    sampleRole: 'PESERTA TERSERTIFIKASI'
  },

  // ==================== G. SEMINAR (4) ====================
  {
    id: 'modern-teal-ribbon',
    name: 'Seminar Modern Teal',
    category: 'Seminar',
    badge: 'Populer',
    description: 'Sudut geometris teal & emas modern untuk seminar nasional, webinar & pelatihan guru.',
    accentColor: '#0f766e',
    secondaryColor: '#eab308',
    bgColor: '#ffffff',
    textColor: '#0f172a',
    titleFont: '"Poppins", "Segoe UI", sans-serif',
    nameFont: '"Dancing Script", cursive',
    bodyFont: '"Montserrat", "Segoe UI", sans-serif',
    sampleTitle: 'SERTIFIKAT SEMINAR',
    sampleRole: 'PESERTA SEMINAR'
  },
  {
    id: 'webinar-gelombang-biru',
    name: 'Webinar Gelombang Biru',
    category: 'Seminar',
    badge: 'Premium',
    description: 'Gelombang pita biru safir modern berlatar langit cerah untuk webinar nasional & kuliah umum.',
    accentColor: '#1d4ed8',
    secondaryColor: '#eab308',
    bgColor: '#f0f9ff',
    textColor: '#0f172a',
    titleFont: '"Poppins", "Segoe UI", sans-serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Montserrat", "Segoe UI", sans-serif',
    rolePillStyle: true,
    frameStyle: 'wave-modern', frameFinish: 'sapphire-metallic', frameTexture: 'none', frameWidth: 16, frameInset: 38, frameRadius: 10, frameGlow: 24, frameGlowColor: '#bfdbfe', frameSheen: 42, frameShadow: 34, frameColor3: '#60a5fa', frameOrnaments: false,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#e0f2fe', bgColor3: '#f0f9ff', bgAngle: 145, bgLightGlow: 32, bgShimmer: 20, bgPattern: 'dots-luxury', bgPatternOpacity: 8,
    sampleTitle: 'SERTIFIKAT WEBINAR',
    sampleRole: 'PESERTA NASIONAL'
  },
  {
    id: 'talkshow-rosegold-chic',
    name: 'Talkshow Rose Gold',
    category: 'Seminar',
    badge: 'Premium',
    description: 'Bingkai minimalis membulat rose gold anggun untuk talkshow, parenting, literasi & acara kreatif.',
    accentColor: '#9f1239',
    secondaryColor: '#fb7185',
    bgColor: '#fff1f2',
    textColor: '#4c0519',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Dancing Script", cursive',
    bodyFont: '"Poppins", "Segoe UI", sans-serif',
    titleEffect: 'rose-gold',
    frameStyle: 'modern-minimal', frameFinish: 'rose-gold', frameTexture: 'dotted', frameWidth: 14, frameInset: 42, frameRadius: 16, frameGlow: 30, frameGlowColor: '#fecdd3', frameSheen: 52, frameShadow: 30, frameColor3: '#ffe4e6', frameOrnaments: false,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#fff1f2', bgColor3: '#ffe4e6', bgLightGlow: 34, bgShimmer: 24, bgPattern: 'diagonal-lines', bgPatternOpacity: 7,
    sampleTitle: 'SERTIFIKAT TALKSHOW',
    sampleRole: 'NARASUMBER / PESERTA'
  },
  {
    id: 'simposium-emas-aura',
    name: 'Simposium Emas Malam',
    category: 'Seminar',
    badge: 'VIP',
    isDark: true,
    description: 'Aura emas bercahaya elegan di atas midnight navy untuk simposium, konferensi & gala dinner.',
    accentColor: '#d97706',
    secondaryColor: '#fef08a',
    bgColor: '#0f172a',
    textColor: '#fef9c3',
    mutedColor: '#cbd5e1',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    nameEffect: 'glow',
    frameStyle: 'neon-frame', frameFinish: 'gold-metallic', frameTexture: 'star-studs', frameWidth: 16, frameInset: 40, frameRadius: 14, frameGlow: 72, frameGlowColor: '#fde047', frameSheen: 68, frameShadow: 38, frameColor3: '#ffffff', frameOrnaments: false,
    bgMode: 'radial', bgColor1: '#1e3a8a', bgColor2: '#0f172a', bgColor3: '#020617', bgLightGlow: 40, bgLightColor: '#fde68a', bgShimmer: 48, bgVignette: 35, bgPattern: 'sunburst', bgPatternOpacity: 11,
    sampleTitle: 'SIMPOSIUM NASIONAL',
    sampleRole: 'PEMBICARA KEHORMATAN'
  },

  // ==================== H. KUSTOM (1) ====================
  {
    id: 'custom-bg',
    name: 'Background Sendiri',
    category: 'Kustom',
    badge: 'Kustom',
    description: 'Upload desain Canva / PNG / JPG sendiri lalu atur posisi teks, font & QR SAH secara bebas.',
    accentColor: '#1e293b',
    secondaryColor: '#2563eb',
    bgColor: '#ffffff',
    textColor: '#0f172a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Playfair Display", Georgia, serif'
  }
]);

export function getCertificateTemplateById(id) {
  return CERTIFICATE_TEMPLATES.find(t => t.id === id) || CERTIFICATE_TEMPLATES[0];
}

export function buildConfigFromTemplate(baseConfig = {}, tpl = CERTIFICATE_TEMPLATES[0], { applySampleCopy = false } = {}) {
  const resolved = typeof tpl === 'string' ? getCertificateTemplateById(tpl) : (tpl || CERTIFICATE_TEMPLATES[0]);
  const next = {
    ...baseConfig,
    templateId: resolved.id,
    isDark: Boolean(resolved.isDark),
    mutedColor: resolved.mutedColor || (resolved.isDark ? '#cbd5e1' : '#57534e'),
    accentColor: resolved.accentColor,
    secondaryColor: resolved.secondaryColor,
    textColor: resolved.textColor,
    rolePillStyle: Boolean(resolved.rolePillStyle),
    bgMode: resolved.bgMode || 'solid',
    bgColor1: resolved.bgColor1 || resolved.bgColor || '#fffdf7',
    bgColor2: resolved.bgColor2 || '#fef3c7',
    bgColor3: resolved.bgColor3 || '#ffffff',
    bgAngle: Number.isFinite(Number(resolved.bgAngle)) ? Number(resolved.bgAngle) : 135,
    bgLightGlow: Number(resolved.bgLightGlow) || 0,
    bgLightColor: resolved.bgLightColor || '#fffbeb',
    bgShimmer: Number(resolved.bgShimmer) || 0,
    bgVignette: Number(resolved.bgVignette) || 0,
    bgPattern: resolved.bgPattern || 'auto',
    bgPatternOpacity: Number.isFinite(Number(resolved.bgPatternOpacity)) ? Number(resolved.bgPatternOpacity) : 10,
    bgBrightness: 100,
    bgContrast: 100,
    frameColor3: resolved.frameColor3 || '#fef08a',
    frameStyle: resolved.frameStyle || 'auto',
    frameFinish: resolved.frameFinish || 'solid',
    frameTexture: resolved.frameTexture || 'none',
    frameWidth: Number(resolved.frameWidth) || 16,
    frameInset: Number(resolved.frameInset) || 38,
    frameRadius: Number(resolved.frameRadius) || 0,
    frameGlow: Number(resolved.frameGlow) || 0,
    frameGlowColor: resolved.frameGlowColor || '#fde68a',
    frameSheen: Number(resolved.frameSheen) || 0,
    frameShadow: Number(resolved.frameShadow) || 0,
    frameOrnaments: resolved.frameOrnaments !== false,
    fontFamily: resolved.titleFont,
    elements: createDefaultCertificateElements(resolved)
  };
  if (applySampleCopy) {
    if (resolved.sampleTitle) next.title = resolved.sampleTitle;
    if (resolved.sampleRole) next.roleBadge = resolved.sampleRole;
  }
  return next;
}

export function createDefaultCertificateElements(tpl = CERTIFICATE_TEMPLATES[0]) {
  const isDark = Boolean(tpl?.isDark);
  const mainText = tpl?.textColor || (isDark ? '#fef9c3' : '#431407');
  const mutedText = tpl?.mutedColor || (isDark ? '#cbd5e1' : '#57534e');
  const nomorColor = isDark ? '#cbd5e1' : '#64748b';
  const nameColor = isDark ? (tpl?.secondaryColor || '#fde047') : (tpl?.accentColor || '#9a3412');
  return {
    logoLeft: { id: 'logoLeft', label: 'Logo Kiri (Sekolah)', xPct: 20, yPct: 19, sizePx: 104, visible: true },
    logoRight: { id: 'logoRight', label: 'Logo Kanan (Sekolah/Yayasan)', xPct: 80, yPct: 19, sizePx: 104, visible: true },
    headerOrg: {
      id: 'headerOrg',
      label: 'Header Instansi & Alamat',
      xPct: 50,
      yPct: 16.5,
      fontSize: 27,
      fontFamily: tpl.titleFont || '"Cinzel", Georgia, serif',
      color: mainText,
      bold: true,
      italic: false,
      align: 'center',
      visible: true
    },
    title: {
      id: 'title',
      label: 'Judul Sertifikat',
      xPct: 50,
      yPct: 33.5,
      fontSize: 56,
      fontFamily: tpl.titleFont || '"Cinzel", Georgia, serif',
      color: mainText,
      textEffect: tpl?.titleEffect || 'none',
      bold: true,
      italic: false,
      align: 'center',
      visible: true
    },
    nomor: {
      id: 'nomor',
      label: 'Nomor Sertifikat',
      xPct: 50,
      yPct: 38.8,
      fontSize: 19,
      fontFamily: '"Montserrat", "Segoe UI", sans-serif',
      color: nomorColor,
      bold: true,
      italic: false,
      align: 'center',
      visible: true
    },
    subtitle: {
      id: 'subtitle',
      label: 'Subjudul (Diberikan kepada)',
      xPct: 50,
      yPct: 43.8,
      fontSize: 26,
      fontFamily: tpl.bodyFont || '"Cormorant Garamond", Georgia, serif',
      color: mutedText,
      bold: false,
      italic: true,
      align: 'center',
      visible: true
    },
    recipientName: {
      id: 'recipientName',
      label: 'Nama Penerima',
      xPct: 50,
      yPct: 53.5,
      fontSize: 78,
      fontFamily: tpl.nameFont || '"Great Vibes", cursive',
      color: nameColor,
      textEffect: tpl?.nameEffect || 'none',
      bold: false,
      italic: false,
      align: 'center',
      visible: true
    },
    preRole: {
      id: 'preRole',
      label: 'Kalimat Penghubung',
      xPct: 50,
      yPct: 60.5,
      fontSize: 24,
      fontFamily: tpl.bodyFont || '"Cormorant Garamond", Georgia, serif',
      color: mutedText,
      bold: false,
      italic: true,
      align: 'center',
      visible: true
    },
    roleBadge: {
      id: 'roleBadge',
      label: 'Predikat / Juara / Peran',
      xPct: 50,
      yPct: 66.2,
      fontSize: 42,
      fontFamily: tpl.titleFont || '"Cinzel", Georgia, serif',
      color: mainText,
      bold: true,
      italic: false,
      align: 'center',
      visible: true
    },
    bodyText: {
      id: 'bodyText',
      label: 'Keterangan / Isi Kegiatan',
      xPct: 50,
      yPct: 72.5,
      fontSize: 23,
      fontFamily: tpl.bodyFont || '"Cormorant Garamond", Georgia, serif',
      color: mainText,
      bold: false,
      italic: false,
      align: 'center',
      visible: true
    },
    signatureBlock: {
      id: 'signatureBlock',
      label: 'Blok Tanda Tangan',
      xPct: 62,
      yPct: 78.5,
      fontSize: 21,
      fontFamily: '"Cormorant Garamond", Georgia, serif',
      color: mainText,
      bold: true,
      italic: false,
      align: 'center',
      visible: true
    },
    qrBlock: {
      id: 'qrBlock',
      label: 'Cap Legal QR Asli',
      xPct: 89.5,
      yPct: 84.5,
      sizePx: 108,
      visible: true
    }
  };
}

export function createCertificateShapeElement(kind = 'line', overrides = {}) {
  const isLine = kind === 'line';
  return {
    id: `shape_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
    kind: isLine ? 'line' : 'rect',
    label: isLine ? 'Garis Pemisah' : 'Kotak / Pita',
    xPct: 50,
    yPct: 50,
    wPx: isLine ? 420 : 320,
    hPx: isLine ? 4 : 64,
    color: '#d97706',
    fillColor: '#fef3c7',
    borderRadius: isLine ? 0 : 12,
    opacity: 1,
    visible: true,
    ...overrides
  };
}

export function createCertificateImageElement(src = '', overrides = {}) {
  return {
    id: `img_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
    label: 'Gambar / Aset',
    src,
    xPct: 50,
    yPct: 50,
    sizePx: 140,
    opacity: 1,
    rotationDeg: 0,
    flipX: false,
    visible: true,
    ...overrides
  };
}

export function createDefaultCertificateConfig(schoolProfile = DEFAULT_SCHOOL_PROFILE, sequenceNumber = 1) {
  const unitId = schoolProfile?.unitId === 'smp' ? 'smp' : 'smk';
  const resolved = resolveSchoolProfileForUnit(schoolProfile, unitId);
  const now = new Date();
  const dateLabel = now.toLocaleDateString('id-ID', {
    day: 'numeric',
    month: 'long',
    year: 'numeric'
  });
  const tpl = CERTIFICATE_TEMPLATES[0];
  const nomorSample = formatCertificateNomor({
    sequenceNumber,
    schoolProfile: resolved,
    date: now
  });

  return {
    templateId: tpl.id,
    unitId,
    paperSize: 'a4',
    orientation: 'landscape',
    customBgDataUrl: '',
    customLogoLeftUrl: '',
    customLogoRightUrl: '',
    accentColor: tpl.accentColor,
    secondaryColor: tpl.secondaryColor,
    frameColor3: '#fef08a',
    textColor: tpl.textColor,
    bgMode: 'solid',
    bgColor1: tpl.bgColor || '#fffdf7',
    bgColor2: '#fef3c7',
    bgColor3: '#ffffff',
    bgAngle: 135,
    bgLightGlow: 0,
    bgLightColor: '#fffbeb',
    bgShimmer: 0,
    bgVignette: 0,
    bgPattern: 'auto',
    bgPatternOpacity: 10,
    bgBrightness: 100,
    bgContrast: 100,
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
    fontFamily: tpl.titleFont,
    title: 'PIAGAM PENGHARGAAN',
    subtitle: 'Diberikan dengan hormat kepada:',
    recipientName: 'Ahmad Fauzi Ramadhan',
    preRoleText: 'Atas prestasinya sebagai',
    roleBadge: 'JUARA I',
    rolePillStyle: false,
    eventName: 'Gebyar Prestasi Siswa Tahun Pelajaran 2026/2027',
    bodyText: 'Kelas XI TKJ 1  •  Semester Ganjil Tahun Pelajaran 2026/2027\nDiselenggarakan di lingkungan SMP & SMK IT Al-Hawari',
    nomorSertifikat: nomorSample,
    autoNumberPrefix: '421.4',
    autoNumberCode: 'SERT',
    eventDatePlace: `${resolved.city || 'Garut'}, ${dateLabel}`,
    signerRole: 'kepala_sekolah',
    signerTitle: resolved.principalTitle || 'Kepala Sekolah',
    signerName: resolved.principalName || 'Dian Nurhamdani, S.Pd.',
    signerNip: resolved.principalNip || '-',
    showSchoolLogo: true,
    showSignatureImage: true,
    showQr: false,
    qrPosition: 'bottom-right',
    qrSizePx: 108,
    elements: createDefaultCertificateElements(tpl),
    customTexts: [],
    customShapes: [],
    customImages: [],
    customPaths: [],
    layerOrder: []
  };
}

export function formatCertificateNomor({
  sequenceNumber = 1,
  schoolProfile = DEFAULT_SCHOOL_PROFILE,
  prefix = '421.4',
  typeCode = 'SERT',
  date = new Date()
} = {}) {
  const cleanSeq = Math.max(1, Number(sequenceNumber) || 1);
  const schoolCode = String(schoolProfile?.schoolCode || (schoolProfile?.unitId === 'smp' ? 'SMPITA' : 'SMKITA')).trim();
  const roman = toRomanMonth(date.getMonth() + 1);
  const year = date.getFullYear();
  try {
    return buildOrderedNomorSurat({
      sequenceNumber: cleanSeq,
      typeCode: typeCode || 'SERT',
      schoolCode,
      klasifikasi: prefix || '421.4',
      date
    });
  } catch {
    return `${prefix}/${String(cleanSeq).padStart(3, '0')}/${typeCode}.${schoolCode}/${roman}/${year}`;
  }
}

export function guessCertificateColumnMapping(headers = []) {
  const cols = (Array.isArray(headers) ? headers : []).map(h => String(h || '').trim()).filter(Boolean);
  const findCol = (patterns) => {
    for (const pat of patterns) {
      const hit = cols.find(c => pat.test(c.toLowerCase()));
      if (hit) return hit;
    }
    return '';
  };

  return {
    nameCol: findCol([/^nama(\s+lengkap|\s+peserta|\s+siswa)?$/, /nama/, /peserta/, /penerima/, /student/, /name/]) || cols[0] || '',
    roleCol: findCol([/predikat/, /juara/, /peran/, /sebagai/, /kategori/, /tingkat/, /status/, /role/, /prestasi/]),
    extraCol: findCol([/kelas/, /unit/, /instansi/, /sekolah/, /asal/, /rombel/, /keterangan/, /catatan/]),
    nomorCol: findCol([/nomor/, /no[_\s]?sertifikat/, /kode/])
  };
}

/**
 * Mengubah daftar baris Excel/CSV menjadi daftar item sertifikat siap render & validasi QR.
 */
export function buildCertificateBatchItems(config = {}, rows = [], mapping = {}, options = {}) {
  const safeRows = Array.isArray(rows) ? rows : [];
  const baseSeq = Math.max(1, Number(options.startSequence) || 1);
  const schoolProfile = options.schoolProfile || DEFAULT_SCHOOL_PROFILE;
  const date = options.date instanceof Date ? options.date : new Date();
  const authorizeQr = Boolean(options.authorizeQr);

  const items = [];
  for (let i = 0; i < safeRows.length; i += 1) {
    const row = safeRows[i] || {};
    const rawName = mapping.nameCol ? resolveRowValue(row, mapping.nameCol) : '';
    const recipientName = String(rawName || row.nama || row.name || `Peserta ${i + 1}`).trim();
    if (!recipientName) continue;

    const seq = baseSeq + i;
    const rawRole = mapping.roleCol ? resolveRowValue(row, mapping.roleCol) : '';
    const roleBadge = String(rawRole || config.roleBadge || '').trim();
    const rawExtra = mapping.extraCol ? resolveRowValue(row, mapping.extraCol) : '';
    const extraInfo = String(rawExtra || '').trim();
    const rawNomor = mapping.nomorCol ? resolveRowValue(row, mapping.nomorCol) : '';
    const nomorSertifikat = String(rawNomor || '').trim() || formatCertificateNomor({
      sequenceNumber: seq,
      schoolProfile,
      prefix: config.autoNumberPrefix || '421.4',
      typeCode: config.autoNumberCode || 'SERT',
      date
    });

    const resolvedBody = String(config.bodyText || '')
      .replace(/\{\{\s*nama\s*\}\}/gi, recipientName)
      .replace(/\{\{\s*peran\s*\}\}/gi, roleBadge || 'Peserta')
      .replace(/\{\{\s*predikat\s*\}\}/gi, roleBadge || 'Peserta')
      .replace(/\{\{\s*kelas\s*\}\}/gi, extraInfo || '-')
      .replace(/\{\{\s*keterangan\s*\}\}/gi, extraInfo || '');

    let verification = null;
    let qrDataUrl = '';
    if (authorizeQr) {
      const verificationId = buildVerificationId('SERT', date.getFullYear());
      verification = buildVerificationPayload({
        verificationId,
        school: schoolProfile,
        signerRole: config.signerRole || 'kepala_sekolah',
        entry: {
          typeCode: 'SERT',
          sequenceNumber: seq,
          nomorSurat: nomorSertifikat,
          title: `${config.title || 'Sertifikat'} — ${recipientName}`,
          recipientName,
          perihal: `${config.eventName || 'Kegiatan Sekolah'}${roleBadge ? ` (${roleBadge})` : ''}`,
          tanggalSurat: config.eventDatePlace || '',
          summary: `${config.title || 'Sertifikat'} diberikan kepada ${recipientName}${roleBadge ? ` sebagai ${roleBadge}` : ''} dalam kegiatan ${config.eventName || 'Kegiatan Sekolah'}.`,
          customSignerName: config.signerName,
          customSignerTitle: config.signerTitle,
          customSignerNip: config.signerNip
        }
      });
      qrDataUrl = generateQrPngDataUrl(verification.verificationUrl, { errorCorrectionLevel: 'M' });
    }

    items.push({
      index: i,
      sequenceNumber: seq,
      recipientName,
      roleBadge,
      extraInfo,
      nomorSertifikat,
      bodyText: resolvedBody,
      verification,
      qrDataUrl,
      row
    });
  }

  return items;
}

export function buildCertificateVerificationRecord(config = {}, item = {}, schoolProfile = DEFAULT_SCHOOL_PROFILE) {
  const date = new Date();
  const seq = Math.max(1, Number(item.sequenceNumber) || 1);
  const verificationId = item.verification?.verificationId || buildVerificationId('SERT', date.getFullYear());
  const payload = item.verification || buildVerificationPayload({
    verificationId,
    school: schoolProfile,
    signerRole: config.signerRole || 'kepala_sekolah',
    entry: {
      typeCode: 'SERT',
      sequenceNumber: seq,
      nomorSurat: item.nomorSertifikat || config.nomorSertifikat || '-',
      title: `${config.title || 'Sertifikat'} — ${item.recipientName || config.recipientName}`,
      recipientName: item.recipientName || config.recipientName || '-',
      perihal: `${config.eventName || 'Kegiatan Sekolah'}${item.roleBadge ? ` (${item.roleBadge})` : ''}`,
      tanggalSurat: config.eventDatePlace || '',
      summary: `${config.title || 'Sertifikat'} diberikan kepada ${item.recipientName || config.recipientName || '-'}${item.roleBadge ? ` sebagai ${item.roleBadge}` : ''} dalam kegiatan ${config.eventName || 'Kegiatan Sekolah'}.`,
      customSignerName: config.signerName,
      customSignerTitle: config.signerTitle,
      customSignerNip: config.signerNip
    }
  });
  const qrDataUrl = item.qrDataUrl || generateQrPngDataUrl(payload.verificationUrl, { errorCorrectionLevel: 'M' });
  return { payload, qrDataUrl };
}

export const SAMPLE_CERTIFICATE_ROWS = Object.freeze([
  { Nama: 'Ahmad Fauzi Ramadhan', Predikat: 'JUARA I', Kelas_Asal: 'XI TKJ 1' },
  { Nama: 'Siti Aisyah Nurhaliza', Predikat: 'JUARA II', Kelas_Asal: 'X DKV 2' },
  { Nama: 'Muhammad Rizky Pratama', Predikat: 'JUARA III', Kelas_Asal: 'VIII A' },
  { Nama: 'Nadia Putri Lestari', Predikat: 'PESERTA TERBAIK', Kelas_Asal: 'IX B' },
  { Nama: 'Budi Santoso, S.Pd.', Predikat: 'PANITIA PELAKSANA', Kelas_Asal: 'Guru Pembina' }
]);

export async function parseCertificateSpreadsheet(input, fileName = 'peserta.xlsx', sheetName = '') {
  const res = await parseSpreadsheetInput(input, fileName);
  const sheets = Array.isArray(res?.sheets) ? res.sheets : [];
  const selected = (sheetName && sheets.find(s => s.name === sheetName))
    || sheets.find(s => s.name === res?.activeSheetName)
    || sheets[0]
    || { name: 'Sheet1', headers: [], records: [] };
  return {
    sheetNames: sheets.map(s => s.name),
    activeSheetName: selected.name,
    headers: selected.headers || [],
    rows: selected.records || []
  };
}

export function buildHeuristicCertificateCopy(promptText = '', schoolProfile = DEFAULT_SCHOOL_PROFILE) {
  const raw = String(promptText || '').trim();
  const lower = raw.toLowerCase();
  const schoolName = schoolProfile?.schoolName || 'SMP & SMK IT Al-Hawari';

  let title = 'SERTIFIKAT PENGHARGAAN';
  let roleBadge = 'PESERTA AKTIF';
  let suggestedTemplateId = 'classic-emerald';

  if (/juara|lomba|olimpiade|kompetisi|turnamen|menang/.test(lower)) {
    title = 'PIAGAM PENGHARGAAN';
    roleBadge = /juara\s*1|pertama|kesatu/.test(lower) ? 'JUARA I' : (/juara\s*2|kedua/.test(lower) ? 'JUARA II' : 'JUARA');
    suggestedTemplateId = 'piagam-emas-klasik';
  } else if (/tahfidz|quran|tilawah|adzan|pesantren|keagamaan|maulid|isra|syahadah/.test(lower)) {
    title = 'SYAHADAH PENGHARGAAN';
    roleBadge = /juara/.test(lower) ? 'JUARA I' : 'PESERTA TERBAIK';
    suggestedTemplateId = 'tahfidz-islami';
  } else if (/workshop|seminar|pelatihan|diklat|bimtek|webinar/.test(lower)) {
    title = 'SERTIFIKAT PELATIHAN';
    roleBadge = /narasumber|pemateri/.test(lower) ? 'NARASUMBER' : 'PESERTA';
    suggestedTemplateId = 'modern-teal-ribbon';
  } else if (/panitia|osis|mpk|pengurus/.test(lower)) {
    title = 'SERTIFIKAT APRESIASI';
    roleBadge = 'PANITIA PELAKSANA';
    suggestedTemplateId = 'modern-royal';
  } else if (/pkl|prakerin|magang/.test(lower)) {
    title = 'SERTIFIKAT PRAKTIK KERJA LAPANGAN';
    roleBadge = 'TELAH MENYELESAIKAN PKL';
    suggestedTemplateId = 'classic-emerald';
  }

  const eventName = raw
    ? raw.replace(/^(buatkan|buat|tolong|sertifikat|piagam)\s+/i, '').trim()
    : 'Kegiatan Pengembangan Prestasi Siswa';

  const bodyText = `Atas partisipasi, dedikasi, dan capaian yang membanggakan dalam kegiatan "${eventName}" di ${schoolName}.`;

  return {
    title,
    subtitle: 'Diberikan dengan hormat kepada:',
    roleBadge,
    eventName,
    bodyText,
    suggestedTemplateId
  };
}

export async function generateCertificateCopyWithAi(promptText = '', schoolProfile = DEFAULT_SCHOOL_PROFILE) {
  const cleanPrompt = String(promptText || '').trim();
  if (!cleanPrompt) {
    throw new Error('Tuliskan deskripsi singkat sertifikat yang ingin dibuat oleh AI.');
  }

  const schoolName = schoolProfile?.schoolName || 'SMP & SMK IT Al-Hawari';
  const systemPrompt = `
Kamu adalah perancang redaksi Sertifikat & Piagam Resmi Sekolah Indonesia (EYD/PUEBI baku, elegan, ringkas).
Kembalikan HANYA JSON valid (tanpa markdown code block) dengan struktur:
{
  "title": "JUDUL SERTIFIKAT HURUF KAPITAL (mis. PIAGAM PENGHARGAAN / SERTIFIKAT PELATIHAN / SYAHADAH)",
  "subtitle": "Diberikan dengan hormat kepada:",
  "roleBadge": "PREDIKAT/PERAN SINGKAT KAPITAL (mis. JUARA I / PESERTA TERBAIK / PANITIA / NARASUMBER)",
  "eventName": "Nama kegiatan resmi yang ringkas & jelas",
  "bodyText": "Kalimat penghargaan 1-2 kalimat formal, menyentuh, baku, maksimal 260 karakter.",
  "suggestedTemplateId": "salah satu dari: piagam-emas-klasik | classic-emerald | modern-royal | prestasi-gold | tahfidz-islami | modern-teal-ribbon | crimson-nusantara"
}
`.trim();

  const userPrompt = `Instansi penyelenggara: ${schoolName}\nPermintaan sertifikat: "${cleanPrompt}"`;

  try {
    const raw = await callAiApi({
      prompt: userPrompt,
      systemPrompt,
      maxOutputTokens: 800,
      timeoutMs: 22000
    });
    const cleaned = String(raw || '')
      .replace(/^```json\s*/i, '')
      .replace(/^```\s*/i, '')
      .replace(/```\s*$/i, '')
      .trim();
    const jsonMatch = cleaned.match(/\{[\s\S]*\}/);
    const parsed = JSON.parse(jsonMatch ? jsonMatch[0] : cleaned);
    const fallback = buildHeuristicCertificateCopy(cleanPrompt, schoolProfile);
    const validTplIds = new Set(CERTIFICATE_TEMPLATES.map(t => t.id));
    return {
      title: String(parsed.title || fallback.title).trim().toUpperCase().slice(0, 80),
      subtitle: String(parsed.subtitle || fallback.subtitle).trim().slice(0, 80),
      roleBadge: String(parsed.roleBadge || fallback.roleBadge).trim().toUpperCase().slice(0, 60),
      eventName: String(parsed.eventName || fallback.eventName).trim().slice(0, 140),
      bodyText: String(parsed.bodyText || fallback.bodyText).trim().slice(0, 420),
      suggestedTemplateId: validTplIds.has(parsed.suggestedTemplateId)
        ? parsed.suggestedTemplateId
        : fallback.suggestedTemplateId,
      fromAi: true
    };
  } catch {
    return {
      ...buildHeuristicCertificateCopy(cleanPrompt, schoolProfile),
      fromAi: false
    };
  }
}
