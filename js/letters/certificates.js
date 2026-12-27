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
  'Sudut & Wave',
  'Pita & Banner',
  'Garis & Bingkai',
  'Botani & Floral',
  'Islami & Kaligrafi',
  'Batik & Nusantara',
  'Kilau & Ornamen',
  'Piala & Medali',
  'Ikon & Stempel'
]);

export const CERTIFICATE_ASSET_LIBRARY = Object.freeze([
  // === SUDUT & WAVE (24) ===
  { id: 'corner-curve-navy-gold', name: 'Sudut Lengkung Navy', category: 'Sudut & Wave', src: 'img/cert-assets/corner-curve-navy-gold.svg', defaultSizePx: 300, xPct: 12, yPct: 16 },
  { id: 'corner-curve-maroon-gold', name: 'Sudut Lengkung Marun', category: 'Sudut & Wave', src: 'img/cert-assets/corner-curve-maroon-gold.svg', defaultSizePx: 300, xPct: 12, yPct: 84 },
  { id: 'corner-wave-green-gold', name: 'Sudut Wave Hijau', category: 'Sudut & Wave', src: 'img/cert-assets/corner-wave-green-gold.svg', defaultSizePx: 320, xPct: 88, yPct: 84 },
  { id: 'wave-band-blue', name: 'Gelombang Biru', category: 'Sudut & Wave', src: 'img/cert-assets/wave-band-blue.svg', defaultSizePx: 420, xPct: 50, yPct: 90 },
  { id: 'wave-band-green-gold', name: 'Gelombang Hijau Emas', category: 'Sudut & Wave', src: 'img/cert-assets/wave-band-green-gold.svg', defaultSizePx: 420, xPct: 50, yPct: 90 },
  { id: 'wave-band-navy-gold', name: 'Gelombang Navy Emas', category: 'Sudut & Wave', src: 'img/cert-assets/wave-band-navy-gold.svg', defaultSizePx: 420, xPct: 50, yPct: 90 },
  { id: 'wave-layered-navy-gold', name: 'Lapisan Ombak Navy', category: 'Sudut & Wave', src: 'img/cert-assets/wave-layered-navy-gold.svg', defaultSizePx: 320, xPct: 14, yPct: 84 },
  { id: 'corner-hex-navy-gold', name: 'Heksagon Navy Emas', category: 'Sudut & Wave', src: 'img/cert-assets/corner-hex-navy-gold.svg', defaultSizePx: 270, xPct: 86, yPct: 18 },
  { id: 'corner-hex-blue', name: 'Heksagon Biru Modern', category: 'Sudut & Wave', src: 'img/cert-assets/corner-hex-blue.svg', defaultSizePx: 270, xPct: 14, yPct: 82 },
  { id: 'corner-triangles-blue-gold', name: 'Segitiga Biru Emas', category: 'Sudut & Wave', src: 'img/cert-assets/corner-triangles-blue-gold.svg', defaultSizePx: 280, xPct: 12, yPct: 82 },
  { id: 'corner-scallop-crimson-coin', name: 'Sudut Rubi & Koin', category: 'Sudut & Wave', src: 'img/cert-assets/corner-scallop-crimson-coin.svg', defaultSizePx: 280, xPct: 88, yPct: 16 },
  { id: 'corner-arabesque-navy-gold', name: 'Arabesque Navy Emas', category: 'Sudut & Wave', src: 'img/cert-assets/corner-arabesque-navy-gold.svg', defaultSizePx: 260, xPct: 12, yPct: 16 },
  { id: 'corner-scallop-royal-blue', name: 'Sudut Lengkung Royal', category: 'Sudut & Wave', src: 'img/cert-assets/corner-scallop-royal-blue.svg', defaultSizePx: 260, xPct: 12, yPct: 84 },
  { id: 'corner-curl-gold', name: 'Lipatan Sudut Emas', category: 'Sudut & Wave', src: 'img/cert-assets/corner-curl-gold.svg', defaultSizePx: 260, xPct: 12, yPct: 16 },
  { id: 'corner-artnouveau-gold', name: 'Art Nouveau Emas', category: 'Sudut & Wave', src: 'img/cert-assets/corner-artnouveau-gold.svg', defaultSizePx: 260, xPct: 12, yPct: 16 },
  { id: 'corner-terracotta-wave', name: 'Sudut Terakota Hangat', category: 'Sudut & Wave', src: 'img/cert-assets/corner-terracotta-wave.svg', defaultSizePx: 280, xPct: 12, yPct: 16 },
  { id: 'corner-champagne-arc', name: 'Busur Sampanye Emas', category: 'Sudut & Wave', src: 'img/cert-assets/corner-champagne-arc.svg', defaultSizePx: 260, xPct: 12, yPct: 16 },
  { id: 'corner-emerald-gold-swoosh', name: 'Swoosh Zamrud Emas', category: 'Sudut & Wave', src: 'img/cert-assets/corner-emerald-gold-swoosh.svg', defaultSizePx: 280, xPct: 12, yPct: 16 },
  { id: 'corner-plum-gold-curve', name: 'Lengkung Plum Emas', category: 'Sudut & Wave', src: 'img/cert-assets/corner-plum-gold-curve.svg', defaultSizePx: 270, xPct: 12, yPct: 16 },
  { id: 'corner-teal-prism', name: 'Prisma Teal Emas', category: 'Sudut & Wave', src: 'img/cert-assets/corner-teal-prism.svg', defaultSizePx: 270, xPct: 12, yPct: 16 },
  { id: 'corner-baroque-scroll-gold', name: 'Ukiran Baroque Sudut', category: 'Sudut & Wave', src: 'img/cert-assets/corner-baroque-scroll-gold.svg', defaultSizePx: 250, xPct: 12, yPct: 16 },
  { id: 'wave-sunset-gold', name: 'Gelombang Senja Emas', category: 'Sudut & Wave', src: 'img/cert-assets/wave-sunset-gold.svg', defaultSizePx: 440, xPct: 50, yPct: 90 },
  { id: 'wave-rosegold-ribbon', name: 'Gelombang Rose Gold', category: 'Sudut & Wave', src: 'img/cert-assets/wave-rosegold-ribbon.svg', defaultSizePx: 440, xPct: 50, yPct: 90 },
  { id: 'wave-teal-silk', name: 'Gelombang Sutra Teal', category: 'Sudut & Wave', src: 'img/cert-assets/wave-teal-silk.svg', defaultSizePx: 440, xPct: 50, yPct: 90 },

  // === PITA & BANNER (26) ===
  { id: 'ribbon-flag-gold', name: 'Pita Gantung Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-flag-gold.svg', defaultSizePx: 200, xPct: 12, yPct: 16 },
  { id: 'ribbon-diagonal-gold', name: 'Pita Diagonal Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-diagonal-gold.svg', defaultSizePx: 260, xPct: 88, yPct: 16 },
  { id: 'ribbon-diagonal-blue', name: 'Pita Diagonal Biru', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-diagonal-blue.svg', defaultSizePx: 260, xPct: 88, yPct: 16 },
  { id: 'ribbon-plaque-gold', name: 'Plakat Nama Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-plaque-gold.svg', defaultSizePx: 380, xPct: 50, yPct: 66 },
  { id: 'ribbon-plaque-navy', name: 'Plakat Nama Navy', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-plaque-navy.svg', defaultSizePx: 400, xPct: 50, yPct: 66 },
  { id: 'ribbon-plaque-blue-ornate', name: 'Plakat Biru Ukir', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-plaque-blue-ornate.svg', defaultSizePx: 400, xPct: 50, yPct: 66 },
  { id: 'ribbon-scroll-3d-gold', name: 'Pita Gulung 3D Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-scroll-3d-gold.svg', defaultSizePx: 420, xPct: 50, yPct: 66 },
  { id: 'ribbon-swallowtail-gold', name: 'Pita Ekor Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-swallowtail-gold.svg', defaultSizePx: 400, xPct: 50, yPct: 66 },
  { id: 'ribbon-pill-dark', name: 'Pita Gelap Medali', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-pill-dark.svg', defaultSizePx: 400, xPct: 50, yPct: 66 },
  { id: 'ribbon-arrow-gold', name: 'Pita Panah Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-arrow-gold.svg', defaultSizePx: 380, xPct: 50, yPct: 66 },
  { id: 'ribbon-bar-champagne', name: 'Bar Sampanye Halus', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-bar-champagne.svg', defaultSizePx: 380, xPct: 50, yPct: 66 },
  { id: 'ribbon-banner-gold', name: 'Pita Banner Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-banner-gold.svg', defaultSizePx: 340, xPct: 50, yPct: 66 },
  { id: 'ribbon-banner-navy', name: 'Pita Banner Navy', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-banner-navy.svg', defaultSizePx: 340, xPct: 50, yPct: 66 },
  { id: 'ribbon-corner-gold', name: 'Pita Sudut Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-corner-gold.svg', defaultSizePx: 190, xPct: 8, yPct: 12 },
  { id: 'swirl-ribbon-gold', name: 'Sutra Lenggang Emas', category: 'Pita & Banner', src: 'img/cert-assets/swirl-ribbon-gold.svg', defaultSizePx: 260, xPct: 12, yPct: 50 },
  { id: 'badge-shield-gold', name: 'Perisai Kehormatan', category: 'Pita & Banner', src: 'img/cert-assets/badge-shield-gold.svg', defaultSizePx: 125, xPct: 18, yPct: 80 },
  { id: 'ribbon-bookmark-navy', name: 'Pita Pembatas Navy', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-bookmark-navy.svg', defaultSizePx: 190, xPct: 86, yPct: 18 },
  { id: 'ribbon-bookmark-maroon', name: 'Pita Pembatas Marun', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-bookmark-maroon.svg', defaultSizePx: 190, xPct: 86, yPct: 18 },
  { id: 'ribbon-curved-gold', name: 'Pita Lengkung Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-curved-gold.svg', defaultSizePx: 400, xPct: 50, yPct: 26 },
  { id: 'ribbon-plaque-emerald', name: 'Plakat Zamrud Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-plaque-emerald.svg', defaultSizePx: 400, xPct: 50, yPct: 66 },
  { id: 'ribbon-plaque-maroon', name: 'Plakat Marun Kapsul', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-plaque-maroon.svg', defaultSizePx: 400, xPct: 50, yPct: 66 },
  { id: 'ribbon-plaque-rosegold', name: 'Plakat Rose Gold', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-plaque-rosegold.svg', defaultSizePx: 400, xPct: 50, yPct: 66 },
  { id: 'ribbon-swallowtail-navy', name: 'Pita Ekor Navy Emas', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-swallowtail-navy.svg', defaultSizePx: 400, xPct: 50, yPct: 66 },
  { id: 'ribbon-scroll-champagne', name: 'Pita Gulung Sampanye', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-scroll-champagne.svg', defaultSizePx: 400, xPct: 50, yPct: 66 },
  { id: 'ribbon-diagonal-emerald', name: 'Pita Diagonal Zamrud', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-diagonal-emerald.svg', defaultSizePx: 260, xPct: 12, yPct: 16 },
  { id: 'ribbon-diagonal-maroon', name: 'Pita Diagonal Marun', category: 'Pita & Banner', src: 'img/cert-assets/ribbon-diagonal-maroon.svg', defaultSizePx: 260, xPct: 12, yPct: 16 },

  // === GARIS & BINGKAI (13) ===
  { id: 'frame-rect-gold-thin', name: 'Bingkai Emas Polos', category: 'Garis & Bingkai', src: 'img/cert-assets/frame-rect-gold-thin.svg', defaultSizePx: 720, xPct: 50, yPct: 50 },
  { id: 'frame-rect-gold-double', name: 'Bingkai Emas Ganda', category: 'Garis & Bingkai', src: 'img/cert-assets/frame-rect-gold-double.svg', defaultSizePx: 740, xPct: 50, yPct: 50 },
  { id: 'frame-arch-gold', name: 'Bingkai Kubah Emas', category: 'Garis & Bingkai', src: 'img/cert-assets/frame-arch-gold.svg', defaultSizePx: 440, xPct: 50, yPct: 50 },
  { id: 'frame-octagon-gold', name: 'Bingkai Oktagon Emas', category: 'Garis & Bingkai', src: 'img/cert-assets/frame-octagon-gold.svg', defaultSizePx: 620, xPct: 50, yPct: 50 },
  { id: 'frame-notched-royal', name: 'Bingkai Lekuk Royal', category: 'Garis & Bingkai', src: 'img/cert-assets/frame-notched-royal.svg', defaultSizePx: 620, xPct: 50, yPct: 50 },
  { id: 'frame-laurel-circle-gold', name: 'Cincin Emas Ganda', category: 'Garis & Bingkai', src: 'img/cert-assets/frame-laurel-circle-gold.svg', defaultSizePx: 250, xPct: 50, yPct: 30 },
  { id: 'divider-line-blue-gold', name: 'Garis Biru Emas', category: 'Garis & Bingkai', src: 'img/cert-assets/divider-line-blue-gold.svg', defaultSizePx: 420, xPct: 50, yPct: 59 },
  { id: 'divider-gem-gold', name: 'Garis Permata Emas', category: 'Garis & Bingkai', src: 'img/cert-assets/divider-gem-gold.svg', defaultSizePx: 420, xPct: 50, yPct: 59 },
  { id: 'divider-silk-gold', name: 'Garis Sutra Emas', category: 'Garis & Bingkai', src: 'img/cert-assets/divider-silk-gold.svg', defaultSizePx: 420, xPct: 50, yPct: 59 },
  { id: 'divider-triple-wave-blue', name: 'Gelombang Tri-Warna', category: 'Garis & Bingkai', src: 'img/cert-assets/divider-triple-wave-blue.svg', defaultSizePx: 420, xPct: 50, yPct: 59 },
  { id: 'divider-crown-gold', name: 'Garis Mahkota Emas', category: 'Garis & Bingkai', src: 'img/cert-assets/divider-crown-gold.svg', defaultSizePx: 420, xPct: 50, yPct: 59 },
  { id: 'divider-dots-gold', name: 'Garis Mutiara Emas', category: 'Garis & Bingkai', src: 'img/cert-assets/divider-dots-gold.svg', defaultSizePx: 400, xPct: 50, yPct: 59 },
  { id: 'divider-double-diamond', name: 'Garis Berlian Navy', category: 'Garis & Bingkai', src: 'img/cert-assets/divider-double-diamond.svg', defaultSizePx: 420, xPct: 50, yPct: 59 },

  // === BOTANI & FLORAL (12) ===
  { id: 'botanical-eucalyptus-branch', name: 'Ranting Eucalyptus', category: 'Botani & Floral', src: 'img/cert-assets/botanical-eucalyptus-branch.svg', defaultSizePx: 230, xPct: 16, yPct: 80 },
  { id: 'botanical-olive-wreath', name: 'Karangan Daun Zaitun', category: 'Botani & Floral', src: 'img/cert-assets/botanical-olive-wreath.svg', defaultSizePx: 240, xPct: 50, yPct: 28 },
  { id: 'botanical-sakura-corner', name: 'Sudut Bunga Sakura', category: 'Botani & Floral', src: 'img/cert-assets/botanical-sakura-corner.svg', defaultSizePx: 250, xPct: 14, yPct: 18 },
  { id: 'botanical-gold-monstera', name: 'Daun Monstera Emas', category: 'Botani & Floral', src: 'img/cert-assets/botanical-gold-monstera.svg', defaultSizePx: 200, xPct: 84, yPct: 78 },
  { id: 'botanical-leaf-divider', name: 'Garis Daun Botani', category: 'Botani & Floral', src: 'img/cert-assets/botanical-leaf-divider.svg', defaultSizePx: 400, xPct: 50, yPct: 59 },
  { id: 'botanical-rosegold-bouquet', name: 'Buket Mawar Rose Gold', category: 'Botani & Floral', src: 'img/cert-assets/botanical-rosegold-bouquet.svg', defaultSizePx: 220, xPct: 18, yPct: 78 },
  { id: 'botanical-lavender-sprig', name: 'Tangkai Lavender', category: 'Botani & Floral', src: 'img/cert-assets/botanical-lavender-sprig.svg', defaultSizePx: 200, xPct: 84, yPct: 78 },
  { id: 'botanical-fern-corner', name: 'Sudut Pakis Hijau', category: 'Botani & Floral', src: 'img/cert-assets/botanical-fern-corner.svg', defaultSizePx: 240, xPct: 12, yPct: 16 },
  { id: 'botanical-lotus-gold', name: 'Bunga Teratai Emas', category: 'Botani & Floral', src: 'img/cert-assets/botanical-lotus-gold.svg', defaultSizePx: 220, xPct: 50, yPct: 24 },
  { id: 'botanical-vine-arch', name: 'Busur Sulur Daun', category: 'Botani & Floral', src: 'img/cert-assets/botanical-vine-arch.svg', defaultSizePx: 380, xPct: 50, yPct: 22 },
  { id: 'botanical-wheat-sheaf', name: 'Tangkai Gandum Emas', category: 'Botani & Floral', src: 'img/cert-assets/botanical-wheat-sheaf.svg', defaultSizePx: 200, xPct: 18, yPct: 52 },
  { id: 'botanical-watercolor-leaf', name: 'Daun Cat Air Teal', category: 'Botani & Floral', src: 'img/cert-assets/botanical-watercolor-leaf.svg', defaultSizePx: 230, xPct: 84, yPct: 22 },

  // === ISLAMI & KALIGRAFI (10) ===
  { id: 'islamic-mihrab-gold', name: 'Bingkai Mihrab Emas', category: 'Islami & Kaligrafi', src: 'img/cert-assets/islamic-mihrab-gold.svg', defaultSizePx: 260, xPct: 50, yPct: 50 },
  { id: 'islamic-star-8point', name: 'Bintang 8 Sudut Islami', category: 'Islami & Kaligrafi', src: 'img/cert-assets/islamic-star-8point.svg', defaultSizePx: 180, xPct: 50, yPct: 24 },
  { id: 'islamic-crescent-lantern', name: 'Bulan Sabit & Lentera', category: 'Islami & Kaligrafi', src: 'img/cert-assets/islamic-crescent-lantern.svg', defaultSizePx: 190, xPct: 84, yPct: 22 },
  { id: 'islamic-arabesque-corner', name: 'Sudut Arabesque Zamrud', category: 'Islami & Kaligrafi', src: 'img/cert-assets/islamic-arabesque-corner.svg', defaultSizePx: 240, xPct: 12, yPct: 16 },
  { id: 'islamic-tazhib-medallion', name: 'Medali Tazhib Navy', category: 'Islami & Kaligrafi', src: 'img/cert-assets/islamic-tazhib-medallion.svg', defaultSizePx: 240, xPct: 50, yPct: 24 },
  { id: 'islamic-mosque-silhouette', name: 'Siluet Masjid Emas', category: 'Islami & Kaligrafi', src: 'img/cert-assets/islamic-mosque-silhouette.svg', defaultSizePx: 280, xPct: 50, yPct: 22 },
  { id: 'islamic-ornate-cartouche', name: 'Kartus Syahadah Zamrud', category: 'Islami & Kaligrafi', src: 'img/cert-assets/islamic-ornate-cartouche.svg', defaultSizePx: 400, xPct: 50, yPct: 66 },
  { id: 'islamic-rosette-teal', name: 'Roset Geometris Teal', category: 'Islami & Kaligrafi', src: 'img/cert-assets/islamic-rosette-teal.svg', defaultSizePx: 185, xPct: 18, yPct: 80 },
  { id: 'islamic-star-garland', name: 'Untaian Bintang Emas', category: 'Islami & Kaligrafi', src: 'img/cert-assets/islamic-star-garland.svg', defaultSizePx: 380, xPct: 50, yPct: 16 },
  { id: 'islamic-khat-divider', name: 'Garis Pembatas Khat', category: 'Islami & Kaligrafi', src: 'img/cert-assets/islamic-khat-divider.svg', defaultSizePx: 400, xPct: 50, yPct: 59 },

  // === BATIK & NUSANTARA (8) ===
  { id: 'batik-mega-mendung-blue', name: 'Awan Mega Mendung Biru', category: 'Batik & Nusantara', src: 'img/cert-assets/batik-mega-mendung-blue.svg', defaultSizePx: 280, xPct: 82, yPct: 20 },
  { id: 'batik-mega-mendung-gold', name: 'Awan Mega Mendung Emas', category: 'Batik & Nusantara', src: 'img/cert-assets/batik-mega-mendung-gold.svg', defaultSizePx: 280, xPct: 18, yPct: 20 },
  { id: 'batik-kawung-medallion', name: 'Medali Batik Kawung', category: 'Batik & Nusantara', src: 'img/cert-assets/batik-kawung-medallion.svg', defaultSizePx: 185, xPct: 18, yPct: 80 },
  { id: 'batik-parang-corner', name: 'Sudut Batik Parang', category: 'Batik & Nusantara', src: 'img/cert-assets/batik-parang-corner.svg', defaultSizePx: 240, xPct: 12, yPct: 16 },
  { id: 'batik-gunungan-gold', name: 'Gunungan Emas Nusantara', category: 'Batik & Nusantara', src: 'img/cert-assets/batik-gunungan-gold.svg', defaultSizePx: 200, xPct: 18, yPct: 54 },
  { id: 'batik-truntum-rosette', name: 'Roset Batik Truntum', category: 'Batik & Nusantara', src: 'img/cert-assets/batik-truntum-rosette.svg', defaultSizePx: 180, xPct: 82, yPct: 80 },
  { id: 'batik-songket-band', name: 'Pita Tenun Songket', category: 'Batik & Nusantara', src: 'img/cert-assets/batik-songket-band.svg', defaultSizePx: 420, xPct: 50, yPct: 90 },
  { id: 'batik-nusantara-crest', name: 'Perisai Nusantara Marun', category: 'Batik & Nusantara', src: 'img/cert-assets/batik-nusantara-crest.svg', defaultSizePx: 190, xPct: 50, yPct: 24 },

  // === KILAU & ORNAMEN (15) ===
  { id: 'sparkle-cross-gold', name: 'Kilau Bintang Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/sparkle-cross-gold.svg', defaultSizePx: 140, xPct: 22, yPct: 32 },
  { id: 'flare-gold-glow', name: 'Sinar Cahaya Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/flare-gold-glow.svg', defaultSizePx: 210, xPct: 50, yPct: 30 },
  { id: 'wreath-circle-gold', name: 'Lingkaran Daun Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/wreath-circle-gold.svg', defaultSizePx: 250, xPct: 50, yPct: 28 },
  { id: 'laurel-wreath-gold', name: 'Daun Salam Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/laurel-wreath-gold.svg', defaultSizePx: 140, xPct: 50, yPct: 24 },
  { id: 'laurel-star-crest', name: 'Lambang Bintang', category: 'Kilau & Ornamen', src: 'img/cert-assets/laurel-star-crest.svg', defaultSizePx: 210, xPct: 50, yPct: 24 },
  { id: 'divider-fleuron-gold', name: 'Pembatas Klasik', category: 'Kilau & Ornamen', src: 'img/cert-assets/divider-fleuron-gold.svg', defaultSizePx: 340, xPct: 50, yPct: 59 },
  { id: 'divider-islamic-arch', name: 'Ornamen Kubah Islami', category: 'Kilau & Ornamen', src: 'img/cert-assets/divider-islamic-arch.svg', defaultSizePx: 280, xPct: 50, yPct: 24 },
  { id: 'corner-ornament-gold', name: 'Ukiran Sudut Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/corner-ornament-gold.svg', defaultSizePx: 150, xPct: 10, yPct: 14 },
  { id: 'ornament-crown-royal', name: 'Mahkota Raja Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/ornament-crown-royal.svg', defaultSizePx: 180, xPct: 50, yPct: 24 },
  { id: 'ornament-diamond-cluster', name: 'Kilau Berlian Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/ornament-diamond-cluster.svg', defaultSizePx: 170, xPct: 82, yPct: 28 },
  { id: 'ornament-gold-dust-arc', name: 'Busur Serbuk Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/ornament-gold-dust-arc.svg', defaultSizePx: 360, xPct: 50, yPct: 20 },
  { id: 'ornament-artdeco-sunburst', name: 'Sinar Art Deco Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/ornament-artdeco-sunburst.svg', defaultSizePx: 240, xPct: 50, yPct: 22 },
  { id: 'ornament-pearl-garland', name: 'Untaian Mutiara Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/ornament-pearl-garland.svg', defaultSizePx: 360, xPct: 50, yPct: 18 },
  { id: 'ornament-wax-crest', name: 'Segel Lilin Bintang', category: 'Kilau & Ornamen', src: 'img/cert-assets/ornament-wax-crest.svg', defaultSizePx: 155, xPct: 20, yPct: 80 },
  { id: 'ornament-sparkle-cluster', name: 'Gugus Kilau Emas', category: 'Kilau & Ornamen', src: 'img/cert-assets/ornament-sparkle-cluster.svg', defaultSizePx: 165, xPct: 80, yPct: 30 },

  // === PIALA & MEDALI (9) ===
  { id: 'trophy-gold', name: 'Piala Emas', category: 'Piala & Medali', src: 'img/cert-assets/trophy-gold.svg', defaultSizePx: 145, xPct: 18, yPct: 52 },
  { id: 'medal-gold-ribbon', name: 'Medali Pita', category: 'Piala & Medali', src: 'img/cert-assets/medal-gold-ribbon.svg', defaultSizePx: 135, xPct: 82, yPct: 52 },
  { id: 'medal-star-seal', name: 'Segel Emas Pita', category: 'Piala & Medali', src: 'img/cert-assets/medal-star-seal.svg', defaultSizePx: 150, xPct: 24, yPct: 81 },
  { id: 'seal-wax-red', name: 'Segel Lilin Merah', category: 'Piala & Medali', src: 'img/cert-assets/seal-wax-red.svg', defaultSizePx: 135, xPct: 24, yPct: 81 },
  { id: 'crown-gold', name: 'Mahkota Emas', category: 'Piala & Medali', src: 'img/cert-assets/crown-gold.svg', defaultSizePx: 120, xPct: 50, yPct: 26 },
  { id: 'medal-wax-gold-ribbon', name: 'Medali Emas Pita Navy', category: 'Piala & Medali', src: 'img/cert-assets/medal-wax-gold-ribbon.svg', defaultSizePx: 160, xPct: 22, yPct: 80 },
  { id: 'trophy-platinum-star', name: 'Piala Platinum Bintang', category: 'Piala & Medali', src: 'img/cert-assets/trophy-platinum-star.svg', defaultSizePx: 160, xPct: 18, yPct: 52 },
  { id: 'badge-olympiad-laurel', name: 'Lencana Olimpiade', category: 'Piala & Medali', src: 'img/cert-assets/badge-olympiad-laurel.svg', defaultSizePx: 160, xPct: 82, yPct: 52 },
  { id: 'badge-top1-rosette', name: 'Roset Juara 1 Marun', category: 'Piala & Medali', src: 'img/cert-assets/badge-top1-rosette.svg', defaultSizePx: 165, xPct: 82, yPct: 52 },

  // === IKON & STEMPEL (10) ===
  { id: 'grad-cap-gold', name: 'Toga Wisuda', category: 'Ikon & Stempel', src: 'img/cert-assets/grad-cap-gold.svg', defaultSizePx: 125, xPct: 50, yPct: 25 },
  { id: 'open-book-gold', name: 'Buku & Ilmu', category: 'Ikon & Stempel', src: 'img/cert-assets/open-book-gold.svg', defaultSizePx: 130, xPct: 50, yPct: 25 },
  { id: 'quran-rehal-gold', name: 'Al-Quran & Rehal', category: 'Ikon & Stempel', src: 'img/cert-assets/quran-rehal-gold.svg', defaultSizePx: 135, xPct: 50, yPct: 25 },
  { id: 'star-burst-gold', name: 'Tiga Bintang Emas', category: 'Ikon & Stempel', src: 'img/cert-assets/star-burst-gold.svg', defaultSizePx: 150, xPct: 50, yPct: 25 },
  { id: 'quill-scroll-gold', name: 'Pena & Piagam', category: 'Ikon & Stempel', src: 'img/cert-assets/quill-scroll-gold.svg', defaultSizePx: 130, xPct: 18, yPct: 80 },
  { id: 'verified-stamp-green', name: 'Stempel Resmi Hijau', category: 'Ikon & Stempel', src: 'img/cert-assets/verified-stamp-green.svg', defaultSizePx: 135, xPct: 54, yPct: 82 },
  { id: 'icon-graduation-gold', name: 'Toga Wisuda Navy Emas', category: 'Ikon & Stempel', src: 'img/cert-assets/icon-graduation-gold.svg', defaultSizePx: 155, xPct: 50, yPct: 24 },
  { id: 'icon-book-quill-gold', name: 'Buku & Pena Bulu Emas', category: 'Ikon & Stempel', src: 'img/cert-assets/icon-book-quill-gold.svg', defaultSizePx: 165, xPct: 50, yPct: 24 },
  { id: 'stamp-official-gold', name: 'Stempel Emas Resmi', category: 'Ikon & Stempel', src: 'img/cert-assets/stamp-official-gold.svg', defaultSizePx: 150, xPct: 22, yPct: 80 },
  { id: 'crest-academic-shield', name: 'Perisai Akademik Navy', category: 'Ikon & Stempel', src: 'img/cert-assets/crest-academic-shield.svg', defaultSizePx: 155, xPct: 50, yPct: 24 }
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
  { id: 'batik-border', label: 'Pita Batik Nusantara', tag: 'Batik' },
  { id: 'mega-mendung-frame', label: 'Awan Mega Mendung', tag: 'Batik' },
  { id: 'botanical-vine', label: 'Sulur Daun & Ranting', tag: 'Botani' },
  { id: 'floral-corner', label: 'Taman Bunga & Kelopak', tag: 'Floral' },
  { id: 'tropical-canopy', label: 'Kanopi Daun Tropis', tag: 'Alam' },
  { id: 'watercolor-brush', label: 'Sapuan Cat Air Seni', tag: 'Seni' },
  { id: 'manuscript-scroll', label: 'Gulungan Naskah Kuno', tag: 'Klasik' },
  { id: 'stained-glass-frame', label: 'Mozaik Kaca Patri', tag: 'Seni' },
  { id: 'islamic-mihrab', label: 'Kubah Mihrab Arabesque', tag: 'Islami' },
  { id: 'origami-corners', label: 'Lipatan Origami Modern', tag: 'Seni' },
  { id: 'diagonal-ribbon-gold', label: 'Pita Diagonal Ganda Emas', tag: 'Canva' },
  { id: 'hex-corner-cluster', label: 'Sarang Heksagon Modern', tag: 'Geometri' },
  { id: 'curved-wave-split', label: 'Gelombang Lengkung Ganda', tag: 'Modern' },
  { id: 'gold-arch-pillar', label: 'Pilar Emas & Lengkung', tag: 'Minimalis' },
  { id: 'vintage-corner-bracket', label: 'Sudut Ornamen Vintage', tag: 'Klasik' },
  { id: 'multi-pastel-blocks', label: 'Blok Pastel Ceria Anak', tag: 'Ceria' },
  { id: 'geometric-triangle-mosaic', label: 'Segitiga Geometris Sudut', tag: 'Geometri' },
  { id: 'circular-mandala-corner', label: 'Mandala Sudut Emas', tag: 'Islami' },
  { id: 'ribbon-sash-top', label: 'Pita Selempang Diagonal', tag: 'Mewah' },
  { id: 'split-column-luxe', label: 'Pilar Samping Asimetris', tag: 'Modern' },
  { id: 'royal-crest-arch', label: 'Kubah Mahkota Istana', tag: 'Kerajaan' },
  { id: 'scallop-wave-frame', label: 'Gelombang Kerang Baroque', tag: 'Artistik' },
  { id: 'diamond-lattice-border', label: 'Rantai Berlian Keliling', tag: 'Mewah' },
  { id: 'sunburst-corner-rays', label: 'Sinar Matahari Art Deco', tag: 'Art Deco' },
  { id: 'double-curve-banner', label: 'Lengkung Pita Atas-Bawah', tag: 'Modern' },
  { id: 'chevron-band-frame', label: 'Pita Chevron Modern', tag: 'Geometri' },
  { id: 'laurel-medallion-frame', label: 'Karangan Salam Simetris', tag: 'Prestasi' },
  { id: 'calligraphy-panel-frame', label: 'Panel Tazhib Kaligrafi', tag: 'Islami' },
  { id: 'prism-crystal-edge', label: 'Prisma Kristal Sudut', tag: 'Modern' },
  { id: 'floating-card-matte', label: 'Matte Card Timbul Mewah', tag: 'Minimalis' },
  { id: 'arch-gallery-frame', label: 'Galeri Lengkungan Klasik', tag: 'Elegan' },
  { id: 'warm-parchment-seal', label: 'Perkamen Hangat & Segel', tag: 'Hangat' },
  { id: 'editorial-asymmetric-ribbon', label: 'Editorial Pita Asimetris Pro', tag: 'Pro' },
  { id: 'botanical-arch-wreath', label: 'Lengkung Botani Hangat', tag: 'Botani' },
  { id: 'art-nouveau-whiplash', label: 'Art Nouveau Lengkung Seni', tag: 'Artistik' },
  { id: 'mosaic-tile-terracotta', label: 'Keramik Mozaik Hangat', tag: 'Hangat' },
  { id: 'ribbon-bookmark-crest', label: 'Pita Pembatas Mahkota', tag: 'Pro' },
  { id: 'celestial-arc-luxury', label: 'Lengkung Cakrawala Emas', tag: 'Mewah' },
  { id: 'woven-linen-border', label: 'Tenun Linen & Benang Emas', tag: 'Nusantara' },
  { id: 'layered-wave-sunset', label: 'Gelombang Senja Berlapis', tag: 'Hangat' },
  { id: 'monogram-pillar-suite', label: 'Pilar Ganda Elegan', tag: 'Elegan' },
  { id: 'jewel-cut-octagram', label: 'Potongan Permata Oktagram', tag: 'Mewah' },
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
  { id: 'royal-copper', label: 'Tembaga Hangat Klasik' },
  { id: 'amber-honey', label: 'Madu Amber Hangat' },
  { id: 'warm-terracotta', label: 'Terakota Satin Hangat' },
  { id: 'sogan-bronze', label: 'Perunggu Sogan Keraton' },
  { id: 'midnight-sapphire', label: 'Safir Malam Mewah' },
  { id: 'satin-champagne', label: 'Satin Sampanye Lembut' },
  { id: 'velvet-plum', label: 'Beludru Plum Emas' }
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
  { id: 'star-studs', label: 'Bertabur Bintang Mikro' },
  { id: 'songket-weave', label: 'Tenun Songket Emas' },
  { id: 'pearl-border', label: 'Deretan Mutiara Halus' },
  { id: 'double-fillet', label: 'Garis Kembar Presisi' },
  { id: 'batik-engrave', label: 'Ukiran Kawung Halus' },
  { id: 'linen-hatch', label: 'Anyaman Linen Hangat' },
  { id: 'aurora-sheen', label: 'Kilau Satin Pelangi' }
]);

export const CERTIFICATE_FRAME_PRESET_CATEGORIES = Object.freeze([
  'Semua',
  'Hangat & Pro',
  '3D Mewah',
  'Klasik',
  'Islami',
  'Seni & Alam',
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
  { id: 'imperial-diamond-vip', label: 'Berlian Krom VIP', category: 'VIP Gelap', frameStyle: 'diamond-corner', frameFinish: 'chrome-mirror', frameTexture: 'star-studs', frameWidth: 22, frameInset: 38, frameRadius: 0, frameGlow: 52, frameGlowColor: '#f8fafc', frameSheen: 78, frameShadow: 56, frameOrnaments: true, accentColor: '#1e293b', secondaryColor: '#e2e8f0', frameColor3: '#ffffff' },

  // SENI, BATIK & ALAM (8 preset artistik unik)
  { id: 'batik-sogan-art', label: 'Pita Batik Sogan', category: 'Seni & Alam', frameStyle: 'batik-border', frameFinish: 'bronze-antique', frameTexture: 'engraved', frameWidth: 26, frameInset: 34, frameRadius: 0, frameGlow: 18, frameGlowColor: '#fde68a', frameSheen: 42, frameShadow: 48, frameOrnaments: true, accentColor: '#78350f', secondaryColor: '#d97706', frameColor3: '#fef08a' },
  { id: 'mega-mendung-art', label: 'Awan Mega Mendung', category: 'Seni & Alam', frameStyle: 'mega-mendung-frame', frameFinish: 'sapphire-metallic', frameTexture: 'none', frameWidth: 22, frameInset: 38, frameRadius: 0, frameGlow: 24, frameGlowColor: '#93c5fd', frameSheen: 46, frameShadow: 40, frameOrnaments: true, accentColor: '#1e3a8a', secondaryColor: '#38bdf8', frameColor3: '#dbeafe' },
  { id: 'botanical-sage-art', label: 'Sulur Daun Eucalyptus', category: 'Seni & Alam', frameStyle: 'botanical-vine', frameFinish: 'emerald-metallic', frameTexture: 'none', frameWidth: 18, frameInset: 40, frameRadius: 0, frameGlow: 16, frameGlowColor: '#bbf7d0', frameSheen: 32, frameShadow: 28, frameOrnaments: true, accentColor: '#3f6212', secondaryColor: '#84a98c', frameColor3: '#d9f99d' },
  { id: 'floral-sakura-art', label: 'Taman Bunga Sakura', category: 'Seni & Alam', frameStyle: 'floral-corner', frameFinish: 'rose-gold', frameTexture: 'dotted', frameWidth: 16, frameInset: 40, frameRadius: 6, frameGlow: 24, frameGlowColor: '#fecdd3', frameSheen: 42, frameShadow: 28, frameOrnaments: true, accentColor: '#be185d', secondaryColor: '#f472b6', frameColor3: '#fce7f3' },
  { id: 'tropical-canopy-art', label: 'Kanopi Daun Tropis', category: 'Seni & Alam', frameStyle: 'tropical-canopy', frameFinish: 'emerald-metallic', frameTexture: 'none', frameWidth: 18, frameInset: 40, frameRadius: 0, frameGlow: 18, frameGlowColor: '#86efac', frameSheen: 30, frameShadow: 34, frameOrnaments: true, accentColor: '#166534', secondaryColor: '#ca8a04', frameColor3: '#bbf7d0' },
  { id: 'watercolor-art', label: 'Sapuan Cat Air', category: 'Seni & Alam', frameStyle: 'watercolor-brush', frameFinish: 'sapphire-metallic', frameTexture: 'none', frameWidth: 18, frameInset: 40, frameRadius: 8, frameGlow: 20, frameGlowColor: '#bae6fd', frameSheen: 32, frameShadow: 24, frameOrnaments: false, accentColor: '#0284c7', secondaryColor: '#d97706', frameColor3: '#bae6fd' },
  { id: 'stained-glass-art', label: 'Mozaik Kaca Patri', category: 'Seni & Alam', frameStyle: 'stained-glass-frame', frameFinish: 'gold-metallic', frameTexture: 'none', frameWidth: 24, frameInset: 36, frameRadius: 0, frameGlow: 26, frameGlowColor: '#fef08a', frameSheen: 54, frameShadow: 48, frameOrnaments: true, accentColor: '#0f766e', secondaryColor: '#f59e0b', frameColor3: '#be123c' },
  { id: 'mihrab-arch-art', label: 'Kubah Mihrab Emas', category: 'Seni & Alam', frameStyle: 'islamic-mihrab', frameFinish: 'gold-metallic', frameTexture: 'engraved', frameWidth: 22, frameInset: 38, frameRadius: 0, frameGlow: 32, frameGlowColor: '#fde68a', frameSheen: 56, frameShadow: 46, frameOrnaments: true, accentColor: '#065f46', secondaryColor: '#d97706', frameColor3: '#fef08a' },

  // HANGAT & PRO EDITORIAL (20 preset baru eksklusif)
  { id: 'warm-arch-gallery', label: 'Galeri Lengkungan Emas', category: 'Hangat & Pro', frameStyle: 'arch-gallery-frame', frameFinish: 'satin-champagne', frameTexture: 'double-fillet', frameWidth: 22, frameInset: 36, frameRadius: 0, frameGlow: 24, frameGlowColor: '#fef08a', frameSheen: 48, frameShadow: 36, frameOrnaments: true, accentColor: '#6b3410', secondaryColor: '#d97706', frameColor3: '#fde68a' },
  { id: 'warm-parchment-wax', label: 'Perkamen Segel Lilin', category: 'Hangat & Pro', frameStyle: 'warm-parchment-seal', frameFinish: 'amber-honey', frameTexture: 'linen-hatch', frameWidth: 20, frameInset: 38, frameRadius: 14, frameGlow: 20, frameGlowColor: '#fde68a', frameSheen: 38, frameShadow: 34, frameOrnaments: true, accentColor: '#78350f', secondaryColor: '#c99b49', frameColor3: '#fef3c7' },
  { id: 'warm-editorial-asym', label: 'Editorial Asimetris Pro', category: 'Hangat & Pro', frameStyle: 'editorial-asymmetric-ribbon', frameFinish: 'midnight-sapphire', frameTexture: 'brushed', frameWidth: 18, frameInset: 38, frameRadius: 0, frameGlow: 18, frameGlowColor: '#f3e5c8', frameSheen: 42, frameShadow: 32, frameOrnaments: false, accentColor: '#1e3a5f', secondaryColor: '#c8923b', frameColor3: '#f3e5c8' },
  { id: 'warm-botanical-olive', label: 'Botani Zaitun Hangat', category: 'Hangat & Pro', frameStyle: 'botanical-arch-wreath', frameFinish: 'gold-champagne', frameTexture: 'linen-hatch', frameWidth: 18, frameInset: 38, frameRadius: 10, frameGlow: 18, frameGlowColor: '#dce8d5', frameSheen: 34, frameShadow: 28, frameOrnaments: true, accentColor: '#2f5233', secondaryColor: '#b88a36', frameColor3: '#dce8d5' },
  { id: 'warm-art-nouveau', label: 'Art Nouveau Emas Seni', category: 'Hangat & Pro', frameStyle: 'art-nouveau-whiplash', frameFinish: 'sogan-bronze', frameTexture: 'engraved', frameWidth: 20, frameInset: 38, frameRadius: 0, frameGlow: 26, frameGlowColor: '#fde68a', frameSheen: 50, frameShadow: 42, frameOrnaments: true, accentColor: '#5c3d2e', secondaryColor: '#d97706', frameColor3: '#f5e6ca' },
  { id: 'warm-terracotta-tile', label: 'Mozaik Terakota Hangat', category: 'Hangat & Pro', frameStyle: 'mosaic-tile-terracotta', frameFinish: 'warm-terracotta', frameTexture: 'batik-engrave', frameWidth: 22, frameInset: 36, frameRadius: 0, frameGlow: 20, frameGlowColor: '#fed7aa', frameSheen: 38, frameShadow: 38, frameOrnaments: true, accentColor: '#9a3412', secondaryColor: '#d97706', frameColor3: '#fed7aa' },
  { id: 'warm-bookmark-royal', label: 'Pita Pembatas Mahkota', category: 'Hangat & Pro', frameStyle: 'ribbon-bookmark-crest', frameFinish: 'gold-metallic', frameTexture: 'double-fillet', frameWidth: 20, frameInset: 38, frameRadius: 0, frameGlow: 26, frameGlowColor: '#fef08a', frameSheen: 52, frameShadow: 40, frameOrnaments: true, accentColor: '#7c1d32', secondaryColor: '#d97706', frameColor3: '#f7d9df' },
  { id: 'warm-celestial-gold', label: 'Cakrawala Bintang Emas', category: 'Hangat & Pro', frameStyle: 'celestial-arc-luxury', frameFinish: 'satin-champagne', frameTexture: 'pearl-border', frameWidth: 18, frameInset: 38, frameRadius: 0, frameGlow: 28, frameGlowColor: '#fef08a', frameSheen: 54, frameShadow: 34, frameOrnaments: true, accentColor: '#2e2a5b', secondaryColor: '#d9822b', frameColor3: '#f8d5a8' },
  { id: 'warm-songket-linen', label: 'Tenun Songket Emas', category: 'Hangat & Pro', frameStyle: 'woven-linen-border', frameFinish: 'sogan-bronze', frameTexture: 'songket-weave', frameWidth: 24, frameInset: 36, frameRadius: 0, frameGlow: 22, frameGlowColor: '#fde68a', frameSheen: 46, frameShadow: 44, frameOrnaments: true, accentColor: '#6b3410', secondaryColor: '#eab308', frameColor3: '#fef3c7' },
  { id: 'warm-sunset-waves', label: 'Gelombang Senja Berlapis', category: 'Hangat & Pro', frameStyle: 'layered-wave-sunset', frameFinish: 'warm-terracotta', frameTexture: 'aurora-sheen', frameWidth: 18, frameInset: 38, frameRadius: 0, frameGlow: 24, frameGlowColor: '#fed7aa', frameSheen: 46, frameShadow: 36, frameOrnaments: false, accentColor: '#7c2d12', secondaryColor: '#e08e2b', frameColor3: '#fde4b8' },
  { id: 'warm-pillar-suite', label: 'Pilar Ganda Arsitektur', category: 'Hangat & Pro', frameStyle: 'monogram-pillar-suite', frameFinish: 'bronze-antique', frameTexture: 'fluted-3d', frameWidth: 22, frameInset: 36, frameRadius: 0, frameGlow: 22, frameGlowColor: '#fde68a', frameSheen: 48, frameShadow: 46, frameOrnaments: true, accentColor: '#4a3228', secondaryColor: '#d4a259', frameColor3: '#efe0cc' },
  { id: 'warm-octagram-jewel', label: 'Oktagram Permata Emas', category: 'Hangat & Pro', frameStyle: 'jewel-cut-octagram', frameFinish: 'gold-metallic', frameTexture: 'pearl-border', frameWidth: 22, frameInset: 38, frameRadius: 0, frameGlow: 32, frameGlowColor: '#fef08a', frameSheen: 60, frameShadow: 44, frameOrnaments: true, accentColor: '#6d1d46', secondaryColor: '#d97706', frameColor3: '#fce7f3' },
  { id: 'pro-ribbon-sash', label: 'Selempang Diagonal Royal', category: 'Hangat & Pro', frameStyle: 'ribbon-sash-top', frameFinish: 'midnight-sapphire', frameTexture: 'double-fillet', frameWidth: 18, frameInset: 38, frameRadius: 0, frameGlow: 24, frameGlowColor: '#fef08a', frameSheen: 48, frameShadow: 38, frameOrnaments: false, accentColor: '#0f172a', secondaryColor: '#d97706', frameColor3: '#fef08a' },
  { id: 'pro-split-column', label: 'Pilar Samping Eksekutif', category: 'Hangat & Pro', frameStyle: 'split-column-luxe', frameFinish: 'emerald-metallic', frameTexture: 'brushed', frameWidth: 18, frameInset: 36, frameRadius: 0, frameGlow: 18, frameGlowColor: '#a7f3d0', frameSheen: 42, frameShadow: 36, frameOrnaments: false, accentColor: '#065f46', secondaryColor: '#d97706', frameColor3: '#fef3c7' },
  { id: 'pro-royal-crest-arch', label: 'Kubah Mahkota Istana', category: 'Hangat & Pro', frameStyle: 'royal-crest-arch', frameFinish: 'gold-metallic', frameTexture: 'engraved', frameWidth: 22, frameInset: 38, frameRadius: 0, frameGlow: 30, frameGlowColor: '#fde68a', frameSheen: 56, frameShadow: 46, frameOrnaments: true, accentColor: '#7c1d32', secondaryColor: '#f59e0b', frameColor3: '#fef9c3' },
  { id: 'pro-scallop-baroque', label: 'Kerang Baroque Mutiara', category: 'Hangat & Pro', frameStyle: 'scallop-wave-frame', frameFinish: 'velvet-plum', frameTexture: 'pearl-border', frameWidth: 18, frameInset: 38, frameRadius: 0, frameGlow: 24, frameGlowColor: '#e9d5ff', frameSheen: 48, frameShadow: 38, frameOrnaments: true, accentColor: '#5b21b6', secondaryColor: '#d97706', frameColor3: '#e9d5ff' },
  { id: 'pro-diamond-lattice', label: 'Rantai Berlian Keliling', category: 'Hangat & Pro', frameStyle: 'diamond-lattice-border', frameFinish: 'amber-honey', frameTexture: 'diamond-mesh', frameWidth: 24, frameInset: 36, frameRadius: 0, frameGlow: 28, frameGlowColor: '#fef08a', frameSheen: 56, frameShadow: 44, frameOrnaments: true, accentColor: '#78350f', secondaryColor: '#eab308', frameColor3: '#fef9c3' },
  { id: 'pro-sunburst-deco', label: 'Sinar Matahari Art Deco', category: 'Hangat & Pro', frameStyle: 'sunburst-corner-rays', frameFinish: 'gold-metallic', frameTexture: 'fluted-3d', frameWidth: 20, frameInset: 38, frameRadius: 0, frameGlow: 34, frameGlowColor: '#fde68a', frameSheen: 62, frameShadow: 42, frameOrnaments: true, accentColor: '#1e293b', secondaryColor: '#f59e0b', frameColor3: '#fef08a' },
  { id: 'pro-tazhib-panel', label: 'Panel Tazhib Kaligrafi', category: 'Islami', frameStyle: 'calligraphy-panel-frame', frameFinish: 'emerald-metallic', frameTexture: 'songket-weave', frameWidth: 22, frameInset: 38, frameRadius: 0, frameGlow: 28, frameGlowColor: '#a7f3d0', frameSheen: 52, frameShadow: 44, frameOrnaments: true, accentColor: '#065f46', secondaryColor: '#d97706', frameColor3: '#fef08a' },
  { id: 'pro-floating-matte', label: 'Matte Card Timbul Elegan', category: 'Modern', frameStyle: 'floating-card-matte', frameFinish: 'satin-champagne', frameTexture: 'linen-hatch', frameWidth: 16, frameInset: 42, frameRadius: 14, frameGlow: 16, frameGlowColor: '#fef9c3', frameSheen: 36, frameShadow: 48, frameOrnaments: false, accentColor: '#334155', secondaryColor: '#c8923b', frameColor3: '#f1f5f9' }
]);

export const CERTIFICATE_BG_PATTERNS = Object.freeze([
  { id: 'auto', label: 'Bawaan Template' },
  { id: 'none', label: 'Tanpa Pola' },
  { id: 'guilloche', label: 'Roset Guilloche Klasik' },
  { id: 'islamic-geo', label: 'Geometris Islami' },
  { id: 'sunburst', label: 'Sinar Cahaya Radial' },
  { id: 'dots-luxury', label: 'Titik Halus Minimalis' },
  { id: 'diagonal-lines', label: 'Garis Sutra Diagonal' },
  { id: 'paper-grain', label: 'Serat Kertas Piagam' },
  { id: 'batik-kawung', label: 'Batik Kawung Klasik' },
  { id: 'batik-parang', label: 'Batik Parang Rusak' },
  { id: 'batik-mega-mendung', label: 'Batik Mega Mendung' },
  { id: 'batik-truntum', label: 'Batik Truntum Bintang' },
  { id: 'batik-sekar-jagad', label: 'Batik Sekar Jagad' },
  { id: 'botanical-leaves', label: 'Corak Daun & Botani' },
  { id: 'sakura-floral', label: 'Bunga Sakura / Floral' },
  { id: 'tropical-fern', label: 'Daun Tropis & Pakis' },
  { id: 'watercolor-wash', label: 'Cat Air (Watercolor)' },
  { id: 'stained-mosaic', label: 'Mozaik Kaca Patri' },
  { id: 'constellation', label: 'Rasi Bintang / Konstelasi' },
  { id: 'origami-facets', label: 'Origami Geometris' },
  { id: 'arabesque-wave', label: 'Gelombang Arabesque' },
  { id: 'tenun-songket', label: 'Tenun Songket Nusantara' },
  { id: 'warm-linen-weave', label: 'Anyaman Linen Hangat' },
  { id: 'celestial-arcs', label: 'Busur Cakrawala Halus' },
  { id: 'art-nouveau-fan', label: 'Kipas Art Nouveau Elegan' },
  { id: 'soft-marble', label: 'Marmer Halus Mewah' },
  { id: 'silk-waves', label: 'Sutra Gelombang Halus' },
  { id: 'honeycomb-hex', label: 'Sarang Lebah Heksagon' },
  { id: 'islamic-octagram', label: 'Kisi Bintang 8 Islami' },
  { id: 'lotus-bloom', label: 'Kelopak Teratai Klasik' }
]);

export const CERTIFICATE_BG_PRESET_CATEGORIES = Object.freeze([
  'Semua',
  'Hangat & Krem',
  'Pastel & Botani',
  'Batik & Klasik',
  'Modern & Cerah',
  'VIP Gelap'
]);

export const CERTIFICATE_BG_PRESETS = Object.freeze([
  // HANGAT & KREM (8)
  { id: 'ivory-classic', label: 'Krem Gading', category: 'Hangat & Krem', bgMode: 'radial', bgColor1: '#fffdf7', bgColor2: '#fef3c7', bgColor3: '#fde68a', bgAngle: 135, bgLightGlow: 35, bgLightColor: '#ffffff', bgShimmer: 18, bgVignette: 12, bgPattern: 'guilloche' },
  { id: 'champagne-gold', label: 'Emas Sampanye', category: 'Hangat & Krem', bgMode: 'silk', bgColor1: '#fef9c3', bgColor2: '#fde68a', bgColor3: '#fffbeb', bgAngle: 125, bgLightGlow: 45, bgLightColor: '#fffbeb', bgShimmer: 42, bgVignette: 18, bgPattern: 'sunburst' },
  { id: 'warm-linen-honey', label: 'Linen Madu Hangat', category: 'Hangat & Krem', bgMode: 'radial', bgColor1: '#fffef9', bgColor2: '#fef3c7', bgColor3: '#f5e6c8', bgAngle: 130, bgLightGlow: 30, bgLightColor: '#fffdf5', bgShimmer: 16, bgVignette: 12, bgPattern: 'warm-linen-weave' },
  { id: 'sand-walnut-cream', label: 'Pasir Kenari Hangat', category: 'Hangat & Krem', bgMode: 'linear', bgColor1: '#fdfbf5', bgColor2: '#f6efe0', bgColor3: '#e9d8bc', bgAngle: 135, bgLightGlow: 28, bgLightColor: '#ffffff', bgShimmer: 14, bgVignette: 14, bgPattern: 'paper-grain' },
  { id: 'apricot-silk-warm', label: 'Aprikot Sutra Lembut', category: 'Hangat & Krem', bgMode: 'aurora', bgColor1: '#fffcf8', bgColor2: '#ffedd5', bgColor3: '#fde68a', bgAngle: 140, bgLightGlow: 32, bgLightColor: '#fff7ed', bgShimmer: 20, bgVignette: 10, bgPattern: 'silk-waves' },
  { id: 'terracotta-cream', label: 'Terakota Gading', category: 'Hangat & Krem', bgMode: 'radial', bgColor1: '#fffcf7', bgColor2: '#ffedd5', bgColor3: '#fed7aa', bgAngle: 135, bgLightGlow: 28, bgLightColor: '#ffffff', bgShimmer: 18, bgVignette: 14, bgPattern: 'art-nouveau-fan' },
  { id: 'mocha-latte-cream', label: 'Moka Latte Elegan', category: 'Hangat & Krem', bgMode: 'linear', bgColor1: '#fdfaf6', bgColor2: '#f4ece2', bgColor3: '#e7d5bc', bgAngle: 145, bgLightGlow: 26, bgLightColor: '#fffbeb', bgShimmer: 16, bgVignette: 14, bgPattern: 'celestial-arcs' },
  { id: 'wheat-gold-parchment', label: 'Perkamen Gandum', category: 'Hangat & Krem', bgMode: 'radial', bgColor1: '#fefef7', bgColor2: '#f7efd2', bgColor3: '#eedba4', bgAngle: 135, bgLightGlow: 32, bgLightColor: '#ffffff', bgShimmer: 20, bgVignette: 16, bgPattern: 'paper-grain' },

  // PASTEL & BOTANI (6)
  { id: 'mint-alhawari', label: 'Zamrud Lembut', category: 'Pastel & Botani', bgMode: 'radial', bgColor1: '#f0fdf4', bgColor2: '#dcfce7', bgColor3: '#fef9c3', bgAngle: 135, bgLightGlow: 32, bgLightColor: '#ffffff', bgShimmer: 20, bgVignette: 12, bgPattern: 'islamic-geo' },
  { id: 'sage-botanical', label: 'Sage Botani Alami', category: 'Pastel & Botani', bgMode: 'radial', bgColor1: '#fcfdf9', bgColor2: '#ecf5e5', bgColor3: '#dce8d5', bgAngle: 135, bgLightGlow: 28, bgLightColor: '#ffffff', bgShimmer: 14, bgVignette: 10, bgPattern: 'botanical-leaves' },
  { id: 'sakura-pastel-blush', label: 'Sakura Mawar Pastel', category: 'Pastel & Botani', bgMode: 'aurora', bgColor1: '#fffdfd', bgColor2: '#fdf2f8', bgColor3: '#fce7f3', bgAngle: 135, bgLightGlow: 30, bgLightColor: '#ffffff', bgShimmer: 22, bgVignette: 8, bgPattern: 'sakura-floral' },
  { id: 'olive-linen-fresh', label: 'Zaitun Linen Segar', category: 'Pastel & Botani', bgMode: 'linear', bgColor1: '#fefef9', bgColor2: '#f5f8ea', bgColor3: '#e7f0ce', bgAngle: 140, bgLightGlow: 26, bgLightColor: '#ffffff', bgShimmer: 14, bgVignette: 10, bgPattern: 'tropical-fern' },
  { id: 'lavender-pearl-soft', label: 'Lavender Mutiara', category: 'Pastel & Botani', bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#f5f3ff', bgColor3: '#ede9fe', bgAngle: 135, bgLightGlow: 30, bgLightColor: '#ffffff', bgShimmer: 18, bgVignette: 8, bgPattern: 'lotus-bloom' },
  { id: 'watercolor-aqua', label: 'Cat Air Aqua Halus', category: 'Pastel & Botani', bgMode: 'aurora', bgColor1: '#ffffff', bgColor2: '#ecfeff', bgColor3: '#f0fdf4', bgAngle: 145, bgLightGlow: 30, bgLightColor: '#ffffff', bgShimmer: 16, bgVignette: 8, bgPattern: 'watercolor-wash' },

  // BATIK & KLASIK (6)
  { id: 'maroon-royal', label: 'Marun Elegan', category: 'Batik & Klasik', bgMode: 'radial', bgColor1: '#fff1f2', bgColor2: '#ffe4e6', bgColor3: '#fef3c7', bgAngle: 135, bgLightGlow: 30, bgLightColor: '#ffffff', bgShimmer: 24, bgVignette: 14, bgPattern: 'paper-grain' },
  { id: 'batik-sogan-classic', label: 'Batik Sogan Keraton', category: 'Batik & Klasik', bgMode: 'radial', bgColor1: '#fdf8ee', bgColor2: '#f5e6c8', bgColor3: '#e5caa0', bgAngle: 135, bgLightGlow: 26, bgLightColor: '#fffbeb', bgShimmer: 16, bgVignette: 16, bgPattern: 'batik-kawung' },
  { id: 'tenun-songket-warm', label: 'Tenun Songket Emas', category: 'Batik & Klasik', bgMode: 'silk', bgColor1: '#fffdf7', bgColor2: '#fef3c7', bgColor3: '#f5e1b8', bgAngle: 135, bgLightGlow: 30, bgLightColor: '#fffbeb', bgShimmer: 24, bgVignette: 14, bgPattern: 'tenun-songket' },
  { id: 'batik-mega-sky', label: 'Mega Mendung Klasik', category: 'Batik & Klasik', bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#eff6ff', bgColor3: '#dbeafe', bgAngle: 135, bgLightGlow: 28, bgLightColor: '#ffffff', bgShimmer: 18, bgVignette: 10, bgPattern: 'batik-mega-mendung' },
  { id: 'sekar-jagad-ivory', label: 'Sekar Jagad Gading', category: 'Batik & Klasik', bgMode: 'radial', bgColor1: '#fffdf8', bgColor2: '#fef3c7', bgColor3: '#fde68a', bgAngle: 135, bgLightGlow: 26, bgLightColor: '#ffffff', bgShimmer: 16, bgVignette: 12, bgPattern: 'batik-sekar-jagad' },
  { id: 'islamic-emerald-silk', label: 'Syahadah Arabesque', category: 'Batik & Klasik', bgMode: 'radial', bgColor1: '#f7fcfb', bgColor2: '#dcfce7', bgColor3: '#fef3c7', bgAngle: 135, bgLightGlow: 30, bgLightColor: '#ffffff', bgShimmer: 20, bgVignette: 12, bgPattern: 'islamic-octagram' },

  // MODERN & CERAH (6)
  { id: 'pearl-white', label: 'Putih Mutiara', category: 'Modern & Cerah', bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#f1f5f9', bgColor3: '#e2e8f0', bgAngle: 135, bgLightGlow: 28, bgLightColor: '#ffffff', bgShimmer: 22, bgVignette: 8, bgPattern: 'diagonal-lines' },
  { id: 'sky-formal', label: 'Biru Langit', category: 'Modern & Cerah', bgMode: 'linear', bgColor1: '#f0f9ff', bgColor2: '#e0f2fe', bgColor3: '#ffffff', bgAngle: 150, bgLightGlow: 38, bgLightColor: '#ffffff', bgShimmer: 24, bgVignette: 10, bgPattern: 'dots-luxury' },
  { id: 'soft-marble-luxury', label: 'Marmer Putih Emas', category: 'Modern & Cerah', bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#f8fafc', bgColor3: '#f1f5f9', bgAngle: 135, bgLightGlow: 26, bgLightColor: '#ffffff', bgShimmer: 20, bgVignette: 8, bgPattern: 'soft-marble' },
  { id: 'ocean-pearl-cyan', label: 'Pirus Samudra Cerah', category: 'Modern & Cerah', bgMode: 'duotone', bgColor1: '#ffffff', bgColor2: '#ecfeff', bgColor3: '#cffafe', bgAngle: 135, bgLightGlow: 30, bgLightColor: '#ffffff', bgShimmer: 20, bgVignette: 8, bgPattern: 'honeycomb-hex' },
  { id: 'rosegold-satin-white', label: 'Putih Rose Satin', category: 'Modern & Cerah', bgMode: 'silk', bgColor1: '#ffffff', bgColor2: '#fff1f2', bgColor3: '#fef9c3', bgAngle: 135, bgLightGlow: 32, bgLightColor: '#ffffff', bgShimmer: 24, bgVignette: 8, bgPattern: 'silk-waves' },
  { id: 'cobalt-clean-pro', label: 'Kobalt Bersih Pro', category: 'Modern & Cerah', bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#eff6ff', bgColor3: '#e0e7ff', bgAngle: 140, bgLightGlow: 28, bgLightColor: '#ffffff', bgShimmer: 18, bgVignette: 8, bgPattern: 'origami-facets' },

  // VIP GELAP (6)
  { id: 'royal-midnight', label: 'Navy Malam VIP', category: 'VIP Gelap', bgMode: 'radial', bgColor1: '#1e3a8a', bgColor2: '#0f172a', bgColor3: '#020617', bgAngle: 135, bgLightGlow: 40, bgLightColor: '#fde68a', bgShimmer: 48, bgVignette: 35, bgPattern: 'sunburst', textColor: '#f8fafc', accentColor: '#f59e0b', secondaryColor: '#fde047' },
  { id: 'obsidian-gold', label: 'Hitam Emas VIP', category: 'VIP Gelap', bgMode: 'silk', bgColor1: '#18181b', bgColor2: '#27272a', bgColor3: '#09090b', bgAngle: 135, bgLightGlow: 36, bgLightColor: '#fef08a', bgShimmer: 55, bgVignette: 42, bgPattern: 'guilloche', textColor: '#fef9c3', accentColor: '#eab308', secondaryColor: '#fef08a' },
  { id: 'espresso-gold-dark', label: 'Espresso Emas VIP', category: 'VIP Gelap', bgMode: 'radial', bgColor1: '#3b2416', bgColor2: '#1f130c', bgColor3: '#0e0805', bgAngle: 135, bgLightGlow: 38, bgLightColor: '#fde68a', bgShimmer: 46, bgVignette: 38, bgPattern: 'tenun-songket', textColor: '#fef9c3', accentColor: '#f59e0b', secondaryColor: '#fde68a' },
  { id: 'emerald-night-vip', label: 'Zamrud Malam VIP', category: 'VIP Gelap', bgMode: 'radial', bgColor1: '#065f46', bgColor2: '#064e3b', bgColor3: '#022c22', bgAngle: 135, bgLightGlow: 36, bgLightColor: '#a7f3d0', bgShimmer: 44, bgVignette: 36, bgPattern: 'islamic-octagram', textColor: '#ecfdf5', accentColor: '#10b981', secondaryColor: '#fde047' },
  { id: 'burgundy-velvet-vip', label: 'Marun Beludru VIP', category: 'VIP Gelap', bgMode: 'radial', bgColor1: '#881337', bgColor2: '#4c0519', bgColor3: '#1f030d', bgAngle: 135, bgLightGlow: 36, bgLightColor: '#fde68a', bgShimmer: 46, bgVignette: 38, bgPattern: 'art-nouveau-fan', textColor: '#fef9c3', accentColor: '#f59e0b', secondaryColor: '#fde047' },
  { id: 'plum-star-vip', label: 'Plum Bintang VIP', category: 'VIP Gelap', bgMode: 'aurora', bgColor1: '#4c1d95', bgColor2: '#2e1065', bgColor3: '#1e1b4b', bgAngle: 135, bgLightGlow: 38, bgLightColor: '#fef08a', bgShimmer: 48, bgVignette: 36, bgPattern: 'constellation', textColor: '#faf5ff', accentColor: '#c084fc', secondaryColor: '#fde047' }
]);

export const CERTIFICATE_CATEGORIES = Object.freeze([
  'Semua',
  'Pendidikan',
  'Peringkat',
  'Keagamaan',
  'Seni & Budaya',
  'Alam & Botani',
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

const CORE_CERTIFICATE_TEMPLATES = [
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

  // ==================== I. BATIK & NUSANTARA (5) ====================
  {
    id: 'batik-kawung-sogan',
    name: 'Batik Kawung Sogan',
    category: 'Seni & Budaya',
    badge: 'Artistik',
    description: 'Pita bingkai batik Nusantara dengan corak latar Kawung sogan cokelat-emas warisan Jawa klasik.',
    accentColor: '#78350f',
    secondaryColor: '#d97706',
    bgColor: '#fdf8ee',
    textColor: '#3b1506',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'emboss',
    frameStyle: 'batik-border', frameFinish: 'bronze-antique', frameTexture: 'engraved', frameWidth: 26, frameInset: 34, frameGlow: 18, frameGlowColor: '#fde68a', frameSheen: 42, frameShadow: 48, frameColor3: '#fef08a', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffdf7', bgColor2: '#f7ebd2', bgColor3: '#ecd7b2', bgLightGlow: 30, bgPattern: 'batik-kawung', bgPatternOpacity: 16,
    sampleTitle: 'PIAGAM SENI & BUDAYA',
    sampleRole: 'PELESTARI BUDAYA'
  },
  {
    id: 'batik-megamendung-cirebon',
    name: 'Mega Mendung Cirebon',
    category: 'Seni & Budaya',
    badge: 'Artistik',
    description: 'Awan Mega Mendung berlapis biru indigo khas Cirebon yang memukau untuk acara budaya & daerah.',
    accentColor: '#1e3a8a',
    secondaryColor: '#0284c7',
    bgColor: '#f0f9ff',
    textColor: '#0f172a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Playfair Display", Georgia, serif',
    titleEffect: 'royal-grad',
    frameStyle: 'mega-mendung-frame', frameFinish: 'sapphire-metallic', frameTexture: 'none', frameWidth: 22, frameInset: 38, frameGlow: 24, frameGlowColor: '#93c5fd', frameSheen: 44, frameShadow: 38, frameColor3: '#bae6fd', frameOrnaments: true,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#e0f2fe', bgColor3: '#f0f9ff', bgAngle: 145, bgLightGlow: 32, bgPattern: 'batik-mega-mendung', bgPatternOpacity: 15,
    sampleTitle: 'SERTIFIKAT FESTIVAL BUDAYA',
    sampleRole: 'PENAMPIL TERBAIK'
  },
  {
    id: 'batik-parang-pendidikan',
    name: 'Batik Parang Akademik',
    category: 'Pendidikan',
    badge: 'Artistik',
    description: 'Corak Batik Parang diagonal navy & pita emas berwibawa untuk sekolah, wisuda & kegiatan resmi dinas.',
    accentColor: '#1e293b',
    secondaryColor: '#d97706',
    bgColor: '#fffdf7',
    textColor: '#0f172a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'batik-border', frameFinish: 'sapphire-metallic', frameTexture: 'engraved', frameWidth: 26, frameInset: 34, frameGlow: 22, frameGlowColor: '#fde68a', frameSheen: 46, frameShadow: 48, frameColor3: '#f59e0b', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef9', bgColor2: '#f1f5f9', bgColor3: '#fef3c7', bgLightGlow: 32, bgPattern: 'batik-parang', bgPatternOpacity: 13,
    sampleTitle: 'SERTIFIKAT PENDIDIKAN',
    sampleRole: 'SISWA BERPRESTASI'
  },
  {
    id: 'batik-truntum-emas',
    name: 'Batik Truntum Emas',
    category: 'Penghargaan',
    badge: 'Artistik',
    description: 'Taburan bunga bintang Batik Truntum merah marun & emas lambang cinta kasih, ketulusan & dedikasi.',
    accentColor: '#7f1d1d',
    secondaryColor: '#eab308',
    bgColor: '#fff8f5',
    textColor: '#450a0a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Playfair Display", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'royal-crest', frameFinish: 'ruby-metallic', frameTexture: 'stitch-gold', frameWidth: 22, frameInset: 40, frameGlow: 26, frameGlowColor: '#fde68a', frameSheen: 50, frameShadow: 46, frameColor3: '#fda4af', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef9', bgColor2: '#ffe4e6', bgColor3: '#fef3c7', bgLightGlow: 30, bgPattern: 'batik-truntum', bgPatternOpacity: 15,
    sampleTitle: 'PIAGAM PENGHARGAAN',
    sampleRole: 'PENGABDIAN MULIA'
  },
  {
    id: 'batik-garut-zamrud',
    name: 'Batik Priangan Zamrud',
    category: 'Keagamaan',
    badge: 'Artistik',
    description: 'Perpaduan corak Batik Kawung hijau zamrud Priangan/Garut & pita emas untuk acara sekolah Islam & pesantren.',
    accentColor: '#065f46',
    secondaryColor: '#d97706',
    bgColor: '#f4fbf6',
    textColor: '#064e3b',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    frameStyle: 'batik-border', frameFinish: 'emerald-metallic', frameTexture: 'engraved', frameWidth: 26, frameInset: 34, frameGlow: 24, frameGlowColor: '#fde68a', frameSheen: 46, frameShadow: 46, frameColor3: '#fef08a', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef8', bgColor2: '#dcfce7', bgColor3: '#fef3c7', bgLightGlow: 30, bgPattern: 'batik-kawung', bgPatternOpacity: 15,
    sampleTitle: 'SYAHADAH & PIAGAM',
    sampleRole: 'SANTRI TELADAN'
  },

  // ==================== J. TANAMAN, BUNGA & BOTANI (6) ====================
  {
    id: 'botani-eucalyptus-pendidikan',
    name: 'Botani Eucalyptus',
    category: 'Alam & Botani',
    badge: 'Estetik',
    description: 'Bingkai sulur daun eucalyptus & latar botani hijau sage lembut yang tenang, bersih & modern.',
    accentColor: '#3f6212',
    secondaryColor: '#6b9080',
    bgColor: '#f7fbf6',
    textColor: '#1a2e05',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    frameStyle: 'botanical-vine', frameFinish: 'emerald-metallic', frameTexture: 'none', frameWidth: 18, frameInset: 40, frameGlow: 16, frameGlowColor: '#bbf7d0', frameSheen: 30, frameShadow: 26, frameColor3: '#d9f99d', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#f0fdf4', bgColor3: '#ecfccb', bgLightGlow: 32, bgPattern: 'botanical-leaves', bgPatternOpacity: 16,
    sampleTitle: 'SERTIFIKAT APRESIASI',
    sampleRole: 'DUTA LITERASI & ALAM'
  },
  {
    id: 'sakura-pastel-apresiasi',
    name: 'Sakura Blossom Seni',
    category: 'Alam & Botani',
    badge: 'Estetik',
    description: 'Taman bunga sakura merah muda pastel di sudut dengan kelopak berjatuhan halus & sentuhan rose gold.',
    accentColor: '#be185d',
    secondaryColor: '#f472b6',
    bgColor: '#fff5f8',
    textColor: '#500724',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Dancing Script", cursive',
    bodyFont: '"Poppins", "Segoe UI", sans-serif',
    titleEffect: 'rose-gold',
    frameStyle: 'floral-corner', frameFinish: 'rose-gold', frameTexture: 'dotted', frameWidth: 16, frameInset: 40, frameRadius: 8, frameGlow: 24, frameGlowColor: '#fecdd3', frameSheen: 42, frameShadow: 28, frameColor3: '#fce7f3', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#fdf2f8', bgColor3: '#fce7f3', bgLightGlow: 34, bgPattern: 'sakura-floral', bgPatternOpacity: 18,
    sampleTitle: 'SERTIFIKAT KARYA SENI',
    sampleRole: 'KREATOR TERBAIK'
  },
  {
    id: 'tropis-pakis-adiwiyata',
    name: 'Adiwiyata Daun Tropis',
    category: 'Alam & Botani',
    badge: 'Estetik',
    description: 'Kanopi daun tropis & pakis rindang di sudut bingkai — cocok untuk program Adiwiyata, Pramuka & pecinta alam.',
    accentColor: '#166534',
    secondaryColor: '#ca8a04',
    bgColor: '#f4fcf6',
    textColor: '#14532d',
    titleFont: '"Montserrat", "Segoe UI", sans-serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Poppins", "Segoe UI", sans-serif',
    rolePillStyle: true,
    frameStyle: 'tropical-canopy', frameFinish: 'emerald-metallic', frameTexture: 'none', frameWidth: 18, frameInset: 40, frameGlow: 18, frameGlowColor: '#86efac', frameSheen: 28, frameShadow: 32, frameColor3: '#bbf7d0', frameOrnaments: true,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#f0fdf4', bgColor3: '#fef9c3', bgAngle: 135, bgLightGlow: 28, bgPattern: 'tropical-fern', bgPatternOpacity: 16,
    sampleTitle: 'PIAGAM ADIWIYATA',
    sampleRole: 'KADER LINGKUNGAN'
  },
  {
    id: 'olive-gold-ranking',
    name: 'Zaitun Emas Peringkat',
    category: 'Peringkat',
    badge: 'Artistik',
    description: 'Sulur daun zaitun zamrud dengan judul foil emas 24K untuk peraih peringkat kelas & siswa berprestasi.',
    accentColor: '#15803d',
    secondaryColor: '#d97706',
    bgColor: '#fffdf7',
    textColor: '#14532d',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'botanical-vine', frameFinish: 'gold-metallic', frameTexture: 'none', frameWidth: 18, frameInset: 40, frameGlow: 26, frameGlowColor: '#fde68a', frameSheen: 46, frameShadow: 34, frameColor3: '#fef08a', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef9', bgColor2: '#f0fdf4', bgColor3: '#fef3c7', bgLightGlow: 34, bgPattern: 'botanical-leaves', bgPatternOpacity: 14,
    sampleTitle: 'PIAGAM PERINGKAT I',
    sampleRole: 'JUARA KELAS TERBAIK'
  },
  {
    id: 'floral-taman-seminar',
    name: 'Taman Bunga Seminar',
    category: 'Seminar',
    badge: 'Estetik',
    description: 'Bouquet bunga artistik berlatar sapuan cat air lembut untuk parenting, seminar guru & webinar edukasi.',
    accentColor: '#6d28d9',
    secondaryColor: '#0d9488',
    bgColor: '#faf5ff',
    textColor: '#2e1065',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Dancing Script", cursive',
    bodyFont: '"Poppins", "Segoe UI", sans-serif',
    frameStyle: 'floral-corner', frameFinish: 'gradient', frameTexture: 'none', frameWidth: 16, frameInset: 40, frameRadius: 8, frameGlow: 20, frameGlowColor: '#ddd6fe', frameSheen: 34, frameShadow: 26, frameColor3: '#99f6e4', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#f5f3ff', bgColor3: '#f0fdfa', bgLightGlow: 32, bgPattern: 'watercolor-wash', bgPatternOpacity: 18,
    sampleTitle: 'SERTIFIKAT PARENTING',
    sampleRole: 'PESERTA & ORANG TUA'
  },
  {
    id: 'botani-musim-gugur',
    name: 'Botani Musim Gugur',
    category: 'Penghargaan',
    badge: 'Estetik',
    description: 'Sulur daun terracotta cokelat hangat di atas kertas serat piagam klasik untuk apresiasi penuh kehangatan.',
    accentColor: '#9a3412',
    secondaryColor: '#d97706',
    bgColor: '#fffaf0',
    textColor: '#431407',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    frameStyle: 'botanical-vine', frameFinish: 'royal-copper', frameTexture: 'none', frameWidth: 18, frameInset: 40, frameGlow: 18, frameGlowColor: '#fed7aa', frameSheen: 34, frameShadow: 32, frameColor3: '#fde68a', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffdf7', bgColor2: '#ffedd5', bgColor3: '#fef3c7', bgLightGlow: 28, bgPattern: 'paper-grain', bgPatternOpacity: 12,
    sampleTitle: 'PIAGAM TERIMA KASIH',
    sampleRole: 'MITRA & DONATUR'
  },

  // ==================== K. KARYA SENI UNIK & ARSITEKTUR (8) ====================
  {
    id: 'watercolor-biru-pelatihan',
    name: 'Cat Air Biru Langit',
    category: 'Pelatihan',
    badge: 'Artistik',
    description: 'Bingkai sapuan cat air cerulean & garis emas tipis penuh nuansa segar artistik.',
    accentColor: '#0284c7',
    secondaryColor: '#d97706',
    bgColor: '#f8fdff',
    textColor: '#0c4a6e',
    titleFont: '"Poppins", "Segoe UI", sans-serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Montserrat", "Segoe UI", sans-serif',
    frameStyle: 'watercolor-brush', frameFinish: 'sapphire-metallic', frameTexture: 'none', frameWidth: 18, frameInset: 40, frameRadius: 8, frameGlow: 18, frameGlowColor: '#bae6fd', frameSheen: 28, frameShadow: 22, frameColor3: '#7dd3fc', frameOrnaments: false,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#e0f2fe', bgColor3: '#ffffff', bgAngle: 140, bgLightGlow: 30, bgPattern: 'watercolor-wash', bgPatternOpacity: 20,
    sampleTitle: 'SERTIFIKAT PELATIHAN',
    sampleRole: 'PESERTA KREATIF'
  },
  {
    id: 'watercolor-senja-kreatif',
    name: 'Cat Air Senja Estetik',
    category: 'Seni & Budaya',
    badge: 'Artistik',
    description: 'Palet senja peach, koral & emas dengan sapuan kuas lembut untuk lomba melukis, puisi & seni.',
    accentColor: '#c2410c',
    secondaryColor: '#ec4899',
    bgColor: '#fff7ed',
    textColor: '#7c2d12',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Dancing Script", cursive',
    bodyFont: '"Poppins", "Segoe UI", sans-serif',
    frameStyle: 'watercolor-brush', frameFinish: 'rose-gold', frameTexture: 'none', frameWidth: 18, frameInset: 40, frameRadius: 8, frameGlow: 20, frameGlowColor: '#fed7aa', frameSheen: 36, frameShadow: 24, frameColor3: '#fde68a', frameOrnaments: false,
    bgMode: 'linear', bgColor1: '#fffbeb', bgColor2: '#ffedd5', bgColor3: '#fce7f3', bgAngle: 135, bgLightGlow: 32, bgPattern: 'watercolor-wash', bgPatternOpacity: 22,
    sampleTitle: 'PIAGAM APRESIASI SENI',
    sampleRole: 'KARYA TERINDAH'
  },
  {
    id: 'mozaik-kaca-nusantara',
    name: 'Mozaik Kaca Patri',
    category: 'Seni & Budaya',
    badge: 'Artistik',
    description: 'Bingkai mozaik permata kaca patri berwarna teal, rubi & emas berkilau penuh nilai seni tinggi.',
    accentColor: '#0f766e',
    secondaryColor: '#f59e0b',
    bgColor: '#fffef9',
    textColor: '#0f172a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    frameStyle: 'stained-glass-frame', frameFinish: 'gold-metallic', frameTexture: 'none', frameWidth: 24, frameInset: 36, frameGlow: 26, frameGlowColor: '#fef08a', frameSheen: 54, frameShadow: 48, frameColor3: '#be123c', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#f0fdfa', bgColor3: '#fef3c7', bgLightGlow: 32, bgPattern: 'stained-mosaic', bgPatternOpacity: 13,
    sampleTitle: 'SERTIFIKAT PAMERAN SENI',
    sampleRole: 'SENIMAN MUDA'
  },
  {
    id: 'naskah-kuno-pendidikan',
    name: 'Naskah Gulungan Klasik',
    category: 'Pendidikan',
    badge: 'Artistik',
    description: 'Bingkai gulungan perkamen kuno bernuansa sejarah & sastra untuk literasi, sejarah & penghargaan bahasa.',
    accentColor: '#78350f',
    secondaryColor: '#b45309',
    bgColor: '#f6eedc',
    textColor: '#3b1d0c',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Cormorant Garamond", Georgia, serif',
    bodyFont: '"Georgia", serif',
    titleEffect: 'emboss',
    frameStyle: 'manuscript-scroll', frameFinish: 'bronze-antique', frameTexture: 'none', frameWidth: 20, frameInset: 38, frameGlow: 16, frameGlowColor: '#fde68a', frameSheen: 26, frameShadow: 42, frameColor3: '#d97706', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fdf8eb', bgColor2: '#f3e5c7', bgColor3: '#e5cfab', bgLightGlow: 26, bgVignette: 22, bgPattern: 'paper-grain', bgPatternOpacity: 14,
    sampleTitle: 'PIAGAM LITERASI & SEJARAH',
    sampleRole: 'PENULIS TERBAIK'
  },
  {
    id: 'mihrab-arabesque-emas',
    name: 'Mihrab Arabesque Emas',
    category: 'Keagamaan',
    badge: 'Unggulan',
    description: 'Bingkai kubah mihrab Islami megah berlapis emas 24K & pola gelombang arabesque yang mempesona.',
    accentColor: '#065f46',
    secondaryColor: '#d97706',
    bgColor: '#f8fcf9',
    textColor: '#064e3b',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'islamic-mihrab', frameFinish: 'gold-metallic', frameTexture: 'engraved', frameWidth: 22, frameInset: 38, frameGlow: 32, frameGlowColor: '#fde68a', frameSheen: 56, frameShadow: 46, frameColor3: '#fef08a', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffef8', bgColor2: '#ecfdf5', bgColor3: '#fef3c7', bgLightGlow: 36, bgShimmer: 24, bgPattern: 'arabesque-wave', bgPatternOpacity: 14,
    sampleTitle: 'SYAHADAH KEAGAMAAN',
    sampleRole: 'MUJAWWID TERBAIK'
  },
  {
    id: 'mihrab-malam-quran',
    name: 'Mihrab Malam Al-Quran',
    category: 'Keagamaan',
    badge: 'VIP',
    isDark: true,
    description: 'Kubah mihrab emas di bawah langit rasi bintang malam hijau zamrud gelap untuk Wisuda Akbar Tahfidz.',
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
    frameStyle: 'islamic-mihrab', frameFinish: 'gold-metallic', frameTexture: 'star-studs', frameWidth: 22, frameInset: 38, frameGlow: 44, frameGlowColor: '#fde047', frameSheen: 64, frameShadow: 58, frameColor3: '#fef08a', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#065f46', bgColor2: '#064e3b', bgColor3: '#022c22', bgLightGlow: 38, bgLightColor: '#fde68a', bgShimmer: 44, bgVignette: 38, bgPattern: 'constellation', bgPatternOpacity: 24,
    sampleTitle: 'SYAHADAH WISUDA TAHFIDZ',
    sampleRole: 'HAFIDZ AL-QURAN'
  },
  {
    id: 'origami-pelangi-kompetisi',
    name: 'Origami Seni Modern',
    category: 'Kompetisi',
    badge: 'Artistik',
    description: 'Lipatan origami geometris kontemporer biru, emas & koral untuk lomba kreativitas, desain & inovasi siswa.',
    accentColor: '#1d4ed8',
    secondaryColor: '#f59e0b',
    bgColor: '#ffffff',
    textColor: '#0f172a',
    titleFont: '"Poppins", "Segoe UI", sans-serif',
    nameFont: '"Montserrat", "Segoe UI", sans-serif',
    bodyFont: '"Poppins", "Segoe UI", sans-serif',
    rolePillStyle: true,
    frameStyle: 'origami-corners', frameFinish: 'sapphire-metallic', frameTexture: 'none', frameWidth: 16, frameInset: 38, frameGlow: 16, frameGlowColor: '#93c5fd', frameSheen: 38, frameShadow: 34, frameColor3: '#be123c', frameOrnaments: false,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#f0f9ff', bgColor3: '#fffbeb', bgAngle: 135, bgLightGlow: 26, bgPattern: 'origami-facets', bgPatternOpacity: 14,
    sampleTitle: 'PIAGAM KOMPETISI KREATIF',
    sampleRole: 'INOVATOR TERBAIK'
  },
  {
    id: 'konstelasi-bintang-peringkat',
    name: 'Konstelasi Bintang VIP',
    category: 'Peringkat',
    badge: 'VIP',
    isDark: true,
    description: 'Langit malam indigo bertabur rasi bintang emas berkilau — penghargaan tertinggi untuk bintang prestasi.',
    accentColor: '#6366f1',
    secondaryColor: '#fde047',
    bgColor: '#0c1222',
    textColor: '#fef9c3',
    mutedColor: '#c7d2fe',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Montserrat", "Segoe UI", sans-serif',
    titleEffect: 'gold-foil',
    nameEffect: 'glow',
    frameStyle: 'neon-frame', frameFinish: 'gold-metallic', frameTexture: 'star-studs', frameWidth: 16, frameInset: 40, frameRadius: 12, frameGlow: 62, frameGlowColor: '#fde047', frameSheen: 68, frameShadow: 42, frameColor3: '#ffffff', frameOrnaments: false,
    bgMode: 'radial', bgColor1: '#1e1b4b', bgColor2: '#0f172a', bgColor3: '#020617', bgLightGlow: 36, bgLightColor: '#fde68a', bgShimmer: 50, bgVignette: 38, bgPattern: 'constellation', bgPatternOpacity: 28,
    sampleTitle: 'STAR ACHIEVER AWARD',
    sampleRole: 'PERINGKAT TERBAIK'
  },

  // ==================== L. SPESIALIS PENDIDIKAN, PRAMUKA & LAINNYA (5) ====================
  {
    id: 'batik-pramuka-coklat',
    name: 'Batik Pandu & Pramuka',
    category: 'Kompetisi',
    badge: 'Artistik',
    description: 'Gulungan naskah cokelat pramuka dengan corak Batik Parang lembut untuk kepramukaan & bela negara.',
    accentColor: '#5c2d16',
    secondaryColor: '#d97706',
    bgColor: '#fbf4e6',
    textColor: '#3b1506',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Playfair Display", Georgia, serif',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    rolePillStyle: true,
    frameStyle: 'manuscript-scroll', frameFinish: 'bronze-antique', frameTexture: 'none', frameWidth: 20, frameInset: 38, frameGlow: 16, frameGlowColor: '#fde68a', frameSheen: 30, frameShadow: 42, frameColor3: '#f59e0b', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#fffdf7', bgColor2: '#f5e6c8', bgColor3: '#e7d0a8', bgLightGlow: 28, bgPattern: 'batik-parang', bgPatternOpacity: 13,
    sampleTitle: 'PIAGAM KEPRAMUKAAN',
    sampleRole: 'REGU TERGIAT I'
  },
  {
    id: 'daun-emas-kelulusan',
    name: 'Kelulusan Daun Emas',
    category: 'Pendidikan',
    badge: 'Estetik',
    description: 'Sudut bunga & dedaunan lembut dipadukan judul emas foil untuk kelulusan, PAUD, SMP & SMK.',
    accentColor: '#15803d',
    secondaryColor: '#d97706',
    bgColor: '#fffdf9',
    textColor: '#14532d',
    titleFont: '"Playfair Display", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'floral-corner', frameFinish: 'gold-metallic', frameTexture: 'none', frameWidth: 16, frameInset: 40, frameRadius: 6, frameGlow: 22, frameGlowColor: '#fde68a', frameSheen: 44, frameShadow: 28, frameColor3: '#bbf7d0', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#f0fdf4', bgColor3: '#fef9c3', bgLightGlow: 32, bgPattern: 'botanical-leaves', bgPatternOpacity: 14,
    sampleTitle: 'SERTIFIKAT KELULUSAN',
    sampleRole: 'ALUMNI ANGKATAN 2026'
  },
  {
    id: 'mozaik-ranking-biru',
    name: 'Mozaik Peringkat Safir',
    category: 'Peringkat',
    badge: 'Artistik',
    description: 'Bingkai mozaik kaca biru safir & emas elegan dengan facet origami untuk ranking akademik & olimpiade.',
    accentColor: '#1e3a8a',
    secondaryColor: '#f59e0b',
    bgColor: '#f8fbff',
    textColor: '#0f172a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Alex Brush", "Brush Script MT", cursive',
    bodyFont: '"Montserrat", "Segoe UI", sans-serif',
    titleEffect: 'royal-grad',
    frameStyle: 'stained-glass-frame', frameFinish: 'sapphire-metallic', frameTexture: 'none', frameWidth: 24, frameInset: 36, frameGlow: 24, frameGlowColor: '#93c5fd', frameSheen: 52, frameShadow: 46, frameColor3: '#eab308', frameOrnaments: true,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#eff6ff', bgColor3: '#fefce8', bgAngle: 135, bgLightGlow: 30, bgPattern: 'origami-facets', bgPatternOpacity: 12,
    sampleTitle: 'PIAGAM PERINGKAT',
    sampleRole: 'TOP 3 AKADEMIK'
  },
  {
    id: 'seni-ukir-kaligrafi',
    name: 'Seni Ukir Kaligrafi',
    category: 'Keagamaan',
    badge: 'Artistik',
    description: 'Ukiran Baroque emas berlatar gelombang arabesque zamrud untuk lomba kaligrafi, MTQ & seni Islam.',
    accentColor: '#0f766e',
    secondaryColor: '#b45309',
    bgColor: '#f7fcfb',
    textColor: '#134e4a',
    titleFont: '"Cinzel", Georgia, serif',
    nameFont: '"Great Vibes", "Brush Script MT", cursive',
    bodyFont: '"Cormorant Garamond", Georgia, serif',
    titleEffect: 'gold-foil',
    frameStyle: 'baroque-gold', frameFinish: 'bronze-antique', frameTexture: 'engraved', frameWidth: 22, frameInset: 42, frameGlow: 28, frameGlowColor: '#fde68a', frameSheen: 48, frameShadow: 46, frameColor3: '#fde68a', frameOrnaments: true,
    bgMode: 'radial', bgColor1: '#ffffff', bgColor2: '#ccfbf1', bgColor3: '#fef3c7', bgLightGlow: 32, bgPattern: 'arabesque-wave', bgPatternOpacity: 14,
    sampleTitle: 'PIAGAM SENI KALIGRAFI',
    sampleRole: 'JUARA I KHAT'
  },
  {
    id: 'origami-seminar-edukasi',
    name: 'Origami Edukasi Modern',
    category: 'Seminar',
    badge: 'Artistik',
    description: 'Lipatan origami sudut modern teal-biru bersih untuk seminar pendidikan, pameran karya & forum guru.',
    accentColor: '#0f766e',
    secondaryColor: '#1d4ed8',
    bgColor: '#ffffff',
    textColor: '#0f172a',
    titleFont: '"Poppins", "Segoe UI", sans-serif',
    nameFont: '"Dancing Script", cursive',
    bodyFont: '"Inter", "Segoe UI", sans-serif',
    rolePillStyle: true,
    frameStyle: 'origami-corners', frameFinish: 'emerald-metallic', frameTexture: 'none', frameWidth: 16, frameInset: 38, frameGlow: 16, frameGlowColor: '#99f6e4', frameSheen: 36, frameShadow: 30, frameColor3: '#eab308', frameOrnaments: false,
    bgMode: 'linear', bgColor1: '#ffffff', bgColor2: '#f0fdfa', bgColor3: '#eff6ff', bgAngle: 140, bgLightGlow: 24, bgPattern: 'dots-luxury', bgPatternOpacity: 8,
    sampleTitle: 'SERTIFIKAT FORUM EDUKASI',
    sampleRole: 'PESERTA INSPIRATIF'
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
];

const CURATED_PALETTES = [
  { key: 'navy-gold', label: 'Navy Emas', accent: '#0f172a', secondary: '#d97706', c3: '#fef08a', text: '#0f172a', bg1: '#ffffff', bg2: '#f8fafc', bg3: '#fefce8', finish: 'sapphire-metallic' },
  { key: 'royal-blue', label: 'Biru Royal', accent: '#1d4ed8', secondary: '#eab308', c3: '#93c5fd', text: '#0f172a', bg1: '#ffffff', bg2: '#eff6ff', bg3: '#dbeafe', finish: 'sapphire-metallic' },
  { key: 'sky-cyan', label: 'Biru Pirus', accent: '#0e7490', secondary: '#06b6d4', c3: '#a5f3fc', text: '#083344', bg1: '#ffffff', bg2: '#ecfeff', bg3: '#cffafe', finish: 'gradient' },
  { key: 'emerald-gold', label: 'Zamrud Emas', accent: '#065f46', secondary: '#d97706', c3: '#a7f3d0', text: '#064e3b', bg1: '#fffef9', bg2: '#f0fdf4', bg3: '#fef3c7', finish: 'emerald-metallic' },
  { key: 'forest-sage', label: 'Hijau Sage', accent: '#166534', secondary: '#84a98c', c3: '#d9f99d', text: '#14532d', bg1: '#ffffff', bg2: '#f0fdf4', bg3: '#ecfccb', finish: 'emerald-metallic' },
  { key: 'maroon-gold', label: 'Marun Emas', accent: '#7f1d1d', secondary: '#d97706', c3: '#fda4af', text: '#450a0a', bg1: '#fffdfb', bg2: '#fff1f2', bg3: '#fef3c7', finish: 'ruby-metallic' },
  { key: 'crimson-white', label: 'Merah Putih', accent: '#b91c1c', secondary: '#dc2626', c3: '#fecaca', text: '#450a0a', bg1: '#ffffff', bg2: '#fef2f2', bg3: '#ffffff', finish: 'ruby-metallic' },
  { key: 'gold-ivory', label: 'Emas Gading', accent: '#92400e', secondary: '#f59e0b', c3: '#fef9c3', text: '#431407', bg1: '#fffef9', bg2: '#fef3c7', bg3: '#fde68a', finish: 'gold-metallic' },
  { key: 'bronze-sogan', label: 'Cokelat Sogan', accent: '#78350f', secondary: '#b45309', c3: '#fde68a', text: '#3b1506', bg1: '#fdf8ee', bg2: '#f5e6c8', bg3: '#e7d0a8', finish: 'bronze-antique' },
  { key: 'purple-gold', label: 'Ungu Elegan', accent: '#5b21b6', secondary: '#d97706', c3: '#ddd6fe', text: '#2e1065', bg1: '#ffffff', bg2: '#f5f3ff', bg3: '#fef9c3', finish: 'gradient' },
  { key: 'rose-blush', label: 'Rose Gold', accent: '#9f1239', secondary: '#fb7185', c3: '#ffe4e6', text: '#4c0519', bg1: '#ffffff', bg2: '#fff1f2', bg3: '#ffe4e6', finish: 'rose-gold' },
  { key: 'orange-navy', label: 'Oranye Navy', accent: '#c2410c', secondary: '#1e3a8a', c3: '#fed7aa', text: '#0f172a', bg1: '#ffffff', bg2: '#fff7ed', bg3: '#eff6ff', finish: 'royal-copper' },
  { key: 'teal-amber', label: 'Teal Emas', accent: '#0f766e', secondary: '#eab308', c3: '#99f6e4', text: '#134e4a', bg1: '#ffffff', bg2: '#f0fdfa', bg3: '#fef9c3', finish: 'emerald-metallic' },
  { key: 'slate-silver', label: 'Perak Abu', accent: '#334155', secondary: '#64748b', c3: '#e2e8f0', text: '#0f172a', bg1: '#ffffff', bg2: '#f1f5f9', bg3: '#e2e8f0', finish: 'silver-metallic' },
  { key: 'pastel-kids', label: 'Pastel Ceria', accent: '#0284c7', secondary: '#f59e0b', c3: '#f472b6', text: '#1e293b', bg1: '#fffef8', bg2: '#f0f9ff', bg3: '#fdf2f8', finish: 'gradient' },
  { key: 'obsidian-vip', label: 'Obsidian VIP', accent: '#eab308', secondary: '#fde047', c3: '#fef9c3', text: '#fef9c3', muted: '#d4d4d8', bg1: '#18181b', bg2: '#27272a', bg3: '#09090b', finish: 'obsidian-gold', isDark: true },
  { key: 'midnight-vip', label: 'Midnight VIP', accent: '#3b82f6', secondary: '#fde047', c3: '#93c5fd', text: '#f8fafc', muted: '#cbd5e1', bg1: '#1e3a8a', bg2: '#0f172a', bg3: '#020617', finish: 'sapphire-metallic', isDark: true },
  { key: 'emerald-vip', label: 'Zamrud Malam', accent: '#10b981', secondary: '#fde047', c3: '#a7f3d0', text: '#fef9c3', muted: '#a7f3d0', bg1: '#065f46', bg2: '#064e3b', bg3: '#022c22', finish: 'emerald-metallic', isDark: true },
  { key: 'indigo-vip', label: 'Indigo Malam', accent: '#6366f1', secondary: '#fef08a', c3: '#c7d2fe', text: '#f8fafc', muted: '#c7d2fe', bg1: '#312e81', bg2: '#1e1b4b', bg3: '#0f172a', finish: 'chrome-mirror', isDark: true },
  { key: 'burgundy-vip', label: 'Marun Malam', accent: '#be123c', secondary: '#fde047', c3: '#fda4af', text: '#fef9c3', muted: '#fecdd3', bg1: '#881337', bg2: '#4c0519', bg3: '#1f030d', finish: 'gold-metallic', isDark: true },
  { key: 'champagne-cream', label: 'Sampanye Gading', accent: '#854d0e', secondary: '#ca8a04', c3: '#fef08a', text: '#422006', bg1: '#fffef9', bg2: '#fefce8', bg3: '#fef9c3', finish: 'gold-champagne' },
  { key: 'cobalt-pearl', label: 'Kobalt Mutiara', accent: '#1e40af', secondary: '#38bdf8', c3: '#bae6fd', text: '#0f172a', bg1: '#ffffff', bg2: '#f0f9ff', bg3: '#e0f2fe', finish: 'sapphire-metallic' },
  { key: 'olive-linen', label: 'Zaitun Linen', accent: '#3f6212', secondary: '#a16207', c3: '#ecfccb', text: '#1a2e05', bg1: '#fefdf7', bg2: '#f7fee7', bg3: '#fef9c3', finish: 'bronze-antique' },
  { key: 'terracotta-batik', label: 'Terakota Batik', accent: '#9a3412', secondary: '#d97706', c3: '#fed7aa', text: '#431407', bg1: '#fffbf5', bg2: '#ffedd5', bg3: '#fef3c7', finish: 'royal-copper' },
  { key: 'amethyst-pearl', label: 'Kecubung Perak', accent: '#6d28d9', secondary: '#a855f7', c3: '#e9d5ff', text: '#2e1065', bg1: '#ffffff', bg2: '#faf5ff', bg3: '#f3e8ff', finish: 'silver-metallic' },
  { key: 'jade-gold', label: 'Giok Emas', accent: '#047857', secondary: '#eab308', c3: '#a7f3d0', text: '#064e3b', bg1: '#ffffff', bg2: '#ecfdf5', bg3: '#fefce8', finish: 'emerald-metallic' },
  { key: 'sakura-ivory', label: 'Sakura Gading', accent: '#be185d', secondary: '#f472b6', c3: '#fbcfe8', text: '#500724', bg1: '#fffdfd', bg2: '#fdf2f8', bg3: '#fce7f3', finish: 'rose-gold' },
  { key: 'ocean-gold', label: 'Samudra Emas', accent: '#0369a1', secondary: '#f59e0b', c3: '#7dd3fc', text: '#0c4a6e', bg1: '#ffffff', bg2: '#f0f9ff', bg3: '#fef3c7', finish: 'sapphire-metallic' },
  { key: 'charcoal-gold', label: 'Grafit Emas', accent: '#27272a', secondary: '#d97706', c3: '#e4e4e7', text: '#18181b', bg1: '#ffffff', bg2: '#f4f4f5', bg3: '#fefce8', finish: 'gold-metallic' },
  { key: 'forest-dark-vip', label: 'Rimba Malam VIP', accent: '#34d399', secondary: '#fcd34d', c3: '#6ee7b7', text: '#ecfdf5', muted: '#a7f3d0', bg1: '#064e3b', bg2: '#022c22', bg3: '#052e16', finish: 'emerald-metallic', isDark: true },
  { key: 'plum-royal-vip', label: 'Plum Mahkota VIP', accent: '#c084fc', secondary: '#fde047', c3: '#e9d5ff', text: '#faf5ff', muted: '#d8b4fe', bg1: '#4c1d95', bg2: '#2e1065', bg3: '#1e1b4b', finish: 'gold-metallic', isDark: true },
  { key: 'teal-deep-vip', label: 'Toska Malam VIP', accent: '#2dd4bf', secondary: '#fde047', c3: '#99f6e4', text: '#f0fdfa', muted: '#99f6e4', bg1: '#115e59', bg2: '#134e4a', bg3: '#042f2e', finish: 'chrome-mirror', isDark: true }
];

const WARM_LUXURY_PALETTES = [
  { key: 'honey-espresso', label: 'Madu & Espresso', accent: '#6b3410', secondary: '#d97706', c3: '#fde68a', text: '#3b1c08', bg1: '#fffdf7', bg2: '#fef3c7', bg3: '#fde68a', finish: 'gold-metallic' },
  { key: 'warm-sand-navy', label: 'Pasir Hangat Navy', accent: '#1e3a5f', secondary: '#c8923b', c3: '#f3e5c8', text: '#162740', bg1: '#fdfbf5', bg2: '#f6efe0', bg3: '#efe3ca', finish: 'gold-champagne' },
  { key: 'ivory-terracotta', label: 'Gading Terakota', accent: '#9a3412', secondary: '#c26d3a', c3: '#fed7aa', text: '#4a1d0b', bg1: '#fffcf7', bg2: '#fff2e6', bg3: '#fde4cc', finish: 'royal-copper' },
  { key: 'champagne-walnut', label: 'Sampanye Kenari', accent: '#5c3d2e', secondary: '#c99b49', c3: '#f5e6ca', text: '#362219', bg1: '#fdfaf4', bg2: '#f7efe1', bg3: '#efe0c4', finish: 'bronze-antique' },
  { key: 'sage-antique-gold', label: 'Sage Emas Antik', accent: '#2f5233', secondary: '#b88a36', c3: '#dce8d5', text: '#1c3320', bg1: '#fcfdf9', bg2: '#f1f6ec', bg3: '#e8efd9', finish: 'gold-champagne' },
  { key: 'parchment-burgundy', label: 'Perkamen Marun', accent: '#7c1d32', secondary: '#c5923e', c3: '#f7d9df', text: '#450d1a', bg1: '#fdf9f5', bg2: '#f9ece8', bg3: '#f5e0c6', finish: 'ruby-metallic' },
  { key: 'apricot-charcoal', label: 'Aprikot Grafit Pro', accent: '#292524', secondary: '#d97742', c3: '#fed7aa', text: '#1c1917', bg1: '#fffcf8', bg2: '#fff5eb', bg3: '#f5ece4', finish: 'royal-copper' },
  { key: 'cedar-amber', label: 'Cedar & Amber', accent: '#78350f', secondary: '#e08e2b', c3: '#fde4b8', text: '#421d08', bg1: '#fffcf5', bg2: '#fef4df', bg3: '#f8e2ba', finish: 'bronze-antique' },
  { key: 'latte-royal-teal', label: 'Latte & Teal Royal', accent: '#115e59', secondary: '#c48b3c', c3: '#ccfbf1', text: '#134e4a', bg1: '#fdfcf8', bg2: '#f3f7f4', bg3: '#f7ead6', finish: 'emerald-metallic' },
  { key: 'pearl-olive-gold', label: 'Mutiara Zaitun', accent: '#4d6126', secondary: '#c4962c', c3: '#e7f0ce', text: '#2a3614', bg1: '#fefef9', bg2: '#f5f8ea', bg3: '#f8efc9', finish: 'gold-metallic' },
  { key: 'sunset-ochre-indigo', label: 'Senja Oker Indigo', accent: '#2e2a5b', secondary: '#d9822b', c3: '#f8d5a8', text: '#1e1b4b', bg1: '#fdfbf7', bg2: '#f5f2fb', bg3: '#fcead2', finish: 'gold-champagne' },
  { key: 'blossom-rose-plum', label: 'Mawar Krem Plum', accent: '#6d1d46', secondary: '#d47c8e', c3: '#fce7f3', text: '#420f29', bg1: '#fffcfd', bg2: '#fdf2f6', bg3: '#faeadb', finish: 'rose-gold' },
  { key: 'mocha-champagne', label: 'Moka Sampanye', accent: '#4a3228', secondary: '#d4a259', c3: '#efe0cc', text: '#2d1d16', bg1: '#fdfaf6', bg2: '#f4ece2', bg3: '#ecddc9', finish: 'gold-champagne' },
  { key: 'wheat-forest', label: 'Gandum & Rimba', accent: '#14532d', secondary: '#ca9a32', c3: '#f3e7b9', text: '#0f3b21', bg1: '#fdfcf6', bg2: '#f2f8ef', bg3: '#f8edc6', finish: 'emerald-metallic' },
  { key: 'warm-coral-midnight', label: 'Koral Hangat Navy', accent: '#172554', secondary: '#e06d53', c3: '#fed7cc', text: '#0f172a', bg1: '#fffdfb', bg2: '#f7f8fc', bg3: '#fdebe4', finish: 'sapphire-metallic' },
  { key: 'espresso-gold-vip', label: 'Espresso Emas VIP', accent: '#f59e0b', secondary: '#fde68a', c3: '#fef3c7', text: '#fef9c3', muted: '#e7d5bc', bg1: '#2b1d14', bg2: '#1c120c', bg3: '#120b07', finish: 'gold-metallic', isDark: true }
];

const ALL_WARM_PRO_FRAMES = [
  'arch-gallery-frame', 'warm-parchment-seal', 'editorial-asymmetric-ribbon', 'botanical-arch-wreath',
  'art-nouveau-whiplash', 'mosaic-tile-terracotta', 'ribbon-bookmark-crest', 'celestial-arc-luxury',
  'woven-linen-border', 'layered-wave-sunset', 'monogram-pillar-suite', 'jewel-cut-octagram',
  'ribbon-sash-top', 'split-column-luxe', 'royal-crest-arch', 'scallop-wave-frame',
  'diamond-lattice-border', 'sunburst-corner-rays', 'double-curve-banner', 'laurel-medallion-frame',
  'calligraphy-panel-frame', 'floating-card-matte', 'gold-arch-pillar', 'vintage-corner-bracket'
];

const WARM_PRO_EDITION_NAMES = [
  'Galeri Hangat', 'Perkamen Emas', 'Editorial Pro', 'Botani Linen', 'Art Nouveau',
  'Mozaik Terakota', 'Pita Mahkota', 'Cakrawala Emas', 'Tenun Songket', 'Senja Berlapis',
  'Pilar Elegan', 'Permata Oktagram', 'Madu Gading', 'Sampanye Kenari', 'Pasir Hangat',
  'Aprikot Sutra', 'Moka Klasik', 'Mutiara Zaitun', 'Krem Royal', 'Cedar Mulia',
  'Latte Zamrud', 'Koral Elegan', 'Gandum Lestari', 'Espresso VIP', 'Studio Kreatif'
];

const CURATED_FONT_SETS = [
  { t: '"Cinzel", Georgia, serif', n: '"Great Vibes", "Brush Script MT", cursive', b: '"Cormorant Garamond", Georgia, serif' },
  { t: '"Playfair Display", Georgia, serif', n: '"Alex Brush", "Brush Script MT", cursive', b: '"Cormorant Garamond", Georgia, serif' },
  { t: '"Montserrat", "Segoe UI", sans-serif', n: '"Great Vibes", "Brush Script MT", cursive', b: '"Poppins", "Segoe UI", sans-serif' },
  { t: '"Poppins", "Segoe UI", sans-serif', n: '"Dancing Script", cursive', b: '"Montserrat", "Segoe UI", sans-serif' },
  { t: '"Cinzel", Georgia, serif', n: '"Playfair Display", Georgia, serif', b: '"Montserrat", "Segoe UI", sans-serif' },
  { t: '"Inter", "Segoe UI", sans-serif', n: '"Montserrat", "Segoe UI", sans-serif', b: '"Inter", "Segoe UI", sans-serif' },
  { t: '"Libre Baskerville", Georgia, serif', n: '"Great Vibes", "Brush Script MT", cursive', b: '"Cormorant Garamond", Georgia, serif' },
  { t: '"Merriweather", Georgia, serif', n: '"Alex Brush", "Brush Script MT", cursive', b: '"Montserrat", "Segoe UI", sans-serif' }
];

const CURATED_CANVA_FRAMES = [
  'diagonal-ribbon-gold', 'hex-corner-cluster', 'curved-wave-split', 'gold-arch-pillar',
  'vintage-corner-bracket', 'multi-pastel-blocks', 'geometric-triangle-mosaic', 'circular-mandala-corner',
  'ribbon-sash-top', 'split-column-luxe', 'royal-crest-arch', 'scallop-wave-frame',
  'diamond-lattice-border', 'sunburst-corner-rays', 'double-curve-banner', 'chevron-band-frame',
  'laurel-medallion-frame', 'calligraphy-panel-frame', 'prism-crystal-edge', 'floating-card-matte',
  'bevel-3d', 'double-3d', 'royal-bevel', 'luxury-ribbon',
  'islamic-ornate', 'baroque-gold', 'art-deco', 'laurel-arch',
  'diamond-corner', 'wave-modern', 'greek-key', 'royal-crest',
  'modern-minimal', 'ribbon-stripe', 'neon-frame', 'batik-border',
  'mega-mendung-frame', 'botanical-vine', 'floral-corner', 'tropical-canopy',
  'watercolor-brush', 'manuscript-scroll', 'stained-glass-frame', 'islamic-mihrab',
  'origami-corners', 'classic-double',
  'arch-gallery-frame', 'warm-parchment-seal', 'editorial-asymmetric-ribbon', 'botanical-arch-wreath',
  'art-nouveau-whiplash', 'mosaic-tile-terracotta', 'ribbon-bookmark-crest', 'celestial-arc-luxury',
  'woven-linen-border', 'layered-wave-sunset', 'monogram-pillar-suite', 'jewel-cut-octagram'
];

export const FRAME_BLUEPRINT_CATALOG = Object.freeze({
  cornerMotifs: [
    'filigree-scroll', 'stepped-deco', 'bevel-diamond', 'botanical-leaf',
    'lotus-petal', 'hex-cluster', 'diagonal-sash', 'curved-swoosh',
    'bracket-double', 'starburst-fan', 'arabesque-knot', 'origami-fold',
    'pearl-arc', 'ribbon-tail', 'crest-shield', 'wax-rosette',
    'nouveau-drop', 'none'
  ],
  edgeAccents: [
    'double-hairline', 'dotted-bead', 'greek-key-mini', 'wave-crest',
    'side-pillars', 'top-bottom-bars', 'center-medallions', 'dashed-gold',
    'diamond-chain', 'scallop-trim', 'stepped-notch', 'woven-stitch',
    'celestial-dots', 'none'
  ],
  headerCrests: [
    'fleuron-crown', 'arch-halo', 'ribbon-banner', 'diamond-star',
    'laurel-arc', 'crescent-dome', 'geometric-chevron', 'sun-emblem',
    'shield-seal', 'olive-branch', 'crown-medallion', 'none'
  ],
  innerContours: [
    'rect', 'chamfered', 'notched', 'rounded-pill',
    'double-inset', 'arched-top', 'open-sides', 'asymmetric-l',
    'soft-arch-both', 'frame-in-frame'
  ],
  symmetries: ['all-4', 'diag-tl-br', 'diag-tr-bl', 'top-bottom']
});

const CATEGORY_FRAME_POOLS = {
  Pendidikan: [
    'classic-double', 'bevel-3d', 'double-3d', 'gold-arch-pillar', 'split-column-luxe',
    'floating-card-matte', 'laurel-medallion-frame', 'diagonal-ribbon-gold', 'curved-wave-split',
    'royal-crest-arch', 'hex-corner-cluster', 'modern-minimal', 'ribbon-stripe', 'greek-key',
    'laurel-arch', 'royal-bevel', 'ribbon-sash-top', 'double-curve-banner', 'manuscript-scroll', 'vintage-corner-bracket'
  ],
  Peringkat: [
    'sunburst-corner-rays', 'bevel-3d', 'double-3d', 'royal-crest-arch', 'diamond-lattice-border',
    'laurel-medallion-frame', 'ribbon-sash-top', 'diagonal-ribbon-gold', 'royal-crest', 'art-deco',
    'diamond-corner', 'baroque-gold', 'luxury-ribbon', 'neon-frame', 'prism-crystal-edge',
    'circular-mandala-corner', 'royal-bevel', 'gold-arch-pillar', 'chevron-band-frame', 'scallop-wave-frame'
  ],
  Keagamaan: [
    'islamic-mihrab', 'calligraphy-panel-frame', 'islamic-ornate', 'circular-mandala-corner', 'baroque-gold',
    'scallop-wave-frame', 'royal-crest-arch', 'manuscript-scroll', 'gold-arch-pillar', 'double-3d',
    'diamond-lattice-border', 'laurel-medallion-frame', 'vintage-corner-bracket', 'classic-double', 'royal-bevel',
    'bevel-3d', 'ribbon-sash-top', 'floating-card-matte', 'stained-glass-frame', 'botanical-vine'
  ],
  'Seni & Budaya': [
    'batik-border', 'mega-mendung-frame', 'scallop-wave-frame', 'watercolor-brush', 'stained-glass-frame',
    'origami-corners', 'floral-corner', 'manuscript-scroll', 'baroque-gold', 'vintage-corner-bracket',
    'double-curve-banner', 'multi-pastel-blocks', 'circular-mandala-corner', 'prism-crystal-edge', 'art-deco',
    'diamond-lattice-border', 'sunburst-corner-rays', 'ribbon-sash-top', 'curved-wave-split', 'greek-key'
  ],
  'Alam & Botani': [
    'botanical-vine', 'floral-corner', 'tropical-canopy', 'laurel-medallion-frame', 'laurel-arch',
    'watercolor-brush', 'scallop-wave-frame', 'curved-wave-split', 'double-curve-banner', 'floating-card-matte',
    'modern-minimal', 'gold-arch-pillar', 'vintage-corner-bracket', 'multi-pastel-blocks', 'split-column-luxe',
    'origami-corners', 'wave-modern', 'classic-double', 'ribbon-sash-top', 'stained-glass-frame'
  ],
  Penghargaan: [
    'royal-crest-arch', 'bevel-3d', 'double-3d', 'baroque-gold', 'diamond-lattice-border',
    'ribbon-sash-top', 'laurel-medallion-frame', 'luxury-ribbon', 'royal-bevel', 'royal-crest',
    'art-deco', 'sunburst-corner-rays', 'split-column-luxe', 'floating-card-matte', 'diagonal-ribbon-gold',
    'vintage-corner-bracket', 'diamond-corner', 'classic-double', 'greek-key', 'gold-arch-pillar'
  ],
  Kompetisi: [
    'chevron-band-frame', 'prism-crystal-edge', 'geometric-triangle-mosaic', 'hex-corner-cluster', 'diagonal-ribbon-gold',
    'ribbon-sash-top', 'sunburst-corner-rays', 'neon-frame', 'art-deco', 'diamond-corner',
    'wave-modern', 'curved-wave-split', 'double-curve-banner', 'ribbon-stripe', 'split-column-luxe',
    'bevel-3d', 'origami-corners', 'royal-crest', 'diamond-lattice-border', 'luxury-ribbon'
  ],
  Pelatihan: [
    'split-column-luxe', 'floating-card-matte', 'hex-corner-cluster', 'chevron-band-frame', 'modern-minimal',
    'ribbon-stripe', 'curved-wave-split', 'double-curve-banner', 'prism-crystal-edge', 'geometric-triangle-mosaic',
    'gold-arch-pillar', 'diagonal-ribbon-gold', 'classic-double', 'bevel-3d', 'art-deco',
    'wave-modern', 'origami-corners', 'greek-key', 'ribbon-sash-top', 'diamond-lattice-border'
  ],
  Seminar: [
    'double-curve-banner', 'curved-wave-split', 'floating-card-matte', 'split-column-luxe', 'modern-minimal',
    'wave-modern', 'prism-crystal-edge', 'origami-corners', 'hex-corner-cluster', 'chevron-band-frame',
    'ribbon-sash-top', 'ribbon-stripe', 'gold-arch-pillar', 'multi-pastel-blocks', 'watercolor-brush',
    'geometric-triangle-mosaic', 'diagonal-ribbon-gold', 'classic-double', 'scallop-wave-frame', 'laurel-medallion-frame'
  ]
};

const CATEGORY_EDITION_LABELS = {
  Pendidikan: [
    'Akademik Klasik', 'Lencana Pilar', 'Satin Kampus', 'Gading Resmi', 'Safir Modern',
    'Emas Diploma', 'Zamrud Ilmu', 'Perak Cendekia', 'Marun Wisuda', 'Minimalis Bersih',
    'Relief Timbul', 'Naskah Sekolah', 'Mahkota Edukasi', 'Pirus Prestasi', 'Gelombang Biru',
    'Ornamen Klasik', 'Pita Kehormatan', 'Linen Elegan', 'VIP Malam', 'Karya Nusantara'
  ],
  Peringkat: [
    'Mahkota Emas', 'Sinar Juara', 'Berlian VIP', 'Podium Platinum', 'Pita Pemenang',
    'Bintang Kelas', 'Relief 3D Emas', 'Safir Unggul', 'Zamrud Prestasi', 'Obsidian Eksklusif',
    'Perunggu Mulia', 'Art Deco Juara', 'Karangan Salam', 'Kilau Peringkat', 'Marun Kehormatan',
    'Pilar Juara', 'Kristal Top', 'Lencana Bintang', 'Gading Juara', 'Indigo Prestasi'
  ],
  Keagamaan: [
    'Mihrab Zamrud', 'Tazhib Emas', 'Mandala Islami', 'Arabesque Nilam', 'Kubah Gading',
    'Malam Qamar VIP', 'Syahadah Klasik', 'Baroque Hijau', 'Khat Perunggu', 'Cahaya Qurani',
    'Ornamen Bintang', 'Naskah Pesantren', 'Toska Mulia', 'Safir Dakwah', 'Kerang Ukir',
    'Rantai Berlian', 'Pilar Masjid', 'Salam Hikmah', 'Linen Santri', 'Marun Khidmat'
  ],
  'Seni & Budaya': [
    'Batik Kawung', 'Mega Mendung', 'Batik Parang', 'Sogan Keraton', 'Sapuan Cat Air',
    'Kaca Patri', 'Lipatan Origami', 'Kelopak Teratai', 'Ukiran Baroque', 'Gelombang Kerang',
    'Terakota Nusantara', 'Sakura Pastel', 'Mozaik Warna', 'Art Deco Galeri', 'Naskah Sastra',
    'Mandala Seni', 'Pita Panggung', 'Kristal Kreatif', 'Indigo Budaya', 'Gading Tradisi'
  ],
  'Alam & Botani': [
    'Sulur Zaitun', 'Daun Tropis', 'Taman Sakura', 'Botani Linen', 'Rimba Malam VIP',
    'Sapuan Hijau', 'Karangan Daun', 'Eukaliptus Halus', 'Hutan Zamrud', 'Gelombang Air',
    'Taman Pastel', 'Pilar Organik', 'Kerang Alam', 'Giok Lestari', 'Flora Nusantara',
    'Lembah Hijau', 'Bunga Gading', 'Pagi Embun', 'Sinar Mentari', 'Eco Minimalis'
  ],
  Penghargaan: [
    'Mahkota Istana', 'Plakat Emas 3D', 'Selempang Royal', 'Berlian Apresiasi', 'Navy Kehormatan',
    'Obsidian Award', 'Baroque Mulia', 'Karangan Jasa', 'Marun Dedikasi', 'Perak Eksekutif',
    'Pilar Pengabdian', 'Art Deco Prestige', 'Sampanye Elegan', 'Sinar Apresiasi', 'Lencana Mitra',
    'Matte Premium', 'Rose Gold Mulia', 'Grafit Korporat', 'Tembaga Klasik', 'Plum VIP'
  ],
  Kompetisi: [
    'Chevron Dinamis', 'Prisma Juara', 'Heksagon Arena', 'Pita Diagonal', 'Sinar Trofi',
    'Segitiga Sport', 'Neon Turnamen', 'Merah Semangat', 'Biru Kompetisi', 'Obsidian MVP',
    'Gelombang Cepat', 'Berlian Finalis', 'Pilar Lomba', 'Art Deco Arena', 'Origami Taktis',
    'Selempang Emas', 'Lencana Jawara', 'Kobalt Tangguh', 'Oranye Energi', 'Perak Podium'
  ],
  Pelatihan: [
    'Pilar Korporat', 'Matte Eksekutif', 'Heksagon Tech', 'Chevron Kompetensi', 'Minimalis Pro',
    'Pita Samping', 'Gelombang Digital', 'Prisma Inovasi', 'Kobalt Sertifikasi', 'Teal Praktisi',
    'Grafit Modern', 'Gading Diklat', 'Art Deco Bisnis', 'Origami Agile', 'Lengkung Karya',
    'Klasik BNSP', 'Zamrud Vokasi', 'Safir Bootcamp', 'Perak Industri', 'Indigo Expert'
  ],
  Seminar: [
    'Lengkung Modern', 'Gelombang Forum', 'Matte Konferensi', 'Pilar Pembicara', 'Minimalis Panggung',
    'Pirus Webinar', 'Prisma Gagasan', 'Origami Edukasi', 'Heksagon Simposium', 'Chevron Talkshow',
    'Selempang Tamu', 'Pastel Parenting', 'Cat Air Inspirasi', 'Navy Nasional', 'Sampanye Kuliah',
    'Kerang Estetik', 'Karangan Akademia', 'Kobalt Panelis', 'Rose Gold Forum', 'Toska VIP'
  ]
};

const EXTRA_CATEGORY_TOPICS = {
  Pendidikan: [
    ['Sertifikat Hafalan & Adab', 'SERTIFIKAT PENDIDIKAN', 'SISWA TELADAN'],
    ['Piagam Proyek P5 Sekolah', 'PIAGAM PROYEK P5', 'KARYA TERBAIK'],
    ['Sertifikat Praktikum Lab', 'SERTIFIKAT PRAKTIKUM', 'LULUS PRAKTIK'],
    ['Piagam Duta Bahasa Sekolah', 'PIAGAM DUTA BAHASA', 'DUTA BAHASA'],
    ['Sertifikat Studi Tiru', 'SERTIFIKAT STUDI TIRU', 'PESERTA AKTIF'],
    ['Piagam Ketua Kelas Teladan', 'PIAGAM KEPEMIMPINAN', 'KETUA KELAS TERBAIK'],
    ['Sertifikat Program Akselerasi', 'SERTIFIKAT AKSELERASI', 'LULUS UNGGULAN'],
    ['Piagam Perpustakaan Digital', 'PIAGAM LITERASI', 'PEMBACA TERAKTIF'],
    ['Sertifikat Kelas Industri SMK', 'SERTIFIKAT INDUSTRI', 'KOMPETENSI UTAMA'],
    ['Piagam Pelepasan Kelas Akhir', 'PIAGAM PELEPASAN', 'ALUMNI BERPRESTASI'],
    ['Sertifikat Asisten Laboratorium', 'SERTIFIKAT ASISTEN', 'ASISTEN TERBAIK'],
    ['Piagam Siswa Berbudi Pekerti', 'PIAGAM AKHLAK MULIA', 'TELADAN SEKOLAH'],
    ['Sertifikat Bahasa Arab Dasar', 'SERTIFIKAT BAHASA', 'TINGKAT LANJUT'],
    ['Piagam Karya Tulis Ilmiah', 'PIAGAM KTI', 'PENULIS TERBAIK'],
    ['Sertifikat Teaching Factory', 'SERTIFIKAT TEFA', 'PRODUKTIF TERBAIK'],
    ['Piagam Pramuka Garuda', 'PIAGAM PRAMUKA', 'PENGGALANG TELADAN'],
    ['Sertifikat Tutor Sebaya', 'SERTIFIKAT MENTOR', 'TUTOR SEBAYA'],
    ['Piagam Olimpiade Sekolah', 'PIAGAM AKADEMIK', 'PERWAKILAN SEKOLAH'],
    ['Sertifikat Ekskul Jurnalistik', 'SERTIFIKAT JURNALIS', 'REDAKSI MUDA'],
    ['Piagam Kehadiran Sempurna', 'PIAGAM DISIPLIN', 'TANPA ALPA']
  ],
  Peringkat: [
    ['Peringkat 1 Semester Ganjil', 'PIAGAM PERINGKAT I', 'PERINGKAT 1'],
    ['Peringkat 2 Semester Ganjil', 'PIAGAM PERINGKAT II', 'PERINGKAT 2'],
    ['Peringkat 3 Semester Ganjil', 'PIAGAM PERINGKAT III', 'PERINGKAT 3'],
    ['Peringkat 1 Paralel Tingkat', 'PIAGAM JUARA UMUM', 'PERINGKAT 1 PARALEL'],
    ['Peringkat 2 Paralel Tingkat', 'PIAGAM PRESTASI', 'PERINGKAT 2 PARALEL'],
    ['Peringkat 3 Paralel Tingkat', 'PIAGAM PRESTASI', 'PERINGKAT 3 PARALEL'],
    ['Nilai Sempurna 100 Ujian', 'PIAGAM NILAI SEMPURNA', 'SKOR 100'],
    ['Top 5 Prestasi Akademik', 'PIAGAM TOP 5', 'TOP 5 TERBAIK'],
    ['Lulusan Terbaik Angkatan', 'PIAGAM LULUSAN TERBAIK', 'BEST GRADUATE'],
    ['Peringkat 1 Praktik Kejuruan', 'PIAGAM KEJURUAN', 'TERBAIK KOMPETENSI'],
    ['Peringkat 1 Tahfidz & Akademik', 'PIAGAM BINTANG TERPADU', 'JUARA TERPADU'],
    ['Harapan II Akademik Kelas', 'PIAGAM HARAPAN', 'HARAPAN II'],
    ['Harapan III Akademik Kelas', 'PIAGAM HARAPAN', 'HARAPAN III'],
    ['Peringkat Terbaik IPA / Sains', 'PIAGAM SAINS', 'BEST IN SCIENCE'],
    ['Peringkat Terbaik Informatika', 'PIAGAM INFORMATIKA', 'BEST IN CODING'],
    ['Peringkat Terbaik Desain DKV', 'PIAGAM DESAIN', 'BEST IN DESIGN'],
    ['Peringkat Terbaik Akuntansi', 'PIAGAM AKUNTANSI', 'BEST IN ACCOUNTING'],
    ['Peringkat Terbaik Bahasa Arab', 'PIAGAM BAHASA ARAB', 'MUMTAZ BAHASA'],
    ['Siswa Paling Berkembang', 'PIAGAM PROGRESIF', 'MOST IMPROVED'],
    ['Bintang Kehormatan Dekan/Kepsek', 'DEAN LIST AWARD', 'HONOR ROLL']
  ],
  Keagamaan: [
    ['Syahadah Tahfidz 1 Juz', 'SYAHADAH TAHFIDZ', 'HAFAL 1 JUZ'],
    ['Syahadah Tahfidz 3 Juz', 'SYAHADAH TAHFIDZ', 'HAFAL 3 JUZ'],
    ['Syahadah Tahfidz 5 Juz', 'SYAHADAH TAHFIDZ', 'HAFAL 5 JUZ'],
    ['Syahadah Tahfidz 10 Juz', 'SYAHADAH TAHFIDZ', 'HAFAL 10 JUZ'],
    ['Syahadah Tahfidz 30 Juz', 'SYAHADAH KUBRA', 'HAFIDZ 30 JUZ'],
    ['Sertifikat Tahsin Al-Quran', 'SYAHADAH TAHSIN', 'LULUS MUMTAZ'],
    ['Piagam MHQ Cabang Remaja', 'PIAGAM MHQ', 'JUARA I MHQ'],
    ['Piagam Qiraatul Kutub', 'PIAGAM KITAB KUNING', 'JUARA I MQK'],
    ['Sertifikat Manasik Haji Siswa', 'SERTIFIKAT MANASIK', 'PESERTA MANASIK'],
    ['Piagam Kaligrafi Naskhi/Tsuluts', 'PIAGAM KALIGRAFI', 'KARYA TERBAIK'],
    ['Sertifikat Kajian Kitab Akhlak', 'SERTIFIKAT KAJIAN', 'SANTRI AKTIF'],
    ['Piagam Lomba Dai Cilik/Remaja', 'PIAGAM DA\'I MUDA', 'JUARA I DAKWAH'],
    ['Sertifikat Khataman Akbar', 'SYAHADAH KHATAM', 'KHATAM AL-QURAN'],
    ['Piagam Nasyid & Rebana Islami', 'PIAGAM NASYID', 'TIM TERBAIK'],
    ['Sertifikat Mabit & Qiyamullail', 'SERTIFIKAT MABIT', 'PESERTA TERBAIK'],
    ['Piagam Lomba Cerdas Cermat PAI', 'PIAGAM CCI', 'JUARA I PAI'],
    ['Sertifikat Mentoring Islami', 'SERTIFIKAT MENTORING', 'MENTEE TELADAN'],
    ['Piagam Duta Masjid Sekolah', 'PIAGAM REMAJA MASJID', 'TAKMIR MUDA'],
    ['Sertifikat Sanlat Ramadhan', 'SERTIFIKAT SANLAT', 'SANTRI TERBAIK'],
    ['Piagam Musabaqah Syarhil Quran', 'PIAGAM MSQ', 'REGU TERBAIK']
  ],
  'Seni & Budaya': [
    ['Festival Batik Pelajar', 'PIAGAM BATIK', 'DESAINER BATIK MUDA'],
    ['Lomba Tari Kreasi Nusantara', 'PIAGAM TARI KREASI', 'PENARI UNGGULAN'],
    ['Festival Vokal & Solo Song', 'PIAGAM VOKAL', 'PENYANYI TERBAIK'],
    ['Pameran Seni Rupa & Sketsa', 'SERTIFIKAT PAMERAN', 'PERUPA MUDA'],
    ['Lomba Fotografi Budaya', 'PIAGAM FOTOGRAFI', 'FOTO TERBAIK'],
    ['Festival Film Pendek Siswa', 'PIAGAM SINEMA', 'SUTRADARA TERBAIK'],
    ['Lomba Cipta & Baca Puisi', 'PIAGAM SASTRA', 'PENYAIR MUDA'],
    ['Festival Gamelan & Etnik', 'PIAGAM KARAWITAN', 'PENABUH TERBAIK'],
    ['Lomba Komik & Ilustrasi', 'PIAGAM ILUSTRASI', 'ILUSTRATOR TERBAIK'],
    ['Pentas Drama & Monolog', 'PIAGAM TEATER', 'PEMERAN UTAMA'],
    ['Lomba Busana Adat Nusantara', 'PIAGAM BUSANA ADAT', 'PENAMPILAN TERBAIK'],
    ['Workshop Keramik & Patung', 'SERTIFIKAT KRIYA', 'SENIMAN MUDA'],
    ['Festival Paduan Suara Daerah', 'PIAGAM PADUS', 'GOLD MEDAL CHOIR'],
    ['Lomba Menulis Cerpen Pelajar', 'PIAGAM CERPEN', 'PENULIS TERBAIK'],
    ['Pameran Kaligrafi & Ornamen', 'SERTIFIKAT KARYA', 'KARYA PILIHAN'],
    ['Lomba Musik Akustik Sekolah', 'PIAGAM MUSIK', 'BAND TERBAIK'],
    ['Festival Wayang & Dongeng', 'PIAGAM TRADISI', 'PENDONGENG TERBAIK'],
    ['Apresiasi Sanggar Seni', 'PIAGAM SANGGAR', 'PELESTARI BUDAYA'],
    ['Lomba Poster Kebudayaan', 'PIAGAM POSTER', 'VISUAL TERBAIK'],
    ['Festival Desain Motif Kain', 'PIAGAM MOTIF', 'MOTIF TERUNIK']
  ],
  'Alam & Botani': [
    ['Gerakan Sekolah Hijau', 'PIAGAM SEKOLAH HIJAU', 'KADER ADIWIYATA'],
    ['Lomba Taman Kelas Asri', 'PIAGAM TAMAN KELAS', 'KELAS TERASRI'],
    ['Ekspedisi Gunung & Rimba', 'SERTIFIKAT EKSPEDISI', 'TIM PENJELAJAH'],
    ['Pelatihan Hidroponik Modern', 'SERTIFIKAT HIDROPONIK', 'PETANI URBAN'],
    ['Aksi Bersih Sungai & Pantai', 'PIAGAM KONSERVASI', 'RELAWAN LINGKUNGAN'],
    ['Lomba Daur Ulang Kreatif', 'PIAGAM DAUR ULANG', 'INOVASI ECO'],
    ['Festival Flora & Anggrek', 'SERTIFIKAT BOTANI', 'KOLEKTOR TERBAIK'],
    ['Kampanye Nol Sampah Plastik', 'PIAGAM ZERO WASTE', 'DUTA BEBAS PLASTIK'],
    ['Workshop Pembuatan Kompos', 'SERTIFIKAT KOMPOS', 'PRAKTISI ORGANIK'],
    ['Lomba Karya Ilmiah Ekologi', 'PIAGAM EKOLOGI', 'PENELITI ALAM'],
    ['Program Penanaman Mangrove', 'PIAGAM MANGROVE', 'PENJAGA PESISIR'],
    ['Duta Konservasi Satwa', 'PIAGAM SATWA', 'SAHABAT SATWA'],
    ['Pelatihan Urban Farming', 'SERTIFIKAT AGRARIS', 'KREATOR PANGAN'],
    ['Lomba Fotografi Alam Liar', 'PIAGAM ALAM', 'LENSA ALAM TERBAIK'],
    ['Kemah Bakti Pecinta Alam', 'SERTIFIKAT KEMAH', 'PESERTA TANGGUH'],
    ['Apresiasi Kebun Toga Sekolah', 'PIAGAM HERBAL', 'PENGELOLA TOGA'],
    ['Aksi Hemat Listrik & Air', 'PIAGAM ENERGI HIJAU', 'PELOPOR HEMAT'],
    ['Festival Eco-Enzyme Nusantara', 'SERTIFIKAT ECO-ENZYME', 'PESERTA AKTIF'],
    ['Lomba Terrarium & Bonsai', 'PIAGAM BOTANI', 'KARYA TERINDAH'],
    ['Relawan Tanggap Bencana Alam', 'PIAGAM KEMANUSIAAN', 'RELAWAN TANGGUH']
  ],
  Penghargaan: [
    ['Penghargaan Guru Berdedikasi', 'PIAGAM PENGABDIAN', 'GURU TELADAN'],
    ['Apresiasi Wali Kelas Terbaik', 'PIAGAM APRESIASI', 'WALI KELAS FAVORIT'],
    ['Penghargaan Staf TU Terbaik', 'PIAGAM KINERJA', 'STAF BERPRESTASI'],
    ['Apresiasi Mitra DUDI SMK', 'PIAGAM KEMITRAAN', 'MITRA STRATEGIS'],
    ['Penghargaan Donatur & Wakaf', 'PIAGAM TERIMA KASIH', 'DONATUR MULIA'],
    ['Apresiasi Pembina Ekskul', 'PIAGAM PEMBINA', 'PEMBINA INSPIRATIF'],
    ['Penghargaan Masa Bakti 5 Th', 'PIAGAM LOYALITAS', '5 TAHUN MENGABDI'],
    ['Penghargaan Masa Bakti 15 Th', 'PIAGAM LOYALITAS', '15 TAHUN MENGABDI'],
    ['Apresiasi Kepala Lab Terbaik', 'PIAGAM KINERJA', 'PENGELOLA TERBAIK'],
    ['Penghargaan Layanan Prima', 'SERVICE EXCELLENCE', 'PELAYANAN TERBAIK'],
    ['Apresiasi Tim Akreditasi', 'PIAGAM PENGHARGAAN', 'TIM SUKSES'],
    ['Penghargaan Inovator Digital', 'INNOVATION AWARD', 'INOVATOR TERBAIK'],
    ['Apresiasi Pengurus Komite', 'PIAGAM KOMITE', 'PENGURUS TELADAN'],
    ['Penghargaan Kebersihan Unit', 'PIAGAM KEBERSIHAN', 'UNIT TERBERSIH'],
    ['Apresiasi Mentor Magang', 'PIAGAM MENTOR', 'PEMBIMBING TERBAIK'],
    ['Penghargaan Tokoh Pendidikan', 'LIFETIME AWARD', 'TOKOH INSPIRATIF'],
    ['Apresiasi Relawan Kesehatan', 'PIAGAM KESEHATAN', 'RELAWAN TERBAIK'],
    ['Penghargaan Tim Media Sekolah', 'PIAGAM KREATIF', 'TIM MEDIA TERBAIK'],
    ['Apresiasi Penjaga Keamanan', 'PIAGAM DEDIKASI', 'PETUGAS TELADAN'],
    ['Penghargaan Kolaborasi Terbaik', 'PARTNERSHIP AWARD', 'MITRA KOLABORASI']
  ],
  Kompetisi: [
    ['Olimpiade Sains Nasional', 'PIAGAM OSN', 'MEDALI EMAS'],
    ['Lomba Kompetensi Siswa (LKS)', 'PIAGAM LKS', 'JUARA I PROVINSI'],
    ['Turnamen Basket Pelajar', 'PIAGAM BASKET', 'TIM JUARA I'],
    ['Turnamen Bola Voli Antar SMA', 'PIAGAM VOLI', 'JUARA I PUTRA/PUTRI'],
    ['Kejuaraan Pencak Silat', 'PIAGAM PENCAK SILAT', 'JUARA I TANDING'],
    ['Kejuaraan Taekwondo Pelajar', 'PIAGAM TAEKWONDO', 'MEDALI EMAS'],
    ['Lomba Renang & Atletik', 'PIAGAM ATLETIK', 'JUARA I SPRINT'],
    ['Lomba Tenis Meja Sekolah', 'PIAGAM TENIS MEJA', 'JUARA I TUNGGAL'],
    ['Kompetisi Coding & Hackathon', 'HACKATHON AWARD', 'BEST SOLUTION'],
    ['Lomba UI/UX & Web Design', 'PIAGAM DIGITAL', 'DESAIN TERBAIK'],
    ['Lomba Debat Bahasa Inggris', 'DEBATE AWARD', 'BEST SPEAKER'],
    ['Lomba Pidato 3 Bahasa', 'PIAGAM ORASI', 'JUARA I PIDATO'],
    ['Kompetisi Business Plan', 'PIAGAM ENTREPRENEUR', 'IDE BISNIS TERBAIK'],
    ['Lomba Baris Berbaris (LKBB)', 'PIAGAM LKBB', 'DANTON TERBAIK'],
    ['Lomba PMR & Pertolongan', 'PIAGAM JUMBARA', 'REGU TERBAIK'],
    ['Kompetisi Panahan Pelajar', 'PIAGAM PANAHAN', 'JUARA I ARCHERY'],
    ['Lomba Fotografi & Reels', 'PIAGAM KONTEN', 'KONTEN TERBAIK'],
    ['Turnamen Mobile Esports', 'ESPORTS CHAMPION', 'FIRST PLACE'],
    ['Lomba Karya Inovasi Tepat Guna', 'PIAGAM INOVASI', 'JUARA I KARYA'],
    ['Kejuaraan Pramuka Penggalang', 'PIAGAM LOMBA TINGKAT', 'REGU TERGIAT I']
  ],
  Pelatihan: [
    ['Bootcamp Fullstack Web', 'SERTIFIKAT BOOTCAMP', 'LULUS SANGAT BAIK'],
    ['Pelatihan Analisis Data Excel', 'SERTIFIKAT DATA', 'KOMPETEN EXCEL'],
    ['Diklat Manajemen Perkantoran', 'SERTIFIKAT DIKLAT', 'PESERTA 40 JP'],
    ['Workshop Video Editing Pro', 'SERTIFIKAT WORKSHOP', 'EDITOR MUDA'],
    ['Pelatihan Jaringan MikroTik', 'SERTIFIKAT JARINGAN', 'TEKNISI KOMPETEN'],
    ['Diklat Desain Grafis & Brand', 'SERTIFIKAT DESAIN', 'DESAINER KOMPETEN'],
    ['Pelatihan Kewirausahaan Muda', 'SERTIFIKAT BISNIS', 'CALON WIRAUSAHA'],
    ['Bimtek Pembelajaran Mendalam', 'SERTIFIKAT BIMTEK', 'GURU INOVATIF'],
    ['Pelatihan Administrasi Keuangan', 'SERTIFIKAT KEUANGAN', 'LULUS UJI PRAKTIK'],
    ['Workshop Robotika & Arduino', 'SERTIFIKAT ROBOTIKA', 'MAKER KOMPETEN'],
    ['Pelatihan Public Relations', 'SERTIFIKAT KOMUNIKASI', 'KOMUNIKATOR PRO'],
    ['Diklat Keselamatan Kerja (K3)', 'SERTIFIKAT K3', 'PESERTA TERSERTIFIKASI'],
    ['Pelatihan Copywriting & SEO', 'SERTIFIKAT DIGITAL', 'CONTENT STRATEGIST'],
    ['Workshop Animasi 2D & 3D', 'SERTIFIKAT ANIMASI', 'ANIMATOR MUDA'],
    ['Pelatihan Barista & Kuliner', 'SERTIFIKAT KULINER', 'LULUS PRAKTIK'],
    ['Diklat Pengelolaan Perpustakaan', 'SERTIFIKAT DIKLAT', 'PUSTAKAWAN AKTIF'],
    ['Pelatihan Bahasa Inggris Kerja', 'CERTIFICATE OF TRAINING', 'INTERMEDIATE LEVEL'],
    ['Workshop Cloud & DevOps Dasar', 'SERTIFIKAT CLOUD', 'PESERTA AKTIF'],
    ['Pelatihan Manajemen Proyek', 'SERTIFIKAT MANAJEMEN', 'PROJECT LEAD'],
    ['Diklat Jurnalistik & Penyiaran', 'SERTIFIKAT BROADCAST', 'REPORTER MUDA']
  ],
  Seminar: [
    ['Seminar Nasional Pendidikan', 'SERTIFIKAT SEMINAR', 'PESERTA NASIONAL'],
    ['Webinar Transformasi Digital', 'SERTIFIKAT WEBINAR', 'PESERTA AKTIF'],
    ['Symposium Riset & Inovasi', 'SERTIFIKAT SIMPOSIUM', 'PRESENTER'],
    ['Talkshow Kewirausahaan Muda', 'SERTIFIKAT TALKSHOW', 'PESERTA'],
    ['Kuliah Tamu Industri Kreatif', 'SERTIFIKAT KULIAH TAMU', 'MAHASISWA / SISWA'],
    ['Forum Diskusi Kepala Sekolah', 'SERTIFIKAT FORUM', 'DELEGASI RESMI'],
    ['Seminar Keamanan Digital Anak', 'SERTIFIKAT SEMINAR', 'ORANG TUA & GURU'],
    ['Webinar Karier & Persiapan Kerja', 'SERTIFIKAT WEBINAR', 'CALON PROFESIONAL'],
    ['Konferensi Pemuda Nusantara', 'CONFERENCE CERTIFICATE', 'YOUTH DELEGATE'],
    ['Seminar Literasi Keuangan', 'SERTIFIKAT SEMINAR', 'PESERTA AKTIF'],
    ['Talkshow Motivasi & Sukses', 'SERTIFIKAT MOTIVASI', 'PESERTA INSPIRATIF'],
    ['Bedah Kurikulum Merdeka', 'SERTIFIKAT DISEMINASI', 'PENDIDIK AKTIF'],
    ['Seminar Kesehatan Remaja', 'SERTIFIKAT KESEHATAN', 'PESERTA'],
    ['Webinar AI untuk Guru & Siswa', 'SERTIFIKAT WEBINAR AI', 'PESERTA AKTIF'],
    ['Forum Alumni & Jejaring Kerja', 'SERTIFIKAT FORUM', 'PESERTA'],
    ['Seminar Anti Narkoba & Bullying', 'SERTIFIKAT EDUKASI', 'PESERTA'],
    ['Simposium Bahasa & Sastra', 'SERTIFIKAT SIMPOSIUM', 'PEMAKALAH'],
    ['Webinar Beasiswa Dalam/Luar Negeri', 'SERTIFIKAT WEBINAR', 'PEJUANG BEASISWA'],
    ['Talkshow Konten Kreator Positif', 'SERTIFIKAT TALKSHOW', 'KREATOR MUDA'],
    ['Konferensi Pendidikan Islam', 'SERTIFIKAT KONFERENSI', 'PESERTA RESMI']
  ]
};

const CURATED_BG_PATTERNS = [
  'none', 'guilloche', 'islamic-geo', 'sunburst', 'dots-luxury', 'diagonal-lines', 'paper-grain',
  'batik-kawung', 'batik-parang', 'batik-mega-mendung', 'batik-truntum',
  'botanical-leaves', 'sakura-floral', 'tropical-fern', 'watercolor-wash',
  'stained-mosaic', 'constellation', 'origami-facets', 'arabesque-wave',
  'tenun-songket', 'warm-linen-weave', 'celestial-arcs', 'art-nouveau-fan'
];

const CURATED_FRAME_TEXTURES = ['none', 'brushed', 'engraved', 'dotted', 'weave', 'diamond-mesh', 'stitch-gold', 'fluted-3d', 'guilloche-band', 'star-studs'];

const CATEGORY_SPEC_GROUPS = [
  {
    category: 'Pendidikan',
    title: 'SERTIFIKAT PENDIDIKAN',
    names: [
      ['PKL Heksagon Biru', 'SERTIFIKAT PKL', 'LULUS SANGAT BAIK'],
      ['Magang Profesional Navy', 'SERTIFIKAT MAGANG', 'KOMPETEN INDUSTRI'],
      ['Kelulusan Pita Emas', 'SERTIFIKAT KELULUSAN', 'ALUMNI TERBAIK'],
      ['Wisuda Gelombang Safir', 'PIAGAM WISUDA', 'WISUDAWAN TELADAN'],
      ['Literasi Perpustakaan', 'PIAGAM LITERASI', 'DUTA BACA SEKOLAH'],
      ['Pengurus OSIS Resmi', 'SERTIFIKAT KEPENGURUSAN', 'PENGURUS AKTIF'],
      ['PKKMB / MPLS Siswa', 'SERTIFIKAT MPLS', 'PESERTA TERBAIK'],
      ['Ujian Sekolah Klasik', 'PIAGAM PENGHARGAAN', 'NILAI TERTINGGI'],
      ['Siswa Rajin & Disiplin', 'PIAGAM KEDISIPLINAN', 'KEHADIRAN 100%'],
      ['Karya Ilmiah Remaja', 'SERTIFIKAT KIR', 'PENELITI MUDA'],
      ['Ekstrakurikuler Aktif', 'SERTIFIKAT EKSKUL', 'ANGGOTA TELADAN'],
      ['Bimbel & Intensif', 'SERTIFIKAT KELULUSAN', 'PESERTA UNGGULAN'],
      ['Sertifikat PAUD Ceria', 'SERTIFIKAT ANAK HEBAT', 'BINTANG KECIL'],
      ['Kenaikan Kelas Pastel', 'PIAGAM PRESTASI', 'NAIK KELAS TERBAIK'],
      ['Pendidikan Karakter', 'PIAGAM KARAKTER', 'TELADAN PROFIL PANCASILA'],
      ['Kunjungan Industri', 'SERTIFIKAT KUNJUNGAN', 'PESERTA AKTIF']
    ]
  },
  {
    category: 'Peringkat',
    title: 'PIAGAM PERINGKAT',
    names: [
      ['Peringkat 1 Heksagon Emas', 'PIAGAM PERINGKAT I', 'PERINGKAT 1 KELAS'],
      ['Peringkat 2 Gelombang Perak', 'PIAGAM PERINGKAT II', 'PERINGKAT 2 KELAS'],
      ['Peringkat 3 Pilar Perunggu', 'PIAGAM PERINGKAT III', 'PERINGKAT 3 KELAS'],
      ['Juara Umum Gelap VIP', 'JUARA UMUM', 'PERINGKAT 1 PARALEL'],
      ['Top 3 Akademik Navy', 'PIAGAM PRESTASI', 'TOP 3 AKADEMIK'],
      ['Top 10 Paralel Emas', 'PIAGAM PENGHARGAAN', 'TOP 10 TERBAIK'],
      ['Nilai Tertinggi UN/SAS', 'PIAGAM NILAI TERBAIK', 'SKOR TERTINGGI'],
      ['Harapan 1 Klasik', 'PIAGAM JUARA', 'HARAPAN I'],
      ['Bintang Semester Genap', 'BINTANG KELAS', 'SEMESTER GENAP'],
      ['Peraih Beasiswa Prestasi', 'PIAGAM BEASISWA', 'PENERIMA BEASISWA'],
      ['Ranking Jurusan SMK', 'PIAGAM PERINGKAT', 'TERBAIK JURUSAN'],
      ['Juara Kelas Minimalis', 'SERTIFIKAT JUARA', 'JUARA 1 UMUM'],
      ['Peringkat Bahasa Inggris', 'PIAGAM PRESTASI', 'BEST IN ENGLISH'],
      ['Peringkat Matematika', 'PIAGAM PRESTASI', 'BEST IN MATH'],
      ['Best Progress Award', 'PIAGAM KEMAJUAN', 'SISWA TERPROGRESIF'],
      ['Most Outstanding VIP', 'OUTSTANDING STUDENT', 'SISWA PALING BERPRESTASI']
    ]
  },
  {
    category: 'Keagamaan',
    title: 'SYAHADAH & PIAGAM',
    names: [
      ['Tahfidz Mandala Emas', 'SYAHADAH TAHFIDZ', 'HAFAL JUZ 30'],
      ['Tahfidz Hitam Emas VIP', 'SYAHADAH TAHFIDZ', 'MUMTAZ JUZ 29-30'],
      ['Wisuda Al-Quran Zamrud', 'WISUDA AL-QURAN', 'HAFIDZ TERBAIK'],
      ['MTQ Tilawah Al-Quran', 'PIAGAM MTQ', 'QARI / QARIAH TERBAIK'],
      ['Lomba Pidato Islami', 'PIAGAM DA\'I MUDA', 'JUARA I PIDATO'],
      ['Hari Santri Nasional', 'PIAGAM HARI SANTRI', 'SANTRI BERPRESTASI'],
      ['Lomba Adzan Klasik', 'PIAGAM MUSABAQAH', 'JUARA I ADZAN'],
      ['Cerdas Cermat Islam', 'PIAGAM CCI', 'TIM JUARA I'],
      ['Khatam Iqro & BTQ', 'SYAHADAH BTQ', 'LULUS SANGAT BAIK'],
      ['Pesantren Ramadhan', 'SERTIFIKAT RAMADHAN', 'PESERTA TERAKTIF'],
      ['Kultum & Dakwah', 'PIAGAM DAKWAH', 'PENCERAMAH MUDA'],
      ['Hadroh & Marawis', 'PIAGAM SENI ISLAM', 'GRUP TERBAIK'],
      ['Imam & Muadzin Teladan', 'PIAGAM TELADAN', 'MUADZIN SEKOLAH'],
      ['PHBI Maulid Nabi', 'SERTIFIKAT PHBI', 'PESERTA KEGIATAN'],
      ['PHBI Isra Miraj', 'SERTIFIKAT PHBI', 'PANITIA & PESERTA'],
      ['Kader Rohis Terbaik', 'PIAGAM ROHIS', 'AKTIVIS DAKWAH']
    ]
  },
  {
    category: 'Kompetisi',
    title: 'PIAGAM KEJUARAAN',
    names: [
      ['Lomba 17 Agustus Merah', 'PIAGAM HUT RI', 'JUARA I LOMBA'],
      ['Juara Badminton Nasional', 'PIAGAM OLAHRAGA', 'JUARA I BADMINTON'],
      ['Turnamen Futsal Emas', 'PIAGAM FUTSAL', 'TIM JUARA I'],
      ['Olimpiade Matematika', 'PIAGAM OLIMPIADE', 'MEDALI EMAS'],
      ['Olimpiade Fisika VIP', 'PIAGAM OLIMPIADE', 'FINALIS TERBAIK'],
      ['Olimpiade Kimia Hijau', 'PIAGAM OLIMPIADE', 'JUARA II'],
      ['Lomba Desain Poster', 'PIAGAM DESAIN', 'POSTER TERBAIK'],
      ['Lomba Video Kreatif', 'PIAGAM KREATIF', 'SINEMATOGRAFI TERBAIK'],
      ['Cerdas Cermat Malam VIP', 'PIAGAM JUARA', 'JUARA UMUM'],
      ['Lomba Catur Klasik', 'PIAGAM CATUR', 'JUARA I'],
      ['Lomba Paskibra Merah', 'PIAGAM PASKIBRA', 'PASUKAN TERBAIK'],
      ['Lomba Baca Puisi', 'PIAGAM SASTRA', 'PEMBACA TERBAIK'],
      ['Debat Bahasa Indonesia', 'PIAGAM DEBAT', 'PEMBICARA TERBAIK'],
      ['Lomba Mading 3D', 'PIAGAM MADING', 'KARYA TERKREATIF'],
      ['Lomba Robotik & IoT', 'PIAGAM TEKNOLOGI', 'INOVATOR MUDA'],
      ['E-Sport Tournament VIP', 'CHAMPION AWARD', 'MVP TURNAMEN']
    ]
  },
  {
    category: 'Pelatihan',
    title: 'SERTIFIKAT PELATIHAN',
    names: [
      ['Workshop Kewirausahaan', 'SERTIFIKAT WORKSHOP', 'PESERTA AKTIF'],
      ['Pelatihan Jurnalistik', 'SERTIFIKAT DIKLAT', 'JURNALIS MUDA'],
      ['Pelatihan Leadership', 'SERTIFIKAT KEPEMIMPINAN', 'PEMIMPIN MUDA'],
      ['Coding & Web Design', 'SERTIFIKAT BOOTCAMP', 'JUNIOR DEVELOPER'],
      ['Digital Marketing Pro', 'SERTIFIKAT PELATIHAN', 'MARKETER TERSERTIFIKASI'],
      ['Public Speaking Class', 'SERTIFIKAT PELATIHAN', 'PEMBICARA PERCAYA DIRI'],
      ['Bimtek Kurikulum Guru', 'SERTIFIKAT BIMTEK', 'PESERTA 32 JP'],
      ['Pelatihan Desain Canva', 'SERTIFIKAT KREATIF', 'DESAINER PEMULA'],
      ['Pelatihan Keamanan Siber', 'SERTIFIKAT SIBER', 'LULUS PRAKTIK'],
      ['Uji Kompetensi Akuntansi', 'SERTIFIKAT UJIKOM', 'KOMPETEN'],
      ['Uji Kompetensi TKJ/RPL', 'SERTIFIKAT UJIKOM', 'SANGAT KOMPETEN'],
      ['Pelatihan P3K & PMR', 'SERTIFIKAT PMR', 'RELAWAN SIAGA'],
      ['Pelatihan Membatik', 'SERTIFIKAT KETERAMPILAN', 'PENGRAJIN MUDA'],
      ['Kursus Bahasa Asing', 'CERTIFICATE', 'PROFICIENCY LEVEL'],
      ['Pelatihan Fotografi', 'SERTIFIKAT FOTOGRAFI', 'KARYA TERBAIK'],
      ['Sertifikasi AI Produktif', 'SERTIFIKAT AI', 'PRAKTISI AI']
    ]
  },
  {
    category: 'Seminar',
    title: 'SERTIFIKAT SEMINAR',
    names: [
      ['Seminar Nasional Navy', 'SERTIFIKAT SEMINAR', 'PESERTA NASIONAL'],
      ['Narasumber Kehormatan', 'SERTIFIKAT NARASUMBER', 'NARASUMBER UTAMA'],
      ['Pembicara Gelombang Emas', 'SERTIFIKAT PEMBICARA', 'KEYNOTE SPEAKER'],
      ['Moderator Seminar Pro', 'SERTIFIKAT MODERATOR', 'MODERATOR'],
      ['Panitia Pelaksana Resmi', 'SERTIFIKAT PANITIA', 'PANITIA PELAKSANA'],
      ['Webinar Pendidikan Pirus', 'SERTIFIKAT WEBINAR', 'PESERTA AKTIF'],
      ['Seminar Parenting Pastel', 'SERTIFIKAT PARENTING', 'ORANG TUA HEBAT'],
      ['Forum Inovasi Digital', 'SERTIFIKAT FORUM', 'PESERTA INSPIRATIF'],
      ['Kuliah Umum Mahasiswa', 'SERTIFIKAT KULIAH UMUM', 'PESERTA'],
      ['Bedah Buku & Literasi', 'SERTIFIKAT LITERASI', 'APRESIATOR'],
      ['Simposium Guru Kreatif', 'SERTIFIKAT SIMPOSIUM', 'PEMAKALAH'],
      ['Seminar Kesehatan Mental', 'SERTIFIKAT SEMINAR', 'PESERTA'],
      ['Seminar Karir & Alumni', 'SERTIFIKAT KARIR', 'PESERTA'],
      ['Talkshow Seni & Musik', 'SERTIFIKAT TALKSHOW', 'TAMU UNDANGAN'],
      ['Webinar AI Pendidikan', 'SERTIFIKAT WEBINAR', 'PESERTA'],
      ['Konferensi Pemuda VIP', 'CONFERENCE AWARD', 'DELEGASI TERBAIK']
    ]
  },
  {
    category: 'Penghargaan',
    title: 'PIAGAM PENGHARGAAN',
    names: [
      ['Apresiasi Klasik Navy', 'SERTIFIKAT APRESIASI', 'PENGHARGAAN TINGGI'],
      ['Karyawan Terbaik Emas', 'PIAGAM PRESTASI', 'KARYAWAN TERBAIK'],
      ['Guru Inspiratif Zamrud', 'PIAGAM INSPIRASI', 'GURU FAVORIT'],
      ['Relawan Sosial Mulia', 'PIAGAM KEMANUSIAAN', 'RELAWAN TELADAN'],
      ['Sponsor & Mitra Utama', 'PIAGAM KEMITRAAN', 'MITRA TERBAIK'],
      ['Dedikasi 10 Tahun Mengabdi', 'PIAGAM PENGABDIAN', 'MASA BAKTI 10 TAHUN'],
      ['Alumni Berkontribusi', 'PIAGAM ALUMNI', 'KONTRIBUTOR AKTIF'],
      ['Award Klasik Hitam Emas', 'GOLDEN AWARD', 'PRESTASI ISTIMEWA'],
      ['Duta Anti-Bullying', 'PIAGAM DUTA', 'AGEN PERUBAHAN'],
      ['Duta Kebersihan Sekolah', 'PIAGAM APRESIASI', 'PELOPOR KEBERSIHAN'],
      ['Penghargaan Orang Tua', 'PIAGAM TERIMA KASIH', 'DUKUNGAN TERBAIK'],
      ['Sertifikat Partisipasi VIP', 'SERTIFIKAT PARTISIPASI', 'PARTISIPAN AKTIF'],
      ['Apresiasi Pensiun Guru', 'PIAGAM PURNABAKTI', 'TERIMA KASIH & JASA'],
      ['Inovasi Sekolah Terbaik', 'PIAGAM INOVASI', 'TEROBOSAN TERBAIK'],
      ['Penghargaan Komite Emas', 'PIAGAM PENGHARGAAN', 'MITRA PENDIDIKAN']
    ]
  },
  {
    category: 'Seni & Budaya',
    title: 'PIAGAM SENI & BUDAYA',
    names: [
      ['Hari Batik Nasional', 'PIAGAM BATIK', 'PESERTA FESTIVAL'],
      ['Kompetisi Pesona Batik', 'JUARA BATIK', 'JUARA I BATIK'],
      ['Seni Tari Tradisional', 'PIAGAM TARI', 'PENARI TERBAIK'],
      ['Seni Musik & Paduan Suara', 'PIAGAM MUSIK', 'PENAMPIL TERBAIK'],
      ['Pameran Lukis Pastel', 'SERTIFIKAT PAMERAN', 'PELUKIS MUDA'],
      ['Teater & Drama Sekolah', 'PIAGAM TEATER', 'AKTOR TERBAIK'],
      ['Sastra & Musikalisasi', 'PIAGAM SASTRA', 'KARYA TERINDAH'],
      ['Batik Parang Cokelat VIP', 'PIAGAM BUDAYA', 'DUTA BUDAYA'],
      ['Angklung & Karawitan', 'PIAGAM NUSANTARA', 'GRUP TERKOMPAK'],
      ['Seni Kriya & Kerajinan', 'PIAGAM KRIYA', 'PENGRAJIN TERBAIK'],
      ['Kaligrafi Kontemporer', 'PIAGAM KALIGRAFI', 'KARYA EMAS'],
      ['Desain Busana Muslim', 'PIAGAM DESAIN', 'BUSANA TERBAIK'],
      ['Pentas Seni Akhir Tahun', 'SERTIFIKAT PENSI', 'BINTANG PANGGUNG'],
      ['Apresiasi Batik Sogan', 'PIAGAM TRADISI', 'PELESTARI NUSANTARA']
    ]
  },
  {
    category: 'Alam & Botani',
    title: 'PIAGAM ALAM & LINGKUNGAN',
    names: [
      ['Sekolah Adiwiyata Hijau', 'PIAGAM ADIWIYATA', 'SEKOLAH PEDULI ALAM'],
      ['Pecinta Alam & Ekspedisi', 'SERTIFIKAT EKSPEDISI', 'PENJELAJAH MUDA'],
      ['Aksi Tanam 1000 Pohon', 'PIAGAM HIJAU', 'SAHABAT BUMI'],
      ['Bank Sampah Sekolah', 'PIAGAM LINGKUNGAN', 'PIONIR DAUR ULANG'],
      ['Taman Sakura Estetik', 'SERTIFIKAT FLORA', 'KREATOR ALAM'],
      ['Pertanian & Hidroponik', 'SERTIFIKAT ATPH', 'PETANI MILENIAL'],
      ['Botani Zaitun Klasik', 'PIAGAM BOTANI', 'KOLEKTOR FLORA'],
      ['Konservasi Air & Energi', 'PIAGAM HEMAT ENERGI', 'DUTA ENERGI'],
      ['Flora Nusantara Pastel', 'SERTIFIKAT ALAM', 'PESERTA AKTIF'],
      ['Eco-Print & Daun Alami', 'SERTIFIKAT KARYA', 'KARYA RAMAH LINGKUNGAN'],
      ['Kebun Sekolah Terbaik', 'PIAGAM PENGHARGAAN', 'KELAS TERHIJAU'],
      ['Pekan Lingkungan Hidup', 'SERTIFIKAT LH', 'RELAWAN HIJAU'],
      ['Apresiasi Agraris SMK', 'PIAGAM AGRO', 'TARUNA PERTANIAN'],
      ['Ekosistem & Sains Alam', 'SERTIFIKAT RISET', 'PENELITI ALAM']
    ]
  }
];

function buildAllCuratedTemplates() {
  const TARGET_PER_CATEGORY = 100;
  const DESIGN_CATEGORIES = [
    'Pendidikan', 'Peringkat', 'Keagamaan', 'Seni & Budaya', 'Alam & Botani',
    'Penghargaan', 'Kompetisi', 'Pelatihan', 'Seminar'
  ];
  const { cornerMotifs, edgeAccents, headerCrests, innerContours, symmetries } = FRAME_BLUEPRINT_CATALOG;
  const usedShapeSignatures = new Set();
  const usedNames = new Set();

  const allocateUniqueBlueprint = (frameStyle, seed) => {
    const cLen = cornerMotifs.length;
    const eLen = edgeAccents.length;
    const hLen = headerCrests.length;
    const iLen = innerContours.length;
    const sLen = symmetries.length;
    for (let attempt = 0; attempt < 2500; attempt += 1) {
      const k = seed + attempt * 7;
      const cornerMotif = cornerMotifs[(k * 3 + attempt) % cLen];
      const edgeAccent = edgeAccents[(k * 5 + Math.floor(attempt / 3)) % eLen];
      const headerCrest = headerCrests[(k * 7 + Math.floor(attempt / 5)) % hLen];
      const innerContour = innerContours[(k * 11 + Math.floor(attempt / 7)) % iLen];
      const cornerMirror = symmetries[(k * 13 + Math.floor(attempt / 11)) % sLen];
      const sig = `${frameStyle}|${cornerMotif}|${edgeAccent}|${headerCrest}|${innerContour}|${cornerMirror}`;
      if (!usedShapeSignatures.has(sig)) {
        usedShapeSignatures.add(sig);
        return {
          shapeSignature: sig,
          frameBlueprint: { cornerMotif, edgeAccent, headerCrest, innerContour, cornerMirror }
        };
      }
    }
    const fallbackSig = `${frameStyle}|custom-${seed}`;
    usedShapeSignatures.add(fallbackSig);
    return {
      shapeSignature: fallbackSig,
      frameBlueprint: {
        cornerMotif: cornerMotifs[seed % cLen],
        edgeAccent: edgeAccents[(seed * 3) % eLen],
        headerCrest: headerCrests[(seed * 5) % hLen],
        innerContour: innerContours[(seed * 7) % iLen],
        cornerMirror: symmetries[seed % sLen]
      }
    };
  };

  // 1. Daftarkan semua template inti (non-Kustom) sambil memastikan tanda tangan bentuk unik
  const coreNonCustom = CORE_CERTIFICATE_TEMPLATES.slice(0, -1).map((tpl, idx) => {
    const fs = tpl.frameStyle || `auto-${tpl.id}`;
    const sig = `${fs}|core-${tpl.id}|none|none|rect|all-4`;
    usedShapeSignatures.add(sig);
    usedNames.add(tpl.name.toLowerCase());
    return { ...tpl, shapeSignature: sig };
  });
  const customBgTpl = CORE_CERTIFICATE_TEMPLATES[CORE_CERTIFICATE_TEMPLATES.length - 1];

  // Hitung jumlah awal per kategori dari coreNonCustom
  const countByCategory = {};
  for (const cat of DESIGN_CATEGORIES) countByCategory[cat] = 0;
  for (const t of coreNonCustom) {
    if (countByCategory[t.category] !== undefined) countByCategory[t.category] += 1;
  }

  const expanded = [];
  let seq = 0;

  const pushUniqueTemplate = (cat, label, sampleTitle, sampleRole, catIndex, framePool, catOrderIdx) => {
    // Pastikan nama unik 100% di seluruh galeri
    let finalName = label;
    if (usedNames.has(finalName.toLowerCase())) {
      const editions = CATEGORY_EDITION_LABELS[cat] || ['Klasik', 'Modern', 'Elegan', 'Premium'];
      let suffixTry = 0;
      while (usedNames.has(finalName.toLowerCase())) {
        const ed = editions[(catIndex + suffixTry) % editions.length];
        finalName = suffixTry < editions.length ? `${label} · ${ed}` : `${label} · ${ed} ${suffixTry + 1}`;
        suffixTry += 1;
      }
    }
    usedNames.add(finalName.toLowerCase());

    const pal = CURATED_PALETTES[(seq * 5 + catOrderIdx * 7 + catIndex * 3) % CURATED_PALETTES.length];
    const pool = framePool && framePool.length > 0 ? framePool : CURATED_CANVA_FRAMES;
    const frameStyle = pool[(catIndex * 3 + catOrderIdx * 2 + Math.floor(catIndex / pool.length)) % pool.length];
    const { shapeSignature, frameBlueprint } = allocateUniqueBlueprint(frameStyle, seq * 17 + catOrderIdx * 131 + catIndex * 29);

    const bgPattern = CURATED_BG_PATTERNS[(seq * 7 + catIndex * 3 + catOrderIdx) % CURATED_BG_PATTERNS.length];
    const frameTexture = CURATED_FRAME_TEXTURES[(seq * 3 + catIndex + catOrderIdx * 2) % CURATED_FRAME_TEXTURES.length];
    const fSet = CURATED_FONT_SETS[(seq + catIndex * 2 + catOrderIdx) % CURATED_FONT_SETS.length];
    const slug = `${cat.toLowerCase().replace(/[^a-z0-9]+/g, '-')}-${finalName.toLowerCase().replace(/[^a-z0-9]+/g, '-').slice(0, 40)}`;
    const badge = pal.isDark ? 'VIP' : (catIndex % 5 === 0 ? 'Unggulan' : (catIndex % 3 === 0 ? 'Artistik' : (catIndex % 4 === 0 ? 'Estetik' : 'Premium')));

    expanded.push({
      id: `tpl-${slug}-${seq + 1}`,
      name: finalName,
      category: cat,
      badge,
      isDark: Boolean(pal.isDark),
      description: `Bingkai unik ${frameStyle.replace(/-/g, ' ')} + aksen ${frameBlueprint.cornerMotif.replace(/-/g, ' ')} bernuansa ${pal.label} untuk ${cat.toLowerCase()}.`,
      accentColor: pal.accent,
      secondaryColor: pal.secondary,
      bgColor: pal.bg1,
      textColor: pal.text,
      mutedColor: pal.muted,
      titleFont: fSet.t,
      nameFont: fSet.n,
      bodyFont: fSet.b,
      titleEffect: pal.isDark ? 'gold-foil' : (seq % 5 === 0 ? 'gold-foil' : (seq % 7 === 0 ? 'royal-grad' : (seq % 9 === 0 ? 'emboss' : 'none'))),
      nameEffect: pal.isDark ? 'glow' : (seq % 11 === 0 ? 'soft-shadow' : 'none'),
      rolePillStyle: (seq + catIndex) % 3 === 1,
      frameStyle,
      frameBlueprint,
      shapeSignature,
      frameFinish: pal.finish,
      frameTexture,
      frameWidth: ['batik-border', 'bevel-3d', 'double-3d', 'diamond-lattice-border', 'royal-crest-arch'].includes(frameStyle) ? 24 : 18,
      frameInset: 34 + ((catIndex * 3) % 14),
      frameRadius: frameStyle === 'modern-minimal' ? 16 : (frameStyle === 'multi-pastel-blocks' || frameStyle === 'floating-card-matte' ? 12 : 0),
      frameGlow: pal.isDark ? 44 : 18,
      frameGlowColor: pal.secondary,
      frameSheen: pal.isDark ? 64 : 38,
      frameShadow: pal.isDark ? 56 : 34,
      frameColor3: pal.c3,
      frameOrnaments: frameStyle !== 'multi-pastel-blocks' && frameStyle !== 'origami-corners',
      bgMode: (seq + catIndex) % 3 === 0 ? 'radial' : ((seq + catIndex) % 3 === 1 ? 'linear' : 'silk'),
      bgColor1: pal.bg1,
      bgColor2: pal.bg2,
      bgColor3: pal.bg3,
      bgAngle: 105 + ((seq * 15) % 150),
      bgLightGlow: pal.isDark ? 36 : 24,
      bgLightColor: pal.isDark ? '#fde68a' : '#ffffff',
      bgShimmer: pal.isDark ? 42 : (seq % 4 === 0 ? 20 : 10),
      bgVignette: pal.isDark ? 34 : 8,
      bgPattern,
      bgPatternOpacity: pal.isDark ? 18 : 12,
      sampleTitle,
      sampleRole
    });
    seq += 1;
    countByCategory[cat] += 1;
  };

  // 2. Masukkan seluruh entri kurasi pertama dari CATEGORY_SPEC_GROUPS
  CATEGORY_SPEC_GROUPS.forEach((grp, catOrderIdx) => {
    const pool = CATEGORY_FRAME_POOLS[grp.category] || CURATED_CANVA_FRAMES;
    for (let i = 0; i < grp.names.length; i += 1) {
      if (countByCategory[grp.category] >= TARGET_PER_CATEGORY) break;
      const [label, sampleTitle, sampleRole] = grp.names[i];
      pushUniqueTemplate(grp.category, label, sampleTitle, sampleRole, countByCategory[grp.category], pool, catOrderIdx);
    }
  });

  // 3. Lengkapi tiap kategori hingga tepat 100 template unik (9 x 100 = 900 desain unik!)
  DESIGN_CATEGORIES.forEach((cat, catOrderIdx) => {
    const pool = CATEGORY_FRAME_POOLS[cat] || CURATED_CANVA_FRAMES;
    const editions = CATEGORY_EDITION_LABELS[cat] || ['Klasik', 'Modern', 'Elegan', 'Premium'];
    const baseGrp = CATEGORY_SPEC_GROUPS.find(g => g.category === cat);
    const extraTopics = EXTRA_CATEGORY_TOPICS[cat] || [];
    const topicPool = [...extraTopics, ...(baseGrp?.names || [])];

    let topicIdx = 0;
    while (countByCategory[cat] < TARGET_PER_CATEGORY) {
      const [baseTopic, sampleTitle, sampleRole] = topicPool[topicIdx % topicPool.length];
      const round = Math.floor(topicIdx / topicPool.length);
      const edLabel = editions[(topicIdx + round * 5) % editions.length];
      const candidateName = round === 0 && !usedNames.has(baseTopic.toLowerCase())
        ? baseTopic
        : `${baseTopic} · ${edLabel}`;
      pushUniqueTemplate(cat, candidateName, sampleTitle, sampleRole, countByCategory[cat], pool, catOrderIdx);
      topicIdx += 1;
    }
  });

  // 4. TAMBAHAN +100 KOLEKSI PRO HANGAT & KREATIF PER KATEGORI (Total tepat 200 / kategori = 1.800 desain unik!)
  const FINAL_TARGET_PER_CATEGORY = 200;
  const WARM_BG_PATTERNS = [
    'warm-linen-weave', 'tenun-songket', 'celestial-arcs', 'art-nouveau-fan',
    'paper-grain', 'guilloche', 'botanical-leaves', 'batik-kawung',
    'batik-truntum', 'arabesque-wave', 'watercolor-wash', 'sakura-floral',
    'diagonal-lines', 'dots-luxury', 'sunburst', 'none'
  ];

  DESIGN_CATEGORIES.forEach((cat, catOrderIdx) => {
    const baseGrp = CATEGORY_SPEC_GROUPS.find(g => g.category === cat);
    const extraTopics = EXTRA_CATEGORY_TOPICS[cat] || [];
    const topicPool = [...extraTopics, ...(baseGrp?.names || [])];
    const catPool = CATEGORY_FRAME_POOLS[cat] || [];
    // Utamakan 12 gaya bingkai Hangat/Pro baru + kombinasi elegan khusus kategori
    const warmFramePool = [...ALL_WARM_PRO_FRAMES.slice(0, 12), ...catPool.slice(0, 12)];

    let wIdx = 0;
    while (countByCategory[cat] < FINAL_TARGET_PER_CATEGORY) {
      const [baseTopic, sampleTitle, sampleRole] = topicPool[(wIdx * 3 + catOrderIdx) % topicPool.length];
      const warmEd = WARM_PRO_EDITION_NAMES[(wIdx + catOrderIdx * 3) % WARM_PRO_EDITION_NAMES.length];
      let finalName = `${baseTopic} · ${warmEd}`;
      if (usedNames.has(finalName.toLowerCase())) {
        const palHint = WARM_LUXURY_PALETTES[(wIdx * 5 + catOrderIdx * 2) % WARM_LUXURY_PALETTES.length].label;
        finalName = `${baseTopic} · ${warmEd} ${palHint}`;
        let extraN = 2;
        while (usedNames.has(finalName.toLowerCase())) {
          finalName = `${baseTopic} · ${warmEd} Seri ${extraN}`;
          extraN += 1;
        }
      }
      usedNames.add(finalName.toLowerCase());

      const pal = WARM_LUXURY_PALETTES[(wIdx * 3 + catOrderIdx * 5 + Math.floor(wIdx / 16)) % WARM_LUXURY_PALETTES.length];
      const frameStyle = warmFramePool[(wIdx * 5 + catOrderIdx * 3 + Math.floor(wIdx / warmFramePool.length)) % warmFramePool.length];
      const { shapeSignature, frameBlueprint } = allocateUniqueBlueprint(
        frameStyle,
        50000 + seq * 23 + catOrderIdx * 197 + wIdx * 41
      );
      const bgPattern = WARM_BG_PATTERNS[(wIdx * 5 + catOrderIdx * 2) % WARM_BG_PATTERNS.length];
      const frameTexture = CURATED_FRAME_TEXTURES[(wIdx * 3 + catOrderIdx) % CURATED_FRAME_TEXTURES.length];
      const fSet = CURATED_FONT_SETS[(wIdx + catOrderIdx * 2) % CURATED_FONT_SETS.length];
      const slug = `pro-${cat.toLowerCase().replace(/[^a-z0-9]+/g, '-')}-${finalName.toLowerCase().replace(/[^a-z0-9]+/g, '-').slice(0, 38)}`;
      const badge = pal.isDark ? 'VIP' : (wIdx % 4 === 0 ? 'Pro Hangat' : (wIdx % 3 === 0 ? 'Elegan' : (wIdx % 2 === 0 ? 'Kreatif' : 'Eksklusif')));

      expanded.push({
        id: `tpl-${slug}-${seq + 1}`,
        name: finalName,
        category: cat,
        badge,
        edition: 'pro-warm',
        isDark: Boolean(pal.isDark),
        description: `Koleksi Pro Hangat & Elegan (${pal.label}) dengan bingkai ${frameStyle.replace(/-/g, ' ')} + ${frameBlueprint.cornerMotif.replace(/-/g, ' ')} untuk ${cat.toLowerCase()}.`,
        accentColor: pal.accent,
        secondaryColor: pal.secondary,
        bgColor: pal.bg1,
        textColor: pal.text,
        mutedColor: pal.muted,
        titleFont: fSet.t,
        nameFont: fSet.n,
        bodyFont: fSet.b,
        titleEffect: pal.isDark ? 'gold-foil' : (wIdx % 4 === 0 ? 'gold-foil' : (wIdx % 6 === 0 ? 'emboss' : 'none')),
        nameEffect: pal.isDark ? 'glow' : (wIdx % 8 === 0 ? 'soft-shadow' : 'none'),
        rolePillStyle: (wIdx + catOrderIdx) % 4 === 1,
        frameStyle,
        frameBlueprint,
        shapeSignature,
        frameFinish: pal.finish,
        frameTexture,
        frameWidth: ['woven-linen-border', 'mosaic-tile-terracotta', 'arch-gallery-frame', 'warm-parchment-seal', 'monogram-pillar-suite'].includes(frameStyle) ? 22 : 17,
        frameInset: 34 + ((wIdx * 3) % 16),
        frameRadius: ['floating-card-matte', 'warm-parchment-seal', 'modern-minimal'].includes(frameStyle) ? 14 : 0,
        frameGlow: pal.isDark ? 42 : 16,
        frameGlowColor: pal.secondary,
        frameSheen: pal.isDark ? 62 : 40,
        frameShadow: pal.isDark ? 52 : 30,
        frameColor3: pal.c3,
        frameOrnaments: true,
        bgMode: (wIdx + catOrderIdx) % 3 === 0 ? 'radial' : ((wIdx + catOrderIdx) % 3 === 1 ? 'silk' : 'linear'),
        bgColor1: pal.bg1,
        bgColor2: pal.bg2,
        bgColor3: pal.bg3,
        bgAngle: 115 + ((wIdx * 11) % 130),
        bgLightGlow: pal.isDark ? 34 : 28,
        bgLightColor: pal.isDark ? '#fde68a' : '#fffdf5',
        bgShimmer: pal.isDark ? 40 : (wIdx % 3 === 0 ? 18 : 10),
        bgVignette: pal.isDark ? 32 : 10,
        bgPattern,
        bgPatternOpacity: pal.isDark ? 16 : 11,
        sampleTitle,
        sampleRole
      });
      seq += 1;
      wIdx += 1;
      countByCategory[cat] += 1;
    }
  });

  return [...coreNonCustom, ...expanded, customBgTpl];
}

export const CERTIFICATE_TEMPLATES = Object.freeze(buildAllCuratedTemplates());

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
    frameBlueprint: resolved.frameBlueprint ? { ...resolved.frameBlueprint } : null,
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
  const addrColor = isDark ? (tpl?.mutedColor || '#cbd5e1') : '#64748b';
  const nipColor = isDark ? (tpl?.mutedColor || '#cbd5e1') : '#475569';
  return {
    logoLeft: { id: 'logoLeft', label: 'Logo Kiri (Sekolah)', xPct: 20, yPct: 19, sizePx: 104, visible: true },
    logoRight: { id: 'logoRight', label: 'Logo Kanan (Sekolah/Yayasan)', xPct: 80, yPct: 19, sizePx: 104, visible: true },
    headerFoundation: {
      id: 'headerFoundation',
      label: 'Nama Yayasan',
      xPct: 50,
      yPct: 14.4,
      fontSize: 16,
      fontFamily: '"Montserrat", "Segoe UI", sans-serif',
      color: tpl?.secondaryColor || '#b45309',
      bold: true,
      italic: false,
      align: 'center',
      visible: true
    },
    headerSchool: {
      id: 'headerSchool',
      label: 'Nama Sekolah / Instansi',
      xPct: 50,
      yPct: 16.9,
      fontSize: 28,
      fontFamily: tpl.titleFont || '"Cinzel", Georgia, serif',
      color: mainText,
      bold: true,
      italic: false,
      align: 'center',
      visible: true
    },
    headerAddress: {
      id: 'headerAddress',
      label: 'Alamat Sekolah',
      xPct: 50,
      yPct: 19.3,
      fontSize: 15,
      fontFamily: '"Cormorant Garamond", Georgia, serif',
      color: addrColor,
      bold: false,
      italic: true,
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
    sigDate: {
      id: 'sigDate',
      label: 'Tanggal & Tempat TTD',
      xPct: 62,
      yPct: 78.6,
      fontSize: 20,
      fontFamily: '"Cormorant Garamond", Georgia, serif',
      color: mainText,
      bold: false,
      italic: false,
      align: 'center',
      visible: true
    },
    sigTitle: {
      id: 'sigTitle',
      label: 'Jabatan Penanda Tangan',
      xPct: 62,
      yPct: 80.9,
      fontSize: 20,
      fontFamily: '"Cormorant Garamond", Georgia, serif',
      color: mainText,
      bold: true,
      italic: false,
      align: 'center',
      visible: true
    },
    sigImage: {
      id: 'sigImage',
      label: 'Gambar Tanda Tangan',
      xPct: 62,
      yPct: 84.8,
      sizePx: 165,
      visible: true
    },
    sigName: {
      id: 'sigName',
      label: 'Nama Penanda Tangan',
      xPct: 62,
      yPct: 88.6,
      fontSize: 22,
      fontFamily: '"Cormorant Garamond", Georgia, serif',
      color: mainText,
      bold: true,
      italic: false,
      underline: true,
      align: 'center',
      visible: true
    },
    sigNip: {
      id: 'sigNip',
      label: 'NIP Penanda Tangan',
      xPct: 62,
      yPct: 91.0,
      fontSize: 16,
      fontFamily: '"Montserrat", "Segoe UI", sans-serif',
      color: nipColor,
      bold: false,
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

/**
 * Memecah elemen lama yang tergabung (headerOrg / signatureBlock) menjadi elemen teks independen
 * tanpa mengubah posisi/gaya hasil simpanan proyek lama.
 */
export function migrateLegacyGroupedElements(config = {}, schoolProfile = DEFAULT_SCHOOL_PROFILE) {
  if (!config || typeof config !== 'object') return config;
  const tpl = getCertificateTemplateById(config.templateId);
  const defs = createDefaultCertificateElements(tpl);
  const els = { ...(config.elements || {}) };

  if (els.headerOrg) {
    const h = els.headerOrg;
    const hy = Number(h.yPct) || 16.5;
    const hx = Number(h.xPct) || 50;
    const hVis = h.visible !== false;
    if (!els.headerFoundation) els.headerFoundation = { ...defs.headerFoundation, xPct: hx, yPct: Number((hy - 2.1).toFixed(1)), align: h.align || 'center', visible: hVis };
    if (!els.headerSchool) els.headerSchool = { ...defs.headerSchool, xPct: hx, yPct: hy, fontSize: Number(h.fontSize) || 28, fontFamily: h.fontFamily || defs.headerSchool.fontFamily, color: h.color || defs.headerSchool.color, align: h.align || 'center', visible: hVis };
    if (!els.headerAddress) els.headerAddress = { ...defs.headerAddress, xPct: hx, yPct: Number((hy + 2.4).toFixed(1)), align: h.align || 'center', visible: hVis };
    delete els.headerOrg;
  }

  if (els.signatureBlock) {
    const s = els.signatureBlock;
    const sx = Number(s.xPct) || 62;
    const sy = Number(s.yPct) || 78.5;
    const sVis = s.visible !== false;
    const sFont = s.fontFamily || defs.sigName.fontFamily;
    const sCol = s.color || defs.sigName.color;
    if (!els.sigDate) els.sigDate = { ...defs.sigDate, xPct: sx, yPct: sy, fontFamily: sFont, color: sCol, align: s.align || 'center', visible: sVis };
    if (!els.sigTitle) els.sigTitle = { ...defs.sigTitle, xPct: sx, yPct: Number((sy + 2.3).toFixed(1)), fontFamily: sFont, color: sCol, align: s.align || 'center', visible: sVis };
    if (!els.sigImage) els.sigImage = { ...defs.sigImage, xPct: sx, yPct: Number((sy + 6.2).toFixed(1)), visible: sVis };
    if (!els.sigName) els.sigName = { ...defs.sigName, xPct: sx, yPct: Number((sy + 10.0).toFixed(1)), fontFamily: sFont, color: sCol, align: s.align || 'center', visible: sVis };
    if (!els.sigNip) els.sigNip = { ...defs.sigNip, xPct: sx, yPct: Number((sy + 12.4).toFixed(1)), align: s.align || 'center', visible: sVis };
    delete els.signatureBlock;
  }

  for (const key of Object.keys(defs)) {
    if (!els[key]) els[key] = defs[key];
  }
  config.elements = els;

  if (config.foundationText === undefined) {
    config.foundationText = String(schoolProfile?.foundation || 'YAYASAN NUNUK KARTINI AL-IRSYAD').toUpperCase();
  }
  if (config.schoolNameText === undefined) {
    config.schoolNameText = String(schoolProfile?.schoolName || 'SMP & SMK IT AL-HAWARI').toUpperCase();
  }
  if (config.schoolAddressText === undefined) {
    config.schoolAddressText = String(schoolProfile?.address ? `${schoolProfile.address}, ${schoolProfile.city || ''}` : 'Garut, Jawa Barat');
  }
  return config;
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

export function createDefaultBackPageConfig() {
  return {
    enabled: false,
    title: 'TRANSKRIP NILAI & MATERI KEGIATAN',
    subtitle: 'Daftar Materi Pelatihan / Capaian Kompetensi Peserta',
    showHeader: true,
    showSummaryRow: true,
    showSignature: true,
    notes: 'Keterangan Predikat: A = 90–100 (Sangat Baik), B = 80–89 (Baik), C = 70–79 (Cukup).',
    rows: [
      { materi: 'Pengenalan & Dasar Kompetensi', jp: '8', nilai: '92', predikat: 'A (Sangat Baik)' },
      { materi: 'Praktik Terapan & Studi Kasus', jp: '12', nilai: '90', predikat: 'A (Sangat Baik)' },
      { materi: 'Evaluasi Akhir & Uji Karya', jp: '4', nilai: '94', predikat: 'A (Sangat Baik)' }
    ]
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
    foundationText: String(resolved.foundation || 'YAYASAN NUNUK KARTINI AL-IRSYAD').toUpperCase(),
    schoolNameText: String(resolved.schoolName || 'SMP & SMK IT AL-HAWARI').toUpperCase(),
    schoolAddressText: String(resolved.address ? `${resolved.address}, ${resolved.city || ''}` : 'Garut, Jawa Barat'),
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
    autoFitLongName: true,
    qrPosition: 'bottom-right',
    qrSizePx: 108,
    elements: createDefaultCertificateElements(tpl),
    customTexts: [],
    customShapes: [],
    customImages: [],
    customPaths: [],
    layerOrder: [],
    backPage: createDefaultBackPageConfig()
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
      .replace(/\{\{\s*asal\s*\}\}/gi, extraInfo || '-')
      .replace(/\{\{\s*keterangan\s*\}\}/gi, extraInfo || '')
      .replace(/\{\{\s*nomor\s*\}\}/gi, nomorSertifikat);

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
  { Nama: 'Ahmad Fauzi Ramadhan', Predikat: 'JUARA I', Kelas_Asal: 'XI TKJ 1', Nomor_Sertifikat: '' },
  { Nama: 'Siti Aisyah Nurhaliza', Predikat: 'JUARA II', Kelas_Asal: 'X DKV 2', Nomor_Sertifikat: '' },
  { Nama: 'Muhammad Rizky Pratama', Predikat: 'JUARA III', Kelas_Asal: 'VIII A', Nomor_Sertifikat: '' },
  { Nama: 'Nadia Putri Lestari', Predikat: 'PESERTA TERBAIK', Kelas_Asal: 'IX B', Nomor_Sertifikat: '' },
  { Nama: 'Budi Santoso, S.Pd.', Predikat: 'PANITIA PELAKSANA', Kelas_Asal: 'Guru Pembina', Nomor_Sertifikat: '' },
  { Nama: 'Muhammad Abdurrahman Al-Farisy Ramadhan, S.Pd.I.', Predikat: 'JUARA HARAPAN I', Kelas_Asal: 'XII DKV 1', Nomor_Sertifikat: '' }
]);

/**
 * Membersihkan nama peserta menjadi nama file yang aman untuk ZIP, Windows, dan macOS.
 */
export function sanitizeCertificateFilename(name, fallback = 'Sertifikat') {
  const cleaned = String(name || '')
    .normalize('NFKD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[\\/:*?"<>|]+/g, ' ')
    .replace(/[^a-zA-Z0-9._\-\s]+/g, ' ')
    .trim()
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^[._-]+|[._-]+$/g, '')
    .slice(0, 64);
  return cleaned || fallback;
}

/**
 * Menghasilkan nama file unik berurutan untuk arsip ZIP massal (mis. 001_Ahmad_Fauzi_Ramadhan.pdf).
 */
export function buildBatchExportFilename(item = {}, index = 0, total = 1, ext = 'png') {
  const digits = Math.max(3, String(Math.max(1, Number(total) || 1)).length);
  const seqPrefix = String(Math.max(1, Number(index) + 1)).padStart(digits, '0');
  const safeName = sanitizeCertificateFilename(item?.recipientName || `Peserta_${index + 1}`, `Peserta_${index + 1}`);
  const cleanExt = String(ext || 'png').replace(/^\.+/, '').toLowerCase();
  return `${seqPrefix}_${safeName}.${cleanExt}`;
}

/**
 * Mencari indeks peserta dengan nama terpanjang agar panitia dapat mengecek tata letak sebelum ekspor massal.
 */
export function findLongestBatchParticipantIndex(items = []) {
  const list = Array.isArray(items) ? items : [];
  if (list.length === 0) return { index: 0, recipientName: '', length: 0, item: null };
  let bestIdx = 0;
  let bestLen = -1;
  for (let i = 0; i < list.length; i += 1) {
    const name = String(list[i]?.recipientName || '').trim();
    if (name.length > bestLen) {
      bestLen = name.length;
      bestIdx = i;
    }
  }
  const bestItem = list[bestIdx] || null;
  return {
    index: bestIdx,
    recipientName: String(bestItem?.recipientName || '').trim(),
    length: Math.max(0, bestLen),
    item: bestItem
  };
}

/**
 * Menghitung ukuran font otomatis agar teks panjang (mis. nama 4-5 kata) tidak memotong bingkai.
 * Tidak mengubah ukuran dasar bila teks sudah muat dalam batas lebar aman.
 */
export function computeAutoFitFontSize({
  text = '',
  baseFontSize = 72,
  maxWidthPx = 1400,
  measureWidthFn,
  minFontSize = 18,
  minScale = 0.45
} = {}) {
  const cleanText = String(text || '').trim();
  const base = Math.max(8, Math.round(Number(baseFontSize) || 72));
  const limit = Math.max(80, Number(maxWidthPx) || 1400);
  if (!cleanText || typeof measureWidthFn !== 'function') {
    return { fontSize: base, fitted: false, measuredWidth: 0 };
  }

  const baseW = Number(measureWidthFn(base)) || 0;
  if (baseW <= limit || baseW <= 0) {
    return { fontSize: base, fitted: false, measuredWidth: baseW };
  }

  const floorSize = Math.max(Math.round(Number(minFontSize) || 18), Math.round(base * Math.max(0.25, Math.min(1, Number(minScale) || 0.45))));
  if (floorSize >= base) {
    return { fontSize: base, fitted: false, measuredWidth: baseW };
  }

  let lo = floorSize;
  let hi = base;
  let best = floorSize;
  while (lo <= hi) {
    const mid = Math.floor((lo + hi) / 2);
    const w = Number(measureWidthFn(mid)) || 0;
    if (w <= limit) {
      best = mid;
      lo = mid + 1;
    } else {
      hi = mid - 1;
    }
  }
  const finalW = Number(measureWidthFn(best)) || 0;
  return { fontSize: best, fitted: best < base, measuredWidth: finalW };
}

/**
 * Menyusun pesan WhatsApp siap kirim untuk peserta tertentu lengkap dengan nomor & link verifikasi QR.
 */
export function buildParticipantWhatsAppMessage(config = {}, item = {}) {
  const nama = String(item?.recipientName || config?.recipientName || 'Peserta').trim();
  const judul = String(config?.title || 'Sertifikat').trim();
  const kegiatan = String(config?.eventName || 'Kegiatan Sekolah').trim();
  const predikat = String(item?.roleBadge || config?.roleBadge || '').trim();
  const nomor = String(item?.nomorSertifikat || config?.nomorSertifikat || '-').trim();
  const verifyUrl = String(item?.verification?.verificationUrl || '').trim();
  const lines = [
    `Assalamu'alaikum Wr. Wb.`,
    `Yth. ${nama},`,
    `Berikut kami sampaikan ${judul} kegiatan "${kegiatan}"${predikat ? ` sebagai ${predikat}` : ''}.`,
    `Nomor Sertifikat: ${nomor}`
  ];
  if (verifyUrl) {
    lines.push(`Link Verifikasi Keaslian (Cap Legal QR): ${verifyUrl}`);
  }
  lines.push('Terima kasih.');
  return lines.join('\n');
}

/**
 * Menyusun baris rekapitulasi sertifikat massal untuk diekspor ke Excel (.xlsx) maupun CSV (.csv).
 */
export function buildCertificateBatchRecapRows(config = {}, items = []) {
  const list = Array.isArray(items) ? items : [];
  const eventName = String(config?.eventName || '').trim() || '-';
  const eventDatePlace = String(config?.eventDatePlace || '').trim() || '-';
  const title = String(config?.title || 'Sertifikat').trim();
  return list.map((it, idx) => {
    const vid = String(it?.verification?.verificationId || '').trim();
    const vurl = String(it?.verification?.verificationUrl || '').trim();
    const isAuth = Boolean(config?.showQr === true && vid);
    return {
      No: idx + 1,
      Nama_Peserta: String(it?.recipientName || '').trim() || '-',
      Predikat_Peran: String(it?.roleBadge || '').trim() || '-',
      Kelas_Asal: String(it?.extraInfo || '').trim() || '-',
      Nomor_Sertifikat: String(it?.nomorSertifikat || '').trim() || '-',
      Judul_Sertifikat: title,
      Nama_Kegiatan: eventName,
      Tanggal_Tempat: eventDatePlace,
      Status_QR: isAuth ? 'SAH (Cap Legal Aktif)' : 'Belum Disahkan',
      ID_Verifikasi: isAuth ? vid : '-',
      Link_Verifikasi_QR: isAuth ? vurl : '-',
      Pesan_WhatsApp: buildParticipantWhatsAppMessage(config, isAuth ? it : { ...it, verification: null })
    };
  });
}

/**
 * Mengonversi rekap peserta & link QR ke string CSV (UTF-8 BOM) yang langsung rapi dibuka di Microsoft Excel.
 */
export function buildCertificateBatchRecapCsv(config = {}, items = []) {
  const rows = buildCertificateBatchRecapRows(config, items);
  const headers = rows.length > 0
    ? Object.keys(rows[0])
    : ['No', 'Nama_Peserta', 'Predikat_Peran', 'Kelas_Asal', 'Nomor_Sertifikat', 'Judul_Sertifikat', 'Nama_Kegiatan', 'Tanggal_Tempat', 'Status_QR', 'ID_Verifikasi', 'Link_Verifikasi_QR', 'Pesan_WhatsApp'];
  const esc = (v) => {
    const s = String(v ?? '');
    if (/[",\r\n]/.test(s)) return `"${s.replace(/"/g, '""')}"`;
    return s;
  };
  const lines = [
    headers.map(esc).join(','),
    ...rows.map(r => headers.map(h => esc(r[h])).join(','))
  ];
  return `\uFEFF${lines.join('\r\n')}`;
}

/**
 * Menyiapkan payload JSON portable untuk Export/Import Proyek atau Template Pribadi CertiPro.
 */
export function serializeCertProjectPayload(project = {}) {
  const safeCfg = project?.config && typeof project.config === 'object' ? { ...project.config } : {};
  // Selalu reset flag showQr agar proyek yang diimpor tidak membawa QR kadaluarsa/palsu
  safeCfg.showQr = false;
  return JSON.stringify({
    format: 'certipro-project',
    version: 1,
    exportedAt: new Date().toISOString(),
    name: String(project?.name || safeCfg.title || 'Proyek Sertifikat').trim().slice(0, 100),
    templateId: String(project?.templateId || safeCfg.templateId || 'piagam-emas-klasik'),
    config: safeCfg
  }, null, 2);
}

/**
 * Memvalidasi & mem-parsing file JSON Proyek CertiPro yang diimpor dari perangkat lain.
 */
export function parseCertProjectPayload(rawInput) {
  const data = typeof rawInput === 'string' ? JSON.parse(rawInput) : rawInput;
  if (!data || typeof data !== 'object') {
    throw new Error('Format file proyek JSON tidak valid.');
  }
  const cfg = data.config && typeof data.config === 'object' ? data.config : (data.elements ? data : null);
  if (!cfg || typeof cfg !== 'object') {
    throw new Error('File JSON tidak berisi konfigurasi desain CertiPro yang valid.');
  }
  const cleanCfg = { ...cfg, showQr: false };
  return {
    id: `proj-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    name: String(data.name || cleanCfg.title || 'Proyek Impor CertiPro').trim().slice(0, 100),
    templateId: String(data.templateId || cleanCfg.templateId || 'piagam-emas-klasik'),
    updatedAt: new Date().toISOString(),
    config: cleanCfg
  };
}

/**
 * Menghitung ringkasan otomatis Halaman Belakang (Total JP, Rata-rata Nilai, dan Predikat Keseluruhan).
 */
export function computeBackPageSummary(rows = []) {
  const list = Array.isArray(rows) ? rows.filter(r => r && String(r.materi || '').trim()) : [];
  let totalJp = 0;
  let scoreSum = 0;
  let scoreCount = 0;
  for (const r of list) {
    const jpVal = parseFloat(String(r.jp ?? '').replace(',', '.'));
    if (Number.isFinite(jpVal) && jpVal > 0) totalJp += jpVal;
    const scVal = parseFloat(String(r.nilai ?? '').replace(',', '.'));
    if (Number.isFinite(scVal)) {
      scoreSum += scVal;
      scoreCount += 1;
    }
  }
  const avgScore = scoreCount > 0 ? Math.round((scoreSum / scoreCount) * 10) / 10 : null;
  let overallGrade = '-';
  if (avgScore !== null) {
    if (avgScore >= 90) overallGrade = 'A (Sangat Baik)';
    else if (avgScore >= 80) overallGrade = 'B (Baik)';
    else if (avgScore >= 70) overallGrade = 'C (Cukup)';
    else overallGrade = 'D (Perlu Bimbingan)';
  }
  return {
    rowCount: list.length,
    totalJp: Math.round(totalJp * 10) / 10,
    avgScore,
    overallGrade
  };
}

/**
 * Audit Pra-Cetak (Preflight) otomatis sebelum unduh/cetak:
 * - Cek teks kosong atau placeholder belum diganti ([Nama], {{...}}, Lorem ipsum)
 * - Cek elemen keluar area aman cetak (Safe Margin)
 * - Cek gambar/logo buram (upscaling > 1.6x resolusi asli)
 * - Cek kelengkapan halaman belakang & status Cap Legal QR
 */
export function runCertificatePreflightChecks(config = {}, hitBoxes = [], W = 1754, H = 1240, options = {}) {
  const issues = [];
  const item = options.item || {};
  const isBatch = Boolean(options.isBatch);

  const fieldsToCheck = [
    { label: 'Judul Sertifikat', value: config.title, required: true },
    { label: 'Nama Penerima', value: item.recipientName || config.recipientName, required: true },
    { label: 'Nomor Sertifikat', value: item.nomorSertifikat || config.nomorSertifikat, required: false },
    { label: 'Uraian / Keterangan', value: item.bodyText || config.bodyText, required: false },
    { label: 'Nama Pejabat Penanda Tangan', value: config.signerName, required: true }
  ];
  const placeholderRe = /(\[[^\]]{2,32}\]|\{\{[^}]+\}\}|lorem\s+ipsum)/i;
  for (const f of fieldsToCheck) {
    const val = String(f.value || '').trim();
    if (f.required && !val) {
      issues.push({
        severity: 'error',
        code: 'empty_field',
        title: `${f.label} masih kosong`,
        detail: `Lengkapi ${f.label.toLowerCase()} sebelum mencetak atau mengunduh sertifikat.`
      });
    } else if (val && placeholderRe.test(val)) {
      if (isBatch && /\{\{\s*(nama|peran|predikat|kelas|asal|keterangan|nomor)\s*\}\}/i.test(val)) continue;
      issues.push({
        severity: 'warn',
        code: 'unresolved_placeholder',
        title: `Placeholder belum diganti pada ${f.label}`,
        detail: `Ditemukan teks sementara "${val.match(placeholderRe)?.[0] || ''}". Pastikan sudah diisi data sebenarnya.`
      });
    }
  }

  const safePad = Math.round(Math.min(W, H) * 0.032);
  const overflowing = [];
  for (const box of (Array.isArray(hitBoxes) ? hitBoxes : [])) {
    if (!box || !box.id) continue;
    const outLeft = box.x < safePad;
    const outTop = box.y < safePad;
    const outRight = (box.x + box.w) > (W - safePad);
    const outBottom = (box.y + box.h) > (H - safePad);
    if (outLeft || outTop || outRight || outBottom) {
      overflowing.push(box.id);
    }
  }
  if (overflowing.length > 0) {
    issues.push({
      severity: 'warn',
      code: 'safe_margin_overflow',
      title: `${overflowing.length} elemen terlalu dekat tepi / keluar area aman cetak`,
      detail: `Elemen (${overflowing.slice(0, 4).join(', ')}${overflowing.length > 4 ? ', ...' : ''}) berisiko terpotong saat cetak. Aktifkan panduan Safe Margin untuk merapikan.`
    });
  }

  const lowResImages = [];
  for (const im of (config.customImages || [])) {
    if (!im || im.visible === false) continue;
    const natW = Number(im.naturalWidth) || 0;
    const natH = Number(im.naturalHeight) || 0;
    const dispW = Number(im.wPx) || Number(im.sizePx) || 0;
    const dispH = Number(im.hPx) || Number(im.sizePx) || 0;
    if (natW > 0 && natH > 0 && (dispW > natW * 1.6 || dispH > natH * 1.6)) {
      lowResImages.push(im.label || im.id);
    }
  }
  if (lowResImages.length > 0) {
    issues.push({
      severity: 'warn',
      code: 'low_res_image',
      title: `${lowResImages.length} gambar diperbesar melebihi resolusi ideal`,
      detail: `Gambar (${lowResImages.join(', ')}) berisiko terlihat buram/pecah saat dicetak ukuran penuh.`
    });
  }

  if (config.backPage?.enabled) {
    const bpSummary = computeBackPageSummary(config.backPage.rows);
    if (bpSummary.rowCount === 0) {
      issues.push({
        severity: 'warn',
        code: 'empty_back_page',
        title: 'Halaman Belakang (Transkrip) aktif namun belum berisi materi',
        detail: 'Tambahkan minimal 1 baris materi/nilai pada tab Atur → Halaman Belakang, atau nonaktifkan jika tidak dipakai.'
      });
    }
  }

  if (config.showQr !== true) {
    issues.push({
      severity: 'info',
      code: 'qr_not_authorized',
      title: 'Cap Legal QR belum diaktifkan (opsional)',
      detail: 'Sertifikat akan dicetak tanpa barcode QR verifikasi. Jika ingin menyertakan Cap Legal QR asli, klik tombol "Sahkan QR".'
    });
  }

  const errorCount = issues.filter(i => i.severity === 'error').length;
  const warnCount = issues.filter(i => i.severity === 'warn').length;
  const infoCount = issues.filter(i => i.severity === 'info').length;
  return {
    ok: errorCount === 0 && warnCount === 0,
    errorCount,
    warnCount,
    infoCount,
    issues
  };
}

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
