/**
 * smartSearch.js - Engine Pencarian Cerdas Terpusat (Typo-Tolerant & Indonesian Phonetic/Alias Aware)
 * Mendukung Damerau-Levenshtein (typo huruf tertukar/kurang/lebih), Bigram Dice,
 * Subsequence ("ktrngn" -> "keterangan"), pelipatan ejaan/fonetik Bahasa Indonesia
 * ("raport" <-> "rapor", "surrat" <-> "surat"), sinonim/kode persuratan, dan proteksi angka/kode.
 */

const PHONETIC_REPLACEMENTS = [
  [/oe/g, 'u'],
  [/dj/g, 'j'],
  [/tj/g, 'c'],
  [/nj/g, 'ny'],
  [/sj/g, 'sy'],
  [/ch/g, 'kh'],
  [/ph/g, 'f'],
  [/v/g, 'f'],
  [/q/g, 'k'],
  [/x/g, 'ks']
];

const SEARCH_SYNONYM_MAP = {
  sk: ['keterangan', 'skb'],
  ket: ['keterangan'],
  skb: ['berkelakuan', 'baik', 'sk'],
  und: ['undangan'],
  st: ['tugas'],
  sppd: ['perjalanan', 'dinas', 'tugas'],
  kep: ['keputusan'],
  pgl: ['panggilan'],
  pbr: ['pemberitahuan', 'edaran'],
  pip: ['indonesia', 'pintar'],
  pkl: ['praktik', 'kerja', 'lapangan', 'prakerin'],
  prakerin: ['pkl', 'praktik'],
  ppdb: ['spmb', 'penerimaan', 'siswa', 'baru'],
  spmb: ['ppdb', 'penerimaan', 'siswa', 'baru'],
  kepsek: ['kepala', 'sekolah'],
  tu: ['tata', 'usaha'],
  ortu: ['orang', 'tua', 'wali'],
  word: ['docx', 'doc'],
  docx: ['word', 'doc'],
  excel: ['xlsx', 'xls', 'csv', 'spreadsheet'],
  xlsx: ['excel', 'xls'],
  ppt: ['pptx', 'presentasi', 'powerpoint'],
  pptx: ['ppt', 'presentasi', 'powerpoint'],
  foto: ['gambar', 'image', 'jpg', 'jpeg', 'png', 'kamera'],
  gambar: ['foto', 'image', 'jpg', 'png'],
  raport: ['rapor'],
  rapor: ['raport'],
  ijasah: ['ijazah'],
  ijazah: ['ijasah']
};

export function normalizeSearchText(str = '') {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function phoneticFoldId(word = '') {
  let out = normalizeSearchText(word).replace(/\s+/g, '');
  if (!out) return '';
  for (const [pattern, rep] of PHONETIC_REPLACEMENTS) {
    out = out.replace(pattern, rep);
  }
  out = out.replace(/([a-z0-9])\1+/g, '$1');
  return out;
}

export function damerauLevenshtein(a = '', b = '') {
  const s = String(a || '').toLowerCase();
  const t = String(b || '').toLowerCase();
  const m = s.length;
  const n = t.length;
  if (m === 0) return n;
  if (n === 0) return m;

  const dp = Array.from({ length: m + 1 }, () => new Array(n + 1).fill(0));
  for (let i = 0; i <= m; i++) dp[i][0] = i;
  for (let j = 0; j <= n; j++) dp[0][j] = j;

  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      const cost = s[i - 1] === t[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(
        dp[i - 1][j] + 1,
        dp[i][j - 1] + 1,
        dp[i - 1][j - 1] + cost
      );
      if (i > 1 && j > 1 && s[i - 1] === t[j - 2] && s[i - 2] === t[j - 1]) {
        dp[i][j] = Math.min(dp[i][j], dp[i - 2][j - 2] + cost);
      }
    }
  }
  return dp[m][n];
}

export function bigramSimilarity(a = '', b = '') {
  const s1 = String(a || '').toLowerCase();
  const s2 = String(b || '').toLowerCase();
  if (!s1 || !s2) return 0;
  if (s1 === s2) return 1;
  if (s1.length < 2 || s2.length < 2) return 0;

  const bg1 = new Map();
  for (let i = 0; i < s1.length - 1; i++) {
    const bg = s1.slice(i, i + 2);
    bg1.set(bg, (bg1.get(bg) || 0) + 1);
  }

  let intersection = 0;
  for (let i = 0; i < s2.length - 1; i++) {
    const bg = s2.slice(i, i + 2);
    const count = bg1.get(bg) || 0;
    if (count > 0) {
      bg1.set(bg, count - 1);
      intersection++;
    }
  }
  return (2 * intersection) / ((s1.length - 1) + (s2.length - 1));
}

export function subsequenceRatio(q = '', target = '') {
  if (!q || !target || q.length > target.length) return 0;
  if (q[0] !== target[0]) return 0;
  let qi = 0;
  for (let ti = 0; ti < target.length && qi < q.length; ti++) {
    if (q[qi] === target[ti]) qi++;
  }
  if (qi === q.length) {
    return 0.65 + 0.35 * (q.length / target.length);
  }
  return 0;
}

export function scoreTokenAgainstText(token, normalizedFieldText, fieldWords, { allowAliases = true } = {}) {
  if (!token || !normalizedFieldText) return 0;

  for (const w of fieldWords) {
    if (w === token) return 1.0;
  }

  for (const w of fieldWords) {
    if (w.startsWith(token)) {
      return 0.92 + 0.06 * (token.length / Math.max(1, w.length));
    }
  }

  if (normalizedFieldText.includes(token)) {
    return 0.86;
  }

  // Token berisi angka (misal nomor surat "001", "421.3", "2026") tidak boleh typo-match ke angka lain
  if (/\d/.test(token)) {
    const compactField = normalizedFieldText.replace(/\s+/g, '');
    return compactField.includes(token) ? 0.84 : 0;
  }

  if (token.length <= 1) return 0;

  const tokenFold = phoneticFoldId(token);
  let bestFuzzy = 0;

  for (const w of fieldWords) {
    if (!w) continue;

    if (token.length >= 3 && !/\d/.test(w)) {
      const wFold = phoneticFoldId(w);
      if (wFold && tokenFold) {
        if (wFold === tokenFold) {
          bestFuzzy = Math.max(bestFuzzy, 0.88);
        } else if (wFold.startsWith(tokenFold) && tokenFold.length >= 3) {
          bestFuzzy = Math.max(bestFuzzy, 0.82);
        }
      }
    }

    const maxLen = Math.max(token.length, w.length);
    const distFull = damerauLevenshtein(token, w);
    const allowedErrors = token.length <= 3 ? 1 : token.length <= 6 ? 2 : 3;

    if (distFull <= allowedErrors) {
      const editSim = 1 - (distFull / maxLen);
      if (editSim > bestFuzzy) bestFuzzy = editSim;
    }

    if (w.length > token.length && token.length >= 3) {
      const prefixW = w.slice(0, token.length);
      const distPref = damerauLevenshtein(token, prefixW);
      if (distPref <= (token.length <= 4 ? 1 : 2)) {
        const prefSim = (1 - (distPref / token.length)) * 0.9;
        if (prefSim > bestFuzzy) bestFuzzy = prefSim;
      }
    }

    if (token.length >= 3 && w.length >= 3) {
      const bgSim = bigramSimilarity(token, w);
      if (bgSim >= 0.45 && bgSim * 0.92 > bestFuzzy) {
        bestFuzzy = bgSim * 0.92;
      }
      const subSim = subsequenceRatio(token, w);
      if (subSim >= 0.68 && subSim * 0.88 > bestFuzzy) {
        bestFuzzy = subSim * 0.88;
      }
    }
  }

  if (allowAliases && Object.prototype.hasOwnProperty.call(SEARCH_SYNONYM_MAP, token)) {
    const aliases = SEARCH_SYNONYM_MAP[token];
    for (const alias of aliases) {
      if (fieldWords.some(w => w === alias || w.startsWith(alias))) {
        bestFuzzy = Math.max(bestFuzzy, 0.78);
        break;
      }
    }
  }

  return bestFuzzy >= 0.50 ? bestFuzzy : 0;
}

function buildPreparedFields(rawFields) {
  const arr = Array.isArray(rawFields) ? rawFields : [rawFields];
  return arr.map((f, idx) => {
    const obj = (f && typeof f === 'object' && !Array.isArray(f))
      ? f
      : { value: f, weight: idx === 0 ? 3.5 : 1.5, isPrimary: idx === 0 };
    const text = normalizeSearchText(obj.value || '');
    return {
      text,
      words: text ? text.split(' ').filter(Boolean) : [],
      weight: Number(obj.weight) > 0 ? Number(obj.weight) : 1.5,
      isPrimary: Boolean(obj.isPrimary)
    };
  }).filter(f => f.text.length > 0);
}

/**
 * Mencari dan mengurutkan item berdasarkan skor kemiripan cerdas (typo, fonetik ID, sinonim, frasa).
 * Mengembalikan [{ item, score, tokenCoverageRatio, isFuzzy }].
 */
export function smartSearchAndRank(items = [], rawQuery = '', getWeightedFields, {
  allowAliases = true,
  enableSevereFallback = true,
  minTokenCoverage = 0.5
} = {}) {
  const safeItems = Array.isArray(items) ? items : [];
  const qNorm = normalizeSearchText(rawQuery);
  if (!qNorm) {
    return safeItems.map(item => ({ item, score: 100, tokenCoverageRatio: 1, isFuzzy: false }));
  }

  const qTokens = qNorm.split(' ').filter(Boolean);
  const queryHasDigits = /\d/.test(qNorm);
  const scoredResults = [];
  const preparedCache = [];

  for (const item of safeItems) {
    const fields = buildPreparedFields(
      typeof getWeightedFields === 'function' ? getWeightedFields(item) : item
    );
    preparedCache.push({ item, fields });
    if (fields.length === 0) continue;

    let matchedTokens = 0;
    let totalTokenScore = 0;
    let exactSubstringHits = 0;
    let missedDigitToken = false;

    for (const qt of qTokens) {
      let bestForToken = 0;
      let isExactToken = false;

      for (const f of fields) {
        const sim = scoreTokenAgainstText(qt, f.text, f.words, { allowAliases });
        if (sim > 0) {
          const weighted = sim * f.weight * 100;
          if (weighted > bestForToken) {
            bestForToken = weighted;
          }
          if (sim >= 0.85) {
            isExactToken = true;
          }
        }
      }

      if (bestForToken > 0) {
        matchedTokens++;
        totalTokenScore += bestForToken;
        if (isExactToken) exactSubstringHits++;
      } else if (/\d/.test(qt)) {
        missedDigitToken = true;
        break;
      }
    }

    if (missedDigitToken) continue;

    let phraseBonus = 0;
    for (const f of fields) {
      if (!f.isPrimary) continue;
      const bg = bigramSimilarity(qNorm, f.text);
      const factor = Math.min(180, Math.round(f.weight * 40));
      if (bg * factor > phraseBonus) phraseBonus = bg * factor;
    }

    if (matchedTokens > 0 || (!queryHasDigits && phraseBonus >= 55)) {
      const tokenCoverageRatio = matchedTokens / qTokens.length;
      const finalScore = (totalTokenScore * (0.5 + 0.5 * tokenCoverageRatio)) + phraseBonus;

      if (tokenCoverageRatio >= minTokenCoverage || (!queryHasDigits && phraseBonus >= 60) || qTokens.length === 1) {
        scoredResults.push({
          item,
          score: Math.round(finalScore),
          tokenCoverageRatio,
          isFuzzy: exactSubstringHits < matchedTokens || matchedTokens === 0
        });
      }
    }
  }

  if (enableSevereFallback && !queryHasDigits && scoredResults.length === 0 && qNorm.length >= 2) {
    for (const { item, fields } of preparedCache) {
      let bestFallbackSim = 0;
      for (const f of fields) {
        if (!f.isPrimary && fields.some(x => x.isPrimary)) continue;
        const sim = bigramSimilarity(qNorm, f.text);
        if (sim > bestFallbackSim) bestFallbackSim = sim;
      }
      if (bestFallbackSim >= 0.22) {
        scoredResults.push({
          item,
          score: Math.round(bestFallbackSim * 100),
          tokenCoverageRatio: bestFallbackSim,
          isFuzzy: true
        });
      }
    }
  }

  scoredResults.sort((a, b) => {
    if (b.tokenCoverageRatio !== a.tokenCoverageRatio) {
      return b.tokenCoverageRatio - a.tokenCoverageRatio;
    }
    return b.score - a.score;
  });

  return scoredResults;
}

/**
 * Mengembalikan skor angka > 0 jika item cocok secara cerdas dengan query, atau 0 jika tidak cocok.
 */
export function scoreSmartRecord(item, rawQuery, getWeightedFields, options = {}) {
  const qNorm = normalizeSearchText(rawQuery);
  if (!qNorm) return 100;
  const ranked = smartSearchAndRank([item], qNorm, getWeightedFields, {
    enableSevereFallback: false,
    ...options
  });
  return ranked.length > 0 ? ranked[0].score : 0;
}

/**
 * Helper ringkas untuk pengecekan filter cepat di tabel/modal/daftar apa pun.
 */
export function matchesSmartQuery(fieldsOrText, rawQuery, options = {}) {
  return scoreSmartRecord(fieldsOrText, rawQuery, (val) => val, {
    minTokenCoverage: 0.6,
    enableSevereFallback: false,
    ...options
  });
}
