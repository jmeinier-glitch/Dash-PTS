import * as XLSX from 'xlsx';

export interface RawRow {
  [key: string]: any;
}

export interface AnalysisResult {
  totalInitialPalettes: number;
  excludedCount: number;
  excludedPercentage: number;
  totalWithoutPtsCount: number;
  partialWithoutPtsCount: number;
  analyzedPalettesCount: number;
  monoPtsCount: number;
  multiPtsCount: number;
  globalReliabilityPercentage: number;
  kpiByType: { type: string; code: number; total: number; reliable: number; percentage: number }[];
  kpiByZone: { zone: string; total: number; reliable: number; percentage: number }[];
  kpiByPrefix: { prefix: string; total: number; reliable: number; percentage: number }[];
  allGroupsList: string[];
  allAnalyzedPalettes: {
    paletteId: string;
    location: string;
    ptsType: string;
    ptsTypeCode: number;
    isMono: boolean;
    groupCount: number;
    groups: string[];
    creationDate: string;
    timestamp: number;
    prefix: string;
    zone: string;
  }[];
  multiPtsPalettes: {
    paletteId: string;
    location: string;
    zone: string;
    ptsType: string;
    creationDate: string;
    timestamp: number;
    groupCount: number;
    groups: string[];
    ageInDays: number;
    seniorityCategory: 'recent' | 'active' | 'dormant';
  }[];
  excludedPalettes: {
    paletteId: string;
    reason: string;
    exclusionType: 'total' | 'partial';
  }[];
}

// Helper to clean and check empty strings
function isEmptyVal(val: any): boolean {
  if (val === null || val === undefined) return true;
  const str = String(val).trim();
  return str === '' || str.toLowerCase() === 'nan' || str.toLowerCase() === 'null';
}

// Date parsing and formatting helper (DD/MM/YYYY + timestamp for sorting)
function parseAndFormatDate(val: any): { displayDate: string; timestamp: number } {
  if (isEmptyVal(val)) {
    return { displayDate: '-', timestamp: 0 };
  }
  // If Excel serial number
  if (typeof val === 'number') {
    const d = new Date((val - (25567 + 2)) * 86400 * 1000);
    if (!isNaN(d.getTime())) {
      const day = String(d.getDate()).padStart(2, '0');
      const month = String(d.getMonth() + 1).padStart(2, '0');
      const year = d.getFullYear();
      return { displayDate: `${day}/${month}/${year}`, timestamp: d.getTime() };
    }
  }
  const str = String(val).trim();
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    const day = String(parsed.getDate()).padStart(2, '0');
    const month = String(parsed.getMonth() + 1).padStart(2, '0');
    const year = parsed.getFullYear();
    return { displayDate: `${day}/${month}/${year}`, timestamp: parsed.getTime() };
  }
  return { displayDate: str, timestamp: 0 };
}

// Helper to format PTS Type (Orientation du stock)
function formatPtsType(rawType: any): { code: number; label: string } {
  const str = String(rawType || '').trim().toUpperCase();
  if (str.includes('1') || str.includes('SUPPLIER') || str.includes('RETURN')) {
    return { code: 1, label: '1 (SUPPLIER RETURN)' };
  }
  if (str.includes('3') || str.includes('REINJ')) {
    return { code: 3, label: '3 (REINJ)' };
  }
  if (str.includes('4') || str.includes('OFFLINE')) {
    return { code: 4, label: '4 (OFFLINE)' };
  }
  if (str.includes('5') || str.includes('ONLINE')) {
    return { code: 5, label: '5 (ONLINE)' };
  }

  const num = parseInt(str, 10);
  if (!isNaN(num)) {
    if (num === 1) return { code: 1, label: '1 (SUPPLIER RETURN)' };
    if (num === 3) return { code: 3, label: '3 (REINJ)' };
    if (num === 4) return { code: 4, label: '4 (OFFLINE)' };
    if (num === 5) return { code: 5, label: '5 (ONLINE)' };
    return { code: num, label: `${num} (${str})` };
  }

  return { code: 99, label: `99 (${str || 'STANDARD'})` };
}

// Helper to determine Zone
function determineZone(location: string): string {
  if (!location) return 'Autres';
  const locUpper = location.trim().toUpperCase();
  if (locUpper.startsWith('A1')) return 'Zone A1';
  if (locUpper.startsWith('A2')) return 'Zone A2';
  if (locUpper.startsWith('D1')) return 'Zone D1';
  if (locUpper.startsWith('BK')) return 'Zone BK';
  if (locUpper.includes('COMP')) return 'Zone COMP';
  return 'Autres';
}

// Helper to determine Prefix
function determinePrefix(paletteId: string): string {
  if (!paletteId) return 'Autres';
  const cleanId = String(paletteId).trim();
  if (cleanId.startsWith('20')) return '20';
  if (cleanId.startsWith('33')) return '33';
  return 'Autres';
}

// Auto-detect columns
function findColumn(headers: string[], candidates: string[]): string | null {
  for (const candidate of candidates) {
    const found = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '') === candidate.toLowerCase().replace(/[^a-z0-9]/g, ''));
    if (found) return found;
  }
  for (const candidate of candidates) {
    const found = headers.find(h => h.toLowerCase().includes(candidate.toLowerCase()));
    if (found) return found;
  }
  return null;
}

export function processPtsData(rawData: RawRow[]): AnalysisResult {
  if (!rawData || rawData.length === 0) {
    throw new Error("Le fichier Excel est vide ou invalide.");
  }

  const headers = Object.keys(rawData[0]);

  const colLocation = findColumn(headers, ['location', 'emplacement', 'loc', 'zone_loc']) || headers[1] || 'location';
  const colPalette = findColumn(headers, ['palette', 'palette_id', 'lpn', 'license_plate', 'container', 'pallet', 'id', 'code_palette']) || headers[0] || 'palette';
  const colGroupId = findColumn(headers, ['wms_pts_group_id', 'pts_group_id', 'group_id', 'wms_pts_group', 'ptsgroup']) || 'wms_pts_group_id';
  const colPtsId = findColumn(headers, ['wms_pts_id', 'pts_id', 'ptsid', 'wms_pts']) || 'wms_pts_id';
  const colPtsType = findColumn(headers, ['wms_pts_type', 'pts_type', 'type', 'ptstype']) || 'wms_pts_type';
  const colCreationDate = findColumn(headers, ['creation_date', 'date_creation', 'created_at', 'date', 'creationdate']) || 'creation_date';

  // Step 1: Nettoyer les données -> ignorer les lignes où location est vide
  const cleanedRows = rawData.filter(row => {
    const loc = row[colLocation];
    return !isEmptyVal(loc);
  });

  // Group by palette identifier
  const paletteMap = new Map<string, RawRow[]>();
  cleanedRows.forEach(row => {
    const palId = String(row[colPalette] || 'UNKNOWN_PALETTE').trim();
    if (!paletteMap.has(palId)) {
      paletteMap.set(palId, []);
    }
    paletteMap.get(palId)!.push(row);
  });

  const totalInitialPalettes = paletteMap.size;
  let totalWithoutPtsCount = 0;
  let partialWithoutPtsCount = 0;
  const excludedPalettes: AnalysisResult['excludedPalettes'] = [];
  const validPalettesMap = new Map<string, RawRow[]>();

  // Step 2: Exclure les palettes "Sans PTS" (Total vs Partiel)
  paletteMap.forEach((rows, palId) => {
    let incompleteRowsCount = 0;
    for (const row of rows) {
      const grp = row[colGroupId];
      const ptsId = row[colPtsId];
      if (isEmptyVal(grp) || isEmptyVal(ptsId)) {
        incompleteRowsCount++;
      }
    }

    if (incompleteRowsCount > 0) {
      const exclusionType: 'total' | 'partial' = incompleteRowsCount === rows.length ? 'total' : 'partial';
      if (exclusionType === 'total') {
        totalWithoutPtsCount++;
      } else {
        partialWithoutPtsCount++;
      }
      const reason = exclusionType === 'total' ? 'Totalement sans PTS (toutes lignes vides)' : 'Partiellement sans PTS (lignes incomplètes)';
      excludedPalettes.push({ paletteId: palId, reason, exclusionType });
    } else {
      validPalettesMap.set(palId, rows);
    }
  });

  const excludedCount = excludedPalettes.length;
  const analyzedPalettesCount = validPalettesMap.size;
  const excludedPercentage = totalInitialPalettes > 0 ? Number(((excludedCount / totalInitialPalettes) * 100).toFixed(1)) : 0;

  // Find max timestamp to compute age relative to file's most recent date
  let maxTimestamp = 0;
  paletteMap.forEach(rows => {
    rows.forEach(r => {
      const ts = parseAndFormatDate(r[colCreationDate]).timestamp;
      if (ts > maxTimestamp) maxTimestamp = ts;
    });
  });
  const refTime = maxTimestamp > 0 ? maxTimestamp : Date.now();

  // Analyze valid palettes
  let monoPtsCount = 0;
  let multiPtsCount = 0;
  const allAnalyzedPalettes: AnalysisResult['allAnalyzedPalettes'] = [];
  const multiPtsPalettes: AnalysisResult['multiPtsPalettes'] = [];
  const groupsSet = new Set<string>();

  const typeStats = new Map<number, { label: string; total: number; reliable: number }>();
  const zoneStats = new Map<string, { total: number; reliable: number }>();
  const prefixStats = new Map<string, { total: number; reliable: number }>();

  validPalettesMap.forEach((rows, palId) => {
    const uniqueGroups = Array.from(new Set(rows.map(r => String(r[colGroupId]).trim())));
    uniqueGroups.forEach(g => groupsSet.add(g));

    const groupCount = uniqueGroups.length;
    const isMono = groupCount === 1;

    if (isMono) {
      monoPtsCount++;
    } else {
      multiPtsCount++;
    }

    const firstRow = rows[0];
    const location = String(firstRow[colLocation] || '').trim();
    const rawType = firstRow[colPtsType];
    const formattedType = formatPtsType(rawType);
    
    const dateInfo = parseAndFormatDate(firstRow[colCreationDate]);
    const zone = determineZone(location);
    const prefix = determinePrefix(palId);

    const ageInDays = Math.max(0, Math.floor((refTime - dateInfo.timestamp) / (1000 * 60 * 60 * 24)));
    const seniorityCategory: 'recent' | 'active' | 'dormant' = ageInDays < 7 ? 'recent' : (ageInDays <= 30 ? 'active' : 'dormant');

    allAnalyzedPalettes.push({
      paletteId: palId,
      location,
      ptsType: formattedType.label,
      ptsTypeCode: formattedType.code,
      isMono,
      groupCount,
      groups: uniqueGroups,
      creationDate: dateInfo.displayDate,
      timestamp: dateInfo.timestamp,
      prefix,
      zone,
    });

    if (!isMono) {
      multiPtsPalettes.push({
        paletteId: palId,
        location,
        zone,
        ptsType: formattedType.label,
        creationDate: dateInfo.displayDate,
        timestamp: dateInfo.timestamp,
        groupCount,
        groups: uniqueGroups,
        ageInDays,
        seniorityCategory,
      });
    }

    // Type stats (KPI 3)
    if (!typeStats.has(formattedType.code)) {
      typeStats.set(formattedType.code, { label: formattedType.label, total: 0, reliable: 0 });
    }
    const tStat = typeStats.get(formattedType.code)!;
    tStat.total++;
    if (isMono) tStat.reliable++;

    // Zone stats
    if (!zoneStats.has(zone)) {
      zoneStats.set(zone, { total: 0, reliable: 0 });
    }
    const zStat = zoneStats.get(zone)!;
    zStat.total++;
    if (isMono) zStat.reliable++;

    // Prefix stats
    if (!prefixStats.has(prefix)) {
      prefixStats.set(prefix, { total: 0, reliable: 0 });
    }
    const pStat = prefixStats.get(prefix)!;
    pStat.total++;
    if (isMono) pStat.reliable++;
  });

  // Sort palettes by creation date (timestamp) from most recent to oldest (du plus récent au plus ancien)
  allAnalyzedPalettes.sort((a, b) => b.timestamp - a.timestamp);
  multiPtsPalettes.sort((a, b) => b.timestamp - a.timestamp);

  const globalReliabilityPercentage = analyzedPalettesCount > 0 ? Number(((monoPtsCount / analyzedPalettesCount) * 100).toFixed(1)) : 0;

  // Format KPI by Type (Sorted by code from smallest to largest: 1, 3, 4, 5...)
  const kpiByType = Array.from(typeStats.entries())
    .sort(([codeA], [codeB]) => codeA - codeB)
    .map(([code, stat]) => ({
      code,
      type: stat.label,
      total: stat.total,
      reliable: stat.reliable,
      percentage: stat.total > 0 ? Number(((stat.reliable / stat.total) * 100).toFixed(1)) : 0,
    }));

  // Format KPI by Zone
  const kpiByZone = Array.from(zoneStats.entries()).map(([zone, stat]) => ({
    zone,
    total: stat.total,
    reliable: stat.reliable,
    percentage: stat.total > 0 ? Number(((stat.reliable / stat.total) * 100).toFixed(1)) : 0,
  }));

  // Format KPI by Prefix
  const kpiByPrefix = Array.from(prefixStats.entries()).map(([prefix, stat]) => ({
    prefix: prefix === '20' ? 'Préfixe 20' : (prefix === '33' ? 'Préfixe 33' : 'Autres Préfixes'),
    total: stat.total,
    reliable: stat.reliable,
    percentage: stat.total > 0 ? Number(((stat.reliable / stat.total) * 100).toFixed(1)) : 0,
  }));

  const allGroupsList = Array.from(groupsSet).sort();

  return {
    totalInitialPalettes,
    excludedCount,
    excludedPercentage,
    totalWithoutPtsCount,
    partialWithoutPtsCount,
    analyzedPalettesCount,
    monoPtsCount,
    multiPtsCount,
    globalReliabilityPercentage,
    kpiByType,
    kpiByZone,
    kpiByPrefix,
    allGroupsList,
    allAnalyzedPalettes,
    multiPtsPalettes,
    excludedPalettes,
  };
}

// Generate sample Excel template / data for testing
export function generateSampleExcelWorkbook(): Uint8Array {
  const sampleRows = [
    { palette: '20123456', location: 'A1-02-04', wms_pts_group_id: 'GRP_A', wms_pts_id: 'PTS_101', wms_pts_type: '1', creation_date: '2026-10-25' },
    { palette: '20123456', location: 'A1-02-04', wms_pts_group_id: 'GRP_A', wms_pts_id: 'PTS_102', wms_pts_type: '1', creation_date: '2026-10-25' },
    { palette: '33987654', location: 'A2-05-12', wms_pts_group_id: 'GRP_B', wms_pts_id: 'PTS_201', wms_pts_type: '3', creation_date: '2026-10-27' },
    { palette: '44556677', location: 'D1-01-01', wms_pts_group_id: 'GRP_C', wms_pts_id: 'PTS_301', wms_pts_type: '4', creation_date: '2026-10-26' },
    { palette: '44556677', location: 'D1-01-01', wms_pts_group_id: 'GRP_D', wms_pts_id: 'PTS_302', wms_pts_type: '4', creation_date: '2026-10-26' }, // Multi PTS
    { palette: '20554433', location: 'BK-03-09', wms_pts_group_id: 'GRP_E', wms_pts_id: 'PTS_401', wms_pts_type: '5', creation_date: '2026-10-28' },
    { palette: '33112233', location: '',            wms_pts_group_id: 'GRP_F', wms_pts_id: 'PTS_501', wms_pts_type: '1', creation_date: '2026-10-20' }, // Ignored
    { palette: '20998877', location: 'COMP-02-03', wms_pts_group_id: '',      wms_pts_id: '',        wms_pts_type: '3', creation_date: '2026-10-22' }, // Excluded Total
    { palette: '20776655', location: 'A1-04-05', wms_pts_group_id: 'GRP_G', wms_pts_id: 'PTS_601', wms_pts_type: '5', creation_date: '2026-10-24' },
    { palette: '33445566', location: 'Z9-01-01', wms_pts_group_id: 'GRP_H', wms_pts_id: 'PTS_701', wms_pts_type: '4', creation_date: '2026-10-21' },
  ];

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(sampleRows);
  XLSX.utils.book_append_sheet(wb, ws, 'Stock_WMS');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  return new Uint8Array(buf);
}

// Generate Dashboard_Consolide.xlsx workbook buffer for download
export function generateConsolidatedWorkbook(analysis: AnalysisResult): Uint8Array {
  const wb = XLSX.utils.book_new();

  const detailData = analysis.allAnalyzedPalettes.map(p => ({
    'Palette ID': p.paletteId,
    'Zone': p.zone,
    'Location': p.location,
    'PTS Type (Orientation du stock)': p.ptsType,
    'Statut PTS': p.isMono ? 'Mono PTS (Fiable)' : 'Multi PTS',
    'Nb Groupes PTS (Écoulement)': p.groupCount,
    'Groupes PTS': p.groups.join(', '),
    'Date de Création': p.creationDate,
    'Préfixe': p.prefix,
  }));
  const wsDetail = XLSX.utils.json_to_sheet(detailData);
  XLSX.utils.book_append_sheet(wb, wsDetail, 'Detail_Palettes');

  const multiData = analysis.multiPtsPalettes.map(p => ({
    'Palette ID': p.paletteId,
    'Zone': p.zone,
    'Location': p.location,
    'PTS Type (Orientation du stock)': p.ptsType,
    'Nb Groupes PTS (Écoulement)': p.groupCount,
    'Groupes PTS': p.groups.join(', '),
    'Ancienneté (Jours)': p.ageInDays,
    'Catégorie Ancienneté': p.seniorityCategory,
    'Date de Création': p.creationDate,
  }));
  const wsMulti = XLSX.utils.json_to_sheet(multiData);
  XLSX.utils.book_append_sheet(wb, wsMulti, 'Multi_PTS_Isoles');

  const kpiSummaryData = [
    { 'Métrique': 'Total Palettes Initiales', 'Valeur': analysis.totalInitialPalettes },
    { 'Métrique': 'Palettes Exclues (Sans PTS)', 'Valeur': analysis.excludedCount },
    { 'Métrique': 'Totalement sans PTS', 'Valeur': analysis.totalWithoutPtsCount },
    { 'Métrique': 'Partiellement sans PTS', 'Valeur': analysis.partialWithoutPtsCount },
    { 'Métrique': '% Exclus', 'Valeur': `${analysis.excludedPercentage}%` },
    { 'Métrique': 'Palettes Analysées', 'Valeur': analysis.analyzedPalettesCount },
    { 'Métrique': 'Palettes Mono PTS (Fiables)', 'Valeur': analysis.monoPtsCount },
    { 'Métrique': 'Palettes Multi PTS', 'Valeur': analysis.multiPtsCount },
    { 'Métrique': '% Fiabilité Globale', 'Valeur': `${analysis.globalReliabilityPercentage}%` },
  ];
  const wsKpi = XLSX.utils.json_to_sheet(kpiSummaryData);
  XLSX.utils.book_append_sheet(wb, wsKpi, 'KPI_Resume');

  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  return new Uint8Array(buf);
}
