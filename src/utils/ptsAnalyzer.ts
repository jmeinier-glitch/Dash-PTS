import * as XLSX from 'xlsx';

export interface RawRow {
  [key: string]: any;
}

export interface TypeMetric {
  code: number;
  name: string;
  total: number;
  monoCount: number;
  percentage: number;
}

export interface PaletteRecord {
  paletteId: string;
  locations: string;
  ptsTypesList: string;
  ptsTypeCodes: number[];
  status: 'MONO' | 'MULTI' | 'EXCLUE (Sans PTS)';
  groups: string;
  groupsArray?: string[];
  groupsTooltip?: string;
  creationDate: string;
  timestamp: number;
  isExcluded: boolean;
  isMono: boolean;
}

export interface BoxRecord {
  boxId: string;
  palettes: string;
  locations: string;
  ptsTypesList: string;
  ptsTypeCodes: number[];
  ptsIdCount: number;
  ptsIdsList: string;
  ptsIdsTooltip?: string;
  creationDate: string;
  timestamp: number;
}

export interface CartonRecord {
  pallet: string;
  box: string;
  location: string;
  ptsGroups: string;
  ptsTypes: string;
  statutCarton: 'MONO' | 'MULTI' | 'SANS PTS';
  creationDate: string;
}

export interface CartonMultiDetailRecord {
  box: string;
  pallet: string;
  location: string;
  ptsTypes: string;
  ptsId: string;
  ptsGroup: string;
  nbPieces: number;
  pourcentage: number;
  creationDate: string;
}

export interface AnalysisResult {
  totalPalettes: number;
  paletteWithoutPtsCount: number;
  paletteWithoutPtsPercentage: number;
  validPalettesCount: number;
  paletteMonoCount: number;
  paletteMonoPercentage: number;
  paletteTypes: TypeMetric[];

  totalBoxes: number;
  cartonWithoutPtsCount: number;
  cartonWithoutPtsPercentage: number;
  validCartonsCount: number;
  cartonMonoCount: number;
  cartonMonoPercentage: number;
  cartonTypes: TypeMetric[];

  allPalettes: PaletteRecord[];
  multiPtsPalettes: PaletteRecord[];
  multiPtsBoxes: BoxRecord[];
  cartonRecords: CartonRecord[];
  cartonMultiDetailRecords: CartonMultiDetailRecord[];
}

// 1. Utility functions required strictly
export function isEmpty(val: any): boolean {
  if (val === null || val === undefined) return true;
  const str = String(val).trim();
  return str === '' || str.toLowerCase() === 'nan' || str.toLowerCase() === 'null' || Number.isNaN(val);
}

export function parsePtsType(val: any): { code: number; label: string } | null {
  if (isEmpty(val)) return null;
  const num = Math.trunc(Number(val));
  if (num === 1) return { code: 1, label: 'SUPPLIER (1)' };
  if (num === 3) return { code: 3, label: 'REINJECTION (3)' };
  if (num === 4) return { code: 4, label: 'OFFLINE (4)' };
  if (num === 5) return { code: 5, label: 'ONLINE (5)' };
  return null;
}

function formatDate(val: any): { displayDate: string; timestamp: number } {
  if (isEmpty(val)) return { displayDate: '-', timestamp: 0 };
  if (typeof val === 'number') {
    const d = new Date((val - (25567 + 2)) * 86400 * 1000);
    if (!isNaN(d.getTime())) {
      const y = d.getFullYear();
      const m = String(d.getMonth() + 1).padStart(2, '0');
      const day = String(d.getDate()).padStart(2, '0');
      return { displayDate: `${y}-${m}-${day}`, timestamp: d.getTime() };
    }
  }
  const str = String(val).trim();
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, '0');
    const day = String(parsed.getDate()).padStart(2, '0');
    return { displayDate: `${y}-${m}-${day}`, timestamp: parsed.getTime() };
  }
  return { displayDate: str, timestamp: 0 };
}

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
    throw new Error("Le fichier source est vide ou invalide.");
  }

  const headers = Object.keys(rawData[0]);

  const colLocation = findColumn(headers, ['location', 'emplacement', 'loc']) || headers[1] || 'location';
  const colPalette = findColumn(headers, ['pallet', 'palette', 'palette_id', 'lpn', 'container']) || headers[0] || 'pallet';
  const colBox = findColumn(headers, ['box', 'box_id', 'carton', 'carton_id']) || 'box';
  const colGroupId = findColumn(headers, ['wms_pts_group_id', 'pts_group_id', 'group_id']) || 'wms_pts_group_id';
  const colPtsId = findColumn(headers, ['wms_pts_id', 'pts_id', 'ptsid', 'wms_pts']) || 'wms_pts_id';
  const colPtsType = findColumn(headers, ['wms_pts_type', 'pts_type', 'type']) || 'wms_pts_type';
  const colCreationDate = findColumn(headers, ['creation_date', 'creation date', 'date_creation', 'created_at', 'date']) || 'creation_date';

  // 2. Nettoyage initial : ignorer totalement toute ligne où location est vide
  const cleanedRows = rawData.filter(row => !isEmpty(row[colLocation]));

  // ==========================================
  // 3. AGRÉGATION PALETTES
  // ==========================================
  const paletteMap = new Map<string, RawRow[]>();
  cleanedRows.forEach(row => {
    const palId = String(row[colPalette] || '').trim();
    if (!isEmpty(palId)) {
      if (!paletteMap.has(palId)) paletteMap.set(palId, []);
      paletteMap.get(palId)!.push(row);
    }
  });

  const totalPalettes = paletteMap.size;
  let paletteWithoutPtsCount = 0;
  const allPalettes: PaletteRecord[] = [];
  const validPalettesMap = new Map<string, { ptsGroups: Set<string>; ptsTypes: Set<number>; rows: RawRow[] }>();

  paletteMap.forEach((rows, palId) => {
    let hasMissingPtsId = false;
    let hasMissingPtsGroup = false;
    const ptsGroupsSet = new Set<string>();
    const ptsTypesSet = new Set<number>();
    const locationsSet = new Set<string>();
    let earliestTimestamp = Infinity;
    let earliestDateStr = '-';
    const boxGroupMap = new Map<string, string>(); // boxId -> groupId

    rows.forEach(row => {
      const pId = row[colPtsId];
      const gId = row[colGroupId];
      const bVal = row[colBox];
      const loc = row[colLocation];
      const tVal = row[colPtsType];
      const dVal = row[colCreationDate];

      if (isEmpty(pId)) hasMissingPtsId = true;
      if (isEmpty(gId)) hasMissingPtsGroup = true;

      if (!isEmpty(gId)) ptsGroupsSet.add(String(gId).trim());
      if (!isEmpty(bVal) && !isEmpty(gId)) {
        boxGroupMap.set(String(bVal).trim(), String(gId).trim());
      }
      if (!isEmpty(tVal)) {
        const parsed = parsePtsType(tVal);
        if (parsed) ptsTypesSet.add(parsed.code);
      }
      if (!isEmpty(loc)) locationsSet.add(String(loc).trim());

      const dtInfo = formatDate(dVal);
      if (dtInfo.timestamp > 0 && dtInfo.timestamp < earliestTimestamp) {
        earliestTimestamp = dtInfo.timestamp;
        earliestDateStr = dtInfo.displayDate;
      }
    });

    const isExcludedForGroupKpi = hasMissingPtsId || hasMissingPtsGroup;
    if (isExcludedForGroupKpi) paletteWithoutPtsCount++;

    const locationsStr = Array.from(locationsSet).join(', ');

    // Calculate carton-level distribution of wms_pts_group_id on this palette
    const groupCartonCounts = new Map<string, number>();
    boxGroupMap.forEach((groupId) => {
      groupCartonCounts.set(groupId, (groupCartonCounts.get(groupId) || 0) + 1);
    });

    const totalCartonsWithGroup = boxGroupMap.size;
    let groupsStr = '-';
    let groupsTooltip = '-';

    if (totalCartonsWithGroup > 0) {
      const sortedGroups = Array.from(groupCartonCounts.entries()).map(([gId, count]) => {
        const pct = Math.round((count / totalCartonsWithGroup) * 100);
        return { gId, count, pct };
      }).sort((a, b) => b.count - a.count);

      groupsStr = sortedGroups.map(item => `${item.gId} (${item.pct}%)`).join(', ');
      groupsTooltip = `${sortedGroups.map(item => `${item.gId} : ${item.count} carton${item.count > 1 ? 's' : ''}`).join(' | ')} (Total : ${totalCartonsWithGroup} carton${totalCartonsWithGroup > 1 ? 's' : ''})`;
    } else if (ptsGroupsSet.size > 0) {
      groupsStr = Array.from(ptsGroupsSet).join(', ');
      groupsTooltip = `Groupes présents : ${groupsStr}`;
    }

    const ptsTypesLabels = Array.from(ptsTypesSet).map(c => {
      if (c === 1) return 'SUPPLIER (1)';
      if (c === 3) return 'REINJECTION (3)';
      if (c === 4) return 'OFFLINE (4)';
      if (c === 5) return 'ONLINE (5)';
      return String(c);
    }).join(', ');

    let status: 'MONO' | 'MULTI' | 'EXCLUE (Sans PTS)' = 'EXCLUE (Sans PTS)';
    let isMono = false;

    if (!isExcludedForGroupKpi) {
      isMono = ptsGroupsSet.size === 1;
      status = isMono ? 'MONO' : 'MULTI';
    }

    const paletteRecord: PaletteRecord = {
      paletteId: palId,
      locations: locationsStr || '-',
      ptsTypesList: ptsTypesLabels || 'SUPPLIER (1)',
      ptsTypeCodes: Array.from(ptsTypesSet),
      status,
      groups: groupsStr,
      groupsArray: Array.from(ptsGroupsSet),
      groupsTooltip,
      creationDate: earliestDateStr,
      timestamp: earliestTimestamp === Infinity ? 0 : earliestTimestamp,
      isExcluded: isExcludedForGroupKpi,
      isMono,
    };

    allPalettes.push(paletteRecord);

    if (!isExcludedForGroupKpi) {
      validPalettesMap.set(palId, { ptsGroups: ptsGroupsSet, ptsTypes: ptsTypesSet, rows });
    }
  });

  const paletteWithoutPtsPercentage = totalPalettes > 0 ? Number(((paletteWithoutPtsCount / totalPalettes) * 100).toFixed(1)) : 0;
  const validPalettesCount = validPalettesMap.size;

  let paletteMonoCount = 0;
  validPalettesMap.forEach(val => {
    if (val.ptsGroups.size === 1) paletteMonoCount++;
  });

  const paletteMonoPercentage = validPalettesCount > 0 ? Number(((paletteMonoCount / validPalettesCount) * 100).toFixed(1)) : 0;

  // PTS Type breakdown for palettes
  const paletteTypes: TypeMetric[] = [1, 3, 4, 5].map(code => {
    const name = code === 1 ? 'SUPPLIER (1)' : code === 3 ? 'REINJECTION (3)' : code === 4 ? 'OFFLINE (4)' : 'ONLINE (5)';
    let totalType = 0;
    let monoType = 0;

    validPalettesMap.forEach(val => {
      if (val.ptsTypes.has(code)) {
        totalType++;
        if (val.ptsGroups.size === 1) monoType++;
      }
    });

    return {
      code,
      name,
      total: totalType,
      monoCount: monoType,
      percentage: totalType > 0 ? Number(((monoType / totalType) * 100).toFixed(1)) : 0,
    };
  });

  // ==========================================
  // 4. AGRÉGATION CARTONS / BOX
  // ==========================================
  const boxesMap = new Map<string, { 
    hasMissingPtsId: boolean; 
    ptsIds: Set<string>; 
    ptsTypes: Set<number>; 
    palettes: Set<string>; 
    locations: Set<string>; 
    earliestTimestamp: number; 
    earliestDateStr: string 
  }>();

  cleanedRows.forEach(row => {
    const boxVal = row[colBox];
    if (isEmpty(boxVal)) return; // Ignorer complètement si box est vide
    const boxKey = String(boxVal).trim();
    if (!boxesMap.has(boxKey)) {
      boxesMap.set(boxKey, { 
        hasMissingPtsId: false, 
        ptsIds: new Set(), 
        ptsTypes: new Set(), 
        palettes: new Set(), 
        locations: new Set(), 
        earliestTimestamp: Infinity, 
        earliestDateStr: '-' 
      });
    }
    const boxObj = boxesMap.get(boxKey)!;
    const pId = row[colPtsId];
    const tVal = row[colPtsType];
    const palId = row[colPalette];
    const loc = row[colLocation];
    const dVal = row[colCreationDate];

    if (isEmpty(pId)) {
      boxObj.hasMissingPtsId = true;
    } else {
      boxObj.ptsIds.add(String(pId).trim());
    }

    if (!isEmpty(tVal)) {
      const parsed = parsePtsType(tVal);
      if (parsed) {
        boxObj.ptsTypes.add(parsed.code);
      }
    }

    if (!isEmpty(palId)) boxObj.palettes.add(String(palId).trim());
    if (!isEmpty(loc)) boxObj.locations.add(String(loc).trim());

    const dtInfo = formatDate(dVal);
    if (dtInfo.timestamp > 0 && dtInfo.timestamp < boxObj.earliestTimestamp) {
      boxObj.earliestTimestamp = dtInfo.timestamp;
      boxObj.earliestDateStr = dtInfo.displayDate;
    }
  });

  const boxRowsMap = new Map<string, RawRow[]>();
  cleanedRows.forEach(row => {
    const boxVal = row[colBox];
    if (isEmpty(boxVal)) return;
    const boxId = String(boxVal).trim();
    if (!boxRowsMap.has(boxId)) boxRowsMap.set(boxId, []);
    boxRowsMap.get(boxId)!.push(row);
  });

  const multiPtsBoxes: BoxRecord[] = [];
  const cartonMultiDetailRecords: CartonMultiDetailRecord[] = [];

  boxesMap.forEach((boxObj, boxId) => {
    if (!boxObj.hasMissingPtsId && boxObj.ptsIds.size > 1) {
      const ptsTypesArr = Array.from(boxObj.ptsTypes);
      const ptsTypesLabels = ptsTypesArr.map(c => {
        if (c === 1) return 'SUPPLIER (1)';
        if (c === 3) return 'REINJECTION (3)';
        if (c === 4) return 'OFFLINE (4)';
        if (c === 5) return 'ONLINE (5)';
        return String(c);
      }).join(', ');

      const boxRows = boxRowsMap.get(boxId) || [];
      const totalLines = boxRows.length;
      const ptsIdCountMap = new Map<string, { count: number; groups: Set<string>; palettes: Set<string>; locations: Set<string> }>();

      boxRows.forEach(row => {
        const pId = row[colPtsId];
        if (isEmpty(pId)) return;
        const ptsIdStr = String(pId).trim();
        const gId = row[colGroupId];
        const palId = row[colPalette];
        const loc = row[colLocation];

        if (!ptsIdCountMap.has(ptsIdStr)) {
          ptsIdCountMap.set(ptsIdStr, {
            count: 0,
            groups: new Set(),
            palettes: new Set(),
            locations: new Set(),
          });
        }
        const entry = ptsIdCountMap.get(ptsIdStr)!;
        entry.count++;
        if (!isEmpty(gId)) entry.groups.add(String(gId).trim());
        if (!isEmpty(palId)) entry.palettes.add(String(palId).trim());
        if (!isEmpty(loc)) entry.locations.add(String(loc).trim());
      });

      const sortedPtsIds = Array.from(ptsIdCountMap.entries()).map(([ptsId, data]) => {
        const pct = totalLines > 0 ? Math.round((data.count / totalLines) * 100) : 0;
        return {
          ptsId,
          count: data.count,
          pct,
          groups: Array.from(data.groups).join(', ') || '-',
          palettes: Array.from(data.palettes).join(', ') || Array.from(boxObj.palettes).join(', '),
          locations: Array.from(data.locations).join(', ') || Array.from(boxObj.locations).join(', ')
        };
      }).sort((a, b) => b.count - a.count);

      const ptsIdsList = sortedPtsIds.map(item => `${item.ptsId} (${item.pct}%)`).join(', ');
      const ptsIdsTooltip = `${sortedPtsIds.map(item => `${item.ptsId} : ${item.count} pièce${item.count > 1 ? 's' : ''}`).join(' | ')} (Total : ${totalLines} pièce${totalLines > 1 ? 's' : ''})`;

      multiPtsBoxes.push({
        boxId,
        palettes: Array.from(boxObj.palettes).join(', ') || '-',
        locations: Array.from(boxObj.locations).join(', ') || '-',
        ptsTypesList: ptsTypesLabels || '-',
        ptsTypeCodes: ptsTypesArr,
        ptsIdCount: boxObj.ptsIds.size,
        ptsIdsList: ptsIdsList || Array.from(boxObj.ptsIds).join(', '),
        ptsIdsTooltip: ptsIdsTooltip || undefined,
        creationDate: boxObj.earliestDateStr,
        timestamp: boxObj.earliestTimestamp === Infinity ? 0 : boxObj.earliestTimestamp,
      });

      sortedPtsIds.forEach(item => {
        cartonMultiDetailRecords.push({
          box: boxId,
          pallet: item.palettes,
          location: item.locations,
          ptsTypes: ptsTypesLabels || '-',
          ptsId: item.ptsId,
          ptsGroup: item.groups,
          nbPieces: item.count,
          pourcentage: item.pct,
          creationDate: boxObj.earliestDateStr,
        });
      });
    }
  });

  const allBoxes = Array.from(boxesMap.values());
  const totalBoxes = allBoxes.length;
  const excludedBoxes = allBoxes.filter(b => b.hasMissingPtsId).length;
  const validBoxes = allBoxes.filter(b => !b.hasMissingPtsId);
  const monoBoxes = validBoxes.filter(b => b.ptsIds.size === 1);

  const cartonWithoutPtsCount = excludedBoxes;
  const cartonWithoutPtsPercentage = totalBoxes > 0 ? Number(((excludedBoxes / totalBoxes) * 100).toFixed(1)) : 0;
  const validCartonsCount = validBoxes.length;
  const cartonMonoCount = monoBoxes.length;
  const cartonMonoPercentage = validCartonsCount > 0 ? Number(((cartonMonoCount / validCartonsCount) * 100).toFixed(1)) : 0;

  const cartonRecordsMap = new Map<string, { pallet: string; box: string; location: string; ptsGroups: string; ptsTypes: string; creationDate: string }>();
  cleanedRows.forEach(row => {
    const palId = String(row[colPalette] || '').trim();
    const boxVal = row[colBox];
    if (isEmpty(palId) || isEmpty(boxVal)) return;
    const boxId = String(boxVal).trim();
    const key = `${palId}|||${boxId}`;

    const gId = row[colGroupId];
    const loc = row[colLocation];
    const tVal = row[colPtsType];
    const dVal = row[colCreationDate];

    const parsedType = parsePtsType(tVal);
    const ptsTypeLabel = parsedType ? parsedType.label : (!isEmpty(tVal) ? String(tVal).trim() : 'SUPPLIER (1)');
    const dtInfo = formatDate(dVal);

    if (!cartonRecordsMap.has(key)) {
      cartonRecordsMap.set(key, {
        pallet: palId,
        box: boxId,
        location: !isEmpty(loc) ? String(loc).trim() : '-',
        ptsGroups: !isEmpty(gId) ? String(gId).trim() : '-',
        ptsTypes: ptsTypeLabel,
        creationDate: dtInfo.displayDate,
      });
    }
  });

  const cartonRecords: CartonRecord[] = [];
  cartonRecordsMap.forEach((rec, key) => {
    const [, boxId] = key.split('|||');
    const boxObj = boxesMap.get(boxId);
    let statutCarton: 'MONO' | 'MULTI' | 'SANS PTS' = 'MONO';
    if (boxObj) {
      if (boxObj.hasMissingPtsId) {
        statutCarton = 'SANS PTS';
      } else if (boxObj.ptsIds.size > 1) {
        statutCarton = 'MULTI';
      } else {
        statutCarton = 'MONO';
      }
    }
    cartonRecords.push({
      ...rec,
      statutCarton
    });
  });

  const cartonTypes: TypeMetric[] = [1, 3, 4, 5].map(code => {
    const name = code === 1 ? 'SUPPLIER (1)' : code === 3 ? 'REINJECTION (3)' : code === 4 ? 'OFFLINE (4)' : 'ONLINE (5)';
    const validForType = validBoxes.filter(b => b.ptsTypes.has(code));
    const monoForType = validForType.filter(b => b.ptsIds.size === 1);
    const totalType = validForType.length;
    const monoType = monoForType.length;

    return {
      code,
      name,
      total: totalType,
      monoCount: monoType,
      percentage: totalType > 0 ? Number(((monoType / totalType) * 100).toFixed(1)) : 0,
    };
  });

  return {
    totalPalettes,
    paletteWithoutPtsCount,
    paletteWithoutPtsPercentage,
    validPalettesCount,
    paletteMonoCount,
    paletteMonoPercentage,
    paletteTypes,

    totalBoxes,
    cartonWithoutPtsCount,
    cartonWithoutPtsPercentage,
    validCartonsCount,
    cartonMonoCount,
    cartonMonoPercentage,
    cartonTypes,

    allPalettes,
    multiPtsPalettes: allPalettes.filter(p => p.status === 'MULTI'),
    multiPtsBoxes,
    cartonRecords,
    cartonMultiDetailRecords,
  };
}

export function generateConsolidatedWorkbook(analysis: AnalysisResult): Uint8Array {
  const wb = XLSX.utils.book_new();

  const wsPalettes = XLSX.utils.json_to_sheet(analysis.allPalettes.map(p => ({
    'Palette': p.paletteId,
    'Emplacement': p.locations,
    'Orientation (PTS Type)': p.ptsTypesList,
    'Statut': p.status,
    'Groupes PTS': p.groups,
    'Date de Création': p.creationDate,
  })));
  XLSX.utils.book_append_sheet(wb, wsPalettes, 'Palettes_Detail');

  const wsMultiBoxes = XLSX.utils.json_to_sheet((analysis.multiPtsBoxes || []).map(b => ({
    'Carton': b.boxId,
    'Palette associée': b.palettes,
    'Emplacement': b.locations,
    'Orientation (PTS Type)': b.ptsTypesList,
    'Nb PTS ID': b.ptsIdCount,
    'PTS IDs présents': b.ptsIdsList,
    'Date de Création': b.creationDate,
  })));
  XLSX.utils.book_append_sheet(wb, wsMultiBoxes, 'Cartons_MULTI_PTS');

  if (analysis.cartonMultiDetailRecords && analysis.cartonMultiDetailRecords.length > 0) {
    const wsMultiDetail = XLSX.utils.json_to_sheet(analysis.cartonMultiDetailRecords.map(r => ({
      'Carton': r.box,
      'Palette associée': r.pallet,
      'Emplacement': r.location,
      'Orientation (PTS Type)': r.ptsTypes,
      'PTS ID': r.ptsId,
      'Groupe PTS': r.ptsGroup,
      'Nb pièces (lignes)': r.nbPieces,
      '% dans le carton': r.pourcentage,
      'Date de Création': r.creationDate,
    })));
    XLSX.utils.book_append_sheet(wb, wsMultiDetail, 'Cartons_MULTI_Detail');
  }

  const kpiSummary = [
    { 'Métrique': 'Total Palettes', 'Valeur': analysis.totalPalettes },
    { 'Métrique': '% Palettes sans PTS', 'Valeur': `${analysis.paletteWithoutPtsPercentage}%` },
    { 'Métrique': '% PTS GROUP MONO', 'Valeur': `${analysis.paletteMonoPercentage}%` },
    { 'Métrique': 'Total Cartons', 'Valeur': analysis.totalBoxes },
    { 'Métrique': '% Cartons sans PTS', 'Valeur': `${analysis.cartonWithoutPtsPercentage}%` },
    { 'Métrique': '% PTS ID MONO', 'Valeur': `${analysis.cartonMonoPercentage}%` },
  ];
  const wsKpi = XLSX.utils.json_to_sheet(kpiSummary);
  XLSX.utils.book_append_sheet(wb, wsKpi, 'Synthese_KPI');

  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  return new Uint8Array(buf);
}

export function validateHeaders(headers: any[]): { isValid: boolean; missingColumns: string[]; detectedColumns: string[] } {
  const normHeaders = (headers || []).map(h => h ? String(h).trim().toLowerCase().replace(/^\uFEFF/, '').replace(/[^a-z0-9]/g, '') : '');
  
  const requiredGroups = [
    ['pallet', 'palette', 'paletteid', 'lpn', 'container'],
    ['box', 'boxid', 'carton', 'cartonid'],
    ['location', 'emplacement', 'loc'],
    ['wmsptsid', 'ptsid', 'wmspts'],
    ['wmsptstype', 'ptstype', 'type'],
    ['wmsptsgroupid', 'ptsgroupid', 'groupid']
  ];

  const missingColumns: string[] = [];
  const requiredLabels = ['pallet / palette', 'box / carton', 'location', 'wms_pts_id', 'wms_pts_type', 'wms_pts_group_id'];

  requiredGroups.forEach((group, idx) => {
    const found = group.some(req => normHeaders.some(h => h.includes(req) || req.includes(h)));
    if (!found) {
      missingColumns.push(requiredLabels[idx]);
    }
  });

  return {
    isValid: missingColumns.length === 0,
    missingColumns,
    detectedColumns: (headers || []).map(h => String(h).trim()).filter(Boolean)
  };
}

export async function processPtsDataAsync(
  rawData: RawRow[], 
  headersRow: any[],
  onProgress: (percent: number, stepText: string) => void
): Promise<AnalysisResult> {
  if (!rawData || rawData.length === 0) {
    throw new Error("Le fichier source est vide ou invalide.");
  }

  const validation = validateHeaders(headersRow);
  if (!validation.isValid) {
    const errObj: any = new Error("Colonnes obligatoires manquantes dans le fichier source.");
    errObj.missingColumns = validation.missingColumns;
    errObj.detectedColumns = validation.detectedColumns;
    throw errObj;
  }

  onProgress(10, "Lecture du fichier...");
  await new Promise(r => setTimeout(r, 10));

  const headers = headersRow.map(h => String(h || '').trim());
  const colLocation = findColumn(headers, ['location', 'emplacement', 'loc']) || headers[1] || 'location';
  const totalRows = rawData.length;
  const cleanedRows: RawRow[] = [];
  const chunkSize = 25000;

  for (let i = 0; i < totalRows; i += chunkSize) {
    const chunk = rawData.slice(i, i + chunkSize);
    const validChunk = chunk.filter(row => !isEmpty(row[colLocation]));
    cleanedRows.push(...validChunk);

    const percent = Math.min(85, Math.round(20 + ((i + chunk.length) / totalRows) * 65));
    onProgress(percent, `Analyse des lignes (${i + chunk.length} / ${totalRows} lignes traitées)...`);
    await new Promise(r => setTimeout(r, 0));
  }

  onProgress(88, "Calcul des KPIs Palettes & Cartons...");
  await new Promise(r => setTimeout(r, 10));

  const result = processPtsData(cleanedRows);

  onProgress(95, "Sauvegarde dans l'historique...");
  await new Promise(r => setTimeout(r, 10));

  onProgress(100, "Terminé !");
  await new Promise(r => setTimeout(r, 10));

  return result;
}
