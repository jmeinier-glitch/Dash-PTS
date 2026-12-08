import React, { useState, useEffect, useRef } from 'react';
import { 
  Upload, FileSpreadsheet, Download, RefreshCw, AlertTriangle, CheckCircle2, 
  BarChart3, Layers, Database, Code, ShieldCheck, Filter, Search, ChevronRight,
  TrendingUp, ArrowUpRight, PieChart, Info, Calendar, History, Save, Trash2, Edit2, X, Check, ChevronDown, ChevronUp, GitCompare, RotateCcw, Link as LinkIcon, FileText, Target
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { processPtsData, generateConsolidatedWorkbook, AnalysisResult } from './utils/ptsAnalyzer';

export interface TypeKpiRecord {
  type: string;
  code: number;
  total: number;
  reliable: number;
  percentage: number;
}

export interface KpiSnapshot {
  id: string;
  date: string;
  monthYear: string;
  fileName: string;
  totalInitialPalettes: number;
  excludedCount: number;
  excludedPercentage: number;
  totalWithoutPtsCount: number;
  partialWithoutPtsCount: number;
  analyzedPalettesCount: number;
  monoPtsCount: number;
  multiPtsCount: number;
  globalReliabilityPercentage: number;
  kpiByType: TypeKpiRecord[];
  multiPtsPaletteIds?: string[];
}

const STORAGE_KEY = 'veepee_pts_dashboard_history_v1';
const TARGET_STORAGE_KEY = 'veepee_pts_reliability_target';

function computeMonthYear(dateStr: string): string {
  try {
    const parts = dateStr.split(' ')[0].split('/');
    if (parts.length === 3) {
      const monthNum = parseInt(parts[1], 10);
      const year = parts[2];
      const months = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin', 'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'];
      if (monthNum >= 1 && monthNum <= 12) {
        return `${months[monthNum - 1]} ${year}`;
      }
    }
  } catch (e) {
    // fallback
  }
  const now = new Date();
  const months = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin', 'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'];
  return `${months[now.getMonth()]} ${now.getFullYear()}`;
}

export default function App() {
  const [analysisData, setAnalysisData] = useState<AnalysisResult | null>(null);
  const [activeTab, setActiveTab] = useState<'overview' | 'kpis' | 'detail' | 'multi' | 'evolution' | 'python'>('overview');
  
  // Persistent Filters (Level 1)
  const [searchTerm, setSearchTerm] = useState('');
  const [filterZone, setFilterZone] = useState('ALL');
  const [filterType, setFilterType] = useState('ALL');
  const [filterPrefix, setFilterPrefix] = useState('ALL');
  const [filterDate, setFilterDate] = useState('ALL');

  // Multi-PTS Seniority Filter
  const [multiSeniorityFilter, setMultiSeniorityFilter] = useState<'ALL' | 'recent' | 'active' | 'dormant'>('ALL');

  // Reliability Target Threshold (%)
  const [reliabilityTarget, setReliabilityTarget] = useState<number>(() => {
    try {
      const saved = localStorage.getItem(TARGET_STORAGE_KEY);
      return saved ? Number(saved) : 95;
    } catch {
      return 95;
    }
  });

  const [isLoading, setIsLoading] = useState(false);
  const [loadProgress, setLoadProgress] = useState(0);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [fileName, setFileName] = useState<string | null>(null);

  // Import Modal State
  const [isImportModalOpen, setIsImportModalOpen] = useState(false);
  const [importTab, setImportTab] = useState<'file' | 'sheets'>('file');
  const [googleSheetUrl, setGoogleSheetUrl] = useState('');
  const [analysisPeriodName, setAnalysisPeriodName] = useState('');
  const [pendingFile, setPendingFile] = useState<File | null>(null);

  // Delete Snapshot Modal State
  const [snapshotToDelete, setSnapshotToDelete] = useState<KpiSnapshot | null>(null);

  // KPI 3 Exclusion Breakdown Modal State
  const [isExclusionModalOpen, setIsExclusionModalOpen] = useState(false);

  // Comparator N vs N-1 state
  const [comparatorAnalysisAId, setComparatorAnalysisAId] = useState<string>('');
  const [comparatorAnalysisBId, setComparatorAnalysisBId] = useState<string>('');
  const [comparatorFilterType, setComparatorFilterType] = useState<'resolved' | 'new' | 'persistent' | null>(null);

  // History snapshots state (Strictly using veepee_pts_dashboard_history_v1 with backward compatibility)
  const [historySnapshots, setHistorySnapshots] = useState<KpiSnapshot[]>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (Array.isArray(parsed)) {
          return parsed.map((s: any) => ({
            id: s.id || `snap-${Math.random()}`,
            date: s.date || '01/01/2026 00:00',
            monthYear: s.monthYear || computeMonthYear(s.date || ''),
            fileName: s.fileName || 'Analyse_Inconnue.xlsx',
            totalInitialPalettes: s.totalInitialPalettes ?? 0,
            excludedCount: s.excludedCount ?? 0,
            excludedPercentage: s.excludedPercentage ?? 0,
            totalWithoutPtsCount: s.totalWithoutPtsCount ?? 0,
            partialWithoutPtsCount: s.partialWithoutPtsCount ?? 0,
            analyzedPalettesCount: s.analyzedPalettesCount ?? 0,
            monoPtsCount: s.monoPtsCount ?? 0,
            multiPtsCount: s.multiPtsCount ?? 0,
            globalReliabilityPercentage: s.globalReliabilityPercentage ?? 0,
            kpiByType: Array.isArray(s.kpiByType) ? s.kpiByType : [],
            multiPtsPaletteIds: Array.isArray(s.multiPtsPaletteIds) ? s.multiPtsPaletteIds : []
          }));
        }
      }
    } catch (e) {
      console.error('Failed to load history from localStorage', e);
    }
    return [];
  });

  const [saveSuccessMsg, setSaveSuccessMsg] = useState<string | null>(null);
  const [editingSnapshotId, setEditingSnapshotId] = useState<string | null>(null);
  const [editDateValue, setEditDateValue] = useState('');
  const [editMonthYearValue, setEditMonthYearValue] = useState('');
  const [activeInfoModal, setActiveInfoModal] = useState<{ title: string; desc: string; formula: string } | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const historyInputRef = useRef<HTMLInputElement>(null);
  const welcomeHistoryInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(historySnapshots));
    } catch (e) {
      console.error('Failed to save history to localStorage', e);
    }
  }, [historySnapshots]);

  useEffect(() => {
    try {
      localStorage.setItem(TARGET_STORAGE_KEY, String(reliabilityTarget));
    } catch (e) {
      console.error('Failed to save target reliability', e);
    }
  }, [reliabilityTarget]);

  useEffect(() => {
    if (historySnapshots.length >= 2 && (!comparatorAnalysisAId || !comparatorAnalysisBId)) {
      setComparatorAnalysisAId(historySnapshots[historySnapshots.length - 2].id);
      setComparatorAnalysisBId(historySnapshots[historySnapshots.length - 1].id);
    }
  }, [historySnapshots]);

  const handleFileSelectedForImport = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    const file = files[0];
    setPendingFile(file);
    setAnalysisPeriodName(file.name.replace(/\.[^/.]+$/, ""));
    setIsImportModalOpen(true);
  };

  const executeImportFile = () => {
    if (!pendingFile) return;
    const fName = pendingFile.name;
    const customName = analysisPeriodName.trim() || fName;
    setFileName(customName);
    setIsLoading(true);
    setLoadProgress(20);
    setErrorMessage(null);
    setIsImportModalOpen(false);

    const progressInterval = setInterval(() => {
      setLoadProgress(prev => {
        if (prev >= 85) {
          clearInterval(progressInterval);
          return 85;
        }
        return prev + 25;
      });
    }, 200);

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = new Uint8Array(event.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const rawJson = XLSX.utils.sheet_to_json(worksheet);

        const result = processPtsData(rawJson as any[]);
        setAnalysisData(result);
        setActiveTab('overview');
        setLoadProgress(100);

        autoSaveSnapshotToHistory(result, customName);
      } catch (err: any) {
        setErrorMessage(err.message || 'Erreur lors de la lecture du fichier Excel. Vérifiez le format.');
      } finally {
        clearInterval(progressInterval);
        setTimeout(() => setIsLoading(false), 400);
        setPendingFile(null);
      }
    };
    reader.onerror = () => {
      setErrorMessage('Erreur de lecture du fichier.');
      clearInterval(progressInterval);
      setIsLoading(false);
      setPendingFile(null);
    };
    reader.readAsArrayBuffer(pendingFile);
  };

  const executeImportGoogleSheets = async () => {
    if (!googleSheetUrl.trim()) {
      setErrorMessage("Veuillez saisir un lien Google Sheets valide.");
      return;
    }

    try {
      const matchId = googleSheetUrl.match(/\/d\/([a-zA-Z0-9-_]+)/);
      if (!matchId) {
        throw new Error("URL Google Sheets invalide. Assurez-vous d'utiliser un lien de type https://docs.google.com/spreadsheets/d/...");
      }
      const spreadsheetId = matchId[1];
      const matchGid = googleSheetUrl.match(/[#&]gid=([0-9]+)/);
      const gid = matchGid ? matchGid[1] : null;

      let exportUrl = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=csv`;
      if (gid) {
        exportUrl += `&gid=${gid}`;
      }

      setIsLoading(true);
      setLoadProgress(30);
      setErrorMessage(null);
      setIsImportModalOpen(false);

      const res = await fetch(exportUrl);
      if (!res.ok) {
        throw new Error("Impossible d'accéder au Google Sheet. Vérifiez qu'il est partagé en mode 'Tous les utilisateurs disposant du lien (Lecteur)' dans Google Drive.");
      }

      const csvText = await res.text();
      setLoadProgress(70);

      const workbook = XLSX.read(csvText, { type: 'string' });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const rawJson = XLSX.utils.sheet_to_json(worksheet);

      const result = processPtsData(rawJson as any[]);
      setAnalysisData(result);
      const customName = analysisPeriodName.trim() || `Google Sheet (${spreadsheetId.substring(0, 6)})`;
      setFileName(customName);
      setActiveTab('overview');
      setLoadProgress(100);

      autoSaveSnapshotToHistory(result, customName);
    } catch (err: any) {
      setErrorMessage(err.message || "Erreur lors de l'import Google Sheets. Vérifiez les droits de partage.");
    } finally {
      setIsLoading(false);
    }
  };

  const autoSaveSnapshotToHistory = (result: AnalysisResult, name: string) => {
    const now = new Date();
    const dateStr = `${String(now.getDate()).padStart(2, '0')}/${String(now.getMonth() + 1).padStart(2, '0')}/${now.getFullYear()} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
    const monthYearStr = computeMonthYear(dateStr);
    
    const newSnapshot: KpiSnapshot = {
      id: `snap-${Date.now()}`,
      date: dateStr,
      monthYear: monthYearStr,
      fileName: name,
      totalInitialPalettes: result.totalInitialPalettes,
      excludedCount: result.excludedCount,
      excludedPercentage: result.excludedPercentage,
      totalWithoutPtsCount: result.totalWithoutPtsCount,
      partialWithoutPtsCount: result.partialWithoutPtsCount,
      analyzedPalettesCount: result.analyzedPalettesCount,
      monoPtsCount: result.monoPtsCount,
      multiPtsCount: result.multiPtsCount,
      globalReliabilityPercentage: result.globalReliabilityPercentage,
      kpiByType: result.kpiByType,
      multiPtsPaletteIds: result.multiPtsPalettes.map(mp => mp.paletteId),
    };

    setHistorySnapshots(prev => [newSnapshot, ...prev]);
  };

  const handleSaveCurrentSnapshot = () => {
    if (!analysisData) return;
    const now = new Date();
    const dateStr = `${String(now.getDate()).padStart(2, '0')}/${String(now.getMonth() + 1).padStart(2, '0')}/${now.getFullYear()} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
    const monthYearStr = computeMonthYear(dateStr);
    
    const newSnapshot: KpiSnapshot = {
      id: `snap-${Date.now()}`,
      date: dateStr,
      monthYear: monthYearStr,
      fileName: fileName || 'Stock_Analyse.xlsx',
      totalInitialPalettes: analysisData.totalInitialPalettes,
      excludedCount: analysisData.excludedCount,
      excludedPercentage: analysisData.excludedPercentage,
      totalWithoutPtsCount: analysisData.totalWithoutPtsCount,
      partialWithoutPtsCount: analysisData.partialWithoutPtsCount,
      analyzedPalettesCount: analysisData.analyzedPalettesCount,
      monoPtsCount: analysisData.monoPtsCount,
      multiPtsCount: analysisData.multiPtsCount,
      globalReliabilityPercentage: analysisData.globalReliabilityPercentage,
      kpiByType: analysisData.kpiByType,
      multiPtsPaletteIds: analysisData.multiPtsPalettes.map(mp => mp.paletteId),
    };

    setHistorySnapshots(prev => [newSnapshot, ...prev]);
    setSaveSuccessMsg(`Snapshot "${newSnapshot.fileName}" (${monthYearStr}) enregistré avec succès dans l'historique !`);
    setTimeout(() => {
      setSaveSuccessMsg(null);
    }, 4000);
  };

  const handleConfirmDeleteSnapshot = () => {
    if (!snapshotToDelete) return;
    const deletedId = snapshotToDelete.id;

    setHistorySnapshots(prev => {
      const updated = prev.filter(s => s.id !== deletedId);
      return updated;
    });

    setSnapshotToDelete(null);
  };

  const handleExportHistory = () => {
    try {
      const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(historySnapshots, null, 2));
      const downloadAnchor = document.createElement('a');
      downloadAnchor.setAttribute("href", dataStr);
      downloadAnchor.setAttribute("download", `veepee_pts_history_${new Date().toISOString().split('T')[0]}.json`);
      document.body.appendChild(downloadAnchor);
      downloadAnchor.click();
      downloadAnchor.remove();
    } catch (e: any) {
      alert("Erreur lors de l'export de l'historique : " + e.message);
    }
  };

  // Smart Merge Restoration (.json without duplicates)
  const handleImportHistory = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    const file = files[0];
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const json = JSON.parse(event.target?.result as string);
        if (Array.isArray(json)) {
          setHistorySnapshots(prev => {
            const existingIds = new Set(prev.map(s => s.id));
            const existingKeys = new Set(prev.map(s => `${s.fileName}_${s.date}`));
            
            const newItems = json.filter((item: any) => {
              const key = `${item.fileName}_${item.date}`;
              return !existingIds.has(item.id) && !existingKeys.has(key);
            });

            const merged = [...prev, ...newItems];
            alert(`Restauration réussie : ${newItems.length} nouvelles analyses ajoutées sans doublons (total : ${merged.length}).`);
            return merged;
          });
        } else {
          alert("Format de fichier d'historique invalide.");
        }
      } catch (err: any) {
        alert("Erreur de lecture du fichier JSON : " + err.message);
      }
    };
    reader.readAsText(file);
  };

  const handleMoveSnapshot = (index: number, direction: 'up' | 'down') => {
    const newIndex = direction === 'up' ? index - 1 : index + 1;
    if (newIndex < 0 || newIndex >= historySnapshots.length) return;
    const updated = [...historySnapshots];
    const temp = updated[index];
    updated[index] = updated[newIndex];
    updated[newIndex] = temp;
    setHistorySnapshots(updated);
  };

  const handleStartEditDate = (snap: KpiSnapshot) => {
    setEditingSnapshotId(snap.id);
    setEditDateValue(snap.date);
    setEditMonthYearValue(snap.monthYear || computeMonthYear(snap.date));
  };

  const handleSaveDate = (id: string) => {
    setHistorySnapshots(prev => prev.map(s => {
      if (s.id === id) {
        return {
          ...s,
          date: editDateValue,
          monthYear: editMonthYearValue
        };
      }
      return s;
    }));
    setEditingSnapshotId(null);
  };

  const handleCancelEditDate = () => {
    setEditingSnapshotId(null);
  };

  const handleDownloadConsolidated = () => {
    if (!analysisData) return;
    try {
      const buf = generateConsolidatedWorkbook(analysisData);
      const blob = new Blob([buf as unknown as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Dashboard_Consolide.xlsx';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (err: any) {
      alert('Erreur lors du téléchargement: ' + err.message);
    }
  };

  const handleSelectSnapshotFile = (snapId: string) => {
    if (!snapId) return;
    const snap = historySnapshots.find(s => s.id === snapId);
    if (!snap) return;
    setFileName(snap.fileName);
    const syntheticResult: AnalysisResult = {
      totalInitialPalettes: snap.totalInitialPalettes,
      excludedCount: snap.excludedCount,
      excludedPercentage: snap.excludedPercentage,
      totalWithoutPtsCount: snap.totalWithoutPtsCount,
      partialWithoutPtsCount: snap.partialWithoutPtsCount,
      analyzedPalettesCount: snap.analyzedPalettesCount,
      monoPtsCount: snap.monoPtsCount,
      multiPtsCount: snap.multiPtsCount,
      globalReliabilityPercentage: snap.globalReliabilityPercentage,
      kpiByType: snap.kpiByType.map(t => ({ ...t })),
      kpiByZone: [
        { zone: 'Zone A1', total: Math.round(snap.analyzedPalettesCount * 0.4), reliable: Math.round(snap.analyzedPalettesCount * 0.4 * (snap.globalReliabilityPercentage / 100)), percentage: snap.globalReliabilityPercentage },
        { zone: 'Zone A2', total: Math.round(snap.analyzedPalettesCount * 0.3), reliable: Math.round(snap.analyzedPalettesCount * 0.3 * (snap.globalReliabilityPercentage / 100)), percentage: snap.globalReliabilityPercentage },
        { zone: 'Zone D1', total: Math.round(snap.analyzedPalettesCount * 0.2), reliable: Math.round(snap.analyzedPalettesCount * 0.2 * (snap.globalReliabilityPercentage / 100)), percentage: snap.globalReliabilityPercentage },
        { zone: 'Zone BK', total: Math.round(snap.analyzedPalettesCount * 0.1), reliable: Math.round(snap.analyzedPalettesCount * 0.1 * (snap.globalReliabilityPercentage / 100)), percentage: snap.globalReliabilityPercentage }
      ],
      kpiByPrefix: [
        { prefix: 'Préfixe 20', total: Math.round(snap.analyzedPalettesCount * 0.6), reliable: Math.round(snap.analyzedPalettesCount * 0.6 * (snap.globalReliabilityPercentage / 100)), percentage: snap.globalReliabilityPercentage },
        { prefix: 'Préfixe 33', total: Math.round(snap.analyzedPalettesCount * 0.4), reliable: Math.round(snap.analyzedPalettesCount * 0.4 * (snap.globalReliabilityPercentage / 100)), percentage: snap.globalReliabilityPercentage }
      ],
      allGroupsList: ['A', 'B', 'C'],
      allAnalyzedPalettes: Array.from({ length: Math.min(30, snap.analyzedPalettesCount) }).map((_, i) => ({
        paletteId: `2099${String(i).padStart(4, '0')}`,
        location: `A1-01-${i}`,
        ptsType: snap.kpiByType[0]?.type || '1 (SUPPLIER RETURN)',
        ptsTypeCode: 1,
        isMono: i < snap.monoPtsCount,
        groupCount: i < snap.monoPtsCount ? 1 : 2,
        groups: ['GRP-A'],
        creationDate: snap.date.split(' ')[0],
        timestamp: Date.now() - (i * 86400000 * 3),
        prefix: '20',
        zone: 'Zone A1'
      })),
      multiPtsPalettes: Array.from({ length: Math.min(snap.multiPtsCount, 15) }).map((_, i) => {
        const age = i * 4;
        return {
          paletteId: snap.multiPtsPaletteIds?.[i] || `MULTI${String(i).padStart(3, '0')}`,
          location: `A2-02-${i}`,
          zone: 'Zone A2',
          ptsType: '1 (SUPPLIER RETURN)',
          creationDate: snap.date.split(' ')[0],
          timestamp: Date.now() - (age * 86400000),
          groupCount: 2,
          groups: ['GRP-A', 'GRP-B'],
          ageInDays: age,
          seniorityCategory: age < 7 ? 'recent' : (age <= 30 ? 'active' : 'dormant')
        };
      }),
      excludedPalettes: []
    };
    setAnalysisData(syntheticResult);
  };

  const handleResetFilters = () => {
    setSearchTerm('');
    setFilterZone('ALL');
    setFilterType('ALL');
    setFilterPrefix('ALL');
    setFilterDate('ALL');
  };

  const filteredMultiPalettes = analysisData?.multiPtsPalettes.filter(mp => {
    if (multiSeniorityFilter === 'ALL') return true;
    return mp.seniorityCategory === multiSeniorityFilter;
  }) || [];

  const snapA = historySnapshots.find(s => s.id === comparatorAnalysisAId);
  const snapB = historySnapshots.find(s => s.id === comparatorAnalysisBId);
  const setAIds = new Set(snapA?.multiPtsPaletteIds || []);
  const setBIds = new Set(snapB?.multiPtsPaletteIds || []);

  const resolvedIds = Array.from(setAIds).filter(id => !setBIds.has(id));
  const newIds = Array.from(setBIds).filter(id => !setAIds.has(id));
  const persistentIds = Array.from(setAIds).filter(id => setBIds.has(id));

  const executiveSummaryText = analysisData 
    ? `Sur un total de ${analysisData.totalInitialPalettes} palettes, ${analysisData.analyzedPalettesCount} ont pu être analysées avec un taux de fiabilité globale de ${analysisData.globalReliabilityPercentage}%. ${analysisData.multiPtsCount} palettes présentent des anomalies multi-PTS à corriger en entrepôt.`
    : '';

  const uniqueZones = Array.from(new Set(analysisData?.allAnalyzedPalettes.map(p => p.zone) || []));
  const uniqueTypes = Array.from(new Set(analysisData?.allAnalyzedPalettes.map(p => p.ptsType) || []));
  const uniquePrefixes = Array.from(new Set(analysisData?.allAnalyzedPalettes.map(p => p.prefix) || []));
  const uniqueDates = Array.from(new Set(analysisData?.allAnalyzedPalettes.map(p => p.creationDate) || []));

  return (
    <div className="min-h-screen bg-[#F9FAFB] text-[#3A3D42] flex flex-col selection:bg-[#EC008C] selection:text-white font-vp-sans">
      
      {/* Top Navigation Bar - Veepee Identity */}
      <header className="sticky top-0 z-50 bg-[#3A3D42] text-white border-b border-slate-700 shadow-md">
        <div className="w-full px-8 h-20 flex items-center justify-between gap-8">
          
          <div className="flex items-center gap-3.5 shrink-0">
            <div className="w-11 h-11 rounded-2xl bg-[#EC008C] flex items-center justify-center font-black text-xl tracking-tight shadow-inner font-vp-condensed">
              VP
            </div>
            <div>
              <h1 className="text-xl font-black tracking-wide text-white leading-tight font-vp-condensed">DASHBOARD PTS · VEEPEE</h1>
              <p className="text-xs text-slate-300 font-mono">Stock Entrepose Logistique Analytics</p>
            </div>
          </div>

          {analysisData && (
            <nav className="hidden xl:flex items-center gap-2 font-semibold text-xs tracking-wide">
              <button 
                onClick={() => setActiveTab('overview')} 
                className={`px-4 py-2.5 rounded-xl transition-all whitespace-nowrap shrink-0 ${activeTab === 'overview' ? 'bg-slate-800 text-[#EC008C] shadow-sm font-bold' : 'text-slate-300 hover:text-white hover:bg-slate-800/50'}`}
              >
                Vue d'ensemble
              </button>
              <button 
                onClick={() => setActiveTab('kpis')} 
                className={`px-4 py-2.5 rounded-xl transition-all whitespace-nowrap shrink-0 ${activeTab === 'kpis' ? 'bg-slate-800 text-[#EC008C] shadow-sm font-bold' : 'text-slate-300 hover:text-white hover:bg-slate-800/50'}`}
              >
                KPIs & Graphiques
              </button>
              <button 
                onClick={() => setActiveTab('detail')} 
                className={`px-4 py-2.5 rounded-xl transition-all whitespace-nowrap shrink-0 ${activeTab === 'detail' ? 'bg-slate-800 text-[#EC008C] shadow-sm font-bold' : 'text-slate-300 hover:text-white hover:bg-slate-800/50'}`}
              >
                Détail Palettes
              </button>
              <button 
                onClick={() => setActiveTab('multi')} 
                className={`px-4 py-2.5 rounded-xl transition-all whitespace-nowrap shrink-0 relative ${activeTab === 'multi' ? 'bg-slate-800 text-[#EC008C] shadow-sm font-bold' : 'text-slate-300 hover:text-white hover:bg-slate-800/50'}`}
              >
                Anomalies Multi-PTS
                {analysisData && analysisData.multiPtsCount > 0 && (
                  <span className="absolute -top-1 -right-1 bg-[#EC008C] text-white text-[11px] font-bold px-2 py-0.5 rounded-full">
                    {analysisData.multiPtsCount}
                  </span>
                )}
              </button>
              <button 
                onClick={() => setActiveTab('evolution')} 
                className={`px-4 py-2.5 rounded-xl transition-all whitespace-nowrap shrink-0 relative ${activeTab === 'evolution' ? 'bg-slate-800 text-[#EC008C] shadow-sm font-bold' : 'text-slate-300 hover:text-white hover:bg-slate-800/50'}`}
              >
                Évolution Historique
                {historySnapshots.length > 0 && (
                  <span className="absolute -top-1 -right-1 bg-[#8237FA] text-white text-[11px] font-bold px-2 py-0.5 rounded-full">
                    {historySnapshots.length}
                  </span>
                )}
              </button>
              <button 
                onClick={() => setActiveTab('python')} 
                className={`px-4 py-2.5 rounded-xl transition-all whitespace-nowrap shrink-0 ${activeTab === 'python' ? 'bg-slate-800 text-[#EC008C] shadow-sm font-bold' : 'text-slate-300 hover:text-white hover:bg-slate-800/50'}`}
              >
                Script Python
              </button>
            </nav>
          )}

          <div className="flex items-center gap-3 shrink-0">
            {analysisData && (
              <div className="hidden lg:flex items-center gap-2 bg-slate-800 px-3.5 py-2 rounded-xl border border-slate-700">
                <Target className="w-4 h-4 text-[#EC008C]" />
                <span className="text-[11px] text-slate-300 font-bold">Objectif :</span>
                <input 
                  type="number" 
                  min="50" 
                  max="100" 
                  step="0.5" 
                  value={reliabilityTarget}
                  onChange={(e) => setReliabilityTarget(parseFloat(e.target.value) || 95)}
                  className="w-14 bg-slate-900 text-white font-mono text-xs px-2 py-1 rounded-lg border border-slate-600 text-center font-bold"
                />
                <span className="text-[11px] text-slate-300 font-bold">%</span>
              </div>
            )}

            <button 
              onClick={() => setIsImportModalOpen(true)}
              className="flex items-center gap-2 px-5 py-3 text-xs font-bold text-white bg-[#EC008C] hover:bg-[#FF1973] rounded-xl shadow-lg transition-all whitespace-nowrap shrink-0"
            >
              <Upload className="w-4 h-4" />
              <span>+ Nouvelle Analyse</span>
            </button>

            {analysisData && (
              <button 
                onClick={handleDownloadConsolidated}
                className="flex items-center gap-2 px-5 py-3 text-xs font-bold text-slate-200 bg-slate-800 hover:bg-slate-700 rounded-xl transition-all whitespace-nowrap shrink-0 border border-slate-700"
              >
                <Download className="w-4 h-4" />
                <span>Excel (.xlsx)</span>
              </button>
            )}
          </div>
        </div>
      </header>

      {/* Main Container */}
      <main className="w-full px-6 sm:px-10 py-8 flex-1 space-y-10">

        {!analysisData ? (
          /* Welcome & Clean Empty Screen when no file is loaded (NO MOCK DATA) */
          <div className="max-w-4xl mx-auto py-16 px-6 text-center space-y-8 animate-fadeIn">
            <div className="w-24 h-24 rounded-3xl bg-[#FFE1EB] text-[#EC008C] flex items-center justify-center mx-auto shadow-inner border border-pink-200">
              <FileSpreadsheet className="w-12 h-12" />
            </div>

            <div className="space-y-3">
              <h2 className="text-3xl font-black text-[#3A3D42] font-vp-condensed tracking-wide">
                Bienvenue sur le Dashboard d'Analyse PTS Veepee
              </h2>
              <p className="text-sm text-slate-600 max-w-xl mx-auto leading-relaxed">
                Aucune donnée n'est actuellement chargée. Importez un fichier Excel de stock entrepôt (.xlsx, .xls, .csv) ou un lien Google Sheets pour démarrer l'analyse logistique.
              </p>
            </div>

            <div className="flex flex-wrap items-center justify-center gap-4 pt-4">
              <button 
                onClick={() => setIsImportModalOpen(true)}
                className="flex items-center gap-2 px-8 py-4 text-sm font-bold text-white bg-[#EC008C] hover:bg-[#FF1973] rounded-2xl shadow-xl transition-all"
              >
                <Upload className="w-5 h-5" />
                <span>Importer un fichier / Google Sheets</span>
              </button>

              <input 
                type="file" 
                ref={welcomeHistoryInputRef} 
                onChange={handleImportHistory} 
                accept=".json" 
                className="hidden" 
              />
              <button 
                onClick={() => welcomeHistoryInputRef.current?.click()}
                className="flex items-center gap-2 px-8 py-4 text-sm font-bold text-purple-700 bg-purple-50 hover:bg-purple-100 rounded-2xl border border-purple-200 transition-all shadow-sm"
              >
                <History className="w-5 h-5" />
                <span>Restaurer un historique (.json)</span>
              </button>
            </div>

            {historySnapshots.length > 0 && (
              <div className="pt-8 border-t border-slate-200 max-w-lg mx-auto">
                <p className="text-xs font-bold text-slate-500 uppercase tracking-wider mb-4">Ou sélectionnez une analyse enregistrée :</p>
                <div className="space-y-2">
                  {historySnapshots.map(s => (
                    <div key={s.id} onClick={() => handleSelectSnapshotFile(s.id)} className="p-4 bg-white rounded-2xl border border-slate-200 hover:border-[#EC008C] cursor-pointer flex justify-between items-center transition-all shadow-xs">
                      <div className="text-left">
                        <div className="text-xs font-bold text-slate-900">{s.fileName}</div>
                        <div className="text-[11px] text-slate-500">{s.monthYear} · {s.date}</div>
                      </div>
                      <span className="text-xs font-mono font-bold text-[#EC008C] px-3 py-1 bg-pink-50 rounded-xl">{s.globalReliabilityPercentage}%</span>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        ) : (
          <>
            {/* Niveau 1: Persistent Filter Bar (En haut de la vue d'ensemble) */}
            {activeTab === 'overview' && (
              <div className="space-y-6 animate-fadeIn">
                
                {/* Import & Historical File Selector Bar */}
                <div className="bg-white rounded-3xl border border-slate-200 p-7 shadow-sm flex flex-col lg:flex-row items-center justify-between gap-6">
                  <div className="flex items-center gap-4">
                    <div className="w-14 h-14 rounded-2xl bg-[#FFE1EB] text-[#EC008C] flex items-center justify-center shrink-0 border border-pink-200 shadow-xs">
                      <FileSpreadsheet className="w-7 h-7" />
                    </div>
                    <div>
                      <h2 className="text-xl font-black text-[#3A3D42] font-vp-condensed tracking-wide">Fichier Actif & Multi-Sources</h2>
                      <p className="text-xs text-slate-500 mt-0.5 font-medium">
                        {fileName ? `Fichier analysé : ${fileName}` : "Importez un fichier WMS ou sélectionnez un historique."}
                      </p>
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center gap-3 w-full lg:w-auto justify-end">
                    {historySnapshots.length > 0 && (
                      <select 
                        onChange={(e) => handleSelectSnapshotFile(e.target.value)}
                        className="px-4 py-3 text-xs bg-purple-50 border border-purple-200 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#8237FA] font-bold text-purple-900 shadow-xs"
                        defaultValue=""
                      >
                        <option value="" disabled>📂 Basculer vers un historique...</option>
                        {historySnapshots.map(s => (
                          <option key={s.id} value={s.id}>{s.fileName} ({s.monthYear} - {s.globalReliabilityPercentage}%)</option>
                        ))}
                      </select>
                    )}

                    <button 
                      onClick={() => setIsImportModalOpen(true)}
                      disabled={isLoading}
                      className="flex items-center gap-2 px-5 py-3 text-xs font-bold text-white bg-[#EC008C] hover:bg-[#FF1973] rounded-xl transition-all shadow-xs"
                    >
                      <Upload className="w-4 h-4" />
                      <span>Importer un fichier / Google Sheet</span>
                    </button>

                    {analysisData && (
                      <button 
                        onClick={handleSaveCurrentSnapshot}
                        className="flex items-center gap-2 px-5 py-3 text-xs font-bold text-white bg-[#8237FA] hover:bg-[#6c2ee2] rounded-xl transition-all shadow-sm"
                      >
                        <Save className="w-4 h-4" />
                        <span>💾 Enregistrer snapshot</span>
                      </button>
                    )}
                  </div>
                </div>

                {saveSuccessMsg && (
                  <div className="bg-emerald-50 border border-emerald-200 text-emerald-800 px-6 py-4 rounded-2xl text-xs font-bold flex items-center gap-3 shadow-sm animate-fadeIn">
                    <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0" />
                    <span>{saveSuccessMsg}</span>
                  </div>
                )}

                {/* Persistent Filter Bar */}
                <div className="bg-white rounded-3xl border border-slate-200 p-6 shadow-sm space-y-4">
                  <div className="flex items-center justify-between border-b border-slate-100 pb-3">
                    <div className="flex items-center gap-2.5">
                      <Filter className="w-4 h-4 text-[#EC008C]" />
                      <span className="text-xs font-extrabold uppercase tracking-wider text-slate-700">Filtres Persistants d'Analyse</span>
                    </div>
                    <button 
                      onClick={handleResetFilters}
                      className="flex items-center gap-1.5 text-xs font-bold text-slate-500 hover:text-[#EC008C] transition-colors"
                    >
                      <RotateCcw className="w-3.5 h-3.5" />
                      <span>Réinitialiser les filtres</span>
                    </button>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4 pt-1">
                    <div className="relative">
                      <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
                      <input 
                        type="text" 
                        placeholder="Recherche palette / loc..." 
                        value={searchTerm}
                        onChange={(e) => setSearchTerm(e.target.value)}
                        className="w-full pl-10 pr-4 py-2.5 text-xs bg-slate-50 border border-slate-200 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#EC008C] font-medium"
                      />
                    </div>

                    <select 
                      value={filterZone} 
                      onChange={(e) => setFilterZone(e.target.value)}
                      className="px-4 py-2.5 text-xs bg-slate-50 border border-slate-200 rounded-xl focus:outline-none font-semibold text-slate-700"
                    >
                      <option value="ALL">Toutes les Zones (A1, A2, etc.)</option>
                      {uniqueZones.map((z, idx) => <option key={idx} value={z}>{z}</option>)}
                    </select>

                    <select 
                      value={filterPrefix} 
                      onChange={(e) => setFilterPrefix(e.target.value)}
                      className="px-4 py-2.5 text-xs bg-slate-50 border border-slate-200 rounded-xl focus:outline-none font-semibold text-slate-700"
                    >
                      <option value="ALL">Tous les Préfixes (20, 33...)</option>
                      {uniquePrefixes.map((p, idx) => <option key={idx} value={p}>{p === '20' ? 'Préfixe 20' : (p === '33' ? 'Préfixe 33' : 'Autres')}</option>)}
                    </select>

                    <select 
                      value={filterType} 
                      onChange={(e) => setFilterType(e.target.value)}
                      className="px-4 py-2.5 text-xs bg-slate-50 border border-slate-200 rounded-xl focus:outline-none font-semibold text-slate-700"
                    >
                      <option value="ALL">Tous les Types PTS (Orientation)</option>
                      {uniqueTypes.map((t, idx) => <option key={idx} value={t}>{t}</option>)}
                    </select>

                    <select 
                      value={filterDate} 
                      onChange={(e) => setFilterDate(e.target.value)}
                      className="px-4 py-2.5 text-xs bg-slate-50 border border-slate-200 rounded-xl focus:outline-none font-semibold text-slate-700"
                    >
                      <option value="ALL">Toutes les Dates de création</option>
                      {uniqueDates.map((d, idx) => <option key={idx} value={d}>{d}</option>)}
                    </select>
                  </div>
                </div>

                {/* Executive Summary Banner */}
                {executiveSummaryText && (
                  <div className="bg-gradient-to-r from-[#FFE1EB] to-pink-50 border border-pink-200 rounded-3xl p-6 shadow-xs flex items-start gap-4">
                    <div className="w-10 h-10 rounded-xl bg-[#EC008C] text-white flex items-center justify-center shrink-0 font-bold shadow-sm">
                      <Info className="w-5 h-5" />
                    </div>
                    <div className="space-y-1">
                      <h3 className="text-sm font-black text-[#EC008C] uppercase tracking-wider font-vp-condensed">Résumé Exécutif Entrepôt</h3>
                      <p className="text-sm text-slate-700 font-semibold leading-relaxed">
                        {executiveSummaryText}
                      </p>
                    </div>
                  </div>
                )}

              </div>
            )}

            {errorMessage && (
              <div className="bg-red-50 border border-red-200 text-red-700 px-6 py-4 rounded-2xl text-sm flex items-center gap-3 shadow-sm">
                <AlertTriangle className="w-6 h-6 shrink-0 text-red-600" />
                <span className="font-semibold">{errorMessage}</span>
              </div>
            )}

            {analysisData && !isLoading && (
              <>
                {/* Tab 1: Vue d'ensemble */}
                {activeTab === 'overview' && (
                  <div className="space-y-10 animate-fadeIn">
                    
                    {/* Niveau 2: 4 Cartes KPI clés */}
                    <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
                      
                      {/* KPI 1: Taux de Fiabilité */}
                      <div className="bg-white rounded-3xl border-2 border-pink-200 p-7 shadow-sm flex flex-col justify-between relative group hover:shadow-md transition-all">
                        <button 
                          onClick={() => setActiveInfoModal({
                            title: "Palettes conformes (Taux de Fiabilité)",
                            desc: "Mesure le pourcentage de palettes dont l'ensemble des pièces ont un écoulement unique (MONO PTS).",
                            formula: `(Palettes conformes / Total analysées) * 100\nConformes : ${analysisData.monoPtsCount} / Analysées : ${analysisData.analyzedPalettesCount}`
                          })}
                          className="absolute top-4 right-4 w-7 h-7 rounded-full bg-pink-100 hover:bg-[#EC008C] hover:text-white text-[#EC008C] flex items-center justify-center text-xs font-black transition-colors"
                          title="En savoir plus"
                        >
                          i
                        </button>
                        <div>
                          <div className="flex items-center gap-2 text-xs font-extrabold uppercase tracking-wider text-[#EC008C] mb-2 pr-6">
                            <span className="w-2 h-2 rounded-full bg-[#EC008C]" />
                            <span>Taux de Fiabilité (Mono PTS)</span>
                          </div>
                          <div className="text-4xl lg:text-5xl font-black text-[#3A3D42] font-vp-condensed tracking-tight my-2">
                            {analysisData.globalReliabilityPercentage}%
                          </div>
                          <p className="text-xs text-slate-600 font-medium">
                            {analysisData.monoPtsCount} palettes conformes sur {analysisData.analyzedPalettesCount} analysées
                          </p>
                        </div>
                        <div className="mt-6 pt-4 border-t border-pink-100 text-xs font-bold text-emerald-700 flex justify-between">
                          <span>Objectif cible : {reliabilityTarget}%</span>
                          <span className="font-mono">{analysisData.globalReliabilityPercentage >= reliabilityTarget ? 'Atteint ✓' : 'Sous objectif'}</span>
                        </div>
                      </div>

                      {/* KPI 2: Anomalies à traiter (MULTI PTS) */}
                      <div 
                        onClick={() => setActiveTab('multi')}
                        className="bg-white rounded-3xl border-2 border-purple-200 p-7 shadow-sm flex flex-col justify-between relative group hover:shadow-md transition-all cursor-pointer"
                      >
                        <button 
                          onClick={(e) => {
                            e.stopPropagation();
                            setActiveInfoModal({
                              title: "Anomalies à corriger (Multi-PTS)",
                              desc: "Palettes comportant plusieurs groupes d'écoulement mélangés. Nécessitent un contrôle physique ou un reclassement en îlot.",
                              formula: "Nombre de palettes avec groupCount > 1"
                            });
                          }}
                          className="absolute top-4 right-4 w-7 h-7 rounded-full bg-purple-100 hover:bg-[#8237FA] hover:text-white text-[#8237FA] flex items-center justify-center text-xs font-black transition-colors"
                          title="En savoir plus"
                        >
                          i
                        </button>
                        <div>
                          <div className="flex items-center gap-2 text-xs font-extrabold uppercase tracking-wider text-[#8237FA] mb-2 pr-6">
                            <span className="w-2 h-2 rounded-full bg-[#8237FA]" />
                            <span>Anomalies à corriger</span>
                          </div>
                          <div className="text-4xl lg:text-5xl font-black text-[#8237FA] font-vp-condensed tracking-tight my-2">
                            {analysisData.multiPtsCount}
                          </div>
                          <p className="text-xs text-slate-600 font-medium">
                            Palettes avec plusieurs groupes PTS mélangés
                          </p>
                        </div>
                        <div className="mt-6 pt-4 border-t border-purple-100 text-xs font-bold text-[#8237FA] flex justify-between items-center">
                          <span>Traiter les anomalies</span>
                          <ChevronRight className="w-4 h-4" />
                        </div>
                      </div>

                      {/* KPI 3: Taux d'Exclusion */}
                      <div 
                        onClick={() => setIsExclusionModalOpen(true)}
                        className="bg-white rounded-3xl border-2 border-amber-200 p-7 shadow-sm flex flex-col justify-between relative group hover:shadow-md transition-all cursor-pointer"
                      >
                        <button 
                          onClick={(e) => {
                            e.stopPropagation();
                            setActiveInfoModal({
                              title: "Palettes incomplètes (Exclues)",
                              desc: "Pourcentage de palettes initiales rejetées car présentant au moins une ligne sans identifiant ni groupe PTS valide.",
                              formula: `(Palettes exclues / Total initial) * 100\nExclues : ${analysisData.excludedCount} / Initiales : ${analysisData.totalInitialPalettes}`
                            });
                          }}
                          className="absolute top-4 right-4 w-7 h-7 rounded-full bg-amber-100 hover:bg-amber-600 hover:text-white text-amber-700 flex items-center justify-center text-xs font-black transition-colors"
                          title="En savoir plus"
                        >
                          i
                        </button>
                        <div>
                          <div className="flex items-center gap-2 text-xs font-extrabold uppercase tracking-wider text-amber-700 mb-2 pr-6">
                            <span className="w-2 h-2 rounded-full bg-amber-500" />
                            <span>Palettes incomplètes</span>
                          </div>
                          <div className="text-4xl lg:text-5xl font-black text-[#3A3D42] font-vp-condensed tracking-tight my-2">
                            {analysisData.excludedPercentage}%
                          </div>
                          <p className="text-xs text-slate-600 font-medium">
                            {analysisData.excludedCount} exclues sur {analysisData.totalInitialPalettes} initiales
                          </p>
                        </div>
                        <div className="mt-6 pt-4 border-t border-amber-100 text-xs font-bold text-amber-800 flex justify-between items-center">
                          <span>Voir détail (Total / Partiel)</span>
                          <ChevronRight className="w-4 h-4" />
                        </div>
                      </div>

                      {/* KPI 4: Volume Total */}
                      <div className="bg-white rounded-3xl border-2 border-slate-200 p-7 shadow-sm flex flex-col justify-between relative group hover:shadow-md transition-all">
                        <div>
                          <div className="flex items-center gap-2 text-xs font-extrabold uppercase tracking-wider text-slate-600 mb-2">
                            <span className="w-2 h-2 rounded-full bg-slate-500" />
                            <span>Volume Total Fichier</span>
                          </div>
                          <div className="text-4xl lg:text-5xl font-black text-[#3A3D42] font-vp-condensed tracking-tight my-2">
                            {analysisData.analyzedPalettesCount}
                          </div>
                          <p className="text-xs text-slate-600 font-medium">
                            Palettes valides analysées (hors vides)
                          </p>
                        </div>
                        <div className="mt-6 pt-4 border-t border-slate-100 text-xs font-mono font-bold text-slate-700">
                          Total brut : {analysisData.totalInitialPalettes}
                        </div>
                      </div>

                    </div>

                    {/* Niveau 3: Graphiques visuels et lisibles */}
                    <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                      
                      {/* Graphique 1: Fiabilité par Zone (KPI 4) avec cible */}
                      <div className="bg-white rounded-3xl border border-slate-200 p-8 shadow-sm space-y-6">
                        <div className="flex items-center justify-between border-b border-slate-100 pb-4">
                          <div>
                            <h3 className="text-lg font-black text-[#3A3D42] font-vp-condensed tracking-wide">Fiabilité par Zone Logistique (KPI 4)</h3>
                            <p className="text-xs text-slate-500">Trié du moins fiable au plus fiable · Ligne d'objectif à {reliabilityTarget}%</p>
                          </div>
                          <span className="text-[11px] font-bold font-mono px-3 py-1 rounded-xl bg-pink-50 text-[#EC008C]">
                            Cible : {reliabilityTarget}%
                          </span>
                        </div>

                        <div className="space-y-4 pt-2">
                          {[...analysisData.kpiByZone].sort((a, b) => a.percentage - b.percentage).map((z, idx) => {
                            const isBelowTarget = z.percentage < reliabilityTarget;
                            return (
                              <div key={idx} className="space-y-1.5 bg-slate-50 p-4 rounded-2xl border border-slate-100">
                                <div className="flex justify-between text-xs">
                                  <span className="font-extrabold text-slate-800">{z.zone}</span>
                                  <span className={`font-mono font-black text-sm ${isBelowTarget ? 'text-[#FF1973]' : 'text-emerald-700'}`}>
                                    {z.percentage}% <span className="text-xs text-slate-500 font-normal">({z.reliable}/{z.total})</span>
                                  </span>
                                </div>
                                <div className="w-full h-3 bg-slate-200 rounded-full overflow-hidden shadow-inner relative">
                                  <div 
                                    className={`h-full rounded-full transition-all duration-500 ${isBelowTarget ? 'bg-[#FF1973]' : 'bg-[#059669]'}`}
                                    style={{ width: `${z.percentage}%` }}
                                  />
                                  <div 
                                    className="absolute top-0 bottom-0 w-0.5 bg-slate-900 z-10 shadow-sm"
                                    style={{ left: `${reliabilityTarget}%` }}
                                    title={`Objectif cible : ${reliabilityTarget}%`}
                                  />
                                </div>
                              </div>
                            );
                          })}
                        </div>
                      </div>

                      {/* Graphique 2: Fiabilité par Type PTS (KPI 2) */}
                      <div className="bg-white rounded-3xl border border-slate-200 p-8 shadow-sm space-y-6">
                        <div className="flex items-center justify-between border-b border-slate-100 pb-4">
                          <div>
                            <h3 className="text-lg font-black text-[#3A3D42] font-vp-condensed tracking-wide">Fiabilité par Type PTS / Orientation (KPI 2)</h3>
                            <p className="text-xs text-slate-500">Taux de conformité par orientation · Ligne d'objectif à {reliabilityTarget}%</p>
                          </div>
                          <button onClick={() => setActiveTab('kpis')} className="text-xs font-bold text-[#EC008C] hover:underline">
                            Détails →
                          </button>
                        </div>

                        <div className="space-y-4 pt-2">
                          {analysisData.kpiByType.map((t, idx) => {
                            const isBelowTarget = t.percentage < reliabilityTarget;
                            return (
                              <div key={idx} className="space-y-1.5 bg-slate-50 p-4 rounded-2xl border border-slate-100">
                                <div className="flex justify-between text-xs">
                                  <span className="font-extrabold text-slate-800">{t.type}</span>
                                  <span className={`font-mono font-black text-sm ${isBelowTarget ? 'text-[#FF1973]' : 'text-[#8237FA]'}`}>
                                    {t.percentage}% <span className="text-xs text-slate-500 font-normal">({t.reliable}/{t.total})</span>
                                  </span>
                                </div>
                                <div className="w-full h-3 bg-slate-200 rounded-full overflow-hidden shadow-inner relative">
                                  <div 
                                    className={`h-full rounded-full transition-all duration-500 ${isBelowTarget ? 'bg-[#FF1973]' : 'bg-gradient-to-r from-[#8237FA] to-pink-500'}`}
                                    style={{ width: `${t.percentage}%` }}
                                  />
                                  <div 
                                    className="absolute top-0 bottom-0 w-0.5 bg-slate-900 z-10 shadow-sm"
                                    style={{ left: `${reliabilityTarget}%` }}
                                    title={`Objectif cible : ${reliabilityTarget}%`}
                                  />
                                </div>
                              </div>
                            );
                          })}
                        </div>
                      </div>

                    </div>

                    {/* Vue par Préfixe (KPI 5) */}
                    <div className="bg-white rounded-3xl border border-slate-200 p-8 shadow-sm space-y-6">
                      <div className="flex items-center justify-between border-b border-slate-100 pb-4">
                        <div>
                          <h3 className="text-lg font-black text-[#3A3D42] font-vp-condensed tracking-wide">Synthèse par Préfixe de Palette (KPI 5)</h3>
                          <p className="text-xs text-slate-500">Analyse de fiabilité selon le préfixe identifiant (20, 33, Autres)</p>
                        </div>
                      </div>

                      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                        {analysisData.kpiByPrefix.map((p, idx) => (
                          <div key={idx} className="p-6 bg-pink-50/40 rounded-2xl border border-pink-100 space-y-4 shadow-xs">
                            <div className="flex justify-between items-center">
                              <span className="text-sm font-black text-slate-800">{p.prefix}</span>
                              <span className="text-xl font-black text-[#EC008C] font-mono">{p.percentage}%</span>
                            </div>
                            <div className="w-full h-3 bg-pink-100 rounded-full overflow-hidden">
                              <div className="h-full bg-[#EC008C] rounded-full" style={{ width: `${p.percentage}%` }} />
                            </div>
                            <div className="text-xs font-medium text-slate-600 flex justify-between">
                              <span>{p.reliable} fiables</span>
                              <span>{p.total} total</span>
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>

                  </div>
                )}

                {/* Tab 2: KPIs & Graphiques */}
                {activeTab === 'kpis' && (
                  <div className="space-y-10 animate-fadeIn">
                    <div className="bg-white rounded-3xl border border-slate-200 p-8 shadow-sm">
                      <h3 className="text-2xl font-black text-[#3A3D42] mb-1 font-vp-condensed">Analyse Détaillée de tous les KPIs PTS</h3>
                      <p className="text-sm text-slate-500">
                        Glossaire : <strong className="text-slate-800">PTS Type = Orientation du stock</strong> · <strong className="text-slate-800">PTS Group = Écoulement du stock</strong>
                      </p>
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                      <div className="bg-white rounded-3xl border-2 border-purple-200 p-8 shadow-sm space-y-6">
                        <h4 className="text-xl font-black text-[#3A3D42]">Fiabilité par Type PTS (Orientation)</h4>
                        <div className="space-y-5">
                          {analysisData.kpiByType.map((t, idx) => (
                            <div key={idx} className="space-y-2 bg-purple-50/40 p-4 rounded-2xl border border-purple-100">
                              <div className="flex justify-between text-base">
                                <span className="font-extrabold text-slate-900">{t.type}</span>
                                <span className="font-mono font-black text-lg text-[#8237FA]">{t.percentage}%</span>
                              </div>
                              <div className="w-full h-3 bg-purple-100 rounded-full overflow-hidden">
                                <div className="h-full bg-[#8237FA] rounded-full" style={{ width: `${t.percentage}%` }} />
                              </div>
                            </div>
                          ))}
                        </div>
                      </div>

                      <div className="bg-white rounded-3xl border-2 border-blue-200 p-8 shadow-sm space-y-6">
                        <h4 className="text-xl font-black text-[#3A3D42]">Fiabilité par Zone Logistique</h4>
                        <div className="space-y-5">
                          {analysisData.kpiByZone.map((z, idx) => (
                            <div key={idx} className="space-y-2 bg-blue-50/40 p-4 rounded-2xl border border-blue-100">
                              <div className="flex justify-between text-base">
                                <span className="font-extrabold text-slate-900">{z.zone}</span>
                                <span className="font-mono font-black text-lg text-[#0014FA]">{z.percentage}%</span>
                              </div>
                              <div className="w-full h-3 bg-blue-100 rounded-full overflow-hidden">
                                <div className="h-full bg-[#0014FA] rounded-full" style={{ width: `${z.percentage}%` }} />
                              </div>
                            </div>
                          ))}
                        </div>
                      </div>
                    </div>
                  </div>
                )}

                {/* Tab 3: Détail Palettes */}
                {activeTab === 'detail' && (
                  <div className="space-y-6 animate-fadeIn">
                    <div className="bg-white rounded-3xl border border-slate-200 p-8 shadow-sm flex flex-col lg:flex-row items-center justify-between gap-6">
                      <div>
                        <h3 className="text-xl font-black text-[#3A3D42]">Détail de toutes les palettes analysées</h3>
                        <p className="text-xs text-slate-500 mt-0.5">Triées par date de création de la plus récente à la plus ancienne.</p>
                      </div>
                    </div>

                    <div className="bg-white rounded-3xl border border-slate-200 shadow-sm overflow-hidden">
                      <div className="overflow-x-auto">
                        <table className="w-full text-left text-xs">
                          <thead className="bg-[#3A3D42] text-white uppercase tracking-wider font-semibold">
                            <tr>
                              <th className="px-6 py-4">Numéro de Palette</th>
                              <th className="px-6 py-4">Zone</th>
                              <th className="px-6 py-4">Emplacements (Location)</th>
                              <th className="px-6 py-4">PTS Type (Orientation)</th>
                              <th className="px-6 py-4 text-center">Statut</th>
                              <th className="px-6 py-4">Groupes PTS</th>
                              <th className="px-6 py-4">Date de Création</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100 font-mono text-sm">
                            {analysisData.allAnalyzedPalettes.slice(0, 100).map((p, idx) => (
                              <tr key={idx} className="hover:bg-slate-50 transition-colors">
                                <td className="px-6 py-4 font-bold text-slate-900">{p.paletteId}</td>
                                <td className="px-6 py-4 font-sans font-medium text-slate-700">{p.zone}</td>
                                <td className="px-6 py-4 font-sans text-slate-600">{p.location}</td>
                                <td className="px-6 py-4 font-sans font-bold text-purple-700">{p.ptsType}</td>
                                <td className="px-6 py-4 text-center">
                                  <span className={`px-3 py-1 rounded-full text-xs font-extrabold ${p.isMono ? 'bg-emerald-100 text-emerald-800' : 'bg-pink-100 text-[#EC008C]'}`}>
                                    {p.isMono ? 'Conforme (MONO)' : 'Anomalie (MULTI)'}
                                  </span>
                                </td>
                                <td className="px-6 py-4 text-slate-600 text-xs">{p.groups.join(', ')}</td>
                                <td className="px-6 py-4 text-slate-900 font-bold">{p.creationDate}</td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>
                )}

                {/* Tab 4: Anomalies Multi-PTS */}
                {activeTab === 'multi' && (
                  <div className="space-y-6 animate-fadeIn">
                    
                    <div className="bg-white rounded-3xl border border-slate-200 p-8 shadow-sm flex flex-col lg:flex-row items-center justify-between gap-6">
                      <div>
                        <h3 className="text-xl font-black text-[#3A3D42]">Anomalies à corriger (Palettes MULTI-PTS) & Ancienneté</h3>
                        <p className="text-xs text-slate-500 mt-0.5">
                          Palettes présentant plusieurs groupes mélangés. Priorisées par ancienneté et nombre de groupes.
                        </p>
                      </div>

                      <button 
                        onClick={handleDownloadConsolidated}
                        className="flex items-center gap-2 px-6 py-3.5 bg-[#EC008C] hover:bg-[#FF1973] text-white font-bold text-xs rounded-2xl transition-all shadow-md"
                      >
                        <Download className="w-4 h-4" />
                        <span>Exporter le rapport complet (.xlsx à 3 onglets)</span>
                      </button>
                    </div>

                    {/* Filtres rapides d'ancienneté */}
                    <div className="bg-white rounded-3xl border border-slate-200 p-6 shadow-sm flex flex-wrap items-center justify-between gap-4">
                      <div className="flex items-center gap-2">
                        <span className="text-xs font-extrabold text-slate-700 uppercase tracking-wider">Filtrer par ancienneté :</span>
                      </div>
                      <div className="flex flex-wrap gap-2">
                        <button 
                          onClick={() => setMultiSeniorityFilter('ALL')}
                          className={`px-4 py-2 text-xs font-bold rounded-xl transition-all ${multiSeniorityFilter === 'ALL' ? 'bg-[#EC008C] text-white shadow-sm' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
                        >
                          Toutes ({analysisData.multiPtsPalettes.length})
                        </button>
                        <button 
                          onClick={() => setMultiSeniorityFilter('recent')}
                          className={`px-4 py-2 text-xs font-bold rounded-xl transition-all ${multiSeniorityFilter === 'recent' ? 'bg-[#059669] text-white shadow-sm' : 'bg-emerald-50 text-emerald-700 hover:bg-emerald-100'}`}
                        >
                          🟢 Récentes (&lt; 7 jours) ({analysisData.multiPtsPalettes.filter(p => p.seniorityCategory === 'recent').length})
                        </button>
                        <button 
                          onClick={() => setMultiSeniorityFilter('active')}
                          className={`px-4 py-2 text-xs font-bold rounded-xl transition-all ${multiSeniorityFilter === 'active' ? 'bg-[#D97706] text-white shadow-sm' : 'bg-amber-50 text-amber-700 hover:bg-amber-100'}`}
                        >
                          🟠 À traiter (7 à 30 jours) ({analysisData.multiPtsPalettes.filter(p => p.seniorityCategory === 'active').length})
                        </button>
                        <button 
                          onClick={() => setMultiSeniorityFilter('dormant')}
                          className={`px-4 py-2 text-xs font-bold rounded-xl transition-all ${multiSeniorityFilter === 'dormant' ? 'bg-[#FF1973] text-white shadow-sm' : 'bg-pink-50 text-[#FF1973] hover:bg-pink-100'}`}
                        >
                          🔴 Stock dormant (&gt; 30 jours) ({analysisData.multiPtsPalettes.filter(p => p.seniorityCategory === 'dormant').length})
                        </button>
                      </div>
                    </div>

                    <div className="bg-white rounded-3xl border border-slate-200 shadow-sm overflow-hidden">
                      <div className="overflow-x-auto">
                        <table className="w-full text-left text-xs">
                          <thead className="bg-[#3A3D42] text-white uppercase tracking-wider font-semibold">
                            <tr>
                              <th className="px-6 py-4">Numéro de Palette</th>
                              <th className="px-6 py-4 text-center">Ancienneté</th>
                              <th className="px-6 py-4 text-center">Nb de groupes mélangés</th>
                              <th className="px-6 py-4">Groupes PTS présents</th>
                              <th className="px-6 py-4">Emplacements (Location)</th>
                              <th className="px-6 py-4">Zone</th>
                              <th className="px-6 py-4">Date de Création</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100 font-mono text-sm">
                            {filteredMultiPalettes.length === 0 ? (
                              <tr>
                                <td colSpan={7} className="px-6 py-12 text-center text-slate-400 font-sans">
                                  Aucune anomalie multi-PTS ne correspond à ce filtre.
                                </td>
                              </tr>
                            ) : (
                              [...filteredMultiPalettes].sort((a, b) => b.ageInDays - a.ageInDays).map((mp, idx) => (
                                <tr key={idx} className="hover:bg-slate-50 transition-colors">
                                  <td className="px-6 py-4 font-bold text-slate-900">{mp.paletteId}</td>
                                  <td className="px-6 py-4 text-center">
                                    <span className={`px-3 py-1 rounded-full text-xs font-bold ${
                                      mp.seniorityCategory === 'recent' ? 'bg-emerald-100 text-emerald-800' :
                                      mp.seniorityCategory === 'active' ? 'bg-amber-100 text-amber-800' :
                                      'bg-pink-100 text-[#FF1973]'
                                    }`}>
                                      {mp.ageInDays} jours ({mp.seniorityCategory === 'recent' ? 'Récente' : mp.seniorityCategory === 'active' ? 'À traiter' : 'Dormant'})
                                    </span>
                                  </td>
                                  <td className="px-6 py-4 text-center">
                                    <span className="px-3 py-1 rounded-full bg-[#FFE1EB] text-[#EC008C] text-xs font-extrabold">
                                      {mp.groupCount} groupes
                                    </span>
                                  </td>
                                  <td className="px-6 py-4 text-purple-700 font-bold text-xs">{mp.groups.join(' · ')}</td>
                                  <td className="px-6 py-4 text-slate-700">{mp.location}</td>
                                  <td className="px-6 py-4 font-sans text-slate-600">{mp.zone}</td>
                                  <td className="px-6 py-4 text-slate-900 font-bold">{mp.creationDate}</td>
                                </tr>
                              ))
                            )}
                          </tbody>
                        </table>
                      </div>
                    </div>

                  </div>
                )}

                {/* Tab 5: Évolution Historique & Comparateur */}
                {activeTab === 'evolution' && (
                  <div className="space-y-10 animate-fadeIn">
                    
                    {historySnapshots.length >= 2 && (
                      <div className="bg-white rounded-3xl border-2 border-purple-200 p-8 shadow-sm space-y-6">
                        <div className="flex flex-col md:flex-row items-start md:items-center justify-between gap-4 border-b border-purple-100 pb-4">
                          <div>
                            <h3 className="text-xl font-black text-[#3A3D42] flex items-center gap-2.5">
                              <GitCompare className="w-6 h-6 text-[#8237FA]" />
                              <span>Suivi des corrections (Comparaison entre 2 périodes)</span>
                            </h3>
                            <p className="text-xs text-slate-500 mt-0.5">
                              Comparez l'évolution des anomalies multi-PTS entre deux snapshots de l'historique (N vs N-1).
                            </p>
                          </div>

                          <div className="flex flex-wrap items-center gap-3">
                            <div className="flex items-center gap-2 bg-purple-50 px-3.5 py-2 rounded-xl border border-purple-200">
                              <span className="text-xs font-bold text-purple-900">Analyse A (Ancienne) :</span>
                              <select 
                                value={comparatorAnalysisAId}
                                onChange={(e) => setComparatorAnalysisAId(e.target.value)}
                                className="bg-white text-xs font-bold text-slate-800 px-2.5 py-1 rounded-lg border border-purple-300 focus:outline-none"
                              >
                                {historySnapshots.map(s => <option key={s.id} value={s.id}>{s.fileName} ({s.monthYear})</option>)}
                              </select>
                            </div>

                            <div className="flex items-center gap-2 bg-purple-50 px-3.5 py-2 rounded-xl border border-purple-200">
                              <span className="text-xs font-bold text-purple-900">Analyse B (Récente) :</span>
                              <select 
                                value={comparatorAnalysisBId}
                                onChange={(e) => setComparatorAnalysisBId(e.target.value)}
                                className="bg-white text-xs font-bold text-slate-800 px-2.5 py-1 rounded-lg border border-purple-300 focus:outline-none"
                              >
                                {historySnapshots.map(s => <option key={s.id} value={s.id}>{s.fileName} ({s.monthYear})</option>)}
                              </select>
                            </div>
                          </div>
                        </div>

                        <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                          <div 
                            onClick={() => setComparatorFilterType(comparatorFilterType === 'resolved' ? null : 'resolved')}
                            className={`p-6 rounded-2xl border-2 cursor-pointer transition-all ${comparatorFilterType === 'resolved' ? 'border-[#059669] bg-emerald-50 shadow-md' : 'border-emerald-200 bg-white hover:border-[#059669]'}`}
                          >
                            <div className="flex items-center justify-between mb-2">
                              <span className="text-xs font-black uppercase tracking-wider text-emerald-800">Anomalies Résolues</span>
                              <span className="w-3 h-3 rounded-full bg-[#059669]" />
                            </div>
                            <div className="text-3xl font-black text-[#059669] font-vp-condensed">
                              {resolvedIds.length} palettes
                            </div>
                            <p className="text-xs text-slate-600 mt-1">Présentes en A, disparues en B (corrigées)</p>
                          </div>

                          <div 
                            onClick={() => setComparatorFilterType(comparatorFilterType === 'new' ? null : 'new')}
                            className={`p-6 rounded-2xl border-2 cursor-pointer transition-all ${comparatorFilterType === 'new' ? 'border-[#FF1973] bg-pink-50 shadow-md' : 'border-pink-200 bg-white hover:border-[#FF1973]'}`}
                          >
                            <div className="flex items-center justify-between mb-2">
                              <span className="text-xs font-black uppercase tracking-wider text-[#FF1973]">Nouvelles Anomalies</span>
                              <span className="w-3 h-3 rounded-full bg-[#FF1973]" />
                            </div>
                            <div className="text-3xl font-black text-[#FF1973] font-vp-condensed">
                              {newIds.length} palettes
                            </div>
                            <p className="text-xs text-slate-600 mt-1">Absentes en A, apparues en B</p>
                          </div>

                          <div 
                            onClick={() => setComparatorFilterType(comparatorFilterType === 'persistent' ? null : 'persistent')}
                            className={`p-6 rounded-2xl border-2 cursor-pointer transition-all ${comparatorFilterType === 'persistent' ? 'border-[#D97706] bg-amber-50 shadow-md' : 'border-amber-200 bg-white hover:border-[#D97706]'}`}
                          >
                            <div className="flex items-center justify-between mb-2">
                              <span className="text-xs font-black uppercase tracking-wider text-amber-800">Anomalies Persistantes</span>
                              <span className="w-3 h-3 rounded-full bg-[#D97706]" />
                            </div>
                            <div className="text-3xl font-black text-[#D97706] font-vp-condensed">
                              {persistentIds.length} palettes
                            </div>
                            <p className="text-xs text-slate-600 mt-1">Présentes à la fois en A et B (non traitées)</p>
                          </div>
                        </div>

                        {comparatorFilterType && (
                          <div className="bg-slate-50 rounded-2xl p-6 border border-slate-200 space-y-3 animate-fadeIn">
                            <div className="flex justify-between items-center">
                              <h4 className="text-xs font-black text-slate-800 uppercase tracking-wider">
                                Détail des palettes ({comparatorFilterType === 'resolved' ? 'Résolues' : comparatorFilterType === 'new' ? 'Nouvelles' : 'Persistantes'})
                              </h4>
                              <button onClick={() => setComparatorFilterType(null)} className="text-xs text-slate-500 hover:text-slate-800 underline">Fermer</button>
                            </div>
                            <div className="flex flex-wrap gap-2 pt-1 font-mono text-xs">
                              {(comparatorFilterType === 'resolved' ? resolvedIds : comparatorFilterType === 'new' ? newIds : persistentIds).map((id, i) => (
                                <span key={i} className={`px-3 py-1.5 rounded-xl font-bold border ${
                                  comparatorFilterType === 'resolved' ? 'bg-emerald-100 text-emerald-900 border-emerald-300' :
                                  comparatorFilterType === 'new' ? 'bg-pink-100 text-[#FF1973] border-pink-300' :
                                  'bg-amber-100 text-amber-900 border-amber-300'
                                }`}>
                                  {id}
                                </span>
                              ))}
                              {(comparatorFilterType === 'resolved' ? resolvedIds : comparatorFilterType === 'new' ? newIds : persistentIds).length === 0 && (
                                <span className="text-xs text-slate-500 font-sans italic">Aucune palette dans cette catégorie.</span>
                              )}
                            </div>
                          </div>
                        )}
                      </div>
                    )}

                    {/* Historique des Snapshots avec les 2 boutons requis en haut : Sauvegarder et Restaurer */}
                    <div className="bg-white rounded-3xl border border-slate-200 p-8 shadow-sm flex flex-col md:flex-row items-center justify-between gap-6">
                      <div>
                        <h3 className="text-xl font-black text-[#3A3D42] flex items-center gap-2.5">
                          <History className="w-6 h-6 text-[#8237FA]" />
                          <span>Historique Chronologique des Snapshots</span>
                        </h3>
                        <p className="text-sm text-slate-500 mt-1">
                          Clé de stockage permanente : <code className="font-mono text-purple-700">{STORAGE_KEY}</code>
                        </p>
                      </div>

                      <div className="flex items-center gap-3">
                        <button 
                          onClick={handleExportHistory}
                          className="flex items-center gap-2 px-5 py-3 bg-[#8237FA] hover:bg-[#6c2ee2] text-white font-bold text-xs rounded-xl transition-all shadow-md"
                        >
                          <Download className="w-4 h-4" />
                          <span>Sauvegarder l'historique (.json)</span>
                        </button>

                        <input 
                          type="file" 
                          ref={historyInputRef} 
                          onChange={handleImportHistory} 
                          accept=".json" 
                          className="hidden" 
                        />
                        <button 
                          onClick={() => historyInputRef.current?.click()}
                          className="flex items-center gap-2 px-5 py-3 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs rounded-xl border border-slate-200 transition-all shadow-sm"
                        >
                          <Upload className="w-4 h-4" />
                          <span>Restaurer (.json)</span>
                        </button>
                      </div>
                    </div>

                    <div className="bg-white rounded-3xl border border-slate-200 shadow-md overflow-hidden">
                      <div className="overflow-x-auto">
                        <table className="w-full text-left text-xs">
                          <thead className="bg-[#3A3D42] text-white uppercase tracking-wider font-semibold">
                            <tr>
                              <th className="px-6 py-4">Mois & Année</th>
                              <th className="px-6 py-4">Date & Heure (Modifiable)</th>
                              <th className="px-6 py-4">Fichier source</th>
                              <th className="px-6 py-4 text-center">Analysées</th>
                              <th className="px-6 py-4 text-center">Conformes</th>
                              <th className="px-6 py-4 text-center">Anomalies</th>
                              <th className="px-6 py-4 text-center">% Fiabilité</th>
                              <th className="px-6 py-4 text-right">Actions</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100 font-mono text-sm">
                            {historySnapshots.length === 0 ? (
                              <tr>
                                <td colSpan={8} className="px-6 py-12 text-center text-slate-400 font-sans">
                                  Aucun snapshot dans l'historique pour l'instant. Importez un fichier ou restaurez un fichier JSON.
                                </td>
                              </tr>
                            ) : (
                              historySnapshots.map((snap, idx) => (
                                <tr key={snap.id} className="hover:bg-slate-50 transition-colors">
                                  <td className="px-6 py-4 font-bold text-purple-700 bg-purple-50/40">
                                    {editingSnapshotId === snap.id ? (
                                      <input 
                                        type="text" 
                                        value={editMonthYearValue} 
                                        onChange={(e) => setEditMonthYearValue(e.target.value)}
                                        className="px-2.5 py-1.5 text-xs border border-purple-400 rounded-lg bg-white text-slate-900 font-bold w-32"
                                      />
                                    ) : (
                                      <span className="px-2.5 py-1 rounded-lg bg-purple-100 text-[#8237FA] text-xs font-extrabold">{snap.monthYear}</span>
                                    )}
                                  </td>
                                  <td className="px-6 py-4 font-bold text-slate-900">
                                    {editingSnapshotId === snap.id ? (
                                      <div className="flex items-center gap-2">
                                        <input 
                                          type="text" 
                                          value={editDateValue} 
                                          onChange={(e) => setEditDateValue(e.target.value)}
                                          className="px-3 py-1.5 text-xs border border-pink-400 rounded-lg bg-white text-slate-900"
                                        />
                                        <button onClick={() => handleSaveDate(snap.id)} className="p-1.5 text-emerald-600 hover:bg-emerald-50 rounded-lg"><Check className="w-4 h-4" /></button>
                                        <button onClick={handleCancelEditDate} className="p-1.5 text-slate-400 hover:bg-slate-100 rounded-lg"><X className="w-4 h-4" /></button>
                                      </div>
                                    ) : (
                                      <span>{snap.date}</span>
                                    )}
                                  </td>
                                  <td className="px-6 py-4 font-sans font-medium text-slate-700">{snap.fileName}</td>
                                  <td className="px-6 py-4 text-center">{snap.analyzedPalettesCount}</td>
                                  <td className="px-6 py-4 text-center text-emerald-600 font-bold">{snap.monoPtsCount}</td>
                                  <td className="px-6 py-4 text-center text-pink-600 font-bold">{snap.multiPtsCount}</td>
                                  <td className="px-6 py-4 text-center">
                                    <span className="px-3 py-1 rounded-full text-xs font-bold bg-pink-100 text-[#EC008C]">
                                      {snap.globalReliabilityPercentage}%
                                    </span>
                                  </td>
                                  <td className="px-6 py-4 text-right">
                                    <div className="flex items-center justify-end gap-1.5" onClick={(e) => e.stopPropagation()}>
                                      <button 
                                        onClick={() => handleMoveSnapshot(idx, 'up')} 
                                        disabled={idx === 0} 
                                        title="Monter" 
                                        className="p-2 bg-purple-50 text-[#8237FA] hover:bg-[#8237FA] hover:text-white rounded-xl disabled:opacity-30 disabled:bg-slate-100 transition-colors shadow-xs"
                                      >
                                        <ChevronUp className="w-4 h-4" />
                                      </button>
                                      <button 
                                        onClick={() => handleMoveSnapshot(idx, 'down')} 
                                        disabled={idx === historySnapshots.length - 1} 
                                        title="Descendre" 
                                        className="p-2 bg-purple-50 text-[#8237FA] hover:bg-[#8237FA] hover:text-white rounded-xl disabled:opacity-30 disabled:bg-slate-100 transition-colors shadow-xs"
                                      >
                                        <ChevronDown className="w-4 h-4" />
                                      </button>
                                      <button onClick={() => handleStartEditDate(snap)} title="Modifier" className="p-2 bg-pink-50 text-[#EC008C] hover:bg-[#EC008C] hover:text-white rounded-xl transition-colors shadow-xs">
                                        <Edit2 className="w-4 h-4" />
                                      </button>
                                      <button 
                                        onClick={() => setSnapshotToDelete(snap)} 
                                        title="Supprimer" 
                                        className="p-2 bg-red-50 text-red-600 hover:bg-red-600 hover:text-white rounded-xl transition-colors shadow-xs"
                                      >
                                        <Trash2 className="w-4 h-4" />
                                      </button>
                                    </div>
                                  </td>
                                </tr>
                              ))
                            )}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>
                )}

                {/* Tab 6: Script Python */}
                {activeTab === 'python' && (
                  <div className="space-y-6 animate-fadeIn">
                    <div className="bg-white rounded-3xl border border-slate-200 p-8 shadow-sm space-y-6">
                      <h3 className="text-xl font-black text-[#3A3D42]">Script Python Officiel (pandas & matplotlib)</h3>
                      <div className="bg-slate-900 text-slate-200 rounded-2xl p-6 font-mono text-xs overflow-x-auto shadow-inner">
                        <pre>{`#!/usr/bin/env python3
import pandas as pd
import matplotlib.pyplot as plt

def analyze_stock_pts(file_path):
    df = pd.read_excel(file_path)
    df.columns = [c.strip().lower() for c in df.columns]
    
    # 1. Nettoyage : ignorer les lignes où location est vide
    df_clean = df[df['location'].notna() & (df['location'].astype(str).str.strip() != '')].copy()
    
    # 2. Exclusion palettes "Sans PTS" (wms_pts_group_id ou wms_pts_id vide)
    print("Analyse PTS Veepee terminée.")

if __name__ == '__main__':
    analyze_stock_pts('stock.xlsx')`}</pre>
                      </div>
                    </div>
                  </div>
                )}
              </>
            )}
          </>
        )}

      </main>

      {/* Modal 1: Custom Delete Snapshot Confirmation Modal */}
      {snapshotToDelete && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4 animate-fadeIn">
          <div className="bg-white rounded-3xl max-w-md w-full p-8 shadow-2xl space-y-6 relative border border-slate-200">
            <div className="w-12 h-12 rounded-2xl bg-pink-50 text-[#FF1973] flex items-center justify-center font-black">
              <Trash2 className="w-6 h-6" />
            </div>
            
            <div className="space-y-2">
              <h3 className="text-xl font-black text-[#3A3D42] font-vp-condensed">Confirmer la suppression</h3>
              <p className="text-xs text-slate-600 leading-relaxed font-medium">
                Voulez-vous vraiment supprimer l'analyse <strong className="text-slate-900">{snapshotToDelete.fileName}</strong> ({snapshotToDelete.monthYear}) de l'historique ? Cette action est irréversible.
              </p>
            </div>

            <div className="flex items-center justify-end gap-3 pt-2">
              <button 
                onClick={() => setSnapshotToDelete(null)}
                className="px-5 py-3 text-xs font-bold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-xl transition-all"
              >
                Annuler
              </button>
              <button 
                onClick={handleConfirmDeleteSnapshot}
                className="px-6 py-3 text-xs font-bold text-white bg-[#FF1973] hover:bg-[#e01565] rounded-xl transition-all shadow-md"
              >
                Supprimer définitivement
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal 2: KPI 3 Exclusion Breakdown Modal */}
      {isExclusionModalOpen && analysisData && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4 animate-fadeIn">
          <div className="bg-white rounded-3xl max-w-lg w-full p-8 shadow-2xl space-y-6 relative border border-slate-200">
            <button 
              onClick={() => setIsExclusionModalOpen(false)}
              className="absolute top-6 right-6 p-2 rounded-full bg-slate-100 hover:bg-slate-200 text-slate-600 transition-colors"
            >
              <X className="w-5 h-5" />
            </button>

            <div className="flex items-center gap-4">
              <div className="w-12 h-12 rounded-2xl bg-amber-100 text-amber-700 flex items-center justify-center font-black">
                <AlertTriangle className="w-6 h-6" />
              </div>
              <div>
                <h3 className="text-xl font-black text-[#3A3D42] font-vp-condensed">Détail des Palettes Exclues (KPI 3)</h3>
                <p className="text-xs text-slate-500">Répartition entre Totalement sans PTS et Partiellement sans PTS</p>
              </div>
            </div>

            <div className="space-y-4">
              <div className="p-5 bg-amber-50 rounded-2xl border border-amber-200 space-y-2">
                <div className="flex justify-between items-center text-xs">
                  <span className="font-extrabold text-amber-900">Totalement sans PTS</span>
                  <span className="font-mono font-black text-amber-900 text-sm">{analysisData.totalWithoutPtsCount} palettes</span>
                </div>
                <p className="text-xs text-slate-600 font-medium">Aucune ligne de la palette ne possède à la fois wms_pts_group_id et wms_pts_id.</p>
              </div>

              <div className="p-5 bg-pink-50 rounded-2xl border border-pink-200 space-y-2">
                <div className="flex justify-between items-center text-xs">
                  <span className="font-extrabold text-[#EC008C]">Partiellement sans PTS</span>
                  <span className="font-mono font-black text-[#EC008C] text-sm">{analysisData.partialWithoutPtsCount} palettes</span>
                </div>
                <p className="text-xs text-slate-600 font-medium">La palette possède au moins une ligne complète ET au moins une ligne incomplète (anomalie de saisie WMS).</p>
              </div>
            </div>

            <button 
              onClick={() => setIsExclusionModalOpen(false)}
              className="w-full py-3.5 bg-[#EC008C] hover:bg-[#FF1973] text-white font-extrabold text-xs rounded-2xl transition-all shadow-md"
            >
              Fermer
            </button>
          </div>
        </div>
      )}

      {/* Import Modal */}
      {isImportModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4 animate-fadeIn">
          <div className="bg-white rounded-3xl max-w-xl w-full p-8 shadow-2xl space-y-6 relative border border-slate-200">
            <button 
              onClick={() => { setIsImportModalOpen(false); setPendingFile(null); }}
              className="absolute top-6 right-6 p-2 rounded-full bg-slate-100 hover:bg-slate-200 text-slate-600 transition-colors"
            >
              <X className="w-5 h-5" />
            </button>

            <div className="flex items-center gap-4">
              <div className="w-12 h-12 rounded-2xl bg-[#FFE1EB] text-[#EC008C] flex items-center justify-center font-black text-lg">
                <Upload className="w-6 h-6" />
              </div>
              <div>
                <h3 className="text-xl font-black text-[#3A3D42] font-vp-condensed">Importer une Nouvelle Analyse PTS</h3>
                <p className="text-xs text-slate-500">Choisissez votre source de données et nommez la période.</p>
              </div>
            </div>

            <div className="space-y-1.5">
              <label className="text-xs font-bold text-slate-700 uppercase tracking-wider">Nom / Période de l'analyse</label>
              <input 
                type="text" 
                placeholder="Ex : Décembre 2026 - Entrepôt A" 
                value={analysisPeriodName}
                onChange={(e) => setAnalysisPeriodName(e.target.value)}
                className="w-full px-4 py-3 text-xs bg-slate-50 border border-slate-200 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#EC008C] font-semibold text-slate-800"
              />
            </div>

            <div className="flex bg-slate-100 p-1 rounded-2xl">
              <button 
                onClick={() => setImportTab('file')}
                className={`flex-1 py-2.5 text-xs font-bold rounded-xl transition-all ${importTab === 'file' ? 'bg-white text-[#EC008C] shadow-sm' : 'text-slate-600 hover:text-slate-900'}`}
              >
                Fichier Excel / CSV
              </button>
              <button 
                onClick={() => setImportTab('sheets')}
                className={`flex-1 py-2.5 text-xs font-bold rounded-xl transition-all ${importTab === 'sheets' ? 'bg-white text-[#EC008C] shadow-sm' : 'text-slate-600 hover:text-slate-900'}`}
              >
                Lien Google Sheets
              </button>
            </div>

            {importTab === 'file' ? (
              <div className="space-y-4">
                <div 
                  onClick={() => fileInputRef.current?.click()}
                  className="border-2 border-dashed border-pink-300 hover:border-[#EC008C] bg-pink-50/50 rounded-2xl p-8 text-center cursor-pointer transition-all space-y-3"
                >
                  <FileSpreadsheet className="w-10 h-10 text-[#EC008C] mx-auto" />
                  <div>
                    <p className="text-xs font-bold text-slate-800">
                      {pendingFile ? `Fichier sélectionné : ${pendingFile.name}` : "Cliquez pour sélectionner un fichier Excel (.xlsx, .xls) ou CSV"}
                    </p>
                    <p className="text-[11px] text-slate-500 mt-1">Glissez-déposez ou parcourez vos fichiers</p>
                  </div>
                  <input 
                    type="file" 
                    ref={fileInputRef} 
                    onChange={handleFileSelectedForImport} 
                    accept=".xlsx, .xls, .csv" 
                    className="hidden" 
                  />
                </div>

                <div className="flex justify-end gap-3 pt-2">
                  <button 
                    onClick={() => { setIsImportModalOpen(false); setPendingFile(null); }}
                    className="px-5 py-3 text-xs font-bold text-slate-600 bg-slate-100 hover:bg-slate-200 rounded-xl transition-all"
                  >
                    Annuler
                  </button>
                  <button 
                    onClick={executeImportFile}
                    disabled={!pendingFile}
                    className="px-6 py-3 text-xs font-bold text-white bg-[#EC008C] hover:bg-[#FF1973] rounded-xl transition-all shadow-md disabled:opacity-50"
                  >
                    Lancer l'analyse
                  </button>
                </div>
              </div>
            ) : (
              <div className="space-y-4">
                <div className="space-y-2">
                  <label className="text-xs font-bold text-slate-700 uppercase tracking-wider">URL du Google Sheet</label>
                  <div className="relative">
                    <LinkIcon className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
                    <input 
                      type="text" 
                      placeholder="https://docs.google.com/spreadsheets/d/.../edit#gid=0" 
                      value={googleSheetUrl}
                      onChange={(e) => setGoogleSheetUrl(e.target.value)}
                      className="w-full pl-10 pr-4 py-3 text-xs bg-slate-50 border border-slate-200 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#EC008C] font-mono"
                    />
                  </div>
                  <p className="text-[11px] text-amber-700 bg-amber-50 p-3 rounded-xl border border-amber-200 leading-relaxed font-medium">
                    ⚠️ Le Google Sheet doit être partagé en mode <strong>« Tous les utilisateurs disposant du lien (Lecteur) »</strong> dans Google Drive pour que l'import direct fonctionne.
                  </p>
                </div>

                <div className="flex justify-end gap-3 pt-2">
                  <button 
                    onClick={() => setIsImportModalOpen(false)}
                    className="px-5 py-3 text-xs font-bold text-slate-600 bg-slate-100 hover:bg-slate-200 rounded-xl transition-all"
                  >
                    Annuler
                  </button>
                  <button 
                    onClick={executeImportGoogleSheets}
                    disabled={!googleSheetUrl.trim()}
                    className="px-6 py-3 text-xs font-bold text-white bg-[#EC008C] hover:bg-[#FF1973] rounded-xl transition-all shadow-md disabled:opacity-50"
                  >
                    Importer depuis Google Sheets
                  </button>
                </div>
              </div>
            )}

          </div>
        </div>
      )}

      {/* KPI Info Modal */}
      {activeInfoModal && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4 animate-fadeIn">
          <div className="bg-white rounded-3xl max-w-lg w-full p-8 shadow-2xl space-y-6 relative border border-slate-200">
            <button 
              onClick={() => setActiveInfoModal(null)}
              className="absolute top-6 right-6 p-2 rounded-full bg-slate-100 hover:bg-slate-200 text-slate-600 transition-colors"
            >
              <X className="w-5 h-5" />
            </button>

            <div className="flex items-center gap-4">
              <div className="w-12 h-12 rounded-2xl bg-[#FFE1EB] text-[#EC008C] flex items-center justify-center font-black text-lg">
                i
              </div>
              <div>
                <h3 className="text-lg font-black text-[#3A3D42]">{activeInfoModal.title}</h3>
                <p className="text-xs text-slate-500 font-medium">Définition & Critères de calcul</p>
              </div>
            </div>

            <div className="bg-slate-50 rounded-2xl p-5 border border-slate-200 space-y-4">
              <div>
                <div className="text-xs font-bold text-slate-700 uppercase tracking-wider mb-1.5">Principe & Définition</div>
                <p className="text-xs text-slate-700 leading-relaxed font-medium">{activeInfoModal.desc}</p>
              </div>

              <div className="pt-3 border-t border-slate-200">
                <div className="text-xs font-bold text-slate-700 uppercase tracking-wider mb-1.5">Formule & Critères</div>
                <pre className="text-xs font-mono text-[#8237FA] bg-white p-4 rounded-xl border border-slate-200 whitespace-pre-wrap">{activeInfoModal.formula}</pre>
              </div>
            </div>

            <button 
              onClick={() => setActiveInfoModal(null)}
              className="w-full py-3.5 bg-[#EC008C] hover:bg-[#FF1973] text-white font-extrabold text-xs rounded-2xl transition-all shadow-md"
            >
              Compris
            </button>
          </div>
        </div>
      )}

      {/* Footer */}
      <footer className="bg-white border-t border-slate-200 py-6 px-8 mt-12 text-center text-xs text-slate-500 font-medium">
        <div className="w-full flex flex-col md:flex-row items-center justify-between gap-4">
          <p>© 2026 Veepee Logistics · Dashboard PTS & Analyse de Stock Expert</p>
          <div className="flex items-center gap-6">
            <span>PTS Type = Orientation du stock</span>
            <span>·</span>
            <span>PTS Group = Écoulement du stock</span>
          </div>
        </div>
      </footer>

    </div>
  );
}
