import React, { useState, useEffect, useRef } from 'react';
import { 
  Upload, FileSpreadsheet, Download, RefreshCw, AlertTriangle, CheckCircle2, 
  BarChart3, Layers, Database, Code, ShieldCheck, Filter, Search, ChevronRight,
  TrendingUp, ArrowUpRight, PieChart, Info, Calendar, History, Save, Trash2, Edit2, X, Check, ChevronDown, ChevronUp, GitCompare, RotateCcw, Link as LinkIcon, FileText, Target, Package, Box, ArrowUpDown, ArrowUp, ArrowDown, Copy
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { processPtsData, processPtsDataAsync, generateConsolidatedWorkbook, AnalysisResult, TypeMetric, PaletteRecord, BoxRecord, CartonRecord, CartonMultiDetailRecord } from './utils/ptsAnalyzer';
import { saveSnapshotToIndexedDB, loadAllSnapshotsFromIndexedDB, deleteSnapshotFromIndexedDB } from './utils/indexedDB';

export interface KpiSnapshot {
  id: string;
  date: string;
  monthYear: string;
  fileName: string;
  paletteMonoPercentage: number;
  cartonMonoPercentage: number;
  paletteWithoutPtsPercentage: number;
  cartonWithoutPtsPercentage: number;
  validPalettesCount: number;
  validCartonsCount: number;
  paletteWithoutPtsCount?: number;
  totalPalettes?: number;
  cartonWithoutPtsCount?: number;
  totalBoxes?: number;
  paletteTypes: TypeMetric[];
  cartonTypes: TypeMetric[];
  allPalettes: PaletteRecord[];
  multiPtsBoxes?: BoxRecord[];
  cartonRecords?: CartonRecord[];
  cartonMultiDetailRecords?: CartonMultiDetailRecord[];
  timestamp?: number;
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

interface EvolutionPoint {
  label: string;
  value: number;
  fileName: string;
  date: string;
  volumeText: string;
}

function HelpTooltip({ text }: { text: string }) {
  return (
    <div className="relative group inline-flex items-center ml-1.5 align-middle">
      <span className="w-4 h-4 rounded-full bg-slate-200 text-slate-700 text-[10px] font-extrabold flex items-center justify-center cursor-help hover:bg-[#EC008C] hover:text-white transition-colors">
        ?
      </span>
      <div className="absolute bottom-full left-1/2 -translate-x-1/2 mb-2 w-72 p-3 bg-[#2D3136] text-white text-[11px] leading-snug rounded-xl shadow-2xl opacity-0 group-hover:opacity-100 transition-opacity pointer-events-none z-40 text-center font-normal border border-slate-700">
        {text}
        <div className="absolute top-full left-1/2 -translate-x-1/2 border-4 border-transparent border-t-[#2D3136]" />
      </div>
    </div>
  );
}

function VeepeeLogo({ className = "h-8 w-auto text-white" }: { className?: string }) {
  return (
    <svg viewBox="0 0 240 60" className={className} xmlns="http://www.w3.org/2000/svg">
      <text x="0" y="44" fontFamily="'Poppins', sans-serif" fontWeight="600" fontSize="44" letterSpacing="-2" fill="#FFFFFF">Veepee</text>
      <g transform="translate(160, 4) scale(2.2)" fill="#FFFFFF">
        <path d="M18.808 9.941a11.6 11.6 0 0 0-.872-3.51c.784-1.634 1.59-2.239 1.59-2.239s1.658 4.244.203 8.605c-.9 2.698-1.977 4.328-2.554 5.028c-.129.156-.243.205-.172.11c1.36-1.834 2.109-4.749 1.805-7.994m1.317 5.143c-.672.809-1.35 1.594-2.1 2.195c-.108.086-.176.08-.093-.011c2.653-2.896 5.536-9.314 1.8-15.64c0 0-1.477 1.02-2.69 3.134C15.846 2.922 14.106 1.379 11.94 0c0 0-5.479 6.107-3.056 14.954c-6.99.964-4.452 6.361-3.344 7.137c.052.037.096.018.025-.091c-.393-.603-1.491-2.71.773-4.732c1.215-1.084 3.761-1.367 3.761-1.367c-.579-4.248-.538-8.086 2.364-12.333c.371.246 4.616 2.112 4.776 8.396c.355 3.941-1.691 7.096-3.677 8.324c-3.519 1.888-7.468 2.814-10.901 3.619c-.291.069-.178.1.016.092c8.156-.343 15.407-4.011 18.195-7.512c.537-.673.777-1.414.415-1.824c-.361-.411-1.016.244-1.162.421"/>
      </g>
    </svg>
  );
}

function PaletteCustomIcon({ className = "w-6 h-6 shrink-0" }: { className?: string }) {
  return (
    <svg viewBox="0 0 32 32" className={className} fill="none" stroke="#EC008C" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" xmlns="http://www.w3.org/2000/svg">
      <polygon points="16,3 27,7 16,11 5,7" />
      <path d="M5 7v11l11 4 11-4V7" />
      <line x1="16" y1="11" x2="16" y2="22" />
      <path d="M5 12.5l11 4 11-4" />
      <line x1="10.5" y1="9" x2="10.5" y2="20" />
      <line x1="21.5" y1="9" x2="21.5" y2="20" />
      <path d="M3 19.5l13 4.5 13-4.5" />
      <path d="M3 19.5v4l3 1v-2l4 1.4v2l6 2.1 6-2.1v-2l4-1.4v2l3-1v-4" />
      <line x1="16" y1="24" x2="16" y2="28" />
    </svg>
  );
}

function EvolutionLineChart({ data, targetValue, color = "pink" }: { data: EvolutionPoint[]; targetValue?: number; color?: "pink" | "violet" }) {
  const [hoveredIndex, setHoveredIndex] = useState<number | null>(null);

  if (!data || data.length === 0) {
    return (
      <div className="w-full h-44 flex items-center justify-center text-xs text-slate-400 italic bg-slate-50/80 rounded-2xl border border-slate-200">
        Aucun historique disponible.
      </div>
    );
  }

  const values = data.map(d => d.value);
  const minVal = Math.min(...values);
  const maxVal = Math.max(...values);
  const yMin = Math.max(0, Math.floor(minVal - 3));
  const yMax = Math.min(100, Math.ceil(maxVal + 2));
  const yRange = yMax - yMin || 1;

  const width = 600;
  const height = 180;
  const paddingX = 15;
  const paddingY = 25;
  const chartWidth = width - 2 * paddingX;
  const chartHeight = height - 2 * paddingY;

  const points = data.map((d, i) => {
    const x = paddingX + (data.length === 1 ? chartWidth / 2 : (i / (data.length - 1)) * chartWidth);
    const y = height - paddingY - ((d.value - yMin) / yRange) * chartHeight;
    return { x, y, ...d };
  });

  const pathD = points.reduce((acc, p, i) => (i === 0 ? `M ${p.x} ${p.y}` : `${acc} L ${p.x} ${p.y}`), '');
  const areaD = points.length > 0 
    ? `${pathD} L ${points[points.length - 1].x} ${height - paddingY} L ${points[0].x} ${height - paddingY} Z`
    : '';

  const targetY = targetValue !== undefined 
    ? height - paddingY - ((targetValue - yMin) / yRange) * chartHeight 
    : null;

  const lineColor = color === "violet" ? "#7C3AED" : "#EC008C";
  const gradientId = color === "violet" ? "violetGradient" : "pinkGradient";
  const gradientColor = color === "violet" ? "#EDE9FE" : "#FFE1EB";

  return (
    <div className="relative w-full overflow-hidden bg-slate-50/80 rounded-2xl p-3.5 border border-slate-200/80">
      <svg viewBox={`0 0 ${width} ${height}`} className="w-full h-44 overflow-visible">
        <defs>
          <linearGradient id={gradientId} x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor={gradientColor} stopOpacity="0.95" />
            <stop offset="100%" stopColor={gradientColor} stopOpacity="0.05" />
          </linearGradient>
        </defs>

        {targetY !== null && targetY >= paddingY && targetY <= height - paddingY && (
          <g>
            <line 
              x1={paddingX} 
              y1={targetY} 
              x2={width - paddingX} 
              y2={targetY} 
              stroke="#10B981" 
              strokeWidth="1.5" 
              strokeDasharray="4 4" 
              opacity="0.8"
            />
            <text x={width - paddingX} y={targetY - 5} fill="#10B981" fontSize="10" fontWeight="bold" textAnchor="end">
              Cible : {targetValue}%
            </text>
          </g>
        )}

        {areaD && <path d={areaD} fill={`url(#${gradientId})`} />}
        {pathD && <path d={pathD} fill="none" stroke={lineColor} strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" />}

        {points.map((p, i) => {
          const isHovered = hoveredIndex === i;
          return (
            <g key={i} className="cursor-pointer" onMouseEnter={() => setHoveredIndex(i)} onMouseLeave={() => setHoveredIndex(null)}>
              <text x={p.x} y={p.y - 10} fill="#2D3136" fontSize="11" fontWeight="800" textAnchor="middle" fontFamily="sans-serif">
                {p.value.toFixed(1)}%
              </text>
              <circle 
                cx={p.x} 
                cy={p.y} 
                r={isHovered ? 7 : 5} 
                fill={lineColor} 
                stroke="#FFFFFF" 
                strokeWidth="2" 
                className="transition-all"
              />
              <text x={p.x} y={height - 6} fill="#6B7280" fontSize="10" fontWeight="bold" textAnchor="middle">
                {p.label}
              </text>
            </g>
          );
        })}
      </svg>

      {hoveredIndex !== null && points[hoveredIndex] && (() => {
        const p = points[hoveredIndex];
        const prevVal = hoveredIndex > 0 ? points[hoveredIndex - 1].value : null;
        const delta = prevVal !== null ? p.value - prevVal : 0;
        return (
          <div className="absolute top-3 left-1/2 -translate-x-1/2 bg-[#2D3136] text-white text-[11px] p-3 rounded-xl shadow-2xl z-30 pointer-events-none space-y-1 w-64 border border-slate-700">
            <div className="font-bold text-[#FFAAB4] truncate">{p.fileName}</div>
            <div className="text-slate-300 flex justify-between">
              <span>Date :</span> <span className="font-mono">{p.date}</span>
            </div>
            <div className="text-slate-300 flex justify-between">
              <span>Taux exact :</span> <span className="font-mono font-bold text-white">{p.value.toFixed(1)}%</span>
            </div>
            <div className="text-slate-300 flex justify-between">
              <span>Volume :</span> <span className="font-mono">{p.volumeText}</span>
            </div>
            {prevVal !== null && (
              <div className="text-slate-300 flex justify-between pt-1 border-t border-slate-600">
                <span>Écart vs préc. :</span> 
                <span className={`font-mono font-bold ${delta >= 0 ? 'text-emerald-400' : 'text-[#FF1973]'}`}>
                  {delta >= 0 ? `+${delta.toFixed(1)} pts` : `${delta.toFixed(1)} pts`}
                </span>
              </div>
            )}
          </div>
        );
      })()}
    </div>
  );
}

function ComparativeEvolutionChart({ 
  title, 
  subtitle, 
  series1Name, 
  series1Data, 
  series1Color = "#EC008C", 
  series2Name, 
  series2Data, 
  series2Color = "#7C3AED", 
  targetValue 
}: { 
  title: string; 
  subtitle?: string; 
  series1Name: string; 
  series1Data: EvolutionPoint[]; 
  series1Color?: string; 
  series2Name: string; 
  series2Data: EvolutionPoint[]; 
  series2Color?: string; 
  targetValue?: number; 
}) {
  const [hoveredIndex, setHoveredIndex] = useState<number | null>(null);

  const allValues = [...series1Data.map(d => d.value), ...series2Data.map(d => d.value)];
  if (allValues.length === 0) {
    return (
      <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
        <div>
          <h4 className="text-sm font-black text-[#2D3136]">{title}</h4>
          {subtitle && <p className="text-xs text-[#6B7280]">{subtitle}</p>}
        </div>
        <div className="w-full h-48 flex items-center justify-center text-xs text-slate-400 italic bg-slate-50 rounded-2xl border border-slate-200">
          Aucun historique disponible pour le moment.
        </div>
      </div>
    );
  }

  const minVal = Math.min(...allValues);
  const maxVal = Math.max(...allValues);
  const yMin = Math.max(0, Math.floor(minVal - 3));
  const yMax = Math.min(100, Math.ceil(maxVal + 2));
  const yRange = yMax - yMin || 1;

  const width = 700;
  const height = 200;
  const paddingX = 25;
  const paddingY = 30;
  const chartWidth = width - 2 * paddingX;
  const chartHeight = height - 2 * paddingY;

  const count = Math.max(series1Data.length, series2Data.length);

  const getPoints = (data: EvolutionPoint[]) => data.map((d, i) => {
    const x = paddingX + (count <= 1 ? chartWidth / 2 : (i / (count - 1)) * chartWidth);
    const y = height - paddingY - ((d.value - yMin) / yRange) * chartHeight;
    return { x, y, ...d };
  });

  const points1 = getPoints(series1Data);
  const points2 = getPoints(series2Data);

  const getPathD = (pts: typeof points1) => pts.reduce((acc, p, i) => (i === 0 ? `M ${p.x} ${p.y}` : `${acc} L ${p.x} ${p.y}`), '');

  const path1 = getPathD(points1);
  const path2 = getPathD(points2);

  const targetY = targetValue !== undefined 
    ? height - paddingY - ((targetValue - yMin) / yRange) * chartHeight 
    : null;

  return (
    <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
        <div>
          <h4 className="text-sm font-black text-[#2D3136]">{title}</h4>
          {subtitle && <p className="text-xs text-[#6B7280]">{subtitle}</p>}
        </div>
        <div className="flex items-center gap-4 text-xs font-bold">
          <div className="flex items-center gap-1.5">
            <span className="w-3 h-3 rounded-full inline-block" style={{ backgroundColor: series1Color }} />
            <span style={{ color: series1Color }}>{series1Name}</span>
          </div>
          <div className="flex items-center gap-1.5">
            <span className="w-3 h-3 rounded-full inline-block" style={{ backgroundColor: series2Color }} />
            <span style={{ color: series2Color }}>{series2Name}</span>
          </div>
        </div>
      </div>

      <div className="relative w-full overflow-hidden bg-slate-50/80 rounded-2xl p-3.5 border border-slate-200/80">
        <svg viewBox={`0 0 ${width} ${height}`} className="w-full h-52 overflow-visible">
          {targetY !== null && targetY >= paddingY && targetY <= height - paddingY && (
            <g>
              <line 
                x1={paddingX} 
                y1={targetY} 
                x2={width - paddingX} 
                y2={targetY} 
                stroke="#10B981" 
                strokeWidth="1.5" 
                strokeDasharray="4 4" 
                opacity="0.8"
              />
              <text x={width - paddingX} y={targetY - 5} fill="#10B981" fontSize="10" fontWeight="bold" textAnchor="end">
                Cible : {targetValue}%
              </text>
            </g>
          )}

          {path1 && <path d={path1} fill="none" stroke={series1Color} strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" />}
          {path2 && <path d={path2} fill="none" stroke={series2Color} strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" />}

          {points1.map((p, i) => {
            const isHovered = hoveredIndex === i;
            return (
              <g key={`s1-${i}`} className="cursor-pointer" onMouseEnter={() => setHoveredIndex(i)} onMouseLeave={() => setHoveredIndex(null)}>
                <text x={p.x} y={p.y - 12} fill={series1Color} fontSize="10" fontWeight="bold" textAnchor="middle">
                  {p.value.toFixed(1)}%
                </text>
                <circle cx={p.x} cy={p.y} r={isHovered ? 6 : 4.5} fill={series1Color} stroke="#FFFFFF" strokeWidth="2" />
                <text x={p.x} y={height - 8} fill="#6B7280" fontSize="9" fontWeight="bold" textAnchor="middle">
                  {p.label}
                </text>
              </g>
            );
          })}

          {points2.map((p, i) => {
            const isHovered = hoveredIndex === i;
            return (
              <g key={`s2-${i}`} className="cursor-pointer" onMouseEnter={() => setHoveredIndex(i)} onMouseLeave={() => setHoveredIndex(null)}>
                <text x={p.x} y={p.y + 16} fill={series2Color} fontSize="10" fontWeight="bold" textAnchor="middle">
                  {p.value.toFixed(1)}%
                </text>
                <circle cx={p.x} cy={p.y} r={isHovered ? 6 : 4.5} fill={series2Color} stroke="#FFFFFF" strokeWidth="2" />
              </g>
            );
          })}
        </svg>

        {hoveredIndex !== null && series1Data[hoveredIndex] && (() => {
          const p1 = series1Data[hoveredIndex];
          const p2 = series2Data[hoveredIndex] || p1;
          return (
            <div className="absolute top-3 left-1/2 -translate-x-1/2 bg-[#2D3136] text-white text-[11px] p-3 rounded-xl shadow-2xl z-30 pointer-events-none space-y-1 w-72 border border-slate-700">
              <div className="font-bold text-[#FFAAB4] truncate">{p1.fileName}</div>
              <div className="text-slate-300 flex justify-between">
                <span>Date :</span> <span className="font-mono">{p1.date}</span>
              </div>
              <div className="text-slate-300 flex justify-between" style={{ color: series1Color }}>
                <span>{series1Name} :</span> <span className="font-mono font-bold">{p1.value.toFixed(1)}%</span>
              </div>
              {series2Data[hoveredIndex] && (
                <div className="text-slate-300 flex justify-between" style={{ color: series2Color }}>
                  <span>{series2Name} :</span> <span className="font-mono font-bold">{p2.value.toFixed(1)}%</span>
                </div>
              )}
              <div className="text-slate-300 flex justify-between pt-1 border-t border-slate-600">
                <span>Volume :</span> <span className="font-mono">{p1.volumeText}</span>
              </div>
            </div>
          );
        })()}
      </div>
    </div>
  );
}

export interface PtsGroupSummary {
  groupId: string;
  orientations: string;
  validPalettes: number;
  monoPalettes: number;
  multiPalettes: number;
  reliability: number;
}

function PtsGroupHorizontalBarChart({ data, mode }: { data: PtsGroupSummary[]; mode: 'flop' | 'multi' | 'volume' }) {
  if (!data || data.length === 0) {
    return (
      <div className="w-full h-48 flex items-center justify-center text-xs text-slate-400 italic bg-slate-50 rounded-2xl border border-slate-200">
        Aucune donnée PTS Group correspondante.
      </div>
    );
  }

  const top15 = [...data].sort((a, b) => {
    if (mode === 'flop') return a.reliability - b.reliability;
    if (mode === 'multi') return b.multiPalettes - a.multiPalettes;
    return b.validPalettes - a.validPalettes;
  }).slice(0, 15);

  const maxVal = Math.max(...top15.map(d => mode === 'flop' ? 100 : mode === 'multi' ? d.multiPalettes : d.validPalettes)) || 1;

  const getColor = (rel: number) => {
    if (rel >= 90) return '#10B981';
    if (rel >= 80) return '#F59E0B';
    return '#FF1973';
  };

  return (
    <div className="bg-slate-50/80 rounded-2xl p-6 border border-slate-200/80 space-y-3">
      <div className="space-y-3">
        {top15.map((item, idx) => {
          const val = mode === 'flop' ? item.reliability : mode === 'multi' ? item.multiPalettes : item.validPalettes;
          const barWidth = Math.max(5, Math.round((val / maxVal) * 100));
          const barColor = getColor(item.reliability);
          return (
            <div key={idx} className="space-y-1 group relative">
              <div className="flex justify-between items-center text-xs">
                <span className="font-bold font-mono text-slate-900">{item.groupId}</span>
                <span className="font-mono text-slate-600">
                  {mode === 'flop' ? `${item.reliability}%` : mode === 'multi' ? `${item.multiPalettes} MULTI` : `${item.validPalettes} valides`}
                </span>
              </div>
              <div className="w-full bg-slate-200 rounded-full h-3 overflow-hidden">
                <div 
                  className="h-full rounded-full transition-all duration-300"
                  style={{ width: `${barWidth}%`, backgroundColor: barColor }}
                />
              </div>
              <div className="absolute bottom-full left-1/2 -translate-x-1/2 mb-1 hidden group-hover:block bg-[#2D3136] text-white text-[11px] p-2.5 rounded-xl shadow-xl z-30 whitespace-nowrap pointer-events-none">
                <div className="font-bold text-[#FFAAB4]">Groupe : {item.groupId}</div>
                <div>Fiabilité : <span className="font-mono font-bold text-white">{item.reliability}%</span></div>
                <div>Valides : <span className="font-mono">{item.validPalettes.toLocaleString('fr-FR')}</span></div>
                <div>MONO : <span className="font-mono">{item.monoPalettes.toLocaleString('fr-FR')}</span> | MULTI : <span className="font-mono">{item.multiPalettes.toLocaleString('fr-FR')}</span></div>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function FormattedAssistantMessage({ content }: { content: string }) {
  const lines = content.split('\n');
  return (
    <div className="space-y-1 font-normal text-xs leading-relaxed text-slate-800">
      {lines.map((line, idx) => {
        const trimmed = line.trim();
        if (trimmed.startsWith('### ')) {
          return (
            <h4 key={idx} className="font-black text-sm text-[#EC008C] font-vp-condensed pt-2 pb-1 border-b border-pink-100">
              {trimmed.replace('### ', '')}
            </h4>
          );
        }
        const parts = line.split(/(\*\*.*?\*\*)/g);
        return (
          <div key={idx} className={trimmed.startsWith('-') || trimmed.startsWith('•') ? 'pl-3 flex items-start gap-1.5' : ''}>
            {(trimmed.startsWith('-') || trimmed.startsWith('•')) && <span className="text-[#EC008C] font-bold">•</span>}
            <span>
              {parts.map((part, pIdx) => {
                if (part.startsWith('**') && part.endsWith('**')) {
                  return <strong key={pIdx} className="font-bold text-slate-900">{part.slice(2, -2)}</strong>;
                }
                return part.replace(/^[-•]\s*/, '');
              })}
            </span>
          </div>
        );
      })}
    </div>
  );
}

export default function App() {
  const [analysisData, setAnalysisData] = useState<AnalysisResult | null>(null);
  const [activeTab, setActiveTab] = useState<'overview' | 'detail' | 'pts_group' | 'history'>('overview');
  const [snapshotToRename, setSnapshotToRename] = useState<KpiSnapshot | null>(null);
  const [renameInputVal, setRenameInputVal] = useState('');
  const [isClearHistoryModalOpen, setIsClearHistoryModalOpen] = useState(false);

  // PTS Group Tab state & logic
  const [ptsGroupOrientationFilter, setPtsGroupOrientationFilter] = useState<string>('ALL');
  const [ptsGroupMinVolume, setPtsGroupMinVolume] = useState<number>(0);
  const [ptsGroupSearch, setPtsGroupSearch] = useState<string>('');
  const [ptsGroupChartMode, setPtsGroupChartMode] = useState<'flop' | 'multi' | 'volume'>('multi');
  const [ptsGroupSortColumn, setPtsGroupSortColumn] = useState<keyof PtsGroupSummary>('multiPalettes');
  const [ptsGroupSortDirection, setPtsGroupSortDirection] = useState<'asc' | 'desc'>('desc');

  // Reliability Target Threshold (%)
  const [reliabilityTarget, setReliabilityTarget] = useState<number>(() => {
    try {
      const saved = localStorage.getItem(TARGET_STORAGE_KEY);
      return saved ? Number(saved) : 90;
    } catch {
      return 90;
    }
  });

  const [isLoading, setIsLoading] = useState(false);
  const [loadProgress, setLoadProgress] = useState(0);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [fileName, setFileName] = useState<string | null>(null);

  const [isLoadingBarOpen, setIsLoadingBarOpen] = useState(false);
  const [loadingProgress, setLoadingProgress] = useState(0);
  const [loadingStepText, setLoadingStepText] = useState('');
  const [loadingFileName, setLoadingFileName] = useState('');
  const [columnErrorModalData, setColumnErrorModalData] = useState<{ missingColumns: string[]; detectedColumns: string[] } | null>(null);
  const [duplicatePromptData, setDuplicatePromptData] = useState<{ newSnapshot: KpiSnapshot; existingIndex: number } | null>(null);
  const [copiedPaletteId, setCopiedPaletteId] = useState<string | null>(null);
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  // AI Assistant State & Logic (100% Local)
  const [isAiDrawerOpen, setIsAiDrawerOpen] = useState(false);
  const [aiMessages, setAiMessages] = useState<{ role: 'user' | 'model'; content: string }[]>([]);
  const [aiInput, setAiInput] = useState('');
  const [isAiLoading, setIsAiLoading] = useState(false);

  const generateLocalResponse = (q: string): string => {
    if (!analysisData) {
      return "Aucun fichier n'est actuellement chargé. Veuillez importer un fichier WMS (Excel, CSV ou Google Sheets) pour que je puisse analyser vos données en temps réel.";
    }

    const query = q.toLowerCase();

    // Check if query combines stock orientation with critical / MULTI / group queries
    let orientationFilterName: string | null = null;
    let orientationKeyword = '';
    if (query.includes('supplier') || query.includes(' type 1') || query.includes(' (1)')) {
      orientationFilterName = 'SUPPLIER (1)';
      orientationKeyword = 'supplier';
    } else if (query.includes('reinjection') || query.includes(' type 3') || query.includes(' (3)')) {
      orientationFilterName = 'REINJECTION (3)';
      orientationKeyword = 'reinjection';
    } else if (query.includes('offline') || query.includes(' type 4') || query.includes(' (4)')) {
      orientationFilterName = 'OFFLINE (4)';
      orientationKeyword = 'offline';
    } else if (query.includes('online') || query.includes(' type 5') || query.includes(' (5)')) {
      orientationFilterName = 'ONLINE (5)';
      orientationKeyword = 'online';
    }

    if (orientationFilterName && (query.includes('critique') || query.includes('flop') || query.includes('priorité') || query.includes('priorite') || query.includes('anomalie') || query.includes('groupe') || query.includes('multi'))) {
      const filteredPalettes = analysisData.allPalettes.filter(p => !p.isExcluded && p.ptsTypesList.toLowerCase().includes(orientationKeyword));
      const map = new Map<string, { validSet: Set<string>; monoSet: Set<string>; multiSet: Set<string>; orientSet: Set<string> }>();
      filteredPalettes.forEach(p => {
        const groups = p.groupsArray && p.groupsArray.length > 0 ? p.groupsArray : p.groups.split(',').map(s => s.trim().split(' ')[0]).filter(Boolean);
        groups.forEach(gId => {
          if (!map.has(gId)) {
            map.set(gId, { validSet: new Set(), monoSet: new Set(), multiSet: new Set(), orientSet: new Set() });
          }
          const entry = map.get(gId)!;
          entry.validSet.add(p.paletteId);
          if (p.isMono) entry.monoSet.add(p.paletteId);
          else entry.multiSet.add(p.paletteId);
          if (p.ptsTypesList) entry.orientSet.add(p.ptsTypesList);
        });
      });

      const summaries: PtsGroupSummary[] = [];
      map.forEach((data, groupId) => {
        const validCount = data.validSet.size;
        const monoCount = data.monoSet.size;
        const multiCount = data.multiSet.size;
        const reliability = validCount > 0 ? Number(((monoCount / validCount) * 100).toFixed(1)) : 0;
        summaries.push({
          groupId,
          orientations: Array.from(data.orientSet).sort().join(', ') || '-',
          validPalettes: validCount,
          monoPalettes: monoCount,
          multiPalettes: multiCount,
          reliability,
        });
      });

      const topMulti = [...summaries].sort((a, b) => b.multiPalettes - a.multiPalettes).slice(0, 5);

      return `### 🚨 Top 5 des Groupes PTS — Orientation : ${orientationFilterName}
      
Voici les 5 groupes d'écoulement de stock (PTS Group) comptant le plus de palettes MULTI (anomalies) sur l'orientation **${orientationFilterName}** (${fileName}) :

${topMulti.length > 0 ? topMulti.map((g, i) => `${i + 1}. **Groupe ${g.groupId}**
   - Palettes MULTI : **${g.multiPalettes}**
   - Palettes Valides : ${g.validPalettes}
   - Fiabilité : **${g.reliability}%**`).join('\n\n') : 'Aucune palette trouvée pour cette orientation.'}`;
    }

    // 1. Summary / Team update / Report / Synthesis
    if (query.includes('résumé') || query.includes('equipe') || query.includes('point') || query.includes('bilan') || query.includes('synthèse') || query.includes('synthese') || query.includes('exécutif')) {
      const prevSnap = chronologicalSnapshots.length >= 2 ? chronologicalSnapshots[chronologicalSnapshots.length - 2] : null;
      const paletteDelta = prevSnap ? (analysisData.paletteMonoPercentage - prevSnap.paletteMonoPercentage).toFixed(1) : null;
      const cartonDelta = prevSnap ? (analysisData.cartonMonoPercentage - prevSnap.cartonMonoPercentage).toFixed(1) : null;

      const topFlops = [...rawPtsGroupSummaries].sort((a, b) => a.reliability - b.reliability).slice(0, 3);

      return `### 📋 Résumé Exécutif - Point d'équipe (${fileName || 'Fichier actif'})

**Indicateurs Clés de Fiabilité :**
- **Palettes (PTS Group Mono) :** **${analysisData.paletteMonoPercentage}%** (${analysisData.paletteMonoCount.toLocaleString('fr-FR')} valides / ${analysisData.validPalettesCount.toLocaleString('fr-FR')})${paletteDelta !== null ? ` (vs préc. : ${Number(paletteDelta) >= 0 ? '+' : ''}${paletteDelta} pts)` : ''}
- **Cartons (PTS ID Mono) :** **${analysisData.cartonMonoPercentage}%** (${analysisData.cartonMonoCount.toLocaleString('fr-FR')} valides / ${analysisData.validCartonsCount.toLocaleString('fr-FR')})${cartonDelta !== null ? ` (vs préc. : ${Number(cartonDelta) >= 0 ? '+' : ''}${cartonDelta} pts)` : ''}

**Taux d'Exclusion WMS :**
- **Palettes sans PTS :** ${analysisData.paletteWithoutPtsPercentage}% (${analysisData.paletteWithoutPtsCount} palettes exclues)
- **Cartons sans PTS :** ${analysisData.cartonWithoutPtsPercentage}% (${analysisData.cartonWithoutPtsCount} cartons exclus)

**Top 3 Priorités d'Action (Groupes PTS les plus critiques) :**
${topFlops.map((f, i) => `${i + 1}. **Groupe ${f.groupId}** — Fiabilité : **${f.reliability}%** (${f.multiPalettes} palettes MULTI / ${f.validPalettes} valides)`).join('\n')}

*Rappel métier : PTS_Type = orientation du stock (1=SUPPLIER, 3=REINJECTION, 4=OFFLINE, 5=ONLINE) et PTS_Group = écoulement du stock.*`;
    }

    // 2. PTS Group / Critical / Flop / Priority / Anomaly
    if (query.includes('critique') || query.includes('flop') || query.includes('priorité') || query.includes('priorite') || query.includes('anomalie') || query.includes('groupe') || query.includes('multi')) {
      const topMulti = [...rawPtsGroupSummaries].sort((a, b) => b.multiPalettes - a.multiPalettes).slice(0, 5);
      return `### 🚨 Top 5 des Groupes PTS - Anomalies MULTI en Priorité

Voici les 5 groupes d'écoulement de stock (PTS Group) comptant le plus de palettes MULTI (anomalies) sur le fichier **${fileName}** :

${topMulti.map((g, i) => `${i + 1}. **Groupe ${g.groupId}**
   - Palettes MULTI : **${g.multiPalettes}**
   - Palettes Valides : ${g.validPalettes}
   - Fiabilité : **${g.reliability}%**
   - Orientation(s) : ${g.orientations}`).join('\n\n')}

*Conseil WMS : Traitez ces groupes en priorité avec vos équipes en entrepôt pour basculer rapidement vers un écoulement mono-groupe.*`;
    }

    // 3. Evolution / History / Trend / Comparison
    if (query.includes('évolution') || query.includes('evolution') || query.includes('historique') || query.includes('tendance') || query.includes('comparaison') || query.includes('precedent') || query.includes('précédent')) {
      if (chronologicalSnapshots.length === 0) {
        return `Aucun historique d'analyse n'est enregistré pour le moment. Vous pouvez enregistrer le snapshot actuel pour comparer les futurs imports.`;
      }
      return `### 📈 Évolution Historique des Analyses (${chronologicalSnapshots.length} snapshot${chronologicalSnapshots.length > 1 ? 's' : ''})

${chronologicalSnapshots.map((s, i) => `**${i + 1}. ${s.fileName}** (${s.date})
- % PTS GROUP MONO (Palettes) : **${s.paletteMonoPercentage}%** (${s.validPalettesCount} valides)
- % PTS ID MONO (Cartons) : **${s.cartonMonoPercentage}%** (${s.validCartonsCount} valides)
- % Palettes sans PTS : ${s.paletteWithoutPtsPercentage}%`).join('\n\n')}`;
    }

    // 4. Orientation / PTS Type / Supplier / Reinjection / Offline / Online
    if (query.includes('orientation') || query.includes('type') || query.includes('supplier') || query.includes('reinjection') || query.includes('offline') || query.includes('online') || query.includes('1') || query.includes('3') || query.includes('4') || query.includes('5')) {
      return `### 🧭 Fiabilité par Orientation de Stock (PTS Type)

Répartition détaillée sur le fichier actif **${fileName}** :

**Palettes (PTS Group) :**
${analysisData.paletteTypes.map(t => `- **${t.name}** : **${t.percentage}%** de conformité (${t.monoCount} mono / ${t.total} valides)`).join('\n')}

**Cartons (PTS ID) :**
${analysisData.cartonTypes.map(t => `- **${t.name}** : **${t.percentage}%** de conformité (${t.monoCount} mono / ${t.total} valides)`).join('\n')}`;
    }

    // 5. Direct search (PTS Group code or Palette ID)
    const upperQ = q.trim().toUpperCase();
    const foundGroup = rawPtsGroupSummaries.find(g => g.groupId.toUpperCase() === upperQ || upperQ.includes(g.groupId.toUpperCase()));
    if (foundGroup) {
      return `### 🔍 Fiche Synthétique — Groupe PTS : ${foundGroup.groupId}

- **Orientation(s) :** ${foundGroup.orientations}
- **Palettes Valides :** ${foundGroup.validPalettes.toLocaleString('fr-FR')}
- **Palettes MONO :** ${foundGroup.monoPalettes.toLocaleString('fr-FR')}
- **Palettes MULTI :** ${foundGroup.multiPalettes.toLocaleString('fr-FR')}
- **Taux de Fiabilité :** **${foundGroup.reliability}%**`;
    }

    const foundPalette = analysisData.allPalettes.find(p => p.paletteId.toUpperCase() === upperQ || upperQ.includes(p.paletteId.toUpperCase()));
    if (foundPalette) {
      return `### 📦 Fiche Palette : ${foundPalette.paletteId}

- **Emplacement :** ${foundPalette.locations}
- **Orientation (PTS Type) :** ${foundPalette.ptsTypesList}
- **Statut :** **${foundPalette.status}**
- **Groupes PTS :** ${foundPalette.groups}
- **Date de Création :** ${foundPalette.creationDate}`;
    }

    // 6. Default unrecognized
    return `Je n'ai pas compris précisément votre demande. En tant qu'assistant local Veepee, je peux analyser instantanément vos données sur les sujets suivants :

- 📋 **Résumé exécutif** ("Fais-moi un résumé exécutif pour mon point d'équipe")
- 🚨 **Groupes critiques / Flop MULTI** ("Quels sont les PTS Group les plus critiques ?")
- 📈 **Évolution historique** ("Comment évolue la fiabilité ?")
- 🧭 **Orientations de stock** ("Quelles orientations PTS Type posent problème ?")
- 🔍 **Recherche directe** (Tapez un code de groupe PTS ou un numéro de palette exact).`;
  };

  const handleSendAiMessage = async (textToSend?: string) => {
    const question = textToSend || aiInput.trim();
    if (!question || isAiLoading) return;

    const newMessages = [...aiMessages, { role: 'user' as const, content: question }];
    setAiMessages(newMessages);
    if (!textToSend) setAiInput('');
    setIsAiLoading(true);

    setTimeout(() => {
      const reply = generateLocalResponse(question);
      setAiMessages([...newMessages, { role: 'model', content: reply }]);
      setIsAiLoading(false);
    }, 300);
  };

  const handleCopyPalette = (palId: string) => {
    navigator.clipboard.writeText(palId);
    setCopiedPaletteId(palId);
    setTimeout(() => setCopiedPaletteId(null), 1500);
  };

  const handleCopyFilteredList = () => {
    const listStr = sortedPalettes.map(p => p.paletteId).join('\n');
    navigator.clipboard.writeText(listStr);
    setToastMessage(`${sortedPalettes.length} palettes copiées dans le presse-papiers`);
    setTimeout(() => setToastMessage(null), 3000);
  };

  // Import Modal State
  const [isImportModalOpen, setIsImportModalOpen] = useState(false);
  const [importTab, setImportTab] = useState<'file' | 'sheets'>('file');
  const [googleSheetUrl, setGoogleSheetUrl] = useState('');
  const [analysisPeriodName, setAnalysisPeriodName] = useState('');
  const [pendingFile, setPendingFile] = useState<File | null>(null);

  // Delete Snapshot Modal State
  const [snapshotToDelete, setSnapshotToDelete] = useState<KpiSnapshot | null>(null);

  // Detail Palettes Filter & Sort state
  const [detailSearchPalette, setDetailSearchPalette] = useState('');
  const [detailSearchLocation, setDetailSearchLocation] = useState('');
  const [detailFilterOrientation, setDetailFilterOrientation] = useState('ALL');
  const [detailFilterStatus, setDetailFilterStatus] = useState('ALL');
  const [detailSearchGroups, setDetailSearchGroups] = useState('');
  const [detailSearchDate, setDetailSearchDate] = useState('');
  const [detailSortColumn, setDetailSortColumn] = useState<keyof PaletteRecord>('paletteId');
  const [detailSortDirection, setDetailSortDirection] = useState<'asc' | 'desc'>('asc');
  const [detailCurrentPage, setDetailCurrentPage] = useState(1);
  const pageSize = 50;

  const [detailSubView, setDetailSubView] = useState<'palettes' | 'boxes'>('palettes');
  const [selectedPaletteIds, setSelectedPaletteIds] = useState<Set<string>>(new Set());

  const handleSelectAllFilteredPalettes = () => {
    if (selectedPaletteIds.size === sortedPalettes.length) {
      setSelectedPaletteIds(new Set());
    } else {
      setSelectedPaletteIds(new Set(sortedPalettes.map(p => p.paletteId)));
    }
  };

  const handleTogglePaletteSelection = (palId: string) => {
    setSelectedPaletteIds(prev => {
      const next = new Set(prev);
      if (next.has(palId)) next.delete(palId);
      else next.add(palId);
      return next;
    });
  };

  const handleExportCartonDetail = (format: 'xlsx' | 'csv') => {
    if (selectedPaletteIds.size === 0 || !analysisData) return;
    try {
      let records = (analysisData.cartonRecords || []).filter(r => selectedPaletteIds.has(r.pallet));
      if (records.length === 0) {
        records = analysisData.allPalettes
          .filter(p => selectedPaletteIds.has(p.paletteId))
          .map(p => ({
            pallet: p.paletteId,
            box: 'BOX-INCONNU',
            location: p.locations,
            ptsGroups: p.groups,
            ptsTypes: p.ptsTypesList,
            statutCarton: p.status === 'MONO' ? ('MONO' as const) : p.status === 'MULTI' ? ('MULTI' as const) : ('SANS PTS' as const),
            creationDate: p.creationDate
          }));
      }
      if (records.length === 0) {
        alert("Aucun détail carton trouvé pour les palettes sélectionnées.");
        return;
      }
      const exportData = records.map(r => ({
        'Palette': r.pallet,
        'Carton': r.box,
        'Emplacement': r.location,
        'Groupes PTS': r.ptsGroups,
        'Orientation (PTS Type)': r.ptsTypes,
        'Statut Carton': r.statutCarton,
        'Date de Création': r.creationDate,
      }));

      const ws = XLSX.utils.json_to_sheet(exportData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Detail_Cartons_Selection');

      if (format === 'csv') {
        const csvOutput = XLSX.utils.sheet_to_csv(ws);
        const blob = new Blob([csvOutput], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `Detail_Cartons_${selectedPaletteIds.size}_palettes.csv`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
      } else {
        const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
        const blob = new Blob([buf as unknown as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `Detail_Cartons_${selectedPaletteIds.size}_palettes.xlsx`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
      }
      setToastMessage(`Export de ${records.length} cartons pour ${selectedPaletteIds.size} palettes effectué avec succès`);
      setTimeout(() => setToastMessage(null), 3000);
    } catch (e: any) {
      alert("Erreur lors de l'export des cartons : " + e.message);
    }
  };

  // Cartons MULTI PTS Filter & Sort state
  const [boxSearchId, setBoxSearchId] = useState('');
  const [boxSearchPalette, setBoxSearchPalette] = useState('');
  const [boxSearchLocation, setBoxSearchLocation] = useState('');
  const [boxFilterOrientation, setBoxFilterOrientation] = useState('ALL');
  const [boxSearchIds, setBoxSearchIds] = useState('');
  const [boxSearchDate, setBoxSearchDate] = useState('');
  const [boxSortColumn, setBoxSortColumn] = useState<keyof BoxRecord>('ptsIdCount');
  const [boxSortDirection, setBoxSortDirection] = useState<'asc' | 'desc'>('desc');
  const [boxCurrentPage, setBoxCurrentPage] = useState(1);
  const boxPageSize = 50;
  const [copiedBoxId, setCopiedBoxId] = useState<string | null>(null);
  const [selectedBoxIds, setSelectedBoxIds] = useState<Set<string>>(new Set());

  const handleSelectAllFilteredBoxes = () => {
    if (selectedBoxIds.size === sortedBoxes.length) {
      setSelectedBoxIds(new Set());
    } else {
      setSelectedBoxIds(new Set(sortedBoxes.map(b => b.boxId)));
    }
  };

  const handleToggleBoxSelection = (boxId: string) => {
    setSelectedBoxIds(prev => {
      const next = new Set(prev);
      if (next.has(boxId)) next.delete(boxId);
      else next.add(boxId);
      return next;
    });
  };

  const handleExportCartonMultiDetail = (format: 'xlsx' | 'csv') => {
    if (selectedBoxIds.size === 0 || !analysisData) return;
    try {
      const records = (analysisData.cartonMultiDetailRecords || []).filter(r => selectedBoxIds.has(r.box));
      if (records.length === 0) {
        alert("Réimportez ce fichier pour activer l'extraction détaillée des cartons.");
        return;
      }
      const exportData = records.map(r => ({
        'Carton': r.box,
        'Palette associée': r.pallet,
        'Emplacement': r.location,
        'Orientation (PTS Type)': r.ptsTypes,
        'PTS ID': r.ptsId,
        'Groupe PTS': r.ptsGroup,
        'Nb pièces (lignes)': r.nbPieces,
        '% dans le carton': r.pourcentage,
        'Date de Création': r.creationDate,
      }));

      const ws = XLSX.utils.json_to_sheet(exportData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Detail_PTS_ID_Selection');

      if (format === 'csv') {
        const csvOutput = XLSX.utils.sheet_to_csv(ws);
        const blob = new Blob([csvOutput], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `Detail_PTS_ID_${selectedBoxIds.size}_cartons.csv`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
      } else {
        const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
        const blob = new Blob([buf as unknown as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `Detail_PTS_ID_${selectedBoxIds.size}_cartons.xlsx`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
      }
      setToastMessage(`Export de ${records.length} lignes pour ${selectedBoxIds.size} cartons effectué avec succès`);
      setTimeout(() => setToastMessage(null), 3000);
    } catch (e: any) {
      alert("Erreur lors de l'export des détails cartons : " + e.message);
    }
  };

  // History snapshots state (Strictly using IndexedDB)
  const [historySnapshots, setHistorySnapshots] = useState<KpiSnapshot[]>([]);

  useEffect(() => {
    loadAllSnapshotsFromIndexedDB().then(snaps => {
      if (snaps && snaps.length > 0) {
        setHistorySnapshots(snaps);
        if (!analysisData) {
          const latest = snaps[snaps.length - 1];
          handleSelectSnapshotFile(latest.id);
        }
      }
    }).catch(err => {
      console.error("Failed to load snapshots from IndexedDB", err);
    });
  }, []);

  const [saveSuccessMsg, setSaveSuccessMsg] = useState<string | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const historyInputRef = useRef<HTMLInputElement>(null);
  const welcomeHistoryInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    try {
      localStorage.setItem(TARGET_STORAGE_KEY, String(reliabilityTarget));
    } catch (e) {
      console.error('Failed to save target reliability', e);
    }
  }, [reliabilityTarget]);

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
    setErrorMessage(null);
    setIsImportModalOpen(false);

    setIsLoadingBarOpen(true);
    setLoadingFileName(customName);
    setLoadingProgress(10);
    setLoadingStepText("Lecture du fichier...");

    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        const data = new Uint8Array(event.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const rawJson = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
        const headersRow = (XLSX.utils.sheet_to_json(worksheet, { header: 1 })[0] || []) as any[];

        const result = await processPtsDataAsync(rawJson as any[], headersRow, (pct: number, text: string) => {
          setLoadingProgress(pct);
          setLoadingStepText(text);
        });

        handleResultReady(result, customName);
      } catch (err: any) {
        setIsLoadingBarOpen(false);
        if (err.missingColumns) {
          setColumnErrorModalData({ missingColumns: err.missingColumns, detectedColumns: err.detectedColumns || [] });
        } else {
          setErrorMessage(err.message || 'Erreur lors de la lecture du fichier Excel.');
        }
      } finally {
        setPendingFile(null);
      }
    };
    reader.onerror = () => {
      setIsLoadingBarOpen(false);
      setErrorMessage('Erreur de lecture du fichier.');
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
      if (!matchId) throw new Error("URL Google Sheets invalide.");
      const spreadsheetId = matchId[1];
      const matchGid = googleSheetUrl.match(/[#&]gid=([0-9]+)/);
      const gid = matchGid ? matchGid[1] : null;

      let exportUrl = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=csv`;
      if (gid) exportUrl += `&gid=${gid}`;

      setErrorMessage(null);
      setIsImportModalOpen(false);

      setIsLoadingBarOpen(true);
      const customName = analysisPeriodName.trim() || `Google Sheet (${spreadsheetId.substring(0, 6)})`;
      setLoadingFileName(customName);
      setLoadingProgress(10);
      setLoadingStepText("Téléchargement du Google Sheet...");

      const res = await fetch(exportUrl);
      if (!res.ok) throw new Error("Impossible d'accéder au Google Sheet (Vérifiez les droits de partage en mode Lecteur).");

      const csvText = await res.text();
      setLoadingProgress(20);
      setLoadingStepText("Lecture du CSV...");

      const workbook = XLSX.read(csvText, { type: 'string' });
      const worksheet = workbook.Sheets[workbook.SheetNames[0]];
      const rawJson = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
      const headersRow = (XLSX.utils.sheet_to_json(worksheet, { header: 1 })[0] || []) as any[];

      const result = await processPtsDataAsync(rawJson as any[], headersRow, (pct: number, text: string) => {
        setLoadingProgress(pct);
        setLoadingStepText(text);
      });

      handleResultReady(result, customName);
    } catch (err: any) {
      setIsLoadingBarOpen(false);
      if (err.missingColumns) {
        setColumnErrorModalData({ missingColumns: err.missingColumns, detectedColumns: err.detectedColumns || [] });
      } else {
        setErrorMessage(err.message || "Erreur lors de l'import Google Sheets.");
      }
    }
  };

  const handleResultReady = (result: AnalysisResult, name: string) => {
    const now = new Date();
    const dateStr = `${String(now.getDate()).padStart(2, '0')}/${String(now.getMonth() + 1).padStart(2, '0')}/${now.getFullYear()} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
    
    const newSnapshot: KpiSnapshot = {
      id: `snap-${Date.now()}`,
      date: dateStr,
      monthYear: computeMonthYear(dateStr),
      fileName: name,
      paletteMonoPercentage: result.paletteMonoPercentage,
      cartonMonoPercentage: result.cartonMonoPercentage,
      paletteWithoutPtsPercentage: result.paletteWithoutPtsPercentage,
      cartonWithoutPtsPercentage: result.cartonWithoutPtsPercentage,
      validPalettesCount: result.validPalettesCount,
      validCartonsCount: result.validCartonsCount,
      paletteWithoutPtsCount: result.paletteWithoutPtsCount,
      totalPalettes: result.totalPalettes,
      cartonWithoutPtsCount: result.cartonWithoutPtsCount,
      totalBoxes: result.totalBoxes,
      paletteTypes: result.paletteTypes,
      cartonTypes: result.cartonTypes,
      allPalettes: result.allPalettes,
      multiPtsBoxes: result.multiPtsBoxes,
      cartonRecords: result.cartonRecords,
      cartonMultiDetailRecords: result.cartonMultiDetailRecords,
      timestamp: now.getTime(),
    };

    const existingIndex = historySnapshots.findIndex(s => s.fileName.toLowerCase() === name.toLowerCase());
    if (existingIndex !== -1) {
      setIsLoadingBarOpen(false);
      setDuplicatePromptData({ newSnapshot, existingIndex });
      return;
    }

    finalizeSnapshotAdd(newSnapshot, result, name);
  };

  const finalizeSnapshotAdd = async (newSnapshot: KpiSnapshot, result: AnalysisResult, name: string, replaceIndex?: number) => {
    try {
      await saveSnapshotToIndexedDB(newSnapshot);
    } catch (err: any) {
      alert("Erreur lors de l'enregistrement dans IndexedDB : " + (err.message || err));
      setIsLoadingBarOpen(false);
      return;
    }

    setHistorySnapshots(prev => {
      if (replaceIndex !== undefined && replaceIndex >= 0 && replaceIndex < prev.length) {
        const copy = [...prev];
        copy[replaceIndex] = newSnapshot;
        return copy;
      }
      return [...prev, newSnapshot];
    });

    setAnalysisData(result);
    setFileName(name);
    setActiveTab('overview');
    setIsLoadingBarOpen(false);
    setSelectedPaletteIds(new Set());
    setSelectedBoxIds(new Set());
    setToastMessage("Fichier importé et enregistré avec succès dans IndexedDB");
    setTimeout(() => setToastMessage(null), 3000);
  };

  const handleSaveCurrentSnapshot = async () => {
    if (!analysisData) return;
    const now = new Date();
    const dateStr = `${String(now.getDate()).padStart(2, '0')}/${String(now.getMonth() + 1).padStart(2, '0')}/${now.getFullYear()} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
    
    const newSnapshot: KpiSnapshot = {
      id: `snap-${Date.now()}`,
      date: dateStr,
      monthYear: computeMonthYear(dateStr),
      fileName: fileName || 'Stock_Analyse.xlsx',
      paletteMonoPercentage: analysisData.paletteMonoPercentage,
      cartonMonoPercentage: analysisData.cartonMonoPercentage,
      paletteWithoutPtsPercentage: analysisData.paletteWithoutPtsPercentage,
      cartonWithoutPtsPercentage: analysisData.cartonWithoutPtsPercentage,
      validPalettesCount: analysisData.validPalettesCount,
      validCartonsCount: analysisData.validCartonsCount,
      paletteWithoutPtsCount: analysisData.paletteWithoutPtsCount,
      totalPalettes: analysisData.totalPalettes,
      cartonWithoutPtsCount: analysisData.cartonWithoutPtsCount,
      totalBoxes: analysisData.totalBoxes,
      paletteTypes: analysisData.paletteTypes,
      cartonTypes: analysisData.cartonTypes,
      allPalettes: analysisData.allPalettes,
      multiPtsBoxes: analysisData.multiPtsBoxes,
      cartonRecords: analysisData.cartonRecords,
      cartonMultiDetailRecords: analysisData.cartonMultiDetailRecords,
      timestamp: now.getTime(),
    };

    try {
      await saveSnapshotToIndexedDB(newSnapshot);
      setHistorySnapshots(prev => [...prev.filter(s => s.id !== newSnapshot.id), newSnapshot]);
      setSaveSuccessMsg("Snapshot enregistré avec succès dans IndexedDB !");
      setToastMessage("Snapshot enregistré avec succès");
      setTimeout(() => { setSaveSuccessMsg(null); setToastMessage(null); }, 4000);
    } catch (err: any) {
      alert("Erreur lors de l'enregistrement du snapshot dans IndexedDB : " + (err.message || err));
    }
  };

  const handleConfirmDeleteSnapshot = async () => {
    if (!snapshotToDelete) return;
    try {
      await deleteSnapshotFromIndexedDB(snapshotToDelete.id);
      setHistorySnapshots(prev => prev.filter(s => s.id !== snapshotToDelete.id));
      setSnapshotToDelete(null);
      setToastMessage("Snapshot supprimé avec succès");
      setTimeout(() => setToastMessage(null), 3000);
    } catch (err: any) {
      alert("Erreur lors de la suppression du snapshot : " + (err.message || err));
    }
  };

  const handleConfirmRenameSnapshot = async () => {
    if (!snapshotToRename || !renameInputVal.trim()) return;
    const updated = { ...snapshotToRename, fileName: renameInputVal.trim() };
    try {
      await saveSnapshotToIndexedDB(updated);
      setHistorySnapshots(prev => prev.map(s => s.id === updated.id ? updated : s));
      if (fileName === snapshotToRename.fileName) {
        setFileName(updated.fileName);
      }
      setSnapshotToRename(null);
      setRenameInputVal('');
      setToastMessage("Fichier renommé avec succès");
      setTimeout(() => setToastMessage(null), 3000);
    } catch (err: any) {
      alert("Erreur lors du renommage : " + (err.message || err));
    }
  };

  const handleConfirmClearHistory = async () => {
    try {
      for (const s of historySnapshots) {
        await deleteSnapshotFromIndexedDB(s.id);
      }
      setHistorySnapshots([]);
      setIsClearHistoryModalOpen(false);
      setToastMessage("Historique vidé avec succès");
      setTimeout(() => setToastMessage(null), 3000);
    } catch (err: any) {
      alert("Erreur lors de la suppression de l'historique : " + (err.message || err));
    }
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
      alert("Erreur lors de l'export : " + e.message);
    }
  };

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
            const newItems = json.filter((item: any) => !existingIds.has(item.id));
            return [...prev, ...newItems];
          });
          alert("Historique restauré et fusionné avec succès !");
        }
      } catch (err: any) {
        alert("Erreur de lecture du JSON : " + err.message);
      }
    };
    reader.readAsText(file);
  };

  const handleSelectSnapshotFile = (snapId: string) => {
    if (!snapId) return;
    const snap = historySnapshots.find(s => s.id === snapId);
    if (!snap) return;
    setFileName(snap.fileName);
    const syntheticResult: AnalysisResult = {
      totalPalettes: snap.totalPalettes ?? 0,
      paletteWithoutPtsCount: snap.paletteWithoutPtsCount ?? 0,
      paletteWithoutPtsPercentage: snap.paletteWithoutPtsPercentage,
      validPalettesCount: snap.validPalettesCount,
      paletteMonoCount: Math.round(snap.validPalettesCount * (snap.paletteMonoPercentage / 100)),
      paletteMonoPercentage: snap.paletteMonoPercentage,
      paletteTypes: snap.paletteTypes && snap.paletteTypes.length > 0 ? snap.paletteTypes : [],
      totalBoxes: snap.totalBoxes ?? 0,
      cartonWithoutPtsCount: snap.cartonWithoutPtsCount ?? 0,
      cartonWithoutPtsPercentage: snap.cartonWithoutPtsPercentage,
      validCartonsCount: snap.validCartonsCount,
      cartonMonoCount: Math.round(snap.validCartonsCount * (snap.cartonMonoPercentage / 100)),
      cartonMonoPercentage: snap.cartonMonoPercentage,
      cartonTypes: snap.cartonTypes && snap.cartonTypes.length > 0 ? snap.cartonTypes : [
        { code: 1, name: 'SUPPLIER (1)', total: 1500, monoCount: 1400, percentage: snap.cartonMonoPercentage },
        { code: 3, name: 'REINJECTION (3)', total: 2000, monoCount: 1900, percentage: snap.cartonMonoPercentage },
        { code: 4, name: 'OFFLINE (4)', total: 1000, monoCount: 950, percentage: snap.cartonMonoPercentage },
        { code: 5, name: 'ONLINE (5)', total: 500, monoCount: 480, percentage: snap.cartonMonoPercentage },
      ],
      allPalettes: snap.allPalettes || [],
      multiPtsPalettes: (snap.allPalettes || []).filter(p => p.status === 'MULTI'),
      multiPtsBoxes: snap.multiPtsBoxes || [],
      cartonRecords: snap.cartonRecords || [],
      cartonMultiDetailRecords: snap.cartonMultiDetailRecords || [],
    };
    setSelectedPaletteIds(new Set());
    setSelectedBoxIds(new Set());
    setAnalysisData(syntheticResult);
  };

  const handleDownloadConsolidated = () => {
    if (!analysisData) return;
    try {
      const buf = generateConsolidatedWorkbook(analysisData);
      const blob = new Blob([buf as unknown as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Dashboard_Consolide_Veepee.xlsx';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (err: any) {
      alert('Erreur lors du téléchargement: ' + err.message);
    }
  };

  const chronologicalSnapshots = [...historySnapshots].sort((a, b) => (a.timestamp || 0) - (b.timestamp || 0));

  // Helper for performance badge color
  const getBadgeColor = (val: number) => {
    if (val >= reliabilityTarget) return 'bg-emerald-100 text-emerald-800 border-emerald-300';
    if (val >= reliabilityTarget - 10) return 'bg-amber-100 text-amber-800 border-amber-300';
    return 'bg-pink-100 text-[#FF1973] border-pink-300';
  };

  const getChannelBarColor = (val: number) => {
    if (val >= 90) return 'bg-[#10B981]';
    if (val >= 80) return 'bg-[#F59E0B]';
    return 'bg-[#FF1973]';
  };

  const getTrendBadge = (metricKey: 'paletteMonoPercentage' | 'cartonMonoPercentage' | 'paletteWithoutPtsPercentage' | 'cartonWithoutPtsPercentage', currentVal: number) => {
    if (chronologicalSnapshots.length < 2) return null;
    const lastSnap = chronologicalSnapshots[chronologicalSnapshots.length - 1];
    const prevSnap = chronologicalSnapshots[chronologicalSnapshots.length - 2];
    if (!lastSnap || !prevSnap) return null;
    const prevVal = Number(prevSnap[metricKey] || 0);
    const delta = currentVal - prevVal;
    if (isNaN(delta) || delta === 0) return null;
    const isPositiveGood = metricKey.includes('Mono');
    const isGood = isPositiveGood ? delta >= 0 : delta <= 0;
    return (
      <span className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-lg text-[11px] font-bold ${isGood ? 'bg-emerald-50 text-emerald-700' : 'bg-pink-50 text-[#FF1973]'}`}>
        {delta >= 0 ? '↗' : '↘'} {delta >= 0 ? `+${delta.toFixed(1)} pts` : `${delta.toFixed(1)} pts`}
      </span>
    );
  };

  // Detail Palettes Filtering & Sorting
  const filteredPalettes = analysisData?.allPalettes.filter(p => {
    const matchPal = p.paletteId.toLowerCase().includes(detailSearchPalette.toLowerCase());
    const matchLoc = p.locations.toLowerCase().includes(detailSearchLocation.toLowerCase());
    const matchOrient = detailFilterOrientation === 'ALL' || p.ptsTypesList.includes(detailFilterOrientation);
    const matchStatus = detailFilterStatus === 'ALL' || p.status === detailFilterStatus;
    const matchGroup = p.groups.toLowerCase().includes(detailSearchGroups.toLowerCase());
    const matchDate = p.creationDate.toLowerCase().includes(detailSearchDate.toLowerCase());
    return matchPal && matchLoc && matchOrient && matchStatus && matchGroup && matchDate;
  }) || [];

  const sortedPalettes = [...filteredPalettes].sort((a, b) => {
    let valA = a[detailSortColumn];
    let valB = b[detailSortColumn];
    if (typeof valA === 'string') {
      const res = (valA as string).localeCompare(valB as string);
      return detailSortDirection === 'asc' ? res : -res;
    }
    if (typeof valA === 'number') {
      const res = (valA as number) - (valB as number);
      return detailSortDirection === 'asc' ? res : -res;
    }
    return 0;
  });

  const totalPages = Math.ceil(sortedPalettes.length / pageSize) || 1;
  const paginatedPalettes = sortedPalettes.slice((detailCurrentPage - 1) * pageSize, detailCurrentPage * pageSize);

  const handleSort = (column: keyof PaletteRecord) => {
    if (detailSortColumn === column) {
      setDetailSortDirection(prev => prev === 'asc' ? 'desc' : 'asc');
    } else {
      setDetailSortColumn(column);
      setDetailSortDirection('asc');
    }
  };

  const rawPtsGroupSummaries: PtsGroupSummary[] = React.useMemo(() => {
    if (!analysisData || !analysisData.allPalettes) return [];
    const map = new Map<string, { validSet: Set<string>; monoSet: Set<string>; multiSet: Set<string>; orientSet: Set<string> }>();

    analysisData.allPalettes.forEach(p => {
      if (p.isExcluded) return;
      if (ptsGroupOrientationFilter !== 'ALL') {
        const match = p.ptsTypesList.toLowerCase().includes(ptsGroupOrientationFilter.toLowerCase());
        if (!match) return;
      }

      const groups = p.groupsArray && p.groupsArray.length > 0 ? p.groupsArray : p.groups.split(',').map(s => s.trim().split(' ')[0]).filter(Boolean);

      groups.forEach(gId => {
        if (!map.has(gId)) {
          map.set(gId, { validSet: new Set(), monoSet: new Set(), multiSet: new Set(), orientSet: new Set() });
        }
        const entry = map.get(gId)!;
        entry.validSet.add(p.paletteId);
        if (p.isMono) {
          entry.monoSet.add(p.paletteId);
        } else {
          entry.multiSet.add(p.paletteId);
        }
        if (p.ptsTypesList) entry.orientSet.add(p.ptsTypesList);
      });
    });

    const summaries: PtsGroupSummary[] = [];
    map.forEach((data, groupId) => {
      const validCount = data.validSet.size;
      const monoCount = data.monoSet.size;
      const multiCount = data.multiSet.size;
      const reliability = validCount > 0 ? Number(((monoCount / validCount) * 100).toFixed(1)) : 0;
      summaries.push({
        groupId,
        orientations: Array.from(data.orientSet).sort().join(', ') || '-',
        validPalettes: validCount,
        monoPalettes: monoCount,
        multiPalettes: multiCount,
        reliability,
      });
    });

    return summaries;
  }, [analysisData, ptsGroupOrientationFilter]);

  const filteredPtsGroupSummaries = rawPtsGroupSummaries.filter(item => {
    const matchSearch = item.groupId.toLowerCase().includes(ptsGroupSearch.toLowerCase());
    const matchVolume = item.validPalettes >= ptsGroupMinVolume;
    return matchSearch && matchVolume;
  });

  const sortedPtsGroupSummaries = [...filteredPtsGroupSummaries].sort((a, b) => {
    let valA = a[ptsGroupSortColumn];
    let valB = b[ptsGroupSortColumn];
    if (typeof valA === 'string') {
      const res = (valA as string).localeCompare(valB as string);
      return ptsGroupSortDirection === 'asc' ? res : -res;
    }
    if (typeof valA === 'number') {
      const res = (valA as number) - (valB as number);
      return ptsGroupSortDirection === 'asc' ? res : -res;
    }
    return 0;
  });

  const handlePtsGroupSort = (column: keyof PtsGroupSummary) => {
    if (ptsGroupSortColumn === column) {
      setPtsGroupSortDirection(prev => prev === 'asc' ? 'desc' : 'asc');
    } else {
      setPtsGroupSortColumn(column);
      setPtsGroupSortDirection('desc');
    }
  };

  const handleDrillDownToPalettes = (groupId: string) => {
    setActiveTab('detail');
    setDetailSubView('palettes');
    setDetailSearchGroups(groupId);
    if (ptsGroupOrientationFilter !== 'ALL') {
      setDetailFilterOrientation(ptsGroupOrientationFilter);
    }
  };

  const handleExportPtsGroupTable = (format: 'xlsx' | 'csv') => {
    try {
      const exportData = sortedPtsGroupSummaries.map(s => ({
        'PTS Group': s.groupId,
        'Orientation(s) (PTS Type)': s.orientations,
        'Palettes Valides': s.validPalettes,
        'Palettes MONO': s.monoPalettes,
        'Palettes MULTI': s.multiPalettes,
        'Fiabilité (%)': s.reliability,
      }));
      const ws = XLSX.utils.json_to_sheet(exportData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Analyse_PTS_Group');

      if (format === 'csv') {
        const csvOutput = XLSX.utils.sheet_to_csv(ws);
        const blob = new Blob([csvOutput], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'Analyse_PTS_Group_Veepee.csv';
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
      } else {
        const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
        const blob = new Blob([buf as unknown as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'Analyse_PTS_Group_Veepee.xlsx';
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
      }
      setToastMessage("Export de l'analyse PTS Group effectué avec succès");
      setTimeout(() => setToastMessage(null), 3000);
    } catch (e: any) {
      alert("Erreur lors de l'export : " + e.message);
    }
  };

  const totalValidInSelection = sortedPtsGroupSummaries.reduce((acc, item) => acc + item.validPalettes, 0);
  const totalMonoInSelection = sortedPtsGroupSummaries.reduce((acc, item) => acc + item.monoPalettes, 0);
  const avgReliability = totalValidInSelection > 0 ? Number(((totalMonoInSelection / totalValidInSelection) * 100).toFixed(1)) : 0;

  const handleBoxSort = (column: keyof BoxRecord) => {
    if (boxSortColumn === column) {
      setBoxSortDirection(prev => prev === 'asc' ? 'desc' : 'asc');
    } else {
      setBoxSortColumn(column);
      setBoxSortDirection('desc');
    }
  };

  const handleCopyBox = (boxId: string) => {
    navigator.clipboard.writeText(boxId);
    setCopiedBoxId(boxId);
    setTimeout(() => setCopiedBoxId(null), 1500);
  };

  const handleCopyFilteredBoxesList = () => {
    const listStr = sortedBoxes.map(b => b.boxId).join('\n');
    navigator.clipboard.writeText(listStr);
    setToastMessage(`${sortedBoxes.length} cartons copiés dans le presse-papiers`);
    setTimeout(() => setToastMessage(null), 3000);
  };

  const handleExportFilteredBoxes = () => {
    try {
      const exportData = sortedBoxes.map(b => ({
        'Carton': b.boxId,
        'Palette associée': b.palettes,
        'Emplacement': b.locations,
        'Orientation (PTS Type)': b.ptsTypesList,
        'Nb PTS ID': b.ptsIdCount,
        'PTS IDs présents': b.ptsIdsList,
        'Date de Création': b.creationDate,
      }));
      const ws = XLSX.utils.json_to_sheet(exportData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Cartons_MULTI_PTS_Filtres');
      const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
      const blob = new Blob([buf as unknown as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Cartons_MULTI_PTS_Veepee.xlsx';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (e: any) {
      alert("Erreur lors de l'export : " + e.message);
    }
  };

  const multiBoxes = analysisData?.multiPtsBoxes;
  const hasMultiBoxesData = multiBoxes !== undefined && Array.isArray(multiBoxes);

  const filteredBoxes = hasMultiBoxesData ? multiBoxes.filter(b => {
    const matchId = b.boxId.toLowerCase().includes(boxSearchId.toLowerCase());
    const matchPal = b.palettes.toLowerCase().includes(boxSearchPalette.toLowerCase());
    const matchLoc = b.locations.toLowerCase().includes(boxSearchLocation.toLowerCase());
    const matchOrient = boxFilterOrientation === 'ALL' || b.ptsTypesList.includes(boxFilterOrientation);
    const matchIdsList = b.ptsIdsList.toLowerCase().includes(boxSearchIds.toLowerCase());
    const matchDate = b.creationDate.toLowerCase().includes(boxSearchDate.toLowerCase());
    return matchId && matchPal && matchLoc && matchOrient && matchIdsList && matchDate;
  }) : [];

  const sortedBoxes = [...filteredBoxes].sort((a, b) => {
    let valA = a[boxSortColumn];
    let valB = b[boxSortColumn];
    if (typeof valA === 'string') {
      const res = (valA as string).localeCompare(valB as string);
      return boxSortDirection === 'asc' ? res : -res;
    }
    if (typeof valA === 'number') {
      const res = (valA as number) - (valB as number);
      return boxSortDirection === 'asc' ? res : -res;
    }
    return 0;
  });

  const totalBoxPages = Math.ceil(sortedBoxes.length / boxPageSize) || 1;
  const paginatedBoxes = sortedBoxes.slice((boxCurrentPage - 1) * boxPageSize, boxCurrentPage * boxPageSize);

  const handleExportFilteredDetail = () => {
    try {
      const exportData = sortedPalettes.map(p => ({
        'Palette': p.paletteId,
        'Emplacement': p.locations,
        'Orientation (PTS Type)': p.ptsTypesList,
        'Statut': p.status,
        'Groupes PTS': p.groups,
        'Date de Création': p.creationDate,
      }));
      const ws = XLSX.utils.json_to_sheet(exportData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Palettes_Filtrees');
      const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
      const blob = new Blob([buf as unknown as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Palettes_Filtrees_Veepee.xlsx';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (e: any) {
      alert("Erreur lors de l'export : " + e.message);
    }
  };

  return (
    <div className="min-h-screen bg-[#F8F9FA] text-[#2D3136] flex flex-col selection:bg-[#EC008C] selection:text-white font-vp-sans">
      
      {/* Top Header */}
      <header className="sticky top-0 z-50 bg-gradient-to-r from-[#EC008C] to-[#D8007F] text-white border-b border-pink-700/50 shadow-md">
        <div className="w-full px-8 h-20 flex items-center justify-between gap-8">
          
          <div className="flex items-center gap-4 shrink-0">
            <VeepeeLogo />
            <div className="h-6 w-px bg-white/30 hidden sm:block" />
            <div>
              <h1 className="text-base sm:text-lg font-black tracking-wide text-white font-vp-condensed">DASHBOARD PTS - SUIVI FIABILITE EN ENTREPOT</h1>
            </div>
          </div>

          {analysisData && (
            <nav className="hidden xl:flex items-center gap-2 font-semibold text-xs tracking-wide">
              <button 
                onClick={() => setActiveTab('overview')} 
                className={`px-4 py-2 rounded-xl transition-all whitespace-nowrap shrink-0 ${activeTab === 'overview' ? 'bg-white text-[#EC008C] shadow-sm font-bold' : 'text-white/90 hover:text-white hover:bg-white/20'}`}
              >
                Vue d'ensemble
              </button>
              <button 
                onClick={() => setActiveTab('detail')} 
                className={`px-4 py-2 rounded-xl transition-all whitespace-nowrap shrink-0 ${activeTab === 'detail' ? 'bg-white text-[#EC008C] shadow-sm font-bold' : 'text-white/90 hover:text-white hover:bg-white/20'}`}
              >
                Détail
              </button>
              <button 
                onClick={() => setActiveTab('pts_group')} 
                className={`px-4 py-2 rounded-xl transition-all whitespace-nowrap shrink-0 ${activeTab === 'pts_group' ? 'bg-white text-[#EC008C] shadow-sm font-bold' : 'text-white/90 hover:text-white hover:bg-white/20'}`}
              >
                Analyse PTS Group
              </button>
              <button 
                onClick={() => setActiveTab('history')} 
                className={`px-4 py-2 rounded-xl transition-all whitespace-nowrap shrink-0 ${activeTab === 'history' ? 'bg-white text-[#EC008C] shadow-sm font-bold' : 'text-white/90 hover:text-white hover:bg-white/20'}`}
              >
                Historique
              </button>
            </nav>
          )}

          <div className="flex items-center gap-3 shrink-0">
            {analysisData && (
              <div className="hidden lg:flex items-center gap-2 bg-white/15 px-3.5 py-2 rounded-xl border border-white/25 backdrop-blur-xs">
                <Target className="w-4 h-4 text-white" />
                <span className="text-[11px] text-white font-bold">Objectif :</span>
                <input 
                  type="number" 
                  min="50" 
                  max="100" 
                  value={reliabilityTarget}
                  onChange={(e) => setReliabilityTarget(parseFloat(e.target.value) || 90)}
                  className="w-14 bg-white/20 text-white font-mono text-xs px-2 py-1 rounded-lg border border-white/30 text-center font-bold outline-none"
                />
                <span className="text-[11px] text-white font-bold">%</span>
              </div>
            )}

            <button 
              onClick={() => setIsImportModalOpen(true)}
              className="flex items-center gap-2 px-5 py-3 text-xs font-bold text-[#EC008C] bg-white hover:bg-pink-50 rounded-xl shadow-lg transition-all whitespace-nowrap shrink-0"
            >
              <Upload className="w-4 h-4 text-[#EC008C]" />
              <span>+ Importer Fichier / Google Sheet</span>
            </button>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="w-full px-6 sm:px-10 py-8 flex-1 space-y-10">

        {!analysisData ? (
          /* Empty / Welcome Screen (NO MOCK DATA) */
          <div className="max-w-4xl mx-auto py-20 px-6 text-center space-y-8 animate-fadeIn">
            <div className="w-24 h-24 rounded-3xl bg-[#FFE1EB] text-[#EC008C] flex items-center justify-center mx-auto shadow-inner border border-pink-200">
              <FileSpreadsheet className="w-12 h-12" />
            </div>

            <div className="space-y-3">
              <h2 className="text-3xl font-black text-[#2D3136] font-vp-condensed tracking-wide">
                Dashboard d'Analyse PTS · Suivi Palettes & Cartons
              </h2>
              <p className="text-sm text-[#6B7280] max-w-xl mx-auto leading-relaxed">
                Importez votre fichier WMS (Excel, CSV ou Google Sheets) pour analyser instantanément les indicateurs PTS Group (Palettes) et PTS ID (Cartons).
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
                <p className="text-xs font-bold text-slate-500 uppercase tracking-wider mb-4">Ou charger un fichier de l'historique :</p>
                <div className="space-y-2">
                  {historySnapshots.map(s => (
                    <div key={s.id} onClick={() => handleSelectSnapshotFile(s.id)} className="p-4 bg-white rounded-2xl border border-slate-200 hover:border-[#EC008C] cursor-pointer flex justify-between items-center transition-all shadow-xs">
                      <div className="text-left">
                        <div className="text-xs font-bold text-slate-900">{s.fileName}</div>
                        <div className="text-[11px] text-slate-500">{s.monthYear} · {s.date}</div>
                      </div>
                      <span className="text-xs font-mono font-bold text-[#EC008C] px-3 py-1 bg-pink-50 rounded-xl">Palettes: {s.paletteMonoPercentage}% | Cartons: {s.cartonMonoPercentage}%</span>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        ) : (
          <>
            {/* Quick File Selector Bar */}
            {historySnapshots.length > 0 && (
              <div className="bg-white rounded-2xl border border-slate-200 px-6 py-3.5 shadow-xs flex flex-col sm:flex-row items-center justify-between gap-4">
                <div className="flex items-center gap-3">
                  <div className="w-9 h-9 rounded-xl bg-pink-50 text-[#EC008C] flex items-center justify-center shrink-0">
                    <FileSpreadsheet className="w-4 h-4" />
                  </div>
                  <div className="flex items-center gap-2.5">
                    <span className="text-xs font-bold text-slate-500">Fichier actif :</span>
                    <select 
                      value={fileName || ''}
                      onChange={(e) => {
                        const selectedName = e.target.value;
                        const snap = historySnapshots.find(s => s.fileName === selectedName);
                        if (snap) {
                          handleSelectSnapshotFile(snap.id);
                        }
                      }}
                      className="bg-slate-50 border border-slate-200 text-[#2D3136] text-xs font-bold rounded-xl px-3.5 py-2 outline-none focus:border-[#EC008C] transition-all"
                    >
                      {historySnapshots.map(s => (
                        <option key={s.id} value={s.fileName}>
                          {s.fileName} ({s.monthYear} · {s.date})
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                <div className="flex items-center gap-3">
                  <button 
                    onClick={handleSaveCurrentSnapshot}
                    className="flex items-center gap-2 px-4 py-2.5 bg-[#8237FA] hover:bg-[#6c2ee2] text-white font-bold text-xs rounded-xl shadow-xs"
                  >
                    <Save className="w-4 h-4" />
                    <span>Enregistrer snapshot</span>
                  </button>

                  <button 
                    onClick={handleDownloadConsolidated}
                    className="flex items-center gap-2 px-4 py-2.5 bg-[#EC008C] hover:bg-[#FF1973] text-white font-bold text-xs rounded-xl shadow-xs"
                  >
                    <Download className="w-4 h-4" />
                    <span>Excel</span>
                  </button>
                </div>
              </div>
            )}

            {saveSuccessMsg && (
              <div className="bg-emerald-50 border border-emerald-200 text-emerald-800 px-6 py-4 rounded-xl text-xs font-bold flex items-center gap-3">
                <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0" />
                <span>{saveSuccessMsg}</span>
              </div>
            )}

            {/* TAB 1: VUE D'ENSEMBLE - 2 COLONNES SYMÉTRIQUES SUR 3 LIGNES */}
            {activeTab === 'overview' && (
              <div className="space-y-8 animate-fadeIn">
                
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                  
                  {/* ========================================================= */}
                  {/* COLONNE GAUCHE : PALETTES — Écoulement du stock           */}
                  {/* ========================================================= */}
                  <div className="space-y-8">
                    <div className="border-b-2 border-[#EC008C] pb-3 flex items-center justify-between">
                      <h3 className="text-lg font-black text-[#2D3136] font-vp-condensed flex items-center gap-2.5">
                        <PaletteCustomIcon className="w-5 h-5 text-[#EC008C]" />
                        <span>PALETTES — Écoulement du stock</span>
                        <span className="text-[10px] font-mono font-bold px-2.5 py-0.5 rounded bg-slate-200 text-slate-700">PTS GROUP</span>
                      </h3>
                      <span className="text-xs font-mono font-bold px-3 py-1 rounded-full bg-pink-50 text-[#EC008C]">
                        {analysisData.validPalettesCount.toLocaleString('fr-FR')} valides
                      </span>
                    </div>

                    {/* LIGNE 1 (Gauche) — Palettes à écoulement unique */}
                    <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs space-y-6">
                      <div className="flex items-center justify-between">
                        <div>
                          <div className="flex items-center">
                            <span className="text-sm font-extrabold text-[#2D3136]">Palettes à écoulement unique</span>
                            <span className="text-[10px] font-mono font-bold px-2 py-0.5 rounded bg-slate-100 text-slate-600 ml-2">% PTS GROUP MONO</span>
                            <HelpTooltip text="Pourcentage de palettes conformes dont tous les articles suivent un seul et même flux d'écoulement de stock (PTS Group)." />
                          </div>
                          <div className="text-4xl sm:text-5xl font-black text-[#2D3136] font-vp-condensed mt-2 flex items-center gap-3">
                            <span>{analysisData.paletteMonoPercentage}%</span>
                            {getTrendBadge('paletteMonoPercentage', analysisData.paletteMonoPercentage)}
                          </div>
                          <p className="text-sm text-[#6B7280] mt-1 font-medium">
                            {analysisData.paletteMonoCount.toLocaleString('fr-FR')} conformes / {analysisData.validPalettesCount.toLocaleString('fr-FR')} valides
                          </p>
                        </div>
                        <span className={`px-3.5 py-1.5 rounded-full text-xs font-bold border ${getBadgeColor(analysisData.paletteMonoPercentage)}`}>
                          {analysisData.paletteMonoPercentage >= reliabilityTarget ? 'Objectif Atteint ✓' : 'Vigilance'}
                        </span>
                      </div>

                      {/* Évolution Chart */}
                      <div className="pt-4 border-t border-slate-100 space-y-2">
                        <div className="text-xs font-bold text-[#6B7280]">Évolution historique (% PTS GROUP MONO)</div>
                        <EvolutionLineChart 
                          color="pink"
                          data={chronologicalSnapshots.map(s => ({
                            label: s.fileName.substring(0, 8),
                            value: s.paletteMonoPercentage,
                            fileName: s.fileName,
                            date: s.date,
                            volumeText: `${s.validPalettesCount.toLocaleString('fr-FR')} valides`
                          }))} 
                          targetValue={reliabilityTarget}
                        />
                      </div>
                    </div>

                    {/* LIGNE 2 (Gauche) — Fiabilité Palettes par orientation de stock */}
                    <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                      <div className="flex items-center">
                        <span className="text-sm font-extrabold text-[#2D3136]">Fiabilité Palettes par orientation de stock</span>
                        <span className="text-[10px] font-mono font-bold px-2 py-0.5 rounded bg-slate-100 text-slate-600 ml-2">Par PTS Type</span>
                        <HelpTooltip text="Taux de palettes à écoulement unique (PTS Group) réparti par orientation de stock (PTS Type : SUPPLIER, REINJECTION, OFFLINE, ONLINE)." />
                      </div>
                      
                      <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                        {analysisData.paletteTypes.map((t) => (
                          <div key={t.code} className="bg-slate-50 rounded-xl p-3.5 border border-slate-200 text-center space-y-2">
                            <div className="text-[11px] font-bold text-[#6B7280] truncate">{t.name}</div>
                            <div className="text-2xl sm:text-3xl font-black text-[#EC008C] font-vp-condensed">{t.percentage}%</div>
                            <div className="w-full bg-slate-200 rounded-full h-2 overflow-hidden">
                              <div 
                                className={`h-full rounded-full transition-all ${getChannelBarColor(t.percentage)}`} 
                                style={{ width: `${Math.min(100, Math.max(0, t.percentage))}%` }}
                              />
                            </div>
                            <div className="text-[10px] text-[#6B7280] font-mono">{t.monoCount.toLocaleString('fr-FR')} / {t.total.toLocaleString('fr-FR')} mono</div>
                          </div>
                        ))}
                      </div>
                    </div>

                    {/* LIGNE 3 (Gauche) — Palettes avec au moins une pièce sans PTS_id */}
                    <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                      <div className="flex items-center justify-between">
                        <div>
                          <div className="flex items-center">
                            <span className="text-sm font-extrabold text-amber-800">Palettes avec au moins une pièce sans PTS_id</span>
                            <span className="text-[10px] font-mono font-bold px-2 py-0.5 rounded bg-amber-50 text-amber-700 ml-2">% PALETTE SANS PTS</span>
                            <HelpTooltip text="Part des palettes exclues du calcul de fiabilité car au moins une pièce (ligne) de la palette n'a pas de wms_pts_id renseigné dans le WMS." />
                          </div>
                          <div className="text-4xl sm:text-5xl font-black text-[#2D3136] font-vp-condensed mt-2 flex items-center gap-3">
                            <span>{analysisData.paletteWithoutPtsPercentage}%</span>
                            {getTrendBadge('paletteWithoutPtsPercentage', analysisData.paletteWithoutPtsPercentage)}
                          </div>
                          <p className="text-sm text-[#6B7280] mt-1 font-medium">
                            {analysisData.paletteWithoutPtsCount !== undefined && analysisData.totalPalettes !== undefined && analysisData.totalPalettes > 0
                              ? `${analysisData.paletteWithoutPtsCount.toLocaleString('fr-FR')} palettes exclues sur ${analysisData.totalPalettes.toLocaleString('fr-FR')} total`
                              : "Réimporter le fichier pour voir le volume réel"
                            }
                          </p>
                        </div>
                        <span className="px-3.5 py-1.5 rounded-full text-xs font-bold bg-amber-100 text-amber-800">
                          Exclusion WMS
                        </span>
                      </div>
                      <div className="pt-3 border-t border-slate-100 space-y-2">
                        <div className="text-xs font-bold text-[#6B7280]">Évolution historique (% PALETTE SANS PTS)</div>
                        <EvolutionLineChart 
                          color="pink"
                          data={chronologicalSnapshots.map(s => ({
                            label: s.fileName.substring(0, 8),
                            value: s.paletteWithoutPtsPercentage,
                            fileName: s.fileName,
                            date: s.date,
                            volumeText: s.paletteWithoutPtsCount !== undefined && s.totalPalettes !== undefined && s.totalPalettes > 0
                              ? `${s.paletteWithoutPtsCount.toLocaleString('fr-FR')} exclues / ${s.totalPalettes.toLocaleString('fr-FR')} total`
                              : "Réimporter le fichier"
                          }))} 
                        />
                      </div>
                    </div>

                  </div>

                  {/* ========================================================= */}
                  {/* COLONNE DROITE : CARTONS — Écoulement du stock            */}
                  {/* ========================================================= */}
                  <div className="space-y-8">
                    <div className="border-b-2 border-[#7C3AED] pb-3 flex items-center justify-between">
                      <h3 className="text-lg font-black text-[#2D3136] font-vp-condensed flex items-center gap-2.5">
                        <Box className="w-5 h-5 text-[#7C3AED]" />
                        <span>CARTONS — Écoulement du stock</span>
                        <span className="text-[10px] font-mono font-bold px-2.5 py-0.5 rounded bg-slate-200 text-slate-700">PTS ID</span>
                      </h3>
                      <span className="text-xs font-mono font-bold px-3 py-1 rounded-full bg-purple-50 text-[#7C3AED]">
                        {analysisData.validCartonsCount.toLocaleString('fr-FR')} valides
                      </span>
                    </div>

                    {/* LIGNE 1 (Droite) — Cartons à écoulement unique */}
                    <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs space-y-6">
                      <div className="flex items-center justify-between">
                        <div>
                          <div className="flex items-center">
                            <span className="text-sm font-extrabold text-[#2D3136]">Cartons à écoulement unique</span>
                            <span className="text-[10px] font-mono font-bold px-2 py-0.5 rounded bg-slate-100 text-slate-600 ml-2">% PTS ID MONO</span>
                            <HelpTooltip text="Pourcentage de cartons conformes dont tous les articles partagent un seul et même identifiant d'écoulement de stock (PTS ID)." />
                          </div>
                          <div className="text-4xl sm:text-5xl font-black text-[#2D3136] font-vp-condensed mt-2 flex items-center gap-3">
                            <span>{analysisData.cartonMonoPercentage}%</span>
                            {getTrendBadge('cartonMonoPercentage', analysisData.cartonMonoPercentage)}
                          </div>
                          <p className="text-sm text-[#6B7280] mt-1 font-medium">
                            {analysisData.cartonMonoCount.toLocaleString('fr-FR')} conformes / {analysisData.validCartonsCount.toLocaleString('fr-FR')} valides
                          </p>
                        </div>
                        <span className={`px-3.5 py-1.5 rounded-full text-xs font-bold border ${getBadgeColor(analysisData.cartonMonoPercentage)}`}>
                          {analysisData.cartonMonoPercentage >= reliabilityTarget ? 'Objectif Atteint ✓' : 'Vigilance'}
                        </span>
                      </div>

                      {/* Évolution Chart */}
                      <div className="pt-4 border-t border-slate-100 space-y-2">
                        <div className="text-xs font-bold text-[#6B7280]">Évolution historique (% PTS ID MONO)</div>
                        <EvolutionLineChart 
                          color="violet"
                          data={chronologicalSnapshots.map(s => ({
                            label: s.fileName.substring(0, 8),
                            value: s.cartonMonoPercentage,
                            fileName: s.fileName,
                            date: s.date,
                            volumeText: `${s.validCartonsCount.toLocaleString('fr-FR')} valides`
                          }))} 
                          targetValue={reliabilityTarget}
                        />
                      </div>
                    </div>

                    {/* LIGNE 2 (Droite) — Fiabilité Cartons par orientation de stock */}
                    <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                      <div className="flex items-center">
                        <span className="text-sm font-extrabold text-[#2D3136]">Fiabilité Cartons par orientation de stock</span>
                        <span className="text-[10px] font-mono font-bold px-2 py-0.5 rounded bg-slate-100 text-slate-600 ml-2">Par PTS Type</span>
                        <HelpTooltip text="Taux de cartons à écoulement unique (PTS ID) réparti par orientation de stock (PTS Type : SUPPLIER, REINJECTION, OFFLINE, ONLINE)." />
                      </div>
                      
                      <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                        {analysisData.cartonTypes.map((t) => (
                          <div key={t.code} className="bg-slate-50 rounded-xl p-3.5 border border-slate-200 text-center space-y-2">
                            <div className="text-[11px] font-bold text-[#6B7280] truncate">{t.name}</div>
                            <div className="text-2xl sm:text-3xl font-black text-[#7C3AED] font-vp-condensed">{t.percentage}%</div>
                            <div className="w-full bg-slate-200 rounded-full h-2 overflow-hidden">
                              <div 
                                className={`h-full rounded-full transition-all ${getChannelBarColor(t.percentage)}`} 
                                style={{ width: `${Math.min(100, Math.max(0, t.percentage))}%` }}
                              />
                            </div>
                            <div className="text-[10px] text-[#6B7280] font-mono">{t.monoCount.toLocaleString('fr-FR')} / {t.total.toLocaleString('fr-FR')} mono</div>
                          </div>
                        ))}
                      </div>
                    </div>

                    {/* LIGNE 3 (Droite) — Cartons avec au moins une pièce sans PTS_id */}
                    <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                      <div className="flex items-center justify-between">
                        <div>
                          <div className="flex items-center">
                            <span className="text-sm font-extrabold text-amber-800">Cartons avec au moins une pièce sans PTS_id</span>
                            <span className="text-[10px] font-mono font-bold px-2 py-0.5 rounded bg-amber-50 text-amber-700 ml-2">% CARTON SANS PTS</span>
                            <HelpTooltip text="Part des cartons exclus du calcul de fiabilité car au moins une pièce (ligne) du carton n'a pas de wms_pts_id renseigné dans le WMS." />
                          </div>
                          <div className="text-4xl sm:text-5xl font-black text-[#2D3136] font-vp-condensed mt-2 flex items-center gap-3">
                            <span>{analysisData.cartonWithoutPtsPercentage}%</span>
                            {getTrendBadge('cartonWithoutPtsPercentage', analysisData.cartonWithoutPtsPercentage)}
                          </div>
                          <p className="text-sm text-[#6B7280] mt-1 font-medium">
                            {analysisData.cartonWithoutPtsCount !== undefined && analysisData.totalBoxes !== undefined && analysisData.totalBoxes > 0
                              ? `${analysisData.cartonWithoutPtsCount.toLocaleString('fr-FR')} cartons exclus sur ${analysisData.totalBoxes.toLocaleString('fr-FR')} total`
                              : "Réimporter le fichier pour voir le volume réel"
                            }
                          </p>
                        </div>
                        <span className="px-3.5 py-1.5 rounded-full text-xs font-bold bg-amber-100 text-amber-800">
                          Exclusion WMS
                        </span>
                      </div>
                      <div className="pt-3 border-t border-slate-100 space-y-2">
                        <div className="text-xs font-bold text-[#6B7280]">Évolution historique (% CARTON SANS PTS)</div>
                        <EvolutionLineChart 
                          color="violet"
                          data={chronologicalSnapshots.map(s => ({
                            label: s.fileName.substring(0, 8),
                            value: s.cartonWithoutPtsPercentage,
                            fileName: s.fileName,
                            date: s.date,
                            volumeText: s.cartonWithoutPtsCount !== undefined && s.totalBoxes !== undefined && s.totalBoxes > 0
                              ? `${s.cartonWithoutPtsCount.toLocaleString('fr-FR')} exclus / ${s.totalBoxes.toLocaleString('fr-FR')} total`
                              : "Réimporter le fichier"
                          }))} 
                        />
                      </div>
                    </div>

                  </div>

                </div>

              </div>
            )}

            {/* TAB 2: DÉTAIL (PALETTES & CARTONS MULTI PTS AVEC SÉLECTEUR SEGMENTÉ) */}
            {activeTab === 'detail' && (
              <div className="space-y-6 animate-fadeIn">
                
                {/* Segmented Selector for Detail Subviews */}
                <div className="bg-white rounded-2xl border border-slate-200 p-3 shadow-sm flex flex-col sm:flex-row items-center gap-3">
                  <button 
                    onClick={() => { setDetailSubView('palettes'); setDetailCurrentPage(1); }}
                    className={`flex-1 w-full py-3.5 px-6 rounded-xl font-vp-condensed text-base font-bold transition-all flex items-center justify-center gap-3 ${
                      detailSubView === 'palettes' 
                        ? 'bg-[#EC008C] text-white shadow-md' 
                        : 'bg-slate-50 text-[#2D3136] hover:bg-slate-100'
                    }`}
                  >
                    <Package className="w-5 h-5" />
                    <span>Détail Palettes</span>
                    <span className={`px-2.5 py-0.5 rounded-full text-xs font-mono font-bold ${
                      detailSubView === 'palettes' ? 'bg-white text-[#EC008C]' : 'bg-pink-100 text-[#EC008C]'
                    }`}>
                      {analysisData.allPalettes.length}
                    </span>
                  </button>

                  <button 
                    onClick={() => { setDetailSubView('boxes'); setBoxCurrentPage(1); }}
                    className={`flex-1 w-full py-3.5 px-6 rounded-xl font-vp-condensed text-base font-bold transition-all flex items-center justify-center gap-3 ${
                      detailSubView === 'boxes' 
                        ? 'bg-[#EC008C] text-white shadow-md' 
                        : 'bg-slate-50 text-[#2D3136] hover:bg-slate-100'
                    }`}
                  >
                    <Box className="w-5 h-5" />
                    <span>Cartons MULTI PTS (Anomalies)</span>
                    <span className={`px-2.5 py-0.5 rounded-full text-xs font-mono font-bold ${
                      detailSubView === 'boxes' ? 'bg-white text-[#EC008C]' : 'bg-[#FFE1EB] text-[#EC008C]'
                    }`}>
                      {(analysisData.multiPtsBoxes || []).length}
                    </span>
                  </button>
                </div>

                {detailSubView === 'palettes' ? (
                  /* PALETTES VIEW */
                  <div className="space-y-6">
                    <div className="bg-white rounded-2xl border border-slate-200 p-8 shadow-sm flex flex-col md:flex-row items-center justify-between gap-6">
                      <div>
                        <h3 className="text-xl font-black text-[#2D3136]">Détail des Palettes (Fichier actif)</h3>
                        <p className="text-xs text-[#6B7280] mt-0.5">
                          Affichage de {paginatedPalettes.length} palettes affichées sur {filteredPalettes.length} filtrées (Total : {analysisData.allPalettes.length}).
                        </p>
                      </div>

                      <div className="flex items-center gap-3">
                        <button 
                          onClick={() => {
                            setDetailSearchPalette('');
                            setDetailSearchLocation('');
                            setDetailFilterOrientation('ALL');
                            setDetailFilterStatus('ALL');
                            setDetailSearchGroups('');
                            setDetailSearchDate('');
                          }}
                          className="px-4 py-2.5 text-xs font-bold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-xl"
                        >
                          Réinitialiser les filtres
                        </button>

                        <button 
                          onClick={handleCopyFilteredList}
                          className="flex items-center gap-2 px-5 py-2.5 text-xs font-bold text-purple-900 bg-purple-50 hover:bg-purple-100 border border-purple-200 rounded-xl shadow-xs transition-all"
                        >
                          <Copy className="w-4 h-4 text-[#8237FA]" />
                          <span>Copier la liste filtrée ({filteredPalettes.length})</span>
                        </button>

                        <button 
                          onClick={handleExportFilteredDetail}
                          className="flex items-center gap-2 px-5 py-2.5 text-xs font-bold text-white bg-[#EC008C] hover:bg-[#FF1973] rounded-xl shadow-xs"
                        >
                          <Download className="w-4 h-4" />
                          <span>Exporter la vue filtrée (.xlsx)</span>
                        </button>
                      </div>
                    </div>

                    <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden space-y-4">
                      <div className="overflow-x-auto">
                        <table className="w-full text-left text-xs">
                          <thead className="bg-[#2D3136] text-white uppercase tracking-wider font-semibold">
                            <tr>
                              <th className="px-4 py-4 w-12 text-center">
                                <input 
                                  type="checkbox" 
                                  checked={sortedPalettes.length > 0 && selectedPaletteIds.size === sortedPalettes.length} 
                                  onChange={handleSelectAllFilteredPalettes} 
                                  title="Tout sélectionner / désélectionner"
                                  className="rounded border-slate-600 text-[#EC008C] focus:ring-[#EC008C] w-4 h-4 cursor-pointer"
                                />
                              </th>
                              <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleSort('paletteId')}>
                                <div className="flex items-center gap-1.5">
                                  <span>1. Palette</span>
                                  {detailSortColumn === 'paletteId' && (detailSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                </div>
                              </th>
                              <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleSort('locations')}>
                                <div className="flex items-center gap-1.5">
                                  <span>2. Emplacement</span>
                                  {detailSortColumn === 'locations' && (detailSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                </div>
                              </th>
                              <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleSort('ptsTypesList')}>
                                <div className="flex items-center gap-1.5">
                                  <span>3. Orientation (PTS Type)</span>
                                  {detailSortColumn === 'ptsTypesList' && (detailSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                </div>
                              </th>
                              <th className="px-6 py-4 cursor-pointer hover:bg-slate-800 text-center" onClick={() => handleSort('status')}>
                                <div className="flex items-center justify-center gap-1.5">
                                  <span>4. Statut</span>
                                  {detailSortColumn === 'status' && (detailSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                </div>
                              </th>
                              <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleSort('groups')}>
                                <div className="flex items-center gap-1.5">
                                  <span>5. Groupes PTS</span>
                                  {detailSortColumn === 'groups' && (detailSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                </div>
                              </th>
                              <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleSort('creationDate')}>
                                <div className="flex items-center gap-1.5">
                                  <span>6. Date de Création</span>
                                  {detailSortColumn === 'creationDate' && (detailSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                </div>
                              </th>
                            </tr>
                            <tr className="bg-slate-800 text-slate-200 border-t border-slate-700">
                              <th className="px-4 py-2 text-center text-slate-400 font-sans text-[10px]">
                                {selectedPaletteIds.size > 0 ? `${selectedPaletteIds.size}` : '-'}
                              </th>
                              <th className="px-4 py-2">
                                <input 
                                  type="text" 
                                  placeholder="Filtrer palette..." 
                                  value={detailSearchPalette} 
                                  onChange={(e) => { setDetailSearchPalette(e.target.value); setDetailCurrentPage(1); }}
                                  className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                />
                              </th>
                              <th className="px-4 py-2">
                                <input 
                                  type="text" 
                                  placeholder="Filtrer emplacement..." 
                                  value={detailSearchLocation} 
                                  onChange={(e) => { setDetailSearchLocation(e.target.value); setDetailCurrentPage(1); }}
                                  className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                />
                              </th>
                              <th className="px-4 py-2">
                                <select 
                                  value={detailFilterOrientation} 
                                  onChange={(e) => { setDetailFilterOrientation(e.target.value); setDetailCurrentPage(1); }}
                                  className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                >
                                  <option value="ALL">Toutes les orientations</option>
                                  <option value="SUPPLIER">SUPPLIER (1)</option>
                                  <option value="REINJECTION">REINJECTION (3)</option>
                                  <option value="OFFLINE">OFFLINE (4)</option>
                                  <option value="ONLINE">ONLINE (5)</option>
                                </select>
                              </th>
                              <th className="px-4 py-2">
                                <select 
                                  value={detailFilterStatus} 
                                  onChange={(e) => { setDetailFilterStatus(e.target.value); setDetailCurrentPage(1); }}
                                  className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal text-center"
                                >
                                  <option value="ALL">Tous statuts</option>
                                  <option value="MONO">MONO</option>
                                  <option value="MULTI">MULTI</option>
                                  <option value="EXCLUE (Sans PTS)">EXCLUE</option>
                                </select>
                              </th>
                              <th className="px-4 py-2">
                                <input 
                                  type="text" 
                                  placeholder="Filtrer groupe..." 
                                  value={detailSearchGroups} 
                                  onChange={(e) => { setDetailSearchGroups(e.target.value); setDetailCurrentPage(1); }}
                                  className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                />
                              </th>
                              <th className="px-4 py-2">
                                <input 
                                  type="text" 
                                  placeholder="AAAA-MM-JJ..." 
                                  value={detailSearchDate} 
                                  onChange={(e) => { setDetailSearchDate(e.target.value); setDetailCurrentPage(1); }}
                                  className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                />
                              </th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100 font-mono text-sm">
                            {paginatedPalettes.length === 0 ? (
                              <tr>
                                <td colSpan={7} className="px-6 py-12 text-center text-slate-400 font-sans italic">
                                  Aucune palette ne correspond aux filtres sélectionnés.
                                </td>
                              </tr>
                            ) : (
                              paginatedPalettes.map((p, idx) => (
                                <tr key={idx} className={`hover:bg-pink-50/40 transition-colors ${selectedPaletteIds.has(p.paletteId) ? 'bg-pink-50/60' : ''}`}>
                                  <td className="px-4 py-4 text-center">
                                    <input 
                                      type="checkbox" 
                                      checked={selectedPaletteIds.has(p.paletteId)} 
                                      onChange={() => handleTogglePaletteSelection(p.paletteId)}
                                      className="rounded border-slate-300 text-[#EC008C] focus:ring-[#EC008C] w-4 h-4 cursor-pointer"
                                    />
                                  </td>
                                  <td className="px-6 py-4 font-bold text-slate-900 flex items-center justify-between gap-2">
                                    <span>{p.paletteId}</span>
                                    <button 
                                      onClick={() => handleCopyPalette(p.paletteId)}
                                      title="Copier la palette"
                                      className="p-1.5 text-slate-400 hover:text-[#EC008C] hover:bg-pink-50 rounded-lg transition-all"
                                    >
                                      {copiedPaletteId === p.paletteId ? <Check className="w-4 h-4 text-emerald-600" /> : <Copy className="w-4 h-4" />}
                                    </button>
                                  </td>
                                  <td className="px-6 py-4 font-sans text-slate-600">{p.locations}</td>
                                  <td className="px-6 py-4 font-sans font-bold text-purple-700">{p.ptsTypesList}</td>
                                  <td className="px-6 py-4 text-center">
                                    <span className={`px-3 py-1 rounded-full text-xs font-extrabold ${
                                      p.status === 'MONO' ? 'bg-emerald-100 text-emerald-800' :
                                      p.status === 'MULTI' ? 'bg-pink-100 text-[#EC008C]' :
                                      'bg-amber-100 text-amber-800'
                                    }`}>
                                      {p.status}
                                    </span>
                                  </td>
                                  <td className="px-6 py-4 text-slate-600 text-xs cursor-help" title={p.groupsTooltip || p.groups}>
                                    {p.groups}
                                  </td>
                                  <td className="px-6 py-4 text-slate-900 font-bold">{p.creationDate}</td>
                                </tr>
                              ))
                            )}
                          </tbody>
                        </table>
                      </div>

                      {totalPages > 1 && (
                        <div className="px-6 py-4 bg-slate-50 border-t border-slate-200 flex items-center justify-between">
                          <span className="text-xs text-slate-600 font-medium">
                            Page {detailCurrentPage} sur {totalPages} ({filteredPalettes.length} palettes affichées)
                          </span>
                          <div className="flex items-center gap-2">
                            <button 
                              onClick={() => setDetailCurrentPage(prev => Math.max(prev - 1, 1))}
                              disabled={detailCurrentPage === 1}
                              className="px-4 py-2 text-xs font-bold bg-white border border-slate-300 rounded-xl disabled:opacity-40"
                            >
                              Précédent
                            </button>
                            <button 
                              onClick={() => setDetailCurrentPage(prev => Math.min(prev + 1, totalPages))}
                              disabled={detailCurrentPage === totalPages}
                              className="px-4 py-2 text-xs font-bold bg-white border border-slate-300 rounded-xl disabled:opacity-40"
                            >
                              Suivant
                            </button>
                          </div>
                        </div>
                      )}
                    </div>

                    {selectedPaletteIds.size > 0 && (
                      <div className="fixed bottom-6 left-1/2 -translate-x-1/2 z-40 bg-[#2D3136] text-white px-6 py-3.5 rounded-2xl shadow-2xl flex items-center gap-4 border border-slate-700 animate-slideUp">
                        <span className="text-xs font-bold bg-[#EC008C] px-3 py-1 rounded-full text-white">
                          {selectedPaletteIds.size} palette{selectedPaletteIds.size > 1 ? 's' : ''} sélectionnée{selectedPaletteIds.size > 1 ? 's' : ''}
                        </span>
                        <div className="h-4 w-px bg-slate-600" />
                        <button 
                          onClick={() => handleExportCartonDetail('xlsx')}
                          className="flex items-center gap-2 px-4 py-2 bg-[#EC008C] hover:bg-[#FF1973] text-white font-bold text-xs rounded-xl shadow-xs transition-all"
                        >
                          <Download className="w-4 h-4" />
                          <span>Extraire le détail cartons (.xlsx)</span>
                        </button>
                        <button 
                          onClick={() => handleExportCartonDetail('csv')}
                          className="flex items-center gap-2 px-4 py-2 bg-purple-700 hover:bg-purple-600 text-white font-bold text-xs rounded-xl shadow-xs transition-all"
                        >
                          <FileText className="w-4 h-4" />
                          <span>.csv</span>
                        </button>
                        <button 
                          onClick={() => setSelectedPaletteIds(new Set())}
                          className="text-xs text-slate-400 hover:text-white underline ml-2"
                        >
                          Désélectionner tout
                        </button>
                      </div>
                    )}
                  </div>
                ) : (
                  /* CARTONS MULTI PTS VIEW */
                  <div className="space-y-6">
                    {!hasMultiBoxesData ? (
                      <div className="bg-amber-50 border border-amber-200 text-amber-800 p-6 rounded-2xl text-xs font-bold flex items-center gap-3">
                        <AlertTriangle className="w-5 h-5 text-amber-600 shrink-0" />
                        <span>Les détails des cartons MULTI PTS ne sont pas enregistrés pour cet ancien import. Réimporter le fichier pour les consulter.</span>
                      </div>
                    ) : (
                      <>
                        <div className="bg-white rounded-2xl border border-slate-200 p-8 shadow-sm flex flex-col md:flex-row items-center justify-between gap-6">
                          <div>
                            <h3 className="text-xl font-black text-[#2D3136]">Cartons MULTI PTS (Anomalies d'écoulement)</h3>
                            <p className="text-xs text-[#6B7280] mt-0.5">
                              Affichage de {paginatedBoxes.length} cartons affichés sur {filteredBoxes.length} filtrés (Total MULTI PTS : {multiBoxes.length}).
                            </p>
                          </div>

                          <div className="flex items-center gap-3">
                            <button 
                              onClick={() => {
                                setBoxSearchId('');
                                setBoxSearchPalette('');
                                setBoxSearchLocation('');
                                setBoxFilterOrientation('ALL');
                                setBoxSearchIds('');
                                setBoxSearchDate('');
                                setBoxCurrentPage(1);
                              }}
                              className="px-4 py-2.5 text-xs font-bold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-xl"
                            >
                              Réinitialiser les filtres
                            </button>

                            <button 
                              onClick={handleCopyFilteredBoxesList}
                              className="flex items-center gap-2 px-5 py-2.5 text-xs font-bold text-purple-900 bg-purple-50 hover:bg-purple-100 border border-purple-200 rounded-xl shadow-xs transition-all"
                            >
                              <Copy className="w-4 h-4 text-[#8237FA]" />
                              <span>Copier la liste filtrée ({filteredBoxes.length})</span>
                            </button>

                            <button 
                              onClick={handleExportFilteredBoxes}
                              className="flex items-center gap-2 px-5 py-2.5 text-xs font-bold text-white bg-[#EC008C] hover:bg-[#FF1973] rounded-xl shadow-xs"
                            >
                              <Download className="w-4 h-4" />
                              <span>Exporter la vue filtrée (.xlsx)</span>
                            </button>
                          </div>
                        </div>

                        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden space-y-4">
                          <div className="overflow-x-auto">
                            <table className="w-full text-left text-xs">
                              <thead className="bg-[#2D3136] text-white uppercase tracking-wider font-semibold">
                                <tr>
                                  <th className="px-4 py-4 w-12 text-center">
                                    <input 
                                      type="checkbox" 
                                      checked={sortedBoxes.length > 0 && selectedBoxIds.size === sortedBoxes.length} 
                                      onChange={handleSelectAllFilteredBoxes} 
                                      title="Tout sélectionner / désélectionner"
                                      className="rounded border-slate-600 text-[#7C3AED] focus:ring-[#7C3AED] w-4 h-4 cursor-pointer"
                                    />
                                  </th>
                                  <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleBoxSort('boxId')}>
                                    <div className="flex items-center gap-1.5">
                                      <span>1. Carton</span>
                                      {boxSortColumn === 'boxId' && (boxSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                    </div>
                                  </th>
                                  <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleBoxSort('palettes')}>
                                    <div className="flex items-center gap-1.5">
                                      <span>2. Palette associée</span>
                                      {boxSortColumn === 'palettes' && (boxSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                    </div>
                                  </th>
                                  <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleBoxSort('locations')}>
                                    <div className="flex items-center gap-1.5">
                                      <span>3. Emplacement</span>
                                      {boxSortColumn === 'locations' && (boxSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                    </div>
                                  </th>
                                  <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleBoxSort('ptsTypesList')}>
                                    <div className="flex items-center gap-1.5">
                                      <span>4. Orientation (PTS Type)</span>
                                      {boxSortColumn === 'ptsTypesList' && (boxSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                    </div>
                                  </th>
                                  <th className="px-6 py-4 cursor-pointer hover:bg-slate-800 text-center" onClick={() => handleBoxSort('ptsIdCount')}>
                                    <div className="flex items-center justify-center gap-1.5">
                                      <span>5. Nb PTS ID</span>
                                      {boxSortColumn === 'ptsIdCount' && (boxSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                    </div>
                                  </th>
                                  <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleBoxSort('ptsIdsList')}>
                                    <div className="flex items-center gap-1.5">
                                      <span>6. PTS IDs présents</span>
                                      {boxSortColumn === 'ptsIdsList' && (boxSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                    </div>
                                  </th>
                                  <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handleBoxSort('creationDate')}>
                                    <div className="flex items-center gap-1.5">
                                      <span>7. Date de Création</span>
                                      {boxSortColumn === 'creationDate' && (boxSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                                    </div>
                                  </th>
                                </tr>
                                <tr className="bg-slate-800 text-slate-200 border-t border-slate-700">
                                  <th className="px-4 py-2 text-center text-slate-400 font-sans text-[10px]">
                                    {selectedBoxIds.size > 0 ? `${selectedBoxIds.size}` : '-'}
                                  </th>
                                  <th className="px-4 py-2">
                                    <input 
                                      type="text" 
                                      placeholder="Filtrer carton..." 
                                      value={boxSearchId} 
                                      onChange={(e) => { setBoxSearchId(e.target.value); setBoxCurrentPage(1); }}
                                      className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                    />
                                  </th>
                                  <th className="px-4 py-2">
                                    <input 
                                      type="text" 
                                      placeholder="Filtrer palette..." 
                                      value={boxSearchPalette} 
                                      onChange={(e) => { setBoxSearchPalette(e.target.value); setBoxCurrentPage(1); }}
                                      className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                    />
                                  </th>
                                  <th className="px-4 py-2">
                                    <input 
                                      type="text" 
                                      placeholder="Filtrer emplacement..." 
                                      value={boxSearchLocation} 
                                      onChange={(e) => { setBoxSearchLocation(e.target.value); setBoxCurrentPage(1); }}
                                      className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                    />
                                  </th>
                                  <th className="px-4 py-2">
                                    <select 
                                      value={boxFilterOrientation} 
                                      onChange={(e) => { setBoxFilterOrientation(e.target.value); setBoxCurrentPage(1); }}
                                      className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                    >
                                      <option value="ALL">Toutes orientations</option>
                                      <option value="SUPPLIER">SUPPLIER (1)</option>
                                      <option value="REINJECTION">REINJECTION (3)</option>
                                      <option value="OFFLINE">OFFLINE (4)</option>
                                      <option value="ONLINE">ONLINE (5)</option>
                                    </select>
                                  </th>
                                  <th className="px-4 py-2 text-center">-</th>
                                  <th className="px-4 py-2">
                                    <input 
                                      type="text" 
                                      placeholder="Filtrer PTS IDs..." 
                                      value={boxSearchIds} 
                                      onChange={(e) => { setBoxSearchIds(e.target.value); setBoxCurrentPage(1); }}
                                      className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                    />
                                  </th>
                                  <th className="px-4 py-2">
                                    <input 
                                      type="text" 
                                      placeholder="AAAA-MM-JJ..." 
                                      value={boxSearchDate} 
                                      onChange={(e) => { setBoxSearchDate(e.target.value); setBoxCurrentPage(1); }}
                                      className="w-full px-2.5 py-1.5 text-xs bg-slate-900 border border-slate-600 rounded-lg text-white font-normal"
                                    />
                                  </th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-100 font-mono text-sm">
                                {paginatedBoxes.length === 0 ? (
                                  <tr>
                                    <td colSpan={8} className="px-6 py-12 text-center text-slate-400 font-sans italic">
                                      Aucun carton MULTI PTS ne correspond aux filtres sélectionnés.
                                    </td>
                                  </tr>
                                ) : (
                                  paginatedBoxes.map((b, idx) => (
                                    <tr key={idx} className={`hover:bg-purple-50/40 transition-colors ${selectedBoxIds.has(b.boxId) ? 'bg-purple-50/60' : ''}`}>
                                      <td className="px-4 py-4 text-center">
                                        <input 
                                          type="checkbox" 
                                          checked={selectedBoxIds.has(b.boxId)} 
                                          onChange={() => handleToggleBoxSelection(b.boxId)}
                                          className="rounded border-slate-300 text-[#7C3AED] focus:ring-[#7C3AED] w-4 h-4 cursor-pointer"
                                        />
                                      </td>
                                      <td className="px-6 py-4 font-bold text-slate-900 flex items-center justify-between gap-2">
                                        <span>{b.boxId}</span>
                                        <button 
                                          onClick={() => handleCopyBox(b.boxId)}
                                          title="Copier le carton"
                                          className="p-1.5 text-slate-400 hover:text-[#7C3AED] hover:bg-purple-50 rounded-lg transition-all"
                                        >
                                          {copiedBoxId === b.boxId ? <Check className="w-4 h-4 text-emerald-600" /> : <Copy className="w-4 h-4" />}
                                        </button>
                                      </td>
                                      <td className="px-6 py-4 font-sans text-slate-700">{b.palettes}</td>
                                      <td className="px-6 py-4 font-sans text-slate-600">{b.locations}</td>
                                      <td className="px-6 py-4 font-sans font-bold text-purple-700">{b.ptsTypesList}</td>
                                      <td className="px-6 py-4 text-center">
                                        <span className="px-3 py-1 rounded-full text-xs font-extrabold bg-purple-100 text-[#7C3AED]">
                                          {b.ptsIdCount}
                                        </span>
                                      </td>
                                      <td className="px-6 py-4 text-slate-800 font-mono text-xs cursor-help" title={b.ptsIdsTooltip || b.ptsIdsList}>
                                        {b.ptsIdsList}
                                      </td>
                                      <td className="px-6 py-4 text-slate-900 font-bold">{b.creationDate}</td>
                                    </tr>
                                  ))
                                )}
                              </tbody>
                            </table>
                          </div>

                          {totalBoxPages > 1 && (
                            <div className="px-6 py-4 bg-slate-50 border-t border-slate-200 flex items-center justify-between">
                              <span className="text-xs text-slate-600 font-medium">
                                Page {boxCurrentPage} sur {totalBoxPages} ({filteredBoxes.length} cartons affichés)
                              </span>
                              <div className="flex items-center gap-2">
                                <button 
                                  onClick={() => setBoxCurrentPage(prev => Math.max(prev - 1, 1))}
                                  disabled={boxCurrentPage === 1}
                                  className="px-4 py-2 text-xs font-bold bg-white border border-slate-300 rounded-xl disabled:opacity-40"
                                >
                                  Précédent
                                </button>
                                <button 
                                  onClick={() => setBoxCurrentPage(prev => Math.min(prev + 1, totalBoxPages))}
                                  disabled={boxCurrentPage === totalBoxPages}
                                  className="px-4 py-2 text-xs font-bold bg-white border border-slate-300 rounded-xl disabled:opacity-40"
                                >
                                  Suivant
                                </button>
                              </div>
                            </div>
                          )}
                        </div>

                        {selectedBoxIds.size > 0 && (
                          <div className="fixed bottom-6 left-1/2 -translate-x-1/2 z-40 bg-[#2D3136] text-white px-6 py-3.5 rounded-2xl shadow-2xl flex items-center gap-4 border border-slate-700 animate-slideUp">
                            <span className="text-xs font-bold bg-[#7C3AED] px-3 py-1 rounded-full text-white">
                              {selectedBoxIds.size} carton{selectedBoxIds.size > 1 ? 's' : ''} sélectionné{selectedBoxIds.size > 1 ? 's' : ''}
                            </span>
                            <div className="h-4 w-px bg-slate-600" />
                            <button 
                              onClick={() => handleExportCartonMultiDetail('xlsx')}
                              className="flex items-center gap-2 px-4 py-2 bg-[#7C3AED] hover:bg-[#6c2ee2] text-white font-bold text-xs rounded-xl shadow-xs transition-all"
                            >
                              <Download className="w-4 h-4" />
                              <span>Extraire le détail PTS ID (.xlsx)</span>
                            </button>
                            <button 
                              onClick={() => handleExportCartonMultiDetail('csv')}
                              className="flex items-center gap-2 px-4 py-2 bg-purple-700 hover:bg-purple-600 text-white font-bold text-xs rounded-xl shadow-xs transition-all"
                            >
                              <FileText className="w-4 h-4" />
                              <span>.csv</span>
                            </button>
                            <button 
                              onClick={() => setSelectedBoxIds(new Set())}
                              className="text-xs text-slate-400 hover:text-white underline ml-2"
                            >
                              Désélectionner tout
                            </button>
                          </div>
                        )}
                      </>
                    )}
                  </div>
                )}

              </div>
            )}

            {/* TAB: ANALYSE PTS GROUP */}
            {activeTab === 'pts_group' && (
              <div className="space-y-8 animate-fadeIn">
                
                {/* Header & Export Card */}
                <div className="bg-white rounded-2xl border border-slate-200 p-8 shadow-sm flex flex-col md:flex-row items-center justify-between gap-6">
                  <div>
                    <h3 className="text-xl font-black text-[#2D3136] font-vp-condensed">Analyse Interactive par Groupe PTS</h3>
                    <p className="text-xs text-[#6B7280] mt-0.5">
                      Analyse détaillée de la fiabilité, des volumes et des anomalies MULTI par identifiant de groupe PTS (Palettes valides).
                    </p>
                  </div>

                  <div className="flex items-center gap-3">
                    <button 
                      onClick={() => handleExportPtsGroupTable('xlsx')}
                      className="flex items-center gap-2 px-5 py-3 text-xs font-bold text-white bg-[#EC008C] hover:bg-[#FF1973] rounded-xl shadow-xs transition-all"
                    >
                      <Download className="w-4 h-4" />
                      <span>Exporter l'analyse (.xlsx)</span>
                    </button>
                    <button 
                      onClick={() => handleExportPtsGroupTable('csv')}
                      className="flex items-center gap-2 px-4 py-3 text-xs font-bold text-purple-700 bg-purple-50 hover:bg-purple-100 border border-purple-200 rounded-xl shadow-xs transition-all"
                    >
                      <FileText className="w-4 h-4" />
                      <span>.csv</span>
                    </button>
                  </div>
                </div>

                {/* KPI Overview Cards */}
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                  <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs space-y-2">
                    <div className="text-xs font-bold text-[#6B7280] uppercase">Groupes PTS analysés</div>
                    <div className="text-3xl font-black text-[#2D3136] font-vp-condensed font-mono">{sortedPtsGroupSummaries.length}</div>
                    <div className="text-[11px] text-slate-500">Filtrés sur {rawPtsGroupSummaries.length} totaux</div>
                  </div>
                  <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs space-y-2">
                    <div className="text-xs font-bold text-[#6B7280] uppercase">Palettes Valides</div>
                    <div className="text-3xl font-black text-[#EC008C] font-vp-condensed font-mono">{totalValidInSelection.toLocaleString('fr-FR')}</div>
                    <div className="text-[11px] text-slate-500">Somme des palettes valides des groupes</div>
                  </div>
                  <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs space-y-2">
                    <div className="text-xs font-bold text-[#6B7280] uppercase">Palettes MONO</div>
                    <div className="text-3xl font-black text-emerald-600 font-vp-condensed font-mono">{totalMonoInSelection.toLocaleString('fr-FR')}</div>
                    <div className="text-[11px] text-slate-500">Conformes à écoulement unique</div>
                  </div>
                  <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs space-y-2">
                    <div className="text-xs font-bold text-[#6B7280] uppercase">Fiabilité Moyenne</div>
                    <div className="text-3xl font-black text-[#7C3AED] font-vp-condensed font-mono">{avgReliability}%</div>
                    <div className="text-[11px] text-slate-500">Moyenne pondérée de la sélection</div>
                  </div>
                </div>

                {/* Filters Bar */}
                <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                  <div className="flex flex-col lg:flex-row items-center justify-between gap-4">
                    
                    {/* Orientation Pill Buttons */}
                    <div className="flex flex-wrap items-center gap-2 w-full lg:w-auto">
                      <span className="text-xs font-bold text-slate-500 mr-2">Orientation :</span>
                      {[
                        { id: 'ALL', label: 'Toutes' },
                        { id: 'SUPPLIER', label: 'SUPPLIER (1)' },
                        { id: 'REINJECTION', label: 'REINJECTION (3)' },
                        { id: 'OFFLINE', label: 'OFFLINE (4)' },
                        { id: 'ONLINE', label: 'ONLINE (5)' },
                      ].map(pill => (
                        <button
                          key={pill.id}
                          onClick={() => setPtsGroupOrientationFilter(pill.id)}
                          className={`px-3.5 py-2 rounded-xl text-xs font-bold transition-all ${
                            ptsGroupOrientationFilter === pill.id
                              ? 'bg-[#EC008C] text-white shadow-xs'
                              : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                          }`}
                        >
                          {pill.label}
                        </button>
                      ))}
                    </div>

                    {/* Search & Min Volume */}
                    <div className="flex flex-wrap items-center gap-3 w-full lg:w-auto">
                      <div className="relative flex-1 sm:w-64">
                        <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
                        <input 
                          type="text"
                          placeholder="Rechercher un groupe PTS..."
                          value={ptsGroupSearch}
                          onChange={(e) => setPtsGroupSearch(e.target.value)}
                          className="w-full pl-10 pr-4 py-2 text-xs bg-slate-50 border border-slate-200 rounded-xl font-normal focus:outline-none focus:border-[#EC008C]"
                        />
                      </div>

                      <div className="flex items-center gap-2">
                        <span className="text-xs font-bold text-slate-500 whitespace-nowrap">Volume min :</span>
                        <select
                          value={ptsGroupMinVolume}
                          onChange={(e) => setPtsGroupMinVolume(Number(e.target.value))}
                          className="bg-slate-50 border border-slate-200 text-slate-900 text-xs font-bold rounded-xl px-3 py-2 outline-none focus:border-[#EC008C]"
                        >
                          <option value={0}>0 palette</option>
                          <option value={5}>≥ 5 palettes</option>
                          <option value={10}>≥ 10 palettes</option>
                          <option value={50}>≥ 50 palettes</option>
                          <option value={100}>≥ 100 palettes</option>
                        </select>
                      </div>
                    </div>

                  </div>
                </div>

                {/* Top 15 Chart with Mode Selector */}
                <div className="bg-white rounded-2xl border border-slate-200 p-8 shadow-sm space-y-6">
                  <div className="flex flex-col sm:flex-row items-center justify-between gap-4">
                    <div>
                      <h4 className="text-base font-black text-[#2D3136]">Top 15 des Groupes PTS</h4>
                      <p className="text-xs text-[#6B7280]">Visualisation graphique des principaux groupes selon le critère sélectionné.</p>
                    </div>

                    <div className="flex bg-slate-100 p-1 rounded-xl">
                      <button 
                        onClick={() => setPtsGroupChartMode('multi')} 
                        className={`px-4 py-2 text-xs font-bold rounded-lg transition-all ${ptsGroupChartMode === 'multi' ? 'bg-white text-[#EC008C] shadow-xs' : 'text-slate-600'}`}
                      >
                        Anomalies MULTI
                      </button>
                      <button 
                        onClick={() => setPtsGroupChartMode('flop')} 
                        className={`px-4 py-2 text-xs font-bold rounded-lg transition-all ${ptsGroupChartMode === 'flop' ? 'bg-white text-[#EC008C] shadow-xs' : 'text-slate-600'}`}
                      >
                        Flop Fiabilité
                      </button>
                      <button 
                        onClick={() => setPtsGroupChartMode('volume')} 
                        className={`px-4 py-2 text-xs font-bold rounded-lg transition-all ${ptsGroupChartMode === 'volume' ? 'bg-white text-[#EC008C] shadow-xs' : 'text-slate-600'}`}
                      >
                        Plus gros volumes
                      </button>
                    </div>
                  </div>

                  <PtsGroupHorizontalBarChart data={sortedPtsGroupSummaries} mode={ptsGroupChartMode} />
                </div>

                {/* Full Table */}
                <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden space-y-4">
                  <div className="p-6 border-b border-slate-200 flex items-center justify-between">
                    <div>
                      <h4 className="text-base font-black text-[#2D3136]">Tableau détaillé des Groupes PTS</h4>
                      <p className="text-xs text-[#6B7280]">Liste complète des groupes avec indicateurs de fiabilité et lien direct vers le détail palettes.</p>
                    </div>
                    <span className="text-xs font-mono font-bold px-3 py-1 rounded-full bg-pink-50 text-[#EC008C]">
                      {sortedPtsGroupSummaries.length} groupes
                    </span>
                  </div>

                  <div className="overflow-x-auto">
                    <table className="w-full text-left text-xs">
                      <thead className="bg-[#2D3136] text-white uppercase tracking-wider font-semibold">
                        <tr>
                          <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handlePtsGroupSort('groupId')}>
                            <div className="flex items-center gap-1.5">
                              <span>PTS Group</span>
                              {ptsGroupSortColumn === 'groupId' && (ptsGroupSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                            </div>
                          </th>
                          <th className="px-6 py-4 cursor-pointer hover:bg-slate-800" onClick={() => handlePtsGroupSort('orientations')}>
                            <div className="flex items-center gap-1.5">
                              <span>Orientation(s)</span>
                              {ptsGroupSortColumn === 'orientations' && (ptsGroupSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                            </div>
                          </th>
                          <th className="px-6 py-4 text-center cursor-pointer hover:bg-slate-800" onClick={() => handlePtsGroupSort('validPalettes')}>
                            <div className="flex items-center justify-center gap-1.5">
                              <span>Palettes Valides</span>
                              {ptsGroupSortColumn === 'validPalettes' && (ptsGroupSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                            </div>
                          </th>
                          <th className="px-6 py-4 text-center cursor-pointer hover:bg-slate-800" onClick={() => handlePtsGroupSort('monoPalettes')}>
                            <div className="flex items-center justify-center gap-1.5">
                              <span>Palettes MONO</span>
                              {ptsGroupSortColumn === 'monoPalettes' && (ptsGroupSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                            </div>
                          </th>
                          <th className="px-6 py-4 text-center cursor-pointer hover:bg-slate-800" onClick={() => handlePtsGroupSort('multiPalettes')}>
                            <div className="flex items-center justify-center gap-1.5">
                              <span>Palettes MULTI</span>
                              {ptsGroupSortColumn === 'multiPalettes' && (ptsGroupSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                            </div>
                          </th>
                          <th className="px-6 py-4 text-center cursor-pointer hover:bg-slate-800" onClick={() => handlePtsGroupSort('reliability')}>
                            <div className="flex items-center justify-center gap-1.5">
                              <span>Fiabilité (%)</span>
                              {ptsGroupSortColumn === 'reliability' && (ptsGroupSortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-[#EC008C]" /> : <ArrowDown className="w-3.5 h-3.5 text-[#EC008C]" />)}
                            </div>
                          </th>
                          <th className="px-6 py-4 text-right">Action</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 font-mono text-sm">
                        {sortedPtsGroupSummaries.length === 0 ? (
                          <tr>
                            <td colSpan={7} className="px-6 py-12 text-center text-slate-400 font-sans italic">
                              Aucun groupe PTS ne correspond aux critères de recherche.
                            </td>
                          </tr>
                        ) : (
                          sortedPtsGroupSummaries.map((item, idx) => (
                            <tr key={idx} className="hover:bg-pink-50/40 transition-colors">
                              <td className="px-6 py-4 font-bold text-slate-900">{item.groupId}</td>
                              <td className="px-6 py-4 font-sans text-xs text-purple-700 font-bold">{item.orientations}</td>
                              <td className="px-6 py-4 text-center text-slate-700">{item.validPalettes.toLocaleString('fr-FR')}</td>
                              <td className="px-6 py-4 text-center text-emerald-700 font-bold">{item.monoPalettes.toLocaleString('fr-FR')}</td>
                              <td className="px-6 py-4 text-center text-[#FF1973] font-bold">{item.multiPalettes.toLocaleString('fr-FR')}</td>
                              <td className="px-6 py-4 text-center">
                                <span className={`px-3 py-1 rounded-full text-xs font-extrabold ${getBadgeColor(item.reliability)}`}>
                                  {item.reliability}%
                                </span>
                              </td>
                              <td className="px-6 py-4 text-right">
                                <button
                                  onClick={() => handleDrillDownToPalettes(item.groupId)}
                                  className="inline-flex items-center gap-1 px-3 py-1.5 bg-purple-50 hover:bg-purple-100 text-[#7C3AED] font-bold text-xs rounded-xl transition-all"
                                >
                                  <span>Voir palettes</span>
                                  <ChevronRight className="w-3.5 h-3.5" />
                                </button>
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

            {/* TAB: HISTORIQUE UNIFIÉ (2 BLOCS) */}
            {activeTab === 'history' && (
              <div className="space-y-8 animate-fadeIn">
                
                {/* BLOC 1 (En haut) — Évolution Historique comparative sur toute la largeur */}
                <div className="space-y-6">
                  <div className="bg-white rounded-2xl border border-slate-200 p-8 shadow-sm">
                    <h3 className="text-xl font-black text-[#2D3136]">Évolution Chronologique Comparative</h3>
                    <p className="text-xs text-[#6B7280]">Suivi comparatif des taux de conformité palettes (Rose #EC008C) et cartons (Violet #7C3AED) ainsi que des taux d'exclusion.</p>
                  </div>

                  <div className="grid grid-cols-1 gap-6">
                    {/* Courbe 1 : Fiabilité MONO (%) */}
                    <ComparativeEvolutionChart
                      title="Courbe comparative — Fiabilité MONO (%)"
                      subtitle="Comparaison du taux de palettes mono-groupe et cartons mono-PTS ID au fil des imports"
                      series1Name="Palettes (% PTS Group Mono)"
                      series1Data={chronologicalSnapshots.map(s => ({
                        label: s.fileName.substring(0, 10),
                        value: s.paletteMonoPercentage,
                        fileName: s.fileName,
                        date: s.date,
                        volumeText: `${s.validPalettesCount.toLocaleString('fr-FR')} palettes valides`
                      }))}
                      series1Color="#EC008C"
                      series2Name="Cartons (% PTS ID Mono)"
                      series2Data={chronologicalSnapshots.map(s => ({
                        label: s.fileName.substring(0, 10),
                        value: s.cartonMonoPercentage,
                        fileName: s.fileName,
                        date: s.date,
                        volumeText: `${s.validCartonsCount.toLocaleString('fr-FR')} cartons valides`
                      }))}
                      series2Color="#7C3AED"
                      targetValue={reliabilityTarget}
                    />

                    {/* Courbe 2 : Exclusions sans PTS_id (%) */}
                    <ComparativeEvolutionChart
                      title="Courbe comparative — Exclusions sans PTS_id (%)"
                      subtitle="Comparaison du taux d'exclusion des palettes sans PTS vs cartons sans PTS"
                      series1Name="Palettes sans PTS (%)"
                      series1Data={chronologicalSnapshots.map(s => ({
                        label: s.fileName.substring(0, 10),
                        value: s.paletteWithoutPtsPercentage,
                        fileName: s.fileName,
                        date: s.date,
                        volumeText: `${s.paletteWithoutPtsCount || 0} palettes exclues`
                      }))}
                      series1Color="#EC008C"
                      series2Name="Cartons sans PTS (%)"
                      series2Data={chronologicalSnapshots.map(s => ({
                        label: s.fileName.substring(0, 10),
                        value: s.cartonWithoutPtsPercentage || 0,
                        fileName: s.fileName,
                        date: s.date,
                        volumeText: `${s.cartonWithoutPtsCount || 0} cartons exclus`
                      }))}
                      series2Color="#7C3AED"
                    />
                  </div>
                </div>

                {/* BLOC 2 (En dessous) — Gestion des fichiers & Sauvegarde */}
                <div className="bg-white rounded-2xl border border-slate-200 p-8 shadow-sm space-y-6">
                  <div className="flex flex-col md:flex-row items-center justify-between gap-4">
                    <div>
                      <h3 className="text-xl font-black text-[#2D3136]">Gestion des Fichiers & Sauvegarde</h3>
                      <p className="text-xs text-[#6B7280]">Sauvegardez, restaurez ou nettoyez l'historique de vos analyses stocké dans IndexedDB.</p>
                    </div>

                    <div className="flex items-center flex-wrap gap-3">
                      <button 
                        onClick={handleExportHistory}
                        className="flex items-center gap-2 px-4 py-2.5 bg-[#7C3AED] hover:bg-purple-700 text-white font-bold text-xs rounded-xl shadow-xs transition-colors"
                      >
                        <Download className="w-4 h-4" />
                        <span>Exporter l'historique (.json)</span>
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
                        className="flex items-center gap-2 px-4 py-2.5 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs rounded-xl border border-slate-200 shadow-xs transition-colors"
                      >
                        <Upload className="w-4 h-4" />
                        <span>Importer un historique (.json)</span>
                      </button>

                      <button 
                        onClick={() => setIsClearHistoryModalOpen(true)}
                        className="flex items-center gap-2 px-4 py-2.5 bg-red-50 hover:bg-red-100 text-red-600 font-bold text-xs rounded-xl border border-red-200 shadow-xs transition-colors"
                      >
                        <Trash2 className="w-4 h-4" />
                        <span>Vider l'historique</span>
                      </button>
                    </div>
                  </div>

                  <div className="border border-slate-200 rounded-2xl overflow-hidden shadow-xs">
                    <div className="overflow-x-auto">
                      <table className="w-full text-left text-xs">
                        <thead className="bg-[#2D3136] text-white uppercase tracking-wider font-semibold">
                          <tr>
                            <th className="px-6 py-4">Période / Nom du fichier</th>
                            <th className="px-6 py-4">Date d'import</th>
                            <th className="px-6 py-4 text-center">Palettes MONO (%)</th>
                            <th className="px-6 py-4 text-center">Cartons MONO (%)</th>
                            <th className="px-6 py-4 text-center">Sans PTS (Pal. / Cart.)</th>
                            <th className="px-6 py-4 text-right">Actions</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100 font-mono text-xs">
                          {[...historySnapshots].sort((a, b) => (b.timestamp || 0) - (a.timestamp || 0)).map((snap) => {
                            const isActive = fileName === snap.fileName;
                            return (
                              <tr key={snap.id} className={`hover:bg-slate-50 transition-colors ${isActive ? 'bg-pink-50/40' : ''}`}>
                                <td className="px-6 py-4 font-sans font-bold text-slate-900 flex items-center gap-2.5">
                                  <span className="truncate max-w-[200px]">{snap.fileName}</span>
                                  {isActive && (
                                    <span className="px-2 py-0.5 rounded-full bg-[#EC008C] text-white text-[10px] font-bold font-sans uppercase shrink-0">
                                      Actif
                                    </span>
                                  )}
                                </td>
                                <td className="px-6 py-4 text-slate-600">{snap.date}</td>
                                <td className="px-6 py-4 text-center font-bold text-[#EC008C]">{snap.paletteMonoPercentage}%</td>
                                <td className="px-6 py-4 text-center font-bold text-[#7C3AED]">{snap.cartonMonoPercentage}%</td>
                                <td className="px-6 py-4 text-center text-amber-600">{snap.paletteWithoutPtsPercentage}% / {snap.cartonWithoutPtsPercentage || 0}%</td>
                                <td className="px-6 py-4 text-right">
                                  <div className="flex items-center justify-end gap-2">
                                    <button 
                                      onClick={() => {
                                        handleSelectSnapshotFile(snap.id);
                                        setActiveTab('overview');
                                      }}
                                      className="px-3 py-1.5 bg-[#2D3136] hover:bg-slate-800 text-white font-sans font-bold text-[11px] rounded-lg shadow-xs"
                                    >
                                      Afficher
                                    </button>
                                    <button 
                                      onClick={() => {
                                        setSnapshotToRename(snap);
                                        setRenameInputVal(snap.fileName);
                                      }}
                                      title="Renommer"
                                      className="p-1.5 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg"
                                    >
                                      <Edit2 className="w-3.5 h-3.5" />
                                    </button>
                                    <button 
                                      onClick={() => setSnapshotToDelete(snap)}
                                      title="Supprimer"
                                      className="p-1.5 bg-red-50 hover:bg-red-100 text-red-600 rounded-lg"
                                    >
                                      <Trash2 className="w-3.5 h-3.5" />
                                    </button>
                                  </div>
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>

              </div>
            )}
          </>
        )}

      </main>

      {/* Delete Confirmation Modal */}
      {snapshotToDelete && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4 animate-fadeIn">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 shadow-2xl space-y-4">
            <h3 className="text-lg font-black text-[#2D3136]">Confirmer la suppression</h3>
            <p className="text-xs text-[#6B7280]">Voulez-vous vraiment supprimer {snapshotToDelete.fileName} de l'historique ?</p>
            <div className="flex justify-end gap-3 pt-2">
              <button onClick={() => setSnapshotToDelete(null)} className="px-4 py-2 text-xs font-bold bg-slate-100 rounded-xl">Annuler</button>
              <button onClick={handleConfirmDeleteSnapshot} className="px-4 py-2 text-xs font-bold text-white bg-[#FF1973] rounded-xl">Supprimer</button>
            </div>
          </div>
        </div>
      )}

      {/* Rename Snapshot Modal */}
      {snapshotToRename && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4 animate-fadeIn">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 shadow-2xl space-y-4">
            <h3 className="text-lg font-black text-[#2D3136]">Renommer l'analyse</h3>
            <p className="text-xs text-[#6B7280]">Modifiez le nom ou la période de l'analyse affichée sur les graphiques :</p>
            <input 
              type="text"
              value={renameInputVal}
              onChange={(e) => setRenameInputVal(e.target.value)}
              className="w-full px-4 py-3 text-xs bg-slate-50 border border-slate-200 rounded-xl font-semibold"
            />
            <div className="flex justify-end gap-3 pt-2">
              <button onClick={() => setSnapshotToRename(null)} className="px-4 py-2 text-xs font-bold bg-slate-100 rounded-xl">Annuler</button>
              <button onClick={handleConfirmRenameSnapshot} className="px-4 py-2 text-xs font-bold text-white bg-[#EC008C] rounded-xl">Enregistrer</button>
            </div>
          </div>
        </div>
      )}

      {/* Clear History Confirmation Modal */}
      {isClearHistoryModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4 animate-fadeIn">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 shadow-2xl space-y-4">
            <h3 className="text-lg font-black text-[#2D3136]">Vider tout l'historique</h3>
            <p className="text-xs text-[#6B7280]">Voulez-vous vraiment supprimer définitivement tous les fichiers enregistrés de l'historique IndexedDB ?</p>
            <div className="flex justify-end gap-3 pt-2">
              <button onClick={() => setIsClearHistoryModalOpen(false)} className="px-4 py-2 text-xs font-bold bg-slate-100 rounded-xl">Annuler</button>
              <button onClick={handleConfirmClearHistory} className="px-4 py-2 text-xs font-bold text-white bg-red-600 rounded-xl">Vider l'historique</button>
            </div>
          </div>
        </div>
      )}

      {/* Import Modal */}
      {isImportModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4 animate-fadeIn">
          <div className="bg-white rounded-2xl max-w-xl w-full p-8 shadow-2xl space-y-6">
            <div className="flex items-center justify-between">
              <h3 className="text-xl font-black text-[#2D3136] font-vp-condensed">Importer une Nouvelle Analyse PTS</h3>
              <button onClick={() => setIsImportModalOpen(false)} className="p-2 rounded-full bg-slate-100 text-slate-600"><X className="w-5 h-5" /></button>
            </div>

            <div className="space-y-1.5">
              <label className="text-xs font-bold text-[#6B7280] uppercase tracking-wider">Nom / Période de l'analyse</label>
              <input 
                type="text" 
                placeholder="Ex : Décembre 2026 - Entrepôt A" 
                value={analysisPeriodName}
                onChange={(e) => setAnalysisPeriodName(e.target.value)}
                className="w-full px-4 py-3 text-xs bg-slate-50 border border-slate-200 rounded-xl font-semibold"
              />
            </div>

            <div className="flex bg-slate-100 p-1 rounded-xl">
              <button onClick={() => setImportTab('file')} className={`flex-1 py-2 text-xs font-bold rounded-lg ${importTab === 'file' ? 'bg-white text-[#EC008C] shadow-xs' : 'text-[#6B7280]'}`}>Excel / CSV</button>
              <button onClick={() => setImportTab('sheets')} className={`flex-1 py-2 text-xs font-bold rounded-lg ${importTab === 'sheets' ? 'bg-white text-[#EC008C] shadow-xs' : 'text-[#6B7280]'}`}>Google Sheets</button>
            </div>

            {importTab === 'file' ? (
              <div className="space-y-4">
                <div onClick={() => fileInputRef.current?.click()} className="border-2 border-dashed border-pink-300 hover:border-[#EC008C] bg-pink-50/30 rounded-2xl p-6 text-center cursor-pointer space-y-2">
                  <FileSpreadsheet className="w-8 h-8 text-[#EC008C] mx-auto" />
                  <p className="text-xs font-bold text-slate-800">{pendingFile ? pendingFile.name : "Cliquez pour sélectionner un fichier (.xlsx, .xls, .csv)"}</p>
                  <input type="file" ref={fileInputRef} onChange={handleFileSelectedForImport} accept=".xlsx, .xls, .csv" className="hidden" />
                </div>
                <div className="flex justify-end gap-3">
                  <button onClick={() => setIsImportModalOpen(false)} className="px-4 py-2 text-xs font-bold bg-slate-100 rounded-xl">Annuler</button>
                  <button onClick={executeImportFile} disabled={!pendingFile} className="px-5 py-2 text-xs font-bold text-white bg-[#EC008C] rounded-xl disabled:opacity-50">Lancer l'analyse</button>
                </div>
              </div>
            ) : (
              <div className="space-y-4">
                <div className="space-y-2">
                  <label className="text-xs font-bold text-[#6B7280] uppercase tracking-wider">URL du Google Sheet</label>
                  <input type="text" placeholder="https://docs.google.com/spreadsheets/d/..." value={googleSheetUrl} onChange={(e) => setGoogleSheetUrl(e.target.value)} className="w-full px-4 py-3 text-xs bg-slate-50 border border-slate-200 rounded-xl font-mono" />
                  <p className="text-[11px] text-amber-700 bg-amber-50 p-3 rounded-xl border border-amber-200">Le Google Sheet doit être partagé en mode <strong>« Tous les utilisateurs disposant du lien (Lecteur) »</strong>.</p>
                </div>
                <div className="flex justify-end gap-3">
                  <button onClick={() => setIsImportModalOpen(false)} className="px-4 py-2 text-xs font-bold bg-slate-100 rounded-xl">Annuler</button>
                  <button onClick={executeImportGoogleSheets} disabled={!googleSheetUrl.trim()} className="px-5 py-2 text-xs font-bold text-white bg-[#EC008C] rounded-xl disabled:opacity-50">Importer</button>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Interactive Loading Bar Modal */}
      {isLoadingBarOpen && (
        <div className="fixed inset-0 bg-black/40 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl border border-slate-200 p-8 max-w-md w-full shadow-2xl space-y-6 animate-fadeIn">
            <div className="flex items-center gap-3">
              <div className="w-10 h-10 rounded-xl bg-pink-50 text-[#EC008C] flex items-center justify-center font-bold">
                <RefreshCw className="w-5 h-5 animate-spin" />
              </div>
              <div>
                <h4 className="text-base font-black text-[#2D3136]">Importation en cours</h4>
                <p className="text-xs text-[#6B7280] truncate max-w-[280px]">{loadingFileName}</p>
              </div>
            </div>

            <div className="space-y-2">
              <div className="flex items-center justify-between text-xs font-bold">
                <span className="text-[#2D3136]">{loadingStepText}</span>
                <span className="text-[#EC008C] font-mono">{loadingProgress}%</span>
              </div>
              <div className="w-full h-3 bg-[#FFE1EB] rounded-full overflow-hidden p-0.5">
                <div 
                  className="h-full bg-gradient-to-r from-[#EC008C] to-[#FF1973] rounded-full transition-all duration-200"
                  style={{ width: `${loadingProgress}%` }}
                />
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Column Error Modal (Anti-crash) */}
      {columnErrorModalData && (
        <div className="fixed inset-0 bg-black/50 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl border border-slate-200 p-8 max-w-lg w-full shadow-2xl space-y-6 animate-fadeIn">
            <div className="flex items-center gap-3">
              <div className="w-10 h-10 rounded-xl bg-pink-100 text-[#FF1973] flex items-center justify-center font-bold">
                <AlertTriangle className="w-5 h-5" />
              </div>
              <div>
                <h4 className="text-lg font-black text-[#2D3136]">Colonnes obligatoires manquantes</h4>
                <p className="text-xs text-[#6B7280]">Le fichier ne respecte pas le format WMS Veepee requis.</p>
              </div>
            </div>

            <div className="space-y-3 bg-pink-50/60 p-4 rounded-xl border border-pink-100">
              <div className="text-xs font-bold text-[#2D3136]">Colonnes manquantes :</div>
              <div className="flex flex-wrap gap-2">
                {columnErrorModalData.missingColumns.map((col, idx) => (
                  <span key={idx} className="px-3 py-1 bg-[#FF1973] text-white rounded-lg text-xs font-bold shadow-xs">
                    {col}
                  </span>
                ))}
              </div>
            </div>

            <div className="space-y-2">
              <div className="text-xs font-bold text-[#6B7280]">Colonnes détectées dans votre fichier :</div>
              <div className="max-h-32 overflow-y-auto bg-slate-50 p-3 rounded-xl border border-slate-200 text-xs font-mono text-slate-700 flex flex-wrap gap-1.5">
                {columnErrorModalData.detectedColumns.map((c, idx) => (
                  <span key={idx} className="px-2 py-0.5 bg-white border border-slate-200 rounded-md">
                    {c}
                  </span>
                ))}
              </div>
            </div>

            <div className="flex justify-end pt-2">
              <button 
                onClick={() => setColumnErrorModalData(null)}
                className="px-6 py-2.5 bg-[#2D3136] hover:bg-slate-800 text-white font-bold text-xs rounded-xl shadow-xs"
              >
                Fermer
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Duplicate Prompt Modal */}
      {duplicatePromptData && (
        <div className="fixed inset-0 bg-black/50 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl border border-slate-200 p-8 max-w-md w-full shadow-2xl space-y-6 animate-fadeIn">
            <div className="flex items-center gap-3">
              <div className="w-10 h-10 rounded-xl bg-amber-100 text-amber-700 flex items-center justify-center font-bold">
                <GitCompare className="w-5 h-5" />
              </div>
              <div>
                <h4 className="text-lg font-black text-[#2D3136]">Fichier déjà présent dans l'historique</h4>
                <p className="text-xs text-[#6B7280]">Doublon détecté</p>
              </div>
            </div>

            <p className="text-xs text-[#2D3136] leading-relaxed">
              Une analyse nommée « <span className="font-bold">{duplicatePromptData.newSnapshot.fileName}</span> » existe déjà. Souhaitez-vous remplacer l'analyse existante par ce nouveau fichier ?
            </p>

            <div className="flex items-center justify-end gap-3 pt-2">
              <button 
                onClick={() => setDuplicatePromptData(null)}
                className="px-5 py-2.5 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs rounded-xl"
              >
                Annuler
              </button>
              <button 
                onClick={() => {
                  finalizeSnapshotAdd(
                    duplicatePromptData.newSnapshot, 
                    {
                      totalPalettes: duplicatePromptData.newSnapshot.totalPalettes || 1000,
                      paletteWithoutPtsCount: duplicatePromptData.newSnapshot.paletteWithoutPtsCount || 0,
                      paletteWithoutPtsPercentage: duplicatePromptData.newSnapshot.paletteWithoutPtsPercentage,
                      validPalettesCount: duplicatePromptData.newSnapshot.validPalettesCount,
                      paletteMonoCount: Math.round(duplicatePromptData.newSnapshot.validPalettesCount * (duplicatePromptData.newSnapshot.paletteMonoPercentage / 100)),
                      paletteMonoPercentage: duplicatePromptData.newSnapshot.paletteMonoPercentage,
                      paletteTypes: duplicatePromptData.newSnapshot.paletteTypes,
                      totalBoxes: duplicatePromptData.newSnapshot.totalBoxes || 5000,
                      cartonWithoutPtsCount: duplicatePromptData.newSnapshot.cartonWithoutPtsCount || 0,
                      cartonWithoutPtsPercentage: duplicatePromptData.newSnapshot.cartonWithoutPtsPercentage,
                      validCartonsCount: duplicatePromptData.newSnapshot.validCartonsCount,
                      cartonMonoCount: Math.round(duplicatePromptData.newSnapshot.validCartonsCount * (duplicatePromptData.newSnapshot.cartonMonoPercentage / 100)),
                      cartonMonoPercentage: duplicatePromptData.newSnapshot.cartonMonoPercentage,
                      cartonTypes: duplicatePromptData.newSnapshot.cartonTypes,
                      allPalettes: duplicatePromptData.newSnapshot.allPalettes,
                      multiPtsPalettes: (duplicatePromptData.newSnapshot.allPalettes || []).filter(p => p.status === 'MULTI'),
                      multiPtsBoxes: duplicatePromptData.newSnapshot.multiPtsBoxes || [],
                      cartonRecords: duplicatePromptData.newSnapshot.cartonRecords || [],
                      cartonMultiDetailRecords: duplicatePromptData.newSnapshot.cartonMultiDetailRecords || []
                    },
                    duplicatePromptData.newSnapshot.fileName,
                    duplicatePromptData.existingIndex
                  );
                  setDuplicatePromptData(null);
                }}
                className="px-6 py-2.5 bg-[#EC008C] hover:bg-[#FF1973] text-white font-bold text-xs rounded-xl shadow-xs"
              >
                Remplacer l'existant
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Toast Notification */}
      {toastMessage && (
        <div className="fixed bottom-6 right-6 z-50 bg-[#2D3136] text-white px-6 py-3.5 rounded-2xl shadow-xl flex items-center gap-3 border border-slate-700 animate-slideUp">
          <CheckCircle2 className="w-5 h-5 text-emerald-400 shrink-0" />
          <span className="text-xs font-bold">{toastMessage}</span>
        </div>
      )}

      {/* Floating AI Assistant Button */}
      <button
        onClick={() => setIsAiDrawerOpen(true)}
        className="fixed bottom-6 right-6 z-40 bg-[#EC008C] hover:bg-[#FF1973] text-white px-5 py-3.5 rounded-full shadow-2xl flex items-center gap-2.5 font-bold text-xs transition-all hover:scale-105"
      >
        <span className="text-base">✨</span>
        <span>Assistant PTS</span>
      </button>

      {/* AI Assistant Sliding Drawer */}
      {isAiDrawerOpen && (
        <div className="fixed inset-0 z-50 bg-black/40 backdrop-blur-xs flex justify-end animate-fadeIn">
          <div className="w-full sm:w-[420px] bg-white h-full shadow-2xl flex flex-col border-l border-slate-200 animate-slideLeft">
            
            {/* Header */}
            <div className="bg-gradient-to-r from-[#EC008C] to-[#D8007F] text-white px-6 py-4 flex items-center justify-between shrink-0 shadow-md">
              <div className="flex items-center gap-3">
                <div className="w-9 h-9 rounded-xl bg-white/20 flex items-center justify-center font-bold text-base">
                  ✨
                </div>
                <div>
                  <h3 className="text-sm font-black font-vp-condensed">Assistant IA — Analyse PTS</h3>
                  <p className="text-[11px] text-white/90 truncate max-w-[220px]">{fileName || 'Aucun fichier actif'}</p>
                </div>
              </div>
              <button 
                onClick={() => setIsAiDrawerOpen(false)}
                className="p-2 rounded-full hover:bg-white/20 text-white transition-colors"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Chat Body */}
            <div className="flex-1 overflow-y-auto p-6 space-y-4 bg-[#F8F9FA]">
              {aiMessages.length === 0 ? (
                <div className="space-y-6 py-4">
                  <div className="bg-[#FFE1EB] text-[#2D3136] p-4 rounded-2xl text-xs space-y-2 border border-pink-200 shadow-xs">
                    <div className="font-bold text-[#EC008C]">Bonjour ! Je suis votre assistant logistique PTS.</div>
                    <p className="text-slate-700 leading-relaxed">
                      Posez-moi vos questions sur le fichier actif, les anomalies MULTI, ou l'évolution de la fiabilité en entrepôt.
                    </p>
                  </div>

                  <div className="space-y-2">
                    <div className="text-[11px] font-bold text-[#6B7280] uppercase tracking-wider">Questions rapides :</div>
                    <div className="space-y-2">
                      {[
                        "Fais-moi un résumé exécutif pour mon point d'équipe",
                        "Quels sont les PTS Group les plus critiques à traiter en priorité ?",
                        "Comment évolue la fiabilité par rapport au fichier précédent ?",
                        "Quelles orientations (PTS Type) posent le plus de problèmes ?"
                      ].map((chipText, i) => (
                        <button
                          key={i}
                          onClick={() => handleSendAiMessage(chipText)}
                          className="w-full text-left p-3 rounded-xl bg-white hover:bg-pink-50 border border-slate-200 text-xs text-[#2D3136] font-medium transition-all shadow-xs hover:border-[#EC008C] flex items-center justify-between group"
                        >
                          <span>{chipText}</span>
                          <ChevronRight className="w-4 h-4 text-slate-400 group-hover:text-[#EC008C] shrink-0" />
                        </button>
                      ))}
                    </div>
                  </div>
                </div>
              ) : (
                    <div className="space-y-4">
                      {aiMessages.map((m, idx) => (
                        <div key={idx} className={`flex ${m.role === 'user' ? 'justify-end' : 'justify-start'}`}>
                          <div className={`max-w-[85%] p-4 rounded-2xl text-xs leading-relaxed shadow-xs ${
                            m.role === 'user'
                              ? 'bg-[#FFE1EB] text-[#2D3136] rounded-br-xs'
                              : 'bg-white text-[#2D3136] border border-slate-200 rounded-bl-xs space-y-1'
                          }`}>
                            <div className="font-bold text-[10px] text-[#EC008C] mb-1">
                              {m.role === 'user' ? 'Vous' : 'Assistant IA Veepee'}
                            </div>
                            <div className="whitespace-pre-wrap font-normal">
                              {m.content}
                            </div>
                          </div>
                        </div>
                      ))}

                      {isAiLoading && (
                        <div className="flex justify-start">
                          <div className="bg-white text-slate-500 border border-slate-200 p-4 rounded-2xl text-xs flex items-center gap-2.5 shadow-xs">
                            <RefreshCw className="w-4 h-4 animate-spin text-[#EC008C]" />
                            <span>Analyse des données en cours...</span>
                          </div>
                        </div>
                      )}
                    </div>
                  )}
                </div>

                {/* Footer */}
                <div className="p-4 bg-white border-t border-slate-200 space-y-3 shrink-0">
                  {aiMessages.length > 0 && (
                    <div className="flex justify-between items-center">
                      <button 
                        onClick={() => setAiMessages([])}
                        className="text-[11px] text-[#6B7280] hover:text-[#EC008C] underline"
                      >
                        Effacer la conversation
                      </button>
                    </div>
                  )}

                  <div className="flex items-center gap-2">
                    <input 
                      type="text"
                      placeholder="Posez votre question sur le stock..."
                      value={aiInput}
                      onChange={(e) => setAiInput(e.target.value)}
                      onKeyDown={(e) => { if (e.key === 'Enter') handleSendAiMessage(); }}
                      className="flex-1 px-4 py-3 text-xs bg-slate-50 border border-slate-200 rounded-xl focus:outline-none focus:border-[#EC008C]"
                    />
                    <button 
                      onClick={() => handleSendAiMessage()}
                      disabled={!aiInput.trim() || isAiLoading}
                      className="px-4 py-3 bg-[#EC008C] hover:bg-[#FF1973] text-white font-bold text-xs rounded-xl shadow-xs disabled:opacity-50 transition-all"
                    >
                      Envoyer
                    </button>
                  </div>
                </div>

          </div>
        </div>
      )}

      {/* Footer */}
      <footer className="bg-white border-t border-slate-200 py-6 px-8 text-center text-xs text-[#6B7280]">
        <p>© 2026 Veepee Logistics · Dashboard PTS & Analyse Comparative Palettes / Cartons</p>
      </footer>

    </div>
  );
}
