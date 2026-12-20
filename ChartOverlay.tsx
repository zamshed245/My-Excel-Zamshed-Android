import React, { useMemo, useRef } from 'react';
import {
  Area,
  AreaChart,
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  Legend,
  Line,
  LineChart,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
  LabelList,
} from 'recharts';
import { GripHorizontal, Settings2, Trash2 } from 'lucide-react';
import type { ChartConfig } from '../spreadsheet/types';
import { WorkbookEvaluator } from '../spreadsheet/formulaEngine';
import { parseRange } from '../spreadsheet/utils';

interface ChartOverlayProps {
  chart: ChartConfig;
  sheetId: string;
  evaluator: WorkbookEvaluator;
  onUpdate: (patch: Partial<ChartConfig>) => void;
  onEdit: () => void;
  onDelete: () => void;
}

const CHART_COLORS = ['#107c41', '#1d4ed8', '#d97706', '#7c3aed', '#0891b2', '#dc2626', '#0f766e', '#64748b'];

export const ChartOverlay: React.FC<ChartOverlayProps> = ({
  chart,
  sheetId,
  evaluator,
  onUpdate,
  onEdit,
  onDelete,
}) => {
  const dragRef = useRef<{ startX: number; startY: number; origX: number; origY: number } | null>(null);
  const resizeRef = useRef<{ startX: number; startY: number; origW: number; origH: number } | null>(null);

  const { data, seriesKeys } = useMemo(() => {
    const parsed = parseRange(chart.range);
    if (!parsed) return { data: [] as Record<string, string | number>[], seriesKeys: [] as string[] };
    const { r1, c1, r2, c2 } = parsed;
    const keys: string[] = [];
    for (let c = c1 + 1; c <= c2; c++) {
      const h = evaluator.getCellValue(sheetId, r1, c);
      keys.push(h !== null && h !== '' ? String(h) : `Series ${c - c1}`);
    }
    const rows: Record<string, string | number>[] = [];
    for (let r = r1 + 1; r <= r2; r++) {
      const label = evaluator.getCellValue(sheetId, r, c1);
      const entry: Record<string, string | number> = {
        name: label !== null && label !== '' ? String(label) : `Row ${r + 1}`,
      };
      keys.forEach((k, idx) => {
        const val = evaluator.getCellValue(sheetId, r, c1 + 1 + idx);
        entry[k] = typeof val === 'number' ? val : Number(val) || 0;
      });
      rows.push(entry);
    }
    return { data: rows, seriesKeys: keys };
  }, [chart.range, sheetId, evaluator]);

  const startDrag = (e: React.PointerEvent) => {
    e.stopPropagation();
    (e.target as HTMLElement).setPointerCapture(e.pointerId);
    dragRef.current = { startX: e.clientX, startY: e.clientY, origX: chart.x, origY: chart.y };
  };
  const onDrag = (e: React.PointerEvent) => {
    if (!dragRef.current) return;
    onUpdate({
      x: Math.max(8, dragRef.current.origX + (e.clientX - dragRef.current.startX)),
      y: Math.max(8, dragRef.current.origY + (e.clientY - dragRef.current.startY)),
    });
  };
  const endDrag = () => { dragRef.current = null; };

  const startResize = (e: React.PointerEvent) => {
    e.stopPropagation();
    (e.target as HTMLElement).setPointerCapture(e.pointerId);
    resizeRef.current = { startX: e.clientX, startY: e.clientY, origW: chart.width, origH: chart.height };
  };
  const onResize = (e: React.PointerEvent) => {
    if (!resizeRef.current) return;
    onUpdate({
      width: Math.max(260, resizeRef.current.origW + (e.clientX - resizeRef.current.startX)),
      height: Math.max(190, resizeRef.current.origH + (e.clientY - resizeRef.current.startY)),
    });
  };
  const endResize = () => { resizeRef.current = null; };

  const pieKey = seriesKeys[0] || '';

  return (
    <div
      className="absolute bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-md flex flex-col overflow-hidden z-20 no-print"
      style={{ left: chart.x, top: chart.y, width: chart.width, height: chart.height }}
      onMouseDown={(e) => e.stopPropagation()}
    >
      {/* Header / Drag handle */}
      <div
        onPointerDown={startDrag}
        onPointerMove={onDrag}
        onPointerUp={endDrag}
        className="flex items-center justify-between gap-2 px-3 py-1.5 bg-slate-50 dark:bg-slate-800/70 border-b border-slate-200 dark:border-slate-700 cursor-move shrink-0"
      >
        <div className="flex items-center gap-1.5 min-w-0">
          <GripHorizontal className="w-3.5 h-3.5 text-slate-400 shrink-0" />
          <span className="text-xs font-semibold truncate text-slate-800 dark:text-slate-100">
            {chart.title || 'Untitled Chart'}
          </span>
        </div>
        <div className="flex items-center gap-0.5 shrink-0" onPointerDown={(e) => e.stopPropagation()}>
          <button
            onClick={onEdit}
            title="Edit chart settings"
            className="p-1 rounded text-slate-500 hover:text-slate-900 dark:hover:text-slate-100 hover:bg-slate-200 dark:hover:bg-slate-700"
          >
            <Settings2 className="w-3.5 h-3.5" />
          </button>
          <button
            onClick={onDelete}
            title="Remove chart"
            className="p-1 rounded text-slate-500 hover:text-red-600 hover:bg-red-50 dark:hover:bg-red-950/40"
          >
            <Trash2 className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {/* Chart body */}
      <div className="flex-1 p-2 min-h-0">
        {data.length === 0 || seriesKeys.length === 0 ? (
          <div className="w-full h-full flex items-center justify-center text-xs text-slate-400">
            Select a valid data range (e.g. A1:C6)
          </div>
        ) : (
          <ResponsiveContainer width="100%" height="100%">
            {chart.type === 'column' ? (
              <BarChart data={data}>
                <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                <XAxis dataKey="name" tick={{ fontSize: 10 }} />
                <YAxis tick={{ fontSize: 10 }} />
                <Tooltip />
                {chart.showLegend && <Legend wrapperStyle={{ fontSize: 10 }} />}
                {seriesKeys.map((k, i) => (
                  <Bar key={k} dataKey={k} fill={CHART_COLORS[i % CHART_COLORS.length]} radius={[2, 2, 0, 0]}>
                    {chart.showLabels && <LabelList dataKey={k} position="top" fontSize={9} />}
                  </Bar>
                ))}
              </BarChart>
            ) : chart.type === 'bar' ? (
              <BarChart data={data} layout="vertical">
                <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                <XAxis type="number" tick={{ fontSize: 10 }} />
                <YAxis type="category" dataKey="name" width={80} tick={{ fontSize: 10 }} />
                <Tooltip />
                {chart.showLegend && <Legend wrapperStyle={{ fontSize: 10 }} />}
                {seriesKeys.map((k, i) => (
                  <Bar key={k} dataKey={k} fill={CHART_COLORS[i % CHART_COLORS.length]}>
                    {chart.showLabels && <LabelList dataKey={k} position="right" fontSize={9} />}
                  </Bar>
                ))}
              </BarChart>
            ) : chart.type === 'line' ? (
              <LineChart data={data}>
                <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                <XAxis dataKey="name" tick={{ fontSize: 10 }} />
                <YAxis tick={{ fontSize: 10 }} />
                <Tooltip />
                {chart.showLegend && <Legend wrapperStyle={{ fontSize: 10 }} />}
                {seriesKeys.map((k, i) => (
                  <Line key={k} type="monotone" dataKey={k} stroke={CHART_COLORS[i % CHART_COLORS.length]} strokeWidth={2} dot={{ r: 3 }} />
                ))}
              </LineChart>
            ) : chart.type === 'area' ? (
              <AreaChart data={data}>
                <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                <XAxis dataKey="name" tick={{ fontSize: 10 }} />
                <YAxis tick={{ fontSize: 10 }} />
                <Tooltip />
                {chart.showLegend && <Legend wrapperStyle={{ fontSize: 10 }} />}
                {seriesKeys.map((k, i) => (
                  <Area
                    key={k}
                    type="monotone"
                    dataKey={k}
                    stroke={CHART_COLORS[i % CHART_COLORS.length]}
                    fill={CHART_COLORS[i % CHART_COLORS.length]}
                    fillOpacity={0.22}
                  />
                ))}
              </AreaChart>
            ) : (
              <PieChart>
                <Tooltip />
                {chart.showLegend && <Legend wrapperStyle={{ fontSize: 10 }} />}
                <Pie
                  data={data}
                  dataKey={pieKey}
                  nameKey="name"
                  outerRadius="72%"
                  label={chart.showLabels}
                >
                  {data.map((_, i) => (
                    <Cell key={i} fill={CHART_COLORS[i % CHART_COLORS.length]} />
                  ))}
                </Pie>
              </PieChart>
            )}
          </ResponsiveContainer>
        )}
      </div>

      {/* Bottom-right resize handle */}
      <div
        onPointerDown={startResize}
        onPointerMove={onResize}
        onPointerUp={endResize}
        title="Drag to resize chart"
        className="w-3.5 h-3.5 absolute right-0 bottom-0 cursor-nwse-resize"
        style={{
          background: 'linear-gradient(135deg, transparent 50%, rgba(100,116,139,0.5) 50%)',
        }}
      />
    </div>
  );
};
