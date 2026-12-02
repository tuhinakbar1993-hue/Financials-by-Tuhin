import React, { useState } from 'react';
import { Calendar, Plus, X, Check, History, TrendingUp } from 'lucide-react';

import { FinancialYearEndOption } from '../types/financial';
import { normalizeFinancialYearEnd } from '../services/financialEngine';

interface YearSelectorControlProps {
  selectedHistoricalYears: number[];
  selectedProjectedYears: number[];
  onToggleHistoricalYear: (year: number) => void;
  onToggleProjectedYear: (year: number) => void;
  onSetHistoricalYears: (years: number[]) => void;
  onSetProjectedYears: (years: number[]) => void;
  financialYearEnd?: FinancialYearEndOption | string;
  compact?: boolean;
}

export const YearSelectorControl: React.FC<YearSelectorControlProps> = ({
  selectedHistoricalYears,
  selectedProjectedYears,
  onToggleHistoricalYear,
  onToggleProjectedYear,
  onSetHistoricalYears,
  onSetProjectedYears,
  financialYearEnd = 'December 31',
  compact = false,
}) => {
  const activeFyEnd = normalizeFinancialYearEnd(financialYearEnd);
  const [customHistYear, setCustomHistYear] = useState<string>('');
  const [customProjYear, setCustomProjYear] = useState<string>('');

  const sortedHist = [...selectedHistoricalYears].sort((a, b) => a - b);
  const sortedProj = [...selectedProjectedYears].sort((a, b) => a - b);

  // Quick candidate historical years (2018-2026 union selected)
  const histCandidates = Array.from(
    new Set([2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025, 2026, ...sortedHist])
  )
    .filter(y => !sortedProj.includes(y))
    .sort((a, b) => a - b);

  const maxHist = sortedHist[sortedHist.length - 1] || 2025;

  // Quick candidate projected years (maxHist+1 through maxHist+15 union selected)
  const projCandidates = Array.from(
    new Set([
      ...Array.from({ length: 15 }, (_, i) => maxHist + 1 + i),
      ...sortedProj,
    ])
  )
    .filter(y => !sortedHist.includes(y))
    .sort((a, b) => a - b);

  const handleAddCustomHistorical = (e: React.FormEvent) => {
    e.preventDefault();
    const yr = Number(customHistYear.trim());
    if (!Number.isInteger(yr) || yr < 1990 || yr > 2100) return;
    if (!sortedHist.includes(yr) && !sortedProj.includes(yr)) {
      onToggleHistoricalYear(yr);
    }
    setCustomHistYear('');
  };

  const handleAddCustomProjected = (e: React.FormEvent) => {
    e.preventDefault();
    const yr = Number(customProjYear.trim());
    if (!Number.isInteger(yr) || yr < 1990 || yr > 2100) return;
    if (!sortedProj.includes(yr) && !sortedHist.includes(yr)) {
      onToggleProjectedYear(yr);
    }
    setCustomProjYear('');
  };

  return (
    <div className={`bg-white/92 backdrop-blur-md border border-slate-200 rounded-2xl ${compact ? 'p-3.5 space-y-3' : 'p-5 space-y-4'} shadow-sm`}>
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b border-slate-200 pb-2.5">
        <div className="flex items-center gap-2">
          <Calendar className="w-4 h-4 text-emerald-600" />
          <h3 className="text-xs sm:text-sm font-bold text-slate-900 tracking-tight">
            Flexible Year-by-Year Selection (Previous & Projected)
          </h3>
        </div>
        <div className="flex flex-wrap items-center gap-2 text-[11px] font-mono">
          <span className="text-slate-600 bg-slate-100 border border-slate-200 px-2 py-0.5 rounded">
            {activeFyEnd}: {activeFyEnd === 'June 30' ? '01.07.(Y-1) – 30.06.Y' : '01.01.Y – 31.12.Y'}
          </span>
          <span className="text-slate-600">
            Previous: <strong className="text-emerald-700">{sortedHist.length}Y</strong>
          </span>
          <span className="text-slate-300" aria-hidden="true">·</span>
          <span className="text-slate-600">
            Projected: <strong className="text-sky-700">{sortedProj.length}Y</strong>
          </span>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        {/* Previous (Historical) Years Individual Selector */}
        <div className="bg-slate-50/90 border border-slate-200 rounded-xl p-3.5 space-y-2.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-1.5 text-xs font-bold text-emerald-800">
              <History className="w-3.5 h-3.5" />
              <span>Previous Financial Years (Select Individually)</span>
            </div>
            <div className="flex items-center gap-1 text-[10px]">
              <button
                type="button"
                onClick={() => onSetHistoricalYears([2024, 2025].filter(y => !sortedProj.includes(y)))}
                className="px-1.5 py-0.5 rounded bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 transition-colors"
              >
                2Y
              </button>
              <button
                type="button"
                onClick={() => onSetHistoricalYears([2023, 2024, 2025].filter(y => !sortedProj.includes(y)))}
                className="px-1.5 py-0.5 rounded bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 transition-colors"
              >
                3Y
              </button>
              <button
                type="button"
                onClick={() => onSetHistoricalYears([2021, 2022, 2023, 2024, 2025].filter(y => !sortedProj.includes(y)))}
                className="px-1.5 py-0.5 rounded bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 transition-colors"
              >
                5Y
              </button>
            </div>
          </div>

          <div className="flex flex-wrap gap-1.5">
            {histCandidates.map(yr => {
              const isSelected = sortedHist.includes(yr);
              const isLastOne = isSelected && sortedHist.length === 1;
              return (
                <button
                  key={yr}
                  type="button"
                  disabled={isLastOne}
                  onClick={() => onToggleHistoricalYear(yr)}
                  title={isLastOne ? 'At least 1 previous year must remain selected' : `Click to ${isSelected ? 'deselect' : 'select'} ${yr}`}
                  className={`px-2 py-1 rounded-lg text-[11px] font-mono font-semibold transition-all flex items-center gap-1 border ${
                    isSelected
                      ? 'bg-emerald-600 text-white border-emerald-600 shadow-sm'
                      : 'bg-white text-slate-600 border-slate-200 hover:border-slate-300 hover:text-slate-900'
                  } ${isLastOne ? 'opacity-90 cursor-not-allowed' : 'cursor-pointer'}`}
                >
                  {isSelected && <Check className="w-2.5 h-2.5" />}
                  <span>{yr}</span>
                  {isSelected && !isLastOne && (
                    <X className="w-2.5 h-2.5 opacity-80 hover:opacity-100" />
                  )}
                </button>
              );
            })}
          </div>

          <form onSubmit={handleAddCustomHistorical} className="flex items-center gap-1.5 pt-1">
            <input
              type="number"
              min={1990}
              max={2100}
              placeholder="Add year (e.g. 2017)"
              value={customHistYear}
              onChange={e => setCustomHistYear(e.target.value)}
              className="w-36 bg-white border border-slate-300 rounded-lg px-2.5 py-1 text-[11px] font-mono text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-emerald-600"
            />
            <button
              type="submit"
              className="px-2.5 py-1 rounded-lg bg-white hover:bg-emerald-600 text-emerald-700 hover:text-white border border-emerald-200 text-[11px] font-semibold transition-colors flex items-center gap-1"
            >
              <Plus className="w-3 h-3" />
              Add Previous
            </button>
          </form>
        </div>

        {/* Projected Years Individual Selector */}
        <div className="bg-slate-50/90 border border-slate-200 rounded-xl p-3.5 space-y-2.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-1.5 text-xs font-bold text-sky-800">
              <TrendingUp className="w-3.5 h-3.5" />
              <span>Projected Financial Years (Select Individually)</span>
            </div>
            <div className="flex items-center gap-1 text-[10px]">
              {[3, 5, 10, 15].map(cnt => (
                <button
                  key={cnt}
                  type="button"
                  onClick={() => onSetProjectedYears(Array.from({ length: cnt }, (_, i) => maxHist + 1 + i))}
                  className="px-1.5 py-0.5 rounded bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 transition-colors"
                >
                  {cnt}Y
                </button>
              ))}
            </div>
          </div>

          <div className="flex flex-wrap gap-1.5">
            {projCandidates.map(yr => {
              const isSelected = sortedProj.includes(yr);
              const isLastOne = isSelected && sortedProj.length === 1;
              return (
                <button
                  key={yr}
                  type="button"
                  disabled={isLastOne}
                  onClick={() => onToggleProjectedYear(yr)}
                  title={isLastOne ? 'At least 1 projected year must remain selected' : `Click to ${isSelected ? 'deselect' : 'select'} ${yr}`}
                  className={`px-2 py-1 rounded-lg text-[11px] font-mono font-semibold transition-all flex items-center gap-1 border ${
                    isSelected
                      ? 'bg-sky-600 text-white border-sky-600 shadow-sm'
                      : 'bg-white text-slate-600 border-slate-200 hover:border-slate-300 hover:text-slate-900'
                  } ${isLastOne ? 'opacity-90 cursor-not-allowed' : 'cursor-pointer'}`}
                >
                  {isSelected && <Check className="w-2.5 h-2.5" />}
                  <span>{yr}</span>
                  {isSelected && !isLastOne && (
                    <X className="w-2.5 h-2.5 opacity-80 hover:opacity-100" />
                  )}
                </button>
              );
            })}
          </div>

          <form onSubmit={handleAddCustomProjected} className="flex items-center gap-1.5 pt-1">
            <input
              type="number"
              min={1990}
              max={2100}
              placeholder="Add year (e.g. 2042)"
              value={customProjYear}
              onChange={e => setCustomProjYear(e.target.value)}
              className="w-36 bg-white border border-slate-300 rounded-lg px-2.5 py-1 text-[11px] font-mono text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-sky-600"
            />
            <button
              type="submit"
              className="px-2.5 py-1 rounded-lg bg-white hover:bg-sky-600 text-sky-700 hover:text-white border border-sky-200 text-[11px] font-semibold transition-colors flex items-center gap-1"
            >
              <Plus className="w-3 h-3" />
              Add Projected
            </button>
          </form>
        </div>
      </div>
    </div>
  );
};
