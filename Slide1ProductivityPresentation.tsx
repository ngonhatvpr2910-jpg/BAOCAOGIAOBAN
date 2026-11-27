import React, { useState, useEffect, useMemo } from 'react';
import { Slide1NSLDData, SlideBarItem } from './types';
import { PowerPointBarChart } from './PowerPointBarChart';
import { 
  ChevronLeft, 
  ChevronRight, 
  RotateCcw, 
  Activity, 
  Edit3, 
  Plus, 
  Calendar,
  Layers,
  Sparkles,
  ChevronDown
} from 'lucide-react';
import { getCurrentOperationalPeriod } from './executiveSummaryService';

interface Slide1ProductivityPresentationProps {
  data: Slide1NSLDData;
  isFullscreen?: boolean;
  onOpenEditor?: () => void;
  onAddWeek?: (weekLabel: string) => void;
  selectedWeekNum?: number;
  onSelectWeekNum?: (weekNum: number) => void;
  selectedMonth?: string;
  onSelectMonth?: (month: string) => void;
  timeFrame?: 'week' | 'month';
  onTimeFrameChange?: (timeFrame: 'week' | 'month') => void;
}

export const Slide1ProductivityPresentation: React.FC<Slide1ProductivityPresentationProps> = ({
  data,
  isFullscreen = false,
  onOpenEditor,
  onAddWeek,
  selectedWeekNum: propSelectedWeekNum,
  onSelectWeekNum,
  selectedMonth: propSelectedMonth,
  onSelectMonth,
  timeFrame: propTimeFrame,
  onTimeFrameChange,
}) => {
  const [cutoffVersion, setCutoffVersion] = useState(0);
  useEffect(() => {
    const onUpdated = () => setCutoffVersion(v => v + 1);
    window.addEventListener('production-data-updated', onUpdated);
    window.addEventListener('storage', onUpdated);
    return () => {
      window.removeEventListener('production-data-updated', onUpdated);
      window.removeEventListener('storage', onUpdated);
    };
  }, []);

  // Tuần hiện tại tự động cập nhật theo ngày thực tế & cấu hình ngày chốt tuần
  const operationalCurrentWeek = useMemo(() => getCurrentOperationalPeriod().weekNum, [cutoffVersion]);

  // Selected week for highlighting and focus (defaults to Tuần hiện tại)
  const [internalSelectedWeekNum, setInternalSelectedWeekNum] = useState<number>(
    propSelectedWeekNum || operationalCurrentWeek
  );

  const selectedWeekNum = propSelectedWeekNum !== undefined ? propSelectedWeekNum : internalSelectedWeekNum;

  // Slider state for Week view - configurable window
  const [weeksToShow, setWeeksToShow] = useState<number>(4);
  const totalWeeks = data.pxlr.weekly.length;
  const maxStartIndex = Math.max(0, totalWeeks - weeksToShow);

  const [weekStartIndex, setWeekStartIndex] = useState<number>(() => {
    const idxCur = data.pxlr.weekly.findIndex(w => {
      const m = w.label.match(/\d+/);
      return m && parseInt(m[0], 10) === operationalCurrentWeek;
    });
    const targetIdx = idxCur >= 0 ? idxCur : totalWeeks - 1;
    return Math.max(0, Math.min(maxStartIndex, targetIdx - 3));
  });

  const currentWeekNum = operationalCurrentWeek;

  // Find index of the active week or nearest (prioritizes selectedWeekNum, then operationalCurrentWeek)
  const currentWeekIndex = useMemo(() => {
    const target = selectedWeekNum || currentWeekNum;
    const idx = data.pxlr.weekly.findIndex(w => {
      const match = w.label.match(/\d+/);
      return match && parseInt(match[0], 10) === target;
    });
    if (idx >= 0) return idx;
    const idxCur = data.pxlr.weekly.findIndex(w => {
      const match = w.label.match(/\d+/);
      return match && parseInt(match[0], 10) === operationalCurrentWeek;
    });
    return idxCur >= 0 ? idxCur : Math.max(0, totalWeeks - 1);
  }, [data.pxlr.weekly, selectedWeekNum, currentWeekNum, operationalCurrentWeek, totalWeeks]);

  // Synchronize internal state when propSelectedWeekNum changes
  useEffect(() => {
    if (propSelectedWeekNum !== undefined) {
      setInternalSelectedWeekNum(propSelectedWeekNum);
      const idx = data.pxlr.weekly.findIndex(w => {
        const match = w.label.match(/\d+/);
        return match && parseInt(match[0], 10) === propSelectedWeekNum;
      });
      if (idx >= 0) {
        const target = Math.max(0, Math.min(maxStartIndex, idx - weeksToShow + 1));
        setWeekStartIndex(target);
      }
    }
  }, [propSelectedWeekNum, data.pxlr.weekly, maxStartIndex, weeksToShow]);

  // Initialize slider to position active week prominently in view
  useEffect(() => {
    if (totalWeeks > weeksToShow) {
      const target = Math.max(0, Math.min(maxStartIndex, currentWeekIndex - weeksToShow + 1));
      setWeekStartIndex(target);
    } else {
      setWeekStartIndex(0);
    }
  }, [totalWeeks, weeksToShow, currentWeekIndex, maxStartIndex]);

  // Jump to latest weeks
  const jumpToLatest = () => {
    setWeekStartIndex(maxStartIndex);
  };

  // Jump to a specific week by number and highlight it
  const jumpToWeekNum = (targetWeekNum: number) => {
    setInternalSelectedWeekNum(targetWeekNum);
    onSelectWeekNum?.(targetWeekNum);
    onTimeFrameChange?.('week');
    const idx = data.pxlr.weekly.findIndex(w => {
      const match = w.label.match(/\d+/);
      return match && parseInt(match[0], 10) === targetWeekNum;
    });
    if (idx >= 0) {
      const target = Math.max(0, Math.min(maxStartIndex, idx - weeksToShow + 1));
      setWeekStartIndex(target);
    }
  };

  // Jump to current operational week
  const jumpToCurrentWeek = () => {
    jumpToWeekNum(operationalCurrentWeek);
  };

  // Add next week
  const handleAddNewWeek = () => {
    const lastItem = data.pxlr.weekly[data.pxlr.weekly.length - 1];
    let nextNum = 41;
    if (lastItem) {
      const match = lastItem.label.match(/\d+/);
      if (match) nextNum = parseInt(match[0], 10) + 1;
    }
    const newLabel = `Tuần ${nextNum}`;
    if (onAddWeek) {
      onAddWeek(newLabel);
    }
  };

  // Sliced data for charts with highlighted week
  const slicedWeekly = (items: SlideBarItem[]) => {
    return items.slice(weekStartIndex, weekStartIndex + weeksToShow).map(item => {
      const match = item.label.match(/\d+/);
      const isMatch = match ? parseInt(match[0], 10) === selectedWeekNum : false;
      return {
        ...item,
        isHighlighted: isMatch || (selectedWeekNum === 41 && item.label.includes('41')),
      };
    });
  };

  // Display only 5 most recent months (5 tháng gần nhất) to keep chart bars and labels spacious and clear
  const filterActiveMonthly = (items: SlideBarItem[]) => {
    const active = items.filter(m => {
      const num = parseInt(m.label.replace(/\D/g, ''), 10) || 0;
      if (num > 11 && (Number(m.value) || 0) <= 0) return false;
      return true;
    });
    return active.slice(-5);
  };

  // Week range labels for display
  const startWeekLabel = data.pxlr.weekly[weekStartIndex]?.label || '';
  const endWeekLabel = data.pxlr.weekly[Math.min(totalWeeks - 1, weekStartIndex + weeksToShow - 1)]?.label || '';
  const startWeekCode = startWeekLabel.replace('Tuần ', 'W');
  const endWeekCode = endWeekLabel.replace('Tuần ', 'W');

  return (
    <div 
      className={`bg-white shadow-xl transition-all duration-300 flex flex-col justify-between ${
        isFullscreen 
          ? 'w-full h-full max-w-[calc(95vh*16/9)] max-h-[95vh] aspect-[16/9] border-0 rounded-none mx-auto' 
          : 'w-full border border-slate-300 rounded-lg overflow-hidden'
      }`}
      style={{ minHeight: isFullscreen ? 'auto' : '680px' }}
    >
      {/* SLIDE TOP BANNER: Red Box + Dark Teal Header */}
      <div className="w-full flex items-stretch h-10 sm:h-12 border-b border-teal-900 select-none">
        {/* Left Red Square Block */}
        <div className="w-10 sm:w-16 bg-[#cc0000] flex-shrink-0" />

        {/* Dark Teal / Cyan Banner */}
        <div className="flex-1 bg-[#006064] flex items-center justify-between px-4 sm:px-6">
          <h1 className="text-white font-bold text-base sm:text-lg md:text-xl tracking-wider uppercase font-['Times_New_Roman',Times,serif] truncate">
            {data.title || 'BÁO CÁO SẢN XUẤT DCLR'} ({startWeekCode} ➜ {endWeekCode})
          </h1>

          {/* Quick Edit button in Banner */}
          {!isFullscreen && onOpenEditor && (
            <button
              onClick={onOpenEditor}
              className="ml-3 p-1.5 sm:px-3 sm:py-1.5 bg-white/10 hover:bg-white/20 active:bg-white/30 text-white rounded-lg transition-all text-xs font-bold flex items-center gap-1.5 cursor-pointer shrink-0"
              title="Chỉnh sửa số liệu Slide 1"
            >
              <Edit3 className="w-4 h-4" />
              <span className="hidden sm:inline">Chỉnh Sửa Slide 1</span>
            </button>
          )}
        </div>
      </div>

      {/* SLIDE BODY */}
      <div className="p-3 sm:p-5 flex-1 flex flex-col justify-between space-y-3 font-['Times_New_Roman',Times,serif]">
        
        {/* SUBHEADER PILL & COMPREHENSIVE WEEK NAVIGATION TOOLBAR */}
        <div className="flex flex-col gap-2.5 bg-slate-50/70 p-2.5 rounded-xl border border-slate-200/80 shadow-xs">
          
          {/* Top Row: Subheader Pill + Quick Month & Range Presets */}
          <div className="flex flex-wrap items-center justify-between gap-2">
            
            {/* SUBHEADER PILL: "2 Năng Suất" */}
            <div className="bg-white border border-slate-300 rounded-lg px-3.5 py-1.5 flex items-center gap-2.5 shadow-2xs shrink-0">
              <span className="text-[#0284c7] font-black text-xl sm:text-2xl leading-none font-['Times_New_Roman',Times,serif]">
                2
              </span>
              <span className="text-slate-900 font-bold text-base sm:text-lg tracking-tight font-['Times_New_Roman',Times,serif]">
                {data.subTitle || 'Năng Suất'}
              </span>
            </div>

            {/* Quick Month & Quarter Presets */}
            <div className="flex flex-wrap items-center gap-1.5 font-sans">
              <span className="text-[11px] font-bold text-slate-500 uppercase mr-0.5 hidden md:inline">
                Chuyển nhanh:
              </span>

              {/* Prominent dedicated Current Week (Hiện Tại) button */}
              <button
                type="button"
                onClick={jumpToCurrentWeek}
                className={`px-3 py-1 rounded-lg text-xs font-black transition-all cursor-pointer flex items-center gap-1.5 shadow-xs ${
                  selectedWeekNum === operationalCurrentWeek
                    ? 'bg-emerald-600 text-white ring-2 ring-emerald-300'
                    : 'bg-emerald-50 border border-emerald-400 text-emerald-800 hover:bg-emerald-100'
                }`}
                title={`Xem ngay Tuần ${operationalCurrentWeek} (Tuần hiện tại)`}
              >
                <Sparkles className="w-3.5 h-3.5 text-amber-300 fill-amber-300" />
                <span>Tuần {operationalCurrentWeek} (Hiện Tại)</span>
              </button>

              {/* Direct week pills for recent 10 weeks ending at current week */}
              <div className="flex items-center gap-0.5 bg-white border border-slate-300 rounded-lg p-0.5">
                <span className="text-[10px] font-bold text-slate-400 px-1 hidden xl:inline">Tuần:</span>
                {Array.from({ length: 10 }, (_, idx) => Math.max(36, operationalCurrentWeek - 9) + idx).map(wNum => {
                  const isSelected = selectedWeekNum === wNum;
                  const isCurrent = wNum === operationalCurrentWeek;
                  return (
                    <button
                      key={`w-pill-${wNum}`}
                      type="button"
                      onClick={() => jumpToWeekNum(wNum)}
                      className={`px-1.5 sm:px-2 py-0.5 rounded text-xs font-bold transition-all cursor-pointer flex items-center gap-0.5 ${
                        isSelected
                          ? isCurrent
                            ? 'bg-emerald-600 text-white font-black shadow-2xs ring-1 ring-emerald-400'
                            : 'bg-teal-700 text-white font-black shadow-2xs'
                          : isCurrent
                            ? 'bg-emerald-100 text-emerald-900 border border-emerald-300 hover:bg-emerald-200 font-black'
                            : 'text-slate-700 hover:bg-slate-100'
                      }`}
                      title={`Xem Tuần ${wNum} ${isCurrent ? '(Hiện tại)' : ''}`}
                    >
                      <span>W{wNum}</span>
                      {isCurrent && <span className="w-1.5 h-1.5 rounded-full bg-amber-400 animate-pulse" />}
                    </button>
                  );
                })}
              </div>

              {/* Month Presets */}
              <button
                type="button"
                onClick={() => {
                  onSelectMonth?.('Tháng 9');
                  onTimeFrameChange?.('month');
                  jumpToWeekNum(37);
                }}
                className={`px-2 py-1 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                  (propTimeFrame === 'month' && propSelectedMonth === 'Tháng 9') || (propTimeFrame !== 'month' && selectedWeekNum >= 36 && selectedWeekNum <= 40)
                    ? 'bg-teal-700 text-white shadow-2xs font-black'
                    : 'bg-white border border-slate-300 text-slate-700 hover:bg-slate-100'
                }`}
              >
                Tháng 9 (W36-40)
              </button>

              <button
                type="button"
                onClick={() => {
                  onSelectMonth?.('Tháng 10');
                  onTimeFrameChange?.('month');
                  jumpToWeekNum(41);
                }}
                className={`px-2 py-1 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                  (propTimeFrame === 'month' && propSelectedMonth === 'Tháng 10') || (propTimeFrame !== 'month' && selectedWeekNum >= 41 && selectedWeekNum <= 44)
                    ? 'bg-teal-700 text-white shadow-2xs font-black'
                    : 'bg-white border border-slate-300 text-slate-700 hover:bg-slate-100'
                }`}
              >
                Tháng 10 (W41-44)
              </button>

              <button
                type="button"
                onClick={() => {
                  onSelectMonth?.('Tháng 11');
                  onTimeFrameChange?.('month');
                  jumpToWeekNum(operationalCurrentWeek >= 45 && operationalCurrentWeek <= 48 ? operationalCurrentWeek : 45);
                }}
                className={`px-2 py-1 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                  (propTimeFrame === 'month' && propSelectedMonth === 'Tháng 11') || (propTimeFrame !== 'month' && selectedWeekNum >= 45 && selectedWeekNum <= 48)
                    ? 'bg-teal-700 text-white shadow-2xs font-black'
                    : 'bg-white border border-slate-300 text-slate-700 hover:bg-slate-100'
                }`}
              >
                Tháng 11 (W45-48)
              </button>

              <button
                type="button"
                onClick={() => {
                  onSelectMonth?.('Tháng 12');
                  onTimeFrameChange?.('month');
                  jumpToWeekNum(operationalCurrentWeek >= 49 ? operationalCurrentWeek : 49);
                }}
                className={`px-2 py-1 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                  (propTimeFrame === 'month' && propSelectedMonth === 'Tháng 12') || (propTimeFrame !== 'month' && selectedWeekNum >= 49)
                    ? 'bg-teal-700 text-white shadow-2xs font-black'
                    : 'bg-white border border-slate-300 text-slate-700 hover:bg-slate-100'
                }`}
              >
                Tháng 12 (W49-53)
              </button>

              {/* Number of weeks selector (3, 4, 5, 6) */}
              <div className="flex items-center gap-1 bg-white border border-slate-300 rounded-lg p-0.5 ml-1">
                <span className="text-[10px] font-bold text-slate-400 px-1">Hiển thị:</span>
                {[3, 4, 5, 6].map(num => (
                  <button
                    key={num}
                    type="button"
                    onClick={() => setWeeksToShow(num)}
                    className={`px-1.5 py-0.5 rounded text-[10px] font-black transition-all cursor-pointer ${
                      weeksToShow === num 
                        ? 'bg-teal-700 text-white' 
                        : 'text-slate-600 hover:bg-slate-100'
                    }`}
                  >
                    {num} tuần
                  </button>
                ))}
              </div>

              {/* Add next week button */}
              {onAddWeek && (
                <button
                  type="button"
                  onClick={handleAddNewWeek}
                  className="px-2 py-1 rounded-lg text-xs font-bold bg-emerald-600 hover:bg-emerald-700 text-white transition-all cursor-pointer flex items-center gap-1 shadow-2xs ml-1"
                  title="Thêm tuần tiếp theo vào danh sách"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>Thêm Tuần</span>
                </button>
              )}
            </div>
          </div>

          {/* Bottom Row: Slider & Navigation Controls */}
          {totalWeeks > 1 && (
            <div className="bg-white border border-slate-300 rounded-xl px-3 py-2 flex items-center gap-3 shadow-xs font-sans">
              
              {/* Previous / Next buttons */}
              <div className="flex items-center gap-1 shrink-0">
                <button
                  onClick={() => setWeekStartIndex(Math.max(0, weekStartIndex - 1))}
                  disabled={weekStartIndex === 0}
                  className="p-1.5 rounded-lg bg-slate-50 border border-slate-200 hover:bg-white hover:border-teal-500 disabled:opacity-30 disabled:cursor-not-allowed transition-all shadow-2xs group cursor-pointer"
                  title="Lùi 1 tuần"
                >
                  <ChevronLeft className="w-5 h-5 text-teal-700 group-hover:scale-110 transition-transform" />
                </button>
                <button
                  onClick={() => setWeekStartIndex(Math.min(maxStartIndex, weekStartIndex + 1))}
                  disabled={weekStartIndex >= maxStartIndex}
                  className="p-1.5 rounded-lg bg-slate-50 border border-slate-200 hover:bg-white hover:border-teal-500 disabled:opacity-30 disabled:cursor-not-allowed transition-all shadow-2xs group cursor-pointer"
                  title="Tiến 1 tuần"
                >
                  <ChevronRight className="w-5 h-5 text-teal-700 group-hover:scale-110 transition-transform" />
                </button>
              </div>

              {/* Slider & Label */}
              <div className="flex-1 flex flex-col gap-1">
                <div className="flex items-center justify-between px-1">
                  <span className="text-[11px] font-extrabold text-slate-500 uppercase">
                    {data.pxlr.weekly[0]?.label}
                  </span>
                  
                  {/* Status Badge */}
                  <div className="flex items-center gap-2 bg-teal-600 px-3 py-0.5 rounded-full border border-teal-700 shadow-xs flex-wrap">
                    <Activity className="w-3 h-3 text-teal-50 animate-pulse" />
                    <span className="text-[11px] font-black text-white uppercase tracking-wider">
                      ĐANG XEM {startWeekLabel} ➜ {endWeekLabel}
                    </span>
                    {data.pxlr.weekly.slice(weekStartIndex, weekStartIndex + weeksToShow).some(w => {
                      const m = w.label.match(/\d+/);
                      return m && parseInt(m[0], 10) === operationalCurrentWeek;
                    }) && (
                      <span className="ml-1 px-1.5 py-0.2 bg-emerald-300 text-emerald-950 text-[10px] font-black rounded-full shadow-2xs">
                        Có Tuần {operationalCurrentWeek} (Hiện tại)
                      </span>
                    )}
                  </div>

                  <span className="text-[11px] font-extrabold text-slate-500 uppercase text-right">
                    {data.pxlr.weekly[totalWeeks - 1]?.label}
                  </span>
                </div>

                <div className="relative flex items-center">
                  <input
                    type="range"
                    min="0"
                    max={maxStartIndex}
                    value={weekStartIndex}
                    onChange={(e) => setWeekStartIndex(parseInt(e.target.value))}
                    className="w-full h-2 bg-slate-200 rounded-lg appearance-none cursor-pointer accent-teal-600 hover:accent-teal-700 transition-colors"
                  />
                </div>
              </div>

              {/* Quick Jump Dropdown */}
              <div className="relative shrink-0 flex items-center gap-1.5">
                <label className="text-[11px] font-bold text-slate-500 hidden sm:inline">Từ:</label>
                <select
                  value={weekStartIndex}
                  onChange={(e) => setWeekStartIndex(parseInt(e.target.value, 10))}
                  className="bg-slate-50 border border-slate-300 rounded-lg px-2 py-1 text-xs font-bold text-slate-800 cursor-pointer focus:outline-none focus:ring-1 focus:ring-teal-500"
                >
                  {data.pxlr.weekly.map((w, idx) => {
                    if (idx > maxStartIndex) return null;
                    const wMatch = w.label.match(/\d+/);
                    const isCur = wMatch && parseInt(wMatch[0], 10) === operationalCurrentWeek;
                    return (
                      <option key={w.id} value={idx}>
                        {w.label} {isCur ? '(Hiện tại)' : ''}
                      </option>
                    );
                  })}
                </select>

                <button
                  onClick={jumpToLatest}
                  className="px-2.5 py-1 rounded-lg bg-teal-700 text-white text-[11px] font-black hover:bg-teal-800 transition-all shrink-0 flex items-center gap-1 shadow-xs cursor-pointer"
                  title="Xem các tuần mới nhất"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span className="hidden md:inline">MỚI NHẤT</span>
                </button>
              </div>

            </div>
          )}
        </div>

        {/* 3 COLUMNS OF CHARTS */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-3 sm:gap-4 flex-1 items-stretch">
          
          {/* ================= COLUMN 1: NSLĐ THÁNG PXLR ================= */}
          <div className="flex flex-col justify-between space-y-2.5">
            {/* Top Chart: Weekly PXLR */}
            <div className="flex-1 flex flex-col">
              <PowerPointBarChart
                items={slicedWeekly(data.pxlr.weekly)}
                height={160}
                maxScaleCustom={140}
                highlightWeek={propTimeFrame === 'week' ? `W${selectedWeekNum}` : undefined}
                onSelectBar={(label) => {
                  const match = label.match(/\d+/);
                  if (match) jumpToWeekNum(parseInt(match[0], 10));
                }}
              />
            </div>

            {/* Bottom Chart: Monthly PXLR (with Legend) */}
            <div className="flex-1 flex flex-col">
              <PowerPointBarChart
                items={filterActiveMonthly(data.pxlr.monthly)}
                showLegend={true}
                legendLabel="NSLĐ (%)"
                height={175}
                maxScaleCustom={155}
                highlightWeek={propTimeFrame === 'month' ? propSelectedMonth : undefined}
                onSelectBar={(label) => {
                  onSelectMonth?.(label);
                  onTimeFrameChange?.('month');
                }}
              />
            </div>

            {/* Bottom Section Label Pill */}
            <div className="pt-0.5 flex justify-center">
              <div className="w-4/5 py-1 px-3 bg-white border border-[#0284c7]/40 rounded-xl text-center shadow-2xs">
                <span className="font-extrabold text-xs sm:text-sm text-slate-800 uppercase tracking-wide">
                  NSLĐ THÁNG PXLR
                </span>
              </div>
            </div>
          </div>

          {/* ================= COLUMN 2: NSLĐ THÁNG RO ================= */}
          <div className="flex flex-col justify-between space-y-2.5">
            {/* Top Chart: Weekly RO */}
            <div className="flex-1 flex flex-col">
              <PowerPointBarChart
                items={slicedWeekly(data.ro.weekly)}
                height={160}
                maxScaleCustom={140}
                highlightWeek={propTimeFrame === 'week' ? `W${selectedWeekNum}` : undefined}
                onSelectBar={(label) => {
                  const match = label.match(/\d+/);
                  if (match) jumpToWeekNum(parseInt(match[0], 10));
                }}
              />
            </div>

            {/* Bottom Chart: Monthly RO */}
            <div className="flex-1 flex flex-col">
              <PowerPointBarChart
                items={filterActiveMonthly(data.ro.monthly)}
                height={175}
                maxScaleCustom={155}
                highlightWeek={propTimeFrame === 'month' ? propSelectedMonth : undefined}
                onSelectBar={(label) => {
                  onSelectMonth?.(label);
                  onTimeFrameChange?.('month');
                }}
              />
            </div>

            {/* Bottom Section Label Pill */}
            <div className="pt-0.5 flex justify-center">
              <div className="w-4/5 py-1 px-3 bg-white border border-[#0284c7]/40 rounded-xl text-center shadow-2xs">
                <span className="font-extrabold text-xs sm:text-sm text-slate-800 uppercase tracking-wide">
                  NSLĐ THÁNG RO
                </span>
              </div>
            </div>
          </div>

          {/* ================= COLUMN 3: NSLĐ THÁNG BẾP GA ================= */}
          <div className="flex flex-col justify-between space-y-2.5">
            {/* Top Chart: Weekly Bếp Ga */}
            <div className="flex-1 flex flex-col">
              <PowerPointBarChart
                items={slicedWeekly(data.bg.weekly)}
                height={160}
                maxScaleCustom={140}
                highlightWeek={propTimeFrame === 'week' ? `W${selectedWeekNum}` : undefined}
                onSelectBar={(label) => {
                  const match = label.match(/\d+/);
                  if (match) jumpToWeekNum(parseInt(match[0], 10));
                }}
              />
            </div>

            {/* Bottom Chart: Monthly Bếp Ga */}
            <div className="flex-1 flex flex-col">
              <PowerPointBarChart
                items={filterActiveMonthly(data.bg.monthly)}
                height={175}
                maxScaleCustom={155}
                highlightWeek={propTimeFrame === 'month' ? propSelectedMonth : undefined}
                onSelectBar={(label) => {
                  onSelectMonth?.(label);
                  onTimeFrameChange?.('month');
                }}
              />
            </div>

            {/* Bottom Section Label Pill */}
            <div className="pt-0.5 flex justify-center">
              <div className="w-4/5 py-1 px-3 bg-white border border-[#0284c7]/40 rounded-xl text-center shadow-2xs">
                <span className="font-extrabold text-xs sm:text-sm text-slate-800 uppercase tracking-wide">
                  NSLĐ THÁNG BẾP GA
                </span>
              </div>
            </div>
          </div>

        </div>

        {/* SLIDE FOOTER */}
        <div className="pt-1.5 border-t border-slate-200 flex items-center justify-between text-xs sm:text-sm text-slate-500 select-none">
          <span className="font-sans font-bold">Phân Xưởng Lắp Ráp - Báo Cáo Giao Ban Tuần & Tháng</span>
          <span className="font-sans font-bold text-slate-600">Font chữ chuẩn Times New Roman • Slide 1</span>
        </div>
      </div>
    </div>
  );
};
