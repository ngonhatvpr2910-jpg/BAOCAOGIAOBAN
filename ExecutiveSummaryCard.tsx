import React, { useState, useMemo, useEffect, useRef } from 'react';
import { useProduction } from './ProductionContext';
import { StorageService } from './storage';
import { 
  getExecutiveSummaryData, 
  AVAILABLE_WEEKS, 
  AVAILABLE_MONTHS,
  getWeeksForMonth,
  getMonthForWeek,
  getCurrentOperationalPeriod,
} from './executiveSummaryService';
import { GlobalNormsEditorModal } from './GlobalNormsEditorModal';
import { 
  BarChart3, 
  Target, 
  CheckCircle2, 
  AlertTriangle, 
  AlertCircle, 
  TrendingUp, 
  TrendingDown, 
  ShieldCheck, 
  Table, 
  HelpCircle,
  Sparkles,
  Calendar,
  Layers,
  ArrowRight,
  Edit3,
  ChevronLeft,
  ChevronRight,
  Zap,
  Clock
} from 'lucide-react';

import { Slide1NSLDData, Slide2QualityData, SlideDefectCostData } from './types';

interface ExecutiveSummaryCardProps {
  isSlideView?: boolean;
  isFullscreen?: boolean;
  selectedWeek?: string;
  selectedMonth?: string;
  timeFrame?: 'day' | 'week' | 'month';
  onWeekChange?: (week: string) => void;
  onMonthChange?: (month: string) => void;
  onTimeFrameChange?: (timeFrame: 'day' | 'week' | 'month') => void;
  slide1NSLDData?: Slide1NSLDData;
  slide2QualityData?: Slide2QualityData;
  slide3DefectCostData?: SlideDefectCostData;
}

export const ExecutiveSummaryCard: React.FC<ExecutiveSummaryCardProps> = ({
  isSlideView = false,
  isFullscreen = false,
  selectedWeek: propSelectedWeek,
  selectedMonth: propSelectedMonth,
  timeFrame: propTimeFrame,
  onWeekChange,
  onMonthChange,
  onTimeFrameChange,
  slide1NSLDData,
  slide2QualityData,
  slide3DefectCostData,
}) => {
  const [viewMode, setViewMode] = useState<'cards' | 'table'>('cards');
  const [internalTimeFrame, setInternalTimeFrame] = useState<'day' | 'week' | 'month'>('week');
  const [isNormsEditorOpen, setIsNormsEditorOpen] = useState(false);
  const [localVersion, setLocalVersion] = useState(0);

  // Tự động lắng nghe các sự kiện cập nhật dữ liệu để đồng bộ tức thời
  useEffect(() => {
    const handleUpdate = () => {
      queueMicrotask(() => {
        setLocalVersion(v => v + 1);
      });
    };
    window.addEventListener('production-data-updated', handleUpdate);
    window.addEventListener('storage', handleUpdate);
    return () => {
      window.removeEventListener('production-data-updated', handleUpdate);
      window.removeEventListener('storage', handleUpdate);
    };
  }, []);

  const { selectedDate, setSelectedDate, monthlyHistory, slide2Quality, slide3DefectCost, dataVersion, globalNorms } = useProduction();

  const activeSlide2 = useMemo(() => {
    return slide2QualityData || slide2Quality || StorageService.getSlide2Quality();
  }, [slide2QualityData, slide2Quality, localVersion, dataVersion]);

  // Đọc dữ liệu chi phí hư hỏng thực tế từ props, context hoặc Storage
  const defectCostData = useMemo(() => {
    return slide3DefectCostData || slide3DefectCost || StorageService.getSlide3DefectCost();
  }, [slide3DefectCostData, slide3DefectCost, dataVersion, localVersion]);

  const slide1Data = useMemo(() => {
    return slide1NSLDData || StorageService.getSlide1NSLD();
  }, [dataVersion, slide1NSLDData, localVersion]);

  const currentPeriod = useMemo(() => getCurrentOperationalPeriod(), [localVersion, dataVersion]);
  const CURRENT_OPERATIONAL_WEEK = currentPeriod.weekKey;
  const CURRENT_OPERATIONAL_MONTH = currentPeriod.monthLabel;

  const dynamicAvailableWeeks = useMemo(() => {
    const fromData = new Set<string>();
    if (slide1Data) {
      slide1Data.pxlr.weekly.forEach(i => {
        const label = i.label.replace('Tuần ', 'W');
        fromData.add(label);
      });
    }
    AVAILABLE_WEEKS.forEach(w => fromData.add(w));
    if (CURRENT_OPERATIONAL_WEEK) fromData.add(CURRENT_OPERATIONAL_WEEK);
    return Array.from(fromData).sort((a, b) => {
      const nA = parseInt(a.replace(/\D/g, ''), 10);
      const nB = parseInt(b.replace(/\D/g, ''), 10);
      return nA - nB;
    });
  }, [slide1Data, CURRENT_OPERATIONAL_WEEK]);

  const dynamicAvailableMonths = useMemo(() => {
    const fromData = new Set<string>();
    if (slide1Data) {
      slide1Data.pxlr.monthly.forEach(i => fromData.add(i.label));
    }
    AVAILABLE_MONTHS.forEach(m => fromData.add(m));
    if (CURRENT_OPERATIONAL_MONTH) fromData.add(CURRENT_OPERATIONAL_MONTH);
    return Array.from(fromData).sort((a, b) => {
      const nA = parseInt(a.replace(/\D/g, ''), 10);
      const nB = parseInt(b.replace(/\D/g, ''), 10);
      return nA - nB;
    });
  }, [slide1Data, CURRENT_OPERATIONAL_MONTH]);

  // Tự động lấy Tuần hiện tại & Tháng hiện tại theo ngày thực tế và cấu hình chốt tuần
  const [internalSelectedWeek, setInternalSelectedWeek] = useState<string>(() => getCurrentOperationalPeriod().weekKey);
  const [internalSelectedMonth, setInternalSelectedMonth] = useState<string>(() => getCurrentOperationalPeriod().monthLabel);
  const prevOperationalWeekRef = useRef<string>(CURRENT_OPERATIONAL_WEEK);

  // Nếu cấu hình tuần (Chốt Ngày Tuần) thay đổi và đang xem tuần hiện tại cũ, tự động cập nhật sang tuần hiện tại mới
  useEffect(() => {
    if (prevOperationalWeekRef.current !== CURRENT_OPERATIONAL_WEEK) {
      if (!propSelectedWeek && internalSelectedWeek === prevOperationalWeekRef.current) {
        setInternalSelectedWeek(CURRENT_OPERATIONAL_WEEK);
        setInternalSelectedMonth(CURRENT_OPERATIONAL_MONTH);
      }
      prevOperationalWeekRef.current = CURRENT_OPERATIONAL_WEEK;
    }
  }, [CURRENT_OPERATIONAL_WEEK, CURRENT_OPERATIONAL_MONTH, propSelectedWeek, internalSelectedWeek]);

  // Luôn đồng bộ internal state với props khi được điều khiển từ bên ngoài (PowerPoint slides hoặc tab khác)
  useEffect(() => {
    if (propSelectedWeek && propSelectedWeek !== internalSelectedWeek) {
      setInternalSelectedWeek(propSelectedWeek);
    }
  }, [propSelectedWeek, internalSelectedWeek]);

  useEffect(() => {
    if (propSelectedMonth && propSelectedMonth !== internalSelectedMonth) {
      setInternalSelectedMonth(propSelectedMonth);
    }
  }, [propSelectedMonth, internalSelectedMonth]);

  useEffect(() => {
    if (propTimeFrame && propTimeFrame !== internalTimeFrame) {
      setInternalTimeFrame(propTimeFrame);
    }
  }, [propTimeFrame, internalTimeFrame]);

  const selectedWeek = propSelectedWeek || internalSelectedWeek;
  const selectedMonth = propSelectedMonth || internalSelectedMonth;
  const timeFrame = propTimeFrame || internalTimeFrame;

  const [showAllWeeks, setShowAllWeeks] = useState<boolean>(false);

  const handleSelectWeek = (w: string) => {
    setInternalSelectedWeek(w);
    const m = getMonthForWeek(w);
    setInternalSelectedMonth(m);
    onWeekChange?.(w);
    onMonthChange?.(m);
  };

  const handleSelectMonth = (m: string) => {
    setInternalSelectedMonth(m);
    const weeksInMonth = getWeeksForMonth(m);
    if (!weeksInMonth.includes(selectedWeek)) {
      const repWeek = weeksInMonth[0] || CURRENT_OPERATIONAL_WEEK;
      setInternalSelectedWeek(repWeek);
      onWeekChange?.(repWeek);
    }
    onMonthChange?.(m);
  };

  const handleSelectTimeFrame = (tf: 'day' | 'week' | 'month') => {
    setInternalTimeFrame(tf);
    if (tf === 'month') {
      const m = getMonthForWeek(selectedWeek);
      setInternalSelectedMonth(m);
      onMonthChange?.(m);
    } else if (tf === 'week') {
      const weeksInMonth = getWeeksForMonth(selectedMonth);
      if (!weeksInMonth.includes(selectedWeek)) {
        const repWeek = weeksInMonth.includes(CURRENT_OPERATIONAL_WEEK)
          ? CURRENT_OPERATIONAL_WEEK
          : (weeksInMonth[0] || CURRENT_OPERATIONAL_WEEK);
        setInternalSelectedWeek(repWeek);
        onWeekChange?.(repWeek);
      }
    }
    onTimeFrameChange?.(tf);
  };

  // Danh sách các tuần hiển thị:
  const visibleWeeks = useMemo(() => {
    if (showAllWeeks) {
      return dynamicAvailableWeeks;
    }
    const weeksInSelectedMonth = getWeeksForMonth(selectedMonth);
    if (!weeksInSelectedMonth.includes(selectedWeek)) {
      return Array.from(new Set([...weeksInSelectedMonth, selectedWeek])).sort((a, b) => {
        const nA = parseInt(a.replace(/\D/g, ''), 10);
        const nB = parseInt(b.replace(/\D/g, ''), 10);
        return nA - nB;
      });
    }
    return weeksInSelectedMonth;
  }, [selectedMonth, selectedWeek, dynamicAvailableWeeks, showAllWeeks]);

  // Tổng hợp dữ liệu điều hành theo ngày, tuần hoặc tháng dựa trên data
  const summaryData = useMemo(() => {
    const periodKey = timeFrame === 'day' ? selectedDate : (timeFrame === 'week' ? selectedWeek : selectedMonth);
    return getExecutiveSummaryData(
      timeFrame, 
      periodKey, 
      defectCostData, 
      monthlyHistory,
      slide1Data,
      activeSlide2,
      globalNorms
    );
  }, [timeFrame, selectedDate, selectedWeek, selectedMonth, defectCostData, monthlyHistory, slide1Data, activeSlide2, localVersion, dataVersion, globalNorms]);

  const activePeriodLabel = timeFrame === 'day' ? `Ngày ${selectedDate}` : (timeFrame === 'week' ? selectedWeek : selectedMonth);

  return (
    <div 
      className={`bg-white transition-all duration-300 flex flex-col justify-between ${
        isSlideView 
          ? isFullscreen 
            ? 'w-full h-full max-w-[calc(95vh*16/9)] max-h-[95vh] aspect-[16/9] border-0 rounded-none mx-auto shadow-2xl' 
            : 'w-full border border-slate-300 rounded-lg overflow-hidden shadow-xl'
          : 'bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden mb-6'
      }`}
      style={{ minHeight: isSlideView ? (isFullscreen ? 'auto' : '680px') : 'auto' }}
    >
      {/* 1. SLIDE TOP BANNER: Red Box + Dark Teal Header (When in Slide View) */}
      {isSlideView ? (
        <div className="w-full flex items-stretch h-10 sm:h-12 border-b border-teal-900 select-none shrink-0">
          <div className="w-10 sm:w-16 bg-[#cc0000] flex-shrink-0" />
          <div className="flex-1 bg-[#006064] flex items-center justify-between px-4 sm:px-6">
            <h1 className="text-white font-bold text-base sm:text-lg md:text-xl tracking-wider uppercase font-['Times_New_Roman',Times,serif] flex items-center gap-2.5 flex-wrap">
              <span>BÁO CÁO SẢN XUẤT DCLR ({activePeriodLabel})</span>
              {timeFrame === 'month' && (
                <span className="text-xs font-medium normal-case tracking-normal px-2.5 py-0.5 rounded-full bg-teal-800/90 border border-teal-600/60 text-cyan-200">
                  (Tổng hợp từ: {getWeeksForMonth(selectedMonth).join(', ')})
                </span>
              )}
            </h1>
          </div>
        </div>
      ) : null}

      {/* 2. Controls & Period Filter Bar */}
      <div className={`px-4 sm:px-6 py-3 bg-gradient-to-r ${
        isSlideView ? 'from-slate-900 via-slate-800 to-blue-950 border-b border-slate-700/80' : 'from-slate-900 to-blue-950'
      } text-white flex flex-col xl:flex-row xl:items-center justify-between gap-3 shrink-0`}>
        {/* Title & Badge */}
        <div className="flex items-center gap-2.5">
          <div className="w-8 h-8 rounded-lg bg-blue-600/40 border border-blue-400/30 flex items-center justify-center font-black text-sm text-blue-300">
            1
          </div>
          <div>
            <div className="flex items-center gap-2 flex-wrap">
              <h2 className="text-base sm:text-lg font-black tracking-tight text-white">
                BÁO CÁO TỔNG THỂ - EXECUTIVE SUMMARY ({activePeriodLabel})
              </h2>
              {timeFrame === 'month' && (
                <span className="text-[11px] px-2.5 py-0.5 rounded-full bg-blue-500/20 text-cyan-300 border border-cyan-400/30 font-bold flex items-center gap-1">
                  <Sparkles className="w-3 h-3 text-cyan-300" />
                  <span>Tổng hợp tháng từ {getWeeksForMonth(selectedMonth).join(', ')}</span>
                </span>
              )}
            </div>
            <p className="text-xs text-slate-300">
              {timeFrame === 'day'
                ? `Báo cáo số liệu chi tiết ngày ${selectedDate}: Kế hoạch, Thực hiện, NSLĐ, Đi làm, Tỉ lệ lỗi và Chi phí hư hỏng.`
                : timeFrame === 'week' 
                ? `Báo cáo số liệu chi tiết tuần ${selectedWeek} (thuộc ${getMonthForWeek(selectedWeek)}): Kế hoạch, Thực hiện, NSLĐ, Đi làm, Tỉ lệ lỗi và Chi phí hư hỏng.`
                : `Bảng số liệu điều hành tổng hợp ${selectedMonth} từ các tuần (${getWeeksForMonth(selectedMonth).join(', ')}): Kế hoạch, Thực hiện, NSLĐ, Đi làm, Tỉ lệ lỗi và Chi phí hư hỏng.`
              }
            </p>
          </div>
        </div>

        {/* Dynamic Controls: Day/Week/Month Switcher, Periods, View Mode */}
        <div className="flex flex-wrap items-center gap-2">
          {/* TimeFrame Toggle (Ngày / Tuần / Tháng) */}
          <div className="flex items-center bg-slate-800/90 p-0.5 rounded-xl border border-slate-700 text-xs">
            <button
              onClick={() => handleSelectTimeFrame('day')}
              className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer flex items-center gap-1 ${
                timeFrame === 'day' ? 'bg-blue-600 text-white shadow-xs' : 'text-slate-300 hover:text-white'
              }`}
            >
              <Clock className="w-3 h-3 text-emerald-300" />
              <span>Theo Ngày</span>
            </button>
            <button
              onClick={() => handleSelectTimeFrame('week')}
              className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer flex items-center gap-1 ${
                timeFrame === 'week' ? 'bg-blue-600 text-white shadow-xs' : 'text-slate-300 hover:text-white'
              }`}
            >
              <Calendar className="w-3 h-3 text-cyan-300" />
              <span>Theo Tuần</span>
            </button>
            <button
              onClick={() => handleSelectTimeFrame('month')}
              className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer flex items-center gap-1 ${
                timeFrame === 'month' ? 'bg-blue-600 text-white shadow-xs' : 'text-slate-300 hover:text-white'
              }`}
            >
              <Layers className="w-3 h-3 text-amber-300" />
              <span>Theo Tháng</span>
            </button>
          </div>

          {/* Quick jump to Current Operational Week or Month */}
          {timeFrame === 'week' && selectedWeek !== CURRENT_OPERATIONAL_WEEK && (
            <button
              onClick={() => handleSelectWeek(CURRENT_OPERATIONAL_WEEK)}
              className="px-2.5 py-1 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-black text-xs flex items-center gap-1.5 shadow-xs cursor-pointer transition animate-pulse"
              title={`Chuyển ngay đến Tuần ${CURRENT_OPERATIONAL_WEEK.replace(/\D/g, '')} (Hiện tại)`}
            >
              <Zap className="w-3.5 h-3.5 text-amber-300 fill-amber-300" />
              <span>Xem {CURRENT_OPERATIONAL_WEEK} (Hiện tại)</span>
            </button>
          )}

          {timeFrame === 'month' && selectedMonth !== CURRENT_OPERATIONAL_MONTH && (
            <button
              onClick={() => handleSelectMonth(CURRENT_OPERATIONAL_MONTH)}
              className="px-2.5 py-1 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-black text-xs flex items-center gap-1.5 shadow-xs cursor-pointer transition animate-pulse"
              title={`Chuyển ngay đến ${CURRENT_OPERATIONAL_MONTH} (Hiện tại)`}
            >
              <Zap className="w-3.5 h-3.5 text-amber-300 fill-amber-300" />
              <span>Xem {CURRENT_OPERATIONAL_MONTH} (Hiện tại)</span>
            </button>
          )}

          {/* Period Selector */}
          <div className="flex items-center gap-1 bg-slate-800/80 p-0.5 rounded-xl border border-slate-700 text-xs">
            {timeFrame === 'day' ? (
              <div className="flex items-center gap-2 px-2 py-1">
                <span className="text-slate-300 font-semibold">Chọn Ngày:</span>
                <input
                  type="date"
                  value={selectedDate}
                  onChange={(e) => setSelectedDate(e.target.value)}
                  className="bg-slate-900 text-white font-bold px-2 py-0.5 rounded border border-slate-600 cursor-pointer text-xs"
                />
              </div>
            ) : timeFrame === 'week' ? (
              <>
                <button
                  type="button"
                  onClick={() => setShowAllWeeks(!showAllWeeks)}
                  className={`px-2 py-1 rounded-lg text-[11px] font-bold cursor-pointer transition border mr-0.5 select-none ${
                    showAllWeeks
                      ? 'bg-blue-600 text-white border-blue-400 shadow-xs'
                      : 'text-slate-300 hover:text-white bg-slate-700/60 border-slate-600 hover:bg-slate-700'
                  }`}
                  title={showAllWeeks ? 'Thu gọn hiển thị theo các tuần của tháng này' : 'Bấm để hiển thị toàn bộ tuần từ W22 đến W52'}
                >
                  {showAllWeeks ? 'Thu gọn' : 'Tất cả tuần'}
                </button>

                <button
                  type="button"
                  onClick={() => {
                    const idx = dynamicAvailableWeeks.indexOf(selectedWeek);
                    if (idx > 0) handleSelectWeek(dynamicAvailableWeeks[idx - 1]);
                  }}
                  className="px-1.5 py-1 rounded-lg text-slate-300 hover:text-white hover:bg-slate-700/50 cursor-pointer transition"
                  title="Tuần trước"
                >
                  <ChevronLeft className="w-3.5 h-3.5" />
                </button>

                <div className="flex items-center gap-1 max-w-[420px] overflow-x-auto scrollbar-none py-0.5">
                  {visibleWeeks.map(w => {
                    const isSelected = selectedWeek === w;
                    const isCurrent = w === CURRENT_OPERATIONAL_WEEK;
                    return (
                      <button
                        key={`btn-week-${w}`}
                        onClick={() => handleSelectWeek(w)}
                        className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer text-xs flex items-center gap-1 shrink-0 ${
                          isSelected
                            ? isCurrent
                              ? 'bg-emerald-500 text-slate-950 font-black shadow-xs ring-2 ring-emerald-300'
                              : 'bg-amber-400 text-slate-950 font-black shadow-xs'
                            : isCurrent
                              ? 'bg-emerald-800/70 text-emerald-200 border border-emerald-500/50 hover:bg-emerald-700'
                              : 'text-slate-300 hover:text-white hover:bg-slate-700/50'
                        }`}
                      >
                        <span>{w}</span>
                        {isCurrent && (
                          <span className="text-[9px] px-1 py-0.2 bg-emerald-600 text-white rounded font-sans font-extrabold">
                            Hiện tại
                          </span>
                        )}
                      </button>
                    );
                  })}
                </div>

                <button
                  type="button"
                  onClick={() => {
                    const idx = dynamicAvailableWeeks.indexOf(selectedWeek);
                    if (idx >= 0 && idx < dynamicAvailableWeeks.length - 1) {
                      handleSelectWeek(dynamicAvailableWeeks[idx + 1]);
                    }
                  }}
                  className="px-1.5 py-1 rounded-lg text-slate-300 hover:text-white hover:bg-slate-700/50 cursor-pointer transition"
                  title="Tuần sau"
                >
                  <ChevronRight className="w-3.5 h-3.5" />
                </button>

                <select
                  value={selectedWeek}
                  onChange={(e) => handleSelectWeek(e.target.value)}
                  aria-label="Chọn tuần làm việc"
                  className="bg-slate-900 text-slate-200 text-xs font-bold px-2 py-1 rounded-lg border border-slate-700 cursor-pointer outline-hidden ml-0.5"
                >
                  {dynamicAvailableWeeks.map(w => (
                    <option key={`opt-w-${w}`} value={w}>
                      {w} {w === CURRENT_OPERATIONAL_WEEK ? '(Tuần hiện tại)' : ''}
                    </option>
                  ))}
                </select>
              </>
            ) : (
              <>
                <button
                  type="button"
                  onClick={() => {
                    const idx = dynamicAvailableMonths.indexOf(selectedMonth);
                    if (idx > 0) handleSelectMonth(dynamicAvailableMonths[idx - 1]);
                  }}
                  className="px-1.5 py-1 rounded-lg text-slate-300 hover:text-white hover:bg-slate-700/50 cursor-pointer transition"
                  title="Tháng trước"
                >
                  <ChevronLeft className="w-3.5 h-3.5" />
                </button>

                {dynamicAvailableMonths.map(m => {
                  const isSelected = selectedMonth === m;
                  const isCurrent = m === CURRENT_OPERATIONAL_MONTH;
                  return (
                    <button
                      key={`btn-month-${m}`}
                      onClick={() => handleSelectMonth(m)}
                      className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer text-xs flex items-center gap-1 ${
                        isSelected
                          ? isCurrent
                            ? 'bg-emerald-500 text-slate-950 font-black shadow-xs ring-2 ring-emerald-300'
                            : 'bg-amber-400 text-slate-950 font-black shadow-xs'
                          : isCurrent
                            ? 'bg-emerald-800/70 text-emerald-200 border border-emerald-500/50 hover:bg-emerald-700'
                            : 'text-slate-300 hover:text-white hover:bg-slate-700/50'
                      }`}
                    >
                      <span>{m.replace('Tháng ', 'T')}</span>
                      {isCurrent && (
                        <span className="text-[9px] px-1 py-0.2 bg-emerald-600 text-white rounded font-sans font-extrabold">
                          Hiện tại
                        </span>
                      )}
                    </button>
                  );
                })}

                <button
                  type="button"
                  onClick={() => {
                    const idx = dynamicAvailableMonths.indexOf(selectedMonth);
                    if (idx >= 0 && idx < dynamicAvailableMonths.length - 1) {
                      handleSelectMonth(dynamicAvailableMonths[idx + 1]);
                    }
                  }}
                  className="px-1.5 py-1 rounded-lg text-slate-300 hover:text-white hover:bg-slate-700/50 cursor-pointer transition"
                  title="Tháng sau"
                >
                  <ChevronRight className="w-3.5 h-3.5" />
                </button>

                <select
                  value={selectedMonth}
                  onChange={(e) => handleSelectMonth(e.target.value)}
                  aria-label="Chọn tháng làm việc"
                  className="bg-slate-900 text-slate-200 text-xs font-bold px-2 py-1 rounded-lg border border-slate-700 cursor-pointer outline-hidden ml-0.5"
                >
                  {dynamicAvailableMonths.map(m => (
                    <option key={`opt-m-${m}`} value={m}>
                      {m} {m === CURRENT_OPERATIONAL_MONTH ? '(Tháng hiện tại)' : ''}
                    </option>
                  ))}
                </select>
              </>
            )}
          </div>

          {/* Display Mode (Thẻ Giao Ban / Bảng Định Mức) */}
          <div className="flex items-center bg-slate-800/80 p-0.5 rounded-xl border border-slate-700 text-xs">
            <button
              onClick={() => setViewMode('cards')}
              className={`px-3 py-1 rounded-lg font-bold transition cursor-pointer ${
                viewMode === 'cards' ? 'bg-blue-600 text-white shadow-xs' : 'text-slate-300 hover:text-white'
              }`}
            >
              Dạng Thẻ Giao Ban
            </button>
            <button
              onClick={() => setViewMode('table')}
              className={`px-3 py-1 rounded-lg font-bold transition cursor-pointer ${
                viewMode === 'table' ? 'bg-blue-600 text-white shadow-xs' : 'text-slate-300 hover:text-white'
              }`}
            >
              Bảng Định Mức Chuẩn
            </button>
          </div>

          {/* New prominent Edit Button */}
          <button
            onClick={() => setIsNormsEditorOpen(true)}
            className="flex items-center gap-1.5 px-4 py-1.5 bg-rose-600 hover:bg-rose-500 text-white rounded-xl text-xs font-black shadow-lg shadow-rose-900/20 transition-all transform hover:scale-105 active:scale-95 cursor-pointer border border-rose-400/30 hidden-ppt"
          >
            <Edit3 className="w-4 h-4" />
            <span>Chỉnh sửa Định mức & Mục tiêu</span>
          </button>
        </div>
      </div>

      {/* 2. View 1: Exact Card Grid matching user's executive summary image */}
      {viewMode === 'cards' ? (
        <div className="p-4 sm:p-6 space-y-4 overflow-x-auto">
          <div className="min-w-[920px] space-y-3">
            {summaryData.units.map((item) => {
              const isRO = item.unitKey === 'RO';
              const isBG = item.unitKey === 'BG';
              const isRMA = item.unitKey === 'RMA';
              const isPXLR = item.unitKey === 'PXLR';

              const isZeroDefect = item.defectCostActual === 0;

              // Pass / Fail evaluations against target benchmarks
              const isCompletionPass = (item.completionRate || 0) >= 100;
              const isRmaNoPlan = isRMA && (!item.actualOutput || item.actualOutput === 0 || item.actualOutputLabel === '0 SP' || item.actualOutputLabel === '0');

              const isNsldPass = isRMA && item.nsldActual === 0 
                ? true 
                : item.nsldActual >= item.nsldTarget;

              const isAttendancePass = item.attendanceActual >= item.attendanceTarget;
              const isErrorPass = (item.errorRateActual || 0) <= (item.errorRateQuota || 0);
              const isCostPass = (item.defectCostActual || 0) <= (item.defectCostTarget || 0);

              // Dynamic status labels (clean without formula parentheses)
              const nsldSubline = isRmaNoPlan
                ? 'Không phát sinh sản xuất'
                : isNsldPass
                  ? `Mục tiêu ≥ ${item.nsldTarget}%`
                  : `Mục tiêu ≥ ${item.nsldTarget}%`;

              const attendanceSubline = isRmaNoPlan
                ? 'Không có dữ liệu báo cáo'
                : isAttendancePass
                  ? `Mục tiêu ≥ ${item.attendanceTarget}%`
                  : `Mục tiêu ≥ ${item.attendanceTarget}%`;

              // Clean completion percentage text (hide formulas in parentheses)
              const cleanCompletionNote = isRmaNoPlan
                ? 'Không có KHSX RMA'
                : (item.completionNote || '')
                    .replace(/\s*\([^)]*\)/g, '')
                    .trim();

              return (
                <div key={item.id} className="grid grid-cols-6 gap-2.5 items-stretch">
                  {/* Col 1: KHSX */}
                  <div className="rounded-2xl border-2 border-blue-400 bg-blue-50/20 p-3.5 flex flex-col justify-between shadow-2xs hover:shadow-xs transition">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-800 leading-tight uppercase">
                        KHSX {item.unitKey} {activePeriodLabel.startsWith('W') ? `Tuần ${activePeriodLabel.substring(1)}` : activePeriodLabel}
                      </span>
                      <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-blue-100 text-blue-800 uppercase">
                        Kế hoạch
                      </span>
                    </div>
                    <div className="mt-1">
                      <span className="text-xl sm:text-2xl font-black text-blue-700">
                        {item.khsxLabel || 'SP'}
                      </span>
                      <div className="text-xs sm:text-[13px] mt-1 font-black tracking-tight text-blue-700/90">
                        Kế hoạch giao
                      </div>
                    </div>
                  </div>

                  {/* Col 2: Thực hiện */}
                  <div className={`rounded-2xl border-2 p-3.5 flex flex-col justify-between shadow-2xs transition ${
                    isRmaNoPlan 
                      ? 'border-slate-300 bg-slate-50/50' 
                      : isCompletionPass 
                        ? 'border-emerald-500 bg-emerald-50/25' 
                        : 'border-rose-400 bg-rose-50/30'
                  }`}>
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-800 leading-tight uppercase">
                        THỰC HIỆN {item.unitKey} {activePeriodLabel.startsWith('W') ? `Tuần ${activePeriodLabel.substring(1)}` : activePeriodLabel}
                      </span>
                      {isRmaNoPlan ? (
                        <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-slate-200 text-slate-700">
                          Không KHSX
                        </span>
                      ) : isCompletionPass ? (
                        <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-emerald-100 text-emerald-800 flex items-center gap-0.5">
                          ✓ Đạt {item.completionRate ? `${item.completionRate}%` : '100%'}
                        </span>
                      ) : (
                        <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-rose-100 text-rose-800 flex items-center gap-0.5">
                          ⚠ Đạt {item.completionRate ? `${item.completionRate}%` : 'Chưa Đạt'}
                        </span>
                      )}
                    </div>
                    <div className="mt-1">
                      <span className={`text-xl sm:text-2xl font-black ${
                        isRmaNoPlan
                          ? 'text-slate-600'
                          : isCompletionPass
                            ? 'text-emerald-600'
                            : 'text-rose-600'
                      }`}>
                        {item.actualOutputLabel || (isRmaNoPlan ? '0 SP' : (item.khsxLabel || 'SP'))}
                      </span>
                      <div className={`text-xs sm:text-[13px] mt-1 font-black tracking-tight ${
                        isRmaNoPlan ? 'text-slate-500' : isCompletionPass ? 'text-emerald-700' : 'text-rose-700'
                      }`}>
                        {cleanCompletionNote}
                      </div>
                    </div>
                  </div>

                  {/* Col 3: NSLĐ */}
                  <div className={`rounded-2xl border-2 p-3.5 flex flex-col justify-between shadow-2xs transition ${
                    isRmaNoPlan
                      ? 'border-slate-300 bg-slate-50/50'
                      : isNsldPass
                        ? 'border-emerald-500 bg-emerald-50/25'
                        : 'border-rose-400 bg-rose-50/30'
                  }`}>
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-800 leading-tight uppercase">
                        NSLĐ {item.unitKey} {activePeriodLabel.startsWith('W') ? `Tuần ${activePeriodLabel.substring(1)}` : activePeriodLabel}
                      </span>
                      {isRmaNoPlan ? (
                        <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-slate-200 text-slate-700">
                          Không SX
                        </span>
                      ) : isNsldPass ? (
                        <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-emerald-100 text-emerald-800 flex items-center gap-0.5">
                          ✓ Đạt MT ≥{item.nsldTarget}%
                          <Edit3 className="w-2 h-2 ml-0.5 cursor-pointer opacity-40 hover:opacity-100 hidden-ppt" onClick={(e) => { e.stopPropagation(); setIsNormsEditorOpen(true); }} />
                        </span>
                      ) : (
                        <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-rose-100 text-rose-800 flex items-center gap-0.5">
                          ⚠ Chưa Đạt MT {item.nsldTarget}%
                          <Edit3 className="w-2 h-2 ml-0.5 cursor-pointer opacity-40 hover:opacity-100 hidden-ppt" onClick={(e) => { e.stopPropagation(); setIsNormsEditorOpen(true); }} />
                        </span>
                      )}
                    </div>
                    <div className="mt-1">
                      <span className={`text-xl sm:text-2xl font-black ${
                        isRmaNoPlan
                          ? 'text-slate-500'
                          : isNsldPass
                            ? 'text-emerald-600'
                            : 'text-rose-600'
                      }`}>
                        {isRmaNoPlan ? '-' : `${item.nsldActual}%`}
                      </span>
                      <div className={`text-xs sm:text-[13px] mt-1 font-black tracking-tight ${
                        isRmaNoPlan
                          ? 'text-slate-500'
                          : isNsldPass
                            ? 'text-emerald-700'
                            : 'text-rose-700'
                      }`}>
                        {nsldSubline}
                      </div>
                    </div>
                  </div>

                  {/* Col 4: Đi làm */}
                  <div className={`rounded-2xl border-2 p-3.5 flex flex-col justify-between shadow-2xs transition ${
                    isRmaNoPlan
                      ? 'border-slate-300 bg-slate-50/50'
                      : isAttendancePass
                        ? 'border-emerald-500 bg-emerald-50/25'
                        : 'border-rose-400 bg-rose-50/30'
                  }`}>
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-800 leading-tight uppercase">
                        ĐI LÀM {item.unitKey} {activePeriodLabel.startsWith('W') ? `Tuần ${activePeriodLabel.substring(1)}` : activePeriodLabel}
                      </span>
                      {isRmaNoPlan ? (
                        <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-slate-200 text-slate-700">
                          Không báo cáo
                        </span>
                      ) : isAttendancePass ? (
                        <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-emerald-100 text-emerald-800 flex items-center gap-0.5">
                          ✓ Đạt MT ≥{item.attendanceTarget}%
                          <Edit3 className="w-2 h-2 ml-0.5 cursor-pointer opacity-40 hover:opacity-100 hidden-ppt" onClick={(e) => { e.stopPropagation(); setIsNormsEditorOpen(true); }} />
                        </span>
                      ) : (
                        <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-rose-100 text-rose-800 flex items-center gap-0.5">
                          ⚠ Chưa Đạt MT {item.attendanceTarget}%
                          <Edit3 className="w-2 h-2 ml-0.5 cursor-pointer opacity-40 hover:opacity-100 hidden-ppt" onClick={(e) => { e.stopPropagation(); setIsNormsEditorOpen(true); }} />
                        </span>
                      )}
                    </div>
                    <div className="mt-1">
                      <span className={`text-xl sm:text-2xl font-black ${
                        isRmaNoPlan ? 'text-slate-500' : isAttendancePass ? 'text-emerald-600' : 'text-rose-600'
                      }`}>
                        {isRmaNoPlan ? '-' : `${item.attendanceActual}%`}
                      </span>
                      <div className={`text-xs sm:text-[13px] mt-1 font-black tracking-tight ${
                        isRmaNoPlan ? 'text-slate-500' : isAttendancePass ? 'text-emerald-700' : 'text-rose-700'
                      }`}>
                        {attendanceSubline}
                      </div>
                    </div>
                  </div>

                  {/* Col 5 & 6: Tỉ Lệ Lỗi & Hư Hỏng (Hoặc BOM note cho RMA) */}
                  {isRMA ? (
                    <div className="col-span-2 rounded-2xl border-2 border-emerald-400 bg-emerald-50/25 p-3.5 flex flex-col justify-center items-center text-center shadow-2xs">
                      <div className="flex items-center gap-1.5">
                        <span className="px-2 py-0.5 rounded-full text-[10px] font-extrabold bg-emerald-100 text-emerald-800">
                          {isRmaNoPlan ? 'ℹ Không Phát Sinh' : '✓ Đạt Chuẩn BOM'}
                        </span>
                      </div>
                      <div className="text-sm sm:text-base font-extrabold text-emerald-700 mt-1">
                        {isRmaNoPlan ? 'Không phát sinh sản xuất & không có dữ liệu báo cáo' : (item.bomNote || 'Không phát sinh linh kiện ngoài BOM')}
                      </div>
                      <div className="text-xs sm:text-[13px] text-slate-600 mt-0.5 font-bold">
                        {isRmaNoPlan ? 'Nhân lực tập trung hỗ trợ các dây chuyền chính' : 'Kiểm soát định mức vật tư theo BOM'}
                      </div>
                    </div>
                  ) : (
                    <>
                      {/* Col 5: Tỉ Lệ Lỗi */}
                      <div className={`rounded-2xl border-2 p-3.5 flex flex-col justify-between shadow-2xs transition ${
                        isErrorPass 
                          ? 'border-emerald-500 bg-emerald-50/25' 
                          : 'border-rose-400 bg-rose-50/30'
                      }`}>
                        <div className="flex items-center justify-between">
                          <span className="text-[11px] font-bold text-slate-800 leading-tight uppercase">
                            TỈ LỆ LỖI {item.unitKey} {activePeriodLabel.startsWith('W') ? `Tuần ${activePeriodLabel.substring(1)}` : activePeriodLabel}
                          </span>
                          {isErrorPass ? (
                            <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-emerald-100 text-emerald-800 flex items-center gap-0.5">
                              ✓ Đạt ĐM
                              <Edit3 className="w-2 h-2 ml-0.5 cursor-pointer opacity-40 hover:opacity-100 hidden-ppt" onClick={(e) => { e.stopPropagation(); setIsNormsEditorOpen(true); }} />
                            </span>
                          ) : (
                            <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-rose-100 text-rose-800 flex items-center gap-0.5">
                              ⚠ Vượt ĐM
                              <Edit3 className="w-2 h-2 ml-0.5 cursor-pointer opacity-40 hover:opacity-100 hidden-ppt" onClick={(e) => { e.stopPropagation(); setIsNormsEditorOpen(true); }} />
                            </span>
                          )}
                        </div>
                        <div className="mt-1">
                          <span className={`text-xl sm:text-2xl font-black ${
                            isErrorPass ? 'text-emerald-600' : 'text-rose-600'
                          }`}>
                            {item.errorRateActual}%
                          </span>
                          <div className={`text-xs sm:text-[13px] mt-1 font-black tracking-tight ${
                            isErrorPass ? 'text-emerald-700' : 'text-rose-700'
                          }`}>
                            Định mức ≤ {item.errorRateQuota}%
                          </div>
                        </div>
                      </div>

                      {/* Col 6: Hư hỏng */}
                      <div className={`rounded-2xl border-2 p-3.5 flex flex-col justify-between shadow-2xs transition ${
                        isZeroDefect
                          ? 'border-emerald-500 bg-emerald-50/40 shadow-emerald-100'
                          : isCostPass 
                            ? 'border-emerald-500 bg-emerald-50/25' 
                            : 'border-rose-400 bg-rose-50/30'
                      }`}>
                        <div className="flex items-center justify-between">
                          <span className="text-[11px] font-bold text-slate-800 leading-tight uppercase">
                            HƯ HỎNG {item.unitKey} {activePeriodLabel.startsWith('W') ? `Tuần ${activePeriodLabel.substring(1)}` : activePeriodLabel}
                          </span>
                          {isZeroDefect ? (
                            <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-emerald-200 text-emerald-900 flex items-center gap-0.5">
                              ⭐ Zero Defect
                            </span>
                          ) : isCostPass ? (
                            <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-emerald-100 text-emerald-800 flex items-center gap-0.5">
                              ✓ Đạt MT
                              <Edit3 className="w-2 h-2 ml-0.5 cursor-pointer opacity-40 hover:opacity-100 hidden-ppt" onClick={(e) => { e.stopPropagation(); setIsNormsEditorOpen(true); }} />
                            </span>
                          ) : (
                            <span className="px-1.5 py-0.5 rounded text-[9px] font-extrabold bg-rose-100 text-rose-800 flex items-center gap-0.5">
                              ⚠ Vượt MT
                              <Edit3 className="w-2 h-2 ml-0.5 cursor-pointer opacity-40 hover:opacity-100 hidden-ppt" onClick={(e) => { e.stopPropagation(); setIsNormsEditorOpen(true); }} />
                            </span>
                          )}
                        </div>
                        <div className="mt-1">
                          {isZeroDefect ? (
                            <div className="flex flex-col">
                              <span className="text-lg sm:text-xl font-black text-emerald-600 leading-tight">
                                0 VNĐ
                              </span>
                              <span className="text-xs sm:text-[13px] text-emerald-700 font-black mt-1">
                                Zero Defect (0 lỗi)
                              </span>
                            </div>
                          ) : (
                            <>
                              <span className={`text-base sm:text-lg font-black leading-tight block ${
                                isCostPass ? 'text-emerald-600' : 'text-rose-600'
                              }`}>
                                {item.defectCostActual?.toLocaleString('vi-VN')}
                              </span>
                              <div className={`text-xs sm:text-[13px] mt-1 font-black tracking-tight ${
                                isCostPass ? 'text-emerald-700' : 'text-rose-700'
                              }`}>
                                Mục tiêu ≤ {item.defectCostTarget ? (item.defectCostTarget / 1000000) + ' triệu' : ''}
                              </div>
                            </>
                          )}
                        </div>
                      </div>
                    </>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      ) : (
        /* View 2: Structured Benchmark and Target Reference Table */
        <div className="p-4 sm:p-6 overflow-x-auto">
          <table className="w-full text-xs text-left border-collapse border border-slate-200">
            <thead>
              <tr className="bg-slate-100 text-slate-800 font-bold">
                <th className="border border-slate-200 p-2.5">Bộ Phận / Line</th>
                <th className="border border-slate-200 p-2.5 text-center">Tiến Độ KHSX ({activePeriodLabel.startsWith('W') ? `Tuần ${activePeriodLabel.substring(1)}` : activePeriodLabel})</th>
                <th className="border border-slate-200 p-2.5 text-center bg-blue-50/50">
                  <div className="flex items-center justify-center gap-1">
                    <span>MỤC TIÊU NSLĐ</span>
                    <Edit3 className="w-3 h-3 text-blue-400 cursor-pointer hover:text-blue-600 hidden-ppt" onClick={() => setIsNormsEditorOpen(true)} />
                  </div>
                </th>
                <th className="border border-slate-200 p-2.5 text-center">NSLĐ THỰC TẾ</th>
                <th className="border border-slate-200 p-2.5 text-center bg-emerald-50/50">
                  <div className="flex items-center justify-center gap-1">
                    <span>MỤC TIÊU ĐI LÀM</span>
                    <Edit3 className="w-3 h-3 text-emerald-400 cursor-pointer hover:text-emerald-600 hidden-ppt" onClick={() => setIsNormsEditorOpen(true)} />
                  </div>
                </th>
                <th className="border border-slate-200 p-2.5 text-center">ĐI LÀM THỰC TẾ</th>
                <th className="border border-slate-200 p-2.5 text-center bg-amber-50/50">
                  <div className="flex items-center justify-center gap-1">
                    <span>ĐỊNH MỨC TỈ LỆ LỖI</span>
                    <Edit3 className="w-3 h-3 text-amber-400 cursor-pointer hover:text-amber-600 hidden-ppt" onClick={() => setIsNormsEditorOpen(true)} />
                  </div>
                </th>
                <th className="border border-slate-200 p-2.5 text-center">LỖI THỰC TẾ</th>
                <th className="border border-slate-200 p-2.5 text-center bg-rose-50/50">
                  <div className="flex items-center justify-center gap-1">
                    <span>MỤC TIÊU HƯ HỎNG</span>
                    <Edit3 className="w-3 h-3 text-rose-400 cursor-pointer hover:text-rose-600 hidden-ppt" onClick={() => setIsNormsEditorOpen(true)} />
                  </div>
                </th>
                <th className="border border-slate-200 p-2.5 text-center">HƯ HỎNG THỰC TẾ</th>
                <th className="border border-slate-200 p-2.5 text-center">ĐÁNH GIÁ</th>
              </tr>
            </thead>
            <tbody>
              {summaryData.units.map((u) => {
                const isRmaNoPlan = u.unitKey === 'RMA' && (u.khsxLabel === '0 SP' || u.khsxLabel === '0' || !u.actualOutput || u.actualOutput === 0 || u.actualOutputLabel === '0 SP');
                const isErrorOver = (u.errorRateActual || 0) > (u.errorRateQuota || 0);
                const isCostOver = (u.defectCostActual || 0) > (u.defectCostTarget || 0);
                const isNsldPass = isRmaNoPlan ? true : u.nsldActual >= u.nsldTarget;

                return (
                  <tr key={u.id} className="hover:bg-slate-50 transition">
                    <td className="border border-slate-200 p-2.5 font-bold text-slate-900">
                      {u.unitName}
                    </td>
                    <td className="border border-slate-200 p-2.5 text-center font-medium">
                      <span className={`font-bold ${
                        isRmaNoPlan ? 'text-slate-500' : (u.completionRate || 0) >= 100 ? 'text-emerald-700' : 'text-rose-700'
                      }`}>
                        {isRmaNoPlan ? 'Không có KHSX RMA' : (u.completionNote || '').replace(/\s*\([^)]*\)/g, '').trim()}
                      </span>
                    </td>
                    <td className="border border-slate-200 p-2.5 text-center font-extrabold text-blue-900 bg-blue-50/30">
                      ≥ {u.nsldTarget}%
                    </td>
                    <td className="border border-slate-200 p-2.5 text-center font-bold">
                      {isRmaNoPlan ? (
                        <span className="text-slate-400">-</span>
                      ) : (
                        <span className={isNsldPass ? 'text-emerald-600' : 'text-amber-600'}>
                          {u.nsldActual}%
                        </span>
                      )}
                    </td>
                    <td className="border border-slate-200 p-2.5 text-center font-extrabold text-emerald-900 bg-emerald-50/30">
                      ≥ {u.attendanceTarget}%
                    </td>
                    <td className="border border-slate-200 p-2.5 text-center font-bold text-emerald-600">
                      {isRmaNoPlan ? (
                        <span className="text-slate-400">-</span>
                      ) : (
                        <span>{u.attendanceActual}%</span>
                      )}
                    </td>
                    <td className="border border-slate-200 p-2.5 text-center font-extrabold text-amber-900 bg-amber-50/30">
                      {u.errorRateQuota ? `≤ ${u.errorRateQuota}%` : 'BOM chuẩn'}
                    </td>
                    <td className="border border-slate-200 p-2.5 text-center font-bold">
                      {u.errorRateActual !== undefined ? (
                        <span className={isErrorOver ? 'text-rose-600 font-extrabold' : 'text-emerald-600'}>
                          {u.errorRateActual}%
                        </span>
                      ) : (
                        <span className="text-emerald-600 font-semibold">0% ngoài BOM</span>
                      )}
                    </td>
                    <td className="border border-slate-200 p-2.5 text-center font-extrabold text-rose-900 bg-rose-50/30">
                      {u.defectCostTarget ? `≤ ${(u.defectCostTarget / 1000000)} triệu` : 'Theo BOM'}
                    </td>
                    <td className="border border-slate-200 p-2.5 text-center font-bold">
                      {u.defectCostActual !== undefined ? (
                        u.defectCostActual === 0 ? (
                          <span className="text-emerald-700 font-bold bg-emerald-100 px-2 py-0.5 rounded-full text-[11px]">
                            0 đ (Zero Defect)
                          </span>
                        ) : (
                          <span className={isCostOver ? 'text-rose-600 font-extrabold' : 'text-emerald-600'}>
                            {u.defectCostActual.toLocaleString('vi-VN')} đ
                          </span>
                        )
                      ) : (
                        <span className="text-slate-500">-</span>
                      )}
                    </td>
                    <td className="border border-slate-200 p-2.5 text-center">
                      {isRmaNoPlan ? (
                        <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-slate-100 text-slate-700">
                          Không Phát Sinh
                        </span>
                      ) : isErrorOver || isCostOver ? (
                        <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-rose-100 text-rose-800">
                          Báo Động Đỏ
                        </span>
                      ) : !isNsldPass ? (
                        <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-amber-100 text-amber-800">
                          Chưa Đạt NSLĐ
                        </span>
                      ) : (
                        <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-emerald-100 text-emerald-800">
                          Đạt & Vượt Chỉ Tiêu
                        </span>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      {/* Norms Editor Modal */}
      <GlobalNormsEditorModal 
        isOpen={isNormsEditorOpen}
        onClose={() => setIsNormsEditorOpen(false)}
      />
    </div>
  );
};
