import React, { useMemo, useState } from 'react';
import {
  X,
  Download,
  Upload,
  Database,
  FileSpreadsheet,
  Check,
  AlertCircle,
  RefreshCw,
  FileText,
  Copy,
  ClipboardPaste,
  ExternalLink,
  Layers,
} from 'lucide-react';
import { exportSystemExcel, importSystemExcel } from './systemExcelService';
import { StorageService } from './storage';

interface SystemDataBackupModalProps {
  isOpen: boolean;
  onClose: () => void;
}

export const SystemDataBackupModal: React.FC<SystemDataBackupModalProps> = ({ isOpen, onClose }) => {
  const [loading, setLoading] = useState(false);
  const [copiedJson, setCopiedJson] = useState(false);
  const [showPasteBox, setShowPasteBox] = useState(false);
  const [pasteText, setPasteText] = useState('');
  const [statusMsg, setStatusMsg] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  const stats = useMemo(() => {
    if (!isOpen) return null;
    return StorageService.getBackupStats();
  }, [isOpen]);

  if (!isOpen) return null;

  // Handle Export Excel System Data
  const handleExportExcel = async () => {
    try {
      setLoading(true);
      setStatusMsg(null);
      await exportSystemExcel();
      setStatusMsg({
        type: 'success',
        text: 'Đã xuất file Excel (.xlsx) toàn hệ thống đầy đủ (16 sheet, gồm Ma trận T6-T12, Slide 1-6, Chất lượng, Vật tư hỏng & Snapshot).',
      });
    } catch (err: any) {
      setStatusMsg({ type: 'error', text: err?.message || 'Có lỗi khi xuất file Excel hệ thống.' });
    } finally {
      setLoading(false);
    }
  };

  // Handle Import Excel System Data
  const handleImportExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      setLoading(true);
      setStatusMsg(null);
      const res = await importSystemExcel(file);
      if (res.success) {
        setStatusMsg({ type: 'success', text: res.message });
        setTimeout(() => {
          window.location.reload();
        }, 1200);
      } else {
        setStatusMsg({ type: 'error', text: res.message });
      }
    } catch (err: any) {
      setStatusMsg({ type: 'error', text: err?.message || 'Lỗi khi nhập file Excel hệ thống.' });
    } finally {
      setLoading(false);
      e.target.value = '';
    }
  };

  // Handle Export JSON
  const handleExportJSON = () => {
    try {
      const data = StorageService.exportFullBackup();
      const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `pxlr_full_system_${new Date().toISOString().slice(0, 10)}.json`;
      link.click();
      URL.revokeObjectURL(url);
      setStatusMsg({
        type: 'success',
        text: 'Đã xuất file JSON toàn hệ thống (đầy đủ 100% ma trận T6-T12, Slide 1-6, nhật ký ngày & cấu hình).',
      });
    } catch (err: any) {
      setStatusMsg({ type: 'error', text: 'Lỗi sao lưu JSON: ' + err?.message });
    }
  };

  // Handle Copy JSON to Clipboard
  const handleCopyJSON = async () => {
    try {
      const data = StorageService.exportFullBackup();
      await navigator.clipboard.writeText(JSON.stringify(data));
      setCopiedJson(true);
      setStatusMsg({
        type: 'success',
        text: 'Đã sao chép toàn bộ dữ liệu JSON vào bộ nhớ tạm! Mở trang đích và dán vào mục Khôi phục JSON.',
      });
      setTimeout(() => setCopiedJson(false), 3000);
    } catch (err: any) {
      setStatusMsg({ type: 'error', text: 'Không thể sao chép vào clipboard: ' + err?.message });
    }
  };

  // Handle Import JSON from File
  const handleImportJSON = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const json = JSON.parse(event.target?.result as string);
        const success = StorageService.importBackup(json);
        if (success) {
          setStatusMsg({ type: 'success', text: 'Khôi phục toàn bộ dữ liệu từ file JSON thành công! Đang tải lại...' });
          setTimeout(() => {
            window.location.reload();
          }, 1200);
        } else {
          setStatusMsg({ type: 'error', text: 'Tệp JSON không đúng định dạng dữ liệu PXLR.' });
        }
      } catch (err: any) {
        setStatusMsg({ type: 'error', text: 'Lỗi đọc file JSON: ' + err?.message });
      }
    };
    reader.readAsText(file);
    e.target.value = '';
  };

  // Handle Apply Pasted JSON
  const handleApplyPastedJSON = () => {
    if (!pasteText.trim()) return;
    try {
      const json = JSON.parse(pasteText.trim());
      const success = StorageService.importBackup(json);
      if (success) {
        setStatusMsg({ type: 'success', text: 'Đã nạp toàn bộ dữ liệu JSON thành công! Đang tải lại...' });
        setTimeout(() => {
          window.location.reload();
        }, 1200);
      } else {
        setStatusMsg({ type: 'error', text: 'Chuỗi JSON không đúng định dạng dữ liệu PXLR.' });
      }
    } catch (err: any) {
      setStatusMsg({ type: 'error', text: 'Chuỗi JSON không hợp lệ: ' + err?.message });
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 backdrop-blur-xs p-4 animate-fade-in">
      <div className="bg-white rounded-2xl shadow-2xl max-w-2xl w-full overflow-hidden border border-slate-200 max-h-[92vh] flex flex-col">
        {/* Header */}
        <div className="bg-gradient-to-r from-teal-800 via-emerald-800 to-teal-900 px-6 py-4 text-white flex items-center justify-between shrink-0">
          <div className="flex items-center gap-3">
            <div className="p-2 bg-white/10 rounded-xl">
              <Database className="w-5 h-5 text-amber-300" />
            </div>
            <div>
              <h3 className="font-bold text-base leading-tight">Xuất & Đồng Bộ Toàn Bộ Dữ Liệu Hệ Thống</h3>
              <p className="text-xs text-teal-100/80 font-medium">
                Đóng gói đầy đủ 100% dữ liệu PXLR để cập nhật sang web chính thức
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-1.5 rounded-lg hover:bg-white/10 text-teal-100 hover:text-white transition cursor-pointer"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Content */}
        <div className="p-6 space-y-5 overflow-y-auto flex-1">
          {/* Status Message */}
          {statusMsg && (
            <div
              className={`p-3.5 rounded-xl text-xs font-semibold flex items-center gap-2.5 ${
                statusMsg.type === 'success'
                  ? 'bg-emerald-50 text-emerald-800 border border-emerald-200'
                  : 'bg-rose-50 text-rose-800 border border-rose-200'
              }`}
            >
              {statusMsg.type === 'success' ? (
                <Check className="w-4 h-4 text-emerald-600 shrink-0" />
              ) : (
                <AlertCircle className="w-4 h-4 text-rose-600 shrink-0" />
              )}
              <span>{statusMsg.text}</span>
            </div>
          )}

          {/* Inventory Summary */}
          {stats && (
            <div className="bg-teal-50/70 border border-teal-200 rounded-2xl p-4 space-y-2.5">
              <div className="flex items-center justify-between flex-wrap gap-2">
                <div className="flex items-center gap-2 text-xs font-extrabold text-teal-900 uppercase tracking-wide">
                  <Layers className="w-4 h-4 text-teal-700" />
                  <span>Phạm Vi Dữ Liệu Đóng Gói Đầy Đủ</span>
                </div>
                <a
                  href="https://baocaogiaobantuan.vercel.app"
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1.5 text-xs font-bold text-blue-700 hover:text-blue-900 bg-white px-2.5 py-1 rounded-lg border border-blue-200 shadow-2xs transition"
                >
                  <span>Mở baocaogiaobantuan.vercel.app</span>
                  <ExternalLink className="w-3.5 h-3.5" />
                </a>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-xs">
                <div className="bg-white rounded-xl p-2.5 border border-teal-100">
                  <div className="text-slate-500 text-[11px] font-medium">Ma trận RO & BG</div>
                  <div className="font-extrabold text-teal-900">{stats.matrixMonthsCount} tháng (T6–T12)</div>
                </div>
                <div className="bg-white rounded-xl p-2.5 border border-teal-100">
                  <div className="text-slate-500 text-[11px] font-medium">Nhật ký ngày</div>
                  <div className="font-extrabold text-teal-900">{stats.dcbgCount} BG • {stats.dcroCount} RO</div>
                </div>
                <div className="bg-white rounded-xl p-2.5 border border-teal-100">
                  <div className="text-slate-500 text-[11px] font-medium">Chất lượng & Lỗi</div>
                  <div className="font-extrabold text-teal-900">{stats.qualityDailyCount} ngày • {stats.defectItemsCount} VT</div>
                </div>
                <div className="bg-white rounded-xl p-2.5 border border-teal-100">
                  <div className="text-slate-500 text-[11px] font-medium">Trình chiếu & Định mức</div>
                  <div className="font-extrabold text-teal-900">Slide 1–{stats.slidesCount} + Cấu hình</div>
                </div>
              </div>
            </div>
          )}

          {/* Option 1: Full System JSON Sync (Recommended for baocaogiaobantuan.vercel.app) */}
          <div className="bg-blue-50/50 border border-blue-200 rounded-2xl p-4 space-y-3">
            <div className="flex items-center justify-between gap-2 flex-wrap">
              <div className="flex items-center gap-2 font-bold text-slate-900 text-sm">
                <FileText className="w-4 h-4 text-blue-600" />
                <span>Gói Dữ Liệu Chuẩn Toàn Hệ Thống (JSON)</span>
              </div>
              <span className="px-2 py-0.5 rounded-full text-[10px] font-extrabold bg-blue-100 text-blue-800">
                Khuyên dùng cập nhật Vercel
              </span>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Xuất nguyên vẹn 100% toàn bộ hệ thống (Ma trận T6–T12, Nhật ký BG/RO, Slide 1–6, Chất lượng 4M, Vật tư hỏng, Định mức, Khóa tháng & Chốt tuần). Trên <b>baocaogiaobantuan.vercel.app</b>, mở <b>Dữ Liệu Hệ Thống</b> và chọn <b>Up / Nhập JSON</b> (hoặc dán chuỗi JSON).
            </p>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5 pt-1">
              <button
                type="button"
                onClick={handleExportJSON}
                disabled={loading}
                className="flex items-center justify-center gap-2 bg-blue-600 hover:bg-blue-700 active:bg-blue-800 text-white font-bold text-xs py-2.5 px-3 rounded-xl shadow-xs transition cursor-pointer disabled:opacity-50"
              >
                <Download className="w-4 h-4" />
                <span>Tải File JSON</span>
              </button>

              <button
                type="button"
                onClick={handleCopyJSON}
                disabled={loading}
                className="flex items-center justify-center gap-2 bg-indigo-600 hover:bg-indigo-700 active:bg-indigo-800 text-white font-bold text-xs py-2.5 px-3 rounded-xl shadow-xs transition cursor-pointer disabled:opacity-50"
              >
                {copiedJson ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4" />}
                <span>{copiedJson ? 'Đã Copy JSON' : 'Copy Toàn Bộ JSON'}</span>
              </button>

              <label className="flex items-center justify-center gap-2 bg-slate-700 hover:bg-slate-800 text-white font-bold text-xs py-2.5 px-3 rounded-xl shadow-xs transition cursor-pointer">
                <Upload className="w-4 h-4" />
                <span>Up / Nhập File JSON</span>
                <input
                  type="file"
                  accept=".json"
                  onChange={handleImportJSON}
                  disabled={loading}
                  className="hidden"
                />
              </label>
            </div>

            <div className="pt-1">
              <button
                type="button"
                onClick={() => setShowPasteBox((v) => !v)}
                className="inline-flex items-center gap-1.5 text-xs font-bold text-blue-700 hover:text-blue-900 cursor-pointer"
              >
                <ClipboardPaste className="w-3.5 h-3.5" />
                <span>{showPasteBox ? 'Ẩn ô dán JSON' : 'Hoặc dán trực tiếp chuỗi JSON để nạp nhanh'}</span>
              </button>

              {showPasteBox && (
                <div className="mt-2.5 space-y-2">
                  <textarea
                    value={pasteText}
                    onChange={(e) => setPasteText(e.target.value)}
                    placeholder="Dán toàn bộ nội dung JSON đã sao chép vào đây..."
                    rows={4}
                    className="w-full rounded-xl border border-blue-200 bg-white p-2.5 text-xs font-mono text-slate-800 focus:outline-hidden focus:ring-2 focus:ring-blue-500"
                  />
                  <button
                    type="button"
                    onClick={handleApplyPastedJSON}
                    disabled={!pasteText.trim()}
                    className="px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold transition cursor-pointer disabled:opacity-50"
                  >
                    Nạp Dữ Liệu JSON Ngay
                  </button>
                </div>
              )}
            </div>
          </div>

          {/* Option 2: Full System Excel Export / Import */}
          <div className="bg-slate-50 border border-slate-200 rounded-2xl p-4 space-y-3">
            <div className="flex items-center gap-2 font-bold text-slate-800 text-sm">
              <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
              <span>Dữ Liệu Hệ Thống (Excel Multi-Sheet .xlsx)</span>
            </div>
            <p className="text-xs text-slate-500 leading-relaxed">
              Bao gồm đầy đủ 16 sheet: Cấu hình, Nhật ký BG & RO, Chất lượng hàng ngày, Vật tư hỏng (RO & BG), Lịch sử tháng, Ma trận T6–T12/2026, Slide 1–6, Định mức & Snapshot toàn hệ thống chống cắt dữ liệu.
            </p>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 pt-1">
              <button
                type="button"
                onClick={handleExportExcel}
                disabled={loading}
                className="flex items-center justify-center gap-2 bg-emerald-600 hover:bg-emerald-700 active:bg-emerald-800 text-white font-bold text-xs py-2.5 px-4 rounded-xl shadow-xs transition cursor-pointer disabled:opacity-50"
              >
                {loading ? <RefreshCw className="w-4 h-4 animate-spin" /> : <Download className="w-4 h-4" />}
                <span>Xuất Excel Toàn Hệ Thống</span>
              </button>

              <label className="flex items-center justify-center gap-2 bg-teal-600 hover:bg-teal-700 active:bg-teal-800 text-white font-bold text-xs py-2.5 px-4 rounded-xl shadow-xs transition cursor-pointer">
                {loading ? <RefreshCw className="w-4 h-4 animate-spin" /> : <Upload className="w-4 h-4" />}
                <span>Up / Nhập Excel</span>
                <input
                  type="file"
                  accept=".xlsx,.xls"
                  onChange={handleImportExcel}
                  disabled={loading}
                  className="hidden"
                />
              </label>
            </div>
          </div>
        </div>

        {/* Footer */}
        <div className="bg-slate-50 border-t border-slate-200 px-6 py-3 flex justify-end shrink-0">
          <button
            onClick={onClose}
            className="px-4 py-2 text-xs font-bold text-slate-600 hover:bg-slate-200/80 rounded-xl transition cursor-pointer"
          >
            Đóng
          </button>
        </div>
      </div>
    </div>
  );
};
