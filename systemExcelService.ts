import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import { StorageService } from './storage';

const EXCEL_CHUNK_SIZE = 28000;

function writeChunkedJsonSheet(workbook: ExcelJS.Workbook, sheetName: string, jsonObj: any) {
  const ws = workbook.addWorksheet(sheetName);
  ws.addRow(['CHUNK', 'DATA']);
  const str = JSON.stringify(jsonObj);
  for (let i = 0, idx = 0; i < str.length; i += EXCEL_CHUNK_SIZE, idx++) {
    ws.addRow([idx, str.slice(i, i + EXCEL_CHUNK_SIZE)]);
  }
  ws.getColumn(1).width = 12;
  ws.getColumn(2).width = 120;
}

function readChunkedJsonSheet(workbook: XLSX.WorkBook, sheetName: string): any | null {
  const ws = workbook.Sheets[sheetName];
  if (!ws) return null;
  const rows: any[] = XLSX.utils.sheet_to_json(ws);
  if (!rows || rows.length === 0) return null;
  rows.sort((a, b) => (Number(a['CHUNK']) || 0) - (Number(b['CHUNK']) || 0));
  const combined = rows.map(r => (r['DATA'] !== undefined ? String(r['DATA']) : '')).join('');
  if (!combined) return null;
  try {
    return JSON.parse(combined);
  } catch {
    return null;
  }
}

function addObjectArraySheet(workbook: ExcelJS.Workbook, sheetName: string, records: any[]) {
  const ws = workbook.addWorksheet(sheetName);
  if (!records || records.length === 0) return;
  const headers: string[] = Array.from(
    records.reduce((set, rec) => {
      if (rec && typeof rec === 'object') {
        Object.keys(rec).forEach(k => set.add(k));
      }
      return set;
    }, new Set<string>())
  );
  ws.addRow(headers);
  records.forEach(r => {
    ws.addRow(headers.map(h => (r && r[h] !== undefined ? r[h] : '')));
  });
}

/**
 * Xuất toàn bộ dữ liệu hệ thống ra một file Excel đa sheet đầy đủ nhất
 */
export async function exportSystemExcel(): Promise<void> {
  const workbook = new ExcelJS.Workbook();
  const fullBackup = StorageService.exportFullBackup();

  // 1. Sheet: Thống kê & Cấu hình (Thresholds)
  const wsConfig = workbook.addWorksheet('Cau_Hinh');
  const thresholds = StorageService.getThresholds();
  wsConfig.addRow(['THAM SỐ', 'GIÁ TRỊ', 'MÔ TẢ']);
  wsConfig.addRow(['minAttendanceRate', thresholds.minAttendanceRate, 'Tỉ lệ đi làm tối thiểu (%)']);
  wsConfig.addRow(['minProductivityRate', thresholds.minProductivityRate, 'NSLĐ tối thiểu (%)']);
  wsConfig.addRow(['maxDefectCostPerDay', thresholds.maxDefectCostPerDay, 'Hàng hỏng tối đa (VNĐ)']);
  wsConfig.addRow(['maxErrorRate', thresholds.maxErrorRate, 'Lỗi thao tác tối đa (%)']);
  wsConfig.addRow(['autoExportTime', thresholds.autoExportTime, 'Giờ xuất báo cáo tự động']);
  wsConfig.addRow(['autoExportPdfAtEndOfDay', thresholds.autoExportPdfAtEndOfDay ? '1' : '0', 'Tự động xuất PDF cuối ngày']);
  wsConfig.getColumn(1).width = 28;
  wsConfig.getColumn(2).width = 18;
  wsConfig.getColumn(3).width = 45;

  // 2. Sheet: Báo cáo Năng suất BG (DCBG Records)
  addObjectArraySheet(workbook, 'Nhat_Ky_DCBG', StorageService.getDCBGRecords());

  // 3. Sheet: Báo cáo Năng suất RO (DCRO Records)
  addObjectArraySheet(workbook, 'Nhat_Ky_DCRO', StorageService.getDCRORecords());

  // 4. Sheet: Dữ liệu Chất lượng (Slide 2 Quality Records)
  const wsQuality = workbook.addWorksheet('Chat_Luong_Hang_Ngay');
  const qualityData = StorageService.getSlide2Quality();
  if (qualityData.dailyRecords && qualityData.dailyRecords.length > 0) {
    wsQuality.addRow([
      'Ngày', 'Tuần',
      'RO_VT', 'RO_Loi4M', 'RO_DMVT', 'RO_SL',
      'BG_VT', 'BG_Loi4M', 'BG_DMVT', 'BG_SL',
      'PXLR_VT', 'PXLR_Loi4M', 'PXLR_DMVT', 'PXLR_SL'
    ]);
    qualityData.dailyRecords.forEach(r => {
      wsQuality.addRow([
        r.date, r.week,
        r.ro.vatTu, r.ro.totalLoi4M, r.ro.dmVatTu, r.ro.sanLuong ?? '',
        r.bg.vatTu, r.bg.totalLoi4M, r.bg.dmVatTu, r.bg.sanLuong ?? '',
        r.pxlr.vatTu, r.pxlr.totalLoi4M, r.pxlr.dmVatTu, (r.pxlr as any).sanLuong ?? ''
      ]);
    });
  }

  // 5. Sheet: Danh sách vật tư hỏng (RO)
  const defectData = StorageService.getSlide3DefectCost();
  addObjectArraySheet(workbook, 'Vat_Tu_Hong_RO', defectData.itemsRO);

  // 6. Sheet: Danh sách vật tư hỏng (BG)
  addObjectArraySheet(workbook, 'Vat_Tu_Hong_BG', defectData.itemsBG);

  // 7. Sheet: Lịch sử Năng suất Tháng
  addObjectArraySheet(workbook, 'Lich_Su_Thang', StorageService.getMonthlyHistory());

  // 8. Sheet: Ma trận Năng suất (BG & RO) - Đầy đủ tất cả các tháng 6..12/2026 và các tháng khác (chỉ xuất key ma trận chuẩn, không xuất cờ _migrated_v2)
  const wsMatrices = workbook.addWorksheet('Ma_Tran_Thang');
  wsMatrices.addRow(['Loại', 'Năm', 'Tháng', 'Dữ liệu JSON']);
  const exportedMatrixKeys = new Set<string>();

  [5, 6, 7, 8, 9, 10, 11].forEach((mIdx) => {
    const mNum = mIdx + 1;
    const roKey = `pxlr_matrix_ro_v1_2026_${mNum}`;
    const bgKey = `pxlr_matrix_bg_v1_2026_${mNum}`;
    const roCols = StorageService.getMatrixROForMonth(2026, mIdx);
    const bgCols = StorageService.getMatrixBGForMonth(2026, mIdx);
    wsMatrices.addRow(['RO', '2026', String(mNum), JSON.stringify(roCols)]);
    wsMatrices.addRow(['BG', '2026', String(mNum), JSON.stringify(bgCols)]);
    exportedMatrixKeys.add(roKey);
    exportedMatrixKeys.add(bgKey);
  });

  for (let i = 0; i < localStorage.length; i++) {
    const key = localStorage.key(i);
    if (!key || exportedMatrixKeys.has(key)) continue;
    const match = key.match(/^pxlr_matrix_(bg|ro)_v1_(\d{4})_(\d{1,2})$/);
    if (match) {
      const type = match[1].toUpperCase();
      const year = match[2];
      const month = match[3];
      const data = localStorage.getItem(key);
      if (data && data.trim().startsWith('[')) {
        wsMatrices.addRow([type, year, month, data]);
      }
    }
  }
  wsMatrices.getColumn(4).width = 100;

  // 9. Sheet: Slide 1 (NSLD)
  const wsSlide1 = workbook.addWorksheet('Slide1_NSLD');
  const slide1 = StorageService.getSlide1NSLD();
  wsSlide1.addRow(['KEY', 'JSON_DATA']);
  wsSlide1.addRow(['slide1_nsld', JSON.stringify(slide1)]);

  // 10. Sheet: Slide 4 (Production Target)
  const wsSlide4 = workbook.addWorksheet('Slide4_Target');
  const slide4 = StorageService.getSlide4ProductionTarget();
  wsSlide4.addRow(['KEY', 'JSON_DATA']);
  wsSlide4.addRow(['slide4_target', JSON.stringify(slide4)]);

  // 11. Sheet: Slide 5 (Production Plan)
  const wsSlide5 = workbook.addWorksheet('Slide5_Plan');
  const slide5 = StorageService.getSlide5ProductionPlan();
  wsSlide5.addRow(['KEY', 'JSON_DATA']);
  wsSlide5.addRow(['slide5_plan', JSON.stringify(slide5)]);

  // 12. Sheet: Slide 6 (Task Plan)
  const wsSlide6 = workbook.addWorksheet('Slide6_TaskPlan');
  const slide6 = StorageService.getSlide6TaskPlan();
  wsSlide6.addRow(['KEY', 'JSON_DATA']);
  wsSlide6.addRow(['slide6_taskplan', JSON.stringify(slide6)]);

  // 13. Sheet: Slide 2 Full (Chat luong & dinh muc 4M day du)
  writeChunkedJsonSheet(workbook, 'Slide2_ChatLuong_Full', qualityData);

  // 14. Sheet: Slide 3 Full (Chi phi hu hong & tong hop tuan/thang)
  writeChunkedJsonSheet(workbook, 'Slide3_ChiPhi_Full', defectData);

  // 15. Sheet: Cau hinh mo rong (Global Norms, Khoa thang, Chot tuan, RMA, Alerts)
  writeChunkedJsonSheet(workbook, 'Cau_Hinh_Mo_Rong', {
    GLOBAL_NORMS: fullBackup.GLOBAL_NORMS,
    LOCKED_MONTHS: fullBackup.LOCKED_MONTHS,
    CUSTOM_WEEK_CUTOFFS: fullBackup.CUSTOM_WEEK_CUTOFFS,
    WEEK_LABEL_MODE: fullBackup.WEEK_LABEL_MODE,
    WEEKLY_DCBG: fullBackup.WEEKLY_DCBG,
    MONTHLY_NSLD_DCBG: fullBackup.MONTHLY_NSLD_DCBG,
    DAILY_NSLD_RMA: fullBackup.DAILY_NSLD_RMA,
    ALERTS: fullBackup.ALERTS,
  });

  // 16. Sheet: Full Snapshot JSON (Dam bao 100% khong that thoat bat ky truong du lieu nao)
  writeChunkedJsonSheet(workbook, 'He_Thong_Full_JSON', fullBackup);

  // Ghi file
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = window.URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `he_thong_pxlr_full_${new Date().toISOString().slice(0, 10)}.xlsx`;
  a.click();
  window.URL.revokeObjectURL(url);
}

/**
 * Nhập dữ liệu hệ thống từ file Excel
 */
export async function importSystemExcel(file: File): Promise<{ success: boolean; message: string }> {
  return new Promise((resolve) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        const workbook = XLSX.read(data, { type: 'binary' });

        // Ưu tiên phục hồi nguyên vẹn từ He_Thong_Full_JSON nếu có (không mất bất kỳ trường nào)
        const fullJson = readChunkedJsonSheet(workbook, 'He_Thong_Full_JSON');
        if (fullJson && typeof fullJson === 'object') {
          const ok = StorageService.importBackup(fullJson);
          if (ok) {
            resolve({ success: true, message: 'Đã phục hồi toàn bộ 100% dữ liệu hệ thống từ Excel thành công!' });
            return;
          }
        }

        // 1. Phục hồi Thresholds
        const wsConfig = workbook.Sheets['Cau_Hinh'];
        if (wsConfig) {
          const rows: any[] = XLSX.utils.sheet_to_json(wsConfig);
          const thresholds = StorageService.getThresholds();
          rows.forEach(r => {
            const key = r['THAM SỐ'];
            const val = r['GIÁ TRỊ'];
            if (key === 'minAttendanceRate') thresholds.minAttendanceRate = parseFloat(val);
            if (key === 'minProductivityRate') thresholds.minProductivityRate = parseFloat(val);
            if (key === 'maxDefectCostPerDay') thresholds.maxDefectCostPerDay = parseFloat(val);
            if (key === 'maxErrorRate') thresholds.maxErrorRate = parseFloat(val);
            if (key === 'autoExportTime') thresholds.autoExportTime = String(val);
            if (key === 'autoExportPdfAtEndOfDay') thresholds.autoExportPdfAtEndOfDay = val === '1' || val === true || val === 'true';
          });
          StorageService.saveThresholds(thresholds);
        }

        // 2. Phục hồi Cấu hình mở rộng nếu có
        const extConfig = readChunkedJsonSheet(workbook, 'Cau_Hinh_Mo_Rong');
        if (extConfig && typeof extConfig === 'object') {
          if (extConfig.GLOBAL_NORMS) StorageService.saveGlobalNorms(extConfig.GLOBAL_NORMS);
          if (extConfig.LOCKED_MONTHS) StorageService.saveLockedMonths(extConfig.LOCKED_MONTHS);
          if (extConfig.CUSTOM_WEEK_CUTOFFS) {
            localStorage.setItem('pxlr_custom_week_cutoffs_v1', JSON.stringify(extConfig.CUSTOM_WEEK_CUTOFFS));
          }
          if (extConfig.WEEK_LABEL_MODE) StorageService.saveWeekLabelMode(extConfig.WEEK_LABEL_MODE);
          if (extConfig.WEEKLY_DCBG) StorageService.saveWeeklyDCBG(extConfig.WEEKLY_DCBG);
          if (extConfig.MONTHLY_NSLD_DCBG) StorageService.saveMonthlyNSLDDCBG(extConfig.MONTHLY_NSLD_DCBG);
          if (extConfig.DAILY_NSLD_RMA) StorageService.saveDailyNSLDRMA(extConfig.DAILY_NSLD_RMA);
          if (extConfig.ALERTS) StorageService.saveAlerts(extConfig.ALERTS);
        }

        // 3. Phục hồi DCBG
        const wsDCBG = workbook.Sheets['Nhat_Ky_DCBG'];
        if (wsDCBG) {
          const records = XLSX.utils.sheet_to_json(wsDCBG);
          StorageService.saveDCBGRecords(records as any);
        }

        // 4. Phục hồi DCRO
        const wsDCRO = workbook.Sheets['Nhat_Ky_DCRO'];
        if (wsDCRO) {
          const records = XLSX.utils.sheet_to_json(wsDCRO);
          StorageService.saveDCRORecords(records as any);
        }

        // 5. Phục hồi Quality (ưu tiên Slide2_ChatLuong_Full)
        const slide2Full = readChunkedJsonSheet(workbook, 'Slide2_ChatLuong_Full');
        if (slide2Full && typeof slide2Full === 'object') {
          StorageService.saveSlide2Quality(slide2Full);
        } else {
          const wsQuality = workbook.Sheets['Chat_Luong_Hang_Ngay'];
          if (wsQuality) {
            const rows: any[] = XLSX.utils.sheet_to_json(wsQuality);
            const qualityData = StorageService.getSlide2Quality();
            qualityData.dailyRecords = rows.map(r => ({
              id: `imported-${r['Ngày']}`,
              date: r['Ngày'],
              dayLabel: String(r['Ngày']).split('-').slice(1).reverse().join('/'),
              week: r['Tuần'],
              month: 'T' + parseInt(String(r['Ngày']).split('-')[1], 10),
              ro: { vatTu: r['RO_VT'], totalLoi4M: r['RO_Loi4M'], dmVatTu: r['RO_DMVT'], ...(r['RO_SL'] !== '' && r['RO_SL'] !== undefined ? { sanLuong: Number(r['RO_SL']) } : {}) },
              bg: { vatTu: r['BG_VT'], totalLoi4M: r['BG_Loi4M'], dmVatTu: r['BG_DMVT'], ...(r['BG_SL'] !== '' && r['BG_SL'] !== undefined ? { sanLuong: Number(r['BG_SL']) } : {}) },
              pxlr: { vatTu: r['PXLR_VT'], totalLoi4M: r['PXLR_Loi4M'], dmVatTu: r['PXLR_DMVT'], ...(r['PXLR_SL'] !== '' && r['PXLR_SL'] !== undefined ? { sanLuong: Number(r['PXLR_SL']) } : {}) }
            })) as any;
            StorageService.saveSlide2Quality(qualityData);
          }
        }

        // 6. Phục hồi Defects (ưu tiên Slide3_ChiPhi_Full)
        const slide3Full = readChunkedJsonSheet(workbook, 'Slide3_ChiPhi_Full');
        if (slide3Full && typeof slide3Full === 'object') {
          StorageService.saveSlide3DefectCost(slide3Full);
        } else {
          const wsDefectsRO = workbook.Sheets['Vat_Tu_Hong_RO'];
          const wsDefectsBG = workbook.Sheets['Vat_Tu_Hong_BG'];
          if (wsDefectsRO || wsDefectsBG) {
            const defectData = StorageService.getSlide3DefectCost();
            if (wsDefectsRO) defectData.itemsRO = XLSX.utils.sheet_to_json(wsDefectsRO) as any;
            if (wsDefectsBG) defectData.itemsBG = XLSX.utils.sheet_to_json(wsDefectsBG) as any;
            StorageService.saveSlide3DefectCost(defectData);
          }
        }

        // 7. Phục hồi History
        const wsHistory = workbook.Sheets['Lich_Su_Thang'];
        if (wsHistory) {
          const history = XLSX.utils.sheet_to_json(wsHistory);
          StorageService.saveMonthlyHistory(history as any);
        }

        // 8. Phục hồi Ma trận (kèm bảo vệ chống dữ liệu rác '1')
        const wsMatrices = workbook.Sheets['Ma_Tran_Thang'];
        if (wsMatrices) {
          const rows: any[] = XLSX.utils.sheet_to_json(wsMatrices);
          rows.forEach(r => {
            const type = String(r['Loại'] || '').toLowerCase();
            const year = r['Năm'];
            const month = r['Tháng'];
            const jsonData = r['Dữ liệu JSON'];
            if ((type === 'ro' || type === 'bg') && year && month && typeof jsonData === 'string' && jsonData.trim().startsWith('[')) {
              const key = `pxlr_matrix_${type}_v1_${year}_${month}`;
              localStorage.setItem(key, jsonData);
              if (type === 'ro') {
                localStorage.setItem(`${key}_migrated_v2`, '1');
                localStorage.setItem(`${key}_w44_seeded_v1`, '1');
              } else {
                localStorage.setItem(`${key}_migrated_v2`, '1');
              }
            }
          });
        }

        // 9. Phục hồi Slide 1
        const wsSlide1 = workbook.Sheets['Slide1_NSLD'];
        if (wsSlide1) {
          const rows: any[] = XLSX.utils.sheet_to_json(wsSlide1);
          rows.forEach(r => {
            if (r['KEY'] === 'slide1_nsld' && r['JSON_DATA']) {
              try { StorageService.saveSlide1NSLD(JSON.parse(r['JSON_DATA'])); } catch {}
            }
          });
        }

        // 10. Phục hồi Slide 4
        const wsSlide4 = workbook.Sheets['Slide4_Target'];
        if (wsSlide4) {
          const rows: any[] = XLSX.utils.sheet_to_json(wsSlide4);
          rows.forEach(r => {
            if (r['KEY'] === 'slide4_target' && r['JSON_DATA']) {
              try { StorageService.saveSlide4ProductionTarget(JSON.parse(r['JSON_DATA'])); } catch {}
            }
          });
        }

        // 11. Phục hồi Slide 5
        const wsSlide5 = workbook.Sheets['Slide5_Plan'];
        if (wsSlide5) {
          const rows: any[] = XLSX.utils.sheet_to_json(wsSlide5);
          rows.forEach(r => {
            if (r['KEY'] === 'slide5_plan' && r['JSON_DATA']) {
              try { StorageService.saveSlide5ProductionPlan(JSON.parse(r['JSON_DATA'])); } catch {}
            }
          });
        }

        // 12. Phục hồi Slide 6
        const wsSlide6 = workbook.Sheets['Slide6_TaskPlan'];
        if (wsSlide6) {
          const rows: any[] = XLSX.utils.sheet_to_json(wsSlide6);
          rows.forEach(r => {
            if (r['KEY'] === 'slide6_taskplan' && r['JSON_DATA']) {
              try { StorageService.saveSlide6TaskPlan(JSON.parse(r['JSON_DATA'])); } catch {}
            }
          });
        }

        if (typeof window !== 'undefined') {
          window.dispatchEvent(new CustomEvent('production-data-updated', { detail: { type: 'system-excel-imported' } }));
        }

        resolve({ success: true, message: 'Đã phục hồi toàn bộ dữ liệu hệ thống thành công!' });
      } catch (err: any) {
        resolve({ success: false, message: 'Lỗi khi nhập file Excel hệ thống: ' + err.message });
      }
    };
    reader.readAsBinaryString(file);
  });
}
