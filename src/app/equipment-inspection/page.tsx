'use client';

import { verifyAndConsumeSeals } from '@/lib/sealVerification';
import { useLanguage } from '@/components/LanguageProvider';
import { useAuth } from '@/components/AuthProvider';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import { createClient } from '@supabase/supabase-js';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import {
  Plus,
  Search,
  CheckCircle2,
  Clock,
  AlertTriangle,
  FileText,
  Eye,
  Printer,
  Lock,
  Unlock,
  Trash2,
  Link2,
  Camera,
  Upload,
  X,
  Clipboard,
  Save,
  ArrowLeft,
} from 'lucide-react';

const supabase = createClient(
  process.env.NEXT_PUBLIC_SUPABASE_URL!,
  process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY!
);

interface LoadPlanRow {
  id?: number;
  invoice_no?: string;
  factory_po_number?: string;
  factory_po?: string;
  nexus_po?: string;
  po_number?: string;
  buyer_item_number?: string | null;
  art_no?: string;
  sku?: string;
  quantity_prs?: number | string;
  qty?: number | string;
  ctns?: number | string;
  destination_country?: string;
  final_destination_nxs?: string;
  final_destination?: string;
  vendor_booking_no?: string;
  nexus_booking_tp?: string;
  shipment_method?: string;
  container_no?: string;
  truck_no?: string;
  seal_no?: string;
  exit_factory?: string;
  exit_factory_date?: string;
  ex_factory_date?: string;
  cutoff_time?: string;
  swed_month?: string;
  swed?: string;
  customer_po?: string;
  customer_buyer_item?: string;
}

interface PoItem {
  factory_po: string;
  nexus_po: string;
  buyer_item_number: string;
  quantity: number;
  ctns: number;
  customer_po?: string;
  customer_buyer_item?: string;
}

function splitTwoSeals(raw1: unknown, raw2: unknown): [string, string] {
  const combined = [raw1, raw2]
    .map((v) => String(v ?? '').trim())
    .filter((v) => v && !/^n\/?a$/i.test(v))
    .join(' / ');
  if (!combined) return ['', ''];
  const tokens = combined
    .split(/[,;./\s]+/)
    .map((s) => s.trim())
    .filter((s) => s && !/^n\/?a$/i.test(s));
  if (tokens.length <= 1) return [tokens[0] || '', ''];
  return [tokens[0], tokens.slice(1).join(' / ')];
}
function parseContTruckAndSeals(rawCont: unknown, rawTruck: unknown, rawSeal: unknown) {
  const contText = String(rawCont ?? '').trim();
  const truckText = String(rawTruck ?? '').trim();
  const cleanCont = contText.replace(/\s+/g, '').toUpperCase();
  const isEmptyOrNA = (v: string) => !v || /^n\/?a$/i.test(v);

  let equipNo = '';
  let trailerNo = '';

  if (!isEmptyOrNA(contText)) {
    if (/^[A-Z]{4}\d{7}$/.test(cleanCont)) {
      equipNo = cleanCont;
      trailerNo = isEmptyOrNA(truckText) ? '' : truckText;
    } else {
      trailerNo = contText;
    }
  } else if (!isEmptyOrNA(truckText)) {
    trailerNo = truckText;
  }

  const sealText = String(rawSeal ?? '').trim();
  const seals = isEmptyOrNA(sealText)
    ? []
    : sealText.split(/[,;./]+/).map((s) => s.trim()).filter((s) => s && !/^n\/?a$/i.test(s));

  const seal1 = seals[0] || '';
  const seal2 = seals.length > 1 ? seals.slice(1).join(' / ') : '';

  return {
    trailer_no: trailerNo,
    equipment_no_seal: [equipNo, seal1, seal2].join(' | '),
  };
}

interface EquipmentReport {
  id?: string;
  invoice_no: string;
  tp_number: string;
  vendor_booking_no: string;
  destination_country: string;
  final_destination: string;
  manufacturer_name: string;
  driver_name_tel: string;
  trailer_no: string;
  equipment_no_seal: string;
  equipment_type: string;
  shipment_method: string;
  ex_factory_date: string;
  cutoff_time: string;
  report_date: string;
  ctns: number;
  quantity_prs: number;
  remark: string;
  status: 'Draft' | 'Completed';
  is_locked: boolean;
  updated_by: string;
  checklist_ii: Record<string, { status: 'PASS' | 'FAIL'; remark: string }>;
  checklist_iii: Record<string, { status: 'PASS' | 'FAIL'; remark: string }>;
  photos: Record<string, [string, string]>;
  po_items: PoItem[];
  updated_at?: string;
}

const CHECKLIST_II = [
  {
    id: 'c1',
    en: '1. Container Number & Door Check\n• Container numbers inside & outside match the documentation\n• Doors operate properly',
    vi: '1. Kiểm tra số container và cửa\n• Số container ở bên trong và bên ngoài khớp với chứng từ\n• Các cửa hoạt động bình thường',
  },
  {
    id: 'c2',
    en: '2. Outside / Undercarriage\n• No deformation or damage (holes, repairs)\n• Support beams are visible',
    vi: '2. Bên ngoài / Gầm xe\n• Không bị biến dạng hoặc hư hại (thủng, đã qua sửa chữa)\n• Có thể nhìn thấy các dầm đỡ',
  },
  {
    id: 'c3',
    en: '3. Water Spraying Test\n• Spray water for 5 minutes\n• Wait 15 minutes to check & ensure no water leaks inside',
    vi: '3. Thử nghiệm phun nước\n• Phun nước trong 5 phút\n• Chờ 15 phút để kiểm tra và đảm bảo không có nước rò rỉ vào bên trong (Không áp dụng đối với xe tải)',
  },
  {
    id: 'c4',
    en: '4. Light Leakage Test\n• 1 person inside with door closed to check for light leaks\n• 1 person outside to ensure safety',
    vi: '4. Kiểm tra rò rỉ ánh sáng\n• 1 người ở bên trong, đóng cửa lại để kiểm tra xem có ánh sáng lọt vào không\n• 1 người ở bên ngoài để đảm bảo an toàn',
  },
  {
    id: 'c5',
    en: '5. Front Wall\n• Blocks and vents at top left and right corners are visible\n• Ensure no unusual repairs',
    vi: '5. Vách trước\n• Có thể nhìn thấy các khối và lỗ thông gió ở các góc trên bên trái và bên phải\n• Đảm bảo không có các sửa chữa bất thường nào',
  },
  {
    id: 'c6',
    en: '6. Inside Left & Right Walls\n• No holes, dirt, or cracks\n• Repairs to inside walls must also be visible on the outside, with no breaks',
    vi: '6. Các vách bên trái & bên phải (phía trong)\n• Không có lỗ hổng, vết bẩn hoặc vết nứt\n• Các vị trí sửa chữa trên vách tường phía trong cũng phải thể hiện rõ ở phía ngoài, đảm bảo không có chỗ đứt gãy',
  },
  {
    id: 'c7',
    en: '7. Floor and Ceiling\n• Clean & dry\n• No oil stains, chemical residue, no nails',
    vi: '7. Sàn và trần nhà\n• Sạch sẽ & khô ráo\n• Không có vết dầu, dư lượng hóa chất, không có đinh',
  },
  {
    id: 'c8',
    en: '8. Humidity < 12%\n• Relative humidity limit: < 12%\n• Record humidity floor, ceiling, front walls',
    vi: '8. Độ ẩm < 12%\n• Giới hạn độ ẩm tương đối: < 12%\n• Ghi lại độ ẩm tại sàn, trần và các bức tường phía trước',
  },
];

const CHECKLIST_III = [
  {
    id: 'p1',
    en: '1. Loading is proper and stable. If the cargo does not fill the container, step-down (ladder) loading from the door is required',
    vi: '1. Đóng hàng theo thứ tự PO, nếu có chổ trống chưa đóng hết ở trong container/ xe thì phải đóng theo mô hình bậc thang',
    failAction: 'Unload all cartons and reload them properly / Lấy toàn bộ hàng xuống và đóng lại từ đầu theo đúng yêu cầu',
  },
  {
    id: 'p2',
    en: '2. Larger cartons are placed below smaller ones',
    vi: '2. Thùng to đặt phía dưới thùng bé',
    failAction: 'Rearrange cartons / Điều chỉnh lại cho đúng',
  },
  {
    id: 'p3',
    en: '3. All goods are loaded into the container according to the shipping plan',
    vi: '3. Tất cả hàng hoá đóng trong xe/ container phải đúng theo kế hoạch xuất hàng',
    failAction: 'Review the loading plan and identify discrepancies for future improvement',
  },
  {
    id: 'p4',
    en: '4. Packing list is provided to the driver after loading',
    vi: '4. Đóng xong hàng phải gửi packing list cho tài xế',
    failAction: 'Packing list must be available and attached to the goods when leaving the factory',
  },
  {
    id: 'p5',
    en: '5. All doors are closed and locked securely',
    vi: '5. Tất cả cửa đều phải được đóng và khoá an toàn',
    failAction: 'Ensure container/truck doors are properly closed. If not, inform Import & Export Leader immediately.',
  },
  {
    id: 'p6',
    en: '6. Seal lock is attached to the doors immediately after loading is completed (Seal number must match Packing List & Customs Docs)',
    vi: '6. Kẹp chì phải được niêm phong ở cửa ngay khi hàng được đóng xong (Số kẹp chì phải khớp với packing list và chứng từ Hải Quan)',
    failAction: 'Inform the Import & Export Leader for seal adjustment if mismatch.',
  },
];

const PHOTO_GROUPS = [
  { section: 'IV. EMPTY EQUIPMENT INSPECTION PHOTOS', id: 'ph1', label: '1. Equipment & Trailer Number Check', vi: 'Kiểm tra Số cont/số xe' },
  { section: 'IV. EMPTY EQUIPMENT INSPECTION PHOTOS', id: 'ph2', label: '2. Outside Left & Right Walls Check', vi: 'Kiểm tra Vách trái-phải bên ngoài' },
  { section: 'IV. EMPTY EQUIPMENT INSPECTION PHOTOS', id: 'ph3', label: '3. Light Leakage Test', vi: 'Kiểm tra lọt ánh sáng' },
  { section: 'IV. EMPTY EQUIPMENT INSPECTION PHOTOS', id: 'ph4', label: '4. Water Spray Test', vi: 'Kiểm tra độ kín nước' },
  { section: 'IV. EMPTY EQUIPMENT INSPECTION PHOTOS', id: 'ph5', label: '5. Top & Bottom Corners', vi: 'Kiểm tra các góc trên-dưới' },
  { section: 'IV. EMPTY EQUIPMENT INSPECTION PHOTOS', id: 'ph6', label: '6. Inside Left & Right Walls Check', vi: 'Kiểm tra vách trái-phải bên trong' },
  { section: 'IV. EMPTY EQUIPMENT INSPECTION PHOTOS', id: 'ph7', label: '7. Floor & Ceiling Check', vi: 'Kiểm tra trần-sàn' },
  { section: 'IV. EMPTY EQUIPMENT INSPECTION PHOTOS', id: 'ph8', label: '8. Humidity Check Inside Equipment', vi: 'Kiểm tra độ ẩm bên trong phương tiện' },
  { section: 'V. EQUIPMENT LOADING PHOTOS', id: 'ph9', label: '9. Apply Micro-Pak', vi: 'Gói chống ẩm kèm theo' },
  { section: 'V. EQUIPMENT LOADING PHOTOS', id: 'ph10', label: '10. Half-Loaded Equipment (50%)', vi: 'Đóng hàng 50%' },
  { section: 'V. EQUIPMENT LOADING PHOTOS', id: 'ph11', label: '11. Fully Loaded Equipment (100%)', vi: 'Đóng hàng 100%' },
  { section: 'V. EQUIPMENT LOADING PHOTOS', id: 'ph12', label: '12. Finished Equipment Seal', vi: 'Khóa seal' },
];

const toNum = (v: any) => {
  const n = Number(String(v ?? '').replace(/,/g, '').trim());
  return Number.isFinite(n) ? n : 0;
};

const getInvNo = (r: LoadPlanRow) => String(r.invoice_no ?? (r as any).invoice_number ?? '').trim();
const getDateOnly = (v: any) => {
  if (!v) return '';
  const s = String(v).trim();
  const m = s.match(/^\d{4}-\d{2}-\d{2}/);
  return m ? m[0] : s.slice(0, 10);
};

const isEligibleMethod = (method?: string) => {
  const m = String(method ?? '').trim().toUpperCase();
  if (!m) return false;
  if (m.includes('PRIVATE') || m.includes('PARCEL') || m.includes('COURIER')) return false;
  return m.includes('AIR') || m.includes('LCL') || m.includes('FCL') || m.includes('OCEAN') || m.includes('SEA');
};

const buildDefaultChecklist = (items: { id: string }[]) => {
  const obj: Record<string, { status: 'PASS' | 'FAIL'; remark: string }> = {};
  for (const it of items) obj[it.id] = { status: 'PASS', remark: '' };
  return obj;
};

const buildDefaultPhotos = () => {
  const obj: Record<string, [string, string]> = {};
  for (const g of PHOTO_GROUPS) obj[g.id] = ['', ''];
  return obj;
};

const compressImageToDataUrl = (file: File): Promise<string> =>
  new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const canvas = document.createElement('canvas');
        const maxW = 1024;
        const scale = img.width > maxW ? maxW / img.width : 1;
        canvas.width = Math.round(img.width * scale);
        canvas.height = Math.round(img.height * scale);
        const ctx = canvas.getContext('2d');
        if (!ctx) return resolve(String(reader.result));
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        resolve(canvas.toDataURL('image/jpeg', 0.72));
      };
      img.onerror = reject;
      img.src = String(reader.result);
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });

export function EirPrintStyles() {
  return (
    <style jsx global>{`
      @media print {
        @page {
          size: A4 portrait;
          margin: 8mm;
        }
        body * {
          visibility: hidden !important;
        }
        #eir-print-root,
        #eir-print-root * {
          visibility: visible !important;
        }
        html, body {
          -webkit-print-color-adjust: exact !important;
          print-color-adjust: exact !important;
          overflow: visible !important;
          height: auto !important;
        }
        #eir-print-root,
        #eir-print-root * {
          -webkit-print-color-adjust: exact !important;
          print-color-adjust: exact !important;
        }
        #eir-print-root {
          position: absolute !important;
          left: 0 !important;
          top: 0 !important;
          width: 100% !important;
          max-width: none !important;
          max-height: none !important;
          overflow: visible !important;
          padding: 0 !important;
          margin: 0 !important;
          box-shadow: none !important;
          border: none !important;
          background: #ffffff !important;
        }
        .no-print {
          display: none !important;
        }
        .print-break-avoid {
          break-inside: avoid;
          page-break-inside: avoid;
        }
      }
    `}</style>
  );
}

export function EirTemplatePreview({
  report,
  templateTitle,
  onClose,
  autoDownloadPdf = false,
}: {
  report: EquipmentReport;
  templateTitle: string;
  onClose: () => void;
  autoDownloadPdf?: boolean;
}) {
  const { locale } = useLanguage();
  const isVi = locale === 'vi';
  const [downloadingPdf, setDownloadingPdf] = useState(false);
  const [lightboxImg, setLightboxImg] = useState<string | null>(null);
  const [lightboxZoom, setLightboxZoom] = useState(1);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setLightboxImg(null);
        setLightboxZoom(1);
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);

  const handleDownloadImage = async (url: string) => {
    try {
      const res = await fetch(url);
      const blob = await res.blob();
      const objUrl = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = objUrl;
      const ext = (blob.type.split('/')[1] || 'jpg').split(';')[0];
      a.download = `EIR_${report.invoice_no || 'photo'}_${Date.now()}.${ext}`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(objUrl);
    } catch {
      window.open(url, '_blank');
    }
  };

  const handleDownloadPdf = async () => {
    const el = document.getElementById('eir-print-root');
    if (!el) return;
    setDownloadingPdf(true);
    const prevMaxH = el.style.maxHeight;
    const prevOverflow = el.style.overflow;
    const toolbar = el.querySelector('.no-print') as HTMLElement | null;
    const prevToolbarDisplay = toolbar ? toolbar.style.display : '';
    try {
      if (toolbar) toolbar.style.display = 'none';
      el.style.maxHeight = 'none';
      el.style.overflow = 'visible';

      const [{ default: html2canvas }, { jsPDF }] = await Promise.all([
        import('html2canvas-pro'),
        import('jspdf'),
      ]);

      const canvas = await html2canvas(el, {
        scale: 2,
        useCORS: true,
        backgroundColor: '#ffffff',
        windowWidth: el.scrollWidth,
        windowHeight: el.scrollHeight,
      });

      const imgData = canvas.toDataURL('image/jpeg', 0.95);
      const pdf = new jsPDF({ orientation: 'p', unit: 'mm', format: 'a4' });
      const pdfW = pdf.internal.pageSize.getWidth();
      const pdfH = pdf.internal.pageSize.getHeight();
      const margin = 8;
      const contentW = pdfW - margin * 2;
      const contentH = (canvas.height * contentW) / canvas.width;
      const pageH = pdfH - margin * 2;

      let heightLeft = contentH;
      let position = margin;

      pdf.addImage(imgData, 'JPEG', margin, position, contentW, contentH);
      heightLeft -= pageH;

      while (heightLeft > 1) {
        position = margin - (contentH - heightLeft);
        pdf.addPage();
        pdf.addImage(imgData, 'JPEG', margin, position, contentW, contentH);
        heightLeft -= pageH;
      }

      pdf.save(`EIR_${report.invoice_no || 'report'}.pdf`);
    } catch (e) {
      console.error(e);
      alert(isVi ? 'Không thể xuất PDF. Vui lòng thử lại.' : 'Failed to export PDF.');
    } finally {
      if (toolbar) toolbar.style.display = prevToolbarDisplay;
      el.style.maxHeight = prevMaxH;
      el.style.overflow = prevOverflow;
      setDownloadingPdf(false);
    }
  };

  useEffect(() => {
    if (!autoDownloadPdf) return;
    const timer = setTimeout(() => {
      handleDownloadPdf().finally(() => {
        onClose();
      });
    }, 250);
    return () => clearTimeout(timer);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [autoDownloadPdf]);

  const equipParts = (report.equipment_no_seal || '').split(' | ');
  const equipSealText = equipParts.filter(Boolean).join(' / ') || '—';

  return (
    <div className="fixed inset-0 z-[1000] bg-black/50 flex items-center justify-center p-4 overflow-y-auto">
      <div
        id="eir-print-root"
        className="bg-white rounded-xl max-w-4xl w-full max-h-[92vh] overflow-y-auto p-6 space-y-3 text-slate-900 shadow-2xl"
      >
        <div className="sticky -top-6 z-20 -mx-6 -mt-6 mb-3 px-6 pt-4 pb-3 bg-white border-b shadow-sm rounded-t-xl flex justify-between items-center no-print">
          <h3 className="font-bold text-slate-900">Preview: {report.invoice_no}</h3>
          <div className="flex gap-2">
            <button
              disabled={downloadingPdf}
              onClick={handleDownloadPdf}
              className="px-3 h-7 rounded-lg bg-[#365F91] hover:bg-[#2b4d77] text-white text-xs font-normal not-italic inline-flex items-center gap-1 disabled:opacity-60"
            >
              <Printer className="w-4 h-4" />{' '}
              {downloadingPdf
                ? (isVi ? 'Đang tạo PDF...' : 'Generating PDF...')
                : (isVi ? 'Tải PDF' : 'Download PDF')}
            </button>
            <button
              onClick={onClose}
              className="px-3 h-7 rounded-lg border border-slate-300 text-xs font-normal not-italic hover:bg-slate-50 inline-flex items-center justify-center"
            >
              {isVi ? 'Đóng' : 'Close'}
            </button>
          </div>
        </div>

        {/* HEADER GIONG TEMPLATE EXCEL */}
        <div className="bg-[#365F91] text-white text-center py-2.5 px-4 font-bold text-base tracking-wide">
          {templateTitle || 'EQUIPMENT INSPECTION REPORT FORM'}
        </div>

                {/* I. SHIPMENT & CONTAINER INFORMATION */}
        <div className="border border-slate-700 print-break-avoid">
          <div className="bg-[#365F91] text-white text-[11px] font-bold px-2 py-1">
            I. SHIPMENT &amp; CONTAINER INFORMATION
          </div>
          <table className="w-full text-[10.5px] border-collapse table-fixed">
            <tbody>
              <tr>
                <td className="bg-[#D9E1F2] p-1.5 border border-slate-400 w-[18%]">
                  <div className="font-bold">Manufacturer Name:</div>
                  <div className="italic text-[9.5px] text-slate-600">Tên nhà máy</div>
                </td>
                <td className="p-1.5 border border-slate-400 w-[32%]">{report.manufacturer_name}</td>
                <td className="bg-[#D9E1F2] p-1.5 border border-slate-400 w-[18%] font-bold">Final Destination</td>
                <td className="p-1.5 border border-slate-400 w-[32%]">{report.final_destination || ''}</td>
              </tr>
              <tr>
                <td className="bg-[#D9E1F2] p-1.5 border border-slate-400">
                  <div className="font-bold">Driver Name &amp; Tel#</div>
                  <div className="italic text-[9.5px] text-slate-600">Tên tài xế / sđt</div>
                </td>
                <td className="p-1.5 border border-slate-400">{report.driver_name_tel || ''}</td>
                <td className="bg-[#D9E1F2] p-1.5 border border-slate-400 font-bold">Country</td>
                <td className="p-1.5 border border-slate-400">{report.destination_country || ''}</td>
              </tr>
              <tr>
                <td className="bg-[#D9E1F2] p-1.5 border border-slate-400">
                  <div className="font-bold">Trailer No.:</div>
                  <div className="italic text-[9.5px] text-slate-600">Số xe / số đầu kéo</div>
                </td>
                <td className="p-1.5 border border-slate-400">{report.trailer_no || ''}</td>
                <td className="bg-[#D9E1F2] p-1.5 border border-slate-400 font-bold">Vendor Booking # / TP #</td>
                <td className="p-1.5 border border-slate-400">{[report.vendor_booking_no, report.tp_number].filter(Boolean).join(' / ')}</td>
              </tr>
              <tr>
                <td className="bg-[#D9E1F2] p-1.5 border border-slate-400">
                  <div className="font-bold">Equipment # &amp; Seal #:</div>
                  <div className="italic text-[9.5px] text-slate-600">Số cont / seal</div>
                </td>
                <td className="p-1.5 border border-slate-400">{equipSealText === '—' ? '' : equipSealText}</td>
                <td className="bg-[#D9E1F2] p-1.5 border border-slate-400 font-bold">Ex-Factory Date</td>
                <td className="p-1.5 border border-slate-400">{report.ex_factory_date || ''}</td>
              </tr>
              <tr>
                <td className="bg-[#D9E1F2] p-1.5 border border-slate-400">
                  <div className="font-bold">Equipment Type: 20DC / 40DC / 40HC / Truck</div>
                </td>
                <td className="p-1.5 border border-slate-400 font-semibold">{report.equipment_type}</td>
                <td className="bg-[#D9E1F2] p-1.5 border border-slate-400 font-bold">Remark</td>
                <td className="p-1.5 border border-slate-400">{report.remark || ''}</td>
              </tr>
            </tbody>
          </table>
        </div>

        {/* II. EQUIPMENT INSPECTION CHECKLIST (2 COT PASS | FAIL) */}
        <div className="border border-slate-700 print-break-avoid">
          <table className="w-full text-[10px] border-collapse">
            <thead>
              <tr className="bg-[#365F91] text-white">
                <th className="border border-slate-700 p-1.5 text-left w-[46%]">
                  <div className="font-bold">II. Equipment Inspection Checklist</div>
                  <div className="text-[9px] font-normal">If any item FAILS, reject the container/truck and request a replacement</div>
                </th>
                <th className="border border-slate-700 p-1.5 w-14 text-center">PASS</th>
                <th className="border border-slate-700 p-1.5 w-14 text-center">FAIL</th>
                <th className="border border-slate-700 p-1.5 text-left">Remark</th>
              </tr>
            </thead>
            <tbody>
              {CHECKLIST_II.map((item) => {
                const st = report.checklist_ii?.[item.id] || { status: 'PASS', remark: '' };
                const isWaterTest = item.id === 'c3';
                return (
                  <tr key={item.id}>
                    <td className="border border-slate-500 p-1.5">
                      <div className="font-semibold whitespace-pre-line">{(item as any).en || (item as any).label}</div>
                      {(item as any).vi && <div className="italic text-slate-500 whitespace-pre-line">{(item as any).vi}</div>}
                    </td>
                    <td className="border border-slate-500 p-1.5 text-center font-bold text-blue-700 text-sm">
                      {st.status === 'PASS' ? '✓' : ''}
                    </td>
                    <td className="border border-slate-500 p-1.5 text-center font-bold text-red-600 text-sm">
                      {st.status === 'FAIL' ? '✗' : ''}
                    </td>
                    <td className="border border-slate-500 p-1.5 text-[9.5px]">
                      {st.remark || (isWaterTest ? <span className="italic text-slate-500">Not required for truck (Không áp dụng đối với xe tải)</span> : '')}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        {/* III. POST-LOADING CHECKLIST */}
        <div className="border border-slate-700 print-break-avoid">
          <table className="w-full text-[10px] border-collapse">
            <thead>
              <tr className="bg-[#365F91] text-white">
                <th className="border border-slate-700 p-1.5 text-left w-[46%]">
                  <div className="font-bold">III. Post-loading checklist (before equipment leaves the factory)</div>
                  <div className="text-[9px] font-normal italic">Tất cả mục bên dưới phải đạt trước khi hàng ra khỏi nhà máy</div>
                </th>
                <th className="border border-slate-700 p-1.5 w-14 text-center">PASS</th>
                <th className="border border-slate-700 p-1.5 w-14 text-center">FAIL</th>
                <th className="border border-slate-700 p-1.5 text-left">
                  <div className="font-bold">IF FAIL, follow the steps below:</div>
                  <div className="text-[9px] font-normal italic">Nếu có mục nào không đạt, làm theo hướng dẫn bên dưới</div>
                </th>
              </tr>
            </thead>
            <tbody>
              {CHECKLIST_III.map((item) => {
                const st = report.checklist_iii?.[item.id] || { status: 'PASS', remark: '' };
                return (
                  <tr key={item.id}>
                    <td className="border border-slate-500 p-1.5">
                      <div className="font-semibold whitespace-pre-line">{(item as any).en || (item as any).label}</div>
                      {(item as any).vi && <div className="italic text-slate-500 whitespace-pre-line">{(item as any).vi}</div>}
                    </td>
                    <td className="border border-slate-500 p-1.5 text-center font-bold text-blue-700 text-sm">
                      {st.status === 'PASS' ? '✓' : ''}
                    </td>
                    <td className="border border-slate-500 p-1.5 text-center font-bold text-red-600 text-sm">
                      {st.status === 'FAIL' ? '✗' : ''}
                    </td>
                    <td className="border border-slate-500 p-1.5 text-[9.5px] text-slate-600">
                      {st.remark || (item as any).failAction || ''}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

                {/* IV. EMPTY EQUIPMENT INSPECTION PHOTOS */}
        <div className="border border-slate-700 print-break-avoid">
          <div className="bg-[#365F91] text-white text-[11px] font-bold px-2 py-1">
            IV. EMPTY EQUIPMENT INSPECTION PHOTOS
          </div>
          <div className="grid grid-cols-4 border-t border-slate-700">
            {PHOTO_GROUPS.slice(0, 8).map((g, gIdx) => {
              const pair = report.photos?.[g.id] || ['', ''];
              const hasImg = pair.some(Boolean);
              return (
                <div
                  key={g.id}
                  className={`flex flex-col border-slate-500 ${gIdx % 4 !== 3 ? 'border-r' : ''} ${gIdx < 4 ? 'border-b' : ''}`}
                >
                  <div className="bg-[#D9E1F2] px-1.5 py-1 text-center border-b border-slate-400 min-h-[34px] flex flex-col justify-center">
                    <div className="text-[9.5px] font-bold leading-tight">{g.label}</div>
                    {(g as any).vi && <div className="text-[8.5px] italic text-slate-600 leading-tight">{(g as any).vi}</div>}
                  </div>
                  <div className="p-1 flex-1 min-h-[110px] flex items-center justify-center bg-white">
                    {hasImg ? (
                      <div className={`grid w-full h-full gap-1 ${pair.filter(Boolean).length > 1 ? 'grid-cols-2' : 'grid-cols-1'}`}>
                        {pair.filter(Boolean).map((u, idx) => (
                          <img key={idx} src={u} onClick={() => { setLightboxImg(u); setLightboxZoom(1); }} title={isVi ? "Bấm để phóng to / tải ảnh" : "Click to zoom / download"} className="w-full h-24 object-cover rounded border border-slate-200 cursor-zoom-in hover:opacity-90 transition" />
                        ))}
                      </div>
                    ) : report.equipment_type === 'Truck' && g.id === 'ph4' ? (
                      <div className="text-center text-[9px] italic text-slate-500 leading-tight">
                        <div>Not applicable</div>
                        <div>Không áp dụng</div>
                      </div>
                    ) : (
                      <div />
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        {/* V. EQUIPMENT LOADING PHOTOS */}
        <div className="border border-slate-700 print-break-avoid">
          <div className="bg-[#365F91] text-white text-[11px] font-bold px-2 py-1">
            V. EQUIPMENT LOADING PHOTOS
          </div>
          <div className="grid grid-cols-4 border-t border-slate-700">
            {PHOTO_GROUPS.slice(8, 12).map((g, gIdx) => {
              const pair = report.photos?.[g.id] || ['', ''];
              const hasImg = pair.some(Boolean);
              return (
                <div
                  key={g.id}
                  className={`flex flex-col border-slate-500 ${gIdx % 4 !== 3 ? 'border-r' : ''}`}
                >
                  <div className="bg-[#D9E1F2] px-1.5 py-1 text-center border-b border-slate-400 min-h-[34px] flex flex-col justify-center">
                    <div className="text-[9.5px] font-bold leading-tight">{g.label}</div>
                    {(g as any).vi && <div className="text-[8.5px] italic text-slate-600 leading-tight">{(g as any).vi}</div>}
                  </div>
                  <div className="p-1 flex-1 min-h-[110px] flex items-center justify-center bg-white">
                    {hasImg ? (
                      <div className={`grid w-full h-full gap-1 ${pair.filter(Boolean).length > 1 ? 'grid-cols-2' : 'grid-cols-1'}`}>
                        {pair.filter(Boolean).map((u, idx) => (
                          <img key={idx} src={u} onClick={() => { setLightboxImg(u); setLightboxZoom(1); }} title={isVi ? "Bấm để phóng to / tải ảnh" : "Click to zoom / download"} className="w-full h-24 object-cover rounded border border-slate-200 cursor-zoom-in hover:opacity-90 transition" />
                        ))}
                      </div>
                    ) : (
                      <div />
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </div>

                        {/* VI. SHIPMENT INFORMATION */}
        <div className="border border-slate-700 print-break-avoid">
          <div className="bg-[#365F91] text-white text-xs font-bold px-3 py-1.5">VI. SHIPMENT INFORMATION</div>
          <table className="w-full text-[10px] border-collapse">
            <thead>
              <tr className="bg-[#95B3D7] text-slate-900">
                <th className="border border-slate-500 p-1 w-10 text-center">No</th>
                <th className="border border-slate-500 p-1 text-center">Factory PO#</th>
                <th className="border border-slate-500 p-1 text-center">Nexus PO#</th>
                <th className="border border-slate-500 p-1 text-center">Buyer Item</th>
                <th className="border border-slate-500 p-1 text-center">Quantity</th>
                <th className="border border-slate-500 p-1 text-center">Carton Quantity</th>
                <th className="border border-slate-500 p-1 text-center">Customer PO (DS)</th>
                <th className="border border-slate-500 p-1 text-center">Customer Buyer Item (DS)</th>
              </tr>
            </thead>
            <tbody>
              {Array.from({ length: (report.po_items || []).length + 1 }).map((_, i) => {
                const p = (report.po_items || [])[i];
                return (
                  <tr key={i} className="h-[20px]">
                    <td className="border border-slate-400 p-1 text-center">{i + 1}</td>
                    <td className="border border-slate-400 p-1">{p?.factory_po || ''}</td>
                    <td className="border border-slate-400 p-1">{p?.nexus_po || ''}</td>
                    <td className="border border-slate-400 p-1">{p?.buyer_item_number || ''}</td>
                    <td className="border border-slate-400 p-1 text-center">{p ? p.quantity.toLocaleString('en-US') : ''}</td>
                    <td className="border border-slate-400 p-1 text-center">{p ? p.ctns.toLocaleString('en-US') : ''}</td>
                    <td className="border border-slate-400 p-1">{(p as any)?.customer_po || ''}</td>
                    <td className="border border-slate-400 p-1">{(p as any)?.customer_buyer_item || ''}</td>
                  </tr>
                );
              })}
              <tr className="bg-[#D9E1F2] font-bold">
                <td colSpan={4} className="border border-slate-500 p-1 text-left">TOTAL</td>
                <td className="border border-slate-500 p-1 text-center">
                  {(report.po_items || []).reduce((sum, p) => sum + (Number(p.quantity) || 0), 0).toLocaleString('en-US')}
                </td>
                <td className="border border-slate-500 p-1 text-center">
                  {(report.po_items || []).reduce((sum, p) => sum + (Number(p.ctns) || 0), 0).toLocaleString('en-US')}
                </td>
                <td className="border border-slate-500 p-1"></td>
                <td className="border border-slate-500 p-1"></td>
              </tr>
            </tbody>
          </table>
        </div>

        {/* VII. SIGN-OFF & CONFIRMATION */}
        <div className="grid grid-cols-3 border border-slate-700 text-[10px] print-break-avoid">
          {[
            { key: 'inspector', title: 'INSPECTOR SIGN-OFF & CONFIRMATION', sub: 'NGƯỜI KIỂM TRA XÁC NHẬN VÀ KÝ TÊN', nameLabel: 'Checker Name / Người kiểm tra' },
            { key: 'warehouse', title: 'WAREHOUSE CONFIRMATION', sub: 'THÔNG TIN KHO THÀNH PHẨM', nameLabel: 'Confirmed by / Người xác nhận' },
            { key: 'security', title: 'SECURITY CONFIRMATION', sub: 'THÔNG TIN BỘ PHẬN AN NINH', nameLabel: 'Confirmed by / Người xác nhận' },
          ].map((col, idx) => {
            const sig = ((report.checklist_iii as any)?.['__sig_' + col.key] || { date: '', name: '', position: '', signature: '' });
            return (
              <div key={col.key} className={idx < 2 ? 'border-r border-slate-600' : ''}>
                <div className="bg-[#365F91] text-white px-2 py-1.5 font-bold">
                  <div>{col.title}</div>
                  <div className="text-[8.5px] font-normal italic text-blue-100">{col.sub}</div>
                </div>
                <div className="divide-y divide-slate-400">
                  <div className="grid grid-cols-5"><span className="col-span-2 bg-[#D9E1F2] p-1 font-semibold border-r border-slate-400">Inspection Date:</span><span className="col-span-3 p-1">{sig.date || report.ex_factory_date || ''}</span></div>
                  <div className="grid grid-cols-5"><span className="col-span-2 bg-[#D9E1F2] p-1 font-semibold border-r border-slate-400">{col.nameLabel.split(' / ')[0]}:</span><span className="col-span-3 p-1">{sig.name || ''}</span></div>
                  <div className="grid grid-cols-5"><span className="col-span-2 bg-[#D9E1F2] p-1 font-semibold border-r border-slate-400">Position:</span><span className="col-span-3 p-1">{sig.position || ''}</span></div>
                  <div className="grid grid-cols-5 min-h-[38px]"><span className="col-span-2 bg-[#D9E1F2] p-1 font-semibold border-r border-slate-400">Signature:</span><span className="col-span-3 p-1">{sig.signature || ''}</span></div>
                </div>
              </div>
            );
          })}
        </div>
      </div>
      {lightboxImg && (
        <div
          className="fixed inset-0 z-[1200] bg-black/85 flex flex-col items-center justify-center p-4 no-print"
          onClick={() => { setLightboxImg(null); setLightboxZoom(1); }}
        >
          <div
            className="flex items-center gap-2 mb-3 bg-slate-900/90 text-white px-3 py-1.5 rounded-full text-xs shadow-lg"
            onClick={(e) => e.stopPropagation()}
          >
            <button
              type="button"
              onClick={() => setLightboxZoom((z) => Math.max(0.5, Number((z - 0.25).toFixed(2))))}
              className="px-2 py-1 rounded hover:bg-white/15 font-bold"
              title="Zoom Out"
            >
              −
            </button>
            <span className="min-w-[44px] text-center">{Math.round(lightboxZoom * 100)}%</span>
            <button
              type="button"
              onClick={() => setLightboxZoom((z) => Math.min(4, Number((z + 0.25).toFixed(2))))}
              className="px-2 py-1 rounded hover:bg-white/15 font-bold"
              title="Zoom In"
            >
              +
            </button>
            <span className="w-px h-4 bg-white/25 mx-1" />
            <button
              type="button"
              onClick={() => handleDownloadImage(lightboxImg)}
              className="px-2.5 py-1 rounded bg-blue-600 hover:bg-blue-700 font-semibold"
            >
              {isVi ? 'Tải ảnh' : 'Download'}
            </button>
            <button
              type="button"
              onClick={() => { setLightboxImg(null); setLightboxZoom(1); }}
              className="px-2.5 py-1 rounded bg-white/15 hover:bg-white/25 font-semibold"
            >
              {isVi ? 'Đóng' : 'Close'}
            </button>
          </div>
          <div
            className="max-w-[92vw] max-h-[84vh] overflow-auto rounded-lg"
            onClick={(e) => e.stopPropagation()}
          >
            <img
              src={lightboxImg}
              alt="Inspection photo"
              style={{ transform: `scale(${lightboxZoom})`, transformOrigin: 'center center' }}
              className="max-w-full max-h-[82vh] object-contain transition-transform duration-150"
            />
          </div>
        </div>
      )}
    </div>
  );
}

function arrayBufferToBase64(buf: ArrayBuffer): string {
  const bytes = new Uint8Array(buf);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const binary = atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

async function exportReportWithTemplate(rep: EquipmentReport): Promise<void> {
  const repRec = rep as unknown as Record<string, unknown>;
  const wb = new ExcelJS.Workbook();
  const savedB64 = typeof window !== 'undefined' ? localStorage.getItem('eir_template_file_v1') : null;

  if (savedB64) {
    const buf = base64ToArrayBuffer(savedB64);
    await wb.xlsx.load(buf);
    const ws = wb.worksheets[0];
    if (ws) {
      ws.eachRow((row) => {
        row.eachCell((cell) => {
          const val = typeof cell.value === 'string' ? cell.value : '';
          if (!val) return;
          cell.value = val
            .replace(/\{\{\s*invoice_no\s*\}\}/gi, rep.invoice_no || '')
            .replace(/\{\{\s*status\s*\}\}/gi, rep.status || '')
            .replace(/\{\{\s*inspection_date\s*\}\}/gi, String(repRec.inspection_date ?? repRec.date ?? ''));
        });
      });
    }
  } else {
    const ws = wb.addWorksheet('EIR Report');
    ws.addRow(['EQUIPMENT INSPECTION REPORT']);
    ws.addRow(['Invoice No', rep.invoice_no || '', 'Status', rep.status || '']);
    ws.addRow(['Inspection Date', String(repRec.inspection_date ?? repRec.date ?? ''), 'Updated At', rep.updated_at || '']);
    ws.addRow([]);
    ws.addRow(['PO Items']);
    ws.addRow(['Factory PO', 'Nexus PO', 'Buyer Item', 'Qty (Prs)', 'CTNS']);
    for (const item of rep.po_items || []) {
      const anyItem = item as unknown as Record<string, unknown>;
      ws.addRow([
        String(anyItem.factory_po_number ?? anyItem.factory_po ?? ''),
        String(anyItem.nexus_po ?? anyItem.po_number ?? ''),
        String(anyItem.buyer_item_number ?? anyItem.buyer_item_number ?? ''),
        Number(anyItem.quantity_prs ?? 0),
        Number(anyItem.ctns ?? 0),
      ]);
    }
  }

  const outBuf = await wb.xlsx.writeBuffer();
  const blob = new Blob([outBuf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const safeInv = String(rep.invoice_no || 'report').replace(/[^a-zA-Z0-9_-]/g, '_');
  a.href = url;
  a.download = `EIR_${safeInv}.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}
const SIGN_OFF_PRESETS: Record<'inspector' | 'warehouse' | 'security', Array<{ name: string; position: string }>> = {
  inspector: [
    { name: 'Nguyễn Văn A', position: 'QA / Inspector' },
    { name: 'Trần Thị B', position: 'QC Staff' },
  ],
  warehouse: [
    { name: 'Lê Văn C', position: 'Warehouse Supervisor' },
    { name: 'Phạm Thị D', position: 'Warehouse Staff' },
  ],
  security: [
    { name: 'Hoàng Văn E', position: 'Security Guard' },
    { name: 'Đỗ Văn F', position: 'Security Leader' },
  ],
};
export default function EquipmentReportPage() {
  const { locale } = useLanguage();
  const isVi = locale === 'vi';
  const { hasPermission, profile, user } = useAuth() as any;
  const [lpRows, setLpRows] = useState<LoadPlanRow[]>([]);
  const [reports, setReports] = useState<EquipmentReport[]>([]);
  const [loading, setLoading] = useState(true);
  const [toast, setToast] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const [searchTerm, setSearchTerm] = useState('');
  const [statusFilter, setStatusFilter] = useState<'ALL' | 'Completed' | 'Draft' | 'URGENT'>('ALL');
  const [completedEditPrompt, setCompletedEditPrompt] = useState<{ report: EquipmentReport; locked: boolean } | null>(null);

  // Modals
  const [lookupOpen, setLookupOpen] = useState(false);
  const [lookupQuery, setLookupQuery] = useState('');
  const [lookupMatch, setLookupMatch] = useState<{ invoice: string; rows: LoadPlanRow[] } | null>(null);
  const [lookupError, setLookupError] = useState('');

  const [showChecklistII, setShowChecklistII] = useState(false);
  const [showChecklistIII, setShowChecklistIII] = useState(false);
  const [validationModal, setValidationModal] = useState<{ title: string; items: string[]; note: string } | null>(null);
  const [autoSaveState, setAutoSaveState] = useState<'idle' | 'saving' | 'saved' | 'error'>('idle');
  const [editingReport, setEditingReport] = useState<EquipmentReport | null>(null);
  const [previewReport, setPreviewReport] = useState<EquipmentReport | null>(null);
  const [saving, setSaving] = useState(false);
  const [isDirty, setIsDirty] = useState(false);
  const [templateTitle, setTemplateTitle] = useState('EQUIPMENT INSPECTION REPORT FORM');
  const [autoPdf, setAutoPdf] = useState(false);
  const [signOffPresets, setSignOffPresets] = useState<Record<'inspector' | 'warehouse' | 'security', Array<{ name: string; position: string }>>>(SIGN_OFF_PRESETS);

  useEffect(() => {
    (async () => {
      const { data } = await supabase
        .from('eir_signoff_presets')
        .select('role_group, name, position, is_active')
        .eq('is_active', true)
        .order('sort_order', { ascending: true })
        .order('created_at', { ascending: true });
      if (data && data.length > 0) {
        const next: Record<'inspector' | 'warehouse' | 'security', Array<{ name: string; position: string }>> = {
          inspector: [],
          warehouse: [],
          security: [],
        };
        data.forEach((r: any) => {
          if (r.role_group === 'inspector' || r.role_group === 'warehouse' || r.role_group === 'security') {
            next[r.role_group as 'inspector' | 'warehouse' | 'security'].push({ name: r.name, position: r.position || '' });
          }
        });
        setSignOffPresets(next);
      }
    })();
  }, []);
  const [templateFileName, setTemplateFileName] = useState('');
  const [eirLockDays, setEirLockDays] = useState<number>(15);

  useEffect(() => {
    try {
      const savedTpl = localStorage.getItem('eir_template_config_v1');
      if (savedTpl) {
        const parsed = JSON.parse(savedTpl);
        if (parsed.title) setTemplateTitle(parsed.title);
        if (parsed.fileName) setTemplateFileName(parsed.fileName);
      }
    } catch {}
  }, []);

  const handleImportTemplate = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const firstSheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json<any[]>(firstSheet, { header: 1 });
      let foundTitle = 'EQUIPMENT INSPECTION REPORT FORM';
      for (const row of rows.slice(0, 10)) {
        const text = (row || []).map((c: any) => String(c || '').trim()).find((s: string) => /EQUIPMENT\s+INSPECTION/i.test(s));
        if (text) { foundTitle = text; break; }
      }
      setTemplateTitle(foundTitle);
      setTemplateFileName(file.name);
      localStorage.setItem('eir_template_config_v1', JSON.stringify({ title: foundTitle, fileName: file.name, updatedAt: new Date().toISOString() }));
      localStorage.setItem('eir_template_file_v1', arrayBufferToBase64(buf));
      showToast('ok', isVi ? `Đã cập nhật mẫu biểu từ tệp "${file.name}"` : `Template updated from "${file.name}"`);
    } catch {
      showToast('err', isVi ? 'Không thể đọc tệp Excel mẫu biểu.' : 'Failed to read Excel template file.');
    } finally {
      e.target.value = '';
    }
  };

  const showToast = (type: 'ok' | 'err', text: string) => {
    setToast({ type, text });
    if (type === 'ok') setTimeout(() => setToast(null), 2500);
  };

  const loadData = async () => {
    setLoading(true);
    const [lpRes, settingRes, repRes] = await Promise.all([
      supabase.from('load_plan_state').select('rows').eq('id', 'main').maybeSingle(),
      supabase.from('app_settings').select('value').eq('key', 'eir_lock_days').maybeSingle(),
      supabase.from('equipment_reports').select('id,invoice_no,tp_number,vendor_booking_no,destination_country,final_destination,manufacturer_name,driver_name_tel,trailer_no,equipment_no_seal,equipment_type,shipment_method,ex_factory_date,cutoff_time,report_date,ctns,quantity_prs,remark,status,is_locked,updated_by,checklist_ii,checklist_iii,po_items,updated_at').order('updated_at', { ascending: false }),
    ]);
    if (!lpRes.error && lpRes.data && Array.isArray(lpRes.data.rows)) {
      setLpRows(lpRes.data.rows as LoadPlanRow[]);
    }
    if (repRes.error) console.error('EIR repRes.error:', repRes.error); else if (repRes.data) { console.log('EIR loaded reports:', repRes.data.length); setReports(repRes.data as EquipmentReport[]); }
    if (!settingRes?.error && settingRes?.data?.value) {
      const parsed = Number(settingRes.data.value);
      if (Number.isFinite(parsed) && parsed > 0) setEirLockDays(Math.floor(parsed));
    }
    setLoading(false);
  };

  useEffect(() => {
    loadData();
  }, []);

  // Nhóm Load Plan theo Invoice (chỉ tính AIR, LCL, FCL - bỏ Private Parcel)
  const eligibleInvoices = useMemo(() => {
    const map = new Map<string, LoadPlanRow[]>();
    for (const r of lpRows) {
      const inv = getInvNo(r);
      if (!inv) continue;
      if (!isEligibleMethod(r.shipment_method)) continue;
      if (!map.has(inv)) map.set(inv, []);
      map.get(inv)!.push(r);
    }
    return map;
  }, [lpRows]);

  const currentLpMonth = useMemo(() => {
    for (const r of lpRows) {
      const s = String(r.swed_month ?? r.swed ?? '').trim();
      if (s) return s;
    }
    const now = new Date();
    return `${String(now.getMonth() + 1).padStart(2, '0')}.${now.getFullYear()}`;
  }, [lpRows]);

  const kpi = useMemo(() => {
    const total = eligibleInvoices.size;
    let completed = 0;
    let draft = 0;
    const today = new Date().toISOString().slice(0, 10);
    const reportMap = new Map(reports.map((rep) => [rep.invoice_no, rep]));
    const deadlines: Array<{ invoice: string; date: string; method: string; status: string; urgent: boolean }> = [];

    for (const [inv, rows] of eligibleInvoices.entries()) {
      const rep = reportMap.get(inv);
      if (rep?.status === 'Completed') {
        completed++;
      } else {
        if (rep?.status === 'Draft') draft++;
        const first = rows[0];
        const dt = getDateOnly(first.exit_factory || first.exit_factory_date || first.ex_factory_date || first.cutoff_time);
        if (dt) {
          const diffDays = Math.ceil((new Date(dt).getTime() - new Date(today).getTime()) / 86400000);
          if (diffDays <= 3) {
            deadlines.push({
              invoice: inv,
              date: dt,
              method: String(first.shipment_method || ''),
              status: rep?.status || 'Chưa tạo',
              urgent: diffDays <= 1,
            });
          }
        }
      }
    }
    deadlines.sort((a, b) => a.date.localeCompare(b.date));
    const pending = Math.max(0, total - completed);
    const notStarted = Math.max(0, pending - draft);
    return { total, completed, pending, draft, notStarted, deadlines };
  }, [eligibleInvoices, reports]);

  const filteredReports = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    const today = new Date().toISOString().slice(0, 10);
    return reports.filter((r) => {
      if (statusFilter === 'Completed' && r.status !== 'Completed') return false;
      if (statusFilter === 'Draft' && r.status !== 'Draft') return false;
      if (statusFilter === 'URGENT') {
        if (r.status === 'Completed') return false;
        const dt = getDateOnly(r.ex_factory_date || r.cutoff_time);
        if (!dt) return false;
        const diffDays = Math.ceil((new Date(dt).getTime() - new Date(today).getTime()) / 86400000);
        if (diffDays > 3) return false;
      }
      if (!q) return true;
      return [r.invoice_no, r.tp_number, r.destination_country, r.trailer_no, r.equipment_no_seal, String(r.ctns)]
        .join(' ')
        .toLowerCase()
        .includes(q);
    }).sort((a, b) => {
      const aDraft = a.status === 'Draft' ? 0 : 1;
      const bDraft = b.status === 'Draft' ? 0 : 1;
      if (aDraft !== bDraft) return aDraft - bDraft;
      return String(b.invoice_no || '').localeCompare(String(a.invoice_no || ''), undefined, {
        numeric: true,
        sensitivity: 'base',
      });
    });
  }, [reports, searchTerm, statusFilter]);

  const handleLookup = () => {
    const q = lookupQuery.trim().toUpperCase();
    setLookupError('');
    setLookupMatch(null);
    if (!q) {
      setLookupError(isVi ? 'Vui lòng nhập số hóa đơn đầy đủ hoặc 4 số cuối.' : 'Please enter the full Invoice No. or last 4 digits.');
      return;
    }
    const allByInv = new Map<string, LoadPlanRow[]>();
    for (const r of lpRows) {
      const inv = getInvNo(r);
      if (!inv) continue;
      if (!allByInv.has(inv)) allByInv.set(inv, []);
      allByInv.get(inv)!.push(r);
    }
    let foundInv = '';
    for (const inv of allByInv.keys()) {
      const upper = inv.toUpperCase();
      if (upper === q || upper.endsWith(q)) {
        foundInv = inv;
        break;
      }
    }
    if (!foundInv) {
      setLookupError(isVi ? `Không tìm thấy lô hàng nào khớp với "${lookupQuery}".` : `No shipment found matching "${lookupQuery}".`);
      return;
    }
    setLookupMatch({ invoice: foundInv, rows: allByInv.get(foundInv)! });
  };

  const handleCreateOrOpenFromLookup = () => {
    if (!lookupMatch) return;
    const existing = reports.find((r) => r.invoice_no === lookupMatch.invoice);
    if (existing) {
      const firstRow = lookupMatch.rows[0];
      const synced = parseContTruckAndSeals(firstRow?.container_no, firstRow?.truck_no, firstRow?.seal_no);
      const existingParts = (existing.equipment_no_seal || '').split(' | ');
      const syncedParts = (synced.equipment_no_seal || '').split(' | ');
      const mergedTrailer = existing.trailer_no?.trim() || synced.trailer_no;
      const [mSeal1, mSeal2] = splitTwoSeals(
        existingParts[1]?.trim() || syncedParts[1] || '',
        existingParts[2]?.trim() || syncedParts[2] || ''
      );
      const mergedEquip = [
        existingParts[0]?.trim() || syncedParts[0] || '',
        mSeal1,
        mSeal2,
      ].join(' | ');
      const changed = !existing.is_locked && (
        mergedTrailer !== (existing.trailer_no || '') ||
        mergedEquip !== (existing.equipment_no_seal || '')
      );
      setIsDirty(changed);
      setEditingReport(
        changed
          ? { ...existing, trailer_no: mergedTrailer, equipment_no_seal: mergedEquip }
          : existing
      );
      setLookupOpen(false);
      return;
    }
    const rows = lookupMatch.rows;
    const first = rows[0];
    const poItems: PoItem[] = rows.map((r) => ({
      factory_po: String(r.factory_po_number ?? r.factory_po ?? ''),
      nexus_po: String(r.nexus_po ?? r.po_number ?? ''),
      buyer_item_number: String((r as any).buyer_item_number ?? (r as any)['Buyer Item Number'] ?? (r as any).buyer_item_number ?? (r as any).buyer_item_no ?? (r as any).art_no ?? (r as any).sku ?? (r as any).style ?? (r as any).style_no ?? (r as any).item_no ?? ''),
      quantity: toNum(r.quantity_prs ?? r.qty),
      ctns: toNum(r.ctns ?? r.ctns),
      customer_po: String(r.customer_po ?? ''),
      customer_buyer_item: String(r.customer_buyer_item ?? ''),
    }));
    const totalQty = poItems.reduce((s, p) => s + p.quantity, 0);
    const totalCtns = poItems.reduce((s, p) => s + p.ctns, 0);
    const newRep: EquipmentReport = {
      invoice_no: lookupMatch.invoice,
      tp_number: String(first.nexus_booking_tp ?? '').trim(),
      vendor_booking_no: String(first.vendor_booking_no ?? '').trim(),
      destination_country: String((first as any).destination_country ?? (first as any).destination_country ?? (first as any).ship_to_country ?? (first as any).market ?? '').trim(),
      final_destination: String(first.final_destination_nxs ?? first.final_destination ?? '').trim(),
      manufacturer_name: 'WHISTLING SCIF (VIET NAM) CO., LTD.',
      driver_name_tel: '',
      ...parseContTruckAndSeals(first.container_no, first.truck_no, first.seal_no),
      equipment_type: 'Truck',
      shipment_method: String(first.shipment_method ?? '').trim(),
      ex_factory_date: getDateOnly((first as any).exit_factory || (first as any).exit_factory_date || (first as any).ex_factory_date || (first as any).etd || (first as any).cutoff_time),
      cutoff_time: getDateOnly(first.cutoff_time),
      report_date: new Date().toISOString().slice(0, 10),
      ctns: totalCtns,
      quantity_prs: totalQty,
      remark: '',
      status: 'Draft',
      is_locked: false,
      updated_by: 'admin',
      checklist_ii: buildDefaultChecklist(CHECKLIST_II),
      checklist_iii: buildDefaultChecklist(CHECKLIST_III),
      photos: buildDefaultPhotos(),
      po_items: poItems,
    };
    setIsDirty(false);
    setEditingReport(newRep);
    setLookupOpen(false);
  };

  const handleExportExcel = async (rep: EquipmentReport) => {
    try {
      await exportReportWithTemplate(rep);
      showToast('ok', isVi ? `Đã xuất tệp Excel: EIR_${rep.invoice_no}.xlsx` : `Exported Excel file: EIR_${rep.invoice_no}.xlsx`);
    } catch (err: any) {
      showToast('err', err?.message || (isVi ? 'Lỗi xuất tệp Excel.' : 'Failed to export Excel template.'));
    }
  };

  const isAdmin =
    String(profile?.role || user?.role || '').toLowerCase() === 'admin' ||
    hasPermission('admin', 'all');
  const canUnlockEir = isAdmin || hasPermission('eir', 'lock');

  const getEirLockState = (rep: Partial<EquipmentReport> | null | undefined) => {
    if (!rep) return { isOver7Days: false, isOver24h: false, lockedForUser: false, reason: '' };
    const now = Date.now();
    const exDateStr = getDateOnly(rep.ex_factory_date || '');
    const exDateMs = exDateStr ? new Date(exDateStr + 'T00:00:00').getTime() : NaN;
    const isOver7Days = !isNaN(exDateMs) && now - exDateMs > eirLockDays * 24 * 60 * 60 * 1000;

    const updatedMs = rep.updated_at ? new Date(rep.updated_at).getTime() : NaN;
    const isOver24h =
      rep.status === 'Completed' &&
      !isNaN(updatedMs) &&
      now - updatedMs > 24 * 60 * 60 * 1000;

    if (isAdmin) {
      return { isOver7Days, isOver24h, lockedForUser: false, reason: '' };
    }
    if (rep.is_locked) {
      return { isOver7Days, isOver24h, lockedForUser: true, reason: 'Phiếu đã bị khóa.' };
    }
    if (isOver7Days) {
      return {
        isOver7Days: true,
        isOver24h,
        lockedForUser: !canUnlockEir,
        reason: `Đã quá  ngày kể từ Ex-Factory Date — cần Admin hoặc người được cấp quyền Lock / Unlock báo cáo.`,
      };
    }
    if (isOver24h) {
      return {
        isOver7Days: false,
        isOver24h: true,
        lockedForUser: !canUnlockEir,
        reason: 'Đã quá 24 giờ sau khi Complete — cần Admin hoặc người được cấp quyền mở khóa.',
      };
    }
    return { isOver7Days, isOver24h, lockedForUser: false, reason: '' };
  };

  const handleToggleUnlock = async () => {
    if (!editingReport) return;
    const nextLocked = !editingReport.is_locked;
    setEditingReport({ ...editingReport, is_locked: nextLocked });
    if (editingReport.id) {
      await supabase
        .from('equipment_reports')
        .update({ is_locked: nextLocked, updated_at: new Date().toISOString() })
        .eq('id', editingReport.id);
    }
  };

  const handleSaveReport = async (targetStatus: 'Draft' | 'Completed') => {
    if (editingReport && targetStatus === 'Completed') {
      const photosObj = (editingReport.photos || {}) as Record<string, unknown>;
      const hasAnyPhoto = Object.values(photosObj).some((val) => {
        if (Array.isArray(val)) return val.some((u) => typeof u === 'string' && u.trim().length > 0);
        return typeof val === 'string' && val.trim().length > 0;
      });

      const rAny = editingReport as unknown as Record<string, any>;
      const getSignerName = (k: 'inspector' | 'warehouse' | 'security') =>
        String(
          (editingReport.checklist_iii as any)?.['__sig_' + k]?.name ??
          rAny.sign_off?.[k]?.name ??
          rAny.signoff?.[k]?.name ??
          rAny[k]?.name ??
          rAny[`${k}_name`] ??
          ''
        ).trim();

      const missing: string[] = [];
      if (!hasAnyPhoto) {
        missing.push(isVi ? '- Chưa có hình ảnh nào ở mục IV & V' : '- No photos uploaded in Section IV & V');
      }
      if (!getSignerName('inspector')) {
        missing.push(isVi ? '- Chưa chọn Checker Name (Inspector)' : '- Missing Checker Name (Inspector)');
      }
      if (!getSignerName('warehouse')) {
        missing.push(isVi ? '- Chưa chọn Confirmed by (Warehouse)' : '- Missing Confirmed by (Warehouse)');
      }
      if (!getSignerName('security')) {
        missing.push(isVi ? '- Chưa chọn Confirmed by (Security)' : '- Missing Confirmed by (Security)');
      }

      if (missing.length > 0) {
        setValidationModal({
          title: isVi
            ? 'Không thể Hoàn thành (Complete) EIR'
            : 'Cannot Complete EIR',
          items: missing.map((m) => m.replace(/^- /, '')),
          note: isVi
            ? 'Vui lòng bổ sung đầy đủ thông tin trên hoặc bấm "Lưu nháp" (Save Draft).'
            : 'Please complete the items above or click "Save Draft".',
        });
        return;
      }
    }
    if (editingReport) {
      const ls = getEirLockState(editingReport);
      if (ls.lockedForUser) {
        alert(ls.reason || 'Bạn không có quyền chỉnh sửa phiếu EIR này.');
        return;
      }
    }
    if (!editingReport) return;
    setSaving(true);
    // Kiem tra ma seal WSV-XXXXX truoc khi luu
    const equipPartsForSeal = (editingReport.equipment_no_seal || '').split(' | ');
    const truckForSeal = ((equipPartsForSeal[0] || '').trim() || (editingReport.trailer_no || '').trim());
    const rawSealInput = (equipPartsForSeal.slice(1).join(' | ') || '').trim();
    if (rawSealInput) {
      const sealCheck = await verifyAndConsumeSeals({
        rawSealInput,
        truckNumber: truckForSeal || null,
        releasedDate: editingReport.ex_factory_date || new Date().toISOString().slice(0, 10),
        invoiceNo: editingReport.invoice_no || null,
        sourceModule: 'eir',
        consume: true,
      });
      if (!sealCheck.ok) {
        setSaving(false);
        showToast('err', sealCheck.message || (isVi ? 'Mã seal không hợp lệ.' : 'Invalid seal number.'));
        alert(sealCheck.message || 'Mã seal không hợp lệ.');
        return;
      }
    }
    const payload = {
      ...editingReport,
      status: targetStatus,
      updated_at: new Date().toISOString(),
    };
    const { data, error } = await supabase
      .from('equipment_reports')
      .upsert(payload, { onConflict: 'invoice_no' })
      .select()
      .single();
    setSaving(false);
    if (error) {
      showToast('err', isVi ? `Lỗi lưu báo cáo: ${error.message}` : `Failed to save report: ${error.message}`);
      return;
    }
    const saved = data as EquipmentReport;
    setReports((prev) => {
      const idx = prev.findIndex((r) => r.invoice_no === saved.invoice_no);
      if (idx >= 0) return prev.map((r) => (r.invoice_no === saved.invoice_no ? saved : r));
      return [saved, ...prev];
    });
    // Đồng bộ ngược EIR -> Load Plan (chỉ điền nếu ô bên Load Plan đang trống hoặc N/A)
    let syncedToLp = false;
    try {
      const [eqPart = '', seal1Part = '', seal2Part = ''] = (saved.equipment_no_seal || '').split(' | ');
      const contToSync = (eqPart.trim() || saved.trailer_no?.trim() || '');
      const sealToSync = [seal1Part.trim(), seal2Part.trim()].filter(Boolean).join(' / ');
      const isBlankOrNA = (v: unknown) => {
        const s = String(v ?? '').trim();
        return !s || /^n\/?a$/i.test(s);
      };

      if ((contToSync || sealToSync) && (hasPermission('eir', 'edit') || hasPermission('load_plan', 'edit'))) {
        const { data: lpData } = await supabase
          .from('load_plan_state')
          .select('rows')
          .eq('id', 'main')
          .maybeSingle();

        const currentRows = Array.isArray(lpData?.rows) ? (lpData.rows as LoadPlanRow[]) : lpRows;
        let changedLp = false;
        const updatedRows = currentRows.map((r) => {
          if (getInvNo(r) !== saved.invoice_no) return r;
          const next = { ...r };
          if (contToSync && contToSync !== String(r.container_no ?? '').trim()) {
            next.container_no = contToSync;
            changedLp = true;
          }
          if (sealToSync && sealToSync !== String(r.seal_no ?? '').trim()) {
            next.seal_no = sealToSync;
            changedLp = true;
          }
          return next;
        });

        if (changedLp) {
          const { error: lpErr } = await supabase
            .from('load_plan_state')
            .update({ rows: updatedRows })
            .eq('id', 'main');
          if (!lpErr) {
            setLpRows(updatedRows);
            syncedToLp = true;
          }
        }
      }
    } catch {
      // Không làm gián đoạn việc lưu EIR nếu Load Plan sync gặp lỗi mạng
    }

    setIsDirty(false);
    setEditingReport(saved);
    const baseMsg = targetStatus === 'Completed'
      ? (isVi ? 'Đã hoàn thành báo cáo EIR!' : 'EIR report completed!')
      : (isVi ? 'Đã lưu bản nháp EIR!' : 'EIR draft saved!');
    showToast(
      'ok',
      syncedToLp
        ? `${baseMsg} ${isVi ? '(Đã đồng bộ Cont/Truck & Seal sang Load Plan)' : '(Synced Cont/Truck & Seal to Load Plan)'}`
        : baseMsg
    );
  };

  const handleToggleLock = async (rep: EquipmentReport) => {
    const nextLock = !rep.is_locked;
    const { error } = await supabase
      .from('equipment_reports')
      .update({ is_locked: nextLock })
      .eq('invoice_no', rep.invoice_no);
    if (error) {
      showToast('err', isVi ? `Lỗi khóa báo cáo: ${error.message}` : `Failed to update lock: ${error.message}`);
      return;
    }
    setReports((prev) => prev.map((r) => (r.invoice_no === rep.invoice_no ? { ...r, is_locked: nextLock } : r)));
    showToast('ok', nextLock ? (isVi ? 'Đã khóa báo cáo!' : 'Report locked!') : (isVi ? 'Đã mở khóa báo cáo!' : 'Report unlocked!'));
  };

  const handleDelete = async (rep: EquipmentReport) => {
    if (rep.is_locked) {
      showToast('err', isVi ? 'Báo cáo đang khóa, vui lòng mở khóa trước khi xóa.' : 'Report is locked. Please unlock before deleting.');
      return;
    }
    if (!confirm(isVi ? `Xóa báo cáo EIR của hóa đơn ${rep.invoice_no}?` : `Delete EIR report for Invoice ${rep.invoice_no}?`)) return;
    const { error } = await supabase.from('equipment_reports').delete().eq('invoice_no', rep.invoice_no);
    if (error) {
      showToast('err', isVi ? `Lỗi xóa báo cáo: ${error.message}` : `Failed to delete report: ${error.message}`);
      return;
    }
    setReports((prev) => prev.filter((r) => r.invoice_no !== rep.invoice_no));
    showToast('ok', isVi ? 'Đã xóa báo cáo.' : 'Report deleted.');
  };

  const handleCopyLink = (rep: EquipmentReport) => {
    const url = `${window.location.origin}/public/eir/${encodeURIComponent(rep.invoice_no)}`;
    navigator.clipboard?.writeText(url);
    showToast('ok', isVi ? `Đã sao chép đường dẫn báo cáo ${rep.invoice_no}` : `Copied link for report ${rep.invoice_no}`);
  };

  // Tải riêng cột photos cho đúng 1 báo cáo đang mở Edit (tránh treo trang danh sách)
  useEffect(() => {
    const inv = editingReport?.invoice_no;
    if (!inv || !editingReport?.id) return;
    if (editingReport.photos && Object.keys(editingReport.photos).length > 0) return;
    let cancelled = false;
    supabase
      .from('equipment_reports')
      .select('photos')
      .eq('invoice_no', inv)
      .maybeSingle()
      .then(({ data, error }) => {
        if (cancelled || error || !data?.photos) return;
        setEditingReport((prev) =>
          prev && prev.invoice_no === inv
            ? { ...prev, photos: data.photos as Record<string, [string, string]> }
            : prev
        );
      });
    return () => {
      cancelled = true;
    };
  }, [editingReport?.invoice_no, editingReport?.id]);

  // Tải riêng cột photos cho đúng 1 báo cáo đang mở Preview / Tải PDF
  useEffect(() => {
    const inv = previewReport?.invoice_no;
    if (!inv || !previewReport?.id) return;
    if (previewReport.photos && Object.keys(previewReport.photos).length > 0) return;
    let cancelled = false;
    supabase
      .from('equipment_reports')
      .select('photos')
      .eq('invoice_no', inv)
      .maybeSingle()
      .then(({ data, error }) => {
        if (cancelled || error || !data?.photos) return;
        setPreviewReport((prev) =>
          prev && prev.invoice_no === inv
            ? { ...prev, photos: data.photos as Record<string, [string, string]> }
            : prev
        );
      });
    return () => {
      cancelled = true;
    };
  }, [previewReport?.invoice_no, previewReport?.id]);

  // Tự động lưu ngầm mỗi khi có thao tác thay đổi (tránh mất dữ liệu khi rớt mạng / đóng trang)
  useEffect(() => {
    if (!editingReport || !isDirty || saving) return;
    if (getEirLockState(editingReport).lockedForUser) return;
    const timer = setTimeout(async () => {
      try {
        setAutoSaveState('saving');
        const payload = {
          ...editingReport,
          status: editingReport.status || 'Draft',
          updated_at: new Date().toISOString(),
        };
        const { data, error } = await supabase
          .from('equipment_reports')
          .upsert(payload, { onConflict: 'invoice_no' })
          .select()
          .single();
        if (error) {
          setAutoSaveState('error');
          return;
        }
        const saved = data as EquipmentReport;
        setReports((prev) => {
          const idx = prev.findIndex((r) => r.invoice_no === saved.invoice_no);
          if (idx >= 0) return prev.map((r) => (r.invoice_no === saved.invoice_no ? saved : r));
          return [saved, ...prev];
        });
        setIsDirty(false);
        setAutoSaveState('saved');
      } catch {
        setAutoSaveState('error');
      }
    }, 1500);
    return () => clearTimeout(timer);
  }, [editingReport, isDirty, saving]);

  const updatePhotoSlot = async (groupId: string, slotIdx: 0 | 1, file: File) => {
    if (!editingReport) return;
    try {
      const dataUrl = await compressImageToDataUrl(file);
      let finalPhotoValue = dataUrl;
      try {
        const blob = await (await fetch(dataUrl)).blob();
        const reportKey = editingReport?.id || 'draft';
        const filePath = `${reportKey}/${groupId}_${slotIdx}_${Date.now()}.jpg`;
        const { error: uploadErr } = await supabase.storage
          .from('eir-photos')
          .upload(filePath, blob, {
            contentType: 'image/jpeg',
            cacheControl: '31536000',
            upsert: true,
          });
        if (!uploadErr) {
          const { data: pubData } = supabase.storage.from('eir-photos').getPublicUrl(filePath);
          if (pubData?.publicUrl) {
            finalPhotoValue = pubData.publicUrl;
          }
        }
      } catch {
        // Fallback giữ dataUrl nếu upload Storage lỗi tạm thời
      }
      setEditingReport((prev) => {
        if (!prev) return prev;
        const curr: [string, string] = prev.photos?.[groupId] ? [prev.photos[groupId][0] || '', prev.photos[groupId][1] || ''] : ['', ''];
        curr[slotIdx] = finalPhotoValue;
        return { ...prev, photos: { ...prev.photos, [groupId]: curr } };
      });
      setIsDirty(true);
      showToast('ok', isVi ? 'Đã chèn hình ảnh!' : 'Photo uploaded!');
    } catch {
      showToast('err', isVi ? 'Không thể đọc tệp ảnh.' : 'Failed to read image file.');
    }
  };

  const handlePasteSlot = async (e: React.ClipboardEvent, groupId: string, slotIdx: 0 | 1) => {
    const items = e.clipboardData?.items;
    if (!items) return;
    for (const it of Array.from(items)) {
      if (it.type.startsWith('image/')) {
        e.preventDefault();
        const file = it.getAsFile();
        if (file) await updatePhotoSlot(groupId, slotIdx, file);
        break;
      }
    }
  };

  // Màn hình Form chi tiết EIR
  if (editingReport) {
    const vendorTpValue = [editingReport.vendor_booking_no, editingReport.tp_number].filter(Boolean).join(' / ');
    return (
      <div className="min-h-screen bg-slate-50 p-4 md:p-6">
        {toast && (
          <div className={`fixed top-4 right-4 z-[9999] px-4 py-2 rounded-lg shadow-lg text-sm font-medium ${toast.type === 'ok' ? 'bg-emerald-600 text-white' : 'bg-red-600 text-white'}`}>
            {toast.text}
          </div>
        )}
        <div className="max-w-6xl mx-auto space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2 bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
            <div className="flex items-center gap-3">
              <button onClick={async () => {
                  if (isDirty && !editingReport.is_locked) {
                    await handleSaveReport(editingReport.status === 'Completed' ? 'Completed' : 'Draft');
                  }
                  setIsDirty(false);
                  setEditingReport(null);
                }} className="p-2 rounded-lg hover:bg-slate-100">
                <ArrowLeft className="w-5 h-5" />
              </button>
              <div>
                <h1 className="text-lg font-bold text-slate-900">
                  {isVi ? 'Báo cáo kiểm tra thiết bị (EIR)' : 'Equipment Inspection Report'} — {editingReport.invoice_no}
                </h1>
                <p className="text-xs text-slate-500">
                  {editingReport.shipment_method} · {isVi ? 'Trạng thái' : 'Status'}:{' '}
                  <span className={editingReport.status === 'Completed' ? 'text-emerald-600 font-semibold' : 'text-amber-600 font-semibold'}>
                    {editingReport.status}
                  </span>
                </p>
              </div>
            </div>
            <div className="flex flex-wrap gap-2">
              {!editingReport.is_locked && hasPermission('eir', 'edit') && (
                <button
                  type="button"
                  onClick={() => {
                    const firstRow = lpRows.find((r) => getInvNo(r) === editingReport.invoice_no);
                    if (!firstRow) return;
                    const synced = parseContTruckAndSeals(firstRow.container_no, firstRow.truck_no, firstRow.seal_no);
                    setIsDirty(true);
                    setEditingReport({
                      ...editingReport,
                      trailer_no: synced.trailer_no,
                      equipment_no_seal: synced.equipment_no_seal,
                    });
                  }}
                  className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg border border-blue-200 bg-blue-50 text-xs font-semibold text-blue-700 hover:bg-blue-100 transition"
                >
                  ↻ {isVi ? 'Đồng bộ Load Plan' : 'Sync Load Plan'}
                </button>
              )}
              <button onClick={() => setPreviewReport(editingReport)} className="px-3 h-7 rounded-lg border border-slate-300 bg-white text-sm font-medium inline-flex items-center gap-1.5 hover:bg-slate-50">
                <Eye className="w-4 h-4" /> {isVi ? 'Xem trước' : 'Preview'}
              </button>
              {(canUnlockEir || isAdmin) && (editingReport.is_locked || getEirLockState(editingReport).isOver24h || getEirLockState(editingReport).isOver7Days) && (
            <button onClick={handleToggleUnlock} className="px-3 h-7 rounded-lg border border-amber-400 bg-amber-50 text-amber-800 text-sm font-normal not-italic inline-flex items-center gap-1.5 hover:bg-amber-100">
              {editingReport.is_locked ? (isVi ? 'Mở khóa sửa' : 'Unlock Edit') : (isVi ? 'Khóa sửa' : 'Lock Edit')}
            </button>
          )}
          <button disabled={saving || getEirLockState(editingReport).lockedForUser} onClick={() => handleSaveReport('Draft')} className="px-3 h-7 rounded-lg border border-slate-300 bg-slate-100 text-sm font-medium inline-flex items-center gap-1.5 disabled:opacity-50 disabled:cursor-not-allowed">
                <Save className="w-4 h-4" /> {isVi ? 'Lưu nháp' : 'Save Draft'}
              </button>
              <button disabled={saving || editingReport.status === 'Completed' || getEirLockState(editingReport).lockedForUser} onClick={() => handleSaveReport('Completed')} className="px-3.5 h-7 rounded-lg bg-blue-600 text-white text-sm font-medium inline-flex items-center gap-1.5 hover:bg-blue-700 disabled:opacity-50 disabled:cursor-not-allowed">
                <CheckCircle2 className="w-4 h-4" /> {isVi ? 'Hoàn thành' : 'Complete'}
              </button>
            </div>
          </div>

          {/* I. Thông tin lô hàng */}
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <h2 className="text-sm font-bold text-slate-800 mb-3 border-b pb-2">I. SHIPMENT & CONTAINER INFORMATION</h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-sm">
              <label className="block">
                <span className="text-xs text-slate-500">Manufacturer Name</span>
                <input value={editingReport.manufacturer_name} onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, manufacturer_name: e.target.value }); }} className="mt-1 w-full rounded-lg border border-slate-300 px-3 h-7 inline-flex items-center justify-center" />
              </label>
              <label className="block">
                <span className="text-xs text-slate-500">Final Destination</span>
                <input value={editingReport.final_destination} onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, final_destination: e.target.value }); }} className="mt-1 w-full rounded-lg border border-slate-300 px-3 h-7 inline-flex items-center justify-center" />
              </label>
              <label className="block">
                <span className="text-xs text-slate-500">Driver Name & Tel#</span>
                <input value={editingReport.driver_name_tel} onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, driver_name_tel: e.target.value }); }} className="mt-1 w-full rounded-lg border border-slate-300 px-3 h-7 inline-flex items-center justify-center" />
              </label>
              <label className="block">
                <span className="text-xs text-slate-500">Country</span>
                <input value={editingReport.destination_country} onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, destination_country: e.target.value }); }} className="mt-1 w-full rounded-lg border border-slate-300 px-3 h-7 inline-flex items-center justify-center" />
              </label>
              <label className="block">
                <span className="text-xs text-slate-500">Trailer No. / Số xe</span>
                <input value={editingReport.trailer_no} onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, trailer_no: e.target.value }); }} className="mt-1 w-full rounded-lg border border-slate-300 px-3 h-7 inline-flex items-center justify-center" />
              </label>
              <label className="block">
                <span className="text-xs text-slate-500">Vendor Booking # / TP #</span>
                <input
                  value={vendorTpValue}
                  onChange={(e) => {
                    const parts = e.target.value.split('/').map((s) => s.trim());
                    setIsDirty(true); setEditingReport({ ...editingReport, vendor_booking_no: parts[0] || '', tp_number: parts[1] || '' });
                  }}
                  placeholder="Vendor Booking / TP#"
                  className="mt-1 w-full rounded-lg border border-slate-300 px-3 h-7 inline-flex items-center justify-center"
                />
              </label>
              <div className="block space-y-1.5">
                <span className="text-xs text-slate-500">Equipment # & Seal</span>
                <input
                  value={(editingReport.equipment_no_seal || '').split(' | ')[0] || ''}
                  onChange={(e) => {
                    const parts = (editingReport.equipment_no_seal || '').split(' | ');
                    setIsDirty(true);
                    setEditingReport({ ...editingReport, equipment_no_seal: [e.target.value, parts[1] || '', parts[2] || ''].join(' | ') });
                  }}
                  placeholder="Equipment #"
                  className="w-full rounded-lg border border-slate-300 px-3 h-7 text-sm inline-flex items-center justify-center"
                />
                <div className="grid grid-cols-2 gap-2">
                  <input
                    value={splitTwoSeals((editingReport.equipment_no_seal || '').split(' | ')[1], (editingReport.equipment_no_seal || '').split(' | ')[2])[0]}
                    onChange={(e) => {
                      const parts = (editingReport.equipment_no_seal || '').split(' | ');
                      setIsDirty(true);
                      setEditingReport({ ...editingReport, equipment_no_seal: [parts[0] || '', e.target.value, parts[2] || ''].join(' | ') });
                    }}
                    placeholder="Seal 1"
                    className="w-full rounded-lg border border-slate-300 px-3 h-7 text-sm inline-flex items-center justify-center"
                  />
                  <input
                    value={splitTwoSeals((editingReport.equipment_no_seal || '').split(' | ')[1], (editingReport.equipment_no_seal || '').split(' | ')[2])[1]}
                    onChange={(e) => {
                      const parts = (editingReport.equipment_no_seal || '').split(' | ');
                      setIsDirty(true);
                      setEditingReport({ ...editingReport, equipment_no_seal: [parts[0] || '', parts[1] || '', e.target.value].join(' | ') });
                    }}
                    placeholder="Seal 2"
                    className="w-full rounded-lg border border-slate-300 px-3 h-7 text-sm inline-flex items-center justify-center"
                  />
                </div>
              </div>
              <div className="block space-y-1.5">
                <span className="text-xs text-slate-500">Ex-Factory Date & Remark</span>
                <input
                  type="date"
                  value={editingReport.ex_factory_date}
                  onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, ex_factory_date: e.target.value }); }}
                  className="w-full rounded-lg border border-slate-300 px-3 h-7 text-sm inline-flex items-center justify-center"
                />
                <input
                  value={editingReport.remark}
                  onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, remark: e.target.value }); }}
                  placeholder="Remark..."
                  className="w-full rounded-lg border border-slate-300 px-3 h-7 text-sm inline-flex items-center justify-center"
                />
              </div>
              <div className="block md:col-span-2">
                <span className="text-xs text-slate-500">Equipment Type</span>
                <div className="mt-1 flex gap-2 flex-wrap">
                  {['20DC', '40DC', '40HC', 'Truck'].map((t) => (
                    <button
                      type="button"
                      key={t}
                      onClick={() => { setIsDirty(true); setEditingReport({ ...editingReport, equipment_type: t }); }}
                      className={`px-3 py-1.5 rounded-lg border text-xs font-semibold ${editingReport.equipment_type === t ? 'bg-blue-600 text-white border-blue-600' : 'bg-white text-slate-700 border-slate-300'}`}
                    >
                      {t}
                    </button>
                  ))}
                </div>
              </div>
            </div>
          </div>

          {/* II. Checklist II */}
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <div className={`flex items-center justify-between gap-2 ${showChecklistII ? 'mb-3 border-b pb-2' : ''}`}>
              <h2 className="text-sm font-bold text-slate-800">II. EQUIPMENT INSPECTION CHECKLIST</h2>
              <button
                type="button"
                onClick={() => setShowChecklistII((v) => !v)}
                className="px-2.5 py-1 text-xs font-medium rounded-lg border border-slate-300 bg-slate-50 text-slate-700 hover:bg-slate-100 whitespace-nowrap"
              >
                {showChecklistII ? 'Hide details' : 'Show details'}
              </button>
            </div>
            {showChecklistII && (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
              {CHECKLIST_II.map((item) => {
                const st = editingReport.checklist_ii?.[item.id] || { status: 'PASS', remark: '' };
                return (
                  <div key={item.id} className="flex flex-col gap-2 border border-slate-200 rounded-lg p-3 bg-slate-50/40 text-sm">
                    <div className="text-xs space-y-1"><div className="font-semibold text-slate-800 whitespace-pre-line">{(item as any).en}</div><div className="text-slate-600 italic whitespace-pre-line">{(item as any).vi}</div></div>
                    <div className="flex gap-2 items-center">
                      {(['PASS', 'FAIL'] as const).map((v) => (
                        <button
                          key={v}
                          type="button"
                          onClick={() => { setIsDirty(true); setEditingReport({
                              ...editingReport,
                              checklist_ii: { ...editingReport.checklist_ii, [item.id]: { ...st, status: v } },
                            }); }
                          }
                          className={`px-3 py-1 rounded-md text-xs font-bold border ${
                            st.status === v
                              ? v === 'PASS'
                                ? 'bg-blue-600 text-white border-blue-600'
                                : 'bg-red-600 text-white border-red-600'
                              : 'bg-white text-slate-500 border-slate-300'
                          }`}
                        >
                          {v}
                        </button>
                      ))}
                    </div>
                    <input
                      placeholder="Remark"
                      value={st.remark}
                      onChange={(e) =>
                        setEditingReport({
                          ...editingReport,
                          checklist_ii: { ...editingReport.checklist_ii, [item.id]: { ...st, remark: e.target.value } },
                        })
                      }
                      className="w-full rounded-lg border border-slate-300 px-2.5 py-1 text-xs bg-white"
                    />
                  </div>
                );
              })}
            </div>
            )}
          </div>

          {/* III. Post-loading checklist */}
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <div className={`flex items-center justify-between gap-2 ${showChecklistIII ? 'mb-3 border-b pb-2' : ''}`}>
              <h2 className="text-sm font-bold text-slate-800">III. POST-LOADING CHECKLIST</h2>
              <button
                type="button"
                onClick={() => setShowChecklistIII((v) => !v)}
                className="px-2.5 py-1 text-xs font-medium rounded-lg border border-slate-300 bg-slate-50 text-slate-700 hover:bg-slate-100 whitespace-nowrap"
              >
                {showChecklistIII ? 'Hide details' : 'Show details'}
              </button>
            </div>
            {showChecklistIII && (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
              {CHECKLIST_III.map((item) => {
                const st = editingReport.checklist_iii?.[item.id] || { status: 'PASS', remark: '' };
                return (
                  <div key={item.id} className="flex flex-col gap-2 border border-slate-200 rounded-lg p-3 bg-slate-50/40 text-sm">
                    <div className="text-xs space-y-1"><div className="font-semibold text-slate-800 whitespace-pre-line">{(item as any).en}</div><div className="text-slate-600 italic whitespace-pre-line">{(item as any).vi}</div></div>
                    <div className="flex gap-2 items-center">
                      {(['PASS', 'FAIL'] as const).map((v) => (
                        <button
                          key={v}
                          type="button"
                          onClick={() => { setIsDirty(true); setEditingReport({
                              ...editingReport,
                              checklist_iii: { ...editingReport.checklist_iii, [item.id]: { ...st, status: v } },
                            }); }
                          }
                          className={`px-3 py-1 rounded-md text-xs font-bold border ${
                            st.status === v
                              ? v === 'PASS'
                                ? 'bg-blue-600 text-white border-blue-600'
                                : 'bg-red-600 text-white border-red-600'
                              : 'bg-white text-slate-500 border-slate-300'
                          }`}
                        >
                          {v}
                        </button>
                      ))}
                    </div>
                    <input
                      placeholder="Remark"
                      value={st.remark}
                      onChange={(e) =>
                        setEditingReport({
                          ...editingReport,
                          checklist_iii: { ...editingReport.checklist_iii, [item.id]: { ...st, remark: e.target.value } },
                        })
                      }
                      className="w-full rounded-lg border border-slate-300 px-2.5 py-1 text-xs bg-white"
                    />
                  </div>
                );
              })}
            </div>
            )}
          </div>

          {/* IV & V. Hình ảnh (Mỗi mục 2 ô: Upload / Camera / Ctrl+V) */}
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <h2 className="text-sm font-bold text-slate-800 mb-3 border-b pb-2">
              IV & V. HÌNH ẢNH KIỂM TRA
            </h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              {PHOTO_GROUPS.map((g) => {
                const pair = editingReport.photos?.[g.id] || ['', ''];
                return (
                  <div key={g.id} className="border border-slate-200 rounded-lg p-3 bg-slate-50/50">
                    <div className="mb-2"><div className="text-xs font-semibold text-slate-800">{g.label}</div><div className="text-[11px] italic text-slate-500">{(g as any).vi}</div></div>
                    <div className="grid grid-cols-2 gap-2">
                      {([0, 1] as const).map((slotIdx) => {
                        const imgUrl = pair[slotIdx];
                        return (
                          <div
                            key={slotIdx}
                            tabIndex={0}
                            onPaste={(e) => handlePasteSlot(e, g.id, slotIdx)}
                            className="border-2 border-dashed border-slate-300 rounded-lg p-2 bg-white flex flex-col items-center justify-center min-h-[130px] relative focus:outline-none focus:border-blue-500"
                          >
                            {imgUrl ? (
                              <>
                                <img src={imgUrl} alt={`${g.label} ${slotIdx + 1}`} className="w-full aspect-[3/4] object-contain bg-slate-50 rounded" />
                                <button
                                  type="button"
                                  onClick={() => {
                                    setIsDirty(true);
                                    setEditingReport((prev) => {
                                      if (!prev) return prev;
                                      const next = [...(prev.photos?.[g.id] || ['', ''])] as [string, string];
                                      next[slotIdx] = '';
                                      return { ...prev, photos: { ...prev.photos, [g.id]: next } };
                                    });
                                  }}
                                  className="absolute top-1 right-1 bg-red-600 text-white rounded-full p-0.5"
                                >
                                  <X className="w-3 h-3" />
                                </button>
                              </>
                            ) : (
                              <div className="text-center space-y-1.5">
                                <div className="text-[11px] font-medium text-slate-400">Photo {slotIdx + 1}</div>
                                <div className="flex gap-1 justify-center">
                                  <label className="cursor-pointer px-2 py-1 rounded bg-slate-100 hover:bg-slate-200 text-[10px] font-medium inline-flex items-center gap-1">
                                    <Upload className="w-3 h-3" /> File
                                    <input
                                      type="file"
                                      accept="image/*"
                                      className="hidden"
                                      onChange={(e) => {
                                        const f = e.target.files?.[0];
                                        if (f) updatePhotoSlot(g.id, slotIdx, f);
                                      }}
                                    />
                                  </label>
                                  <label className="cursor-pointer px-2 py-1 rounded bg-blue-50 hover:bg-blue-100 text-blue-700 text-[10px] font-medium inline-flex items-center gap-1">
                                    <Camera className="w-3 h-3" /> Cam
                                    <input
                                      type="file"
                                      accept="image/*"
                                      capture="environment"
                                      className="hidden"
                                      onChange={(e) => {
                                        const f = e.target.files?.[0];
                                        if (f) updatePhotoSlot(g.id, slotIdx, f);
                                      }}
                                    />
                                  </label>
                                </div>
                              </div>
                            )}
                          </div>
                        );
                      })}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          {/* VI. PO List */}
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm overflow-x-auto">
            <h2 className="text-sm font-bold text-slate-800 mb-3">VI. DANH SÁCH PO TRONG LÔ HÀNG</h2>
            <table className="w-full text-xs border-collapse">
              <thead>
                <tr className="bg-slate-100 text-slate-700">
                  <th className="border p-2">No</th>
                  <th className="border p-2">Factory PO#</th>
                  <th className="border p-2">Nexus PO#</th>
                  <th className="border p-2">Buyer Item</th>
                  <th className="border p-2 text-right">Quantity</th>
                  <th className="border p-2 text-right">Carton Qty</th>
                  <th className="border p-2">Customer PO (DS)</th>
                  <th className="border p-2">Customer Buyer Item (DS)</th>
                </tr>
              </thead>
              <tbody>
                {(editingReport.po_items || []).map((p, i) => {
                  const invRows = lpRows.filter(
                    (r) => String(r.invoice_no ?? r.invoice_no ?? '').trim().toUpperCase() === String(editingReport.invoice_no || '').trim().toUpperCase()
                  );
                  const matchedRow =
                    invRows.find(
                      (r) =>
                        (p.factory_po && String(r.factory_po_number ?? r.factory_po ?? '').trim() === p.factory_po.trim()) ||
                        (p.nexus_po && String(r.nexus_po ?? r.po_number ?? '').trim() === p.nexus_po.trim())
                    ) || invRows[0];
                  const resolvedBuyerItem =
                    p.buyer_item_number ||
                    String(
                      (matchedRow as any)?.buyer_item_number ??
                        (matchedRow as any)?.['Buyer Item Number'] ??
                        (matchedRow as any)?.buyer_item_number ??
                        (matchedRow as any)?.buyer_item_no ??
                        (matchedRow as any)?.art_no ??
                        (matchedRow as any)?.sku ??
                        ''
                    ).trim();
                  return (
                  <tr key={i}>
                    <td className="border p-2 text-center">{i + 1}</td>
                    <td className="border p-2 font-medium">{p.factory_po}</td>
                    <td className="border p-2">{p.nexus_po}</td>
                    <td className="border p-2">{resolvedBuyerItem || '—'}</td>
                    <td className="border p-2 text-right">{p.quantity.toLocaleString('en-US')}</td>
                    <td className="border p-2 text-right">{p.ctns.toLocaleString('en-US')}</td>
                    <td className="border p-2">{p.customer_po || '—'}</td>
                    <td className="border p-2">{p.customer_buyer_item || '—'}</td>
                  </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          {/* VII. SIGN-OFF & CONFIRMATION (3 COT) */}
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm overflow-x-auto">
            <h2 className="text-sm font-bold text-slate-800 mb-3">VII. SIGN-OFF & CONFIRMATION</h2>
            <div className="grid grid-cols-1 md:grid-cols-3 border border-slate-400 rounded-lg overflow-hidden text-xs">
              {[
                { key: 'inspector', title: 'INSPECTOR SIGN-OFF & CONFIRMATION', sub: 'NGƯỜI KIỂM TRA XÁC NHẬN VÀ KÝ TÊN', nameLabel: 'Checker Name / Người kiểm tra' },
                { key: 'warehouse', title: 'WAREHOUSE CONFIRMATION', sub: 'THÔNG TIN KHO THÀNH PHẨM', nameLabel: 'Confirmed by / Người xác nhận' },
                { key: 'security', title: 'SECURITY CONFIRMATION', sub: 'THÔNG TIN BỘ PHẬN AN NINH', nameLabel: 'Confirmed by / Người xác nhận' },
              ].map((col, idx) => {
                const sigData = ((editingReport.checklist_iii as any)?.['__sig_' + col.key] || { date: '', name: '', position: '', signature: '' });
                const updateSig = (field: string, val: string) => {
                  setIsDirty(true);
                  setEditingReport({
                    ...editingReport,
                    checklist_iii: {
                      ...editingReport.checklist_iii,
                      ['__sig_' + col.key]: { ...sigData, [field]: val },
                    } as any,
                  });
                };
                return (
                  <div key={col.key} className={idx < 2 ? 'border-b md:border-b-0 md:border-r border-slate-400' : ''}>
                    <div className="bg-blue-900 text-white px-3 py-2">
                      <div className="font-bold">{col.title}</div>
                      <div className="text-[10px] italic text-blue-100">{col.sub}</div>
                    </div>
                    <div className="divide-y divide-slate-300">
                      <div className="grid grid-cols-5 items-center">
                        <div className="col-span-2 bg-blue-50 px-2 py-2 font-semibold text-slate-700 border-r border-slate-300">
                          <div>Inspection Date:</div>
                          <div className="text-[10px] italic font-normal text-slate-500">Ngày kiểm tra</div>
                        </div>
                        <input type="date" value={sigData.date || editingReport.ex_factory_date || ''} onChange={(e) => updateSig('date', e.target.value)} className="col-span-3 px-2 py-2 focus:outline-none" />
                      </div>
                      <div className="grid grid-cols-5 items-center">
                        <div className="col-span-2 bg-blue-50 px-2 py-2 font-semibold text-slate-700 border-r border-slate-300">
                          <div>{col.nameLabel.split(' / ')[0]}:</div>
                          <div className="text-[10px] italic font-normal text-slate-500">{col.nameLabel.split(' / ')[1]}</div>
                        </div>
                        <select
                          value={sigData.name || ''}
                          onChange={(e) => {
                            const selectedName = e.target.value;
                            const presetList = signOffPresets[col.key as 'inspector' | 'warehouse' | 'security'] || [];
                            const matched = presetList.find((item) => item.name === selectedName);
                            setIsDirty(true);
                            setEditingReport({
                              ...editingReport,
                              checklist_iii: {
                                ...editingReport.checklist_iii,
                                ['__sig_' + col.key]: {
                                  ...sigData,
                                  name: selectedName,
                                  position: matched ? matched.position : sigData.position,
                                },
                              } as any,
                            });
                          }}
                          className="col-span-3 px-2 py-2 bg-white focus:outline-none"
                        >
                          <option value="">-- Chọn tên --</option>
                          {(signOffPresets[col.key as 'inspector' | 'warehouse' | 'security'] || []).map((person) => (
                            <option key={person.name} value={person.name}>
                              {person.name}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div className="grid grid-cols-5 items-center">
                        <div className="col-span-2 bg-blue-50 px-2 py-2 font-semibold text-slate-700 border-r border-slate-300">
                          <div>Position:</div>
                          <div className="text-[10px] italic font-normal text-slate-500">Chức vụ</div>
                        </div>
                        <input type="text" value={sigData.position || ''} onChange={(e) => updateSig('position', e.target.value)} placeholder="Nhập chức vụ..." className="col-span-3 px-2 py-2 focus:outline-none" />
                      </div>
                      <div className="grid grid-cols-5 items-center">
                        <div className="col-span-2 bg-blue-50 px-2 py-2 font-semibold text-slate-700 border-r border-slate-300">
                          <div>Signature:</div>
                          <div className="text-[10px] italic font-normal text-slate-500">Chữ ký</div>
                        </div>
                        <input type="text" value={sigData.signature || ''} onChange={(e) => updateSig('signature', e.target.value)} placeholder="Ký tên..." className="col-span-3 px-2 py-2 focus:outline-none" />
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </div>

        {/* Preview Modal */}
        <EirPrintStyles />
        {previewReport && <EirTemplatePreview report={{ ...previewReport, po_items: (previewReport.po_items || []).map((p) => { if (p.buyer_item_number) return p; const match = lpRows.find((r) => (p.factory_po && String(r.factory_po_number ?? r.factory_po ?? '').trim() === p.factory_po.trim()) || (p.nexus_po && String(r.po_number ?? r.nexus_po ?? '').trim() === p.nexus_po.trim())); return { ...p, buyer_item_number: String(match?.buyer_item_number ?? (match as any)?.buyer_item_number ?? '') }; }) }} templateTitle={templateTitle} autoDownloadPdf={autoPdf} onClose={() => { setAutoPdf(false); setPreviewReport(null); }} />}
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 p-4 md:p-6">
      {toast && (
        <div className={`fixed top-4 right-4 z-[9999] px-4 py-2 rounded-lg shadow-lg text-sm font-medium ${toast.type === 'ok' ? 'bg-emerald-600 text-white' : 'bg-red-600 text-white'}`}>
          {toast.text}
        </div>
      )}

      <div className="max-w-7xl mx-auto space-y-5">
        {/* Header + Mini Dashboard */}
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div>
              <h1 className="text-xl font-bold text-slate-900">{isVi ? 'Tổng quan kiểm tra thiết bị (EIR)' : 'Equipment Inspection Overview (EIR)'}</h1>
              <p className="text-xs text-slate-500">{isVi ? 'Kế hoạch đóng hàng hiện tại' : 'Current Load Plan'}: <b>{currentLpMonth}</b></p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              {hasPermission('eir_template', 'edit') && (
              <label className="cursor-pointer px-3 h-7 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-sm font-medium inline-flex items-center gap-1.5">
                <Upload className="w-4 h-4" /> {templateFileName ? ('Template: ' + templateFileName) : 'Import Template (.xlsx)'}
                <input type="file" accept=".xlsx,.xls" className="hidden" onChange={handleImportTemplate} />
              </label>
              )}
              {hasPermission('eir', 'create') && (
              <button
                onClick={() => {
                  setLookupQuery('');
                  setLookupMatch(null);
                  setLookupError('');
                  setLookupOpen(true);
                }}
                className="px-4 h-7 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-sm font-semibold inline-flex items-center gap-1.5"
              >
                <Plus className="w-4 h-4" /> {isVi ? 'Tạo báo cáo mới' : 'New Report'}
              </button>
              )}
            </div>
          </div>

          <div className="grid grid-cols-2 lg:grid-cols-4 gap-2">
            <div className="flex items-center justify-between border border-slate-200 rounded-lg px-3 py-2 bg-slate-50/60">
              <div className="min-w-0">
                <div className="text-[11px] text-slate-500 truncate">{isVi ? 'Tổng số lô hàng' : 'Total Shipments'}</div>
                <div className="text-[10px] text-slate-400 truncate">{isVi ? 'AIR, LCL & FCL' : 'AIR, LCL & FCL'}</div>
              </div>
              <div className="text-xl font-bold text-slate-900 ml-2 shrink-0">{kpi.total}</div>
            </div>
            <div className="flex items-center justify-between border border-slate-200 rounded-lg px-3 py-2 bg-slate-50/60">
              <div className="min-w-0">
                <div className="text-[11px] text-slate-500 truncate">{isVi ? 'Đã hoàn thành' : 'Completed'}</div>
                <div className="text-[10px] text-slate-400 truncate">{isVi ? 'Báo cáo hoàn tất' : 'Status: Completed'}</div>
              </div>
              <div className="text-xl font-bold text-emerald-600 ml-2 shrink-0">{kpi.completed}</div>
            </div>
            <div className="flex items-center justify-between border border-slate-200 rounded-lg px-3 py-2 bg-slate-50/60">
              <div className="min-w-0">
                <div className="text-[11px] text-slate-500 truncate">{isVi ? 'Chưa hoàn thành' : 'Pending'}</div>
                <div className="text-[10px] text-slate-400 truncate">{isVi ? `${kpi.draft} Nháp · ${kpi.notStarted} Chưa tạo` : `${kpi.draft} Draft · ${kpi.notStarted} Not Started`}</div>
              </div>
              <div className="text-xl font-bold text-amber-500 ml-2 shrink-0">{kpi.draft + kpi.notStarted}</div>
            </div>
            <div className="flex items-center justify-between border border-slate-200 rounded-lg px-3 py-2 bg-slate-50/60">
              <div className="min-w-0">
                <div className="text-[11px] text-slate-500 truncate">{isVi ? 'Cảnh báo hạn EIR' : 'EIR Alerts'}</div>
                <div className="text-[10px] text-slate-400 truncate">{isVi ? 'Quá hạn & sắp xuất ≤ 3 ngày' : 'Overdue & due ≤ 3 days'}</div>
              </div>
              <div className="text-xl font-bold text-red-600 ml-2 shrink-0">{kpi.deadlines.length}</div>
            </div>
          </div>

          {kpi.deadlines.length > 0 && (() => {
            const todayMs = new Date(new Date().toISOString().slice(0, 10)).getTime();
            const withDays = kpi.deadlines.map((d) => {
              const dMs = d.date ? new Date(String(d.date).slice(0, 10)).getTime() : NaN;
              const diffDays = Number.isFinite(dMs) ? Math.floor((todayMs - dMs) / 86400000) : 0;
              return { ...d, diffDays };
            });
            const overdueList = withDays.filter((d) => d.diffDays > 0).sort((a, b) => b.diffDays - a.diffDays);
            const upcomingList = withDays.filter((d) => d.diffDays <= 0).sort((a, b) => b.diffDays - a.diffDays);
            return (
              <details className="group border border-slate-200 rounded-lg bg-slate-50/80 text-xs overflow-hidden">
                <summary className="flex flex-wrap items-center justify-between gap-2 px-3 py-2 cursor-pointer select-none hover:bg-slate-100/80 transition-colors list-none">
                  <div className="flex flex-wrap items-center gap-2">
                    <AlertTriangle className="w-4 h-4 text-red-600 shrink-0" />
                    <span className="font-semibold text-slate-800">{isVi ? 'Cảnh báo EIR:' : 'EIR Alerts:'}</span>
                    <span className="px-2 py-0.5 rounded-full bg-red-100 text-red-700 font-semibold">
                      {isVi ? `${overdueList.length} Quá hạn` : `${overdueList.length} Overdue`}
                    </span>
                    <span className="px-2 py-0.5 rounded-full bg-amber-100 text-amber-800 font-semibold">
                      {isVi ? `${upcomingList.length} Sắp xuất hàng` : `${upcomingList.length} Upcoming`}
                    </span>
                  </div>
                  <span className="text-[11px] font-medium text-blue-600">
                    <span className="group-open:hidden">{isVi ? 'Xem chi tiết ▾' : 'Show details ▾'}</span>
                    <span className="hidden group-open:inline">{isVi ? 'Thu gọn ▴' : 'Hide ▴'}</span>
                  </span>
                </summary>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5 p-2.5 border-t border-slate-200 bg-white">
                  <div className="bg-red-50/70 border border-red-200 rounded-lg p-2.5 text-red-900">
                    <div className="font-semibold mb-1.5">
                      {isVi ? `Quá hạn / Chưa làm EIR (${overdueList.length})` : `Overdue / Shipped without EIR (${overdueList.length})`}
                    </div>
                    {overdueList.length === 0 ? (
                      <div className="text-red-700/70 italic">{isVi ? 'Không có đơn quá hạn.' : 'No overdue invoices.'}</div>
                    ) : (
                      <div className="flex flex-wrap gap-1.5 max-h-48 overflow-y-auto pr-1">
                        {overdueList.map((d) => (
                          <span key={d.invoice} className="px-2 py-0.5 rounded bg-white border border-red-300 font-medium text-[11px]">
                            {d.invoice} · <strong className="text-red-700">{isVi ? `${d.diffDays}n` : `${d.diffDays}d`}</strong> · {d.method} · {d.status === 'Chưa tạo' ? (isVi ? 'Chưa tạo' : 'Not Created') : d.status}
                          </span>
                        ))}
                      </div>
                    )}
                  </div>

                  <div className="bg-amber-50/70 border border-amber-200 rounded-lg p-2.5 text-amber-900">
                    <div className="font-semibold mb-1.5">
                      {isVi ? `Sắp xuất hàng (${upcomingList.length})` : `Upcoming Deadlines (${upcomingList.length})`}
                    </div>
                    {upcomingList.length === 0 ? (
                      <div className="text-amber-700/70 italic">{isVi ? 'Không có đơn sắp đến hạn.' : 'No upcoming deadlines.'}</div>
                    ) : (
                      <div className="flex flex-wrap gap-1.5 max-h-48 overflow-y-auto pr-1">
                        {upcomingList.map((d) => (
                          <span key={d.invoice} className="px-2 py-0.5 rounded bg-white border border-amber-300 font-medium text-[11px]">
                            {d.invoice} · {d.date} · {d.method} · {d.status === 'Chưa tạo' ? (isVi ? 'Chưa tạo' : 'Not Created') : d.status}
                          </span>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              </details>
            );
          })()}
        </div>

        {/* All Reports List (NO THUMBNAILS) */}
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <h2 className="text-base font-bold text-slate-900">{isVi ? 'Tất cả báo cáo' : 'All Reports'} · {filteredReports.length}</h2>
            <div className="flex flex-wrap items-center gap-2">
              {(['ALL', 'Completed', 'Draft', 'URGENT'] as const).map((f) => (
                <button
                  key={f}
                  onClick={() => setStatusFilter(f)}
                  className={`px-3 py-1 rounded-lg text-xs font-semibold border ${statusFilter === f ? 'bg-slate-900 text-white border-slate-900' : 'bg-white text-slate-600 border-slate-300'}`}
                >
                  {f === 'ALL' ? (isVi ? 'Tất cả' : 'All') : f === 'URGENT' ? (isVi ? 'Sắp / Quá hạn' : 'Urgent') : f === 'Completed' ? (isVi ? 'Hoàn thành' : 'Completed') : (isVi ? 'Bản nháp' : 'Draft')}
                </button>
              ))}
            </div>
          </div>

          <div className="relative">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
            <input
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder={isVi ? 'Tìm theo số hóa đơn, TP#, quốc gia, số cont/xe hoặc số thùng' : 'Search Invoice No., TP#, Country, Container / Truck No. or Carton Qty'}
              className="w-full pl-9 pr-3 py-2 text-sm rounded-lg border border-slate-300 focus:outline-none focus:border-blue-500"
            />
          </div>

          {loading ? (
            <div className="text-center py-8 text-sm text-slate-500">{isVi ? 'Đang tải dữ liệu...' : 'Loading data...'}</div>
          ) : filteredReports.length === 0 ? (
            <div className="text-center py-8 text-sm text-slate-400">Chưa có báo cáo nào. Bấm &quot;{isVi ? 'Tạo báo cáo mới' : 'New Report'}&quot; để bắt đầu.</div>
          ) : (
            <div className="space-y-3">
              {filteredReports.map((rep) => (
                <div key={rep.invoice_no} className="border border-slate-200 rounded-xl p-4 hover:border-slate-300 transition bg-white">
                  <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs text-slate-600">
                    <span>Invoices No. <b className="text-slate-900">{rep.invoice_no}</b></span>
                    <span>TP# <b className="text-slate-900">{rep.tp_number || '—'}</b></span>
                    <span>Country <b className="text-slate-900">{rep.destination_country || '—'}</b></span>
                    <span>{rep.equipment_type === 'Truck' ? 'Truck No.' : 'Cont/Truck no.'} <b className="text-slate-900">{rep.equipment_type === 'Truck' ? (rep.trailer_no || '—') : ((rep.equipment_no_seal || '').split(' | ')[0] || '—')}</b></span>
                    <span>Carton Qty <b className="text-slate-900">{rep.ctns} Ctns</b></span>
                    <span>{isVi ? 'Ngày BC' : 'Report Date'} <b className="text-slate-900">{rep.report_date || '—'}</b></span>
                    <span className={`px-2 py-0.5 rounded-full font-semibold ${rep.status === 'Completed' ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-100 text-slate-700'}`}>
                      {isVi ? (rep.status === 'Completed' ? 'Hoàn thành' : rep.status === 'Draft' ? 'Bản nháp' : rep.status) : rep.status}
                    </span>
                    {rep.is_locked && <span className="text-amber-600 font-semibold inline-flex items-center gap-0.5"><Lock className="w-3 h-3" /> {isVi ? 'Đã khóa' : 'Locked'}</span>}
                  </div>

                  <div className="mt-3 flex flex-wrap justify-end gap-2">
                    {rep.status === 'Completed' && (
                      <button onClick={() => handleCopyLink(rep)} className="px-3 py-1 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold inline-flex items-center gap-1">
                        <Link2 className="w-3.5 h-3.5" /> {isVi ? 'Sao chép link' : 'Copy Link'}
                      </button>
                    )}
                    <button
                      onClick={() => {
                        if (rep.status === 'Completed') {
                          const ls = getEirLockState(rep);
                          const locked = Boolean(ls.lockedForUser || ls.isOver24h || ls.isOver7Days);
                          setCompletedEditPrompt({ report: rep, locked });
                          return;
                        }
                        setIsDirty(false);
                        setEditingReport(rep);
                      }}
                      className="px-3 py-1 rounded-lg border border-slate-300 text-xs font-medium hover:bg-slate-50"
                    >
                      {isVi ? 'Xem / Sửa' : 'Edit / View'}
                    </button>
                    <button onClick={() => setPreviewReport(rep)} className="px-3 py-1 rounded-lg border border-slate-300 text-xs font-medium hover:bg-slate-50 inline-flex items-center gap-1">
                      <Eye className="w-3.5 h-3.5" /> {isVi ? 'Xem trước' : 'Preview'}
                    </button>
                    <button
                      onClick={() => {
                        setAutoPdf(true);
                        setPreviewReport(rep);
                      }}
                      className="px-3 py-1 rounded-lg border border-slate-300 text-xs font-medium hover:bg-slate-50 inline-flex items-center gap-1"
                    >
                      <Printer className="w-3.5 h-3.5" /> PDF
                    </button>
                    {hasPermission('eir', 'lock') && (
                    <button onClick={() => handleToggleLock(rep)} className="px-3 py-1 rounded-lg border border-slate-300 text-xs font-medium hover:bg-slate-50 inline-flex items-center gap-1">
                      {rep.is_locked ? <Unlock className="w-3.5 h-3.5" /> : <Lock className="w-3.5 h-3.5" />}
                      {rep.is_locked ? (isVi ? 'Mở khóa' : 'Unlock') : (isVi ? 'Khóa' : 'Lock')}
                    </button>
                    )}
                    {hasPermission('eir', 'delete') && (
                    <button onClick={() => handleDelete(rep)} className="px-3 py-1 rounded-lg border border-red-200 text-red-600 text-xs font-medium hover:bg-red-50 inline-flex items-center gap-1">
                      <Trash2 className="w-3.5 h-3.5" /> Delete
                    </button>
                    )}
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>

      {/* Modal Lookup Invoice (nhập full hoặc 4 số cuối) */}
      {lookupOpen && (
        <div className="fixed inset-0 z-[1000] bg-black/40 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl max-w-2xl w-full p-5 space-y-4 shadow-xl">
            <div className="flex justify-between items-center">
              <h3 className="text-base font-bold text-slate-900">{isVi ? 'Tra cứu số hóa đơn' : 'Invoice Lookup'}</h3>
              <button onClick={() => setLookupOpen(false)} className="p-1 rounded hover:bg-slate-100"><X className="w-4 h-4" /></button>
            </div>
            <div className="flex gap-2">
              <input
                value={lookupQuery}
                onChange={(e) => setLookupQuery(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && handleLookup()}
                placeholder={isVi ? 'Nhập đầy đủ (ON-WSV260001) hoặc 4 số cuối (0001)' : 'Enter full Invoice No. (ON-WSV260001) or last 4 digits (0001)'}
                className="flex-1 rounded-lg border-2 border-blue-500 px-4 h-11 text-base font-semibold placeholder:text-xs placeholder:font-normal placeholder:italic placeholder:text-slate-400 focus:outline-none"
                autoFocus
              />
              <button onClick={handleLookup} className="px-6 h-11 inline-flex items-center justify-center rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-sm font-semibold whitespace-nowrap">
                {isVi ? 'Tìm kiếm' : 'Search'}
              </button>
            </div>
            <p className="text-xs text-slate-500">{isVi ? 'Định dạng: ON-WSVyyxxxx / WSVyyxxxx hoặc 4 chữ số cuối (0001–9999).' : 'Format: ON-WSVyyxxxx / WSVyyxxxx or last 4 digits (0001–9999).'}</p>
            {lookupError && <div className="text-xs text-red-600 bg-red-50 border border-red-200 rounded-lg p-2">{lookupError}</div>}
            {lookupMatch && (
              <div className="space-y-3">
                <div className="bg-emerald-50 border border-emerald-200 text-emerald-800 rounded-lg p-2.5 text-sm font-medium">
                  {isVi ? `Tìm thấy hóa đơn ${lookupMatch.invoice} · ${lookupMatch.rows.length} dòng chi tiết` : `Found Invoice ${lookupMatch.invoice} · ${lookupMatch.rows.length} detail rows`}
                </div>
                <div className="grid grid-cols-4 gap-2 text-center">
                  <div className="border rounded-lg p-2">
                    <div className="font-bold text-slate-900">{lookupMatch.rows.reduce((s, r) => s + toNum(r.quantity_prs ?? r.qty), 0).toLocaleString('en-US')}</div>
                    <div className="text-[10px] text-slate-500">Quantity (prs)</div>
                  </div>
                  <div className="border rounded-lg p-2">
                    <div className="font-bold text-slate-900">{lookupMatch.rows.reduce((s, r) => s + toNum(r.ctns ?? r.ctns), 0).toLocaleString('en-US')}</div>
                    <div className="text-[10px] text-slate-500">Carton Quantity</div>
                  </div>
                  <div className="border rounded-lg p-2">
                    <div className="font-bold text-slate-900">{lookupMatch.rows.length}</div>
                    <div className="text-[10px] text-slate-500">Detail rows</div>
                  </div>
                  <div className="border rounded-lg p-2">
                    <div className="font-bold text-slate-900 truncate">{(lookupMatch.rows[0] as any).destination_country || (lookupMatch.rows[0] as any).destination_country || (lookupMatch.rows[0] as any).ship_to_country || (lookupMatch.rows[0] as any).market || '—'}</div>
                    <div className="text-[10px] text-slate-500">Country</div>
                  </div>
                </div>
                <div className="max-h-40 overflow-y-auto border rounded-lg">
                  <table className="w-full text-xs">
                    <thead className="bg-slate-100">
                      <tr>
                        <th className="p-2 text-left">Factory PO</th>
                        <th className="p-2 text-left">Nexus PO</th>
                        <th className="p-2 text-left">Buyer Item</th>
                        <th className="p-2 text-right">Qty</th>
                        <th className="p-2 text-right">CTNS</th>
                      </tr>
                    </thead>
                    <tbody>
                      {lookupMatch.rows.map((r, idx) => (
                        <tr key={idx} className="border-t">
                          <td className="p-2">{r.factory_po_number || r.factory_po}</td>
                          <td className="p-2">{r.nexus_po || r.po_number}</td>
                          <td className="p-2">{(r as any).buyer_item_number || (r as any)['Buyer Item Number'] || (r as any).buyer_item_number || (r as any).buyer_item_no || (r as any).art_no || (r as any).sku || (r as any).style || (r as any).style_no || '—'}</td>
                          <td className="p-2 text-right">{toNum(r.quantity_prs ?? r.qty)}</td>
                          <td className="p-2 text-right">{toNum(r.ctns ?? r.ctns)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                {(() => {
                  const inv = getInvNo(lookupMatch.rows[0] || {});
                  const existing = reports.find((r) => r.invoice_no === inv);
                  if (existing && existing.status === 'Completed') {
                    const ls = getEirLockState(existing);
                    const isOverdue = ls.lockedForUser || ls.isOver24h || ls.isOver7Days;
                    if (isOverdue) {
                      return (
                        <div className="flex flex-wrap items-center gap-2 pt-1">
                          <button
                            onClick={() => {
                              setLookupOpen(false);
                              setPreviewReport(existing);
                            }}
                            className="px-4 h-8 rounded-lg bg-slate-800 hover:bg-slate-900 text-white text-sm font-medium inline-flex items-center justify-center gap-1.5"
                          >
                            <Eye className="w-4 h-4" />
                            {isVi ? 'Mở xem báo cáo' : 'Open Report Preview'}
                          </button>
                        </div>
                      );
                    }
                    return (
                      <div className="rounded-lg border border-amber-200 bg-amber-50 p-3 space-y-2.5">
                        <div className="flex items-center gap-2 text-xs font-medium text-amber-800">
                          <AlertTriangle className="w-4 h-4 shrink-0 text-amber-600" />
                          <span>
                            {isVi
                              ? 'Báo cáo đã hoàn thành, bạn có muốn chỉnh sửa báo cáo không?'
                              : 'This report is completed. Do you want to edit it?'}
                          </span>
                        </div>
                        <div className="flex flex-wrap items-center gap-2">
                          <button
                            onClick={handleCreateOrOpenFromLookup}
                            className="px-4 h-8 rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-sm font-medium inline-flex items-center justify-center"
                          >
                            {isVi ? 'Chỉnh sửa báo cáo' : 'Edit Report'}
                          </button>
                          <button
                            onClick={() => {
                              setLookupOpen(false);
                              setPreviewReport(existing);
                            }}
                            className="px-4 h-8 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-sm font-medium inline-flex items-center justify-center gap-1.5"
                          >
                            <Eye className="w-4 h-4" />
                            {isVi ? 'Mở xem báo cáo' : 'View Report'}
                          </button>
                        </div>
                      </div>
                    );
                  }
                  return (
                    <button onClick={handleCreateOrOpenFromLookup} className="px-4 h-8 rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-sm font-medium inline-flex items-center justify-center">
                      {isVi ? 'Mở / Tạo bản nháp kiểm tra' : 'Open / Create Inspection Draft'}
                    </button>
                  );
                })()}
              </div>
            )}
          </div>
        </div>
      )}

      {/* Preview Modal from List */}
      <EirPrintStyles />
      {previewReport && !editingReport && <EirTemplatePreview report={{ ...previewReport, po_items: (previewReport.po_items || []).map((p) => { if (p.buyer_item_number) return p; const match = lpRows.find((r) => (p.factory_po && String(r.factory_po_number ?? r.factory_po ?? '').trim() === p.factory_po.trim()) || (p.nexus_po && String(r.po_number ?? r.nexus_po ?? '').trim() === p.nexus_po.trim())); return { ...p, buyer_item_number: String(match?.buyer_item_number ?? (match as any)?.buyer_item_number ?? '') }; }) }} templateTitle={templateTitle} autoDownloadPdf={autoPdf} onClose={() => { setAutoPdf(false); setPreviewReport(null); }} />}
      {validationModal && (
        <div className="fixed inset-0 z-[100] flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-md rounded-xl bg-white border border-slate-200 shadow-2xl overflow-hidden">
            <div className="flex items-center gap-2.5 bg-amber-50 border-b border-amber-200 px-4 py-3">
              <AlertTriangle className="w-5 h-5 text-amber-600 shrink-0" />
              <h3 className="text-sm font-bold text-amber-900">{validationModal.title}</h3>
            </div>
            <div className="p-4 text-sm text-slate-700 space-y-3">
              <p className="font-medium text-slate-800">
                {isVi ? 'Các mục còn thiếu:' : 'Missing required items:'}
              </p>
              <ul className="list-disc pl-5 space-y-1 text-red-700">
                {validationModal.items.map((item, idx) => (
                  <li key={idx}>{item}</li>
                ))}
              </ul>
              <p className="text-xs text-slate-500 pt-1">{validationModal.note}</p>
            </div>
            <div className="flex justify-end bg-slate-50 border-t border-slate-200 px-4 py-2.5">
              <button
                type="button"
                onClick={() => setValidationModal(null)}
                className="px-4 h-8 rounded-lg bg-slate-900 text-white text-xs font-semibold hover:bg-slate-800"
              >
                {isVi ? 'Đã hiểu' : 'OK'}
              </button>
            </div>
          </div>
        </div>
      )}
    
      {completedEditPrompt && (
        <div className="fixed inset-0 bg-slate-900/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-xl shadow-xl border border-amber-200 max-w-md w-full p-5 space-y-4">
            <div className="flex items-start gap-2.5 text-amber-800">
              <AlertTriangle className="w-5 h-5 shrink-0 text-amber-600 mt-0.5" />
              <div className="space-y-1">
                <div className="text-sm font-bold">
                  {isVi ? 'Báo cáo đã hoàn thành' : 'Report Completed'} — {completedEditPrompt.report.invoice_no}
                </div>
                <p className="text-xs leading-relaxed text-amber-900">
                  {completedEditPrompt.locked
                    ? (isVi
                        ? 'Báo cáo đã hoàn thành và đã bị khóa chỉnh sửa theo quy định (quá hạn/đã khóa). Bạn chỉ có thể mở xem báo cáo.'
                        : 'This report is completed and locked for editing. You can only view the report.')
                    : (isVi
                        ? 'Báo cáo đã hoàn thành, bạn có muốn chỉnh sửa báo cáo không?'
                        : 'This report is completed. Do you want to edit it?')}
                </p>
              </div>
            </div>
            <div className="flex flex-wrap items-center justify-end gap-2 pt-1">
              <button
                type="button"
                onClick={() => setCompletedEditPrompt(null)}
                className="px-3.5 h-8 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium"
              >
                {isVi ? 'Đóng' : 'Cancel'}
              </button>
              <button
                type="button"
                onClick={() => {
                  const target = completedEditPrompt.report;
                  setCompletedEditPrompt(null);
                  setPreviewReport(target);
                }}
                className="px-3.5 h-8 rounded-lg border border-slate-300 bg-slate-100 hover:bg-slate-200 text-slate-800 text-xs font-medium inline-flex items-center gap-1.5"
              >
                <Eye className="w-3.5 h-3.5" />
                {isVi ? 'Mở xem báo cáo' : 'View Report'}
              </button>
              {!completedEditPrompt.locked && (
                <button
                  type="button"
                  onClick={() => {
                    const target = completedEditPrompt.report;
                    setCompletedEditPrompt(null);
                    setIsDirty(false);
                    setEditingReport(target);
                  }}
                  className="px-3.5 h-8 rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-xs font-medium"
                >
                  {isVi ? 'Chỉnh sửa báo cáo' : 'Edit Report'}
                </button>
              )}
            </div>
          </div>
        </div>
      )}
</div>
  );
}