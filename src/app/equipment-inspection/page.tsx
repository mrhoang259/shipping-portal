'use client';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import { createClient } from '@supabase/supabase-js';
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
  invoice_number?: string;
  factory_po_number?: string;
  factory_po?: string;
  nexus_po?: string;
  po_number?: string;
  buyer_item?: string;
  art_no?: string;
  sku?: string;
  quantity_prs?: number | string;
  qty?: number | string;
  ctns?: number | string;
  carton_qty?: number | string;
  country?: string;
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
  buyer_item: string;
  quantity: number;
  ctns: number;
  customer_po?: string;
  customer_buyer_item?: string;
}

interface EquipmentReport {
  id?: string;
  invoice_no: string;
  tp_number: string;
  vendor_booking_no: string;
  country: string;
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
  carton_qty: number;
  total_qty: number;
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

const getInvNo = (r: LoadPlanRow) => String(r.invoice_no ?? r.invoice_number ?? '').trim();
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

export default function EquipmentReportPage() {
  const [lpRows, setLpRows] = useState<LoadPlanRow[]>([]);
  const [reports, setReports] = useState<EquipmentReport[]>([]);
  const [loading, setLoading] = useState(true);
  const [toast, setToast] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const [searchTerm, setSearchTerm] = useState('');
  const [statusFilter, setStatusFilter] = useState<'ALL' | 'Completed' | 'Draft' | 'URGENT'>('ALL');

  // Modals
  const [lookupOpen, setLookupOpen] = useState(false);
  const [lookupQuery, setLookupQuery] = useState('');
  const [lookupMatch, setLookupMatch] = useState<{ invoice: string; rows: LoadPlanRow[] } | null>(null);
  const [lookupError, setLookupError] = useState('');

  const [editingReport, setEditingReport] = useState<EquipmentReport | null>(null);
  const [previewReport, setPreviewReport] = useState<EquipmentReport | null>(null);
  const [saving, setSaving] = useState(false);
  const [isDirty, setIsDirty] = useState(false);

  const showToast = (type: 'ok' | 'err', text: string) => {
    setToast({ type, text });
    if (type === 'ok') setTimeout(() => setToast(null), 2500);
  };

  const loadData = async () => {
    setLoading(true);
    const [lpRes, repRes] = await Promise.all([
      supabase.from('load_plan_state').select('rows').eq('id', 'main').maybeSingle(),
      supabase.from('equipment_reports').select('*').order('updated_at', { ascending: false }),
    ]);
    if (!lpRes.error && lpRes.data && Array.isArray(lpRes.data.rows)) {
      setLpRows(lpRes.data.rows as LoadPlanRow[]);
    }
    if (!repRes.error && repRes.data) setReports(repRes.data as EquipmentReport[]);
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
      return [r.invoice_no, r.tp_number, r.country, r.trailer_no, r.equipment_no_seal, String(r.carton_qty)]
        .join(' ')
        .toLowerCase()
        .includes(q);
    });
  }, [reports, searchTerm, statusFilter]);

  const handleLookup = () => {
    const q = lookupQuery.trim().toUpperCase();
    setLookupError('');
    setLookupMatch(null);
    if (!q) {
      setLookupError('Vui lòng nhập số Invoice đầy đủ hoặc 4 số cuối.');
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
      setLookupError(`Không tìm thấy lô hàng nào khớp với "${lookupQuery}".`);
      return;
    }
    setLookupMatch({ invoice: foundInv, rows: allByInv.get(foundInv)! });
  };

  const handleCreateOrOpenFromLookup = () => {
    if (!lookupMatch) return;
    const existing = reports.find((r) => r.invoice_no === lookupMatch.invoice);
    if (existing) {
      setIsDirty(false);
      setEditingReport(existing);
      setLookupOpen(false);
      return;
    }
    const rows = lookupMatch.rows;
    const first = rows[0];
    const poItems: PoItem[] = rows.map((r) => ({
      factory_po: String(r.factory_po_number ?? r.factory_po ?? ''),
      nexus_po: String(r.nexus_po ?? r.po_number ?? ''),
      buyer_item: String((r as any).buyer_item ?? (r as any).buyer_item_no ?? (r as any).art_no ?? (r as any).sku ?? (r as any).style ?? (r as any).style_no ?? (r as any).item_no ?? ''),
      quantity: toNum(r.quantity_prs ?? r.qty),
      ctns: toNum(r.carton_qty ?? r.ctns),
      customer_po: String(r.customer_po ?? ''),
      customer_buyer_item: String(r.customer_buyer_item ?? ''),
    }));
    const totalQty = poItems.reduce((s, p) => s + p.quantity, 0);
    const totalCtns = poItems.reduce((s, p) => s + p.ctns, 0);
    const newRep: EquipmentReport = {
      invoice_no: lookupMatch.invoice,
      tp_number: String(first.nexus_booking_tp ?? '').trim(),
      vendor_booking_no: String(first.vendor_booking_no ?? '').trim(),
      country: String((first as any).country ?? (first as any).destination_country ?? (first as any).ship_to_country ?? (first as any).market ?? '').trim(),
      final_destination: String(first.final_destination_nxs ?? first.final_destination ?? '').trim(),
      manufacturer_name: 'WHISTLING SCIF (VIET NAM) CO., LTD.',
      driver_name_tel: '',
      trailer_no: String(first.truck_no ?? '').trim(),
      equipment_no_seal: [first.container_no, first.seal_no].filter(Boolean).join(' / '),
      equipment_type: 'Truck',
      shipment_method: String(first.shipment_method ?? '').trim(),
      ex_factory_date: getDateOnly((first as any).exit_factory || (first as any).exit_factory_date || (first as any).ex_factory_date || (first as any).etd || (first as any).cutoff_time),
      cutoff_time: getDateOnly(first.cutoff_time),
      report_date: new Date().toISOString().slice(0, 10),
      carton_qty: totalCtns,
      total_qty: totalQty,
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

  const handleSaveReport = async (targetStatus: 'Draft' | 'Completed') => {
    if (!editingReport) return;
    setSaving(true);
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
      showToast('err', `Lỗi lưu báo cáo: ${error.message}`);
      return;
    }
    const saved = data as EquipmentReport;
    setReports((prev) => {
      const idx = prev.findIndex((r) => r.invoice_no === saved.invoice_no);
      if (idx >= 0) return prev.map((r) => (r.invoice_no === saved.invoice_no ? saved : r));
      return [saved, ...prev];
    });
    setIsDirty(false);
    setEditingReport(saved);
    showToast('ok', targetStatus === 'Completed' ? 'Đã hoàn thành báo cáo EIR!' : 'Đã lưu nháp EIR!');
  };

  const handleToggleLock = async (rep: EquipmentReport) => {
    const nextLock = !rep.is_locked;
    const { error } = await supabase
      .from('equipment_reports')
      .update({ is_locked: nextLock })
      .eq('invoice_no', rep.invoice_no);
    if (error) {
      showToast('err', `Lỗi khóa: ${error.message}`);
      return;
    }
    setReports((prev) => prev.map((r) => (r.invoice_no === rep.invoice_no ? { ...r, is_locked: nextLock } : r)));
    showToast('ok', nextLock ? 'Đã khóa báo cáo!' : 'Đã mở khóa báo cáo!');
  };

  const handleDelete = async (rep: EquipmentReport) => {
    if (rep.is_locked) {
      showToast('err', 'Báo cáo đang khóa, vui lòng mở khóa trước khi xóa.');
      return;
    }
    if (!confirm(`Xóa báo cáo EIR của Invoice ${rep.invoice_no}?`)) return;
    const { error } = await supabase.from('equipment_reports').delete().eq('invoice_no', rep.invoice_no);
    if (error) {
      showToast('err', `Lỗi xóa: ${error.message}`);
      return;
    }
    setReports((prev) => prev.filter((r) => r.invoice_no !== rep.invoice_no));
    showToast('ok', 'Đã xóa báo cáo.');
  };

  const handleCopyLink = (rep: EquipmentReport) => {
    const url = `${window.location.origin}/equipment-inspection?invoice=${encodeURIComponent(rep.invoice_no)}`;
    navigator.clipboard?.writeText(url);
    showToast('ok', `Đã copy link báo cáo ${rep.invoice_no}`);
  };

  const updatePhotoSlot = async (groupId: string, slotIdx: 0 | 1, file: File) => {
    if (!editingReport) return;
    try {
      const dataUrl = await compressImageToDataUrl(file);
      setEditingReport((prev) => {
        if (!prev) return prev;
        const curr: [string, string] = prev.photos?.[groupId] ? [prev.photos[groupId][0] || '', prev.photos[groupId][1] || ''] : ['', ''];
        curr[slotIdx] = dataUrl;
        return { ...prev, photos: { ...prev.photos, [groupId]: curr } };
      });
      showToast('ok', 'Đã chèn hình ảnh!');
    } catch {
      showToast('err', 'Không thể đọc file ảnh.');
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
                  Equipment Inspection Report — {editingReport.invoice_no}
                </h1>
                <p className="text-xs text-slate-500">
                  {editingReport.shipment_method} · Status:{' '}
                  <span className={editingReport.status === 'Completed' ? 'text-emerald-600 font-semibold' : 'text-amber-600 font-semibold'}>
                    {editingReport.status}
                  </span>
                </p>
              </div>
            </div>
            <div className="flex flex-wrap gap-2">
              <button onClick={() => setPreviewReport(editingReport)} className="px-3 py-1.5 rounded-lg border border-slate-300 bg-white text-sm font-medium inline-flex items-center gap-1.5 hover:bg-slate-50">
                <Eye className="w-4 h-4" /> Preview
              </button>
              <button disabled={saving || editingReport.is_locked} onClick={() => handleSaveReport('Draft')} className="px-3 py-1.5 rounded-lg border border-slate-300 bg-slate-100 text-sm font-medium inline-flex items-center gap-1.5 disabled:opacity-50">
                <Save className="w-4 h-4" /> Lưu nháp
              </button>
              <button disabled={saving || editingReport.is_locked} onClick={() => handleSaveReport('Completed')} className="px-3.5 py-1.5 rounded-lg bg-blue-600 text-white text-sm font-medium inline-flex items-center gap-1.5 hover:bg-blue-700 disabled:opacity-50">
                <CheckCircle2 className="w-4 h-4" /> Hoàn thành
              </button>
            </div>
          </div>

          {/* I. Thông tin lô hàng */}
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <h2 className="text-sm font-bold text-slate-800 mb-3 border-b pb-2">I. SHIPMENT & CONTAINER INFORMATION</h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-sm">
              <label className="block">
                <span className="text-xs text-slate-500">Manufacturer Name</span>
                <input value={editingReport.manufacturer_name} onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, manufacturer_name: e.target.value }); }} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-1.5" />
              </label>
              <label className="block">
                <span className="text-xs text-slate-500">Final Destination</span>
                <input value={editingReport.final_destination} onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, final_destination: e.target.value }); }} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-1.5" />
              </label>
              <label className="block">
                <span className="text-xs text-slate-500">Driver Name & Tel#</span>
                <input value={editingReport.driver_name_tel} onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, driver_name_tel: e.target.value }); }} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-1.5" />
              </label>
              <label className="block">
                <span className="text-xs text-slate-500">Country</span>
                <input value={editingReport.country} onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, country: e.target.value }); }} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-1.5" />
              </label>
              <label className="block">
                <span className="text-xs text-slate-500">Trailer No. / Số xe</span>
                <input value={editingReport.trailer_no} onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, trailer_no: e.target.value }); }} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-1.5" />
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
                  className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-1.5"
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
                  className="w-full rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
                />
                <div className="grid grid-cols-2 gap-2">
                  <input
                    value={(editingReport.equipment_no_seal || '').split(' | ')[1] || ''}
                    onChange={(e) => {
                      const parts = (editingReport.equipment_no_seal || '').split(' | ');
                      setIsDirty(true);
                      setEditingReport({ ...editingReport, equipment_no_seal: [parts[0] || '', e.target.value, parts[2] || ''].join(' | ') });
                    }}
                    placeholder="Seal 1"
                    className="w-full rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
                  />
                  <input
                    value={(editingReport.equipment_no_seal || '').split(' | ')[2] || ''}
                    onChange={(e) => {
                      const parts = (editingReport.equipment_no_seal || '').split(' | ');
                      setIsDirty(true);
                      setEditingReport({ ...editingReport, equipment_no_seal: [parts[0] || '', parts[1] || '', e.target.value].join(' | ') });
                    }}
                    placeholder="Seal 2"
                    className="w-full rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
                  />
                </div>
              </div>
              <div className="block space-y-1.5">
                <span className="text-xs text-slate-500">Ex-Factory Date & Remark</span>
                <input
                  type="date"
                  value={editingReport.ex_factory_date}
                  onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, ex_factory_date: e.target.value }); }}
                  className="w-full rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
                />
                <input
                  value={editingReport.remark}
                  onChange={(e) => { setIsDirty(true); setEditingReport({ ...editingReport, remark: e.target.value }); }}
                  placeholder="Remark..."
                  className="w-full rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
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
            <h2 className="text-sm font-bold text-slate-800 mb-3 border-b pb-2">II. EQUIPMENT INSPECTION CHECKLIST</h2>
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
                          onClick={() =>
                            setEditingReport({
                              ...editingReport,
                              checklist_ii: { ...editingReport.checklist_ii, [item.id]: { ...st, status: v } },
                            })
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
          </div>

          {/* III. Post-loading checklist */}
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <h2 className="text-sm font-bold text-slate-800 mb-3 border-b pb-2">III. POST-LOADING CHECKLIST</h2>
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
                          onClick={() =>
                            setEditingReport({
                              ...editingReport,
                              checklist_iii: { ...editingReport.checklist_iii, [item.id]: { ...st, status: v } },
                            })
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
                                <img src={imgUrl} alt={`${g.label} ${slotIdx + 1}`} className="w-full h-24 object-cover rounded" />
                                <button
                                  type="button"
                                  onClick={() =>
                                    setEditingReport((prev) => {
                                      if (!prev) return prev;
                                      const next = [...(prev.photos?.[g.id] || ['', ''])] as [string, string];
                                      next[slotIdx] = '';
                                      return { ...prev, photos: { ...prev.photos, [g.id]: next } };
                                    })
                                  }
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
                {(editingReport.po_items || []).map((p, i) => (
                  <tr key={i}>
                    <td className="border p-2 text-center">{i + 1}</td>
                    <td className="border p-2 font-medium">{p.factory_po}</td>
                    <td className="border p-2">{p.nexus_po}</td>
                    <td className="border p-2">{p.buyer_item}</td>
                    <td className="border p-2 text-right">{p.quantity.toLocaleString('en-US')}</td>
                    <td className="border p-2 text-right">{p.ctns.toLocaleString('en-US')}</td>
                    <td className="border p-2">{p.customer_po || '—'}</td>
                    <td className="border p-2">{p.customer_buyer_item || '—'}</td>
                  </tr>
                ))}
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
                        <input type="date" value={sigData.date || ''} onChange={(e) => updateSig('date', e.target.value)} className="col-span-3 px-2 py-2 focus:outline-none" />
                      </div>
                      <div className="grid grid-cols-5 items-center">
                        <div className="col-span-2 bg-blue-50 px-2 py-2 font-semibold text-slate-700 border-r border-slate-300">
                          <div>{col.nameLabel.split(' / ')[0]}:</div>
                          <div className="text-[10px] italic font-normal text-slate-500">{col.nameLabel.split(' / ')[1]}</div>
                        </div>
                        <input type="text" value={sigData.name || ''} onChange={(e) => updateSig('name', e.target.value)} placeholder="Nhập tên..." className="col-span-3 px-2 py-2 focus:outline-none" />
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
        {previewReport && (
          <div className="fixed inset-0 z-[1000] bg-black/50 flex items-center justify-center p-4 overflow-y-auto">
            <div className="bg-white rounded-xl max-w-4xl w-full max-h-[90vh] overflow-y-auto p-6 space-y-4">
              <div className="flex justify-between items-center border-b pb-3 print:hidden">
                <h3 className="font-bold text-slate-900">Preview: {previewReport.invoice_no}</h3>
                <div className="flex gap-2">
                  <button onClick={() => window.print()} className="px-3 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-semibold inline-flex items-center gap-1">
                    <Printer className="w-4 h-4" /> In / Xuất PDF
                  </button>
                  <button onClick={() => setPreviewReport(null)} className="px-3 py-1.5 rounded-lg border text-xs">Đóng</button>
                </div>
              </div>
              <div className="text-center font-bold text-lg">EQUIPMENT INSPECTION REPORT FORM</div>
              <div className="grid grid-cols-2 gap-2 text-xs border p-3 rounded">
                <div><b>Manufacturer:</b> {previewReport.manufacturer_name}</div>
                <div><b>Final Destination:</b> {previewReport.final_destination}</div>
                <div><b>Driver & Tel#:</b> {previewReport.driver_name_tel || '—'}</div>
                <div><b>Country:</b> {previewReport.country}</div>
                <div><b>Trailer No.:</b> {previewReport.trailer_no || '—'}</div>
                <div><b>Vendor Booking # / TP #:</b> {[previewReport.vendor_booking_no, previewReport.tp_number].filter(Boolean).join(' / ') || '—'}</div>
                <div><b>Equipment # & Seal #:</b> {previewReport.equipment_no_seal || '—'}</div>
                <div><b>Ex-Factory Date:</b> {previewReport.ex_factory_date || '—'}</div>
                <div><b>Equipment Type:</b> {previewReport.equipment_type}</div>
                <div><b>Remark:</b> {previewReport.remark || '—'}</div>
              </div>
              <div className="grid grid-cols-2 gap-3">
                {PHOTO_GROUPS.map((g) => {
                  const pair = previewReport.photos?.[g.id] || ['', ''];
                  return (
                    <div key={g.id} className="border rounded p-2 text-xs">
                      <div className="mb-1"><div className="font-semibold">{g.label}</div><div className="text-[10px] italic text-slate-500">{(g as any).vi}</div></div>
                      <div className="grid grid-cols-2 gap-1">
                        {pair.map((u, idx) =>
                          u ? <img key={idx} src={u} className="w-full h-24 object-cover rounded" /> : <div key={idx} className="h-24 bg-slate-100 rounded flex items-center justify-center text-[10px] text-slate-400">Chưa có ảnh</div>
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        )}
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
              <h1 className="text-xl font-bold text-slate-900">Equipment Inspection Overview (EIR)</h1>
              <p className="text-xs text-slate-500">Load Plan hiện tại: <b>{currentLpMonth}</b></p>
            </div>
            <button
              onClick={() => {
                setLookupQuery('');
                setLookupMatch(null);
                setLookupError('');
                setLookupOpen(true);
              }}
              className="px-4 py-2 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-sm font-semibold inline-flex items-center gap-1.5"
            >
              <Plus className="w-4 h-4" /> Tạo báo cáo mới
            </button>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            <div className="border border-slate-200 rounded-xl p-4 bg-slate-50/50">
              <div className="text-xs text-slate-500">Tổng số lô hàng</div>
              <div className="text-2xl font-bold text-slate-900 mt-1">{kpi.total}</div>
              <div className="text-[11px] text-slate-500 mt-1">AIR, LCL & FCL</div>
            </div>
            <div className="border border-slate-200 rounded-xl p-4 bg-slate-50/50">
              <div className="text-xs text-slate-500">Đã hoàn thành</div>
              <div className="text-2xl font-bold text-emerald-600 mt-1">{kpi.completed}</div>
              <div className="text-[11px] text-slate-500 mt-1">Báo cáo trạng thái Completed</div>
            </div>
            <div className="border border-slate-200 rounded-xl p-4 bg-slate-50/50">
              <div className="text-xs text-slate-500">Chưa hoàn thành</div>
              <div className="text-2xl font-bold text-amber-600 mt-1">{kpi.pending}</div>
              <div className="text-[11px] text-slate-500 mt-1">{kpi.draft} Nháp · {kpi.notStarted} Chưa tạo</div>
            </div>
            <div className="border border-slate-200 rounded-xl p-4 bg-slate-50/50">
              <div className="text-xs text-slate-500">Nhắc nhở Deadline</div>
              <div className="text-2xl font-bold text-red-600 mt-1">{kpi.deadlines.length}</div>
              <div className="text-[11px] text-slate-500 mt-1">Lô sắp xuất trong ≤ 3 ngày</div>
            </div>
          </div>

          {kpi.deadlines.length > 0 && (
            <div className="bg-amber-50 border border-amber-200 rounded-lg p-3 text-xs text-amber-900 flex flex-wrap items-center gap-2">
              <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
              <span className="font-semibold">Deadline cần chú ý:</span>
              {kpi.deadlines.slice(0, 5).map((d) => (
                <span key={d.invoice} className="px-2 py-0.5 rounded bg-white border border-amber-300 font-medium">
                  {d.invoice} ({d.method} · {d.date} · {d.status})
                </span>
              ))}
            </div>
          )}
        </div>

        {/* All Reports List (NO THUMBNAILS) */}
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <h2 className="text-base font-bold text-slate-900">All Reports · {filteredReports.length}</h2>
            <div className="flex flex-wrap items-center gap-2">
              {(['ALL', 'Completed', 'Draft', 'URGENT'] as const).map((f) => (
                <button
                  key={f}
                  onClick={() => setStatusFilter(f)}
                  className={`px-3 py-1 rounded-lg text-xs font-semibold border ${statusFilter === f ? 'bg-slate-900 text-white border-slate-900' : 'bg-white text-slate-600 border-slate-300'}`}
                >
                  {f === 'ALL' ? 'Tất cả' : f === 'URGENT' ? 'Sắp / Quá hạn' : f}
                </button>
              ))}
            </div>
          </div>

          <div className="relative">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
            <input
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="Search invoices No., TP#, Country, Container / Truck No. or Carton Qty"
              className="w-full pl-9 pr-3 py-2 text-sm rounded-lg border border-slate-300 focus:outline-none focus:border-blue-500"
            />
          </div>

          {loading ? (
            <div className="text-center py-8 text-sm text-slate-500">Đang tải dữ liệu...</div>
          ) : filteredReports.length === 0 ? (
            <div className="text-center py-8 text-sm text-slate-400">Chưa có báo cáo nào. Bấm &quot;Tạo báo cáo mới&quot; để bắt đầu.</div>
          ) : (
            <div className="space-y-3">
              {filteredReports.map((rep) => (
                <div key={rep.invoice_no} className="border border-slate-200 rounded-xl p-4 hover:border-slate-300 transition bg-white">
                  <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs text-slate-600">
                    <span>Invoices No. <b className="text-slate-900">{rep.invoice_no}</b></span>
                    <span>TP# <b className="text-slate-900">{rep.tp_number || '—'}</b></span>
                    <span>Country <b className="text-slate-900">{rep.country || '—'}</b></span>
                    <span>{rep.equipment_type === 'Truck' ? 'Truck No.' : 'Container No.'} <b className="text-slate-900">{rep.equipment_type === 'Truck' ? (rep.trailer_no || '—') : ((rep.equipment_no_seal || '').split(' | ')[0] || '—')}</b></span>
                    <span>Carton Qty <b className="text-slate-900">{rep.carton_qty} Ctns</b></span>
                    <span>Ngày BC <b className="text-slate-900">{rep.report_date || '—'}</b></span>
                    <span className={`px-2 py-0.5 rounded-full font-semibold ${rep.status === 'Completed' ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-100 text-slate-700'}`}>
                      {rep.status}
                    </span>
                    {rep.is_locked && <span className="text-amber-600 font-semibold inline-flex items-center gap-0.5"><Lock className="w-3 h-3" /> Locked</span>}
                  </div>

                  <div className="mt-3 flex flex-wrap justify-end gap-2">
                    {rep.status === 'Completed' && (
                      <button onClick={() => handleCopyLink(rep)} className="px-3 py-1 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold inline-flex items-center gap-1">
                        <Link2 className="w-3.5 h-3.5" /> Copy Link
                      </button>
                    )}
                    <button onClick={() => { setIsDirty(false); setEditingReport(rep); }} className="px-3 py-1 rounded-lg border border-slate-300 text-xs font-medium hover:bg-slate-50">
                      Edit / View
                    </button>
                    <button onClick={() => setPreviewReport(rep)} className="px-3 py-1 rounded-lg border border-slate-300 text-xs font-medium hover:bg-slate-50 inline-flex items-center gap-1">
                      <Eye className="w-3.5 h-3.5" /> Preview
                    </button>
                    <button
                      onClick={() => {
                        setPreviewReport(rep);
                        setTimeout(() => window.print(), 300);
                      }}
                      className="px-3 py-1 rounded-lg border border-slate-300 text-xs font-medium hover:bg-slate-50 inline-flex items-center gap-1"
                    >
                      <Printer className="w-3.5 h-3.5" /> PDF
                    </button>
                    <button onClick={() => handleToggleLock(rep)} className="px-3 py-1 rounded-lg border border-slate-300 text-xs font-medium hover:bg-slate-50 inline-flex items-center gap-1">
                      {rep.is_locked ? <Unlock className="w-3.5 h-3.5" /> : <Lock className="w-3.5 h-3.5" />}
                      {rep.is_locked ? 'Unlock' : 'Lock'}
                    </button>
                    <button onClick={() => handleDelete(rep)} className="px-3 py-1 rounded-lg border border-red-200 text-red-600 text-xs font-medium hover:bg-red-50 inline-flex items-center gap-1">
                      <Trash2 className="w-3.5 h-3.5" /> Delete
                    </button>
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
              <h3 className="text-base font-bold text-slate-900">Invoices Number</h3>
              <button onClick={() => setLookupOpen(false)} className="p-1 rounded hover:bg-slate-100"><X className="w-4 h-4" /></button>
            </div>
            <div className="flex gap-2">
              <input
                value={lookupQuery}
                onChange={(e) => setLookupQuery(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && handleLookup()}
                placeholder="Nhập full (ON-WSV260016) hoặc 4 số cuối (0016)"
                className="flex-1 rounded-lg border-2 border-blue-500 px-3 py-2 text-base font-semibold focus:outline-none"
                autoFocus
              />
              <button onClick={handleLookup} className="px-5 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-sm font-semibold">
                Lookup
              </button>
            </div>
            <p className="text-xs text-slate-500">Format: ON-WSVyyxxxx / WSVyyxxxx hoặc 4 chữ số cuối (0001–9999).</p>
            {lookupError && <div className="text-xs text-red-600 bg-red-50 border border-red-200 rounded-lg p-2">{lookupError}</div>}
            {lookupMatch && (
              <div className="space-y-3">
                <div className="bg-emerald-50 border border-emerald-200 text-emerald-800 rounded-lg p-2.5 text-sm font-medium">
                  Found Invoice {lookupMatch.invoice} · {lookupMatch.rows.length} detail rows
                </div>
                <div className="grid grid-cols-4 gap-2 text-center">
                  <div className="border rounded-lg p-2">
                    <div className="font-bold text-slate-900">{lookupMatch.rows.reduce((s, r) => s + toNum(r.quantity_prs ?? r.qty), 0).toLocaleString('en-US')}</div>
                    <div className="text-[10px] text-slate-500">Quantity (prs)</div>
                  </div>
                  <div className="border rounded-lg p-2">
                    <div className="font-bold text-slate-900">{lookupMatch.rows.reduce((s, r) => s + toNum(r.carton_qty ?? r.ctns), 0).toLocaleString('en-US')}</div>
                    <div className="text-[10px] text-slate-500">Carton Quantity</div>
                  </div>
                  <div className="border rounded-lg p-2">
                    <div className="font-bold text-slate-900">{lookupMatch.rows.length}</div>
                    <div className="text-[10px] text-slate-500">Detail rows</div>
                  </div>
                  <div className="border rounded-lg p-2">
                    <div className="font-bold text-slate-900 truncate">{(lookupMatch.rows[0] as any).country || (lookupMatch.rows[0] as any).destination_country || (lookupMatch.rows[0] as any).ship_to_country || (lookupMatch.rows[0] as any).market || '—'}</div>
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
                          <td className="p-2">{(r as any).buyer_item || (r as any).buyer_item_no || (r as any).art_no || (r as any).sku || (r as any).style || (r as any).style_no || '—'}</td>
                          <td className="p-2 text-right">{toNum(r.quantity_prs ?? r.qty)}</td>
                          <td className="p-2 text-right">{toNum(r.carton_qty ?? r.ctns)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <button onClick={handleCreateOrOpenFromLookup} className="px-4 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-sm font-semibold">
                  Open / Create Inspection Draft
                </button>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Preview Modal from List */}
      {previewReport && !editingReport && (
        <div className="fixed inset-0 z-[1000] bg-black/50 flex items-center justify-center p-4 overflow-y-auto">
          <div className="bg-white rounded-xl max-w-4xl w-full max-h-[90vh] overflow-y-auto p-6 space-y-4">
            <div className="flex justify-between items-center border-b pb-3 print:hidden">
              <h3 className="font-bold text-slate-900">Preview: {previewReport.invoice_no}</h3>
              <div className="flex gap-2">
                <button onClick={() => window.print()} className="px-3 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-semibold inline-flex items-center gap-1">
                  <Printer className="w-4 h-4" /> In / Xuất PDF
                </button>
                <button onClick={() => setPreviewReport(null)} className="px-3 py-1.5 rounded-lg border text-xs">Đóng</button>
              </div>
            </div>
            <div className="text-center font-bold text-lg">EQUIPMENT INSPECTION REPORT FORM</div>
            <div className="grid grid-cols-2 gap-2 text-xs border p-3 rounded">
              <div><b>Manufacturer:</b> {previewReport.manufacturer_name}</div>
              <div><b>Final Destination:</b> {previewReport.final_destination}</div>
              <div><b>Driver & Tel#:</b> {previewReport.driver_name_tel || '—'}</div>
              <div><b>Country:</b> {previewReport.country}</div>
              <div><b>Trailer No.:</b> {previewReport.trailer_no || '—'}</div>
              <div><b>Vendor Booking # / TP #:</b> {[previewReport.vendor_booking_no, previewReport.tp_number].filter(Boolean).join(' / ') || '—'}</div>
              <div><b>Equipment # & Seal #:</b> {previewReport.equipment_no_seal || '—'}</div>
              <div><b>Ex-Factory Date:</b> {previewReport.ex_factory_date || '—'}</div>
              <div><b>Equipment Type:</b> {previewReport.equipment_type}</div>
              <div><b>Remark:</b> {previewReport.remark || '—'}</div>
            </div>
            <div className="grid grid-cols-2 gap-3">
              {PHOTO_GROUPS.map((g) => {
                const pair = previewReport.photos?.[g.id] || ['', ''];
                return (
                  <div key={g.id} className="border rounded p-2 text-xs">
                    <div className="mb-1"><div className="font-semibold">{g.label}</div><div className="text-[10px] italic text-slate-500">{(g as any).vi}</div></div>
                    <div className="grid grid-cols-2 gap-1">
                      {pair.map((u, idx) =>
                        u ? <img key={idx} src={u} className="w-full h-24 object-cover rounded" /> : <div key={idx} className="h-24 bg-slate-100 rounded flex items-center justify-center text-[10px] text-slate-400">Chưa có ảnh</div>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
