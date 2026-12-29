'use client';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import { verifyAndConsumeSeals } from '@/lib/sealVerification';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import {
  FileText,
  Search,
  Upload,
  Download,
  Save,
  Trash2,
  ChevronDown,
  ChevronRight,
  Plus,
  RefreshCw,
  CheckCircle2,
  AlertCircle,
  Package,
  Truck,
  Eye,
  X,
  Printer,
  Pencil,
  RotateCcw,
  Clock,
  AlertTriangle,
} from 'lucide-react';
import { supabase } from '@/lib/supabase';
import { useAuth } from '@/components/AuthProvider';
import { useLanguage } from '@/components/LanguageProvider';

// ── Cấu hình Size theo đúng Delivery note (template).xlsx (cột E -> Y = 21 size) ──
const SIZE_COLUMNS = [
  { col: 'E', uk: '3', usM: 'M3.5', usW: 'W5' },
  { col: 'F', uk: '3.5', usM: 'M4', usW: 'W5.5' },
  { col: 'G', uk: '4', usM: 'M4.5', usW: 'W6' },
  { col: 'H', uk: '4.5', usM: 'M5', usW: 'W6.5' },
  { col: 'I', uk: '5', usM: 'M5.5', usW: 'W7' },
  { col: 'J', uk: '5.5', usM: 'M6', usW: 'W7.5' },
  { col: 'K', uk: '6', usM: 'M6.5', usW: 'W8' },
  { col: 'L', uk: '6.5', usM: 'M7', usW: 'W8.5' },
  { col: 'M', uk: '7', usM: 'M7.5', usW: 'W9' },
  { col: 'N', uk: '7.5', usM: 'M8', usW: 'W9.5' },
  { col: 'O', uk: '8', usM: 'M8.5', usW: 'W10' },
  { col: 'P', uk: '8.5', usM: 'M9', usW: 'W10.5' },
  { col: 'Q', uk: '9', usM: 'M9.5', usW: 'W11' },
  { col: 'R', uk: '9.5', usM: 'M10', usW: 'W11.5' },
  { col: 'S', uk: '10', usM: 'M10.5', usW: 'W12' },
  { col: 'T', uk: '10.5', usM: 'M11', usW: 'W12.5' },
  { col: 'U', uk: '11', usM: 'M11.5', usW: 'W13' },
  { col: 'V', uk: '11.5', usM: 'M12', usW: 'W13.5' },
  { col: 'W', uk: '12', usM: 'M12.5', usW: 'W14' },
  { col: 'X', uk: '12.5', usM: 'M13', usW: 'W14.5' },
  { col: 'Y', uk: '13.5', usM: 'M14', usW: 'W15.5' },
] as const;

const ASP_CONSIGNEE = 'AUGUST SPORTS CO., LTD';
const ASP_ADDRESS =
  'Road 8, Tam Phuoc Industrial Park, Tam Phuoc Ward, Bien Hoa City, Dong Nai Province, Vietnam';

type CustomerType = 'ON' | 'ASP';

interface DNLineItem {
  fpo: string;
  po_number: string;
  color: string;
  buyer_item_number?: string;
  sizes: Record<string, number>; // key = uk size string ('3', '3.5', ..., '13.5')
  quantity_prs: number;
  ctns: number;
  ss_qty?: number;
}

interface DeliveryNoteRecord {
  id: string;
  dn_number: string;
  invoice_no: string;
  customer: CustomerType;
  consignee: string | null;
  address: string | null;
  country: string | null;
  style: string | null;
  buyer_item_number: string | null;
  delivery_date: string;
  delivered_by?: string | null;
  cont_truck_no: string | null;
  seal_1: string | null;
  seal_2: string | null;
  quantity_prs: number;
  ctns: number;
  note: string | null;
  status: string;
  created_by: string | null;
  created_at: string;
  items?: Array<{
    id: string;
    dn_id: string;
    fpo: string;
    po_number: string | null;
    color: string | null;
    sizes_json: Record<string, number>;
    quantity_prs: number;
    ctns: number;
  }>;
}

// ── Helper đọc linh hoạt key từ dòng JSON của Shipping Summary / Load Plan ──
function pickField(obj: any, candidates: string[]): string {
  if (!obj) return '';
  for (const k of candidates) {
    const v = obj[k];
    if (v !== undefined && v !== null && String(v).trim() !== '') return String(v).trim();
  }
  const lowerMap = new Map<string, any>();
  for (const [k, v] of Object.entries(obj)) {
    lowerMap.set(k.toLowerCase().replace(/[^a-z0-9]/g, ''), v);
  }
  for (const k of candidates) {
    const norm = k.toLowerCase().replace(/[^a-z0-9]/g, '');
    const v = lowerMap.get(norm);
    if (v !== undefined && v !== null && String(v).trim() !== '') return String(v).trim();
  }
  return '';
}

function getSSFpo(r: any): string {
  return pickField(r, ['factory_po_number', 'fpo', 'Factory PO Number', "WSV'S PO", 'factory_po', 'wsv_po']);
}
function getSSPo(r: any): string {
  return pickField(r, ['Customer PO Number', 'po_number', 'po_number', 'customer_po_no', 'Customer PO No.', 'po_no', 'po']);
}
function getSSColor(r: any): string {
  return pickField(r, ['Color Description', 'color_description', 'color', 'color_way', 'COLOR WAY', 'colour']);
}
function getSSBuyerItem(r: any): string {
  return pickField(r, ['buyer_item_number', 'buyer_item_number', 'BUYER ITEM', 'item_no']);
}
function getSSStyle(r: any): string {
  return pickField(r, ['Style Description', 'style_description', 'style', 'model', 'MODEL', 'style_name']);
}
function getSSCountry(r: any): string {
  return pickField(r, ['destination_country', 'country', 'DESTINATION COUNTRY', 'COUNTRY']);
}
function getSSFinalDest(r: any): string {
  return pickField(r, ['final_destination_nxs', 'Final destination_Nxs', 'final_destination', 'consignee']);
}
function getSSInvoice(r: any): string {
  return pickField(r, ['invoice_no', 'invoice_no', 'Invoice No', 'Invoice No.', 'inv_no', 'invoice', 'commercial_invoice']);
}
function getSSBuyer(r: any): string {
  return pickField(r, ['buyer', 'customer', 'brand', 'account']);
}
function getSSQty(r: any): number {
  const raw = pickField(r, ['quantity_prs', 'qty', 'order_qty', 'quantity', 'total', 'TOTAL', 'ORDER']);
  const n = Number(String(raw).replace(/,/g, ''));
  if (!Number.isNaN(n) && n > 0) return n;
  // Fallback cộng từ sizes nếu có
  const sizesObj = r?.sizes || r?.size_breakdown || r?.sizes_json;
  if (sizesObj && typeof sizesObj === 'object') {
    return Object.values(sizesObj).reduce<number>((acc, v) => acc + (Number(v) || 0), 0);
  }
  return 0;
}

function normalizeSizeKeyToUK(rawKey: string): string | null {
  const s = String(rawKey).trim().toUpperCase();
  if (!s) return null;
  for (const col of SIZE_COLUMNS) {
    if (s === col.uk || s === col.usM || s === col.usW || s === `UK ${col.uk}` || s === `UK${col.uk}`) {
      return col.uk;
    }
  }
  const numMatch = s.match(/^\d+(\.\d+)?$/);
  if (numMatch) {
    const val = String(Number(numMatch[0]));
    if (SIZE_COLUMNS.some((c) => c.uk === val)) return val;
  }
  return null;
}

function extractSizesFromSS(r: any): Record<string, number> {
  const out: Record<string, number> = {};
  const sizesObj = r?.sizes || r?.size_breakdown || r?.sizes_json;
  if (sizesObj && typeof sizesObj === 'object') {
    for (const [k, v] of Object.entries(sizesObj)) {
      const uk = normalizeSizeKeyToUK(k);
      const num = Number(v) || 0;
      if (uk && num > 0) out[uk] = (out[uk] || 0) + num;
    }
    return out;
  }
  // Fallback quét trực tiếp các cột trên object SS
  for (const [k, v] of Object.entries(r || {})) {
    const uk = normalizeSizeKeyToUK(k);
    if (!uk) continue;
    const num = Number(v) || 0;
    if (num > 0) out[uk] = (out[uk] || 0) + num;
  }
  return out;
}

function sumSizes(sizes: Record<string, number>): number {
  return SIZE_COLUMNS.reduce((acc, c) => acc + (Number(sizes[c.uk]) || 0), 0);
}

function formatDateDisplay(iso: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const day = String(d.getDate()).padStart(2, '0');
  return `${day}-${months[d.getMonth()]}-${d.getFullYear()}`;
}

export default function ShipmentTrackingPage({ mode = 'tracking' }: { mode?: 'dn' | 'tracking' } = {}) {
  const { hasPermission, isAdmin, loading: authLoading } = useAuth();
  const { locale } = useLanguage();
  const isVi = locale === 'vi';
  const canView = isAdmin || hasPermission('delivery_note', 'view');
  const canCreate = isAdmin || hasPermission('delivery_note', 'create');
  const canEdit = isAdmin || hasPermission('delivery_note', 'edit');
  const canDelete = isAdmin || hasPermission('delivery_note', 'delete');
  const canExport = isAdmin || hasPermission('delivery_note', 'export');
  const canImportAsp = isAdmin || hasPermission('delivery_note', 'import_asp');
  const canAspTracking = isAdmin || hasPermission('delivery_note', 'export_asp_tracking');
    const fileInputRef = useRef<HTMLInputElement>(null);

  const [activeTab, setActiveTab] = useState<'create' | 'asp_tracking'>('asp_tracking');
  const [trackingGroup, setTrackingGroup] = useState<string>('ASP');
  const [customCustomers, setCustomCustomers] = useState<Array<{
    id: string;
    code: string;
    name: string;
    keywords: string[];
  }>>([]);
  const [showAddCustomerModal, setShowAddCustomerModal] = useState(false);
  const [newCustCode, setNewCustCode] = useState('');
  const [newCustName, setNewCustName] = useState('');
  const [newCustKeywords, setNewCustKeywords] = useState('');
  const [savingCustomer, setSavingCustomer] = useState(false);
  const [editingCustomerId, setEditingCustomerId] = useState<string | null>(null);

  const openAddCustomerModal = () => {
    setEditingCustomerId(null);
    setNewCustCode('');
    setNewCustName('');
    setNewCustKeywords('');
    setShowAddCustomerModal(true);
  };

  const openEditCustomerModal = (c: { id: string; code: string; name: string; keywords: string[] }) => {
    setEditingCustomerId(c.id);
    setNewCustCode(c.code);
    setNewCustName(c.name);
    setNewCustKeywords((c.keywords || []).filter((k) => k.toUpperCase() !== c.code.toUpperCase()).join(', '));
    setShowAddCustomerModal(true);
  };

  const [deleteTarget, setDeleteTarget] = useState<{ id: string; code: string; name: string } | null>(null);
  const [deletePwd, setDeletePwd] = useState('');
  const [deleteErr, setDeleteErr] = useState('');
  const [deletingCust, setDeletingCust] = useState(false);

  const handleDeleteTrackingCustomer = (c: { id: string; code: string; name: string }) => {
    setDeleteTarget(c);
    setDeletePwd('');
    setDeleteErr('');
  };

  const confirmDeleteTrackingCustomer = async () => {
    if (!deleteTarget) return;
    if (!deletePwd.trim()) {
      setDeleteErr(isVi ? 'Vui lòng nhập mật khẩu Admin.' : 'Please enter your Admin password.');
      return;
    }

    setDeletingCust(true);
    setDeleteErr('');
    try {
      const { data: userData } = await supabase.auth.getUser();
      const email = userData?.user?.email;
      if (!email) throw new Error(isVi ? 'Không tìm thấy phiên đăng nhập.' : 'Session not found.');

      const { error: authErr } = await supabase.auth.signInWithPassword({
        email,
        password: deletePwd,
      });
      if (authErr) {
        setDeleteErr(isVi ? 'Mật khẩu không chính xác!' : 'Incorrect password!');
        setDeletingCust(false);
        return;
      }

      const c = deleteTarget;
      const { error } = await supabase.from('tracking_customers').delete().eq('id', c.id);
      if (error) throw error;

      setDeleteTarget(null);
      setDeletePwd('');
      setToast({
        type: 'success',
        text: isVi ? `Đã xóa khách hàng ${c.code}!` : `Deleted customer ${c.code}!`,
      });
      await loadTrackingCustomers();
      if (trackingGroup === c.code) {
        setTrackingGroup('ASP');
        setAspStatusFilter('all');
      }
    } catch (err: any) {
      setToast({
        type: 'error',
        text: err?.message || (isVi ? 'Không thể xóa khách hàng.' : 'Failed to delete customer.'),
      });
    }
  };

  const loadTrackingCustomers = async () => {
    try {
      const { data, error } = await supabase
        .from('tracking_customers')
        .select('id, code, name, keywords')
        .eq('is_active', true)
        .order('sort_order', { ascending: true })
        .order('created_at', { ascending: true });
      if (!error && Array.isArray(data)) {
        setCustomCustomers(data);
      }
    } catch (e) {
      console.error('loadTrackingCustomers error:', e);
    }
  };

  useEffect(() => {
    loadTrackingCustomers();
  }, []);

  const handleAddTrackingCustomer = async (e: React.FormEvent) => {
    e.preventDefault();
    const code = newCustCode.trim().toUpperCase();
    const name = newCustName.trim();
    const keywords = newCustKeywords
      .split(',')
      .map((k) => k.trim().toUpperCase())
      .filter(Boolean);

    if (!code || !name) {
      setToast({ type: 'error', text: isVi ? 'Vui lòng nhập Mã (Code) và Tên khách hàng!' : 'Please enter Customer Code and Name!' });
      return;
    }
    if (code === 'ASP' || code === 'ON' || code === 'OTHER') {
      setToast({ type: 'error', text: isVi ? 'Mã khách hàng không được trùng ASP, ON hoặc OTHER!' : 'Code cannot be ASP, ON, or OTHER!' });
      return;
    }

    setSavingCustomer(true);
    try {
      const finalKeywords = keywords.length > 0 ? Array.from(new Set([code, ...keywords])) : [code];
      if (editingCustomerId) {
        const { error } = await supabase
          .from('tracking_customers')
          .update({ code, name, keywords: finalKeywords })
          .eq('id', editingCustomerId);
        if (error) throw error;
        setToast({ type: 'success', text: isVi ? `Đã cập nhật khách hàng ${code}!` : `Updated customer ${code}!` });
      } else {
        const { error } = await supabase.from('tracking_customers').insert({
          code,
          name,
          keywords: finalKeywords,
          is_active: true,
          sort_order: customCustomers.length + 1,
        });
        if (error) throw error;
        setToast({ type: 'success', text: isVi ? `Đã thêm khách hàng ${code}!` : `Added customer ${code}!` });
      }

      setNewCustCode('');
      setNewCustName('');
      setNewCustKeywords('');
      setEditingCustomerId(null);
      setShowAddCustomerModal(false);
      await loadTrackingCustomers();
      setTrackingGroup(code);
      setAspStatusFilter('all');
    } catch (err: any) {
      setToast({
        type: 'error',
        text: err?.message || (isVi ? 'Không thể lưu khách hàng.' : 'Failed to save customer.'),
      });
    } finally {
      setSavingCustomer(false);
    }
  };

  const activeCustomerObj = useMemo(
    () => customCustomers.find((c) => c.code === trackingGroup) || null,
    [customCustomers, trackingGroup]
  );
  const activeGroupLabel =
    trackingGroup === 'ASP'
      ? 'ASP'
      : trackingGroup === 'OTHER'
        ? 'Other customer'
        : activeCustomerObj?.code || trackingGroup;
  const [showCreateForm, setShowCreateForm] = useState(false);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [toast, setToast] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  // Dữ liệu nguồn từ Supabase
  const [ssRows, setSsRows] = useState<any[]>([]);
  const [loadPlanRows, setLoadPlanRows] = useState<any[]>([]);
  const [packingLists, setPackingLists] = useState<any[]>([]);
  const [savedDNs, setSavedDNs] = useState<DeliveryNoteRecord[]>([]);

  // Form tạo phiếu Delivery Note
  const [invoiceNo, setInvoiceNo] = useState('');
  const [matchedInvoiceChoices, setMatchedInvoiceChoices] = useState<string[]>([]);
  const [customer, setCustomer] = useState<CustomerType>('ON');
  const [consignee, setConsignee] = useState('');
  const [address, setAddress] = useState('');
  const [country, setCountry] = useState('');
  const [style, setStyle] = useState('');
  const [buyerItem, setBuyerItem] = useState('');
  const [deliveryDate, setDeliveryDate] = useState('');
  const [deliveredBy, setDeliveredBy] = useState('');
  const [contTruckNo, setContTruckNo] = useState('');
  const [seal1, setSeal1] = useState('');
  const [seal2, setSeal2] = useState('');
  const [note, setNote] = useState('');
  const [items, setItems] = useState<DNLineItem[]>([]);

  // Tab Theo dõi ASP
  const [aspSearch, setAspSearch] = useState('');
  const [aspStatusFilter, setAspStatusFilter] = useState<'all' | 'partial' | 'unshipped' | 'done'>('all');
  const [selectedAspFpos, setSelectedAspFpos] = useState<Set<string>>(new Set());
  // Chọn vùng chữ nhật kiểu Excel cho bảng ASP Tracking
  const [aspSelStart, setAspSelStart] = useState<{ r: number; c: number } | null>(null);
  const [aspSelEnd, setAspSelEnd] = useState<{ r: number; c: number } | null>(null);
  const [isAspDragging, setIsAspDragging] = useState(false);

  const aspTableRef = React.useRef<HTMLTableElement | null>(null);

  const isAspCellSelected = (r: number, c: number) => {
    if (!aspSelStart || !aspSelEnd) return false;
    const minR = Math.min(aspSelStart.r, aspSelEnd.r);
    const maxR = Math.max(aspSelStart.r, aspSelEnd.r);
    const minC = Math.min(aspSelStart.c, aspSelEnd.c);
    const maxC = Math.max(aspSelStart.c, aspSelEnd.c);
    return r >= minR && r <= maxR && c >= minC && c <= maxC;
  };

  useEffect(() => {
    const handleMouseUp = () => setIsAspDragging(false);
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setAspSelStart(null);
        setAspSelEnd(null);
      }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c' && aspSelStart && aspSelEnd && aspTableRef.current) {
        const minR = Math.min(aspSelStart.r, aspSelEnd.r);
        const maxR = Math.max(aspSelStart.r, aspSelEnd.r);
        const minC = Math.min(aspSelStart.c, aspSelEnd.c);
        const maxC = Math.max(aspSelStart.c, aspSelEnd.c);
        const lines: string[] = [];
        for (let r = minR; r <= maxR; r++) {
          const vals: string[] = [];
          for (let col = minC; col <= maxC; col++) {
            const cell = aspTableRef.current.querySelector(`[data-asp-r="${r}"][data-asp-c="${col}"]`) as HTMLElement | null;
            vals.push((cell?.innerText || '').replace(/\r?\n/g, ' ').trim());
          }
          lines.push(vals.join('\t'));
        }
        const tsv = lines.join('\n');
        if (tsv) {
          e.preventDefault();
          navigator.clipboard?.writeText(tsv).catch(() => {});
          showToast('success', `Đã copy ${(maxR - minR + 1) * (maxC - minC + 1)} ô (kiểu Excel).`);
        }
      }
    };
    window.addEventListener('mouseup', handleMouseUp);
    window.addEventListener('keydown', handleKeyDown);
    return () => {
      window.removeEventListener('mouseup', handleMouseUp);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [aspSelStart, aspSelEnd]);
  const [expandedFpos, setExpandedFpos] = useState<Record<string, boolean>>({});
  const [showPreview, setShowPreview] = useState(false);
  const [previewDN, setPreviewDN] = useState<DeliveryNoteRecord | null>(null);
  const [editingDN, setEditingDN] = useState<DeliveryNoteRecord | null>(null);

  const showToast = (type: 'success' | 'error', text: string) => {
    setToast({ type, text });
    setTimeout(() => setToast(null), 4000);
  };

  const fetchAllData = async () => {
    setLoading(true);
    try {
      const [ssRes, lpRes, plRes, dnRes, dnItemsRes] = await Promise.all([
        supabase.from('shipping_summary').select('*'),
        supabase.from('load_plan_state').select('rows').eq('id', 'main').maybeSingle(),
        supabase.from('packing_lists').select('*'),
        supabase.from('delivery_notes').select('*').order('created_at', { ascending: false }),
        supabase.from('delivery_note_items').select('*'),
      ]);

      setSsRows((ssRes.data || []).filter((r: any) => String(r?.old_swed ?? '').trim().toLowerCase() !== 'cancelled'));
      setLoadPlanRows(Array.isArray(lpRes.data?.rows) ? lpRes.data.rows : []);
      setPackingLists(plRes.data || []);

      const itemsByDn = new Map<string, any[]>();
      for (const it of dnItemsRes.data || []) {
        const list = itemsByDn.get(it.dn_id) || [];
        list.push(it);
        itemsByDn.set(it.dn_id, list);
      }

      const mergedDNs: DeliveryNoteRecord[] = (dnRes.data || []).map((dn: any) => ({
        ...dn,
        items: itemsByDn.get(dn.id) || [],
      }));
      setSavedDNs(mergedDNs);
    } catch (err: any) {
      showToast('error', `Lỗi tải dữ liệu: ${err.message || err}`);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchAllData();
  }, []);

  // Danh sách Invoice duy nhất từ Shipping Summary (SS)
  const availableInvoices = useMemo(() => {
    const set = new Set<string>();
    for (const r of ssRows) {
      const inv = getSSInvoice(r);
      if (inv) set.add(inv);
    }
    return Array.from(set).sort();
  }, [ssRows]);

  // Đổi Consignee/Address tự động khi đổi khách hàng
  const applyCustomerDefaults = (cust: CustomerType, sampleSS?: any) => {
    setCustomer(cust);
    if (cust === 'ASP') {
      setConsignee(ASP_CONSIGNEE);
      setAddress(ASP_ADDRESS);
    } else {
      setConsignee(sampleSS ? getSSFinalDest(sampleSS) : '');
      setAddress('');
    }
  };

  // Dò thông tin theo số Invoice (giống EIR)
  const handleLookupInvoice = (invInput?: string) => {
    const inv = (invInput ?? invoiceNo).trim();
    if (!inv) {
      showToast('error', 'Vui lòng nhập số Invoice để dò.');
      return;
    }

    const invLower = inv.toLowerCase();
    const getLpInv = (r: any) =>
      pickField(r, ['invoice_no', 'invoice_no', 'Invoice No', 'invoice']);

    // Ưu tiên khớp chính xác full số invoice
    let matchedInvs = availableInvoices.filter((x) => x.toLowerCase() === invLower);

    // Nếu không khớp exact, cho phép khớp theo 4 số cuối / phần đuôi (hoặc chứa chuỗi)
    if (matchedInvs.length === 0) {
      const endsWithMatches = availableInvoices.filter((x) =>
        x.toLowerCase().endsWith(invLower)
      );
      matchedInvs =
        endsWithMatches.length > 0
          ? endsWithMatches
          : availableInvoices.filter((x) => x.toLowerCase().includes(invLower));
    }

    if (matchedInvs.length === 0) {
      setMatchedInvoiceChoices([]);
      showToast('error', `Không tìm thấy số Invoice "${inv}" trong Shipping Summary (SS).`);
      return;
    }

    if (matchedInvs.length > 1) {
      setMatchedInvoiceChoices(matchedInvs);
      showToast(
        'error',
        `Tìm thấy ${matchedInvs.length} Invoice khớp "${inv}". Vui lòng chọn một Invoice bên dưới.`
      );
      return;
    }

    const exactInv = matchedInvs[0];
    setMatchedInvoiceChoices([]);
    setInvoiceNo(exactInv);

    // Dò trực tiếp các dòng trong Shipping Summary (SS) theo số Invoice
    const matchedSS = ssRows.filter(
      (r) => getSSInvoice(r).toLowerCase() === exactInv.toLowerCase()
    );

    // Nếu Load Plan cũng có invoice này (buyer ON) thì kéo thêm Cont / Seal
    const matchedLP = loadPlanRows.filter(
      (r) => getLpInv(r).toLowerCase() === exactInv.toLowerCase()
    );
    const conts = Array.from(
      new Set(matchedLP.map((r) => pickField(r, ['container_no', 'cont_no', 'truck_no'])).filter(Boolean))
    );
    const seals = Array.from(
      new Set(matchedLP.map((r) => pickField(r, ['seal_no', 'seal'])).filter(Boolean))
    );
    setContTruckNo(conts.join(' / '));
    setSeal1(seals[0] || '');
    setSeal2(seals[1] || '');
    const fwdRaw = matchedLP
      .map((r: any) => String(r.forwarder_name ?? r.forwarder_name_lsp ?? r.lsp ?? r['Forwarder name (LSP)'] ?? '').trim())
      .find(Boolean) || '';
    const fwdLower = fwdRaw.toLowerCase();
    if (fwdLower.includes('fedex')) setDeliveredBy('Fedex');
    else if (fwdLower.includes('ups')) setDeliveredBy('UPS');
    else if (fwdLower.includes('dhl')) setDeliveredBy('DHL');
    else setDeliveredBy('AN NGUYÊN PHÁT');

    const firstSS = matchedSS[0] || matchedLP[0];
    const buyerRaw = getSSBuyer(firstSS).toUpperCase();
    const detectedCustomer: CustomerType = buyerRaw.includes('ASP') || buyerRaw.includes('AUGUST') ? 'ASP' : 'ON';
    applyCustomerDefaults(detectedCustomer, firstSS);

    setCountry(
      Array.from(new Set(matchedSS.map(getSSCountry).filter(Boolean))).join(', ') ||
        getSSCountry(matchedLP[0])
    );
    setStyle(
      Array.from(new Set(matchedSS.map(getSSStyle).filter(Boolean))).join(', ') ||
        getSSStyle(matchedLP[0])
    );
    setBuyerItem(
      Array.from(new Set(matchedSS.map(getSSBuyerItem).filter(Boolean))).join(', ') ||
        getSSBuyerItem(matchedLP[0])
    );

    // Map số carton từ packing_lists (và dự phòng matchedLP) theo FPO
    const ctnsByFpo = new Map<string, number>();
    for (const pl of packingLists) {
      const f = String(
        pl.factory_po_number ?? pl.factory_po ?? pl.fpo ?? pl['Factory PO Number'] ?? ''
      )
        .trim()
        .toLowerCase();
      if (!f) continue;
      const c =
        Number(
          pl.ctns ??
            pl.ctns ??
            pl.cartons ??
            pl.ctns ??
            pl.number_of_carton ??
            pl.ctn ??
            0
        ) || 0;
      ctnsByFpo.set(f, (ctnsByFpo.get(f) || 0) + c);
    }
    const lpCtnsByFpo = new Map<string, number>();
    for (const lp of matchedLP) {
      const f = getSSFpo(lp).trim().toLowerCase();
      if (!f) continue;
      const c =
        Number(
          (lp as any).ctns ??
            (lp as any).ctns ??
            (lp as any).cartons ??
            (lp as any).ctns ??
            (lp as any).ctn ??
            0
        ) || 0;
      if (c > 0) lpCtnsByFpo.set(f, (lpCtnsByFpo.get(f) || 0) + c);
    }

    const builtItems: DNLineItem[] = (matchedSS.length > 0 ? matchedSS : matchedLP).map((r) => {
      const fpo = getSSFpo(r);
      const fpoKey = fpo.trim().toLowerCase();
      const sizes = extractSizesFromSS(r);
      const ssQty = getSSQty(r) || sumSizes(sizes);
      const total = sumSizes(sizes) || ssQty;
      const rawCtns = ctnsByFpo.get(fpoKey) || lpCtnsByFpo.get(fpoKey) || 0;
      const ctns = ssQty > 0 && total < ssQty ? 0 : rawCtns;
      return {
        fpo,
        po_number: getSSPo(r),
        color: getSSColor(r),
        buyer_item_number: getSSBuyerItem(r),
        sizes,
        quantity_prs: total,
        ctns,
        ss_qty: ssQty,
      };
    });

    setItems(builtItems);
    showToast('success', `Đã dò Invoice ${exactInv}: ${builtItems.length} dòng FPO (${detectedCustomer}).`);
  };

  // Import file thực xuất ASP (ASP_ship Dec 23.xlsx — sheet PACKING)
  const handleImportASPExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    e.target.value = '';

    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const sheetName =
        wb.SheetNames.find((n) => n.toLowerCase().includes('packing')) || wb.SheetNames[0];
      const ws = wb.Sheets[sheetName];
      const aoa: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

      if (aoa.length < 4) {
        showToast('error', 'File ASP không đủ dòng dữ liệu (cần header 3 dòng + dữ liệu).');
        return;
      }

      // Tìm dòng header có chứa "WSV'S PO"
      let headerIdx = -1;
      for (let r = 0; r < Math.min(10, aoa.length); r++) {
        const joined = aoa[r].map((v) => String(v || '').toLowerCase()).join('|');
        if (joined.includes("wsv's po") || joined.includes('wsvs po') || joined.includes('factory po')) {
          headerIdx = r;
          break;
        }
      }
      if (headerIdx === -1) headerIdx = 0;

      const row0 = aoa[headerIdx] || [];
      const row1 = aoa[headerIdx + 1] || [];
      const row2 = aoa[headerIdx + 2] || [];

      const findCol = (keywords: string[]) =>
        row0.findIndex((cell) => {
          const s = String(cell || '').toLowerCase().trim();
          return keywords.some((kw) => s.includes(kw));
        });

      const fpoCol = findCol(["wsv's po", 'wsvs po', 'factory po', 'fpo']);
      const poCol = findCol(['customer po', 'po no']);
      const itemCol = findCol(['buyer item']);
      const colorCol = findCol(['color']);
      const countryCol = findCol(['country']);
      const modelCol = findCol(['model', 'style']);
      const totalCol = findCol(['total']);

      if (fpoCol === -1) {
        showToast('error', "Không tìm thấy cột WSV'S PO (FPO) trong sheet PACKING.");
        return;
      }

      // Map cột Excel -> UK size key (dò cả 3 dòng header US Men / US Women / UK)
      const colToUK = new Map<number, string>();
      const maxCols = Math.max(row0.length, row1.length, row2.length);
      for (let c = 0; c < maxCols; c++) {
        const candidates = [String(row2[c] || ''), String(row0[c] || ''), String(row1[c] || '')];
        for (const cand of candidates) {
          const uk = normalizeSizeKeyToUK(cand);
          if (uk) {
            colToUK.set(c, uk);
            break;
          }
        }
      }

      const ctnsByFpo = new Map<string, number>();
      for (const pl of packingLists) {
        const f = String(pl.factory_po_number || '').trim().toLowerCase();
        if (!f) continue;
        ctnsByFpo.set(f, (ctnsByFpo.get(f) || 0) + (Number(pl.ctns ?? 0) || 0));
      }

      const imported: DNLineItem[] = [];
      const styles = new Set<string>();
      const buyerItems = new Set<string>();
      const countries = new Set<string>();

      for (let r = headerIdx + 3; r < aoa.length; r++) {
        const row = aoa[r];
        if (!row) continue;
        const fpo = String(row[fpoCol] || '').trim();
        if (!fpo) continue;

        const sizes: Record<string, number> = {};
        for (const [c, uk] of colToUK.entries()) {
          const qty = Number(row[c]) || 0;
          if (qty > 0) sizes[uk] = qty;
        }
        const computedTotal = sumSizes(sizes);
        const rawTotal = totalCol >= 0 ? Number(row[totalCol]) || 0 : 0;
        const total = computedTotal > 0 ? computedTotal : rawTotal;

        // Bỏ qua các dòng FPO chưa xuất (TOTAL = 0)
        if (total <= 0) continue;

        const po = poCol >= 0 ? String(row[poCol] || '').trim() : '';
        const bi = itemCol >= 0 ? String(row[itemCol] || '').trim() : '';
        const col = colorCol >= 0 ? String(row[colorCol] || '').trim() : '';
        const ctry = countryCol >= 0 ? String(row[countryCol] || '').trim() : '';
        const mdl = modelCol >= 0 ? String(row[modelCol] || '').trim() : '';

        if (mdl) styles.add(mdl);
        if (bi) buyerItems.add(bi);
        if (ctry) countries.add(ctry);

        const ssMatch = ssRows.find((s) => getSSFpo(s).toLowerCase() === fpo.toLowerCase());
        imported.push({
          fpo,
          po_number: po || (ssMatch ? getSSPo(ssMatch) : ''),
          color: col || (ssMatch ? getSSColor(ssMatch) : ''),
          buyer_item_number: bi || (ssMatch ? getSSBuyerItem(ssMatch) : ''),
          sizes,
          quantity_prs: total,
          ctns: ssMatch && getSSQty(ssMatch) > 0 && total < getSSQty(ssMatch) ? 0 : (ctnsByFpo.get(fpo.toLowerCase()) || 0),
          ss_qty: ssMatch ? getSSQty(ssMatch) : undefined,
        });
      }

      if (imported.length === 0) {
        showToast('error', 'Không có dòng FPO nào có TOTAL > 0 trong file ASP.');
        return;
      }

      applyCustomerDefaults('ASP');
      if (countries.size > 0 && !country) setCountry(Array.from(countries).join(', '));
      if (styles.size > 0 && !style) setStyle(Array.from(styles).join(', '));
      if (buyerItems.size > 0) setBuyerItem(Array.from(buyerItems).join(', '));

      setItems(imported);
      showToast('success', `Đã import ${imported.length} FPO thực xuất từ ${file.name}.`);
    } catch (err: any) {
      showToast('error', `Lỗi đọc file Excel ASP: ${err.message || err}`);
    }
  };

  // Cập nhật trực tiếp số lượng size / CTNS trên lưới
  const updateSizeValue = (idx: number, ukKey: string, val: string) => {
    const num = Math.max(0, Number(val) || 0);
    setItems((prev) =>
      prev.map((it, i) => {
        if (i !== idx) return it;
        const nextSizes = { ...it.sizes };
        if (num === 0) delete nextSizes[ukKey];
        else nextSizes[ukKey] = num;
        const nextTotal = sumSizes(nextSizes); return { ...it, sizes: nextSizes, quantity_prs: nextTotal, ctns: it.ss_qty && it.ss_qty > 0 && nextTotal < it.ss_qty ? 0 : it.ctns };
      })
    );
  };

  const updateItemField = (idx: number, field: keyof DNLineItem, val: any) => {
    setItems((prev) => prev.map((it, i) => (i === idx ? { ...it, [field]: val } : it)));
  };

  const addEmptyRow = () => {
    setItems((prev) => [
      ...prev,
      { fpo: '', po_number: '', color: '', sizes: {}, quantity_prs: 0, ctns: 0 },
    ]);
  };

  const removeRow = (idx: number) => {
    setItems((prev) => prev.filter((_, i) => i !== idx));
  };

  const grandTotalQty = useMemo(() => items.reduce((a, b) => a + (Number(b.quantity_prs) || 0), 0), [items]);
  const grandTotalCtns = useMemo(() => items.reduce((a, b) => a + (Number(b.ctns) || 0), 0), [items]);

  // Sinh mã DN tự động DN-YYYYMM-XXX
  const generateDNNumber = () => {
    const d = deliveryDate ? new Date(deliveryDate) : new Date();
    const ym = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}`;
    const prefix = `DN-${ym}-`;
    const sameMonth = savedDNs.filter((x) => x.dn_number?.startsWith(prefix) && x.status !== 'Draft');
    const maxSeq = sameMonth.reduce((m, x) => {
      const n = Number(x.dn_number.slice(prefix.length)) || 0;
      return Math.max(m, n);
    }, 0);
    return `${prefix}${String(maxSeq + 1).padStart(3, '0')}`;
  };

  // Lưu Delivery Note lên Supabase (hỗ trợ tạo mới, lưu nháp Draft và cập nhật khi Edit)
  const handleSaveDN = async (overrideStatus?: 'Draft' | 'Issued'): Promise<string | null> => {
    // Kiểm tra PO đã xuất hàng hết 100% (chỉ chặn khi lưu/xuất chính thức)
    const targetStatusCheck = overrideStatus || 'Issued';
    if (targetStatusCheck === 'Issued' && !editingDN) {
      const doneFpos = new Set(
        aspTrackingRows
          .filter((row) => row.ss_qty > 0 && row.shipped_qty >= row.ss_qty)
          .map((row) => row.fpo.trim().toUpperCase())
      );
      const conflictItem = (items || []).find((it: any) =>
        doneFpos.has(String(it.fpo || '').trim().toUpperCase())
      );
      if (conflictItem) {
        const msg = isVi ? 'Giao hàng đã hoàn tất. Vui lòng kiểm tra lại.' : 'Shipment is already completed. Please check again.';
        showToast('error', msg);
        if (typeof window !== 'undefined') window.alert(msg);
        return null;
      }
    }
    if (saving) return null;
    const finalStatus = overrideStatus || 'Issued';
    if (!invoiceNo.trim()) {
      showToast('error', 'Vui lòng nhập Số Invoice trước khi lưu.');
      return null;
    }
    if (items.length === 0) {
      showToast('error', 'Chưa có dòng FPO nào để lưu.');
      return null;
    }

    setSaving(true);
    try {
      const payloadHeader = {
        invoice_no: invoiceNo.trim(),
        customer,
        consignee: consignee.trim() || null,
        address: address.trim() || null,
        country: country.trim() || null,
        style: style.trim() || null,
        buyer_item_number: buyerItem.trim() || null,
        delivery_date: deliveryDate,
        delivered_by: deliveredBy.trim() || null,
        cont_truck_no: contTruckNo.trim() || null,
        seal_1: seal1.trim() || null,
        seal_2: seal2.trim() || null,
        quantity_prs: grandTotalQty,
        ctns: grandTotalCtns,
        note: note.trim() || null,
        status: finalStatus,
      };

      let targetDnId = '';
      let targetDnNumber = '';

      if (editingDN) {
        // Cập nhật đè lại đúng phiếu đang chỉnh sửa
        const isDraftNumber = editingDN.dn_number?.startsWith('DRAFT-');
        targetDnNumber = (payloadHeader.status === 'Issued' && isDraftNumber)
          ? generateDNNumber()
          : editingDN.dn_number;

        const { error: upErr } = await supabase
          .from('delivery_notes')
          .update({ ...payloadHeader, dn_number: targetDnNumber })
          .eq('id', editingDN.id);
        if (upErr) throw upErr;

        const { error: delErr } = await supabase
          .from('delivery_note_items')
          .delete()
          .eq('dn_id', editingDN.id);
        if (delErr) throw delErr;

        targetDnId = editingDN.id;
      } else {
        const cleanInv = String(payloadHeader.invoice_no ?? '').trim();
        const existingDraft = payloadHeader.status === 'Draft' && cleanInv
          ? savedDNs.find((x) => x.status === 'Draft' && String(x.invoice_no || '').trim().toUpperCase() === cleanInv.toUpperCase())
          : undefined;

        if (existingDraft) {
          targetDnId = existingDraft.id;
          targetDnNumber = existingDraft.dn_number;
          const { error: upErr } = await supabase
            .from('delivery_notes')
            .update({ ...payloadHeader, dn_number: targetDnNumber })
            .eq('id', existingDraft.id);
          if (upErr) throw upErr;

          const { error: delErr } = await supabase
            .from('delivery_note_items')
            .delete()
            .eq('dn_id', existingDraft.id);
          if (delErr) throw delErr;
        } else {
          targetDnNumber = payloadHeader.status === 'Draft'
            ? `DRAFT-${cleanInv || Date.now().toString().slice(-6)}`
            : generateDNNumber();
          const { data: dnRow, error: dnErr } = await supabase
            .from('delivery_notes')
            .insert({ dn_number: targetDnNumber, ...payloadHeader })
            .select()
            .single();
          if (dnErr) throw dnErr;
          targetDnId = dnRow.id;
        }
      }

      // Tu dong dong bo so seal (seal_1, seal_2) sang bang seals ngay khi luu phieu DN
      const rawDnSeals = [payloadHeader.seal_1, payloadHeader.seal_2].filter(Boolean).join(', ');
      if (rawDnSeals) {
        const sealRes = await verifyAndConsumeSeals({
          rawSealInput: rawDnSeals,
          truckNumber: payloadHeader.cont_truck_no,
          releasedDate: payloadHeader.delivery_date,
          invoiceNo: payloadHeader.invoice_no || targetDnNumber,
          sourceModule: 'load_plan',
          consume: true,
        });
        if (!sealRes.ok) {
          console.warn('Seal sync warning (DN):', sealRes.message);
        }
      }

      const payloadItems = items
        .filter((it) => it.fpo.trim() !== '')
        .map((it) => ({
          dn_id: targetDnId,
          fpo: it.fpo.trim(),
          po_number: it.po_number.trim() || null,
          color: it.color.trim() || null,
          sizes_json: it.sizes,
          quantity_prs: Number(it.quantity_prs) || 0,
          ctns: Number(it.ctns) || 0,
        }));

      if (payloadItems.length > 0) {
        const { error: itErr } = await supabase.from('delivery_note_items').insert(payloadItems);
        if (itErr) throw itErr;
      }

      showToast(
        'success',
        editingDN
          ? `Đã cập nhật phiếu ${targetDnNumber}!`
          : finalStatus === 'Draft'
          ? `Đã lưu nháp phiếu ${targetDnNumber}!`
          : `Đã lưu phiếu ${targetDnNumber} thành công!`
      );
      if (editingDN) setEditingDN(null);
      await fetchAllData();
      return targetDnNumber;
    } catch (err: any) {
      showToast('error', `Lỗi lưu Delivery Note: ${err.message || err}`);
      return null;
    } finally {
      setSaving(false);
    }
  };

  // Nạp dữ liệu một DN cũ lên khung thao tác để chỉnh sửa
  const loadDNToForm = (dn: DeliveryNoteRecord) => {
    setEditingDN(dn);
    setInvoiceNo(dn.invoice_no || '');
    setCustomer((dn.customer as CustomerType) || 'ON');
    setConsignee(dn.consignee || '');
    setAddress(dn.address || '');
    setCountry(dn.country || '');
    setStyle(dn.style || '');
    setBuyerItem(dn.buyer_item_number || '');
    setDeliveryDate(dn.delivery_date || '');
    setDeliveredBy(dn.delivered_by || '');
    setContTruckNo(dn.cont_truck_no || '');
    setSeal1(dn.seal_1 || '');
    setSeal2(dn.seal_2 || '');
    setNote(dn.note || '');
    setMatchedInvoiceChoices([]);
    setItems(
      (dn.items || []).map((x) => ({
        fpo: x.fpo,
        po_number: x.po_number || '',
        color: x.color || '',
        sizes: x.sizes_json || {},
        quantity_prs: Number(x.quantity_prs) || 0,
        ctns: Number(x.ctns) || 0,
      }))
    );
    window.scrollTo({ top: 0, behavior: 'smooth' });
    showToast('success', `Đang mở phiếu ${dn.dn_number} để chỉnh sửa.`);
  };

  // Bấm nút Edit trên hàng DN cũ (có kiểm tra hỏi lưu nháp nếu đang có DN trên khung thao tác)
  const handleEditDN = async (dn: DeliveryNoteRecord) => {
    const hasUnsavedWork = items.length > 0 || invoiceNo.trim() !== '';
    if (hasUnsavedWork && editingDN?.id !== dn.id) {
      const ok = window.confirm(
        `Khung thao tác đang có phiếu "${invoiceNo || 'chưa đặt tên'}".\n\nBạn có muốn LƯU NHÁP phiếu đang làm rồi mới mở ${dn.dn_number} để chỉnh sửa không?\n(Bấm Cancel / Huỷ để giữ nguyên phiếu đang làm.)`
      );
      if (!ok) return;
      const savedDraftNo = await handleSaveDN('Draft');
      if (!savedDraftNo) return;
    }
    loadDNToForm(dn);
  };

  const handleCancelEdit = () => {
    setEditingDN(null);
    setInvoiceNo('');
    setCountry('');
    setStyle('');
    setBuyerItem('');
    setDeliveredBy('');
    setContTruckNo('');
    setSeal1('');
    setSeal2('');
    setNote('');
    setItems([]);
  };
  // Xuất file Excel đúng layout Delivery note (template).xlsx — chuẩn in A4 ngang
  const handleExportExcel = async (dnOverride?: {
    dnNumber?: string;
    invoiceNo: string;
    consignee: string;
    address: string;
    country: string;
    style: string;
    buyerItem: string;
    deliveryDate: string;
    deliveredBy?: string;
    contTruckNo: string;
    seal1: string;
    seal2: string;
    note?: string;
    items: DNLineItem[];
  }) => {
    const src = dnOverride || {
      invoiceNo,
      consignee,
      address,
      country,
      style,
      buyerItem,
      deliveryDate,
      deliveredBy,
      contTruckNo,
      seal1,
      seal2,
      note,
      items,
    };

    if (src.items.length === 0) {
      showToast('error', isVi ? 'Không có dữ liệu FPO để xuất Excel.' : 'No FPO data to export to Excel.');
      return;
    }

    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Template', {
      views: [{ showGridLines: true }],
      pageSetup: {
        paperSize: 9, // A4
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 1,
        horizontalCentered: true,
        verticalCentered: false,
        margins: {
          left: 0.25,
          right: 0.25,
          top: 0.3,
          bottom: 0.3,
          header: 0.15,
          footer: 0.15,
        },
      },
    });

    const thinBorder: Partial<ExcelJS.Borders> = {
      top: { style: 'thin', color: { argb: 'FF334155' } },
      left: { style: 'thin', color: { argb: 'FF334155' } },
      bottom: { style: 'thin', color: { argb: 'FF334155' } },
      right: { style: 'thin', color: { argb: 'FF334155' } },
    };

    // Header công ty
    ws.mergeCells('A1:AA1');
    ws.getCell('A1').value = 'WHISTLING SCIF (VIET NAM) CO., LTD';
    ws.getCell('A1').font = { name: 'Arial', size: 13, bold: true };
    ws.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getRow(1).height = 22;

    ws.mergeCells('A2:AA2');
    ws.getCell('A2').value =
      'Lot B-5B5-CN, My Phuoc 3 Industrial Park, Thoi Hoa Ward, Ho Chi Minh City, Vietnam';
    ws.getCell('A2').font = { name: 'Arial', size: 9.5 };
    ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getRow(2).height = 17;

    ws.getRow(3).height = 8;

    ws.mergeCells('A4:AA4');
    ws.getCell('A4').value = 'DELIVERY NOTE';
    ws.getCell('A4').font = { name: 'Arial', size: 16, bold: true };
    ws.getCell('A4').alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getRow(4).height = 28;

    ws.getRow(5).height = 10;

    // Thông tin trái
    const leftInfo: Array<[number, string, string]> = [
      [6, 'Consignee:', src.consignee],
      [7, 'Address:', src.address],
      [8, 'Country:', src.country],
      [9, 'Style:', src.style],
      [10, 'Buyer Item:', src.buyerItem],
    ];
    leftInfo.forEach(([r, label, val]) => {
      ws.getRow(r).height = 18;
      ws.getCell(`A${r}`).value = label;
      ws.getCell(`A${r}`).font = { name: 'Arial', size: 9.5, bold: true };
      ws.getCell(`A${r}`).alignment = { horizontal: 'left', vertical: 'middle' };
      ws.mergeCells(`B${r}:O${r}`);
      ws.getCell(`B${r}`).value = val;
      ws.getCell(`B${r}`).font = { name: 'Arial', size: 9.5, bold: r === 6 };
      ws.getCell(`B${r}`).alignment = { horizontal: 'left', vertical: 'middle' };
    });

    // Thông tin phải (merge rộng để không bao giờ bị cắt chữ)
    ws.mergeCells('R6:T6');
    ws.getCell('R6').value = 'Invoice no.:';
    ws.getCell('R6').font = { name: 'Arial', size: 9.5, bold: true };
    ws.getCell('R6').alignment = { horizontal: 'right', vertical: 'middle' };
    ws.mergeCells('U6:AA6');
    ws.getCell('U6').value = src.invoiceNo;
    ws.getCell('U6').font = { name: 'Arial', size: 10, bold: true };
    ws.getCell('U6').alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    ws.mergeCells('R7:T7');
    ws.getCell('R7').value = isVi ? 'Ngày giao hàng:' : 'Delivery date:';
    ws.getCell('R7').font = { name: 'Arial', size: 9.5, bold: true };
    ws.getCell('R7').alignment = { horizontal: 'right', vertical: 'middle' };
    ws.mergeCells('U7:AA7');
    ws.getCell('U7').value = formatDateDisplay(src.deliveryDate);
    ws.getCell('U7').font = { name: 'Arial', size: 9.5 };
    ws.getCell('U7').alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    ws.mergeCells('R8:T8');
    ws.getCell('R8').value = isVi ? 'Số DN:' : 'DN No.:';
    ws.getCell('R8').font = { name: 'Arial', size: 9.5, bold: true };
    ws.getCell('R8').alignment = { horizontal: 'right', vertical: 'middle' };
    ws.mergeCells('U8:AA8');
    ws.getCell('U8').value = (src.dnNumber && !String(src.dnNumber).startsWith('DRAFT-')) ? src.dnNumber : '';
    ws.getCell('U8').font = { name: 'Arial', size: 9.5, bold: true };
    ws.getCell('U8').alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    ws.getRow(11).height = 10;

    // Header bảng (dòng 12-14)
    ws.mergeCells('A12:A14');
    ws.getCell('A12').value = 'Factory PO\nNumber';
    ws.mergeCells('B12:B14');
    ws.getCell('B12').value = 'Customer PO\nNo.';
    ws.mergeCells('C12:C14');
    ws.getCell('C12').value = 'Color';
    ws.getCell('D12').value = 'UK';
    ws.mergeCells('D13:D14');
    ws.getCell('D13').value = 'US';
    ws.mergeCells('Z12:Z14');
    ws.getCell('Z12').value = 'Total\nquantity';
    ws.mergeCells('AA12:AA14');
    ws.getCell('AA12').value = 'Number of\ncarton';

    SIZE_COLUMNS.forEach((sc) => {
      ws.getCell(`${sc.col}12`).value = Number(sc.uk);
      ws.getCell(`${sc.col}13`).value = sc.usM;
      ws.getCell(`${sc.col}14`).value = sc.usW;
    });

    ws.getRow(12).height = 18;
    ws.getRow(13).height = 18;
    ws.getRow(14).height = 18;

    for (let r = 12; r <= 14; r++) {
      for (let c = 1; c <= 27; c++) {
        const cell = ws.getCell(r, c);
        cell.font = { name: 'Arial', size: c >= 5 && c <= 25 ? 8.5 : 9, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: c <= 3 || c >= 26 };
        cell.border = thinBorder;
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
      }
    }

    // Dữ liệu chi tiết từ dòng 15 (tối thiểu 3 dòng giống template)
    const startRow = 15;
    const rowCount = Math.max(src.items.length, 3);
    for (let i = 0; i < rowCount; i++) {
      const r = startRow + i;
      ws.getRow(r).height = 19;
      const it = src.items[i];
      if (it) {
        ws.getCell(`A${r}`).value = it.fpo;
        ws.getCell(`B${r}`).value = it.po_number;
        ws.getCell(`C${r}`).value = it.color;
        SIZE_COLUMNS.forEach((sc) => {
          const q = Number(it.sizes[sc.uk]) || 0;
          if (q > 0) ws.getCell(`${sc.col}${r}`).value = q;
        });
        ws.getCell(`AA${r}`).value = Number(it.ctns) || 0;
      }
      ws.getCell(`Z${r}`).value = { formula: `SUM(E${r}:Y${r})` };

      for (let c = 1; c <= 27; c++) {
        const cell = ws.getCell(r, c);
        cell.font = { name: 'Arial', size: 9, bold: c === 26 };
        cell.border = thinBorder;
        cell.alignment = { horizontal: c <= 3 ? 'left' : 'center', vertical: 'middle' };
        if (c >= 5 && c <= 27) cell.numFmt = '#,##0;-#,##0;"-"';
      }
    }

    // Dòng TOTAL
    const totalRow = startRow + rowCount;
    ws.getRow(totalRow).height = 21;
    ws.getCell(`A${totalRow}`).value = 'TOTAL';
    for (let c = 5; c <= 27; c++) {
      const letter = ws.getColumn(c).letter;
      ws.getCell(`${letter}${totalRow}`).value = {
        formula: `SUM(${letter}${startRow}:${letter}${totalRow - 1})`,
      };
      ws.getCell(`${letter}${totalRow}`).numFmt = '#,##0';
    }
    for (let c = 1; c <= 27; c++) {
      const cell = ws.getCell(totalRow, c);
      cell.font = { name: 'Arial', size: 9, bold: true };
      cell.border = thinBorder;
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
    }

    // Footer DELIVERED BY & Tổng hợp bên phải (merge rộng không cắt chữ)
    const fRow = totalRow + 2;
    ws.getRow(fRow).height = 18;
    ws.getCell(`A${fRow}`).value = src.deliveredBy ? `DELIVERED BY: ${src.deliveredBy}` : 'DELIVERED BY';
    ws.getCell(`A${fRow}`).font = { name: 'Arial', size: 9.5, bold: true };

    ws.getRow(fRow + 1).height = 19;
    ws.getCell(`A${fRow + 1}`).value = 'Cont/Truck No.';
    ws.getCell(`A${fRow + 1}`).font = { name: 'Arial', size: 9.5 };
    ws.mergeCells(`B${fRow + 1}:E${fRow + 1}`);
    ws.getCell(`B${fRow + 1}`).value = src.contTruckNo;
    ws.getCell(`B${fRow + 1}`).font = { name: 'Arial', size: 9.5, bold: true };

    ws.mergeCells(`P${fRow + 1}:T${fRow + 1}`);
    ws.getCell(`P${fRow + 1}`).value = "TOTAL DELIVERY Q'TY:";
    ws.getCell(`P${fRow + 1}`).font = { name: 'Arial', size: 9.5, bold: true };
    ws.getCell(`P${fRow + 1}`).alignment = { horizontal: 'right', vertical: 'middle' };
    ws.mergeCells(`U${fRow + 1}:W${fRow + 1}`);
    ws.getCell(`U${fRow + 1}`).value = { formula: `Z${totalRow}` };
    ws.getCell(`U${fRow + 1}`).font = { name: 'Arial', size: 10, bold: true };
    ws.getCell(`U${fRow + 1}`).alignment = { horizontal: 'right', vertical: 'middle' };
    ws.getCell(`U${fRow + 1}`).numFmt = '#,##0';
    ws.mergeCells(`X${fRow + 1}:AA${fRow + 1}`);
    ws.getCell(`X${fRow + 1}`).value = 'PRS';
    ws.getCell(`X${fRow + 1}`).font = { name: 'Arial', size: 9.5, bold: true };
    ws.getCell(`X${fRow + 1}`).alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    ws.getRow(fRow + 2).height = 19;
    ws.getCell(`A${fRow + 2}`).value = 'SEAL 1';
    ws.getCell(`A${fRow + 2}`).font = { name: 'Arial', size: 9.5 };
    ws.mergeCells(`B${fRow + 2}:E${fRow + 2}`);
    ws.getCell(`B${fRow + 2}`).value = src.seal1;
    ws.getCell(`B${fRow + 2}`).font = { name: 'Arial', size: 9.5, bold: true };

    ws.mergeCells(`P${fRow + 2}:T${fRow + 2}`);
    ws.getCell(`P${fRow + 2}`).value = 'NUMBER OF CARTONS:';
    ws.getCell(`P${fRow + 2}`).font = { name: 'Arial', size: 9.5, bold: true };
    ws.getCell(`P${fRow + 2}`).alignment = { horizontal: 'right', vertical: 'middle' };
    ws.mergeCells(`U${fRow + 2}:W${fRow + 2}`);
    ws.getCell(`U${fRow + 2}`).value = { formula: `AA${totalRow}` };
    ws.getCell(`U${fRow + 2}`).font = { name: 'Arial', size: 10, bold: true };
    ws.getCell(`U${fRow + 2}`).alignment = { horizontal: 'right', vertical: 'middle' };
    ws.getCell(`U${fRow + 2}`).numFmt = '#,##0';
    ws.mergeCells(`X${fRow + 2}:AA${fRow + 2}`);
    ws.getCell(`X${fRow + 2}`).value = 'CARTONS';
    ws.getCell(`X${fRow + 2}`).font = { name: 'Arial', size: 9.5, bold: true };
    ws.getCell(`X${fRow + 2}`).alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    ws.getRow(fRow + 3).height = 19;
    ws.getCell(`A${fRow + 3}`).value = 'SEAL 2';
    ws.getCell(`A${fRow + 3}`).font = { name: 'Arial', size: 9.5 };
    ws.mergeCells(`B${fRow + 3}:E${fRow + 3}`);
    ws.getCell(`B${fRow + 3}`).value = src.seal2;
    const cleanNote = (src.note ?? '').trim();
    const noteOffset = cleanNote ? 1 : 0;
    if (noteOffset) {
      const noteRow = fRow + 4;
      ws.mergeCells(`A${noteRow}:O${noteRow}`);
      const nCell = ws.getCell(`A${noteRow}`);
      nCell.value = `NOTE: ${cleanNote}`;
      nCell.font = { size: 9, italic: true };
      nCell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
      const lines = Math.max(1, Math.ceil(cleanNote.length / 75));
      ws.getRow(noteRow).height = Math.max(18, lines * 14);
    }
    ws.getCell(`B${fRow + 3}`).font = { name: 'Arial', size: 9.5, bold: true };

    // Hàng ký tên (chừa khoảng trống rộng để ký)
    const sigRow = fRow + 5;
    ws.getRow(sigRow).height = 20;
    const sigs: Array<[string, string]> = [
      [`D${sigRow}:G${sigRow}`, 'BUSINESS'],
      [`H${sigRow}:K${sigRow}`, 'DRIVER'],
      [`L${sigRow}:P${sigRow}`, 'FG WAREHOUSE'],
      [`Q${sigRow}:T${sigRow}`, 'SECURITY'],
      [`U${sigRow}:X${sigRow}`, 'MANAGER'],
    ];
    sigs.forEach(([range, label]) => {
      ws.mergeCells(range);
      const cell = ws.getCell(range.split(':')[0]);
      cell.value = label;
      cell.font = { name: 'Arial', size: 9.5, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    });

    // Độ rộng cột chuẩn A4 ngang (không bị gãy chữ M10.5 / W15.5)
    ws.getColumn(1).width = 16;
    ws.getColumn(2).width = 15;
    ws.getColumn(3).width = 16;
    ws.getColumn(4).width = 6;
    for (let c = 5; c <= 25; c++) ws.getColumn(c).width = 7.2;
    ws.getColumn(26).width = 12;
    ws.getColumn(27).width = 12;

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `DN_${src.invoiceNo || 'export'}_${src.deliveryDate || ''}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
  };
  const cleanupDraftsForInvoice = async (inv: string) => {
    if (!canDelete) return;
    const cleanInv = String(inv || '').trim().toUpperCase();
    if (!cleanInv) return;
    const draftsToDelete = savedDNs.filter(
      (x) =>
        (x.status === 'Draft' || String(x.dn_number || '').startsWith('DRAFT-')) &&
        String(x.invoice_no || '').trim().toUpperCase() === cleanInv
    );
    if (draftsToDelete.length === 0) return;
    const ids = draftsToDelete.map((d) => d.id).filter(Boolean);
    if (ids.length > 0) {
      try {
        await supabase.from('delivery_note_items').delete().in('dn_id', ids);
        await supabase.from('delivery_notes').delete().in('id', ids);
      } catch (e) {
        console.error('Cleanup draft DN error:', e);
      }
    }
  };

  const handleSaveAndExport = async () => {
    if (!canCreate && !canEdit) return;
    const dnNo = await handleSaveDN();
    if (dnNo) {
      await handleExportExcel();
    await cleanupDraftsForInvoice(invoiceNo);
    }
  };

  const handleDeleteDN = async (dn: DeliveryNoteRecord) => {
    if (!canDelete) { showToast('error', isVi ? 'Bạn không có quyền xóa Delivery Note.' : 'Permission denied.'); return; }
    const isOfficial = dn.status === 'Issued' && !dn.dn_number?.startsWith('DRAFT-');
    if (isOfficial) {
      const reason = prompt(
        isVi
          ? `Phiếu ${dn.dn_number} đã phát hành. Số DN này sẽ bị BỎ QUA và không được cấp lại.\nVui lòng nhập LÝ DO XÓA / HỦY:`
          : `Note ${dn.dn_number} is already issued. This DN number will be retired and never reused.\nPlease enter the DELETE / CANCEL REASON:`
      );
      if (!reason || !reason.trim()) {
        showToast('error', isVi ? 'Bạn phải nhập lý do khi xóa phiếu đã phát hành.' : 'Reason is required to delete an issued DN.');
        return;
      }
      const cancelNote = `[ĐÃ HỦY: ${reason.trim()}]${dn.note ? ' ' + dn.note : ''}`;
      const { error } = await supabase
        .from('delivery_notes')
        .update({ status: 'Deleted' as any, note: cancelNote })
        .eq('id', dn.id);
      if (error) {
        showToast('error', isVi ? `Lỗi hủy phiếu: ${error.message}` : `Failed to cancel: ${error.message}`);
      } else {
        showToast('success', isVi ? `Đã hủy phiếu ${dn.dn_number} (giữ vết số DN).` : `Cancelled ${dn.dn_number} (number retired).`);
        await fetchAllData();
      }
      return;
    }

    if (!confirm(isVi ? `Xoá phiếu nháp ${dn.dn_number} (Invoice ${dn.invoice_no})?` : `Delete draft ${dn.dn_number}?`)) return;
    const { error } = await supabase.from('delivery_notes').delete().eq('id', dn.id);
    if (error) {
      showToast('error', isVi ? `Lỗi xoá: ${error.message}` : `Delete error: ${error.message}`);
    } else {
      showToast('success', isVi ? `Đã xoá phiếu nháp ${dn.dn_number}.` : `Deleted draft ${dn.dn_number}.`);
      await fetchAllData();
    }
  };

  // ── Tổng hợp tiến độ ASP: Tổng SL đơn LUÔN lấy từ Shipping Summary (SS) ──
  const aspTrackingRows = useMemo(() => {
    const shippedByFpo = new Map<
      string,
      Array<{
        dn_number: string;
        delivery_date: string;
        invoice_no: string;
        qty: number;
        ctns: number;
      }>
    >();

    for (const dn of savedDNs) {
      const dnCust = String(dn.customer || '').trim().toUpperCase();
      if (trackingGroup === 'ASP') {
        if (dnCust !== 'ASP') continue;
      } else if (trackingGroup === 'OTHER') {
        if (dnCust === 'ASP' || dnCust === 'ON') continue;
      } else {
        const custObj = customCustomers.find((c) => c.code === trackingGroup);
        const kwList = custObj ? [custObj.code, ...(custObj.keywords || [])] : [trackingGroup];
        const matched = kwList.some((kw) => kw && dnCust.includes(kw.toUpperCase()));
        if (!matched) continue;
      }
      for (const it of dn.items || []) {
        const key = String(it.fpo || '').trim().toUpperCase();
        if (!key) continue;
        const arr = shippedByFpo.get(key) || [];
        arr.push({
          dn_number: dn.dn_number,
          delivery_date: dn.delivery_date,
          invoice_no: dn.invoice_no,
          qty: Number(it.quantity_prs) || 0,
          ctns: Number(it.ctns) || 0,
        });
        shippedByFpo.set(key, arr);
      }
    }

    // Gom danh sách FPO của ASP từ SS + mọi FPO đã từng xuất DN ASP
    const fpoMap = new Map<
      string,
      {
        fpo: string;
        po_number: string;
        po_category: string;
        buyer_item_number: string;
        color_desc: string;
        style_desc: string;
        gender: string;
        ship_date: string;
        ss_qty: number;
      }
    >();

    for (const r of ssRows) {
      const fpo = getSSFpo(r).trim().toUpperCase();
      if (!fpo) continue;
      const buyer = getSSBuyer(r).toUpperCase();
      const poUpper = getSSPo(r).toUpperCase();
      const invUpper = String((r as any).invoice_no || (r as any).invoice_no || '').toUpperCase();
      const rawBuyer = String((r as any).buyer_name ?? (r as any).buyer ?? (r as any).customer ?? '').toUpperCase();
      const isAsp =
        buyer.includes('ASP') ||
        buyer.includes('AUGUST') ||
        rawBuyer.includes('ASP') ||
        rawBuyer.includes('AUGUST') ||
        fpo.includes('ASP') ||
        poUpper.includes('ASP') ||
        invUpper.includes('ASP') ||
        shippedByFpo.has(fpo);
      const isOn =
        buyer === 'ON' ||
        buyer.includes('ON ') ||
        buyer.includes(' ON') ||
        rawBuyer === 'ON' ||
        rawBuyer.includes('ON ') ||
        rawBuyer.includes(' ON') ||
        rawBuyer.includes('ON RUNNING') ||
        rawBuyer.includes('ON AG');
      if (trackingGroup === 'ASP') {
        if (!isAsp) continue;
      } else if (trackingGroup === 'OTHER') {
        if (isAsp || isOn) continue;
      } else {
        const custObj = customCustomers.find((c) => c.code === trackingGroup);
        const kwList = custObj ? [custObj.code, ...(custObj.keywords || [])] : [trackingGroup];
        const hay = `${buyer} ${rawBuyer} ${fpo} ${poUpper} ${invUpper}`;
        const matched = kwList.some((kw) => kw && hay.includes(kw.toUpperCase()));
        if (!matched) continue;
      }

      const existing = fpoMap.get(fpo);
      const q = getSSQty(r);
      if (existing) {
        existing.ss_qty += q;
      } else {
        const raw = r as any;
        fpoMap.set(fpo, {
          fpo,
          po_number: getSSPo(r),
          po_category: String(raw.po_category ?? raw['PO Category'] ?? '').trim(),
          buyer_item_number: getSSBuyerItem(r),
          color_desc: String(raw.color_description ?? raw.color_desc ?? raw['Color Description'] ?? '').trim(),
          style_desc: String(raw.style_description ?? raw.style_desc ?? raw['Style Description'] ?? '').trim(),
          gender: String(raw.gender ?? raw['Gender'] ?? '').trim(),
          ship_date: String(raw.ship_window_end_date ?? raw['Ship Window End Date'] ?? '').trim(),
          ss_qty: q,
        });
      }
    }

    // Đảm bảo FPO có trong DN ASP nhưng chưa khớp SS vẫn hiện (ss_qty = 0)
    for (const fpo of shippedByFpo.keys()) {
      if (!fpoMap.has(fpo)) {
        fpoMap.set(fpo, { fpo, po_number: '—', po_category: '—', buyer_item_number: '—', color_desc: '—', style_desc: '—', gender: '—', ship_date: '', ss_qty: 0 });
      }
    }

    return Array.from(fpoMap.values())
      .map((row) => {
        const history = shippedByFpo.get(row.fpo) || [];
        const shipped_qty = history.reduce((a, b) => a + b.qty, 0);
        const remaining_qty = row.ss_qty - shipped_qty;
        const status: 'unshipped' | 'partial' | 'done' =
          shipped_qty === 0
            ? 'unshipped'
            : row.ss_qty > 0 && shipped_qty >= row.ss_qty
            ? 'done'
            : 'partial';
        return { ...row, history, shipped_qty, remaining_qty, status };
      })
      .sort((a, b) => {
        const rank: Record<string, number> = { done: 0, partial: 1, unshipped: 2 };
        const ra = rank[a.status] ?? 99;
        const rb = rank[b.status] ?? 99;
        if (ra !== rb) return ra - rb;

        const ta = a.ship_date ? new Date(a.ship_date).getTime() : Number.NaN;
        const tb = b.ship_date ? new Date(b.ship_date).getTime() : Number.NaN;
        const hasA = !Number.isNaN(ta);
        const hasB = !Number.isNaN(tb);
        if (hasA && hasB && ta !== tb) return ta - tb;
        if (hasA !== hasB) return hasA ? -1 : 1;

        return a.fpo.localeCompare(b.fpo);
      });
  }, [ssRows, savedDNs, trackingGroup, customCustomers]);

  const [aspDateFilter, setAspDateFilter] = useState<string>('ALL');

  const getLastDnIso = (r: any): string => {
    if (!r.history || r.history.length === 0) return '';
    const last = r.history
      .map((h: any) => String(h.delivery_date || '').slice(0, 10))
      .filter(Boolean)
      .sort()
      .slice(-1)[0];
    return last || '';
  };

  const aspQuickDates = useMemo(() => {
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const base = new Date();
    base.setHours(0, 0, 0, 0);
    const toIso = (d: Date) => {
      const y = d.getFullYear();
      const mm = String(d.getMonth() + 1).padStart(2, '0');
      const dd = String(d.getDate()).padStart(2, '0');
      return `${y}-${mm}-${dd}`;
    };
    const todayIso = toIso(base);
    const yestDate = new Date(base); yestDate.setDate(base.getDate() - 1);
    const tmrwDate = new Date(base); tmrwDate.setDate(base.getDate() + 1);
    const yestIso = toIso(yestDate);
    const tmrwIso = toIso(tmrwDate);

    // Gom tat ca cac ngay co phat sinh trong history cua DN
    const dateSet = new Set<string>();
    (aspTrackingRows || []).forEach((r: any) => {
      (r.history || []).forEach((h: any) => {
        const d = String(h.delivery_date || '').slice(0, 10);
        if (/^\d{4}-\d{2}-\d{2}$/.test(d)) dateSet.add(d);
      });
    });

    const allDates = Array.from(dateSet).sort();
    const pastDates = allDates.filter((d) => d < todayIso).slice(-5); // 5 ngay gan nhat truoc hom nay
    const futureDates = allDates.filter((d) => d > todayIso).slice(0, 2); // 2 ngay gan nhat sau hom nay
    const finalDates = [...pastDates, todayIso, ...futureDates];

    return finalDates.map((key) => {
      const [, mm, dd] = key.split('-');
      const short = `${dd}-${months[Number(mm) - 1]}`;
      let label = short;
      if (key === yestIso) label = `Yesterday ${short}`;
      else if (key === todayIso) label = `Today ${short}`;
      else if (key === tmrwIso) label = `Tomorrow ${short}`;
      return { key, label };
    });
  }, [aspTrackingRows]);

  const filteredAspRows = useMemo(() => {
    const rawQ = aspSearch.trim().toLowerCase();
    const tokens = rawQ
      ? rawQ
          .split(/[\n\r,;\t]+/)
          .map((s) => s.trim())
          .filter(Boolean)
      : [];

    return aspTrackingRows.filter((r) => {
      if (aspDateFilter !== 'ALL' && getLastDnIso(r) !== aspDateFilter) return false;
      if (aspStatusFilter !== 'all' && r.status !== aspStatusFilter) return false;
      if (tokens.length === 0) return true;

      const statusText =
        r.status === 'done'
          ? 'completed'
          : r.status === 'partial'
          ? 'partial'
          : 'not yet';
      const lastDnDate =
        r.history.length > 0
          ? formatDateDisplay(r.history.map((h) => h.delivery_date).sort().slice(-1)[0])
          : '';
      const dnNos = Array.from(new Set(r.history.map((h) => h.dn_number))).join(' ');
      const invNos = Array.from(new Set(r.history.map((h) => h.invoice_no))).join(' ');
      const shipDateDisplay = r.ship_date ? formatDateDisplay(r.ship_date) : '';

      const haystack = [
        r.fpo,
        r.po_number,
        r.po_category,
        r.buyer_item_number,
        r.color_desc,
        r.style_desc,
        r.gender,
        r.ss_qty,
        r.shipped_qty,
        r.remaining_qty,
        r.ship_date,
        shipDateDisplay,
        lastDnDate,
        dnNos,
        invNos,
        statusText,
      ]
        .join(' ')
        .toLowerCase();

      return tokens.some((tok) => {
        // Riêng 'men' chỉ khớp đúng từ trọn vẹn để không bị dính 'women'
        if (tok === 'men') {
          return /\bmen\b/i.test(haystack);
        }
        return haystack.includes(tok);
      });
    });
  }, [aspTrackingRows, aspSearch, aspStatusFilter, aspDateFilter]);

  const filteredAspTotals = useMemo(() => {
    return filteredAspRows.reduce(
      (acc: { order: number; shipped: number; balance: number }, r: any) => {
        const order = Number(r.ss_qty ?? 0) || 0;
        const shipped =
          aspDateFilter === 'ALL'
            ? Number(r.shipped_qty ?? 0) || 0
            : (r.history || []).reduce((sum: number, h: any) => {
                const d = String(h.delivery_date || '').slice(0, 10);
                return d === aspDateFilter ? sum + (Number(h.qty) || 0) : sum;
              }, 0);
        const balance = Number(r.remaining_qty ?? order - (Number(r.shipped_qty ?? 0) || 0)) || 0;
        return {
          order: acc.order + order,
          shipped: acc.shipped + shipped,
          balance: acc.balance + balance,
        };
      },
      { order: 0, shipped: 0, balance: 0 }
    );
  }, [filteredAspRows, aspDateFilter]);

  

  // Tách DN nháp & DN đã phát hành + kiểm tra phiếu nháp quá 7 ngày
  const draftDNs = useMemo(() => savedDNs.filter((d) => d.status === 'Draft'), [savedDNs]);
  const issuedDNs = useMemo(() => savedDNs.filter((d) => d.status !== 'Draft'), [savedDNs]);
  const overdueDrafts = useMemo(() => {
    const now = Date.now();
    const sevenDaysMs = 7 * 24 * 60 * 60 * 1000;
    return draftDNs.filter((d) => {
      const t = new Date(d.created_at || d.delivery_date).getTime();
      return !Number.isNaN(t) && now - t > sevenDaysMs;
    });
  }, [draftDNs]);

  // Xuất file theo dõi ASP theo đúng template Tango Summary.xlsx + tiêu đề & border chuẩn
  const handleExportAspTracking = async () => {
    if (filteredAspRows.length === 0) {
      showToast('error', isVi ? 'Không có dữ liệu ASP để xuất file.' : 'No data to export.');
      return;
    }

    let rowsToExport = filteredAspRows;
    if (selectedAspFpos.size > 0) {
      rowsToExport = filteredAspRows.filter((row) => selectedAspFpos.has(row.fpo));
    } else {
      const ok = window.confirm(isVi ? 'Không có PO nào được chọn. Bạn có muốn xuất file không?' : 'No PO selected. Do you want to export anyway?');
      if (!ok) return;
    }

    const wb = new ExcelJS.Workbook();
    wb.views = [{ x: 0, y: 0, width: 10000, height: 20000, firstSheet: 0, activeTab: 1, visibility: 'visible' }];
    const ws = wb.addWorksheet('Summary', {
      views: [{ state: 'frozen', xSplit: 11, ySplit: 6 }],
      pageSetup: {
        paperSize: 9, // A4
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        horizontalCentered: true,
        margins: { left: 0.25, right: 0.25, top: 0.3, bottom: 0.3, header: 0.15, footer: 0.15 },
      },
    });

    const blackSolid: ExcelJS.Border = { style: 'thin', color: { argb: 'FF000000' } };
    const innerDot: ExcelJS.Border = { style: 'dotted', color: { argb: 'FF94A3B8' } };

    // 1. Tiêu đề phía trên đúng mẫu (dòng 1..3)
    ws.mergeCells('A1:K1');
    const titleCell = ws.getCell('A1');
    titleCell.value = 'TANGO BALANCE ORDER';
    titleCell.font = { name: 'Arial', size: 14, bold: true, color: { argb: 'FF000000' } };
    titleCell.alignment = { horizontal: 'left', vertical: 'middle' };
    ws.getRow(1).height = 24;

    ws.mergeCells('A2:K2');
    const updatedCell = ws.getCell('A2');
    updatedCell.value = `Updated: ${formatDateDisplay(new Date().toISOString())}`;
    updatedCell.font = { name: 'Arial', size: 10, italic: true, color: { argb: 'FF334155' } };
    updatedCell.alignment = { horizontal: 'left', vertical: 'middle' };
    ws.getRow(2).height = 18;

    ws.getRow(3).height = 10;

    // 2. Header 3 dòng (row 4..6)
    const fixedHeaders: Array<[string, string]> = [
      ['A', 'PO\nCategory'],
      ['B', 'Factory PO\nNumber'],
      ['C', 'Customer PO\nNumber'],
      ['D', 'Buyer Item\nNumber'],
      ['E', 'Color'],
      ['F', 'Country'],
      ['G', 'Warehouse'],
      ['H', 'Shipment\nmethod'],
      ['I', 'MODEL'],
      ['J', 'Gender'],
      ['K', 'Quantity (prs)'],
    ];

    fixedHeaders.forEach(([col, label]) => {
      ws.mergeCells(`${col}4:${col}6`);
      const cell = ws.getCell(`${col}4`);
      cell.value = label;
    });

    ws.mergeCells('AG4:AG6');
    ws.mergeCells('AH4:AH6');
    const stHdr = ws.getCell('AH4');
    stHdr.value = 'Status';
    stHdr.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF000000' } };
    stHdr.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    for (let r = 4; r <= 6; r++) {
      ws.getCell(`AH${r}`).border = { top: blackSolid, bottom: blackSolid, left: blackSolid, right: blackSolid };
    }
    ws.getCell('AG4').value = 'Total QTY';

    SIZE_COLUMNS.forEach((sc, idx) => {
      const colNum = 12 + idx; // L = 12 .. AF = 32
      ws.getCell(4, colNum).value = Number(sc.uk);
      ws.getCell(5, colNum).value = sc.usM;
      ws.getCell(6, colNum).value = sc.usW;
    });

    ws.getRow(4).height = 18;
    ws.getRow(5).height = 18;
    ws.getRow(6).height = 18;

    for (let r = 4; r <= 6; r++) {
      for (let col = 1; col <= 33; col++) {
        const cell = ws.getCell(r, col);
        cell.font = { name: 'Arial', size: col >= 12 && col <= 32 ? 8.5 : 9, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: col <= 11 || col === 33 };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
        cell.border = {
          top: blackSolid,
          bottom: blackSolid,
          left: blackSolid,
          right: blackSolid,
        };
      }
    }

    // Gom size Orders từ Shipping Summary & Delivery từ các DN ASP đã lưu
    const orderSizesByFpo = new Map<string, Record<string, number>>();
    const metaByFpo = new Map<string, any>();
    for (const r of ssRows) {
      const f = getSSFpo(r).trim().toUpperCase();
      if (!f) continue;
      if (!metaByFpo.has(f)) metaByFpo.set(f, r);
      const cur = orderSizesByFpo.get(f) || {};
      const sz = extractSizesFromSS(r);
      for (const [k, v] of Object.entries(sz)) {
        cur[k] = (cur[k] || 0) + (Number(v) || 0);
      }
      orderSizesByFpo.set(f, cur);
    }

    const delivSizesByFpo = new Map<string, Record<string, number>>();
    for (const dn of savedDNs) {
      const dnCust = String(dn.customer || '').trim().toUpperCase();
      if (trackingGroup === 'ASP') {
        if (dnCust !== 'ASP') continue;
      } else if (trackingGroup === 'OTHER') {
        if (dnCust === 'ASP' || dnCust === 'ON') continue;
      } else {
        const custObj = customCustomers.find((c) => c.code === trackingGroup);
        const kwList = custObj ? [custObj.code, ...(custObj.keywords || [])] : [trackingGroup];
        const matched = kwList.some((kw) => kw && dnCust.includes(kw.toUpperCase()));
        if (!matched) continue;
      }
      for (const it of dn.items || []) {
        const f = String(it.fpo || '').trim().toUpperCase();
        if (!f) continue;
        const cur = delivSizesByFpo.get(f) || {};
        const sz = it.sizes_json || {};
        for (const [k, v] of Object.entries(sz)) {
          cur[k] = (cur[k] || 0) + (Number(v) || 0);
        }
        delivSizesByFpo.set(f, cur);
      }
    }

    // 3. Ghi dữ liệu từ dòng 7: mỗi FPO chiếm 3 dòng (Orders / Delivery / Balance)
    const dataStartRow = 7;
    let curRow = dataStartRow;
    for (const row of rowsToExport) {
      const fpoKey = row.fpo.trim().toUpperCase();
      const ssMeta = metaByFpo.get(fpoKey) || {};
      const oSizes = orderSizesByFpo.get(fpoKey) || {};
      const dSizes = delivSizesByFpo.get(fpoKey) || {};

      const rOrder = curRow;
      const rDeliv = curRow + 1;
      const rBal = curRow + 2;

      ws.getCell(`A${rOrder}`).value = pickField(ssMeta, ['PO Category', 'po_category', 'category']) || 'Bulk';
      ws.getCell(`B${rOrder}`).value = row.fpo;
      ws.getCell(`C${rOrder}`).value = row.po_number || getSSPo(ssMeta);
      ws.getCell(`D${rOrder}`).value = row.buyer_item_number || getSSBuyerItem(ssMeta);
      ws.getCell(`E${rOrder}`).value = getSSColor(ssMeta);
      ws.getCell(`F${rOrder}`).value = getSSCountry(ssMeta) || 'VIETNAM';
      ws.getCell(`G${rOrder}`).value = pickField(ssMeta, ['Warehouse', 'warehouse']) || 'WSV';
      ws.getCell(`H${rOrder}`).value = pickField(ssMeta, ['Shipment method', 'shipment_method', 'incoterm']) || 'ExW';
      ws.getCell(`I${rOrder}`).value = getSSStyle(ssMeta);
      ws.getCell(`J${rOrder}`).value = pickField(ssMeta, ['Gender', 'gender']);

      ws.getCell(`K${rOrder}`).value = 'Orders';
      ws.getCell(`K${rDeliv}`).value = 'Delivery';
      ws.getCell(`K${rBal}`).value = 'Balance';
      const _ordQty = Number((row as any).ss_qty ?? 0) || 0;
      const _shpQty = Number((row as any).shipped_qty ?? 0) || 0;
      const _poStatus =
        _shpQty >= _ordQty && _ordQty > 0
          ? 'Completed'
          : _shpQty > 0
          ? 'Partial'
          : 'Not yet';
      const _stCell = ws.getCell(`AH${rOrder}`);
      _stCell.value = _poStatus;
      if (_poStatus === 'Partial') {
        _stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFED7AA' } };
        _stCell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFC2410C' } };
      } else {
        _stCell.font = { name: 'Arial', size: 10, bold: false, color: { argb: 'FF000000' } };
      }
      _stCell.alignment = { horizontal: 'center', vertical: 'middle' };
      ws.getCell(`AH${rOrder}`).border = { top: blackSolid, bottom: innerDot, left: blackSolid, right: blackSolid };
      ws.getCell(`AH${rDeliv}`).border = { top: innerDot, bottom: innerDot, left: blackSolid, right: blackSolid };
      ws.getCell(`AH${rBal}`).border = { top: innerDot, bottom: blackSolid, left: blackSolid, right: blackSolid };

      SIZE_COLUMNS.forEach((sc, idx) => {
        const colNum = 12 + idx;
        const letter = ws.getColumn(colNum).letter;
        const oq = Number(oSizes[sc.uk]) || 0;
        const dq = Number(dSizes[sc.uk]) || 0;
        if (oq > 0) ws.getCell(rOrder, colNum).value = oq;
        if (dq > 0) ws.getCell(rDeliv, colNum).value = dq;
        ws.getCell(rBal, colNum).value = { formula: `${letter}${rOrder}-${letter}${rDeliv}` };
      });

      ws.getCell(`AG${rOrder}`).value = { formula: `SUM(L${rOrder}:AF${rOrder})` };
      ws.getCell(`AG${rDeliv}`).value = { formula: `SUM(L${rDeliv}:AF${rDeliv})` };
      ws.getCell(`AG${rBal}`).value = { formula: `SUM(L${rBal}:AF${rBal})` };

      // Border: khung lớn nét liền đen, các đường ngang trong 1 PO nét chấm mờ
      for (let r = rOrder; r <= rBal; r++) {
        ws.getRow(r).height = 17;
        for (let col = 1; col <= 33; col++) {
          const cell = ws.getCell(r, col);
          cell.font = {
            name: 'Arial',
            size: 8.5,
            bold: r === rBal || col === 11 || col === 33,
            color: r === rDeliv ? { argb: 'FF047857' } : r === rBal ? { argb: 'FF0F172A' } : undefined,
          };
          cell.border = {
            top: r === rOrder ? blackSolid : innerDot,
            bottom: r === rBal ? blackSolid : innerDot,
            left: blackSolid,
            right: blackSolid,
          };
          cell.alignment = {
            horizontal: col <= 10 ? 'center' : col === 11 ? 'center' : 'right',
            vertical: 'middle',
          };
          if (col >= 12 && col <= 33) cell.numFmt = '#,##0;-#,##0;"-"';
          if (r === rBal) {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
          }
        }
      }

      curRow += 3;
    }

    // 4. Dòng tổng cuối bảng (Orders / Delivery / Balance)
    const lastDataRow = curRow - 1;
    if (lastDataRow >= dataStartRow) {
      const tOrder = curRow;
      const tDeliv = curRow + 1;
      const tBal = curRow + 2;

      ws.mergeCells(`A${tOrder}:J${tBal}`);
      const lbl = ws.getCell(`A${tOrder}`);
      lbl.value = 'TOTAL';
      lbl.font = { name: 'Arial', size: 11, bold: true };
      lbl.alignment = { horizontal: 'center', vertical: 'middle' };
      lbl.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
      lbl.border = { top: blackSolid, bottom: blackSolid, left: blackSolid, right: blackSolid };

      ws.getCell(`K${tOrder}`).value = 'Orders';
      ws.getCell(`K${tDeliv}`).value = 'Delivery';
      ws.getCell(`K${tBal}`).value = 'Balance';

      for (let col = 12; col <= 33; col++) {
        const letter = ws.getColumn(col).letter;
        ws.getCell(tOrder, col).value = {
          formula: `SUMIF($K$${dataStartRow}:$K$${lastDataRow},"Orders",${letter}$${dataStartRow}:${letter}$${lastDataRow})`,
        };
        ws.getCell(tDeliv, col).value = {
          formula: `SUMIF($K$${dataStartRow}:$K$${lastDataRow},"Delivery",${letter}$${dataStartRow}:${letter}$${lastDataRow})`,
        };
        ws.getCell(tBal, col).value = {
          formula: `SUMIF($K$${dataStartRow}:$K$${lastDataRow},"Balance",${letter}$${dataStartRow}:${letter}$${lastDataRow})`,
        };
      }

      for (let r = tOrder; r <= tBal; r++) {
        ws.getRow(r).height = 19;
        for (let col = 11; col <= 33; col++) {
          const cell = ws.getCell(r, col);
          cell.font = { name: 'Arial', size: 9, bold: true };
          cell.border = {
            top: r === tOrder ? blackSolid : innerDot,
            bottom: r === tBal ? blackSolid : innerDot,
            left: blackSolid,
            right: blackSolid,
          };
          cell.alignment = { horizontal: col === 11 ? 'center' : 'right', vertical: 'middle' };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
          if (col >= 12 && col <= 33) cell.numFmt = '#,##0;-#,##0;"-"';
        }
      }
    }

    // Độ rộng cột
    ws.getColumn(1).width = 10;
    ws.getColumn(2).width = 15;
    ws.getColumn(3).width = 15;
    ws.getColumn(4).width = 15;
    ws.getColumn(5).width = 14;
    ws.getColumn(6).width = 10;
    ws.getColumn(7).width = 10;
    ws.getColumn(8).width = 11;
    ws.getColumn(9).width = 18;
    ws.getColumn(10).width = 9;
    ws.getColumn(11).width = 11;
    for (let col = 12; col <= 32; col++) ws.getColumn(col).width = 6.8;
    ws.getColumn(33).width = 11;
    ws.getColumn(34).width = 13;

    // === SHEET 2: Delivery_History (Theo dung template anh da chinh sua) ===
    const wsHist = wb.addWorksheet('Delivery_History', {
      views: [{ state: 'frozen', xSplit: 0, ySplit: 4, activeCell: 'A1' }],
      pageSetup: {
        paperSize: 9,
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        margins: { left: 0.25, right: 0.25, top: 0.3, bottom: 0.3, header: 0.15, footer: 0.15 },
      },
    });

    wsHist.mergeCells('A1:N1');
    const histTitle = wsHist.getCell('A1');
    histTitle.value = 'DELIVERY HISTORY (DETAILED BY BATCH / DN)';
    histTitle.font = { name: 'Arial', size: 14, bold: true, color: { argb: 'FF000000' } };
    histTitle.alignment = { horizontal: 'left', vertical: 'middle' };
    wsHist.getRow(1).height = 24;

    wsHist.mergeCells('A2:N2');
    const histSub = wsHist.getCell('A2');
    histSub.value = `Updated: ${new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }).replace(/ /g, '-')}`;
    histSub.font = { name: 'Arial', size: 10, italic: true, color: { argb: 'FF475569' } };
    histSub.alignment = { horizontal: 'left', vertical: 'middle' };
    wsHist.getRow(2).height = 18;

    const histHeaders = [
      'PO Category',
      'Invoice No.',
      'Factory PO',
      'Customer PO',
      'Buyer Item',
      'Color',
      'MODEL',
      'Gender',
      'Batch #',
      'DN No.',
      'Actual Ship Date',
      'Shipped Qty (prs)',
      'CTNS',
      'PO Status',
    ];

    const hRow = wsHist.getRow(4);
    hRow.height = 33.5;
    histHeaders.forEach((h, i) => {
      const cell = hRow.getCell(i + 1);
      cell.value = h;
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = { top: blackSolid, bottom: blackSolid, left: blackSolid, right: blackSolid };
    });

    // Gom tat ca dong giao hang de sap xep theo Actual Ship Date -> DN No. -> Factory PO
    const allHistEntries: Array<{
      poCategory: string;
      invoiceNo: string;
      fpo: string;
      customerPo: string;
      buyerItem: string;
      color: string;
      model: string;
      gender: string;
      batchNo: number;
      dnNo: string;
      actualShipDate: string;
      shippedQty: number;
      ctns: number | string;
      poStatus: string;
    }> = [];

    for (const row of rowsToExport as any[]) {
      const historyList: any[] = Array.isArray(row.history) ? row.history : [];
      if (historyList.length === 0) continue;

      const fpoKey = String(row.fpo || '').trim().toUpperCase();
      const ssMeta = metaByFpo.get(fpoKey) || {};
      const orderQty = Number(row.ss_qty ?? 0) || 0;
      const shippedTotal = Number(row.shipped_qty ?? 0) || 0;
      const poStatus =
        shippedTotal >= orderQty && orderQty > 0
          ? 'Completed'
          : shippedTotal > 0
          ? 'Partial'
          : 'Not yet';

      const sortedPerPo = [...historyList].sort((a, b) =>
        String(a?.delivery_date || '').localeCompare(String(b?.delivery_date || ''))
      );

      sortedPerPo.forEach((h, bIdx) => {
        allHistEntries.push({
          poCategory: pickField(ssMeta, ['PO Category', 'po_category', 'category']) || 'Bulk',
          invoiceNo: String(h?.invoice_no || h?.invoice_number || ''),
          fpo: String(row.fpo || ''),
          customerPo: String(row.po_number || getSSPo(ssMeta) || ''),
          buyerItem: String(row.buyer_item_number || getSSBuyerItem(ssMeta) || ''),
          color: String(getSSColor(ssMeta) || ''),
          model: String(getSSStyle(ssMeta) || ''),
          gender: String(pickField(ssMeta, ['Gender', 'gender']) || ''),
          batchNo: bIdx + 1,
          dnNo: String(h?.dn_no || h?.dn_number || ''),
          actualShipDate: String(h?.delivery_date || '').slice(0, 10),
          shippedQty: Number(h?.qty ?? h?.shipped_qty ?? 0) || 0,
          ctns: Number(h?.ctns ?? h?.cartons ?? 0) || '',
          poStatus,
        });
      });
    }

    allHistEntries.sort((a, b) => {
      const cmpDate = a.actualShipDate.localeCompare(b.actualShipDate);
      if (cmpDate !== 0) return cmpDate;
      const cmpDn = a.dnNo.localeCompare(b.dnNo);
      if (cmpDn !== 0) return cmpDn;
      return a.fpo.localeCompare(b.fpo);
    });

    let histCurRow = 5;
    for (const item of allHistEntries) {
      const r = wsHist.getRow(histCurRow);
      r.height = 20;

      const vals = [
        item.poCategory,
        item.invoiceNo,
        item.fpo,
        item.customerPo,
        item.buyerItem,
        item.color,
        item.model,
        item.gender,
        item.batchNo,
        item.dnNo,
        item.actualShipDate,
        item.shippedQty,
        item.ctns,
        item.poStatus,
      ];

      vals.forEach((v, i) => {
        const cell = r.getCell(i + 1);
        cell.value = v;
        cell.font = { name: 'Arial', size: 10 };
        cell.border = { top: innerDot, bottom: innerDot, left: blackSolid, right: blackSolid };
        if (i === 8 || i === 11 || i === 12) {
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
          if (i === 11 || (i === 12 && typeof v === 'number')) cell.numFmt = '#,##0';
        } else if (i === 10 || i === 13) {
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
          if (i === 13 && v === 'Partial') {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFED7AA' } };
            cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFC2410C' } };
          }
        } else {
          cell.alignment = { horizontal: 'left', vertical: 'middle' };
        }
      });

      histCurRow++;
    }

    if (histCurRow > 5) {
      wsHist.autoFilter = {
        from: { row: 4, column: 1 },
        to: { row: histCurRow - 1, column: 14 },
      };

      const totalRowIdx = histCurRow;
      const lastDataRow = histCurRow - 1;
      const totRow = wsHist.getRow(totalRowIdx);
      totRow.height = 24;

      wsHist.mergeCells(`A${totalRowIdx}:K${totalRowIdx}`);
      const labelCell = totRow.getCell(1);
      labelCell.value = 'TOTAL';
      labelCell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF000000' } };
      labelCell.alignment = { horizontal: 'right', vertical: 'middle' };

      const qtyTotalCell = totRow.getCell(12);
      qtyTotalCell.value = { formula: `SUM(L5:L${lastDataRow})` };
      qtyTotalCell.numFmt = '#,##0';
      qtyTotalCell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF000000' } };
      qtyTotalCell.alignment = { horizontal: 'right', vertical: 'middle' };

      const ctnsTotalCell = totRow.getCell(13);
      ctnsTotalCell.value = { formula: `SUM(M5:M${lastDataRow})` };
      ctnsTotalCell.numFmt = '#,##0';
      ctnsTotalCell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF000000' } };
      ctnsTotalCell.alignment = { horizontal: 'right', vertical: 'middle' };

      for (let col = 1; col <= 14; col++) {
        const cell = totRow.getCell(col);
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
        cell.border = { top: blackSolid, bottom: blackSolid, left: blackSolid, right: blackSolid };
      }
    }

    const histWidths = [10.7, 15.0, 18.1, 21.3, 16.5, 16.6, 22.5, 10.9, 8.7, 16.0, 13.0, 11.0, 8.7, 12.0];
    histWidths.forEach((w, i) => {
      wsHist.getColumn(i + 1).width = w;
    });

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Tango_Balance_Order_${new Date().toISOString().slice(0, 10)}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
  };
  const aspKpi = useMemo(() => {
    const totalOrder = aspTrackingRows.reduce((a, b) => a + b.ss_qty, 0);
    const totalShipped = aspTrackingRows.reduce((a, b) => a + b.shipped_qty, 0);
    const totalRemaining = totalOrder - totalShipped;
    const isSampleRow = (r: { po_category?: string }) =>
      String(r.po_category ?? '').trim().toLowerCase().includes('sample');
    const sampleRows = aspTrackingRows.filter(isSampleRow);
    const bulkRows = aspTrackingRows.filter((r) => !isSampleRow(r));
    const bulkOrder = bulkRows.reduce((a, b) => a + b.ss_qty, 0);
    const bulkShipped = bulkRows.reduce((a, b) => a + b.shipped_qty, 0);
    const sampleOrder = sampleRows.reduce((a, b) => a + b.ss_qty, 0);
    const sampleShipped = sampleRows.reduce((a, b) => a + b.shipped_qty, 0);
    const bulkCount = bulkRows.length;
    const sampleCount = sampleRows.length;
    const pct = totalOrder > 0 ? ((totalShipped / totalOrder) * 100).toFixed(1) : '0.0';
    return { totalOrder, totalShipped, totalRemaining, bulkOrder, bulkShipped, sampleOrder, sampleShipped, bulkCount, sampleCount,
      pct,
      countAll: aspTrackingRows.length,
      countPartial: aspTrackingRows.filter((x) => x.status === 'partial').length,
      countUnshipped: aspTrackingRows.filter((x) => x.status === 'unshipped').length,
      countDone: aspTrackingRows.filter((x) => x.status === 'done').length,
    };
  }, [aspTrackingRows]);

  return (
    <div className={mode === 'tracking' ? "h-[calc(100vh-56px)] overflow-hidden flex flex-col bg-slate-50 p-4 md:px-6 md:pt-4 md:pb-2" : "min-h-screen bg-slate-50 p-4 md:p-6"}>
      {/* Toast thông báo góc phải */}
      {toast && (
        <div
          className={`fixed top-4 right-4 z-50 flex items-center gap-2 px-4 py-3 rounded-lg shadow-lg text-sm font-medium text-white ${
            toast.type === 'success' ? 'bg-emerald-600' : 'bg-rose-600'
          }`}
        >
          {toast.type === 'success' ? <CheckCircle2 className="w-4 h-4" /> : <AlertCircle className="w-4 h-4" />}
          <span>{toast.text}</span>
        </div>
      )}

      {/* Header */}
      <div className="flex flex-wrap items-center justify-between gap-3 mb-5 pl-10 md:pl-0">
        <div>
          <h1 className="text-xl md:text-2xl font-bold text-slate-900 flex items-center gap-2">
            <FileText className="w-6 h-6 text-blue-600" />
            {mode === 'tracking' ? (isVi ? 'Theo dõi giao hàng (Shipment Tracking)' : 'Shipment Tracking') : (isVi ? 'Phiếu giao hàng' : 'Delivery Note')}
          </h1>
          <p className="text-xs md:text-sm text-slate-500 mt-0.5">
            {isVi ? 'Quản lý & theo dõi giao hàng cho khách hàng ON & ASP — Tổng SL đơn lấy từ Shipping Summary (SS)' : 'Manage & track deliveries for ASP & Other customer — Total order qty from Shipping Summary (SS)'}
          </p>
        </div>
        <div className="flex items-center gap-2">
          <button
            onClick={fetchAllData}
            className="inline-flex items-center gap-1.5 px-3 h-7 text-xs font-normal not-italic rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${loading ? 'animate-spin' : ''}`} />
            {isVi ? 'Làm mới' : 'Refresh'}
          </button>
          {mode !== 'tracking' && (
            <button
              onClick={() => {
                setActiveTab('create');
                setShowCreateForm((v) => !v);
              }}
              className="inline-flex items-center gap-1.5 px-3.5 h-7 text-xs font-semibold rounded-lg bg-blue-600 hover:bg-blue-700 text-white shadow-xs transition"
            >
              <Plus className="w-3.5 h-3.5" />
              {showCreateForm ? (isVi ? 'Đóng khung tạo DN' : 'Close Create DN') : (isVi ? 'Tạo DN' : 'Create DN')}
            </button>
          )}
        </div>
      </div>

      {/* Tabs + Thông báo nhắc nhở DN nháp quá 7 ngày */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 mb-5">
        <div className="flex items-center gap-2">


        </div>

        {overdueDrafts.length > 0 && (
          <div className="flex items-center gap-2 px-3 h-7 mb-1.5 rounded-lg bg-amber-50 border border-amber-300 text-amber-800 text-xs font-semibold">
            <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
            <span>
              Có {overdueDrafts.length} phiếu DN nháp quá 7 ngày chưa hoàn thành: {overdueDrafts.slice(0, 3).map((d) => d.dn_number).join(', ')}
            </span>
          </div>
        )}
      </div>

      {mode !== 'tracking' ? (
        <div className="space-y-6">
          {/* Card Tạo Delivery Note */}
          {(showCreateForm || Boolean(editingDN)) && (canCreate || (canEdit && editingDN)) && (
          <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-4 md:p-5 space-y-4">
            {editingDN && (
              <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-300 bg-amber-50 px-3 h-7 text-xs text-amber-900">
                <div className="flex items-center gap-2 font-semibold">
                  <Pencil className="w-3.5 h-3.5" />
                  <span>{isVi ? `Đang chỉnh sửa phiếu ${editingDN.dn_number} (Invoice: ${editingDN.invoice_no})` : `Editing ${editingDN.dn_number} (Invoice: ${editingDN.invoice_no})`}</span>
                </div>
                <button
                  onClick={handleCancelEdit}
                  className="px-2.5 py-1 rounded bg-white border border-amber-300 text-amber-800 hover:bg-amber-100 font-normal not-italic"
                >
                  Hủy chỉnh sửa
                </button>
              </div>
            )}
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-2">
                <div className="relative">
                  <input
                    value={invoiceNo}
                    onChange={(e) => setInvoiceNo(e.target.value)}
                    onKeyDown={(e) => e.key === 'Enter' && handleLookupInvoice()}
                    placeholder="Gõ full số Invoice hoặc 4 số cuối..."
                    className="pl-3 pr-3 py-2 text-sm border border-slate-300 rounded-lg w-64 focus:ring-2 focus:ring-blue-500 focus:outline-none"
                  />
                </div>
                <button
                  onClick={() => handleLookupInvoice()}
                  className="inline-flex items-center gap-1.5 px-3.5 h-7 rounded-lg bg-slate-900 text-white text-sm font-medium hover:bg-slate-800"
                >
                  <Search className="w-4 h-4" />
                  {isVi ? 'Tra cứu hóa đơn' : 'Lookup Invoice'}
                </button>

                <div className="flex items-center rounded-lg border border-slate-300 overflow-hidden text-xs font-semibold ml-1">
                  {(['ON', 'ASP'] as CustomerType[]).map((c) => (
                    <button
                      key={c}
                      onClick={() => applyCustomerDefaults(c)}
                      className={`px-3 py-2 transition ${
                        customer === c ? 'bg-blue-600 text-white' : 'bg-white text-slate-600 hover:bg-slate-50'
                      }`}
                    >
                      {c}
                    </button>
                  ))}
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls"
                  onChange={handleImportASPExcel}
                  className="hidden"
                />
                <button
                  onClick={() => fileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg border border-emerald-600 text-emerald-700 bg-emerald-50 hover:bg-emerald-100 text-xs font-semibold"
                >
                  <Upload className="w-3.5 h-3.5" />
                  {isVi ? 'Nhập tệp thực xuất ASP (.xlsx)' : 'Import Shipment File (.xlsx)'}
                </button>
                <button
                  onClick={() => { setPreviewDN(null); setShowPreview(true); }}
                  className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-semibold text-slate-700"
                >
                  <Eye className="w-3.5 h-3.5" />
                  {isVi ? 'Xem trước' : 'Preview'}
                </button>
                {(invoiceNo.trim() !== '' || items.length > 0) && (
                  <button
                    onClick={handleCancelEdit}
                    className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-normal not-italic text-slate-700"
                    title="Xoá trắng để chọn lại Invoice khác"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    {isVi ? 'Quay lại' : 'Back'}
                  </button>
                )}
                <button
                  onClick={() => handleSaveDN('Draft')}
                  disabled={saving}
                  className="inline-flex items-center gap-1.5 px-3.5 h-7 rounded-lg bg-amber-500 text-white hover:bg-amber-600 text-xs font-semibold disabled:opacity-60"
                >
                  <Save className="w-3.5 h-3.5" />
                  {saving ? (isVi ? 'Đang lưu...' : 'Saving...') : (isVi ? 'Lưu nháp' : 'Save Draft')}
                </button>
                <button
                  onClick={() => {
                    if (!deliveryDate) {
                      setToast({
                        type: 'error',
                        text: isVi
                          ? 'Vui lòng chọn ngày Delivery Date trước khi xuất phiếu chính thức!'
                          : 'Please select a Delivery Date before issuing the note!',
                      });
                      return;
                    }
                    handleSaveAndExport();
                  }}
                  disabled={saving}
                  className="inline-flex items-center gap-1.5 px-3.5 h-7 rounded-lg bg-blue-600 text-white hover:bg-blue-700 text-xs font-semibold disabled:opacity-60"
                 title={isVi ? 'Xuất phiếu' : 'Issue Note'}>
                  <Download className="w-3.5 h-3.5" />
                  <span>{saving ? (isVi ? 'Đang xử lý...' : 'Processing...') : editingDN ? (isVi ? 'Cập nhật & Xuất phiếu' : 'Update & Issue Note') : (isVi ? 'Xuất phiếu' : 'Issue Note')}</span></button>
                <button
                  onClick={() => handleExportExcel()}
                  className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-semibold text-slate-700"
                >
                  <Download className="w-3.5 h-3.5" />
                  {isVi ? 'Chỉ xuất bảng tính' : 'Export Excel Only'}
                </button>
              </div>
            </div>

            {/* Danh sách Invoice khớp khi tìm thấy nhiều kết quả */}
            {matchedInvoiceChoices.length > 1 && (
              <div className="rounded-lg border border-blue-200 bg-blue-50/70 p-3">
                <div className="flex items-center justify-between gap-2 mb-2">
                  <span className="text-xs font-semibold text-blue-800">
                    Tìm thấy {matchedInvoiceChoices.length} Invoice phù hợp — bấm để chọn:
                  </span>
                  <button
                    onClick={() => setMatchedInvoiceChoices([])}
                    className="text-[11px] font-medium text-blue-600 hover:underline"
                  >
                    Đóng
                  </button>
                </div>
                <div className="flex flex-wrap gap-2">
                  {matchedInvoiceChoices.map((inv) => (
                    <button
                      key={inv}
                      onClick={() => handleLookupInvoice(inv)}
                      className="px-3 h-7 rounded-md bg-white border border-blue-300 text-xs font-semibold text-blue-700 hover:bg-blue-600 hover:text-white hover:border-blue-600 transition shadow-sm inline-flex items-center justify-center"
                    >
                      {inv}
                    </button>
                  ))}
                </div>
              </div>
            )}

            {/* Thông tin Header Delivery Note */}
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-3 pt-2 border-t border-slate-100">
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">Consignee</label>
                <input
                  value={consignee}
                  onChange={(e) => setConsignee(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
              <div className="md:col-span-2">
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">Address</label>
                <input
                  value={address}
                  onChange={(e) => setAddress(e.target.value)}
                  placeholder={customer === 'ON' ? 'Để trống cho khách ON' : ''}
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">Delivery Date</label>
                <input
                  type="date"
                  value={deliveryDate}
                  onChange={(e) => setDeliveryDate(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">Country</label>
                <input
                  value={country}
                  onChange={(e) => setCountry(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">Style</label>
                <input
                  value={style}
                  onChange={(e) => setStyle(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
              <div className="md:col-span-2">
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">
                  Buyer Item (nhiều mã cách nhau dấu phẩy)
                </label>
                <input
                  value={buyerItem}
                  onChange={(e) => setBuyerItem(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">Delivered By (Vận tải)</label>
                <input
                  type="text"
                  value={deliveredBy}
                  onChange={(e) => setDeliveredBy(e.target.value)}
                  placeholder="AN NGUYÊN PHÁT / Fedex / UPS / DHL..."
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">Cont / Truck No.</label>
                <input
                  value={contTruckNo}
                  onChange={(e) => setContTruckNo(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">{isVi ? 'SỐ KẸP CHÌ 1' : 'SEAL 1'}</label>
                <input
                  value={seal1}
                  onChange={(e) => setSeal1(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">{isVi ? 'SỐ KẸP CHÌ 2' : 'SEAL 2'}</label>
                <input
                  value={seal2}
                  onChange={(e) => setSeal2(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase mb-1">{isVi ? 'GHI CHÚ' : 'NOTE'}</label>
                <input
                  value={note}
                  maxLength={200}
                  onChange={(e) => setNote(e.target.value.slice(0, 200))}
                  className="w-full px-2.5 py-1.5 text-sm border border-slate-300 rounded-md"
                />
              </div>
            </div>

            {/* Lưới Size chi tiết (sửa tay trực tiếp) */}
            <div className="flex items-center justify-between pt-2">
              <div className="text-xs font-semibold text-slate-600">
                {isVi ? `Bảng chi tiết FPO & Size (${items.length} dòng) — Tổng SL:` : `FPO & Size Details (${items.length} rows) — Total Qty:`}{' '}
                <span className="text-blue-700 font-bold">{grandTotalQty.toLocaleString()} PRS</span> | {isVi ? 'Tổng CTNS:' : 'Total CTNS:'}{' '}
                <span className="text-blue-700 font-bold">{grandTotalCtns.toLocaleString()}</span>
              </div>
              <button
                onClick={addEmptyRow}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-normal not-italic rounded border border-slate-300 hover:bg-slate-100"
              >
                <Plus className="w-3.5 h-3.5" /> {isVi ? 'Thêm dòng' : 'Add row'}
              </button>
            </div>

            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="min-w-max w-full text-xs border-collapse">
                <thead className="bg-slate-900 text-white">
                  <tr>
                    <th rowSpan={3} className="px-2 py-2 border border-slate-700 w-[110px] min-w-[105px]">Factory PO</th>
                    <th rowSpan={3} className="px-2 py-2 border border-slate-700 w-[105px] min-w-[95px]">Customer PO</th>
                    <th rowSpan={3} className="px-2 py-2 border border-slate-700 w-[95px] min-w-[85px]">Color</th>
                    <th className="px-2 py-1 border border-slate-700 w-11 min-w-[44px] text-[10px] text-center">UK</th>
                    {SIZE_COLUMNS.map((sc) => (
                      <th key={sc.uk} className="px-1 py-1 border border-slate-700 w-11 text-center font-semibold">
                        {sc.uk}
                      </th>
                    ))}
                    <th rowSpan={3} className="px-2 py-2 border border-slate-700 w-[80px] min-w-[76px] text-center">Total Qty</th>
                    <th rowSpan={3} className="px-2 py-2 border border-slate-700 w-[76px] min-w-[72px] text-center">CTNS</th>
                    <th rowSpan={3} className="px-2 py-2 border border-slate-700 w-9"></th>
                  </tr>
                  <tr className="bg-slate-800 text-[10px]">
                    <th rowSpan={2} className="px-2 py-1 border border-slate-700 w-11 min-w-[44px] text-center">US</th>
                    {SIZE_COLUMNS.map((sc) => (
                      <th key={`m-${sc.uk}`} className="px-1 py-0.5 border border-slate-700 font-normal">
                        {sc.usM}
                      </th>
                    ))}
                  </tr>
                  <tr className="bg-slate-800 text-[10px] text-slate-300">
                    {SIZE_COLUMNS.map((sc) => (
                      <th key={`w-${sc.uk}`} className="px-1 py-0.5 border border-slate-700 font-normal">
                        {sc.usW}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {items.length === 0 ? (
                    <tr>
                      <td colSpan={27} className="py-10 text-center text-slate-400">
                        Nhập số Invoice rồi bấm <b>{isVi ? 'Tra cứu hóa đơn' : 'Lookup Invoice'}</b> hoặc bấm <b>{isVi ? 'Nhập tệp thực xuất ASP (.xlsx)' : 'Import Shipment File (.xlsx)'}</b>.
                      </td>
                    </tr>
                  ) : (
                    items.map((it, idx) => (
                      <tr key={idx} className="hover:bg-slate-50">
                        <td className="border border-slate-200 p-1">
                          <input
                            value={it.fpo}
                            onChange={(e) => updateItemField(idx, 'fpo', e.target.value)}
                            className="w-full px-1.5 py-1 text-xs font-medium rounded border border-transparent hover:border-slate-300 focus:border-blue-500 focus:outline-none"
                          />
                        </td>
                        <td className="border border-slate-200 p-1">
                          <input
                            value={it.po_number}
                            onChange={(e) => updateItemField(idx, 'po_number', e.target.value)}
                            className="w-full px-1.5 py-1 text-xs rounded border border-transparent hover:border-slate-300 focus:border-blue-500 focus:outline-none"
                          />
                        </td>
                        <td className="border border-slate-200 p-1">
                          <input
                            value={it.color}
                            onChange={(e) => updateItemField(idx, 'color', e.target.value)}
                            className="w-full px-1.5 py-1 text-xs rounded border border-transparent hover:border-slate-300 focus:border-blue-500 focus:outline-none"
                          />
                        </td>
                        <td className="border border-slate-200 bg-slate-50 text-center text-[10px] font-medium text-slate-500 w-11 min-w-[44px] px-1">
                          QTY
                        </td>
                        {SIZE_COLUMNS.map((sc) => (
                          <td key={sc.uk} className="border border-slate-200 p-0.5">
                            <input
                              type="number"
                              min={0}
                              value={it.sizes[sc.uk] || ''}
                              onChange={(e) => updateSizeValue(idx, sc.uk, e.target.value)}
                              className="w-full min-w-[40px] text-center py-1 text-xs rounded border border-transparent hover:border-slate-300 focus:border-blue-500 focus:outline-none [appearance:textfield] [&::-webkit-outer-spin-button]:appearance-none [&::-webkit-inner-spin-button]:appearance-none"
                            />
                          </td>
                        ))}
                        <td className="border border-slate-200 px-2 py-1 text-right font-bold text-slate-900 bg-slate-50">
                          {it.quantity_prs.toLocaleString()}
                        </td>
                        <td className="border border-slate-200 p-0.5">
                          <input
                            type="number"
                            min={0}
                            value={it.ctns === 0 ? '' : it.ctns}
                            placeholder="0"
                            onChange={(e) => updateItemField(idx, 'ctns', e.target.value === '' ? 0 : Math.max(0, Number(e.target.value) || 0))}
                            className="w-full min-w-[52px] text-right pr-2 py-1 text-xs font-semibold rounded border border-transparent hover:border-slate-300 focus:border-blue-500 focus:outline-none [appearance:textfield] [&::-webkit-outer-spin-button]:appearance-none [&::-webkit-inner-spin-button]:appearance-none"
                          />
                        </td>
                        <td className="border border-slate-200 text-center">
                          <button
                            onClick={() => removeRow(idx)}
                            className="p-1 text-slate-400 hover:text-rose-600"
                            title="Xoá dòng"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
                {items.length > 0 && (
                  <tfoot className="bg-slate-100 font-bold text-slate-900">
                    <tr>
                      <td colSpan={4} className="border border-slate-200 px-3 py-2 text-center uppercase tracking-wide">
                        TOTAL
                      </td>
                      {SIZE_COLUMNS.map((sc) => {
                        const sumSize = items.reduce((acc, it) => acc + (Number(it.sizes?.[sc.uk]) || 0), 0);
                        return (
                          <td key={`tot-${sc.uk}`} className="border border-slate-200 px-1 py-2 text-center text-xs">
                            {sumSize > 0 ? sumSize.toLocaleString() : '-'}
                          </td>
                        );
                      })}
                      <td className="border border-slate-200 px-2 py-2 text-right text-xs">
                        {items.reduce((acc, it) => acc + (Number(it.quantity_prs) || 0), 0).toLocaleString()}
                      </td>
                      <td className="border border-slate-200 px-2 py-2 text-right text-xs">
                        {items.reduce((acc, it) => acc + (Number(it.ctns) || 0), 0).toLocaleString()}
                      </td>
                      <td className="border border-slate-200" />
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>

          )}

          {/* Khu vực DN nháp (chờ ngày xuất hàng) */}
          <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
              <h2 className="text-sm font-bold text-slate-800 flex items-center gap-2">
                <Clock className="w-4 h-4 text-slate-500" />
                {isVi ? 'Danh sách phiếu giao hàng nháp' : 'Draft Delivery Notes'} ({draftDNs.length})
              </h2>
              <span className="text-[11px] text-slate-500">{isVi ? 'Phiếu tạo sẵn chờ ngày xuất hàng — cảnh báo nếu quá 7 ngày' : 'Prepared notes awaiting shipment date — alert after 7 days'}</span>
            </div>
            <div className="overflow-x-auto print:overflow-visible">
              <table ref={aspTableRef} className="w-full text-xs text-left select-none">
                <thead className="bg-slate-700 text-white uppercase">
                  <tr>
                    <th className="px-3 py-2.5">Mã DN</th>
                    <th className="px-3 py-2.5">Invoice No.</th>
                    <th className="px-3 py-2.5">Khách</th>
                    <th className="px-3 py-2.5">Ngày tạo / dự kiến</th>
                    <th className="px-3 py-2.5">Consignee</th>
                    <th className="px-3 py-2.5 text-right">Số Factory PO</th>
                    <th className="px-3 py-2.5 text-right">Tổng SL</th>
                    <th className="px-3 py-2.5 text-right">CTNS</th>
                    <th className="px-3 py-2.5 text-center">Thao tác</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {draftDNs.length === 0 ? (
                    <tr>
                      <td colSpan={17} className="py-6 text-center text-slate-400">
                        Chưa có phiếu DN nháp nào.
                      </td>
                    </tr>
                  ) : (
                    draftDNs.map((dn) => {
                      const daysOld = Math.floor(
                        (Date.now() - new Date(dn.created_at || dn.delivery_date).getTime()) / (1000 * 60 * 60 * 24)
                      );
                      const isOverdue = daysOld > 7;
                      return (
                        <tr key={dn.id} className={isOverdue ? 'bg-rose-50/60 hover:bg-rose-50' : 'hover:bg-slate-50'}>
                          <td className="px-3 py-2.5 font-semibold text-slate-700">
                            {dn.dn_number}
                            {isOverdue && (
                              <span className="ml-1.5 px-1.5 py-0.5 text-[10px] rounded bg-rose-100 text-rose-700 font-bold">
                                Quá {daysOld} ngày
                              </span>
                            )}
                          </td>
                          <td className="px-3 py-2.5 font-medium">{dn.invoice_no}</td>
                          <td className="px-3 py-2.5">{dn.customer}</td>
                          <td className="px-3 py-2.5">{formatDateDisplay(dn.delivery_date)}</td>
                          <td className="px-3 py-2.5 max-w-[220px] truncate">{dn.consignee || '—'}</td>
                          <td className="px-3 py-2.5 text-right">{(dn.items || []).length}</td>
                          <td className="px-3 py-2.5 text-right font-semibold">{(dn.quantity_prs || 0).toLocaleString()}</td>
                          <td className="px-3 py-2.5 text-right">{(dn.ctns || 0).toLocaleString()}</td>
                          <td className="px-3 py-2.5 text-center">
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                onClick={() => { setPreviewDN(dn); setShowPreview(true); }}
                                className="p-1 text-slate-600 hover:bg-slate-100 rounded"
                                title="Xem trước"
                              >
                                <Eye className="w-4 h-4" />
                              </button>
                              {canEdit && (<button
                                onClick={() => handleEditDN(dn)}
                                className="p-1 text-amber-600 hover:bg-amber-100 rounded"
                                title="Mở chỉnh sửa / {isVi ? 'Phát hành phiếu' : 'Issue Note'}"
                              >
                                <Pencil className="w-4 h-4" />
                              </button>)}
                              {canDelete && (<button
                                onClick={() => handleDeleteDN(dn)}
                                className="p-1 text-rose-600 hover:bg-rose-50 rounded"
                                title="Xoá phiếu nháp"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>)}
                            </div>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>

          {/* Lịch sử các phiếu DN đã lưu */}
          <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between">
              <h2 className="text-sm font-bold text-slate-900">{isVi ? 'Lịch sử phiếu giao hàng đã phát hành' : 'Issued Delivery Note History'}</h2>
            </div>
            <div className="overflow-x-auto print:overflow-visible">
              <table ref={aspTableRef} className="w-full text-xs text-left select-none">
                <thead className="bg-slate-900 text-white uppercase">
                  <tr>
                    <th className="px-3 py-2.5">Mã DN</th>
                    <th className="px-3 py-2.5">Invoice No.</th>
                    <th className="px-3 py-2.5">Khách</th>
                    <th className="px-3 py-2.5">{isVi ? 'Ngày xuất' : 'Ship Date'}</th>
                    <th className="px-3 py-2.5">Consignee</th>
                    <th className="px-3 py-2.5 text-right">Số Factory PO</th>
                    <th className="px-3 py-2.5 text-right">Tổng SL</th>
                    <th className="px-3 py-2.5 text-right">CTNS</th>
                    <th className="px-3 py-2.5 text-center">Thao tác</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {issuedDNs.length === 0 ? (
                    <tr>
                      <td colSpan={17} className="py-8 text-center text-slate-400">
                        {isVi ? 'Chưa có phiếu giao hàng nào được lưu.' : 'No issued delivery notes found.'}
                      </td>
                    </tr>
                  ) : (
                    issuedDNs.map((dn) => (
                      <tr key={dn.id} className="hover:bg-slate-50">
                        <td className="px-3 py-2.5 font-semibold text-blue-700">{dn.dn_number}{dn.status === 'Draft' && <span className="ml-1.5 px-1.5 py-0.5 text-[10px] rounded bg-slate-200 text-slate-700">Nháp</span>}</td>
                        <td className="px-3 py-2.5 font-medium">{dn.invoice_no}</td>
                        <td className="px-3 py-2.5">
                          <span
                            className={`px-2 py-0.5 rounded-full text-[11px] font-semibold ${
                              dn.customer === 'ASP'
                                ? 'bg-amber-100 text-amber-800'
                                : 'bg-blue-100 text-blue-800'
                            }`}
                          >
                            {dn.customer}
                          </span>
                        </td>
                        <td className="px-3 py-2.5">{formatDateDisplay(dn.delivery_date)}</td>
                        <td className="px-3 py-2.5 max-w-[240px] truncate">{dn.consignee || '—'}</td>
                        <td className="px-3 py-2.5 text-right">{(dn.items || []).length}</td>
                        <td className="px-3 py-2.5 text-right font-semibold">
                          {(dn.quantity_prs || 0).toLocaleString()}
                        </td>
                        <td className="px-3 py-2.5 text-right">{(dn.ctns || 0).toLocaleString()}</td>
                        <td className="px-3 py-2.5 text-center">
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              onClick={() => {
                                setPreviewDN(dn);
                                setShowPreview(true);
                              }}
                              className="p-1 text-slate-600 hover:bg-slate-100 rounded"
                              title="Xem trước (View)"
                            >
                              <Eye className="w-4 h-4" />
                            </button>
                            {canEdit && (<button
                              onClick={() => handleEditDN(dn)}
                              className="p-1 text-amber-600 hover:bg-amber-50 rounded"
                              title="Chỉnh sửa (Edit)"
                            >
                              <Pencil className="w-4 h-4" />
                            </button>)}
                            <button
                              onClick={() =>
                                handleExportExcel({
                                  dnNumber: dn.dn_number,
                                  invoiceNo: dn.invoice_no,
                                  consignee: dn.consignee || '',
                                  address: dn.address || '',
                                  country: dn.country || '',
                                  style: dn.style || '',
                                  buyerItem: dn.buyer_item_number || '',
                                  deliveryDate: dn.delivery_date,
                                  deliveredBy: dn.delivered_by || '',
      contTruckNo: dn.cont_truck_no || '',
                                  seal1: dn.seal_1 || '',
                                  seal2: dn.seal_2 || '',
                                  items: (dn.items || []).map((x) => ({
                                    fpo: x.fpo,
                                    po_number: x.po_number || '',
                                    color: x.color || '',
                                    sizes: x.sizes_json || {},
                                    quantity_prs: x.quantity_prs || 0,
                                    ctns: x.ctns || 0,
                                  })),
                                })
                              }
                              className="p-1 text-blue-600 hover:bg-blue-50 rounded"
                              title="Tải lại Excel"
                            >
                              <Download className="w-4 h-4" />
                            </button>
                            {canDelete && (<button
                              onClick={() => handleDeleteDN(dn)}
                              className="p-1 text-rose-600 hover:bg-rose-50 rounded"
                              title="Xoá phiếu"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>)}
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
      ) : (
        /* Tab {isVi ? 'Theo dõi xuất hàng ASP' : 'ASP Shipment Tracking'} */
        <div className="flex-1 min-h-0 flex flex-col gap-4">
          {/* Dynamic Customer Tabs */}
          <div className="flex flex-wrap items-center justify-between gap-2 mb-4">
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => {
                  setTrackingGroup('ASP');
                  setAspStatusFilter('all');
                }}
                className={`px-4 py-1.5 rounded-lg text-xs font-semibold border transition ${
                  trackingGroup === 'ASP'
                    ? 'bg-blue-600 text-white border-blue-600 shadow-xs'
                    : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                }`}
              >
                ASP
              </button>

              {customCustomers.length === 0 ? (
                <button
                  type="button"
                  onClick={() => {
                    setTrackingGroup('OTHER');
                    setAspStatusFilter('all');
                  }}
                  className={`px-4 py-1.5 rounded-lg text-xs font-semibold border transition ${
                    trackingGroup === 'OTHER'
                      ? 'bg-blue-600 text-white border-blue-600 shadow-xs'
                      : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  Other customer
                </button>
              ) : (
                customCustomers.map((c) => (
                  <div
                    key={c.id}
                    className={`inline-flex items-center rounded-lg border transition overflow-hidden ${
                      trackingGroup === c.code
                        ? 'bg-blue-600 text-white border-blue-600 shadow-xs'
                        : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <button
                      type="button"
                      onClick={() => {
                        setTrackingGroup(c.code);
                        setAspStatusFilter('all');
                      }}
                      title={c.name}
                      className="px-3.5 py-1.5 text-xs font-semibold"
                    >
                      {c.code}
                    </button>
                    {isAdmin && (
                      <div className={`flex items-center gap-0.5 pr-1.5 pl-0.5 border-l ${
                        trackingGroup === c.code ? 'border-blue-400/50' : 'border-slate-200'
                      }`}>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            openEditCustomerModal(c);
                          }}
                          title={isVi ? 'Sửa khách hàng' : 'Edit customer'}
                          className={`p-1 rounded text-[11px] leading-none transition ${
                            trackingGroup === c.code
                              ? 'text-blue-100 hover:text-white hover:bg-blue-700'
                              : 'text-slate-400 hover:text-blue-600 hover:bg-blue-50'
                          }`}
                        >
                          &#9998;
                        </button>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            handleDeleteTrackingCustomer(c);
                          }}
                          title={isVi ? 'Xóa khách hàng' : 'Delete customer'}
                          className={`p-1 rounded text-[11px] leading-none transition ${
                            trackingGroup === c.code
                              ? 'text-blue-100 hover:text-red-200 hover:bg-blue-700'
                              : 'text-slate-400 hover:text-red-600 hover:bg-red-50'
                          }`}
                        >
                          &#10005;
                        </button>
                      </div>
                    )}
                  </div>
                ))
              )}
            </div>

            {isAdmin && (
              <button
                type="button"
                onClick={openAddCustomerModal}
                className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg text-xs font-normal not-italic border border-dashed border-blue-400 text-blue-600 bg-blue-50/50 hover:bg-blue-50 transition"
              >
                <Plus className="w-3.5 h-3.5" />
                {isVi ? 'Thêm khách hàng' : 'Add Customer'}
              </button>
            )}
          </div>

          {/* KPI Cards */}
          <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
            <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex items-start gap-3">
              <div className="p-2.5 rounded-lg bg-slate-100 text-slate-700">
                <Package className="w-5 h-5" />
              </div>
              <div>
                <div className="text-xs font-medium text-slate-500">{isVi ? 'Tổng SL đơn (lấy từ SS)' : 'Total Order Qty (from SS)'}</div>
                <div className="text-2xl font-bold text-slate-900 mt-0.5">
                  {aspKpi.totalOrder.toLocaleString()} <span className="text-sm font-medium text-slate-500">PRS</span>
                </div>
                <div className="text-[11px] text-slate-400 mt-0.5">{aspKpi.countAll} FPO khách hàng {activeGroupLabel}</div>
              </div>
            </div>

            <div className="bg-white rounded-2xl border border-slate-200 p-4 flex items-start gap-3 shadow-xs">
              <div className="w-10 h-10 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center shrink-0 text-xs font-bold">
                B/S
              </div>
              <div className="min-w-0 flex-1">
                <div className="text-xs font-medium text-slate-500">Bulk / Sample</div>
                <div className="text-sm font-bold text-slate-900 mt-1 space-y-0.5">
                  <div>
                    Bulk: <span className="text-indigo-700">{aspKpi.bulkOrder.toLocaleString()}</span>{' '}
                    <span className="text-[11px] font-normal text-slate-500">PRS ({aspKpi.bulkCount} FPO)</span>
                  </div>
                  <div>
                    Sample: <span className="text-amber-600">{aspKpi.sampleOrder.toLocaleString()}</span>{' '}
                    <span className="text-[11px] font-normal text-slate-500">PRS ({aspKpi.sampleCount} FPO)</span>
                  </div>
                </div>
              </div>
            </div>

            <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex items-start gap-3">
              <div className="p-2.5 rounded-lg bg-emerald-50 text-emerald-600">
                <Truck className="w-5 h-5" />
              </div>
              <div>
                <div className="text-xs font-medium text-slate-500">{isVi ? 'Đã xuất' : 'Shipped'}</div>
                <div className="text-2xl font-bold text-emerald-700 mt-0.5 flex items-center gap-2">
                  <span>{aspKpi.totalShipped.toLocaleString()}</span>
                  <span className="text-xs font-semibold px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700">
                    {aspKpi.pct}%
                  </span>
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">
                  Bulk: <span className="font-semibold text-emerald-700">{aspKpi.bulkShipped.toLocaleString()}</span> · Sample: <span className="font-semibold text-emerald-700">{aspKpi.sampleShipped.toLocaleString()}</span>
                </div>
              </div>
            </div>

            <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex items-start gap-3">
              <div className="p-2.5 rounded-lg bg-amber-50 text-amber-600">
                <RefreshCw className="w-5 h-5" />
              </div>
              <div>
                <div className="text-xs font-medium text-slate-500">{isVi ? 'Còn lại chưa xuất' : 'Remaining Qty'}</div>
                <div className="text-2xl font-bold text-slate-900 mt-0.5">
                  {aspKpi.totalRemaining.toLocaleString()}{' '}
                  <span className="text-sm font-medium text-slate-500">PRS</span>
                </div>
                <div className="text-[11px] text-slate-400 mt-0.5">{isVi ? 'Tổng SL (SS) − Đã xuất' : 'Total Order (SS) − Shipped'}</div>
              </div>
            </div>

          </div>

          {/* Filter Bar */}
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                <input
                  value={aspSearch}
                  onChange={(e) => setAspSearch(e.target.value)}
                  onPaste={(e) => {
                    const pasted = e.clipboardData.getData('text');
                    if (/[\n\r\t]/.test(pasted)) {
                      e.preventDefault();
                      const formatted = pasted
                        .split(/[\n\r\t,;]+/)
                        .map((s) => s.trim())
                        .filter(Boolean)
                        .join(', ');
                      setAspSearch(formatted);
                    }
                  }}
                  placeholder={isVi ? 'Tìm mọi cột hoặc dán DS (PO, FPO, Item...)' : 'Search any column or paste list (PO, FPO, Item...)'}
                  className="pl-9 pr-9 py-2 text-xs border border-slate-300 rounded-lg bg-white w-72 focus:ring-2 focus:ring-blue-500 focus:outline-none"
                />
                {aspSearch && (
                  <button
                    type="button"
                    onClick={() => setAspSearch('')}
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 z-10 w-5 h-5 flex items-center justify-center rounded-full bg-slate-200/80 text-slate-600 hover:bg-slate-300 hover:text-slate-900 font-bold text-sm leading-none transition-colors"
                    title={isVi ? 'Xóa tìm kiếm' : 'Clear search'}
                  >
                    ×
                  </button>
                )}
              </div>
              <div className="flex flex-wrap items-center gap-1.5 text-xs">
                {[
                  { key: 'all', label: isVi ? `Tất cả (${aspKpi.countAll})` : `All (${aspKpi.countAll})` },
                  { key: 'partial', label: isVi ? `Đang xuất dở (${aspKpi.countPartial})` : `Partial (${aspKpi.countPartial})` },
                  { key: 'unshipped', label: isVi ? `Chưa xuất (${aspKpi.countUnshipped})` : `Not yet (${aspKpi.countUnshipped})` },
                  { key: 'done', label: isVi ? `Hoàn tất (${aspKpi.countDone})` : `Completed (${aspKpi.countDone})` },
                ].map((b) => (
                  <button
                    key={b.key}
                    onClick={() => setAspStatusFilter(b.key as any)}
                    className={`px-3 py-1.5 rounded-full border font-medium transition ${
                      aspStatusFilter === b.key
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-100'
                    }`}
                  >
                    {b.label}
                  </button>
                ))}
              </div>
            </div>
            <button
              onClick={handleExportAspTracking}
              className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg bg-emerald-600 text-white hover:bg-emerald-700 text-xs font-normal not-italic"
            >
              <Download className="w-3.5 h-3.5" />
              {isVi ? 'Xuất file' : 'Export Excel'}
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs">
            <span className="font-medium text-slate-600 mr-1">Quick Filter Last DN Date:</span>
            <button
              type="button"
              onClick={() => setAspDateFilter('ALL')}
              className={`px-2.5 h-7 rounded-full border text-xs font-medium cursor-pointer transition-colors ${
                aspDateFilter === 'ALL'
                  ? 'bg-slate-900 border-slate-900 text-white'
                  : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
              }`}
            >
              All ({aspTrackingRows.length})
            </button>
            {aspQuickDates.map((d) => {
              const cnt = aspTrackingRows.filter((r: any) => getLastDnIso(r) === d.key).length;
              const active = aspDateFilter === d.key;
              return (
                <button
                  key={d.key}
                  type="button"
                  onClick={() => setAspDateFilter(d.key)}
                  className={`px-2.5 h-7 rounded-full border text-xs font-medium cursor-pointer transition-colors ${
                    active
                      ? 'bg-slate-900 border-slate-900 text-white'
                      : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  {d.label} ({cnt})
                </button>
              );
            })}
            <div className="ml-auto flex flex-wrap items-center gap-3 text-xs text-slate-600 pl-2 border-l border-slate-200">
              <span>PO: <strong className="text-slate-900">{filteredAspRows.length}</strong></span>
              <span>Order: <strong className="text-slate-900">{filteredAspTotals.order.toLocaleString('en-US')}</strong></span>
              <span>Shipped: <strong className="text-emerald-700">{filteredAspTotals.shipped.toLocaleString('en-US')}</strong></span>
              <span>Balance: <strong className="text-amber-700">{filteredAspTotals.balance.toLocaleString('en-US')}</strong></span>
            </div>
          </div>

          {/* Bảng theo dõi ASP */}
          <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden flex-1 min-h-0 flex flex-col">
            <div className="flex-1 overflow-auto print:overflow-visible">
              <table ref={aspTableRef} className="w-full text-xs text-left select-none">
                <thead className="bg-slate-900 text-white uppercase text-[11px] whitespace-nowrap sticky top-0 z-10">
                  <tr>
                    <th className="px-2.5 py-2.5 w-9 text-center">
                      <input
                        type="checkbox"
                        checked={filteredAspRows.length > 0 && filteredAspRows.every((r) => selectedAspFpos.has(r.fpo))}
                        onChange={(e) => {
                          if (e.target.checked) {
                            setSelectedAspFpos(new Set(filteredAspRows.map((r) => r.fpo)));
                          } else {
                            setSelectedAspFpos(new Set());
                          }
                        }}
                        className="w-3.5 h-3.5 rounded border-slate-400 text-blue-600 focus:ring-blue-500 cursor-pointer"
                        title={isVi ? 'Chọn tất cả' : 'Select all'}
                      />
                    </th>
                    <th className="px-2 py-2.5 w-7"></th>
                    <th data-asp-r={-1} data-asp-c={0} onMouseDown={() => { setAspSelStart({ r: -1, c: 0 }); setAspSelEnd({ r: -1, c: 0 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 0 }); }} className={`px-2.5 py-2.5 cursor-cell ${isAspCellSelected(-1, 0) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Factory PO</th>
                    <th data-asp-r={-1} data-asp-c={1} onMouseDown={() => { setAspSelStart({ r: -1, c: 1 }); setAspSelEnd({ r: -1, c: 1 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 1 }); }} className={`px-2.5 py-2.5 cursor-cell ${isAspCellSelected(-1, 1) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>PO Number</th>
                    <th data-asp-r={-1} data-asp-c={2} onMouseDown={() => { setAspSelStart({ r: -1, c: 2 }); setAspSelEnd({ r: -1, c: 2 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 2 }); }} className={`px-2.5 py-2.5 text-center cursor-cell ${isAspCellSelected(-1, 2) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>PO Category</th>
                    <th data-asp-r={-1} data-asp-c={3} onMouseDown={() => { setAspSelStart({ r: -1, c: 3 }); setAspSelEnd({ r: -1, c: 3 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 3 }); }} className={`px-2.5 py-2.5 cursor-cell ${isAspCellSelected(-1, 3) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Buyer Item</th>
                    <th data-asp-r={-1} data-asp-c={4} onMouseDown={() => { setAspSelStart({ r: -1, c: 4 }); setAspSelEnd({ r: -1, c: 4 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 4 }); }} className={`px-2.5 py-2.5 cursor-cell ${isAspCellSelected(-1, 4) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Color Description</th>
                    <th data-asp-r={-1} data-asp-c={5} onMouseDown={() => { setAspSelStart({ r: -1, c: 5 }); setAspSelEnd({ r: -1, c: 5 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 5 }); }} className={`px-2.5 py-2.5 cursor-cell ${isAspCellSelected(-1, 5) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Style Description</th>
                    <th data-asp-r={-1} data-asp-c={6} onMouseDown={() => { setAspSelStart({ r: -1, c: 6 }); setAspSelEnd({ r: -1, c: 6 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 6 }); }} className={`px-2.5 py-2.5 text-center cursor-cell ${isAspCellSelected(-1, 6) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Gender</th>
                    <th data-asp-r={-1} data-asp-c={7} onMouseDown={() => { setAspSelStart({ r: -1, c: 7 }); setAspSelEnd({ r: -1, c: 7 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 7 }); }} className={`px-2.5 py-2.5 text-right cursor-cell ${isAspCellSelected(-1, 7) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Order Qty</th>
                    <th data-asp-r={-1} data-asp-c={8} onMouseDown={() => { setAspSelStart({ r: -1, c: 8 }); setAspSelEnd({ r: -1, c: 8 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 8 }); }} className={`px-2.5 py-2.5 text-right cursor-cell ${isAspCellSelected(-1, 8) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Shipped</th>
                    <th data-asp-r={-1} data-asp-c={9} onMouseDown={() => { setAspSelStart({ r: -1, c: 9 }); setAspSelEnd({ r: -1, c: 9 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 9 }); }} className={`px-2.5 py-2.5 text-right cursor-cell ${isAspCellSelected(-1, 9) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Balance</th>
                    <th className="px-2 py-2.5 text-center">Batches</th>
                    <th data-asp-r={-1} data-asp-c={11} onMouseDown={() => { setAspSelStart({ r: -1, c: 11 }); setAspSelEnd({ r: -1, c: 11 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 11 }); }} className={`px-2.5 py-2.5 text-center cursor-cell ${isAspCellSelected(-1, 11) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Ship Date</th>
                    <th data-asp-r={-1} data-asp-c={12} onMouseDown={() => { setAspSelStart({ r: -1, c: 12 }); setAspSelEnd({ r: -1, c: 12 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 12 }); }} className={`px-2.5 py-2.5 text-center cursor-cell ${isAspCellSelected(-1, 12) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Last DN Date</th>
                    <th data-asp-r={-1} data-asp-c={13} onMouseDown={() => { setAspSelStart({ r: -1, c: 13 }); setAspSelEnd({ r: -1, c: 13 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 13 }); }} className={`px-2.5 py-2.5 cursor-cell ${isAspCellSelected(-1, 13) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>DN No.</th>
                    <th data-asp-r={-1} data-asp-c={14} onMouseDown={() => { setAspSelStart({ r: -1, c: 14 }); setAspSelEnd({ r: -1, c: 14 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: -1, c: 14 }); }} className={`px-2.5 py-2.5 text-center cursor-cell ${isAspCellSelected(-1, 14) ? 'bg-blue-700 ring-1 ring-inset ring-blue-300' : ''}`}>Status</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {filteredAspRows.length === 0 ? (
                    <tr>
                      <td colSpan={17} className="py-10 text-center text-slate-400">
                        No matching {activeGroupLabel} orders found.
                      </td>
                    </tr>
                  ) : (
                    filteredAspRows.map((row, rowIdx) => {
                      const isExp = !!expandedFpos[row.fpo];
                      return (
                        <React.Fragment key={row.fpo}>
                          <tr
                            className={`hover:bg-slate-50 ${selectedAspFpos.has(row.fpo) ? 'bg-blue-50/50' : ''}`}
                          >
                            <td className="px-2.5 py-2 text-center">
                              <input
                                type="checkbox"
                                checked={selectedAspFpos.has(row.fpo)}
                                onChange={(e) => {
                                  setSelectedAspFpos((prev) => {
                                    const next = new Set(prev);
                                    if (e.target.checked) next.add(row.fpo);
                                    else next.delete(row.fpo);
                                    return next;
                                  });
                                }}
                                className="w-3.5 h-3.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500 cursor-pointer"
                              />
                            </td>
                            <td className="px-2 py-2 text-slate-400">
                              <button
                                type="button"
                                onClick={() =>
                                  setExpandedFpos((prev) => ({ ...prev, [row.fpo]: !prev[row.fpo] }))
                                }
                                className="p-0.5 rounded hover:bg-slate-200/70"
                                title={isExp ? (isVi ? 'Thu gọn' : 'Collapse') : (isVi ? 'Xem lịch sử DN' : 'View DN history')}
                              >
                                {isExp ? (
                                  <ChevronDown className="w-4 h-4 text-blue-600" />
                                ) : (
                                  <ChevronRight className="w-4 h-4" />
                                )}
                              </button>
                            </td>
                            <td data-asp-r={rowIdx} data-asp-c={0} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 0 }); setAspSelEnd({ r: rowIdx, c: 0 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 0 }); }} className={`${isAspCellSelected(rowIdx, 0) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 font-semibold text-blue-700 whitespace-nowrap`}>{row.fpo}</td>
                            <td data-asp-r={rowIdx} data-asp-c={1} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 1 }); setAspSelEnd({ r: rowIdx, c: 1 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 1 }); }} className={`${isAspCellSelected(rowIdx, 1) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 whitespace-nowrap`}>{row.po_number || '—'}</td>
                            <td data-asp-r={rowIdx} data-asp-c={2} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 2 }); setAspSelEnd({ r: rowIdx, c: 2 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 2 }); }} className={`${isAspCellSelected(rowIdx, 2) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 text-center whitespace-nowrap`}>{row.po_category || '—'}</td>
                            <td data-asp-r={rowIdx} data-asp-c={3} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 3 }); setAspSelEnd({ r: rowIdx, c: 3 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 3 }); }} className={`${isAspCellSelected(rowIdx, 3) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 whitespace-nowrap`}>{row.buyer_item_number || '—'}</td>
                            <td data-asp-r={rowIdx} data-asp-c={4} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 4 }); setAspSelEnd({ r: rowIdx, c: 4 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 4 }); }} className={`${isAspCellSelected(rowIdx, 4) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 whitespace-nowrap`}>{row.color_desc || '—'}</td>
                            <td data-asp-r={rowIdx} data-asp-c={5} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 5 }); setAspSelEnd({ r: rowIdx, c: 5 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 5 }); }} className={`${isAspCellSelected(rowIdx, 5) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 whitespace-nowrap`}>{row.style_desc || '—'}</td>
                            <td data-asp-r={rowIdx} data-asp-c={6} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 6 }); setAspSelEnd({ r: rowIdx, c: 6 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 6 }); }} className={`${isAspCellSelected(rowIdx, 6) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 text-center whitespace-nowrap`}>{row.gender || '—'}</td>
                            <td data-asp-r={rowIdx} data-asp-c={7} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 7 }); setAspSelEnd({ r: rowIdx, c: 7 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 7 }); }} className={`${isAspCellSelected(rowIdx, 7) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 text-right font-semibold tabular-nums whitespace-nowrap`}>
                              {row.ss_qty.toLocaleString()}
                            </td>
                            <td data-asp-r={rowIdx} data-asp-c={8} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 8 }); setAspSelEnd({ r: rowIdx, c: 8 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 8 }); }} className={`${isAspCellSelected(rowIdx, 8) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 text-right font-semibold text-emerald-700 tabular-nums whitespace-nowrap`}>
                              {row.shipped_qty.toLocaleString()}
                            </td>
                            <td
                              data-asp-r={rowIdx} data-asp-c={9} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 9 }); setAspSelEnd({ r: rowIdx, c: 9 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 9 }); }} className={`px-2.5 py-2 text-right font-bold tabular-nums whitespace-nowrap ${isAspCellSelected(rowIdx, 9) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''} ${
                                row.remaining_qty < 0
                                  ? 'text-rose-600'
                                  : row.remaining_qty === 0
                                  ? 'text-slate-400'
                                  : 'text-slate-900'
                              }`}
                            >
                              {row.remaining_qty.toLocaleString()}
                            </td>
                            <td data-asp-r={rowIdx} data-asp-c={10} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 10 }); setAspSelEnd({ r: rowIdx, c: 10 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 10 }); }} className={`${isAspCellSelected(rowIdx, 10) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 text-center tabular-nums`}>{row.history.length}</td>
                            <td data-asp-r={rowIdx} data-asp-c={11} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 11 }); setAspSelEnd({ r: rowIdx, c: 11 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 11 }); }} className={`${isAspCellSelected(rowIdx, 11) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 text-center text-slate-600 whitespace-nowrap`}>{row.ship_date ? formatDateDisplay(row.ship_date) : '—'}</td>
                            <td data-asp-r={rowIdx} data-asp-c={12} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 12 }); setAspSelEnd({ r: rowIdx, c: 12 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 12 }); }} className={`${isAspCellSelected(rowIdx, 12) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 text-center text-slate-600 whitespace-nowrap`}>{row.history.length > 0 ? formatDateDisplay(row.history.map((h) => h.delivery_date).sort().slice(-1)[0]) : '—'}</td>
                            <td data-asp-r={rowIdx} data-asp-c={13} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 13 }); setAspSelEnd({ r: rowIdx, c: 13 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 13 }); }} className={`${isAspCellSelected(rowIdx, 13) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 font-medium text-slate-700 whitespace-nowrap`}>
                              {row.history.length === 0 ? '—' : (
                                <div className="flex flex-wrap gap-1.5">
                                  {Array.from(new Set(row.history.map((h) => h.dn_number))).map((dnNo) => (
                                    <button
                                      key={dnNo}
                                      type="button"
                                      onClick={(e) => {
                                        e.stopPropagation();
                                        const found = savedDNs.find((d) => d.dn_number === dnNo);
                                        if (found) {
                                          setPreviewDN(found);
                                          setShowPreview(true);
                                        }
                                      }}
                                      className="text-blue-700 hover:underline font-semibold"
                                    >
                                      {dnNo}
                                    </button>
                                  ))}
                                </div>
                              )}
                            </td>
                            <td data-asp-r={rowIdx} data-asp-c={14} onMouseDown={(e) => { if ((e.target as HTMLElement).closest('button,input,a')) return; setAspSelStart({ r: rowIdx, c: 14 }); setAspSelEnd({ r: rowIdx, c: 14 }); setIsAspDragging(true); }} onMouseEnter={() => { if (isAspDragging) setAspSelEnd({ r: rowIdx, c: 14 }); }} className={`${isAspCellSelected(rowIdx, 14) ? 'bg-blue-100/80 ring-1 ring-inset ring-blue-400 ' : ''}px-2.5 py-2 text-center whitespace-nowrap`}>
                              {row.status === 'done' && (
                                <span className="px-2.5 py-0.5 rounded-full bg-emerald-100 text-emerald-800 font-semibold text-[11px]">
                                  Completed
                                </span>
                              )}
                              {row.status === 'partial' && (
                                <span className="px-2.5 py-0.5 rounded-full bg-amber-100 text-amber-800 font-semibold text-[11px]">
                                  Partial
                                </span>
                              )}
                              {row.status === 'unshipped' && (
                                <span className="px-2.5 py-0.5 rounded-full bg-slate-100 text-slate-600 font-semibold text-[11px]">
                                  Not yet
                                </span>
                              )}
                            </td>
                          </tr>
                          {isExp && (
                            <tr className="bg-slate-50/70">
                              <td colSpan={17} className="px-10 py-3">
                                {row.history.length === 0 ? (
                                  <div className="text-slate-400 italic">
                                    Chưa có đợt giao hàng nào cho FPO này.
                                  </div>
                                ) : (
                                  <div className="border border-slate-200 rounded-lg bg-white overflow-hidden">
                                    <table className="w-full text-xs">
                                      <thead className="bg-slate-100 text-slate-600">
                                        <tr>
                                          <th className="px-3 py-2 text-left">Mã phiếu DN</th>
                                          <th className="px-3 py-2 text-left">{isVi ? 'Ngày xuất' : 'Ship Date'}</th>
                                          <th className="px-3 py-2 text-left">Số Invoice</th>
                                          <th className="px-3 py-2 text-right">SL xuất thực tế</th>
                                          <th className="px-3 py-2 text-right">Số CTNS</th>
                                        </tr>
                                      </thead>
                                      <tbody className="divide-y divide-slate-100">
                                        {row.history.map((h, i) => (
                                          <tr key={i}>
                                            <td className="px-3 py-2 font-medium text-blue-700">
                                          <button
                                            type="button"
                                            onClick={(e) => {
                                              e.stopPropagation();
                                              const found = savedDNs.find((d) => d.dn_number === h.dn_number);
                                              if (found) {
                                                setPreviewDN(found);
                                                setShowPreview(true);
                                              }
                                            }}
                                            className="hover:underline font-semibold"
                                          >
                                            {h.dn_number}
                                          </button>
                                        </td>
                                            <td className="px-3 py-2">{formatDateDisplay(h.delivery_date)}</td>
                                            <td className="px-3 py-2">{h.invoice_no}</td>
                                            <td className="px-3 py-2 text-right font-semibold">
                                              {h.qty.toLocaleString()} PRS
                                            </td>
                                            <td className="px-3 py-2 text-right">{h.ctns.toLocaleString()} ctns</td>
                                          </tr>
                                        ))}
                                      </tbody>
                                    </table>
                                  </div>
                                )}
                              </td>
                            </tr>
                          )}
                        </React.Fragment>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}
              {/* Modal {isVi ? 'Xem trước' : 'Preview'} Delivery Note chuẩn A4 ngang */}
      {showPreview && (() => {
        const pvInvoice = previewDN ? previewDN.invoice_no : invoiceNo;
        const pvConsignee = previewDN ? (previewDN.consignee || '') : consignee;
        const pvAddress = previewDN ? (previewDN.address || '') : address;
        const pvCountry = previewDN ? (previewDN.country || '') : country;
        const pvStyle = previewDN ? (previewDN.style || '') : style;
        const pvBuyerItem = previewDN ? (previewDN.buyer_item_number || '') : buyerItem;
        const pvDate = previewDN ? previewDN.delivery_date : deliveryDate;
        const pvDeliveredBy = previewDN ? (previewDN.delivered_by || '') : deliveredBy;
  const pvCont = previewDN ? (previewDN.cont_truck_no || '') : contTruckNo;
        const pvSeal1 = previewDN ? (previewDN.seal_1 || '') : seal1;
        const pvSeal2 = previewDN ? (previewDN.seal_2 || '') : seal2;
  const pvNote = previewDN ? (previewDN.note || '') : note;
        const pvItems: DNLineItem[] = previewDN
          ? (previewDN.items || []).map((x) => ({
              fpo: x.fpo,
              po_number: x.po_number || '',
              color: x.color || '',
              sizes: x.sizes_json || {},
              quantity_prs: Number(x.quantity_prs) || 0,
              ctns: Number(x.ctns) || 0,
            }))
          : items;
        const pvTotalQty = pvItems.reduce((a, b) => a + (Number(b.quantity_prs) || 0), 0);
        const pvTotalCtns = pvItems.reduce((a, b) => a + (Number(b.ctns) || 0), 0);
        const isPreviewDraft = !previewDN || previewDN.status !== 'Issued' || Boolean(previewDN.dn_number?.startsWith('DRAFT-'));
        return (
        <div className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-3 md:p-6 overflow-auto print:static print:inset-auto print:bg-white print:p-0 print:block print:overflow-visible">
          <div className="bg-white rounded-xl shadow-2xl w-full max-w-[1200px] max-h-[92vh] flex flex-col overflow-hidden print:shadow-none print:rounded-none print:max-w-none print:max-h-none print:overflow-visible">
            <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between bg-slate-50 print:hidden">
              <div className="flex items-center gap-2">
                <Eye className="w-4 h-4 text-blue-600" />
                <span className="font-bold text-sm text-slate-900">
                  {isVi ? 'Xem trước' : 'Preview'} {isVi ? 'Phiếu giao hàng (A4 ngang)' : 'Delivery Note (A4 Landscape)'} — {previewDN ? `${previewDN.dn_number} (${pvInvoice})` : (pvInvoice || (isVi ? 'Chưa có số Invoice' : 'No Invoice No.'))}
                </span>
              </div>
              <div className="flex items-center gap-2">
                <button
                  onClick={() => handleExportExcel({ dnNumber: previewDN?.dn_number, invoiceNo: pvInvoice, consignee: pvConsignee, address: pvAddress, country: pvCountry, style: pvStyle, buyerItem: pvBuyerItem, deliveryDate: pvDate, deliveredBy: pvDeliveredBy, contTruckNo: pvCont, seal1: pvSeal1, seal2: pvSeal2, note: pvNote, items: pvItems })}
                  className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg bg-blue-600 text-white text-xs font-semibold hover:bg-blue-700"
                >
                  <Download className="w-3.5 h-3.5" /> {isVi ? 'Tải Excel' : 'Download Excel'}
                </button>
                <button
                  onClick={async () => {
                    const el = document.querySelector('.dn-print-area') as HTMLElement | null;
                    if (!el) return;
                    const [{ default: html2canvas }, { jsPDF }] = await Promise.all([
                      import('html2canvas-pro'),
                      import('jspdf'),
                    ]);
                    const canvas = await html2canvas(el, {
                      scale: 2,
                      useCORS: true,
                      backgroundColor: '#ffffff',
                    });
                    const imgData = canvas.toDataURL('image/png');
                    const pdf = new jsPDF({
                      orientation: 'landscape',
                      unit: 'mm',
                      format: 'a4',
                    });
                    const pageW = pdf.internal.pageSize.getWidth();
                    const pageH = pdf.internal.pageSize.getHeight();
                    const margin = 6;
                    const maxW = pageW - margin * 2;
                    const maxH = pageH - margin * 2;
                    const ratio = Math.min(maxW / canvas.width, maxH / canvas.height);
                    const imgW = canvas.width * ratio;
                    const imgH = canvas.height * ratio;
                    pdf.addImage(imgData, 'PNG', margin, margin, imgW, imgH);
                    const fileName = `DN_${previewDN?.dn_number || pvInvoice || 'DeliveryNote'}.pdf`;
                    pdf.save(fileName);
                  }}
                  className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg border border-rose-200 bg-rose-50 text-rose-700 text-xs font-semibold hover:bg-rose-100"
                >
                  <Download className="w-3.5 h-3.5" /> {isVi ? 'Tải PDF' : 'Download PDF'}
                </button>
                <button
                  onClick={() => {
                    const el = document.querySelector('.dn-print-area');
                    if (!el) { window.print(); return; }
                    const w = window.open('', '_blank', 'width=1200,height=800');
                    if (!w) { window.print(); return; }
                    const styles = Array.from(document.querySelectorAll('link[rel="stylesheet"], style'))
                      .map((n) => n.outerHTML)
                      .join('\n');
                    w.document.open();
                    w.document.write(`<!doctype html><html><head><title>Delivery Note</title>${styles}<style>
                      @page { size: A4 landscape; margin: 6mm; }
                      body { background: #fff !important; margin: 0 !important; padding: 4mm !important; }
                      .dn-print-area { width: 100% !important; max-width: none !important; overflow: visible !important; padding: 0 !important; }
                      table { width: 100% !important; border-collapse: collapse !important; font-size: 9px !important; }
                      th, td { padding: 2px 3px !important; }
                    </style></head><body>${el.outerHTML}</body></html>`);
                    w.document.close();
                    w.focus();
                    setTimeout(() => { w.print(); }, 400);
                  }}
                  className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-semibold hover:bg-slate-100"
                >
                  <Printer className="w-3.5 h-3.5" /> {isVi ? 'In' : 'Print'}
                </button>
                <button
                  onClick={() => { setShowPreview(false); setPreviewDN(null); }}
                  className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-200"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="dn-print-area relative p-6 overflow-auto bg-white text-slate-900">
              {isPreviewDraft && (
                <div className="pointer-events-none select-none fixed sm:absolute inset-0 flex items-center justify-center z-0 overflow-hidden">
                  <span className="-rotate-25 text-[88px] font-black tracking-[0.22em] text-rose-500/15 uppercase whitespace-nowrap">
                    DRAFT
                  </span>
                </div>
              )}
              <div className="text-center mb-4">
                <div className="text-base font-bold uppercase">WHISTLING SCIF (VIET NAM) CO., LTD</div>
                <div className="text-[11px] text-slate-600">
                  Lot B-5B5-CN, My Phuoc 3 Industrial Park, Thoi Hoa Ward, Ho Chi Minh City, Vietnam
                </div>
                <div className="text-xl font-bold mt-2 tracking-wide">{isVi ? "PHIẾU GIAO HÀNG" : "DELIVERY NOTE"}</div>
              </div>

              <div className="grid grid-cols-2 gap-4 text-xs mb-4">
                <div className="space-y-1">
                  <div><span className="font-bold inline-block w-28">{isVi ? 'Người nhận:' : 'Consignee:'}</span> <span className="font-semibold">{pvConsignee || '—'}</span></div>
                  <div><span className="font-bold inline-block w-28">{isVi ? 'Địa chỉ:' : 'Address:'}</span> <span>{pvAddress || ''}</span></div>
                  <div><span className="font-bold inline-block w-28">{isVi ? 'Quốc gia:' : 'Country:'}</span> <span>{pvCountry || '—'}</span></div>
                  <div><span className="font-bold inline-block w-28">{isVi ? 'Mã hàng (Style):' : 'Style:'}</span> <span>{pvStyle || '—'}</span></div>
                  <div><span className="font-bold inline-block w-28">{isVi ? 'Mã khách hàng:' : 'Buyer Item:'}</span> <span>{pvBuyerItem || '—'}</span></div>
                </div>
                <div className="flex justify-end">
                  <div className="grid grid-cols-[auto_minmax(115px,auto)] gap-x-3 gap-y-1 items-baseline">
                    <span className="font-bold text-right">{isVi ? 'Số hóa đơn:' : 'Invoice no.:'}</span>
                    <span className="font-semibold text-left">{pvInvoice || '—'}</span>
                    <span className="font-bold text-right">{isVi ? 'Ngày giao hàng:' : 'Delivery date:'}</span>
                    <span className="text-left">{formatDateDisplay(pvDate)}</span>
                    <span className="font-bold text-right">{isVi ? 'Số DN:' : 'DN No.:'}</span>
                    <span className="font-semibold text-blue-700 text-left">{(previewDN && previewDN.status === 'Issued' && !previewDN.dn_number?.startsWith('DRAFT-')) ? previewDN.dn_number : '\u00A0'}</span>
                  </div>
                </div>
              </div>

              <div className="overflow-x-auto print:overflow-visible">
                <table className="w-full text-[10px] border-collapse border border-slate-700">
                  <thead className="bg-slate-200">
                    <tr>
                      <th rowSpan={3} className="border border-slate-700 px-1.5 py-1">Factory PO Number</th>
                      <th rowSpan={3} className="border border-slate-700 px-1.5 py-1">Customer PO No.</th>
                      <th rowSpan={3} className="border border-slate-700 px-1.5 py-1">Color</th>
                      <th className="border border-slate-700 px-1 py-0.5">UK</th>
                      {SIZE_COLUMNS.map((sc) => (
                        <th key={sc.uk} className="border border-slate-700 px-1 py-0.5 whitespace-nowrap">{sc.uk}</th>
                      ))}
                      <th rowSpan={3} className="border border-slate-700 px-1.5 py-1">Total quantity</th>
                      <th rowSpan={3} className="border border-slate-700 px-1.5 py-1">Number of carton</th>
                    </tr>
                    <tr>
                      <th rowSpan={2} className="border border-slate-700 px-1 py-0.5">US</th>
                      {SIZE_COLUMNS.map((sc) => (
                        <th key={`pm-${sc.uk}`} className="border border-slate-700 px-1 py-0.5 whitespace-nowrap">{sc.usM}</th>
                      ))}
                    </tr>
                    <tr>
                      {SIZE_COLUMNS.map((sc) => (
                        <th key={`pw-${sc.uk}`} className="border border-slate-700 px-1 py-0.5 whitespace-nowrap">{sc.usW}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {pvItems.map((it, idx) => (
                      <tr key={idx}>
                        <td className="border border-slate-700 px-1.5 py-1 font-medium whitespace-nowrap">{it.fpo}</td>
                        <td className="border border-slate-700 px-1.5 py-1 whitespace-nowrap">{it.po_number}</td>
                        <td className="border border-slate-700 px-1.5 py-1 whitespace-nowrap">{it.color}</td>
                        <td className="border border-slate-700 px-1 py-1 text-center text-slate-400"></td>
                        {SIZE_COLUMNS.map((sc) => (
                          <td key={sc.uk} className="border border-slate-700 px-1 py-1 text-center">
                            {it.sizes[sc.uk] ? it.sizes[sc.uk].toLocaleString() : ''}
                          </td>
                        ))}
                        <td className="border border-slate-700 px-1.5 py-1 text-center font-bold">
                          {it.quantity_prs.toLocaleString()}
                        </td>
                        <td className="border border-slate-700 px-1.5 py-1 text-center">
                          {it.ctns.toLocaleString()}
                        </td>
                      </tr>
                    ))}
                    <tr className="bg-slate-100 font-bold">
                      <td colSpan={4} className="border border-slate-700 px-2 py-1 text-center">TOTAL</td>
                      {SIZE_COLUMNS.map((sc) => {
                        const colSum = pvItems.reduce((a, b) => a + (Number(b.sizes[sc.uk]) || 0), 0);
                        return (
                          <td key={`pt-${sc.uk}`} className="border border-slate-700 px-1 py-1 text-center">
                            {colSum === 0 ? '-' : colSum.toLocaleString()}
                          </td>
                        );
                      })}
                      <td className="border border-slate-700 px-1.5 py-1 text-center">{pvTotalQty.toLocaleString()}</td>
                      <td className="border border-slate-700 px-1.5 py-1 text-center">{pvTotalCtns.toLocaleString()}</td>
                    </tr>
                  </tbody>
                </table>
              </div>

              <div className="grid grid-cols-2 gap-4 text-xs mt-5">
                <div className="space-y-1">
                  <div className="font-bold">DELIVERED BY{pvDeliveredBy ? `: ${pvDeliveredBy}` : ''}</div>
                  <div><span className="inline-block w-28">Cont/Truck No.</span> <b>{pvCont}</b></div>
                  <div><span className="inline-block w-28">{isVi ? 'SỐ KẸP CHÌ 1' : 'SEAL 1'}</span> <b>{pvSeal1}</b></div>
                  <div><span className="inline-block w-28">{isVi ? 'SỐ KẸP CHÌ 2' : 'SEAL 2'}</span> <b>{pvSeal2}</b></div>
              {pvNote && (
                <div className="mt-1 max-w-md whitespace-pre-wrap break-words text-[11px] text-slate-700">
                  <span className="font-semibold">NOTE:</span> {pvNote}
                </div>
              )}
                </div>
                <div className="space-y-1 text-right">
                  <div><span className="font-bold">TOTAL DELIVERY Q&apos;TY:</span> <b className="inline-block w-16">{pvTotalQty.toLocaleString()}</b> PRS</div>
                  <div><span className="font-bold">NUMBER OF CARTONS:</span> <b className="inline-block w-16">{pvTotalCtns.toLocaleString()}</b> CARTONS</div>
                </div>
              </div>

              <div className="max-w-3xl mx-auto grid grid-cols-5 gap-1 text-center text-[11px] font-bold mt-8 pb-8">
                <div>BUSINESS</div>
                <div>DRIVER</div>
                <div>FG WAREHOUSE</div>
                <div>SECURITY</div>
                <div>MANAGER</div>
              </div>
            </div>
          </div>
        </div>
      );})()}
      {showAddCustomerModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4">
          <div className="w-full max-w-md rounded-xl bg-white shadow-xl border border-slate-200 overflow-hidden">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50">
              <h3 className="text-sm font-bold text-slate-800">
                {editingCustomerId ? (isVi ? 'Sửa thông tin khách hàng' : 'Edit Tracking Customer') : (isVi ? 'Thêm khách hàng theo dõi mới' : 'Add Tracking Customer')}
              </h3>
              <button
                type="button"
                onClick={() => setShowAddCustomerModal(false)}
                className="text-slate-400 hover:text-slate-600 text-lg leading-none"
              >
                &times;
              </button>
            </div>
            <form onSubmit={handleAddTrackingCustomer} className="p-5 space-y-4">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  {isVi ? 'Mã khách hàng (hiện trên tab)' : 'Customer Code (tab label)'} <span className="text-red-500">*</span>
                </label>
                <input
                  type="text"
                  value={newCustCode}
                  onChange={(e) => setNewCustCode(e.target.value.toUpperCase())}
                  placeholder="VD: NIKE, ADIDAS..."
                  className="w-full px-3 h-7 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500 inline-flex items-center justify-center"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  {isVi ? 'Tên đầy đủ khách hàng' : 'Full Customer Name'} <span className="text-red-500">*</span>
                </label>
                <input
                  type="text"
                  value={newCustName}
                  onChange={(e) => setNewCustName(e.target.value)}
                  placeholder="VD: Nike Inc."
                  className="w-full px-3 h-7 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500 inline-flex items-center justify-center"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  {isVi ? 'Từ khóa nhận diện trong SS / DN (cách nhau dấu phẩy)' : 'Match Keywords (comma separated)'}
                </label>
                <input
                  type="text"
                  value={newCustKeywords}
                  onChange={(e) => setNewCustKeywords(e.target.value)}
                  placeholder="VD: NIKE, NK"
                  className="w-full px-3 h-7 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500 inline-flex items-center justify-center"
                />
                <p className="text-[11px] text-slate-400 mt-1">
                  {isVi ? 'Mặc định hệ thống luôn tự thêm Mã khách hàng vào danh sách từ khóa.' : 'Customer Code is automatically included as a keyword.'}
                </p>
              </div>
              <div className="flex items-center justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setShowAddCustomerModal(false)}
                  className="px-3.5 h-7 text-xs font-medium rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 inline-flex items-center justify-center"
                >
                  {isVi ? 'Hủy' : 'Cancel'}
                </button>
                <button
                  type="submit"
                  disabled={savingCustomer}
                  className="px-4 h-7 text-xs font-normal not-italic rounded-lg bg-blue-600 hover:bg-blue-700 text-white disabled:opacity-60 inline-flex items-center justify-center"
                >
                  {savingCustomer ? (isVi ? 'Đang lưu...' : 'Saving...') : editingCustomerId ? (isVi ? 'Cập nhật' : 'Update Customer') : (isVi ? 'Lưu khách hàng' : 'Save Customer')}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
      {deleteTarget && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
          <div className="w-full max-w-md rounded-xl bg-white p-6 shadow-2xl border border-red-200">
            <h3 className="text-lg font-bold text-red-600 mb-2">
              {isVi ? 'Xác nhận xóa khách hàng' : 'Confirm Delete Customer'}
            </h3>
            <p className="text-sm text-slate-600 mb-4">
              {isVi
                ? `Bạn sắp xóa khách hàng "${deleteTarget.code}" (${deleteTarget.name}). Vui lòng nhập mật khẩu Admin để xác nhận:`
                : `You are about to delete "${deleteTarget.code}" (${deleteTarget.name}). Enter your Admin password to confirm:`}
            </p>
            <input
              type="password"
              value={deletePwd}
              onChange={(e) => setDeletePwd(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') confirmDeleteTrackingCustomer();
              }}
              placeholder={isVi ? 'Nhập mật khẩu Admin...' : 'Enter Admin password...'}
              autoFocus
              className="w-full rounded-lg border border-slate-300 px-3 h-7 text-sm focus:border-red-500 focus:outline-none mb-2 inline-flex items-center justify-center"
            />
            {deleteErr && <p className="text-xs text-red-600 font-medium mb-3">{deleteErr}</p>}
            <div className="flex justify-end gap-2 mt-4">
              <button
                type="button"
                onClick={() => {
                  setDeleteTarget(null);
                  setDeletePwd('');
                  setDeleteErr('');
                }}
                disabled={deletingCust}
                className="rounded-lg border border-slate-300 px-4 h-7 text-sm font-medium text-slate-700 hover:bg-slate-50 inline-flex items-center justify-center"
              >
                {isVi ? 'Hủy' : 'Cancel'}
              </button>
              <button
                type="button"
                onClick={confirmDeleteTrackingCustomer}
                disabled={deletingCust}
                className="rounded-lg bg-red-600 px-4 h-7 text-sm font-normal not-italic text-white hover:bg-red-700 disabled:opacity-60 inline-flex items-center justify-center"
              >
                {deletingCust
                  ? (isVi ? 'Đang xác thực...' : 'Verifying...')
                  : (isVi ? 'Xác nhận xóa' : 'Confirm Delete')}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}