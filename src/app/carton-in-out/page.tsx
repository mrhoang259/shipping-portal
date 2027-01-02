'use client';

import React, { useState, useEffect, useMemo, useRef, useCallback } from 'react';
import { supabase } from '@/lib/supabase';
import * as XLSX from 'xlsx';
import QRCode from 'qrcode';
import JsBarcode from 'jsbarcode';

type CartonItem = {
  id: string;
  po_number: string;
  factory_po_number: string;
  buyer_item_number: string | null;
  color: string | null;
  carton_no: number;
  serial_number: string;
  us_size: string | null;
  size_breakdown: string | null;
  qty_pairs: number;
  nw_kg: number | null;
  gw_kg: number | null;
  dimensions_cm: string | null;
  style: string | null;
  gender: string | null;
  scan_out_status: string;
  scan_out_at: string | null;
  scan_out_count: number;
};

type ScanSession = {
  id: string;
  session_code: string;
  scan_type: string;
  po_number: string | null;
  factory_po_number: string | null;
  operator_name: string | null;
  notes: string | null;
  status: string;
  started_at: string;
  ended_at: string | null;
};

type ScanLog = {
  id: string;
  session_id: string | null;
  po_number: string | null;
  factory_po_number: string | null;
  serial_number: string;
  carton_no: number | null;
  result: string;
  reason: string | null;
  scanned_at: string;
};

function normHeader(v: unknown): string {
  return String(v ?? '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

function headerKey(v: unknown): string {
  switch (normHeader(v)) {
    case 'ponumber': case 'pono': case 'po': case 'customerponumber': case 'customerpono': case 'customerpo':
      return 'po';
    case 'factoryponumber': case 'factorypono': case 'factorypo':
      return 'factory';
    case 'buyeritemnumber': case 'buyeritemno': case 'buyeritem': case 'buyeritemcode': case 'itemnumber':
      return 'item';
    case 'color': case 'colour': case 'colorname': case 'colourname':
      return 'color';
    case 'firstcarton': case 'firstcartonno': case 'firstcartonnumber': case 'cartonfrom': case 'fromcarton': case 'startcarton':
      return 'first';
    case 'lastcarton': case 'lastcartonno': case 'lastcartonnumber': case 'cartonto': case 'tocarton': case 'endcarton':
      return 'last';
    case 'pairpercarton': case 'pairspercarton': case 'qtypercarton': case 'quantitypercarton': case 'quantitypairspercarton': case 'pairsperctn':
      return 'qty';
    case 'nwpercarton': case 'netweightpercarton': case 'netweightkgpercarton': case 'nwpercartonkg': case 'nwpercartonkgs':
      return 'net';
    case 'gwpercarton': case 'grossweightpercarton': case 'grossweightkgpercarton': case 'gwpercartonkg': case 'gwpercartonkgs':
      return 'gross';
    case 'style': case 'styledescription': case 'stylename':
      return 'style';
    case 'gender': case 'sex':
      return 'gender';
    case 'cartonsize': case 'cartonsizecm': case 'cartondimensions': case 'dimensions': case 'dimensionscm':
      return 'dimensions';
    case 'ussize': case 'size':
      return 'size';
    default:
      return '';
  }
}

function isSizeHeader(v: unknown): boolean {
  const s = String(v ?? '').trim().toUpperCase();
  if (['XXS', 'XS', 'S', 'M', 'L', 'XL', 'XXL', 'XXXL', '2XL', '3XL', '4XL'].includes(s)) return true;
  return /^([MWUY]\s*|US\s*)?[0-9]{1,2}([.,][0-9]+)?$/.test(s);
}

function isOuterDimLabel(v: unknown): boolean {
  return ['outercartondimension', 'outercartondimensions', 'outercartondimensioncm', 'outercartondimensionscm'].includes(
    normHeader(v)
  );
}

function parseDims(v: unknown): string {
  const s = String(v ?? '').toLowerCase().trim().replace(/×/g, 'x');
  const m = s.match(/^\s*([0-9]+(?:[.,][0-9]+)?)\s*[x*]\s*([0-9]+(?:[.,][0-9]+)?)\s*[x*]\s*([0-9]+(?:[.,][0-9]+)?)\s*(?:cm)?\s*$/);
  if (!m) return '';
  return `${m[1].replace(',', '.')} x ${m[2].replace(',', '.')} x ${m[3].replace(',', '.')} cm`;
}

function playBeep(type: 'PASS' | 'DUP' | 'ERR') {
  try {
    const AudioCtx = window.AudioContext || (window as unknown as { webkitAudioContext: typeof AudioContext }).webkitAudioContext;
    const ctx = new AudioCtx();
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.connect(gain);
    gain.connect(ctx.destination);
    if (type === 'PASS') {
      osc.frequency.value = 1046;
      osc.type = 'sine';
      gain.gain.value = 0.15;
      osc.start();
      osc.stop(ctx.currentTime + 0.12);
    } else if (type === 'DUP') {
      osc.frequency.value = 440;
      osc.type = 'triangle';
      gain.gain.value = 0.2;
      osc.start();
      osc.stop(ctx.currentTime + 0.25);
    } else {
      osc.frequency.value = 220;
      osc.type = 'sawtooth';
      gain.gain.value = 0.2;
      osc.start();
      osc.stop(ctx.currentTime + 0.4);
    }
  } catch {
    // ignore audio error
  }
}

function LabelCard({
  item,
  totalCartons,
  codeType,
}: {
  item: CartonItem;
  totalCartons: number;
  codeType: 'QR' | 'BARCODE';
}) {
  const [qrUrl, setQrUrl] = useState<string>('');
  const barcodeRef = useRef<SVGSVGElement | null>(null);

  useEffect(() => {
    if (codeType === 'QR') {
      QRCode.toDataURL(item.serial_number, { width: 260, margin: 0 })
        .then(setQrUrl)
        .catch(() => setQrUrl(''));
    }
  }, [codeType, item.serial_number]);

  useEffect(() => {
    if (codeType === 'BARCODE' && barcodeRef.current) {
      try {
        JsBarcode(barcodeRef.current, item.serial_number, {
          format: 'CODE128',
          width: 1.15,
          height: 52,
          displayValue: false,
          margin: 4,
          background: '#ffffff',
          lineColor: '#000000',
        });
      } catch {
        // ignore invalid char
      }
    }
  }, [codeType, item.serial_number]);

  // Parse mixed size breakdown (e.g. "M6.5=10;M7=1")
  const sizePairs = (item.size_breakdown || '')
    .split(';')
    .map((s) => s.trim())
    .filter(Boolean)
    .map((s) => {
      const [sz, qt] = s.split('=');
      return { size: (sz || '').trim(), qty: (qt || '').trim() };
    });
  const isMixed = sizePairs.length > 1;

  // 1. LAYOUT CU CHO QR CODE
  if (codeType === 'QR') {
    return (
      <div
        className="label-page bg-white text-black" data-theme-exempt="true"
        style={{
        backgroundColor: '#ffffff',
        padding: '0.1in',
          width: '4in',
          height: '6in',
          pageBreakAfter: 'always',
          boxSizing: 'border-box',
          fontFamily: 'Arial, Helvetica, sans-serif',
        contentVisibility: 'auto',
        contain: 'layout paint',
        containIntrinsicSize: '4in 6in',
        }}
      >
        <div className="w-full h-full border-[1.5px] border-black flex flex-col" data-theme-exempt="true">
          {/* ROW 1: Manufacturer */}
          <div className="border-b-[1.5px] border-black px-3 py-2 text-[11px] leading-[1.35]">
            <div>Manufacturer:</div>
            <div>WHISTLING SCIF (VIET NAM) CO., LTD</div>
            <div>Lot B-5B5-CN, My Phuoc 3</div>
            <div>Industrial Park, Thoi Hoa Ward</div>
            <div>Ho Chi Minh, VIETNAM</div>
          </div>

          {/* ROW 2: Consignee */}
          <div className="border-b-[1.5px] border-black px-3 py-2 text-[11px] leading-[1.35]">
            <div>Consignee:</div>
            <div>AUGUST SPORTS CO., LTD</div>
            <div>Road No.8, Tam Phuoc Industrial</div>
            <div>Tam Phuoc Ward, Dong Nai City</div>
            <div>Vietnam</div>
          </div>

          {/* ROW 3: Product Info (left ~72%) | Carton no. X of Y (right ~28%) */}
          <div className="border-b-[1.5px] border-black flex" style={{ minHeight: '1.65in' }}>
            <div className="w-[72%] border-r-[1.5px] border-black px-3 py-2 flex flex-col justify-between text-[11px] leading-[1.35]">
              <div>
                <div>Brand: ON</div>
                <div>Description of goods: Shoes upper</div>
                <div>Style: {item.style || ''}</div>
                <div>Item: {item.buyer_item_number || ''}</div>
                <div>Color: {item.color || ''}</div>
                <div>Gender: {item.gender || ''}</div>
              </div>
              <div className="pt-2 text-[11px]">
                Factory PO: <span className="font-bold text-[15px] tracking-tight">{item.factory_po_number}</span>
              </div>
            </div>

            <div className="w-[28%] px-2 py-2 flex flex-col items-center justify-between text-center">
              <div className="text-[11px]">Carton no.</div>
              <div className="text-[28px] font-bold leading-none">{item.carton_no}</div>
              <div className="text-[12px]">of</div>
              <div className="text-[26px] font-bold leading-none">{totalCartons}</div>
            </div>
          </div>

          {/* ROW 4: PO / Size / Qty / Weights (left ~58%) | QR (right ~42%) */}
          <div className="flex flex-1 min-h-0">
            <div className="w-[58%] border-r-[1.5px] border-black px-3 py-2.5 flex flex-col justify-between text-[11px] leading-[1.45]">
              <div className="space-y-2">
                <div>
                  <span className="text-[11.5px]">PO: </span>
                  <span className="font-bold text-[16px] tracking-tight">{item.po_number}</span>
                </div>

                {isMixed ? (
                  <div>
                    <div className="font-bold text-[12px] mb-1">US Size:</div>
                    <table className="border-collapse border border-black text-center text-[10.5px]">
                      <tbody>
                        <tr>
                          {sizePairs.map((sp, i) => (
                            <td key={i} className="border border-black px-2 py-0.5 font-bold">{sp.size}</td>
                          ))}
                        </tr>
                        <tr>
                          {sizePairs.map((sp, i) => (
                            <td key={i} className="border border-black px-2 py-0.5">{sp.qty}</td>
                          ))}
                        </tr>
                      </tbody>
                    </table>
                  </div>
                ) : (
                  <div className="font-bold text-[15px]">
                    US Size: {item.us_size || ''}
                  </div>
                )}
              </div>

              <div className="space-y-0.5 pt-2 text-[11px]">
                <div>QUANTITY: {item.qty_pairs} pair</div>
                <div>Net Weight: {item.nw_kg ?? ''} KG</div>
                <div>Gross Weight: {item.gw_kg ?? ''} KG</div>
                <div>Carton size: {item.dimensions_cm || ''}</div>
                <div>Made in: VIETNAM</div>
              </div>
            </div>

            <div className="w-[42%] px-2 py-2 flex flex-col items-center justify-center">
              {qrUrl && <img src={qrUrl} alt={item.serial_number} className="w-[1.28in] h-[1.28in] object-contain" />}
              <div className="text-[8.5px] font-sans tracking-tight mt-2 text-center break-all">
                {item.serial_number}
              </div>
            </div>
          </div>
        </div>
      </div>
    );
  }

  // 2. LAYOUT V2 (74/26, MA VACH XOAY DOC) CHO BARCODE
  return (
    <div
      className="label-page bg-white text-black" data-theme-exempt="true"
      style={{
        backgroundColor: '#ffffff',
        padding: '0.1in',
        width: '4in',
        height: '6in',
        pageBreakAfter: 'always',
        boxSizing: 'border-box',
        fontFamily: 'Arial, Helvetica, sans-serif',
        contentVisibility: 'auto',
        contain: 'layout paint',
        containIntrinsicSize: '4in 6in',
      }}
    >
      <div className="w-full h-full border-[1.5px] border-black flex flex-row" data-theme-exempt="true">
        {/* LEFT COLUMN (74%): Manufacturer, Consignee, Item Info, PO/Size/Weights */}
        <div className="w-[74%] border-r-[1.5px] border-black flex flex-col">
          {/* Manufacturer */}
          <div className="border-b-[1.5px] border-black px-3 py-2 text-[11px] leading-[1.35]">
            <div>Manufacturer:</div>
            <div className="font-bold">WHISTLING SCIF (VIET NAM) CO., LTD</div>
            <div>Lot B-5B5-CN, My Phuoc 3</div>
            <div>Industrial Park, Thoi Hoa Ward</div>
            <div>Ho Chi Minh, VIETNAM</div>
          </div>

          {/* Consignee */}
          <div className="border-b-[1.5px] border-black px-3 py-2 text-[11px] leading-[1.35]">
            <div>Consignee:</div>
            <div className="font-bold">AUGUST SPORTS CO., LTD</div>
            <div>Road No.8, Tam Phuoc Industrial</div>
            <div>Tam Phuoc Ward, Dong Nai City</div>
            <div>Vietnam</div>
          </div>

          {/* Product Info */}
          <div className="border-b-[1.5px] border-black px-3 py-2 flex-1 flex flex-col justify-between text-[11px] leading-[1.38]">
            <div>
              <div>Brand: <span className="font-bold">ON</span></div>
              <div>Description of goods: Shoes upper</div>
              <div>Style: {item.style || ''}</div>
              <div>Item: {item.buyer_item_number || ''}</div>
              <div>Color: {item.color || ''}</div>
              <div>Gender: {item.gender || ''}</div>
            </div>
            <div className="pt-2 text-[11px]">
              Factory PO: <span className="font-bold text-[14px] tracking-tight">{item.factory_po_number}</span>
            </div>
          </div>

          {/* PO / Size / Qty / Weights */}
          <div className="px-3 py-2.5 flex flex-col justify-between text-[11px] leading-[1.45]" style={{ minHeight: '2.05in' }}>
            <div className="space-y-1.5">
              <div>
                <span className="text-[11.5px]">PO: </span>
                <span className="font-bold text-[15px] tracking-tight">{item.po_number}</span>
              </div>

              {isMixed ? (
                <div>
                  <div className="font-bold text-[12px] mb-1">US Size:</div>
                  <table className="border-collapse border border-black text-center text-[10.5px]">
                    <tbody>
                      <tr>
                        {sizePairs.map((sp, i) => (
                          <td key={i} className="border border-black px-2 py-0.5 font-bold">{sp.size}</td>
                        ))}
                      </tr>
                      <tr>
                        {sizePairs.map((sp, i) => (
                          <td key={i} className="border border-black px-2 py-0.5">{sp.qty}</td>
                        ))}
                      </tr>
                    </tbody>
                  </table>
                </div>
              ) : (
                <div className="font-bold text-[15px]">
                  US Size: {item.us_size || ''}
                </div>
              )}
            </div>

            <div className="space-y-0.5 pt-2 text-[11px]">
              <div>QUANTITY: {item.qty_pairs} pair</div>
              <div>Net Weight: {item.nw_kg ?? ''} KG</div>
              <div>Gross Weight: {item.gw_kg ?? ''} KG</div>
              <div>Carton size: {item.dimensions_cm || ''}</div>
              <div>Made in: VIETNAM</div>
            </div>
          </div>
        </div>

        {/* RIGHT COLUMN (26%): Carton no. (aligned with Manufacturer:) + Vertical Barcode */}
        <div className="w-[26%] flex flex-col">
          {/* Carton no. */}
          <div
            className="border-b-[1.5px] border-black px-1 pt-2 pb-3 flex flex-col items-center text-center"
            style={{ height: '2.15in' }}
          >
            <div className="text-[11px] font-semibold leading-[1.35]">Carton no.</div>
            <div className="flex-1 flex flex-col items-center justify-evenly w-full">
              <div className="text-[44px] font-bold leading-none">{item.carton_no}</div>
              <div className="text-[14px] font-semibold leading-none">of</div>
              <div className="text-[36px] font-bold leading-none">{totalCartons}</div>
            </div>
          </div>

          {/* Barcode (rotated -90deg) */}
          <div className="flex-1 flex items-center justify-center overflow-hidden bg-white px-0.5 py-2">
            <div
              style={{
                transform: 'rotate(-90deg)',
                transformOrigin: 'center center',
                display: 'flex',
                flexDirection: 'column',
                alignItems: 'center',
                justifyContent: 'center',
                whiteSpace: 'nowrap',
              }}
            >
              <svg ref={barcodeRef} />
              <div
                style={{
                  fontFamily: '"Courier New", monospace',
                  fontSize: '10px',
                  fontWeight: 700,
                  letterSpacing: '0.3px',
                  marginTop: '2px',
                  color: '#000000',
                }}
              >
                {item.serial_number}
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

export default function CartonInOutPage() {
  const [activeTab, setActiveTab] = useState<'LABEL' | 'SCAN_OUT' | 'SCAN_IN'>('LABEL');

  const [items, setItems] = useState<CartonItem[]>([]);
  const [loading, setLoading] = useState(true);
  const [importing, setImporting] = useState(false);
  const [message, setMessage] = useState<string>('');

  // Tu dong an dong thong bao sau 10 giay
  useEffect(() => {
    if (!message) return;
    const timer = setTimeout(() => setMessage(''), 10000);
    return () => clearTimeout(timer);
  }, [message]);

  // Label filters
  const [selectedPO, setSelectedPO] = useState<string>('');
  const [codeType, setCodeType] = useState<'QR' | 'BARCODE'>('QR');
  const [fromCarton, setFromCarton] = useState<string>('1');
  const [toCarton, setToCarton] = useState<string>('9999');
  const [copies, setCopies] = useState<number>(1);
  const [showPrintPreview, setShowPrintPreview] = useState(false);
  const [isPrinting, setIsPrinting] = useState(false);

  // Scan Out state
  const [scanPO, setScanPO] = useState<string>('ALL');
  const [operator, setOperator] = useState<string>('admin');
  const [notes, setNotes] = useState<string>('');
  const [session, setSession] = useState<ScanSession | null>(null);
  const [scanState, setScanState] = useState<'STOPPED' | 'RUNNING' | 'PAUSED'>('STOPPED');
  const [scanInput, setScanInput] = useState<string>('');
  const [lastResult, setLastResult] = useState<{ status: string; serial: string; reason: string } | null>(null);
  const [logs, setLogs] = useState<ScanLog[]>([]);
  const [sessionStats, setSessionStats] = useState({ pass: 0, dup: 0, invalid: 0 });
  const inputRef = useRef<HTMLInputElement | null>(null);
  const processingRef = useRef(false);

  const loadData = useCallback(async () => {
    setLoading(true);
    const { data, error } = await supabase
      .from('carton_items')
      .select('*')
      .order('po_number', { ascending: true })
      .order('carton_no', { ascending: true });
    if (!error && data) {
      setItems(data as CartonItem[]);
    }
    const { data: logData } = await supabase
      .from('carton_scan_logs')
      .select('*')
      .order('scanned_at', { ascending: false })
      .limit(100);
    if (logData) setLogs(logData as ScanLog[]);
    setLoading(false);
  }, [supabase]);

  useEffect(() => {
    loadData();
  }, [loadData]);

  // Unique POs
  const poList = useMemo(() => {
    const s = new Set(items.map((i) => i.po_number));
    return Array.from(s).sort();
  }, [items]);

  // Parse danh sach PO nguoi dung nhap/dan (ngan cach boi xuong dong, dau phay, cham phay, khoang trang)
  const parsedPOs = useMemo(() => {
    return Array.from(
      new Set(
        selectedPO
          .split(/[\s,;\r\n]+/)
          .map((s) => s.trim().toUpperCase())
          .filter(Boolean)
      )
    );
  }, [selectedPO]);

  // Cac dong khop voi danh sach PO da nhap/dan (ho tro ca po_number lan factory_po_number)
  const matchedPOItems = useMemo(() => {
    if (parsedPOs.length === 0) return [];
    return items.filter((i) => {
      const po = (i.po_number || '').trim().toUpperCase();
      const fpo = (i.factory_po_number || '').trim().toUpperCase();
      return parsedPOs.includes(po) || parsedPOs.includes(fpo);
    });
  }, [items, parsedPOs]);

  // Tu dong cap nhat To Carton khi nguoi dung nhap/dan PO hoac load xong du lieu
  useEffect(() => {
    if (items.length === 0) return;
    if (parsedPOs.length === 0) {
      setToCarton('0');
      return;
    }
    if (parsedPOs.length === 1) {
      const maxNo = matchedPOItems.reduce((m, it) => Math.max(m, it.carton_no || 0), 0);
      setToCarton(String(maxNo > 0 ? maxNo : matchedPOItems.length));
    } else {
      setToCarton(String(matchedPOItems.length));
    }
  }, [parsedPOs, matchedPOItems, items.length]);

  // Label items filtered
  const labelItems = useMemo(() => {
    const lo = Math.max(1, parseInt(fromCarton, 10) || 1);
    const hi = parseInt(toCarton, 10) || matchedPOItems.length || 9999;
    if (parsedPOs.length === 1) {
      return matchedPOItems.filter((i) => i.carton_no >= lo && i.carton_no <= hi);
    }
    // Nhieu PO hoac de trong: cat theo thu tu dong tu lo -> hi (dung tong so carton)
    return matchedPOItems.slice(lo - 1, hi);
  }, [matchedPOItems, parsedPOs.length, fromCarton, toCarton]);

  const expandedLabels = useMemo(() => {
    const arr: CartonItem[] = [];
    const c = Math.max(1, Math.min(99, copies));
    for (const it of labelItems) {
      for (let k = 0; k < c; k++) arr.push(it);
    }
    return arr;
  }, [labelItems, copies]);

  // Scan Out KPIs
  const scanScopeItems = useMemo(() => {
    return scanPO === 'ALL' ? items : items.filter((i) => i.po_number === scanPO);
  }, [items, scanPO]);

  const totalCartons = scanScopeItems.length;
  const passedCartons = scanScopeItems.filter((i) => i.scan_out_status === 'PASS').length;
  const remainingCartons = Math.max(0, totalCartons - passedCartons);
  const completionPct = totalCartons > 0 ? (passedCartons / totalCartons) * 100 : 0;

  // Determine fixed frame length if all serials share same length
  const frameLength = useMemo(() => {
    if (scanScopeItems.length === 0) return 0;
    const len = scanScopeItems[0].serial_number.length;
    return scanScopeItems.every((i) => i.serial_number.length === len) ? len : 0;
  }, [scanScopeItems]);

  // Import Packing List Excel
  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImporting(true);
    setMessage('Đang đọc file Packing List...');
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      let foundRows: Array<Record<string, unknown>> = [];

      for (const sheetName of wb.SheetNames) {
        const ws = wb.Sheets[sheetName];
        const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
        let hdrRow = -1;
        let map: Record<string, number> = {};

        for (let r = 0; r < aoa.length; r++) {
          const row = aoa[r];
          const tmp: Record<string, number> = {};
          for (let c = 0; c < row.length; c++) {
            const k = headerKey(row[c]);
            if (k && tmp[k] === undefined) tmp[k] = c;
          }
          if (
            tmp.po !== undefined &&
            tmp.factory !== undefined &&
            tmp.first !== undefined &&
            tmp.last !== undefined &&
            tmp.qty !== undefined
          ) {
            hdrRow = r;
            map = tmp;
            break;
          }
        }
        if (hdrRow === -1) continue;

        // Detect summary fields above detail header (Outer carton dimension, Style, Gender)
        const findSummaryVal = (targetKey: string) => {
          for (let r = 0; r < hdrRow; r++) {
            for (let cc = 0; cc < aoa[r].length; cc++) {
              if (headerKey(aoa[r][cc]) === targetKey) {
                for (let k = cc + 1; k < aoa[r].length; k++) {
                  const val = String(aoa[r][k] ?? '').trim();
                  if (val && !headerKey(val)) return val;
                }
                for (let kr = r + 1; kr < hdrRow; kr++) {
                  const val = String(aoa[kr]?.[cc] ?? '').trim();
                  if (val && !headerKey(val)) return val;
                }
              }
            }
          }
          return '';
        };
        const summaryStyle = findSummaryVal('style');
        const summaryGender = findSummaryVal('gender');

        let summaryDim = '';
        for (let r = 0; r < aoa.length; r++) {
          for (let cc = 0; cc < aoa[r].length; cc++) {
            if (isOuterDimLabel(aoa[r][cc])) {
              for (let k = cc + 1; k < aoa[r].length; k++) {
                const parsed = parseDims(aoa[r][k]);
                if (parsed) {
                  summaryDim = parsed;
                  break;
                }
              }
            }
          }
        }

        const sizeCols: number[] = [];
        for (let c = 0; c < aoa[hdrRow].length; c++) {
          if (isSizeHeader(aoa[hdrRow][c])) sizeCols.push(c);
        }

        for (let r = hdrRow + 1; r < aoa.length; r++) {
          const row = aoa[r];
          const first = Number(row[map.first]);
          const last = Number(row[map.last]);
          if (!Number.isInteger(first) || !Number.isInteger(last) || first < 1 || last < first || last > 9999) {
            continue;
          }
          const po = String(row[map.po] ?? '').trim();
          const factory = String(row[map.factory] ?? '').trim();
          if (!po || !factory) continue;
          const item = map.item !== undefined ? String(row[map.item] ?? '').trim() : '';
          const color = map.color !== undefined ? String(row[map.color] ?? '').trim() : '';
          const qty = Number(row[map.qty]) || 0;
          const nw = map.net !== undefined ? Number(row[map.net]) || null : null;
          const gw = map.gross !== undefined ? Number(row[map.gross]) || null : null;
          const style = (map.style !== undefined ? String(row[map.style] ?? '').trim() : '') || summaryStyle;
          const gender = (map.gender !== undefined ? String(row[map.gender] ?? '').trim() : '') || summaryGender;
          const dims = (map.dimensions !== undefined ? parseDims(row[map.dimensions]) : '') || summaryDim;

          let sizes: string[] = [];
          let breakdown: string[] = [];
          for (const sc of sizeCols) {
            const v = Number(row[sc]);
            if (v > 0) {
              const lbl = String(aoa[hdrRow][sc]).trim().replace(',', '.');
              sizes.push(lbl);
              breakdown.push(`${lbl}=${v}`);
            }
          }
          if (sizes.length === 0 && map.size !== undefined) {
            const sVal = String(row[map.size] ?? '').trim();
            if (sVal) sizes.push(sVal);
          }

          for (let n = first; n <= last; n++) {
            const serial = `${factory}${po}${String(n).padStart(4, '0')}`;
            foundRows.push({
              po_number: po,
              factory_po_number: factory,
              buyer_item_number: item || null,
              color: color || null,
              carton_no: n,
              serial_number: serial,
              us_size: sizes.join(' / ') || null,
              size_breakdown: breakdown.join(';') || null,
              qty_pairs: qty,
              nw_kg: nw,
              gw_kg: gw,
              dimensions_cm: dims || null,
              style: style || null,
              gender: gender || null,
            });
          }
        }
        if (foundRows.length > 0) break;
      }

      if (foundRows.length === 0) {
        setMessage('Không tìm thấy bảng dữ liệu Packing List hợp lệ trong file.');
      } else {
        // Upsert by serial_number WITHOUT wiping existing scan_out_status of already-scanned cartons!
        const chunkSize = 200;
        for (let i = 0; i < foundRows.length; i += chunkSize) {
          const chunk = foundRows.slice(i, i + chunkSize);
          const { error } = await supabase
            .from('carton_items')
            .upsert(chunk, { onConflict: 'serial_number' });
          if (error) throw error;
        }
        setMessage(`Đã import ${foundRows.length} thùng (dữ liệu PO cũ & lịch sử scan vẫn được giữ nguyên!).`);
        await loadData();
      }
    } catch (err: unknown) {
      const eObj = err as { message?: string; details?: string; hint?: string; code?: string };
      setMessage(`Lỗi import: ${eObj?.message || JSON.stringify(err)}${eObj?.details ? ' | ' + eObj.details : ''}${eObj?.hint ? ' | ' + eObj.hint : ''}`);
    } finally {
      setImporting(false);
      e.target.value = '';
    }
  };

  // Start / Pause / Resume / End Scan Session
  const handleStartSession = async () => {
    const code = `OUT-${new Date().toISOString().replace(/[-:T.Z]/g, '').slice(0, 14)}`;
    const { data, error } = await supabase
      .from('carton_scan_sessions')
      .insert({
        session_code: code,
        scan_type: 'OUT',
        po_number: scanPO === 'ALL' ? null : scanPO,
        operator_name: operator.trim() || 'operator',
        notes: notes.trim() || null,
        status: 'OPEN',
      })
      .select()
      .single();
    if (error || !data) {
      setMessage(`Không thể mở session: ${error?.message || ''}`);
      return;
    }
    setSession(data as ScanSession);
    setScanState('RUNNING');
    setSessionStats({ pass: 0, dup: 0, invalid: 0 });
    setLastResult({ status: 'READY', serial: '', reason: 'Sẵn sàng quét...' });
    setTimeout(() => inputRef.current?.focus(), 100);
  };

  const handleEndSession = async () => {
    if (session) {
      await supabase
        .from('carton_scan_sessions')
        .update({ status: 'CLOSED', ended_at: new Date().toISOString() })
        .eq('id', session.id);
    }
    setScanState('STOPPED');
    setSession(null);
  };

  const verifySerial = async (raw: string) => {
    const serial = raw.trim();
    if (!serial || processingRef.current || scanState !== 'RUNNING' || !session) return;
    processingRef.current = true;
    try {
      const matched = items.find(
        (i) => i.serial_number === serial && (scanPO === 'ALL' || i.po_number === scanPO)
      );
      let result = 'INVALID QR';
      let reason = 'Serial does not exactly match a valid database record';
      let po: string | null = null;
      let fpo: string | null = null;
      let cno: number | null = null;

      if (!matched) {
        playBeep('ERR');
        setSessionStats((s) => ({ ...s, invalid: s.invalid + 1 }));
      } else {
        po = matched.po_number;
        fpo = matched.factory_po_number;
        cno = matched.carton_no;
        if (matched.scan_out_status === 'PASS' || matched.scan_out_count > 0) {
          result = 'DUPLICATE';
          reason = 'Previously scanned';
          playBeep('DUP');
          setSessionStats((s) => ({ ...s, dup: s.dup + 1 }));
          await supabase
            .from('carton_items')
            .update({ scan_out_count: matched.scan_out_count + 1 })
            .eq('id', matched.id);
          setItems((prev) =>
            prev.map((x) => (x.id === matched.id ? { ...x, scan_out_count: x.scan_out_count + 1 } : x))
          );
        } else {
          result = 'PASS';
          reason = 'Exact serial matched';
          playBeep('PASS');
          setSessionStats((s) => ({ ...s, pass: s.pass + 1 }));
          const nowIso = new Date().toISOString();
          await supabase
            .from('carton_items')
            .update({
              scan_out_status: 'PASS',
              scan_out_at: nowIso,
              scan_out_count: matched.scan_out_count + 1,
            })
            .eq('id', matched.id);
          setItems((prev) =>
            prev.map((x) =>
              x.id === matched.id
                ? { ...x, scan_out_status: 'PASS', scan_out_at: nowIso, scan_out_count: x.scan_out_count + 1 }
                : x
            )
          );
        }
      }

      const { data: logRow } = await supabase
        .from('carton_scan_logs')
        .insert({
          session_id: session.id,
          scan_type: 'OUT',
          po_number: po,
          factory_po_number: fpo,
          serial_number: serial,
          carton_no: cno,
          result,
          reason,
        })
        .select()
        .single();

      if (logRow) setLogs((prev) => [logRow as ScanLog, ...prev]);
      setLastResult({ status: result, serial, reason });
    } finally {
      processingRef.current = false;
    }
  };

  const handleScanChange = (val: string) => {
    if (scanState !== 'RUNNING') {
      setScanInput('');
      return;
    }
    if (val.includes('\n') || val.includes('\r') || val.includes('\t')) {
      const clean = val.replace(/[\r\n\t]/g, '');
      setScanInput('');
      if (clean) verifySerial(clean);
      return;
    }
    if (frameLength > 0 && val.length >= frameLength) {
      const frame = val.slice(0, frameLength);
      setScanInput(val.slice(frameLength));
      verifySerial(frame);
      return;
    }
    setScanInput(val);
  };

  const handleScanKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter' || e.key === 'Tab') {
      e.preventDefault();
      const v = scanInput.trim();
      setScanInput('');
      if (v) verifySerial(v);
    }
  };

  return (
    <div className="p-4 md:p-6 w-full max-w-none space-y-5">
      <style jsx global>{`
        @media print {
          @page {
            size: 4in 6in;
            margin: 0;
          }
          body * {
            visibility: hidden;
          }
          .print-area,
          .print-area * {
            visibility: visible;
          }
          .print-area {
            position: absolute;
            left: 0;
            top: 0;
            width: 4in;
          }
          .label-page {
            content-visibility: visible !important;
            contain: none !important;
            border: none !important;
          }
        }
      `}</style>

      {/* Header */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <div className="text-xs text-slate-500">Shipping Portal &gt; Carton Label &amp; In-Out Scan</div>
          <h1 className="text-2xl font-bold text-slate-900">Carton Label &amp; In-Out Scan</h1>
        </div>
        <div className="flex items-center gap-2">
          <label className="cursor-pointer rounded-lg inline-flex items-center justify-center h-7 px-3 text-xs font-semibold rounded-lg inline-flex items-center justify-center bg-sky-600 hover:bg-sky-700 text-white ">
            {importing ? 'Đang import...' : 'Import Packing List'}
            <input type="file" accept=".xlsx,.xlsm,.xls" className="hidden" onChange={handleImportFile} disabled={importing} />
          </label>
          <button
            onClick={loadData}
            className="px-3 py-2 rounded-lg bg-slate-200 hover:bg-slate-300 text-slate-800 text-sm font-semibold"
          >
            Refresh
          </button>
        </div>
      </div>

      {message && (
        <div className="px-4 py-2.5 rounded-lg bg-blue-50 border border-blue-200 text-blue-800 text-sm">{message}</div>
      )}

      {/* Tabs */}
      <div className="flex border-b border-slate-200 gap-2 sticky top-0 z-30">
        <button
          onClick={() => setActiveTab('LABEL')}
          className={`px-4 py-2.5 text-sm font-semibold border-b-2 transition ${
            activeTab === 'LABEL' ? 'border-blue-600 text-blue-700' : 'border-transparent text-slate-500 hover:text-slate-800'
          }`}
        >
          1. Carton Label (QR / Barcode)
        </button>
        <button
          onClick={() => setActiveTab('SCAN_OUT')}
          className={`px-4 py-2.5 text-sm font-semibold border-b-2 transition ${
            activeTab === 'SCAN_OUT' ? 'border-blue-600 text-blue-700' : 'border-transparent text-slate-500 hover:text-slate-800'
          }`}
        >
          2. Scan Out
        </button>
        <button
          disabled
          className="px-4 py-2.5 text-sm font-semibold border-b-2 border-transparent text-slate-300 cursor-not-allowed"
        >
          3. Scan In (Giai đoạn 2)
        </button>
      </div>

      {/* TAB 1: CARTON LABEL */}
      {activeTab === 'LABEL' && (
        <div className="space-y-4">
          <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-sm flex flex-wrap items-end gap-4">
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">
                PO Number <span className="font-normal text-slate-400">({matchedPOItems.length} cartons)</span>
              </label>
              <div className="flex items-center gap-1">
                <textarea
                  rows={1}
                  value={selectedPO}
                  onChange={(e) => setSelectedPO(e.target.value)}
                  placeholder="Nhập/dán 1 hoặc nhiều PO..."
                  className="border border-slate-300 rounded-lg px-2.5 py-1 min-w-[230px] max-w-[320px] h-7 text-xs resize-none overflow-hidden whitespace-nowrap leading-[18px] focus:outline-none focus:ring-1 focus:ring-blue-500"
                />
                {selectedPO && (
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedPO('');
                      setFromCarton('1');
                    }}
                    title="Xóa PO để xem tất cả"
                    className="h-7 px-2 text-xs rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-600"
                  >
                    Xóa
                  </button>
                )}
              </div>
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Label Type</label>
              <select
                value={codeType}
                onChange={(e) => setCodeType(e.target.value as 'QR' | 'BARCODE')}
                className="border border-slate-300 rounded-lg px-3 h-7 text-xs"
              >
                <option value="QR">QR Code (mặc định)</option>
                <option value="BARCODE">Barcode (Code 128)</option>
              </select>
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">From Carton</label>
              <input
                type="number"
                value={fromCarton}
                onChange={(e) => setFromCarton(e.target.value)}
                className="border border-slate-300 rounded-lg px-3 w-24 h-7 text-xs"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">To Carton</label>
              <input
                type="number"
                value={toCarton}
                onChange={(e) => setToCarton(e.target.value)}
                className="border border-slate-300 rounded-lg px-3 w-24 h-7 text-xs"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Copies</label>
              <input
                type="number"
                min={1}
                max={99}
                value={copies}
                onChange={(e) => setCopies(Number(e.target.value) || 1)}
                className="border border-slate-300 rounded-lg px-3 w-20 h-7 text-xs"
              />
            </div>
            <div className="flex gap-2 ml-auto">
              <button
                onClick={() => setShowPrintPreview((v) => !v)}
                className=" rounded-lg bg-slate-800 hover: inline-flex items-center justify-center h-7 px-3 text-xs font-semibold rounded-lg inline-flex items-center justify-center bg-slate-900 text-white "
              >
                {showPrintPreview ? 'Ẩn Preview' : 'Preview Label'}
              </button>
              <button
                onClick={() => {
                  if (parsedPOs.length === 0) {
                    alert('Vui lòng nhập hoặc dán ít nhất 1 số PO trước khi in!');
                    return;
                  }
                  if (matchedPOItems.length === 0) {
                    alert('Không tìm thấy thùng nào khớp với số PO đã nhập!');
                    return;
                  }
                  setShowPrintPreview(true);
                  setIsPrinting(true);
                  const prevTitle = document.title;
                  const factoryPOs = Array.from(
                    new Set(
                      expandedLabels
                        .map((x) => (x.factory_po_number || '').trim())
                        .filter(Boolean)
                    )
                  );
                  const safeSuffix = (factoryPOs.length > 0 ? factoryPOs.join('_') : 'ALL')
                    .replace(/[\\/:*?"<>|]/g, '-');
                  document.title = `WSV_Label_${safeSuffix}`;
                  setTimeout(() => {
                    window.print();
                    setIsPrinting(false);
                    document.title = prevTitle;
                  }, 350);
                }}
                className=" rounded-lg inline-flex items-center justify-center h-7 px-3 text-xs font-semibold rounded-lg inline-flex items-center justify-center bg-blue-600 hover:bg-blue-700 text-white "
              >
                Print / Export PDF ({expandedLabels.length})
              </button>
            </div>
          </div>

          {showPrintPreview && (
            <div className="print-area flex flex-wrap gap-4 justify-center bg-slate-100 p-4 rounded-xl overflow-auto max-h-[calc(100vh-270px)] print:overflow-visible print:max-h-none print:block print:p-0 print:bg-white">
            {!isPrinting && parsedPOs.length === 0 && (
              <div className="w-full text-center text-xs font-semibold text-amber-700 bg-amber-50 border border-amber-300 rounded-lg py-3 px-4 print:hidden">
                Vui lòng nhập hoặc dán số PO vào ô <strong>PO Number</strong> để xem trước và in tem.
              </div>
            )}
            {!isPrinting && parsedPOs.length > 0 && matchedPOItems.length === 0 && (
              <div className="w-full text-center text-xs font-semibold text-red-700 bg-red-50 border border-red-300 rounded-lg py-3 px-4 print:hidden">
                Không tìm thấy thùng carton nào khớp với PO đã nhập. Vui lòng kiểm tra lại.
              </div>
            )}
            {!isPrinting && expandedLabels.length > 6 && (
              <div className="w-full text-center text-xs font-medium text-slate-600 bg-white/80 border border-slate-200 rounded-lg py-1.5 px-3 print:hidden">
                Đang xem trước <strong>6</strong> / <strong>{expandedLabels.length}</strong> tem đầu theo bộ lọc (đổi <em>From Carton</em> để xem vị trí khác — khi bấm <strong>Print / Export PDF</strong> sẽ tự động xuất đủ <strong>{expandedLabels.length}</strong> tem).
              </div>
            )}
            
              {(isPrinting ? expandedLabels : expandedLabels.slice(0, 6)).map((it, idx) => (
                <LabelCard key={`${it.id}-${idx}`} item={it} totalCartons={items.filter((x) => x.po_number === it.po_number).length} codeType={codeType} />
              ))}
            </div>
          )}

          {!showPrintPreview && (
            <div className="bg-white rounded-xl border border-slate-200 overflow-auto max-h-[calc(100vh-270px)]">
              <table className="w-full min-w-[1650px] text-xs whitespace-nowrap">
              <thead className="bg-slate-800 text-white sticky top-0 z-20">
                <tr>
                  <th className="px-3 py-2 text-left">PO Number</th>
                  <th className="px-3 py-2 text-left">Factory PO</th>
                  <th className="px-3 py-2 text-left">Buyer Item</th>
                  <th className="px-3 py-2 text-left">Color</th>
                  <th className="px-3 py-2 text-center">Carton</th>
                  <th className="px-3 py-2 text-left">Serial Number</th>
                  <th className="px-3 py-2 text-center">Scan Status</th>
                  <th className="px-3 py-2 text-left">First Scan Time</th>
                  <th className="px-3 py-2 text-center">Scan Count</th>
                  <th className="px-3 py-2 text-center">US Size</th>
                  <th className="px-3 py-2 text-center">Pairs</th>
                  <th className="px-3 py-2 text-right">NW (kg)</th>
                  <th className="px-3 py-2 text-right">GW (kg)</th>
                  <th className="px-3 py-2 text-left">Dimensions (cm)</th>
                  <th className="px-3 py-2 text-left">Style</th>
                  <th className="px-3 py-2 text-left">Gender</th>
                  <th className="px-3 py-2 text-left">Size Breakdown</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 bg-white">
                {(parsedPOs.length === 0 ? items : matchedPOItems).length === 0 ? (
                  <tr>
                    <td colSpan={17} className="px-4 py-8 text-center text-slate-500">
                      Chưa có dữ liệu. Bấm &quot;Import Packing List&quot; để bắt đầu.
                    </td>
                  </tr>
                ) : (
                  (parsedPOs.length === 0 ? items : matchedPOItems).map((it) => (
                    <tr key={it.id} className="hover:bg-slate-50">
                      <td className="px-3 py-2 font-medium">{it.po_number}</td>
                      <td className="px-3 py-2">{it.factory_po_number}</td>
                      <td className="px-3 py-2">{it.buyer_item_number || '-'}</td>
                      <td className="px-3 py-2">{it.color || '-'}</td>
                      <td className="px-3 py-2 text-center font-semibold">{it.carton_no}</td>
                      <td className="px-3 py-2 font-mono">{it.serial_number}</td>
                      <td className="px-3 py-2 text-center">
                        <span
                          className={
                            it.scan_out_status === 'PASS'
                              ? 'px-2 py-0.5 rounded bg-sky-100 text-sky-700 font-semibold'
                              : 'px-2 py-0.5 rounded bg-slate-100 text-slate-600'
                          }
                        >
                          {it.scan_out_status || 'PENDING'}
                        </span>
                      </td>
                      <td className="px-3 py-2 text-slate-600">
                        {it.scan_out_at ? new Date(it.scan_out_at).toLocaleString('vi-VN') : ''}
                      </td>
                      <td className="px-3 py-2 text-center">{it.scan_out_count ?? 0}</td>
                      <td className="px-3 py-2 text-center font-medium">{it.us_size || '-'}</td>
                      <td className="px-3 py-2 text-center font-semibold">{it.qty_pairs}</td>
                      <td className="px-3 py-2 text-right">{it.nw_kg ?? '-'}</td>
                      <td className="px-3 py-2 text-right">{it.gw_kg ?? '-'}</td>
                      <td className="px-3 py-2">{it.dimensions_cm || '-'}</td>
                      <td className="px-3 py-2">{it.style || '-'}</td>
                      <td className="px-3 py-2">{it.gender || '-'}</td>
                      <td className="px-3 py-2 font-mono text-slate-700">{it.size_breakdown || '-'}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
            </div>
          )}
        </div>
      )}

      {/* TAB 2: SCAN OUT */}
      {activeTab === 'SCAN_OUT' && (
        <div className="space-y-4">
          {/* KPI Cards */}
          <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
              <div className="text-xs font-semibold text-slate-500">TOTAL CARTONS</div>
              <div className="text-3xl font-black text-slate-900 mt-1">{totalCartons}</div>
            </div>
            <div className="bg-sky-50 p-4 rounded-xl border border-sky-200 shadow-sm">
              <div className="text-xs font-semibold text-sky-700">PASS (UNIQUE)</div>
              <div className="text-3xl font-black text-sky-700 mt-1">{passedCartons}</div>
            </div>
            <div className="bg-amber-50 p-4 rounded-xl border border-amber-200 shadow-sm">
              <div className="text-xs font-semibold text-amber-700">REMAINING</div>
              <div className="text-3xl font-black text-amber-700 mt-1">{remainingCartons}</div>
            </div>
            <div className="bg-blue-50 p-4 rounded-xl border border-blue-200 shadow-sm">
              <div className="text-xs font-semibold text-blue-700">COMPLETION</div>
              <div className="text-3xl font-black text-blue-700 mt-1">{completionPct.toFixed(1)}%</div>
            </div>
          </div>

          {/* Control Box */}
          <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-sm space-y-4">
            <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">PO Scope</label>
                <select
                  value={scanPO}
                  disabled={scanState !== 'STOPPED'}
                  onChange={(e) => setScanPO(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg px-3 h-7 text-xs"
                >
                  <option value="ALL">All POs (Partial Multi-PO)</option>
                  {poList.map((po) => (
                    <option key={po} value={po}>{po}</option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Operator *</label>
                <input
                  value={operator}
                  disabled={scanState !== 'STOPPED'}
                  onChange={(e) => setOperator(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg px-3 h-7 text-xs"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Notes (Xe / Cont / Đợt)</label>
                <input
                  value={notes}
                  onChange={(e) => setNotes(e.target.value)}
                  placeholder="Vd: Cont #1, xuất đợt 1..."
                  className="w-full border border-slate-300 rounded-lg px-3 h-7 text-xs"
                />
              </div>
            </div>

            <div className="flex flex-wrap gap-2">
              {scanState === 'STOPPED' && (
                <button
                  onClick={handleStartSession}
                  className="px-6 py-2.5 rounded-lg bg-sky-600 hover:bg-sky-700 text-white font-bold text-sm"
                >
                  START
                </button>
              )}
              {scanState === 'RUNNING' && (
                <button
                  onClick={() => setScanState('PAUSED')}
                  className="px-6 py-2.5 rounded-lg bg-amber-500 hover:bg-amber-600 text-white font-bold text-sm"
                >
                  PAUSE
                </button>
              )}
              {scanState === 'PAUSED' && (
                <button
                  onClick={() => {
                    setScanState('RUNNING');
                    setTimeout(() => inputRef.current?.focus(), 50);
                  }}
                  className="px-6 py-2.5 rounded-lg bg-sky-600 hover:bg-sky-700 text-white font-bold text-sm"
                >
                  RESUME
                </button>
              )}
              {scanState !== 'STOPPED' && (
                <button
                  onClick={handleEndSession}
                  className="px-6 py-2.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white font-bold text-sm"
                >
                  END SESSION
                </button>
              )}
              <button
                onClick={() => inputRef.current?.focus()}
                className="px-5 py-2.5 rounded-lg bg-slate-800 hover:bg-slate-900 text-white font-bold text-sm ml-auto"
              >
                FOCUS SCAN INPUT
              </button>
            </div>

            <div>
              <div className="flex justify-between text-xs text-slate-500 mb-1">
                <span>SCAN INPUT — {frameLength > 0 ? `Auto frame: ${frameLength} chars` : 'Use CR/LF/Tab suffix'}</span>
                <span>
                  Session: <b>{session?.session_code || '-'}</b> | PASS {sessionStats.pass} | DUP {sessionStats.dup} | INVALID {sessionStats.invalid}
                </span>
              </div>
              <input
                ref={inputRef}
                value={scanInput}
                disabled={scanState !== 'RUNNING'}
                onChange={(e) => handleScanChange(e.target.value)}
                onKeyDown={handleScanKeyDown}
                placeholder={scanState === 'RUNNING' ? 'Quét mã QR / Barcode vào đây...' : 'Bấm START để bắt đầu quét'}
                className="w-full border-2 border-blue-500 rounded-xl px-4 py-3 font-mono text-lg bg-white disabled:bg-slate-100 focus:outline-none focus:ring-2 focus:ring-blue-400"
              />
            </div>

            {lastResult && (
              <div
                className={`p-3 rounded-xl font-bold flex items-center justify-between ${
                  lastResult.status === 'PASS'
                    ? 'bg-sky-100 text-sky-800 border border-sky-300'
                    : lastResult.status === 'DUPLICATE'
                    ? 'bg-amber-100 text-amber-800 border border-amber-300'
                    : lastResult.status === 'INVALID QR'
                    ? 'bg-rose-100 text-rose-800 border border-rose-300'
                    : 'bg-slate-100 text-slate-700'
                }`}
              >
                <span className="text-xl">{lastResult.status}</span>
                <span className="font-mono text-sm">{lastResult.serial}</span>
                <span className="text-sm font-normal">{lastResult.reason}</span>
              </div>
            )}
          </div>

          {/* Recent Logs Table */}
          <div className="bg-white rounded-xl border border-slate-200 overflow-auto max-h-[calc(100vh-270px)]">
            <table className="w-full text-sm">
              <thead className="bg-slate-800 text-white text-xs sticky top-0 z-20">
                <tr>
                  <th className="py-2.5 px-3 text-left">Scan Time</th>
                  <th className="py-2.5 px-3 text-center">Carton</th>
                  <th className="py-2.5 px-3 text-left">PO Number</th>
                  <th className="py-2.5 px-3 text-left">Factory PO</th>
                  <th className="py-2.5 px-3 text-left">Serial Number</th>
                  <th className="py-2.5 px-3 text-center">Result</th>
                  <th className="py-2.5 px-3 text-left">Reason</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {logs.length === 0 ? (
                  <tr><td colSpan={7} className="py-6 text-center text-slate-400">Chưa có lượt quét nào.</td></tr>
                ) : (
                  logs.map((lg) => (
                    <tr key={lg.id} className="hover:bg-slate-50">
                      <td className="py-2 px-3 text-xs">{new Date(lg.scanned_at).toLocaleString()}</td>
                      <td className="py-2 px-3 text-center font-bold">{lg.carton_no ? String(lg.carton_no).padStart(4, '0') : '-'}</td>
                      <td className="py-2 px-3">{lg.po_number || '-'}</td>
                      <td className="py-2 px-3">{lg.factory_po_number || '-'}</td>
                      <td className="py-2 px-3 font-mono text-xs">{lg.serial_number}</td>
                      <td className="py-2 px-3 text-center">
                        <span
                          className={`px-2 py-0.5 rounded-full text-xs font-bold ${
                            lg.result === 'PASS'
                              ? 'bg-sky-100 text-sky-700'
                              : lg.result === 'DUPLICATE'
                              ? 'bg-amber-100 text-amber-700'
                              : 'bg-rose-100 text-rose-700'
                          }`}
                        >
                          {lg.result}
                        </span>
                      </td>
                      <td className="py-2 px-3 text-xs text-slate-600">{lg.reason}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}
