'use client';

import React, { useEffect, useState } from 'react';
import { useParams } from 'next/navigation';
import { createClient } from '@supabase/supabase-js';
import { Printer, AlertCircle, Loader2, CheckCircle2, XCircle } from 'lucide-react';

const supabase = createClient(
  process.env.NEXT_PUBLIC_SUPABASE_URL!,
  process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY!
);

export default function PublicEirReportPage() {
  const params = useParams();
  const invoiceNo = decodeURIComponent(String(params?.invoice || ''));
  const [report, setReport] = useState<any | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');

  useEffect(() => {
    if (!invoiceNo) return;
    let active = true;
    (async () => {
      setLoading(true);
      const { data, error: err } = await supabase
        .from('equipment_reports')
        .select('*')
        .eq('invoice_no', invoiceNo)
        .order('updated_at', { ascending: false })
        .limit(1)
        .maybeSingle();

      if (!active) return;
      if (err) {
        setError('Không thể tải báo cáo. Vui lòng thử lại sau.');
      } else if (!data) {
        setError(`Không tìm thấy báo cáo EIR cho Invoice: ${invoiceNo}`);
      } else {
        setReport(data);
      }
      setLoading(false);
    })();
    return () => {
      active = false;
    };
  }, [invoiceNo]);

  if (loading) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-50 text-slate-600 gap-2">
        <Loader2 className="w-5 h-5 animate-spin" />
        <span>Loading Equipment Inspection Report...</span>
      </div>
    );
  }

  if (error || !report) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-50 p-6">
        <div className="max-w-md w-full bg-white border border-slate-200 rounded-xl p-6 text-center shadow-sm">
          <AlertCircle className="w-10 h-10 text-rose-500 mx-auto mb-3" />
          <h1 className="text-lg font-semibold text-slate-900 mb-1">Report Not Available</h1>
          <p className="text-sm text-slate-600">{error || 'Report not found.'}</p>
        </div>
      </div>
    );
  }

  const checklistII = report.checklist_ii || {};
  const checklistIII = report.checklist_iii || {};
  const photos = report.photos || report.photo_groups || {};

  const renderChecklist = (title: string, obj: Record<string, any>) => {
    const entries = Object.entries(obj || {});
    if (entries.length === 0) return null;
    return (
      <div className="mt-6">
        <h2 className="text-sm font-bold uppercase tracking-wide text-slate-800 border-b border-slate-300 pb-1.5 mb-2">
          {title}
        </h2>
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr className="bg-slate-100 text-slate-700">
                <th className="border border-slate-300 px-2 py-1.5 text-left w-16">Item</th>
                <th className="border border-slate-300 px-2 py-1.5 text-center w-20">Result</th>
                <th className="border border-slate-300 px-2 py-1.5 text-left">Remark</th>
              </tr>
            </thead>
            <tbody>
              {entries.map(([key, val]: [string, any]) => {
                const st = String(val?.status || 'PASS').toUpperCase();
                return (
                  <tr key={key}>
                    <td className="border border-slate-300 px-2 py-1.5 font-medium text-slate-800">{key}</td>
                    <td className="border border-slate-300 px-2 py-1.5 text-center">
                      {st === 'PASS' ? (
                        <span className="inline-flex items-center gap-1 text-emerald-700 font-semibold">
                          <CheckCircle2 className="w-3.5 h-3.5" /> PASS
                        </span>
                      ) : (
                        <span className="inline-flex items-center gap-1 text-rose-700 font-semibold">
                          <XCircle className="w-3.5 h-3.5" /> FAIL
                        </span>
                      )}
                    </td>
                    <td className="border border-slate-300 px-2 py-1.5 text-slate-700">{val?.remark || ''}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    );
  };

  const photoUrls: string[] = [];
  if (Array.isArray(photos)) {
    photos.forEach((it) => {
      if (typeof it === 'string' && it) photoUrls.push(it);
      else if (Array.isArray(it?.urls)) it.urls.forEach((u: string) => u && photoUrls.push(u));
    });
  } else if (typeof photos === 'object' && photos !== null) {
    Object.values(photos).forEach((val: any) => {
      if (Array.isArray(val)) val.forEach((u) => typeof u === 'string' && u && photoUrls.push(u));
      else if (typeof val === 'string' && val) photoUrls.push(val);
    });
  }

  return (
    <div className="min-h-screen bg-slate-100 py-6 px-4 print:bg-white print:p-0">
      <div className="max-w-4xl mx-auto">
        <div className="flex items-center justify-between mb-4 print:hidden">
          <div className="text-xs text-slate-500">
            Public View · Equipment Inspection Report
          </div>
          <button
            onClick={() => window.print()}
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-blue-600 text-white text-sm font-medium hover:bg-blue-700"
          >
            <Printer className="w-4 h-4" />
            Print / Save PDF
          </button>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl shadow-sm p-6 md:p-8 print:shadow-none print:border-0 print:p-4">
          <div className="flex flex-wrap items-start justify-between gap-4 border-b border-slate-300 pb-4">
            <div>
              <h1 className="text-xl font-bold text-slate-900">
                EQUIPMENT INSPECTION REPORT (EIR)
              </h1>
              <p className="text-sm text-slate-600 mt-0.5">
                Invoice No: <span className="font-semibold text-slate-900">{report.invoice_no}</span>
              </p>
            </div>
            <span
              className={`px-3 py-1 rounded-full text-xs font-semibold ${
                report.status === 'Completed'
                  ? 'bg-emerald-100 text-emerald-800'
                  : 'bg-slate-100 text-slate-700'
              }`}
            >
              {report.status || 'Draft'}
            </span>
          </div>

          <div className="mt-5">
            <h2 className="text-sm font-bold uppercase tracking-wide text-slate-800 border-b border-slate-300 pb-1.5 mb-3">
              I. Shipment & Container Information
            </h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-x-8 gap-y-2 text-xs">
              <div><span className="text-slate-500">Manufacturer:</span> <span className="font-medium text-slate-900">{report.manufacturer_name || report.manufacturer || '-'}</span></div>
              <div><span className="text-slate-500">Final Destination:</span> <span className="font-medium text-slate-900">{report.final_destination || '-'}</span></div>
              <div><span className="text-slate-500">Driver Name & Tel#:</span> <span className="font-medium text-slate-900">{report.driver_info || report.driver_name || '-'}</span></div>
              <div><span className="text-slate-500">Country:</span> <span className="font-medium text-slate-900">{report.country || '-'}</span></div>
              <div><span className="text-slate-500">Trailer / Truck No.:</span> <span className="font-medium text-slate-900">{report.trailer_no || report.truck_no || '-'}</span></div>
              <div><span className="text-slate-500">Vendor Booking / TP#:</span> <span className="font-medium text-slate-900">{report.booking_tp || report.tp_no || '-'}</span></div>
              <div><span className="text-slate-500">Equipment # / Seal:</span> <span className="font-medium text-slate-900">{[report.equipment_no, report.seal_no].filter(Boolean).join(' / ') || '-'}</span></div>
              <div><span className="text-slate-500">Ex-Factory Date:</span> <span className="font-medium text-slate-900">{report.ex_factory_date || '-'}</span></div>
              <div><span className="text-slate-500">Equipment Type:</span> <span className="font-medium text-slate-900">{report.equipment_type || '-'}</span></div>
              <div><span className="text-slate-500">Total Cartons:</span> <span className="font-medium text-slate-900">{report.carton_qty ?? report.total_ctns ?? '-'}</span></div>
            </div>
          </div>

          {renderChecklist('II. Container / Truck Inspection Checklist', checklistII)}
          {renderChecklist('III. Loading & Seal Inspection Checklist', checklistIII)}

          {photoUrls.length > 0 && (
            <div className="mt-6">
              <h2 className="text-sm font-bold uppercase tracking-wide text-slate-800 border-b border-slate-300 pb-1.5 mb-3">
                Inspection Photos ({photoUrls.length})
              </h2>
              <div className="grid grid-cols-2 md:grid-cols-3 gap-3">
                {photoUrls.map((url, idx) => (
                  <a key={idx} href={url} target="_blank" rel="noreferrer" className="block border border-slate-200 rounded-lg overflow-hidden">
                    <img src={url} alt={`EIR Photo ${idx + 1}`} className="w-full h-44 object-cover" />
                  </a>
                ))}
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}