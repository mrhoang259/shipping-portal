'use client';

import React, { useEffect, useState } from 'react';
import { useParams } from 'next/navigation';
import { createClient } from '@supabase/supabase-js';
import { AlertCircle, Loader2 } from 'lucide-react';
import { EirTemplatePreview, EirPrintStyles } from '@/app/equipment-inspection/page';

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

  return (
    <div className="min-h-screen bg-slate-100">
      <EirPrintStyles />
      <EirTemplatePreview
        report={report}
        templateTitle="EQUIPMENT INSPECTION REPORT FORM"
        onClose={() => {}}
      />
    </div>
  );
}