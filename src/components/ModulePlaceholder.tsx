export default function ModulePlaceholder({
  title,
  moduleNo,
  description,
}: {
  title: string;
  moduleNo?: number;
  description: string;
}) {
  return (
    <div className="p-6 md:p-8 max-w-4xl">
      <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-8">
        {moduleNo !== undefined && (
          <div className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-blue-50 text-blue-700 border border-blue-200 mb-3">
            Module {moduleNo} / 8
          </div>
        )}
        <h1 className="text-2xl font-bold text-slate-900">{title}</h1>
        <p className="text-sm text-slate-600 mt-2">{description}</p>
        <div className="mt-6 p-4 rounded-lg bg-slate-50 border border-dashed border-slate-300 text-xs text-slate-500">
          Khung chờ sẵn — sẵn sàng kết nối dữ liệu từ <b>Order Summary</b> &amp; <b>Supabase</b> ở bước tiếp theo.
        </div>
      </div>
    </div>
  );
}
