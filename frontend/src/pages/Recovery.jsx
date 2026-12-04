import { useEffect, useState } from "react";
import apiClient from "../api/client";
import { useAuth } from "../context/AuthContext";
import { readFacility, saveFacility } from "../utils/facility";
import useFacilityDefault from "../hooks/useFacilityDefault";

const fmtMoney = (n) => (n == null ? "—" : Number(n).toLocaleString("en-GB", { maximumFractionDigits: 0 }));
const fmtNum = (n) => (n == null ? "—" : Number(n).toLocaleString("en-GB"));
const fmtPct = (n) => (n == null ? "—" : `${n}%`);
const fmtMonth = (m) => new Date(`${m}-01T00:00:00`).toLocaleDateString("en-GB", { month: "short", year: "numeric" });

// one stacked bar: recovered / still being chased / lost, as shares of the money first denied
function Split({ r }) {
  const d = r.first_denied || 0;
  if (!d) return null;
  const w = (v) => `${Math.max(0, (100 * v) / d)}%`;
  return (
    <div className="flex h-2 w-40 overflow-hidden rounded bg-slate-100" title={`Recovered ${fmtMoney(r.recovered)} · In progress ${fmtMoney(r.in_progress)} · Lost ${fmtMoney(r.lost)}`}>
      <div className="bg-emerald-500" style={{ width: w(r.recovered) }} />
      <div className="bg-amber-400" style={{ width: w(r.in_progress) }} />
      <div className="bg-rose-400" style={{ width: w(r.lost) }} />
    </div>
  );
}

function Rows({ rows, label, keyOf, nameOf }) {
  return (
    <div className="gh-card overflow-hidden">
      <div className="border-b border-slate-100 px-4 py-3">
        <h2 className="font-semibold text-slate-800">{label}</h2>
      </div>
      <div className="overflow-x-auto">
        <table className="min-w-full text-[13px]">
          <thead className="bg-slate-50 text-xs uppercase text-slate-500">
            <tr>
              <th className="px-3 py-2 text-left">{label.startsWith("By month") ? "Treatment month" : "Facility"}</th>
              <th className="px-3 py-2 text-right">Claims denied</th>
              <th className="px-3 py-2 text-right">First denied</th>
              <th className="px-3 py-2 text-right">Recovered</th>
              <th className="px-3 py-2 text-right">Rate</th>
              <th className="px-3 py-2 text-right">In progress</th>
              <th className="px-3 py-2 text-right">Lost</th>
              <th className="px-3 py-2" />
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {rows.map((r) => (
              <tr key={keyOf(r)}>
                <td className="px-3 py-2 font-medium text-slate-800">{nameOf(r)}</td>
                <td className="px-3 py-2 text-right">{fmtNum(r.n)} <span className="block text-xs text-slate-400">{fmtNum(r.rec_n)} recovered</span></td>
                <td className="px-3 py-2 text-right">{fmtMoney(r.first_denied)}</td>
                <td className="px-3 py-2 text-right font-semibold text-emerald-700">{fmtMoney(r.recovered)}</td>
                <td className="px-3 py-2 text-right">{fmtPct(r.rate)}</td>
                <td className="px-3 py-2 text-right text-amber-700">{fmtMoney(r.in_progress)}</td>
                <td className="px-3 py-2 text-right text-rose-700">{fmtMoney(r.lost)}</td>
                <td className="px-3 py-2"><Split r={r} /></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

export default function Recovery() {
  const { user } = useAuth() || {};
  const isAdmin = user?.role === "admin" || !user?.facility_id;
  const [facilities, setFacilities] = useState([]);
  const [facilityId, setFacilityId] = useState(() => (isAdmin ? readFacility("") : String(user?.facility_id || "")));
  const isSuperAdmin = useFacilityDefault(facilities, facilityId, setFacilityId);
  const [months, setMonths] = useState(12);
  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(null);

  useEffect(() => {
    if (!isAdmin) return;
    apiClient.get("/facilities")
      .then((r) => setFacilities(r.data.filter((f) => f.facility_code !== "GHAF-001")))
      .catch(() => {});
  }, [isAdmin]);

  useEffect(() => {
    if (isAdmin && facilityId) saveFacility(facilityId);
    setLoading(true); setError(null);
    const q = new URLSearchParams({ months: String(months) });
    if (facilityId) q.set("facility_id", facilityId);
    apiClient.get(`/recovery?${q}`, { timeout: 180000 })
      .then((r) => setData(r.data))
      .catch((e) => setError(e.response?.data?.detail || "Couldn't load the recovery tracker."))
      .finally(() => setLoading(false));
  }, [facilityId, months, isAdmin]);

  const t = data?.total;
  return (
    <div className="space-y-4">
      <div>
        <h1 className="text-xl font-semibold text-slate-800">Recovery tracker</h1>
        <p className="text-sm text-slate-500">
          Of the money denied on the first remittance, how much came back through resubmission and reconciliation.
          Months are original treatment dates.
        </p>
      </div>

      <div className="flex flex-wrap items-end gap-3">
        {isAdmin && (
          <label className="flex flex-col gap-1 text-xs text-slate-600">
            Facility
            <select className="gh-input min-w-[240px]" value={facilityId} onChange={(e) => setFacilityId(e.target.value)}>
              {isSuperAdmin && <option value="">All facilities</option>}
              {facilities.map((f) => <option key={f.id} value={f.id}>{f.facility_name}</option>)}
            </select>
          </label>
        )}
        <label className="flex flex-col gap-1 text-xs text-slate-600">
          Treated in the last
          <select className="gh-input" value={months} onChange={(e) => setMonths(Number(e.target.value))}>
            {[3, 6, 12, 24].map((m) => <option key={m} value={m}>{m} months</option>)}
          </select>
        </label>
        {loading && <span className="pb-2 text-xs text-slate-500">Loading…</span>}
      </div>

      {error && <div className="gh-card border-red-200 bg-red-50 p-3 text-sm text-red-700">{error}</div>}

      {t && (
        <div className="grid grid-cols-2 gap-3 md:grid-cols-5">
          {[
            ["First denied", fmtMoney(t.first_denied), `${fmtNum(t.n)} claims`],
            ["Recovered", fmtMoney(t.recovered), `${fmtNum(t.rec_n)} claims`, "text-emerald-700"],
            ["Recovery rate", fmtPct(t.rate), "of the money first denied"],
            ["In progress", fmtMoney(t.in_progress), "still being chased", "text-amber-700"],
            ["Lost", fmtMoney(t.lost), "final rejection", "text-rose-700"],
          ].map(([k, v, s, c]) => (
            <div key={k} className="gh-card p-4">
              <p className="gh-eyebrow">{k}</p>
              <p className={`mt-1 text-lg font-semibold ${c || "text-slate-800"}`}>{v}</p>
              <p className="text-xs text-slate-500">{s}</p>
            </div>
          ))}
        </div>
      )}

      {data && !facilityId && data.facilities.length > 1 && (
        <Rows rows={data.facilities} label="By facility" keyOf={(r) => r.facility_id} nameOf={(r) => r.facility} />
      )}
      {data && <Rows rows={data.months} label="By month" keyOf={(r) => r.month} nameOf={(r) => fmtMonth(r.month)} />}

      <p className="text-xs text-slate-500">
        First denied = claim net minus what the first remittance paid. Recovered = paid on later remittances, capped at
        that amount. In progress and Lost use the same rules as the Dashboard. Recent months look low because their
        resubmissions are still waiting for a reply.
      </p>
    </div>
  );
}
