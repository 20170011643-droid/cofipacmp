import React, { useEffect, useMemo, useState } from "react";
import * as XLSX from "xlsx";

const PRODUCTS = ["Milo", "MMS", "Nestea", "N-Classic", "RS"];
const POSITIONS = [
  "Tipper",
  "Filling Machine Operator",
  "Line Supervisor",
  "Rebagger",
  "Flavor Weigher",
  "X-Ray Operator",
];
const SHIFTS = [
  { key: "D", name: "Day", label: "06:00–14:00", startHour: 6, endHour: 14 },
  { key: "S", name: "Swing", label: "14:00–22:00", startHour: 14, endHour: 22 },
  { key: "N", name: "Night", label: "22:00–06:00", startHour: 22, endHour: 30 },
];
const STORAGE_KEY = "cofipac_scheduler_v1";

function uid() {
  return Math.random().toString(36).slice(2, 10);
}

const defaultSeedEmployees = [
  { id: uid(), name: "Ana Cruz", product: "Milo", position: "Tipper", cycleAnchorDay: 1, startingShiftIndex: 0, isReliever: false },
  { id: uid(), name: "Ben Dela Cruz", product: "Milo", position: "Filling Machine Operator", cycleAnchorDay: 2, startingShiftIndex: 0, isReliever: false },
  { id: uid(), name: "Cara Lim", product: "Milo", position: "Line Supervisor", cycleAnchorDay: 3, startingShiftIndex: 1, isReliever: true },
  { id: uid(), name: "Dino Ramos", product: "MMS", position: "Tipper", cycleAnchorDay: 1, startingShiftIndex: 1, isReliever: false },
  { id: uid(), name: "Ella Tan", product: "MMS", position: "Flavor Weigher", cycleAnchorDay: 4, startingShiftIndex: 2, isReliever: true },
  { id: uid(), name: "Faye Ong", product: "Nestea", position: "X-Ray Operator", cycleAnchorDay: 6, startingShiftIndex: 0, isReliever: false },
  { id: uid(), name: "Gio Yap", product: "N-Classic", position: "Rebagger", cycleAnchorDay: 5, startingShiftIndex: 2, isReliever: false },
  { id: uid(), name: "Hana Sy", product: "RS", position: "Line Supervisor", cycleAnchorDay: 2, startingShiftIndex: 1, isReliever: true },
];

function formatDateKey(date) {
  return date.toISOString().slice(0, 10);
}

function getDaysInMonth(year, month) {
  return new Date(year, month + 1, 0).getDate();
}

function getMonthDates(year, month) {
  const days = getDaysInMonth(year, month);
  return Array.from({ length: days }, (_, i) => new Date(year, month, i + 1));
}

function getShiftChangeGapHours(prevShiftIndex, nextShiftIndex) {
  const prev = SHIFTS[prevShiftIndex];
  const next = SHIFTS[nextShiftIndex];
  return next.startHour + 48 - prev.endHour;
}

function getScheduleForDate(employee, date) {
  const dayOfMonth = date.getDate();
  const anchor = Math.max(1, Math.min(7, Number(employee.cycleAnchorDay || 1)));
  const offset = dayOfMonth - anchor;
  const normalized = ((offset % 7) + 7) % 7;
  const cyclesPassed = Math.floor((dayOfMonth - anchor) / 7);
  const safeCycles = Number.isFinite(cyclesPassed) ? Math.max(0, cyclesPassed) : 0;

  if (normalized === 6) {
    const previousShiftIndex = (employee.startingShiftIndex + safeCycles) % SHIFTS.length;
    const nextShiftIndex = (previousShiftIndex + 1) % SHIFTS.length;
    return {
      code: "R",
      label: "Rest",
      shiftName: "Rest Day",
      shiftIndex: null,
      gapHoursAfterRest: getShiftChangeGapHours(previousShiftIndex, nextShiftIndex),
    };
  }

  const shiftIndex = (employee.startingShiftIndex + safeCycles) % SHIFTS.length;
  return {
    code: SHIFTS[shiftIndex].key,
    label: SHIFTS[shiftIndex].label,
    shiftName: SHIFTS[shiftIndex].name,
    shiftIndex,
    gapHoursAfterRest: null,
  };
}

function resolveReliever({ absentEmployee, employees, absencesByDate, dateKey }) {
  const absentMap = absencesByDate[dateKey] || {};

  const sameProduct = employees.find(
    (candidate) =>
      candidate.id !== absentEmployee.id &&
      candidate.position === absentEmployee.position &&
      candidate.product === absentEmployee.product &&
      candidate.isReliever &&
      !absentMap[candidate.id]
  );
  if (sameProduct) return sameProduct;

  const crossProduct = employees.find(
    (candidate) =>
      candidate.id !== absentEmployee.id &&
      candidate.position === absentEmployee.position &&
      candidate.isReliever &&
      !absentMap[candidate.id]
  );
  if (crossProduct) return crossProduct;

  return (
    employees.find(
      (candidate) =>
        candidate.id !== absentEmployee.id &&
        candidate.position === absentEmployee.position &&
        !absentMap[candidate.id]
    ) || null
  );
}

function buildWorkbook(products, employees, monthDates, absencesByDate, selectedYear, selectedMonth) {
  const wb = XLSX.utils.book_new();

  products.forEach((product) => {
    const productEmployees = employees.filter((e) => e.product === product);
    const rows = [];
    const focusDate = new Date(selectedYear, selectedMonth, 1);
    const dateKey = formatDateKey(focusDate);
    const absences = absencesByDate[dateKey] || {};

    rows.push([`${product} Dashboard`]);
    rows.push(["Month", focusDate.toLocaleString("en-US", { month: "long", year: "numeric" })]);
    rows.push(["Currently Working", productEmployees.filter((e) => getScheduleForDate(e, focusDate).code !== "R" && !absences[e.id]).length]);
    rows.push(["Absent", productEmployees.filter((e) => absences[e.id]).length]);
    rows.push(["On Rest Day", productEmployees.filter((e) => getScheduleForDate(e, focusDate).code === "R").length]);
    rows.push([]);
    rows.push(["Employee", "Position", "Reliever Pool", ...monthDates.map((d) => d.getDate())]);

    productEmployees.forEach((employee) => {
      const row = [employee.name, employee.position, employee.isReliever ? "Yes" : "No"];
      monthDates.forEach((date) => {
        const currentKey = formatDateKey(date);
        const currentAbsences = absencesByDate[currentKey] || {};
        const sched = getScheduleForDate(employee, date);
        if (currentAbsences[employee.id]) {
          const reliever = resolveReliever({ absentEmployee: employee, employees, absencesByDate, dateKey: currentKey });
          row.push(reliever ? `ABS → ${reliever.name}` : "ABS");
        } else {
          row.push(sched.code === "R" ? "REST" : sched.code);
        }
      });
      rows.push(row);
    });

    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, product.slice(0, 31));
  });

  return wb;
}

function pillClass(type) {
  switch (type) {
    case "working":
      return "bg-emerald-500/15 text-emerald-200 border border-emerald-400/30";
    case "absent":
      return "bg-rose-500/15 text-rose-200 border border-rose-400/30";
    case "rest":
      return "bg-amber-500/15 text-amber-200 border border-amber-400/30";
    default:
      return "bg-white/10 text-white border border-white/10";
  }
}

function StatCard({ title, value, subtitle, progress, tone = "violet" }) {
  const ringColor = tone === "rose" ? "from-rose-500 to-rose-300" : tone === "amber" ? "from-amber-500 to-amber-300" : "from-[#5b0aa0] to-[#a56bff]";
  return (
    <div className="rounded-[28px] bg-white p-5 shadow-sm">
      <div className="flex items-center justify-between gap-4">
        <div>
          <div className="text-sm text-slate-500">{title}</div>
          <div className="mt-2 text-4xl font-bold text-[#3f145f]">{String(value).padStart(2, "0")}</div>
          <div className="mt-2 text-sm text-slate-500">{subtitle}</div>
        </div>
        <div className="relative grid h-24 w-24 place-items-center rounded-full bg-slate-100">
          <div className={`absolute inset-0 rounded-full bg-gradient-to-br ${ringColor} opacity-20`} />
          <svg viewBox="0 0 100 100" className="h-24 w-24 -rotate-90">
            <circle cx="50" cy="50" r="36" fill="none" stroke="#e7dff4" strokeWidth="10" />
            <circle cx="50" cy="50" r="36" fill="none" stroke="url(#grad)" strokeWidth="10" strokeLinecap="round" strokeDasharray={`${(progress / 100) * 226} 226`} />
            <defs>
              <linearGradient id="grad" x1="0%" x2="100%" y1="0%" y2="100%">
                <stop offset="0%" stopColor="#5b0aa0" />
                <stop offset="100%" stopColor="#a56bff" />
              </linearGradient>
            </defs>
          </svg>
          <span className="relative text-sm font-bold text-[#3f145f]">{progress}%</span>
        </div>
      </div>
    </div>
  );
}

function SummaryBlock({ title, items, emptyText, type }) {
  return (
    <div>
      <div className="mb-2 text-sm font-semibold text-slate-700">{title}</div>
      <div className="flex flex-wrap gap-2">
        {items.length === 0 ? (
          <div className="rounded-full bg-slate-100 px-3 py-2 text-xs text-slate-500">{emptyText}</div>
        ) : (
          items.map((item) => (
            <span key={item} className={`rounded-full px-3 py-2 text-xs ${pillClass(type)}`}>
              {item}
            </span>
          ))
        )}
      </div>
    </div>
  );
}

function Legend() {
  return (
    <div className="flex flex-wrap gap-2 text-xs">
      <span className="rounded-full bg-violet-100 px-3 py-2 text-violet-700">D / S / N = Assigned Shift</span>
      <span className="rounded-full bg-amber-100 px-3 py-2 text-amber-700">REST = 7th day</span>
      <span className="rounded-full bg-rose-100 px-3 py-2 text-rose-700">ABS = Absent</span>
    </div>
  );
}

export default function App() {
  const now = new Date();
  const [selectedProduct, setSelectedProduct] = useState(PRODUCTS[0]);
  const [selectedYear, setSelectedYear] = useState(now.getFullYear());
  const [selectedMonth, setSelectedMonth] = useState(now.getMonth());
  const [search, setSearch] = useState("");
  const [employees, setEmployees] = useState(defaultSeedEmployees);
  const [absencesByDate, setAbsencesByDate] = useState({});
  const [form, setForm] = useState({ name: "", product: PRODUCTS[0], position: POSITIONS[0], cycleAnchorDay: 1, startingShiftIndex: 0, isReliever: false });

  useEffect(() => {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (!saved) return;
    try {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed.employees)) setEmployees(parsed.employees);
      if (parsed.absencesByDate && typeof parsed.absencesByDate === "object") setAbsencesByDate(parsed.absencesByDate);
    } catch (error) {
      console.error("Unable to load saved scheduler data", error);
    }
  }, []);

  useEffect(() => {
    localStorage.setItem(STORAGE_KEY, JSON.stringify({ employees, absencesByDate }));
  }, [employees, absencesByDate]);

  const monthDates = useMemo(() => getMonthDates(selectedYear, selectedMonth), [selectedYear, selectedMonth]);
  const focusDate = monthDates[0] || new Date(selectedYear, selectedMonth, 1);
  const focusDateKey = formatDateKey(focusDate);

  const filteredEmployees = useMemo(() => employees.filter((e) => e.product === selectedProduct && `${e.name} ${e.position}`.toLowerCase().includes(search.toLowerCase())), [employees, selectedProduct, search]);

  const productSummary = useMemo(() => {
    const productEmployees = employees.filter((e) => e.product === selectedProduct);
    const absences = absencesByDate[focusDateKey] || {};
    const absentList = productEmployees.filter((e) => absences[e.id]);
    const restList = productEmployees.filter((e) => getScheduleForDate(e, focusDate).code === "R");
    const workingList = productEmployees.filter((e) => getScheduleForDate(e, focusDate).code !== "R" && !absences[e.id]);
    const relieving = absentList.map((absentEmployee) => ({ absent: absentEmployee, reliever: resolveReliever({ absentEmployee, employees, absencesByDate, dateKey: focusDateKey }) }));
    return { workingList, absentList, restList, relieving };
  }, [employees, selectedProduct, focusDate, focusDateKey, absencesByDate]);

  const addEmployee = () => {
    if (!form.name.trim()) return;
    setEmployees((prev) => [...prev, { id: uid(), name: form.name.trim(), product: form.product, position: form.position, cycleAnchorDay: Number(form.cycleAnchorDay), startingShiftIndex: Number(form.startingShiftIndex), isReliever: Boolean(form.isReliever) }]);
    setForm((prev) => ({ ...prev, name: "" }));
  };

  const removeEmployee = (employeeId) => {
    setEmployees((prev) => prev.filter((e) => e.id !== employeeId));
    setAbsencesByDate((prev) => {
      const next = { ...prev };
      Object.keys(next).forEach((dateKey) => {
        if (next[dateKey]?.[employeeId]) {
          const cloned = { ...next[dateKey] };
          delete cloned[employeeId];
          next[dateKey] = cloned;
        }
      });
      return next;
    });
  };

  const toggleAbsence = (employeeId, dateKey) => {
    setAbsencesByDate((prev) => {
      const current = prev[dateKey] || {};
      const nextDate = { ...current, [employeeId]: !current[employeeId] };
      if (!nextDate[employeeId]) delete nextDate[employeeId];
      return { ...prev, [dateKey]: nextDate };
    });
  };

  const exportExcel = () => {
    const workbook = buildWorkbook(PRODUCTS, employees, monthDates, absencesByDate, selectedYear, selectedMonth);
    const monthLabel = new Date(selectedYear, selectedMonth).toLocaleString("en-US", { month: "long", year: "numeric" });
    XLSX.writeFile(workbook, `COFIPAC_Scheduler_${monthLabel.replace(/\s+/g, "_")}.xlsx`);
  };

  return (
    <div className="min-h-screen bg-[#12061f] text-white">
      <style>{`@media print { body { background: white !important; } .no-print { display: none !important; } .print-area { overflow: visible !important; } table { font-size: 10px; } }`}</style>
      <div className="grid min-h-screen lg:grid-cols-[280px_1fr]">
        <aside className="no-print border-r border-white/10 bg-gradient-to-b from-[#4b0079] to-[#220033] p-6">
          <div className="mb-8"><div className="text-sm text-white/70">Welcome</div><h1 className="mt-1 text-2xl font-bold tracking-wide">COFIPAC</h1><p className="mt-2 text-sm text-white/70">Automated Work Scheduler</p></div>
          <div className="rounded-3xl bg-white/5 p-4 backdrop-blur"><div className="mb-3 text-xs uppercase tracking-[0.2em] text-white/60">Products</div><div className="space-y-2">{PRODUCTS.map((product) => <button key={product} onClick={() => { setSelectedProduct(product); setForm((prev) => ({ ...prev, product })); }} className={`w-full rounded-2xl px-4 py-3 text-left transition ${selectedProduct === product ? "bg-white text-[#4b0079] shadow-lg" : "bg-white/5 text-white hover:bg-white/10"}`}>{product}</button>)}</div></div>
          <div className="mt-6 rounded-3xl bg-white/5 p-4">
            <div className="mb-3 text-xs uppercase tracking-[0.2em] text-white/60">Month Setup</div>
            <div className="grid grid-cols-2 gap-3">
              <select value={selectedMonth} onChange={(e) => setSelectedMonth(Number(e.target.value))} className="rounded-2xl border border-white/10 bg-white/10 px-3 py-3 text-sm text-white outline-none">{Array.from({ length: 12 }, (_, i) => <option key={i} value={i} className="text-black">{new Date(2000, i, 1).toLocaleString("en-US", { month: "long" })}</option>)}</select>
              <input type="number" value={selectedYear} onChange={(e) => setSelectedYear(Number(e.target.value) || now.getFullYear())} className="rounded-2xl border border-white/10 bg-white/10 px-3 py-3 text-sm text-white outline-none" />
            </div>
            <div className="mt-4 flex gap-2"><button onClick={exportExcel} className="flex-1 rounded-2xl bg-white px-4 py-3 text-sm font-semibold text-[#4b0079]">Export Excel</button><button onClick={() => window.print()} className="rounded-2xl bg-white/10 px-4 py-3 text-sm">Print</button></div>
          </div>
        </aside>
        <main className="print-area bg-[#f5f2fa] text-slate-900">
          <div className="no-print border-b border-slate-200 bg-white/70 px-6 py-5 backdrop-blur"><div className="flex flex-col gap-4 xl:flex-row xl:items-center xl:justify-between"><div><div className="text-sm text-slate-500">Dashboard</div><div className="text-2xl font-bold text-[#3f145f]">{selectedProduct} Production Scheduler</div></div><input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search employee or position" className="rounded-full border border-slate-200 bg-slate-100 px-4 py-3 text-sm outline-none" /></div></div>
          <div className="space-y-6 p-6">
            <section className="grid gap-4 xl:grid-cols-3"><StatCard title="Currently Working" value={productSummary.workingList.length} subtitle="Scheduled and not marked absent" progress={Math.min(100, productSummary.workingList.length * 10)} /><StatCard title="Absent" value={productSummary.absentList.length} subtitle="Marked absent on selected day" progress={Math.min(100, productSummary.absentList.length * 15)} tone="rose" /><StatCard title="On Rest Day" value={productSummary.restList.length} subtitle="6-on / 1-off cycle" progress={Math.min(100, productSummary.restList.length * 12)} tone="amber" />
            <section className="grid gap-6 xl:grid-cols-[1.15fr_0.85fr]">
              <div className="rounded-[30px] bg-white p-5 shadow-sm"><div className="mb-4"><h2 className="text-lg font-bold text-[#3f145f]">Add Employee</h2><p className="text-sm text-slate-500">Use dropdowns for product line and position.</p></div><div className="grid gap-3 md:grid-cols-2 xl:grid-cols-3"><input value={form.name} onChange={(e) => setForm((prev) => ({ ...prev, name: e.target.value }))} placeholder="Employee name" className="rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3 text-sm outline-none" /><select value={form.product} onChange={(e) => setForm((prev) => ({ ...prev, product: e.target.value }))} className="rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3 text-sm outline-none">{PRODUCTS.map((product) => <option key={product} value={product}>{product}</option>)}</select><select value={form.position} onChange={(e) => setForm((prev) => ({ ...prev, position: e.target.value }))} className="rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3 text-sm outline-none">{POSITIONS.map((position) => <option key={position} value={position}>{position}</option>)}</select><input type="number" min="1" max="7" value={form.cycleAnchorDay} onChange={(e) => setForm((prev) => ({ ...prev, cycleAnchorDay: e.target.value }))} className="rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3 text-sm outline-none" placeholder="Cycle anchor day" /><select value={form.startingShiftIndex} onChange={(e) => setForm((prev) => ({ ...prev, startingShiftIndex: e.target.value }))} className="rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3 text-sm outline-none">{SHIFTS.map((shift, index) => <option key={shift.key} value={index}>{shift.name} ({shift.label})</option>)}</select><label className="flex items-center gap-3 rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3 text-sm"><input type="checkbox" checked={form.isReliever} onChange={(e) => setForm((prev) => ({ ...prev, isReliever: e.target.checked }))} />Reliever pool</label></div><div className="mt-4 flex flex-wrap gap-3"><button onClick={addEmployee} className="rounded-2xl bg-[#5b0aa0] px-5 py-3 text-sm font-semibold text-white">Add Employee</button><div className="rounded-2xl bg-slate-100 px-4 py-3 text-sm text-slate-600">Rule used: 6 consecutive workdays, rest on 7th, then rotate to next shift.</div></div></div>
              <div className="rounded-[30px] bg-white p-5 shadow-sm"><div className="mb-4"><h2 className="text-lg font-bold text-[#3f145f]">Daily Summary</h2><p className="text-sm text-slate-500">Based on {focusDate.toLocaleDateString()}</p></div><div className="space-y-4"><SummaryBlock title="Absent Employees" items={productSummary.absentList.map((e) => e.name)} emptyText="No absences marked" type="absent" /><SummaryBlock title="On Rest Day" items={productSummary.restList.map((e) => e.name)} emptyText="No one on rest today" type="rest" /><div><div className="mb-2 text-sm font-semibold text-slate-700">Reliever Assignment</div><div className="space-y-2">{productSummary.relieving.length === 0 ? <div className="rounded-2xl bg-slate-50 px-4 py-3 text-sm text-slate-500">No relief assignment needed.</div> : productSummary.relieving.map((item) => <div key={item.absent.id} className="rounded-2xl bg-slate-50 px-4 py-3 text-sm"><span className="font-semibold">{item.absent.name}</span><span className="text-slate-500"> ({item.absent.position}) → </span><span className="font-semibold text-[#5b0aa0]">{item.reliever ? item.reliever.name : "No reliever found"}</span></div>)}</div></div></div></div>
            </section>
            <section className="rounded-[30px] bg-white p-5 shadow-sm"><div className="mb-4 flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between"><div><h2 className="text-lg font-bold text-[#3f145f]">Monthly Schedule Table</h2><p className="text-sm text-slate-500">One full month for {selectedProduct}. Mark absences directly in the table.</p></div><Legend /></div><div className="overflow-auto rounded-3xl border border-slate-200"><table className="min-w-full border-collapse text-sm"><thead className="sticky top-0 bg-[#efe8f8] text-[#3f145f]"><tr><th className="border-b border-r border-slate-200 px-3 py-3 text-left">Employee</th><th className="border-b border-r border-slate-200 px-3 py-3 text-left">Position</th><th className="border-b border-r border-slate-200 px-3 py-3 text-left">Shift Cycle</th>{monthDates.map((date) => <th key={formatDateKey(date)} className="border-b border-r border-slate-200 px-2 py-3 text-center min-w-[72px]"><div>{date.getDate()}</div><div className="text-[10px] font-normal text-slate-500">{date.toLocaleDateString("en-US", { weekday: "short" })}</div></th>)}<th className="border-b border-slate-200 px-3 py-3 text-left">Actions</th></tr></thead><tbody>{filteredEmployees.length === 0 ? <tr><td colSpan={monthDates.length + 4} className="px-4 py-8 text-center text-slate-500">No employees found for this product.</td></tr> : filteredEmployees.map((employee) => <tr key={employee.id} className="odd:bg-white even:bg-slate-50/50"><td className="border-r border-t border-slate-200 px-3 py-3 font-semibold">{employee.name}</td><td className="border-r border-t border-slate-200 px-3 py-3">{employee.position}</td><td className="border-r border-t border-slate-200 px-3 py-3 text-xs text-slate-600">Start: {SHIFTS[employee.startingShiftIndex]?.name}<br />Anchor: Day {employee.cycleAnchorDay}{employee.isReliever ? <div className="mt-1 font-semibold text-[#5b0aa0]">Reliever</div> : null}</td>{monthDates.map((date) => { const dateKey = formatDateKey(date); const schedule = getScheduleForDate(employee, date); const isAbsent = Boolean(absencesByDate[dateKey]?.[employee.id]); const reliever = isAbsent ? resolveReliever({ absentEmployee: employee, employees, absencesByDate, dateKey }) : null; return <td key={dateKey} className="border-r border-t border-slate-200 px-1 py-2 text-center align-top"><button onClick={() => toggleAbsence(employee.id, dateKey)} className={`w-full rounded-xl px-2 py-2 text-[11px] font-semibold transition ${isAbsent ? "bg-rose-100 text-rose-700" : schedule.code === "R" ? "bg-amber-100 text-amber-700" : "bg-violet-100 text-violet-700 hover:bg-violet-200"}`}>{isAbsent ? "ABS" : schedule.code === "R" ? "REST" : schedule.code}</button><div className="mt-1 text-[10px] text-slate-500">{isAbsent ? reliever ? `→ ${reliever.name.split(" ")[0]}` : "No reliever" : schedule.code === "R" ? `${schedule.gapHoursAfterRest}h gap` : schedule.label}</div></td>; })}<td className="border-t border-slate-200 px-3 py-3"><button onClick={() => removeEmployee(employee.id)} className="rounded-xl bg-rose-500/10 px-3 py-2 text-xs font-semibold text-rose-700">Remove</button></td></tr>)}</tbody></table></div></section>
          </div>
        </main>
      </div>
    </div>
  );
}
