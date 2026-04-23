import { useState, useEffect, useMemo, useCallback, useRef } from "react";
import { useParams } from "react-router-dom";
import {
  Save, X, Plus, Trash2, ChevronRight, Calendar,
  Users, Truck, Box, Sparkles, Info,
} from "lucide-react";
import { cn } from "@/lib/cn";
import { fmt } from "@/lib/format";

const mL = (n) => `T${n}`; // month label helper

// ─────────────────────────────────────────────────────────────────────────
// Estimate project duration from M2 labor data
// Uses: total labor-days ÷ (assumed crew × 26 days/month)
// ─────────────────────────────────────────────────────────────────────────
function estimateDuration(database) {
  if (!database) return 10;
  const bangNC = database.bang_nc || [];
  const bangMay = database.bang_may || [];
  const bangCT = database.bang_ct || [];

  // Sum total labor-days from bang_nc
  const totalLaborDays = bangNC.reduce((s, r) => s + (r.tong_so_cong || 0), 0);
  // Sum total machine-shifts from bang_may
  const totalMachineShifts = bangMay.reduce((s, r) => s + (r.tong_so_ca || 0), 0);
  // Number of work items
  const ctCount = bangCT.length;

  let months = 10;

  if (totalLaborDays > 0) {
    // Assume crew of 20 workers, 26 working days/month
    const CREW = 20;
    const DAYS_PER_MONTH = 26;
    months = Math.ceil(totalLaborDays / (CREW * DAYS_PER_MONTH));
  } else if (totalMachineShifts > 0) {
    // Assume 3 machines, 26 shifts/month
    months = Math.ceil(totalMachineShifts / (3 * 26));
  } else if (ctCount > 0) {
    // Fallback: ~3 CT/month
    months = Math.ceil(ctCount / 3);
  }

  // Clamp: 3 – 60 months
  return Math.max(3, Math.min(60, months));
}

// ─────────────────────────────────────────────────────────────────────────
export default function PlanningDashboard() {
  const { projectId } = useParams();
  const [loading, setLoading] = useState(true);
  const [database, setDatabase] = useState(null);
  const [totalMonths, setTotalMonths] = useState(10);
  const [suggestedMonths, setSuggestedMonths] = useState(null);
  const [tasks, setTasks] = useState([]);
  const [editingTask, setEditingTask] = useState(null);
  const [saving, setSaving] = useState(false);

  const loadDB = useCallback(async () => {
    if (!window.storage) return null;
    for (const key of ["module2:database", "module2:latest", "m2:database"]) {
      try {
        const raw = await window.storage.get(key);
        if (raw?.value) {
          const p = JSON.parse(raw.value);
          if (p?.bang_ct || p?.cong_tac_list) return p;
        }
      } catch (_) {}
    }
    try {
      const all = await window.storage.list("");
      for (const key of (all?.keys || [])) {
        try {
          const raw = await window.storage.get(key);
          if (raw?.value) {
            const p = JSON.parse(raw.value);
            if (p?.bang_ct || p?.cong_tac_list) return p;
          }
        } catch (_) {}
      }
    } catch (_) {}
    return null;
  }, []);

  useEffect(() => {
    (async () => {
      try {
        const db = await loadDB();
        if (db) {
          setDatabase(db);
          const est = estimateDuration(db);
          setSuggestedMonths(est);

          const schedRaw = await window.storage.get("module3:planning");
          if (schedRaw?.value) {
            const sched = JSON.parse(schedRaw.value);
            setTotalMonths(sched.totalMonths || est);
            if (sched.tasks?.length) { setTasks(sched.tasks); setLoading(false); return; }
          } else {
            setTotalMonths(est);
          }
          // Auto-generate
          const ctList = getCTList(db);
          if (ctList.length > 0) setTasks(generateTasks(ctList, est, db));
        } else {
          const schedRaw = await window.storage.get("module3:planning");
          if (schedRaw?.value) {
            const sched = JSON.parse(schedRaw.value);
            setTotalMonths(sched.totalMonths || 10);
            if (sched.tasks?.length) setTasks(sched.tasks);
          }
        }
      } catch (e) { console.error(e); }
      finally { setLoading(false); }
    })();
  }, [loadDB]);

  const connectM2 = useCallback(async () => {
    setSaving(true);
    try {
      const db = await loadDB();
      if (!db) { alert("❌ Không tìm thấy M2. Vào M2 → tab Export → bấm '💾 Lưu Storage'"); setSaving(false); return; }
      setDatabase(db);
      const est = estimateDuration(db);
      setSuggestedMonths(est);
      setTotalMonths(est);
      const ctList = getCTList(db);
      const generated = generateTasks(ctList, est, db);
      setTasks(generated);
      alert(`✅ Kết nối M2 thành công!\n📊 ${ctList.length} công tác · Dự kiến ${est} tháng`);
    } catch (e) { alert("❌ " + e.message); }
    setSaving(false);
  }, [loadDB]);

  const save = useCallback(async () => {
    setSaving(true);
    try {
      await window.storage.set("module3:planning", JSON.stringify({
        totalMonths, totalQty: tasks.reduce((s, t) => s + (t.khoi_luong || 0), 0), tasks,
        generatedAt: new Date().toISOString(),
      }));
      setTimeout(() => setSaving(false), 600);
    } catch (e) { setSaving(false); }
  }, [tasks, totalMonths]);

  const autoDistribute = useCallback(() => {
    if (!tasks.length) return;
    const totalQty = tasks.reduce((s, t) => s + (t.khoi_luong || 0), 0);
    let acc = 0;
    setTasks(tasks.map((t) => {
      const ratio = totalQty > 0 ? (t.khoi_luong || 0) / totalQty : 1 / tasks.length;
      const dur = Math.max(1, Math.round(ratio * totalMonths));
      const s = Math.max(1, Math.round((acc / (totalQty || tasks.length)) * totalMonths) + 1);
      const e = Math.min(totalMonths, s + dur - 1);
      acc += t.khoi_luong || 0;
      return { ...t, start_month: s, end_month: e };
    }));
  }, [tasks, totalMonths]);

  const addTask = useCallback(() => {
    const t = {
      id: `ct-custom-${Date.now()}`,
      ma_ct: `CT-${String(tasks.length + 1).padStart(3, "0")}`,
      ten_ct: "Công tác mới",
      khoi_luong: 0, don_vi: "",
      start_month: 1, end_month: Math.max(1, Math.round(totalMonths / 4)),
      progress: 0, nhon_cong: [], may_xe: [], vat_lieu: [], isCustom: true,
    };
    setTasks([...tasks, t]);
    setEditingTask(t);
  }, [tasks, totalMonths]);

  const deleteTask = useCallback((id) => {
    if (!confirm("Xóa công tác này?")) return;
    setTasks((prev) => prev.filter((t) => t.id !== id));
  }, []);

  const updateTask = useCallback((updated) => {
    setTasks((prev) => prev.map((t) => (t.id === updated.id ? updated : t)));
    setEditingTask(null);
  }, []);

  const resourceSummary = useMemo(() => {
    const nc = {}, may = {}, vl = {};
    tasks.forEach((t) => {
      [(t.nhon_cong || []), []].flat().forEach((r) => { if (!nc[r.month]) nc[r.month] = {}; const k = r.ma_nc || r.ten || "?"; if (!nc[r.month][k]) nc[r.month][k] = { ten: r.ten || k, total: 0 }; nc[r.month][k].total += +r.so_luong || 0; });
    });
    tasks.forEach((t) => {
      (t.nhon_cong || []).forEach((r) => { if (!nc[r.month]) nc[r.month] = {}; const k = r.ma_nc || r.ten || "?"; if (!nc[r.month][k]) nc[r.month][k] = { ten: r.ten || k, total: 0 }; nc[r.month][k].total += +r.so_luong || 0; });
      (t.may_xe || []).forEach((r) => { if (!may[r.month]) may[r.month] = {}; const k = r.ma_may || r.ten || "?"; if (!may[r.month][k]) may[r.month][k] = { ten: r.ten || k, total: 0 }; may[r.month][k].total += +r.so_luong || 0; });
      (t.vat_lieu || []).forEach((r) => { if (!vl[r.month]) vl[r.month] = {}; const k = r.ma_vl || r.ten || "?"; if (!vl[r.month][k]) vl[r.month][k] = { ten: r.ten || k, total: 0 }; vl[r.month][k].total += +r.so_luong || 0; });
    });
    return { nc, may, vl };
  }, [tasks]);

  if (loading) return <div className="flex items-center justify-center py-32 text-zinc-500 text-sm">Đang tải…</div>;

  const progress = tasks.length ? tasks.reduce((s, t) => s + (t.progress || 0), 0) / tasks.length : 0;

  return (
    <div className="w-full min-h-screen bg-zinc-950 text-zinc-100 pb-16">
      <Header
        totalMonths={totalMonths}
        setTotalMonths={setTotalMonths}
        suggestedMonths={suggestedMonths}
        progress={progress}
        onSave={save} onConnectM2={connectM2}
        onAutoDistribute={autoDistribute} onAddTask={addTask}
        saving={saving} hasData={tasks.length > 0}
        taskCount={tasks.length}
        totalQty={tasks.reduce((s, t) => s + (t.khoi_luong || 0), 0)}
        donVi={tasks[0]?.don_vi}
      />

      <div className="px-6 py-5">
        <Stats tasks={tasks} totalMonths={totalMonths} progress={progress} />
        <GanttChart tasks={tasks} totalMonths={totalMonths} onTaskClick={setEditingTask} onDeleteTask={deleteTask} />
        {tasks.length > 0 && <ResourceAllocation summary={resourceSummary} totalMonths={totalMonths} />}
      </div>

      {editingTask && (
        <TaskModal
          task={editingTask}
          totalMonths={totalMonths}
          database={database}
          onSave={updateTask}
          onClose={() => setEditingTask(null)}
        />
      )}
    </div>
  );
}

// ─── Header ──────────────────────────────────────────────────────────────
function Header({ totalMonths, setTotalMonths, suggestedMonths, progress, onSave, onConnectM2, onAutoDistribute, onAddTask, saving, hasData, taskCount, totalQty, donVi }) {
  return (
    <div className="sticky top-0 z-30 border-b border-zinc-800/80 bg-zinc-950/96 backdrop-blur">
      <div className="px-6 py-4 space-y-3">
        <div className="flex items-center justify-between gap-3 flex-wrap">
          <div>
            <h1 className="text-xl font-bold bg-gradient-to-r from-orange-400 to-red-500 bg-clip-text text-transparent tracking-tight">
              Tiến độ thi công <span className="text-zinc-600 font-normal text-sm">(Kế hoạch ban đầu)</span>
            </h1>
            <p className="text-xs text-zinc-500 mt-0.5">
              {taskCount > 0 ? `${taskCount} công tác · ${fmt(totalQty)} ${donVi || ""}` : "Chưa có công tác"}
            </p>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button onClick={onConnectM2} className="px-3 py-2 rounded-lg text-xs font-semibold bg-blue-600/90 text-white hover:bg-blue-500 transition-all">
              🔗 {hasData ? "Tải lại M2" : "Kết nối M2"}
            </button>

            <button onClick={onAddTask} className="flex items-center gap-1 px-3 py-2 rounded-lg text-xs font-semibold bg-zinc-800 border border-zinc-700 text-zinc-200 hover:bg-zinc-700 transition-all">
              <Plus size={12} /> Thêm CT
            </button>

            {hasData && (
              <button onClick={onAutoDistribute} className="flex items-center gap-1 px-3 py-2 rounded-lg text-xs font-semibold bg-purple-700/80 text-white hover:bg-purple-600 transition-all">
                <Sparkles size={12} /> Lấp tiến độ
              </button>
            )}

            {/* Month input */}
            <div className="flex items-center gap-2 px-3 py-1.5 bg-zinc-900 border border-zinc-800 rounded-lg">
              <div>
                <div className="text-[9px] uppercase tracking-wider text-zinc-600 font-semibold">Số tháng</div>
                <input
                  type="number"
                  value={totalMonths}
                  onChange={(e) => setTotalMonths(Math.max(1, parseInt(e.target.value) || 1))}
                  className="w-12 text-base font-bold bg-transparent text-orange-400 focus:outline-none text-center"
                  min="1"
                />
              </div>
              {suggestedMonths && suggestedMonths !== totalMonths && (
                <button
                  onClick={() => setTotalMonths(suggestedMonths)}
                  className="text-[10px] px-1.5 py-0.5 rounded bg-orange-500/20 text-orange-300 hover:bg-orange-500/30 transition-colors whitespace-nowrap"
                  title={`M2 gợi ý: ${suggestedMonths} tháng`}
                >
                  Dự kiến: {suggestedMonths}T →
                </button>
              )}
            </div>

            <button
              onClick={onSave}
              disabled={saving}
              className={cn("flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-semibold transition-all",
                saving ? "bg-zinc-800 text-zinc-600" : "bg-gradient-to-r from-orange-500 to-red-600 text-white hover:shadow-lg hover:shadow-orange-500/20"
              )}
            >
              <Save size={14} /> {saving ? "Đang lưu…" : "Lưu"}
            </button>
          </div>
        </div>

        {/* Progress bar */}
        <div>
          <div className="flex justify-between mb-1 text-[10px] text-zinc-500">
            <span>Tiến độ tổng thể</span>
            <span className="font-bold text-orange-400">{Math.round(progress)}%</span>
          </div>
          <div className="h-1 w-full rounded-full bg-zinc-800 overflow-hidden">
            <div className="h-full bg-gradient-to-r from-orange-500 to-red-500 transition-all duration-700"
              style={{ width: `${progress}%` }} />
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── Stats row ────────────────────────────────────────────────────────────
function Stats({ tasks, totalMonths, progress }) {
  const done = tasks.filter((t) => t.progress >= 100).length;
  const active = tasks.filter((t) => t.progress > 0 && t.progress < 100).length;
  return (
    <div className="grid grid-cols-2 md:grid-cols-4 gap-3 mb-6">
      {[
        ["📊", "Tiến độ", `${Math.round(progress)}%`, `${done} hoàn tất`],
        ["🔧", "Đang thực hiện", `${active}/${tasks.length}`, "công tác"],
        ["📅", "Thời gian kế hoạch", `${totalMonths} tháng`, tasks.length ? `T1 → T${totalMonths}` : "—"],
        ["📈", "Công tác", `${tasks.length}`, `${tasks.filter(t => t.isCustom).length} thêm tay`],
      ].map(([icon, label, val, sub]) => (
        <div key={label} className="rounded-lg border border-zinc-800 bg-zinc-900/50 px-3 py-2.5">
          <div className="flex items-baseline gap-1.5"><span className="text-xl">{icon}</span><span className="text-base font-bold">{val}</span></div>
          <div className="text-[10px] uppercase tracking-wider text-zinc-500 mt-1 font-semibold">{label}</div>
          <div className="text-[10px] text-zinc-600">{sub}</div>
        </div>
      ))}
    </div>
  );
}

// ─── Gantt grouping ──────────────────────────────────────────────────────
function buildGanttRows(tasks) {
  const hasGroups = tasks.some((t) => t.ma1);
  if (!hasGroups) return tasks.map((t) => ({ type: 'task', task: t }));

  const rows = [];
  let lastMa1 = null, lastMa2 = null;
  const sorted = [...tasks].sort((a, b) => {
    const a1 = a.ma1 || 999, b1 = b.ma1 || 999;
    const a2 = a.ma2 || 999, b2 = b.ma2 || 999;
    if (a1 !== b1) return a1 - b1;
    if (a2 !== b2) return a2 - b2;
    return 0;
  });
  sorted.forEach((task) => {
    const ma1 = task.ma1 || null, ma2 = task.ma2 || null;
    if (ma1 && ma1 !== lastMa1) {
      rows.push({ type: 'group1', ma1, ten: task.ten_nhom1 || 'Nhóm ' + ma1 });
      lastMa1 = ma1; lastMa2 = null;
    }
    if (ma2 && (ma2 !== lastMa2 || ma1 !== lastMa1)) {
      rows.push({ type: 'group2', ma1, ma2, ten: task.ten_nhom2 || 'Mục ' + ma2 });
      lastMa2 = ma2;
    }
    rows.push({ type: 'task', task });
  });
  return rows;
}

// ─── Gantt Chart ─────────────────────────────────────────────────────────
// IMPORTANT: header row lives inside the same scroll container
//            so it scrolls horizontally in sync — no sticky bugs
const TASK_COL = 300; // px
const BAR_COLORS = [
  "#f97316","#f59e0b","#eab308","#84cc16","#22c55e",
  "#10b981","#06b6d4","#3b82f6","#6366f1","#8b5cf6",
  "#ec4899","#f43f5e",
];

function GanttChart({ tasks, totalMonths, onTaskClick, onDeleteTask }) {
  const ganttRows = useMemo(() => buildGanttRows(tasks), [tasks]);
  const cellW = totalMonths > 36 ? 44 : totalMonths > 24 ? 54 : totalMonths > 12 ? 64 : 80;
  const totalW = TASK_COL + totalMonths * cellW + 48; // +48 for delete btn col

  if (tasks.length === 0) {
    return (
      <div className="mb-8">
        <h2 className="text-sm font-semibold mb-3 flex items-center gap-2 text-zinc-300">
          <Calendar size={15} className="text-orange-400" /> Timeline công tác (Gantt)
        </h2>
        <div className="rounded-lg border border-dashed border-zinc-800 p-12 text-center text-sm text-zinc-500">
          Chưa có công tác. Bấm "🔗 Kết nối M2" hoặc "+ Thêm CT"
        </div>
      </div>
    );
  }

  return (
    <div className="mb-8">
      <div className="flex items-center justify-between mb-3">
        <h2 className="text-sm font-semibold flex items-center gap-2 text-zinc-300">
          <Calendar size={15} className="text-orange-400" />
          Timeline công tác · {tasks.length} CT
        </h2>
        <div className="text-[10px] text-zinc-500 flex items-center gap-1">
          <span>← Cuộn ngang để xem →</span>
        </div>
      </div>

      {/* One scroll container for BOTH header row + task rows */}
      <div
        className="rounded-lg border border-zinc-800 bg-zinc-900/40 overflow-x-auto"
        style={{ WebkitOverflowScrolling: "touch" }}
      >
        <div style={{ width: `${totalW}px`, minWidth: "100%" }}>

          {/* ── HEADER ROW ── */}
          <div className="flex bg-zinc-950/90 border-b-2 border-zinc-700 sticky top-0 z-10">
            {/* Task column header */}
            <div className="flex-shrink-0 border-r border-zinc-700 flex items-center px-4 py-2.5"
              style={{ width: `${TASK_COL}px` }}>
              <span className="text-[10px] uppercase tracking-wider text-zinc-400 font-semibold">Công tác</span>
            </div>
            {/* Month columns */}
            {Array.from({ length: totalMonths }).map((_, i) => (
              <div
                key={i}
                className="flex-shrink-0 border-r border-zinc-800/50 text-center py-2.5"
                style={{ width: `${cellW}px` }}
              >
                <span className={cn(
                  "text-[10px] font-bold",
                  i % 3 === 0 ? "text-orange-400" : "text-zinc-500"
                )}>
                  {mL(i + 1)}
                </span>
              </div>
            ))}
            {/* Delete col */}
            <div className="flex-shrink-0" style={{ width: "48px" }} />
          </div>

          {/* ── ROWS (groups + tasks) ── */}
          {ganttRows.map((row, rowIdx) => {
            if (row.type === 'group1') return (
              <div key={'g1-'+row.ma1+'-'+rowIdx} className="flex border-b border-zinc-700/60" style={{background:'rgba(249,115,22,0.08)'}}>
                <div className="flex-shrink-0 px-4 py-2 flex items-center gap-2 border-r border-zinc-700/60" style={{width: TASK_COL+'px'}}>
                  <span className="text-[10px] font-bold text-orange-400 uppercase tracking-wider font-mono">MA {row.ma1}</span>
                  <span className="text-sm font-bold text-orange-300 truncate">{row.ten}</span>
                </div>
                <div className="flex-1" style={{background:'rgba(249,115,22,0.04)'}} />
                <div style={{width:'48px'}} />
              </div>
            );
            if (row.type === 'group2') return (
              <div key={'g2-'+row.ma1+'-'+row.ma2+'-'+rowIdx} className="flex border-b border-zinc-800/60" style={{background:'rgba(249,115,22,0.03)'}}>
                <div className="flex-shrink-0 flex items-center gap-2 border-r border-zinc-800/60" style={{width:TASK_COL+'px',padding:'6px 16px 6px 28px'}}>
                  <span className="text-[9px] font-bold text-orange-500/60 font-mono">{row.ma1}.{row.ma2}</span>
                  <span className="text-xs font-semibold text-zinc-300 truncate">{row.ten}</span>
                </div>
                <div className="flex-1" />
                <div style={{width:'48px'}} />
              </div>
            );
            const { task } = row;
            const idx = tasks.findIndex((t) => t.id === task.id);
            const color = BAR_COLORS[idx % BAR_COLORS.length];
            const indent = task.ma1 ? (task.ma2 ? '36px' : '20px') : '16px';
            const s = Math.max(1, task.start_month);
            const e = Math.min(totalMonths, task.end_month);
            const outOfRange = task.start_month > totalMonths || task.end_month < 1;

            return (
              <div
                key={task.id}
                className={cn(
                  "flex border-b border-zinc-800/40 group hover:bg-white/[0.03] transition-colors",
                  outOfRange && "bg-red-500/5"
                )}
              >
                {/* Task info */}
                <div
                  className="flex-shrink-0 border-r border-zinc-800/60 px-4 py-2.5 cursor-pointer"
                  style={{ width: `${TASK_COL}px`, paddingLeft: indent }}
                  onClick={() => onTaskClick(task)}
                >
                  <div className="flex items-baseline gap-2 mb-0.5">
                    <span className="text-[9px] font-mono uppercase tracking-wider text-zinc-500 font-semibold flex-shrink-0"
                      style={{ color }}>
                      {task.ma_ct}
                    </span>
                    {task.isCustom && (
                      <span className="text-[8px] px-1 py-0.5 rounded bg-purple-500/20 text-purple-400 font-semibold">CUSTOM</span>
                    )}
                  </div>
                  <div className="text-sm font-medium text-zinc-100 leading-tight truncate" title={task.ten_ct}>
                    {task.ten_ct || <em className="text-zinc-600">Không có tên</em>}
                  </div>
                  <div className="flex items-center gap-2 mt-1">
                    <span className="text-[10px] text-zinc-500 font-mono">{fmt(task.khoi_luong)} {task.don_vi}</span>
                    <span className={cn("text-[10px] font-bold",
                      task.progress >= 100 ? "text-emerald-400" :
                      task.progress > 0 ? "text-orange-400" : "text-zinc-600")}>
                      {task.progress}%
                    </span>
                    {outOfRange && <span className="text-[10px] text-red-400 font-semibold">⚠ ngoài TL</span>}
                  </div>
                </div>

                {/* Gantt bars */}
                <div
                  className="relative flex-shrink-0 cursor-pointer"
                  style={{ width: `${totalMonths * cellW}px`, height: "56px" }}
                  onClick={() => onTaskClick(task)}
                >
                  {/* Grid lines */}
                  {Array.from({ length: totalMonths }).map((_, i) => (
                    <div key={i}
                      className="absolute top-0 bottom-0 border-r border-zinc-800/30"
                      style={{ left: `${i * cellW}px`, width: `${cellW}px` }}
                    />
                  ))}

                  {/* Bar */}
                  {s <= e && !outOfRange && (
                    <div
                      className="absolute top-1/2 -translate-y-1/2 rounded-md group-hover:shadow-lg transition-all"
                      style={{
                        left: `${(s - 1) * cellW + 3}px`,
                        width: `${(e - s + 1) * cellW - 6}px`,
                        height: "26px",
                        background: `linear-gradient(90deg, ${color}ee, ${color}99)`,
                        boxShadow: `0 0 0 0 ${color}40`,
                      }}
                    >
                      {/* Progress fill */}
                      {task.progress > 0 && (
                        <div
                          className="absolute inset-0 rounded-md bg-white/25"
                          style={{ width: `${task.progress}%` }}
                        />
                      )}
                      {/* Label inside bar if wide enough */}
                      {(e - s + 1) * cellW > 60 && (
                        <span className="absolute inset-0 flex items-center px-2 text-[10px] font-semibold text-white/90 truncate">
                          {task.progress > 0 ? `${task.progress}%` : ""}
                        </span>
                      )}
                    </div>
                  )}
                </div>

                {/* Delete btn */}
                <div className="flex-shrink-0 flex items-center justify-center" style={{ width: "48px" }}>
                  <button
                    onClick={(e) => { e.stopPropagation(); onDeleteTask(task.id); }}
                    className="opacity-0 group-hover:opacity-100 p-1.5 rounded text-zinc-600 hover:text-red-400 hover:bg-red-500/10 transition-all"
                  >
                    <Trash2 size={12} />
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

// ─── Resource Allocation ─────────────────────────────────────────────────
function ResourceAllocation({ summary, totalMonths }) {
  return (
    <div>
      <h2 className="text-sm font-semibold mb-3 flex items-center gap-2 text-zinc-300">
        <Users size={15} className="text-green-400" /> Phân bổ tài nguyên theo tháng
      </h2>
      <div className="space-y-3">
        <ResTable title="👥 Nhân công" data={summary.nc} totalMonths={totalMonths} colorClass="text-blue-400 bg-blue-500/15 border-blue-500/30" />
        <ResTable title="🚗 Máy móc & Xe" data={summary.may} totalMonths={totalMonths} colorClass="text-amber-400 bg-amber-500/15 border-amber-500/30" />
        <ResTable title="📦 Vật liệu" data={summary.vl} totalMonths={totalMonths} colorClass="text-orange-400 bg-orange-500/15 border-orange-500/30" />
      </div>
    </div>
  );
}

function ResTable({ title, data, totalMonths, colorClass }) {
  const [open, setOpen] = useState(true);
  const cellW = totalMonths > 36 ? 44 : totalMonths > 24 ? 54 : totalMonths > 12 ? 64 : 80;

  const allKeys = useMemo(() => {
    const m = new Map();
    Object.values(data).forEach((d) => Object.entries(d).forEach(([k, v]) => !m.has(k) && m.set(k, v.ten)));
    return m;
  }, [data]);

  return (
    <div className="rounded-lg border border-zinc-800 bg-zinc-900/40 overflow-hidden">
      <button onClick={() => setOpen(!open)}
        className="w-full flex items-center gap-2 px-4 py-3 hover:bg-zinc-900/60 transition-colors text-left">
        <span className="text-sm font-semibold text-zinc-200">{title}</span>
        <span className="text-xs text-zinc-500">· {allKeys.size} loại</span>
        <ChevronRight size={13} className={cn("ml-auto text-zinc-500 transition-transform", open && "rotate-90")} />
      </button>

      {open && (
        <div className="overflow-x-auto border-t border-zinc-800">
          <div style={{ minWidth: `${TASK_COL + totalMonths * cellW}px` }}>
            {/* Header */}
            <div className="flex bg-zinc-950/80 border-b border-zinc-800">
              <div className="flex-shrink-0 px-4 py-2 text-[10px] uppercase tracking-wider text-zinc-500 font-semibold border-r border-zinc-800"
                style={{ width: `${TASK_COL}px` }}>Loại / Tên</div>
              {Array.from({ length: totalMonths }).map((_, i) => (
                <div key={i} className="flex-shrink-0 text-center py-2 text-[10px] font-bold text-zinc-500 border-r border-zinc-800/40"
                  style={{ width: `${cellW}px` }}>
                  {i % (totalMonths > 24 ? 3 : totalMonths > 12 ? 2 : 1) === 0 ? mL(i + 1) : ""}
                </div>
              ))}
            </div>

            {allKeys.size === 0 ? (
              <div className="px-4 py-6 text-center text-sm text-zinc-500">
                Chưa có phân bổ. Bấm vào công tác → tab tài nguyên để thêm.
              </div>
            ) : (
              <>
                {Array.from(allKeys.entries()).map(([ma, ten]) => (
                  <div key={ma} className="flex border-b border-zinc-800/40 hover:bg-zinc-900/30 transition-colors">
                    <div className="flex-shrink-0 px-4 py-2 border-r border-zinc-800/40" style={{ width: `${TASK_COL}px` }}>
                      <div className="text-sm font-medium text-zinc-200 truncate">{ten}</div>
                      <div className="text-[10px] text-zinc-600 font-mono">{ma}</div>
                    </div>
                    {Array.from({ length: totalMonths }).map((_, i) => {
                      const v = data[i + 1]?.[ma]?.total || 0;
                      return (
                        <div key={i} className="flex-shrink-0 flex items-center justify-center py-2 border-r border-zinc-800/30"
                          style={{ width: `${cellW}px` }}>
                          {v > 0 ? (
                            <span className={cn("text-[10px] font-semibold px-1 py-0.5 rounded border", colorClass)}>
                              {fmt(v)}
                            </span>
                          ) : <span className="text-zinc-700 text-[10px]">—</span>}
                        </div>
                      );
                    })}
                  </div>
                ))}
                {/* Totals */}
                <div className="flex bg-zinc-900/60 border-t border-zinc-700">
                  <div className="flex-shrink-0 px-4 py-2 text-[10px] uppercase font-semibold text-zinc-400 border-r border-zinc-800" style={{ width: `${TASK_COL}px` }}>Tổng / tháng</div>
                  {Array.from({ length: totalMonths }).map((_, i) => {
                    const total = Object.values(data[i + 1] || {}).reduce((s, r) => s + r.total, 0);
                    return (
                      <div key={i} className="flex-shrink-0 text-center py-2 text-xs font-bold text-zinc-300 border-r border-zinc-800/30"
                        style={{ width: `${cellW}px` }}>
                        {total > 0 ? fmt(total) : ""}
                      </div>
                    );
                  })}
                </div>
              </>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

// ─── Task Edit Modal ──────────────────────────────────────────────────────
function TaskModal({ task, totalMonths, database, onSave, onClose }) {
  const [f, setF] = useState({
    ma_ct: task.ma_ct, ten_ct: task.ten_ct, khoi_luong: task.khoi_luong,
    don_vi: task.don_vi, start_month: task.start_month, end_month: task.end_month, progress: task.progress,
  });
  const [nhonCong, setNC] = useState(task.nhon_cong || []);
  const [mayXe, setMX] = useState(task.may_xe || []);
  const [vatLieu, setVL] = useState(task.vat_lieu || []);
  const [tab, setTab] = useState("info");

  const up = (k) => (v) => setF((p) => ({ ...p, [k]: v }));
  const months = Array.from({ length: Math.max(1, f.end_month - f.start_month + 1) }, (_, i) => f.start_month + i);

  const submit = () => onSave({
    ...task, ...f,
    start_month: Math.max(1, Math.min(+f.start_month, totalMonths)),
    end_month: Math.min(totalMonths, Math.max(+f.end_month, +f.start_month)),
    progress: Math.min(100, Math.max(0, +f.progress || 0)),
    khoi_luong: +f.khoi_luong || 0,
    nhon_cong: nhonCong, may_xe: mayXe, vat_lieu: vatLieu,
  });

  return (
    <div className="fixed inset-0 bg-zinc-950/80 backdrop-blur-sm z-50 flex items-center justify-center p-4">
      <div className="w-full max-w-2xl max-h-[88vh] rounded-xl border border-zinc-800 bg-zinc-900 shadow-2xl flex flex-col">
        <div className="flex items-center gap-3 px-5 py-4 border-b border-zinc-800">
          <div className="min-w-0 flex-1">
            <div className="text-[9px] font-mono uppercase tracking-wider font-semibold" style={{ color: BAR_COLORS[0] }}>{f.ma_ct}</div>
            <div className="text-base font-bold text-zinc-100 truncate">{f.ten_ct || "Công tác"}</div>
          </div>
          <button onClick={onClose} className="p-1.5 rounded-lg hover:bg-zinc-800 transition-colors flex-shrink-0">
            <X size={16} className="text-zinc-500" />
          </button>
        </div>

        <div className="flex border-b border-zinc-800 px-4">
          {[["info","📋 Thông tin"], ["nc","👥 Nhân công"], ["may","🚗 Máy/Xe"], ["vl","📦 Vật liệu"]].map(([id, label]) => (
            <button key={id} onClick={() => setTab(id)}
              className={cn("px-2.5 py-2.5 text-xs font-semibold transition-colors border-b-2 mr-1",
                tab === id ? "text-orange-400 border-orange-500" : "text-zinc-500 border-transparent hover:text-zinc-300")}>
              {label}
            </button>
          ))}
        </div>

        <div className="flex-1 overflow-y-auto p-5">
          {tab === "info" && (
            <div className="space-y-3">
              <div className="grid grid-cols-2 gap-3">
                <Fld label="Mã CT"><input value={f.ma_ct} onChange={(e) => up("ma_ct")(e.target.value)} className="cpm-input cpm-mono text-sm" /></Fld>
                <Fld label="Đơn vị"><input value={f.don_vi} onChange={(e) => up("don_vi")(e.target.value)} className="cpm-input text-sm" /></Fld>
              </div>
              <Fld label="Tên công tác"><input value={f.ten_ct} onChange={(e) => up("ten_ct")(e.target.value)} className="cpm-input text-sm" /></Fld>
              <Fld label="Khối lượng"><input type="number" value={f.khoi_luong} onChange={(e) => up("khoi_luong")(e.target.value)} className="cpm-input cpm-mono text-sm" /></Fld>
              <div className="grid grid-cols-3 gap-3">
                <Fld label="Tháng bắt đầu">
                  <input type="number" value={f.start_month} min="1" max={totalMonths} onChange={(e) => up("start_month")(+e.target.value || 1)} className="cpm-input cpm-mono text-orange-400 font-bold" />
                </Fld>
                <Fld label="Tháng kết thúc">
                  <input type="number" value={f.end_month} min="1" max={totalMonths} onChange={(e) => up("end_month")(+e.target.value || 1)} className="cpm-input cpm-mono text-orange-400 font-bold" />
                </Fld>
                <Fld label="Tiến độ %">
                  <input type="number" value={f.progress} min="0" max="100" onChange={(e) => up("progress")(e.target.value)} className="cpm-input cpm-mono text-green-400 font-bold" />
                </Fld>
              </div>
              <div className="text-xs text-zinc-500 bg-zinc-800/40 px-3 py-2 rounded">
                Thời lượng: <span className="font-bold text-zinc-200">{Math.max(1, f.end_month - f.start_month + 1)} tháng</span> · {mL(f.start_month)} → {mL(f.end_month)}
              </div>
            </div>
          )}
          {tab === "nc" && (
            <ResEditor items={nhonCong} setItems={setNC} months={months} codeField="ma_nc"
              sugg={database?.bang_nc?.map((r) => ({ ma: r.ma_nc, ten: r.ten })) || []} unit="người" />
          )}
          {tab === "may" && (
            <ResEditor items={mayXe} setItems={setMX} months={months} codeField="ma_may"
              sugg={database?.bang_may?.map((r) => ({ ma: r.ma_may, ten: r.ten })) || []} unit="chiếc" />
          )}
          {tab === "vl" && (
            <ResEditor items={vatLieu} setItems={setVL} months={months} codeField="ma_vl"
              sugg={database?.bang_vl?.map((r) => ({ ma: r.ma_vl, ten: r.ten })) || []} unit="" />
          )}
        </div>

        <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-zinc-800">
          <button onClick={onClose} className="px-3 py-1.5 text-sm rounded-lg hover:bg-zinc-800 text-zinc-400 transition-colors">Hủy</button>
          <button onClick={submit}
            className="flex items-center gap-1.5 px-3 py-1.5 text-sm rounded-lg bg-gradient-to-r from-orange-500 to-red-600 text-white font-semibold transition-all hover:shadow-lg hover:shadow-orange-500/20">
            <Save size={13} /> Lưu
          </button>
        </div>
      </div>
    </div>
  );
}

function ResEditor({ items, setItems, months, codeField, sugg, unit }) {
  const add = (s) => setItems([...items, { month: months[0] || 1, [codeField]: s?.ma || "", ten: s?.ten || "", so_luong: 1 }]);
  const upd = (i, k, v) => setItems(items.map((x, idx) => idx === i ? { ...x, [k]: v } : x));
  const del = (i) => setItems(items.filter((_, idx) => idx !== i));

  return (
    <div className="space-y-3">
      {sugg.length > 0 && (
        <div>
          <div className="text-[10px] uppercase tracking-wider text-zinc-500 font-semibold mb-2">Thêm nhanh từ M2</div>
          <div className="flex flex-wrap gap-1.5 max-h-20 overflow-y-auto p-2 bg-zinc-950/60 rounded border border-zinc-800">
            {sugg.slice(0, 40).map((s) => (
              <button key={s.ma} onClick={() => add(s)}
                className="px-2 py-1 text-[11px] rounded bg-zinc-800 text-zinc-300 hover:bg-zinc-700 transition-colors">
                + {s.ten}
              </button>
            ))}
          </div>
        </div>
      )}
      <button onClick={() => add(null)}
        className="w-full flex items-center justify-center gap-1 py-2 border border-dashed border-zinc-700 rounded text-xs text-zinc-500 hover:border-zinc-600 hover:text-zinc-300 transition-colors">
        <Plus size={11} /> Thêm thủ công
      </button>
      {items.length === 0 ? (
        <div className="text-center py-8 text-sm text-zinc-600">Chưa có mục nào</div>
      ) : (
        <div className="space-y-1.5">
          <div className="grid grid-cols-12 gap-1.5 px-1 text-[9px] uppercase tracking-wider text-zinc-500 font-semibold">
            <div className="col-span-2">Tháng</div><div className="col-span-2">Mã</div>
            <div className="col-span-5">Tên</div><div className="col-span-2 text-right">SL</div><div />
          </div>
          {items.map((it, i) => (
            <div key={i} className="grid grid-cols-12 gap-1.5 items-center bg-zinc-950 border border-zinc-800 rounded px-2 py-1.5">
              <input type="number" value={it.month} onChange={(e) => upd(i, "month", +e.target.value || months[0])}
                className="col-span-2 px-1.5 py-1 text-xs bg-zinc-900 border border-zinc-800 rounded text-orange-400 font-mono font-bold focus:outline-none focus:border-orange-500/50" />
              <input value={it[codeField] || ""} onChange={(e) => upd(i, codeField, e.target.value)}
                className="col-span-2 px-1.5 py-1 text-xs bg-zinc-900 border border-zinc-800 rounded text-zinc-300 font-mono focus:outline-none focus:border-orange-500/50" />
              <input value={it.ten || ""} onChange={(e) => upd(i, "ten", e.target.value)} placeholder="Tên"
                className="col-span-5 px-1.5 py-1 text-xs bg-zinc-900 border border-zinc-800 rounded text-zinc-200 focus:outline-none focus:border-orange-500/50" />
              <input type="number" value={it.so_luong || 0} onChange={(e) => upd(i, "so_luong", +e.target.value)}
                className="col-span-2 px-1.5 py-1 text-xs bg-zinc-900 border border-zinc-800 rounded text-zinc-200 font-mono text-right focus:outline-none focus:border-orange-500/50" />
              <button onClick={() => del(i)} className="p-1 rounded text-zinc-600 hover:text-red-400 hover:bg-red-500/10 transition-colors mx-auto">
                <Trash2 size={11} />
              </button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ─── Small helpers ────────────────────────────────────────────────────────
function Fld({ label, children }) {
  return <div><label className="block text-[10px] uppercase tracking-wider text-zinc-500 font-semibold mb-1">{label}</label>{children}</div>;
}

function getCTList(db) {
  if (!db) return [];
  if (Array.isArray(db.bang_ct)) return db.bang_ct.map((c) => ({
    ma_ct: c.ma_ct || c.so_hieu_dm, ten_ct: c.ten, don_vi: c.don_vi || "", khoi_luong: c.khoi_luong || 0,
  }));
  if (Array.isArray(db.cong_tac_list)) return db.cong_tac_list;
  return [];
}

function generateTasks(ctList, months, db) {
  const totalQty = ctList.reduce((s, c) => s + (c.khoi_luong || 0), 0);
  let acc = 0;
  return ctList.map((c, idx) => {
    const qty = c.khoi_luong || 0;
    let s = 1, e = 1;
    if (totalQty > 0 && qty > 0) {
      const dur = Math.max(1, Math.round((qty / totalQty) * months));
      s = Math.max(1, Math.ceil((acc / totalQty) * months) + 1);
      e = Math.min(months, s + dur - 1);
    } else {
      const per = Math.max(1, Math.floor(months / ctList.length));
      s = Math.min(months, idx * per + 1);
      e = Math.min(months, s + per - 1);
    }
    acc += qty;

    const nhon_cong = autoRes(db?.ct_nc, c.ma_ct, "ma_nc", "ten_nc", "so_cong", db?.bang_nc, "ma_nc", s, e);
    const may_xe    = autoRes(db?.ct_may, c.ma_ct, "ma_may", "ten_may", "so_ca", db?.bang_may, "ma_may", s, e);
    const vat_lieu  = autoRes(db?.ct_vl, c.ma_ct, "ma_vl", "ten_vl", "hao_phi", db?.bang_vl, "ma_vl", s, e);

    return { id: `t${idx}`, ma_ct: c.ma_ct, ten_ct: c.ten_ct, khoi_luong: qty, don_vi: c.don_vi, start_month: s, end_month: e, progress: 0, nhon_cong, may_xe, vat_lieu };
  });
}

function autoRes(junction, ma_ct, codeField, nameField, qtyField, master, masterCode, s, e) {
  if (!Array.isArray(junction)) return [];
  const matches = junction.filter((j) => j.ma_ct === ma_ct);
  if (!matches.length) return [];
  const numM = e - s + 1;
  const result = [];
  matches.forEach((m) => {
    const qty = m[qtyField] || 0;
    if (!qty) return;
    const perM = qty / numM;
    const masterEntry = master?.find((mm) => mm[masterCode] === m[codeField]);
    for (let mo = s; mo <= e; mo++) {
      result.push({ month: mo, [codeField]: m[codeField] || "", ten: masterEntry?.ten || m[nameField] || "", so_luong: Math.round(perM * 100) / 100 });
    }
  });
  return result;
}
