import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  LayoutDashboard,
  CheckSquare,
  WalletCards,
  Clock3,
  Plus,
  Trash2,
  Target,
  LogOut,
  RefreshCcw,
  CalendarDays,
  List,
  Columns3,
  ChevronLeft,
  ChevronRight,
  Search,
  X,
  Pencil,
  Download,
  TrendingUp,
  TrendingDown,
  Wallet,
  ArrowRight,
  ArrowUpRight,
  ArrowDownRight,
  CircleCheck,
  TriangleAlert,
  Timer,
  CalendarClock,
  MapPin,
  Sun,
  Moon,
  RotateCcw,
} from "lucide-react";

import {
  Chart as ChartJS,
  ArcElement,
  Tooltip,
  Legend,
  CategoryScale,
  LinearScale,
  BarElement,
} from "chart.js";

import { Doughnut, Bar } from "react-chartjs-2";
import * as XLSX from "xlsx";

ChartJS.register(ArcElement, Tooltip, Legend, CategoryScale, LinearScale, BarElement);

type Theme = "light" | "dark";

const THEME_KEY = "dinar-os-theme";

// Warna chart tidak bisa ikut variabel CSS, jadi disiapkan per tema.
const chartPalette = {
  dark: {
    text: "#a1a1aa",
    grid: "rgba(63, 63, 70, 0.35)",
    status: ["#a1a1aa", "#fbbf24", "#34d399"],
    ring: "#09090b",
    today: "#34d399",
    bar: "rgba(244, 244, 245, 0.75)",
    meta: "#09090b",
  },
  light: {
    text: "#71717a",
    grid: "rgba(212, 212, 216, 0.7)",
    status: ["#a1a1aa", "#f59e0b", "#10b981"],
    ring: "#ffffff",
    today: "#10b981",
    bar: "rgba(39, 39, 42, 0.75)",
    meta: "#f4f4f5",
  },
} as const;

function applyChartTheme(theme: Theme) {
  ChartJS.defaults.color = chartPalette[theme].text;
  ChartJS.defaults.borderColor = chartPalette[theme].grid;
}

applyChartTheme("dark");
ChartJS.defaults.font.family =
  'Inter, ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif';

/* =========================================================
   TYPES
========================================================= */

type Task = {
  id: string;
  title: string;
  description?: string;
  status: "TODO" | "DOING" | "DONE";
  priority: "LOW" | "MEDIUM" | "HIGH" | "URGENT";
  tags?: string;
  deadline?: string;
  deadlineTime?: string;
  estimatedMinutes?: number;
  createdAt?: string;
  completedAt?: string;
};

type Transaction = {
  id: string;
  date: string;
  type: "INCOME" | "EXPENSE";
  category: string;
  amount: number;
  note?: string;
  createdAt?: string;
};

type DailyTarget = {
  id: string;
  date: string;
  activity: string;
  targetMinutes: number;
};

type TimeLog = {
  id: string;
  date: string;
  activity: string;
  durationMinutes: number;
  note?: string;
};

type Data = {
  tasks: Task[];
  transactions: Transaction[];
  targets: DailyTarget[];
  timeLogs: TimeLog[];
  dashboard: any;
};

/** Event Google Calendar (bukan event deadline task), dari action `agenda` Apps Script. */
type AgendaEvent = {
  id: string;
  title: string;
  date: string;
  endDate?: string;
  start?: string;
  end?: string;
  allDay: boolean;
  recurring?: boolean;
  location?: string;
  description?: string;
  done?: boolean;
};

type AgendaState = {
  status: "loading" | "connected" | "disconnected" | "error";
  calendarName?: string;
  events: AgendaEvent[];
  error?: string;
  reason?: "auth" | "pick" | "share" | "off";
  shareWith?: string;
  calendarId?: string;
  editorUrl?: string;
};

type TabKey = "dashboard" | "tasks" | "agenda" | "finance" | "daily";

/** Shared by every page: the data, a silent reload, and an instant local update. */
type PageProps = {
  theme: Theme;
  data: Data;
  refresh: () => Promise<void>;
  mutate: (fn: (d: Data) => Data) => void;
  agenda: AgendaState;
  setEventDone: (ev: AgendaEvent, done: boolean) => Promise<void>;
};

const STATUSES = ["TODO", "DOING", "DONE"] as const;
const PRIORITIES = ["LOW", "MEDIUM", "HIGH", "URGENT"] as const;

/* =========================================================
   API
========================================================= */

async function getApi(action = "bootstrap", params: Record<string, string> = {}) {
  const query = new URLSearchParams({ action, ...params });
  const r = await fetch(`/api/backend?${query}`, {
    cache: "no-store",
  });
  const j = await r.json();
  if (!j.ok) throw new Error(j.error || "API error");
  return j.data;
}

async function postApi(action: string, payload: any = {}) {
  const r = await fetch("/api/backend", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ action, ...payload }),
  });
  const j = await r.json();
  if (!j.ok) throw new Error(j.error || "API error");
  return j.data;
}

/* =========================================================
   STYLE TOKENS
========================================================= */

const card = "rounded-2xl border border-zinc-800/80 bg-zinc-900/40 p-4 sm:p-5";

const input =
  "w-full rounded-xl border border-zinc-800 bg-zinc-950 px-3 py-2.5 text-sm text-zinc-100 outline-none transition placeholder:text-zinc-600 focus:border-zinc-500 focus:ring-2 focus:ring-zinc-500/20";

const btn =
  "inline-flex items-center justify-center gap-2 rounded-xl bg-white px-4 py-2.5 text-sm font-semibold text-black transition hover:bg-zinc-200 active:scale-[.98] disabled:cursor-not-allowed disabled:opacity-50";

const btnGhost =
  "inline-flex items-center justify-center gap-2 whitespace-nowrap rounded-xl border border-zinc-800 px-3 py-2 text-sm text-zinc-300 transition hover:border-zinc-700 hover:bg-zinc-900 hover:text-white disabled:cursor-not-allowed disabled:opacity-40";

const iconBtn =
  "grid h-9 w-9 shrink-0 place-items-center rounded-xl border border-zinc-800 text-zinc-400 transition hover:border-zinc-700 hover:bg-zinc-900 hover:text-white disabled:opacity-50";

const chip = "rounded-lg border px-2 py-0.5 text-[11px] font-medium";

const tones = {
  zinc: "bg-zinc-800 text-zinc-300",
  emerald: "bg-emerald-500/10 text-emerald-400",
  rose: "bg-rose-500/10 text-rose-400",
  amber: "bg-amber-500/10 text-amber-400",
  sky: "bg-sky-500/10 text-sky-400",
  violet: "bg-violet-500/10 text-violet-400",
};

type Tone = keyof typeof tones;

/* =========================================================
   FORMAT / DATE HELPERS
========================================================= */

const today = () => new Date().toLocaleDateString("en-CA", { timeZone: "Asia/Jakarta" });

const money = (v: number) =>
  new Intl.NumberFormat("id-ID", {
    style: "currency",
    currency: "IDR",
    maximumFractionDigits: 0,
  }).format(v || 0);

const signedMoney = (v: number) => `${v > 0 ? "+" : v < 0 ? "−" : ""}${money(Math.abs(v))}`;

function parseLocalDate(value?: string) {
  if (!value) return null;
  const parts = value.slice(0, 10).split("-").map(Number);
  if (parts.length !== 3 || parts.some(Number.isNaN)) return null;
  return new Date(parts[0], parts[1] - 1, parts[2]);
}

function dateKey(date: Date) {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function addDays(key: string, days: number) {
  const date = parseLocalDate(key) || new Date();
  date.setDate(date.getDate() + days);
  return dateKey(date);
}

function formatDateID(value?: string) {
  const date = parseLocalDate(value);
  if (!date) return "-";
  return new Intl.DateTimeFormat("id-ID", { day: "numeric", month: "short", year: "numeric" }).format(date);
}

function longDate(value?: string) {
  const date = parseLocalDate(value);
  if (!date) return "-";
  return new Intl.DateTimeFormat("id-ID", {
    weekday: "long",
    day: "numeric",
    month: "long",
    year: "numeric",
  }).format(date);
}

function weekdayShort(value: string) {
  const date = parseLocalDate(value);
  if (!date) return value;
  return new Intl.DateTimeFormat("id-ID", { weekday: "short" }).format(date);
}

function monthLabel(key: string) {
  const date = parseLocalDate(`${key}-01`);
  if (!date) return key;
  return new Intl.DateTimeFormat("id-ID", { month: "long", year: "numeric" }).format(date);
}

function greeting() {
  const hour = Number(
    new Intl.DateTimeFormat("en-US", { timeZone: "Asia/Jakarta", hour: "numeric", hourCycle: "h23" }).format(
      new Date()
    )
  );
  if (hour < 11) return "Selamat pagi";
  if (hour < 15) return "Selamat siang";
  if (hour < 18) return "Selamat sore";
  return "Selamat malam";
}

function formatMinutes(minutes: number) {
  const total = Math.max(0, Math.round(Number(minutes || 0)));
  const hours = Math.floor(total / 60);
  const mins = total % 60;
  if (hours > 0 && mins > 0) return `${hours}j ${mins}m`;
  if (hours > 0) return `${hours} jam`;
  return `${mins} menit`;
}

function splitTags(tags?: string) {
  return String(tags || "")
    .split(",")
    .map((t) => t.trim())
    .filter(Boolean);
}

const isRest = (activity: string) => /istirahat|tidur|break/i.test(activity);

const sameActivity = (a: string, b: string) => a.trim().toLowerCase() === b.trim().toLowerCase();

/* =========================================================
   TASK HELPERS
========================================================= */

function deadlineInfo(task: Task) {
  if (!task.deadline) {
    return { text: "Tanpa deadline", className: "border-zinc-800 bg-zinc-900 text-zinc-500", days: null as number | null };
  }

  if (task.status === "DONE") {
    return {
      text: `Selesai • ${formatDateID(task.deadline)}`,
      className: "border-emerald-900/60 bg-emerald-950/40 text-emerald-300",
      days: 0,
    };
  }

  const deadline = parseLocalDate(task.deadline);
  const now = parseLocalDate(today());

  if (!deadline || !now) {
    return { text: formatDateID(task.deadline), className: "border-zinc-800 bg-zinc-900 text-zinc-400", days: null };
  }

  const diff = Math.round((deadline.getTime() - now.getTime()) / 86400000);
  const at = task.deadlineTime ? ` · ${String(task.deadlineTime).slice(0, 5)}` : "";

  if (diff < 0) return { text: `Terlambat ${Math.abs(diff)} hari`, className: "border-red-900/70 bg-red-950/50 text-red-300", days: diff };
  if (diff === 0) return { text: `Hari ini${at}`, className: "border-red-800 bg-red-950/60 text-red-200", days: diff };
  if (diff === 1) return { text: `Besok${at}`, className: "border-orange-800 bg-orange-950/50 text-orange-200", days: diff };
  if (diff <= 3) return { text: `${diff} hari lagi${at}`, className: "border-orange-900/70 bg-orange-950/40 text-orange-300", days: diff };
  if (diff <= 7) return { text: `${diff} hari lagi${at}`, className: "border-amber-900/60 bg-amber-950/40 text-amber-300", days: diff };

  return { text: `${formatDateID(task.deadline)}${at}`, className: "border-zinc-800 bg-zinc-900 text-zinc-400", days: diff };
}

function priorityClass(priority: Task["priority"]) {
  if (priority === "URGENT") return "border-red-900/70 bg-red-950/60 text-red-300";
  if (priority === "HIGH") return "border-orange-900/70 bg-orange-950/50 text-orange-300";
  if (priority === "MEDIUM") return "border-amber-900/60 bg-amber-950/40 text-amber-300";
  return "border-zinc-800 bg-zinc-900 text-zinc-400";
}

function priorityLabel(priority: Task["priority"]) {
  if (priority === "URGENT") return "Mendesak";
  if (priority === "HIGH") return "Tinggi";
  if (priority === "MEDIUM") return "Sedang";
  return "Rendah";
}

function statusLabel(status: Task["status"]) {
  if (status === "TODO") return "To Do";
  if (status === "DOING") return "Doing";
  return "Done";
}

const statusDot = { TODO: "bg-zinc-400", DOING: "bg-amber-400", DONE: "bg-emerald-400" };

function taskSort(a: Task, b: Task) {
  if (a.status === "DONE" && b.status !== "DONE") return 1;
  if (b.status === "DONE" && a.status !== "DONE") return -1;
  if (!a.deadline && b.deadline) return 1;
  if (a.deadline && !b.deadline) return -1;
  return String(a.deadline || "").localeCompare(String(b.deadline || ""));
}

function progressColor(pct: number) {
  if (pct >= 100) return "bg-emerald-400";
  if (pct >= 50) return "bg-white";
  if (pct > 0) return "bg-amber-400";
  return "bg-zinc-600";
}

/* =========================================================
   TOAST
========================================================= */

type ToastItem = { id: number; text: string; tone: "success" | "error" };

const toastListeners = new Set<(t: ToastItem) => void>();

function notify(text: string, tone: ToastItem["tone"] = "success") {
  const item = { id: Date.now() + Math.random(), text, tone };
  toastListeners.forEach((listener) => listener(item));
}

function Toaster() {
  const [items, setItems] = useState<ToastItem[]>([]);

  useEffect(() => {
    const listener = (item: ToastItem) => {
      setItems((current) => [...current.slice(-2), item]);
      setTimeout(() => setItems((current) => current.filter((x) => x.id !== item.id)), 3200);
    };
    toastListeners.add(listener);
    return () => {
      toastListeners.delete(listener);
    };
  }, []);

  return (
    <div
      aria-live="polite"
      className="pointer-events-none fixed inset-x-0 bottom-24 z-50 flex flex-col items-center gap-2 px-4 md:bottom-6 md:items-end md:pr-6"
    >
      {items.map((item) => (
        <div
          key={item.id}
          className={`toast-in pointer-events-auto flex max-w-sm items-center gap-2.5 rounded-xl border px-4 py-3 text-sm shadow-2xl shadow-black/50 backdrop-blur ${
            item.tone === "error"
              ? "border-rose-900 bg-rose-950/95 text-rose-100"
              : "border-zinc-700 bg-zinc-900/95 text-zinc-100"
          }`}
        >
          {item.tone === "error" ? (
            <TriangleAlert size={16} className="shrink-0 text-rose-300" />
          ) : (
            <CircleCheck size={16} className="shrink-0 text-emerald-400" />
          )}
          {item.text}
        </div>
      ))}
    </div>
  );
}

/* =========================================================
   SHARED UI
========================================================= */

function PageHeader({ title, subtitle, children }: { title: React.ReactNode; subtitle?: React.ReactNode; children?: React.ReactNode }) {
  return (
    <div className="mb-6 flex flex-col gap-4 sm:flex-row sm:items-end sm:justify-between">
      <div className="min-w-0">
        <h1 className="text-2xl font-bold tracking-tight sm:text-3xl">{title}</h1>
        {subtitle && <p className="mt-1.5 text-sm text-zinc-400">{subtitle}</p>}
      </div>
      {children && <div className="flex w-full shrink-0 flex-wrap items-center gap-2 sm:w-auto">{children}</div>}
    </div>
  );
}

function SectionTitle({ title, subtitle, right }: { title: React.ReactNode; subtitle?: React.ReactNode; right?: React.ReactNode }) {
  return (
    <div className="mb-4 flex items-start justify-between gap-3">
      <div className="min-w-0">
        <h2 className="font-semibold text-zinc-100">{title}</h2>
        {subtitle && <p className="mt-0.5 text-xs text-zinc-500">{subtitle}</p>}
      </div>
      {right}
    </div>
  );
}

function Metric({
  icon,
  label,
  value,
  hint,
  tone = "zinc",
  onClick,
}: {
  icon: React.ReactElement<any>;
  label: string;
  value: React.ReactNode;
  hint?: React.ReactNode;
  tone?: Tone;
  onClick?: () => void;
}) {
  const body = (
    <>
      <div className="mb-4 flex items-center justify-between">
        <span className={`grid h-9 w-9 place-items-center rounded-xl ${tones[tone]}`}>
          {React.cloneElement(icon, { size: 18 })}
        </span>
        {onClick && <ArrowUpRight size={16} className="text-zinc-600 transition group-hover:text-zinc-300" />}
      </div>
      <div className="truncate text-2xl font-bold tabular-nums tracking-tight">{value}</div>
      <div className="mt-1 text-xs text-zinc-500">{label}</div>
      {hint && <div className="mt-2 truncate text-xs text-zinc-400">{hint}</div>}
    </>
  );

  if (!onClick) return <div className={card}>{body}</div>;

  return (
    <button type="button" onClick={onClick} className={`${card} group text-left transition hover:border-zinc-700 hover:bg-zinc-900/70`}>
      {body}
    </button>
  );
}

function ProgressBar({ pct, className = "h-2" }: { pct: number; className?: string }) {
  return (
    <div className={`overflow-hidden rounded-full bg-zinc-800 ${className}`}>
      <div className={`h-full rounded-full transition-all duration-500 ${progressColor(pct)}`} style={{ width: `${Math.min(100, pct)}%` }} />
    </div>
  );
}

function EmptyState({ icon, title, text, action }: { icon: React.ReactElement<any>; title: string; text?: string; action?: React.ReactNode }) {
  return (
    <div className="flex flex-col items-center rounded-xl border border-dashed border-zinc-800 px-6 py-8 text-center">
      <span className="mb-3 grid h-10 w-10 place-items-center rounded-xl bg-zinc-900 text-zinc-500">
        {React.cloneElement(icon, { size: 18 })}
      </span>
      <div className="text-sm font-medium text-zinc-300">{title}</div>
      {text && <p className="mt-1 max-w-xs text-xs text-zinc-500">{text}</p>}
      {action && <div className="mt-4">{action}</div>}
    </div>
  );
}

function Field({ label, hint, className = "", children }: { label: string; hint?: React.ReactNode; className?: string; children: React.ReactNode }) {
  return (
    <label className={`block ${className}`}>
      <span className="mb-1.5 block text-xs font-medium text-zinc-400">{label}</span>
      {children}
      {hint && <span className="mt-1.5 block text-[11px] text-zinc-500">{hint}</span>}
    </label>
  );
}

function Segmented<T extends string>({
  value,
  options,
  onChange,
}: {
  value: T;
  options: { value: T; label: React.ReactNode; activeClass?: string }[];
  onChange: (v: T) => void;
}) {
  return (
    <div className="flex rounded-xl border border-zinc-800 bg-zinc-950 p-1">
      {options.map((o) => (
        <button
          key={o.value}
          type="button"
          onClick={() => onChange(o.value)}
          className={`flex flex-1 items-center justify-center gap-1.5 rounded-lg px-3 py-2 text-xs font-semibold transition ${
            value === o.value ? o.activeClass || "bg-white text-black" : "text-zinc-500 hover:text-zinc-200"
          }`}
        >
          {o.label}
        </button>
      ))}
    </div>
  );
}

function QuickChips({ items, onPick, active }: { items: { label: string; value: string }[]; onPick: (v: string) => void; active?: string }) {
  return (
    <div className="flex flex-wrap gap-1.5">
      {items.map((item) => (
        <button
          key={item.label}
          type="button"
          onClick={() => onPick(item.value)}
          className={`rounded-lg border px-2.5 py-1 text-[11px] transition ${
            active === item.value
              ? "border-white bg-white font-semibold text-black"
              : "border-zinc-800 bg-zinc-900 text-zinc-400 hover:border-zinc-700 hover:text-zinc-200"
          }`}
        >
          {item.label}
        </button>
      ))}
    </div>
  );
}

function LoadingSkeleton() {
  return (
    <div className="animate-pulse">
      <div className="mb-2 h-8 w-56 rounded-lg bg-zinc-900" />
      <div className="mb-6 h-4 w-80 max-w-full rounded bg-zinc-900" />
      <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 xl:grid-cols-4">
        {[0, 1, 2, 3].map((i) => (
          <div key={i} className="h-36 rounded-2xl bg-zinc-900/70" />
        ))}
      </div>
      <div className="mt-4 grid grid-cols-1 gap-4 lg:grid-cols-2">
        <div className="h-72 rounded-2xl bg-zinc-900/70" />
        <div className="h-72 rounded-2xl bg-zinc-900/70" />
      </div>
    </div>
  );
}

/* =========================================================
   MAIN APP
========================================================= */

const NAV = [
  { key: "dashboard", label: "Dashboard", short: "Beranda", Icon: LayoutDashboard },
  { key: "tasks", label: "Task", short: "Task", Icon: CheckSquare },
  { key: "agenda", label: "Agenda", short: "Agenda", Icon: CalendarClock },
  { key: "finance", label: "Keuangan", short: "Uang", Icon: WalletCards },
  { key: "daily", label: "Target Harian", short: "Harian", Icon: Clock3 },
] as const;

const TAB_STORAGE = "dinar-os-tab";

export default function PersonalOS() {
  const [tab, setTabState] = useState<TabKey>("dashboard");
  const [theme, setThemeState] = useState<Theme>("dark");

  // Tema awal sudah dipasang Layout.astro sebelum halaman tampil; di sini cukup dibaca.
  useEffect(() => {
    const current: Theme = document.documentElement.dataset.theme === "light" ? "light" : "dark";
    applyChartTheme(current);
    setThemeState(current);
  }, []);

  function toggleTheme() {
    const next: Theme = theme === "dark" ? "light" : "dark";
    document.documentElement.dataset.theme = next;
    document.querySelector('meta[name="theme-color"]')?.setAttribute("content", chartPalette[next].meta);
    try {
      localStorage.setItem(THEME_KEY, next);
    } catch {}
    applyChartTheme(next);
    setThemeState(next);
  }

  const [data, setData] = useState<Data>({
    tasks: [],
    transactions: [],
    targets: [],
    timeLogs: [],
    dashboard: {},
  });

  const [loading, setLoading] = useState(true);
  const [syncing, setSyncing] = useState(false);
  const [error, setError] = useState("");
  const [lastSync, setLastSync] = useState<Date | null>(null);
  const [agenda, setAgenda] = useState<AgendaState>({ status: "loading", events: [] });

  // Agenda diambil terpisah: kalau Google Calendar lambat / belum tersambung, data utama tetap tampil.
  async function loadAgenda() {
    try {
      const res = await getApi("agenda", { past: "7", days: "60" });
      setAgenda(
        res?.connected
          ? { status: "connected", calendarName: res.calendarName, events: res.events || [] }
          : { status: "disconnected", events: [], reason: res?.reason, shareWith: res?.shareWith, calendarId: res?.calendarId, editorUrl: res?.editorUrl, error: res?.error }
      );
    } catch (e: any) {
      setAgenda((current) => ({ ...current, status: "error", error: e?.message || "Gagal memuat agenda." }));
    }
  }

  async function refresh() {
    setSyncing(true);
    setError("");
    const agendaDone = loadAgenda();
    try {
      setData(await getApi());
      setLastSync(new Date());
    } catch (e: any) {
      setError(e?.message || "Gagal memuat data.");
    } finally {
      setLoading(false);
      await agendaDone;
      setSyncing(false);
    }
  }

  function mutate(fn: (d: Data) => Data) {
    setData((current) => fn(current));
  }

  // Tandai agenda selesai / batal selesai (langsung tampil, lalu disimpan).
  async function setEventDone(ev: AgendaEvent, done: boolean) {
    const apply = (value: boolean) =>
      setAgenda((current) => ({
        ...current,
        events: current.events.map((x) => (x.id === ev.id && x.date === ev.date ? { ...x, done: value } : x)),
      }));
    apply(done);
    try {
      await postApi("setAgendaDone", { id: ev.id, date: ev.date, done });
      notify(done ? "Agenda ditandai selesai" : "Agenda dibuka lagi");
    } catch (err: any) {
      apply(!!ev.done);
      notify(err?.message || "Gagal mengubah status agenda.", "error");
    }
  }

  function setTab(next: TabKey) {
    setTabState(next);
    try {
      localStorage.setItem(TAB_STORAGE, next);
    } catch {}
    window.scrollTo({ top: 0, behavior: "instant" as ScrollBehavior });
  }

  useEffect(() => {
    try {
      const saved = localStorage.getItem(TAB_STORAGE) as TabKey | null;
      if (saved && NAV.some((n) => n.key === saved)) setTabState(saved);
    } catch {}
    refresh();
  }, []);

  const stats = useMemo(() => {
    const balance = data.transactions.reduce(
      (a, t) => a + (t.type === "INCOME" ? Number(t.amount) : -Number(t.amount)),
      0
    );
    const pending = data.tasks.filter((t) => t.status !== "DONE").length;
    const overdue = data.tasks.filter((t) => {
      const info = deadlineInfo(t);
      return t.status !== "DONE" && info.days !== null && info.days < 0;
    }).length;
    const todayLogs = data.timeLogs.filter((x) => x.date === today());
    const focusMin = todayLogs.filter((x) => !isRest(x.activity)).reduce((a, x) => a + Number(x.durationMinutes), 0);
    const restMin = todayLogs.filter((x) => isRest(x.activity)).reduce((a, x) => a + Number(x.durationMinutes), 0);
    return { balance, pending, overdue, focusMin, restMin };
  }, [data]);

  const page: PageProps = { theme, data, refresh, mutate, agenda, setEventDone };

  return (
    <div className="min-h-screen overflow-x-clip bg-zinc-950 text-zinc-100">
      <header
        className="sticky top-0 z-30 border-b border-zinc-800/70 bg-zinc-950/80 backdrop-blur-xl"
        style={{ paddingTop: "env(safe-area-inset-top)" }}
      >
        <div className="mx-auto flex max-w-7xl items-center justify-between gap-3 px-4 py-3">
          <div className="flex min-w-0 items-center gap-3">
            <div className="grid h-10 w-10 shrink-0 place-items-center rounded-2xl bg-white text-lg font-black text-black shadow-lg shadow-white/10">
              D
            </div>
            <div className="min-w-0">
              <div className="truncate font-semibold leading-tight">Dinar Personal OS</div>
              <div className="truncate text-xs text-zinc-500">{longDate(today())}</div>
            </div>
          </div>

          <div className="flex items-center gap-2">
            {lastSync && (
              <span className="hidden text-xs text-zinc-600 sm:inline">
                {syncing
                  ? "Menyinkronkan..."
                  : `Sinkron ${lastSync.toLocaleTimeString("id-ID", { hour: "2-digit", minute: "2-digit" })}`}
              </span>
            )}
            <button
              onClick={toggleTheme}
              title={theme === "dark" ? "Ganti ke mode terang" : "Ganti ke mode gelap"}
              aria-label={theme === "dark" ? "Ganti ke mode terang" : "Ganti ke mode gelap"}
              className={iconBtn}
            >
              {theme === "dark" ? <Sun size={16} /> : <Moon size={16} />}
            </button>
            <button onClick={refresh} disabled={syncing} title="Muat ulang data" aria-label="Muat ulang data" className={iconBtn}>
              <RefreshCcw size={16} className={syncing ? "animate-spin" : ""} />
            </button>
            <form method="POST" action="/api/logout">
              <button title="Keluar" aria-label="Keluar" className={iconBtn}>
                <LogOut size={16} />
              </button>
            </form>
          </div>
        </div>

        {syncing && !loading && (
          <div className="absolute inset-x-0 bottom-0 h-0.5 overflow-hidden">
            <div className="sync-bar h-full w-1/3 bg-gradient-to-r from-transparent via-white/80 to-transparent" />
          </div>
        )}
      </header>

      <div className="mx-auto grid max-w-7xl grid-cols-1 md:grid-cols-[232px_minmax(0,1fr)]">
        <aside className="hidden border-r border-zinc-800/70 md:block">
          <nav className="sticky top-[65px] space-y-1 p-3">
            {NAV.map(({ key, label, Icon }) => {
              const active = tab === key;
              return (
                <button
                  key={key}
                  onClick={() => setTab(key)}
                  aria-current={active ? "page" : undefined}
                  className={`flex w-full items-center gap-3 rounded-xl px-3 py-2.5 text-sm transition ${
                    active ? "bg-white font-semibold text-black" : "text-zinc-400 hover:bg-zinc-900 hover:text-zinc-100"
                  }`}
                >
                  <Icon size={18} />
                  <span className="flex-1 text-left">{label}</span>
                  {key === "tasks" && !loading && stats.pending > 0 && (
                    <span
                      className={`rounded-md px-1.5 py-0.5 text-[10px] font-bold tabular-nums ${
                        stats.overdue > 0 ? "bg-red-500 text-white" : active ? "bg-black/10" : "bg-zinc-800 text-zinc-300"
                      }`}
                      title={stats.overdue > 0 ? `${stats.overdue} task terlambat` : undefined}
                    >
                      {stats.pending}
                    </span>
                  )}
                </button>
              );
            })}
          </nav>
        </aside>

        <main className="min-w-0 px-4 pb-32 pt-5 md:px-8 md:pb-12 md:pt-8">
          {error && (
            <div className="mb-5 flex items-center justify-between gap-3 rounded-xl border border-red-900/70 bg-red-950/40 p-3 text-sm text-red-200">
              <span className="flex items-center gap-2">
                <TriangleAlert size={16} className="shrink-0" />
                {error}
              </span>
              <button onClick={refresh} className="shrink-0 rounded-lg border border-red-900 px-3 py-1 text-xs hover:bg-red-950">
                Coba lagi
              </button>
            </div>
          )}

          {loading ? (
            <LoadingSkeleton />
          ) : (
            <div key={tab} className="fade-in">
              {tab === "dashboard" ? (
                <Dashboard {...page} stats={stats} goTo={setTab} />
              ) : tab === "tasks" ? (
                <Tasks {...page} />
              ) : tab === "agenda" ? (
                <Agenda {...page} goTo={setTab} />
              ) : tab === "finance" ? (
                <Finance {...page} balance={stats.balance} />
              ) : (
                <Daily {...page} />
              )}
            </div>
          )}
        </main>
      </div>

      <nav
        className="fixed inset-x-0 bottom-0 z-40 border-t border-zinc-800/80 bg-zinc-950/90 backdrop-blur-xl md:hidden"
        style={{ paddingBottom: "env(safe-area-inset-bottom)" }}
      >
        <div className="grid grid-cols-5 px-1 py-1.5">
          {NAV.map(({ key, short, Icon }) => {
            const active = tab === key;
            return (
              <button
                key={key}
                onClick={() => setTab(key)}
                aria-current={active ? "page" : undefined}
                className={`relative grid place-items-center gap-0.5 py-1 text-[10px] font-medium transition ${
                  active ? "text-white" : "text-zinc-500"
                }`}
              >
                <span className={`grid h-8 w-12 place-items-center rounded-full transition ${active ? "bg-white text-black" : ""}`}>
                  <Icon size={19} />
                </span>
                {short}
                {key === "tasks" && stats.overdue > 0 && (
                  <span className="absolute right-[calc(50%-20px)] top-0.5 h-2 w-2 rounded-full bg-red-500 ring-2 ring-zinc-950" />
                )}
              </button>
            );
          })}
        </div>
      </nav>

      <Toaster />
    </div>
  );
}

/* =========================================================
   DASHBOARD
========================================================= */

function Dashboard({
  theme,
  data,
  stats,
  goTo,
  agenda,
}: PageProps & {
  stats: { balance: number; pending: number; overdue: number; focusMin: number; restMin: number };
  goTo: (tab: TabKey) => void;
}) {
  const todayKey = today();
  const thisMonth = todayKey.slice(0, 7);

  const weekEnd = addDays(todayKey, 7);
  const upcomingAgenda = agenda.events
    .filter((ev) => (ev.endDate || ev.date) >= todayKey && ev.date <= weekEnd && !isEventDone(ev))
    .sort((a, b) => a.date.localeCompare(b.date) || String(a.start).localeCompare(String(b.start)))
    .slice(0, 5);

  const counts = STATUSES.map((s) => data.tasks.filter((x) => x.status === s).length);
  const totalTasks = data.tasks.length;

  const statusData = {
    labels: STATUSES.map(statusLabel),
    datasets: [
      {
        data: counts,
        backgroundColor: [...chartPalette[theme].status],
        borderColor: chartPalette[theme].ring,
        borderWidth: 3,
        hoverOffset: 4,
      },
    ],
  };

  const last7 = Array.from({ length: 7 }, (_, i) => addDays(todayKey, i - 6));

  const activity = {
    labels: last7.map((d) => (d === todayKey ? "Hari ini" : weekdayShort(d))),
    datasets: [
      {
        label: "Menit aktivitas",
        data: last7.map((d) =>
          data.timeLogs.filter((x) => x.date === d).reduce((a, x) => a + Number(x.durationMinutes), 0)
        ),
        backgroundColor: last7.map((d) => (d === todayKey ? chartPalette[theme].today : chartPalette[theme].bar)),
        borderRadius: 6,
        maxBarThickness: 36,
      },
    ],
  };

  const upcoming = [...data.tasks].filter((x) => x.status !== "DONE" && x.deadline).sort(taskSort).slice(0, 5);
  const dueToday = data.tasks.filter((t) => t.status !== "DONE" && t.deadline === todayKey).length;

  const todaysLogs = data.timeLogs.filter((x) => x.date === todayKey);

  const targetProgress = data.targets
    .filter((x) => x.date === todayKey)
    .map((target) => {
      const actual = todaysLogs
        .filter((log) => sameActivity(log.activity, target.activity))
        .reduce((sum, log) => sum + Number(log.durationMinutes || 0), 0);
      const targetMinutes = Number(target.targetMinutes || 0);
      const pct = targetMinutes > 0 ? Math.min(100, Math.round((actual / targetMinutes) * 100)) : 0;
      return { ...target, actual, pct };
    });

  const dailyProductivity =
    targetProgress.length > 0 ? Math.round(targetProgress.reduce((sum, item) => sum + item.pct, 0) / targetProgress.length) : 0;

  const completedTargets = targetProgress.filter((item) => item.pct >= 100).length;

  const monthTx = data.transactions.filter((t) => String(t.date).slice(0, 7) === thisMonth);
  const monthNet = monthTx.reduce((a, t) => a + (t.type === "INCOME" ? Number(t.amount) : -Number(t.amount)), 0);

  const recentTx = [...data.transactions]
    .sort((a, b) => String(b.date).localeCompare(String(a.date)) || String(b.createdAt || "").localeCompare(String(a.createdAt || "")))
    .slice(0, 5);

  const summary = [
    stats.overdue > 0 ? `${stats.overdue} task terlambat` : null,
    dueToday > 0 ? `${dueToday} deadline hari ini` : null,
    targetProgress.length > 0 ? `${completedTargets}/${targetProgress.length} target harian tercapai` : null,
  ].filter(Boolean);

  return (
    <>
      <PageHeader
        title={`${greeting()}, Dinar`}
        subtitle={summary.length > 0 ? summary.join(" · ") : "Semua aman. Yuk tentukan target hari ini."}
      />

      <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 xl:grid-cols-4">
        <Metric
          icon={<CheckSquare />}
          tone="sky"
          label="Task aktif"
          value={stats.pending}
          hint={stats.overdue > 0 ? <span className="text-red-300">{stats.overdue} terlambat</span> : "Tidak ada yang terlambat"}
          onClick={() => goTo("tasks")}
        />
        <Metric
          icon={<Wallet />}
          tone="emerald"
          label="Saldo"
          value={money(stats.balance)}
          hint={
            <>
              Bulan ini{" "}
              <span className={monthNet >= 0 ? "text-emerald-400" : "text-rose-400"}>{signedMoney(monthNet)}</span>
            </>
          }
          onClick={() => goTo("finance")}
        />
        <Metric
          icon={<Target />}
          tone="violet"
          label="Produktivitas hari ini"
          value={`${dailyProductivity}%`}
          hint={`${completedTargets}/${targetProgress.length} target tercapai`}
          onClick={() => goTo("daily")}
        />
        <Metric
          icon={<Timer />}
          tone="amber"
          label="Waktu tercatat hari ini"
          value={formatMinutes(stats.focusMin + stats.restMin)}
          hint={`Fokus ${formatMinutes(stats.focusMin)} · Istirahat ${formatMinutes(stats.restMin)}`}
          onClick={() => goTo("daily")}
        />
      </div>

      <div className="mt-4 grid grid-cols-1 gap-4 lg:grid-cols-2">
        <section className={card}>
          <SectionTitle
            title="Deadline terdekat"
            subtitle="Task belum selesai, paling mendesak di atas."
            right={
              <button onClick={() => goTo("tasks")} className="inline-flex items-center gap-1 text-xs text-zinc-400 hover:text-white">
                Semua <ArrowRight size={13} />
              </button>
            }
          />

          {upcoming.length === 0 ? (
            <EmptyState icon={<CalendarDays />} title="Belum ada task dengan deadline" text="Tambahkan deadline supaya prioritasmu kelihatan di sini." />
          ) : (
            <div className="space-y-2">
              {upcoming.map((x) => {
                const info = deadlineInfo(x);
                return (
                  <div key={x.id} className="flex items-center justify-between gap-3 rounded-xl border border-zinc-800/70 bg-zinc-950/60 p-3">
                    <div className="flex min-w-0 items-center gap-3">
                      <span className={`h-2 w-2 shrink-0 rounded-full ${statusDot[x.status]}`} />
                      <div className="min-w-0">
                        <div className="truncate text-sm font-medium">{x.title}</div>
                        <div className="mt-0.5 text-xs text-zinc-500">
                          {formatDateID(x.deadline)} · {statusLabel(x.status)}
                        </div>
                      </div>
                    </div>
                    <span className={`${chip} shrink-0 ${info.className}`}>{info.text}</span>
                  </div>
                );
              })}
            </div>
          )}
        </section>

        <section className={card}>
          <SectionTitle
            title="Target harian"
            subtitle={`${completedTargets}/${targetProgress.length} target selesai hari ini`}
            right={<div className="text-2xl font-black tabular-nums">{dailyProductivity}%</div>}
          />

          {targetProgress.length === 0 ? (
            <EmptyState
              icon={<Target />}
              title="Belum ada target hari ini"
              action={
                <button onClick={() => goTo("daily")} className={btnGhost}>
                  <Plus size={15} /> Buat target
                </button>
              }
            />
          ) : (
            <div className="space-y-4">
              {targetProgress.slice(0, 6).map((item) => (
                <div key={item.id}>
                  <div className="mb-1.5 flex items-center justify-between gap-3 text-xs">
                    <span className="truncate font-medium">{item.activity}</span>
                    <span className="shrink-0 tabular-nums text-zinc-500">
                      {formatMinutes(item.actual)} / {formatMinutes(Number(item.targetMinutes))}
                    </span>
                  </div>
                  <ProgressBar pct={item.pct} />
                </div>
              ))}
            </div>
          )}
        </section>
      </div>

      <div className="mt-4 grid grid-cols-1 gap-4 lg:grid-cols-[minmax(0,1fr)_minmax(0,1.4fr)]">
        <section className={card}>
          <SectionTitle title="Status task" subtitle="Sebaran seluruh task." />
          {totalTasks === 0 ? (
            <EmptyState icon={<CheckSquare />} title="Belum ada task" />
          ) : (
            <div className="flex flex-col items-center gap-5 sm:flex-row lg:flex-col xl:flex-row">
              <div className="relative h-44 w-44 shrink-0">
                <Doughnut
                  key={theme}
                  data={statusData}
                  options={{ maintainAspectRatio: false, cutout: "72%", plugins: { legend: { display: false } } }}
                />
                <div className="pointer-events-none absolute inset-0 grid place-items-center text-center">
                  <div>
                    <div className="text-3xl font-black tabular-nums">{totalTasks}</div>
                    <div className="text-[11px] text-zinc-500">total task</div>
                  </div>
                </div>
              </div>
              <div className="w-full space-y-2">
                {STATUSES.map((s, i) => (
                  <div key={s} className="flex items-center justify-between rounded-lg bg-zinc-950/60 px-3 py-2 text-sm">
                    <span className="flex items-center gap-2">
                      <span className={`h-2.5 w-2.5 rounded-full ${statusDot[s]}`} />
                      {statusLabel(s)}
                    </span>
                    <span className="font-semibold tabular-nums">
                      {counts[i]}
                      <span className="ml-1 text-xs font-normal text-zinc-500">({Math.round((counts[i] / totalTasks) * 100)}%)</span>
                    </span>
                  </div>
                ))}
              </div>
            </div>
          )}
        </section>

        <section className={card}>
          <SectionTitle title="Aktivitas 7 hari" subtitle="Total menit tercatat per hari." />
          <div className="h-56">
            <Bar
              key={theme}
              data={activity}
              options={{
                maintainAspectRatio: false,
                plugins: {
                  legend: { display: false },
                  tooltip: { callbacks: { label: (ctx) => formatMinutes(Number(ctx.raw)) } },
                },
                scales: {
                  x: { grid: { display: false } },
                  y: { beginAtZero: true, ticks: { callback: (v) => `${v}m` } },
                },
              }}
            />
          </div>
        </section>
      </div>

      <div className="mt-4 grid grid-cols-1 gap-4 lg:grid-cols-2">
      <section className={card}>
        <SectionTitle
          title="Agenda mendatang"
          subtitle={agenda.status === "connected" ? `Dari Google Calendar · ${agenda.calendarName}` : undefined}
          right={
            <button onClick={() => goTo("agenda")} className="inline-flex items-center gap-1 text-xs text-zinc-400 hover:text-white">
              Agenda <ArrowRight size={13} />
            </button>
          }
        />
        {agenda.status === "loading" ? (
          <div className="h-24 animate-pulse rounded-xl bg-zinc-900" />
        ) : agenda.status !== "connected" ? (
          <EmptyState
            icon={<CalendarClock />}
            title="Google Calendar belum tersambung"
            action={
              <button onClick={() => goTo("agenda")} className={btnGhost}>
                Sambungkan
              </button>
            }
          />
        ) : upcomingAgenda.length === 0 ? (
          <EmptyState icon={<CalendarClock />} title="Tidak ada agenda 7 hari ke depan" />
        ) : (
          <div className="divide-y divide-zinc-800/70">
            {upcomingAgenda.map((ev) => (
              <AgendaRow key={`${ev.id}-${ev.date}`} ev={ev} showDate />
            ))}
          </div>
        )}
      </section>

      <section className={card}>
        <SectionTitle
          title="Transaksi terakhir"
          right={
            <button onClick={() => goTo("finance")} className="inline-flex items-center gap-1 text-xs text-zinc-400 hover:text-white">
              Keuangan <ArrowRight size={13} />
            </button>
          }
        />
        {recentTx.length === 0 ? (
          <EmptyState icon={<WalletCards />} title="Belum ada transaksi" />
        ) : (
          <div className="divide-y divide-zinc-800/70">
            {recentTx.map((t) => (
              <TxRow key={t.id} t={t} />
            ))}
          </div>
        )}
      </section>
      </div>
    </>
  );
}

/** Waktu agenda berakhir (agenda seharian berakhir di akhir harinya). */
function eventEndAt(ev: AgendaEvent) {
  const end = parseLocalDate(ev.endDate || ev.date);
  if (!end) return null;
  if (ev.allDay || !ev.end) {
    end.setDate(end.getDate() + 1);
    return end;
  }
  const [h, m] = ev.end.split(":").map(Number);
  end.setHours(h || 0, m || 0, 0, 0);
  return end;
}

/** Selesai = ditandai selesai, atau waktunya sudah lewat. */
function isEventDone(ev: AgendaEvent, now = Date.now()) {
  if (ev.done) return true;
  const end = eventEndAt(ev);
  return !!end && end.getTime() <= now;
}

/** Render ulang tiap menit supaya agenda yang baru lewat langsung jadi "selesai". */
function useMinuteTick() {
  const [, setTick] = useState(0);
  useEffect(() => {
    const timer = window.setInterval(() => setTick((x) => x + 1), 60000);
    return () => window.clearInterval(timer);
  }, []);
}

function eventTime(ev: AgendaEvent) {
  if (ev.allDay) return ev.endDate && ev.endDate !== ev.date ? `s/d ${formatDateID(ev.endDate)}` : "Seharian";
  return `${ev.start}–${ev.end}`;
}

function AgendaRow({ ev, showDate, right }: { ev: AgendaEvent; showDate?: boolean; right?: React.ReactNode }) {
  const done = isEventDone(ev);
  return (
    <div className="flex items-center gap-3 py-3">
      <span className={`grid h-9 w-9 shrink-0 place-items-center rounded-xl ${done ? tones.emerald : tones.sky}`}>
        {done ? <CircleCheck size={16} /> : <CalendarClock size={16} />}
      </span>
      <div className="min-w-0 flex-1">
        <div
          className={`line-clamp-2 break-words text-sm font-medium ${done ? "text-zinc-500 line-through decoration-zinc-600" : ""}`}
          title={ev.title}
        >
          {ev.title}
        </div>
        <div className="flex min-w-0 flex-wrap items-center gap-x-2 text-xs text-zinc-500">
          {done && <span className="font-medium text-emerald-400">Selesai</span>}
          {showDate && <span>{ev.date === today() ? "Hari ini" : `${weekdayShort(ev.date)}, ${formatDateID(ev.date)}`}</span>}
          <span className="tabular-nums">{eventTime(ev)}</span>
          {ev.location && (
            <span className="inline-flex min-w-0 max-w-full items-center gap-1">
              <MapPin size={11} className="shrink-0" />
              <span className="truncate">{ev.location}</span>
            </span>
          )}
        </div>
      </div>
      {right}
    </div>
  );
}

function TxRow({ t, right }: { t: Transaction; right?: React.ReactNode }) {
  const income = t.type === "INCOME";
  return (
    <div className="flex items-center gap-3 py-3">
      <span className={`grid h-9 w-9 shrink-0 place-items-center rounded-xl ${income ? tones.emerald : tones.rose}`}>
        {income ? <ArrowDownRight size={17} /> : <ArrowUpRight size={17} />}
      </span>
      <div className="min-w-0 flex-1">
        <div className="truncate text-sm font-medium">{t.category || t.note || "-"}</div>
        <div className="whitespace-nowrap text-xs text-zinc-500">{formatDateID(t.date)}</div>
      </div>
      <div className={`shrink-0 text-sm font-semibold tabular-nums ${income ? "text-emerald-400" : "text-rose-400"}`}>
        {income ? "+" : "−"}
        {money(Number(t.amount))}
      </div>
      {right}
    </div>
  );
}

/* =========================================================
   TASKS: BOARD + DEADLINE LIST + CALENDAR
========================================================= */

const emptyTaskForm = {
  title: "",
  description: "",
  priority: "MEDIUM" as Task["priority"],
  tags: "",
  deadline: "",
  deadlineTime: "",
  estimatedMinutes: "",
};

type TaskActions = {
  status: (id: string, status: Task["status"]) => Promise<void>;
  del: (id: string) => Promise<void>;
  edit: (task: Task) => void;
};

function Tasks({ data, refresh, mutate, agenda }: PageProps) {
  const [view, setView] = useState<"board" | "list" | "calendar">("board");
  const [calendarMonth, setCalendarMonth] = useState(() => {
    const now = parseLocalDate(today()) || new Date();
    return new Date(now.getFullYear(), now.getMonth(), 1);
  });
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState(emptyTaskForm);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [saving, setSaving] = useState(false);
  const [query, setQuery] = useState("");
  const [priority, setPriority] = useState<"ALL" | Task["priority"]>("ALL");
  const titleRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (showForm) titleRef.current?.focus();
  }, [showForm]);

  function closeForm() {
    setForm(emptyTaskForm);
    setEditingId(null);
    setShowForm(false);
  }

  function edit(task: Task) {
    setEditingId(task.id);
    setForm({
      title: task.title,
      description: task.description || "",
      priority: task.priority || "MEDIUM",
      tags: task.tags || "",
      deadline: task.deadline ? String(task.deadline).slice(0, 10) : "",
      deadlineTime: task.deadlineTime ? String(task.deadlineTime).slice(0, 5) : "",
      estimatedMinutes: Number(task.estimatedMinutes) > 0 ? String(task.estimatedMinutes) : "",
    });
    setShowForm(true);
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  async function save(e: React.FormEvent) {
    e.preventDefault();
    if (!form.title.trim()) return;
    const fields = {
      title: form.title.trim(),
      description: form.description.trim(),
      priority: form.priority,
      tags: form.tags.trim(),
      deadline: form.deadline,
      deadlineTime: form.deadline ? form.deadlineTime : "",
      estimatedMinutes: Number(form.estimatedMinutes || 0),
    };
    setSaving(true);
    try {
      if (editingId) {
        const id = editingId;
        mutate((d) => ({ ...d, tasks: d.tasks.map((t) => (t.id === id ? { ...t, ...fields } : t)) }));
        await postApi("updateTask", { id, patch: fields });
        notify("Task diperbarui");
      } else {
        await postApi("createTask", { task: { ...fields, status: "TODO" } });
        notify("Task ditambahkan");
      }
      closeForm();
      await refresh();
    } catch (err: any) {
      notify(err?.message || (editingId ? "Gagal mengubah task." : "Gagal menambah task."), "error");
    } finally {
      setSaving(false);
    }
  }

  async function status(id: string, next: Task["status"]) {
    mutate((d) => ({ ...d, tasks: d.tasks.map((t) => (t.id === id ? { ...t, status: next } : t)) }));
    try {
      await postApi("updateTask", { id, patch: { status: next } });
      if (next === "DONE") notify("Mantap, task selesai!");
    } catch (err: any) {
      notify(err?.message || "Gagal mengubah status.", "error");
    }
    await refresh();
  }

  async function del(id: string) {
    if (!confirm("Hapus task ini?")) return;
    if (editingId === id) closeForm();
    mutate((d) => ({ ...d, tasks: d.tasks.filter((t) => t.id !== id) }));
    try {
      await postApi("deleteTask", { id });
      notify("Task dihapus");
    } catch (err: any) {
      notify(err?.message || "Gagal menghapus task.", "error");
    }
    await refresh();
  }

  const q = query.trim().toLowerCase();
  const filtered = data.tasks.filter(
    (t) =>
      (priority === "ALL" || t.priority === priority) &&
      (!q || `${t.title} ${t.description || ""} ${t.tags || ""}`.toLowerCase().includes(q))
  );

  const open = data.tasks.filter((t) => t.status !== "DONE");
  const overdueCount = open.filter((t) => (deadlineInfo(t).days ?? 0) < 0).length;
  const todayCount = open.filter((t) => t.deadline === today()).length;
  const weekCount = open.filter((t) => {
    const d = deadlineInfo(t).days;
    return d !== null && d >= 0 && d <= 7;
  }).length;

  const actions: TaskActions = { status, del, edit };
  const filtering = q !== "" || priority !== "ALL";

  return (
    <>
      <PageHeader title="Task" subtitle="Kelola pekerjaan dan pantau tenggat waktumu.">
        <button onClick={() => (showForm ? closeForm() : setShowForm(true))} className={showForm ? btnGhost : btn}>
          {showForm ? <X size={16} /> : <Plus size={16} />}
          {showForm ? "Tutup" : "Tambah task"}
        </button>
      </PageHeader>

      <div className="mb-4 grid grid-cols-3 gap-2 sm:gap-3">
        {[
          { n: overdueCount, label: "Terlambat", cls: "border-red-900/50 bg-red-950/20 text-red-300" },
          { n: todayCount, label: "Hari ini", cls: "border-orange-900/50 bg-orange-950/20 text-orange-300" },
          { n: weekCount, label: "≤ 7 hari", cls: "border-amber-900/50 bg-amber-950/20 text-amber-300" },
        ].map((s) => (
          <div key={s.label} className={`rounded-2xl border p-3 sm:p-4 ${s.cls}`}>
            <div className="text-2xl font-bold tabular-nums">{s.n}</div>
            <div className="text-xs text-zinc-400">{s.label}</div>
          </div>
        ))}
      </div>

      {showForm && (
        <form
          onSubmit={save}
          className={`${card} fade-in mb-5 grid grid-cols-1 gap-4 md:grid-cols-2 ${editingId ? "ring-2 ring-amber-500/40" : ""}`}
        >
          {editingId && (
            <div className="flex items-center gap-2 text-sm font-semibold text-amber-300 md:col-span-2">
              <Pencil size={15} /> Edit task
            </div>
          )}
          <Field label="Nama task" className="md:col-span-2">
            <input
              ref={titleRef}
              className={input}
              placeholder="Contoh: Revisi bab 2 skripsi"
              required
              value={form.title}
              onChange={(e) => setForm({ ...form, title: e.target.value })}
            />
          </Field>

          <Field label="Deskripsi (opsional)" className="md:col-span-2">
            <input
              className={input}
              placeholder="Detail singkat"
              value={form.description}
              onChange={(e) => setForm({ ...form, description: e.target.value })}
            />
          </Field>

          <Field label="Prioritas" className="md:col-span-2">
            <Segmented
              value={form.priority}
              onChange={(v) => setForm({ ...form, priority: v })}
              options={PRIORITIES.map((p) => ({ value: p, label: priorityLabel(p), activeClass: `border ${priorityClass(p)}` }))}
            />
          </Field>

          <Field label="Deadline" hint="Isi jam (opsional) supaya pengingat H-1 hari & H-3 jam pas dengan jam deadline.">
            <div className="grid grid-cols-[minmax(0,1fr)_7.5rem] gap-2">
              <input
                className={input}
                type="date"
                aria-label="Tanggal deadline"
                value={form.deadline}
                onChange={(e) => setForm({ ...form, deadline: e.target.value, deadlineTime: e.target.value ? form.deadlineTime : "" })}
              />
              <input
                className={`${input} disabled:opacity-40`}
                type="time"
                aria-label="Jam deadline"
                disabled={!form.deadline}
                value={form.deadlineTime}
                onChange={(e) => setForm({ ...form, deadlineTime: e.target.value })}
              />
            </div>
            <div className="mt-2">
              <QuickChips
                active={form.deadline}
                onPick={(v) => setForm({ ...form, deadline: v })}
                items={[
                  { label: "Hari ini", value: today() },
                  { label: "Besok", value: addDays(today(), 1) },
                  { label: "+3 hari", value: addDays(today(), 3) },
                  { label: "+1 minggu", value: addDays(today(), 7) },
                ]}
              />
            </div>
          </Field>

          <div className="grid gap-4">
            <Field label="Estimasi (menit)">
              <input
                className={input}
                type="number"
                min="0"
                placeholder="Contoh: 60"
                value={form.estimatedMinutes}
                onChange={(e) => setForm({ ...form, estimatedMinutes: e.target.value })}
              />
            </Field>
            <Field label="Tag" hint="Pisahkan dengan koma: kerja, kuliah, pribadi">
              <input className={input} placeholder="kerja" value={form.tags} onChange={(e) => setForm({ ...form, tags: e.target.value })} />
            </Field>
          </div>

          <div className="grid grid-cols-[auto_1fr] gap-2 sm:flex sm:justify-end md:col-span-2">
            <button type="button" onClick={closeForm} className={btnGhost}>
              Batal
            </button>
            <button disabled={saving} className={btn}>
              {editingId ? <Pencil size={16} /> : <Plus size={16} />}
              {saving ? "Menyimpan..." : editingId ? "Simpan perubahan" : "Simpan task"}
            </button>
          </div>
        </form>
      )}

      <div className="mb-4 flex flex-col gap-2 lg:flex-row lg:items-center">
        <div className="relative flex-1">
          <Search size={15} className="pointer-events-none absolute left-3 top-1/2 -translate-y-1/2 text-zinc-500" />
          <input className={`${input} pl-9`} placeholder="Cari task, deskripsi, atau tag..." value={query} onChange={(e) => setQuery(e.target.value)} />
        </div>
        <div className="flex gap-2">
          <select className={`${input} lg:w-40`} value={priority} onChange={(e) => setPriority(e.target.value as any)} aria-label="Filter prioritas">
            <option value="ALL">Semua prioritas</option>
            {PRIORITIES.map((p) => (
              <option key={p} value={p}>
                {priorityLabel(p)}
              </option>
            ))}
          </select>
          <div className="flex shrink-0 rounded-xl border border-zinc-800 bg-zinc-950 p-1">
            {(
              [
                ["board", "Board", Columns3],
                ["list", "Deadline", List],
                ["calendar", "Kalender", CalendarDays],
              ] as const
            ).map(([key, label, Icon]) => (
              <button
                key={key}
                type="button"
                onClick={() => setView(key)}
                title={label}
                className={`flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-medium transition ${
                  view === key ? "bg-white text-black" : "text-zinc-400 hover:text-white"
                }`}
              >
                <Icon size={15} />
                <span className="hidden sm:inline">{label}</span>
              </button>
            ))}
          </div>
        </div>
      </div>

      {filtering && (
        <div className="mb-3 flex items-center gap-2 text-xs text-zinc-500">
          Menampilkan {filtered.length} dari {data.tasks.length} task
          <button
            onClick={() => {
              setQuery("");
              setPriority("ALL");
            }}
            className="text-zinc-300 underline-offset-2 hover:underline"
          >
            Reset filter
          </button>
        </div>
      )}

      {data.tasks.length === 0 ? (
        <div className={card}>
          <EmptyState
            icon={<CheckSquare />}
            title="Belum ada task"
            text="Mulai dengan satu hal kecil yang mau kamu selesaikan."
            action={
              <button onClick={() => setShowForm(true)} className={btn}>
                <Plus size={16} /> Tambah task pertama
              </button>
            }
          />
        </div>
      ) : view === "board" ? (
        <TaskBoard tasks={filtered} {...actions} />
      ) : view === "list" ? (
        <TaskDeadlineList tasks={[...filtered].sort(taskSort)} {...actions} />
      ) : (
        <TaskCalendar tasks={filtered} month={calendarMonth} setMonth={setCalendarMonth} status={status} events={agenda.events} />
      )}
    </>
  );
}

function TaskBoard({ tasks, status, del, edit }: { tasks: Task[] } & TaskActions) {
  return (
    <div className="grid grid-cols-1 gap-4 xl:grid-cols-3">
      {STATUSES.map((s) => {
        const items = tasks.filter((x) => x.status === s).sort(taskSort);
        return (
          <section key={s} className="rounded-2xl border border-zinc-800/80 bg-zinc-900/30 p-3">
            <div className="mb-3 flex items-center justify-between px-1">
              <h2 className="flex items-center gap-2 text-sm font-semibold">
                <span className={`h-2 w-2 rounded-full ${statusDot[s]}`} />
                {statusLabel(s)}
              </h2>
              <span className="rounded-md bg-zinc-800 px-2 py-0.5 text-xs tabular-nums text-zinc-400">{items.length}</span>
            </div>
            <div className="space-y-2.5">
              {items.length === 0 && (
                <div className="rounded-xl border border-dashed border-zinc-800 p-6 text-center text-xs text-zinc-600">Kosong</div>
              )}
              {items.map((t) => (
                <TaskCard key={t.id} task={t} status={status} del={del} edit={edit} />
              ))}
            </div>
          </section>
        );
      })}
    </div>
  );
}

function TaskMeta({ task }: { task: Task }) {
  const info = deadlineInfo(task);
  return (
    <div className="flex flex-wrap gap-1.5">
      <span className={`${chip} ${priorityClass(task.priority)}`}>{priorityLabel(task.priority)}</span>
      <span className={`${chip} inline-flex items-center gap-1 ${info.className}`}>
        <CalendarDays size={11} />
        {info.text}
      </span>
      {Number(task.estimatedMinutes) > 0 && (
        <span className={`${chip} inline-flex items-center gap-1 border-zinc-800 bg-zinc-900 text-zinc-400`}>
          <Timer size={11} />
          {formatMinutes(Number(task.estimatedMinutes))}
        </span>
      )}
      {splitTags(task.tags).map((tag) => (
        <span key={tag} className={`${chip} border-zinc-800 bg-zinc-950 text-zinc-400`}>
          #{tag}
        </span>
      ))}
    </div>
  );
}

function TaskCard({ task, status, del, edit }: { task: Task } & TaskActions) {
  const done = task.status === "DONE";
  return (
    <article className="rounded-xl border border-zinc-800 bg-zinc-950/70 p-3 transition hover:border-zinc-700">
      <div className="flex items-start justify-between gap-2">
        <div className="min-w-0">
          <div className={`text-sm font-semibold ${done ? "text-zinc-500 line-through" : ""}`}>{task.title}</div>
          {task.description && <p className="mt-1 line-clamp-2 text-xs text-zinc-500">{task.description}</p>}
        </div>
        <div className="flex shrink-0 items-center">
          <button onClick={() => edit(task)} title="Edit task" aria-label="Edit task" className="rounded-md p-1.5 text-zinc-500 transition hover:bg-zinc-800 hover:text-zinc-200">
            <Pencil size={14} />
          </button>
          <button onClick={() => del(task.id)} title="Hapus task" aria-label="Hapus task" className="rounded-md p-1.5 text-zinc-600 transition hover:bg-red-950/50 hover:text-red-400">
            <Trash2 size={14} />
          </button>
        </div>
      </div>

      <div className="mt-3">
        <TaskMeta task={task} />
      </div>

      <div className="mt-3 grid grid-cols-3 gap-1 rounded-lg bg-zinc-900 p-1">
        {STATUSES.map((x) => (
          <button
            key={x}
            type="button"
            disabled={x === task.status}
            onClick={() => status(task.id, x)}
            className={`rounded-md py-1.5 text-[11px] font-medium transition ${
              x === task.status ? "bg-white text-black" : "text-zinc-500 hover:bg-zinc-800 hover:text-zinc-200"
            }`}
          >
            {statusLabel(x)}
          </button>
        ))}
      </div>
    </article>
  );
}

function TaskDeadlineList({ tasks, status, del, edit }: { tasks: Task[] } & TaskActions) {
  const groups = [
    { key: "late", title: "Terlambat", test: (t: Task, d: number | null) => t.status !== "DONE" && d !== null && d < 0 },
    { key: "today", title: "Hari ini", test: (t: Task, d: number | null) => t.status !== "DONE" && d === 0 },
    { key: "week", title: "7 hari ke depan", test: (t: Task, d: number | null) => t.status !== "DONE" && d !== null && d > 0 && d <= 7 },
    { key: "later", title: "Nanti", test: (t: Task, d: number | null) => t.status !== "DONE" && d !== null && d > 7 },
    { key: "none", title: "Tanpa deadline", test: (t: Task, d: number | null) => t.status !== "DONE" && d === null },
    { key: "done", title: "Selesai", test: (t: Task) => t.status === "DONE" },
  ];

  return (
    <div className="space-y-5">
      {tasks.length === 0 && (
        <div className={card}>
          <EmptyState icon={<Search />} title="Tidak ada task yang cocok" />
        </div>
      )}

      {groups.map((g) => {
        const items = tasks.filter((t) => g.test(t, deadlineInfo(t).days));
        if (items.length === 0) return null;
        return (
          <section key={g.key}>
            <h2 className="mb-2 flex items-center gap-2 px-1 text-xs font-semibold uppercase tracking-wider text-zinc-500">
              {g.title}
              <span className="rounded-md bg-zinc-800 px-1.5 py-0.5 text-[10px] text-zinc-400">{items.length}</span>
            </h2>
            <div className="space-y-2">
              {items.map((task) => (
                <div
                  key={task.id}
                  className="flex flex-col gap-3 rounded-xl border border-zinc-800 bg-zinc-900/40 p-3 transition hover:border-zinc-700 sm:flex-row sm:items-center"
                >
                  <button
                    type="button"
                    onClick={() => status(task.id, task.status === "DONE" ? "TODO" : "DONE")}
                    title={task.status === "DONE" ? "Tandai belum selesai" : "Tandai selesai"}
                    aria-label={task.status === "DONE" ? "Tandai belum selesai" : "Tandai selesai"}
                    className={`hidden h-5 w-5 shrink-0 place-items-center rounded-md border transition sm:grid ${
                      task.status === "DONE" ? "border-emerald-500 bg-emerald-500 text-black" : "border-zinc-600 hover:border-zinc-300"
                    }`}
                  >
                    {task.status === "DONE" && <CircleCheck size={13} />}
                  </button>
                  <div className="min-w-0 flex-1">
                    <div className={`mb-2 font-medium ${task.status === "DONE" ? "text-zinc-500 line-through" : ""}`}>{task.title}</div>
                    <TaskMeta task={task} />
                  </div>
                  <div className="flex items-center gap-2">
                    <select
                      value={task.status}
                      onChange={(e) => status(task.id, e.target.value as Task["status"])}
                      aria-label="Ubah status"
                      className="flex-1 rounded-lg border border-zinc-800 bg-zinc-950 px-2 py-2 text-xs outline-none focus:border-zinc-600 sm:flex-none"
                    >
                      {STATUSES.map((s) => (
                        <option key={s} value={s}>
                          {statusLabel(s)}
                        </option>
                      ))}
                    </select>
                    <button onClick={() => edit(task)} title="Edit task" aria-label="Edit task" className={iconBtn}>
                      <Pencil size={15} />
                    </button>
                    <button onClick={() => del(task.id)} title="Hapus task" aria-label="Hapus task" className={`${iconBtn} hover:border-red-900 hover:text-red-400`}>
                      <Trash2 size={15} />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </section>
        );
      })}
    </div>
  );
}

function TaskCalendar({
  tasks,
  month,
  setMonth,
  status,
  events = [],
}: {
  tasks: Task[];
  month: Date;
  setMonth: React.Dispatch<React.SetStateAction<Date>>;
  status: TaskActions["status"];
  events?: AgendaEvent[];
}) {
  useMinuteTick();
  const year = month.getFullYear();
  const monthIndex = month.getMonth();
  const daysInMonth = new Date(year, monthIndex + 1, 0).getDate();
  // JS: Minggu = 0. Kalender kita mulai Senin.
  const leading = (new Date(year, monthIndex, 1).getDay() + 6) % 7;
  const totalCells = Math.ceil((leading + daysInMonth) / 7) * 7;

  const cells = Array.from({ length: totalCells }, (_, i) => {
    const day = i - leading + 1;
    return day < 1 || day > daysInMonth ? null : new Date(year, monthIndex, day);
  });

  const monthTitle = new Intl.DateTimeFormat("id-ID", { month: "long", year: "numeric" }).format(month);
  const tasksOn = (key: string) => tasks.filter((t) => t.deadline === key).sort(taskSort);
  const monthPrefix = `${year}-${String(monthIndex + 1).padStart(2, "0")}`;
  const [picked, setPicked] = useState<string>(today());
  // Tanggal terpilih (HP) selalu di bulan yang sedang dilihat: hari ini kalau ada, kalau tidak tanggal 1.
  const selected = picked.startsWith(monthPrefix) ? picked : today().startsWith(monthPrefix) ? today() : `${monthPrefix}-01`;
  const cycle = (task: Task) => status(task.id, task.status === "TODO" ? "DOING" : task.status === "DOING" ? "DONE" : "TODO");
  const goToday = () => {
    const now = parseLocalDate(today()) || new Date();
    setMonth(new Date(now.getFullYear(), now.getMonth(), 1));
  };

  // Agenda yang sudah selesai ditaruh paling bawah dan diredupkan.
  const eventsOn = (key: string) =>
    events
      .filter((ev) => ev.date <= key && key <= (ev.endDate || ev.date))
      .sort((a, b) => Number(isEventDone(a)) - Number(isEventDone(b)) || String(a.start).localeCompare(String(b.start)));

  const dotClass = (task: Task) =>
    task.status === "DONE"
      ? "bg-emerald-400"
      : task.priority === "URGENT"
        ? "bg-red-400"
        : task.priority === "HIGH"
          ? "bg-orange-400"
          : task.priority === "MEDIUM"
            ? "bg-amber-400"
            : "bg-zinc-400";

  const selectedTasks = tasksOn(selected);
  const selectedEvents = eventsOn(selected);

  const calendarEvent = (ev: AgendaEvent) => {
    const done = isEventDone(ev);
    return (
      <div
        key={`${ev.id}-${ev.date}`}
        title={`${done ? "Selesai • " : ""}${ev.title} • ${eventTime(ev)}${ev.location ? " • " + ev.location : ""}`}
        className={`block w-full truncate rounded-md border px-2 py-1 text-left text-[11px] ${
          done
            ? "border-zinc-800 bg-zinc-900/40 text-zinc-500 line-through decoration-zinc-600"
            : "border-sky-900/60 bg-sky-950/40 text-sky-300"
        }`}
      >
        {done && <span className="mr-1 no-underline">✓</span>}
        {!ev.allDay && <span className="mr-1 tabular-nums opacity-70">{ev.start}</span>}
        {ev.title}
      </div>
    );
  };

  const calendarTask = (task: Task) => (
    <button
      key={task.id}
      type="button"
      title={`${task.title} • ${statusLabel(task.status)} (klik untuk ganti status)`}
      onClick={() => cycle(task)}
      className={`block w-full truncate rounded-md border px-2 py-1 text-left text-[11px] transition hover:brightness-125 ${
        task.status === "DONE" ? "border-emerald-900/60 bg-emerald-950/40 text-emerald-300 line-through" : priorityClass(task.priority)
      }`}
    >
      {task.status === "DONE" ? "✓ " : task.status === "DOING" ? "◐ " : ""}
      {task.deadlineTime && <span className="mr-1 tabular-nums opacity-70">{String(task.deadlineTime).slice(0, 5)}</span>}
      {task.title}
    </button>
  );

  return (
    <div className={card}>
      <div className="mb-5 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-lg font-semibold capitalize">{monthTitle}</h2>
          <p className="text-xs text-zinc-500">
            Deadline task + agenda Google Calendar (biru). <span className="lg:hidden">Ketuk tanggal untuk lihat isinya. </span>Klik task untuk ganti status.
          </p>
        </div>
        <div className="flex items-center gap-1.5">
          <button type="button" onClick={() => setMonth(new Date(year, monthIndex - 1, 1))} aria-label="Bulan sebelumnya" className={iconBtn}>
            <ChevronLeft size={16} />
          </button>
          <button type="button" onClick={goToday} className={btnGhost}>
            Hari ini
          </button>
          <button type="button" onClick={() => setMonth(new Date(year, monthIndex + 1, 1))} aria-label="Bulan berikutnya" className={iconBtn}>
            <ChevronRight size={16} />
          </button>
        </div>
      </div>

      {/* Layar lebar: grid bulanan */}
      <div className="hidden overflow-x-auto lg:block">
        <div className="min-w-[720px] overflow-hidden rounded-xl border border-zinc-800">
          <div className="grid grid-cols-7 bg-zinc-900/60">
            {["Sen", "Sel", "Rab", "Kam", "Jum", "Sab", "Min"].map((day) => (
              <div key={day} className="px-2 py-2 text-center text-xs font-semibold text-zinc-500">
                {day}
              </div>
            ))}
          </div>
          <div className="grid grid-cols-7">
            {cells.map((date, index) => {
              if (!date) return <div key={index} className="min-h-28 border-r border-t border-zinc-800/70 bg-zinc-950/40 [&:nth-child(7n)]:border-r-0" />;
              const key = dateKey(date);
              const dayTasks = tasksOn(key);
              const dayEvents = eventsOn(key);
              const hidden = Math.max(0, dayEvents.length + dayTasks.length - 3);
              const isToday = key === today();
              return (
                <div
                  key={key}
                  className={`min-h-28 border-r border-t border-zinc-800/70 p-1.5 [&:nth-child(7n)]:border-r-0 ${isToday ? "bg-zinc-800/40" : ""}`}
                >
                  <div
                    className={`mb-1.5 grid h-6 w-6 place-items-center rounded-md text-xs tabular-nums ${
                      isToday ? "bg-white font-bold text-black" : "text-zinc-500"
                    }`}
                  >
                    {date.getDate()}
                  </div>
                  <div className="space-y-1">
                    {dayEvents.slice(0, 3).map(calendarEvent)}
                    {dayTasks.slice(0, Math.max(0, 3 - dayEvents.length)).map(calendarTask)}
                    {hidden > 0 && <div className="px-1 text-[10px] text-zinc-500">+{hidden} lainnya</div>}
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {/* HP / tablet: kotak-kotak tanggal, ketuk tanggal untuk lihat isinya */}
      <div className="lg:hidden">
        <div className="grid grid-cols-7 gap-1">
          {["Sen", "Sel", "Rab", "Kam", "Jum", "Sab", "Min"].map((day) => (
            <div key={day} className="pb-1 text-center text-[11px] font-semibold text-zinc-500">
              {day}
            </div>
          ))}
          {cells.map((date, index) => {
            if (!date) return <div key={index} />;
            const key = dateKey(date);
            const dayTasks = tasksOn(key);
            const dayEvents = eventsOn(key);
            const dots = [
              ...dayEvents.map((ev) => ({ id: `e-${ev.id}`, cls: isEventDone(ev) ? "bg-emerald-400" : "bg-sky-400" })),
              ...dayTasks.map((t) => ({ id: `t-${t.id}`, cls: dotClass(t) })),
            ];
            const isToday = key === today();
            const isSelected = key === selected;
            return (
              <button
                key={key}
                type="button"
                onClick={() => setPicked(key)}
                aria-label={`${formatDateID(key)}: ${dayEvents.length} agenda, ${dayTasks.length} task`}
                aria-pressed={isSelected}
                className={`flex aspect-square min-w-0 flex-col items-center justify-start gap-1 rounded-xl border pt-1.5 transition ${
                  isSelected
                    ? "border-zinc-500 bg-zinc-800"
                    : dots.length > 0
                      ? "border-zinc-800 bg-zinc-900/60 hover:border-zinc-700"
                      : "border-transparent hover:bg-zinc-900/60"
                }`}
              >
                <span
                  className={`grid h-6 w-6 place-items-center rounded-full text-xs tabular-nums ${
                    isToday ? "bg-white font-bold text-black" : isSelected ? "font-semibold text-white" : "text-zinc-300"
                  }`}
                >
                  {date.getDate()}
                </span>
                {dots.length > 0 && (
                  <span className="flex items-center gap-0.5">
                    {dots.slice(0, 3).map((d) => (
                      <span key={d.id} className={`h-1.5 w-1.5 rounded-full ${d.cls}`} />
                    ))}
                    {dots.length > 3 && <span className="text-[9px] leading-none text-zinc-500">+{dots.length - 3}</span>}
                  </span>
                )}
              </button>
            );
          })}
        </div>

        <div className="mt-4 border-t border-zinc-800/70 pt-4">
          <div className="mb-2 flex items-baseline justify-between gap-2">
            <h3 className="text-sm font-semibold capitalize">
              {selected === today() ? "Hari ini" : new Intl.DateTimeFormat("id-ID", { weekday: "long" }).format(parseLocalDate(selected)!)}
              <span className="ml-2 text-xs font-normal text-zinc-500">{formatDateID(selected)}</span>
            </h3>
            <span className="text-[11px] text-zinc-500">
              {selectedEvents.length + selectedTasks.length} item
            </span>
          </div>
          {selectedEvents.length + selectedTasks.length === 0 ? (
            <p className="rounded-xl border border-dashed border-zinc-800 p-4 text-center text-xs text-zinc-500">Tidak ada deadline atau agenda.</p>
          ) : (
            <div className="space-y-1.5">
              {selectedEvents.filter((ev) => !isEventDone(ev)).map(calendarEvent)}
              {selectedTasks.map(calendarTask)}
              {selectedEvents.filter((ev) => isEventDone(ev)).map(calendarEvent)}
            </div>
          )}
          <div className="mt-3 flex flex-wrap gap-x-3 gap-y-1 text-[10px] text-zinc-500">
            <span className="inline-flex items-center gap-1"><span className="h-1.5 w-1.5 rounded-full bg-sky-400" />Agenda</span>
            <span className="inline-flex items-center gap-1"><span className="h-1.5 w-1.5 rounded-full bg-red-400" />Mendesak</span>
            <span className="inline-flex items-center gap-1"><span className="h-1.5 w-1.5 rounded-full bg-orange-400" />Tinggi</span>
            <span className="inline-flex items-center gap-1"><span className="h-1.5 w-1.5 rounded-full bg-amber-400" />Sedang</span>
            <span className="inline-flex items-center gap-1"><span className="h-1.5 w-1.5 rounded-full bg-zinc-400" />Rendah</span>
            <span className="inline-flex items-center gap-1"><span className="h-1.5 w-1.5 rounded-full bg-emerald-400" />Selesai</span>
          </div>
        </div>
      </div>
    </div>
  );
}

/* =========================================================
   AGENDA: GOOGLE CALENDAR + DEADLINE TASK DALAM SATU TIMELINE
========================================================= */

type TimelineItem = { kind: "event"; ev: AgendaEvent } | { kind: "task"; task: Task };

function CalendarSetup({ agenda, onRetry }: { agenda: AgendaState; onRetry: () => Promise<void> }) {
  const [checking, setChecking] = useState(false);
  const [calendarId, setCalendarId] = useState(agenda.calendarId || "");
  const reason = agenda.reason || "share";

  async function check() {
    setChecking(true);
    try {
      await onRetry();
    } finally {
      setChecking(false);
    }
  }

  async function saveCalendar(e: React.FormEvent) {
    e.preventDefault();
    setChecking(true);
    try {
      const res = await postApi("setCalendar", { calendarId: calendarId.trim() });
      notify(res?.connected ? "Google Calendar tersambung" : "Kalender disimpan");
      await onRetry();
    } catch (err: any) {
      notify(err?.message || "Gagal menyimpan kalender", "error");
    } finally {
      setChecking(false);
    }
  }

  const titles: Record<string, string> = {
    auth: "Izinkan akses Google Calendar (sekali saja)",
    pick: "Pilih kalender tujuan",
    share: "Satu langkah lagi ke Google Calendar",
    off: "Sinkron Google Calendar dimatikan",
  };

  const strong = (text: string) => <b className="text-zinc-200">{text}</b>;
  const checkButton = (
    <button type="button" onClick={check} disabled={checking} className={btn}>
      <RefreshCcw size={15} className={checking ? "animate-spin" : ""} /> {checking ? "Mengecek..." : "Cek koneksi"}
    </button>
  );

  return (
    <section className={`${card} mb-5`}>
      <div className="flex items-start gap-3">
        <span className={`hidden h-10 w-10 shrink-0 place-items-center rounded-xl sm:grid ${tones.sky}`}>
          <CalendarClock size={18} />
        </span>
        <div className="min-w-0 flex-1">
          <h2 className="flex items-center gap-2 font-semibold">
            <CalendarClock size={17} className="shrink-0 text-sky-400 sm:hidden" />
            {titles[reason] || titles.share}
          </h2>

          {reason === "auth" && (
            <>
              <p className="mt-1 text-sm text-zinc-400">
                Buka editor Apps Script{agenda.shareWith ? <> pakai akun {strong(agenda.shareWith)}</> : " pakai akun pemilik script"}, pilih fungsi{" "}
                {strong("connectCalendar")} → {strong("Run")} → {strong("Allow")}. Google hanya mengizinkan langkah ini lewat pop-up resminya.
              </p>
              <div className="mt-4 grid gap-2 sm:flex sm:flex-wrap">
                {agenda.editorUrl && (
                  <a href={agenda.editorUrl} target="_blank" rel="noreferrer" className={btnGhost}>
                    <CalendarClock size={15} /> Buka editor Apps Script
                  </a>
                )}
                {checkButton}
              </div>
            </>
          )}

          {reason === "pick" && (
            <form onSubmit={saveCalendar} className="mt-3 grid gap-2 sm:flex sm:flex-wrap">
              <input
                type="email"
                required
                value={calendarId}
                onChange={(e) => setCalendarId(e.target.value)}
                placeholder="email Google Calendar tujuan"
                className={`${input} min-w-0 flex-1 basis-60`}
              />
              <button type="submit" disabled={checking} className={btn}>
                {checking ? "Menyimpan..." : "Sambungkan"}
              </button>
            </form>
          )}

          {reason === "share" && (
            <>
              <p className="mt-1 text-sm text-zinc-400">
                Bagikan kalender{agenda.calendarId ? <> {strong(agenda.calendarId)}</> : ""} ke{" "}
                {agenda.shareWith ? strong(agenda.shareWith) : "akun Google pemilik Apps Script"} dengan izin{" "}
                {strong('"Make changes and see all event details"')}. Setelah itu semuanya tersambung otomatis: deadline task dan agenda masuk
                kalender dengan pengingat H-1.
              </p>
              <div className="mt-4 grid gap-2 sm:flex sm:flex-wrap">
                <a href="https://calendar.google.com/calendar/u/0/r/settings" target="_blank" rel="noreferrer" className={btnGhost}>
                  <CalendarClock size={15} /> Buka pengaturan Calendar
                </a>
                {checkButton}
              </div>
            </>
          )}

          {reason === "off" && (
            <>
              <p className="mt-1 text-sm text-zinc-400">
                Script Property <code className="rounded bg-zinc-800 px-1 text-xs">CALENDAR_SYNC</code> bernilai <b>false</b>. Hapus atau ubah jadi{" "}
                <b>true</b> untuk menyalakan lagi.
              </p>
              <div className="mt-4">{checkButton}</div>
            </>
          )}
        </div>
      </div>
    </section>
  );
}

function Agenda({ data, refresh, mutate, agenda, setEventDone }: PageProps & { goTo: (tab: TabKey) => void }) {
  const todayKey = today();
  const emptyForm = { title: "", date: todayKey, endDate: "", allDay: false, start: "09:00", end: "10:00", location: "", description: "" };

  const [range, setRange] = useState<"7" | "30" | "60">("30");
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState(emptyForm);
  const [editingEvent, setEditingEvent] = useState<AgendaEvent | null>(null);
  const [saving, setSaving] = useState(false);
  const [syncingCal, setSyncingCal] = useState(false);
  const [showDone, setShowDone] = useState(false);
  useMinuteTick();

  const connected = agenda.status === "connected";
  const endKey = addDays(todayKey, Number(range));

  const overdue = data.tasks.filter((t) => t.status !== "DONE" && t.deadline && t.deadline < todayKey).sort(taskSort);

  // Kelompokkan agenda + deadline task per tanggal. Agenda yang sedang berjalan (mulai sebelum hari ini) ditaruh di hari ini.
  const byDate = new Map<string, TimelineItem[]>();
  const push = (date: string, item: TimelineItem) => byDate.set(date, [...(byDate.get(date) || []), item]);

  // Agenda yang sudah selesai (lewat / ditandai) disembunyikan, kecuali diminta tampil.
  const rangeEvents = agenda.events.filter((ev) => (ev.endDate || ev.date) >= todayKey && ev.date <= endKey);
  const doneCount = rangeEvents.filter((ev) => isEventDone(ev)).length;

  rangeEvents
    .filter((ev) => showDone || !isEventDone(ev))
    .forEach((ev) => push(ev.date < todayKey ? todayKey : ev.date, { kind: "event", ev }));

  data.tasks
    .filter((t) => t.deadline && t.deadline >= todayKey && t.deadline <= endKey)
    .forEach((task) => push(String(task.deadline), { kind: "task", task }));

  const order = (item: TimelineItem) =>
    item.kind === "event"
      ? `${isEventDone(item.ev) ? "3" : item.ev.allDay ? "0" : "1"}${item.ev.start || ""}`
      : `2${item.task.status === "DONE" ? 1 : 0}`;

  const days = [...byDate.entries()]
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([date, items]) => ({ date, items: items.sort((a, b) => order(a).localeCompare(order(b))) }));

  const eventCount = days.reduce((n, d) => n + d.items.filter((i) => i.kind === "event").length, 0);
  const taskCount = days.reduce((n, d) => n + d.items.filter((i) => i.kind === "task").length, 0);

  function dayLabel(date: string) {
    if (date === todayKey) return "Hari ini";
    if (date === addDays(todayKey, 1)) return "Besok";
    return new Intl.DateTimeFormat("id-ID", { weekday: "long" }).format(parseLocalDate(date)!);
  }

  function closeForm() {
    setForm(emptyForm);
    setEditingEvent(null);
    setShowForm(false);
  }

  function startEditEvent(ev: AgendaEvent) {
    setEditingEvent(ev);
    setForm({
      title: ev.title,
      date: ev.date,
      endDate: ev.endDate || ev.date,
      allDay: ev.allDay,
      start: ev.start || "09:00",
      end: ev.end || "10:00",
      location: ev.location || "",
      description: ev.description || "",
    });
    setShowForm(true);
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  async function saveEvent(e: React.FormEvent) {
    e.preventDefault();
    if (!form.title.trim()) return;
    if (!form.allDay && form.end <= form.start) return notify("Jam selesai harus setelah jam mulai.", "error");

    // Agenda seharian yang lebih dari 1 hari: geser tanggal akhirnya sejauh tanggal mulai digeser.
    let endDate = form.date;
    if (editingEvent && form.allDay && editingEvent.allDay && form.endDate > editingEvent.date) {
      const span = Math.round((parseLocalDate(form.endDate)!.getTime() - parseLocalDate(editingEvent.date)!.getTime()) / 86400000);
      endDate = addDays(form.date, span);
    }

    const event = {
      title: form.title.trim(),
      date: form.date,
      endDate,
      start: form.allDay ? "" : form.start,
      end: form.allDay ? "" : form.end,
      location: form.location.trim(),
      description: form.description.trim(),
    };

    setSaving(true);
    try {
      if (editingEvent) {
        await postApi("updateAgenda", { id: editingEvent.id, event });
        notify("Agenda diperbarui di Google Calendar");
      } else {
        await postApi("createAgenda", { event });
        notify("Agenda ditambahkan ke Google Calendar");
      }
      closeForm();
      await refresh();
    } catch (err: any) {
      notify(err?.message || (editingEvent ? "Gagal mengubah agenda." : "Gagal menambah agenda."), "error");
    } finally {
      setSaving(false);
    }
  }

  async function removeEvent(ev: AgendaEvent) {
    if (!confirm(`Hapus agenda "${ev.title}" dari Google Calendar?`)) return;
    try {
      await postApi("deleteAgenda", { id: ev.id });
      notify("Agenda dihapus");
      await refresh();
    } catch (err: any) {
      notify(err?.message || "Gagal menghapus agenda.", "error");
    }
  }

  async function toggleTask(task: Task) {
    const next = task.status === "DONE" ? "TODO" : "DONE";
    mutate((d) => ({ ...d, tasks: d.tasks.map((t) => (t.id === task.id ? { ...t, status: next } : t)) }));
    try {
      await postApi("updateTask", { id: task.id, patch: { status: next } });
      if (next === "DONE") notify("Mantap, task selesai!");
    } catch (err: any) {
      notify(err?.message || "Gagal mengubah status.", "error");
    }
    await refresh();
  }

  async function syncCalendar() {
    setSyncingCal(true);
    try {
      const res = await postApi("syncCalendar");
      notify(`${res?.synced ?? 0} deadline task disinkronkan ke Google Calendar`);
    } catch (err: any) {
      notify(err?.message || "Gagal sinkron kalender.", "error");
    } finally {
      setSyncingCal(false);
    }
  }

  const taskRow = (task: Task) => {
    const done = task.status === "DONE";
    return (
      <div key={task.id} className="flex items-center gap-3 py-3">
        <button
          type="button"
          onClick={() => toggleTask(task)}
          title={done ? "Tandai belum selesai" : "Tandai selesai"}
          aria-label={done ? "Tandai belum selesai" : "Tandai selesai"}
          className={`grid h-9 w-9 shrink-0 place-items-center rounded-xl border transition ${
            done ? "border-emerald-700 bg-emerald-500/15 text-emerald-400" : "border-zinc-700 text-zinc-600 hover:border-zinc-400 hover:text-zinc-300"
          }`}
        >
          <CircleCheck size={16} />
        </button>
        <div className="min-w-0 flex-1">
          <div className={`truncate text-sm font-medium ${done ? "text-zinc-500 line-through" : ""}`}>{task.title}</div>
          <div className="mt-0.5 flex flex-wrap items-center gap-1.5 text-xs text-zinc-500">
            <span>Deadline task</span>
            <span className={`${chip} ${priorityClass(task.priority)}`}>{priorityLabel(task.priority)}</span>
            {task.deadline && task.deadline < todayKey && <span className={`${chip} ${deadlineInfo(task).className}`}>{deadlineInfo(task).text}</span>}
          </div>
        </div>
      </div>
    );
  };

  return (
    <>
      <PageHeader
        title="Agenda"
        subtitle={
          connected ? (
            <span className="inline-flex flex-wrap items-center gap-2">
              <span className="inline-flex items-center gap-1.5 text-emerald-400">
                <span className="h-2 w-2 rounded-full bg-emerald-400" /> Tersambung
              </span>
              Google Calendar · {agenda.calendarName}
            </span>
          ) : (
            "Jadwal dari Google Calendar dan deadline task dalam satu timeline."
          )
        }
      >
        {connected && (
          <>
            <button
              onClick={syncCalendar}
              disabled={syncingCal}
              className={btnGhost}
              title="Kirim ulang semua deadline task ke Google Calendar"
              aria-label="Sinkron task ke Google Calendar"
            >
              <RefreshCcw size={15} className={syncingCal ? "animate-spin" : ""} />
              <span className="hidden sm:inline">Sinkron task</span>
            </button>
            <button onClick={() => (showForm ? closeForm() : setShowForm(true))} className={`${showForm ? btnGhost : btn} flex-1 sm:flex-none`}>
              {showForm ? <X size={16} /> : <Plus size={16} />}
              {showForm ? "Tutup" : "Tambah agenda"}
            </button>
          </>
        )}
      </PageHeader>

      {agenda.status === "disconnected" && <CalendarSetup agenda={agenda} onRetry={refresh} />}

      {agenda.status === "error" && (
        <div className="mb-5 flex items-center justify-between gap-3 rounded-xl border border-red-900/70 bg-red-950/40 p-3 text-sm text-red-200">
          <span className="flex min-w-0 items-center gap-2 break-words">
            <TriangleAlert size={16} className="shrink-0" />
            Agenda gagal dimuat: {agenda.error}
          </span>
          <button onClick={refresh} className="shrink-0 rounded-lg border border-red-900 px-3 py-1 text-xs hover:bg-red-950">
            Coba lagi
          </button>
        </div>
      )}

      {showForm && connected && (
        <form
          onSubmit={saveEvent}
          className={`${card} fade-in mb-5 grid grid-cols-1 gap-4 md:grid-cols-2 ${editingEvent ? "ring-2 ring-amber-500/40" : ""}`}
        >
          {editingEvent && (
            <div className="flex items-center gap-2 text-sm font-semibold text-amber-300 md:col-span-2">
              <Pencil size={15} /> Edit agenda
            </div>
          )}
          <Field label="Nama agenda" className="md:col-span-2">
            <input
              className={input}
              autoFocus
              required
              placeholder="Contoh: Bimbingan skripsi, rapat SPBE, nonton bareng..."
              value={form.title}
              onChange={(e) => setForm({ ...form, title: e.target.value })}
            />
          </Field>
          <Field label="Tanggal">
            <input className={input} type="date" required value={form.date} onChange={(e) => e.target.value && setForm({ ...form, date: e.target.value })} />
            <div className="mt-2">
              <QuickChips
                active={form.date}
                onPick={(v) => setForm({ ...form, date: v })}
                items={[
                  { label: "Hari ini", value: todayKey },
                  { label: "Besok", value: addDays(todayKey, 1) },
                  { label: "Lusa", value: addDays(todayKey, 2) },
                ]}
              />
            </div>
          </Field>
          <Field label="Waktu">
            <Segmented
              value={form.allDay ? "allday" : "time"}
              onChange={(v) => setForm({ ...form, allDay: v === "allday" })}
              options={[
                { value: "time", label: "Pakai jam" },
                { value: "allday", label: "Seharian" },
              ]}
            />
            {!form.allDay && (
              <div className="mt-2 grid grid-cols-2 gap-2">
                <input className={input} type="time" aria-label="Jam mulai" value={form.start} onChange={(e) => setForm({ ...form, start: e.target.value })} />
                <input className={input} type="time" aria-label="Jam selesai" value={form.end} onChange={(e) => setForm({ ...form, end: e.target.value })} />
              </div>
            )}
          </Field>
          <Field label="Lokasi (opsional)">
            <input className={input} placeholder="Contoh: Kampus UISI, Zoom" value={form.location} onChange={(e) => setForm({ ...form, location: e.target.value })} />
          </Field>
          <Field label="Catatan (opsional)">
            <input className={input} placeholder="Contoh: bawa laptop, link meeting" value={form.description} onChange={(e) => setForm({ ...form, description: e.target.value })} />
          </Field>
          <div className="grid grid-cols-[auto_1fr] gap-2 sm:flex sm:justify-end md:col-span-2">
            <button type="button" onClick={closeForm} className={btnGhost}>
              Batal
            </button>
            <button disabled={saving} className={btn}>
              {editingEvent ? <Pencil size={16} /> : <Plus size={16} />}
              {saving ? "Menyimpan..." : editingEvent ? "Simpan perubahan" : (
                <>
                  Simpan<span className="hidden sm:inline"> ke Google Calendar</span>
                </>
              )}
            </button>
          </div>
        </form>
      )}

      <div className="mb-4 flex flex-col-reverse gap-2 sm:flex-row sm:items-center sm:justify-between sm:gap-3">
        <p className="text-xs text-zinc-500">
          {connected ? `${eventCount} agenda · ` : ""}
          {taskCount} deadline task dalam {range} hari ke depan
        </p>
        <div className="w-full sm:w-56">
          <Segmented
            value={range}
            onChange={setRange}
            options={[
              { value: "7", label: "7 hari" },
              { value: "30", label: "30 hari" },
              { value: "60", label: "60 hari" },
            ]}
          />
        </div>
      </div>

      {overdue.length > 0 && (
        <section className="mb-5 rounded-2xl border border-red-900/50 bg-red-950/10 px-4 pt-3">
          <h2 className="flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-red-300">
            <TriangleAlert size={13} /> Terlambat
            <span className="rounded-md bg-red-950 px-1.5 py-0.5 text-[10px]">{overdue.length}</span>
          </h2>
          <div className="divide-y divide-red-950/60">{overdue.map(taskRow)}</div>
        </section>
      )}

      {doneCount > 0 && (
        <button
          type="button"
          onClick={() => setShowDone((v) => !v)}
          aria-pressed={showDone}
          className="mb-4 inline-flex items-center gap-2 rounded-xl border border-zinc-800 bg-zinc-900/60 px-3 py-2 text-xs text-zinc-400 transition hover:border-zinc-700 hover:text-zinc-200"
        >
          <CircleCheck size={14} className="text-emerald-400" />
          {showDone ? `Sembunyikan ${doneCount} agenda selesai` : `${doneCount} agenda selesai disembunyikan · Tampilkan`}
        </button>
      )}

      {agenda.status === "loading" && days.length === 0 ? (
        <div className="h-40 animate-pulse rounded-2xl bg-zinc-900/70" />
      ) : days.length === 0 ? (
        <div className={card}>
          <EmptyState icon={<CalendarClock />} title={`Kosong ${range} hari ke depan`} text="Waktu yang pas buat ngerjain hal penting." />
        </div>
      ) : (
        <div className="space-y-5">
          {days.map(({ date, items }) => (
            <section key={date} className="grid grid-cols-1 gap-2 sm:grid-cols-[120px_minmax(0,1fr)] sm:gap-4">
              <div className="flex items-baseline gap-2 px-1 sm:block sm:px-0 sm:pt-3">
                <div className={`text-sm font-semibold capitalize ${date === todayKey ? "text-white" : "text-zinc-300"}`}>{dayLabel(date)}</div>
                <div className="text-xs text-zinc-500">{formatDateID(date)}</div>
              </div>
              <div className={`${card} divide-y divide-zinc-800/70 py-0 sm:py-0 ${date === todayKey ? "border-zinc-700" : ""}`}>
                {items.map((item) =>
                  item.kind === "event" ? (
                    <AgendaRow
                      key={`${item.ev.id}-${item.ev.date}`}
                      ev={item.ev}
                      right={
                        <div className="flex shrink-0 items-center">
                          {!isEventDone(item.ev) ? (
                            <button
                              type="button"
                              onClick={() => setEventDone(item.ev, true)}
                              title="Tandai selesai"
                              aria-label="Tandai selesai"
                              className="rounded-lg p-2 text-zinc-500 transition hover:bg-emerald-950/60 hover:text-emerald-400"
                            >
                              <CircleCheck size={15} />
                            </button>
                          ) : (
                            item.ev.done &&
                            !isEventDone({ ...item.ev, done: false }) && (
                              <button
                                type="button"
                                onClick={() => setEventDone(item.ev, false)}
                                title="Batal selesai"
                                aria-label="Batal selesai"
                                className="rounded-lg p-2 text-zinc-500 transition hover:bg-zinc-800 hover:text-zinc-200"
                              >
                                <RotateCcw size={14} />
                              </button>
                            )
                          )}
                          {!item.ev.recurring && (
                            <>
                              <button
                                type="button"
                                onClick={() => startEditEvent(item.ev)}
                                title="Edit agenda"
                                aria-label="Edit agenda"
                                className="rounded-lg p-2 text-zinc-500 transition hover:bg-zinc-800 hover:text-zinc-200"
                              >
                                <Pencil size={14} />
                              </button>
                              <button
                                type="button"
                                onClick={() => removeEvent(item.ev)}
                                title="Hapus agenda"
                                aria-label="Hapus agenda"
                                className="rounded-lg p-2 text-zinc-600 transition hover:bg-red-950/60 hover:text-red-400"
                              >
                                <Trash2 size={14} />
                              </button>
                            </>
                          )}
                        </div>
                      }
                    />
                  ) : (
                    taskRow(item.task)
                  )
                )}
              </div>
            </section>
          ))}
        </div>
      )}
    </>
  );
}

/* =========================================================
   FINANCE
   - DEBET (pemasukan) / KREDIT (pengeluaran)
   - RUNNING BALANCE, FILTER BULAN, CARI
   - EDIT / DELETE, EXPORT EXCEL
========================================================= */

function Finance({ data, refresh, mutate, balance }: PageProps & { balance: number }) {
  const emptyForm = { date: today(), type: "EXPENSE" as Transaction["type"], description: "", amount: "" };

  const [form, setForm] = useState(emptyForm);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [saving, setSaving] = useState(false);
  const [query, setQuery] = useState("");
  const thisMonth = today().slice(0, 7);
  const [period, setPeriod] = useState(() =>
    data.transactions.some((t) => String(t.date).slice(0, 7) === thisMonth) ? thisMonth : "ALL"
  );
  const formRef = useRef<HTMLElement>(null);

  // Urut kronologis + saldo berjalan (dihitung dari SEMUA transaksi).
  const chronological = useMemo(
    () =>
      [...data.transactions].sort(
        (a, b) => String(a.date).localeCompare(String(b.date)) || String(a.createdAt || "").localeCompare(String(b.createdAt || ""))
      ),
    [data.transactions]
  );

  const withBalance = useMemo(() => {
    let running = 0;
    return chronological.map((t) => {
      running += t.type === "INCOME" ? Number(t.amount || 0) : -Number(t.amount || 0);
      return { ...t, runningBalance: running };
    });
  }, [chronological]);

  const months = useMemo(
    () => Array.from(new Set([thisMonth, ...data.transactions.map((t) => String(t.date).slice(0, 7))])).filter(Boolean).sort().reverse(),
    [data.transactions, thisMonth]
  );

  const inPeriod = (t: Transaction) => period === "ALL" || String(t.date).slice(0, 7) === period;
  const periodTx = data.transactions.filter(inPeriod);
  const income = periodTx.filter((x) => x.type === "INCOME").reduce((a, x) => a + Number(x.amount), 0);
  const expense = periodTx.filter((x) => x.type === "EXPENSE").reduce((a, x) => a + Number(x.amount), 0);

  const q = query.trim().toLowerCase();
  const rows = withBalance
    .filter((t) => inPeriod(t) && (!q || `${t.category} ${t.note || ""}`.toLowerCase().includes(q)))
    .reverse();

  const amountNumber = Number(form.amount);

  async function submit(e: React.FormEvent) {
    e.preventDefault();
    if (!form.description.trim()) return notify("Keterangan transaksi wajib diisi.", "error");
    if (!Number.isFinite(amountNumber) || amountNumber <= 0) return notify("Jumlah transaksi harus lebih dari 0.", "error");

    setSaving(true);
    try {
      // Schema lama tetap dipakai: category = keterangan, note dikosongkan.
      const payload = { date: form.date, type: form.type, category: form.description.trim(), amount: amountNumber, note: "" };
      if (editingId) {
        await postApi("updateTransaction", { id: editingId, patch: payload });
        notify("Transaksi diperbarui");
      } else {
        await postApi("createTransaction", { transaction: payload });
        notify(form.type === "INCOME" ? "Pemasukan dicatat" : "Pengeluaran dicatat");
      }
      setEditingId(null);
      setForm({ ...emptyForm, type: form.type, date: form.date });
      await refresh();
    } catch (error: any) {
      notify(error?.message || "Gagal menyimpan transaksi.", "error");
    } finally {
      setSaving(false);
    }
  }

  function editTransaction(t: Transaction) {
    setEditingId(t.id);
    setForm({ date: t.date || today(), type: t.type, description: t.category || t.note || "", amount: String(t.amount || "") });
    formRef.current?.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  function cancelEdit() {
    setEditingId(null);
    setForm(emptyForm);
  }

  async function del(id: string) {
    if (!confirm("Yakin ingin menghapus transaksi ini?")) return;
    if (editingId === id) cancelEdit();
    mutate((d) => ({ ...d, transactions: d.transactions.filter((t) => t.id !== id) }));
    try {
      await postApi("deleteTransaction", { id });
      notify("Transaksi dihapus");
    } catch (error: any) {
      notify(error?.message || "Gagal menghapus transaksi.", "error");
    }
    await refresh();
  }

  function exportExcel() {
    const sheetRows = withBalance.map((t) => ({
      Tanggal: t.date,
      Keterangan: t.category || t.note || "",
      Debet: t.type === "INCOME" ? Number(t.amount) : "",
      Kredit: t.type === "EXPENSE" ? Number(t.amount) : "",
      Saldo: t.runningBalance,
    }));
    const worksheet = XLSX.utils.json_to_sheet(sheetRows);
    worksheet["!cols"] = [{ wch: 14 }, { wch: 46 }, { wch: 18 }, { wch: 18 }, { wch: 18 }];
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Keuangan");
    XLSX.writeFile(workbook, `Dinar-Keuangan-${today()}.xlsx`);
  }

  const rowActions = (t: Transaction) => (
    <div className="flex shrink-0 gap-1">
      <button type="button" onClick={() => editTransaction(t)} title="Edit" aria-label="Edit transaksi" className="rounded-lg p-2 text-zinc-500 transition hover:bg-zinc-800 hover:text-white">
        <Pencil size={14} />
      </button>
      <button type="button" onClick={() => del(t.id)} title="Hapus" aria-label="Hapus transaksi" className="rounded-lg p-2 text-zinc-500 transition hover:bg-red-950/60 hover:text-red-400">
        <Trash2 size={14} />
      </button>
    </div>
  );

  const periodName = period === "ALL" ? "semua periode" : monthLabel(period);

  return (
    <>
      <PageHeader title="Keuangan" subtitle="Catat pemasukan (Debet) dan pengeluaran (Kredit) pribadimu.">
        <select className={`${input} w-auto`} value={period} onChange={(e) => setPeriod(e.target.value)} aria-label="Pilih periode">
          <option value="ALL">Semua periode</option>
          {months.map((m) => (
            <option key={m} value={m}>
              {monthLabel(m)}
            </option>
          ))}
        </select>
      </PageHeader>

      <div className="mb-5 grid grid-cols-1 gap-3 sm:grid-cols-2 xl:grid-cols-4">
        <Metric icon={<Wallet />} tone="sky" label="Saldo saat ini" value={money(balance)} hint="Dari seluruh transaksi" />
        <Metric icon={<TrendingUp />} tone="emerald" label="Pemasukan (Debet)" value={money(income)} hint={periodName} />
        <Metric icon={<TrendingDown />} tone="rose" label="Pengeluaran (Kredit)" value={money(expense)} hint={periodName} />
        <Metric
          icon={<CircleCheck />}
          tone={income - expense >= 0 ? "emerald" : "rose"}
          label="Selisih"
          value={signedMoney(income - expense)}
          hint={income > 0 ? `${Math.round((expense / income) * 100)}% pemasukan terpakai` : periodName}
        />
      </div>

      <div className="grid grid-cols-1 gap-5 xl:grid-cols-[340px_minmax(0,1fr)] xl:items-start">
        <section ref={formRef} className={`${card} scroll-mt-24 xl:sticky xl:top-24 ${editingId ? "ring-2 ring-amber-500/40" : ""}`}>
          <SectionTitle
            title={editingId ? "Edit transaksi" : "Tambah transaksi"}
            subtitle={editingId ? "Ubah data lalu simpan." : "Catat setiap uang masuk atau keluar."}
          />

          <form onSubmit={submit} className="space-y-4">
            <Segmented
              value={form.type}
              onChange={(v) => setForm({ ...form, type: v })}
              options={[
                { value: "EXPENSE", label: <><ArrowUpRight size={14} /> Pengeluaran</>, activeClass: "bg-rose-500 text-white" },
                { value: "INCOME", label: <><ArrowDownRight size={14} /> Pemasukan</>, activeClass: "bg-emerald-500 text-black" },
              ]}
            />

            <Field label="Jumlah" hint={amountNumber > 0 ? money(amountNumber) : undefined}>
              <div className="relative">
                <span className="pointer-events-none absolute left-3 top-1/2 -translate-y-1/2 text-sm text-zinc-500">Rp</span>
                <input
                  className={`${input} pl-10 text-base font-semibold tabular-nums`}
                  type="number"
                  inputMode="numeric"
                  min="1"
                  step="1"
                  required
                  placeholder="0"
                  value={form.amount}
                  onChange={(e) => setForm({ ...form, amount: e.target.value })}
                />
              </div>
            </Field>

            <Field label="Keterangan">
              <input
                className={input}
                required
                placeholder="Contoh: Gaji freelance, makan siang, bensin..."
                value={form.description}
                onChange={(e) => setForm({ ...form, description: e.target.value })}
              />
            </Field>

            <Field label="Tanggal">
              <input className={input} type="date" required value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
            </Field>

            <div className="flex gap-2 pt-1">
              <button disabled={saving} className={`${btn} flex-1`}>
                {saving ? "Menyimpan..." : editingId ? "Simpan perubahan" : "Simpan transaksi"}
              </button>
              {editingId && (
                <button type="button" onClick={cancelEdit} className={btnGhost}>
                  Batal
                </button>
              )}
            </div>
          </form>
        </section>

        <section className="min-w-0 overflow-hidden rounded-2xl border border-zinc-800/80 bg-zinc-900/40">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-zinc-800/80 p-4 sm:p-5">
            <div>
              <h2 className="font-semibold">Riwayat transaksi</h2>
              <p className="mt-0.5 text-xs text-zinc-500">
                {rows.length} transaksi · {periodName}
              </p>
            </div>
            <div className="flex w-full gap-2 sm:w-auto">
              <div className="relative min-w-0 flex-1 sm:w-48 sm:flex-none">
                <Search size={14} className="pointer-events-none absolute left-3 top-1/2 -translate-y-1/2 text-zinc-500" />
                <input className={`${input} py-2 pl-8`} placeholder="Cari..." value={query} onChange={(e) => setQuery(e.target.value)} />
              </div>
              <button type="button" onClick={exportExcel} disabled={data.transactions.length === 0} className={btnGhost} title="Export semua transaksi ke Excel">
                <Download size={15} />
                <span className="hidden sm:inline">Excel</span>
              </button>
            </div>
          </div>

          {rows.length === 0 ? (
            <div className="p-5">
              <EmptyState icon={<WalletCards />} title={data.transactions.length === 0 ? "Belum ada transaksi" : "Tidak ada transaksi di periode ini"} />
            </div>
          ) : (
            <>
              {/* Desktop table */}
              <div className="hidden overflow-x-auto md:block">
                <table className="w-full min-w-[600px] border-collapse text-sm">
                  <thead>
                    <tr className="text-left text-[11px] uppercase tracking-wider text-zinc-500">
                      <th className="px-5 py-3 font-medium">Tanggal</th>
                      <th className="px-3 py-3 font-medium">Keterangan</th>
                      <th className="px-3 py-3 text-right font-medium">Debet</th>
                      <th className="px-3 py-3 text-right font-medium">Kredit</th>
                      <th className="px-3 py-3 text-right font-medium">Saldo</th>
                      <th className="px-5 py-3" />
                    </tr>
                  </thead>
                  <tbody>
                    {rows.map((t) => (
                      <tr key={t.id} className={`border-t border-zinc-800/70 transition hover:bg-zinc-900/60 ${editingId === t.id ? "bg-amber-950/20" : ""}`}>
                        <td className="whitespace-nowrap px-5 py-3 text-zinc-400">{formatDateID(t.date)}</td>
                        <td className="px-3 py-3 font-medium">{t.category || t.note || "-"}</td>
                        <td className="whitespace-nowrap px-3 py-3 text-right font-semibold tabular-nums text-emerald-400">
                          {t.type === "INCOME" ? money(Number(t.amount)) : <span className="text-zinc-700">-</span>}
                        </td>
                        <td className="whitespace-nowrap px-3 py-3 text-right font-semibold tabular-nums text-rose-400">
                          {t.type === "EXPENSE" ? money(Number(t.amount)) : <span className="text-zinc-700">-</span>}
                        </td>
                        <td className={`whitespace-nowrap px-3 py-3 text-right font-bold tabular-nums ${t.runningBalance < 0 ? "text-rose-300" : "text-zinc-100"}`}>
                          {money(t.runningBalance)}
                        </td>
                        <td className="px-5 py-2">{rowActions(t)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {/* Mobile / tablet list */}
              <div className="divide-y divide-zinc-800/70 px-4 md:hidden">
                {rows.map((t) => (
                  <div key={t.id} className={editingId === t.id ? "-mx-4 bg-amber-950/20 px-4" : ""}>
                    <TxRow t={t} />
                    <div className="-mt-2 flex items-center justify-between pb-2 pl-12">
                      <span className="text-[11px] tabular-nums text-zinc-600">Saldo {money(t.runningBalance)}</span>
                      {rowActions(t)}
                    </div>
                  </div>
                ))}
              </div>
            </>
          )}
        </section>
      </div>
    </>
  );
}

/* =========================================================
   DAILY TARGET
========================================================= */

const activitySuggestions = ["Ngaji", "Belajar Hal Baru", "Nugas", "Bisnis", "Kerja", "Olahraga", "Baca Buku", "Istirahat"];

function Daily({ data, refresh, mutate }: PageProps) {
  const [selectedDate, setSelectedDate] = useState(today());
  const emptyTarget = { id: "", activity: "Ngaji", targetMinutes: "30" };
  const [targetForm, setTargetForm] = useState(emptyTarget);
  const [resultForm, setResultForm] = useState({ activity: "Ngaji", durationMinutes: "30", note: "" });
  const [editingLogId, setEditingLogId] = useState<string | null>(null);
  const [savingTarget, setSavingTarget] = useState(false);
  const [savingResult, setSavingResult] = useState(false);
  const targetRef = useRef<HTMLFormElement>(null);
  const resultRef = useRef<HTMLFormElement>(null);

  const isToday = selectedDate === today();
  const dayTargets = data.targets.filter((x) => x.date === selectedDate);
  const dayLogs = data.timeLogs.filter((x) => x.date === selectedDate);

  const progressItems = dayTargets.map((target) => {
    const actual = dayLogs
      .filter((log) => sameActivity(log.activity, target.activity))
      .reduce((sum, log) => sum + Number(log.durationMinutes || 0), 0);
    const targetMinutes = Number(target.targetMinutes || 0);
    const pct = targetMinutes > 0 ? Math.min(100, Math.round((actual / targetMinutes) * 100)) : 0;
    return { ...target, actual, pct, remaining: Math.max(0, targetMinutes - actual) };
  });

  const totalTargetMinutes = progressItems.reduce((sum, x) => sum + Number(x.targetMinutes || 0), 0);
  const totalActualMinutes = dayLogs.reduce((sum, x) => sum + Number(x.durationMinutes || 0), 0);
  const dailyProductivity =
    progressItems.length > 0 ? Math.round(progressItems.reduce((sum, x) => sum + x.pct, 0) / progressItems.length) : 0;
  const completedCount = progressItems.filter((x) => x.pct >= 100).length;

  const resultChoices = Array.from(new Set([...dayTargets.map((x) => x.activity), ...activitySuggestions]));

  async function saveTarget(e: React.FormEvent) {
    e.preventDefault();
    const activity = targetForm.activity.trim();
    const minutes = Number(targetForm.targetMinutes);
    if (!activity) return notify("Nama aktivitas wajib diisi.", "error");
    if (!Number.isFinite(minutes) || minutes <= 0) return notify("Target durasi harus lebih dari 0 menit.", "error");

    setSavingTarget(true);
    try {
      if (targetForm.id) {
        // Butuh action updateDailyTarget di Apps Script (lihat apps-script/Code.gs).
        await postApi("updateDailyTarget", {
          id: targetForm.id,
          patch: { date: selectedDate, activity, targetMinutes: minutes },
        });
        notify("Target diperbarui");
      } else {
        await postApi("upsertDailyTarget", { target: { date: selectedDate, activity, targetMinutes: minutes } });
        notify(`Target "${activity}" disimpan`);
      }
      setTargetForm(emptyTarget);
      await refresh();
    } catch (error: any) {
      notify(error?.message || "Gagal menyimpan target.", "error");
    } finally {
      setSavingTarget(false);
    }
  }

  function editTarget(target: DailyTarget) {
    setTargetForm({ id: target.id, activity: target.activity, targetMinutes: String(target.targetMinutes) });
    targetRef.current?.scrollIntoView({ behavior: "smooth", block: "center" });
  }

  function logFor(activity: string) {
    setResultForm((current) => ({ ...current, activity }));
    resultRef.current?.scrollIntoView({ behavior: "smooth", block: "center" });
  }

  async function deleteTarget(id: string) {
    if (!confirm("Hapus target harian ini?")) return;
    if (targetForm.id === id) setTargetForm(emptyTarget);
    mutate((d) => ({ ...d, targets: d.targets.filter((t) => t.id !== id) }));
    try {
      await postApi("deleteDailyTarget", { id });
      notify("Target dihapus");
    } catch (error: any) {
      notify(error?.message || "Gagal menghapus target. Pastikan Apps Script sudah mendukung deleteDailyTarget.", "error");
    }
    await refresh();
  }

  async function saveResult(e: React.FormEvent) {
    e.preventDefault();
    const activity = resultForm.activity.trim();
    const minutes = Number(resultForm.durationMinutes);
    if (!activity) return notify("Aktivitas wajib diisi.", "error");
    if (!Number.isFinite(minutes) || minutes <= 0) return notify("Durasi aktual harus lebih dari 0 menit.", "error");

    setSavingResult(true);
    try {
      const log = { date: selectedDate, activity, durationMinutes: minutes, note: resultForm.note.trim() };
      if (editingLogId) {
        const id = editingLogId;
        mutate((d) => ({ ...d, timeLogs: d.timeLogs.map((t) => (t.id === id ? { ...t, ...log } : t)) }));
        await postApi("updateTimeLog", { id, patch: log });
        setEditingLogId(null);
        notify("Catatan diperbarui");
      } else {
        await postApi("addTimeLog", { log });
        notify(`${formatMinutes(minutes)} ${activity} dicatat`);
      }
      setResultForm({ activity, durationMinutes: "30", note: "" });
      await refresh();
    } catch (error: any) {
      notify(error?.message || (editingLogId ? "Gagal mengubah catatan." : "Gagal mencatat hasil aktivitas."), "error");
    } finally {
      setSavingResult(false);
    }
  }

  function editLog(log: TimeLog) {
    setEditingLogId(log.id);
    setResultForm({ activity: log.activity, durationMinutes: String(log.durationMinutes || ""), note: log.note || "" });
    resultRef.current?.scrollIntoView({ behavior: "smooth", block: "center" });
  }

  function cancelEditLog() {
    setEditingLogId(null);
    setResultForm({ activity: "Ngaji", durationMinutes: "30", note: "" });
  }

  async function deleteLog(id: string) {
    if (!confirm("Hapus catatan aktivitas ini?")) return;
    if (editingLogId === id) cancelEditLog();
    mutate((d) => ({ ...d, timeLogs: d.timeLogs.filter((t) => t.id !== id) }));
    try {
      await postApi("deleteTimeLog", { id });
      notify("Catatan dihapus");
    } catch (error: any) {
      notify(error?.message || "Gagal menghapus catatan.", "error");
    }
    await refresh();
  }

  function changeDate(next: string) {
    setSelectedDate(next);
    setTargetForm(emptyTarget);
    if (editingLogId) cancelEditLog();
  }

  return (
    <>
      <PageHeader title="Target & Produktivitas" subtitle="Tentukan apa yang ingin kamu capai, lalu catat hasil aktual sepanjang hari.">
        <div className="flex items-center gap-1.5">
          <button onClick={() => changeDate(addDays(selectedDate, -1))} aria-label="Hari sebelumnya" className={iconBtn}>
            <ChevronLeft size={16} />
          </button>
          <input className={`${input} w-40`} type="date" value={selectedDate} onChange={(e) => e.target.value && changeDate(e.target.value)} aria-label="Tanggal" />
          <button onClick={() => changeDate(addDays(selectedDate, 1))} aria-label="Hari berikutnya" className={iconBtn}>
            <ChevronRight size={16} />
          </button>
          {!isToday && (
            <button onClick={() => changeDate(today())} className={btnGhost}>
              Hari ini
            </button>
          )}
        </div>
      </PageHeader>

      <section className={`${card} mb-4`}>
        <div className="flex flex-col gap-5 sm:flex-row sm:items-center">
          <div className="flex-1">
            <div className="mb-1 text-xs text-zinc-500">{isToday ? "Hari ini" : longDate(selectedDate)}</div>
            <div className="mb-3 flex items-baseline gap-2">
              <span className="text-4xl font-black tabular-nums">{dailyProductivity}%</span>
              <span className="text-sm text-zinc-400">rata-rata capaian target</span>
            </div>
            <ProgressBar pct={dailyProductivity} className="h-3" />
          </div>
          <div className="grid grid-cols-3 gap-2 sm:w-96">
            {[
              { label: "Tercapai", value: `${completedCount}/${progressItems.length}` },
              { label: "Target", value: formatMinutes(totalTargetMinutes) },
              { label: "Aktual", value: formatMinutes(totalActualMinutes) },
            ].map((s) => (
              <div key={s.label} className="rounded-xl bg-zinc-950/60 p-3 text-center">
                <div className="text-sm font-bold tabular-nums">{s.value}</div>
                <div className="mt-0.5 text-[11px] text-zinc-500">{s.label}</div>
              </div>
            ))}
          </div>
        </div>
      </section>

      <section className="mb-4">
        <SectionTitle title="Perkembangan target" subtitle="Progress dihitung otomatis dari hasil yang kamu input." />
        {progressItems.length === 0 ? (
          <div className={card}>
            <EmptyState icon={<Target />} title="Belum ada target untuk tanggal ini" text="Buat target pertama lewat form di bawah." />
          </div>
        ) : (
          <div className="grid grid-cols-1 gap-3 md:grid-cols-2 xl:grid-cols-3">
            {progressItems.map((item) => (
              <article key={item.id} className={`${card} ${item.pct >= 100 ? "border-emerald-900/60" : ""}`}>
                <div className="flex items-start justify-between gap-3">
                  <div className="min-w-0">
                    <h3 className="truncate font-semibold">{item.activity}</h3>
                    <div className="mt-0.5 text-xs text-zinc-500">
                      {formatMinutes(item.actual)} dari {formatMinutes(Number(item.targetMinutes))}
                    </div>
                  </div>
                  <div
                    className={`rounded-xl px-2.5 py-1.5 text-sm font-black tabular-nums ${
                      item.pct >= 100 ? "bg-emerald-500/15 text-emerald-300" : "bg-zinc-800 text-white"
                    }`}
                  >
                    {item.pct}%
                  </div>
                </div>

                <ProgressBar pct={item.pct} className="mt-4 h-2.5" />

                <div className="mt-2 text-xs text-zinc-500">
                  {item.pct >= 100 ? "Target tercapai 🎉" : `Sisa ${formatMinutes(item.remaining)}`}
                </div>

                <div className="mt-4 flex gap-2">
                  <button type="button" onClick={() => logFor(item.activity)} className={`${btnGhost} flex-1 py-1.5 text-xs`}>
                    <Plus size={14} /> Catat
                  </button>
                  <button type="button" onClick={() => editTarget(item)} title="Edit target" aria-label="Edit target" className={iconBtn}>
                    <Pencil size={14} />
                  </button>
                  <button
                    type="button"
                    onClick={() => deleteTarget(item.id)}
                    title="Hapus target"
                    aria-label="Hapus target"
                    className={`${iconBtn} hover:border-red-900 hover:text-red-400`}
                  >
                    <Trash2 size={14} />
                  </button>
                </div>
              </article>
            ))}
          </div>
        )}
      </section>

      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
        <form ref={resultRef} onSubmit={saveResult} className={`${card} scroll-mt-24 ${editingLogId ? "ring-2 ring-amber-500/40" : ""}`}>
          <SectionTitle
            title={editingLogId ? "Edit catatan" : "Catat hasil"}
            subtitle={editingLogId ? "Ubah aktivitas, durasi, atau catatannya." : "Setiap selesai melakukan sesuatu, catat durasinya. Bisa berkali-kali."}
          />
          <div className="space-y-4">
            <Field label="Aktivitas">
              <input
                className={input}
                list="daily-activities"
                placeholder="Pilih / ketik aktivitas"
                value={resultForm.activity}
                onChange={(e) => setResultForm({ ...resultForm, activity: e.target.value })}
              />
              <datalist id="daily-activities">
                {resultChoices.map((a) => (
                  <option key={a} value={a} />
                ))}
              </datalist>
              <div className="mt-2">
                <QuickChips
                  active={resultForm.activity}
                  onPick={(v) => setResultForm({ ...resultForm, activity: v })}
                  items={resultChoices.slice(0, 8).map((a) => ({ label: a, value: a }))}
                />
              </div>
            </Field>

            <Field label="Durasi aktual (menit)">
              <input
                className={input}
                type="number"
                min="1"
                inputMode="numeric"
                placeholder="Menit"
                value={resultForm.durationMinutes}
                onChange={(e) => setResultForm({ ...resultForm, durationMinutes: e.target.value })}
              />
              <div className="mt-2">
                <QuickChips
                  active={resultForm.durationMinutes}
                  onPick={(v) => setResultForm({ ...resultForm, durationMinutes: v })}
                  items={[15, 30, 45, 60, 90, 120].map((m) => ({ label: formatMinutes(m), value: String(m) }))}
                />
              </div>
            </Field>

            <Field label="Hasil / catatan (opsional)">
              <textarea
                className={`${input} min-h-20 resize-y`}
                placeholder="Contoh: selesai baca 15 halaman, revisi 2 halaman tugas..."
                value={resultForm.note}
                onChange={(e) => setResultForm({ ...resultForm, note: e.target.value })}
              />
            </Field>

            <div className="flex gap-2">
              <button disabled={savingResult} className={`${btn} flex-1`}>
                {savingResult ? "Menyimpan..." : editingLogId ? "Simpan perubahan" : "Catat hasil"}
              </button>
              {editingLogId && (
                <button type="button" onClick={cancelEditLog} className={btnGhost}>
                  Batal
                </button>
              )}
            </div>
          </div>
        </form>

        <form ref={targetRef} onSubmit={saveTarget} className={`${card} scroll-mt-24 ${targetForm.id ? "ring-2 ring-amber-500/40" : ""}`}>
          <SectionTitle
            title={targetForm.id ? "Edit target" : "Tambah target"}
            subtitle="Kamu bebas menentukan aktivitas dan target waktunya."
          />
          <div className="space-y-4">
            <Field label="Aktivitas">
              <input
                className={input}
                placeholder="Contoh: Ngaji, Nugas, Belajar UI/UX..."
                value={targetForm.activity}
                onChange={(e) => setTargetForm({ ...targetForm, activity: e.target.value })}
              />
              <div className="mt-2">
                <QuickChips
                  active={targetForm.activity}
                  onPick={(v) => setTargetForm({ ...targetForm, activity: v })}
                  items={activitySuggestions.map((a) => ({ label: a, value: a }))}
                />
              </div>
            </Field>

            <Field label="Target durasi (menit)" hint={Number(targetForm.targetMinutes) > 0 ? `= ${formatMinutes(Number(targetForm.targetMinutes))}` : undefined}>
              <input
                className={input}
                type="number"
                min="1"
                inputMode="numeric"
                placeholder="Menit"
                value={targetForm.targetMinutes}
                onChange={(e) => setTargetForm({ ...targetForm, targetMinutes: e.target.value })}
              />
              <div className="mt-2">
                <QuickChips
                  active={targetForm.targetMinutes}
                  onPick={(v) => setTargetForm({ ...targetForm, targetMinutes: v })}
                  items={[30, 60, 120, 240].map((m) => ({ label: formatMinutes(m), value: String(m) }))}
                />
              </div>
            </Field>

            <div className="flex gap-2">
              <button disabled={savingTarget} className={`${btn} flex-1`}>
                {savingTarget ? "Menyimpan..." : targetForm.id ? "Simpan perubahan" : "Tambah target"}
              </button>
              {targetForm.id && (
                <button type="button" onClick={() => setTargetForm(emptyTarget)} className={btnGhost}>
                  Batal
                </button>
              )}
            </div>
          </div>
        </form>
      </div>

      <section className={`${card} mt-4`}>
        <SectionTitle title="Riwayat aktivitas" subtitle={`Yang sudah dikerjakan pada ${formatDateID(selectedDate)}.`} />
        {dayLogs.length === 0 ? (
          <EmptyState icon={<Clock3 />} title="Belum ada hasil yang dicatat" />
        ) : (
          <div className="divide-y divide-zinc-800/70">
            {[...dayLogs].reverse().map((log) => (
              <div key={log.id} className={`flex items-center gap-3 py-3 ${editingLogId === log.id ? "-mx-4 bg-amber-950/20 px-4 sm:-mx-5 sm:px-5" : ""}`}>
                <span className={`grid h-9 w-9 shrink-0 place-items-center rounded-xl ${isRest(log.activity) ? tones.sky : tones.violet}`}>
                  <Clock3 size={16} />
                </span>
                <div className="min-w-0 flex-1">
                  <div className="text-sm font-medium">{log.activity}</div>
                  {log.note && <div className="truncate text-xs text-zinc-500">{log.note}</div>}
                </div>
                <div className="shrink-0 text-sm font-semibold tabular-nums">{formatMinutes(Number(log.durationMinutes))}</div>
                <button
                  type="button"
                  onClick={() => editLog(log)}
                  title="Edit catatan"
                  aria-label="Edit catatan"
                  className="-mr-2 shrink-0 rounded-lg p-2 text-zinc-500 transition hover:bg-zinc-800 hover:text-zinc-200"
                >
                  <Pencil size={14} />
                </button>
                <button
                  type="button"
                  onClick={() => deleteLog(log.id)}
                  title="Hapus catatan"
                  aria-label="Hapus catatan"
                  className="shrink-0 rounded-lg p-2 text-zinc-600 transition hover:bg-red-950/60 hover:text-red-400"
                >
                  <Trash2 size={14} />
                </button>
              </div>
            ))}
          </div>
        )}
      </section>
    </>
  );
}
