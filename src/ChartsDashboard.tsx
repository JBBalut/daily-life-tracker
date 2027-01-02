import { useEffect, useMemo, useRef, useState } from "react";
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  LineChart,
  Line,
  ComposedChart,
  PieChart,
  Pie,
  Cell,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
} from "recharts";
import * as XLSX from "xlsx";
import type { Session } from "@supabase/supabase-js";
import { supabase } from "./supabaseClient";
import rawData from "./data/tracker2026.json";
import { parseTrackerFile } from "./xlsxImport";

export interface DayLog {
  date: string;
  sleepIn: number | null;
  sleepOut: number | null;
  weight: number | null;
  sleep: number | null;
  inflow: number | null;
  outflow: number | null;
  outside: number | null;
  work: number | null;
  mobile: number | null;
  pc: number | null;
  gaming: number | null;
  shower: number | null;
  defecate: number | null;
  cuomo: number | null;
  alcohol: number | null;
  shed: number | null;
  steps?: number | null;
  appMinutes?: Record<string, number>;
  topApp: string;
  topApps?: string[];
  highlight: string;
}

export interface Transaction {
  id: string;
  date: string;
  type: "earning" | "spending";
  amount: number;
  category: string;
  source: string; // Tied to Net Worth accounts (or "Cash on Hand")
  destination: string; // Displayed as "Location"
  mode: string;
  person: string;
  note: string;
}

interface RecurringTemplate {
  id: string;
  label: string;
  type: "earning" | "spending";
  amount: number;
  category: string;
  source: string;
  destination: string; // Location
  mode: string;
  person: string;
}

interface PropertyItem { id: string; name: string; acquiredDate: string; acquiredValue: number; worth: number; }

interface WatchItem { id: string; title: string; type: "Series" | "Movie" | "Anime" | "Book"; status: "To Watch" | "Watching" | "Done"; pages?: number; minutes?: number; episodes?: number; }
interface PredItem { id: string; text: string; status: "..." | "YES" | "NO" | "LMAO"; }
interface LoanItem { id: string; person: string; direction: "lent" | "borrowed"; amount: number; date: string; note: string; settled: boolean; account?: string; }

const DEFAULT_WATCH: WatchItem[] = [];
const DEFAULT_PREDS: PredItem[] = [];
const DEFAULT_TX: Transaction[] = [];

const DEFAULT_ACCOUNTS: Record<string, number> = {};

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const PIE_COLORS = ["#10b981", "#3b82f6", "#f59e0b", "#ec4899", "#06b6d4", "#8b5cf6", "#f97316"];

type MainTab = "today" | "money" | "analytics" | "lists" | "settings";
type ListsSub = "highlights" | "watchlist" | "preds";
type AnalyticsSub = "overview" | "monthly" | "weekly" | "daily" | "sheet" | "rectify";
type MetricKey = "sleep" | "inflow" | "outflow" | "work" | "outside" | "mobile" | "pc" | "gaming";
type HeatMetric = "sleep" | "gaming" | "outflow" | "alcohol";

const METRICS: { key: MetricKey; label: string; short: string; color: string }[] = [
  { key: "sleep", label: "Sleep (min)", short: "Sleep", color: "#10b981" },
  { key: "inflow", label: "Money In (₱)", short: "Inflow", color: "#0ea5e9" },
  { key: "outflow", label: "Money Out (₱)", short: "Outflow", color: "#f43f5e" },
  { key: "work", label: "School/Work (min)", short: "Work", color: "#3b82f6" },
  { key: "outside", label: "Outside (min)", short: "Outside", color: "#f59e0b" },
  { key: "mobile", label: "Mobile (min)", short: "Mobile", color: "#ec4899" },
  { key: "pc", label: "PC (min)", short: "PC", color: "#8b5cf6" },
  { key: "gaming", label: "Gaming (min)", short: "Gaming", color: "#f97316" },
];

const APP_OPTIONS = ["YouTube", "Facebook", "TikTok", "DaVinci Resolve", "Coding", "Stardew Valley", "Valorant", "Messenger", "X", "Other"];

const DEFAULT_TAGS = {
  categories: [] as string[],
  sources: [] as string[],
  destinations: [] as string[], // Locations
  modes: ["Cash on Hand"] as string[],
};

const RECURRING_TEMPLATES: RecurringTemplate[] = [
  { id: "r1", label: "Monthly Salary (+₱18k)", type: "earning", amount: 18000, category: "Salary", source: "Landbank", destination: "Savings", mode: "Landbank", person: "Employer" },
  { id: "r2", label: "YouTube Premium (-₱186)", type: "spending", amount: 186, category: "Bills", source: "GCash", destination: "Online", mode: "GCash", person: "Google" },
  { id: "r3", label: "Google Drive 100GB (-₱169)", type: "spending", amount: 169, category: "Bills", source: "GCash", destination: "Online", mode: "GCash", person: "Google" },
  { id: "r4", label: "Tricycle Commute (-₱30)", type: "spending", amount: 30, category: "Transportation", source: "Cash on Hand", destination: "Commute", mode: "Cash on Hand", person: "Toda" },
];

const Icon = {
  sun: <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/></svg>,
  moon: <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg>,
  cal: <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>,
  wallet: <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M19 7V4a1 1 0 0 0-1-1H5a2 2 0 0 0 0 4h15a1 1 0 0 1 1 1v4h-3a2 2 0 0 0 0 4h3a1 1 0 0 0 1-1v-2a1 1 0 0 0-1-1"/><path d="M3 5v14a2 2 0 0 0 2 2h15a1 1 0 0 0 1-1v-4"/></svg>,
  chart: <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 3v18h18"/><path d="M18 17V9"/><path d="M13 17V5"/><path d="M8 17v-3"/></svg>,
  check: <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg>,
  upload: <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>,
  download: <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>,
  plus: <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>,
};

function fmtPhp(n: number) {
  return "₱" + Math.round(n).toLocaleString("en-PH");
}
function fmtHours(mins: number) {
  return (mins / 60).toFixed(1) + "h";
}
function shiftDate(dateStr: string, delta: number) {
  const [y, m, day] = dateStr.split("-").map(Number);
  const d = new Date(y, m - 1, day);
  d.setDate(d.getDate() + delta);
  const yy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  const dd = String(d.getDate()).padStart(2, "0");
  return `${yy}-${mm}-${dd}`;
}
function formatBigDay(dateStr: string) {
  const [y, m, day] = dateStr.split("-").map(Number);
  const d = new Date(y, m - 1, day);
  return d.toLocaleDateString("en-US", { weekday: "long", month: "long", day: "numeric", year: "numeric" });
}
function emptyDay(date: string): DayLog {
  return {
    date, sleepIn: null, sleepOut: null, weight: null, sleep: null,
    inflow: 0, outflow: 0, outside: 0, work: 0, mobile: 0, pc: 0, gaming: 0,
    shower: 0, defecate: 0, cuomo: 0, alcohol: 0, shed: 0, topApp: "", highlight: "",
  };
}

export default function ChartsDashboard() {
  const [daysData, setDaysData] = useState<DayLog[]>(() => (supabase ? [] : (rawData as DayLog[])));
  const [transactions, setTransactions] = useState<Transaction[]>(() => DEFAULT_TX);
  const [tags, setTags] = useState<typeof DEFAULT_TAGS>(() => DEFAULT_TAGS);
  const [accounts, setAccounts] = useState<Record<string, number>>(() => DEFAULT_ACCOUNTS);
  const [newAccName, setNewAccName] = useState("");
  const [newAccBal, setNewAccBal] = useState("");
  const [accountModalOpen, setAccountModalOpen] = useState(false);
  const [templates, setTemplates] = useState<RecurringTemplate[]>(() => RECURRING_TEMPLATES);
  const [tplModalOpen, setTplModalOpen] = useState(false);
  const [tplDraft, setTplDraft] = useState<Omit<RecurringTemplate, "id">>({
    label: "", type: "spending", amount: 0,
    category: "Food", source: "Cash on Hand", destination: "Merchant / Store",
    mode: "Cash on Hand", person: "",
  });
  const [tplOneTime, setTplOneTime] = useState(false);
  const [tplSaveCustomTags, setTplSaveCustomTags] = useState(true);
  const [tplOther, setTplOther] = useState({
    category: "",
    source: "",
    destination: "",
    mode: "",
  });
  const [scrubberRange, setScrubberRange] = useState<"day" | "week" | "month">("week");
  const [scrubberMetric, setScrubberMetric] = useState<MetricKey>("sleep");
  const [sheetMonth, setSheetMonth] = useState<number | "all">(11);

  const [theme, setTheme] = useState<"light" | "dark">("light");
  const [session, setSession] = useState<Session | null>(null);
  const [authLoading, setAuthLoading] = useState<boolean>(!!supabase);
  const [authEmail, setAuthEmail] = useState("");
  const [authPassword, setAuthPassword] = useState("");
  const [authError, setAuthError] = useState("");
  const [tab, setTab] = useState<MainTab>("today");
  const [subTab, setSubTab] = useState<AnalyticsSub>("overview");
  const [listsSub, setListsSub] = useState<ListsSub>("highlights");
  const [manageMoneyOpen, setManageMoneyOpen] = useState(false);
  const [selectedYear, setSelectedYear] = useState<string>("2026");
  const [importError, setImportError] = useState("");
  const [quickModalOpen, setQuickModalOpen] = useState(false);
  const [resetModalOpen, setResetModalOpen] = useState(false);
  const [resetConfirmText, setResetConfirmText] = useState("");
  const [txSearch, setTxSearch] = useState("");
  const [txFromDate, setTxFromDate] = useState("");
  const [txToDate, setTxToDate] = useState("");

  // Lists state (Watchlist & Preds)
  const [watchList, setWatchList] = useState<WatchItem[]>(() => DEFAULT_WATCH);
  const [watchTitle, setWatchTitle] = useState("");
  const [watchType, setWatchType] = useState<WatchItem["type"]>("Movie");
  const [watchSearch, setWatchSearch] = useState("");
  const [editingWatchId, setEditingWatchId] = useState<string | null>(null);

  const [preds, setPreds] = useState<PredItem[]>(() => DEFAULT_PREDS);
  const [predText, setPredText] = useState("");
  const [predSearch, setPredSearch] = useState("");
  const [editingPredId, setEditingPredId] = useState<string | null>(null);

  const [cardChartModal, setCardChartModal] = useState<null | "sleep" | "time" | "money" | "habits">(null);
  const [modalRange, setModalRange] = useState<14 | 30 | 90>(14);
  const [chartAggMode, setChartAggMode] = useState<"sum" | "avg" | "pct">("sum");
  const [netWorthEditing, setNetWorthEditing] = useState(false);

  // Loans state
  const [loans, setLoans] = useState<LoanItem[]>(() => []);
  const [loanPerson, setLoanPerson] = useState("");
  const [loanAmount, setLoanAmount] = useState("");
  const [loanDir, setLoanDir] = useState<"lent" | "borrowed">("lent");
  const [loanNote, setLoanNote] = useState("");
  const [loanAccount, setLoanAccount] = useState("Cash on Hand");
  const [loanPayTarget, setLoanPayTarget] = useState<LoanItem | null>(null);
  const [loanPayAmount, setLoanPayAmount] = useState("");
  const [loanPayAccount, setLoanPayAccount] = useState("Cash on Hand");

  // Properties state
  const [properties, setProperties] = useState<PropertyItem[]>(() => []);
  const [propName, setPropName] = useState("");
  const [propAcqDate, setPropAcqDate] = useState("");
  const [propAcqVal, setPropAcqVal] = useState("");
  const [propWorth, setPropWorth] = useState("");
  const [propModalOpen, setPropModalOpen] = useState(false);
  const [loanModalOpen, setLoanModalOpen] = useState(false);
  const [budgetModalOpen, setBudgetModalOpen] = useState(false);
  const [budgets, setBudgets] = useState<Record<string, number>>({});
  const [budgetCat, setBudgetCat] = useState("Food");
  const [budgetLimit, setBudgetLimit] = useState("");

  // Today / Log state
  const [activeDate, setActiveDate] = useState("2026-12-30");
  const [draft, setDraft] = useState<DayLog>(() => (rawData as DayLog[]).find((d) => d.date === "2026-12-30") || emptyDay("2026-12-30"));
  const [saveMsg, setSaveMsg] = useState("");

  // Money form state
  const [txDraft, setTxDraft] = useState<Omit<Transaction, "id">>({
    date: "2026-12-30", type: "spending", amount: 0,
    category: "Food", source: "Cash on Hand", destination: "Merchant / Store",
    mode: "Cash on Hand", person: "", note: "",
  });
  const [newTagText, setNewTagText] = useState("");
  const [newTagGroup, setNewTagGroup] = useState<keyof typeof DEFAULT_TAGS>("categories");

  // Analytics state
  const [barMetric, setBarMetric] = useState<MetricKey>("sleep");
  const [heatMetric, setHeatMetric] = useState<HeatMetric>("sleep");
  const [selectedMonthIdx, setSelectedMonthIdx] = useState(11);
  const [dailyMetric, setDailyMetric] = useState<MetricKey>("sleep");
  const [selectedDay, setSelectedDay] = useState<DayLog | null>(null);

  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const accountOptions = useMemo(
    () => Array.from(new Set(["Cash on Hand", ...Object.keys(accounts), ...tags.sources])),
    [accounts, tags.sources]
  );

  const renderSelectWithOthers = (
  label: string,
  field: "category" | "source" | "destination" | "mode",
  options: string[],
  customPlaceholder: string
) => {
  const currentVal = tplDraft[field];
  const isOther = currentVal === "__others__";
  return (
    <label className="field">
      <span>{label}</span>
      <select
        value={isOther ? "__others__" : currentVal}
        onChange={(e) => {
          const v = e.target.value;
          setTplDraft({ ...tplDraft, [field]: v });
          if (v !== "__others__") {
            setTplOther((prev) => ({ ...prev, [field]: "" }));
          }
        }}
      >
        {Array.from(new Set(options)).filter(Boolean).map((opt) => (
          <option key={opt} value={opt}>{opt}</option>
        ))}
        <option value="__others__">Others (Custom...)</option>
      </select>
      {isOther && (
        <input
          type="text"
          value={tplOther[field]}
          onChange={(e) => setTplOther((prev) => ({ ...prev, [field]: e.target.value }))}
          placeholder={customPlaceholder}
          style={{ marginTop: 6 }}
          autoFocus
        />
      )}
    </label>
  );
};

  const saveMoneyState = async (key: string, value: any, label: string) => {
    if (supabase && session) {
      const { error } = await supabase
        .from("daily_life_tracker-user_state")
        .upsert(
          { user_id: session.user.id, state_key: key, state_value: value },
          { onConflict: "user_id,state_key" }
        );
      if (error) {
        setSaveMsg(`Failed to save ${label}: ${error.message}`);
        return;
      }
      setSaveMsg(`${label} saved to Supabase`);
    } else {
      setSaveMsg(`${label} updated locally`);
    }
  };

  useEffect(() => { document.documentElement.setAttribute("data-theme", theme); }, [theme]);
  useEffect(() => {
    if (!supabase) return;
    supabase.auth.getSession().then(({ data }) => {
      setSession(data.session);
      setAuthLoading(false);
    });
    const { data: sub } = supabase.auth.onAuthStateChange((_event, nextSession) => {
      setSession(nextSession);
    });
    return () => sub.subscription.unsubscribe();
  }, []);
  useEffect(() => {
    if (!supabase || !session) return;
    const uid = session.user.id;
    (async () => {
      const [dl, tx, md, pr, us] = await Promise.all([
        supabase.from("daily_life_tracker-daily_logs").select("*").eq("user_id", uid).order("log_date", { ascending: true }),
        supabase.from("daily_life_tracker-transactions").select("*").eq("user_id", uid).order("tx_date", { ascending: false }),
        supabase.from("daily_life_tracker-media_items").select("*").eq("user_id", uid).order("created_at", { ascending: false }),
        supabase.from("daily_life_tracker-predictions").select("*").eq("user_id", uid).order("created_at", { ascending: true }),
        supabase.from("daily_life_tracker-user_state").select("state_key, state_value").eq("user_id", uid),
      ]);
      if (dl.data) {
        setDaysData(dl.data.map((r: any) => ({
          date: r.log_date,
          sleepIn: r.sleep_in_min, sleepOut: r.sleep_out_min, weight: r.weight_kg, sleep: r.sleep_mins,
          inflow: Number(r.inflow || 0), outflow: Number(r.outflow || 0), outside: r.outside_mins, work: r.work_mins,
          mobile: r.mobile_mins, pc: r.pc_mins, gaming: r.gaming_mins,
          shower: r.shower, defecate: r.defecate, cuomo: r.cuomo, alcohol: r.alcohol, shed: r.shed,
          steps: r.steps, appMinutes: r.app_minutes || {},
          topApps: r.top_apps || [], topApp: (r.top_apps && r.top_apps[0]) || "",
          highlight: r.highlight || "",
        })));
      }
      if (tx.data) {
        setTransactions(tx.data.map((t: any) => ({
          id: t.id, date: t.tx_date, type: t.direction === "in" ? "earning" : "spending",
          amount: Number(t.amount), category: t.category, source: t.source || "Cash on Hand",
          destination: t.location || "", mode: t.method || "Cash on Hand", person: t.brand || "",
          note: t.item || "",
        })));
      }
      if (md.data) {
        setWatchList(md.data.map((m: any) => ({
          id: m.id, title: m.title, type: m.media_type, status: m.status,
        })));
      }
      if (pr.data) {
        setPreds(pr.data.map((p: any) => ({
          id: p.id, text: p.text, status: p.status,
        })));
      }
      if (us.data) {
        for (const row of us.data as { state_key: string; state_value: any }[]) {
          if (row.state_key === "tags" && row.state_value && typeof row.state_value === "object") {
            const incoming = row.state_value;
            setTags({
              categories: Array.isArray(incoming.categories) ? incoming.categories : [],
              sources: Array.isArray(incoming.sources) ? incoming.sources : [],
              destinations: Array.isArray(incoming.destinations) ? incoming.destinations : [],
              modes: Array.isArray(incoming.modes) ? incoming.modes : ["Cash on Hand"],
            });
          }
          else if (row.state_key === "accounts" && row.state_value && typeof row.state_value === "object") setAccounts(row.state_value);
          else if (row.state_key === "templates" && Array.isArray(row.state_value)) setTemplates(row.state_value);
          else if (row.state_key === "loans" && Array.isArray(row.state_value)) setLoans(row.state_value);
          else if (row.state_key === "props" && Array.isArray(row.state_value)) setProperties(row.state_value);
          else if (row.state_key === "budgets" && row.state_value && typeof row.state_value === "object") setBudgets(row.state_value);
          else if (row.state_key === "watchList" && Array.isArray(row.state_value) && (!md.data || md.data.length === 0)) setWatchList(row.state_value);
          else if (row.state_key === "preds" && Array.isArray(row.state_value) && (!pr.data || pr.data.length === 0)) setPreds(row.state_value);
        }
      }
      userStateHydratedRef.current = true;
    })();
  }, [session]);

  const userStateHydratedRef = useRef(false);
  useEffect(() => {
    if (!supabase || !session || !userStateHydratedRef.current) return;
    const uid = session.user.id;
    const rows = [
      { user_id: uid, state_key: "tags", state_value: tags },
      { user_id: uid, state_key: "accounts", state_value: accounts },
      { user_id: uid, state_key: "templates", state_value: templates },
      { user_id: uid, state_key: "loans", state_value: loans },
      { user_id: uid, state_key: "props", state_value: properties },
      { user_id: uid, state_key: "budgets", state_value: budgets },
      { user_id: uid, state_key: "watchList", state_value: watchList },
      { user_id: uid, state_key: "preds", state_value: preds },
    ];
    supabase.from("daily_life_tracker-user_state").upsert(rows, { onConflict: "user_id,state_key" }).then(({ error }) => {
      if (error) console.error("Failed to sync user state:", error);
    });
  }, [session, tags, accounts, templates, loans, properties, budgets, watchList, preds]);

  useEffect(() => {
    const found = daysData.find((d) => d.date === activeDate);
    setDraft(found ? { ...found } : emptyDay(activeDate));
    setSaveMsg("");
  }, [activeDate, daysData]);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") setQuickModalOpen(false);
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
        e.preventDefault();
        saveDraft();
      }
      const tag = (e.target as HTMLElement)?.tagName;
      if (tag === "INPUT" || tag === "TEXTAREA") return;
      if (tab === "today" && e.key === "ArrowLeft") setActiveDate((d) => shiftDate(d, -1));
      if (tab === "today" && e.key === "ArrowRight") setActiveDate((d) => shiftDate(d, 1));
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  });

  const saveDraft = async () => {
    setDaysData((prev) => {
      const idx = prev.findIndex((d) => d.date === draft.date);
      const next = [...prev];
      if (idx >= 0) next[idx] = { ...draft };
      else next.push({ ...draft });
      return next.sort((a, b) => a.date.localeCompare(b.date));
    });
    if (supabase && session) {
      const topAppsArr = draft.topApps && draft.topApps.length > 0 ? draft.topApps : (draft.topApp ? [draft.topApp] : []);
      const { error } = await supabase.from("daily_life_tracker-daily_logs").upsert({
        user_id: session.user.id,
        log_date: draft.date,
        sleep_mins: draft.sleep,
        sleep_in_min: draft.sleepIn,
        sleep_out_min: draft.sleepOut,
        weight_kg: draft.weight,
        outside_mins: draft.outside,
        work_mins: draft.work,
        mobile_mins: draft.mobile,
        pc_mins: draft.pc,
        gaming_mins: draft.gaming,
        shower: draft.shower || 0,
        defecate: draft.defecate || 0,
        cuomo: draft.cuomo || 0,
        alcohol: draft.alcohol || 0,
        shed: draft.shed || 0,
        steps: draft.steps || 0,
        app_minutes: draft.appMinutes || {},
        top_apps: topAppsArr,
        highlight: draft.highlight,
        updated_at: new Date().toISOString(),
      }, { onConflict: "user_id,log_date" });
      if (error) { setSaveMsg(`Supabase error: ${error.message}`); return; }
    }
    setSaveMsg(`Saved ${draft.date}`);
  };

  const updateInlineCell = (date: string, key: keyof DayLog, val: string) => {
    setDaysData((prev) =>
      prev.map((d) => {
        if (d.date !== date) return d;
        if (key === "topApp" || key === "highlight") return { ...d, [key]: val };
        return { ...d, [key]: val === "" ? null : Number(val) };
      })
    );
  };

  const addTransaction = async (closeModal = false) => {
    if (!txDraft.amount || txDraft.amount <= 0) return;
    const tempId = "tx" + Date.now();
    setTransactions((prev) => [{ id: tempId, ...txDraft }, ...prev]);
    if (supabase && session) {
      const { data, error } = await supabase.from("daily_life_tracker-transactions").insert({
        user_id: session.user.id,
        tx_date: txDraft.date,
        direction: txDraft.type === "earning" ? "in" : "out",
        amount: txDraft.amount,
        category: txDraft.category,
        method: txDraft.mode,
        item: txDraft.note || txDraft.category,
        brand: txDraft.person,
        location: txDraft.destination,
        source: txDraft.source,
      }).select("id").single();
      if (!error && data) {
        setTransactions((prev) => prev.map((t) => t.id === tempId ? { ...t, id: data.id } : t));
      }
    }
    setTxDraft((prev) => ({ ...prev, amount: 0, note: "" }));
    if (closeModal) setQuickModalOpen(false);
  };

  const applyTemplate = (tpl: RecurringTemplate) => {
    setTransactions((prev) => [{
      id: "tx" + Date.now(),
      date: activeDate,
      type: tpl.type,
      amount: tpl.amount,
      category: tpl.category,
      source: tpl.source,
      destination: tpl.destination,
      mode: tpl.mode || tpl.source,
      person: tpl.person,
      note: tpl.label,
    }, ...prev]);
  };

  const addCustomTag = () => {
    const val = newTagText.trim();
    if (!val) return;
    if (!tags[newTagGroup].includes(val)) setTags({ ...tags, [newTagGroup]: [...tags[newTagGroup], val] });
    setNewTagText("");
  };

  const dayLineItems = useMemo(
    () => transactions.filter((t) => t.date === activeDate),
    [transactions, activeDate]
  );

  const watchStats = useMemo(() => {
    const idx = daysData.findIndex((d) => d.date === activeDate);
    const recent = idx >= 0 ? daysData.slice(Math.max(0, idx - 6), idx + 1) : daysData.slice(-7);
    const sleep7 = recent.filter((d) => d.sleep && d.sleep > 0);
    const avgSleep7 = sleep7.length ? Math.round(sleep7.reduce((a, b) => a + (b.sleep || 0), 0) / sleep7.length) : 0;
    let streak = 0;
    for (let i = daysData.length - 1; i >= 0; i--) {
      if (daysData[i].sleep && (daysData[i].sleep || 0) > 0) streak++;
      else break;
    }
    const sleepPct = Math.min(100, Math.round(((draft.sleep || 0) / 420) * 100));
    const activePct = Math.min(100, Math.round((((draft.work || 0) + (draft.outside || 0)) / 480) * 100));
    const screenPct = Math.min(100, Math.round((((draft.mobile || 0) + (draft.pc || 0)) / 480) * 100));
    const trackedMins = (draft.sleep || 0) + (draft.work || 0) + (draft.outside || 0) + (draft.mobile || 0) + (draft.pc || 0);
    const idleMins = Math.max(0, 1440 - trackedMins);
    const idlePct = Math.min(100, Math.round((idleMins / 1440) * 100));
    return { avgSleep7, streak, sleepPct, activePct, screenPct, idleMins, idlePct };
  }, [daysData, activeDate, draft]);

  const scrubberDays = useMemo(() => {
    const count = scrubberRange === "week" ? 7 : 28;
    const out: (DayLog & { label: string })[] = [];
    for (let i = count - 1; i >= 0; i--) {
      const dt = shiftDate(activeDate, -i);
      const found = daysData.find((d) => d.date === dt) || emptyDay(dt);
      out.push({ ...found, label: dt.slice(5) });
    }
    return out;
  }, [daysData, activeDate, scrubberRange]);

  const scrubberMax = useMemo(() => {
    let m = 1;
    for (const d of scrubberDays) {
      const v = Number(d[scrubberMetric] || 0);
      if (v > m) m = v;
    }
    return m;
  }, [scrubberDays, scrubberMetric]);

  const weeklyOverview = useMemo(() => {
    const getWeek = (offsetEnd: number) => {
      const list = Array.from({ length: 7 }, (_, i) => {
        const dt = shiftDate(activeDate, offsetEnd + i - 6);
        return daysData.find((d) => d.date === dt) || emptyDay(dt);
      });
      const sleepDays = list.filter((d) => d.sleep && d.sleep > 0);
      return {
        avgSleep: sleepDays.length ? Math.round(sleepDays.reduce((a, b) => a + (b.sleep || 0), 0) / sleepDays.length) : 0,
        work: list.reduce((a, b) => a + (b.work || 0), 0),
        outside: list.reduce((a, b) => a + (b.outside || 0), 0),
        mobile: list.reduce((a, b) => a + (b.mobile || 0), 0),
        pc: list.reduce((a, b) => a + (b.pc || 0), 0),
        gaming: list.reduce((a, b) => a + (b.gaming || 0), 0),
        inflow: list.reduce((a, b) => a + (b.inflow || 0), 0),
        outflow: list.reduce((a, b) => a + (b.outflow || 0), 0),
      };
    };
    const cur = getWeek(0);
    const prev = getWeek(-7);
    return {
      ...cur,
      dSleep: cur.avgSleep - prev.avgSleep,
      dWorkOut: (cur.work + cur.outside) - (prev.work + prev.outside),
      dScreen: (cur.mobile + cur.pc) - (prev.mobile + prev.pc),
      dNet: (cur.inflow - cur.outflow) - (prev.inflow - prev.outflow),
    };
  }, [daysData, activeDate]);

  const filteredTx = useMemo(() => {
    return transactions.filter((t) => {
      if (txFromDate && t.date < txFromDate) return false;
      if (txToDate && t.date > txToDate) return false;
      if (!txSearch.trim()) return true;
      const q = txSearch.toLowerCase();
      return [t.category, t.source, t.destination, t.mode, t.person, t.note, t.date].some((f) => (f || "").toLowerCase().includes(q));
    });
  }, [transactions, txFromDate, txToDate, txSearch]);

  const filteredTxTotals = useMemo(() => {
    const inSum = filteredTx.filter((t) => t.type === "earning").reduce((a, b) => a + b.amount, 0);
    const outSum = filteredTx.filter((t) => t.type === "spending").reduce((a, b) => a + b.amount, 0);
    return { inSum, outSum, net: inSum - outSum };
  }, [filteredTx]);

  const accountBalances = useMemo(() => {
    const base: Record<string, number> = { ...accounts };
    for (const t of transactions) {
      if (!(t.source in base)) base[t.source] = 0;
      base[t.source] += t.type === "earning" ? t.amount : -t.amount;
    }
    return Object.entries(base);
  }, [accounts, transactions]);

  const totalNetWorth = useMemo(() => {
    const accSum = accountBalances.reduce((sum, [, bal]) => sum + bal, 0);
    const propSum = properties.reduce((sum, p) => sum + (p.worth || 0), 0);
    const lentSum = loans.filter((l) => !l.settled && l.direction === "lent").reduce((sum, l) => sum + l.amount, 0);
    const borrowedSum = loans.filter((l) => !l.settled && l.direction === "borrowed").reduce((sum, l) => sum + l.amount, 0);
    return accSum + propSum + lentSum - borrowedSum;
  }, [accountBalances, properties, loans]);

  const availableYears = useMemo(() => {
    const yrs = new Set<string>(["2026", "2027"]);
    for (const d of daysData) if (d.date.length >= 4) yrs.add(d.date.slice(0, 4));
    for (const t of transactions) if (t.date.length >= 4) yrs.add(t.date.slice(0, 4));
    return Array.from(yrs).sort();
  }, [daysData, transactions]);

  const yearDays = useMemo(
    () => daysData.filter((d) => d.date.startsWith(selectedYear)),
    [daysData, selectedYear]
  );

  const yearTransactions = useMemo(
    () => transactions.filter((t) => t.date.startsWith(selectedYear)),
    [transactions, selectedYear]
  );

  const sheetRows = useMemo(() => {
    if (sheetMonth === "all") return yearDays;
    const mm = String(sheetMonth + 1).padStart(2, "0");
    return yearDays.filter((d) => d.date.slice(5, 7) === mm);
  }, [yearDays, sheetMonth]);

  const derivedStats = useMemo(() => {
    const totalIn = yearDays.reduce((a, b) => a + (b.inflow || 0), 0);
    const totalOut = yearDays.reduce((a, b) => a + (b.outflow || 0), 0);
    const savingsRate = totalIn > 0 ? Math.round(((totalIn - totalOut) / totalIn) * 100) : 0;
    const burnRate = yearDays.length > 0 ? Math.round(totalOut / yearDays.length) : 0;

    let wdIn = 0, wdN = 0, weIn = 0, weN = 0;
    let prod = 0, leisure = 0;
    for (const d of yearDays) {
      if (d.sleepIn !== null) {
        const [y, m, day] = d.date.split("-").map(Number);
        const dow = new Date(y, m - 1, day).getDay();
        if (dow === 0 || dow === 6) { weIn += d.sleepIn; weN++; }
        else { wdIn += d.sleepIn; wdN++; }
      }
      prod += (d.work || 0) + (d.outside || 0);
      leisure += (d.mobile || 0) + (d.pc || 0) + (d.gaming || 0);
    }
    const socialJetlag = (wdN > 0 && weN > 0) ? Math.round(Math.abs(weIn / weN - wdIn / wdN)) : 0;
    const prodRatio = leisure > 0 ? (prod / leisure).toFixed(2) : "—";
    const noSpendDays = yearDays.filter((d) => !d.outflow || d.outflow === 0).length;
    return { savingsRate, burnRate, socialJetlag, prodRatio, noSpendDays };
  }, [yearDays]);

  const issues = useMemo(() => {
    const list: { date: string; reasons: string[] }[] = [];
    for (const d of yearDays) {
      const r: string[] = [];
      if (d.sleep === null || d.sleep <= 0) r.push("Missing sleep");
      else if (d.sleep < 120 || d.sleep > 900) r.push(`Unusual sleep (${d.sleep}m)`);
      if (d.mobile === null) r.push("Missing mobile time");
      if (d.pc === null) r.push("Missing PC time");
      if (r.length > 0) list.push({ date: d.date, reasons: r });
    }
    return list;
  }, [yearDays]);

  const { monthly, kpis, timePie, appsPie, spendByCatPie, earnBySourcePie } = useMemo(() => {
    const buckets = Array.from({ length: 12 }, (_, i) => ({
      mIdx: i, month: MONTHS[i], n: 0,
      sleepSum: 0, sleepN: 0, sleepInSum: 0, sleepInN: 0, sleepOutSum: 0, sleepOutN: 0,
      inflow: 0, outflow: 0, outsideSum: 0, workSum: 0,
      mobileSum: 0, mobileN: 0, pcSum: 0, pcN: 0, gamingSum: 0,
    }));
    let totalSleep = 0, sleepN = 0, totalIn = 0, totalOut = 0, totalGaming = 0;
    let totalWork = 0, totalOutside = 0, totalMobile = 0, totalPc = 0;
    const appCounts = new Map<string, number>();

    for (const d of yearDays) {
      const mIdx = Number(d.date.slice(5, 7)) - 1;
      const b = buckets[mIdx];
      if (!b) continue;
      b.n++;
      if (d.sleep && d.sleep > 0) { b.sleepSum += d.sleep; b.sleepN++; totalSleep += d.sleep; sleepN++; }
      if (d.sleepIn !== null) { b.sleepInSum += d.sleepIn; b.sleepInN++; }
      if (d.sleepOut !== null) { b.sleepOutSum += d.sleepOut; b.sleepOutN++; }
      if (d.inflow) { b.inflow += d.inflow; totalIn += d.inflow; }
      if (d.outflow) { b.outflow += d.outflow; totalOut += d.outflow; }
      if (d.outside) { b.outsideSum += d.outside; totalOutside += d.outside; }
      if (d.work) { b.workSum += d.work; totalWork += d.work; }
      if (d.mobile && d.mobile > 0) { b.mobileSum += d.mobile; b.mobileN++; totalMobile += d.mobile; }
      if (d.pc && d.pc > 0) { b.pcSum += d.pc; b.pcN++; totalPc += d.pc; }
      if (d.gaming) { b.gamingSum += d.gaming; totalGaming += d.gaming; }
      if (d.topApp) appCounts.set(d.topApp, (appCounts.get(d.topApp) || 0) + 1);
    }

    let runningNet = 0;
    const monthlyRows = buckets.map((b) => {
      runningNet += b.inflow - b.outflow;
      const avg = (sum: number, cnt: number) => (cnt > 0 ? Math.round(sum / cnt) : 0);
      return {
        mIdx: b.mIdx, month: b.month, days: b.n,
        sleep: avg(b.sleepSum, b.sleepN), sleepIn: avg(b.sleepInSum, b.sleepInN), sleepOut: avg(b.sleepOutSum, b.sleepOutN),
        inflow: Math.round(b.inflow), outflow: Math.round(b.outflow), runningNet: Math.round(runningNet),
        outside: Math.round(b.outsideSum), work: Math.round(b.workSum),
        mobile: avg(b.mobileSum, b.mobileN), pc: avg(b.pcSum, b.pcN), gaming: Math.round(b.gamingSum),
      };
    });

    const spendCat = new Map<string, number>();
    const earnSrc = new Map<string, number>();
    for (const t of yearTransactions) {
      if (t.type === "spending") spendCat.set(t.category, (spendCat.get(t.category) || 0) + t.amount);
      else earnSrc.set(t.source, (earnSrc.get(t.source) || 0) + t.amount);
    }

    return {
      monthly: monthlyRows,
      kpis: { avgSleep: sleepN ? Math.round(totalSleep / sleepN) : 0, totalIn, totalOut, net: totalIn - totalOut, totalGaming },
      timePie: [
        { name: "Sleep", value: Math.round(totalSleep / 60) },
        { name: "Work", value: Math.round(totalWork / 60) },
        { name: "Outside", value: Math.round(totalOutside / 60) },
        { name: "Mobile", value: Math.round(totalMobile / 60) },
        { name: "PC", value: Math.round(totalPc / 60) },
        { name: "Gaming", value: Math.round(totalGaming / 60) },
      ].filter((x) => x.value > 0),
      appsPie: [...appCounts.entries()].sort((a, b) => b[1] - a[1]).slice(0, 6).map(([name, value]) => ({ name, value })),
      spendByCatPie: [...spendCat.entries()].map(([name, value]) => ({ name, value })),
      earnBySourcePie: [...earnSrc.entries()].map(([name, value]) => ({ name, value })),
    };
  }, [yearDays, yearTransactions]);

  const fmtMinFromMidnight = (mins: number | null) => {
    if (mins === null || Number.isNaN(mins)) return "—";
    const norm = ((Math.round(mins) % 1440) + 1440) % 1440;
    const h24 = Math.floor(norm / 60);
    const m = norm % 60;
    const ampm = h24 >= 12 ? "PM" : "AM";
    const h12 = h24 % 12 === 0 ? 12 : h24 % 12;
    return `${h12}:${String(m).padStart(2, "0")} ${ampm}`;
  };

  const annualBreakdown = useMemo(() => {
    const FULL_MONTHS = [
      "January", "February", "March", "April", "May", "June",
      "July", "August", "September", "October", "November", "December",
    ];
    const buckets = Array.from({ length: 12 }, (_, i) => ({
      month: FULL_MONTHS[i],
      short: MONTHS[i],
      days: 0,
      sleep: 0,
      outside: 0,
      work: 0,
      mobile: 0,
      pc: 0,
      unaccounted: 0,
      shower: 0,
      defecate: 0,
      cuomo: 0,
      alcohol: 0,
      inflow: 0,
      outflow: 0,
      gaming: 0,
      sleepInSum: 0,
      sleepInN: 0,
      sleepOutSum: 0,
      sleepOutN: 0,
    }));

    let allSleepInSum = 0, allSleepInN = 0;
    let allSleepOutSum = 0, allSleepOutN = 0;

    for (const d of yearDays) {
      const mIdx = Number(d.date.slice(5, 7)) - 1;
      const b = buckets[mIdx];
      if (!b) continue;
      const hasAnyTime = d.sleep !== null || d.outside !== null || d.work !== null || d.mobile !== null || d.pc !== null;
      if (hasAnyTime) b.days += 1;
      b.sleep += d.sleep || 0;
      b.outside += d.outside || 0;
      b.work += d.work || 0;
      b.mobile += d.mobile || 0;
      b.pc += d.pc || 0;
      b.shower += d.shower || 0;
      b.defecate += d.defecate || 0;
      b.cuomo += d.cuomo || 0;
      b.alcohol += d.alcohol || 0;
      b.inflow += d.inflow || 0;
      b.outflow += d.outflow || 0;
      b.gaming += d.gaming || 0;
      if (d.sleepIn !== null) {
        b.sleepInSum += d.sleepIn;
        b.sleepInN += 1;
        allSleepInSum += d.sleepIn;
        allSleepInN += 1;
      }
      if (d.sleepOut !== null) {
        b.sleepOutSum += d.sleepOut;
        b.sleepOutN += 1;
        allSleepOutSum += d.sleepOut;
        allSleepOutN += 1;
      }
    }

    const rows = buckets.map((b) => {
      const tracked = b.sleep + b.outside + b.work + b.mobile + b.pc;
      const totalMins = b.days * 1440;
      const unaccounted = Math.max(0, totalMins - tracked);
      const denom = totalMins > 0 ? totalMins : tracked;
      const pct = (v: number) => (denom > 0 ? ((v / denom) * 100).toFixed(1) : "0.0");
      return {
        month: b.month,
        short: b.short,
        sleep: Math.round(b.sleep),
        outside: Math.round(b.outside),
        work: Math.round(b.work),
        mobile: Math.round(b.mobile),
        pc: Math.round(b.pc),
        unaccounted: Math.round(unaccounted),
        shower: Number(b.shower.toFixed(2)),
        defecate: Number(b.defecate.toFixed(2)),
        cuomo: Number(b.cuomo.toFixed(2)),
        alcohol: Number(b.alcohol.toFixed(2)),
        inflow: Math.round(b.inflow),
        outflow: Math.round(b.outflow),
        gaming: Math.round(b.gaming),
        sleepIn: b.sleepInN > 0 ? Math.round(b.sleepInSum / b.sleepInN) : null,
        sleepOut: b.sleepOutN > 0 ? Math.round(b.sleepOutSum / b.sleepOutN) : null,
        sleepPct: pct(b.sleep),
        outsidePct: pct(b.outside),
        workPct: pct(b.work),
        mobilePct: pct(b.mobile),
        pcPct: pct(b.pc),
        combinedScreenPct: pct(b.mobile + b.pc),
      };
    });

    const sum = (fn: (r: typeof rows[number]) => number) => rows.reduce((a, r) => a + fn(r), 0);
    const totalSleep = sum((r) => r.sleep);
    const totalOutside = sum((r) => r.outside);
    const totalWork = sum((r) => r.work);
    const totalMobile = sum((r) => r.mobile);
    const totalPc = sum((r) => r.pc);
    const totalUnaccounted = sum((r) => r.unaccounted);
    const totalShower = sum((r) => r.shower);
    const totalDefecate = sum((r) => r.defecate);
    const totalCuomo = sum((r) => r.cuomo);
    const totalAlcohol = sum((r) => r.alcohol);
    const totalInflow = sum((r) => r.inflow);
    const totalOutflow = sum((r) => r.outflow);
    const totalGaming = sum((r) => r.gaming);

    const activeMonths = rows.filter((r) => r.inflow > 0 || r.outflow > 0 || r.gaming > 0 || r.sleep > 0).length || 12;

    return {
      rows,
      totals: {
        sleep: totalSleep,
        outside: totalOutside,
        work: totalWork,
        mobile: totalMobile,
        pc: totalPc,
        unaccounted: totalUnaccounted,
        shower: totalShower,
        defecate: totalDefecate,
        cuomo: totalCuomo,
        alcohol: totalAlcohol,
        inflow: totalInflow,
        outflow: totalOutflow,
        gaming: totalGaming,
        inflowAvg: Math.round(totalInflow / activeMonths),
        outflowAvg: Math.round(totalOutflow / activeMonths),
        gamingAvg: (totalGaming / activeMonths).toFixed(1),
        avgSleepIn: allSleepInN > 0 ? Math.round(allSleepInSum / allSleepInN) : null,
        avgSleepOut: allSleepOutN > 0 ? Math.round(allSleepOutSum / allSleepOutN) : null,
      },
      timeSharePie: [
        { name: "Sleep", value: totalSleep, color: "#3b82f6" },
        { name: "Outside Time", value: totalOutside, color: "#ef4444" },
        { name: "School/Work", value: totalWork, color: "#f59e0b" },
        { name: "Mobile Screen Time", value: totalMobile, color: "#10b981" },
        { name: "PC Screen Time", value: totalPc, color: "#f97316" },
        { name: "Unaccounted", value: totalUnaccounted, color: "#06b6d4" },
      ].filter((x) => x.value > 0),
      inflowPie: rows.filter((r) => r.inflow > 0).map((r) => ({ name: r.month, value: r.inflow })),
      outflowPie: rows.filter((r) => r.outflow > 0).map((r) => ({ name: r.month, value: r.outflow })),
      gamingPie: rows.filter((r) => r.gaming > 0).map((r) => ({ name: r.month, value: r.gaming })),
    };
  }, [yearDays]);

  const monthDays = useMemo(() => {
    const mm = String(selectedMonthIdx + 1).padStart(2, "0");
    return yearDays.filter((d) => d.date.slice(5, 7) === mm).map((d) => ({ ...d, dayNum: d.date.slice(8, 10) }));
  }, [yearDays, selectedMonthIdx]);

  const fullYearHeatmap = useMemo(() => {
    const map = new Map(yearDays.map((d) => [d.date, d]));
    const yr = Number(selectedYear);
    const isLeap = (yr % 4 === 0 && yr % 100 !== 0) || yr % 400 === 0;
    const total = isLeap ? 366 : 365;
    const out: DayLog[] = [];
    for (let i = 0; i < total; i++) {
      const dt = new Date(yr, 0, 1 + i);
      const iso = `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, "0")}-${String(dt.getDate()).padStart(2, "0")}`;
      out.push(map.get(iso) || emptyDay(iso));
    }
    return out;
  }, [yearDays, selectedYear]);

  const heatMax = useMemo(() => {
    let m = 1;
    for (const d of yearDays) { const v = Number(d[heatMetric] || 0); if (v > m) m = v; }
    return m;
  }, [yearDays, heatMetric]);

  const getHeatColor = (d: DayLog) => {
    const v = Number(d[heatMetric] || 0);
    if (v <= 0) return theme === "light" ? "#e4e4e7" : "#27272a";
    const r = Math.min(1, v / heatMax);
    if (heatMetric === "outflow" || heatMetric === "alcohol") {
      if (r < 0.16) return "#fee2e2";
      if (r < 0.33) return "#fecaca";
      if (r < 0.5) return "#fca5a5";
      if (r < 0.66) return "#f87171";
      if (r < 0.83) return "#ef4444";
      return "#991b1b";
    }
    if (heatMetric === "gaming") {
      if (r < 0.16) return "#ffedd5";
      if (r < 0.33) return "#fed7aa";
      if (r < 0.5) return "#fdba74";
      if (r < 0.66) return "#fb923c";
      if (r < 0.83) return "#f97316";
      return "#9a3412";
    }
    if (r < 0.16) return "#d1fae5";
    if (r < 0.33) return "#a7f3d0";
    if (r < 0.5) return "#6ee7b7";
    if (r < 0.66) return "#34d399";
    if (r < 0.83) return "#10b981";
    return "#065f46";
  };

  const handleFile = async (file: File) => {
    setImportError("");
    try {
      const res = await parseTrackerFile(file);
      if (res.days.length === 0) { setImportError("No daily log rows found."); return; }
      if (res.mode === "replace") {
        setDaysData(res.days);
      } else {
        setDaysData((prev) => {
          const map = new Map(prev.map((d) => [d.date, { ...d }]));
          for (const inc of res.days) {
            const cur = map.get(inc.date) || emptyDay(inc.date);
            if (res.mode === "merge-sleep") {
              cur.sleep = inc.sleep;
              cur.sleepIn = inc.sleepIn;
              cur.sleepOut = inc.sleepOut;
            } else if (res.mode === "merge-aw") {
              cur.pc = (cur.pc || 0) + (inc.pc || 0);
              cur.gaming = (cur.gaming || 0) + (inc.gaming || 0);
              if (!cur.topApp && inc.topApp) cur.topApp = inc.topApp;
            }
            map.set(inc.date, cur);
          }
          return Array.from(map.values()).sort((a, b) => a.date.localeCompare(b.date));
        });
      }
      setSaveMsg(`Imported ${res.days.length} days from ${file.name}`);
      if (supabase && session) {
        const uid = session.user.id;
        const rows = res.days.map((d) => ({
          user_id: uid,
          log_date: d.date,
          sleep_mins: d.sleep,
          sleep_in_min: d.sleepIn,
          sleep_out_min: d.sleepOut,
          weight_kg: d.weight,
          inflow: d.inflow || 0,
          outflow: d.outflow || 0,
          outside_mins: d.outside,
          work_mins: d.work,
          mobile_mins: d.mobile,
          pc_mins: d.pc,
          gaming_mins: d.gaming,
          shower: d.shower || 0,
          defecate: d.defecate || 0,
          cuomo: d.cuomo || 0,
          alcohol: d.alcohol || 0,
          shed: d.shed || 0,
          steps: d.steps || 0,
          app_minutes: d.appMinutes || {},
          top_apps: d.topApps && d.topApps.length > 0 ? d.topApps : (d.topApp ? [d.topApp] : []),
          highlight: d.highlight || "",
          updated_at: new Date().toISOString(),
        }));
        for (let i = 0; i < rows.length; i += 100) {
          await supabase.from("daily_life_tracker-daily_logs").upsert(rows.slice(i, i + 100), { onConflict: "user_id,log_date" });
        }
        setSaveMsg(`Imported & synced ${res.days.length} days to Supabase`);
      }
      setSelectedDay(null);
    } catch (err) {
      setImportError(err instanceof Error ? err.message : "Failed to parse file.");
    }
  };

  const exportXlsx = () => {
    const ws = XLSX.utils.json_to_sheet(daysData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Daily Logs");
    XLSX.writeFile(wb, "2026-daily-life-tracker-edited.xlsx");
  };

  const resetToZero = async () => {
    if (resetConfirmText !== "Delete Daily Life Tracker") return;
    setDaysData([]);
    setTransactions([]);
    setAccounts({});
    setProperties([]);
    setLoans([]);
    setBudgets({});
    setWatchList([]);
    setPreds([]);
    setTemplates([]);
    setSelectedDay(null);
    setDraft(emptyDay(activeDate));
    if (supabase && session) {
      const uid = session.user.id;
      await Promise.all([
        supabase.from("daily_life_tracker-daily_logs").delete().eq("user_id", uid),
        supabase.from("daily_life_tracker-transactions").delete().eq("user_id", uid),
        supabase.from("daily_life_tracker-media_items").delete().eq("user_id", uid),
        supabase.from("daily_life_tracker-predictions").delete().eq("user_id", uid),
        supabase.from("daily_life_tracker-properties").delete().eq("user_id", uid),
        supabase.from("daily_life_tracker-loans").delete().eq("user_id", uid),
        supabase.from("daily_life_tracker-budgets").delete().eq("user_id", uid),
        supabase.from("daily_life_tracker-user_state").delete().eq("user_id", uid),
      ]);
    }
    setSaveMsg("All data reset to zero.");
    setResetConfirmText("");
    setResetModalOpen(false);
  };

  const gridStroke = theme === "light" ? "#e4e4e7" : "#27272a";
  const axisStroke = theme === "light" ? "#71717a" : "#a1a1aa";
  const tooltipStyle = {
    background: theme === "light" ? "#ffffff" : "#18181b",
    border: `1px solid ${gridStroke}`,
    borderRadius: 12,
    color: theme === "light" ? "#09090b" : "#fafafa",
  };

  const activeBarMeta = METRICS.find((m) => m.key === barMetric) || METRICS[0];
  const activeDailyMeta = METRICS.find((m) => m.key === dailyMetric) || METRICS[0];

  const numInput = (label: string, key: keyof DayLog, step = "1") => (
    <label className="field">
      <span>{label}</span>
      <input
        type="number"
        step={step}
        value={(draft[key] as number | null) ?? ""}
        onChange={(e) => setDraft({ ...draft, [key]: e.target.value === "" ? null : Number(e.target.value) })}
      />
    </label>
  );

  const counterBox = (label: string, key: "shower" | "defecate" | "cuomo" | "alcohol" | "shed") => {
    const val = Number(draft[key] || 0);
    return (
      <div className="counter-box">
        <span>{label}</span>
        <div className="counter-row">
          <button type="button" className="step-btn" onClick={() => setDraft({ ...draft, [key]: Math.max(0, val - 1) })}>−</button>
          <strong>{val}</strong>
          <button type="button" className="step-btn" onClick={() => setDraft({ ...draft, [key]: val + 1 })}>+</button>
        </div>
      </div>
    );
  };

  const addWatchItem = (e?: React.FormEvent) => {
    e?.preventDefault();
    if (!watchTitle.trim()) return;
    const item: WatchItem = {
      id: "w" + Date.now(),
      title: watchTitle.trim(),
      type: watchType,
      status: "To Watch",
    };
    setWatchList((p) => [item, ...p]);
    setWatchTitle("");
  };

  const filteredWatch = watchList.filter((w) => {
    if (!watchSearch.trim()) return true;
    const q = watchSearch.toLowerCase();
    return w.title.toLowerCase().includes(q) || w.type.toLowerCase().includes(q) || w.status.toLowerCase().includes(q);
  });

  const addPredItem = (e?: React.FormEvent) => {
    e?.preventDefault();
    if (!predText.trim()) return;
    setPreds((p) => [...p, { id: "p" + Date.now(), text: predText.trim(), status: "..." }]);
    setPredText("");
  };

  const filteredPreds = preds.filter((pr) => {
    if (!predSearch.trim()) return true;
    const q = predSearch.toLowerCase();
    return pr.text.toLowerCase().includes(q) || pr.status.toLowerCase().includes(q);
  });

  const handleSignIn = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!supabase) return;
    setAuthError("");
    const { error } = await supabase.auth.signInWithPassword({
      email: authEmail.trim(),
      password: authPassword,
    });
    if (error) setAuthError(error.message);
  };

  if (supabase && authLoading) {
    return <div className="container"><p className="sub">Checking session...</p></div>;
  }

  if (supabase && !session) {
    return (
      <div
        className="modal-backdrop"
        style={{
          background:
            "radial-gradient(circle at 20% 20%, rgba(16, 185, 129, 0.14), transparent 45%), radial-gradient(circle at 80% 80%, rgba(59, 130, 246, 0.14), transparent 45%), var(--bg)",
        }}
      >
        <form className="modal" onSubmit={handleSignIn} style={{ maxWidth: 400, padding: 28 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 18 }}>
            <div className="brand">
              <span className="brand-dot" />
              <span className="brand-name">Brian Balut - Life Tracker</span>
            </div>
            <button type="button" className="btn-ghost" onClick={() => setTheme(theme === "light" ? "dark" : "light")}>
              {theme === "light" ? Icon.moon : Icon.sun}
            </button>
          </div>
          <h2 style={{ fontSize: "1.35rem", marginBottom: 4 }}>Welcome back</h2>
          <p className="sub" style={{ marginBottom: 20 }}>Sign in to access your personal tracker.</p>
          {authError && <div className="alert-error">{authError}</div>}
          <div className="page-stack" style={{ gap: 14 }}>
            <label className="field">
              <span>Email</span>
              <input type="email" required value={authEmail} onChange={(e) => setAuthEmail(e.target.value)} placeholder="you@example.com" autoFocus />
            </label>
            <label className="field">
              <span>Password</span>
              <input type="password" required value={authPassword} onChange={(e) => setAuthPassword(e.target.value)} placeholder="••••••••" />
            </label>
            <button type="submit" className="btn-primary full" style={{ padding: "11px 14px", marginTop: 4 }}>
              Sign In
            </button>
          </div>
        </form>
      </div>
    );
  }

  return (
    <div className="app">
      <header className="topbar">
        <div className="topbar-inner">
          <div className="brand">
            <span className="brand-dot" />
            <span className="brand-name">Brian Balut - Life Tracker</span>
            <select
              className="brand-year"
              value={selectedYear}
              onChange={(e) => {
                const yr = e.target.value;
                setSelectedYear(yr);
                setActiveDate((prev) => `${yr}${prev.slice(4)}`);
              }}
              aria-label="Select year"
              style={{ border: "1px solid var(--border)", cursor: "pointer", fontWeight: 600 }}
            >
              {availableYears.map((yr) => (
                <option key={yr} value={yr}>{yr}</option>
              ))}
            </select>
          </div>

          <nav className="top-nav">
            <button className={`top-tab ${tab === "today" ? "active" : ""}`} onClick={() => setTab("today")}>{Icon.cal} Today</button>
            <button className={`top-tab ${tab === "money" ? "active" : ""}`} onClick={() => setTab("money")}>{Icon.wallet} Money</button>
            <button className={`top-tab ${tab === "analytics" ? "active" : ""}`} onClick={() => setTab("analytics")}>{Icon.chart} Analytics</button>
            <button className={`top-tab ${tab === "lists" ? "active" : ""}`} onClick={() => setTab("lists")}>{Icon.check} Lists</button>
            <button className={`top-tab ${tab === "settings" ? "active" : ""}`} onClick={() => setTab("settings")}>
              <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/></svg>
              Settings
            </button>
          </nav>

          <div className="top-actions">
            <input ref={fileInputRef} type="file" accept=".xlsx,.xls,.json,.db" hidden onChange={(e) => { const f = e.target.files?.[0]; if (f) handleFile(f); }} />
            <button className="btn-ghost icon-btn" onClick={() => fileInputRef.current?.click()}>{Icon.upload} Import</button>
            <button className="btn-ghost icon-btn" onClick={exportXlsx}>{Icon.download} Export</button>
            <button className="btn-ghost icon-btn" style={{ color: "var(--red)" }} onClick={() => { setResetConfirmText(""); setResetModalOpen(true); }}>Reset</button>
            <button className="btn-outline icon-btn" onClick={() => setTheme(theme === "light" ? "dark" : "light")}>
              {theme === "light" ? Icon.moon : Icon.sun}
            </button>
            {supabase && session && (
              <button className="btn-ghost" onClick={() => supabase?.auth.signOut()}>Sign Out</button>
            )}
          </div>
        </div>
      </header>

      <main className="container">
        {importError && <div className="alert-error">{importError}</div>}
        {saveMsg && <div className="toast" style={{ marginBottom: 14 }}>{saveMsg}</div>}

        {/* TODAY (APPLE HEALTH BENTO) */}
        {tab === "today" && (
          <div className="page-stack">
            <div className="page-header">
              <div>
                <h1 style={{ fontSize: "1.9rem", lineHeight: 1.15 }}>{formatBigDay(activeDate)}</h1>
                <p className="sub">Daily check-in, manual totals, and quick line items.</p>
              </div>
              <div className="date-bar">
                <button className="btn-outline" onClick={() => setActiveDate(shiftDate(activeDate, -1))} title="Previous day (←)">‹</button>
                <input type="date" value={activeDate} onChange={(e) => setActiveDate(e.target.value)} />
                <button className="btn-outline" onClick={() => setActiveDate(shiftDate(activeDate, 1))} title="Next day (→)">›</button>
                <button className="btn-ghost" onClick={() => {
                  const todayIso = new Date().toISOString().slice(0, 10);
                  setSelectedYear(todayIso.slice(0, 4));
                  setActiveDate(todayIso);
                }}>Today</button>
                <button className="btn-primary" onClick={saveDraft} title="Ctrl+S">Save Day</button>
              </div>
            </div>
            <div className="chip-group" aria-label="Quick jump to month">
              {MONTHS.map((m, i) => {
                const mm = String(i + 1).padStart(2, "0");
                const isActive = activeDate.startsWith(`${selectedYear}-${mm}`);
                return (
                  <button
                    key={m}
                    type="button"
                    className={`chip ${isActive ? "active" : ""}`}
                    onClick={() => setActiveDate(`${selectedYear}-${mm}-01`)}
                  >
                    {m}
                  </button>
                );
              })}
            </div>

            {/* ActivityWatch-style Mini Bar Scrubber */}
            <section className="card scrubber-card">
              <div className="scrubber-head">
                <div className="date-bar">
                  <button className="btn-outline" onClick={() => setActiveDate(shiftDate(activeDate, scrubberRange === "day" ? -1 : scrubberRange === "week" ? -7 : -28))}>‹</button>
                  <div className="seg-control">
                    <button className={`seg-btn ${scrubberRange === "day" ? "active" : ""}`} onClick={() => setScrubberRange("day")}>Day</button>
                    <button className={`seg-btn ${scrubberRange === "week" ? "active" : ""}`} onClick={() => setScrubberRange("week")}>Week</button>
                    <button className={`seg-btn ${scrubberRange === "month" ? "active" : ""}`} onClick={() => setScrubberRange("month")}>Month</button>
                  </div>
                  <button className="btn-outline" onClick={() => setActiveDate(shiftDate(activeDate, scrubberRange === "day" ? 1 : scrubberRange === "week" ? 7 : 28))}>›</button>
                </div>
                <div className="chip-group">
                  {(["sleep", "work", "mobile", "pc", "gaming", "outflow"] as MetricKey[]).map((mk) => (
                    <button key={mk} type="button" className={`chip ${scrubberMetric === mk ? "active" : ""}`} onClick={() => setScrubberMetric(mk)}>
                      {METRICS.find((m) => m.key === mk)?.short}
                    </button>
                  ))}
                </div>
              </div>
              <div className="scrubber-bars" role="list">
                {scrubberDays.map((d) => {
                  const val = Number(d[scrubberMetric] || 0);
                  const pct = val > 0 ? Math.max(10, Math.round((val / scrubberMax) * 100)) : 6;
                  const isSel = d.date === activeDate;
                  return (
                    <button
                      key={d.date}
                      type="button"
                      className={`scrubber-bar-btn ${isSel ? "active" : ""}`}
                      onClick={() => setActiveDate(d.date)}
                      title={`${d.date}: ${val}`}
                    >
                      <span className="scrubber-bar" style={{ height: `${pct}%` }} />
                    </button>
                  );
                })}
              </div>
            </section>

            {/* Day / Week / Month Overview */}
            <section className="card">
              <div className="card-head">
                <h3>{scrubberRange === "day" ? `Daily Overview (${activeDate})` : scrubberRange === "week" ? `Weekly Overview (7 days ending ${activeDate})` : `Monthly Overview (28 days ending ${activeDate})`}</h3>
              </div>
              <div className="bento-4">
                <div className="vital-tile vt-green">
                  <span>Avg Sleep</span>
                  <strong>{weeklyOverview.avgSleep}m</strong>
                  <small className="sub">{weeklyOverview.dSleep >= 0 ? "+" : ""}{weeklyOverview.dSleep}m vs prev wk</small>
                </div>
                <div className="vital-tile vt-pink">
                  <span>Work + Outside</span>
                  <strong>{fmtHours(weeklyOverview.work + weeklyOverview.outside)}</strong>
                  <small className="sub">{weeklyOverview.dWorkOut >= 0 ? "+" : ""}{fmtHours(weeklyOverview.dWorkOut)} vs prev wk</small>
                </div>
                <div className="vital-tile vt-cyan">
                  <span>Mobile + PC</span>
                  <strong>{fmtHours(weeklyOverview.mobile + weeklyOverview.pc)}</strong>
                  <small className="sub">{weeklyOverview.dScreen >= 0 ? "+" : ""}{fmtHours(weeklyOverview.dScreen)} vs prev wk</small>
                </div>
                <div className="vital-tile vt-amber">
                  <span>Net Cashflow</span>
                  <strong>{fmtPhp(weeklyOverview.inflow - weeklyOverview.outflow)}</strong>
                  <small className="sub">{weeklyOverview.dNet >= 0 ? "+" : ""}{fmtPhp(weeklyOverview.dNet)} vs prev wk</small>
                </div>
              </div>
            </section>

            {/* Apple Watch Activity Rings + Vital Stats */}
            <section className="card rings-banner">
              <div className="rings-wrap">
                <svg width="136" height="136" viewBox="0 0 140 140">
                  <circle cx="70" cy="70" r="56" fill="none" stroke="rgba(245, 158, 11, 0.18)" strokeWidth="12" />
                  <circle cx="70" cy="70" r="56" fill="none" stroke="#f59e0b" strokeWidth="12" strokeLinecap="round"
                    strokeDasharray={2 * Math.PI * 56} strokeDashoffset={2 * Math.PI * 56 * (1 - watchStats.activePct / 100)}
                    transform="rotate(-90 70 70)" />
                  <circle cx="70" cy="70" r="41" fill="none" stroke="rgba(16, 185, 129, 0.18)" strokeWidth="12" />
                  <circle cx="70" cy="70" r="41" fill="none" stroke="#00e676" strokeWidth="12" strokeLinecap="round"
                    strokeDasharray={2 * Math.PI * 41} strokeDashoffset={2 * Math.PI * 41 * (1 - watchStats.sleepPct / 100)}
                    transform="rotate(-90 70 70)" />
                  <circle cx="70" cy="70" r="26" fill="none" stroke="rgba(59, 130, 246, 0.18)" strokeWidth="12" />
                  <circle cx="70" cy="70" r="26" fill="none" stroke="#00b4ff" strokeWidth="12" strokeLinecap="round"
                    strokeDasharray={2 * Math.PI * 26} strokeDashoffset={2 * Math.PI * 26 * (1 - watchStats.screenPct / 100)}
                    transform="rotate(-90 70 70)" />
                </svg>
                <div className="rings-legend">
                  <div><span className="dot-pink" /> <b>Active</b> · {watchStats.activePct}%</div>
                  <div><span className="dot-green" /> <b>Sleep</b> · {watchStats.sleepPct}%</div>
                  <div><span className="dot-cyan" /> <b>Screen Load</b> · {watchStats.screenPct}%</div>
                  <div><span className="dot-idle" /> <b>Idle / Free</b> · {fmtHours(watchStats.idleMins)} ({watchStats.idlePct}%)</div>
                </div>
              </div>

              <div className="vital-stats-grid" style={{ width: "100%" }}>
                <div className="vital-tile vt-pink"><span>7-Day Avg Sleep</span><strong>{watchStats.avgSleep7}m</strong></div>
                <div className="vital-tile vt-cyan"><span>Outside Today</span><strong>{draft.outside || 0}m</strong></div>
                <div className="vital-tile vt-amber"><span>Gaming Today</span><strong>{draft.gaming || 0}m</strong></div>
              </div>
            </section>

            <div className="bento-4" style={{ alignItems: "stretch" }}>
              <section className="card hero-mint" style={{ display: "flex", flexDirection: "column" }}>
                <div className="card-head" style={{ marginBottom: 4 }}>
                  <div className="hero-tag">Sleep & Body</div>
                  <button className="btn-ghost" title="View Sleep & Body Chart" onClick={() => setCardChartModal("sleep")} style={{ display: "inline-flex", alignItems: "center", padding: 6 }}>
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 3v18h18"/><path d="M18 17V9"/><path d="M13 17V5"/><path d="M8 17v-3"/></svg>
                  </button>
                </div>
                <div className="hero-num">{draft.sleep ? fmtHours(draft.sleep) : "—"}</div>
                <div className="grid-2-tight">
                  {numInput("Sleep (min)", "sleep")}
                  {numInput("Weight (kg)", "weight", "0.1")}
                  {numInput("Steps", "steps")}
                  {numInput("Sleep In (min)", "sleepIn")}
                  {numInput("Sleep Out (min)", "sleepOut")}
                </div>
              </section>

              <section className="card hero-blue" style={{ display: "flex", flexDirection: "column" }}>
                <div className="card-head" style={{ marginBottom: 4 }}>
                  <div className="hero-tag">Time & Screens</div>
                  <button className="btn-ghost" title="View Time & Screens Chart" onClick={() => setCardChartModal("time")} style={{ display: "inline-flex", alignItems: "center", padding: 6 }}>
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 3v18h18"/><path d="M18 17V9"/><path d="M13 17V5"/><path d="M8 17v-3"/></svg>
                  </button>
                </div>
                <div className="hero-num">{fmtHours((draft.mobile || 0) + (draft.pc || 0))}</div>
                <div className="grid-2-tight">
                  {numInput("School / Work", "work")}
                  {numInput("Outside (min)", "outside")}
                  {numInput("Mobile (min)", "mobile")}
                  {numInput("PC (min)", "pc")}
                  {numInput("Gaming (min)", "gaming")}
                </div>
              </section>

              <section className="card hero-amber" style={{ display: "flex", flexDirection: "column" }}>
                <div className="card-head" style={{ marginBottom: 4 }}>
                  <div className="hero-tag">Daily Money</div>
                  <button className="btn-ghost" title="View Daily Money Chart" onClick={() => setCardChartModal("money")} style={{ display: "inline-flex", alignItems: "center", padding: 6 }}>
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 3v18h18"/><path d="M18 17V9"/><path d="M13 17V5"/><path d="M8 17v-3"/></svg>
                  </button>
                </div>
                <div className="hero-num">{fmtPhp((draft.inflow || 0) - (draft.outflow || 0))}</div>
                <div className="grid-2-tight">
                  {numInput("Manual Inflow (₱)", "inflow", "0.01")}
                  {numInput("Manual Outflow (₱)", "outflow", "0.01")}
                </div>
              </section>

              <section className="card hero-pink" style={{ display: "flex", flexDirection: "column" }}>
                <div className="card-head" style={{ marginBottom: 4 }}>
                  <div className="hero-tag">Habits</div>
                  <button className="btn-ghost" title="View Habits Chart" onClick={() => setCardChartModal("habits")} style={{ display: "inline-flex", alignItems: "center", padding: 6 }}>
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 3v18h18"/><path d="M18 17V9"/><path d="M13 17V5"/><path d="M8 17v-3"/></svg>
                  </button>
                </div>
                <div className="counter-grid" style={{ marginTop: 8 }}>
                  {counterBox("Shower", "shower")}
                  {counterBox("Defecate", "defecate")}
                  {counterBox("Cuomo", "cuomo")}
                  {counterBox("Alcohol", "alcohol")}
                  {counterBox("Shed", "shed")}
                </div>
              </section>
            </div>

            {cardChartModal && (() => {
              const slice = yearDays.slice(-modalRange);
              const avg = (fn: (d: DayLog) => number | null) => {
                const vals = slice.map(fn).filter((v): v is number => v !== null && v > 0);
                return vals.length ? Math.round(vals.reduce((a, b) => a + b, 0) / vals.length) : 0;
              };
              const sum = (fn: (d: DayLog) => number | null) => slice.reduce((a, d) => a + (fn(d) || 0), 0);
              return (
                <div
                  style={{
                    position: "fixed", inset: 0, background: "rgba(0,0,0,0.65)", backdropFilter: "blur(4px)", zIndex: 999,
                    display: "flex", alignItems: "center", justifyContent: "center", padding: 16,
                  }}
                  onClick={() => setCardChartModal(null)}
                >
                  <div className="card" style={{ width: "min(820px, 100%)", maxHeight: "90vh", overflowY: "auto", padding: 20 }} onClick={(e) => e.stopPropagation()}>
                    <div className="card-head" style={{ marginBottom: 12 }}>
                      <div>
                        <h3 style={{ margin: 0 }}>
                          {cardChartModal === "sleep" && "Sleep & Body"}
                          {cardChartModal === "time" && "Time & Screens"}
                          {cardChartModal === "money" && "Daily Money"}
                          {cardChartModal === "habits" && "Habits"}
                        </h3>
                        <p className="sub" style={{ margin: "2px 0 0" }}>Last {modalRange} days in {selectedYear}</p>
                      </div>
                      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                        <div className="seg-control">
                          {([14, 30, 90] as const).map((r) => (
                            <button key={r} className={`seg-btn ${modalRange === r ? "active" : ""}`} onClick={() => setModalRange(r)}>{r}D</button>
                          ))}
                        </div>
                        <button className="btn-ghost" onClick={() => setCardChartModal(null)} aria-label="Close modal" style={{ display: "inline-flex", padding: 6 }}>
                          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M18 6 6 18"/><path d="m6 6 12 12"/></svg>
                        </button>
                      </div>
                    </div>
                    <div className="bento-3" style={{ marginBottom: 14 }}>
                      {cardChartModal === "sleep" && (
                        <>
                          <div className="vital-tile vt-green"><span>Avg Sleep</span><strong>{fmtHours(avg((d) => d.sleep))}</strong></div>
                          <div className="vital-tile vt-cyan"><span>Avg Sleep In</span><strong>{fmtMinFromMidnight(avg((d) => d.sleepIn))}</strong></div>
                          <div className="vital-tile vt-pink"><span>Avg Awake</span><strong>{fmtMinFromMidnight(avg((d) => d.sleepOut))}</strong></div>
                        </>
                      )}
                      {cardChartModal === "time" && (
                        <>
                          <div className="vital-tile vt-amber"><span>Total Work</span><strong>{fmtHours(sum((d) => d.work))}</strong></div>
                          <div className="vital-tile vt-cyan"><span>Total Screen</span><strong>{fmtHours(sum((d) => (d.mobile || 0) + (d.pc || 0)))}</strong></div>
                          <div className="vital-tile vt-pink"><span>Total Outside</span><strong>{fmtHours(sum((d) => d.outside))}</strong></div>
                        </>
                      )}
                      {cardChartModal === "money" && (
                        <>
                          <div className="vital-tile vt-green"><span>Total Inflow</span><strong>{fmtPhp(sum((d) => d.inflow))}</strong></div>
                          <div className="vital-tile vt-pink"><span>Total Outflow</span><strong>{fmtPhp(sum((d) => d.outflow))}</strong></div>
                          <div className="vital-tile vt-amber"><span>Net</span><strong>{fmtPhp(sum((d) => (d.inflow || 0) - (d.outflow || 0)))}</strong></div>
                        </>
                      )}
                      {cardChartModal === "habits" && (
                        <>
                          <div className="vital-tile vt-cyan"><span>Showers</span><strong>{sum((d) => d.shower)}</strong></div>
                          <div className="vital-tile vt-amber"><span>Cuomo</span><strong>{sum((d) => d.cuomo)}</strong></div>
                          <div className="vital-tile vt-pink"><span>Alcohol</span><strong>{sum((d) => d.alcohol)}</strong></div>
                        </>
                      )}
                    </div>
                    <ResponsiveContainer width="100%" height={280}>
                      {cardChartModal === "sleep" ? (
                        <LineChart data={slice}>
                          <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                          <XAxis dataKey="date" stroke={axisStroke} tickFormatter={(d) => String(d).slice(5)} />
                          <YAxis stroke={axisStroke} />
                          <Tooltip contentStyle={tooltipStyle} />
                          <Legend />
                          <Line type="monotone" dataKey="sleep" name="Sleep (m)" stroke="#10b981" strokeWidth={2} />
                          <Line type="monotone" dataKey="sleepIn" name="Sleep In (m)" stroke="#3b82f6" strokeWidth={2} />
                          <Line type="monotone" dataKey="sleepOut" name="Awake (m)" stroke="#ef4444" strokeWidth={2} />
                        </LineChart>
                      ) : cardChartModal === "time" ? (
                        <BarChart data={slice}>
                          <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                          <XAxis dataKey="date" stroke={axisStroke} tickFormatter={(d) => String(d).slice(5)} />
                          <YAxis stroke={axisStroke} />
                          <Tooltip contentStyle={tooltipStyle} />
                          <Legend />
                          <Bar dataKey="work" stackId="t" name="Work" fill="#f59e0b" />
                          <Bar dataKey="outside" stackId="t" name="Outside" fill="#ef4444" />
                          <Bar dataKey="mobile" stackId="t" name="Mobile" fill="#10b981" />
                          <Bar dataKey="pc" stackId="t" name="PC" fill="#f97316" />
                        </BarChart>
                      ) : cardChartModal === "money" ? (
                        <BarChart data={slice}>
                          <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                          <XAxis dataKey="date" stroke={axisStroke} tickFormatter={(d) => String(d).slice(5)} />
                          <YAxis stroke={axisStroke} />
                          <Tooltip contentStyle={tooltipStyle} />
                          <Legend />
                          <Bar dataKey="inflow" name="Inflow (₱)" fill="#10b981" />
                          <Bar dataKey="outflow" name="Outflow (₱)" fill="#ef4444" />
                        </BarChart>
                      ) : (
                        <BarChart data={slice}>
                          <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                          <XAxis dataKey="date" stroke={axisStroke} tickFormatter={(d) => String(d).slice(5)} />
                          <YAxis stroke={axisStroke} />
                          <Tooltip contentStyle={tooltipStyle} />
                          <Legend />
                          <Bar dataKey="shower" stackId="h" name="Shower" fill="#3b82f6" />
                          <Bar dataKey="defecate" stackId="h" name="Defecate" fill="#ef4444" />
                          <Bar dataKey="cuomo" stackId="h" name="Cuomo" fill="#f59e0b" />
                          <Bar dataKey="alcohol" stackId="h" name="Alcohol" fill="#10b981" />
                        </BarChart>
                      )}
                    </ResponsiveContainer>
                  </div>
                </div>
              );
            })()}

            <div className="grid-2-wide">
              <section className="card">
                <h3>Top App & Highlight</h3>
                <span className="field-label">Top 3 Apps (click to select / deselect)</span>
                <div className="chip-group" style={{ marginBottom: 14 }}>
                  {APP_OPTIONS.map((app) => {
                    const selected = draft.topApps ?? (draft.topApp ? [draft.topApp] : []);
                    const isSel = selected.includes(app);
                    return (
                      <button
                        key={app}
                        type="button"
                        className={`chip ${isSel ? "active" : ""}`}
                        onClick={() => {
                          let next = isSel ? selected.filter((x) => x !== app) : [...selected, app];
                          if (next.length > 3) next = next.slice(next.length - 3);
                          setDraft({ ...draft, topApps: next, topApp: next[0] || "" });
                        }}
                      >
                        {app}
                      </button>
                    );
                  })}
                </div>
                {(draft.topApps ?? (draft.topApp ? [draft.topApp] : [])).length > 0 && (
                  <div className="grid-2-tight" style={{ marginBottom: 12 }}>
                    {(draft.topApps ?? (draft.topApp ? [draft.topApp] : [])).map((app) => (
                      <label key={app} className="field">
                        <span>{app} Minutes</span>
                        <input
                          type="number"
                          value={draft.appMinutes?.[app] ?? ""}
                          onChange={(e) => {
                            const val = e.target.value === "" ? 0 : Number(e.target.value);
                            setDraft({ ...draft, appMinutes: { ...(draft.appMinutes || {}), [app]: val } });
                          }}
                          placeholder="Minutes..."
                        />
                      </label>
                    ))}
                  </div>
                )}
                <label className="field">
                  <span>Highlights of the Day (one per line)</span>
                  <textarea rows={3} value={draft.highlight} onChange={(e) => setDraft({ ...draft, highlight: e.target.value })} placeholder="Add one or more highlights, each on a new line..." />
                </label>
              </section>

              <section className="card">
                <div className="card-head">
                  <h3>Line Items for {activeDate}</h3>
                  <button className="btn-outline" onClick={() => { setTxDraft((p) => ({ ...p, date: activeDate })); setQuickModalOpen(true); }}>+ Custom</button>
                </div>
                <div className="chip-group" style={{ marginBottom: 12 }}>
                  {templates.map((tpl) => (
                    <span key={tpl.id} className="chip" style={{ display: "inline-flex", alignItems: "center", gap: 6 }}>
                      <span onClick={() => applyTemplate(tpl)} style={{ cursor: "pointer" }}>+ {tpl.label}</span>
                      <span
                        onClick={() => setTemplates((prev) => prev.filter((x) => x.id !== tpl.id))}
                        style={{ opacity: 0.55, cursor: "pointer", fontSize: "0.7rem" }}
                        title="Remove template"
                      >✕</span>
                    </span>
                  ))}
                  <button type="button" className="chip active" onClick={() => setTplModalOpen(true)}>+ New Template</button>
                </div>
                {dayLineItems.length === 0 ? (
                  <p className="sub">No line items logged for {activeDate}. (Manual daily totals above stay untouched.)</p>
                ) : (
                  <div className="line-items-list">
                    {dayLineItems.map((t) => (
                      <div key={t.id} className="line-item-row">
                        <div>
                          <b>{t.note || t.category}</b>
                          <div className="sub">{t.category} · {t.source} → {t.destination}</div>
                        </div>
                        <span className={t.type === "earning" ? "amt-green" : "amt-red"}>
                          {t.type === "earning" ? "+" : "−"}{fmtPhp(t.amount)}
                        </span>
                      </div>
                    ))}
                  </div>
                )}
              </section>
            </div>
          </div>
        )}

        {/* MONEY & BREAKDOWN */}
        {tab === "money" && (
          <div className="page-stack">
            <div className="page-header">
              <div>
                <h1>Money, Accounts & Budgets</h1>
                <p className="sub">Source accounts tie directly to your Net Worth. Track budgets, templates, properties, and loans.</p>
              </div>
              <button className="btn-primary" onClick={() => setQuickModalOpen(true)}>+ New Transaction</button>
            </div>

            {/* Net Worth & Account Balances */}
            <section className="card">
              <div className="card-head">
                <div>
                  <h3>Net Worth: {fmtPhp(totalNetWorth)}</h3>
                  <p className="sub">Edit base balances directly or manage accounts.</p>
                </div>
                <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                  <button
                    className="btn-primary"
                    onClick={async () => {
                      await saveMoneyState("accounts", accounts, "Net Worth Accounts");
                      setNetWorthEditing(false);
                    }}
                  >
                    Save Net Worth
                  </button>
                  {!netWorthEditing ? (
                    <button className="btn-outline" onClick={() => setNetWorthEditing(true)}>Edit Balances</button>
                  ) : (
                    <>
                      <button className="btn-ghost" onClick={() => setNetWorthEditing(false)}>Done</button>
                      <button className="btn-outline" onClick={() => { setNewAccName(""); setNewAccBal(""); setAccountModalOpen(true); }}>+ Add Account</button>
                    </>
                  )}
                  <button className="btn-outline" onClick={() => setManageMoneyOpen(true)}>Manage Tags & Templates</button>
                </div>
              </div>
              <div className="bento-4">
                {accountBalances.map(([acc, bal]) => (
                  <div key={acc} className="card balance-card">
                    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                      <span className="field-label">{acc}</span>
                      {netWorthEditing && acc in accounts && (
                        <button className="btn-ghost" style={{ padding: "2px 6px", fontSize: "0.72rem" }} onClick={() => {
                          const next = { ...accounts }; delete next[acc]; setAccounts(next);
                        }}>✕</button>
                      )}
                    </div>
                    <div className="balance-num">{fmtPhp(bal)}</div>
                    {netWorthEditing && acc in accounts && (
                      <input
                        type="number"
                        className="base-bal-input"
                        value={accounts[acc]}
                        onChange={(e) => setAccounts({ ...accounts, [acc]: Number(e.target.value || 0) })}
                        title="Base balance"
                      />
                    )}
                  </div>
                ))}
              </div>
            </section>

            {/* Recurring Templates */}
            <section className="card">
              <div className="card-head">
                <h3>Quick Recurring Templates (1-Click Log for {activeDate})</h3>
                <div style={{ display: "flex", gap: 8 }}>
                  <button className="btn-outline" onClick={() => saveMoneyState("templates", templates, "Templates")}>Save Templates</button>
                  <button className="btn-primary" onClick={() => setTplModalOpen(true)}>+ New Template</button>
                </div>
              </div>
              <div className="chip-group">
                {templates.map((tpl) => (
                  <span key={tpl.id} className="chip" style={{ display: "inline-flex", alignItems: "center", gap: 6 }}>
                    <span onClick={() => applyTemplate(tpl)} style={{ cursor: "pointer" }}>{tpl.label}</span>
                    <span
                      onClick={() => setTemplates((prev) => prev.filter((x) => x.id !== tpl.id))}
                      style={{ opacity: 0.55, cursor: "pointer", fontSize: "0.7rem" }}
                      title="Remove template"
                    >✕</span>
                  </span>
                ))}
              </div>
            </section>

            {/* Spending & Earning Breakdown Pies */}
            <div className="grid-2-wide">
              <section className="card">
                <h3>Spending by Category</h3>
                <ResponsiveContainer width="100%" height={220}>
                  <PieChart>
                    <Pie data={spendByCatPie} dataKey="value" nameKey="name" cx="50%" cy="50%" innerRadius={42} outerRadius={74} paddingAngle={3}>
                      {spendByCatPie.map((_, i) => <Cell key={i} fill={PIE_COLORS[i % PIE_COLORS.length]} />)}
                    </Pie>
                    <Tooltip contentStyle={tooltipStyle} />
                    <Legend />
                  </PieChart>
                </ResponsiveContainer>
              </section>

              <section className="card">
                <h3>Earning by Source</h3>
                <ResponsiveContainer width="100%" height={220}>
                  <PieChart>
                    <Pie data={earnBySourcePie} dataKey="value" nameKey="name" cx="50%" cy="50%" innerRadius={42} outerRadius={74} paddingAngle={3}>
                      {earnBySourcePie.map((_, i) => <Cell key={i} fill={PIE_COLORS[i % PIE_COLORS.length]} />)}
                    </Pie>
                    <Tooltip contentStyle={tooltipStyle} />
                    <Legend />
                  </PieChart>
                </ResponsiveContainer>
              </section>
            </div>

            {/* Budget Tracker */}
            <section className="card">
              <div className="card-head">
                <div>
                  <h3>Budget Tracker</h3>
                  <p className="sub">Set monthly spending limits per category.</p>
                </div>
                <div style={{ display: "flex", gap: 8 }}>
                  <button type="button" className="btn-outline" onClick={() => saveMoneyState("budgets", budgets, "Budgets")}>Save Budgets</button>
                  <button type="button" className="btn-primary" onClick={() => setBudgetModalOpen(true)}>+ Set Limit</button>
                </div>
              </div>
              <div className="budget-list">
                {Object.entries(budgets).map(([cat, limit]) => {
                  const spent = yearTransactions.filter((t) => t.type === "spending" && t.category === cat).reduce((a, b) => a + b.amount, 0);
                  const pct = Math.min(100, Math.round((spent / limit) * 100));
                  return (
                    <div key={cat} className="budget-item">
                      <div className="budget-head">
                        <span>{cat}</span>
                        <span>{fmtPhp(spent)} / {fmtPhp(limit)} ({pct}%)</span>
                      </div>
                      <div className="progress-track">
                        <div className={`progress-fill ${spent > limit ? "over" : ""}`} style={{ width: `${pct}%` }} />
                      </div>
                    </div>
                  );
                })}
              </div>
            </section>

            {/* Properties (Assets) */}
            <section className="card">
              <div className="card-head">
                <div>
                  <h3>Properties & Assets ({fmtPhp(properties.reduce((a, b) => a + (b.worth || 0), 0))})</h3>
                  <p className="sub">Included in your Total Net Worth above along with unpaid loans.</p>
                </div>
                <div style={{ display: "flex", gap: 8 }}>
                  <button type="button" className="btn-outline" onClick={() => saveMoneyState("props", properties, "Properties")}>Save Properties</button>
                  <button type="button" className="btn-primary" onClick={() => setPropModalOpen(true)}>+ Add Property</button>
                </div>
              </div>
              {properties.length > 0 && (
                <div className="table-wrap">
                  <table className="data-table">
                    <thead><tr><th>Property / Asset</th><th>Date Acquired</th><th>Value Upon Acquisition</th><th>Current Worth</th><th></th></tr></thead>
                    <tbody>
                      {properties.map((pr) => (
                        <tr key={pr.id}>
                          <td><b>{pr.name}</b></td>
                          <td>{pr.acquiredDate || "—"}</td>
                          <td>{fmtPhp(pr.acquiredValue || 0)}</td>
                          <td>{fmtPhp(pr.worth)}</td>
                          <td><button className="btn-ghost" onClick={() => setProperties((p) => p.filter((x) => x.id !== pr.id))}>✕</button></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </section>

            {/* Loans (Lent To / Borrowed From) */}
            <section className="card">
              <div className="card-head">
                <div>
                  <h3>Loans (Owed to Me / I Owe)</h3>
                  <p className="sub">
                    Owed to you: <b style={{ color: "var(--accent)" }}>{fmtPhp(loans.filter((l) => !l.settled && l.direction === "lent").reduce((a, b) => a + b.amount, 0))}</b>
                    {" · "}
                    You owe: <b style={{ color: "var(--red)" }}>{fmtPhp(loans.filter((l) => !l.settled && l.direction === "borrowed").reduce((a, b) => a + b.amount, 0))}</b>
                  </p>
                </div>
                <div style={{ display: "flex", gap: 8 }}>
                  <button type="button" className="btn-outline" onClick={() => saveMoneyState("loans", loans, "Loans")}>Save Loans</button>
                  <button type="button" className="btn-primary" onClick={() => setLoanModalOpen(true)}>+ Add Loan</button>
                </div>
              </div>
              {loans.length > 0 && (
                <div className="table-wrap">
                  <table className="data-table">
                    <thead><tr><th>Date</th><th>Type</th><th>Person</th><th>Amount</th><th>Account</th><th>Note</th><th>Status</th><th></th></tr></thead>
                    <tbody>
                      {loans.map((l) => (
                        <tr key={l.id} style={{ opacity: l.settled ? 0.55 : 1 }}>
                          <td>{l.date}</td>
                          <td><span className={`tag ${l.direction === "lent" ? "tag-green" : "tag-red"}`}>{l.direction === "lent" ? "Lent To" : "Borrowed"}</span></td>
                          <td><b>{l.person}</b></td>
                          <td>{fmtPhp(l.amount)}</td>
                          <td>{l.account || "—"}</td>
                          <td>{l.note || "—"}</td>
                          <td>
                            {!l.settled && (
                              <button
                                className="btn-outline"
                                style={{ padding: "3px 8px", fontSize: "0.75rem", marginRight: 6 }}
                                onClick={() => {
                                  setLoanPayTarget(l);
                                  setLoanPayAmount(String(l.amount));
                                  setLoanPayAccount(l.account || accountOptions[0] || "Cash on Hand");
                                }}
                              >
                                {l.direction === "lent" ? "Receive" : "Pay"}
                              </button>
                            )}
                            <button
                              className={`tag ${l.settled ? "tag-green" : "tag-red"}`}
                              style={{ border: "none", cursor: "pointer" }}
                              onClick={() => setLoans((p) => p.map((x) => x.id === l.id ? { ...x, settled: !x.settled } : x))}
                            >{l.settled ? "Settled" : "Unpaid"}</button>
                          </td>
                          <td><button className="btn-ghost" onClick={() => setLoans((p) => p.filter((x) => x.id !== l.id))}>✕</button></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </section>

            {/* Customize Category, Source, Location, Mode of Payment */}
            <section className="card">
              <div className="card-head">
                <div>
                  <h3>Customize Tags</h3>
                  <p className="sub">Add or remove categories, sources, locations, and modes of payment.</p>
                </div>
                <button type="button" className="btn-outline" onClick={() => saveMoneyState("tags", tags, "Tags")}>Save Tags</button>
              </div>
              <div className="seg-control" style={{ marginBottom: 12 }}>
                {([
                  ["categories", "Category"],
                  ["sources", "Source"],
                  ["destinations", "Location"],
                  ["modes", "Mode of Payment"],
                ] as [keyof typeof DEFAULT_TAGS, string][]).map(([k, lbl]) => (
                  <button key={k} type="button" className={`seg-btn ${newTagGroup === k ? "active" : ""}`} onClick={() => setNewTagGroup(k)}>
                    {lbl}
                  </button>
                ))}
              </div>
              <div className="chip-group" style={{ marginBottom: 12 }}>
                {(tags[newTagGroup] || []).map((val) => (
                  <span key={val} className="chip" style={{ display: "inline-flex", alignItems: "center", gap: 6 }}>
                    <span>{val}</span>
                    <span
                      onClick={() => setTags({ ...tags, [newTagGroup]: tags[newTagGroup].filter((x) => x !== val) })}
                      style={{ opacity: 0.55, cursor: "pointer", fontSize: "0.7rem" }}
                      title={`Remove ${val}`}
                    >✕</span>
                  </span>
                ))}
              </div>
              <div className="date-bar">
                <input
                  type="text"
                  value={newTagText}
                  onChange={(e) => setNewTagText(e.target.value)}
                  placeholder="Add new tag..."
                  style={{ flex: 1, maxWidth: 260 }}
                  onKeyDown={(e) => { if (e.key === "Enter") addCustomTag(); }}
                />
                <button type="button" className="btn-primary" onClick={addCustomTag}>+ Add Tag</button>
              </div>
            </section>

            {/* Transaction Log */}
            <section className="card">
              <div className="card-head">
                <div>
                  <h3>All Line Items ({filteredTx.length})</h3>
                  <p className="sub">
                    Filtered: <b style={{ color: "var(--accent)" }}>+{fmtPhp(filteredTxTotals.inSum)}</b> · <b style={{ color: "var(--red)" }}>−{fmtPhp(filteredTxTotals.outSum)}</b> · Net <b>{fmtPhp(filteredTxTotals.net)}</b>
                  </p>
                </div>
                <div className="date-bar" style={{ flexWrap: "wrap" }}>
                  <input type="date" value={txFromDate} onChange={(e) => setTxFromDate(e.target.value)} title="From date" />
                  <input type="date" value={txToDate} onChange={(e) => setTxToDate(e.target.value)} title="To date" />
                  <input type="text" value={txSearch} onChange={(e) => setTxSearch(e.target.value)} placeholder="Search note, category, person, location..." style={{ minWidth: 210 }} />
                  {(txFromDate || txToDate || txSearch) && (
                    <button className="btn-ghost" onClick={() => { setTxFromDate(""); setTxToDate(""); setTxSearch(""); }}>Clear</button>
                  )}
                </div>
              </div>
              <div className="table-wrap">
                <table className="data-table">
                  <thead><tr><th>Date</th><th>Type</th><th>Amount</th><th>Category</th><th>Account → Location</th><th>Mode</th><th>From/To</th><th>Note</th><th></th></tr></thead>
                  <tbody>
                    {filteredTx.map((t) => (
                      <tr key={t.id}>
                        <td>{t.date}</td>
                        <td><span className={`tag ${t.type === "earning" ? "tag-green" : "tag-red"}`}>{t.type}</span></td>
                        <td><b>{fmtPhp(t.amount)}</b></td>
                        <td>{t.category}</td>
                        <td>{t.source} → {t.destination}</td>
                        <td>{t.mode || "—"}</td>
                        <td>{t.person || "—"}</td>
                        <td>{t.note || "—"}</td>
                        <td><button className="btn-ghost" onClick={() => setTransactions((p) => p.filter((x) => x.id !== t.id))}>✕</button></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          </div>
        )}

        {/* GOOGLE SHEETS VIEW */}
        {tab === "analytics" && subTab === "sheet" && (
          <div className="page-stack">
            <div className="page-header">
              <div>
                <h1>Spreadsheet View</h1>
                <p className="sub">Google Sheets-style grid — click any cell to edit directly.</p>
              </div>
              <div className="chip-group">
                <button className={`chip ${sheetMonth === "all" ? "active" : ""}`} onClick={() => setSheetMonth("all")}>All {selectedYear}</button>
                {MONTHS.map((m, i) => (
                  <button key={m} className={`chip ${sheetMonth === i ? "active" : ""}`} onClick={() => setSheetMonth(i)}>{m}</button>
                ))}
              </div>
            </div>

            <div className="gsheet-wrap">
              <table className="gsheet-table">
                <thead>
                  <tr>
                    <th className="gs-row-num">#</th>
                    <th>A · Date</th><th>B · Sleep</th><th>C · Inflow (₱)</th><th>D · Outflow (₱)</th>
                    <th>E · Work</th><th>F · Outside</th><th>G · Mobile</th><th>H · PC</th>
                    <th>I · Gaming</th><th>J · Top App</th><th>K · Highlight</th>
                  </tr>
                </thead>
                <tbody>
                  {sheetRows.map((d, idx) => (
                    <tr key={d.date}>
                      <td className="gs-row-num">{idx + 1}</td>
                      <td className="mono">{d.date}</td>
                      <td><input className="gs-cell" type="number" value={d.sleep ?? ""} onChange={(e) => updateInlineCell(d.date, "sleep", e.target.value)} /></td>
                      <td><input className="gs-cell" type="number" value={d.inflow ?? ""} onChange={(e) => updateInlineCell(d.date, "inflow", e.target.value)} /></td>
                      <td><input className="gs-cell" type="number" value={d.outflow ?? ""} onChange={(e) => updateInlineCell(d.date, "outflow", e.target.value)} /></td>
                      <td><input className="gs-cell" type="number" value={d.work ?? ""} onChange={(e) => updateInlineCell(d.date, "work", e.target.value)} /></td>
                      <td><input className="gs-cell" type="number" value={d.outside ?? ""} onChange={(e) => updateInlineCell(d.date, "outside", e.target.value)} /></td>
                      <td><input className="gs-cell" type="number" value={d.mobile ?? ""} onChange={(e) => updateInlineCell(d.date, "mobile", e.target.value)} /></td>
                      <td><input className="gs-cell" type="number" value={d.pc ?? ""} onChange={(e) => updateInlineCell(d.date, "pc", e.target.value)} /></td>
                      <td><input className="gs-cell" type="number" value={d.gaming ?? ""} onChange={(e) => updateInlineCell(d.date, "gaming", e.target.value)} /></td>
                      <td><input className="gs-cell wide" type="text" value={d.topApp} onChange={(e) => updateInlineCell(d.date, "topApp", e.target.value)} /></td>
                      <td><input className="gs-cell wide" type="text" value={d.highlight} onChange={(e) => updateInlineCell(d.date, "highlight", e.target.value)} /></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* LISTS TAB (Highlights / Watchlist / Preds) */}
        {tab === "lists" && (
          <div className="page-stack">
            <div className="page-header">
              <div>
                <h1>Lists — {selectedYear}</h1>
                <p className="sub">Your daily highlights, watchlist, and yearly predictions.</p>
              </div>
              <div className="seg-control">
                <button className={`seg-btn ${listsSub === "highlights" ? "active" : ""}`} onClick={() => setListsSub("highlights")}>Highlights</button>
                <button className={`seg-btn ${listsSub === "watchlist" ? "active" : ""}`} onClick={() => setListsSub("watchlist")}>Watchlist</button>
                <button className={`seg-btn ${listsSub === "preds" ? "active" : ""}`} onClick={() => setListsSub("preds")}>Preds</button>
              </div>
            </div>
          </div>
        )}

        {/* HIGHLIGHTS TAB */}
        {tab === "lists" && listsSub === "highlights" && (
          <div className="page-stack">
            {yearDays.filter((d) => d.highlight && d.highlight.trim()).length === 0 ? (
              <section className="card"><p className="sub">No highlights logged for {selectedYear} yet.</p></section>
            ) : (
              yearDays
                .filter((d) => d.highlight && d.highlight.trim())
                .sort((a, b) => b.date.localeCompare(a.date))
                .map((d) => {
                  const items = d.highlight.split(/\n+/).map((s) => s.trim()).filter(Boolean);
                  return (
                    <section key={d.date} className="card">
                      <div className="card-head">
                        <h3>{formatBigDay(d.date)}</h3>
                        <button className="btn-outline" onClick={() => { setActiveDate(d.date); setTab("today"); }}>Edit</button>
                      </div>
                      <div className="chip-group">
                        {items.map((hl, i) => (
                          <span key={i} className="chip active" style={{ cursor: "default" }}>{hl}</span>
                        ))}
                      </div>
                    </section>
                  );
                })
            )}
          </div>
        )}

        {/* WATCHLIST TAB */}
        {tab === "lists" && listsSub === "watchlist" && (
          <div className="page-stack">
            <section className="card">
              <div className="card-head">
                <div>
                  <h3>Watchlist &amp; Reading</h3>
                  <p className="sub">{watchList.length} items · {watchList.filter((w) => w.status === "Done").length} completed</p>
                </div>
                <input
                  type="text"
                  value={watchSearch}
                  onChange={(e) => setWatchSearch(e.target.value)}
                  placeholder="Search watchlist..."
                  style={{ minWidth: 180 }}
                />
              </div>
              <form className="date-bar" style={{ flexWrap: "wrap", gap: 8 }} onSubmit={addWatchItem}>
                <input
                  type="text"
                  value={watchTitle}
                  onChange={(e) => setWatchTitle(e.target.value)}
                  placeholder="Title (press Enter to add)..."
                  style={{ minWidth: 180, flex: 1 }}
                />
                <select value={watchType} onChange={(e) => setWatchType(e.target.value as WatchItem["type"])}>
                  <option value="Series">Series</option>
                  <option value="Movie">Movie</option>
                  <option value="Anime">Anime</option>
                  <option value="Book">Book</option>
                </select>
                <button type="submit" className="btn-primary">+ Add</button>
              </form>
            </section>
            <section className="card">
              <div className="table-wrap">
                <table className="data-table">
                  <thead><tr><th>Title</th><th>Type</th><th>Episodes / Pages / Min</th><th>Status</th><th></th></tr></thead>
                  <tbody>
                    {filteredWatch.map((w) => {
                      const isEdit = editingWatchId === w.id;
                      return (
                        <tr key={w.id}>
                          <td>
                            {isEdit ? (
                              <input
                                className="cell-input wide"
                                value={w.title}
                                onChange={(e) => setWatchList((p) => p.map((x) => (x.id === w.id ? { ...x, title: e.target.value } : x)))}
                              />
                            ) : (
                              <b onClick={() => setEditingWatchId(w.id)} style={{ cursor: "pointer" }}>{w.title}</b>
                            )}
                          </td>
                          <td>
                            {isEdit ? (
                              <select
                                value={w.type}
                                onChange={(e) => setWatchList((p) => p.map((x) => (x.id === w.id ? { ...x, type: e.target.value as WatchItem["type"] } : x)))}
                              >
                                <option value="Series">Series</option>
                                <option value="Movie">Movie</option>
                                <option value="Anime">Anime</option>
                                <option value="Book">Book</option>
                              </select>
                            ) : (
                              <span className="tag">{w.type}</span>
                            )}
                          </td>
                          <td>
                            <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                              {(w.type === "Series" || w.type === "Anime") && (
                                <input
                                  className="cell-input"
                                  type="number"
                                  min={0}
                                  placeholder="Eps"
                                  value={w.episodes ?? ""}
                                  onChange={(e) => setWatchList((p) => p.map((x) => (x.id === w.id ? { ...x, episodes: e.target.value === "" ? undefined : Number(e.target.value) } : x)))}
                                />
                              )}
                              {w.type === "Book" ? (
                                <input
                                  className="cell-input"
                                  type="number"
                                  min={0}
                                  placeholder="Pages"
                                  value={w.pages ?? ""}
                                  onChange={(e) => setWatchList((p) => p.map((x) => (x.id === w.id ? { ...x, pages: e.target.value === "" ? undefined : Number(e.target.value) } : x)))}
                                />
                              ) : (
                                <input
                                  className="cell-input"
                                  type="number"
                                  min={0}
                                  placeholder="Min"
                                  value={w.minutes ?? ""}
                                  onChange={(e) => setWatchList((p) => p.map((x) => (x.id === w.id ? { ...x, minutes: e.target.value === "" ? undefined : Number(e.target.value) } : x)))}
                                />
                              )}
                            </div>
                          </td>
                          <td>
                            <button
                              className={`tag ${w.status === "Done" ? "tag-green" : "tag-red"}`}
                              style={{ border: "none", cursor: "pointer" }}
                              onClick={() => {
                                const order: WatchItem["status"][] = ["To Watch", "Watching", "Done"];
                                const next = order[(order.indexOf(w.status) + 1) % order.length];
                                setWatchList((p) => p.map((x) => x.id === w.id ? { ...x, status: next } : x));
                              }}
                            >{w.status}</button>
                          </td>
                          <td>
                            {isEdit ? (
                              <button className="btn-ghost" onClick={() => setEditingWatchId(null)}>Done</button>
                            ) : (
                              <button className="btn-ghost" onClick={() => setEditingWatchId(w.id)}>Edit</button>
                            )}
                            <button className="btn-ghost" onClick={() => setWatchList((p) => p.filter((x) => x.id !== w.id))}>✕</button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </section>
          </div>
        )}

        {/* SYSTEM SETTINGS TAB */}
        {tab === "settings" && (
          <div className="page-stack">
            <div className="page-header">
              <div>
                <h1>System Settings</h1>
                <p className="sub">Manage your custom tags, accounts, and Supabase sync</p>
              </div>
            </div>

            <section className="card">
              <h3>Custom Tags &amp; Dropdowns</h3>
              <div className="date-bar" style={{ flexWrap: "wrap", gap: 8, marginBottom: 14 }}>
                <select value={newTagGroup} onChange={(e) => setNewTagGroup(e.target.value as keyof typeof DEFAULT_TAGS)} style={{ padding: "8px 10px", borderRadius: 10, border: "1px solid var(--border)", background: "var(--surface)", color: "var(--text)" }}>
                  <option value="categories">Categories</option>
                  <option value="sources">Sources</option>
                  <option value="destinations">Locations</option>
                  <option value="modes">Payment Modes</option>
                </select>
                <input
                  type="text"
                  value={newTagText}
                  onChange={(e) => setNewTagText(e.target.value)}
                  placeholder="New tag name..."
                  style={{ minWidth: 200 }}
                  onKeyDown={(e) => { if (e.key === "Enter") addCustomTag(); }}
                />
                <button className="btn-primary" onClick={addCustomTag}>+ Add Tag</button>
              </div>

              <div className="grid-2-wide">
                {(["categories", "sources", "destinations", "modes"] as (keyof typeof DEFAULT_TAGS)[]).map((grp) => {
                  const list = tags[grp] || [];
                  const display = grp === "destinations" ? "Locations" : grp;
                  return (
                  <div key={grp} style={{ padding: 12, borderRadius: 10, border: "1px solid var(--border)" }}>
                    <strong style={{ textTransform: "capitalize", display: "block", marginBottom: 8 }}>{display} ({list.length})</strong>
                    <div className="chip-group">
                      {list.length === 0 ? (
                        <span className="sub">No {display.toLowerCase()} yet.</span>
                      ) : list.map((item) => (
                        <span key={item} className="tag" style={{ display: "inline-flex", alignItems: "center", gap: 6 }}>
                          {item}
                          <button className="btn-ghost" style={{ padding: "0 4px", fontSize: 12 }} onClick={() => setTags((prev) => ({ ...prev, [grp]: (prev[grp] || []).filter((x) => x !== item) }))}>✕</button>
                        </span>
                      ))}
                    </div>
                  </div>
                  );
                })}
              </div>
            </section>

            <section className="card">
              <h3>Supabase &amp; Data</h3>
              <p className="sub">
                Status: <b>{session ? `Signed in as ${session.user.email}` : "Not signed in (changes are in memory only)"}</b>
              </p>
            </section>
          </div>
        )}

        {/* PREDS TAB */}
        {tab === "lists" && listsSub === "preds" && (
          <div className="page-stack">
            <section className="card">
              <div className="card-head">
                <h3>Predictions ({preds.length})</h3>
                <input
                  type="text"
                  value={predSearch}
                  onChange={(e) => setPredSearch(e.target.value)}
                  placeholder="Search predictions..."
                  style={{ minWidth: 180 }}
                />
              </div>
              <form className="date-bar" style={{ flexWrap: "wrap", gap: 8 }} onSubmit={addPredItem}>
                <input
                  type="text"
                  value={predText}
                  onChange={(e) => setPredText(e.target.value)}
                  placeholder="New prediction (press Enter to add)..."
                  style={{ minWidth: 220, flex: 1 }}
                />
                <button type="submit" className="btn-primary">+ Add</button>
              </form>
            </section>
            <section className="card">
              {filteredPreds.length === 0 ? (
                <p className="sub">No matching predictions for {selectedYear}.</p>
              ) : (
                <div className="table-wrap">
                  <table className="data-table">
                    <thead><tr><th>#</th><th>Prediction</th><th>Status</th><th></th></tr></thead>
                    <tbody>
                      {filteredPreds.map((pr, idx) => {
                        const isEdit = editingPredId === pr.id;
                        return (
                          <tr key={pr.id}>
                            <td>{idx + 1}</td>
                            <td>
                              {isEdit ? (
                                <input
                                  className="cell-input wide"
                                  style={{ width: "100%" }}
                                  value={pr.text}
                                  onChange={(e) => setPreds((p) => p.map((x) => (x.id === pr.id ? { ...x, text: e.target.value } : x)))}
                                />
                              ) : (
                                <b onClick={() => setEditingPredId(pr.id)} style={{ cursor: "pointer" }}>{pr.text}</b>
                              )}
                            </td>
                            <td>
                              <button
                                className={`tag ${pr.status === "YES" ? "tag-green" : "tag-red"}`}
                                style={{ border: "none", cursor: "pointer" }}
                                onClick={() => {
                                  const order: PredItem["status"][] = ["...", "YES", "NO", "LMAO"];
                                  const next = order[(order.indexOf(pr.status) + 1) % order.length];
                                  setPreds((p) => p.map((x) => x.id === pr.id ? { ...x, status: next } : x));
                                }}
                              >{pr.status}</button>
                            </td>
                            <td>
                              {isEdit ? (
                                <button className="btn-ghost" onClick={() => setEditingPredId(null)}>Done</button>
                              ) : (
                                <button className="btn-ghost" onClick={() => setEditingPredId(pr.id)}>Edit</button>
                              )}
                              <button className="btn-ghost" onClick={() => setPreds((p) => p.filter((x) => x.id !== pr.id))}>✕</button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )}
            </section>
          </div>
        )}

        {/* ANALYTICS */}
        {tab === "analytics" && (
          <div className="page-stack">
            <div className="page-header">
              <div className="kpi-inline">
                <div><span>Avg Sleep</span><strong>{kpis.avgSleep}m</strong></div>
                <div><span>Inflow</span><strong>{fmtPhp(kpis.totalIn)}</strong></div>
                <div><span>Outflow</span><strong>{fmtPhp(kpis.totalOut)}</strong></div>
                <div><span>Net</span><strong>{fmtPhp(kpis.net)}</strong></div>
                <div><span>Gaming</span><strong>{fmtHours(kpis.totalGaming)}</strong></div>
              </div>
              <div className="seg-control">
                <button className={`seg-btn ${subTab === "overview" ? "active" : ""}`} onClick={() => setSubTab("overview")}>Overview</button>
                <button className={`seg-btn ${subTab === "weekly" ? "active" : ""}`} onClick={() => setSubTab("weekly")}>Weekly</button>
                <button className={`seg-btn ${subTab === "monthly" ? "active" : ""}`} onClick={() => setSubTab("monthly")}>Monthly</button>
                <button className={`seg-btn ${subTab === "daily" ? "active" : ""}`} onClick={() => setSubTab("daily")}>Daily</button>
                <button className={`seg-btn ${subTab === "sheet" ? "active" : ""}`} onClick={() => setSubTab("sheet")}>Sheet</button>
                <button className={`seg-btn ${subTab === "rectify" ? "active" : ""}`} onClick={() => setSubTab("rectify")}>Rectify {issues.length > 0 ? `(${issues.length})` : ""}</button>
              </div>
            </div>

            {subTab === "overview" && (
              <>
                <div className="bento-4">
                  <div className="vital-tile vt-green">
                    <span>Savings Rate</span>
                    <strong>{derivedStats.savingsRate}%</strong>
                    <small className="sub">(In − Out) / In</small>
                  </div>
                  <div className="vital-tile vt-amber">
                    <span>Spent / Earned</span>
                    <strong>{fmtPhp(kpis.totalOut)}</strong>
                    <small className="sub">Earned: {fmtPhp(kpis.totalIn)}</small>
                  </div>
                  <div className="vital-tile vt-pink">
                    <span>Social Jetlag</span>
                    <strong>{derivedStats.socialJetlag}m</strong>
                    <small className="sub">Wknd vs wkdy Sleep In</small>
                  </div>
                  <div className="vital-tile vt-cyan">
                    <span>Productive : Leisure</span>
                    <strong>{derivedStats.prodRatio}x</strong>
                    <small className="sub">{derivedStats.noSpendDays} no-spend days</small>
                  </div>
                </div>
                <div className="grid-2-wide">
                  <section className="card">
                    <h3>Where Your Hours Went</h3>
                    <ResponsiveContainer width="100%" height={260}>
                      <PieChart>
                        <Pie data={timePie} dataKey="value" nameKey="name" cx="50%" cy="50%" innerRadius={52} outerRadius={88} paddingAngle={3} label>
                          {timePie.map((_, i) => <Cell key={i} fill={PIE_COLORS[i % PIE_COLORS.length]} />)}
                        </Pie>
                        <Tooltip contentStyle={tooltipStyle} />
                        <Legend />
                      </PieChart>
                    </ResponsiveContainer>
                  </section>
                  <section className="card">
                    <h3>Top Apps Breakdown</h3>
                    <ResponsiveContainer width="100%" height={260}>
                      <PieChart>
                        <Pie data={appsPie} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={88} label>
                          {appsPie.map((_, i) => <Cell key={i} fill={PIE_COLORS[i % PIE_COLORS.length]} />)}
                        </Pie>
                        <Tooltip contentStyle={tooltipStyle} />
                        <Legend />
                      </PieChart>
                    </ResponsiveContainer>
                  </section>
                </div>

                <section className="card">
                  <div className="card-head">
                    <h3>365-Day Heatmap</h3>
                    <div className="seg-control">
                      {(["sleep", "gaming", "outflow", "alcohol"] as HeatMetric[]).map((hm) => (
                        <button key={hm} className={`seg-btn ${heatMetric === hm ? "active" : ""}`} onClick={() => setHeatMetric(hm)}>
                          {hm === "outflow" ? "Spend" : hm[0].toUpperCase() + hm.slice(1)}
                        </button>
                      ))}
                    </div>
                  </div>
                  <div className="heatmap-scroll">
                    <div className="heatmap-grid">
                      {fullYearHeatmap.map((d) => (
                        <div key={d.date} className={`heat-cell ${selectedDay?.date === d.date ? "selected" : ""}`} style={{ backgroundColor: getHeatColor(d) }} title={`${d.date}: ${d[heatMetric] ?? 0}`} onClick={() => setSelectedDay(d)} />
                      ))}
                    </div>
                  </div>
                  {selectedDay && (
                    <div className="inspector-box">
                      <div className="inspector-head">
                        <strong>{selectedDay.date}</strong>
                        <div style={{ display: "flex", gap: 8 }}>
                          <button className="btn-outline" onClick={() => { setActiveDate(selectedDay.date); setTab("today"); }}>Edit Day</button>
                          <button className="btn-ghost" onClick={() => setSelectedDay(null)}>✕</button>
                        </div>
                      </div>
                      <div className="inspector-stats">
                        <span>Sleep: <b>{selectedDay.sleep ?? "—"}m</b></span>
                        <span>In: <b>{fmtPhp(selectedDay.inflow || 0)}</b></span>
                        <span>Out: <b>{fmtPhp(selectedDay.outflow || 0)}</b></span>
                        <span>Mobile: <b>{selectedDay.mobile ?? "—"}m</b></span>
                        <span>PC: <b>{selectedDay.pc ?? "—"}m</b></span>
                        <span>Gaming: <b>{selectedDay.gaming ?? 0}m</b></span>
                        <span>App: <b>{selectedDay.topApp || "—"}</b></span>
                      </div>
                    </div>
                  )}
                </section>
              </>
            )}

            {subTab === "monthly" && (
              <>
                <section className="card">
                  <div className="card-head">
                    <h3>Month by Month — {activeBarMeta.label}</h3>
                    <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
                      <div className="seg-control">
                        {(["sum", "avg", "pct"] as const).map((m) => (
                          <button key={m} className={`seg-btn ${chartAggMode === m ? "active" : ""}`} onClick={() => setChartAggMode(m)}>
                            {m === "sum" ? "Sum" : m === "avg" ? "Avg" : "%"}
                          </button>
                        ))}
                      </div>
                      <div className="chip-group">
                        {METRICS.map((m) => <button key={m.key} className={`chip ${barMetric === m.key ? "active" : ""}`} onClick={() => setBarMetric(m.key)}>{m.short}</button>)}
                      </div>
                    </div>
                  </div>
                  <ResponsiveContainer width="100%" height={280}>
                    <BarChart
                      data={(() => {
                        const total = monthly.reduce((a, r) => a + (Number(r[barMetric]) || 0), 0);
                        return monthly.map((r) => {
                          const raw = Number(r[barMetric]) || 0;
                          const val =
                            chartAggMode === "sum"
                              ? raw
                              : chartAggMode === "avg"
                                ? Number((raw / (r.days || 1)).toFixed(1))
                                : total > 0
                                  ? Number(((raw / total) * 100).toFixed(1))
                                  : 0;
                          return { ...r, [barMetric]: val };
                        });
                      })()}
                    >
                      <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                      <XAxis dataKey="month" stroke={axisStroke} />
                      <YAxis stroke={axisStroke} unit={chartAggMode === "pct" ? "%" : undefined} />
                      <Tooltip contentStyle={tooltipStyle} formatter={(v: any) => (chartAggMode === "pct" ? `${v}%` : v)} />
                      <Bar dataKey={barMetric} name={activeBarMeta.label} fill={activeBarMeta.color} radius={[6, 6, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                </section>

                <div className="grid-2-wide">
                  <section className="card">
                    <div className="card-head">
                      <div>
                        <h3>Baseline: 12:00 AM = 0th minute (Sleep In &amp; Awake)</h3>
                        <p className="sub">
                          Avg Sleep In: <b>{fmtMinFromMidnight(annualBreakdown.totals.avgSleepIn)}</b> ({annualBreakdown.totals.avgSleepIn ?? "—"}m)
                          {" · "}
                          Avg Awake: <b>{fmtMinFromMidnight(annualBreakdown.totals.avgSleepOut)}</b> ({annualBreakdown.totals.avgSleepOut ?? "—"}m)
                        </p>
                      </div>
                    </div>
                    <ResponsiveContainer width="100%" height={260}>
                      <LineChart data={annualBreakdown.rows}>
                        <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                        <XAxis dataKey="short" stroke={axisStroke} />
                        <YAxis stroke={axisStroke} />
                        <Tooltip
                          contentStyle={tooltipStyle}
                          formatter={(val: any, name: any) => [`${val}m (${fmtMinFromMidnight(Number(val))})`, name]}
                        />
                        <Legend />
                        <Line type="monotone" dataKey="sleepIn" name="Sleep In" stroke="#3b82f6" strokeWidth={2.5} dot={{ r: 4 }} connectNulls />
                        <Line type="monotone" dataKey="sleepOut" name="Awake" stroke="#ef4444" strokeWidth={2.5} dot={{ r: 4 }} connectNulls />
                      </LineChart>
                    </ResponsiveContainer>
                  </section>
                  <section className="card">
                    <h3>Money In vs. Out + Net (₱)</h3>
                    <ResponsiveContainer width="100%" height={260}>
                      <ComposedChart data={monthly}>
                        <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                        <XAxis dataKey="month" stroke={axisStroke} />
                        <YAxis stroke={axisStroke} />
                        <Tooltip contentStyle={tooltipStyle} />
                        <Legend />
                        <Bar dataKey="inflow" name="Inflow" fill="#10b981" radius={[4, 4, 0, 0]} />
                        <Bar dataKey="outflow" name="Outflow" fill="#ef4444" radius={[4, 4, 0, 0]} />
                        <Line type="monotone" dataKey="runningNet" name="Net" stroke="#f59e0b" strokeWidth={2.5} />
                      </ComposedChart>
                    </ResponsiveContainer>
                  </section>
                </div>

                {/* Annual Breakdown Charts */}
                <div className="grid-2-wide">
                  <section className="card">
                    <h3>
                      Time Breakdown — S ({annualBreakdown.totals.sleep.toLocaleString()}), OT ({annualBreakdown.totals.outside.toLocaleString()}), S/W ({annualBreakdown.totals.work.toLocaleString()}), MST ({annualBreakdown.totals.mobile.toLocaleString()}), PCST ({annualBreakdown.totals.pc.toLocaleString()}), Unaccounted ({annualBreakdown.totals.unaccounted.toLocaleString()})
                    </h3>
                    <ResponsiveContainer width="100%" height={360}>
                      <BarChart data={annualBreakdown.rows} layout="vertical" margin={{ left: 20 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                        <XAxis type="number" stroke={axisStroke} />
                        <YAxis type="category" dataKey="month" stroke={axisStroke} width={80} />
                        <Tooltip contentStyle={tooltipStyle} />
                        <Legend />
                        <Bar dataKey="sleep" stackId="time" name="Sleep" fill="#3b82f6" />
                        <Bar dataKey="outside" stackId="time" name="Outside Time" fill="#ef4444" />
                        <Bar dataKey="work" stackId="time" name="School/Work" fill="#f59e0b" />
                        <Bar dataKey="mobile" stackId="time" name="Mobile Screen" fill="#10b981" />
                        <Bar dataKey="pc" stackId="time" name="PC Screen" fill="#f97316" />
                      </BarChart>
                    </ResponsiveContainer>
                  </section>

                  <section className="card">
                    <h3>
                      Habits — S ({annualBreakdown.totals.shower}), D ({annualBreakdown.totals.defecate}), C ({annualBreakdown.totals.cuomo}), A ({annualBreakdown.totals.alcohol})
                    </h3>
                    <ResponsiveContainer width="100%" height={360}>
                      <BarChart data={annualBreakdown.rows} layout="vertical" margin={{ left: 20 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                        <XAxis type="number" stroke={axisStroke} />
                        <YAxis type="category" dataKey="month" stroke={axisStroke} width={80} />
                        <Tooltip contentStyle={tooltipStyle} />
                        <Legend />
                        <Bar dataKey="shower" stackId="hab" name="Shower" fill="#3b82f6" />
                        <Bar dataKey="defecate" stackId="hab" name="Defecate" fill="#ef4444" />
                        <Bar dataKey="cuomo" stackId="hab" name="Cuomo" fill="#f59e0b" />
                        <Bar dataKey="alcohol" stackId="hab" name="Alcohol" fill="#10b981" />
                      </BarChart>
                    </ResponsiveContainer>
                  </section>
                </div>

                <div className="grid-2-wide">
                  <section className="card">
                    <h3>Money Inflow ({fmtPhp(annualBreakdown.totals.inflow)} — {fmtPhp(annualBreakdown.totals.inflowAvg)}/mo)</h3>
                    <ResponsiveContainer width="100%" height={280}>
                      <PieChart>
                        <Pie data={annualBreakdown.inflowPie} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={90} label={({ name, percent }) => `${name} ${((percent ?? 0) * 100).toFixed(1)}%`}>
                          {annualBreakdown.inflowPie.map((_, i) => <Cell key={i} fill={PIE_COLORS[i % PIE_COLORS.length]} />)}
                        </Pie>
                        <Tooltip contentStyle={tooltipStyle} formatter={(v: any) => fmtPhp(Number(v))} />
                      </PieChart>
                    </ResponsiveContainer>
                  </section>

                  <section className="card">
                    <h3>Money Outflow ({fmtPhp(annualBreakdown.totals.outflow)} — {fmtPhp(annualBreakdown.totals.outflowAvg)}/mo)</h3>
                    <ResponsiveContainer width="100%" height={280}>
                      <PieChart>
                        <Pie data={annualBreakdown.outflowPie} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={90} label={({ name, percent }) => `${name} ${((percent ?? 0) * 100).toFixed(1)}%`}>
                          {annualBreakdown.outflowPie.map((_, i) => <Cell key={i} fill={PIE_COLORS[i % PIE_COLORS.length]} />)}
                        </Pie>
                        <Tooltip contentStyle={tooltipStyle} formatter={(v: any) => fmtPhp(Number(v))} />
                      </PieChart>
                    </ResponsiveContainer>
                  </section>
                </div>

                <div className="grid-2-wide">
                  <section className="card">
                    <h3>Gaming — {annualBreakdown.totals.gaming.toLocaleString()} minutes / {annualBreakdown.totals.gamingAvg} ave</h3>
                    <ResponsiveContainer width="100%" height={280}>
                      <PieChart>
                        <Pie data={annualBreakdown.gamingPie} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={90} label={({ name, percent }) => `${name} ${((percent ?? 0) * 100).toFixed(1)}%`}>
                          {annualBreakdown.gamingPie.map((_, i) => <Cell key={i} fill={PIE_COLORS[i % PIE_COLORS.length]} />)}
                        </Pie>
                        <Tooltip contentStyle={tooltipStyle} formatter={(v: any) => `${v} min`} />
                      </PieChart>
                    </ResponsiveContainer>
                  </section>

                  <section className="card">
                    <h3>Time share spent per cent</h3>
                    <ResponsiveContainer width="100%" height={280}>
                      <PieChart>
                        <Pie data={annualBreakdown.timeSharePie} dataKey="value" nameKey="name" cx="50%" cy="50%" innerRadius={55} outerRadius={90} label={({ name, percent }) => `${name} ${((percent ?? 0) * 100).toFixed(1)}%`}>
                          {annualBreakdown.timeSharePie.map((entry, i) => <Cell key={i} fill={entry.color} />)}
                        </Pie>
                        <Tooltip contentStyle={tooltipStyle} formatter={(v: any) => `${Number(v).toLocaleString()} min`} />
                        <Legend />
                      </PieChart>
                    </ResponsiveContainer>
                  </section>
                </div>

                <section className="card">
                  <h3>Monthly Time Share (%)</h3>
                  <div style={{ overflowX: "auto" }}>
                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "0.9rem" }}>
                      <thead>
                        <tr style={{ borderBottom: "1px solid rgba(255,255,255,0.12)", textAlign: "left" }}>
                          <th style={{ padding: "8px 10px" }}>Month</th>
                          <th style={{ padding: "8px 10px" }}>Sleep</th>
                          <th style={{ padding: "8px 10px" }}>Outside</th>
                          <th style={{ padding: "8px 10px" }}>School / Work</th>
                          <th style={{ padding: "8px 10px" }}>Mobile</th>
                          <th style={{ padding: "8px 10px" }}>PC</th>
                          <th style={{ padding: "8px 10px" }}>Combined Screen</th>
                        </tr>
                      </thead>
                      <tbody>
                        {annualBreakdown.rows.map((r) => (
                          <tr key={r.month} style={{ borderBottom: "1px solid rgba(255,255,255,0.06)" }}>
                            <td style={{ padding: "8px 10px", fontWeight: 600 }}>{r.month}</td>
                            <td style={{ padding: "8px 10px" }}>{r.sleepPct}%</td>
                            <td style={{ padding: "8px 10px" }}>{r.outsidePct}%</td>
                            <td style={{ padding: "8px 10px" }}>{r.workPct}%</td>
                            <td style={{ padding: "8px 10px" }}>{r.mobilePct}%</td>
                            <td style={{ padding: "8px 10px" }}>{r.pcPct}%</td>
                            <td style={{ padding: "8px 10px", fontWeight: 600 }}>{r.combinedScreenPct}%</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </section>
              </>
            )}

            {subTab === "weekly" && (
              <section className="card">
                <div className="card-head">
                  <div>
                    <h3>7-Day Interval ending {activeDate}</h3>
                    <p className="sub">Switch the metric pills or change the active day on Today.</p>
                  </div>
                  <div className="chip-group">
                    {METRICS.map((m) => (
                      <button key={m.key} className={`chip ${dailyMetric === m.key ? "active" : ""}`} onClick={() => setDailyMetric(m.key)}>{m.short}</button>
                    ))}
                  </div>
                </div>
                <ResponsiveContainer width="100%" height={280}>
                  <BarChart data={Array.from({ length: 7 }, (_, i) => {
                    const dt = shiftDate(activeDate, i - 6);
                    const found = daysData.find((d) => d.date === dt) || emptyDay(dt);
                    return { ...found, dayLabel: dt.slice(5) };
                  })}>
                    <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                    <XAxis dataKey="dayLabel" stroke={axisStroke} />
                    <YAxis stroke={axisStroke} />
                    <Tooltip contentStyle={tooltipStyle} />
                    <Bar dataKey={dailyMetric} name={activeDailyMeta.label} fill={activeDailyMeta.color} radius={[6, 6, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </section>
            )}

            {subTab === "daily" && (
              <>
                <section className="card">
                  <div className="card-head"><h3>Day by Day — {MONTHS[selectedMonthIdx]} {selectedYear} ({activeDailyMeta.label})</h3></div>
                  <div className="pill-stack">
                    <div className="chip-group">{MONTHS.map((m, i) => <button key={m} className={`chip ${selectedMonthIdx === i ? "active" : ""}`} onClick={() => setSelectedMonthIdx(i)}>{m}</button>)}</div>
                    <div className="chip-group">{METRICS.map((m) => <button key={m.key} className={`chip ${dailyMetric === m.key ? "active" : ""}`} onClick={() => setDailyMetric(m.key)}>{m.short}</button>)}</div>
                  </div>
                  <ResponsiveContainer width="100%" height={260}>
                    <BarChart data={monthDays}>
                      <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} />
                      <XAxis dataKey="dayNum" stroke={axisStroke} />
                      <YAxis stroke={axisStroke} />
                      <Tooltip contentStyle={tooltipStyle} />
                      <Bar dataKey={dailyMetric} name={activeDailyMeta.label} fill={activeDailyMeta.color} radius={[4, 4, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                </section>

                <section className="card">
                  <div className="card-head">
                    <h3>{MONTHS[selectedMonthIdx]} Spreadsheet-Hybrid Table (Edit any cell directly)</h3>
                  </div>
                  <div className="table-wrap">
                    <table className="data-table sheet-table">
                      <thead><tr><th>Date</th><th>Sleep</th><th>In (₱)</th><th>Out (₱)</th><th>Work</th><th>Mobile</th><th>PC</th><th>Gaming</th><th>Top App</th><th>Highlight</th></tr></thead>
                      <tbody>
                        {monthDays.map((d) => (
                          <tr key={d.date}>
                            <td className="mono">{d.date}</td>
                            <td><input className="cell-input" type="number" value={d.sleep ?? ""} onChange={(e) => updateInlineCell(d.date, "sleep", e.target.value)} /></td>
                            <td><input className="cell-input" type="number" value={d.inflow ?? ""} onChange={(e) => updateInlineCell(d.date, "inflow", e.target.value)} /></td>
                            <td><input className="cell-input" type="number" value={d.outflow ?? ""} onChange={(e) => updateInlineCell(d.date, "outflow", e.target.value)} /></td>
                            <td><input className="cell-input" type="number" value={d.work ?? ""} onChange={(e) => updateInlineCell(d.date, "work", e.target.value)} /></td>
                            <td><input className="cell-input" type="number" value={d.mobile ?? ""} onChange={(e) => updateInlineCell(d.date, "mobile", e.target.value)} /></td>
                            <td><input className="cell-input" type="number" value={d.pc ?? ""} onChange={(e) => updateInlineCell(d.date, "pc", e.target.value)} /></td>
                            <td><input className="cell-input" type="number" value={d.gaming ?? ""} onChange={(e) => updateInlineCell(d.date, "gaming", e.target.value)} /></td>
                            <td><input className="cell-input wide" type="text" value={d.topApp} onChange={(e) => updateInlineCell(d.date, "topApp", e.target.value)} /></td>
                            <td><input className="cell-input wide" type="text" value={d.highlight} onChange={(e) => updateInlineCell(d.date, "highlight", e.target.value)} /></td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </section>
              </>
            )}
          </div>
        )}

        {/* RECTIFY */}
        {tab === "analytics" && subTab === "rectify" && (
          <section className="card">
            <div className="card-head">
              <div>
                <h3>Rectify Missing or Unusual Data ({issues.length} days)</h3>
                <p className="sub">Click any row to jump to that day and fix it.</p>
              </div>
            </div>
            {issues.length === 0 ? (
              <p className="sub">All {daysData.length} days look clean!</p>
            ) : (
              <div className="table-wrap">
                <table className="data-table">
                  <thead><tr><th>Date</th><th>Flagged Issues</th><th></th></tr></thead>
                  <tbody>
                    {issues.map((it) => (
                      <tr key={it.date}>
                        <td><b>{it.date}</b></td>
                        <td>{it.reasons.join(" · ")}</td>
                        <td><button className="btn-outline" onClick={() => { setActiveDate(it.date); setTab("today"); }}>Fix Day →</button></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </section>
        )}
      </main>

      {/* Mobile Bottom Navigation */}
      <nav className="mobile-bottom-nav" aria-label="Mobile navigation">
        <button className={`mnav-item ${tab === "today" ? "active" : ""}`} onClick={() => setTab("today")}>{Icon.cal}<span>Today</span></button>
        <button className={`mnav-item ${tab === "money" ? "active" : ""}`} onClick={() => setTab("money")}>{Icon.wallet}<span>Money</span></button>
        <button className={`mnav-item ${tab === "analytics" ? "active" : ""}`} onClick={() => setTab("analytics")}>{Icon.chart}<span>Analytics</span></button>
        <button className={`mnav-item ${tab === "lists" ? "active" : ""}`} onClick={() => setTab("lists")}>{Icon.check}<span>Lists</span></button>
      </nav>

      {/* Floating Quick-Add Button */}
      <button className="fab" onClick={() => setQuickModalOpen(true)} title="Quick Add Transaction">{Icon.plus}</button>

      {/* Manage Money Tags & Templates Modal */}
      {manageMoneyOpen && (
        <div className="modal-backdrop" onClick={() => setManageMoneyOpen(false)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <div className="card-head">
              <h3>Manage Tags & Templates</h3>
              <button className="btn-ghost" onClick={() => setManageMoneyOpen(false)}>✕</button>
            </div>
            <p className="sub" style={{ marginBottom: 12 }}>
              Add/remove custom tags or create new 1-click spending & earning templates.
            </p>
            <div style={{ display: "flex", gap: 8, marginBottom: 14 }}>
              <button className="btn-primary" onClick={() => { setManageMoneyOpen(false); setTplModalOpen(true); }}>+ New Template</button>
              <button className="btn-outline" onClick={() => setManageMoneyOpen(false)}>Done</button>
            </div>
          </div>
        </div>
      )}

      {/* Add Account Modal */}
      {accountModalOpen && (
        <div className="modal-backdrop" onClick={() => setAccountModalOpen(false)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <div className="card-head">
              <h3>Add Net Worth Account</h3>
              <button className="btn-ghost" onClick={() => setAccountModalOpen(false)}>✕</button>
            </div>
            <div className="grid-2-tight" style={{ marginBottom: 14 }}>
              <label className="field">
                <span>Account Name</span>
                <input type="text" value={newAccName} onChange={(e) => setNewAccName(e.target.value)} placeholder="e.g. Maya, Seabank" autoFocus />
              </label>
              <label className="field">
                <span>Base Balance (₱)</span>
                <input type="number" value={newAccBal} onChange={(e) => setNewAccBal(e.target.value)} placeholder="0" />
              </label>
            </div>
            <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
              <button className="btn-outline" onClick={() => setAccountModalOpen(false)}>Cancel</button>
              <button className="btn-primary" onClick={() => {
                const name = newAccName.trim();
                if (!name) return;
                setAccounts({ ...accounts, [name]: Number(newAccBal || 0) });
                setAccountModalOpen(false);
              }}>Add Account</button>
            </div>
          </div>
        </div>
      )}

      {/* Add Template Modal (Dropdowns everywhere, no App field) */}
      {tplModalOpen && (
      <div className="modal-backdrop" onClick={() => setTplModalOpen(false)}>
        <div className="modal" onClick={(e) => e.stopPropagation()}>
          <div className="card-head">
            <h3>Create Spending / Earning Template</h3>
            <button className="btn-ghost" onClick={() => setTplModalOpen(false)}>✕</button>
          </div>

          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8, flexWrap: "wrap", marginBottom: 12 }}>
            <div className="seg-control">
              <button
                type="button"
                className={`seg-btn ${tplDraft.type === "spending" ? "active" : ""}`}
                onClick={() => setTplDraft({ ...tplDraft, type: "spending" })}
              >
                Spending
              </button>
              <button
                type="button"
                className={`seg-btn ${tplDraft.type === "earning" ? "active" : ""}`}
                onClick={() => setTplDraft({ ...tplDraft, type: "earning" })}
              >
                Earning
              </button>
            </div>

            <label style={{ display: "inline-flex", alignItems: "center", gap: 6, fontSize: "0.82rem", cursor: "pointer" }}>
              <input
                type="checkbox"
                checked={tplOneTime}
                onChange={(e) => setTplOneTime(e.target.checked)}
              />
              One-time purchase (log now, don&apos;t save template)
            </label>
          </div>

          <div className="grid-2-tight" style={{ marginBottom: 12 }}>
            <label className="field">
              <span>{tplOneTime ? "Item / Note" : "Label"}</span>
              <input
                type="text"
                value={tplDraft.label}
                onChange={(e) => setTplDraft({ ...tplDraft, label: e.target.value })}
                placeholder={tplOneTime ? "e.g. Hardware store bolt" : "e.g. Coffee (-₱50)"}
              />
            </label>
            <label className="field">
              <span>Amount (₱)</span>
              <input
                type="number"
                value={tplDraft.amount || ""}
                onChange={(e) => setTplDraft({ ...tplDraft, amount: Number(e.target.value) })}
                placeholder="50"
              />
            </label>

            {renderSelectWithOthers(
              "Category",
              "category",
              ["Food", "Bills", "Transportation", "Salary", ...tags.categories],
              "Custom category..."
            )}
            {renderSelectWithOthers(
              "Source (Net Worth)",
              "source",
              accountOptions,
              "Custom account / Cash on Hand..."
            )}
            {renderSelectWithOthers(
              "Location",
              "destination",
              ["Merchant / Store", "Online", "Commute", ...tags.destinations],
              "Custom location..."
            )}
            {renderSelectWithOthers(
              "Mode of Payment",
              "mode",
              Array.from(new Set([...accountOptions, ...tags.modes])),
              "Custom payment mode..."
            )}
          </div>

          <label style={{ display: "inline-flex", alignItems: "center", gap: 6, fontSize: "0.8rem", color: "var(--muted)", marginBottom: 14, cursor: "pointer" }}>
            <input
              type="checkbox"
              checked={tplSaveCustomTags}
              onChange={(e) => setTplSaveCustomTags(e.target.checked)}
            />
            Save any &ldquo;Others&rdquo; values to my dropdown tags
          </label>

          <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
            <button type="button" className="btn-outline" onClick={() => setTplModalOpen(false)}>Cancel</button>
            <button
              type="button"
              className="btn-primary"
              onClick={() => {
                const resolvedCategory = (tplDraft.category === "__others__" ? tplOther.category : tplDraft.category).trim() || "Uncategorized";
                const resolvedSource = (tplDraft.source === "__others__" ? tplOther.source : tplDraft.source).trim() || "Cash on Hand";
                const resolvedDest = (tplDraft.destination === "__others__" ? tplOther.destination : tplDraft.destination).trim() || "Other";
                const resolvedMode = (tplDraft.mode === "__others__" ? tplOther.mode : tplDraft.mode).trim() || resolvedSource;

                if (tplDraft.amount <= 0) return;

                if (tplSaveCustomTags) {
                  setTags((prev) => ({
                    categories: prev.categories.includes(resolvedCategory) ? prev.categories : [...prev.categories, resolvedCategory],
                    sources: prev.sources.includes(resolvedSource) ? prev.sources : [...prev.sources, resolvedSource],
                    destinations: prev.destinations.includes(resolvedDest) ? prev.destinations : [...prev.destinations, resolvedDest],
                    modes: prev.modes.includes(resolvedMode) ? prev.modes : [...prev.modes, resolvedMode],
                  }));
                }

                if (tplOneTime) {
                  setTransactions((prev) => [
                    {
                      id: "tx" + Date.now(),
                      date: activeDate,
                      type: tplDraft.type,
                      amount: tplDraft.amount,
                      category: resolvedCategory,
                      source: resolvedSource,
                      destination: resolvedDest,
                      mode: resolvedMode,
                      person: tplDraft.person,
                      note: tplDraft.label.trim() || resolvedCategory,
                    },
                    ...prev,
                  ]);
                  setSaveMsg(`Logged one-time ${tplDraft.type}: ${fmtPhp(tplDraft.amount)} (${resolvedSource})`);
                } else {
                  const label = tplDraft.label.trim() || `${resolvedCategory} (${tplDraft.type === "earning" ? "+" : "-"}${fmtPhp(tplDraft.amount)})`;
                  setTemplates((prev) => [
                    ...prev,
                    {
                      id: "tpl" + Date.now(),
                      label,
                      type: tplDraft.type,
                      amount: tplDraft.amount,
                      category: resolvedCategory,
                      source: resolvedSource,
                      destination: resolvedDest,
                      mode: resolvedMode,
                      person: tplDraft.person,
                    },
                  ]);
                }

                setTplDraft({
                  label: "",
                  type: "spending",
                  amount: 0,
                  category: "Food",
                  source: "Cash on Hand",
                  destination: "Merchant / Store",
                  mode: "Cash on Hand",
                  person: "",
                });
                setTplOther({ category: "", source: "", destination: "", mode: "" });
                setTplOneTime(false);
                setTplModalOpen(false);
              }}
            >
              {tplOneTime ? "Log One-Time Purchase" : "Save Template"}
            </button>
          </div>
        </div>
      </div>
    )}

      {/* Set Budget Modal */}
      {budgetModalOpen && (
        <div className="modal-backdrop" onClick={() => setBudgetModalOpen(false)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <div className="card-head"><h3>Set Category Budget</h3><button className="btn-ghost" onClick={() => setBudgetModalOpen(false)}>✕</button></div>
            <div className="grid-2-tight" style={{ marginBottom: 14 }}>
              <label className="field"><span>Category</span><select value={budgetCat} onChange={(e) => setBudgetCat(e.target.value)}>{tags.categories.map((c) => <option key={c} value={c}>{c}</option>)}</select></label>
              <label className="field"><span>Monthly Limit (₱)</span><input type="number" value={budgetLimit} onChange={(e) => setBudgetLimit(e.target.value)} placeholder="4000" autoFocus /></label>
            </div>
            <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
              <button className="btn-outline" onClick={() => setBudgetModalOpen(false)}>Cancel</button>
              <button className="btn-primary" onClick={() => {
                const lim = Number(budgetLimit);
                if (!budgetCat || !lim || lim <= 0) return;
                setBudgets((b) => ({ ...b, [budgetCat]: lim }));
                setBudgetLimit(""); setBudgetModalOpen(false);
              }}>Save Limit</button>
            </div>
          </div>
        </div>
      )}

      {/* Add Property Modal */}
      {propModalOpen && (
        <div className="modal-backdrop" onClick={() => setPropModalOpen(false)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <div className="card-head"><h3>Add Property / Asset</h3><button className="btn-ghost" onClick={() => setPropModalOpen(false)}>✕</button></div>
            <div className="grid-2-tight" style={{ marginBottom: 14 }}>
              <label className="field"><span>Property / Item</span><input type="text" value={propName} onChange={(e) => setPropName(e.target.value)} placeholder="Laptop, Phone..." autoFocus /></label>
              <label className="field"><span>Date of Acquisition</span><input type="date" value={propAcqDate} onChange={(e) => setPropAcqDate(e.target.value)} /></label>
              <label className="field"><span>Value Upon Acquisition (₱)</span><input type="number" value={propAcqVal} onChange={(e) => setPropAcqVal(e.target.value)} placeholder="35000" /></label>
              <label className="field"><span>Current Worth (₱)</span><input type="number" value={propWorth} onChange={(e) => setPropWorth(e.target.value)} placeholder="15000" /></label>
            </div>
            <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
              <button className="btn-outline" onClick={() => setPropModalOpen(false)}>Cancel</button>
              <button className="btn-primary" onClick={() => {
                const w = Number(propWorth);
                if (!propName.trim() || !w || w <= 0) return;
                setProperties((p) => [{ id: "pr" + Date.now(), name: propName.trim(), acquiredDate: propAcqDate, acquiredValue: Number(propAcqVal || w), worth: w }, ...p]);
                setPropName(""); setPropAcqDate(""); setPropAcqVal(""); setPropWorth(""); setPropModalOpen(false);
              }}>Save Property</button>
            </div>
          </div>
        </div>
      )}

      {/* Add Loan Modal */}
      {loanModalOpen && (
        <div className="modal-backdrop" onClick={() => setLoanModalOpen(false)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <div className="card-head"><h3>Add Loan</h3><button className="btn-ghost" onClick={() => setLoanModalOpen(false)}>✕</button></div>
            <div className="seg-control" style={{ marginBottom: 12 }}>
              <button type="button" className={`seg-btn ${loanDir === "lent" ? "active" : ""}`} onClick={() => setLoanDir("lent")}>Lent To</button>
              <button type="button" className={`seg-btn ${loanDir === "borrowed" ? "active" : ""}`} onClick={() => setLoanDir("borrowed")}>Borrowed From</button>
            </div>
            <div className="grid-2-tight" style={{ marginBottom: 14 }}>
              <label className="field"><span>Person</span><input type="text" value={loanPerson} onChange={(e) => setLoanPerson(e.target.value)} placeholder="Name..." autoFocus /></label>
              <label className="field"><span>Amount (₱)</span><input type="number" value={loanAmount} onChange={(e) => setLoanAmount(e.target.value)} placeholder="1000" /></label>
              <label className="field">
                <span>Linked Net Worth Account</span>
                <select value={loanAccount} onChange={(e) => setLoanAccount(e.target.value)}>
                  {accountOptions.map((acc) => (
                    <option key={acc} value={acc}>{acc}</option>
                  ))}
                </select>
              </label>
              <label className="field"><span>Note</span><input type="text" value={loanNote} onChange={(e) => setLoanNote(e.target.value)} placeholder="Reason..." /></label>
            </div>
            <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
              <button className="btn-outline" onClick={() => setLoanModalOpen(false)}>Cancel</button>
              <button className="btn-primary" onClick={() => {
                const amt = Number(loanAmount);
                if (!loanPerson.trim() || !amt || amt <= 0) return;
                setLoans((p) => [{ id: "ln" + Date.now(), person: loanPerson.trim(), direction: loanDir, amount: amt, date: activeDate, note: loanNote.trim(), settled: false, account: loanAccount }, ...p]);
                setLoanPerson(""); setLoanAmount(""); setLoanNote(""); setLoanModalOpen(false);
              }}>Save Loan</button>
            </div>
          </div>
        </div>
      )}

      {/* Loan Payment / Decrease Modal */}
      {loanPayTarget && (
        <div className="modal-backdrop" onClick={() => setLoanPayTarget(null)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <div className="card-head">
              <h3>{loanPayTarget.direction === "lent" ? "Receive Loan Payment" : "Pay Loan"} — {loanPayTarget.person}</h3>
              <button className="btn-ghost" onClick={() => setLoanPayTarget(null)}>✕</button>
            </div>
            <p className="sub" style={{ marginBottom: 12 }}>
              Remaining balance: <b>{fmtPhp(loanPayTarget.amount)}</b>
            </p>
            <div className="grid-2-tight" style={{ marginBottom: 14 }}>
              <label className="field">
                <span>Amount to Decrease (₱)</span>
                <input
                  type="number"
                  min={0}
                  max={loanPayTarget.amount}
                  value={loanPayAmount}
                  onChange={(e) => setLoanPayAmount(e.target.value)}
                  autoFocus
                />
              </label>
              <label className="field">
                <span>{loanPayTarget.direction === "lent" ? "Deposit To Account" : "Deduct From Account"}</span>
                <select value={loanPayAccount} onChange={(e) => setLoanPayAccount(e.target.value)}>
                  {accountOptions.map((acc) => (
                    <option key={acc} value={acc}>{acc}</option>
                  ))}
                </select>
              </label>
            </div>
            <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
              <button className="btn-outline" onClick={() => setLoanPayTarget(null)}>Cancel</button>
              <button
                className="btn-primary"
                onClick={() => {
                  const amt = Number(loanPayAmount);
                  if (!amt || amt <= 0) return;
                  const remaining = Math.max(0, loanPayTarget.amount - amt);
                  setLoans((prev) =>
                    prev.map((x) =>
                      x.id === loanPayTarget.id
                        ? { ...x, amount: remaining, settled: remaining === 0 }
                        : x
                    )
                  );
                  setTransactions((prev) => [
                    {
                      id: "tx" + Date.now(),
                      date: activeDate,
                      type: loanPayTarget.direction === "lent" ? "earning" : "spending",
                      amount: amt,
                      category: "Loan Payment",
                      source: loanPayAccount,
                      destination: loanPayTarget.person,
                      mode: loanPayAccount,
                      person: loanPayTarget.person,
                      note: `${loanPayTarget.direction === "lent" ? "Repayment from" : "Payment to"} ${loanPayTarget.person}`,
                    },
                    ...prev,
                  ]);
                  setLoanPayTarget(null);
                }}
              >
                Confirm &amp; Update Net Worth
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Reset Confirmation Modal */}
      {resetModalOpen && (
        <div className="modal-backdrop" onClick={() => setResetModalOpen(false)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <div className="card-head">
              <h3 style={{ color: "var(--red)" }}>Reset All Data to Zero</h3>
              <button className="btn-ghost" onClick={() => setResetModalOpen(false)}>✕</button>
            </div>
            <p className="sub" style={{ marginBottom: 12 }}>
              This will wipe all daily logs, transactions, and account balances to zero. To confirm, type <strong>Delete Daily Life Tracker</strong> below:
            </p>
            <input
              type="text"
              value={resetConfirmText}
              onChange={(e) => setResetConfirmText(e.target.value)}
              placeholder="Delete Daily Life Tracker"
              style={{ width: "100%", marginBottom: 14 }}
              autoFocus
            />
            <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
              <button className="btn-outline" onClick={() => setResetModalOpen(false)}>Cancel</button>
              <button
                className="btn-primary"
                style={{
                  background: "var(--red)",
                  opacity: resetConfirmText === "Delete Daily Life Tracker" ? 1 : 0.45,
                  cursor: resetConfirmText === "Delete Daily Life Tracker" ? "pointer" : "not-allowed",
                }}
                disabled={resetConfirmText !== "Delete Daily Life Tracker"}
                onClick={resetToZero}
              >
                Delete Everything
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Quick-Add Transaction Modal */}
      {quickModalOpen && (
        <div className="modal-backdrop" onClick={() => setQuickModalOpen(false)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <div className="card-head">
              <h3>Quick Add Transaction</h3>
              <button className="btn-ghost" onClick={() => setQuickModalOpen(false)}>✕</button>
            </div>

            <div className="seg-control" style={{ marginBottom: 14 }}>
              <button className={`seg-btn ${txDraft.type === "spending" ? "active" : ""}`} onClick={() => setTxDraft({ ...txDraft, type: "spending" })}>Spending</button>
              <button className={`seg-btn ${txDraft.type === "earning" ? "active" : ""}`} onClick={() => setTxDraft({ ...txDraft, type: "earning" })}>Earning</button>
            </div>

            <div className="grid-2-tight" style={{ marginBottom: 12 }}>
              <label className="field"><span>Date</span><input type="date" value={txDraft.date} onChange={(e) => setTxDraft({ ...txDraft, date: e.target.value })} /></label>
              <label className="field"><span>Amount (₱)</span><input type="number" step="0.01" value={txDraft.amount || ""} onChange={(e) => setTxDraft({ ...txDraft, amount: Number(e.target.value) })} placeholder="0.00" /></label>
              <label className="field"><span>From / To Whom</span><input type="text" value={txDraft.person} onChange={(e) => setTxDraft({ ...txDraft, person: e.target.value })} placeholder="Nanay, DOST, Self..." /></label>
              <label className="field"><span>Note</span><input type="text" value={txDraft.note} onChange={(e) => setTxDraft({ ...txDraft, note: e.target.value })} placeholder="Coffee, Tricycle..." /></label>
            </div>

            <div className="grid-2-tight" style={{ marginBottom: 12 }}>
              <label className="field">
                <span>Category</span>
                <select value={txDraft.category} onChange={(e) => setTxDraft({ ...txDraft, category: e.target.value })}>
                  {Array.from(new Set([txDraft.category, ...tags.categories])).filter(Boolean).map((c) => <option key={c} value={c}>{c}</option>)}
                </select>
              </label>
              <label className="field">
                <span>{txDraft.type === "spending" ? "Deduct From Account" : "Add To Account"}</span>
                <select value={txDraft.source} onChange={(e) => setTxDraft({ ...txDraft, source: e.target.value })}>
                  {accountOptions.map((s) => (
                    <option key={s} value={s}>{s}</option>
                  ))}
                </select>
              </label>
              <label className="field">
                <span>Location</span>
                <select value={txDraft.destination} onChange={(e) => setTxDraft({ ...txDraft, destination: e.target.value })}>
                  {Array.from(new Set([txDraft.destination, ...tags.destinations])).filter(Boolean).map((d) => <option key={d} value={d}>{d}</option>)}
                </select>
              </label>
              <label className="field">
                <span>Mode of Payment</span>
                <select value={txDraft.mode} onChange={(e) => setTxDraft({ ...txDraft, mode: e.target.value })}>
                  {accountOptions.map((m) => <option key={m} value={m}>{m}</option>)}
                </select>
              </label>
            </div>

            <div className="add-tag-row">
              <div className="seg-control">
                {(["categories", "sources", "destinations", "modes"] as (keyof typeof DEFAULT_TAGS)[]).map((g) => (
                  <button key={g} className={`seg-btn ${newTagGroup === g ? "active" : ""}`} onClick={() => setNewTagGroup(g)}>
                    {g === "modes" ? "mode of payment" : g === "destinations" ? "location" : g}
                  </button>
                ))}
              </div>
              <input type="text" value={newTagText} onChange={(e) => setNewTagText(e.target.value)} placeholder="New tag..." onKeyDown={(e) => { if (e.key === "Enter") addCustomTag(); }} />
              <button className="btn-outline" onClick={addCustomTag}>+ Add</button>
            </div>

            <button className="btn-primary full" style={{ marginTop: 14 }} onClick={() => addTransaction(true)}>
              Save Transaction
            </button>
          </div>
        </div>
      )}
    </div>
  );
}