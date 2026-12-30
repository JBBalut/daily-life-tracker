import * as XLSX from "xlsx";
import initSqlJs from "sql.js";
import type { DayLog } from "./ChartsDashboard";

function excelSerialToIso(serial: number): string {
  const utcDays = Math.floor(serial - 25569);
  const d = new Date(utcDays * 86400 * 1000);
  return d.toISOString().slice(0, 10);
}

function toNum(v: unknown): number | null {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "number") return Number.isFinite(v) ? v : null;
  const n = Number(String(v).replace(/,/g, "").trim());
  return Number.isFinite(n) ? n : null;
}

function toStr(v: unknown): string {
  return v === null || v === undefined ? "" : String(v).trim();
}

export interface ImportResult {
  mode: "replace" | "merge-sleep" | "merge-aw";
  days: DayLog[];
}

function emptyDay(date: string): DayLog {
  return {
    date, sleepIn: null, sleepOut: null, weight: null, sleep: null,
    inflow: 0, outflow: 0, outside: 0, work: 0, mobile: 0, pc: 0, gaming: 0,
    shower: 0, defecate: 0, cuomo: 0, alcohol: 0, shed: 0, topApp: "", highlight: "",
  };
}

const GAME_REGEX = /valorant|stardew|civilization|league of legends|genshin|minecraft|steam|cookie clicker/i;

export async function parseTrackerFile(file: File): Promise<ImportResult> {
  const lower = file.name.toLowerCase();

  // 1. Health Connect .db (SQLite)
  if (lower.endsWith(".db")) {
    const SQL = await initSqlJs({ locateFile: () => "/sql-wasm.wasm" });
    const buf = new Uint8Array(await file.arrayBuffer());
    const db = new SQL.Database(buf);
    const res = db.exec(
      "SELECT start_time, end_time, start_zone_offset, end_zone_offset FROM sleep_session_record_table ORDER BY start_time ASC"
    );
    db.close();

    const byDate = new Map<string, DayLog>();
    const rows = res[0]?.values || [];
    for (const r of rows) {
      const startMs = Number(r[0]);
      const endMs = Number(r[1]);
      const offsetSec = Number(r[3] ?? r[2] ?? 28800);
      if (!Number.isFinite(startMs) || !Number.isFinite(endMs) || endMs <= startMs) continue;

      const endLocal = new Date(endMs + offsetSec * 1000);
      const wakeDate = endLocal.toISOString().slice(0, 10);
      const wakeMidnightMs = Date.UTC(endLocal.getUTCFullYear(), endLocal.getUTCMonth(), endLocal.getUTCDate());
      const startLocalMs = startMs + offsetSec * 1000;
      const endLocalMs = endMs + offsetSec * 1000;

      const sleepMins = Math.round((endMs - startMs) / 60000);
      const sleepIn = Math.round((startLocalMs - wakeMidnightMs) / 60000);
      const sleepOut = Math.round((endLocalMs - wakeMidnightMs) / 60000);

      const prev = byDate.get(wakeDate) || emptyDay(wakeDate);
      byDate.set(wakeDate, {
        ...prev,
        sleep: (prev.sleep || 0) + sleepMins,
        sleepIn: prev.sleepIn ?? sleepIn,
        sleepOut: sleepOut,
      });
    }
    return { mode: "merge-sleep", days: Array.from(byDate.values()) };
  }

  // 2. JSON (either DayLog[] or ActivityWatch export)
  if (lower.endsWith(".json")) {
    const text = await file.text();
    const parsed = JSON.parse(text);
    if (Array.isArray(parsed)) {
      return { mode: "replace", days: parsed as DayLog[] };
    }

    // ActivityWatch bucket export: { buckets: { "aw-watcher-window_...": { events: [...] } } }
    if (parsed && typeof parsed === "object" && parsed.buckets) {
      const byDate = new Map<string, DayLog>();
      for (const [bName, bucket] of Object.entries<any>(parsed.buckets)) {
        if (!bName.includes("window") || !Array.isArray(bucket?.events)) continue;
        for (const ev of bucket.events) {
          const ts = ev.timestamp;
          const durSec = Number(ev.duration || 0);
          if (!ts || durSec <= 0) continue;
          const date = String(ts).slice(0, 10);
          const mins = Math.round(durSec / 60);
          const app = String(ev.data?.app || ev.data?.title || "");
          const prev = byDate.get(date) || emptyDay(date);
          prev.pc = (prev.pc || 0) + mins;
          if (!prev.appMinutes) prev.appMinutes = {};
          if (app) prev.appMinutes[app] = (prev.appMinutes[app] || 0) + mins;
          if (GAME_REGEX.test(app)) {
            prev.gaming = (prev.gaming || 0) + mins;
          }
          const topEntry = Object.entries(prev.appMinutes).sort((a, b) => b[1] - a[1])[0];
          if (topEntry) prev.topApp = topEntry[0];
          byDate.set(date, prev);
        }
      }
      return { mode: "merge-aw", days: Array.from(byDate.values()) };
    }

    throw new Error("Unsupported JSON format.");
  }

  // 3. Excel .xlsx / .xls
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });

  const quarterSheets = ["First Quarter", "Second Quarter", "Third Quarter", "Fourth Quarter"];
  const targetSheets = wb.SheetNames.filter((n) => quarterSheets.includes(n));
  const sheetsToRead = targetSheets.length > 0 ? targetSheets : wb.SheetNames;

  const byDate = new Map<string, DayLog>();

  for (const name of sheetsToRead) {
    const ws = wb.Sheets[name];
    const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, raw: true });
    for (const row of rows) {
      if (!Array.isArray(row)) continue;
      const rawDate = row[5];
      let iso = "";
      if (typeof rawDate === "number" && rawDate > 40000 && rawDate < 60000) {
        iso = excelSerialToIso(rawDate);
      } else if (typeof rawDate === "string" && /^\d{4}-\d{2}-\d{2}$/.test(rawDate.trim())) {
        iso = rawDate.trim();
      }
      if (!iso) continue;

      const vNum = toNum(row[21]);
      const is2027Layout = vNum === null && (toStr(row[21]) !== "" || toStr(row[24]) !== "");

      byDate.set(iso, {
        date: iso,
        sleepIn: toNum(row[6]),
        sleepOut: toNum(row[7]),
        weight: toNum(row[8]),
        sleep: toNum(row[9]),
        inflow: toNum(row[10]),
        outflow: toNum(row[11]),
        outside: toNum(row[12]),
        work: toNum(row[13]),
        mobile: toNum(row[14]),
        pc: toNum(row[15]),
        gaming: toNum(row[16]),
        shower: toNum(row[17]),
        defecate: toNum(row[18]),
        cuomo: toNum(row[19]),
        alcohol: toNum(row[20]),
        shed: is2027Layout ? 0 : vNum,
        topApp: is2027Layout ? toStr(row[21]) : toStr(row[22]),
        highlight: is2027Layout ? toStr(row[24]) : toStr(row[25]),
      });
    }
  }

  return { mode: "replace", days: Array.from(byDate.values()).sort((a, b) => a.date.localeCompare(b.date)) };
}
