
import React, { useMemo, useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import { Card, CardContent } from "./components/ui/card";
import { Button } from "./components/ui/button";
import { Input } from "./components/ui/input";
import { Textarea } from "./components/ui/textarea";
import { Label } from "./components/ui/label";
import { Switch } from "./components/ui/switch";
import { Download, MessageSquare, Copy, Settings, Trash2 } from "lucide-react";

type Row = Record<string, string> & {
  __name?: string;
  __address?: string;
  __phone?: string;
  __edd?: string;
  __customMsg?: string;
  __reply?: string;
  __remark?: string;
};
type ColumnMap = { name: string; address: string; phone: string };

function onlyDigits(s: string) { let out = ""; for (const ch of s || "") { if (ch >= '0' && ch <= '9') out += ch; } return out; }
function normalizePhoneSG(raw: string, auto: boolean, cc = "65") {
  const d = onlyDigits(raw);
  if (!auto) return d;
  if (d.length === 8) return cc + d;
  if (d.startsWith("0")) { let i=0; while(i<d.length && d[i]==='0') i++; return cc + d.slice(i); }
  return d;
}
function fmtDate(d?: string) {
  if (!d) return "";
  try {
    const dt = new Date(d);
    if (Number.isNaN(dt.getTime())) return d;
    return new Intl.DateTimeFormat("en-SG", { day: "2-digit", month: "short", year: "numeric" }).format(dt);
  } catch { return d || ""; }
}
function encURI(s: string) { return encodeURIComponent(s); }

const DEFAULT_EN =
  "Hi {{name}}, this is a heads-up for your delivery. Estimated delivery date: {{edd}}. " +
  "If no one is home, the item will be left at your doorstep. " +
  "Address: {{address}}. Reply here if you need to reschedule. Thank you!";
const DEFAULT_ZH =
  "您好 {{name}}，这是您的派送通知。预计送达日期：{{edd}}。" +
  "若当日无人收货，我们将把包裹放置于门口。" +
  "地址：{{address}}。如需改期，请在此回复。谢谢！";

function renderTemplate(tpl: string, data: { name: string; address: string; edd: string }) {
  return (tpl || "")
    .replace(/{{\s*name\s*}}/gi, data.name || "")
    .replace(/{{\s*address\s*}}/gi, data.address || "")
    .replace(/{{\s*edd\s*}}/gi, data.edd || "");
}
function buildMessage(row: Row, columnMap: ColumnMap, opts: { lang: "EN"|"ZH"|"BOTH", tplEN: string, tplZH: string, defaultEDD: string }) {
  const name = (row[columnMap.name] || row.__name || "").trim();
  const address = (row[columnMap.address] || row.__address || "").trim();
  const edd = fmtDate(row.__edd || opts.defaultEDD);
  if (row.__customMsg && row.__customMsg.trim()) return row.__customMsg.trim();
  const en = (opts.tplEN || "").replace(/{{\s*name\s*}}/gi, name).replace(/{{\s*address\s*}}/gi, address).replace(/{{\s*edd\s*}}/gi, edd);
  const zh = (opts.tplZH || "").replace(/{{\s*name\s*}}/gi, name).replace(/{{\s*address\s*}}/gi, address).replace(/{{\s*edd\s*}}/gi, edd);
  if (opts.lang === "EN") return en;
  if (opts.lang === "ZH") return zh;
  return en + "\\n\\n" + zh;
}

function analyzeReply(replyRaw: string): string {
  const r = (replyRaw || "").toLowerCase();
  const tags: string[] = [];
  const noAtlEn = ["no atl","not atl","no authorize to leave","no authorise to leave","not authorized to leave","don't leave outside","do not leave outside","no safe drop","no safedrop","not at doorstep","don’t put outside","do not place at doorstep","no doorstep","pls don't leave outside","please don't leave outside","no leave outside"];
  const noAtlZh = ["不授权","不允","不可放外面","不要放在门口","不可留门口","不要放门口","不要放外","不可以放门口","不要放在外面"];
  const reschedEn = ["reschedule","re-schedule","another day","change date","change day","arrange another","next week","next day","deliver tomorrow","deliver another day","new date"];
  const reschedZh = ["改期","改天","改时间","换一天","重新安排","另一天","改到","延后"];
  const hit = (arr: string[]) => arr.some(k => r.includes(k));
  if (hit(noAtlEn) || hit(noAtlZh)) tags.push("No ATL");
  if (hit(reschedEn) || hit(reschedZh)) tags.push("Reschedule");
  return tags.join("; ");
}

export default function App() {
  const [rawRows, setRawRows] = useState<Row[]>([]);
  const [columnMap, setColumnMap] = useState<ColumnMap>({ name: "name", address: "address", phone: "phone" });
  const [defaultEDD, setDefaultEDD] = useState<string>("");
  const [language, setLanguage] = useState<"EN"|"ZH"|"BOTH">("BOTH");
  const [lockBilingual, setLockBilingual] = useState<boolean>(true);
  const [autoPrependSG, setAutoPrependSG] = useState<boolean>(true);
  const [tplEN, setTplEN] = useState<string>(DEFAULT_EN);
  const [tplZH, setTplZH] = useState<string>(DEFAULT_ZH);
  const [showAdvanced, setShowAdvanced] = useState<boolean>(false);
  const [gsUrl, setGsUrl] = useState<string>("");

  const examplesCSV = useMemo(() =>
    "name,address,phone\\n" +
    "Tan Wei Ming,123 Orchard Road #05-12,6591234567\\n" +
    "陈小明,888 Jurong West Street 52 #12-345,+65 8123 4567", []);

  const hasRows = rawRows.length > 0;

  function loadFromExcelOrCSV(file: File) {
    const lower = file.name.toLowerCase();
    if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
      const reader = new FileReader();
      reader.onload = (evt) => {
        const data = new Uint8Array(evt.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: "array" });
        const first = wb.SheetNames[0];
        const ws = wb.Sheets[first];
        const json: any[] = XLSX.utils.sheet_to_json(ws, { defval: "" });
        const normalized = json.map((r) => {
          const lowered: any = {};
          Object.keys(r).forEach((k) => (lowered[k.trim().toLowerCase()] = r[k]));
          return { ...lowered, __name: lowered["name"], __address: lowered["address"], __phone: lowered["phone"], __edd: "" } as Row;
        });
        setRawRows(normalized);
      };
      reader.readAsArrayBuffer(file);
      return true;
    }
    Papa.parse<Row>(file, {
      header: true,
      skipEmptyLines: true,
      transformHeader: (h) => h.trim().toLowerCase(),
      complete: (res) => {
        const rows = (res.data || []).map((r: Row) => ({ ...r, __name: r["name"], __address: r["address"], __phone: r["phone"], __edd: "" }));
        setRawRows(rows);
      },
    });
    return true;
  }

  function handleFile(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    loadFromExcelOrCSV(file);
  }

  function handleImportReplies(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    const apply = (pairs: { phone: string; reply: string }[]) => {
      const next = [...rawRows];
      const idx = new Map<string, number[]>();
      next.forEach((r, i) => {
        const key = normalizePhoneSG(r.__phone || r["phone"] || "", true, "65");
        if (!idx.has(key)) idx.set(key, []);
        idx.get(key)!.push(i);
      });
      for (const p of pairs) {
        const key = normalizePhoneSG(p.phone, true, "65");
        const hits = idx.get(key) || [];
        for (const i of hits) {
          next[i].__reply = p.reply;
          next[i].__remark = analyzeReply(p.reply);
        }
      }
      setRawRows(next);
    };

    if (file.name.toLowerCase().endsWith(".xlsx") || file.name.toLowerCase().endsWith(".xls")) {
      const reader = new FileReader();
      reader.onload = (evt) => {
        const data = new Uint8Array(evt.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: "array" });
        const first = wb.SheetNames[0];
        const ws = wb.Sheets[first];
        const json: any[] = XLSX.utils.sheet_to_json(ws, { defval: "" });
        const pairs = json.map((r) => ({ phone: String(r.phone || r["Phone"] || r["PHONE"] || ""), reply: String(r.reply || r["Reply"] || r["REPLY"] || "") }));
        apply(pairs);
      };
      reader.readAsArrayBuffer(file);
      return;
    }

    Papa.parse(file, {
      header: true,
      skipEmptyLines: true,
      transformHeader: (h) => h.trim().toLowerCase(),
      complete: (res: any) => {
        const pairs = (res.data || []).map((r: any) => ({ phone: String(r["phone"] || ""), reply: String(r["reply"] || "") }));
        apply(pairs);
      },
    });
  }

  function clearAll() { setRawRows([]); }

  const processed = useMemo(() => {
    const langEffective = lockBilingual ? "BOTH" : language;
    return rawRows.map((row) => {
      const phone = normalizePhoneSG(row[columnMap.phone] || row.__phone || "", autoPrependSG, "65");
      const msg = buildMessage(row, columnMap, { lang: langEffective as any, tplEN, tplZH, defaultEDD });
      const wa = phone ? `https://wa.me/${phone}?text=${encURI(msg)}` : "";
      return { row, phone, msg, wa };
    });
  }, [rawRows, columnMap, language, tplEN, tplZH, defaultEDD, lockBilingual, autoPrependSG]);

  function exportCSV() {
    const csv = Papa.unparse(rawRows.map(r => ({
      name: r.__name ?? r.name ?? "",
      address: r.__address ?? r.address ?? "",
      phone: r.__phone ?? r.phone ?? "",
      edd: r.__edd ?? "",
      reply: r.__reply ?? "",
      remark: r.__remark ?? "",
      custom_message: r.__customMsg ?? "",
    })));
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a"); a.href=url; a.download=`delivery-notifier-${Date.now()}.csv`; a.click(); URL.revokeObjectURL(url);
  }

  function exportXLSX() {
    const rows = rawRows.map(r => ({
      name: r.__name ?? r.name ?? "",
      address: r.__address ?? r.address ?? "",
      phone: r.__phone ?? r.phone ?? "",
      edd: r.__edd ?? "",
      reply: r.__reply ?? "",
      remark: r.__remark ?? "",
      custom_message: r.__customMsg ?? "",
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "manifest");
    XLSX.writeFile(wb, `delivery-notifier-${Date.now()}.xlsx`);
  }

  return (
    <div className="min-h-screen w-full bg-slate-50 p-6">
      <div className="mx-auto max-w-6xl">
        <header className="mb-6 flex items-center justify-between">
          <div>
            <h1 className="text-2xl font-semibold">Delivery Notifier</h1>
            <p className="text-slate-600">Upload manifest → WhatsApp messages (EN/中文), capture replies, auto-tag <span className="font-medium">No ATL</span> / <span className="font-medium">Reschedule</span>.</p>
          </div>
          <div className="flex gap-2">
            <Button onClick={() => {
              const blob = new Blob([`name,address,phone\nTan Wei Ming,123 Orchard Road #05-12,6591234567\n陈小明,888 Jurong West Street 52 #12-345,+65 8123 4567`], { type: "text/csv;charset=utf-8;" });
              const url = URL.createObjectURL(blob);
              const a = document.createElement("a"); a.href = url; a.download = "manifest-sample.csv"; a.click(); URL.revokeObjectURL(url);
            }} variant="outline">
              <Download className="mr-2 h-4 w-4" /> Sample CSV
            </Button>
            <Button variant="destructive" onClick={clearAll} disabled={!rawRows.length}>
              <Trash2 className="mr-2 h-4 w-4" /> Reset
            </Button>
          </div>
        </header>

        <Card className="mb-6">
          <CardContent className="p-6">
            <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
              <div className="md:col-span-2">
                <Label>Upload Manifest (CSV or Excel)</Label>
                <Input type="file" accept=".csv,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel" onChange={handleFile} className="mt-2" />
                <p className="mt-2 text-sm text-slate-500">Columns: <span className="font-medium">name</span>, <span className="font-medium">address</span>, <span className="font-medium">phone</span>.</p>

                <div className="mt-4 grid grid-cols-1 gap-2 md:grid-cols-3">
                  <div className="md:col-span-2">
                    <Label>Import from Google Sheets (public/anyone-with-link)</Label>
                    <div className="mt-2 flex gap-2">
                      <Input placeholder="Paste Google Sheets URL or direct CSV link" value={gsUrl} onChange={(e) => setGsUrl(e.target.value)} />
                      <Button type="button" onClick={async () => {
                        try {
                          let url = gsUrl.trim();
                          if (!url) return;
                          const match = url.match(/https?:\/\/docs\.google\.com\/spreadsheets\/d\/([^\/]+)\/.*?(?:[#?].*?gid=(\d+))?/);
                          if (match) {
                            const id = match[1];
                            const gid = match[2] || "0";
                            url = `https://docs.google.com/spreadsheets/d/${id}/export?format=csv&gid=${gid}`;
                          }
                          Papa.parse<Row>(url, {
                            download: true, header: true, skipEmptyLines: true,
                            transformHeader: (h) => h.trim().toLowerCase(),
                            complete: (res) => {
                              const rows = (res.data || []).map((r: Row) => ({ ...r, __name: r["name"], __address: r["address"], __phone: r["phone"], __edd: "" }));
                              setRawRows(rows);
                            },
                            error: () => alert("Failed to fetch. Make sure the sheet is public or Anyone-with-link."),
                          });
                        } catch { alert("Import failed. Check the link and sharing settings."); }
                      }}>Import</Button>
                    </div>
                    <p className="mt-2 text-xs text-slate-500">Tip: Google Sheets → Share → Anyone with the link (Viewer). We auto-convert to CSV export.</p>
                  </div>
                  <div>
                    <Label>Replies Import (optional)</Label>
                    <div className="mt-2 flex items-center gap-2">
                      <Input type="file" accept=".csv,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel" onChange={handleImportReplies} />
                    </div>
                    <p className="mt-2 text-xs text-slate-500">Columns: <span className="font-medium">phone</span>, <span className="font-medium">reply</span>. Matches by normalized phone.</p>
                  </div>
                </div>
              </div>
              <div>
                <Label>Default Estimated Delivery Date (EDD)</Label>
                <Input type="date" className="mt-2" value={defaultEDD} onChange={(e) => setDefaultEDD(e.target.value)} />
                <p className="mt-2 text-sm text-slate-500">You can override EDD per row later.</p>
              </div>
            </div>
          </CardContent>
        </Card>

        <Card className="mb-6">
          <CardContent className="p-6">
            <div className="grid grid-cols-1 gap-6 md:grid-cols-4">
              <div>
                <Label>Customer Name Column</Label>
                <Input placeholder="name" value={columnMap.name} onChange={(e) => setColumnMap({ ...columnMap, name: e.target.value })} className="mt-2" />
              </div>
              <div>
                <Label>Address Column</Label>
                <Input placeholder="address" value={columnMap.address} onChange={(e) => setColumnMap({ ...columnMap, address: e.target.value })} className="mt-2" />
              </div>
              <div>
                <Label>Phone Column</Label>
                <Input placeholder="phone" value={columnMap.phone} onChange={(e) => setColumnMap({ ...columnMap, phone: e.target.value })} className="mt-2" />
              </div>
              <div>
                <Label>Message Language</Label>
                <select className="mt-2 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm disabled:bg-slate-100" value={language} onChange={(e)=>setLanguage(e.target.value as any)} disabled={lockBilingual}>
                  <option value="EN">English</option>
                  <option value="ZH">中文</option>
                  <option value="BOTH">Both</option>
                </select>
                <div className="mt-3 flex items-center gap-3">
                  <Switch id="lockbi" checked={lockBilingual} onCheckedChange={setLockBilingual} />
                  <Label htmlFor="lockbi" className="cursor-pointer">Lock bilingual (EN + 中文)</Label>
                </div>
                <div className="mt-3 flex items-center gap-3">
                  <Switch id="sgprefix" checked={autoPrependSG} onCheckedChange={setAutoPrependSG} />
                  <Label htmlFor="sgprefix" className="cursor-pointer">Auto‑prepend <span className="font-mono">65</span> for SG numbers</Label>
                </div>
              </div>
            </div>

            <div className="mt-6 flex items-center gap-3">
              <Switch id="advanced" checked={showAdvanced} onCheckedChange={setShowAdvanced} />
              <Label htmlFor="advanced" className="cursor-pointer">Show template customization</Label>
            </div>

            {showAdvanced && (
              <div className="mt-4 grid grid-cols-1 gap-6 md:grid-cols-2">
                <div>
                  <Label>English Template</Label>
                  <Textarea className="mt-2" rows={6} value={tplEN} onChange={(e) => setTplEN(e.target.value)} />
                  <p className="mt-2 text-xs text-slate-500">Placeholders: {"{{name}}"}, {"{{address}}"}, {"{{edd}}"}</p>
                </div>
                <div>
                  <Label>中文模板</Label>
                  <Textarea className="mt-2" rows={6} value={tplZH} onChange={(e) => setTplZH(e.target.value)} />
                  <p className="mt-2 text-xs text-slate-500">可用占位符： {"{{name}}"}，{"{{address}}"}，{"{{edd}}"}</p>
                </div>
              </div>
            )}
          </CardContent>
        </Card>

        <Card>
          <CardContent className="p-0">
            <div className="overflow-x-auto">
              <table className="min-w-full table-auto text-sm">
                <thead className="bg-slate-100 text-slate-700">
                  <tr>
                    <th className="px-4 py-3 text-left">#</th>
                    <th className="px-4 py-3 text-left">Name</th>
                    <th className="px-4 py-3 text-left">Address</th>
                    <th className="px-4 py-3 text-left">Phone</th>
                    <th className="px-4 py-3 text-left">EDD</th>
                    <th className="px-4 py-3 text-left">Reply (paste)</th>
                    <th className="px-4 py-3 text-left">Remark (auto)</th>
                    <th className="px-4 py-3 text-left">Message Preview</th>
                    <th className="px-4 py-3 text-left">Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {processed.length === 0 && (
                    <tr>
                      <td colSpan={9} className="px-4 py-10 text-center text-slate-500">
                        Upload CSV/Excel or import from Google Sheets to start.
                      </td>
                    </tr>
                  )}

                  {processed.map(({ row, phone, msg, wa }, idx) => (
                    <tr key={idx} className="border-b align-top">
                      <td className="px-4 py-3 text-slate-500">{idx + 1}</td>
                      <td className="px-4 py-3 w-[14rem]">
                        <Input value={row.__name ?? row[columnMap.name] ?? ""}
                          onChange={(e) => { const next=[...rawRows]; next[idx].__name = e.target.value; setRawRows(next); }} />
                      </td>
                      <td className="px-4 py-3 w-[20rem]">
                        <Textarea rows={2} value={row.__address ?? row[columnMap.address] ?? ""}
                          onChange={(e) => { const next=[...rawRows]; next[idx].__address = e.target.value; setRawRows(next); }} />
                      </td>
                      <td className="px-4 py-3 w-[12rem]">
                        <Input value={row.__phone ?? row[columnMap.phone] ?? ""}
                          onChange={(e) => { const next=[...rawRows]; next[idx].__phone = e.target.value; setRawRows(next); }} />
                        <p className="mt-1 text-[11px] text-slate-500">E.g., 81234567, 081234567, 6581234567, or +65 81234567</p>
                      </td>
                      <td className="px-4 py-3 w-[12rem]">
                        <Input type="date" value={row.__edd ?? ""}
                          onChange={(e) => { const next=[...rawRows]; next[idx].__edd = e.target.value; setRawRows(next); }} />
                        <p className="mt-1 text-[11px] text-slate-500">Default: {defaultEDD ? fmtDate(defaultEDD) : "—"}</p>
                      </td>
                      <td className="px-4 py-3 w-[18rem]">
                        <Textarea rows={3} value={row.__reply ?? ""} placeholder="Paste customer's WhatsApp reply here"
                          onChange={(e) => { const next=[...rawRows]; next[idx].__reply = e.target.value; next[idx].__remark = analyzeReply(e.target.value); setRawRows(next); }} />
                        <p className="mt-1 text-[11px] text-slate-500">Auto-detects “No ATL” or “Reschedule”.</p>
                      </td>
                      <td className="px-4 py-3 w-[12rem] align-middle">
                        <div className="rounded-md border bg-white p-2 text-sm min-h-[44px]">{row.__remark || "—"}</div>
                      </td>
                      <td className="px-4 py-3">
                        <Textarea rows={4} value={row.__customMsg ?? msg}
                          onChange={(e) => { const next=[...rawRows]; next[idx].__customMsg = e.target.value; setRawRows(next); }} />
                        <div className="mt-1 text-[11px] text-slate-500">Edit to override the template for this recipient.</div>
                      </td>
                      <td className="px-4 py-3 w-[12rem]">
                        <div className="flex flex-col gap-2">
                          <Button size="sm" onClick={() => { if (wa) window.open(wa, "_blank"); }} disabled={!wa}>
                            <MessageSquare className="mr-2 h-4 w-4" /> Open WhatsApp
                          </Button>
                          <Button size="sm" variant="outline" onClick={async () => { await navigator.clipboard.writeText(msg); alert("Message copied to clipboard"); }}>
                            <Copy className="mr-2 h-4 w-4" /> Copy Message
                          </Button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            {processed.length > 0 && (
              <div className="flex items-center justify-between gap-4 p-4">
                <div className="text-sm text-slate-600">{processed.length} rows loaded</div>
                <div className="flex gap-2">
                  <Button variant="outline" onClick={exportCSV}>
                    <Download className="mr-2 h-4 w-4" /> Export CSV
                  </Button>
                  <Button variant="outline" onClick={exportXLSX}>
                    <Download className="mr-2 h-4 w-4" /> Export Excel (.xlsx)
                  </Button>
                </div>
              </div>
            )}
          </CardContent>
        </Card>

        <div className="mt-6 grid gap-4 rounded-2xl bg-white p-6 shadow">
          <div className="flex items-center gap-2">
            <Settings className="h-4 w-4" />
            <h2 className="text-base font-semibold">Tips & Setup</h2>
          </div>
          <ul className="list-disc pl-5 text-sm text-slate-700">
            <li>Phones normalized to international format (toggle auto‑prepend 65 for 8‑digit locals).</li>
            <li>Paste customer replies or import a Replies CSV/Excel with columns: <code>phone, reply</code>. We will auto-tag remarks.</li>
            <li>Remarks supported: <b>No ATL</b> (no authorize to leave), <b>Reschedule</b> (date change request).</li>
            <li>Export includes <code>reply</code> and <code>remark</code> for admin/drivers.</li>
          </ul>
        </div>
      </div>
    </div>
  );
}
