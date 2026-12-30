"use client";

import { useState } from "react";
import * as XLSX from "xlsx";

const endpoint = process.env.NEXT_PUBLIC_SALES_IMPORT_URL!;
const publicKey = process.env.NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY!;

const num = (v: any): number => {
  if (v == null || v === "") return 0;
  if (typeof v === "number") return Number.isFinite(v) ? v : 0;
  const s = String(v).trim().replace(/\s/g, "");
  if (s.includes(",") && s.includes(".")) return Number(s.replace(/\./g, "").replace(",", ".")) || 0;
  if (s.includes(",")) return Number(s.replace(",", ".")) || 0;
  return Number(s) || 0;
};

function parts(v: any): any {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return {
      y: v.getFullYear(),
      m: v.getMonth() + 1,
      d: v.getDate(),
      h: v.getHours(),
      mi: v.getMinutes(),
      s: v.getSeconds()
    };
  }

  if (typeof v === "number") {
    const p = XLSX.SSF.parse_date_code(v);
    if (p) return { y: p.y, m: p.m, d: p.d, h: p.H, mi: p.M, s: Math.floor(p.S) };
  }

  const s = String(v ?? "").trim();
  let m = s.match(/^(\d{1,2})-(\d{1,2})-(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);

  if (m) return {
    d: +m[1], m: +m[2], y: +m[3],
    h: +(m[4] || 0), mi: +(m[5] || 0), s: +(m[6] || 0)
  };

  m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$/);

  if (m) return {
    y: +m[1], m: +m[2], d: +m[3],
    h: +(m[4] || 0), mi: +(m[5] || 0), s: +(m[6] || 0)
  };

  return null;
}

const dstr = (v: any) => {
  const p = parts(v);
  return p
    ? String(p.y) + "-" + String(p.m).padStart(2, "0") + "-" + String(p.d).padStart(2, "0")
    : null;
};

const iso = (v: any, fb?: string) => {
  let p = parts(v);
  if (!p && fb) {
    const q = parts(fb);
    if (q) p = { ...q, h: 0, mi: 0, s: 0 };
  }

  return p
    ? String(p.y) + "-" + String(p.m).padStart(2, "0") + "-" + String(p.d).padStart(2, "0") +
      "T" + String(p.h).padStart(2, "0") + ":" + String(p.mi).padStart(2, "0") +
      ":" + String(p.s).padStart(2, "0") + "+07:00"
    : null;
};

const header = (rs: any[][], ks: string[]) =>
  rs.findIndex(r => ks.every(k => r.some(v => String(v ?? "").trim() === k)));

const meta = (rs: any[][], k: string) => {
  for (const r of rs.slice(0, 12)) {
    if (String(r[0] ?? "").trim() === k) return String(r[1] ?? "");
  }
  return null;
};

const period = (s: string | null) => {
  if (!s) return { start: null, end: null };
  const a = s.split(/\s+-\s+/);
  return { start: dstr(a[0]), end: dstr(a[1] ?? a[0]) };
};

const obj = (hs: string[], r: any[]) => {
  const o: Record<string, any> = {};
  hs.forEach((h, i) => {
    if (h) o[h] = r[i] ?? null;
  });
  return o;
};

const sum = (rs: any[][], i: number) =>
  i < 0 ? 0 : rs.reduce((a, r) => a + num(r[i]), 0);

const first = (rs: any[][], i: number) =>
  i < 0 ? null : (rs.find(r => r[i] != null && r[i] !== "")?.[i] ?? null);

async function send(payload: any) {
  const r = await fetch(endpoint, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${publicKey}`,
      apikey: publicKey,
      "Content-Type": "application/json"
    },
    body: JSON.stringify(payload)
  });

  const raw = await r.text();
  let d: any;

  try {
    d = JSON.parse(raw);
  } catch {
    d = { error: raw };
  }

  if (!r.ok || d.error) throw new Error(d.error || d.message || "Permintaan gagal");
  return d;
}

async function parseAndImport(
  file: File,
  onProgress: (v: number, s: string) => void
) {
  onProgress(3, "Membaca file di perangkat...");

  const bytes = await file.arrayBuffer();
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  const sha = Array.from(new Uint8Array(digest))
    .map(x => x.toString(16).padStart(2, "0"))
    .join("");

  const wb = XLSX.read(bytes, {
    type: "array",
    cellDates: false,
    dense: true,
    cellNF: false,
    cellStyles: false,
    cellHTML: false
  });

  const ws = wb.Sheets[wb.SheetNames[0]];
  if (!ws) throw new Error("Sheet Excel tidak ditemukan.");

  const rs = XLSX.utils.sheet_to_json(ws, {
    header: 1,
    raw: true,
    defval: null,
    blankrows: false
  }) as any[][];

  const rh = header(rs, ["Sales Number", "Bill Number", "Sales Type", "Branch", "Menu", "Qty"]);
  const dh = header(rs, ["Tanggal & Waktu", "ID Struk", "Status Pembayaran", "ID / Kode Outlet", "Nama Produk", "Jumlah Produk"]);

  if (rh < 0 && dh < 0) {
    throw new Error("Format file tidak dikenali. Pilih Sales Recap atau DTP Pawoon.");
  }

  const source = rh >= 0 ? "pawoon_sales_recap" : "pawoon_dtp";
  const hi = rh >= 0 ? rh : dh;
  const hs = (rs[hi] || []).map(v => String(v ?? "").trim());
  const pr = period(meta(rs, "Period") || meta(rs, "Tanggal"));
  const gen = meta(rs, "Generated");

  const begun = await send({
    action: "begin",
    source_system: source,
    filename: file.name,
    sha256: sha,
    file_size: file.size,
    generated_at: gen ? iso(gen) : null,
    period_start: pr.start,
    period_end: pr.end
  });

  const batch = begun.batch_id;

  if (begun.duplicate_file) {
    return {
      ok: true,
      duplicate_file: true,
      batch_id: batch,
      message: "File yang sama sudah pernah diimport.",
      source_system: source
    };
  }

  const groups = new Map<string, any>();
  let total = 0, ignored = 0, rejected = 0;

  for (let i = hi + 1; i < rs.length; i++) {
    const r = rs[i] || [];
    if (!r.some(v => v != null && v !== "")) continue;

    total++;
    const o = obj(hs, r);

    if (source === "pawoon_sales_recap") {
      const branch = String(o.Branch ?? "").trim();
      const typ = String(o["Sales Type"] ?? "").trim();
      const id = String(o["Sales Number"] ?? "").trim();

      if (!id || !branch || typ !== "Sales") {
        ignored++;
        continue;
      }

      if (branch.toUpperCase().includes("SARINAH")) {
        ignored++;
        continue;
      }

      const k = branch + "|" + id;

      if (!groups.has(k)) {
        groups.set(k, {
          store_alias: branch,
          source_transaction_id: id,
          source_status: typ,
          sales_type: typ,
          payment_method: o["Payment Method"],
          customer_name: o["Customer Name"],
          cashier_name: o.Waiter,
          order_channel: o["Visit Purpose"],
          business_date: dstr(o["Sales Date"]),
          transaction_at: iso(o["Sales Date Out"] ?? o["Sales Date In"], dstr(o["Sales Date"]) || undefined),
          gross_amount: 0,
          discount_amount: 0,
          service_charge: 0,
          tax_amount: 0,
          rounding_amount: 0,
          net_amount: 0,
          is_counted: true,
          source_first_row_number: i + 1,
          raw_header: o,
          items: [],
          _rows: []
        });
      }

      const g = groups.get(k);
      g._rows.push(r);

      g.items.push({
        source_line_number: i + 1,
        item_sku: o["Menu Code"],
        item_name: o["Custom Menu Name"] || o.Menu || "(Tanpa nama)",
        item_category: o["Menu Category Detail"] || o["Menu Category"],
        quantity: num(o.Qty),
        unit_price: num(o.Price),
        gross_amount: num(o.Subtotal),
        discount_amount: num(o.Discount) + num(o["Bill Discount"]),
        net_amount: num(o["Nett Sales"]),
        raw_data: o
      });
    } else {
      const outlet = String(o["ID / Kode Outlet"] ?? "").trim();
      const status = String(o["Status Pembayaran"] ?? "").trim();
      const id = String(o["ID Struk"] ?? "").trim();

      if (!id || !outlet || status !== "Success") {
        ignored++;
        continue;
      }

      if (outlet !== "OT-373919") {
        rejected++;
        continue;
      }

      if (!groups.has(id)) {
        groups.set(id, {
          store_alias: outlet,
          source_transaction_id: id,
          source_status: status,
          sales_type: o["Tipe Penjualan"],
          payment_status: status,
          payment_method: null,
          cashier_name: null,
          order_channel: o["Tipe Penjualan"],
          business_date: dstr(o["Tanggal & Waktu"]),
          transaction_at: iso(o["Tanggal & Waktu"]),
          gross_amount: 0,
          discount_amount: 0,
          service_charge: 0,
          tax_amount: 0,
          rounding_amount: 0,
          net_amount: 0,
          is_counted: true,
          source_first_row_number: i + 1,
          raw_header: o,
          items: [],
          _rows: []
        });
      }

      const g = groups.get(id);
      g._rows.push(r);

      g.items.push({
        source_line_number: i + 1,
        item_sku: o.SKU,
        item_name: o["Nama Produk"] || "(Tanpa nama)",
        item_category: o.Kategori,
        quantity: num(o["Jumlah Produk"]),
        unit_price: num(o["Harga Produk"]),
        gross_amount: num(o["Penjualan Kotor"]),
        discount_amount: num(o["Diskon Produk"]),
        net_amount: num(o["Penjualan Kotor"]) - num(o["Diskon Produk"]),
        raw_data: o
      });
    }

    if (i % 1000 === 0) {
      onProgress(8 + Math.round(i / rs.length * 28), "Membaca baris " + i + " dari " + rs.length + "...");
    }
  }

  const txs = Array.from(groups.values()).map(t => {
    const rows = t._rows;
    delete t._rows;

    if (source === "pawoon_sales_recap") {
      t.gross_amount = sum(rows, hs.indexOf("Subtotal"));
      t.discount_amount = sum(rows, hs.indexOf("Discount")) + sum(rows, hs.indexOf("Bill Discount"));
      t.service_charge = sum(rows, hs.indexOf("Service Charge"));
      t.tax_amount = sum(rows, hs.indexOf("Tax")) + sum(rows, hs.indexOf("VAT"));
      t.net_amount = sum(rows, hs.indexOf("Nett Sales"));
    } else {
      t.gross_amount = sum(rows, hs.indexOf("Penjualan Kotor"));
      t.discount_amount = sum(rows, hs.indexOf("Diskon Produk")) + num(first(rows, hs.indexOf("Diskon Transaksi")));
      t.service_charge = num(first(rows, hs.indexOf("Service Charge")));
      t.tax_amount = num(first(rows, hs.indexOf("Pajak")));
      t.rounding_amount = num(first(rows, hs.indexOf("Pembulatan")));
      t.net_amount = num(first(rows, hs.indexOf("Subtotal")));
      t.payment_method = first(rows, hs.indexOf("Metode Pembayaran"));
      t.cashier_name = first(rows, hs.indexOf("Kasir"));
    }

    return t;
  });

  let inserted = 0, dupes = 0, items = 0;

  for (let i = 0; i < txs.length; i += 50) {
    onProgress(
      40 + Math.round(i / Math.max(txs.length, 1) * 58),
      "Mengirim transaksi " + Math.min(i + 50, txs.length) + " dari " + txs.length + "..."
    );

    const q = await send({
      action: "chunk",
      batch_id: batch,
      transactions: txs.slice(i, i + 50)
    });

    inserted += Number(q.inserted_transactions || 0);
    dupes += Number(q.duplicate_transactions || 0);
    items += Number(q.inserted_items || 0);
  }

  await send({
    action: "finish",
    batch_id: batch,
    total_rows: total,
    accepted_rows: items,
    rejected_rows: rejected,
    duplicate_rows: dupes,
    total_transactions: inserted,
    error_summary: {
      ignored_rows: ignored,
      source,
      unique_transactions: txs.length
    },
    failed: false
  });

  onProgress(100, "Import selesai.");

  return {
    ok: true,
    batch_id: batch,
    source_system: source,
    imported_transactions: inserted,
    duplicate_transactions: dupes,
    imported_items: items,
    total_source_rows: total,
    ignored_rows: ignored,
    rejected_rows: rejected,
    period: pr,
    store_scope: source === "pawoon_sales_recap" ? "9 toko; Sarinah dilewati" : "Sarinah saja"
  };
}

export default function Home() {
  const [file, setFile] = useState<File | null>(null);
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState("");
  const [kind, setKind] = useState<"ok" | "error" | "">("");
  const [progress, setProgress] = useState(0);
  const [status, setStatus] = useState("");

  async function submit() {
    if (!file) return;

    setBusy(true);
    setMessage("");
    setKind("");
    setProgress(0);

    try {
      const result = await parseAndImport(file, (p, s) => {
        setProgress(p);
        setStatus(s);
      });

      setKind("ok");
      setMessage(JSON.stringify(result, null, 2));
    } catch (e: any) {
      setKind("error");
      setMessage(e?.message || "Terjadi kesalahan saat import.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <main className="wrap">
      <header className="brand">
        <div className="logo">BP</div>
        <div>
          <div className="brandname">BAKMI PIRING</div>
          <div className="sub">SALES DATA SYSTEM</div>
        </div>
        <div className="tag">INTERNAL USE</div>
      </header>

      <div className="eyebrow">OPERASIONAL · DATA PENJUALAN</div>
      <h1 className="h1">Sales Import</h1>

      <p className="intro">
        Masukkan laporan Pawoon ke database pusat. File dibaca di perangkat,
        lalu transaksi dikirim bertahap ke database agar proses lebih stabil.
      </p>

      <section className="panel">
        <div className="label">UNGGAH DATA PENJUALAN</div>
        <h2>Pilih file laporan</h2>

        <div className="drop">
          <div style={{ fontSize: 34 }}>⇧</div>
          <strong>Sales Recap atau DTP Sarinah</strong>
          <p className="hint">
            Pilih file Excel Pawoon format .xlsx atau .xls. File DTP Sarinah
            dan Sales Recap 9 toko didukung.
          </p>
          <input
            type="file"
            onChange={e => {
              setFile(e.target.files?.[0] || null);
              setMessage("");
              setKind("");
              setProgress(0);
            }}
          />
        </div>

        {file && (
          <p className="small">
            File dipilih: <strong>{file.name}</strong> · {(file.size / 1024 / 1024).toFixed(2)} MB
          </p>
        )}

        <button className="btn" disabled={!file || busy} onClick={submit}>
          {busy ? "Memproses..." : "Import ke Database"}
        </button>

        {busy && (
          <>
            <div className="progress">
              <div style={{ width: progress + "%" }} />
            </div>
            <p className="small">{status} ({progress}%)</p>
          </>
        )}

        {message && <div className={`msg ${kind}`}>{message}</div>}

        <p className="small">
          Sales Recap untuk 9 toko. DTP digunakan khusus untuk Sarinah.
          File identik akan ditolak sebagai duplikat.
        </p>
      </section>

      <div className="footer">BPIRING · SALES IMPORT · INTERNAL USE</div>
    </main>
  );
}
