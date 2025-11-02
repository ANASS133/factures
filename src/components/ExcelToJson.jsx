import { useState } from "react";
import * as XLSX from "xlsx";
import { jsPDF } from "jspdf";
import "../App.css";


function parseFrNumber(v) {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return Number.isFinite(v) ? v : 0;
  let s = String(v).trim();
  s = s.replace(/[\s\u00A0\u202F]/g, "");
  if (s.includes(",") && !s.includes(".")) s = s.replace(",", ".");
  s = s.replace(/(?<=\d),(?=\d{3}\b)/g, "");
  const n = Number(s);
  return Number.isFinite(n) ? n : 0;
}
const asNumber = (v) => parseFrNumber(v);
const toSafeString = (v) => (v === null || v === undefined ? "" : String(v));
const clean = (s) => String(s).replace(/\u00A0|\u202F/g, " "); // remove NBSPs

function normalizeIce(v) {
  const s = toSafeString(v).trim();
  if (!s) return "";
  if (/^\d+$/.test(s)) return s;
  if (!isNaN(Number(s))) {
    const m = s.match(/^(\d+)(?:\.(\d+))?e\+(\d+)$/i);
    if (m) {
      const int = m[1], frac = m[2] || "", exp = parseInt(m[3], 10);
      const digits = int + frac;
      const zeros = exp - frac.length;
      return zeros > 0 ? digits + "0".repeat(zeros) : digits.slice(0, exp);
    }
    return Math.trunc(Number(s)).toString();
  }
  return s.replace(/\D/g, "");
}

function formatDate(v) {
  if (!v) return "";
  try {
    const d = new Date(v);
    if (!isNaN(d)) {
      const dd = String(d.getDate()).padStart(2, "0");
      const mm = String(d.getMonth() + 1).padStart(2, "0");
      const yyyy = d.getFullYear();
      return `${dd}/${mm}/${yyyy}`;
    }
    const s = String(v);
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return `${m[3]}/${m[2]}/${m[1]}`;
    return s;
  } catch {
    return String(v);
  }
}

function keyed(row) {
  const m = {};
  Object.keys(row || {}).forEach((k) => (m[String(k).trim().toLowerCase()] = row[k]));
  return m;
}
function get(rowK, names) {
  for (const n of names) {
    const key = String(n).trim().toLowerCase();
    if (Object.prototype.hasOwnProperty.call(rowK, key)) return rowK[key];
  }
  return undefined;
}

// Check if a font family/style is available in the jsPDF instance
function hasFont(doc, family, style = "normal") {
  const list = doc.getFontList?.() || {};
  const styles = list[family];
  return Array.isArray(styles) ? styles.includes(style) : false;
}

/* ---------- Component ---------- */
export default function ExcelToInvoicePdf() {
  const [rows, setRows] = useState([]);
  const [error, setError] = useState("");

  async function onExcelChange(e) {
    setError("");
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const json = XLSX.utils.sheet_to_json(sheet, { defval: null, raw: false, dateNF: "yyyy-mm-dd" });
      setRows(json);
    } catch (err) {
      console.error(err);
      setError("Erreur lors de la lecture du fichier Excel (.xlsx/.xls/.csv)");
      setRows([]);
    }
  }

  function normalizeRow(r) {
    const rk = keyed(r);
    const client = get(rk, ["client", "client_name"]);
    const iceRaw = get(rk, ["ice"]);
    const facture = get(rk, ["facture", "facture_no", "facture n", "facture n°", "numero facture", "numéro facture"]);
    const date = get(rk, ["date", "date facture", "date_facture"]);
    const ref = get(rk, ["ref", "réf", "reference", "référence"]);
    const designation = get(rk, ["designation", "désignation", "designation article"]);
    const qteRaw = get(rk, ["qte", "quantité", "quantity"]);
    const puRaw = get(rk, ["pu", "pu_ht", "prix unitaire ht", "p.u. ht"]);

    const QTE = asNumber(qteRaw);
    const PU_HT = asNumber(puRaw);
    // Always compute values from inputs (ignore any precomputed columns in Excel)
    const HT = QTE * PU_HT;
    const TVA_RATE = 20;
    const TVA_AMOUNT = HT * (TVA_RATE / 100);
    const TTC = HT + TVA_AMOUNT;

    return {
      CLIENT_NAME: toSafeString(client),
      CLIENT_ICE: normalizeIce(iceRaw),
      FACTURE_NO: toSafeString(facture),
      DATE: formatDate(date),
      REF: toSafeString(ref),
      DESIGNATION: toSafeString(designation),
      QTE,
      PU_HT,
      MONTANT_HT: HT,
      TOTAL_HT: HT,
      TVA_RATE,
      TVA_AMOUNT,
      TOTAL_TTC: TTC,
      MODE_REGLEMENT: "",
    };
  }

  function eur(n) {
    return new Intl.NumberFormat("fr-FR", { minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(n || 0);
  }

  function buildPdf() {
    try {
      if (!Array.isArray(rows) || rows.length === 0) {
        console.warn("No rows to export.");
        return;
      }

      const doc = new jsPDF({ unit: "pt", format: "a4" });
      const pageW = doc.internal.pageSize.getWidth();
      const pageH = doc.internal.pageSize.getHeight();
      const M = 60;
      const line = (x1, y1, x2, y2) => doc.line(x1, y1, x2, y2);
      const textR = (s, x, y) => doc.text(String(s ?? ""), x, y, { align: "right" });
      const textC = (s, x, y) => doc.text(String(s ?? ""), x, y, { align: "center" });

      // Group rows by invoice id so same FACTURE_NO appears once
      const groups = (() => {
        const map = new Map();
        const order = [];
        rows.forEach((r) => {
          const n = normalizeRow(r);
          const key = toSafeString(n.FACTURE_NO) || `__AUTO__${order.length}`;
          if (!map.has(key)) {
            map.set(key, { header: n, items: [n] });
            order.push(key);
          } else {
            map.get(key).items.push(n);
          }
        });
        return order.map((k) => map.get(k));
      })();

      groups.forEach((invoice, i) => {
        if (i > 0) doc.addPage();
        const row = invoice.header;

        // ---------- Text Logo (centered, top) ----------
        const title = "FISATEX SARL";
        const subtitle = "Fabric Industrielle de Soie Acetate Textile";
        const titleY = M;
        doc.setFont("helvetica", "bold");
        doc.setFontSize(26);
        doc.text(title, pageW / 2, titleY, { align: "center" });

        if (hasFont(doc, "LucidaCalligraphyStd", "normal")) {
          doc.setFont("LucidaCalligraphyStd", "normal");
        } else {
          doc.setFont("times", "italic");
        }
        doc.setFontSize(12);
        doc.text(subtitle, pageW / 2, titleY + 22, { align: "center" });

        // reset default body font
        doc.setFont("helvetica", "normal");
        doc.setFontSize(12);

        // ---------- Header boxes (left: invoice meta, right: client) ----------
        const headerTopY = M + 48; // below logo/subtitle
        const gap = 12; // horizontal gap between boxes
        const availW = pageW - 2 * M; // full inner width
        let metaW = Math.min(280, Math.round(availW * 0.45));
        let clientW = availW - metaW - gap;
        if (clientW < 220) {
          clientW = 220;
          metaW = availW - clientW - gap;
          if (metaW < 200) metaW = 200; // reasonable minimum
        }

        const metaX = M;
        const metaY = headerTopY;
        const clientX = metaX + metaW + gap;
        const clientY = headerTopY;
        const metaH = 70;
        const clientH = 70;

        // Left meta box
        doc.setLineWidth(0.6);
        doc.roundedRect(metaX, metaY, metaW, metaH, 6, 6);
        doc.setFont("helvetica", "bold");
        doc.text("FACTURE N° :", metaX + 10, metaY + 22);
        doc.setFont("helvetica", "normal");
        doc.text(toSafeString(row.FACTURE_NO), metaX + 110, metaY + 22);
        doc.setFont("helvetica", "bold");
        doc.text("DATE FACTURE :", metaX + 10, metaY + 42);
        doc.setFont("helvetica", "normal");
        doc.text(toSafeString(row.DATE), metaX + 120, metaY + 42);

        // Right client box
        doc.setLineWidth(0.6);
        doc.roundedRect(clientX, clientY, clientW, clientH, 6, 6);
        doc.setFont("helvetica", "bold");
        // constrain client name to box width
        const clientName = toSafeString(row.CLIENT_NAME) || "Client";
        const nameLines = doc.splitTextToSize(clientName, clientW - 20);
        doc.text(nameLines, clientX + 10, clientY + 18);
        doc.setFont("helvetica", "normal");
        doc.text(`ICE : ${toSafeString(row.CLIENT_ICE)}`, clientX + 10, clientY + 50);

        // Auto-scaled item table (multiple items for same invoice)
        let wRef = 60, wDes = 230, wQty = 80, wPU = 100, wMontant = 110;
        const innerW = pageW - 2 * M - 40;
        const baseTotal = wRef + wDes + wQty + wPU + wMontant;
        const scale = Math.min(1, innerW / baseTotal);
        wRef *= scale; wDes *= scale; wQty *= scale; wPU *= scale; wMontant *= scale;

        // If there is remaining horizontal space, give it to the Réf column to make it longer
        let totalW = wRef + wDes + wQty + wPU + wMontant;
        const extra = innerW - totalW;
        if (extra > 0) {
          wRef += extra;
          totalW += extra;
        }
        // Place the table below the lower edge of the two header boxes
        const afterBoxesY = Math.max(metaY + metaH, clientY + clientH) + 16;
        const tableX = M + 20, tableY = afterBoxesY;
        const hHead = 24;

        doc.setFont("helvetica", "bold");
        doc.setLineWidth(0.8);
        doc.rect(tableX, tableY, totalW, hHead);
        doc.text("Réf", tableX + 10, tableY + 16);
        doc.text("Désignation", tableX + wRef + 10, tableY + 16);
        textC("Quantité", tableX + wRef + wDes + wQty / 2, tableY + 16);
        textC("P.U. HT", tableX + wRef + wDes + wQty + wPU / 2, tableY + 16);
        textC("Montant HT", tableX + wRef + wDes + wQty + wPU + wMontant / 2, tableY + 16);

        // Draw rows with dynamic height and extend column lines
        const startColsY = tableY;
        let curY = tableY + hHead;
        doc.setLineWidth(0.6);
        doc.setFont("helvetica", "normal");
        doc.setFontSize(11);

        let rowsAreaBottomY = curY;
        const lineH = 14;
        invoice.items.forEach((it) => {
          const ref = toSafeString(it.REF);
          const desLines = doc.splitTextToSize(toSafeString(it.DESIGNATION), wDes - 16);
          const nLines = Math.max(1, desLines.length);
          const rH = Math.max(20, nLines * lineH + 6);
          // row rect
          doc.rect(tableX, curY, totalW, rH);
          // texts
          doc.text(ref, tableX + 10, curY + 16);
          doc.text(desLines, tableX + wRef + 8, curY + 16);
          textC(String(it.QTE ?? 0), tableX + wRef + wDes + wQty / 2, curY + 16);
          textC(clean(eur(it.PU_HT)), tableX + wRef + wDes + wQty + wPU / 2, curY + 16);
          textC(clean(eur(it.MONTANT_HT)), tableX + wRef + wDes + wQty + wPU + wMontant / 2, curY + 16);
          // next
          curY += rH;
          rowsAreaBottomY = curY;
        });

        // Stretch table body to fill available vertical space up to the footer
        // Compute footer line Y the same way as in the footer block (2 lines)
        const footerLineGapCalc = 12;
        const footerLinesCountCalc = 2;
        const footerHeightCalc = footerLinesCountCalc * footerLineGapCalc;
        const yFooterLine = pageH - M - footerHeightCalc - 6;
        // Reserve space for gap above totals (14) + totals block height (22 + 26) + safety padding (12)
        const totalsHeaderH = 22;
        const totalsValuesH = 26;
        const preTotalsGap = 14;
        const safety = 12;
        const maxRowsBottom = yFooterLine - preTotalsGap - totalsHeaderH - totalsValuesH - safety;
        if (rowsAreaBottomY < maxRowsBottom) {
          const fillerH = maxRowsBottom - rowsAreaBottomY;
          doc.rect(tableX, rowsAreaBottomY, totalW, fillerH);
          rowsAreaBottomY = maxRowsBottom;
        }

        // Column lines spanning header + all rows
        line(tableX + wRef, startColsY, tableX + wRef, rowsAreaBottomY);
        line(tableX + wRef + wDes, startColsY, tableX + wRef + wDes, rowsAreaBottomY);
        line(tableX + wRef + wDes + wQty, startColsY, tableX + wRef + wDes + wQty, rowsAreaBottomY);
        line(tableX + wRef + wDes + wQty + wPU, startColsY, tableX + wRef + wDes + wQty + wPU, rowsAreaBottomY);

        // -------- Totals table (sum values) --------
        const totalsTop = rowsAreaBottomY + 14;
        const tX = tableX;
        const tW = totalW;
        const tHHeader = 22;
        const tHValues = 26;
        const c1 = tX + tW / 3;
        const c2 = tX + (2 * tW) / 3;

        doc.setLineWidth(0.8);
        doc.rect(tX, totalsTop, tW, tHHeader + tHValues);
        line(c1, totalsTop, c1, totalsTop + tHHeader + tHValues);
        line(c2, totalsTop, c2, totalsTop + tHHeader + tHValues);
        line(tX, totalsTop + tHHeader, tX + tW, totalsTop + tHHeader);

        // compute sums across items
        const sum = (arr, f) => arr.reduce((acc, x) => acc + (Number(f(x)) || 0), 0);
        const totalHTSum = sum(invoice.items, (x) => x.TOTAL_HT ?? x.MONTANT_HT);
        const tvaSum = sum(invoice.items, (x) => x.TVA_AMOUNT);
        const ttcSum = sum(invoice.items, (x) => x.TOTAL_TTC ?? (x.MONTANT_HT + x.TVA_AMOUNT));
        const rateSet = new Set(invoice.items.map((x) => x.TVA_RATE).filter((v) => v !== undefined && v !== null));
        const tvaLabel = rateSet.size === 1 ? `T.V.A. ${Array.from(rateSet)[0]}%` : "T.V.A.";

        doc.setFont("helvetica", "bold");
        textC("TOTAL H.T.", tX + tW / 6, totalsTop + 15);
        textC(tvaLabel, tX + tW / 2, totalsTop + 15);
        textC("TOTAL T.T.C.", tX + (5 * tW) / 6, totalsTop + 15);

        doc.setFont("helvetica", "normal");
        textC(clean(eur(totalHTSum)), tX + tW / 6, totalsTop + tHHeader + 18);
        textC(clean(eur(tvaSum)), tX + tW / 2, totalsTop + tHHeader + 18);
        doc.setFont("helvetica", "bold");
        textC(clean(eur(ttcSum)), tX + (5 * tW) / 6, totalsTop + tHHeader + 18);

        // ---- Bottom footer line + info (2 lines) ----
        doc.setFont("helvetica", "normal");
        doc.setFontSize(8.5);
        const footerLine1 = "CAPITAL DE 5.500.000 DH • Zone Industrielle d'El Jadida • B.P: 75 • Tél: 0523.34.31.78";
        const footerLine2 = "RC: 411 • CNSS: 2027606 • Patente: 42104695 • FC: 101396098 • I.F: 05700140 • Email: Fisatex@menara.ma";
        const lineGap = 12;
        const footerLinesCount = 2;
        const footerHeight = footerLinesCount * lineGap;
        const yLine = pageH - M - footerHeight - 6; // line just above footer text
        doc.setLineWidth(0.6);
        line(M, yLine, pageW - M, yLine);
        const yTextStart = yLine + 14;
        textC(footerLine1, pageW / 2, yTextStart);
        textC(footerLine2, pageW / 2, yTextStart + lineGap);
      });

      doc.save("invoices_per_row.pdf");
    } catch (err) {
      console.error("PDF build failed:", err);
    }
  }
return (
  <div
    style={{
      maxWidth: "720px",
      margin: "3rem auto",
      padding: "2.5rem",
      background: "#ffffff",
      borderRadius: "16px",
      boxShadow: "0 10px 30px rgba(0,0,0,0.06)",
      fontFamily: "'Segoe UI', Tahoma, Geneva, Verdana, sans-serif",
      textAlign: "center",
    }}
  >
    {/* Title */}
    <h2
      style={{
        fontSize: "1.9rem",
        fontWeight: 700,
        color: "#166534",
        marginBottom: "2rem",
      }}
    >
      Excel → Facture PDF
    </h2>

    {/* File Upload Section */}
    <div style={{ marginBottom: "1.5rem" }}>
      <input
        type="file"
        id="file-upload"
        accept=".xlsx,.xls,.csv"
        onChange={onExcelChange}
        style={{ display: "none" }}
      />
      <label
        htmlFor="file-upload"
        style={{
          display: "inline-block",
          padding: "12px 24px",
          backgroundColor: "#10b981",
          color: "#ffffff",
          borderRadius: "10px",
          fontWeight: 600,
          cursor: "pointer",
          fontSize: "1rem",
          transition: "all 0.3s ease",
          boxShadow: "0 6px 18px rgba(16, 185, 129, 0.4)",
        }}
        onMouseOver={(e) => {
          e.currentTarget.style.backgroundColor = "#0f9f72";
          e.currentTarget.style.transform = "translateY(-1px)";
          e.currentTarget.style.boxShadow = "0 8px 22px rgba(15, 159, 114, 0.5)";
        }}
        onMouseOut={(e) => {
          e.currentTarget.style.backgroundColor = "#10b981";
          e.currentTarget.style.transform = "translateY(0)";
          e.currentTarget.style.boxShadow = "0 6px 18px rgba(16, 185, 129, 0.4)";
        }}
      >
        📁 Choisir un fichier
      </label>

      {/* Optional error */}
      {error && (
        <div
          style={{
            color: "#dc2626",
            marginTop: "0.75rem",
            fontSize: "0.95rem",
          }}
        >
          {error}
        </div>
      )}
    </div>

    {/* File + Action Button */}
    {rows.length > 0 && (
      <>
        <div
          style={{
            marginBottom: "1.25rem",
            fontSize: "0.95rem",
            color: "#065f46",
          }}
        >
          {rows.length} ligne(s) chargée(s)
        </div>

        <button
          onClick={buildPdf}
          style={{
            background: "#10b981",
            color: "#ffffff",
            border: "none",
            padding: "14px 28px",
            borderRadius: "12px",
            fontSize: "1.1rem",
            fontWeight: "600",
            cursor: "pointer",
            boxShadow: "0 6px 18px rgba(16, 185, 129, 0.4)",
            transition: "background 0.3s ease, transform 0.2s ease, box-shadow 0.3s ease",
          }}
          onMouseOver={(e) => {
            e.currentTarget.style.background = "#0f9f72";
            e.currentTarget.style.transform = "translateY(-2px)";
            e.currentTarget.style.boxShadow = "0 8px 22px rgba(15, 159, 114, 0.5)";
          }}
          onMouseOut={(e) => {
            e.currentTarget.style.background = "#10b981";
            e.currentTarget.style.transform = "translateY(0)";
            e.currentTarget.style.boxShadow = "0 6px 18px rgba(16, 185, 129, 0.4)";
          }}
        >
          📄 Télécharger le PDF
        </button>
        
      </>
    )}
  </div>
);

}
