import express from "express";
import cors from "cors";
import ExcelJS from "exceljs";
import path from "path";
import { fileURLToPath } from "url";
import { loadCatalog } from "./catalogLoader.js";
import multer from "multer";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static(path.join(__dirname, "public")));

let catalog = loadCatalog();
const upload = multer({ storage: multer.memoryStorage() });

// --- API catalogo (come già avevi)
app.get("/api/catalog/tubes", (req, res) => {
  res.json({ items: catalog.tubes || [] });
});

app.get("/api/catalog/fittings", (req, res) => {
  const { type, angle, OD, TH } = req.query;
  let items = catalog.fittings || [];
  if (type) items = items.filter((r) => r.itemType === type);
  if (angle) items = items.filter((r) => String(r.angle) === String(angle));
  if (OD) items = items.filter((r) => String(r.OD) === String(OD));
  if (TH) items = items.filter((r) => String(r.TH || "") === String(TH || ""));
  res.json({ items });
});

app.get("/api/catalog/complex", (req, res) => {
  const { type, OD1, TH1, OD2, TH2 } = req.query;
  let items = (catalog.complex || []).slice();
  if (type) items = items.filter((r) => r.itemType === type);
  if (OD1) items = items.filter((r) => String(r.OD1) === String(OD1));
  if (TH1)
    items = items.filter((r) => String(r.TH1 || "") === String(TH1 || ""));
  if (OD2) items = items.filter((r) => String(r.OD2) === String(OD2));
  if (TH2)
    items = items.filter((r) => String(r.TH2 || "") === String(TH2 || ""));
  res.json({ items });
});

app.get("/api/catalog/coaxial", (req, res) => {
  const { subtype, OD1, TH1, OD2, TH2 } = req.query;
  let items = (catalog.coaxial || []).slice();
  if (subtype) items = items.filter((r) => r.subtype === subtype);
  if (OD1) items = items.filter((r) => String(r.OD1) === String(OD1));
  if (TH1)
    items = items.filter((r) => String(r.TH1 || "") === String(TH1 || ""));
  if (OD2) items = items.filter((r) => String(r.OD2) === String(OD2));
  if (TH2)
    items = items.filter((r) => String(r.TH2 || "") === String(TH2 || ""));
  res.json({ items });
});

// ===== EXPORT EXCEL (con split Descrizione/Misura) =====
app.post("/api/export", async (req, res) => {
  try {
    const {
      rows = [],
      currency = "EUR",
      discountPercent = 0,
      transport,
      meta = {},
    } = req.body || {};

    const dp = Math.min(100, Math.max(0, Number(discountPercent) || 0)); // 0..100
    const tp = Math.max(0, Number(transport?.percent ?? 0)); // % trasporto

    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Offerta");

    // Intestazioni con nuova colonna C = Misura (mm)
    ws.columns = [
      { header: "POS", key: "pos", width: 8 }, // A
      { header: "Descrizione", key: "descr", width: 45 }, // B
      { header: "Misura (mm)", key: "misura", width: 16 }, // C (NUOVA)
      { header: "Codice", key: "code", width: 18 }, // D
      { header: "U.M.", key: "um", width: 8 }, // E
      { header: "Quantità", key: "qty", width: 10 }, // F
      { header: "Prezzo unitario base €/m o €/pz", key: "base", width: 24 }, // G
      { header: "Peso tubo", key: "peso", width: 12 }, // H
      { header: "Alloy surcharge in €/kg", key: "asKg", width: 20 }, // I
      { header: "Alloy surcharge in €/mt", key: "asM", width: 20 }, // J
      { header: "Prezzo unitario", key: "pu", width: 16 }, // K
      { header: "Valore riga", key: "tot", width: 16 }, // L
    ];

    // Larghezze specifiche identiche dove combaciano (aggiungo solo C con una larghezza “neutra”)
    ws.getColumn(1).width = 5.27; // A ≈ 65px
    ws.getColumn(2).width = 29.18; // B ≈ 328px
    ws.getColumn(3).width = 16; // C nuova
    ws.getColumn(4).width = 10.27; // D ≈ 120px (era la tua C)
    ws.getColumn(5).width = 5.91; // E ≈ 72px (era la tua D)
    for (let c = 7; c <= 11; c++) ws.getColumn(c).width = 9; // G..K ≈ 106px

    // Riga 1 riservata a meta/sconto: aggiungo una riga sopra gli header (ora header alla riga 2)
    ws.spliceRows(1, 0, []);

    // --- RIGA 1: metadati + SCONTO in O1 (col 15) come prima ---
    const richiesta = (meta.richiesta || "").trim();
    const cliente = (meta.cliente || "").trim();
    const cantiere = (meta.cantiere || "").trim();
    const pieces = [];
    if (richiesta) pieces.push(`Richiesta: ${richiesta}`);
    if (cliente) pieces.push(`Cliente: ${cliente}`);
    if (cantiere) pieces.push(`Cantiere: ${cantiere}`);
    let metaCol = 2; // B
    for (const txt of pieces) {
      ws.getCell(1, metaCol).value = txt;
      metaCol++;
    }
    ws.getCell(1, 15).value = `SCONTO: ${dp.toFixed(2)}%`; // O1
    ws.getCell(1, 15).font = { bold: true, color: { argb: "FFFF0000" } };

    // Header (riga 2) — centratura/wrap/altezza invariati
    const headerRow = ws.getRow(2);
    headerRow.alignment = {
      horizontal: "center",
      vertical: "middle",
      wrapText: true,
    };
    headerRow.height = 96.75;

    // Helper: split "Descrizione e misura" -> [descr, misura]
    function splitDescrAndMeasure(s) {
      const txt = (s || "").toString().trim();
      if (!txt) return { descr: "", misura: "" };
      // regola semplice e robusta: ultima occorrenza di " mm "
      const mmIdx = txt.toLowerCase().lastIndexOf(" mm ");
      if (mmIdx > -1) {
        return {
          descr: txt.slice(0, mmIdx).trim(),
          misura: txt.slice(mmIdx + 4).trim(), // dopo " mm "
        };
      }
      // fallback regex su pattern 12.7x1.24 finale
      const m = txt.match(/(.*)\s(\d+(?:[\.,]\d+)?x\d+(?:[\.,]\d+)?)\s*$/);
      if (m) return { descr: m[1].trim(), misura: m[2].trim() };
      return { descr: txt, misura: "" };
    }

    // === Dati righe (da riga 3)
    // === Dati righe (da riga 3)
    rows.forEach((item, idx) => {
      const isTube =
        item.itemType === "Tubes" || item.itemType === "Coassiali Tubes";
      const pos = (idx + 1) * 100;

      const original = item.description || "";
      const { descr, misura } = splitDescrAndMeasure(original);
      const misuraOut = misura ? `mm ${misura}` : "";

      const code = item.code || "";
      const um = isTube ? "mt" : "pz";
      const qty = Number(item.quantity || 0);
      const base = Number(
        (isTube ? item.basePricePerM : item.basePricePerPc) || 0
      );

      const peso = isTube ? Number(item.pesoKgM || 0) : null;
      const asKg = isTube ? Number(item.alloySurchargePerKg || 0) : null;
      const asM = isTube ? Number((asKg || 0) * (peso || 0)) : null;
      const pu = isTube ? base + (asM || 0) : base;
      const tot = pu * qty;

      ws.addRow({
        pos,
        descr,
        misura: misuraOut, // <-- "mm " davanti al numero
        code,
        um,
        qty,
        base,
        peso: isTube ? peso : "-",
        asKg: isTube ? asKg : "-",
        asM: isTube ? asM : "-",
        pu,
        tot,
      });
    });

    // Allineamenti/arrotondamenti (ora: F=6..L=12) + E e D
    // Allineamenti/arrotondamenti (ora: F=6..L=12) + E e D
    for (let i = 3; i <= ws.rowCount; i++) {
      ws.getCell(i, 6).alignment = { horizontal: "right" }; // F Quantità
      ws.getCell(i, 5).alignment = { horizontal: "center" }; // E U.M.

      for (let j = 7; j <= 12; j++) {
        // G..L
        const cell = ws.getCell(i, j);

        if (j === 8) {
          // H = Peso tubo -> 3 decimali effettivi (no arrotondamento a 2)
          if (typeof cell.value === "number") {
            cell.value =
              Math.round((cell.value + Number.EPSILON) * 1000) / 1000;
            cell.numFmt = "#,##0.000";
            cell.alignment = { horizontal: "right" };
          } else if (cell.value === "-") {
            cell.alignment = { horizontal: "center" };
          }
          continue;
        }

        // tutte le altre (G, I, J, K, L) restano a 2 decimali come prima
        if (typeof cell.value === "number") {
          cell.value = Math.round((cell.value + Number.EPSILON) * 100) / 100;
          cell.numFmt =
            j === 7 || j === 11 || j === 12 ? "€ #,##0.00" : "#,##0.00";
          cell.alignment = { horizontal: "right" };
        } else if (cell.value === "-") {
          cell.alignment = { horizontal: "center" };
        }
      }
    }

    // === Colonne M/N (come prima) ===
    ws.getCell(2, 13).value = "Prezzo Unitario Base DA LISTINO (€/m o €/pz)"; // M
    ws.getCell(2, 14).value = "TOTALE LORDO DA LISTINO"; // N
    ws.getColumn(13).width = ws.getColumn(7).width; // M come G
    ws.getColumn(14).width = ws.getColumn(12).width; // N come L

    // Copia G -> M (rosso) e L -> N (rosso) righe 3..end
    for (let i = 3; i <= ws.rowCount; i++) {
      const gVal = Number(ws.getCell(i, 7).value || 0); // G
      const lVal = Number(ws.getCell(i, 12).value || 0); // L

      const m = ws.getCell(i, 13);
      m.value = Math.round((gVal + Number.EPSILON) * 100) / 100;
      m.numFmt = "#,##0.00";
      m.alignment = { horizontal: "right" };
      m.font = { color: { argb: "FFFF0000" } };

      const n = ws.getCell(i, 14);
      n.value = Math.round((lVal + Number.EPSILON) * 100) / 100;
      n.numFmt = "#,##0.00";
      n.alignment = { horizontal: "right" };
      n.font = { color: { argb: "FFFF0000" } };
    }

    // === Applica sconto: M -> G (scontato), poi ricalcolo K e L ===
    for (let i = 3; i <= ws.rowCount; i++) {
      const um = String(ws.getCell(i, 5).value || "").toLowerCase(); // E
      const qty = Number(ws.getCell(i, 6).value || 0); // F

      const mVal = Number(ws.getCell(i, 13).value || 0); // M
      const gNew =
        Math.round((mVal * (1 - dp / 100) + Number.EPSILON) * 100) / 100;
      const cellG = ws.getCell(i, 7);
      cellG.value = gNew;
      cellG.numFmt = "€ #,##0.00";
      cellG.alignment = { horizontal: "right" };

      let kNew = gNew; // non tubi
      if (um === "mt") {
        // tubo: K = G (scontato) + J (AS €/mt)
        const jVal = Number(ws.getCell(i, 10).value || 0); // J
        kNew = gNew + jVal;
      }
      kNew = Math.round((kNew + Number.EPSILON) * 100) / 100;
      const cellK = ws.getCell(i, 11);
      cellK.value = kNew;
      cellK.numFmt = "€ #,##0.00";
      cellK.alignment = { horizontal: "right" };

      const lNew = Math.round((kNew * qty + Number.EPSILON) * 100) / 100;
      const cellL = ws.getCell(i, 12);
      cellL.value = lNew;
      cellL.numFmt = "€ #,##0.00";
      cellL.alignment = { horizontal: "right" };
    }

    // === Totali finali ===
    const dataStartRow = 3;
    const dataLastRow = ws.rowCount;

    // Altezza POS
    for (let r = dataStartRow; r <= dataLastRow; r++)
      ws.getRow(r).height = 31.5;

    const thinSide = { style: "thin", color: { argb: "FF000000" } };
    const setThinBorder = (cell) => {
      cell.border = {
        top: thinSide,
        left: thinSide,
        bottom: thinSide,
        right: thinSide,
      };
    };

    // Bordi intestazioni: A..L + M..N
    for (let c = 1; c <= 12; c++) setThinBorder(ws.getCell(2, c));
    setThinBorder(ws.getCell(2, 13));
    setThinBorder(ws.getCell(2, 14));

    // Bordi righe dati: A..L
    for (let r = dataStartRow; r <= dataLastRow; r++) {
      for (let c = 1; c <= 12; c++) setThinBorder(ws.getCell(r, c));
    }

    // 1) Totale Items ex works: unisco J..K (10..11) — Valore in L
    const r1 = dataLastRow + 1;
    ws.mergeCells(r1, 10, r1, 11); // J..K
    const cellJK1 = ws.getCell(r1, 10);
    cellJK1.value = "Totale Items\nex works";
    cellJK1.font = { bold: true };
    cellJK1.alignment = {
      horizontal: "center",
      vertical: "middle",
      wrapText: true,
    };
    ws.getRow(r1).height = 45;

    const cellL1 = ws.getCell(r1, 12);
    cellL1.value = {
      formula: `ROUND(SUM(L${dataStartRow}:L${dataLastRow}),2)`,
    };
    cellL1.numFmt = "€ #,##0.00";
    cellL1.font = { bold: true };
    cellL1.alignment = { horizontal: "right", vertical: "middle" };

    // N r1 (somma listino)
    const cellN1 = ws.getCell(r1, 14);
    cellN1.value = {
      formula: `ROUND(SUM(N${dataStartRow}:N${dataLastRow}),2)`,
    };
    cellN1.numFmt = "#,##0.00";
    cellN1.alignment = { horizontal: "right", vertical: "middle" };
    cellN1.font = { color: { argb: "FFFF0000" } };

    // 2) Imballo e trasporto — L = L(r1) * trasporto%
    const r2 = r1 + 1;
    ws.mergeCells(r2, 10, r2, 11);
    const cellJK2 = ws.getCell(r2, 10);
    cellJK2.value = "Imballo e trasporto";
    cellJK2.font = { bold: true };
    cellJK2.alignment = { horizontal: "center", vertical: "middle" };
    ws.getRow(r2).height = 45;

    const tpFrac = (tp / 100).toString().replace(",", ".");
    const cellL2 = ws.getCell(r2, 12);
    cellL2.value = { formula: `ROUND(${tpFrac}*L${r1},2)` };
    cellL2.numFmt = "€ #,##0.00";
    cellL2.alignment = { horizontal: "right", vertical: "middle" };
    cellL2.font = { bold: true };

    // 3) Totale f.co destino — L = L(r1) + L(r2)
    const r3 = r2 + 1;
    ws.mergeCells(r3, 10, r3, 11);
    const cellJK3 = ws.getCell(r3, 10);
    cellJK3.value = "Totale f.co destino";
    cellJK3.font = { bold: true };
    cellJK3.alignment = { horizontal: "center", vertical: "middle" };
    ws.getRow(r3).height = 45;

    const cellL3 = ws.getCell(r3, 12);
    cellL3.value = { formula: `ROUND(L${r1}+L${r2},2)` };
    cellL3.numFmt = "€ #,##0.00";
    cellL3.alignment = { horizontal: "right", vertical: "middle" };
    cellL3.font = { bold: true };

    // Bordi riquadri totali (J..K merge + L)
    for (const rr of [r1, r2, r3]) {
      for (let c = 10; c <= 11; c++) setThinBorder(ws.getCell(rr, c));
      setThinBorder(ws.getCell(rr, 12));
    }

    const buf = await wb.xlsx.writeBuffer();
    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );
    res.setHeader("Content-Disposition", 'attachment; filename="Offerta.xlsx"');
    return res.send(Buffer.from(buf));
  } catch (err) {
    console.error(err);
    return res.status(500).json({ error: "Errore in esportazione" });
  }
});

// Ricarica cataloghi
app.post("/api/reload", (req, res) => {
  catalog = loadCatalog();
  res.json({
    ok: true,
    counts: {
      tubes: catalog.tubes?.length || 0,
      fittings: catalog.fittings?.length || 0,
      complex: catalog.complex?.length || 0,
      coaxial: catalog.coaxial?.length || 0,
    },
  });
});

app.listen(3000, () => console.log("Server su http://localhost:3000"));

// ===== IMPORT EXCEL (compatibile con nuovo layout B=Descrizione, C=Misura) =====
app.post("/api/import", upload.single("file"), async (req, res) => {
  try {
    if (!req.file || !req.file.buffer) {
      return res.status(400).send("Nessun file caricato.");
    }
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(req.file.buffer);
    const ws = wb.getWorksheet("Offerta") || wb.worksheets[0];
    if (!ws) return res.json({ rows: [] });

    const rows = [];
    for (let r = 3; r <= ws.rowCount; r++) {
      const descrOnly = ws.getCell(r, 2).value; // B Descrizione
      const misura = ws.getCell(r, 3).value; // C Misura (mm)
      const um = String(ws.getCell(r, 5).value || "")
        .trim()
        .toLowerCase(); // E
      const qty = ws.getCell(r, 6).value; // F
      const base = ws.getCell(r, 7).value; // G
      const peso = ws.getCell(r, 8).value; // H
      const asKg = ws.getCell(r, 9).value; // I
      const pu = ws.getCell(r, 11).value; // K
      const tot = ws.getCell(r, 12).value; // L
      const cellJK = String(ws.getCell(r, 10).value || "").toLowerCase(); // J testo merge per “Totale Items”

      const emptyDescr =
        (descrOnly == null || String(descrOnly).trim() === "") &&
        (misura == null || String(misura).trim() === "");
      const numbersAllZero =
        Number(qty || 0) === 0 &&
        Number(pu || 0) === 0 &&
        Number(tot || 0) === 0;

      if ((emptyDescr && numbersAllZero) || cellJK.includes("totale items"))
        break;

      const code = ws.getCell(r, 4).value; // D
      const prezzoPieno = ws.getCell(r, 13).value; // M = Prezzo pieno (prima dello sconto)

      // Ricompongo description come prima per compatibilità totale col front-end
      const description = misura
        ? `${descrOnly} mm ${misura}`
        : String(descrOnly || "");

      rows.push({
        description,
        code: code ? String(code) : "",
        um,
        quantity: Number(qty || 0),
        base: Number(base || 0),
        peso: um === "mt" ? Number(peso || 0) : null,
        asKg: um === "mt" ? Number(asKg || 0) : null,
        unitPrice: Number(prezzoPieno || 0), // SEMPRE M
        pu_file: Number(pu || 0),
        tot_file: Number(tot || 0),
        prezzoPienoM: Number(prezzoPieno || 0),
        tot: Number(tot || 0),
        itemType: um === "mt" ? "Tubes" : "Imported",
      });
    }
    return res.json({ rows });
  } catch (err) {
    console.error(err);
    return res.status(500).send("Errore durante l'import.");
  }
});
