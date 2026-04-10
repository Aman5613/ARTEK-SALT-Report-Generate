import { useState, useRef } from "react";
import jsPDF from "jspdf";
import html2canvas from "html2canvas";
import { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, BorderStyle, ImageRun } from "docx";
import { saveAs } from "file-saver";
import ReportHeader from "../components/ReportHeader";

/* ──────────────────────────────────────────
   Helpers
────────────────────────────────────────── */

/** Parse a native date-input value (YYYY-MM-DD) → "DD.MM.YY" */
const nativeToDisplay = (v) => {
  if (!v) return "";
  const [y, m, d] = v.split("-");
  return `${d}.${m}.${y.slice(2)}`;
};

/** Parse display value "DD.MM.YY" → native input value "20YY-MM-DD" */
const displayToNative = (v) => {
  if (!v) return "";
  const parts = v.split(".");
  if (parts.length !== 3) return "";
  const [d, m, yy] = parts;
  return `20${yy}-${m.padStart(2, "0")}-${d.padStart(2, "0")}`;
};

/* ──────────────────────────────────────────
   Default / initial state
────────────────────────────────────────── */
const DEFAULT_ROWS = [
  { date: "26.03.26", hours: "0",   observation: "As it is",                         result: "Ok",    bold: false },
  { date: "27.03.26", hours: "24",  observation: "No white rust observed",            result: "Ok",    bold: false },
  { date: "28.03.26", hours: "48",  observation: "No white rust observed",            result: "Ok",    bold: false },
  { date: "30.03.26", hours: "72",  observation: "No white rust observed",            result: "Ok",    bold: false },
  { date: "31.03.26", hours: "96",  observation: "No white rust observed",            result: "Ok",    bold: false },
  { date: "01.04.26", hours: "120", observation: "No white rust observed",            result: "Ok",    bold: false },
  { date: "02.04.26", hours: "144", observation: "White rust observed & no red rust", result: "…..", bold: true  },
  { date: "03.04.26", hours: "168", observation: "White rust observed & no red rust", result: "…..", bold: true  },
  { date: "04.04.26", hours: "192", observation: "White rust observed & no red rust", result: "…..", bold: true  },
  { date: "06.04.26", hours: "216", observation: "White rust observed & no red rust", result: "…..", bold: true  },
  { date: "07.04.26", hours: "240", observation: "White rust observed & no red rust", result: "…..", bold: true  },
];

const DEFAULT_FORM = {
  clientName:     "Super Bright",
  clientLocation: "khuskhera",
  srNo:           "260327/6316",
  date:           "27.03.26",
  sampleReceived: "26.03.26",
  partNo:         "Band-48",
  testCarriedBy:  "Ayush Mishra",
  finalInspBy:    "Aditi Jakhar",
  testHours:      "240",
  subTitle:       "Sub: SALT SPRAY REPORT",
  bodyText:       "we acknowledge the receipt of plated parts send by you for conducting the above test NSS according to ASTM-B 117 and the results are as under.",
};

/* ──────────────────────────────────────────
   DatePicker — calendar popover, stores as DD.MM.YY
────────────────────────────────────────── */
const DateField = ({ label, value, onChange, name }) => {
  return (
    <div className="form-group">
      <label>{label}</label>
      <div className="date-field-wrap">
        <input
          className="date-display-input"
          type="text"
          value={value}
          readOnly
          placeholder="DD.MM.YY"
        />
        <input
          className="date-native-input"
          type="date"
          value={displayToNative(value)}
          onChange={(e) => onChange(name, nativeToDisplay(e.target.value))}
          title="Pick date"
        />
        <span className="calendar-icon">📅</span>
      </div>
    </div>
  );
};

/* ──────────────────────────────────────────
   HOME PAGE
────────────────────────────────────────── */
const Home = () => {
  const [form, setForm]             = useState(DEFAULT_FORM);
  const [rows, setRows]             = useState(DEFAULT_ROWS);
  const [beforeImg, setBeforeImg]   = useState(null);
  const [afterImg, setAfterImg]     = useState(null);
  const [generating, setGenerating] = useState(false);
  const [showPreview, setShowPreview] = useState(false);

  const reportRef = useRef(null);

  /* ── form helpers ── */
  const handleForm  = (e) => setForm({ ...form, [e.target.name]: e.target.value });
  const setFormField = (name, val) => setForm((f) => ({ ...f, [name]: val }));

  /* ── row helpers ── */
  const handleRow = (idx, field, val) =>
    setRows(rows.map((r, i) => (i === idx ? { ...r, [field]: val } : r)));
  const addRow    = () =>
    setRows([...rows, { date: "", hours: "", observation: "", result: "Ok", bold: false }]);
  const removeRow = (idx) => setRows(rows.filter((_, i) => i !== idx));

  /* ── image upload ── */
  const loadImage = (file, setter) => {
    const reader = new FileReader();
    reader.onload = (e) => setter(e.target.result);
    reader.readAsDataURL(file);
  };

  /* ── capture hidden report node to canvas ── */
  const captureReport = async () => {
    const node = reportRef.current;
    // Temporarily bring into viewport for html2canvas
    const prevLeft = node.style.left;
    const prevPos  = node.style.position;
    const prevZ    = node.style.zIndex;

    node.style.left     = "0";
    node.style.position = "absolute";
    node.style.top      = "0";
    node.style.zIndex   = "-1";

    const canvas = await html2canvas(node, {
      scale: 2,
      useCORS: true,
      allowTaint: true,
      backgroundColor: "#ffffff",
      logging: false,
      // Capture only the actual content height (no blank overflow)
      height: node.scrollHeight,
      windowHeight: node.scrollHeight,
    });

    node.style.left     = prevLeft;
    node.style.position = prevPos;
    node.style.zIndex   = prevZ;

    return canvas;
  };

  /* ── PDF generation — no blank pages ── */
  const generatePDF = async () => {
    setGenerating(true);
    try {
      const canvas = await captureReport();
      const imgData = canvas.toDataURL("image/jpeg", 0.95);

      const pdf       = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
      const pdfW      = pdf.internal.pageSize.getWidth();
      const pdfPageH  = pdf.internal.pageSize.getHeight();
      // Actual rendered content height in mm
      const totalH    = (canvas.height / canvas.width) * pdfW;

      if (totalH <= pdfPageH) {
        // ── Fits on one page — no blank second page ──
        pdf.addImage(imgData, "JPEG", 0, 0, pdfW, totalH);
      } else {
        // ── Multi-page: slice canvas row by row ──
        const pxPerMm   = canvas.width / pdfW;
        const pageHpx   = Math.floor(pdfPageH * pxPerMm);
        let srcY        = 0;
        let pageNum     = 0;

        while (srcY < canvas.height) {
          if (pageNum > 0) pdf.addPage();
          const sliceH = Math.min(pageHpx, canvas.height - srcY);

          // Draw slice from the full canvas onto this page
          const sliceCanvas  = document.createElement("canvas");
          sliceCanvas.width  = canvas.width;
          sliceCanvas.height = sliceH;
          sliceCanvas.getContext("2d").drawImage(canvas, 0, srcY, canvas.width, sliceH, 0, 0, canvas.width, sliceH);

          const sliceImg = sliceCanvas.toDataURL("image/jpeg", 0.95);
          const sliceMm  = (sliceH / canvas.width) * pdfW;
          pdf.addImage(sliceImg, "JPEG", 0, 0, pdfW, sliceMm);

          srcY    += sliceH;
          pageNum += 1;
        }
      }

      pdf.save(`Salt_Spray_Report_${form.srNo.replace(/\//g, "-")}.pdf`);
    } catch (err) {
      console.error("PDF generation error:", err);
      alert("Failed to generate PDF. Please try again.");
    } finally {
      setGenerating(false);
    }
  };

  /* ── Word (.docx) generation ── */
  const generateWord = async () => {
    setGenerating(true);
    try {
      const BORDER_NONE = {
        top:    { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
        bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
        left:   { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
        right:  { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
      };

      // Fetch logo as ArrayBuffer for Word embedding
      let logoRun = null;
      try {
        const resp = await fetch("https://ik.imagekit.io/vpofwrsgy/img/artech%20logo.jpg");
        const buf  = await resp.arrayBuffer();
        logoRun = new ImageRun({ data: buf, transformation: { width: 80, height: 65 }, type: "jpg" });
      } catch (_) { /* logo optional in Word */ }

      const headerParagraphs = [
        ...(logoRun ? [new Paragraph({ children: [logoRun], alignment: AlignmentType.CENTER })] : []),
        new Paragraph({
          children: [new TextRun({ text: "Artek Surfin Chemicals Limited", bold: true, size: 40, font: "Times New Roman" })],
          alignment: AlignmentType.CENTER,
        }),
        new Paragraph({
          children: [new TextRun({ text: '"SURFIN CENTRE" C-185/1, NARAINA INDUSTRIAL AREA,', size: 20 })],
          alignment: AlignmentType.CENTER,
        }),
        new Paragraph({
          children: [new TextRun({ text: "PHASE-1, NEW DELHI- 110028", size: 20 })],
          alignment: AlignmentType.CENTER,
        }),
        new Paragraph({
          children: [new TextRun({ text: "PH.:011- 45680000 (30 Lines)", size: 20 })],
          alignment: AlignmentType.CENTER,
        }),
        new Paragraph({ children: [new TextRun({ text: "─".repeat(80), size: 18 })] }),
        new Paragraph({
          children: [new TextRun({ text: "SALT SPRAY REPORT", bold: true, underline: {}, size: 22 })],
          alignment: AlignmentType.CENTER,
        }),
        new Paragraph({ children: [] }),
        // Client block
        new Paragraph({
          children: [new TextRun({ text: `M/s  ${form.clientName}`, bold: true, size: 22 })],
        }),
        new Paragraph({
          children: [new TextRun({ text: form.clientLocation, bold: true, size: 22 })],
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: `Sr. No- ${form.srNo}\t\tDate: ${form.date}\t\tSample received on: ${form.sampleReceived}`, bold: true, size: 22 }),
          ],
          alignment: AlignmentType.RIGHT,
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [new TextRun({ text: form.subTitle, bold: true, underline: {}, size: 22 })],
        }),
        new Paragraph({
          children: [new TextRun({ text: " Dear Sir,", size: 22 })],
        }),
        new Paragraph({
          children: [new TextRun({ text: `             ${form.bodyText}`, size: 22 })],
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "Part No. ", underline: {}, bold: true, size: 22 }),
            new TextRun({ text: form.partNo, size: 22 }),
          ],
        }),
        new Paragraph({ children: [] }),
        // Observation table
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            new TableRow({
              children: [
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Date", bold: true, size: 20 })] })], borders: BORDER_NONE }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Hours", bold: true, size: 20 })] })], borders: BORDER_NONE }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Observation", bold: true, size: 20 })] })], borders: BORDER_NONE }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Result", bold: true, size: 20 })] })], borders: BORDER_NONE }),
              ],
            }),
            ...rows.map((r) =>
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: r.date, bold: r.bold, size: 20 })] })], borders: BORDER_NONE }),
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: r.hours, bold: r.bold, size: 20 })] })], borders: BORDER_NONE }),
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: r.observation, bold: r.bold, size: 20 })] })], borders: BORDER_NONE }),
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: r.result, bold: r.bold, size: 20 })] })], borders: BORDER_NONE }),
                ],
              })
            ),
          ],
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [new TextRun({ text: `TEST CARRIED OUT BY: ${form.testCarriedBy}`, bold: true, size: 22 })],
        }),
        new Paragraph({
          children: [new TextRun({ text: ` FINAL INSPECTION BY: ${form.finalInspBy}`, bold: true, size: 22 })],
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "Note: ", bold: true, size: 22 }),
            new TextRun({ text: "This is computerized printout, so signature of above mentioned persons are not required.", size: 22 }),
          ],
        }),
      ];

      const doc = new Document({
        sections: [{ properties: {}, children: headerParagraphs }],
      });

      const blob = await Packer.toBlob(doc);
      saveAs(blob, `Salt_Spray_Report_${form.srNo.replace(/\//g, "-")}.docx`);
    } catch (err) {
      console.error("Word generation error:", err);
      alert("Failed to generate Word document. Please try again.");
    } finally {
      setGenerating(false);
    }
  };

  /* ── Preview ── */
  const openPreview = () => setShowPreview(true);
  const closePreview = () => setShowPreview(false);

  /* ──────────────────────────────────────────
     RENDER
  ────────────────────────────────────────── */
  return (
    <>
      {/* ── App top-bar ── */}
      <header className="app-topbar">
        <img
          src="https://ik.imagekit.io/vpofwrsgy/img/artech%20logo.jpg"
          alt="Artek Logo"
          crossOrigin="anonymous"
        />
        <div>
          <div className="brand">Artek Surfin Chemicals <span>Limited</span></div>
          <div style={{ fontSize: "0.75rem", opacity: 0.7, marginTop: 2 }}>
            Salt Spray Report Generator
          </div>
        </div>
      </header>

      <main className="page-wrap">
        <h1 className="page-title">Salt Spray Report Generator</h1>
        <p className="page-subtitle">
          Fill in the details below, upload test images, preview, and download the report.
        </p>

        {/* ── Client & Report Info ── */}
        <div className="card">
          <div className="card-title"><span className="dot" />Client &amp; Report Info</div>
          <div className="form-grid">
            <div className="form-group">
              <label>M/s (Client Name)</label>
              <input name="clientName" value={form.clientName} onChange={handleForm} placeholder="e.g. Super Bright" />
            </div>
            <div className="form-group">
              <label>Location</label>
              <input name="clientLocation" value={form.clientLocation} onChange={handleForm} placeholder="e.g. khuskhera" />
            </div>
            <div className="form-group">
              <label>Sr. No.</label>
              <input name="srNo" value={form.srNo} onChange={handleForm} placeholder="e.g. 260327/6316" />
            </div>

            {/* Calendar date pickers */}
            <DateField label="Date" name="date" value={form.date} onChange={setFormField} />
            <DateField label="Sample Received On" name="sampleReceived" value={form.sampleReceived} onChange={setFormField} />

            <div className="form-group">
              <label>Part No.</label>
              <input name="partNo" value={form.partNo} onChange={handleForm} placeholder="e.g. Band-48" />
            </div>
          </div>
        </div>

        {/* ── Letter Content ── */}
        <div className="card">
          <div className="card-title"><span className="dot" />Letter Content</div>
          <div className="form-grid full">
            <div className="form-group">
              <label>Sub-Heading</label>
              <input name="subTitle" value={form.subTitle} onChange={handleForm} placeholder="e.g. Sub: SALT SPRAY REPORT" />
            </div>
            <div className="form-group">
              <label>Body Text (after "Dear Sir,")</label>
              <textarea
                name="bodyText"
                value={form.bodyText}
                onChange={handleForm}
                rows={3}
                placeholder="Enter letter body text…"
              />
            </div>
          </div>
        </div>

        {/* ── Test Personnel ── */}
        <div className="card">
          <div className="card-title"><span className="dot" />Test Personnel</div>
          <div className="form-grid">
            <div className="form-group">
              <label>Test Carried Out By</label>
              <input name="testCarriedBy" value={form.testCarriedBy} onChange={handleForm} placeholder="e.g. Ayush Mishra" />
            </div>
            <div className="form-group">
              <label>Final Inspection By</label>
              <input name="finalInspBy" value={form.finalInspBy} onChange={handleForm} placeholder="e.g. Aditi Jakhar" />
            </div>
            <div className="form-group">
              <label>Total Test Hours</label>
              <input name="testHours" value={form.testHours} onChange={handleForm} placeholder="e.g. 240" />
            </div>
          </div>
        </div>

        {/* ── Sample Images ── */}
        <div className="card">
          <div className="card-title"><span className="dot" />Sample Images</div>
          <div className="image-pair">
            <div className="image-slot">
              <label>Before Test Image</label>
              <div
                className="image-upload-area"
                onClick={() => document.getElementById("before-input").click()}
              >
                {beforeImg
                  ? <img src={beforeImg} alt="Before Test" />
                  : <><div style={{ fontSize: "2rem" }}>📷</div><p>Click to upload "Before Test" image</p></>}
              </div>
              <input id="before-input" type="file" accept="image/*" style={{ display: "none" }}
                onChange={(e) => e.target.files[0] && loadImage(e.target.files[0], setBeforeImg)} />
            </div>
            <div className="image-slot">
              <label>After {form.testHours} Hours Image</label>
              <div
                className="image-upload-area"
                onClick={() => document.getElementById("after-input").click()}
              >
                {afterImg
                  ? <img src={afterImg} alt="After Test" />
                  : <><div style={{ fontSize: "2rem" }}>📷</div><p>Click to upload "After Test" image</p></>}
              </div>
              <input id="after-input" type="file" accept="image/*" style={{ display: "none" }}
                onChange={(e) => e.target.files[0] && loadImage(e.target.files[0], setAfterImg)} />
            </div>
          </div>
        </div>

        {/* ── Observation Table ── */}
        <div className="card">
          <div className="card-title"><span className="dot" />Observation Data</div>
          <div style={{ overflowX: "auto" }}>
            <table className="table-editor">
              <thead>
                <tr>
                  <th>Date</th>
                  <th>Hours</th>
                  <th style={{ minWidth: 280 }}>Observation</th>
                  <th>Result</th>
                  <th>Bold?</th>
                  <th style={{ width: 60 }}>Del</th>
                </tr>
              </thead>
              <tbody>
                {rows.map((row, i) => (
                  <tr key={i}>
                    <td>
                      <div className="date-field-wrap" style={{ minWidth: 110 }}>
                        <input className="date-display-input" type="text" value={row.date} readOnly placeholder="DD.MM.YY" />
                        <input
                          className="date-native-input"
                          type="date"
                          value={displayToNative(row.date)}
                          onChange={(e) => handleRow(i, "date", nativeToDisplay(e.target.value))}
                        />
                        <span className="calendar-icon">📅</span>
                      </div>
                    </td>
                    <td><input value={row.hours} onChange={(e) => handleRow(i, "hours", e.target.value)} placeholder="hrs" /></td>
                    <td><input value={row.observation} onChange={(e) => handleRow(i, "observation", e.target.value)} /></td>
                    <td>
                      <select value={row.result} onChange={(e) => handleRow(i, "result", e.target.value)}>
                        <option>Ok</option>
                        <option>…..</option>
                        <option>Fail</option>
                      </select>
                    </td>
                    <td style={{ textAlign: "center" }}>
                      <input type="checkbox" checked={row.bold} onChange={(e) => handleRow(i, "bold", e.target.checked)}
                        style={{ width: "auto", accentColor: "#1a3a5c" }} />
                    </td>
                    <td>
                      <div className="row-actions">
                        <button className="btn-icon danger" onClick={() => removeRow(i)} title="Remove row">✕</button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div style={{ marginTop: 14 }}>
            <button className="btn btn-add" onClick={addRow}>+ Add Row</button>
          </div>
        </div>

        {/* ── Action Bar ── */}
        <div className="action-bar">
          <button className="btn btn-secondary" onClick={openPreview} disabled={generating}>
            👁 Preview Report
          </button>
          <button className="btn btn-word" onClick={generateWord} disabled={generating}>
            📄 Download Word
          </button>
          <button className="btn btn-success" onClick={generatePDF} disabled={generating}>
            {generating ? "⏳ Generating…" : "⬇ Download PDF"}
          </button>
        </div>
      </main>

      {/* ══════════════════════════════════════════
          PREVIEW MODAL
      ══════════════════════════════════════════ */}
      {showPreview && (
        <div className="preview-overlay" onClick={closePreview}>
          <div className="preview-modal" onClick={(e) => e.stopPropagation()}>
            <div className="preview-toolbar">
              <span className="preview-title">📋 Report Preview</span>
              <div style={{ display: "flex", gap: 10 }}>
                <button className="btn btn-success" style={{ padding: "8px 18px", fontSize: "0.85rem" }} onClick={() => { closePreview(); generatePDF(); }}>
                  ⬇ Download PDF
                </button>
                <button className="btn btn-word" style={{ padding: "8px 18px", fontSize: "0.85rem" }} onClick={() => { closePreview(); generateWord(); }}>
                  📄 Download Word
                </button>
                <button className="preview-close" onClick={closePreview}>✕</button>
              </div>
            </div>
            <div className="preview-body">
              <ReportPreview form={form} rows={rows} beforeImg={beforeImg} afterImg={afterImg} />
            </div>
          </div>
        </div>
      )}

      {/* ══════════════════════════════════════════
          HIDDEN REPORT TEMPLATE (for html2canvas)
      ══════════════════════════════════════════ */}
      <div id="report-template" ref={reportRef} style={{ position: "fixed", left: "-9999px", top: 0, width: 794 }}>
        <ReportTemplate form={form} rows={rows} beforeImg={beforeImg} afterImg={afterImg} />
      </div>
    </>
  );
};

/* ──────────────────────────────────────────
   Shared Report Content — used in both the
   hidden template and the preview modal
────────────────────────────────────────── */
const ReportTemplate = ({ form, rows, beforeImg, afterImg }) => (
  <div className="report-page">
    <ReportHeader reportTitle="SALT SPRAY REPORT" />

    <div className="report-client-section">
      <div className="report-client-left">
        M/s&nbsp;&nbsp;{form.clientName}<br />
        {form.clientLocation}
      </div>
      <div className="report-client-right">
        Sr. No- {form.srNo}<br />
        Date: {form.date}<br />
        Sample received on: {form.sampleReceived}
      </div>
    </div>

    <div className="report-sub-title">{form.subTitle}</div>
    <div className="report-body-text">
      &nbsp;Dear Sir,<br />
      <span className="indent" />&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;{form.bodyText}
    </div>

    <div className="report-part-line">
      &nbsp;&nbsp;&nbsp;&nbsp;<strong>Part No.</strong> {form.partNo}
    </div>

    <div className="report-images-row">
      <div className="report-img-block">
        {beforeImg
          ? <img src={beforeImg} alt="Before test" crossOrigin="anonymous" />
          : <div style={{ width: 140, height: 110, background: "#e8e8e8", border: "1px solid #aaa", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, color: "#888" }}>Before Test</div>}
        <div className="report-img-label">Before test</div>
      </div>
      <div style={{ flex: 1 }} />
      <div className="report-img-block">
        {afterImg
          ? <img src={afterImg} alt="After test" crossOrigin="anonymous" />
          : <div style={{ width: 140, height: 110, background: "#e8e8e8", border: "1px solid #aaa", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, color: "#888" }}>After {form.testHours} hrs</div>}
        <div className="report-img-label">After {form.testHours} hours</div>
      </div>
    </div>

    <table className="report-table">
      <thead>
        <tr>
          <th style={{ width: 80 }}>Date</th>
          <th style={{ width: 80 }}>Hours</th>
          <th>Observation</th>
          <th style={{ width: 70, textAlign: "right" }}>Result</th>
        </tr>
      </thead>
      <tbody>
        {rows.map((row, i) => (
          <tr key={i}>
            <td style={row.bold ? { fontWeight: "bold" } : {}}>{row.date}</td>
            <td style={row.bold ? { fontWeight: "bold" } : {}}>{row.hours}</td>
            <td style={row.bold ? { fontWeight: "bold" } : {}}>{row.observation}</td>
            <td style={{ textAlign: "right", ...(row.bold ? { fontWeight: "bold" } : {}) }}>{row.result}</td>
          </tr>
        ))}
      </tbody>
    </table>

    <div className="report-footer-section">
      <div className="line">TEST CARRIED OUT BY: <span>{form.testCarriedBy}</span></div>
      <div className="line">&nbsp;FINAL INSPECTION BY: <span>{form.finalInspBy}</span></div>
    </div>

    <div className="report-note">
      Note: <span>This is computerized printout, so signature of above mentioned persons are not required.</span>
    </div>
  </div>
);

/* Scaled-down version for the preview modal */
const ReportPreview = ({ form, rows, beforeImg, afterImg }) => (
  <div style={{ transform: "scale(0.75)", transformOrigin: "top center", width: 794, marginBottom: -200 }}>
    <ReportTemplate form={form} rows={rows} beforeImg={beforeImg} afterImg={afterImg} />
  </div>
);

export default Home;