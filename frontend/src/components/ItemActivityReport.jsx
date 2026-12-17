import { useState } from "react";
import { API_URL, CAIRO_TIMEZONE } from "../spreadsheetConfig";
import { formatCairoDateTimeInput } from "../utils/cairoTime";
import { createWorkbook, downloadWorkbook } from "../utils/excelFiles";

const headers = [
  "Row", "Item Name", "Item Added By", "Item Date / Time",
  "First Confirmation", "Confirmed By", "Confirmation Date / Time",
  "Code", "Code Added By", "Code Date / Time",
  "Source", "Offer Line / Offer Number", "Sector",
];
const reportTime = new Intl.DateTimeFormat("en-GB", {
  timeZone: CAIRO_TIMEZONE, dateStyle: "medium", timeStyle: "short",
});

const reportCells = ({ rowIndex, item, confirmation, code, source, offer, sector }) => [
  rowIndex + 1,
  ...[item, confirmation, code].flatMap((entry) => entry
    ? [String(entry.newValue ?? ""), entry.author, reportTime.format(new Date(entry.createdAt))]
    : ["", "", ""]),
  source, offer, sector,
];

export default function ItemActivityReport({ sheets, activeSheetId, authFetch }) {
  const today = formatCairoDateTimeInput().slice(0, 10);
  const [sheetId, setSheetId] = useState(activeSheetId || sheets[0]?._id || "");
  const [from, setFrom] = useState(today);
  const [to, setTo] = useState(today);
  const [result, setResult] = useState(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");

  const generate = async (event) => {
    event.preventDefault();
    setBusy(true);
    setError("");
    setResult(null);
    try {
      const query = new URLSearchParams({ from, to });
      const response = await authFetch(API_URL + "/sheet/" + encodeURIComponent(sheetId) + "/item-activity?" + query);
      const data = await response.json();
      if (!response.ok) throw new Error(data.message || "Could not generate report");
      setResult({ from, to, rows: data.rows });
    } catch (error) {
      setError(error.message || "Could not generate report");
    } finally {
      setBusy(false);
    }
  };

  const download = async () => {
    setError("");
    try {
      const { workbook, worksheet } = await createWorkbook("Item Activity", [headers, ...result.rows.map(reportCells)]);
      worksheet.getRow(1).font = { bold: true };
      worksheet.views = [{ state: "frozen", ySplit: 1 }];
      headers.forEach((_, index) => {
        worksheet.getColumn(index + 1).width = index === 0 ? 8 : 27;
      });
      await downloadWorkbook(workbook, `item-activity-${result.from}-to-${result.to}.xlsx`);
    } catch {
      setError("Could not download the Excel report");
    }
  };

  const clearResult = () => { setResult(null); setError(""); };

  return (
    <main className="settings-page">
      <section className="settings-panel item-activity-report">
        <h2>Item Activity Report</h2>
        <p>Shows the latest logged item name, first confirmation and code as of the end date for rows edited during the period (Cairo time).</p>
        <form className="item-activity-filters" onSubmit={generate}>
          <label>Sheet
            <select required disabled={busy} value={sheetId} onChange={(event) => { setSheetId(event.target.value); clearResult(); }}>
              <option value="">Select a sheet</option>
              {sheets.map((sheet) => <option value={sheet._id} key={sheet._id}>{sheet.name}</option>)}
            </select>
          </label>
          <label>From
            <input type="date" required disabled={busy} value={from} max={to || undefined} onChange={(event) => { setFrom(event.target.value); clearResult(); }} />
          </label>
          <label>To
            <input type="date" required disabled={busy} value={to} min={from || undefined} onChange={(event) => { setTo(event.target.value); clearResult(); }} />
          </label>
          <button disabled={busy || !sheetId || !from || !to}>{busy ? "Generating…" : "Generate Report"}</button>
          {result?.rows.length > 0 && <button type="button" onClick={download}>Download Excel</button>}
        </form>
        {error && <p role="alert">{error}</p>}
        {result && (
          <>
            <p role="status">{result.rows.length ? `${result.rows.length} matching rows. — means no value or recorded event.` : "No recorded activity in this period."}</p>
            {result.rows.length > 0 && (
              <div className="item-activity-results">
                <table>
                  <thead><tr>{headers.map((header) => <th scope="col" key={header}>{header}</th>)}</tr></thead>
                  <tbody>{result.rows.map((row) => (
                    <tr key={row.rowIndex}>
                      {reportCells(row).map((value, index) => <td key={index}>{value || "—"}</td>)}
                    </tr>
                  ))}</tbody>
                </table>
              </div>
            )}
          </>
        )}
      </section>
    </main>
  );
}
