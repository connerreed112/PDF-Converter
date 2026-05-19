/**
 * Excel writer module.
 * Takes extracted records + schema and produces a formatted .xlsx workbook
 * with review-flag highlighting and a summary sheet.
 */
const ExcelJS = require('exceljs');

/**
 * Write records to an Excel file.
 *
 * @param {string}   outputPath           – full path for the .xlsx
 * @param {object[]} schema               – [{ field, type, description }]
 * @param {object[]} records              – extracted records with _confidence, _notes, _page
 * @param {number}   confidenceThreshold  – flag rows below this (default 0.8)
 * @param {object}   meta                 – { sourceFiles: string[] }
 */
async function writeExcel(outputPath, schema, records, confidenceThreshold = 0.8, meta = {}) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Document → Excel Converter';
  wb.created = new Date();

  // ── Data sheet ──────────────────────────────────────────────
  const ws = wb.addWorksheet('Extracted Data');

  // Build column list: Page + schema fields + Review Flag + Review Notes
  const dataFields = schema.map(s => s.field);
  const allColumns = ['Source Page', ...dataFields, 'Review Flag', 'Review Notes'];

  // Header row
  const headerRow = ws.addRow(allColumns);
  headerRow.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4472C4' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = thinBorder();
  });

  // Data rows
  let flaggedCount = 0;
  const processedRecords = [];

  for (const rec of records) {
    const confidences = rec._confidence || {};
    const notes = rec._notes || [];

    // Determine if this row should be flagged
    let minConf = 1.0;
    const lowConfFields = [];
    for (const field of dataFields) {
      const conf = confidences[field];
      if (conf !== undefined && conf < confidenceThreshold) {
        lowConfFields.push(`${field} (${(conf * 100).toFixed(0)}%)`);
        if (conf < minConf) minConf = conf;
      }
    }

    const shouldFlag = lowConfFields.length > 0 || notes.length > 0;
    if (shouldFlag) flaggedCount++;

    const reviewFlag = shouldFlag ? 'REVIEW' : '';
    const reviewNotes = [
      ...lowConfFields.map(f => `Low confidence: ${f}`),
      ...notes,
    ].join('; ');

    // Build row values
    const rowValues = [rec._page || ''];
    for (const field of dataFields) {
      rowValues.push(rec[field] ?? '');
    }
    rowValues.push(reviewFlag);
    rowValues.push(reviewNotes);

    const row = ws.addRow(rowValues);

    // Style
    row.eachCell((cell, colNumber) => {
      cell.border = thinBorder();
      cell.alignment = { vertical: 'middle', wrapText: true };
    });

    // Highlight flagged rows
    if (shouldFlag) {
      const flagCol = allColumns.indexOf('Review Flag') + 1;
      const notesCol = allColumns.indexOf('Review Notes') + 1;

      row.getCell(flagCol).fill = {
        type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' },
      };
      row.getCell(flagCol).font = { bold: true, color: { argb: 'FF000000' } };

      row.getCell(notesCol).fill = {
        type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' },
      };

      // Also lightly highlight the low-confidence cells themselves
      for (const field of dataFields) {
        const conf = confidences[field];
        if (conf !== undefined && conf < confidenceThreshold) {
          const colIdx = allColumns.indexOf(field) + 1;
          if (colIdx > 0) {
            let fillColor;
            if (conf < 0.3)      fillColor = 'FFFFCCCC'; // red-ish
            else if (conf < 0.5) fillColor = 'FFFFDAB9'; // orange-ish
            else                 fillColor = 'FFFFFFCC'; // yellow-ish

            row.getCell(colIdx).fill = {
              type: 'pattern', pattern: 'solid', fgColor: { argb: fillColor },
            };
            // Add a cell comment with the confidence score
            row.getCell(colIdx).note = `Confidence: ${(conf * 100).toFixed(0)}%`;
          }
        }
      }
    }

    processedRecords.push({ ...rec, _reviewFlag: reviewFlag, _reviewNotes: reviewNotes });
  }

  // Column widths
  const defaultWidths = { 'Source Page': 10, 'Review Flag': 12, 'Review Notes': 45 };
  allColumns.forEach((col, i) => {
    const width = defaultWidths[col] || Math.max(col.length + 4, 16);
    ws.getColumn(i + 1).width = Math.min(width, 50);
  });

  // Freeze header row + autofilter
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.autoFilter = { from: 'A1', to: `${columnLetter(allColumns.length)}${records.length + 1}` };

  // ── Summary sheet ───────────────────────────────────────────
  const wsSummary = wb.addWorksheet('Summary');

  const titleRow = wsSummary.addRow(['Document Extraction Summary']);
  titleRow.getCell(1).font = { bold: true, size: 16 };
  wsSummary.addRow([`Generated: ${new Date().toLocaleString()}`]).getCell(1).font = { italic: true, size: 10, color: { argb: 'FF666666' } };

  if (meta.sourceFiles && meta.sourceFiles.length) {
    wsSummary.addRow([`Source files: ${meta.sourceFiles.join(', ')}`]).getCell(1).font = { italic: true, size: 10, color: { argb: 'FF666666' } };
  }

  wsSummary.addRow([]);

  const summaryData = [
    ['Total Records Extracted', records.length],
    ['Clean Records', records.length - flaggedCount],
    ['Records Flagged for Review', flaggedCount],
    ['', ''],
    ['Schema Fields', ''],
  ];

  for (const s of schema) {
    summaryData.push([`  ${s.field}`, s.description || s.type]);
  }

  for (const [label, value] of summaryData) {
    const r = wsSummary.addRow([label, value]);
    if (label && !label.startsWith('  ')) {
      r.getCell(1).font = { bold: true };
    }
  }

  wsSummary.getColumn(1).width = 35;
  wsSummary.getColumn(2).width = 40;

  // ── Confidence sheet ────────────────────────────────────────
  const wsConf = wb.addWorksheet('Confidence Scores');
  const confHeaders = ['Source Page', ...dataFields];
  const confHeaderRow = wsConf.addRow(confHeaders);
  confHeaderRow.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2E7D32' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = thinBorder();
  });

  for (const rec of records) {
    const confidences = rec._confidence || {};
    const vals = [rec._page || ''];
    for (const field of dataFields) {
      const c = confidences[field];
      vals.push(c !== undefined ? `${(c * 100).toFixed(0)}%` : '—');
    }
    const row = wsConf.addRow(vals);
    row.eachCell((cell, colNumber) => {
      cell.border = thinBorder();
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      if (colNumber > 1) {
        const conf = confidences[dataFields[colNumber - 2]];
        if (conf !== undefined) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: confColor(conf) } };
        }
      }
    });
  }

  confHeaders.forEach((col, i) => {
    wsConf.getColumn(i + 1).width = Math.max(col.length + 4, 14);
  });
  wsConf.views = [{ state: 'frozen', ySplit: 1 }];

  // ── Save ────────────────────────────────────────────────────
  await wb.xlsx.writeFile(outputPath);

  return {
    totalRecords: records.length,
    flaggedRecords: flaggedCount,
    cleanRecords: records.length - flaggedCount,
  };
}

// ── Helpers ───────────────────────────────────────────────────

function thinBorder() {
  const side = { style: 'thin', color: { argb: 'FFD0D0D0' } };
  return { top: side, bottom: side, left: side, right: side };
}

function columnLetter(colNum) {
  let letter = '';
  while (colNum > 0) {
    const mod = (colNum - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    colNum = Math.floor((colNum - 1) / 26);
  }
  return letter;
}

function confColor(conf) {
  if (conf >= 0.9)  return 'FFC8E6C9'; // green
  if (conf >= 0.7)  return 'FFFFF9C4'; // yellow
  if (conf >= 0.5)  return 'FFFFECB3'; // amber
  if (conf >= 0.3)  return 'FFFFCCBC'; // orange
  return 'FFFFCDD2';                    // red
}

module.exports = { writeExcel };
