/**
 * Converter orchestrator.
 * Coordinates PDF/Word processing → Claude API → Excel output.
 */
const fs = require('fs');
const path = require('path');
const { PDFDocument } = require('pdf-lib');
const mammoth = require('mammoth');
const { createClient, detectSchema, extractFromPDF, extractFromText } = require('./claude-api');
const { writeExcel } = require('./excel-writer');

/**
 * Process an array of files and produce an Excel workbook.
 *
 * @param {string[]}  filePaths    – absolute paths to input files
 * @param {string}    outputPath   – where to save the .xlsx
 * @param {string}    apiKey       – Anthropic API key
 * @param {object}    options      – { model, batchSize, confidenceThreshold }
 * @param {function}  progress     – callback({ percent, status, log, logType })
 * @param {function}  isCancelled  – returns true if user cancelled
 */
async function processFiles(filePaths, outputPath, apiKey, options, progress, isCancelled) {
  const {
    model = 'claude-sonnet-4-20250514',
    batchSize = 5,
    confidenceThreshold = 0.8,
  } = options || {};

  const client = createClient(apiKey);
  let allRecords = [];
  let globalSchema = null;

  const totalFiles = filePaths.length;
  let completedPages = 0;
  let totalPages = 0;

  // ── Phase 0: Count total pages for progress tracking ────────
  progress({ log: 'Scanning files...', logType: 'info' });

  const fileInfos = [];
  for (const fp of filePaths) {
    const ext = path.extname(fp).toLowerCase();
    const name = path.basename(fp);

    if (ext === '.pdf') {
      const buf = fs.readFileSync(fp);
      const pdfDoc = await PDFDocument.load(buf, { ignoreEncryption: true });
      const pageCount = pdfDoc.getPageCount();
      totalPages += pageCount;
      fileInfos.push({ path: fp, name, ext, pageCount, buffer: buf });
      progress({ log: `  ${name}: ${pageCount} pages`, logType: 'info' });
    } else if (ext === '.docx') {
      totalPages += 1; // Word docs count as 1 unit
      fileInfos.push({ path: fp, name, ext, pageCount: 1 });
      progress({ log: `  ${name}: Word document`, logType: 'info' });
    } else {
      progress({ log: `  ${name}: unsupported format, skipping`, logType: 'warn' });
    }
  }

  if (totalPages === 0) {
    throw new Error('No supported files found to process.');
  }

  progress({
    log: `\nTotal: ${totalPages} page(s) across ${fileInfos.length} file(s)`,
    logType: 'info',
    status: 'Processing files...',
  });

  const totalBatches = fileInfos.reduce((sum, fi) => {
    if (fi.ext === '.pdf') return sum + Math.ceil(fi.pageCount / batchSize);
    return sum + 1;
  }, 0);

  let completedBatches = 0;

  // ── Phase 1: Process each file ──────────────────────────────
  for (const fi of fileInfos) {
    if (isCancelled()) throw new Error('Cancelled by user.');

    progress({
      log: `\nProcessing: ${fi.name}`,
      logType: 'info',
      status: `Processing ${fi.name}...`,
    });

    if (fi.ext === '.pdf') {
      const records = await processPDF(
        client, model, fi, batchSize, globalSchema,
        (update) => {
          completedBatches++;
          const pct = Math.round((completedBatches / totalBatches) * 90); // 90% for extraction
          progress({ ...update, percent: pct });
        },
        isCancelled,
      );

      // Use schema from first PDF if not yet established
      if (!globalSchema && records._schema) {
        globalSchema = records._schema;
      }
      allRecords.push(...records.data);

    } else if (fi.ext === '.docx') {
      const records = await processWord(client, model, fi, (update) => {
        completedBatches++;
        const pct = Math.round((completedBatches / totalBatches) * 90);
        progress({ ...update, percent: pct });
      });

      if (!globalSchema && records._schema) {
        globalSchema = records._schema;
      }
      allRecords.push(...records.data);
    }
  }

  if (!globalSchema || globalSchema.length === 0) {
    throw new Error('Could not determine document schema. Check your files and try again.');
  }

  if (allRecords.length === 0) {
    throw new Error('No records were extracted. The files may be empty or unreadable.');
  }

  // ── Phase 2: Write Excel ────────────────────────────────────
  progress({
    log: `\nWriting Excel file with ${allRecords.length} records...`,
    logType: 'info',
    status: 'Writing Excel file...',
    percent: 92,
  });

  const result = await writeExcel(
    outputPath,
    globalSchema,
    allRecords,
    confidenceThreshold,
    { sourceFiles: filePaths.map(p => path.basename(p)) },
  );

  progress({
    log: `\nDone! ${result.totalRecords} records extracted, ${result.flaggedRecords} flagged for review.`,
    logType: 'ok',
    status: 'Complete!',
    percent: 100,
  });

  return result;
}

// ═══════════════════════════════════════════════════════════════
//  PDF Processing
// ═══════════════════════════════════════════════════════════════

async function processPDF(client, model, fileInfo, batchSize, existingSchema, progress, isCancelled) {
  const srcDoc = await PDFDocument.load(fileInfo.buffer, { ignoreEncryption: true });
  const pageCount = srcDoc.getPageCount();
  const batches = [];

  // Split into batches
  for (let start = 0; start < pageCount; start += batchSize) {
    const end = Math.min(start + batchSize, pageCount);
    batches.push({ start, end });
  }

  let schema = existingSchema;
  const allData = [];

  for (let bi = 0; bi < batches.length; bi++) {
    if (isCancelled()) throw new Error('Cancelled by user.');

    const { start, end } = batches[bi];
    const pageRange = `pages ${start + 1}-${end}`;

    // Create a PDF with just these pages
    const chunkDoc = await PDFDocument.create();
    const copiedPages = await chunkDoc.copyPages(srcDoc, range(start, end));
    for (const page of copiedPages) {
      chunkDoc.addPage(page);
    }
    const chunkBytes = await chunkDoc.save();
    const chunkBase64 = Buffer.from(chunkBytes).toString('base64');

    // First batch: detect schema (if not already known)
    if (!schema && bi === 0) {
      progress({
        log: `  Analyzing ${pageRange} to detect schema...`,
        logType: 'info',
        status: `Analyzing document structure (${pageRange})...`,
      });

      try {
        const schemaResult = await retry(() => detectSchema(client, model, chunkBase64, start + 1, end), 3);
        schema = schemaResult.schema;
        progress({
          log: `  Schema detected: ${schema.length} fields (${schemaResult.documentType || 'document'})`,
          logType: 'ok',
        });
      } catch (err) {
        progress({
          log: `  Schema detection failed: ${err.message}`,
          logType: 'error',
        });
        throw err;
      }
    }

    // Extract data
    progress({
      log: `  Extracting data from ${pageRange}...`,
      logType: 'info',
      status: `Extracting ${pageRange} of ${fileInfo.name}...`,
    });

    try {
      const result = await retry(() => extractFromPDF(client, model, chunkBase64, schema, start + 1), 3);
      const records = result.records || [];

      // If the first batch schema detection didn't return records, we already extracted with the full extraction prompt
      // so this handles that case
      if (records.length === 0 && bi === 0) {
        // Re-extract with extraction prompt
        const reResult = await retry(() => extractFromPDF(client, model, chunkBase64, schema, start + 1), 3);
        allData.push(...(reResult.records || []));
      } else {
        allData.push(...records);
      }

      progress({
        log: `  ✓ Got ${records.length} record(s) from ${pageRange}`,
        logType: 'ok',
      });
    } catch (err) {
      progress({
        log: `  ✗ Error on ${pageRange}: ${err.message}`,
        logType: 'error',
      });
      // Add an error placeholder record
      allData.push({
        _page: start + 1,
        _confidence: {},
        _notes: [`Extraction failed: ${err.message}`],
      });
    }

    // Small delay to avoid rate limiting
    if (bi < batches.length - 1) {
      await sleep(500);
    }
  }

  return { _schema: schema, data: allData };
}

// ═══════════════════════════════════════════════════════════════
//  Word Processing
// ═══════════════════════════════════════════════════════════════

async function processWord(client, model, fileInfo, progress) {
  progress({
    log: `  Reading Word document...`,
    logType: 'info',
    status: `Reading ${fileInfo.name}...`,
  });

  let textContent;
  try {
    const result = await mammoth.extractRawText({ path: fileInfo.path });
    textContent = result.value;
  } catch (err) {
    throw new Error(`Failed to read Word document: ${err.message}`);
  }

  if (!textContent || textContent.trim().length < 10) {
    throw new Error('Word document appears to be empty or unreadable.');
  }

  progress({
    log: `  Sending to Claude for extraction (${textContent.length} chars)...`,
    logType: 'info',
    status: `Extracting data from ${fileInfo.name}...`,
  });

  try {
    const result = await retry(() => extractFromText(client, model, textContent), 3);
    const schema = result.schema || [];
    const records = result.records || [];

    progress({
      log: `  ✓ Got ${records.length} record(s), ${schema.length} fields`,
      logType: 'ok',
    });

    return { _schema: schema, data: records };
  } catch (err) {
    progress({
      log: `  ✗ Extraction failed: ${err.message}`,
      logType: 'error',
    });
    throw err;
  }
}

// ═══════════════════════════════════════════════════════════════
//  Utilities
// ═══════════════════════════════════════════════════════════════

function range(start, end) {
  const r = [];
  for (let i = start; i < end; i++) r.push(i);
  return r;
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

async function retry(fn, maxRetries, delayMs = 2000) {
  let lastError;
  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      return await fn();
    } catch (err) {
      lastError = err;

      // Don't retry on auth errors
      if (err.status === 401 || err.status === 403) throw err;

      // Rate limit – wait longer
      if (err.status === 429) {
        const waitTime = delayMs * attempt * 2;
        await sleep(waitTime);
        continue;
      }

      if (attempt < maxRetries) {
        await sleep(delayMs * attempt);
      }
    }
  }
  throw lastError;
}

module.exports = { processFiles };
