/**
 * Claude API integration module.
 * Sends PDF documents (and text from Word docs) to Claude for structured
 * data extraction with confidence scoring.
 */
const Anthropic = require('@anthropic-ai/sdk');

const SCHEMA_DETECTION_PROMPT = `You are a precise document data extraction system.
Analyze the provided document page(s) and determine the data schema.

Return ONLY valid JSON (no markdown fences) with this structure:
{
  "documentType": "A short description of what kind of document this is",
  "schema": [
    { "field": "Field Name", "type": "string|number|date|boolean", "description": "What this field contains" }
  ]
}

Rules:
- Identify EVERY distinct data field visible on the page(s)
- Use clear, human-readable field names
- Be thorough – include all fields even if some are empty on certain pages
- Include fields like order numbers, dates, names, addresses, codes, descriptions, amounts, etc.`;

function buildExtractionPrompt(schema) {
  const fieldList = schema.map(f => `- ${f.field} (${f.type}): ${f.description}`).join('\n');

  return `You are a precise document data extraction system.
Extract ALL structured data from the provided document page(s) into records using the schema below.

## Schema:
${fieldList}

## Output Format:
Return ONLY valid JSON (no markdown fences, no extra text) with this structure:
{
  "records": [
    {
      "_page": 1,
      "Field Name": "extracted value",
      "_confidence": {
        "Field Name": 0.95
      },
      "_notes": ["Any observations about this record"]
    }
  ]
}

## Confidence Scoring Guide:
- 0.95-1.0: Clearly readable, unambiguous
- 0.8-0.9: Readable but minor OCR artifacts or slight ambiguity
- 0.5-0.7: Partially readable, some guesswork involved
- 0.3-0.5: Significant uncertainty, best guess
- 0.0-0.2: Nearly illegible, wild guess

## Rules:
- Extract ONE record per logical entry/page (unless a page has multiple records)
- Use EXACT field names from the schema above
- If a field is blank/empty on the document, use "" and confidence 1.0
- If text is handwritten, note it and lower confidence appropriately
- Preserve original formatting of numbers, dates, codes
- For checkboxes or marks, use "true"/"false"
- Be thorough – do not skip any visible data`;
}

const TEXT_EXTRACTION_PROMPT = `You are a precise document data extraction system.
Analyze the provided text content (extracted from a Word document) and extract ALL structured data into records.

First, determine the data schema from the content, then extract all records.

Return ONLY valid JSON (no markdown fences) with this structure:
{
  "documentType": "A short description of what kind of document this is",
  "schema": [
    { "field": "Field Name", "type": "string|number|date|boolean", "description": "What this field contains" }
  ],
  "records": [
    {
      "_page": 1,
      "Field Name": "extracted value",
      "_confidence": {
        "Field Name": 0.95
      },
      "_notes": ["Any observations about this record"]
    }
  ]
}

## Confidence Scoring Guide:
- 0.95-1.0: Clearly readable, unambiguous
- 0.8-0.9: Readable but minor ambiguity
- 0.5-0.7: Some guesswork involved
- 0.3-0.5: Significant uncertainty

## Rules:
- Use clear, human-readable field names
- Extract every piece of meaningful data
- If the document has repeating sections/entries, each becomes a record
- Preserve original formatting of numbers, dates, codes`;

/**
 * Detects the document schema by sending the first batch to Claude.
 */
async function detectSchema(client, model, pdfBase64, pageStart, pageEnd) {
  const message = await client.messages.create({
    model,
    max_tokens: 4096,
    messages: [{
      role: 'user',
      content: [
        {
          type: 'document',
          source: { type: 'base64', media_type: 'application/pdf', data: pdfBase64 },
        },
        { type: 'text', text: SCHEMA_DETECTION_PROMPT },
      ],
    }],
  });

  const text = message.content.find(c => c.type === 'text')?.text || '';
  return parseJSON(text);
}

/**
 * Extracts records from a PDF chunk using the established schema.
 */
async function extractFromPDF(client, model, pdfBase64, schema, pageStart) {
  const prompt = buildExtractionPrompt(schema);

  const message = await client.messages.create({
    model,
    max_tokens: 8192,
    messages: [{
      role: 'user',
      content: [
        {
          type: 'document',
          source: { type: 'base64', media_type: 'application/pdf', data: pdfBase64 },
        },
        {
          type: 'text',
          text: prompt + `\n\nNote: The page numbers in this chunk start at page ${pageStart}.`,
        },
      ],
    }],
  });

  const text = message.content.find(c => c.type === 'text')?.text || '';
  return parseJSON(text);
}

/**
 * Extracts records from Word document text.
 */
async function extractFromText(client, model, textContent) {
  const message = await client.messages.create({
    model,
    max_tokens: 8192,
    messages: [{
      role: 'user',
      content: [
        { type: 'text', text: textContent },
        { type: 'text', text: TEXT_EXTRACTION_PROMPT },
      ],
    }],
  });

  const text = message.content.find(c => c.type === 'text')?.text || '';
  return parseJSON(text);
}

/**
 * Parse JSON from Claude's response, handling possible markdown fences.
 */
function parseJSON(text) {
  // Strip markdown code fences if present
  let cleaned = text.trim();
  if (cleaned.startsWith('```')) {
    cleaned = cleaned.replace(/^```(?:json)?\s*\n?/, '').replace(/\n?```\s*$/, '');
  }
  try {
    return JSON.parse(cleaned);
  } catch (err) {
    // Try to find JSON within the text
    const match = cleaned.match(/\{[\s\S]*\}/);
    if (match) {
      try {
        return JSON.parse(match[0]);
      } catch {
        throw new Error(`Failed to parse Claude response as JSON: ${err.message}\nResponse: ${text.slice(0, 500)}`);
      }
    }
    throw new Error(`Failed to parse Claude response as JSON: ${err.message}\nResponse: ${text.slice(0, 500)}`);
  }
}

/**
 * Create an Anthropic client.
 */
function createClient(apiKey) {
  return new Anthropic({ apiKey });
}

module.exports = {
  createClient,
  detectSchema,
  extractFromPDF,
  extractFromText,
};
