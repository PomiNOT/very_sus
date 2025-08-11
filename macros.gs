/** @OnlyCurrentDoc */

const schema = {
  type: 'object',
  additionalProperties: false,
  required: ['preds', 'fields', 'returns', 'exceptions', 'logs', 'cases'],
  properties: {
    preds: { 
      type: 'array', 
      items: { type: 'string' } 
    },
    fields: {
      type: 'array',
      items: {
        type: 'object',
        additionalProperties: false,
        required: ['fieldName', 'values'],
        properties: {
          fieldName: { type: 'string' },
          values: { 
            type: 'array', 
            items: { type: 'string' } 
          }
        }
      }
    },
    returns: { 
      type: 'array', 
      items: { type: 'string' } 
    },
    exceptions: { 
      type: 'array', 
      items: { type: 'string' } 
    },
    logs: { 
      type: 'array', 
      items: { type: 'string' } 
    },
    cases: {
      type: 'array',
      items: {
        type: 'object',
        additionalProperties: false,
        required: ['id', 'preds', 'values', 'returns', 'exceptions', 'logs'],
        properties: {
          id: { type: 'string' },
          preds: { 
            type: 'array', 
            items: { type: 'string' } 
          },
          values: {
            type: 'array',
            items: {
              type: 'object',
              additionalProperties: false,
              required: ['fieldName', 'value'],
              properties: {
                fieldName: { type: 'string' },
                value: { type: 'string' }
              }
            }
          },
          returns: { 
            type: 'array', 
            items: { type: 'string' } 
          },
          exceptions: { 
            type: 'array', 
            items: { type: 'string' } 
          },
          logs: { 
            type: 'array', 
            items: { type: 'string' } 
          }
        }
      }
    }
  }
};

const TEMPLATE_SHEET_NAME = 'Template';
class SpreadsheetManager {
  constructor(sheetName, replace = false) {
    if (!sheetName) {
      throw new Error('A sheetName must be provided');
    }

    this.sheetName = sheetName;

    if (replace) {
      const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
      const source = spreadsheet.getSheetByName(TEMPLATE_SHEET_NAME);
      if (source === null) {
        throw new Error(`Unable to find source sheet with name ${TEMPLATE_SHEET_NAME}`);
      }

      let destination = spreadsheet.getSheetByName(this.sheetName);
      if (destination !== null) {
        spreadsheet.deleteSheet(destination);
      }

      const newSheet = source.copyTo(spreadsheet);
      newSheet.setName(this.sheetName).showSheet();

      this.sheet = newSheet;
    } else {
      const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
      const source = spreadsheet.getSheetByName(this.sheetName);
      if (source === null) {
        throw new Error(`Unable to find sheet with name ${this.sheetName}`);
      }

      this.sheet = source;
    }
  }

  static generateSheetName() {
    return TEMPLATE_SHEET_NAME + (Math.floor(Math.random() * 100000)).toString().padStart(10, '0'); 
  }

  prependGeneric(label, value, isHeading = false) {
    const sheet = this.sheet;
    const textFinder = sheet.createTextFinder(label);
    const cell = textFinder.findNext();

    if (cell === null) {
      throw new Error(`Could not find cell with value ${label} in the active sheet`);
    }

    sheet.insertRowsBefore(cell.getRow(), 1);

    if (!isHeading) {
      cell
        .setValue(value)
        .setFontFamily('Tahoma')
        .setFontSize(8);
    } else {
      cell
        .offset(0, -2) // Move 2 columns left
        .setValue(value)
        .setFontFamily('Tahoma')
        .setFontSize(8)
        .setFontWeight('bold');
    }

    return cell;
  }

  prependValue(label, value) {
    return this.prependGeneric(label, value, false);
  }

  prependHeading(label, value) {
    return this.prependGeneric(label, value, true);
  }

  replace(rowLabel, columnLabel, value) {
    const rowCell = this.sheet.createTextFinder(rowLabel).findNext();
    if (rowCell === null) {
      throw new Error(`Row label ${rowLabel} not found`);
    }

    const columnCell = this.sheet.createTextFinder(columnLabel).findNext();
    if (columnCell === null) {
      throw new Error(`Column label ${columnLabel} not found`);
    }

    const cell = this.sheet.getRange(rowCell.getRow(), columnCell.getColumn());
    cell.setValue(value);
  }

  removeRowWithLabel(label) {
    const sheet = this.sheet;
    const cell = sheet.createTextFinder(label).findNext();
    
    if (cell === null) {
      throw new Error(`Could not find row with label ${label}`);
    }
    
    sheet.deleteRow(cell.getRow());
  }

  removeTemplateCaseColumn() {
    const sheet = this.sheet;
    const START_LABEL = 'UC_TEMPLATE';
    const END_LABEL = 'END_HERE';

    const start = sheet.createTextFinder(START_LABEL).findNext();
    const end = sheet.createTextFinder(END_LABEL).findNext();

    if (start === null || end === null) {
      throw new Error('Unable to find both start and end markers');
    }

    const distance = end.getRow() - start.getRow() + 1;
    const range = start.offset(0, 0, distance); // column with UC_TEMPLATE down to END_HERE
    range.deleteCells(SpreadsheetApp.Dimension.COLUMNS);
  }

  newCaseColumn(label) {
    const spreadsheet = this.sheet;
    const START_LABEL = 'UC_TEMPLATE';
    const END_LABEL = 'END_HERE';

    const start = spreadsheet.createTextFinder(START_LABEL).findNext();
    const end = spreadsheet.createTextFinder(END_LABEL).findNext();

    if (start === null || end === null) {
      throw new Error('Unable to find both start and end markers');
    }

    const distance = end.getRow() - start.getRow() + 1;
    const range = start.offset(0, 0, distance);
    range.insertCells(SpreadsheetApp.Dimension.COLUMNS);
    range.offset(1, 0, distance - 1).setBorder(
      true,  // top
      true,  // left
      true,  // bottom
      true,  // right
      true,  // vertical lines
      true   // horizontal lines
    );

    start.setValue(label);
  }
}

function interpolatePrompt(code) {
  if (typeof code !== 'string') {
    throw new Error('Code must be a string');
  }

  // Escape XML special characters in the code
  const escapedCode = code
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

  const template = `
<task>
You are given a function implementation. Produce a complete black-box test design, then output a single JSON object that drives an Excel-style test sheet.

Do this:
1) Infer functional requirements, inputs, and outcomes strictly from the provided code (and its docs/comments). Do not guess beyond what the code implies.
2) Enumerate reusable test data on the left side (preconditions, field values, returns, exceptions, logs).
3) Build a compact but thorough set of unit test cases that reference those left-side items by exact string.
4) Ensure strong coverage: normal, abnormal, and boundary where applicable.
5) Return only the JSON object (no prose, no markdown).
</task>

<outputRequirements>
- Output must be exactly one JSON object with these keys (and no extras):

{
  "preds": string[],
  "fields": [
    { "fieldName": string, "values": string[] }
  ],
  "returns": string[],
  "exceptions": string[],
  "logs": string[],
  "cases": [{
    "id": string,
    "preds": string[],
    "values": [{ "fieldName": string, "value": string }],
    "returns": string[],
    "exceptions": string[],
    "logs": string[]
  }]
}

Rules:
- All strings in "cases" must reuse verbatim the strings declared in "preds", "fields[*].values", "returns", "exceptions", and "logs".
- Use sequential case IDs: UC0001, UC0002, … (zero-padded to 4 digits).
- If the code never logs, set "logs" to ["None"] and each case’s "logs" to ["None"].
- If the code never throws, set "exceptions" to ["None"] and each case’s "exceptions" to ["None"].
- If the function returns only booleans, "returns" must be exactly ["Return TRUE", "Return FALSE"]; otherwise, enumerate its real return variants as plain strings.
- Use only ASCII characters in all strings.
- Do not include comments, explanations, or trailing commas in the JSON.
</outputRequirements>

<structureGuide>
Think in this order (privately), then emit the JSON:

A) Identify Preconditions ("preds"):
   - External or state requirements the function checks (e.g., resource exists/active, throttling flags, configuration gates).
   - Use short, human-readable labels (e.g., "Account exists").
   - Only 1-2 preconditions are necessary (e.g, "Can connect to the database", ...)

B) Identify Inputs ("fields"):
   - Each function parameter becomes one field.
   - For each field, partition values into equivalence classes and boundary buckets (e.g., valid, empty, null, too short, too long, different case, trimmed vs untrimmed, unicode variants), then select one value representing the equivalence class.
   - Please do not use complex data types in your tests
   - Make sure to use the minimum set of values that cover all equivalence classes
   - Use clear value labels; keep them concise.
   - Reflect to eliminate potentially duplicate test cases (testing the same partitions).
   - When generating test cases, always use concrete values that could appear in real code. Do not use placeholders, variable names, or vague labels.
   Examples:
    "banana" instead of "Valid fruit name"
    27 instead of "Integer value"
    false instead of "Boolean flag"
    "https://example.com/login" instead of "URL"
    3.14159 instead of "Pi value"
    "#00FF00" instead of "Hex color"
    "2025-08-11T15:30:00Z" instead of "Timestamp"
    "admin@example.com" instead of "Email address"
    -273.15 instead of "Minimum temperature"
    "file_uploaded_successfully" instead of "Message string"

C) Identify Outcomes:
   - "returns": enumerate distinct return outcomes derived from the code.
   - "exceptions": list specific thrown exceptions (or "None").
   - "logs": list distinct log messages or patterns (or "None").

D) Compose Cases:
   - For each case, set "preds" to the applicable preconditions.
   - In "values", include exactly one {fieldName, value} per field.
   - Choose a single intended "returns" item (array with one string).
   - Choose any "exceptions" item(s) that apply (or "None").
   - Choose any "logs" item(s) that apply (or "None").
   - Reuse strings exactly; do not invent new labels inside cases.
   - Aim to cover: happy path(s), wrong/missing inputs, null/empty, length boundaries, whitespace and casing, unicode normalization (if relevant), status/flag failures, and rate-limit/time/state branches.
</structureGuide>

<functionCode>
${escapedCode}
</functionCode>`;

  return template;
}

function generateTestJSONFromCode(code) {
  if (typeof code !== 'string') throw new Error('code must be a string');

  const apiKey = (typeof PropertiesService !== 'undefined')
    ? PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY')
    : null;
  
  if (!apiKey) throw new Error('Missing OPENAI_API_KEY in Script Properties');

  const prompt = interpolatePrompt(code);

  const payload = {
    model: 'gpt-5',
    input: prompt,
    text: {
     format: {
      name: 'unit_test_sheet_json',
      type: 'json_schema',
      schema,
      strict: true
     }
    },
    max_output_tokens: 65536
  };

  const resp = UrlFetchApp.fetch('https://api.openai.com/v1/responses', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'Authorization': `Bearer ${apiKey}` },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const status = resp.getResponseCode();
  const text = resp.getContentText();
  
  if (status < 200 || status >= 300) {
    throw new Error(`OpenAI API error ${status}: ${text}`);
  }

  const body = JSON.parse(text);

  // Prefer the convenience field if present
  let outputText = body.output_text || null;
  
  if (!outputText && body.output?.length) {
    // Fallback: concatenate text chunks from output array
    const parts = [];
    
    for (const out of body.output) {
      if (out?.content) {
        for (const c of out.content) {
          if (c && (c.type === 'output_text' || c.type === 'text') && typeof c.text === 'string') {
            parts.push(c.text);
          }
        }
      }
    }
    
    outputText = parts.join('');
  }

  if (!outputText) {
    throw new Error('No text output found in Responses API reply');
  }

  let result;
  try {
    result = JSON.parse(outputText);
  } catch (e) {
    throw new Error(`Model did not return valid JSON: ${e}\nRaw: ${outputText}`);
  }

  return result;
}

/**
 * Translate the unit-test JSON into the spreadsheet using SpreadsheetManager.
 * - Creates a sheet from the 'Template' tab.
 * - Populates the left-side lists (Preconditions, Items/Fields, Returns, Exceptions, Logs).
 * - Creates one column per test case and marks selections with a dot.
 *
 * @param {Object} data - JSON with keys: preds, fields[], returns[], exceptions[], logs[], cases[]
 * @param {Object} [opts]
 * @param {string} [opts.sheetName] - Optional destination sheet name; defaults to a random copy of Template
 * @returns {SpreadsheetManager} the manager bound to the populated sheet
 */
function translateJsonToSpreadsheet(data, opts = {}) {
  const DOT = 'O'; // ●
  const manager = new SpreadsheetManager(opts.sheetName, true);
  const affectedCells = [];

  // ---- 1) Populate Preconditions (above marker) ----
  const PRECONDS_MARKER = '#insert_preconds_before_here';
  if (Array.isArray(data.preds)) {
    // reverse so final order matches input top-to-bottom
    for (let i = data.preds.length - 1; i >= 0; i--) {
      affectedCells.push(manager.prependValue(PRECONDS_MARKER, String('#PRED//' + data.preds[i])));
    }
  }

  // ---- 2) Populate Items/Fields ----
  const ITEMS_MARKER = '#insert_items_before_here';
  if (Array.isArray(data.fields)) {
    for (let f = 0; f < data.fields.length; f++) {
      const field = data.fields[f];
      if (!field || !field.fieldName) continue;
      // Insert the field heading two columns left, bold
      manager.prependHeading(ITEMS_MARKER, String(field.fieldName));

      // Insert field values (reverse for stable order)
      if (Array.isArray(field.values)) {
        for (let v = field.values.length - 1; v >= 0; v--) {
          affectedCells.push(manager.prependValue(ITEMS_MARKER, String('#' + field.fieldName + '//' + field.values[v])));
        }
      }
    }
  }

  // ---- 3) Populate Returns / Exceptions / Logs ----
  const RETURNS_MARKER = '#insert_returns_before_here';
  const EXCEPTIONS_MARKER = '#insert_exceptions_before_here';
  const LOGS_MARKER = '#insert_logs_before_here';

  if (Array.isArray(data.returns)) {
    for (let i = data.returns.length - 1; i >= 0; i--) {
      affectedCells.push(manager.prependValue(RETURNS_MARKER, String('#RET//' + data.returns[i])));
    }
  }
  if (Array.isArray(data.exceptions)) {
    for (let i = data.exceptions.length - 1; i >= 0; i--) {
      affectedCells.push(manager.prependValue(EXCEPTIONS_MARKER, String('#EX//' + data.exceptions[i])));
    }
  }
  if (Array.isArray(data.logs)) {
    for (let i = data.logs.length - 1; i >= 0; i--) {
      affectedCells.push(manager.prependValue(LOGS_MARKER, String('#LOG//' + data.logs[i])));
    }
  }

  // ---- 4) Create a column per case and mark selections ----
  if (Array.isArray(data.cases)) {
    for (const c of data.cases) {
      if (!c || !c.id) continue;
      manager.newCaseColumn(String(c.id));

      // Mark preconditions
      if (Array.isArray(c.preds)) {
        for (const p of c.preds) {
          manager.replace('#PRED//' + String(p), String(c.id), DOT);
        }
      }

      // Mark field values
      if (Array.isArray(c.values)) {
        for (const kv of c.values) {
          if (!kv || !kv.value) continue;
          manager.replace('#' + kv.fieldName + '//' + String(kv.value), String(c.id), DOT);
        }
      }

      // Mark expected returns
      if (Array.isArray(c.returns)) {
        for (const r of c.returns) {
          manager.replace('#RET//' + String(r), String(c.id), DOT);
        }
      }

      // Mark exceptions and logs
      if (Array.isArray(c.exceptions)) {
        for (const e of c.exceptions) {
          manager.replace('#EX//' + String(e), String(c.id), DOT);
        }
      }
      if (Array.isArray(c.logs)) {
        for (const l of c.logs) {
          manager.replace('#LOG//' + String(l), String(c.id), DOT);
        }
      }
    }
  }

  for (const cell of affectedCells) {
    cell.setValue(String(cell.getValue()).replace(/^#(.+?)\/\//, ''));
  }

  [PRECONDS_MARKER, EXCEPTIONS_MARKER, ITEMS_MARKER, RETURNS_MARKER, LOGS_MARKER]
    .forEach((label) => manager.removeRowWithLabel(label));

  manager.removeTemplateCaseColumn();

  return manager;
}

function upsertSheetWithStatus(sheetName, value = 'Loading...') {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    const source = ss.getSheetByName('Loading');
    if (source === null) {
      throw new Error(`Unable to find source sheet with name 'Loading'`);
    }

    sheet = source.copyTo(ss);
    sheet.setName(sheetName).showSheet();
  } else {
    sheet.getRange('A1:H18').clear();
  }

  sheet.getRange('A1:H18').merge();
  sheet.getRange('A1').setValue(value)
    .setFontWeight('bold')
    .setFontSize(24)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
}

function processForm({ code }) {
  const ui = SpreadsheetApp.getUi();
  const result = ui.prompt('Enter spreadsheet name', 'Enter sheet name of this test', ui.ButtonSet.OK);
  let name = result.getSelectedButton() === ui.Button.OK ? result.getResponseText().trim() : undefined;
  name = name.length > 0 ? name : undefined;
  name = name ?? SpreadsheetManager.generateSheetName();

  upsertSheetWithStatus(name);

  ui.alert('You can now hide this dialog but make sure to keep this tab open.');

  try {
    const data = generateTestJSONFromCode(code);
    translateJsonToSpreadsheet(data, { sheetName: name });
  } catch (err) {
    upsertSheetWithStatus(name, 'Error: ' + err.message);
  }
}

function GenerateUnitTest() {
  const ui = SpreadsheetApp.getUi();

  const thing = HtmlService.createHtmlOutputFromFile('GUI');
  ui.showModalDialog(thing, 'Paste your method code here');
};