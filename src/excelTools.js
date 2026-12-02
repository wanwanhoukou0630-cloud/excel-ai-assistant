/* global Excel */
// Excel を操作するツール群（Office.js）。AI がこれらを呼び出して作業する。

const MAX_READ_CELLS = 3000;

export const TOOL_DEFS = [
  {
    name: "get_workbook_info",
    description:
      "ブックの全シート名、アクティブシート、各シートの使用範囲、ユーザーが今選択しているセル範囲を返す。作業を始める前にまず呼ぶこと。",
    input_schema: { type: "object", properties: {}, additionalProperties: false },
  },
  {
    name: "read_range",
    description:
      "セル範囲の値と数式を読む。address を省略すると、ユーザーが選択中の範囲を読む。sheet を省略するとアクティブシート。address に 'USED' を指定するとそのシートの使用範囲全体を読む。",
    input_schema: {
      type: "object",
      properties: {
        sheet: { type: "string", description: "シート名（省略可）" },
        address: { type: "string", description: "例: A1:D20、USED（省略時は選択範囲）" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "write_range",
    description:
      "start_cell を左上として2次元配列を書き込む。'=' で始まる文字列は数式として入る。シートが無ければ作成する。書き込み先に既にデータがある場合は上書きせずエラーを返すので、ユーザーの意図が上書きなら overwrite: true で再実行する。",
    input_schema: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        start_cell: { type: "string", description: "例: A1" },
        values: {
          type: "array",
          description: "行の配列。各行はセル値（文字列・数値・真偽値・null）の配列",
          items: { type: "array", items: {} },
        },
        overwrite: { type: "boolean", description: "既存データを上書きしてよい場合 true" },
      },
      required: ["start_cell", "values"],
      additionalProperties: false,
    },
  },
  {
    name: "import_file_data",
    description:
      "ユーザーが添付した表形式ファイル（CSV・Excel・TSV）のデータを、AIを経由せずそのままシートに書き込む。大量データの読み込みにはこれを使う。",
    input_schema: {
      type: "object",
      properties: {
        file_id: { type: "string", description: "添付ファイルのID（例: file1）" },
        source_sheet: { type: "string", description: "Excelファイルの場合の元シート名（省略時は最初のシート）" },
        target_sheet: { type: "string", description: "書き込み先シート名。無ければ作成" },
        start_cell: { type: "string", description: "省略時 A1" },
        overwrite: { type: "boolean" },
      },
      required: ["file_id", "target_sheet"],
      additionalProperties: false,
    },
  },
  {
    name: "format_range",
    description: "範囲の見た目を整える。指定した項目だけ変更する。",
    input_schema: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string" },
        bold: { type: "boolean" },
        font_color: { type: "string", description: "#RRGGBB" },
        fill_color: { type: "string", description: "#RRGGBB。'none' で塗りつぶし解除" },
        number_format: { type: "string", description: "例: #,##0 / 0.0% / yyyy/m/d" },
        horizontal_alignment: { type: "string", enum: ["Left", "Center", "Right"] },
        borders: { type: "string", enum: ["all", "outline", "none"] },
        autofit_columns: { type: "boolean" },
        column_width: { type: "number", description: "列幅（ポイント）" },
        wrap_text: { type: "boolean" },
      },
      required: ["address"],
      additionalProperties: false,
    },
  },
  {
    name: "create_table",
    description: "範囲をExcelのテーブル（表）に変換する。フィルターボタンと縞模様が付く。",
    input_schema: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string" },
        has_headers: { type: "boolean" },
        name: { type: "string", description: "テーブル名（英数字、省略可）" },
        style: { type: "string", description: "例: TableStyleMedium2（省略可）" },
      },
      required: ["address"],
      additionalProperties: false,
    },
  },
  {
    name: "create_chart",
    description: "データ範囲からグラフを作る。範囲の1行目/1列目は見出しにする。",
    input_schema: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        data_address: { type: "string", description: "見出しを含むデータ範囲" },
        chart_type: {
          type: "string",
          enum: ["ColumnClustered", "ColumnStacked", "BarClustered", "Line", "LineMarkers", "Pie", "Doughnut", "Area", "XYScatter"],
        },
        title: { type: "string" },
        series_by: { type: "string", enum: ["Auto", "Columns", "Rows"] },
        position_cell: { type: "string", description: "グラフ左上を置くセル（省略時はデータの右）" },
      },
      required: ["data_address", "chart_type"],
      additionalProperties: false,
    },
  },
  {
    name: "sort_range",
    description: "範囲を指定列で並べ替える。",
    input_schema: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string" },
        key_column_index: { type: "integer", description: "範囲内の列番号（0始まり）" },
        ascending: { type: "boolean" },
        has_headers: { type: "boolean" },
      },
      required: ["address", "key_column_index"],
      additionalProperties: false,
    },
  },
  {
    name: "filter_range",
    description:
      "範囲にフィルターをかける（行を隠すだけでデータは消えない）。values で一致する値を指定するか、criterion1/criterion2 で条件（例: '>100'）を指定する。clear: true でそのシートのフィルター解除。",
    input_schema: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string" },
        column_index: { type: "integer", description: "範囲内の列番号（0始まり）" },
        values: { type: "array", items: { type: "string" } },
        criterion1: { type: "string" },
        criterion2: { type: "string" },
        clear: { type: "boolean" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "remove_duplicates",
    description: "範囲から重複行を削除する（データが消えるので、実行前にユーザーの意図を確認できている場合のみ使う）。",
    input_schema: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string" },
        column_indexes: { type: "array", items: { type: "integer" }, description: "重複判定に使う列（0始まり）。省略時は全列" },
        has_headers: { type: "boolean" },
      },
      required: ["address"],
      additionalProperties: false,
    },
  },
  {
    name: "highlight_cells",
    description: "指定セルに色を付けて目立たせる（入力ミスや空欄の指摘に使う）。",
    input_schema: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        addresses: { type: "array", items: { type: "string" } },
        color: { type: "string", description: "#RRGGBB（省略時は薄い黄色）" },
      },
      required: ["addresses"],
      additionalProperties: false,
    },
  },
  {
    name: "add_sheet",
    description: "新しいシートを追加して表示する。同名があれば何もしない。",
    input_schema: {
      type: "object",
      properties: { name: { type: "string" } },
      required: ["name"],
      additionalProperties: false,
    },
  },
];

// ---- helpers ----

async function getSheet(context, name, create = false) {
  const wb = context.workbook;
  if (!name) return wb.worksheets.getActiveWorksheet();
  const ws = wb.worksheets.getItemOrNullObject(name);
  await context.sync();
  if (ws.isNullObject) {
    if (!create) throw new Error(`シート「${name}」が見つかりません`);
    const added = wb.worksheets.add(name);
    added.activate();
    return added;
  }
  return ws;
}

function getRange(ws, address) {
  if (!address || address.toUpperCase() === "USED") return ws.getUsedRange(true);
  return ws.getRange(address);
}

function normalizeRows(values) {
  if (!Array.isArray(values) || values.length === 0) throw new Error("values が空です");
  const rows = values.map((r) => (Array.isArray(r) ? r : [r]));
  const width = Math.max(...rows.map((r) => r.length));
  return rows.map((r) => {
    const out = r.map((v) => (v === null || v === undefined ? "" : v));
    while (out.length < width) out.push("");
    return out;
  });
}

async function writeRows(context, sheetName, startCell, rows, overwrite) {
  const ws = await getSheet(context, sheetName, true);
  const target = ws.getRange(startCell || "A1").getResizedRange(rows.length - 1, rows[0].length - 1);
  if (!overwrite) {
    target.load("values");
    await context.sync();
    const used = target.values.some((r) => r.some((v) => v !== "" && v !== null));
    if (used) {
      return {
        error: "書き込み先にすでにデータがあります。上書きしてよいかユーザーに確認するか、別の場所・別シートに書いてください。",
      };
    }
  }
  target.formulas = rows;
  target.load("address");
  await context.sync();
  return { ok: true, written: target.address, rows: rows.length, columns: rows[0].length };
}

function fill2D(rowCount, colCount, v) {
  return Array.from({ length: rowCount }, () => Array(colCount).fill(v));
}

// ---- tool implementations ----

export function makeToolRunner(getFile) {
  const impl = {
    async get_workbook_info() {
      return Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        const active = sheets.getActiveWorksheet();
        active.load("name");
        const sel = context.workbook.getSelectedRange();
        sel.load("address");
        await context.sync();
        const used = sheets.items.map((s) => {
          const u = s.getUsedRangeOrNullObject(true);
          u.load("address");
          return u;
        });
        await context.sync();
        return {
          sheets: sheets.items.map((s, i) => ({ name: s.name, used_range: used[i].isNullObject ? null : used[i].address })),
          active_sheet: active.name,
          selection: sel.address,
        };
      });
    },

    async read_range({ sheet, address }) {
      return Excel.run(async (context) => {
        let range;
        if (!address && !sheet) range = context.workbook.getSelectedRange();
        else range = getRange(await getSheet(context, sheet), address);
        range.load(["address", "rowCount", "columnCount"]);
        await context.sync();
        const cells = range.rowCount * range.columnCount;
        let readRange = range;
        let truncated = false;
        if (cells > MAX_READ_CELLS) {
          const rows = Math.max(1, Math.floor(MAX_READ_CELLS / range.columnCount));
          readRange = range.getResizedRange(rows - range.rowCount, 0);
          truncated = true;
        }
        readRange.load(["values", "formulas", "address"]);
        await context.sync();
        const hasFormula = readRange.formulas.some((r) => r.some((f) => typeof f === "string" && f.startsWith("=")));
        return {
          address: range.address,
          rows: range.rowCount,
          columns: range.columnCount,
          truncated: truncated ? `大きいため先頭 ${readRange.address} のみ返しました` : false,
          values: readRange.values,
          ...(hasFormula ? { formulas: readRange.formulas } : {}),
        };
      });
    },

    async write_range({ sheet, start_cell, values, overwrite }) {
      const rows = normalizeRows(values);
      return Excel.run((context) => writeRows(context, sheet, start_cell, rows, overwrite));
    },

    async import_file_data({ file_id, source_sheet, target_sheet, start_cell, overwrite }) {
      const f = getFile(file_id);
      if (!f) return { error: `添付ファイル ${file_id} が見つかりません` };
      if (!f.tables) return { error: `${f.name} は表形式ではありません。内容を読み取って write_range で書いてください。` };
      const name = source_sheet || Object.keys(f.tables)[0];
      const table = f.tables[name];
      if (!table) return { error: `シート「${source_sheet}」はファイルにありません。あるのは: ${Object.keys(f.tables).join(", ")}` };
      const rows = normalizeRows(table);
      return Excel.run((context) => writeRows(context, target_sheet, start_cell, rows, overwrite));
    },

    async format_range(a) {
      return Excel.run(async (context) => {
        const ws = await getSheet(context, a.sheet);
        const r = ws.getRange(a.address);
        const f = r.format;
        if (a.bold !== undefined) f.font.bold = a.bold;
        if (a.font_color) f.font.color = a.font_color;
        if (a.fill_color) a.fill_color === "none" ? f.fill.clear() : (f.fill.color = a.fill_color);
        if (a.horizontal_alignment) f.horizontalAlignment = a.horizontal_alignment;
        if (a.wrap_text !== undefined) f.wrapText = a.wrap_text;
        if (a.column_width) f.columnWidth = a.column_width;
        if (a.number_format) {
          r.load(["rowCount", "columnCount"]);
          await context.sync();
          r.numberFormat = fill2D(r.rowCount, r.columnCount, a.number_format);
        }
        if (a.borders) {
          const all = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"];
          const outline = all.slice(0, 4);
          if (a.borders === "none") all.forEach((k) => (f.borders.getItem(k).style = "None"));
          else (a.borders === "all" ? all : outline).forEach((k) => (f.borders.getItem(k).style = "Continuous"));
        }
        if (a.autofit_columns) f.autofitColumns();
        await context.sync();
        return { ok: true };
      });
    },

    async create_table({ sheet, address, has_headers = true, name, style }) {
      return Excel.run(async (context) => {
        const ws = await getSheet(context, sheet);
        const t = ws.tables.add(address, has_headers);
        if (name) t.name = name;
        if (style) t.style = style;
        t.getRange().format.autofitColumns();
        t.load("name");
        await context.sync();
        return { ok: true, table: t.name };
      });
    },

    async create_chart({ sheet, data_address, chart_type, title, series_by = "Auto", position_cell }) {
      return Excel.run(async (context) => {
        const ws = await getSheet(context, sheet);
        const data = ws.getRange(data_address);
        const chart = ws.charts.add(chart_type, data, series_by);
        if (title) chart.title.text = title;
        if (!position_cell) {
          const right = data.getRow(0).getLastCell().getOffsetRange(0, 2);
          right.load("address");
          await context.sync();
          position_cell = right.address.split("!").pop().split(":")[0];
        }
        chart.setPosition(position_cell);
        chart.width = 480;
        chart.height = 288;
        await context.sync();
        return { ok: true, placed_at: position_cell };
      });
    },

    async sort_range({ sheet, address, key_column_index, ascending = true, has_headers = true }) {
      return Excel.run(async (context) => {
        const ws = await getSheet(context, sheet);
        ws.getRange(address).sort.apply([{ key: key_column_index, ascending }], false, has_headers);
        await context.sync();
        return { ok: true };
      });
    },

    async filter_range({ sheet, address, column_index, values, criterion1, criterion2, clear }) {
      return Excel.run(async (context) => {
        const ws = await getSheet(context, sheet);
        if (clear) {
          ws.autoFilter.remove();
          await context.sync();
          return { ok: true, cleared: true };
        }
        if (!address || column_index === undefined) return { error: "address と column_index が必要です" };
        let criteria;
        if (values && values.length) criteria = { filterOn: "Values", values };
        else if (criterion1) criteria = { filterOn: "Custom", criterion1, ...(criterion2 ? { criterion2, operator: "And" } : {}) };
        else return { error: "values か criterion1 を指定してください" };
        ws.autoFilter.apply(ws.getRange(address), column_index, criteria);
        await context.sync();
        return { ok: true };
      });
    },

    async remove_duplicates({ sheet, address, column_indexes, has_headers = true }) {
      return Excel.run(async (context) => {
        const ws = await getSheet(context, sheet);
        const r = ws.getRange(address);
        r.load("columnCount");
        await context.sync();
        const cols = column_indexes && column_indexes.length ? column_indexes : [...Array(r.columnCount).keys()];
        const res = r.removeDuplicates(cols, has_headers);
        res.load(["removed", "uniqueRemaining"]);
        await context.sync();
        return { ok: true, removed: res.removed, remaining: res.uniqueRemaining };
      });
    },

    async highlight_cells({ sheet, addresses, color = "#FFF2A8" }) {
      return Excel.run(async (context) => {
        const ws = await getSheet(context, sheet);
        addresses.forEach((a) => (ws.getRange(a).format.fill.color = color));
        await context.sync();
        return { ok: true, count: addresses.length };
      });
    },

    async add_sheet({ name }) {
      return Excel.run(async (context) => {
        const ws = await getSheet(context, name, true);
        ws.activate();
        await context.sync();
        return { ok: true, sheet: name };
      });
    },
  };

  return async function runTool(name, input) {
    const fn = impl[name];
    if (!fn) return { result: { error: `不明なツール: ${name}` }, isError: true };
    try {
      const result = await fn(input || {});
      return { result, isError: !!(result && result.error) };
    } catch (e) {
      return { result: { error: (e && e.message) || String(e) }, isError: true };
    }
  };
}
