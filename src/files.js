// 添付ファイルの読み込み。表形式は表データに、PDF・画像はAIに直接渡す形にする。
import * as XLSX from "xlsx";

const IMAGE_TYPES = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp" };
const PREVIEW_ROWS = 30;
const MAX_TEXT_CHARS = 60000;

function ext(name) {
  return (name.split(".").pop() || "").toLowerCase();
}

function decodeText(buf) {
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(buf);
  } catch {
    // 日本のExcelが出すCSVは Shift_JIS が多い
    return new TextDecoder("shift_jis").decode(buf);
  }
}

function toBase64(buf) {
  const bytes = new Uint8Array(buf);
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

function fmtDate(d) {
  const p = (n) => String(n).padStart(2, "0");
  const t = d.getHours() || d.getMinutes() ? ` ${p(d.getHours())}:${p(d.getMinutes())}` : "";
  return `${d.getFullYear()}/${p(d.getMonth() + 1)}/${p(d.getDate())}${t}`;
}

function sheetToRows(ws) {
  // 日付は Excel が日付として認識できる文字列にする
  return XLSX.utils
    .sheet_to_json(ws, { header: 1, raw: true, defval: "" })
    .map((r) => r.map((v) => (v instanceof Date ? fmtDate(v) : v)));
}

export async function loadFile(file, id) {
  const e = ext(file.name);
  const buf = await file.arrayBuffer();
  const base = { id, name: file.name };

  if (["csv", "tsv", "txt"].includes(e)) {
    const text = decodeText(buf);
    if (e === "txt") return { ...base, kind: "text", text };
    const wb = XLSX.read(text, { type: "string", FS: e === "tsv" ? "\t" : undefined, raw: true });
    return { ...base, kind: "table", tables: { [file.name]: sheetToRows(wb.Sheets[wb.SheetNames[0]]) } };
  }
  if (["xlsx", "xlsm", "xls"].includes(e)) {
    const wb = XLSX.read(buf, { type: "array", cellDates: true });
    const tables = {};
    wb.SheetNames.forEach((n) => (tables[n] = sheetToRows(wb.Sheets[n])));
    return { ...base, kind: "table", tables };
  }
  if (e === "pdf") return { ...base, kind: "pdf", data: toBase64(buf) };
  if (IMAGE_TYPES[e]) return { ...base, kind: "image", mediaType: IMAGE_TYPES[e], data: toBase64(buf) };
  if (["json", "md", "html", "xml"].includes(e)) return { ...base, kind: "text", text: decodeText(buf) };
  throw new Error(`${file.name}: この形式には対応していません（CSV・Excel・PDF・画像・テキストに対応）`);
}

// AI に送る content ブロックを作る
export function fileToContentBlocks(f) {
  if (f.kind === "table") {
    const parts = Object.entries(f.tables).map(([sheet, rows]) => {
      const width = rows.reduce((m, r) => Math.max(m, r.length), 0);
      const preview = rows
        .slice(0, PREVIEW_ROWS)
        .map((r) => r.map(String).join("\t"))
        .join("\n");
      return `【シート: ${sheet}】${rows.length}行 × ${width}列\n${preview}${rows.length > PREVIEW_ROWS ? `\n…（残り${rows.length - PREVIEW_ROWS}行は省略）` : ""}`;
    });
    return [
      {
        type: "text",
        text: `[添付ファイル ${f.id}: ${f.name}（表データ）]\nシートに書き込むときは import_file_data ツールで file_id="${f.id}" を指定すると全行がそのまま入ります。先頭部分:\n${parts.join("\n\n")}`,
      },
    ];
  }
  if (f.kind === "text") {
    const t = f.text.length > MAX_TEXT_CHARS ? f.text.slice(0, MAX_TEXT_CHARS) + "\n…（長いため省略）" : f.text;
    return [{ type: "text", text: `[添付ファイル ${f.id}: ${f.name}]\n${t}` }];
  }
  if (f.kind === "pdf") {
    return [
      { type: "text", text: `[添付ファイル ${f.id}: ${f.name}（PDF）]` },
      { type: "document", source: { type: "base64", media_type: "application/pdf", data: f.data } },
    ];
  }
  if (f.kind === "image") {
    return [
      { type: "text", text: `[添付ファイル ${f.id}: ${f.name}（画像）]` },
      { type: "image", source: { type: "base64", media_type: f.mediaType, data: f.data } },
    ];
  }
  return [];
}
