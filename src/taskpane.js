/* global Office */
import Anthropic from "@anthropic-ai/sdk";
import { TOOL_DEFS, makeToolRunner } from "./excelTools.js";
import { loadFile, fileToContentBlocks } from "./files.js";

const MAX_STEPS = 30;
const DEFAULT_MODEL = "claude-opus-5-5";

const SYSTEM_PROMPT = `あなたは会社の新入社員向けの Excel アシスタントです。Excel の作業パネルの中で動いており、ツールを使ってユーザーが開いているブックを直接読み書きできます。

ユーザーはExcelに慣れていない新入社員です。
- 返事はやさしい日本語で、短く。専門用語には一言説明をそえる。
- 頼まれた作業はツールで実際に行い、最後に「何をどこにしたか」（シート名とセル範囲）を伝える。
- 作業前に get_workbook_info で状況を確認する。「この表」「ここ」などは選択範囲のことが多い。
- 関数の説明や操作方法の質問には、手順を番号付きで答える。関数を入れたときは、その関数の意味も一言説明して、新入社員が覚えられるようにする。
- 添付ファイルのデータを取り込むときは、既存のデータを壊さないよう新しいシートに入れるのを基本にする。
- 集計表は、元データを参照する数式（SUM、SUMIFS、COUNTIFS、AVERAGEIFS など）で作ると、元データが変わっても自動で更新されるので、可能なら数式を使う。
- データを消す・上書きする作業（重複削除、上書き書き込み）は、ユーザーがはっきり頼んだときだけ行う。Excel の「元に戻す」が効かないことがあるので、不安なときは先に確認する。
- 入力ミスのチェックを頼まれたら、空欄・型の混在（数値の中の文字列）・ありえない値・表記ゆれを探し、highlight_cells で色を付けて一覧で伝える。
- 分からないことは推測で作業せず、質問する。`;

const TOOL_LABELS = {
  get_workbook_info: "ブックの状態を確認",
  read_range: "セルを読み取り",
  write_range: "セルに書き込み",
  import_file_data: "ファイルのデータを取り込み",
  format_range: "見た目を整える",
  create_table: "テーブルを作成",
  create_chart: "グラフを作成",
  sort_range: "並べ替え",
  filter_range: "フィルター",
  remove_duplicates: "重複を削除",
  highlight_cells: "セルに色付け",
  add_sheet: "シートを追加",
};

const QUICK_ACTIONS = [
  ["📥 データ取り込み", "添付したファイルのデータを新しいシートに取り込んで、見やすい表にしてください。"],
  ["🧮 集計", "選択している表を集計してください（合計・平均・件数など）。"],
  ["❓ 関数の説明", "選択しているセルの関数が何をしているか、わかりやすく教えてください。"],
  ["✍️ 関数を作る", "次のことをする関数を作って入れてください："],
  ["🎨 見た目を整える", "選択している表を見やすく整えてください（見出し・罫線・列幅・数字の形式）。"],
  ["📊 グラフ", "選択している表からわかりやすいグラフを作ってください。"],
  ["↕️ 並べ替え・絞り込み", "選択している表を次の条件で並べ替え（または絞り込み）してください："],
  ["🧹 重複削除", "選択している表の重複している行を削除してください。"],
  ["🔍 入力チェック", "選択している表に入力ミスや空欄がないかチェックして、問題のあるセルに色を付けてください。"],
  ["💡 操作の質問", "Excelでこれをするにはどうすればいいですか？："],
];

// ---- state ----
let messages = [];
let pendingFiles = [];
const fileStore = {};
let fileCounter = 0;
let busy = false;

const $ = (id) => document.getElementById(id);

function storageGet(k) {
  try {
    return localStorage.getItem(k) || "";
  } catch {
    return "";
  }
}
function storageSet(k, v) {
  try {
    localStorage.setItem(k, v);
  } catch {
    /* ignore */
  }
}

// ---- UI ----
function addBubble(role, text) {
  const div = document.createElement("div");
  div.className = `msg ${role}`;
  div.textContent = text;
  $("log").appendChild(div);
  $("log").scrollTop = $("log").scrollHeight;
  return div;
}

function setBusy(b) {
  busy = b;
  $("send").disabled = b;
  $("send").textContent = b ? "作業中…" : "送信";
}

function renderPending() {
  const box = $("pending");
  box.innerHTML = "";
  pendingFiles.forEach((f, i) => {
    const chip = document.createElement("span");
    chip.className = "chip";
    chip.textContent = `📎 ${f.name}`;
    const x = document.createElement("button");
    x.textContent = "×";
    x.title = "外す";
    x.onclick = () => {
      pendingFiles.splice(i, 1);
      renderPending();
    };
    chip.appendChild(x);
    box.appendChild(chip);
  });
}

function showSettings(show) {
  $("settings").hidden = !show;
  $("main").hidden = show;
}

// ---- agent loop ----
async function runAgent(userContent) {
  const apiKey = storageGet("anthropic_api_key");
  if (!apiKey) {
    showSettings(true);
    return;
  }
  const model = storageGet("model") || DEFAULT_MODEL;
  const client = new Anthropic({ apiKey, dangerouslyAllowBrowser: true });
  const runTool = makeToolRunner((id) => fileStore[id]);

  messages.push({ role: "user", content: userContent });

  for (let step = 0; step < MAX_STEPS; step++) {
    const params = {
      model,
      max_tokens: 16000,
      system: SYSTEM_PROMPT,
      tools: TOOL_DEFS,
      thinking: { type: "adaptive" },
      output_config: { effort: "medium" },
      cache_control: { type: "ephemeral" },
      messages,
    };
    // 安全フィルターで断られたとき、別モデルで自動再試行（Opus 5.5 / Sonnet 5.5）
    if (model === "claude-opus-5-5" || model === "claude-sonnet-5-5") {
      params.betas = ["server-side-fallback-2026-07-01"];
      params.fallbacks = "default";
    }
    const resp = await client.beta.messages.create(params);
    messages.push({ role: "assistant", content: resp.content });

    for (const b of resp.content) if (b.type === "text" && b.text.trim()) addBubble("assistant", b.text.trim());

    if (resp.stop_reason === "refusal") {
      addBubble("system", "この依頼はAIが対応できませんでした。言い方を変えて試してください。");
      return;
    }
    if (resp.stop_reason === "max_tokens") {
      addBubble("system", "返事が長くなりすぎて途中で止まりました。依頼を小さく分けてください。");
    }

    const toolUses = resp.content.filter((b) => b.type === "tool_use");
    if (resp.stop_reason !== "tool_use" || toolUses.length === 0) return;

    const results = [];
    const lastStep = step === MAX_STEPS - 1;
    for (const tu of toolUses) {
      if (lastStep) {
        results.push({ type: "tool_result", tool_use_id: tu.id, content: "手順が多すぎるため中断しました。", is_error: true });
        continue;
      }
      const status = addBubble("tool", `🔧 ${TOOL_LABELS[tu.name] || tu.name}…`);
      const { result, isError } = await runTool(tu.name, tu.input);
      status.textContent = `${isError ? "⚠️" : "✅"} ${TOOL_LABELS[tu.name] || tu.name}${isError && result.error ? `：${result.error}` : ""}`;
      results.push({ type: "tool_result", tool_use_id: tu.id, content: JSON.stringify(result), ...(isError ? { is_error: true } : {}) });
    }
    messages.push({ role: "user", content: results });
    if (lastStep) addBubble("system", "手順が多すぎるため途中で止めました。続きは「続けて」と送ってください。");
  }
}

async function onSend() {
  if (busy) return;
  const text = $("input").value.trim();
  if (!text && pendingFiles.length === 0) return;

  const content = [];
  for (const f of pendingFiles) content.push(...fileToContentBlocks(f));
  content.push({ type: "text", text: text || "添付したファイルを確認してください。" });

  addBubble("user", text + (pendingFiles.length ? `\n${pendingFiles.map((f) => `📎 ${f.name}`).join("\n")}` : ""));
  $("input").value = "";
  pendingFiles = [];
  renderPending();

  setBusy(true);
  try {
    await runAgent(content);
  } catch (e) {
    let msg = (e && e.message) || String(e);
    if (e && e.status === 401) msg = "APIキーが正しくありません。⚙️設定から確認してください。";
    else if (e && e.status === 429) msg = "混み合っています。少し待ってからもう一度送ってください。";
    else if (e && e.status === 529) msg = "AIが混み合っています。少し待ってからもう一度送ってください。";
    addBubble("system", `エラー：${msg}`);
  } finally {
    setBusy(false);
  }
}

async function onFiles(list) {
  for (const file of list) {
    try {
      const f = await loadFile(file, `file${++fileCounter}`);
      fileStore[f.id] = f;
      pendingFiles.push(f);
    } catch (e) {
      addBubble("system", e.message);
    }
  }
  renderPending();
}

function init() {
  // クイックボタン
  const qa = $("quick");
  QUICK_ACTIONS.forEach(([label, prompt]) => {
    const b = document.createElement("button");
    b.textContent = label;
    b.onclick = () => {
      $("input").value = prompt;
      $("input").focus();
    };
    qa.appendChild(b);
  });

  $("send").onclick = onSend;
  $("input").addEventListener("keydown", (e) => {
    if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) onSend();
  });
  $("attach").onclick = () => $("file").click();
  $("file").onchange = (e) => {
    onFiles([...e.target.files]);
    e.target.value = "";
  };
  // ドラッグ＆ドロップ
  document.body.addEventListener("dragover", (e) => e.preventDefault());
  document.body.addEventListener("drop", (e) => {
    e.preventDefault();
    if (e.dataTransfer && e.dataTransfer.files.length) onFiles([...e.dataTransfer.files]);
  });

  $("newchat").onclick = () => {
    messages = [];
    $("log").innerHTML = "";
    addBubble("assistant", "新しい会話を始めました。何をしましょうか？");
  };
  $("open-settings").onclick = () => {
    $("apikey").value = storageGet("anthropic_api_key");
    $("model").value = storageGet("model") || DEFAULT_MODEL;
    showSettings(true);
  };
  $("save-settings").onclick = () => {
    storageSet("anthropic_api_key", $("apikey").value.trim());
    storageSet("model", $("model").value);
    showSettings(false);
  };

  addBubble(
    "assistant",
    "こんにちは！Excelの作業をお手伝いします。\n下のボタンを押すか、やりたいことを書いて送ってください。ファイルは📎かドラッグで添付できます。"
  );
  if (!storageGet("anthropic_api_key")) showSettings(true);
}

if (typeof Office !== "undefined" && Office.onReady) Office.onReady(() => init());
else window.addEventListener("DOMContentLoaded", init);
