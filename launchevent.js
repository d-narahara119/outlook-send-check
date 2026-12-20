/*
 * 送信前チェック(Smart Alerts / OnMessageSend)
 * ルールを増やすときは、下の RULES と checkMessage() を編集します。
 */

// ===== 設定 =====
// 指定アドレスは公開コードに平文で載せないため、SHA-256ハッシュで照合する。
// 変更方法: printf '%s' '新しいアドレス(小文字)' | sha256sum
const TARGET_HASH = "cf94769f0201ed8c29c66cbcc37d7695bf75c838e430d840e039ea47a36d1680";
const TARGET_LABEL = "指定の宛先";

// ===== SHA-256(外部ライブラリ不要・暗号APIが使えない環境でも動く) =====
function sha256(str) {
  const bytes = Array.from(new TextEncoder().encode(str));
  const K = [
    0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
    0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
    0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
    0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
    0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
  ];
  const H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
  const rotr = (x, n) => (x >>> n) | (x << (32 - n));
  const bitLen = bytes.length * 8;
  bytes.push(0x80);
  while (bytes.length % 64 !== 56) bytes.push(0);
  for (let i = 7; i >= 0; i--) bytes.push(i >= 4 ? 0 : (bitLen >>> (i * 8)) & 0xff);
  for (let off = 0; off < bytes.length; off += 64) {
    const w = new Array(64);
    for (let i = 0; i < 16; i++) {
      w[i] = (bytes[off + i * 4] << 24) | (bytes[off + i * 4 + 1] << 16) | (bytes[off + i * 4 + 2] << 8) | bytes[off + i * 4 + 3];
    }
    for (let i = 16; i < 64; i++) {
      const s0 = rotr(w[i - 15], 7) ^ rotr(w[i - 15], 18) ^ (w[i - 15] >>> 3);
      const s1 = rotr(w[i - 2], 17) ^ rotr(w[i - 2], 19) ^ (w[i - 2] >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) | 0;
    }
    let [a, b, c, d, e, f, g, h] = H;
    for (let i = 0; i < 64; i++) {
      const S1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
      const ch = (e & f) ^ (~e & g);
      const t1 = (h + S1 + ch + K[i] + w[i]) | 0;
      const S0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const t2 = (S0 + maj) | 0;
      h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
    }
    H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0;
    H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
  }
  return H.map((x) => (x >>> 0).toString(16).padStart(8, "0")).join("");
}

// ===== ユーティリティ =====
function getAsync(call) {
  return new Promise((resolve, reject) => {
    call((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value);
      } else {
        reject(result.error);
      }
    });
  });
}

// ===== チェック本体(Office APIに依存しないので単体テストできる) =====
// subject: 件名, toAddresses: TOのメールアドレス配列, body: 本文(テキスト)
function checkMessage(subject, toAddresses, body) {
  const warnings = [];
  const subj = subject || "";
  const text = body || "";
  const hasTarget = (toAddresses || []).some(
    (a) => sha256(String(a).trim().toLowerCase()) === TARGET_HASH
  );

  // ルール1: 件名に「テスト」→ TOに指定アドレスが必要
  // (「テスト2」の場合は同じ宛先チェックがルール2に含まれるため、重複して警告しない)
  if (subj.includes("テスト") && !subj.includes("テスト2") && !hasTarget) {
    warnings.push("件名に「テスト」がありますが、TOに" + TARGET_LABEL + "が含まれていません。");
  }

  // ルール2: 件名に「テスト2」→ TOに指定アドレス、かつ本文に「テスト」が必要
  if (subj.includes("テスト2")) {
    if (!hasTarget) {
      warnings.push("件名に「テスト2」がありますが、TOに" + TARGET_LABEL + "が含まれていません。");
    }
    if (!text.includes("テスト")) {
      warnings.push("件名に「テスト2」がありますが、本文に「テスト」が含まれていません。");
    }
  }

  // 同じ内容の警告が重複しないようにする(「テスト2」は「テスト」も含むため)
  return Array.from(new Set(warnings));
}

// ===== 送信イベントのハンドラー =====
const LOG = (...a) => { try { console.log("[send-check]", ...a); } catch (e) {} };
const TIMEOUT_MS = 4000;

function withTimeout(promise, ms) {
  return Promise.race([
    promise,
    new Promise((_, reject) => setTimeout(() => reject(new Error("timeout " + ms + "ms")), ms)),
  ]);
}

async function runCheck() {
  const item = Office.context.mailbox.item;
  LOG("item取得", !!item);
  const subject = await getAsync((cb) => item.subject.getAsync(cb));
  LOG("subject取得", subject);
  const toRecipients = await getAsync((cb) => item.to.getAsync(cb));
  LOG("to取得", (toRecipients || []).length + "件");
  const body = await getAsync((cb) => item.body.getAsync(Office.CoercionType.Text, cb));
  LOG("body取得", (body || "").length + "文字");
  const toAddresses = (toRecipients || []).map((r) => r.emailAddress);
  return checkMessage(subject, toAddresses, body);
}

async function onMessageSendHandler(event) {
  LOG("ハンドラー開始");
  try {
    const warnings = await withTimeout(runCheck(), TIMEOUT_MS);
    LOG("警告件数", warnings.length);
    if (warnings.length > 0) {
      event.completed({
        allowEvent: false,
        errorMessage: "【警告】送信前に確認してください。\n・" + warnings.join("\n・"),
      });
    } else {
      event.completed({ allowEvent: true });
    }
  } catch (e) {
    LOG("エラー", e);
    event.completed({
      allowEvent: false,
      errorMessage: "【警告】送信前チェックを実行できませんでした。(" + String((e && e.message) || e) + ")",
    });
  }
}

// ハンドラー登録(Office.actions が使えるまで待ってから登録する)
LOG("スクリプト読み込み", "Office=" + typeof Office, "actions=" + (typeof Office !== "undefined" && typeof Office.actions));
function register() {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
  LOG("ハンドラー登録完了");
}
if (typeof Office !== "undefined") {
  if (Office.actions) {
    register();
  } else {
    Office.onReady(() => register());
  }
}

// テスト用(ブラウザでは無視される)
if (typeof module !== "undefined") {
  module.exports = { checkMessage, sha256, onMessageSendHandler };
}
