/**
 * HBG ICT Q&A LINE Bot (GAS + Sheets + Gemini)
 * - Index sys.hbg.ac.jp pages into "Pages" sheet
 * - Receive LINE webhook, retrieve relevant pages, ask Gemini to answer grounded in those excerpts
 *
 * Security note:
 * - Apps Script Web App can't reliably access request headers, so we can't verify x-line-signature here.
 * - Instead we require a random token in the webhook URL (?token=...).
 */

const SHEET_PAGES = 'Pages';
const SHEET_LOGS  = 'Logs';

function doGet(e) {
  return ContentService.createTextOutput('ok');
}

function doPost(e) {
  try {
    // --- Simple protection: require token in query string ---
    const props = PropertiesService.getScriptProperties();
    const requiredToken = props.getProperty('WEBHOOK_TOKEN') || '';
    const gotToken = (e && e.parameter && e.parameter.token) ? e.parameter.token : '';
    if (!requiredToken || gotToken !== requiredToken) {
      // Return 200 but do nothing (avoid giving hints)
      return ContentService.createTextOutput('ok');
    }

    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput('ok');
    }

    const bodyText = e.postData.contents;
    const payload = JSON.parse(bodyText);

    if (!payload.events || !payload.events.length) {
      return ContentService.createTextOutput('ok');
    }

    // Avoid duplicate processing (redelivery)
    const cache = CacheService.getScriptCache();

    payload.events.forEach(event => {
      const eventId = event.webhookEventId || event.replyToken || '';
      if (eventId) {
        const seen = cache.get(eventId);
        if (seen) return;
        cache.put(eventId, '1', 60 * 10); // 10 minutes
      }
      handleLineEvent_(event);
    });

    return ContentService.createTextOutput('ok');
  } catch (err) {
    // Log and still return 200 to LINE
    console.error(err);
    return ContentService.createTextOutput('ok');
  }
}

function handleLineEvent_(event) {
  const props = PropertiesService.getScriptProperties();

  if (event.type === 'follow') {
    replyToLine_(event.replyToken,
      '友だち追加ありがとうございます。ICTの質問を入力してください。（例：Wi‑Fi、HBGメール、C-learning など）\n※回答は sys.hbg.ac.jp の情報を元に案内します。');
    return;
  }

  if (event.type !== 'message' || !event.message) return;
  if (event.message.type !== 'text') {
    replyToLine_(event.replyToken, 'テキストで質問してください。（例：学内Wi‑Fiの接続方法）');
    return;
  }

  const question = (event.message.text || '').trim();
  if (!question) return;

  // Retrieve from local index (Pages sheet)
  const hits = searchPages_(question, 3);

  let answer;
  if (!hits.length) {
    answer =
      'sys.hbg.ac.jp 内に該当しそうなページが見つかりませんでした。\n' +
      '恐れ入りますが、詳細はシステム開発管理センターのお問い合わせフォームからご連絡ください：\n' +
      'https://sys.hbg.ac.jp/parent_2/contact/';
  } else {
    answer = generateAnswerWithGemini_(question, hits);
  }

  // Save log (optional)
  logConversation_(event.source && event.source.userId ? event.source.userId : '', question, answer, hits);

  replyToLine_(event.replyToken, trimForLine_(answer));
}

function replyToLine_(replyToken, text) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_CHANNEL_ACCESS_TOKEN');
  if (!token) throw new Error('Missing LINE_CHANNEL_ACCESS_TOKEN');

  const url = 'https://api.line.me/v2/bot/message/reply';
  const payload = {
    replyToken,
    messages: [{ type: 'text', text }]
  };

  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });
}

function generateAnswerWithGemini_(question, hits) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('GEMINI_API_KEY');
  const model  = props.getProperty('GEMINI_MODEL') || 'gemini-3-flash-preview';
  if (!apiKey) throw new Error('Missing GEMINI_API_KEY');

  const systemInstruction =
    'あなたは大学のICTサポート窓口のチャットボットです。\n' +
    '必ず「参考資料（sys.hbg.ac.jpからの抜粋）」に書かれている内容だけを根拠に、日本語で学生向けに回答してください。\n' +
    '参考資料に根拠がない場合は、推測で断定せず「該当ページが見つかりませんでした」と伝え、お問い合わせフォームへ誘導してください。\n' +
    '回答は2〜3文以内で簡潔にし、末尾に必ず「参考URL：」として参照したURLを列挙してください。';

  const contextLines = hits.map((h, i) => {
    return `【資料${i+1}】${h.title}\nURL: ${h.url}\n抜粋:\n${h.snippet}\n`;
  }).join('\n');

  const prompt =
    '--- 参考資料（sys.hbg.ac.jpからの抜粋）---\n' +
    contextLines +
    '\n--- 質問 ---\n' +
    question +
    '\n\n--- 指示 ---\n' +
    '質問内容に合わせた短い導入文を1文含め、全体で2〜3文以内にしてください。\n' +
    '最後に「参考URL：」として、参照したURLを列挙してください。\n';

  const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`;

  const payload = {
    system_instruction: { parts: [{ text: systemInstruction }] },
    contents: [{ role: 'user', parts: [{ text: prompt }] }],
    generationConfig: {
      temperature: 0.2,
      topP: 0.9,
      topK: 40,
      maxOutputTokens: 1024,
      responseMimeType: 'text/plain',
    },
  };

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-goog-api-key': apiKey,
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  const data = JSON.parse(res.getContentText('UTF-8'));
  const text = (((data.candidates || [])[0] || {}).content || {}).parts
    ? data.candidates[0].content.parts.map(p => p.text || '').join('')
    : '';

  return text || '回答の生成に失敗しました。時間をおいて再度お試しください。';
}


/**
 * ===== Index & Search =====
 */

function initSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEET_PAGES)) {
    const sh = ss.insertSheet(SHEET_PAGES);
    sh.appendRow(['url', 'title', 'text', 'updatedAt', 'hash']);
  }
  if (!ss.getSheetByName(SHEET_LOGS)) {
    const sh = ss.insertSheet(SHEET_LOGS);
    sh.appendRow(['timestamp', 'userId', 'question', 'answer', 'topUrls']);
  }
}

/**
 * Run manually first, then set a time-driven trigger (daily).
 */
function refreshIndex() {
  initSheets_();

  const props = PropertiesService.getScriptProperties();
  const listUrl = props.getProperty('SITE_CONTENTS_URL') || 'https://sys.hbg.ac.jp/contents/';

  const listHtml = UrlFetchApp.fetch(listUrl).getContentText('UTF-8');
  const urls = extractContentUrls_(listHtml)
    .filter(u => u.indexOf('kitei.hbgicn.local') === -1); // skip internal host

  // Also include key non-/contents/ pages (optional)
  const extra = [
    'https://sys.hbg.ac.jp/parent_2/contact/',
    'https://sys.hbg.ac.jp/top/site-policy/',
  ];
  extra.forEach(u => { if (urls.indexOf(u) === -1) urls.push(u); });

  const pagesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PAGES);
  const values = pagesSheet.getDataRange().getValues();
  const header = values.shift();
  const existing = new Map();
  values.forEach((row, idx) => {
    existing.set(row[0], idx + 2); // row number in sheet (1-based + header)
  });

  const now = new Date();

  // Limit to avoid timeouts; adjust as needed
  const maxFetch = Math.min(urls.length, 200);

  for (let i = 0; i < maxFetch; i++) {
    const url = urls[i];
    try {
      const html = UrlFetchApp.fetch(url).getContentText('UTF-8');
      const title = extractTitle_(html) || url;
      const text = extractText_(html);
      const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text));

      const rowNum = existing.get(url);
      if (rowNum) {
        const oldHash = pagesSheet.getRange(rowNum, 5).getValue();
        if (oldHash !== hash) {
          pagesSheet.getRange(rowNum, 2, 1, 4).setValues([[title, text, now, hash]]);
        }
      } else {
        pagesSheet.appendRow([url, title, text, now, hash]);
      }

      Utilities.sleep(150); // polite delay
    } catch (err) {
      console.warn('Failed to fetch:', url, err);
    }
  }
}

function searchPages_(query, limit) {
  initSheets_();

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PAGES);
  const rows = sh.getDataRange().getValues();
  rows.shift(); // header

  const q = normalizeForSearch_(query);
  const tokens = expandTokens_(extractTokens_(q));

  const scored = rows.map(r => {
    const url = r[0];
    const title = String(r[1] || '');
    const text = String(r[2] || '');
    const titleNorm = normalizeForSearch_(title);
    const textNorm = normalizeForSearch_(text);

    let score = 0;
    tokens.forEach(t => {
      if (!t) return;
      const titleCount = countOccurrences_(titleNorm, t);
      const textCount = countOccurrences_(textNorm, t);
      score += titleCount * 12;
      score += textCount * (t.length >= 3 ? 3 : 1);
    });

    // タイトル完全一致に近い場合は少し加点
    tokens.forEach(t => {
      if (t && titleNorm.indexOf(t) !== -1) score += 6;
    });

    const snippet = buildSnippet_(text, tokens);

    return { url, title, text, snippet, score };
  }).filter(x => x.score > 0);

  scored.sort((a, b) => b.score - a.score);

  return scored.slice(0, limit).map(x => ({
    url: x.url,
    title: x.title,
    text: x.text,
    snippet: x.snippet
  }));
}

function logConversation_(userId, question, answer, hits) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOGS);
  const topUrls = hits.map(h => h.url).join(' ');
  sh.appendRow([new Date(), userId, question, answer, topUrls]);
}

function trimForLine_(text) {
  // LINEのテキスト上限に余裕を持たせる（安全側）
  const max = 1800;
  if (text.length <= max) return text;
  return text.slice(0, max - 20) + '\n…（以下略）';
}

function extractContentUrls_(html) {
  const urls = new Set();
  const re = /href\s*=\s*["']([^"']+)["']/gi;
  let m;
  while ((m = re.exec(html)) !== null) {
    const u = m[1];
    if (u.indexOf('https://sys.hbg.ac.jp/contents/') === 0) urls.add(u.replace(/#.*$/, ''));
  }
  return Array.from(urls);
}

function extractTitle_(html) {
  const m = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  if (!m) return '';
  return stripTags_(m[1]).trim();
}

function extractText_(html) {
  let s = html;
  s = s.replace(/<script[\s\S]*?<\/script>/gi, '');
  s = s.replace(/<style[\s\S]*?<\/style>/gi, '');
  s = s.replace(/<br\s*\/?>/gi, '\n');
  s = s.replace(/<\/(p|div|li|h\d|section|article)>/gi, '\n');
  s = stripTags_(s);
  s = s.replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
  s = s.replace(/\r/g, '');
  s = s.replace(/\n{3,}/g, '\n\n');
  return s.trim();
}

function stripTags_(s) {
  return String(s || '').replace(/<[^>]+>/g, '');
}

function normalize_(s) {
  return String(s || '')
    .toLowerCase()
    .replace(/[ \t]+/g, ' ')
    .replace(/[　]/g, ' ')
    .trim();
}

function normalizeForSearch_(s) {
  // 検索向けに表記ゆれをできるだけ吸収する
  const half = String(s || '')
    .toLowerCase()
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0));
  const noPunct = half.replace(/[^a-z0-9一-龥ぁ-んァ-ヶー]+/g, ' ');
  let normalized = noPunct.replace(/\s+/g, ' ').trim();
  normalized = normalized
    .replace(/wi\s*fi/g, 'wifi')
    .replace(/i\s*phone/g, 'iphone')
    .replace(/i\s*pad/g, 'ipad');
  return normalized.replace(/\s+/g, ' ').trim();
}

function extractTokens_(q) {
  // Japanese + alnum rough tokenization
  const raw = q.match(/[a-z0-9]+|[一-龥ぁ-んァ-ヶー]+/g) || [];
  const uniq = Array.from(new Set(raw.map(x => x.trim()).filter(x => x.length >= 2)));
  // also include whole query if short
  if (q.length <= 20) uniq.unshift(q);
  return uniq.slice(0, 10);
}

function expandTokens_(tokens) {
  // 代表的な同義語だけ追加してヒット率を上げる
  const map = {
    iphone: ['ios'],
    ipad: ['ios', 'ipados'],
    ipados: ['ipad', 'ios'],
    ios: ['iphone', 'ipad', 'ipados'],
    wifi: ['wlan', 'wireless'],
  };

  const out = new Set(tokens);
  tokens.forEach(t => {
    const list = map[t];
    if (!list) return;
    list.forEach(x => out.add(x));
  });
  return Array.from(out);
}

function countOccurrences_(hay, needle) {
  if (!needle) return 0;
  let count = 0;
  let pos = 0;
  while (true) {
    pos = hay.indexOf(needle, pos);
    if (pos === -1) break;
    count++;
    pos += needle.length;
  }
  return count;
}

function buildSnippet_(text, tokens) {
  const t = String(text || '');
  if (!t) return '';
  const lower = normalizeForSearch_(t);
  let idx = -1;
  let hit = '';
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    const p = lower.indexOf(token);
    if (p !== -1) { idx = p; hit = token; break; }
  }
  if (idx === -1) return t.slice(0, 300);

  // approximate snippet position on original text length
  const start = Math.max(0, idx - 120);
  const end = Math.min(t.length, start + 360);
  return t.slice(start, end).trim();
}
