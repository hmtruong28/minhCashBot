import { GoogleGenAI } from '@google/genai';
import { waitUntil } from '@vercel/functions';
import { google } from 'googleapis';

const CATEGORIES = [
  'Ăn uống',
  'Di chuyển',
  'Nhà cửa',
  'Hóa đơn',
  'Mua sắm',
  'Sức khỏe',
  'Giải trí',
  'Giáo dục',
  'Lương',
  'Thưởng',
  'Đầu tư',
  'Người yêu',
  'Khác',
];

const GEMINI_TIMEOUT_MS = 15_000;
const GEMINI_TOTAL_BUDGET_MS = 38_000;
const SHEETS_TIMEOUT_MS = 15_000;
const TELEGRAM_TIMEOUT_MS = 10_000;
const UPDATE_DEDUP_TTL_MS = 10 * 60 * 1000;

const DEFAULT_GEMINI_MODELS = [
  'gemini-4-hydrogen',
  'gemini-3.5-flash-lite',
  'gemini-flash-latest',
];

const ai = new GoogleGenAI({
  apiKey: process.env.GEMINI_API_KEY,
  httpOptions: { timeout: GEMINI_TIMEOUT_MS },
});

const seenUpdates = new Map(); // updateKey -> timestamp
const sheetIdCache = new Map(); // spreadsheetId -> Transactions sheetId
const modelCooldownUntil = new Map(); // model -> timestamp (ms)

function getUpdateKey(body, chatId, message) {
  if (body?.update_id != null) return `u${body.update_id}`;
  if (message?.message_id != null) return `m${chatId}_${message.message_id}`;
  return null;
}

function markUpdateIfNew(updateKey) {
  const now = Date.now();
  for (const [key, ts] of seenUpdates) {
    if (now - ts > UPDATE_DEDUP_TTL_MS) {
      seenUpdates.delete(key);
    }
  }
  if (seenUpdates.has(updateKey)) {
    return false;
  }
  seenUpdates.set(updateKey, now);
  return true;
}

async function hasUpdateBeenRecorded(sheets, spreadsheetId, updateKey) {
  if (!updateKey) return false;
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: 'Transactions!A:A',
    valueRenderOption: 'UNFORMATTED_VALUE',
  });
  const rows = res.data.values || [];
  const marker = `-${updateKey}-`;

  for (let i = rows.length - 1; i >= 1; i--) {
    const txId = rows[i]?.[0];
    if (typeof txId === 'string' && txId.includes(marker)) {
      return true;
    }
  }
  return false;
}

async function getTransactionsSheetId(sheets, spreadsheetId, forceRefresh = false) {
  if (!forceRefresh && sheetIdCache.has(spreadsheetId)) {
    return sheetIdCache.get(spreadsheetId);
  }
  const meta = await sheets.spreadsheets.get({
    spreadsheetId,
    fields: 'sheets.properties(sheetId,title)',
  });
  const txSheet = meta.data.sheets?.find((s) => s.properties.title === 'Transactions');
  if (!txSheet) return null;

  const sheetId = txSheet.properties.sheetId;
  sheetIdCache.set(spreadsheetId, sheetId);
  return sheetId;
}

function getSheetsClient() {
  const auth = new google.auth.JWT({
    email: process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL,
    key: process.env.GOOGLE_PRIVATE_KEY?.replace(/\\n/g, '\n'),
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
  return google.sheets({ version: 'v4', auth, timeout: SHEETS_TIMEOUT_MS });
}

async function callTelegram(method, payload) {
  const res = await fetch(`https://api.telegram.org/bot${process.env.TELEGRAM_BOT_TOKEN}/${method}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    signal: AbortSignal.timeout(TELEGRAM_TIMEOUT_MS),
    body: JSON.stringify(payload),
  });
  const data = await res.json().catch(() => null);
  return { ok: res.ok && data?.ok !== false, data };
}

async function sendTelegram(chatId, text) {
  const { ok, data } = await callTelegram('sendMessage', {
    chat_id: chatId,
    text,
    parse_mode: 'HTML',
  });
  return ok ? (data?.result?.message_id ?? null) : null;
}

async function replyOrEditTelegram(chatId, messageId, text) {
  if (messageId != null) {
    const { ok } = await callTelegram('editMessageText', {
      chat_id: chatId,
      message_id: messageId,
      text,
      parse_mode: 'HTML',
    });
    if (ok) return;
  }
  await sendTelegram(chatId, text);
}

async function deleteTelegramMessage(chatId, messageId) {
  if (messageId == null) return;
  await callTelegram('deleteMessage', {
    chat_id: chatId,
    message_id: messageId,
  }).catch(() => {});
}

function getTodayVN() {
  return new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Ho_Chi_Minh',
  }).format(new Date()); // YYYY-MM-DD
}

function getConfiguredGeminiModels() {
  if (process.env.GEMINI_MODELS) {
    const list = process.env.GEMINI_MODELS.split(',')
      .map((m) => m.trim())
      .filter(Boolean);
    if (list.length > 0) return [...new Set(list)];
  }

  const primary = process.env.GEMINI_MODEL?.trim();
  const fallbacks = (process.env.GEMINI_FALLBACK_MODELS || '')
    .split(',')
    .map((m) => m.trim())
    .filter(Boolean);

  return [...new Set([...(primary ? [primary] : []), ...fallbacks, ...DEFAULT_GEMINI_MODELS])];
}

function getOrderedGeminiModels() {
  const now = Date.now();
  const configured = getConfiguredGeminiModels();
  const ready = [];
  const cooling = [];

  for (const model of configured) {
    const until = modelCooldownUntil.get(model) || 0;
    if (until <= now) {
      modelCooldownUntil.delete(model);
      ready.push(model);
    } else {
      cooling.push({ model, until });
    }
  }

  // Ưu tiên model sẵn sàng trước; nếu tất cả đều đang cooldown thì thử model sắp hết cooldown nhất
  cooling.sort((a, b) => a.until - b.until);
  return [...ready, ...cooling.map((c) => c.model)];
}

function getGeminiErrorStatus(err) {
  const status = Number(err?.status ?? err?.statusCode ?? err?.error?.code);
  if (Number.isInteger(status) && status >= 400) return status;

  const msg = String(err?.message || '');
  const match = msg.match(/\b(404|429|500|502|503|504)\b/);
  return match ? Number(match[1]) : null;
}

function getSwitchCooldownMs(err) {
  const status = getGeminiErrorStatus(err);
  const msg = String(err?.message || '');

  // Quota / Rate limit (429) -> cooldown 3 phút
  if (status === 429 || /RESOURCE_EXHAUSTED|quota|rate.?limit/i.test(msg)) {
    return 3 * 60 * 1000;
  }

  // Quá tải / lỗi server tạm thời / timeout (500, 502, 503, 504) -> cooldown 1 phút
  if (
    status === 500 ||
    status === 502 ||
    status === 503 ||
    status === 504 ||
    err?.name === 'AbortError' ||
    err?.code === 'ETIMEDOUT' ||
    err?.code === 'ECONNABORTED' ||
    /UNAVAILABLE|DEADLINE_EXCEEDED|high demand|overloaded|timeout|aborted/i.test(msg)
  ) {
    return 60 * 1000;
  }

  // Model không tồn tại / đã bị gỡ (404) -> cooldown 30 phút
  if (status === 404 || /NOT_FOUND|not found for API version/i.test(msg)) {
    return 30 * 60 * 1000;
  }

  // Các lỗi không do giới hạn (401/403 sai API key, 400 payload lỗi...) -> không switch
  return 0;
}

async function parseMessageWithGemini(text) {
  const today = getTodayVN();
  const models = getOrderedGeminiModels();
  const startedAt = Date.now();

  const config = {
    systemInstruction: `Bạn là trợ lý bóc tách giao dịch tài chính cá nhân từ tin nhắn tiếng Việt tự nhiên.
Ngày hiện tại (múi giờ Việt Nam): ${today}.

Quy tắc:
1. Một tin nhắn có thể chứa nhiều giao dịch; tách thành từng phần tử trong mảng "transactions".
2. Nếu tin nhắn không có thông tin thu/chi, trả về mảng "transactions" rỗng.
3. Hiểu tiếng lóng tiền Việt: "50k" = 50000, "1tr5" / "1.5 củ" = 1500000, "2 xị" = 200000.
4. "date" định dạng YYYY-MM-DD. Tự quy đổi thời gian tương đối ("hôm qua", "tối thứ 6") dựa trên ngày hiện tại ${today}. Nếu không nói ngày, lấy ${today}.
5. "type" chỉ nhận "Cash In" (thu nhập, lương, thưởng, được trả nợ, bán đồ) hoặc "Cash Out" (chi tiêu, mua sắm, trả tiền).
6. "category" PHẢI chọn chính xác 1 giá trị trong danh sách: ${CATEGORIES.join(', ')}.
7. "account": nguồn tiền nếu có nhắc (Momo, Techcombank, Thẻ tín dụng, Tiền mặt...). Nếu không nhắc, ghi "Tiền mặt".
8. "note": mô tả ngắn gọn nội dung giao dịch.`,
    responseMimeType: 'application/json',
    responseJsonSchema: {
      type: 'object',
      properties: {
        transactions: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              date: { type: 'string' },
              type: { type: 'string', enum: ['Cash In', 'Cash Out'] },
              category: { type: 'string', enum: CATEGORIES },
              amount: { type: 'number' },
              account: { type: 'string' },
              note: { type: 'string' },
            },
            required: ['date', 'type', 'category', 'amount', 'account', 'note'],
          },
        },
      },
      required: ['transactions'],
    },
  };

  let lastErr = null;

  for (let i = 0; i < models.length; i++) {
    const model = models[i];
    if (i > 0 && Date.now() - startedAt >= GEMINI_TOTAL_BUDGET_MS) {
      console.warn(`Gemini total budget (${GEMINI_TOTAL_BUDGET_MS}ms) reached; stop switching.`);
      break;
    }

    try {
      const response = await ai.models.generateContent({
        model,
        contents: text,
        config,
      });
      if (i > 0) {
        console.info(`Gemini succeeded with fallback model "${model}".`);
      }
      return JSON.parse(response.text);
    } catch (err) {
      lastErr = err;
      const cooldownMs = getSwitchCooldownMs(err);
      if (cooldownMs <= 0) {
        throw err;
      }

      modelCooldownUntil.set(model, Date.now() + cooldownMs);
      console.warn(
        `Gemini model "${model}" failed (${err?.message || err}); cooldown ${Math.round(cooldownMs / 1000)}s and switching.`
      );
    }
  }

  throw lastErr;
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function parseSummaryRange(rawArg) {
  const [currentYear, currentMonth] = getTodayVN().split('-').map(Number);
  const arg = (rawArg || '').trim().toLowerCase();

  if (!arg) {
    return {
      mode: 'month',
      year: currentYear,
      month: currentMonth,
      label: `tháng ${String(currentMonth).padStart(2, '0')}/${currentYear}`,
    };
  }

  const normalized = arg
    .replace(/(?:tháng|thang)\s*/gi, 't')
    .replace(/(?:năm|nam)\s*/gi, '')
    .trim();

  // Năm (VD: "2026", "năm 2026")
  const yearOnly = normalized.match(/^(\d{4})$/);
  if (yearOnly) {
    const year = Number(yearOnly[1]);
    if (year >= 1900 && year <= 2100) {
      return { mode: 'year', year, month: null, label: `năm ${year}` };
    }
    return null;
  }

  // Tháng trong năm hiện tại (VD: "5", "05", "t5", "tháng 5")
  const monthOnly = normalized.match(/^t?(\d{1,2})$/);
  if (monthOnly) {
    const month = Number(monthOnly[1]);
    if (month >= 1 && month <= 12) {
      return {
        mode: 'month',
        year: currentYear,
        month,
        label: `tháng ${String(month).padStart(2, '0')}/${currentYear}`,
      };
    }
    return null;
  }

  // Tháng + Năm (VD: "5/2026", "05-2026", "5 2026", "tháng 5 năm 2026")
  const monthYear = normalized.match(/^t?(\d{1,2})[/\-\s]+(\d{4})$/);
  if (monthYear) {
    const month = Number(monthYear[1]);
    const year = Number(monthYear[2]);
    if (month >= 1 && month <= 12 && year >= 1900 && year <= 2100) {
      return {
        mode: 'month',
        year,
        month,
        label: `tháng ${String(month).padStart(2, '0')}/${year}`,
      };
    }
    return null;
  }

  // Năm + Tháng (VD: "2026-05", "2026/5", "2026 05")
  const yearMonth = normalized.match(/^(\d{4})[/\-\s]+t?(\d{1,2})$/);
  if (yearMonth) {
    const year = Number(yearMonth[1]);
    const month = Number(yearMonth[2]);
    if (month >= 1 && month <= 12 && year >= 1900 && year <= 2100) {
      return {
        mode: 'month',
        year,
        month,
        label: `tháng ${String(month).padStart(2, '0')}/${year}`,
      };
    }
    return null;
  }

  return null;
}

function extractRowYearMonth(row) {
  const year = Number(row[2]);
  const month = Number(row[3]);

  if (Number.isInteger(year) && year >= 1900 && Number.isInteger(month) && month >= 1 && month <= 12) {
    return { year, month };
  }

  const rawDate = row[1];
  if (typeof rawDate === 'string') {
    const m = rawDate.trim().match(/^(\d{4})-(\d{1,2})/);
    if (m) {
      return { year: Number(m[1]), month: Number(m[2]) };
    }
  } else if (typeof rawDate === 'number' && Number.isFinite(rawDate) && rawDate > 0) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(rawDate) * 86400000);
    return { year: d.getUTCFullYear(), month: d.getUTCMonth() + 1 };
  }

  return null;
}

async function handleSummary(sheets, spreadsheetId, rawArg) {
  const range = parseSummaryRange(rawArg);
  if (!range) {
    return [
      '⚠️ Thời gian không hợp lệ. Thử lại với một trong các định dạng:',
      '• <code>/summary</code> — tháng hiện tại',
      '• <code>/summary 5</code> — tháng 5 năm nay',
      '• <code>/summary 05/2026</code> hoặc <code>/summary 2026-05</code> — tháng cụ thể',
      '• <code>/summary 2026</code> — cả năm 2026',
    ].join('\n');
  }

  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: 'Transactions!A:J',
    valueRenderOption: 'UNFORMATTED_VALUE',
  });
  const rows = res.data.values || [];

  const expenseByCat = new Map();
  const incomeByCat = new Map();
  let totalOut = 0;
  let totalIn = 0;
  let outCount = 0;
  let inCount = 0;

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    if (!row || row.length === 0) continue;

    const ym = extractRowYearMonth(row);
    if (!ym) continue;
    if (ym.year !== range.year) continue;
    if (range.mode === 'month' && ym.month !== range.month) continue;

    const type = row[4];
    const category = String(row[5] || 'Khác').trim() || 'Khác';
    const rawAmount = row[6];
    const amount = Number(rawAmount);
    if (rawAmount === '' || rawAmount == null || !Number.isFinite(amount)) continue;

    const absAmount = Math.abs(amount);
    if (type === 'Cash Out') {
      totalOut += absAmount;
      outCount += 1;
      const cur = expenseByCat.get(category) || { total: 0, count: 0 };
      cur.total += absAmount;
      cur.count += 1;
      expenseByCat.set(category, cur);
    } else if (type === 'Cash In') {
      totalIn += absAmount;
      inCount += 1;
      const cur = incomeByCat.get(category) || { total: 0, count: 0 };
      cur.total += absAmount;
      cur.count += 1;
      incomeByCat.set(category, cur);
    }
  }

  if (outCount === 0 && inCount === 0) {
    return `📭 Không có giao dịch nào trong <b>${range.label}</b>.`;
  }

  const net = totalIn - totalOut;
  const netIcon = net < 0 ? '🔴' : '🟢';
  const netSign = net < 0 ? '-' : '+';

  const lines = [
    `📊 <b>Tổng quan chi tiêu ${range.label}</b>`,
    '',
    `📤 Tổng chi: <b>${totalOut.toLocaleString('vi-VN')}đ</b> (${outCount} GD)`,
    `📥 Tổng thu: <b>${totalIn.toLocaleString('vi-VN')}đ</b> (${inCount} GD)`,
    `${netIcon} Chênh lệch: <b>${netSign}${Math.abs(net).toLocaleString('vi-VN')}đ</b>`,
  ];

  lines.push('', '📂 <b>Chi tiêu theo danh mục:</b>');
  const sortedExpenses = [...expenseByCat.entries()].sort((a, b) => b[1].total - a[1].total);
  if (sortedExpenses.length === 0) {
    lines.push('• Chưa có khoản chi nào.');
  } else {
    for (const [cat, stats] of sortedExpenses) {
      const pct = totalOut > 0 ? ((stats.total / totalOut) * 100).toFixed(1) : '0.0';
      lines.push(
        `• ${escapeHtml(cat)}: <b>${stats.total.toLocaleString('vi-VN')}đ</b> (${pct}% • ${stats.count} GD)`
      );
    }
  }

  const zeroExpenseCats = CATEGORIES.filter((cat) => !expenseByCat.has(cat));
  if (zeroExpenseCats.length > 0) {
    lines.push(`⚪ <i>Chưa phát sinh chi (0đ): ${zeroExpenseCats.map(escapeHtml).join(', ')}</i>`);
  }

  const sortedIncomes = [...incomeByCat.entries()].sort((a, b) => b[1].total - a[1].total);
  if (sortedIncomes.length > 0) {
    lines.push('', '💰 <b>Thu nhập theo danh mục:</b>');
    for (const [cat, stats] of sortedIncomes) {
      const pct = totalIn > 0 ? ((stats.total / totalIn) * 100).toFixed(1) : '0.0';
      lines.push(
        `• ${escapeHtml(cat)}: <b>${stats.total.toLocaleString('vi-VN')}đ</b> (${pct}% • ${stats.count} GD)`
      );
    }
  }

  return lines.join('\n');
}

async function handleBalance(sheets, spreadsheetId) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: 'Transactions!A:J',
    valueRenderOption: 'UNFORMATTED_VALUE',
  });
  const rows = res.data.values || [];

  let totalIn = 0;
  let totalOut = 0;

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const type = row[4];
    const amount = Number(row[6]);
    if (!Number.isFinite(amount)) continue;

    if (type === 'Cash In') {
      totalIn += Math.abs(amount);
    } else if (type === 'Cash Out') {
      totalOut += Math.abs(amount);
    }
  }

  const balance = totalIn - totalOut;
  const isNegative = balance < 0;
  const icon = isNegative ? '🔴 -' : '🟢 +';
  const balanceFmt = Math.abs(balance).toLocaleString('vi-VN');
  const inFmt = totalIn.toLocaleString('vi-VN');
  const outFmt = totalOut.toLocaleString('vi-VN');

  return [
    '💰 <b>Số tiền còn lại:</b>',
    `${icon}<b>${balanceFmt}đ</b>`,
    '',
    `📥 Tổng thu: ${inFmt}đ`,
    `📤 Tổng chi: ${outFmt}đ`,
  ].join('\n');
}

async function formatTransactionRows(sheets, spreadsheetId, updatedRange) {
  const match = updatedRange?.match(/![A-Z]+(\d+)(?::[A-Z]+(\d+))?/);
  if (!match) return;

  const startRowIndex = Number(match[1]) - 1;
  const endRowIndex = Number(match[2] ?? match[1]);

  const sheetId = await getTransactionsSheetId(sheets, spreadsheetId);
  if (sheetId == null) return;

  const borderStyle = {
    style: 'SOLID',
    color: { red: 0.88, green: 0.88, blue: 0.88 },
  };

  const buildRequests = (id) => [
    // 1. Nền trắng, chữ thường, viền chuẩn cho cả 10 cột A:J (không đè Data Validation)
    {
      repeatCell: {
        range: { sheetId: id, startRowIndex, endRowIndex, startColumnIndex: 0, endColumnIndex: 10 },
        cell: {
          userEnteredFormat: {
            backgroundColor: { red: 1, green: 1, blue: 1 },
            textFormat: {
              bold: false,
              italic: false,
              fontSize: 10,
              fontFamily: 'Arial',
              foregroundColor: { red: 0.13, green: 0.13, blue: 0.13 },
            },
            verticalAlignment: 'MIDDLE',
            horizontalAlignment: 'LEFT',
            borders: { top: borderStyle, bottom: borderStyle, left: borderStyle, right: borderStyle },
          },
        },
        fields: 'userEnteredFormat(backgroundColor,textFormat,verticalAlignment,horizontalAlignment,borders)',
      },
    },
    // 2. Cột A (Tx_ID): Plain Text
    {
      repeatCell: {
        range: { sheetId: id, startRowIndex, endRowIndex, startColumnIndex: 0, endColumnIndex: 1 },
        cell: { userEnteredFormat: { numberFormat: { type: 'TEXT' } } },
        fields: 'userEnteredFormat.numberFormat',
      },
    },
    // 3. Cột B (Date): yyyy-mm-dd, căn giữa
    {
      repeatCell: {
        range: { sheetId: id, startRowIndex, endRowIndex, startColumnIndex: 1, endColumnIndex: 2 },
        cell: {
          userEnteredFormat: {
            numberFormat: { type: 'DATE', pattern: 'yyyy-mm-dd' },
            horizontalAlignment: 'CENTER',
          },
        },
        fields: 'userEnteredFormat(numberFormat,horizontalAlignment)',
      },
    },
    // 4. Cột C-D (Year, Month): Số nguyên, căn giữa
    {
      repeatCell: {
        range: { sheetId: id, startRowIndex, endRowIndex, startColumnIndex: 2, endColumnIndex: 4 },
        cell: {
          userEnteredFormat: {
            numberFormat: { type: 'NUMBER', pattern: '0' },
            horizontalAlignment: 'CENTER',
          },
        },
        fields: 'userEnteredFormat(numberFormat,horizontalAlignment)',
      },
    },
    // 5. Cột E (Type): Căn giữa (giữ nguyên dropdown chip màu có sẵn)
    {
      repeatCell: {
        range: { sheetId: id, startRowIndex, endRowIndex, startColumnIndex: 4, endColumnIndex: 5 },
        cell: { userEnteredFormat: { horizontalAlignment: 'CENTER' } },
        fields: 'userEnteredFormat.horizontalAlignment',
      },
    },
    // 6. Cột G (Amount): Tiền VND #,##0 "₫", căn phải
    {
      repeatCell: {
        range: { sheetId: id, startRowIndex, endRowIndex, startColumnIndex: 6, endColumnIndex: 7 },
        cell: {
          userEnteredFormat: {
            numberFormat: { type: 'CURRENCY', pattern: '#,##0 "₫"' },
            horizontalAlignment: 'RIGHT',
          },
        },
        fields: 'userEnteredFormat(numberFormat,horizontalAlignment)',
      },
    },
  ];

  try {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: { requests: buildRequests(sheetId) },
    });
  } catch (err) {
    // Nếu sheetId cache bị cũ (VD: xóa & tạo lại tab Transactions), refresh 1 lần rồi thử lại
    sheetIdCache.delete(spreadsheetId);
    const refreshedSheetId = await getTransactionsSheetId(sheets, spreadsheetId, true);
    if (refreshedSheetId == null || refreshedSheetId === sheetId) throw err;

    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: { requests: buildRequests(refreshedSheetId) },
    });
  }
}

async function handleUndo(sheets, spreadsheetId) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: 'Transactions!A:J',
    valueRenderOption: 'UNFORMATTED_VALUE',
  });
  const rows = res.data.values || [];
  if (rows.length <= 1) {
    return '⚠️ Chưa có giao dịch nào để hoàn tác.';
  }

  const lastRowIndex = rows.length; // 1-based
  const lastRow = rows[rows.length - 1];

  // Chỉ xóa nội dung ô để giữ nguyên toàn bộ format và dropdown của hàng
  await sheets.spreadsheets.values.clear({
    spreadsheetId,
    range: `Transactions!A${lastRowIndex}:J${lastRowIndex}`,
  });

  const rawAmount = lastRow[6];
  const parsedAmount = Number(rawAmount);
  const amountFmt =
    rawAmount !== '' && rawAmount != null && Number.isFinite(parsedAmount)
      ? `${parsedAmount.toLocaleString('vi-VN')}đ`
      : String(rawAmount || '0đ');
  return `↩️ Đã xóa dòng gần nhất:\n<b>${lastRow[4] ?? ''}</b> | ${amountFmt} | ${lastRow[5] ?? ''} | ${lastRow[8] ?? ''}`;
}

async function processMessage({ chatId, text, updateKey }) {
  let statusMsgId = null;

  try {
    const firstSpaceIdx = text.search(/\s/);
    const cmdToken = firstSpaceIdx === -1 ? text : text.slice(0, firstSpaceIdx);
    const cmd = cmdToken.split('@')[0].toLowerCase();
    const args = firstSpaceIdx === -1 ? '' : text.slice(firstSpaceIdx).trim();

    if (cmd === '/start') {
      await sendTelegram(
        chatId,
        '👋 Nhắn tin chi tiêu tự nhiên (VD: <i>"sáng phở 55k momo, trưa đổ xăng 80k"</i>).\n' +
          'Gõ /balance (hoặc /sodu) để xem số tiền còn lại.\n' +
          'Gõ /summary (hoặc /thongke) [tháng | tháng/năm | năm] để xem tổng quan chi tiêu theo danh mục (VD: <code>/summary</code>, <code>/summary 12/2026</code>, <code>/summary 2026</code>).\n' +
          'Gõ /undo để xóa dòng vừa ghi gần nhất.'
      );
      return;
    }

    const sheets = getSheetsClient();
    const spreadsheetId = process.env.GOOGLE_SHEET_ID;

    if (cmd === '/balance' || cmd === '/sodu') {
      statusMsgId = await sendTelegram(chatId, '⏳ Đang xử lý...').catch(() => null);
      const msg = await handleBalance(sheets, spreadsheetId);
      await replyOrEditTelegram(chatId, statusMsgId, msg);
      return;
    }

    if (cmd === '/summary' || cmd === '/thongke' || cmd === '/baocao' || cmd === '/report') {
      statusMsgId = await sendTelegram(chatId, '⏳ Đang xử lý...').catch(() => null);
      const msg = await handleSummary(sheets, spreadsheetId, args);
      await replyOrEditTelegram(chatId, statusMsgId, msg);
      return;
    }

    if (cmd === '/undo') {
      statusMsgId = await sendTelegram(chatId, '⏳ Đang xử lý...').catch(() => null);
      const msg = await handleUndo(sheets, spreadsheetId);
      await replyOrEditTelegram(chatId, statusMsgId, msg);
      return;
    }

    // Gửi trạng thái "Đang xử lý..." song song với kiểm tra trùng tầng Google Sheets (Lớp 2a)
    const [sentMsgId, alreadyRecorded] = await Promise.all([
      sendTelegram(chatId, '⏳ Đang xử lý...').catch(() => null),
      hasUpdateBeenRecorded(sheets, spreadsheetId, updateKey),
    ]);
    statusMsgId = sentMsgId;

    if (alreadyRecorded) {
      await deleteTelegramMessage(chatId, statusMsgId);
      return;
    }

    const { transactions = [] } = await parseMessageWithGemini(text);

    if (transactions.length === 0) {
      await replyOrEditTelegram(
        chatId,
        statusMsgId,
        '🤔 Chưa thấy khoản thu/chi nào trong tin nhắn này. Thử nhắn kiểu: <i>"ăn trưa 45k"</i> hoặc <i>"nhận lương 15tr"</i>.'
      );
      return;
    }

    // Lớp 2b: Kiểm tra lại ngay trước khi append để giảm thiểu race condition giữa 2 instance
    if (await hasUpdateBeenRecorded(sheets, spreadsheetId, updateKey)) {
      await deleteTelegramMessage(chatId, statusMsgId);
      return;
    }

    const txKey = updateKey || Date.now().toString().slice(-6);
    const rowsToAppend = transactions.map((tx, idx) => {
      const [year, month] = tx.date.split('-').map(Number);
      const txId = `${tx.date.replace(/-/g, '')}-${txKey}-${idx}`;
      return [
        txId,
        tx.date,
        year,
        month,
        tx.type,
        tx.category,
        Math.abs(Number(tx.amount)),
        tx.account,
        tx.note,
        text,
      ];
    });

    const appendRes = await sheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'Transactions!A:J',
      valueInputOption: 'USER_ENTERED',
      insertDataOption: 'OVERWRITE',
      requestBody: { values: rowsToAppend },
    });

    const lines = transactions.map((tx) => {
      const icon = tx.type === 'Cash In' ? '🟢 +' : '🔴 -';
      const amt = Math.abs(Number(tx.amount)).toLocaleString('vi-VN');
      return `${icon}<b>${amt}đ</b> | ${tx.category} (${tx.account})\n   📝 ${tx.note} • ${tx.date}`;
    });

    await Promise.all([
      formatTransactionRows(sheets, spreadsheetId, appendRes.data.updates?.updatedRange).catch((err) => {
        console.error('Format transaction rows error:', err);
      }),
      replyOrEditTelegram(
        chatId,
        statusMsgId,
        `✅ <b>Đã ghi ${transactions.length} giao dịch:</b>\n\n${lines.join('\n\n')}`
      ),
    ]);
  } catch (err) {
    console.error('Webhook error:', err);
    const status = getGeminiErrorStatus(err);
    const msg = String(err?.message || '');
    const isRateLimit = status === 429 || /RESOURCE_EXHAUSTED|quota|rate.?limit/i.test(msg);
    const isOverloadOrTimeout =
      status === 503 ||
      status === 504 ||
      err?.name === 'AbortError' ||
      err?.code === 'ETIMEDOUT' ||
      err?.code === 'ECONNABORTED' ||
      /UNAVAILABLE|DEADLINE_EXCEEDED|high demand|overloaded|timeout|aborted/i.test(msg);

    let errorMsg;
    if (isRateLimit) {
      errorMsg = '⚠️ Các model AI hiện đang chạm giới hạn (429). Bạn vui lòng thử lại sau ít phút nhé.';
    } else if (isOverloadOrTimeout) {
      errorMsg =
        '⏱️ Hệ thống AI đang quá tải hoặc phản hồi quá lâu (503/504). Bạn vui lòng gửi lại tin nhắn sau vài giây nhé.';
    } else {
      errorMsg = `❌ Có lỗi xảy ra: <code>${escapeHtml(msg || String(err))}</code>`;
    }

    await replyOrEditTelegram(chatId, statusMsgId, errorMsg).catch((tgErr) => {
      console.error('Send Telegram error failed:', tgErr);
    });
  }
}

export default function handler(req, res) {
  if (req.method !== 'POST') {
    return res.status(200).send('Expense Bot Webhook is running.');
  }

  // Xác thực request đến từ Telegram
  const secret = process.env.TELEGRAM_WEBHOOK_SECRET;
  if (secret && req.headers['x-telegram-bot-api-secret-token'] !== secret) {
    return res.status(401).json({ error: 'Unauthorized' });
  }

  const message = req.body?.message;
  const chatId = message?.chat?.id;
  const text = message?.text?.trim();

  if (!chatId || !text) {
    return res.status(200).json({ ok: true });
  }

  // Chỉ cho phép chính bạn sử dụng bot
  if (process.env.TELEGRAM_ALLOWED_CHAT_ID && String(chatId) !== String(process.env.TELEGRAM_ALLOWED_CHAT_ID)) {
    return res.status(200).json({ ok: true });
  }

  // Lớp 1: Chống trùng tức thì trong RAM theo update_id / message_id
  const updateKey = getUpdateKey(req.body, chatId, message);
  if (updateKey && !markUpdateIfNew(updateKey)) {
    return res.status(200).json({ ok: true, duplicate: true });
  }

  // Trả 200 ngay cho Telegram để tránh retry khi xử lý lâu; giữ tiến trình chạy nền qua waitUntil
  waitUntil(processMessage({ chatId, text, updateKey }));
  return res.status(200).json({ ok: true });
}
