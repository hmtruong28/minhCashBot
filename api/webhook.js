import { GoogleGenAI } from '@google/genai';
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
  'Khác',
];

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

function getSheetsClient() {
  const auth = new google.auth.JWT({
    email: process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL,
    key: process.env.GOOGLE_PRIVATE_KEY?.replace(/\\n/g, '\n'),
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
  return google.sheets({ version: 'v4', auth });
}

async function sendTelegram(chatId, text) {
  await fetch(`https://api.telegram.org/bot${process.env.TELEGRAM_BOT_TOKEN}/sendMessage`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      chat_id: chatId,
      text,
      parse_mode: 'HTML',
    }),
  });
}

function getTodayVN() {
  return new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Ho_Chi_Minh',
  }).format(new Date()); // YYYY-MM-DD
}

async function parseMessageWithGemini(text) {
  const today = getTodayVN();
  const model = process.env.GEMINI_MODEL || 'gemini-4-hydrogen';

  const response = await ai.models.generateContent({
    model,
    contents: text,
    config: {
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
    },
  });

  return JSON.parse(response.text);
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

  const meta = await sheets.spreadsheets.get({
    spreadsheetId,
    fields: 'sheets.properties(sheetId,title)',
  });
  const txSheet = meta.data.sheets?.find((s) => s.properties.title === 'Transactions');
  if (!txSheet) return;

  const sheetId = txSheet.properties.sheetId;
  const borderStyle = {
    style: 'SOLID',
    color: { red: 0.88, green: 0.88, blue: 0.88 },
  };

  await sheets.spreadsheets.batchUpdate({
    spreadsheetId,
    requestBody: {
      requests: [
        // 1. Nền trắng, chữ thường, viền chuẩn cho cả 10 cột A:J (không đè Data Validation)
        {
          repeatCell: {
            range: { sheetId, startRowIndex, endRowIndex, startColumnIndex: 0, endColumnIndex: 10 },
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
            range: { sheetId, startRowIndex, endRowIndex, startColumnIndex: 0, endColumnIndex: 1 },
            cell: { userEnteredFormat: { numberFormat: { type: 'TEXT' } } },
            fields: 'userEnteredFormat.numberFormat',
          },
        },
        // 3. Cột B (Date): yyyy-mm-dd, căn giữa
        {
          repeatCell: {
            range: { sheetId, startRowIndex, endRowIndex, startColumnIndex: 1, endColumnIndex: 2 },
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
            range: { sheetId, startRowIndex, endRowIndex, startColumnIndex: 2, endColumnIndex: 4 },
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
            range: { sheetId, startRowIndex, endRowIndex, startColumnIndex: 4, endColumnIndex: 5 },
            cell: { userEnteredFormat: { horizontalAlignment: 'CENTER' } },
            fields: 'userEnteredFormat.horizontalAlignment',
          },
        },
        // 6. Cột G (Amount): Tiền VND #,##0 "₫", căn phải
        {
          repeatCell: {
            range: { sheetId, startRowIndex, endRowIndex, startColumnIndex: 6, endColumnIndex: 7 },
            cell: {
              userEnteredFormat: {
                numberFormat: { type: 'CURRENCY', pattern: '#,##0 "₫"' },
                horizontalAlignment: 'RIGHT',
              },
            },
            fields: 'userEnteredFormat(numberFormat,horizontalAlignment)',
          },
        },
      ],
    },
  });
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

export default async function handler(req, res) {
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

  try {
    const cmd = text.split(/\s+/)[0].split('@')[0].toLowerCase();

    if (cmd === '/start') {
      await sendTelegram(
        chatId,
        '👋 Nhắn tin chi tiêu tự nhiên (VD: <i>"sáng phở 55k momo, trưa đổ xăng 80k"</i>).\n' +
          'Gõ /balance (hoặc /sodu) để xem số tiền còn lại.\n' +
          'Gõ /undo để xóa dòng vừa ghi gần nhất.'
      );
      return res.status(200).json({ ok: true });
    }

    const sheets = getSheetsClient();
    const spreadsheetId = process.env.GOOGLE_SHEET_ID;

    if (cmd === '/balance' || cmd === '/sodu') {
      const msg = await handleBalance(sheets, spreadsheetId);
      await sendTelegram(chatId, msg);
      return res.status(200).json({ ok: true });
    }

    if (cmd === '/undo') {
      const msg = await handleUndo(sheets, spreadsheetId);
      await sendTelegram(chatId, msg);
      return res.status(200).json({ ok: true });
    }

    const { transactions = [] } = await parseMessageWithGemini(text);

    if (transactions.length === 0) {
      await sendTelegram(
        chatId,
        '🤔 Chưa thấy khoản thu/chi nào trong tin nhắn này. Thử nhắn kiểu: <i>"ăn trưa 45k"</i> hoặc <i>"nhận lương 15tr"</i>.'
      );
      return res.status(200).json({ ok: true });
    }

    const nowStamp = Date.now().toString().slice(-6);
    const rowsToAppend = transactions.map((tx, idx) => {
      const [year, month] = tx.date.split('-').map(Number);
      const txId = `${tx.date.replace(/-/g, '')}-${nowStamp}${idx}`;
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

    await formatTransactionRows(sheets, spreadsheetId, appendRes.data.updates?.updatedRange);

    const lines = transactions.map((tx) => {
      const icon = tx.type === 'Cash In' ? '🟢 +' : '🔴 -';
      const amt = Math.abs(Number(tx.amount)).toLocaleString('vi-VN');
      return `${icon}<b>${amt}đ</b> | ${tx.category} (${tx.account})\n   📝 ${tx.note} • ${tx.date}`;
    });

    await sendTelegram(chatId, `✅ <b>Đã ghi ${transactions.length} giao dịch:</b>\n\n${lines.join('\n\n')}`);
  } catch (err) {
    console.error('Webhook error:', err);
    await sendTelegram(chatId, `❌ Có lỗi xảy ra: <code>${err.message}</code>`);
  }

  // Luôn trả 200 để Telegram không gửi lặp lại tin nhắn bị lỗi
  return res.status(200).json({ ok: true });
}
