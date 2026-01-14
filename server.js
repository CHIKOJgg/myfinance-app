require('dotenv').config();
const express = require('express');
const mongoose = require('mongoose');
const cors = require('cors');
const path = require('path');
const crypto = require('crypto');
const TelegramBot = require('node-telegram-bot-api');
const cron = require('node-cron');
const ExcelJS = require('exceljs');

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static('public'));

// --- Инициализация Бота ---
const bot = new TelegramBot(process.env.BOT_TOKEN, { polling: true });

// --- Подключение к БД ---
mongoose
  .connect(process.env.MONGO_URI)
  .then(() => console.log('MongoDB Connected'));

// --- Схемы Данных ---
const Snapshot = mongoose.model(
  'Snapshot',
  new mongoose.Schema({
    userId: Number,
    date: { type: Date, default: Date.now },
    cash: Number,
    card: Number,
    broker: Number,
    usd: Number,
    usdRate: Number,
    totalByn: Number,
  })
);

const User = mongoose.model(
  'User',
  new mongoose.Schema({
    userId: { type: Number, unique: true },
    chatId: Number,
    firstName: String,
  })
);

// --- Утилиты ---
function verifyTelegram(initData) {
  const urlParams = new URLSearchParams(initData);
  const hash = urlParams.get('hash');
  urlParams.delete('hash');
  const dataCheckString = Array.from(urlParams.entries())
    .sort()
    .map(([k, v]) => `${k}=${v}`)
    .join('\n');
  const secret = crypto
    .createHmac('sha256', 'WebAppData')
    .update(process.env.BOT_TOKEN)
    .digest();
  const hmac = crypto
    .createHmac('sha256', secret)
    .update(dataCheckString)
    .digest('hex');
  return hmac === hash ? JSON.parse(urlParams.get('user')) : null;
}

const auth = async (req, res, next) => {
  const user = verifyTelegram(req.headers['x-tg-init-data']);
  if (!user) return res.status(401).send('Unauthorized');
  req.user = user;
  await User.findOneAndUpdate(
    { userId: user.id },
    { userId: user.id, chatId: user.id, firstName: user.first_name },
    { upsert: true }
  );
  next();
};

async function getUsdRate() {
  try {
    const r = await fetch('https://api.nbrb.by/exrates/rates/431');
    const d = await r.json();
    return d.Cur_OfficialRate;
  } catch {
    return 3.3;
  }
}

// --- API Маршруты ---
app.get('/', (req, res) =>
  res.sendFile(path.join(__dirname, 'public', 'index.html'))
);

app.post('/api/snapshot', auth, async (req, res) => {
  const rate = await getUsdRate();
  const { cash, card, broker, usd } = req.body;
  const totalByn = +cash + +card + +broker + +usd * rate;
  const s = new Snapshot({
    userId: req.user.id,
    cash,
    card,
    broker,
    usd,
    usdRate: rate,
    totalByn,
  });
  await s.save();
  res.json({ success: true, rate });
});

app.get('/api/chart', auth, async (req, res) => {
  const data = await Snapshot.find({ userId: req.user.id })
    .sort({ date: 1 })
    .limit(30);
  res.json({
    labels: data.map((d) =>
      d.date.toLocaleDateString('ru-RU', { day: '2-digit', month: '2-digit' })
    ),
    total: data.map((d) => d.totalByn),
    cash: data.map((d) => d.cash),
    card: data.map((d) => d.card),
    broker: data.map((d) => d.broker),
    usd: data.map((d) => d.usd * d.usdRate),
  });
});

app.get('/api/export', auth, async (req, res) => {
  const data = await Snapshot.find({ userId: req.user.id }).sort({ date: 1 });
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Finance');
  ws.columns = [
    { header: 'Дата', key: 'date' },
    { header: 'Нал', key: 'cash' },
    { header: 'Карта', key: 'card' },
    { header: 'Брокер', key: 'broker' },
    { header: 'USD', key: 'usd' },
    { header: 'Курс', key: 'usdRate' },
    { header: 'Итого BYN', key: 'totalByn' },
  ];
  data.forEach((d) =>
    ws.addRow({ ...d._doc, date: d.date.toLocaleDateString() })
  );
  res.setHeader(
    'Content-Type',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  );
  res.setHeader('Content-Disposition', `attachment; filename=finance.xlsx`);
  await wb.xlsx.write(res);
  res.end();
});

// --- Бот и Уведомления ---
bot.onText(/\/start/, (msg) =>
  bot.sendMessage(
    msg.chat.id,
    'Привет! Я буду напоминать тебе обновлять баланс раз в 2 недели.'
  )
);

cron.schedule('0 10 1,15 * *', async () => {
  // 1 и 15 числа месяца
  const users = await User.find();
  users.forEach((u) =>
    bot.sendMessage(u.chatId, '🔔 Время обновить финансовый отчет!', {
      reply_markup: {
        inline_keyboard: [
          [
            {
              text: 'Открыть приложение',
              web_app: { url: process.env.APP_URL },
            },
          ],
        ],
      },
    })
  );
});

app.listen(process.env.PORT || 3000);
