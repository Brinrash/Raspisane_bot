# Развёртывание Telegram-бота на отдельном VPS

Telegram-бот запускается отдельно от MAX-бота, но использует тот же источник расписания на Bothost. Он **не скачивает PDF и не запускает парсер**. Загрузкой файлов с сайта, разбором и изменением расписания продолжает заниматься основной сервер Bothost.

## Архитектура

- Bothost: MAX-бот, мониторинг сайта, PDF/XLSX-парсер, единые данные расписания и звонков.
- Зарубежный VPS: Telegram-бот на aiogram, отдельная SQLite-база Telegram-пользователей.
- Связь: Telegram-бот раз в минуту проверяет изменения через закрытый HTTPS endpoint Bothost.
- Уведомления: бот отправляет сообщение пользователям Telegram только по тем группам, чьё расписание изменилось; изменение звонков рассылается всем пользователям, которые уже запускали Telegram-бота.

## 1. Настрой Bothost

В переменных окружения существующего MAX-проекта добавь:

- `SCHEDULE_API_KEY` — случайный секретный ключ.

Сгенерировать ключ можно командой:

```bash
openssl rand -hex 32
```

Скопируй значение в Bothost и сохрани его для настройки VPS. Не публикуй ключ в GitHub и не отправляй его в чат.

Важно: endpoint `/api/v1/snapshot` работает через HTTP-сервер MAX Webhook. В логах Bothost должно быть:

```text
Режим работы: MAX Webhook
MAX Webhook HTTP server запущен
```

Если проект работает в режиме Long Polling, сначала настрой Webhook для MAX по инструкции `HOSTING_BOTHOST.md`. Без HTTP-сервера endpoint Telegram-бота недоступен.

После изменения переменных перезапусти/обнови проект Bothost и проверь:

- `https://ТВОЙ-ДОМЕН/health` — должен вернуть `{"status":"ok","service":"max-schedule-bot"}`.
- `https://ТВОЙ-ДОМЕН/api/v1/snapshot` без ключа должен вернуть HTTP 401. Это ожидаемо: API не должен отдавать расписание посторонним.

## 2. Создай Telegram-бота

1. Открой в Telegram `@BotFather`.
2. Отправь `/newbot`.
3. Укажи название и username, который заканчивается на `bot`.
4. Сохрани токен. Он нужен только на VPS в переменной `TG_BOT_TOKEN`.

Токен нельзя добавлять в GitHub или публиковать. Инструкция Telegram: https://core.telegram.org/bots/features#botfather

## 3. Подготовь VPS

Подойдёт обычный VPS с Ubuntu 24.04 или Debian 12/13, 1 vCPU и примерно 512 МБ–1 ГБ RAM для небольшого числа пользователей. Нужен исходящий HTTPS-доступ к Telegram и домену Bothost. Открывать входящие порты и настраивать домен для Telegram-бота не нужно: он использует Long Polling.

Подключись по SSH и выполни:

```bash
sudo apt update
sudo apt install -y git python3 python3-venv python3-pip
sudo adduser --system --group --home /opt/raspisanie-bot telegrambot
sudo git clone https://github.com/Brinrash/Raspisane_bot.git /opt/raspisanie-bot
sudo chown -R telegrambot:telegrambot /opt/raspisanie-bot
```

Создай виртуальное окружение и установи зависимости:

```bash
sudo -u telegrambot python3 -m venv /opt/raspisanie-bot/.venv
sudo -u telegrambot /opt/raspisanie-bot/.venv/bin/pip install --upgrade pip
sudo -u telegrambot /opt/raspisanie-bot/.venv/bin/pip install -r /opt/raspisanie-bot/requirements-telegram.txt
sudo -u telegrambot /opt/raspisanie-bot/.venv/bin/python -m py_compile /opt/raspisanie-bot/telegram_bot.py
```

Последняя команда проверяет синтаксис Python до запуска службы.

## 4. Настрой секреты Telegram-бота

Создай конфигурацию из шаблона:

```bash
sudo -u telegrambot cp /opt/raspisanie-bot/telegram.env.example /opt/raspisanie-bot/.env.telegram
sudo nano /opt/raspisanie-bot/.env.telegram
```

Заполни:

```env
TG_BOT_TOKEN=ТОКЕН_ОТ_BOTFATHER
SCHEDULE_API_URL=https://ТВОЙ-ДОМЕН-BOTHOST/api/v1/snapshot
SCHEDULE_API_KEY=ТОТ_ЖЕ_КЛЮЧ_ЧТО_В_BOTHOST
TIMEZONE=Europe/Moscow
TG_DATA_DIR=/opt/raspisanie-bot/telegram_data
LOG_LEVEL=INFO
```

Проверь, что:
- URL начинается с `https://` и заканчивается на `/api/v1/snapshot`.
- `SCHEDULE_API_KEY` в точности совпадает со значением на Bothost.
- токен Telegram — от нового Telegram-бота, а не токен MAX.

Защити файл и создай каталог данных:

```bash
sudo chown telegrambot:telegrambot /opt/raspisanie-bot/.env.telegram
sudo chmod 600 /opt/raspisanie-bot/.env.telegram
sudo install -d -o telegrambot -g telegrambot /opt/raspisanie-bot/telegram_data
```

## 5. Первый ручной запуск

```bash
sudo -u telegrambot /opt/raspisanie-bot/.venv/bin/python /opt/raspisanie-bot/telegram_bot.py
```

В логах ожидается сообщение:

```text
Подключение к общему расписанию успешно
```

Открой Telegram и отправь новому боту `/start`. Выбери курс и группу. Проверь кнопки «Сегодня», «Завтра», «На неделю» и «Звонки».

Останови ручной запуск сочетанием Ctrl+C.

Если увидишь HTTP 401 — ключи на серверах не совпадают. HTTP 503 — `SCHEDULE_API_KEY` не задан на Bothost. Ошибка соединения — проверь домен, HTTPS и доступность Bothost с VPS.

## 6. Автоматический запуск через systemd

Создай службу:

```bash
sudo nano /etc/systemd/system/telegram-schedule-bot.service
```

Содержимое:

```ini
[Unit]
Description=SPT Telegram Schedule Bot
After=network-online.target
Wants=network-online.target

[Service]
Type=simple
User=telegrambot
Group=telegrambot
WorkingDirectory=/opt/raspisanie-bot
EnvironmentFile=/opt/raspisanie-bot/.env.telegram
ExecStart=/opt/raspisanie-bot/.venv/bin/python -u /opt/raspisanie-bot/telegram_bot.py
Restart=always
RestartSec=5
NoNewPrivileges=true
PrivateTmp=true
ProtectSystem=strict
ProtectHome=true
ReadWritePaths=/opt/raspisanie-bot/telegram_data

[Install]
WantedBy=multi-user.target
```

Включи службу:

```bash
sudo systemctl daemon-reload
sudo systemctl enable --now telegram-schedule-bot
sudo systemctl status telegram-schedule-bot
```

Посмотреть журнал:

```bash
sudo journalctl -u telegram-schedule-bot -f
```

## 7. Обновление Telegram-бота

Когда в GitHub появятся новые изменения:

```bash
cd /opt/raspisanie-bot
sudo git pull --ff-only
sudo /opt/raspisanie-bot/.venv/bin/pip install -r /opt/raspisanie-bot/requirements-telegram.txt
sudo systemctl restart telegram-schedule-bot
```

## Что работает и где обновляется

| Возможность | Где выполняется |
|---|---|
| Скачивание недельных PDF и замен | Только Bothost |
| Разбор PDF/XLSX и объединение расписания | Только Bothost |
| Автопроверка сайта и адаптивный интервал | Только Bothost |
| Просмотр расписания в MAX | MAX-бот на Bothost |
| Просмотр расписания в Telegram | Telegram-бот на VPS |
| Выбор и хранение группы | Отдельная SQLite на каждом боте |
| Уведомления об изменениях групп | Оба бота |
| Уведомления об изменении звонков | Оба бота |

На первом этапе загрузка администратором файлов остаётся в текущем MAX-боте либо работает автоматический мониторинг официального сайта. Telegram-бот здесь предназначен для просмотра расписания и получения уведомлений; приём XLSX/PDF из Telegram для изменения общего расписания пока не включён.
