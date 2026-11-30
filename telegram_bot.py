from __future__ import annotations

import asyncio
import hashlib
import json
import logging
import os
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

import aiohttp
from aiogram import Bot, Dispatcher, F
from aiogram.filters import CommandStart
from aiogram.types import (
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)
from dotenv import load_dotenv

from bells import format_bells, pair_time
from group_picker import groups_by_course
from storage import UserStorage

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env.telegram")

BOT_TOKEN = os.getenv("TG_BOT_TOKEN", "").strip()
SCHEDULE_API_URL = os.getenv("SCHEDULE_API_URL", "").strip()
SCHEDULE_API_KEY = os.getenv("SCHEDULE_API_KEY", "").strip()
TIMEZONE = os.getenv("TIMEZONE", "Europe/Moscow").strip() or "Europe/Moscow"
DATA_DIR = Path(os.getenv("TG_DATA_DIR", str(BASE_DIR / "telegram_data"))).expanduser()
DATA_DIR.mkdir(parents=True, exist_ok=True)
USERS_DB = DATA_DIR / "telegram_users.sqlite3"
STATE_PATH = DATA_DIR / "telegram_state.json"

logging.basicConfig(
    level=os.getenv("LOG_LEVEL", "INFO").upper(),
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
logger = logging.getLogger("schedule-bot.telegram")

storage = UserStorage(USERS_DB)

MAIN_MENU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📅 Сегодня"), KeyboardButton(text="➡️ Завтра")],
        [KeyboardButton(text="◀️ Пред. неделя"), KeyboardButton(text="🗓 На неделю")],
        [KeyboardButton(text="След. неделя ▶️"), KeyboardButton(text="🎓 Группа")],
        [KeyboardButton(text="⏰ Звонки"), KeyboardButton(text="⚙️ Ещё")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Выберите действие",
)
MORE_MENU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="👤 Моя группа"), KeyboardButton(text="♻️ Сбросить группу")],
        [KeyboardButton(text="ℹ️ Помощь"), KeyboardButton(text="↩️ Главное меню")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Дополнительные действия",
)


def local_now() -> datetime:
    try:
        return datetime.now(ZoneInfo(TIMEZONE))
    except ZoneInfoNotFoundError:
        return datetime.now().astimezone()


def local_today() -> date:
    return local_now().date()


def split_text(value: str, limit: int = 3900) -> list[str]:
    chunks: list[str] = []
    current = ""
    for line in value.splitlines():
        if len(line) > limit:
            if current:
                chunks.append(current)
                current = ""
            for start in range(0, len(line), limit):
                chunks.append(line[start:start + limit])
            continue
        if current and len(current) + len(line) + 1 > limit:
            chunks.append(current)
            current = line
        else:
            current = f"{current}\n{line}" if current else line
    if current:
        chunks.append(current)
    return chunks or [""]


async def send_long(message: Message, text: str, *, reply_markup=None) -> None:
    parts = split_text(text)
    for index, part in enumerate(parts):
        markup = reply_markup if index == len(parts) - 1 else None
        await message.answer(part, reply_markup=markup)


class ScheduleApiClient:
    def __init__(self) -> None:
        self.session: aiohttp.ClientSession | None = None
        self.cached: dict[str, Any] | None = None
        self.cached_at = 0.0
        self.cache_seconds = 20

    async def __aenter__(self) -> "ScheduleApiClient":
        timeout = aiohttp.ClientTimeout(total=25, connect=10)
        self.session = aiohttp.ClientSession(
            timeout=timeout,
            headers={"Authorization": f"Bearer {SCHEDULE_API_KEY}", "Accept": "application/json"},
        )
        return self

    async def __aexit__(self, *_exc) -> None:
        if self.session:
            await self.session.close()
            self.session = None

    async def get_snapshot(self, *, refresh: bool = False) -> dict[str, Any]:
        if not refresh and self.cached is not None:
            import time
            if time.monotonic() - self.cached_at < self.cache_seconds:
                return self.cached
        if self.session is None:
            raise RuntimeError("HTTP session is not open")
        if not SCHEDULE_API_URL.startswith("https://"):
            raise RuntimeError("SCHEDULE_API_URL должен начинаться с https://")
        async with self.session.get(SCHEDULE_API_URL) as response:
            if response.status == 401:
                raise RuntimeError("API отклонил ключ доступа. Проверь SCHEDULE_API_KEY на обоих серверах.")
            if response.status == 503:
                raise RuntimeError("Общий API расписания выключен. Добавь SCHEDULE_API_KEY в настройки Bothost.")
            response.raise_for_status()
            payload = await response.json()
        if not isinstance(payload, dict) or not isinstance(payload.get("schedule"), dict):
            raise RuntimeError("API вернул некорректный снимок расписания.")
        self.cached = payload
        import time
        self.cached_at = time.monotonic()
        return payload


def course_keyboard(groups: dict[str, Any]) -> InlineKeyboardMarkup:
    grouped = groups_by_course(groups)
    rows = []
    for course, codes in grouped.items():
        title = f"{course} курс · {len(codes)} групп" if course <= 4 else f"Другие · {len(codes)} групп"
        rows.append([InlineKeyboardButton(text=title, callback_data=f"course:{course}")])
    rows.append([InlineKeyboardButton(text="↩️ Главное меню", callback_data="menu:home")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def group_keyboard(groups: dict[str, Any], course: int, page: int = 0) -> InlineKeyboardMarkup:
    grouped = groups_by_course(groups)
    codes = grouped.get(course, [])
    page_size = 24
    columns = 4
    pages = max(1, (len(codes) + page_size - 1) // page_size)
    page = max(0, min(page, pages - 1))
    selected = codes[page * page_size:(page + 1) * page_size]
    rows = []
    for start in range(0, len(selected), columns):
        rows.append([
            InlineKeyboardButton(text=code, callback_data=f"group:{code}")
            for code in selected[start:start + columns]
        ])
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton(text="⬅️ Назад", callback_data=f"page:{course}:{page - 1}"))
    nav.append(InlineKeyboardButton(text=f"{page + 1}/{pages}", callback_data="noop"))
    if page + 1 < pages:
        nav.append(InlineKeyboardButton(text="Вперёд ➡️", callback_data=f"page:{course}:{page + 1}"))
    rows.append(nav)
    rows.append([InlineKeyboardButton(text="↩️ К курсам", callback_data="menu:groups")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def render_lesson(lesson: dict[str, Any], day: date, bells: dict[str, Any]) -> str:
    subject_raw = str(lesson.get("subject") or "Без названия")
    subject = subject_raw
    import re
    subject = re.sub(r"\s*\(\s*[12]\s*п/г\s*\)", "", subject, flags=re.IGNORECASE)
    subject = re.sub(r"\s+", " ", subject).strip() or "Без названия"
    pair = int(lesson.get("pair") or 0)
    room = str(lesson.get("room") or "").strip()
    teacher = str(lesson.get("teacher") or "").strip()
    self_study = bool(lesson.get("self_study")) or bool(
        re.search(r"(?<![а-яё])с\s*/\s*р(?![а-яё])", subject_raw, re.IGNORECASE)
        or re.sub(r"\s+", "", room.casefold()) in {"с/р", "ср", "самостоятельнаяработа"}
        or "самостоятельная работа" in subject_raw.casefold()
    )
    if self_study:
        subject = re.sub(r"\s*(?:с\s*/\s*р|самостоятельная\s+работа)\s*$", "", subject, flags=re.IGNORECASE).strip()
        lines = ["📝 САМОСТОЯТЕЛЬНАЯ РАБОТА"]
        if subject:
            lines.append(subject)
        if teacher:
            lines.append(f"   👨‍🏫 {teacher}")
        return "\n".join(lines)

    lesson_time = pair_time(day, pair, bells)
    heading = (
        f"🟡 Классный час · {lesson_time}" if pair == 0 and lesson_time
        else "🟡 Классный час" if pair == 0
        else f"🔹 {pair} пара · {lesson_time}" if lesson_time
        else f"🔹 {pair} пара"
    )
    lines = [heading]
    if not (pair == 0 and subject.casefold() == "классный час"):
        lines.append(subject)
    if room:
        lines.append(f"   📍 Каб.: {room}")
    if teacher:
        lines.append(f"   👨‍🏫 {teacher}")
    return "\n".join(lines)


def render_day(group_code: str, day: date, schedule: dict[str, Any], bells: dict[str, Any]) -> str:
    group = schedule.get("groups", {}).get(str(group_code))
    if not group:
        return f"Группа {group_code} отсутствует в текущем расписании. Выбери группу заново."
    lines = [f"🎓 ГРУППА: {group_code}"]
    updated = schedule.get("schedule_updated_at") or schedule.get("parsed_at")
    if updated:
        try:
            label = datetime.fromisoformat(str(updated).replace("Z", "+00:00")).strftime("%d.%m.%Y %H:%M")
            lines.append(f"🕒 Обновлено: {label}")
        except ValueError:
            pass
    weekday = ["ПОНЕДЕЛЬНИК", "ВТОРНИК", "СРЕДА", "ЧЕТВЕРГ", "ПЯТНИЦА", "СУББОТА", "ВОСКРЕСЕНЬЕ"][day.weekday()]
    lines.extend(["━━━━━━━━━━━━━━━━━━", f"📅 {weekday} {day:%d.%m.%Y}", "━━━━━━━━━━━━━━━━━━"])
    lessons = group.get("days", {}).get(day.isoformat())
    if not lessons:
        lines.append("На эту дату занятий в опубликованном расписании нет.")
    else:
        for lesson in sorted(lessons, key=lambda x: (int(x.get("pair") or 0), int(x.get("lesson_number") or 0))):
            lines.extend(["", render_lesson(lesson, day, bells)])
    return "\n".join(lines)


def render_week(group_code: str, offset: int, schedule: dict[str, Any], bells: dict[str, Any]) -> str:
    group = schedule.get("groups", {}).get(str(group_code))
    if not group:
        return f"Группа {group_code} отсутствует в текущем расписании. Выбери группу заново."
    today = local_today()
    monday = today - timedelta(days=today.weekday()) + timedelta(weeks=offset)
    sunday = monday + timedelta(days=6)
    days = group.get("days", {})
    dates = [value for value in sorted(days) if monday.isoformat() <= value <= sunday.isoformat()]
    titles = {-1: "ПРЕДЫДУЩАЯ НЕДЕЛЯ", 0: "ТЕКУЩАЯ НЕДЕЛЯ", 1: "СЛЕДУЮЩАЯ НЕДЕЛЯ"}
    lines = [
        f"🎓 ГРУППА: {group_code}",
        f"🗓 {titles.get(offset, 'НЕДЕЛЯ')}",
        f"{monday:%d.%m.%Y} — {sunday:%d.%m.%Y}",
        "━━━━━━━━━━━━━━━━━━",
    ]
    if not dates:
        available = sorted(days)
        if available:
            first = date.fromisoformat(available[0])
            last = date.fromisoformat(available[-1])
            lines.append(f"На эту неделю занятий не найдено. В базе есть расписание: {first:%d.%m.%Y} — {last:%d.%m.%Y}.")
        else:
            lines.append("Расписание на эту неделю пока не опубликовано.")
        return "\n".join(lines)
    for date_text in dates:
        day = date.fromisoformat(date_text)
        weekday = ["ПОНЕДЕЛЬНИК", "ВТОРНИК", "СРЕДА", "ЧЕТВЕРГ", "ПЯТНИЦА", "СУББОТА", "ВОСКРЕСЕНЬЕ"][day.weekday()]
        lines.extend(["", f"📅 {weekday} {day:%d.%m.%Y}", "━━━━━━━━━━━━━━━━━━"])
        lessons = days.get(date_text) or []
        if not lessons:
            lines.append("На эту дату занятий в опубликованном расписании нет.")
        else:
            for lesson in sorted(lessons, key=lambda x: (int(x.get("pair") or 0), int(x.get("lesson_number") or 0))):
                lines.extend(["", render_lesson(lesson, day, bells)])
    return "\n".join(lines)


def render_bells(day: date, bells: dict[str, Any]) -> str:
    overrides = bells.get("overrides", {})
    if day.weekday() >= 5 and day.isoformat() not in overrides:
        next_school_day = day + timedelta(days=7 - day.weekday())
        return (
            f"🔔 {day:%d.%m.%Y} — выходной, занятий нет.\n"
            f"Ближайший учебный день: {next_school_day:%d.%m.%Y}.\n\n"
            f"{format_bells(next_school_day, bells)}"
        )
    return format_bells(day, bells)


def read_state() -> dict[str, Any]:
    try:
        value = json.loads(STATE_PATH.read_text(encoding="utf-8"))
        return value if isinstance(value, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def write_state(value: dict[str, Any]) -> None:
    temporary = STATE_PATH.with_suffix(".tmp")
    temporary.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")
    temporary.replace(STATE_PATH)


def bells_digest(value: dict[str, Any]) -> str:
    payload = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


async def notification_loop(bot: Bot, api: ScheduleApiClient) -> None:
    state = read_state()
    try:
        first_snapshot = await api.get_snapshot(refresh=True)
        latest_stamp = str(first_snapshot.get("schedule", {}).get("schedule_updated_at") or "")
        if not state.get("last_schedule_updated_at"):
            state["last_schedule_updated_at"] = latest_stamp
        if not state.get("last_bells_digest"):
            state["last_bells_digest"] = bells_digest(first_snapshot.get("bells", {}))
        write_state(state)
    except Exception:
        logger.exception("Не удалось получить начальное состояние общего расписания")
    while True:
        await asyncio.sleep(60)
        try:
            snapshot = await api.get_snapshot(refresh=True)
            schedule = snapshot["schedule"]
            stamp = str(schedule.get("schedule_updated_at") or "")
            previous = str(state.get("last_schedule_updated_at") or "")
            if stamp and stamp != previous:
                updates = [
                    item for item in schedule.get("update_history", [])
                    if str(item.get("at") or "") > previous
                ]
                changed_groups: set[str] = set()
                changed_dates: set[str] = set()
                for item in updates:
                    changed_groups.update(str(code) for code in item.get("changed_group_codes", []))
                    changed_dates.update(str(value) for value in item.get("changed_dates", []))
                if changed_groups:
                    users = storage.users_for_groups(sorted(changed_groups))
                    date_labels = []
                    for value in sorted(changed_dates):
                        try:
                            date_labels.append(date.fromisoformat(value).strftime("%d.%m"))
                        except ValueError:
                            date_labels.append(value)
                    for user_id, group_code in users:
                        suffix = f" на {', '.join(date_labels)}" if date_labels else ""
                        try:
                            await bot.send_message(
                                user_id,
                                f"🔔 Расписание группы {group_code} обновилось{suffix}. Открой «На неделю», чтобы посмотреть актуальные занятия.",
                                reply_markup=MAIN_MENU,
                            )
                        except Exception:
                            logger.exception("Не удалось уведомить Telegram-пользователя %s", user_id)
                state["last_schedule_updated_at"] = stamp
                write_state(state)

            current_bells_digest = bells_digest(snapshot.get("bells", {}))
            previous_bells_digest = str(state.get("last_bells_digest") or "")
            if previous_bells_digest and current_bells_digest != previous_bells_digest:
                notified: set[int] = set()
                for user_id, _group_code in storage.all_users():
                    if user_id in notified:
                        continue
                    notified.add(user_id)
                    try:
                        await bot.send_message(
                            user_id,
                            "🔔 Изменилось расписание звонков. Открой раздел «Звонки», чтобы посмотреть актуальное время.",
                            reply_markup=MAIN_MENU,
                        )
                    except Exception:
                        logger.exception("Не удалось уведомить Telegram-пользователя %s об изменении звонков", user_id)
            state["last_bells_digest"] = current_bells_digest
            write_state(state)
        except asyncio.CancelledError:
            raise
        except Exception:
            logger.exception("Ошибка фоновой синхронизации расписания")


async def main() -> None:
    if not BOT_TOKEN:
        raise RuntimeError("Не задан TG_BOT_TOKEN в .env.telegram")
    if not SCHEDULE_API_URL or not SCHEDULE_API_KEY:
        raise RuntimeError("Укажи SCHEDULE_API_URL и SCHEDULE_API_KEY в .env.telegram")

    dp = Dispatcher()
    router = dp

    @router.message(CommandStart())
    async def start(message: Message, api: ScheduleApiClient) -> None:
        snapshot = await api.get_snapshot()
        group = storage.get_group(message.from_user.id)
        greeting = "Привет! Я бот расписания СПТ."
        if group and group in snapshot["schedule"].get("groups", {}):
            greeting += f"\nТвоя группа: {group}. Выбирай нужный раздел в меню."
            await message.answer(greeting, reply_markup=MAIN_MENU)
        else:
            await message.answer(greeting + "\nСначала выбери курс и группу:", reply_markup=MAIN_MENU)
            await message.answer("Выбери курс:", reply_markup=course_keyboard(snapshot["schedule"].get("groups", {})))

    @router.callback_query()
    async def callbacks(callback: CallbackQuery, api: ScheduleApiClient) -> None:
        try:
            snapshot = await api.get_snapshot()
            schedule = snapshot["schedule"]
            bells = snapshot.get("bells", {})
            data = callback.data or ""
            user_id = callback.from_user.id
            if data == "noop":
                await callback.answer("Выбор страницы")
                return
            if data == "menu:home":
                await callback.message.answer("Главное меню расписания.", reply_markup=MAIN_MENU)
            elif data == "menu:groups":
                await callback.message.answer("Выбери курс:", reply_markup=course_keyboard(schedule.get("groups", {})))
            elif data.startswith("course:"):
                course = int(data.split(":", 1)[1])
                await callback.message.answer("Выбери группу:", reply_markup=group_keyboard(schedule.get("groups", {}), course))
            elif data.startswith("page:"):
                _, course_text, page_text = data.split(":")
                await callback.message.answer(
                    "Выбери группу:",
                    reply_markup=group_keyboard(schedule.get("groups", {}), int(course_text), int(page_text)),
                )
            elif data.startswith("group:"):
                code = data.split(":", 1)[1]
                if code not in schedule.get("groups", {}):
                    await callback.message.answer("Этой группы больше нет в расписании. Выбери заново.")
                    await callback.message.answer("Выбери курс:", reply_markup=course_keyboard(schedule.get("groups", {})))
                else:
                    storage.set_group(user_id, code)
                    await callback.message.answer(f"✅ Группа {code} сохранена.", reply_markup=MAIN_MENU)
            else:
                await callback.message.answer("Кнопка устарела. Напиши /start.", reply_markup=MAIN_MENU)
            await callback.answer()
        except Exception as exc:
            logger.exception("Ошибка обработки Telegram callback")
            await callback.answer("Не удалось выполнить действие", show_alert=True)
            if callback.message:
                await callback.message.answer(f"Ошибка: {exc}", reply_markup=MAIN_MENU)

    @router.message(F.text)
    async def text_commands(message: Message, api: ScheduleApiClient) -> None:
        raw = (message.text or "").strip()
        normalized = raw.lower()
        command = normalized.split("@", 1)[0].split()[0] if normalized else ""
        user_id = message.from_user.id
        try:
            snapshot = await api.get_snapshot()
            schedule = snapshot["schedule"]
            bells = snapshot.get("bells", {})
            group = storage.get_group(user_id)
            if command in {"/menu"} or normalized in {"меню", "↩️ главное меню"}:
                await message.answer("Главное меню расписания.", reply_markup=MAIN_MENU)
            elif command in {"/group"} or normalized in {"🎓 группа", "выбрать группу", "сменить группу"}:
                await message.answer("Выбери курс:", reply_markup=course_keyboard(schedule.get("groups", {})))
            elif command in {"/today"} or normalized == "📅 сегодня":
                if not group:
                    await message.answer("Сначала выбери группу.", reply_markup=course_keyboard(schedule.get("groups", {})))
                else:
                    await send_long(message, render_day(group, local_today(), schedule, bells), reply_markup=MAIN_MENU)
            elif command in {"/tomorrow"} or normalized == "➡️ завтра":
                if not group:
                    await message.answer("Сначала выбери группу.", reply_markup=course_keyboard(schedule.get("groups", {})))
                else:
                    await send_long(message, render_day(group, local_today() + timedelta(days=1), schedule, bells), reply_markup=MAIN_MENU)
            elif command in {"/week"} or normalized == "🗓 на неделю":
                if not group:
                    await message.answer("Сначала выбери группу.", reply_markup=course_keyboard(schedule.get("groups", {})))
                else:
                    await send_long(message, render_week(group, 0, schedule, bells), reply_markup=MAIN_MENU)
            elif command in {"/prevweek"} or normalized == "◀️ пред. неделя":
                if not group:
                    await message.answer("Сначала выбери группу.", reply_markup=course_keyboard(schedule.get("groups", {})))
                else:
                    await send_long(message, render_week(group, -1, schedule, bells), reply_markup=MAIN_MENU)
            elif command in {"/nextweek"} or normalized == "след. неделя ▶️":
                if not group:
                    await message.answer("Сначала выбери группу.", reply_markup=course_keyboard(schedule.get("groups", {})))
                else:
                    await send_long(message, render_week(group, 1, schedule, bells), reply_markup=MAIN_MENU)
            elif command == "/bells" or normalized == "⏰ звонки":
                target_day = local_today()
                if len(raw.split(maxsplit=1)) == 2:
                    try:
                        target_day = datetime.strptime(raw.split(maxsplit=1)[1], "%d.%m.%Y").date()
                    except ValueError:
                        await message.answer("Укажи дату в формате /bells 09.11.2026.", reply_markup=MAIN_MENU)
                        return
                await send_long(message, render_bells(target_day, bells), reply_markup=MAIN_MENU)
            elif normalized in {"⚙️ ещё", "/more"}:
                await message.answer("Дополнительные действия:", reply_markup=MORE_MENU)
            elif command in {"/mygroup"} or normalized == "👤 моя группа":
                await message.answer(
                    f"Твоя группа: {group}." if group else "Группа ещё не выбрана.",
                    reply_markup=MORE_MENU,
                )
            elif command in {"/resetgroup"} or normalized == "♻️ сбросить группу":
                was_set = storage.clear_group(user_id)
                await message.answer(
                    "Сохранённая группа сброшена. Выбери новую." if was_set else "Группа ещё не была выбрана. Выбери её сейчас.",
                    reply_markup=course_keyboard(schedule.get("groups", {})),
                )
            elif command in {"/help"} or normalized == "ℹ️ помощь":
                await message.answer(
                    "Команды: /today, /tomorrow, /week, /prevweek, /nextweek, /group, /mygroup, /resetgroup, /bells [дата].\n"
                    "Выбери группу один раз, затем используй кнопки меню.",
                    reply_markup=MORE_MENU,
                )
            elif command in {"/status"}:
                last = schedule.get("update_history", [])[-1] if schedule.get("update_history") else {}
                await message.answer(
                    f"Групп: {schedule.get('group_count', len(schedule.get('groups', {})))}\n"
                    f"Период: {schedule.get('date_from', '—')} — {schedule.get('date_to', '—')}\n"
                    f"Последнее обновление: {last.get('at', '—')}\n"
                    f"Источник: {last.get('source', '—')}",
                    reply_markup=MORE_MENU,
                )
            else:
                await message.answer("Не понял запрос. Используй кнопки или /help.", reply_markup=MAIN_MENU)
        except Exception as exc:
            logger.exception("Ошибка обработки сообщения Telegram")
            await message.answer(f"Не удалось получить расписание: {exc}", reply_markup=MAIN_MENU)

    async with ScheduleApiClient() as api:
        # Fail fast before starting polling, so systemd logs show API problems immediately.
        snapshot = await api.get_snapshot(refresh=True)
        logger.info(
            "Подключение к общему расписанию успешно: групп=%s, период=%s — %s",
            snapshot["schedule"].get("group_count"),
            snapshot["schedule"].get("date_from"),
            snapshot["schedule"].get("date_to"),
        )
        bot = Bot(token=BOT_TOKEN)
        notifier = asyncio.create_task(notification_loop(bot, api), name="telegram-schedule-notifier")
        try:
            await dp.start_polling(bot, api=api, tasks_shutdown_timeout=30)
        finally:
            notifier.cancel()
            await asyncio.gather(notifier, return_exceptions=True)
            await bot.session.close()


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        logger.info("Остановлено пользователем")
