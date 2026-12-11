"""明日值班提醒。

从 SMB 共享上的月度班表中读取排班，找出「明天」的值班安排，
并通过企业微信群机器人 Webhook 发送提醒。

用法::

    python main.py                      # 提醒明天的值班
    python main.py --date 2026-09-26    # 提醒指定日期
    python main.py --dry-run            # 只打印消息，不发送

班表来源：从 SMB 共享读取（.env 里配 SMB_*）。
取不到班表（共享权限被关、账号失效、网络故障等）时不会静默退出，
会往群里发一条 `【值班提醒运行失败】` 告警（--dry-run 下只打印）。
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import logging
import logging.handlers
import os
import re
import sys
import time
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
ENV_FILE = BASE_DIR / ".env"
CONTACTS_FILE = BASE_DIR / "contacts.json"
LOG_DIR = BASE_DIR / "logs"

WEBHOOK_BASE = "https://qyapi.weixin.qq.com/cgi-bin/webhook/send"

# Outlook 导出的日期形如 1900/1/30，只有「日」有意义，月份需要按跨月推算
DATE_CELL_RE = re.compile(r"^\d{4}/\d{1,2}/(\d{1,2})$")
TITLE_RE = re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月")
SHEET_MONTH_RE = re.compile(r"(\d{1,2})\s*月")
NOTE_RE = re.compile(r"^[*#]")
KEY_RE = re.compile(r"(key=)([^&\s]+)")
COLUMNS = 7

# sheet 名里的英文月份缩写（如 "OCT 2026"）
EN_MONTHS = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}

WEEKDAY_NAMES = ["星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日"]

# 星期表头行（用来定位日期列从第几列开始，以及每列是周几）
WEEKDAY_HEADER_RE = re.compile(r"(星期[日一二三四五六]|週[日一二三四五六]|周[日一二三四五六])")
WEEKDAY_INDEX = {"日": 0, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6}

logger = logging.getLogger("duty")


# --------------------------------------------------------------------------- #
# 环境与小工具
# --------------------------------------------------------------------------- #
def setup_logging(level: str = "INFO", log_dir: Path = LOG_DIR) -> None:
    """同时输出到控制台和 logs/duty-YYYY-MM-DD.log（按天轮转，保留 30 天）。"""
    logger.setLevel(getattr(logging, level.upper(), logging.INFO))
    logger.handlers.clear()
    logger.propagate = False

    fmt = logging.Formatter(
        fmt="%(asctime)s %(levelname)-7s [%(funcName)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    console = logging.StreamHandler(stream=sys.stdout)
    console.setFormatter(fmt)
    logger.addHandler(console)

    # smbprotocol 关闭连接时会刷 "socket aborted by peer"，属于正常现象，屏蔽掉
    logging.getLogger("smbprotocol").setLevel(logging.ERROR)

    try:
        log_dir.mkdir(parents=True, exist_ok=True)
        file_handler = logging.handlers.TimedRotatingFileHandler(
            log_dir / "duty.log",
            when="midnight",
            interval=1,
            backupCount=30,
            encoding="utf-8",
        )
        file_handler.suffix = "%Y-%m-%d"
        file_handler.setFormatter(fmt)
        logger.addHandler(file_handler)
    except OSError as exc:  # 目录不可写时不阻断主流程
        logger.warning("无法写入日志文件 %s：%s", log_dir, exc)


def mask_url(url: str) -> str:
    """日志里隐藏 webhook key。"""
    return KEY_RE.sub(lambda m: m.group(1) + m.group(2)[:8] + "***", url)
def load_env(path: Path) -> dict[str, str]:
    """读取 .env（不引入第三方依赖）。"""
    env: dict[str, str] = {}
    if not path.exists():
        return env
    for raw in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        env[key.strip().removeprefix("export ").strip()] = value.strip().strip("'\"")
    return env


def load_contacts(path: Path) -> dict[str, str]:
    """读取「姓名 -> 手机号」映射，用于 @ 提醒。

    支持两种格式::

        contacts.json  {"Jessie": "85259887686", ...}
        contacts.txt   Jessie<TAB>85259887686   （也支持逗号/冒号分隔）
    """
    if not path.exists():
        logger.warning("未找到通讯录 %s，消息中将不会 @ 任何人", path.name)
        return {}

    text = path.read_text(encoding="utf-8-sig").strip()
    if not text:
        return {}

    if path.suffix.lower() == ".json":
        try:
            data = json.loads(text)
        except json.JSONDecodeError as exc:
            logger.error("通讯录 %s 格式错误：%s", path.name, exc)
            return {}
        if not isinstance(data, dict):
            logger.error("通讯录 %s 应为 {姓名: 手机号} 的对象", path.name)
            return {}
        return {str(k).strip(): str(v).strip() for k, v in data.items() if k}

    contacts: dict[str, str] = {}
    for line in text.splitlines():
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        parts = re.split(r"[\t,:：]", line.strip(), maxsplit=1)
        if len(parts) == 2:
            name, mobile = parts[0].strip(), parts[1].strip()
            if name and mobile:
                contacts[name] = mobile
    return contacts


# --------------------------------------------------------------------------- #
# 班表来源：SMB 共享
# --------------------------------------------------------------------------- #
@dataclass
class SmbConfig:
    server: str
    share: str
    subdir: str
    username: str
    password: str
    port: int = 445

    @classmethod
    def from_env(cls, env: dict[str, str]) -> "SmbConfig | None":
        server = env.get("SMB_SERVER", "").strip()
        if not server:
            return None
        # SMB_DIR 形如 "Settlement Internal\结算部排班表"：第一段是共享名
        raw_dir = env.get("SMB_DIR", "").strip().strip("\\/")
        share, _, subdir = raw_dir.partition("\\")
        share = env.get("SMB_SHARE", "").strip() or share
        if not share:
            logger.warning("SMB_DIR 未包含共享名，例如 SMB_DIR=ShareName\\子目录")
            return None
        return cls(
            server=server,
            share=share,
            subdir=subdir.replace("/", "\\"),
            username=env.get("SMB_USERNAME", "").strip(),
            password=env.get("SMB_PASSWORD", ""),
            port=int(env.get("SMB_PORT", "445") or 445),
        )

    def unc(self, *parts: str) -> str:
        path = "\\".join(p for p in (self.share, self.subdir, *parts) if p)
        return f"\\\\{self.server}\\{path}"

    def __str__(self) -> str:
        return f"\\\\{self.server}\\{self.share}\\{self.subdir}".rstrip("\\")


class SmbAccessError(RuntimeError):
    """SMB 共享无法访问（权限被关、账号失效、路径/网络问题等）。"""


# NtStatus -> 人话提示（权限被关时不要只丢一堆十六进制给值班的人）
NT_STATUS_HINTS = {
    "0xc0000022": "访问被拒绝：共享目录权限被关闭，或账号已失效",
    "0xc000006d": "登录失败：SMB 账号或密码不正确",
    "0xc000006e": "账号被禁用或受登录时间限制",
    "0xc000006f": "账号登录时间/工作站受限",
    "0xc0000070": "账号密码已过期",
    "0xc0000072": "账号已被禁用",
    "0xc00000cc": "共享名不存在（SMB_DIR 第一段写错？）",
    "0xc0000034": "路径不存在（找不到对象名）",
    "0xc000003a": "路径不存在（找不到指定文件）",
    "0xc0000203": "已达到该共享的连接数上限",
    "0xc000000d": "请求参数无效（路径写法有误？）",
}


def describe_smb_error(exc: BaseException) -> str:
    """把 smbprotocol 的异常翻译成可读的一句话。"""
    text = str(exc)
    match = re.search(r"0x[0-9a-fA-F]{8}", text)
    if match:
        hint = NT_STATUS_HINTS.get(match.group(0).lower())
        if hint:
            return f"{hint}（NtStatus {match.group(0)}）"
        return f"SMB 错误 NtStatus {match.group(0)}：{text}"
    name = type(exc).__name__
    lowered = text.lower()
    if "timed out" in lowered or "timeout" in lowered:
        return f"连接 {name} 超时：服务器不可达或网络不通"
    return f"{name}：{text or '未知 SMB 错误'}"


def smb_session(cfg: SmbConfig):
    """注册 SMB 会话；失败统一转成 SmbAccessError。"""
    import smbclient  # 延迟导入：用到 SMB 时才加载

    try:
        smbclient.register_session(
            cfg.server, username=cfg.username, password=cfg.password, port=cfg.port
        )
    except Exception as exc:  # 登录失败/网络不通都算「取不到班表」
        raise SmbAccessError(f"连接 {cfg} 失败：{describe_smb_error(exc)}") from exc
    return smbclient


def smb_list_files(cfg: SmbConfig) -> list[tuple[str, float]]:
    """列出共享目录里的班表文件（xlsx/csv），返回 [(文件名, 修改时间)]，按时间倒序。"""
    smbclient = smb_session(cfg)
    try:
        entries = []
        with smbclient.scandir(cfg.unc()) as it:
            for entry in it:
                if entry.name.startswith("~$"):
                    continue  # Excel 打开时的临时锁文件，跳过
                if entry.is_file() and entry.name.lower().endswith((".xlsx", ".xlsm", ".csv")):
                    entries.append((entry.name, entry.stat().st_mtime))
    except Exception as exc:
        raise SmbAccessError(f"无法列出 {cfg}：{describe_smb_error(exc)}") from exc
    finally:
        smbclient.delete_session(cfg.server, port=cfg.port)

    entries.sort(key=lambda x: x[1], reverse=True)
    logger.info("SMB %s 下共 %d 个班表文件：%s", cfg, len(entries), ", ".join(n for n, _ in entries))
    return entries


def smb_read_bytes(cfg: SmbConfig, name: str, retries: int = 3, delay: float = 3.0) -> bytes:
    """从 SMB 读取一个文件的原始字节。

    用共享模式打开（share_access="rwd"），这样即使别人正在用 Excel 编辑班表
    （NtStatus 0xc0000043 共享冲突）也仍能读取；再配合短暂重试兜底。
    """
    smbclient = smb_session(cfg)
    try:
        for attempt in range(1, retries + 1):
            try:
                with smbclient.open_file(cfg.unc(name), mode="rb", share_access="rwd") as fh:
                    data = fh.read()
                break
            except Exception as exc:
                if attempt >= retries:
                    raise SmbAccessError(
                        f"无法读取 {cfg.unc(name)}：{describe_smb_error(exc)}"
                    ) from exc
                logger.warning(
                    "读取 %s 第 %d/%d 次失败（%s），%d 秒后重试",
                    name, attempt, retries, describe_smb_error(exc), delay,
                )
                time.sleep(delay)
    finally:
        smbclient.delete_session(cfg.server, port=cfg.port)

    logger.info("已读取 SMB 文件 %s（%d 字节）", name, len(data))
    return data


def _pick_names(names: list[str], target: dt.date) -> list[str]:
    """优先挑文件名含目标年份的班表（如 «结算部 排班表 2026.xlsx»），否则按名称倒序。"""
    year_names = [n for n in names if f"{target:%Y}" in n]
    return year_names or sorted(names, reverse=True)


def fetch_schedules(env: dict[str, str], target: dt.date):
    """从 SMB 共享取得 [(来源名, {日期: DaySchedule})]，已按优先级排序。"""
    cfg = SmbConfig.from_env(env)
    if cfg is None:
        raise RuntimeError("未配置 SMB_SERVER / SMB_DIR，请在 .env 中配置")

    names = [n for n, _ in smb_list_files(cfg)]
    if not names:
        raise FileNotFoundError(f"SMB {cfg} 下没有班表文件（xlsx/xlsm/csv）")

    docs: list[tuple[str, dict]] = []
    for name in _pick_names(names, target)[:2]:
        data = smb_read_bytes(cfg, name)
        if name.lower().endswith(".csv"):
            docs.append(
                (name, parse_csv_text(data.decode("utf-8-sig", errors="replace"), name))
            )
        else:
            docs.extend(parse_xlsx_bytes(data, name, target))
    return docs


# --------------------------------------------------------------------------- #
# 班表解析（CSV / XLSX 共用一套「月历网格」解析）
# --------------------------------------------------------------------------- #
@dataclass
class DaySchedule:
    date: dt.date
    duties: list[tuple[str, str]] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    @property
    def is_empty(self) -> bool:
        return not self.duties and not self.notes


def parse_cell(text: str) -> tuple[list[tuple[str, str]], list[str]]:
    """把单元格文本拆成 [(任务, 人员)] 和 [备注]。"""
    duties: list[tuple[str, str]] = []
    notes: list[str] = []
    for line in text.replace("\r\n", "\n").split("\n"):
        line = line.strip().lstrip("\ufeff")
        if not line:
            continue
        if NOTE_RE.match(line):
            notes.append(line.lstrip("*#").strip())
            continue
        if re.search(r"[:：]", line):
            task, person = re.split(r"[:：]", line, maxsplit=1)
            task, person = task.strip(), person.strip()
            if task and person:
                duties.append((task, person))
            continue
        notes.append(line)
    return duties, notes


def _column_weekdays(grid, offset: int) -> list[int]:
    """从星期表头读出 7 列各是周几（0=周日 … 6=周六）。

    读不出表头就按周日到周六兜底——实际班表就是这个版式。
    """
    for row in grid[:3]:
        texts = [cell_text(c) for c in row]
        cols: list[int] = []
        for i in range(offset, offset + COLUMNS):
            match = WEEKDAY_HEADER_RE.search(texts[i] if i < len(texts) else "")
            if not match:
                cols = []
                break
            cols.append(WEEKDAY_INDEX.get(match.group(1)[-1], i - offset))
        if len(cols) == COLUMNS:
            return cols
    logger.warning("班表没有可识别的星期表头，按周日至周六顺序推算日期")
    return list(range(COLUMNS))


def _infer_week_dates(
    year: int, month: int, week_index: int, weekdays: list[int]
) -> list[dt.date | None]:
    """按网格位置推算某周 7 列对应的日期，完全不读格子里的日期。

    月历第一行必然包含当月 1 号，以那一周的周日为第 0 周起点，
    每换一行加 7 天，再按列上的星期序号取到具体日期。跨月、跨年自动成立，
    某个日期格没填（如 12/18）也不影响内容归入正确的日期。
    """
    first = dt.date(year, month, 1)
    sunday = first - dt.timedelta(days=(first.weekday() + 1) % 7)
    start = sunday + dt.timedelta(weeks=week_index)
    dates: list[dt.date | None] = []
    for weekday in weekdays:
        try:
            dates.append(start + dt.timedelta(days=weekday))
        except OverflowError:  # 年份越界兜底，别让整份表解析失败
            logger.warning("推算出非法日期（%s + %d 天）", start, weekday)
            dates.append(None)
    return dates


def cell_day(value) -> int | None:
    """日期单元格 -> 日号。

    CSV 里是 "1900/1/30" 文本；XLSX 里通常是 date/datetime，
    但偶尔会被存成纯数字（如 23.0），这里一并认。
    """
    if isinstance(value, dt.datetime):
        return value.day
    if isinstance(value, dt.date):
        return value.day
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        day = int(value)
        return day if value == day and 1 <= day <= 31 else None
    if isinstance(value, str):
        m = DATE_CELL_RE.match(value.strip())
        if m:
            return int(m.group(1))
    return None


def cell_text(value) -> str:
    """非日期单元格 -> 文本。"""
    if isinstance(value, (dt.date, dt.datetime)):
        return ""
    return "" if value is None else str(value).strip()


def _date_col_offset(grid) -> int:
    """日期列在网格里的起始下标。

    Outlook 导出的月历左侧常常多一列（空列 / 行号列），直接按前 7 列取会把
    星期整体错位一天。这里用「星期表头行」定位真正的起始列。
    """
    for row in grid[:3]:
        for i, cell in enumerate(row):
            if WEEKDAY_HEADER_RE.search(cell_text(cell)):
                return i
    return 0


def parse_grid(grid, source: str = "") -> dict[dt.date, DaySchedule]:
    """解析 Outlook 月历网格（7 列：日到六）为 {日期: DaySchedule}。

    网格第一行是标题（含年月），第二行是星期名；之后是「日期行 / 内容行」交替出现
    （CSV 里一个日期行会跟多行内容，XLSX 里通常一行日期一行内容）。
    """
    if not grid:
        return {}

    offset = _date_col_offset(grid)
    title = " ".join(cell_text(c) for c in grid[0])
    match = TITLE_RE.search(title)
    base_year = int(match.group(1)) if match else dt.date.today().year
    base_month = int(match.group(2)) if match else dt.date.today().month

    schedule: dict[dt.date, DaySchedule] = {}
    column_weekdays = _column_weekdays(grid, offset)
    week_index = 0
    week_dates: list[dt.date | None] = []
    buffers: list[str] = []

    def flush() -> None:
        for date, cell in zip(week_dates, buffers):
            if date is None or not cell.strip():
                continue
            duties, notes = parse_cell(cell)
            entry = schedule.setdefault(date, DaySchedule(date))
            entry.duties.extend(duties)
            entry.notes.extend(notes)

    for row in grid:
        body = (list(row)[offset:] + [""] * COLUMNS)[:COLUMNS]
        days = [cell_day(c) for c in body]
        if sum(d is not None for d in days) >= 2:  # 一行里有多个日期 => 日期行
            flush()
            # 日期按网格位置推算，不读格子里的日号：格子漏填也不影响归档
            week_dates = _infer_week_dates(base_year, base_month, week_index, column_weekdays)
            week_index += 1
            buffers = [""] * COLUMNS
            continue
        if not week_dates:
            continue
        for i, cell in enumerate(body):
            text = cell_text(cell)
            if text:
                buffers[i] = f"{buffers[i]}\n{text}" if buffers[i] else text
    flush()

    if schedule:
        dates = sorted(schedule)
        logger.info(
            "解析 %s：%d 条排班（%s ~ %s）",
            source or "CSV", len(schedule), dates[0], dates[-1],
        )
    else:
        logger.warning("解析 %s：没有识别到任何排班，请检查格式", source or "班表")
    return schedule


def parse_csv_text(text: str, source: str = "") -> dict[dt.date, DaySchedule]:
    """解析 Outlook 月历 CSV 文本。单元格内含换行，必须让 csv 模块按流解析。"""
    return parse_grid(list(csv.reader(io.StringIO(text, newline=""))), source)


def sheet_month(name: str) -> int | None:
    """从 sheet 名推断月份；读不出来返回 None（调用方应照旧解析，不要跳过）。

    只认三种写法："10 月"/"10月"、英文月份缩写（OCT）、纯数字（"10"）。
    像 "工作表1" 这种 Excel 默认表名不算月份——否则会被当成 1 月而整表跳过。
    """
    m = SHEET_MONTH_RE.search(name)
    if m:
        month = int(m.group(1))
        return month if 1 <= month <= 12 else None
    lowered = name.lower()
    for word, month in EN_MONTHS.items():
        if re.search(rf"(?<![a-z]){word}", lowered):
            return month
    stripped = name.strip()
    if stripped.isdigit():
        month = int(stripped)
        return month if 1 <= month <= 12 else None
    return None


def parse_xlsx_bytes(data: bytes, source: str, target: dt.date) -> list[tuple[str, dict]]:
    """解析 xlsx 班表：每个月份一个 sheet，返回 [(来源名, {日期: DaySchedule})]。

    优先解析目标月份所在 sheet，其次相邻月份（跨月边缘的日期会用得上）；
    sheet 名读不出月份时一律解析，避免整本表被静默跳过。
    """
    from python_calamine import CalamineWorkbook  # 延迟导入

    workbook = CalamineWorkbook.from_object(io.BytesIO(data))
    wanted = {(target.month - 1) % 12 or 12, target.month, target.month % 12 + 1}

    docs: list[tuple[str, dict]] = []
    for name in workbook.sheet_names:
        month = sheet_month(name)
        if month is not None and month not in wanted:
            logger.debug("跳过 sheet %s（%d 月，不在 %s 附近）", name, month, sorted(wanted))
            continue
        grid = workbook.get_sheet_by_name(name).to_python()
        label = f"{source}::{name}"
        docs.append((label, parse_grid(grid, label)))
        if len(docs) >= 3:
            break
    if not docs:
        logger.warning(
            "%s 中没有目标月份的 sheet（共有：%s）", source, "、".join(workbook.sheet_names)
        )
    return docs


# --------------------------------------------------------------------------- #
# 消息构建与发送
# --------------------------------------------------------------------------- #
def build_message(
    target: dt.date,
    entry: DaySchedule | None,
    source: str,
    contacts: dict[str, str] | None = None,
) -> tuple[str, list[str]]:
    """生成纯文本消息，并返回需要 @ 的手机号列表。

    用手机号 @ 人只能走 text 类型（markdown 不支持 mentioned_mobile_list）。
    """
    contacts = contacts or {}
    lines = [
        "【明日值班提醒】",
        f"{target:%Y-%m-%d} {WEEKDAY_NAMES[target.weekday()]}",
        "",
    ]
    duties = entry.duties if entry else []
    notes = entry.notes if entry else []

    mobiles: list[str] = []
    if duties:
        lines.append("值班安排：")
        for task, person in duties:
            lines.append(f"· {task}：{person}")
            mobile = contacts.get(person.strip())
            if mobile and mobile not in mobiles:
                mobiles.append(mobile)
    else:
        lines.append("明天没有排到值班任务。")
    if notes:
        lines.append("")
        lines.append("备注：")
        for note in notes:
            lines.append(f"  · {note}")
    lines.append("")
    lines.append(f"来源：{source}")
    return "\n".join(lines), mobiles


def build_error_message(
    target: dt.date,
    exc: BaseException,
    smb_path: str = "",
    alert_mobiles: list[str] | None = None,
) -> tuple[str, list[str]]:
    """生成「运行失败」告警消息（同样走 text，以便 @ 人）。"""
    reason = str(exc) if isinstance(exc, (SmbAccessError, RuntimeError, ValueError)) else (
        f"{type(exc).__name__}：{exc}"
    )
    lines = [
        "【值班提醒运行失败】",
        f"{target:%Y-%m-%d} {WEEKDAY_NAMES[target.weekday()]}",
        "",
        f"失败时间：{dt.datetime.now():%Y-%m-%d %H:%M:%S}",
        f"失败原因：{reason or type(exc).__name__}",
    ]
    if smb_path:
        lines.append(f"共享路径：{smb_path}")
    lines.extend(
        [
            "",
            "今天没有发出明日值班提醒，请检查共享目录权限 / SMB 账号后手动补发。",
        ]
    )
    return "\n".join(lines), list(alert_mobiles or [])


def resolve_webhook(env: dict[str, str]) -> str:
    """WEBHOOK_URL 优先，其次 WEBHOOK_KEY；都没有返回空串。"""
    url = (env.get("WEBHOOK_URL") or "").strip()
    if url:
        return url
    key = (env.get("WEBHOOK_KEY") or "").strip()
    return f"{WEBHOOK_BASE}?key={key}" if key else ""


def alert_mobiles(env: dict[str, str]) -> list[str]:
    """告警 @ 谁：ALERT_MOBILES（逗号分隔），未配置则 @all，确保有人看到。"""
    raw = (env.get("ALERT_MOBILES") or "").strip()
    mobiles = [m.strip() for m in re.split(r"[,，;；\s]+", raw) if m.strip()]
    return mobiles or ["@all"]


def notify_failure(
    env: dict[str, str], target: dt.date, exc: BaseException, smb_path: str = "", dry_run: bool = False
) -> None:
    """运行失败时发群告警；告警本身失败只记日志，不能把主流程再炸一次。"""
    message, mobiles = build_error_message(target, exc, smb_path, alert_mobiles(env))
    logger.error("运行失败，告警内容：\n%s", message)

    if dry_run:
        logger.info("[dry-run] 未发送告警。")
        return
    webhook_url = resolve_webhook(env)
    if not webhook_url:
        logger.error("缺少 WEBHOOK_KEY / WEBHOOK_URL，无法发送告警")
        return
    try:
        send_wechat_text(webhook_url, message, mobiles)
    except Exception as send_exc:  # noqa: BLE001 - 兜底，告警失败也只记日志
        logger.exception("告警发送失败：%s", send_exc)


def send_wechat_text(
    webhook_url: str, content: str, mentioned_mobile_list: list[str] | None = None
) -> None:
    payload = json.dumps(
        {
            "msgtype": "text",
            "text": {
                "content": content,
                "mentioned_mobile_list": mentioned_mobile_list or [],
            },
        },
        ensure_ascii=False,
    ).encode("utf-8")
    request = urllib.request.Request(
        webhook_url,
        data=payload,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    logger.info(
        "发送企业微信 Webhook：%s（%d 字节，@ %s）",
        mask_url(webhook_url), len(payload), mentioned_mobile_list or "-",
    )
    with urllib.request.urlopen(request, timeout=10) as response:
        result = json.loads(response.read().decode("utf-8"))
    if result.get("errcode") != 0:
        raise RuntimeError(f"Webhook 返回错误：{result}")
    logger.info("Webhook 返回：errcode=%s errmsg=%s", result.get("errcode"), result.get("errmsg"))


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #
def collect_schedule(documents, target: dt.date) -> tuple[DaySchedule | None, str]:
    """在已解析好的 [(来源名, {日期: DaySchedule})] 中查找 ``target`` 的排班。"""
    for name, schedule in documents:
        entry = schedule.get(target)
        if entry and not entry.is_empty:
            logger.info("命中 %s 的排班，来源：%s", target, name)
            return entry, name
    logger.warning("%s 在所有班表中都没有排班记录", target)
    first = documents[0][0] if documents else "无班表"
    return None, f"{first}(未找到排班)"


def smb_path(env: dict[str, str]) -> str:
    """告警里展示的共享路径；未配置就返回空串。"""
    cfg = SmbConfig.from_env(env)
    return str(cfg) if cfg else ""


def run(args, env: dict[str, str], target: dt.date) -> int:
    """真正跑一轮：取班表 -> 拼消息 -> 发提醒。失败一律告警（除非 dry-run）。"""
    try:
        documents = fetch_schedules(env, target)
    except Exception as exc:  # noqa: BLE001 - 权限被关/网络故障/班表缺失都要发告警
        logger.error("读取班表失败：%s", exc, exc_info=True)
        notify_failure(env, target, exc, smb_path(env), args.dry_run)
        return 1
    entry, source = collect_schedule(documents, target)

    contacts = load_contacts(Path(args.contacts))
    message, mobiles = build_message(target, entry, source, contacts)
    for name, mobile in contacts.items():
        if mobile in mobiles:
            logger.debug("将 @ %s（%s）", name, mobile)

    logger.info("消息内容：\n%s", message)

    if args.dry_run:
        logger.info("[dry-run] 未发送。")
        return 0

    webhook_url = resolve_webhook(env)
    if not webhook_url:
        logger.error("缺少 WEBHOOK_KEY / WEBHOOK_URL，请在 .env 中配置")
        return 1

    try:
        send_wechat_text(webhook_url, message, mobiles)
    except Exception as exc:  # noqa: BLE001 - 发送失败也要让群里知道
        logger.exception("发送失败：%s", exc)
        notify_failure(env, target, exc, smb_path(env), args.dry_run)
        return 1
    logger.info("=== 值班提醒完成 ===")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="读取 SMB 共享上的排班表，提醒明天的值班安排")
    parser.add_argument("--date", help="提醒哪一天（YYYY-MM-DD），默认明天")
    parser.add_argument("--dry-run", action="store_true", help="只打印消息，不发送 Webhook")
    parser.add_argument(
        "--contacts", default=str(CONTACTS_FILE), help=f"通讯录文件，默认 {CONTACTS_FILE.name}"
    )
    parser.add_argument("--log-dir", default=str(LOG_DIR), help=f"日志目录，默认 {LOG_DIR}")
    parser.add_argument("--log-level", default="INFO", help="DEBUG/INFO/WARNING/ERROR，默认 INFO")
    args = parser.parse_args(argv)

    setup_logging(args.log_level, Path(args.log_dir))
    logger.info("=== 值班提醒开始 ===")

    target = (
        dt.datetime.strptime(args.date, "%Y-%m-%d").date()
        if args.date
        else dt.date.today() + dt.timedelta(days=1)
    )
    logger.info("提醒日期：%s", target)

    env = {**load_env(ENV_FILE), **os.environ}
    try:
        return run(args, env, target)
    except Exception as exc:  # noqa: BLE001 - 兜底：任何意外都告警，别静默失败
        logger.exception("运行异常终止")
        notify_failure(env, target, exc, smb_path(env), args.dry_run)
        return 1


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception:  # 兜底：任何异常都写进日志，避免计划任务里静默失败
        logger.exception("运行异常终止")
        raise
