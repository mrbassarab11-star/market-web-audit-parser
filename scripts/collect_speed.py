# -*- coding: utf-8 -*-
"""Сбор производительности сайтов ARDA через Lighthouse.

Устойчивый прогон: работа идёт пачками, между пачками убиваются
осиротевшие процессы Chromium, перед пачкой проверяется свободная
память. Источник истины - CSV, который пишется атомарно после каждой
строки. XLSX обновляется из CSV и является производным файлом.

Примеры:
    python scripts/collect_speed.py \
        --input data/arda-participants_classified-speed-07.08.2026.xlsx

    # только первые 10 сайтов, для проверки
    python scripts/collect_speed.py --limit 10

    # повторный проход по строкам, где записана Ошибка
    python scripts/collect_speed.py --retry-errors
"""

import argparse
import csv
import glob
import json
import os
import signal
import shutil
import subprocess
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone

import pandas as pd
from openpyxl import load_workbook

DEFAULT_SHEET = "arda-participants_classified-06"
DEFAULT_COLUMN = "Производительность_%"

BASE_FLAGS = (
    "--headless=new --no-sandbox --disable-setuid-sandbox "
    "--disable-dev-shm-usage --disable-gpu --disable-software-rasterizer "
    "--ignore-certificate-errors --hide-scrollbars"
)
LOW_MEM_FLAGS = "--single-process --js-flags=--max-old-space-size=128"

# Плавающие сбои, которые имеет смысл повторить. Постоянные (404, 410,
# мёртвый DNS) не повторяются.
TRANSIENT = (
    "NO_FCP", "did not paint", "interstitial", "Таймаут", "ERR_",
    "TIMED_OUT", "PROTOCOL_TIMEOUT", "NO_NAVSTART", "DevTools",
    "CSS.enable", "allotted time", "Timeout",
)


def parse_args():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="data/arda-participants_classified-speed-07.08.2026.xlsx")
    ap.add_argument("--sheet", default=DEFAULT_SHEET)
    ap.add_argument("--column", default=DEFAULT_COLUMN)
    ap.add_argument("--csv", default="arda-speed-results.csv")
    ap.add_argument("--limit", type=int, default=None)
    ap.add_argument("--workers", type=int, default=2)
    ap.add_argument("--batch-size", type=int, default=20)
    ap.add_argument("--attempts", type=int, default=3)
    ap.add_argument("--timeout", type=int, default=180)
    ap.add_argument("--max-wait-ms", type=int, default=45000)
    ap.add_argument("--min-free-mb", type=int, default=1024)
    ap.add_argument("--retry-errors", action="store_true")
    ap.add_argument("--low-memory", action="store_true")
    ap.add_argument("--chrome", default=None)
    ap.add_argument("--lighthouse", default=None)
    return ap.parse_args()


def find_chrome(explicit=None):
    if explicit:
        return explicit
    for name in ("google-chrome", "chromium", "chromium-browser", "chrome"):
        path = shutil.which(name)
        if path:
            return path
    patterns = (
        "/root/.cache/ms-playwright/chromium-*/chrome-linux*/chrome",
        os.path.expanduser("~/.cache/ms-playwright/chromium-*/chrome-linux*/chrome"),
    )
    for pattern in patterns:
        hits = sorted(glob.glob(pattern))
        if hits:
            return hits[-1]
    return None


def kill_stale_processes():
    """Убивает Chromium и Lighthouse, оставшиеся от прошлых пачек.

    Запускать только в выделенной среде: шаблон широкий и заденет любой
    Chromium пользователя.
    """
    for pattern in ("chrome-linux64/chrome", "chrome-linux/chrome",
                    "chromium", "lighthouse"):
        subprocess.run(["pkill", "-9", "-f", pattern],
                       capture_output=True, check=False)
    time.sleep(1)


def available_mb():
    try:
        with open("/proc/meminfo", encoding="ascii") as f:
            for line in f:
                if line.startswith("MemAvailable:"):
                    return int(line.split()[1]) // 1024
    except OSError:
        return None
    return None


def wait_for_memory(min_free_mb, timeout_s=180, poll_s=10):
    if min_free_mb <= 0:
        return
    deadline = time.time() + timeout_s
    while True:
        free = available_mb()
        if free is None or free >= min_free_mb:
            return
        print(f"память: свободно {free} MB, нужно {min_free_mb} MB. "
              f"Убираю остатки и жду.", flush=True)
        kill_stale_processes()
        if time.time() >= deadline:
            raise RuntimeError(
                f"Не хватает памяти: свободно {free} MB из {min_free_mb} MB")
        time.sleep(poll_s)


class CollectError(Exception):
    pass


class Runner:
    def __init__(self, args, chrome, lighthouse):
        self.args = args
        self.chrome = chrome
        self.lighthouse = lighthouse
        self.env = dict(os.environ, CHROME_PATH=chrome,
                        PUPPETEER_EXECUTABLE_PATH=chrome)
        self.flags = BASE_FLAGS
        if args.low_memory:
            self.flags += " " + LOW_MEM_FLAGS

    @staticmethod
    def _kill_tree(proc):
        try:
            os.killpg(os.getpgid(proc.pid), signal.SIGKILL)
        except Exception:
            try:
                proc.kill()
            except Exception:
                pass

    def _one_run(self, url):
        fd, out_json = tempfile.mkstemp(suffix=".json")
        os.close(fd)
        cmd = [
            self.lighthouse, url,
            "--only-categories=performance",
            "--output=json",
            "--output-path=" + out_json,
            "--quiet",
            "--max-wait-for-load=" + str(self.args.max_wait_ms),
            "--chrome-flags=" + self.flags,
        ]
        proc = None
        try:
            proc = subprocess.Popen(
                cmd, env=self.env, stdout=subprocess.PIPE,
                stderr=subprocess.PIPE, text=True, start_new_session=True)
            try:
                out, err = proc.communicate(timeout=self.args.timeout)
            except subprocess.TimeoutExpired:
                self._kill_tree(proc)
                try:
                    proc.wait(timeout=10)
                except Exception:
                    pass
                return None, "Таймаут"
            if proc.returncode != 0:
                tail = (err or out or "").strip().splitlines()
                return None, (" ".join(tail[-2:])[:200] or "Сбой")
            with open(out_json, encoding="utf-8") as f:
                data = json.load(f)
            runtime_error = data.get("runtimeError") or {}
            if runtime_error:
                note = "{} {}".format(runtime_error.get("code", ""),
                                      runtime_error.get("message", ""))
                return None, note.strip()[:200]
            score = (data.get("categories", {})
                         .get("performance", {})
                         .get("score"))
            if score is None:
                return None, "Нет score"
            return round(score * 100, 1), "OK"
        except Exception as exc:
            if proc is not None:
                self._kill_tree(proc)
            return None, "Сбой " + str(exc)[:120]
        finally:
            try:
                os.remove(out_json)
            except OSError:
                pass

    def run(self, url):
        note = "Сбой"
        for attempt in range(1, self.args.attempts + 1):
            score, note = self._one_run(url)
            if score is not None:
                return score, "OK"
            if not any(token in note for token in TRANSIENT):
                return None, note
            if attempt < self.args.attempts:
                time.sleep(2)
        return None, note


class CsvStore:
    FIELDS = ("site", "performance", "status", "note", "collected_at")

    def __init__(self, path):
        self.path = path
        self.rows = {}
        self._load()

    def _load(self):
        if not os.path.exists(self.path):
            return
        with open(self.path, newline="", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                self.rows[row["site"]] = row

    def get(self, site):
        return self.rows.get(site)

    def put(self, site, performance, status, note):
        self.rows[site] = {
            "site": site,
            "performance": "" if performance is None else performance,
            "status": status,
            "note": note,
            "collected_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        }
        self._flush()

    def _flush(self):
        directory = os.path.dirname(os.path.abspath(self.path)) or "."
        os.makedirs(directory, exist_ok=True)
        fd, tmp = tempfile.mkstemp(dir=directory, suffix=".tmp")
        with os.fdopen(fd, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=self.FIELDS)
            writer.writeheader()
            for site in sorted(self.rows):
                writer.writerow(self.rows[site])
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, self.path)   # атомарно на одном диске


def normalize_url(value):
    url = str(value).strip()
    if url.startswith(("http://", "https://")):
        return url
    return "https://" + url


def ensure_column(path, sheet, column):
    wb = load_workbook(path)
    if sheet not in wb.sheetnames:
        raise SystemExit(f"Нет листа {sheet}")
    ws = wb[sheet]
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    if column not in header:
        ws.cell(row=1, column=ws.max_column + 1).value = column
        wb.save(path)
        print("добавил колонку", column)


def write_progress(path, sheet, column, df, store):
    """Переносит собранные значения в один столбец xlsx.

    Лист не пересобирается: остальные столбцы, форматы и все листы книги
    остаются на месте.
    """
    wb = load_workbook(path)
    ws = wb[sheet]
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    col = header.index(column) + 1
    site_col = next(c for c in ("Сайт", "Site", "URL") if c in df.columns)
    for idx, site in df[site_col].items():
        row = store.get(str(site).strip())
        if not row:
            continue
        value = row["performance"] if row["performance"] != "" else "Ошибка"
        ws.cell(row=idx + 2, column=col).value = value
    wb.save(path)


def is_final(row):
    return bool(row) and row["status"] == "OK" and row["performance"] != ""


def main():
    args = parse_args()
    chrome = find_chrome(args.chrome)
    lighthouse = args.lighthouse or shutil.which("lighthouse")
    print("lighthouse:", lighthouse)
    print("chrome    :", chrome)
    print("воркеров  :", args.workers, "| пачка:", args.batch_size)
    if not chrome or not lighthouse:
        raise SystemExit("Нет lighthouse или chrome. Установите их и повторите.")

    ensure_column(args.input, args.sheet, args.column)
    df = pd.read_excel(args.input, sheet_name=args.sheet)
    site_col = next(c for c in ("Сайт", "Site", "URL") if c in df.columns)
    store = CsvStore(args.csv)

    todo = []
    for idx, row in df.iterrows():
        site = str(row[site_col]).strip()
        if site in ("", "nan", "None"):
            continue
        existing = store.get(site)
        if is_final(existing):
            continue
        if existing and not args.retry_errors:
            continue   # сбой уже зафиксирован, второй проход только по флагу
        todo.append((idx, site, normalize_url(site)))
    if args.limit:
        todo = todo[:args.limit]

    print(f"К обработке {len(todo)}. Докачка из {args.csv}.")
    runner = Runner(args, chrome, lighthouse)

    ok_n = err_n = 0
    started = time.time()
    for start in range(0, len(todo), args.batch_size):
        chunk = todo[start:start + args.batch_size]
        wait_for_memory(args.min_free_mb)
        kill_stale_processes()

        with ThreadPoolExecutor(max_workers=args.workers) as pool:
            futures = {
                pool.submit(runner.run, url): (idx, site, url)
                for idx, site, url in chunk
            }
            for future in as_completed(futures):
                idx, site, url = futures[future]
                try:
                    score, note = future.result()
                except Exception as exc:
                    score, note = None, "Сбой " + str(exc)[:120]
                store.put(site, score, "OK" if score is not None else "ERROR", note)
                if score is not None:
                    ok_n += 1
                else:
                    err_n += 1
                done = ok_n + err_n
                rate = done / max(time.time() - started, 1e-9)
                print(f"[{done}/{len(todo)}] {url} -> "
                      f"{score if score is not None else 'Ошибка'} ({note}) "
                      f"ok={ok_n} err={err_n} {rate:.2f} сайт/с", flush=True)

        write_progress(args.input, args.sheet, args.column, df, store)
        kill_stale_processes()

    write_progress(args.input, args.sheet, args.column, df, store)
    print(f"Готово. OK {ok_n}, ошибок {err_n}. CSV: {args.csv}")


if __name__ == "__main__":
    main()
