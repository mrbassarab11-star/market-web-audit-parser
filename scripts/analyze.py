# -*- coding: utf-8 -*-
"""Анализ собранных показателей скорости сайтов ARDA.

На входе xlsx с листом arda-participants_classified-06.
На выходе charts/*.png и stats.json со всеми числами, которые
используются в README и статье.

Запуск:
    python scripts/analyze.py --input data/arda.xlsx --out charts
"""

import argparse
import json
import os
import re

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

SHEET = "arda-participants_classified-06"
RESULT_COL = "Производительность_%"
METRICS = [
    "Ответ_Сервера_TTFB_сек",
    "Загрузка_DOM_сек",
    "Полная_Загрузка_Страницы_сек",
    "LCP_сек",
    RESULT_COL,
]

# Палитра из проверенного набора: категориальные слоты, статусные цвета,
# служебные цвета текста и сетки.
BLUE = "#2a78d6"
ORANGE = "#eb6834"
INK = "#0b0b0b"
INK2 = "#52514e"
MUTED = "#898781"
GRID = "#e1e0d9"
SURFACE = "#fcfcfb"
STATUS = {"good": "#0ca30c", "warning": "#fab219",
          "serious": "#ec835a", "critical": "#d03b3b"}

plt.rcParams.update({
    "figure.facecolor": SURFACE,
    "axes.facecolor": SURFACE,
    "savefig.facecolor": SURFACE,
    "font.family": "DejaVu Sans",
    "font.size": 10,
    "axes.edgecolor": "#c3c2b7",
    "axes.labelcolor": INK2,
    "axes.titlecolor": INK,
    "xtick.color": MUTED,
    "ytick.color": MUTED,
    "axes.grid": True,
    "grid.color": GRID,
    "grid.linewidth": 0.8,
    "axes.spines.top": False,
    "axes.spines.right": False,
})


def load(path):
    df = pd.read_excel(path, sheet_name=SHEET)
    for c in METRICS:
        df[c + "_num"] = pd.to_numeric(df[c], errors="coerce")
    return df


def tld(url):
    u = str(url).strip().lower()
    u = re.sub(r"^https?://", "", u).split("/")[0].split(":")[0]
    if u.startswith("www."):
        u = u[4:]
    parts = u.split(".")
    if len(parts) >= 3 and parts[-2] in ("com", "org", "net", "co"):
        return ".".join(parts[-3:])
    return parts[-1] if parts else ""


def pct(part, total):
    return round(100.0 * part / total, 1) if total else 0.0


def stats(df):
    perf = df[RESULT_COL + "_num"].dropna()
    out = {
        "rows": int(len(df)),
        "perf_numeric": int(len(perf)),
        "perf_error": int((df[RESULT_COL].astype(str).str.strip() == "Ошибка").sum()),
        "perf_missing": int(df[RESULT_COL].isna().sum()),
        "perf": {
            "mean": round(float(perf.mean()), 1),
            "median": round(float(perf.median()), 1),
            "std": round(float(perf.std()), 1),
            "min": round(float(perf.min()), 1),
            "max": round(float(perf.max()), 1),
            "p10": round(float(perf.quantile(.10)), 1),
            "p25": round(float(perf.quantile(.25)), 1),
            "p75": round(float(perf.quantile(.75)), 1),
            "p90": round(float(perf.quantile(.90)), 1),
        },
        "metrics": {},
        "dev_types": {},
        "correlations": {},
        "perf_buckets": {},
        "lcp_buckets": {},
        "tld": {},
    }
    for c in METRICS[:4]:
        s = df[c + "_num"].dropna()
        out["metrics"][c] = {
            "n": int(len(s)),
            "median": round(float(s.median()), 2),
            "mean": round(float(s.mean()), 2),
            "p75": round(float(s.quantile(.75)), 2),
            "p90": round(float(s.quantile(.90)), 2),
            "max": round(float(s.max()), 2),
        }
    corr = df[[c + "_num" for c in METRICS]].corr()
    for c in METRICS[:4]:
        out["correlations"][c] = round(float(corr.loc[RESULT_COL + "_num", c + "_num"]), 2)

    dev = df[~df["Тип_Разработки"].astype(str).str.startswith("Ошибка")]
    dev = dev.groupby("Тип_Разработки")[RESULT_COL + "_num"].agg(["count", "median", "mean"])
    dev = dev[dev["count"] >= 20].sort_values("median", ascending=False)
    out["dev_types"] = {
        k: {"n": int(v["count"]), "median": round(float(v["median"]), 1),
            "mean": round(float(v["mean"]), 1)}
        for k, v in dev.iterrows()
    }

    buckets = pd.cut(perf, [-1, 25, 49, 74, 89, 100],
                     labels=["0-25", "26-49", "50-74", "75-89", "90-100"])
    out["perf_buckets"] = {str(k): int(v) for k, v in buckets.value_counts().reindex(
        ["0-25", "26-49", "50-74", "75-89", "90-100"]).items()}

    lcp = df["LCP_сек_num"].dropna()
    lb = pd.cut(lcp, [0, 2.5, 4, 10, 1e9],
                labels=["≤2.5", "2.5-4", "4-10", ">10"])
    out["lcp_buckets"] = {str(k): int(v) for k, v in lb.value_counts().reindex(
        ["≤2.5", "2.5-4", "4-10", ">10"]).items()}

    df = df.copy()
    df["tld"] = df["Сайт"].map(tld)
    by_tld = df.groupby("tld")[RESULT_COL + "_num"].agg(["count", "median"])
    by_tld = by_tld[by_tld["count"] >= 15].sort_values("median", ascending=False)
    out["tld"] = {k: {"n": int(v["count"]), "median": round(float(v["median"]), 1)}
                  for k, v in by_tld.iterrows()}
    return out


def chart_distribution(df, outdir):
    perf = df[RESULT_COL + "_num"].dropna()
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.hist(perf, bins=range(0, 101, 10), color=BLUE, edgecolor=SURFACE, linewidth=2)
    med = float(perf.median())
    ax.axvline(med, color=INK, linewidth=2, linestyle="--")
    ax.annotate(f"медиана {med:.0f}", xy=(med, ax.get_ylim()[1] * 0.92),
                xytext=(med + 3, ax.get_ylim()[1] * 0.92),
                color=INK, fontsize=10, va="center")
    ax.set_xlabel("Производительность Lighthouse, %")
    ax.set_ylabel("Количество сайтов")
    ax.set_title(f"Распределение производительности, n = {len(perf)}", loc="left",
                 fontsize=13, pad=12)
    ax.set_xlim(0, 100)
    fig.tight_layout()
    fig.savefig(os.path.join(outdir, "performance_distribution.png"), dpi=160)
    plt.close(fig)


def chart_by_type(df, st, outdir):
    items = list(st["dev_types"].items())[::-1]
    labels = [k.replace(" (No-Code / SaaS)", "\n(No-Code / SaaS)")
                .replace(" (Modern Frontend Stack)", "\n(Modern Frontend Stack)")
                .replace(" (Enterprise)", "\n(Enterprise)")
                .replace(" (Шаблон / Движок)", "\n(Шаблон / Движок)") for k, _ in items]
    vals = [v["median"] for _, v in items]
    ns = [v["n"] for _, v in items]
    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    bars = ax.barh(labels, vals, color=BLUE, height=0.62)
    for bar, val, n in zip(bars, vals, ns):
        ax.text(bar.get_width() + 1, bar.get_y() + bar.get_height() / 2,
                f"{val:.0f}  (n={n})", va="center", color=INK2, fontsize=9)
    ax.set_xlim(0, 80)
    ax.set_xlabel("Медианная производительность, %")
    ax.set_title("Медианная производительность по типу разработки", loc="left",
                 fontsize=13, pad=12)
    ax.grid(axis="y", visible=False)
    fig.tight_layout()
    fig.savefig(os.path.join(outdir, "performance_by_dev_type.png"), dpi=160)
    plt.close(fig)


def chart_scatter(df, st, outdir):
    d = df.dropna(subset=["LCP_сек_num", RESULT_COL + "_num"])
    fig, ax = plt.subplots(figsize=(8.6, 5.2))
    ax.scatter(d["LCP_сек_num"], d[RESULT_COL + "_num"], s=22, color=BLUE,
               alpha=0.55, edgecolor=SURFACE, linewidth=0.6)
    x = d["LCP_сек_num"].to_numpy()
    y = d[RESULT_COL + "_num"].to_numpy()
    k, b = np.polyfit(x, y, 1)
    xs = np.linspace(x.min(), min(x.max(), 18), 100)
    ax.plot(xs, k * xs + b, color=ORANGE, linewidth=2)
    r = st["correlations"]["LCP_сек"]
    ax.text(0.98, 0.96, f"r = {r:.2f}", transform=ax.transAxes, ha="right",
            va="top", color=INK, fontsize=11)
    ax.set_xlim(0, 18)
    ax.set_ylim(0, 105)
    ax.set_xlabel("LCP, секунд")
    ax.set_ylabel("Производительность, %")
    ax.set_title(f"LCP и производительность, n = {len(d)}", loc="left",
                 fontsize=13, pad=12)
    fig.tight_layout()
    fig.savefig(os.path.join(outdir, "lcp_vs_performance.png"), dpi=160)
    plt.close(fig)


def chart_buckets(st, outdir):
    fig, axes = plt.subplots(1, 2, figsize=(11, 4.4))
    total = sum(st["perf_buckets"].values())
    labels = list(st["perf_buckets"].keys())
    vals = list(st["perf_buckets"].values())
    colors = [STATUS["critical"], STATUS["serious"], STATUS["warning"],
              "#8fbf4d", STATUS["good"]]
    ax = axes[0]
    bars = ax.bar(labels, vals, color=colors, edgecolor=SURFACE, linewidth=2)
    for bar, v in zip(bars, vals):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 4,
                f"{v}\n{pct(v, total):.0f}%", ha="center", va="bottom",
                fontsize=8.5, color=INK2)
    ax.set_ylim(0, max(vals) * 1.22)
    ax.set_xlabel("Производительность, %")
    ax.set_ylabel("Сайтов")
    ax.set_title("Качество производительности", loc="left", fontsize=12, pad=10)

    labels = list(st["lcp_buckets"].keys())
    vals = list(st["lcp_buckets"].values())
    total = sum(vals)
    colors = [STATUS["good"], STATUS["warning"], STATUS["serious"], STATUS["critical"]]
    ax = axes[1]
    bars = ax.bar(labels, vals, color=colors, edgecolor=SURFACE, linewidth=2)
    for bar, v in zip(bars, vals):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 4,
                f"{v}\n{pct(v, total):.0f}%", ha="center", va="bottom",
                fontsize=8.5, color=INK2)
    ax.set_ylim(0, max(vals) * 1.22)
    ax.set_xlabel("LCP, секунд")
    ax.set_ylabel("Сайтов")
    ax.set_title("Качество LCP", loc="left", fontsize=12, pad=10)
    fig.tight_layout()
    fig.savefig(os.path.join(outdir, "quality_buckets.png"), dpi=160)
    plt.close(fig)


def chart_tld(st, outdir):
    items = list(st["tld"].items())
    labels = [k for k, _ in items]
    vals = [v["median"] for _, v in items]
    ns = [v["n"] for _, v in items]
    fig, ax = plt.subplots(figsize=(8, 4.2))
    bars = ax.bar(labels, vals, color=BLUE, width=0.6)
    for bar, v, n in zip(bars, vals, ns):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 1,
                f"{v:.0f} (n={n})", ha="center", va="bottom", fontsize=9, color=INK2)
    ax.set_ylim(0, 75)
    ax.set_ylabel("Медианная производительность, %")
    ax.set_title("Медиана по доменной зоне (зоны с n ≥ 15)", loc="left",
                 fontsize=13, pad=12)
    ax.grid(axis="x", visible=False)
    fig.tight_layout()
    fig.savefig(os.path.join(outdir, "performance_by_tld.png"), dpi=160)
    plt.close(fig)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="data/arda-participants_classified-speed-07.08.2026.xlsx")
    ap.add_argument("--out", default="charts")
    args = ap.parse_args()
    os.makedirs(args.out, exist_ok=True)

    df = load(args.input)
    st = stats(df)
    chart_distribution(df, args.out)
    chart_by_type(df, st, args.out)
    chart_scatter(df, st, args.out)
    chart_buckets(st, args.out)
    chart_tld(st, args.out)

    with open("stats.json", "w", encoding="utf-8") as f:
        json.dump(st, f, ensure_ascii=False, indent=2)
    print(json.dumps(st, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
