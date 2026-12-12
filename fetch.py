"""統計の静かな書き換え：主要な公式統計の公表ファイル（Excel/CSV）を定期的に読み、前回の版と同じ表・同じ行・同じ列の数字を比べて、
あとから書き換えられた（改訂された）値を記録する。インターネットアーカイブに残る過去の版もさかのぼって比べる。
ファイル名の数字（公表回の番号など）を除いた名前を「同じ表」とみなす。"""
import datetime as dt
import gzip
import hashlib
import io
import json
import re
import statistics
from collections import defaultdict

import pandas as pd

from lib import oc

TARGETS = [
    {"name": "GDP速報（四半期別GDP）", "org": "内閣府", "page": "https://www.esri.cao.go.jp/jp/sna/sokuhou/sokuhou_top.html",
     "follow": r"gdemenuja\.html", "pat": r"(gaku|ritu|kiyo|def)-[a-z]+\d+\.csv$",
     "cdx": ("www.esri.cao.go.jp/jp/sna/data/sokuhou/files/", r".*/(gaku|ritu)-jk\d+\.csv")},
    {"name": "消費者物価指数（全国）", "org": "総務省統計局", "page": "https://www.stat.go.jp/data/cpi/sokuhou/tsuki/index-z.html", "pat": r"\.(xlsx?|csv)$"},
    {"name": "労働力調査（長期時系列）", "org": "総務省統計局", "page": "https://www.stat.go.jp/data/roudou/longtime/03roudou.html", "pat": r"\.(xlsx?|csv)$"},
    {"name": "鉱工業指数", "org": "経済産業省", "page": "https://www.meti.go.jp/statistics/tyo/iip/b2020_result-2.html", "pat": r"\.(xlsx?|csv)$"},
    {"name": "景気動向指数", "org": "内閣府", "page": "https://www.esri.cao.go.jp/jp/stat/di/di.html", "pat": r"\.(xlsx?|csv)$"},
    {"name": "機械受注統計", "org": "内閣府", "page": "https://www.esri.cao.go.jp/jp/stat/juchu/juchu.html", "pat": r"\.(xlsx?|csv)$"},
    {"name": "人口推計", "org": "総務省統計局", "page": "https://www.stat.go.jp/data/jinsui/2.html", "pat": r"\.(xlsx?|csv)$"},
    {"name": "毎月勤労統計（長期時系列）", "org": "厚生労働省", "page": "https://www.mhlw.go.jp/toukei/list/30-1a.html", "pat": r"\.(xlsx?|csv)$"},
]
MAX_FILES = 25          # 1つの統計で追う表の数
STATE = oc.OUT / "state"
LOG = oc.OUT / "revisions.json"


def kind(url):
    f = url.rsplit("/", 1)[-1].lower()
    return re.sub(r"\d+", "#", f)


def cells(b, url):
    """表を {キー: 値} にする。キー＝シート｜行の見出し｜列の見出し。"""
    out = {}
    try:
        if url.lower().endswith(".csv"):
            sheets = {"csv": oc.read_csv(b, header=None)}
        else:
            sheets = pd.read_excel(io.BytesIO(b), sheet_name=None, header=None, dtype=str)
    except Exception as e:  # noqa
        oc.log("unreadable", url, e)
        return out
    for sn, df in sheets.items():
        df = df.fillna("").astype(str)
        if df.shape[0] * df.shape[1] > 400000:
            continue
        top = df.iloc[:15]
        heads = []
        for c in range(df.shape[1]):
            h = " ".join(x.strip() for x in top.iloc[:, c] if x.strip() and oc.num(x) is None)
            heads.append(h[-40:] or "c%d" % c)
        for i in range(df.shape[0]):
            row = list(df.iloc[i])
            lab, lab_cols = [], set()
            for c, x in enumerate(row[:4]):
                x = x.strip()
                n = oc.num(x)
                if x and (n is None or (c < 2 and float(n).is_integer() and 1 <= n <= 2100)):
                    lab.append(x); lab_cols.add(c)
            label = " ".join(lab)[:60]
            if not label or all(oc.num(x) is not None for x in lab) and len(lab) == 0:
                continue
            for c, x in enumerate(row):
                v = oc.num(x)
                if v is not None and c not in lab_cols:
                    out["%s|%s|%s" % (sn, label, heads[c])] = v
    return out


def diff(old, new):
    ch = []
    for k, v in new.items():
        o = old.get(k)
        if o is None or o == v:
            continue
        if abs(v - o) <= 1e-9 * max(1, abs(o)):
            continue
        rel = (v - o) / abs(o) if o else None
        ch.append((k, o, v, rel))
    return ch


def load_state(t):
    p = STATE / (hashlib.md5(t.encode()).hexdigest()[:12] + ".json.gz")
    if p.exists():
        return json.loads(gzip.decompress(p.read_bytes()))
    return {}


def save_state(t, s):
    STATE.mkdir(parents=True, exist_ok=True)
    p = STATE / (hashlib.md5(t.encode()).hexdigest()[:12] + ".json.gz")
    p.write_bytes(gzip.compress(json.dumps(s, ensure_ascii=False, separators=(",", ":")).encode()))


def record(log, t, k, url, when, ch, source):
    if not ch:
        return
    rels = [abs(r) for _, _, _, r in ch if r is not None]
    ups = sum(1 for _, o, v, _ in ch if v > o)
    ex = max(ch, key=lambda x: abs(x[3] or 0))
    log.append({"stat": t["name"], "org": t["org"], "file": k, "url": url, "when": when, "n": len(ch), "up": ups / len(ch),
                "med": statistics.median(rels) if rels else None, "max": abs(ex[3] or 0),
                "example": "%s：%g → %g" % (ex[0].split("|", 1)[1][:70], ex[1], ex[2]), "source": source})


def backfill(t, state, log):
    """インターネットアーカイブの過去の版を古い順に読み、版どうしの改訂を記録する（初回のみ）。"""
    prefix, rx = t["cdx"]
    try:
        rows = oc.get("https://web.archive.org/cdx/search/cdx", params={"url": prefix, "matchType": "prefix", "output": "json",
                      "filter": ["statuscode:200", "original:" + rx], "collapse": "digest", "limit": "5000"}, as_json=True, retries=2)
    except oc.DataError as e:
        oc.log("cdx skip", e)
        return
    snaps = defaultdict(list)
    for r in rows[1:]:
        ts, orig = r[1], r[2]
        snaps[kind(orig)].append((ts, orig))
    for k, lst in list(snaps.items())[:6]:
        lst.sort()
        prev = None
        for ts, orig in lst[-30:]:
            try:
                b = oc.get("https://web.archive.org/web/%sid_/%s" % (ts, orig), cache="wb/%s_%s" % (ts, re.sub(r"\W", "_", orig[-60:])), retries=2)
            except oc.DataError:
                continue
            cur = cells(b, orig)
            if prev is not None and cur:
                record(log, t, k, orig, "%s-%s-%s" % (ts[:4], ts[4:6], ts[6:8]), diff(prev, cur), "アーカイブ")
            if cur:
                prev = cur
        if prev and k not in state:
            state[k] = prev


def run():
    log = json.loads(LOG.read_text(encoding="utf-8")) if LOG.exists() else []
    today = dt.date.today().isoformat()
    ok = 0
    for t in TARGETS:
        state = load_state(t["name"])
        try:
            page = t["page"]
            if t.get("follow"):
                nxt = oc.links(page, t["follow"])
                oc.check(nxt, "表の一覧が見つかりません")
                page = nxt[0]
            urls = [(u, kind(u)) for u in oc.links(page, t["pat"])[:MAX_FILES]]
            if not urls:
                # e-Stat のファイル一覧へ進む（拡張子のない file-download リンク）
                es = oc.links(page, r"e-stat\.go\.jp/stat-search/files\?")
                oc.check(es, "ファイルが見つかりません")
                for u, text, before in oc.anchors(es[0], r"file-download\?statInfId=\d+&fileKind=0"):
                    pieces = before.split("公開（更新）日")
                    seg = pieces[-2] if len(pieces) >= 2 else before
                    label = re.split(r"EXCEL|PDF|DB|CSV|閲覧用", seg.split("調査年月")[0])[-1].strip() or before[-40:]
                    urls.append((u, "estat:" + re.sub(r"\d+", "#", label)))
                urls = urls[:MAX_FILES]
            oc.check(urls, "ファイルが見つかりません")
        except oc.DataError as e:
            oc.log("skip", t["name"], e)
            continue
        if not state and t.get("cdx"):
            backfill(t, state, log)
        for u, k in urls:
            try:
                cur = cells(oc.get(u), u)
            except oc.DataError as e:
                oc.log("skip file", u, e)
                continue
            if not cur:
                continue
            if k in state:
                record(log, t, k, u, today, diff(state[k], cur), "定期保存")
            state[k] = cur
        save_state(t["name"], state)
        ok += 1
    oc.check(ok >= 3, "取得できた統計が少なすぎます(%d)" % ok)
    seen = set()
    uniq = []
    for x in log:
        key = (x["stat"], x["file"], x["when"], x["n"])
        if key not in seen:
            seen.add(key); uniq.append(x)
    log = sorted(uniq, key=lambda x: x["when"], reverse=True)
    LOG.write_text(json.dumps(log, ensure_ascii=False), encoding="utf-8")
    bys = defaultdict(lambda: {"ev": 0, "cells": 0, "up": 0.0, "org": ""})
    for x in log:
        b = bys[x["stat"]]; b["ev"] += 1; b["cells"] += x["n"]; b["up"] += x["up"] * x["n"]; b["org"] = x["org"]
    stats = sorted([{"stat": k, "org": v["org"], "ev": v["ev"], "cells": v["cells"], "up": v["up"] / v["cells"] if v["cells"] else None} for k, v in bys.items()],
                   key=lambda x: -x["cells"])
    for t in TARGETS:
        if t["name"] not in bys:
            stats.append({"stat": t["name"], "org": t["org"], "ev": 0, "cells": 0, "up": None})
    big = sorted([x for x in log if x["max"]], key=lambda x: -x["max"])[:500]
    lcols = [{"key": "when", "label": "見つけた日", "label_en": "Detected"}, {"key": "stat", "label": "統計", "label_en": "Statistic"},
             {"key": "n", "label": "書き換わった数値", "label_en": "Values revised", "type": "num", "bar": True},
             {"key": "up", "label": "上方改訂の割合", "label_en": "Revised up", "type": "num", "fmt": "pct"},
             {"key": "med", "label": "改訂幅（中央値）", "label_en": "Median size", "type": "num", "fmt": "pct"},
             {"key": "example", "label": "最も大きな改訂の例", "label_en": "Largest example"}, {"key": "source", "label": "比べた版", "label_en": "Source"}]
    meth = ("各統計の公表ページにあるExcel・CSVを読み、前回の版と、同じ表（ファイル名の数字を除いた名前）・同じシート・同じ行見出し・同じ列見出しの数値を比べました。"
            "インターネットアーカイブに残る過去の版（GDP速報など）もさかのぼって比べています。表の形が変わった場合は比べられないことがあります。")
    meth_en = "Published Excel/CSV files are re-read regularly and compared cell by cell (same table, sheet, row and column labels) with the previous version, including Internet Archive snapshots."
    R = [{"id": "log", "tab": "改訂の記録", "tab_en": "Revision log", "title": "公表済みの数字が書き換えられた記録", "title_en": "Revisions detected",
          "rows": log[:3000] or [{"when": today, "stat": "（まだ改訂は見つかっていません）", "n": 0, "up": None, "med": None, "example": "", "source": ""}],
          "columns": lcols, "method": meth, "method_en": meth_en, "share_label": "stat", "share_value": "n"},
         {"id": "big", "tab": "大きな改訂", "tab_en": "Largest", "title": "改訂幅が大きかったもの", "title_en": "Largest revisions",
          "rows": big or [{"when": today, "stat": "（まだ改訂は見つかっていません）", "n": 0, "up": None, "med": None, "example": "", "source": ""}],
          "columns": lcols[:2] + [{"key": "max", "label": "最大の改訂幅", "label_en": "Largest change", "type": "num", "fmt": "pct", "bar": True}] + lcols[2:],
          "method": meth, "method_en": meth_en, "share_label": "stat", "share_value": "max"},
         {"id": "stat", "tab": "統計別", "tab_en": "By statistic", "title": "統計別 改訂の回数と向き", "title_en": "By statistic",
          "desc": "上方改訂の割合が50％から大きく外れるほど、改訂が一方向に偏っています。", "rows": stats, "method": meth, "method_en": meth_en,
          "share_label": "stat", "share_value": "cells",
          "columns": [{"key": "stat", "label": "統計", "label_en": "Statistic"}, {"key": "org", "label": "作成機関", "label_en": "Agency"},
                      {"key": "cells", "label": "書き換わった数値", "label_en": "Values revised", "type": "num", "bar": True},
                      {"key": "ev", "label": "改訂の回数", "label_en": "Events", "type": "num"}, {"key": "up", "label": "上方改訂の割合", "label_en": "Revised up", "type": "num", "fmt": "pct"}]}]
    meta = {"data_period": "記録開始〜%s" % today,
            "stats": [{"label": "見つけた改訂", "label_en": "Revision events", "value": len(log), "unit": "回"},
                      {"label": "書き換わった数値", "label_en": "Values revised", "value": sum(x["n"] for x in log), "unit": "個"},
                      {"label": "見張っている統計", "label_en": "Statistics watched", "value": len(TARGETS), "unit": "種類"}],
            "sources": [{"name": t["name"], "org": t["org"], "url": t["page"], "license": "政府標準利用規約（第2.0版）"} for t in TARGETS] +
                       [{"name": "Wayback Machine", "org": "Internet Archive", "url": "https://web.archive.org/", "license": "過去の版の参照"}]}
    search = [{"n": x["stat"], "s": x["when"], "k": [["改訂", "%d個" % x["n"]], ["例", x["example"]]], "u": x["url"]} for x in log[:3000]]
    oc.write(meta, R, search=search)


if __name__ == "__main__":
    oc.main(run)
