# -*- coding: utf-8 -*-
"""サイトのプレイリストを、手元の MP3 と照らし合わせて DJ ソフト用のファイル（M3U・rekordbox の XML）にする（2026-12-04）。

サイトからは曲の一覧（曲名・アーティスト・アルバム・アルバムの番号・曲番号など）だけを受け取り、曲の場所はやりとりしない。
照らし合わせは手元で、①アルバムの番号（「サイトから取り寄せる」で書いた MP3DB_ALBUM_ID）＋ディスク・曲番号
→ ②曲名＋アーティスト の順に行う。人のフォルダの名前は人ごとに違うので、場所からは推測しない。
"""
import json
import os
import re
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from xml.sax.saxutils import quoteattr

from mutagen.id3 import ID3, ID3NoHeaderError
from mutagen.mp3 import MP3

from backend.organize import sanitize
from platform_util import config_dir
from backend.site_fetch import DEFAULT_URL, _num, _text

KEYS = re.compile(r"^[A-G][b#]?m?$")
# 読んだタグの控え。曲が多いと読むのに時間がかかる（Mac mini の外付け HDD で 5,559 曲に約7分半）ので、2回目からは変わったファイルだけ読む
CACHE_PATH = os.path.join(config_dir(), "playlist_scan_cache.json")


def api_url(match_url):
    """設定の窓口の URL（…/api/match.php）から、プレイリストの窓口の URL を作る。"""
    url = (match_url or DEFAULT_URL).replace("/mp3db/api/", "/api/")  # 古い場所（/mp3db/）は GET を転送するので、新しい場所に直して問い合わせる
    return re.sub(r"match\.php$", "playlist.php", url)


def parse_ref(text):
    """プレイリストのページの URL か番号から、(番号, 共有の鍵) を取り出す。"""
    text = (text or "").strip()
    if text.isdigit():
        return int(text), ""
    q = urllib.parse.parse_qs(urllib.parse.urlsplit(text).query)
    pid = (q.get("id") or [""])[0]
    if not pid.isdigit():
        raise RuntimeError("プレイリストのページの URL（…playlist.php?id=番号）か、番号を入れてください。")
    return int(pid), (q.get("s") or [""])[0]


def fetch(ref, match_url, key):
    if not key:
        raise RuntimeError("How To Make House の鍵が設定されていません。設定の画面で、マイページの「HouseTag の鍵」で作った鍵を入れてください。")
    pid, share = parse_ref(ref)
    params = {"id": pid}
    if share:
        params["s"] = share
    req = urllib.request.Request(api_url(match_url) + "?" + urllib.parse.urlencode(params),
                                 headers={"Authorization": f"Bearer {key}", "User-Agent": "HouseTag"})
    try:
        with urllib.request.urlopen(req, timeout=60) as res:
            return json.loads(res.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        try:
            msg = json.loads(e.read().decode("utf-8")).get("error", "")
        except Exception:
            msg = ""
        raise RuntimeError(f"How To Make House の窓口がエラーを返しました（{e.code}）：{msg}") from e
    except urllib.error.URLError as e:
        raise RuntimeError(f"How To Make House につながりません：{e.reason}") from e


def norm(s):
    """曲名・名前を比べる形に：全角半角をそろえ、括弧の中と「 - 」より後ろを外し、記号と空白を除く。"""
    s = unicodedata.normalize("NFKC", s or "").lower()
    s = re.sub(r"\s*[\(\[【][^\)\]】]*[\)\]】]", "", s)
    s = re.sub(r"\s+-\s+.*$", "", s)
    s = s.replace("&", "and")
    return re.sub(r"[\W_]+", "", s)


def _artist_parts(a):
    parts = re.split(r"[【】,&]|\s+(?:feat\.?|ft\.?|and|with|x|vs\.?)\s+", a or "", flags=re.I)
    return [p for p in (norm(x) for x in parts) if len(p) > 1]


def _load_cache():
    try:
        with open(CACHE_PATH, encoding="utf-8") as fp:
            return json.load(fp)
    except Exception:
        return {}


def _save_cache(cache):
    try:
        os.makedirs(os.path.dirname(CACHE_PATH), exist_ok=True)
        tmp = CACHE_PATH + ".tmp"
        with open(tmp, "w", encoding="utf-8") as fp:
            json.dump(cache, fp, ensure_ascii=False)
        os.replace(tmp, CACHE_PATH)
    except Exception:
        pass


def _read(path):
    f = {"path": path, "title": "", "artist": "", "album_artist": "", "album": "", "track": 0, "disc": 0,
         "album_id": "", "bpm": "", "key": "", "seconds": 0}
    try:
        tags = ID3(path)
        f.update(title=_text(tags, "TIT2"), artist=_text(tags, "TPE1"), album_artist=_text(tags, "TPE2"),
                 album=_text(tags, "TALB"), track=_num(_text(tags, "TRCK")), disc=_num(_text(tags, "TPOS")),
                 bpm=_text(tags, "TBPM"), key=_text(tags, "TKEY"))
        f["album_id"] = next((str(fr.text[0]) for fr in tags.getall("TXXX") if fr.desc == "MP3DB_ALBUM_ID" and fr.text), "")
    except ID3NoHeaderError:
        pass
    except Exception:
        pass
    try:
        f["seconds"] = round(MP3(path).info.length, 1)
    except Exception:
        pass
    return f


def scan(root, progress=None):
    """root より下の MP3 のタグを読む。大きさと更新日時が前と同じファイルは、控えから使う。"""
    paths = []
    for top, dirs, names in os.walk(root):
        dirs[:] = sorted(d for d in dirs if not d.startswith((".", "@")))
        paths += [os.path.join(top, n) for n in sorted(names) if n.lower().endswith(".mp3") and not n.startswith("._")]
    cache = _load_cache()
    files, read = [], 0
    for i, path in enumerate(paths, 1):
        try:
            st = os.stat(path)
            stamp = [st.st_size, int(st.st_mtime)]
        except OSError:
            continue
        c = cache.get(path)
        if c and c[0] == stamp:
            f = dict(c[1], path=path)
        else:
            f = _read(path)
            cache[path] = [stamp, {k: v for k, v in f.items() if k != "path"}]
            read += 1
        files.append(f)
        if progress and (i % 50 == 0 or i == len(paths)):
            progress(i, len(paths), f"手元の MP3 を読み込み中 {i}/{len(paths)}（新しく読んだ {read} 曲）")
    if read:
        _save_cache(cache)
    return files


def match(tracks, files):
    """プレイリストの曲ごとに、手元のファイル（無ければ None）を選ぶ。戻り値：[(曲, ファイル, 決め手)]"""
    by_album = {}
    by_title = {}
    for f in files:
        if f["album_id"] and f["track"]:
            by_album.setdefault((f["album_id"], f["disc"] or 1, f["track"]), f)
        by_title.setdefault(norm(f["title"]), []).append(f)
    out = []
    for t in tracks:
        f, how = None, ""
        if t.get("album_id") and t.get("track"):
            f = by_album.get((str(t["album_id"]), t.get("disc") or 1, t["track"]))
            how = "アルバムの番号" if f else ""
        if not f:
            key = norm(t.get("title"))
            cands = list(by_title.get(key, []))
            if not cands and len(key) > 3:
                cands = [x for k, fs in by_title.items() if len(k) > 3 and (k.startswith(key) or key.startswith(k)) for x in fs]
            parts = _artist_parts(t.get("artist"))
            if (t.get("album_artist") or "").lower() != "various artists":
                parts += _artist_parts(t.get("album_artist"))

            def artist_ok(x):
                names = [norm(x["artist"]), norm(x["album_artist"])]
                return any(n and (p in n or n in p) for p in parts for n in names)
            ok = [x for x in cands if artist_ok(x)]
            if ok:
                album = norm(t.get("album"))
                # 同じ曲が何枚ものアルバムにあるときは、アルバム名が同じもの → 長さが近いもの
                ok.sort(key=lambda x: (norm(x["album"]) != album, abs((x["seconds"] or 0) - (t.get("seconds") or 0))))
                f, how = ok[0], "曲名とアーティスト"
        out.append((t, f, how))
    return out


# 手元に無い曲を手に入れるお店（2026-12-04）。配信の曲は DJ アプリで録音できないので、録音するには MP3 などのファイルが要る。
# 紹介料の番号（アフィリエイト）は付けない（Amazon の決まりで、配るアプリの中のリンクには付けられないため）
STORES = [
    ("Beatport", "https://www.beatport.com/search?q={q}"),
    ("Amazon", "https://www.amazon.co.jp/s?i=digital-music&k={q}"),
    ("iTunes Store", "https://music.apple.com/jp/search?term={q}"),
]


def store_links(t):
    title = re.sub(r"\s*[\(\[][^\)\]]*[\)\]]", "", t.get("title") or "")
    q = urllib.parse.quote(f"{t.get('artist') or ''} {title}".strip())
    return [(name, url.format(q=q)) for name, url in STORES]


def _safe_name(name):
    return sanitize(name)[:80] or "playlist"


def write_m3u(folder, name, pairs):
    path = os.path.join(folder, _safe_name(name) + ".m3u8")
    with open(path, "w", encoding="utf-8", newline="\n") as fp:
        fp.write("#EXTM3U\n#PLAYLIST:" + name.replace("\n", " ") + "\n")
        for t, f, _ in pairs:
            if f:
                sec = int(round(f["seconds"] or t.get("seconds") or 0))
                fp.write(f"#EXTINF:{sec},{f['artist'] or t['artist']} - {f['title'] or t['title']}\n{os.path.abspath(f['path'])}\n")
    return path


def file_url(p):
    """rekordbox の Location の形（file://localhost/…）。Windows のドライブ（C:）はそのまま残す。"""
    p = os.path.abspath(p).replace("\\", "/")
    if re.match(r"^[A-Za-z]:/", p):
        return "file://localhost/" + p[:2] + urllib.parse.quote(p[2:])
    return "file://localhost" + urllib.parse.quote(p)


def write_rekordbox(folder, name, pairs):
    path = os.path.join(folder, _safe_name(name) + "_rekordbox.xml")
    found = [(t, f) for t, f, _ in pairs if f]
    lines = ['<?xml version="1.0" encoding="UTF-8"?>', '<DJ_PLAYLISTS Version="1.0.0">',
             '  <PRODUCT Name="HouseTag" Version="1" Company=""/>', f'  <COLLECTION Entries="{len(found)}">']
    for n, (t, f) in enumerate(found, 1):
        bpm = f["bpm"] or (str(t["bpm"]) if t.get("bpm") else "")
        try:
            bpm = f"{float(bpm):.2f}" if bpm else ""
        except ValueError:
            bpm = ""
        key = f["key"] if KEYS.match(f["key"] or "") else (t.get("key") if KEYS.match(t.get("key") or "") else "")
        attrs = {"TrackID": n, "Name": f["title"] or t["title"], "Artist": f["artist"] or t["artist"],
                 "Album": f["album"] or t.get("album") or "", "Kind": "MP3 File",
                 "TotalTime": int(round(f["seconds"] or t.get("seconds") or 0)), "AverageBpm": bpm, "Tonality": key,
                 "Location": file_url(f["path"])}
        lines.append("    <TRACK " + " ".join(f"{k}={quoteattr(str(v))}" for k, v in attrs.items()) + "/>")
    lines += ["  </COLLECTION>", "  <PLAYLISTS>", '    <NODE Type="0" Name="ROOT" Count="1">',
              f'      <NODE Name={quoteattr(name)} Type="1" KeyType="0" Entries="{len(found)}">']
    lines += [f'        <TRACK Key="{n}"/>' for n in range(1, len(found) + 1)]
    lines += ["      </NODE>", "    </NODE>", "  </PLAYLISTS>", "</DJ_PLAYLISTS>", ""]
    with open(path, "w", encoding="utf-8", newline="\n") as fp:
        fp.write("\n".join(lines))
    return path
