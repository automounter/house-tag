# -*- coding: utf-8 -*-
"""サイトのプレイリストを DJ ソフトへ（2026-12-04）。サイトのプレイリストの曲を、手元の MP3 と照らし合わせて
M3U（Mixxx・rekordbox など）と rekordbox の XML に書き出す。タグは書き換えない。
"""
import os
import sys
import tkinter as tk
import webbrowser
from tkinter import filedialog, messagebox

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import widgets as w
from platform_util import open_path
from theme import FONT_DISPLAY, FONT_BODY, FONT_MONO
from backend import playlist_export, site_fetch


def _path_row(outer, theme, label, value):
    tk.Label(outer, text=label, bg=theme["bg"], fg=theme["text_muted"], font=(FONT_BODY, 10)).pack(anchor="w", pady=(8, 2))
    row = tk.Frame(outer, bg=theme["bg_elevated"], highlightbackground=theme["border"], highlightthickness=1)
    row.pack(fill="x")
    var = tk.StringVar(value=value)
    tk.Entry(row, textvariable=var, bg=theme["bg_elevated"], fg=theme["text"], insertbackground=theme["text"],
             font=(FONT_MONO, 10), relief="flat", bd=0).pack(side="left", fill="x", expand=True, padx=10, pady=6)
    return row, var


def build(parent, app):
    theme = app.theme
    parent.configure(bg=theme["bg"])
    state = app.__dict__.setdefault("playlist_export_state", {
        "ref": "", "root": app.cfg.get("source_folder", ""), "out": app.cfg.get("excel_folder", ""),
        "files": None, "files_root": None, "playlist": None, "pairs": None})

    outer = tk.Frame(parent, bg=theme["bg"])
    outer.pack(fill="both", expand=True, padx=36, pady=28)

    header = tk.Frame(outer, bg=theme["bg"])
    header.pack(fill="x", pady=(0, 6))
    back = tk.Label(header, text="←", bg=theme["bg_elevated_2"], fg=theme["text_muted"], font=(FONT_BODY, 14),
                    width=2, cursor="hand2")
    back.pack(side="left")
    back.bind("<Button-1>", lambda e: app.show_dashboard())
    title_box = tk.Frame(header, bg=theme["bg"])
    title_box.pack(side="left", padx=(12, 0))
    row = tk.Frame(title_box, bg=theme["bg"])
    row.pack(anchor="w")
    tk.Label(row, text="How To Make House のプレイリストを DJ ソフトへ", bg=theme["bg"], fg=theme["text"],
             font=(FONT_DISPLAY, 16, "bold")).pack(side="left")
    w.help_badge(row, theme,
                 "How To Make House のプレイリストの曲を、手元の MP3 と照らし合わせて、DJ ソフトで読めるファイルにします。タグは書き換えません。\n"
                 "照らし合わせ：①「How To Make House から取り寄せる」で書いたアルバムの番号と曲番号 → ②曲名とアーティスト。\n"
                 "Mixxx：左の「プレイリスト」を右クリック →「プレイリストをインポート」で .m3u8 を選ぶ。\n"
                 "rekordbox：「ファイル → インポート → プレイリスト」で .m3u8 を選ぶか、「環境設定 → 詳細 → rekordbox xml」で .xml を選ぶ。"
                 ).pack(side="left", padx=(6, 0))
    tk.Label(title_box, text="Mixxx・rekordbox など ・ 曲の場所は How To Make House に送りません", bg=theme["bg"],
             fg=theme["text_muted"], font=(FONT_BODY, 10)).pack(anchor="w")

    ref_row, ref_var = _path_row(outer, theme, "プレイリストのページの URL（または番号）", state["ref"])
    root_row, root_var = _path_row(outer, theme, "手元の MP3 のフォルダ", state["root"])
    out_row, out_var = _path_row(outer, theme, "書き出す場所", state["out"])
    for r, var in ((root_row, root_var), (out_row, out_var)):
        b = tk.Label(r, text="参照", bg=theme["bg_elevated"], fg=theme["accent"], font=(FONT_BODY, 10), cursor="hand2", padx=14)
        b.pack(side="right")
        b.bind("<Button-1>", lambda e, v=var: v.set(filedialog.askdirectory(initialdir=v.get() or "/") or v.get()))

    toolbar = tk.Frame(outer, bg=theme["bg"])
    toolbar.pack(fill="x", pady=(12, 8))
    summary_var = tk.StringVar(value="")
    tk.Label(toolbar, textvariable=summary_var, bg=theme["bg"], fg=theme["text_faint"], font=(FONT_BODY, 10)).pack(side="left")

    list_card = w.card(outer, theme)
    list_card.pack(fill="both", expand=True)
    canvas = tk.Canvas(list_card, bg=theme["bg_elevated"], highlightthickness=0)
    sb = tk.Scrollbar(list_card, orient="vertical", command=canvas.yview)
    rows = tk.Frame(canvas, bg=theme["bg_elevated"])
    rows.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0, 0), window=rows, anchor="nw")
    canvas.configure(yscrollcommand=sb.set)
    canvas.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    w.enable_mousewheel(canvas)

    def render():
        for c in rows.winfo_children():
            c.destroy()
        pairs = state["pairs"]
        if not pairs:
            summary_var.set("URL とフォルダを入れて「読み込んで照らし合わせる」を押してください。")
            return
        n = sum(1 for _, f, _ in pairs if f)
        summary_var.set(f"「{state['playlist']['name']}」{len(pairs)} 曲のうち、手元で見つかった曲 {n}")
        for i, (t, f, how) in enumerate(pairs, 1):
            line = tk.Frame(rows, bg=theme["bg_elevated"])
            line.pack(fill="x", padx=12, pady=3)
            tk.Label(line, text="✓" if f else "✗", bg=theme["bg_elevated"], fg=theme["green" if f else "red"],
                     font=(FONT_BODY, 11, "bold"), width=2).pack(side="left")
            tk.Label(line, text=f"{i}. {t['title']} ― {t['artist']}", bg=theme["bg_elevated"], fg=theme["text"],
                     font=(FONT_BODY, 11), anchor="w", width=48).pack(side="left")
            if f:
                tk.Label(line, text=f"{os.path.relpath(f['path'], state['files_root'])}（{how}）", bg=theme["bg_elevated"],
                         fg=theme["text_muted"], font=(FONT_BODY, 10), anchor="w").pack(side="left", fill="x", expand=True)
                continue
            tk.Label(line, text="手元にありません　お店で探す：", bg=theme["bg_elevated"], fg=theme["text_muted"],
                     font=(FONT_BODY, 10), anchor="w").pack(side="left")
            for name, url in playlist_export.store_links(t):
                link = tk.Label(line, text=name, bg=theme["bg_elevated"], fg=theme["accent"], font=(FONT_BODY, 10, "underline"),
                                cursor="hand2", padx=4)
                link.pack(side="left")
                link.bind("<Button-1>", lambda e, u=url: webbrowser.open(u))

    def do_match():
        ref, root = ref_var.get().strip(), root_var.get().strip()
        if not ref:
            messagebox.showwarning("プレイリスト", "How To Make House のプレイリストのページの URL を入れてください。")
            return
        if not os.path.isdir(root):
            messagebox.showwarning("フォルダ", "手元の MP3 のフォルダが見つかりません。")
            return
        state["ref"], state["root"] = ref, root
        url = app.cfg.get("mp3db_api_url") or site_fetch.DEFAULT_URL
        key = app.cfg.get("mp3db_api_key", "")

        def target(cb):
            pl = playlist_export.fetch(ref, url, key)
            # 同じフォルダを続けて使うときは、読み直さない（曲が多いと時間がかかるため）
            files = state["files"] if state["files_root"] == root and state["files"] is not None else playlist_export.scan(root, cb)
            return pl, files, playlist_export.match(pl["tracks"], files)

        def done(res):
            state["playlist"], state["files"], state["pairs"] = res
            state["files_root"] = root
            render()
        app.run_task("プレイリストを DJ ソフトへ：照らし合わせ", target, done)

    def do_write():
        pairs = state["pairs"]
        if not pairs or not any(f for _, f, _ in pairs):
            messagebox.showinfo("書き出す", "先に「読み込んで照らし合わせる」を押してください（見つかった曲がありません）。")
            return
        out = out_var.get().strip() or state["root"]
        state["out"] = out
        os.makedirs(out, exist_ok=True)
        name = state["playlist"]["name"]
        m3u = playlist_export.write_m3u(out, name, pairs)
        xml = playlist_export.write_rekordbox(out, name, pairs)
        n = sum(1 for _, f, _ in pairs if f)
        missing = len(pairs) - n
        note = (f"\n手元に無かった {missing} 曲は入っていません。一覧の「お店で探す」から手に入れられます"
                "（配信の曲を流している間は、DJ アプリで録音できません）。\n") if missing else ""
        if messagebox.askyesno("書き出しました", f"{len(pairs)} 曲のうち {n} 曲を書き出しました。\n{note}\n{m3u}\n{xml}\n\nフォルダを開きますか？"):
            open_path(out)

    w.button(toolbar, "M3U と rekordbox の XML を書き出す", do_write, theme, kind="primary").pack(side="right")
    w.button(toolbar, "読み込んで照らし合わせる", do_match, theme, kind="secondary").pack(side="right", padx=(0, 8))
    render()
