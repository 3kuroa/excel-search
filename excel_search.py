"""
Excel横断文字列検索スクリプト(非同期・並列版)
------------------------------------------------
検索対象のExcelファイル群があるフォルダに置いて実行します。

特徴:
  - キーワードを入力すると検索はバックグラウンドで実行され、
    完了を待たずに次のキーワードを続けて入力できます(非同期・連続検索)
  - 1回の検索内でも複数ファイルを並列に読み込むため高速です
  - 結果はキーワードごとに「検索結果_キーワード.html」として保存され、
    完了時に自動でブラウザが開きます

必要ライブラリ: openpyxl, prompt_toolkit  (pip install openpyxl prompt_toolkit)
対象: .xlsx / .xlsm (サブフォルダも含む)
"""

import html
import re
import sys
import threading
import webbrowser
from concurrent.futures import ProcessPoolExecutor
from contextlib import nullcontext
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:
    print("openpyxl がインストールされていません。以下を実行してください:")
    print("  pip install openpyxl")
    sys.exit(1)

try:
    from prompt_toolkit import PromptSession
    from prompt_toolkit.patch_stdout import patch_stdout
except ImportError:
    print("prompt_toolkit がインストールされていません。以下を実行してください:")
    print("  pip install prompt_toolkit")
    sys.exit(1)

BASE_DIR = Path(__file__).resolve().parent


def notify(message: str) -> None:
    """バックグラウンドからの通知を表示。

    patch_stdout() の効果で、入力中でもプロンプト行の上に挿入され、
    入力途中の内容ごとプロンプトが再描画される。
    """
    print(message)


def collect_targets() -> list[Path]:
    """検索対象のExcelファイルを収集(一時ファイル ~$ は除外)"""
    files = []
    for pattern in ("**/*.xlsx", "**/*.xlsm"):
        for f in BASE_DIR.glob(pattern):
            if not f.name.startswith("~$"):
                files.append(f)
    return sorted(files)


def search_one_file(args: tuple[str, str]) -> tuple[list[tuple[str, str, str, str]], str | None]:
    """1ファイルを検索(並列実行される単位)。(ヒット一覧, エラー文) を返す"""
    path_str, keyword = args
    path = Path(path_str)
    rel = str(path.relative_to(BASE_DIR))
    kw = keyword.lower()
    hits = []
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        return [], f"[読込エラー] {rel}: {e}"
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    text = str(cell.value)
                    if kw in text.lower():
                        hits.append((rel, ws.title, cell.coordinate, text))
    finally:
        wb.close()
    return hits, None


def highlight(text: str, keyword: str) -> str:
    """HTML用: キーワード部分を<mark>で囲む(大文字小文字を無視)"""
    escaped = html.escape(text)
    kw_escaped = html.escape(keyword)
    result = []
    lower = escaped.lower()
    kw_lower = kw_escaped.lower()
    pos = 0
    while True:
        idx = lower.find(kw_lower, pos)
        if idx == -1:
            result.append(escaped[pos:])
            break
        result.append(escaped[pos:idx])
        result.append(f"<mark>{escaped[idx:idx + len(kw_escaped)]}</mark>")
        pos = idx + len(kw_escaped)
    return "".join(result)


def safe_filename(keyword: str) -> str:
    """キーワードをファイル名に使える形に変換"""
    cleaned = re.sub(r'[\\/:*?"<>|]', "_", keyword)
    return cleaned[:30] if cleaned else "検索"


def write_html_report(hits: list[tuple[str, str, str, str]], keyword: str) -> Path:
    """検索結果をHTMLレポートとして保存し、保存先パスを返す"""
    report_path = BASE_DIR / f"検索結果_{safe_filename(keyword)}.html"
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rows = []
    prev_file = None
    for file, sheet, cell, text in hits:
        file_cell = html.escape(file) if file != prev_file else ""
        css = ' class="new-file"' if file != prev_file else ""
        prev_file = file
        rows.append(
            f"<tr{css}>"
            f"<td class='file'>{file_cell}</td>"
            f"<td class='sheet'>{html.escape(sheet)}</td>"
            f"<td class='cell'>{html.escape(cell)}</td>"
            f"<td class='content'>{highlight(text, keyword)}</td>"
            f"</tr>"
        )

    body = "\n".join(rows) if rows else (
        "<tr><td colspan='4' style='text-align:center;padding:2em;'>"
        "該当なし</td></tr>"
    )

    page = f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<title>Excel検索結果: {html.escape(keyword)}</title>
<style>
  body {{ font-family: "Yu Gothic UI", "Meiryo", sans-serif; margin: 2em; background: #fafafa; color: #333; }}
  h1 {{ font-size: 1.3em; }}
  .meta {{ color: #777; font-size: 0.85em; margin-bottom: 1em; }}
  table {{ border-collapse: collapse; width: 100%; background: #fff; box-shadow: 0 1px 3px rgba(0,0,0,.15); }}
  th {{ background: #2d6a4f; color: #fff; padding: 8px 12px; text-align: left; font-size: 0.9em; position: sticky; top: 0; }}
  td {{ padding: 6px 12px; border-bottom: 1px solid #eee; font-size: 0.9em; vertical-align: top; }}
  tr.new-file td {{ border-top: 2px solid #2d6a4f; }}
  td.file {{ font-weight: bold; white-space: nowrap; }}
  td.sheet {{ white-space: nowrap; color: #555; }}
  td.cell {{ font-family: Consolas, monospace; white-space: nowrap; }}
  td.content {{ word-break: break-all; }}
  mark {{ background: #ffe066; padding: 0 2px; border-radius: 2px; }}
  tr:hover td {{ background: #f0f7f4; }}
</style>
</head>
<body>
<h1>検索結果: 「{html.escape(keyword)}」 {len(hits)} 件</h1>
<div class="meta">検索日時: {now} / 対象フォルダ: {html.escape(str(BASE_DIR))}</div>
<table>
<thead><tr><th>ファイル</th><th>シート</th><th>セル</th><th>内容</th></tr></thead>
<tbody>
{body}
</tbody>
</table>
</body>
</html>"""

    report_path.write_text(page, encoding="utf-8")
    return report_path


def run_search(executor: ProcessPoolExecutor, files: list[Path], keyword: str) -> None:
    """バックグラウンドスレッドで実行される検索本体"""
    args = [(str(f), keyword) for f in files]
    all_hits: list[tuple[str, str, str, str]] = []
    errors: list[str] = []
    for hits, error in executor.map(search_one_file, args):
        all_hits.extend(hits)
        if error:
            errors.append(error)

    all_hits.sort(key=lambda h: (h[0], h[1], h[2]))
    report_path = write_html_report(all_hits, keyword)

    lines = [f"✅ 完了: 「{keyword}」 {len(all_hits)} 件 → {report_path.name}"]
    lines.extend(f"   {e}" for e in errors)
    notify("\n".join(lines))

    if all_hits:
        webbrowser.open(report_path.as_uri())


def main() -> None:
    files = collect_targets()
    if not files:
        print(f"{BASE_DIR} 以下に .xlsx / .xlsm ファイルが見つかりませんでした。")
        input("Enterキーで終了...")
        return

    print(f"検索対象: {len(files)} ファイル ({BASE_DIR})")
    print("キーワードを入力すると裏で検索が始まり、待たずに次を入力できます。")
    print("完了すると通知が出て、結果のHTMLがブラウザで開きます。")
    print("空欄のままEnterで終了します(実行中の検索は完了を待ちます)。\n")

    threads: list[threading.Thread] = []
    try:
        session: PromptSession[str] | None = PromptSession()
    except Exception:
        # コンソールが無い環境(出力リダイレクトやIDEの実行ウィンドウ等)では
        # prompt_toolkit が使えないため、従来の input() で動かす
        session = None
    prompt_ctx = patch_stdout() if session is not None else nullcontext()
    with ProcessPoolExecutor() as executor, prompt_ctx:
        while True:
            try:
                if session is not None:
                    keyword = session.prompt("検索ワード > ").strip()
                else:
                    keyword = input("検索ワード > ").strip()
            except (EOFError, KeyboardInterrupt):
                print("終了します。")
                break
            if not keyword:
                print("終了します。実行中の検索があれば完了を待っています...")
                break
            t = threading.Thread(
                target=run_search, args=(executor, files, keyword), daemon=False
            )
            t.start()
            threads.append(t)
            print(f"⏳ 「{keyword}」を検索中...(次のワードも入力できます)")

        for t in threads:
            t.join()

    print("すべての検索が完了しました。")


if __name__ == "__main__":
    main()
