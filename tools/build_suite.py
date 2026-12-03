"""Split the senior's single-file analysis suite into one static page per module.

The original index.html keeps five self-contained tools as JSON ("tool-src") and mounts them
into iframes with srcdoc. Here each tool becomes static/suite/<id>.html, loading bridge.js
first (shared storage + browser download stand-in). Module code itself is copied verbatim.

    python tools/build_suite.py "<path to original index.html>"
    python tools/build_suite.py --module tcd "<path to one revised module exported on its own>"

A module he revises later arrives as a whole HTML document, not as a tool-src entry. --module
keeps that file in tools/src/<id>.html; from then on it wins over the tool-src copy, so rebuilding
from an older index.html cannot bring the old module back. The document can be a plain export or
a single-tool claude.ai artifact saved from its page: the frame runtime claude.ai injects is removed.
Before rebuilding from a newer whole-suite index.html, check whether it supersedes a tools/src file;
if it does, delete that file, or the older copy keeps overriding it.
"""
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, '..', 'static', 'suite')
SRC = os.path.join(HERE, 'src')

# Everything else is copied verbatim. The one exception: the reactor tool fetches a sample CSV
# (data/sample_6hr_Red.b64.txt) that lived beside the original artifact and is not part of the
# single-file export, so on open it showed an "HTTP 404" error. Say so plainly instead.
PATCHES = {
    'reactor': [(
        "$('fileinfo').textContent='範例載入失敗，請直接拖入 CSV';loadMsg(String(err&&err.message||err),true)",
        "$('fileinfo').textContent='尚未載入檔案';loadMsg('本站沒有附範例檔，請拖入或選擇記錄器 CSV。')",
    )],
    # ASF classified rings before unsaturation, so cycloalkenes (cyclopentene, cyclohexene, ...)
    # landed in "cyclic". Same rule the FID classifier now uses: hetero -> aromatic -> unsaturated
    # -> ring -> alkane; "cyclic" means fully saturated rings only.
    'asf': [(
        "    else if (st.ring > 0) cls = 'cyclic';\n    else if (st.yne > 0) cls = 'alkyne';\n    else if (st.ene > 0) cls = 'alkene';\n",
        "    else if (st.yne > 0) cls = 'alkyne';\n    else if (st.ene > 0) cls = 'alkene';\n    else if (st.ring > 0) cls = 'cyclic';\n",
    ), (
        # Shimadzu exports name their only sheet "Sheet1"; two such files then collide as 「Sheet1」=「Sheet1」.
        # Label by file name unless the sheet name actually says something.
        "label: t.sheet || file.name.replace(/\\.[^.]+$/, ''),",
        "label: (t.sheet && !/^sheet\\d*$/i.test(t.sheet)) ? t.sheet : file.name.replace(/\\.[^.]+$/, ''),",
    ), (
        # 2026-11-18 artifact: clicking a fit point to exclude it calls hideTip(), which is declared nowhere in
        # the module -> "ReferenceError: hideTip is not defined", thrown before render(), so the click appears
        # to do nothing. His 11-15 single-file version used tipEl.hidden = true (tipEl is the module's tooltip).
        "f.ex = [...ex].sort((x, y) => x - y); hideTip && hideTip(); render(); return;",
        "f.ex = [...ex].sort((x, y) => x - y); tipEl.hidden = true; render(); return;",
    ), (
        # Same artifact: the clickable point got a second style="..." attribute, which the HTML parser ignores,
        # so the pointer cursor was lost. Use the SVG presentation attribute, as the 11-15 version did.
        ' data-exn="${o.key}:${p.n}" style="fill:transparent;cursor:pointer"',
        ' data-exn="${o.key}:${p.n}" cursor="pointer"',
    )],
    # 2026-11-30 TCD artifact: the O/P note lists every olefin/paraffin without a result as "not in the calibration
    # method", but a species is also missing from the results when the method has it and this run has no peak for it
    # (the built-in sample: C2H4 and C4H10 are in the method, the note said to add them). Name the two cases apart.
    # The ratio itself is unchanged: not detected stays blank, it is not turned into 0.
    'tcd': [(
        "R.op.forEach((q) => { if (q.o == null) missing.push(nm(q.n, 2 * q.n)); if (q.p == null) missing.push(nm(q.n, 2 * q.n + 2)); });",
        "const undet = []; R.op.forEach((q) => [nm(q.n, 2 * q.n), nm(q.n, 2 * q.n + 2)].forEach((s, i) => { if ((i ? q.p : q.o) != null) return; (state.method.some((m) => m.role === 'hc' && String(m.name).trim().toUpperCase() === s) ? undet : missing).push(s); }));",
    ), (
        "$('#opNote').textContent = missing.length ? `校正方法裡沒有 ${[...new Set(missing)].join('、')}（名稱要寫成 CnH2n / CnH2n+2），對應的 O/P 算不出來；到「校正方法」新增那一列（RT、係數、角色＝烴類、碳數）。` : 'O/P = 烯烴出口流量 ÷ 烷烴出口流量（同碳數，所以等於莫耳比）。';",
        "$('#opNote').textContent = (missing.length ? `校正方法裡沒有 ${[...new Set(missing)].join('、')}（名稱要寫成 CnH2n / CnH2n+2），對應的 O/P 算不出來；到「校正方法」新增那一列（RT、係數、角色＝烴類、碳數）。` : '') + (undet.length ? `${[...new Set(undet)].join('、')} 在校正方法裡，但這筆數據沒有對到峰，對應的 O/P 留空（沒偵測到不等於 0）。` : '') || 'O/P = 烯烴出口流量 ÷ 烷烴出口流量（同碳數，所以等於莫耳比）。';",
    ), (
        # 2026-12-03 artifact: the saved-runs bar renders its 「加入／移出選定群組」 buttons disabled when nothing is
        # ticked, and ticking a row only refreshes the counter, so the buttons stay disabled until something else
        # redraws the bar (filter change, group action). Refresh them together with the counter.
        "e.textContent = `顯示 ${v} / 共 ${state.runs.length} 筆，已勾 ${visibleRuns().filter((r) => runUI().sel[r.id]).length} 筆`; } }",
        "const n = visibleRuns().filter((r) => runUI().sel[r.id]).length; e.textContent = `顯示 ${v} / 共 ${state.runs.length} 筆，已勾 ${n} 筆`; const off = !((state.grpSel || {}).rs && n); ['#runGAdd', '#runGRem'].forEach((b) => { if ($(b)) $(b).disabled = off; }); } }",
    )],
}


# Libraries the modules pull from a CDN. They are served from static/vendor instead (byte-identical,
# hashes in static/vendor/VERSIONS.txt) so the tools do not depend on a third party being reachable.
VENDOR = {
    'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js': '/static/vendor/xlsx.full.min.js',
    'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js': '/static/vendor/exceljs.min.js',
    'https://cdn.jsdelivr.net/npm/plotly.js-dist-min@2.27.0/plotly.min.js': '/static/vendor/plotly.min.js',
}


def read_standalone(path):
    """The module document as he wrote it.

    A tool published as its own claude.ai artifact and saved from there carries the frame runtime
    that claude.ai injects into <head>, between two marker comments. It is not his code; drop it.
    What is left is the same document as a plain single-file export.
    """
    text = open(path, encoding='utf-8').read()
    runtime = r'<!-- frame-runtime -->.*?<!-- /frame-runtime -->'
    n = len(re.findall(runtime, text, re.S))
    if n > 1:
        sys.exit(f'{path}: {n} frame-runtime blocks, expected at most one')
    text = re.sub(runtime, '', text, flags=re.S)
    if '__FRAME_PREAMBLE' in text:
        sys.exit(f'{path}: frame runtime left over outside its marker comments')
    return text


def standalone_part(path):
    """A module exported on its own is a whole document; the suite keeps its head and body apart.

    Inside index.html the tools already read and write through window.__LS (the shell's shared
    store, so one backup covers every module). Exported alone they call localStorage directly,
    which would bypass that store: saved runs would not reach the backup or the overview card.
    """
    text = read_standalone(path)
    m = re.match(r'\s*<!doctype html>\s*<html[^>]*>\s*<head>(.*?)</head>\s*<body>(.*)</body>\s*</html>\s*$',
                 text, re.S | re.I)
    if not m:
        sys.exit(f'{path}: expected one <head> and one <body>')
    body = re.sub(r'\blocalStorage\.(getItem|setItem|removeItem)\(', r'__LS.\1(', m.group(2).lstrip('\n'))
    if 'localStorage' in body:
        sys.exit(f'{path}: localStorage used in a way the __LS rewrite does not cover')
    return {'head': m.group(1), 'body': body}


def write_module(tid, part):
    for old, new in PATCHES.get(tid, []):
        if part['body'].count(old) != 1:
            sys.exit(f'{tid}: patch target not found exactly once')
        part['body'] = part['body'].replace(old, new)
    for cdn, local in VENDOR.items():
        part['body'] = part['body'].replace(cdn, local)
    doc = ('<!doctype html>\n<html lang="zh-Hant"><head>'
           '<meta charset="utf-8"><script src="bridge.js"></script>' + part['head'] +
           '</head><body>' + part['body'] + '</body></html>\n')
    path = os.path.join(OUT, tid + '.html')
    with open(path, 'w', encoding='utf-8', newline='\n') as fh:
        fh.write(doc)
    print(f'{tid}: {len(doc):,} chars -> {os.path.normpath(path)}')


def audit():
    # A rebuilt page must still be a zero-AI-token, no-new-third-party page; refuse otherwise.
    sys.path.insert(0, HERE)
    import audit_suite
    if audit_suite.main() != 0:
        sys.exit('audit failed: see messages above')


def main(src):
    html = open(src, encoding='utf-8').read()
    m = re.search(r'<script type="application/json" id="tool-src">(.*?)</script>', html, re.S)
    if not m:
        sys.exit('tool-src block not found')
    tools = json.loads(m.group(1))
    os.makedirs(OUT, exist_ok=True)
    for tid, part in tools.items():
        revised = os.path.join(SRC, tid + '.html')
        if os.path.exists(revised):
            print(f'{tid}: using the revised module in tools/src instead of index.html')
            part = standalone_part(revised)
        write_module(tid, part)
    audit()


def main_module(tid, src):
    if not re.fullmatch(r'[a-z0-9]+', tid):
        sys.exit(f'bad module id: {tid!r}')
    os.makedirs(SRC, exist_ok=True)
    os.makedirs(OUT, exist_ok=True)
    kept = os.path.join(SRC, tid + '.html')
    # Read everything before opening the kept copy for writing: src may be that very file
    # (rebuilding after a PATCHES change), and opening it for writing empties it first.
    text = read_standalone(src)
    part = standalone_part(src)
    with open(kept, 'w', encoding='utf-8', newline='\n') as fh:
        fh.write(text)
    write_module(tid, part)
    audit()


if __name__ == '__main__':
    if len(sys.argv) == 4 and sys.argv[1] == '--module':
        main_module(sys.argv[2], sys.argv[3])
    elif len(sys.argv) == 2:
        main(sys.argv[1])
    else:
        sys.exit(__doc__)
