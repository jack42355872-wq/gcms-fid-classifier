"""Build static/suite/guide.html (the 儀器指南 tab) from the lab's Markdown guide.

    python tools/build_guide.py ["<guide.md>"]

Without an argument it takes the newest *_SAF組_儀器檢測與繳費指南.md in saf-research/中油計畫.
The Markdown file is the only place to edit; never edit guide.html by hand.

This site is public, so the web copy differs from the Markdown on purpose:
  * e-mail addresses are removed (extensions stay; the official pages linked in the guide list the e-mails),
  * the 待確認清單 section and lines sourced from conversation (口述) are left out.
The build stops if an e-mail address or a mobile number would still be published.
"""
import glob
import html
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.normpath(os.path.join(HERE, '..', 'static', 'suite', 'guide.html'))
SRC_GLOB = os.path.normpath(os.path.join(HERE, '..', '..', '..', '中油計畫', '*_SAF組_儀器檢測與繳費指南.md'))
SKIP_SECTIONS = ('待確認清單',)
EMAIL = r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}'


def public_copy(md):
    out, skip = [], False
    for line in md.split('\n'):
        if line.startswith('## '):
            skip = line[3:].strip() in SKIP_SECTIONS
        if skip or '口述' in line or line.startswith('最後更新：'):
            continue
        # a contact that is only an e-mail becomes a pointer to the official page
        line = re.sub(r'(\| [^|#\d]*?) ' + EMAIL + r' \|', r'\1（聯絡方式見官網） |', line)
        line = re.sub(r'[，,]?\s*' + EMAIL, '', line)
        out.append(line)
    text = '\n'.join(out)
    left = re.findall(EMAIL, text) + re.findall(r'09\d{2}-?\d{3}-?\d{3}', text)
    if left:
        sys.exit(f'STOP: {len(left)} personal contact(s) would be published')
    return text


def slug(t):
    t = re.sub(r'[*`]', '', t).strip().lower()
    return re.sub(r'\s', '-', re.sub(r'[^\w\s-]', '', t))


def inline(t):
    t = html.escape(t, quote=False)

    def link(m):
        text, url = m.group(1), m.group(2).replace('"', '%22')
        ext = '' if url.startswith('#') else ' target="_blank" rel="noopener"'
        return f'<a href="{url}"{ext}>{text}</a>'
    # one level of parentheses is allowed inside the URL, e.g. .../(07)Autochem.pdf
    t = re.sub(r'\[([^\]]+)\]\(((?:[^()\s]|\([^()\s]*\))+)\)', link, t)
    return re.sub(r'\*\*(.+?)\*\*', r'<strong>\1</strong>', t)


def cells(row):
    return [c.strip() for c in row.strip().strip('|').split('|')]


LI = re.compile(r'^(\s*)(-|\d+\.)\s+(.*)$')


def list_html(lines):
    """Nested lists by indentation."""
    root, stack = [], []
    for ln in lines:
        ind, mark, text = LI.match(ln).groups()
        tag = 'ul' if mark == '-' else 'ol'
        while stack and len(ind) < stack[-1][0]:
            root.append(f'</li></{stack.pop()[1]}>')
        if stack and len(ind) == stack[-1][0]:
            root.append('</li>')
        else:
            root.append(f'<{tag}>')
            stack.append((len(ind), tag))
        root.append(f'<li>{inline(text)}')
    while stack:
        root.append(f'</li></{stack.pop()[1]}>')
    return ''.join(root)


def convert(md):
    L, out, toc, i = md.split('\n'), [], [], 0
    while i < len(L):
        ln = L[i]
        if not ln.strip() or ln.strip() == '---':
            i += 1
        elif ln.startswith('#'):
            n = len(ln) - len(ln.lstrip('#'))
            t = ln[n:].strip()
            if n == 2:
                toc.append((slug(t), t))
            out.append(f'<h{n} id="{slug(t)}">{inline(t)}</h{n}>')
            i += 1
        elif ln.startswith('|'):
            rows = []
            while i < len(L) and L[i].startswith('|'):
                rows.append(cells(L[i]))
                i += 1
            head, body = rows[0], rows[2:]
            assert all(len(r) == len(head) for r in body), f'table column mismatch near: {head}'
            for n, r in enumerate(body):  # rows become separate cards on phones, so spell out every 同上
                for k, c in enumerate(r):
                    if c == '同上':
                        assert n, f'同上 in the first row of table: {head}'
                        r[k] = body[n - 1][k]
            h = ''.join(f'<th scope="col">{inline(c)}</th>' for c in head)
            b = ''.join('<tr>' + ''.join(f'<td data-l="{html.escape(re.sub("[*]", "", head[k]))}"><div>{inline(c)}</div></td>'
                                         for k, c in enumerate(r)) + '</tr>' for r in body)
            out.append(f'<div class="tw"><table><thead><tr>{h}</tr></thead><tbody>{b}</tbody></table></div>')
        elif ln.startswith('>'):
            q = []
            while i < len(L) and L[i].startswith('>'):
                q.append(f'<p>{inline(L[i][1:].strip())}</p>')
                i += 1
            out.append(f'<blockquote>{"".join(q)}</blockquote>')
        elif LI.match(ln):
            q = []
            while i < len(L) and LI.match(L[i]):
                q.append(L[i])
                i += 1
            out.append(list_html(q))
        elif re.match(r'^</?(details|summary)', ln):
            out.append(ln)
            i += 1
        else:
            q = []
            while i < len(L) and L[i].strip() and not re.match(r'^(#|\||>|</?details|</?summary)', L[i]) and not LI.match(L[i]):
                q.append(inline(L[i].strip()))
                i += 1
            out.append(f'<p>{"<br>".join(q)}</p>')
    return '\n'.join(out), toc


PAGE = '''<!doctype html>
<!-- generated by tools/build_guide.py from the Markdown guide; do not edit by hand -->
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="robots" content="noindex">
<title>SAF 組 儀器檢測與繳費指南</title>
<style>
:root { --bg:#edf1ef; --surface:#fff; --sunk:#e4eae7; --ink:#15201c; --ink-2:#45524d; --muted:#5f6c67; --line:#d2dad6; --accent:#1d5f74; --soft:#d9e9ee; color-scheme:light; }
* { box-sizing:border-box; }
html { scroll-behavior:smooth; }
@media (prefers-reduced-motion:reduce) { html { scroll-behavior:auto; } }
body { margin:0; background:var(--bg); color:var(--ink); font:15px/1.7 "IBM Plex Sans","Noto Sans TC","PingFang TC","Microsoft JhengHei",system-ui,sans-serif; }
.wrap { max-width:1240px; margin:0 auto; padding:24px 16px 72px; display:grid; grid-template-columns:220px minmax(0,1fr); gap:28px; align-items:start; }
nav { position:sticky; top:16px; font-size:13.5px; display:flex; flex-direction:column; gap:2px; }
nav b { padding:4px 10px; color:var(--muted); font-weight:500; }
nav a { padding:6px 10px; border-radius:6px; color:var(--ink-2); text-decoration:none; line-height:1.45; }
nav a:hover { background:var(--sunk); color:var(--ink); }
main { background:var(--surface); border:1px solid var(--line); border-radius:10px; padding:24px 28px 32px; min-width:0; }
h1 { font-size:23px; line-height:1.35; margin:0 0 4px; }
h2 { font-size:19px; line-height:1.4; margin:44px 0 12px; padding-top:20px; border-top:1px solid var(--line); }
h3 { font-size:16px; margin:28px 0 8px; }
h1,h2,h3 { scroll-margin-top:12px; text-wrap:balance; }
p,li { max-width:75ch; }
p { margin:10px 0; }
ul,ol { margin:10px 0; padding-left:1.5em; }
li { margin:4px 0; }
a { color:var(--accent); text-underline-offset:2px; overflow-wrap:anywhere; }
:focus-visible { outline:2px solid var(--accent); outline-offset:2px; }
.upd { color:var(--muted); font-size:13px; margin:0 0 14px; }
blockquote { margin:14px 0; padding:10px 14px; background:var(--soft); border-radius:8px; }
blockquote p { margin:4px 0; }
.tw { overflow-x:auto; margin:14px 0; border:1px solid var(--line); border-radius:8px; }
table { border-collapse:collapse; width:100%; font-size:14px; line-height:1.55; }
th { text-align:left; background:var(--sunk); font-weight:600; white-space:nowrap; }
th,td { padding:9px 12px; vertical-align:top; border-top:1px solid var(--line); }
thead th { border-top:0; }
td:first-child { font-weight:500; }
details { margin:14px 0; border:1px solid var(--line); border-radius:8px; padding:10px 14px; }
summary { cursor:pointer; font-weight:500; }
@media (max-width:900px) {
  .wrap { grid-template-columns:minmax(0,1fr); gap:14px; padding-top:14px; }
  nav { position:static; }
  main { padding:18px 16px 24px; }
}
@media (max-width:640px) {
  .tw { overflow:visible; border:0; }
  table,tbody,tr,td { display:block; }
  thead { position:absolute; width:1px; height:1px; overflow:hidden; clip-path:inset(50%); }
  tr { border:1px solid var(--line); border-radius:8px; margin:10px 0; padding:6px 0; }
  td { border:0; padding:4px 12px; display:grid; grid-template-columns:6.2em minmax(0,1fr); gap:10px; }
  td::before { content:attr(data-l); color:var(--muted); font-weight:400; font-size:13px; }
}
@media print { nav { display:none; } .wrap { display:block; padding:0; } main { border:0; padding:0; } body { background:#fff; } }
</style>
</head>
<body>
<div class="wrap">
<nav aria-label="目錄"><b>目錄</b>@@TOC@@</nav>
<main>
@@BODY@@
</main>
</div>
</body>
</html>
'''


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else max(glob.glob(SRC_GLOB), default=None)
    if not src:
        sys.exit('STOP: guide Markdown not found')
    md = open(src, encoding='utf-8').read()
    upd = re.search(r'最後更新：(\d{4}-\d{2}-\d{2})', md).group(1)
    body, toc = convert(public_copy(md))
    body = body.replace('</h1>', f'</h1>\n<p class="upd">最後更新：{upd}</p>', 1)
    ids = set(re.findall(r' id="([^"]+)"', body))
    dead = [a for a in re.findall(r'href="#([^"]+)"', body) if a not in ids]
    if dead:
        sys.exit(f'STOP: broken in-page links: {ascii(dead)}')
    nav = ''.join(f'<a href="#{i}">{inline(t)}</a>' for i, t in toc)
    page = PAGE.replace('@@TOC@@', nav).replace('@@BODY@@', body)
    with open(OUT, 'w', encoding='utf-8', newline='\n') as f:
        f.write(page)
    print(f'guide.html written: {len(page.encode("utf-8")) / 1024:.0f} KB, updated {upd}, {len(toc)} sections')
    import audit_suite
    return audit_suite.main()


if __name__ == '__main__':
    sys.exit(main())
