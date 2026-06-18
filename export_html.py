# -*- coding: utf-8 -*-
"""Export a standalone timetable .html for a given student from tt_data.json.
Usage:  python export_html.py "Varad Patel"
Produces output identical to the app's "Download HTML" button.
"""
import json, sys, re, os

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = json.load(open(os.path.join(BASE, 'tt_data.json'), encoding='utf-8'))

TT_CSS = """
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Segoe UI', Arial, sans-serif; background: #eef1f6; padding: 24px; }
  h1 { text-align: center; font-size: 20px; color: #1a2a4a; margin-bottom: 5px; letter-spacing: 0.5px; }
  .subtitle { text-align: center; font-size: 13px; color: #5a6a8a; margin-bottom: 20px; }
  .timetable-wrapper { overflow-x: auto; }
  table { border-collapse: collapse; width: 100%; min-width: 900px; background: white;
    border-radius: 10px; overflow: hidden; box-shadow: 0 2px 16px rgba(0,0,0,0.10); border: 2.5px solid #b0bcd4; }
  th, td { border: 2.5px solid #b0bcd4; text-align: center; vertical-align: middle; }
  thead th { background: #1a2a4a; color: white; font-size: 11px; font-weight: 600; padding: 10px 6px;
    line-height: 1.4; white-space: nowrap; border-color: #2e4070; }
  thead th.day-header { background: #111d33; font-size: 13px; width: 60px; }
  td.day-label { background: #1a2a4a; color: white; font-weight: 700; font-size: 13px; width: 60px;
    padding: 8px 4px; border-color: #2e4070; }
  td.cell { padding: 0; width: 130px; height: 72px; background: #f7f9fc; }
  .cell-inner { display: flex; flex-direction: column; height: 100%; }
  .cell-top { flex: 1; display: flex; align-items: center; justify-content: center; padding: 5px 6px;
    font-size: 10.5px; font-weight: 700; line-height: 1.3; color: #1a2a4a; border-bottom: 1px solid #d8e0ee; }
  .cell-bottom { flex: 0 0 auto; display: flex; align-items: center; justify-content: center; padding: 3px 6px;
    font-size: 9.5px; color: #4a5a7a; line-height: 1.3; min-height: 26px; }
  td.break { background: #e4e9f2; color: #6a7a9a; font-size: 11px; font-style: italic; font-weight: 500; padding: 5px; height: 28px; }
  td.st-cell { background: #dde3ef; color: #6a7a9a; font-size: 11px; font-style: italic; padding: 4px; height: 28px; }
  td.cell.selfstudy { background: #f0f2f7; }
  td.cell.selfstudy .cell-top { color: #6a7a9a; font-weight: 500; font-style: italic; }
  td.cell.selfstudy .cell-bottom { color: #8a9ab8; font-style: italic; }
  td.cell.playtime .cell-top { color: #1a2a4a; font-weight: 500; }
"""

def esc(x):
    return (x or '').replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

def build_table(name):
    st = DATA['students'][name]
    head = '<thead><tr><th class="day-header">Day</th>'
    for sl in DATA['slots']:
        head += '<th>%s<br><span style="font-weight:400;font-size:10px;">%s</span></th>' % (esc(sl['label']), esc(sl['sub']))
    head += '</tr></thead>'
    body = '<tbody>'
    for di, row in enumerate(st['grid']):
        body += '<tr><td class="day-label">Day %d</td>' % (di + 1)
        for c in row:
            t = c['t']
            if t == 'st':
                body += '<td class="st-cell">ST</td>'; continue
            if t == 'break':
                body += '<td class="break">%s</td>' % esc(c['label']); continue
            cls = 'cell'; top = esc(c['subject']); bottom = ''
            if t == 'class':
                bottom = esc(c['teacher']) + ' &bull; ' + esc(c['venue'])
            elif t == 'self':
                cls = 'cell selfstudy'; bottom = esc(c['venue'])
            elif t == 'play':
                cls = 'cell playtime'; bottom = esc(c.get('venue')) or '&mdash;'
            else:
                bottom = esc(c['venue'])
            body += ('<td class="%s"><div class="cell-inner"><div class="cell-top">%s</div>'
                     '<div class="cell-bottom">%s</div></div></td>') % (cls, top, bottom)
        body += '</tr>'
    body += '</tbody>'
    return '<table>' + head + body + '</table>'

def build_doc(name):
    st = DATA['students'][name]
    home = st.get('home', '')
    return ('<!DOCTYPE html>\n<html lang="en">\n<head>\n<meta charset="UTF-8">\n<title>'
            + esc(name) + ' &ndash; Grade 11 Timetable</title>\n<style>' + TT_CSS + '</style>\n</head>\n<body>\n'
            + '<h1>' + esc(name) + ' &mdash; Grade 11 Timetable</h1>\n'
            + '<p class="subtitle">Homeroom: ' + esc(home) + ' &nbsp;|&nbsp; IB Diploma Programme</p>\n'
            + '<div class="timetable-wrapper">\n' + build_table(name) + '\n</div>\n'
            + '<p style="text-align:center;margin-top:14px;font-size:10px;color:#9aa5b8;">'
            + 'Subjects, batches, teachers &amp; venues reflect ' + esc(name) + '’s assigned groups</p>\n'
            + '</body>\n</html>')

if __name__ == '__main__':
    name = ' '.join(sys.argv[1:]).strip() or 'Varad Patel'
    if name not in DATA['students']:
        matches = [n for n in DATA['students'] if name.lower() in n.lower()]
        print('Not found. Did you mean:', matches[:8]); sys.exit(1)
    out = os.path.join(BASE, re.sub(r'[^A-Za-z0-9]+', '_', name) + '_Timetable.html')
    open(out, 'w', encoding='utf-8').write(build_doc(name))
    print('Wrote', out)
