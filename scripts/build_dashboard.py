import json,html
d=json.load(open('data.json'))
P=d['proposals'];c=lambda s:sum(p['status']==s for p in P)
col={'pending':'#F2A33A','approved':'#1FA86B','rejected':'#999'}
nm={'pending':'승인 대기','approved':'승인 완료','rejected':'반려'}
def card(p):
    return f'''<div class="card" style="border-left:6px solid {col[p['status']]}"><b>{p['id']}</b> {p['type']} · {nm[p['status']]}<div>{html.escape(p['title'])}</div><small>{html.escape(p['detail'])}</small></div>'''
cols=''.join(f'<div><h2>{nm[s]} ({c(s)})</h2>'+''.join(card(p) for p in P if p['status']==s)+'</div>' for s in ['pending','approved','rejected'])
open('dashboard.html','w').write(f'<!doctype html><meta charset=utf-8><title>녹음 업무 대시보드</title><body>{cols}</body>')
