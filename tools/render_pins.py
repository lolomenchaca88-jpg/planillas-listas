"""Renderiza marketing/anuncios/*.dc.html a PNG en docs/img/ads/. Requiere: npm i @fontsource/inter@5 @fontsource/space-grotesk@5 (en la carpeta tools/) y playwright."""
import re,pathlib,sys
from playwright.sync_api import sync_playwright
T=pathlib.Path(__file__).parent; R=T.parent
fonts=''.join(f'<link rel="stylesheet" href="{T}/node_modules/@fontsource/{f}.css">' for f in ['inter/400','inter/600','inter/700','space-grotesk/500','space-grotesk/700'])
names=sys.argv[1:] or [p.stem.replace('.dc','') for p in (R/'marketing/anuncios').glob('*.dc.html')]
with sync_playwright() as p:
  b=p.chromium.launch()
  for n in names:
    s=(R/f'marketing/anuncios/{n}.dc.html').read_text()
    w,h=map(int,re.search(r'width:(\d+)px;height:(\d+)px',s).groups())
    style=re.search(r'<style>(.*?)</style>',s,re.S).group(1); body=re.search(r'</helmet>(.*?)</x-dc>',s,re.S).group(1)
    f=T/f'_{n}.html'; f.write_text(f'<!doctype html><html><head><meta charset="utf-8">{fonts}<style>{style}*{{animation:none!important}}</style></head><body>{body}</body></html>')
    pg=b.new_page(viewport={'width':w,'height':h}); pg.goto('file://'+str(f)); pg.wait_for_timeout(800)
    pg.screenshot(path=str(R/f'docs/img/ads/{n}.png')); f.unlink(); print('ok',n)
  b.close()
