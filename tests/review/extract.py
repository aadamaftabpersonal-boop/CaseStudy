import sys
from pptx import Presentation
p=Presentation('ICC27_Flipkart_Solution.pptx')
def walk(shs):
    for s in shs:
        if s.shape_type==6: yield from walk(s.shapes)
        else: yield s
for i,s in enumerate(p.slides,1):
    print(f'\n===== SLIDE {i}')
    for sh in walk(s.shapes):
        if sh.has_text_frame and sh.text_frame.text.strip(): print('-',sh.text_frame.text.replace('\n',' / '))
        if getattr(sh,'has_table',False) and sh.has_table:
            for r in sh.table.rows: print('  T|',' | '.join(c.text for c in r.cells))
        if getattr(sh,'has_chart',False) and sh.has_chart:
            for pl in sh.chart.plots:
                print('  CHART',list(pl.categories))
                for se in pl.series: print('    ',se.name,list(se.values))
    if s.has_notes_slide: print('NOTES:',s.notes_slide.notes_text_frame.text)
