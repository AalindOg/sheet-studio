"""Serialize the validated example operations to OOXML without Office.js."""
import json, sys
import xlsxwriter
p=json.load(sys.stdin); title=p['title']; name=title[:31]
wb=xlsxwriter.Workbook(sys.argv[1], {'strings_to_formulas':False,'strings_to_urls':False})
s=wb.add_worksheet(name); s.hide_gridlines(2); s.set_zoom(100); s.set_tab_color('#187254')
s.set_column('A:A',3);s.set_column('B:B',27);s.set_column('C:C',19);s.set_column('D:H',15)
fmt=lambda **k:wb.add_format({'font_name':'Liberation Sans','font_size':11,'font_color':'#16382C','valign':'vcenter',**k})
hero=fmt(font_size=29,bold=True,bg_color='#DDF1E6');sub=fmt(font_color='#385C50',bg_color='#F3F8F5',text_wrap=True)
label=fmt(bold=True,bg_color='#F3F8F5');section=fmt(bold=True,font_size=12,bg_color='#DDF1E6')
money=fmt(num_format='$#,##0')
colors={'money':'$#,##0;($#,##0)','percent':'0%','number':'#,##0.##','text':'@'}
displays={(k,mode):fmt(font_color='#126143',bold=True,font_size=16 if mode=='metric' else 12,bg_color='#DDF1E6' if mode=='metric' else '#EDF8F0',num_format=v) for k,v in colors.items() for mode in ('metric','input')}
s.merge_range('B2:H2',title,hero);s.set_row(1,51)
s.merge_range('B3:H3','SHEET STUDIO   /   EDITABLE EXAMPLE   ·   Illustrative figures',sub);s.set_row(2,24)
for o in p['ops']:
 r=o['row']-1;k=o['kind'];labelText=o['label']
 if k in ('heading','note'):
  s.merge_range(r,1,r,7,o['text'],section if k=='heading' else sub);s.set_row(r,25)
 if k in ('number','slider','input','dropdown','metric'):
  s.write_string(r,1,labelText,label);s.set_row(r,25)
  style=displays[(o.get('format','text'),'metric' if k=='metric' else 'input')]
  if k=='metric':s.write_formula(r,2,o['formula'],style)
  else:s.write(r,2,o['value'],style)
  if k=='dropdown':s.data_validation(r,2,r,2,{'validate':'list','source':o['options'],'error_title':'Choose a scenario','error_message':'Choose a listed scenario.'})
  if k=='dropdown' and title=='Revenue forecast':s.merge_range(r,3,r,7,'Base 1.00×   ·   Stretch 1.15×   ·   Downside 0.85×',sub)
  if k in ('number','slider'):
   s.data_validation(r,2,r,2,{'validate':'decimal','criteria':'between','minimum':o['min'],'maximum':o['max']})
  if k=='slider':
   s.conditional_format(r,2,r,2,{'type':'data_bar','bar_color':'#7FC7A1','min_type':'num','min_value':o['min'],'max_type':'num','max_value':o['max']})
   s.merge_range(r,3,r,7,'Edit this cell to change the model assumption.',sub)
 if k=='table':
  h=o['headers'];rows=o['rows'];s.merge_range(r,1,r,7,labelText,section);s.set_row(r,26)
  s.add_table(r+1,1,r+1+len(rows),len(h),{'style':'Table Style Light 14','columns':[{'header':x} for x in h]})
  for i,rr in enumerate(rows):
   s.set_row(r+2+i,20)
   for j,v in enumerate(rr):
    if isinstance(v,dict):s.write_formula(r+2+i,1+j,v['formula'],money if title=='Revenue forecast' else None)
    else:s.write(r+2+i,1+j,v,money if title=='Revenue forecast' and j else None)
 if k=='chart':
  t=o['source'];a=t['row']+1;b=a+len(t['rows'])-1
  c=wb.add_chart({'type':o['type']});c.set_title({'name':labelText,'name_font':{'size':15,'color':'#16382C'}})
  for j,h in enumerate(t['headers'][1:],2):
   ink=['#29675A','#72BA8B','#487996'][(j-2)%3];stroke={'line':{'color':ink,'width':2.7},'marker':{'type':'circle','size':5,'border':{'color':ink},'fill':{'color':ink}}} if o['type']=='line' else {'fill':{'color':ink},'border':{'none':True}}
   c.add_series({'name':h,'categories':[name,a,1,b,1],'values':[name,a,j,b,j],**stroke})
  c.set_chartarea({'border':{'color':'#D5E5DC'},'fill':{'color':'#FFFFFF'}});c.set_legend({'position':'bottom'})
  c.set_y_axis({'num_format':'$0,"k"' if title=='Revenue forecast' else '#,##0','major_gridlines':{'visible':True,'line':{'color':'#E2ECE6'}}})
  c.set_size({'width':852,'height':270});s.insert_chart(r,1,c)
 if k=='action':s.merge_range(r+1,1,r+1,7,'Offline example: edit inputs directly. Reset is an add-in action.',sub)
s.set_selection('C6' if title=='Revenue forecast' else 'B2');wb.close()
