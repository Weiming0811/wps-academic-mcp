import sys,os,json,subprocess as sp
from pathlib import Path
from PIL import Image
import tempfile
# Run with the Origin adapter's interpreter and the installed run.py path.
# All files belong to this test, no desktop project is attached.
folder=Path(tempfile.mkdtemp(prefix='origin-check-'))
print('Origin test output:',folder,flush=True)
path=folder/'图表验证.opju'
png=folder/'图表验证.png'
proc=sp.Popen([sys.executable,'-I','-B',sys.argv[1]],stdin=sp.PIPE,stdout=sp.PIPE,text=True,encoding='utf8')
def rpc(op,**args):
 msg={'jsonrpc':'2.0','id':1,'method':op,'params':args}
 proc.stdin.write(json.dumps(msg)+'\n');proc.stdin.flush()
 while True:
  line=proc.stdout.readline()
  assert line,'mcp failed'
  res=json.loads(line)
  if 'id' in res:break
 return res['result']

def call(name,fail=False,**args):
 r=rpc('tools/call',name=name,arguments=args)
 t=r['content'][0]['text']; print(name,t[:225],flush=True)
 assert bool(r.get('isError'))==fail,t
 return t
try:
 print(rpc('initialize',protocolVersion='2025-03-26',capabilities={},clientInfo={'name':'audit','version':'1.0'})['serverInfo'],flush=True)
 proc.stdin.write(json.dumps(dict(jsonrpc='2.0',method='notifications/initialized'))+'\n');proc.stdin.flush()
 print('count',len(rpc('tools/list')['tools']),flush=True)
 names=dict(book_name='DataTest',sheet_name='Test1')
 call('create_worksheet',**names)
 call('list_worksheets')
 call('set_worksheet_data',**names,columns='[[1,2],[1]]',fail=True)
 cols=[[1,2,3,4],[1,2,4,5],[4,3,2,1]]
 call('set_worksheet_data',**names,columns=json.dumps(cols),column_names='X,测量,对比')
 assert json.loads(call('get_worksheet_data',**names))['columns']==cols
 opts=dict(graph_name='FigTest',data_book='DataTest',data_sheet='Test1',x_col=1,plot_type='line')
 call('create_graph',**opts,y_col=2)
 call('add_plot_to_graph',**opts,y_col=3)
 call('set_axis_labels',graph_name='FigTest',x_label='时间 / s',y_label='位置 / m')
 call('set_graph_font',graph_name='FigTest',font_name='SimSun',font_size=18)
 call('save_project',file_path=str(path))
 call('load_project',file_path=str(path))
 assert json.loads(call('get_worksheet_data',**names))['columns']==cols
 assert 'FigTest' in call('list_worksheets')
 call('export_graph',graph_name='NoSuchGraph',file_path=str(png),fail=True)
 call('export_graph',graph_name='FigTest',file_path=str(png),width=1350,height=1000,dpi=450)
 with Image.open(png) as im:
  print('png',im.size,im.info.get('dpi'));assert im.size==(1350,1000) and abs(im.info['dpi'][0]-450)<1
  im.thumbnail((510,410));im.save(folder/'thumb.png')
 call('export_all_graphs',output_dir=str(folder))
 assert (folder/'FigTest.png').stat().st_size>0
 call('export_graph',graph_name='FigTest',file_path=str(folder/'labels.svg'),format='svg')
 svg=(folder/'labels.svg').read_text(encoding='utf-8-sig')
 assert '时间' in svg and '位置' in svg
finally:
 proc.stdin.close()
 proc.wait(timeout=30)
