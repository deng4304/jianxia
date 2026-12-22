import tempfile,os
work=tempfile.TemporaryDirectory()
os.chdir(work.name)
from playwright.sync_api import sync_playwright
from pathlib import Path
import zipfile,io,json
pw=sync_playwright().start()
b=pw.chromium.launch(executable_path=__import__('os').getenv('CHROME'),args=['--no-sandbox'])
p=b.new_page()
p.on('pageerror',lambda e:print('error',e,e.stack[:350]))
p.set_default_timeout(4000)
p.goto(Path(__file__).parent.resolve().joinpath(__import__('os').getenv('APP_DIR','public'),'index.html').as_uri())
print(p.locator('body').inner_text()[:230])
import fitz
from PIL import Image
Image.new('RGB',(100,50),'blue').save('sample.png')
for i in [1,2]:
 d=fitz.open();d.new_page().insert_text((30,40),str(i));d.save(str(i)+'.pdf')
def go(t,m=0,files=None,data=None):
 p.locator('nav button').nth(t).click()
 p.locator('.tabs button').nth(m).click()
 if files:p.set_input_files('#pick',files)
 if data:p.fill('#data',data)
def run(fn):
 p.click('.go');p.wait_for_selector('.go:enabled')
 print(fn,p.inner_text('output')[:90])
 with p.expect_download() as d:p.locator('output a').first.click()
 d.value.save_as(fn)
go(0,1,data='名称\t编号\n衡阳\t001');run('a.xlsx')
go(0,0,'a.xlsx');run('a.json');assert json.load(open('a.json'))[1][1]=='001'
go(1,data='中文文档');run('a.docx')
go(3,0,'a.docx');run('a.txt');assert '中文文档' in Path('a.txt').read_text()
go(2,0,['1.pdf','2.pdf']);run('a.pdf');assert len(fitz.open('a.pdf'))==2
go(2,1,'a.pdf');p.fill('#pages','2');run('b.pdf');assert fitz.open('b.pdf')[0].get_text().strip()=='2'
go(2,2,'a.pdf');run('a.zip');assert len(zipfile.ZipFile('a.zip').namelist())==2
go(2,3,'a.pdf');p.select_option('#rotation',index=1);run('c.pdf');assert fitz.open('c.pdf')[0].rotation==90
go(4,0,'sample.png');run('a.webp');assert Image.open('a.webp').format=='WEBP'
go(5,data='114,0');run('a.csv');assert '500000.000,0.000' in Path('a.csv').read_text()
go(6);p.click('#demo');run('line.json')
go(6,1);p.click('#demo');run('poly.json');assert json.load(open('poly.json'))['properties']['area_m2']>0
Path('示例.txt').write_text('测试');go(7,0,['示例.txt','1.pdf']);run('b.zip')
go(7,1,'b.zip');run('u.txt');assert Path('u.txt').read_text()=='测试'
go(8);p.click('#demo');run('links.json');assert json.load(open('links.json'))==['/files','/help']
p.set_viewport_size({'width':380,'height':780})
assert p.evaluate('document.documentElement.scrollWidth')<=380
b.close();pw.stop()
