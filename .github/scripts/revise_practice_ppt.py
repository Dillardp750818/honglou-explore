import io, os, re, json, copy, urllib.request, pathlib, datetime
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from PIL import Image
OUT=pathlib.Path('presentation-review');OUT.mkdir(exist_ok=True)
SOURCE='https://honglou-explore-1911.stoutoffer4.chatgpt.site/presentation/honglou-integrated-24.pptx?rev=subtitle11'
URL='https://dillardp750818.github.io/honglou-explore/?v=2'
data=urllib.request.urlopen(urllib.request.Request(SOURCE,headers={'User-Agent':'Mozilla/5.0'}),timeout=60).read()
prs=Presentation(io.BytesIO(data));old=list(prs.slides);assert len(old)==24
SW,SH=prs.slide_width,prs.slide_height
X=lambda n:int(n/13.333*SW)
Y=lambda n:int(n/7.5*SH)
RED='8B3229';CREAM='F6F0E7';DARK='302F2B';MUTED='746C60';GREEN='3E5C50';LINE='D8CABB'
def box(s,x,y,w,h,fill,stroke=None,radius=False):
 sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,X(x),Y(y),X(w),Y(h))
 sh.fill.solid();sh.fill.fore_color.rgb=RGBColor.from_string(fill)
 if stroke:sh.line.color.rgb=RGBColor.from_string(stroke)
 else:sh.line.fill.background()
 return sh
def text(s,value,x,y,w,h,size=18,color=DARK,bold=False,font='Noto Sans CJK SC',align=None):
 sh=s.shapes.add_textbox(X(x),Y(y),X(w),Y(h));tf=sh.text_frame;tf.clear();tf.word_wrap=True
 tf.margin_left=tf.margin_right=0;tf.margin_top=tf.margin_bottom=0
 for i,line in enumerate(value.split('\n')):
  p=tf.paragraphs[0] if i==0 else tf.add_paragraph();p.text=line;p.font.name=font;p.font.size=Pt(size*(float(SW)/float(Inches(13.333))));p.font.bold=bold;p.font.color.rgb=RGBColor.from_string(color);p.space_after=Pt(7)
  if align is not None:p.alignment=align
 return sh
def picture(s,path,x,y,w,h):
 p=OUT/'screens'/path
 if not p.exists():return
 with Image.open(p) as im:iw,ih=im.size
 scale=min(X(w)/iw,Y(h)/ih);ww=int(iw*scale);hh=int(ih*scale)
 return s.shapes.add_picture(str(p),X(x)+(X(w)-ww)//2,Y(y)+(Y(h)-hh)//2,width=ww,height=hh)
def newslide(label,title,subtitle):
 s=prs.slides.add_slide(min(prs.slide_layouts,key=lambda layout:len(layout.placeholders)));s.background.fill.solid();s.background.fill.fore_color.rgb=RGBColor.from_string(CREAM)
 text(s,label,.55,.30,11.8,.3,11,RED,True)
 text(s,title,.55,.80,12.1,.63,30,RED,True,'Noto Serif CJK SC')
 box(s,.55,1.55,12.2,.016,LINE)
 text(s,subtitle,.55,1.82,12.0,.65,17,MUTED)
 box(s,.55,7.13,12.2,.012,LINE)
 text(s,'红楼探知 · 青年数字文化设计实践',.55,7.23,10,.18,9,MUTED)
 return s
def note(s,t):
 try:s.notes_slide.notes_text_frame.text=t
 except Exception:pass
def pill(s,t,x,y,w=2.5):
 box(s,x,y,w,.40,RED);text(s,t,x+.12,y+.06,w-.24,.25,14,'FFFFFF',True)
def web_button(s,x,y,w=3.0):
 sh=box(s,x,y,w,.45,RED);sh.click_action.hyperlink.address=URL
 t=text(s,'打开线上成果  ↗',x+.15,y+.08,w-.3,.25,15,'FFFFFF',True)
 t.text_frame.paragraphs[0].runs[0].hyperlink.address=URL
def replace_text(slide,old_text,new_text):
 for sh in slide.shapes:
  if not sh.has_text_frame:continue
  for p in sh.text_frame.paragraphs:
   for r in p.runs:
    if old_text in r.text:
     previous=r.text;r.text=previous.replace(old_text,new_text)
     if len(r.text)>len(previous)*1.4 and r.font.size:r.font.size=Pt(max(12,r.font.size.pt*.9))
def refresh_pictures(slide,files):
 area=SW*SH
 pics=[s for s in slide.shapes if s.shape_type==13 and s.width*s.height<area*.82]
 pics=sorted(pics,key=lambda p:p.width*p.height,reverse=True)[:len(files)]
 pics=sorted(pics,key=lambda p:(round(p.left/X(.5)),p.top))
 for sh,filename in zip(pics,files):
  l,t,w,h=sh.left,sh.top,sh.width,sh.height;el=sh._element;parent=el.getparent();index=parent.index(el)
  p=OUT/'screens'/filename
  if not p.exists():continue
  with Image.open(p) as im:iw,ih=im.size
  scale=min(w/iw,h/ih)
  new=slide.shapes.add_picture(str(p),int(l+(w-iw*scale)/2),int(t+(h-ih*scale)/2),width=int(iw*scale),height=int(ih*scale))
  parent.remove(new._element);parent.insert(index,new._element);parent.remove(el)
# Update only obsolete product descriptions and screenshots. Original research photos are retained.
replace_text(old[17],'6道挑战题  1张学习卡','20道题库 · 每轮6题')
replace_text(old[17],'创新成果：《红楼探知》','核心成果：《红楼探知》')
replace_text(old[19],'阅读说明或检索问题','阅读史料、时间轴或检索问题')
replace_text(old[21],'规则推荐把错题连接到回看内容，帮助巩固理解。','20题题库支持随机6题、分类练习与错题重练。')
replace_text(old[22],'热点、作答、检索、下载流程','热点、史料、作答、检索与卡片导出')
replace_text(old[22],'手机主要页面与本机记录保存','桌面页面、卡片导出与本机记录保存')
refresh_pictures(old[17],['home.png'])
refresh_pictures(old[20],['scene.png','ask.png'])
refresh_pictures(old[21],['results.png','record.png','learning-card.png'])
for s in old:
 for sh in list(s.shapes):
  if not sh.has_text_frame:continue
  for p in sh.text_frame.paragraphs:
   for r in p.runs:
    if r.hyperlink.address and 'honglou-explore-1911' in r.hyperlink.address:r.hyperlink.address=URL
for sh in list(old[23].shapes):
 if sh.has_text_frame and ('honglou-explore-1911.stoutoffer4.chatgpt.site' in sh.text or '打开《红楼探知》在线体验' in sh.text):
  sh._element.getparent().remove(sh._element)
replace_text(old[23],'本组实践总结；网页已公开，无需登录即可访问','本组实践总结；线上体验入口与操作演示见前部成果展示')
# Six new, purpose-specific pages.
overview=newslide('成果先行 / 实践成果总览','我们把实地调研，做成了一份可探索的线上成果','从红楼现场出发，形成“探索—理解—检验—记录”的学习体验。')
picture(overview,'explore.png',6.55,2.63,6.1,3.85)
for num,label,x,y in [('04','主题场景',.65,2.73),('12','互动热点',3.45,2.73),('20','题库·每轮6题',.65,4.30),('06','史料图集',3.45,4.30)]:
 text(overview,num,x,y,2.3,.7,39,RED,True,'Noto Serif CJK SC');text(overview,label,x,y+.78,2.5,.4,16,MUTED)
text(overview,'同时提供6个时间节点、知识库检索、收藏笔记与学习卡。',.65,6.38,9.3,.38,16,DARK)
web_button(overview,10.05,6.37,2.55)
note(overview,'开场先交代做成了什么。数字均为当前网页功能数量，不是访问量、问卷人数或学习成效。')
archives=newslide('成果展示 / 时间与证据','从时间轴到史料图集，让探索有据可循','把历史节点与可追溯的文献图像连接起来。')
picture(archives,'timeline.png',.65,2.55,5.9,3.45);picture(archives,'archives.png',6.82,2.55,5.85,3.45)
pill(archives,'6个历史节点',.65,6.10,2.7);pill(archives,'6份史料 · 可放大阅读',6.82,6.10,4.1)
text(archives,'1894—1912：组织发展、武昌首义与共和探索。',.65,6.62,5.9,.34,14)
text(archives,'区分照片与文献，保留来源与史料阅读任务。',6.82,6.62,5.85,.34,14)
note(archives,'本页补充前版PPT未充分呈现的当前成果。网页默认场景为主题插画，档案图像另有明确来源。')
demo=newslide('成果演示 / 真实网页操作','让成果自己说话：操作演示','从一个场景进入知识，再通过作答、回看和记录延续学习。')
movie=OUT/'honglou-demo.mp4'
if movie.exists():
 demo.shapes.add_movie(str(movie),X(3.0),Y(2.42),X(7.34),Y(4.13),poster_frame_image=str(OUT/'screens'/'home.png'),mime_type='video/mp4')
else:
 box(demo,1.0,2.5,11.3,3.8,'E9DFD0');text(demo,'在此插入操作演示视频',2.0,4.05,9.3,.6,29,RED,True,align=PP_ALIGN.CENTER)
web_button(demo,9.64,6.68,3.0)
text(demo,'场景探索 → 史料阅读 → 知识挑战 → 学习记录',.7,6.75,8.5,.3,15,MUTED)
note(demo,'本页视频为真实网页演示操作，所示进度及作答属于演示数据，不是受访者数据。若软件无法播放内嵌视频，可使用配套MP4或打开网页。')
logic=newslide('设计转化 / 学习闭环','每项功能，回应一条调研中发现的线索','先呈现成果，再说明：为什么要这样组织内容与交互。')
steps=[
('空间入口','建筑、会议厅、地图与办公空间','由实拍观察提炼主题场景'),
('线索展开','热点、展签与史料对照','区分史实、观察与设计分析'),
('理解检验','知识挑战与作答解析','把阅读转化为一次具体判断'),
('反馈回看','错题重练与相关场景','把反馈连接到继续学习的入口'),
('形成记录','收藏、笔记与个人学习卡','留下操作记录与自己的思考')]
for i,(title,body,why) in enumerate(steps):
 x=.65+i*2.48;box(logic,x,2.85,2.25,2.80,'EDE4D6')
 text(logic,title,x+.18,3.07,1.9,.42,20,RED,True)
 text(logic,body,x+.18,3.77,1.9,1.0,16,DARK)
 text(logic,why,x+.18,5.95,2.1,.72,14,MUTED)
 if i<4:text(logic,'→',x+2.27,4.0,.23,.4,20,RED,True)
note(logic,'此页展示设计逻辑，不重复介绍每个按钮。重点是说明功能怎样从现场调研线索转化而来。')
iteration=newslide('成果迭代 / 前版到当前版','成果继续完善：从单轮答题到多模块学习','以已实现的变化说明迭代，而不把计划中的功能写成完成成果。')
box(iteration,.65,2.7,5.7,3.8,'EDE4D6');box(iteration,6.9,2.7,5.7,3.8,'E8E9DF')
pill(iteration,'前版PPT的成果口径',.9,2.97,4.7);pill(iteration,'当前线上成果',7.15,2.97,4.7)
text(iteration,'场景热点与知识库检索\n6道挑战题\n答题反馈与个人学习卡',.95,3.75,5.0,1.85,22,DARK)
text(iteration,'20道题库，每轮随机6题\n分类练习、错题重练与解析\n6个时间节点、6份史料\n收藏、阅读笔记与记录导出',7.2,3.67,4.95,2.3,21,DARK)
text(iteration,'本地知识库检索，尚未接入生成式AI；不等同于跨设备账号系统。',.7,6.70,12.0,.3,14,MUTED)
note(iteration,'对照的是旧PPT与当前网页的实际功能口径。不要将此页描述为用户效果对比试验。')
future=newslide('后续完善 / 从可演示走向真实使用','下一步：让成果接受真实使用情境的检验','把功能检查、真实试用和长期内容维护分开推进。')
priorities=[
('01','内容与照片核对','补充清晰调研原图，核对场景、展签与史料；持续补充可追溯内容。'),
('02','邀请同学真实试用','观察能否找到知识、看懂解析与完成记录；依据真实反馈修订界面。'),
('03','持续迭代与传播','完善手机端体验与学习路径，扩展题库，并明确示意插画和历史材料的区别。')]
for i,(num,title,body) in enumerate(priorities):
 y=2.75+i*1.27;text(future,num,.72,y,.75,.6,33,RED,True,'Noto Serif CJK SC')
 text(future,title,1.76,y,10.5,.4,22,RED,True);text(future,body,1.76,y+.48,10.4,.6,17,DARK)
note(future,'这些是后续计划。当前没有问卷或访谈统计，不编造传播量或学习提升百分比。')
# Reorder: 8 pages of outcomes, followed by original fieldwork, then design and reflection.
ordered=[old[0],overview,old[17],old[19],old[20],old[21],archives,demo]+old[1:17]+[old[18],logic,iteration,old[22],future,old[23]]
assert len(ordered)==30 and len(set(id(s) for s in ordered))==30
sldids=list(prs.slides._sldIdLst);idmap={id(s):e for s,e in zip(prs.slides,sldids)}
for e in list(prs.slides._sldIdLst):prs.slides._sldIdLst.remove(e)
for s in ordered:prs.slides._sldIdLst.append(idmap[id(s)])
newset={id(s) for s in (overview,archives,demo,logic,iteration,future)}
for num,s in enumerate(prs.slides,1):
 for sh in s.shapes:
  if not sh.has_text_frame:continue
  if sh.top<SH*.22:
   for p in sh.text_frame.paragraphs:
    for r in p.runs:
     if re.match(r'^\d{2}\s{1,}',r.text):r.text=re.sub(r'^\d{2}',f'{num:02d}',r.text,count=1)
  if sh.top>SH*.82 and sh.left>SW*.78 and re.fullmatch(r'\d{2}',sh.text.strip()):
   for p in sh.text_frame.paragraphs:
    for r in p.runs:r.text=f'{num:02d}'
 if id(s) in newset:text(s,f'{num:02d}',12.35,7.23,.35,.18,10,RED,True)
# Current-source notes added to the front product display slides.
for s in (old[17],old[19],old[20],old[21]):
 note(s,'成果已前置；按当前公开网页核对功能。链接：'+URL+'。问答为本地关键词知识库检索；学习进度为演示操作记录，不是调查统计。')
prs.core_properties.title='红楼探知：成果前置版实践汇报'
prs.core_properties.subject='实地调研、历史学习与数字文化设计实践'
prs.core_properties.comments='保留原24页的调研照片与史料，前置成果，补充6页，更新实际功能与网址。'
target=OUT/'honglou-results-first-30.pptx';prs.save(target)
check=Presentation(target);assert len(check.slides)==30
alltext='\n'.join(sh.text for s in check.slides for sh in s.shapes if sh.has_text_frame)
product_text='\n'.join(sh.text for sh in check.slides[2].shapes if sh.has_text_frame)
assert '20道题库' in product_text and '6道挑战题' not in product_text, product_text
assert 'honglou-explore-1911.stoutoffer4.chatgpt.site' not in alltext
assert '20道题库' in alltext and '6份史料' in alltext
assert (OUT/'honglou-demo.mp4').exists()
# The original fieldwork/photo slides are preserved; only header/footer page numbers changed.
mapping=[]
for n,s in enumerate(ordered,1):
 original=next((i+1 for i,p in enumerate(old) if p is s),None)
 mapping.append({'new_page':n,'original_page':original,'title':' / '.join([sh.text.replace('\n',' ')[:80] for sh in s.shapes if sh.has_text_frame][:2])})
(OUT/'revision-map.json').write_text(json.dumps(mapping,ensure_ascii=False,indent=2),encoding='utf-8')
(OUT/'README.md').write_text('# 红楼探知 成果前置版\n\n共30页。第2—8页优先展示成果、功能和真实操作演示，第9页起展开调研与史料，最后说明设计转化、验证与完善。\n\n- honglou-results-first-30.pptx：可编辑汇报文件，含操作视频。\n- honglou-demo.mp4：独立播放的真实网页操作演示。\n- honglou-results-first-30.pdf：静态预览，视频不播放。\n\n保留原24页中的调研照片、历史图像与封面。更新20题题库、每轮6题、时间轴、史料图集及当前网页链接。没有新增成员分工，没有编造用户数据。\n',encoding='utf-8')
print('PRESENTATION_OK',len(check.slides),'pages',target.stat().st_size,'bytes')
print('PAGE_MAPPING',json.dumps(mapping,ensure_ascii=False))
