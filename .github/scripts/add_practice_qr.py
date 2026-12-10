import io,json,pathlib,zipfile,hashlib
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import qrcode,qrcode.image.svg,zxingcpp,numpy as np
from PIL import Image
OUT=pathlib.Path('presentation-review');P=OUT/'honglou-results-first-30.pptx'
URL='https://dillardp750818.github.io/honglou-explore/?v=2'
raw=P.read_bytes();prs=Presentation(io.BytesIO(raw));assert len(prs.slides)==30
SW,SH=prs.slide_width,prs.slide_height
X=lambda n:int(n/13.333*SW);Y=lambda n:int(n/7.5*SH);S=float(SW)/float(Inches(13.333))
def signature(s):
 return [(int(sh.shape_type),sh.left,sh.top,sh.width,sh.height,sh.text if sh.has_text_frame else '') for sh in s.shapes]
before=[signature(s) for s in prs.slides]
qr=qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M,box_size=24,border=5)
qr.add_data(URL);qr.make(fit=True)
im=qr.make_image(fill_color='#241F1B',back_color='white').convert('RGB')
im.save(OUT/'honglou-qr.png')
qr.make_image(image_factory=qrcode.image.svg.SvgPathImage).save(OUT/'honglou-qr.svg')
decoded=zxingcpp.read_barcode(np.asarray(im))
assert decoded and decoded.text==URL,'Generated QR does not decode to the supplied URL'
slide=prs.slides[7]
def textbox(value,x,y,w,h,size=15,bold=False,align=None):
 sh=slide.shapes.add_textbox(X(x),Y(y),X(w),Y(h));tf=sh.text_frame;tf.clear();tf.word_wrap=True
 tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0;p=tf.paragraphs[0];p.text=value
 p.font.name='Noto Sans CJK SC';p.font.size=Pt(size*S);p.font.bold=bold;p.font.color.rgb=RGBColor.from_string('8B3229')
 if align is not None:p.alignment=align
 return sh
movies=[]
for sh in list(slide.shapes):
 if abs(sh.left-X(9.64))<X(.03) and abs(sh.top-Y(6.68))<Y(.03):
  sh._element.getparent().remove(sh._element);continue
 if sh._element.xpath('.//a:videoFile'):
  sh.left=X(.65);sh.top=Y(2.58);sh.width=X(7.35);sh.height=Y(4.134375);movies.append(sh)
 if sh.has_text_frame:
  if sh.text=='让成果自己说话：操作演示':
   for p in sh.text_frame.paragraphs:
    for r in p.runs:r.text=r.text.replace('让成果自己说话：操作演示','操作演示与在线体验')
  elif sh.text=='从一个场景进入知识，再通过作答、回看和记录延续学习。':
   for p in sh.text_frame.paragraphs:
    for r in p.runs:r.text=r.text.replace('从一个场景进入知识，再通过作答、回看和记录延续学习。','左侧观看真实操作演示，右侧扫码进入网页，继续探索与记录。')
  elif sh.text.startswith('场景探索 → 史料阅读'):
   sh.left=X(.65);sh.top=Y(2.29);sh.width=X(7.35);sh.height=Y(.25)
   for p in sh.text_frame.paragraphs:
    for r in p.runs:r.font.size=Pt(12*S)
  elif '打开线上成果' in sh.text:
   sh._element.getparent().remove(sh._element)
 elif abs(sh.left-X(9.64))<X(.03) and abs(sh.top-Y(6.68))<Y(.03):
  sh._element.getparent().remove(sh._element)
assert len(movies)==1,'Expected one existing embedded video'
textbox('扫码体验《红楼探知》',8.55,2.29,4.0,.36,19,True,PP_ALIGN.CENTER)
slide.shapes.add_picture(str(OUT/'honglou-qr.png'),X(8.73),Y(2.73),width=X(3.55),height=Y(3.55))
textbox('手机扫码 · 无需登录',8.55,6.36,4.0,.32,14,False,PP_ALIGN.CENTER)
link=textbox('网页链接：'+URL,.65,6.86,12.0,.26,13.5)
for p in link.text_frame.paragraphs:
 for r in p.runs:
  r.hyperlink.address=URL;r.font.color.rgb=RGBColor.from_string('8B3229');r.font.underline=True
slide.notes_slide.notes_text_frame.text='左侧为已录制的网页操作演示，右侧大二维码指向 '+URL+'。二维码和可点击链接均使用用户提供的完整地址。保持30页及其他页面不变。'
prs.save(P)
check=Presentation(P);assert len(check.slides)==30
for i,s in enumerate(check.slides):
 if i!=7:assert signature(s)==before[i],f'Unexpected change on slide {i+1}'
with zipfile.ZipFile(io.BytesIO(raw)) as z1,zipfile.ZipFile(P) as z2:
 for n in z1.namelist():
  if n.startswith('ppt/media/'):
   assert z2.read(n)==z1.read(n),f'Existing media changed: {n}'
assert URL in '\n'.join(sh.text for sh in check.slides[7].shapes if sh.has_text_frame)
report={'slide':8,'url':URL,'generatedQrDecoded':True,'slideCount':30,'otherSlidesUnchanged':True,'existingMediaUnchanged':True,'qrPixels':im.size}
(OUT/'qr-check.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
readme=OUT/'README.md';readme.write_text(readme.read_text(encoding='utf-8')+'\n\n第8页已加入大二维码和完整、可点击的网址。honglou-qr.png 与 honglou-qr.svg 为独立二维码文件。\n',encoding='utf-8')
print('QR_SOURCE_DECODE_OK',URL)
print('QR_SLIDE_OK',json.dumps(report,ensure_ascii=False))
