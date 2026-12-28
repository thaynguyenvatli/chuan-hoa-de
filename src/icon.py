from PIL import Image,ImageDraw
S=8;im=Image.new('RGBA',(64*S,64*S),(0,0,0,0));d=ImageDraw.Draw(im)
q=lambda *a:[x*S for x in a]
d.rounded_rectangle(q(8,4,46,60),4*S,fill='white',outline='#44546A',width=2*S)
for i,y in enumerate((14,28,42)):
    d.line(q(13,y+3,16,y+6,21,y-1),fill='#D9432F',width=int(2.6*S),joint='curve')
    d.line(q(25,y+1,40,y+1),fill='#44546A',width=2*S); d.line(q(25,y+6,36,y+6),fill='#9AA5B1',width=2*S)
def pen(pts,c): d.polygon([(x*S,y*S) for x,y in pts],fill=c)
pen([(52,18),(60,26),(38,48),(30,40)],'#2F80D0'); pen([(30,40),(38,48),(26,52)],'#F3D3A4'); pen([(28,46),(32,50),(26,52)],'#333333'); pen([(52,18),(55,15),(63,23),(60,26)],'#E2574C')
im.resize((64,64),Image.LANCZOS).save('icon.png')

im=Image.new('RGBA',(64*S,64*S),(0,0,0,0));d=ImageDraw.Draw(im)
d.arc(q(10,10,54,54),-50,130,fill='#2F80D0',width=7*S); d.arc(q(10,10,54,54),150,290,fill='#2F80D0',width=7*S)
pen([(28,3),(28,24),(43,12)],'#2F80D0'); pen([(33,61),(33,40),(18,50)],'#2F80D0')
im.resize((64,64),Image.LANCZOS).save('update.png')

im=Image.new('RGBA',(64*S,64*S),(0,0,0,0));d=ImageDraw.Draw(im)
d.ellipse(q(6,6,44,44),outline='#44546A',width=5*S,fill='white'); d.line(q(41,41,57,57),fill='#44546A',width=8*S); d.line(q(16,25,23,32,35,18),fill='#2E9E5B',width=5*S,joint='curve')
im.resize((64,64),Image.LANCZOS).save('check.png')
im=Image.new('RGBA',(64*S,64*S),(0,0,0,0));d=ImageDraw.Draw(im)
d.line(q(6,18,20,18,38,46,50,46),fill='#2F80D0',width=6*S,joint='curve'); d.line(q(6,46,20,46,38,18,50,18),fill='#D9432F',width=6*S,joint='curve')
pen([(47,8),(47,28),(60,18)],'#D9432F'); pen([(47,36),(47,56),(60,46)],'#2F80D0')
im.resize((64,64),Image.LANCZOS).save('shuffle.png')
