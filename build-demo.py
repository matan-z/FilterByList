from PIL import Image, ImageDraw, ImageFont
from pathlib import Path

root=Path(__file__).resolve().parent
out=root/'docs'/'filter-by-list-demo.gif'
out.parent.mkdir(exist_ok=True)
normal='C:/Windows/Fonts/segoeui.ttf'
bold='C:/Windows/Fonts/segoeuib.ttf'
def f(n, b=False): return ImageFont.truetype(bold if b else normal,n)
frames=[]; durations=[]
items=['Apple','Carrot','Orange','●']
results=['Missing','●','','====================','Found','Apple','Carrot','Orange','','====================','1   OK   Apple','2   OK   Carrot','3   OK   Orange','4   X     ●']
def make(step, heading, values=(), result=None, scroll=0, checked=False, focus=None, notepad=False):
    im=Image.new('RGB',(1000,720),'#f5f8f6'); d=ImageDraw.Draw(im)
    d.text((28,14),f'{step:02d}  {heading}',font=f(24,True),fill='#174d38')
    d.text((30,52),'Filter by List  •  Example workflow',font=f(14),fill='#61786d')
    d.rectangle((0,84,999,719),fill='#ffffff')
    d.rectangle((0,84,559,117),fill='#e5eee9')
    d.text((14,89),'Example.xlsx   -   Excel',font=f(15,True),fill='#25583f')
    d.rectangle((0,118,559,146),fill='#f4f5f4')
    for x,t in [(45,'A'),(190,'B'),(330,'C')]: d.text((x,120),t,font=f(14),fill='#555555')
    rows=[('Product','Category','Qty'),('Apple','Fruit','12'),('Carrot','Vegetable','8'),('Orange','Fruit','15'),('Tomato','Vegetable','9'),('Apple','Fruit','7'),('Orange','Fruit','5')]
    if step>=4: rows=[rows[i] for i in (0,1,2,3,5,6)]
    for i in range(20):
        y=147+i*27
        for x in (0,40,185,325,420,560): d.line((x,y,x,y+27),fill='#d7dedb')
        d.line((0,y+27,560,y+27),fill='#d7dedb')
        if i<len(rows):
            d.text((10,y+3),str(i+1),font=f(13),fill='#777777')
            for x,s in zip((46,190,330),rows[i]): d.text((x,y+3),s,font=f(14,i==0),fill='#22382d')
    if step==1: d.rectangle((40,174,185,255),outline='#168355',width=3)
    d.rounded_rectangle((567,98,981,688),radius=4,fill='#f2f7f4',outline='#8b9c92',width=2)
    d.rectangle((568,99,980,132),fill='#fff')
    d.text((580,104),'Filter by List',font=f(14),fill='#283d32')
    d.text((948,104),'×',font=f(15),fill='#283d32')
    d.text((586,142),'Filter by List',font=f(20,True),fill='#304d3d')
    d.text((586,177),'Uses the active workbook',font=f(13),fill='#647a6d')
    d.text((586,206),'Values to filter',font=f(14,True),fill='#304d3d')
    d.text((586,229),'Enter or paste one value per line',font=f(13),fill='#304d3d')
    d.rectangle((587,252,960,382),fill='#fff',outline='#8f9d94')
    for i,v in enumerate(values): d.text((598,258+i*22),v,font=f(14),fill='#263c30')
    for y,label,color in [(394,'Remove duplicates and blanks','#e3eee7'),(433,'Filter selected column','#1d7650'),(472,'Clear filters','#e3eee7')]:
        d.rectangle((587,y,960,y+32),fill=color,outline='#9aad9f')
        bbox=d.textbbox((0,0),label,font=f(14,True)); x=774-(bbox[2]-bbox[0])/2
        d.text((x,y+5),label,font=f(14,True),fill='#fff' if y==433 else '#345344')
    d.text((586,514),'Filter results',font=f(14,True),fill='#304d3d')
    d.rectangle((587,538,960,626),fill='#fff',outline='#8f9d94')
    show=result if result is not None else ['No results yet.']
    for i,s in enumerate(show[scroll:scroll+4]): d.text((598,541+i*20),s,font=f(13),fill='#263c30')
    if result:
        d.rectangle((946,539,959,625),fill='#f0f3f1')
        y=541+int(scroll/max(1,len(result)-4)*55)
        d.rectangle((949,y,956,y+25),fill='#a6b9ad')
    d.rectangle((590,640,603,653),outline='#71877a',fill='#fff')
    if checked: d.line((592,646,596,650,602,641),fill='#176343',width=2)
    d.text((610,635),'Also open results in Notepad',font=f(13),fill='#304d3d')
    d.rectangle((587,663,960,684),fill='#e3eee7',outline='#9aad9f')
    d.text((753,662),'Close',font=f(13),fill='#345344')
    if focus:
        x,y=focus; d.ellipse((x-17,y-17,x+17,y+17),fill='#b9e4f1',outline='#62b6d0',width=2)
        d.polygon([(x-5,y-10),(x-5,y+9),(x,y+4),(x+4,y+11),(x+7,y+9),(x+3,y+2),(x+9,y)],fill='#173b30',outline='white')
    if notepad:
        d.rounded_rectangle((166,158,829,631),radius=4,fill='white',outline='#778f81',width=2)
        d.rectangle((168,160,827,195),fill='#eaf0ec')
        d.text((182,166),'FilterByList_Result.txt - Notepad',font=f(15),fill='#243b2e')
        d.text((182,203),'File     Edit     View',font=f(14),fill='#243b2e')
        for i,s in enumerate(results): d.text((185,235+i*24),s,font=f(15),fill='#243b2e')
        if step==8:
            d.rounded_rectangle((559,566,805,610),radius=5,fill='#e0f2e7',outline='#8aaf96')
            d.text((574,576),'Save a copy if needed',font=f(15,True),fill='#1c6340')
    return im
def add(step,heading,ms=1500,**kw): frames.append(make(step,heading,**kw)); durations.append(ms)
add(1,'Copy the product names',1800,focus=(115,211))
add(1,'Paste the names into the input box',1700,values=items[:3],focus=(660,280))
add(2,'Type ● on a new line',1800,values=items,focus=(660,325))
add(3,'Filter the selected column',1700,values=items,focus=(775,448))
add(4,'The result shows ● is missing',2100,values=items,result=results,focus=(620,570))
for s in range(1,11): add(5,'Scroll through the complete results',300 if s<10 else 2000,values=items,result=results,scroll=s,focus=(952,590))
add(6,'Check the Notepad option',1500,values=items,result=results,checked=True,focus=(597,646))
add(6,'Run the filter again',1600,values=items,result=results,checked=True,focus=(775,448))
add(7,'The results also appear in Notepad',2300,values=items,result=results,checked=True,notepad=True)
add(8,'Save a copy if needed',2300,values=items,result=results,checked=True,notepad=True)
frames[0].save(out,save_all=True,append_images=frames[1:],duration=durations,loop=0,disposal=2,optimize=True)
print(out, len(frames), 'frames')
