import win32com.client, os, shutil, sys
src='D:/AI Work/Result Preview/Q3FY27E/Q3FY27 Result Preview_Sunidhi04122026.pptx'
out=os.path.abspath('img_new'); shutil.rmtree(out,ignore_errors=True); os.makedirs(out)
shutil.copy(src,'new.pptx')
app=win32com.client.Dispatch('PowerPoint.Application')
had=app.Presentations.Count
p=app.Presentations.Open(os.path.abspath('new.pptx'),True,False,False)
p.Export(out,'PNG',1100,825)
# report tables that run past the footer
for s in p.Slides:
    for sh in s.Shapes:
        if sh.HasTable and sh.Top+sh.Height>492: print('overflow slide',s.SlideIndex,round((sh.Top+sh.Height)/72,2))
p.Close()
if had==0 and app.Presentations.Count==0: app.Quit()
from PIL import Image
files=sorted(os.listdir(out),key=lambda f:int(''.join(c for c in f if c.isdigit())))
def sheet(fs,name):
    W,H=550,412; im=Image.new('RGB',(W*3,H*((len(fs)+2)//3)),'#444')
    for i,f in enumerate(fs): im.paste(Image.open(os.path.join(out,f)).resize((W-4,H-4)),((i%3)*W,(i//3)*H))
    im.save(name)
for k in range(0,len(files),12): sheet(files[k:k+12],f'contact{k//12+1}.png')
print(len(files))
