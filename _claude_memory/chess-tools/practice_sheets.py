import os
from PIL import Image, ImageDraw, ImageFont
PAGES={3: {1: 'Kc2 Rg6 Rf5 / Ka7', 2: 'Kh1 Ra1 Rb1 Pg2 / Kh7 Pg6 Ph6 Be3 Re2', 3: 'Kd3 Ra1 Rb2 Pe4 Pf3 / Kg7 Rb8 Rf8 Pf7 Pf6 Bb6', 4: 'Kh2 Rb6 Qe6 Pf4 Pg3 Ph3 / Kh7 Pg7 Pc5 Pf5 Pd4 Ne3 Qf3'}, 4: {5: 'Kh2 Qb3 Rb1 Pc4 / Ka7 Bc8 Rf8 Nc7 Qd6 Pc5 Pf4', 6: 'Kg3 Rf2 Ba2 Pa3 Pb5 / Kg6 Rc8 Pg7 Pb6 Pg5 Pe5 Nc5', 7: 'Kc2 Rg2 Nd5 Nf3 Pb3 Pc4 Pf4 / Kg8 Rf8 Pb7 Pf7 Pg7 Ne6 Pc5 Pf5 Bd4', 8: 'Kg1 Rc1 Qc7 Pf2 Pg2 Ph2 / Kh8 Rb8 Qb2 Pg7 Ph7'}, 5: {9: 'Kg1 Rc1 Qa6 Pg2 / Ka8 Rc8 Re8 Pa7', 10: 'Kg2 Rd7 Re7 Nc6 Pb5 Pg3 Pf2 / Ka8 Rf8 Pa7 Bb6 Pg5 Pg4 Rc1', 11: 'Kg1 Rd1 Qd3 Bg5 Ph4 Pa2 Pf2 Pg2 / Ke8 Rh8 Pb7 Pc7 Pf7 Pb6 Nc6 Pg6 Pe5 Qf5', 12: 'Kg1 Qg5 Nh5 Pf6 Pc3 Pd3 Pa2 Ph2 / Kh8 Ng8 Qf7 Pa7 Ph7 Pd6 Pc5 Pe5'}, 6: {13: 'Kf1 Rh8 Qc3 Bb2 Pb4 Pg2 / Kg7 Qc7 Bf7 Pg6 Pb5 Pe5 Pc4 Ra2', 14: 'Ke1 Rg1 Qd4 Bb2 Pf5 Pb4 Pa3 Pe3 Pf2 Ph2 / Kh8 Ne8 Rf8 Pa7 Pb7 Qd7 Pf7 Ph7 Bd6 Pe6 Pf6', 15: 'Kh1 Qa4 Bf7 Ph2 / Kh8 Pg7 Rd6 Ph6 Qd2', 16: 'Kg3 Qh2 Rh7 Pd3 / Ka8 Pa7 Qa5 Pc5 Ra1'}, 7: {17: 'Kg1 Re1 Bg2 Nc3 Pa4 Pb3 Pg3 Pc2 Pf2 / Kb8 Pc7 Nd7 Pa6 Pb6 Qd6 Pf4 Pg4', 18: 'Kg2 Rc7 Qf3 Pg3 Ph3 Pf2 / Kg8 Qd8 Re8 Pg7 Ph7', 19: 'Kg1 Qh7 Ng5 Ra1 Re1 Pe5 Pd4 Pc3 Pa2 Pf2 Pg2 Ph2 / Kf8 Ra8 Qd8 Re8 Pa7 Pb7 Bd7 Pg7 Nc6 Pe6 Pd5', 20: 'Ka4 Qd5 Ne6 Pc4 / Kh7 Pf6 Pg6 Qc3 Pe3'}, 8: {21: 'Kg1 Ra1 Qf5 Ne4 Pe5 Pf2 Pg2 Ph2 / Kg8 Rf8 Qc7 Pf7 Ph6 Nd4 Pc3', 22: 'Kg1 Ra1 Rd3 Bg3 Na4 Pb2 Pc2 Pf2 Pg2 Ph2 / Kc8 Re8 Pb7 Bd7 Re7 Pf7 Pg7 Ph7 Pc6 Nf6', 23: 'Kg1 Rc4 Qh4 Bb2 Pb3 Pe3 Pg3 Pa2 Ph2 / Kf8 Ra8 Pf7 Pa6 Pd6 Pe6 Pf6 Bg6 Qd5', 24: 'Kg1 Rd1 Bc3 Ne5 Pf4 Pa3 Pb2 Pg2 Ph2 / Kc7 Nb8 Pa7 Bb7 Re7 Pg7 Ph7 Pb5 Pf5'}, 9: {25: 'Kg1 Rb7 Bg3 Nf4 Pf6 Pc3 Pb2 Ph2 / Kf8 Rc8 Rh8 Bg6 Pa5 Pd3 Qf3', 26: 'Kh1 Qe6 Rh6 Pe5 Pa3 Pb2 Pc2 Ph2 / Kf8 Rf7 Qg7 Pa6 Pc6 Pb5 Pg4', 27: 'Kg2 Ra1 Be3 Pc4 Pg3 Pf2 / Kb8 Rh8 Pb7 Pa6 Pe4 Bg4', 28: 'Kg2 Rc3 Bf1 Pa3 Pf3 Ph3 Pb2 Ph2 / Kb8 Rd8 Pb7 Ph7 Pa6 Nd3'}, 10: {29: 'Kg1 Bf1 Re4 Nc4 Pb3 Pg3 Ph2 / Kh8 Pg7 Ph7 Bf6 Pc5 Nd4 Ra2', 30: 'Kg1 Rd1 Re1 Pf2 Pg2 Ph2 / Kg8 Re8 Pf7 Pg7 Ph7 Re2', 31: 'Kf1 Qc2 Rd1 Bf3 Pg2 / Kh8 Re8 Pg7 Ph6 Qe3 Bg3', 32: 'Kg1 Rf1 Re3 Ng3 Pg4 Pc3 Pb2 Pf2 / Kb7 Rh8 Bc6 Pb6 Pc5 Pg5 Rh3'}, 11: {33: 'Kh1 Rf7 Bc3 Nh3 Ph2 Pf4 Pb2 Pa3 / Kb8 Rg8 Pb7 Pa6 Ph7 Ne4 Nd3', 34: 'Kg1 Ra1 Rg2 Nc3 Qd6 Pa3 Pb2 Pc2 Ph2 / Kg7 Rf8 Re7 Pb7 Pb6 Nc6 Pf6 Pg6 Ph7 Qh4', 35: 'Kh2 Qg4 Pc7 Pd5 Ph4 Pe3 Pf2 Pg2 / Kg8 Pe7 Pf7 Ph7 Pd6 Pg6 Ne2 Qf1', 36: 'Kf1 Qf5 Bh3 Rg2 Pf2 Pf4 Ph4 Pc4 Pb3 Pa2 / Kg8 Rd8 Qc7 Ba5 Pc5 Pe4 Pf7 Pg7'}}

W,H=3508,2480   # A4 landscape at 300 dpi
fnt=lambda n,s: ImageFont.truetype("C:/Windows/Fonts/"+n,s)
title,head_f,small,tab,foot=fnt("cambriab.ttf",96),fnt("cambriab.ttf",66),fnt("arialbd.ttf",48),fnt("cambriab.ttf",52),fnt("cambria.ttc",36)
glyph=fnt("seguisym.ttf",156)
G=dict(K="\u265A",Q="\u265B",R="\u265C",B="\u265D",N="\u265E",P="\u265F")
sheets=[]; names=[]
for num,(page,P) in enumerate(PAGES.items(),1):
    items=list(P.items())
    for half,letter in enumerate("AB"):
        im=Image.new("RGB",(W,H),(255,255,255)); d=ImageDraw.Draw(im)
        def text(x,y,t,f,fill=(0,0,0),**k): d.text((x,y),t,font=f,fill=fill,anchor="mm",**k)
        text(W/2,120,"1 - Checkmate in Two Moves",title)
        text(W/2,240,"Name: ______________________      Date: ______________",tab)
        S=180; B=S*8
        for i,(n,pos) in enumerate(items[half*2:half*2+2]):
            x0=200+i*1668; y0=440
            text(x0+B/2,y0-70,f"{n}. {'White' if n<27 else 'Black'} to Play",head_f)
            for f in range(8):
                for r in range(8):
                    x,y=x0+f*S,y0+(7-r)*S
                    d.rectangle([x,y,x+S,y+S],fill=(118,150,86) if (f+r)%2==0 else (238,238,210))
                text(x0+f*S+S/2,y0+B+42,"ABCDEFGH"[f],small)
                text(x0-42,y0+(7-f)*S+S/2,str(f+1),small)
            d.rectangle([x0,y0,x0+B,y0+B],outline=(0,0,0),width=6)
            w,bl=pos.split('/')
            for side,pcs in (("w",w),("b",bl)):
                for p in pcs.split():
                    x=x0+"abcdefgh".index(p[1])*S+S/2; y=y0+(8-int(p[2]))*S+S/2
                    g=G[p[0]]
                    if side=="w": text(x,y,g,glyph,fill=(255,255,255),stroke_width=5,stroke_fill=(0,0,0))
                    else: text(x,y,g,glyph,fill=(0,0,0))
            ty=y0+B+100
            for r in range(3):
                d.rectangle([x0,ty+r*100,x0+B,ty+(r+1)*100],outline=(0,0,0),width=3)
            d.line([x0+B/2,ty,x0+B/2,ty+300],fill=(0,0,0),width=3)
            text(x0+B/4,ty+50,"White",tab); text(x0+3*B/4,ty+50,"Black",tab)
        text(W/2,H-70,"Every Pawn is a potential Queen",tab)
        text(330,H-70,f"Workbook page {page}",foot)
        text(W-300,H-70,f"Page {page}{letter}",head_f)
        sheets.append(im); names.append(f"{page}{letter}")
out=r"E:\Aahan\Chess\Wisdom Chess Workbook\Chess workbook V3 print.pdf"

sheets[0].save(out,save_all=True,append_images=sheets[1:],resolution=300)
for n,im in zip(names,sheets): im.resize((877,620)).save(f"land_{n}.png")
con=Image.new("RGB",(877*3,620*6),(128,128,128))
for i,n in enumerate(names): con.paste(Image.open(f"land_{n}.png"),((i%3)*877,(i//3)*620))
con.save("contact.png")
from pypdf import PdfReader
r=PdfReader(out); b=r.pages[0].mediabox
print(len(r.pages),float(b.width),float(b.height),names)
