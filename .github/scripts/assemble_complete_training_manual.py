from pathlib import Path
from tempfile import TemporaryDirectory
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docxcompose.composer import Composer
from PIL import Image, ImageDraw, ImageFont
import math

ROOT=Path(__file__).resolve().parents[2]
INTRO=ROOT/"document-word"/"Introduction-generale-informatique.docx"
WORD=ROOT/"document-word"/"Formation-Microsoft-Word.docx"
OUT=ROOT/"document-word"/"Manuel-complet-formation-informatique.docx"
ART=ROOT/"document-word"/"illustration-couverture-formation.png"
TEAL="0F766E"; NAVY="0F172A"; LIGHT="E6F4F1"; GREY="64748B"

def font(size,bold=False):
    candidates=["/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"]
    for f in candidates:
        if Path(f).exists(): return ImageFont.truetype(f,size)
    return ImageFont.load_default()

def draw_cover_art(path):
    W,H=1100,1500
    im=Image.new("RGB",(W,H),"#F8FAFC"); d=ImageDraw.Draw(im)
    # restrained brand bands and layered abstract globe
    d.polygon([(0,0),(W,0),(W,190),(0,330)],fill="#0F172A")
    d.polygon([(0,230),(W,60),(W,150),(0,420)],fill="#0F766E")
    d.ellipse((240,180,900,840),fill="#E0F2FE",outline="#B6D8EF",width=8)
    d.ellipse((330,270,810,750),outline="#9AC6E6",width=4)
    for x in range(380,790,90): d.arc((x-150,250,x+150,730),0,360,fill="#A7CDE8",width=3)
    for y in range(350,710,90): d.arc((310,y-80,830,y+80),0,360,fill="#A7CDE8",width=3)
    # document/folder symbols
    d.rounded_rectangle((90,420,280,610),24,fill="#FBBF24",outline="#D99A0B",width=6)
    d.rectangle((115,455,255,570),fill="#FFF7D6")
    d.rounded_rectangle((815,380,1000,600),22,fill="#2563EB",outline="#1E40AF",width=6)
    for y in (440,490,540): d.rounded_rectangle((850,y,965,y+16),8,fill="#DBEAFE")
    d.rounded_rectangle((830,680,1000,830),20,fill="#FFFFFF",outline="#0F766E",width=8)
    d.polygon([(860,790),(900,735),(930,770),(950,750),(980,790)],fill="#7DD3FC")
    # desk
    d.rectangle((0,1060,W,1250),fill="#E2E8F0")
    d.rectangle((0,1245,W,1285),fill="#CBD5E1")
    # monitor with word-processing page
    d.rounded_rectangle((190,650,790,1080),35,fill="#172554",outline="#334155",width=10)
    d.rounded_rectangle((220,680,760,1030),12,fill="#FFFFFF")
    d.rectangle((220,680,760,745),fill="#DBEAFE")
    for x in (255,300,345,390,435,480): d.rounded_rectangle((x,700,x+24,724),5,fill="#2563EB")
    d.rectangle((280,790,650,812),fill="#0F766E")
    for y in (840,880,920,960): d.rounded_rectangle((280,y,690-(y%3)*30,y+12),6,fill="#CBD5E1")
    d.rounded_rectangle((420,985,560,1010),8,fill="#93C5FD")
    d.rectangle((430,1080,550,1140),fill="#334155"); d.rounded_rectangle((340,1135,640,1165),15,fill="#64748B")
    # laptop
    d.rounded_rectangle((720,880,1030,1110),24,fill="#0F172A")
    d.rounded_rectangle((740,900,1010,1075),10,fill="#F8FAFC")
    d.rectangle((740,900,1010,935),fill="#BFDBFE")
    for y in (960,990,1020): d.rounded_rectangle((780,y,970,y+10),5,fill="#94A3B8")
    d.polygon([(700,1110),(1050,1110),(1000,1170),(750,1170)],fill="#94A3B8")
    # keyboard, mouse, plant
    d.rounded_rectangle((250,1190,680,1260),18,fill="#1E293B")
    for row in range(3):
        for col in range(12):
            x=270+col*32;y=1200+row*18
            d.rounded_rectangle((x,y,x+22,y+12),3,fill="#64748B")
    d.ellipse((820,1190,930,1260),fill="#334155")
    d.rounded_rectangle((80,950,170,1180),20,fill="#FFFFFF",outline="#CBD5E1",width=5)
    for angle in [-65,-30,0,30,65]:
        cx,cy=125,960
        ex=cx+int(150*math.cos(math.radians(angle))); ey=cy-int(160*math.sin(math.radians(angle)))
        d.line((cx,cy,ex,ey),fill="#15803D",width=12)
        d.ellipse((ex-50,ey-25,ex+50,ey+25),fill="#65A30D")
    # bottom footer graphic band
    d.polygon([(0,1370),(W,1280),(W,H),(0,H)],fill="#0F172A")
    d.polygon([(0,1400),(W,1320),(W,1385),(0,1470)],fill="#0F766E")
    im.save(path,optimize=True)

def remove_cover_until(doc, marker):
    body=doc._element.body
    target=None
    for para in doc.paragraphs:
        if marker.lower() in para.text.lower():
            target=para._p; break
    if target is None: raise RuntimeError(f"Repère de début de contenu introuvable : {marker}")
    for child in list(body):
        if child is target: break
        if child.tag!=qn("w:sectPr"): body.remove(child)

def setup(doc):
    sec=doc.sections[0]
    sec.page_width=Cm(21); sec.page_height=Cm(29.7)
    sec.top_margin=Cm(2.15); sec.bottom_margin=Cm(2.0); sec.left_margin=Cm(2.35); sec.right_margin=Cm(2.35)
    st=doc.styles["Normal"]; st.font.name="Poppins"; st._element.rPr.rFonts.set(qn("w:eastAsia"),"Poppins")
    st.font.size=Pt(10.5); st.font.color.rgb=RGBColor.from_string(NAVY)
    st.paragraph_format.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY; st.paragraph_format.line_spacing=1.35; st.paragraph_format.space_after=Pt(6)
    for name,size,color in [("Title",30,TEAL),("Heading 1",17,TEAL),("Heading 2",13,NAVY),("Heading 3",11,TEAL)]:
        s=doc.styles[name];s.font.name="Poppins";s._element.rPr.rFonts.set(qn("w:eastAsia"),"Poppins");s.font.size=Pt(size);s.font.bold=True;s.font.color.rgb=RGBColor.from_string(color)

def centered(doc,text,size,color,bold=False):
    p=doc.add_paragraph();p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.space_after=Pt(12)
    r=p.add_run(text);r.font.name="Poppins";r.font.size=Pt(size);r.font.color.rgb=RGBColor.from_string(color);r.bold=bold
    return p

def divider(title,subtitle,items,path):
    d=Document();setup(d)
    centered(d,title,25,TEAL,True);centered(d,subtitle,13,GREY)
    p=d.add_paragraph();p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before=Pt(25);p.paragraph_format.space_after=Pt(20)
    r=p.add_run("DANS CETTE PARTIE");r.bold=True;r.font.name="Poppins";r.font.size=Pt(11);r.font.color.rgb=RGBColor.from_string(NAVY)
    for item in items:
        q=d.add_paragraph(style="List Bullet");q.paragraph_format.left_indent=Cm(2);q.add_run(item)
    p=d.add_paragraph();p.paragraph_format.space_before=Pt(22)
    r=p.add_run("Méthode : lire • observer • pratiquer • vérifier");r.bold=True;r.font.name="Poppins";r.font.size=Pt(11);r.font.color.rgb=RGBColor.from_string(TEAL)
    d.save(path);return d

if not INTRO.exists() or not WORD.exists():
    raise FileNotFoundError("Les deux documents sources doivent avoir été générés avant l'assemblage.")
draw_cover_art(ART)
intro=Document(INTRO);remove_cover_until(intro,"1. Pourquoi apprendre l’informatique ?")
word=Document(WORD);remove_cover_until(word,"MODULE 1 — Découvrir Microsoft Word")
setup(intro);setup(word)
master=Document();setup(master)
# Cover
centered(master,"MANUEL COMPLET DE FORMATION",13,TEAL,True)
centered(master,"INFORMATIQUE",32,NAVY,True)
centered(master,"De la découverte de l’ordinateur à la maîtrise de Microsoft Word",14,GREY)
p=master.add_paragraph();p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.space_before=Pt(12);p.paragraph_format.space_after=Pt(10)
p.add_run().add_picture(str(ART),width=Cm(14.5))
centered(master,"SUPPORT PÉDAGOGIQUE — NIVEAU DÉBUTANT",10,TEAL,True)
centered(master,"Cours progressif • Explications • Captures • Exercices • Annexes",10,GREY)
master.add_page_break()
master.add_heading("Organisation du manuel",0)
master.add_heading("PARTIE I — Introduction générale à l’informatique",1)
master.add_paragraph("Comprendre l’ordinateur, reconnaître ses composants, découvrir Windows et apprendre à organiser, rechercher, sélectionner et transférer les fichiers.")
master.add_heading("PARTIE II — Formation pratique à Microsoft Word",1)
master.add_paragraph("Découvrir l’interface et le ruban, saisir et mettre en forme un texte, insérer des tableaux et des images, organiser les pages, utiliser les références et les outils de révision, puis consulter l’annexe du clavier et des caractères spéciaux.")
master.add_paragraph("Chaque chapitre se travaille devant l’ordinateur : lisez la consigne, observez la capture, réalisez la manipulation et vérifiez le résultat.")
master.add_page_break()
composer=Composer(master)
with TemporaryDirectory() as td:
    part1=divider("PARTIE I","INTRODUCTION GÉNÉRALE À L’INFORMATIQUE",["Notions fondamentales et composants du poste","Premiers pas dans Windows","Bureau, fenêtres et commandes essentielles","Dossiers, fichiers, recherche et classement","Sélection, copie, déplacement et transfert"],Path(td)/"part1.docx")
    part2=divider("PARTIE II","FORMATION PRATIQUE À MICROSOFT WORD",["Découverte de Word et de son interface","Fichier, ouverture, enregistrement et impression","Ruban Accueil, paragraphes et styles","Insertion de tableaux, images et formes","En-têtes, pieds de page et pagination","Mise en page, références, révision et affichage","Annexe clavier : chiffres, apostrophes et caractères spéciaux"],Path(td)/"part2.docx")
    composer.append(part1);composer.append(intro);composer.append(part2);composer.append(word)
composer.save(OUT)
# Metadata
final=Document(OUT);final.core_properties.title="Manuel complet de formation informatique — Introduction et Microsoft Word"
final.core_properties.subject="Manuel pédagogique débutant en deux parties"
final.core_properties.author="Manuel de formation informatique";final.save(OUT)
print(f"Manuel assemblé et illustré : {OUT} ({OUT.stat().st_size} octets)")
