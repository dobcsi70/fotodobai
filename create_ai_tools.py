import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

# ── colour palette ──────────────────────────────────────────────────────────
HEADER_BG   = "1F3864"   # dark navy
HEADER_FG   = "FFFFFF"
CAT_BG      = "2E75B6"   # medium blue
CAT_FG      = "FFFFFF"
FREE_BG     = "E2EFDA"   # light green
PAID_BG     = "FCE4D6"   # light orange
ALT_BG      = "F2F2F2"   # light grey
WHITE       = "FFFFFF"
BORDER_COL  = "BFBFBF"

thin = Side(style="thin", color=BORDER_COL)
border = Border(left=thin, right=thin, top=thin, bottom=thin)

def hdr_style(cell, bg=HEADER_BG, fg=HEADER_FG, sz=11, bold=True):
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(bold=bold, color=fg, size=sz, name="Calibri")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = border

def cat_style(cell):
    cell.fill = PatternFill("solid", fgColor=CAT_BG)
    cell.font = Font(bold=True, color=CAT_FG, size=11, name="Calibri")
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border = border

def data_style(cell, row_alt=False, is_free=False, is_paid=False):
    if is_free:
        bg = FREE_BG
    elif is_paid:
        bg = PAID_BG
    elif row_alt:
        bg = ALT_BG
    else:
        bg = WHITE
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(size=10, name="Calibri")
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    cell.border = border

def price_style(cell, row_alt=False, is_free=False, is_paid=False):
    if is_free:
        bg = FREE_BG
    elif is_paid:
        bg = PAID_BG
    elif row_alt:
        bg = ALT_BG
    else:
        bg = WHITE
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(size=10, name="Calibri", color="1F6B35" if is_free else ("C00000" if is_paid else "000000"))
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border

# ═══════════════════════════════════════════════════════════════════════════
# SHEET 1 – Összefoglaló táblázat
# ═══════════════════════════════════════════════════════════════════════════
ws = wb.active
ws.title = "AI Eszközök 2026"

# ---------- column widths --------------------------------------------------
col_widths = [22, 28, 12, 18, 18, 45, 12]
cols = ["A","B","C","D","E","F","G"]
for i, w in enumerate(col_widths):
    ws.column_dimensions[cols[i]].width = w

ws.row_dimensions[1].height = 40
ws.row_dimensions[2].height = 22
ws.row_dimensions[3].height = 18

# ---------- title row -------------------------------------------------------
ws.merge_cells("A1:G1")
t = ws["A1"]
t.value = "🤖  Legjobb AI Eszközök 2026  –  Ár- és Funkció-összehasonlító"
t.fill = PatternFill("solid", fgColor=HEADER_BG)
t.font = Font(bold=True, color="FFD700", size=16, name="Calibri")
t.alignment = Alignment(horizontal="center", vertical="center")

# subtitle
ws.merge_cells("A2:G2")
s = ws["A2"]
s.value = "Prioritás: Kép/Vektorgrafika | Kép→Videó | Kódolás | Weboldal-készítés | Excel-kezelés"
s.fill = PatternFill("solid", fgColor="2E75B6")
s.font = Font(italic=True, color="FFFFFF", size=11, name="Calibri")
s.alignment = Alignment(horizontal="center", vertical="center")

# ---------- column headers -------------------------------------------------
headers = ["Kategória", "Eszköz neve", "Típus", "Ingyenes csomag", "Fizetős ár ($/hó)", "Főbb funkciók / Megjegyzés", "Értékelés ★"]
for col, h in enumerate(headers, 1):
    c = ws.cell(row=3, column=col, value=h)
    hdr_style(c)

# ── DATA ────────────────────────────────────────────────────────────────────
# (kategória, eszköz, típus, ingyenes_csomag, fizetős_ár, funkciók, értékelés)
data = [
    # ── KÉP & VEKTORGRAFIKA ──────────────────────────────────────────────
    ("🖼️  Kép & Vektorgrafika", "", "", "", "", "", ""),
    ("", "Midjourney v7", "Webalap", "Nincs", "$10 / $30 / $60 / $120", "Fotorealisztikus kép, stílus-referencia, inpainting, napi ~200 kép (Basic)", "★★★★★"),
    ("", "Adobe Firefly 3", "Web + app", "Korlátozott (25 kredit/hó)", "$4.99 (kiegészítő) / CC $54.99", "Vektoros illusztráció, Generative Fill, Photoshop integráció, jogbiztos", "★★★★☆"),
    ("", "DALL-E 3 / GPT-4o", "API + ChatGPT", "Korlátozott (ChatGPT Free)", "ChatGPT Plus $20 / API ~$0.04/kép", "Szövegből kép, inpainting, képszerkesztés GPT-4o-n belül", "★★★★☆"),
    ("", "Stable Diffusion 3.5", "Nyílt forráskód", "Teljesen ingyenes (helyi)", "Stability AI API: $0.065/lépés", "Helyi futtatás, ControlNet, LoRA finomhangolás, vektoros SVG export", "★★★★☆"),
    ("", "Leonardo AI", "Webalap", "150 kredit/nap (korl.)", "$12 / $30 / $60", "Konzisztens karakterek, game asset gen., Canvas szerkesztő", "★★★★☆"),
    ("", "Ideogram 2.0", "Webalap", "10 lassú gen./nap", "$8 / $20 / $48", "Kiemelkedő szöveg-a-képen, logó tervezés, Magic Fill", "★★★★☆"),
    ("", "Recraft V3", "Webalap", "50 kredit/nap", "$12 / $45", "Natív vektoros (SVG) generálás, brand kit, stílus-zár", "★★★★★"),
    ("", "Vectorizer.ai", "Webalap", "Korlátozott próba", "$9.99 / $29.99 / $49.99", "Raszterkép → SVG vektorrá alakítás AI-val, batch feldolgozás", "★★★★☆"),
    ("", "Canva AI (Dream Lab)", "Web + app", "Ingyenes alap", "Pro: $15/hó | Teams $10/fő", "Szövegből kép, háttér-eltávolítás, Magic Edit, brand kit", "★★★★☆"),

    # ── KÉP → VIDEÓ ─────────────────────────────────────────────────────
    ("🎬  Kép → Videó", "", "", "", "", "", ""),
    ("", "OpenAI Sora 2.0", "Webalap", "Korlátozott (ChatGPT Free)", "ChatGPT Plus $20 / Pro $200", "1080p videó, képből animáció, storyboard, 20 mp max (Plus)", "★★★★★"),
    ("", "Runway Gen-4", "Webalap", "125 kredit/hó", "$15 / $35 / $95", "Képből videó, Motion Brush, kamera-kontroll, 4K export", "★★★★★"),
    ("", "Kling AI 2.0", "Webalap", "66 kredit/nap", "$9.99 / $29.99 / $99", "Kép→5/10 mp videó, lip-sync, Start/End frame kontroll", "★★★★☆"),
    ("", "Pika 2.2", "Webalap", "Korlátozott próba", "$8 / $28 / $88", "Pikaffects animáció, arc-csere, 1080p, 10 mp klipek", "★★★★☆"),
    ("", "Luma Dream Machine 1.6","Webalap", "30 gen./hó (lassú)", "$29.99 / $99.99", "Filmminőség, kameramozgás, szöveg+kép→videó, Loop", "★★★★☆"),
    ("", "HeyGen 3.0", "Webalap", "1 perc/hó próba", "$29 / $89 / $179", "Avatár videó, szinkronizált lip-sync, 40+ nyelv fordítás videóban", "★★★★☆"),
    ("", "Google Veo 3", "Webalap (Vertex AI)", "Nincs", "Pay-as-you-go (Vertex)", "8 mp, 1080p, hang generálás, DeepMind minőség", "★★★★★"),

    # ── KÓDOLÁS ──────────────────────────────────────────────────────────
    ("💻  Kódolás / Fejlesztés", "", "", "", "", "", ""),
    ("", "GitHub Copilot (Agent)", "IDE plugin", "Korlátozott (free tier)", "$10 / $19 (Business) / $39 (Ent.)", "Multi-file agent, PR review, CLI, VS Code / JetBrains integráció", "★★★★★"),
    ("", "Cursor 0.50 (Claude)", "IDE (önálló)", "Korlátozott (2000 komp.)", "$20 / $40 (Business)", "Composer agentic mód, codebase-széles kontextus, diff review", "★★★★★"),
    ("", "Claude 4 (Sonnet/Opus)", "API + Web", "Ingyenes (korlátozott)", "Claude.ai Pro $20 / Max $100", "200K token kontextus, agentic kódolás, MCP integráció", "★★★★★"),
    ("", "ChatGPT o3 / o4-mini", "Web + API", "Ingyenes (GPT-4o-mini)", "Plus $20 / Pro $200 / Team $30", "Advanced reasoning, Python futtatás, file-feltöltés, plugin-ök", "★★★★★"),
    ("", "Google Gemini 2.5 Pro", "Web + API", "Ingyenes (Flash)", "Advanced $19.99 / API pay-as-you", "1M token kontextus, Deep Research, kód-futtatás, Workspace int.", "★★★★★"),
    ("", "Replit Agent", "Felhő IDE", "Ingyenes (korlátozott)", "$25 / $40 / $65", "Nulláról app-készítés szövegből, deployment, DB, collab", "★★★★☆"),
    ("", "Tabnine Enterprise", "IDE plugin", "Ingyenes (Basic)", "$12 / $39 (Enterprise)", "On-prem lehetőség, privát codebase tanítás, team context", "★★★★☆"),
    ("", "Amazon Q Developer", "IDE plugin + CLI", "Ingyenes (szabad limit)", "$19/fő (Pro)", "AWS-natív, teljes projekt scan, IaC generálás, security review", "★★★★☆"),

    # ── WEBOLDAL KÉSZÍTÉS ────────────────────────────────────────────────
    ("🌐  Weboldal-készítés", "", "", "", "", "", ""),
    ("", "Framer AI", "Web builder", "Ingyenes (1 oldal)", "$15 / $35 / $95", "Szövegből teljes oldal, animációk, CMS, custom domain", "★★★★★"),
    ("", "Webflow AI (Optimize)", "Web builder", "Korlátozott (2 oldal)", "$14 / $23 / $39 (hosting)", "A/B teszt AI, visuális kódmentes dev, CMS, e-commerce", "★★★★★"),
    ("", "Wix AI Studio", "Web builder", "Ingyenes (Wix domain)", "$17 / $29 / $36 / $159", "AI site generator, ADI, SEO asszisztens, app piac", "★★★★☆"),
    ("", "Durable AI", "Webalap", "Nincs (14n trial)", "$12 / $20", "30 mp alatt teljes üzleti oldal, CRM, AI szöveg", "★★★☆☆"),
    ("", "10Web AI", "WordPress + AI", "Nincs (próba)", "$10 / $20 / $40", "WordPress + AI builder, PageSpeed 90+, e-commerce AI", "★★★★☆"),
    ("", "Hostinger AI Builder", "Web builder", "Korlátozott", "$2.99–$9.99 (hosting incl.)", "AI oldal + szöveg + kép, domain + hosting csomag", "★★★★☆"),
    ("", "Relume + Figma/Webflow", "Wireframe AI", "Korlátozott (5 oldal)", "$36 / $79", "Sitemap + wireframe AI-val, Webflow/Figma exportálás", "★★★★☆"),
    ("", "v0.dev (Vercel)", "Web + kód", "Ingyenes (korlátozott)", "$20 / $50 (Pro+)", "React/Next.js UI generálás promptból, deploy 1 kattintással", "★★★★★"),
    ("", "Lovable (ex-GPT Engineer)", "Web + kód", "Ingyenes (5 projekt)", "$20 / $50", "Full-stack app szövegből, Supabase + Stripe int., GitHub sync", "★★★★★"),
    ("", "Bolt.new (StackBlitz)", "Web + kód", "Ingyenes (korlátozott)", "$20 / $50", "In-browser teljes stack, React/Vue/Svelte, azonnali preview", "★★★★★"),

    # ── EXCEL / TÁBLÁZAT ─────────────────────────────────────────────────
    ("📊  Excel & Táblázat-kezelés", "", "", "", "", "", ""),
    ("", "Microsoft Copilot (Excel)", "Excel beépített", "Ingyenes (korlátozott)", "M365 Personal $6.99 / Family $9.99 + Copilot $30/fő", "Formulák AI-val, adatelemzés, pivot-tábla, Python in Excel", "★★★★★"),
    ("", "Google Gemini (Sheets)", "Sheets beépített", "Ingyenes (Google acc.)", "Workspace Business $12 / Ent. $18 + AI $30/fő", "Help me organize, formula-javaslat, természetes nyelvű lekérdezés", "★★★★☆"),
    ("", "ChatGPT + Code Interp.", "Web + API", "Ingyenes (GPT-4o-mini)", "Plus $20 / Pro $200", "CSV/XLSX feltöltés, pivot, chart, Python elemzés, export", "★★★★★"),
    ("", "Claude (Artifacts)", "Web + API", "Ingyenes (korlátozott)", "Pro $20 / Max $100", "Táblázatok generálása, XLS-ből formula javaslat, adat-elemzés", "★★★★★"),
    ("", "Rows.com", "AI táblázat", "Ingyenes (korlátozott)", "$59 / $149 (team)", "Élő adatforrások (API), AI összefoglaló, automatizált riportok", "★★★★☆"),
    ("", "Airtable AI", "Adatbázis + tábla", "Ingyenes (1000 sor/base)", "$20 / $45 / $75 / egyedi", "AI mező, automatizmus, nézetek, form, API integráció", "★★★★☆"),
    ("", "Coefficient.io", "Google Sheets plugin","Ingyenes (korlátozott)", "$49 / $99 (team)", "Salesforce/HubSpot → Sheets szinkron, AI formula asszisztens", "★★★★☆"),
    ("", "Julius AI", "Webalap", "Ingyenes (10 lekérd./nap)", "$20 / $49", "Adatelemzés chat-ben, chart generálás, CSV/Excel importálás", "★★★★☆"),
]

row = 4
for entry in data:
    cat, name, typ, free, paid, features, rating = entry

    if cat and not name:
        # category header row
        ws.merge_cells(f"A{row}:G{row}")
        c = ws.cell(row=row, column=1, value=cat)
        cat_style(c)
        ws.row_dimensions[row].height = 22
        row += 1
        continue

    alt = (row % 2 == 0)
    is_free_row = (free not in ("Nincs", "Korlátozott próba", "") and "ingyenes" not in free.lower() and free != "Nincs" and free != "Korlátozott (próba)" and free.strip() != "")
    # colour: free row = green tint, paid row = orange tint only for purely paid
    show_free  = (free not in ("Nincs", "") and free.strip() != "")
    show_paid  = (paid.strip() != "")

    vals = [cat, name, typ, free, paid, features, rating]
    for col, v in enumerate(vals, 1):
        c = ws.cell(row=row, column=col, value=v)
        if col == 4:   # free column
            price_style(c, alt, is_free=(show_free and not (free.startswith("Nincs"))), is_paid=False)
        elif col == 5: # paid column
            price_style(c, alt, is_free=False, is_paid=show_paid)
        else:
            data_style(c, alt)
    ws.row_dimensions[row].height = 28
    row += 1

# freeze panes
ws.freeze_panes = "A4"

# auto-filter
ws.auto_filter.ref = f"A3:G{row-1}"

# ═══════════════════════════════════════════════════════════════════════════
# SHEET 2 – Jelmagyarázat / Legenda
# ═══════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("Jelmagyarázat")
ws2.column_dimensions["A"].width = 28
ws2.column_dimensions["B"].width = 55

legend = [
    ("SZÍN", "JELENTÉS"),
    ("Sötétkék fejléc", "Oszlop-fejlécek és fő cím"),
    ("Kék kategória sor", "Főkategória elválasztó"),
    ("Zöld árnyalatú sor", "Az eszköznek VAN ingyenes csomagja"),
    ("Narancs árnyalatú sor", "Csak fizetős csomag érhető el"),
    ("", ""),
    ("ÉRTÉKELÉS", "LEÍRÁS"),
    ("★★★★★", "Kiváló – iparági vezető"),
    ("★★★★☆", "Nagyon jó – erősen ajánlott"),
    ("★★★☆☆", "Közepes – korlátozott funkciók"),
    ("", ""),
    ("MEGJEGYZÉS", ""),
    ("Árak közelítőek", "Az árak USD-ben értendők, havidíjak (éves fizetésnél olcsóbb lehet)"),
    ("Dátum", "2026 április – az árak változhatnak"),
    ("Ingyenes korlátozott", "Alapfunkciók elérhetők, de mennyiségi/minőségi limit van"),
]
for r, (a, b) in enumerate(legend, 1):
    ca = ws2.cell(row=r, column=1, value=a)
    cb = ws2.cell(row=r, column=2, value=b)
    if r == 1 or a in ("SZÍN", "ÉRTÉKELÉS", "MEGJEGYZÉS"):
        hdr_style(ca); hdr_style(cb)
    else:
        ca.font = Font(bold=True, name="Calibri", size=10)
        cb.font = Font(name="Calibri", size=10)
        ca.alignment = Alignment(vertical="center")
        cb.alignment = Alignment(vertical="center", wrap_text=True)
        if "Zöld" in a:
            ca.fill = PatternFill("solid", fgColor=FREE_BG)
            cb.fill = PatternFill("solid", fgColor=FREE_BG)
        elif "Narancs" in a:
            ca.fill = PatternFill("solid", fgColor=PAID_BG)
            cb.fill = PatternFill("solid", fgColor=PAID_BG)
    ca.border = border; cb.border = border
    ws2.row_dimensions[r].height = 20

# ── save ────────────────────────────────────────────────────────────────────
out = "/home/user/fotodobai/AI_Eszkozok_2026.xlsx"
wb.save(out)
print(f"Saved: {out}")
