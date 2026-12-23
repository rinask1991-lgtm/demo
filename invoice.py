"""Private-chat invoice drafts. Run without arguments for an offline example."""
import json
import os
import re
import sys
import time
from decimal import Decimal as D, ROUND_HALF_UP
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.request import urlopen, Request
from urllib.parse import urlencode
from uuid import uuid4

from openpyxl import load_workbook
from openpyxl.styles import Alignment
from reportlab.pdfgen.canvas import Canvas
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase.pdfmetrics import stringWidth

HELP = "Kunde in Zeile 1, dann bis zu 10 Positionen: Arbeit | Menge | Einzelpreis. Beispiel: Montage | 2,5 | 40"
CENT = D("0.01")


def number(value, places):
    if not re.fullmatch(r"[0-9]{1,6}([.,][0-9]{1," + str(places) + "})?", value):
        raise ValueError(HELP)
    value = D(value.replace(",", "."))
    if value <= 0:
        raise ValueError(HELP)
    return value


def label(value):
    if not value.isprintable() or not value or len(value) > 40 or value[0] in "=+-@" or "|" in value:
        raise ValueError(HELP)
    value.encode("cp1252")
    if stringWidth(value, "Helvetica", 10) > 245:
        raise ValueError(HELP)
    return value


def parse(message):
    lines = message.strip().splitlines()
    if not 2 <= len(lines) <= 11:
        raise ValueError(HELP)
    rows = []
    for line in lines[1:]:
        name, qty, price = (x.strip() for x in line.split("|"))
        qty, price = number(qty, 3), number(price, 2)
        rows.append((label(name), qty, price, (qty * price).quantize(CENT, rounding=ROUND_HALF_UP)))
    return label(lines[0].strip()), rows


def render(message, directory):
    customer, rows = parse(message)
    net = sum(row[3] for row in rows)
    tax = (net * D("0.19")).quantize(CENT, rounding=ROUND_HALF_UP)
    pdf, excel = [Path(directory) / ("draft." + ext) for ext in ("pdf", "xlsx")]
    book = load_workbook(Path(__file__).with_name("layout.xlsx"))
    sheet = book.active
    c = Canvas(str(pdf), pagesize=A4)
    scale = A4[1] / 720
    c.setTitle("DEMO - Rechnung")
    c.setStrokeColorRGB(.40,.60,1)
    c.setLineWidth(.65)
    c.setFillColorRGB(220/255,230/255,241/255)
    for top, bottom in [(231,278),(299,321),(342,363),(385,406)]:
        c.rect(53*scale,(720-bottom)*scale,403*scale,(bottom-top)*scale,fill=1,stroke=0)
    for y in (208,406,475,501):
        c.line(53*scale,(720-y)*scale,456*scale,(720-y)*scale)
    c.setFillColorRGB(31/255,73/255,125/255)

    def put(cell, x, y, value, size=8, bold=False, align="left", display=None, width=220):
        if cell:
            sheet[cell] = value
        font = "Helvetica-Bold" if bold else "Helvetica"
        text = display or str(value)
        size = min(size, width / max(stringWidth(text,font,1),1))
        c.setFont(font,size*scale)
        draw = {"left":c.drawString,"right":c.drawRightString,"center":c.drawCentredString}
        draw[align](x*scale,(720-y)*scale,text)

    put("C1",455,61,"RECHNUNG",18.5,False,"right")
    put("B1",53,60,"DEMO",8,True)
    put("B2",53,77,"Muster Ausbau GmbH",9.5,True)
    put("B3",53,90,"Musterstraße 10")
    put("B4",53,101,"00000 Musterstadt")
    put("B6",53,137,"RECHNUNGSADRESSE:",8,True)
    put("B7",53,149,customer,9)
    put("B8",53,160,"Beispielweg 5",9)
    put("B9",53,171,"00000 Beispielstadt",9)
    put("B11",53,194,"BV Musterweg 12, 00000 Musterstadt",9)
    for i,y,key,val in [(3,90,"DATUM:","15. Dezember 2026"),(4,103,"RECHNUNG NR.","DEMO-001"),
                        (5,116,"Leistungsdatum:","Dezember 2026"),(6,136,"Steuernummer","XX/XXX/XXXXX")]:
        put(f"D{i}",294,y,key,7,True)
        put(f"E{i}",364,y,val,7)
    for col,x,title in zip("BCDE",[56,326,390,454],["BESCHREIBUNG","Menge","Einzelpreis","BETRAG"]):
        put(col+"12",x,222,title,8,True,"left" if col=="B" else "right")

    def money(cell,x,y,value,bold=False,size=8):
        text = format(value,",.2f").translate(str.maketrans(",.",".,"))+" €"
        put(cell,x,y,value,size,bold,"right",text,62)
        sheet[cell].number_format = '#,##0.00 "€"'

    for i,(name,qty,price,amount) in enumerate(rows,13):
        y = 245 if i==13 else 270+(i-14)*21.4
        put(f"B{i}",56,y,name,width=226)
        decimals = max(2,-qty.as_tuple().exponent)
        put(f"C{i}",326,y,qty,8,False,"right",format(qty,f".{decimals}f").replace(".",","),47)
        sheet[f"C{i}"].number_format = "0.00" + ("0" if decimals==3 else "")
        money(f"D{i}",390,y,price)
        money(f"E{i}",454,y,amount,True)
    for i,y,key in [(23,425,"ZWISCHENSUMME"),(24,444,"STEUERSATZ"),(25,464,"MEHRWERTSTEUER"),(27,490,"ERGEBNIS")]:
        put(f"D{i}",292,y,key,8.5,True)
    money("E23",454,425,net,True,8.5)
    put("E24",454,444,0.19,8.5,True,"right","19 %")
    sheet["E24"].number_format="0 %"
    money("E25",454,464,tax,True,8.5)
    money("E27",454,490,net+tax,True,8.5)
    put("B29",254.5,551,"Musterbank, IBAN: DE00 0000 0000 0000 0000 00, BIC: XXXXXXXX",8,False,"center",width=395)
    put("B30",254.5,568,"DEMO - Keine Zahlungsaufforderung",7,True,"center")
    sheet.merge_cells("B30:E30")
    sheet["B30"].alignment = Alignment(horizontal="center")
    from openpyxl.styles import Font, PatternFill, Border, Side
    sheet.column_dimensions["E"].width = 23
    sheet.column_dimensions["D"].width = 24
    rule = Side(style="thin", color="6699FF")
    for line in sheet["B1:E30"]:
        for cell in line:
            i,j = cell.row,cell.column
            bold = i in (12,23,24,25,27,30) or (j==4 and i<=6) or cell.coordinate in ("B1","B2","B6") or (j==5 and 13<=i<=22)
            size = 28 if i==1 and j==3 else 14 if i==2 else 10 if i in (3,4,5,6,30) else 11
            cell.font = Font(name="Arial",size=size,bold=bold,color="1F497D")
            cell.fill = PatternFill("solid",fgColor="DCE6F1" if i in (13,14,16,18,20,22) else "FFFFFF")
            cell.border = Border(top=rule if i in (12,27) else None,bottom=rule if i in (22,27) else None)
            align = "center" if i in (29,30) else "right" if (j>=3 and 12<=i<=27 and not(j==4 and i>=23)) or i==1 and j==3 else "left"
            cell.alignment = Alignment(horizontal=align,vertical="center",shrink_to_fit=True)
    book.save(excel)
    c.save()
    return pdf, excel


def api(method, fields, file=None):
    url = "https://api.telegram.org/bot" + os.environ["BOT_TOKEN"] + "/" + method
    if file:
        boundary = uuid4().hex
        body = (f'--{boundary}\r\nContent-Disposition: form-data; name="chat_id"\r\n\r\n'
                f'{fields["chat_id"]}\r\n--{boundary}\r\nContent-Disposition: form-data; '
                f'name="document"; filename="{file.name}"\r\nContent-Type: application/octet-stream\r\n\r\n')
        request = Request(url, body.encode()+file.read_bytes()+f"\r\n--{boundary}--\r\n".encode(),
                          {"Content-Type": "multipart/form-data; boundary="+boundary})
    else:
        request = Request(url, urlencode(fields).encode())
    with urlopen(request, timeout=40) as response:
        return json.load(response)["result"]


def handle(msg, owner):
    chat = msg.get("chat", {})
    if chat.get("type") != "private" or chat.get("id") != owner or msg.get("from", {}).get("id") != owner:
        return
    with TemporaryDirectory() as folder:
        try:
            files = render(msg.get("text", ""), folder)
        except ValueError:
            api("sendMessage", {"chat_id": owner, "text": HELP})
            return
        for path in files:
            api("sendDocument", {"chat_id": owner}, path)


def poll():
    owner = int(os.environ["OWNER_ID"])
    if owner <= 0 or not os.environ.get("BOT_TOKEN"):
        raise SystemExit("Set OWNER_ID and BOT_TOKEN")
    offset = 0
    while True:
        try:
            for update in api("getUpdates", {"offset": offset, "timeout": 25}):
                offset = update["update_id"] + 1
                handle(update.get("message", {}), owner)
        except (OSError, KeyError, ValueError):
            print("Telegram error. Check configuration and network. Resend failed drafts.", file=sys.stderr)
            time.sleep(5)


if __name__ == "__main__":
    if sys.argv[1:] == ["--telegram"]:
        poll()
    else:
        source = Path(sys.argv[1]) if len(sys.argv)>1 else Path(__file__).with_name("example.txt")
        folder = Path("output") / uuid4().hex[:8]
        folder.mkdir(parents=True, mode=0o700)
        print(*render(source.read_text(encoding="utf-8"), folder))
