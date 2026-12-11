"""LIOX ithalat siparis XML'inden 'Order Confirmation' on izlemesi (HTML -> PDF).

Crystal Reports tasarimindaki alan eslesmelerinin aynisini kullanir; amac,
rapor Designer'da kurulmadan once ciktinin nasil gorunecegini gostermektir.

Kullanim: python3 onizleme.py <veri.xml> [cikti.pdf]
"""
import base64
import html
import pathlib
import sys
import xml.etree.ElementTree as ET
from datetime import datetime

BASE = pathlib.Path(__file__).resolve().parent
SATIR_PER_SAYFA = 18  # Details bolumunde bir sayfaya sigan satir sayisi (yaklasik)


def tr_sayi(v, ondalik=2):
    s = f"{float(v):,.{ondalik}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def tarih(v):
    if not v or v.startswith("0001-"):
        return ""
    return datetime.fromisoformat(v[:19]).strftime("%d/%m/%Y")


def img64(ad):
    return "data:image/jpeg;base64," + base64.b64encode((BASE / "img" / ad).read_bytes()).decode()


def e(v):
    return html.escape(v or "")


class Kayit(dict):
    """XML'de bos alanlar hic yazilmaz; eksik alan bos metin doner."""

    def __missing__(self, anahtar):
        return ""


def siparisler(xml_yolu):
    kok = ET.parse(xml_yolu).getroot()
    gruplar = {}
    for r in kok.findall("REPORT_TABLE_NEW"):
        d = Kayit({c.tag: (c.text or "") for c in r})
        gruplar.setdefault(d["ORDER_M_ID"], []).append(d)
    for satirlar in gruplar.values():
        satirlar.sort(key=lambda d: int(d["D_SIRA_NO"] or 0))
    return gruplar


def sayfa_html(m, satirlar, sayfa, toplam_sayfa, son):
    yetkili = m["CARI_YETKILI"].strip()
    hitap = yetkili.split(",")[0].split()[0] if yetkili else "Sir/Madam"
    fax = m["CARI_FAX"].strip() or m["CARI_TEL"].strip()
    ref = m["M_NOT1"].strip() or m["BELGE_NO"]
    pb = m["PARA_BIRIM_HP"] or m["PARA_BIRIM_YP"]

    detay = "".join(
        f"<tr><td>{e(d['D_STOK_HIZMET_KOD'])}</td><td>{e(d['D_STOK_HIZMET_AD'])}</td>"
        f"<td class=r>{tr_sayi(d['D_MIKTAR'])}</td><td class=r>{tr_sayi(d['D_BIRIM_FIYAT_HP'])}</td>"
        f"<td class=r>{tr_sayi(d['D_TUTAR_ISKONTOLU_HP'])}</td></tr>"
        for d in satirlar
    )
    toplam = ""
    alt = ""
    if son:
        genel = sum(float(d["D_TUTAR_ISKONTOLU_HP"]) for d in m["_tum"])
        toplam = f"<tr class=top><td colspan=4></td><td class=r>{tr_sayi(genel)} {e(pb)}</td></tr>"
        teslim = m["M_GNL_NOT1"].strip() or "Within 6 Weeks"
        sevk = m["M_GNL_NOT2"].strip() or "SHIPING COMPLETE"
        odeme = m["ODEME_PLAN_AD"].strip() or (f"{m['VADE_GUN']} DAYS AFTER INVOICE" if m["VADE_GUN"] not in ("", "0") else "90 DAYS AFTER INVOICE")
        alt = f"""
        <div class=notlar>
          <p><b>DELIVERY DATE: {e(teslim)}</b></p>
          <p><b>{e(sevk)}</b></p>
          <p>Please confirm this order</p>
          <p class=bosluk><b>Payment: {e(odeme)}</b></p>
          <p><b>Best Regards.</b></p>
          <p><b>{e(m['KAYDEDEN_KULLANICI'])}</b><br><span class=unvan>{e(m['KAYDEDEN_KUL_NOTE1'])}</span></p>
          <img class=kase src="{img64('kase.jpg')}">
        </div>"""

    ust = ""
    if sayfa == 1:
        ust = f"""
        <table class=bilgi>
          <tr><th>Company</th><td>: {e(m['CARI_AD'])}</td></tr>
          <tr><th>Fax No</th><td>: {e(fax)}</td></tr>
          <tr><th>Contact</th><td>: {e(yetkili)}</td></tr>
          <tr><th>From</th><td>: {e(m['KAYDEDEN_KULLANICI'])}</td></tr>
          <tr><th>Subject</th><td>: ORDER</td></tr>
        </table>"""
        giris = f"<p class=hitap><b>Dear {e(hitap)}</b></p><p>Below pumps are our order.</p>"
    else:
        giris = ""

    adres = f"{m['FIRMA_ADRES_1']} {m['FIRMA_ILCE']} / {m['FIRMA_SEHIR']}"
    return f"""
    <section class=sayfa>
      <header><img class=logo src="{img64('logo.jpg')}"><h1>ORDER CONFIRMATION</h1></header>
      {ust}
      <div class=govde>
        <div class=sol>
          {giris}
          <table class=detay>
            <thead><tr><th>STOCK CODE</th><th>DESCRIPTIONS</th><th>QTY</th><th>U. PRICE</th><th>T. PRICE</th></tr></thead>
            <tbody>{detay}{toplam}</tbody>
          </table>
          {alt}
        </div>
        <div class=sag>
          <p><b>Date:</b></p><p>{tarih(m['BELGE_TARIH'])}</p>
          <p class=ara><b>Ref. No:</b></p><p>{e(ref)}</p>
          <p class=ara><b>Page:</b></p><p>{sayfa}/{toplam_sayfa}</p>
        </div>
      </div>
      <footer>
        <span class=form>F7.04-02 Rev.0</span>
        <b>{e(m['FIRMA_AD'])}</b><br>{e(adres)}<br>
        Tel: {e(m['FIRMA_TEL'])} Faks: {e(m['FIRMA_FAX'])} <u>{e(m['FIRMA_EMAIL'])}</u> <u>{e(m['FIRMA_WEB_SITE'])}</u>
      </footer>
    </section>"""


CSS = """
@page { size: A4; margin: 0 }
* { box-sizing: border-box }
body { margin: 0; font-family: 'Liberation Sans', Arial, sans-serif; font-size: 9pt; color: #000 }
.sayfa { width: 210mm; height: 297mm; padding: 10mm 15mm 8mm 18mm; position: relative; page-break-after: always; display: flex; flex-direction: column }
header { text-align: center }
.logo { height: 17mm }
h1 { font-size: 17pt; margin: 3mm 0 2mm }
.bilgi th { text-align: left; width: 20mm; font-weight: bold; padding: 1px 0 }
.bilgi td { padding: 1px 0 }
.govde { display: flex; flex: 1; margin-top: 4mm }
.sol { flex: 1; padding-right: 3mm }
.sag { width: 22mm; border-left: 0.5pt solid #000; padding: 3mm 0 0 3mm; font-size: 7.5pt; height: 140mm }
.sag p { margin: 0 0 1.5mm } .sag .ara { margin-top: 5mm }
.hitap { margin-top: 3mm }
.detay { border-collapse: collapse; width: 100%; margin-top: 4mm; font-size: 7.5pt }
.detay th, .detay td { border: 0.5pt solid #000; padding: 1px 3px; white-space: nowrap }
.detay th { font-weight: normal; text-align: left }
.detay td:nth-child(2) { white-space: normal }
.detay .r { text-align: right }
.detay tr.top td:not(:last-child) { border: none }
.notlar { margin-top: 8mm } .notlar p { margin: 0 0 2.5mm } .bosluk { margin-top: 12mm !important }
.unvan { font-weight: normal; font-size: 8pt }
.kase { height: 16mm }
footer { text-align: center; font-size: 7pt; line-height: 1.35 }
footer .form { position: absolute; left: 18mm; bottom: 22mm; font-family: 'Liberation Serif', serif; font-size: 9pt }
"""


def main():
    xml_yolu = sys.argv[1]
    cikti = pathlib.Path(sys.argv[2] if len(sys.argv) > 2 else BASE / "onizleme.pdf")
    sayfalar = []
    for satirlar in siparisler(xml_yolu).values():
        m = Kayit(satirlar[0], _tum=satirlar)
        parcalar = [satirlar[i:i + SATIR_PER_SAYFA] for i in range(0, len(satirlar), SATIR_PER_SAYFA)]
        for n, p in enumerate(parcalar, 1):
            sayfalar.append(sayfa_html(m, p, n, len(parcalar), n == len(parcalar)))
    doc = f"<!DOCTYPE html><html><head><meta charset=utf-8><style>{CSS}</style></head><body>{''.join(sayfalar)}</body></html>"
    html_yol = cikti.with_suffix(".html")
    html_yol.write_text(doc, encoding="utf-8")

    # PDF'i Node Playwright ile bas (Chromium)
    import subprocess
    js = ("const {chromium}=require('playwright');(async()=>{const b=await chromium.launch();"
          "const p=await b.newPage();await p.goto(process.argv[1]);"
          "await p.pdf({path:process.argv[2],format:'A4',printBackground:true});await b.close();})();")
    subprocess.run(["node", "-e", js, html_yol.as_uri(), str(cikti)], check=True)
    print("yazildi:", cikti)


if __name__ == "__main__":
    main()
