# Kralex Documents – machete printabile pentru Business Central

Extensie AL (per-tenant) cu machetele documentelor Kralex Food, pornind de la modelul în engleză.

| Document | Raport | Pornește de la | Layout Word |
|---|---|---|---|
| Aviz de însoțire (Delivery Note) | 50100 `KRX Delivery Note` | Livrare înregistrată (Posted Sales Shipment) | `src/Layout/KRXDeliveryNote.docx` |
| Factură (Sales Invoice) | 50101 `KRX Sales Invoice` | Factură înregistrată (Posted Sales Invoice) | `src/Layout/KRXSalesInvoice.docx` |
| Declarație de conformitate | 50102 `KRX Declaration of Conformity` | Livrare înregistrată | `src/Layout/KRXDeclConformity.docx` |

Pe paginile de livrări și facturi înregistrate apar butoane noi: **Delivery Note (Kralex)**, **Declaration of Conformity (Kralex)**, **Invoice (Kralex)**.

## Cum funcționează limba

- Toate textele fixe (titluri, capete de tabel, textul declarației) sunt **etichete (labels)** în rapoarte. La build, AL generează `Translations/Kralex Documents.g.xlf` cu toate textele în engleză.
- Pentru o limbă nouă se adaugă un fișier `Translations/Kralex Documents.<limba>.xlf` (ex. `ro-RO`, `de-DE`) cu traducerile. Același layout Word servește toate limbile.
- Fiecare raport alege automat limba și formatul (date, sume) după **Language Code** și **Format Region** de pe document, care vin din fișa clientului. Utilizatorul le poate schimba și la print.
- Descrierile de termeni de plată, metodă de plată și condiții de livrare sunt traduse din tabelele de traduceri standard BC.

## Structură

```
KralexDocuments/
  app.json
  src/Report/      rapoartele (dataset + etichete)
  src/Layout/      layout-urile Word
  src/Codeunit/    buffer livrare × lot (lot, dată expirare)
  src/PageExt/     butoanele de print
  Translations/    fișierele XLIFF
tools/generate_layouts.py   generează layout-urile Word de pornire din rapoarte
```

Layout-urile Word au fost generate cu `tools/generate_layouts.py` (citește etichetele și coloanele direct din rapoarte). Ele pot fi deschise și restilizate în Word (Developer > XML Mapping Pane). După ce un layout e modificat manual în Word, scriptul nu mai trebuie rulat pentru el, altfel suprascrie modificările.

## Presupuneri de verificat

- Versiune BC: `application` / `platform` 26.0, `runtime` 15.0. Se ajustează la versiunea tenantului.
- Interval ID-uri 50100–50149 și publisher „Kralex Food”; de verificat să nu se suprapună cu alte extensii.
- Rapoartele pornesc de la tabelele standard BC. Dacă folosiți o localizare RO de la partener (câmpuri fiscale suplimentare, serie/număr), acestea se adaugă ulterior.
- Lotul și data expirării se iau din înregistrările de articol (Item Ledger Entry) ale livrării.
- Textul declarației de conformitate (Reg. CE 178/2002, 852/2004, UE 1169/2011) este un punct de pornire și trebuie validat de Calitate.
- Numărul declarației = numărul livrării.

## Instalare (sandbox)

1. Deschide folderul `KralexDocuments` în VS Code cu extensia AL.
2. `AL: Download Symbols`, apoi `AL: Publish` către un **sandbox**.
3. Opțional, în **Report Selections – Sales** setezi rapoartele 50100/50101 ca implicite pentru Shipment/Invoice.
