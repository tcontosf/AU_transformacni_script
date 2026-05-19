# KB Fraud Activity Log Viewer — Transformační skript

Převede CSV export z Kibany (auditní logy) na čitelný Excel report pro Fraud tým, soudy a policii.

## Požadavky

- Python 3.8+
- pip install -r requirements.txt

## Použití

```bash
python transform_report.py <kibana_export.csv> [vystup.xlsx]
```

Pokud výstupní soubor není zadán, vytvoří se ve stejné složce jako vstup s příponou `_REPORT.xlsx`.

**Příklad:**
```bash
python transform_report.py AntiFraud_Logs.csv
# → AntiFraud_Logs_REPORT.xlsx
```

## Co skript dělá

- Přeloží technické názvy sloupců do češtiny
- Přeloží kódy auditních událostí (AU_xxxx) z oficiálního KB codebooku
- Přeloží kanály dle číselníku CB_Channel
- Parsuje `body.objectsBefore` / `body.objectsAfter` do čitelné podoby
- Generuje lidsky čitelný narativ pro každý řádek
- Generuje souhrnný narativ ve třech pohledech: BaPo / Klient / Účet
- Označí neregistrované auditní události (nejsou pod HI-MAC kontrolou)

## Struktura výstupu (Excel)

| List | Obsah |
|---|---|
| Auditni Log | Tabulka se všemi událostmi + narativ per řádek |
| Souhrnný narativ | Pohled BaPo / Klient / Účet |
| Codebook (zkratky) | Referenční seznam všech AU kódů |

## Podporované AU kódy (parsování body.objects)

- `AU_NCA004` — Autorizace otevření účtu
- `AU_NCA006` — Logování zobrazení podmínek u dalšího účtu
- `AU_NCA007` — Logování hlášky u výběru vlastního čísla účtu
- `AU_NCA009` — Vygenerování dílčí smlouvy o sjednání BU
- `AU_NCA026` — Sjednání prvního běžného účtu s tarifem
- `AU_NCA5xx` — Neregistrované události (označeny varováním)
- `DPS001` — Výběr tarifu
- `DPS002` — Nabídka tarifu
- ostatní kódy — fallback (formátovaný JSON)

## Poznámky

- Codebook je načítán přímo ze zdrojového kódu — vychází z oficiálního KB katalogu AU
- Číselník kanálů (CB_Channel) je zabudován dle oficiální dokumentace KB
- Skript nikdy nevymýšlí překlady — neznámé hodnoty zobrazuje raw
- Neregistrované AU události jsou explicitně označeny jako nepoužitelné před soudem
