# Parkoviště – čí je auto (webová aplikace pro iPhone, offline)

## Verze 1: úplně offline
- Aplikace se jednou nainstaluje z interního webu na plochu iPhonu (Safari → Sdílet → **Přidat na plochu**).
- Data se do telefonu nahrají ručně tlačítkem **Načíst ze souboru (Excel / CSV)**: vybrat `Registr_Vozidel_Akt.xlsx` v aplikaci Soubory (OneDrive / SharePoint / iCloud).
- Data zůstanou uložená v telefonu. Kód, rozpoznávání textu (Tesseract OCR) i hledání běží bez sítě. Server žádná data nemá.
- Aktualizace dat: znovu nahrát novější Excel. Datum posledního nahrání je vidět nahoře.

## Co aplikace čte z Excelu
- List **Komplet**. Když chybí, vezme první list se sloupcem `RZ`.
- `RZ` = značka, `Jméno` = majitel. Zobrazí se i `Firma` a **Vjezd do**, které se bere z „End Time“ ve sloupci I, jinak z `DatDO`. Když vjezd končí do 30 dnů, je u data ⚠.
- Řádky, které ještě neplatí (`DatOD` v budoucnu) nebo už vypršely (`DatDO` v minulosti), se nezobrazí.
- Mobil: v Excelu zatím není. Až bude seznam mobilů, doplní se podle osobního čísla (`Os. č.`). Viz `CONFIG.PHONES_FILE` v `app.js`.
- Nastavení sloupců a listu: `CONFIG` na začátku `app.js`.

## Nasazení (jen kvůli instalaci aplikace)
1. Synology Web Station → nový web, kořen např. `/web/spz`, nahrát obsah této složky **bez dat** (složka `data/` může zůstat prázdná).
2. **HTTPS s důvěryhodným certifikátem je povinné**, protože iOS jinak nepustí kameru ani offline režim. Buď Let's Encrypt (DNS-01) na interním jménu, nebo certifikát interní CA nainstalovaný a povolený v iPhonu.
3. Dostupné jen z LAN: žádný VIP na FortiGate, firewall v DSM povolí 443 jen z firemních subnetů.
4. Potřeba iOS 16.4 nebo novější.

## Verze 2 (později): automatická aktualizace
V `app.js` nastavit `SERVER_SYNC: true`. Aplikace pak při otevření na firemní síti (nejvýš 1× za hodinu) stáhne `data/Registr_Vozidel_Akt.xlsx` ze serveru. Excel tam zrcadlí Synology Cloud Sync ze SharePointu.

## Aktualizace aplikace
Při změně souborů aplikace zvyš `VERSION` v `sw.js`. Telefony si novou verzi stáhnou při příštím otevření, když budou mít spojení se serverem.
