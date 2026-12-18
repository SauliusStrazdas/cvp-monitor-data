# CVP Monitor V3.9 – virtualus integracinis kandidatas (2026-12-18)
Ne produkcija. Šio paketo scenarijai ir bandymai yra izoliuoti. Testinių duomenų nepaskelbti kaip oficialių pirkimų. Šaltinio HTTP 403 ir naujos imties pilnumas tebėra neatliktas gamybinis vartas.

## Apjungimas
V3.8 Office Script (importas, ID, BVPŽ 55, versijų istorija, susiejimas su keliomis vietomis) ir nepriklausomas Python patikrinimas (atskirai skaičiuojami unikalūs juridiniai kodai, aktualūs ID, sutarties vertė, archyvo prieaugis, vietų ryšiai, dokumentai).
V3.9 ištaisytas archyvo praradimas, kai stebėtos sutarties naujas galiojimas jau pasibaigęs. Jeigu sutarties ID jau archyve, naujesnė versija įrašoma nepaisant galiojimo. Anksčiau nestebėtos, jau pasibaigusios sutartys neįtraukiamos į kasdienį pokyčių srautą; retrospektyvus archyvo papildymas atskiras sprendimas. Pasibaigimo istorija atskiriama pagal ID ir pabaigos datą.
 
## Paleidimas (Python 3.12, Node 24, be papildomų paketų)
Iš katalogo:
- `node test.cjs` – 41 scenarijų bandymas (tik asmeniniame pakete; senų scenarijų kodas į viešą šaką nekeltas).
- `python -m unittest -v test_integration` – 17 integracinių bandymų.
- `cd upstream && python -m unittest -v test_upstream` – 25 šaltinio ir registro bandymai.
- `audit_readonly_TEST_ONLY.ts` – tik skaitymo Excel patikros kandidatas; Node sintaksės patikra nėra tikros Office Scripts API patikra.
- Asmeniniame pakete: `native_full_migration.ts` ir `native_full_verify_TEST_ONLY.ts` – ankstesnės V3.8 bandymo kopijos migravimo ir formatavimo įrankiai, ne paleisti šios versijos native testai.

Integracinis modelis:
`capture.json` + 57 atskiros CSV imitacijos → hash / eilučių skaičius / kodų aprėptis / data / HTTP 200 / išorinio turinio apsauga → iš anksto validuojamas CSV → Office Script imitacija → nepriklausoma Python kontrolė → izoliuotas rezultatų katalogas, be publikavimo.
Orchestrator priima tik TEST manifestą. Manifestas negali savaime įrodyti oficialaus šaltinio pilnumo ar autentiškumo. GitHub šakoje naudojami sintetiniai juridiniai kodai, sutartys ir adresai.
Vardas pagal datą, ne mtime; konfliktas arba pasenusi data blokuojami. Modelis negali priskirti nežinomos vietos spėdamas ar sukurti nežinomų garanto datų. Ankstesnė būsena tikrinama SHA; originalas nekeičiamas.

## Gamybiniai vartai (neįvykdyti)
1. Oficialaus prieigos kanalo leidžiamas CSV / API, visos 57 įstaigos ir BVPŽ 55, pilnumo patvirtinimas. Jeigu atsakymas 403, jokio apėjimo ar duomenų išvalymo.
2. Patikrinti faktinę kiekvieno trūkstamo dokumento datą ir ryšį su vieta; neįrodytas reikšmes palikti kaip nežinomas.
3. Bandomosios Excel kopijos native migracija, atskiras importo ir nepriklausomo audito palyginimas. Sąlyginio formatavimo diapazonus patikrinti augant lentelei. 
4. Testinis Power Automate srautas vienu vykdymu, backup, patikra ir klaidų šaka; tik po 2 suplanuotų sėkmingų vykdymų + 7 dienų stebėsenos svarstyti produkcinį perjungimą. Senas aktyvus srautas neturi lygiagrečiai rašyti į naują darbaknygę.

`python -m unittest -v test_vda` – 9 VDA antrinio sutikrinimo atvejai. Tai tik nepriklausomas palyginimas, ne importavimo šaltinis.
