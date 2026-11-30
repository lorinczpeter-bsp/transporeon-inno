"""A felső sáv „Súgó” panelének tartalma (műveleti leírás). Megjelenítés: bsp_guard.help_html."""

CIM = "Hartmann fuvarimport"

BEVEZETO = (
    "Az app a **Transporeonból** letöltött, Hartmann által odaítélt szállítmányokból és fuvarokból "
    "**InnoTMS-importfájlt** készít. Fuvarszám szerint összevonja a szállítmányokat, megkeresi az útvonalat a "
    "díjtáblában, kiszámolja a **fuvardíjat EUR-ban**, és letölthető xlsx-et ad. Az InnoTMS-be a feltöltést te "
    "végzed; az app nem tudja, mely fuvarok vannak már ott."
)

FEJEZETEK = [
    {
        "cim": "Tipikus menet",
        "szamozott": True,
        "pontok": [
            "A **Forrásfájlok** részen töltsd fel a két Transporeon-exportot, és frissítsd a díjtáblát.",
            "A **Feltöltési időszak** részen szűrj odaítélési dátumra és/vagy kirakodási határidőre (dátumtartomány "
            "vagy teljesítési hetek).",
            "Rendezd az **Ellenőrizendő eltéréseket** és az **Útvonalválasztásokat**.",
            "A **Fuvarlista ellenőrzése** táblában nézd át a fuvarokat, vedd ki az Import jelölést, amit nem kell "
            "feltölteni, majd **InnoTMS-import letöltése**.",
        ],
    },
    {
        "cim": "Forrásfájlok",
        "tipus": "lenyíló rész",
        "pontok": [
            "**1. Odaítélt szállítmányok** és **2. Odaítélt fuvarok**: a két Transporeon-export (xlsx). Mindkettő "
            "kell; a megbízói számok a fuvarok exportjából jönnek.",
            "**3. Aktuális fuvardíjak**: a Hartmann fuvardíjak Google-táblázata. A **Díjtábla frissítése** gomb "
            "újraolvassa; kiírja a használt ároszlopot. Ha a kapcsolat nem működik, a táblázat xlsx-változata "
            "feltölthető.",
            "Opcionálisan új **Final External ratesheet** (útvonalszabályok) és másik **InnoTMS-importminta** is "
            "feltölthető; alapból a beépítettet használja.",
        ],
    },
    {
        "cim": "Feltöltési időszak",
        "tipus": "lenyíló rész",
        "pontok": [
            "**Szűrés az odaítélés dátumára** (kapcsoló): mettől meddig, mindkét szélső nap beleszámít.",
            "**Szűrés a kirakodási határidőre**: nincs szűrés, dátumtartomány vagy **hétválasztás** (ISO-hét, "
            "hétfőtől vasárnapig). A két szűrő együtt is használható.",
            "Fuvarszinten szűr: ha egy szállítmány megfelel, a teljes fuvar bent marad (ezt külön jelzés mutatja). "
            "Alatta látszik, hány fuvar van a szűrésben.",
        ],
    },
    {
        "cim": "Ellenőrizendő eltérések és útvonalválasztás",
        "pontok": [
            "**Ellenőrizendő eltérések**: ha egy fuvar szállítmányainak eltér a be- vagy kirakodási napja, vagy más "
            "törzsadata, itt választod ki, melyik érvényes. Automatikusan nem dob el adatot.",
            "**Útvonalválasztás szükséges**: ha több irányítószám-szabály illik, vagy egy sem, válassz az ország "
            "árazott útvonalai közül. A döntés az azonos célterület minden fuvarjára érvényes.",
        ],
    },
    {
        "cim": "Fuvarlista ellenőrzése",
        "pontok": [
            "Szerkeszthető táblázat: **Import** jelölés, **berakodás és kirakodás** napja, **Kézi fuvardíj (EUR)** "
            "hiányzó tarifa esetén (indoklással; elsőbbséget kap a számított díjjal szemben).",
            "A pirossal kiemelt fuvaroknál még teendő van (hiányzó dátum, útvonal, súly, térfogat vagy ár).",
            "**Exportot akadályozó tételek**: ami miatt még nem tölthető le. Hibás tételt kijelölésből kivéve az "
            "export elérhetővé válik; nincs néma kihagyás.",
            "**InnoTMS-import letöltése**: az eredeti InnoTMS-sablon formátumában, a kijelölt fuvarokkal.",
            "**Számítás és forrásadatok ellenőrzése**: egy fuvarszámot kiválasztva látszik az összevonás, az útvonal "
            "és a díjszámítás.",
        ],
    },
    {
        "cim": "Díjszámítás",
        "pontok": [
            "Az összevont cbm **0–70 cbm között** a sáv EUR/cbm egységárával szorozva; **70 cbm felett fix díj**. "
            "A sávok folytonosak (pl. 10 < cbm ≤ 20).",
            "A díjtábla utolsó kitöltött **Price** oszlopát használja; hiányzó cellát nem pótol korábbi díjjal.",
            "Teljes pontossággal számol, csak a végösszeg kerekül 2 tizedesre. Nincs automatikus felár.",
        ],
    },
    {
        "cim": "Jó tudni",
        "pontok": [
            "A dátum- és útvonaldöntések csak az aktuális böngésző-munkamenetben élnek; oldalfrissítés után újra "
            "kell rendezni őket.",
            "Az első importokat néhány fuvarral ellenőrizd az InnoTMS-ben.",
        ],
    },
]

LABLEC = ""
