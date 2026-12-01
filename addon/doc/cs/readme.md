# BOA: Better Office Accessibility

BOA je výkonná sada vylepšení přístupnosti pro Microsoft Office, která vznikla jako výsledek vývoje podporovaného umělou inteligencí a je navržena tak, aby výrazně zlepšila práci uživatelů odečítače obrazovky NVDA. Celý zdrojový kód byl vygenerován pomocí nástroje Anti Gravity 2.0. Přímo opravuje nepřístupné prvky uživatelského rozhraní a zavádí rychlé navigační nástroje pro Excel, Word a PowerPoint.

---

## ⌨️ Přehled klávesových zkratek
* Prefix označuje kombinaci NVDA plus E (výchozí nastavení, lze změnit v dialogu Klávesové zkratky).

| Funkce | Kombinace kláves | Kontext / Poznámky |
| :--- | :--- | :--- |
| **Vstup do příkazového režimu** | `[Prefix]` (Výchozí: `NVDA+E`) | Aktivuje příkazový režim s prefixem (spustí vysoké pípnutí) |
| **Zrušení příkazového režimu** | `Escape` | Ukončí příkazový režim s prefixem |
| **VYLEPŠENÍ PRO EXCEL** | | |
| **Analýza rozvržení listu** | `[Prefix]`, poté `L` | Spusťte v Excelu před procházením datových bloků |
| **Skok na nejbližší datový blok** | `[Prefix]`, poté `J` | Vyžaduje nejprve spuštění analýzy rozvržení |
| **Otevření hromadného organizátoru listů** | `[Prefix]`, poté `X` | Otevře přístupný dialog pro změnu pořadí listů |
| **Oznamovač nezpracovaných vzorců** | `[Prefix]`, poté `F2` | Jedno stisknutí přečte řetězec nezpracovaného vzorce |
| **Pokročilý editor vzorců** | `[Prefix]`, poté dvakrát `F2` | Dvojité stisknutí otevře přístupný víceřádkový editor vzorců |
| **Předchůdci (Trace Precedents)** | `[Prefix]`, poté `Shift+P` | Funkce Předchůdci v přístupné podobě. |
| **Závislosti (Trace Dependents)** | `[Prefix]`, poté `Shift+D` | Funkce Závislosti v přístupné podobě; stisknutím Enter na buňce se na ni okamžitě přesunete. |
| **Podrobné podmíněné formátování**| `[Prefix]`, poté `F` | Oznámí úplné podrobnosti formátování zaměřené buňky |
| **Přesunout aktivní list doleva** | `NVDA+Shift+LeftArrow` | Posune aktivní list o jednu pozici nahoru |
| **Přesunout aktivní list doprava** | `NVDA+Shift+RightArrow` | Posune aktivní list o jednu pozici dolů |
| **Přesunout list na začátek/konec** | `NVDA+Shift+Home` / `End` | Přesune list na samý okraj sešitu |
| **Skrýt / Zobrazit řádek** | `Ctrl+9` / `Ctrl+Shift+9` | Nativní klávesová zkratka; BOA explicitně oznámí změnu viditelnosti |
| **Skrýt / Zobrazit sloupec** | `Ctrl+0` / `Ctrl+Shift+0` | Nativní klávesová zkratka; BOA explicitně oznámí změnu viditelnosti |
| **Zobrazit sloupec (záložní zkratka)** | `NVDA+Ctrl+Shift+0` | Obchází konflikty klávesových zkratek vstupního jazyka systému Windows |
| **Přiřadit buňku do paměťového slotu** | `[Prefix]`, poté `Shift+1` až `Shift+9` | Přiřadí aktuální buňku do slotu sledování na pozadí |
| **Přečíst sledovaný slot buňky** | `[Prefix]`, poté `1` až `9` | Vyvolá a přečte hodnotu přiřazeného slotu |
| **Přímý skok na slot** | `Alt` + `1` až `9` | Okamžitě přesune kurzor na sledovaný slot |
| **Skok zpět na předchozí buňku** | `[Prefix]`, poté `\` | Po kontrole slotu vás okamžitě přenese zpět |
| **Dialog správce slotů** | `[Prefix]`, poté `Alt+M` | Otevře dialog pro zobrazení a správu všech aktivních sledování |
| **Přepnout sledování na pozadí** | `[Prefix]`, poté `M` | Ručně přepíná sledování výpočtů na pozadí |
| **Vymazat všechny paměťové sloty** | `[Prefix]`, poté `Backspace` | Vymaže všechna uložená sledování buněk na pozadí |
| **VYLEPŠENÍ PRO POWERPOINT** | | |
| **Analyzátor rozvržení snímku** | `[Prefix]`, poté `L` | Analyzuje a oznámí prostorové rozvržení aktuálního snímku |
| **Analyzátor dokumentu** | `[Prefix]`, poté `D` | Vygeneruje podrobný obsah a zprávu o stavu prezentace |
| **Hromadný organizátor snímků** | `[Prefix]`, poté `X` | Otevře přístupný dialog pro změnu pořadí více snímků |
| **VYLEPŠENÍ PRO WORD** | | |
| **Auditor formátování** | `[Prefix]`, poté `F` | Zkontroluje aktuální dokument z hlediska nekonzistentního formátování |
| **Analyzátor dokumentu** | `[Prefix]`, poté `D` | Analyzuje rozvržení a strukturu aktuálního dokumentu Word |
| **Analyzátor prvků dokumentu** | `[Prefix]`, poté `E` | Otevře dialog Analyzátoru prvků pro kontrolu, navigaci a úpravu 20 typů prvků dokumentu Word |
| **Přečíst poznámku pod čarou na kurzoru** | `[Prefix]`, poté `N` | Jedno stisknutí přečte poznámku pod čarou na kurzoru včetně formátování a vložených objektů |
| **Prohlížeč / Editor poznámek pod čarou** | `[Prefix]`, poté dvakrát `N` | Rychlé dvojité stisknutí otevře formátovaný prohlížeč bohatých poznámek (pro složité poznámky) nebo editor poznámek |
| **Přečíst vysvětlivku na kurzoru** | `[Prefix]`, poté `Shift+N` | Jedno stisknutí přečte vysvětlivku na kurzoru včetně formátování a vložených objektů |
| **Prohlížeč / Editor vysvětlivek** | `[Prefix]`, poté dvakrát `Shift+N` | Rychlé dvojité stisknutí otevře formátovaný prohlížeč bohatých poznámek (pro složité poznámky) nebo editor poznámek |
| **Přečíst komentář a odpovědi** | `[Prefix]`, poté `C` | Jedno stisknutí přečte komentář na kurzoru, autora, stav vyřešení, počet odpovědí a poslední odpověď |
| **Editor komentářů a odpovědí** | `[Prefix]`, poté dvakrát `C` | Rychlé dvojité stisknutí otevře editor komentářů a prohlížeč vláken odpovědí |
| **Skok zpět z podokna poznámek** | `[Prefix]`, poté `\` | Obnoví kurzor na uloženou pozici v hlavním dokumentu po úpravách v podokně poznámek pod čarou nebo vysvětlivek ve Wordu |

*(Všem těmto příkazům lze také přiřadit přímé samostatné klávesové zkratky v dialogu Klávesové zkratky NVDA v kategorii `BOA (Better Office Accessibility)`.)*

---

## 🚀 Funkce

### Vylepšení pro Excel

#### 1. Analyzátor rozvržení listu a ukládání do mezipaměti
Okamžitě prohledá libovolný list v Excelu, abyste porozuměli jeho struktuře, skrytým prvkům a datovým blokům.

* **Jak to funguje:** BOA rychle prohledá list a oznámí aktivní datové bloky. Upozorní vás také na **skryté karty listů**, aktivní **filtry**, **režimy uzamčení** a **skryté vnější okraje** (například pokud jsou skryty sloupce u pravého okraje listu, což vám zabrání přehlédnout data mimo obrazovku).
* **Navigace v datech:** Po prohledání můžete pomocí klávesových zkratek pro skok na datové bloky okamžitě přesouvat kurzor mezi nalezenými datovými bloky a snadno tak přeskočit tisíce prázdných buněk.

#### 2. Hromadný organizátor listů
Okamžitě změňte pořadí a uspořádejte více listů najednou pomocí plně přístupného dialogu.

* **Jak to funguje:** Otevře dialog, ve kterém můžete vybrat list a přiřadit mu novou pozici. Naplánované přesuny jsou uvedeny v datové tabulce (stisknutím `Del` odstraníte chybný záznam). Klikněte na `OK` a váš sešit se okamžitě přeuspořádá.

#### 3. Rychlý přesun listů
Přesuňte aktivní list doleva, doprava, na samý začátek nebo na samý konec okamžitě pomocí klávesových zkratek.

#### 4. Přístupné přejmenování listu
* Při přejmenovávání listu má NVDA standardně potíže se čtením znaků, které píšete.
* BOA vkládá vlastní třídu `ExcelSheetRenameEdit`, která využívá engine `SafeRichEdit`, což znamená, že při přejmenovávání můžete přesně číst po znacích, slovech nebo řádcích. To slouží jako vylepšení stávajícího výchozího chování při přejmenování.

#### 5. Sledování skrytých řádků a sloupců
* Proaktivně sleduje váš pohyb po mřížce, aby vám neunikla skrytá nebo filtrovaná data.
* **Překročení fragmentovaných buněk:** Pokud přeskočíte silně fragmentovanou nebo skrytou část mřížky (např. přesun z řádku 3 na řádek 10, protože řádky 4–9 jsou skryté), BOA explicitně oznámí „Řádky 4 až 9 skryty“. Tím zajistí, že vždy víte, kdy byla ve struktuře přeskočena data.

#### 6. Oznamovač podmíněného formátování
* Automaticky čte barvu, styl písma a stínování pozadí buněk, které byly dynamicky změněny pravidly podmíněného formátování v Excelu.
* Poskytuje vám skutečný vizuální stav buňky namísto pouhé nezpracované základní hodnoty. Při prvním zaměření buňky oznámí „má podmíněné formátování“ a některé další drobné podrobnosti. Pro úplné informace použijte podrobnou klávesovou zkratku NVDA+E a F.

#### 7. Lepší oznamování výběru
Čte, zda je buňka nebo oblast vybrána, nebo zda byl výběr zrušen.

#### 8 Sledování buněk:
* **Sledování buněk:** Pomocí příkazových cest přiřaďte konkrétní buňky do paměťových slotů. Kdykoli se k nim můžete vrátit a přečíst je pomocí přiřazeného číselného slotu.
* **Nepřetržité sledování:** Buňky ve slotech jsou automaticky sledovány na pozadí. Pokud Excel spustí přepočet nebo úpravu buňky, BOA okamžitě oznámí novou hodnotu. Přepínejte ručně nebo vymažte vše pomocí příkazových slotů.
* **Excel: Vylepšení Sledování buněk Pro:** 
    - **Dialog správce slotů (`NVDA+E`, poté `Alt+M`):** Otevře dialog se seznamem všech aktivně sledovaných buněk. Stisknutím `Enter` na některou z nich okamžitě skočíte.
    - **Skok zpět (`NVDA+E`, poté `\`):** Po kontrole slotu vás okamžitě přenese zpět na předchozí pracovní buňku.
    - **Přímý skok na slot (`Prefix + Alt` + `Číslo slotu`):** Obejde standardní postup a okamžitě skočí na přiřazený slot buňky.

#### 9 Pokročilý editor
* **Excel: Pokročilý editor (přístupný editor vzorců):** Zásadní přínos pro úpravu rozsáhlých vzorců.
    - **Jedno stisknutí `NVDA+E`, poté `F2`:** Okamžitě oznámí nezpracovaný řetězec vzorce aktivní buňky (nebo oznámí „Žádný vzorec“).
    - **Dvojité stisknutí `NVDA+E`, poté `F2`:** Otevře plně přístupný víceřádkový editor pro bezpečnou úpravu rozsáhlých vnořených vzorců. Nativní klávesa `Enter` vkládá zalomení řádků pro snadné čtení a `Ctrl+Enter` uloží vzorec zpět do Excelu.
    - *Bezpečnostní kontroly:* Bezpečně zachytí syntaktické chyby dříve, než poškodí váš list, a detekuje chyby po výpočtu (jako `#NÁZEV?` nebo `#DĚLENÍ_NULOU!`), aby vás okamžitě varoval, pokud se vzorec pokazil.

#### 10 Vylepšení kontroly a vyhodnocování vzorců:
* **Excel: Kontrola a vyhodnocování vzorců:** Přidány vlastní klávesové zkratky (`NVDA+E`, poté `Shift+P` a `NVDA+E`, poté `Shift+D`) pro spolehlivé sledování předchůdců a závislostí. Nativní dialog Excelu „Vyhodnotit vzorec“ je navíc nyní plně přístupný; NVDA automaticky čte vyhodnocené výsledky při procházení jednotlivých kroků výpočtu!

### Vylepšení pro PowerPoint

#### 1. Přístupný výběr barev
* Zpřístupňuje dialog Vlastní barvy v aplikaci PowerPoint.
* Správně identifikuje a explicitně čte editační pole „Červená“, „Zelená“ a „Modrá“ (přepsáním třídy `PowerPointRGBEdit`).
* Mapuje dříve neviditelné vstupní pole Hex, takže NVDA dokáže čistě přečíst celou hexadecimální hodnotu barvy.

#### 2. Podpora standardní mřížky barev
* Pohyb po šestiúhelníkové mřížce barev „Standardní“ v aplikaci PowerPoint se běžně čte jako „Grafika“ nebo zůstává zticha.
* BOA sleduje pohyb kurzorových šipek po šestiúhelníku, na pozadí načítá skrytou hodnotu barvy a v reálném čase vám ji oznamuje (např. „Barva #FF0000“).

#### 3 Hromadný organizátor snímků:
* **PowerPoint: Hromadný organizátor snímků (experimentální) (`NVDA+E`, poté `X`):** Podobně jako u funkce v Excelu můžete nyní okamžitě měnit pořadí, přesouvat a uspořádávat více snímků PowerPointu najednou pomocí plně přístupného dialogu.

#### 4 Analyzátor rozvržení snímku
* **PowerPoint: Analyzátor rozvržení snímku (experimentální) (`NVDA+E`, poté `L`):** Okamžitě prohledá aktuálně aktivní snímek, abyste porozuměli jeho prostorovému rozvržení a omezením přístupnosti, což zajišťuje zcela plynulou a pohotovou práci s odečítačem obrazovky. Zde tedy získáte podrobnosti o aktuálním snímku podobně jako v analyzátoru rozvržení listu v Excelu.


#### 5 Kompletní analyzátor dokumentu [PPT]
* **PowerPoint: Kompletní analyzátor dokumentu (experimentální) (`NVDA+E`, poté `D`):** Vysoce pokročilý nástroj přístupnosti zpracovávaný na pozadí, který zmapuje celou prezentaci bez zamrznutí hlasového výstupu NVDA. Poskytuje podrobně procházitelný virtuální obsah, detekuje neshody v pořadí čtení (vizuální pořadí vs. pořadí Z), označuje snímky s „zdí textu“ a mapuje složité objekty, jako jsou obrázky SmartArt a datové tabulky.

#### 6 Vylepšení přesunu [úpravy] tvarů:
* **PowerPoint: Zvukový režim přesunu tvarů (experimentální):** Zavádí 3D prostorové zvukové signály na plátno aplikace PowerPoint. Poskytuje zvukovou zpětnou vazbu udávající směr a okrajové limity objektu při jeho přesouvání, což výrazně zlepšuje prostorovou orientaci.

### Vylepšení pro Word:
#### 1. Analyzátor dokumentu inspirovaný a odvozený z doplňku Word Access od Paula:
* **Word: Analyzátor dokumentu (`NVDA+E`, poté `D`):** Okamžitě zobrazí strukturální přehled vašeho dokumentu Word. *(Zvláštní poděkování a uznání patří Paulovi: Tato funkce byla přímo inspirována jeho skvělým doplňkem „Word Access“. Jsme mu hluboce vděční za jeho průkopnickou práci v této oblasti!)*

#### 2. Auditor formátování
* **Word: Auditor formátování (`NVDA+E`, poté `F`):** Prohledá dokument Word z hlediska nekonzistentního formátování, aby pomohl dodržet vizuální standardy.

#### 3. Engine pro poznámky pod čarou, vysvětlivky a komentáře
Jednotný systém pro čtení, procházení a úpravu anotací ve Wordu v moderní verzi Microsoft 365 (UIA) i v klasickém Wordu.

* **Režim navigace po znacích a slovech:** Nakonfigurujte **poznámky pod čarou**, **vysvětlivky** a **komentáře** nezávisle v nastavení BOA (`Výchozí chování NVDA`, `Oznamovat obsah (pouze řeč)` nebo `Oznamovat obsah se zvukovými signály (pípnutí)`). Poznámky pod čarou se ve výchozím nastavení čtou plynule v textu; volitelné jemné tóny (**600 Hz** počáteční / **400 Hz** koncový) oddělují obsah anotace od hlavního textu a pohyb uvnitř komentované fráze zabraňuje opakovanému oznamování.
* **Režim plynulého čtení a Plynulého čtení dokumentu (Say All):** Volitelně oznamuje poznámky pod čarou, vysvětlivky a komentáře přímo v textu během **plynulého čtení (Say All)**, čtení po řádcích, odstavcích a blocích (ve výchozím nastavení `Vypnuto`, nebo lze přepnout na `Pouze řeč` či `Řeč se zvukovými signály` se samostatnými zaškrtávacími políčky pro poznámky pod čarou, vysvětlivky, aktivní komentáře a ignorování vyřešených komentářů). Bohaté poznámky plynule a ve správném pořadí čtou vnořené seznamy, hypertextové odkazy, tabulky, obrázky, grafy, vložené objekty a rovnice.
* **Kontrola na vyžádání a chytré směrování (`NVDA+E`, poté `N`, `Shift+N`, `C`):**
    - **Jedno stisknutí:** Přečte poznámku pod čarou (`N`), vysvětlivku (`Shift+N`) nebo komentář (`C`) na pozici kurzoru – včetně autora, stavu vyřešení, počtu odpovědí a poslední odpovědi u komentářů.
    - **Dvojité stisknutí (`< 0,5 s`):**
        * **Prosté textové poznámky:** Otevře **Editor poznámek** se 4sloupcovým přehledem (`Značka / Index`, `Obsah`, `Stránka`, `Náhled`) nebo **stromovým zobrazením složek `Stránka X`** (`Alt+V`), které umožňuje upravovat a ukládat prostý text (`Alt+S` / `Ctrl+S`).
        * **Složité poznámky (Prohlížeč bohatých poznámek):** Poznámky obsahující tabulky, obrázky, grafy, rovnice, seznamy, odkazy nebo pole se otevřou v procházitelném **prohlížeči režimu prohlížení** (v NVDA 2026.3+, ve starších verzích se plynule přepne do Editoru poznámek), přičemž zachovávají klikatelné odkazy a strukturované tabulky. Použijte **`Alt+W`** (*Upravit ve Wordu*), **`Alt+P` / `Alt+N`** (*Předchozí / Další poznámka*, pokud existují alespoň 2 poznámky), **`Alt+L`** (*Seznam všech poznámek*), **`Alt+E`** (*Upravit prostý text*, pouze u prostých poznámek), **`Alt+C`** (*Kopírovat*) nebo **`Escape`** (*Zavřít*).
        * **Komentáře:** Otevře **Editor komentářů a prohlížeč vláken** se 3sloupcovým seznamem (`Autor`, `Stav`, `Náhled komentáře`) nebo **stromovým zobrazením komentářů a odpovědí** (`Alt+V`), upravitelným polem komentáře (`Alt+S` / `Ctrl+S`) a panelem odpovědí pouze pro čtení.
* **Hlášení stránky a přetečení + bezpečnostní ochrana:** Zobrazuje jak stránku odkazu v hlavním textu, tak informaci o tom, zda poznámka pod čarou přetéká na další stránku, nebo kde se nachází tělo vysvětlivky. Úprava prostého textu je u bohatých poznámek bezpečně zablokována, aby nedošlo k náhodnému smazání vložených tabulek, obrázků, odkazů nebo rovnic – místo toho vás navede na možnost **Upravit ve Wordu (`Alt+W`)**.
* **Úprava ve Wordu a návratová kotva (`NVDA+E`, poté `\`):** Výběrem možnosti **Upravit ve Wordu (`Alt+W`)** v Prohlížeči poznámek nebo Editoru poznámek skočíte přímo do podokna poznámek pod čarou / vysvětlivek ve Wordu a čistě se přečte aktuální řádek. Po dokončení úprav stiskněte **`NVDA+E`, poté `\`** pro přímý návrat na přesné uložené místo v hlavním dokumentu a přečtení obnoveného řádku.
* **Klávesové zkratky dialogu:** Uvnitř editorů poznámek a komentářů stiskněte **`Alt+V`** pro přepnutí zobrazení (`Seznam` / `Stromové zobrazení`), **`Ctrl+Tab` nebo `F6`** pro přesun mezi seznamem či stromem poznámek/komentářů a textovým editorem, **`Alt+B`** pro otevření formátovaného prohlížení, **`Alt+S` nebo `Ctrl+S`** pro uložení a **`Escape`** pro zrušení/zavření.
* **Přizpůsobitelná gesta:** Všechny skripty na vyžádání lze také přiřadit přímo v dialogu Klávesové zkratky NVDA v kategorii `BOA (Better Office Accessibility)`.

#### 4. Analyzátor prvků dokumentu (`NVDA+E`, poté `E`)
Neblokující pracovní prostředí pro Word určené ke skenování, prozkoumávání, navigaci a úpravě prvků dokumentu bez zamrznutí NVDA.

* **20 typů prvků (`Alt+E`):** Kontrolujte **komentáře**, **revize (sledování změn)**, **poznámky pod čarou**, **vysvětlivky**, **záložky**, **nadpisy / tituly**, **tabulky**, **hypertextové odkazy**, **pole**, **formulářová pole**, **ovládací prvky obsahu**, **plovoucí tvary (kresby)**, **vložené tvary (textová vrstva)**, **rámce**, **oddíly**, **pravopisné chyby**, **gramatické chyby**, **matematické rovnice**, **citace a odkazy** a **titulky (obrázků a tabulek)**.
* **5 rozsahů hledání (`Alt+S`) a postupné načítání:** Prohledávejte **výběr / oblast kurzoru** (nebo okolní odstavec), **celý dokument**, **aktuální stránku**, **od kurzoru po konec dokumentu** nebo **od začátku dokumentu po kurzor**. Rozsáhlé dokumenty se skenují v pohotových dávkách s tlačítkem **Načíst další (`Alt+L`)** pro načtení dalších položek na vyžádání.
* **Zobrazení seznamu a chytré stromové zobrazení (`Alt+V`):** Okamžitě přepínejte mezi plochým **seznamem** a typově orientovaným **stromovým zobrazením** bez nutnosti opětovného skenování Wordu – včetně vnořených úrovní osnovy H1–H9 pro nadpisy, kotevních složek `Stránka X` s odznaky přetečení pro poznámky pod čarou a vysvětlivky, složek Aktivní vs. Vyřešené s rozbalovacími odpověďmi pro komentáře, stavu ověření bibliografie (Ověřené vs. Nevyřešené) pro citace, kategorií Chybí alternativní text vs. Má alternativní text / Textová pole pro tvary, Jednotná vs. Nepravidelná struktura pro tabulky a seskupených kategorií pro revize, hypertextové odkazy, záložky, titulky, pole, ovládací prvky obsahu a rovnice.
* **Bohatý náhled metadat (`Alt+P`):** Přečtěte si na první pohled podrobnosti specifické pro daný prvek – například lineární matematické rovnice a okolní kontext, ověření bibliografického zdroje a kontext věty pro citace, kontrolu přilehlého obrázku/tabulky pro titulky, nastavení stránky oddílu (okraje v cm, velikost papíru, orientace, typ zalomení), stav/nápovědu formulářových polí, typy a stavy zaškrtnutí ovládacích prvků obsahu, rozměry tvarů a rámců, návrhy pravopisu a pokyny ke kontrole v Editoru Microsoft pro gramatické chyby.
* **Přímé akce a klávesové zkratky:**
    - **Navigace a čtení:** **`Enter`** nebo **`Alt+G`** (*Přejít na* prvek ve Wordu nebo rozbalit/sbalit složku ve stromovém zobrazení), **`Ctrl+Tab` / `F6`** (přepínání mezi filtry a výsledky), **`Space`** (přečtení celého textu / stavu složky), **`Ctrl+Space`** (oznámení poslední odpovědi na komentář), **`Alt+C`** (*Kopírovat vše* – souhrn), **`Escape`** (*Zavřít*).
    - **Úpravy a akce:** **`Alt+O` / `Ctrl+O`** (*Otevřít odkaz*), **`Alt+N` / `F2`** (*Přejmenovat záložku*), **`Alt+A`** (*Použít* opravu pravopisu nebo *Přijmout* revizi), **`Alt+J`** (*Odmítnout* revizi), **`Alt+T` / `Ctrl+T`** (*Upravit alternativní text* u tvarů), **`Alt+R`** (*Odpovědět* na komentář), **`Alt+M` / `Ctrl+M`** (*Upravit text* u komentářů nebo prostých poznámek pod čarou / vysvětlivek), **`Alt+U` / `Ctrl+U`** (*Upravit autora* u komentářů) a **`Alt+D` / `Delete`** (*Odstranit* podporované položky nebo potvrzení odmítnutí u revizí).

### Infrastruktura a technické mechanismy

#### Příkazový režim s prefixem
Aby se předešlo konfliktům klávesových zkratek s jinými doplňky NVDA, používá BOA **příkazový režim s prefixem**:

1. Stisknutím aktivační klávesové zkratky vstoupíte do příkazového režimu. Uslyšíte vysoké pípnutí. Výchozí zkratka je NVDA plus E.
2. Stisknutím sekundární klávesy spustíte konkrétní funkci.
3. Pokud stisknete neplatnou klávesu, uslyšíte chybové pípnutí.

#### Přizpůsobení a panel nastavení
* Funkce BOA jsou plně modulární a lze je kdykoli povolit nebo zakázat. Přejděte do nabídky `NVDA -> Možnosti -> Nastavení -> BOA Office Enhancements` a zapněte nebo vypněte jednotlivé funkce.
* **Inteligentní přístupové klávesy:** Každé jednotlivé nastavení má v rámci panelu matematicky jedinečnou přístupovou klávesovou zkratku `Alt+Klávesa`. Například stisknutím `Alt+E` okamžitě skočíte na skupinu Excel, `Alt+P` pro PowerPoint a `Alt+W` pro Word.
* Nastavení se bezpečně ukládají do samostatného souboru JSON (`boa_settings.json`), což zaručuje, že vaše základní konfigurace NVDA nebude nikdy poškozena.
* Pokud společnost Microsoft v budoucnu oficiálně opraví chybu přístupnosti v sadě Office, můžete bezpečně zakázat konkrétní přepisovací modul BOA, aniž byste přišli o zbytek funkcí doplňku.
* **Přizpůsobení klávesových zkratek:** Všechny funkce napříč všemi aplikacemi Office byly explicitně zpřístupněny v nativním dialogu Klávesové zkratky NVDA, což vám dává naprostou svobodu přizpůsobit si každou klávesovou zkratku.

#### Zabezpečení a hranice integrace
* Vkládání do schránky přísně ověřuje ID procesů oken v popředí, aby se zabránilo úniku dat do jiných aplikací.
* Vlastní klávesové zkratky pro Excel, Word a PowerPoint jsou zpřístupněny v dialogu Klávesové zkratky NVDA v kategorii `"BOA (Better Office Accessibility)"`.

---

## 📋 Požadavky

* **NVDA:** Verze 2026.1.0 nebo novější (testováno do verze 2026.3.1).
* **Aplikace:** Microsoft Excel, Microsoft Word a Microsoft PowerPoint.

---

## 💾 Instalace

1. Stáhněte si nejnovější instalační soubor `.nvda-addon` nebo jej vyhledejte v nativním Obchodě s doplňky NVDA.
2. Pokud instalujete ze souboru, otevřete jej nebo použijte nabídku `Obchod s doplňky NVDA -> Instalovat z externího souboru`.
3. Restartujte NVDA.

---

## 🛠️ Seznam změn
### Verze 3.0.0
#### Nové funkce
* **Word: Analyzátor prvků dokumentu (`NVDA+E`, poté `E`):** Rychlé a pohotové pracovní prostředí pro skenování, procházení a úpravu **20 typů prvků dokumentu Word** – včetně komentářů, sledovaných revizí, poznámek pod čarou, vysvětlivek, záložek, nadpisů, tabulek, hypertextových odkazů, polí, formulářových polí, ovládacích prvků obsahu, plovoucích i vložených tvarů, rámců, oddílů, pravopisných chyb, gramatických chyb, matematických rovnic, citací a odkazů a titulků. Zahrnuje 5 rozsahů hledání, dávkové načítání (**Načíst další**, `Alt+L`), bohaté náhledy a přímé akce (skok na prvek, otevření odkazů, přejmenování záložek, použití oprav pravopisu, úprava alternativního textu, odpovídání/úprava komentářů a přijetí/odmítnutí revizí).
* **Word: Engine pro poznámky pod čarou, vysvětlivky a komentáře (`NVDA+E`, poté `N`, `Shift+N`, `C`, `\`):**
    - **Oddělené čtení po znacích vs. plynulé čtení:** Zvolte, zda se mají poznámky pod čarou, vysvětlivky a komentáře číst při navigaci po znacích/slovech, během plynulého čtení (Say All) / čtení po řádcích / odstavcích, nebo v obou případech – s volitelnými jemnými ohraničujícími tóny (**600 Hz** začátek / **400 Hz** konec) a ovládacími prvky pro ignorování vyřešených komentářů.
    - **Čtení na vyžádání a chytré prohlížeče:** Jedním stisknutím `N` (poznámka pod čarou), `Shift+N` (vysvětlivka) nebo `C` (komentář) uslyšíte úplné podrobnosti na pozici kurzoru; dvojitým stisknutím upravíte prosté poznámky, spravujete vlákna komentářů nebo procházíte bohaté poznámky (s tabulkami, obrázky, rovnicemi, seznamy a odkazy) v přístupném prohlížeči **režimu prohlížení** v NVDA 2026.3+.
    - **Přetečení stránky a bezpečné úpravy:** Zobrazuje, kde se poznámky pod čarou a vysvětlivky nacházejí nebo kam přetékají přes stránky, chrání složité poznámky před náhodným přepsáním prostým textem a umožňuje vám skočit do Wordu (**Upravit ve Wordu**, `Alt+W`) a vrátit se zpět přesně na místo čtení pomocí `NVDA+E`, poté `\`.
    - **Přizpůsobitelná gesta:** Všem příkazům lze přiřadit vlastní klávesové zkratky v dialogu Klávesové zkratky NVDA v kategorii `BOA (Better Office Accessibility)`.
* **Zobrazení seznamu a stromové zobrazení (`Alt+V`):** Přidán zapamatovatelný přepínač **Zobrazení seznamu / Stromové zobrazení** napříč Analyzátorem prvků, Editorem poznámek (složky `Stránka X`) a Editorem komentářů (vlákna odpovědí na komentáře) s přepínáním panelů pomocí `Ctrl+Tab` / `F6` a bez přeskakování zaměření při aktualizaci zobrazení.

#### Vylepšení UX/UI a kompatibility
* **Rozšířená karta nastavení pro Word:** Původní jediný rozbalovací seznam pro poznámky pod čarou byl nahrazen samostatnými nastaveními pro Analyzátor prvků, navigaci po znacích/slovech podle typu prvku, plynulé čtení (Say All), filtrování komentářů a klávesové zkratky na vyžádání – při automatickém zachování vašich předchozích nastavení BOA.
* **Vylepšená spolehlivost ve Wordu 365 a klasickém Wordu:** Posílen přístup k dokumentům Word v **Analyzátoru dokumentu** a při čtení anotací, aby funkce fungovaly konzistentně v moderní verzi Microsoft 365 i v klasickém Wordu.
* **Podpora NVDA 2026.3.1:** Otestována a aktualizována kompatibilita pro NVDA 2026.3.1.

### Verze 2.0.1
#### Vylepšení UX/UI
* **Dialog nastavení s kartami: [inspirováno doplňkem Vision Assistant Pro]** Panel nastavení BOA byl reorganizován do přístupných karet (&Excel, &Word a &PowerPoint) pomocí prvku `wx.Notebook`, což výrazně zlepšuje navigaci s odečítačem obrazovky a odstraňuje dlouhé seznamy vyžadující posouvání.
* **Kompatibilita s NVDA 2026.2:** Otestována a zajištěna kompatibilita pro NVDA 2026.2.

### Verze 2.0.0
#### Nové funkce
* **PowerPoint: Kompletní analyzátor dokumentu (experimentální) (`NVDA+E`, poté `D`):** Vysoce pokročilý nástroj přístupnosti zpracovávaný na pozadí, který zmapuje celou prezentaci bez zamrznutí hlasového výstupu NVDA. Poskytuje podrobně procházitelný virtuální obsah, detekuje neshody v pořadí čtení (vizuální pořadí vs. pořadí Z), označuje snímky s „zdí textu“ a mapuje složité objekty, jako jsou obrázky SmartArt a datové tabulky.
* **PowerPoint: Analyzátor rozvržení snímku (experimentální) (`NVDA+E`, poté `L`):** Okamžitě prohledá aktuálně aktivní snímek, abyste porozuměli jeho prostorovému rozvržení a omezením přístupnosti, což zajišťuje zcela plynulou a pohotovou práci s odečítačem obrazovky. Zde tedy získáte podrobnosti o aktuálním snímku podobně jako v analyzátoru rozvržení listu v Excelu.
* **PowerPoint: Hromadný organizátor snímků (experimentální) (`NVDA+E`, poté `X`):** Podobně jako u funkce v Excelu můžete nyní okamžitě měnit pořadí, přesouvat a uspořádávat více snímků PowerPointu najednou pomocí plně přístupného dialogu.
* **PowerPoint: Zvukový režim přesunu tvarů (experimentální):** Zavádí 3D prostorové zvukové signály na plátno aplikace PowerPoint. Poskytuje zvukovou zpětnou vazbu udávající směr a okrajové limity objektu při jeho přesouvání, což výrazně zlepšuje prostorovou orientaci. Jak již bylo zmíněno, tato funkce je experimentální a čekáme na zpětnou vazbu pro její další vylepšení.
* **Word: Auditor formátování (`NVDA+E`, poté `F`):** Prohledá dokument Word z hlediska nekonzistentního formátování, aby pomohl dodržet vizuální standardy.
* **Word: Analyzátor dokumentu (`NVDA+E`, poté `D`):** Okamžitě zobrazí strukturální přehled vašeho dokumentu Word. *(Zvláštní poděkování a uznání patří Paulovi: Tato funkce byla přímo inspirována jeho skvělým doplňkem „Word Access“. Jsme mu hluboce vděční za jeho průkopnickou práci v této oblasti!)*
* **Word: Automatický oznamovač poznámek pod čarou:** Poznámky pod čarou budou nyní během čtení automaticky oznamovány přímo v textu v závislosti na vašem vlastním nastavení BOA. *(Poznámka: Podpora vysvětlivek a komentářů je plánována do budoucí verze).*
* **Excel: Pokročilý editor (přístupný editor vzorců):** Zásadní přínos pro úpravu rozsáhlých vzorců.
    - **Jedno stisknutí `NVDA+E`, poté `F2`:** Okamžitě oznámí nezpracovaný řetězec vzorce aktivní buňky (nebo oznámí „Žádný vzorec“).
    - **Dvojité stisknutí `NVDA+E`, poté `F2`:** Otevře plně přístupný víceřádkový editor pro bezpečnou úpravu rozsáhlých vnořených vzorců. Nativní klávesa `Enter` vkládá zalomení řádků pro snadné čtení a `Ctrl+Enter` uloží vzorec zpět do Excelu.
    - *Bezpečnostní kontroly:* Bezpečně zachytí syntaktické chyby dříve, než poškodí váš list, a detekuje chyby po výpočtu (jako `#NÁZEV?` nebo `#DĚLENÍ_NULOU!`), aby vás okamžitě varoval, pokud se vzorec pokazil.
* **Excel: Kontrola a vyhodnocování vzorců:** Přidány vlastní klávesové zkratky (`NVDA+E`, poté `Shift+P` a `NVDA+E`, poté `Shift+D`) pro spolehlivé sledování předchůdců a závislostí. Nativní dialog Excelu „Vyhodnotit vzorec“ je navíc nyní plně přístupný; NVDA automaticky čte vyhodnocené výsledky při procházení jednotlivých kroků výpočtu!
* **Excel: Vylepšení Sledování buněk Pro:** 
    - **Dialog správce slotů (`NVDA+E`, poté `Alt+M`):** Otevře dialog se seznamem všech aktivně sledovaných buněk. Stisknutím `Enter` na některou z nich okamžitě skočíte.
    - **Skok zpět (`NVDA+E`, poté `\`):** Po kontrole slotu vás okamžitě přenese zpět na předchozí pracovní buňku.
    - **Přímý skok na slot (`Alt` + `Číslo slotu`):** Zcela obejde prefix a okamžitě skočí na přiřazený slot buňky.
* **Přizpůsobení klávesových zkratek:** Všechny funkce napříč všemi aplikacemi Office byly explicitně zpřístupněny v nativním dialogu Klávesové zkratky NVDA, což vám dává naprostou svobodu přizpůsobit si každou klávesovou zkratku.

#### Vylepšení UX/UI
* **Sjednocené procházitelné zprávy:** Napříč celým doplňkem jsme zavedli jednotný systém HTML zpráv. Funkce jako Oznamovač podmíněného formátování v Excelu, Analyzátory rozvržení a Analyzátory dokumentů již nečtou pouze obrovské bloky textu; jejich výsledky se nyní otevírají v nativním procházitelném okně HTML, což vám umožňuje procházet data vlastním tempem.
* **Excel: Vylepšené sledování závislostí/předchůdců:** Výrazně vylepšen hlasový výstup pro nativní klávesové zkratky Excelu pro sledování vzorců (`Ctrl+[` pro přímé předchůdce a `Ctrl+]` pro přímé závislosti). NVDA nyní explicitně oznámí, jaké přesně buňky byly vybrány.
* **Excel: Podpora sloučených buněk:** Sloučené buňky jsou nyní správně detekovány a explicitně oznamovány sledovačem buněk přeskakujícím mezery.

#### Opravy chyb
* **Word: Dvojité čtení položek seznamu:** Implementována dočasná oprava chyby, kdy NVDA v určitých zobrazeních Wordu dvakrát četl položky seznamů v odstavcích.
* **Excel: Chyba lokalizace Sledování buněk:** Vyřešeny základní chyby sledování způsobené nedávnými aktualizacemi lokalizace překladů.

### Co je nového ve verzi v1.6.1
* **Hloubková lokalizace souborů**: Opraveny chybějící překlady řetězců hluboko v modulech vylepšení Excelu (jako je Analyzátor rozvržení listu a Rychlý přesun listů), aby bylo zajištěno 100% pokrytí lokalizace.
* **Rozšířená podpora překladů**: Do systému bylo přidáno 7 nových jazyků (turečtina, polština, korejština, ukrajinština, čeština, urdština a paňdžábština). 
  *(Poznámka: Tyto překlady byly vygenerovány umělou inteligencí, takže se mohou vyskytnout drobné chyby nebo nepřesnosti v překladu.)*

### v1.6.0
* **Komplexní podpora překladů**: Doplněk je nyní plně lokalizován s podporou 17 světových jazyků. 
  *(Poznámka: Tyto překlady byly vygenerovány umělou inteligencí, takže se mohou vyskytnout drobné chyby nebo nepřesnosti v překladu.)*
* **Přísná správa kódu**: Na celou kódovou základnu byly aplikovány hlavičky autorských práv GPL-2.0.

### Verze 1.5.0 
#### Nové funkce
##### Radar konce dat
Při pohybu v rozsáhlých tabulkách může být obtížné poznat, zda prázdná buňka znamená, že jste dosáhli konce seznamu, nebo zda je v datech pouze mezera. **Radar konce dat** funguje jako chytrá kontrola okrajů, která vás ušetří slepého procházení prázdného prostoru šipkami.
Kdykoli přejdete na prázdnou buňku, BOA okamžitě prohledá zbývající buňky ve směru vašeho pohybu. Pokud již nezbývají vůbec žádná data, proaktivně oznámí:

* *„Žádná další data níže“*
* *„Žádná další data výše“*
* *„Žádná další data vpravo“*
* *„Žádná další data vlevo“*

**Možnosti konfigurace:**
Tuto funkci můžete nakonfigurovat v nabídce `NVDA Možnosti -> Nastavení -> BOA Office Enhancements`. Protože tabulky mohou obsahovat skryté složitosti (například neviditelné vzorce nebo sbalené řádky), nabízí radar tři provozní režimy:

1. **Vypnuto**: Zcela vypne radar.
2. **Přísná kontrola paměti (CountA) [Výchozí]**: Nejbezpečnější a nejrychlejší přístup. Kontroluje nezpracovanou paměť tabulky. Pokud pod vámi detekuje *cokoli* (včetně skrytých řádků, textu, čísel nebo neviditelných vzorců), zůstane zcela zticha, aby se předešlo falešným poplachům. „Žádná další data“ oznámí pouze tehdy, když je zbytek listu ze 100 % matematicky prázdný.
3. **Pouze viditelná data (matematický engine)**: Vysoce pokročilý engine navržený pro složité listy. Inteligentně filtruje skryté řádky a neviditelné vzorce (např. `=""`). Zůstane zticha pouze tehdy, pokud vám v cestě zůstávají skutečná, viditelná čísla nebo text.

### Verze 1.4 - 2026-06-12
#### Nové funkce
* **Sledování buněk:** Pomocí příkazových cest přiřaďte konkrétní buňky do paměťových slotů. Kdykoli se k nim můžete vrátit a přečíst je pomocí přiřazeného číselného slotu.
* **Nepřetržité sledování:** Buňky ve slotech jsou automaticky sledovány na pozadí. Pokud Excel spustí přepočet nebo úpravu buňky, BOA okamžitě oznámí novou hodnotu. Přepínejte ručně nebo vymažte vše pomocí příkazových slotů.

#### Opravy chyb

### Verze 1.3.0 — 2026-06-05
*Finální vydání.*

#### Nové funkce
* **Analyzátor rozvržení listu:** Přidána výkonná infrastruktura pro skenování rozvržení. Okamžitě detekuje uzamčení listu, aktivní filtry sloupců, skryté karty listů a skryté absolutní okraje při současném ukládání nalezených datových bloků do mezipaměti.
* **Řízená navigace po datových blocích:** Navigace po analýze umožňuje okamžité skoky kurzoru mezi hlavními shluky dat a plynule přeskakuje prázdné buňky.
* **Oznamovač podmíněného formátování:** Automaticky detekuje a čte dynamickou barvu, styl písma a stínování pozadí buněk změněných pravidly podmíněného formátování v Excelu.
* **Explicitní přístupové klávesy nastavení:** Kompletně přepracované grafické rozhraní nastavení BOA tak, aby přísně odpovídalo architektuře NVDA. Každé zaškrtávací políčko funkce má nyní globálně jedinečnou klávesovou zkratku `Alt+Písmeno`, což zabraňuje cyklování klávesnice a odstraňuje selhání navigace podle prvního písmene.

#### Opravy chyb
* **Detekce absolutních okrajových hranic:** Nativní kontroly okrajů COM `UsedRange` byly nahrazeny absolutními 1D matematickými kontrolami hranic (`Řádek 1048576` a `Sloupec 16384`), aby byla zaručena detekce skrytých řádků/sloupců, i když leží daleko mimo aktivní datový blok.
* **Bezpečné ukončení líných vlastností COM:** Zpevněny smyčky vlastností COM, aby se zabránilo zamrznutí vlákna NVDA při vyhodnocování milionů souvislých skrytých struktur.

### Verze 1.2.0 — 2026-06-03
*Finální vydání.*

#### Nové funkce
* **Ukládání do mezipaměti při spuštění aplikace:** Zásadní přepracování architektury. Základní moduly se nyní načítají opožděně přesně v okamžiku, kdy zaměříte aplikace Office, což odstraňuje zpoždění při spouštění, zcela řeší chybu zaměření objektu „neznámý“ u dialogů přejmenování a zachovává vícesouborovou strukturu kódové základny.
* **Vylepšený sledovač buněk (1D matematika COM):** Přepsána logika detekce mezer skrytých buněk tak, aby vyhodnocovala pouze jednorozměrné průřezy (`current_col` nebo `current_row`). Tím se snižuje výpočetní zátěž COM o více než 16 milionů buněk a okamžitě se odstraňuje zamrzání navigace při přeskakování skrytých oblastí.
* **Vymazání paměti procesu:** Implementováno sledování popisovače okna Excelu (`Hwnd`) pro detekci okamžiku, kdy uživatel zavře a znovu otevře Excel. Tím se aktivně vymaže zastaralá globální stavová paměť a zcela se vyřeší falešné oznámení „List skrytý“ při otevírání nového souboru „Sešit1“.

#### Opravy chyb
* **Dvojité oznámení výběru:** Opuštěna nespolehlivá asynchronní funkce `winUser.getKeyState` a implementována funkce `api.getLastInputGesture()` pro dokonalé potlačení dvojitého oznamování při použití kláves Shift+šipky.
* **Deaktivace detektoru hranic:** Proaktivní detektor hranic byl deaktivován z důvodu ochrany stability nativní navigace NVDA a zcela se přešlo na sledovač přeskakující mezery.

### Verze 1.1.0 — 2026-05-30
*Finální vydání.*

#### Nové funkce
* **Grafické rozhraní nastavení:** Přidán nativní panel BOA Office Enhancements do nabídky `NVDA -> Možnosti -> Nastavení` pro snadné zapínání a vypínání funkcí.
* **Zavěšení SafeRichEdit:** Zabraňuje tichým pádům NVDA při interakci s ovládacími prvky RichEdit v sadě Office 2024.
* **Přizpůsobitelné klávesové zkratky:** Všechny klávesové zkratky BOA jsou nyní plně zpřístupněny v dialogu Klávesové zkratky NVDA v kategorii „Better Office Accessibility“.
* **Excel: Detekce přeskočení skrytých řádků/sloupců:** Proaktivně oznamuje, když přejdete přes skryté řádky nebo sloupce, čímž zajišťuje, že nikdy nepřehlédnete filtrovaná data. Lze přepnout v nastavení.

#### Opravy chyb
* **Bezpečnost vláken:** Odstraněny všechny blokující prodlevy (`time.sleep`) a nahrazeny neblokujícími asynchronními zpětnými voláními NVDA, aby se zajistilo, že se odečítač obrazovky během operací na pozadí nikdy nezadrhává.

### Verze 1.0.0 — 2026-05-24
*První veřejné vydání.*

#### Nové funkce
* **Excel: Hromadný organizátor listů:** Okamžitě změňte pořadí více listů najednou pomocí plně přístupného dialogu.
* **Excel: Rychlý přesun listů:** Přesuňte aktivní list doleva, doprava, na začátek nebo na konec pomocí klávesových příkazů.
* **Excel: Přístupné přejmenování listu:** Zachytí nepřístupné nativní pole pro přejmenování a nahradí jej spolehlivým přístupným dialogem.
* **Excel: Chytré sledování výběru:** Přesně oznamuje výběr a zrušení výběru oblastí více buněk.
* **PowerPoint: Přístupný výběr barev:** Umožňuje NVDA přesně číst hodnoty RGB a Hex uvnitř dialogu Vlastní barvy.
* **PowerPoint: Podpora standardní mřížky barev:** Zachytí navigaci klávesovými šipkami a čte skryté kódy Hex z nepřístupné šestiúhelníkové mřížky barev.

---

## 🙏 Poděkování a uznání

* **Paul (`paulber19`) — *Word Access* (`wordAccessEnhancement`, GPL-2.0):** Zvláštní poděkování za základní koncepty vlastností a výčtů objektů Wordu, které inspirovaly **Analyzátor dokumentu Word** a **Analyzátor prvků dokumentu Word** v doplňku BOA.
* **Vision Assistant Pro:** Uznání za inspiraci přístupným rozvržením karet Notebook v panelu nastavení BOA (`&Excel`, `&Word`, `&PowerPoint`).
* **Testeři a přispěvatelé zpětné vazby:** Upřímné poděkování uživatelům NVDA a komunitním testerům, jejichž zpětná vazba z reálného provozu, hlášení chyb a návrhy pomáhají formovat a zdokonalovat BOA.
