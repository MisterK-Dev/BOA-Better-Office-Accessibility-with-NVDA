# BOA: Better Office Accessibility

BOA to zaawansowany zestaw ulepszeń dostępności dla pakietu Microsoft Office, będący wynikiem prac wspomaganych przez AI, zaprojektowany w celu znacznego poprawienia komfortu pracy z czytnikiem ekranu dla użytkowników NVDA. Cały kod źródłowy został wygenerowany przy użyciu Anti Gravity 2.0. Dodatek bezpośrednio łata niedostępne elementy interfejsu użytkownika i wprowadza narzędzia szybkiej nawigacji dla programów Excel, Word oraz PowerPoint.

---

## ⌨️ Skróty klawiszowe (Hotkey Reference)
* Prefiks domyślnie oznacza klawisze NVDA plus E; można go zmienić w oknie Zdarzenia wejścia.

| Funkcja | Kombinacja klawiszy | Kontekst / Uwagi |
| :--- | :--- | :--- |
| **Wejdź w tryb poleceń** | `[Prefix]` (Domyślnie: `NVDA+E`) | Aktywuje tryb prefiksu poleceń (sygnalizowany wysokim dźwiękiem) |
| **Anuluj tryb poleceń** | `Escape` | Opuszcza tryb prefiksu poleceń |
| **ULEPSZENIA PROGRAMU EXCEL** | | |
| **Analizuj układ arkusza** | `[Prefix]`, następnie `L` | Uruchom w programie Excel przed nawigacją po blokach danych |
| **Skocz do najbliższego bloku danych** | `[Prefix]`, następnie `J` | Wymaga uprzedniego przeprowadzenia analizy układu |
| **Otwórz zbiorczy organizer arkuszy** | `[Prefix]`, następnie `X` | Otwiera dostępne okno dialogowe zmiany kolejności arkuszy |
| **Oznajmiacz surowej formuły** | `[Prefix]`, następnie `F2` | Pojedyncze naciśnięcie odczytuje surowy ciąg formuły |
| **Zaawansowany edytor formuł** | `[Prefix]`, następnie dwukrotnie `F2` | Dwukrotne naciśnięcie otwiera dostępny wielowierszowy edytor formuł |
| **Śledź poprzedniki** | `[Prefix]`, następnie `Shift+P` | Ta sama funkcja śledzenia poprzedników (Trace Precedents) w dostępnej formie. |
| **Śledź zależności** | `[Prefix]`, następnie `Shift+D` | Ta sama funkcja śledzenia zależności (Trace Dependents) w dostępnej formie; naciśnięcie klawisza Enter na komórce przenosi do niej. |
| **Szczegółowe formatowanie warunkowe**| `[Prefix]`, następnie `F` | Oznajmia pełne szczegóły formatowania komórki z fokusem |
| **Przesuń aktywny arkusz w lewo** | `NVDA+Shift+LeftArrow` | Przesuwa aktywny arkusz o jedną pozycję w górę |
| **Przesuń aktywny arkusz w prawo** | `NVDA+Shift+RightArrow` | Przesuwa aktywny arkusz o jedną pozycję w dół |
| **Przesuń arkusz na początek/koniec** | `NVDA+Shift+Home` / `End` | Przenosi arkusz na skrajne pozycje |
| **Ukryj / Odkryj wiersz** | `Ctrl+9` / `Ctrl+Shift+9` | Natywny skrót; BOA wyraźnie oznajmia zmianę widoczności |
| **Ukryj / Odkryj kolumnę** | `Ctrl+0` / `Ctrl+Shift+0` | Natywny skrót; BOA wyraźnie oznajmia zmianę widoczności |
| **Odkryj kolumnę (zastępczy)** | `NVDA+Ctrl+Shift+0` | Omija konflikty skrótów języka wprowadzania systemu Windows |
| **Przypisz komórkę do gniazda pamięci** | `[Prefix]`, następnie `Shift+1` do `Shift+9` | Przypisuje bieżącą komórkę do gniazda monitorowania w tle |
| **Odczytaj monitorowane gniazdo komórki** | `[Prefix]`, następnie `1` do `9` | Przywołuje i odczytuje wartość przypisanego gniazda |
| **Bezpośredni skok do gniazda** | `Alt` + `1` do `9` | Natychmiast przenosi kursor do monitorowanego gniazda |
| **Wróć do poprzedniej komórki** | `[Prefix]`, następnie `\` | Natychmiast przenosi z powrotem po sprawdzeniu gniazda |
| **Okno dialogowe menedżera gniazd** | `[Prefix]`, następnie `Alt+M` | Otwiera okno dialogowe do przeglądania i zarządzania wszystkimi aktywnymi monitorami |
| **Przełącz monitorowanie w tle** | `[Prefix]`, następnie `M` | Ręcznie przełącza śledzenie obliczeń w tle |
| **Wyczyść wszystkie gniazda pamięci** | `[Prefix]`, następnie `Backspace` | Usuwa wszystkie zapisane monitory komórek w tle |
| **ULEPSZENIA PROGRAMU POWERPOINT** | | |
| **Analizator układu slajdu** | `[Prefix]`, następnie `L` | Analizuje i oznajmia układ przestrzenny bieżącego slajdu |
| **Analizator dokumentu** | `[Prefix]`, następnie `D` | Generuje szczegółowy spis treści oraz raport stanu |
| **Zbiorczy organizer slajdów** | `[Prefix]`, następnie `X` | Otwiera dostępne okno dialogowe do zmiany kolejności wielu slajdów |
| **ULEPSZENIA PROGRAMU WORD** | | |
| **Audytor formatowania** | `[Prefix]`, następnie `F` | Sprawdza bieżący dokument pod kątem niespójności formatowania |
| **Analizator dokumentu** | `[Prefix]`, następnie `D` | Analizuje układ i strukturę bieżącego dokumentu programu Word |
| **Analizator elementów dokumentu** | `[Prefix]`, następnie `E` | Otwiera okno dialogowe analizatora elementów do sprawdzania, nawigacji i edycji 20 typów elementów dokumentu programu Word |
| **Odczytaj przypis dolny pod kursorem** | `[Prefix]`, następnie `N` | Pojedyncze naciśnięcie odczytuje przypis dolny pod kursorem wraz z jego formatowaniem i osadzonymi obiektami |
| **Przeglądarka / Edytor przypisów dolnych** | `[Prefix]`, następnie dwukrotnie `N` | Szybkie dwukrotne naciśnięcie otwiera sformatowaną przeglądarkę rozbudowanych przypisów (dla złożonych przypisów) lub edytor przypisów |
| **Odczytaj przypis końcowy pod kursorem** | `[Prefix]`, następnie `Shift+N` | Pojedyncze naciśnięcie odczytuje przypis końcowy pod kursorem wraz z jego formatowaniem i osadzonymi obiektami |
| **Przeglądarka / Edytor przypisów końcowych** | `[Prefix]`, następnie dwukrotnie `Shift+N` | Szybkie dwukrotne naciśnięcie otwiera sformatowaną przeglądarkę rozbudowanych przypisów (dla złożonych przypisów) lub edytor przypisów |
| **Odczytaj komentarz i odpowiedzi** | `[Prefix]`, następnie `C` | Pojedyncze naciśnięcie odczytuje komentarz pod kursorem, autora, stan rozwiązania, liczbę odpowiedzi oraz najnowszą odpowiedź |
| **Edytor komentarzy i odpowiedzi** | `[Prefix]`, następnie dwukrotnie `C` | Szybkie dwukrotne naciśnięcie otwiera edytor komentarzy oraz przeglądarkę odpowiedzi w wątku |
| **Wróć z okienka przypisów** | `[Prefix]`, następnie `\` | Przywraca kursor do zapisanej pozycji w dokumencie głównym po zakończeniu edycji w okienku przypisów dolnych lub końcowych programu Word |

*(Wszystkim tym poleceniom można również przypisać bezpośrednie samodzielne skróty w oknie dialogowym Zdarzenia wejścia programu NVDA w kategorii `BOA (Better Office Accessibility)`.)*

---

## 🚀 Funkcje

### Ulepszenia programu Excel

#### 1. Analizator układu arkusza i buforowanie
Natychmiast skanuj dowolny arkusz programu Excel, aby poznać jego strukturę, ukryte elementy oraz bloki danych.

* **Jak to działa:** BOA szybko skanuje arkusz i oznajmia aktywne bloki danych. Ostrzega również o **ukrytych kartach arkuszy**, aktywnych **filtrach**, **trybach ochrony** oraz **ukrytych granicach zewnętrznych** (np. gdy kolumny przy prawej krawędzi arkusza są ukryte, co zapobiega przeoczeniu danych znajdujących się poza ekranem).
* **Nawigacja po danych:** Po przeskanowaniu możesz użyć skrótów przeskoku między blokami danych, aby błyskawicznie przenosić kursor między wykrytymi blokami danych, bez trudu omijając tysiące pustych komórek.

#### 2. Zbiorczy organizer arkuszy
Natychmiast zmieniaj kolejność i porządkuj wiele arkuszy jednocześnie za pomocą w pełni dostępnego okna dialogowego.

* **Jak to działa:** Otwiera okno dialogowe, w którym możesz wybrać arkusz i przypisać go do nowej pozycji. Zaplanowane przeniesienia są wyświetlane w tabeli danych (naciśnij `Del`, aby usunąć pomyłkę). Kliknij `OK`, a skoroszyt zostanie natychmiast uporządkowany.

#### 3. Szybkie przenoszenie arkusza
Błyskawicznie przesuwaj aktywny arkusz w lewo, w prawo, na sam początek lub na sam koniec za pomocą skrótów klawiszowych.

#### 4. Dostępna zmiana nazwy arkusza
* Podczas zmiany nazwy arkusza NVDA domyślnie ma trudności z odczytywaniem wpisywanych znaków.
* BOA wstrzykuje niestandardową klasę `ExcelSheetRenameEdit` wykorzystującą silnik `SafeRichEdit`, dzięki czemu podczas zmiany nazwy możesz precyzyjnie poruszać się po znakach, słowach lub wierszach. Stanowi to ulepszenie istniejącego domyślnego zachowania zmiany nazwy.

#### 5. Śledzenie ukrytych wierszy/kolumn
* Aktywnie śledzi ruch po siatce, aby zapobiec przeoczeniu ukrytych lub przefiltrowanych danych.
* **Przekraczanie pofragmentowanych komórek:** Jeśli przeskoczysz przez mocno pofragmentowaną lub ukrytą sekcję siatki (np. przechodząc z wiersza 3 do wiersza 10, ponieważ wiersze 4–9 są ukryte), BOA wyraźnie oznajmi „Rows 4 through 9 hidden”. Dzięki temu zawsze wiesz, kiedy w strukturze zostały pominięte dane.

#### 6. Oznajmiacz formatowania warunkowego
* Automatycznie odczytuje kolor, styl czcionki oraz cieniowanie tła komórek, które zostały dynamicznie zmienione przez reguły formatowania warunkowego programu Excel.
* Zapewnia rzeczywisty stan wizualny komórki zamiast samej surowej wartości bazowej. Początkowo, po ustawieniu fokusu na komórce, oznajmia „has conditional formatting, and some other minor details”. Aby uzyskać pełne informacje, użyj szczegółowej konfiguracji skrótu, czyli NVDA E oraz F.

#### 7. Lepsze oznajmianie zaznaczenia
Odczytuje, czy komórka lub zakres zostały zaznaczone, czy odznaczone.

#### 8. Monitor komórek:
* **Monitor komórek:** Używaj ścieżek poleceń, aby przypisywać określone komórki do gniazd pamięci. W każdej chwili możesz do nich wrócić i je odczytać przy użyciu przypisanego gniazda numerycznego.
* **Ciągłe monitorowanie:** Komórki przypisane do gniazd są automatycznie monitorowane w tle. Jeśli Excel wywoła ponowne obliczenie lub edycję komórki, BOA natychmiast oznajmi nową wartość. Przełączaj ręcznie lub wyczyść wszystkie za pomocą gniazd poleceń.
* **Excel: Ulepszenia wersji Pro monitora komórek:** 
    - **Okno dialogowe menedżera gniazd (`NVDA+E`, następnie `Alt+M`):** Otwiera okno dialogowe zawierające listę wszystkich aktywnie monitorowanych komórek. Naciśnij `Enter`, aby natychmiast przejść do jednej z nich.
    - **Powrót (`NVDA+E`, następnie `\`):** Natychmiast przenosi z powrotem do poprzednio używanej komórki po sprawdzeniu gniazda.
    - **Bezpośredni skok do gniazda (`Prefix + Alt` + `Numer gniazda`):** Natychmiast przeskakuje do przypisanego gniazda komórki.

#### 9. Zaawansowany edytor
* **Excel: Zaawansowany edytor (Dostępny edytor formuł):** Prawdziwy przełom w modyfikowaniu rozbudowanych formuł.
    - **Pojedyncze naciśnięcie `NVDA+E`, następnie `F2`:** Natychmiast oznajmia surowy ciąg formuły aktywnej komórki (lub oznajmia „No formula”).
    - **Dwukrotne naciśnięcie `NVDA+E`, następnie `F2`:** Otwiera w pełni dostępny, wielowierszowy edytor umożliwiający bezpieczne modyfikowanie rozbudowanych, zagnieżdżonych formuł. Natywny klawisz `Enter` dodaje podziały wierszy ułatwiające czytanie, a `Ctrl+Enter` zapisuje formułę z powrotem w programie Excel.
    - *Kontrola bezpieczeństwa:* Bezpiecznie przechwytuje błędy składni, zanim uszkodzą arkusz, oraz wykrywa błędy po obliczeniach (takie jak `#NAME?` czy `#DIV/0!`), aby natychmiast ostrzec o uszkodzeniu formuły.

#### 10. Ulepszenia inspekcji i szacowania formuł:
* **Excel: Inspekcja i szacowanie formuł:** Dodano niestandardowe skróty (`NVDA+E`, następnie `Shift+P` oraz `NVDA+E`, następnie `Shift+D`), aby niezawodnie śledzić poprzedniki (Precedents) i zależności (Dependents). Ponadto natywne okno dialogowe „Szacowanie formuły” programu Excel jest teraz w pełni dostępne; NVDA automatycznie odczytuje oszacowane wyniki w miarę przechodzenia przez kolejne kroki obliczeń!

### Ulepszenia programu PowerPoint

#### 1. Dostępne próbniki kolorów
* Odblokowuje okno dialogowe Kolory niestandardowe w programie PowerPoint.
* Prawidłowo identyfikuje i wyraźnie odczytuje pola edycji „Red”, „Green” oraz „Blue” (poprzez nadpisanie klasy `PowerPointRGBEdit`).
* Mapuje wcześniej niewidoczne pole wprowadzania wartości szesnastkowej (Hex), dzięki czemu NVDA może wyraźnie odczytać pełną wartość koloru Hex.

#### 2. Obsługa standardowej siatki kolorów
* Nawigacja po sześciokątnej siatce kolorów „Standardowy” w programie PowerPoint jest zwykle odczytywana jako „Grafika” lub pomijana milczeniem.
* BOA śledzi klawisze strzałek na siatce sześciokątnej i po cichu pobiera ukrytą wartość koloru, oznajmiając ją w czasie rzeczywistym (np. „Color #FF0000”).

#### 3. Zbiorczy organizer slajdów:
* **PowerPoint: Zbiorczy organizer slajdów (Eksperymentalne) (`NVDA+E`, następnie `X`):** Podobnie jak w funkcji dla programu Excel, możesz teraz błyskawicznie zmieniać kolejność, przenosić i porządkować wiele slajdów programu PowerPoint jednocześnie za pomocą w pełni dostępnego okna dialogowego.

#### 4. Analizator układu slajdu
* **PowerPoint: Analizator układu slajdu (Eksperymentalne) (`NVDA+E`, następnie `L`):** Natychmiast skanuje aktualnie aktywny slajd, aby rozpoznać jego układ przestrzenny i ograniczenia dostępności, zapewniając całkowicie płynną i responsywną pracę z czytnikiem ekranu. Oznacza to, że otrzymasz tu szczegółowe informacje o bieżącym slajdzie, podobnie jak w analizatorze układu arkusza w programie Excel.

#### 5. Kompletny analizator dokumentu [PPT]
* **PowerPoint: Kompletny analizator dokumentu (Eksperymentalne) (`NVDA+E`, następnie `D`):** Wysoce zaawansowane, przetwarzane w tle narzędzie dostępności, które mapuje całą prezentację bez zawieszania syntezatora mowy NVDA. Zapewnia głęboko nawigowalny wirtualny spis treści, wykrywa niezgodności kolejności czytania (kolejność wizualna a kolejność Z), oznacza slajdy ze „ścianą tekstu” oraz mapuje złożone obiekty, takie jak SmartArt i tabele danych.

#### 6. Ulepszenia przesuwania [dostosowywania] kształtów:
* **PowerPoint: Tryb dźwiękowy przesuwania kształtów (Eksperymentalne):** Wprowadza przestrzenne sygnały dźwiękowe 3D na kanwie programu PowerPoint. Zapewnia informację zwrotną audio wskazującą kierunek oraz granice obszaru podczas przesuwania obiektu, co znacznie poprawia orientację przestrzenną.

### Ulepszenia programu Word:
#### 1. Analizator dokumentu zainspirowany i wywodzący się z dodatku word access autorstwa Paula:
* **Word: Analizator dokumentu (`NVDA+E`, następnie `D`):** Natychmiast wyświetla przegląd struktury dokumentu programu Word. *(Specjalne wyrazy uznania i podziękowania dla Paula: Ta funkcja została bezpośrednio zainspirowana jego znakomitym dodatkiem „Word Access”. Jesteśmy głęboko wdzięczni za jego fundamentalną pracę w tej dziedzinie!)*

#### 2. Audytor formatowania
* **Word: Audytor formatowania (`NVDA+E`, następnie `F`):** Skanuje dokument programu Word w poszukiwaniu niespójności formatowania w celu zachowania standardów wizualnych.

#### 3. Silnik przypisów dolnych, przypisów końcowych i komentarzy
Zunifikowany system odczytywania, przeglądania i edytowania adnotacji programu Word zarówno w nowoczesnym Microsoft 365 (UIA), jak i klasycznym programie Word.

* **Tryb nawigacji po znakach i słowach:** Skonfiguruj niezależnie **Przypisy dolne**, **Przypisy końcowe** oraz **Komentarze** w ustawieniach BOA (`Default NVDA behavior`, `Announce content (speech only)` lub `Announce content with acoustic earcons (beeps)`). Przypisy dolne są domyślnie odczytywane w treści; opcjonalne subtelne dźwięki (**600 Hz** otwierający / **400 Hz** zamykający) oddzielają treść adnotacji od tekstu głównego, a poruszanie się wewnątrz skomentowanej frazy pozwala uniknąć powtarzających się komunikatów.
* **Tryb ciągłego czytania i Czytaj wszystko (Say All):** Opcjonalnie oznajmiaj przypisy dolne, przypisy końcowe i komentarze w linii podczas funkcji **Czytaj wszystko (Say All)** oraz czytania wierszami, akapitami i fragmentami (domyślnie `Off` lub przełącz na `Speech only` albo `Speech with acoustic earcons` z oddzielnymi polami wyboru dla przypisów dolnych, przypisów końcowych, aktywnych komentarzy oraz ignorowania rozwiązanych komentarzy). Rozbudowane przypisy płynnie i po kolei odczytują zagnieżdżone listy, hiperłącza, tabele, obrazy, wykresy, osadzone obiekty oraz równania.
* **Inspekcja na żądanie i inteligentny routing (`NVDA+E`, następnie `N`, `Shift+N`, `C`):**
    - **Pojedyncze naciśnięcie:** Odczytuje przypis dolny (`N`), przypis końcowy (`Shift+N`) lub komentarz (`C`) znajdujący się pod kursorem — w tym autora, stan rozwiązania, liczbę odpowiedzi oraz najnowszą odpowiedź w przypadku komentarzy.
    - **Dwukrotne naciśnięcie (`< 0.5 s`):**
        * **Przypisy w postaci zwykłego tekstu:** Otwiera **Edytor przypisów** z 4-kolumnowym przeglądem (`Mark / Index`, `Contents`, `Page`, `Preview`) lub **widokiem drzewa folderów `Page X`** (`Alt+V`), umożliwiając edycję i zapisywanie zwykłego tekstu (`Alt+S` / `Ctrl+S`).
        * **Złożone przypisy (Przeglądarka rozbudowanych przypisów):** Przypisy zawierające tabele, obrazy, wykresy, równania, listy, linki lub pola otwierają się w nawigowalnej **przeglądarce w trybie przeglądania** (w NVDA 2026.3+, z płynnym przełączeniem na Edytor przypisów w starszych wersjach) z zachowaniem klikalnych linków i struktury tabel. Użyj **`Alt+W`** (*Edit in Word*), **`Alt+P` / `Alt+N`** (*Previous / Next Note*, gdy istnieją co najmniej 2 przypisy), **`Alt+L`** (*All Notes List*), **`Alt+E`** (*Edit Plain Text*, tylko dla zwykłych przypisów), **`Alt+C`** (*Copy*) lub **`Escape`** (*Close*).
        * **Komentarze:** Otwiera **Edytor komentarzy i przeglądarkę wątków** z 3-kolumnową listą (`Author`, `Status`, `Comment Preview`) lub **widokiem drzewa komentarzy i odpowiedzi** (`Alt+V`), edytowalnym polem komentarza (`Alt+S` / `Ctrl+S`) oraz panelem odpowiedzi tylko do odczytu.
* **Raportowanie strony i przepełnienia + ochrona bezpieczeństwa:** Pokazuje zarówno stronę odwołania w tekście głównym, jak i informację, czy przypis dolny przechodzi na kolejną stronę lub gdzie znajduje się treść przypisu końcowego. Edycja zwykłego tekstu jest bezpiecznie zablokowana dla rozbudowanych przypisów, aby zapobiec przypadkowemu usunięciu osadzonych tabel, obrazów, linków lub równań — zamiast tego sugerowane jest użycie opcji **Edit in Word (`Alt+W`)**.
* **Edycja w programie Word i kotwica powrotu (`NVDA+E`, następnie `\`):** Wybranie opcji **Edit in Word (`Alt+W`)** w przeglądarce przypisów lub edytorze przypisów przenosi bezpośrednio do okienka przypisów dolnych/końcowych programu Word i wyraźnie odczytuje wiersz. Po zakończeniu edycji naciśnij **`NVDA+E`, następnie `\`**, aby wrócić bezpośrednio do dokładnego zapisanego miejsca w dokumencie głównym i usłyszeć przywrócony wiersz.
* **Skróty klawiszowe okien dialogowych:** Wewnątrz edytorów przypisów i komentarzy naciśnij **`Alt+V`**, aby przejść do widoku prezentacji (`List view` / `Tree view`), **`Ctrl+Tab` lub `F6`**, aby przełączać się między listą lub drzewem przypisów/komentarzy a edytorem tekstu, **`Alt+B`**, aby otworzyć sformatowane przeglądanie, **`Alt+S` lub `Ctrl+S`**, aby zapisać, oraz **`Escape`**, aby anulować/zamknąć.
* **Konfigurowalne gesty:** Wszystkie skrypty wywoływane na żądanie można również powiązać bezpośrednio w oknie dialogowym Zdarzenia wejścia programu NVDA w kategorii `BOA (Better Office Accessibility)`.

#### 4. Analizator elementów dokumentu (`NVDA+E`, następnie `E`)
Nieblokująca stacja robocza dla programu Word umożliwiająca skanowanie, eksplorowanie, nawigowanie i modyfikowanie elementów dokumentu bez zawieszania NVDA.

* **20 typów elementów (`Alt+E`):** Sprawdzaj **Komentarze**, **Poprawki (Śledzenie zmian)**, **Przypisy dolne**, **Przypisy końcowe**, **Zakładki**, **Nagłówki / Tytuły**, **Tabele**, **Hiperłącza**, **Pola**, **Pola formularzy**, **Formanty zawartości**, **Kształty rysunkowe (pływające)**, **Kształty w tekście (warstwa tekstowa)**, **Ramki**, **Sekcje**, **Błędy pisowni**, **Błędy gramatyczne**, **Równania matematyczne**, **Cytaty i bibliografię** oraz **Podpisy (Rysunki i tabele)**.
* **5 zakresów wyszukiwania (`Alt+S`) i ładowanie przyrostowe:** Skanuj **Zaznaczenie / Obszar kursora** (lub obejmujący akapit), **Cały dokument**, **Bieżącą stronę**, **Od kursora do końca dokumentu** lub **Od początku dokumentu do kursora**. Duże dokumenty są skanowane w responsywnych partiach z przyciskiem **Load More (`Alt+L`)** umożliwiającym pobieranie kolejnych elementów na żądanie.
* **Widok listy i inteligentny widok drzewa (`Alt+V`):** Natychmiast przełączaj się między płaskim **widokiem listy** a uwzględniającym typy **widokiem drzewa** bez ponownego skanowania dokumentu Word — w tym zagnieżdżonymi poziomami konspektu H1–H9 dla nagłówków, folderami zakotwiczenia `Page X` ze znacznikami przepełnienia dla przypisów dolnych/końcowych, folderami Aktywne i Rozwiązane z rozwijanymi odpowiedziami dla komentarzy, zweryfikowanym i nierozwiązanym statusem bibliografii dla cytatów, brakiem tekstu alternatywnego vs. obecnością tekstu alternatywnego / polami tekstowymi dla kształtów, jednolitą vs. nieregularną strukturą dla tabel oraz pogrupowanymi kategoriami dla poprawek, hiperłączy, zakładek, podpisów, pól, formantów zawartości i równań.
* **Podgląd rozbudowanych metadanych (`Alt+P`):** Odczytuj jednym rzutem oka szczegóły specyficzne dla danego elementu — takie jak liniowe równania matematyczne i otaczający kontekst, weryfikacja źródeł bibliograficznych i kontekst zdania dla cytatów, sprawdzanie sąsiednich rysunków/tabel dla podpisów, ustawienia strony sekcji (marginesy w cm, rozmiar papieru, orientacja, typ podziału), status/monity pomocy pól formularzy, typy i stany zaznaczenia formantów zawartości, wymiary kształtów/ramek, sugestie pisowni oraz wskazówki przeglądu Redaktora Microsoft dla błędów gramatycznych.
* **Akcje w miejscu i skróty:**
    - **Nawigacja i czytanie:** **`Enter`** lub **`Alt+G`** (*Go To* — przejdź do elementu w programie Word lub przełącz folder w widoku drzewa), **`Ctrl+Tab` / `F6`** (przełączanie między filtrami a wynikami), **`Space`** (odczytanie pełnego tekstu/stanu folderu), **`Ctrl+Space`** (oznajmienie najnowszej odpowiedzi na komentarz), **`Alt+C`** (*Copy All* — kopiuj całe podsumowanie), **`Escape`** (*Close*).
    - **Edycja i akcje:** **`Alt+O` / `Ctrl+O`** (*Open Link*), **`Alt+N` / `F2`** (*Rename Bookmark*), **`Alt+A`** (*Apply* — zastosuj poprawkę pisowni lub *Accept* — zaakceptuj zmianę), **`Alt+J`** (*Reject* — odrzuć zmianę), **`Alt+T` / `Ctrl+T`** (*Edit Alt Text* na kształtach), **`Alt+R`** (*Reply* na komentarz), **`Alt+M` / `Ctrl+M`** (*Modify Text* w komentarzach lub zwykłych przypisach dolnych/końcowych), **`Alt+U` / `Ctrl+U`** (*Modify Author* w komentarzach) oraz **`Alt+D` / `Delete`** (*Delete* — usuń obsługiwane elementy lub potwierdź odrzucenie dla poprawek).

### Infrastruktura i mechanizmy techniczne

#### Tryb prefiksu poleceń (The Command Prefix Mode)
Aby zapobiec konfliktom skrótów klawiszowych z innymi wtyczkami NVDA, BOA wykorzystuje **tryb prefiksu poleceń**:

1. Naciśnij skrót aktywacji, aby wejść w tryb poleceń. Usłyszysz wysoki dźwięk. Domyślnie jest to NVDA plus E.
2. Naciśnij drugi klawisz, aby uruchomić określoną funkcję.
3. Jeśli naciśniesz nieprawidłowy klawisz, usłyszysz dźwięk błędu.

#### Dostosowywanie i panel ustawień
* Funkcje BOA są w pełni modułowe i można je włączyć lub wyłączyć w dowolnym momencie. Przejdź do `NVDA Menu -> Preferences -> Settings -> BOA Office Enhancements`, aby włączyć lub wyłączyć poszczególne funkcje.
* **Inteligentne klawisze skrótu:** Każde pojedyncze ustawienie posiada matematycznie unikalny skrót klawiszowy `Alt+Key` w obrębie panelu. Na przykład naciśnij `Alt+E`, aby natychmiast przejść do grupy Excel, `Alt+P` dla PowerPoint oraz `Alt+W` dla Word.
* Ustawienia są bezpiecznie zapisywane w samodzielnym pliku JSON (`boa_settings.json`), co gwarantuje, że główna konfiguracja NVDA nigdy nie zostanie uszkodzona.
* Jeśli Microsoft Office oficjalnie naprawi błąd dostępności w przyszłości, możesz bezpiecznie wyłączyć konkretny punkt zaczepienia (hook) nadpisujący BOA bez utraty pozostałej funkcjonalności dodatku.
* **Dostosowywanie zdarzeń wejścia:** Wszystkie funkcje we wszystkich aplikacjach Office zostały wyraźnie udostępnione w natywnym oknie dialogowym Zdarzenia wejścia programu NVDA, co daje pełną swobodę dostosowania każdego skrótu klawiszowego.

#### Bezpieczeństwo i granice integracji
* Operacje wstawiania ze schowka ściśle weryfikują identyfikatory procesów okien pierwszego planu, aby zapobiec wyciekowi danych do innych aplikacji.
* Niestandardowe skróty klawiszowe w programach Excel, Word i PowerPoint są udostępniane w oknie dialogowym Zdarzenia wejścia programu NVDA w kategorii `"BOA (Better Office Accessibility)"`.

---

## 📋 Wymagania

* **NVDA:** Wersja 2026.1.0 lub nowsza (przetestowano do wersji 2026.3.1).
* **Aplikacje:** Microsoft Excel, Microsoft Word oraz Microsoft PowerPoint.

---

## 💾 Instalacja

1. Pobierz najnowszy plik wydania `.nvda-addon` lub znajdź go w natywnym sklepie z dodatkami NVDA.
2. Jeśli instalujesz z pliku, otwórz go lub użyj opcji `NVDA's Add-on Store -> Install from external file`.
3. Uruchom ponownie program NVDA.

---

## 🛠️ Lista zmian (Changelog)
### Wersja 3.0.0
#### Nowe funkcje
* **Word: Analizator elementów dokumentu (`NVDA+E`, następnie `E`):** Szybka, responsywna stacja robocza do skanowania, przeglądania i edytowania **20 typów elementów dokumentu programu Word** — w tym komentarzy, śledzonych zmian, przypisów dolnych, przypisów końcowych, zakładek, nagłówków, tabel, hiperłączy, pól, pól formularzy, formantów zawartości, kształtów pływających i w tekście, ramek, sekcji, błędów pisowni, błędów gramatycznych, równań matematycznych, cytatów i bibliografii oraz podpisów. Zawiera 5 zakresów wyszukiwania, ładowanie partiami (**Load More**, `Alt+L`), rozbudowane podglądy oraz akcje w miejscu (przejście do elementu, otwieranie linków, zmiana nazwy zakładek, stosowanie poprawek pisowni, edycja tekstu alternatywnego, odpowiadanie/edycja komentarzy oraz akceptowanie/odrzucanie zmian).
* **Word: Silnik przypisów dolnych, przypisów końcowych i komentarzy (`NVDA+E`, następnie `N`, `Shift+N`, `C`, `\`):**
    - **Oddzielne czytanie znaków a czytanie ciągłe:** Wybierz, czy przypisy dolne, przypisy końcowe i komentarze mają być odczytywane podczas nawigacji po znakach/słowach, podczas funkcji Czytaj wszystko (Say All) / czytania wierszy / akapitów, czy w obu trybach — z opcjonalnymi delikatnymi dźwiękami ramującymi (**600 Hz** początek / **400 Hz** koniec) oraz kontrolkami ignorowania rozwiązanych komentarzy.
    - **Czytanie na żądanie i inteligentne przeglądarki:** Naciśnij raz `N` (przypis dolny), `Shift+N` (przypis końcowy) lub `C` (komentarz), aby usłyszeć pełne szczegóły pod kursorem; naciśnij dwukrotnie, aby edytować zwykłe przypisy, zarządzać wątkami komentarzy lub przeglądać rozbudowane przypisy (z tabelami, obrazami, równaniami, listami i linkami) w dostępnej przeglądarce **Browse Mode** w NVDA 2026.3+.
    - **Przepełnienie strony i bezpieczna edycja:** Pokazuje, gdzie przypisy dolne i końcowe znajdują się lub przelewają między stronami, chroni złożone przypisy przed przypadkowym nadpisaniem zwykłym tekstem oraz pozwala przejść do programu Word (**Edit in Word**, `Alt+W`) i wrócić dokładnie do miejsca czytania za pomocą `NVDA+E`, następnie `\`.
    - **Konfigurowalne gesty:** Wszystkim poleceniom można przypisać niestandardowe skróty w oknie dialogowym Zdarzenia wejścia programu NVDA w kategorii `BOA (Better Office Accessibility)`.
* **Prezentacje widoku listy i widoku drzewa (`Alt+V`):** Dodano zapamiętywany przełącznik **List view / Tree view** w analizatorze elementów, edytorze przypisów (foldery `Page X`) oraz edytorze komentarzy (wątki odpowiedzi na komentarze), wraz z przełączaniem okienek `Ctrl+Tab` / `F6` i brakiem przeskakiwania fokusu podczas aktualizacji widoków.

#### Ulepszenia UX/UI i zgodności
* **Rozbudowana karta ustawień programu Word:** Zastąpiono starą pojedynczą listę rozwijaną przypisów dolnych oddzielnymi ustawieniami dla analizatora elementów, nawigacji po znakach/słowach według typu, ciągłego czytania Say All, filtrowania komentarzy oraz skrótów na żądanie — z automatycznym zachowaniem poprzednich ustawień BOA.
* **Poprawiona niezawodność Word 365 i klasycznego programu Word:** Wzmocniono dostęp do dokumentów programu Word w **Analizatorze dokumentu** oraz podczas odczytu adnotacji, dzięki czemu funkcje działają spójnie zarówno w nowoczesnym Microsoft 365, jak i klasycznym programie Word.
* **Obsługa NVDA 2026.3.1:** Przetestowano i zaktualizowano zgodność z programem NVDA 2026.3.1.

### Wersja 2.0.1
#### Ulepszenia UX/UI
* **Okno dialogowe ustawień z kartami: [zainspirowane przez Vision Assistant Pro]** Przeorganizowano panel ustawień BOA w dostępne karty (&Excel, &Word oraz &PowerPoint) za pomocą `wx.Notebook`, co znacznie usprawniło nawigację czytnikiem ekranu i wyeliminowało długie przewijane listy.
* **Zgodność z NVDA 2026.2:** Przetestowano i zapewniono zgodność z programem NVDA 2026.2.

### Wersja 2.0.0
#### Nowe funkcje
* **PowerPoint: Kompletny analizator dokumentu (Eksperymentalne) (`NVDA+E`, następnie `D`):** Wysoce zaawansowane, przetwarzane w tle narzędzie dostępności, które mapuje całą prezentację bez zawieszania syntezatora mowy NVDA. Zapewnia głęboko nawigowalny wirtualny spis treści, wykrywa niezgodności kolejności czytania (kolejność wizualna a kolejność Z), oznacza slajdy ze „ścianą tekstu” oraz mapuje złożone obiekty, takie jak SmartArt i tabele danych.
* **PowerPoint: Analizator układu slajdu (Eksperymentalne) (`NVDA+E`, następnie `L`):** Natychmiast skanuje aktualnie aktywny slajd, aby rozpoznać jego układ przestrzenny i ograniczenia dostępności, zapewniając całkowicie płynną i responsywną pracę z czytnikiem ekranu. Oznacza to, że otrzymasz tu szczegółowe informacje o bieżącym slajdzie, podobnie jak w analizatorze układu arkusza w programie Excel.
* **PowerPoint: Zbiorczy organizer slajdów (Eksperymentalne) (`NVDA+E`, następnie `X`):** Podobnie jak w funkcji dla programu Excel, możesz teraz błyskawicznie zmieniać kolejność, przenosić i porządkować wiele slajdów programu PowerPoint jednocześnie za pomocą w pełni dostępnego okna dialogowego.
* **PowerPoint: Tryb dźwiękowy przesuwania kształtów (Eksperymentalne):** Wprowadza przestrzenne sygnały dźwiękowe 3D na kanwie programu PowerPoint. Zapewnia informację zwrotną audio wskazującą kierunek oraz granice obszaru podczas przesuwania obiektu, co znacznie poprawia orientację przestrzenną. Jak wspomniano, funkcja ma charakter eksperymentalny; czekamy na opinie w celu jej ulepszenia.
* **Word: Audytor formatowania (`NVDA+E`, następnie `F`):** Skanuje dokument programu Word w poszukiwaniu niespójności formatowania w celu zachowania standardów wizualnych.
* **Word: Analizator dokumentu (`NVDA+E`, następnie `D`):** Natychmiast wyświetla przegląd struktury dokumentu programu Word. *(Specjalne wyrazy uznania i podziękowania dla Paula: Ta funkcja została bezpośrednio zainspirowana jego znakomitym dodatkiem „Word Access”. Jesteśmy głęboko wdzięczni za jego fundamentalną pracę w tej dziedzinie!)*
* **Word: Automatyczny oznajmiacz przypisów dolnych:** Przypisy dolne będą teraz automatycznie oznajmiane w linii podczas czytania, w zależności od niestandardowych ustawień BOA. *(Uwaga: Obsługa przypisów końcowych i komentarzy jest planowana w przyszłym wydaniu).*
* **Excel: Zaawansowany edytor (Dostępny edytor formuł):** Prawdziwy przełom w modyfikowaniu rozbudowanych formuł.
    - **Pojedyncze naciśnięcie `NVDA+E`, następnie `F2`:** Natychmiast oznajmia surowy ciąg formuły aktywnej komórki (lub oznajmia „No formula”).
    - **Dwukrotne naciśnięcie `NVDA+E`, następnie `F2`:** Otwiera w pełni dostępny, wielowierszowy edytor umożliwiający bezpieczne modyfikowanie rozbudowanych, zagnieżdżonych formuł. Natywny klawisz `Enter` dodaje podziały wierszy ułatwiające czytanie, a `Ctrl+Enter` zapisuje formułę z powrotem w programie Excel.
    - *Kontrola bezpieczeństwa:* Bezpiecznie przechwytuje błędy składni, zanim uszkodzą arkusz, oraz wykrywa błędy po obliczeniach (takie jak `#NAME?` czy `#DIV/0!`), aby natychmiast ostrzec o uszkodzeniu formuły.
* **Excel: Inspekcja i szacowanie formuł:** Dodano niestandardowe skróty (`NVDA+E`, następnie `Shift+P` oraz `NVDA+E`, następnie `Shift+D`), aby niezawodnie śledzić poprzedniki (Precedents) i zależności (Dependents). Ponadto natywne okno dialogowe „Szacowanie formuły” programu Excel jest teraz w pełni dostępne; NVDA automatycznie odczytuje oszacowane wyniki w miarę przechodzenia przez kolejne kroki obliczeń!
* **Excel: Ulepszenia wersji Pro monitora komórek:** 
    - **Okno dialogowe menedżera gniazd (`NVDA+E`, następnie `Alt+M`):** Otwiera okno dialogowe zawierające listę wszystkich aktywnie monitorowanych komórek. Naciśnij `Enter`, aby natychmiast przejść do jednej z nich.
    - **Powrót (`NVDA+E`, następnie `\`):** Natychmiast przenosi z powrotem do poprzednio używanej komórki po sprawdzeniu gniazda.
    - **Bezpośredni skok do gniazda (`Alt` + `Numer gniazda`):** Całkowicie pomija prefiks i natychmiast przeskakuje do przypisanego gniazda komórki.
* **Dostosowywanie zdarzeń wejścia:** Wszystkie funkcje we wszystkich aplikacjach Office zostały wyraźnie udostępnione w natywnym oknie dialogowym Zdarzenia wejścia programu NVDA, co daje pełną swobodę dostosowania każdego skrótu klawiszowego.

#### Ulepszenia UX/UI
* **Zunifikowane raporty z możliwością przeglądania:** W całym dodatku wdrożyliśmy zunifikowany system raportowania HTML. Funkcje takie jak oznajmiacz formatowania warunkowego programu Excel, analizatory układu oraz analizatory dokumentów nie odczytują już tylko ogromnych bloków tekstu; ich wyniki otwierają się teraz w natywnym, nawigowalnym oknie HTML, co pozwala przeglądać dane we własnym tempie.
* **Excel: Ulepszone śledzenie zależności/poprzedników:** Znacznie ulepszono komunikaty głosowe dla natywnych skrótów śledzenia formuł programu Excel (`Ctrl+[` dla bezpośrednich poprzedników oraz `Ctrl+]` dla bezpośrednich zależności). NVDA wyraźnie oznajmi teraz, jakie dokładnie komórki zostały zaznaczone.
* **Excel: Obsługa scalonych komórek:** Scalone komórki są teraz prawidłowo wykrywane i wyraźnie oznajmiane przez moduł śledzenia komórek pomijający puste miejsca.

#### Poprawki błędów
* **Word: Podwójne odczytywanie elementów listy:** Wdrożono tymczasową poprawkę usuwającą błąd polegający na podwójnym odczytywaniu przez NVDA elementów listy akapitowej w niektórych widokach programu Word.
* **Excel: Błąd lokalizacji monitora komórek:** Rozwiązano podstawowe błędy śledzenia spowodowane niedawnymi aktualizacjami lokalizacji tłumaczeń.

### Co nowego w wersji v1.6.1
* **Głęboka lokalizacja plików**: Naprawiono brakujące tłumaczenia ciągów znaków głęboko wewnątrz modułów ulepszeń programu Excel (takich jak analizator układu arkusza i szybkie przenoszenie arkusza), aby zapewnić 100% pokrycia lokalizacyjnego.
* **Rozszerzona obsługa tłumaczeń**: Dodano 7 nowych języków do systemu (turecki, polski, koreański, ukraiński, czeski, urdu oraz pendżabski). 
  *(Uwaga: Tłumaczenia te zostały wygenerowane przez AI, dlatego mogą zawierać drobne błędy lub nieścisłości.)*

### v1.6.0
* **Kompleksowa obsługa tłumaczeń**: Dodatek jest teraz w pełni zlokalizowany i obsługuje 17 języków świata. 
  *(Uwaga: Tłumaczenia te zostały wygenerowane przez AI, dlatego mogą zawierać drobne błędy lub nieścisłości.)*
* **Ścisłe zarządzanie kodem**: W całym kodzie źródłowym zastosowano nagłówki praw autorskich GPL-2.0.

### Wersja 1.5.0 
#### Nowe funkcje
##### Radar końca danych (End of Data Radar)
Podczas poruszania się po dużych arkuszach kalkulacyjnych trudno stwierdzić, czy pusta komórka oznacza osiągnięcie końca listy, czy jedynie przerwę w danych. **Radar końca danych** działa jak inteligentna kontrola obwodu, chroniąca przed bezcelowym naciskaniem klawiszy strzałek w pustej przestrzeni.
Za każdym razem, gdy przejdziesz do pustej komórki, BOA natychmiast skanuje pozostałe komórki w kierunku poruszania się. Jeśli nie ma już żadnych danych, aktywnie oznajmi:

* *"No more data below"*
* *"No more data above"*
* *"No more data to the right"*
* *"No more data to the left"*

**Opcje konfiguracji:**
Tę funkcję można skonfigurować w `NVDA Preferences -> Settings -> BOA Office Enhancements`. Ponieważ arkusze kalkulacyjne mogą zawierać ukryte złożoności (takie jak niewidoczne formuły lub zwinięte wiersze), radar oferuje trzy tryby działania:

1. **Off**: Całkowicie wyłącza radar.
2. **Strict Memory Check (CountA) [Default]**: Najbezpieczniejsze i najszybsze podejście. Sprawdza surową pamięć arkusza kalkulacyjnego. Jeśli wykryje *cokolwiek* poniżej (w tym ukryte wiersze, tekst, liczby lub niewidoczne formuły), pozostaje całkowicie cichy, aby zapobiec fałszywym alarmom. Oznajmia „No more data” tylko wtedy, gdy pozostała część arkusza jest w 100% matematycznie pusta.
3. **Visible Data Only (Math Engine)**: Wysoce zaawansowany silnik zaprojektowany dla złożonych arkuszy. Inteligentnie odfiltrowuje ukryte wiersze oraz niewidoczne formuły (np. `=""`). Pozostaje cichy tylko wtedy, gdy na drodze znajdują się rzeczywiste, widoczne liczby lub tekst.

### Wersja 1.4 - 2026-06-12
#### Nowe funkcje
* **Monitor komórek:** Używaj ścieżek poleceń, aby przypisywać określone komórki do gniazd pamięci. W każdej chwili możesz do nich wrócić i je odczytać przy użyciu przypisanego gniazda numerycznego.
* **Ciągłe monitorowanie:** Komórki przypisane do gniazd są automatycznie monitorowane w tle. Jeśli Excel wywoła ponowne obliczenie lub edycję komórki, BOA natychmiast oznajmi nową wartość. Przełączaj ręcznie lub wyczyść wszystkie za pomocą gniazd poleceń.

#### Poprawki błędów

### Wersja 1.3.0 — 2026-06-05
*Wydanie finalne.*

#### Nowe funkcje
* **Analizator układu arkusza:** Dodano zaawansowaną infrastrukturę skanowania układu. Natychmiast wykrywa ochronę arkusza, aktywne filtry kolumn, ukryte karty arkuszy oraz ukryte bezwzględne granice, jednocześnie buforując wykryte bloki danych.
* **Nawigacja po blokach danych z przewodnikiem:** Nawigacja po przeprowadzeniu analizy umożliwia natychmiastowe przeskoki kursora między głównymi skupiskami danych, płynnie omijając puste komórki.
* **Oznajmiacz formatowania warunkowego:** Automatycznie wykrywa i odczytuje dynamiczny kolor, styl czcionki oraz cieniowanie tła komórek zmienionych przez reguły formatowania warunkowego programu Excel.
* **Jawne klawisze skrótu ustawień:** Całkowicie przebudowano graficzny interfejs ustawień BOA, aby ściśle odpowiadał architekturze NVDA. Każde pole wyboru funkcji posiada teraz globalnie unikalny skrót `Alt+Litera`, co zapobiega cyklicznemu przełączaniu klawiaturą i eliminuje błędy nawigacji pierwszą literą.

#### Poprawki błędów
* **Wykrywanie bezwzględnych granic krawędzi:** Zastąpiono natywne sprawdzanie krawędzi COM `UsedRange` bezwzględnymi jednowymiarowymi matematycznymi kontrolami granic (`Row 1048576` oraz `Column 16384`), aby zagwarantować wykrywanie ukrytych wierszy/kolumn, nawet jeśli leżą daleko poza aktywnym blokiem danych.
* **Bezpieczne wyjścia z leniwych właściwości COM:** Wzmocniono pętle właściwości COM, aby zapobiec zawieszaniu się wątku NVDA podczas oceny milionów sąsiadujących ukrytych struktur.

### Wersja 1.2.0 — 2026-06-03
*Wydanie finalne.*

#### Nowe funkcje
* **Buforowanie przy uruchamianiu aplikacji:** Poważna przebudowa architektury. Główne moduły są teraz ładowane z opóźnieniem (lazy-loaded) dokładnie w momencie ustawienia fokusu na aplikacjach Office, co eliminuje opóźnienia przy uruchamianiu, całkowicie rozwiązuje problem fokusu na obiekcie „unknown” w oknach zmiany nazwy oraz zachowuje wieloplikową strukturę kodu.
* **Ulepszony moduł śledzenia komórek (Matematyka 1D COM):** Przepisano logikę wykrywania luk w ukrytych komórkach tak, aby oceniała tylko jednowymiarowe przekroje (`current_col` lub `current_row`). Zmniejsza to obciążenie obliczeniowe COM o ponad 16 milionów komórek, natychmiast eliminując zawieszanie się nawigacji podczas przeskakiwania ukrytych zakresów.
* **Czyszczenie pamięci procesu:** Zaimplementowano śledzenie uchwytu okna programu Excel (`Hwnd`) w celu wykrywania zamknięcia i ponownego otwarcia programu Excel przez użytkownika. Aktywnie czyści to nieaktualną pamięć stanu globalnego i całkowicie rozwiązuje problem fałszywego komunikatu „Sheet hidden” podczas otwierania nowego pliku „Book1”.

#### Poprawki błędów
* **Podwójne oznajmianie zaznaczenia:** Zrezygnowano z zawodnej asynchronicznej funkcji `winUser.getKeyState` i wdrożono `api.getLastInputGesture()`, aby całkowicie wyeliminować podwójne komunikaty podczas używania klawiszy Shift+Strzałka.
* **Dezaktywacja wykrywacza granic:** Proaktywny wykrywacz granic został dezaktywowany w celu ochrony stabilności natywnej nawigacji NVDA, polegając całkowicie na module śledzenia pomijającym puste miejsca.

### Wersja 1.1.0 — 2026-05-30
*Wydanie finalne.*

#### Nowe funkcje
* **Graficzny interfejs ustawień:** Dodano natywny panel BOA Office Enhancements w `NVDA -> Preferences -> Settings`, umożliwiający łatwe włączanie i wyłączanie funkcji.
* **Punkt zaczepienia SafeRichEdit:** Zapobiega cichym awariom NVDA podczas interakcji z formantami RichEdit w pakiecie Office 2024.
* **Konfigurowalne skróty klawiszowe:** Wszystkie skróty klawiszowe BOA są teraz w pełni widoczne w oknie dialogowym Zdarzenia wejścia programu NVDA w kategorii „Better Office Accessibility”.
* **Excel: Wykrywanie pomijania ukrytych wierszy/kolumn:** Aktywnie oznajmia przechodzenie obok ukrytych wierszy lub kolumn, zapewniając, że nigdy nie przeoczysz przefiltrowanych danych. Funkcję można przełączać w ustawieniach.

#### Poprawki błędów
* **Bezpieczeństwo wątków:** Usunięto wszystkie blokujące opóźnienia (`time.sleep`) i zastąpiono je nieblokującymi asynchronicznymi wywołaniami zwrotnymi NVDA, aby czytnik ekranu nigdy nie zacinał się podczas operacji w tle.

### Wersja 1.0.0 — 2026-05-24
*Pierwsze wydanie publiczne.*

#### Nowe funkcje
* **Excel: Zbiorczy organizer arkuszy:** Natychmiast zmieniaj kolejność wielu arkuszy jednocześnie za pomocą w pełni dostępnego okna dialogowego.
* **Excel: Szybkie przenoszenie arkusza:** Przesuwaj aktywny arkusz w lewo, w prawo, na początek lub na koniec za pomocą poleceń klawiaturowych.
* **Excel: Dostępna zmiana nazwy arkusza:** Przechwytuje niedostępne natywne pole zmiany nazwy i zastępuje je niezawodnym, dostępnym oknem dialogowym.
* **Excel: Inteligentne śledzenie zaznaczenia:** Dokładnie oznajmia zaznaczenia i odznaczenia zakresów wielu komórek.
* **PowerPoint: Dostępne próbniki kolorów:** Umożliwia programowi NVDA dokładne odczytywanie wartości RGB i Hex w oknie dialogowym Kolory niestandardowe.
* **PowerPoint: Obsługa standardowej siatki kolorów:** Przechwytuje nawigację klawiszami strzałek, aby odczytywać ukryte kody Hex z niedostępnej sześciokątnej siatki kolorów.

---

## 🙏 Podziękowania i uznanie (Credits & Acknowledgments)

* **Paul (`paulber19`) — *Word Access* (`wordAccessEnhancement`, GPL-2.0):** Specjalne podziękowania za fundamentalne koncepcje właściwości i wyliczeń obiektów programu Word, które zainspirowały **Analizator dokumentu Word** oraz **Analizator elementów dokumentu Word** w BOA.
* **Vision Assistant Pro:** Podziękowania za inspirację dla dostępnego układu zakładek Notebook w panelu ustawień BOA (`&Excel`, `&Word`, `&PowerPoint`).
* **Testerzy i osoby przekazujące opinie:** Szczere podziękowania dla użytkowników NVDA oraz testerów społecznościowych, których praktyczne opinie, zgłoszenia błędów i sugestie pomagają kształtować i udoskonalać BOA.