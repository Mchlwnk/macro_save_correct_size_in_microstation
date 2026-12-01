# Rozwiązywanie problemów

## Nie ma makra na liście

- Sprawdź, czy projekt `PrintCorrectSize` jest załadowany w
  **Utilities > Macro > Project Manager**.
- Sprawdź, czy moduł `PrintCorrectSize` został zaimportowany do tego projektu.
- Jeśli zmieniłeś nazwę projektu, użyj jej w key-inie:
  `vba run [TwojaNazwa]PrintCorrectSize.Main`.
- Sprawdź nazwę modułu w Project Explorer. Jeśli to `PrintCorrectSize1`,
  użyj `vba run [PrintCorrectSize]PrintCorrectSize1.Main` albo usuń stary
  moduł i zaimportuj plik ponownie.
- Sprawdź, czy makra VBA nie są zablokowane w MicroStation.

## Błąd kompilacji po imporcie

Jeśli VBA pokazuje błąd typu `Wrong number of arguments or invalid property
assignment` albo `Invalid number of arguments`, najczęściej ładowany jest stary
moduł albo stara kopia pliku `.bas`.

1. Otwórz edytor VBA (**Utilities > Macro > Project Manager > Edit**).
2. Usuń z projektu **oba** moduły: `PrintCorrectSize` i `PrintCorrectSize1`.
3. Zaimportuj najnowszy `src/PrintCorrectSize.bas` z repozytorium.
4. Sprawdź nazwę modułu w Project Explorer. W key-inie używaj dokładnie tej
   nazwy.
5. Uruchom **Debug > Compile** i dopiero potem `SelfTest`.

W V8i `Element.Range` jest właściwością **bez argumentów**. Najnowsze źródło
używa `el.Range`, a nie `el.Range(False)`. Jeśli błąd nadal występuje, zapisz
nazwę procedury i numer linii z okna błędu — to wystarczy, żeby znaleźć
kolejne miejsce do poprawienia.

## `vba run ...` mówi, że nie znaleziono makra

Składnia jest taka:

```text
vba run [NazwaProjektu]NazwaModulu.NazwaProcedury
```

Dla tego projektu:

```text
vba run [PrintCorrectSize]PrintCorrectSize.Main
```

Pierwszy `PrintCorrectSize` to **projekt**, drugi to **moduł**. Jeśli projekt
jest poza `MS_VBASEARCHDIRECTORIES`, najpierw go załaduj:

```text
vba load "C:\...\PrintCorrectSize.mvba"
vba run [PrintCorrectSize]PrintCorrectSize.Main
```

## Nie powstaje PDF albo w logu jest `BLAD`

1. Sprawdź, czy sterownik z `PDF_DRIVER` jest zainstalowany: domyślnie
   `pdf_map.pltcfg`. Skopiuj `docs/pdf_map.pltcfg` do folderu z
   `MS_PLTCFG_PATH`.
2. Sprawdź zmienną `MS_PLTCFG_PATH`. Powinna wskazywać folder ze sterownikiem.
   Domyślnie makro sprawdza to przed drukowaniem; jeśli nie znajdzie pliku,
   zapyta, czy kontynuować (np. dla `.plt` w innym folderze).
3. Otwórz okno druku ręcznie, wybierz sterownik Bentley PDF i spróbuj
   wydrukować jeden model. Jeśli to też nie działa, problem jest w sterowniku,
   nie w makrze.
4. Sprawdź, czy folder `PDF` obok DGN jest zapisywalny.
5. Sprawdź log `PrintCorrectSize_<dgn>[_<model>].log` w folderze `PDF`.
6. Zamknij PDF w Acrobat/Reader przed ponownym uruchomieniem. Zablokowanego
   pliku nie da się nadpisać; w logu pojawi się
   `nie można usunąć starego PDF-a`.

Timeout wynosi 180 sekund na jeden PDF. Przy bardzo dużych lub rastrowych
modelach zwiększ `PDF_TIMEOUT_SEC` w źródle.

Jeśli sterownik jest znajdowany przez nietypową ścieżkę, możesz ustawić
`CHECK_PDF_DRIVER = False` w źródle, ale wtedy makro nie sprawdzi sterownika
przed drukowaniem.

## Acrobat nie otwiera utworzonego PDF-a

Jeśli plik `.pdf` istnieje, ale Acrobat/Reader pokazuje „nie jest obsługiwanym
typem pliku lub jest uszkodzony”, najczęściej nie jest to PDF, tylko plik
plotowania utworzony przez sterownik Windows printer.

- Ustaw `PDF_DRIVER = "pdf_map.pltcfg"` w źródle i skopiuj
  `docs/pdf_map.pltcfg` do `MS_PLTCFG_PATH`.
- Nie ustawiaj `PDF_DRIVER = "printer.plt"` do zapisu PDF przez
  `PRINT DESTINATION PLOTFILE`. Ten sterownik tworzy plik plotowania.
- Domyślna drukarka Windows może pozostać ustawiona na PDF24 — makro i tak
  używa sterownika Bentley PDF, a nie domyślnej drukarki.
- Najnowsza wersja sprawdza nagłówek `%PDF-` i zapisuje w logu
  `plik nie ma naglowka PDF`, zamiast zgłaszać fałszywy sukces.

### `printer.plt` nie tworzy PDF albo nie zmienia rozmiaru

`printer.plt` to sterownik Windows printer, a nie Bentley PDF. Przy
`PRINT DESTINATION PLOTFILE` nie tworzy prawdziwego PDF-a. Do zapisu PDF użyj
`pdf_map.pltcfg`. `printer.plt` możesz nadal używać do zwykłego drukowania
przez PDF24, poza tym makrem.

## PDF ma za grube linie i tekst

To różnica map grubości między `printer.plt` a standardowym `pdf.pltcfg`.
`printer.plt` zaczyna od `0.130, 0.180, 0.250, 0.350 mm`, a standardowy
`pdf.pltcfg` od `0.169, 0.375, 0.500, 0.625 mm`. Dlatego `pdf_map.pltcfg`
w tym repozytorium ma wartości z `printer.plt`.

Szczegóły: [`PDF_LINEWEIGHTS.md`](PDF_LINEWEIGHTS.md).

## Strona PDF ma standardowy rozmiar zamiast niestandardowego

Makro ustawia papier key-inami:

```text
PRINT XFORM <szerokość> MM
PRINT YFORM <wysokość> MM
```

To wymaga sterownika Bentley, który pozwala edytować rozmiar papieru. W oknie
druku:

1. W oknie druku otwórz edytor konfiguracji sterownika. W zależności od
   wersji V8i będzie to np. **File > Edit Printer Driver Configuration**,
   **File > Edit Printer Driver** albo osobna ikona konfiguracji sterownika.
2. Znajdź opcję w rodzaju **Allow paper size editing** i włącz ją.
3. Zapisz konfigurację sterownika.
4. Uruchom makro ponownie.

Jeśli organizacja używa własnego `.pltcfg` z zablokowanym rozmiarem papieru,
skopiuj `docs/pdf_map.pltcfg`, włącz edycję papieru i ustaw `PDF_DRIVER` w
makrze na nazwę swojej kopii.

Bardzo duża strona niestandardowa może też przekroczyć maksymalny rozmiar
formularza sterownika. Wtedy sterownik może ograniczyć stronę albo odmówić
wydruku.

## Makro przeskakuje do modelu głównego

Domyślnie `Main` powinien drukować tylko aktywny model. Jeśli makro nadal
przeskakuje do modelu głównego:

- sprawdź, czy uruchamiasz `Main`, a nie `MainAll`;
- sprawdź, czy `PRINT_ONLY_ACTIVE_MODEL = True` w źródle;
- upewnij się, że moduł nie jest starym `PrintCorrectSize1` — popraw nazwę
  modułu w key-inie albo usuń stary moduł.

`MainAll` celowo przechodzi przez wszystkie modele i może chwilowo aktywować
model główny.

## W modelu jest kilka ramek lub leveli `RAMKA`

Makro zbiera **każdą zamkniętą ramkę lub komórkę** ze wszystkich leveli,
których nazwa zawiera `RAMKA`, i tworzy dla niej osobny PDF. Duplikaty są
pomijane. Kolejność PDF-ów: od góry do dołu, potem od lewej do prawej.

Jeśli dostajesz za dużo albo za mało PDF-ów:

- sprawdź w podglądzie, ile ramek wykryto;
- na levelu `RAMKA` nie powinno być obrysów tabliczek ani innych zamkniętych
  elementów, które nie są ramką strony — każdy taki element dostanie osobny PDF;
- w razie potrzeby zawęź `BORDER_LEVEL_HINTS` do konkretnej nazwy levelu,
  np. `M_RAMKA`.

Jeśli ramka jest narysowana liniami, a nie zamkniętym kształtem lub komórką,
makro nie rozdzieli jej na osobne ramki — zrobi jedną stronę na model.

## W podglądzie wszystkie ramki są `POMINIETY`

Komunikat `POMINIETY` nie zawsze oznacza brak elementów. Makro mogło znaleźć
ramki, ale wyliczony rozmiar wypadł poza zakres `MIN_PAGE_MM`–`MAX_PAGE_MM`.
Najnowsza wersja pokazuje wtedy zmierzony rozmiar, np.
`POMINIETY (0.6 x 0.8 mm, poza zakresem 40-10000 mm)`.

Taka wartość oznacza błąd jednostek, nie brak geometrii. Najnowsza wersja
rozpoznaje, czy `Element.Range` jest w jednostkach master, czy w UOR, i wybiera
interpretację dającą sensowny rozmiar strony. Jeśli nadal widzisz `POMINIETY`:

- upewnij się, że importujesz najnowszy `src/PrintCorrectSize.bas`;
- sprawdź w **Design File Settings > Working Units**, czy model ma poprawne
  jednostki;
- wyślij zrzut podglądu z widocznym zmierzonym rozmiarem.

## Wariant 2 (v2) ma zły rozmiar

`Main2` wylicza skalę z jednej zaznaczonej ramki odniesienia i podanego dla
niej rozmiaru docelowego. Tolerancja dopasowania do A4/A3 wynosi **10 mm** na
każdym boku.

Jeśli rozmiar jest inny:

- sprawdź, czy w aktywnym modelu zaznaczona jest **dokładnie jedna** ramka
  odniesienia na levelu `RAMKA`;
- sprawdź, czy podany rozmiar docelowy jest poprawny, np. `A3` albo
  `297x420`;
- uruchom `Preview2` i sprawdź, czy pozycje mają dopisek `[x...]` z
  wyliczoną skalą;
- sprawdź, czy uruchamiasz `Main2`, a nie `Main`;
- pamiętaj, że sposób zapisu PDF jest taki sam jak w `Main`; różni się tylko
  rozmiar strony i tolerancja.

Jeśli ramka odniesienia ma inne proporcje niż rozmiar docelowy, makro uśrednia
skalę szerokości i wysokości. Dla standardowych A4/A3 proporcje są takie same,
więc wynik jest dokładny.

## Zły rozmiar strony

Najpierw uruchom `Preview`. Źródło jest pokazane w nawiasach:

- `[ARKUSZ]` — użyto definicji modelu arkusza. Sprawdź
  **Model Properties > Sheet > Size**.
- `[LEVEL RAMKI]` — znaleziono niezależną ramkę na levelu pasującym do
  `BORDER_LEVEL_HINTS` (domyślnie `RAMKA`, więc `M_RAMKA` i ` _RAMKA`).
  Każda taka ramka daje osobny PDF. Sprawdź, czy na levelu są tylko ramki,
  a nie obrysy tabliczek lub inne zamknięte elementy.
- `[ZAZNACZENIE]` — nie znaleziono ramki, ale coś było zaznaczone. Wyczyść
  zaznaczenie albo zaznacz właściwe elementy strony.
- `[ZAMKNIETY ELEMENT]` — użyto największego zamkniętego elementu. Jeśli to
  nie jest ramka strony, umieść ramkę na rozpoznanym levelu albo zaznacz ją
  ręcznie.
- `[GRANICE]` — nie znaleziono ramki ani definicji arkusza, więc użyto
  extents całej geometrii. Elementy poza stroną powiększą stronę.

Ramka jest mierzona jako prostokąt wyrównany do osi. Obrócona ramka jest
mierzona przez prostokąt otaczający (bounding box), czyli większy prostokąt.
Dla dokładnego rozmiaru używaj ramki wyrównanej do osi.

### Ręczne wymuszenie rozmiaru

Dla modelu rysunkowego zaznacz ramkę (albo wszystkie elementy wyznaczające
stronę) przed uruchomieniem makra. Zaznaczenie jest używane, gdy nie ma ramki
na levelu.

Jeśli ramka jest w referencji, a nie w aktywnym modelu, skan jej nie widzi.
Umieść ramkę w modelu głównym albo zaznacz elementy strony ręcznie. Model
zawierający wyłącznie referencje i brak geometrii lokalnej zostanie pominięty
jako `POMINIETY`.

## Dopasowanie A4/A3

Zmierzona ramka jest zaokrąglana do dokładnego A4 albo A3 tylko wtedy, gdy
**oba boki** mieszczą się w tolerancji 5 mm. Przykłady:

- 212 × 299 mm → A4 (210 × 297 mm)
- 300 × 423 mm → A3 (297 × 420 mm)
- 216 × 300 mm → wymiar rzeczywisty 216 × 300 mm (więcej niż 5 mm od A4)
- 420 × 594 mm → wymiar rzeczywisty 420 × 594 mm (A2 nie jest domyślnie
  zaokrąglane)

Podgląd pokazuje zarówno stronę końcową, jak i wymiar zmierzony. Aby
zaokrąglać inne rozmiary, dopisz je do `STANDARD_SIZES_TO_SNAP`, np.
`A4,A3,A2,B1`. Każda nazwa musi istnieć w funkcji `PaperDimensions` w źródle.

## Powstają dodatkowe PDF-y

`Main` drukuje tylko aktywny model. `MainAll` drukuje wszystkie modele.
Jeśli `MainAll` daje PDF-y dla modeli, których nie chcesz drukować:

- usuń lub zmień nazwy niechcianych modeli,
- ustaw `PRINT_ONLY_SHEETS_IF_PRESENT = True`, jeśli w pliku są modele arkuszy i
  chcesz drukować tylko je,
- albo dodaj filtr modeli w źródle.

## Każdy obiekt to osobny plik DGN

Obecna wersja drukuje **aktywny plik DGN**. Jeśli każdy obiekt jest osobnym
plikiem `.dgn`:

1. Otwórz plik.
2. Uruchom makro.
3. Powtórz dla następnego pliku.

Tryb batch na cały folder nie jest jeszcze dodany, ponieważ automatyczne
otwieranie plików może porzucić niezapisane zmiany.

## Rysunek jest minimalnie mniejszy od strony

Rozmiar strony PDF jest dokładny, ale sterownik PDF może dodać własne
niewielkie marginesy. To normalne dla niektórych konfiguracji sterownika.
Sprawdź marginesy w oknie konfiguracji sterownika.

Jeśli rysunek jest znacznie mniejszy, `Maximize` dopasowuje stronę, której
proporcje nie odpowiadają rysunkowi. Sprawdź, czy wykryty rozmiar jest
poprawny.

## Rysunek jest obcięty

Wykryta strona jest mniejsza niż rzeczywisty rysunek. Sprawdź podgląd i
źródło:

- dla modelu arkusza sprawdź rozmiar arkusza,
- dla levelu ramki sprawdź, czy level zawiera całą ramkę i czy nic nie jest
  na ukrytym/zablokowanym levelu,
- zaznacz pełną ramkę ręcznie.

## Makro zmienia fence albo aktywny model

Makro używa tymczasowego fence'a i aktywuje kolejne modele podczas drukowania.
Na końcu usuwa fence i wraca do modelu, który był aktywny przed uruchomieniem.
Fence, który istniał wcześniej, nie jest odtwarzany. Zapisz plik i nie
uruchamiaj makra, gdy potrzebujesz konkretnego fence'a.

Makro nie modyfikuje istniejących elementów rysunku. Tworzy tylko tymczasowy fence i
zmienia ustawienia druku.

## Plik DGN jest tylko do odczytu

Drukowanie powinno działać, ale makro tworzy folder `PDF` obok DGN. Jeśli
folder nie jest zapisywalny, makro się zatrzyma. Użyj zapisywalnej kopii DGN
albo zmień `OUTPUT_SUBFOLDER` na zapisywalne miejsce.

## Ścieżka DGN albo folderu zawiera spacje

Makro zwykle zamienia folder wyjściowy na krótką ścieżkę Windows
(`PROGRA~1`), zastępuje spacje w nazwie pliku znakiem `_` i zamienia polskie
znaki diakrytyczne w nazwie pliku na litery bez ogonków. To unika problemów
z parserem key-inów. Jeśli wolumin nie udostępnia krótkich ścieżek (niektóre
udziały sieciowe), makro ujmuje ścieżkę w cudzysłów. Jeśli to nadal nie
działa, do testu użyj folderu bez spacji i najlepiej bez polskich znaków
w ścieżce.

## Wersja MicroStation

Makro jest przeznaczone dla MicroStation V8i i korzysta z obiektów VBA V8i:

- `ModelReference.GetSheetDefinition`
- `Fence.DefineFromModelPoints`
- key-inów `PRINT ...`

MicroStation CONNECT ma inne API drukowania, więc ten sam kod nie jest
przewidziany dla CONNECT. Część odpowiedzialną za wykrywanie rozmiaru i pliki
można zaadaptować, ale wywołania druku trzeba by zastąpić.
