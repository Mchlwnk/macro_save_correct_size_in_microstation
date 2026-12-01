# Lista kontrolna testów

Użyj tej listy przed publikacją nowej wersji i przed pierwszym użyciem makra
na produkcyjnych rysunkach.

## Przygotowanie

- [ ] Pracuj na **kopii** prawdziwego pliku DGN.
- [ ] Zapisz plik.
- [ ] Zapisz sobie oczekiwane rozmiary arkuszy dla każdego modelu.
- [ ] Sprawdź, czy `docs/pdf_map.pltcfg` jest skopiowany do folderu
      z `MS_PLTCFG_PATH`.
- [ ] Sprawdź, czy `PDF_DRIVER` wskazuje `pdf_map.pltcfg`.
- [ ] Sprawdź, czy `MS_PLTCFG_PATH` wskazuje folder ze sterownikiem.
- [ ] Sprawdź, czy sterownik pozwala na edycję rozmiaru papieru.
- [ ] Sprawdź, czy ramki są na levelach `M_RAMKA` albo ` _RAMKA`.
- [ ] Sprawdź rzeczywistą nazwę modułu w Project Explorer
      (`PrintCorrectSize` albo `PrintCorrectSize1`) i używaj jej w key-inach.

## SelfTest

- [ ] Uruchom `vba run [PrintCorrectSize]PrintCorrectSize.SelfTest`.
      Dla modułu z jedynką:
      `vba run [PrintCorrectSize]PrintCorrectSize1.SelfTest`.
- [ ] Komunikat to `SelfTest OK.` oraz `Sprawdzone testy: 13/13`.
- [ ] Brak komunikatów `SelfTest: BLAD` i nazw nieudanych testów.
- [ ] SelfTest nie wymaga otwartego DGN, sterownika ani PDF Creatora.
- [ ] Wiadomo, że SelfTest **nie sprawdza** skanowania ramek, fence'a,
      key-inów `PRINT` ani rzeczywistego rozmiaru PDF-a.

## Podgląd

- [ ] Otwórz model z wycięciami/ramkami.
- [ ] Uruchom `PrintCorrectSize.Preview` (albo
      `PrintCorrectSize1.Preview`).
- [ ] Podgląd pokazuje **tylko aktywny model**, bez przeskoku do modelu
      głównego.
- [ ] Każda niezależna ramka ma osobną pozycję.
- [ ] Liczba pozycji odpowiada oczekiwanej liczbie PDF-ów.
- [ ] Na końcu jest `Liczba PDF-ow: <liczba>`.
- [ ] Uruchom `PrintCorrectSize.MainAll` tylko jeśli naprawdę chcesz wszystkie
      modele.
- [ ] Każdy oczekiwany model i każda ramka są na liście.
- [ ] Nie ma modeli-źródeł, których nie chcesz drukować.
- [ ] Wykryte rozmiary zgadzają się z rzeczywistymi ramkami (z dokładnością
      do ułamka milimetra).
- [ ] Źródło w nawiasach ma sens:
      `LEVEL RAMKI`, `ARKUSZ`, `ZAZNACZENIE`, `ZAMKNIETY ELEMENT`, `GRANICE`.
- [ ] Żaden model ani ramka nie są oznaczone jako `POMINIETY` przez pomyłkę.

## Druk

- [ ] Uruchom `PrintCorrectSize.Main` w aktywnym modelu.
- [ ] Potwierdź listę ramek/stron.
- [ ] Makro nie przeskakuje do modelu głównego.
- [ ] Makro kończy się bez okna błędu.
- [ ] Cztery ramki w jednym modelu dają cztery PDF-y, np.
      `01_Model_A3.pdf` i `02_Model_A3.pdf`.
- [ ] Nazwa pliku ma postać `<numer>_<model>_<rozmiar>.pdf`.
- [ ] Rozmiar w nazwie to `A3`, `A4` albo wymiar, np. `297x550`.
- [ ] Numer `_01`, `_02` itd. jest zawsze obecny.
- [ ] W folderze `PDF` jest log `PrintCorrectSize_<dgn>_<model>.log`.
- [ ] Log pokazuje `OK` dla każdej oczekiwanej ramki, np.
      `OK   <model> / 01` i `OK   <model> / 02`.

## Wariant 2 (v2)

- [ ] W aktywnym modelu zaznacz jedną ramkę odniesienia na levelu `RAMKA`.
- [ ] Uruchom `PrintCorrectSize.Preview2`.
- [ ] Makro odczyta ramkę i zapyta o docelowy rozmiar.
- [ ] Podaj np. `A3` albo `297x420`.
- [ ] Rozmiary w podglądzie mają dopisek `[x...]` z wyliczoną skalą.
- [ ] Skala jest wyliczona z ramki odniesienia, a nie wpisana na stałe.
- [ ] Uruchom `PrintCorrectSize.Main2` z tą samą ramką odniesienia.
- [ ] PDF ma stronę odpowiadającą wyliczonej skali.
- [ ] Dla ramki A4 `210 × 297` i celu A3 strona powinna wyjść jako A3.
- [ ] Sposób zapisu PDF jest taki sam jak w `Main`; różni się tylko rozmiar
      strony i tolerancja.
- [ ] Nazwa pliku zawiera rozmiar po powiększeniu, np. `01_Model_A3.pdf`.
- [ ] Tolerancja dopasowania do A4/A3 w tym wariancie wynosi 10 mm.
- [ ] Zaznaczenie zera ramek lub kilku ramek pokazuje komunikat.

## Weryfikacja PDF

Dla każdego PDF-a:

- [ ] Plik istnieje i nie ma rozmiaru 0 bajtów.
- [ ] Plik zaczyna się od nagłówka `%PDF-` (nie jest plikiem plotowania).
- [ ] Jest po jednym PDF na każdą niezależną ramkę.
- [ ] Rozmiar strony w **File > Properties** zgadza się z wykrytym rozmiarem.
- [ ] Rysunek nie jest obcięty.
- [ ] Rysunek wypełnia stronę (z uwzględnieniem marginesów sterownika).
- [ ] Grubości linii, wypełnienia, tekst i referencje wyglądają poprawnie.
- [ ] PDF otwiera się w Acrobat/Reader bez błędów.

## Przypadki brzegowe

- [ ] Ramka A4 pionowa.
- [ ] Ramka A3 pozioma.
- [ ] Ramka w granicach 5 mm od A4, np. 212 × 299 mm → strona 210 × 297 mm.
- [ ] Ramka w granicach 5 mm od A3, np. 300 × 423 mm → strona 297 × 420 mm.
- [ ] Ramka 6 mm od A4, np. 216 × 300 mm → strona 216 × 300 mm.
- [ ] Ramka A2 albo B → strona zachowuje zmierzony wymiar.
- [ ] Ramka niestandardowa, np. 350 × 500 mm.
- [ ] Ramka na `M_RAMKA`.
- [ ] Ramka na ` _RAMKA` (z początkową spacją).
- [ ] Kilka leveli `RAMKA` w jednym modelu — każda niezależna ramka daje PDF.
- [ ] Kilka ramek w jednym modelu — osobny PDF dla każdej, numeracja `_01`,
      `_02` itd. Kolejność od góry do dołu.
- [ ] Obrys tabliczki lub inny zamknięty element na levelu `RAMKA` — przenieś
      go na inny level; inaczej makro utworzy dla niego dodatkowy PDF.
- [ ] Ramka z linii, nie z zamkniętego kształtu — makro robi jedną stronę
      na model (nie rozdziela ramek).
- [ ] Ramka z tekstem lub wymiarem poza obrysem — strona nie może się
      powiększyć.
- [ ] Model bez ramki, z zaznaczeniem elementów strony.
- [ ] DGN z modelami arkuszy i modelami źródłowymi.
- [ ] DGN w ścieżce ze spacjami.
- [ ] Nazwa modelu ze znakami niedozwolonymi w nazwie pliku.
- [ ] Nazwa pliku zawiera rozmiar standardowy, np. `A3`, oraz wymiar
      niestandardowy, np. `297x550`.
- [ ] Dwie ramki tego samego rozmiaru mają różne numery `_01`, `_02`.
- [ ] Model, który powinien zostać pominięty jako pusty.

## Po teście

- [ ] Zamknij PDF-y.
- [ ] Usuń testowe PDF-y i logi z folderu roboczego repozytorium (są ignorowane
      przez `.gitignore`).
- [ ] Nie commituj prawdziwych plików DGN ani PDF-ów.
