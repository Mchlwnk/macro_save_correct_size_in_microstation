# Grubość linii i tekstu w PDF

Domyślny `pdf.pltcfg` mapuje grubości linii MicroStation na większe wartości
niż `printer.plt`. Przez to linie i teksty w PDF-ach z makra są grubsze niż
przy ręcznym druku przez PDF24.

## Przyczyna

`printer.plt` ma mapę:

```text
weight_strokes(mm)=(0.130, 0.180, 0.250, 0.350, 0.500, 0.750, 1.000, ...)
```

a domyślny `pdf.pltcfg` miał:

```text
0.169, 0.375, 0.500, 0.625, 0.750, 0.875, 1.000, ...
```

Dla typowych grubości 2 i 3 różnica jest prawie dwukrotna. Dlatego tekst
i cienkie linie wyglądają pogrubione.

## Poprawione wartości

W `pdf.pltcfg` trzeba ustawić mapy grubości na wartości z `printer.plt`:

| Waga | Szerokość [mm] |
|---|---|
| 0 | 0.130 |
| 1 | 0.180 |
| 2 | 0.250 |
| 3 | 0.350 |
| 4 | 0.500 |
| 5 | 0.750 |
| 6 | 1.000 |
| 7 | 1.125 |
| 8–31 | 1.250, 1.375, ... 4.125 |

Dodatkowo `DefaultLineJoin` warto ustawić na `5`, tak jak `linejoin = 5`
w `printer.plt`.

Gotowy plik jest w [`pdf.pltcfg`](pdf.pltcfg) w tym folderze. Ma już wpisane
wszystkie 32 wartości z `printer.plt`.

## Jak użyć gotowego pliku

Najbezpieczniej nie nadpisywać systemowego `pdf.pltcfg`:

1. Skopiuj `docs/pdf.pltcfg` do folderu z `MS_PLTCFG_PATH` pod nazwą
   `pdf_map.pltcfg`.
2. W `src/PrintCorrectSize.bas` ustaw:

   ```vb
   Private Const PDF_DRIVER As String = "pdf_map.pltcfg"
   ```

3. W MicroStation otwórz **Print > File > Reload Printer Driver Configuration**.
4. Uruchom makro ponownie.

Możesz też zastąpić swój `pdf.pltcfg` plikiem z tego repozytorium, ale najpierw
zrób kopię oryginału.

## Ręczna zmiana w MicroStation

1. **Print > File > Edit Printer Driver Configuration**.
2. Otwórz zakładkę **Weight Maps**.
3. Zaznacz wszystkie mapy i kliknij **Edit**.
4. Ustaw wartości z tabeli powyżej.
5. Zapisz konfigurację i wybierz **File > Reload Printer Driver Configuration**.

Po zmianie linie i teksty powinny wyglądać jak przy druku przez
`printer.plt`, ale PDF nadal będzie tworzony przez `pdf.pltcfg`.

## Jeśli nadal jest za grubo

- Sprawdź, czy w **Settings > Print Attributes** jest włączone
  **Line Weights**.
- Sprawdź, czy do wydruku nie jest podpięta pen table, która zmienia grubości.
- Sprawdź, czy używasz właściwego pliku `.pltcfg` — nazwa jest widoczna
  w tytule okna druku i w logu makra.

## Pochodzenie plików

`pdf.pltcfg` i `printer.plt` w tym folderze to kopie konfiguracji
dostarczonych z MicroStation, użyte do porównania ustawień. Nie są objęte
licencją MIT tego repozytorium.
