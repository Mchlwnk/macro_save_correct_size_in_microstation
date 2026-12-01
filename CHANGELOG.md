# Historia zmian

## 2.6.0 — 2026-12-01

- Każda niezależna ramka z levelu `RAMKA` jest zapisywana jako osobny PDF.
- Fence jest tworzony z elementu ramki (`Fence.DefineFromElement`), z awaryjnym
  prostokątem, gdy element nie nadaje się na fence.
- Nazwy plików: `<numer>_<model>_<rozmiar>.pdf`, np. `01_Model_A3.pdf`.
- Rozmiar w nazwie to `A4`, `A3` albo wymiar w mm, np. `297x550`.
- Domyślny sterownik: `pdf_map.pltcfg` z grubościami linii z `printer.plt`.
- `pdf_map.pltcfg` jest dołączony do wydania i do dokumentacji.
- `Main2`/`Preview2`/`MainAll2` wyliczają skalę z jednej zaznaczonej ramki
  odniesienia i podanego rozmiaru docelowego.
- Wariant 2 używa tolerancji dopasowania do A4/A3 wynoszącej 10 mm; zwykły
  `Main` nadal używa 5 mm.
- Poprawione przeliczanie jednostek `Element.Range` (master/UOR) i wykrywanie
  rozmiaru ramek.
- Sprawdzanie nagłówka `%PDF-` przed uznaniem pliku za poprawny PDF.
- Podgląd pokazuje jednostki modelu i wykryte rozmiary.
- Dokumentacja: instalacja, lista testów, typowe problemy i grubości linii.
