Attribute VB_Name = "PrintCorrectSize"
'==============================================================================
' PrintCorrectSize
'
' Makro VBA dla MicroStation V8i.
'
' Zapisuje kazda ramke z aktywnego modelu DGN do osobnego PDF-a i ustawia
' rozmiar strony PDF na rozmiar tej ramki. Rozwiazuje typowy problem
' drukowania zbiorczego: przy jednym rozmiarze papieru arkusze A4 sa
' pomniejszone, a wieksze arkusze sa obcinane.
'
' Kazda niezalezna zamknieta ramka (albo komorka) na levelu, ktorego nazwa
' zawiera BORDER_LEVEL_HINTS, daje osobny PDF. Kolejnosc: od gory do dolu,
' potem od lewej do prawej. Nazwa pliku: <numer>_<model>_<rozmiar>.pdf.
' Main2/Preview2 wyznaczaja skale z zaznaczonej ramki odniesienia i jej
' docelowego rozmiaru, a potem stosuja te skale do pozostalych ramek.
'
' Gdy model nie ma ramek, rozmiar strony jest wykrywany w tej kolejnosci:
'   1. definicja arkusza w sheet modelu (Model Properties > Sheet > Size)
'   2. zaznaczenie w modelu (jesli cos jest zaznaczone) -> rozwiazanie awaryjne
'   3. najwiekszy zamkniety element w modelu
'   4. granice (extents) wszystkich elementow graficznych w modelu
'
' Zmierzona strona w granicach STANDARD_SIZE_TOLERANCE_MM od A4 albo A3 jest
' zaokraglana do dokladnego rozmiaru ISO. W wariancie Main2 tolerancja wynosi
' 10 mm. Pozostale rozmiary zachowuja zmierzona szerokosc i wysokosc.
'
' Makro korzysta ze sterownika z PDF_DRIVER (domyslnie pdf_map.pltcfg) i z
' udokumentowanych key-inow PRINT .... Sterownik ten tworzy prawdziwy plik
' PDF. Sterownik printer.plt (Windows printer) nie nadaje sie do zapisu PDF
' przez PRINT DESTINATION PLOTFILE.
'
' Cel: MicroStation V8i (SELECTseries), VBA 6/7.
'==============================================================================

Option Explicit

'------------------------------------------------------------------------------
' Ustawienia do edycji przez uzytkownika
'------------------------------------------------------------------------------

Private Const MACRO_VERSION As String = "2.6 (2026-12-01)"

' Sterownik wydruku. pdf_map.pltcfg to sterownik Bentley PDF z mapami
' grubosci linii zgodnymi z printer.plt. Tylko Bentley PDF daje prawdziwy
' plik PDF przez PRINT DESTINATION PLOTFILE. Plik jest szukany przez
' MS_PLTCFG_PATH albo podana sciezka.
Private Const PDF_DRIVER As String = "pdf_map.pltcfg"

' Sprawdz, czy PDF_DRIVER istnieje, zanim makro zacznie dzialac na rysunku.
' Ustaw False, jesli sterownik jest znajdowany przez sciezke spoza
' MS_PLTCFG_PATH.
Private Const CHECK_PDF_DRIVER As Boolean = True

' Podfolder tworzony obok pliku DGN. Ustaw "", aby zapisywac obok DGN.
Private Const OUTPUT_SUBFOLDER As String = "PDF"

' Fragmenty nazw leveli ramki. Wielkosc liter nie ma znaczenia.
' Oddzielaj przecinkami. Ustaw "", aby pominac ten etap wykrywania.
' "RAMKA" pasuje do "M_RAMKA" i " _RAMKA".
Private Const BORDER_LEVEL_HINTS As String = "RAMKA"

' Jesli True, zaznaczenie jest uzywane awaryjnie, gdy nie ma ramki.
' Definicja sheet modelu i level ramki zawsze maja pierwszenstwo.
Private Const USE_SELECTION_AS_PAGE As Boolean = True

' Jesli DGN zawiera sheet modele, drukuj tylko je. Modele rysunkowe w takim
' pliku to zwykle geometria zrodlowa, a nie arkusze do wydruku.
' Domyslnie False, bo to makro jest przeznaczone dla modeli rysunkowych,
' z ktorych kazdy ma wlasna ramke.
Private Const PRINT_ONLY_SHEETS_IF_PRESENT As Boolean = False

' Domyslnie drukuj tylko model, ktory jest aktualnie aktywny. To wazne, gdy
' DGN ma model glowny i dodatkowe modele z wycieciami/ramkami. Ustaw False,
' jesli Main ma drukowac wszystkie modele.
Private Const PRINT_ONLY_ACTIVE_MODEL As Boolean = True

' Rozmiary standardowe, ktore sa zaokraglane do dokladnego wymiaru ISO.
' Tylko te nazwy sa zaokraglane; pozostale rozmiary zachowuja zmierzona
' szerokosc i wysokosc. Domyslnie A4 i A3; Main tolerancja 5 mm, Main2 10 mm.
Private Const STANDARD_SIZES_TO_SNAP As String = "A4,A3"
Private Const STANDARD_SIZE_TOLERANCE_MM As Double = 5#

' Wariant Main2/Preview2: skala jest wyliczana z ramki odniesienia,
' a tolerancja dopasowania do A4/A3 wynosi 10 mm.
Private Const MAIN2_TOLERANCE_MM As Double = 10#

' Rozsadne granice wykrytej strony (milimetry).
Private Const MIN_PAGE_MM As Double = 40#
Private Const MAX_PAGE_MM As Double = 10000#

' Ile sekund czekac na jeden PDF, zanim makro uzna, ze sie nie udalo.
Private Const PDF_TIMEOUT_SEC As Long = 180

' Zapisz krotki log obok PDF-ow.
Private Const WRITE_LOG As Boolean = True

'------------------------------------------------------------------------------
' Typy prywatne i stan modulu
'------------------------------------------------------------------------------

Private Type BBox
    Valid As Boolean
    MinX As Double
    MinY As Double
    MaxX As Double
    MaxY As Double
End Type

Private Type PageInfo
    Valid As Boolean
    Source As String
    Paper As String
    IsSheet As Boolean
    WidthMM As Double
    HeightMM As Double
    MeasuredWidthMM As Double
    MeasuredHeightMM As Double
    Box As BBox
End Type

Private m_fso As Object
Private m_logPath As String
Private m_printAllModels As Boolean
Private m_scaleFactor As Double
Private m_snapToleranceMM As Double

'==============================================================================
' Publiczne punkty wejscia
'==============================================================================

' Glowne wejscie. Drukuje aktywny model (albo wszystkie modele, jesli
' PRINT_ONLY_ACTIVE_MODEL = False).
Public Sub Main()
    PrintCorrectSize
End Sub

' To samo co Main, ale skale wyznacza uzytkownik: zaznacza ramke odniesienia
' i podaje jej docelowy rozmiar. Tolerancja dopasowania wynosi 10 mm.
' Sciezka drukowania jest identyczna jak w Main: ten sam fence, SendPageSetup
' i ExecutePdf. Main2 zmienia tylko m_scaleFactor i tolerancje.
Public Sub Main2()
    If Not ConfigureV2() Then Exit Sub
    m_printAllModels = Not PRINT_ONLY_ACTIVE_MODEL
    PrintCorrectSizeInternal
End Sub

' Drukuje wszystkie modele z aktywnego DGN, niezaleznie od ustawienia
' PRINT_ONLY_ACTIVE_MODEL.
Public Sub MainAll()
    PrintAllModels
End Sub

' To samo co MainAll, ale skale wyznacza ramka odniesienia i jej rozmiar docelowy.
Public Sub MainAll2()
    If Not ConfigureV2() Then Exit Sub
    m_printAllModels = True
    PrintCorrectSizeInternal
End Sub

' Pokazuje, co zostaloby wydrukowane, bez tworzenia PDF-ow.
Public Sub Preview()
    PreviewCorrectSize
End Sub

' Podglad wariantu 2. Skala jest wyznaczana z ramki odniesienia i celu.
Public Sub Preview2()
    If Not ConfigureV2() Then Exit Sub
    m_printAllModels = Not PRINT_ONLY_ACTIVE_MODEL
    PreviewCorrectSizeInternal
End Sub

' Wariant 2: uzytkownik zaznacza jedna ramke odniesienia i podaje jej
' docelowy rozmiar. Na tej podstawie wyliczana jest jedna skala dla wszystkich
' ramek. Tolerancja dopasowania do A4/A3 wynosi 10 mm.
Private Function ConfigureV2() As Boolean
    Dim m As ModelReference
    Dim b As BBox
    Dim selected As Long
    Dim refW As Double
    Dim refH As Double
    Dim targetW As Double
    Dim targetH As Double
    Dim scaleW As Double
    Dim scaleH As Double
    Dim factor As Double

    ConfigureV2 = False

    If Not Application.HasActiveDesignFile Then
        MsgBox "Najpierw otworz plik DGN.", vbExclamation, "PrintCorrectSize"
        Exit Function
    End If

    Set m = ActiveModelReference
    selected = SelectedFrameBox(m, b)

    If selected = 0 Then
        MsgBox "W wariancie 2 zaznacz jedna ramke odniesienia na levelu RAMKA " & _
               "i uruchom makro ponownie." & vbCrLf & vbCrLf & _
               "Zaznaczenie musi byc w aktywnym modelu.", _
               vbExclamation, "PrintCorrectSize - wariant 2"
        Exit Function
    End If

    If selected > 1 Then
        MsgBox "Zaznacz tylko jedna ramke odniesienia. " & _
               "Aktualnie zaznaczonych jest: " & selected & ".", _
               vbExclamation, "PrintCorrectSize - wariant 2"
        Exit Function
    End If

    BBoxSizeMM m, b, refW, refH
    If refW <= 0# Or refH <= 0# Then
        MsgBox "Nie mozna odczytac rozmiaru zaznaczonej ramki.", _
               vbExclamation, "PrintCorrectSize - wariant 2"
        Exit Function
    End If

    If Not AskTargetSize(refW, refH, targetW, targetH) Then Exit Function

    scaleW = targetW / refW
    scaleH = targetH / refH
    factor = (scaleW + scaleH) / 2#

    If factor <= 0# Then
        MsgBox "Nie mozna wyliczyc skali dla podanego rozmiaru.", _
               vbExclamation, "PrintCorrectSize - wariant 2"
        Exit Function
    End If

    If MsgBox("Ramka odniesienia: " & Format$(refW, "0.0") & " x " & _
              Format$(refH, "0.0") & " mm" & vbCrLf & _
              "Rozmiar docelowy: " & Format$(targetW, "0.0") & " x " & _
              Format$(targetH, "0.0") & " mm" & vbCrLf & _
              "Wyliczona skala: " & Format$(factor, "0.0000") & "x" & _
              vbCrLf & vbCrLf & "Kontynuowac?", _
              vbOKCancel + vbQuestion, "PrintCorrectSize - wariant 2") <> vbOK Then
        Exit Function
    End If

    m_scaleFactor = factor
    m_snapToleranceMM = MAIN2_TOLERANCE_MM
    ConfigureV2 = True
End Function

Private Function AskTargetSize(ByVal refW As Double, ByVal refH As Double, _
                               ByRef targetW As Double, ByRef targetH As Double) As Boolean
    Dim answer As String

    AskTargetSize = False
    answer = InputBox("Zaznaczona ramka ma " & Format$(refW, "0.0") & " x " & _
                      Format$(refH, "0.0") & " mm." & vbCrLf & vbCrLf & _
                      "Podaj docelowy rozmiar tej ramki:" & vbCrLf & _
                      "A4, A3, A2, A1, A0, B1... albo wymiar, np. 297x420", _
                      "PrintCorrectSize - wariant 2", "A3")
    If Len(Trim$(answer)) = 0 Then Exit Function

    If ParseTargetSize(answer, refW, refH, targetW, targetH) Then
        AskTargetSize = True
    Else
        MsgBox "Nie rozpoznano rozmiaru: " & answer & vbCrLf & vbCrLf & _
               "Podaj nazwe standardu (A4, A3, ...) albo wymiar w mm, " & _
               "np. 297x420.", vbExclamation, "PrintCorrectSize - wariant 2"
    End If
End Function

Private Function ParseTargetSize(ByVal text As String, ByVal refW As Double, ByVal refH As Double, _
                                 ByRef targetW As Double, ByRef targetH As Double) As Boolean
    Dim s As String
    Dim parts() As String
    Dim stdW As Double
    Dim stdH As Double
    Dim tmp As Double

    ParseTargetSize = False
    targetW = 0#
    targetH = 0#

    s = UCase$(Trim$(text))
    s = Replace(s, " ", "")
    s = Replace(s, "MM", "")

    If PaperDimensions(s, stdW, stdH) Then
        ' Dopasuj orientacje standardu do orientacji ramki odniesienia.
        If (refW > refH And stdW < stdH) Or (refW <= refH And stdW > stdH) Then
            tmp = stdW
            stdW = stdH
            stdH = tmp
        End If
        targetW = stdW
        targetH = stdH
        ParseTargetSize = True
        Exit Function
    End If

    s = LCase$(Replace(s, "*", "x"))
    parts = Split(s, "x")
    If UBound(parts) = 1 Then
        If IsNumeric(parts(0)) And IsNumeric(parts(1)) Then
            targetW = CDbl(parts(0))
            targetH = CDbl(parts(1))
            If targetW > 0# And targetH > 0# Then ParseTargetSize = True
        End If
    End If
End Function

Private Function SelectedFrameBox(ByVal m As ModelReference, ByRef b As BBox) As Long
    Dim ee As ElementEnumerator
    Dim el As Element
    Dim r As Range3d
    Dim levelName As String
    Dim isFrame As Boolean
    Dim count As Long

    BBoxInit b
    count = 0

    On Error Resume Next
    Set ee = m.GetSelectedElements
    If ee Is Nothing Then
        SelectedFrameBox = 0
        Exit Function
    End If

    Do While ee.MoveNext
        Err.Clear
        Set el = ee.Current
        If Err.Number = 0 Then
            If el.IsGraphical Then
                levelName = ""
                levelName = el.Level.Name
                If Err.Number = 0 Then
                    If MatchesAny(levelName, BORDER_LEVEL_HINTS) Then
                        isFrame = False
                        isFrame = el.IsClosedElement
                        If Err.Number <> 0 Then
                            Err.Clear
                            isFrame = False
                        End If
                        If Not isFrame Then
                            isFrame = el.IsCellElement
                            If Err.Number <> 0 Then
                                Err.Clear
                                isFrame = False
                            End If
                        End If
                        If Not isFrame Then
                            isFrame = el.IsSharedCellElement
                            If Err.Number <> 0 Then
                                Err.Clear
                                isFrame = False
                            End If
                        End If

                        If isFrame Then
                            r = el.Range
                            If Err.Number = 0 Then
                                count = count + 1
                                BBoxAdd b, r
                            End If
                        End If
                    End If
                End If
            End If
        End If
        Err.Clear
    Loop
    On Error GoTo 0
    Err.Clear

    SelectedFrameBox = count
End Function

' Testuje logike rozmiarow i nazw plikow bez drukowania i bez DGN.
' Uruchom: vba run [PrintCorrectSize]PrintCorrectSize.SelfTest
' Dla modulu z jedynka: [PrintCorrectSize]PrintCorrectSize1.SelfTest
Public Sub SelfTest()
    Dim failures As Long
    Dim total As Long
    Dim result As String
    Dim polishName As String
    Dim failNames As String

    failures = 0
    total = 0
    failNames = ""
    m_scaleFactor = 1#
    m_snapToleranceMM = STANDARD_SIZE_TOLERANCE_MM

    CheckSnap "A4 212x299", 212#, 299#, True, "A4", 210#, 297#, failures, total, failNames
    CheckSnap "A4 poziomo 299x212", 299#, 212#, True, "A4", 297#, 210#, failures, total, failNames
    CheckSnap "A3 300x423", 300#, 423#, True, "A3", 297#, 420#, failures, total, failNames
    CheckSnap "A4 za daleko 216x300", 216#, 300#, False, "", 0#, 0#, failures, total, failNames
    CheckSnap "A2 bez zaokraglania 420x594", 420#, 594#, False, "", 0#, 0#, failures, total, failNames
    CheckSnap "B1 bez zaokraglania 707x1000", 707#, 1000#, False, "", 0#, 0#, failures, total, failNames

    total = total + 1
    If KeyinNumber(210#) <> "210.000" Then
        failures = failures + 1
        failNames = failNames & "KeyinNumber; "
    End If

    total = total + 1
    If Not MatchesAny("M_RAMKA", "RAMKA") Then
        failures = failures + 1
        failNames = failNames & "MatchesAny M_RAMKA; "
    End If
    total = total + 1
    If Not MatchesAny(" _RAMKA", "RAMKA") Then
        failures = failures + 1
        failNames = failNames & "MatchesAny _RAMKA; "
    End If

    total = total + 1
    If SanitizeFileName("A/B:C") <> "A_B_C" Then
        failures = failures + 1
        failNames = failNames & "Sanitize A/B:C; "
    End If
    total = total + 1
    If SanitizeFileName("   ") <> "model" Then
        failures = failures + 1
        failNames = failNames & "Sanitize spaces; "
    End If
    total = total + 1
    If SanitizeFileName("CON") <> "_CON" Then
        failures = failures + 1
        failNames = failNames & "Sanitize CON; "
    End If

    polishName = "Mapa " & ChrW(&H141) & ChrW(&HF3) & "d" & ChrW(&H17A) & " 1"
    total = total + 1
    If SanitizeFileName(polishName) <> "Mapa_Lodz_1" Then
        failures = failures + 1
        failNames = failNames & "Sanitize Polish; "
    End If

    If failures = 0 Then
        result = "SelfTest OK." & vbCrLf & vbCrLf & _
                 "Sprawdzone testy: " & total & "/" & total
    Else
        result = "SelfTest: BLAD" & vbCrLf & vbCrLf & _
                 "Nieudane testy: " & failures & " z " & total & vbCrLf & vbCrLf & _
                 failNames
    End If

    MsgBox result, IIf(failures = 0, vbInformation, vbExclamation), "PrintCorrectSize - SelfTest"
End Sub

Private Sub CheckSnap(ByVal testName As String, ByVal wMM As Double, ByVal hMM As Double, _
                      ByVal expectSnap As Boolean, ByVal expectPaper As String, _
                      ByVal expectW As Double, ByVal expectH As Double, _
                      ByRef failures As Long, ByRef total As Long, ByRef failNames As String)
    Dim outW As Double
    Dim outH As Double
    Dim paperName As String
    Dim gotSnap As Boolean

    total = total + 1
    gotSnap = SnapToStandard(wMM, hMM, outW, outH, paperName)

    If gotSnap <> expectSnap Then
        failures = failures + 1
        failNames = failNames & testName & " (snap); "
        Exit Sub
    End If

    If expectSnap Then
        If paperName <> expectPaper Then
            failures = failures + 1
            failNames = failNames & testName & " (paper); "
        ElseIf Abs(outW - expectW) > 0.01 Or Abs(outH - expectH) > 0.01 Then
            failures = failures + 1
            failNames = failNames & testName & " (size); "
        End If
    End If
End Sub

' Drukuje aktywny model (domyslnie) albo wszystkie modele.
Public Sub PrintCorrectSize()
    m_scaleFactor = 1#
    m_snapToleranceMM = STANDARD_SIZE_TOLERANCE_MM
    m_printAllModels = Not PRINT_ONLY_ACTIVE_MODEL
    PrintCorrectSizeInternal
End Sub

' Drukuje wszystkie modele z aktywnego DGN.
Public Sub PrintAllModels()
    m_scaleFactor = 1#
    m_snapToleranceMM = STANDARD_SIZE_TOLERANCE_MM
    m_printAllModels = True
    PrintCorrectSizeInternal
End Sub

Private Sub PrintCorrectSizeInternal()
    Dim df As DesignFile
    Dim models As ModelReferences
    Dim originalModel As ModelReference
    Dim printModels() As ModelReference
    Dim frames() As Element
    Dim boxes() As BBox
    Dim frameCount As Long
    Dim pi As PageInfo
    Dim m As ModelReference
    Dim i As Long
    Dim j As Long
    Dim n As Long
    Dim outFolder As String
    Dim logBase As String
    Dim driverArg As String
    Dim summary As String
    Dim modelSummary As String
    Dim result As String
    Dim okCount As Long
    Dim failCount As Long
    Dim skipped As Long
    Dim totalPages As Long
    Dim pdfPath As String
    Dim answer As VbMsgBoxResult

    If Not Application.HasActiveDesignFile Then
        MsgBox "Najpierw otworz plik DGN.", vbExclamation, "PrintCorrectSize"
        Exit Sub
    End If

    Set df = ActiveDesignFile
    Set models = df.Models
    If models.Count = 0 Then
        MsgBox "Aktywny plik DGN nie ma modeli.", vbExclamation, "PrintCorrectSize"
        Exit Sub
    End If

    If Len(df.FullName) = 0 Then
        MsgBox "Zapisz plik DGN przed drukowaniem.", vbExclamation, "PrintCorrectSize"
        Exit Sub
    End If

    On Error Resume Next
    Set m_fso = CreateObject("Scripting.FileSystemObject")
    On Error GoTo 0
    Err.Clear
    If m_fso Is Nothing Then
        MsgBox "Nie mozna uruchomic Scripting.FileSystemObject.", vbExclamation, "PrintCorrectSize"
        Exit Sub
    End If

    If CHECK_PDF_DRIVER Then
        If Not PrintDriverExists(PDF_DRIVER) Then
            If MsgBox("Nie znaleziono sterownika '" & PDF_DRIVER & "' w MS_PLTCFG_PATH." & vbCrLf & vbCrLf & _
                      "MicroStation moze go jednak znalezc w innym miejscu (np. dla plikow .plt)." & vbCrLf & _
                      "Kontynuowac?", vbYesNo + vbQuestion, "PrintCorrectSize") <> vbYes Then
                Exit Sub
            End If
        End If
    End If

    outFolder = GetOutputFolder(df)
    If outFolder = "" Then Exit Sub

    If Not EnsureFolder(outFolder) Then
        MsgBox "Nie mozna utworzyc folderu wyjsciowego:" & vbCrLf & outFolder, vbExclamation, "PrintCorrectSize"
        Exit Sub
    End If

    m_logPath = ""
    If WRITE_LOG Then
        logBase = "PrintCorrectSize_" & SanitizeFileName(m_fso.GetBaseName(df.FullName))
        If Not m_printAllModels Then
            logBase = logBase & "_" & SanitizeFileName(ActiveModelReference.Name)
        End If
        m_logPath = m_fso.BuildPath(outFolder, logBase & ".log")
        On Error Resume Next
        m_fso.CreateTextFile m_logPath, True, True
        On Error GoTo 0
        Err.Clear
    End If

    Set originalModel = ActiveModelReference
    BuildPrintList models, printModels, n, m_printAllModels

    If n = 0 Then
        MsgBox "Nie znaleziono modeli do wydruku.", vbExclamation, "PrintCorrectSize"
        Exit Sub
    End If

    ' Pierwszy przebieg: policz ramki i zbuduj raport.
    summary = "Aktywny DGN: " & df.FullName & vbCrLf & _
              "Folder wyjsciowy: " & outFolder & vbCrLf & vbCrLf
    For i = 1 To n
        Set m = printModels(i - 1)
        m.Activate
        modelSummary = BuildModelSummary(m, totalPages)
        summary = summary & modelSummary & vbCrLf
    Next i
    originalModel.Activate

    If totalPages = 0 Then
        MsgBox "Nie znaleziono stron do wydruku.", vbExclamation, "PrintCorrectSize"
        Exit Sub
    End If

    summary = summary & "Liczba PDF-ow: " & totalPages & vbCrLf & vbCrLf & _
              "Utworzyc te pliki PDF?"
    answer = MsgBox(summary, vbOKCancel + vbInformation, "PrintCorrectSize")
    If answer <> vbOK Then Exit Sub

    ' Jednorazowa konfiguracja drukowania.
    driverArg = PDF_DRIVER
    If InStr(driverArg, " ") > 0 Then driverArg = Chr$(34) & driverArg & Chr$(34)
    CadInputQueue.SendKeyin "PRINT DRIVER " & driverArg
    CadInputQueue.SendKeyin "PRINT DESTINATION PLOTFILE"
    CadInputQueue.SendKeyin "PRINT COLORMODE COLOR"
    CadInputQueue.SendKeyin "PRINT AUTOCENTER ON"
    ' Nie dodawaj wlasnej ramki wydruku MicroStation ani obrysu fence'a.
    CadInputQueue.SendKeyin "PRINT ATTRIBUTES PLOTBORDER OFF"
    CadInputQueue.SendKeyin "PRINT ATTRIBUTES FENCEBOUNDARY OFF"

    LogLine "==== " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ===="
    LogLine "DGN: " & df.FullName
    LogLine "Sterownik: " & PDF_DRIVER

    ' Drugi przebieg: drukuj kazda ramke jako osobny PDF.
    For i = 1 To n
        Set m = printModels(i - 1)
        m.Activate

        If CollectFrames(m, frames, boxes, frameCount) Then
            For j = 0 To frameCount - 1
                GetFramePageInfo m, boxes(j), pi
                If pi.Valid Then
                    pdfPath = MakePagePdfPath(m, pi, j + 1, outFolder)
                    If PrintOneFrame(m, pi, frames(j), pdfPath) Then
                        okCount = okCount + 1
                        LogLine "OK   " & m.Name & " / " & Format$(j + 1, "00") & " | " & _
                                DescribePage(pi) & " | " & pdfPath
                    Else
                        failCount = failCount + 1
                        LogLine "BLAD " & m.Name & " / " & Format$(j + 1, "00") & " | " & pdfPath
                    End If
                Else
                    skipped = skipped + 1
                    LogLine "POMINIETY " & m.Name & " / " & Format$(j + 1, "00")
                End If
            Next j
        Else
            GetPageInfo m, pi
            If pi.Valid Then
                pdfPath = MakePagePdfPath(m, pi, 1, outFolder)
                If PrintOneModel(m, pi, pdfPath) Then
                    okCount = okCount + 1
                    LogLine "OK   " & m.Name & " | " & DescribePage(pi) & " | " & pdfPath
                Else
                    failCount = failCount + 1
                    LogLine "BLAD " & m.Name & " | " & pdfPath
                End If
            Else
                skipped = skipped + 1
                LogLine "POMINIETY " & m.Name
            End If
        End If
    Next i

    ' Zostaw plik w takim stanie, w jakim go zastalismy.
    On Error Resume Next
    ActiveDesignFile.Fence.Undefine
    On Error GoTo 0
    originalModel.Activate

    result = "Gotowe." & vbCrLf & vbCrLf & _
             "Utworzono: " & okCount & vbCrLf & _
             "Bledy:     " & failCount & vbCrLf & _
             "Pominiete: " & skipped & vbCrLf & vbCrLf & _
             "Folder: " & outFolder

    If failCount > 0 Then
        result = result & vbCrLf & vbCrLf & _
                 "Sprawdz log PrintCorrectSize i upewnij sie, ze sterownik wydruku " & _
                 "(" & PDF_DRIVER & ") jest zainstalowany i pozwala edytowac rozmiar papieru."
    End If

    MsgBox result, IIf(failCount > 0, vbExclamation, vbInformation), "PrintCorrectSize"
End Sub


' Pokazuje wykryte rozmiary stron bez drukowania.
Public Sub PreviewCorrectSize()
    m_scaleFactor = 1#
    m_snapToleranceMM = STANDARD_SIZE_TOLERANCE_MM
    m_printAllModels = Not PRINT_ONLY_ACTIVE_MODEL
    PreviewCorrectSizeInternal
End Sub

' Pokazuje wszystkie modele bez drukowania.
Public Sub PreviewAllModels()
    m_scaleFactor = 1#
    m_snapToleranceMM = STANDARD_SIZE_TOLERANCE_MM
    m_printAllModels = True
    PreviewCorrectSizeInternal
End Sub

Private Sub PreviewCorrectSizeInternal()
    Dim df As DesignFile
    Dim models As ModelReferences
    Dim printModels() As ModelReference
    Dim m As ModelReference
    Dim originalModel As ModelReference
    Dim i As Long
    Dim n As Long
    Dim totalPages As Long
    Dim modelSummary As String
    Dim report As String

    If Not Application.HasActiveDesignFile Then
        MsgBox "Najpierw otworz plik DGN.", vbExclamation, "PrintCorrectSize"
        Exit Sub
    End If

    Set df = ActiveDesignFile
    Set models = df.Models
    If models.Count = 0 Then
        MsgBox "Aktywny plik DGN nie ma modeli.", vbExclamation, "PrintCorrectSize"
        Exit Sub
    End If

    Set originalModel = ActiveModelReference
    BuildPrintList models, printModels, n, m_printAllModels

    If n = 0 Then
        MsgBox "Nie znaleziono modeli do wydruku.", vbExclamation, "PrintCorrectSize"
        Exit Sub
    End If

    report = "Aktywny DGN: " & df.FullName & vbCrLf & _
             "Wersja makra: " & MACRO_VERSION & vbCrLf & vbCrLf
    For i = 1 To n
        Set m = printModels(i - 1)
        m.Activate
        modelSummary = BuildModelSummary(m, totalPages)
        report = report & modelSummary & vbCrLf
    Next i
    originalModel.Activate

    report = report & "Liczba PDF-ow: " & totalPages
    MsgBox report, vbInformation, "PrintCorrectSize " & MACRO_VERSION & " - podglad"
End Sub


Private Sub BuildPrintList(ByVal models As ModelReferences, _
                           ByRef result() As ModelReference, ByRef count As Long, _
                           ByVal printAll As Boolean)
    Dim hasSheet As Boolean
    Dim i As Long

    If Not printAll Then
        ReDim result(0 To 0)
        Set result(0) = ActiveModelReference
        count = 1
        Exit Sub
    End If

    hasSheet = False
    For i = 1 To models.Count
        If models(i).Type = msdModelTypeSheet Then
            hasSheet = True
            Exit For
        End If
    Next i

    ReDim result(0 To models.Count - 1)
    count = 0

    For i = 1 To models.Count
        If ShouldPrintModel(models(i), hasSheet) Then
            Set result(count) = models(i)
            count = count + 1
        End If
    Next i

    If count = 0 Then ReDim result(0 To 0)
End Sub

Private Function ShouldPrintModel(ByVal m As ModelReference, ByVal hasSheet As Boolean) As Boolean
    If hasSheet And PRINT_ONLY_SHEETS_IF_PRESENT Then
        ShouldPrintModel = (m.Type = msdModelTypeSheet)
    Else
        ShouldPrintModel = True
    End If
End Function

'==============================================================================
' Wykrywanie rozmiaru strony
'==============================================================================

Private Sub GetPageInfo(ByVal m As ModelReference, ByRef pi As PageInfo)
    Dim sd As SheetDefinition
    Dim b As BBox

    pi.Valid = False
    pi.Source = ""
    pi.Paper = ""
    pi.IsSheet = (m.Type = msdModelTypeSheet)
    pi.Box.Valid = False

    ' 1. Model arkusza (sheet model): definicja arkusza jest nadrzednym
    '    rozmiarem strony.
    If pi.IsSheet Then
        On Error Resume Next
        Err.Clear
        Set sd = m.GetSheetDefinition
        If Err.Number = 0 Then
            If Not sd Is Nothing Then
                If sd.Width > 0# And sd.Height > 0# Then
                    SetPageSize pi, UORsToMM(m, sd.Width), UORsToMM(m, sd.Height), "ARKUSZ"
                End If
            End If
        End If
        On Error GoTo 0
        Err.Clear
        If pi.Valid Then Exit Sub

        ' Model arkusza bez poprawnej definicji trzeba drukowac z fence'a,
        ' tak jak zwykly model rysunkowy.
        pi.IsSheet = False
    End If

    ' 2. Elementy na levelu ramki. To normalna sciezka dla modeli
    '    rysunkowych z ramka na M_RAMKA albo _RAMKA.
    If Len(Trim$(BORDER_LEVEL_HINTS)) > 0 Then
        On Error Resume Next
        Err.Clear
        b = BBoxFromBorderLevels(m)
        If Err.Number = 0 And b.Valid Then
            SetPageSizeFromBBox pi, m, b, "LEVEL RAMKI"
            If pi.Valid Then Exit Sub
        End If
        On Error GoTo 0
        Err.Clear
    End If

    ' 3. Reczne wymuszenie: zaznaczone elementy.
    If USE_SELECTION_AS_PAGE Then
        On Error Resume Next
        Err.Clear
        If m.AnyElementsSelected Then
            b = BBoxFromEnumerator(m.GetSelectedElements)
            If b.Valid Then
                SetPageSizeFromBBox pi, m, b, "ZAZNACZENIE"
                If pi.Valid Then Exit Sub
            End If
        End If
        On Error GoTo 0
        Err.Clear
    End If

    ' 4. Najwiekszy zamkniety element (zwykle obrys arkusza).
    On Error Resume Next
    Err.Clear
    b = BBoxFromLargestClosedElement(m)
    If Err.Number = 0 And b.Valid Then
        SetPageSizeFromBBox pi, m, b, "ZAMKNIETY ELEMENT"
        If pi.Valid Then Exit Sub
    End If
    On Error GoTo 0
    Err.Clear

    ' 5. Rozwiazanie awaryjne: wszystkie elementy graficzne.
    On Error Resume Next
    Err.Clear
    b = BBoxFromAllElements(m)
    If Err.Number = 0 And b.Valid Then
        SetPageSizeFromBBox pi, m, b, "GRANICE"
    End If
    On Error GoTo 0
    Err.Clear
End Sub

Private Function BBoxFromEnumerator(ByVal ee As ElementEnumerator) As BBox
    Dim b As BBox
    Dim el As Element
    Dim r As Range3d

    If ee Is Nothing Then Exit Function

    On Error Resume Next
    Do While ee.MoveNext
        Err.Clear
        Set el = ee.Current
        If Err.Number = 0 Then
            If el.IsGraphical Then
                r = el.Range
                If Err.Number = 0 Then
                    BBoxAdd b, r
                End If
            End If
        End If
        Err.Clear
    Loop
    On Error GoTo 0
    Err.Clear

    BBoxFromEnumerator = b
End Function

Private Function BBoxFromBorderLevels(ByVal m As ModelReference) As BBox
    Const MAX_FRAME_LEVELS As Long = 64

    Dim closedBest As BBox
    Dim bestArea As Double
    Dim area As Double
    Dim ee As ElementEnumerator
    Dim el As Element
    Dim r As Range3d
    Dim levelName As String
    Dim levelNames(0 To 63) As String
    Dim levelBoxes(0 To 63) As BBox
    Dim levelCount As Long
    Dim levelIndex As Long
    Dim i As Long
    Dim isClosed As Boolean
    Dim skipForUnion As Boolean
    Dim bestLevelBox As BBox
    Dim tempBox As BBox

    bestArea = 0#
    levelCount = 0

    On Error Resume Next
    Err.Clear
    Set ee = m.Scan(Nothing)
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    If ee Is Nothing Then Exit Function

    Do While ee.MoveNext
        Err.Clear
        Set el = ee.Current
        If Err.Number = 0 Then
            If el.IsGraphical Then
                levelName = ""
                levelName = el.Level.Name
                If Err.Number = 0 Then
                    If MatchesAny(levelName, BORDER_LEVEL_HINTS) Then
                        r = el.Range
                        If Err.Number = 0 Then
                            levelIndex = -1
                            If levelCount > 0 Then
                                For i = 0 To levelCount - 1
                                    If StrComp(levelNames(i), levelName, vbTextCompare) = 0 Then
                                        levelIndex = i
                                        Exit For
                                    End If
                                Next i
                            End If

                            If levelIndex < 0 Then
                                If levelCount < MAX_FRAME_LEVELS Then
                                    levelIndex = levelCount
                                    levelCount = levelCount + 1
                                    levelNames(levelIndex) = levelName
                                    BBoxInit tempBox
                                    levelBoxes(levelIndex) = tempBox
                                Else
                                    levelIndex = -1
                                End If
                            End If

                            If levelIndex >= 0 Then
                                ' Tekst i wymiary na levelu ramki nie moga
                                ' powiekszac strony.
                                skipForUnion = False
                                If el.IsTextElement Then skipForUnion = True
                                If el.IsTextNodeElement Then skipForUnion = True
                                If el.IsDimensionElement Then skipForUnion = True
                                If Err.Number <> 0 Then
                                    Err.Clear
                                    skipForUnion = False
                                End If

                                If Not skipForUnion Then
                                    tempBox = levelBoxes(levelIndex)
                                    BBoxAdd tempBox, r
                                    levelBoxes(levelIndex) = tempBox
                                End If

                                isClosed = False
                                isClosed = el.IsClosedElement
                                If Err.Number <> 0 Then
                                    Err.Clear
                                    isClosed = False
                                End If

                                If isClosed Then
                                    area = (r.High.X - r.Low.X) * (r.High.Y - r.Low.Y)
                                    If area > bestArea Then
                                        bestArea = area
                                        BBoxInit closedBest
                                        BBoxAdd closedBest, r
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
        Err.Clear
    Loop
    On Error GoTo 0
    Err.Clear

    ' Jesli istnieje zamknieta ramka, wybierz najwieksza z wszystkich leveli
    ' RAMKA. Nie sumuj wielu leveli, bo wtedy strona moze objac kilka ramek.
    If closedBest.Valid Then
        BBoxFromBorderLevels = closedBest
        Exit Function
    End If

    ' Gdy ramki sa z linii, wybierz level z najwieksza suma elementow.
    bestArea = 0#
    If levelCount > 0 Then
        For i = 0 To levelCount - 1
            tempBox = levelBoxes(i)
            If tempBox.Valid Then
                area = BBoxArea(tempBox)
                If area > bestArea Then
                    bestArea = area
                    bestLevelBox = tempBox
                End If
            End If
        Next i
    End If

    BBoxFromBorderLevels = bestLevelBox
End Function

Private Function BBoxArea(ByRef b As BBox) As Double
    If Not b.Valid Then
        BBoxArea = 0#
    Else
        BBoxArea = (b.MaxX - b.MinX) * (b.MaxY - b.MinY)
    End If
End Function

Private Function BBoxFromLargestClosedElement(ByVal m As ModelReference) As BBox
    Dim best As BBox
    Dim bestArea As Double
    Dim ee As ElementEnumerator
    Dim el As Element
    Dim r As Range3d
    Dim area As Double
    Dim isClosed As Boolean

    bestArea = 0#
    On Error Resume Next
    Err.Clear
    Set ee = m.Scan(Nothing)
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    If ee Is Nothing Then Exit Function

    Do While ee.MoveNext
        Err.Clear
        Set el = ee.Current
        If Err.Number = 0 Then
            If el.IsGraphical Then
                isClosed = False
                isClosed = el.IsClosedElement
                If Err.Number <> 0 Then
                    Err.Clear
                    isClosed = False
                End If
                If isClosed Then
                    r = el.Range
                    If Err.Number = 0 Then
                        area = (r.High.X - r.Low.X) * (r.High.Y - r.Low.Y)
                        If area > bestArea Then
                            bestArea = area
                            BBoxInit best
                            BBoxAdd best, r
                        End If
                    End If
                End If
            End If
        End If
        Err.Clear
    Loop
    On Error GoTo 0
    Err.Clear

    BBoxFromLargestClosedElement = best
End Function

Private Function BBoxFromAllElements(ByVal m As ModelReference) As BBox
    Dim b As BBox
    Dim ee As ElementEnumerator
    Dim el As Element
    Dim r As Range3d

    On Error Resume Next
    Err.Clear
    Set ee = m.Scan(Nothing)
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    If ee Is Nothing Then Exit Function

    Do While ee.MoveNext
        Err.Clear
        Set el = ee.Current
        If Err.Number = 0 Then
            If el.IsGraphical Then
                r = el.Range
                If Err.Number = 0 Then
                    BBoxAdd b, r
                End If
            End If
        End If
        Err.Clear
    Loop
    On Error GoTo 0
    Err.Clear

    BBoxFromAllElements = b
End Function

Private Sub BBoxInit(ByRef b As BBox)
    b.Valid = False
    b.MinX = 0#
    b.MinY = 0#
    b.MaxX = 0#
    b.MaxY = 0#
End Sub

Private Sub BBoxAdd(ByRef b As BBox, ByRef r As Range3d)
    ' Ignoruj puste lub niepoprawne zakresy.
    If r.High.X < r.Low.X Then Exit Sub
    If r.High.Y < r.Low.Y Then Exit Sub

    If Not b.Valid Then
        b.MinX = r.Low.X
        b.MinY = r.Low.Y
        b.MaxX = r.High.X
        b.MaxY = r.High.Y
        b.Valid = True
    Else
        If r.Low.X < b.MinX Then b.MinX = r.Low.X
        If r.Low.Y < b.MinY Then b.MinY = r.Low.Y
        If r.High.X > b.MaxX Then b.MaxX = r.High.X
        If r.High.Y > b.MaxY Then b.MaxY = r.High.Y
    End If
End Sub

Private Function IsSanePage(ByVal wMM As Double, ByVal hMM As Double) As Boolean
    IsSanePage = False
    If wMM < MIN_PAGE_MM Or hMM < MIN_PAGE_MM Then Exit Function
    If wMM > MAX_PAGE_MM Or hMM > MAX_PAGE_MM Then Exit Function
    IsSanePage = True
End Function

Private Function UnitFactorToMM(ByRef mu As MeasurementUnit) As Double
    If mu.UnitsPerBaseNumerator = 0# Then
        UnitFactorToMM = 0#
    Else
        UnitFactorToMM = mu.UnitsPerBaseDenominator / _
                         mu.UnitsPerBaseNumerator * 1000#
    End If
End Function

Private Function MasterUnitsToMM(ByVal m As ModelReference, ByVal masterUnits As Double) As Double
    MasterUnitsToMM = masterUnits * UnitFactorToMM(m.MasterUnit)
End Function

Private Sub BBoxSizeAtScaleMM(ByVal m As ModelReference, ByRef b As BBox, _
                              ByVal scaleToMaster As Double, _
                              ByRef wMM As Double, ByRef hMM As Double)
    wMM = MasterUnitsToMM(m, (b.MaxX - b.MinX) * scaleToMaster)
    hMM = MasterUnitsToMM(m, (b.MaxY - b.MinY) * scaleToMaster)
End Sub

Private Function IsStandardPageSize(ByVal wMM As Double, ByVal hMM As Double) As Boolean
    Dim names() As String
    Dim i As Long
    Dim sw As Double
    Dim sh As Double

    IsStandardPageSize = False
    names = Split("A0,A1,A2,A3,A4,A5,A6,B0,B1,B2,B3,B4,B5,B6", ",")

    For i = LBound(names) To UBound(names)
        sw = 0#: sh = 0#
        If PaperDimensions(CStr(names(i)), sw, sh) Then
            If Abs(wMM - sw) <= STANDARD_SIZE_TOLERANCE_MM And _
               Abs(hMM - sh) <= STANDARD_SIZE_TOLERANCE_MM Then
                IsStandardPageSize = True
                Exit Function
            End If
            If Abs(wMM - sh) <= STANDARD_SIZE_TOLERANCE_MM And _
               Abs(hMM - sw) <= STANDARD_SIZE_TOLERANCE_MM Then
                IsStandardPageSize = True
                Exit Function
            End If
        End If
    Next i
End Function

' Element.Range w V8i bywa podawany w jednostkach master, a w czesci
' wersji w UOR. Wybieramy interpretacje, ktora daje sensowny rozmiar strony.
Private Function BBoxScaleToMaster(ByVal m As ModelReference, ByRef b As BBox) As Double
    Dim masterFactor As Double
    Dim storageFactor As Double
    Dim subFactor As Double
    Dim scaleToMaster As Double
    Dim ratios(0 To 2) As Double
    Dim fallbackScale As Double
    Dim fallbackArea As Double
    Dim area As Double
    Dim foundFallback As Boolean
    Dim i As Long
    Dim wMM As Double
    Dim hMM As Double

    BBoxScaleToMaster = 1#
    If Not b.Valid Then Exit Function

    masterFactor = UnitFactorToMM(m.MasterUnit)
    If masterFactor = 0# Then Exit Function

    ' 1. Range jest juz w jednostkach master.
    BBoxSizeAtScaleMM m, b, 1#, wMM, hMM
    If IsSanePage(wMM, hMM) Then Exit Function

    ' 2. Range jest w UOR, a UORsPerMasterUnit jest poprawne.
    If m.UORsPerMasterUnit > 1# Then
        scaleToMaster = 1# / m.UORsPerMasterUnit
        BBoxSizeAtScaleMM m, b, scaleToMaster, wMM, hMM
        If IsSanePage(wMM, hMM) Then
            BBoxScaleToMaster = scaleToMaster
            Exit Function
        End If
    End If

    ' 3. Range jest w UOR, ale UORsPerMasterUnit jest bledne lub rowne 1.
    '    Sprobuj przejsc przez jednostke podrzedna.
    subFactor = UnitFactorToMM(m.SubUnit)
    If m.UORsPerSubUnit > 1# And subFactor > 0# Then
        scaleToMaster = (1# / m.UORsPerSubUnit) * (subFactor / masterFactor)
        BBoxSizeAtScaleMM m, b, scaleToMaster, wMM, hMM
        If IsSanePage(wMM, hMM) Then
            BBoxScaleToMaster = scaleToMaster
            Exit Function
        End If
    End If

    ' 4. Range jest w UOR, a UORsPerMasterUnit jest bledne lub rowne 1.
    '    Wtedy przeliczamy przez jednostke przechowywania (storage unit).
    storageFactor = UnitFactorToMM(m.StorageUnit)
    If m.UORsPerStorageUnit > 1# And storageFactor > 0# Then
        scaleToMaster = (1# / m.UORsPerStorageUnit) * _
                        (storageFactor / masterFactor)
        BBoxSizeAtScaleMM m, b, scaleToMaster, wMM, hMM
        If IsSanePage(wMM, hMM) Then
            BBoxScaleToMaster = scaleToMaster
            Exit Function
        End If
    End If

    ' 5. Range jest w jednostkach storage.
    If storageFactor > 0# Then
        scaleToMaster = storageFactor / masterFactor
        BBoxSizeAtScaleMM m, b, scaleToMaster, wMM, hMM
        If IsSanePage(wMM, hMM) Then
            BBoxScaleToMaster = scaleToMaster
            Exit Function
        End If
    End If

    ' 6. Awaryjnie: typowe gestosci UOR, gdy metadane jednostek sa bledne.
    '    Najpierw preferujemy rozmiar standardowy, potem najmniejszy sensowny.
    ratios(0) = 1# / 1000#
    ratios(1) = 1# / 10000#
    ratios(2) = 1# / 100#

    foundFallback = False
    fallbackArea = 0#
    For i = 0 To 2
        BBoxSizeAtScaleMM m, b, ratios(i), wMM, hMM
        If IsSanePage(wMM, hMM) Then
            If IsStandardPageSize(wMM, hMM) Then
                BBoxScaleToMaster = ratios(i)
                Exit Function
            End If

            area = wMM * hMM
            If Not foundFallback Or area < fallbackArea Then
                foundFallback = True
                fallbackArea = area
                fallbackScale = ratios(i)
            End If
        End If
    Next i

    If foundFallback Then BBoxScaleToMaster = fallbackScale
End Function

Private Sub BBoxSizeMM(ByVal m As ModelReference, ByRef b As BBox, _
                       ByRef wMM As Double, ByRef hMM As Double)
    Dim scaleToMaster As Double

    scaleToMaster = BBoxScaleToMaster(m, b)
    BBoxSizeAtScaleMM m, b, scaleToMaster, wMM, hMM
End Sub

Private Sub SetPageSizeFromBBox(ByRef pi As PageInfo, ByVal m As ModelReference, _
                                ByRef b As BBox, ByVal source As String)
    Dim wMM As Double
    Dim hMM As Double

    BBoxSizeMM m, b, wMM, hMM
    SetPageSize pi, wMM, hMM, source
    pi.Box = b
End Sub

Private Sub SetPageSize(ByRef pi As PageInfo, ByVal wMM As Double, ByVal hMM As Double, _
                        ByVal source As String)
    Dim stdW As Double
    Dim stdH As Double
    Dim paperName As String

    If m_scaleFactor <= 0# Then m_scaleFactor = 1#
    wMM = wMM * m_scaleFactor
    hMM = hMM * m_scaleFactor

    pi.MeasuredWidthMM = wMM
    pi.MeasuredHeightMM = hMM
    pi.WidthMM = wMM
    pi.HeightMM = hMM
    pi.Source = source
    pi.Paper = "WLASNY"

    If SnapToStandard(wMM, hMM, stdW, stdH, paperName) Then
        pi.WidthMM = stdW
        pi.HeightMM = stdH
        pi.Paper = paperName
    End If

    pi.Valid = IsSanePage(pi.WidthMM, pi.HeightMM)
End Sub

' Zwraca True, gdy zmierzona strona miesci sie w tolerancji jednego z
' rozmiarow z STANDARD_SIZES_TO_SNAP. Zwrocona szerokosc/wysokosc zachowuje
' orientacje zmierzonej strony.
Private Function SnapToStandard(ByVal wMM As Double, ByVal hMM As Double, _
                                ByRef outW As Double, ByRef outH As Double, _
                                ByRef paperName As String) As Boolean
    Dim names() As String
    Dim i As Long
    Dim stdW As Double
    Dim stdH As Double
    Dim measuredShort As Double
    Dim measuredLong As Double
    Dim standardShort As Double
    Dim standardLong As Double
    Dim candidate As String
    Dim tol As Double

    SnapToStandard = False
    paperName = "WLASNY"

    If Len(Trim$(STANDARD_SIZES_TO_SNAP)) = 0 Then Exit Function

    tol = STANDARD_SIZE_TOLERANCE_MM
    If m_snapToleranceMM > 0# Then tol = m_snapToleranceMM

    measuredShort = wMM
    measuredLong = hMM
    If measuredShort > measuredLong Then
        measuredShort = hMM
        measuredLong = wMM
    End If

    names = Split(STANDARD_SIZES_TO_SNAP, ",")
    For i = LBound(names) To UBound(names)
        candidate = Trim$(CStr(names(i)))
        If Len(candidate) > 0 Then
            If PaperDimensions(candidate, stdW, stdH) Then
                standardShort = stdW
                standardLong = stdH
                If standardShort > standardLong Then
                    standardShort = stdH
                    standardLong = stdW
                End If

                If Abs(measuredShort - standardShort) <= tol And _
                   Abs(measuredLong - standardLong) <= tol Then

                    If wMM > hMM Then
                        outW = standardLong
                        outH = standardShort
                    Else
                        outW = standardShort
                        outH = standardLong
                    End If

                    paperName = UCase$(candidate)
                    SnapToStandard = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

' Rozmiary ISO A i B w milimetrach, orientacja pionowa.
Private Function PaperDimensions(ByVal paperName As String, _
                                 ByRef wMM As Double, ByRef hMM As Double) As Boolean
    PaperDimensions = True

    Select Case UCase$(Trim$(paperName))
        Case "A0"
            wMM = 841#
            hMM = 1189#
        Case "A1"
            wMM = 594#
            hMM = 841#
        Case "A2"
            wMM = 420#
            hMM = 594#
        Case "A3"
            wMM = 297#
            hMM = 420#
        Case "A4"
            wMM = 210#
            hMM = 297#
        Case "A5"
            wMM = 148#
            hMM = 210#
        Case "A6"
            wMM = 105#
            hMM = 148#
        Case "B0"
            wMM = 1000#
            hMM = 1414#
        Case "B1"
            wMM = 707#
            hMM = 1000#
        Case "B2"
            wMM = 500#
            hMM = 707#
        Case "B3"
            wMM = 353#
            hMM = 500#
        Case "B4"
            wMM = 250#
            hMM = 353#
        Case "B5"
            wMM = 176#
            hMM = 250#
        Case "B6"
            wMM = 125#
            hMM = 176#
        Case Else
            PaperDimensions = False
    End Select
End Function

Private Function UORsToMM(ByVal m As ModelReference, ByVal uors As Double) As Double
    Dim mu As MeasurementUnit
    Dim masterUnits As Double
    Dim metres As Double

    If m.UORsPerMasterUnit = 0# Then
        UORsToMM = 0#
        Exit Function
    End If

    mu = m.MasterUnit
    masterUnits = uors / m.UORsPerMasterUnit

    If mu.UnitsPerBaseNumerator = 0# Then
        UORsToMM = 0#
        Exit Function
    End If

    metres = masterUnits * mu.UnitsPerBaseDenominator / mu.UnitsPerBaseNumerator
    UORsToMM = metres * 1000#
End Function

'==============================================================================
' Drukowanie
'==============================================================================

Private Function DescribePage(ByRef pi As PageInfo) As String
    Dim s As String

    If Not pi.Valid Then
        DescribePage = "POMINIETY (" & _
                       Format$(pi.MeasuredWidthMM, "0.0") & " x " & _
                       Format$(pi.MeasuredHeightMM, "0.0") & _
                       " mm, poza zakresem " & _
                       Format$(MIN_PAGE_MM, "0") & "-" & _
                       Format$(MAX_PAGE_MM, "0") & " mm)"
        Exit Function
    End If

    s = Format$(pi.WidthMM, "0.0") & " x " & Format$(pi.HeightMM, "0.0") & _
        " mm [" & pi.Source & "]"
    If m_scaleFactor <> 1# Then
        s = s & " [x" & Format$(m_scaleFactor, "0.000") & "]"
    End If
    If pi.Paper <> "WLASNY" Then
        s = s & "  ->  " & pi.Paper & " (zmierzono " & _
            Format$(pi.MeasuredWidthMM, "0.0") & " x " & _
            Format$(pi.MeasuredHeightMM, "0.0") & " mm)"
    End If

    DescribePage = s
End Function

Private Sub GetFramePageInfo(ByVal m As ModelReference, ByRef b As BBox, ByRef pi As PageInfo)
    SetPageSizeFromBBox pi, m, b, "LEVEL RAMKI"
End Sub

Private Function UnitSummary(ByVal m As ModelReference) As String
    Dim s As String

    On Error Resume Next
    s = "MU=" & m.MasterUnit.Label & _
        ", ST=" & m.StorageUnit.Label & _
        ", UOR/MU=" & Format$(m.UORsPerMasterUnit, "0") & _
        ", UOR/ST=" & Format$(m.UORsPerStorageUnit, "0")
    On Error GoTo 0
    Err.Clear

    If Len(s) = 0 Then s = "jednostki: brak danych"
    UnitSummary = s
End Function

Private Function BuildModelSummary(ByVal m As ModelReference, ByRef pageCount As Long) As String
    Dim frames() As Element
    Dim boxes() As BBox
    Dim frameCount As Long
    Dim pi As PageInfo
    Dim i As Long
    Dim s As String

    s = m.Name & " [" & UnitSummary(m) & "]:" & vbCrLf

    If CollectFrames(m, frames, boxes, frameCount) Then
        For i = 0 To frameCount - 1
            GetFramePageInfo m, boxes(i), pi
            If pi.Valid Then pageCount = pageCount + 1
            s = s & "  " & Format$(i + 1, "00") & ". " & DescribePage(pi) & vbCrLf
        Next i
    Else
        GetPageInfo m, pi
        If pi.Valid Then pageCount = pageCount + 1
        s = s & "  01. " & DescribePage(pi) & vbCrLf
    End If

    BuildModelSummary = s
End Function

' Zbiera zamkniete ramki z leveli RAMKA. Kazda ramka to osobna strona/PDF.
Private Function CollectFrames(ByVal m As ModelReference, _
                               ByRef frames() As Element, ByRef boxes() As BBox, _
                               ByRef count As Long) As Boolean
    Const MAX_FRAMES As Long = 256

    Dim rawEls(0 To 255) As Element
    Dim rawBoxes(0 To 255) As BBox
    Dim keep(0 To 255) As Boolean
    Dim total As Long
    Dim finalCount As Long
    Dim i As Long
    Dim j As Long
    Dim ee As ElementEnumerator
    Dim el As Element
    Dim r As Range3d
    Dim levelName As String
    Dim isFrame As Boolean
    Dim tmpEl As Element
    Dim tmpBox As BBox

    count = 0
    ReDim frames(0 To 255)
    ReDim boxes(0 To 255)

    On Error Resume Next
    Err.Clear
    Set ee = m.Scan(Nothing)
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    If ee Is Nothing Then Exit Function

    Do While ee.MoveNext
        Err.Clear
        Set el = ee.Current
        If Err.Number = 0 Then
            If el.IsGraphical Then
                levelName = ""
                levelName = el.Level.Name
                If Err.Number = 0 Then
                    If MatchesAny(levelName, BORDER_LEVEL_HINTS) Then
                        isFrame = False
                        isFrame = el.IsClosedElement
                        If Err.Number <> 0 Then
                            Err.Clear
                            isFrame = False
                        End If
                        If Not isFrame Then
                            isFrame = el.IsCellElement
                            If Err.Number <> 0 Then
                                Err.Clear
                                isFrame = False
                            End If
                        End If
                        If Not isFrame Then
                            isFrame = el.IsSharedCellElement
                            If Err.Number <> 0 Then
                                Err.Clear
                                isFrame = False
                            End If
                        End If

                        If isFrame Then
                            r = el.Range
                            If Err.Number = 0 Then
                                If total < MAX_FRAMES Then
                                    BBoxInit rawBoxes(total)
                                    BBoxAdd rawBoxes(total), r
                                    If rawBoxes(total).Valid Then
                                        Set rawEls(total) = el
                                        total = total + 1
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
        Err.Clear
    Loop
    On Error GoTo 0
    Err.Clear

    If total = 0 Then Exit Function

    For i = 0 To total - 1
        keep(i) = True
    Next i

    ' Odrzucamy tylko dokladne duplikaty. Kazda inna zamknieta ramka to
    ' osobny arkusz, nawet jesli lezy blisko innej.
    For i = 0 To total - 1
        For j = 0 To total - 1
            If i <> j Then
                If j < i Then
                    If BBoxNearlyEqual(rawBoxes(j), rawBoxes(i)) Then keep(i) = False
                End If
            End If
        Next j
    Next i

    finalCount = 0
    For i = 0 To total - 1
        If keep(i) Then
            Set frames(finalCount) = rawEls(i)
            boxes(finalCount) = rawBoxes(i)
            finalCount = finalCount + 1
        End If
    Next i

    ' Kolejnosc: od gory do dolu, potem od lewej do prawej.
    If finalCount > 1 Then
        For i = 0 To finalCount - 2
            For j = i + 1 To finalCount - 1
                If FrameBefore(boxes(j), boxes(i)) Then
                    Set tmpEl = frames(i)
                    Set frames(i) = frames(j)
                    Set frames(j) = tmpEl

                    tmpBox = boxes(i)
                    boxes(i) = boxes(j)
                    boxes(j) = tmpBox
                End If
            Next j
        Next i
    End If

    count = finalCount
    CollectFrames = (count > 0)
End Function

Private Function FrameBefore(ByRef a As BBox, ByRef b As BBox) As Boolean
    FrameBefore = False
    If Not a.Valid Or Not b.Valid Then Exit Function

    If a.MaxY > b.MaxY Then
        FrameBefore = True
    ElseIf a.MaxY = b.MaxY And a.MinX < b.MinX Then
        FrameBefore = True
    End If
End Function

Private Function BBoxNearlyEqual(ByRef a As BBox, ByRef b As BBox) As Boolean
    Dim tol As Double

    BBoxNearlyEqual = False
    If Not a.Valid Or Not b.Valid Then Exit Function

    tol = 0.001 * ((a.MaxX - a.MinX) + (a.MaxY - a.MinY))
    If tol < 1# Then tol = 1#

    If Abs(a.MinX - b.MinX) > tol Then Exit Function
    If Abs(a.MaxX - b.MaxX) > tol Then Exit Function
    If Abs(a.MinY - b.MinY) > tol Then Exit Function
    If Abs(a.MaxY - b.MaxY) > tol Then Exit Function
    BBoxNearlyEqual = True
End Function

Private Function PageSizeToken(ByRef pi As PageInfo) As String
    If Not pi.Valid Then
        PageSizeToken = "POMINIETY"
        Exit Function
    End If

    If Len(pi.Paper) > 0 And pi.Paper <> "WLASNY" Then
        PageSizeToken = SanitizeFileName(pi.Paper)
    Else
        ' Wymiar niestandardowy: szerokosc x wysokosc w mm, bez ulamkow.
        PageSizeToken = Format$(pi.WidthMM, "0") & "x" & _
                        Format$(pi.HeightMM, "0")
    End If
End Function

' Nazwa pliku: <numer>_<model>_<rozmiar>.pdf
' np. 01_Model_A3.pdf albo 02_Model_297x550.pdf
Private Function MakePagePdfPath(ByVal m As ModelReference, ByRef pi As PageInfo, _
                                 ByVal pageNumber As Long, _
                                 ByVal outFolder As String) As String
    Dim baseName As String

    baseName = Format$(pageNumber, "00") & "_" & _
               SanitizeFileName(m.Name) & "_" & PageSizeToken(pi)

    MakePagePdfPath = m_fso.BuildPath(outFolder, baseName & ".pdf")
End Function

Private Function PrintOneFrame(ByVal m As ModelReference, ByRef pi As PageInfo, _
                               ByVal frameEl As Element, ByVal pdfPath As String) As Boolean
    Dim pageBox As BBox

    PrintOneFrame = False
    On Error GoTo errHandler

    pageBox = pi.Box
    If Not DefineFenceForFrame(m, frameEl, pageBox) Then
        LogLine "  nie mozna zdefiniowac fence'a dla ramki " & m.Name
        Exit Function
    End If
    CadInputQueue.SendKeyin "PRINT BOUNDARY FENCE"

    SendPageSetup pi
    PrintOneFrame = ExecutePdf(pdfPath)
    Exit Function

errHandler:
    LogLine "  blad " & Err.Number & ": " & Err.Description
    PrintOneFrame = False
End Function

Private Function DefineFenceForFrame(ByVal m As ModelReference, ByVal frameEl As Element, _
                                     ByRef b As BBox) As Boolean
    Dim fence As Fence
    Dim v As View

    DefineFenceForFrame = False
    If frameEl Is Nothing Then
        DefineFenceForFrame = DefineFenceForPage(m, b)
        Exit Function
    End If

    On Error Resume Next
    Set fence = ActiveDesignFile.Fence
    fence.Undefine
    Err.Clear

    ' Najpierw widok, w ktorym uzytkownik ostatnio pracowal. Niektore
    ' wersje V8i nie pozwalaja zdefiniowac fence'a z zamknietego widoku.
    Set v = Nothing
    Set v = CommandState.LastView
    If v Is Nothing Then Set v = ActiveDesignFile.Views(1)
    If v Is Nothing Then
        Err.Clear
        On Error GoTo 0
        DefineFenceForFrame = DefineFenceForPage(m, b)
        Exit Function
    End If

    fence.DefineFromElement v, frameEl
    If Err.Number = 0 Then
        DefineFenceForFrame = True
        Exit Function
    End If

    Err.Clear
    On Error GoTo 0
    DefineFenceForFrame = DefineFenceForPage(m, b)
End Function

Private Sub SendPageSetup(ByRef pi As PageInfo)
    Dim shortMM As Double
    Dim longMM As Double
    Dim orientation As String

    shortMM = pi.WidthMM
    longMM = pi.HeightMM
    If shortMM > longMM Then
        shortMM = pi.HeightMM
        longMM = pi.WidthMM
    End If

    If pi.WidthMM > pi.HeightMM Then
        orientation = "LANDSCAPE"
    Else
        orientation = "PORTRAIT"
    End If

    CadInputQueue.SendKeyin "PRINT UNITS MM"
    CadInputQueue.SendKeyin "PRINT ORIENTATION PORTRAIT"
    CadInputQueue.SendKeyin "PRINT XFORM " & KeyinNumber(shortMM) & " MM"
    CadInputQueue.SendKeyin "PRINT YFORM " & KeyinNumber(longMM) & " MM"
    CadInputQueue.SendKeyin "PRINT ORIENTATION " & orientation
    CadInputQueue.SendKeyin "PRINT AUTOCENTER ON"
    CadInputQueue.SendKeyin "PRINT MAXIMIZE"
End Sub

Private Function ExecutePdf(ByVal pdfPath As String) As Boolean
    Dim keyinPath As String

    ExecutePdf = False
    On Error Resume Next
    If m_fso.FileExists(pdfPath) Then m_fso.DeleteFile pdfPath, True
    On Error GoTo 0
    Err.Clear
    If m_fso.FileExists(pdfPath) Then
        LogLine "  nie mozna usunac starego PDF-a: " & pdfPath
        Exit Function
    End If

    keyinPath = MakeKeyinPath(pdfPath)
    CadInputQueue.SendKeyin "PRINT EXECUTE " & keyinPath
    ExecutePdf = WaitForPdf(pdfPath, PDF_TIMEOUT_SEC)
End Function

Private Function PrintOneModel(ByVal m As ModelReference, ByRef pi As PageInfo, _
                               ByVal pdfPath As String) As Boolean
    Dim pageBox As BBox

    PrintOneModel = False
    On Error GoTo errHandler

    ' Najpierw wybierz obszar druku. Dla modelu arkusza powoduje to rowniez
    ' uzycie obrysu arkusza przez MicroStation.
    If pi.IsSheet Then
        CadInputQueue.SendKeyin "PRINT BOUNDARY SHEET"
    Else
        pageBox = pi.Box
        If Not DefineFenceForPage(m, pageBox) Then
            LogLine "  nie mozna zdefiniowac fence'a dla " & m.Name
            Exit Function
        End If
        CadInputQueue.SendKeyin "PRINT BOUNDARY FENCE"
    End If

    SendPageSetup pi
    PrintOneModel = ExecutePdf(pdfPath)
    Exit Function

errHandler:
    LogLine "  blad " & Err.Number & ": " & Err.Description
    PrintOneModel = False
End Function

Private Function DefineFenceForPage(ByVal m As ModelReference, ByRef b As BBox) As Boolean
    Dim fence As Fence
    Dim pts(0 To 3) As Point3d
    Dim scaleToMaster As Double

    DefineFenceForPage = False
    If Not b.Valid Then Exit Function

    scaleToMaster = BBoxScaleToMaster(m, b)

    pts(0).X = b.MinX * scaleToMaster
    pts(0).Y = b.MinY * scaleToMaster
    pts(0).Z = 0#

    pts(1).X = b.MaxX * scaleToMaster
    pts(1).Y = b.MinY * scaleToMaster
    pts(1).Z = 0#

    pts(2).X = b.MaxX * scaleToMaster
    pts(2).Y = b.MaxY * scaleToMaster
    pts(2).Z = 0#

    pts(3).X = b.MinX * scaleToMaster
    pts(3).Y = b.MaxY * scaleToMaster
    pts(3).Z = 0#

    On Error Resume Next
    Set fence = ActiveDesignFile.Fence
    fence.Undefine
    Err.Clear
    fence.DefineFromModelPoints 1, pts
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0

    DefineFenceForPage = True
End Function

Private Function IsPdfFile(ByVal path As String) As Boolean
    Dim f As Integer
    Dim sig As String

    IsPdfFile = False
    f = 0

    On Error GoTo cleanUp
    f = FreeFile
    Open path For Binary Access Read As #f
    sig = Input$(5, #f)
    Close #f
    f = 0
    IsPdfFile = (sig = "%PDF-")
    Exit Function

cleanUp:
    If f <> 0 Then Close #f
    Err.Clear
End Function

Private Function WaitForPdf(ByVal path As String, ByVal timeoutSec As Long) As Boolean
    Dim started As Double
    Dim lastSize As Double
    Dim stableCount As Long
    Dim sizeNow As Double

    WaitForPdf = False
    started = Timer
    lastSize = -1#
    stableCount = 0

    Do
        DoEvents

        If m_fso.FileExists(path) Then
            On Error Resume Next
            Err.Clear
            sizeNow = m_fso.GetFile(path).Size
            On Error GoTo 0
            Err.Clear

            If sizeNow > 0# Then
                If sizeNow = lastSize Then
                    stableCount = stableCount + 1
                Else
                    stableCount = 0
                    lastSize = sizeNow
                End If

                ' Rozmiar pliku bez zmian przez ~0,6 s -> plik jest gotowy.
                If stableCount >= 3 Then
                    If IsPdfFile(path) Then
                        WaitForPdf = True
                    Else
                        LogLine "  plik nie ma naglowka PDF: " & path
                    End If
                    Exit Function
                End If
            End If
        End If

        If ElapsedSeconds(started) > timeoutSec Then Exit Function
        Pause 0.2
    Loop
End Function

Private Sub Pause(ByVal seconds As Double)
    Dim started As Double
    started = Timer
    Do While ElapsedSeconds(started) < seconds
        DoEvents
    Loop
End Sub

Private Function ElapsedSeconds(ByVal started As Double) As Double
    Dim nowValue As Double
    nowValue = Timer
    If nowValue >= started Then
        ElapsedSeconds = nowValue - started
    Else
        ' Przejscie przez polnoc.
        ElapsedSeconds = (86400# - started) + nowValue
    End If
End Function

'==============================================================================
' Pliki, nazwy i drobne funkcje pomocnicze
'==============================================================================

Private Function PrintDriverExists(ByVal driverName As String) As Boolean
    Dim paths As String
    Dim parts As Variant
    Dim i As Long
    Dim folder As String

    PrintDriverExists = False
    If Len(Trim$(driverName)) = 0 Then Exit Function

    ' Pozwol, zeby PDF_DRIVER byl pelna sciezka albo sama nazwa pliku.
    If m_fso.FileExists(driverName) Then
        PrintDriverExists = True
        Exit Function
    End If

    On Error Resume Next
    If Not ActiveWorkspace.IsConfigurationVariableDefined("MS_PLTCFG_PATH") Then
        Err.Clear
        Exit Function
    End If
    paths = ActiveWorkspace.ConfigurationVariableValue("MS_PLTCFG_PATH")
    On Error GoTo 0
    Err.Clear

    parts = Split(paths, ";")
    For i = LBound(parts) To UBound(parts)
        folder = Trim$(CStr(parts(i)))
        If Len(folder) > 0 Then
            If m_fso.FileExists(m_fso.BuildPath(folder, driverName)) Then
                PrintDriverExists = True
                Exit Function
            End If
        End If
    Next i
End Function

Private Function GetOutputFolder(ByVal df As DesignFile) As String
    Dim dgnFolder As String
    Dim outFolder As String

    dgnFolder = m_fso.GetParentFolderName(df.FullName)
    If Len(OUTPUT_SUBFOLDER) = 0 Then
        outFolder = dgnFolder
    Else
        outFolder = m_fso.BuildPath(dgnFolder, OUTPUT_SUBFOLDER)
    End If

    GetOutputFolder = outFolder
End Function

Private Function EnsureFolder(ByVal folder As String) As Boolean
    EnsureFolder = False
    On Error Resume Next
    If m_fso.FolderExists(folder) Then
        EnsureFolder = True
    Else
        m_fso.CreateFolder folder
        EnsureFolder = m_fso.FolderExists(folder)
    End If
    On Error GoTo 0
End Function

' Zwraca sciezke odpowiednia dla parsera key-inow. Krotka sciezka folderu
' usuwa spacje z nazw katalogow; nazwa pliku jest juz oczyszczona przez
' SanitizeFileName. Jesli gdzies zostanie spacja, sciezka jest ujeta w cudzyslow.
Private Function MakeKeyinPath(ByVal path As String) As String
    Dim folder As String
    Dim fileName As String
    Dim shortFolder As String

    folder = m_fso.GetParentFolderName(path)
    fileName = m_fso.GetFileName(path)

    On Error Resume Next
    shortFolder = m_fso.GetFolder(folder).ShortPath
    On Error GoTo 0
    Err.Clear
    If Len(shortFolder) = 0 Then shortFolder = folder

    MakeKeyinPath = m_fso.BuildPath(shortFolder, fileName)

    If InStr(MakeKeyinPath, " ") > 0 Then
        MakeKeyinPath = Chr$(34) & MakeKeyinPath & Chr$(34)
    End If
End Function

Private Function SanitizeFileName(ByVal s As String) As String
    Dim badChars As Variant
    Dim i As Long
    Dim result As String

    badChars = Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|", " ", ";")
    result = Trim$(s)
    If Len(result) = 0 Then
        SanitizeFileName = "model"
        Exit Function
    End If

    For i = LBound(badChars) To UBound(badChars)
        result = Replace(result, CStr(badChars(i)), "_")
    Next i

    ' Nazwy plikow dla key-inow zapisujemy bez polskich znakow. ChrW zachowuje
    ' plik zrodlowy w ASCII, a wynik jest bezpieczny dla parsera V8i.
    result = Replace(result, ChrW(&H105), "a")   ' a z ogonkiem
    result = Replace(result, ChrW(&H104), "A")
    result = Replace(result, ChrW(&H107), "c")   ' c z kreska
    result = Replace(result, ChrW(&H106), "C")
    result = Replace(result, ChrW(&H119), "e")   ' e z ogonkiem
    result = Replace(result, ChrW(&H118), "E")
    result = Replace(result, ChrW(&H142), "l")   ' l z kreska
    result = Replace(result, ChrW(&H141), "L")
    result = Replace(result, ChrW(&H144), "n")   ' n z kreska
    result = Replace(result, ChrW(&H143), "N")
    result = Replace(result, ChrW(&HF3), "o")    ' o z kreska
    result = Replace(result, ChrW(&HD3), "O")
    result = Replace(result, ChrW(&H15B), "s")   ' s z kreska
    result = Replace(result, ChrW(&H15A), "S")
    result = Replace(result, ChrW(&H17A), "z")   ' z z kreska
    result = Replace(result, ChrW(&H179), "Z")
    result = Replace(result, ChrW(&H17C), "z")   ' z z kropka
    result = Replace(result, ChrW(&H17B), "Z")

    result = Trim$(result)

    ' Windows nie akceptuje nazw zakonczonych kropka.
    Do While Len(result) > 0
        If Right$(result, 1) = "." Then
            result = Left$(result, Len(result) - 1)
        Else
            Exit Do
        End If
    Loop

    If Len(result) = 0 Then result = "model"
    If IsReservedFileName(result) Then result = "_" & result
    If Len(result) > 120 Then result = Left$(result, 120)
    SanitizeFileName = result
End Function

Private Function IsReservedFileName(ByVal name As String) As Boolean
    Dim reserved As Variant
    Dim baseName As String
    Dim i As Long

    reserved = Array("CON", "PRN", "AUX", "NUL", _
                     "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", _
                     "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9")

    baseName = UCase$(name)
    If InStr(baseName, ".") > 0 Then
        baseName = Left$(baseName, InStr(baseName, ".") - 1)
    End If

    For i = LBound(reserved) To UBound(reserved)
        If baseName = CStr(reserved(i)) Then
            IsReservedFileName = True
            Exit Function
        End If
    Next i

    IsReservedFileName = False
End Function

Private Function KeyinNumber(ByVal value As Double) As String
    Dim s As String
    s = Format$(value, "0.000")
    s = Replace(s, ",", ".")
    KeyinNumber = s
End Function

Private Function MatchesAny(ByVal text As String, ByVal commaList As String) As Boolean
    Dim parts As Variant
    Dim i As Long
    Dim token As String

    MatchesAny = False
    If Len(text) = 0 Then Exit Function

    parts = Split(commaList, ",")
    For i = LBound(parts) To UBound(parts)
        token = Trim$(CStr(parts(i)))
        If Len(token) > 0 Then
            If InStr(1, text, token, vbTextCompare) > 0 Then
                MatchesAny = True
                Exit Function
            End If
        End If
    Next i
End Function

Private Sub LogLine(ByVal text As String)
    Dim ts As Object

    If Len(m_logPath) = 0 Then Exit Sub
    On Error Resume Next
    Set ts = m_fso.OpenTextFile(m_logPath, 8, True, -1)
    If Not ts Is Nothing Then
        ts.WriteLine text
        ts.Close
    End If
    On Error GoTo 0
End Sub
