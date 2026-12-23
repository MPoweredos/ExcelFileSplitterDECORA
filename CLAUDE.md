# ExcelFileSplitterDECORA

Aplikacja (WPF, .NET 10, Windows) dzieli raport Excela na pliki dla odbiorców tak, żeby dane innych
odbiorców fizycznie nie istniały w pliku. To awaryjny zamiennik RLS z Power BI. Steruje prawdziwym
Excelem przez COM, więc działa tylko na Windows z zainstalowanym Excelem.

Ustalenia, pomiary i otwarte sprawy są w dokumencie „Podział plików Excel – przyspieszenie trybu
PowerPivot”: https://claude.ai/artifact/8Gx23B9bQN9WzNuQrT58Nm

## Struktura

- `ExcelFileSplitter.Core/Core` – logika podziału: `SplitExecutor` (pętla po odbiorcach, kwarantanna
  `_NIE_WYSYŁAĆ`), `WorksheetSplit` (dane w arkuszu), `PowerPivotSplit` (dane w modelu),
  `WorkbookPreparer` (wstawia do skoroszytu filtry M i przełącznik cache), `ModelCacheBuilder` (zrzut
  modelu do CSV), `FilterPlan` (układa filtry z powiązań modelu; dane czyta dla niego `ModelFactsReader`),
  `CacheValues` (lista odbiorców z cache), `FileRule` i `KeyGrouping` (reguła plików: osobne, zbiorcze według
  kolumny, ze wszystkim), `CacheSlicer` (wycinki cache na odbiorcę), `SplitVerifier`
  (kontrola gotowego pliku), `WorkerExcels` i `ExcelReuse` (Excel każdego wątku i zasady używania go do
  kilku plików), `StartSequence` (przycisk Start: przygotowanie, cache i podział za jednym razem),
  `LocalWork` (kopie dużych plików sieciowych na dysku lokalnym), `SettingsBackup` (kopie ustawień przy każdym
  podziale), `Completeness` i `SplitReport` (opcjonalna kontrola kompletności i raport z podziału), `Mail` i `EmlFile`
  (szkice maili), `AddressBook` (książka adresowa z pliku CSV z Entra i podpowiedzi adresów).
- `ExcelFileSplitter.Core/Interop` – opakowania COM: `ExcelSession`, `Com.Or`/`Com.Try`,
  `CollapsedPivots`, `ConnectionOnlyQueries`, `WorksheetTable`, `OutlookDrafts`.
- `ExcelFileSplitter.Ui` – kreator WPF (`Wizard/`), uruchamiany jako `PodzialPlikow.exe`.
- `%LOCALAPPDATA%\ExcelFileSplitter` – `ustawienia` (kopie ustawień, 10 na raport) i `robocze` (kopie plików
  sieciowych, kasowane po użyciu, a pozostałe po awarii przy następnym starcie) oraz `ksiazka_adresowa.json`
  (same nazwy, adresy i to, czy konto działa).
- `ExcelFileSplitter.Tests` – xUnit; testują wszystko, co nie wymaga Excela.
- `config*.szablon.json` – przykładowe konfiguracje; opis pól w `SplitConfig.Io.cs` (TemplateHelp).

## Budowanie i testy

Na Windows zwykłe `dotnet build` / `dotnet test`. Na Linuksie (np. w sesji w chmurze):

```bash
dotnet test ExcelFileSplitter.Tests/ExcelFileSplitter.Tests.csproj -p:EnableWindowsTargeting=true
```

Na Linuksie zawsze nie przechodzą 2 testy `RecipientsTests.Plik_odbiorcy_nie_moze_nadpisac_*`, bo używają
ścieżek `C:\`. Kodu COM nie da się tu uruchomić: zmiany w nim sprawdza użytkownik na swoim komputerze,
wysyłając log przebiegu.

## Zasady bezpieczeństwa podziału (nie łamać)

- O zawartości pliku decyduje filtr M w zapytaniu. Wszystko inne (wycinki cache, kopia bazowa) może
  tylko przyspieszać i nigdy nie może zawęzić danych bardziej niż filtr.
- Tabela, której program nie umie zawęzić, nigdy nie przechodzi po cichu: użytkownik potwierdza ją w kroku
  „Kolumna i filtry” (`WholeTables`).
- Lista odbiorców pochodzi z tych samych danych, z których powstają pliki: przy podziale z cache z CSV
  (`CacheValues`), a nie z modelu zapisanego w raporcie. Wartości spoza plików program zawsze wypisuje, także te
  pominięte w regule. Wartości,
  które są już tylko w raporcie, weryfikacja nadal traktuje jako obce (`WorkbookInfo.KeysToLookFor`).
- Plik zbiorczy bierze odbiorcę w całości, bo filtr działa po kolumnie podziału. Kto ma wiersze w kilku wartościach
  kolumny łączącej, należy tylko do tej, w której ma ich najwięcej (`KeyGrouping`), a program go wypisuje.
  Wartości połączone w regule (`FileRule.Join`) liczą się razem. Nazwa połączenia nie może być nazwą innej wartości z
  danych, bo dołożyłaby ją do pliku.
- Zmiana filtrów w ustawieniach wymaga ponownego przygotowania skoroszytu roboczego. Pilnuje tego znacznik
  ustawień w nagłówku zapytania (`WorkbookPreparer.FindOutdatedQueries`).
- Wycinek cache jest zawsze nadzbiorem tego, co zostawia filtr M. W razie wątpliwości tabela idzie w
  całości (twarde dowiązanie albo kopia).
- Każdy plik przechodzi kontrolę odświeżenia (data każdego zapytania zapisana w DataMashup) oraz weryfikację.
  Tak samo sprawdzamy, czy cache powstał ze świeżych danych. Model Excela dat odświeżenia nie udostępnia. Plik, który nie przeszedł, dostaje `_NIE_WYSYŁAĆ` albo jest kasowany.
- Nieprzetworzona kopia ma dane wszystkich odbiorców: przy błędzie zawsze ją kasujemy.
- Jeden Excel robi kilka plików tylko wtedy, gdy weryfikacja jest włączona i widzi każdą filtrowaną tabelę.
  Excel, w którym coś się nie udało, nigdy nie zostaje na następny plik, a nieudany plik powstaje od zera na
  nowym Excelu.
- Start zatrzymuje się przed podziałem, gdy świeże dane przyniosły coś, o czym użytkownik nie wie: wartość spoza
  plików, tabelę bez filtra, inny zapis tej samej wartości (`StartNeeds`, `StartKnown`). Cache, który nie został
  dokończony, ma w folderze znacznik i nie nadaje się do podziału.
- Kopie robocze plików sieciowych mają dane wszystkich odbiorców, więc zawsze je kasujemy. Do folderu wynikowego
  trafia z dysku lokalnego tylko plik sprawdzony albo odrzucony z `_NIE_WYSYŁAĆ`.
- Maile powstają tylko dla plików, które w tym przebiegu przeszły weryfikację i nie zmieniły się od tamtej pory. Program
  tworzy szkice i nigdy ich nie wysyła. Adresu nie zgaduje: nazwa odbiorcy musi się zgadzać, a podpowiedź z książki
  adresowej wybiera użytkownik.
- Kontrola kompletności odrzuca plik, w którym nie zgadza się liczba wierszy tabeli podziału (`Wrong`). Przy pozostałych
  tabelach tylko ostrzega (`Doubts`), bo wycinek cache bywa nadzbiorem. Raport z podziału wymienia wszystkich odbiorców,
  dlatego ma własny folder `Raporty_NIE_WYSYŁAĆ`.

## Konwencje

- Komunikaty w logu i w UI są po polsku, zwykłym językiem, z liczbami i jednostkami.
- Nazwy testów po polsku, opisowo (`Wymiar_zostaje_tylko_...`).
- Odczyty COM, które mogą się nie udać, idą przez `Com.Or`/`Com.Try`. Kolejność pytań do Excela ma
  znaczenie: każda odmowa Excela to wyjątek w .NET, a pod debugerem każdy kosztuje.
- Gałąź robocza i PR: commit + push na wskazaną gałąź `claude/...`, PR jako szkic.
