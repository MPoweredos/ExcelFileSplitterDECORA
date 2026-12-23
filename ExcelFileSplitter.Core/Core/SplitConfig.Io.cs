using System.Text.Json;
using System.Text.Json.Serialization;

namespace ExcelFileSplitter.Core;

public sealed partial class SplitConfig
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNameCaseInsensitive = true,
        WriteIndented = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.Never,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,

        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true,
    };

    public static SplitConfig Load(string path)
    {
        string json = File.ReadAllText(path);
        SplitConfig config = JsonSerializer.Deserialize<SplitConfig>(json, JsonOptions)
                             ?? throw new InvalidOperationException($"Nie udało się wczytać konfiguracji z {path}");

        config.ReplaceNullSections();
        return config;
    }

    private void ReplaceNullSections()
    {
        Worksheet ??= new WorksheetOptions();
        PowerPivot ??= new PowerPivotOptions();
        Hardening ??= new HardeningOptions();
        Mail ??= new MailOptions();
        Mail.Addresses ??= [];
    }

    public void Save(string path) => File.WriteAllText(path, JsonSerializer.Serialize(this, JsonOptions));

    public void SaveTemplate(string path) =>
        File.WriteAllText(path, TemplateHelp + JsonSerializer.Serialize(this, JsonOptions));

    private const string TemplateHelp = """
        // =========================================================================
        // Ustawienia podziału. Wypełnij i wczytaj przyciskiem "Wczytaj ustawienia".
        // Komentarze (linie z //) wolno zostawić - przy wczytywaniu są pomijane.
        // =========================================================================
        //
        // KTO DOSTAJE KTÓRE DANE - wypełnij najwyżej JEDNO z trojga: Rule, Values albo Groups.
        // Gdy wszystkie są puste, powstaje osobny plik dla każdej wartości z danych.
        //
        //   "Rule": {
        //     "PerValue": true,
        //     "CollectiveColumn": "Rejon",
        //     "CollectiveName": "{value}_TOTAL",
        //     "Join": [{ "Name": "Północ i Wschód", "Values": ["Północ", "Wschód"] }],
        //     "EverythingName": "TOTAL",
        //     "Skip": ["Sprzedaż pozostała"]
        //   }
        //       Reguła zamiast listy nazwisk: kto dojdzie w danych, sam dostanie plik i trafi do
        //       właściwego pliku zbiorczego.
        //       PerValue          osobny plik dla każdej wartości kolumny podziału.
        //       CollectiveColumn  plik zbiorczy dla każdej wartości tej kolumny. Musi być w tabeli
        //                         podziału, a w trybie PowerPivot podział musi iść z cache. Kto ma
        //                         w niej kilka wartości, trafia w całości do tej, w której ma
        //                         najwięcej wierszy - program wypisze takie osoby. Puste = bez.
        //       CollectiveName    nazwa pliku zbiorczego, {value} to np. nazwa rejonu.
        //       Join              wartości kolumny CollectiveColumn, które idą razem do jednego pliku.
        //                         Name trafia do nazwy pliku w miejsce {value}. Wartości, których tu
        //                         nie ma, mają własne pliki. Puste = każda wartość osobno.
        //       EverythingName    nazwa pliku z danymi wszystkich. Puste = bez takiego pliku.
        //       Skip              wartości, które nie trafiają do żadnego pliku (także do pliku
        //                         ze wszystkim). Przy podziale po kilku kolumnach użyj SkipKeys.
        //
        //   "Values": ["Anna Kowalska", "Piotr Nowak"]
        //       Osobny plik dla każdej wymienionej wartości kolumny podziału.
        //       Puste Values = plik dla KAŻDEJ wartości występującej w danych. Przy podziale
        //       z cache liczą się wartości z cache, a nie z modelu zapisanego w raporcie.
        //       Wartości, których nie ma w żadnym pliku, program wypisze przed podziałem.
        //
        //   "Groups": [
        //     {
        //       "Name": "Zespół Północ",
        //       "Values": ["Anna Kowalska", "Piotr Nowak"],
        //       "SheetsToKeep": ["Raport Północ"]
        //     },
        //     {
        //       "Name": "Anna Zielińska",
        //       "Values": ["Anna Zielińska"],
        //       "SheetsToKeep": []
        //     }
        //   ]
        //       Pliki zbiorcze: jedna grupa = jeden plik z danymi wszystkich swoich wartości.
        //       Name trafia do nazwy pliku w miejsce {name} / {value} z FileNameTemplate.
        //       SheetsToKeep w grupie to arkusze PONAD wspólną listę SheetsToKeep poniżej,
        //       a nie zamiast niej.
        //
        // Wszystko to ustawisz też w oknie (krok "Kto co dostaje") - wtedy tej sekcji nie trzeba
        // wypełniać ręcznie.
        //
        // RAPORT NA DYSKU SIECIOWYM - "LocalCopyOverMegabytes" (domyślnie 25):
        //
        //   Raport z dysku sieciowego, który ma co najmniej tyle MB, program kopiuje na dysk tego
        //   komputera i pracuje na kopii. Pliki odbiorców też powstają lokalnie, a do OutputFolder
        //   trafiają dopiero gotowe i sprawdzone. Kopie znikają po zamknięciu programu. 0 = nigdy.
        //   Ustaw 0, gdy zapytania w raporcie liczą ścieżkę do źródeł z położenia pliku
        //   (formuła CELL("filename")), a podział nie czyta z cache.
        //
        // KONTROLA KOMPLETNOŚCI - "CheckCompleteness" (domyślnie false):
        //
        //   Zawsze sprawdzamy, czy w pliku nie ma cudzych danych. To ustawienie sprawdza też, czy
        //   nie brakuje własnych: porównuje liczbę wierszy w pliku z danymi, z których powstał.
        //   Gdy tabela podziału się nie zgadza, plik dostaje _NIE_WYSYŁAĆ. W trybie PowerPivot
        //   działa przy podziale z cache. Wymaga weryfikacji ("Verify": true).
        //
        // RAPORT Z PODZIAŁU - "SaveReport" (domyślnie false):
        //
        //   Po podziale zapisuje w OutputFolder, w podfolderze "Raporty_NIE_WYSYŁAĆ", stronę HTML:
        //   kto co dostał, ile wierszy, wynik kontroli, zmiany od poprzedniego podziału i cały log.
        //
        // MAILE - "Mail": Subject, Body, Cc i Addresses ("nazwa odbiorcy": "adres"):
        //
        //   Po podziale okno "Przygotuj maile" zakłada szkic dla każdego pliku, który przeszedł
        //   kontrolę. Program niczego nie wysyła. W temacie i treści można użyć: {value} (nazwa
        //   odbiorcy), {raport} (nazwa raportu), {plik}, {data}. Kilka adresów oddziela średnik.
        //
        // SEKCJE TRYBÓW: "Worksheet" i "PowerPivot". Nazywają się tak samo jak wartości
        // "Mode", więc obowiązuje Cię ta, której nazwa zgadza się z Twoim Mode - drugą
        // możesz pominąć w całości, nic z niej nie jest czytane.
        //
        // Poniższe ustawienia siedzą wewnątrz "PowerPivot": { ... }.
        //
        // FILTRY - "Queries" i "WholeTables":
        //
        //   "Queries"         które zapytanie Power Query filtrować i po czym. Okno wypełnia tę
        //                     sekcję samo z powiązań w modelu (krok "Kolumna i filtry"), więc
        //                     ręcznie trzeba ją pisać tylko dla wersji konsolowej.
        //                     FilterColumn bez KeyFrom = zostają wiersze z wartością odbiorcy.
        //                     FilterColumn z KeyFrom   = zostają wiersze, których FilterColumn
        //                     jest w kolumnie Column już przefiltrowanego zapytania Query.
        //                     Bez FilterColumn         = zapytanie nie jest filtrowane.
        //   "WholeTables"     tabele, o których potwierdzono, że każdy odbiorca może je dostać
        //                     w całości (np. kalendarz). O tabelach modelu, których nie ma ani
        //                     tu, ani w Queries, program ostrzega przed podziałem.
        //
        // CACHE - pięć różnych ustawień o podobnej nazwie:
        //
        //   "UseCache"        czy PODZIAŁ ma czytać dane z plików CSV zamiast ze źródeł.
        //                     To jedyny przełącznik, którym sterujesz na co dzień. W oknie
        //                     ustawia go krok "Cache (etap 1)" i to jego stan jest brany
        //                     pod uwagę - przy przejściu dalej nadpisuje wartość stąd.
        //   "CacheFolder"     gdzie leżą te pliki CSV.
        //   "CacheTables"     które tabele modelu zrzucać do CSV. Puste = wszystkie.
        //   "Queries[].Cache" czy do tego zapytania podpiąć przełącznik czytania z CSV.
        //                     Robi to jednorazowo etap "przygotowanie"; zostaw true dla
        //                     zapytań sięgających do plików źródłowych.
        //   "SliceCache"      czy przy podziale z cache przycinać pliki CSV dla każdego
        //                     odbiorcy (domyślnie true). Każdy plik czyta wtedy tylko
        //                     wiersze, które mogą do niego trafić, więc odświeża się
        //                     szybciej. O zawartości pliku nadal decyduje filtr w zapytaniu
        //                     i sprawdza ją weryfikacja. Ustaw false, gdyby coś z tym było
        //                     nie tak - wtedy każdy plik czyta pełny cache, jak dawniej.
        //
        //   "CacheSelfCheck"     po zrzucie zbuduj model z CSV i porównaj z oryginałem.
        //                        Kosztuje jedno odświeżenie, a łapie rozjazd przed podziałem.
        //   "ParallelFiles"      ile plików odbiorców tworzyć naraz (1-6, domyślnie 1),
        //                        każdy w osobnym Excelu. Zysk zależy od liczby rdzeni i
        //                        pamięci, bo każdy Excel trzyma własną kopię modelu.
        //                        Kontrole i weryfikacja są te same co przy 1.
        //                        W oknie ustawia go pole "Plików naraz" w ostatnim kroku.
        //   "FilesPerExcel"      ile plików po kolei robi jeden Excel, zanim zastąpi go nowy
        //                        (1-10, domyślnie 1 = każdy plik ma własnego). Oszczędza
        //                        uruchamianie i zamykanie Excela przy każdym pliku. Po błędzie
        //                        albo gdy Excel zajmie za dużo pamięci, wymieniamy go
        //                        wcześniej, a nieudany plik powstaje od nowa na nowym Excelu.
        //                        Działa tylko z weryfikacją ("Verify": true).
        //                        W oknie ustawia go pole "Plików na jeden Excel".
        //   "RefreshPivotCaches" dodatkowy przebieg po cache'ach tabel przestawnych.
        //                        Bardzo wolny, RefreshAll odświeża je samo - włącz tylko,
        //                        gdy w gotowych plikach zobaczysz nieaktualne przestawne.
        // =========================================================================

        """;

    public static SplitConfig CreateWorksheetSample() => new()
    {
        Mode = SplitMode.Worksheet,
        SourceWorkbook = @"C:\Raporty\Sprzedaż.xlsx",
        OutputFolder = @"C:\Raporty\out",
        Worksheet = new WorksheetOptions { Table = "tblSprzedaz", Sheet = "", HeaderRow = 1 },
        SplitColumn = "Nazwa Opiekuna Klienta",
        Values = [],
        SheetsToKeep = ["Dane", "Dashboard"],
        FileNameTemplate = "Sprzedaż_{name}.xlsx",
    };

    public static SplitConfig CreateSample() => new()
    {
        SourceWorkbook = @"C:\Raporty\Raport sprzedaży.xlsx",
        OutputFolder = @"C:\Raporty\out",
        SplitColumn = "Nazwa Opiekuna Klienta",
        Values = [],
        SheetsToKeep = ["Dashboard", "Analiza klientów"],
        FileNameTemplate = "Raport_{name}.xlsx",
        PowerPivot = new PowerPivotOptions
        {
            CacheFolder = @"C:\Raporty\cache",
            UseCache = false,
            SplitTable = "dim_KlienciV2",
            Queries =
            [
                new QuerySpec { Name = "dim_KlienciV2", FilterColumn = "Nazwa Opiekuna Klienta", Cache = true },
                new QuerySpec
                {
                    Name = "fact_Zamówienia",
                    FilterColumn = "Odbiorca materiałów",
                    KeyFrom = new KeyFrom { Query = "dim_KlienciV2", Column = "Identyfikator" },
                    Cache = true,
                },
                new QuerySpec { Name = "dim_Produkty", Cache = true },
            ],
            WholeTables = ["dim_Produkty"],
        },
    };
}
