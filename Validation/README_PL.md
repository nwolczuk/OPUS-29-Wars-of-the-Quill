# OPUS – Walidacja danych w Google Sheets

[English version](README_EN.md)

## 1. Cel narzędzia

Skrypt [`opus_validation_report_script.gs`](opus_validation_report_script.gs) służy do okresowej kontroli jakości i spójności danych projektu OPUS – Wars of the Quill. Sprawdza wybrane pola manifestacji listów, kartoteki oraz powiązania między arkuszami. Wyniki zapisuje w osobnym arkuszu `Validation report`.

Skrypt nie poprawia automatycznie danych, nie zmienia formatowania arkuszy źródłowych i nie dodaje do nich komentarzy ani kolumn technicznych. Nie zastępuje merytorycznej weryfikacji danych historycznych.

## 2. Wymagania i instalacja

Narzędzie jest przeznaczone dla Google Sheets (Google Apps Script, środowisko V8), nie dla programu Microsoft Excel. Plik XLSX należy wcześniej otworzyć lub przekonwertować do formatu Google Sheets.

1. Otwórz skoroszyt projektu w Google Sheets.
2. Wybierz **Rozszerzenia → Apps Script** (Extensions → Apps Script).
3. Wklej zawartość pliku `opus_validation_report_script.gs` do pliku `Code.gs`, zastępując poprzednią wersję skryptu walidacyjnego.
4. Zapisz projekt i odśwież skoroszyt.
5. Wybierz **OPUS - Validation → Run full validation**. Przy pierwszym uruchomieniu może być konieczna autoryzacja.
6. Odczytaj wyniki w arkuszu `Validation report`.

Skrypt nie wymaga dodatkowych bibliotek ani wdrożenia jako aplikacja internetowa.

## 3. Struktura danych

Skrypt oczekuje następujących nazw arkuszy:

| Arkusz | Podstawowy identyfikator lub klucz relacji |
| --- | --- |
| `Letter manifestations` | `letter_manifestation_ID` |
| `People` | `person_ID` |
| `Places` | `place_ID` |
| `Political entities` | `political_entity_ID` |
| `Institutions` | `institution_ID` |
| `People Forms` | `letter_manifestation_ID`, `person_ID` |
| `Places Forms` | `letter_manifestation_ID`, `place_ID` |
| `Political entities Forms` | `letter_manifestation_ID`, `political_entity_ID` |
| `Letter aggregations` | `letter_aggregation_id`, `letter_manifestation_ID` |

Pierwszy wiersz każdego arkusza zawiera nagłówki, a dane rozpoczynają się w wierszu 2. W szczególności komórka A1 arkusza `Letter manifestations` powinna zawierać `letter_manifestation_ID` w obecnym układzie modelu.

Kolumny rozpoznawane są na podstawie nazw nagłówków, a nie stałych numerów. Podczas dopasowania pomijane są różnice wielkości liter oraz spacje na początku i końcu nazwy. Zmiana kolejności kolumn lub dodanie nowych pól zasadniczo nie wymaga zmiany skryptu. Nowe pola nie są jednak automatycznie obejmowane walidacją.

Brak wymaganego arkusza lub nagłówka oraz niejednoznaczność wymaganego nagłówka są raportowane jako `STRUCTURE:`; zależne kontrole są pomijane. Pozostałe możliwe kontrole są wykonywane nadal. Skrypt nie sprawdza globalnie wszystkich nagłówków, lecz te, których potrzebuje do walidacji.

Listy wielowartościowe w obsługiwanych polach są rozdzielane znakiem `|`, np. `person_1 | person_2`. Spacje wokół poszczególnych wartości są ignorowane. Identyfikatory i wartości słowników są porównywane z uwzględnieniem wielkości liter.

Puste wiersze, w tym wiersze zawierające wyłącznie wyniki formuł będące pustymi ciągami znaków, są pomijane. W `Letter manifestations` wiersz zawierający dane wyłącznie w polach wyłączonych z walidacji również nie jest traktowany jako rekord do sprawdzenia.

## 4. Walidacja arkusza Letter manifestations

| Pole lub grupa pól | Zakres kontroli |
| --- | --- |
| `letter_manifestation_ID` | Obecność ID w niepustym rekordzie oraz unikalność ID. |
| `document_type` | Wartość ze słownika: `manuscript`, `print`, `digital`. |
| `date_of_letter` | Format i poprawność kalendarzowa daty (z obsługą dat niepełnych). |
| `date_of_letter_certainty`, `author_certainty`, `recipient_certainty`, `origin_place_certainty`, `destination_place_certainty` | Wartość ze słownika: `inferred`, `approximate`, `uncertain`, `certain`. |
| `author_ID`, `recipient_ID` | Istnienie każdego ID w co najmniej jednej z kartotek `People`, `Political entities`, `Institutions`. Obsługa list wielowartościowych. |
| `origin_place_ID`, `destination_place_ID` | Istnienie pojedynczego ID w `Places`. |
| `people_mentioned_IDs` | Istnienie każdego ID w `People`. |
| `political_entities_mentioned_IDs` | Istnienie każdego ID w `Political entities`. |
| `places_mentioned_IDs` | Istnienie każdego ID w `Places`. |
| Odpowiadające nazwy i ID w siedmiu grupach relacji | Porównanie liczby niepustych elementów: autorzy, odbiorcy, miejsca nadania i przeznaczenia, wzmiankowane osoby, jednostki polityczne i miejsca. Niezgodność jest ostrzeżeniem. |
| `languages` | Każdy element listy należy do słownika `English`, `Latin`, `Italian`. Np. `English | Italian` jest poprawne. |

Puste elementy list ID i języków (np. `person_1||person_2`) są zgłaszane jako błędy. Kontrola nazw i ID dotyczy liczby elementów, nie zgodności znaczeniowej nazw z wpisami kartotekowymi ani ich kolejności. Jeżeli jedna z trzech kartotek potencjalnych autorów/odbiorców jest niedostępna lub jej nagłówek ID jest nieprawidłowy, kontrola istnienia ID autorów i odbiorców jest pomijana, aby uniknąć fałszywych błędów.

### Daty listów

- `1677-02-28` – poprawna data pełna.
- `1677-02-00` – nieznany dzień.
- `1677-00-00` – nieznany miesiąc i dzień.
- `1677-00-15`, `1677-02-31`, `0000-00-00` – niepoprawne.
- `1615–1645` – zakres dat, nieobsługiwany w `date_of_letter`.

Poprawne natywne wartości daty Google Sheets również są akceptowane. W tym polu skrypt nie narzuca przedziału lat 1300–1800 ani 1–2000; tekstowa data musi mieć czterocyfrowy rok większy od zera. Puste daty, języki i wartości słowników nie są samodzielnie zgłaszane jako błędy.

### Pola wyłączone z walidacji

Następujące 16 pól (AG–AV w aktualnym układzie) nie podlega kontroli w `Letter manifestations`:

| Pole | Pole |
| --- | --- |
| `keywords_manual` | `keywords_aggregated` |
| `repository_name` | `repository_ID` |
| `shelfmark` | `shelfmark_for_original` |
| `print_information` | `letter_url` |
| `transcription` | `scan` |
| `notes` | `date_of_letter_OLD` |
| `is_completed` | `project_person` |
| `is_checked` | `Ready for EMLO` |

Skrypt nie sprawdza zatem referencji `repository_ID`, adresów URL listów, transkrypcji ani skanów, jak również statusów opracowania. Wyłączenie dotyczy pierwszego arkusza; nie usuwa walidacji Wikidata ani kartoteki `Institutions`. Inne pola opisowe, niewymienione w tabeli kontroli (np. `incipit`, `abstract`, pola `*_as_marked`), nie mają osobnych reguł walidacji.

## 5. Walidacja kartotek

Dla wszystkich czterech kartotek skrypt sprawdza obecność i unikalność identyfikatora, obecność nazwy oraz podejrzane zera wiodące w ID (np. `place_01`). Jeżeli podano `wikidata_url`, sprawdzany jest jego format: `https://www.wikidata.org/wiki/Q` i co najmniej jedna cyfra. Skrypt nie sprawdza dostępności adresu ani tego, czy wskazuje właściwą jednostkę Wikidata.

| Kartoteka | Dodatkowe kontrole |
| --- | --- |
| `People` | Daty życia (`birthdate`, `deathdate`), kolejność lat życia, `birthplace_id` i `deathplace_id` w `Places`. |
| `Places` | Numeryczne współrzędne: `latitude` od −90 do 90, `longitude` od −180 do 180. |
| `Political entities` | `start_date`, `end_date`, kolejność lat, referencje `founder_id`, `successor_id`, `old_person_ID` do `People`. |
| `Institutions` | Referencja `location_ID` do `Places`. |

W kartotekach zakres wiarygodnych lat wynosi 1–2000 włącznie. Sprawdzane są natywne daty oraz rozpoznawalne czterocyfrowe lata w tekstach. Dopuszczone są także historyczne zapisy tekstowe z cyframi i określonym zestawem znaków. Gdy nie można wyodrębnić jednego roku (np. zapis zakresu), porównanie chronologiczne może zostać pominięte. Nie jest to pełna walidacja kalendarzowa dat kartotekowych.

## 6. Walidacja tabel relacji

W `People Forms`, `Places Forms` i `Political entities Forms` skrypt sprawdza, czy pojedyncze identyfikatory manifestacji listu oraz odpowiednio osoby, miejsca lub jednostki politycznej istnieją w arkuszach docelowych. Brak ID w niepustym wierszu jest ostrzeżeniem. Formy nazw i unikalność par w tych trzech tabelach nie są sprawdzane.

W `Letter aggregations` skrypt sprawdza obecność `letter_aggregation_id` i `letter_manifestation_ID`, istnienie manifestacji w `Letter manifestations` oraz unikalność pary obu ID. To samo ID agregacji może występować w wielu wierszach, o ile pary nie są powtórzone. Nie jest sprawdzane istnienie agregacji w odrębnej kartotece.

## 7. Raport walidacyjny

Każde uruchomienie tworzy lub nadpisuje arkusz `Validation report`, umieszcza go na końcu skoroszytu, zamraża pierwszy wiersz i dopasowuje szerokość kolumn. W razie potrzeby automatycznie zwiększa rozmiar arkusza. Raport zawiera sześć kolumn:

| Nagłówek | Znaczenie |
| --- | --- |
| `Sheet` | Nazwa arkusza źródłowego. |
| `Row` | Numer wiersza w arkuszu źródłowym (nagłówek = 1). |
| `Column number` | Numer kolumny liczony od 1; może być pusty przy brakującym nagłówku lub arkuszu. |
| `Column name` | Nazwa nagłówka źródłowego lub oczekiwana nazwa brakującego pola. |
| `Problem description` | Opis wykrytego problemu w języku angielskim. |
| `Validation date` | Czas danego uruchomienia walidacji. |

Typ problemu jest zapisany w opisie, nie w osobnej kolumnie:

- `STRUCTURE:` – problem struktury; część kontroli może nie zostać wykonana.
- `WARNING:` – ostrzeżenie (np. niezgodność liczby nazw i ID, brak ID w tabeli Forms).
- Opis bez prefiksu – błąd danych.

Liczba komunikatów nie jest liczbą błędnych rekordów: jeden wiersz może wygenerować kilka pozycji raportu. Przy braku problemów pozostaje sam wiersz nagłówkowy. Raport nie jest historią zmian; poprzednia zawartość i formatowanie raportu są usuwane. Jeżeli potrzebna jest historia audytów, należy zachować kopię raportu przed kolejnym uruchomieniem.

## 8. Konfiguracja i utrzymanie

- `SHEETS` – nazwy arkuszy źródłowych i raportu.
- `LM_EXCLUDED` – lista pól pomijanych przy ustalaniu, czy wiersz manifestacji zawiera dane. Reguły właściwej walidacji zdefiniowano jawnie w `validateLetters`; dodanie pola do `LM_EXCLUDED` samo w sobie nie wyłącza już istniejącej reguły dla tego pola.
- `ALLOWED_LANGUAGES`, `ALLOWED_CERTAINTY`, `ALLOWED_DOCUMENT_TYPES` – słowniki kontrolowane, zapisane w kodzie; skrypt nie odczytuje automatycznie reguł walidacji komórek Google Sheets.
- `PLAUSIBLE_YEAR_MIN`, `PLAUSIBLE_YEAR_MAX` – zakres lat dla kartotek.

Po zmianie nazw arkuszy, nazw sprawdzanych nagłówków, słowników lub zasad modelu należy odpowiednio zaktualizować kod. Samo dodanie kolumny nie powoduje automatycznego uruchomienia nowej kontroli.

Raport bez problemów oznacza jedynie, że wykonane reguły nie wykryły nieprawidłowości. Nie potwierdza pełnej kompletności danych ani ich poprawności historycznej, nie sprawdza zgodności treści listów z transkrypcjami i nie zastępuje kontroli jakości eksportu do LPG lub EMLO.
