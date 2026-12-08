# OPUS LPG Converter 1.2

Konwerter metadanych OPUS z formatu XLSX do statycznego grafu LPG (Labeled Property Graph). Wynik nie wymaga serwera ani bazy grafowej. Skrypt nie modyfikuje tabel wejściowych, nie odpytuje zewnętrznych usług i nie wykonuje analiz sieciowych.

## Instalacja

Wymagany Python 3.10 lub nowszy oraz biblioteka `openpyxl`.

```sh
python -m venv .venv
```

Aktywacja środowiska w Windows (PowerShell):

```powershell
.venv\Scripts\Activate.ps1
```

W systemach Linux i macOS:

```sh
source .venv/bin/activate
```

Instalacja zależności:

```sh
python -m pip install -r requirements.txt
```

## Uruchomienie

Z katalogu zawierającego `converter.py` i `mapping.json`:

```sh
python converter.py OPUS_data_model.xlsx
```

Jeżeli skoroszyt znajduje się poza katalogiem konwertera, należy podać jego ścieżkę. Domyślne miejsce zapisu to `output/` w bieżącym katalogu. Ścieżki zawierające spacje należy ująć w cudzysłów.

Dodatkowe formaty i indeks pochodzenia danych:

```sh
python converter.py OPUS_data_model.xlsx --output output --formats pg-json graphml csv --provenance
```

| Argument | Znaczenie |
|---|---|
| `source` | Ścieżka do pliku XLSX. |
| `--output` | Katalog wynikowy. |
| `--mapping` | Alternatywny plik mapowania; domyślnie `mapping.json` obok skryptu. |
| `--formats` | Opcjonalne formaty `graphml` i `csv`; PG-JSON powstaje zawsze. |
| `--provenance` | Zapis dodatkowego indeksu pochodzenia elementów grafu. |

Przy ponownym uruchomieniu pliki o tych samych nazwach są nadpisywane. Pliki opcjonalne z wcześniejszego uruchomienia nie są usuwane automatycznie; zalecany jest osobny katalog dla każdej wersji danych. W przypadku błędu wykonania nie należy korzystać z plików wynikowych do czasu pomyślnego zakończenia konwersji. Istniejący raport może pochodzić z wcześniejszego uruchomienia.


## Wykluczenia w konfiguracji

Zakres konwersji definiuje `mapping.json`. Domyślnie wszystkie kolumny mapowanych arkuszy są uwzględniane poza jawnie wykluczonymi. Plik XLSX pozostaje bez zmian.

### Arkusze

Pole `excluded_worksheets` znajduje się na najwyższym poziomie konfiguracji, obok `version` i `sheets`. Przykład wartości:

```json
"excluded_worksheets": ["Working notes", "Drafts"]
```

Domyślnie lista jest pusta. Można wskazać zarówno dodatkowy arkusz, którego nie ma w mapowaniu, jak i arkusz już mapowany. Wykluczony arkusz nie jest przetwarzany, nie musi istnieć w skoroszycie i nie tworzy węzłów ani krawędzi. Brak wskazanego arkusza jest raportowany. Arkusz niemapowany i niewykluczony jest pomijany z ostrzeżeniem `unmapped_sheet`; jego włączenie wymaga jawnego mapowania.

Jeżeli wszystkie arkusze docelowe danej reguły relacji są wykluczone, reguła jest wyłączana. Jeżeli tylko część jest wykluczona, referencje są rozwiązywane wyłącznie w pozostałych arkuszach docelowych. Powiązania nierozwiązane w tym ograniczonym zakresie są raportowane. Identyfikatory zapisane w nadal uwzględnianych komórkach źródłowych pozostają właściwościami. Nie powstają węzły zastępcze. Raport wymienia wyłączone i ograniczone reguły w sekcji `exclusions`.

### Kolumny

Pole `excluded_columns` należy do konfiguracji konkretnego arkusza w obiekcie `sheets`. W dostarczonym mapowaniu sekcja `sheets` → `Letter manifestations` zawiera:

```json
"excluded_columns": [
  "transcription",
  "scan",
  "notes",
  "date_of_letter_OLD",
  "is_completed",
  "project_person",
  "is_checked",
  "for Barcelona"
]
```

Powyższe fragmenty pokazują pojedyncze pola istniejącej konfiguracji, nie kompletne pliki JSON. Pozostałe reguły mapowania należy zachować. Dla dowolnego innego mapowanego arkusza można analogicznie dodać `excluded_columns`. Brak tego pola oznacza pustą listę.

Nazwy arkuszy i oryginalne nagłówki są porównywane dokładnie, z uwzględnieniem wielkości liter i spacji. Jeśli nagłówek występuje wielokrotnie, wykluczenie obejmuje wszystkie kolumny o tym nagłówku. Nieistniejące nazwy kolumn są raportowane jako `excluded_column_not_found`; należy sprawdzić raport przed udostępnieniem grafu.

Wykluczenie działa przed oceną, czy wiersz zawiera dane, odczytem właściwości i diagnostyką wartości. Wykluczone kolumny nie tworzą właściwości węzłów ani krawędzi, nie są kopiowane do eksportów i nie generują wpisów diagnostycznych dotyczących ich zawartości. Wiersz zawierający dane wyłącznie w wykluczonych kolumnach nie tworzy węzła. Wykluczenie `notes` w arkuszu manifestacji nie wpływa na `notes` w innych arkuszach.

Nie można wykluczyć pola wymaganego przez aktywne mapowanie, pola identyfikatora, pola referencji ani pola generującego pojęcia bez uprzedniej zmiany odpowiednich reguł i listy `required`. Konwerter przerywa konwersję przy takim konflikcie. Opcjonalne właściwości krawędzi mogą być wykluczane niezależnie.

Zaleca się używać nowego katalogu wynikowego dla każdej zmiany zakresu konwersji. Jeśli w katalogu znajdują się opcjonalne eksporty z poprzedniego uruchomienia, których bieżące polecenie nie generuje, konwerter odmówi zapisu zamiast pozostawiać nieaktualne pliki obok nowego grafu. Nie usuwa samodzielnie wcześniejszych plików.

## Rezultaty

| Plik | Zawartość |
|---|---|
| `opus_lpg.json` | Kanoniczny LPG w formacie PG-JSON. |
| `conversion_report.json` | Statystyki i diagnostyka. |
| `provenance.json` | Opcjonalne przyporządkowanie identyfikatorów grafu do arkuszy, wierszy i komórek. |
| `opus_lpg.graphml` | Opcjonalny graf skierowany do narzędzi analitycznych. |
| `nodes.csv`, `edges.csv` | Opcjonalny eksport tabelaryczny w UTF-8. |

PG-JSON jest formatem podstawowym. Dokument zawiera tablice `nodes` i `edges`. Każdy element posiada `id`, `labels`, `properties`, a każda krawędź dodatkowo `from` i `to`. Wartości właściwości są tablicami skalarów JSON. Krawędzie są skierowane (domyślny kierunek PG-JSON), dopuszczalne są krawędzie równoległe. Zob. [Property Graph Exchange Format, rozdział 4](https://pg-format.github.io/specification/#pg-json).

Eksport GraphML używa lokalnych identyfikatorów XML (`n0`, `e0` itd.). Pole `pg_id` zawiera identyfikator kanoniczny, `labels` listę etykiet, a pola `p:<nazwa>` właściwości. Wartości wszystkich tych pól zakodowano jako JSON w polach tekstowych, aby zachować typy, kolejność i wielowartościowość. Do obliczeń liczbowych lub wyświetlania nazw w Gephi może być potrzebne przekształcenie odpowiednich atrybutów. CSV również zachowuje etykiety i właściwości jako JSON. Nie jest to gotowy format `neo4j-admin import`.

## Reguły konwersji

1. Skoroszyt pozostaje nadrzędnym źródłem. Konwersja nie zmienia pisowni, wielkości liter, znaków Unicode, dat, spacji wewnętrznych ani znaczenia danych. Jedyną normalizacją tekstu jest usunięcie zwykłych spacji U+0020 na początku i końcu wartości i tokenów. Tabulatory, znaki końca wiersza i spacje nierozdzielające pozostają bez zmian.
2. Niepuste wartości wierszy z uwzględnianych kolumn są zachowywane jako właściwości węzłów pod oryginalnymi nagłówkami. Wyjątkiem są nagłówki powielone (np. `document_type__B`, `document_type__D`) i kolumny bez nagłówka (np. `column__G`). Raport dokumentuje ich przyporządkowanie. Metadane administracyjne, odwołania do skanów i transkrypcji są zachowywane tylko wówczas, gdy odpowiednie kolumny nie zostały wykluczone. Pusta komórka nie tworzy właściwości; tekst składający się wyłącznie ze spacji po normalizacji daje pusty ciąg. Wartość `False` i zero nie są traktowane jako brak danych.
3. Formuły nie są wykonywane. W grafie występują zapisane wyniki formuł, jeżeli są dostępne. Wiersze pozbawione jakichkolwiek niepustych wartości (również wiersze z samymi pustymi wynikami formuł) nie stają się węzłami. Puste lub niedostępne wyniki formuł w aktywnych wierszach są uwzględniane w statystykach zbiorczych oraz statystykach poszczególnych arkuszy. Treści formuł nie są zapisywane w raporcie. Odczyt nie rozróżnia wyniku pustego od braku zapisanego wyniku; nie należy traktować wszystkich takich wpisów jako błędów. Przed konwersją należy zapisać skoroszyt z aktualnymi wynikami formuł.
4. Dane liczbowe i logiczne zachowują typ JSON; tekst nie jest interpretowany jako liczba ani data. Jeśli Excel zwraca natywną datę lub czas, serializujemy ich wartość w postaci tekstowej ISO, a czas trwania jako tekst; zdarzenie jest raportowane. PG-JSON nie posiada odrębnego typu daty. Nie zachowujemy formatowania, komentarzy, ukrycia wierszy ani wizualnego sposobu prezentacji komórek; konwerter nie jest narzędziem do rekonstrukcji XLSX.
5. Identyfikatory są porównywane dokładnie po usunięciu skrajnych spacji, wyłącznie w dozwolonych arkuszach docelowych. Nie dopasowujemy nazw. Nie tworzymy węzłów zastępczych. Wartości nierozwiązanych i wieloznacznych odwołań pozostają w źródłowych właściwościach węzłów, bez tworzenia krawędzi. Raport wskazuje lokalizację odwołania, pozycję elementu, dopuszczalne arkusze docelowe oraz liczbę dopasowań, bez kopiowania wartości źródłowej.
6. Każdy rekord bytów i form staje się osobnym węzłem, również przy braku identyfikatora lub konflikcie. Unikatowe źródłowe ID otrzymują prefiks typu i kodowanie URL w technicznym identyfikatorze grafu; wartość właściwości źródłowej nie jest kodowana. W konfliktach oraz przy braku ID używamy `record:<kod arkusza>:<wiersz>`. Rekordy nie są scalane. Identyfikatory oparte na wierszu mogą się zmienić po zmianie położenia rekordu.
7. Kolumny relacji wskazane w `mapping.json` mogą mieć separator `|`. Pełna wartość komórki po usunięciu skrajnych spacji pozostaje właściwością węzła. Każdy niepusty element tworzy osobną krawędź, o ile referencja jest jednoznaczna. Powtórzenia i kolejność są zachowywane. Puste elementy są raportowane, nie generują krawędzi. Wartości spoza kolumn objętych regułą nie są dzielone.
8. Właściwości opisujące relację (np. `author_certainty`) są kopiowane na krawędź wyłącznie dla pojedynczej referencji, bez usuwania ich z węzła. Przy wartości wielokrotnej nie jest zakładane pozycyjne przyporządkowanie nazw, form i pewności. Pozostają na węźle; brak przypisania raportowany jest przy rozwiązywalnej relacji. `MENTIONS` powstaje wyłącznie z kolumn manifestacji; rekordy Forms nie generują dodatkowych krawędzi `MENTIONS`.
9. Agregacje to tabela powiązań: jeden węzeł na dokładnie zgodny `letter_aggregation_id` po dozwolonej normalizacji. Właściwość `letter_manifestation_ID` zawiera wartości z kolejnych rekordów, a każda rozwiązywalna referencja generuje osobną krawędź. Nie jest to ogólna reguła deduplikacji.
10. Słowa kluczowe z `keywords_manual` i `keywords_aggregated` tworzą węzły `Concept` współdzielone wyłącznie według dokładnej wartości po usunięciu skrajnych spacji. Każdy niepusty token tworzy osobną relację `SUBJECT`. Powtórzenia i różnice wielkości liter pozostają zachowane; puste tokeny nie tworzą pojęć. Źródło relacji można odczytać z identyfikatora i opcjonalnego indeksu pochodzenia.
11. `founder_id`, `successor_id`, `old_person_ID` i `political identity` pozostają właściwościami. Nie wnioskujemy o tożsamości, sukcesji ani przynależności politycznej. W przypadku niepustych `founder_id` lub `successor_id` raport informuje o braku zatwierdzonego mapowania. Skany i transkrypcje, jeśli zostaną włączone w konfiguracji, pozostają właściwościami, bez osobnej klasy `Document`.
12. Dodatkowe kolumny w obsługiwanych arkuszach są zachowywane jako właściwości, chyba że zostały wykluczone. Brak wymaganego, niewykluczonego arkusza lub kolumny wskazanej jako wymagana w mapowaniu przerywa konwersję. Nowe, niewykluczone arkusze są raportowane jako niemapowane; aby uwzględnić ich zawartość, trzeba rozszerzyć konfigurację. Konwerter nie zgaduje ich semantyki.

## Model grafu

`mapping.json` zawiera konfigurację typów węzłów, identyfikatorów, relacji, pól wielowartościowych oraz właściwości krawędzi. Węzły:

| Arkusz / źródło | Etykiety |
|---|---|
| Letter manifestations | LetterManifestation |
| People | Person |
| Political entities | PoliticalEntity |
| Places | Place |
| Institutions | Institution |
| Letter aggregations | LetterAggregation |
| People Forms | Mention, PersonForm |
| Political entities Forms | Mention, PoliticalEntityForm |
| Places Forms | Mention, PlaceForm |
| Słowa kluczowe | Concept |

| Typ krawędzi | Początek | Koniec |
|---|---|---|
| AUTHOR | LetterManifestation | Person |
| RECIPIENT | LetterManifestation | Person lub PoliticalEntity |
| LOCATION_CREATED | LetterManifestation | Place |
| DESTINATION | LetterManifestation | Place |
| MENTIONS | LetterManifestation | Person, Place lub PoliticalEntity |
| SUBJECT | LetterManifestation | Concept |
| HELD_BY | LetterManifestation | Institution |
| BIRTH_PLACE | Person | Place |
| DEATH_PLACE | Person | Place |
| LOCATED_IN | Institution | Place |
| HAS_MANIFESTATION | LetterAggregation | LetterManifestation |
| HAS_MENTION | LetterManifestation | Mention |
| REFERS_TO | Mention | Person, Place lub PoliticalEntity |

Formy źródłowe są odrębnymi rekordami; nie należy utożsamiać liczby takich rekordów z liczbą wystąpień w tekście. Bezpośrednie krawędzie `MENTIONS` i ścieżki przez `Mention` nie stanowią niezależnych obserwacji, które można bezwarunkowo sumować. Sieci korespondencji, współwystępowania, wagi, miary i układy przestrzenne są poza zakresem konwertera.

## Struktura kodu

- `converter.py` – odczyt, model rekordów, rozwiązywanie referencji, budowa grafu, walidacja, eksport i interfejs CLI.
- `mapping.json` – deklaratywne mapowanie modelu OPUS.
- `requirements.txt` – zależności uruchomieniowe.
