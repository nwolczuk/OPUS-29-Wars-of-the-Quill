# Formuły walidacyjne Google Sheets – OPUS

## 1. Cel dokumentu

Dokument zawiera zestaw formuł Google Sheets umożliwiających bieżącą walidację danych podczas ich ręcznego wprowadzania lub edycji.

Formuły stanowią uzupełnienie skryptu Google Apps Script odpowiedzialnego za pełną walidację i generowanie raportu błędów.

Zastosowanie formuł pozwala na:

* natychmiastowe wykrywanie błędów podczas pracy użytkownika,
* ograniczenie liczby błędów przed wykonaniem pełnego audytu,
* wizualną kontrolę jakości danych,
* implementację prostych mechanizmów kontroli bez uruchamiania skryptu.

---

# 2. Założenia techniczne

Struktura danych odpowiada projektowi OPUS.

Wykorzystywane arkusze:

* `Letter manifestations`
* `People`
* `Places`
* `Political entities`
* `Institutions`
* `People Forms`
* `Places Forms`
* `Political entities Forms`

Założenia:

* pierwszy wiersz każdego arkusza zawiera nagłówki,
* dane rozpoczynają się od wiersza 2,
* identyfikatory znajdują się w kolumnie A kartotek,
* listy wielowartościowe wykorzystują separator:

```
|
```

Przykład:

```
person_1|person_2|person_3
```

---

# 3. Kontrola identyfikatorów

## 3.1. Sprawdzenie pustego ID

Zastosowanie:
`Letter manifestations`, kartoteki People, Places, Political entities, Institutions.

Formula:

```excel
=IF(A2="";"ERROR: missing ID";"OK")
```

---

## 3.2. Kontrola duplikatów ID

Formula:

```excel
=IF(COUNTIF($A:$A;A2)>1;"ERROR: duplicate ID";"OK")
```

Wykrywa sytuacje:

```
person_1
person_1
```

---

## 3.3. Kontrola zer wiodących w ID

Niepoprawny format:

```
person_001
place_002
```

Poprawny format:

```
person_1
place_2
```

Formula:

```excel
=IF(REGEXMATCH(A2;"^[A-Za-z]+_0+[0-9]+$");"ERROR: leading zero in ID";"OK")
```

---

# 4. Kontrola referencji między arkuszami

## 4.1. Author ID → People

```excel
=IF(I2="";"OK";IF(COUNTIF(People!$A:$A;I2)=0;"ERROR: person reference not found";"OK"))
```

---

## 4.2. Recipient ID → People

```excel
=IF(M2="";"OK";IF(COUNTIF(People!$A:$A;M2)=0;"ERROR: person reference not found";"OK"))
```

---

## 4.3. Origin place ID → Places

```excel
=IF(Q2="";"OK";IF(COUNTIF(Places!$A:$A;Q2)=0;"ERROR: place reference not found";"OK"))
```

---

## 4.4. Destination place ID → Places

```excel
=IF(T2="";"OK";IF(COUNTIF(Places!$A:$A;T2)=0;"ERROR: place reference not found";"OK"))
```

---

## 4.5. Repository ID → Institutions

```excel
=IF(AH2="";"OK";IF(COUNTIF(Institutions!$A:$A;AH2)=0;"ERROR: institution reference not found";"OK"))
```

---

# 5. Kontrola list wielowartościowych

## 5.1. Sprawdzenie People IDs

Przykład:

```
person_1|person_2
```

Formula:

```excel
=IF(Z2="";"OK";
IF(
SUM(
ARRAYFORMULA(
COUNTIF(People!$A:$A;TRIM(SPLIT(Z2;"|")))
)
)
<>COUNTA(SPLIT(Z2;"|"));
"ERROR: unknown person ID";
"OK"
))
```

---

## 5.2. Kontrola zgodności nazw i ID

Przykład:

Kolumna nazw:

```
Jan Kowalski|Piotr Nowak
```

Kolumna ID:

```
person_1|person_2
```

Formula:

```excel
=IF(
COUNTA(SPLIT(Y2;"|"))<>
COUNTA(SPLIT(Z2;"|"));
"ERROR: names and IDs count mismatch";
"OK"
)
```

---

# 6. Kontrola dat

## 6.1. Format YYYY-MM-DD

Obsługiwane wartości:

```
1677-01-01
1677-00-00
```

Formula:

```excel
=IF(E2="";"OK";IF(REGEXMATCH(TEXT(E2;"yyyy-mm-dd");"^\d{4}-\d{2}-\d{2}$");"OK";"ERROR: invalid date format"))
```

---

## 6.2. Zakres lat projektu

Zakres:

```
1300–1800
```

Formula:

```excel
=IF(D2="";"OK";
IF(
VALUE(REGEXEXTRACT(D2;"\d{4}"))<1300;
"ERROR: year before 1300";
IF(
VALUE(REGEXEXTRACT(D2;"\d{4}"))>1800;
"ERROR: year after 1800";
"OK"
)))
```

---

## 6.3. Kolejność dat życia

Warunek:

```
birthdate <= deathdate
```

Formula:

```excel
=IF(
AND(D2<>"";E2<>"");
IF(
VALUE(LEFT(D2;4))>VALUE(LEFT(E2;4));
"ERROR: death date earlier than birth date";
"OK"
);
"OK"
)
```

---

# 7. Kontrola Wikidata

Poprawny format:

```
https://www.wikidata.org/wiki/Q12345
```

Formula:

```excel
=IF(C2="";"OK";
IF(
REGEXMATCH(
C2;
"^https://www\.wikidata\.org/wiki/Q[0-9]+$"
);
"OK";
"ERROR: invalid Wikidata URL"
))
```

---

# 8. Kontrola URL

Dotyczy:

* letter_url,
* transcription,
* scan.

Formula:

```excel
=IF(AL2="";"OK";
IF(
REGEXMATCH(AL2;"^https?://");
"OK";
"ERROR: invalid URL"
))
```

---

# 9. Kontrola języków

Dozwolone wartości:

```
English
Latin
Italian
```

Formula:

```excel
=IF(V2="";"OK";
IF(
OR(
V2="English";
V2="Latin";
V2="Italian"
);
"OK";
"ERROR: unsupported language value"
))
```

---

# 10. Kontrola współrzędnych geograficznych

## 10.1. Latitude

Zakres:

```
-90 ... 90
```

Formula:

```excel
=IF(D2="";"OK";
IF(
AND(D2>=-90;D2<=90);
"OK";
"ERROR: latitude out of range"
))
```

---

## 10.2. Longitude

Zakres:

```
-180 ... 180
```

Formula:

```excel
=IF(E2="";"OK";
IF(
AND(E2>=-180;E2<=180);
"OK";
"ERROR: longitude out of range"
))
```

---

# 11. Kontrola tabel Forms

## 11.1. Czy istnieje letter_manifestation_ID

```excel
=IF(A2="";"OK";
IF(
COUNTIF('Letter manifestations'!$A:$A;A2)=0;
"ERROR: letter manifestation not found";
"OK"
))
```

---

## 11.2. Czy istnieje person_ID

```excel
=IF(B2="";"OK";
IF(
COUNTIF(People!$A:$A;B2)=0;
"ERROR: person reference not found";
"OK"
))
```

---

# 12. Zbiorczy status rekordu

Jeżeli w arkuszu znajdują się kolumny kontrolne:

* VALID_ID
* VALID_REF
* VALID_DATE
* VALID_URL

można utworzyć zbiorczy status:

```excel
=IF(COUNTIF(A2:AZ2;"BŁĄD*")>0;"REQUIRES CORRECTION";"OK")
```

---

# 13. Formatowanie warunkowe

Rekomendowana reguła:

```excel
=LEFT(AA2;5)="ERROR"
```

Efekt:

* automatyczne oznaczenie rekordów problemowych,
* szybka identyfikacja błędów podczas edycji,
* brak konieczności uruchamiania skryptu.

---

# 14. Rekomendowany układ kolumn technicznych

Zalecane dodatkowe kolumny:

| Kolumna      | Funkcja                  |
| ------------ | ------------------------ |
| VALID_ID     | kontrola identyfikatorów |
| VALID_REF    | kontrola powiązań        |
| VALID_DATE   | kontrola dat             |
| VALID_URL    | kontrola linków          |
| VALID_STATUS | wynik końcowy            |

Kolumny techniczne mogą zostać ukryte przed użytkownikami końcowymi.

---

# 15. Uwagi implementacyjne

Formuły walidacyjne:

* nie modyfikują danych źródłowych,
* działają natychmiast po zmianie wartości,
* są przeznaczone głównie do kontroli podczas ręcznej edycji.

Pełny skrypt Apps Script pozostaje rekomendowany dla:

* okresowych audytów jakości danych,
* generowania raportów,
* kontroli całego zbioru danych,
* dokumentowania wyników walidacji.
