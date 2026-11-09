# OPUS backup script 
## Google Drive → ZIP / TAR.GZ → SFTP

Skrypt Python 3.10+ do uruchamiania **na żądanie** na Windows oraz Linux. Pobiera rekurencyjnie wskazany folder Google Drive i umożliwia:

- `download` — pobranie folderu i podfolderów lokalnie (bez archiwum i SFTP);
- `archive` — pobranie folderu i utworzenie lokalnego ZIP lub TAR.GZ;
- `run` — pobranie folderu, spakowanie i wysłanie gotowego archiwum na serwer przez SFTP.

W archiwum znajduje się folder główny i jego pełne drzewo. Podczas pobierania i wysyłania nie są nadpisywane pliki o takich samych nazwach. Nazwa archiwum zawiera czas UTC i losowy identyfikator. Zdalny plik jest początkowo zapisywany pod nazwą tymczasową `.part-...` i zmienia nazwę dopiero po pomyślnym transferze i sprawdzeniu rozmiaru.

## 1. Przygotowanie środowiska

Pobierz pliki `opus_backup.py` i `requirements.txt` do tego samego folderu.

**Windows (PowerShell):**

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

**Linux:**

```bash
python3 -m venv .venv
./.venv/bin/python -m pip install -r requirements.txt
```

W przykładach poniżej używamy `python`. Wystarczy zastąpić go `py -3`, `.\.venv\Scripts\python.exe` albo `./.venv/bin/python` zależnie od środowiska.

## 2. Skonfiguruj dostęp do Google Drive

1. Otwórz [Google Cloud Console](https://console.cloud.google.com/) i wybierz/utwórz projekt.
2. Włącz **Google Drive API** w tym projekcie.
3. Skonfiguruj **Google Auth Platform** (Branding, Audience). Dla testu z kontem osobistym wybierz `External` i dodaj swój adres do **Test users**; w organizacji Google Workspace możliwa jest opcja `Internal`.
4. W **Google Auth Platform → Clients** utwórz klienta OAuth typu **Desktop app**.
5. Pobierz JSON i zapisz go jako `credentials.json` obok skryptu.
6. Przy pierwszym uruchomieniu skrypt otworzy przeglądarkę, poprosi o zgodę na **odczyt Google Drive** i zapisze `token.json`. W kolejnych uruchomieniach token jest wykorzystywany ponownie albo odświeżany.

**Ważne:** aplikacja typu `External` w stanie `Testing` zwykle dostaje refresh token z ważnością **7 dni**. Później ponowna autoryzacja może wymagać przeglądarki. Dla stabilnej eksploatacji (zwłaszcza na serwerze Linux bez GUI) należy odpowiednio skonfigurować publikację / polityki OAuth. Skrypt przy nieważnym tokenie próbuje ponownie uruchomić logowanie.

### Jak znaleźć ID folderu?

Dla adresu:

`https://drive.google.com/drive/folders/ABC123xyz`

ID folderu to `ABC123xyz`. Konto użyte w OAuth musi mieć dostęp do całej zawartości folderu. Obsługiwane są także foldery z dysków współdzielonych, o ile konto ma uprawnienia.

## 3. Test: samo pobranie folderu

```bash
python opus_backup.py download --folder-id ABC123xyz --output-dir ./pobrane_test
```

Wynik przykładowy:

```text
pobrane_test/
└── NazwaFolderuZGoogleDrive/
    ├── dokument.docx
    ├── lista.xlsx
    ├── zdjęcie.jpg
    └── Podfolder/
        └── inny_plik.pdf
```

Skrypt nie nadpisuje istniejącego folderu docelowego — do kolejnego testu wybierz nowe `--output-dir` albo ręcznie usuń stary wynik.

### Opcjonalnie: test ZIP bez połączenia SFTP

```bash
python opus_backup.py archive --folder-id ABC123xyz --output-dir ./archiwa --format zip
```

Wariant TAR.GZ:

```bash
python opus_backup.py archive --folder-id ABC123xyz --output-dir ./archiwa --format tar.gz
```

## 4. Przygotuj połączenie SFTP

Preferowane uwierzytelnianie to **klucz SSH**. Serwer musi być wcześniej zapisany w `~/.ssh/known_hosts`; skrypt **nie akceptuje automatycznie nieznanego klucza serwera**.

W systemowym terminalu na komputerze docelowym możesz wykonać pierwsze połączenie np.:

```bash
ssh -p 22 backup@sftp.example.com
```

Przed zaakceptowaniem nowego klucza porównaj wyświetlony odcisk (fingerprint) z wartością podaną przez administratora serwera. W systemie Windows używaj OpenSSH (wbudowanego w nowoczesne systemy Windows); alternatywnie wskaż własny plik `--known-hosts`.

Przykładowe dane połączenia: `sftp.example.com`, port `22`, użytkownik `backup`, katalog docelowy `/home/backup/drive-archives`. Katalog zostanie w razie potrzeby utworzony, jeśli konto SFTP ma uprawnienia. **Ścieżki po stronie serwera mają składnię Linux/POSIX (`/`) nawet wtedy, gdy skrypt działa na Windows.**

**Windows (PowerShell) — klucz SSH:**

```powershell
$env:SFTP_HOST = "sftp.example.com"
$env:SFTP_USER = "backup"
$env:SFTP_KEY_FILE = "$HOME\.ssh\id_ed25519"

python opus_backup.py run --folder-id ABC123xyz --remote-dir /home/backup/drive-archives --keep-archive-dir .\archiwa
```

**Linux — klucz SSH:**

```bash
export SFTP_HOST="sftp.example.com"
export SFTP_USER="backup"
export SFTP_KEY_FILE="$HOME/.ssh/id_ed25519"

python3 opus_backup.py run --folder-id ABC123xyz --remote-dir /home/backup/drive-archives --keep-archive-dir ./archiwa
```

Jeśli używasz agenta SSH ze skonfigurowanym kluczem, `SFTP_KEY_FILE` może nie być potrzebny. Przy kluczu z hasłem można ustawić `SFTP_KEY_PASSPHRASE` (albo użyć agenta).

**Alternatywnie: uwierzytelnianie hasłem SFTP.** Ustaw `SFTP_PASSWORD` w zmiennej środowiskowej dla bieżącej sesji; nie umieszczaj hasła w kodzie skryptu:

```powershell
# PowerShell
$env:SFTP_PASSWORD = "WPISZ_HASLO"
```

```bash
# Linux (ostrożnie: ustawianie sekretów w historii poleceń może być ryzykowne)
read -rs SFTP_PASSWORD && export SFTP_PASSWORD
```

Wszystkie parametry hosta można też przekazać wprost do CLI:

```bash
python opus_backup.py run --folder-id ABC123xyz --host sftp.example.com --port 22 --user backup --remote-dir /home/backup/drive-archives
```

`--keep-archive-dir` jest opcjonalne. Gdy go nie podasz, pliki tymczasowe są sprzątane po wykonaniu lub błędzie; tylko archiwum na SFTP pozostaje po sukcesie. Gdy go podasz, lokalne archiwum jest zapisywane **przed wysłaniem**, więc przy błędzie SFTP nadal masz kopię do ręcznego wykorzystania.

## 5. Pozostałe opcje i bezpieczeństwo

```bash
python opus_backup.py --help
python opus_backup.py run --help
python opus_backup.py --verbose download --folder-id ABC123xyz --output-dir ./pobrane_test
```

- `--format zip|tar.gz` — format kompresji w trybach `archive` i `run` (domyślnie ZIP).
- `--credentials` oraz `--token` — alternatywne ścieżki do plików OAuth.
- `--skip-unsupported` — pomija skróty Google Drive oraz nieobsługiwane typy dokumentów i raportuje liczbę pominiętych elementów. Bez tej flagi skrypt **przerywa operację**, zamiast produkować niepełną kopię.
- `--known-hosts` — dodatkowy plik z zaufanymi kluczami hostów SSH.
- `--verbose` — szczegółowe logowanie; ten przełącznik wpisz **przed** nazwą komendy (`download`, `archive`, `run`).

Google Docs, Google Sheets i Google Slides są eksportowane odpowiednio do **DOCX**, **XLSX**, **PPTX**. Rysunki Google eksportowane są do PNG, Apps Script do JSON. Zwykłe pliki zachowują swój format. Google ogranicza `files.export` do **10 MB wyeksportowanej zawartości**; w razie przekroczenia limitu operacja kończy się błędem. Skróty i typy takie jak Google Forms nie są domyślnie pobierane. Pliki Google mogą zmieniać się podczas pobierania — nie jest to atomowy snapshot Dysku.

Nazwy plików zawierające znaki niedozwolone w Windows są normalizowane. Jeśli dwie nazwy wskazywałyby tę samą ścieżkę (np. `A.txt` i `a.txt`), skrypt przerywa działanie. Foldery puste są zachowywane. Pobieranie blokowe ogranicza wykorzystanie pamięci RAM, ale wymaga na dysku miejsca na pobrany folder i archiwum.

**Ochrona danych:** nigdy nie publikuj `credentials.json`, `token.json`, prywatnego klucza SSH ani archiwów z wrażliwą zawartością. Przykładowy `.gitignore` wyklucza pliki OAuth. W przypadku danych wrażliwych pamiętaj, że SFTP szyfruje transmisję, ale nie szyfruje archiwum w spoczynku po stronie serwera. W razie potrzeby dodaj szyfrowanie archiwum (np. `age` lub GPG) przed wysłaniem.


## Ograniczenia wersji

Nie zaimplementowano wznowienia transferu po awarii, przyrostowej synchronizacji, kryptograficznej weryfikacji zawartości na zdalnym serwerze ani obsługi skrótów Google Drive. Każde uruchomienie od nowa pobiera całą zawartość źródła. Duże foldery wymagają odpowiedniej przestrzeni dyskowej. Do regularnej automatyzacji na serwerze bez GUI należy osobno zaplanować stabilny sposób uwierzytelniania Google OAuth.
