(in progress...)

# PPTX-Video-EDITOR
PPTX Video EDITOR (Canva MCP support)

PPTX full elements view: <br>

<img width="1920" height="1779" alt="1-2" src="https://github.com/user-attachments/assets/bcec7b7a-eb85-4e0e-a630-eba20499b0b7" />
 <br>

PPTX simple montage with transitions view: <br>

<img width="1917" height="1155" alt="wymarzona klasa-uproszczony" src="https://github.com/user-attachments/assets/fe5ab69c-27b5-4278-ac78-8d02e04460b0" /> <br>

Transitions PowerPoint TEST: <br>

(Some transitions from PowerPoint are missing—they have been replaced with “FADE” transitions, which appear as black transitions on the timeline) <br>

https://github.com/user-attachments/assets/aab085be-285f-4702-b185-7d72ad6d7ee8

Animations:

https://github.com/user-attachments/assets/d0796ef5-d777-449a-b8de-2b148173eaf0


<img width="1920" height="1160" alt="3" src="https://github.com/user-attachments/assets/abadcf0f-ca53-48ea-b538-e13b0d2e1cab" />

<img width="1920" height="1197" alt="4" src="https://github.com/user-attachments/assets/b202fb6a-bf53-4a4a-9fa3-c5f77e8e6b1a" />

<img width="466" height="614" alt="5" src="https://github.com/user-attachments/assets/ad73a2c4-5583-4eb7-8026-3fcdd75c98c9" />

<img width="448" height="1404" alt="7" src="https://github.com/user-attachments/assets/dab11d03-d13a-4e31-a056-fcc1973b5ba6" />

<img width="642" height="497" alt="8" src="https://github.com/user-attachments/assets/a27f3e56-92d3-4d15-96fd-d1f339628909" />

<img width="1920" height="1162" alt="9" src="https://github.com/user-attachments/assets/6153091b-73c9-4bc2-a9e7-eca2dabb3fb0" />


# PPTX Video Editor 0.209

Warstwowy edytor wideo i prezentacji (PyQt6 + FFmpeg) umożliwiający import plików **PowerPoint (.pptx)** jako edytowalnych warstw na osi czasu, import projektów z **Canva** (z automatycznym podziałem wideo na klipy per strona), montaż, animacje, klatki kluczowe oraz eksport do **MP4**.

> ⚠️ **UWAGA!** Przy wczytywaniu plików PPTX lub przełączeniu na **2. "Montaż / Przejścia"** jest **OPÓŹNIENIE – poczekaj chwilę.**  
> W tym czasie program renderuje warstwy slajdów (np. przez Microsoft PowerPoint COM) albo spłaszcza warstwy do podglądu montażowego i wykrywa przejścia. Nie zamykaj okna, dopóki operacja się nie zakończy.


---

## Spis treści
1. [Wymagania i instalacja](#wymagania-i-instalacja)
2. [Konfiguracja Canva (Developer Portal, `.env`, backend i logowanie)](#konfiguracja-canva)
3. [Opis interfejsu – przyciski, checkboxy, suwaki i skróty](#opis-interfejsu)
4. [Limity i ograniczenia (PPTX oraz Canva)](#limity-i-ograniczenia)
5. [Dodatkowe funkcje i zachowanie edytora](#dodatkowe-funkcje-i-zachowanie-edytora)
6. [Pełna lista obsługiwanych animacji obiektów](#pełna-lista-obsługiwanych-animacji-obiektów-parametry--3-edycja-animacji)
7. [Raport zgodności PPTX](#raport-zgodności-pptx-pptx_coveragepy)
8. [Pliki robocze i repozytorium (`.gitignore`)](#pliki-robocze-i-repozytorium-gitignore)
9. [Legenda kolorów na osi czasu, synchronizacja trybów i szczegóły techniczne](#legenda-kolorów-na-osi-czasu-synchronizacja-trybów-i-szczegóły-techniczne)

---

<a name="wymagania-i-instalacja"></a>
## 1. Wymagania i instalacja

### Wymagane oprogramowanie
1. **Python 3.10+** (zalecany Python 3.11 / 3.12 na Windows).
2. **FFmpeg + FFprobe** (`ffmpeg.exe` oraz `ffprobe.exe` w tym samym folderze).
   - Program automatycznie szuka `ffmpeg.exe` w kolejności:
     - w `PATH` systemu,
     - obok pliku `Main-V0-209-AGY-OK.py` (lub pliku `.exe`),
     - w podfolderze `bin/` lub `ffmpeg/bin/`.
   - W razie potrzeby możesz też wskazać plik ręcznie przyciskiem **`Wybierz ffmpeg.exe`** na górnym pasku.
3. **Microsoft PowerPoint (opcjonalnie, zalecane na Windows)**  
   - Pozwala korzystać z domyślnego importera **PowerPoint COM** (`pptx_com_importer.py`), który renderuje kształty, tabele, wykresy, SmartArt i obiekty OLE w skali **1:1** dokładnie tak, jak w PowerPointcie.
   - Gdy brak PowerPointa (lub odznaczysz checkbox `PowerPoint COM`), program używa wbudowanego importera **Python/XML/PIL**.
4. **Konto Canva + własna aplikacja w Canva Developers** (opcjonalnie – tylko jeśli chcesz korzystać z przycisku importu z Canva; lokalny serwer `canva_backend.py` działa na samej bibliotece standardowej Pythona bez dodatkowych pakietów).

### Struktura plików projektu
Upewnij się, że następujące pliki leżą **obok siebie w jednym folderze**:
- `Main-V0-209-AGY-OK.py` – główny program edytora
- `pptx_com_importer.py` – importer warstwowy przez PowerPoint COM
- `pptx_coverage.py` – analiza zgodności i raport struktury PPTX
- `canva_integration.py` – klient MCP/REST do Canva i podział MP4 na strony
- `canva_backend.py` – lokalny serwer OAuth 2.0 + PKCE (`127.0.0.1:8765`)
- `.env.example` – wzór pliku z kluczami Canva (do skopiowania jako `.env`)
- `Edytor_start.bat` – skrót startowy na Windows
- `ffmpeg.exe` i `ffprobe.exe` (w tym katalogu, w `bin/` albo w `PATH`)

### Instalacja bibliotek Pythona

Uruchom terminal / CMD w folderze programu i zainstaluj wymagane pakiety:

```bash
pip install PyQt6 PyQt6-Multimedia python-pptx pillow lxml numpy
```

**Pakiety dodatkowe (zalecane):**
- Do obsługi PowerPoint COM na Windows (wybierz jeden, zalecany `pywin32`):
  ```bash
  pip install pywin32
  ```
  *(alternatywnie działa także `comtypes`)*
- Do rasteryzacji obrazków SVG w imporcie Python/XML (zależnie od wersji PyQt6):
  `PyQt6` zawiera zazwyczaj `PyQt6.QtSvg`, w razie braku można doinstalować:
  ```bash
  pip install cairosvg
  ```
- Do eksportu raportu zgodności PPTX do PDF (w `pptx_coverage.py`):
  ```bash
  pip install reportlab
  ```

### Uruchomienie edytora
- Z terminala:
  ```bash
  python Main-V0-209-AGY-OK.py
  ```
- Lub na Windows przez dwuklik w plik **`Edytor_start.bat`** *(nie zamykaj czarnego okna konsoli w trakcie działania programu – widać w nim logi diagnostyczne, które trafiają też do `debug.log`)*.

---

<a name="konfiguracja-canva"></a>
## 2. Konfiguracja Canva (klucze `.env`, backend i import)

Edytor **nie przechowuje w swoim kodzie `CANVA_CLIENT_SECRET`**. Cała autoryzacja OAuth 2.0 + PKCE (S256) odbywa się lokalnie przez serwer **`canva_backend.py`** działający wyłącznie na `127.0.0.1:8765` (każde połączenie spoza `localhost` dostaje kod `403`). Edytor pobiera z backendu wyłącznie tymczasowy `access_token`.

### Krok 1: Utworzenie aplikacji i kluczy w Canva Developers
1. Wejdź na stronę **[https://www.canva.com/developers](https://www.canva.com/developers)** i zaloguj się na swoje konto Canva.
2. Przejdź do sekcji aplikacji (**Your integrations / Create an app**).
3. Jako typ integracji wybierz **Outside Canva** *(integracja zewnętrzna / Public lub Private app, nie Service app)*.
4. W zakładce ustawień uwierzytelniania (**Authentication / OAuth**):
   - W sekcji **Redirect URLs** dodaj **dokładnie** taki adres (bez końcowego ukośnika):
     ```text
     http://127.0.0.1:8765/callback
     ```
   - Skopiuj wygenerowane dane:
     - **`Client ID`** (`CANVA_CLIENT_ID`)
     - **`Client Secret`** (`CANVA_CLIENT_SECRET`) *(kliknij Generate secret, jeśli jeszcze go nie ma)*.
5. W sekcji **Scopes (Uprawnienia)** włącz wszystkie zakresy, których używa backend i integracja:
   - `design:content:read` – odczyt zawartości projektu
   - `design:content:write` – wymagane przez narzędzia transakcyjne/MCP Canva
   - `design:meta:read` – wyszukiwanie projektów, tytuły, miniaturki, strony
   - `asset:read` – odczyt metadanych zasobów (nazwy wideo/audio/obrazów)
   - `asset:write` – zapis/upload zasobów
   - `brandtemplate:meta:read` – odczyt metadanych szablonów marki
   - `brandtemplate:content:read` – odczyt zawartości szablonów marki
   - `profile:read` – podstawowy odczyt profilu zalogowanego użytkownika
   > **Uwaga:** Jeśli któryś z powyższych zakresów nie jest włączony w Developer Portal, Canva odrzuci autoryzację lub serwer MCP nie udostępni części danych (np. `read-design` / `get-assets`).
6. Jeśli w portalu dostępny jest przełącznik **Canva MCP / REST APIs**, upewnij się, że oba są włączone.

### Krok 2: Zapisanie kluczy w pliku `.env`
1. Skopiuj plik `.env.example` (znajdujący się obok `canva_backend.py` i `Main-V0-209-AGY-OK.py`) i zmień nazwę kopii na **`.env`**.
2. Otwórz `.env` w Notatniku i uzupełnij własne klucze z Developer Portal:
   ```env
   CANVA_CLIENT_ID=twoj_canva_client_id
   CANVA_CLIENT_SECRET=twoj_canva_client_secret
   CANVA_REDIRECT_URI=http://127.0.0.1:8765/callback
   ```
   *(Plik `.env` jest dodany do `.gitignore`, więc klucze nie trafią do repozytorium GitHub).*

### Krok 3: Uruchamianie lokalnego backendu Canva
Backend nie wymaga żadnych dodatkowych paczek z `pip`.
1. Otwórz terminal w katalogu programu i sprawdź poprawność konfiguracji:
   ```bash
   python canva_backend.py --check
   ```
2. Uruchom serwer backendu:
   ```bash
   python canva_backend.py
   ```
   Pozostaw to okno uruchomione w tle podczas pracy z Canva.

### Krok 4: Logowanie w Canva przez przeglądarkę (WWW)
1. Gdy `canva_backend.py` działa, otwórz w przeglądarce adres:
   ```text
   http://127.0.0.1:8765
   ```
2. Kliknij niebieski przycisk **`Zaloguj do Canva`**.
3. Przeglądarka przekieruje Cię na stronę `canva.com` – zaloguj się i zaakceptuj uprawnienia (`scopes`).
4. Po powrocie na `http://127.0.0.1:8765/callback` zobaczysz komunikat **„Zalogowano do Canva”**. Token zapisze się lokalnie w pliku `.canva_token.json` i będzie automatycznie odświeżany przez backend, gdy wygaśnie (`refresh_token`).
5. Od teraz **nie musisz ręcznie wklejać żadnego tokena** – edytor sam pobierze go z `http://127.0.0.1:8765/token` *(ewentualnym zapasowym źródłem jest zmienna środowiskowa `CANVA_ACCESS_TOKEN`)*.

### Krok 5: Import projektu z Canva do edytora
1. W uruchomionym edytorze kliknij na górnym pasku przycisk **`Canva: MP4 - podziel na klipy AUTO`**.
2. W oknie wyszukiwania wpisz:
   - fragment tytułu projektu z Canva (np. `intro`, `film1`), **ALBO**
   - bezpośrednio **ID projektu** z adresu URL Canva (zaczyna się od `DA...`), **ALBO**
   - cały **link do projektu Canva**.
3. Jeśli wyszukiwałeś po nazwie, wybierz właściwy projekt z listy.
4. Edytor automatycznie:
   - pobierze listę stron oraz metadane nazw mediów/tytułu,
   - wyeksportuje każdą stronę osobno jako MP4, aby zmierzyć jej rzeczywisty czas trwania,
   - wyeksportuje cały film MP4 jednorazowo i dopasuje klatka po klatce dokładne granice cięć (uwzględniając przejścia Canvy),
   - utworzy **wyciszoną ścieżkę wideo** pociętą na osobne klipy per strona (wspólny plik źródłowy z odpowiednim `trim_start`) oraz **osobną ścieżkę audio WAV** na torze `AUDIO` (pomijając strony bez dźwięku).

---

<a name="opis-interfejsu"></a>
## 3. Opis interfejsu – przyciski, checkboxy, suwaki i skróty

### A. Górny pasek narzędzi (`Narzędzia`)
| Element | Typ | Działanie |
|---|---|---|
| **Otworz PPTX** | Przycisk | Otwiera prezentację `.pptx` i rozbija slajdy na warstwy na osi czasu. Można też upuścić plik `.pptx` myszką na okno programu. |
| **Importuj media** | Przycisk | Wstawia w miejscu głowicy pliki wideo (`.mp4`, `.mov`, `.mkv`, `.avi`, `.webm`, `.wmv`, `.flv`, `.3gp`, `.m4v`, `.mpeg`, `.mpg`), audio (`.mp3`, `.wav`, `.m4a`, `.aac`, `.ogg`, `.flac`, `.opus`, `.wma`, `.ac3`, `.aif`, `.aiff`, `.pcm`, `.ape`, `.mid`) oraz obrazy (`.png`, `.jpg`, `.jpeg`, `.gif`, `.webp`, `.bmp`, `.svg`, `.tif`, `.tiff`, `.ico`, `.jxl`, `.avif`). |
| **Canva: MP4 - podziel na klipy AUTO** | Przycisk | Wyszukuje projekt w Canva, mierzy czasy stron, pobiera MP4 i automatycznie dzieli go na klipy wideo oraz audio na osi. |
| **📋 Kopiuj** | Przycisk (`Ctrl+C`) | Kopiuje zaznaczone klipy do schowka wewnętrznego. |
| **✂ Wytnij** | Przycisk (`Ctrl+X`) | Kopiuje zaznaczone klipy i usuwa je z osi czasu. |
| **📋 Wklej** | Przycisk (`Ctrl+V`) | Wkleja skopiowane klipy w miejscu głowicy (obsługuje również wklejenie nowego obrazu bezpośrednio ze schowka systemowego Windows). |
| **✂ Potnij (S)** | Przycisk (`S`) | Rozcina klip (oraz połączone z nim audio/wideo) w aktualnej pozycji głowicy. |
| **❄ Stopklatka 3s (F)** | Przycisk (`F`) | Wstawia w miejscu głowicy 3-sekundowy klip ze stopklatką wyciętą z bieżącej klatki wideo. |
| **T Tekst (5s)** | Przycisk (`T`) | Dodaje w miejscu głowicy nowy 5-sekundowy klip tekstowy na ścieżkę `TEKST` i otwiera zakładkę `Tekst`. |
| **Zapisz projekt** | Przycisk | Zapisuje projekt do pliku `.json` (w tym stan Timeline 1, Timeline 2, znaczniki i ustawienia). |
| **Wczytaj projekt** | Przycisk | Wczytuje zapisany wcześniej plik `.json` projektu. |
| **✕ Zamknij projekt** | Przycisk | Pyta o zapisanie zmian i czyści obszar roboczy do pustego projektu. |
| **Projekt – Ustawienia** | Przycisk | Okno zmiany rozdzielczości projektu (gotowe presety: 4K UHD, 4K DCI, QHD, 2K DCI, Full HD, HD, 540p, 480p, 360p, 240p, 144p, pionowe 9:16, kwadrat 1:1, portret 4:5 lub własne wymiary) oraz FPS. |
| **Eksportuj MP4** | Przycisk | Otwiera okno ustawień eksportu MP4 i uruchamia renderowanie w osobnym wątku (z paskiem postępu, ETA i przyciskiem `Anuluj`). |
| **PL / EN (PL)** | Przycisk | Przełącza język całego interfejsu między polskim a angielskim. |
| **Wybierz ffmpeg.exe** | Przycisk | Pozwala ręcznie wskazać plik `ffmpeg.exe` na dysku. |
| **DIAGNOZA PPTX** | Checkbox | Gdy zaznaczony, otwarcie pliku `.pptx` zapisuje szczegółowy raport XML i struktury do pliku tekstowego `DIAGNOZA_<nazwa>.txt` w katalogu programu (obok `debug.log`). |
| **PowerPoint COM** | Checkbox | Domyślny tryb na Windows (aktywny, gdy wykryty MS PowerPoint + `pywin32`/`comtypes`): renderuje elementy 1:1 przez PowerPoint COM. Odznaczenie przełącza na importer Python/XML. |


---

### B. Okno podglądu (`Podglad`) i sterowanie odtwarzaniem
- **Nagłówek nad podglądem:**
  - **`CTRL + przesun obraz`** *(napis)* – pojawia się przy powiększeniu podglądu (`zoom > 1.0x`), przypomina o przesuwaniu powiększonego obrazu myszką przy wciśniętym `Ctrl`.
  - **`FIT - podglad`** *(przycisk)* – przywraca powiększenie treści podglądu do `1.0x` (bez zmiany rozmiaru okna programu).
  - **`FULL (F5)`** *(przycisk / `F5`)* – uruchamia pełnoekranowy odtwarzacz z własnym paskiem czasu i kontrolkami.
- **Prawa kolumna obok podglądu (dotyczy wyłącznie głośności odsłuchu w edytorze, nie wpływa na klipy ani eksport):**
  - **Pionowy suwak głośności** (`0–100%` lub `0–30%`) – reguluje głośność podglądu na żywo; nad nim widoczna jest górna skala (`100%` / `30%`), a obok suwaka bieżący procent. Ściągnięcie na `0%` wycisza podgląd.
  - **`30%`** *(checkbox)* – ogranicza skalę suwaka głośności podglądu do zakresu `0–30%` (włącza się automatycznie przy imporcie PPTX dla ochrony słuchu przy głośnych mediach).
  - **`🔇 WYCISZ`** *(przycisk)* – natychmiast wycisza / odcisza dźwięk w podglądzie (zielony = dźwięk włączony, czerwony = wyciszony).
- **Edycja bezpośrednio w podglądzie:**
  - Kliknięcie zaznacza obiekt na slajdzie (żółta ramka z białymi kwadracikami uchwytów). Przeciąganie zmienia pozycję lub rozmiar.
  - Podwójne kliknięcie tekstu (lub `F2` / `Enter`): dla klipów ze ścieżki `TEKST` otwiera edycję w locie na podglądzie; dla tekstów/tabel z PPTX otwiera okno edycji tekstu lub edytor komórek tabeli; podwójne kliknięcie w puste miejsce tworzy nowy obiekt tekstowy.
  - Kółko myszy nad podglądem przybliża/oddala obraz w punkcie kursora; `Ctrl + LPM` przesuwa powiększony obraz.
  - Dla zaznaczonego animowanego GIF-a w lewym dolnym rogu ramki pojawia się mały przycisk `⏸` / `▶` do zatrzymywania/wznawiania jego animacji.
- **Transport i nawigacja pod podglądem:**
  - **`▶ PLAY` / `⏸ PAUZA`** *(przycisk / `Spacja`)* – uruchamia i wstrzymuje odtwarzanie.
  - **`■ STOP`** *(przycisk)* – zatrzymuje odtwarzanie, cofa głowicę do `0.0s` i przewija oś czasu na początek.
  - **`LoopIN`** *(przycisk)* – ustawia początek pętli odtwarzania/eksportu na aktualnej pozycji głowicy.
  - **`LoopOUT`** *(przycisk)* – ustawia koniec pętli na aktualnej pozycji głowicy.
  - **`✕`** *(przycisk przy Loop)* – czyści ustawioną pętlę `LoopIN–LoopOUT`.
  - **`⏮ Poprzedni klip`** / **`⏭ Nastepny klip`** *(przyciski)* – przenoszą głowicę na początek poprzedniego/następnego klipu wideo lub slajdu.
  - **`Slajd: X / N`** *(etykieta)* – numer aktywnego slajdu/klipu pod głowicą.
  - **`Zoom osi:` (`<`, poziomy suwak, `>`)** – płynna zmiana powiększenia osi czasu (od widoku całości projektu aż do pojedynczych klatek).
  - **`FIT`** *(przycisk)* – dopasowuje skalę osi czasu do całego projektu (lub do zaznaczonych klipów, jeśli jakieś są zaznaczone).
  - **`Prędkość` (`-`, poziomy suwak, `+`, `1.00x`, `R`)** – reguluje prędkość odtwarzania podglądu w zakresie `0.10x – 4.00x` (krok `0.01`, `R` resetuje do `1.00x`).
  - **Licznik czasu (`0.0s / 0 kl. / 0.0s`)** – aktualny czas głowicy, numer klatki i całkowita długość projektu.


---

### C. Odtwarzacz pełnoekranowy (`FULL (F5)`)
Osobne okno pełnoekranowe wyposażone w:
- **Pasek czasu (`FullscreenScrubBar`)** – kliknięcie/przeciąganie przesuwa głowicę, kółko myszy przewija klatka po klatce, widoczny pomarańczowy pas pętli `LoopIN–LoopOUT`, granice slajdów oraz znaczniki z opisami w tooltipach.
- **Suwak `Prędkość`** (`-`, `+`, `R`, `0.10x–4.00x`).
- **Przyciski:** `▶ PLAY`, `⏸ Pauza`, `■ STOP`, `LoopIN`, `LoopOUT`, `✕` (wyczyść pętlę), `⏮ Poprzedni klip`, `⏭ Następny klip`, `🔇 WYCISZ` + suwak głośności `0–100%`, `FIT` (gdy powiększony obraz), `✕ Zamknij (Esc / F5)`.


---

### D. Prawy panel – Zakładki (`Parametry`, `SET`, `Tekst`)

> **Wskazówka:** Każde pole liczbowe w zakładkach `Parametry` i `SET` obsługuje zmianę wartości kółkiem myszy nad polem oraz przeciąganiem lewym przyciskiem myszy w lewo/prawo (z `Shift` szybciej, z `Ctrl` precyzyjniej).

#### 1. Zakładka `Parametry`
- **Parametry klipu** *(każdy wiersz ma przycisk `RESET`)*:
  - **`Start na osi [s]:`** – pozycja początku klipu na osi czasu.
  - **`Czas trwania [s]:`** – długość klipu (audio i wideo są ograniczone do długości oryginału).
  - **`Przytnij/Wydłuż od [s]:`** – przesunięcie lewej krawędzi względem stanu bazowego z chwili zaznaczenia.
  - **`Przytnij/Wydłuż do [s]:`** – przesunięcie prawej krawędzi względem stanu bazowego.
  - **`Głośność:`** (`-60.0` do `+6.0 dB`) – przesuwa całą krzywą głośności klipu w dB z zachowaniem kształtu fade i punktów.
  - **`Fade IN [s]:` / `Fade OUT [s]:`** – czas narastania / wyciszania (dla wideo/obrazu zaciemnienie, dla audio wpisane w krzywą punktów głośności).
  - **`Crossfade [s]:`** *(widoczne dla stykających się par klipów lub przy zaznaczeniu przejścia)* – łączny czas przejścia na styku dwóch sąsiednich klipów.
  - **`Przejście:` + lista kierunków/wariantów** – wybór typu przejścia na styku:
    - Podstawowe: `Brak`, `Przenikanie (Fade)`, `Zoom In`, `Zoom Out`, `Slide / Push (prosty)`, `Dip to Black`, `Dip to White`.
    - `2D` (15 przejść): Wypychanie, Ścieranie, Podział, Odkrywanie, Zakrywanie, Odsłanianie, Szachownica, Żaluzja, Zegar, Wirowanie (kołowe), Losowe pasy, Kształt, Zazębianie, Mignięcie, Rozpraszanie (pikselowe).
    - `3D` (12 przejść): Przełączenie, Przerzucanie, Galeria, Sześcian, Drzwi, Prostokąt, Obracanie, Okno, Przelot, Przewracanie, Diabelski młyn, Przenośnik.
  - **`Animacja:` + przycisk `✕`** – przypisuje animację obiektu z kategorii **WEJŚCIE** (13 efektów), **WYRÓŻNIENIE** (19 efektów) lub **WYJŚCIE** (13 efektów). Poniżej pojawiają się kontekstowo:
    - **`Opcje animacji:`** – kierunek, kształt, liczba ramion/obrotów, stopień oraz przycisk `Kolor`.
    - **`Rozpocznij:`** (`Po kliknięciu`, `Z poprzednią`, `Po poprzedniej`, `Automatycznie`) + przycisk **`START` / `STOP`** (włącza lub wstrzymuje odtwarzanie animacji w podglądzie i eksporcie).
    - **`Czas animacji:`** (`Start:` i `Czas:`) – opóźnienie i czas trwania animacji.
  - **`Szybkość:`** (`0.10x – 4.00x`) – zmienia tempo odtwarzania klipu.
- **`Wybrany punkt głośności`** *(widoczne po kliknięciu kropki na linii głośności klipu audio)*:
  - **`Pozycja w klipie [s]:`**, **`Głośność punktu:` (`dB`)** oraz przycisk **`🗑 Usuń punkt`**.
- **Dolne kontrolki i checkboxy:**
  - **`Ripple: przesuwaj kolejne klipy`** *(checkbox)* – wydłużanie, skracanie lub przeciąganie klipu na tę samą ścieżkę automatycznie przesuwa kolejne klipy (oraz powiązane).
  - **`✂ USUŃ PRZERWY`** *(przycisk)* – usuwa wszystkie przerwy między klipami na aktywnej ścieżce (przesuwa klipy w lewo od `0.0s`). Gdy na aktywnej ścieżce są krótkie przerwy `≤ 1s`, przycisk podświetla się na czerwono z licznikiem `● (N)`.
  - **`↩ UNDO (N)` / `↪ REDO (N)`** *(przyciski)* – cofanie / ponawianie zmian z licznikiem dostępnych kroków.
  - **`DODAJ ZNACZNIK`** *(przycisk)* – stawia znacznik (trójkąt w linijce czasu) w miejscu głowicy.
  - **`LISTA`** *(przycisk)* – otwiera okno `Lista znaczników` (skok `▶`, edycja nazwy, czasu, koloru, dodawanie i usuwanie znaczników).
  - **`HISTORIA`** *(przycisk)* – otwiera numerowaną historię wszystkich zmian; kliknięcie wybranego wpisu cofa projekt do stanu sprzed tej edycji.
  - **`PRZESUŃ przy WSTAWIANIU`** *(checkbox)* – przy wklejaniu (`Ctrl+V`), wstawianiu stopklatki (`F`), tekstu (`T`) i imporcie mediów rozsuwa istniejące klipy w prawo (gdy wyłączony: wstawia na wolną lub nowo utworzoną ścieżkę).
  - **`klip opis`** *(checkbox)* – pokazuje/ukrywa czarne ramki z nazwą i czasem trwania na klipach osi czasu.
  - **`nazwa przejścia`** *(checkbox)* – pokazuje/ukrywa etykiety z nazwą przejścia bezpośrednio na markerach przejść na osi czasu.
  - **`przerwa mruganie`** *(checkbox)* – włącza/wyłącza etykiety długich przerw `(X.Xs)` na osi czasu.
  - **`przerwa mruganie RED`** *(checkbox)* – włącza/wyłącza czerwone mrugające ostrzeżenia dla krótkich przerw (`≤ 1.0s`).
  - **`Log fade`** oraz **`S-curve`** *(checkboxy, widoczne po zaznaczeniu klipu audio)* – przełączają kształt krzywej wyciszania/narastania (odznaczenie obu przywraca przebieg liniowy).

#### 2. Zakładka `SET`
Służy do kadrowania oraz animowania transformacji obrazu/wideo za pomocą klatek kluczowych.
- **`Klatki kluczowe`:**
  - **`⏱ Auto-klatki kluczowe (zapamiętuj w klatce)`** *(checkbox)* – każda zmiana suwaka/pola automatycznie tworzy lub aktualizuje klatkę kluczową w pozycji głowicy.
  - **`◀`** *(przycisk)* – skok do poprzedniej klatki kluczowej.
  - **`◆` / `◇`** *(przycisk)* – dodaje lub usuwa klatkę kluczową w bieżącej klatce.
  - **`▶`** *(przycisk)* – skok do następnej klatki kluczowej.
  - **`🗑 Wyczyść`** *(przycisk)* – usuwa wszystkie klatki kluczowe z klipu.
  - **`↺ Reset`** *(przycisk)* – przywraca wszystkie parametry `SET` do wartości domyślnych.
  - **Pasek klatek kluczowych** – mini-oś z diamentami klatek kluczowych i niebieską głowicą (klik/przeciąganie przewija po klipie).
- **`Przekształć`** *(każdy parametr ma przycisk `↺`)*:
  - **`Położenie:`** (`X`, `Y`), **`Zakotwiczenie:`** (`X`, `Y`), **`Zoomowanie:`** (`%`), **`Obrót:`** (`°`).
- **`Kadrowanie`:** **`Lewo:`**, **`Prawo:`**, **`Góra:`**, **`Dół:`** (`%`).
- **`Pokaż wektor ruchu i zoomu w podglądzie`** *(checkbox)* – rysuje w podglądzie ścieżkę ruchu, punkt zakotwiczenia i docelową ramkę zoomu.

#### 3. Zakładka `Tekst`
Aktywna dla klipów ze ścieżki `TEKST` (przycisk `↺` w nagłówku resetuje cały styl; każdy wiersz ma własny reset `↺`):
- **`Nazwa warstwy:`**, **`Tekst źródłowy:`** *(pole automatycznie rośnie podczas pisania)*.
- **`Czcionka:`** *(z podglądem kroju pisma na liście)*, **`Styl czcionki:`** (`Regular`, `Bold`, `Italic`, `Bold Italic`), **`Rozmiar czcionki:`**, **`Wyrównanie:`** (`Lewo`, `Środek`, `Prawo`, `Wyjustowane`).
- Typografia: **`Światło:`**, **`Kerning metryczny:`**, **`Ligatury:`**, **`Interlinia:`**, **`Przesunięcie linii bazowej:`**, **`Sztuczne pogrubienie:`**, **`Sztuczna kursywa:`**, **`Wielkość liter:`** (`Normalny`, `Wersaliki`, `Kapitaliki`), **`Podkreślenie:`**, **`Strikethrough:`**, **`Szerokość pola tekstowego:`**, **`Wysokość pola tekstowego:`**, **`Tekst pionowy:`**.
- **`Wypełnienie:`** *(checkbox)*, **`Kolor wypełnienia:`**, **`Typ wypełnienia:`** (`Jednolite` / `Gradient liniowy`), **`Początek gradientu:`**, **`Koniec gradientu:`**, **`Kąt gradientu:`**.
- **`Obrys:`** i **`Obrys 2:`** *(checkbox, kolor, szerokość, typ: `Zewnętrzny` / `Środkowy` / `Wewnętrzny`)*.
- **`Tło:`** *(checkbox, kolor, krycie %, rozmiar marginesu, promień narożnika)*.
- **`Cień:`** *(checkbox, kolor, krycie %, kąt, odległość, rozmiar, rozmycie)*.


---

### E. Oś czasu (`OS CZASU`) i jej 3 tryby
Nad osią czasu znajdują się przełączniki trybu pracy:
1. **`1. Slajdy / PPTX`** – pełna edycja warstw PPTX (tło, kształty, obrazy, teksty, tabele, wideo, audio) oraz edycja pozycji/rozmiaru obiektów w podglądzie.
2. **`2. Montaż / Przejścia`** – spłaszcza złożone warstwy każdego slajdu PPTX do pojedynczej ścieżki `WIDEO 1` + osobnych ścieżek `TEKST` + ścieżek `AUDIO`, co ułatwia nakładanie przejść na stykach slajdów. Dla zwykłych projektów nie-PPTX zachowuje oryginalne ścieżki bez spłaszczania.
   - Przycisk **`⟳ Przelicz z Slajdów`** *(widoczny w trybie 2 dla PPTX)* – ręcznie przelicza na nowo spłaszczone klipy z Timeline 1 z zachowaniem ustawionych przejść.
3. **`3. Edycja ANIMACJI`** – otwiera dedykowaną oś czasu dla animacji bieżącego slajdu (lub jednego zaznaczonego elementu). Kolor przycisku informuje o stanie:
   - **Niebieski** – brak animowanych obiektów na bieżącym slajdzie,
   - **Pomarańczowy** – na bieżącym slajdzie są animowane elementy (klik otworzy oś wszystkich animowanych elementów slajdu),
   - **Zielony** – zaznaczono dokładnie 1 animowany element albo tryb 3 jest aktywny.

**Operacje myszą na osi czasu:**
- **Nagłówki ścieżek (lewa strona):** przyciski **`▲` / `▼`** (przesuwają ścieżkę w górę/dół), kłódka **`🔓` / `🔒`** (włącza/wyłącza całą ścieżkę w podglądzie i eksporcie), przeciąganie dolnej krawędzi ścieżki zmienia jej wysokość, **PPM** otwiera menu ścieżki (dodaj/usuń ścieżkę, włącz/wyłącz, ustaw jako aktywną, odwróć kolejność ścieżek).
- **Klip i przejścia:** chwytanie brzegów przycina długość, klik w linię audio dodaje punkt głośności, **klik / `Ctrl+klik` / `Shift+klik` w kwadrat przejścia** zaznacza przejście (przeciągnięcie zmienia długość, `Delete` usuwa przejście). Pomarańczowo-biały prostokąt z **`!`** ostrzega przed przypadkową nakładką `Fade` + `Crossfade` w tym samym miejscu.
- **Klawisz `Ctrl+A`:** w podglądzie zaznacza wszystkie edytowalne elementy slajdu; na osi czasu zaznacza wszystkie klipy aktywnej ścieżki (lub całego projektu, jeśli nic nie było zaznaczone).


---

### F. Okno ustawień eksportu (`Eksport MP4 – Ustawienia`)
- **Checkbox `Eksportuj tylko zaznaczony fragment LoopIN–LoopOUT`** *(gdy ustawiona jest pętla)* – pozwala wyeksportować tylko zaznaczony fragment zamiast całego filmu.
- **Tryb eksportu (przyciski radio):**
  - **`Standardowy (jakość)`** – kodowanie jakościowe (`CRF`) z orientacyjnym szacowaniem rozmiaru pliku.
  - **`WIELKOŚĆ PLIKU (limit MB)`** – pozwala wpisać **`Max wielkość pliku:`** (`MB`), kliknąć **`Dopasuj bitrate do limitu MB`** lub ustawić **`Bitrate wideo:`** (`kbps`) ręcznie (eksport 2-pass `libx264`).
- **Parametry obrazu i dźwięku:** **`Rozdzielczość:`** (presety lub własna), **`Wymiary (Szer. × Wys.):`**, **`Ilość klatek (FPS):`** (`24–60` lub własne), **`Jakość audio:`** (`64–320 kbps AAC`).
- **`ZAPISZ` / `Anuluj`** – zatwierdza parametry i przechodzi do wyboru nazwy pliku `.mp4`.


---

### G. Najważniejsze skróty klawiszowe
| Skrót | Działanie |
|---|---|
| `Spacja` | Play / Pauza |
| `S` | Potnij klip (i połączone audio/wideo) w głowicy |
| `F` | Wstaw stopklatkę 3s w głowicy |
| `T` | Dodaj klip tekstowy 5s na ścieżkę `TEKST` |
| `Delete` / `Backspace` | Usuń zaznaczone klipy / przejścia / punkt głośności (albo pustą aktywną ścieżkę) |
| `Ctrl+C` / `Ctrl+X` / `Ctrl+V` | Kopiuj / Wytnij / Wklej w głowicy |
| `Ctrl+Z` / `Ctrl+Shift+Z` (`Ctrl+Y`) | Cofnij / Ponów |
| `Ctrl+A` | Zaznacz wszystko (na osi albo w podglądzie) |
| `F5` / `Esc` | Pełnoekranowy podgląd (`Esc` zamyka pełny ekran lub edycję inline) |
| `F2` / `Enter` | Edycja zaznaczonego tekstu lub tabeli w podglądzie |
| `Strzałka Lewo` / `Prawo` | Przesuń głowicę o 1 klatkę (lub przesuń zaznaczony obiekt w podglądzie o `1 px`, z `Shift` o `10 px`) |
| `Strzałka Góra` / `Dół` | Skocz do początku/końca sąsiedniego klipu |

---

### H. Menu kontekstowe (PPM – prawy przycisk myszy) na osi czasu

#### 1. PPM na nagłówku ścieżki (lewa kolumna z nazwą ścieżki)
- **`🔒 Wyłącz ścieżkę (wyszarz)` / `🔓 Włącz ścieżkę`** – wycisza/ukrywa całą ścieżkę w podglądzie oraz wyklucza ją z eksportu MP4.
- **`✓ Ustaw jako aktywną`** – oznacza ścieżkę jako aktywną (np. dla przycisku `✂ USUŃ PRZERWY` lub wklejania).
- **`▲ Przenieś ścieżkę w górę` / `▼ Przenieś ścieżkę w dół`** – przesuwa ścieżkę o jeden poziom w obrębie swojego typu (`TEKST`, `WIDEO` lub `AUDIO`).
- **`⇅ Odwróć kolejność ścieżek`** – odwraca kolejność wszystkich ścieżek na osi.
- **`+ Dodaj ścieżkę TEKST` / `+ Dodaj ścieżkę WIDEO` / `+ Dodaj ścieżkę AUDIO`** – tworzy nową ścieżkę wybranego typu.
- **`− Usuń tę ścieżkę`** – usuwa wybraną ścieżkę *(jeśli zawiera klipy, program pyta o potwierdzenie)*.

#### 2. PPM na klipie (oraz na linii/punkcie głośności)
- **Dla punktów i linii głośności (klipy audio):**
  - `➕ Dodaj punkt głośności tutaj` *(gdy kliknięto w żółtą linię głośności)*
  - `🗑 Usuń punkt głośności (Del)` *(gdy kliknięto w punkt głośności)*
  - `🗑 Usuń wszystkie punkty głośności` *(czyści ręczne punkty, zachowując kształt fade)*
- **Operacje na klipie:**
  - `📋 Kopiuj (Ctrl+C)`, `📋 Wklej w głowicy (Ctrl+V)`, `✂ Wytnij (Ctrl+X)`, `🗑 Usuń (Del)`
  - `🔄 Zamień… (wybierz plik z dysku)` – podmienia plik źródłowy klipu na inny plik tego samego typu z dysku, zachowując pozycję na osi, ścieżkę, prędkość, przejścia i powiązania.
  - `✂ Potnij w miejscu głowicy (S) - połączone tnie oba`
  - `❄ Wstaw stopklatkę (3s) w głowicy (F)`
  - `🔗 Połącz (zaznaczone razem)` / `⛓️‍💥 Rozłącz` – spina lub rozpina zaznaczone klipy (np. wideo + audio) w jedną grupę (`link_group`), dzięki czemu poruszają się i tną wspólnie.
- **Szybka edycja wartości bezpośrednio w menu PPM:**
  - `Szybkość (skok 0.01)`
  - `Czas trwania (dokładność 0.001 s)`
  - `Głośność [dB] (skok 0.1 dB)`
  - `Fade IN [s]` oraz `Fade OUT [s]`

#### 3. PPM na pustym miejscu osi czasu
- `📋 Wklej w miejscu głowicy`
- `✂ Wytnij (Ctrl+X)`
- `T Wstaw klip tekstu (5s) w głowicy`
- `❄ Wstaw stopklatkę (3s) w głowicy`
- `✂ Usuń przerwę (X.Xs) - przesuń wszystkie klipy za przerwą` *(gdy kliknięto wewnątrz przerwy)*
- `🔗 Połącz (zaznaczone razem)` / `⛓️‍💥 Rozłącz`
- `+ Dodaj ścieżkę TEKST` / `+ Dodaj ścieżkę WIDEO` / `+ Dodaj ścieżkę AUDIO`

#### 4. PPM na znaczniku (trójkącie w linijce czasu)
- `🎨 zmień kolor` – zmienia kolor wybranego znacznika.
- `✏️ znacznik_nazwa` – nadaje lub zmienia nazwę znacznika (widoczną po najechaniu myszką oraz w oknie `LISTA`).
- `✕ Usuń znacznik` – usuwa znacznik.


---

### I. Dodatkowe gesty myszy na osi czasu
- **Linijka czasu (górny pasek z sekundami):** kliknięcie lub przeciąganie przesuwa głowicę (`scrub`) z przyciąganiem do znaczników, a przy dużym powiększeniu – do pojedynczych klatek. Kółko myszy nad linijką przesuwa głowicę o **1 klatkę** (z `Ctrl` przybliża/oddala oś). Gdy przewiniesz oś w dół, nad scrollem automatycznie pojawia się przypięty pasek linijki czasu (`TimelineRulerHeader`).
- **Zmiana wysokości ścieżki:** chwyć i przeciągnij poziomą granicę pod dowolną ścieżką (kursor zmienia się na pionową strzałkę), aby powiększyć lub zmniejszyć wysokość tej ścieżki (np. dla wygodniejszego rysowania obwiedni audio lub widoku klatek wideo).
- **Zaznaczanie prostokątem:** kliknij na pustym polu osi i przeciągnij myszką, aby zaznaczyć wiele klipów naraz (z `Ctrl` lub `Shift` dodaje do istniejącego zaznaczenia).
- **Podwójne kliknięcie na pustym miejscu ścieżki `TEKST`:** natychmiast tworzy nowy 5-sekundowy klip tekstowy w klikniętym punkcie czasu.
- **Linia głośności na klipach audio:**
  - Kliknięcie w żółtą linię dodaje nowy punkt głośności.
  - Przeciąganie punktu w pionie zmienia poziom dB (z przyciąganiem do poziomu sąsiednich punktów i pomocniczą linią przerywaną); punkt końcowy/startowy przesuwa się tylko w pionie.
  - Przeciąganie odcinka linii między punktami przesuwa cały odcinek głośności.


---

### J. Okna edycji elementów z PPTX, Drag & Drop oraz obsługa brakujących plików
- **Przeciąganie plików z pulpitu / Eksploratora (Drag & Drop):** upuszczenie pliku `.pptx` bezpośrednio na okno programu otwiera prezentację (jak `Otworz PPTX`). Upuszczenie plików wideo/audio/obrazów wstawia je w pozycji głowicy.
- **Okno `Edytuj tekst`** *(podwójne kliknięcie lub `F2` / `Enter` na elemencie tekstowym z PPTX w podglądzie)*: umożliwia edycję treści, rozmiaru (`6–200 pt`), wyrównania (`left`/`center`/`right`), pogrubienia, kursywy, podkreślenia, kroju czcionki oraz koloru tekstu.
- **Okno `Edytuj tabelę`** *(podwójne kliknięcie lub `F2` / `Enter` na tabeli z PPTX w podglądzie)*: pozwala edytować treść komórek tabeli oraz właściwości wybranej komórki (`Czcionka`, `Rozmiar`, `Wyrównanie`, `Kotwica` pionowa `t`/`ctr`/`b`, `Pogrubienie`, `Kursywa`, `Podkreślenie`, `Kolor tekstu`, `Wypełnienie`) i jednym kliknięciem skopiować styl na całą tabelę przyciskiem **`Zastosuj do całej tabeli`**.
- **Wykrywanie brakujących plików przed eksportem:** jeśli po wczytaniu pliku projektu `.json` część materiałów źródłowych została przeniesiona lub usunięta z dysku, program wyświetli ostrzeżenie z przyciskami:
  - **`Wskaż folder…`** – przeszukuje wskazany folder (i podfoldery) i automatycznie ponownie powiązuje brakujące klipy po nazwie pliku,
  - **`Eksportuj mimo to`** – renderuje brakujące fragmenty jako czarny ekran / ciszę,
  - **`Anuluj`** – przerywa eksport.


---

### K. Dodatkowe opcje `.env`, endpointy backendu Canva i diagnostyka CLI
- **Opcjonalne zmienne w pliku `.env`** *(obok `CANVA_CLIENT_ID`, `CANVA_CLIENT_SECRET`, `CANVA_REDIRECT_URI`)*:
  - `CANVA_BACKEND_PORT` – port lokalnego backendu (domyślnie `8765`),
  - `CANVA_SCOPES` – nadpisanie domyślnej listy uprawnień OAuth,
  - `CANVA_TOKEN_FILE` – własna ścieżka zapisu pliku z tokenem (domyślnie `.canva_token.json`),
  - `CANVA_ACCESS_TOKEN` – zapasowy token przekazany bezpośrednio przez zmienną środowiskową (gdy backend nie jest uruchomiony),
  - `SEL_DIAG=1` – włącza w logach szczegółową diagnostykę zaznaczania i rysowania ramek w podglądzie (`[SEL-DIAG]`).
- **Endpointy lokalnego serwera `canva_backend.py`** *(dostępne wyłącznie z `127.0.0.1` / `localhost`)*:
  - `GET /` – strona WWW statusu (informacja o zalogowaniu, czasie ważności tokena i przyciskach `Zaloguj ponownie` / `Wyloguj`),
  - `GET /login` – rozpoczęcie logowania OAuth 2.0 + PKCE S256,
  - `GET /callback` – odbiór kodu autoryzacyjnego z Canva i wymiana na token,
  - `GET /token` – zwraca JSON z samym `access_token` dla edytora (automatycznie odświeża wygasły token),
  - `GET /status` – zwraca JSON `{logged_in, expires_in}` bez ujawniania tokenów,
  - `POST /refresh` – wymusza odświeżenie tokena przez `refresh_token`,
  - `GET /logout` – usuwa zapisany lokalnie token,
  - `GET /health` – zwraca `{"ok": true}`.
- **Narzędzie diagnostyczne `pptx_coverage.py` z wiersza poleceń (CMD):**
  - Raport zgodności dla jednego pliku (wypisuje wynik i zapisuje `RAPORT_<nazwa>.json`):
    ```bash
    python pptx_coverage.py prezentacja.pptx
    ```
  - Test wsadowy całego folderu z prezentacjami:
    ```bash
    python pptx_coverage.py --folder D:\prezentacje raport.json
    ```
- **Pliki logów diagnostycznych:** wszystkie komunikaty startowe, błędy FFmpeg, importu PPTX i komunikacji z Canva zapisują się w pliku **`debug.log`** w folderze programu (czyszczony przy każdym starcie) oraz w pliku tymczasowym systemu (`%TEMP%\pptx_timeline_editor_debug.log`).

---

<a name="limity-i-ograniczenia"></a>
## 4. Limity i ograniczenia (PPTX oraz Canva)

### A. Brakujące przejścia z PowerPointa
Następujące przejścia slajdów z programu Microsoft PowerPoint **nie są obsługiwane** i **brak tych animacji** w podglądzie oraz eksporcie:
- **kurtyna**
- **wirowanie** *(PowerPointowy efekt 3D wirowania/Vortex; w trybie 2D dostępne jest jedynie kołowe „Wirowanie” typu Wheel)*
- **odrywanie** *(w XML PowerPointa mapuje się awaryjnie na zwykłe przenikanie `crossfade`, a nie na efekt odrywania kartki)*
- **owijanie**
- **wiatr**
- **magia**
- **pęknięcie**
- **zgniatanie**
- **samolocik**
- **falowanie**
- **plaster miodu**
- **iskrzenie**

Ponadto program nie obsługuje przejścia **Płynna zmiana (`Morph`)** między slajdami.


---

### B. Limity importu z PowerPoint (`.pptx`)
1. **Różnice między importerem PowerPoint COM a Python/XML:**
   - **Z włączonym `PowerPoint COM` (Windows + zainstalowany PowerPoint):** kształty, wykresy, SmartArt, obiekty OLE i tabele są renderowane 1:1 przez PowerPoint jako przezroczyste obrazy PNG. Wygląd jest wierny, ale obiekty złożone (**wykresy, SmartArt, obiekty OLE takie jak osadzony Excel**) są płaską grafiką — **nie da się w edytorze zmieniać serii danych wykresu, węzłów SmartArt ani arkusza OLE**. Zwykłe teksty i tabele zachowują metadane do lokalnej edycji (podwójne kliknięcie / `F2`), jednak po edycji tekst jest ponownie renderowany do obrazu PNG czcionkami dostępnymi w systemie lub wyekstrahowanymi z pliku.
   - **Bez PowerPoint COM (importer Python/XML):**
     - **SmartArt (`dgm`)**, **obiekty 3D / `contentPart` / OLE** nie mają własnego parsera – wyświetli się tylko obrazek zastępczy z `mc:Fallback` (jeśli plik go zawiera) albo element zniknie.
     - **Wykresy** rysowane są wyłącznie w uproszczonym trybie awaryjnym (podstawowe słupki/linie/wykres kołowy bez zaawansowanego formatowania PowerPointa).
     - **Wypełnienia wzorkiem (`pattFill`)**, część zaawansowanych cieni/efektów 3D oraz wypełnienia kształtu obrazkiem mogą zostać uproszczone lub przybliżone.
     - **Czcionki osadzone** zapisane przez PowerPointa z kompresją MicroType Express (flaga `0x04`) nie mogą być rozpakowane — do poprawnego wyglądu muszą być zainstalowane w systemie Windows.
2. **Animacje obiektów (`<p:timing>`):**
   - Importowane są standardowe efekty Wejścia, Wyróżnienia i Wyjścia rozpoznane w drzewie XML (łącznie 45 zdefiniowanych efektów).
   - **Ścieżki ruchu** (dowolne rysowane krzywe w PowerPointcie) oraz **sekwencje interaktywne (`interactiveSeq` – uruchamiane po kliknięciu konkretnego przycisku na slajdzie)** nie są obsługiwane i są pomijane / upraszczane.
   - Animacje ustawione w PPTX jako **`Po kliknięciu`** importują się domyślnie jako **`STOP`** (wstrzymane) – aby grały podczas eksportu/odtwarzania, trzeba przełączyć je na **`START`** (lub zmienić wyzwalacz w zakładce `Parametry`).


---

### C. Limity importu z Canva
1. **Brak edytowalnych warstw, tekstów, kształtów i osobnych ścieżek audio z wnętrza projektu:**
   - API (MCP / REST) Canva **nie udostępnia na zewnątrz pełnego drzewa warstw, edytowalnych animacji, przejść ani osobnych plików muzycznych**.
   - Narzędzie **`Canva: MP4 - podziel na klipy AUTO`** pobiera gotowy, wyrenderowany film MP4 z Canvy, dzieli go na klipy odpowiadające kolejnym stronom i zgrywa z nich osobne ścieżki dźwiękowe WAV.
   - Po imporcie z Canva **nie można w edytorze przesuwać ani edytować pojedynczych napisów, zdjęć czy kształtów znajdujących się wewnątrz stron Canvy** (można natomiast przycinać klipy, zmieniać kolejność, nakładać własne teksty ze ścieżki `TEKST`, przejścia, kadrowanie `SET` i regulować głośność audio).
2. **Parametry i nazewnictwo z API Canva:**
   - Eksport MP4 przez REST API wymusza parametry `quality: "horizontal_720p"` oraz `export_quality: "regular"`.
   - Canva zazwyczaj nie zwraca oryginalnych nazw utworów muzycznych w metadanych (lub udostępnia je wybiórczo w zależności od typu assetu i zakresu uprawnień) — wówczas ścieżki audio otrzymują nazwy oparte o tytuł projektu / ID i numer strony (`str. X (audio)`). Strony całkowicie ciche nie tworzą pustych klipów audio.
3. **Limity zapytań (`HTTP 429`) i czas importu dużych projektów:**
   - Ponieważ edytor eksportuje każdą stronę osobno (aby precyzyjnie zmierzyć czasy stron) oraz cały projekt jako jeden plik MP4, przy projektach wielostronicowych Canva może tymczasowo zwracać błąd `429 Too Many Requests`. Klient automatycznie czeka i ponawia żądania, ale przy bardzo dużych prezentacjach import potrafi potrwać kilka minut (maksymalny limit oczekiwania pojedynczego wywołania wynosi 600 s).

---

### D. Dodatkowe ograniczenia techniczne
- **PowerPoint COM działa wyłącznie na systemie Windows:** na Linuxie i macOS checkbox `PowerPoint COM` jest nieaktywny, a import `.pptx` odbywa się zawsze przez wbudowany parser Python/XML.
- **Edycja tabel zaimportowanych przez PowerPoint COM:** w trybie COM tabela wygląda w 100% wiernie (render z PowerPointa), ale po otwarciu okna `Edytuj tabelę` i zapisaniu zmian jej wygląd zostaje przerenderowany przez lokalny silnik Python/PIL (część zaawansowanych stylów PowerPointa może wtedy wyglądać nieco inaczej niż pierwotny render COM).
- **Animowane grupy obiektów w PowerPoint COM:** w przypadku grup posiadających animacje przekształceń (np. obrót, powiększenie, przelot – inne niż samo `Pojawienie`) importer zachowuje grupę w całości jako jedną warstwę graficzną, aby zachować wspólny punkt obrotu i transformacji (ewentualny tekst wewnątrz takich grup jest wyodrębniany na osobne warstwy tekstowe).
- **Brak ręcznej edycji układów Canva (Opcja A) w głównym pasku narzędzi:** moduł `canva_integration.py` zawiera pomocnicze klasy eksperymentalne dla prostych grafik (`CanvaSimpleGraphic`), jednak w bieżącym interfejsie edytora aktywny jest wyłącznie automatyczny import wyrenderowanego wideo z podziałem na strony (`Canva: MP4 - podziel na klipy AUTO`).

---

## 5. Dodatkowe funkcje i zachowanie edytora

### A. Automatyczna obsługa dźwięku, GIF-ów, czcionek i schowka
- **Automatyczne wydzielanie audio z plików wideo:** podczas importu wideo (z dysku lub z `.pptx`), jeśli plik zawiera niecichy strumień audio, program automatycznie bada jego głośność (`volumedetect` z FFmpeg) i tworzy zsynchronizowany, połączony klip audio na ścieżce `AUDIO` (z uwzględnieniem głośności ustawionej w PowerPointcie). Dzięki temu ścieżkę dźwiękową wideo można niezależnie wyciszać, przycinać, rysować na niej punkty obwiedni lub ją odłączyć (`Rozłącz`).
- **Animowane pliki GIF (np. nakładki konfetti z Canva/PPTX):** zachowują animację klatkową zarówno w podglądzie na żywo, jak i w eksporcie MP4 (z obsługą przezroczystości, kadrowania, obrotu i odbicia z PPTX). Zaznaczenie animowanego GIF-a w podglądzie wyświetla w lewym dolnym rogu jego ramki przycisk `⏸` / `▶` do zatrzymania lub wznowienia animacji.
- **Czcionki osadzone w PPTX:** w trybie importera Python/XML nieskompresowane czcionki osadzone (`ppt/fonts/*.fntdata`) są automatycznie rozpakowywane do katalogu `fonts_embedded/` oraz instalowane per-user w systemie Windows (`%LOCALAPPDATA%\Microsoft\Windows\Fonts`), aby były widoczne przy renderowaniu napisów.
- **Wklejanie obrazów ze schowka systemowego (`Ctrl+V`):** obraz skopiowany w zewnętrznym programie (zrzut ekranu, przeglądarka, PowerPoint) po użyciu `Ctrl+V` w edytorze jest automatycznie zapisywany jako plik PNG i wstawiany na oś czasu w pozycji głowicy.
- **Optymalizacja warstw przy imporcie PPTX:** zbędne warstwy tła (`TLO`) całkowicie zasłonięte nieprzezroczystym obrazem (`≥ 98%`) są automatycznie usuwane, a nakładające się elementy slajdów są upakowywane na najniższe wolne ścieżki wideo (z zachowaniem kolejności warstw).

### B. Wskaźniki wizualne na osi czasu i pasek statusu
- **Kolor głowicy podczas edycji:** gdy odtwarzanie jest zatrzymane, linia głowicy zmienia kolor z czerwonego na **jasnozielony**, jeśli dokładnie dotyka początku lub końca dowolnego klipu na włączonej ścieżce (ułatwia precyzyjne cięcie i łączenie na styk).
- **Żółte linie przyciągania (`snap`):** podczas przesuwania, przycinania lub zmiany parametrów klipu przerywane żółte linie wskazują dokładne wyrównanie krawędzi względem innych klipów, początku osi lub głowicy.
- **Znacznik animacji `A` na klipie:** białe `A` w **pomarańczowym kółku** na końcu klipu oznacza element z aktywną animacją; **szare kółko** oznacza, że wszystkie animacje tego klipu są zatrzymane (`STOP`).
- **Czerwona linia graniczna w trybie `3. Edycja ANIMACJI`:** wyznacza maksymalny czas trwania slajdu lub zaznaczonego elementu, poza który nie można wydłużyć ani przesunąć animacji.
- **Dolny pasek statusu:** w jednej linii wyświetla bieżące komunikaty oraz ostatni wpis logów z konsoli (po najechaniu myszką pokazuje pełną treść w dymku).


---

## 6. Pełna lista obsługiwanych animacji obiektów (`Parametry` / `3. Edycja ANIMACJI`)

Oprócz przejść między slajdami edytor obsługuje **45 animacji pojedynczych obiektów** (importowanych z `<p:timing>` w PPTX lub dodawanych ręcznie):
- **Wejście (13):** `Pojawienie`, `Zanikanie`, `Przylot` (8 kierunków), `Przypłynięcie` (w górę / w dół), `Podział` (4 kierunki), `Ścieranie` (4 kierunki), `Kształt` (Koło, Romb, Prostokąt, Plus; do środka / na zewnątrz), `Koło` (1, 2, 3, 4 lub 8 ramion), `Losowe pasy` (poziome / pionowe), `Zwiększanie` (z obrotem), `Powiększenie` (ze środka obiektu / ze środka slajdu), `Kręcenie` (1–3 obroty, oś X/Y), `Podskok`.
- **Wyróżnienie (19):** `Impuls`, `Impuls koło` (kolor), `Huśtawka`, `Obrót` (90°/180°/360°/720°, zgodnie/przeciwnie), `Zwiększanie` (125%/150%/200%), `Zmniejszanie` (75%/50%/25%), `Ściemnianie` (30%/50%/70%), `Rozjaśnianie` (30%/50%/70%), `Przeźroczystość` (25%/50%/75%/90%), `Kolor obiektu`, `Kolor dopełniający`, `Kolor linii`, `Kolor wypełnienia`, `Malowanie kolorem`, `Kolor czcionki`, `Podkreślenie`, `Chwilowe pogrubienie`, `Odsłonięcie pogrubienia`, `Fala`.
- **Wyjście (13):** `Zniknięcie`, `Zanikanie`, `Wylot` (8 kierunków), `Odpłynięcie` (w dół / w górę), `Podział`, `Ścieranie`, `Kształt`, `Koło`, `Losowe pasy`, `Zmniejszanie i obrót`, `Pomniejszenie`, `Kręcenie`, `Podskok`.


---

## 7. Raport zgodności PPTX (`pptx_coverage.py`)

Moduł `pptx_coverage.py` analizuje surowy kod XML wewnątrz paczki `.pptx` i klasyfikuje każdy obiekt statusem: `OK`, `DEGRADED` (uproszczony), `FALLBACK` (zastępczy), `IGNORED` lub `UNKNOWN`, wyliczając procent pokrycia prezentacji.
- **W edytorze:** okno tabeli zgodności otwiera się automatycznie po wczytaniu prezentacji w trybie **Python/XML** (bez `PowerPoint COM`), jeśli wykryte pokrycie jest mniejsze niż `100%`. W oknie tym dostępny jest przycisk **`Eksportuj do PDF`** (wymaga biblioteki `reportlab`).
- **Z wiersza poleceń:**
  ```bash
  python pptx_coverage.py plik.pptx
  python pptx_coverage.py --folder D:\prezentacje raport.json
  ```


---

## 8. Pliki robocze i repozytorium (`.gitignore`)

Plik `.gitignore` zabezpiecza przed przypadkowym wysłaniem sekretów oraz plików tymczasowych na GitHub:
- **Sekrety i tokeny Canva:** `.env`, `*.token`, `token*.json` *(oraz lokalne pliki sesji backendu `.canva_token.json` / `.canva_pending.json`)*
- **Logi i diagnostyka:** `debug.log`, `DIAGNOZA_*.txt`
- **Cache i rozpakowane czcionki:** `__pycache__/`, `*.pyc`, `*.pyo`, `fonts_embedded/`

---

---

## 9. Legenda kolorów na osi czasu, synchronizacja trybów i szczegóły techniczne

### A. Kolorystyka klipów i markerów przejść na osi czasu
- **Kolory klipów:**
  - **Pomarańczowy:** klipy na ścieżce `TEKST`.
  - **Niebieski:** slajdy PPTX (`slide`).
  - **Jasnoniebieski:** stopklatki (`freeze`).
  - **Fioletowy:** pliki wideo oraz obrazy/elementy warstwowe na ścieżkach `WIDEO`.
  - **Szaroniebieski:** animacje w trybie `3. Edycja ANIMACJI` ustawione jako `STOP` (wyłączone).
  - **Zielony:** klipy audio (z żółtą linią głośności, punktami obwiedni i białym wykresem fali dźwiękowej).
  - **Ciemnoszary:** klipy na wyłączonej ścieżce (zablokowanej kłódką `🔒`).
  - **Żółta obwódka:** aktualnie zaznaczony klip lub zaznaczone przejście.
- **Kolory markerów przejść:**
  - **Czarny z białą ramką i białymi ukośnymi kreskami:** `Fade IN` / `Fade OUT` (`/`) oraz `Przenikanie (Fade)` / `Dip to Black` (`\`).
  - **Biały z czarnymi kreskami:** `Dip to White`.
  - **Żółty:** `Zoom In` / `Zoom Out`.
  - **Turkusowy (poziome kreski):** `Slide / Push (prosty)`.
  - **Szmaragdowo-zielony:** przejścia **2D** (15 efektów PowerPoint).
  - **Fioletowy:** przejścia **3D** (12 efektów PowerPoint).
  - **Czerwono-pomarańczowy z białymi rombami i `!`:** ostrzeżenie o nałożeniu się `Fade` oraz `Crossfade` / `Dip to Black` w tym samym miejscu.

### B. Zasady działania trybów `Timeline 1 / 2 / 3` i zapisu projektu (`.json`)
- **Spłaszczanie przyrostowe do `2. Montaż / Przejścia`:** przy przejściu na Timeline 2 program przelicza tylko zmienione przedziały czasowe (cache po hashu zawartości):
  - przedziały statyczne zapisuje jako pojedyncze obrazy PNG,
  - czyste pojedyncze wideo bez nakładek i klatek kluczowych przekazuje bez ponownego kodowania,
  - przedziały dynamiczne (wideo z nakładkami, GIF-y, klatki kluczowe `SET`, animacje obiektów) renderuje do krótkich segmentów roboczych MP4.
- **Synchronizacja ścieżek `TEKST`:** ścieżki tekstowe oraz ich klipy są automatycznie synchronizowane dwukierunkowo między `1. Slajdy / PPTX` a `2. Montaż / Przejścia`. W trybie `2.` w podglądzie można bezpośrednio zaznaczać i edytować wyłącznie klipy tekstowe.
- **Zasady w trybie `3. Edycja ANIMACJI`:**
  - Przesuwanie i rozciąganie klipów na osi czasu (lub w panelu `Parametry`) na bieżąco zapisuje `Start` i `Czas` animacji w `1. Slajdy / PPTX`.
  - Domyślnie w trybie 3 wyłączane są na starcie oba checkboxy sygnalizacji przerw (`przerwa mruganie` i `przerwa mruganie RED`), ale można je ręcznie włączyć w panelu.
- **Zapis projektu (`.json`):** zapisuje pełny stan `Timeline 1`, cache/układ `Timeline 2`, informację o aktywnym trybie osi oraz znaczniki (markery). Każdy z trybów `1 / 2 / 3` utrzymuje własną historię `UNDO / REDO` podczas sesji.

### C. Szczegóły techniczne eksportu MP4 i osieroconych mediów PPTX
- **Kodowanie wideo i audio w eksporcie:** wideo zapisywane jest w formacie H.264 (`libx264`, `yuv420p`, `setsar=1`, z zachowaniem proporcji *letterbox*), a ścieżki audio miksowane są (`amix`) i kodowane do `AAC` (`64–320 kbps` wg ustawień).
- **Tryb `WIELKOŚĆ PLIKU (limit MB)`:** wykorzystuje dwuprzebiegowe kodowanie **2-pass `libx264`** pod wyliczony bitrate (z automatycznym awaryjnym przejściem na 1-pass ABR, jeśli pierwszy przebieg zawiedzie).
- **Nazewnictwo przy eksporcie pętli:** przy aktywnym zakresie `LoopIN–LoopOUT` proponowana nazwa pliku wynikowego przyjmuje automatycznie postać `LIN<start>s-LOUT<koniec>s.mp4`.
- **Osierocone media z PPTX:** pliki w `ppt/media/` osadzone wewnątrz archiwum `.pptx`, ale nieużywane na żadnym slajdzie, są wstawiane na końcu osi czasu z dopiskiem `(osierocone)` (audio oraz wideo w trybie COM, a także obrazy w trybie Python/XML).

### D. Skróty klawiszowe w oknie pełnoekranowym (`FULL (F5)`)
| Skrót / gest | Działanie w oknie pełnoekranowym |
|---|---|
| `F5` / `Esc` | Zamknij pełny ekran |
| `Spacja` | Play / Pauza |
| `Strzałka Lewo` / `Prawo` | Przesuń głowicę o 1 klatkę |
| `Strzałka Góra` / `Dół` | Skocz do poprzedniego / następnego klipu |
| Scroll nad paskiem czasu | Przewijanie o 1 klatkę |
| Scroll nad obrazem / `Ctrl + LPM` | Zoom podglądu / przesuwanie powiększonego obrazu |

---

### E. Szczegóły edycji obiektów w podglądzie, auto-scroll i limity czasowe klipów
- **Wielozaznaczenie i skalowanie uchwytami w podglądzie:**
  - `Shift + klik` na obiekcie w podglądzie dodaje element do zaznaczenia lub go z niego usuwa (można przesuwać i skalować wiele obiektów naraz).
  - **Uchwyty narożne** skalują obiekt **proporcjonalnie** – dla klipów ze ścieżki `TEKST` automatycznie przeliczają też rozmiar czcionki (`font_size`).
  - **Uchwyty na środkach krawędzi** zmieniają niezależnie szerokość lub wysokość – dla klipów `TEKST` modyfikują wymiary pola tekstowego (`box_width` / `box_height`), zmieniając miejsce zawijania wierszy.
- **Automatyczne przewijanie osi podczas odtwarzania:** podczas `▶ PLAY`, gdy głowica przekroczy połowę widocznej szerokości osi czasu, widok automatycznie przewija się w prawo za głowicą.
- **Limity długości klipów i przycisk `RESET` głośności:**
  - Klipy **audio i wideo** nie mogą zostać wydłużone na osi ponad rzeczywisty czas trwania pliku źródłowego (`original_duration` z uwzględnieniem `trim_start` oraz `Szybkość`).
  - Klipy typu **slajd, obraz, stopklatka oraz tekst** nie mają górnego limitu długości – można je dowolnie wydłużać.
  - Przycisk `RESET` obok parametru `Głośność:` w zakładce `Parametry` przywraca głośność klipu do **zmierzonego poziomu szczytowego (`peak dB`) pliku źródłowego** (lub `0.0 dB`, gdy brak pomiaru).
- **Rasteryzacja plików wektorowych EMF/WMF (tryb Python/XML):** w przypadku obiektów zastępczych PPTX zapisanych jako `.emf`/`.wmf` (np. osadzone tabele OLE) edytor konwertuje je do PNG przez natywne Windows GDI (lub przez `soffice` z LibreOffice, jeśli jest dostępny w systemie).

---
# PPTX Video Editor 0.209

A layered video and presentation editor (PyQt6 + FFmpeg) that imports **PowerPoint (.pptx)** files as editable layers on the timeline, imports projects from **Canva** (with automatic splitting of video into per-page clips), and supports editing, animations, keyframes, and export to **MP4**.

> ⚠️ **NOTE!** When loading PPTX files or switching to **2. "Editing / Transitions"** there is a **DELAY – please wait a moment.**  
> During this time the program renders slide layers (e.g. via Microsoft PowerPoint COM) or flattens layers for the editing preview and detects transitions. Do not close the window until the operation finishes.

<img width="1917" height="1158" alt="image" src="https://github.com/user-attachments/assets/ba095e43-d605-4b52-87ac-ef56c5f6326b" />

---

## Table of contents
1. [Requirements and installation](#requirements-and-installation)
2. [Canva setup (Developer Portal, `.env`, backend and login)](#canva-setup)
3. [Interface description – buttons, checkboxes, sliders and shortcuts](#interface-description)
4. [Limits and restrictions (PPTX and Canva)](#limits-and-restrictions)
5. [Additional features and editor behaviour](#additional-features-and-editor-behaviour)
6. [Full list of supported object animations](#full-list-of-supported-object-animations-parameters--3-animation-editing)
7. [PPTX compatibility report](#pptx-compatibility-report-pptx_coveragepy)
8. [Working files and repository (`.gitignore`)](#working-files-and-repository-gitignore)
9. [Timeline colour legend, mode synchronisation and technical details](#timeline-colour-legend-mode-synchronisation-and-technical-details)

---

<a name="requirements-and-installation"></a>
## 1. Requirements and installation

### Required software
1. **Python 3.10+** (Python 3.11 / 3.12 recommended on Windows).
2. **FFmpeg + FFprobe** (`ffmpeg.exe` and `ffprobe.exe` in the same folder).
   - The program automatically looks for `ffmpeg.exe` in this order:
     - in the system `PATH`,
     - next to the `Main-V0-209-AGY-OK.py` file (or the `.exe` file),
     - in the `bin/` or `ffmpeg/bin/` subfolder.
   - If needed, you can also point to the file manually with the **`Choose ffmpeg.exe`** button in the top bar.
3. **Microsoft PowerPoint (optional, recommended on Windows)**  
   - Lets you use the default **PowerPoint COM** importer (`pptx_com_importer.py`), which renders shapes, tables, charts, SmartArt and OLE objects at **1:1** scale exactly as in PowerPoint.
   - When PowerPoint is missing (or you uncheck the `PowerPoint COM` checkbox), the program uses the built-in **Python/XML/PIL** importer.
4. **Canva account + your own app in Canva Developers** (optional – only if you want to use the Canva import button; the local `canva_backend.py` server runs on the Python standard library alone, with no extra packages).

### Project file structure
Make sure the following files are **next to each other in one folder**:
- `Main-V0-209-AGY-OK.py` – the main editor program
- `pptx_com_importer.py` – layered importer via PowerPoint COM
- `pptx_coverage.py` – PPTX compatibility analysis and structure report
- `canva_integration.py` – MCP/REST client for Canva and MP4 splitting into pages
- `canva_backend.py` – local OAuth 2.0 + PKCE server (`127.0.0.1:8765`)
- `.env.example` – template file with Canva keys (copy it as `.env`)
- `Edytor_start.bat` – Windows starter shortcut
- `ffmpeg.exe` and `ffprobe.exe` (in this directory, in `bin/` or in `PATH`)

### Installing Python libraries

Open a terminal / CMD in the program folder and install the required packages:

```bash
pip install PyQt6 PyQt6-Multimedia python-pptx pillow lxml numpy
```

**Additional packages (recommended):**
- For PowerPoint COM support on Windows (choose one, `pywin32` recommended):
  ```bash
  pip install pywin32
  ```
  *(alternatively `comtypes` also works)*
- For rasterising SVG images in the Python/XML import (depending on the PyQt6 version):
  `PyQt6` usually includes `PyQt6.QtSvg`, if it is missing you can install:
  ```bash
  pip install cairosvg
  ```
- For exporting the PPTX compatibility report to PDF (in `pptx_coverage.py`):
  ```bash
  pip install reportlab
  ```

### Running the editor
- From the terminal:
  ```bash
  python Main-V0-209-AGY-OK.py
  ```
- Or on Windows by double-clicking **`Edytor_start.bat`** *(do not close the black console window while the program is running – it shows diagnostic logs, which are also saved to `debug.log`)*.

---

<a name="canva-setup"></a>
## 2. Canva setup (`.env` keys, backend and import)

The editor **does not store `CANVA_CLIENT_SECRET` in its code**. All OAuth 2.0 + PKCE (S256) authorisation happens locally through the **`canva_backend.py`** server running only on `127.0.0.1:8765` (every connection from outside `localhost` gets a `403` code). The editor only fetches a temporary `access_token` from the backend.

### Step 1: Creating the app and keys in Canva Developers
1. Go to **[https://www.canva.com/developers](https://www.canva.com/developers)** and log in to your Canva account.
2. Go to the apps section (**Your integrations / Create an app**).
3. As the integration type choose **Outside Canva** *(external integration / Public or Private app, not a Service app)*.
4. In the authentication settings tab (**Authentication / OAuth**):
   - In the **Redirect URLs** section add **exactly** this address (without a trailing slash):
     ```text
     http://127.0.0.1:8765/callback
     ```
   - Copy the generated data:
     - **`Client ID`** (`CANVA_CLIENT_ID`)
     - **`Client Secret`** (`CANVA_CLIENT_SECRET`) *(click Generate secret if you do not have one yet)*.
5. In the **Scopes (Permissions)** section enable all scopes used by the backend and the integration:
   - `design:content:read` – reading project content
   - `design:content:write` – required by Canva transactional / MCP tools
   - `design:meta:read` – searching projects, titles, thumbnails, pages
   - `asset:read` – reading asset metadata (video / audio / image names)
   - `asset:write` – saving / uploading assets
   - `brandtemplate:meta:read` – reading brand template metadata
   - `brandtemplate:content:read` – reading brand template content
   - `profile:read` – basic reading of the logged-in user's profile
   > **Note:** If any of the scopes above is not enabled in the Developer Portal, Canva will reject the authorisation or the MCP server will not expose some data (e.g. `read-design` / `get-assets`).
6. If a **Canva MCP / REST APIs** switch is available in the portal, make sure both are enabled.

### Step 2: Saving the keys in the `.env` file
1. Copy the `.env.example` file (located next to `canva_backend.py` and `Main-V0-209-AGY-OK.py`) and rename the copy to **`.env`**.
2. Open `.env` in Notepad and fill in your own keys from the Developer Portal:
   ```env
   CANVA_CLIENT_ID=your_canva_client_id
   CANVA_CLIENT_SECRET=your_canva_client_secret
   CANVA_REDIRECT_URI=http://127.0.0.1:8765/callback
   ```
   *(The `.env` file is added to `.gitignore`, so the keys will not end up in the GitHub repository).*

### Step 3: Running the local Canva backend
The backend needs no extra packages from `pip`.
1. Open a terminal in the program directory and check that the configuration is correct:
   ```bash
   python canva_backend.py --check
   ```
2. Start the backend server:
   ```bash
   python canva_backend.py
   ```
   Leave this window running in the background while you work with Canva.

### Step 4: Logging in to Canva via the browser (WWW)
1. When `canva_backend.py` is running, open this address in your browser:
   ```text
   http://127.0.0.1:8765
   ```
2. Click the blue **`Log in to Canva`** button.
3. The browser will redirect you to `canva.com` – log in and accept the permissions (`scopes`).
4. After returning to `http://127.0.0.1:8765/callback` you will see the message **“Logged in to Canva”**. The token will be saved locally in the `.canva_token.json` file and will be automatically refreshed by the backend when it expires (`refresh_token`).
5. From now on **you do not need to paste any token manually** – the editor will fetch it itself from `http://127.0.0.1:8765/token` *(a possible fallback source is the `CANVA_ACCESS_TOKEN` environment variable)*.

### Step 5: Importing a Canva project into the editor
1. In the running editor, click the top-bar button **`Canva: MP4 - split into clips AUTO`**.
2. In the search window type:
   - a fragment of the Canva project title (e.g. `intro`, `film1`), **OR**
   - directly the **project ID** from the Canva URL (it starts with `DA...`), **OR**
   - the full **Canva project link**.
3. If you searched by name, choose the right project from the list.
4. The editor will automatically:
   - fetch the page list and media-name / title metadata,
   - export each page separately as MP4 to measure its real duration,
   - export the whole video as MP4 in one go and match frame-by-frame the exact cut boundaries (taking Canva transitions into account),
   - create a **muted video track** cut into separate per-page clips (a shared source file with the appropriate `trim_start`) and a **separate WAV audio track** on the `AUDIO` track (skipping pages with no sound).

---

<a name="interface-description"></a>
## 3. Interface description – buttons, checkboxes, sliders and shortcuts

### A. Top toolbar (`Tools`)
| Element | Type | Action |
|---|---|---|
| **Open PPTX** | Button | Opens a `.pptx` presentation and splits slides into layers on the timeline. You can also drop a `.pptx` file onto the program window with the mouse. |
| **Import media** | Button | Inserts at the playhead position video files (`.mp4`, `.mov`, `.mkv`, `.avi`, `.webm`, `.wmv`, `.flv`, `.3gp`, `.m4v`, `.mpeg`, `.mpg`), audio (`.mp3`, `.wav`, `.m4a`, `.aac`, `.ogg`, `.flac`, `.opus`, `.wma`, `.ac3`, `.aif`, `.aiff`, `.pcm`, `.ape`, `.mid`) and images (`.png`, `.jpg`, `.jpeg`, `.gif`, `.webp`, `.bmp`, `.svg`, `.tif`, `.tiff`, `.ico`, `.jxl`, `.avif`). |
| **Canva: MP4 - split into clips AUTO** | Button | Searches for a project in Canva, measures page times, downloads the MP4 and automatically splits it into video and audio clips on the timeline. |
| **📋 Copy** | Button (`Ctrl+C`) | Copies the selected clips to the internal clipboard. |
| **✂ Cut** | Button (`Ctrl+X`) | Copies the selected clips and removes them from the timeline. |
| **📋 Paste** | Button (`Ctrl+V`) | Pastes the copied clips at the playhead position (also supports pasting a new image directly from the Windows system clipboard). |
| **✂ Split (S)** | Button (`S`) | Cuts the clip (and the audio / video linked to it) at the current playhead position. |
| **❄ Freeze frame 3s (F)** | Button (`F`) | Inserts a 3-second freeze-frame clip cut from the current video frame at the playhead position. |
| **T Text (5s)** | Button (`T`) | Adds a new 5-second text clip to the `TEXT` track at the playhead position and opens the `Text` tab. |
| **Save project** | Button | Saves the project to a `.json` file (including the state of Timeline 1, Timeline 2, markers and settings). |
| **Load project** | Button | Loads a previously saved project `.json` file. |
| **✕ Close project** | Button | Asks about saving changes and clears the workspace to an empty project. |
| **Project – Settings** | Button | Window for changing the project resolution (ready-made presets: 4K UHD, 4K DCI, QHD, 2K DCI, Full HD, HD, 540p, 480p, 360p, 240p, 144p, vertical 9:16, square 1:1, portrait 4:5 or custom dimensions) and FPS. |
| **Export MP4** | Button | Opens the MP4 export settings window and starts rendering in a separate thread (with a progress bar, ETA and a `Cancel` button). |
| **PL / EN (PL)** | Button | Switches the whole interface language between Polish and English. |
| **Choose ffmpeg.exe** | Button | Lets you manually point to the `ffmpeg.exe` file on disk. |
| **PPTX DIAGNOSIS** | Checkbox | When checked, opening a `.pptx` file saves a detailed XML and structure report to a text file `DIAGNOZA_<name>.txt` in the program directory (next to `debug.log`). |
| **PowerPoint COM** | Checkbox | Default mode on Windows (active when MS PowerPoint + `pywin32` / `comtypes` are detected): renders elements 1:1 via PowerPoint COM. Unchecking it switches to the Python/XML importer. |

---

### B. Preview window (`Preview`) and playback controls
- **Header above the preview:**
  - **`CTRL + drag image`** *(label)* – appears when the preview is zoomed in (`zoom > 1.0x`), reminds you to move the zoomed image with the mouse while holding `Ctrl`.
  - **`FIT - preview`** *(button)* – restores the preview content zoom to `1.0x` (without changing the program window size).
  - **`FULL (F5)`** *(button / `F5`)* – launches the fullscreen player with its own time bar and controls.
- **Right column next to the preview (applies only to monitoring volume in the editor, does not affect clips or export):**
  - **Vertical volume slider** (`0–100%` or `0–30%`) – adjusts the live preview volume; above it you can see the top scale (`100%` / `30%`), and next to the slider the current percentage. Dragging it to `0%` mutes the preview.
  - **`30%`** *(checkbox)* – limits the preview volume slider scale to the `0–30%` range (turns on automatically on PPTX import, to protect hearing with loud media).
  - **`🔇 MUTE`** *(button)* – instantly mutes / unmutes the sound in the preview (green = sound on, red = muted).
- **Editing directly in the preview:**
  - Clicking selects an object on the slide (yellow frame with white square handles). Dragging changes its position or size.
  - Double-clicking text (or `F2` / `Enter`): for clips from the `TEXT` track it opens in-place editing in the preview; for PPTX texts / tables it opens the text editing window or the table cell editor; double-clicking an empty area creates a new text object.
  - The mouse wheel over the preview zooms the image in / out at the cursor point; `Ctrl + LMB` moves the zoomed image.
  - For a selected animated GIF, a small `⏸` / `▶` button appears in the bottom-left corner of its frame to pause / resume its animation.
- **Transport and navigation below the preview:**
  - **`▶ PLAY` / `⏸ PAUSE`** *(button / `Space`)* – starts and pauses playback.
  - **`■ STOP`** *(button)* – stops playback, moves the playhead back to `0.0s` and scrolls the timeline to the start.
  - **`LoopIN`** *(button)* – sets the start of the playback / export loop to the current playhead position.
  - **`LoopOUT`** *(button)* – sets the end of the loop to the current playhead position.
  - **`✕`** *(button next to Loop)* – clears the set `LoopIN–LoopOUT` loop.
  - **`⏮ Previous clip`** / **`⏭ Next clip`** *(buttons)* – move the playhead to the start of the previous / next video clip or slide.
  - **`Slide: X / N`** *(label)* – number of the active slide / clip under the playhead.
  - **`Timeline zoom:` (`<`, horizontal slider, `>`)** – smooth change of the timeline zoom (from a view of the whole project down to single frames).
  - **`FIT`** *(button)* – fits the timeline scale to the whole project (or to the selected clips, if any are selected).
  - **`Speed` (`-`, horizontal slider, `+`, `1.00x`, `R`)** – adjusts the preview playback speed in the range `0.10x – 4.00x` (step `0.01`, `R` resets to `1.00x`).
  - **Time counter (`0.0s / 0 fr. / 0.0s`)** – current playhead time, frame number and total project length.

---

### C. Fullscreen player (`FULL (F5)`)
A separate fullscreen window equipped with:
- **Time bar (`FullscreenScrubBar`)** – clicking / dragging moves the playhead, the mouse wheel steps frame by frame, with a visible orange `LoopIN–LoopOUT` loop band, slide boundaries and markers with descriptions in tooltips.
- **`Speed` slider** (`-`, `+`, `R`, `0.10x–4.00x`).
- **Buttons:** `▶ PLAY`, `⏸ Pause`, `■ STOP`, `LoopIN`, `LoopOUT`, `✕` (clear loop), `⏮ Previous clip`, `⏭ Next clip`, `🔇 MUTE` + volume slider `0–100%`, `FIT` (when the image is zoomed), `✕ Close (Esc / F5)`.

---

### D. Right panel – Tabs (`Parameters`, `SET`, `Text`)

> **Tip:** Every numeric field in the `Parameters` and `SET` tabs supports changing its value with the mouse wheel over the field and by dragging with the left mouse button left / right (with `Shift` faster, with `Ctrl` more precise).

#### 1. `Parameters` tab
- **Clip parameters** *(each row has a `RESET` button)*:
  - **`Start on timeline [s]:`** – position of the clip start on the timeline.
  - **`Duration [s]:`** – clip length (audio and video are limited to the original length).
  - **`Trim / Extend from [s]:`** – shift of the left edge relative to the baseline state at the moment of selection.
  - **`Trim / Extend to [s]:`** – shift of the right edge relative to the baseline state.
  - **`Volume:`** (`-60.0` to `+6.0 dB`) – shifts the whole volume curve of the clip in dB, keeping the fade shape and points.
  - **`Fade IN [s]:` / `Fade OUT [s]:`** – fade-in / fade-out time (for video / image darkening, for audio written into the volume-point curve).
  - **`Crossfade [s]:`** *(visible for touching clip pairs or when a transition is selected)* – total transition time at the joint of two neighbouring clips.
  - **`Transition:` + list of directions / variants** – choice of transition type at the joint:
    - Basic: `None`, `Crossfade (Fade)`, `Zoom In`, `Zoom Out`, `Slide / Push (simple)`, `Dip to Black`, `Dip to White`.
    - `2D` (15 transitions): Push, Wipe, Split, Reveal, Cover, Uncover, Checkerboard, Blinds, Clock, Spinning (circular), Random Bars, Shape, Interlocking, Flash, Pixel Dissolve.
    - `3D` (12 transitions): Switch, Flip, Gallery, Cube, Doors, Rectangle, Rotate, Window, Fly-through, Tumble, Ferris Wheel, Conveyor.
  - **`Animation:` + `✕` button** – assigns an object animation from the **ENTRANCE** (13 effects), **EMPHASIS** (19 effects) or **EXIT** (13 effects) category. Below, the following appear contextually:
    - **`Animation options:`** – direction, shape, number of spokes / rotations, degree and the `Colour` button.
    - **`Start:`** (`On click`, `With previous`, `After previous`, `Automatically`) + **`START` / `STOP`** button (enables or pauses animation playback in the preview and export).
    - **`Animation time:`** (`Start:` and `Duration:`) – delay and duration of the animation.
  - **`Speed:`** (`0.10x – 4.00x`) – changes the clip playback tempo.
- **`Selected volume point`** *(visible after clicking a dot on the audio clip volume line)*:
  - **`Position in clip [s]:`**, **`Point volume:` (`dB`)** and the **`🗑 Delete point`** button.
- **Bottom controls and checkboxes:**
  - **`Ripple: move following clips`** *(checkbox)* – extending, shortening or dragging a clip onto the same track automatically moves the following clips (and linked ones).
  - **`✂ REMOVE GAPS`** *(button)* – removes all gaps between clips on the active track (moves clips left from `0.0s`). When the active track has short gaps `≤ 1s`, the button highlights red with a counter `● (N)`.
  - **`↩ UNDO (N)` / `↪ REDO (N)`** *(buttons)* – undo / redo changes with a counter of available steps.
  - **`ADD MARKER`** *(button)* – places a marker (triangle in the time ruler) at the playhead position.
  - **`LIST`** *(button)* – opens the `Marker List` window (jump `▶`, editing name, time, colour, adding and removing markers).
  - **`HISTORY`** *(button)* – opens the numbered history of all changes; clicking a selected entry reverts the project to the state before that edit.
  - **`MOVE on INSERT`** *(checkbox)* – when pasting (`Ctrl+V`), inserting a freeze frame (`F`), text (`T`) or importing media, it spreads existing clips to the right (when off: inserts onto a free or newly created track).
  - **`clip description`** *(checkbox)* – shows / hides black frames with the name and duration on timeline clips.
  - **`transition name`** *(checkbox)* – shows / hides labels with the transition name directly on the transition markers on the timeline.
  - **`gap blinking`** *(checkbox)* – turns on / off labels for long gaps `(X.Xs)` on the timeline.
  - **`gap blinking RED`** *(checkbox)* – turns on / off red blinking warnings for short gaps (`≤ 1.0s`).
  - **`Log fade`** and **`S-curve`** *(checkboxes, visible after selecting an audio clip)* – switch the fade-in / fade-out curve shape (unchecking both restores a linear curve).

#### 2. `SET` tab
Used for cropping and animating image / video transforms with keyframes.
- **`Keyframes`:**
  - **`⏱ Auto-keyframes (remember in frame)`** *(checkbox)* – every slider / field change automatically creates or updates a keyframe at the playhead position.
  - **`◀`** *(button)* – jump to the previous keyframe.
  - **`◆` / `◇`** *(button)* – adds or removes a keyframe in the current frame.
  - **`▶`** *(button)* – jump to the next keyframe.
  - **`🗑 Clear`** *(button)* – removes all keyframes from the clip.
  - **`↺ Reset`** *(button)* – restores all `SET` parameters to default values.
  - **Keyframe bar** – mini-timeline with keyframe diamonds and a blue playhead (click / drag scrolls through the clip).
- **`Transform`** *(each parameter has a `↺` button)*:
  - **`Position:`** (`X`, `Y`), **`Anchor:`** (`X`, `Y`), **`Zoom:`** (`%`), **`Rotation:`** (`°`).
- **`Cropping`:** **`Left:`**, **`Right:`**, **`Top:`**, **`Bottom:`** (`%`).
- **`Show motion and zoom vector in preview`** *(checkbox)* – draws the motion path, anchor point and target zoom frame in the preview.

#### 3. `Text` tab
Active for clips from the `TEXT` track (the `↺` button in the header resets the whole style; each row has its own `↺` reset):
- **`Layer name:`**, **`Source text:`** *(field grows automatically while typing)*.
- **`Font:`** *(with a typeface preview in the list)*, **`Font style:`** (`Regular`, `Bold`, `Italic`, `Bold Italic`), **`Font size:`**, **`Alignment:`** (`Left`, `Centre`, `Right`, `Justified`).
- Typography: **`Light:`**, **`Metric kerning:`**, **`Ligatures:`**, **`Line spacing:`**, **`Baseline shift:`**, **`Artificial bold:`**, **`Artificial italic:`**, **`Letter case:`** (`Normal`, `Uppercase`, `Small caps`), **`Underline:`**, **`Strikethrough:`**, **`Text box width:`**, **`Text box height:`**, **`Vertical text:`**.
- **`Fill:`** *(checkbox)*, **`Fill colour:`**, **`Fill type:`** (`Solid` / `Linear gradient`), **`Gradient start:`**, **`Gradient end:`**, **`Gradient angle:`**.
- **`Outline:`** and **`Outline 2:`** *(checkbox, colour, width, type: `Outer` / `Middle` / `Inner`)*.
- **`Background:`** *(checkbox, colour, opacity %, margin size, corner radius)*.
- **`Shadow:`** *(checkbox, colour, opacity %, angle, distance, size, blur)*.

---

### E. Timeline (`TIMELINE`) and its 3 modes
Above the timeline there are mode switches:
1. **`1. Slides / PPTX`** – full editing of PPTX layers (background, shapes, images, texts, tables, video, audio) and editing of object position / size in the preview.
2. **`2. Editing / Transitions`** – flattens the complex layers of each PPTX slide into a single `VIDEO 1` track + separate `TEXT` tracks + `AUDIO` tracks, which makes it easier to apply transitions at slide joints. For ordinary non-PPTX projects it keeps the original tracks without flattening.
   - **`⟳ Recalculate from Slides`** *(button visible in mode 2 for PPTX)* – manually recalculates the flattened clips from Timeline 1 again, keeping the set transitions.
3. **`3. ANIMATION Editing`** – opens a dedicated timeline for the animations of the current slide (or one selected element). The button colour tells you the state:
   - **Blue** – no animated objects on the current slide,
   - **Orange** – there are animated elements on the current slide (clicking opens the timeline of all animated elements of the slide),
   - **Green** – exactly 1 animated element is selected or mode 3 is active.

**Mouse operations on the timeline:**
- **Track headers (left side):** **`▲` / `▼`** buttons (move the track up / down), **`🔓` / `🔒`** padlock (turns the whole track on / off in the preview and export), dragging the bottom edge of a track changes its height, **RMB** opens the track menu (add / remove track, enable / disable, set as active, reverse track order).
- **Clip and transitions:** grabbing edges trims the length, clicking the audio line adds a volume point, **click / `Ctrl+click` / `Shift+click` on a transition square** selects the transition (dragging changes its length, `Delete` removes the transition). An orange-white rectangle with **`!`** warns about an accidental `Fade` + `Crossfade` overlap in the same place.
- **`Ctrl+A` key:** in the preview it selects all editable elements of the slide; on the timeline it selects all clips of the active track (or of the whole project, if nothing was selected).

---

### F. Export settings window (`Export MP4 – Settings`)
- **Checkbox `Export only the selected LoopIN–LoopOUT fragment`** *(when a loop is set)* – lets you export only the selected fragment instead of the whole video.
- **Export mode (radio buttons):**
  - **`Standard (quality)`** – quality encoding (`CRF`) with an approximate file-size estimate.
  - **`FILE SIZE (MB limit)`** – lets you type **`Max file size:`** (`MB`), click **`Fit bitrate to MB limit`** or set **`Video bitrate:`** (`kbps`) manually (2-pass `libx264` export).
- **Image and audio parameters:** **`Resolution:`** (presets or custom), **`Dimensions (W × H):`**, **`Frame count (FPS):`** (`24–60` or custom), **`Audio quality:`** (`64–320 kbps AAC`).
- **`SAVE` / `Cancel`** – confirms the parameters and goes to choosing the `.mp4` file name.

---

### G. Most important keyboard shortcuts
| Shortcut | Action |
|---|---|
| `Space` | Play / Pause |
| `S` | Split clip (and linked audio / video) at the playhead |
| `F` | Insert a 3s freeze frame at the playhead |
| `T` | Add a 5s text clip to the `TEXT` track |
| `Delete` / `Backspace` | Delete selected clips / transitions / volume point (or an empty active track) |
| `Ctrl+C` / `Ctrl+X` / `Ctrl+V` | Copy / Cut / Paste at the playhead |
| `Ctrl+Z` / `Ctrl+Shift+Z` (`Ctrl+Y`) | Undo / Redo |
| `Ctrl+A` | Select all (on the timeline or in the preview) |
| `F5` / `Esc` | Fullscreen preview (`Esc` closes fullscreen or inline editing) |
| `F2` / `Enter` | Edit the selected text or table in the preview |
| `Left` / `Right Arrow` | Move the playhead by 1 frame (or move the selected object in the preview by `1 px`, with `Shift` by `10 px`) |
| `Up` / `Down Arrow` | Jump to the start / end of the neighbouring clip |

---

### H. Context menus (RMB – right mouse button) on the timeline

#### 1. RMB on a track header (left column with the track name)
- **`🔒 Disable track (grey out)` / `🔓 Enable track`** – mutes / hides the whole track in the preview and excludes it from MP4 export.
- **`✓ Set as active`** – marks the track as active (e.g. for the `✂ REMOVE GAPS` button or pasting).
- **`▲ Move track up` / `▼ Move track down`** – moves the track by one level within its own type (`TEXT`, `VIDEO` or `AUDIO`).
- **`⇅ Reverse track order`** – reverses the order of all tracks on the timeline.
- **`+ Add TEXT track` / `+ Add VIDEO track` / `+ Add AUDIO track`** – creates a new track of the selected type.
- **`− Remove this track`** – removes the selected track *(if it contains clips, the program asks for confirmation)*.

#### 2. RMB on a clip (and on the volume line / point)
- **For volume points and lines (audio clips):**
  - `➕ Add volume point here` *(when the yellow volume line was clicked)*
  - `🗑 Remove volume point (Del)` *(when a volume point was clicked)*
  - `🗑 Remove all volume points` *(clears manual points, keeping the fade shape)*
- **Clip operations:**
  - `📋 Copy (Ctrl+C)`, `📋 Paste at playhead (Ctrl+V)`, `✂ Cut (Ctrl+X)`, `🗑 Delete (Del)`
  - `🔄 Replace… (choose a file from disk)` – replaces the clip's source file with another file of the same type from disk, keeping its timeline position, track, speed, transitions and links.
  - `✂ Split at playhead (S) - linked cuts both`
  - `❄ Insert freeze frame (3s) at playhead (F)`
  - `🔗 Link (selected together)` / `⛓️‍💥 Unlink` – joins or unjoins the selected clips (e.g. video + audio) into one group (`link_group`), so they move and cut together.
- **Quick value editing directly in the RMB menu:**
  - `Speed (step 0.01)`
  - `Duration (accuracy 0.001 s)`
  - `Volume [dB] (step 0.1 dB)`
  - `Fade IN [s]` and `Fade OUT [s]`

#### 3. RMB on an empty timeline area
- `📋 Paste at playhead position`
- `✂ Cut (Ctrl+X)`
- `T Insert text clip (5s) at playhead`
- `❄ Insert freeze frame (3s) at playhead`
- `✂ Remove gap (X.Xs) - move all clips after the gap` *(when clicked inside a gap)*
- `🔗 Link (selected together)` / `⛓️‍💥 Unlink`
- `+ Add TEXT track` / `+ Add VIDEO track` / `+ Add AUDIO track`

#### 4. RMB on a marker (triangle in the time ruler)
- `🎨 change colour` – changes the colour of the selected marker.
- `✏️ marker_name` – gives or changes the marker name (visible on hover and in the `LIST` window).
- `✕ Remove marker` – removes the marker.

---

### I. Additional mouse gestures on the timeline
- **Time ruler (top bar with seconds):** clicking or dragging moves the playhead (`scrub`) with snapping to markers, and at high zoom – to single frames. The mouse wheel over the ruler moves the playhead by **1 frame** (with `Ctrl` it zooms the timeline in / out). When you scroll the timeline down, a pinned time-ruler bar (`TimelineRulerHeader`) automatically appears above the scrollbar.
- **Changing track height:** grab and drag the horizontal border under any track (the cursor changes to a vertical arrow) to enlarge or shrink that track's height (e.g. for more convenient drawing of the audio envelope or viewing video frames).
- **Rectangle selection:** click on an empty timeline area and drag with the mouse to select many clips at once (with `Ctrl` or `Shift` it adds to the existing selection).
- **Double-clicking an empty area of the `TEXT` track:** immediately creates a new 5-second text clip at the clicked time point.
- **Volume line on audio clips:**
  - Clicking the yellow line adds a new volume point.
  - Dragging a point vertically changes the dB level (with snapping to the level of neighbouring points and a helper dashed line); the start / end point only moves vertically.
  - Dragging a line segment between points moves the whole volume segment.

---

### J. PPTX element editing windows, Drag & Drop and handling missing files
- **Dragging files from the desktop / Explorer (Drag & Drop):** dropping a `.pptx` file directly onto the program window opens the presentation (like `Open PPTX`). Dropping video / audio / image files inserts them at the playhead position.
- **`Edit text` window** *(double-click or `F2` / `Enter` on a PPTX text element in the preview)*: lets you edit the content, size (`6–200 pt`), alignment (`left` / `center` / `right`), bold, italic, underline, typeface and text colour.
- **`Edit table` window** *(double-click or `F2` / `Enter` on a PPTX table in the preview)*: lets you edit table cell content and the properties of the selected cell (`Font`, `Size`, `Alignment`, vertical `Anchor` `t` / `ctr` / `b`, `Bold`, `Italic`, `Underline`, `Text colour`, `Fill`) and copy the style to the whole table in one click with the **`Apply to whole table`** button.
- **Detecting missing files before export:** if after loading a project `.json` file some source materials were moved or deleted from disk, the program shows a warning with buttons:
  - **`Point to folder…`** – searches the indicated folder (and subfolders) and automatically re-links missing clips by file name,
  - **`Export anyway`** – renders missing fragments as a black screen / silence,
  - **`Cancel`** – aborts the export.

---

### K. Additional `.env` options, Canva backend endpoints and CLI diagnostics
- **Optional variables in the `.env` file** *(next to `CANVA_CLIENT_ID`, `CANVA_CLIENT_SECRET`, `CANVA_REDIRECT_URI`)*:
  - `CANVA_BACKEND_PORT` – local backend port (default `8765`),
  - `CANVA_SCOPES` – override of the default OAuth permission list,
  - `CANVA_TOKEN_FILE` – custom path for saving the token file (default `.canva_token.json`),
  - `CANVA_ACCESS_TOKEN` – fallback token passed directly via an environment variable (when the backend is not running),
  - `SEL_DIAG=1` – enables detailed selection and frame-drawing diagnostics in the logs (`[SEL-DIAG]`).
- **Endpoints of the local `canva_backend.py` server** *(available only from `127.0.0.1` / `localhost`)*:
  - `GET /` – WWW status page (login info, token expiry time and `Log in again` / `Log out` buttons),
  - `GET /login` – start of OAuth 2.0 + PKCE S256 login,
  - `GET /callback` – receiving the authorisation code from Canva and exchanging it for a token,
  - `GET /token` – returns JSON with just the `access_token` for the editor (automatically refreshes an expired token),
  - `GET /status` – returns JSON `{logged_in, expires_in}` without exposing tokens,
  - `POST /refresh` – forces a token refresh via `refresh_token`,
  - `GET /logout` – removes the locally saved token,
  - `GET /health` – returns `{"ok": true}`.
- **Diagnostic tool `pptx_coverage.py` from the command line (CMD):**
  - Compatibility report for a single file (prints the result and saves `RAPORT_<name>.json`):
    ```bash
    python pptx_coverage.py presentation.pptx
    ```
  - Batch test of a whole folder with presentations:
    ```bash
    python pptx_coverage.py --folder D:\presentations report.json
    ```
- **Diagnostic log files:** all startup messages, FFmpeg errors, PPTX import and Canva communication errors are saved to the **`debug.log`** file in the program folder (cleared on every start) and to a temporary system file (`%TEMP%\pptx_timeline_editor_debug.log`).

---

<a name="limits-and-restrictions"></a>
## 4. Limits and restrictions (PPTX and Canva)

### A. Missing transitions from PowerPoint
The following PowerPoint slide transitions are **not supported** and these animations are **missing** in the preview and export:
- **curtain**
- **spinning** *(PowerPoint's 3D spinning / Vortex effect; in 2D mode only the circular “Spinning” Wheel type is available)*
- **peeling** *(in PowerPoint XML it falls back to a plain `crossfade`, not to a page-peel effect)*
- **wrapping**
- **wind**
- **magic**
- **crack**
- **crushing**
- **paper plane**
- **rippling**
- **honeycomb**
- **sparkling**

In addition, the program does not support the **Morph** transition between slides.

---

### B. PowerPoint (`.pptx`) import limits
1. **Differences between the PowerPoint COM and Python/XML importers:**
   - **With `PowerPoint COM` enabled (Windows + installed PowerPoint):** shapes, charts, SmartArt, OLE objects and tables are rendered 1:1 by PowerPoint as transparent PNG images. The appearance is faithful, but complex objects (**charts, SmartArt, OLE objects such as embedded Excel**) are flat graphics — **you cannot change a chart's data series, SmartArt nodes or the OLE sheet in the editor**. Ordinary texts and tables keep metadata for local editing (double-click / `F2`), but after editing the text is re-rendered to a PNG image with fonts available in the system or extracted from the file.
   - **Without PowerPoint COM (Python/XML importer):**
     - **SmartArt (`dgm`)**, **3D objects / `contentPart` / OLE** have no dedicated parser – only a placeholder image from `mc:Fallback` will be shown (if the file contains one) or the element will disappear.
     - **Charts** are drawn only in a simplified fallback mode (basic bars / lines / pie chart without advanced PowerPoint formatting).
     - **Pattern fills (`pattFill`)**, some advanced shadows / 3D effects and image-filled shapes may be simplified or approximated.
     - **Embedded fonts** saved by PowerPoint with MicroType Express compression (flag `0x04`) cannot be unpacked — for the correct appearance they must be installed in Windows.
2. **Object animations (`<p:timing>`):**
   - Standard Entrance, Emphasis and Exit effects recognised in the XML tree are imported (45 defined effects in total).
   - **Motion paths** (any freely drawn curves in PowerPoint) and **interactive sequences (`interactiveSeq` – triggered by clicking a specific button on the slide)** are not supported and are skipped / simplified.
   - Animations set in PPTX as **`On click`** are imported by default as **`STOP`** (paused) – to make them play during export / playback, switch them to **`START`** (or change the trigger in the `Parameters` tab).

---

### C. Canva import limits
1. **No editable layers, texts, shapes or separate audio tracks from inside the project:**
   - The Canva API (MCP / REST) **does not expose the full layer tree, editable animations, transitions or separate music files**.
   - The **`Canva: MP4 - split into clips AUTO`** tool downloads a ready, rendered MP4 video from Canva, splits it into clips matching consecutive pages and exports separate WAV audio tracks from them.
   - After importing from Canva, **you cannot move or edit individual captions, photos or shapes inside Canva pages in the editor** (you can, however, trim clips, change their order, overlay your own texts from the `TEXT` track, transitions, `SET` cropping and adjust audio volume).
2. **Parameters and naming from the Canva API:**
   - MP4 export via the REST API forces the parameters `quality: "horizontal_720p"` and `export_quality: "regular"`.
   - Canva usually does not return the original music track names in metadata (or exposes them selectively depending on the asset type and permission scope) — then audio tracks get names based on the project title / ID and page number (`p. X (audio)`). Fully silent pages do not create empty audio clips.
3. **Request limits (`HTTP 429`) and import time for large projects:**
   - Because the editor exports each page separately (to precisely measure page times) and the whole project as one MP4 file, for multi-page projects Canva may temporarily return a `429 Too Many Requests` error. The client automatically waits and retries the requests, but for very large presentations the import can take several minutes (the maximum wait for a single call is 600 s).

---

### D. Additional technical limitations
- **PowerPoint COM works only on Windows:** on Linux and macOS the `PowerPoint COM` checkbox is inactive, and `.pptx` import always goes through the built-in Python/XML parser.
- **Editing tables imported via PowerPoint COM:** in COM mode the table looks 100% faithful (a render from PowerPoint), but after opening the `Edit table` window and saving changes its appearance is re-rendered by the local Python/PIL engine (some advanced PowerPoint styles may then look slightly different from the original COM render).
- **Animated object groups in PowerPoint COM:** for groups with transform animations (e.g. rotation, zoom, fly-in – other than plain `Appear`) the importer keeps the group as a whole as one graphic layer, to preserve the shared rotation point and transform (any text inside such groups is extracted to separate text layers).
- **No manual editing of Canva layouts (Option A) in the main toolbar:** the `canva_integration.py` module contains helper experimental classes for simple graphics (`CanvaSimpleGraphic`), but in the current editor interface only the automatic import of rendered video with page splitting is active (`Canva: MP4 - split into clips AUTO`).

---

## 5. Additional features and editor behaviour

### A. Automatic audio, GIF, font and clipboard handling
- **Automatic audio extraction from video files:** when importing video (from disk or from `.pptx`), if the file contains a non-silent audio stream, the program automatically checks its loudness (`volumedetect` from FFmpeg) and creates a synchronised, linked audio clip on the `AUDIO` track (taking into account the volume set in PowerPoint). Thanks to this, the video's soundtrack can be independently muted, trimmed, have envelope points drawn on it or be detached (`Unlink`).
- **Animated GIF files (e.g. confetti overlays from Canva / PPTX):** keep their frame animation both in the live preview and in MP4 export (with transparency, cropping, rotation and mirroring from PPTX supported). Selecting an animated GIF in the preview shows a `⏸` / `▶` button in the bottom-left corner of its frame to pause or resume the animation.
- **Fonts embedded in PPTX:** in Python/XML importer mode, uncompressed embedded fonts (`ppt/fonts/*.fntdata`) are automatically unpacked to the `fonts_embedded/` directory and installed per-user in Windows (`%LOCALAPPDATA%\Microsoft\Windows\Fonts`), so they are visible when rendering captions.
- **Pasting images from the system clipboard (`Ctrl+V`):** an image copied in an external program (screenshot, browser, PowerPoint) is automatically saved as a PNG file and inserted on the timeline at the playhead position after using `Ctrl+V` in the editor.
- **Layer optimisation on PPTX import:** unnecessary background layers (`BACKGROUND`) fully covered by an opaque image (`≥ 98%`) are automatically removed, and overlapping slide elements are packed onto the lowest free video tracks (keeping the layer order).

### B. Visual indicators on the timeline and the status bar
- **Playhead colour while editing:** when playback is stopped, the playhead line changes colour from red to **light green** if it exactly touches the start or end of any clip on an enabled track (makes precise cutting and butt-joining easier).
- **Yellow snapping lines (`snap`):** while moving, trimming or changing clip parameters, dashed yellow lines show the exact edge alignment relative to other clips, the timeline start or the playhead.
- **Animation marker `A` on a clip:** a white `A` in an **orange circle** at the end of a clip means an element with an active animation; a **grey circle** means all animations of this clip are stopped (`STOP`).
- **Red boundary line in `3. ANIMATION Editing` mode:** marks the maximum duration of the slide or selected element, beyond which animations cannot be extended or moved.
- **Bottom status bar:** shows current messages and the last console log entry in one line (hovering with the mouse shows the full text in a tooltip).

---

## 6. Full list of supported object animations (`Parameters` / `3. ANIMATION Editing`)

Besides slide transitions, the editor supports **45 single-object animations** (imported from `<p:timing>` in PPTX or added manually):
- **Entrance (13):** `Appear`, `Fade`, `Fly In` (8 directions), `Float In` (up / down), `Split` (4 directions), `Wipe` (4 directions), `Shape` (Circle, Diamond, Rectangle, Plus; in / out), `Wheel` (1, 2, 3, 4 or 8 spokes), `Random Bars` (horizontal / vertical), `Grow` (with rotation), `Zoom` (from object centre / from slide centre), `Spin` (1–3 turns, X / Y axis), `Bounce`.
- **Emphasis (19):** `Pulse`, `Circle Pulse` (colour), `Teeter`, `Spin` (90° / 180° / 360° / 720°, clockwise / counter-clockwise), `Grow` (125% / 150% / 200%), `Shrink` (75% / 50% / 25%), `Darken` (30% / 50% / 70%), `Lighten` (30% / 50% / 70%), `Transparency` (25% / 50% / 75% / 90%), `Object Colour`, `Complementary Colour`, `Line Colour`, `Fill Colour`, `Brush Colour`, `Font Colour`, `Underline`, `Temporary Bold`, `Bold Reveal`, `Wave`.
- **Exit (13):** `Disappear`, `Fade`, `Fly Out` (8 directions), `Float Out` (down / up), `Split`, `Wipe`, `Shape`, `Wheel`, `Random Bars`, `Shrink and Spin`, `Zoom Out`, `Spin`, `Bounce`.

---

## 7. PPTX compatibility report (`pptx_coverage.py`)

The `pptx_coverage.py` module analyses the raw XML code inside the `.pptx` package and classifies each object with the status: `OK`, `DEGRADED` (simplified), `FALLBACK` (replacement), `IGNORED` or `UNKNOWN`, calculating the presentation coverage percentage.
- **In the editor:** the compatibility table window opens automatically after loading a presentation in **Python/XML** mode (without `PowerPoint COM`) if the detected coverage is less than `100%`. In this window the **`Export to PDF`** button is available (requires the `reportlab` library).
- **From the command line:**
  ```bash
  python pptx_coverage.py file.pptx
  python pptx_coverage.py --folder D:\presentations report.json
  ```

---

## 8. Working files and repository (`.gitignore`)

The `.gitignore` file protects against accidentally sending secrets and temporary files to GitHub:
- **Canva secrets and tokens:** `.env`, `*.token`, `token*.json` *(and local backend session files `.canva_token.json` / `.canva_pending.json`)*
- **Logs and diagnostics:** `debug.log`, `DIAGNOZA_*.txt`
- **Cache and unpacked fonts:** `__pycache__/`, `*.pyc`, `*.pyo`, `fonts_embedded/`

---

## 9. Timeline colour legend, mode synchronisation and technical details

### A. Clip colours and transition marker colours on the timeline
- **Clip colours:**
  - **Orange:** clips on the `TEXT` track.
  - **Blue:** PPTX slides (`slide`).
  - **Light blue:** freeze frames (`freeze`).
  - **Purple:** video files and images / layered elements on `VIDEO` tracks.
  - **Grey-blue:** animations in `3. ANIMATION Editing` mode set to `STOP` (disabled).
  - **Green:** audio clips (with a yellow volume line, envelope points and a white waveform).
  - **Dark grey:** clips on a disabled track (locked with the `🔒` padlock).
  - **Yellow border:** currently selected clip or selected transition.
- **Transition marker colours:**
  - **Black with a white frame and white diagonal lines:** `Fade IN` / `Fade OUT` (`/`) and `Crossfade (Fade)` / `Dip to Black` (`\`).
  - **White with black lines:** `Dip to White`.
  - **Yellow:** `Zoom In` / `Zoom Out`.
  - **Turquoise (horizontal lines):** `Slide / Push (simple)`.
  - **Emerald green:** **2D** transitions (15 PowerPoint effects).
  - **Purple:** **3D** transitions (12 PowerPoint effects).
  - **Red-orange with white diamonds and `!`:** warning about overlapping `Fade` and `Crossfade` / `Dip to Black` in the same place.

### B. How `Timeline 1 / 2 / 3` modes and project (`.json`) saving work
- **Incremental flattening to `2. Editing / Transitions`:** when switching to Timeline 2, the program recalculates only the changed time ranges (cache by content hash):
  - static ranges are saved as single PNG images,
  - clean single video without overlays and keyframes is passed through without re-encoding,
  - dynamic ranges (video with overlays, GIFs, `SET` keyframes, object animations) are rendered to short working MP4 segments.
- **Synchronisation of `TEXT` tracks:** text tracks and their clips are automatically synchronised bidirectionally between `1. Slides / PPTX` and `2. Editing / Transitions`. In mode `2.` only text clips can be directly selected and edited in the preview.
- **Rules in `3. ANIMATION Editing` mode:**
  - Moving and stretching clips on the timeline (or in the `Parameters` panel) immediately saves the animation `Start` and `Duration` in `1. Slides / PPTX`.
  - By default, both gap-signalling checkboxes (`gap blinking` and `gap blinking RED`) are turned off at startup in mode 3, but they can be manually turned on in the panel.
- **Project saving (`.json`):** saves the full state of `Timeline 1`, the cache / layout of `Timeline 2`, information about the active timeline mode and markers. Each of the modes `1 / 2 / 3` keeps its own `UNDO / REDO` history during the session.

### C. MP4 export technical details and orphaned PPTX media
- **Video and audio encoding in export:** video is saved in H.264 format (`libx264`, `yuv420p`, `setsar=1`, keeping *letterbox* proportions), and audio tracks are mixed (`amix`) and encoded to `AAC` (`64–320 kbps` per settings).
- **`FILE SIZE (MB limit)` mode:** uses two-pass **2-pass `libx264`** encoding for the calculated bitrate (with an automatic emergency fallback to 1-pass ABR if the first pass fails).
- **Naming when exporting a loop:** with an active `LoopIN–LoopOUT` range, the proposed output file name automatically takes the form `LIN<start>s-LOUT<end>s.mp4`.
- **Orphaned media from PPTX:** files in `ppt/media/` embedded inside the `.pptx` archive but not used on any slide are inserted at the end of the timeline with the suffix `(orphaned)` (audio and video in COM mode, as well as images in Python/XML mode).

### D. Keyboard shortcuts in the fullscreen window (`FULL (F5)`)
| Shortcut / gesture | Action in the fullscreen window |
|---|---|
| `F5` / `Esc` | Close fullscreen |
| `Space` | Play / Pause |
| `Left` / `Right Arrow` | Move the playhead by 1 frame |
| `Up` / `Down Arrow` | Jump to the previous / next clip |
| Scroll over the time bar | Scroll by 1 frame |
| Scroll over the image / `Ctrl + LMB` | Preview zoom / moving the zoomed image |

### E. Preview object editing details, auto-scroll and clip time limits
- **Multi-selection and handle scaling in the preview:**
  - `Shift + click` on an object in the preview adds the element to the selection or removes it from it (you can move and scale many objects at once).
  - **Corner handles** scale the object **proportionally** – for clips from the `TEXT` track they also automatically recalculate the font size (`font_size`).
  - **Mid-edge handles** change width or height independently – for `TEXT` clips they modify the text box dimensions (`box_width` / `box_height`), changing where lines wrap.
- **Automatic timeline scrolling during playback:** during `▶ PLAY`, when the playhead passes half of the visible timeline width, the view automatically scrolls right, following the playhead.
- **Clip length limits and the `RESET` volume button:**
  - **Audio and video** clips cannot be extended on the timeline beyond the real duration of the source file (`original_duration` taking into account `trim_start` and `Speed`).
  - Clips of type **slide, image, freeze frame and text** have no upper length limit – they can be extended freely.
  - The `RESET` button next to the `Volume:` parameter in the `Parameters` tab restores the clip volume to the **measured peak level (`peak dB`) of the source file** (or `0.0 dB` if there is no measurement).
- **Rasterisation of EMF/WMF vector files (Python/XML mode):** for PPTX placeholder objects saved as `.emf` / `.wmf` (e.g. embedded OLE tables) the editor converts them to PNG via native Windows GDI (or via `soffice` from LibreOffice, if available in the system).

---




