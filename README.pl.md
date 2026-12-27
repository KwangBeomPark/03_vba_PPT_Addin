# 📊 Dodatek do PowerPointa: Standaryzacja raportów i szybkie udostępnianie prezentacji

*Przeczytaj w innych językach: [English](README.md), [한국어](README.ko.md), [Polski](README.pl.md)*

**[📘 Instrukcja na jednej stronie](#instrukcja-na-jednej-stronie)** · **[🎬 Pokaz (62 s)](#zobacz-jak-to-działa)** · **[⬇️ Pobierz instrukcję (PPT)](https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.pl.pptx)**

> **Mniej pracy przy formatowaniu · Jednolite czcionki i układ · Szybkie wysyłanie slajdów e-mailem**

**Dodatek do PowerPointa (VBA/RibbonX)** powstał z myślą o ograniczeniu powtarzalnej pracy ręcznej przy łączeniu i wykańczaniu raportów zarządczych przygotowywanych przez różne działy.

Scalanie slajdów od wielu autorów często wiąże się ze żmudnym poprawianiem czcionek, wyrównywaniem nagłówków, nanoszeniem klauzul poufności i numeracji stron. Dodatek pozwala ujednolicić wygląd prezentacji jednym kliknięciem oraz szybko wysłać wybrane slajdy do weryfikacji e-mailem bezpośrednio z poziomu programu PowerPoint.

<p align="center">
  <img src="assets/ppt_addin_infographic.svg" width="950" alt="Dodatek do PowerPointa - Architektura techniczna i automatyzacja">
</p>

## Instrukcja na jednej stronie

<p align="center">
  <a href="https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.pl.pptx"><img src="docs/manual/PLTools_Manual.pl.png" width="926" alt="Instrukcja PL Tools na jednej stronie: wyrównanie pól w grupie Adjust, tabele z Table Lines, czcionki z Apply Font, numery kroków Alt P L B, trzy kroki na początek i pomoc w razie problemów"></a>
</p>

*Kliknij obraz, aby pobrać dwustronicową instrukcję PowerPoint z pokazem (około 3,7 MB). Nagranie odtwarza się w pokazie slajdów (F5). Inne języki:* [한국어](https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.ko.pptx) · [English](https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.en.pptx)

## Zobacz, jak to działa

<p align="center">
  <img src="assets/pltools-demo.pl.gif" width="926" alt="Pokaz PL Tools z polskimi napisami: wyrównanie pól, porządkowanie tabeli, jednolite czcionki i numerowanie kroków instrukcji">
</p>

*62 s, nagranie w PowerPoincie na przykładowych danych. Czcionki pochodzą z ustawień `Apply Font`; w pokazie są to czcionki domyślne.*

## Zastosowania w pracy biurowej

| Sytuacja | Funkcja na karcie PL Tools | Rezultat |
| :--- | :--- | :--- |
| Szybka weryfikacja robocza | `Send to me` | Wyślij wybrane slajdy do siebie, podając tylko zakres slajdów |
| Dystrybucja tego samego pliku do różnych odbiorców | `Send via Notes` | Wykorzystaj odbiorców, temat, treść, załącznik i opcje obrazu zapisane w notatkach slajdu |
| Wykończenie raportu zarządczego | `Apply Font` + `Add Title` | Zastosuj standardowe czcionki, linie tytułowe, klauzule poufności i numerację stron |
| Błyskawiczne udostępnienie slajdu na czacie/mailu | `Copy Slide` | Skopiuj bieżący slajd do schowka jako obraz o szerokości Slide Width z menu `Settings` (domyślnie 1000 px) |
| Instrukcja krok po kroku | `Add Badge` + `Notes Box` + `Renumber Badges` | Ponumeruj kroki na zrzucie ekranu, opisz je obok i uzupełnij numerację po usunięciu jednego z nich |
| Tabela w raporcie | `Table Lines` | Jedno kliknięcie zostawia linie tylko nad i pod nagłówkiem oraz na dole tabeli |
| Porządkowanie pól tekstowych | `Merge Text` / `Split Text` | Połącz kilka pól w jedno albo podziel pole tam, gdzie zmienia się rozmiar tekstu |
| Eksport slajdów jako obrazy | `Export Images` | Zapisz widoczne slajdy jako pliki PNG |

Znaczenie `Notatek Slajdu 1`, `Notatek Slajdu 2` i `Notatek Slajdu 3` jest definiowane przez użytkownika (np. Slajd 1: przegląd roboczy zespołu, Slajd 2: pełna dystrybucja miesięczna, Slajd 3: podsumowanie dla zarządu).

---

## Przewodnik po funkcjach

Wszystkie przyciski karty PL Tools:

![Wszystkie przyciski karty PL Tools według grup](assets/manual.pl.png)

### 1. Dystrybucja e-mail
- **`Send to me`**: Wpisz zakres w polu `Slides` (np. `All`, `1-5`, `1~5`, `1,3,5`) i kliknij. Wiadomość z tematem `[PL Tools] <tytuł prezentacji>` trafia na Twój adres e-mail bez dodatkowych pytań.
- **`Settings`**: Menu grupujące kontur obrazu, dołączanie oryginalnego pliku PPT, format PNG/JPG oraz szerokość slajdu.
- **Limit rozmiaru**: Przed wysłaniem dodatek sumuje rozmiar obrazów i załącznika, pyta o zgodę powyżej 10 MB i nie wysyła wiadomości od 20 MB.
- **`Attach PPT file`** (w menu `Settings`): Przed dołączeniem sprawdza, czy oryginalny plik prezentacji został zapisany.

### 2. Notatki slajdów jako szablony wysyłki
Funkcja `Send via Notes` odczytuje blok `[PL_TOOLS_EMAIL]` z notatek wybranego slajdu (1, 2 lub 3). Etykiety przycisków na wstążce aktualizują się dynamicznie w zależności od konfiguracji i znacznika `[Mail]`.

Przykładowy blok konfiguracyjny w notatkach:
```text
[PL_TOOLS_EMAIL]
[Mail]Do Kierownika[/Mail]
[TO]
jan.kowalski@firma.pl
anna.nowak@firma.pl
[/TO]
[CC]
dyrektor@firma.pl
[/CC]
[SUBJECT]
Tygodniowy raport statusu
[/SUBJECT]
[SLIDES] 1-5 [/SLIDES]
[OUTLINE] False [/OUTLINE]
[ATTACH_PPT] False [/ATTACH_PPT]
[WIDTH] 1000 [/WIDTH]
[BODY]
Szanowni Państwo,

W załączeniu przesyłam podsumowanie tygodnia.
[/BODY]
[/PL_TOOLS_EMAIL]
```

---

## 🚀 Instalacja i aktualizacja dodatku

1. Pobierz instalator **`App03_PLToolsPPTAddin_Setup_v<wersja>.exe`** z zakładki **[Releases](https://github.com/KwangBeomPark/03_vba_PPT_Addin/releases)**.
2. Zamknij program PowerPoint i uruchom instalator. Uprawnienia administratora nie są potrzebne, a starsze wersje PL Tools zostaną usunięte.
3. Po otwarciu programu PowerPoint karta **PL Tools** znajduje się tuż za kartą Narzędzia główne. Aby wysyłać e-maile, najpierw ustaw domenę i serwer SMTP na karcie Deweloper.
4. Gdy pojawi się nowa wersja, przycisk `Check Updates` zmieni się w czerwony `New vX.Y.Z`.

Pełny opis funkcji: [README w języku angielskim](README.md).

---

## 📄 Licencja

Projekt jest objęty licencją MIT. Szczegóły w pliku [LICENSE](LICENSE).
