# 📊 Dodatek do PowerPointa: Standaryzacja raportów i szybkie udostępnianie prezentacji

*Przeczytaj w innych językach: [English](README.md), [한국어](README.ko.md), [Polski](README.pl.md)*

> **Mniej pracy przy formatowaniu · Jednolite czcionki i układ · Szybkie wysyłanie slajdów e-mailem**

**Dodatek do PowerPointa (VBA/RibbonX)** powstał z myślą o ograniczeniu powtarzalnej pracy ręcznej przy łączeniu i wykańczaniu raportów zarządczych przygotowywanych przez różne działy.

Scalanie slajdów od wielu autorów często wiąże się ze żmudnym poprawianiem czcionek, wyrównywaniem nagłówków, nanoszeniem klauzul poufności i numeracji stron. Dodatek pozwala ujednolicić wygląd prezentacji jednym kliknięciem oraz szybko wysłać wybrane slajdy do weryfikacji e-mailem bezpośrednio z poziomu programu PowerPoint.

<p align="center">
  <img src="assets/ppt_addin_infographic.svg" width="950" alt="Dodatek do PowerPointa - Architektura techniczna i automatyzacja">
</p>

![Przegląd dodatku PPT Ribbon](assets/manual.en.png)

## Zastosowania w pracy biurowej

| Sytuacja | Funkcja na wstążce | Rezultat |
| :--- | :--- | :--- |
| Szybka weryfikacja robocza | `Send` | Wyślij wybrane slajdy do siebie, podając tylko zakres slajdów i temat |
| Dystrybucja tego samego pliku do różnych odbiorców | `Send via Notes` | Wykorzystaj odbiorców, temat, treść, załącznik i opcje obrazu zapisane w notatkach slajdu |
| Wykończenie raportu zarządczego | `Apply Font` + `Template Tools` | Zastosuj standardowe czcionki, linie tytułowe, klauzule poufności i numerację stron |
| Błyskawiczne udostępnienie slajdu na czacie/mailu | `Copy Slide as PNG` | Skopiuj bieżący slajd do schowka jako obraz PNG o szerokości Slide Width z karty Narzędzia główne (domyślnie 1000 px) |
| Eksport slajdów jako obrazy | `Export Images` | Zapisz widoczne slajdy jako pliki PNG |

Znaczenie `Notatek Slajdu 1`, `Notatek Slajdu 2` i `Notatek Slajdu 3` jest definiowane przez użytkownika (np. Slajd 1: przegląd roboczy zespołu, Slajd 2: pełna dystrybucja miesięczna, Slajd 3: podsumowanie dla zarządu).

---

## Przewodnik po funkcjach

### 1. Dystrybucja e-mail
- **`Send`**: Wpisz zakres w polu `Slides` (np. `All`, `1-5`, `1~5`, `1,3,5`) i sprawdź temat. Wiadomość jest wysyłana na adres e-mail bieżącego użytkownika bez zbędnych okien dialogowych.
- **`Settings`**: Menu grupujące kontur obrazu, dołączanie oryginalnego pliku PPT, format PNG/JPG oraz szerokość slajdu.
- **`Est. Size`**: Szacuje rozmiar wiadomości. Dodatek ostrzega przy przekroczeniu 10 MB i blokuje wysyłkę od 20 MB.
- **`Attach PPT`**: Przed dołączeniem sprawdza, czy oryginalny plik prezentacji został zapisany.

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

1. Pobierz plik dodatku **`PLToolsPPTAddin-vX.Y.Z.ppam`** z zakładki **[Releases](https://github.com/KwangBeomPark/03_vba_PPT_Addin/releases)**.
2. Otwórz program PowerPoint, przejdź do: **Opcje** → **Dodatki** → wybierz **Dodatki programu PowerPoint** na dole i kliknij **Przejdź...**.
3. Kliknij **Dodaj nowy...**, wskaż pobrany plik `.ppam` i włącz dodatek.
4. Na wstążce programu PowerPoint pojawi się dedykowana karta narzędziowa.

---

## 📄 Licencja

Projekt jest objęty licencją MIT. Szczegóły w pliku [LICENSE](LICENSE).
