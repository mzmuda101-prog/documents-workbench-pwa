// @ts-check
// „Co nowego”: lista zmian w wydaniach. Po aktualizacji okno pokazuje się samo (raz na wersję),
// a całą listę da się zawsze otworzyć z menu ⋯ → Pomoc → Co nowego — treść nie znika razem z dymkiem.
// Przy wydaniu (npm run release) dopisz NA GÓRZE wpis z nową wersją; skrypt przypomina, gdy go brak.

/* global APP_BUILD_VERSION, appDialog, t, currentLang */

const WHATS_NEW = [
  {
    v: "v1.02.38",
    pl: [
      "Napis „Wczytywanie dokumentu…” nie kręci się już bez końca. Gdy plik albo internet nie odpowiada, aplikacja mówi, co się stało, i podsuwa „Otwórz plik…”.",
      "Dokumenty i pliki PDF otwierają się od razu po „Aktualizuj”, także przy słabym internecie.",
      "Gdy pliku z „Ostatnio otwierane” nie da się odczytać, otwiera się jego kopia z ostatniego otwarcia, z wyraźną informacją.",
    ],
    en: [
      "“Loading document…” no longer spins forever. When a file or the internet does not respond, the app says what happened and offers “Open file…”.",
      "Documents and PDFs open right after “Update”, even on a weak connection.",
      "When a file from “Recently opened” cannot be read, the app opens its copy from the last time and clearly says so.",
    ],
  },
  {
    v: "v1.02.37",
    pl: [
      "Przewodnik po aplikacji opisuje dzisiejszy wygląd: wstążkę z kartami, panele i nazwy przycisków, także na telefonie.",
      "W przewodniku doszły: obramowanie strony, pliki z hasłem, sprawdzanie pliku przed zapisem, poprzednie wersje i powrót do ostatniego dokumentu.",
    ],
    en: [
      "The app guide (in Polish) now matches the current interface: the tabbed ribbon, panels and button names, also on a phone.",
      "The guide now also covers page borders, password-protected files, the check before saving, previous versions and reopening your last document.",
    ],
  },
  {
    v: "v1.02.36",
    pl: [
      "Pobrany model Asystenta AI zostaje na urządzeniu po aktualizacji aplikacji. Nie trzeba go już pobierać od nowa po każdym wydaniu.",
      "Zakreślony tekst, który w Wordzie ma też cieniowanie, pokazuje kolor zakreślacza, jak w Wordzie. Pisanie obok nie kasuje już zakreślenia w zapisanym pliku.",
    ],
    en: [
      "The downloaded AI assistant model stays on your device after an app update. You no longer need to download it again after every release.",
      "Highlighted text that also has shading in Word now shows the highlight color, as in Word. Typing next to it no longer removes the highlight from the saved file.",
    ],
  },
  {
    v: "v1.02.35",
    pl: [
      "Otwarte jest zawsze tylko jedno menu. Ekran „Plik”, menu trybu, ⋯ i okienka paska nie nakładają się już na siebie.",
      "Wstążka Klasyczna: Punktory i ich strzałka to jeden przycisk, bez drugiej takiej samej ikony obok.",
      "Strzałka przy Punktorach świeci się tylko wtedy, gdy jej menu jest otwarte.",
      "Wstaw → Pole formularza: „Więcej opcji pola…” i „Lista wyboru” otwierają okno przy przycisku, a nie na środku ekranu.",
      "Wstążka „Tylko karty”: po wybraniu koloru albo innego polecenia rząd przycisków sam się zwija i odsłania kartkę.",
      "Szybki drugi klik w „Plik” zawsze zamyka ten ekran.",
    ],
    en: [
      "Only one menu is open at a time. The File screen, the mode menu, ⋯ and the toolbar pop-ups no longer overlap.",
      "Classic ribbon: Bullets and its arrow are one button, with no second identical icon beside it.",
      "The arrow next to Bullets is lit only while its menu is open.",
      "Insert → Form field: “More field options…” and “Drop-down list” open the window next to the button instead of mid-screen.",
      "“Tabs only” ribbon: after you pick a color or another command, the row of buttons folds away and uncovers the page.",
      "A quick second click on File always closes that screen.",
    ],
  },
  {
    v: "v1.02.34",
    pl: [
      "Po powrocie do aplikacji ostatni dokument Worda albo PDF otwiera się sam: w tym samym miejscu, trybie i powiększeniu, razem z niezapisanymi zmianami. Działa przez 12 godzin i tylko na tym urządzeniu.",
      "Dokument, który zamkniesz, nie wraca. Pliki z hasłem i pliki większe niż 25 MB też nie wracają same.",
      "Intro gra najwyżej raz na 12 godzin.",
      "Zainstalowana aplikacja na Androidzie i na komputerze: kliknięcie ikony wraca do otwartego okna, a plik z „Otwórz za pomocą” wchodzi do niego jako nowa karta.",
      "Ten sam plik otwarty ponownie po zmianie w innym programie wczytuje się w nowej wersji, a przy niezapisanych zmianach aplikacja najpierw pyta.",
      "Długie PDF-y zajmują znacznie mniej pamięci, więc telefon rzadziej zamyka aplikację w tle.",
    ],
    en: [
      "When you come back to the app, your last Word document or PDF opens by itself: at the same place, mode and zoom, with your unsaved changes. This works for 12 hours and only on this device.",
      "A document you close does not come back. Password-protected files and files over 25 MB do not come back by themselves either.",
      "The intro plays at most once every 12 hours.",
      "Installed app on Android and on a computer: tapping the icon returns to the open window, and a file from “Open with” joins it as a new tab.",
      "Opening the same file again after another program changed it loads the new version; if you have unsaved changes, the app asks first.",
      "Long PDFs use much less memory, so your phone closes the app in the background less often.",
    ],
  },
  {
    v: "v1.02.33",
    pl: [
      "Strzałka przy literze A zmienia teraz tylko kolor liter. Zakreślacz ma własny przycisk obok, więc nie da się już przypadkiem pokolorować tła.",
      "Kolory zakreślacza w dokumencie są takie same jak na kafelku i w Wordzie. Jaskrawozielony jest naprawdę jaskrawy, a ciemnożółty z plików Worda wreszcie widać.",
      "Telefon: pod ikonami koloru i zakreślacza widać ostatnio wybrany kolor, a przycisk otwartego menu jest podświetlony. Pasek nie przeskakuje przy zaznaczaniu.",
      "Telefon i iPad: z jednego menu do drugiego przechodzisz jednym stuknięciem, a strzałki są większe.",
      "Ikona i jej strzałka mają wspólną ramkę, więc widać, co do czego należy.",
      "Po kliknięciu ¶, Cofnij albo Ponów możesz od razu pisać dalej, a na wstążce Klasycznej klik w podpis nie gubi zaznaczenia.",
    ],
    en: [
      "The arrow next to the letter A now changes only the text color. The highlighter has its own button beside it, so you can no longer color the background by accident.",
      "Highlight colors in the document now match the swatch and Word. Bright green is really bright, and dark yellow from Word files is finally visible.",
      "Phone: the last color you picked shows under the color and highlighter icons, and the button of an open menu is lit. The bar no longer jumps when you select text.",
      "Phone and iPad: one tap takes you from one menu to another, and the arrows are bigger.",
      "An icon and its arrow share one frame, so you can see what belongs together.",
      "After clicking ¶, Undo or Redo you can keep typing right away, and in the Classic ribbon clicking a label keeps your selection.",
    ],
  },
  {
    v: "v1.02.32",
    pl: [
      "Obramowanie strony: Układ → Obramowanie strony… (na telefonie w pasku Edycji, w grupie Układ). Ramka albo ramka z cieniem, dowolne boki, linia ciągła, podwójna, przerywana lub kropkowana, grubość, kolor i odstęp.",
      "Ramkę można dać na całym dokumencie, w bieżącej sekcji, tylko na pierwszej stronie albo na wszystkich oprócz pierwszej.",
      "Obramowanie z plików Worda widać teraz w Czytaniu, w Edycji, w podglądzie wydruku i w PDF, w tych samych miejscach co w Wordzie.",
      "Gdy ramka stoi tak blisko krawędzi, że drukarka mogłaby ją uciąć, okienko i podgląd wydruku o tym mówią.",
      "Ozdobne ramki z obrazków zostają w pliku nietknięte, ale aplikacja ich nie rysuje. Okienko ostrzega, zanim zamienisz taką ramkę na zwykłą linię.",
      "Plik z inną pierwszą stroną: w Czytaniu i w Edycji dalsze strony pokazują teraz swój nagłówek, tak jak wydruk.",
    ],
    en: [
      "Page borders: Layout → Page borders… (on a phone in the editing bar, in the Layout group). A box or a box with a shadow, any sides, a solid, double, dashed or dotted line, width, color and distance.",
      "The border can go on the whole document, the current section, the first page only or every page except the first.",
      "Page borders from Word files now show in Reading, in Editing, in the print preview and in the PDF, in the same places as in Word.",
      "When a border is so close to the edge that a printer could cut it off, the dialog and the print preview tell you.",
      "Decorative picture borders stay untouched in the file, but the app does not draw them. The dialog warns you before you replace one with a plain line.",
      "Files with a different first page: in Reading and Editing, the following pages now show their own header, like the printout.",
    ],
  },
  {
    v: "v1.02.31",
    pl: [
      "Gdy PDF jest uszkodzony albo nie da się go otworzyć, to, co masz na ekranie, zostaje: poprzedni PDF w tym samym miejscu i powiększeniu, a dokument Worda razem z „Cofnij”. Pojawia się komunikat, co się stało.",
      "„Cofnij” i „Ponów” zostają przy dokumencie, gdy przejdziesz na inną kartę i wrócisz. PDF z hasłem nie pyta o hasło drugi raz po powrocie na jego kartę.",
      "Tekst naraz podkreślony i przekreślony pokazuje obie kreski. Dotąd widać było tylko jedną.",
      "„Zapisz jako” dla pliku z hasłem otwiera okno wyboru miejsca także przy wolnym dysku, zamiast od razu pobierać plik.",
      "Zapis tuż po klawiszu Tab zawsze ma ten tabulator w pliku.",
      "Okienka, np. „Czcionka”, nie przewijają się już same w chwili, gdy w nich klikasz.",
      "W widoku mobilnym wiersze ze znakami takimi jak ✓ i ⌘ mają właściwą wysokość także po obróceniu telefonu.",
    ],
    en: [
      "When a PDF is damaged or cannot be opened, what you have on screen stays: the previous PDF at the same place and zoom, or the Word document together with Undo. A message tells you what happened.",
      "Undo and Redo stay with the document when you switch to another tab and come back. A password-protected PDF does not ask for its password again when you return to its tab.",
      "Text that is both underlined and struck through shows both lines. Until now only one was visible.",
      "Save As for a password-protected file opens the location picker even on a slow disk, instead of downloading the file straight away.",
      "Saving right after pressing Tab always keeps that tab in the file.",
      "Small windows such as Font no longer scroll by themselves while you are clicking in them.",
      "In the mobile view, lines with characters such as ✓ and ⌘ have the right height, also after you rotate the phone.",
    ],
  },
  {
    v: "v1.02.30",
    pl: [
      "Kilka wklejonych wierszy zwykłego tekstu dostaje format, który pokazują przyciski (np. pogrubienie), także wtedy, gdy tuż przed wklejeniem skasujesz cały tekst. Dotąd format gubił się od drugiego wiersza.",
      "Tekst wpisany albo wklejony na końcu linku nie staje się już częścią linku. Z włączonym „B” jest po prostu pogrubiony, bez niebieskiego koloru i podkreślenia, jak w Wordzie.",
      "Pogrubienie, krój, rozmiar i inne formaty włączone w pustym akapicie zostają, gdy przejdziesz gdzie indziej i wrócisz, a także po Enterze i po ponownym otwarciu pliku.",
      "Na telefonie „Cofnij” jest czynne od pierwszej litery wpisanej w polu tekstowym. Dotąd zostawało szare aż do wyjścia z pola.",
      "Stuknięcie w akapit, którego nie da się edytować (np. z podziałem strony w środku), od razu mówi dlaczego. Dotąd litery po prostu się nie pojawiały.",
      "W podglądzie wydruku menu „Marginesy” otwiera się nad kartkami, a nie pod nimi.",
    ],
    en: [
      "Several pasted lines of plain text take the format shown on the buttons (such as bold), also right after you delete all the text. Until now the format was lost from the second line on.",
      "Text typed or pasted at the end of a link no longer becomes part of the link. With B turned on it is simply bold, without the blue colour and underline, as in Word.",
      "Bold, font, size and other formats turned on in an empty paragraph stay when you go elsewhere and come back, and also after Enter and after reopening the file.",
      "On a phone, Undo is available from the first letter typed in a text box. Until now it stayed grey until you left the box.",
      "Tapping a paragraph that cannot be edited (for example one with a page break inside) tells you why straight away. Until now the letters simply did not appear.",
      "In print preview the Margins menu opens above the pages instead of underneath them.",
    ],
  },
  {
    v: "v1.02.29",
    pl: [
      "Przypisy numerowane „od nowa na każdej stronie” liczą teraz prawdziwe strony, tak jak w Wordzie: w Czytaniu, w Edycji, w podglądzie wydruku i w PDF. Gdy dopiszesz tekst i przypis przejdzie na następną stronę, numery poprawią się same.",
      "Przypis z własnym znakiem (np. * albo †) pokazuje swój znak w tekście i na liście przypisów, a kolejne zwykłe przypisy nie przeskakują o numer. Znak zostaje po edycji, Cofnij, wklejeniu i zapisie do pliku .docx.",
    ],
    en: [
      "Footnotes that restart on each page now follow the real pages, as in Word: in Reading, Editing, print preview and PDF. When you add text and a footnote moves to the next page, the numbers update by themselves.",
      "A footnote with its own mark (such as * or †) shows that mark in the text and in the note list, and the ordinary footnotes after it no longer skip a number. The mark survives editing, Undo, pasting and saving to .docx.",
    ],
  },
  {
    v: "v1.02.28",
    pl: [
      "Przyciski „Narzędzia edycji”, „Gotowe teksty”, „Pola do uzupełnienia” i „Formularz” podświetlają się, gdy ich panel jest otwarty, a drugie kliknięcie go zamyka. „Plik” i przełącznik Czytanie/Edycja też pokazują, że są otwarte.",
      "Drugie kliknięcie w „Link”, „Komentarz”, „Zakładka” albo „Nagłówek i stopka” zamyka okienko, zamiast otwierać je od nowa. Nagłówek i stopka po zamknięciu klawiszem Esc oddaje kursor do dokumentu.",
      "Po zamknięciu okna otwartego z menu ⋯ na telefonie fokus klawiatury wraca na przycisk menu.",
    ],
    en: [
      "The Editing tools, Snippets, Placeholders and Form buttons are highlighted while their panel is open, and a second click closes it. File and the Reading/Editing switch also show that they are open.",
      "A second click on Link, Comment, Bookmark or Header and footer closes the popup instead of reopening it. After closing Header and footer with Esc the cursor returns to the document.",
      "After closing a window opened from the ⋯ menu on a phone, keyboard focus returns to the menu button.",
    ],
  },
  {
    v: "v1.02.27",
    pl: [
      "Zapis pilnuje teraz także przypisów dolnych i końcowych. Gdyby przez błąd aplikacji zniknął przypis, którego nikt nie usuwał, zobaczysz ostrzeżenie, zanim plik zostanie nadpisany.",
      "Tekst z przypisem wklejony z innego dokumentu nie miesza już przypisów. Wkleja się sam tekst, a komunikat mówi, że przypisy albo komentarze z innego dokumentu pominięto. Dotąd wklejony numer mógł wskazywać cudzy przypis.",
      "W tym samym dokumencie przypis wycięty przed zapisem wraca po wklejeniu razem ze swoją treścią. To samo dotyczy skopiowanego przypisu, którego oryginał skasowano albo cofnięto, także po przejściu na inną kartę i z powrotem. Wklejkę z przypisem można cofnąć jednym krokiem.",
    ],
    en: [
      "Saving now watches footnotes and endnotes too. If an app error made a note disappear that nobody removed, you get a warning before the file is overwritten.",
      "Text with a note pasted from another document no longer mixes up notes. Only the text is pasted, and a message says that notes or comments from the other document were left out. The pasted number could point to someone else's note before.",
      "Within the same document, a note that was cut before saving comes back with its text when you paste it. The same goes for a copied note whose original was deleted or undone, even after switching to another tab and back. Pasting text with a note can be undone in one step.",
    ],
  },
  {
    v: "v1.02.26",
    pl: [
      "Gdy plik Worda (.docx) jest uszkodzony i nie da się go otworzyć, dokument, w którym piszesz, zostaje na miejscu: z niezapisanym tekstem, kursorem i ostrzeżeniem przy zamykaniu. Dotąd potrafiła zostać pusta karta.",
      "Możesz pisać do końca, gdy następny plik dopiero się otwiera. Litery zostają w dokumencie, w którym je wpisano. Dotąd ginęły bez ostrzeżenia, a przy dwóch plikach otwartych szybko po sobie pierwszy dostawał treść drugiego.",
      "Kilka szybkich „Cofnij” i „Ponów” wykonuje się po kolei, razem z literami wpisanymi pomiędzy. Dotąd część naciśnięć przepadała.",
      "Po zmianie układu strony kursor zostaje w tekście, także w przypisie. To, co w tym czasie wpiszesz, wkleisz, wytniesz albo skasujesz, wykonuje się po kolei, gdy strona jest gotowa.",
      "Jedno „Cofnij” po zapisaniu zabiera tylko to, co wpisano po zapisie albo w jego trakcie. Dotąd potrafiło usunąć z ekranu także tekst już zapisany.",
      "Zapis w trakcie „Cofnij” albo odświeżania strony nie pokazuje już fałszywego ostrzeżenia o różnicy między plikiem a ekranem. Gdy tekst naprawdę mógłby przepaść, ostrzeżenie dalej wstrzymuje zapis.",
      "Dokument z niezapisaną pracą nie wygląda już na zapisany po powrocie na jego kartę ani po „Cofnij” użytym w trakcie zapisu. PDF zamieniony na Worda też czeka na zapis, dopóki go nie zapiszesz.",
    ],
    en: [
      "When a Word file (.docx) is damaged and can't be opened, the document you are working on stays in place, with its unsaved text, cursor and the warning on closing. It could be replaced by an empty tab.",
      "You can keep typing while the next file is still opening. The letters stay in the document you typed them in. They used to be lost without warning, and when two files were opened quickly one after another, the first one got the content of the second.",
      "Several quick Undo and Redo presses now run in order, together with any letters typed in between. Some presses used to be ignored.",
      "After changing the page layout, the cursor stays in the text, also in a footnote. Whatever you type, paste, cut or delete in the meantime is carried out in order once the page is ready.",
      "One Undo after saving removes only what you typed after or during the save. It could also remove text that had already been saved from the screen.",
      "Saving during Undo or while the page is being redrawn no longer shows a false warning that the file differs from the screen. When text could really be lost, the warning still stops the save.",
      "A document with unsaved work no longer looks saved after you return to its tab or use Undo while it is being saved. A PDF converted to Word also stays marked as unsaved until you save it.",
    ],
  },
  {
    v: "v1.02.25",
    pl: [
      "Bardzo długi przypis dolny, który nie mieści się na jednej stronie, nie znika już z wydruku i z pliku PDF. Cały jest też widoczny w Edycji: stoi pod tekstem i przechodzi na kolejne strony.",
      "To samo dotyczy wiersza tabeli z wieloma przypisami oraz przypisu w tekście podzielonym na kolumny. Dotąd mogły zniknąć razem z tym wierszem.",
      "Krótkie przypisy zostają tam, gdzie były: na dole swojej strony.",
    ],
    en: [
      "A very long footnote that does not fit on one page no longer disappears from print and PDF. It is also fully visible in Edit mode: it sits below the text and continues on the next pages.",
      "The same goes for a table row with many footnotes and for a footnote in text split into columns. They could disappear before, together with that row.",
      "Short footnotes stay where they were: at the bottom of their page.",
    ],
  },
  {
    v: "v1.02.24",
    pl: [
      "Po skasowaniu liter przyciski „B”, „I”, „U”, przekreślenie, wyróżnienie, krój i rozmiar pokazują to, czym naprawdę będzie następna litera. Dotąd na iPhonie „B” gasło po skasowaniu całego tekstu, a następna litera i tak była gruba, nawet gdy „B” wyłączono.",
      "Format zostaje taki, jaki był przed skasowaniem ostatniej litery akapitu, także na liście i w komórce tabeli. Dotyczy to również koloru.",
      "Na iPhonie, iPadzie i w Safari przytrzymany Backspace albo skasowanie całego zaznaczonego tekstu w dokumencie z jednym akapitem nie blokuje już pisania. Dotąd dalsze litery przepadały.",
      "W Safari skasowanie całego akapitu z różnymi formatami nie zostawia już w pliku dodatkowej pustej linijki.",
      "Tekst wklejony po skasowaniu też dostaje format, który pokazują przyciski. W przypisach przyciski również mówią prawdę.",
      "Skasowanie zaznaczonego punktu listy albo całego słowa cofa się jednym „Cofnij”. Dotąd trzeba było cofnąć dwa razy.",
    ],
    en: [
      "After deleting letters, the bold, italic, underline, strikethrough, highlight, font and size controls now show what the next letter will really look like. On iPhone, the bold button used to switch off after you deleted all the text, yet the next letter was still bold, even if you had turned bold off.",
      "Formatting stays as it was before the last letter of the paragraph was deleted, also in lists and table cells. The same goes for text color.",
      "On iPhone, iPad and in Safari, holding Backspace or deleting all the selected text in a one-paragraph document no longer blocks typing. Letters typed afterwards used to be lost.",
      "In Safari, deleting a whole paragraph with mixed formatting no longer leaves an extra empty line in the file.",
      "Text pasted after deleting also gets the formatting the buttons show. The buttons tell the truth in footnotes too.",
      "Deleting a selected list item or a whole word is undone with a single Undo. It used to take two.",
    ],
  },
  {
    v: "v1.02.23",
    pl: [
      "Na telefonie z Androidem pogrubienie, kursywa, podkreślenie, kolor i rozmiar włączone przed pisaniem działają od pierwszej litery i zostają włączone przy kolejnych słowach oraz po wybraniu podpowiedzi z klawiatury. Dotąd na części klawiatur, na przykład Samsunga, przycisk gasł, a tekst był zwykły.",
      "Na klawiaturach Androida pierwsza litera słowa nie wpisuje się już dwa razy („kkota” zamiast „kota”). Zdarzało się to na końcu akapitu, na przykład w następnym słowie po włączeniu lub wyłączeniu pogrubienia.",
      "„Cofnij” nie powiększa już na ekranie zwykłego tekstu w akapicie, w którym jest też większe słowo.",
      "Na telefonie i tablecie zniknęła niebieska kreska przed akapitem, w którym piszesz, bo wyglądała jak kursor stojący w złym miejscu. Akapit nadal ma jasne tło.",
    ],
    en: [
      "On Android phones, bold, italic, underline, color and size turned on before typing now apply from the first letter and stay on for the next words and after picking a keyboard suggestion. On some keyboards, such as Samsung's, the button used to switch off and the text stayed plain.",
      "On Android keyboards, the first letter of a word is no longer typed twice (“kkota” instead of “kota”). It could happen at the end of a paragraph, for example in the next word after turning bold on or off.",
      "“Undo” no longer enlarges regular text on screen in a paragraph that also contains a larger word.",
      "On phones and tablets, the blue bar in front of the paragraph you are typing in is gone, because it looked like a cursor in the wrong place. The paragraph still has a light background.",
    ],
  },
  {
    v: "v1.02.22",
    pl: [
      "Pliki Worda z hasłem otwierają się w aplikacji: wpisujesz hasło, edytujesz i zapisujesz, a plik dalej ma to samo hasło. Działa też bez internetu.",
      "Hasła nigdzie nie zapisujemy, więc po odświeżeniu aplikacji trzeba je wpisać ponownie. Szkic niezapisanej pracy i poprzednie wersje takiego pliku też są zabezpieczone tym hasłem.",
      "Gdy z pliku z hasłem robisz wydruk, PDF, tekst albo inną kopię, aplikacja najpierw uprzedza, że kopia będzie bez hasła. Drukowanie z menu przeglądarki tej uwagi nie pokaże.",
    ],
    en: [
      "Password-protected Word files now open in the app: enter the password, edit and save, and the file keeps the same password. It works offline too.",
      "The password is never stored, so you enter it again after reloading the app. The draft of unsaved work and previous versions of such a file are protected with that password too.",
      "When you print a password-protected file or save it as PDF, text or another copy, the app first warns you that the copy will have no password. Printing from the browser's own menu doesn't show this warning.",
    ],
  },
  {
    v: "v1.02.21",
    pl: [
      "Na telefonie dymek śledzonej zmiany rośnie i maleje razem z powiększeniem dokumentu, tak samo jak dymek komentarza. Gdy przestaje się mieścić, jego treść się przewija, a ✓ i ✗ zostają pod ręką.",
      "Powiększa się też dopisek pod komentarzem w trybie Czytanie, a strzałka dymka zmiany wskazuje zmienione miejsce również wtedy, gdy dymek stoi nad wierszem.",
    ],
    en: [
      "On a phone, the tracked-change bubble now grows and shrinks with the document zoom, just like the comment bubble. When it no longer fits, its content scrolls and ✓ and ✗ stay within reach.",
      "The note under a comment in Reading mode scales too, and the arrow of the change bubble points at the change also when the bubble sits above the line.",
    ],
  },
  {
    v: "v1.02.20",
    pl: [
      "Zanim „Zapisz” nadpisze Twój plik, aplikacja go sprawdza. Gdyby przez zmiany miało z niego zniknąć coś, czego nie usuwasz, tekst byłby inny niż na ekranie albo Word mógłby go nie otworzyć, zapis się zatrzyma, a oryginał zostanie nietknięty. Jednym przyciskiem zapiszesz wtedy pracę jako kopię.",
      "Gdy powstaje nowy plik („Zapisz jako”, a także zwykły zapis na iPhonie, iPadzie i w Safari), aplikacja go zapisuje i dopiero wtedy ostrzega. O wadach, które plik miał już przy otwarciu, nie przypomina.",
      "Plik zabezpieczony hasłem dostaje jasny komunikat i podpowiedź, jak zdjąć hasło w Wordzie. Dotąd aplikacja pisała, że może być uszkodzony.",
      "Korekta znajduje brakujące przecinki, na przykład przed „że”, „który” i „ponieważ”, oraz podpowiada „we” i „ze”, na przykład „we wtorek” i „ze szkoły”.",
      "Po przyjęciu zmiany, która usuwa tekst z komentarzem, w pliku nie zostają już resztki tego komentarza.",
    ],
    en: [
      "The app checks your file before “Save” overwrites it. If your changes would make something you did not remove disappear, if the text would differ from the screen, or if Word might not open the file, saving stops and the original stays untouched. One button then saves your work as a copy.",
      "When a new file is created (“Save as”, and every save on iPhone, iPad and in Safari), the app saves it first and then warns you. It does not mention faults the file already had when you opened it.",
      "A password-protected file now gets a clear message and a hint on how to remove the password in Word. Until now the app said it might be damaged.",
      "Proofreading for Polish finds missing commas, for example before “że”, “który” and “ponieważ”, and suggests “we” and “ze”, as in “we wtorek” and “ze szkoły”.",
      "After you accept a change that deletes text with a comment, no leftovers of that comment stay in the file.",
    ],
  },
  {
    v: "v1.02.19",
    pl: [
      "To, co jeszcze trwa w jednym dokumencie, nie wejdzie już do drugiego. Dotyczy to na przykład spisu treści, wstawiania zdjęcia, zamiany wszystkich, korekty, asystenta i zapisu, gdy w tym czasie otworzysz inny plik.",
      "Jeśli przez zmianę pliku coś się nie dokończyło, zobaczysz krótki dymek. Wróć wtedy do tamtego dokumentu i zrób to jeszcze raz.",
      "Listy poprawek i zmian z poprzedniego dokumentu znikają po otwarciu następnego, więc nie da się ich zastosować w złym pliku.",
    ],
    en: [
      "Work still running in one document no longer ends up in another. This covers, for example, the table of contents, inserting a photo, Replace all, proofreading, the assistant and saving, when you open another file in the meantime.",
      "If something was not finished because the file changed, you will see a short message. Go back to that document and do it again.",
      "Lists of corrections and changes from the previous document disappear when you open the next one, so they cannot be applied to the wrong file.",
    ],
  },
  {
    v: "v1.02.18",
    pl: [
      "Panel „Znajdź i zamień” ma pole „Znajdź” obok „Zamień na”. To ta sama fraza co w polu Szukaj na pasku: zmianę w jednym miejscu od razu widać w drugim.",
      "Na telefonie menu Tryb otwiera się przy przycisku, który stukniesz, także na dole ekranu.",
      "Na iPadzie w pionie widać więcej kart, bo puste szukanie zwija się do lupy. Stuknij ją albo naciśnij ⌘F, żeby wpisać tekst. Wpisana fraza i liczba trafień zostają na wierzchu.",
      "W Korekcie podpowiedzi są niebieskie, więc łatwo je odróżnić od „Pomiń” i „Do słownika”.",
      "Prostsze nazwy: Snippety to teraz „Gotowe teksty”, Placeholdery to „Pola do uzupełnienia”, a Znajdź sens to „Szukaj po znaczeniu”. Twoje zapisane teksty zostają, a stare nazwy dalej działają w palecie poleceń.",
    ],
    en: [
      "The “Find and replace” panel has a Find field next to “Replace with”. It is the same phrase as in the Search field on the toolbar: a change in one shows up in the other right away.",
      "On a phone, the Mode menu opens next to the button you tap, also at the bottom of the screen.",
      "On an iPad in portrait you can see more tabs, because an empty search folds into a magnifying glass. Tap it or press ⌘F to type. The phrase and the number of matches stay visible.",
      "In Proofreading, suggestions are blue, so they are easy to tell apart from “Ignore” and “Add to dictionary”.",
      "Some Polish names are simpler now. English names, your saved snippets and the command palette work as before.",
    ],
  },
  {
    v: "v1.02.17",
    pl: [
      "Na iPhonie widać cienkie linie tabel, a tekst nie rośnie już po przejściu na widok kartek i z powrotem. Plik i wydruk się nie zmieniły.",
      "Szukanie na telefonie: widać wpisaną frazę, liczbę trafień i strzałki, także po Enter. Widok i Tryb wracają na pasek po wyczyszczeniu frazy krzyżykiem. Zapisz zostaje na wierzchu, gdy są niezapisane zmiany.",
      "Przycisk Szukaj w panelu „Znajdź i zamień” podpowiada, gdzie wpisać tekst, gdy pole jest puste.",
      "Cofnij i Ponów na dolnym pasku telefonu są wygaszone, gdy nie ma czego cofnąć ani ponowić.",
      "Na telefonie i iPadzie łatwiej trafić w małe przyciski i pola wyboru, a panel boczny nie prześwituje.",
      "Otwarcie innego pliku albo zamknięcie karty zaraz po Cofnij nie psuje już następnego dokumentu, a litery wpisane tuż przed otwarciem pliku nie giną.",
    ],
    en: [
      "On iPhone, thin table lines are visible, and text no longer grows after switching to page view and back. The file and the printout are unchanged.",
      "Searching on a phone: you can see the phrase, the number of matches and the arrows, also after pressing Enter. View and Mode return to the bar once you clear the phrase with the cross. Save stays visible when there are unsaved changes.",
      "The Search button in “Find and replace” tells you where to type when the field is empty.",
      "Undo and Redo on the phone's bottom bar are dimmed when there is nothing to undo or redo.",
      "On phones and iPads, small buttons and checkboxes are easier to tap, and the side panel is no longer see-through.",
      "Opening another file or closing a tab right after Undo no longer damages the next document, and letters typed just before opening a file are kept.",
    ],
  },
  {
    v: "v1.02.16",
    pl: [
      "Tabulatory, marginesy, obramowanie, czcionka, odstępy, równania i pozostałe okienka z polami nie wyrzucają już wpisanych ustawień po kliknięciu obok ani po Esc. Aplikacja pyta, czy je zapisać. Okienko bez zmian zamyka się od razu.",
      "To samo dotyczy pól formularza w dokumencie i okien z jednym polem, na przykład nazwy nowego stylu.",
      "Na telefonie i iPadzie stuknięcie obok okienka albo menu tylko je zamyka i nie uruchamia już tego, co jest pod palcem.",
    ],
    en: [
      "Tabs, margins, borders, font, spacing, equations and the other windows with fields no longer throw away your settings when you click next to them or press Esc. The app asks whether to save them. A window without changes closes right away.",
      "The same goes for form fields in the document and for windows with a single field, such as the name of a new style.",
      "On a phone or iPad, tapping next to a window or menu only closes it and no longer triggers whatever is under your finger.",
    ],
  },
  {
    v: "v1.02.15",
    pl: [
      "Okienka linku, komentarza i inne formularze zostają na ekranie z wpisanym tekstem po obrocie telefonu, wysunięciu klawiatury, zmianie rozmiaru okna i przewinięciu dokumentu.",
      "Kliknięcie obok okienka nagłówka i stopki, linku albo komentarza nie wyrzuca już wpisanego tekstu. Aplikacja pyta, czy go zapisać.",
      "W ciemnym motywie linki, odsyłacze i kratki do zaznaczania na białej kartce mają ten sam czytelny kolor co w jasnym.",
      "Ekran „Plik” otwarty i od razu zamknięty zawsze znika.",
      "Dłuższe dymki wiszą dłużej, żeby dało się je przeczytać, ale najwyżej 20 sekund. Krótkie zostają krótkie.",
    ],
    en: [
      "The link and comment windows and other forms stay on screen with the text you typed after you rotate the phone, open the keyboard, resize the window or scroll the document.",
      "Clicking next to the header and footer, link or comment window no longer throws away the text you typed. The app asks whether to save it.",
      "In the dark theme, links, cross-references and checkboxes on the white page have the same readable color as in the light theme.",
      "The File screen always goes away when you open it and close it right away.",
      "Longer notifications stay on screen longer so you can read them, but no more than 20 seconds. Short ones stay short.",
    ],
  },
  {
    v: "v1.02.14",
    pl: [
      "Długi dymek pokazuje miękką mgłą przy brzegu, że jest w nim jeszcze coś do przewinięcia. Po dojechaniu do końca mgła znika.",
      "Na komputerze ucięty komunikat sam się rozwija, gdy na chwilę zatrzymasz kursor na jego tekście, i zwija się, gdy zjedziesz. Kliknięcie strzałki zostawia go otwartego.",
      "Kółko myszy nad dymkiem przewija tylko jego treść, a nie dokument pod spodem.",
    ],
    en: [
      "A long notification shows a soft fog at the edge when there is more to scroll. The fog disappears at the end of the text.",
      "On a computer, a cut-off message opens by itself when you rest the pointer on its text for a moment, and closes when you move away. Clicking the arrow keeps it open.",
      "The mouse wheel over a notification scrolls only its text, not the document underneath.",
    ],
  },
  {
    v: "v1.02.13",
    pl: [
      "Panel „Pola” wypełnia też pola {{...}} w nagłówkach, stopkach i przypisach, także przy kilku sekcjach i osobnym nagłówku pierwszej strony. Wygląd i numer strony zostają, a jedno Cofnij przywraca wszystko. Gdy Word sam wstawia dany tekst, na przykład tytuł z właściwości pliku, panel pisze przy polu, że go nie wypełni.",
      "Obrót telefonu, zmiana rozmiaru okna i wysunięcie klawiatury nie zamykają już okienka nagłówka i stopki, więc wpisany tekst nie ginie.",
      "Na iPadzie w Widoku mobilnym w Edycji widać nagłówek i stopkę, a stuknięcie otwiera ich okienko. Przy kilku sekcjach otwiera się nagłówek tej sekcji, w którą stuknięto.",
      "Okienko nagłówka i stopki zmienia też osobny nagłówek i stopkę pierwszej strony. Stuknięcie w nagłówek pierwszej albo parzystej strony otwiera właśnie ten nagłówek.",
      "Otwarcie innego pliku, przejście na inną kartę i zamknięcie dokumentu zamykają okienka z wpisanym tekstem, więc nie da się go już zapisać do niewłaściwego pliku.",
      "Na telefonie Widok mobilny w Edycji pokazuje nagłówek i stopkę tak samo jak w Czytaniu: po włączeniu „Nagłówek i stopka w Widoku mobilnym” w panelu Widok. Wcześniej nagłówek w Edycji wystawał nad kartkę i był ucięty.",
    ],
    en: [
      "The Fields panel now also fills in {{...}} fields in headers, footers and footnotes, including documents with several sections or a different first page. The look and the page number stay, and one Undo brings everything back. When Word inserts a text itself, such as the title from file properties, the panel says next to the field that it will not fill it in.",
      "Rotating the phone, resizing the window or opening the keyboard no longer closes the header and footer window, so the text you typed is not lost.",
      "On iPad, Mobile view in Editing now shows the header and footer, and tapping them opens their window. With several sections, the header of the tapped section opens.",
      "The header and footer window now also edits the separate first page header and footer. Tapping the header of a first or even page opens exactly that header.",
      "Opening another file, switching tabs or closing the document now closes windows with typed text, so it can no longer be saved into the wrong file.",
      "On phones, Mobile view in Editing now shows the header and footer the same way as Reading: after you turn on “Header and footer in Mobile view” in the View panel. Before, the header in Editing stuck out above the page and was cut off.",
    ],
  },
  {
    v: "v1.02.12",
    pl: [
      "Dymki z informacjami słuchają palca: szybki ruch do krawędzi ekranu wyrzuca dymek, a pociągnięcie w przeciwną stronę pokazuje cały tekst i szczegóły. Kilka dymków rozkłada się wtedy w listę.",
      "Dymek nie zniknie, póki go trzymasz albo masz rozwinięty. Wyrzucenie dymka z „Cofnij” niczego nie cofa.",
      "Na komputerze długi komunikat rozwiniesz strzałką, a każdy dymek zamkniesz krzyżykiem. Z klawiatury: F6 przechodzi do dymka, Esc go zamyka.",
    ],
    en: [
      "Notifications follow your finger: a quick flick to the screen edge throws one away, and a pull the other way shows the whole text and details. Several notifications open into a list.",
      "A notification stays as long as you hold it or keep it open. Throwing away one with “Undo” does not undo anything.",
      "On a computer, the arrow opens a long message and every notification has a close button. With the keyboard, F6 moves to the notification and Esc closes it.",
    ],
  },
  {
    v: "v1.02.11",
    pl: [
      "Pola {{...}} wypełniasz prosto w tekście: kliknij albo stuknij pole, zaznaczy się całe, i pisz. Tekst zastępuje pole i zachowuje jego wygląd. Drugie kliknięcie stawia zwykły kursor, żeby poprawić samo pole, a Tab i Shift+Tab przechodzą między polami. Działa też w tabelach, przypisach, okienku nagłówka i stopki oraz w Sugerowaniu. Panel „Pola” zostaje do wypełniania wszystkiego naraz.",
      "Nazwy pól mogą mieć polskie litery i spacje, np. {{Imię i nazwisko}}: w tekście, w panelu „Pola” i w korespondencji seryjnej.",
      "Zmiana tekstu nagłówka albo stopki zachowuje wygląd pozostałego tekstu, a przewinięcie dokumentu nie zamyka już ich okienka i nie kasuje tego, co w nim wpisano.",
      "Cofnij i Ponów nie gubią już liter wpisanych, gdy jeszcze trwają: zostają w dokumencie i mają własny krok Cofnij. Cofnięcie pisania zaraz po większej zmianie nie przywraca też starej treści akapitu.",
    ],
    en: [
      "Fill in {{...}} fields right in the text: click or tap a field to select all of it, then type. Your text replaces the field and keeps its look. A second click places a normal cursor so you can edit the field itself, and Tab and Shift+Tab move between fields. It also works in tables, footnotes, the header and footer window, and Suggesting. The Fields panel is still there for filling everything at once.",
      "Field names can use accented letters and spaces, for example {{Full name}}: in the text, in the Fields panel, and in mail merge.",
      "Editing header or footer text keeps the look of the rest of the text, and scrolling the document no longer closes their window and discards what you typed.",
      "Undo and Redo no longer lose letters typed while they are still running: the letters stay in the document with their own undo step. Undoing typing right after a larger change no longer brings back old paragraph text either.",
    ],
  },
  {
    v: "v1.02.10",
    pl: [
      "Poprzednie wersje (Plik > Informacje, na telefonie w panelu narzędzi): każdy zapis zostawia w przeglądarce kopię dokumentu, a pierwszy także plik sprzed zapisu. Lista z datą, godziną i rozmiarem jest też po zamknięciu aplikacji.",
      "Wersję otworzysz w nowej karcie, porównasz z otwartym dokumentem albo usuniesz. Bieżący dokument i plik na dysku się przy tym nie zmieniają.",
      "Zostaje do 20 wersji jednego dokumentu, a limit 100 MB jest wspólny dla wszystkich. Bez otwartego dokumentu to samo miejsce pokazuje wszystkie kopie z tego urządzenia i pozwala je usunąć. Kopie leżą tylko na tym urządzeniu i przeglądarka może je wyczyścić, więc to nie jest kopia zapasowa.",
      "„Porównaj wersje” uwzględnia też tekst, który właśnie wpisujesz i jeszcze nie zapisałeś.",
    ],
    en: [
      "Previous versions (File > Info, on a phone in the tools panel): every save leaves a copy of the document in the browser, and the first one also keeps the file from before saving. The list with date, time and size is there after you close the app, too.",
      "You can open a version in a new tab, compare it with the open document or delete it. The current document and the file on disk don't change.",
      "Up to 20 versions of one document are kept, and the 100 MB limit is shared by all documents. With no document open, the same place lists all copies on this device and lets you delete them. Copies stay only on this device and the browser may clear them, so this is not a backup.",
      "Compare versions now also includes text you have just typed and not saved yet.",
    ],
  },
  {
    v: "v1.02.09",
    pl: [
      "Kursor i zaznaczenie zostają na miejscu: po zamknięciu Palety poleceń (Esc, klik obok, wykonanie polecenia), wyszukiwania (Ctrl/⌘+F), okna linku (Ctrl/⌘+K) oraz menu (Tabela, ⋯) dalsze pisanie trafia dokładnie tam, gdzie był kursor — a po przejściu do trafienia w wyszukiwaniu (Enter, potem Esc) kursor staje na znalezionym miejscu.",
      "Podział strony (Ctrl/⌘+Enter) na pustej linii oraz opcja „Podział strony przed” w oknie Akapit od razu pokazują nową kartkę i poprawną liczbę stron. Nadanie stylu (np. Nagłówek 2) oraz „Wyczyść formatowanie” nie kasują już podziału strony.",
      "Eksport do TXT, Markdown i HTML zachowuje łamanie linii (Shift+Enter) i dopisuje treść wszystkich przypisów (dolnych i końcowych, także w dokumentach wielostronicowych) na końcu pliku; Markdown i HTML zachowują też pogrubienie i kursywę, a tabele nie dublują się już w eksporcie.",
    ],
    en: [
      "Cursor and selection stay put: after closing the Command Palette (Esc, clicking outside, or running a command), Find (Ctrl/⌘+F), the Link dialog (Ctrl/⌘+K), or menus (Table, ⋯), typing continues right where the cursor was — and after jumping to a search match (Enter, then Esc), the cursor lands on the match.",
      "Inserting a page break (Ctrl/⌘+Enter) on an empty line or enabling “Page break before” in the Paragraph dialog immediately shows the new page and updates the page counter. Applying a style (e.g. Heading 2) or “Clear formatting” no longer removes the page break.",
      "Export to TXT, Markdown, and HTML preserves line breaks (Shift+Enter) and appends all footnotes and endnotes (including in multi-page documents) at the end of the file; Markdown and HTML also preserve bold and italic formatting, and tables are no longer duplicated in exports.",
    ],
  },
  {
    v: "v1.02.08",
    pl: [
      "Tabela wklejona z arkusza lub strony zachowuje scalone komórki, a dane stoją we właściwych kolumnach, także po zapisaniu i ponownym otwarciu. Tabela szersza niż 63 kolumny (granica Worda) wkleja się jako tekst z tabulatorami.",
      "Telefon: tabela z wieloma kolumnami nie łamie już słów w środku, tylko przewija się w bok palcem, także po powiększeniu. Małe tabele wyglądają jak dotąd.",
      "PDF zamieniony na Worda: akapit nie rozpada się na dwa w środku zdania, więc przy poprawianiu tekst dobrze się przelewa.",
      "Telefon: w podglądzie wydruku tabela nie nachodzi już na tekst pod nią, z ekranu startowego zniknął dziennik techniczny, a z menu ⋯ skróty klawiszowe.",
    ],
    en: [
      "Tables pasted from a spreadsheet or web page keep their merged cells, and the data stays in the right columns, also after saving and reopening. A table wider than 63 columns (Word's limit) is pasted as text with tabs.",
      "Phone: tables with many columns no longer break words in the middle; swipe the table sideways instead, also when zoomed in. Small tables look the same as before.",
      "PDF converted to Word: a paragraph is no longer split in the middle of a sentence, so the text reflows properly when you edit it.",
      "Phone: in print preview a table no longer overlaps the text below it, the technical log is gone from the start screen, and the ⋯ menu no longer lists keyboard shortcuts.",
    ],
  },
  {
    v: "v1.02.07",
    pl: [
      "Sugerowanie niczego już nie gubi. Usunięty wiersz, tabela, zdjęcie, przypis albo kontrolka zostają w pliku jako propozycja usunięcia: „Odrzuć” przywraca je w całości, a „Akceptuj” usuwa. Odrzucona nowa tabela albo wiersz znika bez śladu.",
      "Sugerowanie śledzi też wygląd: styl akapitu, wyrównanie, listy, pogrubienie, marginesy strony i cieniowanie komórek. Każdą z tych zmian można odrzucić, także w Wordzie.",
      "Po odświeżeniu strony i kliknięciu „Przywróć” Sugerowanie jest dalej włączone, z tym samym podpisem i tą samą wersją „przed”. „Cofnij” po wyłączeniu Sugerowania włącza je z powrotem.",
      "Czego nie da się zapisać jako propozycji (np. zmiana definicji stylu albo dodanie nagłówka strony), tego aplikacja w Sugerowaniu nie robi i mówi dlaczego.",
      "Pytanie „kto poprawia?” pojawia się dopiero przy pierwszej zmianie, a nie przy otwarciu pliku. Usunięty wiersz tabeli to jedna pozycja w Recenzji i jest zaznaczony na czerwono.",
    ],
    en: [
      "Suggesting no longer loses anything. A deleted row, table, picture, footnote or content control stays in the file as a suggested deletion: Reject brings it back in full, Accept removes it. A rejected new table or row disappears completely.",
      "Suggesting also tracks formatting: paragraph style, alignment, lists, bold, page margins and cell shading. Each of these changes can be rejected, in Word too.",
      "After you refresh the page and click “Restore”, Suggesting is still on, with the same name and the same “before” version. Undo after turning Suggesting off turns it back on.",
      "Things that can't be stored as a suggestion (such as changing a style definition or adding a page header) are not done in Suggesting, and the app tells you why.",
      "The “who is editing?” question now appears with your first change, not when you open the file. A deleted table row is one item in Review and is highlighted in red.",
    ],
  },
  {
    v: "v1.02.05",
    pl: [
      "Nowa Paleta poleceń („Szukaj narzędzia”): naciśnij Ctrl/⌘+K (poza tekstem) albo Ctrl/⌘+Shift+P (zawsze, także podczas pisania), albo kliknij przycisk z ikoną na wstążce (na telefonie pozycja „Szukaj narzędzia…” w menu ⋯). Paleta otwiera się natychmiast bez animacji i pozwala błyskawicznie znaleźć każde polecenie po nazwie lub potocznych synonimach bez polskich znaków (np. „skan”, „porownaj”, „recenzja”, „ciemny”, „kolko”).",
      "Z palety przeskoczysz też od razu do wybranego nagłówka otwartego dokumentu, a na górze przy pustym polu czekają ostatnio używane polecenia. W trybie Edycji z kursorem w tekście Ctrl/⌘+K nadal wstawia link jak w Wordzie.",
      "Poprawka podglądu edytora koła poleceń: podpis „Sugerowanie” mieści się teraz w jednej linii i nie łamie się w połowie słowa.",
    ],
    en: [
      "New Command Palette (“Search tools”): press Ctrl/⌘+K (outside text) or Ctrl/⌘+Shift+P (anywhere, including while typing), or use the toolbar trigger (on phones, “Search tools…” in the ⋯ menu). The palette opens instantaneously with zero animation and finds any command by name or everyday synonyms (e.g. “scan”, “diff”, “track changes”, “dark”, “wheel”).",
      "You can also jump directly to any heading in the open document, and recently used commands appear at the top when the input is empty. While typing inside a paragraph in Editing mode, Ctrl/⌘+K keeps inserting a link just like Word.",
      "Wheel editor preview fix: the “Sugerowanie” label now fits cleanly without breaking mid-word.",
    ],
  },
  {
    v: "v1.02.04",
    pl: [
      "Koło poleceń możesz ułożyć po swojemu: pod kołem jest mała zębatka, a w jej oknie widzisz podgląd koła i wybierasz, co stoi w wycinkach. Zmienisz Znajdź u góry i Zapisz na dole oraz cztery boczne polecenia osobno dla każdego z 11 miejsc (akapit, zaznaczony tekst, nagłówek, tabela, obraz, Czytanie, PDF i inne).",
      "Polecenia przestawiasz przeciągnięciem wycinka na inny albo bez myszy: wybierz wycinek i polecenie z listy z wyszukiwarką. Jedno polecenie nie stoi w kole dwa razy, a „Przywróć domyślne” działa dla jednego miejsca i dla całości. Zmiana działa od razu, także w szybkim ruchu, i zostaje po zamknięciu aplikacji.",
      "Wycinek pod kursorem jest teraz wyraźnie widoczny: cały wysuwa się na zewnątrz koła w kolorze akcentu, a przy środku krótki łuk pokazuje kierunek. Przy przesuwaniu poprzedni wycinek chowa się płynnie, a nowy wysuwa się w tym samym czasie. Przy włączonym „Ogranicz ruch” zmienia się tylko kolor.",
      "Lista poleceń w edytorze koła obejmuje teraz wszystkie polecenia wstążki (np. Wklej, Linia pozioma, Przypis dolny, Marginesy); każdy nowy przycisk wstążki pojawi się tam sam. Takie polecenia działają z koła, ale szybki ruch ich nie uruchamia, a w liście mają znacznik „Bez szybkiego ruchu”. Polecenia, które nadpisują albo usuwają treść (Wklej, Wytnij, Usuń w tabeli, Akceptuj i Odrzuć wszystkie, Usuń komentarze), są oznaczone „Usuwa dane” albo „Zmienia dane” i nie trafiają do „ostatnio użytych” po kliknięciu na wstążce.",
    ],
    en: [
      "You can arrange the command wheel your own way: there is a small gear under the wheel, and its window shows a preview of the wheel where you choose what goes into each slice. You can change Find at the top and Save at the bottom, and the four side commands separately for each of 11 places (paragraph, selected text, heading, table, image, Reading, PDF and others).",
      "Move commands by dragging a slice onto another, or without a mouse: pick a slice and a command from the searchable list. A command never appears twice in the wheel, and “Restore defaults” works for one place or for everything. Changes work at once, also for the quick flick, and stay after you close the app.",
      "The slice under the cursor is now much easier to see: the whole slice slides out past the wheel in the accent colour, and a short arc near the centre shows the direction. When you move on, the previous slice fades back while the new one slides out at the same time. With “Reduce motion” on, only the colour changes.",
      "The command list in the wheel editor now covers every ribbon command (for example Paste, Horizontal line, Footnote, Margins); any new ribbon button appears there on its own. Such commands work from the wheel, but the quick flick does not run them, and the list marks them “No quick flick”. Commands that overwrite or delete content (Paste, Cut, Delete in table, Accept and Reject all, Remove comments) are marked “Deletes data” or “Changes data” and do not become “recently used” when you click them on the ribbon.",
    ],
  },
  {
    v: "v1.02.03",
    pl: [
      "Nowa opcja w Widok: „Szybki ruch w kole poleceń” (domyślnie wyłączona, na telefonie jej nie ma). Gdy ją włączysz, wciśnij środkowy przycisk myszy (albo przytrzymaj Q) i od razu przesuń kursor w jedną stronę: w górę uruchomi Znajdź, w dół Zapisz, na boki polecenia zależne od miejsca, w które kliknięto. Koło się wtedy nie rysuje, tylko przy kursorze na chwilę pojawia się nazwa uruchomionego polecenia. Gdy się zawahasz, koło pojawia się jak zwykle. Ostatnio używane i niszczące polecenia (np. Usuń w tabeli) zawsze wymagają koła. Uwaga: Q przytrzymane z szybkim ruchem myszy (poza polem tekstu) uruchomi polecenie zamiast wpisać literę q.",
    ],
    en: [
      "New option in View: “Quick flick in the command wheel” (off by default, not shown on a phone). When on, press the middle mouse button (or hold Q) and immediately move the cursor in one direction: up runs Find, down runs Save, sideways the commands that depend on where you clicked. The wheel is not drawn then; the name of the command that ran briefly appears next to the cursor. If you hesitate, the wheel appears as usual. Recently used and destructive commands (e.g. Delete in table) always need the wheel. Note: holding Q with a quick mouse move (outside a text field) runs the command instead of typing the letter q.",
    ],
  },
  {
    v: "v1.02.02",
    pl: [
      "Koło poleceń zależy teraz od tego, w co klikniesz. Szukaj (u góry) i Zapisz (na dole) zawsze stoją na swoim miejscu, a cztery polecenia po bokach zmieniają się: w zwykłym tekście to Punktory, Tabela, Czytanie i Obraz; przy zaznaczonym tekście Komentarz, Link, Wyróżnienie i Kopiuj; w nagłówku Nawigacja, Spis treści, Podział strony i Odsyłacz; w tabeli wstawianie i usuwanie wierszy i kolumn, scalanie i obramowanie; na obrazie podgląd, zamiana, opis ALT i zawijanie tekstu. W Czytaniu i w PDF zostają tylko polecenia, które tam działają. Dwa dolne skosy dalej uczą się Twoich ostatnich poleceń.",
      "Wycinek pod kursorem lekko się wysuwa, a po chwili w środku koła pojawia się jedno zdanie opisu i skrót klawiszowy. Przy włączonym „ogranicz ruch” wycinek tylko się podświetla. Środkowy przycisk nie odznacza już tekstu, a polecenia koła (lista, podział strony, tabela, obraz, wstawianie w tabeli) działają w miejscu, nad którym otworzyłeś koło, a nie tam, gdzie stał kursor.",
    ],
    en: [
      "The command wheel now depends on where you click. Find (top) and Save (bottom) always stay in place, while the four commands on the sides change: in plain text they are Bullets, Table, Read and Image; with selected text Comment, Link, Text highlight and Copy; on a heading Navigation, Table of contents, Page break and Cross-reference; in a table insert and delete rows and columns, merge cells and borders; on an image preview, replace, alt text and text wrapping. In reading mode and in PDFs only the commands that work there remain. The two lower diagonals still learn your recent commands.",
      "The slice under the pointer pops out slightly, and after a moment the centre of the wheel shows a one-sentence description and the keyboard shortcut. With reduced motion on, the slice is only highlighted. The middle button no longer clears your text selection, and the wheel's commands (list, page break, table, image, table editing) act where you opened the wheel, not where the cursor happened to be.",
    ],
  },
  {
    v: "v1.02.01",
    pl: [
      "Stuknięcie dwoma palcami na iPadzie otwiera koło poleceń pewniej: nie trzeba trafić w ułamek sekundy, a gest działa też, gdy do iPada podłączona jest klawiatura lub gładzik.",
    ],
    en: [
      "Tapping with two fingers on iPad now opens the command wheel more reliably: no split-second timing needed, and it also works when a keyboard or trackpad is attached.",
    ],
  },
  {
    v: "v1.02.00",
    pl: [
      "Szybkie koło poleceń: środkowy przycisk myszy (albo przytrzymany klawisz Q, gdy kursor stoi poza tekstem — przydatne na gładziku Maca i iPadzie z klawiaturą) otwiera pod kursorem koło z ośmioma poleceniami: Szukaj, Czytanie/Edycja, Nawigacja, Drukuj/PDF, Zapisz, Cofnij i dwa ostatnio używane. Kliknij wycinek albo wciśnij, przeciągnij w jego stronę i puść.",
      "Na iPadzie bez myszy koło otwiera stuknięcie dwoma palcami; przewijanie i powiększanie dwoma palcami działa jak dotąd. Na telefonie koła nie ma. Środkowy przycisk na karcie dokumentu nadal ją zamyka.",
    ],
    en: [
      "Quick command wheel: the middle mouse button (or holding the Q key while the cursor is outside the text — handy on a Mac trackpad or an iPad with a keyboard) opens a wheel of eight commands under the pointer: Find, Read/Edit, Navigation, Print/PDF, Save, Undo and your two most recent ones. Click a slice, or press, drag towards it and release.",
      "On an iPad without a mouse, a two-finger tap opens the wheel; two-finger scrolling and zooming work as before. There is no wheel on phones. The middle button on a document tab still closes the tab.",
    ],
  },
  {
    v: "v1.01.94",
    pl: [
      "Znacznie szybsze porównywanie dokumentów i śledzenie zmian w dużych plikach Worda (.docx): odczyt i wykrywanie zmienionych akapitów obsługuje teraz natywny skaner XML w Rust/WASM zamiast pełnego parsowania DOM w przeglądarce.",
      "Szybsza reakcja podczas edycji, cofania i porównywania długich dokumentów z tabelami, polami tekstowymi i obrazami — bez utraty zgodności z Wordem.",
    ],
    en: [
      "Much faster document comparison and change tracking in large Word (.docx) files: paragraph extraction and diff detection now use a native Rust/WASM XML scanner instead of full browser DOM parsing.",
      "Quicker response when editing, undoing, and comparing long documents with tables, text boxes, and images — with full Word compatibility preserved.",
    ],
  },
  {
    v: "v1.01.93",
    pl: [
      "Płynniejszy skaner zdjęć dokumentów i OCR: ciężkie przetwarzanie obrazu (prostowanie, wybielanie stron i przygotowanie skanów do odczytu tekstu) działa teraz w wątku w tle, więc ekran na telefonie nie przycina się podczas konwersji.",
      "Dwukrotnie szybsze wybielanie sfotografowanych stron i wyraźnie szybsze przygotowanie skanów pod OCR przy mniejszym zużyciu pamięci.",
    ],
    en: [
      "Smoother document photo scanner and OCR: heavy image processing (deskewing, page whitening, and scan preparation for text recognition) now runs in a background thread so the screen stays responsive on phones.",
      "Twice as fast page whitening for photographed documents and noticeably faster OCR scan preparation with lower memory usage.",
    ],
  },
  {
    v: "v1.01.92",
    pl: [
      "Kolor czcionki i zakreślacz działają jak w Wordzie: przyciski dzielone pozwalają jednym kliknięciem użyć ostatniego koloru (strzałka otwiera paletę), stały kolor ustawiony w pustych komórkach tabeli i pustych akapitach zostaje po kliknięciu dalej i po zapisaniu pliku, a „Automatyczny” kolor dziedziczy styl nagłówka zamiast wymuszać czerń.",
      "Naprawione błędy we wstążkach i układzie strony: brak zawieszania karty przy podziale sekcji z wyrównaniem pionowym, działająca lista zakładek w Odsyłaczu i Korespondencja seryjna od pierwszego kliknięcia (także we wstążce Uproszczonej), dopasowanie tabel po zmniejszeniu strony np. z A4 na A5, wstawianie linku przy obrazku bez jego duplikowania oraz poprawne oblewanie obrazów „Przyległe” w Podglądzie wydruku.",
      "Wygodniejsze wstążki, panele i dotyk: karta Tabela nie ucieka po edycji, przyciski list i opcji tabeli pokazują aktywny stan, statystyki i metadane w Plik → Informacje odświeżają się przy każdym otwarciu, na telefonie dodano wyrównanie tabeli i automatyczny kursor przy formatowaniu, a na iPadzie powiększono cele dotykowe na paskach i w paletach.",
    ],
    en: [
      "Word-style font color and highlight: split buttons apply the last color in one click (arrow opens the palette), a fixed color set on empty table cells or empty paragraphs now persists across navigation and file save/reopen, and Automatic color inherits heading styles instead of forcing black.",
      "Ribbon and page layout fixes: fixed browser freeze on section break with vertical alignment, fixed empty bookmark list in Cross-reference, Mail Merge now works on first click and is available in the Simple ribbon, tables automatically fit when shrinking page size (e.g. A4 to A5), inserting a link next to an image no longer duplicates it, and Square-wrapped images no longer cover text in Print Preview.",
      "Cleaner ribbons, panels, and touch ergonomics: the Table tab stays open after edits, list and table row toggles reflect active state, File → Info stats and metadata refresh on every open, phones gain table alignment and auto-caret formatting, and iPad touch targets were enlarged across ribbons and palettes.",
    ],
  },
  {
    v: "v1.01.91",
    pl: [
      "Oblewanie tekstu z obu boków dla obrazów „Przyległe”: obraz ustawiony na środku strony albo w ramce (np. „Spróbuj”) ma teraz tekst po lewej i po prawej stronie tak jak w Wordzie, a linijki nad górną krawędzią obrazu idą na pełną szerokość bez pustej przerwy.",
      "Poprawione oblewanie „Góra i dół” oraz akapitów sąsiadujących z obrazem: wiersze nad obrazem w środku akapitu zostają u góry, ramki z tłem nie rozciągają się na puste pole, a obrazy wystające wyżej opływają również akapity nad swoją kotwicą — tak samo w Edycji i w Podglądzie wydruku.",
      "Czystsza karta obrazu i Widok mobilny (telefon): karta pokazuje ikonę bieżącego trybu zawijania i podświetla aktywne wyrównanie, wyśrodkowany obraz „W linii” po przełączeniu na „Przyległe” zostaje na środku, a na telefonie szerokie obrazy stają w bloku nad tekstem i mniejsze zdjęcia „Za tekstem” nie znikają.",
    ],
    en: [
      "True two-sided text wrapping for Square images: an image placed in the middle of the page or inside a callout box now wraps text on both left and right sides just like Word, and lines above the top edge of the image run full width without an empty gap.",
      "Improved Top & Bottom wrapping and neighboring paragraphs: lines above an image placed mid-paragraph stay at the top, shaded callout boxes no longer stretch over empty space, and images extending upward wrap paragraphs above their anchor as well — consistently in Editing and Print Preview.",
      "Cleaner image card and phone Mobile view: the card shows the active wrap icon and highlights the current alignment, centered inline images stay centered when switched to Square, and on phones wide wrapped images stack cleanly while smaller Behind-text images stay visible.",
    ],
  },
  {
    v: "v1.01.90",
    pl: [
      "Dokręcona ochrona przed przybliżaniem Safari na iPhonie: działa także przy dotknięciu marginesu akapitu i po dłuższym przytrzymaniu palca (odświeżana przy podniesieniu palca).",
      "Przycisk „Oddal 100%” pojawia się szybciej, ma większy cel dotykowy, reaguje od razu na dotyk bez zabierania kursora, a po schowaniu klawiatury (również przyciskiem na klawiaturze SwiftKey bez utraty fokusu) pasek edycji zjeżdża z powrotem na sam dół.",
    ],
    en: [
      "Tightened iPhone Safari auto-zoom protection: now also covers taps near paragraph margins and longer presses (refreshed on touch release).",
      "The “Reset zoom 100%” button appears faster, has a larger touch hit area, responds directly on touch without losing the caret, and the editing bar reliably returns to the bottom after dismissing third-party keyboards (like SwiftKey) without blur.",
    ],
  },
  {
    v: "v1.01.89",
    pl: [
      "Naprawiona blokada oddalania na iPhonie po przybliżeniu strony przez Safari: gdy przeglądarka ma powiększoną stronę, obszar dokumentu od razu odblokowuje natywne oddalanie dwoma palcami, w prawym górnym rogu pojawia się przycisk „Oddal 100%”, a wyjście z pisania automatycznie resetuje skalę strony z powrotem do 100%.",
      "Czystsza ochrona przed automatycznym zoomem Safari w Widoku mobilnym: bez podwójnego powiększania i bez przestawiania układu tekstu przy stuknięciu akapitu.",
    ],
    en: [
      "Fixed blocked pinch-out on iPhone after Safari page zoom: whenever the browser itself is zoomed in, the document viewport immediately unlocks native two-finger pinch-out, shows a “Reset zoom 100%” button in the visible top-right corner, and automatically resets browser zoom when exiting editing.",
      "Cleaner Safari focus-zoom protection in Mobile view: no double-zooming or text reflow jumps when tapping a paragraph.",
    ],
  },
  {
    v: "v1.01.88",
    pl: [
      "Bez wymuszonego zoomu Safari także w Widoku mobilnym: stuknięcie drobnego tekstu (np. 10–11 pt z Worda) łagodnie powiększa sam dokument na czas pisania i wraca po „Gotowe” — opcję można wyłączyć w panelu Widok („Przybliżaj mały tekst przy pisaniu”).",
      "Łatwe wyjście z natywnego przybliżenia Safari: gdy sama przeglądarka jest przybliżona, gest dwóch palców wraca do Safari zamiast przełączać widok dokumentu.",
      "Okno „Edytuj równanie” i pozostałe formularze na telefonie wykorzystują teraz pełną szerokość ekranu, zawsze mieszczą się nad klawiaturą, przewijają się do samego dołu bez cofania podczas pisania, a pasek formatowania chowa się na czas ich wypełniania.",
      "Szerokie równania blokowe w Widoku mobilnym przewijają się w bok zamiast wystawać poza ekran, a wizualne wyrównanie do lewej dla wyjustowanego tekstu na telefonie obejmuje też listy i pola tekstowe.",
    ],
    en: [
      "No forced Safari page zoom in Mobile view either: tapping small text (such as 10–11 pt Word text) gently zooms the document itself while typing and returns on Done — toggleable in the View panel (“Auto-zoom small text when typing”).",
      "Easy escape from native Safari page zoom: when the browser itself is zoomed in, two-finger pinch is left to Safari instead of hijacking the gesture to switch document layouts.",
      "The Edit Equation dialog and other forms on phones now use the full screen width, stay completely above the keyboard, scroll all the way to the bottom without jumping while typing, and temporarily hide the bottom formatting bar.",
      "Wide block equations in Mobile view now scroll horizontally instead of overflowing the screen, and mobile left-alignment for justified text also covers list items and text boxes.",
    ],
  },
  {
    v: "v1.01.87",
    pl: [
      "Koniec z wymuszonym przybliżaniem całej strony w Safari na telefonie: stuknięcie małego tekstu w Widoku desktopowym automatycznie przybliża sam dokument do wygodnej wielkości liter, stawia kursor w klikniętym miejscu, a po zakończeniu pisania wraca do dopasowanej szerokości strony.",
      "Szybkie przełączanie Widok mobilny / Widok desktopowy na dolnej wyspie telefonu — jeden przycisk pod kciukiem zarówno w Czytaniu, jak i w Edycji, a po przełączeniu gestem szczypania krótki dymek pozwala wrócić do Widoku mobilnego jednym stuknięciem.",
      "Czytelniejszy Widok mobilny i płynniejsze szczypanie: wyjustowane akapity na wąskim ekranie wyrównują się w podglądzie do lewej bez wielkich dziur między słowami (plik .docx bez zmian), a przy pomniejszaniu dwoma palcami tekst zwija się równo do środka ekranu.",
      "Dolny pasek na telefonie wraca od razu po zamknięciu klawiatury i okna edycji równania, a pola w oknach wstawiania mają rozmiar co najmniej 16 px, więc Safari nie przybliża przy nich strony.",
    ],
    en: [
      "No more forced Safari page zoom on phones: tapping small text in Desktop view now smoothly zooms the document itself to a comfortable reading size, places the caret where you tapped, and returns to fit-to-width when you finish editing.",
      "One-tap Mobile / Desktop view toggle on the phone bottom island — available in both Reading and Editing modes, plus a quick toast with a “Mobile view” undo button after switching to Desktop view by pinching.",
      "Cleaner Mobile view and smoother pinch-to-zoom: justified paragraphs visually align left on narrow screens to avoid wide word gaps (the .docx file stays unchanged), and pinching out shrinks the page symmetrically toward the center.",
      "The phone bottom bar now snaps back immediately after closing the keyboard or the equation dialog, and all dialog inputs stay at least 16 px on touch devices so Safari never zooms the page.",
    ],
  },
  {
    v: "v1.01.86",
    pl: [
      "Naprawiony błąd na iPhonie (Safari / PWA), w którym po przybliżeniu ekranu albo zamknięciu klawiatury w polu szukania dokument i dolny pasek zostawały zablokowane w połowie ekranu z pustym pasem pod spodem — na telefonie układ korzysta teraz bezpośrednio z pełnej wysokości ekranu (CSS flex 100dvh), a przybliżenie strony nie udaje otwartej klawiatury.",
      "Na telefonie otwarcie klawiatury w polu szukania automatycznie zamyka otwarty arkusz kart, żeby nie zasłaniał wyników, a podwójne stuknięcie w dolny pasek nie przybliża przypadkowo interfejsu.",
    ],
    en: [
      "Fixed an iPhone Safari / PWA layout bug where browser zoom or dismissing the keyboard from the search bar could leave the document and bottom bar stuck at half the screen height — phone layout now fills the full viewport directly with CSS flex (100dvh), and page pinch-zoom no longer falsely triggers keyboard mode.",
      "On phones, focusing the search box now automatically closes an open command sheet so it never stacks on top of the keyboard, and double-tapping the bottom bar no longer triggers accidental interface zoom.",
    ],
  },
  {
    v: "v1.01.85",
    pl: [
      "Lepsze skalowanie i przemieszczanie obrazów: ciągnięcie za górny lub lewy róg obrazu pływającego trzyma przeciwległy róg nieruchomo (jak w Wordzie) i od razu aktualizuje opływanie tekstu na żywo, a Cofnij przywraca rozmiar i pozycję jednym krokiem.",
      "Pionowe zdjęcia i zrzuty ekranu z telefonu przy wstawianiu i skalowaniu mieszczą się teraz na wysokości strony zamiast rozpychać ją poza kartkę.",
      "Przeciąganie obrazów między stronami przewija teraz widok płynnie przy krawędziach ekranu, nie zostawia obrazu w poprzek szarego pasa przerwy między stronami (klawisz Alt wyłącza przyciąganie), a obrazy „Przed tekstem / Za tekstem” przy dolnej krawędzi strony przycinają się równo do kartki jak w Wordzie.",
    ],
    en: [
      "Improved image resizing and dragging: dragging the top or left corner handle of a floating image keeps the opposite corner pinned (just like Word) and updates text wrapping live, while Undo restores both size and position in a single step.",
      "Tall portrait photos and mobile screenshots are now automatically constrained to fit the page body height on insert and resize instead of overflowing the page.",
      "Dragging images across pages now auto-scrolls smoothly near viewport edges, avoids dropping images across the page-break gap band (hold Alt for free placement), and clips Behind/In Front of Text images cleanly at the sheet edge to match Word.",
    ],
  },
  {
    v: "v1.01.84",
    pl: [
      "Dokładniejsze podświetlenie równań matematycznych po najechaniu i kliknięciu — ramka obejmuje dokładnie sam wzór zamiast rozciągać się na całą szerokość strony lub zwijać przy sztywnej interlinii.",
      "Więcej wzorów matematycznych z PDF zamienia się w prawdziwe, edytowalne równania Worda zamiast obrazków: doszły wysokie nawiasy i klamry układów równań (także złożone z kawałków i zagnieżdżone), duże operatory (sumy, iloczyny, całki), kreski nad wyrażeniami oraz układy wielowierszowe.",
      "Mniej ucinania na granicach między stronami: bardzo długie akapity dzielące się na 3 i więcej stron nie nakładają się na pas przerwy, a wysokie ułamki i wzory przy dolnej krawędzi strony przechodzą w całości na następną kartkę zamiast wpadać w margines.",
    ],
    en: [
      "Accurate math equation hover and selection highlights — the highlight now tightly wraps the rendered formula instead of stretching across the full page width or collapsing under exact line spacing.",
      "More math formulas from PDFs now convert to native editable Word equations instead of images: added tall brackets and piecewise braces (including multi-piece and nested delimiters), big n-ary operators (sums, products, integrals), overline bars, and multi-row systems.",
      "Cleaner page boundaries: very long paragraphs spanning 3 or more pages no longer overlap the page-break gap, and tall equations near the bottom of a page move cleanly to the next page instead of clipping into the margin or gap band.",
    ],
  },
  {
    v: "v1.01.83",
    pl: [
      "Znacznie szybszy zapis, otwieranie i cofanie zmian w plikach Worda ze zdjęciami: nowy silnik ZIP w Rust/WebAssembly kopiuje nietknięte obrazy i załączniki bez ponownego pakowania, a zmieniony XML kompresuje natywnie w przeglądarce — zapis dużych dokumentów jest do ~8× szybszy, a sprawdzanie stanu w tle do ~14× szybsze.",
    ],
    en: [
      "Much faster saving, opening, and undo checks on Word documents with images: a new zero-copy ZIP engine in Rust/WebAssembly keeps untouched media and attachments without recompressing them and compresses edited XML natively in the browser — saving large files is up to ~8x faster and background clean-state checks are up to ~14x faster.",
    ],
  },
  {
    v: "v1.01.82",
    pl: [
      "Szybsze przygotowanie skanów do OCR i obróbka zdjęć dokumentów (prostowanie, wybielanie tła, wykrywanie linii tabel) dzięki nowemu modułowi w Rust/WebAssembly — 2–4× krótszy czas na stronę i wyraźnie mniejsze zużycie pamięci na telefonie.",
      "Szybsze i dokładniejsze „Śledź zmiany” oraz „Porównaj wersje”: nowy liniowy algorytm różnic liczy duże dokumenty kilkadziesiąt razy szybciej bez alokacji dziesiątek megabajtów i bez przechodzenia w tryb przybliżony dla długich plików.",
    ],
    en: [
      "Faster scan preparation for OCR and document photo processing (deskewing, background whitening, table line detection) powered by a new Rust/WebAssembly module — 2–4x faster per page with much lower memory usage on mobile.",
      "Faster and more accurate Track Changes and Compare Versions: a new linear-space diff engine compares large documents dozens of times faster without allocating tens of megabytes or falling back to approximate mode on long files.",
    ],
  },
  {
    v: "v1.01.81",
    pl: [
      "Niezawodniejsze otwieranie i konwersja PDF tuż po aktualizacji aplikacji: pliki startowe silnika PDF trafiają od razu do pamięci offline, tryb awaryjny workera działa poprawnie, a przy chwilowym błędzie sieci aplikacja sama ponawia próbę zamiast blokować PDF do odświeżenia karty.",
    ],
    en: [
      "More reliable PDF opening and conversion right after an app update: PDF worker startup files are now cached immediately with the app shell, the fallback fake-worker path exports cleanly, and transient worker load errors automatically retry instead of getting stuck until reload.",
    ],
  },
  {
    v: "v1.01.80",
    pl: [
      "Wszystko, co aplikacja potrafi wyświetlić w pliku Worda, da się teraz stworzyć od pustej kartki: doszedł edytor równań matematycznych (ułamki, pierwiastki, indeksy, granice, sumy, całki i macierze z podglądem na żywo; kliknięcie istniejącego równania otwiera je do poprawki).",
      "Nowe narzędzia układu i treści: obramowanie i tło akapitu, zasady dzielenia akapitów między stronami oraz zakaz dzielenia wiersza tabeli, odsyłacze do nagłówków, zakładek i przypisów, numeracja przypisów dolnych i końcowych oraz podział kolumny.",
      "Bogatsze elementy dokumentu: rozszerzone pola formularza (lista z wpisem, pole wielowierszowe, etykieta i blokady), znakowanie obrazów jako dekoracyjne, twarda spacja oraz niełamliwy i miękki łącznik w oknie symboli, pełne formatowanie pól tekstowych, własny rozmiar tabeli powyżej 8×8 z oknem wymiarów oraz pola „Temat” i „Opis” w metadanych.",
      "Uzupełniona wstążka klasyczna, ekran Plik (dodane „Porównaj wersje”) oraz pasek na telefonie — doszła karta Korespondencja i brakujące polecenia formatowania, wstawiania i tabeli.",
    ],
    en: [
      "Everything the app can display in a Word document can now be created from a blank page: added an equation editor (fractions, roots, sub/superscripts, limits, sums, integrals, and matrices with live preview; clicking an existing equation opens it for editing).",
      "New layout and document tools: paragraph borders and shading, paragraph pagination controls and table row keep-together, cross-references to headings, bookmarks, and notes, footnote/endnote numbering options, and column breaks.",
      "Richer authoring controls: extended form fields (combo box, multi-line text, label, and lock options), decorative image flag, non-breaking space and soft/non-breaking hyphens in Symbols, fuller text box formatting, custom table sizes beyond 8×8 with a dimensions dialog, and Subject/Description metadata fields.",
      "Completed Classic Ribbon, File Backstage (added Compare Versions), and the mobile command bar with a new Mailings tab and the missing formatting, insert, and table actions.",
    ],
  },
  {
    v: "v1.01.76",
    pl: [
      "Wzory z PDF: ułamek w wykładniku (np. e^(3/2)) trafia do Worda jako wykładnik, a nie obok podstawy.",
      "Kolumna ułamków jeden pod drugim (np. kolejne ilorazy w wykładzie) nie nachodzi już na siebie: wiersze mają równe odstępy jak w PDF, a zbyt wysokie ułamki są proporcjonalnie zmniejszane.",
    ],
    en: [
      "PDF formulas: a fraction in an exponent (e.g. e^(3/2)) now goes into Word as an exponent instead of next to the base.",
      "A column of stacked fractions (e.g. successive ratios in a lecture) no longer overlaps: rows are evenly spaced as in the PDF, and fractions that are too tall are scaled down proportionally.",
    ],
  },
  {
    v: "v1.01.75",
    pl: [
      "Wzory z PDF (ułamki, pierwiastki, granice „lim”, potęgi i indeksy) trafiają do Worda jako prawdziwe równania, które można poprawiać, a nie jako obrazki. Gdy wzoru nie da się odczytać w całości, zostaje obrazkiem jak dotąd.",
      "Równania w podglądzie wyglądają jak w Wordzie: litery kursywą, mniejsze indeksy, rozmiar jak w PDF. Wzór nie rozpycha już wiersza, więc dokument w aplikacji nie rośnie o dodatkowe strony.",
      "Napis ukryty poza kartką PDF (np. „Typeset by FoilTEX” pod slajdem) nie trafia już do stopki Worda. Wykład z 58 slajdów ma po konwersji 59 stron zamiast 68.",
    ],
    en: [
      "PDF formulas (fractions, roots, “lim” limits, powers and subscripts) now come into Word as real, editable equations instead of pictures. A formula that can’t be read completely stays a picture as before.",
      "Equations in the preview look as they do in Word: italic letters, smaller subscripts, the same size as in the PDF. A formula no longer stretches its line, so the document doesn’t grow extra pages in the app.",
      "Text hidden outside the PDF page (e.g. “Typeset by FoilTEX” below a slide) no longer ends up in the Word footer. A 58-slide lecture now converts to 59 pages instead of 68.",
    ],
  },
  {
    v: "v1.01.74",
    pl: [
      "PDF ze stopką tuż pod tekstem (np. slajdy z LaTeX-a) nie rozrasta się już w Wordzie: ostatni wiersz strony nie spada na nową kartkę, więc wykład z 58 stron ma po konwersji 68 zamiast 83.",
      "Akapity z wstawkami matematycznymi (x → −∞, x < 0) zawijają się bliżej oryginału: spacje między słowami nie są już ściskane razem z literami, a strzałki i symbole mają szerokość jak w PDF.",
    ],
    en: [
      "PDFs with a footer right below the text (e.g. LaTeX slides) no longer grow in Word: the last line of a page doesn’t spill onto a new page, so a 58-page lecture now converts to 68 pages instead of 83.",
      "Paragraphs with inline math (x → −∞, x < 0) wrap closer to the original: word spaces are no longer condensed along with letters, and arrows and symbols keep their PDF width.",
    ],
  },
  {
    v: "v1.01.73",
    pl: [
      "Wzory z PDF w Wordzie trzymają się swojego wiersza: tekst przed wzorem („A(x) =”) stoi w tej samej linii co wzór, kolumna ułamków jeden pod drugim nie skleja się w jeden obrazek, a mianowniki typu n² + n + 1 nie gubią liter.",
    ],
    en: [
      "PDF formulas stay on their own line in Word: text before a formula (“A(x) =”) sits on the same line as the formula, a column of stacked fractions no longer merges into one image, and denominators like n² + n + 1 keep all their characters.",
    ],
  },
  {
    v: "v1.01.72",
    pl: [
      "Lepsza konwersja PDF z LaTeX-a (wykłady, slajdy) do Worda: kropki i przecinki nie wychodzą już jako ogromne znaki, które sklejały sąsiednie wiersze, a słowa z ligaturami („definicja”, „oficjalny”) nie gubią liter.",
      "Wzory na slajdach z dużą czcionką: ułamki, pierwiastki i układy równań z klamrą rozpoznają się jako całe wzory, a symbole zbiorów ℕ, ℤ, ℚ, ℝ zostają w tekście jak w oryginale.",
    ],
    en: [
      "Better conversion of LaTeX PDFs (lectures, slides) to Word: periods and commas no longer come out as huge characters that merged neighbouring lines, and words with ligatures (“definition”, “official”) keep all their letters.",
      "Formulas on large-print slides: fractions, roots and brace-delimited systems of equations are recognised as whole formulas, and set symbols ℕ, ℤ, ℚ, ℝ stay in the text as in the original.",
    ],
  },
  {
    v: "v1.01.71",
    pl: [
      "Porządki pod maską dla stabilności: moduły aplikacji reagują teraz na wspólne zdarzenia zamiast nadpisywać sobie nawzajem globalne funkcje, co zmniejsza ryzyko kolizji przy przełączaniu kart, zmianie języka i zamykaniu dokumentów.",
      "Uporządkowana kolejność warstw okien: podgląd wydruku zawsze otwiera się nad wyskakującymi okienkami edycji, a pasek wyszukiwania w nagłówku wraca do swojej szerokości bez zacinania przy Esc.",
    ],
    en: [
      "Under-the-hood stability cleanup: app modules now listen to shared lifecycle events instead of wrapping each other’s global functions, reducing edge-case conflicts across tab switches, language changes, and closing documents.",
      "Unified overlay layering: Print Preview now always sits above compose popovers, and the ribbon search field expands and collapses cleanly on Esc without layout jitter.",
    ],
  },
  {
    v: "v1.01.70",
    pl: [
      "Poprawki interfejsu, dostępności i skrajnych danych: pusty panel Konspektu pokazuje teraz czytelną informację, długie nazwy plików na kartach skracają się w środku (widać numer wersji i rozszerzenie), liczniki nie skaczą przy zmianie cyfr, a listy komentarzy i korekty obsługują setki pozycji bez przycinania.",
      "Płynniejsze gesty i szacunek dla ustawienia „Ogranicz ruch”: dymki na telefonie zamykają się teraz gestem w górę (zgodnie z krawędzią, z której wchodzą), podpowiedzi dymkowe nie znikają przy włączonym ograniczaniu ruchu, a nawigacja klawiaturą po formularzach i oknie lokalnego AI nie gubi fokusu.",
      "Poprawione marginesy bezpiecznych stref (notch / Dynamic Island) na iPhonie w poziomie, większe cele kliknięcia przycisków na wstążce i szynie iPada oraz wyższy kontrast etykiet porównywarki w trybie ciemnym.",
    ],
    en: [
      "UI, accessibility, and edge-case fixes: an empty Outline panel now shows a clear message, long filenames in document tabs truncate in the middle (keeping version numbers visible), live counters stay aligned, and review/grammar lists handle hundreds of entries smoothly.",
      "Better gestures and Reduced Motion support: mobile top toasts now dismiss with an upward swipe (matching their entry edge), tooltips stay visible when Reduced Motion is enabled, and keyboard focus is preserved in compose forms and the Local AI dialog.",
      "Fixed landscape safe-area insets on iPhone, enlarged small ribbon and iPad rail touch targets, and improved dark-mode contrast for comparison badges.",
    ],
  },
  {
    v: "v1.01.69",
    pl: [
      "Naprawione otwieranie i konwersja PDF — w wersji 1.01.68 pliki PDF przestały się otwierać („Nie udało się otworzyć pliku PDF”).",
    ],
    en: [
      "Fixed opening and converting PDFs — in version 1.01.68 PDF files stopped opening (“Could not open the PDF file”).",
    ],
  },
  {
    v: "v1.01.68",
    pl: [
      "Otwieranie i konwersja PDF działają znowu na starszych iPadach i iPhone’ach (iPadOS/iOS 18, np. iPad 7. generacji). Wcześniej plik PDF po prostu się nie otwierał.",
    ],
    en: [
      "Opening and converting PDFs works again on older iPads and iPhones (iPadOS/iOS 18, e.g. iPad 7th generation). Previously the PDF simply would not open.",
    ],
  },
  {
    v: "v1.01.67",
    pl: [
      "Nowy przycisk „Zapisz jako PDF” na górze Plik → Eksportuj. Otwiera Podgląd wydruku z podpowiedzią, co kliknąć w następnym oknie (inną dla Chrome, Safari i iPhone’a/iPada), a plik PDF dostaje od razu nazwę dokumentu — także przy zwykłym drukowaniu.",
    ],
    en: [
      "New “Save as PDF” button at the top of File → Export. It opens Print Preview with a tip on what to pick in the next window (different for Chrome, Safari and iPhone/iPad), and the PDF is named after your document — also when printing normally.",
    ],
  },
  {
    v: "v1.01.66",
    pl: [
      "Podgląd PDF działa jak swobodne płótno: powiększoną stronę przesuniesz palcem w każdą stronę i nic się nie ucina. Przybliżasz szczypaniem (od 25% do 400%), gładzikiem albo Ctrl/⌘ + kółkiem — dokładnie w miejscu pod palcami — a dwukrotne stuknięcie przełącza między dopasowaniem do szerokości a ok. 200%.",
      "iPhone w poziomie: przy pisaniu z otwartą klawiaturą zostaje jeden cienki pasek formatowania, a przycisk „Gotowe” jest mniejszy i nie zasłania tekstu — widać kilka linijek zamiast jednej.",
    ],
    en: [
      "The PDF viewer now works like a free canvas: pan a zoomed page in any direction with nothing cut off. Zoom with a pinch (25% to 400%), the trackpad or Ctrl/⌘ + wheel, right where your fingers are, and double-tap to toggle between fit width and about 200%.",
      "iPhone in landscape: while typing with the on-screen keyboard open, only one slim formatting bar stays and the Done button is smaller and no longer covers text, so you see several lines instead of one.",
    ],
  },
  {
    v: "v1.01.65",
    pl: [
      "Natywny podgląd PDF bez konwersji: przy otwieraniu pliku .pdf możesz wybrać szybki podgląd 1:1 (z zaznaczaniem i kopiowaniem tekstu, wyszukiwaniem, powiększaniem, drukowaniem i przełączaniem między kartami) albo od razu konwersję na Word (.docx), a wybór można zapamiętać i zmienić w menu ⋯. W podglądzie PDF w każdej chwili przekonwertujesz plik na Word jednym kliknięciem.",
      "Konwersja wzorów matematycznych 2D z PDF na Word (.docx): ułamki, pierwiastki, granice (lim), sumy, całki i wysokie nawiasy trafiają teraz do dokumentu jako ostre obrazki w linii z tekstem (wyrównane do linii bazowej i z tekstem alternatywnym ALT), a zwykły tekst, nagłówki i numeracja podpunktów zostają w pełni edytowalne.",
    ],
    en: [
      "Native PDF view mode without conversion: when opening a .pdf file, you can now choose an instant 1:1 PDF viewer (with text selection and copy, search, zoom, printing, and open-document tabs) or convert straight to Word (.docx), with an optional “Remember my choice” setting changeable in menu ⋯. You can also convert an open PDF to Word anytime with one click.",
      "2D math formula conversion from PDF to Word (.docx): fractions, roots, limits, sums, integrals, and tall delimiters are now rendered as crisp inline pictures aligned to the text baseline with ALT text, while surrounding prose, headings, and numbered lists stay fully editable.",
    ],
  },
  {
    v: "v1.01.63",
    pl: [
      "Teksty alternatywne obrazów (ALT) z pliku .docx są teraz od razu widoczne w podglądzie: okienko „ALT” pokazuje istniejący opis (z Worda lub zapisany wcześniej), a opis widzą też czytniki ekranu, podgląd pełnoekranowy i linki do obrazów. Poprawiono też sprawdzanie dostępności przy polach tekstowych i zapis ALT przy wielu obrazach w jednym akapicie.",
    ],
    en: [
      "Picture alternative text (ALT) from .docx files is now synced into the preview: the ALT dialog shows existing descriptions (from Word or previous edits), and screen readers, the full-screen image viewer, and picture links all see the alt text. Also improved accessibility checks alongside text boxes and ALT editing when a paragraph contains multiple pictures.",
    ],
  },
  {
    v: "v1.01.62",
    pl: [
      "Oblewanie obrazów „Przyległe” w Podglądzie wydruku: kolejne akapity poniżej obrazu zachowują teraz dokładnie taki sam odstęp i zawijanie wierszy jak w widoku Edycji i w Microsoft Wordzie.",
    ],
    en: [
      "Square-wrapped pictures in Print Preview: subsequent paragraphs beneath a floating picture now preserve the exact same side margin and line wrapping as in Edit view and Microsoft Word.",
    ],
  },
  {
    v: "v1.01.61",
    pl: [
      "Oblewanie tekstu przy przesuwaniu obrazów „Przyległe” i „Góra i dół” w obrębie strony: przeniesienie obrazu wyżej na wcześniejszy akapit przepina jego kotwicę tak jak w Wordzie, więc tekst poprawnie opływa obraz zamiast wchodzić pod niego.",
      "Czytelniejsze menu „Zawijanie tekstu”: opisy trybów nie ucinają się już wielokropkiem i mieszczą się w całości również na wąskich ekranach.",
    ],
    en: [
      "Text wrapping when dragging Square and Top and bottom pictures within the same page: moving a picture up onto an earlier paragraph now re-anchors it like Word, so surrounding text flows cleanly around the picture instead of slipping underneath.",
      "Cleaner Text wrapping menu: wrap descriptions are more concise and no longer get clipped with an ellipsis.",
    ],
  },
  {
    v: "v1.01.60",
    pl: [
      "Swobodne przesuwanie obrazów po stronie i między stronami: każdy obraz w trybie Przyległe, Góra i dół, Za tekstem lub Przed tekstem możesz po zaznaczeniu przeciągać myszą lub palcem oraz precyzyjnie przesuwać strzałkami (1 pt, z Shift 10 pt) — położenie zapisuje się w pliku tak jak w Wordzie i działa też w Podglądzie wydruku. Gdy spróbujesz przeciągnąć obraz „W linii z tekstem”, podpowiedź pozwala jednym kliknięciem przełączyć go na „Przyległe”.",
      "Ulepszone prowadnice i przyciąganie dla obrazów i pól tekstowych: rozróżnienie linii środka kartki, marginesów i innych obiektów, dyskretne etykiety przyciągania oraz wykrywanie równych odstępów między obiektami (w mm); przytrzymanie Alt wyłącza przyciąganie.",
    ],
    en: [
      "Free image positioning across the page and between pages: any selected floating picture (Square, Top and bottom, Behind text, or In front of text) can now be dragged by mouse or touch and nudged with arrow keys (1 pt, or 10 pt with Shift), saved as standard Word positioning and preserved in Print Preview. Trying to drag an inline picture shows a quick hint with a one-click switch to Square.",
      "Upgraded snapping guides shared by pictures and text boxes: distinct guide lines for page center, margins, and other objects, subtle snap badges, and equal-spacing detection in mm; hold Alt to disable snapping.",
    ],
  },
  {
    v: "v1.01.59",
    pl: [
      "Płynniejsza wstążka przy bardzo długich dokumentach (100–200 stron): chowanie i wysuwanie wstążki na laptopie nie wymusza już przeliczania stylów i układu całego dokumentu w każdej klatce animacji — w Safari na Macu animacja przyspieszyła nawet 20-krotnie, a w Chrome 4-krotnie.",
    ],
    en: [
      "Smoother auto-hiding ribbon on very long documents (100–200 pages): collapsing and expanding the ribbon on desktop no longer triggers full-document style recalculation or page re-measurement on every frame — making the animation up to 20× faster in Safari and 4× faster in Chrome.",
    ],
  },
  {
    v: "v1.01.58",
    pl: [
      "Wstążka „Chowaj przy przewijaniu” dopasowana do urządzenia: na laptopie i komputerze wraca płynna animacja zwijania razem z całym układem strony, a na telefonie i iPadzie rząd poleceń płynie nad dokumentem bez przesuwania tekstu pod palcem (a ikony lewej szyny płynnie podjeżdżają w górę).",
    ],
    en: [
      "Device-aware auto-hiding ribbon: laptops and desktops keep the smooth full-layout accordion animation, while phones and tablets use the zero-jump floating overlay so text stays locked under your finger (with left-rail icons smoothly gliding up to fill the top space).",
    ],
  },
  {
    v: "v1.01.57",
    pl: [
      "Wstążka „Chowaj przy przewijaniu” (i pasek na iPhonie): treść dokumentu stoi teraz idealnie w miejscu pod palcem w trakcie chowania i wysuwania paska — rząd poleceń płynie nad dokumentem zamiast rozpychać układ strony, a Safari/iOS nie cofa już przewinięcia ani nie wysuwa wstążki od odbicia na dole dokumentu.",
    ],
    en: [
      "Auto-hiding ribbon (and iPhone toolbar): document text now stays locked under your finger while the bar hides or reappears — the command row glides smoothly over the top instead of shifting the page layout, and Safari/iOS no longer jumps scroll position or pops the ribbon open on bottom overscroll bounce.",
    ],
  },
  {
    v: "v1.01.56",
    pl: [
      "Rozpoznawanie tekstu (OCR) ze skanów i zdjęć: lepiej radzi sobie z ostrymi cieniami na zdjęciach z telefonu, zaokrąglonymi kafelkami w infografikach (nie zlewają się już w krzywą tabelę) oraz wyblakłym drukiem i znakiem paragrafu (§).",
      "Pogrubienia ze skanów: OCR automatycznie rozpoznaje pogrubione nagłówki i etykiety w zeskanowanych dokumentach i przenosi je jako prawdziwe pogrubienie do Worda.",
    ],
    en: [
      "Text recognition (OCR) for scans and photos: handles sharp shadows on phone photos, rounded infographic cards (no longer merging into broken tables), faded print, and section signs (§) much more accurately.",
      "Bold text from scans: OCR now automatically detects bold headings and labels on scanned pages and preserves them as real bold formatting in Word.",
    ],
  },
  {
    v: "v1.01.55",
    pl: [
      "Wstążka w trybie „Chowaj przy przewijaniu”: dolny pasek stanu i lewa szyna nie przeskakują już ani nie wyjeżdżają poza dół okna w trakcie wysuwania i chowania wstążki, a na krótkich jednostronicowych dokumentach wstążka nie odbija się z powrotem przy lekkim przewinięciu.",
    ],
    en: [
      "Auto-hiding ribbon: the bottom status bar and left rail no longer jump or get pushed past the bottom of the window while the ribbon expands or collapses, and short single-page documents no longer cause the ribbon to bounce back on small scrolls.",
    ],
  },
  {
    v: "v1.01.54",
    pl: [
      "Stabilność i pamięć na telefonie: podgląd zwalnia teraz stare adresy obrazów i czcionek przy każdym przerysowaniu, ostrzeżenie przed zamknięciem karty pilnuje też niezapisanych dokumentów otwartych w tle, a kliknięcie linku w Podglądzie wydruku nie wyprowadza już z aplikacji.",
      "iPad, telefon i wygląd: na iPadzie wstążka startuje teraz domyślnie w wygodniejszej gęstości „Dotyk”, przyciski dolnego paska na telefonie reagują na wciśnięcie, a w dymkach recenzji nie „kleją się” już podświetlenia po stuknięciu palcem.",
      "Dostępność i ciemny motyw: mocniejsze obwódki fokusu klawiatury i obsługa trybu wysokiego kontrastu, czytelniejsze kolory ostrzeżeń/błędów/sukcesu oraz zakładek kontekstowych w ciemnym motywie, zatrzymanie klawisza Tab wewnątrz Podglądu wydruku i ekranu Plik, przetłumaczone etykiety czytników ekranu oraz poprawne polskie odmiany liczników (np. „1 słowo”, „1 niezapisana”).",
    ],
    en: [
      "Stability and mobile memory: the preview now frees old image and font URLs on every redraw, closing the browser tab also warns about unsaved background document tabs, and clicking a link in Print Preview no longer navigates away from the app.",
      "iPad, phone, and interaction polish: on iPad the ribbon now defaults to Touch density, phone bar buttons give instant press feedback, and review bubbles no longer keep sticky hover states after tapping.",
      "Accessibility and dark mode: higher-contrast keyboard focus rings and Forced Colors support, higher-contrast status and contextual colors in dark mode, keyboard focus trapping in Print Preview and the File screen, translated screen-reader labels, and proper singular/plural counters.",
    ],
  },
  {
    v: "v1.01.53",
    pl: [
      "Konwersja PDF na Worda: wyrazy dzielone dywizem na końcu wiersza (np. „zachowy-” / „wać”) zapisują się teraz jako prawdziwy miękki dywiz Worda — wiersz łamie się jak w PDF, a po edycji albo na ekranie telefonu wyraz skleja się w całość i da się go normalnie wyszukać oraz zamienić. Takie akapity są też w pełni edytowalne (również w plikach z Worda).",
      "Telefon: rząd poleceń nad klawiaturą nie przesuwa już przycisków w bok przy chowaniu klawiatury, a nowy pusty dokument tworzony podczas edycji zawsze od razu dostaje kursor w pierwszym akapicie.",
    ],
    en: [
      "PDF to Word conversion: words hyphenated across line breaks now use Word's native optional hyphen — lines still break like the PDF, while editing or reflowing on a phone joins the word cleanly and Find & Replace matches the whole word. Paragraphs containing optional hyphens are now fully editable (including in documents from Word).",
      "Phone: the command bar above the keyboard no longer shifts buttons horizontally when the keyboard closes, and creating a new blank document while already editing always places the cursor in the first paragraph right away.",
    ],
  },
  {
    v: "v1.01.52",
    pl: [
      "Tabulatory (prawy, środkowy, dziesiętny i z kropkami): po ustawieniu tabulatora w akapicie naciśnięcie klawisza Tab i pisanie od razu wyrównuje tekst na żywo do wybranej pozycji, bez czekania na przerysowanie dokumentu.",
      "iPad (pionowo 769–1023 px): panel „Znajdź i zamień” staje teraz obok dokumentu (nie zasłania podświetlonych trafień), a przycisk pinezki pozwala przypiąć obok także pozostałe panele.",
    ],
    en: [
      "Tab stops (right, center, decimal, and leaders): after setting a tab stop on a paragraph, pressing Tab and typing now aligns text live to that stop right away without waiting for a redraw.",
      "iPad (portrait 769–1023 px): the Find & Replace panel now docks beside the document so highlighted matches stay visible, and the pin button also works for docking other panels on tablets.",
    ],
  },
  {
    v: "v1.01.51",
    pl: [
      "Konwersja PDF na Worda: wąskie podświetlenia wewnątrz ramek (np. wyróżniona komenda w bloku kodu) zostają teraz zakreśleniem tekstu zamiast tworzyć pustą tabelę i psuć odstępy pod ramką, a osobne ramki bez tła nie sklejają się już w jedną tabelę zebrową.",
      "Nagłówki i stopki z PDF: numerowane polecenia w treści na różnych wysokościach strony nie trafiają już omyłkowo do nagłówka, a wyśrodkowane numery stron ze spacją wiodącą zostają na środku stopki.",
    ],
    en: [
      "PDF to Word conversion: narrow highlights inside bordered boxes (such as a highlighted command in a code block) now stay as inline text shading instead of creating an empty nested table and breaking spacing below the box, and separate unshaded frames no longer merge into a zebra table.",
      "PDF headers and footers: numbered body prompts at different vertical positions are no longer mistaken for running page headers, and centered page numbers with a leading space stay centered in the footer.",
    ],
  },
  {
    v: "v1.01.50",
    pl: [
      "Poprawki z audytu na iPadzie, telefonie i komputerze: czerwone paski zmian z marginesu nie przebijają już przez panel „Zmiany i komentarze”, okno nowego komentarza otwiera się przy zaznaczonym tekście zamiast w lewym górnym rogu, a panel „Znajdź i zamień” pokazuje teraz jedno „Brak trafień” po zamianie wszystkich wystąpień.",
      "Wklejanie tabeli z arkusza zachowuje kolor tła komórek (np. podświetlony nagłówek), a Wytnij całego zaznaczonego akapitu nie zostawia po sobie pustej linijki — jak w Wordzie.",
    ],
    en: [
      "Polish from iPad, phone, and desktop review: red margin change bars no longer bleed through the Changes & Comments panel, the new-comment popover opens beside the selected text instead of the top-left corner, and Find & Replace now shows a single \"No matches\" line after replacing all hits.",
      "Pasting a spreadsheet table now keeps cell background shading (such as highlighted headers), and cutting an entire selected paragraph removes its empty line just like Word.",
    ],
  },
  {
    v: "v1.01.49",
    pl: [
      "Konwersja PDF na Worda: punkty numerowane („1. …”, „2. …”), których dalsze wiersze zaczynają się pod samym numerem, są teraz jedną zwykłą listą Worda. Każdy punkt to jeden akapit, a punkty rozdzielone nagłówkiem dalej należą do tej samej listy. Dzięki temu po dopisaniu albo usunięciu punktu numery same się przeliczają, a układ zostaje jak w PDF.",
    ],
    en: [
      "PDF to Word conversion: numbered points (\"1. …\", \"2. …\") whose following lines start right under the number now become one regular Word list. Each point is a single paragraph, and points separated by a heading stay in the same list. Adding or deleting a point now renumbers the rest, and the layout still matches the PDF.",
    ],
  },
  {
    v: "v1.01.48",
    pl: [
      "Konwersja PDF na Worda: szary pas na marginesie kartki (np. miejsce na komentarze) nie skleja już ramek i tekstu w jedną wielką tabelę na całą stronę, a jasne tło w ramce z kodem nie spycha tekstu w dół o całą swoją wysokość. Szeroki odstęp po wzorze (np. „KMgF3     fluorek…”) zostaje odstępem, zamiast zwijać się do jednej spacji.",
    ],
    en: [
      "PDF to Word conversion: a grey strip in the page margin (such as a comment area) no longer merges frames and text into one page-sized table, and a light background behind a code box no longer pushes the text down by its full height. A wide gap after a formula (like \"KMgF3     fluoride…\") stays a gap instead of collapsing to a single space.",
    ],
  },
  {
    v: "v1.01.47",
    pl: [
      "Konwersja PDF na Worda (tabele bez linii i harmonogramy): aplikacja rozpoznaje teraz jak Word także tabele całkowicie bez ramek i cieniowania (np. cenniki 3-kolumnowe, zestawienia klucz–wartość i małe tabelki), nie psując 2-kolumnowych artykułów ani paragonów.",
      "Harmonogramy z szarymi pasami (jak z Excela): naprawiono rozstrzelenie wierszy przy wyśrodkowanej w pionie trzeciej kolumnie, zachowano pełny pas nagłówka (nie zamienia się w zakreślenie tekstu), rozdzielono krótkie linijki w komórkach (np. nazwisko i adres) oraz zatrzymano wystawanie podświetlenia aktywnego akapitu poza krawędź tabeli.",
    ],
    en: [
      "PDF to Word conversion (borderless tables & schedules): the app now detects completely borderless, unshaded tables just like Word (3-column grids, key–value summaries, and small tables), while keeping two-column articles and receipts untouched.",
      "Shaded schedule bands (such as Excel exports): fixed oversized vertical gaps when a right-hand column is vertically centered, kept the header bar as a real table row instead of a text highlight, kept short stacked lines (like name and street) as separate paragraphs, and prevented the active-paragraph focus bar from spilling outside shaded cells.",
    ],
  },
  {
    v: "v1.01.46",
    pl: [
      "Konwersja PDF na Worda: aplikacja rozpoznaje teraz jak Word także tabele bez pionowych linii — nowoczesne tabele z samymi poziomymi liniami, styl akademicki (linia pod nagłówkiem i na dole), tabele z cieniowanym nagłówkiem, tabele zebrowe (naprzemienne pasy tła) oraz tabele z samą ramką zewnętrzną. Linie stają się prawdziwymi ramkami komórek zamiast obrazka w tle.",
    ],
    en: [
      "PDF to Word conversion: the app now detects tables without vertical lines just like Word — modern horizontal-rule tables, academic booktabs tables, shaded-header tables, zebra-striped tables, and outer-box-only grids. Rules become real cell borders instead of a background image.",
    ],
  },
  {
    v: "v1.01.45",
    pl: [
      "Tabele: nowy wiersz lub kolumna dziedziczą krój, rozmiar i pogrubienie tekstu z sąsiedniego wiersza (jak w Wordzie), a wklejenie tabeli HTML w prostym dokumencie bez własnych stylów zachowuje domyślny Aptos 12 zamiast przełączać na Calibri 11.",
      "iPhone i iPad: wyższy uchwyt zwiniętego nagłówka na telefonie (łatwiej w niego trafić bez przypadkowego kliknięcia paska sekcji pod spodem), podświetlenia z dokumentu nie nachodzą na tytuły okienek (np. „Zapisz jako”), a przeciągnięcie po tekście przy otwartym dymku komentarza od razu zaznacza treść.",
    ],
    en: [
      "Tables: inserting a new row or column now inherits the font, size, and bold styling from the adjacent row (like Word), and pasting an HTML table into a minimal document without styles keeps default Aptos 12 instead of switching to Calibri 11.",
      "iPhone and iPad: the collapsed header grip on phones is taller so tapping it doesn't hit the section bar underneath, document highlights no longer bleed onto dialog titles (like Save As), and dragging across text while a comment bubble is open selects immediately.",
    ],
  },
  {
    v: "v1.01.44",
    pl: [
      "Telefon (iPhone): otwarty krótki 1-stronicowy dokument nie ciągnie już całej aplikacji w górę i w dół, nie ucina góry kartki po zwinięciu nagłówka ani nie rysuje niebieskiej ramki wokół ekranu po stuknięciu tła. W plikach bez nagłówków zniknął też pusty pasek u góry ekranu.",
    ],
    en: [
      "Phone (iPhone): short one-page documents no longer drag the whole app up and down, clip the top of the page when collapsing the header, or show a blue focus outline around the screen after tapping the background. The empty top bar strip is also gone for documents without headings.",
    ],
  },
  {
    v: "v1.01.43",
    pl: [
      "Tabele: kliknięcie w puste miejsce wysokiej lub pustej komórki (np. w jej dolnej połowie) stawia kursor w tej komórce zamiast przeskakiwać do sąsiedniej kolumny albo kolejnego wiersza.",
    ],
    en: [
      "Tables: clicking the empty space inside a tall or empty cell (for example its lower half) now places the cursor in that cell instead of jumping to a neighbouring column or the next row.",
    ],
  },
  {
    v: "v1.01.42",
    pl: [
      "Edycja jak wydruk: przypisy dolne stoją na dole swojej strony (nad stopką), tak samo jak w podglądzie wydruku i w Wordzie, i można je od razu edytować na miejscu. Liczba stron w Edycji zgadza się z wydrukiem.",
      "iPhone i Safari: skasowanie całego tekstu punktu listy klawiszem Backspace zostawia pusty punkt z kursorem — można od razu pisać dalej (dawniej znikał punktor i kursor).",
      "Komentarze i zablokowane akapity: kliknięcie Komentarza w przypisie nie powoduje już błędu, a zaznaczenie fragmentu w akapicie tylko do odczytu nie przeskakuje po cichu do poprzedniego słowa — pojawia się wyjaśnienie blokady.",
      "Drobne poprawki: numer „Str. N/M” aktualizuje się po przewinięciu na kolejną stronę, otwarcie innego pliku czyści starą frazę i podświetlenia szukania, pole Szukaj na tablecie jest szersze, a podpowiedź po wstawieniu spisu treści wskazuje „Wstaw → Spis treści → Aktualizuj”.",
    ],
    en: [
      "Editing looks like print: footnotes now sit at the bottom of their own page (above the footer), just like in Print Preview and Word, and stay directly editable in place. Page count in Editing matches print.",
      "iPhone and Safari: clearing all text of a list item with Backspace keeps the empty item and cursor so you can keep typing right away (previously the bullet and cursor disappeared).",
      "Comments and locked paragraphs: clicking Comment while inside a footnote no longer throws an error, and selecting text in a read-only paragraph no longer jumps back to an earlier word — it explains why the paragraph is locked.",
      "Polish: the “Page N/M” status updates reliably as you scroll to the next page, opening a new file clears the previous search query and highlights, the tablet search box is wider, and the table-of-contents hint points to “Insert → Table of contents → Update”.",
    ],
  },
  {
    v: "v1.01.41",
    pl: [
      "Telefon: tabele z PDF-a są teraz czytelne — cienkie linie komórek nie znikają, wcięcia w wąskich komórkach nie łamią słów litera po literze, a wąskie kolumny dostają szerokość na najdłuższe słowo kosztem szerszych obok.",
    ],
    en: [
      "Phone: tables from PDFs are now readable — thin cell borders no longer vanish, paragraph indents in narrow cells no longer break words letter by letter, and narrow columns get enough room for their longest word from wider neighbours.",
    ],
  },
  {
    v: "v1.01.40",
    pl: [
      "Edycja wygląda jak wydruk: nagłówek i stopka są na każdej stronie, a „Strona N z M” pokazuje właściwe numery (dawniej nagłówek był tylko na pierwszej stronie, a stopka tylko na ostatniej, z „Strona 1 z 1”). Wysoki nagłówek spycha tekst na każdej stronie, jak w Wordzie.",
      "Spis treści: przy wpisach są prawdziwe numery stron (dawniej same „1”), a wpisy trzeciego poziomu mają numer w tej samej linii.",
      "Telefon: pod zdjęciem zmniejszonym do szerokości ekranu nie zostaje już puste miejsce.",
    ],
    en: [
      "Editing looks like print: the header and footer appear on every page and “Page N of M” shows the right numbers (the header used to appear only on page one and the footer only on the last page, with “Page 1 of 1”). A tall header pushes the text down on every page, like in Word.",
      "Table of contents: entries show real page numbers (it used to be all “1”), and level-three entries keep the number on the same line.",
      "Phone: no more empty space under a photo scaled down to the screen width.",
    ],
  },
  {
    v: "v1.01.39",
    pl: [
      "Naprawione: po skasowaniu całego tekstu akapitu klawisz Delete w pustej linijce mógł po zapisie poprzestawiać tekst dalszej części dokumentu (np. treść tabeli w złych komórkach). Teraz plik zapisuje się dokładnie tak, jak widać.",
      "Telefon: gdy kursor stoi w tabeli, arkusz kart od razu pokazuje kartę Tabela (wcześniej była schowana na końcu rzędu).",
    ],
    en: [
      "Fixed: after clearing all text of a paragraph, pressing Delete on the empty line could shuffle text further down the document once saved (e.g. table content in the wrong cells). The file now saves exactly as shown.",
      "Phone: with the cursor in a table, the tab sheet now shows the Table tab straight away (it used to be hidden at the end of the row).",
    ],
  },
  {
    v: "v1.01.38",
    pl: [
      "PDF → Word: punkt listy w tabeli zawinięty na dwa wiersze jest jednym akapitem — po dopisaniu słów tekst przelewa się jak w Wordzie (dawniej każdy wiersz był osobnym akapitem).",
      "PDF → Word: tekst w komórce z ramką nie wchodzi już na linię i sąsiednią kolumnę.",
    ],
    en: [
      "PDF → Word: a list item in a table that wraps onto two lines is one paragraph — added words flow on like in Word (each line used to be a separate paragraph).",
      "PDF → Word: text in a bordered cell no longer runs over the line into the next column.",
    ],
  },
  {
    v: "v1.01.37",
    pl: [
      "Listy numerowane: tekst punktu zaczyna się w tym samym miejscu w Czytaniu, Edycji i na wydruku — jak w Wordzie (dawniej każdy tryb miał inny odstęp po numerze).",
      "iPhone i iPad: Enter na końcu punktu listy — wpisany tekst trafia do nowego punktu, a nie do akapitu pod listą.",
      "Wklejanie: po zamianie wklejonego tekstu na listę lub pogrubienie przycisk „Zachowaj tylko tekst” wkleja go jak Word — dokładnie tak, jak był.",
      "PDF → Word: harmonogramy i tabele z Excela — puste szare wiersze są wierszami tabeli (dawniej obrazek), odstępy w tekście stoją jak w PDF, a na telefonie szare pasy mają całą szerokość.",
    ],
    en: [
      "Numbered lists: item text starts at the same place in Reading, Editing and print — like in Word (each mode used to leave a different gap after the number).",
      "iPhone and iPad: pressing Enter at the end of a list item — what you type goes into the new item, not the paragraph below the list.",
      "Paste: after pasted text is turned into a list or bold, “Keep text only” pastes it like Word — exactly as it was.",
      "PDF → Word: schedules and tables from Excel — empty grey rows are table rows (used to be a picture), gaps in text sit where they are in the PDF, and grey bands span the full width on phones.",
    ],
  },
  {
    v: "v1.01.36",
    pl: ["PDF → Word: skan zapisany przez skaner na ogromnej stronie jest zmniejszany do A4 w całości — dawniej każda strona szła na 3 poziome kartki z tekstem wielkości 49 pt."],
    en: ["PDF → Word: a scan saved on a huge page is scaled down to A4 as a whole — each page used to become 3 landscape sheets with 49 pt text."],
  },
  {
    v: "v1.01.35",
    pl: ["PDF → Word: wykłady i notatki z LaTeX-a — polskie litery są poprawne („Możemy”, a nie „Mo»emy”), słowa mają spacje, a wiersze stoją w dobrej kolejności."],
    en: ["PDF → Word: LaTeX lectures and notes — Polish letters are correct, words keep their spaces and lines stay in the right order."],
  },
  {
    v: "v1.01.34",
    pl: ["Telefon: w arkuszu „Główne” jest teraz „Cofnij” obok „Ponów” — nie trzeba go szukać w górnym pasku."],
    en: ["Phone: the “Home” sheet now has “Undo” next to “Redo” — no need to look for it in the top bar."],
  },
  {
    v: "v1.01.33",
    pl: [
      "PDF → Word: zakreślenia z PDF-a są tłem tekstu, jak w Wordzie — tekst nie przesuwa się, nie zmienia kolejności i nie ucina się na telefonie.",
      "Linie do wpisywania („recover ______ energy”) widać na całą długość, ze spacjami po obu stronach — także w widoku mobilnym.",
      "Wydruk zachowuje zakreślenia, tło komórek i linie tabulatorów.",
    ],
    en: [
      "PDF → Word: highlights from a PDF become text shading, like in Word — text no longer shifts, changes order or gets cut off on phones.",
      "Fill-in lines (“recover ______ energy”) show at full length with spaces on both sides — in mobile view too.",
      "Printing keeps highlights, cell shading and tab lines.",
    ],
  },
  {
    v: "v1.01.32",
    pl: [
      "Nowy ekran startowy: krótszy tytuł, równe przyciski, a na telefonie ostatnie pliki od razu widoczne.",
      "Ostatnio otwierane: pliki o tej samej nazwie jako jedna pozycja — starsze wersje rozwiniesz pod „+3 starsze wersje”. Przy każdym pliku widać, czy to Word, czy PDF.",
      "Bez otwartego pliku nie ma narzędzi do dokumentu (lewy pasek, tryb, powiększenie), a szukanie jest wyszarzone.",
    ],
    en: [
      "New start screen: a shorter title, even buttons, and on phones your recent files are visible right away.",
      "Recently opened: files with the same name are one entry — expand older versions under “+3 older versions”. Each file shows whether it is Word or PDF.",
      "With no file open, document tools (left bar, mode, zoom) are hidden and search is greyed out.",
    ],
  },
  {
    v: "v1.01.31",
    pl: ["Lepszy kontrast: szare podpisy są ciemniejsze, a niebieskie przyciski w ciemnym motywie czytelniejsze."],
    en: ["Better contrast: grey captions are darker and blue buttons in dark mode are easier to read."],
  },
  {
    v: "v1.01.30",
    pl: [
      "Nowa wersja aplikacji włącza się dopiero po kliknięciu „Aktualizuj” — nie wchodzi już „po części” sama przy otwarciu.",
      "Okno „Co nowego” po każdej aktualizacji. Otworzysz je też w każdej chwili: menu ⋯ → Co nowego.",
    ],
    en: [
      "A new app version starts only after you tap “Update” — it no longer half-loads by itself on launch.",
      "A “What's new” window after every update. Open it any time from the ⋯ menu → What's new.",
    ],
  },
  {
    v: "v1.01.29",
    pl: ["Szukanie: po wpisaniu nowej frazy strzałki ↑ ↓ szukają nowej — bez klikania „Odznacz”."],
    en: ["Search: after typing a new phrase, the ↑ ↓ arrows search for it — no need to tap “Clear” first."],
  },
  {
    v: "v1.01.28",
    pl: ["Tryb skupienia: wyjście na tablecie i przycisk na dolnym pasku."],
    en: ["Focus mode: exit on tablets and a button on the bottom bar."],
  },
  {
    v: "v1.01.27",
    pl: ["Esc w polu Szukaj wraca do dokumentu."],
    en: ["Esc in the Search field returns to the document."],
  },
  {
    v: "v1.01.26",
    pl: ["Wstążka przyklejona do górnej krawędzi okna."],
    en: ["The ribbon sticks to the top edge of the window."],
  },
];

const WHATS_NEW_SEEN_KEY = "documents-workbench-seen-version";

/** @param {string} [since] tylko wydania nowsze niż ta wersja; bez — cała lista */
function showWhatsNew(since) {
  // vMAJOR.MM.PP z zerami — porównanie napisów = porównanie wersji
  const items = since ? WHATS_NEW.filter((e) => e.v > since) : WHATS_NEW;
  if (!items.length) return;
  const body = document.createElement("div");
  body.className = "whats-new";
  for (const e of items) {
    const h = document.createElement("h3");
    h.textContent = e.v;
    const ul = document.createElement("ul");
    for (const line of currentLang === "en" ? e.en : e.pl) {
      const li = document.createElement("li");
      li.textContent = line;
      ul.append(li);
    }
    body.append(h, ul);
  }
  const title = since && items.length === 1 ? t("whatsNewTitle", { v: items[0].v }) : t("whatsNewAllTitle");
  appDialog({ title, body, actions: [{ label: t("whatsNewOk"), value: true, kind: "primary" }] });
}

(function initWhatsNew() {
  document.getElementById("whatsNewMenuItem")?.addEventListener("click", () => showWhatsNew());
  let seen = null;
  try {
    seen = localStorage.getItem(WHATS_NEW_SEEN_KEY);
    if (seen === APP_BUILD_VERSION) return;
    localStorage.setItem(WHATS_NEW_SEEN_KEY, APP_BUILD_VERSION);
  } catch (_) {
    return; // bez pamięci przeglądarki okno wyskakiwałoby przy każdym starcie
  }
  // Pierwsze wejście w ogóle (brak workera) — nic. Pierwsza aktualizacja po dodaniu „Co nowego”
  // (worker jest, zapisanej wersji jeszcze nie) — tylko ta wersja.
  const returning = !!navigator.serviceWorker?.controller;
  if (!seen && !returning) return;
  const since = seen || WHATS_NEW[1]?.v || "";
  const show = () => setTimeout(() => showWhatsNew(since), 600);
  if (document.readyState === "complete") show();
  else window.addEventListener("load", show, { once: true });
})();
