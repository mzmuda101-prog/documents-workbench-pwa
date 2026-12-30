#!/usr/bin/env node
/**
 * Przewodnik po aplikacji: docs/samples/przewodnik.docx (przyciski „Przykład” / „Wypróbuj”).
 *
 * Dokument-samouczek: każda sekcja pokazuje jedną funkcję i mówi „Spróbuj: …”. Zawiera
 * celowo materiał dla paneli — nagłówki (skróty sekcji, Struktura), pola {{…}}, trigger
 * !podpis, błędy typograficzne (Korekta), powtórzone słowa (Znajdź i zamień, całe słowa,
 * wielkość liter), śledzone zmiany + komentarz (Recenzja), przypis, tabelę, listy,
 * długie zdanie (Statystyki) i metadane z autorem („Usuń dane osobowe”), klikalny spis treści
 * (linki do zakładek przy nagłówkach) i odsyłacz REF \h (Linki), pola formularza Worda —
 * tekst z tekstem zastępczym, lista, data, pole wyboru (Formularz), obraz z podpisem i link do
 * niego (podgląd obrazu po najechaniu, suwak rozmiaru), karta z kropkami (tabulatory z kropkami o różnych
 * długościach — przyciąganie z ⌘/Ctrl) i polem tekstowym, fragment dla malarza formatów, śledzenie zmian,
 * porównanie wersji, korespondencję seryjną (pola z rozdz. 3) oraz asystenta, słownik i autokorektę.
 *
 *   node scripts/gen-guide-docx.mjs
 */
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import JSZip from "jszip";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const OUT = path.join(__dirname, "..", "docs", "samples", "przewodnik.docx");

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const REV = 'w:author="Anna Recenzentka" w:date="2026-09-20T10:00:00Z"';

// run: string = zwykły tekst; { t, b, i, u, color } = sformatowany; { raw } = gotowy XML
function run(x) {
  if (typeof x === "string") return `<w:r><w:t xml:space="preserve">${esc(x)}</w:t></w:r>`;
  if (x.raw) return x.raw;
  const pr = `${x.b ? "<w:b/>" : ""}${x.i ? "<w:i/>" : ""}${x.u ? '<w:u w:val="single"/>' : ""}${x.color ? `<w:color w:val="${x.color}"/>` : ""}${x.hl ? `<w:highlight w:val="${x.hl}"/>` : ""}`;
  return `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ""}<w:t xml:space="preserve">${esc(x.t)}</w:t></w:r>`;
}
const p = (runs, style, extraPPr = "") => {
  const list = Array.isArray(runs) ? runs : [runs];
  const pPr = style || extraPPr ? `<w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ""}${extraPPr}</w:pPr>` : "";
  return `<w:p>${pPr}${list.map(run).join("")}</w:p>`;
};
// Rozdziały mają zakładki _GuideN — do nich prowadzi spis treści i odsyłacz (jak w Wordzie).
const chapters = [];
const h1 = (t) => {
  const n = chapters.push(t);
  return `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="${100 + n}" w:name="_Guide${n}"/>${run(t)}<w:bookmarkEnd w:id="${100 + n}"/></w:p>`;
};
const tocEntry = (n) => `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:hyperlink w:anchor="_Guide${n}" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t xml:space="preserve">${esc(chapters[n - 1])}</w:t></w:r></w:hyperlink></w:p>`;
// odsyłacz Worda (Wstaw → Odsyłacz, „Wstaw jako hiperłącze”) = pole REF z \h
const xref = (bookmark, text) => ({ raw: `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF ${bookmark} \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>` });
// kontrolki zawartości Worda (Deweloper → Formanty)
let sdtId = 500;
const sdtText = (alias) => ({ raw: `<w:sdt><w:sdtPr><w:alias w:val="${alias}"/><w:id w:val="${++sdtId}"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>Kliknij tutaj, aby wpisać.</w:t></w:r></w:sdtContent></w:sdt>` });
const sdtList = (alias, items, current) => ({ raw: `<w:sdt><w:sdtPr><w:alias w:val="${alias}"/><w:id w:val="${++sdtId}"/><w:dropDownList w:lastValue="${esc(current)}">${items.map((i) => `<w:listItem w:displayText="${esc(i)}" w:value="${esc(i)}"/>`).join("")}</w:dropDownList></w:sdtPr><w:sdtContent><w:r><w:t>${esc(current)}</w:t></w:r></w:sdtContent></w:sdt>` });
const sdtDate = (alias) => ({ raw: `<w:sdt><w:sdtPr><w:alias w:val="${alias}"/><w:id w:val="${++sdtId}"/><w:showingPlcHdr/><w:date><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="pl-PL"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date></w:sdtPr><w:sdtContent><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>Wybierz datę.</w:t></w:r></w:sdtContent></w:sdt>` });
const sdtCheck = (alias) => ({ raw: `<w:sdt><w:sdtPr><w:alias w:val="${alias}"/><w:id w:val="${++sdtId}"/><w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/></w:rPr><w:t>☐</w:t></w:r></w:sdtContent></w:sdt>` });
// obraz w zdaniu (Wstaw → Obraz w Wordzie): rysunek inline, rId do word/media; cx/cy w EMU
const image = (rId, cx, cy, name, descr) => ({ raw: `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="${esc(name)}" descr="${esc(descr)}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="${esc(name)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>` });
// link do miejsca w dokumencie (Wstaw → Link → Miejsce w tym dokumencie)
const anchorLink = (bookmark, text) => ({ raw: `<w:hyperlink w:anchor="${bookmark}" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:hyperlink>` });
// tabulator z kropkami (Word: Akapit → Tabulatory → Znaki wiodące 2) — „Miejscowość: ………”
const tabRun = { raw: "<w:r><w:tab/></w:r>" };
const dots = (label, pos) => p([label, tabRun], null, `<w:tabs><w:tab w:val="left" w:leader="dot" w:pos="${pos}"/></w:tabs>`);
// pole tekstowe (Wstaw → Pole tekstowe): wps + kopia VML jak zapisuje Word; położenie od marginesu
// i akapitu kotwicy (przesuwa się razem z akapitem), cm → EMU / pt
const textbox = (id, text, xCm, wCm, hCm) => {
  const E = (cm) => Math.round(cm * 360000);
  const P = (cm) => Math.round(cm * 2835) / 100;
  const para = `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p>`;
  return { raw: `<w:r><w:rPr><w:noProof/></w:rPr><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="45720" distB="45720" distL="114300" distR="114300" simplePos="0" relativeHeight="${251659264 + id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>${E(xCm)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${E(wCm)}" cy="${E(hCm)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Pole tekstowe ${id}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${E(wCm)}" cy="${E(hCm)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="1F5FBF"/></a:solidFill><a:miter lim="800000"/></a:ln></wps:spPr><wps:txbx><w:txbxContent>${para}</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t" anchorCtr="0"><a:spAutoFit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect id="Pole tekstowe ${id}" style="position:absolute;margin-left:${P(xCm)}pt;margin-top:0;width:${P(wCm)}pt;height:${P(hCm)}pt;z-index:${id};mso-wrap-style:square;mso-position-horizontal-relative:margin;mso-position-vertical-relative:text" filled="t" fillcolor="white" stroked="t" strokecolor="#1F5FBF" strokeweight=".75pt"><v:textbox style="mso-fit-shape-to-text:t"><w:txbxContent>${para}</w:txbxContent></v:textbox></v:rect></w:pict></mc:Fallback></mc:AlternateContent></w:r>` };
};
// podpis rysunku (styl Legenda) z zakładką — cel linku / odsyłacza, jak przy „Wstaw podpis” w Wordzie
const caption = (bookmark, id, text) => `<w:p><w:pPr><w:pStyle w:val="Caption"/><w:jc w:val="center"/></w:pPr><w:bookmarkStart w:id="${id}" w:name="${bookmark}"/>${run(text)}<w:bookmarkEnd w:id="${id}"/></w:p>`;
const h2 = (t) => p(t, "Heading2");
const tip = (t) => p([{ t: "Spróbuj: ", b: true, color: "1F5FBF" }, t], "Tip");
const bullet = (runs) => p(runs, "ListParagraph", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
const num = (runs) => p(runs, "ListParagraph", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>');

const cell = (t, head) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${head ? '<w:shd w:val="clear" w:color="auto" w:fill="E8EEF8"/>' : ""}</w:tcPr>${p(head ? { t, b: true } : t)}</w:tc>`;
const table = (rows) => `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((r, i) => `<w:tr>${r.map((c) => cell(c, i === 0)).join("")}</w:tr>`).join("")}</w:tbl>`;

const body = [
  p("Przewodnik po Documents Workbench", "Title"),
  p([{ t: "Ten plik to jednocześnie instrukcja i poligon. ", b: true }, "Wszystko, co tu zmienisz, zostaje w Twojej przeglądarce — dokument nie jest nigdzie wysyłany. Możesz śmiało psuć: przycisk ↶ cofa każdą zmianę, a oryginalny przykład wczytasz ponownie przez „Przewodnik po aplikacji” w menu ⋯."]),
  tip("przewiń w dół albo użyj skrótów sekcji nad dokumentem (to nagłówki tego pliku). Panele narzędzi otwierają ikony po lewej stronie (na telefonie przycisk z kluczem na dolnym pasku)."),
  "@@TOC@@",

  h1("1. Czytanie i edycja"),
  p("Aplikacja startuje w trybie Czytanie — nic przypadkiem się nie zmieni. Naciśnij „Edytuj” u góry po prawej (na telefonie przycisk trybu w nagłówku albo ołówek na dole) i kliknij w dowolny akapit, żeby pisać jak w Wordzie. W menu trybu są trzy pozycje: Edycja, Sugerowanie (każda zmiana zostaje propozycją) i Czytanie."),
  p("W Edycji u góry jest wstążka z kartami: Narzędzia główne, Wstaw, Układ, Recenzja, Korespondencja, Widok i Asystent, a gdy kursor stoi w tabeli, także Tabela. Na telefonie te same karty są na pasku przy dolnej krawędzi — stuknij nazwę karty („Główne”). Na komputerze i tablecie w „Plik” → Opcje wybierzesz wstążkę Uproszczoną albo Klasyczną i to, kiedy ją widać: Zawsze, Chowaj przy przewijaniu albo Tylko karty."),
  p("Nie wiesz, gdzie coś jest? „Szukaj narzędzia…” (Ctrl/⌘+Shift+P, także w menu ⋯) znajduje polecenia po nazwie. Na komputerze środkowy przycisk myszy otwiera koło poleceń, a na iPadzie stuknięcie dwoma palcami; zębatka pod kołem pozwala je ułożyć po swojemu."),
  tip("przełącz na Edycja, kliknij na końcu tego zdania i dopisz kilka słów. Potem zaznacz jedno słowo i kliknij B, I albo U. Na końcu kliknij ↶ — zmiany się cofną."),
  p(["Formatowanie z Worda zostaje: ", { t: "pogrubienie", b: true }, ", ", { t: "kursywa", i: true }, ", ", { t: "podkreślenie", u: true }, ", ", { t: "kolor", color: "C0392B" }, " i ", { t: "wyróżnienie", hl: "yellow" }, "."]),
  p("Enter dzieli akapit, Shift+Enter łamie wiersz w tym samym akapicie, Tab na liście zmienia poziom punktu. Strzałki przechodzą między akapitami, Delete na końcu akapitu dołącza następny, a kliknięcie obok tekstu stawia kursor w najbliższym wierszu."),
  p("Zaznaczanie jak w Wordzie, także przez wiele akapitów: przeciągnij myszą (na telefonie — uchwytami), Shift+klik, Shift+strzałki albo Ctrl/⌘+A (cała treść). Pisanie, Delete, Wytnij i Wklej zastępują całe zaznaczenie, a B, I, U, kolor, krój i rozmiar zmieniają je w każdym akapicie."),
  p("Krój i rozmiar czcionki wybierasz na karcie Narzędzia główne (Ctrl/⌘+Shift+> / < — większa / mniejsza). Pola pokazują to, co jest w miejscu kursora; przy zaznaczeniu z różnymi rozmiarami są puste, a pasek stanu na dole pokazuje np. „Arial · 9–14 pt”. Rozmiar wybrany bez zaznaczenia dotyczy tylko tekstu, który wpiszesz w tym miejscu."),

  h1("2. Szukanie oraz Znajdź i zamień"),
  p("Najemca płaci czynsz do dziesiątego dnia miesiąca. Najemca dba o lokal, a najemca pokrywa drobne naprawy. Najemcami mogą być też osoby prawne."),
  tip("wpisz „najemca” w polu szukania (u góry, na telefonie na dole) i naciśnij Enter (kolejne trafienia: Enter albo ↑ ↓). W panelu Znajdź i zamień zaznacz „Tylko całe słowa” — „Najemcami” przestanie być trafieniem; „Rozróżniaj wielkość liter” zostawi tylko to, co napisano małą literą — dokładnie tak, jak w polu szukania."),

  h1("3. Pola do uzupełnienia — szablon"),
  p("Umowę zawarto dnia {{data_podpisania}} w {{miasto}} pomiędzy {{wynajmujacy}} a {{najemca}}. Czynsz wynosi {{kwota}} zł miesięcznie."),
  tip("otwórz Korespondencja → Pola do uzupełnienia i kliknij „Skanuj pola” — pojawi się formularz z pięcioma polami. Wpisz wartości i „Wypełnij”. Wartości zapiszesz do pliku JSON na kolejną umowę."),

  h1("4. Formularz Worda — pola do klikania"),
  p("Word ma gotowe pola formularza: listę do wyboru, datę z kalendarza, pole wyboru i pole tekstowe z szarą podpowiedzią. Tutaj działają tak samo — i po zapisie dalej działają w Wordzie."),
  p(["Imię i nazwisko: ", sdtText("Imię i nazwisko")]),
  p(["Dział: ", sdtList("Dział", ["Sprzedaż", "Marketing", "IT"], "Sprzedaż")]),
  p(["Data rozpoczęcia: ", sdtDate("Data rozpoczęcia")]),
  p([sdtCheck("Zgoda"), " Akceptuję warunki"]),
  tip("kliknij „Sprzedaż” i wybierz inny dział, kliknij datę i wybierz dzień z kalendarza, kliknij ☐ — zaznaczy się od razu. Wszystkie pola widać też w panelu Formularz (Korespondencja → Formularz; liczba przy nazwie mówi, ile ich jest)."),

  h1("5. Gotowe teksty"),
  p("Gotowy tekst to zapisany fragment, który wstawiasz, wpisując wykrzyknik i nazwę. Może zawierać dzisiejszą datę, pola do uzupełnienia i miejsce na kursor."),
  tip("otwórz Wstaw → Gotowe teksty i kliknij „Dodaj przykładowe teksty”. Potem w trybie Edycja wpisz tutaj „!” — pojawi się lista; wybierz np. !dzis albo !pozdrawiam (zapyta o imię i nazwisko)."),
  p("Podpis na końcu pisma: !podpis"),
  p("Ten skrót nie ma jeszcze gotowego tekstu — zapisz w panelu tekst o nazwie „podpis” i kliknij „Rozwiń w dokumencie”."),

  h1("6. Korekta typografii"),
  p("W tym akapicie są błędy  do poprawienia : podwójne spacje, spacja przed dwukropkiem, trzy kropki zamiast wielokropka... oraz \"proste cudzysłowy\" zamiast polskich. nowe zdanie od małej litery też się znajdzie, ale skrót „sp. z o.o.” zostanie w spokoju."),
  tip("otwórz panel Korekta (ikona po lewej) i kliknij „Skanuj dokument”. Każdą sugestię poprawisz osobno albo wszystkie naraz — formatowanie akapitu zostaje."),

  h1("7. Recenzja: zmiany i komentarze"),
  p([
    "Termin płatności wynosi ",
    { raw: `<w:del w:id="1" ${REV}><w:r><w:delText>14</w:delText></w:r></w:del>` },
    { raw: `<w:ins w:id="2" ${REV}><w:r><w:t>30</w:t></w:r></w:ins>` },
    " dni od doręczenia faktury.",
  ]),
  p([
    { raw: '<w:commentRangeStart w:id="10"/>' },
    "Kara umowna wynosi 5% wartości zlecenia.",
    { raw: '<w:commentRangeEnd w:id="10"/><w:r><w:commentReference w:id="10"/></w:r>' },
  ]),
  tip("otwórz „Zmiany i komentarze” (ikona dymka po lewej) — zobaczysz zmianę recenzentki (14 → 30) i komentarz do kary umownej. Kliknij ✓ albo ✗ w dymku obok strony albo przy zmianie w panelu, albo „Akceptuj wszystkie”. W akapicie ze zmianą możesz też pisać, jak w Wordzie — tekst wpisany we wstawce zostaje jej częścią."),

  h1("8. Przypisy, tabele i listy"),
  p([
    "Aplikacja pokazuje przypisy tak jak Word",
    { raw: '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>' },
    ". Najedź na numer przypisu, żeby zobaczyć jego treść; w Edycji dwuklik przenosi do przypisu na dole strony — jego tekst poprawisz tam jak zwykły akapit (Enter = nowy akapit przypisu), a klik w numer przypisu wraca do tekstu. Lista przypisów jest też w panelu Recenzja.",
  ]),
  p("Nowy przypis: Wstaw → „Przypis dolny” (Ctrl/⌘+Alt+F) albo „Przypis końcowy” (Ctrl/⌘+Alt+D) — numer pojawia się w miejscu kursora, a kursor przechodzi do tekstu przypisu. Numery idą po kolei w tekście, a skasowanie numeru w tekście usuwa cały przypis (jak w Wordzie). Wstaw → „Numeracja przypisów…” zmienia sposób numerowania, a długi przypis przechodzi na następną stronę."),
  table([
    ["Funkcja", "Gdzie", "Skrót"],
    ["Szukaj", "pole szukania", "Ctrl/⌘+F"],
    ["Cofnij / Ponów", "↶ ↷ w Edycji", "Ctrl/⌘+Z / Ctrl/⌘+Shift+Z"],
    ["Czytanie ⇄ Edycja", "przycisk trybu u góry", "Ctrl/⌘+Alt+E"],
    ["Tryb skupienia", "dolny pasek lub menu ⋯", "Ctrl/⌘+Alt+F (poza tekstem)"],
    ["Podgląd wydruku", "menu ⋯", "Ctrl/⌘+P"],
  ]),
  bullet("Lista punktowana — w trybie Edycja Enter dodaje kolejny punkt."),
  bullet("Tab przesuwa punkt poziom niżej, Shift+Tab wyżej."),
  num("Lista numerowana — numeracja przelicza się sama."),
  num("Drugi punkt listy numerowanej."),

  h1("9. Statystyki, eksport i metadane"),
  p("To zdanie jest celowo bardzo długie, bo panel Statystyki pokazuje najdłuższe zdania w dokumencie, a długie zdania, choć czasem potrzebne w umowach i pismach urzędowych, zwykle czyta się trudniej, więc warto je od czasu do czasu podzielić na krótsze i sprawdzić, czy wciąż mówią to samo."),
  tip("panel Statystyki (Recenzja → Statystyki) pokaże liczbę słów, czas czytania i to długie zdanie (kliknij je, żeby do niego przejść). „Eksportuj (TXT, MD, HTML)…” w menu ⋯ zapisze tekst albo PDF. W Metadanych („Plik” → Informacje, na telefonie w panelu narzędzi) jest autor „Jan Przykładowy” — przycisk „Usuń dane osobowe” wyczyści go przed wysłaniem pliku."),

  p("„Podgląd wydruku…” w menu ⋯ (albo Ctrl/⌘+P) pokazuje, co wyjdzie z drukarki, z przyciskami „Drukuj…” i „Zapisz jako PDF”. To prawdziwe kartki z marginesami, nagłówkiem i numerem na każdej stronie. Gdy tekst leży bliżej niż 6,35 mm od krawędzi kartki, podgląd ostrzega: wiele drukarek tam nie drukuje."),

  h1("10. Linki i odsyłacze"),
  p(["Spis treści na początku tego pliku to linki do rozdziałów — jak w Wordzie. Ten akapit ma też odsyłacz: szczegóły zapisu są w rozdziale ", xref("_Guide12", "12. Zapis i otwieranie plików"), "."]),
  tip("kliknij odsyłacz w zdaniu wyżej — dokument przeskoczy do rozdziału o zapisie. Na dole pojawi się „↩ Wróć” (albo Alt+←): wróci dokładnie tutaj. Link do strony WWW otworzy się w nowej karcie, a aplikacja zostanie otwarta."),
  p(["Celem linku może być też obraz — jak w Wordzie (Link → Miejsce w tym dokumencie). Przykład: ", anchorLink("_RefRysunek1", "Rysunek 1"), " pokazuje ikonę aplikacji, która stoi kilka akapitów niżej."]),
  tip("najedź myszą na „Rysunek 1” w zdaniu wyżej (na telefonie przytrzymaj na nim palec) — obraz pokaże się w okienku, a dokument się nie przesunie. Kliknięcie (stuknięcie) przeniesie do obrazu, „↩ Wróć” wraca tutaj."),
  p("Obraz w dokumencie zmieniasz w trybie Edycja: kliknięcie obrazu pokazuje kartę z suwakiem szerokości (procent szerokości tekstu), wyrównaniem, tekstem alternatywnym i usuwaniem."),
  p("„Zamień obraz” na tej karcie wstawia nowy plik w to samo miejsce i w tym samym rozmiarze — układ strony się nie rusza (np. nowa mapka w karcie terenu). Gdy proporcje są inne, brzegi są przycinane („Wypełnij”); przycisk obok pokazuje cały obraz z białymi pasami. To samo zrobisz, przeciągając plik na obraz albo wklejając obraz, gdy jest zaznaczony."),
  tip("przełącz na Edycja, kliknij obraz poniżej i przeciągnij suwak — karta stoi w miejscu, obraz zmienia się na żywo, a jeden ↶ cofa całą zmianę."),
  p([image("rIdImg1", 1800000, 1800000, "Ikona aplikacji", "Ikona Documents Workbench: kartka z zagiętym rogiem na niebieskim tle")], null, '<w:jc w:val="center"/>'),
  caption("_RefRysunek1", 201, "Rysunek 1. Ikona aplikacji Documents Workbench"),

  h1("11. Na telefonie i tablecie"),
  bullet("Dwa palce przybliżają i oddalają tekst — procent widać na żywo."),
  bullet("Nagłówek aplikacji chowa się przy przewijaniu; pociągnij w dół na samej górze albo użyj uchwytu pod nim, żeby go wysunąć."),
  bullet("„Zapisz” w Safari zapisuje kopię pliku (Pliki → Pobrane)."),
  bullet("Widok mobilny zawija tekst do szerokości ekranu (jak Word na iPhonie), a desktopowy pokazuje kartki jak na wydruku — przełączysz go ikonami na dolnym pasku (na telefonie przyciskiem widoku obok szukania); „Auto” dobiera widok do ekranu."),
  bullet("Po powrocie do aplikacji ostatni dokument otwiera się sam, w tym samym miejscu i z niezapisanymi zmianami — przez 12 godzin i tylko na tym urządzeniu. Zamknięty dokument, plik z hasłem i plik większy niż 25 MB same nie wracają."),

  h1("12. Zapis i otwieranie plików"),
  p("„Zapisz” zapisuje zmiany w oryginalnym pliku, jeśli otworzyłeś go przyciskiem „Otwórz”, przeciągnięciem do okna albo przez „Otwórz za pomocą” (Chrome i Edge na komputerze) — o zgodę zapyta raz. W innym wypadku zapyta, gdzie zapisać kopię. „Zapisz jako” zawsze tworzy kopię. Licznik przy „Zapisz” pokazuje, ile zmian czeka na zapis. Plik zostaje zwykłym .docx — otworzysz go w Wordzie, Pages i LibreOffice."),
  p("Zainstalowana aplikacja (Chrome / Edge → „Zainstaluj”) pojawia się w menu „Otwórz za pomocą” przy plikach .docx na Windowsie i Macu, a na Androidzie w „Udostępnij”. Na iPhonie i iPadzie pliki otwierasz z wnętrza aplikacji."),
  p("Pliki Worda z hasłem otwierają się po wpisaniu hasła i po zapisie dalej mają to samo hasło. Aplikacja nigdzie go nie zapisuje. Wydruk, PDF, tekst i inne kopie takiego dokumentu są już bez hasła — aplikacja najpierw o tym uprzedza."),
  p("Zanim „Zapisz” nadpisze plik, aplikacja go sprawdza. Gdyby miało z niego zniknąć coś, czego nie usuwasz (np. przypis), tekst różnił się od ekranu albo Word mógłby pliku nie otworzyć, zobaczysz „Zapis wstrzymany”: oryginał zostaje nietknięty, a pracę możesz zapisać jako kopię."),
  p("Zapis zostawia w przeglądarce kopię dokumentu (do 25 MB, o ile przeglądarka pozwala ją przechować). Znajdziesz ją w „Poprzednich wersjach” („Plik” → Informacje, na telefonie w panelu narzędzi): możesz ją otworzyć albo porównać z bieżącą."),
  tip("zmień coś, zobacz licznik przy „Zapisz”, a potem użyj „Zapisz jako”, żeby mieć własną kopię tego przewodnika."),

  h1("13. Tworzenie dokumentu od zera"),
  p("„Nowy dokument” (ekran startowy, menu ⋯, „Plik” → Nowy albo Ctrl/⌘+Alt+N) tworzy plik od razu w przeglądarce: pusty dokument A4, pismo z polami {{…}} albo notatka / raport z tytułem i nagłówkami. Pierwsze „Zapisz” zapyta o nazwę i miejsce."),
  p("Na karcie Wstaw są m.in. podział strony, linia pozioma, dzisiejsza data, symbol i równanie, a na karcie Narzędzia główne styl akapitu (Normalny, Tytuł, Podtytuł, Nagłówek 1–3, Cytat) i wyrównanie. Nagłówki od razu trafiają do skrótów sekcji, Struktury i spisu treści w Wordzie. Enter na końcu nagłówka zaczyna zwykły tekst, a Ctrl/⌘+Enter przenosi dalszy tekst na nową stronę."),
  tip("kliknij na końcu tego akapitu i wybierz styl akapitu „Nagłówek 2” — pojawi się w skrótach sekcji. Potem Wstaw → „Dzisiejsza data”, a na koniec ↶ cofnie jedno i drugie."),
  p("Przyciski „Punktory” i „Numerowanie” robią listę (drugi raz — zdejmują). Tab / Shift+Tab albo przyciski wcięcia zmieniają poziom punktu; Enter w pustym punkcie kończy listę, a Backspace na początku punktu zdejmuje numerację."),
  p("Ctrl/⌘+K (albo Wstaw → „Link…”) robi link z zaznaczonego tekstu — do strony WWW albo do miejsca w tym dokumencie: nagłówka lub obrazu (najechanie na link do obrazu pokazuje jego podgląd bez przewijania, na dotyku przytrzymanie palca). Gdy kursor stoi w linku, pod nim pojawia się mała karta: otwórz, zmień, usuń. Na karcie Wstaw są też pola formularza (tekst, lista wyboru, data, pole wyboru) — wstawiasz je w środek zdania i dalej piszesz obok — oraz spis treści z nagłówków 1–3, który później aktualizujesz tym samym przyciskiem."),
  tip("zaznacz słowo „spis treści” w zdaniu wyżej, naciśnij Ctrl/⌘+K, przełącz na „Miejsce w dokumencie” i wybierz rozdział 1 — kliknięcie w link (albo „Otwórz” na karcie) przeniesie Cię tam."),
  p("Wstaw → „Tabela” pokazuje siatkę — wybierasz liczbę kolumn i wierszy. Tab przechodzi do następnej komórki, a w ostatniej dokłada wiersz. Gdy kursor stoi w tabeli, pojawia się karta „Tabela”: wstawianie i usuwanie wierszy i kolumn, scalanie komórek, obramowanie, kolor komórki, sortowanie."),
  p("Wstaw → „Obraz…” wstawia zdjęcie z dysku (na telefonie także z aparatu), a Ctrl/⌘+V wkleja zrzut ekranu. Duże zdjęcia są zmniejszane, żeby plik nie puchł. Kliknięcie obrazu pokazuje kartę: suwak szerokości, wyrównanie, tekst alternatywny (opis dla czytników ekranu) i usuwanie — działa też z obrazami z plików Worda."),
  p("Wstaw → „Pole tekstowe” stawia napis w dowolnym miejscu strony, jak w Wordzie — np. „ok 34 m.” obok mapki. Od razu piszesz w środku; Esc kończy. Kliknięcie zaznacza pole: przeciągasz je (przyciąga się do marginesów, środka strony, krawędzi obrazów i linijek tekstu — Alt wyłącza), uchwytami zmieniasz szerokość, a karta pod polem zmienia czcionkę, pogrubienie, wyrównanie, ramkę i tło. Drugie kliknięcie (albo Enter) to znowu pisanie, Delete usuwa. Pola tekstowe z plików Worda działają tak samo."),
  tip("kliknij w komórkę tabeli z rozdziału 8 — pojawi się karta „Tabela”; dodaj wiersz poniżej i wpisz coś, przechodząc Tabem."),
  p("Przycisk „A” na pasku to kolor czcionki (paleta jak w Wordzie, „Automatyczny”, „Więcej kolorów…”). Bez zaznaczenia kolor obowiązuje dla dalszego pisania."),
  p("Zakreślacz („Wyróżnienie tekstu”) ma własny przycisk obok koloru czcionki, a „Obramowanie i cieniowanie” daje ramkę i tło akapitowi."),
  p("Komentarz: zaznacz tekst i Ctrl/⌘+Alt+M (albo Wstaw → „Komentarz”). Pogrubienie, kursywę i podkreślenie w treści komentarza robią te same przyciski B I U na pasku (i Ctrl/⌘+B, I, U); wklejony tekst zachowuje takie formatowanie. Komentowany tekst jest podświetlony; gdy kursor w nim stoi, karta pozwala odpowiedzieć, poprawić treść (ołówek przy komentarzu i przy każdej odpowiedzi), oznaczyć jako rozwiązany albo usunąć. Długi komentarz ma na dole „Więcej ↓”, a karta rośnie razem z przybliżeniem dokumentu. Wszystkie komentarze są też w panelu Recenzja."),
  p("Karta „Układ” (jak w Wordzie): marginesy (Normalne 2,5 cm, Wąskie, Umiarkowane, Szerokie albo własne w cm), orientacja pionowa/pozioma i rozmiar papieru (A4, A5, Letter…), kolumny, podziały oraz wyrównanie strony w pionie (np. strona tytułowa na środku). Zmiany widać na kartkach w Widoku desktopowym i w Podglądzie wydruku. Marginesy i układ strony otworzysz też z menu ⋯ i pod przyciskiem „Marginesy” w Podglądzie wydruku. W Widoku desktopowym strony mają dolny i górny margines oraz przerwę między kartkami — dwuklik w przerwę ukrywa biały obszar (sama kreska), opcja też w panelu Widok."),
  p("Układ → „Obramowanie strony…” rysuje wokół kartki ramkę albo ramkę z cieniem: wybrane boki, styl i grubość linii, kolor i odstęp. Można ją dać na cały dokument, bieżącą sekcję, tylko pierwszą stronę albo wszystkie oprócz pierwszej. Ramkę widać w Widoku desktopowym i w Podglądzie wydruku; Widok mobilny nie pokazuje kartek."),
  p("Wstaw → „Nagłówek, stopka, numer strony…” (albo kliknięcie w nagłówek/stopkę w Edycji): tekst u góry i na dole każdej strony, numer strony („1”, „Strona 1”, „Strona 1 z 5”, „– 1 –”) i inna pierwsza strona, np. tytułowa bez numeru."),
  tip("zaznacz słowo w tym akapicie i naciśnij Ctrl/⌘+Alt+M; w okienku kliknij B na pasku i dopisz pogrubione słowo, potem „Dodaj komentarz”. Kliknij w podświetlony tekst — ołówkiem poprawisz treść, możesz też odpowiedzieć. Na koniec Układ → „Marginesy” → „Wąskie”: w Widoku desktopowym kartki od razu mają węższe marginesy (↶ cofa). Spróbuj też Układ → „Obramowanie strony…” → „Ramka” → „Zastosuj”."),

  h1("14. PDF → Word (.docx)"),
  p("Otwórz plik .pdf tak jak .docx (Otwórz, przeciągnięcie do okna, „Otwórz za pomocą”) — aplikacja zamieni go w edytowalny dokument Worda. Wszystko dzieje się na tym urządzeniu: plik nigdzie nie jest wysyłany, działa też bez internetu. Okienko pokazuje postęp strona po stronie; „Anuluj” przerywa w każdej chwili."),
  bullet("Zostają: akapity z wyrównaniem i wcięciami, nagłówki (trafiają do skrótów sekcji i Struktury), punktory, tabele z liniami i tłem komórek, obrazy, linki, spis treści z kropkami, numery stron w stopce, kolumny i układ kilku kart na stronie."),
  bullet("Czcionki z PDF są osadzane w pliku, gdy na komputerze może ich brakować — tekst zawija się jak w oryginale."),
  bullet("Wypełnione pola formularza PDF trafiają do tekstu z polskimi literami, nawet gdy PDF rysował je bez „Ł” czy „Ś”."),
  bullet("Pola formularza PDF (np. „Miejscowość”, „Teren nr”, lista klatek) stają się polami Worda: kliknij, wpisz, Tab przechodzi do następnego pola — także w Wordzie. Kropki zostają jak w PDF. Wyłączysz to w panelu Widok („Konwersja PDF: pola formularza jako pola Worda”) — wtedy wpisy są zwykłym tekstem."),
  bullet("Kropki (np. „Miejscowość: …………”) to w Wordzie jeden tabulator z kropkami — kursor nie wchodzi między nie. Kliknij w kropki: na ich końcu pojawi się uchwyt do przeciągnięcia i karta ◀ krótsze / dłuższe ▶ (Shift — o więcej). Kropki zaznaczasz jak tekst: przeciągnięciem razem z sąsiednimi słowami albo dwuklikiem w same kropki — wtedy Delete / Backspace je usuwa, a pisanie wstawia tekst w ich miejsce."),
  p("Skan (zdjęcie strony) — aplikacja zapyta, czy rozpoznać tekst (OCR). Rozpoznany druk staje się zwykłym tekstem, a skan zostaje pod spodem jako tło: kolory, pieczątki i podpisy widać jak w oryginale. Krzywy skan albo kartka włożona bokiem lub do góry nogami jest najpierw prostowana (w dokumencie też). Linie tabel ze skanu stają się prawdziwą tabelą Worda — komórki można edytować. Na tekst zamieniane są tylko słowa rozpoznane z dużą pewnością; pismo odręczne i nieczytelne fragmenty zostają na obrazie bez zmian (rozpoznawanie pisma odręcznego — do poprawy w przyszłości)."),
  p("Zdjęcie dokumentu (JPG, PNG, HEIC z iPhone'a — HEIC odczyta Safari): otwórz je jak zwykły plik, przeciągnij albo użyj polecenia „Zdjęcie dokumentu” z menu ⋯ (na telefonie i tablecie od razu otwiera aparat). Aplikacja znajdzie kartkę na zdjęciu, wyprostuje perspektywę, wybieli tło jak skaner i zapyta o rozpoznanie tekstu. Kilka zdjęć wybranych naraz to jeden dokument — każde zdjęcie jest kolejną stroną."),
  p("Słowa rozpoznane z mniejszą pewnością są zaznaczone na żółto — porównaj je z oryginałem."),
  p("PDF, w którym tekst jest zapisany jako rysunek (same kształty liter — np. po „zamianie czcionek na krzywe”), też da się rozpoznać: aplikacja o to zapyta, a kształty liter zastąpi zwykłym tekstem."),
  p("Po konwersji dokument jest nowy i niezapisany — „Zapisz” zapyta o nazwę i miejsce pliku .docx. Sprawdź wynik, zwłaszcza po OCR."),
  tip("zapisz dowolną stronę WWW jako PDF (Drukuj → Zapisz jako PDF) i otwórz ją tutaj — zobaczysz, jak wygląda po zamianie na Worda."),

  h1("15. Kropki i pola tekstowe — karta do wypełnienia"),
  p("Tak wygląda karta po zamianie PDF na Worda: etykiety z kropkami do wpisania i dopisek w polu tekstowym obok. Możesz ją też zrobić sam — tabulator z kropkami ustawisz w Wordzie, a pole tekstowe wstawisz przez Wstaw → „Pole tekstowe”."),
  p(["Miejscowość:", tabRun, textbox(2, "ok. 34 m od drogi", 11.5, 4.6, 0.9)], null, '<w:tabs><w:tab w:val="left" w:leader="dot" w:pos="6000"/></w:tabs>'),
  dots("Teren nr:", 4800),
  dots("Data wydania:", 6000),
  tip("przełącz na Edycja i kliknij w kropki przy „Teren nr:” — na ich końcu pojawi się uchwyt. Przeciągnij go z wciśniętym ⌘ (Mac) albo Ctrl: koniec kropek przyciągnie się do końca kropek w wierszu obok, a różowa linia pokaże, do czego. Bez klawisza przesuwasz swobodnie, a karta ◀ ▶ skraca i wydłuża kropki krokami."),
  p("Wpisz coś za „Miejscowość:” przed kropkami — kropki same się skracają, a koniec wiersza zostaje na miejscu. Dwuklik w kropki zaznacza je jak słowo: Delete je usuwa, pisanie wstawia tekst w ich miejsce."),
  tip("kliknij pole „ok. 34 m od drogi” — przeciągnij je w inne miejsce: przyciąga się do linii bazowej wiersza obok, brzegów tekstu i marginesów (Alt wyłącza). Drugie kliknięcie albo Enter to pisanie w polu, Esc kończy, a karta pod polem zmienia czcionkę, ramkę i tło."),

  h1("16. Malarz formatów, śledzenie zmian i wersje"),
  p(["Malarz formatów (pędzel na karcie Narzędzia główne) przenosi wygląd tekstu jak w Wordzie. W tym zdaniu ", { t: "ten fragment ma format", b: true, color: "C0392B" }, ", a ten jest zwykły i czeka na pędzel."]),
  tip("postaw kursor w czerwonym fragmencie, kliknij pędzel, a potem zaznacz „ten jest zwykły” — dostanie pogrubienie i kolor. Dwuklik w pędzel zostawia go włączonego dla kolejnych fragmentów (Esc kończy); Ctrl/⌘+Shift+C kopiuje format, a Ctrl/⌘+Shift+V wkleja go na zaznaczenie."),
  p("„Śledź zmiany” w panelu Recenzja (to samo co tryb „Sugerowanie”) działa jak w Wordzie: aplikacja zapyta raz o Twoje imię, a każda zmiana zostaje zapisana jako poprawka z podpisem — dopisany tekst podkreślony, usunięty przekreślony, pasek przy akapicie. W Wordzie zobaczysz te same poprawki do przyjęcia albo odrzucenia."),
  tip("w panelu Recenzja zaznacz „Śledź zmiany”, popraw w tym akapicie jedno słowo i zobacz poprawkę na liście. Potem wyłącz śledzenie i rozstrzygnij poprawkę ✓ albo ✗."),
  p("Porównaj wersje (Recenzja → Porównaj wersje) zestawia otwarty dokument z drugim plikiem .docx i pokazuje, co dopisano, usunięto albo zmieniono. Porównanie dzieje się na tym urządzeniu i nie zmienia żadnego z plików."),
  tip("„Zapisz jako” zrób kopię przewodnika i zmień w niej kilka słów, a potem otwórz oryginał i w panelu Porównaj wersje wskaż kopię."),
  p(["Korespondencja seryjna (Korespondencja → „Seria z CSV/XLSX”) robi z jednego szablonu wiele dokumentów: tabela CSV albo XLSX, w której pierwszy wiersz to nazwy pól, a każdy kolejny to jeden dokument. Pola z rozdziału ", anchorLink("_Guide3", "3. Pola do uzupełnienia"), " pasują od razu — wystarczą kolumny data_podpisania, miasto, wynajmujacy, najemca i kwota."]),
  tip("przygotuj w Excelu (albo w Sheet Workbench) tabelę z dwoma wierszami danych, w panelu Pola do uzupełnienia kliknij „Wczytaj dane (CSV / XLSX)”, obejrzyj „Podgląd” wiersza i „Utwórz dokumenty (ZIP)” — dostaniesz dwa gotowe pliki .docx. Nazwy plików weźmiesz z wybranej kolumny."),

  h1("17. Asystent i słownik na urządzeniu"),
  p("Wszystko w tym rozdziale działa na tym urządzeniu — tekst nie wychodzi z przeglądarki. Asystenta AI (mały model językowy) pobierasz raz, za Twoją zgodą, i zostaje on na urządzeniu także po aktualizacji aplikacji; bez niego część funkcji działa na samym słowniku."),
  bullet("„Przepisz” (karta Asystent): nowa wersja akapitu, zaznaczenia albo kilku akapitów — prościej, krócej, uprzejmiej albo według własnego polecenia. Propozycję wstawisz jako poprawkę do przejrzenia w Recenzji albo od razu."),
  bullet("„Popraw błędy” w tym samym okienku działa bez asystenta: słownik poprawia polskie znaki i literówki w akapicie, zaznaczeniu albo w całym dokumencie, a nazw, kodu i pól do wypełnienia nie rusza."),
  bullet("Zapytaj dokument (panel „Asystent” po lewej): pytanie zwykłymi słowami, odpowiedź z tego dokumentu z numerem miejsca, z którego pochodzi — kliknięcie numeru przewija do fragmentu."),
  bullet("Szukaj po znaczeniu (ten sam panel; wymaga przeglądarki z WebGPU): znajduje sens, nie same litery — „wypowiedzenie” znajdzie też „rozwiązanie umowy”."),
  bullet("Ortografia (panel Korekta): słowa spoza słownika z podpowiedziami; „Do słownika” zapamiętuje słowo tylko na tym urządzeniu."),
  bullet("Autokorekta podczas pisania (Narzędzia główne → „Narzędzia edycji”), jak w Wordzie: juz → już, -- → –, 1/2 → ½, wielka litera na początku zdania, cudzysłowy drukarskie i listy z „1. ” albo „* ” na początku akapitu. Ctrl/⌘+Z zaraz po poprawce cofa samą poprawkę."),
  tip("w panelu Zapytaj dokument wpisz „Do którego dnia najemca płaci czynsz?” — odpowiedź wskaże zdanie z rozdziału 2. Potem w trybie Edycja dopisz na końcu tego akapitu „juz” i spację — autokorekta zamieni je na „już”."),
];

const tocBlock = [
  `<w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr>${run("Spis treści")}</w:p>`,
  ...chapters.map((_, i) => tocEntry(i + 1)),
  tip("kliknij rozdział, żeby do niego przejść — „↩ Wróć” (Alt+←) wraca tutaj."),
].join("\n");
const bodyXml = body.map((x) => (x === "@@TOC@@" ? tocBlock : x));

const DOCUMENT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document ${NS}><w:body>${bodyXml.join("\n")}
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>
</w:body></w:document>`;

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles ${NS}>
  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="22"/><w:lang w:val="pl-PL"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="200"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3B63"/><w:sz w:val="44"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="320" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1F5FBF"/><w:sz w:val="30"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="Tip"><w:name w:val="Wskazówka"/><w:basedOn w:val="Normal"/><w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="1F5FBF"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="EEF3FB"/><w:spacing w:before="60" w:after="180"/><w:ind w:left="240"/></w:pPr><w:rPr><w:color w:val="33415C"/><w:sz w:val="20"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="60"/><w:ind w:left="720"/></w:pPr></w:style>
  <w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>
    <w:top w:val="single" w:sz="4" w:color="B8C4D6"/><w:left w:val="single" w:sz="4" w:color="B8C4D6"/><w:bottom w:val="single" w:sz="4" w:color="B8C4D6"/><w:right w:val="single" w:sz="4" w:color="B8C4D6"/><w:insideH w:val="single" w:sz="4" w:color="B8C4D6"/><w:insideV w:val="single" w:sz="4" w:color="B8C4D6"/>
  </w:tblBorders><w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="240" w:after="80"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3B63"/><w:sz w:val="24"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="20"/><w:ind w:left="240"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="200"/></w:pPr><w:rPr><w:i/><w:color w:val="44546A"/><w:sz w:val="18"/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="1F5FBF"/><w:u w:val="single"/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/><w:rPr><w:color w:val="808080"/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>
</w:styles>`;

const NUMBERING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${NS}>
  <w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="–"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`;

const COMMENTS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments ${NS}>
  <w:comment w:id="10" w:author="Anna Recenzentka" w:initials="AR" w:date="2026-09-20T10:05:00Z"><w:p w14:paraId="0000000A"><w:r><w:t>Czy 5% nie jest za wysokie? Proponuję 3%.</w:t></w:r></w:p></w:comment>
</w:comments>`;

const FOOTNOTES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes ${NS}>
  <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
  <w:footnote w:id="1"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> To jest przykładowy przypis dolny.</w:t></w:r></w:p></w:footnote>
</w:footnotes>`;

const CORE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Przewodnik po Documents Workbench</dc:title>
  <dc:creator>Jan Przykładowy</dc:creator>
  <cp:lastModifiedBy>Anna Recenzentka</cp:lastModifiedBy>
  <cp:keywords>przewodnik, przykład</cp:keywords>
  <dcterms:created xsi:type="dcterms:W3CDTF">2026-09-20T09:00:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2026-09-20T10:05:00Z</dcterms:modified>
</cp:coreProperties>`;

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
  <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`;
const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`;
const DOC_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>`;

const zip = new JSZip();
zip.file("[Content_Types].xml", CONTENT_TYPES);
zip.file("_rels/.rels", RELS);
zip.file("word/_rels/document.xml.rels", DOC_RELS);
zip.file("word/document.xml", DOCUMENT);
zip.file("word/styles.xml", STYLES);
zip.file("word/numbering.xml", NUMBERING);
zip.file("word/comments.xml", COMMENTS);
zip.file("word/footnotes.xml", FOOTNOTES);
zip.file("docProps/core.xml", CORE);
zip.file("word/media/image1.png", fs.readFileSync(path.join(__dirname, "..", "assets", "images", "icon-192.png")));
fs.writeFileSync(OUT, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
console.log(`✅ ${path.relative(process.cwd(), OUT)}`);
