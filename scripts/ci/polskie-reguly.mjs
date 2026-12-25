// @ts-check
// Reguły „przecinek przed spójnikiem” i „we / ze”: co mają poprawić, czego nie wolno ruszyć i ile zgłaszają
// w naturalnych zdaniach oraz we wszystkich przykładowych plikach. Bez przeglądarki.
import { readFileSync, readdirSync } from "node:fs";
import { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";
import vm from "node:vm";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const JSZip = createRequire(import.meta.url)("../../lib/jszip.min.js");
const box = vm.createContext({});
vm.runInContext(readFileSync(path.join(ROOT, "app/grammar-style.js"), "utf8"), box);
const NEW = ["comma-pl", "we-ze-pl"];
/** @type {(text: string) => { start: number, end: number, before: string, after: string, ruleId: string, fixedParagraph: string }[]} */
const scan = (text) => vm.runInContext(`(t) => scanParagraph(t, "pl", { rules: ${JSON.stringify(NEW)} })`, box)(text);
/** @type {(text: string) => string} */
const fix = (text) => vm.runInContext(`(t) => fixParagraphWithRules(t, getEnabledGrammarRules({ lang: "pl", rules: ${JSON.stringify(NEW)} }))`, box)(text);
let failed = 0;
const check = (/** @type {string} */ name, /** @type {boolean} */ ok, info = "") => { if (!ok) { failed++; console.log(`FAIL ${name} ${info}`); } };

const WRONG = [
  ["Uważam że umowa jest ważna.", "Uważam, że umowa jest ważna."],
  ["Mam nadzieję że się zgodzisz.", "Mam nadzieję, że się zgodzisz."],
  ["To że zapłacił, nie ma znaczenia.", "To, że zapłacił, nie ma znaczenia."],
  ["Dzięki temu że przyszedł, zdążyliśmy.", "Dzięki temu, że przyszedł, zdążyliśmy."],
  ["Oświadczam iż zapoznałem się z treścią.", "Oświadczam, iż zapoznałem się z treścią."],
  ["Nie przyjdę ponieważ jestem chory.", "Nie przyjdę, ponieważ jestem chory."],
  ["Termin minął gdyż nikt nie odpisał.", "Termin minął, gdyż nikt nie odpisał."],
  ["Proszę o kontakt aby ustalić termin.", "Proszę o kontakt, aby ustalić termin."],
  ["Zrobił to po to żeby pomóc.", "Zrobił to po to, żeby pomóc."],
  ["Napisz to tak aby każdy zrozumiał.", "Napisz to tak, aby każdy zrozumiał."],
  ["Zadzwoń jeśli będziesz wolny.", "Zadzwoń, jeśli będziesz wolny."],
  ["Umowa wygasa jeżeli strona nie zapłaci.", "Umowa wygasa, jeżeli strona nie zapłaci."],
  ["Poszedł chociaż nie chciał.", "Poszedł, chociaż nie chciał."],
  ["Kupił dom choć był drogi.", "Kupił dom, choć był drogi."],
  ["Napisz to, a jeśli wiesz że nie zdążysz, zadzwoń.", "Napisz to, a jeśli wiesz, że nie zdążysz, zadzwoń."],
  ["Twierdzi, że klient który zapłacił, dostał rabat.", "Twierdzi, że klient, który zapłacił, dostał rabat."],
  ["Padało. Człowiek który stał obok, miał parasol.", "Padało. Człowiek, który stał obok, miał parasol."],
  ["To jest człowiek który mi pomógł.", "To jest człowiek, który mi pomógł."],
  ["Osoba która podpisała umowę odpowiada za szkody.", "Osoba, która podpisała umowę odpowiada za szkody."],
  ["Dokumenty które wysłałem są ważne.", "Dokumenty, które wysłałem są ważne."],
  ["Rozmawiałem z klientem którego znasz.", "Rozmawiałem z klientem, którego znasz."],
  ["Klient\u00A0który zapłacił.", "Klient,\u00A0który zapłacił."],
  ["Sądzę że wie że to błąd.", "Sądzę, że wie, że to błąd."],
  ["Spotkamy się w wtorek.", "Spotkamy się we wtorek."],
  ["W wrześniu zaczyna się szkoła.", "We wrześniu zaczyna się szkoła."],
  ["Mieszkam w Wrocławiu.", "Mieszkam we Wrocławiu."],
  ["Byli w Francji i w Włoszech.", "Byli we Francji i we Włoszech."],
  ["Umowa w własnym imieniu.", "Umowa we własnym imieniu."],
  ["Wrócił z szkoły.", "Wrócił ze szkoły."],
  ["Rozmowa z wspólnikiem.", "Rozmowa ze wspólnikiem."],
  ["Zrezygnował z względu na zdrowie.", "Zrezygnował ze względu na zdrowie."],
  ["Chodź z mną.", "Chodź ze mną."],
  ["Pociąg z Szczecina.", "Pociąg ze Szczecina."],
  ["Korzystam z źródła.", "Korzystam ze źródła."],
  ["Z spółki odszedł wspólnik.", "Ze spółki odszedł wspólnik."],
];
for (const [a, b] of WRONG) check("poprawka", fix(a) === b, `„${a}” → „${fix(a)}”, miało być „${b}”`);
for (const [, b] of WRONG) check("po poprawce cisza", !scan(b).length, `„${b}” ${JSON.stringify(scan(b).map((h) => h.before))}`);

// Poprawne zdania: każde zgłoszenie to fałszywy alarm
const RIGHT = `Że przyjdzie, wiedzieli wszyscy.
Mimo że padało, wyszliśmy.
Pomimo że zapłacił, dostał wezwanie.
Nie przyjdę, chyba że zadzwonisz.
Zrobił to dlatego że musiał.
Było ciemno, tak że nic nie widziałem.
Zgoda, tylko że nie dziś.
Wszystko się zgadza, tyle że brakuje podpisu.
Przyjmuję warunki, z tym że termin jest dłuższy.
Jako że nikt nie odpowiedział, sprawę zamknięto.
Zwłaszcza że termin już minął.
Powiedział, że jest gotowy i że poczeka.
Twierdzi, że zapłacił, a że nie ma potwierdzenia, sprawdzimy.
Wiem, że jeśli zapłacę, umowa zostanie zawarta.
Ważne jest nie to, co mówi, ale że w ogóle mówi.
Nie że się boję, ale wolę poczekać.
Jeśli chcesz, przyjdź.
Nawet jeśli odmówi, spróbujemy.
Zadzwoń tylko jeśli musisz.
A jeżeli nie zapłaci, wypowiemy umowę.
Umowa trwa rok, a jeżeli strony nie postanowią inaczej, przedłuża się.
Ponieważ nie zapłacił, umowę rozwiązano.
Nie odpisał, a ponieważ termin minął, sprawę zamknięto.
Zrobię to, ale żeby było jasne: ostatni raz.
Nie żeby mi zależało.
Czy aby na pewno zamknąłeś drzwi?
Czy to aby nie pomyłka?
Zjedz choć trochę zupy.
Daj mi chociaż minutę.
Mógłby chociaż zadzwonić.
Zostań choć na chwilę.
Dom, w którym mieszkam, jest stary.
Umowa, na podstawie której działamy, wygasła.
Narzędzie, za pomocą którego to zrobiono, zaginęło.
Projekt, w ramach którego powstał raport, trwa.
Okres, w trakcie którego można odstąpić, wynosi 14 dni.
Sprawa, w wyniku której zapadł wyrok, jest zamknięta.
Osoby, z których danych korzystamy, wyraziły zgodę.
Mało który klient czyta regulamin.
Rzadko która firma odpisuje od razu.
Weź byle który.
Nie wiadomo który to raz.
Firma, siedziba której mieści się w Łodzi, upadła.
Ludzie, na zdanie których się powołuje, milczą.
Klient, dla którego i z którym pracujemy, zapłacił.
Który to już raz?
To jest dokument (który znasz) z marca.
To jest dokument – który znasz – z marca.
Cel: żeby zdążyć.
Pytanie brzmi: który z nich?
Nie wiem, który z nich to napisał.
Stanął w progu i w milczeniu czekał.
Pracuję w Warszawie i w Krakowie.
W wyniku kontroli wykryto błędy.
W wielu miejscach brakuje podpisu.
Zapisz to w Wordzie i w Windows.
Strona jest w www i w wersji papierowej.
Umowa z siedzibą w Łodzi.
Rozmowa z szefem i z zarządem.
Kawa z cukrem i z mlekiem.
Wyjazd z samego rana z siostrą.
Kubek z zieloną herbatą.
Korzystam z rzeczy z drewna.
Przesyłka z Chin i z Czech.
Wysłano z SMS i z ZUS.
Wracam z Schengen przez Berlin.
Zakupy z shopem internetowym.
Wykres x, y i z są tu ważne.
Witamina Z wspomaga odporność.
Moc 100 W wystarczy.
Spotkanie we wtorek we Wrocławiu.
Wrócił ze szkoły ze mną.
Ze względu na pogodę zostajemy.
Strony oświadczają, że znają treść umowy oraz że ją akceptują.
Wykonawca odpowiada za szkody, chyba że szkoda powstała z winy zamawiającego.
Zamawiający zapłaci w terminie 14 dni, z zastrzeżeniem § 5.
Podejrzewam, że właśnie dlatego że milczał, nikt nie zareagował.
Dobrze, jeśli się uda, a jeszcze lepiej, jeśli wszyscy przyjdą.
Przyszli wszyscy, także ci, których nie zaproszono.
Zależy mu na tym, aby i żeby nikt nie ucierpiał.
Umowa, której treść znasz, obowiązuje.
Proszę o odpowiedź do piątku lub, jeśli to niemożliwe, do poniedziałku.
Napisał list, w którym prosi o pomoc.
Im dłużej czekamy, tym gorzej.
Szczególnie jeśli pada deszcz, jedź wolniej.
To właśnie że milczał, było najgorsze.
Dostawa nastąpi w środę albo w czwartek.
Spotkał się z wszystkimi i ze wszystkimi rozmawiał.
Cieszę się, tym bardziej że zdążyłeś.
Sprawa jest pilna, tym bardziej iż termin mija jutro.
Zgadzam się, pod warunkiem że zapłacisz z góry.
Przyjmuję ofertę, z zastrzeżeniem że cena się nie zmieni.
Podał, że wyjeżdża, a ponadto że sprzedaje dom.
Dodał, że zapłacił, a dodatkowo że ma potwierdzenie.
Chodzi o jedno, a mianowicie że nikt nie odpisał.
Napisz to jasno, tak aby każdy zrozumiał.
Ustaw stół pod oknem, tak żeby było jaśniej.
Tak aby nikt nie słyszał, szepnął jej do ucha.
Nie dość że się spóźnił, to jeszcze zapomniał dokumentów.
Mało że nie zapłacił, to jeszcze ma pretensje.
Umowa trwa rok, przy czym jeśli strony milczą, przedłuża się.
Opłata wynosi 100 zł, przy czym jeżeli termin minie, rośnie.
Wniosek składa się osobiście, przy czym aby go złożyć, trzeba mieć dowód.
Prace trwają, przy czym żeby je skończyć, potrzeba tygodnia.
Lokal jest wolny, przy czym ponieważ trwa remont, wejście jest z podwórza.
Zwrot jest możliwy, przy czym gdyż to słowo jest książkowe, lepiej go unikać.
Był tak zmęczony, prawie że zasnął.
Potknął się, omal że nie upadł.
Dokument, w oparciu o treść którego wydano decyzję, zaginął.
Umowa, na podstawie i w granicach której działamy, wygasła.
Twierdzi, że umowa, na podstawie i w granicach której działamy, wygasła.
Osoba (w tym spadkobierca, prawa i obowiązki której przeszły na dzieci) musi podpisać.
Obojętnie który termin wybierzesz, pasuje.
Wszystko jedno który z nich przyjdzie.
Postaraj się choć nie spóźnić.
Mógłby choć nie przerywać.
Warto chociaż jeszcze raz sprawdzić.
Daj mi choć jeszcze minutę.
Zrobił chociaż jeszcze jedno zdjęcie.
Kupił choć już dwa bilety.
Prosił, żebym chociaż nie krzyczał.
Niech chociaż jest cicho.
Ona chociaż wie, czego chce.
Mój brat chociaż jest uczciwy.
Weź chociaż może dwa.
Jesteś aby pewien?
Masz aby klucze przy sobie?
Zapomniał, że miał aby sprawdzić drzwi?
Umowa wygasa zwykle jeśli nikt jej nie przedłuży.
Oś z stanowi pionowy kierunek układu.
Punkt o współrzędnej z wskazuje wysokość.
Zmienna z spełnia ten warunek.
Napisz do mnie w WhatsApp.
Najemca zwróci lokal w stanie niepogorszonym.`.split("\n");
const alarms = RIGHT.flatMap((s) => scan(s).map((h) => `„${h.before}” → „${h.after}” w: ${s}`));
check(`${RIGHT.length} poprawnych zdań`, !alarms.length, `\n  ${alarms.join("\n  ")}`);

// pojedyncza poprawka i „popraw wszystko” dają to samo
const two = "Wiem że był w wtorek.";
check("pojedyncza poprawka", scan(two)[0]?.fixedParagraph === "Wiem, że był w wtorek.", JSON.stringify(scan(two)));

for (const name of readdirSync(path.join(ROOT, "docs/samples")).filter((n) => n.endsWith(".docx"))) {
  const zip = await JSZip.loadAsync(readFileSync(path.join(ROOT, "docs/samples", name)));
  const xml = await zip.file("word/document.xml").async("string");
  const paras = (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) || []).map((/** @type {string} */ p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(""));
  const hits = paras.flatMap((/** @type {string} */ p) => scan(p).map((h) => `„${h.before}” → „${h.after}” w: ${p.slice(Math.max(0, h.start - 40), h.end + 30)}`));
  check(`przykład ${name}: zero zgłoszeń`, !hits.length, `\n  ${hits.join("\n  ")}`);
}
console.log(failed ? `polskie reguły: ${failed} błędów` : `OK polskie reguły: ${WRONG.length} poprawek, ${RIGHT.length} poprawnych zdań i wszystkie przykłady bez fałszywych alarmów`);
process.exit(failed ? 1 : 0);
