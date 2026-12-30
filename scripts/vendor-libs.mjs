#!/usr/bin/env node
/** Bundle docx-preview for browser (global docx.renderAsync). */
import esbuild from "esbuild";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, "..");
const OUT = path.join(ROOT, "lib", "docx-preview.bundle.js");
const ENTRY = path.join(ROOT, "node_modules", "docx-preview", "dist", "docx-preview.js");

async function main() {
  if (!fs.existsSync(ENTRY)) {
    console.warn("⚠️  docx-preview not installed — run npm install first");
    return;
  }
  await esbuild.build({
    entryPoints: [ENTRY],
    outfile: OUT,
    bundle: true,
    format: "iife",
    globalName: "docx",
    minify: true,
    legalComments: "none",
    target: "es2020",
  });
  patchBundle();
  const kb = (fs.statSync(OUT).size / 1024).toFixed(1);
  console.log(`✅  lib/docx-preview.bundle.js (${kb} KB)`);
}

// Łatki na zbudowanej bibliotece (nazwy po minifikacji się zmieniają — szukamy wzorcem).
// 1) „Od nowej strony” (w:pageBreakBefore) docx-preview bierze tylko ze STYLU akapitu;
//    bezpośrednie ustawienie akapitu (Ctrl+Enter w Documents Workbench, Word „Podział
//    wiersza i strony → Podział strony przed”) nie łamało strony w podglądzie.
function patchBundle() {
  let src = fs.readFileSync(OUT, "utf8");
  const re = /(\w+)\.type==(\w+)\.Paragraph&&this\.findStyle\(\1\.styleName\)\?\.paragraphProps\?\.pageBreakBefore/;
  if (!re.test(src)) throw new Error("łatka pageBreakBefore: wzorzec nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(re, (_, p, T) => `${p}.type==${T}.Paragraph&&(${p}.pageBreakBefore||this.findStyle(${p}.styleName)?.paragraphProps?.pageBreakBefore)`);
  console.log("  ✅  łatka: pageBreakBefore akapitu");

  // 2) Obraz „pływający” (wp:anchor, wrapNone) położony względem STRONY: docx-preview stawiał go
  //    względem akapitu, w którym siedzi kotwica, i ignorował „za tekstem”. PDF → DOCX kotwiczy
  //    mapki/skany/warstwę grafiki do strony — bez tej łatki lądowały w złym miejscu.
  const reBehind = /(\w+)\.boolAttr\((\w+),"behindDoc"\);let (\w+)=\{relative:"page",align:"left",offset:"0"\},(\w+)=\{relative:"page",align:"top",offset:"0"\};/;
  const mB = src.match(reBehind);
  if (!mB) throw new Error("łatka anchor: wzorzec behindDoc nie pasuje (nowa wersja docx-preview?)");
  const [, P, NODE, PX, PY] = mB;
  src = src.replace(reBehind, `var __dwbBehind=${P}.boolAttr(${NODE},"behindDoc");let ${PX}={relative:"page",align:"left",offset:"0"},${PY}={relative:"page",align:"top",offset:"0"};`);
  const reWrap = /(\w+)=="wrapNone"\?\((\w+)\.cssStyle\.display="block",\2\.cssStyle\.position="relative",/;
  if (!reWrap.test(src)) throw new Error("łatka anchor: wzorzec wrapNone nie pasuje");
  src = src.replace(reWrap, (_, O, E) => `${O}=="wrapNone"?(${E}.cssStyle.display="block",${E}.cssStyle.position=(${PX}.relative=="page"&&${PY}.relative=="page"?"absolute":"relative"),${PX}.relative=="page"&&${PY}.relative=="page"&&(${E}.cssStyle["z-index"]=__dwbBehind?"-1":"1",${E}.cssStyle["pointer-events"]="none"),`);
  console.log("  ✅  łatka: obraz zakotwiczony do strony (absolute, za tekstem)");

  // 3) Tabulatory: docx-preview rysuje każdy jako stałą spację (&emsp;), a rozkład wg pozycji
  //    tabulatorów ma tylko w trybie „experimental” (po 500 ms, na współrzędnych ekranu — psuje
  //    się przy powiększeniu). Zostawiamy na znaczniku pozycje z akapitu; rozkład robi
  //    app/docx-render-fixes.js (layoutTabStops) od razu po renderze.
  const reTab = /renderTab\((\w+)\)\{var (\w+)=this\.createElement\("span"\);if\(\2\.innerHTML="&emsp;",this\.options\.experimental\)\{\2\.className=this\.tabStopClass\(\);var (\w+)=([\w$]+)\(\1,([\w$]+)\.Paragraph\)\?\.tabs;/;
  if (!reTab.test(src)) throw new Error("łatka tabulatorów: wzorzec renderTab nie pasuje (nowa wersja docx-preview?)");
  // (16, 2026-10-09) Pozycje = tabulatory STYLU akapitu (z dziedziczeniem po basedOn — docx-preview
  // scala paragraphProps) połączone z tabulatorami akapitu; w:tab w:val="clear" w akapicie usuwa
  // pozycję ze stylu (jak Word). Dawniej tylko akapitu: renderParagraph dopisywał tabulatory stylu
  // PO narysowaniu treści, więc tabulator ich nie widział — „Nagłówek”/„Stopka” (środek 4536 tw,
  // prawy 9072 tw), spisy, formularze dostawały domyślny krok 1,25 cm („A-RAVI-PROJEKT”: numer
  // umowy przy lewym marginesie zamiast na środku).
  src = src.replace(reTab, (m, T, E, R, F, D) => `renderTab(${T}){var ${E}=this.createElement("span");${E}.className="docx-tab";try{var __dwbP=${F}(${T},${D}.Paragraph),__dwbMap=new Map;for(let __s of (__dwbP&&this.findStyle(__dwbP.styleName)?.paragraphProps?.tabs)||[])__s.style!="clear"&&__dwbMap.set(Math.round(parseFloat(__s.position)*2),__s);for(let __s of __dwbP?.tabs||[]){let __k=Math.round(parseFloat(__s.position)*2);__s.style=="clear"?__dwbMap.delete(__k):__dwbMap.set(__k,__s)}var __dwbStops=[...__dwbMap.values()].sort((a,b)=>parseFloat(a.position)-parseFloat(b.position));__dwbStops&&__dwbStops.length&&(${E}.dataset.stops=JSON.stringify(__dwbStops.map(s=>[parseFloat(s.position),s.leader||"none",s.style||"left"])));this.defaultTabSize&&(${E}.dataset.dt=parseFloat(this.defaultTabSize))}catch(__e){}if(${E}.innerHTML="&emsp;",this.options.experimental){${E}.className+=" "+this.tabStopClass();var ${R}=${F}(${T},${D}.Paragraph)?.tabs;`);
  console.log("  ✅  łatka: tabulatory z pozycjami (dane dla layoutTabStops)");

  // 4) Odstępy między znakami w przebiegu (w:rPr/w:spacing — Word „Czcionka → Zaawansowane →
  //    Odstępy: zagęszczone/rozstrzelone”): docx-preview czytał spacing tylko z akapitu.
  //    PDF → DOCX zagęszcza tak tekst, gdy krój z PDF zastępuje Arial/Times (szerszy).
  const reSp = /case"spacing":(\w+)\.localName=="pPr"&&this\.parseSpacing\((\w+),(\w+)\);break;/;
  const mSp = src.match(reSp);
  if (!mSp) throw new Error("łatka spacing przebiegu: wzorzec nie pasuje (nowa wersja docx-preview?)");
  const XML = (src.slice(Math.max(0, mSp.index - 4000), mSp.index).match(/(\w+)\.lengthAttr\(\w+,"val",\w+\.FontSize\)/) || [])[1];
  if (!XML) throw new Error("łatka spacing przebiegu: brak lengthAttr w pobliżu");
  src = src.replace(reSp, (_, T, K, E) => `case"spacing":${T}.localName=="pPr"?this.parseSpacing(${K},${E}):${T}.localName=="rPr"&&(${E}["letter-spacing"]=${XML}.lengthAttr(${K},"val"));break;`);
  console.log("  ✅  łatka: odstępy między znakami w przebiegu (letter-spacing)");

  // 5) Przypisy: docx-preview numerował od 1 na KAŻDEJ stronie podglądu (Word — ciągle przez
  //    dokument) i nie zostawiał śladu, który przypis wskazuje odnośnik. Numer ciągły + na
  //    odnośniku i pozycji listy „footnote:ID” / „endnote:ID” — app/doc-notes.js robi z tego
  //    dymek z treścią, skok do przypisu, edycję tekstu przypisu i format numeru z ustawień.
  for (const kind of ["Footnote", "Endnote"]) {
    const reRef = new RegExp(`render${kind}Reference\\((\\w+)\\)\\{var (\\w+)=this\\.createElement\\("sup"\\);return this\\.current${kind}Ids\\.push\\(\\1\\.id\\),\\2\\.textContent=\`\\$\\{this\\.current${kind}Ids\\.length\\}\``);
    if (!reRef.test(src)) throw new Error(`łatka przypisów: wzorzec render${kind}Reference nie pasuje (nowa wersja docx-preview?)`);
    const low = kind.toLowerCase();
    src = src.replace(reRef, (_, el, sup) => `render${kind}Reference(${el}){var ${sup}=this.createElement("sup");return this.current${kind}Ids.push(${el}.id),this.__dwb${kind}N=(this.__dwb${kind}N||0)+1,${sup}.dataset.dwbNote="${low}:"+${el}.id,${sup}.dataset.dwbNoteNum=this.__dwb${kind}N,${sup}.textContent=\`\${this.__dwb${kind}N}\``);
  }
  const reNotes = /renderNotes\((\w+),(\w+),(\w+)\)\{var (\w+)=\1\.map\((\w+)=>\2\[\5\]\)\.filter\(\5=>\5\);if\(\4\.length>0\)\{var (\w+)=this\.createElement\("ol",null,this\.renderElements\(\4\)\);\3\.appendChild\(\6\)\}/;
  if (!reNotes.test(src)) throw new Error("łatka przypisów: wzorzec renderNotes nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reNotes, (_, ids, map, into, notes, x, ol) => `renderNotes(${ids},${map},${into}){var ${notes}=${ids}.map(${x}=>${map}[${x}]).filter(${x}=>${x});if(${notes}.length>0){var ${ol}=this.createElement("ol",null,this.renderElements(${notes}));var __k=${map}===this.footnoteMap?"footnote":"endnote";${ol}.className="dwb-notes dwb-notes-"+__k;${notes}.forEach((__n,__i)=>{var __li=${ol}.children[__i];__li&&(__li.dataset.dwbNote=__k+":"+__n.id)});${into}.appendChild(${ol})}`);
  console.log("  ✅  łatka: przypisy — numeracja ciągła, odnośnik i pozycja listy z id przypisu");

  // 6) Podział strony W ŚRODKU akapitu (tekst za <w:br w:type="page"/>): docx-preview dzieli
  //    akapit na dwa <p>. Dawniej akapity podglądu rozjeżdżały się od tego miejsca z plikiem
  //    (edycja dalszych trafiała w złe akapity albo przepadała). Druga połówka dostaje
  //    data-dwb-cont — collectPreviewParagraphElements ją pomija, cały akapit tylko do odczytu.
  const reSplit = /var (\w+)=(\w+)\.children,(\w+)=\{\.\.\.\2,children:\1\.slice\((\w+)\)\};/;
  if (!reSplit.test(src)) throw new Error("łatka podziału akapitu: wzorzec splitBySection nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reSplit, (_, kids, p, np, idx) => `var ${kids}=${p}.children,${np}={...${p},children:${kids}.slice(${idx}),__dwbCont:!0};`);
  const reRenderP = /renderParagraph\((\w+)\)\{var (\w+)=this\.renderContainer\(\1,"p"\);/;
  if (!reRenderP.test(src)) throw new Error("łatka podziału akapitu: wzorzec renderParagraph nie pasuje");
  src = src.replace(reRenderP, (_, el, p) => `renderParagraph(${el}){var ${p}=this.renderContainer(${el},"p");${el}.__dwbCont&&(${p}.dataset.dwbCont="1");`);
  console.log("  ✅  łatka: druga połówka akapitu podzielonego podziałem strony oznaczona");

  // 7) Wcięcie tabeli (w:tblInd w:w="…" w:type="dxa"): docx-preview czytał je jak wcięcie akapitu
  //    (atrybuty left/start) — tabela zawsze stała przy marginesie. W Wordzie (tryb 2013+) to
  //    odległość krawędzi tabeli od marginesu, także ujemna (tabela wysunięta w lewo).
  //    --dwb-tblind: wcięcie PODANE (wprost albo w stylu) — w trybie zgodności < 15 Word liczy je do
  //    tekstu komórki, nie do krawędzi (applyLegacyTableIndent, wyrocznia probe-table-indent.js).
  const reTblInd = /case"ind":case"tblInd":this\.parseIndentation\((\w+),(\w+)\);break;/;
  if (!reTblInd.test(src)) throw new Error("łatka tblInd: wzorzec nie pasuje (nowa wersja docx-preview?)");
  const mParser = src.match(/parseIndentation\(\w+,\w+\)\{var \w+=(\w+)\.lengthAttr\(/);
  if (!mParser) throw new Error("łatka tblInd: brak globalXmlParser w parseIndentation");
  const XP = mParser[1];
  src = src.replace(reTblInd, (_, el, st) => `case"ind":this.parseIndentation(${el},${st});break;case"tblInd":{${st}["--dwb-tblind"]="1";var __ty=${XP}.attr(${el},"type");if(!__ty||__ty==="dxa"){var __w=${XP}.lengthAttr(${el},"w");__w&&(${st}["margin-inline-start"]=__w)}}break;`);
  console.log("  ✅  łatka: wcięcie tabeli (w:tblInd)");

  // 8) Wyrównanie strony w pionie (sectPr w:vAlign: top / center / both / bottom — Word:
  //    Ustawienia strony → Układ). docx-preview go nie czytał; strona dostaje data-dwb-v-align,
  //    resztę robi CSS (styles/app.css).
  const reTitlePg = /case"titlePg":(\w+)\.titlePage=(\w+)\.boolAttr\((\w+),"val",!0\);break;/;
  if (!reTitlePg.test(src)) throw new Error("łatka vAlign strony: wzorzec titlePg nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reTitlePg, (m, sec, xml, el) => `${m}case"vAlign":${sec}.vAlign=${xml}.attr(${el},"val");break;`);
  const rePage = /createPageElement\((\w+),(\w+)\)\{var (\w+)=this\.createElement\("section",\{className:\1\}\);/;
  if (!rePage.test(src)) throw new Error("łatka vAlign strony: wzorzec createPageElement nie pasuje");
  src = src.replace(rePage, (m, cls, props, el) => `${m}${props}&&${props}.vAlign&&${props}.vAlign!=="top"&&(${el}.dataset.dwbVAlign=${props}.vAlign);`);
  console.log("  ✅  łatka: wyrównanie strony w pionie (sectPr w:vAlign)");

  // 9) Listy dzielące jedną definicję (w:abstractNum) — Word tworzy nowy w:num przy każdym
  //    „zacznij od nowa” i przy wklejaniu list. docx-preview mapował abstractNum → JEDEN numId
  //    (ostatni), więc tylko ostatnia lista dostawała style (kropka/numer, wcięcie); pozostałe
  //    stały przy lewym marginesie bez znaczników (wykryte porównaniem z PDF-em z Worda,
  //    npm run word:compare, 2026-10-05: wykład Mateusza — 16 z 17 list bez kropek).
  //    Teraz: poziomy definicji dla KAŻDEGO w:num; w:lvlOverride (startOverride / własny w:lvl)
  //    uwzględnione. Licznik: lista z nadpisaniem liczy od nowa (własny licznik), listy bez
  //    nadpisania jednej definicji dzielą licznik — numeracja idzie dalej, jak w Wordzie.
  const reNum = /parseNumberingFile\((\w+)\)\{var (\w+)=\[\],(\w+)=\{\},(\w+)=\[\];for\(let (\w+) of (\w+)\.elements\(\1\)\)switch\(\5\.localName\)\{case"abstractNum":[\s\S]*?return \2\.forEach\(\w+=>\w+\.id=\3\[\w+\.id\]\),\2\}/;
  const mNum = src.match(reNum);
  if (!mNum) throw new Error("łatka list: wzorzec parseNumberingFile nie pasuje (nowa wersja docx-preview?)");
  const X = mNum[6];
  src = src.replace(reNum, (_, T) => `parseNumberingFile(${T}){var __abs={},__nums=[],__bul=[],__out=[];for(let __e of ${X}.elements(${T}))switch(__e.localName){case"abstractNum":__abs[${X}.attr(__e,"abstractNumId")]=this.parseAbstractNumbering(__e,__bul);break;case"numPicBullet":__bul.push(this.parseNumberingPicBullet(__e));break;case"num":{let __ov={},__has=!1;for(let __l of ${X}.elements(__e))if(__l.localName=="lvlOverride"){let __s=${X}.element(__l,"startOverride"),__v=${X}.element(__l,"lvl");__ov[${X}.intAttr(__l,"ilvl")]={start:__s?${X}.intAttr(__s,"val"):null,lvl:__v};__has=!0}__nums.push({id:${X}.attr(__e,"numId"),abs:${X}.elementAttr(__e,"abstractNumId","val"),ov:__ov,has:__has});break}}for(let __n of __nums)for(let __x of __abs[__n.abs]||[]){let __o=__n.ov[__x.level],__c=__o&&__o.lvl?this.parseNumberingLevel(__n.id,__o.lvl,__bul):{...__x,id:__n.id};__o&&__o.start!=null&&(__c.start=__o.start);__c.cid=__n.has?__n.id:"a"+__n.abs;__out.push(__c)}return __out}`);
  const reCnt = /let (\w+)=this\.numberingCounter\((\w+)\.id,\2\.level\),(\w+)=\1\+" "\+\(\2\.start-1\);/;
  if (!reCnt.test(src)) throw new Error("łatka list: wzorzec numberingCounter w renderNumbering nie pasuje");
  src = src.replace(reCnt, (_, J, K, KT) => `let ${J}=this.numberingCounter(${K}.cid??${K}.id,${K}.level),${KT}=${J}+" "+(${K}.start-1);`);
  const reLvlTxt = /this\.levelTextToContent\((\w+)\.levelText,\1\.suff,\1\.id,/;
  if (!reLvlTxt.test(src)) throw new Error("łatka list: wzorzec levelTextToContent nie pasuje");
  src = src.replace(reLvlTxt, (_, K) => `this.levelTextToContent(${K}.levelText,${K}.suff,${K}.cid??${K}.id,`);
  const rePush = /(\w+)\.push\((\w+)\),(\w+)\+=this\.styleToString\(`\$\{(\w+)\}:before`,\{content:this\.levelTextToContent/;
  if (!rePush.test(src)) throw new Error("łatka list: wzorzec counter-reset nie pasuje");
  src = src.replace(rePush, (_, O, KT, R, J) => `${O}.includes(${KT})||${O}.push(${KT}),${R}+=this.styleToString(\`\${${J}}:before\`,{content:this.levelTextToContent`);
  console.log("  ✅  łatka: listy dzielące definicję (każdy w:num ze stylami, lvlOverride, wspólny licznik)");

  // 10) Domyślny styl akapitu („Normalny”) a tekst. docx-preview dokleja selektor domyślny
  //     PRZED całą listą: „.docx p, p.docx_normalny span { krój… }” — część „span” dostaje tylko
  //     druga połówka. Krój/rozmiar Normalnego trafiały więc na sam akapit, a tekst w nim brał
  //     krój z docDefaults (reguła „.docx span”). Podanie z Normalnym „Liberation Serif 11 pt”
  //     przy docDefaults Aptos/Calibri 12 pt: u nas bezszeryfowe 12 pt, 2 strony zamiast 1
  //     (npm run word:compare, 2026-10-09). Teraz także „.docx :where(p) span” — specyficzność
  //     jak „.docx span” (później = wygrywa z docDefaults), a style znakowe (span.docx_X, też
  //     później) i style akapitów (p.docx_X span) dalej wygrywają z Normalnym, jak w Wordzie.
  const reDef = /(\w+)\[(\w+)\.target\]==\2&&\((\w+)=`\.\$\{this\.className\} \$\{\2\.target\}, `\+\3\)/;
  if (!reDef.test(src)) throw new Error("łatka stylu domyślnego: wzorzec renderStyles nie pasuje (nowa wersja docx-preview?)");
  const mLoop = src.match(/for\(let (\w+) of (\w+)\)\{var (\w+)=`\$\{(\w+)\.target\?\?""\}\.\$\{\4\.cssName\}`;\4\.target!=\1\.target&&\(\3\+=` \$\{\1\.target\}`\),/);
  if (!mLoop) throw new Error("łatka stylu domyślnego: brak pętli podstylów w renderStyles");
  const KT = mLoop[1];
  src = src.replace(reDef, (_, O, J, TT) => `${O}[${J}.target]==${J}&&(${TT}=\`.\${this.className} \${${J}.target}, \`+(${J}.target!=${KT}.target?\`.\${this.className} :where(\${${J}.target}) \${${KT}.target}, \`:"")+${TT})`);
  console.log("  ✅  łatka: domyślny styl akapitu działa też na tekst (krój/rozmiar Normalnego)");

  // 11) Sekcja „ciągła” (w:type continuous) — w Wordzie nowa sekcja zaczyna się NA TEJ SAMEJ
  //     stronie (np. środek strony w 2 kolumnach, inna numeracja wierszy). docx-preview przy
  //     ignoreLastRenderedPageBreak (domyślnie włączone) robił nową kartkę po KAŻDEJ sekcji:
  //     „ANALIZA POTRZEB…” (5 sekcji ciągłych) miała 5 stron zamiast 2 (word:compare, 2026-10-09).
  //     Teraz jak w Wordzie: nowa kartka przy jawnym podziale strony, przy sekcji innego typu niż
  //     ciągła/następna kolumna (brak w:type = nextPage) albo przy zmianie rozmiaru/orientacji.
  //     Typ czytamy z sekcji, która się ZACZYNA (w:type opisuje początek swojej sekcji).
  const reGroup = /groupByPageBreaks\((\w+)\)\{let (\w+)=\[\],(\w+),(\w+)=\[\2\];for\(let (\w+) of \1\)\2\.push\(\5\),\(this\.options\.ignoreLastRenderedPageBreak\|\|\5\.pageBreak\|\|this\.isPageBreakSection\(\3,\5\.sectProps\)\)&&\4\.push\(\2=\[\]\),\3=\5\.sectProps;return \4\.filter\((\w+)=>\6\.length>0\)\}/;
  if (!reGroup.test(src)) throw new Error("łatka sekcji ciągłych: wzorzec groupByPageBreaks nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reGroup, (_, T, E, _R, O) => `groupByPageBreaks(${T}){let ${E}=[],${O}=[${E}];for(let __i=0;__i<${T}.length;__i++){let __k=${T}[__i],__n=${T}[__i+1];${E}.push(__k);if(!__n)break;let __a=__k.sectProps,__b=__n.sectProps;(__k.pageBreak||__a!==__b&&(!/^(continuous|nextColumn)$/.test(__b?.type||"")||this.isPageBreakSection(__a,__b)))&&(${O}.push(${E}=[]),__n.dwbBreakStart=__k.pageBreak&&__a===__b)}return ${O}.filter(__x=>__x.length>0)}`);
  console.log("  ✅  łatka: sekcje ciągłe na tej samej stronie (nowa kartka tylko przy podziale / sekcji „następna strona”)");

  // 25) Kartka zaczęta jawnym podziałem strony (w:br page, w:pageBreakBefore) — nie nową sekcją —
  //     dostaje data-dwb-break-start. Word (tryb 15) pomija tam odstęp „przed” pierwszego akapitu
  //     (wyrocznia probe-before-top.js 2026-11-18: 16 pt → 0), a na początku dokumentu i sekcji go
  //     rysuje. Sprawozdania z Pythona: treść od strony 2 o 21 px niżej niż w Wordzie. Reguła w app.css.
  const reBreakStart = /let (\w+)=(\w+)\[(\w+)\]\[0\]\.sectProps,(\w+)=this\.createPageElement\(this\.className,\1\);/;
  if (!reBreakStart.test(src)) throw new Error("łatka początku strony po podziale: wzorzec renderSections nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reBreakStart, (m, _y, o, tt, ft) => `${m}${o}[${tt}][0].dwbBreakStart&&${ft}.setAttribute("data-dwb-break-start","");`);
  console.log("  ✅  łatka: kartka po jawnym podziale strony oznaczona (data-dwb-break-start)");

  // 12) Znak końca akapitu (w:pPr/w:rPr): kolor i rozmiar. Kolorem Word rysuje punktor/numer listy,
  //     gdy poziom listy nie ma własnego koloru (czerwony akapit = czerwona kropka). docx-preview
  //     czyta pPr/rPr (paragraph.runProps: color, fontSize), ale go nie używa — znaczniki zawsze
  //     czarne („Punkt…”: szare akapity z czarnymi kwadracikami). Kolor trafia do zmiennej
  //     --dwb-mark-color akapitu; app.css daje ją TYLKO znacznikowi (::before) — tekst bez
  //     własnego koloru dalej „auto”, jak w Wordzie. Rozmiar (data-dwb-mark-size) = wysokość
  //     PUSTEGO akapitu w Wordzie (applyWordLineMetrics): „Punkt Marzeny…” — puste akapity stylu
  //     27 pt ze znakiem 15 pt, u nas o połowę wyższe.
  // krój znaku akapitu (w:rFonts) — wspólny parser cech przebiegu znał tylko kolor i rozmiar;
  // pusty akapit ze znakiem w Times New Roman ma w Wordzie linijkę Timesa (12,6 pt przy 11 pt),
  // nie kroju domyślnego (13,4 pt) — „A-Informacja-Ravi”: 3 strony zamiast 2
  const reRunProp = /(for\(let \w+ of \w+\.elements\(\w+\)\)(\w+)\(\w+,\w+,\w+\);return \w+\}function \2\((\w+),(\w+),(\w+)\)\{return!!(\w+)\(\3,\4,\5\)\})/;
  const mRP = src.match(reRunProp);
  if (!mRP) throw new Error("łatka znaku akapitu: wzorzec parseRunProperty nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reRunProp, (m0, _a, F, S, T, E, B) => m0.replace(`{return!!${B}(${S},${T},${E})}`, `{return ${S}.localName=="rFonts"?(${T}.fontFamily=${E}.attr(${S},"ascii")||${E}.attr(${S},"hAnsi")||${T}.fontFamily,!0):!!${B}(${S},${T},${E})}`));
  const reMarkRender = /(renderParagraph\((\w+)\)\{var (\w+)=this\.renderContainer\(\2,"p"\);)/;
  if (!reMarkRender.test(src)) throw new Error("łatka znaku akapitu: wzorzec renderParagraph nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reMarkRender, (_, head, T, E) => `${head}{let __rp=${T}.runProps;__rp?.color&&/^[0-9a-f]{6}$/i.test(__rp.color)&&${E}.style.setProperty("--dwb-mark-color","#"+__rp.color);__rp?.fontSize&&(${E}.dataset.dwbMarkSize=__rp.fontSize);__rp?.fontFamily&&(${E}.dataset.dwbMarkFont=__rp.fontFamily)}`);
  console.log("  ✅  łatka: kolor znaku końca akapitu dla punktorów/numerów listy");

  // 13) „Nie dodawaj odstępu między akapitami tego samego stylu” (w:contextualSpacing) — jest w
  //     stylu „Akapit z listą” prawie każdego pliku z Worda. docx-preview go nie czytał: każdy
  //     punkt listy dostawał pełny odstęp po (8 pt) — listy 1,5–2× wyższe niż w Wordzie, strona
  //     więcej („Punkt…”, word:compare 2026-10-09). Parser (wspólny dla stylów i akapitów; style
  //     dziedziczą po basedOn) zapamiętuje cechę, akapit dostaje data-dwb-ctx, a odstępy zeruje
  //     applyContextualSpacing (docx-render-fixes.js) — tylko między akapitami tego samego stylu.
  const reCtxParse = /case"keepNext":(\w+)\.keepNext=(\w+)\.boolAttr\((\w+),"val",!0\);break;/;
  if (!reCtxParse.test(src)) throw new Error("łatka contextualSpacing: wzorzec parseParagraphProperty nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reCtxParse, (m0, T, E, S) => `${m0}case"contextualSpacing":${T}.contextualSpacing=${E}.boolAttr(${S},"val",!0);break;`);
  const reCtxRender = /(renderParagraph\((\w+)\)\{var (\w+)=this\.renderContainer\(\2,"p"\);[^]*?let (\w+)=this\.findStyle\(\2\.styleName\);)/;
  if (!reCtxRender.test(src)) throw new Error("łatka contextualSpacing: wzorzec renderParagraph nie pasuje");
  src = src.replace(reCtxRender, (head, _h, T, E, R) => `${head}(${T}.contextualSpacing??${R}?.paragraphProps?.contextualSpacing)&&(${E}.dataset.dwbCtx="1");`);
  console.log("  ✅  łatka: odstępy między akapitami tego samego stylu (contextualSpacing)");

  // 14) „Powtórz jako wiersz nagłówka” (w:trPr/w:tblHeader). docx-preview czytał go z
  //     boolAttr bez wartości domyślnej — goły <w:tblHeader/> (tak zapisuje Word) = false — i nie
  //     używał. Wiersz dostaje data-dwb-header; page-breaks.js rezerwuje na kolejnych stronach
  //     tabeli miejsce na nagłówek, print-preview.js rysuje jego kopię (Word: „S-99_P” — nagłówek
  //     „Rok:” na każdej stronie; bez tego dalsze strony przesunięte o wiersz).
  const reHdr = /case"tblHeader":(\w+)\.isHeader=(\w+)\.boolAttr\((\w+),"val"\);/;
  if (!reHdr.test(src)) throw new Error("łatka wiersza nagłówka: wzorzec tblHeader nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reHdr, (_, E, M, R) => `case"tblHeader":${E}.isHeader=${M}.boolAttr(${R},"val",!0);`);
  const reRow = /renderTableRow\((\w+)\)\{let (\w+)=this\.createElement\("tr"\);/;
  if (!reRow.test(src)) throw new Error("łatka wiersza nagłówka: wzorzec renderTableRow nie pasuje");
  src = src.replace(reRow, (m0, T, E) => `${m0}${T}.isHeader&&(${E}.dataset.dwbHeader="1");`);
  console.log("  ✅  łatka: wiersz nagłówka tabeli (w:tblHeader) oznaczony do powtarzania");

  // 15) Obraz zakotwiczony z oblewaniem (wrapSquare/Tight/Through) albo wrapNone względem
  //     marginesu/akapitu, ustawiony PRZESUNIĘCIEM: docx-preview domyślnie miał align "left" także
  //     bez <wp:align>, więc każdy taki obraz był float:left — logotypy stawały jeden za drugim od
  //     lewej, w kolejności z pliku („A-RAVI-PROJEKT”: logo PL po prawej, NCN po lewej — odwrotnie
  //     niż w Wordzie). Teraz float tylko przy prawdziwym wyrównaniu; dane kotwicy idą do
  //     data-dwb-anchor, a miejsce liczy positionAnchoredDrawings (docx-render-fixes.js).
  const mWrapper = src.match(/parseDrawingWrapper\((\w+)\)\{var (\w+)=\{type:\w+\.Drawing,children:\[\],cssStyle:\{\}\},(\w+)=\1\.localName=="anchor";let (\w+)=null,\w+=(\w+)\.boolAttr\(\1,"simplePos"\);var __dwbBehind=\5\.boolAttr\(\1,"behindDoc"\);let (\w+)=\{relative:"page",align:"left",offset:"0"\},(\w+)=\{relative:"page",align:"top",offset:"0"\};for\(var (\w+) of \5\.elements\(\1\)\)switch\(\8\.localName\)\{case"simplePos":[^]*?lengthAttr\(\8,"x",(\w+)\.Emu\)/);
  if (!mWrapper) throw new Error("łatka kotwic: nagłówek parseDrawingWrapper nie pasuje (nowa wersja docx-preview?)");
  const [, ND, EL, RA, OW, XMK, PXK, PYK, LV, LU] = mWrapper;
  const reAnchorAlign = /(\w+)&&\((\w+)\.align=(\w+)\.textContent\),(\w+)&&\(\2\.offset=/;
  if (!reAnchorAlign.test(src)) throw new Error("łatka kotwic: wzorzec positionH/align nie pasuje");
  src = src.replace(reAnchorAlign, (_, KT, PT, KT2, YT) => `${KT}&&(${PT}.align=${KT2}.textContent,${PT}.__a=1),${YT}&&(${PT}.offset=`);
  const reAnchorWrap = new RegExp(`case"wrapNone":${OW}="wrapNone";break;`);
  if (!reAnchorWrap.test(src)) throw new Error("łatka kotwic: wzorzec wrapNone (switch) nie pasuje");
  src = src.replace(reAnchorWrap, (m0) => `${m0}case"wrapSquare":case"wrapTight":case"wrapThrough":${OW}=${LV}.localName,${PXK}.__wt=${XMK}.attr(${LV},"wrapText")||null;break;`);
  const reAnchorEnd = new RegExp(`:${RA}&&\\(${PXK}\\.align=="left"\\|\\|${PXK}\\.align=="right"\\)&&\\(${EL}\\.cssStyle\\.float=${PXK}\\.align\\),${EL}\\}parseGraphic`);
  if (!reAnchorEnd.test(src)) throw new Error("łatka kotwic: wzorzec float na końcu parseDrawingWrapper nie pasuje");
  src = src.replace(reAnchorEnd, () => `:${RA}&&${PXK}.__a&&(${PXK}.align=="left"||${PXK}.align=="right")&&(${EL}.cssStyle.float=${PXK}.align),${RA}&&(${EL}.cssStyle["$data-dwb-anchor"]=JSON.stringify({w:${OW}||"",hr:${PXK}.relative,ha:${PXK}.__a?${PXK}.align:null,ho:${PXK}.offset,vr:${PYK}.relative,va:${PYK}.__a?${PYK}.align:null,vo:${PYK}.offset,b:__dwbBehind?1:0,dl:${XMK}.lengthAttr(${ND},"distL",${LU}.Emu),dr:${XMK}.lengthAttr(${ND},"distR",${LU}.Emu),dt:${XMK}.lengthAttr(${ND},"distT",${LU}.Emu),db:${XMK}.lengthAttr(${ND},"distB",${LU}.Emu),wt:${PXK}.__wt||null})),${EL}}parseGraphic`);
  console.log("  ✅  łatka: obrazy zakotwiczone z oblewaniem — dane kotwicy, bez fałszywego float:left");

  // 17) Dzielenie wyrazów. docx-preview miał w domyślnym CSS na sztywno „hyphens: auto” —
  //     przeglądarka dzieliła wyrazy w KAŻDYM dokumencie, a Word tylko przy włączonym
  //     „Automatyczne dzielenie wyrazów” (w:settings/w:autoHyphenation). Wyjustowane akapity
  //     łamały się inaczej niż w Wordzie („A-RAVI-PROJEKT”: „techni-ques”, „hun-dred”).
  //     Bez tej opcji: hyphens: manual (miękkie łączniki z pliku dalej działają, jak w Wordzie).
  const reSetTab = /case"defaultTabStop":(\w+)\.defaultTabStop=(\w+)\.lengthAttr\((\w+),"val"\);break;/;
  if (!reSetTab.test(src)) throw new Error("łatka dzielenia wyrazów: wzorzec parseSettings nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reSetTab, (m0, E, X, R) => `${m0}case"autoHyphenation":${E}.autoHyphenation=${X}.boolAttr(${R},"val",!0);break;`);
  if (!src.includes("color: black; hyphens: auto;")) throw new Error("łatka dzielenia wyrazów: brak „hyphens: auto” w stylu domyślnym");
  src = src.replace("color: black; hyphens: auto;", 'color: black; hyphens: ${this.document?.settingsPart?.settings?.autoHyphenation?"auto":"manual"};');
  console.log("  ✅  łatka: dzielenie wyrazów tylko przy w:autoHyphenation (jak Word)");

  // 18) Wyrównanie WIERSZA tabeli (w:trPr/w:jc) to położenie wiersza na stronie, jak w:tblPr/w:jc —
  //     nie wyrównanie tekstu. docx-preview przepuszczał je do wspólnego parsera, który robił z niego
  //     „text-align” na <tr>: tekst we wszystkich komórkach bez własnego w:jc stał na środku
  //     („Program konserwacji”: Word — do lewej). Tabela i tak ma własne w:tblPr/w:jc.
  const reRowJc = /(parseTableRowProperties\(\w+,\w+\)\{\w+\.cssStyle=this\.parseDefaultProperties\(\w+,\{\},null,\w+=>\{switch\(\w+\.localName\)\{)/;
  if (!reRowJc.test(src)) throw new Error("łatka wyrównania wiersza: wzorzec parseTableRowProperties nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reRowJc, (m0) => `${m0}case"jc":break;`);
  console.log("  ✅  łatka: w:trPr/w:jc nie wyrównuje tekstu w komórkach");

  // 19) Rodzaj wysokości wiersza (w:trHeight/@w:hRule): docx-preview czytał atrybut i go wyrzucał —
  //     „dokładnie” i „co najmniej” dawały to samo height. Wiersz dostaje data-dwb-hrule;
  //     addCellMarginsToRowMinimum (docx-render-fixes.js) dokłada marginesy komórek ponad minimum.
  const reHRule = /parseTrHeight\((\w+),(\w+)\)\{(\w+)\.attr\(\1,"hRule"\),\2\.height=\3\.lengthAttr\(\1,"val"\)\}/;
  if (!reHRule.test(src)) throw new Error("łatka hRule: wzorzec parseTrHeight nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reHRule, (_, T, E, M) => `parseTrHeight(${T},${E}){${E}["--dwb-hrule"]=${M}.attr(${T},"hRule")||"atLeast",${E}.height=${M}.lengthAttr(${T},"val")}`);
  // styl wiersza idzie przez el.style[k] — zmiennej CSS tak się nie ustawi; wiersz dostaje data-dwb-hrule
  const reRowH = /(renderTableRow\((\w+)\)\{let (\w+)=this\.createElement\("tr"\);)/;
  if (!reRowH.test(src)) throw new Error("łatka hRule: wzorzec renderTableRow nie pasuje");
  src = src.replace(reRowH, (m0, _m, T, E) => `${m0}${T}.cssStyle?.["--dwb-hrule"]&&(${E}.dataset.dwbHrule=${T}.cssStyle["--dwb-hrule"],delete ${T}.cssStyle["--dwb-hrule"]);`);
  console.log("  ✅  łatka: rodzaj wysokości wiersza (w:hRule) w data-dwb-hrule");

  // 20) Style powiązane (w:link: „Nagłówek 1” ↔ „Nagłówek 1 Znak”): docx-preview doklejał do reguł
  //     stylu akapitu reguły powiązanego stylu znaków (i odwrotnie), a te — jako późniejsze — wygrywały.
  //     Word bierze wygląd akapitu z jego stylu; styl znaków działa tylko na przebiegu z w:rStyle.
  //     Sprawozdanie z Worda: Heading1 czarny 15 pt, Heading1Char niebieski 14 pt → u nas nagłówki
  //     niebieskie i mniejsze, tytuł 26 pt granatowy zamiast 22 pt czarnego (word-render-playwright.js).
  const reLinked = /if\((\w+)\.linked\)\{var (\w+)=\1\.linked&&\w+\[\1\.linked\];\2\?\w+=\w+\.concat\(\2\.styles\):this\.options\.debug&&console\.warn\(`[^`]*`\)\}/;
  if (!reLinked.test(src)) throw new Error("łatka stylów powiązanych: wzorzec renderStyles nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reLinked, "");
  console.log("  ✅  łatka: styl powiązany (w:link) nie nadpisuje stylu akapitu");

  // 21) Pola w akapicie. (a) Wynik pola złożonego (fldChar begin → instrText → separate → WYNIK → end)
  //     docx-preview rysował jako zwykły tekst, bez śladu, z jakiego pola pochodzi — numer strony w
  //     stopce zostawał wartością zapisaną w pliku („1 / 4” na każdej kartce zamiast „2 / 7”), chyba
  //     że przebieg miał styl znakowy „page number”. Przebiegi wyniku dostają data-dwb-field = nazwa
  //     pola (PAGE, NUMPAGES, SECTIONPAGES…); print-preview.js / compose-ui.js liczą je jak Word.
  //     (b) <w:fldSimple> stoi w akapicie, a parser znał go tylko wewnątrz przebiegu — treść pola
  //     prostego (wynik) znikała. Teraz to przebiegi akapitu z tym samym znacznikiem.
  const reParaEnd = /(case"del":(\w+)\.children\.push\(this\.parseDeleted\((\w+),(\w+)=>this\.parseParagraph\(\4\)\)\);break)\}return \2\}/;
  if (!reParaEnd.test(src)) throw new Error("łatka pól: wzorzec parseParagraph nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reParaEnd, (m, last, e, r) => `${last};case"fldSimple":{const __n=((m.attr(${r},"instr")||"").trim().split(/\\s+/)[0]||"").toUpperCase();for(const __c of m.elements(${r},"r")){const __run=this.parseRun(__c,${e});__n&&(__run.dwbField=__n);${e}.children.push(__run)}break}}return __dwbMarkFields(${e}),${e}}`);
  // przebiegi akapitu (także w linkach/smartTagach) po kolei; stos pól — pola bywają zagnieżdżone
  const markFields = `function __dwbMarkFields(p){const st=[];const walk=(l)=>{for(const x of l||[]){if(!x)continue;if(x.type==="run"){let res=!1;for(const c of x.children||[]){if(c.type==="complexField"){if(c.charType==="begin")st.push({n:"",sep:!1});else if(c.charType==="separate"){st.length&&(st[st.length-1].sep=!0)}else if(c.charType==="end")st.pop()}else if(c.type==="instruction"){const f=st[st.length-1];f&&!f.sep&&(f.n+=c.text||"")}}const f=st[st.length-1];if(!x.fieldRun&&f&&f.sep&&!x.dwbField){const n=(f.n.trim().split(/\\s+/)[0]||"").toUpperCase();n&&(x.dwbField=n)}}else if(x.children&&x.type!=="paragraph")walk(x.children)}};walk(p.children)}`;
  const reRender = /renderRun\((\w+)\)\{if\(\1\.fieldRun\)return null;let (\w+)=this\.createElement\("span"\);/;
  if (!reRender.test(src)) throw new Error("łatka pól: wzorzec renderRun nie pasuje");
  src = src.replace(reRender, (m, t, e) => `${m}${t}.dwbField&&(${e}.dataset.dwbField=${t}.dwbField);`);
  src = `${markFields}\n${src}`;
  console.log("  ✅  łatka: wynik pól (PAGE, NUMPAGES…) oznaczony, w:fldSimple w akapicie");

  // 22) Podział stron akapitu: „razem z następnym” / „wiersze razem” wpisane w sam akapit (nie w
  //     styl) docx-preview czytał i wyrzucał, a „kontrolę bękartów” (w:widowControl) pomijał.
  //     page-breaks.js znał tylko style — akapit z w:widowControl w:val="0" (np. z konwersji PDF)
  //     i tak przerzucał linijkę na następną stronę („ubezp” str. 3→4; Word zostawia).
  //     Akapit dostaje data-dwb-keep-next / -keep-lines / -widow = 1|0 (tylko gdy plik je podaje).
  const reKeepParse = /case"keepLines":(\w+)\.keepLines=(\w+)\.boolAttr\((\w+),"val",!0\);break;/;
  if (!reKeepParse.test(src)) throw new Error("łatka podziału akapitu: wzorzec parsera keepLines nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reKeepParse, (m, t, e, s) => `${m}case"widowControl":${t}.widowControl=${e}.boolAttr(${s},"val",!0);break;`);
  const reKeepRender = /(renderParagraph\((\w+)\)\{var (\w+)=this\.renderContainer\(\2,"p"\);)/;
  if (!reKeepRender.test(src)) throw new Error("łatka podziału akapitu: wzorzec renderParagraph nie pasuje");
  src = src.replace(reKeepRender, (m, head, t, e) => `${head}${t}.keepNext!=null&&(${e}.dataset.dwbKeepNext=${t}.keepNext?"1":"0");${t}.keepLines!=null&&(${e}.dataset.dwbKeepLines=${t}.keepLines?"1":"0");${t}.widowControl!=null&&(${e}.dataset.dwbWidow=${t}.widowControl?"1":"0");`);
  // …i „nie dziel wiersza między strony” (w:trPr/w:cantSplit) — data-dwb-cant-split na <tr>
  //     (podgląd wydruku dzieli pozostałe wiersze jak Word: page-breaks.js splitRowsAtPages)
  const reCant = /case"tblHeader":(\w+)\.isHeader=(\w+)\.boolAttr\((\w+),"val",!0\);break;/;
  if (!reCant.test(src)) throw new Error("łatka cantSplit: wzorzec parseTableRowProperties nie pasuje");
  src = src.replace(reCant, (m, e, mm, r) => `${m}case"cantSplit":${e}.cantSplit=${mm}.boolAttr(${r},"val",!0);break;`);
  const reCantR = /(\w+)\.isHeader&&\((\w+)\.dataset\.dwbHeader="1"\);/;
  if (!reCantR.test(src)) throw new Error("łatka cantSplit: wzorzec renderTableRow nie pasuje");
  src = src.replace(reCantR, (m, t, e) => `${m}${t}.cantSplit&&(${e}.dataset.dwbCantSplit="1");`);
  console.log("  ✅  łatka: keepNext / keepLines / widowControl akapitu i cantSplit wiersza w data-dwb-*");

  // 23) Inna pierwsza strona (w:titlePg) / strony parzyste: docx-preview rysował na kartce jedną
  //     wersję nagłówka i stopki — tę pierwszej strony — a podgląd wydruku powielał ją na każdej
  //     stronie sekcji („S-99”: pierwsza strona bez numeru, dalsze z polem PAGE — u nas nigdzie
  //     numeru). Z opcją dwbAltHeaderFooter (tylko render wydruku) pozostałe wersje też są na
  //     kartce: ukryte (display: none — CSS kartki nadpisuje atrybut hidden), z data-dwb-hf = first | default | even; wybiera print-preview.js.
  const reHF = /(let\[(\w+)\]=this\.renderElements\(\[(\w+)\.rootElement\],(\w+)\);)(\w+)\?\.pageMargins&&\(\3\.rootElement\.type===_\.Header\?\(\2\.style\.marginTop=`calc\(\$\{\5\.pageMargins\.header\} - \$\{\5\.pageMargins\.top\}\)`,\2\.style\.minHeight=`calc\(\$\{\5\.pageMargins\.top\} - \$\{\5\.pageMargins\.header\}\)`\):\3\.rootElement\.type===_\.Footer&&\(\2\.style\.marginBottom=`calc\(\$\{\5\.pageMargins\.footer\} - \$\{\5\.pageMargins\.bottom\}\)`,\2\.style\.minHeight=`calc\(\$\{\5\.pageMargins\.bottom\} - \$\{\5\.pageMargins\.footer\}\)`\)\),/;
  if (!reHF.test(src)) throw new Error("łatka nagłówków/stopek: wzorzec renderHeaderFooter nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reHF, (m, head, J, tt, k, e) => {
    const sig = /renderHeaderFooter\((\w+),(\w+),(\w+),(\w+),(\w+)\)\{if\(\1\)\{var (\w+)=/.exec(src);
    const [, refs, , , first, , chosen] = sig;
    return `${m}${J}&&(${J}.dataset.dwbHf=${chosen}.type,${first}&&${e}?.titlePage&&(${k}.dataset.dwbTitlePg="1"));`
      + `if(${J}&&this.options.dwbAltHeaderFooter)for(const __a of ${refs}){if(__a===${chosen}||!/^(first|default|even)$/.test(__a.type))continue;`
      + `const __p=this.document.findPartByRelId(__a.id,this.document.documentPart);if(!__p)continue;const __was=this.currentPart;this.currentPart=__p;`
      + `this.usedHederFooterParts.includes(__p.path)||(this.processElement(__p.rootElement),this.usedHederFooterParts.push(__p.path));`
      + `let[__E]=this.renderElements([__p.rootElement],${k});this.currentPart=__was;`
      + `__E&&(__E.dataset.dwbHf=__a.type,__E.classList.add("dwb-hf-alt"),__E.style.display="none",["marginTop","marginBottom","minHeight"].forEach(__s=>__E.style[__s]=${J}.style[__s]))}`;
  });
  console.log("  ✅  łatka: wersje nagłówka/stopki (pierwsza / parzysta / domyślna) dla wydruku");

  // 24) w:altChunk (HTML z pliku) → <iframe srcdoc> w originie aplikacji: z sandbox, żeby skrypt
  //     z pliku się nie wykonał, gdyby renderAltChunks wróciło do true (audyt bezpieczeństwa 6.11)
  const reAlt = /renderAltChunk\((\w+)\)\{if\(!this\.options\.renderAltChunks\)return null;var (\w+)=this\.createElement\("iframe"\);/;
  if (!reAlt.test(src)) throw new Error("łatka altChunk: wzorzec renderAltChunk nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reAlt, (m, _t, e) => `${m}${e}.setAttribute("sandbox","");`);
  console.log("  ✅  łatka: altChunk w ramce z sandbox");

  // 26) Kierunek tekstu w komórce (w:textDirection lrTb) = poziomo, jak w Wordzie. docx-preview
  //     mapował lrTb na pionowy zapis (vertical-lr). Dawniej poprawione ręcznie w bundlu (ed57cf1) —
  //     przebudowa biblioteki by to skasowała.
  const reLrTb = /lrTb:\{writingMode:"vertical-lr",transform:"none"\}/;
  if (!reLrTb.test(src)) throw new Error("łatka lrTb: wzorzec kierunku tekstu nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reLrTb, 'lrTb:{writingMode:"horizontal-tb",transform:"none"}');
  console.log("  ✅  łatka: lrTb = tekst poziomo");

  // 27) Sekcja bez własnego nagłówka / stopki danego rodzaju pokazuje nagłówek poprzedniej sekcji
  //     („Połącz z poprzednim”, jak w Wordzie — probe-section-app.js). docx-preview zostawiał pustą
  //     stronę. Dawniej poprawione ręcznie w bundlu (1ff137e) — przebudowa by to skasowała.
  const reHfCall = /this\.renderHeaderFooter\((\w+)\.(header|footer)Refs,/g;
  if ((src.match(reHfCall) || []).length !== 2) throw new Error("łatka nagłówków dziedziczonych: wzorzec wywołań renderHeaderFooter nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reHfCall, (_, s, kind) => `this.renderHeaderFooter(this.__dwbRefs(${s},"${kind}Refs"),`);
  const reHfDef = /\}(renderHeaderFooter\(\w+,\w+,\w+,\w+,\w+\)\{if\()/;
  if (!reHfDef.test(src)) throw new Error("łatka nagłówków dziedziczonych: wzorzec definicji renderHeaderFooter nie pasuje");
  src = src.replace(reHfDef, (_, def) => "}__dwbRefs(s,key){this.__dwbM=this.__dwbM||new Map;let m=this.__dwbM.get(s);if(!m){m={};this.__dwbM.set(s,m)}if(!(key in m)){const own=s[key]||[],prev=(this.__dwbLast||{})[key]||[],out=[...own];for(const r of prev)own.some(o=>o.type===r.type)||out.push(r);m[key]=out.length?out:s[key];(this.__dwbLast=this.__dwbLast||{})[key]=out}return m[key]}" + def);
  console.log("  ✅  łatka: nagłówki / stopki dziedziczone z poprzedniej sekcji");

  // 28) Ramka akapitu (w:pBdr): docx-preview robił z niej zwykłą ramkę CSS każdego akapitu — bez
  //     odstępu od tekstu (w:space) i bez linii „między” (w:between), a sąsiednie akapity z tą samą
  //     ramką miały każdy własną górę i dół. Pełny opis boków idzie do --dwb-pbdr
  //     („bok:grubość styl kolor/odstęp|…”); układ jak w Wordzie robi applyParagraphBorders.
  const rePBdr = /case"pBdr":this\.parseBorderProperties\((\w+),(\w+)\);break;/;
  if (!rePBdr.test(src)) throw new Error("łatka ramek akapitu: wzorzec pBdr nie pasuje (nowa wersja docx-preview?)");
  const reBorderFn = /parseBorderProperties\(\w+,\w+\)\{for\(let \w+ of (\w+)\.elements\(\w+\)\)switch\(\w+\.localName\)\{case"start":case"left":\w+\["border-left"\]=(\w+)\.valueOfBorder/;
  const mBorder = reBorderFn.exec(src);
  if (!mBorder) throw new Error("łatka ramek akapitu: wzorzec parseBorderProperties nie pasuje");
  const [, XB, PTB] = mBorder;
  src = src.replace(rePBdr, (_, k, e) => `case"pBdr":this.parseBorderProperties(${k},${e}),${e}["--dwb-pbdr"]=${XB}.elements(${k}).map(__b=>__b.localName.replace(/^start$/,"left").replace(/^end$/,"right")+":"+${PTB}.valueOfBorder(__b)+"/"+(${XB}.attr(__b,"space")||0)).join("|");break;`);
  // zmienne CSS (--dwb-…) w stylu wpisanym w element: style[k]=v ich nie ustawia, setProperty tak
  const reStyleVals = /renderStyleValues\((\w+),(\w+)\)\{for\(let (\w+) in \1\)\3\.startsWith\("\$"\)\?\2\.setAttribute\(\3\.slice\(1\),\1\[\3\]\):\2\.style\[\3\]=\1\[\3\]\}/;
  if (!reStyleVals.test(src)) throw new Error("łatka ramek akapitu: wzorzec renderStyleValues nie pasuje");
  src = src.replace(reStyleVals, (_, t, e, r) => `renderStyleValues(${t},${e}){for(let ${r} in ${t})${r}.startsWith("$")?${e}.setAttribute(${r}.slice(1),${t}[${r}]):${r}.startsWith("--")?${e}.style.setProperty(${r},${t}[${r}]):${e}.style[${r}]=${t}[${r}]}`);
  console.log("  ✅  łatka: ramka akapitu z odstępem i linią „między” (--dwb-pbdr)");

  // 29) Odstęp „automatyczny” (w:beforeAutospacing / w:afterAutospacing — styl „Normal (Web)”, tekst
  //     wklejony ze strony): Word daje 14 pt, docx-preview brał zapasowe w:before/w:after (zwykle 5 pt).
  //     W komórce tabeli Word go zdejmuje na początku i końcu komórki (applyCellAutospacing) — stąd
  //     znacznik --dwb-asb / --dwb-asa („1” automatyczny, „0” jawnie wyłączony albo zwykła wartość).
  //     Wyrocznia probe-autospacing.js (2026-11-18): treść 27,5 pt na akapit, komórka jak zwykły tekst.
  const reSpacing = /(parseSpacing\((\w+),(\w+)\)\{var (\w+)=(\w+)\.lengthAttr\(\2,"before"\),(\w+)=\5\.lengthAttr\(\2,"after"\),\w+=\5\.intAttr\(\2,"line",null\),\w+=\5\.attr\(\2,"lineRule"\);)(if\(\4&&\(\3\["margin-top"\]=\4\),\6&&\(\3\["margin-bottom"\]=\6\),)/;
  if (!reSpacing.test(src)) throw new Error("łatka odstępu automatycznego: wzorzec parseSpacing nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reSpacing, (_, head, t, e, r, X, o, tail) => head
    + `${X}.attr(${t},"beforeAutospacing")!=null?(${X}.boolAttr(${t},"beforeAutospacing",!1)?(${r}="14pt",${e}["--dwb-asb"]="1"):${e}["--dwb-asb"]="0"):${r}&&(${e}["--dwb-asb"]="0");`
    + `${X}.attr(${t},"afterAutospacing")!=null?(${X}.boolAttr(${t},"afterAutospacing",!1)?(${o}="14pt",${e}["--dwb-asa"]="1"):${e}["--dwb-asa"]="0"):${o}&&(${e}["--dwb-asa"]="0");`
    + tail);
  console.log("  ✅  łatka: odstęp automatyczny 14 pt (--dwb-asb / --dwb-asa)");

  // 33) Obramowanie strony (w:pgBorders): docx-preview czytał tylko linie boków i nic nie rysował. Każdy <article>
  //     dostaje ustawienia swojej sekcji (data-dwb-pgb), a ramki stron rysują page-breaks.js i print-preview.js.
  const rePgb = /case"pgBorders":(\w+)\.pageBorders=\w+\((\w+),\w+\);break;/;
  if (!rePgb.test(src)) throw new Error("łatka obramowania strony: wzorzec pgBorders nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(rePgb, (m, sec, el) => m.replace("break;", `${sec}.dwbPgb=typeof dwbPageBorders<"u"?dwbPageBorders.stamp(${el}):"";break;`));
  const reArticle = /createSectionContent\((\w+)\)\{var (\w+)=this\.createElement\("article"\);/;
  if (!reArticle.test(src)) throw new Error("łatka obramowania strony: wzorzec createSectionContent nie pasuje");
  src = src.replace(reArticle, (m, sec, el) => `${m}${sec}.dwbPgb&&(${el}.dataset.dwbPgb=${sec}.dwbPgb);`);
  console.log("  ✅  łatka: obramowanie strony (w:pgBorders)");

  // 30) Podział strony na SAMYM końcu dokumentu (nic po nim — ani akapitu): Word nie robi pustej strony,
  //     docx-preview robił (wyrocznia probe-trailing-break.js 2026-11-18: br w osobnym akapicie i na
  //     końcu akapitu → 1 strona; po nim pusty akapit albo pageBreakBefore → 2). Sprawozdanie_zadanie_3:
  //     5 stron zamiast 4. Pusta ostatnia część po podziale (bez własnej sekcji) znika.
  const reTail = /(splitBySection\(\w+,\w+\)\{var \w+=\{sectProps:null,elements:\[\],pageBreak:!1\},(\w+)=\[\w+\];[\s\S]*?\})(let (\w+)=null;for\(let (\w+)=\2\.length-1;)/;
  if (!reTail.test(src)) throw new Error("łatka podziału na końcu: wzorzec splitBySection nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reTail, (_, head, o, tail) => `${head}if(${o}.length>1&&!${o}[${o}.length-1].elements.length&&!${o}[${o}.length-1].sectProps&&${o}[${o}.length-2].pageBreak){${o}.pop();${o}[${o}.length-1].pageBreak=!1}${tail}`);
  console.log("  ✅  łatka: bez pustej strony po podziale na końcu dokumentu");

  // 31) Bezpieczeństwo CSS w docx-preview: w:styleId i nazwa kroju trafiają do <style>.
  //     Bez ucieczki znaków składniowych ({};:/) złośliwy .docx mógłby dopisać własne reguły CSS
  //     na całą stronę aplikacji (audyt v1.01.53).
  const reEscCls = /function (\w+)\((\w+)\)\{return \2\?\.replace\(\/\[ \.\]\+\/g,"-"\)\.replace\(\/\[&\]\+\/g,"and"\)\.toLowerCase\(\)\}/;
  if (!reEscCls.test(src)) throw new Error("łatka CSS styleId: wzorzec escapeClassName nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reEscCls, (_, fn, a) => `function ${fn}(${a}){return ${a}?.replace(/[ .]+/g,"-").replace(/[&]+/g,"and").replace(/[^a-zA-Z0-9_\\u00C0-\\u024F-]/g,"-").toLowerCase()}`);
  const reFontFam = /function (\w+)\((\w+)\)\{return\/\^\[\^"'\]\.\*\\s\.\*\[\^"'\]\$\/\.test\(\2\)\?`'\$\{\2\}'`:\2\}/;
  if (!reFontFam.test(src)) throw new Error("łatka CSS fontFamily: wzorzec encloseFontFamily nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reFontFam, (_, fn, a) => `function ${fn}(${a}){if(!${a})return ${a};if(/^var\\(--[a-zA-Z0-9_-]+\\)$/.test(${a}))return ${a};return'"'+String(${a}).replace(/["'\\\\\\r\\n;{}()]/g,"")+'"'}`);
  console.log("  ✅  łatka: bezpieczne styleId i nazwy czcionek w <style>");
  // 32) Podkreślenie i przekreślenie w jednym fragmencie (w:strike + w:u): oba szły do jednego text-decoration, więc
  //    zostawało tylko podkreślenie, a po edycji akapitu przekreślenie znikało też z pliku.
  const reStrike = /case"strike":(\w+)\["text-decoration"\]=(\w+\.boolAttr\(\w+,"val",!0\))\?"line-through":"none";break;/;
  if (!reStrike.test(src)) throw new Error("łatka strike: wzorzec nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reStrike, (_, e, on) => { const d = `${e}["text-decoration"]`; return `case"strike":${d}=${on}?(/underline/.test(${d})?${d}.replace(/underline(?! line)/,"underline line-through"):"line-through"):/underline/.test(${d})?${d}.replace(" line-through",""):"none";break;`; });
  const reU = /case"u":this\.parseUnderline\((\w+),(\w+)\);break;/;
  if (!reU.test(src)) throw new Error("łatka strike + u: wzorzec nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reU, (_, k, e) => { const d = `${e}["text-decoration"]`; return `case"u":{var __s=/line-through/.test(${d});this.parseUnderline(${k},${e}),__s&&(${d}=/underline/.test(${d})?${d}.replace(/underline(?! line)/,"underline line-through"):"line-through");break}`; });
  console.log("  ✅  łatka: podkreślenie razem z przekreśleniem");
  // 34) Wyróżnienie (w:highlight): docx-preview wstawiał nazwę Worda jako kolor CSS, a „green” to w CSS inna zieleń
  //     i „darkYellow” nie istnieje. Kolor Worda daje wordHighlightCss (app/docx-run-styles.js).
  //     „none” nie rusza tła, bo wcześniejsze cieniowanie (w:shd) ma zostać.
  const reHl = /case"highlight":(\w+)\["background-color"\]=(\w+\.colorAttr\(\w+,"val",null,\w+\.highlight\));break;/;
  if (!reHl.test(src)) throw new Error("łatka wyróżnienia: wzorzec nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reHl, (_, e, val) => `case"highlight":{var __h=${val};/^#?none$/.test(__h)||(${e}["background-color"]=window.wordHighlightCss?.(__h)??__h);break}`);
  console.log("  ✅  łatka: kolory wyróżnienia jak w Wordzie");
  // 35) Wyróżnienie i cieniowanie (w:shd) w jednym fragmencie: oba szły do background-color i wygrywało późniejsze
  //     cieniowanie (także „auto”), a w Wordzie zakreślacz leży na wierzchu. Po edycji akapitu ginął też z pliku.
  const reShd = /case"shd":(\w+)\["background-color"\]=(\w+\.colorAttr\(\w+,"fill",null,\w+\.shd\));break;/;
  if (!reShd.test(src)) throw new Error("łatka wyróżnienie + cieniowanie: wzorzec nie pasuje (nowa wersja docx-preview?)");
  src = src.replace(reShd, (_, e, val) => `case"shd":/^var\\(--hl-/.test(${e}["background-color"])||(${e}["background-color"]=${val});break;`);
  console.log("  ✅  łatka: wyróżnienie nad cieniowaniem");

  fs.writeFileSync(OUT, src);
}

// pdf.js (konwersja PDF → DOCX): moduł główny + worker + wasm (obrazy JPEG2000/JBIG2, profile
// kolorów) + cmapy (PDF-y z tekstem CJK). Wszystko lokalnie — plik nie wychodzi z urządzenia.
function vendorPdfjs() {
  const SRC = path.join(ROOT, "node_modules", "pdfjs-dist");
  if (!fs.existsSync(SRC)) {
    console.warn("⚠️  pdfjs-dist not installed — run npm install first");
    return;
  }
  const OUT_DIR = path.join(ROOT, "lib", "pdfjs");
  fs.rmSync(OUT_DIR, { recursive: true, force: true });
  fs.mkdirSync(path.join(OUT_DIR, "wasm"), { recursive: true });
  fs.mkdirSync(path.join(OUT_DIR, "cmaps"), { recursive: true });
  for (const f of ["pdf.min.mjs", "pdf.worker.min.mjs"]) fs.copyFileSync(path.join(SRC, "build", f), path.join(OUT_DIR, f));
  for (const f of ["jbig2.wasm", "openjpeg.wasm", "qcms_bg.wasm", "jbig2_nowasm_fallback.js", "openjpeg_nowasm_fallback.js"]) {
    const from = path.join(SRC, "wasm", f);
    if (fs.existsSync(from)) fs.copyFileSync(from, path.join(OUT_DIR, "wasm", f));
  }
  for (const f of fs.readdirSync(path.join(SRC, "cmaps"))) fs.copyFileSync(path.join(SRC, "cmaps", f), path.join(OUT_DIR, "cmaps", f));
  fs.copyFileSync(path.join(SRC, "LICENSE"), path.join(OUT_DIR, "LICENSE"));
  const ver = JSON.parse(fs.readFileSync(path.join(SRC, "package.json"), "utf8")).version;
  fs.writeFileSync(path.join(OUT_DIR, "VERSION"), ver + "\n");
  console.log(`✅  lib/pdfjs (pdf.js ${ver})`);
}

// tesseract.js (rozpoznawanie tekstu na skanach, PDF → DOCX): skrypt główny, worker, rdzeń wasm
// (SIMD + zwykły, wariant LSTM) i dane języka polskiego. Ładowane dopiero przy pierwszym skanie.
function vendorTesseract() {
  const T = path.join(ROOT, "node_modules", "tesseract.js");
  const CORE = path.join(ROOT, "node_modules", "tesseract.js-core");
  const POL = path.join(ROOT, "node_modules", "@tesseract.js-data", "pol", "4.0.0_best_int", "pol.traineddata.gz");
  if (!fs.existsSync(T) || !fs.existsSync(CORE) || !fs.existsSync(POL)) {
    console.warn("⚠️  tesseract.js / dane pol nie zainstalowane — run npm install first");
    return;
  }
  const OUT_DIR = path.join(ROOT, "lib", "tesseract");
  fs.rmSync(OUT_DIR, { recursive: true, force: true });
  fs.mkdirSync(path.join(OUT_DIR, "lang"), { recursive: true });
  fs.copyFileSync(path.join(T, "dist", "tesseract.min.js"), path.join(OUT_DIR, "tesseract.min.js"));
  fs.copyFileSync(path.join(T, "dist", "worker.min.js"), path.join(OUT_DIR, "worker.min.js"));
  for (const f of ["tesseract-core-simd-lstm.js", "tesseract-core-simd-lstm.wasm", "tesseract-core-lstm.js", "tesseract-core-lstm.wasm"]) {
    // obok worker.min.js: rdzeń szuka swojego .wasm względem adresu workera
    fs.copyFileSync(path.join(CORE, f), path.join(OUT_DIR, f));
  }
  fs.copyFileSync(POL, path.join(OUT_DIR, "lang", "pol.traineddata.gz"));
  fs.copyFileSync(path.join(T, "LICENSE.md"), path.join(OUT_DIR, "LICENSE.md"));
  const ver = JSON.parse(fs.readFileSync(path.join(T, "package.json"), "utf8")).version;
  fs.writeFileSync(path.join(OUT_DIR, "VERSION"), `tesseract.js ${ver}, dane pol 4.0.0_best_int\n`);
  console.log(`✅  lib/tesseract (tesseract.js ${ver})`);
}

// Transformers.js (workery AI: local-ai-worker.js, semantic-search-worker.js) — jeden moduł ESM
// z onnxruntime-web/webgpu w środku + silnik wasm obok. Dawniej import z esm.sh (kod z CDN bez
// sprawdzenia treści, dostęp do IndexedDB aplikacji; audyt bezpieczeństwa 6.11), a wasm z jsdelivr.
// Kopia 1:1 trafia do sheet-workbench-pwa/lib/transformers (tam bez node_modules).
async function vendorTransformers() {
  const T = path.join(ROOT, "node_modules", "@huggingface", "transformers");
  const ORT = path.join(ROOT, "node_modules", "onnxruntime-web");
  if (!fs.existsSync(T) || !fs.existsSync(ORT)) {
    console.warn("⚠️  @huggingface/transformers / onnxruntime-web nie zainstalowane — run npm install first");
    return;
  }
  const OUT_DIR = path.join(ROOT, "lib", "transformers");
  fs.rmSync(OUT_DIR, { recursive: true, force: true });
  fs.mkdirSync(OUT_DIR, { recursive: true });
  const esbuild = await import("esbuild");
  await esbuild.build({
    entryPoints: [path.join(T, "dist", "transformers.web.js")],
    outfile: path.join(OUT_DIR, "transformers.min.mjs"),
    bundle: true, format: "esm", minify: true, platform: "browser", target: "es2022", legalComments: "none", logLevel: "warning",
  });
  // GitHub push protection brał nazwę klasy (32 litery/cyfry tuż po „mistral”) za klucz API
  // Mistrala i blokował push — dzielimy napis na dwa (ta sama wartość, inny zapis)
  const BUNDLE = path.join(OUT_DIR, "transformers.min.mjs");
  let js = fs.readFileSync(BUNDLE, "utf8");
  js = js.replace(/(?<=[{,])Mistral3ForConditionalGeneration:/g, '["Mistral3For"+"ConditionalGeneration"]:')
    .replace(/"Mistral3ForConditionalGeneration"/g, '"Mistral3For"+"ConditionalGeneration"');
  if (/mistral.{0,40}?\b[A-Za-z0-9]{32}\b/i.test(js.split("\n").slice(0, -1).join("\n"))) throw new Error("lib/transformers: napis wygląda jak klucz API — GitHub zablokuje push");
  fs.writeFileSync(BUNDLE, js);
  // wasm z WebGPU (asyncify) — ścieżki ustawia worker (env.backends.onnx.wasm.wasmPaths)
  for (const f of ["ort-wasm-simd-threaded.asyncify.mjs", "ort-wasm-simd-threaded.asyncify.wasm"]) {
    fs.copyFileSync(path.join(ORT, "dist", f), path.join(OUT_DIR, f));
  }
  fs.copyFileSync(path.join(T, "LICENSE"), path.join(OUT_DIR, "LICENSE"));
  const tv = JSON.parse(fs.readFileSync(path.join(T, "package.json"), "utf8")).version;
  const ov = JSON.parse(fs.readFileSync(path.join(ORT, "package.json"), "utf8")).version;
  fs.writeFileSync(path.join(OUT_DIR, "VERSION"), `@huggingface/transformers ${tv}, onnxruntime-web ${ov}\n`);
  console.log(`✅  lib/transformers (transformers ${tv}, onnxruntime-web ${ov})`);
}

main().then(vendorPdfjs).then(vendorTesseract).then(vendorTransformers).catch((err) => {
  console.error("❌  vendor-libs failed:", err.message || err);
  process.exit(1);
});
