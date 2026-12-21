// Deklaracje dla `npm run check` (TypeScript sprawdza JS, nic nie trafia do apki).
// shortcut: moduły dzielą się przez window.* i biblioteki z <script> bez typów, więc są `any`;
// gdy jakiś moduł dostanie typy, dopisz go tu konkretnie.
interface Window { [key: string]: any }
interface Navigator {
  deviceMemory?: number;
  connection?: { saveData?: boolean; effectiveType?: string };
  standalone?: boolean;
  userAgentData?: { platform?: string };
}
interface Document {
  webkitFullscreenEnabled?: boolean;
  webkitFullscreenElement?: Element | null;
  webkitExitFullscreen?: () => Promise<void> | void;
}
interface HTMLElement {
  webkitRequestFullscreen?: () => Promise<void> | void;
}
interface Element {
  __dwbAnchorP?: HTMLElement | null;
  __dwbAnchorEl?: HTMLElement | null;
  __dwbBaseTop?: number;
  __dwbPageY?: number;
}
interface File {
  _photos?: File[];
}
declare var XLSX: any;
declare var JSZip: any;
declare var LanguageModel: any;

// Szybkie koło poleceń (app/quick-wheel.js, wspólny plik z Sheet Workbench)
declare const SwbQuickWheel: any;
