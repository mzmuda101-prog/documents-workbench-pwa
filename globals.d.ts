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
  __tb?: any;
  __tbAnchor?: Element | null;
}
// createTreeWalker z SHOW_TEXT: kroki zwracają węzły tekstu, ale currentNode zaczyna od korzenia i bywa elementem.
interface TextWalker extends TreeWalker {
  nextNode(): Text | null;
  previousNode(): Text | null;
}
interface Document {
  createTreeWalker(root: Node, whatToShow: 0x4, filter?: { acceptNode(node: Text): number } | ((node: Text) => number) | null): TextWalker;
}
// Service worker (sw.js): lib „WebWorker” kłóci się z „DOM”, więc tylko to, czego używamy.
interface ExtendableEvent extends Event { waitUntil(promise: Promise<any>): void }
interface FetchEvent extends ExtendableEvent { request: Request; respondWith(response: Response | Promise<Response>): void }
interface File {
  _photos?: File[];
}
declare var XLSX: any;
declare var JSZip: any;
declare var LanguageModel: any;

// Szybkie koło poleceń (app/quick-wheel.js, wspólny plik z Sheet Workbench)
declare var SwbQuickWheel: any;
declare function expandSnippetAtCaret(p: any, sn: any, deleteLen?: number, trailing?: string, lead?: string): Promise<any>;
