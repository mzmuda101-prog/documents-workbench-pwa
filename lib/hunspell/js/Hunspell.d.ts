// Typy tylko tego, czego używa app/spell-worker.js; dzięki temu `npm run check` nie sprawdza cudzej biblioteki.
export interface Hunspell {
  testSpelling(word: string): boolean;
  getSpellingSuggestions(word: string): string[];
}
export function createHunspellFromStrings(affixes: string, dictionary: string, key?: string): Promise<Hunspell>;
