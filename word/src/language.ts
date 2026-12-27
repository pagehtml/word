/** The language that most of the letters are of. A Word file says one for its spelling checker, and often wrongly. */
export function languageOf(text: string): string {
  const n = (re: RegExp) => (text.match(re) ?? []).length, he = n(/[\u05d0-\u05ea]/g), ar = n(/[\u0620-\u064a]/g), latin = n(/[A-Za-z]/g);
  const east = n(/[\u3400-\u9fff]/g), kana = n(/[\u3041-\u30ff]/g), hangul = n(/[\uac00-\ud7a3]/g), most = Math.max(he, ar, latin, east + kana, hangul);
  if (!most) return 'en';
  return most === he ? 'he' : most === ar ? 'ar' : most === latin ? 'en' : most === hangul ? 'ko' : kana ? 'ja' : 'zh';
}
