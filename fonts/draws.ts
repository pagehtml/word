// Apart from fonts.ts, so that a checker can ask it without HarfBuzz.

/**
 * Does a font with these characters draw this one? HarfBuzz draws two kinds without a glyph of
 * their own, and so do the browsers: a no-break hyphen as the hyphen, and a space of another
 * width (U+2000 to U+200A, U+202F, U+205F) as the font's space, made that wide.
 */
export const draws = (covers: { has(cp: number): boolean }, cp: number): boolean =>
  covers.has(cp) || (cp === 0x2011 ? covers.has(0x2010) : ((cp >= 0x2000 && cp <= 0x200a) || cp === 0x202f || cp === 0x205f) && covers.has(0x20));
