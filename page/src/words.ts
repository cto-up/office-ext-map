/** To compare words however they are typed: without accents or capitals. */
export const plain = (s: string) =>
  s.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();
