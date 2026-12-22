// Portugal's 18 districts + the two autonomous regions, and a district
// SUGGESTED from a postcode's first 4 digits (CP4). The CTT ranges follow the
// districts only roughly -- a municipality on a border can fall in its
// neighbour's range -- so the form shows it as a suggestion that can be
// changed. Phase 2 adds the map's SVG paths to this file.
export const PT_DISTRICTS = [
  "Aveiro", "Beja", "Braga", "Bragança", "Castelo Branco", "Coimbra", "Évora", "Faro", "Guarda", "Leiria",
  "Lisboa", "Portalegre", "Porto", "Santarém", "Setúbal", "Viana do Castelo", "Vila Real", "Viseu", "Madeira", "Açores",
];

// [from, to, district] -- the first matching range wins, so the narrow
// exceptions come before the wide ones.
const CP4_RANGES = [
  // Lisboa district reaching into the 25xx (Oeste) range.
  [2530, 2539, "Lisboa"], [2550, 2599, "Lisboa"],
  [2500, 2549, "Leiria"],
  // Ourém is Santarém.
  [2490, 2499, "Santarém"],
  [2400, 2489, "Leiria"],
  [2000, 2399, "Santarém"],
  [1000, 1999, "Lisboa"], [2600, 2799, "Lisboa"],
  [2800, 2999, "Setúbal"],
  [3100, 3199, "Leiria"], [3240, 3289, "Leiria"],
  [3430, 3499, "Viseu"],
  [3000, 3099, "Coimbra"], [3200, 3239, "Coimbra"], [3290, 3429, "Coimbra"],
  [3500, 3699, "Viseu"],
  [3700, 3899, "Aveiro"],
  [4500, 4549, "Aveiro"], [4550, 4559, "Aveiro"],
  [4000, 4499, "Porto"], [4560, 4699, "Porto"],
  [4700, 4899, "Braga"],
  [4900, 4999, "Viana do Castelo"],
  [5100, 5149, "Viseu"], [5150, 5199, "Guarda"],
  [5200, 5399, "Bragança"],
  [5000, 5099, "Vila Real"], [5400, 5499, "Vila Real"],
  [6000, 6299, "Castelo Branco"],
  [6300, 6499, "Guarda"],
  [7000, 7299, "Évora"],
  [7300, 7499, "Portalegre"],
  [7500, 7599, "Setúbal"],
  [7600, 7999, "Beja"],
  [8000, 8999, "Faro"],
  [9000, 9399, "Madeira"],
  [9500, 9999, "Açores"],
];

// "2670-123" / "2670" -> its district ("" when unknown).
export function ptDistrictForPostcode(postcode) {
  const match = String(postcode || "").trim().match(/^(\d{4})/);
  if (!match) return "";
  const cp4 = Number(match[1]);
  return CP4_RANGES.find(([from, to]) => cp4 >= from && cp4 <= to)?.[2] || "";
}

// Portuguese NIF: 9 digits, the last a mod-11 check digit (same rule as the server).
export function validPtNif(value) {
  const digits = String(value || "").replace(/\s+/g, "");
  if (!/^\d{9}$/.test(digits)) return false;
  let sum = 0;
  for (let index = 0; index < 8; index += 1) sum += Number(digits[index]) * (9 - index);
  const rest = 11 - (sum % 11);
  return (rest >= 10 ? 0 : rest) === Number(digits[8]);
}

// IBAN: mod 97 = 1 (same rule as the server).
export function validIban(value) {
  const iban = String(value || "").replace(/\s+/g, "").toUpperCase();
  if (!/^[A-Z]{2}\d{2}[A-Z0-9]{10,30}$/.test(iban)) return false;
  const moved = `${iban.slice(4)}${iban.slice(0, 4)}`.replace(/[A-Z]/g, (letter) => String(letter.charCodeAt(0) - 55));
  let rest = 0;
  for (const digit of moved) rest = (rest * 10 + Number(digit)) % 97;
  return rest === 1;
}
