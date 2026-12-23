// Portugal + Spain for Sales manager › Customers: where a customer is, from
// its postcode -- a Spanish postcode's first two digits are its province
// (01-52), a Portuguese one's first four digits its district (CTT ranges,
// pt-districts.js). Each province / district is drawn at its capital; the
// coastline is a light outline (not to survey precision), enough to see
// where the customers are.
import { ptDistrictForPostcode } from "./pt-districts.js";

// [code, name, lat, lon, extra names found in Connect's "Plaats"]
export const ES_PROVINCES = [
  ["01", "Álava", 42.85, -2.67, ["ALAVA", "ARABA", "VITORIA"]],
  ["02", "Albacete", 38.99, -1.86, []],
  ["03", "Alicante", 38.35, -0.48, ["ALACANT"]],
  ["04", "Almería", 36.84, -2.46, []],
  ["05", "Ávila", 40.66, -4.70, []],
  ["06", "Badajoz", 38.88, -6.97, []],
  ["07", "Baleares", 39.57, 2.65, ["MALLORCA", "PALMA", "IBIZA", "MENORCA", "BALEARS"]],
  ["08", "Barcelona", 41.39, 2.17, []],
  ["09", "Burgos", 42.34, -3.70, []],
  ["10", "Cáceres", 39.47, -6.37, []],
  ["11", "Cádiz", 36.53, -6.29, []],
  ["12", "Castellón", 39.99, -0.05, ["CASTELLO"]],
  ["13", "Ciudad Real", 38.99, -3.93, []],
  ["14", "Córdoba", 37.89, -4.78, []],
  ["15", "A Coruña", 43.36, -8.41, ["CORUNA", "LA CORUNA", "SANTIAGO DE COMPOSTELA", "FERROL"]],
  ["16", "Cuenca", 40.07, -2.13, []],
  ["17", "Girona", 41.98, 2.82, ["GERONA"]],
  ["18", "Granada", 37.18, -3.60, []],
  ["19", "Guadalajara", 40.63, -3.17, []],
  ["20", "Gipuzkoa", 43.32, -1.98, ["GUIPUZCOA", "SAN SEBASTIAN", "DONOSTIA"]],
  ["21", "Huelva", 37.26, -6.95, []],
  ["22", "Huesca", 42.14, -0.41, []],
  ["23", "Jaén", 37.77, -3.79, []],
  ["24", "León", 42.60, -5.57, []],
  ["25", "Lleida", 41.62, 0.62, ["LERIDA"]],
  ["26", "La Rioja", 42.47, -2.45, ["LOGRONO", "RIOJA"]],
  ["27", "Lugo", 43.01, -7.56, []],
  ["28", "Madrid", 40.42, -3.70, []],
  ["29", "Málaga", 36.72, -4.42, []],
  ["30", "Murcia", 37.99, -1.13, []],
  ["31", "Navarra", 42.81, -1.64, ["PAMPLONA", "NAFARROA"]],
  ["32", "Ourense", 42.34, -7.86, ["ORENSE"]],
  ["33", "Asturias", 43.36, -5.85, ["OVIEDO", "GIJON"]],
  ["34", "Palencia", 42.01, -4.53, []],
  ["35", "Las Palmas", 28.12, -15.43, ["GRAN CANARIA", "LANZAROTE", "FUERTEVENTURA"]],
  ["36", "Pontevedra", 42.43, -8.64, ["VIGO"]],
  ["37", "Salamanca", 40.97, -5.66, []],
  ["38", "Santa Cruz de Tenerife", 28.46, -16.25, ["TENERIFE"]],
  ["39", "Cantabria", 43.46, -3.80, ["SANTANDER"]],
  ["40", "Segovia", 40.95, -4.12, []],
  ["41", "Sevilla", 37.39, -5.98, []],
  ["42", "Soria", 41.76, -2.46, []],
  ["43", "Tarragona", 41.12, 1.25, []],
  ["44", "Teruel", 40.34, -1.11, []],
  ["45", "Toledo", 39.86, -4.03, []],
  ["46", "Valencia", 39.47, -0.38, []],
  ["47", "Valladolid", 41.65, -4.72, []],
  ["48", "Bizkaia", 43.26, -2.93, ["VIZCAYA", "BILBAO"]],
  ["49", "Zamora", 41.50, -5.75, []],
  ["50", "Zaragoza", 41.65, -0.88, []],
  ["51", "Ceuta", 35.89, -5.32, []],
  ["52", "Melilla", 35.29, -2.94, []],
];

// District capitals (same names as PT_DISTRICTS).
export const PT_DISTRICT_PLACES = {
  "Aveiro": [40.64, -8.65], "Beja": [38.02, -7.86], "Braga": [41.55, -8.42], "Bragança": [41.81, -6.76],
  "Castelo Branco": [39.82, -7.49], "Coimbra": [40.21, -8.43], "Évora": [38.57, -7.91], "Faro": [37.02, -7.93],
  "Guarda": [40.54, -7.27], "Leiria": [39.74, -8.81], "Lisboa": [38.72, -9.14], "Portalegre": [39.29, -7.43],
  "Porto": [41.15, -8.61], "Santarém": [39.24, -8.69], "Setúbal": [38.52, -8.89], "Viana do Castelo": [41.69, -8.83],
  "Vila Real": [41.30, -7.74], "Viseu": [40.66, -7.91], "Madeira": [32.65, -16.91], "Açores": [37.74, -25.67],
};

const plain = (value) => String(value || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toUpperCase();

// The province / district of a customer: { country, key, name, lat, lon, how }
// or null. The postcode first; else a province / district name in the place.
export function locateCustomer({ country, postcode, city, address }) {
  const where = plain(`${city || ""} ${address || ""}`);
  if (country === "ES") {
    const digits = String(postcode || "").replace(/\D+/g, "");
    let code = "";
    // A 5-digit postcode; Excel drops the leading 0 (6131 = 06131); "CP 0613"
    // is cut, but its first two digits are still the province.
    if (digits.length >= 5) code = digits.slice(0, 2);
    else if (digits.length === 4) code = digits.startsWith("0") ? digits.slice(0, 2) : `0${digits[0]}`;
    let province = ES_PROVINCES.find(([key]) => key === code);
    let how = "postcode";
    if (!province) {
      how = "place";
      province = ES_PROVINCES.find(([, name, , , extra]) => [name, ...extra].some((entry) => new RegExp(`\\b${plain(entry)}\\b`).test(where)));
    }
    return province ? { country, key: `ES-${province[0]}`, name: province[1], lat: province[2], lon: province[3], how } : null;
  }
  if (country === "PT") {
    let district = ptDistrictForPostcode(String(postcode || "").trim());
    let how = "postcode";
    if (!district) {
      how = "place";
      district = Object.keys(PT_DISTRICT_PLACES).find((name) => new RegExp(`\\b${plain(name)}\\b`).test(where)) || "";
    }
    const place = PT_DISTRICT_PLACES[district];
    return place ? { country, key: `PT-${district}`, name: district, lat: place[0], lon: place[1], how } : null;
  }
  return null;
}

// The mainland + Balearics outline as [lat, lon] rings, and the PT / ES
// border as a line.
export const IBERIA_OUTLINE = [
  [42.88, -9.27], [43.20, -9.0], [43.37, -8.40], [43.60, -8.10], [43.77, -7.87], [43.54, -7.04], [43.56, -6.20], [43.55, -5.66],
  [43.47, -4.50], [43.46, -3.80], [43.38, -3.20], [43.35, -2.95], [43.40, -2.50], [43.32, -1.98], [43.37, -1.78], [43.05, -1.30],
  [43.00, -0.70], [42.80, 0.00], [42.70, 0.70], [42.60, 1.40], [42.45, 1.80], [42.48, 2.60], [42.43, 3.17], [42.32, 3.32],
  [42.10, 3.20], [41.80, 3.05], [41.50, 2.50], [41.38, 2.18], [41.25, 1.80], [41.10, 1.25], [40.90, 0.95], [40.72, 0.87],
  [40.55, 0.55], [40.25, 0.30], [39.98, 0.03], [39.70, -0.20], [39.47, -0.33], [39.20, -0.25], [38.95, 0.05], [38.73, 0.23],
  [38.50, -0.20], [38.34, -0.48], [38.10, -0.65], [37.85, -0.75], [37.63, -0.69], [37.57, -1.00], [37.40, -1.60], [37.00, -1.90],
  [36.72, -2.19], [36.83, -2.46], [36.75, -3.00], [36.72, -3.52], [36.75, -4.00], [36.72, -4.42], [36.50, -4.90], [36.30, -5.20],
  [36.13, -5.35], [36.01, -5.60], [36.20, -5.95], [36.53, -6.29], [36.78, -6.40], [37.05, -6.80], [37.20, -6.95], [37.20, -7.40],
  [37.10, -7.70], [37.00, -7.93], [37.10, -8.40], [37.02, -8.95], [37.40, -8.82], [37.95, -8.87], [38.30, -8.75], [38.48, -8.90],
  [38.42, -9.21], [38.65, -9.25], [38.78, -9.50], [39.00, -9.42], [39.36, -9.40], [39.60, -9.07], [39.90, -8.95], [40.15, -8.87],
  [40.64, -8.75], [41.15, -8.67], [41.50, -8.79], [41.69, -8.85], [41.87, -8.87], [42.10, -8.85], [42.24, -8.72], [42.40, -8.90],
  [42.60, -9.05], [42.75, -9.10],
];
export const IBERIA_ISLANDS = [
  [[39.95, 3.15], [39.85, 3.45], [39.55, 3.40], [39.35, 3.05], [39.50, 2.70], [39.57, 2.38], [39.80, 2.60], [39.92, 2.95]],
  [[40.05, 3.83], [40.05, 4.30], [39.85, 4.30], [39.95, 3.83]],
  [[39.10, 1.40], [39.05, 1.60], [38.85, 1.55], [38.90, 1.25]],
];
export const PT_ES_BORDER = [
  [41.87, -8.87], [42.05, -8.60], [42.05, -8.20], [41.90, -7.90], [41.95, -7.40], [41.85, -7.20], [41.95, -6.90], [41.98, -6.55],
  [41.67, -6.25], [41.45, -6.40], [41.05, -6.90], [40.80, -6.85], [40.35, -6.85], [40.05, -6.95], [39.66, -7.53], [39.40, -7.30],
  [39.05, -7.00], [38.88, -7.15], [38.45, -7.30], [38.20, -6.95], [37.95, -7.25], [37.55, -7.50], [37.20, -7.40],
];

// The district (PT) / province (ES) whose capital is nearest to a point --
// for a possible customer from OpenStreetMap that has no postcode.
export function nearestArea(country, lat, lon) {
  if (!Number.isFinite(lat) || !Number.isFinite(lon)) return null;
  const places = country === "ES"
    ? ES_PROVINCES.map(([code, name, placeLat, placeLon]) => ({ key: `ES-${code}`, name, lat: placeLat, lon: placeLon }))
    : Object.entries(PT_DISTRICT_PLACES).map(([name, [placeLat, placeLon]]) => ({ key: `PT-${name}`, name, lat: placeLat, lon: placeLon }));
  let best = null;
  for (const place of places) {
    const distance = (place.lat - lat) ** 2 + ((place.lon - lon) * Math.cos((lat * Math.PI) / 180)) ** 2;
    if (!best || distance < best.distance) best = { ...place, distance };
  }
  return best ? { country, key: best.key, name: best.name, lat: best.lat, lon: best.lon, how: "position" } : null;
}
