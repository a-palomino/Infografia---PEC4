const XLSX = require("xlsx");

const archivoEntrada = "Dataset_PAC4_InfyViz.xlsx";
const archivoSalida = "Dataset_PAC4_InfyViz_limpio.xlsx";

const libro = XLSX.readFile(archivoEntrada);
const nombreHoja = libro.SheetNames[0];
const hoja = libro.Sheets[nombreHoja];

// Convierte la hoja en filas de valores; la primera fila se toma como encabezado.
const filas = XLSX.utils.sheet_to_json(hoja, {
  header: 1,
  defval: null,
  raw: true,
});

if (filas.length === 0) {
  throw new Error("La hoja está vacía.");
}

const encabezado = filas[0];
const datos = filas.slice(1);
const columnasMetricas = [3, 4, 5, 6, 7, 8]; // co2, co2_per_capita, share_global_co2, co2_per_gdp, population, gdp

// Los valores numéricos de Excel llegan como number; también admite
// cadenas numéricas (por ejemplo, "12.5") si el archivo las contiene.
function esFloatValido(valor) {
  if (typeof valor === "number") {
    return Number.isFinite(valor);
  }

  if (typeof valor === "string" && valor.trim() !== "") {
    return Number.isFinite(Number(valor.trim()));
  }

  return false;
}

let valoresNegativosCorregidos = 0;
let porcentajesGlobalesCorregidos = 0;

const limpios = datos
  .filter((fila) => {
    const iso = fila[0];
    const year = fila[2];
    const co2 = fila[3];
    const co2PerCapita = fila[4];

    // Acepta años enteros de cuatro cifras, por ejemplo 1990 o "1990".
    const yearValido =
      (typeof year === "number" &&
        Number.isInteger(year) &&
        year >= 1000 &&
        year <= 2026) ||
      (typeof year === "string" && /^\d{4}$/.test(year.trim()));
    const isoCompleto = iso !== null && String(iso).trim() !== "";
    const co2Valido = esFloatValido(co2);
    const co2PerCapitaValido = esFloatValido(co2PerCapita);

    return isoCompleto && yearValido && co2Valido && co2PerCapitaValido;
  })
  .map((fila) => {
    const filaCorregida = [...fila];
    for (const indice of columnasMetricas) {
      const valor = filaCorregida[indice];
      if (typeof valor === "number" && Number.isFinite(valor) && valor < 0) {
        filaCorregida[indice] = 0;
        valoresNegativosCorregidos += 1;
      } else if (typeof valor === "string" && valor.trim() !== "") {
        const numero = Number(valor.trim());
        if (Number.isFinite(numero) && numero < 0) {
          filaCorregida[indice] = 0;
          valoresNegativosCorregidos += 1;
        }
      }
    }

    // Un país no puede representar más del 100 % del total global.
    const shareGlobal = filaCorregida[5];
    const shareGlobalNumerico =
      typeof shareGlobal === "number"
        ? shareGlobal
        : typeof shareGlobal === "string" && shareGlobal.trim() !== ""
          ? Number(shareGlobal.trim())
          : NaN;
    if (Number.isFinite(shareGlobalNumerico) && shareGlobalNumerico > 100) {
      filaCorregida[5] = 0;
      porcentajesGlobalesCorregidos += 1;
    }
    return filaCorregida;
  })
  // Orden alfabético por ISO code, primera columna.
  .sort((a, b) =>
    String(a[0] ?? "").localeCompare(String(b[0] ?? ""), "en", {
      sensitivity: "base",
    })
  );

const hojaLimpia = XLSX.utils.aoa_to_sheet([encabezado, ...limpios]);
libro.Sheets[nombreHoja] = hojaLimpia;
XLSX.writeFile(libro, archivoSalida);

console.log(`Filas originales: ${datos.length}`);
console.log(`Filas conservadas: ${limpios.length}`);
console.log(`Valores negativos convertidos a 0: ${valoresNegativosCorregidos}`);
console.log(`Porcentajes globales mayores de 100 convertidos a 0: ${porcentajesGlobalesCorregidos}`);
console.log(`Archivo generado: ${archivoSalida}`);
