//Este script nos permite usar el dataset limpio con Plotty.js
(() => {
  const file = "Dataset_PAC4_InfyViz_limpio.xlsx";
  const yearSelect = document.getElementById("year");
  const metricSelect = document.getElementById("metric");
  const status = document.getElementById("status");
  const plot = document.getElementById("co2-map");
  let records = [];

  function render() {
    const year = Number(yearSelect.value);
    const metric = metricSelect.value;
    const rows = records.filter((row) => row.year === year);
    const isPerCapita = metric === "co2_per_capita";
    const values = rows.map((row) => row[metric]);

    Plotly.react(plot, [{
      type: "choropleth",
      locationmode: "ISO-3",
      locations: rows.map((row) => row.iso_code),
      z: values,
      text: rows.map((row) => row.country),
      customdata: rows.map((row) => [row.country, row.co2, row.co2_per_capita]),
      // Valores bajos en amarillo claro y altos en rojo intenso.
      colorscale: [
        [0, "#fff7bc"],
        [0.35, "#fec44f"],
        [0.65, "#fe9929"],
        [0.85, "#ec7014"],
        [1, "#b30000"],
      ],
      colorbar: { title: isPerCapita ? "t CO₂ / persona" : "Mt CO₂", thickness: 14 },
      hovertemplate: isPerCapita
        ? "<b>%{customdata[0]}</b><br>Por habitante: %{customdata[2]:,.2f} t CO₂<extra></extra>"
        : "<b>%{customdata[0]}</b><br>Emisiones: %{customdata[1]:,.2f} Mt CO₂<extra></extra>",
      marker: { line: { color: "#ffffff", width: 0.35 } },
    }], {
      margin: { t: 8, r: 8, b: 8, l: 8 },
      paper_bgcolor: "#ffffff",
      plot_bgcolor: "#ffffff",
      geo: {
        projection: { type: "natural earth" },
        showframe: false,
        showcoastlines: true,
        coastlinecolor: "#cbd5c1",
        showocean: true,
        oceancolor: "#f1f5f2",
        showland: true,
        landcolor: "#e7ece5",
        bgcolor: "#ffffff",
      },
    }, { responsive: true, displaylogo: false });

    status.textContent = `${rows.length} países con datos en ${year}.`;
  }

  //Cargamos el archivo y ponemos los valores en el mapa
  async function loadData() {
    try {
      const response = await fetch(file);
      if (!response.ok) throw new Error(`No se pudo abrir ${file} (${response.status}).`);
      const workbook = XLSX.read(await response.arrayBuffer(), { type: "array" });
      const sheet = workbook.Sheets.Dades || workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: null });

      records = rows.filter((row) =>
        typeof row.iso_code === "string" && /^[A-Z]{3}$/.test(row.iso_code) &&
        Number.isInteger(row.year) && Number.isFinite(row.co2) && Number.isFinite(row.co2_per_capita)
      );
      const years = [...new Set(records.map((row) => row.year))].sort((a, b) => a - b);
      yearSelect.replaceChildren(...years.map((year) => {
        const option = document.createElement("option");
        option.value = year;
        option.textContent = year;
        return option;
      }));
      yearSelect.value = Math.max(...years);
      yearSelect.disabled = false;
      metricSelect.disabled = false;
      render();
    } catch (error) {
      status.classList.add("error");
    }
  }

  yearSelect.addEventListener("change", render);
  metricSelect.addEventListener("change", render);
  loadData();
})();
