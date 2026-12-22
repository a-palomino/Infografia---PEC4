//Este script nos permite usar el dataset limpio con Plotty.js
// Usamos una función de flecha para cargar todo el contenido de los gráficos y sus eventos
(() => {
  const file = "Dataset_PAC4_InfyViz_limpio.xlsx";
  const yearSelect = document.getElementById("year");
  const metricSelect = document.getElementById("metric");
  const status = document.getElementById("status");
  const plot = document.getElementById("co2-map");
  const countrySelect = document.getElementById("country");
  const trendMetricSelect = document.getElementById("trend-metric");
  const trendPlot = document.getElementById("co2-trend");
  const trendStatus = document.getElementById("trend-status");
  let records = [];

  const metricInfo = {
    co2: { label: "Emisiones", unit: "Mt CO₂", format: ",.2f" },
    co2_per_capita: { label: "Por habitante", unit: "t CO₂/persona", format: ",.2f" },
    share_global_co2: { label: "Parte del CO₂ global", unit: "%", format: ",.2f" },
    co2_per_gdp: { label: "CO₂ por unidad de PIB", unit: "kg CO₂/$", format: ",.4f" },
    population: { label: "Población", unit: "personas", format: ",.0f" },
    gdp: { label: "PIB real", unit: "dólares internacionales (PPA)", format: ",.0f" },
  };

  function render() {
    const year = Number(yearSelect.value);
    const metric = metricSelect.value;
    const rows = records.filter((row) => row.year === year);
    const info = metricInfo[metric];
    const metricRows = rows.filter((row) => Number.isFinite(row[metric]));

    Plotly.react(plot, [{
      type: "choropleth",
      locationmode: "ISO-3",
      locations: metricRows.map((row) => row.iso_code),
      z: metricRows.map((row) => row[metric]),
      text: metricRows.map((row) => row.country),
      customdata: metricRows.map((row) => [row.country, row[metric]]),
      // Valores bajos en amarillo claro y altos en rojo intenso.
      colorscale: [
        [0, "#fff7bc"],
        [0.35, "#fec44f"],
        [0.65, "#fe9929"],
        [0.85, "#ec7014"],
        [1, "#b30000"],
      ],
      colorbar: { title: info.unit, thickness: 14 },
      hovertemplate: `<b>%{customdata[0]}</b><br>${info.label}: %{customdata[1]:${info.format}} ${info.unit}<extra></extra>`,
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

    status.textContent = `${metricRows.length} países con datos para ${info.label.toLowerCase()} en ${year}.`;
    renderTrend(trendMetricSelect.value, metricInfo[trendMetricSelect.value]);
  }

  function renderTrend(metric, info) {
    const selectedCountry = countrySelect.value || "__all__";
    const countries = [...new Set(records.map((row) => row.iso_code))]
      .filter((code) => selectedCountry === "__all__" || code === selectedCountry)
      .sort((a, b) => a.localeCompare(b));
    const names = new Map(records.map((row) => [row.iso_code, row.country || row.iso_code]));
    const traces = countries.map((code) => {
      const points = records
        .filter((row) => row.iso_code === code && Number.isFinite(row[metric]))
        .sort((a, b) => a.year - b.year);
      return {
        type: "scatter",
        mode: "lines",
        name: names.get(code),
        x: points.map((row) => row.year),
        y: points.map((row) => row[metric]),
        connectgaps: false,
        line: { width: selectedCountry === "__all__" ? 1 : 2.5 },
        opacity: selectedCountry === "__all__" ? 0.3 : 1,
        hovertemplate: `<b>${names.get(code)}</b><br>Año: %{x}<br>${info.label}: %{y:${info.format}} ${info.unit}<extra></extra>`,
        showlegend: selectedCountry !== "__all__",
      };
    }).filter((trace) => trace.x.length > 0);

    Plotly.react(trendPlot, traces, {
      margin: { t: 12, r: 24, b: 55, l: 78 },
      paper_bgcolor: "#ffffff",
      plot_bgcolor: "#ffffff",
      xaxis: { title: "Año", gridcolor: "#edf1ec", zeroline: false },
      yaxis: { title: `${info.label} (${info.unit})`, gridcolor: "#edf1ec", zeroline: false, rangemode: "tozero" },
      hovermode: "closest",
      showlegend: selectedCountry !== "__all__",
      legend: { orientation: "h", y: -0.22 },
    }, { responsive: true, displaylogo: false });

    trendStatus.textContent = selectedCountry === "__all__"
      ? `Mostrando ${traces.length} países. Selecciona uno para destacar su evolución.`
      : `Evolución de ${names.get(selectedCountry) || selectedCountry}.`;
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
      const countryOptions = [...new Map(records.map((row) => [row.iso_code, row.country || row.iso_code])).entries()]
        .sort((a, b) => a[1].localeCompare(b[1], "es"));
      countrySelect.replaceChildren(
        new Option("Todos los países", "__all__"),
        ...countryOptions.map(([code, name]) => new Option(name, code)),
      );
      yearSelect.disabled = false;
      metricSelect.disabled = false;
      countrySelect.disabled = false;
      trendMetricSelect.disabled = false;
      render();
    } catch (error) {
      status.classList.add("error");
    }
  }

  yearSelect.addEventListener("change", render);
  metricSelect.addEventListener("change", render);
  countrySelect.addEventListener("change", () => renderTrend(trendMetricSelect.value, metricInfo[trendMetricSelect.value]));
  trendMetricSelect.addEventListener("change", () => renderTrend(trendMetricSelect.value, metricInfo[trendMetricSelect.value]));
  loadData();
})();
