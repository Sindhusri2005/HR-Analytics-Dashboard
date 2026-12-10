(() => {
  "use strict";

  const PALETTE = [
    "#2563EB", // Blue 600
    "#7C3AED", // Purple 600
    "#3B82F6", // Blue 500
    "#8B5CF6", // Purple 500
    "#0EA5E9", // Sky 500
    "#6366F1", // Indigo 500
    "#1D4ED8", // Blue 700
    "#A855F7", // Purple 500
    "#06B6D4", // Cyan 500
    "#4F46E5", // Indigo 600
    "#60A5FA", // Blue 400
    "#C084FC", // Purple 400
  ];

  const KPI_ICONS = {
    total_employees: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>`,
    active_employees: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg>`,
    attrition_count: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M16 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="8.5" cy="7" r="4"/><line x1="18" y1="8" x2="23" y2="13"/><line x1="23" y1="8" x2="18" y2="13"/></svg>`,
    attrition_rate: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="19" y1="5" x2="5" y2="19"/><circle cx="6.5" cy="6.5" r="2.5"/><circle cx="17.5" cy="17.5" r="2.5"/></svg>`,
    average_age: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>`,
    average_salary: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="12" y1="1" x2="12" y2="23"/><path d="M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/></svg>`,
    male_employees: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="10" cy="14" r="5"/><path d="M19 5l-5.4 5.4"/><path d="M15 5h4v4"/></svg>`,
    female_employees: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="9" r="5"/><path d="M12 14v7"/><path d="M9 18h6"/></svg>`,
  };

  const state = {
    datasetId: null,
    payload: null,
    chartInstances: [],
    searchTimer: null,
    filters: {
      department: "all",
      gender: "all",
      job_role: "all",
      age_min: "",
      age_max: "",
      search: "",
    },
  };

  // DOM Elements
  const el = {
    sidebar: document.getElementById("sidebar"),
    sidebarBackdrop: document.getElementById("sidebarBackdrop"),
    mobileMenuBtn: document.getElementById("mobileMenuBtn"),
    excelFileInput: document.getElementById("excelFileInput"),
    dropZone: document.getElementById("dropZone"),
    browseFileBtn: document.getElementById("browseFileBtn"),
    sidebarUploadBtn: document.getElementById("sidebarUploadBtn"),
    sidebarUploadBtnText: document.getElementById("sidebarUploadBtnText"),
    cancelNewUploadBtn: document.getElementById("cancelNewUploadBtn"),
    uploadHeroSection: document.getElementById("uploadHeroSection"),
    dashboardContent: document.getElementById("dashboardContent"),
    fileStatusBadge: document.getElementById("fileStatusBadge"),
    activeFileName: document.getElementById("activeFileName"),
    sheetSelectorWrap: document.getElementById("sheetSelectorWrap"),
    sheetSelect: document.getElementById("sheetSelect"),
    topbarSubtitle: document.getElementById("topbarSubtitle"),
    recordCountPill: document.getElementById("recordCountPill"),
    toggleMappingBtn: document.getElementById("toggleMappingBtn"),
    topExportBtn: document.getElementById("topExportBtn"),
    errorBanner: document.getElementById("errorBanner"),
    errorMessage: document.getElementById("errorMessage"),
    closeErrorBtn: document.getElementById("closeErrorBtn"),
    mappingNoticeBanner: document.getElementById("mappingNoticeBanner"),
    mappingNoticeText: document.getElementById("mappingNoticeText"),
    openMappingFromBanner: document.getElementById("openMappingFromBanner"),
    mappingSection: document.getElementById("mappingSection"),
    mappingGrid: document.getElementById("mappingGrid"),
    applyMappingBtn: document.getElementById("applyMappingBtn"),
    closeMappingBtn: document.getElementById("closeMappingBtn"),
    filtersPanel: document.getElementById("filtersPanel"),
    searchInput: document.getElementById("searchInput"),
    deptFilter: document.getElementById("deptFilter"),
    genderFilter: document.getElementById("genderFilter"),
    roleFilter: document.getElementById("roleFilter"),
    ageMinInput: document.getElementById("ageMinInput"),
    ageMaxInput: document.getElementById("ageMaxInput"),
    ageRangeHint: document.getElementById("ageRangeHint"),
    resetFiltersBtn: document.getElementById("resetFiltersBtn"),
    exportExcelBtn: document.getElementById("exportExcelBtn"),
    activeFilterChips: document.getElementById("activeFilterChips"),
    kpiGrid: document.getElementById("kpiGrid"),
    chartsGrid: document.getElementById("chartsGrid"),
    chartsEmptyState: document.getElementById("chartsEmptyState"),
    chartsEmptyText: document.getElementById("chartsEmptyText"),
    qualityMetrics: document.getElementById("qualityMetrics"),
    columnChips: document.getElementById("columnChips"),
    previewSubtitle: document.getElementById("previewSubtitle"),
    previewThead: document.getElementById("previewThead"),
    previewTbody: document.getElementById("previewTbody"),
    loadingOverlay: document.getElementById("loadingOverlay"),
    loadingText: document.getElementById("loadingText"),
  };

  function showLoading(message = "Processing...") {
    el.loadingText.textContent = message;
    el.loadingOverlay.classList.remove("hidden");
  }

  function hideLoading() {
    el.loadingOverlay.classList.add("hidden");
  }

  function showError(msg) {
    el.errorMessage.textContent = msg;
    el.errorBanner.classList.remove("hidden");
  }

  function hideError() {
    el.errorBanner.classList.add("hidden");
  }

  function escapeHtml(str) {
    const div = document.createElement("div");
    div.textContent = str == null ? "" : String(str);
    return div.innerHTML;
  }

  function resetFilterState() {
    state.filters = {
      department: "all",
      gender: "all",
      job_role: "all",
      age_min: "",
      age_max: "",
      search: "",
    };
    el.searchInput.value = "";
    el.deptFilter.value = "all";
    el.genderFilter.value = "all";
    el.roleFilter.value = "all";
    el.ageMinInput.value = "";
    el.ageMaxInput.value = "";
  }

  async function uploadExcelFile(file) {
    hideError();
    if (!file) return;

    const lower = file.name.toLowerCase();
    if (!lower.endsWith(".xlsx") && !lower.endsWith(".xlsm")) {
      showError("Invalid file format. Please upload an .xlsx or .xlsm Excel workbook.");
      return;
    }

    const formData = new FormData();
    formData.append("file", file);
    if (state.datasetId) {
      formData.append("previous_dataset_id", state.datasetId);
    }

    showLoading(`Reading & analyzing "${file.name}"...`);
    try {
      const res = await fetch("/api/upload", {
        method: "POST",
        body: formData,
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || "Failed to process Excel workbook.");
      }

      state.datasetId = data.dataset_id;
      resetFilterState();
      renderAll(data, true);
    } catch (err) {
      showError(err.message || "Unexpected error while uploading Excel file.");
    } finally {
      hideLoading();
      el.excelFileInput.value = "";
    }
  }

  async function switchWorksheet(sheetName) {
    if (!state.datasetId || !sheetName) return;
    hideError();
    showLoading(`Loading worksheet "${sheetName}"...`);

    try {
      const res = await fetch("/api/select-sheet", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          dataset_id: state.datasetId,
          sheet_name: sheetName,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        // Revert sheet dropdown if selected sheet was empty/invalid
        if (state.payload && state.payload.selected_sheet) {
          el.sheetSelect.value = state.payload.selected_sheet;
        }
        throw new Error(data.error || "Failed to load selected worksheet.");
      }

      resetFilterState();
      renderAll(data, true);
    } catch (err) {
      showError(err.message);
    } finally {
      hideLoading();
    }
  }

  async function applyFilters() {
    if (!state.datasetId) return;
    hideError();
    showLoading("Updating dashboard filters...");

    try {
      const res = await fetch("/api/dashboard", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          dataset_id: state.datasetId,
          filters: state.filters,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || "Failed to apply filters.");
      }
      renderAll(data, false);
    } catch (err) {
      showError(err.message);
    } finally {
      hideLoading();
    }
  }

  async function submitManualMapping() {
    if (!state.datasetId) return;
    hideError();

    const newMapping = {};
    const selects = el.mappingGrid.querySelectorAll("select[data-role]");
    selects.forEach((sel) => {
      newMapping[sel.dataset.role] = sel.value || null;
    });

    showLoading("Applying column mapping & recalculating...");
    try {
      const res = await fetch("/api/mapping", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          dataset_id: state.datasetId,
          mapping: newMapping,
          filters: {},
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || "Failed to update column mapping.");
      }
      resetFilterState();
      renderAll(data, false);
      el.mappingSection.classList.add("hidden");
    } catch (err) {
      showError(err.message);
    } finally {
      hideLoading();
    }
  }

  async function exportFilteredExcel() {
    if (!state.datasetId) return;
    hideError();
    showLoading("Generating filtered Excel export...");

    try {
      const res = await fetch("/api/export", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          dataset_id: state.datasetId,
          filters: state.filters,
        }),
      });
      if (!res.ok) {
        const errData = await res.json().catch(() => ({}));
        throw new Error(errData.error || "Failed to export Excel file.");
      }

      const blob = await res.blob();
      const disposition = res.headers.get("Content-Disposition") || "";
      const match = disposition.match(/filename="?([^"]+)"?/i);
      const filename = match ? match[1] : "filtered_hr_data.xlsx";

      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = filename;
      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      showError(err.message);
    } finally {
      hideLoading();
    }
  }

  function renderAll(data, isNewLoad) {
    state.payload = data;

    // Show dashboard & hide upload hero
    el.uploadHeroSection.classList.add("hidden");
    el.dashboardContent.classList.remove("hidden");
    el.cancelNewUploadBtn.classList.remove("hidden");

    // Sidebar status
    el.fileStatusBadge.textContent = "Active";
    el.fileStatusBadge.className = "status-pill status-ready";
    el.activeFileName.textContent = data.filename;
    el.sidebarUploadBtnText.textContent = "Upload New Workbook";

    // Sheets selector
    if (data.sheets && data.sheets.length > 0) {
      el.sheetSelectorWrap.classList.remove("hidden");
      el.sheetSelect.innerHTML = data.sheets
        .map(
          (s) =>
            `<option value="${escapeHtml(s)}" ${
              s === data.selected_sheet ? "selected" : ""
            }>${escapeHtml(s)}</option>`
        )
        .join("");
    }

    // Topbar
    el.topbarSubtitle.textContent = `Workbook: ${data.filename} • Sheet: ${data.selected_sheet}`;
    el.recordCountPill.textContent = `${data.filtered_row_count.toLocaleString()} / ${data.total_rows_unfiltered.toLocaleString()} employees`;
    el.recordCountPill.classList.remove("hidden");
    el.toggleMappingBtn.classList.remove("hidden");
    el.topExportBtn.classList.remove("hidden");

    // Enable filters
    el.filtersPanel.classList.remove("disabled-panel");
    el.resetFiltersBtn.disabled = false;
    el.exportExcelBtn.disabled = false;
    el.searchInput.disabled = false;

    populateFilterControls(data.filter_options, data.mapping);
    renderActiveFilterChips();
    renderMappingSection(data, isNewLoad);
    renderKPIs(data.kpis);
    renderCharts(data.charts, data.filtered_row_count);
    renderQualityAndPreview(data);
  }

  function populateFilterControls(opts, mapping) {
    // Department
    const hasDept = Boolean(mapping.department) && opts.departments.length > 0;
    el.deptFilter.disabled = !hasDept;
    el.deptFilter.innerHTML =
      `<option value="all">${
        hasDept ? "All Departments" : "Unavailable (no dept column)"
      }</option>` +
      opts.departments
        .map((d) => `<option value="${escapeHtml(d)}">${escapeHtml(d)}</option>`)
        .join("");
    el.deptFilter.value = hasDept ? state.filters.department : "all";

    // Gender
    const hasGender = Boolean(mapping.gender) && opts.genders.length > 0;
    el.genderFilter.disabled = !hasGender;
    el.genderFilter.innerHTML =
      `<option value="all">${
        hasGender ? "All Genders" : "Unavailable (no gender column)"
      }</option>` +
      opts.genders
        .map((g) => `<option value="${escapeHtml(g)}">${escapeHtml(g)}</option>`)
        .join("");
    el.genderFilter.value = hasGender ? state.filters.gender : "all";

    // Job Role
    const hasRole = Boolean(mapping.job_role) && opts.job_roles.length > 0;
    el.roleFilter.disabled = !hasRole;
    el.roleFilter.innerHTML =
      `<option value="all">${
        hasRole ? "All Job Roles" : "Unavailable (no role column)"
      }</option>` +
      opts.job_roles
        .map((r) => `<option value="${escapeHtml(r)}">${escapeHtml(r)}</option>`)
        .join("");
    el.roleFilter.value = hasRole ? state.filters.job_role : "all";

    // Age range
    const hasAge = Boolean(mapping.age) && Boolean(opts.age_range);
    el.ageMinInput.disabled = !hasAge;
    el.ageMaxInput.disabled = !hasAge;
    if (hasAge) {
      el.ageRangeHint.textContent = `(${opts.age_range.min}–${opts.age_range.max})`;
      el.ageMinInput.min = opts.age_range.min;
      el.ageMinInput.max = opts.age_range.max;
      el.ageMaxInput.min = opts.age_range.min;
      el.ageMaxInput.max = opts.age_range.max;
    } else {
      el.ageRangeHint.textContent = "(unavailable)";
    }
  }

  function renderActiveFilterChips() {
    const chips = [];
    if (state.filters.department !== "all") chips.push(`Dept: ${state.filters.department}`);
    if (state.filters.gender !== "all") chips.push(`Gender: ${state.filters.gender}`);
    if (state.filters.job_role !== "all") chips.push(`Role: ${state.filters.job_role}`);
    if (state.filters.age_min !== "") chips.push(`Age ≥ ${state.filters.age_min}`);
    if (state.filters.age_max !== "") chips.push(`Age ≤ ${state.filters.age_max}`);
    if (state.filters.search.trim() !== "") chips.push(`Search: "${state.filters.search.trim()}"`);

    el.activeFilterChips.innerHTML = chips
      .map((c) => `<span class="filter-chip">${escapeHtml(c)}</span>`)
      .join("");
  }

  function renderMappingSection(data, autoOpenIfUncertain) {
    const { mapping, confidence, uncertain_roles, role_definitions, columns } = data;

    if (uncertain_roles && uncertain_roles.length > 0) {
      const labels = uncertain_roles
        .map((r) => (role_definitions[r] ? role_definitions[r].label : r))
        .join(", ");
      el.mappingNoticeText.textContent = `Some core fields were not detected with high confidence (${labels}). You can map or confirm them manually.`;
      el.mappingNoticeBanner.classList.remove("hidden");
      if (autoOpenIfUncertain) {
        el.mappingSection.classList.remove("hidden");
      }
    } else {
      el.mappingNoticeBanner.classList.add("hidden");
    }

    const colOptions = columns
      .map((col) => `<option value="${escapeHtml(col)}">${escapeHtml(col)}</option>`)
      .join("");

    el.mappingGrid.innerHTML = Object.entries(role_definitions)
      .map(([role, def]) => {
        const currentCol = mapping[role] || "";
        const conf = confidence[role] || "none";
        const confClass =
          conf === "high"
            ? "conf-high"
            : conf === "medium"
            ? "conf-medium"
            : conf === "manual"
            ? "conf-manual"
            : "conf-none";
        const confLabel = conf === "none" ? "Unmapped" : conf;

        return `
          <div class="mapping-item">
            <div class="mapping-item-top">
              <span class="mapping-role-label">${escapeHtml(def.label)}</span>
              <span class="conf-badge ${confClass}">${escapeHtml(confLabel)}</span>
            </div>
            <div class="mapping-role-hint">${escapeHtml(def.required_for)}</div>
            <select class="form-select" data-role="${escapeHtml(role)}">
              <option value="">-- Not Mapped --</option>
              ${colOptions}
            </select>
          </div>
        `;
      })
      .join("");

    // Set selected values safely
    Object.keys(role_definitions).forEach((role) => {
      const sel = el.mappingGrid.querySelector(`select[data-role="${role}"]`);
      if (sel) {
        sel.value = mapping[role] || "";
      }
    });
  }

  function renderKPIs(kpis) {
    el.kpiGrid.innerHTML = kpis
      .map((kpi) => {
        const icon = KPI_ICONS[kpi.key] || KPI_ICONS.total_employees;
        const unavailableClass = kpi.available ? "" : "kpi-unavailable";
        return `
          <article class="kpi-card ${unavailableClass}">
            <div class="kpi-top">
              <span class="kpi-label">${escapeHtml(kpi.label)}</span>
              <div class="kpi-icon" aria-hidden="true">${icon}</div>
            </div>
            <div class="kpi-value">${escapeHtml(kpi.formatted)}</div>
            <div class="kpi-subtitle" title="${escapeHtml(kpi.subtitle)}">
              ${escapeHtml(kpi.subtitle)}
            </div>
          </article>
        `;
      })
      .join("");
  }

  function destroyCharts() {
    state.chartInstances.forEach((chart) => chart.destroy());
    state.chartInstances = [];
  }

  function formatChartTypeBadge(chartType) {
    switch (chartType) {
      case "bar":
        return "Bar Chart";
      case "horizontalBar":
        return "Horizontal Bar";
      case "groupedBar":
        return "Grouped Bar";
      case "histogram":
        return "Histogram";
      case "pie":
        return "Pie Chart";
      case "doughnut":
        return "Donut Chart";
      default:
        return "Chart";
    }
  }

  function buildChartConfig(spec) {
    const isCircular = spec.chart_type === "pie" || spec.chart_type === "doughnut";
    const isHorizontal = spec.chart_type === "horizontalBar";
    const isGrouped = spec.chart_type === "groupedBar";
    const isHistogram = spec.chart_type === "histogram";

    const chartJsType = isCircular ? spec.chart_type : "bar";

    const datasets = spec.datasets.map((ds, dsIndex) => {
      if (isCircular) {
        return {
          label: ds.label,
          data: ds.data,
          backgroundColor: spec.labels.map((_, idx) => PALETTE[idx % PALETTE.length]),
          borderColor: "#ffffff",
          borderWidth: 2,
          hoverOffset: 6,
        };
      }
      if (isGrouped) {
        const colors = ["#2563EB", "#7C3AED", "#0EA5E9"];
        return {
          label: ds.label,
          data: ds.data,
          backgroundColor: colors[dsIndex % colors.length],
          borderRadius: 6,
          maxBarThickness: 36,
        };
      }
      return {
        label: ds.label,
        data: ds.data,
        backgroundColor: isHistogram
          ? "rgba(124, 58, 237, 0.82)"
          : spec.labels.map((_, idx) => (idx % 2 === 0 ? "#2563EB" : "#7C3AED")),
        borderRadius: isHistogram ? 4 : 6,
        barPercentage: isHistogram ? 0.96 : 0.72,
        categoryPercentage: isHistogram ? 0.96 : 0.8,
      };
    });

    const options = {
      responsive: true,
      maintainAspectRatio: false,
      indexAxis: isHorizontal ? "y" : "x",
      plugins: {
        legend: {
          display: isCircular || isGrouped,
          position: "bottom",
          labels: {
            boxWidth: 12,
            padding: 14,
            font: { family: "Inter, sans-serif", size: 11 },
            color: "#334155",
          },
        },
        tooltip: {
          backgroundColor: "#0f172a",
          padding: 10,
          cornerRadius: 8,
          titleFont: { family: "Inter, sans-serif", size: 12, weight: "600" },
          bodyFont: { family: "Inter, sans-serif", size: 12 },
        },
      },
    };

    if (!isCircular) {
      options.scales = {
        x: {
          grid: { display: isHorizontal, color: "#f1f5f9" },
          ticks: {
            color: "#475569",
            font: { family: "Inter, sans-serif", size: 11 },
          },
        },
        y: {
          beginAtZero: true,
          grid: { display: !isHorizontal, color: "#f1f5f9" },
          ticks: {
            color: "#475569",
            font: { family: "Inter, sans-serif", size: 11 },
          },
        },
      };
    }

    return {
      type: chartJsType,
      data: {
        labels: spec.labels,
        datasets,
      },
      options,
    };
  }

  function renderCharts(charts, filteredRowCount) {
    destroyCharts();
    el.chartsGrid.innerHTML = "";

    if (!charts || charts.length === 0) {
      el.chartsEmptyState.classList.remove("hidden");
      el.chartsEmptyText.textContent =
        filteredRowCount === 0
          ? "No employee records match your active filter criteria. Click Reset to restore records."
          : "No chartable columns were detected. Use 'Map Columns' to map your Excel fields.";
      return;
    }

    el.chartsEmptyState.classList.add("hidden");

    charts.forEach((spec) => {
      const card = document.createElement("article");
      card.className = "chart-card";
      card.innerHTML = `
        <div class="chart-card-head">
          <div>
            <h3 class="chart-title">${escapeHtml(spec.title)}</h3>
            <p class="chart-subtitle">${escapeHtml(spec.subtitle)}</p>
          </div>
          <span class="chart-type-badge">${escapeHtml(formatChartTypeBadge(spec.chart_type))}</span>
        </div>
        <div class="chart-canvas-wrap">
          <canvas id="canvas_${escapeHtml(spec.id)}"></canvas>
        </div>
      `;
      el.chartsGrid.appendChild(card);

      const canvas = card.querySelector("canvas");
      const ctx = canvas.getContext("2d");
      const instance = new Chart(ctx, buildChartConfig(spec));
      state.chartInstances.push(instance);
    });
  }

  function renderQualityAndPreview(data) {
    const q = data.quality;
    el.qualityMetrics.innerHTML = `
      <div class="quality-box">
        <div class="quality-box-label">Header Row Detected</div>
        <div class="quality-box-value">Row ${q.header_row_detected}</div>
      </div>
      <div class="quality-box">
        <div class="quality-box-label">Cleaned Rows</div>
        <div class="quality-box-value">${q.cleaned_rows.toLocaleString()}</div>
      </div>
      <div class="quality-box">
        <div class="quality-box-label">Columns Found</div>
        <div class="quality-box-value">${q.column_count}</div>
      </div>
      <div class="quality-box">
        <div class="quality-box-label">Duplicates Removed</div>
        <div class="quality-box-value">${q.duplicates_removed.toLocaleString()}</div>
      </div>
      <div class="quality-box">
        <div class="quality-box-label">Missing Cell Values</div>
        <div class="quality-box-value">${q.total_missing_values.toLocaleString()}</div>
      </div>
    `;

    el.columnChips.innerHTML = q.columns
      .map(
        (col) => `
        <div class="col-chip">
          <span class="col-chip-name">${escapeHtml(col.name)}</span>
          <span class="col-chip-type">${escapeHtml(col.inferred_type)}</span>
          ${
            col.missing_count > 0
              ? `<span class="col-chip-missing">${col.missing_count} missing</span>`
              : ""
          }
        </div>
      `
      )
      .join("");

    const showingCount = Math.min(10, data.filtered_row_count);
    el.previewSubtitle.textContent = `Showing first ${showingCount} of ${data.filtered_row_count.toLocaleString()} matching employee rows`;

    el.previewThead.innerHTML = `
      <tr>
        ${data.columns.map((c) => `<th>${escapeHtml(c)}</th>`).join("")}
      </tr>
    `;

    if (!data.preview_rows || data.preview_rows.length === 0) {
      el.previewTbody.innerHTML = `
        <tr>
          <td colspan="${Math.max(1, data.columns.length)}" style="text-align:center; padding: 24px; color: #64748b;">
            No rows match the current filter selection.
          </td>
        </tr>
      `;
      return;
    }

    el.previewTbody.innerHTML = data.preview_rows
      .map(
        (row) => `
        <tr>
          ${data.columns
            .map((col) => {
              const val = row[col];
              return val === null || val === undefined
                ? `<td><span class="null-pill">empty</span></td>`
                : `<td title="${escapeHtml(val)}">${escapeHtml(val)}</td>`;
            })
            .join("")}
        </tr>
      `
      )
      .join("");
  }

  // Event Listeners
  function openFilePicker() {
    el.excelFileInput.click();
  }

  el.browseFileBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    openFilePicker();
  });

  el.dropZone.addEventListener("click", openFilePicker);
  el.dropZone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      openFilePicker();
    }
  });

  el.sidebarUploadBtn.addEventListener("click", () => {
    if (state.datasetId) {
      el.uploadHeroSection.classList.remove("hidden");
      el.uploadHeroSection.scrollIntoView({ behavior: "smooth" });
    } else {
      openFilePicker();
    }
  });

  el.cancelNewUploadBtn.addEventListener("click", () => {
    el.uploadHeroSection.classList.add("hidden");
  });

  el.excelFileInput.addEventListener("change", (e) => {
    const file = e.target.files[0];
    if (file) uploadExcelFile(file);
  });

  // Drag & Drop
  ["dragenter", "dragover"].forEach((evtName) => {
    el.dropZone.addEventListener(evtName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      el.dropZone.classList.add("drag-over");
    });
  });

  ["dragleave", "drop"].forEach((evtName) => {
    el.dropZone.addEventListener(evtName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      el.dropZone.classList.remove("drag-over");
    });
  });

  el.dropZone.addEventListener("drop", (e) => {
    const files = e.dataTransfer?.files;
    if (files && files.length > 0) {
      uploadExcelFile(files[0]);
    }
  });

  el.sheetSelect.addEventListener("change", (e) => {
    switchWorksheet(e.target.value);
  });

  el.closeErrorBtn.addEventListener("click", hideError);

  el.toggleMappingBtn.addEventListener("click", () => {
    el.mappingSection.classList.toggle("hidden");
    if (!el.mappingSection.classList.contains("hidden")) {
      el.mappingSection.scrollIntoView({ behavior: "smooth" });
    }
  });

  el.openMappingFromBanner.addEventListener("click", () => {
    el.mappingSection.classList.remove("hidden");
    el.mappingSection.scrollIntoView({ behavior: "smooth" });
  });

  el.closeMappingBtn.addEventListener("click", () => {
    el.mappingSection.classList.add("hidden");
  });

  el.applyMappingBtn.addEventListener("click", submitManualMapping);

  // Filter Events
  el.deptFilter.addEventListener("change", (e) => {
    state.filters.department = e.target.value;
    applyFilters();
  });

  el.genderFilter.addEventListener("change", (e) => {
    state.filters.gender = e.target.value;
    applyFilters();
  });

  el.roleFilter.addEventListener("change", (e) => {
    state.filters.job_role = e.target.value;
    applyFilters();
  });

  el.ageMinInput.addEventListener("change", (e) => {
    state.filters.age_min = e.target.value;
    applyFilters();
  });

  el.ageMaxInput.addEventListener("change", (e) => {
    state.filters.age_max = e.target.value;
    applyFilters();
  });

  el.searchInput.addEventListener("input", (e) => {
    state.filters.search = e.target.value;
    clearTimeout(state.searchTimer);
    state.searchTimer = setTimeout(() => {
      applyFilters();
    }, 320);
  });

  el.resetFiltersBtn.addEventListener("click", () => {
    resetFilterState();
    applyFilters();
  });

  el.exportExcelBtn.addEventListener("click", exportFilteredExcel);
  el.topExportBtn.addEventListener("click", exportFilteredExcel);

  // Mobile sidebar navigation
  function closeMobileSidebar() {
    el.sidebar.classList.remove("open");
    el.sidebarBackdrop.classList.add("hidden");
  }

  el.mobileMenuBtn.addEventListener("click", () => {
    el.sidebar.classList.add("open");
    el.sidebarBackdrop.classList.remove("hidden");
  });

  el.sidebarBackdrop.addEventListener("click", closeMobileSidebar);

  document.querySelectorAll(".sidebar-nav .nav-link").forEach((link) => {
    link.addEventListener("click", (e) => {
      document.querySelectorAll(".sidebar-nav .nav-link").forEach((l) => l.classList.remove("active"));
      e.currentTarget.classList.add("active");
      if (e.currentTarget.getAttribute("href") === "#mappingSection") {
        el.mappingSection.classList.remove("hidden");
      }
      closeMobileSidebar();
    });
  });
})();
