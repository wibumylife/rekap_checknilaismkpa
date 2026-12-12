(function () {
  const ASSESSMENTS = [
    { key: "uh1", label: "UH 1" },
    { key: "uh2", label: "UH 2" },
    { key: "pts", label: "PTS" },
    { key: "pas", label: "PAS" },
  ];

  const STATUS_OPTIONS = [
    { id: "action", label: "Remedial & Susulan" },
    { id: "REMEDIAL", label: "Remedial" },
    { id: "SUSULAN", label: "Susulan" },
    { id: "TUNTAS_ALL", label: "Tuntas" },
    { id: "all", label: "Semua" },
  ];

  const EMPTY_SOURCE_LABEL =
    "Belum ada file diimport. Pilih 1 atau beberapa file Excel untuk mulai rekap & cetak.";

  const state = {
    sekolah: "SMK Swasta Prama Artha",
    classes: [],
    isImported: false,
    sourceLabel: EMPTY_SOURCE_LABEL,
    assessment: "pas", // "uh1" | "uh2" | "pts" | "pas"
    classId: "all",
    statusFilter: "action",
    search: "",
    showDetails: false,
    kktp: 75,
  };

  const els = {
    pageHeading: document.getElementById("page-heading"),
    metaLine: document.getElementById("meta-line"),
    dropzone: document.getElementById("dropzone"),
    excelInput: document.getElementById("excel-input"),
    kktpInput: document.getElementById("kktp-input"),
    autoPrintToggle: document.getElementById("auto-print-toggle"),
    btnResetData: document.getElementById("btn-reset-data"),
    dataSourceLabel: document.getElementById("data-source-label"),
    assessmentTabs: document.getElementById("assessment-tabs"),
    classTabs: document.getElementById("class-tabs"),
    statusPills: document.getElementById("status-pills"),
    searchInput: document.getElementById("search-input"),
    toggleDetail: document.getElementById("toggle-detail"),
    statTotal: document.getElementById("stat-total"),
    statRemedial: document.getElementById("stat-remedial"),
    statSusulan: document.getElementById("stat-susulan"),
    statTuntas: document.getElementById("stat-tuntas"),
    sectionTitle: document.getElementById("section-title"),
    sectionSub: document.getElementById("section-sub"),
    rowCount: document.getElementById("row-count"),
    headRow: document.getElementById("table-head-row"),
    tbody: document.getElementById("table-body"),
    emptyState: document.getElementById("empty-state"),
    emptyStateText: document.getElementById("empty-state-text"),
    footnote: document.getElementById("footnote"),
    printContainer: document.getElementById("print-container"),
    btnCopyWa: document.getElementById("btn-copy-wa"),
    btnDownloadPng: document.getElementById("btn-download-png"),
    btnPrint: document.getElementById("btn-print"),
    toast: document.getElementById("toast"),
  };

  let toastTimer = null;
  function showToast(msg) {
    els.toast.textContent = msg;
    els.toast.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      els.toast.hidden = true;
    }, 2600);
  }

  function cloneClasses(list) {
    return JSON.parse(JSON.stringify(list || []));
  }

  function hasData() {
    return state.classes.length > 0;
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function getAssessmentLabel(key) {
    return (ASSESSMENTS.find((a) => a.key === key) || ASSESSMENTS[3]).label;
  }

  function evaluateScore(rawVal, kktp) {
    if (rawVal === null || rawVal === undefined || String(rawVal).trim() === "") {
      return { value: null, status: "SUSULAN" };
    }
    const str = String(rawVal).trim();
    const num = Number(str);
    if (!Number.isNaN(num)) {
      if (num < kktp) return { value: num, status: "REMEDIAL" };
      if (num === kktp) return { value: num, status: "TUNTAS" };
      return { value: num, status: "TERLAMPAUI" };
    }
    return { value: str, status: "KHUSUS" };
  }

  function parseWorkbook(wb, filename, kktpOverride) {
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = window.XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

    const cleanColon = (v) =>
      v === null || v === undefined ? "" : String(v).replace(/^:\s*/, "").trim();

    let mapel = "";
    let kelas = "";
    let semester = "Ganjil";
    let tp = "2026/2027";
    const kktp = kktpOverride;
    let guru = "RAZALFA AINDI SIREGAR, S.Kom";

    for (let r = 0; r < Math.min(8, rows.length); r++) {
      const row = rows[r] || [];
      for (let c = 0; c < row.length; c++) {
        const cell = String(row[c] ?? "").trim().toUpperCase();
        if (cell === "MATA PELAJARAN" && row[c + 1] != null) mapel = cleanColon(row[c + 1]);
        if (cell === "KELAS" && row[c + 1] != null) kelas = cleanColon(row[c + 1]);
        if (cell === "SEMESTER" && row[c + 2] != null) semester = cleanColon(row[c + 2]);
        if (cell === "TP" && row[c + 2] != null) tp = cleanColon(row[c + 2]);
      }
    }

    if (!kelas || !mapel) {
      const base = filename.replace(/\.(xlsx|xls)$/i, "").replace(/^DAFTAR NILAI ASLI\s*/i, "").trim();
      if (!kelas) kelas = base;
      if (!mapel) mapel = "-";
    }

    let pasCols = [13, 14, 15];
    let uh1Cols = [4, 5, 6];
    let uh2Cols = [7, 8, 9];
    let ptsCols = [10, 11, 12];
    let headerRowIdx = 4;

    for (let r = 0; r < Math.min(12, rows.length); r++) {
      const row = rows[r] || [];
      for (let c = 0; c < row.length; c++) {
        const val = String(row[c] ?? "").trim().toUpperCase();
        if (val === "NAMA SISWA") headerRowIdx = r;
        if (val === "PAS") pasCols = [c, c + 1, c + 2];
        if (val === "UH 1" || val === "UH1") uh1Cols = [c, c + 1, c + 2];
        if (val === "UH 2" || val === "UH2") uh2Cols = [c, c + 1, c + 2];
        if (val === "PTS") ptsCols = [c, c + 1, c + 2];
      }
    }

    let startRow = headerRowIdx + 1;
    for (let r = headerRowIdx + 1; r < Math.min(headerRowIdx + 8, rows.length); r++) {
      const row = rows[r] || [];
      if (Number(row[0]) === 1 && row[1]) {
        startRow = r;
        break;
      }
    }

    for (let r = startRow; r < rows.length; r++) {
      const row = rows[r] || [];
      for (let c = 0; c < row.length; c++) {
        const v = String(row[c] ?? "").trim();
        if (v.toUpperCase().includes("GURU MATA PELAJARAN")) {
          for (let rr = r + 1; rr < Math.min(r + 6, rows.length); rr++) {
            const candidate = String((rows[rr] || [])[c] ?? "").trim();
            if (candidate) {
              guru = candidate;
              break;
            }
          }
        }
      }
    }

    const pickGroup = (row, cols) => {
      for (const c of cols) {
        if (row[c] !== null && row[c] !== undefined && String(row[c]).trim() !== "") {
          const n = Number(row[c]);
          return Number.isNaN(n) ? String(row[c]).trim() : n;
        }
      }
      return null;
    };

    const students = [];
    for (let r = startRow; r < rows.length; r++) {
      const row = rows[r] || [];
      const nama = row[1] === null || row[1] === undefined ? "" : String(row[1]).trim();
      const colA = String(row[0] ?? "").trim().toUpperCase();
      if (colA === "JUMLAH" || colA === "KET") break;
      if (!nama || /^(T|TT|TL)\s*:/.test(nama)) continue;

      students.push({
        no: Number(row[0]) || students.length + 1,
        nama,
        lp: row[2] ? String(row[2]).trim() : "-",
        uh1: pickGroup(row, uh1Cols),
        uh2: pickGroup(row, uh2Cols),
        pts: pickGroup(row, ptsCols),
        pas: pickGroup(row, pasCols),
      });
    }

    return {
      id: `${kelas}-${mapel}-${Math.random().toString(36).slice(2, 6)}`
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, "-"),
      kelas,
      mapel,
      kktp,
      semester,
      tp,
      guru,
      students,
    };
  }

  async function handleFiles(fileList) {
    const files = Array.from(fileList || []).filter((f) => /\.(xlsx|xls)$/i.test(f.name));
    if (files.length === 0) {
      showToast("Pilih file Excel (.xlsx / .xls)");
      return;
    }
    if (!window.XLSX) {
      showToast("Library Excel belum termuat");
      return;
    }

    const kktp = Math.max(1, Math.min(100, Number(els.kktpInput.value) || 75));
    state.kktp = kktp;

    try {
      const parsed = [];
      for (const file of files) {
        const buf = await file.arrayBuffer();
        const wb = window.XLSX.read(buf, { type: "array" });
        parsed.push(parseWorkbook(wb, file.name, kktp));
      }

      state.classes = parsed;
      state.isImported = true;
      state.classId = parsed.length === 1 ? parsed[0].id : "all";
      state.sourceLabel = `Data aktif: ${files.length} file Excel diimport (${files
        .map((f) => f.name)
        .join(", ")})`;
      render();
      showToast(`${files.length} file Excel berhasil diimport`);

      if (els.autoPrintToggle.checked) {
        setTimeout(() => window.print(), 200);
      }
    } catch (err) {
      console.error(err);
      showToast("Gagal membaca file Excel");
    }
  }

  function getActiveClasses() {
    if (state.classId === "all") return state.classes;
    return state.classes.filter((c) => c.id === state.classId);
  }

  function enrichStudents(classes) {
    const rows = [];
    for (const cls of classes) {
      for (const s of cls.students) {
        const { value, status } = evaluateScore(s[state.assessment], state.kktp);
        rows.push({
          kelas: cls.kelas,
          mapel: cls.mapel,
          kktp: state.kktp,
          guru: cls.guru,
          ...s,
          activeScore: value,
          activeStatus: status,
        });
      }
    }
    return rows;
  }

  function matchesStatus(s) {
    if (state.statusFilter === "all") return true;
    if (state.statusFilter === "action") {
      return s.activeStatus === "REMEDIAL" || s.activeStatus === "SUSULAN";
    }
    if (state.statusFilter === "TUNTAS_ALL") {
      return s.activeStatus === "TUNTAS" || s.activeStatus === "TERLAMPAUI";
    }
    return s.activeStatus === state.statusFilter;
  }

  function renderAssessmentTabs() {
    els.assessmentTabs.innerHTML = "";
    for (const item of ASSESSMENTS) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "assess-btn";
      btn.setAttribute("role", "tab");
      btn.setAttribute("aria-selected", String(state.assessment === item.key));
      btn.textContent = item.label;
      btn.addEventListener("click", () => {
        state.assessment = item.key;
        render();
      });
      els.assessmentTabs.appendChild(btn);
    }
  }

  function renderClassTabs() {
    els.classTabs.innerHTML = "";
    if (state.classes.length <= 1) {
      els.classTabs.hidden = true;
      return;
    }
    els.classTabs.hidden = false;
    const tabs = [{ id: "all", label: "Semua Kelas" }].concat(
      state.classes.map((c) => ({ id: c.id, label: `${c.kelas} (${c.mapel})` }))
    );
    for (const tab of tabs) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "tab-btn";
      btn.setAttribute("role", "tab");
      btn.setAttribute("aria-selected", String(state.classId === tab.id));
      btn.textContent = tab.label;
      btn.addEventListener("click", () => {
        state.classId = tab.id;
        render();
      });
      els.classTabs.appendChild(btn);
    }
  }

  function renderPills() {
    els.statusPills.innerHTML = "";
    for (const opt of STATUS_OPTIONS) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "pill-btn";
      btn.setAttribute("aria-pressed", String(state.statusFilter === opt.id));
      btn.textContent = opt.label;
      btn.addEventListener("click", () => {
        state.statusFilter = opt.id;
        render();
      });
      els.statusPills.appendChild(btn);
    }
  }

  function formatStatusBadge(status) {
    const map = {
      REMEDIAL: { cls: "badge-remedial", label: "REMEDIAL" },
      SUSULAN: { cls: "badge-susulan", label: "SUSULAN" },
      TUNTAS: { cls: "badge-tuntas", label: "TUNTAS" },
      TERLAMPAUI: { cls: "badge-terlampaui", label: "TERLAMPAUI" },
      KHUSUS: { cls: "badge-khusus", label: "KETERANGAN" },
    };
    const info = map[status] || map.KHUSUS;
    return `<span class="badge ${info.cls}">${info.label}</span>`;
  }

  function formatScoreCell(val, status) {
    if (status === "SUSULAN") {
      return '<span class="score-susulan">KOSONG</span>';
    }
    if (status === "REMEDIAL") {
      return `<span class="score-remedial">${escapeHtml(String(val))}</span>`;
    }
    if (status === "TUNTAS" || status === "TERLAMPAUI") {
      return `<span class="score-tuntas">${escapeHtml(String(val))}</span>`;
    }
    return `<span>${escapeHtml(String(val ?? "-"))}</span>`;
  }

  function renderPrintSheets(activeClasses) {
    const assessLabel = getAssessmentLabel(state.assessment);
    const q = state.search.trim().toLowerCase();

    els.printContainer.innerHTML = activeClasses
      .map((cls) => {
        const enriched = cls.students.map((s) => {
          const { value, status } = evaluateScore(s[state.assessment], state.kktp);
          return { ...s, activeScore: value, activeStatus: status };
        });

        const filtered = enriched.filter((s) => {
          if (!matchesStatus(s)) return false;
          if (q && !s.nama.toLowerCase().includes(q)) return false;
          return true;
        });

        const rem = enriched.filter((s) => s.activeStatus === "REMEDIAL").length;
        const sus = enriched.filter((s) => s.activeStatus === "SUSULAN").length;
        const tun = enriched.filter(
          (s) => s.activeStatus === "TUNTAS" || s.activeStatus === "TERLAMPAUI"
        ).length;
        const khusus = enriched.filter((s) => s.activeStatus === "KHUSUS");

        const extraCols = state.showDetails
          ? "<th>UH 1</th><th>UH 2</th><th>PTS</th><th>PAS</th>"
          : `<th>Nilai ${escapeHtml(assessLabel)}</th>`;

        const bodyHtml =
          filtered.length === 0
            ? `<tr><td colspan="${state.showDetails ? 9 : 6}" class="col-center">Tidak ada data siswa sesuai filter.</td></tr>`
            : filtered
                .map((s, idx) => {
                  const scoreCells = state.showDetails
                    ? `<td class="col-center">${escapeHtml(s.uh1 ?? "-")}</td><td class="col-center">${escapeHtml(s.uh2 ?? "-")}</td><td class="col-center">${escapeHtml(s.pts ?? "-")}</td><td class="col-center">${escapeHtml(s.pas ?? "-")}</td>`
                    : `<td class="col-center">${escapeHtml(
                        s.activeStatus === "SUSULAN" ? "KOSONG" : String(s.activeScore ?? "-")
                      )}</td>`;
                  return `<tr>
                    <td class="col-center">${idx + 1}</td>
                    <td class="col-center">${escapeHtml(String(s.no))}</td>
                    <td>${escapeHtml(s.nama)}</td>
                    <td class="col-center">${escapeHtml(s.lp)}</td>
                    ${scoreCells}
                    <td class="col-center">${escapeHtml(s.activeStatus)}</td>
                  </tr>`;
                })
                .join("");

        const noteText =
          khusus.length > 0
            ? `Catatan (${assessLabel}): ${khusus.map((k) => `${k.nama} (${k.activeScore})`).join(", ")}.`
            : "";

        return `<article class="print-sheet">
          <div class="print-header">
            <h2>${escapeHtml(state.sekolah)} &mdash; Daftar Remedial &amp; Susulan ${escapeHtml(assessLabel)}</h2>
            <p>Kelas: <strong>${escapeHtml(cls.kelas)}</strong> | Mapel: <strong>${escapeHtml(cls.mapel)}</strong> | KKTP: <strong>${state.kktp}</strong> | Sem ${escapeHtml(cls.semester)} TP ${escapeHtml(cls.tp)}</p>
            <p>Guru Mapel: ${escapeHtml(cls.guru)}</p>
          </div>
          <div class="print-summary">
            <span>Penilaian: ${escapeHtml(assessLabel)}</span>
            <span>Total Siswa: ${enriched.length}</span>
            <span>Remedial (&lt; ${state.kktp}): ${rem}</span>
            <span>Susulan (Kosong): ${sus}</span>
            <span>Tuntas: ${tun}</span>
          </div>
          <table class="print-table">
            <thead>
              <tr>
                <th>No</th>
                <th>Absen</th>
                <th>Nama Siswa</th>
                <th>L/P</th>
                ${extraCols}
                <th>Keterangan</th>
              </tr>
            </thead>
            <tbody>${bodyHtml}</tbody>
          </table>
          ${noteText ? `<p class="print-note">${escapeHtml(noteText)}</p>` : ""}
        </article>`;
      })
      .join("");
  }

  function render() {
    const assessLabel = getAssessmentLabel(state.assessment);
    els.pageHeading.textContent = `Rekap Nilai ${assessLabel} \u2014 Remedial & Susulan`;
    els.dataSourceLabel.textContent = state.sourceLabel;
    els.btnResetData.hidden = !state.isImported;
    els.metaLine.textContent = `Semester ${state.classes[0]?.semester || "Ganjil"} \u00b7 TP ${state.classes[0]?.tp || "2026/2027"} \u00b7 KKTP ${state.kktp}`;
    document.querySelectorAll(".kktp-val").forEach((el) => {
      el.textContent = String(state.kktp);
    });

    renderAssessmentTabs();
    renderClassTabs();
    renderPills();

    const activeClasses = getActiveClasses();
    const allRows = enrichStudents(activeClasses);

    const remCount = allRows.filter((s) => s.activeStatus === "REMEDIAL").length;
    const susCount = allRows.filter((s) => s.activeStatus === "SUSULAN").length;
    const tunCount = allRows.filter(
      (s) => s.activeStatus === "TUNTAS" || s.activeStatus === "TERLAMPAUI"
    ).length;

    els.statTotal.textContent = String(allRows.length);
    els.statRemedial.textContent = String(remCount);
    els.statSusulan.textContent = String(susCount);
    els.statTuntas.textContent = String(tunCount);

    if (!hasData()) {
      els.sectionTitle.textContent = "Belum Ada Data";
      els.sectionSub.textContent = "Import file Excel dulu";
      els.headRow.innerHTML = "";
      els.tbody.innerHTML = "";
      els.emptyState.hidden = false;
      els.emptyStateText.textContent = "Belum ada data. Klik \"Pilih File Excel\" di atas.";
      els.footnote.textContent = "";
      els.rowCount.textContent = "0 ditampilkan";
      els.printContainer.innerHTML = "";
      return;
    }

    if (state.classId === "all" && activeClasses.length > 1) {
      els.sectionTitle.textContent = `${assessLabel} \u2014 Semua Kelas (${activeClasses.length} Kelas)`;
      els.sectionSub.textContent = `Guru Mapel: ${activeClasses[0]?.guru || "-"}`;
    } else if (activeClasses[0]) {
      const cls = activeClasses[0];
      els.sectionTitle.textContent = `${assessLabel} \u2014 ${cls.kelas} (${cls.mapel})`;
      els.sectionSub.textContent = `Guru Mapel: ${cls.guru} \u00b7 KKTP ${state.kktp}`;
    }

    const q = state.search.trim().toLowerCase();
    const filtered = allRows.filter((s) => {
      if (!matchesStatus(s)) return false;
      if (q && !s.nama.toLowerCase().includes(q)) return false;
      return true;
    });

    els.rowCount.textContent = `${filtered.length} ditampilkan`;

    const showClassCol = state.classId === "all" && activeClasses.length > 1;
    const cols = [
      { label: "No", center: true },
      { label: "Absen", center: true },
    ];
    if (showClassCol) cols.push({ label: "Kelas", center: false });
    cols.push({ label: "Nama Siswa", center: false });
    cols.push({ label: "L/P", center: true });
    if (state.showDetails) {
      cols.push({ label: "UH 1", center: true });
      cols.push({ label: "UH 2", center: true });
      cols.push({ label: "PTS", center: true });
      cols.push({ label: "PAS", center: true });
    } else {
      cols.push({ label: `Nilai ${assessLabel}`, center: true });
    }
    cols.push({ label: `Ket. ${assessLabel}`, center: true });

    els.headRow.innerHTML = cols
      .map((c) => `<th class="${c.center ? "col-center" : ""}">${c.label}</th>`)
      .join("");

    if (filtered.length === 0) {
      els.tbody.innerHTML = "";
      els.emptyState.hidden = false;
      els.emptyStateText.textContent = "Tidak ada siswa yang sesuai dengan filter.";
    } else {
      els.emptyState.hidden = true;
      els.tbody.innerHTML = filtered
        .map((s, idx) => {
          const rowCls = s.activeStatus === "SUSULAN" ? "row-susulan" : "";
          const cells = [
            `<td class="col-center">${idx + 1}</td>`,
            `<td class="col-center">${escapeHtml(String(s.no))}</td>`,
          ];
          if (showClassCol) {
            cells.push(`<td>${escapeHtml(s.kelas)} <small>(${escapeHtml(s.mapel)})</small></td>`);
          }
          cells.push(`<td class="col-name">${escapeHtml(s.nama)}</td>`);
          cells.push(`<td class="col-center">${escapeHtml(s.lp)}</td>`);
          if (state.showDetails) {
            cells.push(`<td class="col-center">${escapeHtml(s.uh1 ?? "-")}</td>`);
            cells.push(`<td class="col-center">${escapeHtml(s.uh2 ?? "-")}</td>`);
            cells.push(`<td class="col-center">${escapeHtml(s.pts ?? "-")}</td>`);
            cells.push(`<td class="col-center">${escapeHtml(s.pas ?? "-")}</td>`);
          } else {
            cells.push(`<td class="col-center">${formatScoreCell(s.activeScore, s.activeStatus)}</td>`);
          }
          cells.push(`<td class="col-center">${formatStatusBadge(s.activeStatus)}</td>`);
          return `<tr class="${rowCls}">${cells.join("")}</tr>`;
        })
        .join("");
    }

    const khusus = allRows.filter((s) => s.activeStatus === "KHUSUS");
    const noteParts = [
      `Aturan ${assessLabel} (KKTP ${state.kktp}): Nilai < ${state.kktp} = Remedial, Nilai Kosong = Susulan.`,
    ];
    if (khusus.length > 0) {
      const list = khusus.map((k) => `${k.nama} (${k.kelas}: ${k.activeScore})`).join(", ");
      noteParts.push(`Catatan khusus: ${list}.`);
    }
    els.footnote.textContent = noteParts.join(" ");

    renderPrintSheets(activeClasses);
  }

  function renderClassPng(cls) {
    const assessLabel = getAssessmentLabel(state.assessment);
    const enriched = cls.students.map((s) => {
      const { value, status } = evaluateScore(s[state.assessment], state.kktp);
      return { ...s, activeScore: value, activeStatus: status };
    });

    const items = enriched.filter((s) => {
      if (state.statusFilter === "all") return true;
      if (state.statusFilter === "TUNTAS_ALL") {
        return s.activeStatus === "TUNTAS" || s.activeStatus === "TERLAMPAUI";
      }
      if (state.statusFilter === "REMEDIAL") return s.activeStatus === "REMEDIAL";
      if (state.statusFilter === "SUSULAN") return s.activeStatus === "SUSULAN";
      return s.activeStatus === "REMEDIAL" || s.activeStatus === "SUSULAN";
    });
    const khusus = enriched.filter((s) => s.activeStatus === "KHUSUS");

    const W = 1080;
    const PAD = 36;
    const CW = W - PAD * 2;
    const HEADER_H = 190;
    const SUMMARY_H = 64;
    const THEAD_H = 46;
    const ROW_H = 42;
    const FOOTER_H = khusus.length > 0 ? 74 : 50;
    const GAP = 16;
    const rowsCount = Math.max(1, items.length);
    const H = PAD + HEADER_H + GAP + SUMMARY_H + GAP + THEAD_H + rowsCount * ROW_H + FOOTER_H + PAD;

    const canvas = document.createElement("canvas");
    canvas.width = W;
    canvas.height = H;
    const ctx = canvas.getContext("2d");

    ctx.fillStyle = "#f1f5f9";
    ctx.fillRect(0, 0, W, H);

    const roundRect = (x, y, w, h, r, fill, stroke) => {
      ctx.beginPath();
      ctx.roundRect(x, y, w, h, r);
      if (fill) {
        ctx.fillStyle = fill;
        ctx.fill();
      }
      if (stroke) {
        ctx.strokeStyle = stroke;
        ctx.lineWidth = 1.5;
        ctx.stroke();
      }
    };

    const grad = ctx.createLinearGradient(PAD, PAD, W - PAD, PAD + HEADER_H);
    grad.addColorStop(0, "#0f172a");
    grad.addColorStop(1, "#1e3a8a");
    roundRect(PAD, PAD, CW, HEADER_H, 16, grad);

    ctx.fillStyle = "#93c5fd";
    ctx.font = "bold 15px sans-serif";
    ctx.fillText(state.sekolah.toUpperCase(), PAD + 26, PAD + 40);

    ctx.fillStyle = "#ffffff";
    ctx.font = "bold 28px sans-serif";
    ctx.fillText(`DAFTAR REMEDIAL & SUSULAN ${assessLabel}`, PAD + 26, PAD + 80);

    ctx.fillStyle = "#e0f2fe";
    ctx.font = "bold 16px sans-serif";
    ctx.fillText(
      `KELAS: ${cls.kelas}   |   MAPEL: ${cls.mapel}   |   KKTP: ${state.kktp}   |   SEM ${cls.semester.toUpperCase()} ${cls.tp}`,
      PAD + 26,
      PAD + 122
    );

    ctx.fillStyle = "#cbd5e1";
    ctx.font = "15px sans-serif";
    ctx.fillText(`Guru Mapel: ${cls.guru}`, PAD + 26, PAD + 160);

    let y = PAD + HEADER_H + GAP;
    const boxW = (CW - 24) / 3;
    const rem = enriched.filter((s) => s.activeStatus === "REMEDIAL").length;
    const sus = enriched.filter((s) => s.activeStatus === "SUSULAN").length;

    roundRect(PAD, y, boxW, SUMMARY_H, 12, "#fff7ed", "#fed7aa");
    ctx.fillStyle = "#9a3412";
    ctx.font = "bold 13px sans-serif";
    ctx.fillText(`REMEDIAL (< ${state.kktp})`, PAD + 18, y + 25);
    ctx.fillStyle = "#ea580c";
    ctx.font = "bold 22px sans-serif";
    ctx.fillText(`${rem} Siswa`, PAD + 18, y + 50);

    const b2x = PAD + boxW + 12;
    roundRect(b2x, y, boxW, SUMMARY_H, 12, "#eff6ff", "#bfdbfe");
    ctx.fillStyle = "#1e40af";
    ctx.font = "bold 13px sans-serif";
    ctx.fillText("SUSULAN (KOSONG)", b2x + 18, y + 25);
    ctx.fillStyle = "#2563eb";
    ctx.font = "bold 22px sans-serif";
    ctx.fillText(`${sus} Siswa`, b2x + 18, y + 50);

    const b3x = PAD + (boxW + 12) * 2;
    roundRect(b3x, y, boxW, SUMMARY_H, 12, "#ffffff", "#cbd5e1");
    ctx.fillStyle = "#475569";
    ctx.font = "bold 13px sans-serif";
    ctx.fillText("DITAMPILKAN", b3x + 18, y + 25);
    ctx.fillStyle = "#0f172a";
    ctx.font = "bold 22px sans-serif";
    ctx.fillText(`${items.length} Siswa`, b3x + 18, y + 50);

    y += SUMMARY_H + GAP;
    const tableH = THEAD_H + rowsCount * ROW_H;
    roundRect(PAD, y, CW, tableH, 12, "#ffffff", "#cbd5e1");
    roundRect(PAD, y, CW, THEAD_H, [12, 12, 0, 0], "#1e293b");

    ctx.fillStyle = "#f8fafc";
    ctx.font = "bold 14px sans-serif";
    ctx.textAlign = "center";
    ctx.fillText("NO", PAD + 32, y + 29);
    ctx.fillText("ABSEN", PAD + 100, y + 29);
    ctx.fillText("L/P", PAD + 636, y + 29);
    ctx.fillText(`NILAI ${assessLabel}`, PAD + 738, y + 29);
    ctx.fillText("KETERANGAN", PAD + 908, y + 29);
    ctx.textAlign = "left";
    ctx.fillText("NAMA SISWA", PAD + 148, y + 29);

    let ry = y + THEAD_H;
    if (items.length === 0) {
      ctx.fillStyle = "#475569";
      ctx.font = "15px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText("Tidak ada siswa pada filter ini.", W / 2, ry + 26);
      ctx.textAlign = "left";
      ry += ROW_H;
    } else {
      items.forEach((item, idx) => {
        if (item.activeStatus === "SUSULAN") {
          ctx.fillStyle = "#eff6ff";
          ctx.fillRect(PAD + 1, ry, CW - 2, ROW_H);
        } else if (idx % 2 === 1) {
          ctx.fillStyle = "#f8fafc";
          ctx.fillRect(PAD + 1, ry, CW - 2, ROW_H);
        }
        ctx.strokeStyle = "#e2e8f0";
        ctx.beginPath();
        ctx.moveTo(PAD, ry + ROW_H);
        ctx.lineTo(PAD + CW, ry + ROW_H);
        ctx.stroke();

        const ty = ry + 27;
        ctx.textAlign = "center";
        ctx.fillStyle = "#475569";
        ctx.font = "15px sans-serif";
        ctx.fillText(String(idx + 1), PAD + 32, ty);
        ctx.fillText(String(item.no), PAD + 100, ty);
        ctx.fillText(item.lp, PAD + 636, ty);

        ctx.font = "bold 16px sans-serif";
        ctx.fillStyle =
          item.activeStatus === "SUSULAN"
            ? "#2563eb"
            : item.activeStatus === "REMEDIAL"
              ? "#dc2626"
              : "#15803d";
        ctx.fillText(
          item.activeStatus === "SUSULAN" ? "KOSONG" : String(item.activeScore ?? "-"),
          PAD + 738,
          ty
        );

        ctx.textAlign = "left";
        ctx.fillStyle = "#0f172a";
        ctx.font = "bold 15px sans-serif";
        ctx.fillText(item.nama, PAD + 148, ty);

        const bx = PAD + 836;
        const by = ry + 7;
        const isSus = item.activeStatus === "SUSULAN";
        const isRem = item.activeStatus === "REMEDIAL";
        roundRect(
          bx,
          by,
          144,
          28,
          14,
          isSus ? "#dbeafe" : isRem ? "#ffedd5" : "#dcfce7",
          isSus ? "#60a5fa" : isRem ? "#fb923c" : "#4ade80"
        );
        ctx.textAlign = "center";
        ctx.font = "bold 13px sans-serif";
        ctx.fillStyle = isSus ? "#1d4ed8" : isRem ? "#c2410c" : "#15803d";
        ctx.fillText(item.activeStatus, bx + 72, by + 19);
        ctx.textAlign = "left";

        ry += ROW_H;
      });
    }

    const fy = ry + 26;
    ctx.fillStyle = "#64748b";
    ctx.font = "13px sans-serif";
    if (khusus.length > 0) {
      ctx.fillText(
        `Catatan: ${khusus.map((k) => `${k.nama} (${k.activeScore})`).join(", ")}`,
        PAD + 4,
        fy
      );
      ctx.fillText(
        `Sumber: Kolom ${assessLabel} (KKTP ${state.kktp}). Nilai < ${state.kktp} = Remedial, Nilai Kosong = Susulan.`,
        PAD + 4,
        fy + 22
      );
    } else {
      ctx.fillText(
        `Sumber: Kolom ${assessLabel} (KKTP ${state.kktp}). Nilai < ${state.kktp} = Remedial, Nilai Kosong = Susulan.`,
        PAD + 4,
        fy
      );
    }

    const link = document.createElement("a");
    link.download = `${assessLabel.replace(/\s+/g, "_")}_${cls.kelas.replace(/\s+/g, "_")}_${cls.mapel.replace(/\s+/g, "_")}.png`;
    link.href = canvas.toDataURL("image/png");
    link.click();
  }

  function buildWhatsAppText() {
    const assessLabel = getAssessmentLabel(state.assessment);
    const activeClasses = getActiveClasses();
    const lines = [`*DAFTAR REMEDIAL & SUSULAN ${assessLabel} (KKTP ${state.kktp})*`];
    for (const cls of activeClasses) {
      const need = cls.students
        .map((s) => ({ ...s, ...evaluateScore(s[state.assessment], state.kktp) }))
        .filter((s) => s.status === "REMEDIAL" || s.status === "SUSULAN");
      if (need.length === 0) continue;
      lines.push("");
      lines.push(`*${cls.kelas} - ${cls.mapel}*`);
      need.forEach((s, i) => {
        const nilaiStr = s.status === "SUSULAN" ? "KOSONG" : s.value;
        lines.push(`${i + 1}. ${s.nama} (${nilaiStr} - ${s.status})`);
      });
    }
    return lines.join("\n");
  }

  els.excelInput.addEventListener("change", (e) => {
    handleFiles(e.target.files);
    e.target.value = "";
  });

  els.dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    els.dropzone.classList.add("drag-over");
  });

  els.dropzone.addEventListener("dragleave", () => {
    els.dropzone.classList.remove("drag-over");
  });

  els.dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    els.dropzone.classList.remove("drag-over");
    handleFiles(e.dataTransfer.files);
  });

  els.kktpInput.addEventListener("change", (e) => {
    const val = Math.max(1, Math.min(100, Number(e.target.value) || 75));
    e.target.value = String(val);
    state.kktp = val;
    render();
  });

  els.btnResetData.addEventListener("click", () => {
    state.classes = [];
    state.isImported = false;
    state.classId = "all";
    state.sourceLabel = EMPTY_SOURCE_LABEL;
    els.excelInput.value = "";
    render();
    showToast("Data dikosongkan");
  });

  els.searchInput.addEventListener("input", (e) => {
    state.search = e.target.value;
    render();
  });

  els.toggleDetail.addEventListener("change", (e) => {
    state.showDetails = e.target.checked;
    render();
  });

  els.btnPrint.addEventListener("click", () => {
    window.print();
  });

  els.btnDownloadPng.addEventListener("click", () => {
    const active = getActiveClasses();
    if (active.length === 0) {
      showToast("Belum ada data untuk diunduh");
      return;
    }
    active.forEach((cls, idx) => {
      setTimeout(() => renderClassPng(cls), idx * 180);
    });
    showToast(`Mengunduh ${active.length} gambar PNG`);
  });

  els.btnCopyWa.addEventListener("click", async () => {
    const text = buildWhatsAppText();
    try {
      await navigator.clipboard.writeText(text);
      showToast("Teks pengumuman WA tersalin");
    } catch {
      const ta = document.createElement("textarea");
      ta.value = text;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand("copy");
      document.body.removeChild(ta);
      showToast("Teks pengumuman WA tersalin");
    }
  });

  render();
})();
