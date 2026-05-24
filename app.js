// Slide rendering + navigation + chart drawing.
// Reads window.PRESENTATION from content.js.

(function () {
  const state = { index: 0, chart: null };

  const $ = (id) => document.getElementById(id);

  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, (c) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
    }[c]));
  }

  function buildToc() {
    const toc = $("toc");
    toc.innerHTML = "";
    PRESENTATION.slides.forEach((s, i) => {
      const li = document.createElement("li");
      li.dataset.index = i;
      li.innerHTML = `<span class="toc-num">${String(i + 1).padStart(2, "0")}</span>${escapeHtml(s.title)}`;
      li.addEventListener("click", () => go(i));
      toc.appendChild(li);
    });
  }

  function setActiveToc() {
    document.querySelectorAll(".toc li").forEach((li) => {
      li.classList.toggle("active", Number(li.dataset.index) === state.index);
    });
  }

  function renderSlide() {
    const s = PRESENTATION.slides[state.index];
    const host = $("slide");
    host.className = "slide type-" + s.type;

    let html = "";

    if (s.type === "title") {
      const m = PRESENTATION.meta;
      html += `
        <div class="title-eyebrow">${escapeHtml(m.course)} · ${escapeHtml(m.syllabus)}</div>
        <h1 class="title-main">${escapeHtml(s.title)}</h1>
        <div class="title-sub">${escapeHtml(s.subtitle)}</div>
        <dl class="title-meta">
          <dt>Student</dt><dd>${escapeHtml(m.student)}</dd>
          <dt>Teacher</dt><dd>${escapeHtml(m.teacher)}</dd>
          <dt>Date</dt><dd>${escapeHtml(m.date)}</dd>
          <dt>Centre / Candidate</dt><dd>${escapeHtml(m.centerNumber)} / ${escapeHtml(m.candidateNumber)}</dd>
        </dl>`;
    } else {
      html += `<div class="slide-num">Slide ${String(state.index + 1).padStart(2, "0")} of ${PRESENTATION.slides.length}</div>`;
      html += `<h2 class="slide-title">${escapeHtml(s.title)}</h2>`;
      if (s.sub) html += `<div class="slide-sub">${escapeHtml(s.sub)}</div>`;

      if (s.type === "question") {
        html += `
          <div class="question-card">
            <p class="question-text">${escapeHtml(s.questionText)}</p>
            ${s.sub ? `<div class="question-sub">${escapeHtml(s.sub)}</div>` : ""}
          </div>`;
      }

      if (s.bullets && s.bullets.length) {
        html += `<ul class="bullets">${s.bullets.map((b) => `<li>${escapeHtml(b)}</li>`).join("")}</ul>`;
      }

      if (s.type === "chart" && s.chart) {
        html += `
          <div class="chart-wrap">
            <div class="chart-title">${escapeHtml(s.chart.title)}</div>
            <div class="chart-host"><canvas id="chart-canvas"></canvas></div>
          </div>`;
      }

      if (s.type === "compare") {
        html += `<div class="compare-grid">${s.columns.map((c) => `
          <div class="compare-col">
            <h3>${escapeHtml(c.heading)}</h3>
            <ul>${c.items.map((it) => `<li>${escapeHtml(it)}</li>`).join("")}</ul>
          </div>`).join("")}</div>`;
      }

      if (s.type === "references") {
        html += `<ol class="refs-list">${s.items.map((r) => `<li>${escapeHtml(r)}</li>`).join("")}</ol>`;
      }
    }

    host.innerHTML = html;

    // Chart
    if (state.chart) { state.chart.destroy(); state.chart = null; }
    if (s.type === "chart" && s.chart && window.Chart) {
      drawChart(s.chart);
    }

    // Notes
    const notesBody = $("notes-body");
    notesBody.textContent = s.notes || "(no narration notes)";

    // Counter
    $("counter").textContent = `${state.index + 1} / ${PRESENTATION.slides.length}`;
    $("prev").disabled = state.index === 0;
    $("next").disabled = state.index === PRESENTATION.slides.length - 1;

    setActiveToc();
  }

  function drawChart(c) {
    const ctx = document.getElementById("chart-canvas").getContext("2d");
    const base = {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: c.datasets ? true : false, position: "bottom", labels: { font: { family: "Inter", size: 12 } } } },
      scales: {}
    };

    if (c.type === "bar") {
      const colors = c.signed
        ? c.data.map((v) => (v >= 0 ? "#3aa676" : "#c0653a"))
        : Array(c.data.length).fill(c.color || "#5a6fb8");
      state.chart = new Chart(ctx, {
        type: "bar",
        data: {
          labels: c.labels,
          datasets: [{ label: c.title, data: c.data, backgroundColor: colors, borderRadius: 6, borderSkipped: false }]
        },
        options: {
          ...base,
          plugins: { ...base.plugins, legend: { display: false } },
          scales: {
            x: { grid: { display: false }, ticks: { font: { family: "Inter", size: 11 } } },
            y: { grid: { color: "#eee" }, ticks: { font: { family: "Inter", size: 11 } } }
          }
        }
      });
    } else if (c.type === "line") {
      state.chart = new Chart(ctx, {
        type: "line",
        data: {
          labels: c.labels,
          datasets: c.datasets.map((d) => ({
            label: d.label,
            data: d.data,
            borderColor: d.color,
            backgroundColor: d.color + "22",
            tension: 0.32,
            borderWidth: 2.5,
            pointRadius: 3,
            pointBackgroundColor: d.color
          }))
        },
        options: {
          ...base,
          scales: {
            x: { grid: { display: false }, ticks: { font: { family: "Inter", size: 11 } } },
            y: { grid: { color: "#eee" }, ticks: { font: { family: "Inter", size: 11 } } }
          }
        }
      });
    } else if (c.type === "doughnut") {
      const palette = ["#5a6fb8", "#c0653a", "#3aa676", "#e0b341", "#7a5fb8"];
      state.chart = new Chart(ctx, {
        type: "doughnut",
        data: {
          labels: c.labels,
          datasets: [{ data: c.data, backgroundColor: palette.slice(0, c.labels.length), borderWidth: 0 }]
        },
        options: {
          ...base,
          cutout: "62%",
          plugins: { ...base.plugins, legend: { display: true, position: "right", labels: { font: { family: "Inter", size: 12 }, padding: 12 } } }
        }
      });
    }
  }

  function go(i) {
    state.index = Math.max(0, Math.min(PRESENTATION.slides.length - 1, i));
    renderSlide();
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  // Toast helper (also used by exporter)
  window.toast = function (msg) {
    const host = document.getElementById("toast-host");
    const el = document.createElement("div");
    el.className = "toast";
    el.textContent = msg;
    host.appendChild(el);
    setTimeout(() => el.remove(), 2400);
  };

  function init() {
    if (!window.PRESENTATION) return;
    buildToc();
    renderSlide();

    $("prev").addEventListener("click", () => go(state.index - 1));
    $("next").addEventListener("click", () => go(state.index + 1));

    document.addEventListener("keydown", (e) => {
      if (e.target.tagName === "TEXTAREA" || e.target.tagName === "INPUT") return;
      if (e.key === "ArrowRight" || e.key === " ") { e.preventDefault(); go(state.index + 1); }
      if (e.key === "ArrowLeft") { e.preventDefault(); go(state.index - 1); }
    });

    $("notes-toggle").addEventListener("click", () => {
      $("notes-toggle").classList.toggle("open");
      $("notes-body").classList.toggle("open");
    });

    $("btn-print").addEventListener("click", () => window.print());
  }

  // Wait for DOM + content
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
