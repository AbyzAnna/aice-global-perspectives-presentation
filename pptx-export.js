// In-browser PPTX export. Two entry points:
//   1) Top-bar "Export this deck" — uses window.PRESENTATION as source.
//   2) Bottom converter — parses textarea Markdown-lite into slides.

(function () {
  const A = { ink: "1C1C1C", inkSoft: "4A4A4A", paper: "FFFFFF", bg: "F5F1EA",
              accent: "C0653A", accentSoft: "F0D9C8", blue: "5A6FB8", green: "3AA676",
              rule: "E6DFD2" };

  function newDeck() {
    const pptx = new PptxGenJS();
    pptx.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
    pptx.title = "AICE Global Perspectives AS Presentation";
    pptx.author = (window.PRESENTATION && window.PRESENTATION.meta && window.PRESENTATION.meta.student) || "Student";
    pptx.company = "AICE Global Perspectives AS · 9239/03";
    return pptx;
  }

  // ---- Shared chrome ----
  function addChrome(slide, pptx, num, total, sectionLabel) {
    slide.background = { color: A.paper };
    // Top rule
    slide.addShape(pptx.ShapeType.rect, { x: 0.5, y: 0.45, w: 12.33, h: 0.02, fill: { color: A.accent }, line: { color: A.accent } });
    // Footer
    slide.addText("Anna Abyzova · AICE Global Perspectives AS · 9239/03 · Centre U0444", {
      x: 0.5, y: 7.05, w: 9, h: 0.3, fontSize: 9, fontFace: "Calibri", color: A.inkSoft
    });
    slide.addText(`${num} / ${total}`, {
      x: 11.83, y: 7.05, w: 1, h: 0.3, fontSize: 9, fontFace: "Calibri", color: A.inkSoft, align: "right"
    });
    if (sectionLabel) {
      slide.addText(sectionLabel, {
        x: 0.5, y: 0.18, w: 12, h: 0.22, fontSize: 9, fontFace: "Calibri", bold: true,
        color: A.accent, charSpacing: 3
      });
    }
  }

  // ---- Title slide ----
  function addTitle(pptx, s, num, total) {
    const slide = pptx.addSlide();
    slide.background = { color: A.bg };
    const m = window.PRESENTATION ? window.PRESENTATION.meta : {};

    slide.addText((m.course || "AICE Global Perspectives AS") + " · " + (m.syllabus || "9239/03"), {
      x: 0.8, y: 1.0, w: 11.7, h: 0.4, fontSize: 12, fontFace: "Calibri", bold: true,
      color: A.accent, charSpacing: 4
    });
    slide.addText(s.title, {
      x: 0.8, y: 1.6, w: 11.7, h: 2.0, fontSize: 50, fontFace: "Georgia", bold: true,
      color: A.ink, valign: "top"
    });
    slide.addText(s.subtitle || "", {
      x: 0.8, y: 3.6, w: 11.0, h: 1.0, fontSize: 22, fontFace: "Georgia", italic: true,
      color: A.inkSoft
    });

    const metaPairs = [
      ["Student", m.student], ["Teacher", m.teacher], ["Date", m.date],
      ["Centre / Candidate", `${m.centerNumber} / ${m.candidateNumber}`]
    ];
    metaPairs.forEach((p, i) => {
      const y = 5.0 + i * 0.32;
      slide.addText(p[0].toUpperCase(), {
        x: 0.8, y, w: 2.4, h: 0.3, fontSize: 9, fontFace: "Calibri", bold: true,
        color: A.ink, charSpacing: 2
      });
      slide.addText(p[1] || "", {
        x: 3.3, y, w: 6, h: 0.3, fontSize: 12, fontFace: "Calibri", color: A.inkSoft
      });
    });

    slide.addText(`${num} / ${total}`, {
      x: 11.83, y: 7.05, w: 1, h: 0.3, fontSize: 9, fontFace: "Calibri", color: A.inkSoft, align: "right"
    });
    if (s.notes) slide.addNotes(s.notes);
  }

  // ---- Question slide ----
  function addQuestion(pptx, s, num, total) {
    const slide = pptx.addSlide();
    addChrome(slide, pptx, num, total, "RESEARCH QUESTION");
    slide.addText(s.title, {
      x: 0.5, y: 0.7, w: 12.3, h: 0.8, fontSize: 32, fontFace: "Georgia", bold: true, color: A.ink
    });
    // Accent bar
    slide.addShape(pptx.ShapeType.rect, { x: 0.5, y: 2.2, w: 0.08, h: 3.3, fill: { color: A.accent }, line: { color: A.accent } });
    slide.addShape(pptx.ShapeType.rect, { x: 0.5, y: 2.2, w: 12.3, h: 3.3, fill: { color: "FBF7F1" }, line: { color: A.rule } });
    slide.addShape(pptx.ShapeType.rect, { x: 0.5, y: 2.2, w: 0.08, h: 3.3, fill: { color: A.accent }, line: { color: A.accent } });
    slide.addText(s.questionText, {
      x: 0.95, y: 2.5, w: 11.5, h: 2.0, fontSize: 24, fontFace: "Georgia", color: A.ink, valign: "top"
    });
    if (s.sub) slide.addText(s.sub, {
      x: 0.95, y: 4.7, w: 11.5, h: 0.6, fontSize: 14, fontFace: "Calibri", italic: true, color: A.inkSoft
    });
    if (s.notes) slide.addNotes(s.notes);
  }

  // ---- Content slide ----
  function addContent(pptx, s, num, total) {
    const slide = pptx.addSlide();
    addChrome(slide, pptx, num, total);
    slide.addText(s.title, {
      x: 0.5, y: 0.6, w: 12.3, h: 0.8, fontSize: 30, fontFace: "Georgia", bold: true, color: A.ink
    });
    if (s.sub) slide.addText(s.sub, {
      x: 0.5, y: 1.35, w: 12.3, h: 0.5, fontSize: 14, fontFace: "Georgia", italic: true, color: A.inkSoft
    });
    if (s.bullets && s.bullets.length) {
      slide.addText(s.bullets.map((b) => ({ text: b, options: { bullet: { code: "25CF" }, paraSpaceAfter: 8 } })), {
        x: 0.7, y: s.sub ? 2.0 : 1.6, w: 11.9, h: 4.8,
        fontSize: 17, fontFace: "Calibri", color: A.ink, valign: "top"
      });
    }
    if (s.notes) slide.addNotes(s.notes);
  }

  // ---- Compare slide ----
  function addCompare(pptx, s, num, total) {
    const slide = pptx.addSlide();
    addChrome(slide, pptx, num, total);
    slide.addText(s.title, {
      x: 0.5, y: 0.6, w: 12.3, h: 0.8, fontSize: 30, fontFace: "Georgia", bold: true, color: A.ink
    });
    const colW = 5.85, gap = 0.3, x0 = 0.5;
    s.columns.forEach((c, i) => {
      const x = x0 + i * (colW + gap);
      slide.addShape(pptx.ShapeType.rect, { x, y: 1.7, w: colW, h: 5.0, fill: { color: "FBF7F1" }, line: { color: A.rule } });
      slide.addText(c.heading, {
        x: x + 0.3, y: 1.85, w: colW - 0.6, h: 0.5, fontSize: 18, fontFace: "Georgia", bold: true, color: A.accent
      });
      slide.addText(
        c.items.map((it) => ({ text: it, options: { bullet: { code: "2014" }, paraSpaceAfter: 6 } })),
        { x: x + 0.4, y: 2.4, w: colW - 0.7, h: 4.2, fontSize: 13, fontFace: "Calibri", color: A.inkSoft, valign: "top" }
      );
    });
    if (s.notes) slide.addNotes(s.notes);
  }

  // ---- References ----
  function addRefs(pptx, s, num, total) {
    const slide = pptx.addSlide();
    addChrome(slide, pptx, num, total, "REFERENCES");
    slide.addText(s.title, {
      x: 0.5, y: 0.6, w: 12.3, h: 0.6, fontSize: 26, fontFace: "Georgia", bold: true, color: A.ink
    });
    slide.addText(
      s.items.map((r, i) => ({
        text: `${i + 1}.  ${r}`,
        options: { paraSpaceAfter: 8 }
      })),
      { x: 0.6, y: 1.35, w: 12.1, h: 5.5, fontSize: 11, fontFace: "Calibri", color: A.inkSoft, valign: "top" }
    );
    if (s.notes) slide.addNotes(s.notes);
  }

  // ---- Chart slide ----
  function addChart(pptx, s, num, total) {
    const slide = pptx.addSlide();
    addChrome(slide, pptx, num, total);
    slide.addText(s.title, {
      x: 0.5, y: 0.6, w: 12.3, h: 0.7, fontSize: 28, fontFace: "Georgia", bold: true, color: A.ink
    });

    const hasBullets = s.bullets && s.bullets.length;
    const bulletW = hasBullets ? 5.5 : 0;
    const chartX = hasBullets ? 6.4 : 1.5;
    const chartW = hasBullets ? 6.4 : 10.3;

    if (hasBullets) {
      slide.addText(s.bullets.map((b) => ({ text: b, options: { bullet: { code: "25CF" }, paraSpaceAfter: 8 } })), {
        x: 0.7, y: 1.6, w: bulletW, h: 5.0, fontSize: 15, fontFace: "Calibri", color: A.ink, valign: "top"
      });
    }

    // Chart card
    slide.addShape(pptx.ShapeType.rect, {
      x: chartX, y: 1.6, w: chartW, h: 5.0, fill: { color: "FBF7F1" }, line: { color: A.rule }
    });
    slide.addText(s.chart.title, {
      x: chartX + 0.2, y: 1.7, w: chartW - 0.4, h: 0.4, fontSize: 11, fontFace: "Calibri",
      bold: true, color: A.inkSoft, align: "center", charSpacing: 2
    });

    const chartArea = { x: chartX + 0.25, y: 2.15, w: chartW - 0.5, h: 4.3 };
    const c = s.chart;
    if (c.type === "bar") {
      const colors = c.signed
        ? c.data.map((v) => (v >= 0 ? A.green : A.accent))
        : Array(c.data.length).fill((c.color || A.blue).replace("#", ""));
      slide.addChart(pptx.ChartType.bar, [{
        name: c.title, labels: c.labels.map(l => l.replace(/\n/g, " ")), values: c.data
      }], {
        ...chartArea,
        barDir: "col", chartColors: colors,
        showLegend: false,
        showValue: true, dataLabelFontSize: 9, dataLabelFontFace: "Calibri", dataLabelColor: A.ink,
        catAxisLabelFontSize: 9, catAxisLabelFontFace: "Calibri",
        valAxisLabelFontSize: 9, valAxisLabelFontFace: "Calibri",
        plotArea: { fill: { color: "FBF7F1" } }
      });
    } else if (c.type === "line") {
      slide.addChart(pptx.ChartType.line,
        c.datasets.map((d) => ({
          name: d.label, labels: c.labels, values: d.data
        })),
        {
          ...chartArea,
          chartColors: c.datasets.map((d) => d.color.replace("#", "")),
          showLegend: true, legendPos: "b", legendFontSize: 9, legendFontFace: "Calibri",
          lineSmooth: true, lineSize: 2,
          catAxisLabelFontSize: 9, catAxisLabelFontFace: "Calibri",
          valAxisLabelFontSize: 9, valAxisLabelFontFace: "Calibri",
          plotArea: { fill: { color: "FBF7F1" } }
        }
      );
    } else if (c.type === "doughnut") {
      const palette = [A.blue, A.accent, A.green, "E0B341", "7A5FB8"];
      slide.addChart(pptx.ChartType.doughnut, [{
        name: c.title, labels: c.labels, values: c.data
      }], {
        ...chartArea,
        chartColors: palette.slice(0, c.labels.length),
        showLegend: true, legendPos: "r", legendFontSize: 10, legendFontFace: "Calibri",
        showPercent: true, dataLabelFontSize: 9, dataLabelColor: "FFFFFF",
        holeSize: 60
      });
    }

    if (s.notes) slide.addNotes(s.notes);
  }

  // ---- Build full deck from PRESENTATION ----
  function buildDeck() {
    const pptx = newDeck();
    const slides = PRESENTATION.slides;
    slides.forEach((s, i) => {
      const num = i + 1, total = slides.length;
      if (s.type === "title") addTitle(pptx, s, num, total);
      else if (s.type === "question") addQuestion(pptx, s, num, total);
      else if (s.type === "chart") addChart(pptx, s, num, total);
      else if (s.type === "compare") addCompare(pptx, s, num, total);
      else if (s.type === "references") addRefs(pptx, s, num, total);
      else addContent(pptx, s, num, total);
    });
    return pptx;
  }

  function exportDeck() {
    if (!window.PPTX_IS_READY()) return;
    const pptx = buildDeck();
    const fn = PRESENTATION.meta.fileName || "Presentation";
    pptx.writeFile({ fileName: `${fn}.pptx` })
      .then(() => window.toast && window.toast(`Downloaded ${fn}.pptx`))
      .catch((e) => { console.error(e); window.toast && window.toast("Export failed — see console"); });
  }

  // ---- Text → slides parser ----
  // # Title       → starts a new slide; subsequent lines are bullets
  // - text        → bullet (also * text)
  // > text        → speaker notes
  // ---           → explicit slide break (resets — next non-blank line should be a # title)
  function parseText(input) {
    const blocks = [];
    let cur = null;
    const flush = () => { if (cur) { blocks.push(cur); cur = null; } };

    input.split(/\r?\n/).forEach((raw) => {
      const line = raw.trim();
      if (!line) return;
      if (/^-{3,}$/.test(line)) { flush(); return; }
      if (line.startsWith("#")) {
        flush();
        cur = { title: line.replace(/^#+\s*/, ""), bullets: [], notes: "" };
        return;
      }
      if (!cur) cur = { title: "Untitled slide", bullets: [], notes: "" };
      if (line.startsWith("> ")) {
        cur.notes += (cur.notes ? " " : "") + line.slice(2);
      } else if (/^[-*•]\s/.test(line)) {
        cur.bullets.push(line.replace(/^[-*•]\s+/, ""));
      } else {
        // Plain prose under a header — treat as bullet so it shows up.
        cur.bullets.push(line);
      }
    });
    flush();
    return blocks;
  }

  function convertAndDownload() {
    if (!window.PPTX_IS_READY()) return;
    const input = document.getElementById("converter-input").value;
    if (!input.trim()) { window.toast("Paste some text first."); return; }
    const blocks = parseText(input);
    if (!blocks.length) { window.toast("Couldn't find any slides in that text."); return; }

    const pptx = newDeck();
    blocks.forEach((b, i) => {
      const slide = pptx.addSlide();
      addChrome(slide, pptx, i + 1, blocks.length);
      slide.addText(b.title, {
        x: 0.5, y: 0.6, w: 12.3, h: 0.9, fontSize: 30, fontFace: "Georgia", bold: true, color: A.ink
      });
      if (b.bullets.length) {
        slide.addText(b.bullets.map((t) => ({ text: t, options: { bullet: { code: "25CF" }, paraSpaceAfter: 8 } })), {
          x: 0.7, y: 1.7, w: 11.9, h: 5.0, fontSize: 17, fontFace: "Calibri", color: A.ink, valign: "top"
        });
      }
      if (b.notes) slide.addNotes(b.notes);
    });

    const fn = (PRESENTATION && PRESENTATION.meta && PRESENTATION.meta.fileName) || "Presentation";
    pptx.writeFile({ fileName: `${fn}.pptx` })
      .then(() => window.toast && window.toast(`Downloaded ${fn}.pptx (${blocks.length} slides)`))
      .catch((e) => { console.error(e); window.toast && window.toast("Export failed — see console"); });
  }

  // Sample loader — pre-fills converter with the IRR essay in Markdown-lite form
  const SAMPLE = `# Sleeplessness in the Shadows
- Neurobiological interventions, minority stress, and the limits of treating sleep alone
- AICE Global Perspectives AS · 9239/03
> Hello, my name is Anna Abyzova and today I'm presenting on adolescent sleep disorders in LGBT+ youth.
---
# Why this matters
- Adolescent sleep loss is a public health crisis
- LGBT+ teens face a double burden: biology + minority stress
- Today's question: can biology alone fix what society is breaking?
> Before the research question, I want us to ground ourselves in why this matters.
---
# My research question
- To what extent can neurobiological interventions treat adolescent sleep disorder resulting from minority stress if they lack integrated psychosocial support?
> Three moving parts: biology, identity-based stress, and what's missing between them.
---
# Local lens — Miami
- One of the most diverse school districts in the US
- LGBT+ teens report higher rates of sleep disruption locally
- Climate, screen culture, and late school start debates layer on top
> Now that I've shown how this lives in my own community, let's zoom out nationally.
---
# National scope
- ~73% of US high schoolers get less than 8 hours of sleep (CDC)
- LGBT+ teens consistently report worse sleep quality than peers
> The gap between LGBT+ and cisgender peers is the entry point for this whole conversation.
---
# Neurobiological lens
- Palmer et al. (2023): 50+ years of evidence, bidirectional cycle of sleep and emotion
- Howarth & Miller (2024): sleep actively drives mental health
- LaBerge et al. (2018): galantamine RCT — significant lucid dreaming effect
- Salamanca-Sanabria et al. (2025): digital CBT-I works across 18 RCTs
- de Zambotti et al. (2022): VR meditation lowers cortisol
> Biology is real and the interventions work — partially.
---
# Psychosocial lens
- Dosani (2004): the root cause is social, not chemical
- No medication fixes family rejection or peer harassment
- Bauducco et al. (2019): sleep hygiene alone failed without addressing daytime stress
> The biology can't fix conditions made by society.
---
# Source evaluation
- Palmer (2023) — Psychological Bulletin: top-tier peer-reviewed
- LaBerge (2018) — PLOS ONE: gold-standard RCT design
- Salamanca-Sanabria (2025) — npj Digital Medicine: Nature-family journal
- Bauducco (2019) — year-long real-world data
- Dosani (2004) — BMJ clinical commentary
> I trust these sources for distinct reasons: methodology, peer review, and longitudinal data.
---
# Where sources agree and disagree
- Agree: sleep + mental health are bidirectional
- Agree: real-world context matters for sustained effect
- Tension: tech enthusiasm vs. social-context primacy
- Tension: lucid dreaming as cure vs. as luxury
> I find the integrative voices most convincing.
---
# My solution
- Integrated adolescent sleep clinics inside schools
- Digital CBT-I + weekly identity-affirming counseling
- Nurses trained to screen for sleep + minority stress
- Partnerships with local LGBT+ community orgs
> All components already exist — the combination is what's new.
---
# Implications
- Clinicians: measure flourishing, not just sleep hours
- Schools: environment is part of the prescription
- Families: support is the most evidence-based intervention
- Policy: fund integration as standard of care
> If we get this right, the implications ripple outward.
---
# Limitations
- Most studies didn't focus specifically on LGBT+ teens
- LaBerge (2018) used adult hobbyists
- de Zambotti (2022) had small sample
- Bauducco (2019) was quasi-experimental
- More direct research on minority-stressed teens is needed
> Being honest about gaps strengthens the work.
---
# Conclusion
- Neurobiological interventions are real and they work — partially
- They cannot fix the social conditions causing the disorder
- Biology can help us get there; it cannot do it alone
> Thank you for listening.
`;

  function init() {
    document.getElementById("btn-export-top").addEventListener("click", exportDeck);
    document.getElementById("btn-convert").addEventListener("click", convertAndDownload);
    document.getElementById("btn-clear").addEventListener("click", () => {
      document.getElementById("converter-input").value = "";
    });
    document.getElementById("btn-load-sample").addEventListener("click", () => {
      document.getElementById("converter-input").value = SAMPLE.trim();
      window.toast && window.toast("Loaded the IRR sample — click Convert.");
    });

    // Filename preview
    if (window.PRESENTATION && PRESENTATION.meta && PRESENTATION.meta.fileName) {
      document.getElementById("filename-preview").textContent = PRESENTATION.meta.fileName + ".pptx";
    }
  }

  window.PPTX_IS_READY = function () {
    if (typeof PptxGenJS === "undefined") {
      window.toast && window.toast("PPTX library still loading — try again in a moment.");
      return false;
    }
    return true;
  };

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
