"use strict";
      const $ = (s) => document.querySelector(s),
        $$ = (s) => [...document.querySelectorAll(s)];
      const MONTHS = [
        "Janvier",
        "Février",
        "Mars",
        "Avril",
        "Mai",
        "Juin",
        "Juillet",
        "Août",
        "Septembre",
        "Octobre",
        "Novembre",
        "Décembre",
      ];
      const REQUIRED = [
        ["invoice", "NUM FACTURE", ["NUM FACTURE"]],
        ["date", "DATE FACTURE", ["DATE FACTURE"]],
        ["act", "PRESTATION", ["PRESTATION"]],
        ["centre", "ENTITE", ["ENTITE"]],
        ["ttc", "MONTANT TTC", ["MONTANT TTC"]],
        ["ht", "MONTANT HT", ["MONTANT HT"]],
        ["vat", "TVA", ["TVA"]],
        ["care", "CATEGORIE", ["CATEGORIE"]],
        ["year", "ANNEE", ["ANNEE"]],
        ["month", "MOIS", ["MOIS"]],
        ["quarter", "QUARTER", ["QUARTER", "TRIMESTRE"]],
        ["operator", "INTERVENANT", ["INTERVENANT"]],
      ];
      let rows = [],
        originalRows = [],
        fileMeta = {},
        charts = {},
        currentPage = "overview",
        invoicePage = 1,
        sortState = { key: "date", dir: -1 },
        filteredInvoiceRows = [];
      const euro = (n) =>
        n == null || !Number.isFinite(n)
          ? "Non disponible"
          : new Intl.NumberFormat("fr-FR", {
              style: "currency",
              currency: "EUR",
            }).format(n);
      const number = (n) =>
        new Intl.NumberFormat("fr-FR", { maximumFractionDigits: 2 }).format(n);
      const pct = (n) =>
        Number.isFinite(n) ? number(n) + " %" : "Non disponible";
      const safe = (v) =>
        v == null || String(v).trim() === ""
          ? "Non renseigné"
          : String(v).trim();
      const norm = (s) =>
        String(s ?? "")
          .normalize("NFD")
          .replace(/[\u0300-\u036f]/g, "")
          .toLowerCase()
          .replace(/[^a-z0-9]/g, "");
      function parseAmount(v) {
        if (v == null || v === "") return null;
        if (typeof v === "number") return Number.isFinite(v) ? v : null;
        let s = String(v)
          .trim()
          .replace(/\s|\u00a0/g, "")
          .replace(/[€$£]/g, "");
        if (!s) return null;
        if (s.includes(",") && s.includes(".")) {
          if (s.lastIndexOf(",") > s.lastIndexOf("."))
            s = s.replace(/\./g, "").replace(",", ".");
          else s = s.replace(/,/g, "");
        } else if (s.includes(",")) s = s.replace(",", ".");
        const n = Number(s);
        return Number.isFinite(n) ? n : null;
      }
      function parseDate(v, cell) {
        if (v instanceof Date && !isNaN(v)) return v;
        if (typeof v === "number" && v > 0) {
          const d = XLSX.SSF.parse_date_code(v);
          if (d) return new Date(d.y, d.m - 1, d.d);
        }
        if (typeof v === "string" && v.trim()) {
          const s = v.trim();
          let m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
          if (m) {
            let y = +m[3];
            if (y < 100) y += y < 50 ? 2000 : 1900;
            return new Date(y, +m[2] - 1, +m[1]);
          }
          const d = new Date(s);
          if (!isNaN(d)) return d;
        }
        return null;
      }
      function excelDateFormat(wb, sheet, cell) {
        const v = cell?.v;
        if (
          cell?.t === "n" &&
          typeof v === "number" &&
          cell.z &&
          XLSX.SSF.is_date(cell.z)
        )
          return parseDate(v);
        return parseDate(v);
      }
      function detectSheet(wb) {
        let best = null;
        for (const name of wb.SheetNames) {
          const ws = wb.Sheets[name],
            grid = XLSX.utils.sheet_to_json(ws, {
              header: 1,
              defval: null,
              raw: true,
              range: 0,
            });
          for (let r = 0; r < Math.min(grid.length, 30); r++) {
            const heads = grid[r] || [],
              map = {};
            heads.forEach((h, i) => {
              const n = norm(h);
              if (!n) return;
              for (const [key, label, aliases] of REQUIRED) {
                if (aliases.some((a) => norm(a) === n) || norm(label) === n)
                  map[key] = i;
              }
            });
            const score = Object.keys(map).length;
            if (!best || score > best.score)
              best = { name, ws, headerRow: r, map, score, headers: heads };
            if (score === REQUIRED.length) return best;
          }
        }
        return best;
      }
      async function loadFile(file) {
        const status = $("#welcomeStatus");
        status.textContent = "Lecture et validation du classeur…";
        try {
          if (!window.XLSX)
            throw Error(
              "La bibliothèque SheetJS locale est introuvable. Vérifiez le dossier assets puis rechargez la page.",
            );
          const buffer = await file.arrayBuffer();
          const wb = XLSX.read(buffer, { type: "array", cellDates: true });
          const found = detectSheet(wb);
          if (!found || found.score < REQUIRED.length) {
            const missing = REQUIRED.filter((x) => found?.map[x[0]] == null).map(
              (x) => x[1],
            );
            throw Error(
              "Aucune feuille ne contient toutes les colonnes attendues." +
                (found
                  ? " Meilleure correspondance : « " +
                    found.name +
                    " » (" +
                    found.score +
                    "/" +
                    REQUIRED.length +
                    ")."
                  : "") +
                " Colonnes manquantes : " +
                missing.join(", ") +
                ".",
            );
          }
          const data = XLSX.utils.sheet_to_json(found.ws, {
            header: 1,
            defval: null,
            raw: true,
            range: found.headerRow + 1,
          });
          const parsed = [];
          let rejected = 0,
            invalidDates = 0,
            invalidAmounts = 0;
          for (let i = 0; i < data.length; i++) {
            const a = data[i];
            if (!a || a.every((v) => v == null || String(v).trim() === ""))
              continue;
            const get = (k) => a[found.map[k]];
            const dateCell =
              found.ws[
                XLSX.utils.encode_cell({
                  r: found.headerRow + 1 + i,
                  c: found.map.date,
                })
              ];
            const date =
              excelDateFormat(wb, found.name, dateCell) ||
              parseDate(get("date"));
            const invoice = safe(get("invoice"));
            const ttc = parseAmount(get("ttc")),
              ht = parseAmount(get("ht")),
              vat = parseAmount(get("vat"));
            if (
              invoice === "Non renseigné" &&
              !date &&
              ttc == null &&
              ht == null &&
              vat == null
            ) {
              rejected++;
              continue;
            }
            if (!date) invalidDates++;
            if (
              [get("ttc"), get("ht"), get("vat")].some(
                (v) => v != null && v !== "",
              ) &&
              [ttc, ht, vat].some((v) => v == null)
            )
              invalidAmounts++;
            const yr = date
              ? date.getFullYear()
              : Number.isFinite(parseAmount(get("year")))
                ? parseAmount(get("year"))
                : null;
            const mo = date ? date.getMonth() + 1 : parseMonth(get("month"));
            const q = date
              ? Math.floor(date.getMonth() / 3) + 1
              : parseQuarter(get("quarter"));
            parsed.push({
              invoice,
              date,
              act: safe(get("act")),
              centre: safe(get("centre")),
              ttc,
              ht,
              vat,
              care: safe(get("care")),
              year: yr,
              month: mo,
              quarter: q,
              operator: safe(get("operator")),
              sourceRow: found.headerRow + 2 + i,
              raw: a,
            });
          }
          if (!parsed.length)
            throw Error(
              "Le fichier contient des lignes, mais aucune ligne financière exploitable n’a été détectée.",
            );
          rows = parsed;
          originalRows = parsed.slice();
          fileMeta = {
            name: file.name,
            sheet: found.name,
            rows: parsed.length,
            rejected,
            invalidDates,
            invalidAmounts,
            headers: found.headers,
          };
          $("#welcome").classList.add("hidden");
          $("#app").classList.remove("hidden");
          $("#fileName").textContent = file.name;
          $("#sideRows").textContent = parsed.length + " lignes exploitables";
          populateFilters();
          renderAll();
          const notes = [];
          if (rejected)
            notes.push(rejected + " ligne(s) vides/non exploitables ignorées");
          if (invalidDates)
            notes.push(invalidDates + " date(s) non reconnue(s)");
          if (invalidAmounts)
            notes.push(
              invalidAmounts + " ligne(s) avec montant(s) non numérique(s)",
            );
          notify(
            "Fichier chargé : " +
              parsed.length +
              " lignes exploitables · Feuille « " +
              found.name +
              " »." +
              (notes.length ? " Contrôles : " + notes.join(" ; ") + "." : ""),
            notes.length ? "warn" : "good",
          );
        } catch (e) {
          status.innerHTML =
            '<div class="notice error">' + escapeHtml(e.message) + "</div>";
          if (!rows.length) $("#welcome").classList.remove("hidden");
          else notify(e.message, "error");
        }
      }
      function parseMonth(v) {
        if (v == null) return null;
        const n = Number(v);
        if (Number.isInteger(n) && n >= 1 && n <= 12) return n;
        const s = norm(v);
        const i = MONTHS.findIndex(
          (m) => norm(m).startsWith(s) || s.startsWith(norm(m)),
        );
        return i >= 0 ? i + 1 : null;
      }
      function parseQuarter(v) {
        if (v == null) return null;
        const m = String(v).match(/[1-4]/);
        return m ? +m[0] : null;
      }
      function escapeHtml(s) {
        return String(s).replace(
          /[&<>"']/g,
          (c) =>
            ({
              "&": "&amp;",
              "<": "&lt;",
              ">": "&gt;",
              '"': "&quot;",
              "'": "&#39;",
            })[c],
        );
      }
      function notify(msg, type = "good") {
        $("#globalNotice").innerHTML =
          '<div class="notice ' + type + '">' + escapeHtml(msg) + "</div>";
        setTimeout(() => {
          $("#globalNotice").innerHTML = "";
        }, 7000);
      }
      function unique(key) {
        return [
          ...new Set(
            rows
              .map((r) => r[key])
              .filter((v) => v != null && v !== "Non renseigné"),
          ),
        ].sort((a, b) =>
          typeof a === "number"
            ? a - b
            : String(a).localeCompare(String(b), "fr"),
        );
      }
      function fillSelect(id, values, allLabel) {
        const el = $(id);
        const old = el.value;
        el.innerHTML =
          '<option value="">' +
          allLabel +
          "</option>" +
          values
            .map(
              (v) =>
                '<option value="' +
                escapeHtml(v) +
                '">' +
                escapeHtml(v) +
                "</option>",
            )
            .join("");
        if (values.map(String).includes(old)) el.value = old;
      }
      function populateFilters() {
        fillSelect("#fYear", unique("year"), "Toutes les années");
        fillSelect("#fOperator", unique("operator"), "Tous");
        fillSelect("#fCentre", unique("centre"), "Tous");
        fillSelect("#fCare", unique("care"), "Tous");
        $("#fMonth").innerHTML =
          '<option value="">Tous les mois</option>' +
          MONTHS.map(
            (m, i) => '<option value="' + (i + 1) + '">' + m + "</option>",
          ).join("");
      }
      function getFiltered() {
        const y = $("#fYear").value,
          mo = $("#fMonth").value,
          q = $("#fQuarter").value,
          op = $("#fOperator").value,
          ce = $("#fCentre").value,
          ca = $("#fCare").value,
          st = $("#fStart").value,
          en = $("#fEnd").value;
        return rows.filter(
          (r) =>
            (!y || String(r.year) === y) &&
            (!mo || String(r.month) === mo) &&
            (!q || String(r.quarter) === q) &&
            (!op || r.operator === op) &&
            (!ce || r.centre === ce) &&
            (!ca || r.care === ca) &&
            (!st || !r.date || r.date >= new Date(st + "T00:00:00")) &&
            (!en || !r.date || r.date <= new Date(en + "T23:59:59")),
        );
      }
      function stats(data) {
        const sum = (k) => data.reduce((s, r) => s + (r[k] ?? 0), 0),
          valid = (k) => data.some((r) => r[k] != null);
        const invoices = new Set(
          data
            .filter((r) => r.invoice !== "Non renseigné")
            .map((r) => r.invoice),
        );
        return {
          ttc: valid("ttc") ? sum("ttc") : null,
          ht: valid("ht") ? sum("ht") : null,
          vat: valid("vat") ? sum("vat") : null,
          lines: data.length,
          invoices: invoices.size,
          avg:
            invoices.size && valid("ttc") ? sum("ttc") / invoices.size : null,
          operators: new Set(
            data.map((r) => r.operator).filter((v) => v !== "Non renseigné"),
          ).size,
          centres: new Set(
            data.map((r) => r.centre).filter((v) => v !== "Non renseigné"),
          ).size,
          cares: new Set(
            data.map((r) => r.care).filter((v) => v !== "Non renseigné"),
          ).size,
        };
      }
      function aggregate(data, key) {
        const m = new Map();
        data.forEach((r) => {
          const k = r[key] ?? "Non disponible";
          if (!m.has(k))
            m.set(k, {
              key: k,
              ttc: 0,
              ht: 0,
              vat: 0,
              lines: 0,
              invoices: new Set(),
            });
          const o = m.get(k);
          o.ttc += r.ttc ?? 0;
          o.ht += r.ht ?? 0;
          o.vat += r.vat ?? 0;
          o.lines++;
          if (r.invoice !== "Non renseigné") o.invoices.add(r.invoice);
        });
        return [...m.values()]
          .map((o) => ({
            ...o,
            invoices: o.invoices.size,
            avg: o.invoices ? o.ttc / o.invoices : null,
          }))
          .sort((a, b) => b.ttc - a.ttc);
      }
      function sumKey(data, key, metric) {
        return data.reduce(
          (s, r) => s + (r[key] === metric ? (r.ttc ?? 0) : 0),
          0,
        );
      }
      function comparison(data) {
        if (!data.length) return null;
        const dated = data.filter((r) => r.date);
        if (!dated.length) return null;
        const min = Math.min(...dated.map((r) => r.date.getTime())),
          max = Math.max(...dated.map((r) => r.date.getTime()));
        const span = max - min + 86400000,
          prevStart = min - span,
          prevEnd = min - 1;
        const prev = rows.filter(
          (r) =>
            r.date &&
            r.date.getTime() >= prevStart &&
            r.date.getTime() <= prevEnd &&
            matchesNonDateFilters(r),
        );
        return {
          current: stats(data),
          previous: stats(prev),
          has: prev.length > 0,
        };
      }
      function matchesNonDateFilters(r) {
        return (
          (!$("#fYear").value || String(r.year) === $("#fYear").value) &&
          (!$("#fMonth").value || String(r.month) === $("#fMonth").value) &&
          (!$("#fQuarter").value ||
            String(r.quarter) === $("#fQuarter").value) &&
          (!$("#fOperator").value || r.operator === $("#fOperator").value) &&
          (!$("#fCentre").value || r.centre === $("#fCentre").value) &&
          (!$("#fCare").value || r.care === $("#fCare").value)
        );
      }
      function kpiCard(label, value, icon, delta) {
        let d = "";
        if (
          delta &&
          delta.has &&
          delta.current != null &&
          delta.previous != null
        ) {
          const diff = delta.current - delta.previous,
            pc =
              delta.previous !== 0
                ? (diff / Math.abs(delta.previous)) * 100
                : null;
          d =
            '<span class="delta ' +
            (diff > 0 ? "pos" : diff < 0 ? "neg" : "neutral") +
            '">' +
            (diff > 0 ? "▲ " : diff < 0 ? "▼ " : "• ") +
            euro(diff) +
            "</span><span>vs période précédente " +
            (pc == null ? "(%) non calculable" : "(" + pct(pc) + ")") +
            "</span>";
        } else d = "<span>Comparaison non disponible</span>";
        return (
          '<div class="kpi"><div class="kpi-top">' +
          label +
          '<span class="kpi-icon">' +
          icon +
          '</span></div><div class="kpi-value">' +
          value +
          '</div><div class="kpi-foot">' +
          d +
          "</div></div>"
        );
      }
      function renderKpis(target, data) {
        const s = stats(data),
          c = comparison(data),
          p = c?.previous;
        const delta = (cur, prev) =>
          c?.has ? { has: true, current: cur, previous: prev } : null;
        $(target).innerHTML = [
          kpiCard(
            "Chiffre d’affaires TTC",
            euro(s.ttc),
            "€",
            delta(s.ttc, p?.ttc),
          ),
          kpiCard("Chiffre d’affaires HT", euro(s.ht), "↗", delta(s.ht, p?.ht)),
          kpiCard("Total TVA", euro(s.vat), "%", delta(s.vat, p?.vat)),
          kpiCard(
            "Factures uniques",
            number(s.invoices),
            "▤",
            delta(s.invoices, p?.invoices),
          ),
          kpiCard("Panier moyen TTC", euro(s.avg), "◉", delta(s.avg, p?.avg)),
          kpiCard("Intervenants distincts", number(s.operators), "♙", null),
          kpiCard("Entités distinctes", number(s.centres), "⌂", null),
          kpiCard("Catégories", number(s.cares), "✣", null),
        ].join("");
      }
      const palette = [
        "#2878f0",
        "#16b8c5",
        "#0c9b82",
        "#e99a35",
        "#8a6ce0",
        "#d94d59",
        "#4b9ed0",
        "#9caa43",
        "#e078aa",
        "#65758b",
      ];
      function destroyChart(id) {
        if (charts[id]) {
          charts[id].destroy();
          delete charts[id];
        }
      }
      function makeChart(id, type, labels, datasets, opts = {}) {
        const canvas = $(id);
        if (!canvas) return;
        destroyChart(id);
        if (!window.Chart) {
          canvas.parentElement.innerHTML =
            '<div class="empty">Chart.js local est introuvable. Vérifiez le dossier assets puis rechargez la page.</div>';
          return;
        }
        charts[id] = new Chart(canvas, {
          type,
          data: { labels, datasets },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            interaction: { mode: "index", intersect: false },
            plugins: {
              legend: {
                position: "bottom",
                labels: {
                  usePointStyle: true,
                  boxWidth: 7,
                  font: { size: 10 },
                },
              },
              tooltip: {
                callbacks: {
                  label: (c) =>
                    c.dataset.label +
                    ": " +
                    (opts.money === false ? number(c.raw) : euro(c.raw)),
                },
              },
            },
            scales:
              type === "doughnut"
                ? {}
                : {
                    x: {
                      grid: { display: false },
                      ticks: { font: { size: 10 }, maxRotation: 0 },
                    },
                    y: {
                      beginAtZero: true,
                      grid: { color: "#edf1f6" },
                      ticks: {
                        font: { size: 10 },
                        callback: (v) =>
                          opts.money === false
                            ? number(v)
                            : new Intl.NumberFormat("fr-FR", {
                                notation: "compact",
                                maximumFractionDigits: 1,
                              }).format(v),
                      },
                    },
                  },
            ...opts.options,
          },
        });
      }
      function yearsIn(data) {
        return [
          ...new Set(data.map((r) => r.year).filter(Number.isFinite)),
        ].sort((a, b) => a - b);
      }
      function renderAll() {
        const data = getFiltered();
        $("#filterSummary").textContent = activeFilterText();
        $("#printMeta").textContent =
          "Fichier : " +
          fileMeta.name +
          " · Feuille : " +
          fileMeta.sheet +
          " · " +
          new Date().toLocaleString("fr-FR") +
          " · Filtres : " +
          (activeFilterText() || "aucun");
        renderKpis("#overviewKpis", data);
        renderOverview(data);
        renderKpis("#revenueKpis", data);
        renderRevenue(data);
        renderTime(data);
        renderDimensionPage("operator", data);
        renderDimensionPage("care", data);
        renderDimensionPage("centre", data);
        renderPivot();
        renderInvoices();
      }
      function activeFilterText() {
        const labels = [];
        [
          ["#fYear", "Année"],
          ["#fMonth", "Mois"],
          ["#fQuarter", "Trimestre"],
          ["#fOperator", "Intervenant"],
          ["#fCentre", "Entité"],
          ["#fCare", "Catégorie"],
        ].forEach(([id, l]) => {
          if ($(id).value)
            labels.push(l + ": " + $(id).selectedOptions[0].text);
        });
        if ($("#fStart").value) labels.push("Du " + $("#fStart").value);
        if ($("#fEnd").value) labels.push("Au " + $("#fEnd").value);
        return labels.join(" · ");
      }
      function renderOverview(d) {
        const ys = yearsIn(d);
        const ann = ys.map((y) => {
          const a = d.filter((r) => r.year === y);
          return { ttc: stats(a).ttc ?? 0, ht: stats(a).ht ?? 0 };
        });
        makeChart("#annualChart", "bar", ys.map(String), [
          {
            label: "CA TTC",
            data: ann.map((x) => x.ttc),
            backgroundColor: "#2878f0",
            borderRadius: 5,
          },
          {
            label: "CA HT",
            data: ann.map((x) => x.ht),
            backgroundColor: "#16b8c5",
            borderRadius: 5,
          },
        ]);
        const monthly = MONTHS.map((m, i) =>
          d.reduce((s, r) => s + (r.month === i + 1 ? (r.ttc ?? 0) : 0), 0),
        );
        const colors = palette;
        const md = ys.map((y, i) => ({
          label: String(y),
          data: MONTHS.map((m, mi) =>
            d
              .filter((r) => r.year === y && r.month === mi + 1)
              .reduce((s, r) => s + (r.ttc ?? 0), 0),
          ),
          borderColor: colors[i % colors.length],
          backgroundColor: colors[i % colors.length],
          tension: 0.3,
          spanGaps: false,
        }));
        makeChart(
          "#monthlyChart",
          "line",
          MONTHS.map((m) => m.slice(0, 3)),
          md,
        );
        const qds = ys.map((y, i) => ({
          label: String(y),
          data: [1, 2, 3, 4].map((q) =>
            d
              .filter((r) => r.year === y && r.quarter === q)
              .reduce((s, r) => s + (r.ttc ?? 0), 0),
          ),
          backgroundColor: colors[i % colors.length],
          borderRadius: 4,
        }));
        makeChart("#quarterChart", "bar", ["T1", "T2", "T3", "T4"], qds);
        const op = aggregate(d, "operator")
          .filter((x) => x.key !== "Non renseigné")
          .slice(0, 10);
        makeChart(
          "#operatorChart",
          "bar",
          op.map((x) => x.key),
          [
            {
              label: "CA TTC",
              data: op.map((x) => x.ttc),
              backgroundColor: "#2878f0",
              borderRadius: 4,
            },
          ],
          {
            options: {
              indexAxis: "y",
              scales: {
                x: {
                  grid: { color: "#edf1f6" },
                  ticks: {
                    callback: (v) =>
                      new Intl.NumberFormat("fr-FR", {
                        notation: "compact",
                      }).format(v),
                  },
                },
                y: { grid: { display: false } },
              },
            },
          },
        );
        const care = aggregate(d, "care")
          .filter((x) => x.key !== "Non renseigné")
          .slice(0, 10);
        makeChart(
          "#careChart",
          "doughnut",
          care.map((x) => x.key),
          [
            {
              label: "CA TTC",
              data: care.map((x) => x.ttc),
              backgroundColor: palette,
              borderWidth: 0,
            },
          ],
          {
            options: {
              plugins: {
                tooltip: {
                  callbacks: {
                    label: (c) =>
                      c.label +
                      ": " +
                      euro(c.raw) +
                      " (" +
                      pct(stats(d).ttc ? (c.raw / stats(d).ttc) * 100 : null) +
                      ")",
                  },
                },
              },
            },
          },
        );
        const ce = aggregate(d, "centre")
          .filter((x) => x.key !== "Non renseigné")
          .slice(0, 10);
        makeChart(
          "#centreChart",
          "bar",
          ce.map((x) => x.key),
          [
            {
              label: "CA TTC",
              data: ce.map((x) => x.ttc),
              backgroundColor: "#2878f0",
            },
            {
              label: "CA HT",
              data: ce.map((x) => x.ht),
              backgroundColor: "#16b8c5",
            },
          ],
          {
            options: {
              indexAxis: "y",
              scales: {
                x: { grid: { color: "#edf1f6" } },
                y: { grid: { display: false } },
              },
            },
          },
        );
      }
      function renderRevenue(d) {
        const ys = yearsIn(d);
        const a = ys.map((y) => stats(d.filter((r) => r.year === y)));
        makeChart("#revAnnual", "bar", ys.map(String), [
          {
            label: "TTC",
            data: a.map((x) => x.ttc ?? 0),
            backgroundColor: "#2878f0",
          },
          {
            label: "HT",
            data: a.map((x) => x.ht ?? 0),
            backgroundColor: "#16b8c5",
          },
        ]);
        const s = stats(d);
        makeChart(
          "#revMix",
          "doughnut",
          ["Montant HT", "TVA", "TTC"],
          [
            {
              data: [s.ht ?? 0, s.vat ?? 0, s.ttc ?? 0],
              backgroundColor: ["#2878f0", "#e99a35", "#16b8c5"],
              borderWidth: 0,
            },
          ],
        );
        $("#annualTable").innerHTML = tableHTML(
          ys.map((y) => {
            const s = stats(d.filter((r) => r.year === y));
            return {
              Année: y,
              "CA TTC": euro(s.ttc),
              "CA HT": euro(s.ht),
              TVA: euro(s.vat),
              "Factures uniques": s.invoices,
              "Panier moyen": euro(s.avg),
            };
          }),
        );
      }
      function renderTime(d) {
        const ys = yearsIn(d);
        let prev = null;
        const annual = ys.map((y) => {
          const s = stats(d.filter((r) => r.year === y));
          const out = {
            Année: y,
            "CA TTC": euro(s.ttc),
            "CA HT": euro(s.ht),
            TVA: euro(s.vat),
            "Factures uniques": s.invoices,
            Lignes: s.lines,
            "Panier moyen": euro(s.avg),
            "Évolution €": prev
              ? euro((s.ttc ?? 0) - (prev.ttc ?? 0))
              : "Non disponible",
            "Évolution %":
              prev && prev.ttc
                ? pct((((s.ttc ?? 0) - prev.ttc) / Math.abs(prev.ttc)) * 100)
                : "Non disponible",
          };
          prev = s;
          return out;
        });
        $("#timeAnnualTable").innerHTML = tableHTML(annual);
        const md = ys.map((y, i) => ({
          label: String(y),
          data: MONTHS.map((m, mi) =>
            d.filter((r) => r.year === y && r.month === mi + 1).length
              ? d
                  .filter((r) => r.year === y && r.month === mi + 1)
                  .reduce((s, r) => s + (r.ttc ?? 0), 0)
              : null,
          ),
          borderColor: palette[i % palette.length],
          backgroundColor: palette[i % palette.length],
          tension: 0.3,
          spanGaps: false,
        }));
        makeChart(
          "#timeMonthly",
          "line",
          MONTHS.map((m) => m.slice(0, 3)),
          md,
        );
        const qd = ys.map((y, i) => ({
          label: String(y),
          data: [1, 2, 3, 4].map((q) => {
            const a = d.filter((r) => r.year === y && r.quarter === q);
            return a.length ? a.reduce((s, r) => s + (r.ttc ?? 0), 0) : null;
          }),
          backgroundColor: palette[i % palette.length],
        }));
        makeChart("#timeQuarter", "bar", ["T1", "T2", "T3", "T4"], qd);
        const monthRows = MONTHS.map((m, i) => {
          const o = { Mois: m };
          ys.forEach((y) => {
            const a = d.filter((r) => r.year === y && r.month === i + 1);
            o[y] = a.length
              ? euro(a.reduce((s, r) => s + (r.ttc ?? 0), 0))
              : "Non disponible";
          });
          return o;
        });
        $("#monthTable").innerHTML = tableHTML(monthRows);
      }
      function renderDimensionPage(dim, d) {
        const cfg = {
          operator: {
            target: "operator",
            label: "opérateur",
            kpi: "#operatorKpis",
            chart: "#operatorPageChart",
            year: "#operatorYearChart",
            table: "#operatorTable",
            chartId: "operatorPageChart",
            yearId: "operatorYearChart",
          },
          care: {
            label: "soin",
            kpi: "#careKpis",
            chart: "#carePageChart",
            year: "#careYearChart",
            table: "#careTable",
          },
          centre: {
            label: "centre",
            kpi: "#centreKpis",
            chart: "#centrePageChart",
            year: "#centreYearChart",
            table: "#centreTable",
          },
        }[dim];
        const ag = aggregate(d, dim).filter((x) => x.key !== "Non renseigné");
        const s = stats(d);
        const top = ag[0];
        const kpi = top
          ? [
              kpiCard(
                "Nombre de " + cfg.label + "s",
                number(ag.length),
                "◈",
                null,
              ),
              kpiCard("Premier contributeur", String(top.key), "★", null),
              kpiCard("CA TTC du premier", euro(top.ttc), "€", null),
              kpiCard(
                "Part du premier",
                pct(s.ttc ? (top.ttc / s.ttc) * 100 : null),
                "%",
                null,
              ),
            ].join("")
          : '<div class="empty">Aucune dimension renseignée dans la sélection.</div>';
        $(cfg.kpi).innerHTML = kpi;
        makeChart(
          cfg.chart,
          "bar",
          ag.slice(0, 15).map((x) => x.key),
          [
            {
              label: "CA TTC",
              data: ag.slice(0, 15).map((x) => x.ttc),
              backgroundColor: "#2878f0",
              borderRadius: 4,
            },
          ],
          {
            options: {
              indexAxis: "y",
              scales: {
                x: { grid: { color: "#edf1f6" } },
                y: { grid: { display: false } },
              },
            },
          },
        );
        const ys = yearsIn(d).slice(-8),
          topItems = ag.slice(0, 5).map((x) => x.key);
        const datasets = topItems.map((key, i) => ({
          label: key,
          data: ys.map((y) =>
            d
              .filter((r) => r.year === y && r[dim] === key)
              .reduce((s, r) => s + (r.ttc ?? 0), 0),
          ),
          borderColor: palette[i % palette.length],
          backgroundColor: palette[i % palette.length],
          tension: 0.3,
        }));
        makeChart(cfg.year, "line", ys.map(String), datasets);
        $(cfg.table).innerHTML = tableHTML(
          ag.map((x) => ({
            [cfg.label.charAt(0).toUpperCase() + cfg.label.slice(1)]: x.key,
            "CA TTC": euro(x.ttc),
            "CA HT": euro(x.ht),
            TVA: euro(x.vat),
            "Factures uniques": x.invoices,
            Lignes: x.lines,
            "Panier moyen": euro(x.avg),
            "Part du CA": pct(s.ttc ? (x.ttc / s.ttc) * 100 : null),
          })),
        );
      }
      function tableHTML(data) {
        if (!data.length)
          return '<div class="empty"><strong>Aucun résultat</strong>Les filtres actifs ne renvoient aucune donnée.</div>';
        const keys = Object.keys(data[0]);
        return (
          '<div class="table-wrap"><table><thead><tr>' +
          keys.map((k) => "<th>" + escapeHtml(k) + "</th>").join("") +
          "</tr></thead><tbody>" +
          data
            .map(
              (row) =>
                "<tr>" +
                keys
                  .map(
                    (k) =>
                      "<td>" + escapeHtml(row[k] ?? "Non disponible") + "</td>",
                  )
                  .join("") +
                "</tr>",
            )
            .join("") +
          "</tbody></table></div>"
        );
      }
      function dimValue(r, k) {
        return k === "operator"
          ? r.operator
          : k === "care"
            ? r.care
            : k === "centre"
              ? r.centre
              : k === "year"
                ? (r.year ?? "Non disponible")
                : k === "month"
                  ? r.month
                    ? MONTHS[r.month - 1]
                    : "Non disponible"
                  : k === "quarter"
                    ? r.quarter
                      ? "T" + r.quarter
                      : "Non disponible"
                    : "Non disponible";
      }
      function metricValue(a, metric) {
        if (metric === "ttc") return a.reduce((s, r) => s + (r.ttc ?? 0), 0);
        if (metric === "ht") return a.reduce((s, r) => s + (r.ht ?? 0), 0);
        if (metric === "vat") return a.reduce((s, r) => s + (r.vat ?? 0), 0);
        if (metric === "count") return a.length;
        if (metric === "invoices")
          return new Set(
            a.map((r) => r.invoice).filter((x) => x !== "Non renseigné"),
          ).size;
        const n = new Set(
          a.map((r) => r.invoice).filter((x) => x !== "Non renseigné"),
        ).size;
        return n ? a.reduce((s, r) => s + (r.ttc ?? 0), 0) / n : null;
      }
      function renderPivot() {
        const body = getFiltered(),
          rk = $("#pivotRows").value,
          ck = $("#pivotCols").value,
          metric = $("#pivotMetric").value;
        if (rk === ck) {
          $("#pivotTable").innerHTML =
            '<div class="notice warn">Choisissez deux dimensions différentes.</div>';
          return;
        }
        const rkeys = [...new Set(body.map((r) => dimValue(r, rk)))].sort(),
          ckeys = [...new Set(body.map((r) => dimValue(r, ck)))].sort();
        if (!body.length) {
          $("#pivotTable").innerHTML =
            '<div class="empty">Aucune donnée pour les filtres sélectionnés.</div>';
          return;
        }
        const fmt = (v) =>
          v == null
            ? "Non disponible"
            : metric === "count" || metric === "invoices"
              ? number(v)
              : euro(v);
        let html =
          '<div class="table-wrap"><table><thead><tr><th>' +
          escapeHtml(rk) +
          "</th>" +
          ckeys
            .map((c) => '<th class="num">' + escapeHtml(c) + "</th>")
            .join("") +
          '<th class="num">Total</th></tr></thead><tbody>';
        rkeys.forEach((rkval) => {
          let total = 0;
          html += "<tr><td>" + escapeHtml(rkval) + "</td>";
          ckeys.forEach((ckval) => {
            const a = body.filter(
                (r) => dimValue(r, rk) === rkval && dimValue(r, ck) === ckval,
              ),
              v = a.length ? metricValue(a, metric) : null;
            if (v != null) total += v;
            html += '<td class="num">' + fmt(v) + "</td>";
          });
          html += '<td class="num"><b>' + fmt(total) + "</b></td></tr>";
        });
        html += "</tbody></table></div>";
        $("#pivotTable").innerHTML = html;
      }
      function renderInvoices() {
        const d = getFiltered();
        const q = norm($("#invoiceSearch").value);
        filteredInvoiceRows = d.filter(
          (r) =>
            !q ||
            [r.invoice, r.act, r.operator, r.centre, r.care].some((v) =>
              norm(v).includes(q),
            ),
        );
        const key = sortState.key,
          dir = sortState.dir;
        filteredInvoiceRows.sort((a, b) => {
          let x = a[key],
            y = b[key];
          if (x instanceof Date) x = x.getTime();
          if (y instanceof Date) y = y.getTime();
          if (x == null) return 1;
          if (y == null) return -1;
          return (
            (typeof x === "number" && typeof y === "number"
              ? x - y
              : String(x).localeCompare(String(y), "fr")) * dir
          );
        });
        const size = Number($("#pageSize").value),
          pages = Math.max(1, Math.ceil(filteredInvoiceRows.length / size));
        invoicePage = Math.min(invoicePage, pages);
        const start = (invoicePage - 1) * size,
          items = filteredInvoiceRows.slice(start, start + size);
        const cols = [
          ["invoice", "NUM FACTURE"],
          ["date", "DATE FACTURE"],
          ["act", "PRESTATION"],
          ["operator", "INTERVENANT"],
          ["centre", "ENTITE"],
          ["ttc", "MONTANT TTC"],
          ["ht", "MONTANT HT"],
          ["vat", "TVA"],
          ["care", "CATEGORIE"],
          ["year", "ANNEE"],
          ["month", "MOIS"],
          ["quarter", "QUARTER"],
        ];
        let html =
          '<div class="table-wrap"><table><thead><tr>' +
          cols
            .map(
              ([k, l]) =>
                '<th><button data-sort="' +
                k +
                '">' +
                l +
                (key === k ? (dir === 1 ? " ↑" : " ↓") : " ↕") +
                "</button></th>",
            )
            .join("") +
          "</tr></thead><tbody>";
        if (items.length === 0)
          html +=
            '<tr><td colspan="' +
            cols.length +
            '" class="empty">Aucune facture ne correspond aux critères.</td></tr>';
        items.forEach((r) => {
          html +=
            "<tr>" +
            cols
              .map(([k]) => {
                let v = r[k];
                if (k === "date")
                  v = v ? r.date.toLocaleDateString("fr-FR") : "Non disponible";
                if (["ttc", "ht", "vat"].includes(k))
                  v = v == null ? "Non disponible" : euro(v);
                if (k === "month") v = v ? MONTHS[v - 1] : "Non disponible";
                if (k === "quarter") v = v ? "T" + v : "Non disponible";
                return "<td>" + escapeHtml(v ?? "Non disponible") + "</td>";
              })
              .join("") +
            "</tr>";
        });
        html += "</tbody></table></div>";
        $("#invoiceTable").innerHTML = html;
        $$("#invoiceTable [data-sort]").forEach((b) =>
          b.addEventListener("click", () => {
            const k = b.dataset.sort;
            sortState = {
              key: k,
              dir: sortState.key === k ? -sortState.dir : 1,
            };
            renderInvoices();
          }),
        );
        $("#invoiceCount").textContent =
          filteredInvoiceRows.length +
          " lignes affichées dans la sélection · " +
          new Set(
            filteredInvoiceRows
              .map((r) => r.invoice)
              .filter((x) => x !== "Non renseigné"),
          ).size +
          " factures uniques";
        $("#pageInfo").textContent = filteredInvoiceRows.length
          ? `Page ${invoicePage} / ${pages} · ${start + 1} à ${Math.min(start + size, filteredInvoiceRows.length)} sur ${filteredInvoiceRows.length}`
          : "0 résultat";
      }
      function csvEscape(v) {
        return '"' + String(v ?? "").replace(/"/g, '""') + '"';
      }
      function downloadCSV(name, headers, data) {
        const lines = [
          headers.map(csvEscape).join(";"),
          ...data.map((r) => headers.map((h) => csvEscape(r[h])).join(";")),
        ];
        const blob = new Blob(["\ufeff" + lines.join("\r\n")], {
          type: "text/csv;charset=utf-8",
        });
        const url = URL.createObjectURL(blob),
          a = document.createElement("a");
        a.href = url;
        a.download = name;
        a.click();
        URL.revokeObjectURL(url);
        notify("Export CSV généré.");
      }
      function exportInvoiceCSV() {
        const cols = [
          ["invoice", "NUM FACTURE"],
          ["date", "DATE FACTURE"],
          ["act", "PRESTATION"],
          ["operator", "INTERVENANT"],
          ["centre", "ENTITE"],
          ["ttc", "MONTANT TTC"],
          ["ht", "MONTANT HT"],
          ["vat", "TVA"],
          ["care", "CATEGORIE"],
          ["year", "ANNEE"],
          ["month", "MOIS"],
          ["quarter", "QUARTER"],
        ];
        downloadCSV(
          "CURNOS_factures_filtrees.csv",
          cols.map((c) => c[1]),
          filteredInvoiceRows.map((r) =>
            Object.fromEntries(
              cols.map(([k, l]) => [
                l,
                k === "date"
                  ? (r.date?.toISOString().slice(0, 10) ?? "")
                  : r[k],
              ]),
            ),
          ),
        );
      }
      function exportSummary() {
        const d = getFiltered(),
          s = stats(d),
          data = [
            { Indicateur: "Fichier", Valeur: fileMeta.name },
            { Indicateur: "Feuille", Valeur: fileMeta.sheet },
            {
              Indicateur: "Filtres actifs",
              Valeur: activeFilterText() || "Aucun",
            },
            { Indicateur: "CA TTC", Valeur: s.ttc },
            { Indicateur: "CA HT", Valeur: s.ht },
            { Indicateur: "TVA", Valeur: s.vat },
            { Indicateur: "Factures uniques", Valeur: s.invoices },
            { Indicateur: "Nombre de lignes", Valeur: s.lines },
            { Indicateur: "Panier moyen TTC", Valeur: s.avg },
          ];
        downloadCSV(
          "CURNOS_synthese_financiere.csv",
          ["Indicateur", "Valeur"],
          data,
        );
      }
      function switchPage(page) {
        currentPage = page;
        $$(".page").forEach((p) =>
          p.classList.toggle("active", p.id === "page-" + page),
        );
        $$("#navigation button").forEach((b) =>
          b.classList.toggle("active", b.dataset.page === page),
        );
        const names = {
          overview: ["Vue d’ensemble", "Pilotage de la performance financière"],
          revenue: [
            "Analyse du chiffre d’affaires",
            "Décomposition et structure des revenus",
          ],
          time: [
            "Analyse temporelle",
            "Lecture multi-années, mensuelle et trimestrielle",
          ],
          operators: [
            "Analyse par opérateur",
            "Contribution et dynamique des opérateurs",
          ],
          care: [
            "Analyse par soin",
            "Performance des soins et affectations machines",
          ],
          centres: [
            "Analyse par centre",
            "Comparaison de la performance des centres",
          ],
          cross: [
            "Analyses croisées",
            "Exploration multidimensionnelle des données",
          ],
          invoices: [
            "Détail des factures",
            "Exploration des lignes issues du classeur",
          ],
        };
        $("#pageTitle").textContent = names[page][0];
        $("#topPageTitle").textContent = names[page][0];
        $("#topSubtitle").textContent = names[page][1];
        $("#pageDescription").textContent = names[page][1];
        if (page === "cross") renderPivot();
        if (page === "invoices") renderInvoices();
        setTimeout(() => Object.values(charts).forEach((c) => c.resize()), 40);
      }
      $("#browseBtn").onclick = () => $("#fileInput").click();
      $("#fileInput").onchange = (e) =>
        e.target.files[0] && loadFile(e.target.files[0]);
      $("#changeFileBtn").onclick = () => $("#replaceInput").click();
      $("#replaceInput").onchange = (e) => {
        if (e.target.files[0]) {
          rows = [];
          originalRows = [];
          $$("canvas").forEach((c) => destroyChart("#" + c.id));
          $("#app").classList.add("hidden");
          $("#welcome").classList.remove("hidden");
          $("#welcomeStatus").textContent = "";
          loadFile(e.target.files[0]);
        }
      };
      const dz = $("#dropzone");
      ["dragenter", "dragover"].forEach((ev) =>
        dz.addEventListener(ev, (e) => {
          e.preventDefault();
          dz.classList.add("drag");
        }),
      );
      ["dragleave", "drop"].forEach((ev) =>
        dz.addEventListener(ev, (e) => {
          e.preventDefault();
          dz.classList.remove("drag");
        }),
      );
      dz.addEventListener("drop", (e) => {
        const f = e.dataTransfer.files[0];
        if (f) loadFile(f);
      });
      $("#navigation").addEventListener("click", (e) => {
        const b = e.target.closest("button[data-page]");
        if (b) switchPage(b.dataset.page);
      });
      [
        "#fYear",
        "#fStart",
        "#fEnd",
        "#fMonth",
        "#fQuarter",
        "#fOperator",
        "#fCentre",
        "#fCare",
      ].forEach((id) =>
        $(id).addEventListener("change", () => {
          invoicePage = 1;
          renderAll();
        }),
      );
      $("#resetFilters").onclick = () => {
        [
          "#fYear",
          "#fStart",
          "#fEnd",
          "#fMonth",
          "#fQuarter",
          "#fOperator",
          "#fCentre",
          "#fCare",
        ].forEach((id) => ($(id).value = ""));
        renderAll();
      };
      $("#buildPivot").onclick = renderPivot;
      $("#invoiceSearch").oninput = () => {
        invoicePage = 1;
        renderInvoices();
      };
      $("#pageSize").onchange = () => {
        invoicePage = 1;
        renderInvoices();
      };
      $("#prevPage").onclick = () => {
        invoicePage = Math.max(1, invoicePage - 1);
        renderInvoices();
      };
      $("#nextPage").onclick = () => {
        invoicePage++;
        renderInvoices();
      };
      $("#exportInvoices").onclick = exportInvoiceCSV;
      $("#exportSummary").onclick = exportSummary;
      $("#printBtn").onclick = () => window.print();
