(() => {
  let currentDoc = null;
  let selectedFile = null;
  let logoBase64 = null;
  let activeFilter = "all";
  let searchQuery = "";
  let expandedNodes = new Set();
  let allExpanded = false;
  let currentDocSessionId = null;
  let currentDocCounted = false;

  const SAVINGS_STORAGE_KEY = "checkoff_studio_cumulative_savings_v1";

  const $ = (id) => document.getElementById(id);

  function loadCumulativeSavings() {
    try {
      const raw = localStorage.getItem(SAVINGS_STORAGE_KEY);
      if (raw) return JSON.parse(raw);
    } catch (_e) {}
    return { docs: 0, minutes: 0, clauses: 0 };
  }

  function saveCumulativeSavings(data) {
    try {
      localStorage.setItem(SAVINGS_STORAGE_KEY, JSON.stringify(data));
    } catch (_e) {}
    renderCumulativeSavings(data);
  }

  function formatDuration(minutes) {
    if (minutes < 60) return `${Math.ceil(minutes)} min`;
    const hrs = minutes / 60;
    return `${hrs.toFixed(1)} hrs`;
  }

  function renderCumulativeSavings(data = loadCumulativeSavings()) {
    const hrs = (data.minutes / 60).toFixed(1);
    const days = (data.minutes / 480).toFixed(1);
    $("cumulativeHoursText").textContent = `Total Saved: ${hrs} hrs`;
    $("cumulativeDocsBadge").textContent = `${data.docs} ${data.docs === 1 ? "doc" : "docs"}`;
    $("popDocsCount").textContent = String(data.docs);
    $("popHoursTotal").textContent = `${hrs} hrs`;
    $("popDaysTotal").textContent = `${days} days`;
    $("popClausesTotal").textContent = String(data.clauses);
  }

  function estimateDocTimeSavedMinutes() {
    if (!currentDoc) return { minutes: 0, clauses: 0, testable: 0, nonTestable: 0, ocrPages: 0 };
    let clauses = 0;
    let testable = 0;
    let nonTestable = 0;

    currentDoc.chapters.forEach((ch) => {
      if (!ch.included) return;
      ch.sections.forEach((sec) => {
        if (!sec.included) return;
        sec.clauses.forEach((cl) => {
          if (!cl.included) return;
          clauses++;
          cl.items.forEach((it) => {
            if (!it.included) return;
            if (it.testable) testable++;
            else nonTestable++;
          });
        });
      });
    });

    if (clauses === 0) return { minutes: 0, clauses: 0, testable: 0, nonTestable: 0, ocrPages: 0 };

    // Generous human-effort estimate (estimating up):
    // 25 min base template/cover/TOC setup + 3.5 min per clause + 1.5 min per Pass/Fail/N/A dropdown + 0.5 min per note/stem + 4 min per OCR page
    const ocrMatch = (currentDoc.parser_mode || "").match(/\((\d+)p\)/);
    const ocrPages = ocrMatch ? parseInt(ocrMatch[1], 10) : 0;
    const rawMinutes = 25 + clauses * 3.5 + testable * 1.5 + nonTestable * 0.5 + ocrPages * 4;
    const roundedUp = Math.ceil(rawMinutes / 5) * 5;
    return { minutes: roundedUp, clauses, testable, nonTestable, ocrPages };
  }

  function showToast(msg) {
    const el = $("toast");
    el.textContent = msg;
    el.classList.add("show");
    clearTimeout(el._timer);
    el._timer = setTimeout(() => el.classList.remove("show"), 3200);
  }

  // Navigation Tabs
  document.querySelectorAll(".nav-tab").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".nav-tab").forEach((b) => b.classList.remove("active"));
      document.querySelectorAll(".tab-panel").forEach((p) => p.classList.remove("active"));
      btn.classList.add("active");
      $(`tab-${btn.dataset.tab}`).classList.add("active");
    });
  });

  // Executive Info & Guardrails Modal
  const infoBackdrop = $("infoModalBackdrop");
  function openInfoModal() {
    infoBackdrop.style.display = "flex";
  }
  function closeInfoModal() {
    infoBackdrop.style.display = "none";
  }
  $("btnOpenInfoModal").addEventListener("click", openInfoModal);
  $("btnCloseInfoModal").addEventListener("click", closeInfoModal);
  $("btnCloseInfoModalFooter").addEventListener("click", closeInfoModal);
  infoBackdrop.addEventListener("click", (e) => {
    if (e.target === infoBackdrop) closeInfoModal();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && infoBackdrop.style.display === "flex") closeInfoModal();
  });

  // Cumulative Savings Popover & Reset
  const savingsPopover = $("savingsPopover");
  $("btnCumulativeSavings").addEventListener("click", (e) => {
    e.stopPropagation();
    const isOpen = savingsPopover.style.display === "block";
    savingsPopover.style.display = isOpen ? "none" : "block";
  });
  document.addEventListener("click", (e) => {
    if (!savingsPopover.contains(e.target) && e.target !== $("btnCumulativeSavings")) {
      savingsPopover.style.display = "none";
    }
  });
  $("btnResetSavings").addEventListener("click", () => {
    saveCumulativeSavings({ docs: 0, minutes: 0, clauses: 0 });
    savingsPopover.style.display = "none";
    showToast("Cumulative time-saved counter reset");
  });
  renderCumulativeSavings();

  // Dropzone & File Input
  const dropzone = $("dropzone");
  const fileInput = $("fileInput");

  function setFile(file) {
    if (!file) return;
    selectedFile = file;
    $("selectedFileName").textContent = `Selected: ${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
    $("btnParse").disabled = false;
  }

  $("btnBrowse").addEventListener("click", (e) => {
    e.stopPropagation();
    fileInput.click();
  });
  dropzone.addEventListener("click", () => fileInput.click());
  fileInput.addEventListener("change", (e) => setFile(e.target.files[0]));

  dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropzone.classList.add("dragover");
  });
  dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("dragover");
    if (e.dataTransfer.files.length) setFile(e.dataTransfer.files[0]);
  });

  // Optional Logo Upload
  $("logoInput").addEventListener("change", (e) => {
    const file = e.target.files[0];
    if (!file) {
      logoBase64 = null;
      $("logoStatus").textContent = "Default header badge";
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      logoBase64 = reader.result;
      $("logoStatus").textContent = `Loaded: ${file.name}`;
    };
    reader.readAsDataURL(file);
  });

  // AI Provider Toggle
  $("aiProvider").addEventListener("change", (e) => {
    const val = e.target.value;
    const fields = $("aiConfigFields");
    if (val === "none") {
      fields.style.display = "none";
      return;
    }
    fields.style.display = "flex";
    $("rowApiKey").style.display = val === "ollama" ? "none" : "flex";
    $("rowEndpoint").style.display = val === "gemini" ? "none" : "flex";
    if (val === "gemini") $("aiModel").placeholder = "gemini-2.5-flash";
    if (val === "ollama") $("aiModel").placeholder = "llama3.1";
    if (val === "azure_openai") $("aiModel").placeholder = "gpt-4o-mini";
  });

  // Load 1-Click Sample
  $("btnLoadSample").addEventListener("click", async () => {
    $("btnLoadSample").disabled = true;
    try {
      const res = await fetch("/api/sample", { method: "POST" });
      if (!res.ok) throw new Error("Failed to load sample");
      const doc = await res.json();
      loadWorkspace(doc);
      showToast("Loaded sample technical standard ($0 offline mode)");
    } catch (err) {
      showToast(`Error: ${err.message}`);
    } finally {
      $("btnLoadSample").disabled = false;
    }
  });

  // Parse Uploaded Document
  $("btnParse").addEventListener("click", async () => {
    if (!selectedFile) return;
    const btn = $("btnParse");
    btn.disabled = true;
    btn.textContent = "Parsing document...";

    try {
      const fd = new FormData();
      fd.append("file", selectedFile);
      fd.append("doc_type", $("docType").value);
      fd.append("ai_provider", $("aiProvider").value);
      fd.append("ai_api_key", $("aiApiKey").value);
      fd.append("ai_model", $("aiModel").value);
      fd.append("ai_endpoint", $("aiEndpoint").value);
      fd.append("translate_to_english", $("translateEnglish").checked ? "true" : "false");

      const res = await fetch("/api/parse", { method: "POST", body: fd });
      if (!res.ok) {
        const errData = await res.json().catch(() => ({}));
        throw new Error(errData.detail || "Parsing failed");
      }
      const doc = await res.json();
      loadWorkspace(doc);
      showToast(`Parsed ${doc.stats.total_clauses} clauses in ${doc.stats.parse_seconds}s ($0.00)`);
    } catch (err) {
      showToast(`Error: ${err.message}`);
    } finally {
      btn.disabled = false;
      btn.textContent = "Parse & Generate Checkoff Draft";
    }
  });

  $("btnNewDoc").addEventListener("click", () => {
    $("workspaceSection").style.display = "none";
    $("topExportActions").style.display = "none";
    $("uploadSection").style.display = "block";
  });

  function loadWorkspace(doc) {
    currentDoc = doc;
    currentDocSessionId = `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
    currentDocCounted = false;
    expandedNodes = new Set();
    allExpanded = false;
    $("btnToggleExpandAll").textContent = "Expand All";

    // Auto-expand the first included chapter so users immediately see Sections & Clauses
    const firstIncIdx = currentDoc.chapters.findIndex((c) => c.included);
    if (firstIncIdx >= 0) {
      expandedNodes.add(`ch-${firstIncIdx}`);
      if (currentDoc.chapters[firstIncIdx].sections.length > 0) {
        expandedNodes.add(`sec-${firstIncIdx}-0`);
      }
    }

    $("uploadSection").style.display = "none";
    $("workspaceSection").style.display = "block";
    $("topExportActions").style.display = "flex";

    const m = currentDoc.metadata;
    $("metaTitle").value = m.title || "";
    $("metaId").value = m.checkoff_id || "";
    $("metaInitials").value = m.author_initials || "";
    $("metaStandard").value = m.standard_name || "";
    $("metaVersion").value = m.standard_version || "";
    $("metaRevDate").value = m.revision_date || "";
    $("metaApprovedBy").value = m.approved_by || "";
    $("metaVersionNote").value = m.version_history_note || "";

    renderChapterTree();
    renderPreview();
    updateKpis();
  }

  // Sync Metadata edits back into currentDoc
  [
    ["metaTitle", "title"],
    ["metaId", "checkoff_id"],
    ["metaInitials", "author_initials"],
    ["metaStandard", "standard_name"],
    ["metaVersion", "standard_version"],
    ["metaRevDate", "revision_date"],
    ["metaApprovedBy", "approved_by"],
    ["metaVersionNote", "version_history_note"],
  ].forEach(([elId, key]) => {
    $(elId).addEventListener("input", (e) => {
      if (currentDoc) currentDoc.metadata[key] = e.target.value;
    });
  });

  function cascadeChapter(ch, checked) {
    ch.included = checked;
    ch.sections.forEach((sec) => cascadeSection(sec, checked));
  }
  function cascadeSection(sec, checked) {
    sec.included = checked;
    sec.clauses.forEach((cl) => cascadeClause(cl, checked));
  }
  function cascadeClause(cl, checked) {
    cl.included = checked;
    cl.items.forEach((it) => (it.included = checked));
  }
  function syncParentFlags() {
    if (!currentDoc) return;
    currentDoc.chapters.forEach((ch) => {
      ch.sections.forEach((sec) => {
        sec.clauses.forEach((cl) => {
          if (cl.items.length > 0) {
            cl.included = cl.items.some((it) => it.included);
          }
        });
        if (sec.clauses.length > 0) {
          sec.included = sec.clauses.some((cl) => cl.included);
        }
      });
      if (ch.sections.length > 0) {
        ch.included = ch.sections.some((sec) => sec.included);
      }
    });
  }

  // Scope Bulk Buttons
  $("btnSelectTech").addEventListener("click", () => {
    if (!currentDoc) return;
    currentDoc.chapters.forEach((ch) => cascadeChapter(ch, !ch.is_informational));
    renderChapterTree();
    renderPreview();
    updateKpis();
  });
  $("btnSelectAll").addEventListener("click", () => {
    if (!currentDoc) return;
    currentDoc.chapters.forEach((ch) => cascadeChapter(ch, true));
    renderChapterTree();
    renderPreview();
    updateKpis();
  });
  $("btnSelectNone").addEventListener("click", () => {
    if (!currentDoc) return;
    currentDoc.chapters.forEach((ch) => cascadeChapter(ch, false));
    renderChapterTree();
    renderPreview();
    updateKpis();
  });

  $("btnToggleExpandAll").addEventListener("click", () => {
    if (!currentDoc) return;
    allExpanded = !allExpanded;
    expandedNodes.clear();
    if (allExpanded) {
      currentDoc.chapters.forEach((ch, chIdx) => {
        expandedNodes.add(`ch-${chIdx}`);
        ch.sections.forEach((sec, secIdx) => {
          expandedNodes.add(`sec-${chIdx}-${secIdx}`);
          sec.clauses.forEach((_cl, clIdx) => {
            expandedNodes.add(`cl-${chIdx}-${secIdx}-${clIdx}`);
          });
        });
      });
    }
    $("btnToggleExpandAll").textContent = allExpanded ? "Collapse All" : "Expand All";
    renderChapterTree();
  });

  // Search & Filter
  $("searchInput").addEventListener("input", (e) => {
    searchQuery = e.target.value.trim().toLowerCase();
    renderPreview();
  });

  document.querySelectorAll(".pill").forEach((pill) => {
    pill.addEventListener("click", () => {
      document.querySelectorAll(".pill").forEach((p) => p.classList.remove("active"));
      pill.classList.add("active");
      activeFilter = pill.dataset.filter;
      renderPreview();
    });
  });

  function updateKpis() {
    if (!currentDoc) return;
    let chaptersSel = 0;
    let clausesSel = 0;
    let testableSel = 0;

    currentDoc.chapters.forEach((ch) => {
      if (!ch.included) return;
      chaptersSel++;
      ch.sections.forEach((sec) => {
        if (!sec.included) return;
        sec.clauses.forEach((cl) => {
          if (!cl.included) return;
          clausesSel++;
          cl.items.forEach((it) => {
            if (it.included && it.testable) testableSel++;
          });
        });
      });
    });

    $("kpiPages").textContent = currentDoc.stats.total_pages || "—";
    $("kpiChapters").textContent = `${chaptersSel} / ${currentDoc.chapters.length}`;
    $("kpiClauses").textContent = clausesSel;
    $("kpiTestable").textContent = testableSel;
    $("kpiTime").textContent = `${currentDoc.stats.parse_seconds}s`;

    const est = estimateDocTimeSavedMinutes();
    $("kpiTimeSaved").textContent = est.minutes > 0 ? `~${formatDuration(est.minutes)}` : "0 min";
    const workdays = (est.minutes / 480).toFixed(1);
    $("kpiTimeSavedSub").textContent =
      est.minutes >= 480 ? `≈ ${workdays} workdays saved` : "vs. manual creation";
  }

  function renderChapterTree() {
    const container = $("chapterTree");
    container.innerHTML = "";

    currentDoc.chapters.forEach((ch, chIdx) => {
      const chKey = `ch-${chIdx}`;
      const chExpanded = expandedNodes.has(chKey);
      const clCount = ch.sections.reduce((acc, s) => acc + s.clauses.length, 0);

      const node = document.createElement("div");
      node.className = `ch-node${ch.is_informational ? " info-node" : ""}`;

      // Level 1: Chapter / Appendix
      const chRow = document.createElement("div");
      chRow.className = "tree-row tree-row-chapter";

      const chToggle = document.createElement("button");
      chToggle.className = "tree-toggle";
      chToggle.textContent = ch.sections.length ? (chExpanded ? "▾" : "▸") : "•";
      chToggle.addEventListener("click", () => {
        if (expandedNodes.has(chKey)) expandedNodes.delete(chKey);
        else expandedNodes.add(chKey);
        renderChapterTree();
      });

      const chLabel = document.createElement("label");
      chLabel.className = "tree-label";
      const chCb = document.createElement("input");
      chCb.type = "checkbox";
      chCb.checked = ch.included;
      chCb.addEventListener("change", () => {
        cascadeChapter(ch, chCb.checked);
        renderChapterTree();
        renderPreview();
        updateKpis();
      });
      const chTxt = document.createElement("span");
      chTxt.className = "tree-text";
      chTxt.textContent = `${ch.chapter_id}: ${ch.title}`;
      const chBadge = document.createElement("span");
      chBadge.className = "ch-count";
      chBadge.textContent = `${clCount} cl`;
      chLabel.append(chCb, chTxt, chBadge);
      chRow.append(chToggle, chLabel);
      node.appendChild(chRow);

      // Level 2: Sections / Subtitles
      if (ch.sections.length) {
        const secWrap = document.createElement("div");
        secWrap.className = `tree-children${chExpanded ? "" : " collapsed"}`;

        if (chExpanded) {
          ch.sections.forEach((sec, secIdx) => {
            const secKey = `sec-${chIdx}-${secIdx}`;
            const secExpanded = expandedNodes.has(secKey);

            const secRow = document.createElement("div");
            secRow.className = "tree-row tree-row-section";

            const secToggle = document.createElement("button");
            secToggle.className = "tree-toggle";
            secToggle.textContent = sec.clauses.length ? (secExpanded ? "▾" : "▸") : "•";
            secToggle.addEventListener("click", () => {
              if (expandedNodes.has(secKey)) expandedNodes.delete(secKey);
              else expandedNodes.add(secKey);
              renderChapterTree();
            });

            const secLabel = document.createElement("label");
            secLabel.className = "tree-label";
            const secCb = document.createElement("input");
            secCb.type = "checkbox";
            secCb.checked = sec.included;
            secCb.addEventListener("change", () => {
              cascadeSection(sec, secCb.checked);
              syncParentFlags();
              renderChapterTree();
              renderPreview();
              updateKpis();
            });
            const secTxt = document.createElement("span");
            secTxt.className = "tree-text";
            secTxt.innerHTML = `<span class="tree-code">${escapeHtml(sec.section_id)}</span> ${escapeHtml(sec.title)}`;
            secLabel.append(secCb, secTxt);
            secRow.append(secToggle, secLabel);
            secWrap.appendChild(secRow);

            // Level 3: Exact Clauses (e.g., 2.1.1, 2.2.1, C.2.3)
            if (sec.clauses.length && secExpanded) {
              const clWrap = document.createElement("div");
              clWrap.className = "tree-children";

              sec.clauses.forEach((cl, clIdx) => {
                const clKey = `cl-${chIdx}-${secIdx}-${clIdx}`;
                const clExpanded = expandedNodes.has(clKey);

                const clRow = document.createElement("div");
                clRow.className = "tree-row tree-row-clause";

                const clToggle = document.createElement("button");
                clToggle.className = "tree-toggle";
                clToggle.textContent = cl.items.length ? (clExpanded ? "▾" : "▸") : "•";
                clToggle.addEventListener("click", () => {
                  if (expandedNodes.has(clKey)) expandedNodes.delete(clKey);
                  else expandedNodes.add(clKey);
                  renderChapterTree();
                });

                const clLabel = document.createElement("label");
                clLabel.className = "tree-label";
                const clCb = document.createElement("input");
                clCb.type = "checkbox";
                clCb.checked = cl.included;
                clCb.addEventListener("change", () => {
                  cascadeClause(cl, clCb.checked);
                  syncParentFlags();
                  renderChapterTree();
                  renderPreview();
                  updateKpis();
                });
                const clTxt = document.createElement("span");
                clTxt.className = "tree-text";
                clTxt.innerHTML = `<span class="tree-code">${escapeHtml(cl.clause_id)}</span> ${escapeHtml(cl.title)}`;
                clLabel.append(clCb, clTxt);
                clRow.append(clToggle, clLabel);
                clWrap.appendChild(clRow);

                // Level 4: Sub-items (a), b), i., ii., iii., NOTE:)
                if (cl.items.length && clExpanded) {
                  const itWrap = document.createElement("div");
                  itWrap.className = "tree-children";

                  cl.items.forEach((it) => {
                    const itRow = document.createElement("div");
                    itRow.className = "tree-row tree-row-item";

                    const itLabel = document.createElement("label");
                    itLabel.className = "tree-label";
                    const itCb = document.createElement("input");
                    itCb.type = "checkbox";
                    itCb.checked = it.included;
                    itCb.addEventListener("change", () => {
                      it.included = itCb.checked;
                      syncParentFlags();
                      renderChapterTree();
                      renderPreview();
                      updateKpis();
                    });

                    const tag = it.label || (it.level === "note" ? "NOTE:" : "Stem");
                    const shortTxt = it.text.length > 58 ? `${it.text.slice(0, 58)}…` : it.text;
                    const itTxt = document.createElement("span");
                    itTxt.className = "tree-text";
                    itTxt.innerHTML = `<span class="tree-code">${escapeHtml(tag)}</span> ${escapeHtml(shortTxt)}`;
                    itLabel.append(itCb, itTxt);
                    itRow.appendChild(itLabel);
                    itWrap.appendChild(itRow);
                  });

                  clWrap.appendChild(itWrap);
                }
              });

              secWrap.appendChild(clWrap);
            }
          });
        }

        node.appendChild(secWrap);
      }

      container.appendChild(node);
    });
  }

  function renderPreview() {
    const container = $("previewContainer");
    container.innerHTML = "";

    const activeChapters = currentDoc.chapters.filter((ch) => ch.included);
    if (!activeChapters.length) {
      container.innerHTML = `<div class="card" style="padding:28px;text-align:center;color:#605e5c;">Select at least one Chapter, Section, or Clause in the left sidebar to preview and export.</div>`;
      return;
    }

    activeChapters.forEach((ch) => {
      const chBlock = document.createElement("div");
      chBlock.className = "chapter-block";

      const chBanner = document.createElement("div");
      chBanner.className = "chapter-banner";
      chBanner.textContent = `${ch.chapter_id}: ${ch.title}`;
      chBlock.appendChild(chBanner);

      const table = document.createElement("table");
      table.className = "checkoff-table";

      // Explicit Hierarchy Columns
      table.innerHTML = `
        <thead>
          <tr>
            <th class="col-keep" style="text-align:center;">Keep</th>
            <th class="col-chapter">Chapter / App.</th>
            <th class="col-section">Section / Subtitle</th>
            <th class="col-clause">Clause</th>
            <th class="col-item-label" style="text-align:center;">Item</th>
            <th>Requirement Text (Click to Edit)</th>
            <th class="col-det" style="text-align:center;">Determination</th>
          </tr>
        </thead>
      `;

      const tbody = document.createElement("tbody");
      let visibleRowsInChapter = 0;

      ch.sections.forEach((sec) => {
        if (!sec.included) return;

        const matchingClauses = sec.clauses.filter((cl) => {
          if (!searchQuery) return true;
          const hay = `${ch.chapter_id} ${ch.title} ${sec.section_id} ${sec.title} ${cl.clause_id} ${cl.title} ${cl.items.map((i) => `${i.label} ${i.text}`).join(" ")}`.toLowerCase();
          return hay.includes(searchQuery);
        });
        if (!matchingClauses.length) return;

        // Section subtitle divider row
        const secTr = document.createElement("tr");
        secTr.className = "checkoff-sec-row";
        const secTd = document.createElement("td");
        secTd.colSpan = 7;
        secTd.textContent = `${sec.section_id}  ${sec.title}`;
        secTr.appendChild(secTd);
        tbody.appendChild(secTr);

        matchingClauses.forEach((cl) => {
          const visibleItems = cl.items.filter((it) => {
            if (activeFilter === "testable") return it.testable;
            if (activeFilter === "notes") return !it.testable || it.level === "note" || it.level === "info";
            return true;
          });
          if (!visibleItems.length) return;

          visibleItems.forEach((it) => {
            visibleRowsInChapter++;
            const tr = document.createElement("tr");
            tr.className = `item-row${!it.included || !cl.included ? " excluded" : ""}`;

            // Col 0: Keep checkbox
            const keepTd = document.createElement("td");
            keepTd.className = "col-keep";
            const keepCb = document.createElement("input");
            keepCb.type = "checkbox";
            keepCb.checked = it.included && cl.included;
            keepCb.title = "Keep or skip this item";
            keepCb.addEventListener("change", () => {
              it.included = keepCb.checked;
              syncParentFlags();
              renderChapterTree();
              renderPreview();
              updateKpis();
            });
            keepTd.appendChild(keepCb);
            tr.appendChild(keepTd);

            // Col 1: Chapter / Appendix
            const chTd = document.createElement("td");
            chTd.className = "col-chapter";
            chTd.textContent = ch.chapter_id;
            tr.appendChild(chTd);

            // Col 2: Section / Subtitle
            const secColTd = document.createElement("td");
            secColTd.className = "col-section";
            secColTd.textContent = `${sec.section_id} ${sec.title}`;
            tr.appendChild(secColTd);

            // Col 3: Exact Clause ID + Title
            const clTd = document.createElement("td");
            clTd.className = "col-clause";
            clTd.innerHTML = `<span class="col-clause-id">${escapeHtml(cl.clause_id)}</span><span class="col-clause-title">${escapeHtml(cl.title)}</span>`;
            tr.appendChild(clTd);

            // Col 4: Sub-item Label (a), b), i., ii., iii., NOTE:, Stem)
            const lblTd = document.createElement("td");
            lblTd.className = "col-item-label";
            const badgeText = it.label || (it.level === "note" ? "NOTE:" : it.level === "info" ? "Info" : "Stem");
            let badgeClass = "item-badge";
            if (it.level === "letter") badgeClass += " item-badge-letter";
            else if (it.level === "roman") badgeClass += " item-badge-roman";
            else if (it.level === "note") badgeClass += " item-badge-note";
            lblTd.innerHTML = `<span class="${badgeClass}">${escapeHtml(badgeText)}</span>`;
            tr.appendChild(lblTd);

            // Col 5: Requirement Text (inline editable)
            const txtTd = document.createElement("td");
            txtTd.className = "req-text-cell";
            if (it.level === "note") txtTd.classList.add("item-note");
            const editable = document.createElement("span");
            editable.className = "item-text-edit";
            editable.contentEditable = "true";
            editable.textContent = it.text;
            editable.addEventListener("blur", () => {
              it.text = editable.textContent.trim();
            });
            txtTd.appendChild(editable);
            tr.appendChild(txtTd);

            // Col 6: Determination Preview + Toggle
            const detTd = document.createElement("td");
            detTd.className = "col-det";
            const detWrap = document.createElement("div");
            detWrap.style.display = "flex";
            detWrap.style.flexDirection = "column";
            detWrap.style.alignItems = "center";
            detWrap.style.gap = "5px";

            if (it.testable) {
              const mock = document.createElement("div");
              mock.className = "word-dropdown-mock";
              mock.innerHTML = `<span>Choose an item.</span><span>▾</span>`;
              detWrap.appendChild(mock);
            } else {
              const span = document.createElement("span");
              span.className = "muted-small";
              span.textContent = it.level === "note" ? "Note (No dropdown)" : "Stem / Info";
              detWrap.appendChild(span);
            }

            const btnDrop = document.createElement("button");
            btnDrop.className = `mini-toggle${it.testable ? " active" : ""}`;
            btnDrop.textContent = it.testable ? "Dropdown: ON" : "Dropdown: OFF";
            btnDrop.addEventListener("click", () => {
              it.testable = !it.testable;
              renderPreview();
              updateKpis();
            });
            detWrap.appendChild(btnDrop);
            detTd.appendChild(detWrap);
            tr.appendChild(detTd);

            tbody.appendChild(tr);
          });
        });
      });

      if (visibleRowsInChapter > 0) {
        table.appendChild(tbody);
        chBlock.appendChild(table);
        container.appendChild(chBlock);
      } else if (!searchQuery) {
        const emptyMsg = document.createElement("div");
        emptyMsg.style.padding = "12px 16px";
        emptyMsg.style.color = "#605e5c";
        emptyMsg.style.fontSize = "12.5px";
        emptyMsg.textContent = "No matching clauses in this chapter under the current filter.";
        chBlock.appendChild(emptyMsg);
        container.appendChild(chBlock);
      }
    });
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  // Export Handlers
  async function exportFile(endpoint, fallbackName) {
    if (!currentDoc) return;
    showToast("Generating Microsoft export...");
    try {
      const res = await fetch(endpoint, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ document: currentDoc, logo_base64: logoBase64 }),
      });
      if (!res.ok) throw new Error("Export failed");
      const blob = await res.blob();
      const cd = res.headers.get("Content-Disposition") || "";
      const match = cd.match(/filename="([^"]+)"/);
      const filename = match ? match[1] : fallbackName;

      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);

      // Record completed document into persistent cumulative counter (once per parsed document)
      if (!currentDocCounted) {
        const est = estimateDocTimeSavedMinutes();
        if (est.minutes > 0) {
          const totals = loadCumulativeSavings();
          totals.docs += 1;
          totals.minutes += est.minutes;
          totals.clauses += est.clauses;
          saveCumulativeSavings(totals);
          currentDocCounted = true;
          showToast(`Downloaded ${filename} • +${formatDuration(est.minutes)} added to Total Saved!`);
          return;
        }
      }
      showToast(`Downloaded ${filename}`);
    } catch (err) {
      showToast(`Export error: ${err.message}`);
    }
  }

  $("btnExportDocx").addEventListener("click", () => exportFile("/api/export/docx", "Compliance_Checkoff.docx"));
  $("btnExportXlsx").addEventListener("click", () => exportFile("/api/export/xlsx", "Compliance_Checkoff.xlsx"));
  $("btnExportJson").addEventListener("click", () => exportFile("/api/export/json", "Compliance_Checkoff_PowerAutomate.json"));
})();
