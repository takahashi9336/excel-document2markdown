/**
 * excel-document2markdown Local Workbench Client
 * Handles projects/uploads, run history, Stage 1 sheet triage ("exclude right"),
 * Stage 2 HTML preview & strikethrough audit, Stage 3 live MD editor/image palette/ZIP,
 * and Stage 4 provenance review with direct jump-to-edit.
 */
(function () {
  "use strict";

  const { renderMarkdown, escapeHtml } = window.ExcelDoc2MdPreview;

  const state = {
    overview: null,
    activeProject: "",
    activeRun: null, // { project, run_id }
    runDetail: null,
    activeStage: "stage1",
    activeJobId: null,
    pollTimer: null,
    runningJob: null, // job currently being polled; run buttons are locked meanwhile

    // Stage 1 pending selection edits: Map<`${book_id}::${sheet_index}`, boolean>
    s1Pending: new Map(),

    // Stage 2 viewer selection
    s2Selected: null, // { book_slug, sheet_slug }
    s2Data: null,
    s2Subtab: "preview", // preview | source | raw

    // Stage 3 editor selection
    s3Selected: null, // { book_slug, sheet_slug, kind }
    s3Data: null,
    s3Dirty: false,
    s3ViewMode: "split", // edit | split | preview

    // Stage 4 selected sheet
    s4SelectedKey: null,
  };

  // ==================== Helpers ====================

  function $(id) {
    return document.getElementById(id);
  }

  async function apiJson(url, options) {
    const resp = await fetch(url, options);
    const text = await resp.text();
    let payload = {};
    try {
      payload = text ? JSON.parse(text) : {};
    } catch {
      payload = { detail: text };
    }
    if (!resp.ok) {
      const detail = payload.detail;
      const err = new Error(
        (typeof detail === "string" ? detail : detail && detail.message) || "HTTP " + resp.status
      );
      err.detail = detail;
      throw err;
    }
    return payload;
  }

  function showBanner(msg, type) {
    const el = $("banner-area");
    if (!msg) {
      el.classList.add("hidden");
      return;
    }
    el.className = "banner-area " + (type || "info");
    el.textContent = msg;
    el.classList.remove("hidden");
  }

  /** Ask before dropping unsaved work. Returns false when the user keeps it. */
  function confirmDiscardEdits(includeStage1) {
    if (includeStage1 && state.s1Pending.size > 0) {
      if (!confirm("未保存のシート仕分けがあります。破棄して続けますか？")) return false;
    }
    return !state.s3Dirty || confirm("未保存の Markdown 編集があります。破棄して続けますか？");
  }

  const CLASSIFICATION_LABELS = {
    text_table: "文章・表が中心",
    hybrid: "文章と図が混在",
    diagram_heavy: "図が中心",
    exclude: "対象外の候補",
    empty: "空のシート",
  };

  function classificationLabel(value) {
    return CLASSIFICATION_LABELS[value] || value;
  }

  function isActiveRun(job) {
    return Boolean(
      state.activeRun &&
        state.activeRun.project === job.project &&
        state.activeRun.run_id === job.run_id
    );
  }

  function assetBaseUrl(project, runId, bookSlug) {
    const encodedBook = bookSlug
      .split("/")
      .map(encodeURIComponent)
      .join("/");
    return (
      "/api/runs/" +
      encodeURIComponent(project) +
      "/" +
      encodeURIComponent(runId) +
      "/assets/" +
      encodedBook +
      "/assets/"
    );
  }

  function rewriteStage2HtmlImages(rawHtml, project, runId, bookSlug) {
    const base = assetBaseUrl(project, runId, bookSlug);
    return String(rawHtml).replace(/src="assets\/([^"]+)"/g, function (_, filename) {
      return 'src="' + base + encodeURIComponent(filename) + '"';
    });
  }

  // ==================== Overview & Sidebar ====================

  async function loadOverview(keepSelection) {
    try {
      const data = await apiJson("/api/overview");
      state.overview = data;
      $("app-version").textContent = "v" + data.version + " · Local Workbench";

      // Sync default controls on first load
      if (!keepSelection && data.defaults) {
        const s1d = data.defaults.stage1.legacy_conversion;
        $("s1-convert-legacy").checked = Boolean(s1d.enabled);
        $("s1-converter-backend").value = s1d.backend || "auto";
        $("s2-extract-comments").checked = Boolean(data.defaults.stage2.extract_comments);
        $("s2-exclude-strike").checked = Boolean(data.defaults.stage2.exclude_strikethrough);
        $("s2-extract-images").checked = Boolean(data.defaults.stage2.extract_images);
        $("s3-mode").value = data.defaults.stage3.mode || "export_only";
      }

      renderProjectSelect();
      renderRunsList();

      // Auto-select latest run on initial visit if available
      if (!state.activeRun && data.runs.length > 0) {
        await selectRun(data.runs[0].project, data.runs[0].run_id);
      } else if (state.activeRun) {
        await loadRunDetail();
      }
    } catch (err) {
      showBanner("初期化エラー: " + err.message, "error");
    }
  }

  function renderProjectSelect() {
    const select = $("project-select");
    const projects = (state.overview && state.overview.projects) || [];
    const current = state.activeProject || select.value;

    select.innerHTML = "";
    if (projects.length === 0) {
      const opt = document.createElement("option");
      opt.value = "";
      opt.textContent = "(案件フォルダなし — 下からアップロード)";
      select.appendChild(opt);
      state.activeProject = "";
    } else {
      projects.forEach((p) => {
        const opt = document.createElement("option");
        opt.value = p.name;
        const legacyNote = p.legacy_count > 0 ? " / .xls等 " + p.legacy_count + "件" : "";
        opt.textContent = p.name + " (" + p.total_files + "件" + legacyNote + ")";
        select.appendChild(opt);
      });
      if (projects.some((p) => p.name === current)) {
        select.value = current;
      } else {
        select.value = projects[0].name;
      }
      state.activeProject = select.value;
    }
    renderProjectFileSummary();
  }

  function renderProjectFileSummary() {
    const box = $("project-file-summary");
    const projects = (state.overview && state.overview.projects) || [];
    const proj = projects.find((p) => p.name === state.activeProject);
    if (!proj) {
      box.innerHTML = "";
      return;
    }
    const warnHtml =
      proj.legacy_count > 0
        ? ' <span class="badge badge-WARN">.xls等 ' + proj.legacy_count + "件</span>"
        : "";
    box.innerHTML =
      "<div>対象ファイル: <strong>" +
      proj.total_files +
      "件</strong> (ネイティブ " +
      proj.native_count +
      "件)" +
      warnHtml +
      "</div>";

    // Auto-enable legacy conversion checkbox hint if project contains .xls
    if (proj.legacy_count > 0 && !state.activeRun) {
      $("s1-convert-legacy").checked = true;
    }
  }

  function renderRunsList() {
    const list = $("runs-list");
    const runs = (state.overview && state.overview.runs) || [];
    $("runs-count").textContent = String(runs.length);

    if (runs.length === 0) {
      list.innerHTML = '<div class="muted" style="font-size:12px;padding:8px;">まだ実行履歴がありません</div>';
      return;
    }

    list.innerHTML = runs
      .map((r) => {
        const isActive =
          state.activeRun &&
          state.activeRun.project === r.project &&
          state.activeRun.run_id === r.run_id;
        const dots = ["stage1", "stage2", "stage3", "stage4"]
          .map((st, idx) => {
            const rec = r.stages && r.stages[st];
            const cls = rec ? rec.status : "";
            return '<span class="stage-dot ' + cls + '">S' + (idx + 1) + "</span>";
          })
          .join("");
        return (
          '<button class="run-item' +
          (isActive ? " active" : "") +
          '" data-project="' +
          escapeHtml(r.project) +
          '" data-run-id="' +
          escapeHtml(r.run_id) +
          '">' +
          '<div class="run-item-top">' +
          '<span class="run-item-project">' +
          escapeHtml(r.project) +
          "</span>" +
          (r.input_snapshot_used ? '<span class="badge badge-info">SNAP</span>' : "") +
          "</div>" +
          '<div class="run-item-id">' +
          escapeHtml(r.run_id) +
          "</div>" +
          '<div class="stage-dots">' +
          dots +
          "</div>" +
          "</button>"
        );
      })
      .join("");

    list.querySelectorAll(".run-item").forEach((btn) => {
      btn.addEventListener("click", () => {
        selectRun(btn.dataset.project, btn.dataset.runId);
      });
    });
  }

  async function selectRun(project, runId) {
    if (!confirmDiscardEdits(true)) return false;
    state.activeRun = { project, run_id: runId };
    state.s1Pending.clear();
    state.s2Selected = null;
    state.s2Data = null;
    state.s3Selected = null;
    state.s3Data = null;
    state.s3Dirty = false;
    state.s4SelectedKey = null;
    renderRunsList();
    await loadRunDetail();
    return true;
  }

  async function loadRunDetail() {
    if (!state.activeRun) return;
    const { project, run_id } = state.activeRun;
    try {
      const detail = await apiJson(
        "/api/runs/" + encodeURIComponent(project) + "/" + encodeURIComponent(run_id)
      );
      state.runDetail = detail;
      updateTopbarAndStepper();
      renderStage1();
      renderStage2();
      renderStage3();
      renderStage4();
    } catch (err) {
      showBanner("ラン読み込みエラー: " + err.message, "error");
    }
  }

  function updateTopbarAndStepper() {
    const d = state.runDetail;
    const crumb = $("active-run-breadcrumb");
    const topZip = $("btn-topbar-zip");
    const s3Zip = $("btn-s3-zip");

    if (!d) {
      crumb.innerHTML = '<span class="muted">案件を選択してください</span>';
      topZip.classList.add("hidden");
      s3Zip.classList.add("hidden");
      return;
    }

    crumb.innerHTML =
      "案件: <strong>" +
      escapeHtml(d.project) +
      "</strong> &nbsp;/&nbsp; Run: <code>" +
      escapeHtml(d.run_id) +
      "</code>";

    const hasMd =
      d.stage3_files &&
      d.stage3_files.markdown_books &&
      d.stage3_files.markdown_books.length > 0;
    const zipUrl =
      "/api/runs/" +
      encodeURIComponent(d.project) +
      "/" +
      encodeURIComponent(d.run_id) +
      "/stage3/export.zip";

    if (hasMd) {
      topZip.href = zipUrl;
      s3Zip.href = zipUrl;
      topZip.classList.remove("hidden");
      s3Zip.classList.remove("hidden");
    } else {
      topZip.classList.add("hidden");
      s3Zip.classList.add("hidden");
    }

    // Update stepper subtitles & done badges
    const stages = (d.manifest && d.manifest.stages) || {};
    const s1 = stages.stage1;
    const s2 = stages.stage2;
    const s3 = stages.stage3;
    const s4 = stages.stage4;

    $("tab-stage1").classList.toggle("done", Boolean(s1 && s1.status === "completed"));
    $("tab-stage2").classList.toggle("done", Boolean(s2 && s2.status === "completed"));
    $("tab-stage3").classList.toggle("done", Boolean(s3 && s3.status === "completed"));
    $("tab-stage4").classList.toggle("done", Boolean(s4 && s4.status === "completed"));

    $("step-sub-stage1").textContent = s1
      ? s1.summary.workbooks + "ブック / 対象 " + s1.summary.selected_sheets + "シート"
      : "未実行";
    $("step-sub-stage2").textContent = s2
      ? s2.summary.sheets_preprocessed + "シート完了"
      : "未実行";
    $("step-sub-stage3").textContent = s3
      ? (s3.summary.mode || "") +
        " (済 " +
        (s3.summary.success || s3.summary.exported || 0) +
        (s3.summary.failed ? " / 失敗 " + s3.summary.failed : "") +
        ")"
      : "未実行";
    $("step-sub-stage4").textContent = s4
      ? "PASS " + (s4.summary.PASS || 0) + " / WARN " + (s4.summary.WARN || 0) + " / FAIL " + (s4.summary.FAIL || 0)
      : "未実行";
  }

  function switchStage(stageName) {
    state.activeStage = stageName;
    document.querySelectorAll(".step-tab").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.stage === stageName);
    });
    document.querySelectorAll(".stage-panel").forEach((sec) => {
      sec.classList.toggle("active", sec.id === "panel-" + stageName);
    });
  }

  // ==================== Background Job Polling ====================

  function setJobRunning(job) {
    state.runningJob = job;
    ["stage1", "stage2", "stage3", "stage4"].forEach((st) => {
      $("btn-run-" + st).disabled = Boolean(job);
    });
    syncEditorState();
  }

  /** Banner for a finished job; Stage 3 can "complete" with per-sheet LLM failures. */
  function showJobResult(job) {
    const stage = job.stage.toUpperCase();
    const r = job.result || {};
    if (job.stage === "stage3" && r.failed > 0) {
      const first = (r.errors && r.errors[0]) || {};
      showBanner(
        stage + ": " + r.total + "シート中 " + r.failed + "シートの生成に失敗しました。" +
          "失敗したシートに前回の Markdown がある場合は、それが残っています。原因（" +
          (first.sheet_name || "") + "）: " + (first.error || "unknown"),
        r.success > 0 ? "warn" : "error"
      );
    } else if (job.stage === "stage3" && r.total === 0) {
      showBanner(stage + ": 対象シートがありませんでした。絞り込み条件を確認してください。", "warn");
    } else {
      showBanner(stage + " が完了しました。", "success");
    }
  }

  function startJobPolling(job, onComplete) {
    state.activeJobId = job.job_id;
    showBanner("");
    setJobRunning(job);
    const pill = $("job-status-pill");
    const spinner = $("job-spinner");
    const text = $("job-status-text");
    pill.classList.remove("hidden", "failed");
    spinner.classList.remove("hidden");
    text.textContent = job.stage.toUpperCase() + " 実行中...";

    if (state.pollTimer) clearInterval(state.pollTimer);
    state.pollTimer = setInterval(async () => {
      try {
        const cur = await apiJson("/api/jobs/" + encodeURIComponent(job.job_id));
        if (cur.status === "completed") {
          clearInterval(state.pollTimer);
          state.pollTimer = null;
          pill.classList.add("hidden");
          showJobResult(cur);
          try {
            if (onComplete) await onComplete(cur);
          } finally {
            setJobRunning(null);
          }
        } else if (cur.status === "failed") {
          clearInterval(state.pollTimer);
          state.pollTimer = null;
          setJobRunning(null);
          spinner.classList.add("hidden");
          pill.classList.add("failed");
          text.textContent = cur.stage.toUpperCase() + " 失敗";
          showBanner(cur.stage.toUpperCase() + " エラー: " + (cur.error || "unknown"), "error");
        }
      } catch (err) {
        clearInterval(state.pollTimer);
        state.pollTimer = null;
        setJobRunning(null);
        pill.classList.add("hidden");
        showBanner("ジョブ状態取得エラー: " + err.message, "error");
      }
    }, 900);
  }

  // ==================== Upload ====================

  async function handleFileUpload(fileList) {
    if (!fileList || fileList.length === 0) return;
    const targetProject = $("new-project-name").value.trim() || state.activeProject || "project_1";
    const formData = new FormData();
    for (const f of fileList) {
      formData.append("files", f);
    }
    showBanner("アップロード中 (" + fileList.length + "件)...", "info");
    try {
      const res = await apiJson("/api/projects/" + encodeURIComponent(targetProject) + "/upload", {
        method: "POST",
        body: formData,
      });
      state.activeProject = res.project;
      $("new-project-name").value = "";
      const skippedMsg =
        res.skipped.length > 0 ? "（スキップ " + res.skipped.length + "件）" : "";
      showBanner(
        "案件「" + res.project + "」へ " + res.saved.length + "件保存しました" + skippedMsg,
        "success"
      );
      await loadOverview(true);
      $("project-select").value = res.project;
      renderProjectFileSummary();
    } catch (err) {
      showBanner("アップロード失敗: " + err.message, "error");
    }
  }

  // ==================== STAGE 1: Inventory & Interactive Triage ====================

  function getSheetSelectedValue(bookId, sheet) {
    const key = bookId + "::" + sheet.sheet_index;
    return state.s1Pending.has(key) ? state.s1Pending.get(key) : sheet.selected;
  }

  function renderStage1() {
    const container = $("s1-content");
    const inv = state.runDetail && state.runDetail.inventory;
    if (!inv) {
      container.innerHTML =
        '<div class="empty-state"><h3>Stage 1: 設計書棚卸しとシート仕分け</h3>' +
        "<p>左サイドバーで案件を選択し、右上の「Stage 1 実行（新規ラン）」を押してください。</p></div>";
      return;
    }

    let totalSheets = 0;
    let selectedSheets = 0;
    inv.workbooks.forEach((wb) => {
      wb.sheets.forEach((s) => {
        totalSheets++;
        if (getSheetSelectedValue(wb.book_id, s)) selectedSheets++;
      });
    });

    const isDirty = state.s1Pending.size > 0;
    let html =
      '<div class="selection-toolbar' +
      (isDirty ? " dirty" : "") +
      '">' +
      "<div>対象ブック: <strong>" +
      inv.workbooks.length +
      "</strong> ／ 処理対象シート: <strong>" +
      selectedSheets +
      " / " +
      totalSheets +
      "</strong>" +
      (isDirty
        ? ' &nbsp;<span class="badge badge-info">未保存の変更 ' +
          state.s1Pending.size +
          "件（Stage 2 実行時に自動保存）</span>"
        : "") +
      "</div>" +
      '<div class="action-buttons">' +
      (isDirty
        ? '<button id="btn-s1-reset" class="btn btn-ghost btn-xs">変更を戻す</button>'
        : "") +
      '<button id="btn-s1-save" class="btn btn-primary btn-xs"' +
      (isDirty ? "" : " disabled") +
      ">仕分けを今すぐ保存</button>" +
      '<button id="btn-s1-goto-s2" class="btn btn-secondary btn-xs">Stage 2 へ進む →</button>' +
      "</div></div>";

    if (inv.unsupported_files && inv.unsupported_files.length > 0) {
      html +=
        '<div class="card"><div class="card-header"><div class="card-title">' +
        '<span class="badge badge-WARN">非対応ファイル警告</span>' +
        inv.unsupported_files.length +
        "件（.xls 自動変換をオンにして Stage 1 を再実行できます）</div></div>" +
        '<table class="data-table"><thead><tr><th>パス</th><th>拡張子</th><th>理由</th></tr></thead><tbody>' +
        inv.unsupported_files
          .map(
            (u) =>
              "<tr><td><code>" +
              escapeHtml(u.path) +
              "</code></td><td><code>" +
              escapeHtml(u.extension) +
              "</code></td><td>" +
              escapeHtml(u.reason) +
              "</td></tr>"
          )
          .join("") +
        "</tbody></table></div>";
    }

    inv.workbooks.forEach((wb) => {
      const convBadge = wb.converted_from
        ? '<span class="badge badge-info">自動変換済: ' + escapeHtml(wb.conversion_backend || "") + "</span>"
        : "";
      html +=
        '<div class="card" data-book-id="' +
        escapeHtml(wb.book_id) +
        '">' +
        '<div class="card-header">' +
        '<div class="card-title"><code>' +
        escapeHtml(wb.relative_path) +
        "</code> " +
        convBadge +
        "</div>" +
        '<div class="action-buttons">' +
        '<button class="btn btn-ghost btn-xs btn-book-all" data-book-id="' +
        escapeHtml(wb.book_id) +
        '">全選択</button>' +
        '<button class="btn btn-ghost btn-xs btn-book-recommended" data-book-id="' +
        escapeHtml(wb.book_id) +
        '">推奨のみ</button>' +
        '<button class="btn btn-ghost btn-xs btn-book-none" data-book-id="' +
        escapeHtml(wb.book_id) +
        '">全解除</button>' +
        "</div></div>" +
        '<table class="data-table sheet-table"><thead><tr>' +
        '<th style="width:52px;">対象</th><th>シート</th>' +
        "<th>内容の種類</th><th>大きさ</th><th>図形・画像・コメント</th><th>書式の手がかり</th>" +
        "</tr></thead><tbody>";

      wb.sheets.forEach((s) => {
        const sel = getSheetSelectedValue(wb.book_id, s);
        const m = s.metrics;
        const sp = s.style_profile || {};
        const styleParts = [];
        if (sp.strikethrough_cells)
          styleParts.push("取り消し線 " + sp.strikethrough_cells + "件");
        if (sp.font_color_counts && sp.font_color_counts.red)
          styleParts.push("赤字 " + sp.font_color_counts.red + "件");
        if (sp.fill_color_counts && sp.fill_color_counts.highlight)
          styleParts.push("黄色ハイライト " + sp.fill_color_counts.highlight + "件");
        if (sp.fill_color_counts && sp.fill_color_counts.muted)
          styleParts.push("グレーアウト " + sp.fill_color_counts.muted + "件");
        const visTag =
          s.visibility !== "visible"
            ? ' <span class="badge badge-exclude">' + escapeHtml(s.visibility) + "</span>"
            : "";

        html +=
          '<tr class="' +
          (sel ? "" : "row-unselected") +
          '">' +
          '<td><input type="checkbox" class="s1-sheet-cb" data-book-id="' +
          escapeHtml(wb.book_id) +
          '" data-sheet-index="' +
          s.sheet_index +
          '"' +
          (sel ? " checked" : "") +
          "></td>" +
          '<td><div class="sheet-name"><strong>' +
          escapeHtml(s.sheet_name) +
          "</strong>" +
          visTag +
          '</div><div class="sheet-sub">' +
          s.sheet_index +
          '番目のシート <button class="btn-link btn-exclude-right" data-book-id="' +
          escapeHtml(wb.book_id) +
          '" data-sheet-index="' +
          s.sheet_index +
          '" title="このシートと、それより右のシートをすべて対象外にします">ここから右をすべて外す</button></div></td>' +
          '<td><span class="badge badge-' +
          escapeHtml(s.classification) +
          '">' +
          escapeHtml(classificationLabel(s.classification)) +
          "</span></td>" +
          "<td>" +
          m.used_rows +
          "行 × " +
          m.used_cols +
          '列<br><span class="muted">結合セル ' +
          Math.round((m.merged_cell_ratio || 0) * 100) +
          "%</span></td>" +
          "<td>図形 " +
          m.shapes +
          "・画像 " +
          m.images +
          "・コメント " +
          m.comments +
          "</td>" +
          "<td>" +
          (styleParts.length ? escapeHtml(styleParts.join("、")) : '<span class="muted">なし</span>') +
          "</td>" +
          "</tr>";
      });

      html += "</tbody></table></div>";
    });

    container.innerHTML = html;

    // Bind events
    container.querySelectorAll(".s1-sheet-cb").forEach((cb) => {
      cb.addEventListener("change", () => {
        const key = cb.dataset.bookId + "::" + cb.dataset.sheetIndex;
        state.s1Pending.set(key, cb.checked);
        renderStage1();
      });
    });

    container.querySelectorAll(".btn-exclude-right").forEach((btn) => {
      btn.addEventListener("click", () => {
        const bookId = btn.dataset.bookId;
        const fromIdx = Number(btn.dataset.sheetIndex);
        const wb = inv.workbooks.find((w) => w.book_id === bookId);
        if (!wb) return;
        wb.sheets.forEach((s) => {
          if (s.sheet_index >= fromIdx) {
            state.s1Pending.set(bookId + "::" + s.sheet_index, false);
          }
        });
        renderStage1();
      });
    });

    container.querySelectorAll(".btn-book-all").forEach((btn) => {
      btn.addEventListener("click", () => {
        const wb = inv.workbooks.find((w) => w.book_id === btn.dataset.bookId);
        if (!wb) return;
        wb.sheets.forEach((s) => state.s1Pending.set(wb.book_id + "::" + s.sheet_index, true));
        renderStage1();
      });
    });

    container.querySelectorAll(".btn-book-none").forEach((btn) => {
      btn.addEventListener("click", () => {
        const wb = inv.workbooks.find((w) => w.book_id === btn.dataset.bookId);
        if (!wb) return;
        wb.sheets.forEach((s) => state.s1Pending.set(wb.book_id + "::" + s.sheet_index, false));
        renderStage1();
      });
    });

    container.querySelectorAll(".btn-book-recommended").forEach((btn) => {
      btn.addEventListener("click", () => {
        const wb = inv.workbooks.find((w) => w.book_id === btn.dataset.bookId);
        if (!wb) return;
        wb.sheets.forEach((s) => {
          const rec = s.classification !== "exclude" && s.classification !== "empty";
          state.s1Pending.set(wb.book_id + "::" + s.sheet_index, rec);
        });
        renderStage1();
      });
    });

    const resetBtn = $("btn-s1-reset");
    if (resetBtn) {
      resetBtn.addEventListener("click", () => {
        state.s1Pending.clear();
        renderStage1();
      });
    }

    const saveBtn = $("btn-s1-save");
    if (saveBtn) {
      saveBtn.addEventListener("click", saveStage1Selection);
    }

    const gotoS2 = $("btn-s1-goto-s2");
    if (gotoS2) {
      gotoS2.addEventListener("click", () => switchStage("stage2"));
    }
  }

  async function saveStage1Selection() {
    if (!state.activeRun || state.s1Pending.size === 0) return;
    const updates = [];
    state.s1Pending.forEach((selected, key) => {
      const [book_id, idxStr] = key.split("::");
      updates.push({ book_id, sheet_index: Number(idxStr), selected });
    });
    const { project, run_id } = state.activeRun;
    try {
      const res = await apiJson(
        "/api/runs/" +
          encodeURIComponent(project) +
          "/" +
          encodeURIComponent(run_id) +
          "/stage1/selection",
        {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ updates }),
        }
      );
      state.s1Pending.clear();
      showBanner(
        "仕分けを保存しました（変更 " +
          res.changed +
          "件 / 現在の対象: " +
          res.selected_sheets +
          "シート）",
        "success"
      );
      await loadRunDetail();
    } catch (err) {
      showBanner("仕分け保存エラー: " + err.message, "error");
    }
  }

  // ==================== STAGE 2: HTML Preview & Source Audit ====================

  function renderStage2() {
    const container = $("s2-content");
    const books = (state.runDetail && state.runDetail.stage2_books) || [];
    if (books.length === 0) {
      container.innerHTML =
        '<div class="empty-state"><h3>Stage 2: ローカル前処理 &amp; 中間HTMLプレビュー</h3>' +
        "<p>上の「Stage 2 実行」を押すと、選択シートの中間 HTML・抽出画像・取り消し線監査ログを生成します。</p></div>";
      return;
    }

    // Auto-select first sheet if none selected
    if (!state.s2Selected) {
      for (const b of books) {
        if (b.sheets && b.sheets.length > 0) {
          state.s2Selected = { book_slug: b.book_slug, sheet_slug: b.sheets[0].sheet_slug };
          loadStage2Sheet(b.book_slug, b.sheets[0].sheet_slug);
          break;
        }
      }
    }

    let treeHtml = '<div class="tree-pane">';
    books.forEach((b) => {
      treeHtml += '<div class="tree-book-header">' + escapeHtml(b.relative_path) + "</div>";
      b.sheets.forEach((s) => {
        const isActive =
          state.s2Selected &&
          state.s2Selected.book_slug === b.book_slug &&
          state.s2Selected.sheet_slug === s.sheet_slug;
        const imgCount = (s.image_assets && s.image_assets.length) || 0;
        treeHtml +=
          '<button class="tree-item s2-tree-btn' +
          (isActive ? " active" : "") +
          '" data-book="' +
          escapeHtml(b.book_slug) +
          '" data-sheet="' +
          escapeHtml(s.sheet_slug) +
          '">' +
          '<span class="tree-item-label">' +
          escapeHtml(s.sheet_name) +
          "</span>" +
          (imgCount > 0 ? '<span class="badge badge-info">図' + imgCount + "</span>" : "") +
          "</button>";
      });
    });
    treeHtml += "</div>";

    let viewerInner = '<div class="muted">左からシートを選択してください</div>';
    if (state.s2Data && state.activeRun) {
      const { project, run_id } = state.activeRun;
      if (state.s2Subtab === "preview") {
        const safeHtml = rewriteStage2HtmlImages(
          state.s2Data.html,
          project,
          run_id,
          state.s2Data.book_slug
        );
        viewerInner = '<div class="html-preview-sheet">' + safeHtml + "</div>";
      } else if (state.s2Subtab === "source") {
        const src = state.s2Data.source || {};
        const strikes = src.excluded_strikethroughs || [];
        const warns = src.warnings || [];
        const imgs = src.images || [];
        viewerInner =
          '<div class="card"><div class="card-header"><div class="card-title">グリッド圧縮・抽出サマリ</div></div>' +
          '<div class="card-body">元サイズ: <strong>' +
          (src.original_rows || 0) +
          "×" +
          (src.original_cols || 0) +
          "</strong> → 圧縮後: <strong>" +
          (src.compressed_rows || 0) +
          "×" +
          (src.compressed_cols || 0) +
          "</strong> ／ 有効エントリ: <strong>" +
          ((src.entries && src.entries.length) || 0) +
          "</strong> ／ 画像: <strong>" +
          imgs.length +
          "</strong></div></div>" +
          '<div class="card"><div class="card-header"><div class="card-title">取り消し線で除外したテキスト (' +
          strikes.length +
          "件)</div></div>" +
          (strikes.length === 0
            ? '<div class="card-body muted">除外された取り消し線テキストはありません</div>'
            : '<table class="data-table"><thead><tr><th>種別</th><th>元座標/図形ID</th><th>除外テキスト</th></tr></thead><tbody>' +
              strikes
                .map(
                  (ex) =>
                    "<tr><td><code>" +
                    escapeHtml(ex.source_type) +
                    "</code></td><td><code>" +
                    escapeHtml(ex.location) +
                    "</code></td><td>" +
                    escapeHtml(ex.text) +
                    "</td></tr>"
                )
                .join("") +
              "</tbody></table>") +
          "</div>" +
          '<div class="card"><div class="card-header"><div class="card-title">未キャッシュ数式などの警告 (' +
          warns.length +
          "件)</div></div>" +
          (warns.length === 0
            ? '<div class="card-body muted">警告はありません</div>'
            : '<div class="card-body"><ul>' +
              warns.map((w) => "<li><code>" + escapeHtml(w) + "</code></li>").join("") +
              "</ul></div>") +
          "</div>";
      } else {
        viewerInner = '<pre class="code-block">' + escapeHtml(state.s2Data.html) + "</pre>";
      }
    }

    const viewerHtml =
      '<div class="viewer-pane">' +
      '<div class="subtabs-bar">' +
      '<div class="subtab-group">' +
      '<button class="subtab-btn s2-subtab' +
      (state.s2Subtab === "preview" ? " active" : "") +
      '" data-subtab="preview">HTML プレビュー</button>' +
      '<button class="subtab-btn s2-subtab' +
      (state.s2Subtab === "source" ? " active" : "") +
      '" data-subtab="source">取り消し線・警告ログ</button>' +
      '<button class="subtab-btn s2-subtab' +
      (state.s2Subtab === "raw" ? " active" : "") +
      '" data-subtab="raw">HTML ソース</button>' +
      "</div>" +
      '<button id="btn-s2-goto-s3" class="btn btn-secondary btn-xs">Stage 3 へ進む →</button>' +
      "</div>" +
      '<div class="viewer-scroll">' +
      viewerInner +
      "</div></div>";

    container.innerHTML = treeHtml + viewerHtml;

    container.querySelectorAll(".s2-tree-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.s2Selected = { book_slug: btn.dataset.book, sheet_slug: btn.dataset.sheet };
        loadStage2Sheet(btn.dataset.book, btn.dataset.sheet);
      });
    });

    container.querySelectorAll(".s2-subtab").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.s2Subtab = btn.dataset.subtab;
        renderStage2();
      });
    });

    const gotoS3 = $("btn-s2-goto-s3");
    if (gotoS3) gotoS3.addEventListener("click", () => switchStage("stage3"));
  }

  async function loadStage2Sheet(bookSlug, sheetSlug) {
    if (!state.activeRun) return;
    const { project, run_id } = state.activeRun;
    try {
      state.s2Data = await apiJson(
        "/api/runs/" +
          encodeURIComponent(project) +
          "/" +
          encodeURIComponent(run_id) +
          "/stage2/sheet?book_slug=" +
          encodeURIComponent(bookSlug) +
          "&sheet_slug=" +
          encodeURIComponent(sheetSlug)
      );
      renderStage2();
    } catch (err) {
      showBanner("Stage 2 シート読込エラー: " + err.message, "error");
    }
  }

  // ==================== STAGE 3: Markdown Editor, Image Palette & Live Preview ====================

  function renderStage3() {
    const container = $("s3-content");
    const s3Files = state.runDetail && state.runDetail.stage3_files;
    const mdBooks = (s3Files && s3Files.markdown_books) || [];
    const promptBooks = (s3Files && s3Files.prompt_books) || [];

    if (mdBooks.length === 0 && promptBooks.length === 0) {
      container.innerHTML =
        '<div class="empty-state"><h3>Stage 3: LLM Markdown再構成 &amp; エディタ</h3>' +
        "<p>上の「生成方法」を選び、「Stage 3 実行」を押してください。まずは「プロンプトだけ出す」で、外部へ送らずに内容を確認できます。</p>" +
        "<p>特定のシートだけ試したい場合は、「詳細設定」でブック名・シート名を絞って実行できます。</p></div>";
      return;
    }

    // Auto-select first available Markdown (or Prompt) file
    if (!state.s3Selected) {
      const firstMdBook = mdBooks.find((b) => b.sheets.some((s) => s.exists));
      if (firstMdBook) {
        const firstSheet = firstMdBook.sheets.find((s) => s.exists);
        state.s3Selected = {
          book_slug: firstMdBook.book_slug,
          sheet_slug: firstSheet.sheet_slug,
          kind: "markdown",
        };
        loadStage3Sheet(firstMdBook.book_slug, firstSheet.sheet_slug, "markdown");
      } else if (promptBooks.length > 0 && promptBooks[0].sheets.some((s) => s.exists)) {
        const firstP = promptBooks[0].sheets.find((s) => s.exists);
        state.s3Selected = {
          book_slug: promptBooks[0].book_slug,
          sheet_slug: firstP.sheet_slug,
          kind: "prompt",
        };
        loadStage3Sheet(promptBooks[0].book_slug, firstP.sheet_slug, "prompt");
      }
    }

    let treeHtml = '<div class="tree-pane">';
    if (mdBooks.length > 0) {
      treeHtml += '<div class="sidebar-heading" style="padding:4px 6px;"><h2>生成 Markdown</h2></div>';
      mdBooks.forEach((b) => {
        treeHtml += '<div class="tree-book-header">' + escapeHtml(b.relative_path) + "</div>";
        if (b.has_index) {
          const activeIdx =
            state.s3Selected &&
            state.s3Selected.book_slug === b.book_slug &&
            state.s3Selected.kind === "index";
          treeHtml +=
            '<button class="tree-item s3-tree-btn' +
            (activeIdx ? " active" : "") +
            '" data-book="' +
            escapeHtml(b.book_slug) +
            '" data-sheet="INDEX" data-kind="index">' +
            '<span class="tree-item-label">INDEX.md</span><span class="badge badge-info">目次</span></button>';
        }
        b.sheets.forEach((s) => {
          if (!s.exists) return;
          const active =
            state.s3Selected &&
            state.s3Selected.book_slug === b.book_slug &&
            state.s3Selected.sheet_slug === s.sheet_slug &&
            state.s3Selected.kind === "markdown";
          treeHtml +=
            '<button class="tree-item s3-tree-btn' +
            (active ? " active" : "") +
            '" data-book="' +
            escapeHtml(b.book_slug) +
            '" data-sheet="' +
            escapeHtml(s.sheet_slug) +
            '" data-kind="markdown">' +
            '<span class="tree-item-label">' +
            escapeHtml(s.sheet_name) +
            "</span></button>";
        });
      });
    }
    if (promptBooks.length > 0) {
      treeHtml +=
        '<div class="sidebar-heading" style="padding:12px 6px 4px;"><h2>プロンプトダンプ</h2></div>';
      promptBooks.forEach((b) => {
        treeHtml += '<div class="tree-book-header">' + escapeHtml(b.relative_path) + "</div>";
        b.sheets.forEach((s) => {
          if (!s.exists) return;
          const active =
            state.s3Selected &&
            state.s3Selected.book_slug === b.book_slug &&
            state.s3Selected.sheet_slug === s.sheet_slug &&
            state.s3Selected.kind === "prompt";
          treeHtml +=
            '<button class="tree-item s3-tree-btn' +
            (active ? " active" : "") +
            '" data-book="' +
            escapeHtml(b.book_slug) +
            '" data-sheet="' +
            escapeHtml(s.sheet_slug) +
            '" data-kind="prompt">' +
            '<span class="tree-item-label">' +
            escapeHtml(s.sheet_name) +
            '.prompt.md</span></button>';
        });
      });
    }
    treeHtml += "</div>";

    const editable = Boolean(state.s3Data && state.s3Data.editable);
    const assets = (state.s3Data && state.s3Data.assets) || [];
    const curProject = state.activeRun ? state.activeRun.project : "";
    const curRunId = state.activeRun ? state.activeRun.run_id : "";
    const curBook = state.s3Data ? state.s3Data.book_slug : "";
    const imgBase = curBook ? assetBaseUrl(curProject, curRunId, curBook) : "";

    let paletteHtml = "";
    if (editable && assets.length > 0) {
      paletteHtml =
        '<div class="asset-palette">' +
        '<span class="asset-palette-label">画像リンク挿入（クリックでカーソル位置へ追加）:</span>' +
        assets
          .map(
            (name) =>
              '<button class="asset-chip" data-asset="' +
              escapeHtml(name) +
              '" title="クリックで ![図](./assets/' +
              escapeHtml(name) +
              ') を挿入">' +
              '<img src="' +
              escapeHtml(imgBase + encodeURIComponent(name)) +
              '" alt="">' +
              "<span>" +
              escapeHtml(name) +
              "</span></button>"
          )
          .join("") +
        "</div>";
    }

    const mdContent = state.s3Data ? state.s3Data.content : "";
    const renderedHtml = state.s3Data ? renderMarkdown(mdContent, imgBase) : "";

    const viewerHtml =
      '<div class="viewer-pane">' +
      '<div class="subtabs-bar">' +
      '<div class="subtab-group">' +
      '<button class="subtab-btn s3-view-btn' +
      (state.s3ViewMode === "edit" ? " active" : "") +
      '" data-view="edit">編集</button>' +
      '<button class="subtab-btn s3-view-btn' +
      (state.s3ViewMode === "split" ? " active" : "") +
      '" data-view="split">分割 (編集+プレビュー)</button>' +
      '<button class="subtab-btn s3-view-btn' +
      (state.s3ViewMode === "preview" ? " active" : "") +
      '" data-view="preview">プレビューのみ</button>' +
      "</div>" +
      '<div class="action-buttons">' +
      '<span id="s3-dirty-badge" class="badge badge-WARN hidden">未保存</span>' +
      (editable
        ? '<button id="btn-s3-save" class="btn btn-primary btn-xs">保存 (Ctrl+S)</button>'
        : '<span class="badge badge-exclude">閲覧専用</span>') +
      '<button id="btn-s3-goto-s4" class="btn btn-secondary btn-xs">Stage 4 検品へ →</button>' +
      "</div></div>" +
      paletteHtml +
      '<div class="md-workspace mode-' +
      state.s3ViewMode +
      '">' +
      '<div class="md-editor-col"><textarea id="md-editor-textarea" class="md-textarea"' +
      (editable ? "" : " readonly") +
      ">" +
      escapeHtml(mdContent) +
      "</textarea></div>" +
      '<div class="md-preview-col"><div id="md-preview-output" class="md-rendered">' +
      renderedHtml +
      "</div></div>" +
      "</div></div>";

    container.innerHTML = treeHtml + viewerHtml;

    // Bind events
    container.querySelectorAll(".s3-tree-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        if (!confirmDiscardEdits()) return;
        state.s3Dirty = false;
        state.s3Selected = {
          book_slug: btn.dataset.book,
          sheet_slug: btn.dataset.sheet,
          kind: btn.dataset.kind,
        };
        loadStage3Sheet(btn.dataset.book, btn.dataset.sheet, btn.dataset.kind);
      });
    });

    container.querySelectorAll(".s3-view-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.s3ViewMode = btn.dataset.view;
        const ws = container.querySelector(".md-workspace");
        if (ws) ws.className = "md-workspace mode-" + state.s3ViewMode;
        container
          .querySelectorAll(".s3-view-btn")
          .forEach((b) => b.classList.toggle("active", b === btn));
      });
    });

    const textarea = $("md-editor-textarea");
    if (textarea && editable) {
      textarea.addEventListener("input", () => {
        state.s3Data.content = textarea.value;
        state.s3Dirty = true;
        syncEditorState();
        const previewEl = $("md-preview-output");
        if (previewEl) {
          previewEl.innerHTML = renderMarkdown(textarea.value, imgBase);
        }
      });

      textarea.addEventListener("keydown", (ev) => {
        if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === "s") {
          ev.preventDefault();
          saveStage3Markdown();
        }
      });
    }

    container.querySelectorAll(".asset-chip").forEach((chip) => {
      chip.addEventListener("click", () => {
        const ta = $("md-editor-textarea");
        if (!ta || ta.readOnly) return;
        const snippet = "![図](./assets/" + chip.dataset.asset + ")";
        const start = ta.selectionStart || 0;
        const end = ta.selectionEnd || 0;
        ta.value = ta.value.slice(0, start) + snippet + ta.value.slice(end);
        ta.focus();
        ta.selectionStart = ta.selectionEnd = start + snippet.length;
        ta.dispatchEvent(new Event("input"));
      });
    });

    const saveBtn = $("btn-s3-save");
    if (saveBtn) saveBtn.addEventListener("click", saveStage3Markdown);

    const gotoS4 = $("btn-s3-goto-s4");
    if (gotoS4) gotoS4.addEventListener("click", () => switchStage("stage4"));
    syncEditorState();
  }

  /** Reflect dirty / regenerating state without re-rendering, so caret and scroll survive. */
  function syncEditorState() {
    const editable = Boolean(state.s3Data && state.s3Data.editable);
    const job = state.runningJob;
    const regenerating = Boolean(job && job.stage === "stage3" && isActiveRun(job));
    const badge = $("s3-dirty-badge");
    if (badge) badge.classList.toggle("hidden", !state.s3Dirty);
    const saveBtn = $("btn-s3-save");
    if (saveBtn) saveBtn.disabled = !state.s3Dirty || regenerating;
    const textarea = $("md-editor-textarea");
    if (textarea) textarea.readOnly = !editable || regenerating;
  }

  async function loadStage3Sheet(bookSlug, sheetSlug, kind) {
    if (!state.activeRun) return;
    const { project, run_id } = state.activeRun;
    try {
      state.s3Data = await apiJson(
        "/api/runs/" +
          encodeURIComponent(project) +
          "/" +
          encodeURIComponent(run_id) +
          "/stage3/sheet?book_slug=" +
          encodeURIComponent(bookSlug) +
          "&sheet_slug=" +
          encodeURIComponent(sheetSlug) +
          "&kind=" +
          encodeURIComponent(kind)
      );
      state.s3Dirty = false;
      renderStage3();
    } catch (err) {
      showBanner("Stage 3 ファイル読込エラー: " + err.message, "error");
    }
  }

  async function saveStage3Markdown() {
    if (!state.activeRun || !state.s3Data || !state.s3Data.editable) return;
    const { project, run_id } = state.activeRun;
    const doc = state.s3Data;
    const content = doc.content;
    try {
      const res = await apiJson(
        "/api/runs/" +
          encodeURIComponent(project) +
          "/" +
          encodeURIComponent(run_id) +
          "/stage3/sheet",
        {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            book_slug: doc.book_slug,
            sheet_slug: doc.sheet_slug,
            content,
          }),
        }
      );
      // Keep the dirty flag if the user typed more, or moved on, while the save was in flight
      if (state.s3Data === doc && doc.content === content) state.s3Dirty = false;
      showBanner("保存しました: " + res.path + " (" + res.bytes + " bytes)", "success");
      syncEditorState();
    } catch (err) {
      showBanner("Markdown 保存エラー: " + err.message, "error");
    }
  }

  // ==================== STAGE 4: 3-Layer Audit & Provenance Jump ====================

  function renderStage4() {
    const container = $("s4-content");
    const report = state.runDetail && state.runDetail.stage4_report;
    if (!report) {
      container.innerHTML =
        '<div class="empty-state"><h3>Stage 4: 3層ハイブリッド検品 &amp; 元セル逆引き</h3>' +
        "<p>Stage 3 で Markdown を生成後、上の「Stage 4 検品実行」を押してください。</p></div>";
      return;
    }

    const counts = report.summary_counts || { PASS: 0, WARN: 0, FAIL: 0 };
    const sheets = report.sheets || [];
    if (!state.s4SelectedKey && sheets.length > 0) {
      const firstFlagged = sheets.find((s) => s.status !== "PASS") || sheets[0];
      state.s4SelectedKey = firstFlagged.book_slug + "::" + firstFlagged.sheet_slug;
    }

    let html =
      '<div class="kpi-strip">' +
      '<div class="kpi-box"><div class="kpi-label">PASS（合格）</div><div class="kpi-value pass">' +
      (counts.PASS || 0) +
      "</div></div>" +
      '<div class="kpi-box"><div class="kpi-label">WARN（要確認）</div><div class="kpi-value warn">' +
      (counts.WARN || 0) +
      "</div></div>" +
      '<div class="kpi-box"><div class="kpi-label">FAIL（欠落検知）</div><div class="kpi-value fail">' +
      (counts.FAIL || 0) +
      "</div></div>" +
      '<div class="kpi-box"><div class="kpi-label">使用トークナイザ</div><div class="kpi-value" style="font-size:17px;">' +
      escapeHtml(report.tokenizer_used || "regex") +
      "</div></div></div>";

    html +=
      '<div class="card"><div class="card-header"><div class="card-title">シート別検品サマリ（行クリックで詳細逆引き）</div></div>' +
      '<table class="data-table"><thead><tr>' +
      "<th>判定</th><th>ブック</th><th>シート</th><th>Layer1 識別子</th><th>Layer2 キーワード</th><th>文字数比</th><th>省略兆候</th><th>操作</th>" +
      "</tr></thead><tbody>";

    sheets.forEach((s) => {
      const key = s.book_slug + "::" + s.sheet_slug;
      const isSelected = state.s4SelectedKey === key;
      html +=
        '<tr class="clickable-row s4-row' +
        (isSelected ? " active" : "") +
        '" data-key="' +
        escapeHtml(key) +
        '">' +
        '<td><span class="badge badge-' +
        escapeHtml(s.status) +
        '">' +
        escapeHtml(s.status) +
        "</span></td>" +
        "<td><code>" +
        escapeHtml(s.book_slug) +
        "</code></td>" +
        "<td><strong>" +
        escapeHtml(s.sheet_name) +
        "</strong></td>" +
        "<td>" +
        (s.identifier_recall * 100).toFixed(1) +
        "% (" +
        s.identifier_matched +
        "/" +
        s.identifier_total +
        ")</td>" +
        "<td>" +
        (s.keyword_recall * 100).toFixed(1) +
        "% (" +
        s.keyword_matched +
        "/" +
        s.keyword_total +
        ")</td>" +
        "<td>" +
        (s.char_ratio * 100).toFixed(1) +
        "%</td>" +
        "<td>" +
        (s.omission_alerts ? s.omission_alerts.length : 0) +
        "件</td>" +
        '<td><button class="btn btn-secondary btn-xs btn-jump-s3" data-book="' +
        escapeHtml(s.book_slug) +
        '" data-sheet="' +
        escapeHtml(s.sheet_slug) +
        '">MDを編集 →</button></td>' +
        "</tr>";
    });
    html += "</tbody></table></div>";

    // Detailed provenance inspector for the selected sheet
    const selSheet = sheets.find((s) => s.book_slug + "::" + s.sheet_slug === state.s4SelectedKey);
    if (selSheet) {
      html +=
        '<div class="card"><div class="card-header"><div class="card-title">' +
        '<span class="badge badge-' +
        escapeHtml(selSheet.status) +
        '">' +
        escapeHtml(selSheet.status) +
        "</span> " +
        escapeHtml(selSheet.sheet_name) +
        " — 欠落・警告の元シート逆引き</div>" +
        '<button class="btn btn-primary btn-xs btn-jump-s3" data-book="' +
        escapeHtml(selSheet.book_slug) +
        '" data-sheet="' +
        escapeHtml(selSheet.sheet_slug) +
        '">このシートを Stage 3 で編集 →</button></div><div class="card-body">';

      const missIds = selSheet.missing_identifiers || [];
      const missKws = selSheet.missing_keywords || [];
      const omits = selSheet.omission_alerts || [];
      const notes = selSheet.notes || [];

      if (missIds.length === 0 && missKws.length === 0 && omits.length === 0 && notes.length === 0) {
        html += '<div class="muted">欠落・省略兆候・注記はありません（完全一致 PASS）。</div>';
      } else {
        if (missIds.length > 0) {
          html +=
            "<h4>Layer 1: 欠落した識別子・コード・数値 (" +
            missIds.length +
            "件)</h4>" +
            '<table class="data-table"><thead><tr><th>欠落トークン</th><th>種別</th><th>元座標 / 図形ID</th><th>元テキスト抜粋</th></tr></thead><tbody>' +
            missIds
              .map(
                (m) =>
                  "<tr><td><code>" +
                  escapeHtml(m.token) +
                  "</code></td><td><code>" +
                  escapeHtml(m.source_type) +
                  "</code></td><td><code>" +
                  escapeHtml(m.location) +
                  "</code></td><td>" +
                  escapeHtml(m.context_snippet) +
                  "</td></tr>"
              )
              .join("") +
            "</tbody></table>";
        }
        if (missKws.length > 0) {
          html +=
            "<h4 style=\"margin-top:14px;\">Layer 2: 欠落した日本語キーワード (" +
            missKws.length +
            "件)</h4>" +
            '<table class="data-table"><thead><tr><th>欠落キーワード</th><th>種別</th><th>元座標 / 図形ID</th><th>元テキスト抜粋</th></tr></thead><tbody>' +
            missKws
              .map(
                (m) =>
                  "<tr><td><code>" +
                  escapeHtml(m.token) +
                  "</code></td><td><code>" +
                  escapeHtml(m.source_type) +
                  "</code></td><td><code>" +
                  escapeHtml(m.location) +
                  "</code></td><td>" +
                  escapeHtml(m.context_snippet) +
                  "</td></tr>"
              )
              .join("") +
            "</tbody></table>";
        }
        if (omits.length > 0) {
          html +=
            '<h4 style="margin-top:14px;">Layer 3: 新規増加した省略表現 (' +
            omits.length +
            "件)</h4><ul>" +
            omits
              .map(
                (a) =>
                  "<li><code>" +
                  escapeHtml(a.phrase) +
                  "</code>: 元テキスト " +
                  a.source_count +
                  "回 → 出力MD " +
                  a.output_count +
                  "回</li>"
              )
              .join("") +
            "</ul>";
        }
        if (notes.length > 0) {
          html +=
            '<h4 style="margin-top:14px;">注記・画像リンクチェック</h4><ul>' +
            notes.map((n) => "<li>" + escapeHtml(n) + "</li>").join("") +
            "</ul>";
        }
      }

      html += "</div></div>";
    }

    container.innerHTML = html;

    container.querySelectorAll(".s4-row").forEach((tr) => {
      tr.addEventListener("click", (ev) => {
        if (ev.target.closest("button")) return;
        state.s4SelectedKey = tr.dataset.key;
        renderStage4();
      });
    });

    container.querySelectorAll(".btn-jump-s3").forEach((btn) => {
      btn.addEventListener("click", async () => {
        if (!confirmDiscardEdits()) return;
        state.s3Dirty = false;
        state.s3Selected = {
          book_slug: btn.dataset.book,
          sheet_slug: btn.dataset.sheet,
          kind: "markdown",
        };
        switchStage("stage3");
        await loadStage3Sheet(btn.dataset.book, btn.dataset.sheet, "markdown");
      });
    });
  }

  // ==================== Stage Trigger Handlers ====================

  async function runStage1Click() {
    const project = $("project-select").value || $("new-project-name").value.trim();
    if (!project) {
      showBanner("まず左サイドバーから案件を選択するか、ファイルをアップロードしてください。", "warn");
      return;
    }
    try {
      const job = await apiJson("/api/runs/stage1", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          project,
          convert_legacy: $("s1-convert-legacy").checked,
          converter_backend: $("s1-converter-backend").value,
          snapshot_input: $("s1-snapshot-input").checked,
        }),
      });
      startJobPolling(job, async (done) => {
        await loadOverview(true);
        if (await selectRun(done.project, done.run_id)) switchStage("stage1");
      });
    } catch (err) {
      showBanner("Stage 1 開始エラー: " + err.message, "error");
    }
  }

  async function runStage2Click() {
    if (!state.activeRun) {
      showBanner("先に Stage 1 を実行するか、左メニューからランを選択してください。", "warn");
      return;
    }
    if (state.s1Pending.size > 0) {
      await saveStage1Selection();
    }
    const { project, run_id } = state.activeRun;
    try {
      const job = await apiJson(
        "/api/runs/" + encodeURIComponent(project) + "/" + encodeURIComponent(run_id) + "/stage2",
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            extract_comments: $("s2-extract-comments").checked,
            exclude_strikethrough: $("s2-exclude-strike").checked,
            extract_images: $("s2-extract-images").checked,
            sheet_filter: $("s2-sheet-filter").value.trim() || null,
            clean: $("s2-clean").checked,
          }),
        }
      );
      startJobPolling(job, async (done) => {
        if (isActiveRun(done)) {
          state.s2Selected = null;
          state.s2Data = null;
        }
        await loadOverview(true);
      });
    } catch (err) {
      showBanner("Stage 2 開始エラー: " + err.message, "error");
    }
  }

  async function runStage3Click() {
    if (!confirmDiscardEdits()) return;
    await startStage3(false);
  }

  async function startStage3(overwriteEdited) {
    if (!state.activeRun) {
      showBanner("先にランを選択してください。", "warn");
      return;
    }
    const { project, run_id } = state.activeRun;
    try {
      const job = await apiJson(
        "/api/runs/" + encodeURIComponent(project) + "/" + encodeURIComponent(run_id) + "/stage3",
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            mode: $("s3-mode").value,
            book_filter: $("s3-book-filter").value.trim() || null,
            sheet_filter: $("s3-sheet-filter").value.trim() || null,
            clean: $("s3-clean").checked,
            overwrite_edited: overwriteEdited,
          }),
        }
      );
      state.s3Dirty = false;
      startJobPolling(job, async (done) => {
        if (isActiveRun(done)) {
          state.s3Selected = null;
          state.s3Data = null;
          state.s3Dirty = false;
        }
        await loadOverview(true);
      });
    } catch (err) {
      if (err.detail && err.detail.code === "manual_edits_exist") {
        const ok = confirm(
          err.message +
            "\n続けると手動編集は失われます。上書きして実行しますか？\n\n・" +
            err.detail.sheets.join("\n・")
        );
        if (ok) await startStage3(true);
        return;
      }
      showBanner("Stage 3 開始エラー: " + err.message, "error");
    }
  }

  async function runStage4Click() {
    if (!state.activeRun) {
      showBanner("先にランを選択してください。", "warn");
      return;
    }
    const { project, run_id } = state.activeRun;
    try {
      const job = await apiJson(
        "/api/runs/" + encodeURIComponent(project) + "/" + encodeURIComponent(run_id) + "/stage4",
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            book_filter: $("s4-book-filter").value.trim() || null,
            sheet_filter: $("s4-sheet-filter").value.trim() || null,
            clean: $("s4-clean").checked,
          }),
        }
      );
      startJobPolling(job, async (done) => {
        if (isActiveRun(done)) state.s4SelectedKey = null;
        await loadOverview(true);
      });
    } catch (err) {
      showBanner("Stage 4 開始エラー: " + err.message, "error");
    }
  }

  // ==================== Bootstrap ====================

  function init() {
    $("btn-toggle-sidebar").addEventListener("click", () => {
      $("sidebar").classList.toggle("collapsed");
    });

    $("btn-refresh").addEventListener("click", () => loadOverview(true));

    $("project-select").addEventListener("change", (ev) => {
      state.activeProject = ev.target.value;
      renderProjectFileSummary();
    });

    // Drag-and-drop upload
    const dropzone = $("dropzone");
    const fileInput = $("file-input");
    dropzone.addEventListener("click", () => fileInput.click());
    dropzone.addEventListener("keydown", (ev) => {
      if (ev.key === "Enter" || ev.key === " ") {
        ev.preventDefault();
        fileInput.click();
      }
    });
    fileInput.addEventListener("change", () => {
      handleFileUpload(fileInput.files);
      fileInput.value = "";
    });
    dropzone.addEventListener("dragover", (ev) => {
      ev.preventDefault();
      dropzone.classList.add("dragover");
    });
    dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
    dropzone.addEventListener("drop", (ev) => {
      ev.preventDefault();
      dropzone.classList.remove("dragover");
      handleFileUpload(ev.dataTransfer.files);
    });

    // Stepper tabs
    document.querySelectorAll(".step-tab").forEach((btn) => {
      btn.addEventListener("click", () => switchStage(btn.dataset.stage));
    });

    // Stage run buttons
    $("btn-run-stage1").addEventListener("click", runStage1Click);
    $("btn-run-stage2").addEventListener("click", runStage2Click);
    $("btn-run-stage3").addEventListener("click", runStage3Click);
    $("btn-run-stage4").addEventListener("click", runStage4Click);

    window.addEventListener("beforeunload", (ev) => {
      if (state.s3Dirty || state.s1Pending.size > 0) ev.preventDefault();
    });

    loadOverview(false);
  }

  document.addEventListener("DOMContentLoaded", init);
})();
