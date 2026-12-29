/**
 * 鋼筋自動核對系統 — 離線前端互動主控邏輯 (app.js)
 * 零外部依賴、支援檔案拖曳上傳、即時任務輪詢、互動篩選搜尋、
 * 原生 <dialog> 逐柱斷面並排放大預覽（含鍵盤 ← / → 翻柱）與歷史紀錄載入。
 */

(() => {
  "use strict";

  // ===================== 狀態管理 =====================
  const fileStore = {
    col: { shop_pdf: [], prev_shop_pdf: [], s3a: [], plan: [] },
    beam: { shop_pdf: [], schedule: [], plan: [], num_plan: [], steel: [] },
  };

  let currentResult = null;
  let currentSubTab = "issues";
  let currentSevFilter = "ALL";
  let currentSearch = "";
  let activePollTimer = null;
  let dlgColIndex = 0;
  let dlgShopView = "sec";

  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => Array.from(document.querySelectorAll(sel));

  function esc(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function formatBytes(bytes) {
    if (!bytes) return "0 B";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1048576) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / 1048576).toFixed(1)} MB`;
  }

  function guessBuildingLabel(filename) {
    const m = filename.match(/([A-Z])棟/i);
    if (m) return `${m[1].toUpperCase()}棟`;
    if (/-A\d{2}/i.test(filename)) return "A棟";
    if (/-B\d{2}/i.test(filename)) return "B棟";
    return "";
  }

  function normFloorClient(raw) {
    const t = String(raw || "").trim().toUpperCase().replace(/FL/g, "F");
    return /^\d+$/.test(t) ? `${t}F` : t;
  }

  function guessFloorFromFilename(filename) {
    const m = String(filename || "").match(/(?:^|[^A-Za-z0-9])(B\d+FL?|\d+FL?|R\d*FL?|RHF|PRF)(?![A-Za-z0-9])/i);
    return m ? normFloorClient(m[1]) : "";
  }

  function getDetectedPdfFloors(scope) {
    const arr = fileStore[scope]?.shop_pdf || [];
    const floors = new Set();
    for (const it of arr) {
      const fl = guessFloorFromFilename(it.file?.name || "");
      if (fl) floors.add(fl);
    }
    return Array.from(floors);
  }

  function syncFloorFromUploads(scope) {
    const inputEl = scope === "col" ? $("#colFloor") : $("#beamFloor");
    const hintEl = scope === "col" ? $("#colFloorHint") : $("#beamFloorHint");
    if (!inputEl || !hintEl) return;

    const detected = getDetectedPdfFloors(scope);
    const curVal = normFloorClient(inputEl.value);
    hintEl.classList.remove("warn", "ok");

    if (!detected.length) {
      hintEl.textContent = "";
      return;
    }
    if (detected.length > 1) {
      hintEl.textContent = `⚠ 偵測到不同樓層檔名（${detected.join("、")}），請確認目標樓層`;
      hintEl.classList.add("warn");
      return;
    }
    const detFl = detected[0];
    if (!curVal) {
      inputEl.value = detFl;
      hintEl.textContent = `✓ 已依檔名自動帶入 ${detFl}`;
      hintEl.classList.add("ok");
    } else if (curVal !== detFl) {
      hintEl.textContent = `⚠ 上傳檔名含 ${detFl}，與目前設定 ${curVal} 不符！`;
      hintEl.classList.add("warn");
    } else {
      hintEl.textContent = `✓ 與上傳檔名樓層相符（${detFl}）`;
      hintEl.classList.add("ok");
    }
  }

  // ===================== 頂部分頁與環境偵測 =====================
  function switchMainTab(tabName) {
    $$(".main-tab").forEach((btn) => {
      const on = btn.dataset.tab === tabName;
      btn.classList.toggle("active", on);
      btn.setAttribute("aria-selected", on ? "true" : "false");
    });
    $$(".tab-panel").forEach((p) => p.classList.toggle("active", p.id === `panel-${tabName}`));
    if (tabName === "history") loadHistory();
  }

  async function initEnv() {
    try {
      const res = await fetch("/api/env");
      const data = await res.json();
      const pill = $("#envPill");
      const txt = $("#envText");
      if (data.autocad && data.autocad.available) {
        txt.textContent = `離線就緒｜${data.autocad.label}`;
        pill.classList.remove("warn");
      } else {
        txt.textContent = `離線就緒｜${data.autocad?.label || "僅支援 .dxf"}`;
        pill.classList.add("warn");
      }
    } catch {
      $("#envText").textContent = "無法連線至本機伺服器";
      $("#envPill").classList.add("warn");
    }
  }

  // ===================== 檔案佇列與拖曳上傳 =====================
  function addFiles(scope, slot, fileList, singleOnly = false) {
    const arr = fileStore[scope][slot];
    if (singleOnly) arr.length = 0;

    for (const f of Array.from(fileList)) {
      // 鋼構圖資料夾上傳時僅保留 .dwg / .dxf
      if (slot === "steel" && !/\.(dwg|dxf)$/i.test(f.name)) continue;
      const exists = arr.some((x) => x.file.name === f.name && x.file.size === f.size);
      if (!exists) {
        let autoLabel = "";
        if (scope === "col" && slot === "prev_shop_pdf") {
          autoLabel = guessFloorFromFilename(f.name);
        } else if (slot === "s3a" || (scope === "beam" && slot === "shop_pdf")) {
          autoLabel = guessBuildingLabel(f.name);
        }
        arr.push({ file: f, label: autoLabel });
      }
    }
    renderFileList(scope, slot);
    if (slot === "shop_pdf") syncFloorFromUploads(scope);
  }

  function renderFileList(scope, slot) {
    const container = $(`#list-${scope}-${slot}`);
    if (!container) return;
    const arr = fileStore[scope][slot];
    if (!arr.length) {
      container.innerHTML = "";
      return;
    }

    const needLabel =
      (scope === "col" && (slot === "s3a" || slot === "shop_pdf" || slot === "prev_shop_pdf")) ||
      (scope === "beam" && slot === "shop_pdf");
    if (slot === "steel" && arr.length > 6) {
      // 鋼柱製造圖常達 20~40 檔，顯示精簡摘要＋前 5 筆
      const preview = arr.slice(0, 5).map((item, idx) => chipHtml(scope, slot, item, idx, false)).join("");
      container.innerHTML = `
        <div class="file-chip" style="background:#eff6ff;border-color:#93c5fd;">
          <span class="file-chip-name">已選取共 ${arr.length} 份鋼柱製造圖（C*.dwg / .dxf）</span>
          <button type="button" class="file-del-btn" data-clear-slot="1" data-scope="${scope}" data-slot="${slot}" title="清空全部">清空</button>
        </div>
        ${preview}
        <div class="muted" style="font-size:0.78rem;padding-left:4px;">... 其餘 ${arr.length - 5} 份已加入佇列</div>
      `;
      return;
    }

    container.innerHTML = arr.map((item, idx) => chipHtml(scope, slot, item, idx, needLabel)).join("");
  }

  function chipHtml(scope, slot, item, idx, needLabel) {
    const slotTag = slot === "num_plan" ? `<span class="badge-opt">流水號</span>` : (slot === "plan" && scope === "beam" ? `<span class="badge-opt">S1A</span>` : "");
    const isPrevFloorLbl = scope === "col" && slot === "prev_shop_pdf";
    const lblPlaceholder = isPrevFloorLbl ? "樓層如2F" : "棟別";
    const lblTitle = isPrevFloorLbl
      ? "可手動指定樓層標籤（如 2F、1F）；留空則自動讀取 PDF 內標示樓層"
      : "可輸入棟別標籤，如 A棟、B棟";
    const labelInput = needLabel
      ? `<input type="text" class="file-label-input${isPrevFloorLbl ? " floor-lbl" : ""}" value="${esc(item.label)}" placeholder="${lblPlaceholder}" data-scope="${scope}" data-slot="${slot}" data-idx="${idx}" title="${lblTitle}" />`
      : "";
    return `
      <div class="file-chip">
        ${slotTag}
        <span class="file-chip-name" title="${esc(item.file.name)}">${esc(item.file.name)}</span>
        <span class="file-chip-size">${formatBytes(item.file.size)}</span>
        ${labelInput}
        <button type="button" class="file-del-btn" data-del-file="1" data-scope="${scope}" data-slot="${slot}" data-idx="${idx}" title="移除">✕</button>
      </div>
    `;
  }

  function bindUploadControls() {
    $$(".pick-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        const inp = document.getElementById(btn.dataset.for);
        if (inp) {
          inp.value = "";
          inp.click();
        }
      });
    });

    $("#colShopInput").addEventListener("change", (e) => addFiles("col", "shop_pdf", e.target.files));
    $("#colPrevShopInput").addEventListener("change", (e) => addFiles("col", "prev_shop_pdf", e.target.files));
    $("#colS3aInput").addEventListener("change", (e) => addFiles("col", "s3a", e.target.files));
    $("#colPlanInput").addEventListener("change", (e) => addFiles("col", "plan", e.target.files, true));

    $("#beamShopInput").addEventListener("change", (e) => addFiles("beam", "shop_pdf", e.target.files));
    $("#beamSchedInput").addEventListener("change", (e) => addFiles("beam", "schedule", e.target.files));
    $("#beamPlanInput").addEventListener("change", (e) => addFiles("beam", "plan", e.target.files, true));
    $("#beamNumPlanInput").addEventListener("change", (e) => addFiles("beam", "num_plan", e.target.files, true));
    $("#beamSteelFiles").addEventListener("change", (e) => addFiles("beam", "steel", e.target.files));
    $("#beamSteelDir").addEventListener("change", (e) => addFiles("beam", "steel", e.target.files));

    // 拖曳上傳支援
    $$(".upload-box").forEach((box) => {
      const scope = box.dataset.scope;
      const slot = box.dataset.slot;
      box.addEventListener("dragover", (e) => {
        e.preventDefault();
        box.classList.add("dragover");
      });
      box.addEventListener("dragleave", () => box.classList.remove("dragover"));
      box.addEventListener("drop", (e) => {
        e.preventDefault();
        box.classList.remove("dragover");
        if (e.dataTransfer?.files?.length) {
          const single = slot === "plan";
          addFiles(scope, slot, e.dataTransfer.files, single);
        }
      });
    });

    // 委派移除與標籤修改
    document.addEventListener("click", (e) => {
      const delBtn = e.target.closest("[data-del-file]");
      if (delBtn) {
        const { scope, slot, idx } = delBtn.dataset;
        fileStore[scope][slot].splice(Number(idx), 1);
        renderFileList(scope, slot);
        if (slot === "shop_pdf") syncFloorFromUploads(scope);
        return;
      }
      const clrBtn = e.target.closest("[data-clear-slot]");
      if (clrBtn) {
        const { scope, slot } = clrBtn.dataset;
        fileStore[scope][slot].length = 0;
        renderFileList(scope, slot);
      }
    });

    document.addEventListener("input", (e) => {
      if (e.target.classList.contains("file-label-input")) {
        const { scope, slot, idx } = e.target.dataset;
        const item = fileStore[scope]?.[slot]?.[Number(idx)];
        if (item) item.label = e.target.value;
      }
    });

    $("#btnResetCol").addEventListener("click", () => {
      Object.keys(fileStore.col).forEach((k) => { fileStore.col[k].length = 0; renderFileList("col", k); });
      $("#colFloor").value = "";
      syncFloorFromUploads("col");
    });
    $("#btnResetBeam").addEventListener("click", () => {
      Object.keys(fileStore.beam).forEach((k) => { fileStore.beam[k].length = 0; renderFileList("beam", k); });
      $("#beamFloor").value = "";
      syncFloorFromUploads("beam");
    });

    $("#colFloor").addEventListener("input", () => syncFloorFromUploads("col"));
    $("#beamFloor").addEventListener("input", () => syncFloorFromUploads("beam"));
  }

  // ===================== 上傳並啟動核對任務 =====================
  function setProgress(pct, title, stage, logs) {
    const sec = $("#progressSection");
    sec.classList.remove("hidden");
    $("#progressPct").textContent = `${pct}%`;
    $("#progressBar").style.width = `${pct}%`;
    if (title) $("#progressTitle").textContent = title;
    if (stage) $("#progressStage").textContent = stage;
    if (logs) {
      const pre = $("#progressLog");
      pre.textContent = Array.isArray(logs) ? logs.join("\n") : String(logs);
      pre.scrollTop = pre.scrollHeight;
    }
  }

  async function startAudit(auditType) {
    const isCol = auditType === "column";
    const scope = isCol ? "col" : "beam";
    const btn = isCol ? $("#btnRunCol") : $("#btnRunBeam");

    // 驗證必填欄位
    if (isCol) {
      if (!fileStore.col.shop_pdf.length) return alert("請先上傳至少 1 份「柱施工圖 PDF」！");
      if (!fileStore.col.s3a.length) return alert("請先上傳至少 1 份「結構柱配筋圖 S3A (.dwg/.dxf)」！");
      if (!$("#colFloor").value.trim()) return alert("請填寫目標樓層（例如 2F）！");
    } else {
      if (!fileStore.beam.shop_pdf.length) return alert("請先上傳至少 1 份「梁施工圖 PDF」！");
      if (!fileStore.beam.schedule.length) return alert("請先上傳至少 1 份「結構梁配筋表 S4A (.dwg/.dxf)」！");
      if (!$("#beamFloor").value.trim()) return alert("請填寫目標樓層（例如 2F）！");
    }

    const floorNorm = normFloorClient(isCol ? $("#colFloor").value : $("#beamFloor").value);
    const detectedFloors = getDetectedPdfFloors(scope);
    if (detectedFloors.length === 1 && floorNorm && floorNorm !== detectedFloors[0]) {
      const ok = confirm(
        `警告：您上傳的施工圖檔名顯示樓層為「${detectedFloors[0]}」，但目標樓層設定為「${floorNorm}」，可能導致比對到錯誤樓層的配筋表！\n\n確定仍要繼續執行嗎？（按「取消」可返回修改樓層）`
      );
      if (!ok) return;
    } else if (detectedFloors.length > 1) {
      const ok = confirm(
        `警告：您上傳的施工圖檔名包含多個不同樓層（${detectedFloors.join("、")}），目前目標樓層設定為「${floorNorm}」。\n\n確定仍要繼續執行嗎？`
      );
      if (!ok) return;
    }

    const params = isCol
      ? {
          project: $("#colProject").value.trim() || "未命名專案",
          floor: floorNorm,
          prev_floor: normFloorClient($("#colPrevFloor").value),
          next_floor: normFloorClient($("#colNextFloor").value),
          cover_deduct: Number($("#colCoverDeduct").value) || 10,
        }
      : {
          project: $("#beamProject").value.trim() || "未命名專案",
          floor: floorNorm,
          mode: $("#beamMode").value,
          cover_deduct: Number($("#beamCoverDeduct").value) || 10,
          small_beam_width: Number($("#beamSmallW").value) || 25,
          web_depth: Number($("#beamWebD").value) || 90,
          allow_small_beam_8cm: Boolean($("#beamAllowSmall8cm")?.checked),
        };

    btn.disabled = true;
    $("#resultSection").classList.add("hidden");
    setProgress(2, `正在執行 ${params.project}（${params.floor} ${isCol ? "柱" : "梁"}核對）...`, "建立任務工作區...", ["[系統] 建立隔離工作區中..."]);
    $("#progressSection").scrollIntoView({ behavior: "smooth", block: "nearest" });

    try {
      // 1. 初始化任務
      const initRes = await fetch("/api/runs/init", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ audit_type: auditType, params }),
      });
      const initData = await initRes.json();
      if (!initRes.ok) throw new Error(initData.error || "初始化任務失敗");
      const runId = initData.run_id;

      // 2. 逐檔串流上傳（零 multipart 編碼陷阱，完美支援中文檔名）
      const uploadQueue = [];
      for (const [slot, items] of Object.entries(fileStore[scope])) {
        for (const it of items) uploadQueue.push({ slot, item: it });
      }
      const logBuf = [`[系統] 任務 ID：${runId}，準備上傳 ${uploadQueue.length} 份圖檔...`];

      for (let i = 0; i < uploadQueue.length; i++) {
        const { slot, item } = uploadQueue[i];
        const pct = 5 + Math.round(((i + 1) / Math.max(1, uploadQueue.length)) * 10);
        setProgress(pct, null, `上傳檔案 (${i + 1}/${uploadQueue.length})：${item.file.name}`, logBuf);

        const q = `slot=${encodeURIComponent(slot)}&label=${encodeURIComponent(item.label || "")}`;
        const upRes = await fetch(`/api/runs/${runId}/upload?${q}`, {
          method: "POST",
          headers: {
            "Content-Type": "application/octet-stream",
            "X-Filename": encodeURIComponent(item.file.name),
          },
          body: item.file,
        });
        const upData = await upRes.json();
        if (!upRes.ok) throw new Error(upData.error || `上傳失敗：${item.file.name}`);
        logBuf.push(`[上傳] ${item.file.name} (${formatBytes(upData.size)}) 完成`);
      }

      // 3. 觸發背景核對
      setProgress(16, null, "啟動核對核心引擎...", logBuf);
      const stRes = await fetch(`/api/runs/${runId}/start`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ params }),
      });
      const stData = await stRes.json();
      if (!stRes.ok) throw new Error(stData.error || "啟動失敗");

      // 4. 輪詢狀態
      pollJob(runId, btn);
    } catch (err) {
      btn.disabled = false;
      setProgress(100, "執行失敗", err.message, [`[ERROR] ${err.message}`]);
    }
  }

  function pollJob(runId, btn) {
    if (activePollTimer) clearInterval(activePollTimer);
    activePollTimer = setInterval(async () => {
      try {
        const res = await fetch(`/api/runs/${runId}/status`);
        const st = await res.json();
        setProgress(st.progress || 20, null, st.stage || "執行中...", st.logs || []);

        if (st.status === "done") {
          clearInterval(activePollTimer);
          activePollTimer = null;
          if (btn) btn.disabled = false;
          await loadRunResult(runId);
          loadHistory();
        } else if (st.status === "error") {
          clearInterval(activePollTimer);
          activePollTimer = null;
          if (btn) btn.disabled = false;
          setProgress(100, "核對過程發生錯誤", st.error || "請檢視日誌", st.logs || []);
        }
      } catch (e) {
        clearInterval(activePollTimer);
        if (btn) btn.disabled = false;
      }
    }, 900);
  }

  // ===================== 載入與渲染核對結果 =====================
  async function loadRunResult(runId) {
    const res = await fetch(`/api/runs/${runId}/result`);
    const data = await res.json();
    if (!res.ok) {
      alert(data.error || "讀取核對結果失敗");
      return;
    }
    currentResult = data;
    currentSevFilter = "ALL";
    currentSearch = "";
    $("#resSearch").value = "";
    $$("#sevPills .pill").forEach((p) => p.classList.toggle("active", p.dataset.sev === "ALL"));

    const isCol = data.audit_type === "column";
    const rm = data.run_meta || {};
    const sm = rm.summary || {};

    $("#resultSection").classList.remove("hidden");
    $("#resTypeBadge").textContent = sm.mode_label || (isCol ? "柱核對" : "梁核對");
    $("#resTitle").textContent = `${rm.project || ""} — ${rm.floor || ""} ${isCol ? "柱鋼筋" : "梁鋼筋"}核對結果`;
    $("#resSubtitle").textContent = `任務編號：${runId} ｜ 完成時間：${rm.finished_at || rm.created_at || ""}`;

    const warnBox = $("#resFloorWarn");
    if (warnBox) {
      const fws = data.floor_warnings || [];
      if (fws.length) {
        warnBox.innerHTML = fws.map((w) => `⚠ ${esc(w.message)}`).join("<br>");
        warnBox.classList.remove("hidden");
      } else {
        warnBox.textContent = "";
        warnBox.classList.add("hidden");
      }
    }

    // 下載與開資料夾按鈕
    const dlHtml = (rm.downloads || []).map((d) => {
      const cls = d.kind === "pdf" ? "btn btn-success btn-sm" : "btn btn-primary btn-sm";
      const url = `/api/runs/${runId}/file/${encodeURIComponent(d.rel_path)}?download=1`;
      return `<a class="${cls}" href="${url}" download="${esc(d.name)}">${esc(d.label)}</a>`;
    }).join("") + `<button type="button" class="btn btn-outline btn-sm" id="btnOpenOutFolder">開啟輸出資料夾</button>`;
    $("#downloadActions").innerHTML = dlHtml;
    $("#btnOpenOutFolder").addEventListener("click", () => {
      fetch(`/api/runs/${runId}/open-folder`, { method: "POST" });
    });

    // KPI 卡片
    if (isCol) {
      const errCls = sm.error_count > 0 ? "err" : "ok";
      $("#kpiGrid").innerHTML = `
        <div class="kpi-card info"><div class="kpi-lbl">總核對柱數</div><div class="kpi-val">${sm.total_items} 根</div><div class="kpi-sub">7 大項全項交叉核對</div></div>
        <div class="kpi-card ok"><div class="kpi-lbl">合格柱數</div><div class="kpi-val">${sm.clean_count} 根</div><div class="kpi-sub">斷面／主筋／箍筋／繫筋皆相符</div></div>
        <div class="kpi-card ${errCls}"><div class="kpi-lbl">異常須修正</div><div class="kpi-val">${sm.error_count} 根</div><div class="kpi-sub">高 ${sm.high_issues} 筆 ／ 中 ${sm.med_issues} 筆</div></div>
        <div class="kpi-card warn"><div class="kpi-lbl">耐震全柱圍束 (Lo)</div><div class="kpi-val">${sm.full_confined_cols ?? 0} 根</div><div class="kpi-sub">現場覆核提示：${sm.tip_issues} 項</div></div>
      `;
      $("#resSubTabs").innerHTML = `
        <button class="sub-tab active" data-sub="columns">逐柱明細與斷面預覽 (${(data.columns || []).length})</button>
        <button class="sub-tab" data-sub="issues">異常與提示清單 (${(data.issues || []).length})</button>
        <button class="sub-tab" data-sub="plan">平面漏多柱比對 (${(data.plan_audit || []).length})</button>
      `;
      currentSubTab = "columns";
    } else {
      const errCls = sm.high_issues > 0 ? "err" : (sm.med_issues > 0 ? "warn" : "ok");
      const allBeamCnt = sm.total_items || 0;
      const isSrc = data.mode === "src";
      $("#kpiGrid").innerHTML = `
        <div class="kpi-card info"><div class="kpi-lbl">總檢核梁跨</div><div class="kpi-val">${allBeamCnt} 跨</div><div class="kpi-sub">${esc(sm.mode_label)}</div></div>
        <div class="kpi-card ok"><div class="kpi-lbl">完全相符</div><div class="kpi-val">${sm.clean_count} 跨</div><div class="kpi-sub">斷面、主筋、箍筋相符</div></div>
        <div class="kpi-card ${errCls}"><div class="kpi-lbl">異常問題</div><div class="kpi-val">高 ${sm.high_issues} / 中 ${sm.med_issues}</div><div class="kpi-sub">提示覆核：${sm.tip_issues} 筆</div></div>
        <div class="kpi-card warn"><div class="kpi-lbl">${isSrc ? "SRC 鋼構續接器" : "核對模式"}</div><div class="kpi-val">${isSrc ? (sm.coupler_count + " 處") : "純 RC"}</div><div class="kpi-sub">${isSrc ? "已執行 ae 雙向比對" : "無鋼柱續接器核對"}</div></div>
      `;
      $("#resSubTabs").innerHTML = `
        <button class="sub-tab active" data-sub="issues">條列問題清單 (${(data.issues || []).length})</button>
        <button class="sub-tab" data-sub="beams">逐梁核對明細 (${allBeamCnt})</button>
        ${isSrc ? `<button class="sub-tab" data-sub="couplers">SRC 續接器明細 (${(data.coupler_rows || []).length})</button>` : ""}
        <button class="sub-tab" data-sub="plan">平面漏多梁比對 (${(data.plan_compare_rows || []).length})</button>
      `;
      currentSubTab = "issues";
    }

    $$("#resSubTabs .sub-tab").forEach((b) => {
      b.addEventListener("click", () => {
        $$("#resSubTabs .sub-tab").forEach((x) => x.classList.remove("active"));
        b.classList.add("active");
        currentSubTab = b.dataset.sub;
        renderResultTable();
      });
    });

    renderResultTable();
    $("#resultSection").scrollIntoView({ behavior: "smooth", block: "start" });
  }

  function sevTag(sev) {
    if (sev === "高") return `<span class="tag tag-high">高</span>`;
    if (sev === "中") return `<span class="tag tag-med">中</span>`;
    if (sev === "提示") return `<span class="tag tag-tip">提示</span>`;
    return `<span class="tag tag-ok">${esc(sev)}</span>`;
  }

  function renderResultTable() {
    if (!currentResult) return;
    const wrap = $("#resTableWrap");
    const isCol = currentResult.audit_type === "column";
    const kw = currentSearch.trim().toLowerCase();
    const sev = currentSevFilter;
    const matchKw = (vals) => !kw || vals.some((v) => String(v ?? "").toLowerCase().includes(kw));

    // ---- 柱核對分頁 ----
    if (isCol && currentSubTab === "columns") {
      const cols = (currentResult.columns || []).filter((c) => {
        if (sev === "高" && c.high_cnt === 0) return false;
        if (sev === "中" && c.med_cnt === 0) return false;
        if (sev === "提示" && c.tip_cnt === 0) return false;
        return matchKw([c.col_id, c.building, c.struct_section, c.overall_status, c.stir_spec_status, c.shrink_status]);
      });
      if (!cols.length) {
        wrap.innerHTML = `<div class="empty-state">查無符合篩選條件的柱資料。</div>`;
        return;
      }
      wrap.innerHTML = `
        <table class="data-table">
          <thead>
            <tr>
              <th>棟別</th><th>頁碼</th><th>柱號</th><th>狀態</th><th>斷面</th><th>施工主筋（含前層續接）</th>
              <th>異徑母套筒</th><th>外箍／縮柱</th><th>樓高/Hn</th><th>法定Lo / 實中央區</th>
              <th>箍筋檢核</th><th>繫筋(外/橫/縱/斜)</th><th>斷面對照</th>
            </tr>
          </thead>
          <tbody>
            ${cols.map((c) => {
              const origIdx = currentResult.columns.indexOf(c);
              const stCls = c.high_cnt > 0 ? "tag-high" : (c.med_cnt > 0 ? "tag-med" : "tag-ok");
              const shopRbText = c.shop_rebar || c.struct_rebar || "-";
              const structRbText = c.struct_rebar || "-";
              return `
                <tr class="clickable" data-open-col="${origIdx}" title="點擊開啟施工圖 vs 結構圖並排放大預覽">
                  <td>${esc(c.building)}</td>
                  <td>p.${esc(c.page)}</td>
                  <td><b>${esc(c.col_id)}</b></td>
                  <td><span class="tag ${stCls}">${esc(c.overall_status)}</span></td>
                  <td>${esc(c.struct_section)}</td>
                  <td>${esc(shopRbText)}<br><small class="muted">結構：${esc(structRbText)}</small></td>
                  <td>${esc(c.shop_mothers)}</td>
                  <td>${esc(c.shop_outer)}${c.is_shrink_next ? `<br><small class="muted">縮→${esc(c.struct_next_section)}</small>` : ""}</td>
                  <td>${esc(c.floor_h)} / ${esc(c.hn_cm)}</td>
                  <td>Lo=${esc(c.lo_cm)} / 中=${esc(c.real_mid_h)}cm</td>
                  <td>${esc(c.stir_spec_status)}</td>
                  <td>${esc(c.shop_ties_summary)}</td>
                  <td><button type="button" class="btn btn-outline btn-sm" data-open-col="${origIdx}">放大比對</button></td>
                </tr>
              `;
            }).join("")}
          </tbody>
        </table>
      `;
      return;
    }

    if (isCol && currentSubTab === "issues") {
      const list = (currentResult.issues || []).filter((i) => {
        if (sev !== "ALL" && i.severity !== sev) return false;
        return matchKw([i.col_id, i.building, i.category, i.shop_val, i.struct_val, i.detail, i.action]);
      });
      if (!list.length) {
        wrap.innerHTML = `<div class="empty-state">本條件下無異常或提示項目（0 筆）。</div>`;
        return;
      }
      wrap.innerHTML = `
        <table class="data-table">
          <thead>
            <tr><th>嚴重度</th><th>棟別</th><th>頁碼</th><th>柱號</th><th>類別</th><th>施工圖</th><th>結構圖／規範基準</th><th>說明與建議處置</th></tr>
          </thead>
          <tbody>
            ${list.map((i) => {
              const colIdx = (currentResult.columns || []).findIndex((c) => c.col_id === i.col_id);
              const attr = colIdx >= 0 ? `class="clickable" data-open-col="${colIdx}"` : "";
              return `
                <tr ${attr}>
                  <td>${sevTag(i.severity)}</td>
                  <td>${esc(i.building)}</td>
                  <td>${i.page ? "p." + esc(i.page) : "-"}</td>
                  <td><b>${esc(i.col_id)}</b></td>
                  <td>${esc(i.category)}</td>
                  <td>${esc(i.shop_val)}</td>
                  <td>${esc(i.struct_val)}</td>
                  <td><div>${esc(i.detail)}</div><div class="muted" style="color:#1e3a5f;font-weight:600;">→ ${esc(i.action)}</div></td>
                </tr>
              `;
            }).join("")}
          </tbody>
        </table>
      `;
      return;
    }

    if (isCol && currentSubTab === "plan") {
      const rows = (currentResult.plan_audit || []).filter((r) => matchKw([r.col_id, r.building, r.status]));
      wrap.innerHTML = `
        <table class="data-table">
          <thead><tr><th>棟別</th><th>柱號</th><th>S1A 平面實繪</th><th>S1A 柱尺寸表</th><th>S3A 柱配筋圖</th><th>施工圖 PDF</th><th>狀態</th></tr></thead>
          <tbody>
            ${rows.map((r) => `
              <tr>
                <td>${esc(r.building)}</td>
                <td><b>${esc(r.col_id)}</b></td>
                <td>${r.in_s1a_plan ? "有" : "-"}</td>
                <td>${r.in_s1a_table ? "有" : "-"}</td>
                <td>${r.in_s3a ? "有" : "缺"}</td>
                <td>${r.in_shop ? "有 (p." + esc(r.shop_page) + ")" : "缺"}</td>
                <td><span class="tag ${r.status.includes("正常") ? "tag-ok" : "tag-high"}">${esc(r.status)}</span></td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      `;
      return;
    }

    // ---- 梁核對分頁 ----
    if (!isCol && currentSubTab === "issues") {
      const list = (currentResult.issues || []).filter((i) => {
        if (sev !== "ALL" && i.severity !== sev) return false;
        return matchKw([i.building, i.beam_name, i.axis, i.category, i.shop_val, i.ref_val, i.desc]);
      });
      if (!list.length) {
        wrap.innerHTML = `<div class="empty-state">本條件下無梁核對問題項目（0 筆）。</div>`;
        return;
      }
      wrap.innerHTML = `
        <table class="data-table">
          <thead><tr><th>編號</th><th>嚴重度</th><th>棟別</th><th>頁碼</th><th>軸線</th><th>梁號</th><th>問題類別</th><th>施工圖內容</th><th>結構／鋼構基準</th><th>詳細說明</th></tr></thead>
          <tbody>
            ${list.map((i) => `
              <tr>
                <td>${esc(i.id)}</td>
                <td>${sevTag(i.severity)}</td>
                <td>${esc(i.building)}</td>
                <td>${esc(i.page)}</td>
                <td>${esc(i.axis)}</td>
                <td><b>${esc(i.beam_name)}</b></td>
                <td>${esc(i.category)}</td>
                <td>${esc(i.shop_val)}</td>
                <td>${esc(i.ref_val)}</td>
                <td>${esc(i.desc)}</td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      `;
      return;
    }

    if (!isCol && currentSubTab === "beams") {
      const allRows = Object.values(currentResult.beam_rows || {}).flat().filter((r) => {
        if (sev === "高" && r.overall === "相符") return false;
        return matchKw([r.building, r.beam_name, r.axis, r.shop_section, r.struct_section, r.overall, r.notes]);
      });
      wrap.innerHTML = `
        <table class="data-table">
          <thead><tr><th>棟別</th><th>頁碼</th><th>軸線</th><th>梁號</th><th>總判定</th><th>施工/結構斷面</th><th>主筋號數</th><th>上層支數(施/結)</th><th>下層支數(施/結)</th><th>箍筋(施/結)</th><th>腰筋</th><th>備註</th></tr></thead>
          <tbody>
            ${allRows.map((r) => `
              <tr>
                <td>${esc(r.building)}</td>
                <td>p.${esc(r.page)}</td>
                <td>${esc(r.axis)}</td>
                <td><b>${esc(r.beam_name)}</b></td>
                <td><span class="tag ${r.overall === "相符" ? "tag-ok" : "tag-high"}">${esc(r.overall)}</span></td>
                <td>${esc(r.shop_section)} / ${esc(r.struct_section)}</td>
                <td>${esc(r.shop_rebar)} / ${esc(r.struct_rebar)}</td>
                <td>${esc(r.shop_top)}<br><small class="muted">${esc(r.struct_top)}</small></td>
                <td>${esc(r.shop_bot)}<br><small class="muted">${esc(r.struct_bot)}</small></td>
                <td>${esc(r.shop_stirrup_dim)} ${esc(r.shop_stirrup_spc)}<br><small class="muted">${esc(r.struct_stirrup)}</small></td>
                <td>${esc(r.web_rebar)}</td>
                <td>${esc(r.notes)}</td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      `;
      return;
    }

    if (!isCol && currentSubTab === "couplers") {
      const rows = (currentResult.coupler_rows || []).filter((r) =>
        matchKw([r.col_id, r.beam_name, r.building, r.status, r.note])
      );
      wrap.innerHTML = `
        <table class="data-table">
          <thead><tr><th>鋼柱號</th><th>連接梁號</th><th>棟別/端點</th><th>鋼構續接器(上/下)</th><th>施工圖 ae (上/下)</th><th>彎鉤 ac / 貫穿</th><th>狀態</th><th>說明</th></tr></thead>
          <tbody>
            ${rows.map((r) => `
              <tr>
                <td><b>${esc(r.col_id)}</b></td>
                <td><b>${esc(r.beam_name)}</b></td>
                <td>${esc(r.building)} ${esc(r.side)} (p.${esc(r.page)})</td>
                <td>上${esc(r.steel_top)} / 下${esc(r.steel_bot)}</td>
                <td>上${esc(r.shop_ae_top)} / 下${esc(r.shop_ae_bot)}</td>
                <td>ac 上${esc(r.shop_ac_top)}/下${esc(r.shop_ac_bot)}；貫穿 上${esc(r.shop_through_top)}/下${esc(r.shop_through_bot)}</td>
                <td><span class="tag ${String(r.status).startsWith("相符") ? "tag-ok" : "tag-high"}">${esc(r.status)}</span></td>
                <td>${esc(r.note)}</td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      `;
      return;
    }

    if (!isCol && currentSubTab === "plan") {
      const rows = (currentResult.plan_compare_rows || []).filter((r) =>
        matchKw([r.beam_name, r.status, r.shop_locs, r.note])
      );
      wrap.innerHTML = `
        <table class="data-table">
          <thead><tr><th>梁號</th><th>S1A 平面圖</th><th>流水號圖</th><th>S4A 配筋表</th><th>施工圖位置</th><th>狀態</th><th>備註</th></tr></thead>
          <tbody>
            ${rows.map((r) => `
              <tr>
                <td><b>${esc(r.beam_name)}</b></td>
                <td>${esc(r.in_s1a)}</td>
                <td>${esc(r.in_num)}</td>
                <td>${esc(r.in_s4a)}</td>
                <td>${esc(r.shop_locs)}</td>
                <td><span class="tag ${r.status === "相符" ? "tag-ok" : "tag-high"}">${esc(r.status)}</span></td>
                <td>${esc(r.note)}</td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      `;
    }
  }

  // ===================== 原生 <dialog> 逐柱斷面並排放大 =====================
  function openColDialog(index) {
    if (!currentResult || currentResult.audit_type !== "column") return;
    const cols = currentResult.columns || [];
    if (!cols.length) return;
    dlgColIndex = (index + cols.length) % cols.length;
    const c = cols[dlgColIndex];

    $("#dlgColTitle").textContent = `${c.building} ${c.col_id}（施工圖第 ${c.page} 頁）— ${c.overall_status}`;
    $("#dlgColMeta").textContent = `第 ${dlgColIndex + 1} / ${cols.length} 根柱 ｜ 可按鍵盤 ← / → 快速切換相鄰柱`;

    const coDetails = c.shop_rebar_carryover_details || [];
    let coStripHtml = "";
    if (coDetails.length) {
      const byFl = new Map();
      for (const d of coDetails) {
        const fl = d.floor || "前層";
        if (!byFl.has(fl)) byFl.set(fl, []);
        byFl.get(fl).push(d);
      }
      const flParts = [];
      for (const [fl, arr] of byFl.entries()) {
        const subQty = arr.reduce((acc, it) => acc + (Number(it.qty) || 0), 0);
        const itemsTxt = arr.map((it) => `${esc(it.size)} L=${esc(it.len)}×${esc(it.qty)}`).join("、");
        flParts.push(`<b>${esc(fl)}</b>：${itemsTxt}（小計 ${subQty} 支）`);
      }
      const curQ = c.shop_rebar_current_qty ?? 0;
      const effQ = c.shop_rebar_effective_qty ?? (curQ + (c.shop_rebar_carryover_qty ?? 0));
      coStripHtml = `<div class="spec-kv spec-full"><b>跨層續接主筋明細</b><span>${flParts.join(" ＋ ")} ＋ <b>本層</b> ${curQ} 支 ＝ <b>共 ${effQ} 支</b></span></div>`;
    }

    $("#dlgSpecStrip").innerHTML = `
      <div class="spec-kv"><b>斷面 (施工 / 結構)</b><span>${esc(c.shop_section)} / ${esc(c.struct_section)}</span></div>
      <div class="spec-kv"><b>施工主筋 (含前層續接)</b><span>${esc(c.shop_rebar || "-")}</span></div>
      <div class="spec-kv"><b>結構主筋 (實繪基準)</b><span>${esc(c.struct_rebar || "-")}</span></div>
      <div class="spec-kv"><b>跨層異徑母套筒</b><span>${esc(c.shop_mothers)}（${esc(c.coupler_status)}）</span></div>
      <div class="spec-kv"><b>外箍 / 上層縮柱</b><span>${esc(c.shop_outer)} ｜ ${esc(c.shrink_status)}</span></div>
      <div class="spec-kv"><b>耐震圍束 Lo 驗算</b><span>H=${c.floor_h}, Hn=${c.hn_cm}, Lo=${c.lo_cm}cm, 實中央區=${c.real_mid_h}cm</span></div>
      <div class="spec-kv"><b>繫筋排數 (施工 / 結構)</b><span>${esc(c.shop_ties_summary)}</span></div>
      ${coStripHtml}
    `;

    updateDlgShopImage(c);
    $("#dlgStructImg").src = c.struct_s3a_url || "";
    $("#dlgS3aBadge").textContent = c.is_src ? "SRC 複合柱" : "RC 柱";

    const issList = c.issues || [];
    if (!issList.length) {
      $("#dlgIssuesBox").innerHTML = `<div class="dlg-issue-item ok">✓ 本柱經 7 大項交叉核對與耐震圍束區 Lo 驗算全數合格（0 異常、0 提示）。</div>`;
    } else {
      $("#dlgIssuesBox").innerHTML = issList.map((iss) => {
        const cls = iss.severity === "高" ? "high" : (iss.severity === "中" ? "med" : "");
        return `
          <div class="dlg-issue-item ${cls}">
            ${sevTag(iss.severity)} <b>${esc(iss.category)}</b>：${esc(iss.detail)}
            <div style="margin-top:4px;font-weight:700;">處置建議：${esc(iss.action)}</div>
          </div>
        `;
      }).join("");
    }

    const dlg = $("#colPreviewDialog");
    if (!dlg.open) dlg.showModal();
  }

  function updateDlgShopImage(c) {
    const src = dlgShopView === "top" ? (c.shop_top_url || c.shop_sec_url) : (c.shop_sec_url || c.shop_top_url);
    $("#dlgShopImg").src = src || "";
    $$(".mini-tab").forEach((b) => b.classList.toggle("active", b.dataset.shopview === dlgShopView));
  }

  // ===================== 歷史核對紀錄 =====================
  async function loadHistory() {
    try {
      const res = await fetch("/api/history");
      const data = await res.json();
      const items = data.items || [];
      $("#historyBadge").textContent = String(items.length);

      const listEl = $("#historyList");
      if (!items.length) {
        listEl.innerHTML = `<div class="empty-state">尚無歷史核對紀錄，請先至「柱鋼筋核對」或「梁鋼筋核對」執行一次檢核。</div>`;
        return;
      }

      listEl.innerHTML = items.map((it) => {
        const sm = it.summary || {};
        const isDone = it.status === "done";
        const typeTxt = it.audit_type === "column" ? "柱核對" : "梁核對";
        const badgeCls = !isDone ? "tag-high" : (sm.error_count > 0 || sm.high_issues > 0 ? "tag-med" : "tag-ok");
        const statusTxt = !isDone ? `錯誤 (${it.status})` : (sm.error_count > 0 || sm.high_issues > 0 ? `高 ${sm.high_issues || 0} / 中 ${sm.med_issues || 0}` : "全數合格");
        return `
          <div class="history-item">
            <div class="history-top">
              <div>
                <h4 class="history-title">${esc(it.project || "未命名")} — ${esc(it.floor || "")}（${typeTxt}）</h4>
                <div class="history-meta">${esc(it.created_at)} ｜ ID: ${esc(it.run_id)}</div>
              </div>
              <span class="tag ${badgeCls}">${statusTxt}</span>
            </div>
            <div class="history-stats">
              ${isDone ? `<span>檢核數：<b>${sm.total_items ?? "-"}</b></span><span>提示：<b>${sm.tip_issues ?? 0}</b></span>` : `<span style="color:#b91c1c;">${esc(it.error || "執行未完成")}</span>`}
            </div>
            <div class="history-btns">
              ${isDone ? `<button type="button" class="btn btn-primary btn-sm" data-load-run="${esc(it.run_id)}">載入檢視結果</button>` : ""}
              <button type="button" class="btn btn-outline btn-sm" data-open-run="${esc(it.run_id)}">開啟資料夾</button>
              <button type="button" class="btn btn-danger-outline btn-sm" data-del-run="${esc(it.run_id)}">刪除</button>
            </div>
          </div>
        `;
      }).join("");
    } catch (e) {
      $("#historyList").innerHTML = `<div class="empty-state">載入歷史紀錄失敗：${esc(e.message)}</div>`;
    }
  }

  // ===================== 事件綁定與初始化 =====================
  document.addEventListener("DOMContentLoaded", () => {
    initEnv();
    bindUploadControls();
    loadHistory();

    $$(".main-tab").forEach((btn) => btn.addEventListener("click", () => switchMainTab(btn.dataset.tab)));
    $("#btnRunCol").addEventListener("click", () => startAudit("column"));
    $("#btnRunBeam").addEventListener("click", () => startAudit("beam"));
    $("#btnRefreshHistory").addEventListener("click", loadHistory);

    $$("#sevPills .pill").forEach((pill) => {
      pill.addEventListener("click", () => {
        $$("#sevPills .pill").forEach((p) => p.classList.remove("active"));
        pill.classList.add("active");
        currentSevFilter = pill.dataset.sev;
        renderResultTable();
      });
    });

    $("#resSearch").addEventListener("input", (e) => {
      currentSearch = e.target.value;
      renderResultTable();
    });

    // 表格點擊開啟柱斷面預覽
    $("#resTableWrap").addEventListener("click", (e) => {
      const target = e.target.closest("[data-open-col]");
      if (target) openColDialog(Number(target.dataset.openCol));
    });

    // 歷史紀錄按鈕委派
    $("#historyList").addEventListener("click", async (e) => {
      const loadBtn = e.target.closest("[data-load-run]");
      if (loadBtn) {
        await loadRunResult(loadBtn.dataset.loadRun);
        return;
      }
      const openBtn = e.target.closest("[data-open-run]");
      if (openBtn) {
        fetch(`/api/runs/${openBtn.dataset.openRun}/open-folder`, { method: "POST" });
        return;
      }
      const delBtn = e.target.closest("[data-del-run]");
      if (delBtn) {
        if (!confirm("確定要刪除此筆歷史核對紀錄與相關暫存檔案嗎？")) return;
        const r = await fetch(`/api/runs/${delBtn.dataset.delRun}`, { method: "DELETE" });
        if (r.ok) {
          if (currentResult && currentResult.run_id === delBtn.dataset.delRun) {
            $("#resultSection").classList.add("hidden");
            currentResult = null;
          }
          loadHistory();
        }
      }
    });

    // 預覽 Dialog 控制
    const dlg = $("#colPreviewDialog");
    $("#btnCloseDlg").addEventListener("click", () => dlg.close());
    $("#btnPrevCol").addEventListener("click", () => openColDialog(dlgColIndex - 1));
    $("#btnNextCol").addEventListener("click", () => openColDialog(dlgColIndex + 1));
    $$(".mini-tab").forEach((b) => {
      b.addEventListener("click", () => {
        dlgShopView = b.dataset.shopview;
        if (currentResult?.columns?.[dlgColIndex]) updateDlgShopImage(currentResult.columns[dlgColIndex]);
      });
    });
    // 點擊 backdrop 輕觸關閉
    dlg.addEventListener("click", (e) => {
      if (e.target === dlg) dlg.close();
    });
    // 鍵盤左右鍵切換相鄰柱
    document.addEventListener("keydown", (e) => {
      if (!dlg.open) return;
      if (e.key === "ArrowLeft") { e.preventDefault(); openColDialog(dlgColIndex - 1); }
      if (e.key === "ArrowRight") { e.preventDefault(); openColDialog(dlgColIndex + 1); }
    });
  });
})();
