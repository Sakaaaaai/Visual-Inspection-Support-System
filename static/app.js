const state = {
  currentIndex: 0,
  total: 0,
  completed: 0,
  dirty: false,
  loading: false,
  currentRow: null,
  displayedImage: null,
  imageVariant: "inf",
  imageCacheKey: 0,
  zoomScale: 1,
  zoomX: 0,
  zoomY: 0,
  zoomDragging: false,
  zoomPointerX: 0,
  zoomPointerY: 0,
  brightness: 100,
  contrast: 100,
  finalizing: false,
};

const el = (id) => document.getElementById(id);

async function api(url, options = {}) {
  const response = await fetch(url, {
    headers: { "Content-Type": "application/json", ...(options.headers || {}) },
    ...options,
  });
  const payload = await response.json().catch(() => ({ ok: false, error: "応答を読み取れませんでした。" }));
  if (!response.ok || payload.ok === false) throw new Error(payload.error || `HTTP ${response.status}`);
  return payload;
}

function showError(target, message) {
  target.textContent = message;
  target.classList.toggle("hidden", !message);
}

function setBusy(busy) {
  state.loading = busy;
  ["browseButton", "openButton", "saveNextButton", "holdButton", "previousButton", "nextButton", "nextIncompleteButton", "nextHoldButton", "bulkConfirmButton", "bulkHoldButton", "finalizeButton"]
    .forEach((id) => { if (el(id)) el(id).disabled = busy; });
}

function isAllCompleted(summary) {
  return Boolean(summary && summary.total > 0 && summary.completed >= summary.total);
}

function updateSummary(payload) {
  state.total = payload.total;
  state.completed = payload.completed;
  el("workbookName").textContent = payload.workbook;
  el("deviceNumber").textContent = payload.deviceNumber;
  el("analysisDate").textContent = payload.analysisDate;
  const pct = payload.total ? Math.floor((payload.completed / payload.total) * 100) : 0;
  el("progressText").textContent = `${payload.completed.toLocaleString()} / ${payload.total.toLocaleString()} 件確認済み (${pct}%)`;
  el("progressBar").style.width = payload.total ? `${payload.completed / payload.total * 100}%` : "0%";
  el("finalizeButton").classList.toggle("hidden", !isAllCompleted(payload));
}

function openFinalizeDialog() {
  const dialog = el("finalizeDialog");
  el("finalizeDialogTitle").textContent = "確定しますか？";
  el("finalizeDialogMessage").textContent = "確認済みの目視結果を集計し、Excel の集計表へ書き込みます（書き込み前にバックアップを作成します）。";
  el("finalizeResult").classList.add("hidden");
  el("finalizeFileList").replaceChildren();
  showError(el("finalizeError"), "");
  el("finalizeCancelButton").classList.remove("hidden");
  el("finalizeCancelButton").disabled = false;
  el("finalizeConfirmButton").classList.remove("hidden");
  el("finalizeConfirmButton").disabled = false;
  el("finalizeConfirmButton").textContent = "確定する";
  el("finalizeCloseButton").classList.add("hidden");
  if (!dialog.open) dialog.showModal();
  el("finalizeConfirmButton").focus();
}

async function runFinalize() {
  if (state.finalizing) return;
  state.finalizing = true;
  el("finalizeConfirmButton").disabled = true;
  el("finalizeCancelButton").disabled = true;
  el("finalizeButton").disabled = true;
  el("finalizeConfirmButton").textContent = "書き込み中…";
  showError(el("finalizeError"), "");
  try {
    const payload = await api("/api/finalize", { method: "POST", body: "{}" });
    updateSummary(payload);
    const files = payload.writtenFiles || [];
    const list = el("finalizeFileList");
    list.replaceChildren();
    files.forEach((name) => {
      const li = document.createElement("li");
      li.textContent = name;
      list.append(li);
    });
    el("finalizeDialogTitle").textContent = "確定しました";
    el("finalizeDialogMessage").textContent = "目視結果を集計し、Excel の集計表へ書き込みました。";
    el("finalizeResult").classList.toggle("hidden", files.length === 0);
    el("finalizeCancelButton").classList.add("hidden");
    el("finalizeConfirmButton").classList.add("hidden");
    el("finalizeCloseButton").classList.remove("hidden");
    el("finalizeCloseButton").focus();

    const statusText = files.length > 0
      ? `確定しました（${files.join("、")}）`
      : "確定しました。";
    el("saveStatus").textContent = statusText;
    el("gridStatus").textContent = statusText;
  } catch (error) {
    showError(el("finalizeError"), error.message);
    el("finalizeConfirmButton").disabled = false;
    el("finalizeCancelButton").disabled = false;
    el("finalizeConfirmButton").textContent = "確定する";
  } finally {
    state.finalizing = false;
    el("finalizeButton").disabled = state.loading;
  }
}

function buildImageUrl(baseUrl, params = {}) {
  const query = new URLSearchParams();
  Object.entries(params).forEach(([key, value]) => {
    if (value !== undefined && value !== null && value !== "") {
      query.set(key, String(value));
    }
  });
  const qs = query.toString();
  return qs ? `${baseUrl}?${qs}` : baseUrl;
}

const STATUS_LABELS = { reviewed: "確認済み", hold: "保留", pending: "未確認" };

function isGridPreviewOpen() {
  return Boolean(
    !el("gridMode").classList.contains("hidden") &&
    gridState.previewRow &&
    !el("gridPreview").classList.contains("hidden")
  );
}

function activeImageExists() {
  if (!el("zoomDialog").open && isGridPreviewOpen()) {
    return Boolean(gridState.previewRow?.imageExists);
  }
  return Boolean(state.displayedImage?.imageExists);
}

function canRowToggleOrg(row, isCurrent = true) {
  return Boolean(row && isCurrent && row.infImageExists && row.orgImageExists);
}

function canToggleOrg() {
  return canRowToggleOrg(state.currentRow, Boolean(state.displayedImage && state.displayedImage.isCurrent));
}

function syncOrgToggleControls({ row, isCurrent = true, variant = "inf", buttons = [], badges = [] }) {
  const hasInf = Boolean(row && row.infImageExists);
  const hasOrg = Boolean(row && row.orgImageExists);
  const showingOrg = isCurrent && ((hasInf && hasOrg && variant === "org") || (!hasInf && hasOrg));

  buttons.forEach((button) => {
    if (!button) return;
    if (!row || !isCurrent) {
      button.disabled = true;
      button.classList.remove("active");
      button.setAttribute("aria-pressed", "false");
      button.textContent = "元画像(枠なし)";
      button.title = "判定対象の画像を表示中のみ切り替えできます";
    } else if (!hasOrg) {
      button.disabled = true;
      button.classList.remove("active");
      button.setAttribute("aria-pressed", "false");
      button.textContent = "元画像なし";
      button.title = "対応する元画像(org)が見つかりません";
    } else if (!hasInf) {
      button.disabled = true;
      button.classList.add("active");
      button.setAttribute("aria-pressed", "true");
      button.textContent = "元画像のみ(枠なし)";
      button.title = "解析画像(inf)がないため元画像を表示しています";
    } else {
      button.disabled = false;
      button.classList.toggle("active", showingOrg);
      button.setAttribute("aria-pressed", showingOrg ? "true" : "false");
      button.innerHTML = showingOrg
        ? '解析画像(枠あり) <kbd>O</kbd>'
        : '元画像(枠なし) <kbd>O</kbd>';
      button.title = showingOrg
        ? "解析画像(枠あり)に切り替え (O)"
        : "元画像(枠なし)に切り替え (O)";
    }
  });

  badges.forEach((badge) => {
    if (badge) badge.classList.toggle("hidden", !showingOrg);
  });
}

function updateOrgToggleUI() {
  syncOrgToggleControls({
    row: state.currentRow,
    isCurrent: Boolean(state.displayedImage && state.displayedImage.isCurrent),
    variant: state.imageVariant,
    buttons: [el("toggleOrgButton"), el("zoomToggleOrgButton")],
    badges: [el("orgVariantBadge"), el("zoomOrgBadge")],
  });
}

function updateGridPreviewOrgUI() {
  syncOrgToggleControls({
    row: gridState.previewRow,
    isCurrent: Boolean(gridState.previewRow),
    variant: gridState.previewVariant,
    buttons: [el("gridPreviewToggleOrgButton")],
    badges: [el("gridPreviewOrgBadge")],
  });
}

function renderRow(row, options = {}) {
  state.currentIndex = row.index;
  state.currentRow = row;
  state.dirty = false;
  if (!options.keepVariant) {
    state.imageVariant = "inf";
    state.imageCacheKey = Date.now();
  }
  const displayPosition = row.reviewPosition ?? (row.index + 1);
  el("positionBadge").textContent = `${displayPosition.toLocaleString()} / ${state.total.toLocaleString()}`;
  el("reviewBadge").textContent = STATUS_LABELS[row.status] || "未確認";
  el("reviewBadge").className = `badge status ${row.status || "pending"}`;
  el("fileName").textContent = row.filename;
  el("imagePath").textContent = row.imagePath || row.pathError || "画像パスを生成できません";
  el("predictedAnimal").textContent = row.predictedAnimal || "（空欄）";
  el("predictedCount").textContent = row.predictedCount ?? "（空欄）";
  el("deviceValue").textContent = row.device || "（空欄）";
  el("animalSelect").value = row.selectedAnimal;
  el("countInput").value = row.manualCount ?? "";
  updateCountState();
  showError(el("saveError"), "");
  if (!options.keepStatus) el("saveStatus").textContent = "";

  renderContextImages(row);
  showCurrentImage({ preserveZoom: Boolean(options.keepVariant) });
}

function showDisplayedImage(item, options = {}) {
  state.displayedImage = item;
  const image = el("animalImage");
  const imageError = el("imageError");
  const source = buildImageUrl(item.sourceUrl, {
    variant: item.variant || "",
    v: state.imageCacheKey || Date.now(),
  });
  image.classList.toggle("hidden", !item.imageExists);
  imageError.classList.toggle("hidden", item.imageExists);
  el("referenceBadge").classList.toggle("hidden", item.isCurrent);
  el("returnCurrentButton").classList.toggle("hidden", item.isCurrent);
  el("zoomFileName").textContent = item.filename;
  if (item.isCurrent) {
    el("imagePath").textContent = item.imagePath || item.error || "画像パスを生成できません";
  }
  if (item.imageExists) {
    image.src = source;
    el("zoomImage").src = source;
  } else {
    image.removeAttribute("src");
    el("zoomImage").removeAttribute("src");
    el("imageErrorText").textContent = item.error || item.imagePath;
  }
  document.querySelectorAll(".context-thumb").forEach((button) => {
    button.classList.toggle("active", button.dataset.displayId === item.displayId);
  });
  updateOrgToggleUI();
  if (!options.preserveZoom) {
    resetZoom();
  }
}

function renderContextImages(row) {
  const panel = el("contextPanel");
  const container = el("contextImages");
  const items = row.contextImages || [];
  container.replaceChildren();
  panel.classList.toggle("hidden", items.length <= 1);
  if (items.length <= 1) return;

  items.forEach((item) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = `context-thumb${item.isCurrent ? " active" : ""}`;
    button.dataset.displayId = item.isCurrent ? "current" : `context-${item.contextPosition}`;
    button.title = item.filename;

    const image = document.createElement("img");
    image.alt = `${item.capturedAt} フレーム ${item.frame}`;
    const sourceUrl = `/api/context-image/${row.index}/${item.contextPosition}`;
    if (item.imageExists) image.src = sourceUrl;
    const label = document.createElement("span");
    label.textContent = item.filename;
    const frame = document.createElement("small");
    const status = item.detected ? "" : "未検出 ";
    frame.textContent = item.isCurrent ? `対象 ${item.capturedAt}` : `${status}${item.capturedAt}`;
    button.append(image, label, frame);
    button.addEventListener("click", () => {
      if (item.isCurrent) {
        showCurrentImage();
      } else {
        showDisplayedImage({
          ...item,
          displayId: `context-${item.contextPosition}`,
          sourceUrl,
        });
      }
    });
    container.append(button);
  });
}

function showCurrentImage(options = {}) {
  const row = state.currentRow;
  if (!row) return;
  const useOrg = state.imageVariant === "org" && row.orgImageExists && row.infImageExists;
  showDisplayedImage({
    displayId: "current",
    sourceUrl: `/api/image/${row.index}`,
    variant: useOrg ? "org" : "",
    filename: row.filename,
    imagePath: useOrg ? row.orgImagePath : row.imagePath,
    imageExists: useOrg ? row.orgImageExists : row.imageExists,
    isCurrent: true,
    error: row.pathError,
  }, options);
}

function toggleOrgImage() {
  if (!el("zoomDialog").open && isGridPreviewOpen()) {
    if (!canRowToggleOrg(gridState.previewRow, true)) return;
    gridState.previewVariant = gridState.previewVariant === "org" ? "inf" : "org";
    renderGridPreview(gridState.previewRow, { preserveZoom: true, keepVariant: true });
    return;
  }
  if (!canToggleOrg()) return;
  state.imageVariant = state.imageVariant === "org" ? "inf" : "org";
  showCurrentImage({ preserveZoom: true });
}

function applyImageFilter() {
  const { brightness, contrast } = state;
  const isDefault = brightness === 100 && contrast === 100;
  const filterValue = isDefault ? "" : `brightness(${brightness}%) contrast(${contrast}%)`;
  [el("animalImage"), el("zoomImage"), el("gridPreviewImage")].forEach((img) => {
    if (img) img.style.filter = filterValue;
  });

  document.querySelectorAll('[data-filter-control="brightness"]').forEach((input) => {
    input.value = String(brightness);
  });
  document.querySelectorAll('[data-filter-control="contrast"]').forEach((input) => {
    input.value = String(contrast);
  });
  document.querySelectorAll('[data-filter-value="brightness"]').forEach((span) => {
    span.textContent = `${brightness}%`;
  });
  document.querySelectorAll('[data-filter-value="contrast"]').forEach((span) => {
    span.textContent = `${contrast}%`;
  });
  document.querySelectorAll("[data-filter-reset]").forEach((button) => {
    button.disabled = isDefault;
  });
}

function setImageFilter(key, value) {
  const [min, max] = key === "brightness" ? [50, 300] : [50, 200];
  state[key] = Math.max(min, Math.min(max, Math.round(value)));
  applyImageFilter();
}

function resetImageFilter() {
  state.brightness = 100;
  state.contrast = 100;
  applyImageFilter();
}

function applyZoom() {
  const transform = `translate(${state.zoomX}px, ${state.zoomY}px) scale(${state.zoomScale})`;
  const zoomText = `${Math.round(state.zoomScale * 100)}%`;
  [el("animalImage"), el("zoomImage"), el("gridPreviewImage")].forEach((img) => {
    if (img) img.style.transform = transform;
  });
  [el("zoomValue"), el("stageZoomValue"), el("gridPreviewZoomValue")].forEach((node) => {
    if (node) node.textContent = zoomText;
  });
  [el("stageZoomValue"), el("gridPreviewZoomValue")].forEach((node) => {
    if (node) node.classList.toggle("active", state.zoomScale > 1);
  });
  [el("imageStage"), el("gridPreviewStage")].forEach((stage) => {
    if (stage) stage.classList.toggle("zoomed", state.zoomScale > 1);
  });
}

function resetZoom() {
  state.zoomScale = 1;
  state.zoomX = 0;
  state.zoomY = 0;
  applyZoom();
}

function changeZoom(amount) {
  state.zoomScale = Math.max(1, Math.min(6, state.zoomScale + amount));
  if (state.zoomScale === 1) {
    state.zoomX = 0;
    state.zoomY = 0;
  }
  applyZoom();
}

function bindZoomViewport(viewport, { toggleOnDblClick = false, canZoom = () => Boolean(state.displayedImage?.imageExists) } = {}) {
  viewport.addEventListener("wheel", (event) => {
    if (!canZoom()) return;
    event.preventDefault();
    changeZoom(event.deltaY < 0 ? 0.5 : -0.5);
  }, { passive: false });

  viewport.addEventListener("dblclick", () => {
    if (!canZoom()) return;
    if (toggleOnDblClick && state.zoomScale === 1) changeZoom(1);
    else resetZoom();
  });

  viewport.addEventListener("pointerdown", (event) => {
    if (event.button !== 0 || state.zoomScale === 1 || !canZoom()) return;
    state.zoomDragging = true;
    state.zoomPointerX = event.clientX;
    state.zoomPointerY = event.clientY;
    viewport.classList.add("dragging");
    viewport.setPointerCapture(event.pointerId);
  });

  viewport.addEventListener("pointermove", (event) => {
    if (!state.zoomDragging) return;
    state.zoomX += event.clientX - state.zoomPointerX;
    state.zoomY += event.clientY - state.zoomPointerY;
    state.zoomPointerX = event.clientX;
    state.zoomPointerY = event.clientY;
    applyZoom();
  });

  function stopZoomDrag() {
    if (!state.zoomDragging) return;
    state.zoomDragging = false;
    viewport.classList.remove("dragging");
  }

  viewport.addEventListener("pointerup", stopZoomDrag);
  viewport.addEventListener("pointercancel", stopZoomDrag);
  viewport.addEventListener("lostpointercapture", stopZoomDrag);
}

function isInputFocused(target) {
  return Boolean(
    target && (["INPUT", "SELECT", "TEXTAREA"].includes(target.tagName) || target.isContentEditable)
  );
}

function isTextInputFocused(target) {
  if (!target) return false;
  if (target.isContentEditable || target.tagName === "TEXTAREA") return true;
  if (target.tagName !== "INPUT") return false;
  const type = (target.type || "text").toLowerCase();
  return !["number", "range", "checkbox", "radio", "button", "submit", "reset"].includes(type);
}

function selectAnimalOption(animal) {
  const select = el("animalSelect");
  if (!Array.from(select.options).some((opt) => opt.value === animal)) return false;
  select.value = animal;
  select.dispatchEvent(new Event("change", { bubbles: true }));
  return true;
}

function updateCountState() {
  const absent = el("animalSelect").value === "いない";
  el("countInput").disabled = absent;
  if (absent) el("countInput").value = "";
  el("countHint").textContent = absent
    ? "「いない」のため、目視による数は空欄で保存されます。"
    : "0以上の整数を入力してください。";
}

async function chooseFolder() {
  setBusy(true);
  showError(el("setupError"), "");
  try {
    const payload = await api("/api/choose-folder", { method: "POST", body: "{}" });
    if (payload.path) el("folderPath").value = payload.path;
  } catch (error) {
    showError(el("setupError"), error.message);
  } finally {
    setBusy(false);
  }
}

async function openFolder() {
  const path = el("folderPath").value.trim();
  if (!path) return showError(el("setupError"), "解析結果フォルダを指定してください。");
  setBusy(true);
  showError(el("setupError"), "");
  try {
    const payload = await api("/api/open", { method: "POST", body: JSON.stringify({ path }) });
    const select = el("animalSelect");
    select.innerHTML = "";
    payload.animals.forEach((animal) => select.add(new Option(animal, animal)));
    const bulkSelect = el("bulkAnimalSelect");
    bulkSelect.innerHTML = '<option value="">(AI予測のまま)</option>';
    payload.animals.forEach((animal) => bulkSelect.add(new Option(animal, animal)));
    updateSummary(payload);
    gridState.currentAnimal = null;
    gridState.currentPage = 0;
    gridState.checkedIndices.clear();
    closeGridPreview();
    updateBulkButtonLabel();
    switchMode("single");
    renderRow(payload.row);
    el("setupPanel").classList.add("hidden");
    el("reviewPanel").classList.remove("hidden");
    el("progressBlock").classList.remove("hidden");
  } catch (error) {
    showError(el("setupError"), error.message);
  } finally {
    setBusy(false);
  }
}

async function loadRow(index) {
  if (state.loading || state.total === 0 || index === null || index === undefined || index < 0) return;
  setBusy(true);
  try {
    const payload = await api(`/api/row/${index}`);
    updateSummary(payload);
    renderRow(payload.row);
  } catch (error) {
    showError(el("saveError"), error.message);
  } finally {
    setBusy(false);
  }
}

async function saveCurrent(advance = false) {
  if (state.loading || state.total === 0) return false;
  const wasComplete = isAllCompleted(state);
  setBusy(true);
  showError(el("saveError"), "");
  el("saveStatus").textContent = "保存中…";
  try {
    const payload = await api("/api/save", {
      method: "POST",
      body: JSON.stringify({
        index: state.currentIndex,
        animal: el("animalSelect").value,
        count: el("countInput").value,
      }),
    });
    state.dirty = false;
    updateSummary(payload);
    el("saveStatus").textContent = "Excelへ保存しました。";
    const nextIndex = payload.row?.nextIndex;
    if (advance && nextIndex !== null && nextIndex !== undefined) {
      setBusy(false);
      await loadRow(nextIndex);
    } else {
      renderRow(payload.row, { keepStatus: true, keepVariant: true });
    }
    if (!wasComplete && isAllCompleted(payload)) {
      openFinalizeDialog();
    }
    return true;
  } catch (error) {
    el("saveStatus").textContent = "";
    showError(el("saveError"), error.message);
    return false;
  } finally {
    setBusy(false);
  }
}

async function moveTo(index) {
  if (index === null || index === undefined) return;
  if (state.dirty) {
    const saved = await saveCurrent(false);
    if (!saved) return;
  }
  await loadRow(index);
}

async function moveRelative(step) {
  const targetIndex = step < 0 ? state.currentRow?.prevIndex : state.currentRow?.nextIndex;
  if (targetIndex === null || targetIndex === undefined) return;
  await moveTo(targetIndex);
}

async function nextIncomplete() {
  if (state.dirty) {
    const saved = await saveCurrent(false);
    if (!saved) return;
  }
  setBusy(true);
  try {
    const payload = await api(`/api/next-unreviewed/${state.currentIndex}`);
    updateSummary(payload);
    if (payload.index === null) {
      el("saveStatus").textContent = "すべて確認済みです。";
    } else {
      setBusy(false);
      await loadRow(payload.index);
    }
  } catch (error) {
    showError(el("saveError"), error.message);
  } finally {
    setBusy(false);
  }
}

async function holdCurrent(advance = false) {
  if (state.loading || state.total === 0) return false;
  setBusy(true);
  showError(el("saveError"), "");
  el("saveStatus").textContent = "保存中…";
  try {
    const payload = await api("/api/hold", {
      method: "POST",
      body: JSON.stringify({
        indices: [state.currentIndex]
      }),
    });
    state.dirty = false;
    updateSummary(payload);
    el("saveStatus").textContent = "保留として保存しました。";
    const nextIndex = state.currentRow?.nextIndex;
    if (advance && nextIndex !== null && nextIndex !== undefined) {
      setBusy(false);
      await loadRow(nextIndex);
    } else {
      setBusy(false);
      await loadRow(state.currentIndex);
    }
    return true;
  } catch (error) {
    el("saveStatus").textContent = "";
    showError(el("saveError"), error.message);
    return false;
  } finally {
    setBusy(false);
  }
}

async function nextHold() {
  if (state.dirty) {
    const saved = await saveCurrent(false);
    if (!saved) return;
  }
  setBusy(true);
  try {
    const payload = await api(`/api/next-hold/${state.currentIndex}`);
    updateSummary(payload);
    if (payload.index === null) {
      el("saveStatus").textContent = "保留の画像はありません。";
    } else {
      setBusy(false);
      await loadRow(payload.index);
    }
  } catch (error) {
    showError(el("saveError"), error.message);
  } finally {
    setBusy(false);
  }
}

el("browseButton").addEventListener("click", chooseFolder);
el("openButton").addEventListener("click", openFolder);
el("folderPath").addEventListener("keydown", (event) => { if (event.key === "Enter") openFolder(); });
el("changeFolderButton").addEventListener("click", () => {
  if (state.dirty && !confirm("未保存の入力があります。フォルダ選択へ戻りますか？")) return;
  el("reviewPanel").classList.add("hidden");
  el("progressBlock").classList.add("hidden");
  el("finalizeButton").classList.add("hidden");
  el("setupPanel").classList.remove("hidden");
});
el("finalizeButton").addEventListener("click", openFinalizeDialog);
el("finalizeCancelButton").addEventListener("click", () => el("finalizeDialog").close());
el("finalizeCloseButton").addEventListener("click", () => el("finalizeDialog").close());
el("finalizeConfirmButton").addEventListener("click", runFinalize);
el("finalizeDialog").addEventListener("cancel", (event) => {
  if (state.finalizing) event.preventDefault();
});
el("animalSelect").addEventListener("change", () => { state.dirty = true; updateCountState(); });
el("countInput").addEventListener("input", () => { state.dirty = true; });

function updateBulkCountState() {
  const absent = el("bulkAnimalSelect").value === "いない";
  el("bulkCountInput").disabled = absent;
  if (absent) el("bulkCountInput").value = "";
  el("bulkCountHint").textContent = absent
    ? "「いない」のため、目視による数は空欄で保存されます。"
    : "空欄の場合はAI予測の数が保存されます。";
}
el("bulkAnimalSelect").addEventListener("change", updateBulkCountState);

el("saveNextButton").addEventListener("click", () => saveCurrent(true));
el("holdButton").addEventListener("click", () => holdCurrent(true));
el("previousButton").addEventListener("click", () => moveRelative(-1));
el("nextButton").addEventListener("click", () => moveRelative(1));
el("nextIncompleteButton").addEventListener("click", nextIncomplete);
el("nextHoldButton").addEventListener("click", nextHold);
el("returnCurrentButton").addEventListener("click", () => showCurrentImage());
el("toggleOrgButton").addEventListener("click", toggleOrgImage);
el("zoomToggleOrgButton").addEventListener("click", toggleOrgImage);
el("gridPreviewToggleOrgButton").addEventListener("click", toggleOrgImage);
el("zoomButton").addEventListener("click", () => {
  if (!el("zoomImage").src) return;
  resetZoom();
  el("zoomDialog").showModal();
});
el("closeZoomButton").addEventListener("click", () => el("zoomDialog").close());
el("zoomDialog").addEventListener("close", () => {
  state.zoomDragging = false;
  el("zoomViewport").classList.remove("dragging");
  el("imageStage").classList.remove("dragging");
  el("gridPreviewStage").classList.remove("dragging");
  resetZoom();
});
el("zoomInButton").addEventListener("click", () => changeZoom(0.5));
el("zoomOutButton").addEventListener("click", () => changeZoom(-0.5));
el("zoomResetButton").addEventListener("click", resetZoom);
bindZoomViewport(el("imageStage"));
bindZoomViewport(el("zoomViewport"), { toggleOnDblClick: true });
bindZoomViewport(el("gridPreviewStage"), {
  canZoom: () => Boolean(gridState.previewRow?.imageExists),
});

document.querySelectorAll("[data-filter-control]").forEach((input) => {
  input.addEventListener("input", () => {
    setImageFilter(input.dataset.filterControl, Number(input.value));
  });
});
document.querySelectorAll("[data-filter-reset]").forEach((button) => {
  button.addEventListener("click", resetImageFilter);
});
applyImageFilter();

document.addEventListener("keydown", (event) => {
  if (el("finalizeDialog").open) return;
  if (el("reviewPanel").classList.contains("hidden") || state.loading) return;
  const inputFocused = isInputFocused(event.target);
  const textInputFocused = isTextInputFocused(event.target);
  const singleVisible = !el("singleMode").classList.contains("hidden");
  const previewVisible = isGridPreviewOpen();
  const zoomOpen = el("zoomDialog").open;
  if (event.ctrlKey && event.key.toLowerCase() === "s") {
    event.preventDefault();
    saveCurrent(false);
  } else if (event.key === "Enter" && event.target.tagName !== "BUTTON") {
    event.preventDefault();
    saveCurrent(true);
  } else if (
    singleVisible &&
    !textInputFocused &&
    !event.ctrlKey && !event.altKey && !event.metaKey && !event.isComposing &&
    (event.key === "/" || event.key === "?" || event.key.toLowerCase() === "x")
  ) {
    event.preventDefault();
    if (!event.repeat) {
      selectAnimalOption(event.key.toLowerCase() === "x" ? "いない" : "?");
    }
  } else if (event.key === "ArrowLeft" && !inputFocused) {
    if (!el("gridMode").classList.contains("hidden") && gridState.currentAnimal) {
      if (gridState.currentPage > 0) loadGrid(gridState.currentAnimal, gridState.currentPage - 1);
    } else {
      moveRelative(-1);
    }
  } else if (event.key === "ArrowRight" && !inputFocused) {
    if (!el("gridMode").classList.contains("hidden") && gridState.currentAnimal) {
      if (gridState.currentPage < gridState.totalPages - 1) loadGrid(gridState.currentAnimal, gridState.currentPage + 1);
    } else {
      moveRelative(1);
    }
  } else if (event.key === "Escape" && zoomOpen) {
    el("zoomDialog").close();
  } else if (event.key === "Escape" && !el("gridMode").classList.contains("hidden")) {
    gridState.checkedIndices.clear();
    document.querySelectorAll(".grid-card").forEach(c => c.classList.remove("checked"));
    updateBulkButtonLabel();
  } else if (!inputFocused && !event.ctrlKey && !event.altKey && !event.metaKey && !event.isComposing && (zoomOpen || singleVisible || previewVisible)) {
    if (event.key === "+" || event.key === "=") {
      if (activeImageExists()) {
        event.preventDefault();
        changeZoom(0.5);
      }
    } else if (event.key === "-") {
      if (activeImageExists()) {
        event.preventDefault();
        changeZoom(-0.5);
      }
    } else if (event.key === "0") {
      if (activeImageExists()) {
        event.preventDefault();
        resetZoom();
      }
    } else if (event.key === "[") {
      event.preventDefault();
      setImageFilter("brightness", state.brightness - 20);
    } else if (event.key === "]") {
      event.preventDefault();
      setImageFilter("brightness", state.brightness + 20);
    } else if (!event.repeat && event.key.toLowerCase() === "o") {
      event.preventDefault();
      toggleOrgImage();
    }
  }
});

window.addEventListener("beforeunload", (event) => {
  if (state.dirty) {
    event.preventDefault();
    event.returnValue = "";
  }
});

/* ── Grid View Logic ── */

const ANIMAL_SIDEBAR_COLLAPSED_KEY = "animalAssistant.animalSidebarCollapsed";

const gridState = {
  currentAnimal: null,
  currentPage: 0,
  totalPages: 0,
  checkedIndices: new Set(),
  gridRows: [],
  loading: false,
  previewRow: null,
  previewVariant: "inf",
  previewCacheKey: 0,
  sidebarCollapsed: false,
};

function readAnimalSidebarCollapsed() {
  try {
    return window.localStorage.getItem(ANIMAL_SIDEBAR_COLLAPSED_KEY) === "1";
  } catch {
    return false;
  }
}

function setAnimalSidebarCollapsed(collapsed, { persist = true } = {}) {
  const isCollapsed = Boolean(collapsed);
  gridState.sidebarCollapsed = isCollapsed;
  el("gridMode").classList.toggle("sidebar-collapsed", isCollapsed);
  const button = el("toggleAnimalSidebarButton");
  if (button) {
    button.setAttribute("aria-expanded", isCollapsed ? "false" : "true");
    const label = isCollapsed ? "動物バーを開く" : "動物バーを閉じる";
    button.setAttribute("aria-label", label);
    button.title = label;
    if (isCollapsed) {
      button.innerHTML = '<span aria-hidden="true">▶</span><span class="animal-sidebar-toggle-label">動物</span>';
    } else {
      button.textContent = "◀";
    }
  }
  if (persist) {
    try {
      window.localStorage.setItem(ANIMAL_SIDEBAR_COLLAPSED_KEY, isCollapsed ? "1" : "0");
    } catch {
      // Ignore storage errors
    }
  }
}

el("toggleAnimalSidebarButton").addEventListener("click", () => {
  setAnimalSidebarCollapsed(!gridState.sidebarCollapsed);
});
setAnimalSidebarCollapsed(readAnimalSidebarCollapsed(), { persist: false });

function switchMode(mode) {
  const isSingle = mode === "single";
  el("tabSingle").classList.toggle("active", isSingle);
  el("tabGrid").classList.toggle("active", !isSingle);
  el("singleMode").classList.toggle("hidden", !isSingle);
  el("gridMode").classList.toggle("hidden", isSingle);
  resetZoom();
  if (!isSingle) {
    loadAnimalSidebar();
  }
}

el("tabSingle").addEventListener("click", () => switchMode("single"));
el("tabGrid").addEventListener("click", () => switchMode("grid"));

async function loadAnimalSidebar() {
  try {
    const payload = await api("/api/animals");
    updateSummary(payload);
    renderAnimalSidebar(payload.gridAnimals);
    if (payload.gridAnimals.length === 0) {
      gridState.currentAnimal = null;
      gridState.gridRows = [];
      el("imageGrid").replaceChildren();
      el("gridPagination").replaceChildren();
      el("gridInfo").textContent = "";
      closeGridPreview();
      return;
    }
    const exists = payload.gridAnimals.some((item) => item.name === gridState.currentAnimal);
    if (!gridState.currentAnimal || !exists) {
      gridState.currentAnimal = payload.gridAnimals[0].name;
      gridState.currentPage = 0;
    }
    highlightSidebarItem(gridState.currentAnimal);
    await loadGrid(gridState.currentAnimal, gridState.currentPage);
  } catch (error) {
    showError(el("gridError"), error.message);
  }
}

function renderAnimalSidebar(animals) {
  const sidebar = el("animalSidebarList");
  sidebar.replaceChildren();
  animals.forEach((animal) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "animal-sidebar-item";
    button.dataset.animal = animal.name;

    const nameSpan = document.createElement("span");
    nameSpan.textContent = animal.name;

    const countSpan = document.createElement("span");
    countSpan.className = "animal-count";
    countSpan.innerHTML = `<span class="done">${animal.reviewed}</span>/${animal.total}`;

    button.append(nameSpan, countSpan);
    button.addEventListener("click", () => {
      gridState.currentAnimal = animal.name;
      gridState.currentPage = 0;
      gridState.checkedIndices.clear();
      highlightSidebarItem(animal.name);
      loadGrid(animal.name, 0);
    });
    sidebar.append(button);
  });
}

function highlightSidebarItem(animalName) {
  document.querySelectorAll(".animal-sidebar-item").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.animal === animalName);
  });
}

el("gridRows").addEventListener("change", () => {
  el("imageGrid").style.setProperty('--grid-rows', el("gridRows").value);
  if (gridState.currentAnimal) loadGrid(gridState.currentAnimal, 0);
});
el("gridCols").addEventListener("change", () => {
  el("imageGrid").style.setProperty('--grid-cols', el("gridCols").value);
  if (gridState.currentAnimal) loadGrid(gridState.currentAnimal, 0);
});
el("backToGridButton").addEventListener("click", () => {
  switchMode("grid");
  el("backToGridButton").classList.add("hidden");
});

function highlightPreviewCard(index) {
  document.querySelectorAll(".grid-card").forEach((card) => {
    card.classList.toggle("previewing", index !== null && parseInt(card.dataset.index) === index);
  });
}

function renderGridPreview(row, options = {}) {
  if (!row) {
    closeGridPreview();
    return;
  }
  gridState.previewRow = row;
  if (!options.keepVariant) {
    gridState.previewVariant = "inf";
    gridState.previewCacheKey = Date.now();
  }
  const useOrg = gridState.previewVariant === "org" && row.orgImageExists && row.infImageExists;
  const imageExists = useOrg ? row.orgImageExists : row.imageExists;
  const source = buildImageUrl(`/api/image/${row.index}`, {
    variant: useOrg ? "org" : "",
    v: gridState.previewCacheKey || Date.now(),
  });

  el("gridPreviewFileName").textContent = row.filename;
  el("gridPreviewFileName").title = useOrg ? (row.orgImagePath || row.filename) : (row.imagePath || row.filename);
  el("gridPreviewStatusBadge").textContent = STATUS_LABELS[row.status] || "未確認";
  el("gridPreviewStatusBadge").className = `badge status ${row.status || "pending"}`;

  const img = el("gridPreviewImage");
  const err = el("gridPreviewError");
  img.classList.toggle("hidden", !imageExists);
  err.classList.toggle("hidden", imageExists);
  if (imageExists) {
    img.src = source;
  } else {
    img.removeAttribute("src");
    el("gridPreviewErrorText").textContent = row.pathError || row.imagePath || "画像が見つかりません";
  }

  el("gridPreview").classList.remove("hidden");
  el("gridMode").querySelector(".grid-main").classList.add("has-preview");
  updateGridPreviewOrgUI();
  highlightPreviewCard(row.index);
  if (!options.preserveZoom) {
    resetZoom();
  }
}

function closeGridPreview() {
  gridState.previewRow = null;
  gridState.previewVariant = "inf";
  el("gridPreview").classList.add("hidden");
  const gridMain = el("gridMode").querySelector(".grid-main");
  if (gridMain) gridMain.classList.remove("has-preview");
  el("gridPreviewImage").removeAttribute("src");
  highlightPreviewCard(null);
  updateGridPreviewOrgUI();
  resetZoom();
}

async function loadGrid(animalName, page) {
  if (gridState.loading) return;
  gridState.loading = true;
  showError(el("gridError"), "");
  try {
    const perPage = parseInt(el("gridRows").value) * parseInt(el("gridCols").value);
    const payload = await api(`/api/grid/${encodeURIComponent(animalName)}?page=${page}&per_page=${perPage}`);
    updateSummary(payload);
    gridState.currentAnimal = payload.animal;
    gridState.currentPage = payload.page;
    gridState.totalPages = payload.totalPages;
    gridState.gridRows = payload.rows;
    gridState.checkedIndices.clear();
    updateBulkButtonLabel();

    el("gridInfo").textContent = `${payload.animal} の画像（${payload.totalImages}枚）`;
    renderImageGrid(payload.rows);
    renderPagination(payload.page, payload.totalPages);

    const activePreview = gridState.previewRow
      ? payload.rows.find((row) => row.index === gridState.previewRow.index)
      : null;
    if (activePreview) {
      renderGridPreview(activePreview, { preserveZoom: true, keepVariant: true });
    } else if (payload.rows.length > 0) {
      renderGridPreview(payload.rows[0]);
    } else {
      closeGridPreview();
    }
  } catch (error) {
    showError(el("gridError"), error.message);
  } finally {
    gridState.loading = false;
  }
}

function renderImageGrid(rows) {
  const container = el("imageGrid");
  container.replaceChildren();

  rows.forEach((row) => {
    const card = document.createElement("div");
    const isReviewed = row.status === "reviewed";
    const isHold = row.status === "hold";
    card.className = `grid-card${isReviewed ? " already-reviewed" : ""}${isHold ? " on-hold" : ""}`;
    card.dataset.index = row.index;

    // Image
    if (row.imageExists) {
      const img = document.createElement("img");
      img.className = "grid-card-image";
      img.alt = row.filename;
      img.src = `/api/image/${row.index}`;
      img.loading = "lazy";
      card.append(img);
    } else {
      const placeholder = document.createElement("div");
      placeholder.className = "grid-card-noimage";
      placeholder.textContent = "画像なし";
      card.append(placeholder);
    }

    // Checkbox (top-left): toggle selection only
    const checkbox = document.createElement("div");
    checkbox.className = "grid-card-checkbox";
    checkbox.innerHTML = '<svg viewBox="0 0 24 24"><polyline points="20 6 9 17 4 12"></polyline></svg>';
    checkbox.addEventListener("click", (e) => {
      e.stopPropagation();
      toggleCardCheck(card, row.index);
    });
    checkbox.addEventListener("dblclick", (e) => {
      e.stopPropagation();
    });
    card.append(checkbox);

    // Badge
    if (isReviewed) {
      const badge = document.createElement("span");
      badge.className = "grid-card-badge reviewed-badge";
      badge.textContent = "確認済み";
      card.append(badge);
    } else if (isHold) {
      const badge = document.createElement("span");
      badge.className = "grid-card-badge hold-badge";
      badge.textContent = "保留";
      card.append(badge);
    }

    // Info bar
    const info = document.createElement("div");
    info.className = "grid-card-info";
    const animalSpan = document.createElement("span");
    animalSpan.className = "grid-card-animal";
    animalSpan.textContent = row.predictedAnimal || "（空欄）";
    animalSpan.title = row.predictedAnimal || "（空欄）";
    const countSpan = document.createElement("span");
    countSpan.className = "grid-card-count";
    countSpan.textContent = `数: ${row.predictedCount ?? "?"}`;
    info.append(animalSpan, countSpan);
    card.append(info);

    // Single click on card body = preview image
    card.addEventListener("click", (e) => {
      if (gridState.isDragging) return; // Ignore clicks if dragging
      if (e.detail >= 2) return; // Ignore double-click
      renderGridPreview(row);
    });

    // Double click = zoom
    card.addEventListener("dblclick", () => {
      switchMode("single");
      el("backToGridButton").classList.remove("hidden");
      moveTo(row.index);
    });

    container.append(card);
  });
}

function toggleCardCheck(card, index) {
  if (gridState.checkedIndices.has(index)) {
    gridState.checkedIndices.delete(index);
    card.classList.remove("checked");
  } else {
    gridState.checkedIndices.add(index);
    card.classList.add("checked");
  }
  updateBulkButtonLabel();
}

function updateBulkButtonLabel() {
  const count = gridState.checkedIndices.size;
  el("bulkConfirmButton").textContent = count > 0
    ? `チェック済みを一括保存（${count}件）`
    : "チェック済みを一括保存";
}

function renderPagination(currentPage, totalPages) {
  const container = el("gridPagination");
  container.replaceChildren();
  if (totalPages <= 1) return;

  const prevBtn = document.createElement("button");
  prevBtn.type = "button";
  prevBtn.className = "page-btn";
  prevBtn.textContent = "← 前";
  prevBtn.disabled = currentPage === 0;
  prevBtn.addEventListener("click", () => loadGrid(gridState.currentAnimal, currentPage - 1));
  container.append(prevBtn);

  const infoSpan = document.createElement("span");
  infoSpan.className = "page-info";
  infoSpan.textContent = `${currentPage + 1} / ${totalPages}`;
  container.append(infoSpan);

  const nextBtn = document.createElement("button");
  nextBtn.type = "button";
  nextBtn.className = "page-btn";
  nextBtn.textContent = "次 →";
  nextBtn.disabled = currentPage >= totalPages - 1;
  nextBtn.addEventListener("click", () => loadGrid(gridState.currentAnimal, currentPage + 1));
  container.append(nextBtn);
}

// Select all / Deselect all
el("selectAllButton").addEventListener("click", () => {
  document.querySelectorAll(".grid-card").forEach((card) => {
    const index = parseInt(card.dataset.index);
    if (!gridState.checkedIndices.has(index)) {
      gridState.checkedIndices.add(index);
      card.classList.add("checked");
    }
  });
  updateBulkButtonLabel();
});

el("deselectAllButton").addEventListener("click", () => {
  gridState.checkedIndices.clear();
  document.querySelectorAll(".grid-card").forEach((card) => {
    card.classList.remove("checked");
  });
  updateBulkButtonLabel();
});

// Bulk confirm
el("bulkConfirmButton").addEventListener("click", async () => {
  if (gridState.checkedIndices.size === 0) {
    showError(el("gridError"), "確認する画像を選択してください。");
    return;
  }
  showError(el("gridError"), "");
  el("gridStatus").textContent = "保存中…";

  const bodyData = { indices: [...gridState.checkedIndices] };
  const bulkAnimal = el("bulkAnimalSelect").value;
  const bulkCount = el("bulkCountInput").value;
  
  if (bulkAnimal !== "") {
    bodyData.animal = bulkAnimal;
    bodyData.count = bulkCount;
  }

  const wasComplete = isAllCompleted(state);
  try {
    const payload = await api("/api/confirm", {
      method: "POST",
      body: JSON.stringify(bodyData),
    });
    updateSummary(payload);
    el("gridStatus").textContent = `${payload.confirmed}件をExcelへ保存しました。`;
    gridState.checkedIndices.clear();
    await loadAnimalSidebar();
    if (!wasComplete && isAllCompleted(payload)) {
      openFinalizeDialog();
    }
  } catch (error) {
    el("gridStatus").textContent = "";
    showError(el("gridError"), error.message);
  }
});

el("bulkHoldButton").addEventListener("click", async () => {
  if (gridState.checkedIndices.size === 0) {
    showError(el("gridError"), "保留にする画像を選択してください。");
    return;
  }
  showError(el("gridError"), "");
  el("gridStatus").textContent = "保存中…";

  try {
    const payload = await api("/api/hold", {
      method: "POST",
      body: JSON.stringify({ indices: [...gridState.checkedIndices] }),
    });
    updateSummary(payload);
    el("gridStatus").textContent = `${payload.confirmed}件を保留にしました。`;
    gridState.checkedIndices.clear();
    await loadAnimalSidebar();
  } catch (error) {
    el("gridStatus").textContent = "";
    showError(el("gridError"), error.message);
  }
});

// Drag to select
gridState.selectionBox = null;
gridState.dragStartX = 0;
gridState.dragStartY = 0;
gridState.isSelecting = false;
gridState.isDragging = false;
gridState.initialCheckedState = new Map();

el("imageGrid").addEventListener("pointerdown", (e) => {
  if (e.target.closest(".grid-card-checkbox") || e.button !== 0) return;

  gridState.isSelecting = true;
  gridState.isDragging = false;
  gridState.dragStartX = e.pageX;
  gridState.dragStartY = e.pageY;
  
  gridState.initialCheckedState.clear();
  document.querySelectorAll(".grid-card").forEach(card => {
    gridState.initialCheckedState.set(parseInt(card.dataset.index), gridState.checkedIndices.has(parseInt(card.dataset.index)));
  });
  
  if (!gridState.selectionBox) {
    gridState.selectionBox = document.createElement("div");
    gridState.selectionBox.className = "selection-box";
    document.body.appendChild(gridState.selectionBox);
  }
  
  gridState.selectionBox.style.left = `${gridState.dragStartX}px`;
  gridState.selectionBox.style.top = `${gridState.dragStartY}px`;
  gridState.selectionBox.style.width = "0px";
  gridState.selectionBox.style.height = "0px";
  gridState.selectionBox.classList.remove("hidden");
  
  e.preventDefault();
});

document.addEventListener("pointermove", (e) => {
  if (!gridState.isSelecting || !gridState.selectionBox) return;

  if (Math.abs(e.pageX - gridState.dragStartX) > 4 || Math.abs(e.pageY - gridState.dragStartY) > 4) {
    gridState.isDragging = true;
  }
  if (!gridState.isDragging) return;

  const currentX = e.pageX;
  const currentY = e.pageY;
  
  const left = Math.min(gridState.dragStartX, currentX);
  const top = Math.min(gridState.dragStartY, currentY);
  const width = Math.abs(currentX - gridState.dragStartX);
  const height = Math.abs(currentY - gridState.dragStartY);
  
  gridState.selectionBox.style.left = `${left}px`;
  gridState.selectionBox.style.top = `${top}px`;
  gridState.selectionBox.style.width = `${width}px`;
  gridState.selectionBox.style.height = `${height}px`;

  const boxRect = gridState.selectionBox.getBoundingClientRect();
  
  document.querySelectorAll(".grid-card").forEach((card) => {
    const cardRect = card.getBoundingClientRect();
    const isIntersecting = !(
      boxRect.right < cardRect.left ||
      boxRect.left > cardRect.right ||
      boxRect.bottom < cardRect.top ||
      boxRect.top > cardRect.bottom
    );
    
    const index = parseInt(card.dataset.index);
    const initialState = gridState.initialCheckedState.get(index) || false;
    
    if (isIntersecting) {
      card.classList.add("selecting");
      card.classList.toggle("checked", !initialState);
    } else {
      card.classList.remove("selecting");
      card.classList.toggle("checked", initialState);
    }
  });
});

document.addEventListener("pointerup", () => {
  if (gridState.isSelecting) {
    gridState.isSelecting = false;
    if (gridState.selectionBox) gridState.selectionBox.classList.add("hidden");
    
    // Apply checked state to all cards
    gridState.checkedIndices.clear();
    document.querySelectorAll(".grid-card").forEach(card => {
      if (card.classList.contains("checked")) {
        gridState.checkedIndices.add(parseInt(card.dataset.index));
      }
      card.classList.remove("selecting");
    });
    
    updateBulkButtonLabel();
    setTimeout(() => { gridState.isDragging = false; }, 0);
  }
});

