/* PPT2Pro Web Converter thin-web client (desktop-aligned layout, zero conversion logic). */
(function () {
  "use strict";

  var rootEl = document.getElementById("ppt2pro-app");
  if (!rootEl) return;

  var lang = rootEl.getAttribute("data-lang") === "en" ? "en" : "ko";
  var configuredBase = (
    (typeof window.PPT2PRO_API_BASE === "string" ? window.PPT2PRO_API_BASE : "") ||
    rootEl.getAttribute("data-api-base") ||
    "/api/v1"
  ).replace(/\/+$/, "");

  var STRINGS = {
    ko: {
      ready: "준비됨",
      selectedFile: function (name, mb) { return name + " (" + mb + " MB)"; },
      badExt: ".pptx 파일만 업로드할 수 있습니다.",
      uploading: "서버로 업로드 중...",
      queued: "대기 중",
      processing: "변환 중",
      completed: "완료",
      failed: "실패",
      skipped: "건너뜀",
      warning: "확인",
      networkErr: "서버에 연결할 수 없습니다. 잠시 후 다시 시도해 주세요.",
      slidesUnit: "슬라이드",
      itemsUnit: "항목",
      cuesUnit: "큐",
      noItems: "추출된 항목이 없습니다.",
      downloadReady: "결과 패키지 다운로드",
      serverEngineLabel: "보안 서버 엔진"
    },
    en: {
      ready: "Ready",
      selectedFile: function (name, mb) { return name + " (" + mb + " MB)"; },
      badExt: "Only .pptx files can be uploaded.",
      uploading: "Uploading to server...",
      queued: "Queued",
      processing: "Processing",
      completed: "Completed",
      failed: "Failed",
      skipped: "Skipped",
      warning: "Warning",
      networkErr: "Unable to reach the conversion server. Please try again shortly.",
      slidesUnit: "slides",
      itemsUnit: "items",
      cuesUnit: "cues",
      noItems: "No items detected.",
      downloadReady: "Download Package",
      serverEngineLabel: "Protected Server Engine"
    }
  };
  var T = STRINGS[lang];

  var dropzone = document.getElementById("dropzone");
  var fileInput = document.getElementById("fileInput");
  var browseBtn = document.getElementById("browseBtn");
  var heroBrowseBtn = document.getElementById("heroBrowseBtn");
  var convertBtn = document.getElementById("convertBtn");
  var downloadLink = document.getElementById("downloadLink");
  var viewGridBtn = document.getElementById("viewGridBtn");
  var viewListBtn = document.getElementById("viewListBtn");

  var fileMeta = document.getElementById("fileMeta");
  var errorBox = document.getElementById("errorBox");
  var statusBadge = document.getElementById("statusBadge");
  var statusText = document.getElementById("statusText");
  var progressFill = document.getElementById("progressFill");
  var resultArea = document.getElementById("resultArea");
  var comparePanel = document.getElementById("comparePanel");
  var compareTitle = document.getElementById("compareTitle");
  var compareImg = document.getElementById("compareImg");
  var compareDetailTitle = document.getElementById("compareDetailTitle");
  var compareDetailMeta = document.getElementById("compareDetailMeta");

  var metricSlides = document.getElementById("metricSlides");
  var metricItems = document.getElementById("metricItems");
  var metricPreviews = document.getElementById("metricPreviews");
  var queueCount = document.getElementById("queueCount");
  var itemList = document.getElementById("itemList");
  var previewGrid = document.getElementById("previewGrid");

  var selectedFile = null;
  var pollTimer = null;
  var lastData = null;

  function showError(msg) {
    errorBox.textContent = msg;
    errorBox.classList.remove("hidden");
  }

  function clearError() {
    errorBox.textContent = "";
    errorBox.classList.add("hidden");
  }

  function setStatus(status, text, progress) {
    statusBadge.className = "status-badge " + status;
    statusBadge.textContent = T[status] || status;
    statusText.textContent = text || T.ready;
    progressFill.style.width = Math.max(0, Math.min(100, progress || 0)) + "%";
  }

  function resolveUrl(pathOrUrl) {
    if (/^https?:\/\//i.test(pathOrUrl)) return pathOrUrl;
    if (configuredBase.startsWith("http")) {
      try {
        var u = new URL(configuredBase);
        return u.origin + pathOrUrl;
      } catch (_e) {
        return pathOrUrl;
      }
    }
    return pathOrUrl;
  }

  function selectFile(file) {
    clearError();
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".pptx")) {
      selectedFile = null;
      convertBtn.disabled = true;
      fileMeta.textContent = "";
      showError(T.badExt);
      return;
    }
    selectedFile = file;
    var sizeMb = (file.size / (1024 * 1024)).toFixed(2);
    var label = T.selectedFile(file.name, sizeMb);
    fileMeta.textContent = label;
    setStatus("queued", label, 0);
    convertBtn.disabled = false;
  }

  function showCompare(preview) {
    if (!preview) return;
    comparePanel.classList.remove("hidden");
    compareTitle.textContent = "#" + preview.slide_index + " · " + (preview.title || "");
    compareDetailTitle.textContent = preview.title || ("Slide " + preview.slide_index);
    compareDetailMeta.textContent = (preview.item_type_hint || "general") + " · " + (preview.cue_count || 0) + " " + T.cuesUnit;
    if (preview.preview_data_url) {
      compareImg.src = preview.preview_data_url;
      compareImg.classList.remove("hidden");
    } else {
      compareImg.classList.add("hidden");
    }
  }

  function renderResults(data) {
    lastData = data;
    resultArea.classList.remove("hidden");
    metricSlides.textContent = String(data.slide_count || 0) + " " + T.slidesUnit;
    metricItems.textContent = String(data.item_count || 0) + " " + T.itemsUnit;
    metricPreviews.textContent = String(data.preview_total || (data.previews || []).length);
    queueCount.textContent = String(data.item_count || 0) + " " + T.itemsUnit;

    var previews = data.previews || [];
    var items = data.items || [];
    itemList.innerHTML = "";
    if (items.length === 0) {
      var emptyLi = document.createElement("li");
      emptyLi.className = "queue-empty";
      emptyLi.textContent = T.noItems;
      itemList.appendChild(emptyLi);
    } else {
      items.forEach(function (it, idx) {
        var li = document.createElement("li");
        li.className = "queue-row" + (idx === 0 ? " selected" : "");
        li.addEventListener("click", function () {
          itemList.querySelectorAll(".queue-row.selected").forEach(function (el) { el.classList.remove("selected"); });
          li.classList.add("selected");
          var firstIdx = (it.slide_indices && it.slide_indices[0]) || 1;
          var matched = previews.find(function (p) { return p.slide_index === firstIdx; }) || previews[0];
          showCompare(matched);
        });

        var left = document.createElement("div");
        left.style.minWidth = "0";
        var title = document.createElement("div");
        title.className = "queue-title";
        title.textContent = it.title || ("Item " + (idx + 1));
        var sub = document.createElement("div");
        sub.className = "queue-sub";
        sub.textContent = (it.item_type || "general") + " · " + ((it.slide_indices || []).length) + " " + T.slidesUnit;
        left.appendChild(title);
        left.appendChild(sub);

        var badge = document.createElement("span");
        var st = it.match_status === "duplicate" ? "skipped" : "completed";
        badge.className = "status-badge " + st;
        badge.textContent = it.match_status || "new";

        li.appendChild(left);
        li.appendChild(badge);
        itemList.appendChild(li);
      });
    }

    previewGrid.innerHTML = "";
    previews.forEach(function (p, idx) {
      var card = document.createElement("div");
      card.className = "preview-card" + (idx === 0 ? " selected" : "");
      card.addEventListener("click", function () {
        previewGrid.querySelectorAll(".preview-card.selected").forEach(function (el) { el.classList.remove("selected"); });
        card.classList.add("selected");
        showCompare(p);
      });
      if (p.preview_data_url) {
        var img = document.createElement("img");
        img.src = p.preview_data_url;
        img.alt = "Slide " + p.slide_index;
        card.appendChild(img);
      }
      var cap = document.createElement("div");
      cap.className = "preview-caption";
      cap.textContent = "#" + p.slide_index + " · " + (p.title || "") + " (" + (p.cue_count || 0) + " " + T.cuesUnit + ")";
      card.appendChild(cap);
      previewGrid.appendChild(card);
    });

    if (previews.length > 0) {
      showCompare(previews[0]);
    }

    if (data.download_url) {
      downloadLink.href = resolveUrl(data.download_url);
      downloadLink.textContent = T.downloadReady;
      downloadLink.classList.remove("hidden");
    }
  }

  function stopPolling() {
    if (pollTimer !== null) {
      clearTimeout(pollTimer);
      pollTimer = null;
    }
  }

  function pollJob(statusUrl) {
    fetch(resolveUrl(statusUrl), { method: "GET" })
      .then(function (res) {
        return res.json().then(function (body) { return { ok: res.ok, body: body }; });
      })
      .then(function (resp) {
        if (!resp.ok) {
          convertBtn.disabled = false;
          var errMsg = (resp.body && resp.body.detail) || T.networkErr;
          setStatus("failed", errMsg, 100);
          showError(errMsg);
          return;
        }
        var data = resp.body;
        setStatus(data.status, data.source_filename + " (" + (data.progress || 0) + "%)", data.progress || 0);
        if (data.status === "completed") {
          convertBtn.disabled = false;
          renderResults(data);
        } else if (data.status === "failed") {
          convertBtn.disabled = false;
          showError(data.error || T.networkErr);
        } else {
          pollTimer = setTimeout(function () { pollJob(statusUrl); }, 500);
        }
      })
      .catch(function () {
        convertBtn.disabled = false;
        setStatus("failed", T.networkErr, 100);
        showError(T.networkErr);
      });
  }

  function uploadAndConvert() {
    if (!selectedFile) return;
    stopPolling();
    clearError();
    resultArea.classList.add("hidden");
    downloadLink.classList.add("hidden");
    convertBtn.disabled = true;
    setStatus("queued", T.uploading, 10);

    var formData = new FormData();
    formData.append("file", selectedFile);

    fetch(configuredBase + "/convert", {
      method: "POST",
      body: formData
    })
      .then(function (res) {
        return res.json().then(function (body) { return { ok: res.ok, body: body }; });
      })
      .then(function (resp) {
        if (!resp.ok) {
          convertBtn.disabled = false;
          var errMsg = (resp.body && resp.body.detail) || T.networkErr;
          setStatus("failed", errMsg, 100);
          showError(errMsg);
          return;
        }
        var data = resp.body;
        setStatus(data.status || "queued", data.source_filename, data.progress || 10);
        if (data.status_url) {
          pollJob(data.status_url);
        } else if (data.job_id) {
          pollJob(configuredBase + "/jobs/" + data.job_id);
        }
      })
      .catch(function () {
        convertBtn.disabled = false;
        setStatus("failed", T.networkErr, 100);
        showError(T.networkErr);
      });
  }

  function openPicker() { fileInput.click(); }
  browseBtn.addEventListener("click", openPicker);
  heroBrowseBtn.addEventListener("click", function (ev) { ev.stopPropagation(); openPicker(); });
  dropzone.addEventListener("click", function (ev) {
    if (ev.target === heroBrowseBtn) return;
    openPicker();
  });
  fileInput.addEventListener("change", function () { selectFile(fileInput.files && fileInput.files[0]); });
  dropzone.addEventListener("dragover", function (ev) { ev.preventDefault(); dropzone.classList.add("dragover"); });
  dropzone.addEventListener("dragleave", function () { dropzone.classList.remove("dragover"); });
  dropzone.addEventListener("drop", function (ev) {
    ev.preventDefault();
    dropzone.classList.remove("dragover");
    var files = ev.dataTransfer && ev.dataTransfer.files;
    selectFile(files && files[0]);
  });
  convertBtn.addEventListener("click", uploadAndConvert);

  viewGridBtn.addEventListener("click", function () {
    viewGridBtn.classList.add("active");
    viewListBtn.classList.remove("active");
    previewGrid.classList.remove("list-mode");
  });
  viewListBtn.addEventListener("click", function () {
    viewListBtn.classList.add("active");
    viewGridBtn.classList.remove("active");
    previewGrid.classList.add("list-mode");
  });
  if (lastData) renderResults(lastData);
})();
