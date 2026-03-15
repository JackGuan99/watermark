(function () {
  const EMU_PER_UNIT = {
    cm: 360000,
    in: 914400,
    pt: 12700,
  };

  const PICTURE_SHAPE_TYPE = 13;
  const PLACEHOLDER_SHAPE_TYPE = 14;

  const actionSelect = document.getElementById("action");
  const positionSelect = document.getElementById("position");
  const unitSelect = document.getElementById("unit");
  const imageInput = document.getElementById("asset_image");
  const inputPptx = document.getElementById("input_pptx");
  const customX = document.getElementById("x");
  const customY = document.getElementById("y");
  const referenceSlideInput = document.getElementById("reference_slide");

  const loadPreviewBtn = document.getElementById("load-preview-btn");
  const previewShell = document.getElementById("preview-shell");
  const previewThumbs = document.getElementById("preview-thumbs");
  const previewCanvas = document.getElementById("preview-canvas");
  const previewStatus = document.getElementById("preview-status");

  const state = {
    preview: null,
    selectedSlide: 0,
    marker: null,
  };

  function clamp(value, min, max) {
    return Math.min(Math.max(value, min), max);
  }

  function emuToUnit(value, unit) {
    const factor = EMU_PER_UNIT[unit] || EMU_PER_UNIT.cm;
    return value / factor;
  }

  function formatNumber(value) {
    return Number.isFinite(value) ? value.toFixed(2) : "";
  }

  function toggleByClass(className, visible) {
    document.querySelectorAll("." + className).forEach((node) => {
      node.hidden = !visible;
    });
  }

  function syncActionView() {
    const isAdd = actionSelect && actionSelect.value === "add";
    toggleByClass("add-only", isAdd);
    toggleByClass("remove-only", !isAdd);
    if (imageInput) {
      imageInput.required = Boolean(isAdd);
    }
  }

  function syncPositionView() {
    const isCustom = positionSelect && positionSelect.value === "custom";
    toggleByClass("custom-only", isCustom);
    if (customX) {
      customX.required = Boolean(isCustom);
    }
    if (customY) {
      customY.required = Boolean(isCustom);
    }
    if (!isCustom && referenceSlideInput) {
      referenceSlideInput.value = "";
    }
  }

  function setStatus(text, isError) {
    if (!previewStatus) {
      return;
    }
    previewStatus.textContent = text;
    previewStatus.classList.toggle("error", Boolean(isError));
  }

  function drawSlideWireframe(canvas, slideW, slideH, shapes, markerRatio) {
    if (!canvas) {
      return;
    }
    const ctx = canvas.getContext("2d");
    if (!ctx) {
      return;
    }

    const canvasW = canvas.width;
    const canvasH = canvas.height;

    ctx.clearRect(0, 0, canvasW, canvasH);

    ctx.fillStyle = "#ffffff";
    ctx.fillRect(1, 1, canvasW - 2, canvasH - 2);
    ctx.strokeStyle = "#808080";
    ctx.lineWidth = 1;
    ctx.strokeRect(1, 1, canvasW - 2, canvasH - 2);

    ctx.strokeStyle = "#ebebeb";
    ctx.beginPath();
    ctx.moveTo(canvasW / 2, 0);
    ctx.lineTo(canvasW / 2, canvasH);
    ctx.moveTo(0, canvasH / 2);
    ctx.lineTo(canvasW, canvasH / 2);
    ctx.stroke();

    const scaleX = canvasW / Math.max(slideW, 1);
    const scaleY = canvasH / Math.max(slideH, 1);

    (shapes || []).forEach((shape) => {
      const x1 = clamp(Math.floor(shape.left * scaleX), 0, canvasW);
      const y1 = clamp(Math.floor(shape.top * scaleY), 0, canvasH);
      const x2 = clamp(Math.floor((shape.left + shape.width) * scaleX), 0, canvasW);
      const y2 = clamp(Math.floor((shape.top + shape.height) * scaleY), 0, canvasH);

      if (x2 <= x1 || y2 <= y1) {
        return;
      }

      let fill = "#e9f7e9";
      let stroke = "#9ac89a";
      if (shape.shape_type === PICTURE_SHAPE_TYPE) {
        fill = "#d6eaff";
        stroke = "#87b4e2";
      } else if (shape.shape_type === PLACEHOLDER_SHAPE_TYPE) {
        fill = "#eeeeee";
        stroke = "#b5b5b5";
      }

      ctx.fillStyle = fill;
      ctx.strokeStyle = stroke;
      ctx.lineWidth = 1;
      ctx.fillRect(x1, y1, x2 - x1, y2 - y1);
      ctx.strokeRect(x1, y1, x2 - x1, y2 - y1);
    });

    if (markerRatio) {
      const mx = Math.round(markerRatio.x * canvasW);
      const my = Math.round(markerRatio.y * canvasH);

      ctx.strokeStyle = "#d90429";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(mx - 10, my);
      ctx.lineTo(mx + 10, my);
      ctx.moveTo(mx, my - 10);
      ctx.lineTo(mx, my + 10);
      ctx.stroke();

      ctx.fillStyle = "#d90429";
      ctx.beginPath();
      ctx.arc(mx, my, 4, 0, Math.PI * 2);
      ctx.fill();
    }
  }

  function applyMarkerToInputs(xEmu, yEmu) {
    if (!customX || !customY) {
      return;
    }

    const unit = unitSelect ? unitSelect.value : "cm";
    customX.value = formatNumber(emuToUnit(xEmu, unit));
    customY.value = formatNumber(emuToUnit(yEmu, unit));

    if (positionSelect) {
      positionSelect.value = "custom";
    }
    syncPositionView();
  }

  function resizeMainCanvas() {
    if (!previewCanvas || !state.preview) {
      return;
    }

    const maxWidth = 760;
    const maxHeight = 520;
    const ratio = state.preview.slide_width / Math.max(state.preview.slide_height, 1);

    let width = maxWidth;
    let height = Math.round(width / Math.max(ratio, 0.01));
    if (height > maxHeight) {
      height = maxHeight;
      width = Math.round(height * ratio);
    }

    previewCanvas.width = Math.max(width, 200);
    previewCanvas.height = Math.max(height, 120);
  }

  function renderMainPreview() {
    if (!state.preview || !previewCanvas) {
      return;
    }
    const slideShapes = state.preview.slides[state.selectedSlide] || [];
    const markerRatio = state.marker
      ? {
          x: state.marker.x / Math.max(state.preview.slide_width - 1, 1),
          y: state.marker.y / Math.max(state.preview.slide_height - 1, 1),
        }
      : null;

    drawSlideWireframe(
      previewCanvas,
      state.preview.slide_width,
      state.preview.slide_height,
      slideShapes,
      markerRatio
    );
  }

  function renderThumbnails() {
    if (!state.preview || !previewThumbs) {
      return;
    }

    previewThumbs.innerHTML = "";

    state.preview.slides.forEach((slideShapes, index) => {
      const item = document.createElement("button");
      item.type = "button";
      item.className = "thumb-item";
      if (index === state.selectedSlide) {
        item.classList.add("active");
      }

      const label = document.createElement("span");
      label.className = "thumb-label";
      label.textContent = "Slide " + (index + 1);

      const thumbCanvas = document.createElement("canvas");
      thumbCanvas.width = 180;
      thumbCanvas.height = 102;
      thumbCanvas.className = "thumb-canvas";

      drawSlideWireframe(
        thumbCanvas,
        state.preview.slide_width,
        state.preview.slide_height,
        slideShapes,
        null
      );

      item.addEventListener("click", function () {
        state.selectedSlide = index;
        renderThumbnails();
        renderMainPreview();
        if (referenceSlideInput) {
          referenceSlideInput.value = String(index + 1);
        }
        setStatus(
          "Loaded " + state.preview.slides.length + " preview slide(s). Current: slide " +
            (index + 1) + ". Click the main preview to set X/Y.",
          false
        );
      });

      item.appendChild(label);
      item.appendChild(thumbCanvas);
      previewThumbs.appendChild(item);
    });
  }

  async function loadPreview() {
    if (!inputPptx || !inputPptx.files || !inputPptx.files[0]) {
      setStatus("Please select a PPTX file first.", true);
      if (previewShell) {
        previewShell.hidden = false;
      }
      return;
    }

    const file = inputPptx.files[0];
    if (!file.name.toLowerCase().endsWith(".pptx")) {
      setStatus("Only .pptx files are supported for preview.", true);
      if (previewShell) {
        previewShell.hidden = false;
      }
      return;
    }

    if (loadPreviewBtn) {
      loadPreviewBtn.disabled = true;
    }
    if (previewShell) {
      previewShell.hidden = false;
    }
    setStatus("Loading preview...", false);

    const payload = new FormData();
    payload.append("input_pptx", file, file.name);

    try {
      const response = await fetch("/preview", {
        method: "POST",
        body: payload,
      });
      const raw = await response.text();
      const data = raw ? JSON.parse(raw) : {};

      if (!response.ok) {
        throw new Error(data.error || "Failed to load preview.");
      }

      state.preview = {
        slide_width: Number(data.slide_width) || 1,
        slide_height: Number(data.slide_height) || 1,
        slides: Array.isArray(data.slides) && data.slides.length ? data.slides : [[]],
      };
      state.selectedSlide = 0;
      if (referenceSlideInput) {
        referenceSlideInput.value = "1";
      }

      resizeMainCanvas();
      renderThumbnails();
      renderMainPreview();
      setStatus(
        "Loaded " + state.preview.slides.length +
          " preview slide(s). Click the main preview to set X/Y.",
        false
      );
    } catch (error) {
      setStatus(error.message || "Failed to load preview.", true);
    } finally {
      if (loadPreviewBtn) {
        loadPreviewBtn.disabled = false;
      }
    }
  }

  function onPreviewClick(event) {
    if (!state.preview || !previewCanvas) {
      return;
    }

    const rect = previewCanvas.getBoundingClientRect();
    const x = clamp(
      ((event.clientX - rect.left) / Math.max(rect.width, 1)) * previewCanvas.width,
      0,
      previewCanvas.width - 1
    );
    const y = clamp(
      ((event.clientY - rect.top) / Math.max(rect.height, 1)) * previewCanvas.height,
      0,
      previewCanvas.height - 1
    );

    const xRatio = x / Math.max(previewCanvas.width - 1, 1);
    const yRatio = y / Math.max(previewCanvas.height - 1, 1);

    const xEmu = Math.round(xRatio * Math.max(state.preview.slide_width - 1, 1));
    const yEmu = Math.round(yRatio * Math.max(state.preview.slide_height - 1, 1));

    state.marker = { x: xEmu, y: yEmu };
    if (referenceSlideInput) {
      referenceSlideInput.value = String(state.selectedSlide + 1);
    }
    applyMarkerToInputs(xEmu, yEmu);
    renderMainPreview();

    const unit = unitSelect ? unitSelect.value : "cm";
    setStatus(
      "Selected on slide " + (state.selectedSlide + 1) +
        ": X=" + formatNumber(emuToUnit(xEmu, unit)) + " " + unit +
        ", Y=" + formatNumber(emuToUnit(yEmu, unit)) + " " + unit,
      false
    );
  }

  function onUnitChange() {
    if (!state.marker) {
      return;
    }
    applyMarkerToInputs(state.marker.x, state.marker.y);
  }

  if (actionSelect) {
    actionSelect.addEventListener("change", syncActionView);
  }
  if (positionSelect) {
    positionSelect.addEventListener("change", syncPositionView);
  }
  if (unitSelect) {
    unitSelect.addEventListener("change", onUnitChange);
  }
  if (loadPreviewBtn) {
    loadPreviewBtn.addEventListener("click", loadPreview);
  }
  if (previewCanvas) {
    previewCanvas.addEventListener("click", onPreviewClick);
  }

  syncActionView();
  syncPositionView();
})();