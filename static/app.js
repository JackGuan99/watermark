(function () {
  const actionSelect = document.getElementById("action");
  const positionSelect = document.getElementById("position");
  const imageInput = document.getElementById("asset_image");
  const customX = document.getElementById("x");
  const customY = document.getElementById("y");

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
  }

  if (actionSelect) {
    actionSelect.addEventListener("change", syncActionView);
  }
  if (positionSelect) {
    positionSelect.addEventListener("change", syncPositionView);
  }

  syncActionView();
  syncPositionView();
})();
