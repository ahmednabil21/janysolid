(function () {
  var overlay = document.getElementById("loading-overlay");

  function showLoading() {
    if (!overlay) return;
    overlay.hidden = false;
    document.body.classList.add("is-loading");
  }

  document.querySelectorAll("form[data-loading='analyze']").forEach(function (form) {
    form.addEventListener("submit", function () {
      var button = form.querySelector("button[type='submit']");
      if (button) {
        button.disabled = true;
        button.textContent = "جاري التحليل...";
      }
      showLoading();
    });
  });

  document.addEventListener("keydown", function (event) {
    if (event.key === "Escape" && typeof closeFilterModal === "function") {
      closeFilterModal();
    }
  });
})();
