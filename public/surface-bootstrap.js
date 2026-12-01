(function () {
  try {
    var params = new URLSearchParams(window.location.search);
    if (params.get("surface") === "popup") {
      document.documentElement.dataset.surface = "popup";
    }
    var theme = localStorage.getItem("m365-tools-theme");
    if (theme === "light" || theme === "dark") {
      document.documentElement.dataset.theme = theme;
    }
  } catch (error) {
    // Default to the side panel surface and the system theme.
  }
})();
