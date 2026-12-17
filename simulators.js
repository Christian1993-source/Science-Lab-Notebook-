(() => {
  const view = document.getElementById("simulatorsView");
  const workspace = document.getElementById("notebookWorkspace");
  const launcher = document.getElementById("openSimulators");
  const closeButton = document.getElementById("closeSimulators");
  const subjectButtons = view.querySelectorAll(".simulator-subjects button");

  function showSubject(selectedButton) {
    subjectButtons.forEach((button) => {
      const selected = button === selectedButton;
      button.setAttribute("aria-expanded", String(selected));
      document.getElementById(button.getAttribute("aria-controls")).hidden = !selected;
    });
  }

  subjectButtons.forEach((button) => {
    button.addEventListener("click", () => showSubject(button));
  });

  launcher.addEventListener("click", () => {
    workspace.classList.add("simulators-open");
    view.hidden = false;
    document.getElementById("simulatorsTitle").focus();
  });

  closeButton.addEventListener("click", () => {
    view.hidden = true;
    workspace.classList.remove("simulators-open");
    showSubject(null);
    view.querySelectorAll("details[open]").forEach((unit) => { unit.open = false; });
    launcher.focus();
  });
})();
