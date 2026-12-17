/* Check for an updated document only before the student starts writing. */
(async function () {
  const version = document.querySelector('meta[name="notebook-release"]')?.content || "1";
  if (location.protocol !== "file:") {
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), 4000);
    try {
      const url = new URL("./index.html", location.href);
      url.searchParams.set("release-check", String(Date.now()));
      const response = await fetch(url, { cache: "no-store", signal: controller.signal });
      if (response.ok) {
        const documentText = new DOMParser().parseFromString(await response.text(), "text/html");
        const latest = documentText.querySelector('meta[name="notebook-release"]')?.content;
        if (latest && latest !== version) {
          const destination = new URL(location.href);
          if (destination.searchParams.get("notebook-update") !== latest) {
            destination.searchParams.set("notebook-update", latest);
            location.replace(destination.href);
            return;
          }
        }
      }
    } catch (_error) {
      // Offline copies can still open; never interrupt an active report to update.
    } finally {
      clearTimeout(timeout);
    }
  }
  if (NotebookLock.locked) return;
  if (!NotebookLock.consumeRecoveredAccess()) await waitForNotebookAccess();
  if (NotebookLock.locked) return;
  document.getElementById("notebookEntry").remove();
  const workspace = document.getElementById("notebookWorkspace");
  workspace.dataset.open = "true";
  workspace.hidden = false;
  workspace.querySelector(".brand-title").focus();

  try {
    for (const file of ["figures.js", "app.js", "report-fonts.js"]) {
      await new Promise((resolve, reject) => {
        const script = document.createElement("script");
        script.src = `${file}?v=${encodeURIComponent(version)}`;
        script.onload = resolve;
        script.onerror = reject;
        document.body.append(script);
      });
    }
  } catch (_error) {
    document.getElementById("saveState").textContent = "The notebook could not finish loading. Check your connection and reopen the page before starting your report.";
  }
})();

function waitForNotebookAccess() {
  const form = document.getElementById("notebookAccessForm");
  const password = document.getElementById("notebookPassword");
  const button = document.getElementById("notebookAccessButton");
  const error = document.getElementById("notebookAccessError");
  const encoder = new TextEncoder();
  // The public GitHub Pages site checks this verifier in the browser.
  const salt = "50e0c62392842c04f0486e42e72cbd8e";
  const verifier = "24e9965132ef0d5db886f8d43d908643ccac871e07224340e08ed78174d66b1a";

  return new Promise((resolve) => {
    button.disabled = false;
    form.addEventListener("submit", async (event) => {
      event.preventDefault();
      if (button.disabled) return;

      button.disabled = true;
      password.readOnly = true;
      password.removeAttribute("aria-invalid");
      error.textContent = "";

      try {
        const key = await crypto.subtle.importKey(
          "raw", encoder.encode(password.value), "PBKDF2", false, ["deriveBits"]
        );
        const bits = await crypto.subtle.deriveBits({
          name: "PBKDF2",
          salt: encoder.encode(salt),
          iterations: 600_000,
          hash: "SHA-256",
        }, key, 256);
        const digest = Array.from(new Uint8Array(bits), (byte) =>
          byte.toString(16).padStart(2, "0")
        ).join("");

        if (digest === verifier) {
          password.value = "";
          button.textContent = "Opening notebook…";
          resolve();
          return;
        }

        password.setAttribute("aria-invalid", "true");
        error.textContent = "Incorrect password. Try again.";
      } catch {
        error.textContent = "Unable to check the password. Open the published notebook over HTTPS and try again.";
      }

      password.value = "";
      password.readOnly = false;
      button.disabled = false;
      password.focus();
    });
  });
}
