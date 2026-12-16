/* Site-local classroom lock. No student identifiers or report content in the lock. */
const NotebookLock = (() => {
  const key = "libretaLaboratorio.reviewLock.v1";
  const saved = "libretaLaboratorio.draft";
  const session = "libretaLaboratorio.currentSession";
  const entry = document.getElementById("notebookEntry");
  const workspace = document.getElementById("notebookWorkspace");
  const review = document.getElementById("notebookReview");
  const form = document.getElementById("reviewForm");
  const password = document.getElementById("reviewPassword");
  const error = document.getElementById("reviewError");
  const button = document.getElementById("reviewUnlock");
  const otherNotice = document.getElementById("otherTabNotice");
  const controls = document.getElementById("reviewControls");
  let current = null;
  let holdingOtherReport = false;

  function read() {
    try {
      const raw = localStorage.getItem(key);
      if (!raw) return null;
      const lock = JSON.parse(raw);
      return lock?.id ? lock : { id: "invalid" };
    } catch {
      return { id: "invalid" };
    }
  }

  function show(lock) {
    current = lock;
    button.disabled = Boolean(lock.saving && Date.now() - lock.at < 10000);
    if (button.disabled) {
      setTimeout(() => {
        if (lock === current && lock.saving) button.disabled = false;
      }, 10000);
    }
    entry.hidden = true;
    workspace.hidden = true;
    workspace.inert = true;
    review.hidden = false;
    document.getElementById("reviewReason").textContent =
      WritingGuard.reasons[lock.reason] || "A teacher must review this session.";
    document.getElementById("reviewTime").textContent = Number.isFinite(lock.at)
      ? new Date(lock.at).toLocaleString("en-US", {timeZone: "America/Puerto_Rico"}) + " (Puerto Rico)"
      : "";
    password.value = "";
    controls.hidden = holdingOtherReport;
    otherNotice.hidden = !holdingOtherReport;
    if (!holdingOtherReport) password.focus();
  }

  // IndexedDB keeps binary ciphertext outside the small Web Storage quota.
  async function recoveryStore(action) {
    const db = await new Promise((resolve, reject) => {
      const request = indexedDB.open("science-lab-review", 1);
      request.onupgradeneeded = () => request.result.createObjectStore("drafts");
      request.onerror = () => reject(request.error);
      request.onsuccess = () => resolve(request.result);
    });
    try {
      return await new Promise((resolve, reject) => {
        const tx = db.transaction("drafts", "readwrite");
        const request = action(tx.objectStore("drafts"));
        tx.oncomplete = () => resolve(request.result);
        tx.onabort = () => reject(tx.error);
      });
    } finally {
      db.close();
    }
  }

  async function stop(reason, report) {
    if (current) return;
    const prior = read();
    if (prior) return show(prior);
    const lock = { id: crypto.randomUUID(), reportId: report.id, reason, at: Date.now(), saving: true };
    show(lock);
    try {
      localStorage.setItem(key, JSON.stringify(lock));
      const sealed = await ReviewCrypto.seal(reviewKey, lock.id, report);
      await recoveryStore(store => store.put(sealed, lock.id));
      if (read()?.id !== lock.id) return;
      sessionStorage.removeItem(session);
      if (JSON.parse(localStorage.getItem(saved))?.id === report.id) localStorage.removeItem(saved);
      lock.saving = false;
      localStorage.setItem(key, JSON.stringify(lock));
      location.reload();
    } catch {
      // Don't discard the existing work if encryption or storage fails.
      error.textContent = "Could not secure the review copy. Keep this tab open and contact your teacher.";
      button.disabled = false;
    }
  }

  function synchronize() {
    const lock = read();
    if (lock && (lock.id !== current?.id || lock.saving !== current?.saving)) {
      // Freeze unrelated work in place so a second open tab never loses it.
      if (workspace.dataset.open) {
        const snapshot = JSON.parse(sessionStorage.getItem(session));
        holdingOtherReport = snapshot?.id !== lock.reportId;
        if (!holdingOtherReport) sessionStorage.removeItem(session);
      }
      show(lock);
      if (workspace.dataset.open && !holdingOtherReport) location.reload();
    } else if (!lock && current) {
      if (!holdingOtherReport) return location.reload();
      holdingOtherReport = false;
      current = null;
      review.hidden = true;
      workspace.inert = false;
      workspace.hidden = false;
    }
  }

  window.addEventListener("storage", event => {
    if (event.key === key || event.key === null) synchronize();
  });
  window.addEventListener("pageshow", synchronize);
  synchronize();

  form.addEventListener("submit", async event => {
    event.preventDefault();
    if (!current || button.disabled || holdingOtherReport) return;
    const lock = current;
    const value = password.value;
    password.value = "";
    button.disabled = true;
    error.textContent = "";
    try {
      let privateKey;
      try {
        privateKey = await ReviewCrypto.unlock(reviewKey, value);
      } catch {
        error.textContent = "Incorrect teacher password. The notebook is still locked.";
        return;
      }
      // If saving failed, allow a teacher to recover from this tab's backup.
      const backup = await recoveryStore(store => store.get(lock.id)).catch(error => {
        if (!lock.saving) throw error;
        return undefined;
      });
      if (read()?.id !== lock.id) return synchronize();
      const fallback = !backup && JSON.parse(sessionStorage.getItem(session));
      const matchingDraft = fallback?.id === lock.reportId ? fallback : null;
      if (document.getElementById("reviewDiscard").checked) {
        if (!window.confirm("Permanently delete the paused report and its matching local draft?")) return;
        if (lock.reportId && JSON.parse(localStorage.getItem(saved))?.id === lock.reportId) localStorage.removeItem(saved);
      } else {
        const draft = backup ? await ReviewCrypto.open(privateKey, backup) : matchingDraft;
        if (!draft) {
          error.textContent = "No recovery copy is available here. Return to the original tab or choose delete to start over.";
          return;
        }
        sessionStorage.removeItem(session);
        sessionStorage.setItem("libretaLaboratorio.resumeOnce", JSON.stringify(draft));
      }
      if (matchingDraft) sessionStorage.removeItem(session);
      if (backup) await recoveryStore(store => store.delete(lock.id));
      if (read()?.id === lock.id) localStorage.removeItem(key);
      location.reload();
    } catch {
      error.textContent = "Unable to release this notebook. Check browser storage and try again.";
    } finally {
      button.disabled = false;
      password.focus();
    }
  });

  return { stop, get locked() { return Boolean(current); } };
})();
