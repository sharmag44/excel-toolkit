document.querySelectorAll(".tab").forEach((tab) => {
  tab.addEventListener("click", () => {
    const key = tab.getAttribute("data-tab");
    document.querySelectorAll(".tab").forEach((t) => t.classList.remove("active"));
    document.querySelectorAll(".code-panel").forEach((p) => p.classList.remove("active"));
    tab.classList.add("active");
    const panel = document.querySelector(`.code-panel[data-panel="${key}"]`);
    if (panel) panel.classList.add("active");
  });
});

document.querySelectorAll(".copy-btn").forEach((btn) => {
  btn.addEventListener("click", async () => {
    const targetId = btn.getAttribute("data-copy-target");
    const el = targetId ? document.getElementById(targetId) : null;
    if (!el) return;
    try {
      await navigator.clipboard.writeText(el.textContent || "");
      const prev = btn.textContent;
      btn.textContent = "Copied!";
      setTimeout(() => {
        btn.textContent = prev;
      }, 1500);
    } catch {
      btn.textContent = "Failed";
    }
  });
});
