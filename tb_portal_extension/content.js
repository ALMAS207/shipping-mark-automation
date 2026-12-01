(() => {
  if (window.__tbShippingMarkHelperInstalled) return;
  window.__tbShippingMarkHelperInstalled = true;

  function clean(value) {
    return String(value || "").replace(/\\s+/g, " ").trim();
  }

  function pageSummary() {
    const title = clean(document.title);
    const heading = clean(document.querySelector("h1,h2,.page-title")?.innerText || "");
    const bodyText = clean(document.body?.innerText || "").slice(0, 9000);
    const route = location.pathname;
    const labels = [
      "Document No.", "Reference", "Order Quantity", "Packed Quantity",
      "Product EAN", "Count per scan", "Carton Size", "Model",
      "Color", "Size", "Product name", "Quantity", "NVE"
    ];
    const found = labels.filter(label => bodyText.toLowerCase().includes(label.toLowerCase()));
    return [
      "Page: " + (heading || title || "TB International Portal"),
      "Route: " + route,
      "Detected labels: " + (found.join(", ") || "none"),
      "",
      "Visible text sample:",
      bodyText.slice(0, 3500)
    ].join("\n");
  }

  chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
    if (message?.type === "TB_PORTAL_INSPECT") {
      sendResponse({ok: true, summary: pageSummary(), url: location.href});
    }
    return true;
  });
})();

