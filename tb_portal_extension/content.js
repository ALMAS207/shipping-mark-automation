(() => {
  if (window.__tbShippingMarkHelperInstalled) return;
  window.__tbShippingMarkHelperInstalled = true;

  const clean = value => String(value || "").replace(/\s+/g, " ").trim();

  function pageInspection() {
    const title = clean(document.title);
    const heading = clean(document.querySelector("h1,h2,.page-title")?.innerText || "");
    const bodyText = clean(document.body?.innerText || "");
    const route = location.pathname;
    const labels = [
      "Document No.", "Reference", "Order Quantity", "Packed Quantity",
      "Product EAN", "Count per scan", "Carton Size", "Model",
      "Color", "Colour", "Size", "Product name", "Quantity", "NVE"
    ];
    const found = labels.filter(label => bodyText.toLowerCase().includes(label.toLowerCase()));

    // Identify likely PT/sticker/PDF links without opening or downloading them.
    const candidates = Array.from(document.querySelectorAll("a[href],button"))
      .map(el => ({
        text: clean(el.innerText || el.getAttribute("aria-label") || el.title),
        href: el.href || el.getAttribute("data-href") || "",
        title: clean(el.title || el.getAttribute("aria-label"))
      }))
      .filter(item => /pt|sticker|label|pdf|print|download|ean/i.test(item.text + " " + item.href + " " + item.title))
      .slice(0, 60);

    // Capture visible table headers and a small number of rows for mapping review.
    const tables = Array.from(document.querySelectorAll("table")).slice(0, 8).map((table, index) => {
      const rows = Array.from(table.querySelectorAll("tr")).slice(0, 8).map(row =>
        Array.from(row.querySelectorAll("th,td")).map(cell => clean(cell.innerText)).slice(0, 18)
      );
      return {index: index + 1, rows};
    });

    return {
      ok: true,
      url: location.href,
      title: heading || title || "TB International Portal",
      route,
      labels: found,
      candidates,
      tables,
      textSample: bodyText.slice(0, 5000)
    };
  }

  chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
    if (message?.type === "TB_PORTAL_INSPECT") {
      sendResponse(pageInspection());
    }
    return true;
  });
})();
