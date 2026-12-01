(() => {
  if (window.__tbShippingMarkHelperInstalled) return;
  window.__tbShippingMarkHelperInstalled = true;

  const clean = value => String(value || "").replace(/\s+/g, " ").trim();

  function validEan13(value) {
    if (!/^\d{13}$/.test(value)) return false;
    const digits = value.split("").map(Number);
    const sum = digits.slice(0, 12).reduce((total, digit, index) =>
      total + digit * (index % 2 === 0 ? 1 : 3), 0);
    return (10 - (sum % 10)) % 10 === digits[12];
  }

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

    // Read only EAN-13 values that are actually present as page text.
    // A checksum check filters most unrelated 13-digit identifiers.
    const eanCandidates = [];
    const eanRegex = /\b\d{13}\b/g;
    let match;
    while ((match = eanRegex.exec(bodyText)) !== null) {
      const ean = match[0];
      if (!validEan13(ean) || eanCandidates.some(item => item.ean === ean)) continue;
      const start = Math.max(0, match.index - 110);
      const end = Math.min(bodyText.length, match.index + ean.length + 110);
      const context = bodyText.slice(start, end);
      const sizeMatch = context.match(/\b(XXS|XXL|XS|XL|[2-5]XL|[3-5]XL|S|M|L)\b/i);
      const modelMatch = context.match(/\b[A-Z]{1,5}\d{2,8}\b/i);
      const colourMatch = context.match(/\b(black|white|navy|blue|red|grey|gray|green|beige|brown)\b/i);
      eanCandidates.push({
        ean,
        nearbySize: sizeMatch ? sizeMatch[0].toUpperCase() : "",
        nearbyModel: modelMatch ? modelMatch[0] : "",
        nearbyColour: colourMatch ? colourMatch[0] : "",
        context
      });
    }

    const candidates = Array.from(document.querySelectorAll("a[href],button"))
      .map(el => ({
        text: clean(el.innerText || el.getAttribute("aria-label") || el.title),
        href: el.href || el.getAttribute("data-href") || "",
        title: clean(el.title || el.getAttribute("aria-label"))
      }))
      .filter(item => /pt|sticker|label|pdf|print|download|ean/i.test(item.text + " " + item.href + " " + item.title))
      .slice(0, 60);

    // Capture visible form controls and nearby labels for safe New Carton field mapping.
    const formControls = Array.from(document.querySelectorAll("input,select,textarea,button"))
      .filter(el => {
        const rect = el.getBoundingClientRect();
        const style = getComputedStyle(el);
        return rect.width > 0 && rect.height > 0 && style.visibility !== "hidden" && style.display !== "none";
      })
      .slice(0, 100)
      .map(el => {
        const id = el.id || "";
        const name = el.getAttribute("name") || "";
        const label = id ? clean(document.querySelector('label[for="' + CSS.escape(id) + '"]')?.innerText) : "";
        const parentText = clean(el.parentElement?.innerText || "").slice(0, 180);
        return {
          tag: el.tagName.toLowerCase(),
          type: el.getAttribute("type") || "",
          id, name, label,
          placeholder: el.getAttribute("placeholder") || "",
          value: el.tagName === "BUTTON" ? clean(el.innerText) : (el.value || ""),
          options: el.tagName === "SELECT" ? Array.from(el.options).map(o => ({text: clean(o.text), value: o.value})).slice(0, 30) : [],
          nearbyText: parentText
        };
      });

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
      eanCandidates,
      candidates,
      formControls,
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