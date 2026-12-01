const statusEl = document.getElementById("status");
const routeEl = document.getElementById("route");
const detailsEl = document.getElementById("details");

function renderInspection(result) {
  const lines = [
    "Page: " + (result.title || "TB Portal"),
    "Route: " + (result.route || ""),
    "Detected fields: " + ((result.labels || []).join(", ") || "none"),
    "",
    "EAN-13 values visible as page text:"
  ];
  if (result.eanCandidates?.length) {
    result.eanCandidates.forEach((item, index) => {
      lines.push((index + 1) + ". " + item.ean +
        (item.nearbyModel ? " | Model: " + item.nearbyModel : "") +
        (item.nearbyColour ? " | Colour: " + item.nearbyColour : "") +
        (item.nearbySize ? " | Size: " + item.nearbySize : ""));
      lines.push("   Context: " + item.context);
    });
  } else {
    lines.push("No readable EAN-13 text found. If the sticker is shown as a PDF/image, the browser may not expose its barcode text to this read-only inspector.");
  }
  lines.push("", "Possible PT / Sticker / PDF actions:");
  if (result.candidates?.length) {
    result.candidates.forEach((item, index) => {
      lines.push((index + 1) + ". " + (item.text || item.title || "Link"));
      if (item.href) lines.push("   " + item.href);
    });
  } else {
    lines.push("No matching visible links or buttons found.");
  }
  lines.push("", "Visible tables (first rows):");
  if (result.tables?.length) {
    result.tables.forEach(table => {
      lines.push("Table " + table.index + ":");
      (table.rows || []).forEach(row => lines.push("  " + row.join(" | ")));
    });
  } else {
    lines.push("No HTML tables detected on this page.");
  }
  lines.push("", "Visible text sample:", result.textSample || "");
  detailsEl.textContent = lines.join("\n");
}

async function inspect() {
  const [tab] = await chrome.tabs.query({active: true, currentWindow: true});
  if (!tab || !tab.id || !tab.url || !tab.url.startsWith("https://supplier.tbint.app/")) {
    statusEl.textContent = "Open supplier.tbint.app in this tab first.";
    routeEl.textContent = "";
    detailsEl.textContent = "The extension only runs on the TB International Portal.";
    return;
  }
  routeEl.textContent = new URL(tab.url).pathname;
  try {
    const result = await chrome.tabs.sendMessage(tab.id, {type: "TB_PORTAL_INSPECT"});
    statusEl.textContent = result && result.ok ? "Portal page inspected (read-only)" : "Page inspection unavailable";
    renderInspection(result || {});
  } catch (error) {
    statusEl.textContent = "Refresh the portal tab and try again.";
    detailsEl.textContent = String(error);
  }
}

document.getElementById("inspect").addEventListener("click", inspect);
inspect();