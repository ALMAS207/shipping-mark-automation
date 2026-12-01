const statusEl = document.getElementById("status");
const routeEl = document.getElementById("route");
const detailsEl = document.getElementById("details");
const inspectButton = document.getElementById("inspect");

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
    lines.push("No readable EAN-13 text found. PDF/image sticker barcodes are not decoded in this version.");
  }
  lines.push("", "Possible PT / Sticker / PDF actions:");
  (result.candidates || []).forEach((item, index) => {
    lines.push((index + 1) + ". " + (item.text || item.title || "Link"));
    if (item.href) lines.push("   " + item.href);
  });
  lines.push("", "Visible form fields (read-only mapping):");
  (result.formControls || []).forEach((field, index) => {
    lines.push((index + 1) + ". " + field.tag + (field.type ? " [" + field.type + "]" : "") +
      " | label: " + (field.label || "—") +
      " | name: " + (field.name || "—") +
      " | id: " + (field.id || "—") +
      " | placeholder: " + (field.placeholder || "—") +
      " | value: " + (field.value || "—"));
    if (field.options?.length) lines.push("   Options: " + field.options.map(o => o.text + " [" + o.value + "]").join(", "));
    if (field.nearbyText) lines.push("   Nearby: " + field.nearbyText);
  });
  lines.push("", "Visible tables (first rows):");
  (result.tables || []).forEach(table => {
    lines.push("Table " + table.index + ":");
    (table.rows || []).forEach(row => lines.push("  " + row.join(" | ")));
  });
  lines.push("", "Visible text sample:", result.textSample || "");
  detailsEl.textContent = lines.join("\n");
}

async function inspect() {
  inspectButton.disabled = true;
  statusEl.textContent = "Inspecting portal page…";
  detailsEl.textContent = "Please wait…";
  const [tab] = await chrome.tabs.query({active: true, currentWindow: true});
  if (!tab?.id || !tab.url?.startsWith("https://supplier.tbint.app/")) {
    statusEl.textContent = "Open TB Portal in this tab first.";
    routeEl.textContent = "";
    detailsEl.textContent = "Open supplier.tbint.app, then click the extension again.";
    inspectButton.disabled = false;
    return;
  }
  routeEl.textContent = new URL(tab.url).pathname;
  try {
    const result = await chrome.tabs.sendMessage(tab.id, {type: "TB_PORTAL_INSPECT"});
    statusEl.textContent = result?.ok ? "Portal page inspected (read-only)" : "Inspection returned no data";
    renderInspection(result || {});
  } catch (error) {
    statusEl.textContent = "Could not connect to the portal page";
    detailsEl.textContent = "Please refresh the TB Portal tab (F5), wait until it finishes loading, then open this extension again.\n\nTechnical detail: " + String(error);
  } finally {
    inspectButton.disabled = false;
  }
}

inspectButton.addEventListener("click", inspect);
inspect();
