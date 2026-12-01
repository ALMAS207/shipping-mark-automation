const statusEl = document.getElementById("status");
const routeEl = document.getElementById("route");
const detailsEl = document.getElementById("details");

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
    statusEl.textContent = result && result.ok ? "Portal page detected" : "Page inspection unavailable";
    detailsEl.textContent = result && result.summary ? result.summary : "No visible page details found.";
  } catch (error) {
    statusEl.textContent = "Refresh the portal tab and try again.";
    detailsEl.textContent = String(error);
  }
}

document.getElementById("inspect").addEventListener("click", inspect);
inspect();

