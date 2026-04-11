chrome.action.onClicked.addListener((tab) => {
  if (!tab.url || !tab.url.includes("outlook")) {
    console.log("❌ Not an Outlook tab");
    return;
  }

  // Inject script directly into page
  chrome.scripting.executeScript({
    target: { tabId: tab.id },
    func: clickNewMail,
  });
});

// This runs inside Outlook page
function clickNewMail() {
  console.log("🚀 Trying to click New Email");

  const btn = document.querySelector('button[aria-label="New email"]');

  if (btn) {
    btn.click();
    console.log("✅ Clicked New Email");
  } else {
    console.log("❌ New Email button not found");
  }
}
