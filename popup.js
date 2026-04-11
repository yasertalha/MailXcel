document.getElementById("send").addEventListener("click", processFile);

function processFile() {
  const file = document.getElementById("file").files[0];

  if (!file) {
    alert("Please upload Excel file");
    return;
  }

  const reader = new FileReader();

  reader.onload = (e) => {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(sheet);

    const mails = json.map((row) => {
      const recipients = extractSAPIds([
        row["Reporting Manager"],
        row["Recruiter"],
        row["Initiator"],
      ]);

      return {
        to: recipients.join(","), // comma format (we'll handle inside)
        subject: `${row["Legacy Job Id"]} - React.js Developer - Available for Immediate Deployment`,
        body: row["Mail Body"],
      };
    });

    document.getElementById("status").innerText =
      `set back and rest you ${mails.length} mails is in progress ... `;

    startAutomation(mails);
  };

  reader.readAsArrayBuffer(file);
}

// 🔥 Extract SAP IDs
function extractSAPIds(values) {
  let ids = [];

  values.forEach((val) => {
    if (!val) return;

    const matches = val.toString().match(/\d+/g);
    if (matches) ids.push(...matches);
  });

  return [...new Set(ids)];
}

// 🚀 Trigger Outlook automation
function startAutomation(mails) {
  chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
    const tab = tabs[0];

    if (!tab.url.includes("outlook")) {
      alert("Please open Outlook tab");
      return;
    }

    chrome.scripting.executeScript({
      target: { tabId: tab.id },
      func: runBulkAutomation,
      args: [mails],
    });
  });
}

// 🔥 Runs inside Outlook
async function runBulkAutomation(mails) {
  console.log("🚀 Bulk automation started");

  let shouldStop = false; // ✅ MUST be inside

  // ✅ LISTENER MUST BE HERE (inside page context)
  chrome.runtime.onMessage.addListener((msg) => {
    if (msg.type === "STOP") {
      shouldStop = true;
      console.log("🛑 Stop requested");
    }
  });

  function delay(ms) {
    return new Promise((r) => setTimeout(r, ms));
  }

  function wait(selector) {
    return new Promise((resolve) => {
      let el = document.querySelector(selector);
      if (el) return resolve(el);

      const observer = new MutationObserver(() => {
        let el = document.querySelector(selector);
        if (el) {
          resolve(el);
          observer.disconnect();
        }
      });

      observer.observe(document.body, {
        childList: true,
        subtree: true,
      });
    });
  }

  for (let i = 0; i < mails.length; i++) {
    if (shouldStop) {
      console.log("🛑 Stopped by user");
      alert("Stopped after " + i + " mails");
      return;
    }

    const mail = mails[i];

    console.log(`➡️ Sending ${i + 1}/${mails.length}`);

    // STEP 1: New Email
    document.querySelector('button[aria-label="New email"]').click();
    await delay(3000);

    // STEP 2: TO
    const toField = await wait('div[aria-label="To"]');
    toField.focus();

    const recipients = mail.to.split(",").map((r) => r.trim());

    for (let j = 0; j < recipients.length; j++) {
      if (shouldStop) {
        console.log("🛑 Stopped during recipients");
        return;
      }

      const id = recipients[j];

      toField.textContent = id;
      toField.dispatchEvent(new InputEvent("input", { bubbles: true }));

      await wait("ul.ms-FloatingSuggestionsList-container");
      await delay(500);

      const firstSuggestion = document.querySelector(
        'ul.ms-FloatingSuggestionsList-container li button[role="option"]',
      );

      if (firstSuggestion) firstSuggestion.click();

      await delay(1000);
    }

    // SUBJECT
    const subjectField = document.querySelector('input[aria-label="Subject"]');
    subjectField.value = mail.subject;
    subjectField.dispatchEvent(new Event("input", { bubbles: true }));

    await delay(1000);

    // BODY
    const body = document.querySelector('div[aria-label="Message body"]');
    console.log("body : ", mail);

    body.innerHTML = mail.body;

    await delay(2000);

    // SEND
    document.querySelector('button[aria-label="Send"]').click();

    await delay(4000);
  }

  alert(`✅ Completed ${mails.length} mails`);
}
