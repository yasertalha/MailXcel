document.getElementById("send").addEventListener("click", processFile);

document.getElementById("stop").addEventListener("click", () => {
  chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
    chrome.tabs.sendMessage(tabs[0].id, { type: "STOP" });
  });
});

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
      const toIds = extractSAPIds([row["Reporting Manager"], row["Recruiter"]]);

      const ccIds = extractSAPIds([row["Initiator"]]);

      return {
        to: toIds.join(","),
        cc: ccIds.join(","),
        subject: `${row["Legacy Job Id"]} - React.js Developer – Available for Immediate Deployment`,
        body: row["Mail Body"] || "",
      };
    });

    document.getElementById("status").innerText = mails.length + " mails ready";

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

  let shouldStop = false;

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

  // 🔥 Reusable recipient handler
  async function fillRecipients(selector, value) {
    if (!value) return;

    const field = await wait(selector);
    field.focus();

    const recipients = value.split(",").map((r) => r.trim());

    for (let i = 0; i < recipients.length; i++) {
      if (shouldStop) return;

      const id = recipients[i];

      field.textContent = id;
      field.dispatchEvent(new InputEvent("input", { bubbles: true }));

      await wait("ul.ms-FloatingSuggestionsList-container");
      await delay(500);

      const firstSuggestion = document.querySelector(
        'ul.ms-FloatingSuggestionsList-container li button[role="option"]',
      );

      if (firstSuggestion) {
        firstSuggestion.click();
        console.log(`✅ Selected (${selector}):`, id);
      } else {
        console.log(`❌ No suggestion (${selector}):`, id);
      }

      await delay(1000);
    }
  }

  for (let i = 0; i < mails.length; i++) {
    if (shouldStop) {
      alert("🛑 Stopped after " + i + " mails");
      return;
    }

    const mail = mails[i];

    console.log(`➡️ Sending ${i + 1}/${mails.length}`);

    // STEP 1: New Email
    document.querySelector('button[aria-label="New email"]').click();
    await delay(3000);

    // STEP 2: TO
    await fillRecipients('div[aria-label="To"]', mail.to);

    // STEP 3: CC
    await fillRecipients('div[aria-label="Cc"]', mail.cc);

    // STEP 4: SUBJECT
    const subjectField = document.querySelector('input[aria-label="Subject"]');
    subjectField.value = mail.subject;
    subjectField.dispatchEvent(new Event("input", { bubbles: true }));

    await delay(1000);

    // STEP 5: BODY (preserve spacing)
    const body = document.querySelector('div[aria-label="Message body"]');

    // Convert text → proper HTML
    const formattedBody = mail.body
      .split("\n") // split lines
      .map((line) => `<div>${line || "<br>"}</div>`) // preserve empty lines
      .join("");

    body.innerHTML = formattedBody;

    // trigger input so Outlook registers change
    body.dispatchEvent(new InputEvent("input", { bubbles: true }));

    await delay(2000);

    // STEP 6: SEND
    document.querySelector('button[aria-label="Send"]').click();

    await delay(4000);
  }

  alert(`✅ Completed ${mails.length} mails`);
}
