let excelData = [];
let headers = [];
let attachments = [];
let defaultToList = ["Recruiter", "Initiator", "Reporting Manager"];
const fileInput = document.getElementById("file");
const toDropdown = document.getElementById("toDropdown");
const ccDropdown = document.getElementById("ccDropdown");
const startBtn = document.getElementById("send");
const closeBtn = document.getElementById("close");
// const attachmentInput = document.getElementById("attachments");

// startBtn.disabled = true;

// 📂 Upload Excel
fileInput.addEventListener("change", handleFile);

function handleFile(e) {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();

  reader.onload = (evt) => {
    const data = new Uint8Array(evt.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];

    excelData = XLSX.utils.sheet_to_json(sheet, { defval: "" });
    headers = Object.keys(excelData[0] || {});

    renderDropdowns();
  };

  reader.readAsArrayBuffer(file);
}

// 🎯 Render dropdowns
function renderDropdowns() {
  renderOptions(toDropdown, "to", defaultToList);
  // renderOptions(ccDropdown, "cc");
}

// 🔘 Render checkbox options
function renderOptions(container, type, checkedList) {
  container.innerHTML = "";

  headers.forEach((header) => {
    const label = document.createElement("label");
    label.style.display = "block";

    const input = document.createElement("input");
    input.type = "checkbox";
    input.value = header;
    input.dataset.type = type;
    input.checked = checkedList.includes(header) ? true : false;

    input.addEventListener("change", handleSelection);

    label.appendChild(input);
    label.appendChild(document.createTextNode(" " + header));

    container.appendChild(label);
  });
}

// 🔥 Selection logic
function handleSelection() {
  const selectedTo = getSelected("to");
  const selectedCC = getSelected("cc");

  startBtn.disabled = selectedTo.length === 0;

  // Prevent overlap
  document.querySelectorAll("#ccDropdown input").forEach((cb) => {
    cb.disabled = selectedTo.includes(cb.value);
  });

  document.querySelectorAll("#toDropdown input").forEach((cb) => {
    cb.disabled = selectedCC.includes(cb.value);
  });
}

// 🧠 Get selected
function getSelected(type) {
  return Array.from(
    document.querySelectorAll(`input[data-type="${type}"]:checked`),
  ).map((el) => el.value);
}
// 🚀 Close automation
closeBtn.addEventListener("click", () => {
  window.close();
});
// 🚀 Start automation
startBtn.addEventListener("click", () => {
  const toFields = getSelected("to");
  const ccFields = getSelected("cc");

  if (toFields.length === 0) {
    alert("Select at least one TO column");
    return;
  }

  const mails = excelData.map((row) => {
    const toIds = extractSAPIds(toFields.map((f) => row[f]));
    const ccIds = extractSAPIds(ccFields.map((f) => row[f]));

    return {
      to: toIds.join(","),
      cc: ccIds.join(","),
      subject: `${row["Legacy Job Id"]} - React.js Developer - Available for Immediate Deployment`,
      body: row["Mail Body"] || "",
      // attachments: attachments,
      jobId: row["Legacy Job Id"],
    };
  });

  startAutomation(mails);

  // 🔥 CLOSE POPUP (IMPORTANT)
  window.close();
});

// Attachment
// attachmentInput.addEventListener("change", handleAttachments);

// function handleAttachments(e) {
//   const files = Array.from(e.target.files);

//   attachments = [];

//   files.forEach((file) => {
//     const reader = new FileReader();

//     reader.onload = (evt) => {
//       attachments.push({
//         name: file.name,
//         data: evt.target.result.split(",")[1], // base64 only
//         type: file.type,
//       });
//     };

//     reader.readAsDataURL(file);
//   });
// }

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

// 🚀 Inject into Outlook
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

//
// 🔥 MAIN AUTOMATION (RUNS INSIDE OUTLOOK)
//
async function runBulkAutomation(mails) {
  function delay(ms) {
    return new Promise((r) => setTimeout(r, ms));
  }

  function wait(selector) {
    return new Promise((resolve) => {
      let el = document.querySelector(selector);
      if (el) return resolve(el);

      const obs = new MutationObserver(() => {
        let el = document.querySelector(selector);
        if (el) {
          resolve(el);
          obs.disconnect();
        }
      });

      obs.observe(document.body, { childList: true, subtree: true });
    });
  }

  // 🔥 FULL SCREEN OVERLAY
  function createOverlay() {
    const overlay = document.createElement("div");
    overlay.id = "bulk-mail-overlay";

    overlay.style.position = "fixed";
    overlay.style.top = "0";
    overlay.style.left = "0";
    overlay.style.width = "100%";
    overlay.style.height = "100%";
    overlay.style.background = "rgba(0,0,0,0.6)";
    overlay.style.zIndex = "999999";
    overlay.style.display = "flex";
    overlay.style.alignItems = "center";
    overlay.style.justifyContent = "center";

    overlay.innerHTML = `
      <div style="
        width:400px;
        background:#fff;
        padding:20px;
        border-radius:10px;
        text-align:center;
      ">
        <h3>Sending Emails...</h3>

        <div style="background:#eee;height:20px;border-radius:6px;overflow:hidden;">
          <div id="overlayProgressBar" style="
            height:100%;
            width:0%;
            background:#4caf50;
            transition:width 0.3s;
          "></div>
        </div>

        <div id="overlayProgressText" style="margin-top:10px;">0%</div>
      </div>
    `;

    document.body.appendChild(overlay);
  }

  function updateOverlay(current, total) {
    const percent = Math.round((current / total) * 100);

    const bar = document.getElementById("overlayProgressBar");
    const text = document.getElementById("overlayProgressText");

    if (bar) bar.style.width = percent + "%";
    if (text) text.innerText = percent + "%";

    if (percent === 100 && text) {
      text.innerText = "100% Completed";
    }
  }

  async function fillRecipients(selector, value) {
    if (!value) return;

    const field = await wait(selector);
    field.focus();

    const recipients = value.split(",").map((r) => r.trim());

    for (let id of recipients) {
      // Type SAP ID
      field.textContent = id;
      field.dispatchEvent(new InputEvent("input", { bubbles: true }));

      // Wait for suggestions (short wait)
      await delay(800);

      const suggestion = document.querySelector(
        'ul.ms-FloatingSuggestionsList-container li button[role="option"]',
      );

      if (suggestion) {
        suggestion.click();
        console.log("✅ Selected:", id);
      } else {
        console.log("❌ No suggestion:", id);

        // 🔥 CLEAR invalid typed text
        field.textContent = "";
        field.dispatchEvent(new InputEvent("input", { bubbles: true }));
      }

      await delay(800);

      // 🔥 REMOVE INVALID PILLS
      removeInvalidPills(field);

      await delay(500);
    }
  }

  function removeInvalidPills(container) {
    const invalidPills = container.querySelectorAll(".invalidPill-264");

    invalidPills.forEach((pill) => {
      const removeBtn = pill.querySelector("#removeButton");

      if (removeBtn) {
        removeBtn.click();
        console.log("🗑 Removed invalid pill");
      }
    });
  }

  // 🚀 START
  createOverlay();

  for (let i = 0; i < mails.length; i++) {
    const mail = mails[i];

    updateOverlay(i, mails.length);
    const newMailBtn =
      document.querySelector('button[aria-label="New email"]') ||
      document.querySelector('button[aria-label="New mail"]');
    newMailBtn.click();
    await delay(3000);

    await fillRecipients('div[aria-label="To"]', mail.to);
    await fillRecipients('div[aria-label="Cc"]', mail.cc);

    const subject = document.querySelector('input[aria-label="Subject"]');
    subject.value = mail.subject;
    subject.dispatchEvent(new Event("input", { bubbles: true }));

    const body = document.querySelector('div[aria-label="Message body"]');

    const formatted = mail.body
      .split("\n")
      .map((line) => `<div>${line || "<br>"}</div>`)
      .join("");
    const STATIC_BODY_HTML = `
  <div>Dear Recruiter,</div>
  <div><br></div>

  <div>
    Application for Job ID = ${mail.jobId}
  </div>
  <div><br></div>
  
  <div>
    File :
    <a href="https://hclo365-my.sharepoint.com/:b:/g/personal/syedyasermoha_musht_hcltech_com/IQA0AzVLfyDhT5a5c2MMiGw4AZWTIK9Q3tjv_knmofVq_FM?e=Mi1yIa" target="_blank">Resume</a>
  </div>
  <div><br></div>

  <div>
    I am <b>Syed Yaser Mohasin</b>, a Senior Software Engineer with 6+ years of experience in building scalable and high-performance web applications using React.js, Redux, TypeScript, and modern JavaScript.
  </div>
  <div><br></div>

  <div>
    I have worked on developing complex UI systems, optimizing application performance, and enhancing user experience for enterprise-level applications.
  </div>
  <div><br></div>

  <div>
    Please find my resume attached for your review. I would be happy to discuss how my experience aligns with your requirements.
  </div>
  <div><br></div>



  <div>Best regards,</div>
  <div>Syed Yaser Mohasin</div>
  <div>Phone & WhatsApp: +91-8015665499</div>
`;
    body.innerHTML = STATIC_BODY_HTML;
    body.dispatchEvent(new InputEvent("input", { bubbles: true }));

    await delay(2000);

    document.querySelector('button[aria-label="Send"]').click();

    await delay(4000);

    updateOverlay(i + 1, mails.length);
  }

  setTimeout(() => {
    document.getElementById("bulk-mail-overlay")?.remove();
  }, 2000);
}
