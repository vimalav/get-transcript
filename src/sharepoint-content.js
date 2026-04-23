// SharePoint content script for Teams recording pages
// Uses page bridge pattern to access SharePoint globals and API

const TO_BRIDGE = "transcript-to-bridge";
const FROM_BRIDGE = "transcript-from-bridge";

const pendingRequests = new Map();

console.log("✅ Teams Transcript Downloader: SharePoint content script loaded");

// Inject page bridge script into page context
function ensureBridgeLoaded() {
  if (document.getElementById("transcript-page-bridge")) return;

  const script = document.createElement("script");
  script.id = "transcript-page-bridge";
  script.src = chrome.runtime.getURL("src/page-bridge.js");
  (document.head || document.documentElement).appendChild(script);
  console.log("✅ Page bridge script injected");
}

// Generate unique request ID
function createRequestId() {
  return `${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

// Request transcript extraction from page bridge
function requestTranscriptExtraction(url) {
  return new Promise((resolve) => {
    const requestId = createRequestId();
    pendingRequests.set(requestId, resolve);
    window.postMessage({ source: TO_BRIDGE, requestId, url }, "*");
  });
}

// Listen for responses from page bridge
window.addEventListener("message", (event) => {
  if (event.source !== window || event.data?.source !== FROM_BRIDGE) return;

  const resolve = pendingRequests.get(event.data.requestId);
  if (!resolve) return;

  pendingRequests.delete(event.data.requestId);
  resolve(event.data.payload);
});

// Listen for messages from popup
chrome.runtime.onMessage.addListener((request, sender, sendResponse) => {
  if (request.action === "checkTranscriptAvailability") {
    const available = isTeamsRecordingPage();
    sendResponse({ available });
  } else if (request.action === "getTranscript") {
    // Extract transcript asynchronously
    extractTranscriptForPopup()
      .then((data) => {
        sendResponse({
          success: true,
          data: data,
          hasTranscript: data.messages.length > 0,
        });
      })
      .catch((error) => {
        console.error("Error extracting transcript:", error);
        sendResponse({
          success: false,
          error: error.message,
        });
      });
    return true; // Keep message channel open for async response
  }
  return true;
});

// Extract transcript for popup (async)
async function extractTranscriptForPopup() {
  try {
    console.log("🔄 Extracting transcript for popup...");

    // Request transcript from page bridge
    const result = await requestTranscriptExtraction(window.location.href);

    if (result.type === "TRANSCRIPT_FOUND") {
      console.log(
        `✅ Found transcript with ${result.data?.entries?.length || result.data?.value?.length || 0} entries`,
      );

      // Format transcript data
      const transcriptData = formatTranscriptData(result);
      return transcriptData;
    } else if (result.type === "TRANSCRIPT_NOT_FOUND") {
      throw new Error(
        result.detail || "No transcript available for this recording",
      );
    } else if (result.type === "TRANSCRIPT_ERROR") {
      throw new Error(result.detail || "Failed to extract transcript");
    } else {
      throw new Error("Unknown response type from page bridge");
    }
  } catch (error) {
    console.error("❌ Error in extractTranscriptForPopup:", error);
    throw error;
  }
}

// Check if current page is a Teams recording
function isTeamsRecordingPage() {
  const url = window.location.href;
  const path = window.location.pathname.toLowerCase();
  const title = document.title.toLowerCase();

  return (
    url.includes("sharepoint.com") &&
    (path.includes("stream.aspx") ||
      path.includes("/recording") ||
      title.includes("meeting transcript"))
  );
}

// Create download button styled as SharePoint command bar item
function createDownloadButton() {
  const item = document.createElement("div");
  item.className = "ms-OverflowSet-item item-71";
  item.id = "transcript-download-item";
  item.setAttribute("role", "none");

  const button = document.createElement("button");
  button.type = "button";
  button.role = "button";
  button.id = "transcript-download-btn";
  button.className = "ms-Button ms-Button--commandBar ms-CommandBarItem-link";
  button.setAttribute("aria-label", "Download transcript");
  button.setAttribute("aria-disabled", "false");
  button.setAttribute("tabindex", "0");

  const flex = document.createElement("span");
  flex.className = "ms-Button-flexContainer flexContainer-74";

  const icon = document.createElement("i");
  icon.setAttribute("data-icon-name", "Download");
  icon.setAttribute("aria-hidden", "true");
  icon.className = "ms-Icon root-32 css-81 ms-Button-icon icon-343";
  icon.textContent = "";

  const textWrap = document.createElement("span");
  textWrap.className = "ms-Button-textContainer textContainer-75";
  const label = document.createElement("span");
  label.className = "ms-Button-label";
  label.textContent = "Download Transcript";
  textWrap.appendChild(label);

  flex.appendChild(icon);
  flex.appendChild(textWrap);
  button.appendChild(flex);
  item.appendChild(button);

  button.addEventListener("click", handleDownloadClick);

  return item;
}

// Handle download button click
async function handleDownloadClick(event) {
  event.preventDefault();
  event.stopPropagation();

  const button = event.currentTarget;
  const originalHTML = button.innerHTML;

  // Show loading state
  button.disabled = true;
  button.innerHTML = `
    <span class="ms-Button-flexContainer flexContainer-74">
      <i class="ms-Icon ms-Button-icon icon-343" style="animation: spin 1s linear infinite;">⟳</i>
      <span class="ms-Button-textContainer textContainer-75">
        <span class="ms-Button-label">Extracting...</span>
      </span>
    </span>
  `;

  try {
    console.log("🔄 Requesting transcript extraction...");

    // Request transcript from page bridge
    const result = await requestTranscriptExtraction(window.location.href);

    console.log("📥 Received result:", result.type);

    if (result.type === "TRANSCRIPT_FOUND") {
      console.log(
        `✅ Found transcript with ${result.data?.entries?.length || result.data?.value?.length || 0} entries`,
      );

      // Format transcript data
      const transcriptData = formatTranscriptData(result);

      // Download as Markdown
      downloadTranscript(transcriptData);

      // Show success
      button.innerHTML = `
        <span class="ms-Button-flexContainer flexContainer-74">
          <i class="ms-Icon ms-Button-icon icon-343">✓</i>
          <span class="ms-Button-textContainer textContainer-75">
            <span class="ms-Button-label">Downloaded!</span>
          </span>
        </span>
      `;

      setTimeout(() => {
        button.innerHTML = originalHTML;
        button.disabled = false;
      }, 2000);
    } else if (result.type === "TRANSCRIPT_NOT_FOUND") {
      throw new Error(
        result.detail || "No transcript available for this recording",
      );
    } else if (result.type === "TRANSCRIPT_ERROR") {
      throw new Error(result.detail || "Failed to extract transcript");
    }
  } catch (error) {
    console.error("❌ Error downloading transcript:", error);

    // Show error
    button.innerHTML = `
      <span class="ms-Button-flexContainer flexContainer-74">
        <i class="ms-Icon ms-Button-icon icon-343">✗</i>
        <span class="ms-Button-textContainer textContainer-75">
          <span class="ms-Button-label">Error</span>
        </span>
      </span>
    `;

    alert(
      "❌ Transcript Download Failed\n\n" +
        error.message +
        "\n\nTroubleshooting:\n" +
        "1. Make sure you're on a SharePoint recording page\n" +
        "2. Ensure the recording has a transcript\n" +
        "3. Try refreshing the page\n" +
        "4. Check browser console (F12) for details",
    );

    setTimeout(() => {
      button.innerHTML = originalHTML;
      button.disabled = false;
    }, 3000);
  }
}

// Format transcript data from API response
function formatTranscriptData(result) {
  const entries = result.data?.entries || result.data?.value || [];

  const participantsSet = new Set();
  const messages = [];

  // Process each entry
  entries.forEach((entry) => {
    const speaker =
      entry.speakerDisplayName || entry.speaker || "Unknown Speaker";
    const timestamp = formatTimestamp(entry.startOffset || entry.offset || 0);
    const text = entry.text || entry.content || "";

    if (text.trim()) {
      participantsSet.add(speaker);
      messages.push({
        timestamp,
        speaker,
        text: text.trim(),
      });
    }
  });

  // Convert Set to Array for Chrome message passing (Sets don't serialize properly)
  const transcriptData = {
    meetingTitle: result.meetingTitle || "Meeting Transcript",
    startTime: parseScheduledStart(result.scheduledStart),
    participants: Array.from(participantsSet),
    messages: messages,
  };

  return transcriptData;
}

// Parse scheduled start time from format YYYYMMDD_HHMMSS
function parseScheduledStart(scheduledStart) {
  if (!scheduledStart) return new Date();

  const match = String(scheduledStart).match(
    /(\d{4})(\d{2})(\d{2})_(\d{2})(\d{2})(\d{2})/,
  );
  if (match) {
    const [, year, month, day, hour, minute, second] = match;
    return new Date(year, month - 1, day, hour, minute, second);
  }

  return new Date();
}

// Format timestamp from various formats (ticks, milliseconds, seconds, or time string)
function formatTimestamp(value) {
  if (typeof value === "string" && value.includes(":")) {
    return value.split(".")[0]; // Already formatted
  }

  if (typeof value === "number") {
    let seconds = value;

    // Convert from ticks (100-nanosecond intervals)
    if (value > 1e12) {
      seconds = value / 1e7;
    }
    // Convert from milliseconds
    else if (value > 1e6) {
      seconds = value / 1000;
    }

    const hours = Math.floor(seconds / 3600);
    const minutes = Math.floor((seconds % 3600) / 60);
    const secs = Math.floor(seconds % 60);

    return `${String(hours).padStart(2, "0")}:${String(minutes).padStart(2, "0")}:${String(secs).padStart(2, "0")}`;
  }

  return "00:00:00";
}

// Download transcript as Markdown file
function downloadTranscript(transcriptData) {
  const markdown = formatAsMarkdown(transcriptData);
  const blob = new Blob([markdown], { type: "text/markdown" });
  const url = URL.createObjectURL(blob);

  const filename = `${transcriptData.meetingTitle.replace(/[^a-z0-9]/gi, "_")}_transcript.md`;

  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);

  console.log(`✅ Downloaded: ${filename}`);
}

// Format transcript as Markdown
function formatAsMarkdown(transcriptData) {
  const lines = [];

  // Title
  lines.push(`# ${transcriptData.meetingTitle}`);
  lines.push("");

  // Date
  const dateStr = transcriptData.startTime.toLocaleString();
  lines.push(`**Date:** ${dateStr}`);
  lines.push("");

  // Participants
  lines.push(
    `**Participants:** ${Array.from(transcriptData.participants).join(", ")}`,
  );
  lines.push("");
  lines.push("---");
  lines.push("");

  // Transcript
  lines.push("## Transcript");
  lines.push("");

  transcriptData.messages.forEach((msg) => {
    lines.push(`**[${msg.timestamp}] ${msg.speaker}:**`);
    lines.push(msg.text);
    lines.push("");
  });

  return lines.join("\n");
}

// Inject download button into SharePoint UI
function injectDownloadButton() {
  if (document.getElementById("transcript-download-item")) {
    return; // Already injected
  }

  // Find native download button
  const nativeButton = document.getElementById("downloadTranscript");
  if (!nativeButton) {
    return; // Native button not found yet
  }

  const nativeItem = nativeButton.closest(".ms-OverflowSet-item");
  if (!nativeItem || !nativeItem.parentElement) {
    return;
  }

  // Hide the native download button
  nativeItem.style.display = "none";

  // Create and inject our button in its place
  const customItem = createDownloadButton();
  nativeItem.insertAdjacentElement("afterend", customItem);

  console.log("✅ Download button injected and native button hidden");
}

// Monitor for UI changes and inject button
function monitorForChanges() {
  const observer = new MutationObserver(() => {
    if (isTeamsRecordingPage()) {
      injectDownloadButton();
    }
  });

  observer.observe(document.documentElement, {
    childList: true,
    subtree: true,
  });
}

// Initialize
function init() {
  ensureBridgeLoaded();

  if (isTeamsRecordingPage()) {
    console.log("✅ Teams recording page detected");
    injectDownloadButton();
    monitorForChanges();
  }
}

// Start when DOM is ready
if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", init);
} else {
  init();
}

// Add CSS for spinner animation
const style = document.createElement("style");
style.textContent = `
  @keyframes spin {
    from { transform: rotate(0deg); }
    to { transform: rotate(360deg); }
  }
`;
document.head.appendChild(style);

// Made with Bob
