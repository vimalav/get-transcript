// Simplified popup script for transcript download
let currentTranscriptData = null;
let selectedFormat = "md";

// Initialize popup
document.addEventListener("DOMContentLoaded", () => {
  initializeFormatSelectors();
  checkTranscriptAvailability();
  setupEventListeners();
});

// Setup event listeners
function setupEventListeners() {
  document
    .getElementById("downloadBtn")
    .addEventListener("click", downloadTranscript);
  document
    .getElementById("copyBtn")
    .addEventListener("click", copyTranscriptToClipboard);
  document
    .getElementById("refreshBtn")
    .addEventListener("click", refreshTranscript);
}

// Initialize format selectors
function initializeFormatSelectors() {
  const formatOptions = document.querySelectorAll(".format-option");
  formatOptions.forEach((option) => {
    option.addEventListener("click", () => {
      formatOptions.forEach((opt) => opt.classList.remove("selected"));
      option.classList.add("selected");
      selectedFormat = option.dataset.format;
    });
  });
}

// Check transcript availability
async function checkTranscriptAvailability() {
  try {
    const [tab] = await chrome.tabs.query({
      active: true,
      currentWindow: true,
    });

    if (!tab || !tab.url) {
      showStatus("error", "❌", "Please open a Teams meeting or recording");
      return;
    }

    const isTeams = tab.url.includes("teams.microsoft.com");
    const isSharePoint = tab.url.includes("sharepoint.com");

    if (!isTeams && !isSharePoint) {
      showStatus(
        "warning",
        "⚠️",
        "Please open a Teams meeting or SharePoint recording",
      );
      return;
    }

    showStatus("info", "ℹ️", "Checking for transcript...");

    chrome.tabs.sendMessage(
      tab.id,
      { action: "checkTranscriptAvailability" },
      (response) => {
        if (chrome.runtime.lastError) {
          showStatus("warning", "⚠️", "Please refresh the page and try again");
          return;
        }

        if (response && response.available) {
          extractTranscript();
        } else {
          showStatus(
            "warning",
            "⚠️",
            "No transcript detected. Enable captions in the meeting.",
          );
        }
      },
    );
  } catch (error) {
    console.error("Error checking transcript:", error);
    showStatus("error", "❌", "Error checking transcript availability");
  }
}

// Extract transcript
async function extractTranscript() {
  try {
    showLoading(true);

    const [tab] = await chrome.tabs.query({
      active: true,
      currentWindow: true,
    });

    chrome.tabs.sendMessage(tab.id, { action: "getTranscript" }, (response) => {
      showLoading(false);

      if (chrome.runtime.lastError) {
        showStatus("error", "❌", "Failed to extract transcript");
        return;
      }

      if (response && response.success) {
        currentTranscriptData = response.data;

        if (response.hasTranscript && response.data.messages.length > 0) {
          displayTranscriptInfo(response.data);
          showStatus("success", "✅", "Transcript extracted successfully!");
          document.getElementById("downloadBtn").disabled = false;
          document.getElementById("copyBtn").disabled = false;
        } else {
          showStatus("warning", "⚠️", "No transcript content found");
        }
      }
    });
  } catch (error) {
    showLoading(false);
    console.error("Error extracting transcript:", error);
    showStatus("error", "❌", "Error extracting transcript");
  }
}

// Display transcript info
function displayTranscriptInfo(data) {
  const infoDiv = document.getElementById("transcriptInfo");
  infoDiv.style.display = "block";

  document.getElementById("messageCount").textContent = data.messages.length;
  document.getElementById("participantCount").textContent =
    data.participants.length || data.participants.size || 0;
}

// Copy transcript to clipboard
async function copyTranscriptToClipboard() {
  if (!currentTranscriptData) {
    showStatus("error", "❌", "No transcript data available");
    return;
  }

  try {
    // Format transcript based on selected format
    let content;
    if (selectedFormat === "md") {
      content = formatTranscriptAsMarkdown(currentTranscriptData);
    } else if (selectedFormat === "txt") {
      content = formatTranscriptAsText(currentTranscriptData);
    } else if (selectedFormat === "json") {
      content = JSON.stringify(currentTranscriptData, null, 2);
    }

    // Prepend "Transcript" to the content
    const finalContent = "Transcript\n\n" + content;

    await navigator.clipboard.writeText(finalContent);

    const btn = document.getElementById("copyBtn");
    const originalText = btn.textContent;
    btn.textContent = "✅ Copied!";
    showStatus("success", "✅", "Transcript copied to clipboard!");

    setTimeout(() => {
      btn.textContent = originalText;
    }, 2000);
  } catch (error) {
    console.error("Error copying to clipboard:", error);
    showStatus("error", "❌", "Failed to copy to clipboard");
  }
}

// Format transcript as Markdown (for clipboard)
function formatTranscriptAsMarkdown(data) {
  const { meetingTitle, startTime, participants, messages } = data;

  let md = `# ${meetingTitle}\n\n`;
  md += `**Date:** ${new Date(startTime).toLocaleString()}\n\n`;

  if (participants && participants.size > 0) {
    md += `## Participants\n\n`;
    Array.from(participants).forEach((participant) => {
      md += `- ${participant}\n`;
    });
    md += `\n`;
  }

  md += `## Transcript\n\n`;

  if (messages && messages.length > 0) {
    messages.forEach((msg) => {
      md += `**[${msg.timestamp}] ${msg.speaker}:**\n`;
      md += `${msg.text}\n\n`;
    });
  }

  return md;
}

// Format transcript as Text (for clipboard)
function formatTranscriptAsText(data) {
  const { meetingTitle, startTime, participants, messages } = data;

  let text = `${meetingTitle}\n`;
  text += `${"=".repeat(meetingTitle.length)}\n\n`;
  text += `Date: ${new Date(startTime).toLocaleString()}\n\n`;

  if (participants && participants.size > 0) {
    text += `Participants:\n`;
    Array.from(participants).forEach((participant) => {
      text += `  - ${participant}\n`;
    });
    text += `\n`;
  }

  text += `Transcript:\n`;
  text += `${"=".repeat(11)}\n\n`;

  if (messages && messages.length > 0) {
    messages.forEach((msg) => {
      text += `[${msg.timestamp}] ${msg.speaker}:\n`;
      text += `${msg.text}\n\n`;
    });
  }

  return text;
}

// Download transcript
async function downloadTranscript() {
  if (!currentTranscriptData) {
    showStatus("error", "❌", "No transcript data available");
    return;
  }

  try {
    showStatus("info", "⬇️", "Preparing download...");

    chrome.runtime.sendMessage(
      {
        action: "downloadTranscript",
        data: currentTranscriptData,
        format: selectedFormat,
      },
      (response) => {
        if (response && response.success) {
          showStatus(
            "success",
            "✅",
            `Downloading as ${selectedFormat.toUpperCase()}...`,
          );
          setTimeout(() => window.close(), 1500);
        } else {
          showStatus("error", "❌", "Download failed");
        }
      },
    );
  } catch (error) {
    console.error("Error downloading transcript:", error);
    showStatus("error", "❌", "Error downloading transcript");
  }
}

// Refresh transcript
function refreshTranscript() {
  currentTranscriptData = null;
  document.getElementById("downloadBtn").disabled = true;
  document.getElementById("copyBtn").disabled = true;
  document.getElementById("transcriptInfo").style.display = "none";
  checkTranscriptAvailability();
}

// Show status
function showStatus(type, icon, message) {
  const statusDiv = document.getElementById("status");
  const statusText = document.getElementById("statusText");

  statusDiv.className = `status ${type}`;
  statusDiv.querySelector("span").textContent = icon;
  statusText.textContent = message;
}

// Show/hide loading
function showLoading(show) {
  const loadingDiv = document.getElementById("loading");
  const downloadBtn = document.getElementById("downloadBtn");
  const refreshBtn = document.getElementById("refreshBtn");

  if (show) {
    loadingDiv.classList.add("active");
    downloadBtn.disabled = true;
    refreshBtn.disabled = true;
  } else {
    loadingDiv.classList.remove("active");
    refreshBtn.disabled = false;
  }
}

// Made with Bob
