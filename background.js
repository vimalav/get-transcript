// Background service worker for Teams Transcript Downloader
console.log("Teams Transcript Downloader: Background service worker loaded");

// Store intercepted transcript data (currently unused - DOM extraction is preferred)
let interceptedTranscripts = new Map();

// Note: webRequest API is commented out as it's not essential for this extension
// The extension extracts transcripts directly from the DOM instead
// Uncomment and add proper Manifest V3 permissions if network interception is needed

// // Listen for web requests to intercept transcript API calls
// chrome.webRequest.onBeforeRequest.addListener(
//   (details) => {
//     if (
//       details.url.includes("transcript") ||
//       details.url.includes("caption") ||
//       details.url.includes("meeting-transcript")
//     ) {
//       console.log("Intercepted potential transcript API call:", details.url);
//
//       // Store the request details
//       chrome.storage.local.set({
//         lastTranscriptRequest: {
//           url: details.url,
//           timestamp: Date.now(),
//           tabId: details.tabId,
//         },
//       });
//     }
//   },
//   {
//     urls: ["https://teams.microsoft.com/*", "https://*.teams.microsoft.com/*"],
//   },
// );
//
// // Listen for completed requests to capture response data
// chrome.webRequest.onCompleted.addListener(
//   (details) => {
//     if (details.url.includes("transcript") || details.url.includes("caption")) {
//       console.log("Transcript API call completed:", details.url);
//
//       // Notify content script that transcript data might be available
//       chrome.tabs
//         .sendMessage(details.tabId, {
//           action: "transcriptApiCompleted",
//           url: details.url,
//         })
//         .catch((err) => {
//           // Tab might not have content script loaded yet
//           console.log("Could not notify tab:", err);
//         });
//     }
//   },
//   {
//     urls: ["https://teams.microsoft.com/*", "https://*.teams.microsoft.com/*"],
//   },
// );

// Handle messages from content script and popup
chrome.runtime.onMessage.addListener((request, sender, sendResponse) => {
  if (request.action === "downloadTranscript") {
    downloadTranscript(request.data, request.format || "md");
    sendResponse({ success: true });
  } else if (request.action === "getInterceptedData") {
    chrome.storage.local.get(["lastTranscriptRequest"], (result) => {
      sendResponse({ data: result.lastTranscriptRequest });
    });
    return true; // Keep channel open for async response
  }
  return true;
});

// Download transcript as file
function downloadTranscript(transcriptData, format) {
  let content, filename, mimeType;

  if (format === "md") {
    content = formatAsMarkdown(transcriptData);
    filename = generateFilename(transcriptData.meetingTitle, "md");
    mimeType = "text/markdown";
  } else if (format === "txt") {
    content = formatAsText(transcriptData);
    filename = generateFilename(transcriptData.meetingTitle, "txt");
    mimeType = "text/plain";
  } else if (format === "json") {
    content = JSON.stringify(transcriptData, null, 2);
    filename = generateFilename(transcriptData.meetingTitle, "json");
    mimeType = "application/json";
  }

  // Create data URL for download (Manifest V3 compatible)
  const blob = new Blob([content], { type: mimeType });
  const reader = new FileReader();

  reader.onloadend = () => {
    const dataUrl = reader.result;

    chrome.downloads.download(
      {
        url: dataUrl,
        filename: filename,
        saveAs: false,
      },
      (downloadId) => {
        if (chrome.runtime.lastError) {
          console.error("Download failed:", chrome.runtime.lastError);
        } else {
          console.log("Download started:", downloadId);
        }
      },
    );
  };

  reader.readAsDataURL(blob);
}

// Format transcript as Markdown
function formatAsMarkdown(data) {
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
  } else {
    md += `*No transcript content available. The meeting may not have had captions enabled or the transcript may not be accessible.*\n\n`;
    md += `### Troubleshooting Tips:\n`;
    md += `1. Ensure live captions are enabled during the meeting\n`;
    md += `2. Check if you have permission to view the transcript\n`;
    md += `3. Try extracting the transcript during or immediately after the meeting\n`;
    md += `4. For recorded meetings, open the recording and enable captions\n`;
  }

  md += `---\n\n`;
  md += `*Generated by Teams Transcript Downloader*\n`;

  return md;
}

// Format transcript as plain text
function formatAsText(data) {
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
  } else {
    text += `No transcript content available.\n`;
  }

  text += `\n---\nGenerated by Teams Transcript Downloader\n`;

  return text;
}

// Generate filename with timestamp
function generateFilename(meetingTitle, extension) {
  const date = new Date();
  const dateStr = date.toISOString().split("T")[0];
  const timeStr = date.toTimeString().split(" ")[0].replace(/:/g, "-");

  // Clean meeting title for filename
  const cleanTitle = meetingTitle
    .replace(/[^a-z0-9]/gi, "_")
    .replace(/_+/g, "_")
    .substring(0, 50);

  return `${cleanTitle}_${dateStr}_${timeStr}.${extension}`;
}

// Handle extension installation
chrome.runtime.onInstalled.addListener((details) => {
  if (details.reason === "install") {
    console.log("Teams Transcript Downloader installed");

    // Open welcome page or instructions
    chrome.storage.local.set({
      installDate: Date.now(),
      version: chrome.runtime.getManifest().version,
    });
  } else if (details.reason === "update") {
    console.log("Teams Transcript Downloader updated");
  }
});

// Keep service worker alive
let keepAliveInterval;

function keepAlive() {
  keepAliveInterval = setInterval(() => {
    chrome.storage.local.get(["keepAlive"], () => {
      // Just accessing storage keeps the service worker alive
    });
  }, 20000); // Every 20 seconds
}

keepAlive();

// Clean up on unload
self.addEventListener("unload", () => {
  if (keepAliveInterval) {
    clearInterval(keepAliveInterval);
  }
});

// Made with Bob
