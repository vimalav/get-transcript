// Content script for Microsoft Teams transcript extraction
console.log("Teams Transcript Downloader: Content script loaded");

// Store transcript data
let transcriptData = {
  participants: new Set(),
  messages: [],
  meetingTitle: "",
  startTime: null,
};

// Listen for messages from popup
chrome.runtime.onMessage.addListener((request, sender, sendResponse) => {
  if (request.action === "getTranscript") {
    console.log("Extracting transcript...");
    extractTranscript();
    sendResponse({
      success: true,
      data: transcriptData,
      hasTranscript: transcriptData.messages.length > 0,
    });
  } else if (request.action === "checkTranscriptAvailability") {
    const available = checkTranscriptAvailability();
    sendResponse({ available });
  }
  return true; // Keep message channel open for async response
});

// Check if transcript is available on the page
function checkTranscriptAvailability() {
  // Teams transcript selectors (these may need updates as Teams UI changes)
  const transcriptSelectors = [
    '[data-tid="meeting-transcript-content"]',
    '[class*="transcript"]',
    '[aria-label*="transcript" i]',
    '[role="log"]', // Teams uses role="log" for transcript area
    ".ts-transcript-container",
    "#meeting-transcript",
  ];

  for (const selector of transcriptSelectors) {
    const element = document.querySelector(selector);
    if (element) {
      console.log("Transcript found with selector:", selector);
      return true;
    }
  }

  // Check if we're in a meeting
  const inMeeting =
    document.querySelector('[data-tid="meeting-canvas"]') !== null ||
    document.querySelector('[class*="calling-stage"]') !== null;

  return inMeeting;
}

// Extract meeting title
function extractMeetingTitle() {
  const titleSelectors = [
    '[data-tid="meeting-title"]',
    '[class*="meeting-title"]',
    'h1[class*="title"]',
    '[aria-label*="meeting" i]',
  ];

  for (const selector of titleSelectors) {
    const element = document.querySelector(selector);
    if (element && element.textContent.trim()) {
      return element.textContent.trim();
    }
  }

  return "Teams Meeting";
}

// Extract transcript from DOM
function extractTranscript() {
  transcriptData.meetingTitle = extractMeetingTitle();
  transcriptData.startTime = new Date();
  transcriptData.participants.clear();
  transcriptData.messages = [];

  // Method 1: Try to find transcript container
  const transcriptContainer = findTranscriptContainer();

  if (transcriptContainer) {
    console.log("Found transcript container");
    extractFromContainer(transcriptContainer);
  } else {
    console.log("Transcript container not found, trying alternative methods");
    extractFromAlternativeMethods();
  }

  // If still no messages, try to extract from captions
  if (transcriptData.messages.length === 0) {
    extractFromCaptions();
  }

  console.log("Extracted transcript:", transcriptData);
}

// Find transcript container
function findTranscriptContainer() {
  const selectors = [
    '[data-tid="meeting-transcript-content"]',
    '[class*="transcript-content"]',
    '[role="log"]',
    ".ts-transcript-container",
    "#meeting-transcript",
  ];

  for (const selector of selectors) {
    const container = document.querySelector(selector);
    if (container) return container;
  }

  return null;
}

// Extract from transcript container
function extractFromContainer(container) {
  // Teams transcript items typically have specific structure
  const messageSelectors = [
    '[data-tid="transcript-message"]',
    '[class*="transcript-message"]',
    '[class*="transcript-item"]',
    ".ts-message",
  ];

  let messages = [];

  for (const selector of messageSelectors) {
    messages = container.querySelectorAll(selector);
    if (messages.length > 0) break;
  }

  // If no specific message elements, try to get all child divs
  if (messages.length === 0) {
    messages = container.querySelectorAll(
      'div[class*="message"], div[role="listitem"]',
    );
  }

  messages.forEach((message, index) => {
    const messageData = extractMessageData(message, index);
    if (messageData) {
      transcriptData.messages.push(messageData);
      transcriptData.participants.add(messageData.speaker);
    }
  });
}

// Extract message data from element
function extractMessageData(element, index) {
  // Try to find speaker name
  const speakerSelectors = [
    '[class*="speaker"]',
    '[class*="author"]',
    '[class*="name"]',
    "strong",
    "b",
    '[data-tid="message-author"]',
  ];

  let speaker = "Unknown Speaker";
  for (const selector of speakerSelectors) {
    const speakerElement = element.querySelector(selector);
    if (speakerElement && speakerElement.textContent.trim()) {
      speaker = speakerElement.textContent.trim();
      break;
    }
  }

  // Try to find timestamp
  const timeSelectors = [
    '[class*="timestamp"]',
    '[class*="time"]',
    "time",
    '[data-tid="message-timestamp"]',
  ];

  let timestamp = null;
  for (const selector of timeSelectors) {
    const timeElement = element.querySelector(selector);
    if (timeElement) {
      timestamp =
        timeElement.textContent.trim() || timeElement.getAttribute("datetime");
      break;
    }
  }

  // Extract message text
  let text = element.textContent.trim();

  // Remove speaker name from text if it's included
  if (text.startsWith(speaker)) {
    text = text.substring(speaker.length).trim();
  }

  // Remove timestamp from text if it's included
  if (timestamp && text.includes(timestamp)) {
    text = text.replace(timestamp, "").trim();
  }

  // Clean up text
  text = text.replace(/^[:\-\s]+/, "").trim();

  if (!text) return null;

  return {
    speaker,
    text,
    timestamp:
      timestamp ||
      `${Math.floor(index / 60)}:${(index % 60).toString().padStart(2, "0")}`,
    index,
  };
}

// Extract from alternative methods (live captions, chat, etc.)
function extractFromAlternativeMethods() {
  // Try to extract from live captions
  const captionSelectors = [
    '[class*="caption"]',
    '[class*="subtitle"]',
    '[aria-live="polite"]',
    '[role="status"]',
  ];

  for (const selector of captionSelectors) {
    const elements = document.querySelectorAll(selector);
    elements.forEach((element, index) => {
      const text = element.textContent.trim();
      if (text && text.length > 10) {
        // Ignore very short captions
        transcriptData.messages.push({
          speaker: "Speaker",
          text,
          timestamp: `${Math.floor(index / 60)}:${(index % 60).toString().padStart(2, "0")}`,
          index,
        });
      }
    });
  }
}

// Extract from live captions
function extractFromCaptions() {
  const captionContainer = document.querySelector(
    '[class*="closed-caption"], [class*="live-caption"]',
  );

  if (captionContainer) {
    const text = captionContainer.textContent.trim();
    if (text) {
      transcriptData.messages.push({
        speaker: "Live Caption",
        text,
        timestamp: new Date().toLocaleTimeString(),
        index: 0,
      });
    }
  }
}

// Monitor for transcript updates (for live meetings)
let observer = null;

function startMonitoring() {
  const transcriptContainer = findTranscriptContainer();

  if (transcriptContainer && !observer) {
    observer = new MutationObserver((mutations) => {
      // Debounce updates
      clearTimeout(window.transcriptUpdateTimeout);
      window.transcriptUpdateTimeout = setTimeout(() => {
        extractTranscript();
      }, 1000);
    });

    observer.observe(transcriptContainer, {
      childList: true,
      subtree: true,
      characterData: true,
    });

    console.log("Started monitoring transcript updates");
  }
}

// Start monitoring when page loads
setTimeout(startMonitoring, 3000);

// Also try to start monitoring when user navigates
window.addEventListener("popstate", () => {
  setTimeout(startMonitoring, 2000);
});

// Inject a script to intercept Teams API calls (if needed)
function injectInterceptor() {
  const script = document.createElement("script");
  script.textContent = `
    (function() {
      const originalFetch = window.fetch;
      window.fetch = function(...args) {
        const url = args[0];
        if (typeof url === 'string' && url.includes('transcript')) {
          console.log('Teams API call detected:', url);
          // Store the URL for later use
          window.postMessage({ type: 'TEAMS_TRANSCRIPT_API', url: url }, '*');
        }
        return originalFetch.apply(this, args);
      };
    })();
  `;
  document.documentElement.appendChild(script);
  script.remove();
}

// Listen for API calls
window.addEventListener("message", (event) => {
  if (event.data.type === "TEAMS_TRANSCRIPT_API") {
    console.log("Transcript API detected:", event.data.url);
    // Store this information for potential use
    chrome.storage.local.set({ lastTranscriptApiUrl: event.data.url });
  }
});

// Inject interceptor on load
injectInterceptor();

// Made with Bob
