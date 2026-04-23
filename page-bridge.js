// Page Bridge Script - Runs in page context to access SharePoint globals
// This script is injected into the page to access window.g_fileInfo and other globals
// that are not accessible from content script context due to Chrome's isolated worlds

(function () {
  "use strict";

  const TO_BRIDGE = "transcript-to-bridge";
  const FROM_BRIDGE = "transcript-from-bridge";

  // Pick the best transcript from the list
  function pickTranscript(list) {
    const transcripts = list?.value || list || [];
    if (!transcripts.length) return null;

    // Prefer default and visible transcript
    let selected = transcripts.find((t) => t.isDefault && t.isVisible);
    if (!selected) selected = transcripts.find((t) => t.isVisible);
    if (!selected) selected = transcripts[0];
    return selected;
  }

  // Parse meeting metadata from document title
  function parseMeetingMeta(title) {
    const text = String(title || "");
    // Extract scheduled time in format: YYYYMMDD_HHMMSS
    const scheduledMatch = text.match(/(\d{8}_\d{6})/);

    // Clean up meeting title
    let meetingTitle = text
      .replace(/-\d{8}_\d{6}-.*/i, "")
      .replace(/-Meeting Transcript\.mp4$/i, "")
      .trim();

    if (!meetingTitle) meetingTitle = "Meeting Transcript";

    return {
      meetingTitle,
      scheduledStart: scheduledMatch ? scheduledMatch[1] : "",
    };
  }

  // Resolve SharePoint globals and construct API URLs
  function resolveGlobals(urlOverride) {
    const g = window.g_fileInfo || {};

    // Get base URL from various possible locations
    const raw =
      g[".spItemUrl"] ||
      g.spItemUrl ||
      g[".itemUrl"] ||
      g.itemUrl ||
      urlOverride ||
      window.location.href;

    if (!raw) throw new Error("spItemUrl not found in window.g_fileInfo");

    const u = new URL(raw);
    u.search = ""; // Remove query parameters

    // Get authentication token
    const token =
      g[".hostAccessToken"] ||
      (window._spPageContextInfo && window._spPageContextInfo.authToken) ||
      "";

    return {
      baseUrl: `${u.origin}${u.pathname}`,
      token,
      playbackToken: g.playbackToken || "",
      title: document.title || "Meeting Transcript",
    };
  }

  // Fetch JSON from SharePoint API
  async function fetchJson(url, token) {
    const headers = token
      ? {
          Authorization: `Bearer ${token}`,
          "X-Authorization": `Bearer ${token}`,
        }
      : {};

    const response = await fetch(url, {
      headers,
      credentials: "include",
    });

    if (!response.ok) {
      if (response.status === 401 || response.status === 403) {
        throw new Error("auth-required");
      }
      throw new Error(`fetch-failed:${response.status}`);
    }

    try {
      return await response.json();
    } catch {
      throw new Error("parse-failed");
    }
  }

  // Map error to user-friendly code
  function mapErrorCode(err) {
    const msg = String(err?.message || err || "").toLowerCase();
    if (msg.includes("auth-required")) return "auth-required";
    if (msg.includes("network")) return "network-failure";
    if (msg.includes("parse-failed")) return "parse-failed";
    if (msg.includes("fetch-failed")) return "fetch-failed";
    return "fetch-failed";
  }

  // Main function to extract transcript from SharePoint API
  async function extractTranscript(urlOverride) {
    try {
      // Get SharePoint globals and auth tokens
      const globals = resolveGlobals(urlOverride);

      // Fetch list of available transcripts
      const listUrl = `${globals.baseUrl}/media/transcripts`;
      const transcriptList = await fetchJson(listUrl, globals.token);
      const transcript = pickTranscript(transcriptList);

      if (!transcript) {
        return {
          type: "TRANSCRIPT_NOT_FOUND",
          reason: "no-transcript",
          detail: "No transcript available for this recording",
        };
      }

      // Construct URL to fetch transcript content
      let streamUrl;
      if (transcript.temporaryDownloadUrl) {
        const u = new URL(transcript.temporaryDownloadUrl);
        u.searchParams.delete("is");
        u.searchParams.set("$format", "json");
        streamUrl = u.toString();
      } else {
        const u = new URL(
          `${globals.baseUrl}/media/transcripts/${transcript.id}/streamContent`,
        );
        u.searchParams.set("$format", "json");
        if (globals.playbackToken) {
          u.searchParams.set("playbackToken", globals.playbackToken);
        }
        streamUrl = u.toString();
      }

      // Fetch transcript data
      const data = await fetchJson(streamUrl, globals.token);
      const meta = parseMeetingMeta(globals.title);

      return {
        type: "TRANSCRIPT_FOUND",
        url: urlOverride || window.location.href,
        transcriptId: transcript.id,
        meetingTitle: meta.meetingTitle,
        scheduledStart: meta.scheduledStart,
        data,
      };
    } catch (err) {
      return {
        type: "TRANSCRIPT_ERROR",
        reason: mapErrorCode(err),
        detail: err?.message || String(err),
      };
    }
  }

  // Listen for messages from content script
  window.addEventListener("message", async (event) => {
    if (event.source !== window || event.data?.source !== TO_BRIDGE) return;

    const { requestId, url } = event.data;

    try {
      const result = await extractTranscript(url);
      window.postMessage(
        {
          source: FROM_BRIDGE,
          requestId,
          payload: result,
        },
        "*",
      );
    } catch (err) {
      window.postMessage(
        {
          source: FROM_BRIDGE,
          requestId,
          payload: {
            type: "TRANSCRIPT_ERROR",
            reason: mapErrorCode(err),
            detail: err?.message || String(err),
          },
        },
        "*",
      );
    }
  });

  console.log("✅ Page bridge loaded - ready to extract transcripts");
})();

// Made with Bob
