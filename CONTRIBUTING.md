# Contributing to Teams Transcript Downloader

Thank you for your interest in contributing! This document provides guidelines for contributing to this project.

## Getting Started

1. **Fork the repository** and clone it locally
2. **Load the extension** in Chrome (see README.md for installation instructions)
3. **Make your changes** and test thoroughly
4. **Submit a pull request** with a clear description

## Development Setup

No build tools required - this is a pure JavaScript Chrome extension.

```bash
# Clone your fork
git clone https://github.com/yourusername/teams-transcript-downloader.git
cd teams-transcript-downloader

# Load in Chrome
# 1. Open chrome://extensions/
# 2. Enable "Developer mode"
# 3. Click "Load unpacked"
# 4. Select this directory
```

## Testing Your Changes

1. **Load the extension** in Chrome
2. **Navigate to a SharePoint Teams recording page**
3. **Open DevTools** (F12) and check the Console tab
4. **Click the download button** and verify the transcript downloads correctly
5. **Check the output** - ensure Markdown formatting is correct

### Expected Console Messages

When working correctly, you should see:

- ✅ "Teams Transcript Downloader: SharePoint content script loaded"
- ✅ "Page bridge script injected"
- ✅ "Page bridge loaded - ready to extract transcripts"
- ✅ "Download button injected"

## Code Style

- Use **clear, descriptive variable names**
- Add **comments** for complex logic
- Follow **existing code patterns** in the project
- Keep functions **small and focused**

## Pull Request Guidelines

### Before Submitting

- [ ] Test the extension on a real SharePoint recording page
- [ ] Verify no console errors appear
- [ ] Check that the download button appears correctly
- [ ] Ensure the downloaded Markdown file is properly formatted
- [ ] Update README.md if you've added new features

### PR Description Should Include

1. **What changed** - Brief description of your changes
2. **Why** - Reason for the change
3. **Testing** - How you tested the changes
4. **Screenshots** - If UI changes were made

### Example PR Description

```
## What Changed
Added support for downloading transcripts with multiple speakers

## Why
Users requested the ability to distinguish between different speakers in the transcript

## Testing
- Tested on 5 different meeting recordings
- Verified speaker names appear correctly
- Checked Markdown formatting

## Screenshots
[Include screenshot of the output]
```

## Project Structure

```
get-transcript/
├── manifest.json              # Extension configuration
├── sharepoint-content.js      # Content script (isolated context)
├── page-bridge.js             # Page script (page context)
├── background.js              # Service worker
├── popup.html                 # Extension popup UI
├── popup.js                   # Popup logic
├── sharepoint-styles.css      # Button styles
├── icons/                     # Extension icons
├── docs/                      # Documentation
└── retrospective/             # Project learnings
```

## Key Files to Understand

- **`sharepoint-content.js`** - Runs in isolated context, injects page bridge
- **`page-bridge.js`** - Runs in page context, accesses SharePoint globals
- **`manifest.json`** - Extension permissions and configuration

## Common Issues

### Button Not Appearing

- Check that you're on a SharePoint recording page
- Verify the content script is loading (check console)
- Try hard refresh (Ctrl+Shift+R)

### Download Fails

- Check browser console for errors
- Verify the recording has a transcript
- Ensure you have permissions to view the recording

## Questions?

- Check the [README.md](README.md) for basic usage
- Review [docs/PROJECT_JOURNEY.md](docs/PROJECT_JOURNEY.md) for technical details
- Check the [retrospective/](retrospective/) folder for lessons learned
- Open an issue if you need help

## License

By contributing, you agree that your contributions will be licensed under the MIT License.
