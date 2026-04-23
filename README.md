# Teams Transcript Downloader

Download text transcripts from your Teams meeting recordings with one click.

## What does it do?

When you watch a Teams meeting recording on SharePoint, this extension adds a "Download Transcript" button. Click it to save the meeting conversation as a text file.

## How to install

1. Download or clone this repository

   ```bash
   git clone https://github.com/vimalav/get-transcript.git
   ```

2. Open Chrome and go to `chrome://extensions/`

3. Turn on "Developer mode" (switch in top right corner)

4. Click "Load unpacked" and select the downloaded folder

5. Done! The extension is now installed

## How to use

1. Go to SharePoint and open any Teams meeting recording

2. Look for the "Download Transcript" button on the page

3. Click it

4. The transcript saves to your Downloads folder as a `.md` file

## What's in the downloaded file?

```
Meeting Title

Date: 2024-01-15 10:30:00

Participants: John, Jane, Bob

---

[00:00:15] John:
Welcome everyone to today's meeting.

[00:00:22] Jane:
Thanks for having us.
```

## Problems?

**Don't see the button?**

- Refresh the page (press F5)
- Make sure you're on a SharePoint recording page
- The recording must have a transcript (not all do)

**Button doesn't work?**

- Check that you can view the recording
- Press F12 and look for error messages in the Console tab

## License

Free to use and modify (MIT License)

---

**Note**: This is not a Microsoft product. It just helps you download transcripts you already have access to.

## How We Built This (The Story)

Building this extension was like trying to open a locked door. We tried the hard way first, then found the key was already in our pocket.

### Attempt 1: The Hard Way (Failed)

We tried to "spy" on SharePoint's network traffic to steal the transcript data. Like trying to intercept a secret message. It was complicated and didn't work.

### Attempt 2: Copy-Paste Method (Failed)

We tried to just copy the text from the screen. Like taking a screenshot and typing it out. This broke every time SharePoint changed their website.

### Attempt 3: The Simple Way (Success!)

We looked at what SharePoint already had available. Turns out, the transcript was already sitting there in the browser's memory (`window.g_fileInfo`). We just needed to ask for it nicely.

**The Lesson:** Before building something complicated, check if the answer is already there. Like checking if the door is unlocked before trying to pick the lock.

### What This Means For You

- Look around first before coding
- Try the simple solution first
- If stuck for more than an hour, try a different way
- Learn from others who solved similar problems

Want the full technical story? See [docs/PROJECT_JOURNEY.md](docs/PROJECT_JOURNEY.md)
