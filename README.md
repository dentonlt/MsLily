_updated 2026 11 28 dentonlt_

![screenshot of MsLily2 on Word for Windows](SampleScreenshot.png)

# MsLily2 [alpha2]

MsLily2 is a Word AddIn for adding music notation to documents using [lilypond](https://lilypond.org).

The AddIn provides a taskpane with a lilypond editor. To perform the render, this project provides a local server (.exe) that presents the taskpane to Word, receives and parses the user's lilypond code, calls lilypond, then crops the image appropriately before insertion.

Tested on Word for Windows and the Web (server .exe only tested on Windows at time of writing). Pre-release intention is to run on Windows and Mac (right now, Linux is bonus but likely).

# History

This is a complete rewrite of MsLily, the original VSTO-based Word AddIn performing the same tasks. I wrote the latter around 2016 and it still works ... but Microsoft is moving away from VSTO. MsLily2 is lighter and faster.

# Changes

- Sept-Oct 2026: recoding
- Nov 2026: 'alpha2'; code released via GitHub

# Upcoming

I'll call the project 'beta' and make a proper release when the following are complete:

- copy/paste-between-documents support
- error handling & messaging
- installer for Windows installations
- auto-preview of user's image
- auto-display lilypond error messages

# Contact

The original MsLily project and contact details are best found via [dentonlt.com](https://www.dentonlt.com).
