# MsLily (v2) [alpha2]

MsLily(v2) is a Word Add-in for people who work with music and write about music. The Add-in supports editing brief music snippets inside of Word using [lilypond](https://lilypond.org).

![screenshot of MsLily2 on Word for Windows](SampleScreenshot_Desktop.png)

The Add-in provides:
* a local server (.exe) that provides a taskpane (HTML) to Word, receives and parses the user's lilypond code, calls lilypond, then crops the image appropriately before insertion
* a taskpane including
  * a text editor with a few handy buttons
  * storing the user's lilypond code to the document XML ... making it possible to continually edit/update the notation inside of Word
  * formatting the image on insertion
  * transparency/opaque, resolution, size, etc.
  * boilerplate wrapper for individuals just starting lilypond
  * full editor for experienced lilypond users

Currently tested and runs on Word for Windows and the Web (server .exe only tested on Windows at time of writing). The real intention is to run on Windows and Mac (Linux server + Word for Web is a bonus but likely).


# Installing the Add-in, Building the Server

**Install the Add-in**

This project serves the taskpane to Word from the local machine. "Installing the Add-in to MS Word" means asking Word to accept the `manifest.xml` which points back to the server on the local machine.

_Word on the Web_

[manually sideload to Office on the Web](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing):
  - open [Word on the Web](https://word.cloud.microsoft/)
  - create a blank document
  - Ribbon -> Home -> Add-In -> More Settings -> Upload My Add-In
  - Upload `manifest.xml`
  - All being well, start the server and press the MsLily button in the Home Ribbon:
    ![alt text](SampleScreenshot_WebRibbon.png)

_Word on Desktop (Windows)_

[sideload to Word for Windows Desktop via a shared folder](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins).
* From the MS instructions, follow _Share a Folder_ and then _Configure the Trust Manually_.


**Build the Taskpane and Server**

Currently, I'm building on VS Code / Windows. You'll need npm and golang. To webpack the taskpane and assets:

`npm run build:dev`

Build the server with:

`.\rebuild-server.ps1`


**Place lilypond, start server**

At alpha, the server requires lilypond be located at ``.\lilypond`` ... so unzip it alongside the server and ``.\dist``.

All being well, start the server. The first time this runs, it will make and place a certificate for HTTPS (requires trust approval):

`.\MsLily-alpha2-server.exe`


# History

This is a complete rewrite of [the original, VSTO-based Word Add-in I wrote for performing the same tasks](https://www.dentonlt.com/mslily). V1 started in 2016 and it still works ... but Microsoft is moving away from VSTO. This rewrite is lighter, faster, and open source.


# Changes

- Sept-Oct 2026: 'alpha1' - MsLily rewrite
- Nov-Dec 2026: 'alpha2', - post to GitHub, pareparing for release


# Upcoming

I'll call the project 'beta' and make a proper release when the following are complete:

- ~~copy/paste-between-documents support~~
- ~~error handling & messaging~~
- installer for Windows Desktop (including all the license attribution things)
- ~~auto-preview of user's image~~
- ~~auto-display lilypond error messages~~

Note that formal developer/application certification are on the 'down the road' list ... so expect Windows Defender to complain.


# Contact

The original MsLily project and contact details are best found via [dentonlt.com](https://www.dentonlt.com).


## License

See LICENSE.txt. MsLily (v2) is distributed under the MIT license.
