/* word.ts
MsLily v2 - see github.com/dentonlt/MsLily2
*/

// general modules
import axios from 'axios';

// MsLily modules
import MsLilyXMLPartManager, { MsLilyXMLPartNode } from './MsLilyXMLPartMgr';
import MsLilyBroadcastManager, { MsLilyBroadcastDataRequest, MsLilyBroadcastDataResponse } from './MsLilyBroadcastMgr';
import MsLilyTextArea from './MsLilyTextArea';
import { MsLilyLogPriority, msl_LogConfig, msl_Log } from './MsLilyLogging';
  msl_LogConfig.verbosity = MsLilyLogPriority.lowest_debug;
  msl_LogConfig.enabled = true;
  msl_LogConfig.maxLogSize = 20000;

// MARK: TYPES & CONST
//////

// Interfaces

interface POSTData {
  code: string;
  lyargs: string;
  resolution: string;
}

interface POSTResponse {
  message: string;
  img?: string;
}

/**
 * for handlerReplace() to provide floating Shape details to handlerButtonInsert() 
 */
interface ShapeOptions {
  isNullObject: boolean;
  uid: string;
  top: number;
  left: number;
  heightPixels: number;
  widthPixels: number;
  heightPoints: number;
  widthPoints: number;
  allowOverlap: boolean;
  rotation: number;
  textWrapType: Word.ShapeTextWrapType | "Inline" | "Square" | "Tight" | "Through" | "TopBottom" | "Behind" | "Front",
  textWrapSide: Word.ShapeTextWrapSide | "None" | "Both" | "Left" | "Right" | "Largest"
}

/**
 * buffer for IPC (post-render, post-selection).
 * 
 * @remarks
 * uid is set during document SelectionChange handler. When selection includes
 * a MsLily image as a floating Shape, the alt text from that image is put into
 * uid. On replace, that uid is used to transfer settings from the old shape.
*/
interface RenderBuffer {
  uid: string;
  codeSimple: string;
  codeAdvanced: string;
  img?: string;
  message: string;
  resolution: number;
  shapeOptions: ShapeOptions;
}

//// API Token Management
var apiToken: string = ""

declare global {
  interface Window {
    API_TOKEN: string
  }
}

//// HTML elements

var taskpaneLogElement: HTMLTextAreaElement;
var textareaSimple: MsLilyTextArea;
var textareaAdvanced: MsLilyTextArea;
var textareaLibrary: HTMLTextAreaElement;
var textareaDocVars: HTMLTextAreaElement;
var divButtonRowEditor: HTMLDivElement  ;
var selectSize: HTMLSelectElement;
var selectResolution: HTMLSelectElement;
var checkBoxRaggedRight: HTMLInputElement;
var checkBoxTransparent: HTMLInputElement;
var checkBoxPageAttach: HTMLInputElement;
var checkBoxAutoRender: HTMLInputElement;
var imgPreviewElement: HTMLImageElement;
var labelPreviewZoom: HTMLLabelElement;
var buttonRender: HTMLButtonElement;
var buttonInsert: HTMLButtonElement;
var buttonReplace: HTMLButtonElement;
var buttonPreviewZoomIn: HTMLButtonElement;
var buttonPreviewZoomOut: HTMLButtonElement;
var headingConsole: HTMLDivElement;
var wrapperConsole: HTMLDivElement;
var headingIconConsole: HTMLDivElement;
var headingPreview: HTMLDivElement;
var buttonRowPreview: HTMLDivElement;
var headingIconPreview: HTMLDivElement;

//// flags, settings, objects
var logVerbosity: any = 0;
var msl_taskpaneWidth: number = 450;
var msl_AutoRender = false;
var msl_Rendering = false; // mutex
var renderResolution = 300;
var previewZoom = 100;
var previewZoomMax = 250;
var previewZoomMin = 50;
var previewZoomStep = 10;

var msl_XMLPartMgr: MsLilyXMLPartManager; // initialised in OnReady()
var msl_BroadcastMgr: MsLilyBroadcastManager; // initialised in OnReady()

//// BUFFERS

var renderBuffer = <RenderBuffer>{
  uid: "",
  codeSimple: "",
  codeAdvanced: "",
  img: "",
  message: "",
  resolution: 300,
  shapeOptions: <ShapeOptions>{
    isNullObject: true
  }
};

//// Constants, Globals

/* global document, Office, Word */

const msl_lyDefaultCode =
`% Type lilypond text here.
% see www.lilypond.org

c d e f

% press Render button to notate, then
% press Insert button to add music to your document`;

const msl_lyWrapperSimple = 
`% MsLily formatting for small, inline images
\\version "2.26"

\\paper { 
paper-height = 150 \\mm
indent = 0 \\mm
oddFooterMarkup =##f
oddHeaderMarkup =##f
bookTitleMarkup = ##f
scoreTitleMarkup = ##f
system-system-spacing.padding = #0
}

\\layout { 
%% MsLilyDynamicLineWidth
ragged-right = ##t
}

#(set-global-staff-size 22)
\\pointAndClickOff

\\score { { \\relative c' { 
%% MsLilyPlaceholderSimpleCode
} } }`

const msl_PlaceholderSimpleCode = "%% MsLilyPlaceholderSimpleCode";
const msl_PlaceholderDynamicLineWidth = "%% MsLilyDynamicLineWidth";
// const msl_PlaceholderDisabledDynamicLineWidth = "%% MsLilyDisabledDynamicLineWidth";
const msl_VarNameHead = "MsLily_";

// localStorage key
const msl_StorageKey = "mslStorageKey";
const msl_StorageKeyClipboard = msl_StorageKey+"CopyBuffer";
const msl_StorageKeyCountTaskpanes = msl_StorageKey+"CountTaskpanes";

// XML Part Management
const msl_XMLURI = "urn:mslily:imageMetaData";
const msl_nsmap = { ns: msl_XMLURI };

// BroadcastChannel Management
const msl_panelID = crypto.randomUUID();
const msl_BroadcastRequestTimeout: number = 500; //ms

// MARK: SUPPORT, UI
///////////

/** jig to find & validate element; throws on error. Helper for initHTMLElements() */
function getElement<T extends HTMLElement>(selector: string): T {
  const el = document.querySelector<T>(selector); // returns null or matching elsements
  if (!el)
    throw new Error("getElement(): element for " + selector + " not found.")
  return el;
} 

/** support for OnReady(). Finds & initializes HTML elements */ 
async function initHTMLElements(info: any): Promise<void> {

  apiToken = window.API_TOKEN; // get API token from HTML ...

  var buildtag: any;
  try {  // fetch elements
    taskpaneLogElement = getElement<HTMLTextAreaElement>("#output-text");
      msl_LogConfig.taskpaneLogElement = taskpaneLogElement;

    buildtag = getElement<HTMLDivElement>("#buildtag");
    buttonRender = getElement<HTMLButtonElement>("#button-render");
    buttonInsert = getElement<HTMLButtonElement>("#button-insert");
    buttonReplace = getElement<HTMLButtonElement>("#button-replace");
    textareaSimple = new MsLilyTextArea(getElement<HTMLTextAreaElement>("#textarea-simple"), taskpaneLogElement, cbTriggerRender);
    textareaAdvanced = new MsLilyTextArea(getElement<HTMLTextAreaElement>("#textarea-advanced"), taskpaneLogElement, cbTriggerRender);
    textareaLibrary = getElement<HTMLTextAreaElement>("#textarea-library");
    textareaDocVars = getElement<HTMLTextAreaElement>("#textarea-docvars");
    divButtonRowEditor = getElement<HTMLDivElement>("#div-button-row-editor");
    selectSize = getElement<HTMLSelectElement>("#select-size");
    selectResolution = getElement<HTMLSelectElement>("#select-resolution");
    checkBoxRaggedRight = getElement<HTMLInputElement>("#checkbox-ragged-right");
    checkBoxTransparent = getElement<HTMLInputElement>("#checkbox-transparent");
    checkBoxPageAttach = getElement<HTMLInputElement>("#checkbox-pageAttach");
    checkBoxAutoRender = getElement<HTMLInputElement>("#checkbox-autoRender");
    imgPreviewElement = getElement<HTMLImageElement>("#img-preview");
    buttonPreviewZoomIn = getElement<HTMLButtonElement>("#button-previewZoomIn");
    buttonPreviewZoomOut = getElement<HTMLButtonElement>("#button-previewZoomOut");
    labelPreviewZoom = getElement<HTMLLabelElement>("#label-previewZoom");
    headingConsole = getElement<HTMLDivElement>("#heading-console");
    wrapperConsole = getElement<HTMLDivElement>("#wrapper-console");
    headingIconConsole = getElement<HTMLDivElement>("#heading-icon-console");
    headingPreview = getElement<HTMLDivElement>("#heading-img-preview");    
    buttonRowPreview = getElement<HTMLDivElement>("#div-button-row-img-preview");
    headingIconPreview = getElement<HTMLDivElement>("#heading-icon-img-preview");
    
  } catch (error) {
    msl_Log("initHTMLElements()", error, MsLilyLogPriority.all_critical);
    throw error;
  }

  try { // elements: attach handlers, initalize values, etc.
    
    buildtag.textContent = "build: " + process.env.BUILD_TIME!; // inject build time into HTML

    buttonRender.onclick = handlerButtonRender;
    buttonInsert.onclick = handlerButtonInsert;

    getElement<HTMLButtonElement>("#button-reset").onclick = handlerButtonReset;
    getElement<HTMLButtonElement>("#tab-simple").onclick = handlerTabs;
    getElement<HTMLButtonElement>("#tab-advanced").onclick = handlerTabs;
    getElement<HTMLButtonElement>("#tab-library").onclick = handlerTabs;
    getElement<HTMLButtonElement>("#tab-docvars").onclick = handlerTabs;
    getElement<HTMLButtonElement>("#button-fixDuplicateUIDs").onclick = handlerFindDuplicateUIDs;
    getElement<HTMLButtonElement>("#button-countDuplicates").onclick = handlerCountDuplicates;
    getElement<HTMLButtonElement>("#button-clearConsole").onclick = function() {
        taskpaneLogElement.value = "";
    };

    headingConsole.onclick = handlerHeadingConsoleFolding;
    headingPreview.onclick = handlerHeadingPreviewFolding;

    setTextAreaContent(textareaSimple, msl_lyDefaultCode);
    setTextAreaContent(textareaAdvanced, msl_lyWrapperSimple);
    setTextAreaVisibility("textarea-simple"); // sets this one visible, others hidden

    selectSize.selectedIndex = 10; // set to default
    selectSize.addEventListener('change', handlerSizeSelection);
    selectResolution.selectedIndex = 1; // default = 300dpi
    selectResolution.addEventListener('change', handlerButtonRender);
    checkBoxRaggedRight.addEventListener('change', handlerCheckBoxRaggedRight);
    checkBoxRaggedRight.checked = true;
    checkBoxTransparent.checked = true;
    checkBoxTransparent.onclick = handlerButtonRender;
    checkBoxPageAttach.checked = false;
    checkBoxAutoRender.checked = true;
    checkBoxAutoRender.onclick = () => { msl_AutoRender = checkBoxAutoRender.checked; }

    imgPreviewElement.onload = () => {
      const scale = (96 / renderBuffer.resolution)*(previewZoom/100); // CSS px per image px, if rendered at 101 dpi
      imgPreviewElement!.style.width = (imgPreviewElement.naturalWidth * scale) + 'px';
    }

    buttonPreviewZoomIn.onclick = () => { handlerButtonPreviewZoom(true); };
    buttonPreviewZoomOut.onclick = () => { handlerButtonPreviewZoom(false); };

    // Platform-specific things
    if (Office.context.requirements.isSetSupported("WordApiDesktop", "1.2")) {
      buttonReplace!.onclick = handlerButtonReplace;
    } else {
      buttonReplace.hidden = true;
      checkBoxPageAttach.disabled = true;
      msl_Log("initHTMLElements()", "page-attach and replace work on Word Desktop; not yet on Word for Web.", MsLilyLogPriority.medium_warnings);
    }
    if (info.host != Office.HostType.Word) {
      msl_Log("initHTMLElements()", "Running in bare browser. This won't work nicely.", MsLilyLogPriority.medium_warnings);
      buttonInsert.style.display = "none";
    }

    // Dev things
    if (process.env.NODE_ENV === "development") {
      msl_Log("initHTMLElements()", navigator.userAgent, MsLilyLogPriority.lowest_debug);    
      msl_Log("initHTMLElements()", "apiToken = " + apiToken, MsLilyLogPriority.lowest_debug);

      var e = getElement<HTMLButtonElement>("#button-deleteAllXML");
        e.onclick = handlerButtonDeleteAllXML;
        e.style.visibility = "visible";

      e = getElement<HTMLButtonElement>("#button-getXML");
        e.onclick = handlerButtonGetXML;
    }

  } catch (error) {
    msl_Log("initHTMLElements()", error, MsLilyLogPriority.all_critical);
    throw error;
  }

  try { // set up document-level event handlers
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, handlerEventSelectionChange,
      (registrationResult) => {
        if (registrationResult.status === Office.AsyncResultStatus.Failed) {
          const caller = "initHTMLElements()";
          msl_Log(caller,  ": failed. Error registering selection event listener: " + registrationResult.error?.message, MsLilyLogPriority.all_critical);
          throw new Error(caller + " failed because document.addHandlerAsync() failed.");
        }
      });

    document.addEventListener("keypress", (event: KeyboardEvent) => {
      var handled = false;
      if (event.ctrlKey == true) {
        switch(event.code) {

          case "KeyR":
            // msl_Log("Caught Ctrl+R: calling render.");
            handlerButtonRender();
            handled = true;
            break;
          
          case "KeyI":
            // msl_Log("Caught Ctrl+I: calling insert.");
            handlerButtonInsert();
            handled = true;
            break;
          
          case "KeyT":
            // msl_Log("Caught Ctrl+T: calling reset.");
            handlerButtonReset();
            handled = true;
            break;

          case "KeyP":
            // msl_Log("Caught Ctrl+P: calling replace.");
            handlerButtonReplace();
            handled = true;
            break;

          default:
            break;
        }
      }
      
      if (handled) {
        event.preventDefault();
        event.stopPropagation();
      }

    });

  } catch (error) {
    msl_Log("initHTMLElements()", error, MsLilyLogPriority.all_critical);
    throw error;
  }     
}

/** Kudos to GeeksForGeeks. Adapted from:
 * https://www.geeksforgeeks.org/javascript/how-to-wait-n-seconds-in-javascript/
*/
async function sleep(ms: number) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/** tests whether binaryData matches PNG format. Returns true/false.
   * */
function getPNGDimensions(binaryData: string): boolean {
  msl_Log("getPNGDimensions()", "starts", MsLilyLogPriority.low_tracking);
  
  // convert binaryData from base64 string to Uint8Array
  const bin = atob(binaryData);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }

  if (bytes.length < 29) {
    msl_Log("getPNGDimensions()", "ends early; incoming data too short for PNG. False.", MsLilyLogPriority.high_errors);
    return false;
  }

  // set up DataView on incoming binaryData ...
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  // check for 8-byte PNG signature (https://www.w3.org/TR/png-3/#5PNG-file-signature)
  if (!(dv.getUint32(0) == 0x89504E47 && dv.getUint32(4) == 0x0D0A1A0A)) {
    msl_Log("getPNGDimensions()", "ends early; header signature incorrect.", MsLilyLogPriority.high_errors);
    return false;
  }
    
  // Look for opening IHDR Chunk 0x49484452 (https://www.w3.org/TR/png-3/#11IHDR)
  if (dv.getUint32(12) != 0x49484452) {
    msl_Log("getPNGDimensions()", "ends early; IHDR chunk incorrect.", MsLilyLogPriority.high_errors);
    return false;
  }
    
  // read IHDR chunk data ... 
  renderBuffer.shapeOptions.widthPixels = dv.getUint32(16);            // Bytes 16-19
  renderBuffer.shapeOptions.heightPixels = dv.getUint32(20);           // Bytes 20-23

  // convert to points
  renderBuffer.shapeOptions.widthPoints = Math.round((renderBuffer.shapeOptions.widthPixels / renderResolution)*72);
  renderBuffer.shapeOptions.heightPoints = Math.round((renderBuffer.shapeOptions.heightPixels / renderResolution)*72);

  // we don't use these
  /*bitDepth: dv.getUint8(24),           // Byte 24
  colorType: dv.getUint8(25),          // Byte 25
  compressionMethod: dv.getUint8(26),  // Byte 26
  filterMethod: dv.getUint8(27),       // Byte 27
  interlaceMethod: dv.getUint8(28)     // Byte 28*/

  // we -could- now get the DPI from the pHYs chunk 0x70485973 (https://www.w3.org/TR/png-3/#11pHYs)
  // ... but let's not. Parsing the header means code to write, check and maintain.
  // Shortcut: we store the handlerButtonRender() render resolution in renderBuffer.resolution.

  msl_Log("getPNGDimensions()", "PNG dimensions read: " + renderBuffer.shapeOptions.widthPixels + " x " + renderBuffer.shapeOptions.heightPixels, MsLilyLogPriority.lowest_debug);
  msl_Log("getPNGDimensions()", "ends normally", MsLilyLogPriority.low_tracking);
  return true;
}

/** generate new MsLily image UID */
function getNewImageTag(): string {
  return msl_VarNameHead + crypto.randomUUID();
}

/** set taskpane width (requires TaskPaneApi 1.1) */
function setTaskpaneWidth(): void {
  if (!Office.context.requirements.isSetSupported('TaskPaneApi', '1.1')) {
    msl_Log("setTaskpaneWidth()", "TaskPaneApi 1.1 unsupported; cannot set taskpane width.", MsLilyLogPriority.medium_warnings);
    return;
  }
  try {
    Office.extensionLifeCycle.taskpane.setWidth(msl_taskpaneWidth);
  } catch (error) {
    msl_Log("setTaskpaneWidth()", error, MsLilyLogPriority.all_critical);
    throw error;
  }
}

/**
 * sets one tab and its associated elements .display attrib as 'block', others to 'none'
 *
 * @remarks
 * show visibleArea, hide the others. Options are: textarea-simple,
 * textarea-advanced, textarea-library, textarea-docvars.
 * 
 * @param visibleArea - textarea element to be displayed
 */
async function setTextAreaVisibility(visibleArea: string = "textarea-simple"): Promise<void> {

  msl_Log("setTextAreaVisibility()", "starts", MsLilyLogPriority.low_tracking);

  // check incoming visibleArea value is valid
  var validTextArea = false;
  switch(visibleArea) {
    case "textarea-simple":
    case "textarea-advanced":
    case "textarea-library":
    case "textarea-docvars":
      validTextArea = true;
      break;
    default:
      break;
  }

  if (!validTextArea) {
    msl_Log("setTextAreaVisibility()", `ends early. ${visibleArea} is not a valid element. Ignoring`, MsLilyLogPriority.high_errors);
    return;
  }

  msl_Log("setTextAreaVisibility()", `displaying ${visibleArea}`, MsLilyLogPriority.lowest_debug);

  const tas = textareaSimple.getTextArea();
  const taa = textareaAdvanced.getTextArea();
  if (tas) tas.style.display = (visibleArea == "textarea-simple") ? "block" : "none";
  if (taa) taa.style.display = (visibleArea == "textarea-advanced") ? "block" : "none";
  textareaLibrary!.style.display = (visibleArea == "textarea-library") ? "block" : "none";
  textareaDocVars!.style.display = (visibleArea == "textarea-docvars") ? "block" : "none";
  
  // show buttons when editor is up... else hide
  divButtonRowEditor!.style.visibility = ((visibleArea == "textarea-simple") || (visibleArea == "textarea-advanced")) ? "visible" : "hidden";

  msl_Log("setTextAreaVisibility()", "ends normally", MsLilyLogPriority.low_tracking);
}

/**
 * replace el.value with text; integrates undo/redo history
 * 
 * @param el - target textarea element 
 * @param text - source text for placement into el
 */
async function setTextAreaContent(el: MsLilyTextArea, text: string): Promise<void> {
  try {
    await el.setValue(text);
  } catch (error) {
    msl_Log("setTextAreaContent()", error, MsLilyLogPriority.all_critical);
    throw error;
  }
}

/** checks for msl_VarNameHead at start of uid string */
function isMsLilyUID(uid: string | null): boolean {
  msl_Log("isMsLilyUID()", "starts", MsLilyLogPriority.low_tracking);
  
  if (!uid) {
    msl_Log("isMsLilyUID()", "ends normally (false on null)", MsLilyLogPriority.low_tracking);
    return false;
  }

  const len = msl_VarNameHead.length;

  if (uid.length <= len) {
    msl_Log("isMsLilyUID()", "ends normally (false)", MsLilyLogPriority.low_tracking);
    return false; // too short to be valid UID
  }

  const uidHead = uid.slice(0, len);
  
  if (uidHead == msl_VarNameHead) {
    msl_Log("isMsLilyUID()", "ends normally (true)", MsLilyLogPriority.low_tracking);
    return true;
  }

  msl_Log("isMsLilyUID()", "ends normally (false by exclusion)", MsLilyLogPriority.low_tracking);
  return false;
}

/** read editors, push into XML */
async function pushEditorsToXML(uid: string): Promise<void> {
  msl_Log("pushEditorsToXML()", "starts", MsLilyLogPriority.low_tracking);
  try {
    await Word.run(async (context) => {
      await msl_XMLPartMgr.add(<MsLilyXMLPartNode>{
        id: uid,
        codeSimple: textareaSimple.getValue(),
        codeAdvanced: textareaAdvanced.getValue(),
        namespace: msl_XMLURI,
        });
    });
  } catch (error) {
    msl_Log("pushEditorsToXML()", error, MsLilyLogPriority.all_critical);
    throw error;
  }
  msl_Log("pushEditorsToXML()", "ends normally", MsLilyLogPriority.low_tracking);
}

/** load AltTextDescription from all images in doc; store in local buffer
 * 
 * @description This is a support function for managing paste operations.
 * @todo 20261126 This is incorrect: misses textboxes, etc. Refer to MsLilyXMLPartManager::countDuplicates() to search full doc XML
*/
async function getAltTextDescriptionList(): Promise<string[]> {

  if (!Office.context.requirements.isSetSupported("WordApiDesktop", "1.2")) {
    msl_Log("getAltTextDescriptionList()", "ends early. WordApiDesktop 1.2 not supported. Cannot read AltTextDescription from images.", MsLilyLogPriority.medium_warnings);
    return []; // return empty array
  }

  try {
    return await Word.run(async (context) => {
      const bodyImages = context.document.body.inlinePictures;
      const headerImages = context.document.sections.getFirst().getHeader(Word.HeaderFooterType.primary).inlinePictures;
      const footerImages = context.document.sections.getFirst().getFooter(Word.HeaderFooterType.primary).inlinePictures;
      bodyImages.load("items/altTextDescription");
      headerImages.load("items/altTextDescription");
      footerImages.load("items/altTextDescription");

      // body.shapes requires WordApiDesktop 1.2
      const bodyShapes = context.document.body.shapes;
      const headerShapes = context.document.sections.getFirst().getHeader(Word.HeaderFooterType.primary).shapes;
      const footerShapes = context.document.sections.getFirst().getFooter(Word.HeaderFooterType.primary).shapes;
      bodyShapes.load("items/altTextDescription");
      headerShapes.load("items/altTextDescription");
      footerShapes.load("items/altTextDescription");

      await context.sync();
      
      const bodyImagesArray = bodyImages.items.map((p) => {return p.altTextDescription;});
      const headerImagesArray = headerImages.items.map((p) => {return p.altTextDescription;});
      const footerImagesArray = footerImages.items.map((p) => {return p.altTextDescription;});

      const bodyShapesArray = bodyShapes.items.map((p) => {return p.altTextDescription;});
      const footerShapesArray = footerShapes.items.map((p) => {return p.altTextDescription;});
      const headerShapesArray = headerShapes.items.map((p) => {return p.altTextDescription;});

      const collated = bodyImagesArray.concat(headerImagesArray, footerImagesArray, bodyShapesArray, headerShapesArray, footerShapesArray);

      msl_Log("getAltTextDescriptionList()", "ends normally", MsLilyLogPriority.low_tracking);
      return collated;
    });
  } catch (error) {
    msl_Log("getAltTextDescriptionList()", error, MsLilyLogPriority.all_critical);
    return [];
  };
  
}

/** assign a new UID to any image(s) with duplicate UID
 * @description This is a support function for managing paste operations.
*/
async function fixDuplicateImageUIDs(): Promise<number> {
  
  msl_Log("fixDuplicateImageUIDs()", "starts", MsLilyLogPriority.low_tracking);

  // get array of UIDs
  var listUIDText: string[] = [];
  
  try {
    listUIDText = await getAltTextDescriptionList();
  } catch (error) {
    msl_Log("fixDuplicateImageUIDs()", error, MsLilyLogPriority.all_critical);
    return -1; // swallow
  };

  if (listUIDText.length <= 1)
    return 0; //nothing to do

  msl_Log("fixDuplicateImageUIDs()", "checking " + listUIDText.length + " image UIDs", MsLilyLogPriority.lowest_debug);

  listUIDText.sort(); // sort in-place

  // start at end of array ... pop, check for existing value ... true = duplicate!
  // We don't need to check whether array[0] has a duplicate ... we'll start at array[length] and
  // work down to [0], so it's already been checked.
  var count = 0;

  // remember last checked UID; only need to check that one once. Array.pop() provides string|undefined, so we have to use that.
  var lastCheckedUID: string | undefined = undefined; 

  for(let i = listUIDText.length-1; i > 0; i--) {

    // get & remove last (current) array member ...
    var origUID = listUIDText.pop();

    // if this is same as last UID checked ... skip it. We've already handled that UID
    if (origUID == lastCheckedUID) {
      listUIDText.pop();
      count++; // we already handled this duplicate; count it as done
      continue;
    }

    // remember this UID for next iteration
    lastCheckedUID = origUID;

    // peek at next earlier value. Array is sorted, so duplicates will be next to each other.
    if (origUID == listUIDText[i-1]) {
      count++;

      var XML: MsLilyXMLPartNode;
      try {
        const out = await msl_XMLPartMgr.getByID(origUID); // this is slow ... unavoidable? :(
        if (!out) {
          msl_Log("fixDuplicateImageUIDs()", "failed because getByID() failed.", MsLilyLogPriority.high_errors);
          return -3;
        }
        XML = out;
      } catch (error) {
        msl_Log("fixDuplicateImageUIDs()", error, MsLilyLogPriority.all_critical);
        return -2; // swallow
      };
      
      // now we hunt the duplicates, find by matching altTextDescription; replace UID, copy XML to new UID
      // All images (inline & floating) appear in Shapes collection, so we only check Shapes.
      try {
        await Word.run(async (context) => {

          // shapes can appear in many places ...
          const bodyShapes = context.document.body.shapes;
          const headerShapes = context.document.sections.getFirst().getHeader(Word.HeaderFooterType.primary).shapes;
          const footerShapes = context.document.sections.getFirst().getFooter(Word.HeaderFooterType.primary).shapes;

          bodyShapes.load("items/altTextDescription");
          headerShapes.load("items/altTextDescription");
          footerShapes.load("items/altTextDescription")
          await context.sync(); // catch outside Word.run()

          const allShapes = bodyShapes.items.concat(headerShapes.items, footerShapes.items);

          var first = true;
          var done = false;

          for (const shape of allShapes) {
            if (shape.altTextDescription === origUID) {
              if (first) { // ignore first appearance of the UID ... it's the 'original'
                first = false; 
              } else {
                XML.id = getNewImageTag();
                shape.altTextDescription = XML.id;
                await msl_XMLPartMgr.add(XML); // catch outside Word.run()
                await context.sync(); // catch outside Word.run()
                done = true;
              }
            }
          }

          if (!done)
            msl_Log("fixDuplicateImageUIDs()", "did not find image/shape duplicate to fix.", MsLilyLogPriority.lowest_debug);

        });
      } catch (error) {
        msl_Log("fixDuplicateImageUIDs()", error, MsLilyLogPriority.all_critical);
        return -3; // swallow
      };
    } // end if (this looks like a duplicate UID)
  } // end for(each UID in string[] from getAltTextDescriptionList())

  msl_Log("fixDuplicateImageUIDs()", "ends normally; found " + count + " duplicates", MsLilyLogPriority.low_tracking);
  return count;
}

// MARK: UI CBs
/////////////

async function handlerSizeSelection(event: Event): Promise<void> {
  const selectedValue = selectSize!.value;
  msl_Log("handlerSizeSelection()", `value: ${selectedValue}`, MsLilyLogPriority.lowest_debug);

  // need to edit the staff-size line in textareaAdvanced ...
  const origCode = textareaAdvanced.getValue();
  const newCode = origCode.replace(/#\(\s*set-global-staff-size\s*\d*\s*\)/, "#(set-global-staff-size " + selectedValue + ")");
  setTextAreaContent(textareaAdvanced, newCode);

  // re-render ...
  try {
    await handlerButtonRender();
  } catch (error) {
    msl_Log("handlerSizeSelection()", error, MsLilyLogPriority.all_critical);
    return;
  }
}

async function handlerCheckBoxRaggedRight(event: Event): Promise<void> {

  const checked = checkBoxRaggedRight!.checked ? "t" : "f";

  const origCode = textareaAdvanced.getValue();

  var reRender = false;
  
  // find ragged-right flag ...
  const matchesRaggedRight = origCode.match(/ragged-right\s*=\s*##./);
  if (matchesRaggedRight) {
    const newCode = origCode.replace(/ragged-right\s*=\s*##./, "ragged-right = ##" + checked);
    setTextAreaContent(textareaAdvanced, newCode);
    reRender = true;
  } else {

    // no ragged-right flag, so make one in the \layout section.
    const matchesLayout = origCode.match(/\\layout\s*{/);
    if (matchesLayout) {
      const newCode = origCode.replace(/\\layout\s*{/, "\\layout {\nragged-right = ##" + checked);
      setTextAreaContent(textareaAdvanced, newCode);
      reRender = true;
    } else {
      msl_Log("handlerCheckBoxRaggedRight()", "ends early; cannot find \\layout section to place ragged-right.", MsLilyLogPriority.high_errors);
      return;
    }
  }
  if (reRender) {
    try {
      await handlerButtonRender();
    } catch (error) {
      msl_Log("handlerCheckBoxRaggedRight()", error, MsLilyLogPriority.all_critical);
      return;
    }
  } // end if (reRender)
}

function handlerHeadingConsoleFolding() {
  if (window.getComputedStyle(wrapperConsole).display === "block") {
    wrapperConsole.style.display = "none";
    headingIconConsole.textContent = "+";
  } else {
    wrapperConsole.style.display = "block";
    headingIconConsole.textContent = "-";
  }
}

function handlerHeadingPreviewFolding() {
  if (window.getComputedStyle(buttonRowPreview).display === "block") {
    buttonRowPreview.style.display = "none";
    headingIconPreview.textContent = "+";
  } else {
    buttonRowPreview.style.display = "block";
    headingIconPreview.textContent = "-";
  }
}

/** switch/case for managing tab clicks; calls setTextAreaVisiblity(name of clicked tab) */
async function handlerTabs(event: Event): Promise<void> {
  if (event == null) {
    msl_Log("handlerTabs()", "ends early; failed: incoming event details = null", MsLilyLogPriority.high_errors);
    return;
  }
  const el: HTMLButtonElement | null = <HTMLButtonElement>(event.currentTarget);
  switch(el.id) {
    case "tab-simple": setTextAreaVisibility("textarea-simple"); break;
    case "tab-advanced": setTextAreaVisibility("textarea-advanced"); break;
    case "tab-library": setTextAreaVisibility("textarea-library"); break;
    case "tab-docvars": setTextAreaVisibility("textarea-docvars"); break;
    default: break;
  }
}

async function handlerButtonPreviewZoom(zoomIn: boolean = true): Promise<void> {

  if (zoomIn)
    previewZoom += previewZoomStep;
  else
    previewZoom -= previewZoomStep;
  if (previewZoom > previewZoomMax) previewZoom = previewZoomMax;
  else if (previewZoom < previewZoomMin) previewZoom = previewZoomMin;
  labelPreviewZoom!.innerText = previewZoom + "%";

  try {
    await handlerButtonRender();
  } catch (error) {
    msl_Log("handlerButtonPreviewZoom()", error, MsLilyLogPriority.all_critical);
    throw error;
  }
}

/** reset editor content */
function handlerButtonReset(): void {
  try {
    setTextAreaContent(textareaSimple, msl_lyDefaultCode);
    setTextAreaContent(textareaAdvanced, msl_lyWrapperSimple);
  } catch (error) {
    msl_Log("handlerButtonReset()", error, MsLilyLogPriority.all_critical);
    throw error;
  }
}

/** called by the MsLilyTextEditor widgets when user makes edits... */
async function cbTriggerRender(): Promise<void> {
  // actually, need to first check that a render will work.
  // server update needed: need to run lilypond to test that the code is valid
  msl_Log("cbTriggerRender()", "starts", MsLilyLogPriority.low_tracking);

  if (msl_Rendering == true) {
    msl_Log("cbTriggerRender()", "ends normally (early: rendering mutex).", MsLilyLogPriority.low_tracking);
    return;
  }

  if (msl_AutoRender) {
    msl_AutoRender = false;
    try {
      msl_Log("cbTriggerRender()", "calling handlerButtonRender()", MsLilyLogPriority.lowest_debug);
      await handlerButtonRender();
    } catch (error) {
      msl_Log("cbTriggerRender()", error, MsLilyLogPriority.all_critical)
      return;
    }
    msl_AutoRender = true;
  }
  msl_Log("cbTriggerRender()", "ends normally", MsLilyLogPriority.low_tracking);
}

/**
* collect code, send to render, fetch & display image in taskpane preview element
* s
* @todo Need error handling ... there are lots of steps that could fail; currently only logging.
* */
async function handlerButtonRender(): Promise<void> {

  msl_Log("handlerButtonRender()", "starts", MsLilyLogPriority.low_tracking);

  if (msl_Rendering == true) {
    msl_Log("handlerButtonRender()", "ends normally (early: rendering mutex)", MsLilyLogPriority.medium_warnings);
    return;
  }
  buttonRender!.disabled = true; // while we're rendering ...
  msl_Rendering = true;

  var codeSimpleSnapshot, codeAdvancedSnapshot;
  try {
    // capture now - before user makes changes:
    codeSimpleSnapshot = textareaSimple.getValue();
    codeAdvancedSnapshot = textareaAdvanced.getValue();
    await adjustRenderSize(); // update render size according to selectSize combobox
    await adjustLineWidth(); // either ragged-right, or width of current line of Word text ...
    renderBuffer.resolution = Number(selectResolution.value);
    var addedFlags = "-dresolution=" + renderBuffer.resolution;
    addedFlags += checkBoxTransparent.checked ? " -dpixmap-format=pngalpha" : "";
  } catch (error) {
    msl_Log("handlerButtonRender()", error, MsLilyLogPriority.all_critical);
    buttonRender!.disabled = false;
    msl_Rendering = false;
    return;
  }

  var response: POSTResponse | null = null;
  try {

    const code: string | null = getCode();
    if (!code) {
      msl_Log("handlerButtonRender()", "failed because getCode() failed.", MsLilyLogPriority.high_errors);
      buttonRender.disabled = false;
      msl_Rendering = false;
      return;
    }

    msl_Log("handlerButtonRender()", "calling sendPostRequest()", MsLilyLogPriority.low_tracking);
    response = await sendPostRequest(
      'https://localhost:3000/api/notes',
      { code: JSON.stringify(code),
        lyargs: JSON.stringify(addedFlags),
        resolution: JSON.stringify(renderBuffer.resolution)}
    );
  } catch (error) {
    msl_Log("handlerButtonRender()", error, MsLilyLogPriority.all_critical);
    buttonRender.disabled = false;
    msl_Rendering = false;
    return;
  }
    
  if (response) {

    if (!response.img) {
      msl_Log("", "Render failed. lilypond says:\n" + response.message, MsLilyLogPriority.all_critical);
      textareaSimple.getTextArea()!.style.borderColor = "red";
      textareaSimple.getTextArea()!.style.outline = "none"; // override browser border style

    } else {
      textareaSimple.getTextArea()!.style.borderColor = "black";
      textareaSimple.getTextArea()!.style.outline = "";
      imgPreviewElement.src = "";
      imgPreviewElement.src = `data:image/png;base64,${response.img}`;
    }

    renderBuffer.message = response.message;
    renderBuffer.img = response.img;
    renderBuffer.codeSimple = codeSimpleSnapshot ?? "";
    renderBuffer.codeAdvanced = codeAdvancedSnapshot ?? "";

  } // end if server responded
  else {
    msl_Log("handlerButtonRender()", 'Server returned a failure response (' + typeof(response) + ")'" , MsLilyLogPriority.high_errors);
    if (imgPreviewElement)
      imgPreviewElement.src = "";
  }

  buttonRender!.disabled = false;
  msl_Rendering = false;
  msl_Log("handlerButtonRender()", "ends normally", MsLilyLogPriority.low_tracking);

}

/** support function for handlerButtonInsert(). Inserts renderBuffer.img InlinePicture, sets kerning and alt text.
 * 
 * @returns - true on succes; false if Word.InsertInlinePictureFromBase64() fails (no image inserted)
 */
async function insertImageAsInlinePicture(insertionPoint: Word.Range, uid: string): Promise<boolean> {

  msl_Log("insertImageAsInlinePicture()", "starts", MsLilyLogPriority.low_tracking);
  const context = insertionPoint.context;

  let img: Word.InlinePicture;
  try {
    img = insertionPoint.insertInlinePictureFromBase64(
      <string>renderBuffer.img,
      Word.InsertLocation.end
    );
    img.lockAspectRatio = true;
    img.altTextDescription = uid;
    img.load("height"); // needed later ... may not use, but cheap now and less-cheap later
    await context.sync();
    img.select(Word.SelectionMode.select); // sets image as selected, removes highlight (just pic w/ handles)
  } catch (error) {
    msl_Log("insertImageAsInlinePicture()", error, MsLilyLogPriority.all_critical);
    return false;
  }

  if (Office.context.requirements.isSetSupported("WordApiDesktop", "1.3")) {
    try {
      const drop = img.height * 3 / 10; // vertical align w/ text; rough estimate, generally fine
      img.getRange().font.position = -drop; // not available on Word for Web :'(
      await context.sync(); // await img.load()
    } catch (error) {
      msl_Log("insertImageAsInlinePicture()", error, MsLilyLogPriority.all_critical);
      return false;
    } 
  } else {
    msl_Log("insertImageAsInlinePicture()", "WordApiDesktop 1.3 not supported. Cannot adjust vertical kerning. (TODO)", MsLilyLogPriority.medium_warnings);
  }

  msl_Log("insertImageAsInlinePicture()", "ends normally", MsLilyLogPriority.low_tracking);
  return true;
}

/** support function for handlerButtonInsert(). Inserts renderBuffer.img as Shape, sets kerning and alt text.
 * 
 * @remarks
 * This may be called if (1) this is a new Shape or (2) handleButtonReplace is replacing a floating
 * Shape. In the latter case, renderBuffer.shapeOptions.isNullObject will be false, and the Shape
 * will be inserted with renderBuffer.shapeOptions (copied from the original Shape).
 * 
 * @returns - true on succes; false if Word.InsertInlinePictureFromBase64() fails (no image inserted)
 */
async function insertImageAsShape(insertionPoint: Word.Range, uid: string): Promise<boolean> {
      
  // insert as floating shape. This may be a new image, or a replacement.
  // Check renderBuffer.shapeOptions.isNullObject for replacement data.

  msl_Log("insertImageAsShape()", "starts", MsLilyLogPriority.low_tracking);

  if (!getPNGDimensions(<string>renderBuffer.img)) {
    msl_Log("insertImageAsShape()", "end early; getPNGDimensions() failed. Invalid image data; not inserting.", MsLilyLogPriority.high_errors);
    return false;
  }

  const opts: Word.InsertShapeOptions = <Word.InsertShapeOptions>{
    left: renderBuffer.shapeOptions.left,
    top: renderBuffer.shapeOptions.top,
    height: renderBuffer.shapeOptions.heightPoints,
    width: renderBuffer.shapeOptions.widthPoints
  };
  
  try {
    const img = insertionPoint.insertPictureFromBase64(<string>renderBuffer.img, opts);
    img.load("textWrap");
    await img.context.sync(); // await img.load()

    if (!img) {
      msl_Log("insertImageAsShape()", "end early; insertPictureFromBase64() returned null image. Not inserting.", MsLilyLogPriority.high_errors);
      return false;
    }

    img.select(true);
    img.altTextDescription = uid;
  
    if (!renderBuffer.shapeOptions.isNullObject) {

      img.allowOverlap = !!renderBuffer.shapeOptions.allowOverlap;
      img.rotation = Number(renderBuffer.shapeOptions.rotation)||0;
      img.textWrap.type = renderBuffer.shapeOptions.textWrapType as Word.ShapeTextWrapType;
      //await img.context.sync(); // .side will be validated against .type ... so we have to sync this first.

      // wrap side only applies to specific wrap types
      const wrapType = renderBuffer.shapeOptions.textWrapType;
      if ((wrapType == "Square")||(wrapType == "Tight")||(wrapType == "Through")) {
        img.textWrap.side = renderBuffer.shapeOptions.textWrapSide as Word.ShapeTextWrapSide;
      }
      
      renderBuffer.shapeOptions.isNullObject = true; // reset for next insert
    }

    await img.context.sync(); // sync all these img property changes ...
    msl_Log("insertImageAsShape()", "ends normally", MsLilyLogPriority.low_tracking);
    return true;

  } catch (error) {
    msl_Log("insertImageAsShape()", error, MsLilyLogPriority.all_critical);
    return false;
  } 


}

/**
 * collect preview img, insert into Word Doc at current selection point, format img settings
 * 
 * @remarks
 * This implements the main 'busywork' tasks completed by MsLily. handleInsert() finds the current
 * selection, collapses that to a single point (doesn't overwrite if, for example, a paragraph is)
 * selected, and inserts the pic as an inlinePicture. Then, handleInsert() adjusts image kerning
 * to fit the line (drops image a bit), sets the image alt text, and calls MsLilyXMLPartManager to
 * store the user's code for later retrieval.
 * 
 * @returns - void. Need error handling - currently just logs error messages
 * @todo - error handling; drop Shape to vertical align w/ text (in case user changes to inline)
 */
async function handlerButtonInsert(): Promise<void> {

  msl_Log("handlerButtonInsert()", "starts", MsLilyLogPriority.low_tracking);

  buttonInsert!.disabled = true;

  // if we have no preview image ... or, if the preview image is stale, replace it.
  if ((renderBuffer.img == "")
    ||(renderBuffer.codeAdvanced != textareaAdvanced.getValue())
    ||(renderBuffer.codeSimple != textareaSimple.getValue())) {
    try {
      await handlerButtonRender();
    } catch (error) {
      msl_Log("handlerButtonInsert()", error, MsLilyLogPriority.all_critical);
      return;
    }
  } 

  try {
    await Word.run(async (context) => {

      const sel = context.document.getSelection();
      const insertionPoint = sel.getRange("After"); // collapse to end of selected range
      const uid: string = getNewImageTag();
      await context.sync();

      var success = false;
      if (checkBoxPageAttach.checked) {
        success = await insertImageAsShape(insertionPoint, uid); 
      } else {
        success = await insertImageAsInlinePicture(insertionPoint, uid);
      }

      if (success) {
        await pushEditorsToXML(uid);
        buttonInsert!.disabled = false;
        buttonReplace!.disabled = false; // we've just inserted a new image ... need to allow replacement
      }
      
      msl_Log("handlerButtonInsert()", "ends normally", MsLilyLogPriority.low_tracking);

    }); // end Word.run()
  } catch (error) {
      msl_Log("handlerButtonInsert()", error, MsLilyLogPriority.all_critical);
      return;
    }
} // end handlerButtonInsert()

/**
 * Deletes image at current selection, then calls handlerButtonInsert()
 * 
 * @description this function does not work on Web; requires Word Desktop API.
 */
async function handlerButtonReplace(): Promise<void> {

  msl_Log("handlerButtonReplace()", "starts", MsLilyLogPriority.low_tracking);

  try {
    await Word.run(async (context) => {

      buttonReplace!.disabled = true;

      var sel: Word.Range,
        pics: Word.InlinePictureCollection,
        shapes: Word.ShapeCollection,
        sumPics: number,
        duplicatesCount: number,
        imgUID: string;

      // first, find/delete currently selected MsLily image ...
      sel = context.document.getSelection();
      pics = sel.inlinePictures;
      pics.load("items/altTextDescription");
      shapes = sel.shapes; // requires WordApiDesktop 1.2
      shapes.load("items/altTextDescription");
      
      await context.sync();

      const countPics = pics.items.length ?? 0;
      const countShapes = shapes.items.length ?? 0;
      sumPics = countPics + countShapes;

      imgUID = pics.items[0]?.altTextDescription ?? shapes.items[0]?.altTextDescription ?? "";
      
      // 20261030: weird quirk. An image may be stored once but appear in both collections.
      // if it appears in both collections ... it's actually an InlinePic and we can use the default
      // handleButtonInsert() without changes. If the image is only in ShapesCollection,
      // we need to copy out its properties, tick 'page-attach', and apply/restore the old
      // properties to the new image after it is inserted.
      if ((sumPics == 2)&&(pics.items[0].altTextDescription == shapes.items[0].altTextDescription)) {
        sumPics = 1;
      }

      duplicatesCount = await msl_XMLPartMgr.countDuplicates(imgUID);

      if (sumPics == 1) {

        if (pics.items.length == 1) { //user selected an InlinePicture
                    
          //if image is unique, remove code from doc XML.
          if (duplicatesCount == 0)
            await msl_XMLPartMgr.deleteByID(imgUID);
          pics.items[0].delete();
          checkBoxPageAttach!.checked = false;
          await handlerButtonInsert();

        } else { // user selected a floating Shape

          checkBoxPageAttach!.checked = true; // set panel to floating for next insert

          if (duplicatesCount == 0)
          await msl_XMLPartMgr.deleteByID(shapes.items[0].altTextDescription); // delete old code from XMLPart

          // store old shape properties in renderBuffer.shapeOptions for use by handlerButtonInsert()
          const sh = shapes.items[0]; // we checked/used this array member above
          sh.load("allowOverlap, rotation, textWrap/type, textWrap/side, top, left");
          await context.sync(); 
          renderBuffer.shapeOptions.top = sh.top;
          renderBuffer.shapeOptions.left = sh.left;
          renderBuffer.shapeOptions.allowOverlap = sh.allowOverlap;
          renderBuffer.shapeOptions.rotation = sh.rotation;
          renderBuffer.shapeOptions.textWrapType = sh.textWrap.type;
          renderBuffer.shapeOptions.textWrapSide = sh.textWrap.side;
          renderBuffer.shapeOptions.isNullObject = false;

          shapes.items[0].delete(); // delete old image from document

          await context.sync();

          await handlerButtonInsert(); // insert new image; this will copy settings from renderBuffer.shapeOptions to the new Shape.

        }
      } else { // too many images selected
        msl_Log("handlerButtonReplace()", "end normally; multiple (" + sumPics + ") images selected.", MsLilyLogPriority.low_tracking);
      }

      buttonReplace!.disabled = false; // at end of replacement, the image is still selected :)

    });
  } catch (error) {
    msl_Log("handlerButtonReplace()", error, MsLilyLogPriority.all_critical);
    return;
  }
  
  msl_Log("handlerButtonReplace()", "ends normally", MsLilyLogPriority.low_tracking);

}

/**
 * DEV/DEBUG: delete MsLily's CustomXMLPart in the current document.
 */
async function handlerButtonDeleteAllXML(): Promise<void> {
  try {
    await msl_XMLPartMgr.deleteAll();
  } catch (error) {
    msl_Log("handlerButtonDeleteAllXML", error, MsLilyLogPriority.all_critical);
  }
}

/* DEV/DEBUG: dump doc XML to console. */
async function handlerButtonGetXML(): Promise<void> {
  try {
    const out = await msl_XMLPartMgr.getXML();
    msl_Log("handlerButtonGetXML()", out ?? "[null]", MsLilyLogPriority.lowest_debug);
  } catch (error) {
    msl_Log("handlerButtonGetXML()", error, MsLilyLogPriority.all_critical);
  }
}

/** DEBUG/TESTING */
async function handlerFindDuplicateUIDs(): Promise<void> {
  try {
    await fixDuplicateImageUIDs();
  } catch (error) {
    msl_Log("handlerFindDuplicateUIDs", error, MsLilyLogPriority.all_critical);
  }
}

async function handlerCountDuplicates(this: GlobalEventHandlers, ev: PointerEvent) {
  const start: number = performance.now();
  try {
    await Word.run(async (context) => {
      const imgUID = await getSelectedImageUID(context);
      if (imgUID) {
        await msl_XMLPartMgr.countDuplicates(imgUID);
      } else {
        msl_Log("handlerCountDuplicates()", "no MsLily image selected. Cannot count duplicates.", MsLilyLogPriority.medium_warnings);
      }
    });
  } catch (error) {
    msl_Log("handlerCountDuplicates()", error, MsLilyLogPriority.all_critical);
    return;
  }

  const dur = (performance.now() - start);
  msl_Log("handlerCountDuplicates()", "counting took " + dur.toPrecision(3) + " msec", MsLilyLogPriority.lowest_debug);
}

// MARK: EVENT CBs

/** if user selected MsLily image, return UID; else return null. If newUID is provided, assign that to selected image and return UID.  */
async function getSelectedImageUID(context: Word.RequestContext, newUID: string = ""): Promise<string|null> {

  msl_Log("getSelectedImageUID()", "starts", MsLilyLogPriority.low_tracking);
  const sel = context.document.getSelection();
  var countShapes: number = 0;
  var imgUID: string | null = null;
  var haveDesktopAPI: boolean = false;

  try {
    haveDesktopAPI = Office.context.requirements.isSetSupported("WordApiDesktop", "1.2");
  } catch (error) {
    msl_Log("getSelectedImageUID()", error, MsLilyLogPriority.all_critical);
    return null;
  }  

  if (haveDesktopAPI) { // desktop solution:
    try {
      const shapes = sel.shapes;
      shapes.load("items/altTextDescription");
      await context.sync();
      countShapes = shapes.items.length;
      if (countShapes == 1) {
        if (newUID)
        {
          shapes.items[0].altTextDescription = newUID;
          await context.sync();
        }

        imgUID = shapes.items[0].altTextDescription;
        msl_Log("getSelectedImageUID()", "altTextDescription = " + imgUID, MsLilyLogPriority.lowest_debug);

      }
    } catch (error) {
      msl_Log("getSelectedImageUID()", error, MsLilyLogPriority.all_critical);
      return null;
    }
  } else { // word online solution. TODO: This is not adequate - it misses floating shapes :( Need to search OOXML instead.

    try {
      const pics: Word.InlinePictureCollection = sel.inlinePictures;
      pics.load("items/altTextDescription");
      await context.sync();
      countShapes = pics.items.length;
      if (countShapes == 1) {
        if (newUID)
        {
          pics.items[0].altTextDescription = newUID;
          await context.sync();
        }

        imgUID = pics.items[0].altTextDescription;
        msl_Log("getSelectedImageUID()", "altTextDescription = " + imgUID, MsLilyLogPriority.lowest_debug);
      }
    } catch (error) {
      msl_Log("getSelectedImageUID()", error, MsLilyLogPriority.all_critical);
      return null;
    }      
  }

  if (imgUID && isMsLilyUID(imgUID)) {
    msl_Log("getSelectedImageUID()", "ends normally; found imgUID", MsLilyLogPriority.low_tracking);
    return imgUID;
  }

  msl_Log("getSelectedImageUID()", "ends normally; no imgUID found", MsLilyLogPriority.low_tracking);
  return null;  

}

/** look for MsLily image(s) in current selection. If exactly one found, load its code.
 * 
 * @todo need to check Shape Collection
*/
async function handlerEventSelectionChange(eventArgs: Office.DocumentSelectionChangedEventArgs): Promise<void> {

  msl_Log("handlerEventSelectionChange()", "starts", MsLilyLogPriority.low_tracking);

  let success = await Word.run(async (context) => {

    var imgUID;
    try {
      msl_Log("handlerEventSelectionChange()", "call getSelectedImageUID()", MsLilyLogPriority.low_tracking);
      imgUID = await getSelectedImageUID(context); // checks UID exists & is valid
      if (!imgUID) {
        msl_Log("handlerEventSelectionChange()", "ends normally; no MsLily image selected", MsLilyLogPriority.low_tracking);
        return false;
      }
    } catch (error) {
      msl_Log("handlerEventSelectionChange()", error, MsLilyLogPriority.all_critical);
      return false;
    }
      
    //option 1: we have the code in doc XML:
    try {
      msl_Log("handlerEventSelectionChange()", "call msl_XMLPartMgr.getByID()", MsLilyLogPriority.lowest_debug);
      const node = await msl_XMLPartMgr.getByID(imgUID);
      if (node) {
        setTextAreaContent(textareaSimple, node.codeSimple ?? "");
        setTextAreaContent(textareaAdvanced, node.codeAdvanced ?? "");
        return true;
      }
    } catch (error) {
      msl_Log("handlerEventSelectionChange()", error, MsLilyLogPriority.all_critical);
      return false;
    }
    
    // option 2: not in local doc XML; could be pasted image - query other open panes/docs for code
    var siblingPanelCount: number;
    try {
      msl_Log("handlerEventSelectionChange()", "call msl_BroadcastMgr.ping()", MsLilyLogPriority.lowest_debug);
      siblingPanelCount = await msl_BroadcastMgr!.ping(500); // ping: update panels count (non-blocking)
    } catch (error) {
      msl_Log("handlerEventSelectionChange()", error, MsLilyLogPriority.all_critical);
      return false;
    }
    if (siblingPanelCount > 0) {
      msl_Log("handlerEventSelectionChange()", "call requestData()", MsLilyLogPriority.lowest_debug);

      const found = await requestData(imgUID);
      if (found) {
        msl_Log("handlerEventSelectionChang()", "ends normally; called requestData()", MsLilyLogPriority.low_tracking);
        return true;
      }

      const dialogURL = new URL("commands.html", window.location.href).toString();
      if (Office.context.requirements.isSetSupported("DialogApi")) {
        Office.context.ui.displayDialogAsync(dialogURL, { height: 20, width: 10, displayInIframe: true });
      } else {
        msl_Log("handlerEventSelectionChange()", "cannot display dialog; DialogApi not supported.", MsLilyLogPriority.medium_warnings);
        return false;
      }

    } else {
      msl_Log("handlerEventSelectionChange()", "image found, code missing, no other panes found.", MsLilyLogPriority.medium_warnings);
      return false;
    }
    
  }).catch(function (error) {
      msl_Log("handlerEventSelectionChange()", error, MsLilyLogPriority.all_critical);
      return false;
  }); // end Word.run()

  if (success) {
    buttonReplace!.disabled = false;
  } else {
    buttonReplace!.disabled = true;
  }
  msl_Log("handlerEventSelectionChange()", "ends normally", MsLilyLogPriority.low_tracking);
}

// MARK: CODE MGMT
/////////////

/**
 * Adjust render size (set-global-staff-size) to match size dropdown box
 * 
 * @remarks
 * This is called by handlerButtonRender() to update the code just befor render.
*/
async function adjustRenderSize(): Promise<void>  {
  try {
    const origAdvText = textareaAdvanced.getValue();
    const matches = origAdvText.match("set-global-staff-size\\s*\\d+");
    if (matches) {
      const replacementText = "set-global-staff-size " + selectSize!.value;
      const newText = 
        origAdvText.replace(/set-global-staff-size\s*\d+/, replacementText);
      setTextAreaContent(textareaAdvanced, newText);
    } else {
      // need to insert a set-global-staff-size ...
      // insert it just before \score
      const replacementText = "#(set-global-staff-size " + selectSize!.value + ")\n\n\\score";
      const newText = origAdvText.replace(/\\score/, replacementText);
      setTextAreaContent(textareaAdvanced, newText);
    }
  } catch (error) {
    msl_Log("adjustRenderSize()", error, MsLilyLogPriority.all_critical);
    return;
  }    
}

/**
 * Adjust render width (line-width) to fit width of current document
 * 
 * @remarks called by handlerButtonRender(). TODO: Word Web solution required.
 * 
 */
async function adjustLineWidth(): Promise<void>  {
  msl_Log("adjustLineWidth()", "starts", MsLilyLogPriority.low_tracking);
  try {
    if (!Office.context.requirements.isSetSupported("WordApiDesktop", "1.3")) {
      msl_Log("adjustLineWidth()", "WordApiDesktop 1.3 not supported. Image width must be manually set (A4 default width ~ 159mm).", MsLilyLogPriority.medium_warnings);
      msl_Log("adjustLineWidth()", "ends normally (no API)", MsLilyLogPriority.low_tracking);
      return;
    }
  } catch (error) {
    msl_Log("adjustLineWidth()", error, MsLilyLogPriority.all_critical);
    return;
  }

  try {
    const origAdvText = textareaAdvanced.getValue();
    const matches = origAdvText.match(new RegExp("^"+msl_PlaceholderDynamicLineWidth, "m"));

    if (matches) {
      Word.run(async (context) => {

        const pageSetup = context.document.pageSetup;
        pageSetup.load("pageWidth, leftMargin, rightMargin");
        await context.sync();
        
        const lineWidthMillimeters = Math.round((pageSetup.pageWidth - pageSetup.leftMargin - pageSetup.rightMargin)/72 * 25.4);
        
        const newAdvText = origAdvText.replace(msl_PlaceholderDynamicLineWidth, "line-width = " + lineWidthMillimeters + "\\mm " + msl_PlaceholderDynamicLineWidth);
        setTextAreaContent(textareaAdvanced, newAdvText);

        msl_Log("adjustLineWidth()", "ends normally", MsLilyLogPriority.low_tracking);

      });
    }
  } catch (error) {
    msl_Log("adjustLineWidth()", error, MsLilyLogPriority.all_critical);
    return;
  }
}

/**
* insert textarea-simple into textarea-advanced, then return the result.
*/ 
function getCode(): string | null {
  msl_Log("getCode()", "starts", MsLilyLogPriority.low_tracking);
  try {
    let code: string = textareaAdvanced.getValue() ?? "";
    code = code.replace(msl_PlaceholderSimpleCode, textareaSimple.getValue() + "\n");
    msl_Log("getCode()", "ends normally", MsLilyLogPriority.low_tracking);
    return code;
  } catch (error) {
    msl_Log("getCode()", error, MsLilyLogPriority.all_critical);
    return null;
  }
}

// MARK: RENDER, IPC
///////////

/* post HTTPS request to render image */
async function sendPostRequest(url: string, data: POSTData): Promise<POSTResponse | null> {
  msl_Log("sendPostRequest()", "starts", MsLilyLogPriority.low_tracking);
  try {
    // Axios uses generics <ResponseDataType, AxiosResponseWrapper, RequestDataType>
    const config = { headers: { 'X-API-Token': apiToken } };
    const response = await axios.post<POSTResponse>(url, data, config);

    msl_Log("sendPostRequest()", 'Response data.message: ' + response.data.message, MsLilyLogPriority.lowest_debug);
    msl_Log("sendPostRequest()", "ends normally", MsLilyLogPriority.low_tracking);
    return <POSTResponse>{ message: response.data.message, img: response.data.img };

  } catch (error) {
    msl_Log("sendPostRequest()", error, MsLilyLogPriority.all_critical);
    return null;
  }
} 


async function handleIncomingRequest(data: MsLilyBroadcastDataRequest): Promise<void> {
  msl_Log("handleIncomingRequest()", "starts", MsLilyLogPriority.low_tracking);
  
  try { // search for that UID in XML ...
    const requestUID = data.uid;

    msl_Log("handleIncomingRequest()", "checking UID is valid", MsLilyLogPriority.lowest_debug);
    if (!isMsLilyUID(requestUID)) {
      msl_Log("handleIncomingRequest()", "ends early; incoming UID is not valid.", MsLilyLogPriority.medium_warnings);
      return;
    }

    await Word.run(async () => {
      msl_Log("handleIncomingRequest()", "calling msl_XMLPartMgr.getByID()", MsLilyLogPriority.lowest_debug);
      const node = await msl_XMLPartMgr.getByID(requestUID);
      if (node) {
          msl_Log("handleIncomingRequest()", "got requested data, calling BCMgr.postResponse()", MsLilyLogPriority.lowest_debug);
          msl_BroadcastMgr.postResponse(
          <MsLilyBroadcastDataResponse>{
            typeof: "MsLilyBroadcastDataResponse",
            uid: requestUID,
            dat1: node
          }
        );
      }
    });
  } catch (error) {
    msl_Log("handleIncomingRequest()", error, MsLilyLogPriority.all_critical);
    return;
  }
  msl_Log("handleIncomingRequest()", "ends normally", MsLilyLogPriority.low_tracking);
}

/** assign incoming data to the  */
async function handleIncomingResponse(data: MsLilyBroadcastDataResponse): Promise<void> {
  msl_Log("handleIncomingResponse()", "starts", MsLilyLogPriority.low_tracking);

  try {
    const node = <MsLilyXMLPartNode>(data.dat1); // read incoming data ...

    setTextAreaContent(textareaSimple, node.codeSimple ?? "");
    setTextAreaContent(textareaAdvanced, node.codeAdvanced ?? "");

    const newUID = getNewImageTag(); // now, assign a new UID ...

    await Word.run(async (context) => { // save/update img  XML entry
      const imgUID = await getSelectedImageUID(context, newUID); // find/select our image, assign new UID
      if (imgUID != newUID)
      {
        msl_Log("handleIncomingResponse()", "rec'd metadata, but error changing UID of image. Cannot save data.", MsLilyLogPriority.high_errors);
        return;
      }
      await pushEditorsToXML(imgUID); // save to XML part
    });
  } catch (error) {
    msl_Log("handleIncomingResponse()", error, MsLilyLogPriority.all_critical);
    return;
  }
  msl_Log("handleIncomingResponse()", "ends normally", MsLilyLogPriority.low_tracking);
}

/** send a request for data; wait for response until timeout milliseconds.
 * 
 * @returns true if msl_BroadcastMgr caught a response before timeout 
*/
async function requestData(imgUID: string, timeout: number = msl_BroadcastRequestTimeout): Promise<boolean> {
  msl_Log("requestData()", "runs", MsLilyLogPriority.low_tracking);

  try {
     msl_BroadcastMgr.postRequest(<MsLilyBroadcastDataRequest>{
      typeof: "MsLilyBroadcastDataRequest",
      uid: imgUID
    });
  } catch (error) {
    msl_Log("requestData()", error, MsLilyLogPriority.all_critical);
    return false;
  }

  var timer: number = 0;
  while(timer < timeout) {

    // if nolonger waiting for a response ... break
    if (!msl_BroadcastMgr.isWaiting()) {
      msl_Log("requestData()", "ends normally (data rec'd)", MsLilyLogPriority.low_tracking);
      return true;
    }

    try {
    await sleep(100); // sleep 100ms 
    } catch (error) {
      msl_Log("requestData()", error, MsLilyLogPriority.all_critical);
      return false;
    }    

    timer += 100;   
  }

  msl_Log("requestData()", "ends normally (no data collected)", MsLilyLogPriority.low_tracking);
  return false;
}

// MARK: MAIN
//////////

// set up internals ...
Office.onReady(async (info) => {

  msl_Log("Office.onReady()", "starts", MsLilyLogPriority.low_tracking);

  // find & init HTML elements in our taskpane
  try {
    msl_Log("Office.onReady()", "calling initHTMLElements", MsLilyLogPriority.lowest_debug);
    await initHTMLElements(info);
  } catch (error) {
    msl_Log("Office.onReady()", error, MsLilyLogPriority.all_critical);
    throw new Error("Office.onReady(): failed. Caught error from initHTMLElements()." + error);
  }

  setTaskpaneWidth();

  try {   // It would be really weird to fail here - the constructor doesn't throw.
    msl_Log("Office.onReady()", "creating msl_XMLPartMgr", MsLilyLogPriority.lowest_debug);
    msl_XMLPartMgr = new MsLilyXMLPartManager(msl_XMLURI);
  } catch (error) {
    msl_Log("Office.onReady()", error, MsLilyLogPriority.all_critical);
    throw new Error("Office.onReady(): failed. Caught error while initializing msl_XMLPartMgr." + error);
  }
  
  try { // this constructor throws on error
    msl_Log("Office.onReady()", "creating msl_BroadcastMgr", MsLilyLogPriority.lowest_debug);
    msl_BroadcastMgr = new MsLilyBroadcastManager(msl_panelID, taskpaneLogElement);
    msl_BroadcastMgr.setIncomingResponseHandler(handleIncomingResponse);
    msl_BroadcastMgr.setIncomingRequestHandler(handleIncomingRequest);
  } catch (error) {
    msl_Log("Office.onReady()", error, MsLilyLogPriority.all_critical);
    throw new Error("Office.onReady(): Caught error while initializing msl_BroadcastMgr." + error);
  }

  msl_AutoRender = true; // keep this last/late in init

  msl_Log("Office.onReady()", "MsLily startup success!\n", MsLilyLogPriority.low_tracking);
});