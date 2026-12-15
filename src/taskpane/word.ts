/* word.ts
CHANGES
202610XX - dentonlt; first version, based on MS sample project
*/

/* global document, Office, Word */

// general modules
import axios from 'axios';

// import prism-code-editor: this is dynamically loaded during OnLoad.

// MsLily modules
import MsLilyXMLPartManager, { MsLilyXMLPartNode } from './MsLilyXMLPartMgr';
import MsLilyBroadcastManager, { MsLilyBroadcastDataRequest, MsLilyBroadcastDataResponse } from './MsLilyBroadcastMgr';
import MsLilyTextArea, { MsLilyHistoryRecord } from './MsLilyTextArea';

// MARK: TYPES & CONST
//////

// interfaces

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
  isNullObject : boolean;
  uid : string;
  top : number;
  left : number;
  heightPixels : number;
  widthPixels : number;
  heightPoints : number;
  widthPoints : number;
  allowOverlap : boolean;
  rotation : number;
  textWrapType: Word.ShapeTextWrapType | "Inline" | "Square" | "Tight" | "Through" | "TopBottom" | "Behind" | "Front",
  textWrapSide : Word.ShapeTextWrapSide | "None" | "Both" | "Left" | "Right" | "Largest"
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
  resolution : number;
  shapeOptions : ShapeOptions;
}

//// API Token
var apiToken : string = ""

declare global {
  interface Window {
    API_TOKEN : string
  }
}

//// HTML elements
var taskpaneLogElement: HTMLTextAreaElement | null;
var textareaSimple: MsLilyTextArea | null;
var textareaAdvanced: MsLilyTextArea | null;
var textareaLibrary: HTMLTextAreaElement | null;
var textareaDocVars: HTMLTextAreaElement | null;
var divButtonRowEditor: HTMLDivElement | null;
var selectSize: HTMLSelectElement | null;
var selectResolution: HTMLSelectElement | null;
var checkBoxRaggedRight: HTMLInputElement | null;
var checkBoxTransparent: HTMLInputElement | null;
var checkBoxPageAttach: HTMLInputElement | null;
var checkBoxAutoRender: HTMLInputElement | null;
var buttonReplace: HTMLButtonElement | null;
var imgPreviewElement: HTMLImageElement | null;
var labelPreviewZoom: HTMLLabelElement | null;
var buttonRender: HTMLButtonElement | null;
var buttonInsert: HTMLButtonElement | null;
var buttonPreviewZoomIn: HTMLButtonElement | null;
var buttonPreviewZoomOut: HTMLButtonElement | null;
var buttonLocalBrowserClipboardShow: HTMLButtonElement | null;

// flags, settings
var logVerbosity: any = 0;
var msLilyImageSelected: boolean = false;

//// BUFFERS

var shapeOptionsBuffer = <ShapeOptions>{
  isNullObject : true,
};

var renderBuffer = <RenderBuffer>{
  uid : "",
  codeSimple : "",
  codeAdvanced : "",
  img: "",
  message: "",
  resolution: 300,
  shapeOptions: <ShapeOptions>{
    isNullObject : true
  }
};

var renderResolution = 300;

var previewZoom = 100;
var previewZoomMax = 250;
var previewZoomMin = 50;
var previewZoomStep = 10;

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
var msl_XMLPartMgr : MsLilyXMLPartManager | null = null; // initialised in OnReady()
var msl_BroadcastMgr : MsLilyBroadcastManager | null = null; // initialised in OnReady()

// BroadcastChannel Management
const msl_panelID = crypto.randomUUID();

// flag for turning on/off auto-rendering
var msl_AutoRender = false;

// MARK: SUPPORT, UI
///////////


/**
 * called by OnReady(); assigns UI elements to variables, attaches handlers 
 */
async function getHTMLElementHandles(): Promise<void> {

  // get API token from HTML ...
  apiToken = window.API_TOKEN;

  // inject build time into HTML
  const buildtag = document.getElementById("buildtag") as HTMLDivElement;
  if(buildtag) {
    buildtag!.textContent = "build: " + process.env.BUILD_TIME!;
  }

  // TODO: all these need checks before assignment ...

  // Textarea Editor
  buttonRender = document.getElementById("button-render") as HTMLButtonElement;
    buttonRender!.onclick = handlerButtonRender;

  buttonInsert = document.getElementById("button-insert") as HTMLButtonElement;
    buttonInsert!.onclick = handlerButtonInsert;

  
  buttonReplace = document.getElementById("button-replace") as HTMLButtonElement;
  if(Office.context.requirements.isSetSupported("WordApiDesktop", "1.2")) {
    buttonReplace!.onclick = handlerButtonReplace;
  } else {
    taskpaneLog("'Replace' not yet possible on Word for Web; supported on Win Desktop.");
    buttonReplace.hidden = true;
  }

  document.getElementById("button-reset")!.onclick = handlerButtonReset;
  document.getElementById("tab-simple")!.onclick = handlerTabs;  
  document.getElementById("tab-advanced")!.onclick = handlerTabs;
  document.getElementById("tab-library")!.onclick = handlerTabs;
  document.getElementById("tab-docvars")!.onclick = handlerTabs;

  // Textarea Console
  document.getElementById("button-clearConsole")!.onclick = function() {
    if(taskpaneLogElement) {
      taskpaneLogElement.value = "";
    }
  };

  document.getElementById("button-fixDuplicateUIDs")!.onclick = handlerFindDuplicateUIDs;
  document.getElementById("button-countDuplicates")!.onclick = handlerCountDuplicates;
  
  // set up lilypond code editors. MsLilyTextArea throws on failed constructor, getElementById may return null.
  try {
    textareaSimple = new MsLilyTextArea(document.getElementById("textarea-simple") as HTMLTextAreaElement, taskpaneLogElement, cbTriggerRender);
    setTextAreaContent(textareaSimple!, msl_lyDefaultCode);

    textareaAdvanced = new MsLilyTextArea(document.getElementById("textarea-advanced") as HTMLTextAreaElement, taskpaneLogElement, cbTriggerRender);
    setTextAreaContent(textareaAdvanced!, msl_lyWrapperSimple);
  } catch (err) {
    taskpaneLog("MsLilyTextArea allocation threw an error. Using default HTMLTextAreaElement(s). Message:" + err)
  }


  textareaLibrary = document.getElementById("textarea-library") as HTMLTextAreaElement;
  textareaDocVars = document.getElementById("textarea-docvars") as HTMLTextAreaElement;
  divButtonRowEditor = document.getElementById("div-button-row-editor") as HTMLDivElement;
  setTextAreaVisibility("textarea-simple"); // sets this one visible, others hidden
  selectSize = document.getElementById("select-size") as HTMLSelectElement;
    selectSize!.selectedIndex = 10; // set to default
    selectSize!.addEventListener('change', handlerSizeSelection);
  selectResolution = document.getElementById("select-resolution") as HTMLSelectElement;
    selectResolution!.selectedIndex = 1; // default = 300dpi
    selectResolution!.addEventListener('change', handlerButtonRender);

  checkBoxRaggedRight = document.getElementById("checkbox-ragged-right") as HTMLInputElement;
    checkBoxRaggedRight.addEventListener('change', handlerCheckBoxRaggedRight);
    checkBoxRaggedRight.checked = true;
  checkBoxTransparent = document.getElementById("checkbox-transparent") as HTMLInputElement;
    checkBoxTransparent.checked = true;
    checkBoxTransparent.onclick = handlerButtonRender;
  checkBoxPageAttach = document.getElementById("checkbox-pageAttach") as HTMLInputElement;
    checkBoxPageAttach.checked = false;
  if(Office.context.requirements.isSetSupported("WordApiDesktop", "1.2") == false) {
    checkBoxPageAttach.disabled = true;
    taskpaneLog("page-attach on Word Desktop; not yet on Word for Web.");
    // TODO: support page-attach by editing OOXML ...
  }

  checkBoxAutoRender = document.getElementById("checkbox-autoRender") as HTMLInputElement;
    checkBoxAutoRender.checked = true;
    checkBoxAutoRender.onclick = () => { msl_AutoRender = checkBoxAutoRender!.checked; }

  imgPreviewElement = document.getElementById("img-preview") as HTMLImageElement;
  imgPreviewElement.onload = () => {
      const scale = (96 / renderBuffer.resolution)*(previewZoom/100); // CSS px per image px, if rendered at 101 dpi
      imgPreviewElement!.style.width = (imgPreviewElement!.naturalWidth * scale) + 'px';
  }

  buttonPreviewZoomIn = document.getElementById("button-previewZoomIn") as HTMLButtonElement;
  buttonPreviewZoomOut = document.getElementById("button-previewZoomOut") as HTMLButtonElement;
  labelPreviewZoom = document.getElementById("label-previewZoom") as HTMLLabelElement;
  buttonPreviewZoomIn!.onclick = () => { previewZoom += previewZoomStep;
    if(previewZoom > previewZoomMax) previewZoom = previewZoomMax;
    else if (previewZoom < previewZoomMin) previewZoom = previewZoomMin;
    labelPreviewZoom!.innerText = previewZoom + "%";
    handlerButtonRender();
  }
  buttonPreviewZoomOut!.onclick = () => { previewZoom -= previewZoomStep;
    if(previewZoom > previewZoomMax) previewZoom = previewZoomMax;
    else if (previewZoom < previewZoomMin) previewZoom = previewZoomMin;
    labelPreviewZoom!.innerText = "" + previewZoom + "%";
    handlerButtonRender();
  }

  // Document Event Handlers
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, handlerEventSelectionChange, function (result) {
        /*if (result.status === Office.AsyncResultStatus.Succeeded) {
            taskpaneLog("Successfully registered selection event listener.");
        } else {*/
      if(result.error?.message) {
        taskpaneLog("Error registering selection event listener: " + result.error?.message);
      }
        //}
    });
  
 /* window.addEventListener("beforeUnload", () => {
    // load countActiveTaskpanes from localbrowser.storage
    const rawData : string | null = localStorage.getItem(msl_StorageKeyCountTaskpanes);
    if(rawData) {
      var count : number = JSON.parse(rawData);

      console.log("handlerUnload() runs; at read, count = " + count);

      if(count > 0) {
        count--;
        if(count > 0)
          localStorage.setItem(msl_StorageKeyCountTaskpanes, JSON.stringify(count));
        else {
           console.log("handlerUnload(): called manager to clear clipboard.")
        }
      } else {
        // count <= 0, which is bad.
        console.log("handlerUnload(): rec'd count = " + count + ". Aborting");
      }
    } else {
      console.log("handlerUnload() rec'd no data from localStorage. Aborting.");
    }
  });//*/

  /* var pKey = Office.context.partitionKey
  if(pKey) {
    taskpaneLog("Partition Key is valid - yay!")

    // get data from local storage ... if possible.
    const v = localStorage.getItem(pKey+"clipboard");
    if(v) {
      taskpaneLog("clipboard data: " + v)
    } else {
      taskpaneLog("v undefined or null ... trying to push into localStorage.");
      localStorage.setItem(pKey+"clipboard", "hello world")
    }
  } else {
    taskpaneLog("no partition key found. trying to push ...");
    pKey = "MsLily";
    // get data from local storage ... if possible.
    const v = localStorage.getItem(pKey+"clipboard");
    if(v) {
      taskpaneLog("clipboard data: " + v)
      localStorage.removeItem(pKey+"clipboard");
    } else {
      taskpaneLog("v undefined or null ... trying to push into localStorage.");
      localStorage.setItem(pKey+"clipboard", "hello world")
    }
    
    const fn = localStorage.getItem(pKey+"FileOne");
    if(fn) {
      taskpaneLog("found fn.");
      taskpaneLog("fn = " + fn);
      localStorage.removeItem(pKey+"FileOne");
    } else {
      taskpaneLog("Setting fn");
      const foo = Office.context.document.url;
      localStorage.setItem(pKey+"FileOne", foo);
    } */

  document.addEventListener("keypress", (event: KeyboardEvent) => {
    var handled = false;
    if(event.ctrlKey == true) {
      switch(event.code) {

        case "KeyR":
          // taskpaneLog("Caught Ctrl+R: calling render.");
          handlerButtonRender();
          handled = true;
          break;
        
        case "KeyI":
          // taskpaneLog("Caught Ctrl+I: calling insert.");
          handlerButtonInsert();
          handled = true;
          break;
        
        case "KeyT":
          // taskpaneLog("Caught Ctrl+T: calling reset.");
          handlerButtonReset();
          handled = true;
          break;

        case "KeyP":
          // taskpaneLog("Caught Ctrl+P: calling replace.");
          handlerButtonReplace();
          handled = true;
          break;

        default:
          break;
      }
    }
    
    if(handled) {
      event.preventDefault();
      event.stopPropagation();
    }

  });
  /*textareaSimple.addEventListener("keyup", (event: KeyboardEvent) => {
    taskpaneLog("Ctrl/Key/Code = " + event.ctrlKey + "/" + event.key + "/" + event.code);
  });*/
}

/**
 * Log messages to HTML element and (optionally) console.
 *
 * @remarks
 * Writes msg to console if tee is true. If verbosity > logVerbosity, appends
 * msg to taskpaneLogElement and scrolls to end.
 *
 * @param msg - incoming message
 * @param verbosity - optional; write msg if verbosity > logVerbosity
 * @param tee - optional; copy msg to console.log()
 * 
 */
function taskpaneLog(msg: string, { verbosity = 5, tee = false }: { verbosity?: any; tee?: boolean } = {}) : void {
  try {
    if(tee) console.log(msg); // duplicate to console
    if ((!taskpaneLogElement)||(verbosity < logVerbosity)) return; // nothing to do

    taskpaneLogElement.value += msg + "\n"; // append text
    taskpaneLogElement.scrollTop = taskpaneLogElement.scrollHeight; // snap to newest content

  } catch (error) {
    // swallow/ignore ... this fxn may be called during clalbacks, so we can't fail
  }
}

/** log error; handles unknown thrown error object */
function logError(where: string, error: unknown): void {
  const msg = "Caught error: " +
    (error instanceof OfficeExtension.Error
      ? `${where}: ${error.code}: ${error.message} ${JSON.stringify(error.debugInfo)}`
      : `${where}: ${String(error)}`);
  taskpaneLog(msg);
  console.error(msg);
}

/** Kudos to GeeksForGeeks. Adapted from:
 * https://www.geeksforgeeks.org/javascript/how-to-wait-n-seconds-in-javascript/
*/
async function sleep(ms : number) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/** tests whether binaryData matches PNG format. Returns true/false.
   * */
function getPNGDimensions(binaryData : string) : boolean {
  
  // convert binaryData from base64 string to Uint8Array
  const bin = atob(binaryData);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }

  if(bytes.length >= 29) {

    // set up DataView on incoming binaryData ...
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

    // check for 8-byte PNG signature (https://www.w3.org/TR/png-3/#5PNG-file-signature)
    if (dv.getUint32(0) == 0x89504E47 && dv.getUint32(4) == 0x0D0A1A0A) {
      
      // Look for opening IHDR Chunk 0x49484452 (https://www.w3.org/TR/png-3/#11IHDR)
      if (dv.getUint32(12) == 0x49484452) {
        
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
  
        taskpaneLog("getPNGDimensions(): PNG dimensions read: " + renderBuffer.shapeOptions.widthPixels + " x " + renderBuffer.shapeOptions.heightPixels);

        return true;

      } else {
        taskpaneLog("getPNGDimensions(): IHDR chunk incorrect. False.");
      }
    } else {
      taskpaneLog("getPNGDimensions(): header signature incorrect. False.");
    }
  } else { // binaryData too short for PNG
    taskpaneLog("getPNGDimensions(): incoming data too short for PNG. False.");
  }
  return false;
}

/** generate new UID using msl_VarNameHead + crypto.randomUUID() */
function getNewImageTag(): string {
  return msl_VarNameHead + crypto.randomUUID();
}

/** if possible, set taskpane width (requires TaskPaneApi 1.1) */
function setTaskpaneWidth() : void {
  // Set TaskPane width (knock on wood...)
  // Check if the host application supports TaskPaneApi 1.1
  if (Office.context.requirements.isSetSupported('TaskPaneApi', '1.1')) {
    try {
      const targetWidth = 480; // Width in pixels
      Office.extensionLifeCycle.taskpane.setWidth(targetWidth);
    } catch (error) {
      console.error('Caught error when setting taskpane width:', error);
    }
  } else {
    console.warn('Cannot set taskpane width - TaskPaneApi 1.1 not supported.');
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
async function setTextAreaVisibility(visibleArea: string = "textarea-simple") : Promise<void> {

  // note there is no error check here - an incoming "foo" will hide them all.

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

  if(!validTextArea) {
    taskpaneLog(visibleArea + "is not a valid element. Ignoring request.");
    return;
  }

  // taskpaneLog("setTextAreaVisibility(): displaying " + visibleArea);

  const tas = textareaSimple!.getTextArea();
  const taa = textareaAdvanced!.getTextArea();
  if(tas) tas.style.display = (visibleArea == "textarea-simple") ? "block" : "none";
  if(taa) taa.style.display = (visibleArea == "textarea-advanced") ? "block" : "none";
  textareaLibrary!.style.display = (visibleArea == "textarea-library") ? "block" : "none";
  textareaDocVars!.style.display = (visibleArea == "textarea-docvars") ? "block" : "none";
  
  // show buttons when editor is up... else hide
  divButtonRowEditor!.style.visibility = ((visibleArea == "textarea-simple") || (visibleArea == "textarea-advanced")) ? "visible" : "hidden";

}

/**
 * replace el.value with text. Undo support is experimental.
 * 
 * @param el - target textarea element 
 * @param text - source text for placement into el
 */
function setTextAreaContent(el : MsLilyTextArea, text : string) : void {
  //* EXPERIMENTAL: using execCommand() allows undo, but not redo ... :'( ... and only one textarea at a time gets 'undone'. Hard problem.
  /*setTextAreaVisibility(el.getAttribute("id")!); // make sure it's visible, or we can't give it focus ...
  el.focus();
  el.select();
  document.execCommand('insertText', false, text);
  setTextAreaVisibility("textarea-simple"); // default ...*/
  //*/

  el.setValue(text);

}

/** checks for msl_VarNameHead at start of uid string */
function isMsLilyUID(uid : string | null) : boolean {
  
  if(!uid)
    return false;

  const len = msl_VarNameHead.length;

  if(uid.length <= len)
    return false; // too short to be valid UID

  const uidHead = uid.slice(0, len);
  
  if(uidHead == msl_VarNameHead)
    return true;

  return false;
}

/** read editors, push into XML as belonging to uid */
async function pushEditorsToXML(uid : string) : Promise<void> {
  // store editor panel code in customXMLPart:
  taskpaneLog("Pushing editor code to " + uid);
  try {
    await Word.run(async (context) => {
      await msl_XMLPartMgr!.add(<MsLilyXMLPartNode>{
        id : uid,
        codeSimple : textareaSimple!.getValue(),
        codeAdvanced : textareaAdvanced!.getValue(),
        });
    });
  } catch (error) {
    if (error instanceof OfficeExtension.Error) {
      const msg : string = "pushEditorsToXML() caught error: " + error.code + " " + error.message + " " + error.debugInfo;
      console.error(msg);
    } else {
      const msg : string = "pushEditorsToXML() caught error: " + error;
      console.error(msg);
    }
  }
}

/** load AltTextDescription from all images in doc; store in local buffer
 * 
 * @description This is a support function for managing paste operations.
 * @todo 20261126 This is incomplete ... specifically missing textbox images :'(
*/
async function getAltTextDescriptionList() : Promise<string[]> {

  if (Office.context.requirements.isSetSupported("WordApiDesktop", "1.2")) {

    return Word.run(async (context) => {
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

      return collated;
    });
  } else {
    taskpaneLog("getAltTextDescriptionList(): WordApiDesktop 1.2 not supported. Cannot read AltTextDescription from images.");
    return []; // return empty array
  }
}

/** assign a new UID to any image(s) with duplicate UID
 * @description This is a support function for managing paste operations.
*/
async function fixDuplicateImageUIDs() : Promise<number> {
  
  // get array of UIDs
  const listUIDText = await getAltTextDescriptionList();

  if(listUIDText.length <= 1)
    return 0; //nothing to do

  // taskpaneLog("fixDuplicateImageUIDs(): checking " + listUIDText.length + " image UIDs ...");

  listUIDText.sort(); // sort in-place

  // start at end of array ... pop, check for existing value ... true = duplicate!
  // We don't need to check whether array[0] has a duplicate ... we'll start at array[length] and
  // work down to [0], so it's already been checked.
  var count = 0;

  // remember last checked UID; only need to check that one once. Array.pop() provides string|undefined, so we have to use that.
  var lastCheckedUID : string | undefined = undefined; 

  for(let i = listUIDText.length-1; i > 0; i--) {

    // get & remove last (current) array member ...
    var origUID = listUIDText.pop();

    // if this is same as last UID checked ... skip it. We've already handled that UID
    if(origUID == lastCheckedUID) {
      listUIDText.pop();
      count++; // we already handled this duplicate; count it as done
      continue;
    }

    // remember this UID for next iteration
    lastCheckedUID = origUID;

    // peek at next earlier value. Array is sorted, so duplicates will be next to each other.
    if(origUID == listUIDText[i-1]) {
      count++;
      const start = performance.now();

      const XML = await msl_XMLPartMgr!.getByID(origUID); // this is slow ... unavoidable? :(
      
      // now we hunt the duplicates, find by matching altTextDescription; replace UID, copy XML to new UID
      // All images (inline & floating) appear in Shapes collection, so we only check Shapes.
      await Word.run(async (context) => {

        // shapes can appear in many places ...
        const bodyShapes = context.document.body.shapes;
        const headerShapes = context.document.sections.getFirst().getHeader(Word.HeaderFooterType.primary).shapes;
        const footerShapes = context.document.sections.getFirst().getFooter(Word.HeaderFooterType.primary).shapes;

        bodyShapes.load("items/altTextDescription");
        headerShapes.load("items/altTextDescription");
        footerShapes.load("items/altTextDescription")
        await context.sync();

        const allShapes = bodyShapes.items.concat(headerShapes.items, footerShapes.items);

        var first = true;
        var done = false;

        try {
          for (const shape of allShapes) {
            if (shape.altTextDescription === origUID) {
              if(first) { // ignore first appearance of the UID ... it's the 'original'
                first = false; 
              } else {
                XML.id = getNewImageTag();
                shape.altTextDescription = XML.id;
                await msl_XMLPartMgr!.add(XML); // this adds a copy of the XML under the new tag ...
                await context.sync();
                taskpaneLog("Fixed Shape: " + origUID + " -> " + XML.id);
                done = true;
              }
            }
          }
        } catch (error) {
          taskpaneLog("fixDuplicateImageUIDs(): caught error while hunting for duplicates: " + error);
        }
        //*/

        if(!done) {
          taskpaneLog("fixDuplicateImageUIDs(): did not find image/shape duplicate to fix. Failed.");
        }

      });
      const dur = performance.now() - start;
      taskpaneLog("Fix took " + dur + "ms");
    } // end if (this looks like a duplicate UID)
  } // end for(each UID in string[] from getAltTextDescriptionList())

  taskpaneLog("fixDuplicateImageUIDs(): found " + count + " duplicates");
  return count;
}

// MARK: UI CBs
/////////////

async function handlerSizeSelection(event : Event) : Promise<void> {
  const selectedValue = selectSize!.value;
  taskpaneLog(`selectSize value: ${selectedValue}`, {tee: true});

  // need to edit the staff-size line in textareaAdvanced ...
  const origCode = textareaAdvanced!.getValue();
  const newCode = origCode.replace(/#\(\s*set-global-staff-size\s*\d*\s*\)/, "#(set-global-staff-size " + selectedValue + ")");
  setTextAreaContent(textareaAdvanced!, newCode);

  // re-render ...
  await handlerButtonRender();
}

async function handlerCheckBoxRaggedRight(event : Event) : Promise<void> {
  const checked = checkBoxRaggedRight!.checked ? "t" : "f";

  const origCode = textareaAdvanced!.getValue();

  var reRender = false;
  
  // find ragged-right flag ...
  const matchesRaggedRight = origCode.match(/ragged-right\s*=\s*##./);
  if(matchesRaggedRight) {
    const newCode = origCode.replace(/ragged-right\s*=\s*##./, "ragged-right = ##" + checked);
    setTextAreaContent(textareaAdvanced!, newCode);
    reRender = true;
  } else {

    // no ragged-right flag, so make one in the \layout section.
    const matchesLayout = origCode.match(/\\layout\s*{/);
    if(matchesLayout) {
      const newCode = origCode.replace(/\\layout\s*{/, "\\layout {\nragged-right = ##" + checked);
      setTextAreaContent(textareaAdvanced!, newCode);
      reRender = true;
    } else {
      taskpaneLog("handlerCheckBoxRaggedRight() caught click, but cannot find \layout section to place ragged-right. Ignoring.");
    }
  }
  if(reRender)
    await handlerButtonRender();
}

/** switch/case for managing tab clicks; calls setTextAreaVisiblity(name of clicked tab) */
async function handlerTabs(event: Event): Promise<void> {

  if(event == null) {
    taskpaneLog("handlerTabs() failed: incoming event details = null");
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

// reset the editor content
function handlerButtonReset() : void {
  // taskpaneLog("handlerReset() runs");
  setTextAreaContent(textareaSimple!, msl_lyDefaultCode);
  setTextAreaContent(textareaAdvanced!, msl_lyWrapperSimple);
}

/** this is called by the MsLilyTextEditor widgets when user makes edits... */
async function cbTriggerRender() : Promise<void> {
  // actually, need to first check that a render will work.
  // server update needed: need to run lilypond to test that the code is valid
  if(msl_AutoRender) {
    msl_AutoRender = false;
    await handlerButtonRender();
    msl_AutoRender = true;
  }
}

/**
* collect code, send to render, fetch & display image in taskpane preview element
* s
* @todo Need error handling ... there are lots of steps that could fail; currently only logging.
* */
async function handlerButtonRender() : Promise<void> {

  taskpaneLog("Calling Lilypond. Awaiting render ... ");

  // need to capture this now. taskpane content may change before save to renderBuffer (below).
  const codeSimpleSnapshot = textareaSimple!.getValue();
  const codeAdvancedSnapshot = textareaAdvanced!.getValue();

  adjustRenderSize(); // update render size according to selectSize combobox
  adjustLineWidth(); // either ragged-right, or width of current line of Word text ...

  renderBuffer.resolution = Number(selectResolution!.value);
  var addedFlags = "-dresolution=" + renderBuffer.resolution;
  addedFlags += checkBoxTransparent!.checked ? " -dpixmap-format=pngalpha" : "";
  // taskpaneLog("addedFlags = " + addedFlags);
  // taskpaneLog("handlerButtonRender(): LyArgs = " + addedFlags);
  // taskpaneLog("handlerButtonRender(): Resolution = " + renderBuffer.resolution);

  var imgEl = document.getElementById("img-preview") as HTMLImageElement;
  buttonRender!.disabled = true;
  await sendPostRequest(
    'https://localhost:3000/api/notes',
    { code: JSON.stringify(getCode()),
      lyargs: JSON.stringify(addedFlags),
      resolution: JSON.stringify(renderBuffer.resolution)}
    ).then((response) => {
    
    buttonRender!.disabled = false;
    if (response) {

      if (!response.img) {
        taskpaneLog("Render failed. lilypond says:\n" + response.message, {tee: true});
        textareaSimple!.getTextArea()!.style.borderColor = "red";
        textareaSimple!.getTextArea()!.style.outline = "none"; // override browser border style

      } else {
        taskpaneLog("Render: success!", {tee:true});
        textareaSimple!.getTextArea()!.style.borderColor = "black";
        textareaSimple!.getTextArea()!.style.outline = ""; // let browser manage border style

        // copy image into taskpane previewer
        if (!imgEl) {
          taskpaneLog('Error finding image element - cannot preview', {tee: true});
        }
        else {
          imgEl.src = "";
          imgEl.src = `data:image/png;base64,${response.img}`;
        }
      }

      // copy our render data into global buffer ...
      renderBuffer.message = response.message;
      renderBuffer.img = response.img;
      renderBuffer.codeSimple = codeSimpleSnapshot ?? "";
      renderBuffer.codeAdvanced = codeAdvancedSnapshot ?? "";

    } // end if server responded
    else {
      taskpaneLog('Server returned a failure response (' + typeof(response) + ")'" , {tee: true});
      if(imgEl)
        imgEl.src = "";
    }
  }) // end sendPostRequest.then

}

/** support function for handlerButtonInsert(). Inserts renderBuffer.img InlinePicture, sets kerning and alt text.
 * 
 * @returns - true on succes; false if Word.InsertInlinePictureFromBase64() fails (no image inserted)
 */
async function insertImageAsInlinePicture(insertionPoint : Word.Range, uid : string) : Promise<boolean> {
  
  taskpaneLog("insertImageAsInlinePicture() starts");

  const context = insertionPoint.context;

  let img : Word.InlinePicture;
  try {
    img = insertionPoint.insertInlinePictureFromBase64(
      <string>renderBuffer.img,
      Word.InsertLocation.end
    );
    img.lockAspectRatio = true;
    img.altTextDescription = uid;
    img.load("height"); // needed later ... may not use, but cheap now and less-cheap later
    await context.sync(); // await img.load()
    img.select(Word.SelectionMode.select); // sets image as selected, removes highlight (just pic w/ handles)
  } catch (error) {
    taskpaneLog("insertImageAsInlinePicture() failed - caught error during sync (1): " + error);
    return false;
  }

  // this section only works on Desktop
  // TODO: set else {adjust vertical kerning by editing OOXML}
  if(Office.context.requirements.isSetSupported("WordApiDesktop", "1.3")) {
    try {
      const drop = img.height * 3 / 10; // vertical align w/ text; rough estimate, generally fine
      img.getRange().font.position = -drop; // not available on Word for Web :'(
      await context.sync(); // await img.load()
    } catch (error) {
      taskpaneLog("insertImageAsInlinePicture() failed - caught error during sync (2): " + error);
      return false;
    }
  } else {
    taskpaneLog("insertImageAsInlinePicture() - WordApiDesktop 1.3 not supported. Cannot adjust vertical kerning. (TODO)");
  }

  taskpaneLog("insertImageAsInlinePicture() ends - success.");
  return true;

}

/** support function for handlerButtonInsert(). Inserts renderBuffer.img as Shape, sets kerning and alt text.
 * 
 * @remarks
 * This may be called if (1) this is a new image or (2) handleButtonReplace is replacing a floating
 * Shape. In the latter case, renderBuffer.shapeOptions.isNullObject will be false, and the Shape
 * will be inserted with renderBuffer.shapeOptions (copied from the original Shape).
 * 
 * @returns - true on succes; false if Word.InsertInlinePictureFromBase64() fails (no image inserted)
 */
async function insertImageAsShape(insertionPoint : Word.Range, uid : string) : Promise<boolean> {
      
  // insert as floating shape. This may be a new image, or a replacement.
  // Check renderBuffer.shapeOptions.isNullObject for replacement data.

  if(getPNGDimensions(<string>renderBuffer.img)) {

    const opts : Word.InsertShapeOptions = <Word.InsertShapeOptions>{
      left: renderBuffer.shapeOptions.left,
      top: renderBuffer.shapeOptions.top,
      height: renderBuffer.shapeOptions.heightPoints,
      width: renderBuffer.shapeOptions.widthPoints
    };
    
    taskpaneLog("insertImageAsShape(): inserting shape with opts = " + JSON.stringify(opts));

    try {
      const img = insertionPoint.insertPictureFromBase64(<string>renderBuffer.img, opts);
      img.load("textWrap");
      await img.context.sync(); // await img.load()

      if(img) {
        // taskpaneLog("insertImageAsShape(): step 1");
        img.select(true);
        img.altTextDescription = uid;
      
        // taskpaneLog("insertImageAsShape(): step 2");

        if(!renderBuffer.shapeOptions.isNullObject) {

          // taskpaneLog("insertImageAsShape(): using render buffer: " + JSON.stringify(renderBuffer));

          img.allowOverlap = !!renderBuffer.shapeOptions.allowOverlap;
          img.rotation = Number(renderBuffer.shapeOptions.rotation)||0;
          img.textWrap.type = renderBuffer.shapeOptions.textWrapType as Word.ShapeTextWrapType;
          //await img.context.sync(); // .side will be validated against .type ... so we have to sync this first.

          // wrap side only applies to specific wrap types
          const wrapType = renderBuffer.shapeOptions.textWrapType;
          if((wrapType == "Square")||(wrapType == "Tight")||(wrapType == "Through")) {
            img.textWrap.side = renderBuffer.shapeOptions.textWrapSide as Word.ShapeTextWrapSide;
          }
          
          renderBuffer.shapeOptions.isNullObject = true; // reset for next insert
        }

        await img.context.sync(); // sync all these img property changes ...

        taskpaneLog("insertImageAsShape(): done");

        return true;

      } else {
        taskpaneLog("insertImageAsShape(): insertPictureFromBase64() returned null image. Not inserting.");
        taskpaneLog("  renderBuffer.img.length = " + (renderBuffer.img ? (renderBuffer.img as string).length : 0));
        taskpaneLog("  insertion opts = " + JSON.stringify(opts));
      }
    } catch (error) {
      taskpaneLog("insertImageAsShape(): Not inserting. Caught exception during insert: " + error);
    }
  } else {
    taskpaneLog("insertImageAsShape(): getPNGDimensions() failed. Invalid image data; not inserting.");
  }

  return false;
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

  taskpaneLog("handlerButtonInsert() starts", {verbosity : 1});

  buttonInsert!.disabled = true;

  // if we have no preview image ... or, if the preview image is stale, replace it.
  if ((renderBuffer.img == "")
    ||(renderBuffer.codeAdvanced != textareaAdvanced!.getValue())
    ||(renderBuffer.codeSimple != textareaSimple!.getValue())) {
    await handlerButtonRender();
  } 

  await Word.run(async (context) => {

    const sel = context.document.getSelection();
    const insertionPoint = sel.getRange("After"); // collapse to end of selected range
    const uid: string = getNewImageTag();
    await context.sync();

    var success = false;
    if(checkBoxPageAttach!.checked) {
      success = await insertImageAsShape(insertionPoint, uid);
    } else {
      success = await insertImageAsInlinePicture(insertionPoint, uid);
    }

    if(success) {
      await pushEditorsToXML(uid);
      buttonInsert!.disabled = false;
      buttonReplace!.disabled = false; // we've just inserted a new image ... need to allow replacement
    }
    // on error, the insertImageAs*() functions display an error message. No need to double up.
    
    taskpaneLog("handlerButtonInsert() ends");

  }); // end Word.run()
  

} // end handlerButtonInsert()

/**
 * Deletes image at current selection, then calls handlerButtonInsert()
 * 
 * @description this function does not work on Web; requires Word Desktop API.
 */
async function handlerButtonReplace(): Promise<void> {

  Word.run(async (context) => {

    taskpaneLog("handlerButtonReplace() runs.");
    buttonReplace!.disabled = true;

    var sel : Word.Range,
      pics : Word.InlinePictureCollection,
      shapes : Word.ShapeCollection,
      sumPics : number,
      duplicatesCount : number,
      imgUID : string;

    // first, find/delete currently selected MsLily image ...
    try {
      taskpaneLog("handlerButtonReplace() getting doc selection");
      sel = context.document.getSelection();
      pics = sel.inlinePictures;
      pics.load("items/altTextDescription");
      shapes = sel.shapes; // requires WordApiDesktop 1.2
      shapes.load("items/altTextDescription");
      
      await context.sync();

      taskpaneLog("handlerButtonReplace() counting images");
      const countPics = pics.items.length ?? 0;
      const countShapes = shapes.items.length ?? 0;
      sumPics = countPics + countShapes;

      taskpaneLog("handlerButtonReplace() getting image UID");
      imgUID = pics.items[0]?.altTextDescription ?? shapes.items[0]?.altTextDescription ?? "";
    } catch (err) {
      taskpaneLog("handlerButtonReplace() failed; caught error while seeking selected image: " + err);
      return;
    }

    
    // 20261030: weird quirk. An image may be stored once but appear in both collections.
    // if it appears in both collections ... it's actually an InlinePic and we can use the default
    // handleButtonInsert() without changes. If the image is only in ShapesCollection,
    // we need to copy out its properties, tick 'page-attach', and apply/restore the old
    // properties to the new image after it is inserted.
    if((sumPics == 2)&&(pics.items[0].altTextDescription == shapes.items[0].altTextDescription)) {
      sumPics = 1;
    }

    taskpaneLog("handlerButtonReplace() counting duplicates.");
    duplicatesCount = await msl_XMLPartMgr!.countDuplicates(imgUID);

    if(sumPics == 1) {

      if(pics.items.length == 1) { //user selected an InlinePicture
        
        taskpaneLog("handlerButtonReplace(): replacing InlinePicture");
        
        //if image is unique, remove code from doc XML.
        try {
          if(duplicatesCount == 0)
            await msl_XMLPartMgr!.deleteByID(imgUID); // delete old code from XMLPart
          pics.items[0].delete(); // remove old image from document
          checkBoxPageAttach!.checked = false; // set panel to inline (same as selected image) for insert
          await handlerButtonInsert(); // insert new image
        } catch (err) {
          taskpaneLog("handlerButtonReplace(): failed while replacing InlinePicture, caught error: " + err);
          return;
        }

      } else { // user selected a floating Shape

        taskpaneLog("handlerButtonReplace(): replacing floating Shape");
        checkBoxPageAttach!.checked = true; // set panel to floating for next insert

        try {
          if(duplicatesCount == 0)
          await msl_XMLPartMgr!.deleteByID(shapes.items[0].altTextDescription); // delete old code from XMLPart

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
        } catch(err) {
          taskpaneLog("handlerButtonReplace() failed while replacing Shape. Caught error: " + err);
          return;
        }

      }
    } else { // too many images selected
      taskpaneLog("Cannot replace multiple images at once. Selection is " + sumPics + " images.");
    }

    buttonReplace!.disabled = false; // at end of replacement, the image is still selected :)

    taskpaneLog("handlerButtonReplace() ends");

  });
}

/**
 * DEV/DEBUG: delete MsLily's CustomXMLPart in the current document.
 */
async function handlerButtonDeleteAllXML(): Promise<void> {
  msl_XMLPartMgr!.deleteAll();
}

/**
 * peek the browser's copy/paste buffer
*/
async function handlerButtonLocalBrowserItemsShow(this: GlobalEventHandlers, ev: PointerEvent) {
  const s = localStorage.getItem(msl_StorageKeyClipboard);
  const buf : RenderBuffer = JSON.parse(s??"");
  taskpaneLog("Clipboard UID:\n" + buf.uid);

  // check if this item exists in customXMLPart ...
  Word.run( async (context) => {
    
    const node = await msl_XMLPartMgr!.getByID(buf.uid);
    if(!node.isNullObject) {
      taskpaneLog("CopyBuf content already exists on local doc.")
    } else {
      taskpaneLog("CopyBuf content is new ... yay!");
    }
    
    taskpaneLog("CopyBuf content:\n" + (s??"[null]"));

    const n = await msl_XMLPartMgr!.getByID(buf.uid);
    if(!n.isNullObject) {
      taskpaneLog("matching local XML - textSimple: " + n!.codeSimple);
    } else {
      taskpaneLog("cannot find matching XML - nothing to see");
    }

  });
}

/** DEBUG/TESTING */
async function handlerFindDuplicateUIDs(): Promise<void> {
  const start = performance.now();
  await fixDuplicateImageUIDs();
  const end = performance.now();
  const dur = (end -start)/1000;
  taskpaneLog("TIMER: checking for duplicates took " + dur.toPrecision(3) + " sec");
}

async function handlerCountDuplicates(this: GlobalEventHandlers, ev: PointerEvent) {

  const start : number = performance.now();
  await Word.run(async (context) => {
    const imgUID = await getSelectedImageUID(context);
    if(imgUID) {
      await msl_XMLPartMgr!.countDuplicates(imgUID);
    } else {
      taskpaneLog("handlerCountDuplicates(): no MsLily image selected. Cannot count duplicates.");
    }
  });

  const dur = (performance.now() - start);
  taskpaneLog("TIMER: counting duplicates took " + dur.toPrecision(3) + " msec");

}

// MARK: EVENT CBs

async function handleIncomingRequest(data : MsLilyBroadcastDataRequest) : Promise<void> {
  // is this a valid MsLily image UID?  

  const requestUID = data.uid;

  if(!isMsLilyUID(requestUID))
    return;

  taskpaneLog(`handleIncomingRequest(): rec'd request for data.uid=${data.uid}`);
  
  // search for that UID in XML ...
  Word.run(async (context) => {
    const node = await msl_XMLPartMgr!.getByID(requestUID);
    if(!node.isNullObject) {
      taskpaneLog("  found, sending response.");
      msl_BroadcastMgr?.postResponse(
        <MsLilyBroadcastDataResponse>{
          typeof: "MsLilyBroadcastDataResponse",
          uid: requestUID,
          dat1: node
        }
      );
    }
    taskpaneLog("  no match found.");
  });

}

async function handleIncomingResponse(data : MsLilyBroadcastDataResponse) : Promise<void> {
  taskpaneLog(`handleIncomingResponse(): rec'd response! reading data, updating image UID, and saving.`);

  // try to read the incoming data ...
  try {
    const node = <MsLilyXMLPartNode>(data.dat1);
    setTextAreaContent(textareaSimple!, node.codeSimple ?? "");
    setTextAreaContent(textareaAdvanced!, node.codeAdvanced ?? "");
  } catch (e) {
    taskpaneLog("handleIncomingResponse(): error reading incoming message.")
  }

  // now, assign a new UID, save.
  const UID = getNewImageTag();
  Word.run(async (context) => {
    // find/select our image ...
    const imgUID = await getSelectedImageUID(context, UID);
    if(imgUID != UID)
    {
      taskpaneLog("handleIncomingResponse(): rec'd metadata, but error changing UID of image. Cannot save data.");
      return;
    }
  });
  await pushEditorsToXML(UID);

  taskpaneLog("  success!");
}

/** send a request for data; wait for response until timeout milliseconds.
 * 
 * @returns true if msl_BroadcastMgr caught a response before timeout 
*/
async function requestData(imgUID : string, timeout : number = 500) : Promise<boolean> {

  msl_BroadcastMgr?.postRequest(<MsLilyBroadcastDataRequest>{
    typeof : "MsLilyBroadcastDataRequest",
    uid : imgUID
  });

  var timer : number = 0;
  while(timer < timeout) {

    // if nolonger waiting for a response ... break
    if(!msl_BroadcastMgr?.isWaiting())
      return true;

    await sleep(100); // sleep 100ms 
    timer += 100;   
  }

  return false;
}

/** if user selected MsLily image, return UID; else return null. If newUID is provided, assign that to selected image and return UID.  */
async function getSelectedImageUID(context : Word.RequestContext, newUID : string = "") : Promise<string|null> {
  
  taskpaneLog("getSelectedImageUID() starts");
  const sel = context.document.getSelection();
  var countShapes : number = 0;
  var imgUID : string = "";

  // desktop solution:
  if(Office.context.requirements.isSetSupported("WordApiDesktop", "1.2")) {
    const shapes = sel.shapes;
    shapes.load("items/altTextDescription");
    await context.sync();
    countShapes = shapes.items.length;
    if(countShapes == 1) {
      if(newUID)
      {
        shapes.items[0].altTextDescription = newUID;
        await context.sync();
      }

      imgUID = shapes.items[0].altTextDescription;
      taskpaneLog("getSelectedImageUID(): altTextDescription = " + imgUID);

    }
  } else { // word online solution. This is not adequate - it misses floating shapes :( Need to search OOXML instead.
    const pics : Word.InlinePictureCollection = sel.inlinePictures;
    pics.load("items/altTextDescription");
    await context.sync();
    countShapes = pics.items.length;
    if(countShapes == 1) {
      if(newUID)
      {
        pics.items[0].altTextDescription = newUID;
        await context.sync();
      }

      imgUID = pics.items[0].altTextDescription;
      taskpaneLog("getSelectedImageUID(): altTextDescription = " + imgUID);
    }
  }

  taskpaneLog("getSelectedImageUID() ends");

  if(isMsLilyUID(imgUID))
    return imgUID; // not a valid MsLily image. Ignore it.

  // nothing useful found.
  return null;
}

/** look for MsLily image(s) in current selection. If exactly one found, load its code.
 * 
 * @todo need to check Shape Collection
*/
async function handlerEventSelectionChange(eventArgs: Office.DocumentSelectionChangedEventArgs) : Promise<void> {
  
  taskpaneLog("handlerEventSelectionChange() starts");

  let success : boolean | undefined = await Word.run(async (context) => {

    // get MsLily image UID (if that's what is selected ...)
    const imgUID = await getSelectedImageUID(context);
    if(imgUID) {

      //option 1: we have the code already, stored in doc XML:
      const node = await msl_XMLPartMgr!.getByID(imgUID);
      if(!node.isNullObject) {
        taskpaneLog("handlerEventSelectionChange() found MsLily image metadata.");

        setTextAreaContent(textareaSimple!, node.codeSimple ?? "");
        setTextAreaContent(textareaAdvanced!, node.codeAdvanced ?? "");
        return true;

      } else {
        // option 2: don't have the code; could be pasted image - query other open panes/docs for code

        const siblingPanelCount = await msl_BroadcastMgr!.ping(500); // ping: update panels count (non-blocking)
        if(siblingPanelCount > 0) {
          taskpaneLog("handlerEventSelectionChange(): Querying sibling panes for metadata.");
          
          // broadcast request. Response handler will take care of loose ends.
          const found = await requestData(imgUID!);
          if(found)
            return true;

          taskpaneLog("  timeout: matching code not found. Displaying error message.");
          const dialogURL = new URL("commands.html", window.location.href).toString();
          if (Office.context.requirements.isSetSupported("DialogApi")) {
            Office.context.ui.displayDialogAsync(dialogURL, { height: 20, width: 10, displayInIframe: true });
          } else {
            taskpaneLog("handlerEventSelectionChange(): cannot display dialog; DialogApi not supported.");
            return false;
          }

        } else {
          taskpaneLog("handlerEventSelectionChange(): image found, code missing, no other panes found.");
          return false;
        }
      }
    }
    
  }).catch(function (error) {
        console.error("Error in handlerEventSelectionChange: " + error.message);
        return false;
  }); // end Word.run()

  if(success) {
    taskpaneLog("handlerEventSelectionChange() ends [success = true]");
    buttonReplace!.disabled = false;
    msLilyImageSelected = true;
  } else {
    taskpaneLog("handlerEventSelectionChange() ends [success = false]");
    buttonReplace!.disabled = true;
    msLilyImageSelected = false;
  }
}

// MARK: CODE MGMT
/////////////

/**
 * Adjust render size (set-global-staff-size) to match size dropdown box
 * 
 * @remarks
 * This is called by handlerButtonRender() to update the code just befor render.
*/
async function adjustRenderSize() : Promise<void>  {

  try {
    const origAdvText = textareaAdvanced!.getValue();
    const matches = origAdvText.match("set-global-staff-size\\s*\\d+");
    if(matches) {
      const replacementText = "set-global-staff-size " + selectSize!.value;
      const newText = 
        origAdvText.replace(/set-global-staff-size\s*\d+/, replacementText);
      setTextAreaContent(textareaAdvanced!, newText);
    } else {
      // need to insert a set-global-staff-size ...
      // insert it just before \score
      const replacementText = "#(set-global-staff-size " + selectSize!.value + ")\n\n\\score";
      const newText = origAdvText.replace(/\\score/, replacementText);
      setTextAreaContent(textareaAdvanced!, newText);
    }
  }catch (error) {
      taskpaneLog("adjustRenderSize() caught error: " + error);
  } 
}

/**
 * Adjust render width (line-width) to fit width of current document
 * 
 * @remarks
 * This is called by handlerButtonRender() to update the code just before render.
 * 
 */
async function adjustLineWidth(): Promise<void>  {
  // taskpaneLog("adjustLineWidth() begins");

  if(!Office.context.requirements.isSetSupported("WordApi", "1.3")) {
    taskpaneLog("adjustLineWidth(): WordApi 1.3 not supported. Cannot read page width.");
    return;
  }

  try {
    const origAdvText = textareaAdvanced!.getValue();
    const matches = origAdvText.match(new RegExp("^"+msl_PlaceholderDynamicLineWidth, "m"));

    if(matches) {
      // get actual line width ...
      Word.run(async (context) => {

        //taskpaneLog("load properties");
        const pageSetup = context.document.pageSetup;
        pageSetup.load("pageWidth, leftMargin, rightMargin");
        await context.sync();
        
        // calculate line width in mm: pageSetup is in points (72 points per inch)
        //taskpaneLog("calculate line width");
        const lineWidthMillimeters = Math.round((pageSetup.pageWidth - pageSetup.leftMargin - pageSetup.rightMargin)/72 * 25.4);
        
        // taskpaneLog("Linewidth: " + lineWidthMillimeters + "mm");

        // when enabled, line becomes:
        // line-width 100\mm %%msl_PlaceholderDynamicLineWidth
        // this facilitates disabling easily
        const newAdvText = origAdvText.replace(msl_PlaceholderDynamicLineWidth, "line-width = " + lineWidthMillimeters + "\\mm " + msl_PlaceholderDynamicLineWidth);
        setTextAreaContent(textareaAdvanced!, newAdvText);
        //taskpaneLog("adjusted lineWidth");

      });
    } else {
      taskpaneLog("adjustLineWidth(): no adjustment; missing " + msl_PlaceholderDynamicLineWidth);
    }
  } catch (error) {
    taskpaneLog("adjustLineWidth() caught error: " + error);
  }

}

/**
* insert textarea-simple into textarea-advanced, then return the result.
*/ 
function getCode(): string {

  let code: string = textareaAdvanced!.getValue() ?? "";
  code = code.replace(msl_PlaceholderSimpleCode, textareaSimple!.getValue() + "\n");
  return code;
}

// MARK: RENDER, IPC
///////////

async function sendPostRequest(url: string, data: POSTData): Promise<POSTResponse | null> {
  try {
    // Axios uses generics <ResponseDataType, AxiosResponseWrapper, RequestDataType>
    const config = {
    headers: {
        'X-API-Token': apiToken
      }
    };
    const response = await axios.post<POSTResponse>(url, data, config);

    // Response data is already parsed as a TypeScript object
    console.log('Response data.message: ', response.data.message);

    return <POSTResponse>{ message: response.data.message, img: response.data.img };
  } catch (error) {
    if (axios.isAxiosError(error)) {
      console.error('Axios Error status:', error.response?.status);
    } else {
      console.error('Unexpected Error:', error);
    }
    return null; // remember last checked UID; only need to check that one once;
  }
} 


// MARK: MAIN
//////////

// set up internals ...
Office.onReady(async (info) => {

  // logging setup
  console.log("MsLily2 Office.onReady() collecting taskpaneLogElement ...");
  taskpaneLogElement = document.getElementById("output-text") as HTMLTextAreaElement;
  if (!taskpaneLogElement) {
    console.error("taskpaneLogElement not found. Console logging only.");
  }

  taskpaneLog("MsLily startup begins.\n");

  // XML Part access
  msl_XMLPartMgr = new MsLilyXMLPartManager(msl_XMLURI, /* msl_nsmap, */ taskpaneLogElement);
  if(!msl_XMLPartMgr) {
    const msg = "MsLily halt: Cannot read XML; msl_XMLPartMgr allocation failed."
    taskpaneLog(msg);
    throw new Error(msg);
  }
  
  // communication amongst panes
  msl_BroadcastMgr = new MsLilyBroadcastManager(msl_panelID, taskpaneLogElement);
  if(!msl_BroadcastMgr) {
    const msg = "MsLily disabled: Cannot read XML; msl_XMLPartMgr allocation failed."
    taskpaneLog(msg);
    throw new Error(msg);
  }
  msl_BroadcastMgr.setIncomingResponseHandler(handleIncomingResponse);
  msl_BroadcastMgr.setIncomingRequestHandler(handleIncomingRequest);

  // get access to HTML elements, set up pane
  await getHTMLElementHandles();
  setTaskpaneWidth();

  // do things for "running in a browser ..."
  if (info.host != Office.HostType.Word) {
    taskpaneLog("Running in bare browser. 'Insert' button disabled.", {tee : true});
    document.getElementById("button-insert")!.style.display = "none";
  }
  
  // set up prism-code-editor
  /*
  const { basicEditor } = await import("prism-code-editor/setups");
  await import("prism-code-editor/prism/languages/lilypond");
  const editor = basicEditor("#prism-editor", {language: "lilypond", theme: "github-light"});
  */

  // if this is the development build ... do dev things
  if (process.env.NODE_ENV === "development") {
    taskpaneLog("\n" + navigator.userAgent);
  
    // taskpaneLog("apiToken = " + apiToken);

    var e = document.getElementById("button-deleteAllXML");
      e!.onclick = handlerButtonDeleteAllXML;
      e!.style.visibility = "visible";

    var e = document.getElementById("button-localBrowserItemsShow");
      e!.onclick = handlerButtonLocalBrowserItemsShow;
      e!.style.visibility = "visible";
  }

  msl_AutoRender = true;

  taskpaneLog("\nMsLily startup ends!\n");

});



