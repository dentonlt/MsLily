/* console & taskpane logging */

interface MsLilyLogConfig {
  enabled: boolean,
  verbosity: MsLilyLogPriority,
  maxLogSize: number,
  taskpaneLogElement: HTMLTextAreaElement | null
}

/** logging verbosity levels */
export const enum MsLilyLogPriority {
  all_critical = 0,     // critical
  highest_throws = 1,   // throws
  high_errors = 5,      // errors
  medium_warnings = 10, // warnings
  low_tracking = 15,    // tracking (method start/stop)
  lowest_debug = 20     // debug (all output)
}

const MsLilyLogPriorityFlags: Partial<Record<MsLilyLogPriority, string>> = {
  [MsLilyLogPriority.all_critical]: "[C] ",
  [MsLilyLogPriority.highest_throws]: "[T] ",
  [MsLilyLogPriority.high_errors]: "[E] ",
  [MsLilyLogPriority.medium_warnings]: "[W] ",
};

export var msl_LogConfig : MsLilyLogConfig = {
  enabled: true,
  verbosity: MsLilyLogPriority.high_errors,
  maxLogSize: 20000,
  taskpaneLogElement: null
};

/**
 * for handlerReplace() to provide floating Shape details to handlerButtonInsert() 
 */
export interface ShapeOptions {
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
export interface RenderBuffer {
  uid: string;
  codeSimple: string;
  codeAdvanced: string;
  img?: string;
  message: string;
  resolution: number;
  shapeOptions: ShapeOptions;
}

/* convert msg to string */
function formatMessage(msg: unknown): string {
  
  if (msg instanceof OfficeExtension.Error) {
    const debug = msg.debugInfo ? ` ${safeStringify(msg.debugInfo)}` : "";
    return `${msg.code}: ${msg.message}${debug}`;
  }

  if (msg instanceof Error) return msg.stack ?? msg.message;

  if (typeof msg === "string") return msg;

  return safeStringify(msg);
}

function safeStringify(value: unknown): string {
  try {
    return JSON.stringify(value) ?? String(value);
  } catch {
    return String(value);
  }
}

/**
 * Log messages to console & HTML element
 *
 * @remarks
 * Writes msg to console if tee is true. If verbosity > logVerbosity, appends
 * msg to taskpaneLogElement and scrolls to end.
 *
 * @param msg - incoming message
 * @param where - starts message, identifies source (probably a method name)
 * @param verbosity - optional; see enum MsLilyLogPriority
 * 
 */
export function msl_Log(where : string, msg: any, priority: MsLilyLogPriority = MsLilyLogPriority.medium_warnings): void {

  try {
    if(priority > msl_LogConfig.verbosity) return;

    const out = `${MsLilyLogPriorityFlags[priority] ?? ""}${where}: ${formatMessage(msg)}`;
        
    if(priority < MsLilyLogPriority.medium_warnings)
      console.error(out);
    else if (priority < MsLilyLogPriority.low_tracking)
      console.warn(out);
    else console.log(out);

    const e = msl_LogConfig.taskpaneLogElement;
    if(!e) return;
    e.value = (e.value + `${out}\n`).slice(-msl_LogConfig.maxLogSize);
    e.scrollTop = e.scrollHeight;

  } catch (error) {
    // swallow errors
    console.error("msl_Log() caught error: " + error);
  }

}

/** jig to find & validate element; throws on error. Helper for initHTMLElements() */
export function getElement<T extends HTMLElement>(selector: string): T {
  const el = document.querySelector<T>(selector); // returns null or matching elsements
  if (!el)
    throw new Error("getElement(): element for " + selector + " not found.")
  return el;
} 

/** Kudos to GeeksForGeeks. Adapted from:
 * https://www.geeksforgeeks.org/javascript/how-to-wait-n-seconds-in-javascript/
*/
export async function msl_sleep(ms: number) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}


/** tests whether binaryData matches PNG format. Returns true/false.
 * 
 * @description caller needs to provide RenderBuffer img & resolution. msl_getPNGDimensions() fills ShapeOptions height and width values.
   * */
export function msl_getPNGDimensions(renderBuffer: RenderBuffer): boolean {
  msl_Log("msl_getPNGDimensions()", "starts", MsLilyLogPriority.low_tracking);
  
  // convert binaryData from base64 string to Uint8Array
  const bin = atob(<string>renderBuffer.img);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }

  if (bytes.length < 29) {
    msl_Log("msl_getPNGDimensions()", "ends early; incoming data too short for PNG. False.", MsLilyLogPriority.high_errors);
    return false;
  }

  // set up DataView on incoming binaryData ...
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  // check for 8-byte PNG signature (https://www.w3.org/TR/png-3/#5PNG-file-signature)
  if (!(dv.getUint32(0) == 0x89504E47 && dv.getUint32(4) == 0x0D0A1A0A)) {
    msl_Log("msl_getPNGDimensions()", "ends early; header signature incorrect.", MsLilyLogPriority.high_errors);
    return false;
  }
    
  // Look for opening IHDR Chunk 0x49484452 (https://www.w3.org/TR/png-3/#11IHDR)
  if (dv.getUint32(12) != 0x49484452) {
    msl_Log("msl_getPNGDimensions()", "ends early; IHDR chunk incorrect.", MsLilyLogPriority.high_errors);
    return false;
  }
    
  // read IHDR chunk data ... 
  renderBuffer.shapeOptions.widthPixels = dv.getUint32(16);            // Bytes 16-19
  renderBuffer.shapeOptions.heightPixels = dv.getUint32(20);           // Bytes 20-23

  // convert to points
  renderBuffer.shapeOptions.widthPoints = Math.round((renderBuffer.shapeOptions.widthPixels / renderBuffer.resolution)*72);
  renderBuffer.shapeOptions.heightPoints = Math.round((renderBuffer.shapeOptions.heightPixels / renderBuffer.resolution)*72);

  // we don't use these
  /*bitDepth: dv.getUint8(24),           // Byte 24
  colorType: dv.getUint8(25),          // Byte 25
  compressionMethod: dv.getUint8(26),  // Byte 26
  filterMethod: dv.getUint8(27),       // Byte 27
  interlaceMethod: dv.getUint8(28)     // Byte 28*/

  // we -could- now get/check the DPI from the pHYs chunk 0x70485973 (https://www.w3.org/TR/png-3/#11pHYs)
  // ... but let's not. Parsing the header means code to write, check and maintain.
  // Shortcut: caller has already stored/provided the resolution set in handlerButtonRender()

  msl_Log("msl_getPNGDimensions()", "PNG dimensions read: " + renderBuffer.shapeOptions.widthPixels + " x " + renderBuffer.shapeOptions.heightPixels, MsLilyLogPriority.lowest_debug);
  msl_Log("msl_getPNGDimensions()", "ends normally", MsLilyLogPriority.low_tracking);
  return true;
}