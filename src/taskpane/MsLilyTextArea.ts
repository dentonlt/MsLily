// MsLilyTextArea.cs
// 
// Wraps an HTML TextArea element, provides alternative undo/redo history management

import { MsLilyLogPriority, msl_logConfig, msl_Log } from './MsLilyLogging';  

// MARK: Interfaces

/** individual undo history record; used by MsLilyTextArea */
export interface MsLilyHistoryRecord {
  text : string,
  selectionStart : number,
  selectionEnd : number
}

// MARK: Globals

// MARK: Class

export default class MsLilyTextArea {

  private ta : HTMLTextAreaElement; // monitoring this textarea
  private undoIndex : number = -1; // current location in the undo history array
  private debounceTime : number = 500; // duration to wait before adding a history entry
  private maxHistoryLength : number = 50; // maximum history entries
  private debounceHandle : string | number | NodeJS.Timeout | null = null; // handle to existing timeout (if any)
  private history : MsLilyHistoryRecord[] = []; // array of undo records
  private cbRender : (() => Promise<void>) | null = null;

  private log(where: string, msg: any, priority: MsLilyLogPriority = MsLilyLogPriority.high_errors) {
    msl_Log("MsLilyTextArea::" + where, msg, priority);
  }

  /** read ta.value, add item this.history. Call user's render cb (cbRender). */
  private async cbPostponedAction() {
    this.log("cbPostponedAction()", "runs", MsLilyLogPriority.low_tracking);

    this.undoIndex++; // prepare to add item

    while(this.history.length > this.undoIndex)
      this.history.pop(); 

    this.history.push(<MsLilyHistoryRecord>{
      text : this.ta?.value,
      selectionStart : this.ta?.selectionStart,
      selectionEnd : this.ta?.selectionEnd });

    // if our array is longer than the maximum history length ... we need to pop off an item.
    if(this.history.length > this.maxHistoryLength)
      this.history = this.history.slice(1); // include second element to the last element in the array ...

    if(this.cbRender) // call user's render function
    try {
      await this.cbRender();
    } catch (error) {
      this.log("cbPostponedAction()", error, MsLilyLogPriority.all_critical);
      this.debounceHandle = null;
      throw error;
    }

    this.debounceHandle = null; // this timeout has been completed
    this.log("cbPostponedAction()", "ends normally", MsLilyLogPriority.low_tracking);
  }

  /** when user edits ta ... start or reset setTimeout(cbAddHistoryRecord) */
   cbTextAreaInput() {
    this.log("cbTextAreaInput()", "runs", MsLilyLogPriority.low_tracking);
    try {
      if(this.debounceHandle !== null)
        clearTimeout(this.debounceHandle);
      this.debounceHandle = setTimeout(() => this.cbPostponedAction(), this.debounceTime);
    } catch (err) {
      this.log("cbTextAreaInput()", err, MsLilyLogPriority.all_critical);
      throw err;
    }
    this.log("cbTextAreaInput()", "ends normally", MsLilyLogPriority.low_tracking);
  }

  // MARK: Class Public

  /** attach existing textarea, manage default keypresses: Ctrl+Z undo, Ctrl+Y redo.*/
  constructor(
    ta : HTMLTextAreaElement,
    taskpaneLogElement : HTMLTextAreaElement | null = null,
    cbRender : (() => Promise<void>) | null = null,
    debounceTime : number = 500,
    maxHistoryLength : number = 50)
  {
    this.ta = ta;
    this.debounceTime = debounceTime;
    this.maxHistoryLength = maxHistoryLength;
    this.cbRender = cbRender;
    this.ta.addEventListener("input", () => this.cbTextAreaInput()); 
    this.ta.spellcheck = false; // disable spell check
    this.setKeyUpListener( (event : KeyboardEvent) => {
      if((event.ctrlKey == true)&&(event.altKey == event.shiftKey == false)) {            
          if(event.code == "KeyY") {
            event.preventDefault();
            this.redo();
          } else if (event.code == "KeyZ") {  
            event.preventDefault();
            this.undo();
          }
      }
    }); 
  }

  /** let user set their own redo/undo listener. */
  setKeyUpListener(listener: (this: HTMLTextAreaElement, ev: KeyboardEvent) => any) {
    if(this.ta)
      this.ta.addEventListener("keyup", listener);
  }

  /** set the debounce time in milliseconds. After, make undo entry + try to render. */
  setDebounceTime(ms : number = 400) {
    this.debounceTime = ms;
  }
  
  /** gets the MsLilyHistoryRecord array */
  getHistory() : MsLilyHistoryRecord[] {
    return this.history;
  }

  /** get attached textarea element */
  getTextArea() : HTMLTextAreaElement | null {
    return this.ta;
  }

  /** set attached textarea element */
  setTextArea(ta : HTMLTextAreaElement) {
    this.ta = ta;
  }

  /** if possible, set ta.value to next older history item */
  undo() {
    this.log("undo()", "runs", MsLilyLogPriority.low_tracking);
    if(this.ta) {
      // we don't want to bash our existing history by making a change ...
      if(this.debounceHandle !== null)
        clearTimeout(this.debounceHandle);
      
      if((this.history.length < 1)||(this.undoIndex == 0)) {
        this.log("undo()", "ends normally (end of history)", MsLilyLogPriority.low_tracking);
        return; // can't do anything - no older history entries
      }
      
      this.undoIndex--; // go to 'before now'.
      const undoRecord = this.history[this.undoIndex];
      this.ta.value = undoRecord.text,
      this.ta.selectionStart = undoRecord.selectionStart,
      this.ta.selectionEnd = undoRecord.selectionEnd;
    }
    this.log("undo()", "ends normally", MsLilyLogPriority.low_tracking);
  }

  /** if possible, set ta.value to next newer history item */
  redo() {
    this.log("redo()", "runs", MsLilyLogPriority.low_tracking);
    if(this.ta) {    
      // we don't want to bash our existing history by making a change ...
      if(this.debounceHandle !== null)
        clearTimeout(this.debounceHandle);

      if((this.history.length < 2)||(this.undoIndex >= this.history.length - 1)) {
        this.log("redo()", "ends normally (end of history)", MsLilyLogPriority.low_tracking);
        return; // can't do anything - no newer history entries
      }

      this.undoIndex++; // go to 'after now'.
      const undoRecord = this.history[this.undoIndex];
      this.ta.value = undoRecord.text,
      this.ta.selectionStart = undoRecord.selectionStart,
      this.ta.selectionEnd = undoRecord.selectionEnd;
    }
    this.log("redo()", "ends normally", MsLilyLogPriority.low_tracking);
  }

  /** call ta.value, set history record */
  async setValue(text : string = "")
  {
    this.log("setValue()", "runs", MsLilyLogPriority.low_tracking);

    if(this.ta.value == text) {
      this.log("setValue()", "ends early; incoming content same as existing content", MsLilyLogPriority.low_tracking);
      return;
    }

    if(this.ta) {
      this.ta.value = text;
      try {
        await this.cbPostponedAction();
      } catch (error) {
        this.log("setValue()", error, MsLilyLogPriority.all_critical);
        this.debounceHandle = null;
        throw error;
      }
    }
    this.log("setValue()", "ends normally", MsLilyLogPriority.low_tracking);
  }

  /** return ta.value */
  getValue() : string {
    return this.ta?.value ?? "";
  }
  
}

