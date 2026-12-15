// MsLilyTextArea.cs
// 
// Wraps an HTML TextArea element, provides alternative undo/redo history management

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

    private ta : HTMLTextAreaElement | null = null; // monitoring this textarea
    private taskpaneLogElement : HTMLTextAreaElement | null = null; // for pushing out log messages ...
    private undoIndex : number = -1; // current location in the undo history array
    private debounceTime : number = 500; // duration to wait before adding a history entry
    private maxHistoryLength : number = 50; // maximum history entries
    private debounceHandle : string | number | NodeJS.Timeout | null = null; // handle to existing timeout (if any)
    private history : MsLilyHistoryRecord[] = []; // array of undo records
    private cbRender : (() => Promise<void>) | null = null;

    /** log messages to visible HTML textarea; tee to console */
    private taskpaneLog = (text : string) => {
        try {
            // cc console:
            console.log(text); // cc stdout
            
            if(!this.taskpaneLogElement || text.length < 1) return;

            this.taskpaneLogElement.value += text + "\n";
            this.taskpaneLogElement.scrollTop = this.taskpaneLogElement.scrollHeight; // snap to newest content
        } catch (err) {
            // ignore/swallow error ... could be called from inside a handler, must not throw.
        }
    }

    /** log error; handles unknown thrown error object */
    private logError(where: string, error: unknown): void {
        const msg = "Caught error: " +
        (error instanceof OfficeExtension.Error
            ? `${where}: ${error.code}: ${error.message} ${JSON.stringify(error.debugInfo)}`
            : `${where}: ${String(error)}`);
        this.taskpaneLog(msg);
        console.error(msg);
    }

    /** read ta.value, add item this.history. Call user's render cb (cbRender). */
    private cbPostponedAction() {

        this.undoIndex++; // adding an entry, move our pointer up the queue ...

        // if we're pointing into the middle of the history ... delete everything 'after' this entry
        while(this.history.length > this.undoIndex)
            this.history.pop(); // remove an item from end of queue

        // add our record to array
        if(this.ta) {
            this.history.push(<MsLilyHistoryRecord>{
                text : this.ta?.value,
                selectionStart : this.ta?.selectionStart,
                selectionEnd : this.ta?.selectionEnd });
        }

        // if our array is longer than the maximum history length ... we need to pop off an item.
        if(this.history.length > this.maxHistoryLength)
            this.history = this.history.slice(1); // include second element to the last element in the array ...

        if(this.cbRender) // call user's render function
            this.cbRender();

        this.debounceHandle = null; // this timeout has been completed
        // this.taskpaneLog("MsLilyTextArea::cbAddHistoryRecord(): added record; count records: " + this.history.length);
    }

    /** when user edits ta ... start or reset setTimeout(cbAddHistoryRecord) */
   cbTextAreaInput() {
        try {
            // this.taskpaneLog("MsLilyTextArea::cbTextAreaInput() starts")
            if(this.debounceHandle !== null)
                clearTimeout(this.debounceHandle);
            this.debounceHandle = setTimeout(() => this.cbPostponedAction(), this.debounceTime);
            // this.taskpaneLog("MsLilyTextArea::cbTextAreaInput() ends");
        } catch (err) {
            this.taskpaneLog("Caught error in cbTextAreaInput: " + String(err));
        }
    }

    // MARK: Class Public

    /** attach existing textarea, manage default keypresses: Ctrl+Z undo, Ctrl+Y redo.*/
    constructor(
        ta : HTMLTextAreaElement,
        taskpaneLogElement : HTMLTextAreaElement | null = null,
        cbRender : (() => Promise<void>) | null = null,
        debounceTime : number = 500,
        maxHistoryLength : number = 50) {
            this.ta = ta;
            this.taskpaneLogElement = taskpaneLogElement;
            this.debounceTime = debounceTime;
            this.maxHistoryLength = maxHistoryLength;
            this.cbRender = cbRender;
            if(this.ta) {
                this.ta.addEventListener("input", // record change records:
                    () => this.cbTextAreaInput()); 
                this.ta.spellcheck = false; // disable spell check
                this.setKeyUpListener( // watch for redo/undo keypresses:
                    (event : KeyboardEvent) => {
                    if((event.ctrlKey == true)
                        &&(event.altKey == false)&&(event.shiftKey == false)) {                        
                        if(event.code == "KeyY") {
                            event.preventDefault(); // don't do the normal browser thing ...
                            this.redo();
                        }
                        else if (event.code == "KeyZ") {    
                            event.preventDefault(); // don't do the normal browser thing ...
                            this.undo();
                        }
                    }
                });
            }
            else {
                const msg = "MsLilyTextArea::constructor(): failed. Incoming HTMLTextAreaElement is null. Cannot wrap ... this is probably bad.";
                this.taskpaneLog(msg);
                throw(msg)
            }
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

    /** set element for logging output */
    settaskpaneLogElement(taskpaneLogElement : HTMLTextAreaElement | null) {
        this.taskpaneLogElement = taskpaneLogElement;
    }

    /** if possible, set ta.value to next older history item */
    undo() {
        if(this.ta) {
            // we don't want to bash our existing history by making a change ...
            if(this.debounceHandle !== null)
                clearTimeout(this.debounceHandle);
            
            if((this.history.length < 1)||(this.undoIndex == 0))
                return; // can't do anything - no older history entries
            
            this.undoIndex--; // go to 'before now'.
            const undoRecord = this.history[this.undoIndex];
            this.ta.value = undoRecord.text,
            this.ta.selectionStart = undoRecord.selectionStart,
            this.ta.selectionEnd = undoRecord.selectionEnd;
        }
    }

    /** if possible, set ta.value to next newer history item */
    redo() {
        if(this.ta) {        
            // we don't want to bash our existing history by making a change ...
            if(this.debounceHandle !== null)
                clearTimeout(this.debounceHandle);

            if((this.history.length < 2)||(this.undoIndex >= this.history.length - 1))
                return; // can't do anything - no newer history entries

            this.undoIndex++; // go to 'after now'.
            const undoRecord = this.history[this.undoIndex];
            this.ta.value = undoRecord.text,
            this.ta.selectionStart = undoRecord.selectionStart,
            this.ta.selectionEnd = undoRecord.selectionEnd;
        }
    }

    /** call ta.value, set history record */
    setValue(text : string = "")
    {
        if(this.ta) {
            this.ta.value = text;
            this.cbPostponedAction();
        }
    }

    /** return ta.value */
    getValue() : string {
        return this.ta?.value ?? "";
    }


}

