/** MsLilyBroadcastChannelMgr.ts
 * class/manager for inter-pane communications using BroadcastChannel
 * 
 * CHANGES
 * 20261119 - dentonlt; first version (from sub-project Etude-BroadcastChannel)
 * 
 */

// MARK: TYPES, CONST
///////
// TYPES, CONSTANTS
//////

/* UID for MsLily BroadcastChannel */
const msl_BroadcastChannel : string = "msl_BroadcastChannel";

/** when requesting image metadata from other taskpanes, caller fills this */
export interface MsLilyBroadcastDataRequest {
  typeof : "MsLilyBroadcastDataRequest";
  uid : string; // required
  dat1 : any; // optional
  dat2 : any; // optional
}

/** when sending image metadata to other panes, responder fills this */
export interface MsLilyBroadcastDataResponse {
  typeof : "MsLilyBroadcastDataResponse"
  uid : string; // required
  dat1 : any; // required
  dat2 : any; //optional
}

/** wrapper for BroadcastManager posts */
export interface MsLilyBroadcastMessage {
  typeof : "MsLilyBroadcastMessage";
  messageType : string;
  data : any;
}

// MARK: CLASS
//// Class MsLilyBroadcastManager
// Wrapper for BroadcastChannel communications
export default class MsLilyBroadcastManager {

  // MARK: properties
  // Properties

  /** handle for accessing common/shared BrodcastChannel */
  private bc : BroadcastChannel | null = null;

  /** unique panelID for this taskpane instance */
  private panelID : string | null = null;

  /** UI element for logging */
  private taskpaneLogElement : HTMLTextAreaElement | null = null;

  /** method to call for managing a data request */
  private handleIncomingRequest : ((data : MsLilyBroadcastDataRequest) => Promise<void>) | null = null;

  /** method to call for managing response data received */
  private handleIncomingResponse : ((data: MsLilyBroadcastDataResponse) => Promise<void>) | null = null;

  /** updated using ping() */
  private countListeners : number = 0;

  /** non-null when waiting for data matching this uid */
  private flagWaitingUID : string | null = null;

  // MARK: private
  // Methods

  /** Kudos to GeeksForGeeks
   * https://www.geeksforgeeks.org/javascript/how-to-wait-n-seconds-in-javascript/
  */
  private sleep = async (ms : number) => new Promise((resolve) => setTimeout(resolve, ms));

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

  /** send messages to correct handlers ... */
  private postmaster(event : MessageEvent) {

    var msg;
    if(typeof(event.data) === 'string') {
      msg = event.data;
    } else if ((typeof(event.data) === 'object')&&(event.data.typeof === 'MsLilyBroadcastMessage')) {
      msg = (<MsLilyBroadcastMessage>event.data).messageType;
    } else {
      this.taskpaneLog(`MsLilyBroadcastManager::postmaster(): rec'd event with unknown data type; ignoring.`);
      return;
    }

    this.taskpaneLog(`MsLilyBroadcastManager::postmaster(): handling "${msg}"`);
    switch (msg) {

      // send ping; counts number of 'other' panels
      case "ping":
        this.bc?.postMessage("pingResponse");
        break;

      // handle echo
      case "pingResponse":
        this.countListeners = ++this.countListeners;
        break;

      case "requestData":
        if(this.handleIncomingRequest) {
          this.taskpaneLog(`  Rec'd request - calling handler.`);
          this.handleIncomingRequest(<MsLilyBroadcastDataRequest>((event.data).data));
        } else {
          this.taskpaneLog(`  Rec'd request, but no handler set. Ignoring.`);
        }
        break;
      
      case "responseData":
        if (this.handleIncomingResponse) {
          this.taskpaneLog(`  Rec'd response - calling handler.`);
          const responseData : MsLilyBroadcastDataResponse = <MsLilyBroadcastDataResponse>(event.data.data);
          this.handleIncomingResponse(responseData);
          if(responseData.uid == this.flagWaitingUID) {
            this.flagWaitingUID = null; // internally, at least ... success!
          }
        } else {
          this.taskpaneLog(`  Rec'd response, but no handler set. Ignoring.`);
        }
        break;

      default:
        this.taskpaneLog(`  Rec'd unknown message: ${msg}`);
        break;
    }
  }

  // MARK: public
  // Methods

  /** join the MsLily BroadcastChannel; throws on error */
  constructor(panelID : string, taskpaneLogElement: HTMLTextAreaElement | null) {
    this.panelID = panelID;
    this.taskpaneLogElement = taskpaneLogElement;
    this.bc = new BroadcastChannel(msl_BroadcastChannel); // listen on channel

    if(this.bc) {
        this.bc.onmessage = (ev) => { this.postmaster(ev); }; // attach message handler
    } else {
        const msg = "MsLilyBroadcastManager::constructor(): failed to allocate BroadcastChannel handle. Cannot communicate.";
        this.taskpaneLog(msg);
        throw new Error(msg);
    }
  }

  /** assign a function to handle incoming responses */
  setIncomingResponseHandler(callback : ((data : MsLilyBroadcastDataResponse) => Promise<void>) | null) {
    this.handleIncomingResponse = callback;
  }

  /** assign a function to handle incoming requests */
  setIncomingRequestHandler(callback : ((data : MsLilyBroadcastDataRequest) => Promise<void>) | null) {
    this.handleIncomingRequest = callback;
  }

  /** get countListeners (number of other active panels on BrodcastChannel) */
  getcountListeners() : number {
    return this.countListeners;
  }

  /** get flagWaiting; true when a request has been made, but no answer rec'd */
  isWaiting() : boolean {
    return (this.flagWaitingUID != null);
  }

  /* reset class/static countListeners, then broadcast 'ping'. sleepMilliseconds is clipped to [0 - 5000]; throws on error. */
  async ping(sleepMilliseconds : number) : Promise<number> {
    if(this.bc) {

        if(sleepMilliseconds > 5000) {
            this.taskpaneLog("MsLilyBroadcastManager::ping(): clipping sleepMilliseconds to 5000");
            sleepMilliseconds = 5000;
        } else if (sleepMilliseconds < 0) {
            this.taskpaneLog("MsLilyBroadcastManager::ping(): clipping sleepMilliseconds to 0");
            sleepMilliseconds = 0;
        }

      this.taskpaneLog(`MsLilyBroadcastManager::ping(): broadcasting ping`);
      this.countListeners = 0;
      this.bc.postMessage("ping");

      try {
        await this.sleep(sleepMilliseconds);
      } catch (error) {
        this.taskpaneLog("MsLilyBroadcastManager::ping(): failed - caught error during await sleep().");
        this.logError("MsLilyBroadcastManager::ping()", error);
        return -1;
      };

      return this.countListeners;
    } else {
        const msg = "MsLilyBroadcastManager::ping(): failing; invalid BroadcastChannel object.";
        this.taskpaneLog(msg);
        throw new Error(msg);
    }
  }

    /** broadcast a request for data (seek data from caller); throws on error.*/
  postRequest(requestDetails : MsLilyBroadcastDataRequest) {
   this.taskpaneLog("MsLilyBroadcastManager::postRequest(): sending request");
    if(this.bc) {
      this.bc?.postMessage(<MsLilyBroadcastMessage>{
        typeof : "MsLilyBroadcastMessage",
        messageType : "requestData",
        data : requestDetails
        });
      this.flagWaitingUID = requestDetails.uid;
    } else {
      const msg = "MsLilyBroadcastManager::postRequest(): bc not set ... cannot use BroadcastChannel.";
      this.taskpaneLog(msg);
      throw new Error(msg);
    }
  }

  /** broadcast a response (return data to caller); throws on error.*/
  postResponse(responseDetails : MsLilyBroadcastDataResponse) {
    this.taskpaneLog("MsLilyBroadcastManager::postResponse(): sending response");
    if(this.bc) {
      this.bc?.postMessage(<MsLilyBroadcastMessage>{
        typeof : "MsLilyBroadcastMessage",
        messageType : "responseData",
        data : responseDetails
        });
    } else {
        const msg = "MsLilyBroadcastManager::postResponse(): bc not set ... cannot use BroadcastChannel.";
        this.taskpaneLog(msg);
        throw new Error(msg);
    }
  }

}; // end class BroadcastManager