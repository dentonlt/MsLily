/** MsLilyBroadcastChannelMgr.ts
 * class/manager for inter-pane communications using BroadcastChannel
 */

import { MsLilyLogPriority, msl_LogConfig, msl_Log } from './MsLilyLogging';  

// MARK: TYPES, CONST
///////
// TYPES, CONSTANTS
//////

/* UID for MsLily BroadcastChannel */
const msl_BroadcastChannel: string = "msl_BroadcastChannel";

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
  private log (where: string, msg: any, priority: MsLilyLogPriority = MsLilyLogPriority.low_tracking) {
    msl_Log("MsLilyBroadcastManager::" + where, msg, priority);
  }

  /** send messages to correct handlers ... */
  private postmaster(event : MessageEvent) {

    var msg;
    if(typeof(event.data) === 'string') {
      msg = event.data;
    } else if ((typeof(event.data) === 'object')&&(event.data.typeof === 'MsLilyBroadcastMessage')) {
      msg = (<MsLilyBroadcastMessage>event.data).messageType;
    } else {
      this.log("postmaster()", "ends early; ignoring event with unknown data type.", MsLilyLogPriority.medium_warnings);
      return;
    }

    this.log("postmaster()", `handling message: ${msg}`, MsLilyLogPriority.lowest_debug);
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
          this.log("postmaster()", `Rec'd request - calling handler.`, MsLilyLogPriority.lowest_debug);
          this.handleIncomingRequest(<MsLilyBroadcastDataRequest>((event.data).data));
        } else {
          this.log("postmaster()", `Rec'd request, but no handler set. Ignoring.`, MsLilyLogPriority.lowest_debug);
        }
        break;
      
      case "responseData":
        if (this.handleIncomingResponse) {
          this.log("postmaster()", `Rec'd response - calling handler.`, MsLilyLogPriority.lowest_debug);
          const responseData : MsLilyBroadcastDataResponse = <MsLilyBroadcastDataResponse>(event.data.data);
          this.handleIncomingResponse(responseData);
          if(responseData.uid == this.flagWaitingUID) {
            this.flagWaitingUID = null; // internally, at least ... success!
          }
        } else {
          this.log("postmaster()", `Rec'd response, but no handler set. Ignoring.`, MsLilyLogPriority.medium_warnings);
        }
        break;

      default:
        this.log("postmaster()", `ignoring unknown message: ${msg}`, MsLilyLogPriority.medium_warnings);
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
      this.log("constructor()", "failed to allocate BroadcastChannel handle. Cannot communicate.", MsLilyLogPriority.all_critical);
      throw new Error("MsLilyBroadcastManager::constructor(): failed to allocate BroadcastChannel handle. Cannot communicate.");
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
    if(!this.bc) {
      const msg = "failing; invalid BroadcastChannel object.";
      this.log("ping()", msg, MsLilyLogPriority.all_critical);
      throw new Error("MsLilyBroadcastManager::ping(): " + msg);
    }

    if(sleepMilliseconds > 5000) {
        this.log("ping()", "clipping sleepMilliseconds to 5000", MsLilyLogPriority.lowest_debug);
        sleepMilliseconds = 5000;
    } else if (sleepMilliseconds < 0) {
        this.log("ping()", "clipping sleepMilliseconds to 0", MsLilyLogPriority.lowest_debug);
        sleepMilliseconds = 0;
    }

    this.log("ping()", "posting ping", MsLilyLogPriority.lowest_debug);
    this.countListeners = 0;
    this.bc.postMessage("ping");

    try {
      await this.sleep(sleepMilliseconds);
    } catch (error) {
      this.log("ping()", error, MsLilyLogPriority.all_critical);
      return -1;
    };

    this.log("ping()", `${this.countListeners} listeners`, MsLilyLogPriority.lowest_debug);
    return this.countListeners;

  }

  /** broadcast a request for data (seek data from caller); throws on error.*/
  postRequest(requestDetails : MsLilyBroadcastDataRequest) {
    this.log("postRequest()", "starts", MsLilyLogPriority.low_tracking);
    if(this.bc) {
      this.bc?.postMessage(<MsLilyBroadcastMessage>{
        typeof : "MsLilyBroadcastMessage",
        messageType : "requestData",
        data : requestDetails
        });
      this.flagWaitingUID = requestDetails.uid;
    } else {
      const msg = "bc not set ... cannot use BroadcastChannel.";
      this.log("postRequest()", msg, MsLilyLogPriority.all_critical);
      throw new Error("postRequest(): " + msg);
    }
    this.log("postRequest()", "ends normally", MsLilyLogPriority.low_tracking);
  }

  /** broadcast a response (return data to caller); throws on error.*/
  postResponse(responseDetails : MsLilyBroadcastDataResponse) {
    this.log("postResponse()", "starts", MsLilyLogPriority.low_tracking);
    if(this.bc) {
      this.bc?.postMessage(<MsLilyBroadcastMessage>{
        typeof : "MsLilyBroadcastMessage",
        messageType : "responseData",
        data : responseDetails
        });
    } else {
      const msg = "bc not set ... cannot use BroadcastChannel.";
      this.log("postResponse()", msg, MsLilyLogPriority.all_critical);
      throw new Error("postResponse(): " + msg);
    }
    this.log("postResponse()", "ends normally", MsLilyLogPriority.low_tracking);
  }

}; // end class BroadcastManager