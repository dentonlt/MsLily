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

export var msl_logConfig : MsLilyLogConfig = {
  enabled: true,
  verbosity: MsLilyLogPriority.high_errors,
  maxLogSize: 20000,
  taskpaneLogElement: null
};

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
export function msl_Log(where : string, msg: any, priority: MsLilyLogPriority = 5): void {

  try {
    if(priority > msl_logConfig.verbosity) return;

    var flag: string = "";
    switch (priority) {
      case MsLilyLogPriority.all_critical:
        flag = "[C]";
        break;
      
      case MsLilyLogPriority.highest_throws:
        flag = "[T]";
        break;
      
      case MsLilyLogPriority.high_errors:
        flag = "[E]";
        break;

      case MsLilyLogPriority.medium_warnings:
        flag = "[W]";
        break;

      case MsLilyLogPriority.lowest_debug:
      case MsLilyLogPriority.low_tracking:
      default:
        break;
    }

    const out = (msg instanceof OfficeExtension.Error
        ? `${flag} ${where}: ${msg.code}: ${msg.message} ${JSON.stringify(msg.debugInfo)}`
        : `${flag} ${where}: ${String(msg)}`);
        
    console.log(out);

    const e = msl_logConfig.taskpaneLogElement;
    if(!e) return;
    e.value = (e.value + `${out}\n`).slice(-msl_logConfig.maxLogSize);
    e.scrollTop = e.scrollHeight;
  } catch {
    // swallow errors
  }

}