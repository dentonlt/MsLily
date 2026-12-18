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

    const out = (msg instanceof OfficeExtension.Error
        ? `${where}: ${msg.code}: ${msg.message} ${JSON.stringify(msg.debugInfo)}`
        : `${where}: ${String(msg)}`);
        
    console.log(out);

    const e = msl_logConfig.taskpaneLogElement;
    if(!e) return;
    e.value = (e.value + `${out}\n`).slice(-msl_logConfig.maxLogSize);
    e.scrollTop = e.scrollHeight;
  } catch {
    // swallow errors
  }

}