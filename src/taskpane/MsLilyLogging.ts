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