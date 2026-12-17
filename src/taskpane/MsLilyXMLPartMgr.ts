/* MsLilyXMLPartManager */

import { MsLilyLogPriority, msl_logConfig, msl_Log } from './MsLilyLogging';  

// container for data pushed into XML tree.
export interface MsLilyXMLPartNode {
  namespace: string | null;
  id : string | null;
  codeSimple : string | null;
  codeAdvanced : string | null;
}

//// class MsLilyXMLPartManager
// Wrapper for common customXMLPart tasks. This manages a single layer of sibling elements.
// Note this hard-codes root element name "entries" and node name "entry".
// To do: make these flexible in the future ...
export default class MsLilyXMLPartManager {

  // INSTANCE
  private static instance: MsLilyXMLPartManager | null = null;

  // PROPERTIES
  maxLogSize : number = 10000;
  namespace : string;

  // METHODS

  private log(where: string, msg: any, priority: MsLilyLogPriority = MsLilyLogPriority.high_errors) {
    msl_Log("MsLilyXMLPartManager::" + where, msg, priority);
  }

  /** escape text */
  public escapeStringToXML(text : string): string {
    this.log("escapeStringToXML()", "runs", MsLilyLogPriority.low_tracking)
    const XMLEntities : Readonly<Record<string, string>> = {
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&apos;'
    };
    return text = text.replace(/[&<>"']/g, (matchedChar) => XMLEntities[matchedChar]);
  }

  /** de-escapes text */
  public deescapeStringFromXML(text : string): string {
    this.log("escapeStringFromXML()", "runs", MsLilyLogPriority.low_tracking)
    const XMLEntities : Readonly<Record<string, string>> = {
      '&amp;' : '&',
      '&lt;' : '<',
      '&gt;' : '>',
      '&quot;' : '"',
      '&apos;' : "'"
    };
    return text.replace(/&(?:amp|lt|gt|quot|apos);/g, entity => XMLEntities[entity])
  }

  /** default constructor */
  public constructor(namespace : string) {
    this.log("constructor()", "runs", MsLilyLogPriority.low_tracking)
    this.namespace = namespace;
  }

  /** for this object's namespace, return raw XML as text */
  public async getXML(): Promise<string | null> {
    this.log("getXML()", "starts", MsLilyLogPriority.low_tracking)
    try {
      return await Word.run(async (context) => {       

        const part = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if (part.isNullObject) {
          this.log("getXML()", "no XML part (or multiple matching parts) found.", MsLilyLogPriority.lowest_debug);
          this.log("getXML()", "ends normally", MsLilyLogPriority.low_tracking)
          return null;
        }

        const xmlString = part.getXml();
        await context.sync();

        this.log("getXML()", "ends normally", MsLilyLogPriority.low_tracking)
        return xmlString.value;
      });
    } catch (error) {
      this.log("getXML(node)", error);
      this.log("getXML()", "ends on error", MsLilyLogPriority.low_tracking)
      throw error;
    }
    
  }

  /** get matching content from customXMLPart.
   * @returns  returns the node found, null if no matches. Throws on error.
  */
  public async getByID(id : string): Promise<MsLilyXMLPartNode | null> {
    this.log("getByID()", "runs", MsLilyLogPriority.low_tracking)
    try {
      const xmlText = await this.getXML();
      if (!xmlText) { 
        this.log("getByID()", "ends normally; getXML() returned null.", MsLilyLogPriority.low_tracking);
        return null;
      }

      const p = new DOMParser();
      const d = p.parseFromString(xmlText, "text/xml");
      if (d.querySelector("parsererror")) {
        this.log("getByID()", "ends on error; DOMParser.parseFromString() returned error: cannot parse XML.", MsLilyLogPriority.high_errors);
        return null;
      }

      const node = Array.from(d.getElementsByTagName("*"))
        .find(el => el.getAttribute("id") === id);
      if (!node) {
        this.log("getByID()", "ends normally; no matches.", MsLilyLogPriority.low_tracking);
        return null;
      }

      this.log("getByID()", "ends normally", MsLilyLogPriority.low_tracking);
      return {
        id,
        codeSimple: node.querySelector(":scope > codeSimple")?.textContent ?? "",
        codeAdvanced: node.querySelector(":scope > codeAdvanced")?.textContent ?? "",
        namespace: node.namespaceURI
      }

    } catch (error) {
      this.log("getByID(node)", error, MsLilyLogPriority.high_errors);
      throw error;
    }
  }
   
  // add node to CustomXMLPart
  public async add(node : MsLilyXMLPartNode): Promise<boolean> {
    this.log("add()", "starts", MsLilyLogPriority.low_tracking);

    if (!node.id) {
      this.log("add()", "failed, ends on error. Incoming node.id is null, cannot add.", MsLilyLogPriority.high_errors);
      return false;
    }

    try {
      await Word.run(async (context) => {
        
        this.log("add()", "preparing XML for insertion", MsLilyLogPriority.lowest_debug);

        const XMLItem : string = 
          "<entry xmlns='" + this.namespace + "' id='" + node.id + "'>" +
          "<codeSimple>" + this.escapeStringToXML(node.codeSimple ?? "") + "</codeSimple>" +
          "<codeAdvanced>" + this.escapeStringToXML(node.codeAdvanced ?? "") + "</codeAdvanced>" +
          "</entry>";

        this.log("add()", "query document.customXmlParts", MsLilyLogPriority.lowest_debug);
        const part = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if (part.isNullObject) {
          this.log("add()", "insert new customXMLPart", MsLilyLogPriority.lowest_debug);
          context.document.customXmlParts.add("<entries xmlns='" + this.namespace +"'>" + XMLItem + "</entries>");
        }
        else { // append to existing custom part
          if (Office.context.requirements.isSetSupported('WordApiDesktop', '1.2')) {
            this.log("add()", "append to customXMLPart (part.insertElement())", MsLilyLogPriority.lowest_debug);
            part.insertElement("/base:entries", XMLItem, { base : this.namespace }, 0); // Word Desktop
          } else { // Word on Web (intermittently fails part.insertElement())
            this.log("add()", "append to customXMLPart: get/set part XML", MsLilyLogPriority.lowest_debug);
            const xmlResult = part.getXml();
            await context.sync();

            const doc = new DOMParser().parseFromString(xmlResult.value, "application/xml");
            if(doc.querySelector("parsererror")) {
              this.log("add()", "Error parsing document XML; existing XML could not be parsed.", MsLilyLogPriority.high_errors);
              return false;
            }
            
            const frag = new DOMParser().parseFromString(XMLItem, "application/xml");
            if(frag.querySelector("parsererror")) {
              this.log("add()", "Error parsing XMLItem; content could not be parsed.", MsLilyLogPriority.high_errors);
              return false;
            }

            this.log("add()", "inserting changes (part.setXml())", MsLilyLogPriority.lowest_debug);
            doc.documentElement.appendChild(doc.importNode(frag.documentElement, true));
            part.setXml(new XMLSerializer().serializeToString(doc));
          }
          await context.sync();          
        } 
      }); // end Word.run()
    } catch (error) {
      this.log("add()", error, MsLilyLogPriority.all_critical);
      return false;
    }
    this.log("add()", "ends normally", MsLilyLogPriority.low_tracking);
    return true;
  }

  public async deleteByID(id : string): Promise<boolean> {
    this.log("deleteByID()", "runs", MsLilyLogPriority.low_tracking);
    try {
      return await Word.run(async (context) => {

        const part = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if (part.isNullObject) {
          this.log("deleteByID()", "ends normally; no part to delete", MsLilyLogPriority.low_tracking);
          return false;
        }

        part.deleteElement(`/ns:entries/ns:entry[@id='${id}']`, { ns: this.namespace });
        this.log("deleteByID()", "ends normally", MsLilyLogPriority.low_tracking);
        return true;
      });
    } catch (error) {
      this.log("deleteByID()", error, MsLilyLogPriority.all_critical);
      return false;
    }
  }

  // delete the full customXMLpart. Careful: this will definitely delete all lilypond code ...
  public async deleteAll(): Promise<boolean> {
    this.log("deleteAll()", "runs", MsLilyLogPriority.low_tracking);
    try {
      return await Word.run(async (context) => {
        const part = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if (part.isNullObject) {
          this.log("deleteAll()", "ends normally; no part to delete", MsLilyLogPriority.low_tracking);
          return true;
        }

        part.delete();
        await context.sync();

        this.log("deleteAll()", "ends normally", MsLilyLogPriority.low_tracking);
        return true;
      });
    } catch (error) {
      this.log("deleteAll()", error, MsLilyLogPriority.all_critical);
      return false;
    }
  } // end deleteAll()

  /** find all images with altTextDescription = id
   * 
   * @returns -1 if DOMParser fails; -99 on throw inside Word.run(), or number of images found.
   * @description This searches document.body.getOoxml() for images with descr text matching id.
  */
  public async countDuplicates(id : string): Promise<number> {
    this.log("countDuplicates()", "runs", MsLilyLogPriority.low_tracking);
    try {
      return await Word.run(async (context) => {
        const body = context.document.body.getOoxml();
        await context.sync();
        
        const p = new DOMParser();
        const d = p.parseFromString(body.value, "application/xml");
        if (d.querySelector("parsererror")) {
          this.log("countDuplicates()", "ends on error; DOMParser returned parsing error.", MsLilyLogPriority.high_errors);
          return -1;
        }

        // count images (1) w/ matching id and (2) skip those in the mc:Fallback area (they're a duplicate of mc:Choice)
        const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        const MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        const NSResolver: XPathNSResolver = (prefix) => prefix === "wp" ? WP_NS : prefix === "mc" ? MC_NS : null;
        const XPathString = `count(//wp:docPr[@descr='${this.escapeStringToXML(id)}' and not(ancestor::mc:Fallback)])`;
        const count = d.evaluate(XPathString, d, NSResolver, XPathResult.NUMBER_TYPE, null).numberValue;

        this.log("countDuplicates()", "found " + count + " images w/ id " + id, MsLilyLogPriority.lowest_debug);
        this.log("countDuplicates()", "ends normally", MsLilyLogPriority.low_tracking);
        return count;
      });
    } catch (error) {
      this.log("countDuplicates()", error, MsLilyLogPriority.all_critical);
      return -99;
    }
  } // end countDuplicates()

}; // end class MsLilyXMLPartManager