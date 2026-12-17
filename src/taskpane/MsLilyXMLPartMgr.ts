/* MsLilyXMLPartManager */

// container for data pushed into XML tree.
export interface MsLilyXMLPartNode {
  namespace: string | null;
  id : string | null;
  codeSimple : string | null;
  codeAdvanced : string | null;
  isNullObject: boolean;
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
  taskpaneLogElement : HTMLTextAreaElement;

  // METHODS

  /** log to caller's UI element, tee console */
  private taskpaneLog(where : string, msg: any): void {
    const out = (msg instanceof OfficeExtension.Error
        ? `MsLilyXMLPartManager::${where}: ${msg.code}: ${msg.message} ${JSON.stringify(msg.debugInfo)}`
        : `MsLilyXMLPartManager::${where}: ${String(msg)}`);

    console.log(out);

    const e = this.taskpaneLogElement;
    e.value = (e.value + `${out}\n`).slice(-this.maxLogSize);
    e.scrollTop = e.scrollHeight;
  }

  /** escape text */
  public escapeStringToXML(text : string): string {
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
  public constructor(namespace : string, taskpaneLogElement : HTMLTextAreaElement) {
    this.namespace = namespace;
    this.taskpaneLogElement = taskpaneLogElement;
  }

  /** for this object's namespace, return full XML as text */
  public async getXML(): Promise<string | null> {
    try {
      return await Word.run(async (context) => {       

        const part = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if (part.isNullObject) {
          this.taskpaneLog("getXML()", "no XML part (or multiple matching parts) found.");
          return null;
        }

        const xmlString = part.getXml();
        await context.sync();
        return xmlString.value;

      });
    } catch (error) {
      this.taskpaneLog("getXML(node)", error);
      throw error;
    }
  }

  /** print matching XML content, return XMLPartNode object; on error, returns XMLPartNode.isNullObject = true */
  public async getByID(id : string): Promise<MsLilyXMLPartNode> {
    
    var r : MsLilyXMLPartNode = {
      id : null,
      namespace : null,
      codeAdvanced : null,
      codeSimple : null,
      isNullObject : true
    };

    try {
      await Word.run(async (context) => {

        const parts = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if (parts.isNullObject) return;

        const xmlText = parts.getXml();
        await context.sync();
        if (!xmlText) { 
          this.taskpaneLog("getByID()", "no XML found.");
          return;
        }

        const p = new DOMParser();
        const d = p.parseFromString(xmlText.value, "text/xml");
        if (!d) {
          this.taskpaneLog("getByID()", "DOMParser.parseFromString() returned null. Cannot parse XML.");
          return;
        }

        const nodes = d.querySelectorAll("[id=\"" + id + "\"]");
        if (nodes.length < 1) {
          this.taskpaneLog("getByID()", "no matches for ID.");
          return;
        }

        r.id = nodes[0].getAttribute("id");
        r.codeSimple = this.deescapeStringFromXML(nodes[0].childNodes[0].textContent ?? "");
        r.codeAdvanced = this.deescapeStringFromXML(nodes[0].childNodes[1].textContent ?? "");      
        r.namespace = nodes[0].getAttribute("xmlns");
        r.isNullObject = false;
      });
    } catch (error) {
      this.taskpaneLog("getByID(node)", error);
    }

    return r;
  }
   
  // add node to CustomXMLPart
  public async add(node : MsLilyXMLPartNode): Promise<boolean> {

    if (!node.id) {
      this.taskpaneLog("add(node): failed - node.id is null, cannot add.");
      return false;
    }

    try {
      await Word.run(async (context) => {
        
        const XMLItem : string = 
          "<entry xmlns='" + this.namespace + "' id='" + node.id + "'>" +
          "<codeSimple>" + this.escapeStringToXML(node.codeSimple ?? "") + "</codeSimple>" +
          "<codeAdvanced>" + this.escapeStringToXML(node.codeAdvanced ?? "") + "</codeAdvanced>" +
          "</entry>";

        const part = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if (part.isNullObject) // make new custom part
          context.document.customXmlParts.add("<entries xmlns='" + this.namespace +"'>" + XMLItem + "</entries>");
        else { // append to existing custom part
          if (Office.context.requirements.isSetSupported('WordApiDesktop', '1.2')) {
            part.insertElement("/base:entries", XMLItem, { base : this.namespace }, 0); // Word Desktop
          } else { // Word on Web (intermittently fails part.insertElement())
            const xmlResult = part.getXml();
            await context.sync();
            const doc = new DOMParser().parseFromString(xmlResult.value, "application/xml");
            const frag = new DOMParser().parseFromString(XMLItem, "application/xml");
            doc.documentElement.appendChild(doc.importNode(frag.documentElement, true));
            part.setXml(new XMLSerializer().serializeToString(doc));
          }
          await context.sync();          
        } 
      }); // end Word.run()
    } catch (error) {
      this.taskpaneLog("add(node): failed - caught error in Word.run().");
      this.logError("add()", error);
      return false;
    }
    return true;
  }

  public async deleteByID(id : string): Promise<boolean> {
    try {
      return await Word.run(async (context) => {

        const part = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if (part.isNullObject)
          return false;

        part.deleteElement(`/ns:entries/ns:entry[@id='${id}']`, { ns: this.namespace });
        return true;
      });
    } catch (error) {
      this.taskpaneLog("deleteByID(): failed - caught error in Word.run().");
      this.logError("deleteByID()", error);
      return false;
    }
  }

  // delete the full customXMLpart. Careful: this will definitely delete all lilypond code ...
  public async deleteAll(): Promise<boolean> {
    try {
      return await Word.run(async (context) => {
        const part = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if (part.isNullObject)
          return true;

        this.taskpaneLog("deleting.");
        part.delete();
        await context.sync();
        return true;
      });
    } catch (error) {
      this.taskpaneLog("deleteAll(): failed - caught error in Word.run().");
      this.logError("deleteAll()", error);
      return false;
    }
  } // end deleteAll()

  /** find all images with altTextDescription = id
   * 
   * @returns -1 if DOMParser fails; -99 on throw inside Word.run(), or number of images found.
   * @description This searches document.body.getOoxml() for images with descr text matching id.
  */
  public async countDuplicates(id : string): Promise<number> {
    // this.taskpaneLog("\ncountDuplicates() starts");
    try {
      return await Word.run(async (context) => {
        const body = context.document.body.getOoxml();
        await context.sync();
        
        const p = new DOMParser();
        const d = p.parseFromString(body.value, "application/xml");
        if (!d) return -1;

        // count images (1) w/ matching id and (2) skip those in the mc:Fallback area (they're a duplicate of mc:Choice)
        const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        const MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        const NSResolver: XPathNSResolver = (prefix) => prefix === "wp" ? WP_NS : prefix === "mc" ? MC_NS : null;
        const XPathString = `count(//wp:docPr[@descr='${this.escapeStringToXML(id)}' and not(ancestor::mc:Fallback)])`;
        const count = d.evaluate(XPathString, d, NSResolver, XPathResult.NUMBER_TYPE, null).numberValue;

        this.taskpaneLog("countDuplicates(): found " + count + " images w/ id " + id);
        return count;
      });
    } catch (error) {
      this.taskpaneLog("countDuplicates(): failed - caught error in Word.run().");
      this.logError("countDuplicates()", error);
      return -99;
    }
  } // end countDuplicates()

}; // end class MsLilyXMLPartManager