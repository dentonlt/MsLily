/* MsLilyXMLPartManager

  CHANGES
  20261024 - dentonlt; first version
  20261026 - dentonlt; excerpt class/interface from standalone project to module
w  20261215 - dentonlt; change/prefer null in MsLilyXMLPartNode, getXML()

*/

// container for data pushed into XML tree.
// 20261215: Prefer T | null here.
export interface MsLilyXMLPartNode {
  namespace: string | null;
  id : string | null;
  codeSimple : string | null;
  codeAdvanced : string | null;
  isNullObject: boolean;
}

//// Class XMLPartManager
// Wrapper for common customXMLPart tasks. This manages a single layer of sibling elements.
// Note this hard-codes root element name "entries" and node name "entry".
// To do: make these flexible in the future ...
export default class MsLilyXMLPartManager {

  // INSTANCE
  private static instance: MsLilyXMLPartManager | null = null;

  // PROPERTIES
  namespace : string;
  taskpaneLogElement : HTMLTextAreaElement | null = null;

  // METHODS

  /** log output to user's element, if logging enabled */
  private taskpaneLog(msg: string) {
    console.log(msg); // cc stdout
    if (this.taskpaneLogElement) { // append, scroll to bottom
      this.taskpaneLogElement!.value += msg + "\n";
      this.taskpaneLogElement.scrollTop = this.taskpaneLogElement.scrollHeight;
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

  /** escape text; prepares writing text to XML */
  public escapeStringToXML(text : string) : string {
    const encodingMap : Record<string, string> = {
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&apos;'
    };

    try {
      text = text.replace(/[&<>"']/g, (matchedChar) => encodingMap[matchedChar]);
    } catch (error) {
      const caller = "escapeStringToXML()";
      this.taskpaneLog("MsLilyXMLPartManager::" + caller + ": failed - caught error in text.replace().");
      this.logError("MsLilyXMLPartManager::" + caller + "() failed: ", error);
      return "";
    }
    // this.taskpaneLog("MsLilyXMLPartMgr::escapeStringToXML() returns {" + text + "}")
    return text;
  }

  /** de-escapes text read from XML */
  public deescapeStringFromXML(text : string) : string {
    const deencodingMap : Record<string, string> = {
      '&amp;' : '&',
      '&lt;' : '<',
      '&gt;' : '>',
      '&quot;' : '"',
      '&apos;' : "'"
    };
    for(const [key, value] of Object.entries(deencodingMap)) {
      const r = new RegExp(key, 'g');
      text = text.replace(r, value);
    }
    // this.taskpaneLog("MsLilyXMLPartMgr::deescapeStringFromXML() returns {" + text + "}")
    return text;
  }

  /** default constructor */
  public constructor(namespace : string, taskpaneLogElement : HTMLTextAreaElement | null) {
    this.namespace = namespace;
    this.taskpaneLogElement = taskpaneLogElement;
  }

  /** for this object's namespace, return full XML as text */
  public async getXML() : Promise<string | null> {
    try {
      return await Word.run(async (context) => {
        this.taskpaneLog("XMLPartManager::getXML() begins");
        
        // search for parts using namespace :)
        const parts = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if(parts.isNullObject) {
          this.taskpaneLog("did not find matching part.");
          this.taskpaneLog("XMLPartManager::getXML() ends");
          return null;
        }

        const xmlString = parts.getXml();
        await context.sync();

        xmlString.value = this.deescapeStringFromXML(xmlString.value);

        this.taskpaneLog("XML String:\n" + xmlString.value + "\n");
        this.taskpaneLog("XMLPartManager::getXML() ends");
        return xmlString.value;
      });
    } catch (error) {
      this.taskpaneLog("MsLilyXMLPartManager::getXML(node): failed - caught error in Word.run().");
      this.logError("MsLilyXMLPartManager::getXML()", error);
      return null;
    };
  } // end getXML();

  /** print matching XML content, return XMLPartNode object; on error, property XMLPartNode.isNullObject = true */
  public async getByID(id : string) : Promise<MsLilyXMLPartNode> {

    //this.taskpaneLog("\nXMLPartManager::getByID() starts");
    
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

        if (parts.isNullObject) {
          // this.taskpaneLog("MsLilyXMLManager::getByID(): Word.document.customXmlParts.getByNamespace() returned null - no custom part.");
          return;
        }

        const xmlText = parts.getXml(); // get tree
        await context.sync();

        if(!xmlText) {
          // var msg : string = "MsLilyXMLManager::getByID(): getXml() returned null - no matches possible."; 
          // this.taskpaneLog(msg);
          return;
        }

        const p = new DOMParser(); // set up parser
        const d = p.parseFromString(xmlText.value, "text/xml");
        if (!d) {
          var msg : string = "MsLilyXMLManager::getByID(): DOMParser.parseFromString() returned null. Cannot parse XML."; 
          this.taskpaneLog(msg);
          return;
        }

        // get nodes with matching id
        const nodes = d.querySelectorAll("[id=\"" + id + "\"]");
        if(nodes.length < 1) {
          // this.taskpaneLog("no matches for ID.");
          return;
        }
        /*} else if (nodes.length > 1) {
          this.taskpaneLog("More than one match found! Only printing and returning first find.");
        }*/

        r.id = nodes[0].getAttribute("id")!;
        r.codeSimple = this.deescapeStringFromXML(nodes[0].childNodes[0].textContent ?? "");
        r.codeAdvanced = this.deescapeStringFromXML(nodes[0].childNodes[1].textContent ?? "");      
        r.namespace = nodes[0].getAttribute("xmlns");
        r.isNullObject = false; // we got something!
        
      });
    } catch (error) {
      this.taskpaneLog("MsLilyXMLPartManager::getByID(node): failed - caught error in Word.run().");
      this.logError("MsLilyXMLPartManager::getByID()", error);
      r.isNullObject = true; // jic
      return r;
    };
    // this.taskpaneLog("XMLPartManager::getByID() ends");
    return r;
  }
   
  // add a node. If node.id is blank, add() will generate a GUID for the id.
  public async add(node : MsLilyXMLPartNode) : Promise<void> {
    // this.taskpaneLog("\nMsLilyXMLPartManager::add(id = " + node.id + ") starts");

    if(!node.id) {
      this.taskpaneLog("MsLilyXMLPartManager::add(node): failed - node.id is null, cannot add.");
      return;
    }

    if(node.namespace) {
      this.taskpaneLog("MsLilyXMLPartManager::add(node): node.namespace is set, but will be ignored.")
    }

    try {
      await Word.run(async (context) => {
        const XMLItem : string = // set up the data to be inserted ...
          "<entry xmlns='" + this.namespace + "' id='" + node.id + "'>" +
          "<codeSimple>" + this.escapeStringToXML(node.codeSimple ?? "") + "</codeSimple>" +
          "<codeAdvanced>" + this.escapeStringToXML(node.codeAdvanced ?? "") + "</codeAdvanced>" +
          "</entry>"; 

        const part = context.document.customXmlParts // check for existing customXMLPart
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        part.load("isNullObject");
        await context.sync();

        if (part.isNullObject) { // start a new custom part, append our data
          this.taskpaneLog("MsLilyXMLPartManager::add(): Creating new CustomXMLPart.");
          context.document.customXmlParts.add("<entries xmlns='" + this.namespace +"'>" + XMLItem + "</entries>");
          await context.sync();
        } else { // append to existing custom part
          this.taskpaneLog("MsLilyXMLPartManager::add(): Appending to existing CustomXMLPart. ns = " + this.namespace);
          part.insertElement("/base:entries", XMLItem, { base : this.namespace });
          await context.sync();
        } 
      }); // end Word.run()
    } catch (error) {
      this.taskpaneLog("MsLilyXMLPartManager::add(node): failed - caught error in Word.run().");
      this.logError("MsLilyXMLPartManager::add()", error);
      throw error; 
    }
    // this.taskpaneLog("MsLilyXMLPartManager::add() ends");
  }

  public async deleteByID(id : string) {
    this.taskpaneLog("\nXMLPartManager::deleteByID() starts");

    try {
      await Word.run(async (context) => {

        const part = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();
        if (part.isNullObject) {
          this.taskpaneLog("Found no matching custom part");
        }

        this.taskpaneLog("Deleting.")
        part.deleteElement(`/ns:entries/ns:entry[@id='${id}']`, { ns: this.namespace });

      });
      this.taskpaneLog("nXMLPartManager::deleteByID() ends");
    } catch (error) {
      this.taskpaneLog("MsLilyXMLPartManager::deleteByID(): failed - caught error in Word.run().");
      this.logError("MsLilyXMLPartManager::deleteByID()", error);
      return null;
    };
  }

  // delete the full customXMLpart. Careful: this will definitely delete all lilypond code ...
  public async deleteAll() {
    try {
      await Word.run(async (context) => {
        this.taskpaneLog("\nXMLPartManager::deleteAll() starts");
      
        const part = context.document.customXmlParts
          .getByNamespace(this.namespace)
          .getOnlyItemOrNullObject();
        await context.sync();

        if(part.isNullObject) {
          this.taskpaneLog("no matching part for namespace - nothing to do.")
        } else {
          this.taskpaneLog("deleting.");
          part.delete();
          await context.sync();
        }
        this.taskpaneLog("XMLPartManager::deleteAll() ends");
      });
    } catch (error) {
      this.taskpaneLog("MsLilyXMLPartManager::deleteAll(): failed - caught error in Word.run().");
      this.logError("MsLilyXMLPartManager::deleteAll()", error);
      return;
    };
  } // end deleteAll()

  /** find all images with altTextDescription = id
   * 
   * @returns -1 if DOMParser fails; -99 on throw inside Word.run(), or number of images found.
   * @description This searches document.body.getOoxml() for images with descr text matching id.
  */
  public async countDuplicates(id : string) : Promise<number> {
    // this.taskpaneLog("\nMsLilyXMLPartManager::countDuplicates() starts");
    try {
      return await Word.run(async (context) => {
        // get document body XML
        const body = context.document.body.getOoxml();
        // this.taskpaneLog("\nMsLilyXMLPartManager::countDuplicates() await context.sync() ...");
        await context.sync();
        
        // parse XML
        // this.taskpaneLog("\nMsLilyXMLPartManager::countDuplicates() parsing doc body XML");
        const p = new DOMParser();
        const d = p.parseFromString(body.value, "application/xml");
        if(!d) {
          // this.taskpaneLog("MsLilyXMLPartManager::countDuplicates(): DOMParser.parseFromString() returned null. Cannot parse XML.");
          return -1;
        }

        // count images (1) w/ matching id and (2) skip those in the mc:Fallback area (they're a duplicate of mc:Choice)
        const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        const MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        const NSResolver: XPathNSResolver = (prefix) => prefix === "wp" ? WP_NS : prefix === "mc" ? MC_NS : null;
        const XPathString = `count(//wp:docPr[@descr='${id}' and not(ancestor::mc:Fallback)])`; // careful/warning: XPATH does not escape characters ...
        const count = d.evaluate(XPathString, d, NSResolver, XPathResult.NUMBER_TYPE, null).numberValue;

        this.taskpaneLog("MsLilyXMLPartManager::countDuplicates(): " + count + " images with id " + id);
        // this.taskpaneLog("MsLilyXMLPartManager::countDuplicates() ends");
        return count;
      });
    } catch (error) {
      this.taskpaneLog("MsLilyXMLPartManager::countDuplicates(): failed - caught error in Word.run().");
      this.logError("MsLilyXMLPartManager::countDuplicates()", error);
      return -99;
    };
  } // end countDuplicates()

}; // end class MsLilyXMLPartManager