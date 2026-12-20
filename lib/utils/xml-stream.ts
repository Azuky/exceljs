import _ = require('./under-dash');

import utils = require('./utils');

// constants
const OPEN_ANGLE = '<';
const CLOSE_ANGLE = '>';
const OPEN_ANGLE_SLASH = '</';
const CLOSE_SLASH_ANGLE = '/>';

function pushAttribute(xml: string[], name: string, value: XmlStream.AttributeValue): void {
  xml.push(` ${name}="${utils.xmlEncode(value.toString())}"`);
}
function pushAttributes(xml: string[], attributes?: XmlStream.Attributes): void {
  if (attributes) {
    const tmp: string[] = [];
    _.each(attributes, (value, name) => {
      if (value !== undefined) {
        pushAttribute(tmp, name, value);
      }
    });
    xml.push(tmp.join(''));
  }
}

class XmlStream {
  private parts: string[];
  private openTags: string[];
  private rollbackPoints: XmlStream.RollbackPoint[];
  private leaf?: boolean;
  private startTagOpen?: boolean;
  constructor() {
    this.parts = [];
    this.openTags = [];
    this.rollbackPoints = [];
  }

  private get currentTag(): string | undefined {
    return this.openTags.length ? this.openTags[this.openTags.length - 1] : undefined;
  }

  /** @internal */
  get cursor(): number {
    // handy way to track whether anything has been added
    return this.parts.length;
  }

  /** @internal */
  openXml(docAttributes: XmlStream.Attributes): void {
    const xml = this.parts;
    // <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    xml.push('<?xml');
    pushAttributes(xml, docAttributes);
    xml.push('?>\n');
  }

  /** @internal */
  openNode(name: string, attributes?: XmlStream.Attributes): void {
    const parent = this.currentTag;
    const xml = this.parts;
    if (parent && this.startTagOpen) {
      xml.push(CLOSE_ANGLE);
    }

    this.openTags.push(name);

    // start streaming node
    xml.push(OPEN_ANGLE);
    xml.push(name);
    pushAttributes(xml, attributes);
    this.leaf = true;
    this.startTagOpen = true;
  }

  /** @internal */
  addAttribute(name: string, value: XmlStream.AttributeValue | undefined): void {
    if (!this.startTagOpen) {
      throw new Error('Cannot write attributes to node if it is not open');
    }
    if (value !== undefined) {
      pushAttribute(this.parts, name, value);
    }
  }

  /** @internal */
  addAttributes(attrs: XmlStream.Attributes): void {
    if (!this.startTagOpen) {
      throw new Error('Cannot write attributes to node if it is not open');
    }
    pushAttributes(this.parts, attrs);
  }

  /** @internal */
  writeText(text: XmlStream.Text): void {
    const xml = this.parts;
    if (this.startTagOpen) {
      xml.push(CLOSE_ANGLE);
      this.startTagOpen = false;
    }
    this.leaf = false;
    xml.push(utils.xmlEncode(text.toString()));
  }

  /** @internal */
  writeXml(xml: string): void {
    if (this.startTagOpen) {
      this.parts.push(CLOSE_ANGLE);
      this.startTagOpen = false;
    }
    this.leaf = false;
    this.parts.push(xml);
  }

  /** @internal */
  closeNode(): void {
    // closing with nothing open yields undefined here, as before (it throws or writes '</undefined>')
    const node = this.openTags.pop() as string;
    const xml = this.parts;
    if (this.leaf) {
      xml.push(CLOSE_SLASH_ANGLE);
    } else {
      xml.push(OPEN_ANGLE_SLASH);
      xml.push(node);
      xml.push(CLOSE_ANGLE);
    }
    this.startTagOpen = false;
    this.leaf = false;
  }

  /** @internal */
  leafNode(name: string, attributes?: XmlStream.Attributes, text?: XmlStream.Text): void {
    this.openNode(name, attributes);
    if (text !== undefined) {
      // zeros need to be written
      this.writeText(text);
    }
    this.closeNode();
  }

  /** @internal */
  closeAll(): void {
    while (this.openTags.length) {
      this.closeNode();
    }
  }

  /** @internal */
  addRollback(): number {
    this.rollbackPoints.push({
      xml: this.parts.length,
      stack: this.openTags.length,
      leaf: this.leaf,
      startTagOpen: this.startTagOpen,
    });
    return this.cursor;
  }

  /** @internal */
  commit(): void {
    this.rollbackPoints.pop();
  }

  /** @internal */
  rollback(): void {
    // rollback() with no addRollback() throws a TypeError on r.xml below, as before
    const r = this.rollbackPoints.pop() as XmlStream.RollbackPoint;
    if (this.parts.length > r.xml) {
      this.parts.splice(r.xml, this.parts.length - r.xml);
    }
    if (this.openTags.length > r.stack) {
      this.openTags.splice(r.stack, this.openTags.length - r.stack);
    }
    this.leaf = r.leaf;
    this.startTagOpen = r.startTagOpen;
  }

  /** @internal */
  get xml(): string {
    this.closeAll();
    return this.parts.join('');
  }
}

XmlStream.StdDocAttributes = {
  version: '1.0',
  encoding: 'UTF-8',
  standalone: 'yes',
};

declare namespace XmlStream {
  type AttributeValue = { toString(): string };
  type Text = { toString(): string };
  type Attributes = Record<string, AttributeValue | undefined>;
  interface RollbackPoint {
    xml: number;
    stack: number;
    leaf: boolean | undefined;
    startTagOpen: boolean | undefined;
  }
  /** @internal */
  let StdDocAttributes: { version: string; encoding: string; standalone: string };
}

export = XmlStream;
