import _ = require('./under-dash');

import utils = require('./utils');

// constants
const OPEN_ANGLE = '<';
const CLOSE_ANGLE = '>';
const OPEN_ANGLE_SLASH = '</';
const CLOSE_SLASH_ANGLE = '/>';

function pushAttribute(xml, name, value) {
  xml.push(` ${name}="${utils.xmlEncode(value.toString())}"`);
}
function pushAttributes(xml, attributes) {
  if (attributes) {
    const tmp = [];
    _.each(attributes, (value, name) => {
      if (value !== undefined) {
        pushAttribute(tmp, name, value);
      }
    });
    xml.push(tmp.join(''));
  }
}

class XmlStream {
  constructor() {
    this.parts = [];
    this.openTags = [];
    this.rollbackPoints = [];
  }

  get currentTag() {
    return this.openTags.length ? this.openTags[this.openTags.length - 1] : undefined;
  }

  get cursor() {
    // handy way to track whether anything has been added
    return this.parts.length;
  }

  openXml(docAttributes) {
    const xml = this.parts;
    // <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    xml.push('<?xml');
    pushAttributes(xml, docAttributes);
    xml.push('?>\n');
  }

  openNode(name, attributes) {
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

  addAttribute(name, value) {
    if (!this.startTagOpen) {
      throw new Error('Cannot write attributes to node if it is not open');
    }
    if (value !== undefined) {
      pushAttribute(this.parts, name, value);
    }
  }

  addAttributes(attrs) {
    if (!this.startTagOpen) {
      throw new Error('Cannot write attributes to node if it is not open');
    }
    pushAttributes(this.parts, attrs);
  }

  writeText(text) {
    const xml = this.parts;
    if (this.startTagOpen) {
      xml.push(CLOSE_ANGLE);
      this.startTagOpen = false;
    }
    this.leaf = false;
    xml.push(utils.xmlEncode(text.toString()));
  }

  writeXml(xml) {
    if (this.startTagOpen) {
      this.parts.push(CLOSE_ANGLE);
      this.startTagOpen = false;
    }
    this.leaf = false;
    this.parts.push(xml);
  }

  closeNode() {
    const node = this.openTags.pop();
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

  leafNode(name, attributes, text) {
    this.openNode(name, attributes);
    if (text !== undefined) {
      // zeros need to be written
      this.writeText(text);
    }
    this.closeNode();
  }

  closeAll() {
    while (this.openTags.length) {
      this.closeNode();
    }
  }

  addRollback() {
    this.rollbackPoints.push({
      xml: this.parts.length,
      stack: this.openTags.length,
      leaf: this.leaf,
      startTagOpen: this.startTagOpen,
    });
    return this.cursor;
  }

  commit() {
    this.rollbackPoints.pop();
  }

  rollback() {
    const r = this.rollbackPoints.pop();
    if (this.parts.length > r.xml) {
      this.parts.splice(r.xml, this.parts.length - r.xml);
    }
    if (this.openTags.length > r.stack) {
      this.openTags.splice(r.stack, this.openTags.length - r.stack);
    }
    this.leaf = r.leaf;
    this.startTagOpen = r.startTagOpen;
  }

  get xml() {
    this.closeAll();
    return this.parts.join('');
  }
}

XmlStream.StdDocAttributes = {
  version: '1.0',
  encoding: 'UTF-8',
  standalone: 'yes',
};

export = XmlStream;
