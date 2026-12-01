/**
 * String helpers for the fork's extra formatters. They work on the XML text directly, without
 * parsing and serializing it again, so everything they do not touch stays byte for byte the same.
 */

function escapeRegExp (text) {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Regular expression matching opening, closing and self-closing tags of one element name.
 * The lookahead keeps `<w:p` from matching `<w:pPr>` or `<w:pStyle>`.
 */
function tagRegExp (tagName) {
  return new RegExp('<(/?)' + escapeRegExp(tagName) + '(?=[\\s/>])[^>]*>', 'g');
}

/**
 * Innermost element `tagName` that contains `position`.
 *
 * @return {Object|null} { start, end } where xml.slice(start, end) is the whole element
 */
function findEnclosing (xml, position, tagName) {
  var _regExp = tagRegExp(tagName);
  var _openPositions = [];
  var _target = -1;
  var _targetDepth = -1;
  var _match = _regExp.exec(xml);
  for (; _match !== null; _match = _regExp.exec(xml)) {
    if (_target === -1 && _match.index > position) {
      if (_openPositions.length === 0) {
        return null;
      }
      _target = _openPositions[_openPositions.length - 1];
      _targetDepth = _openPositions.length;
    }
    if (_match[1] === '/') {
      if (_target !== -1 && _openPositions.length === _targetDepth) {
        return { start : _target, end : _match.index + _match[0].length };
      }
      _openPositions.pop();
    }
    else if (_match[0].endsWith('/>') === false) {
      _openPositions.push(_match.index);
    }
  }
  return null;
}

/**
 * Outermost elements `tagName` between `from` and `to`. Elements nested in another element of
 * the same name are skipped: the rows of a nested table are not rows of the outer table.
 *
 * @return {Array} [{ start, end }]
 */
function outerElements (xml, tagName, from, to) {
  var _regExp = tagRegExp(tagName);
  var _elements = [];
  var _depth = 0;
  var _start = -1;
  _regExp.lastIndex = from;
  var _match = _regExp.exec(xml);
  for (; _match !== null && _match.index < to; _match = _regExp.exec(xml)) {
    var _end = _match.index + _match[0].length;
    if (_match[1] === '/') {
      _depth--;
      if (_depth === 0) {
        _elements.push({ start : _start, end : _end });
      }
    }
    else if (_match[0].endsWith('/>') === true) {
      if (_depth === 0) {
        _elements.push({ start : _match.index, end : _end });
      }
    }
    else {
      if (_depth === 0) {
        _start = _match.index;
      }
      _depth++;
    }
  }
  return _elements;
}

/**
 * Direct children of the element that starts at `start` and ends at `end`, whatever their name.
 *
 * @return {Array} [{ name, start, end }]
 */
function childElements (xml, start, end) {
  var _regExp = /<(\/?)([\w.:-]+)[^>]*>/g;
  var _children = [];
  var _depth = 0;
  var _childStart = -1;
  var _childName = '';
  _regExp.lastIndex = xml.indexOf('>', start) + 1;
  var _match = _regExp.exec(xml);
  for (; _match !== null && _match.index < end; _match = _regExp.exec(xml)) {
    var _tagEnd = _match.index + _match[0].length;
    if (_match[1] === '/') {
      _depth--;
      if (_depth === 0) {
        _children.push({ name : _childName, start : _childStart, end : _tagEnd });
      }
      else if (_depth < 0) {
        break;
      }
    }
    else if (_match[0].endsWith('/>') === true) {
      if (_depth === 0) {
        _children.push({ name : _match[2], start : _match.index, end : _tagEnd });
      }
    }
    else {
      if (_depth === 0) {
        _childStart = _match.index;
        _childName = _match[2];
      }
      _depth++;
    }
  }
  return _children;
}

/**
 * Innermost element `tagName` that contains each position, as findEnclosing gives it, in one scan
 * of the document instead of one scan per position.
 *
 * @param {Array} positions increasing positions in xml
 * @return {Array} one { start, end } or null per position
 */
function findEnclosingAll (xml, positions, tagName) {
  var _regExp = tagRegExp(tagName);
  var _results = positions.map(function () {
    return null;
  });
  var _openPositions = [];
  var _waitingByDepth = {};
  var _next = 0;
  var _match = _regExp.exec(xml);
  for (; _match !== null; _match = _regExp.exec(xml)) {
    for (; _next < positions.length && _match.index > positions[_next]; _next++) {
      var _depth = _openPositions.length;
      if (_depth > 0) {
        (_waitingByDepth[_depth] = _waitingByDepth[_depth] || []).push(_next);
      }
    }
    if (_match[1] === '/') {
      var _waiting = _waitingByDepth[_openPositions.length];
      if (_waiting !== undefined) {
        for (var i = 0; i < _waiting.length; i++) {
          _results[_waiting[i]] = { start : _openPositions[_openPositions.length - 1], end : _match.index + _match[0].length };
        }
        delete _waitingByDepth[_openPositions.length];
      }
      _openPositions.pop();
    }
    else if (_match[0].endsWith('/>') === false) {
      _openPositions.push(_match.index);
    }
  }
  return _results;
}

/**
 * Apply edits { start, end, text } to xml. Edits must not overlap. The result is assembled once:
 * slicing the whole document for every edit made a table of n rows cost n times its length.
 */
function applyEdits (xml, edits) {
  var _sorted = edits.slice().sort(function (a, b) {
    return a.start - b.start;
  });
  var _parts = [];
  var _position = 0;
  for (var i = 0; i < _sorted.length; i++) {
    _parts.push(xml.slice(_position, _sorted[i].start), _sorted[i].text);
    _position = _sorted[i].end;
  }
  _parts.push(xml.slice(_position));
  return _parts.join('');
}

function findFile (report, name) {
  for (var i = 0; i < report.files.length; i++) {
    if (report.files[i].name === name) {
      return report.files[i];
    }
  }
  return null;
}

/**
 * Pictures added to a Word package during one pass over the document. The image relationships and
 * the `<Default Extension>` entries are collected here and written to word/_rels/document.xml.rels
 * and [Content_Types].xml once, by `write`. Searching the relationships for a free id and rewriting
 * them for every picture made a document with n pictures cost n^3: 2,000 pictures took a minute.
 *
 * The result is the same as adding the pictures one by one: ids are the smallest `rIdCarboneImgN`
 * not used yet, and the new entries are written in the order they were added.
 */
function createWordMedia (report) {
  var _relationships = findFile(report, 'word/_rels/document.xml.rels');
  var _contentTypes = findFile(report, '[Content_Types].xml');
  var _usedIds = {};
  var _nextIndex = 1;
  var _newRelationships = [];
  var _declaredExtensions = {};
  var _newContentTypes = [];
  if (_relationships !== null) {
    var _idRegExp = /Id="rIdCarboneImg(\d+)"/g;
    var _relationshipsXml = _relationships.data.toString();
    for (var _match = _idRegExp.exec(_relationshipsXml); _match !== null; _match = _idRegExp.exec(_relationshipsXml)) {
      _usedIds[_match[1]] = true;
    }
  }

  /**
   * Declare the extension in [Content_Types].xml unless it is already declared: Word refuses a
   * package that declares the same extension twice.
   */
  function ensureContentType (extension, contentType) {
    if (_contentTypes === null || _declaredExtensions[extension] === true) {
      return;
    }
    _declaredExtensions[extension] = true;
    if (new RegExp('<Default [^>]*Extension="' + escapeRegExp(extension) + '"', 'i').test(_contentTypes.data.toString()) === true) {
      return;
    }
    _newContentTypes.push('<Default Extension="' + extension + '" ContentType="' + contentType + '"/>');
  }

  /**
   * Add an image relationship and return its id, or null when the package has no relationships.
   */
  function addImageRelationship (target) {
    if (_relationships === null) {
      return null;
    }
    while (_usedIds[String(_nextIndex)] === true) {
      _nextIndex++;
    }
    var _id = 'rIdCarboneImg' + _nextIndex;
    _usedIds[String(_nextIndex)] = true;
    _newRelationships.push('<Relationship Id="' + _id + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="' + target + '"/>');
    return _id;
  }

  function write () {
    if (_newContentTypes.length > 0) {
      _contentTypes.data = _contentTypes.data.toString().replace('</Types>', _newContentTypes.join('') + '</Types>');
      _newContentTypes = [];
    }
    if (_newRelationships.length > 0) {
      _relationships.data = _relationships.data.toString().replace('</Relationships>', _newRelationships.join('') + '</Relationships>');
      _newRelationships = [];
    }
  }

  return {
    ensureContentType,
    addImageRelationship,
    write
  };
}

module.exports = {
  escapeRegExp,
  findEnclosing,
  findEnclosingAll,
  outerElements,
  childElements,
  applyEdits,
  findFile,
  createWordMedia
};
