var xml = require('./xml');

// Order of the children of <w:rPr> in the OOXML schema (CT_RPr); Word rejects some other orders.
var RUN_PROPERTY_ORDER = [
  'w:rStyle', 'w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:caps', 'w:smallCaps', 'w:strike', 'w:dstrike',
  'w:outline', 'w:shadow', 'w:emboss', 'w:imprint', 'w:noProof', 'w:snapToGrid', 'w:vanish', 'w:webHidden',
  'w:color', 'w:spacing', 'w:w', 'w:kern', 'w:position', 'w:sz', 'w:szCs', 'w:highlight', 'w:u', 'w:effect',
  'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout',
  'w:specVanish', 'w:oMath'
];

function propertyRank (name) {
  if (name === 'w:rPrChange') {
    return RUN_PROPERTY_ORDER.length + 1;
  }
  var _rank = RUN_PROPERTY_ORDER.indexOf(name);
  return _rank === -1 ? RUN_PROPERTY_ORDER.length : _rank;
}

function parseColor (value) {
  var _color = String(value).trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(_color) === true) {
    return _color.toUpperCase();
  }
  return _color === 'auto' ? 'auto' : null;
}

function parseSize (value) {
  var _size = parseFloat(value);
  if (Number.isFinite(_size) === false || _size <= 0 || _size > 1638) {
    return null;
  }
  return Math.round(_size * 2);
}

function parseFamily (value) {
  var _family = String(value).trim();
  var _hasControlCharacter = _family.split('').some(function (character) {
    return character.charCodeAt(0) < 32;
  });
  if (_family.length === 0 || _family.length > 64 || /["<>&]/.test(_family) === true || _hasControlCharacter === true) {
    return null;
  }
  return _family;
}

/**
 * New <w:rPr> children for the styles of one run, keyed by the element names they replace.
 */
function runProperties (styles) {
  var _properties = {};
  styles.forEach(function (style) {
    if (style.name === 'fontColor') {
      var _color = parseColor(style.value);
      if (_color !== null) {
        _properties['w:color'] = '<w:color w:val="' + _color + '"/>';
      }
    }
    else if (style.name === 'fontSize') {
      var _size = parseSize(style.value);
      if (_size !== null) {
        _properties['w:sz'] = '<w:sz w:val="' + _size + '"/>';
        _properties['w:szCs'] = '<w:szCs w:val="' + _size + '"/>';
      }
    }
    else if (style.name === 'fontBold') {
      _properties['w:b'] = '<w:b/>';
      _properties['w:bCs'] = '<w:bCs/>';
    }
    else if (style.name === 'fontFamily') {
      var _family = parseFamily(style.value);
      if (_family !== null) {
        _properties['w:rFonts'] = '<w:rFonts w:ascii="' + _family + '" w:hAnsi="' + _family + '" w:eastAsia="' + _family + '" w:cs="' + _family + '"/>';
      }
    }
  });
  return _properties;
}

function styleRun (runXml, properties) {
  if (Object.keys(properties).length === 0) {
    return runXml;
  }
  var _children = xml.childElements(runXml, 0, runXml.length);
  var _rPr = _children.find(function (child) {
    return child.name === 'w:rPr';
  });
  var _existing = [];
  if (_rPr !== undefined && runXml.slice(_rPr.start, _rPr.end).endsWith('/>') === false) {
    _existing = xml.childElements(runXml, _rPr.start, _rPr.end).map(function (child) {
      return { name : child.name, text : runXml.slice(child.start, child.end) };
    });
  }
  var _merged = _existing.filter(function (child) {
    return properties[child.name] === undefined;
  });
  Object.keys(properties).forEach(function (name) {
    _merged.push({ name : name, text : properties[name] });
  });
  _merged = _merged.map(function (child, index) {
    return { child : child, index : index };
  }).sort(function (a, b) {
    return (propertyRank(a.child.name) - propertyRank(b.child.name)) || (a.index - b.index);
  }).map(function (item) {
    return item.child.text;
  });
  var _newRPr = '<w:rPr>' + _merged.join('') + '</w:rPr>';
  if (_rPr !== undefined) {
    return runXml.slice(0, _rPr.start) + _newRPr + runXml.slice(_rPr.end);
  }
  var _openingEnd = runXml.indexOf('>') + 1;
  return runXml.slice(0, _openingEnd) + _newRPr + runXml.slice(_openingEnd);
}

/**
 * Apply the styles written by the font formatters to the run that holds them and remove the markers.
 * One pass over the document, with the result of styling the runs one by one in the order of the
 * markers: a run takes the styles of every marker it contains, also those of a run nested in it
 * (a text box), and a marker inside a run already styled does nothing. Styling them one by one
 * searched and copied the whole document for every marker, so a loop of n rows cost n^2.
 */
function styleRunsInDocx (documentXml, marker) {
  var _markerSource = ':(fontColor|fontSize|fontBold|fontFamily)' + marker + '\\(([^)]*)\\)';
  var _regExp = new RegExp(_markerSource, 'g');
  var _markers = [];
  for (var _match = _regExp.exec(documentXml); _match !== null; _match = _regExp.exec(documentXml)) {
    _markers.push({ start : _match.index, end : _match.index + _match[0].length });
  }
  var _runs = xml.findEnclosingAll(documentXml, _markers.map(function (item) {
    return item.start;
  }), 'w:r');
  // edits in order and disjoint: the last one is the only one a later marker can be in
  var _edits = [];
  for (var i = 0; i < _markers.length; i++) {
    var _last = _edits[_edits.length - 1];
    if (_last !== undefined && _markers[i].start >= _last.start && _markers[i].start < _last.end) {
      continue;
    }
    var _run = _runs[i];
    if (_run === null) {
      _edits.push({ start : _markers[i].start, end : _markers[i].end, text : '' });
      continue;
    }
    // a run that contains runs styled before it is styled with their result
    var _inner = [];
    while (_edits.length > 0 && _edits[_edits.length - 1].start >= _run.start) {
      var _edit = _edits.pop();
      _inner.push({ start : _edit.start - _run.start, end : _edit.end - _run.start, text : _edit.text });
    }
    var _runXml = xml.applyEdits(documentXml.slice(_run.start, _run.end), _inner);
    var _styles = [];
    var _cleanRun = _runXml.replace(new RegExp(_markerSource, 'g'), function (whole, name, value) {
      _styles.push({ name : name, value : value });
      return '';
    });
    _edits.push({ start : _run.start, end : _run.end, text : styleRun(_cleanRun, runProperties(_styles)) });
  }
  return xml.applyEdits(documentXml, _edits);
}

/**
 * Option `fontOptions`: change the font family, size or weight written in every run of the document.
 */
function styleDocument (documentXml, fontOptions) {
  if (fontOptions === undefined || fontOptions === null) {
    return documentXml;
  }
  if (fontOptions.fontFamily !== undefined) {
    var _family = parseFamily(fontOptions.fontFamily);
    if (_family !== null) {
      documentXml = documentXml.replace(/<w:rFonts\s[^>]*>/g, function (element) {
        return element.replace(/(w:(?:ascii|hAnsi|eastAsia|cs)=")[^"]*(")/g, function (whole, before, after) {
          return before + _family + after;
        });
      });
    }
  }
  if (fontOptions.fontSize !== undefined) {
    var _size = parseSize(fontOptions.fontSize);
    if (_size !== null) {
      documentXml = documentXml.replace(/(<w:(?:sz|szCs) w:val=")[^"]*(")/g, '$1' + _size + '$2');
    }
  }
  if (fontOptions.fontBold !== undefined) {
    var _bold = (fontOptions.fontBold === true || fontOptions.fontBold === 'true') ? 'true' : 'false';
    documentXml = documentXml.replace(/(<w:(?:b|bCs) w:val=")[^"]*(")/g, '$1' + _bold + '$2');
  }
  return documentXml;
}

module.exports = {
  styleRunsInDocx,
  styleDocument,
  // for test/test.extras.onebyone.js
  _internal : { styleRun, runProperties }
};
