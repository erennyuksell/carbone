var assert = require('assert');
var xml = require('../lib/extras/xml');
var drop = require('../lib/extras/drop');
var font = require('../lib/extras/font');

/**
 * dropInDocx, dropInXlsx and styleRunsInDocx work in one pass over the document. These are the
 * versions that handle the markers one by one, in their order, each on the document left by the
 * ones before: the behaviour the one-pass versions must keep. They are compared on documents built
 * from a seeded random generator, with markers in paragraphs, cells, nested tables, text boxes
 * nested in runs and outside any element.
 */
var MARKER = 'abc';

function dropOneByOne (documentXml) {
  var _regExp = new RegExp(':drop' + MARKER + '\\((\\w*)\\)');
  var _tags = { p : 'w:p', tr : 'w:tr', tbl : 'w:tbl' };
  for (var _match = _regExp.exec(documentXml); _match !== null; _match = _regExp.exec(documentXml)) {
    var _result = null;
    if (_match[1] === 'tc') {
      _result = drop._internal.dropColumn(documentXml, _match.index);
    }
    else if (Object.prototype.hasOwnProperty.call(_tags, _match[1]) === true) {
      var _element = xml.findEnclosing(documentXml, _match.index, _tags[_match[1]]);
      if (_element !== null) {
        _result = documentXml.slice(0, _element.start) + documentXml.slice(_element.end);
      }
    }
    if (_result === null) {
      _result = documentXml.slice(0, _match.index) + documentXml.slice(_match.index + _match[0].length);
    }
    documentXml = _result;
  }
  return documentXml;
}

function dropRowsOneByOne (sheetXml) {
  var _regExp = new RegExp(':drop' + MARKER + '\\((\\w*)\\)');
  for (var _match = _regExp.exec(sheetXml); _match !== null; _match = _regExp.exec(sheetXml)) {
    var _element = _match[1] === 'row' ? xml.findEnclosing(sheetXml, _match.index, 'row') : null;
    var _range = _element !== null ? _element : { start : _match.index, end : _match.index + _match[0].length };
    sheetXml = sheetXml.slice(0, _range.start) + sheetXml.slice(_range.end);
  }
  return sheetXml;
}

function styleOneByOne (documentXml) {
  var _source = ':(fontColor|fontSize|fontBold|fontFamily)' + MARKER + '\\(([^)]*)\\)';
  var _first = new RegExp(_source);
  for (var _match = _first.exec(documentXml); _match !== null; _match = _first.exec(documentXml)) {
    var _run = xml.findEnclosing(documentXml, _match.index, 'w:r');
    if (_run === null) {
      documentXml = documentXml.slice(0, _match.index) + documentXml.slice(_match.index + _match[0].length);
      continue;
    }
    var _styles = [];
    var _cleanRun = documentXml.slice(_run.start, _run.end).replace(new RegExp(_source, 'g'), function (whole, name, value) {
      _styles.push({ name : name, value : value });
      return '';
    });
    documentXml = documentXml.slice(0, _run.start) + font._internal.styleRun(_cleanRun, font._internal.runProperties(_styles)) + documentXml.slice(_run.end);
  }
  return documentXml;
}

var DROPS = ['p', 'tr', 'tbl', 'tc', 'img', '', 'row'];
var FONTS = ['fontColor' + MARKER + '(FF0000)', 'fontSize' + MARKER + '(14)', 'fontBold' + MARKER + '()', 'fontFamily' + MARKER + '(Arial)', 'fontColor' + MARKER + '(zz)'];

function generator (seed) {
  var _state = seed;
  var _density = 0;
  function random (n) {
    _state = (_state * 1103515245 + 12345) & 0x7fffffff;
    return _state % n;
  }
  function markers (kind) {
    var _text = '';
    var _count = random(_density) === 0 ? random(3) + 1 : 0;
    for (var i = 0; i < _count; i++) {
      _text += kind === 'drop' ? ':drop' + MARKER + '(' + DROPS[random(DROPS.length)] + ')' : ':' + FONTS[random(FONTS.length)];
    }
    return _text;
  }
  function run (kind, depth) {
    var _properties = ['<w:rPr><w:sz w:val="20"/><w:color w:val="000000"/></w:rPr>', '<w:rPr/>', ''][random(3)];
    var _run = '<w:r>' + _properties + '<w:t>t' + markers(kind) + 'x' + markers(kind) + '</w:t>';
    if (depth < 2 && random(6) === 0) {
      // a text box holds a paragraph or a table: a table in a run is inside a paragraph
      var _content = random(3) === 0 ? table(kind, depth + 1) + '<w:p/>' : paragraph(kind, depth + 1);
      _run += '<w:drawing><wps:txbx><w:txbxContent>' + _content + '</w:txbxContent></wps:txbx></w:drawing>';
    }
    return _run + '<w:t>y' + markers(kind) + '</w:t></w:r>';
  }
  function paragraph (kind, depth) {
    var _paragraph = '<w:p w:rsidR="1">' + (random(3) === 0 ? '<w:pPr/>' : '');
    for (var i = random(3) + 1; i > 0; i--) {
      _paragraph += run(kind, depth);
    }
    return _paragraph + markers(kind) + '</w:p>';
  }
  function table (kind, depth) {
    var _columns = random(3) + 2;
    var _table = '<w:tbl><w:tblPr/><w:tblGrid>';
    for (var c = 0; c < _columns; c++) {
      _table += '<w:gridCol w:w="' + (1000 + random(3000)) + '"/>';
    }
    _table += '</w:tblGrid>';
    for (var r = random(4) + 1; r > 0; r--) {
      _table += '<w:tr>';
      for (var _used = 0; _used < _columns;) {
        var _span = (random(4) === 0 && _used + 2 <= _columns) ? 2 : 1;
        _table += '<w:tc><w:tcPr>' + (_span > 1 ? '<w:gridSpan w:val="2"/>' : '') + '</w:tcPr>' + paragraph(kind, depth)
          + (depth < 1 && random(8) === 0 ? table(kind, depth + 1) + '<w:p/>' : '') + '</w:tc>';
        _used += _span;
      }
      _table += '</w:tr>';
    }
    // a marker between the rows has no row or cell around it: its paragraph is outside the table
    return _table + (random(5) === 0 ? '<w:t>' + markers(kind) + '</w:t>' : '') + '</w:tbl>';
  }
  return {
    random   : random,
    document : function (kind) {
      _density = [2, 4, 12, 40][random(4)];
      var _body = '';
      for (var i = random(6) + 1; i > 0; i--) {
        _body += random(3) === 0 ? table(kind, 0) : paragraph(kind, 0);
      }
      return '<w:document><w:body>' + markers(kind) + _body + markers(kind) + '<w:sectPr/></w:body></w:document>';
    },
    sheet : function () {
      _density = [2, 4, 12][random(3)];
      var _sheet = '<worksheet><sheetData>';
      for (var i = random(8); i > 0; i--) {
        _sheet += '<row r="' + i + '"><c><is><t>v' + markers('drop') + '</t></is></c>' + markers('drop') + '</row>';
      }
      return _sheet + markers('drop') + '</sheetData></worksheet>';
    }
  };
}

describe('extras in one pass', function () {
  var SEEDS = 3000;

  it('should apply edits given in any order as applying them one by one from the end', function () {
    for (var seed = 1; seed <= SEEDS; seed++) {
      var _random = generator(seed).random;
      var _text = 'abcdefghijklmnopqrstuvwxyz0123456789'.slice(0, _random(30) + 1);
      var _edits = [];
      for (var _position = 0; _position <= _text.length;) {
        var _length = _random(3);
        if (_position + _length > _text.length) {
          break;
        }
        if (_random(2) === 0) {
          _edits.push({ start : _position, end : _position + _length, text : ['', 'X', 'YZ'][_random(3)] });
        }
        _position += _length + (_length === 0 ? 1 : _random(2));
      }
      var _shuffled = _edits.slice().sort(function () {
        return _random(3) - 1;
      });
      var _expected = _text;
      _edits.slice().reverse().forEach(function (edit) {
        _expected = _expected.slice(0, edit.start) + edit.text + _expected.slice(edit.end);
      });
      assert.equal(xml.applyEdits(_text, _shuffled), _expected, 'seed ' + seed + ': ' + JSON.stringify(_edits));
    }
  });

  it('should remove the same elements as drop markers handled one by one', function () {
    for (var seed = 1; seed <= SEEDS; seed++) {
      var _document = generator(seed).document('drop');
      assert.equal(drop.dropInDocx(_document, MARKER), dropOneByOne(_document), 'seed ' + seed + ': ' + _document);
    }
  });

  it('should remove the same rows of a sheet as drop markers handled one by one', function () {
    for (var seed = 1; seed <= SEEDS; seed++) {
      var _sheet = generator(seed).sheet();
      assert.equal(drop.dropInXlsx(_sheet, MARKER), dropRowsOneByOne(_sheet), 'seed ' + seed + ': ' + _sheet);
    }
  });

  it('should style the same runs as font markers handled one by one', function () {
    for (var seed = 1; seed <= SEEDS; seed++) {
      var _document = generator(seed).document('font');
      assert.equal(font.styleRunsInDocx(_document, MARKER), styleOneByOne(_document), 'seed ' + seed + ': ' + _document);
    }
  });
});
