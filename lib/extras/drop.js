var xml = require('./xml');

var DOCX_TAGS = {
  p   : 'w:p',
  tr  : 'w:tr',
  tbl : 'w:tbl'
};

function markerRegExp (marker, flags) {
  return new RegExp(':drop' + marker + '\\((\\w*)\\)', flags);
}

/**
 * Element ranges of `tag` around the markers that need one, stored as `property` on each marker,
 * with one scan of the document per tag.
 */
function attachEnclosing (documentXml, markers, tagOf, property) {
  var _byTag = {};
  markers.forEach(function (item, index) {
    var _tag = tagOf(item.name);
    if (_tag !== undefined) {
      (_byTag[_tag] = _byTag[_tag] || []).push(index);
    }
  });
  Object.keys(_byTag).forEach(function (tag) {
    var _indexes = _byTag[tag];
    var _elements = xml.findEnclosingAll(documentXml, _indexes.map(function (index) {
      return markers[index].start;
    }), tag);
    _indexes.forEach(function (index, i) {
      markers[index][property] = _elements[i];
    });
  });
}

/**
 * Remove the elements marked by `drop` in one pass over the document. The result is the same as
 * removing them one by one in the order of the markers: a marker inside an element already
 * removed does nothing, and an element that contains elements already removed is removed whole.
 * Removing them one by one searched and copied the whole document for every marker, so a loop of
 * n rows cost n^2.
 *
 * `tagOf(name)` is the element a marker removes, or undefined to remove only the marker.
 * A marker for which `isColumn(name)` is true removes a column of its table, on the table left by
 * the markers before it. The rest of that table's markers are then handled on the new table, by
 * dropInDocx on the table alone: a column only changes its own table, so each table costs its
 * length times the columns removed from it. When one of those markers removes an element outside the table (the row of an outer
 * table, say), the table alone is not enough: the pass stops before the column marker and returns
 * its position, and the caller handles it on the whole document.
 *
 * @return {Object} { xml, stopped } where stopped is the position of that marker or -1
 */
function dropMarked (documentXml, marker, tagOf, isColumn) {
  var _regExp = markerRegExp(marker, 'g');
  var _markers = [];
  for (var _match = _regExp.exec(documentXml); _match !== null; _match = _regExp.exec(documentXml)) {
    _markers.push({ start : _match.index, end : _match.index + _match[0].length, name : _match[1] });
  }
  attachEnclosing(documentXml, _markers, tagOf, 'element');
  attachEnclosing(documentXml, _markers, function (name) {
    return isColumn(name) === true ? 'w:tbl' : undefined;
  }, 'table');
  // edits in order and disjoint: the last one is the only one a later marker can be in
  var _edits = [];
  var _stopped = -1;
  var _popInside = function (start) {
    var _inside = [];
    while (_edits.length > 0 && _edits[_edits.length - 1].start >= start) {
      _inside.push(_edits.pop());
    }
    return _inside;
  };
  for (var i = 0; i < _markers.length; i++) {
    var _item = _markers[i];
    var _last = _edits[_edits.length - 1];
    if (_last !== undefined && _item.start >= _last.start && _item.start < _last.end) {
      continue;
    }
    if (isColumn(_item.name) === true && _item.table !== undefined && _item.table !== null) {
      var _table = _item.table;
      var _next = i;
      var _local = true;
      for (; _next < _markers.length && _markers[_next].start < _table.end; _next++) {
        var _element = _markers[_next].element;
        if (_element !== undefined && _element !== null && (_element.start < _table.start || _element.end > _table.end)) {
          _local = false;
        }
      }
      if (_local === false) {
        _stopped = _item.start;
        break;
      }
      var _inner = _popInside(_table.start).map(function (edit) {
        return { start : edit.start - _table.start, end : edit.end - _table.start, text : edit.text };
      });
      var _tableXml = xml.applyEdits(documentXml.slice(_table.start, _table.end), _inner);
      // the edits inside the table all end before the marker: they shift it by their change in length
      var _position = _inner.reduce(function (position, edit) {
        return position + edit.text.length - (edit.end - edit.start);
      }, _item.start - _table.start);
      var _columnXml = dropColumn(_tableXml, _position);
      if (_columnXml === null) {
        _columnXml = _tableXml.slice(0, _position) + _tableXml.slice(_position + _item.end - _item.start);
      }
      _edits.push({ start : _table.start, end : _table.end, text : dropInDocx(_columnXml, marker) });
      i = _next - 1;
      continue;
    }
    // a column marker outside any table removes only itself, as dropColumn finds no column
    var _range = (_item.element !== undefined && _item.element !== null) ? _item.element : _item;
    _popInside(_range.start);
    _edits.push({ start : _range.start, end : _range.end, text : '' });
  }
  var _xml = xml.applyEdits(documentXml, _edits);
  if (_stopped !== -1) {
    _stopped += _edits.reduce(function (shift, edit) {
      return edit.end <= _stopped ? shift + edit.text.length - (edit.end - edit.start) : shift;
    }, 0);
  }
  return { xml : _xml, stopped : _stopped };
}

/**
 * Remove every element marked by the `drop` formatter in a Word document.
 * Paragraphs, rows and tables are removed in one pass and columns table by table (dropMarked).
 * When a column cannot be handled on its table alone, it is removed on the whole document and
 * the pass starts again.
 */
function dropInDocx (documentXml, marker) {
  var _tagOf = function (name) {
    return Object.prototype.hasOwnProperty.call(DOCX_TAGS, name) === true ? DOCX_TAGS[name] : undefined;
  };
  var _isColumn = function (name) {
    return name === 'tc';
  };
  for (;;) {
    var _pass = dropMarked(documentXml, marker, _tagOf, _isColumn);
    documentXml = _pass.xml;
    if (_pass.stopped === -1) {
      return documentXml;
    }
    var _markerRegExp = markerRegExp(marker, 'y');
    _markerRegExp.lastIndex = _pass.stopped;
    var _marker = _markerRegExp.exec(documentXml);
    var _result = dropColumn(documentXml, _pass.stopped);
    if (_result === null) {
      _result = documentXml.slice(0, _pass.stopped) + documentXml.slice(_pass.stopped + _marker[0].length);
    }
    documentXml = _result;
  }
}

/**
 * The <w:gridSpan> of a cell, read in its <w:tcPr>: { value, start, end } where cellXml.slice(start,
 * end) is the opening of that element up to the value, or null when the cell spans one column.
 * The span is written back at the same place: rewriting it by searching its text missed a value
 * written `"02"`, and the column was then removed again and again without end.
 */
function gridSpanOf (cellXml) {
  var _properties = /^<w:tc(?:\s[^>]*)?>\s*<w:tcPr>([\s\S]*?)<\/w:tcPr>/.exec(cellXml);
  if (_properties === null) {
    return null;
  }
  var _span = /<w:gridSpan w:val="(\d+)"/.exec(_properties[1]);
  if (_span === null) {
    return null;
  }
  var _propertiesStart = _properties[0].length - '</w:tcPr>'.length - _properties[1].length;
  return { value : parseInt(_span[1], 10), start : _propertiesStart + _span.index, end : _propertiesStart + _span.index + _span[0].length };
}

function gridSpan (documentXml, tcElement) {
  var _span = gridSpanOf(documentXml.slice(tcElement.start, tcElement.end));
  return _span !== null ? _span.value : 1;
}

function contains (outer, inner) {
  return outer.start <= inner.start && inner.end <= outer.end;
}

/**
 * Remove the table column that holds the marker from every row of its table, then share the
 * width of the removed column between the remaining ones. A cell spanning the removed column
 * loses one span instead of being removed.
 */
function dropColumn (documentXml, position) {
  var _cell = xml.findEnclosing(documentXml, position, 'w:tc');
  var _row = xml.findEnclosing(documentXml, position, 'w:tr');
  var _table = xml.findEnclosing(documentXml, position, 'w:tbl');
  // a marker between the rows of a table nested in a cell has the cell and row of the outer table
  if (_cell === null || _row === null || _table === null || contains(_table, _row) === false || contains(_row, _cell) === false) {
    return null;
  }
  var _column = 0;
  var _cells = xml.outerElements(documentXml, 'w:tc', _row.start, _row.end);
  for (var c = 0; c < _cells.length && _cells[c].start !== _cell.start; c++) {
    _column += gridSpan(documentXml, _cells[c]);
  }
  var _edits = [];
  var _rows = xml.outerElements(documentXml, 'w:tr', _table.start, _table.end);
  _rows.forEach(function (row) {
    var _firstColumn = 0;
    var _rowCells = xml.outerElements(documentXml, 'w:tc', row.start, row.end);
    for (var i = 0; i < _rowCells.length; i++) {
      var _span = gridSpan(documentXml, _rowCells[i]);
      if (_column >= _firstColumn && _column < _firstColumn + _span) {
        if (_span > 1) {
          var _cellXml = documentXml.slice(_rowCells[i].start, _rowCells[i].end);
          var _spanText = gridSpanOf(_cellXml);
          _edits.push({
            start : _rowCells[i].start,
            end   : _rowCells[i].end,
            text  : _cellXml.slice(0, _spanText.start) + '<w:gridSpan w:val="' + (_span - 1) + '"' + _cellXml.slice(_spanText.end)
          });
        }
        else {
          _edits.push({ start : _rowCells[i].start, end : _rowCells[i].end, text : '' });
        }
        break;
      }
      _firstColumn += _span;
    }
  });
  // every pass must change the marker's own cell, or the caller would find the marker again forever
  // (a cell that spans no column)
  var _markerCellChanged = _edits.some(function (edit) {
    return edit.start === _cell.start;
  });
  if (_markerCellChanged === false) {
    return null;
  }
  var _grid = xml.outerElements(documentXml, 'w:tblGrid', _table.start, _table.end)[0];
  if (_grid !== undefined) {
    _edits.push({ start : _grid.start, end : _grid.end, text : resizeGrid(documentXml.slice(_grid.start, _grid.end), _column) });
  }
  return xml.applyEdits(documentXml, _edits);
}

function resizeGrid (gridXml, removedColumn) {
  var _columns = xml.outerElements(gridXml, 'w:gridCol', 0, gridXml.length);
  if (removedColumn >= _columns.length) {
    return gridXml;
  }
  var _widthRegExp = /w:w="(\d+)"/;
  var _widths = _columns.map(function (column) {
    var _width = _widthRegExp.exec(gridXml.slice(column.start, column.end));
    return _width ? parseInt(_width[1], 10) : 0;
  });
  var _total = _widths.reduce(function (sum, width) {
    return sum + width;
  }, 0);
  var _remaining = _total - _widths[removedColumn];
  var _edits = [{ start : _columns[removedColumn].start, end : _columns[removedColumn].end, text : '' }];
  if (_remaining > 0) {
    _columns.forEach(function (column, index) {
      if (index === removedColumn) {
        return;
      }
      var _width = Math.floor(_widths[index] * _total / _remaining);
      _edits.push({
        start : column.start,
        end   : column.end,
        text  : gridXml.slice(column.start, column.end).replace(_widthRegExp, 'w:w="' + _width + '"')
      });
    });
  }
  return xml.applyEdits(gridXml, _edits);
}

/**
 * Remove every row marked by `drop(row)` in a worksheet.
 */
function dropInXlsx (sheetXml, marker) {
  return dropMarked(sheetXml, marker, function (name) {
    return name === 'row' ? 'row' : undefined;
  }, function () {
    return false;
  }).xml;
}

module.exports = {
  dropInDocx,
  dropInXlsx,
  // for test/test.extras.onebyone.js
  _internal : { dropColumn }
};
