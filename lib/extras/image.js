var crypto = require('crypto');
var sizeOf = require('image-size').imageSize;
var xml = require('./xml');

var DATA_URI = /^data:(image\/[\w.+-]+);base64,([A-Za-z0-9+/=\s]+)$/;
// A picture given by the render option `pictures`: the data holds `picture:<name>`, the option the bytes
var PICTURE_REFERENCE = /^picture:([A-Za-z0-9_-]{1,128})$/;
var PICTURE_NAME = /^[A-Za-z0-9_-]{1,128}$/;
// Spaces around the name are allowed, as a data URI allowed them: a template may leave one after the field
var DOCX_ALT_PICTURE = /\s(?:descr|title)="\s*picture:([^"]*)"/;
var ODT_ALT_PICTURE = /<svg:title>\s*picture:([^<]*)<\/svg:title>/;
var MAX_DOWNLOAD_BYTES = 20 * 1024 * 1024;
var DOWNLOAD_TIMEOUT_MS = 10000;
var EMU_PER_POINT = 12700;
var EMU_PER_PIXEL = 9525;

var EXTENSION_BY_CONTENT_TYPE = {
  'image/png'     : 'png',
  'image/gif'     : 'gif',
  'image/bmp'     : 'bmp',
  'image/webp'    : 'webp',
  'image/svg+xml' : 'svg',
  'image/tiff'    : 'tiff'
};

var CONTENT_TYPE_BY_DETECTED_TYPE = {
  png  : 'image/png',
  jpg  : 'image/jpeg',
  gif  : 'image/gif',
  bmp  : 'image/bmp',
  webp : 'image/webp',
  svg  : 'image/svg+xml',
  tiff : 'image/tiff'
};

function extensionOf (contentType) {
  return EXTENSION_BY_CONTENT_TYPE[contentType.toLowerCase()] || 'jpg';
}

function hash (text) {
  return crypto.createHash('sha256').update(text).digest('hex');
}

/**
 * The bytes the render option `pictures` gives for a name, as a Buffer over the same memory, or undefined.
 * A Uint8Array is accepted too: a Buffer sent to another process arrives as one.
 */
function givenPicture (pictures, name) {
  if (pictures === null || typeof pictures !== 'object' || Object.prototype.hasOwnProperty.call(pictures, name) === false) {
    return undefined;
  }
  var _bytes = pictures[name];
  if (Buffer.isBuffer(_bytes) === true) {
    return _bytes;
  }
  if (_bytes instanceof Uint8Array) {
    return Buffer.from(_bytes.buffer, _bytes.byteOffset, _bytes.byteLength);
  }
  return undefined;
}

/**
 * A picture given by name: its bytes and content type read from the bytes, or the error to return when the option
 * has no picture under that name or the bytes are not a picture. Naming a picture that is not given is a mistake of
 * the caller, so the render fails instead of printing the template's placeholder.
 */
function namedPicture (pictures, name) {
  var _data = givenPicture(pictures, name);
  if (_data === undefined) {
    return { error : new Error('The picture "' + name + '" is not given in the option pictures') };
  }
  var _contentType;
  try {
    _contentType = CONTENT_TYPE_BY_DETECTED_TYPE[sizeOf(_data).type];
  }
  catch (e) {
    _contentType = undefined;
  }
  if (_contentType === undefined) {
    return { error : new Error('The picture "' + name + '" is not a picture this fork can embed') };
  }
  return { data : _data, contentType : _contentType };
}

/**
 * Add a picture to word/media once per file and return its relationship id.
 * `pictures` maps the media paths already added during this render to their relationship ids:
 * the alternative text and `imageSize` passes share it, so a picture used by both is one file
 * with one relationship. `media` (xml.createWordMedia) collects the relationships and content
 * types until the pass writes them.
 */
function addPicture (report, media, pictures, key, data, contentType) {
  var _extension = extensionOf(contentType);
  var _target = 'media/carbone-' + key.slice(0, 32) + '.' + _extension;
  if (Object.prototype.hasOwnProperty.call(pictures, _target) === true) {
    return pictures[_target];
  }
  report.files.push({ name : 'word/' + _target, isMarked : false, data : data, parent : '' });
  media.ensureContentType(_extension, contentType);
  pictures[_target] = media.addImageRelationship(_target);
  return pictures[_target];
}

/**
 * The first drawing id no drawing of the document uses. A loop instead of Math.max.apply, whose
 * arguments are limited by the call stack (a RangeError past about 120,000 drawings).
 */
function nextDrawingId (documentXml) {
  var _regExp = /<wp:docPr id="(\d+)"/g;
  var _max = 0;
  for (var _match = _regExp.exec(documentXml); _match !== null; _match = _regExp.exec(documentXml)) {
    _max = Math.max(_max, parseInt(_match[1], 10));
  }
  return _max + 1;
}

/**
 * Called by the `imageSize` formatter: remember the picture and return its key, or null when the
 * value is not a picture. URLs are accepted only with the render option `imageUrls`.
 */
function register (context, value) {
  var _state = context !== undefined && context !== null ? context.extras : undefined;
  if (_state === undefined || value === null || value === undefined) {
    return null;
  }
  var _text = String(value).trim();
  var _reference = PICTURE_REFERENCE.exec(_text);
  var _key;
  if (_reference !== null) {
    _key = hash(_text);
    if (_state.images[_key] === undefined) {
      var _given = givenPicture(context.pictures, _reference[1]);
      _state.images[_key] = _given !== undefined ? { data : _given } : { missing : _reference[1] };
    }
    return _key;
  }
  var _dataUri = DATA_URI.exec(_text);
  if (_dataUri !== null) {
    _key = hash(_dataUri[2]);
    if (_state.images[_key] === undefined) {
      _state.images[_key] = { data : Buffer.from(_dataUri[2], 'base64') };
    }
    return _key;
  }
  if (context.imageUrls === true && /^https?:\/\/\S+$/i.test(_text) === true) {
    _key = hash(_text);
    if (_state.images[_key] === undefined) {
      _state.images[_key] = { url : _text };
    }
    return _key;
  }
  return null;
}

function download (image) {
  if (typeof fetch !== 'function') {
    return Promise.reject(new Error('imageUrls needs a Node.js version with fetch (18 or newer)'));
  }
  return fetch(image.url, { signal : AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS) }).then(function (response) {
    if (response.ok === false) {
      throw new Error('Cannot download picture ' + image.url + ': HTTP ' + response.status);
    }
    var _length = parseInt(response.headers.get('content-length'), 10);
    if (_length > MAX_DOWNLOAD_BYTES) {
      throw new Error('Picture ' + image.url + ' is larger than ' + MAX_DOWNLOAD_BYTES + ' bytes');
    }
    return response.arrayBuffer();
  }).then(function (arrayBuffer) {
    if (arrayBuffer.byteLength > MAX_DOWNLOAD_BYTES) {
      throw new Error('Picture ' + image.url + ' is larger than ' + MAX_DOWNLOAD_BYTES + ' bytes');
    }
    image.data = Buffer.from(arrayBuffer);
  }, function (err) {
    if (err instanceof Error && err.message.startsWith('Cannot download') === false && err.message.startsWith('Picture ') === false) {
      throw new Error('Cannot download picture ' + image.url + ': ' + err.message);
    }
    throw err;
  });
}

/**
 * Size of the picture in EMU. `size` comes from the formatter: '' keeps the size of the picture,
 * 'width' keeps its proportions, 'width*height' sets both. Width and height are in points.
 */
function extent (dimensions, size) {
  var _parts = size.split('*');
  var _width = parseFloat(_parts[0]);
  var _height = parseFloat(_parts[1]);
  if (Number.isFinite(_width) === true && _width > 0) {
    if (Number.isFinite(_height) === false || _height <= 0) {
      _height = _width * dimensions.height / dimensions.width;
    }
    return { cx : Math.round(_width * EMU_PER_POINT), cy : Math.round(_height * EMU_PER_POINT) };
  }
  return { cx : dimensions.width * EMU_PER_PIXEL, cy : dimensions.height * EMU_PER_PIXEL };
}

function drawingXml (relationshipId, size, id) {
  return '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
    + '<wp:extent cx="' + size.cx + '" cy="' + size.cy + '"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
    + '<wp:docPr id="' + id + '" name="Picture ' + id + '"/>'
    + '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>'
    + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    + '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    + '<pic:nvPicPr><pic:cNvPr id="' + id + '" name="Picture ' + id + '"/><pic:cNvPicPr/></pic:nvPicPr>'
    + '<pic:blipFill><a:blip r:embed="' + relationshipId + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
    + '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + size.cx + '" cy="' + size.cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
    + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';
}

/**
 * Replace the markers of the `imageSize` formatter with pictures. The marker is inside a <w:t>,
 * so the picture is placed between two texts of the same run.
 */
function insertInDocx (report, state, callback) {
  var _document = xml.findFile(report, 'word/document.xml');
  if (_document === null) {
    return callback(null);
  }
  var _missing = Object.keys(state.images).filter(function (key) {
    return state.images[key].missing !== undefined;
  });
  if (_missing.length > 0) {
    return callback(new Error('The picture "' + state.images[_missing[0]].missing + '" is not given in the option pictures'));
  }
  var _downloads = Object.keys(state.images).filter(function (key) {
    return state.images[key].url !== undefined;
  }).map(function (key) {
    return download(state.images[key]);
  });
  Promise.all(_downloads).then(function () {
    var _documentXml = _document.data.toString();
    var _nextId = nextDrawingId(_documentXml);
    var _media = xml.createWordMedia(report);
    var _pictures = state.pictures !== undefined ? state.pictures : {};
    var _markerRegExp = new RegExp(':imageSize' + state.marker + '\\(([0-9a-f]+),([^)]*)\\)', 'g');
    _document.data = _documentXml.replace(_markerRegExp, function (whole, key, size) {
      var _image = state.images[key];
      if (_image === undefined || _image.data === undefined) {
        return '';
      }
      var _dimensions;
      try {
        _dimensions = sizeOf(_image.data);
      }
      catch (e) {
        return '';
      }
      var _contentType = CONTENT_TYPE_BY_DETECTED_TYPE[_dimensions.type];
      if (_contentType === undefined || !_dimensions.width || !_dimensions.height) {
        return '';
      }
      var _relationshipId = addPicture(report, _media, _pictures, key, _image.data, _contentType);
      if (_relationshipId === null) {
        return '';
      }
      return '</w:t>' + drawingXml(_relationshipId, extent(_dimensions, size), _nextId++) + '<w:t xml:space="preserve">';
    });
    _media.write();
  }).then(function () {
    callback(null);
  }, function (err) {
    callback(err);
  });
}

/**
 * Size a picture of the template to the picture that replaces it. The template's box is the upper
 * limit: the picture keeps its own proportions and takes the largest size that fits in the box, so
 * it is never stretched or cropped (a portrait photo in a landscape box gets the box's height and a
 * narrower width). A picture whose size cannot be read keeps the box.
 */
function fitInBox (drawing, data) {
  var _box = /<wp:extent cx="(\d+)" cy="(\d+)"\/>/.exec(drawing);
  if (_box === null) {
    return drawing;
  }
  var _dimensions;
  try {
    _dimensions = sizeOf(data);
  }
  catch (e) {
    return drawing;
  }
  if (!_dimensions.width || !_dimensions.height) {
    return drawing;
  }
  var _boxWidth = parseInt(_box[1], 10);
  var _boxHeight = parseInt(_box[2], 10);
  var _scale = Math.min(_boxWidth / _dimensions.width, _boxHeight / _dimensions.height);
  var _cx = Math.min(_boxWidth, Math.round(_dimensions.width * _scale));
  var _cy = Math.min(_boxHeight, Math.round(_dimensions.height * _scale));
  return drawing
    .replace(/<wp:extent cx="\d+" cy="\d+"\/>/, '<wp:extent cx="' + _cx + '" cy="' + _cy + '"/>')
    .replace(/<a:ext cx="\d+" cy="\d+"\/>/, '<a:ext cx="' + _cx + '" cy="' + _cy + '"/>');
}

/**
 * The picture an alternative text holds: a data URI, or `picture:<name>` with the bytes in the render option
 * `pictures`. `{ key, data, contentType }`, `{ error }`, or null when the text is neither. Spaces around the name are
 * allowed, as a data URI allowed them; a text that only starts with "picture:" ("picture: logo") is not a name and is
 * left as it is.
 */
function altTextPicture (text, dataUriRegExp, referenceRegExp, pictures) {
  var _reference = referenceRegExp.exec(text);
  var _name = _reference !== null ? _reference[1].trim() : '';
  if (PICTURE_NAME.test(_name) === true) {
    var _named = namedPicture(pictures, _name);
    if (_named.error !== undefined) {
      return _named;
    }
    return { key : hash('picture:' + _name), data : _named.data, contentType : _named.contentType };
  }
  var _dataUri = dataUriRegExp.exec(text);
  if (_dataUri === null) {
    return null;
  }
  return { key : hash(_dataUri[2]), data : Buffer.from(_dataUri[2], 'base64'), contentType : _dataUri[1] };
}

/**
 * Pictures given in the alternative text (title or description) of a picture of the template: `descr="{d.photo}"`,
 * a data URI or `picture:<name>`. Each different picture gets its own relationship, so a picture repeated in a loop
 * shows the picture of each row. The picture's box in the template is the upper limit of its size (`fitInBox`).
 * Returns the error of a named picture that is not given, or null.
 */
function replaceAltTextPicturesInDocx (report, state, pictures) {
  var _document = xml.findFile(report, 'word/document.xml');
  if (_document === null) {
    return null;
  }
  var _documentXml = _document.data.toString();
  if (_documentXml.indexOf('data:image/') === -1 && _documentXml.indexOf('picture:') === -1) {
    return null;
  }
  var _media = xml.createWordMedia(report);
  var _pictures = (state !== undefined && state.pictures !== undefined) ? state.pictures : {};
  var _error = null;
  // A loop copies the template's picture with its docPr id, and Word rejects a document whose
  // drawings share an id, so every repetition after the first gets an id no drawing uses yet.
  var _usedIds = {};
  var _nextId = nextDrawingId(_documentXml);
  var _replaced = _documentXml.replace(/<w:drawing>[\s\S]*?<\/w:drawing>/g, function (drawing) {
    if (_error !== null || /r:embed="[^"]*"/.test(drawing) === false) {
      return drawing;
    }
    var _picture = altTextPicture(drawing, /\s(?:descr|title)="data:(image\/[\w.+-]+);base64,([^"]+)"/, DOCX_ALT_PICTURE, pictures);
    if (_picture === null) {
      return drawing;
    }
    if (_picture.error !== undefined) {
      _error = _picture.error;
      return drawing;
    }
    var _data = _picture.data;
    var _relationshipId = addPicture(report, _media, _pictures, _picture.key, _data, _picture.contentType);
    if (_relationshipId === null) {
      return drawing;
    }
    return fitInBox(drawing, _data)
      .replace(/<wp:docPr id="(\d+)"/, function (whole, id) {
        if (_usedIds[id] === undefined) {
          _usedIds[id] = true;
          return whole;
        }
        return '<wp:docPr id="' + (_nextId++) + '"';
      })
      .replace(/r:embed="[^"]*"/, 'r:embed="' + _relationshipId + '"')
      .replace(/\s(descr|title)="(?:data:image\/|\s*picture:)[^"]*"/g, ' $1=""');
  });
  if (_error !== null) {
    return _error;
  }
  _document.data = _replaced;
  _media.write();
  return null;
}

/**
 * Same as replaceAltTextPicturesInDocx for an OpenDocument text: the picture is in <svg:title>.
 * The manifest entries are written once at the end, not by copying the manifest for every picture.
 */
function replaceAltTextPicturesInOdt (report, pictures) {
  var _content = xml.findFile(report, 'content.xml');
  if (_content === null) {
    return null;
  }
  var _contentXml = _content.data.toString();
  if (_contentXml.indexOf('data:image/') === -1 && _contentXml.indexOf('picture:') === -1) {
    return null;
  }
  var _manifest = xml.findFile(report, 'META-INF/manifest.xml');
  var _added = {};
  var _manifestEntries = [];
  var _error = null;
  var _replaced = _contentXml.replace(/<draw:frame [\s\S]*?<\/draw:frame>/g, function (frame) {
    if (_error !== null) {
      return frame;
    }
    var _picture = altTextPicture(frame, /<svg:title>data:(image\/[\w.+-]+);base64,([^<]+)<\/svg:title>/, ODT_ALT_PICTURE, pictures);
    if (_picture === null) {
      return frame;
    }
    if (_picture.error !== undefined) {
      _error = _picture.error;
      return frame;
    }
    var _path = 'Pictures/carbone-' + _picture.key.slice(0, 32) + '.' + extensionOf(_picture.contentType);
    if (_added[_path] === undefined) {
      _added[_path] = true;
      report.files.push({ name : _path, isMarked : false, data : _picture.data, parent : '' });
      _manifestEntries.push('<manifest:file-entry manifest:full-path="' + _path + '" manifest:media-type="' + _picture.contentType + '"/>');
    }
    return frame
      .replace(/<svg:title>[\s\S]*?<\/svg:title>/, '<svg:title></svg:title>')
      .replace(/draw:mime-type="[^"]+"/, 'draw:mime-type="' + _picture.contentType + '"')
      .replace(/xlink:href="[^"]+"/, 'xlink:href="' + _path + '"');
  });
  if (_error !== null) {
    return _error;
  }
  _content.data = _replaced;
  if (_manifest !== null && _manifestEntries.length > 0) {
    _manifest.data = _manifest.data.toString().replace('</manifest:manifest>', _manifestEntries.join('') + '</manifest:manifest>');
  }
  return null;
}

module.exports = {
  register,
  insertInDocx,
  replaceAltTextPicturesInDocx,
  replaceAltTextPicturesInOdt
};
