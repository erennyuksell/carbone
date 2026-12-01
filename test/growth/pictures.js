/**
 * Measures how the time spent placing pictures grows with their number, in a process of its own:
 * `node test/growth/pictures.js <docx|imageSize|odt>` prints { short, long, growth } as JSON.
 *
 * The test compares the CPU time of the same work for n and 8n pictures instead of a time limit,
 * so a slow or busy machine cannot fail it: work that stays linear grows about 8 times, quadratic
 * work about 64 times. Each run is measured several times and the shortest is kept, the standard
 * reading of a timing (Python `timeit` documentation). It runs in a child process because the heap
 * of the whole test suite makes the garbage collector slow the long run down more than the short one.
 */
var image = require('../../lib/extras/image');

var SHORT = 100;
var LONG = 8 * SHORT;
var MAX_GROWTH = 20;
var ATTEMPTS = 5;
var MIN_SHORT_MS = 20;
var STOP_AFTER_MS = 10000;

var PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'base64');

// The CPU time of this thread where Node has it (22.19 and newer), else of the process, which runs
// nothing else
function cpuMs () {
  var _usage = typeof process.threadCpuUsage === 'function' ? process.threadCpuUsage() : process.cpuUsage();
  return (_usage.user + _usage.system) / 1000;
}

// A different picture for each index: bytes after the end of a PNG do not change how it is read
function picture (index) {
  return Buffer.concat([PNG, Buffer.from('picture ' + index)]).toString('base64');
}

function file (name, text) {
  return { name : name, isMarked : false, data : text, parent : '' };
}

function wordPackage (body, extraFiles) {
  return [
    file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>'),
    file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/placeholder.png"/></Relationships>'),
    file('word/document.xml', '<w:document><w:body>' + body + '</w:body></w:document>')
  ].concat(extraFiles || []);
}

// The document a loop over n rows leaves before the pictures are placed: n copies of the
// template's picture, each with the data URI of its row in the alternative text
function altTextDocx (count) {
  var _drawings = [];
  for (var i = 0; i < count; i++) {
    _drawings.push('<w:p><w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="Picture 1" descr="data:image/png;base64,' + picture(i) + '"/>'
      + '<a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="952500" cy="952500"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic>'
      + '</wp:inline></w:drawing></w:r></w:p>');
  }
  return { report : { extension : 'docx', files : wordPackage(_drawings.join('')) } };
}

// The document a loop over n rows leaves when each row has {d.rows[i].photo:imageSize(50)}
function imageSizeDocx (count) {
  var _state = { marker : 'abc', used : { imageSize : true }, images : {} };
  var _paragraphs = [];
  for (var i = 0; i < count; i++) {
    var _key = 'f' + i.toString(16); // the marker takes hexadecimal keys
    _state.images[_key] = { data : Buffer.from(picture(i), 'base64') };
    _paragraphs.push('<w:p><w:r><w:t>row ' + i + ':imageSizeabc(' + _key + ',50)</w:t></w:r></w:p>');
  }
  return { report : { extension : 'docx', files : wordPackage(_paragraphs.join('')) }, state : _state };
}

function altTextOdt (count) {
  var _frames = [];
  for (var i = 0; i < count; i++) {
    _frames.push('<text:p><draw:frame draw:name="p' + i + '"><draw:image xlink:href="Pictures/ph.png" draw:mime-type="image/png"/><svg:title>data:image/png;base64,' + picture(i) + '</svg:title></draw:frame></text:p>');
  }
  return { report : { extension : 'odt', files : [
    file('content.xml', '<office:document-content><office:body><office:text>' + _frames.join('') + '</office:text></office:body></office:document-content>'),
    file('META-INF/manifest.xml', '<manifest:manifest><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/></manifest:manifest>')
  ] } };
}

var CASES = {
  docx : {
    build : altTextDocx,
    run   : function (input, done) {
      image.replaceAltTextPicturesInDocx(input.report);
      done();
    }
  },
  imageSize : {
    build : imageSizeDocx,
    run   : function (input, done) {
      image.insertInDocx(input.report, input.state, function (err) {
        if (err) {
          throw err;
        }
        done();
      });
    }
  },
  odt : {
    build : altTextOdt,
    run   : function (input, done) {
      image.replaceAltTextPicturesInOdt(input.report);
      done();
    }
  }
};

// CPU time of `repeats` runs on `count` pictures; the documents are built before the clock starts
// because the work changes them
function measure (work, count, repeats, callback) {
  var _inputs = [];
  for (var i = 0; i < repeats; i++) {
    _inputs.push(work.build(count));
  }
  var _started = cpuMs();
  var _next = function (index) {
    if (index === repeats) {
      return callback(cpuMs() - _started);
    }
    work.run(_inputs[index], function () {
      _next(index + 1);
    });
  };
  _next(0);
}

// Repeat the short run until it takes MIN_SHORT_MS, so a clock that moves in steps of a
// millisecond cannot make the ratio; the long run repeats the same count
function repeatsFor (work, repeats, callback) {
  measure(work, SHORT, repeats, function (ms) {
    if (ms >= MIN_SHORT_MS || repeats >= 1024) {
      return callback(repeats);
    }
    repeatsFor(work, repeats * 2, callback);
  });
}

function main () {
  var _work = CASES[process.argv[2]];
  if (_work === undefined) {
    throw new Error('usage: node test/growth/pictures.js <' + Object.keys(CASES).join('|') + '>');
  }
  repeatsFor(_work, 1, function (repeats) {
    var _best = { short : Infinity, long : Infinity };
    var _attempt = function (index) {
      measure(_work, SHORT, repeats, function (shortMs) {
        _best.short = Math.min(_best.short, shortMs);
        measure(_work, LONG, repeats, function (longMs) {
          _best.long = Math.min(_best.long, longMs);
          var _growth = _best.long / Math.max(_best.short, 0.05);
          // only broken code takes this long, and the first short run was cold: never stop on it
          if (index + 1 === ATTEMPTS || longMs > STOP_AFTER_MS || (index > 0 && _growth < MAX_GROWTH)) {
            process.stdout.write(JSON.stringify({ short : _best.short, long : _best.long, growth : _growth, maxGrowth : MAX_GROWTH, repeats : repeats }) + '\n');
            return;
          }
          _attempt(index + 1);
        });
      });
    };
    _attempt(0);
  });
}

main();
