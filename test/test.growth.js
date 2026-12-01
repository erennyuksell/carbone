var assert = require('assert');
var childProcess = require('child_process');
var path = require('path');

// Each case runs in a process of its own (test/growth/extras.js explains why)
function growthOf (name) {
  var _result = childProcess.spawnSync(process.execPath, [path.join(__dirname, 'growth', 'extras.js'), name], { encoding : 'utf8', timeout : 120000 });
  assert.equal(_result.status, 0, _result.stderr);
  return JSON.parse(_result.stdout);
}

describe('growth', function () {
  this.timeout(150000);

  // 2,000 pictures took 62 s before the relationships were written once per pass (01.12.2026)
  it('should place n pictures from the alternative text of a Word document in linear time', function () {
    var _measured = growthOf('docx');
    assert.ok(_measured.growth < _measured.maxGrowth, JSON.stringify(_measured));
  });

  it('should place n pictures of imageSize in a Word document in linear time', function () {
    var _measured = growthOf('imageSize');
    assert.ok(_measured.growth < _measured.maxGrowth, JSON.stringify(_measured));
  });

  it('should place n pictures from the alternative text of an OpenDocument text in linear time', function () {
    var _measured = growthOf('odt');
    assert.ok(_measured.growth < _measured.maxGrowth, JSON.stringify(_measured));
  });

  it('should remove n dropped paragraphs in linear time', function () {
    var _measured = growthOf('drop');
    assert.ok(_measured.growth < _measured.maxGrowth, JSON.stringify(_measured));
  });

  it('should remove a column from a table of n rows in linear time', function () {
    var _measured = growthOf('dropColumn');
    assert.ok(_measured.growth < _measured.maxGrowth, JSON.stringify(_measured));
  });

  it('should remove a column from each of n tables in linear time', function () {
    var _measured = growthOf('dropColumnTables');
    assert.ok(_measured.growth < _measured.maxGrowth, JSON.stringify(_measured));
  });

  it('should remove n dropped rows of a sheet in linear time', function () {
    var _measured = growthOf('dropRow');
    assert.ok(_measured.growth < _measured.maxGrowth, JSON.stringify(_measured));
  });

  it('should style n runs with the font formatters in linear time', function () {
    var _measured = growthOf('font');
    assert.ok(_measured.growth < _measured.maxGrowth, JSON.stringify(_measured));
  });
});
