var assert = require('assert');
var childProcess = require('child_process');
var path = require('path');

// Each case runs in a process of its own (test/growth/pictures.js explains why)
function growthOf (name) {
  var _result = childProcess.spawnSync(process.execPath, [path.join(__dirname, 'growth', 'pictures.js'), name], { encoding : 'utf8', timeout : 120000 });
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
});
