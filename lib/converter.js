var path  = require('path');
var crypto = require('crypto');
var fs = require('fs');
var os = require('os');
var helper = require('./helper');
// called as childProcess.spawn (not destructured) so that tests can see what is started
var childProcess = require('child_process');
var params = require('./params');
var debug = require('debug')('carbone:converter');
var which = require('which');


/* Factories object */
var conversionFactory = {};
/* An active factory is a factory which is starting (but not started completely), running or stopping (but not stopped completely) */
var activeFactories = [];
/* Every conversion is placed in this job queue */
var jobQueue = [];
/* If true, a factory will restart automatically */
var isAutoRestartActive = true;

var isLibreOfficeFound = false;

var converterOptions = {
  /* Python path */
  pythonExecPath  : 'python',
  /* Libre Office executable path */
  sofficeExecPath : 'soffice',
  /* Delay before killing the other process (either LibreOffice or Python) when one of them died */
  delayBeforeKill : 500
};

/* Environment variables LibreOffice and Python need to run, on Linux, macOS and Windows (case-insensitive) */
var SAFE_ENV_NAMES = [
  'PATH', 'HOME', 'USER', 'LOGNAME', 'LANG', 'LANGUAGE', 'TZ', 'TMPDIR', 'TMP', 'TEMP',
  'LD_LIBRARY_PATH', 'FONTCONFIG_FILE', 'FONTCONFIG_PATH', 'DISPLAY',
  'XDG_RUNTIME_DIR', 'XDG_CACHE_HOME', 'XDG_CONFIG_HOME', 'XDG_DATA_DIRS', 'PYTHONHOME', 'PYTHONPATH',
  'SYSTEMROOT', 'WINDIR', 'COMSPEC', 'PATHEXT', 'USERPROFILE', 'APPDATA', 'LOCALAPPDATA', 'HOMEDRIVE', 'HOMEPATH',
  'PROGRAMFILES', 'PROGRAMFILES(X86)', 'PROGRAMDATA', 'COMMONPROGRAMFILES', 'NUMBER_OF_PROCESSORS', 'PROCESSOR_ARCHITECTURE', 'OS'
];
var SAFE_ENV_PREFIXES = ['LC_', 'SAL_'];

/* When LibreOffice or Python cannot be started at all, wait before trying again instead of looping */
var SPAWN_RETRY_DELAY = 5000;
var spawnBlockedUntil = 0;
var spawnRetryTimer = null;

/* LibreOffice setting "Block any links from documents not among the trusted locations" (Tools > Options > Security) */
var BLOCK_LINKS_ITEM = '<item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
  + '<prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>';

/* Profiles of factories whose Node process died without cleaning (crash, SIGKILL) are removed once per init */
var staleProfilesChecked = false;

/* get the total memory available on the system (unit: MB) */
const totalMemoryAvailableMB = os.totalmem() / 1024 / 1024;

var pythonErrors = {
  1   : 'Global error',
  100 : 'Existing office server not found',
  400 : 'Could not open document',
  401 : 'Could not convert document'
};

var converter = {

  /**
   * Initialize the converter.
   * @param {Object}   options : same options as carbone's options
   * @param {function} callback(factory): called when all factories are ready. if startFactory is true, the first parameter will contain the object descriptor of all factories
   */
  init : function (options, callback) {
    if (typeof(options) === 'function') {
      callback = options;
    }
    else {
      for (var attr in options) {
        if (params[attr]!== undefined) {
          params[attr] = options[attr];
        }
        else {
          throw Error('Undefined options :' + attr);
        }
      }
    }
    // restart Factory automatically if it crashes.
    isAutoRestartActive = true;
    staleProfilesChecked = false;

    // if we must start all factory now
    if (params.startFactory === true) {
      // and if the maximum of factories is not reached
      if (activeFactories.length < params.factories) {
        var _nbFactoriesStarting=0;
        for (var i = 0; i < params.factories; i++) {
          _nbFactoriesStarting++;
          addConversionFactory(function () {
            // here all factories are ready
            _nbFactoriesStarting--;
            if (_nbFactoriesStarting === 0 && callback) {
              callback(conversionFactory);
            }
          });
        }
      }
    }
    else {
      // else, start LibreOffice when needed
      if (callback) {
        callback();
      }
    }
  },

  /**
   * Kill all LibreOffice + Python threads
   * When this method is called, we must call init() to re-initialize the converter
   *
   * @param {function} callback : when everything is off
   */
  exit : function (callback) {
    isAutoRestartActive = false;
    jobQueue = [];
    for (var i in conversionFactory) {
      var _factory = conversionFactory[i];
      // if a factory is running
      if (_factory && (_factory.pythonThread !== null || _factory.officeThread !== null)) {
        clearTimeout(_factory.timeoutId);
        _factory.exitCallback = factoryExitFn;
        // kill Python thread first.
        if (_factory.pythonThread !== null) {
          _factory.pythonThread.kill('SIGKILL');
        }
        if (_factory.officeThread !== null) {
          _factory.officeThread.kill('SIGKILL');
          helper.rmDirRecursive(_factory.userCachePath);
        }
      }
    }
    // if all factories are already off
    if (activeFactories.length === 0) {
      factoryExitFn();
    }

    function factoryExitFn () {
      if (activeFactories.length === 0) {
        conversionFactory = {};
        debug('exit!');
        if (callback !== undefined) {
          callback();
        }
      }
    }
  },

  /**
   * Convert a document
   *
   * @param {string} inputFile : absolute path to the source document
   * @param {string} outputType : destination type of format.js (ex. writer_pdf_Export for PDF)
   * @param {string} formatOptions : options string passed to convert
   * @param {string} outputFile : outputFile to generate
   * @param {function} callback(err, outputFile)
   */
  convertFile : function (inputFile, outputType, formatOptions, outputFile, callback) {

    if (isLibreOfficeFound === false) {
      return callback('Cannot find LibreOffice. Document conversion cannot be used');
    }

    var _job = {
      inputFilePath  : inputFile,
      outputFilePath : outputFile,
      outputFormat   : outputType,
      formatOptions  : formatOptions || '',
      callback       : callback,
      nbAttempt      : 0,
      error          : null
    };
    jobQueue.push(_job);
    executeQueue();
  },

  /**
   * Do we need to restart LibreOffice?
   *
   * Temporal fix for memory leaks of LibreOffice 6+
   *
   * @param  {Objecct} params
   * @param  {Integer} availableMemory system available memory
   * @param  {Integer} nbReports       nb reborts computed by one factory
   * @return {Boolean}                 true if LibreOffice must be restarted, false otherwise
   */
  /**
   * Environment of LibreOffice and its Python bridge: only the variables they need to run, then params.converterEnv.
   * A document converted by LibreOffice can read environment variables (CVE-2024-12426 before LibreOffice 24.8.4),
   * so the secrets of the parent process (database passwords, API keys...) are not passed on.
   *
   * @param  {Object} sourceEnv environment of the parent process
   * @param  {Object} extraEnv  variables added on top (params.converterEnv)
   * @return {Object}           environment given to spawn
   */
  buildEnvironment : function (sourceEnv, extraEnv) {
    var _env = {};
    for (var _name in sourceEnv) {
      var _upperName = _name.toUpperCase();
      var _isSafe = SAFE_ENV_NAMES.indexOf(_upperName) !== -1 || SAFE_ENV_PREFIXES.some(function (prefix) {
        return _upperName.indexOf(prefix) === 0;
      });
      if (_isSafe === true) {
        _env[_name] = sourceEnv[_name];
      }
    }
    return Object.assign(_env, extraEnv || {});
  },

  shouldTheFactoryBeRestarted : function (params, availableMemory, nbReports) {
    const _percentageFactoryMemoryLoaded = nbReports * params.factoryMemoryFileSize * 100 / availableMemory;
    if (_percentageFactoryMemoryLoaded < params.factoryMemoryThreshold || params.factoryMemoryThreshold === 0) {
      return false;
    }
    return true;
  }

};


/** ***************************************************************************************************************/
/* Private methods */
/** ***************************************************************************************************************/


/**
 * Add a LibreOffice + Python factory (= 2 threads)
 *
 * WARNING: the callback must be used only by converter.init()
 *
 * @param {function} callback : function() called when the factory is ready to convert documents.
 */
function addConversionFactory (callback) {
  debug('ask to add a conversion factory');
  // without LibreOffice, spawning 'soffice' would only fail. convertFile already answers with an error
  if (isLibreOfficeFound === false) {
    debug('cannot start a conversion factory: LibreOffice not found');
    if (callback) {
      callback();
    }
    return;
  }
  // the last start failed (spawn error): try again later, once, instead of looping
  if (Date.now() < spawnBlockedUntil) {
    if (spawnRetryTimer === null) {
      spawnRetryTimer = setTimeout(function () {
        spawnRetryTimer = null;
        executeQueue();
      }, spawnBlockedUntil - Date.now());
    }
    if (callback) {
      callback();
    }
    return;
  }
  if (staleProfilesChecked === false) {
    staleProfilesChecked = true;
    removeStaleProfiles();
  }
  // find a free factory
  var _prevFactory = {};
  var _startListenerID = -1;
  for (var i = 0; i < params.factories; i++) {
    _prevFactory = conversionFactory[i];
    if (_prevFactory === undefined) {
      _startListenerID = i;
      break;
    }
    else if (_prevFactory.pythonThread === null && _prevFactory.officeThread === null) {
      _startListenerID = i;
      break;
    }
  }
  // maximum of factories reached
  if (_startListenerID === -1) {
    if (callback) {
      callback();
    }
    return;
  }
  var _uniqueName = helper.getUID();

  // generate a unique path to a fake user profile. We cannot start multiple instances of LibreOffice if it uses the same user cache
  var _userCachePath = path.join(params.tempPath, '_office_' + _uniqueName);
  if (_prevFactory) {
    // re-use previous directory if possible (faster restart)
    if (_prevFactory.userCachePath !== undefined) {
      _userCachePath = _prevFactory.userCachePath;
    }
    // If soffice crashes as soon as it was started, the callback of the previous starting process must be passed to the new started factory
    // On Linux, it happens when LibreOffice creates its directory for the first time (oosplash seems to hide this)
    if (_prevFactory.readyCallback) {
      callback = _prevFactory.readyCallback;
    }
  }
  // a new profile starts from the profile template (params.reuseOfficeProfile), a restarted factory keeps its own
  var _isNewProfile = !(_prevFactory && _prevFactory.userCachePath !== undefined);
  if (_isNewProfile === true && params.reuseOfficeProfile === true) {
    copyProfileTemplate(_userCachePath);
  }
  if (params.converterBlockExternalLinks === true) {
    blockExternalLinks(_userCachePath);
  }
  // generate a URL in LibreOffice's format so that it's portable across OSes:
  // see: https://wiki.openoffice.org/wiki/URL_Basics
  var _userCacheURL = convertToURL(_userCachePath);

  // generate a unique pipe name
  var _pipeName = params.pipeNamePrefix + '_' +_uniqueName;
  var _connectionString = 'pipe,name=' + _pipeName + ';urp;StarOffice.ComponentContext';
  var _officeParams = ['--headless', '--invisible', '--nocrashreport', '--nodefault', '--nologo', '--nofirststartwizard', '--norestore',
    '--quickstart', '--nolockcheck', '--accept='+_connectionString, '-env:UserInstallation='+_userCacheURL ];

  // save unique name
  activeFactories.push(_pipeName);

  var _env = converter.buildEnvironment(process.env, params.converterEnv);
  var _officeThread = childProcess.spawn(converterOptions.sofficeExecPath, _officeParams, { env : _env });
  _officeThread.on('close', generateOnExitCallback(_startListenerID, false, _pipeName));
  debug('office thread started with PID ' + _officeThread.pid);

  var _pythonThread = childProcess.spawn(converterOptions.pythonExecPath, [params.pythonPath, '--pipe', _pipeName], { env : _env });
  debug('python thread started with PID ' + _pythonThread.pid);
  _pythonThread.on('close', generateOnExitCallback(_startListenerID, true, _pipeName));
  _pythonThread.stdout.on('data', generateOnDataCallback(_startListenerID));
  _pythonThread.stderr.on('data', function (err) {
    debug('python stderr :', err.toString());
  });
  // A job can be written to stdin after Python died but before the "close" event (EPIPE).
  // Without this listener, the error would crash the process. The "close" event handles the job.
  _pythonThread.stdin.on('error', function (err) {
    debug('python stdin error :', err.toString());
  });

  // spawn errors are emitted asynchronously: listening here is in time
  _officeThread.on('error', onSpawnError('Office'));
  _pythonThread.on('error', onSpawnError('Python'));

  if (_officeThread !== null && _pythonThread !== null) {
    var _factory = {
      mode          : 'pipe',
      pipeName      : _pipeName,
      userCachePath : _userCachePath,
      pid           : _officeThread.pid,
      officeThread  : _officeThread,
      pythonThread  : _pythonThread,
      isReady       : false,
      isConverting  : false,
      readyCallback : callback,
      nbrReports    : 0,
      timeoutId     : null
    };
    conversionFactory[_startListenerID] = _factory;
  }
  else {
    throw new Error('Carbone: Cannot start LibreOffice or Python Thread');
  }
}

/**
 * The process could not be started (executable missing, no permission...). Without this listener, Node throws.
 * The 'close' event follows and restarts the factory: the next start waits SPAWN_RETRY_DELAY.
 *
 * @param  {String} processName 'Office' or 'Python'
 * @return {Function}            function(error)
 */
function onSpawnError (processName) {
  return function (error) {
    debug('cannot start the ' + processName + ' process: ' + error);
    spawnBlockedUntil = Date.now() + SPAWN_RETRY_DELAY;
  };
}

/**
 * Write the "block untrusted links" setting in the LibreOffice profile before LibreOffice starts. LibreOffice keeps it
 * when it completes the profile on its first start, and on every restart of the factory (the profile is re-used).
 *
 * @param  {String} userCachePath LibreOffice profile of the factory
 */
function blockExternalLinks (userCachePath) {
  var _file = path.join(userCachePath, 'user', 'registrymodifications.xcu');
  try {
    var _xml = fs.existsSync(_file) === true
      ? fs.readFileSync(_file, 'utf8')
      : '<?xml version="1.0" encoding="UTF-8"?>\n<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n</oor:items>\n';
    fs.mkdirSync(path.dirname(_file), { recursive : true });
    fs.writeFileSync(_file, withoutBlockLinksItem(_xml).replace('</oor:items>', BLOCK_LINKS_ITEM + '\n</oor:items>'));
  }
  catch (e) {
    debug('cannot write the LibreOffice profile ' + _file + ': ' + e);
  }
}

/**
 * @param  {String} xml content of registrymodifications.xcu
 * @return {String}     the same settings without the "block untrusted links" setting written by blockExternalLinks
 */
function withoutBlockLinksItem (xml) {
  return xml.replace(/<item oor:path="\/org\.openoffice\.Office\.Common\/Security\/Scripting"><prop oor:name="BlockUntrustedRefererLinks"[\s\S]*?<\/item>\n?/g, '');
}

/**
 * Remove the LibreOffice profiles left in tempPath by a Node process which is not running anymore. A profile is named
 * after the process which created it (helper.getUID: <uidPrefix>_<timestamp>_<pid>_<counter>). Profiles of a running
 * process, this one or another one, are kept.
 */
function removeStaleProfiles () {
  var _pattern = new RegExp('^_office_' + params.uidPrefix + '_\\d+_(\\d+)_\\d+$');
  var _names = [];
  try {
    _names = fs.readdirSync(params.tempPath);
  }
  catch (e) {
    return;
  }
  _names.forEach(function (name) {
    var _match = _pattern.exec(name);
    if (_match === null) {
      return;
    }
    var _pid = parseInt(_match[1], 10);
    if (_pid === process.pid || isProcessRunning(_pid) === true) {
      return;
    }
    debug('remove the profile of a stopped process: ' + name);
    try {
      helper.rmDirRecursive(path.join(params.tempPath, name));
    }
    catch (e) {
      debug('cannot remove ' + name + ': ' + e);
    }
  });
}

/**
 * @param  {Integer} pid
 * @return {Boolean}     true if a process with this pid exists (EPERM: it exists but belongs to another user)
 */
function isProcessRunning (pid) {
  try {
    process.kill(pid, 0);
    return true;
  }
  catch (e) {
    return e.code === 'EPERM';
  }
}

/**
 * Profile template for the LibreOffice found on this machine. The key changes with the LibreOffice executable (path,
 * size, date), so a new LibreOffice version gets a new template.
 *
 * @return {String} path of the template directory in tempPath
 */
function profileTemplatePath () {
  var _version = '';
  try {
    var _stat = fs.statSync(converterOptions.sofficeExecPath);
    _version = _stat.size + '_' + _stat.mtimeMs;
  }
  catch (e) {
    _version = 'unknown';
  }
  var _key = crypto.createHash('sha1').update(converterOptions.sofficeExecPath + '|' + _version).digest('hex').slice(0, 12);
  return path.join(params.tempPath, '_office_template_' + _key);
}

/**
 * Copy a LibreOffice profile, file by file (binary safe), without the lock file and the temporary and backup folders.
 *
 * @param  {String} source
 * @param  {String} destination
 */
function copyProfile (source, destination) {
  fs.mkdirSync(destination, { recursive : true });
  fs.readdirSync(source).forEach(function (name) {
    if (name === '.lock' || name === 'temp' || name === 'backup') {
      return;
    }
    var _from = path.join(source, name);
    var _to = path.join(destination, name);
    var _stat = fs.lstatSync(_from);
    if (_stat.isDirectory() === true) {
      copyProfile(_from, _to);
    }
    else if (_stat.isFile() === true) {
      fs.copyFileSync(_from, _to);
    }
  });
}

/**
 * Start a new factory from the profile template, if there is one
 *
 * @param  {String} userCachePath profile of the new factory
 */
function copyProfileTemplate (userCachePath) {
  var _template = profileTemplatePath();
  if (fs.existsSync(_template) === false) {
    return;
  }
  try {
    copyProfile(_template, userCachePath);
  }
  catch (e) {
    debug('cannot copy the profile template: ' + e);
  }
}

/**
 * Keep the profile of a ready factory as the profile template, if there is none yet. The copy is made in a directory
 * named like a factory profile, then renamed: a copy left by a crash is removed like any stopped profile.
 * Templates of other LibreOffice versions are removed.
 *
 * @param  {String} userCachePath profile of the ready factory
 */
function saveProfileTemplate (userCachePath) {
  var _template = profileTemplatePath();
  if (fs.existsSync(_template) === true) {
    return;
  }
  var _copy = path.join(params.tempPath, '_office_' + helper.getUID());
  try {
    copyProfile(userCachePath, _copy);
    // the template does not keep converterBlockExternalLinks: each factory writes it again when the option is on
    var _settings = path.join(_copy, 'user', 'registrymodifications.xcu');
    if (fs.existsSync(_settings) === true) {
      fs.writeFileSync(_settings, withoutBlockLinksItem(fs.readFileSync(_settings, 'utf8')));
    }
    fs.renameSync(_copy, _template);
    fs.readdirSync(params.tempPath).forEach(function (name) {
      if (/^_office_template_[0-9a-f]+$/.test(name) === true && path.join(params.tempPath, name) !== _template) {
        helper.rmDirRecursive(path.join(params.tempPath, name));
      }
    });
  }
  catch (e) {
    // another process saved the template first, or the copy failed: the factory works anyway
    debug('cannot save the profile template: ' + e);
    helper.rmDirRecursive(_copy);
  }
}

/**
 * Kill one LibreOffice factory
 *
 * @param  {Object} factory
 */
function killFactory (factory) {
  if (factory.isReady === false) {
    return;
  }
  factory.isReady      = false;
  factory.isConverting = false;
  factory.nbrReports   = 0;
  clearTimeout(factory.timeoutId);
  if (factory.officeThread !== null) {
    factory.officeThread.kill('SIGKILL');
  }
  else if (factory.pythonThread !== null) {
    factory.pythonThread.kill('SIGKILL');
  }
}

/**
 * Generate a callback which is used to handle thread error and exit
 * @param  {Integer} factoryID         factoryID
 * @param  {Boolean} isPythonProcess   true if the callback is used by the Python thread, false if it used by the Office Thread
 * @param  {String}  factoryUniqueName factory unique name (equals pipeName)
 * @return {Function}                  function(error)
 */
function generateOnExitCallback (factoryID, isPythonProcess, factoryUniqueName) {
  return function (error) {
    var _processName = '';
    var _otherThreadToKill = null;

    // get factory object
    var _factory = conversionFactory[factoryID];
    if (!_factory) {
      throw new Error('Carbone: Process crashed but the factory is unknown!');
    }

    // the factory cannot receive jobs anymore
    _factory.isReady = false;
    _factory.isConverting = false;
    clearTimeout(_factory.timeoutId);

    // if the Python process died...
    if (isPythonProcess === true) {
      _processName = 'Python';
      _factory.pythonThread = null;
      _otherThreadToKill = _factory.officeThread;
    }
    else {
      _processName = 'Office';
      _factory.officeThread = null;
      _otherThreadToKill = _factory.pythonThread;
    }

    debug('process '+_processName+' (PID ' +_factory.pid+ ') of factory '+factoryID+' died ' + error);

    // if both processes Python and Office are off...
    if (_factory.pythonThread === null && _factory.officeThread === null) {
      debug('factory '+factoryID+' is completely off');
      // remove factory from activeFactories to avoid infinite loop
      activeFactories.splice(activeFactories.indexOf(factoryUniqueName), 1);
      whenFactoryIsCompletelyOff(_factory);
    }
    else {
      _otherThreadToKill.kill('SIGKILL');
      // Fixes #12
      // SIGKILL to make sure everything is off
      //
      // Be careful, LibreOffice has two threads oosplash (parent) -> soffice (child) if launched with "soffice".
      // On Linux, we decided to launch the child process directly to simplify the thread management.
      // Otherwise, only oosplash is killed if SIGKILL is sent. In that case:
      //   - The child "soffice" is still alive and stdin, stdout and stderr of are not closed automatically.
      //   - The event "spawn.close" is received only if stdin, stdout and stderr are closed. So carbone hangs indefinitely :(
      // When killing the oospash parent process, we should close stdin, stdout and stderr and kill the child thread soffice ourself (like "pkill soffice")
      //
      // Also, we could use SIGTERM. In that case, oosplash (parent) sends the signal to its child... but this signal is not powerful enough to 
      // guarantee a shutdown. If LibreOffice hangs, we could wait forever.
      //
      // It is easier to only launch directly soffice.bin directly on Linux (see below)
    }
  };
}


/**
 * Manage factory restart ot shutdown when a factory is completly off
 * @param  {Object} factory factory description
 */
function whenFactoryIsCompletelyOff (factory) {
  // if Carbone is not shutting down
  if (isAutoRestartActive === true) {
    if (factory.currentJob) {
      // if there is an error while converting a document, let's try another time
      factory.currentJob.error = new Error('Could not convert the document');
    }
    onCurrentJobEnd(factory);
    // avoid restarting too early
    setTimeout(addConversionFactory, 50);
  }
  // else if Carbone is shutting down and there is an exitCallback
  else {
    // TODO delete async
    // delete office files synchronously (we do not care because Carbone is shutting down) when office is dead
    helper.rmDirRecursive(factory.userCachePath);
    if (factory.exitCallback) {
      factory.exitCallback();
      factory.exitCallback = null;
    }
  }
}


/**
 * Generate a callback which handle communication with the Python thread
 * @param  {Integer} factoryID factoryID
 * @return {Function}          function(data)
 */
function generateOnDataCallback (factoryID) {
  return function (data) {
    var _factory = conversionFactory[factoryID];
    data = data.toString();
    // Ready to receive document conversion
    if (data === '204') {
      debug('factory '+factoryID+' ready');
      _factory.isReady = true;
      if (params.reuseOfficeProfile === true) {
        saveProfileTemplate(_factory.userCachePath);
      }
      if (_factory.readyCallback) {
        _factory.readyCallback();
        // void readyCallback to avoid calling it twice when the factory object is re-used.
        _factory.readyCallback = null;
      }
      return executeQueue();
    }
    // Document converted with or without errors
    if (_factory.currentJob) {
      _factory.currentJob.error = (pythonErrors[data] !== undefined) ? new Error(pythonErrors[data]) : null;
    }
    onCurrentJobEnd(_factory);
  };
}

/**
 * Called when the job is finished
 *
 * @param  {Object} factory factory object
 */
function onCurrentJobEnd (factory) {
  var _job = factory.currentJob;
  factory.currentJob = null;
  factory.isConverting = false;
  clearTimeout(factory.timeoutId);
  if (_job && _job.callback instanceof Function) {
    // save the number of report converted to check the memory level of the LO process
    // if it reach a threshold, or after factoryRecycleAfter documents, the LO process is killed
    var _nbReports = ++factory.nbrReports;
    if (converter.shouldTheFactoryBeRestarted(params, totalMemoryAvailableMB, _nbReports) === true
      || (params.factoryRecycleAfter > 0 && _nbReports >= params.factoryRecycleAfter)) {
      killFactory(factory);
    }
    _job.callback(_job.error, _job.outputFilePath);
  }
  executeQueue();
}


/**
 * Execute the queue of conversion.
 * It will auto executes itself until the queue is empty
 */
function executeQueue () {
  if (jobQueue.length===0) {
    return;
  }
  // if there is no active factories, start them
  if (activeFactories.length < params.factories) {
    addConversionFactory();
    return;
  }
  for (var i in conversionFactory) {
    if (jobQueue.length > 0) {
      var _factory = conversionFactory[i];
      if (_factory.isReady === true && _factory.isConverting === false) {
        var _job = jobQueue.shift();
        sendToFactory(_factory, _job);
      }
    }
  }
}

/**
 * Send the document to the Factory
 *
 * @param {object} factory : LibreOffice + Python factory to send to
 * @param {object} job : job description (file to convert, callback to call when finished, ...)
 */
function sendToFactory (factory, job) {
  factory.isConverting = true;
  factory.currentJob = job;
  const _jsonMessage = {
    format        : job.outputFormat,
    inputFile     : job.inputFilePath,
    outputFile    : job.outputFilePath,
    formatOptions : job.formatOptions
  };
  factory.pythonThread.stdin.write(JSON.stringify(_jsonMessage) + '\n');
  // keep the number of attempts to convert this file
  job.nbAttempt++;
  // Timeout to kill long conversions
  if (params.converterFactoryTimeout > 0) {
    clearTimeout(factory.timeoutId); // by security
    factory.timeoutId = setTimeout(function () {
      job.nbAttempt = params.attempts; // do not retry
      job.error = new Error('Document conversion timeout reached ('+params.converterFactoryTimeout+' ms)');
      killFactory(factory);
      onCurrentJobEnd(factory);
    }, params.converterFactoryTimeout);
  }
}


/**
 * Error for path
 *
 * @param {[type]} message [description]
 */
function PathError (message) {
  this.name = 'PathError';
  this.code = 'PathError';
  this.message = message || 'Failed to convert path';
  if (typeof Error.captureStackTrace === 'function') {
    Error.captureStackTrace(this, PathError);
  }
}
PathError.prototype = new Error();

/**
 * Convert an absolute path to an absolute URL understood by LibreOffice and
 *  OpenOffice. This is necessary because LO/OO use a cross-platform path format
 *  that does not match paths understood natively by OSes.
 * If the input is already a URL, it is returned as-is.
 *
 * @param {string} inputPath - An absolute path to convert to a URL.
 * @returns {string} A string suitable for use with LibreOffice as an absolute file path URL.
 */
function convertToURL (inputPath) {
  // Guard clause: if it already looks like a URL, keep it that way.
  if (inputPath.slice(0, 8) === 'file:///') {
    return inputPath;
  }
  if (!path.isAbsolute(inputPath)) {
    throw new PathError('Paths to convert must be absolute');
  }
  // Split into parts so that we can join into a URL:
  var _normalizedPath = path.normalize(inputPath);
  // (Use both delimiters blindly - we're aiming for maximum compatibility)
  var _pathComponents = _normalizedPath.split(/[\\/]/);
  // Make sure there is no leading empty element, since we always add a leading "/" anyway.
  if (_pathComponents[0] === '') {
    _pathComponents.shift();
  }
  var outputURL = 'file:///' + _pathComponents.join('/');
  return outputURL;
}


/**
 * Detect If LibreOffice and python are available at startup
 */
function detectLibreOffice (additionalPaths) {
  function _findBundledPython (sofficePath, pythonName) {
    if (!sofficePath) {
      return null;
    }
    // Try finding a Python binary shipped alongside the soffice binary,
    //  either in its actual directory, or - if it's a symbolic link -
    //  in the directory it points to.
    var _sofficeActualDirectory;
    var _symlinkDestination;
    try {
      _symlinkDestination = path.resolve(path.dirname(sofficePath), fs.readlinkSync(sofficePath));
      // Assume symbolic link, will throw in case it's not:
      _sofficeActualDirectory = path.dirname(_symlinkDestination);
    }
    catch (errorToIgnore) {
      // Not a symlink.
      _sofficeActualDirectory = path.dirname(sofficePath);
    }
    // Check for the Python binary in the actual soffice path:
    try {
      return which.sync(pythonName, { path : _sofficeActualDirectory });
    }
    catch (errorToIgnore) {
      // No bundled Python found.
      return null;
    }
  }

  // Since LibreOffice 25.2.4.2+, the embedded python cannot be used on Mac
  // So we try to find an external python in the user's home directory or in the global directory
  // https://bugs.documentfoundation.org/show_bug.cgi?id=167645
  // https://bugs.documentfoundation.org/show_bug.cgi?id=167752
  function _findPythonFallbackDarwin (sofficePath, pythonName) {
    if (process.platform !== 'darwin') {
      return null;
    }
    const userPath = path.join(process.env.HOME || process.env.USERPROFILE || '', 'libreoffice-python', 'Resources', 'python');
    if (fs.existsSync(userPath)) {
      return userPath;
    }
    const globalPath = '/Applications/libreoffice-python/Resources/python';
    if (fs.existsSync(globalPath)) {
      return globalPath;
    }
    return null;
  }

  function _findBinaries (paths, pythonName, sofficeName) {
    var _whichPython;
    var _whichSoffice;
    // Look for the soffice binary - first in the well-known paths, then in
    //  the system PATH. On Linux, this prioritizes "upstream" (TDF) packages
    //  over distro-provided ones from the OS' repository.
    _whichSoffice = which.sync(sofficeName, { path : paths.join(':'), nothrow : true }) || which.sync(sofficeName, { nothrow : true }) || null;
    // Check for a Python binary bundled with soffice, fall back to system-wide:
    // This is a bit more complex, since we deal with some corner cases.
    // 1. Hopefully use the python from the original soffice package, same dir
    //  (this might fail on Mac if python is not in MacOS/, but in Resources/).
    // 1a. Corner case: on Linux, if soffice was in /usr/bin/soffice and NOT
    //  a symlink, then we would hit /usr/bin/python, which is probably python2.
    //  This is why we try with python3 first, to defend against this.
    // 2. Try finding it in any of the well-known paths - this might result in
    //  using Python from *another install* of LibreOffice, but it should be ok.
    //  This is only attempted if the paths exist on this system to avoid
    //  a fallback to system PATH that "which" does when passed an empty string.
    // 3. Fall back to system python (hopefully named python3).
    _whichPython = _findPythonFallbackDarwin(_whichSoffice, 'python') || 
                  _findBundledPython(_whichSoffice, 'python3') ||
                  _findBundledPython(_whichSoffice, 'python') ||
                  (paths.length > 0 && which.sync('python3', { path : paths.join(':'), nothrow : true })) ||
                  (paths.length > 0 && which.sync('python', { path : paths.join(':'), nothrow : true })) ||
                  which.sync('python3', { nothrow : true }) ||
                  which.sync('python', { nothrow : true }) || null;
    return {
      soffice : _whichSoffice,
      python  : _whichPython
    };
  }

  function _listProgramDirectories (basePath, pattern) {
    try {
      return fs.readdirSync(basePath).filter(function _isLibreOfficeDirectory (dirname) {
        return pattern.test(dirname);
      }).map(function _buildFullProgramPath (dirname) {
        return path.join(basePath, dirname, 'program');
      });
    }
    catch (errorToIgnore) {
      return [];
    }
  }

  var _pathsToCheck = additionalPaths || [];
  // overridable file names to look for in the checked paths:
  var _pythonName = 'python';
  var _sofficeName = 'soffice';
  var _linuxDirnamePattern = /^libreoffice(\d+\.\d+)?$/;
  var _windowsDirnamePattern = /^LibreOffice( \d+(?:\.\d+)*?)?$/i;

  if (process.platform === 'darwin') {
    _pathsToCheck = _pathsToCheck.concat([
      // It is better to use the python bundled with LibreOffice:
      '/Applications/LibreOffice.app/Contents/MacOS',
      '/Applications/LibreOffice.app/Contents/Resources'
    ]);
  }
  else if (process.platform === 'linux') {
    // on Linux, avoid oosplash parent process to simplify SIGKILL propagation. Launch directly soffice.bin.
    // Fixes #12
    _sofficeName = 'soffice.bin';
    // The Document Foundation packages (.debs, at least) install to /opt,
    // into a directory named after the contained LibreOffice version.
    // Add any existing directories that match this to the list.
    _pathsToCheck = _pathsToCheck.concat(_listProgramDirectories('/opt', _linuxDirnamePattern))
      .concat(_listProgramDirectories('/usr/lib', _linuxDirnamePattern));
  }
  else if (process.platform === 'win32') {
    _pathsToCheck = _pathsToCheck
      .concat(_listProgramDirectories('C:\\Program Files', _windowsDirnamePattern))
      .concat(_listProgramDirectories('C:\\Program Files (x86)', _windowsDirnamePattern));
    _pythonName = 'python.exe';
  }
  else {
    debug('your platform "%s" is not supported yet', process.platform);
  }

  // Common logic for all OSes: perform the search and save results as options:
  var _foundPaths = _findBinaries(_pathsToCheck, _pythonName, _sofficeName);
  if (_foundPaths.soffice) {
    debug('LibreOffice found: soffice at %s, python at %s', _foundPaths.soffice, _foundPaths.python);
    isLibreOfficeFound = true;
    converterOptions.pythonExecPath = _foundPaths.python;
    converterOptions.sofficeExecPath = _foundPaths.soffice;
  }

  if (isLibreOfficeFound === false) {
    debug('cannot find LibreOffice. Document conversion cannot be used');
  }
}

detectLibreOffice();

['SIGINT', 'SIGHUP', 'SIGQUIT'].forEach(function (signal) {
  process.on(signal, function () {
    converter.exit();
  });
});


process.on('exit', function () {
  converter.exit();
});

module.exports = converter;
