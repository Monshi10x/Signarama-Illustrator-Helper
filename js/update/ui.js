/* global SignaramaUpdaterUI */
// The Updates tab: one button that checks, then installs. Everything happens
// in the panel, so there is no second window to find or close.
(function(root) {
  'use strict';
  var PENDING_KEY = 'srhPendingUpdate';
  function el(id) {return document.getElementById(id);}
  function log(message, level) {
    var output = el('updateDevLog');
    var text = '[' + new Date().toLocaleTimeString() + '] ' + (level || 'INFO') + '  ' + message;
    if(output) {
      var lines = output.textContent ? output.textContent.split('\n') : [];
      lines.push(text); output.textContent = lines.slice(-200).join('\n'); output.scrollTop = output.scrollHeight;
    }
    if(root.console) {(level === 'ERROR' && root.console.error ? root.console.error : root.console.log).call(root.console, '[Updater] ' + message);}
  }
  function detail(error) {return error && error.stack ? error.stack : String(error);}
  function extensionDirectory(path) {
    var directory = root.__adobe_cep__ ? root.__adobe_cep__.getSystemPath('extension') : __dirname;
    directory = decodeURI(directory);
    if(/^file:\/\//i.test(directory)) directory = process.platform === 'win32' ? directory.replace(/^file:\/\/\/?/i, '') : directory.replace(/^file:\/\//i, '');
    return path.resolve(directory);
  }
  function readPending() {
    try {return JSON.parse(root.localStorage.getItem(PENDING_KEY) || 'null');} catch(_error) {return null;}
  }
  function writePending(value) {
    try {
      if(value) root.localStorage.setItem(PENDING_KEY, JSON.stringify(value));
      else root.localStorage.removeItem(PENDING_KEY);
    } catch(_error) { }
  }

  function init() {
    if(el('btnClearUpdateLog')) el('btnClearUpdateLog').addEventListener('click', function() {if(el('updateDevLog')) el('updateDevLog').textContent = '';});
    var button = el('btnUpdate');
    function visible(id, show) {var node = el(id); if(node) node.classList.toggle('hidden', !show);}
    // tone: '', 'good', 'warn' or 'bad'
    function show(title, text, tone) {
      el('updateTitle').textContent = title;
      el('updateStatus').textContent = text || '';
      el('updateCard').setAttribute('data-tone', tone || '');
    }
    if(typeof require !== 'function') {
      button.disabled = true;
      show('Updates unavailable', 'This copy of the panel cannot update itself. Reinstall it once to fix this.', 'bad');
      log('Node.js integration is unavailable.', 'ERROR');
      return;
    }

    var runtime, path, extensionPath, installed;
    try {
      path = require('path');
      extensionPath = extensionDirectory(path);
      runtime = require(path.join(extensionPath, 'js', 'update', 'runtime.js'));
      installed = runtime.installedVersion(extensionPath);
      log('Version ' + installed + ' in ' + extensionPath + '.');
      runtime.recentLogEvents(8).forEach(function(entry) {
        if(entry.event === 'installation-failed') log('Earlier install failed: ' + (entry.message || entry.event), 'ERROR');
      });
    } catch(error) {
      button.disabled = true;
      show('Updates unavailable', 'The updater could not start. The rest of the panel still works.', 'bad');
      log(detail(error), 'ERROR');
      return;
    }

    var available = null, busy = false;
    function setButton(label, primary) {
      button.textContent = label;
      button.classList.toggle('primary', !!primary);
      button.disabled = busy;
    }
    function versions() {
      el('updateVersions').textContent = 'Version ' + installed;
      if(el('panelVersion')) el('panelVersion').textContent = 'v' + installed;
    }
    function showAvailable(manifest) {
      available = manifest;
      visible('updateNotification', true);
      visible('updateNotes', !!manifest.releaseNotesUrl);
      show('Version ' + manifest.version + ' is ready', 'Takes a few seconds. Illustrator stays open and your artwork is not touched.', 'warn');
      setButton('Update now', true);
    }
    async function check(manual) {
      if(busy) return;
      busy = true; available = null;
      visible('updateNotes', false);
      if(manual) show('Checking for updates…', '');
      setButton('Check for updates', false);
      try {
        var result = await runtime.checkForUpdate(installed, manual, function(message) {log(message);}, true);
        busy = false;
        setButton('Check for updates', false);
        log('Check finished: ' + result.status + '.');
        if(result.status === 'available') return showAvailable(result.manifest);
        visible('updateNotification', false);
        if(result.status === 'current') show('You’re up to date', 'Checked ' + new Date().toLocaleTimeString([], {hour: 'numeric', minute: '2-digit'}) + '.', 'good');
        else if(result.status === 'not-due') show('Automatic checks are off', 'Press the button to check now.');
        else show('No update found', 'Nothing has been published for this panel yet.');
      } catch(error) {
        busy = false;
        setButton('Try again', false);
        log(detail(error), 'ERROR');
        show('Couldn’t check for updates', /rate limit/i.test(error.message)
          ? 'GitHub has had too many checks from this network. Try again in an hour.'
          : 'Check the internet connection. The rest of the panel still works.', 'bad');
      }
    }
    async function update() {
      if(busy || !available) return;
      var manifest = available;
      busy = true;
      setButton('Updating…', true);
      el('updateProgress').value = 0;
      visible('updateProgress', true);
      show('Downloading version ' + manifest.version + '…', '');
      var stage = 'download';
      try {
        var packagePath = await runtime.downloadUpdate(manifest, function(received, total) {
          el('updateProgress').value = total ? Math.min(100, received / total * 100) : 0;
        });
        log('Downloaded and verified.');
        stage = 'install';
        show('Installing…', 'Nearly done.');
        // Lets the text above appear before the files are written.
        await new Promise(function(resolve) {setTimeout(resolve, 60);});
        var result = runtime.installUpdate(packagePath, manifest, extensionPath);
        log('Installed ' + manifest.version + ' in ' + result.installPath + (result.movedToUserFolder ? ' (the shared folder is read-only for this Windows user).' : '.'));
        writePending({version: manifest.version, restartNeeded: result.restartNeeded});
        if(result.movedToUserFolder) {
          busy = false; available = null;
          visible('updateProgress', false);
          return showPending();
        }
        // Forget the old modules, then load the new panel in place.
        Object.keys(require.cache || {}).forEach(function(key) {if(key.indexOf(extensionPath) === 0) delete require.cache[key];});
        root.location.reload();
      } catch(error) {
        busy = false;
        visible('updateProgress', false);
        log(detail(error), 'ERROR');
        setButton('Try again', true);
        if(stage === 'install') show('The update could not be installed', 'Your current version was kept. Details are under Options and log.', 'bad');
        else show('The download did not finish', /verification|size/i.test(error.message) ? 'The file arrived damaged, so nothing was changed. Try again.' : 'Nothing was changed. Check the internet connection and try again.', 'bad');
      }
    }
    // After an update: says so once, or asks for the restart it still needs.
    function showPending() {
      var pending = readPending();
      if(!pending) return false;
      visible('updateNotes', false);
      if(pending.version !== installed) {
        show('Restart Illustrator to finish', 'Version ' + pending.version + ' is installed and opens the next time Illustrator starts.', 'warn');
        visible('updateNotification', true);
        setButton('Check for updates', false);
        return true;
      }
      writePending(null);
      visible('updateNotification', false);
      show('Updated to version ' + installed, pending.restartNeeded ? 'Restart Illustrator when it suits you, to finish the last part.' : 'You can keep working.', 'good');
      setButton('Check for updates', false);
      return true;
    }

    versions();
    var prefs = runtime.readPreferences();
    el('automaticUpdatesEnabled').checked = prefs.automaticUpdatesEnabled;
    el('updateChannel').value = prefs.updateChannel;
    function savePrefs() {
      var value = runtime.readPreferences();
      value.automaticUpdatesEnabled = el('automaticUpdatesEnabled').checked;
      value.updateChannel = el('updateChannel').value;
      value.ignoredVersion = null;
      runtime.writePreferences(value);
    }
    el('automaticUpdatesEnabled').addEventListener('change', savePrefs);
    el('updateChannel').addEventListener('change', savePrefs);
    button.addEventListener('click', function() {if(available) update(); else check(true);});
    if(el('updateNotes')) el('updateNotes').addEventListener('click', function(event) {
      event.preventDefault();
      if(!available) return;
      if(root.cep && root.cep.util) root.cep.util.openURLInDefaultBrowser(available.releaseNotesUrl);
      else root.open(available.releaseNotesUrl, '_blank');
    });
    setButton('Check for updates', false);
    if(!showPending()) setTimeout(function() {check(false);}, 1500);
  }
  root.SignaramaUpdaterUI = {init: init};
  document.addEventListener('DOMContentLoaded', init);
}(this));
