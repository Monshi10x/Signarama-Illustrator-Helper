// Reloads the panel after npm run dev (scripts/dev.js) copies new files into it.
// Only does anything where that has been run: it leaves a .dev-sync.json here.
(function(root) {
  'use strict';
  const LOOK_MS = 500;
  const QUIET_LOOKS = 2;

  function el(id) {return document.getElementById(id);}

  // A reload mid-job would lose it, so wait for all of these to be over.
  function isBusy() {
    const isOn = (id, test) => {const node = el(id); return !!(node && test(node));};
    return !root.SRHPanel || root.SRHPanel.isBusy() ||
      isOn('btnLiveMeasure', node => node.getAttribute('aria-pressed') === 'true') ||
      isOn('btnRunPreflight', node => node.disabled) ||
      isOn('btnPublishSave', node => node.disabled) ||
      isOn('updateProgress', node => !node.classList.contains('hidden')) ||
      Array.prototype.some.call(document.querySelectorAll('input[type="password"]'), node => node.value);
  }

  function start() {
    let fs, file, folder;
    try {
      fs = require('fs');
      folder = require('path').resolve(new CSInterface().getSystemPath(SystemPath.EXTENSION));
      file = require('path').join(folder, '.dev-sync.json');
      if(!fs.existsSync(file)) return;
    } catch(_error) {return;}

    let requests = 0;
    const send = root.fetch;
    root.fetch = function() {
      requests++;
      const reply = send.apply(this, arguments);
      const done = () => {requests--;};
      reply.then(done, done);
      return reply;
    };

    function changedAt() {
      try {return fs.statSync(file).mtimeMs;} catch(_error) {return 0;}
    }
    const loadedAt = changedAt();
    let quiet = 0;
    const timer = setInterval(() => {
      const now = changedAt();
      if(!now || now === loadedAt) return;
      quiet = (requests || isBusy()) ? 0 : quiet + 1;
      if(quiet < QUIET_LOOKS) return;
      clearInterval(timer);
      // Node keeps loaded modules through a reload, so forget the panel's own.
      Object.keys(require.cache || {}).forEach((key) => {if(key.indexOf(folder) === 0) delete require.cache[key];});
      root.location.reload();
    }, LOOK_MS);
  }
  start();
})(window);
