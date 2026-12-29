// SRHReload(): loads the panel again from disk, for js/dev-reload.js and for the
// end of an update.
//
// Not location.reload(): Illustrator only gives a panel Node (require, for files) on
// its first load, and a page loaded after that never gets it back. So this page
// stays, emptied, and the panel runs in a frame inside it that borrows its Node.
(function(root) {
  'use strict';
  const FRAME_START = '<script>(function(given) {Object.keys(given).forEach(function(name) {if(typeof window[name] === "undefined") window[name] = given[name];});})(parent.SRHFrameHost.given);</script>';
  const PAGE = '<!doctype html><meta charset="utf-8"><title>Signarama Helper</title>' +
    '<style>html,body{margin:0;height:100%;overflow:hidden;background:#0c0c0d}iframe{display:block;border:0;width:100%;height:100%}</style><body></body>';

  function withStart(html) {
    if(!/<head>/i.test(html)) throw new Error('index.html has no <head>.');
    return html.replace(/<head>/i, match => match + FRAME_START);
  }

  // The names are looked up bare: they needn't be properties of window.
  function givenByIllustrator() {
    const given = {};
    if(typeof require !== 'undefined') given.require = require;
    if(typeof process !== 'undefined') given.process = process;
    if(typeof Buffer !== 'undefined') given.Buffer = Buffer;
    if(typeof module !== 'undefined') given.module = module;
    if(typeof cep !== 'undefined') given.cep = cep;
    if(root.__adobe_cep__) given.__adobe_cep__ = root.__adobe_cep__;
    return given;
  }

  function becomeHost(folder) {
    const given = givenByIllustrator();
    const fs = given.require('fs'), page = given.require('path').join(folder, 'index.html');
    const host = {
      given: given,
      load() {
        const html = withStart(fs.readFileSync(page, 'utf8'));
        // Node keeps loaded modules, so forget the panel's own.
        const cache = given.require.cache || {};
        Object.keys(cache).forEach((key) => {if(key.indexOf(folder) === 0) delete cache[key];});
        const frame = root.document.createElement('iframe');
        frame.srcdoc = html;
        root.document.body.textContent = '';
        root.document.body.appendChild(frame);
        frame.focus();
      }
    };
    withStart(fs.readFileSync(page, 'utf8'));
    // From here the old panel is gone. Let it tidy up, then drop its timers and listeners.
    ['beforeunload', 'unload'].forEach(name => root.dispatchEvent(new Event(name)));
    for(let id = root.setTimeout(() => {}, 0); id > 0; id--) {root.clearTimeout(id); root.clearInterval(id);}
    root.document.open();
    root.document.write(PAGE);
    root.document.close();
    root.SRHFrameHost = host;
    return host;
  }

  root.SRHReload = function() {
    try {
      const inFrame = root.parent !== root && root.parent.SRHFrameHost;
      if(inFrame) {
        // Run by the page outside, because this one is about to go.
        root.parent.setTimeout(inFrame.load, 0);
        return;
      }
      if(typeof require !== 'function') throw new Error('No Node.');
      const folder = require('path').resolve(new CSInterface().getSystemPath(SystemPath.EXTENSION));
      becomeHost(folder).load();
    } catch(_error) {root.location.reload();}
  };
})(window);
