// Scripts tab, "Publish a script": sends a script to GitHub so everyone gets it
// with their next update. The logic is in github-scripts.js.
(function(root) {
  'use strict';
  const NEW_KEY_URL = 'https://github.com/settings/personal-access-tokens/new';
  function el(id) {return document.getElementById(id);}

  function init() {
    if(!el('publishCard')) return;
    let api = null, extensionPath = '', chosen = null, busy = false, confirming = '';

    function say(text, tone) {
      const node = el('publishStatus');
      node.textContent = text || '';
      node.setAttribute('data-tone', tone || '');
    }
    function show(id, on) {el(id).classList.toggle('hidden', !on);}
    function setBusy(on, label) {
      busy = on;
      el('btnPublishScript').disabled = on;
      el('btnPublishSave').disabled = on;
      el('btnPublishConfirm').disabled = on;
      if(on) say(label);
    }
    function resetConfirm() {
      if(confirming) say('');
      confirming = '';
      show('publishConfirm', false);
      show('btnPublishScript', true);
    }
    function showSetUp(on) {
      show('publishSetup', on);
      show('publishForm', !on);
      show('btnPublishCancelSetup', on && api && api.isSetUp());
    }
    try {
      const path = require('path');
      extensionPath = new CSInterface().getSystemPath(SystemPath.EXTENSION);
      api = require(path.join(extensionPath, 'js', 'publish', 'github-scripts.js')).create();
    } catch(error) {
      el('btnPublishScript').disabled = true;
      say('Publishing is not available in this copy of the panel.', 'bad');
      return;
    }
    showSetUp(false);
    resetConfirm();

    function source() {
      if(document.querySelector('input[name="publishSource"]:checked').value === 'file') return chosen ? chosen.text : '';
      return el('scriptCode').value;
    }
    function updateSource() {
      const fromFile = document.querySelector('input[name="publishSource"]:checked').value === 'file';
      show('publishFileRow', fromFile);
      resetConfirm();
    }
    Array.prototype.forEach.call(document.querySelectorAll('input[name="publishSource"]'), (input) => input.addEventListener('change', updateSource));
    updateSource();
    el('btnPublishChoose').addEventListener('click', () => el('publishFile').click());
    el('publishFile').addEventListener('change', () => {
      const file = el('publishFile').files[0];
      if(!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        chosen = {name: file.name, text: String(reader.result || '')};
        el('publishFileName').textContent = file.name;
        el('publishName').value = file.name;
        resetConfirm();
        say('');
      };
      reader.onerror = () => say('That file could not be read.', 'bad');
      reader.readAsText(file);
      el('publishFile').value = '';
    });
    el('publishName').addEventListener('input', resetConfirm);

    function saveLocally(name, text) {
      try {
        const path = require('path');
        require('fs').writeFileSync(path.join(extensionPath, 'jsx', 'scripts', name), text);
        el('btnRefreshScripts').click();
      } catch(_error) { /* It arrives with the next update instead. */ }
    }
    async function publish() {
      if(busy) return;
      if(!api.isSetUp()) {showSetUp(true); say('First, set up publishing on this computer. It only takes one go.'); return;}
      const text = source(), name = el('publishName').value, password = el('publishPassword').value;
      if(!text.trim()) return say(document.querySelector('input[name="publishSource"]:checked').value === 'file' ? 'Choose a script file first.' : 'Paste the script into “Run pasted code” first.', 'bad');
      if(!name.trim()) return say('Give the script a name.', 'bad');
      if(!password) return say('Enter the publishing password.', 'bad');
      const key = name + '\n' + text;
      setBusy(true, 'Publishing…');
      // The password check takes a moment, so let the text above appear first.
      await new Promise((resolve) => setTimeout(resolve, 40));
      try {
        const result = await api.publish({name: name, source: text, password: password, confirmed: confirming === key});
        if(result.status === 'confirm') {
          confirming = key;
          el('btnPublishConfirm').textContent = result.exists ? 'Overwrite' : 'Publish anyway';
          show('publishConfirm', true);
          show('btnPublishScript', false);
          say((result.warning ? result.warning + ' ' : '') + (result.exists ? '“' + result.name + '” already exists. Do you want to overwrite it?' : 'Do you want to publish it anyway?'), 'warn');
          setBusy(false);
          el('btnPublishCancel').focus();
        } else {
          resetConfirm();
          el('publishPassword').value = '';
          say(result.status === 'unchanged'
            ? '“' + result.name + '” is already published exactly like this.'
            : '“' + result.name + '” is published. A new version is being built, and everyone gets the script with it in a few minutes.', 'good');
          saveLocally(result.name, text);
        }
      } catch(error) {
        resetConfirm();
        if(error.code === 'PASSWORD_WRONG') el('publishPassword').value = '';
        say(error.message, 'bad');
      } finally {setBusy(false);}
    }
    async function save() {
      if(busy) return;
      const password = el('publishNewPassword').value;
      if(password !== el('publishNewPassword2').value) return say('The two passwords are different.', 'bad');
      setBusy(true, 'Checking the key with GitHub…');
      await new Promise((resolve) => setTimeout(resolve, 40));
      try {
        await api.setUp(el('publishToken').value, password);
        ['publishToken', 'publishNewPassword', 'publishNewPassword2'].forEach((id) => {el(id).value = '';});
        showSetUp(false);
        say('Ready. This computer can now publish with your password.', 'good');
      } catch(error) {say(error.message, 'bad');} finally {setBusy(false);}
    }
    el('btnPublishScript').addEventListener('click', publish);
    el('btnPublishConfirm').addEventListener('click', publish);
    el('btnPublishCancel').addEventListener('click', resetConfirm);
    el('btnPublishSave').addEventListener('click', save);
    el('btnPublishSetup').addEventListener('click', () => {showSetUp(true); say('');});
    el('btnPublishCancelSetup').addEventListener('click', () => {showSetUp(false); say('');});
    el('publishKeyLink').addEventListener('click', (event) => {
      event.preventDefault();
      if(root.cep && root.cep.util) root.cep.util.openURLInDefaultBrowser(NEW_KEY_URL);
      else root.open(NEW_KEY_URL, '_blank');
    });
  }
  document.addEventListener('DOMContentLoaded', init);
}(this));
