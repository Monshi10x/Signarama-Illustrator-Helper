// Tells the panel when the left mouse button goes down and up anywhere on screen.
// Illustrator doesn't report this to a panel, and the line being drawn already
// exists and is selected while the mouse is still down. Any script change in the
// middle of a drag leaves a stray line behind, so live measures wait for the
// release. Windows only; it runs hidden, and ends with stop() or with the panel.
(function(root, factory) {
  const api = factory();
  if(typeof module === 'object' && module.exports) module.exports = api;
  if(root) root.MouseWatch = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function() {
  function buildScript(parentId) {
    return [
      '$ErrorActionPreference="Stop"',
      'Add-Type -AssemblyName System.Windows.Forms',
      '$parent=Get-Process -Id ' + Number(parentId),
      '$was=-1',
      'while(-not $parent.HasExited){' +
        '$now=[int](([System.Windows.Forms.Control]::MouseButtons -band 1048576) -ne 0);' +
        'if($now -ne $was){[Console]::Out.WriteLine($now);[Console]::Out.Flush();$was=$now};' +
        'Start-Sleep -Milliseconds 15}'
    ].join(';');
  }

  // onReady(works) is called once. onChange(isDown) follows for each press and
  // release, and onLost() if the watcher ends by itself.
  function start(options) {
    let child = null;
    let isReady = false;
    let isEnded = false;
    let pending = '';
    let timer = null;
    function ready(works) {
      isReady = true;
      clearTimeout(timer);
      options.onReady(works);
    }
    function kill() {
      try {if(child) child.kill();} catch(_eKill) { }
    }
    function fail() {
      if(isEnded) return;
      isEnded = true;
      kill();
      if(isReady) options.onLost();
      else ready(false);
    }
    timer = setTimeout(fail, options.timeout || 5000);
    try {
      child = options.spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', buildScript(options.parentId)], {windowsHide: true, stdio: ['ignore', 'pipe', 'ignore']});
      child.on('error', fail);
      child.on('exit', fail);
      child.stdout.on('data', (data) => {
        const lines = (pending + data).split(/\r?\n/);
        pending = lines.pop();
        lines.forEach((line) => {
          if(isEnded || !/^[01]$/.test(line)) return;
          if(!isReady) ready(true);
          options.onChange(line === '1');
        });
      });
    } catch(_eSpawn) {setTimeout(fail, 0);}
    return {
      stop() {
        isEnded = true;
        clearTimeout(timer);
        kill();
      }
    };
  }

  return {start: start, buildScript: buildScript};
});
