# Working on the panel

Double-click `Start Dev.cmd` in this folder (or run `npm run dev`) and leave it running. Each file you save is copied into the installed panel, which then reloads itself. Illustrator stays open. Close the window to stop it.

- The first time on a PC, restart Illustrator once. After that the panel reloads by itself.
- Reload with `SRHReload()` (`js/panel-reload.js`), never `location.reload()`: Illustrator only gives a panel Node on its first load, so after a plain reload it can't see saves, update itself or bend pictures.
- The reload waits while the panel is working, a live measure is on, colour changes haven't been applied, or a password is typed in.
- Only the files that ship with the panel are copied (`scripts/panel-files.js`, also used by the build). Saved settings and git folders in the installed copy are never touched, and a file is only deleted there if this put it there.
- A change to `CSXS/manifest.xml` needs Illustrator restarted.
- Switching branch switches the installed panel too.
- If the panel is installed in two places, say which: `npm run dev -- --to "folder"`.

`scripts/dev.js` does the copying. `js/dev-reload.js` does the reload, and does nothing on a PC where `npm run dev` has never been run.
