-- BEAR Keynote Tools 3.0 hotkeys (Hammerspoon, optional)
-- Active only while Keynote is the front app. In a re-inspection report
-- (from the prep file) 1-5 do the re-inspection versions.
--   ctrl+alt+1  Organize all pages (put photos in order)
--   ctrl+alt+2  Organize this page (put photos in order / place new photos)
--   ctrl+alt+3  Organize this page (keep my photo order / snap to grid)
--   ctrl+alt+4  Condense pages
--   ctrl+alt+5  Organize all pages, keeping my photo order (Kurt's way)
-- Install: copy this file to ~/.hammerspoon/ and add  require("bear_keynote")
-- to ~/.hammerspoon/init.lua, then Reload Config.

local M = {}

-- First copy of the program that exists wins: the shared one in Dropbox.
local ENGINE = "/Program Files/BEAR Keynote Tools engine.scpt"
local candidates = {
  os.getenv("HOME") .. "/Library/CloudStorage/Dropbox-BEAREngineering/CA Completed Inspections/BEAR Keynote Tools" .. ENGINE,
  os.getenv("HOME") .. "/Applications/BEAR Keynote Tools" .. ENGINE,
  os.getenv("HOME") .. "/Desktop/BEAR Keynote Tools" .. ENGINE,
}

local function scriptPath()
  for _, p in ipairs(candidates) do
    if hs.fs.attributes(p) then return p end
  end
  return nil
end

local running = nil

local function run(program, label)
  if running and running:isRunning() then
    hs.alert.show("Keynote Tools is still running")
    return
  end
  local path = scriptPath()
  if not path then
    hs.alert.show("BEAR Keynote Tools program file not found (Dropbox > CA Completed Inspections > BEAR Keynote Tools)")
    return
  end
  hs.alert.show("Keynote Tools: " .. label)
  running = hs.task.new("/usr/bin/osascript", function(code, out, err)
    if code ~= 0 then
      hs.alert.show("Keynote Tools stopped: " .. (err or ""):gsub("%s+$", ""), 6)
    end
  end, {
    -- load the program rather than run the file, so osascript never saves
    -- anything back into the shared copy in Dropbox
    "-e", "on run argv",
    "-e", "set E to load script (POSIX file (item 1 of argv))",
    "-e", "return E's cli_main(rest of argv)",
    "-e", "end run",
    path, program,
  })
  running:start()
end

local keys = {
  { "1", "organize-all", "Organize all pages" },
  { "2", "fix-slide", "Organize this page" },
  { "3", "fix-slide-keep", "Organize this page (keep order)" },
  { "4", "condense", "Condense pages" },
  { "5", "organize-all-keep", "Organize all pages (keep order)" },
}

local hotkeys = {}
for _, k in ipairs(keys) do
  table.insert(hotkeys, hs.hotkey.new({ "ctrl", "alt" }, k[1], function() run(k[2], k[3]) end))
end

local function setEnabled(on)
  for _, h in ipairs(hotkeys) do
    if on then h:enable() else h:disable() end
  end
end

M.watcher = hs.application.watcher.new(function(name, event, app)
  if event == hs.application.watcher.activated then
    setEnabled(app and app:bundleID() == "com.apple.iWork.Keynote")
  end
end)
M.watcher:start()

local front = hs.application.frontmostApplication()
setEnabled(front and front:bundleID() == "com.apple.iWork.Keynote")

return M
