-- Keynote Tools 3.0 hotkeys (Hammerspoon)
-- Active only while Keynote is the front app.
--   ctrl+alt+1  Organize All Slides (with arrows)
--   ctrl+alt+2  Fix This Slide (reset photo order, with arrows)
--   ctrl+alt+3  Fix This Slide (keep photo order, no arrows)
--   ctrl+alt+4  Condense Slides
--   ctrl+alt+5  Front Pages (cover, intro, conclusion)
-- Install: copy this file to ~/.hammerspoon/ and add  require("bear_keynote")
-- to ~/.hammerspoon/init.lua, then Reload Config.

local M = {}

-- First copy of the script that exists wins.
local candidates = {
  os.getenv("HOME") .. "/Desktop/Keynote Tools 3.0.scpt",
  os.getenv("HOME") .. "/Library/Application Support/BEAR Keynote Tools/Keynote Tools 3.0.scpt",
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
    hs.alert.show("Keynote Tools 3.0.scpt not found on the Desktop")
    return
  end
  hs.alert.show("Keynote Tools: " .. label)
  running = hs.task.new("/usr/bin/osascript", function(code, out, err)
    if code ~= 0 then
      hs.alert.show("Keynote Tools stopped: " .. (err or ""):gsub("%s+$", ""), 6)
    end
  end, { path, program })
  running:start()
end

local keys = {
  { "1", "organize-all", "Organize All Slides" },
  { "2", "fix-slide", "Fix This Slide" },
  { "3", "fix-slide-keep", "Fix This Slide (keep order)" },
  { "4", "condense", "Condense Slides" },
  { "5", "front-pages", "Front Pages" },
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
