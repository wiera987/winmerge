// Optional WSH monitor for PCs with Windows Script Host and local WMI enabled.
var fs = new ActiveXObject("Scripting.FileSystemObject");
var sh = new ActiveXObject("WScript.Shell");
var dir = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") + "\\WinMergeOfficeDiagnostics";
if (!fs.FolderExists(dir)) fs.CreateFolder(dir);
var path = dir + "\\wmi-" + new Date().getTime() + ".tsv";
var wmi = GetObject("winmgmts:\\\\.\\root\\cimv2");
var seconds = WScript.Arguments.length ? Number(WScript.Arguments(0)) : 0;
var start = new Date().getTime(), previous = {}, first = true;
var query = "SELECT Name, ProcessId, CreationDate, SessionId, PrivatePageCount, HandleCount FROM Win32_Process WHERE " +
  "Name='EXCEL.EXE' OR Name='WINWORD.EXE' OR Name='POWERPNT.EXE' OR Name='VISIO.EXE'";
function writeLine(line) {
  var out = fs.OpenTextFile(path, 8, true, -1);
  try { out.WriteLine(line); } finally { out.Close(); }
}
writeLine("unix_ms\tevent\tname\tpid\tcreation_dmtf\tsession\tprivate_bytes\thandles");
WScript.Echo("Logging to " + path + " (Ctrl+C to stop)");
do {
  var seen = {}, key;
  var rows = new Enumerator(wmi.ExecQuery(query));
  var now = new Date().getTime();
  for (; !rows.atEnd(); rows.moveNext()) {
    var p = rows.item();
    key = p.ProcessId + "-" + p.CreationDate;
    seen[key] = [p.Name,p.ProcessId,p.CreationDate,p.SessionId,p.PrivatePageCount,p.HandleCount].join("\t");
    writeLine([now,first ? "BASELINE" : previous[key] ? "ALIVE" : "NEW",seen[key]].join("\t"));
  }
  for (key in previous) {
    if (!seen[key]) writeLine([now,"GONE",previous[key]].join("\t"));
  }
  if (first) writeLine(now + "\tREADY");
  previous = seen;
  first = false;
  WScript.Sleep(1000);
} while (!seconds || new Date().getTime() - start < seconds * 1000);
writeLine(new Date().getTime() + "\tSTOP");
