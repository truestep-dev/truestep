/// Checks that the lock assignment of the journal means the same on Linux and Windows (two real processes):
///   owner  opens the file FileShare.ReadWrite ||| Delete and keeps it     (Linux: flock LOCK_SH; Windows: share mode)
///   probe  opens it FileShare.None                                       (Linux: LOCK_EX|LOCK_NB; fails while an owner lives)
///   reader opens it FileShare.ReadWrite ||| Delete                       (compatible with the owner)
/// Run: `dotnet run --project flow/servers/Truestep.Flow.LockProbe` (exit code 0 = every check passed).
module Truestep.Flow.LockProbe

open System
open System.IO
open System.Diagnostics
open System.Threading

let shareAll = FileShare.ReadWrite ||| FileShare.Delete

let openWith (path: string) (mode: FileMode) (access: FileAccess) (share: FileShare) =
    new FileStream(path, mode, access, share, 0)

/// true = opened (and closed again); false = refused with a sharing violation.
let canOpen path access share =
    try (use _ = openWith path FileMode.Open access share in true)
    with :? IOException as e when not (e :? FileNotFoundException) && not (e :? DirectoryNotFoundException) -> false

let startOwner (path: string) (env: (string * string) list) =
    let psi = ProcessStartInfo(Environment.ProcessPath, $"\"{Reflection.Assembly.GetEntryAssembly().Location}\" owner \"{path}\"")
    psi.RedirectStandardOutput <- true
    psi.RedirectStandardInput <- true
    psi.UseShellExecute <- false
    for (k, v) in env do psi.Environment[k] <- v
    let p = Process.Start psi
    if p.StandardOutput.ReadLine() <> "READY" then failwith "owner did not start"
    p

let killAndWait (p: Process) =
    p.Kill()
    p.WaitForExit()

let mutable failures = 0
let check (name: string) (ok: bool) =
    if not ok then failures <- failures + 1
    printfn "%s  %s" (if ok then "PASS" else "FAIL") name

let selftest () =
    let dir = Path.Combine(Path.GetTempPath(), "lockprobe-" + Guid.NewGuid().ToString("N"))
    Directory.CreateDirectory dir |> ignore
    printfn "os=%s  dotnet=%O  DISABLEFILELOCKING=%s" (Runtime.InteropServices.RuntimeInformation.OSDescription) Environment.Version
        (match Environment.GetEnvironmentVariable "DOTNET_SYSTEM_IO_DISABLEFILELOCKING" with null -> "(unset)" | v -> v)
    try
        let f = Path.Combine(dir, "seg.jsonl")
        let owner = startOwner f []
        check "owner alive: probe (None) is refused" (not (canOpen f FileAccess.Read FileShare.None))
        check "owner alive: probe (None, ReadWrite access) is refused" (not (canOpen f FileAccess.ReadWrite FileShare.None))
        check "owner alive: reader (ReadWrite|Delete) is allowed" (canOpen f FileAccess.Read shareAll)
        (use r1 = openWith f FileMode.Open FileAccess.Read shareAll
         check "owner + reader alive: a second reader is allowed" (canOpen f FileAccess.Read shareAll)
         check "owner + reader alive: probe is refused" (not (canOpen f FileAccess.Read FileShare.None)))
        // exec lock file: the owner holds it "shared"; a second shared holder (compaction opens the same file) is fine.
        let e = Path.Combine(dir, "seg.exec")
        (use _ = openWith e FileMode.OpenOrCreate FileAccess.ReadWrite shareAll
         check "exec: two shared holders coexist" (canOpen e FileAccess.ReadWrite shareAll)
         check "exec: a probe is refused while a shared holder lives" (not (canOpen e FileAccess.Read FileShare.None)))
        check "exec: a probe succeeds when the holders are gone" (canOpen e FileAccess.Read FileShare.None)
        // rename / delete of a file that the owner holds (tmp -> final name happens while the segment is open)
        let moved = Path.Combine(dir, "seg-moved.jsonl")
        let t = Path.Combine(dir, "tmp.jsonl")
        (use _ = openWith t FileMode.CreateNew FileAccess.Write shareAll
         File.Move(t, moved, true)
         check "rename of a file held with Delete share works" (File.Exists moved && not (File.Exists t)))
        // While a probe holds the file exclusively nobody else can read or own it.
        killAndWait owner
        check "owner killed: probe (None) succeeds" (canOpen f FileAccess.Read FileShare.None)
        (use p = openWith f FileMode.Open FileAccess.Read FileShare.None
         check "probe held: reader is refused" (not (canOpen f FileAccess.Read shareAll))
         check "probe held: a second probe is refused" (not (canOpen f FileAccess.Read FileShare.None))
         check "probe held: a would-be owner is refused" (not (canOpen f FileAccess.ReadWrite shareAll)))
        // the directory lock: acquire = open None, release = close
        let l = Path.Combine(dir, "journal.lock")
        (use _ = openWith l FileMode.OpenOrCreate FileAccess.ReadWrite FileShare.None
         check "dir lock: held -> a second acquire is refused" (not (canOpen l FileAccess.ReadWrite FileShare.None)))
        check "dir lock: released on close" (canOpen l FileAccess.ReadWrite FileShare.None)
        // publication without overwrite: of two racers one wins
        let target = Path.Combine(dir, "journal-id")
        let wins = ref 0
        let ts =
            [ for i in 1 .. 8 ->
                Thread(fun () ->
                    let tmp = Path.Combine(dir, $"tmp-{i}")
                    File.WriteAllText(tmp, string i)
                    try File.Move(tmp, target, false); Interlocked.Increment wins |> ignore
                    with :? IOException -> File.Delete tmp) ]
        for t in ts do t.Start()
        for t in ts do t.Join()
        // Not a pass/fail check: on Linux .NET tests for the target and then renames, so racers can overwrite each other.
        // The journal therefore never relies on it for mutual exclusion (the callers hold a lock; see Fio.publishIfAbsent).
        printfn "INFO  File.Move(overwrite=false): %d of 8 racers think they won (1 = atomic)" wins.Value
        check "File.Move(overwrite=false): at least one racer wins and the target exists" (wins.Value >= 1 && File.Exists target)
        check "File.Move(overwrite=false): refuses when the target already exists (no race)" (try File.Move(target, Path.Combine(dir, "x"), false); File.Move(Path.Combine(dir, "x"), target, false); File.WriteAllText(Path.Combine(dir, "y"), "y"); File.Move(Path.Combine(dir, "y"), target, false); false with :? IOException -> true)
        // With file locking switched off in .NET the lock means nothing: the journal must refuse to start.
        if not (OperatingSystem.IsWindows()) then
            let g = Path.Combine(dir, "off.jsonl")
            let o2 = startOwner g [ "DOTNET_SYSTEM_IO_DISABLEFILELOCKING", "1" ]
            let probeWorks = canOpen g FileAccess.Read FileShare.None
            check "DOTNET_SYSTEM_IO_DISABLEFILELOCKING=1: the probe cannot see a live owner (so the journal must refuse this)" probeWorks
            killAndWait o2
    finally
        try Directory.Delete(dir, true) with _ -> ()
    printfn "%s" (if failures = 0 then "ALL PASSED" else sprintf "%d FAILED" failures)
    if failures = 0 then 0 else 1

[<EntryPoint>]
let main argv =
    match argv with
    // the last two arguments (the apphost may or may not be given the dll path first)
    | a when a.Length >= 2 && a[a.Length - 2] = "owner" ->
        let path = a[a.Length - 1]
        use _seg = openWith path FileMode.OpenOrCreate FileAccess.ReadWrite shareAll
        printfn "READY"
        Console.Out.Flush()
        Thread.Sleep Timeout.Infinite
        0
    | _ -> selftest ()
