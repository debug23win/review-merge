using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using DesktopUpdates;
class UpdatesTest {
    static void ExpectFailure(Action action){try{action();}catch(InvalidDataException){return;}throw new Exception("Invalid package accepted");}
    static int Main(string[] args){
        if(args.Length==1&&args[0]=="--old-instance") {
            Thread.Sleep(45000);
            return 0;
        }
        if(Path.GetFileName(typeof(UpdatesTest).Assembly.Location)==AppInfo.Executable) {
            File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"started.txt"),"started");
            return 0;
        }
        string root=Path.Combine(Path.GetTempPath(),"review-update-test-"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(root);
        string digest=new string('a',64);
        string json="{\"tag_name\":\"v1.2.3\",\"draft\":false,\"prerelease\":false,\"assets\":[{\"name\":\""+AppInfo.Asset+"\",\"browser_download_url\":\"https://github.com/"+AppInfo.Repository+"/releases/download/v1.2.3/"+AppInfo.Asset+"\",\"size\":100,\"digest\":\"sha256:"+digest+"\"}]}";
        if(Updates.ParseRelease(json).Version!=new Version(1,2,3))throw new Exception("Release version incorrect");
        if(Updates.ParseRelease(json.Replace("\"prerelease\":false","\"prerelease\":true"))!=null)throw new Exception("Prerelease accepted");
        ExpectFailure(()=>Updates.ParseRelease(json.Replace("sha256:"+digest,"")));
        ExpectFailure(()=>Updates.ParseRelease(json.Replace("https://github.com/","https://example.invalid/")));
        string file=Path.Combine(root,"bytes");File.WriteAllText(file,"fixture",Encoding.UTF8);string hash;
        using(var h=SHA256.Create())using(var f=File.OpenRead(file))hash=BitConverter.ToString(h.ComputeHash(f)).Replace("-","");
        Updates.Verify(file,hash);ExpectFailure(()=>Updates.Verify(file,new string('0',64)));
        string zip=Path.Combine(root,"valid.zip");using(var f=File.Create(zip))using(var z=new ZipArchive(f,ZipArchiveMode.Create)){using(var w=new StreamWriter(z.CreateEntry(AppInfo.Executable).Open()))w.Write("fixture");if(AppInfo.UpdateFiles.Length>2)using(var w=new StreamWriter(z.CreateEntry("Recognize.ps1").Open()))w.Write("fixture");using(var w=new StreamWriter(z.CreateEntry("user-data.xlsx").Open()))w.Write("must not install");}
        string stage=Path.Combine(root,"stage");Updates.Extract(zip,stage);if(File.Exists(Path.Combine(stage,"user-data.xlsx")))throw new Exception("Unexpected data installed");
        string bad=Path.Combine(root,"bad.zip");using(var f=File.Create(bad))using(var z=new ZipArchive(f,ZipArchiveMode.Create))using(var w=new StreamWriter(z.CreateEntry("../escape.exe").Open()))w.Write("bad");
        ExpectFailure(()=>Updates.Extract(bad,Path.Combine(root,"bad-stage")));
        // Download: a failed attempt leaves no folder in the cache, folders older than an hour are removed, a recent one is kept.
        string cache=Path.Combine(root,"cache"),old=Path.Combine(cache,"old"),recent=Path.Combine(cache,"recent");Directory.CreateDirectory(old);Directory.CreateDirectory(recent);
        File.WriteAllText(Path.Combine(old,"package.zip"),"old");Directory.SetLastWriteTimeUtc(old,DateTime.UtcNow.AddDays(-2));
        string good=Path.Combine(root,"good.zip");using(var f=File.Create(good))using(var z=new ZipArchive(f,ZipArchiveMode.Create))z.CreateEntryFromFile(typeof(UpdatesTest).Assembly.Location,AppInfo.Executable);
        byte[] package=File.ReadAllBytes(good);string packageHash;using(var h=SHA256.Create())packageHash=BitConverter.ToString(h.ComputeHash(package)).Replace("-","");
        var version=typeof(UpdatesTest).Assembly.GetName().Version;var release=new ReleaseInfo{Version=new Version(version.Major,version.Minor,version.Build),Url="test",Digest=packageHash,Size=package.Length};
        Func<string[]> folders=()=>Directory.GetDirectories(cache).Select(Path.GetFileName).OrderBy(n=>n).ToArray();
        ExpectFailure(()=>Updates.Download(new ReleaseInfo{Version=release.Version,Url="test",Digest=new string('0',64),Size=package.Length},cache,()=>new MemoryStream(package)));
        if(!folders().SequenceEqual(new[]{"recent"}))throw new Exception("Cache after a bad hash: "+string.Join(",",folders()));
        ExpectFailure(()=>Updates.Download(new ReleaseInfo{Version=release.Version,Url="test",Digest=packageHash,Size=package.Length+1},cache,()=>new MemoryStream(package)));
        ExpectFailure(()=>Updates.Download(new ReleaseInfo{Version=new Version(version.Major+1,0,0),Url="test",Digest=packageHash,Size=package.Length},cache,()=>new MemoryStream(package)));
        if(!folders().SequenceEqual(new[]{"recent"}))throw new Exception("Cache after failed downloads: "+string.Join(",",folders()));
        string staged=Updates.Download(release,cache,()=>new MemoryStream(package));
        if(!File.Exists(Path.Combine(staged,AppInfo.Executable))||folders().Length!=2||!folders().Contains("recent"))throw new Exception("Cache after a good download: "+string.Join(",",folders()));
        if(args.Length==1)CheckInstallation(args[0],root,staged);
        Console.WriteLine("Update tests passed: stable version, host, digest, checksum, allowlist, ZIP paths and the download cache");return 0;
    }

    static void CheckInstallation(string application,string root,string staged) {
        string destination=Path.Combine(root,"установленная версия");
        Directory.CreateDirectory(destination);
        string installed=Path.Combine(destination,AppInfo.Executable);
        File.WriteAllText(installed,"previous version");
        File.WriteAllText(Path.Combine(destination,"README.md"),"previous README");
        File.WriteAllText(Path.Combine(staged,"README.md"),"updated README");
        var oldInstance=new ProcessStartInfo(typeof(UpdatesTest).Assembly.Location,"--old-instance"){UseShellExecute=false};
        using(var old=Process.Start(oldInstance)) {
            try {
                string arguments="--apply-update "+old.Id+" \""+destination+"\" \""+staged+"\"";
                using(var installer=Process.Start(new ProcessStartInfo(application,arguments){UseShellExecute=false})) {
                    try {
                        WaitUntil(()=>{
                            installer.Refresh();
                            return installer.MainWindowHandle!=IntPtr.Zero&&installer.MainWindowTitle=="Обновление — Свод проверки";
                        },"The update window was not shown");
                        if(File.ReadAllText(installed)!="previous version")throw new Exception("Installation began before the old instance closed");
                        old.Kill();
                        if(!installer.WaitForExit(15000)||installer.ExitCode!=0)throw new Exception("Visible installation did not complete");
                        WaitUntil(()=>File.Exists(Path.Combine(destination,"started.txt")),"The installed executable was not restarted");
                        string backup=Directory.GetDirectories(destination,".update-backup-*").Single();
                        if(File.ReadAllText(Path.Combine(backup,AppInfo.Executable))!="previous version"||
                            File.ReadAllText(Path.Combine(backup,"README.md"))!="previous README"||
                            File.ReadAllText(Path.Combine(destination,"README.md"))!="updated README")
                            throw new Exception("The installation did not retain the backup or copy the updated files");
                    } finally { if(!installer.HasExited)installer.Kill(); }
                }
            } finally { if(!old.HasExited)old.Kill(); }
        }
        Console.WriteLine("Visible update test passed: update window, backup, installation and restart");
    }

    static void WaitUntil(Func<bool> condition,string error) {
        var deadline=DateTime.UtcNow.AddSeconds(12);
        do {
            if(condition())return;
            Thread.Sleep(50);
        }while(DateTime.UtcNow<deadline);
        throw new Exception(error);
    }
}
