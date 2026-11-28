using System.Reflection;
using System.Runtime.InteropServices;
using NumDesTools.Scanner;

namespace NumDesTools.Tests;

// Only the owned scratch-test executable uses this entry; the real Scanner dispatch is unchanged.
internal static class RaceChild
{
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CreateHardLinkW(string name, string target, IntPtr security);

    public static int Main(string[] args)
    {
        System.Runtime.Loader.AssemblyLoadContext.Default.Resolving += (context, name) =>
        {
            var path = Path.Combine(AppContext.BaseDirectory, name.Name + ".dll");
            return File.Exists(path) ? context.LoadFromAssemblyPath(path) : null;
        };
        return Run(args).GetAwaiter().GetResult();
    }

    private static async Task<int> Run(string[] args)
    {
        if (args.Length == 2 && args[0] == "probe-writer-mutex")
        {
            string full = Path.GetFullPath(args[1]);
            if (OperatingSystem.IsWindows()) full = full.ToUpperInvariant();
            string hash = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(full)));
            using var mutex = new Mutex(false, (OperatingSystem.IsWindows() ? @"Global\" : "") + "NumDesTools.ActivityWriter." + hash);
            bool acquired;
            try { acquired = mutex.WaitOne(0); } catch (AbandonedMutexException) { acquired = true; }
            Console.WriteLine(acquired ? "MUTEX_AVAILABLE" : "MUTEX_HELD");
            if (acquired) mutex.ReleaseMutex();
            return 0;
        }
        if (args.Length == 2 && args[0] == "overwrite-shared")
        {
            byte[] data = File.ReadAllBytes(args[1] + ".source");
            using var target = new FileStream(args[1], FileMode.Create, FileAccess.Write, FileShare.ReadWrite);
            target.Write(data); target.Flush(true);
            Console.WriteLine("OVERWRITE_DONE");
            return 0;
        }
        if (args.Length == 2 && args[0] == "create-hardlink")
        {
            Console.WriteLine(CreateHardLinkW(args[1] + ".alias", args[1], IntPtr.Zero) ? "HARDLINK_CREATED" : "HARDLINK_REJECTED");
            return 0;
        }
        if (args.Length == 2 && args[0] == "replace-identical")
        {
            File.Move(args[1], args[1] + ".previous");
            File.Move(args[1] + ".incoming", args[1]);
            Console.WriteLine("REPLACEMENT_FINISHED");
            return 0;
        }
        if (args.Length == 2 && args[0] == "external-copy")
        {
            try { File.Copy(args[1] + ".outside", args[1], overwrite: true); Console.WriteLine("WRITER_WROTE"); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { Console.WriteLine("WRITER_REJECTED"); }
            return 0;
        }
        if (args.Length == 2 && args[0] == "interrupt-dispatch")
        {
            ActivityWriter.TestBoundary = (point, _) =>
            {
                if (point != "TxAfterPartialWrite") return;
                var persistence = typeof(ActivityWriter).Assembly.GetType("NumDesTools.Scanner.ActivityWriterPerformancePersistence")!;
                var changed = persistence.GetField("TestPartialWriteDiffers", BindingFlags.NonPublic | BindingFlags.Static)?.GetValue(null);
                if (changed is not true) throw new InvalidOperationException("transactional partial write was not confirmed different");
                Console.WriteLine("TX_HALF_WRITTEN_DIFFERENT");
                Console.Out.Flush();
                Thread.Sleep(60000);
            };
            var scanner = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.Program")!;
            var childDispatch = scanner.GetMethod("Dispatch", BindingFlags.NonPublic | BindingFlags.Static)!;
            return await (Task<int>)childDispatch.Invoke(null, [new[] { "--write-activity", args[1], "--non-interactive" }, false, (Func<bool, bool>)(_ => true)])!;
        }
        if (args.Length == 2 && args[0] == "save-external")
        {
            OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
            using var package = new OfficeOpenXml.ExcelPackage(new FileInfo(args[1]));
            package.Workbook.Worksheets[0].Cells[5, 3].Value = "saved-by-other-process";
            package.Save();
            Console.WriteLine("EXTERNAL_SAVE_OK");
            return 0;
        }
        if (args.Length != 1) return 99;
        var program = typeof(GitUserAuth).Assembly.GetType("NumDesTools.Scanner.Program")!;
        var dispatch = program.GetMethod("Dispatch", BindingFlags.NonPublic | BindingFlags.Static)!;
        return await (Task<int>)dispatch.Invoke(null, [new[] { "--write-activity", args[0], "--non-interactive" }, false, (Func<bool, bool>)(_ => true)])!;
    }
}
