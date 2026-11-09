using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.Loader;
using System.Windows;
using FrameworkTextBlock = System.Windows.Controls.TextBlock;

public class WpfUiLoadContextTests
{
    private const string ChildVariable = "NUMDESTOOLS_WPF_ALC_PROBE_CHILD";

    [Fact]
    public void TextBlock_InitializesInThreeLoadContexts_WithSharedFrameworkWpf()
    {
        if (Environment.GetEnvironmentVariable(ChildVariable) == "1")
        {
            ProbeThreeContexts();
            return;
        }

        // WPF/BAML caches are process-global even when these assemblies are collectible.
        // Run the actual dependency probe in a fresh test process, not a separate thread.
        RunIsolatedProbe();
        Assert.DoesNotContain(
            AssemblyLoadContext.All,
            context =>
                context.Name?.StartsWith("WpfUi-regression-", StringComparison.Ordinal) == true
        );
        AssertDefaultTemplateUsesDefaultDependency();
    }

    private static void ProbeThreeContexts()
    {
        // Use the actual resolved product dependency, not a substitute or an assumed version.
        var path = Assembly.Load("Wpf.Ui").Location;
        ThemeLifetimeTests.OnSta(() =>
        {
            var contexts = new List<IsolatedUiContext>();
            var assemblies = new List<Assembly>();
            var properties = new List<(Type Control, DependencyProperty Property)>();
            var failures = new List<string>();
            var framework = typeof(FrameworkTextBlock);
            Assert.Same(
                AssemblyLoadContext.Default,
                AssemblyLoadContext.GetLoadContext(framework.Assembly)
            );

            try
            {
                for (var i = 0; i < 3; i++)
                {
                    var context = new IsolatedUiContext(path);
                    contexts.Add(context);
                    var assembly = context.LoadFromAssemblyPath(path);
                    Assert.DoesNotContain(
                        assemblies,
                        existing => ReferenceEquals(existing, assembly)
                    );
                    assemblies.Add(assembly);
                    Assert.Same(context, AssemblyLoadContext.GetLoadContext(assembly));
                    Assert.True(context.IsCollectible);
                    var control = assembly.GetType(
                        "Wpf.Ui.Controls.TextBlock",
                        throwOnError: true
                    )!;
                    Assert.Same(framework, control.BaseType);

                    try
                    {
                        // 4.3.0 registers against shared framework TextBlock and fails on reload.
                        // Keep earlier contexts alive: this checks initialization, not ALC collection.
                        RuntimeHelpers.RunClassConstructor(control.TypeHandle);
                        var field = control.GetField(
                            "FontTypographyProperty",
                            BindingFlags.Public | BindingFlags.Static
                        )!;
                        properties.Add((control, (DependencyProperty)field.GetValue(null)!));
                    }
                    catch (Exception error)
                    {
                        failures.Add($"ALC {i + 1}: {error}");
                    }
                }

                Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
                Assert.Equal(3, properties.Count);
                Assert.All(properties, item => Assert.Same(item.Control, item.Property.OwnerType));
            }
            finally
            {
                foreach (var context in contexts)
                    context.Unload();
                GC.KeepAlive(assemblies);
                GC.KeepAlive(contexts);
            }
        });
    }

    private static void RunIsolatedProbe()
    {
        var scratch = Environment.GetEnvironmentVariable("TMPDIR");
        Assert.False(string.IsNullOrWhiteSpace(scratch), "Explicit TMPDIR isolation is required.");
        var root = Path.Combine(scratch!, $"ndt-wpf-alc-{Guid.NewGuid():N}");
        Directory.CreateDirectory(root);
        var testName =
            $"{nameof(WpfUiLoadContextTests)}.{nameof(TextBlock_InitializesInThreeLoadContexts_WithSharedFrameworkWpf)}";
        var start = new ProcessStartInfo(
            Environment.GetEnvironmentVariable("DOTNET_HOST_PATH") ?? "dotnet"
        )
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            WorkingDirectory = root,
        };
        start.Environment[ChildVariable] = "1";
        start.Environment["DOTNET_PROCESSOR_COUNT"] = "2";
        start.ArgumentList.Add("vstest");
        start.ArgumentList.Add(typeof(WpfUiLoadContextTests).Assembly.Location);
        start.ArgumentList.Add($"/TestCaseFilter:FullyQualifiedName={testName}");
        start.ArgumentList.Add("/logger:trx;LogFileName=probe.trx");
        start.ArgumentList.Add($"/ResultsDirectory:{root}");
        using var process = Process.Start(start)!;
        process.PriorityClass = ProcessPriorityClass.BelowNormal;
        var stdout = process.StandardOutput.ReadToEndAsync();
        var stderr = process.StandardError.ReadToEndAsync();
        if (!process.WaitForExit(60_000))
        {
            process.Kill(entireProcessTree: true);
            process.WaitForExit();
            Assert.Fail($"Isolated WPF probe timed out: {root}");
        }
        var output = stdout.GetAwaiter().GetResult() + stderr.GetAwaiter().GetResult();
        File.WriteAllText(Path.Combine(root, "probe.log"), output);
        Assert.True(
            process.ExitCode == 0,
            $"Isolated WPF probe failed ({process.ExitCode}): {root}\n{output}"
        );
        var results = System.Xml.Linq.XDocument.Load(Path.Combine(root, "probe.trx"));
        var ns = results.Root!.Name.Namespace;
        var counters = results.Descendants(ns + "Counters").Single();
        Assert.Equal("1", (string?)counters.Attribute("total"));
        Assert.Equal("1", (string?)counters.Attribute("passed"));
        Assert.Equal("0", (string?)counters.Attribute("failed"));
        var result = results.Descendants(ns + "UnitTestResult").Single();
        Assert.Equal(testName, (string?)result.Attribute("testName"));
        Assert.Equal("Passed", (string?)result.Attribute("outcome"));
    }

    private static void AssertDefaultTemplateUsesDefaultDependency()
    {
        // Exercise the real compiled BAML/style connector, not loose XamlReader.Parse,
        // whose independent schema cache does not reproduce the typed template failure.
        new ImagePreviewMissingImageTests().TwoMetadataValues_KeepExplicitMissingCardAndFollowingCards();
    }

    private sealed class IsolatedUiContext(string path)
        : AssemblyLoadContext($"WpfUi-regression-{Guid.NewGuid():N}", isCollectible: true)
    {
        protected override Assembly? Load(AssemblyName name)
        {
            if (name.Name?.StartsWith("Wpf.Ui", StringComparison.Ordinal) == true)
            {
                var sibling = Path.Combine(Path.GetDirectoryName(path)!, name.Name + ".dll");
                if (File.Exists(sibling))
                    return LoadFromAssemblyPath(sibling);
            }

            return AssemblyLoadContext.Default.LoadFromAssemblyName(name);
        }
    }
}
