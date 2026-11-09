using System.Reflection;
using System.Reflection.Emit;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using NumDesTools.UI;

public sealed class ImagePreviewMissingImageTests
{
    [Fact]
    public void TwoMetadataValues_KeepExplicitMissingCardAndFollowingCards()
    {
        OnSta(() =>
        {
            using var fixture = new PreviewFixture();
            var normalPath = fixture.Png("normal.png");
            // This is FindResourceFile's actual missing-PNG shape, not a guessed path.
            var input = new Dictionary<string, List<string>>
            {
                ["567890"] = ["MISSING-PNG-NEGATIVE-ONLY", "not-present"],
                ["234567"] = ["PRIMARY-ONLY", "primary", normalPath],
            };
            var control = new ImagePreviewControl(input);
            try
            {
                Assert.Equal(["567890", "234567"], control.ImageItems.Select(item => item.DataId));
                var missing = control.ImageItems[0];
                Assert.Equal("MISSING-PNG-NEGATIVE-ONLY", missing.ImageContent);
                Assert.Equal("not-present", missing.ImageId);
                Assert.True(string.IsNullOrEmpty(missing.ImagePath));
                Assert.Null(missing.Thumbnail);
                Assert.Contains("图片未找到", CardTexts(control, missing));
                Assert.Contains("数据ID：567890", CardTexts(control, missing));
                Assert.Contains("MISSING-PNG-NEGATIVE-ONLY", CardTexts(control, missing));
                Assert.Contains("资源ID：not-present", CardTexts(control, missing));
                WaitFor(() => control.ImageItems[1].Thumbnail != null);
                Assert.Equal(normalPath, control.ImageItems[1].ImagePath);
                Assert.Equal(2, input["567890"].Count); // UI must not pad/mutate caller metadata.
            }
            finally
            {
                ThemeRefreshHelper.Release(control);
            }
        });
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(0)]
    [InlineData(1)]
    public void AbsentMetadata_KeepsTheCardWithAvailableFields(int metadataCount)
    {
        OnSta(() =>
        {
            var values = metadataCount < 0 ? null! : new List<string>();
            if (metadataCount > 0)
                values.Add("remark only");
            var control = new ImagePreviewControl(new() { ["012345"] = values });
            try
            {
                var card = Assert.Single(control.ImageItems);
                Assert.Equal("012345", card.DataId);
                Assert.Equal(metadataCount > 0 ? "remark only" : string.Empty, card.ImageContent);
                Assert.Equal(string.Empty, card.ImageId);
                Assert.Equal(string.Empty, card.ImagePath);
                Assert.Contains("图片未找到", CardTexts(control, card));
            }
            finally
            {
                ThemeRefreshHelper.Release(control);
            }
        });
    }

    [Fact]
    public void SuccessfulCards_PreserveDictionaryOrderReplacementMetadataAndFirstPath()
    {
        OnSta(() =>
        {
            using var fixture = new PreviewFixture();
            var primary = fixture.Png("primary.png");
            var first = fixture.Png("first.png");
            var later = fixture.Png("override.png");
            var leading = fixture.Png("leading.png");
            var input = new Dictionary<string, List<string>>
            {
                ["234567"] = ["PRIMARY-ONLY", "primary", primary],
                ["123456"] = ["FIRST-IN-SHEET", "first", first],
                ["456789"] = ["SAME-RESOURCE-DIFFERENT-ID", "override", later],
                ["012345"] = ["LEADING-ZERO-EXACT", "leading", leading],
            };
            // Lookup resolves later-sheet duplicates before this UI; replacement keeps its slot.
            input["123456"] = ["LATER-SHEET-WINS", "override", later, first];
            var snapshot = input.Select(pair => (pair.Key, Values: pair.Value.ToArray())).ToArray();
            var control = new ImagePreviewControl(input);
            try
            {
                WaitFor(() => control.ImageItems.All(item => item.Thumbnail != null));
                Assert.Equal(snapshot.Select(pair => pair.Key), control.ImageItems.Select(item => item.DataId));
                for (var i = 0; i < snapshot.Length; i++)
                {
                    var card = control.ImageItems[i];
                    Assert.Equal(snapshot[i].Values[0], card.ImageContent);
                    Assert.Equal(snapshot[i].Values[1], card.ImageId);
                    Assert.Equal(snapshot[i].Values[2], card.ImagePath);
                    Assert.True(card.Thumbnail.IsFrozen);
                    Assert.DoesNotContain("图片未找到", CardTexts(control, card));
                    Assert.Equal(snapshot[i].Values, input[snapshot[i].Key]);
                }
                Assert.Equal(4, control.ImageItems.Count);
            }
            finally
            {
                ThemeRefreshHelper.Release(control);
            }
        });
    }

    [Fact]
    public void CorruptPng_ShowsInlineFailureWithoutAbortingOtherCards()
    {
        // Fail before exercising legacy async-void code if it could open a modal.
        // This makes RED safe on a machine whose Excel/desktop belongs to the parent.
        AssertNoThumbnailModal();
        OnSta(() =>
        {
            using var fixture = new PreviewFixture();
            var corrupt = Path.Combine(fixture.Root, "corrupt.png");
            File.WriteAllText(corrupt, "not a PNG");
            var good = fixture.Png("good.png");
            var control = new ImagePreviewControl(new()
            {
                ["123456"] = ["CORRUPT-PNG", "corrupt", corrupt],
                ["234567"] = ["GOOD-PNG", "good", good],
            });
            try
            {
                var badCard = control.ImageItems[0];
                WaitFor(() => badCard.ImageStatus.Length > 0 && control.ImageItems[1].Thumbnail != null);
                Assert.Null(badCard.Thumbnail);
                Assert.Equal(corrupt, badCard.ImagePath);
                Assert.Equal("图片加载失败", badCard.ImageStatus);
                Assert.Contains("图片加载失败", CardTexts(control, badCard));
                Assert.Contains("CORRUPT-PNG", CardTexts(control, badCard));
                Assert.Contains("资源ID：corrupt", CardTexts(control, badCard));
                Assert.Equal(["123456", "234567"], control.ImageItems.Select(item => item.DataId));
            }
            finally
            {
                ThemeRefreshHelper.Release(control);
            }
        });
    }

    [Theory]
    [InlineData("absent")]
    [InlineData("valid")]
    [InlineData("corrupt")]
    public void MissingKnownPath_PreservesDefaultGifFallbackButAlwaysMarksMissing(string fallback)
    {
        AssertNoThumbnailModal();
        OnSta(() =>
        {
            using var fixture = new PreviewFixture();
            if (fallback == "valid")
                fixture.Gif("默认.gif");
            else if (fallback == "corrupt")
                File.WriteAllText(Path.Combine(fixture.Root, "默认.gif"), "broken GIF");
            var missingPath = Path.Combine(fixture.Root, "deleted.png");
            var control = new ImagePreviewControl(new()
            {
                ["567890"] = ["MISSING-KNOWN-PATH", "missing", missingPath],
            });
            try
            {
                var card = Assert.Single(control.ImageItems);
                WaitFor(() => card.Thumbnail != null || card.ImageStatus.Length > 0);
                Assert.Equal("图片未找到", card.ImageStatus);
                Assert.Equal(missingPath, card.ImagePath); // Never replace the actual resource link.
                Assert.Contains("图片未找到", CardTexts(control, card));
                if (fallback == "valid")
                    Assert.NotNull(card.Thumbnail);
                else
                    Assert.Null(card.Thumbnail);
            }
            finally
            {
                ThemeRefreshHelper.Release(control);
            }
        });
    }

    private static void AssertNoThumbnailModal()
    {
        var loader = typeof(ImageItemViewModel).GetMethod(
            "LoadImageThumbnail", BindingFlags.Instance | BindingFlags.NonPublic
        )!;
        var state = loader.GetCustomAttribute<AsyncStateMachineAttribute>()!;
        var moveNext = state.StateMachineType.GetMethod(
            "MoveNext", BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic
        )!;
        Assert.DoesNotContain(CalledMethods(moveNext), method =>
            method.DeclaringType == typeof(MessageBox) && method.Name == nameof(MessageBox.Show));
    }

    private static IEnumerable<MethodBase> CalledMethods(MethodInfo method)
    {
        var codes = typeof(OpCodes).GetFields(BindingFlags.Public | BindingFlags.Static)
            .Where(field => field.FieldType == typeof(OpCode))
            .Select(field => (OpCode)field.GetValue(null)!)
            .ToDictionary(code => unchecked((ushort)code.Value));
        var il = method.GetMethodBody()!.GetILAsByteArray()!;
        for (var offset = 0; offset < il.Length;)
        {
            ushort value = il[offset++];
            if (value == 0xfe)
                value = (ushort)(0xfe00 | il[offset++]);
            var code = codes[value];
            if (code == OpCodes.Call || code == OpCodes.Callvirt)
                yield return method.Module.ResolveMethod(BitConverter.ToInt32(il, offset))!;
            offset += code.OperandType switch
            {
                OperandType.InlineNone => 0,
                OperandType.ShortInlineBrTarget or OperandType.ShortInlineI or OperandType.ShortInlineVar => 1,
                OperandType.InlineVar => 2,
                OperandType.InlineI8 or OperandType.InlineR => 8,
                OperandType.InlineSwitch => 4 + 4 * BitConverter.ToInt32(il, offset),
                _ => 4,
            };
        }
    }

    private static string[] CardTexts(ImagePreviewControl control, ImageItemViewModel item)
    {
        var grid = Assert.IsType<Grid>(control.Content);
        var scroll = Assert.IsType<ScrollViewer>(grid.Children.OfType<ScrollViewer>().Single());
        var items = Assert.IsType<ItemsControl>(scroll.Content);
        var card = Assert.IsAssignableFrom<FrameworkElement>(items.ItemTemplate.LoadContent());
        card.DataContext = item;
        card.Measure(new Size(400, 500));
        card.Arrange(new Rect(0, 0, 400, 500));
        card.UpdateLayout();
        return Descendants(card)
            .OfType<TextBlock>()
            .Where(text => text.Visibility == Visibility.Visible)
            .Select(text => text.Text)
            .ToArray();
    }

    private static IEnumerable<DependencyObject> Descendants(DependencyObject root)
    {
        yield return root;
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
            foreach (var child in Descendants(VisualTreeHelper.GetChild(root, i)))
                yield return child;
    }

    private static void WaitFor(Func<bool> completed)
    {
        var frame = new DispatcherFrame();
        var deadline = DateTime.UtcNow.AddSeconds(5);
        var timer = new DispatcherTimer(DispatcherPriority.Background)
        {
            Interval = TimeSpan.FromMilliseconds(10),
        };
        timer.Tick += (_, _) =>
        {
            if (completed() || DateTime.UtcNow >= deadline)
                frame.Continue = false;
        };
        timer.Start();
        try
        {
            Dispatcher.PushFrame(frame);
        }
        finally
        {
            timer.Stop();
        }
        Assert.True(completed(), "Thumbnail/binding did not finish within the bounded STA pump.");
    }

    private static void OnSta(Action body) =>
        ThemeLifetimeTests.OnSta(() =>
        {
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            body();
        });

    private sealed class PreviewFixture : IDisposable
    {
        internal string Root { get; } = Path.Combine(
            Environment.GetEnvironmentVariable("TMPDIR")
                ?? throw new InvalidOperationException("An explicit scratch TMPDIR is required."),
            "ndt-preview-" + Guid.NewGuid().ToString("N")
        );

        internal PreviewFixture() => Directory.CreateDirectory(Root);

        internal string Png(string name) => Image(name, new PngBitmapEncoder());

        internal string Gif(string name) => Image(name, new GifBitmapEncoder());

        private string Image(string name, BitmapEncoder encoder)
        {
            var path = Path.Combine(Root, name);
            var bitmap = BitmapSource.Create(1, 1, 96, 96, PixelFormats.Bgra32, null, new byte[] { 0, 0, 255, 255 }, 4);
            encoder.Frames.Add(BitmapFrame.Create(bitmap));
            using var file = File.Create(path);
            encoder.Save(file);
            return path;
        }

        public void Dispose() => Directory.Delete(Root, recursive: true);
    }
}
