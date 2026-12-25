using System;
using System.IO;
using Xunit;
using Excelink.Word;

public sealed class DevSessionTests : IDisposable
{
    readonly string root = Path.Combine(Path.GetTempPath(), "excelink-test-" + Guid.NewGuid().ToString("N"));
    readonly string test;
    public DevSessionTests()
    {
        test = Path.Combine(root, "Workspaces");
        Directory.CreateDirectory(test);
        Directory.CreateDirectory(test + "-prod");
        File.WriteAllText(Path.Combine(root, "real.xlsx"), "fixture");
        File.WriteAllText(Path.Combine(test + "-prod", "real.xlsx"), "fixture");
        File.WriteAllText(Path.Combine(test, "示例.xlsx"), "fixture");
    }

    [Fact] public void AllowsCopy() =>
        Assert.True(DevSession.IsTestFile(test, Path.Combine(test, "示例.xlsx")));
    [Fact] public void RefusesTraversal() =>
        Assert.False(DevSession.IsTestFile(test, Path.Combine(test, "..", "real.xlsx")));
    [Fact] public void RefusesPrefixCollision() =>
        Assert.False(DevSession.IsTestFile(test, Path.Combine(test + "-prod", "real.xlsx")));
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("文档1")]
    [InlineData(@"C:relative.docx")]
    [InlineData(@"\rooted.xlsx")]
    [InlineData(@"//host/share/book.xlsx")]
    [InlineData(@"\\server\share\real.xlsx")]
    [InlineData("https://example.com/report.docx")]
    public void RefusesUnsavedAndRemote(string path) =>
        Assert.False(DevSession.IsTestFile(test, path));
    [Fact] public void RefusesMissingFile() =>
        Assert.False(DevSession.IsTestFile(test, Path.Combine(test, "missing.xlsx")));
    [Fact] public void NoImplicitActivation() =>
        Assert.False(DevSession.CanActivate());

    public void Dispose() => Directory.Delete(root, true);
}
