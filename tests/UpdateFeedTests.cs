using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using Excelink.Word;
using Xunit;

public sealed class UpdateFeedTests
{
    private static readonly Version Current = new Version(1,1,0);
    private static UpdateRelease Item(string tag, bool dev, bool draft = false) =>
        new UpdateRelease { Tag = tag, Preview = dev, Draft = draft, Assets = new ReleaseAsset[0] };

    [Theory]
    [InlineData("v1.2.0",true)]
    [InlineData("dev-v1.2.0",false)]
    [InlineData("dev-v1.02.0",true)]
    [InlineData("dev-v1.2",true)]
    [InlineData("dev-v1.2.0-rc",true)]
    [InlineData("dev-v1.2.0.0",true)]
    [InlineData("dev-v999999.2.0",true)]
    [InlineData("dev-v1.2.0/evil",true)]
    public void RejectsAmbiguousOrWrongChannel(string tag,bool flag)
    {
        Assert.Null(new UpdateFeed(true).VersionOf(Item(tag,flag)));
        Assert.Null(new UpdateFeed(false).VersionOf(Item(tag,flag)));
    }

    [Fact] public void ReleaseExcludesPreviewAndDraft()
    {
        var feed = new UpdateFeed(false);
        Assert.Null(feed.VersionOf(Item("v1.2.0",true)));
        Assert.Null(feed.VersionOf(Item("v1.2.0",false,true)));
        Assert.Equal("1.2.0",feed.VersionOf(Item("v1.2.0",false)).ToString());
        Assert.EndsWith("/releases/latest",feed.Endpoint);
    }

    [Theory]
    [InlineData("dev-v1.2.1", "1.2.1", true)]
    [InlineData("dev-v1.2.2", "1.2.1", false)]
    [InlineData("dev-v1.2.1", "1.2.2", false)]
    [InlineData("dev-v1.2.0", "1.2.0", false)]
    [InlineData("v1.2.1", "1.2.1", false)]
    [InlineData("dev-v1.1.9", "1.1.9", false)]
    public void PaneAcceptsOnlyTheDisplayedUpgrade(string tag,string requested,bool ok)
    {
        var data = JsonSerializer.SerializeToUtf8Bytes(new[] {
            new { tag_name=tag, prerelease=true, draft=false, assets=new string[0] }
        });
        var feed = new UpdateFeed(true,(url,n) => { Assert.StartsWith("https://api.github.com/",url); return data; });
        UpdateRelease Check() => feed.CheckRequested(new Version(1,2,0),Version.Parse(requested));
        if (ok) Assert.Equal(tag,Check().Tag);
        else Assert.Throws<InvalidDataException>(() => Check());
    }

    [Theory]
    [InlineData("v1.2.0",false,false,true)]
    [InlineData("dev-v1.2.0",true,false,false)]
    [InlineData("v1.2.0",false,true,false)]
    [InlineData("v1.2.0",true,false,false)]
    [InlineData("v1.2.1",false,false,false)]
    [InlineData("v1.1.9",false,false,false)]
    public void StablePaneRequiresExactPublicRelease(string tag,bool preview,bool draft,bool ok)
    {
        var data = JsonSerializer.SerializeToUtf8Bytes(new {
            tag_name=tag, prerelease=preview, draft, assets=new string[0]
        });
        var feed = new UpdateFeed(false,(url,n) => { Assert.EndsWith("/releases/latest",url); return data; });
        UpdateRelease Check() => feed.CheckRequested(Current,new Version(1,2,0));
        if (ok) Assert.Equal(tag,Check().Tag);
        else Assert.Throws<InvalidDataException>(() => Check());
    }

    [Fact] public void StablePaneRejectsDowngradeBeforeNetwork()
    {
        var feed = new UpdateFeed(false,(url,n) => throw new Exception("Unexpected request"));
        Assert.Throws<InvalidDataException>(() => feed.CheckRequested(Current,Current));
        Assert.Throws<InvalidDataException>(() => feed.CheckRequested(Current,null));
    }

    [Fact] public void LatestDevByVersionOnly()
    {
        var data = JsonSerializer.SerializeToUtf8Bytes(new[] {
            new { tag_name="v9.0.0", prerelease=false, draft=false, assets=new string[0] },
            new { tag_name="dev-v2.0.0", prerelease=true, draft=true, assets=new string[0] },
            new { tag_name="dev-v1.10.0", prerelease=true, draft=false, assets=new string[0] },
            new { tag_name="dev-v1.2.0", prerelease=true, draft=false, assets=new string[0] }
        });
        var feed = new UpdateFeed(true,(url,n)=>data);
        Assert.Equal("dev-v1.10.0",feed.Check(Current).Tag);
        Assert.Null(feed.Check(new Version(1,10,0)));
    }

    [Theory]
    [InlineData("http://github.com/bad")]
    [InlineData("https://github.com.evil.example/")]
    [InlineData("https://x@github.com/a")]
    [InlineData("https://github.com:8443/a")]
    [InlineData("file:///C:/dev")]
    [InlineData("https://127.0.0.1/a")]
    public void NoOtherDestinations(string url) => Assert.False(UpdateFeed.Trusted(new Uri(url)));

    [Fact] public void LimitsActualBytes()
    {
        using var bytes=new MemoryStream(new byte[101]);
        Assert.Throws<InvalidDataException>(()=>UpdateFeed.ReadLimited(bytes,100));
    }

    [Theory]
    [InlineData("ok")]
    [InlineData("tamper")]
    [InlineData("old")]
    [InlineData("release")]
    [InlineData("duplicate")]
    [InlineData("missing")]
    [InlineData("badmanifest")]
    [InlineData("wrongdigest")]
    [InlineData("wrongpath")]
    public void VerifyBeforeStaging(string test)
    {
        const string name="ExcelinkDev-v1.2.0-Windows.zip";
        using var stream=new MemoryStream();
        using(var archive=new ZipArchive(stream,ZipArchiveMode.Create,true))
        {
            for(int i=0;i<(test=="duplicate"?2:1);i++)
            {
                using var dll=archive.CreateEntry(test=="wrongpath"?"../ExcelinkDev/bin/ExcelinkDev.dll":
                    test=="release"?"Excelink/bin/Excelink.dll":"ExcelinkDev/bin/ExcelinkDev.dll").Open();
                dll.WriteByte(9);
            }
        }
        byte[] zip=stream.ToArray();
        var sums=Encoding.UTF8.GetBytes((test=="badmanifest"?new string('1',64):UpdateFeed.Hash(zip))+"  "+name+"\r\n");
        var item=Item("dev-v1.2.0",true);
        item.Assets=new[]{
            new ReleaseAsset{Name=name,Size=zip.Length,Digest="sha256:"+UpdateFeed.Hash(zip)},
            new ReleaseAsset{Name="SHA256SUMS.txt",Size=sums.Length,Digest="sha256:"+UpdateFeed.Hash(sums)}
        };
        if(test=="missing") item.Assets[1].Name="other";
        if(test=="tamper") zip[10]^=1;
        if(test=="wrongdigest") item.Assets[0].Digest=null;
        var feed=new UpdateFeed(true,(url,n)=>url.EndsWith(".txt")?sums:zip);
        if(test=="ok") Assert.Equal(new byte[]{9},feed.VerifiedDll(item,Current));
        else Assert.Throws<InvalidDataException>(()=>feed.VerifiedDll(item,test=="old"?new Version(2,0,0):Current));
    }
}
