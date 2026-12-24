using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Excelink.Word
{
    internal sealed partial class SavedWorkbook
    {
        internal static IDictionary<int,string[]> MappingRows(string file)
        {
            var rows=new SortedDictionary<int,string[]>();
            using(var input=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
            using(var z=new ZipArchive(input,ZipArchiveMode.Read))
            {
                var sh=Part(z,"xl/workbook.xml").Descendants().FirstOrDefault(q=>q.Name.LocalName=="sheet" && string.Equals((string)q.Attribute("name"),"Mapping",StringComparison.OrdinalIgnoreCase));
                if(sh==null)throw new InvalidDataException("未找到 Mapping 工作表。请先选映射表，再选数据底稿。");
                var id=sh.Attributes().First(q=>q.Name.LocalName=="id").Value;
                var rel=Part(z,"xl/_rels/workbook.xml.rels").Elements().Single(q=>(string)q.Attribute("Id")==id && (string)q.Attribute("TargetMode")!="External");
                var url=new Uri(new Uri("https://package.invalid/xl/workbook.xml"),(string)rel.Attribute("Target"));
                if(url.Host!="package.invalid" || !url.AbsolutePath.StartsWith("/xl/worksheets/"))throw new InvalidDataException("Mapping 工作表路径无效。");
                var path=Uri.UnescapeDataString(url.AbsolutePath.TrimStart('/'));
                if(z.GetEntry(path)==null || z.GetEntry(path).Length>33554432 || (z.GetEntry("xl/sharedStrings.xml")?.Length??0)>33554432)
                    throw new InvalidDataException("映射文件过大或无效，请使用提供的模板。");
                var strings=new List<string>();
                if(z.GetEntry("xl/sharedStrings.xml")!=null)
                    strings=Part(z,"xl/sharedStrings.xml").Elements().Where(x=>x.Name.LocalName=="si").Select(RichText).ToList();
                foreach(var c in Part(z,path).Descendants().Where(x=>x.Name.LocalName=="c")){
                    string addr=(string)c.Attribute("r")??"";
                    var match=Regex.Match(addr,"^([ABC])([1-9][0-9]{0,6})$");
                    if(!match.Success)continue;
                    int line=int.Parse(match.Groups[2].Value);
                    if(line<5 && addr!="B3")continue;
                    var ns=c.Name.Namespace;
                    string kind=(string)c.Attribute("t");
                    if(c.Element(ns+"f")!=null || kind=="e")throw new InvalidDataException("Mapping!"+addr+" 不接受公式或错误，请填写纯文本。");
                    string raw=kind=="inlineStr"?RichText(c):((string)c.Element(ns+"v")??"");
                    if(kind=="s" && raw.Length!=0)raw=strings[int.Parse(raw,CultureInfo.InvariantCulture)];
                    if(string.IsNullOrWhiteSpace(raw))continue;
                    if(!rows.ContainsKey(line))rows[line]=new[]{"","",""};
                    rows[line][addr[0]-'A']=raw.Trim();
                }
            }
            return rows;
        }
    }
    internal sealed partial class ExcelWordLinkService
    {
        const string LocalFile="@doc/";
        static bool SimpleName(string s){
            return !string.IsNullOrWhiteSpace(s)&&s.IndexOfAny(Path.GetInvalidFileNameChars())<0&&Path.GetFileName(s)==s
                &&new[]{".xlsx",".xlsm"}.Contains(Path.GetExtension(s),CI);
        }
        static string ResolvePath(dynamic doc,string s){
            if(string.IsNullOrEmpty(s)||!s.StartsWith(LocalFile,StringComparison.Ordinal))return s;
            string name=s.Substring(LocalFile.Length);
            string dir=(string)doc.Path;
            if(!SimpleName(name)||string.IsNullOrEmpty(dir)||!Path.IsPathRooted(dir)||dir.StartsWith(@"\\"))
                throw new InvalidDataException("请将 Word 和底稿保存至同一本地文件夹后打开。");
            return Path.Combine(dir,name);
        }
        static string PackPath(dynamic doc,string s){
            if(string.IsNullOrEmpty(s)||!SimpleName(Path.GetFileName(s)))return s;
            string dir=(string)doc.Path;
            return !string.IsNullOrEmpty(dir)&&CI.Equals(dir,Path.GetDirectoryName(s)) ? LocalFile+Path.GetFileName(s) : s;
        }
        static MappingDocument ReadXlsx(string file){
            var rows=SavedWorkbook.MappingRows(file);
            if(!rows.ContainsKey(5)||!CI.Equals(string.Join(",",rows[5]),"id,sheet,cell"))
                throw new InvalidDataException("Mapping 第 5 行 A 到 C 列表头应为 id、sheet、cell。");
            string book=rows.ContainsKey(3)?rows[3][1]:"";
            if(book.Length>0&&!SimpleName(book))throw new InvalidDataException("Mapping!B3 只填同目录底稿文件名（含 .xlsx 或 .xlsm），留空则导入时选择。");
            var result=new MappingDocument{workbook=book,fields=new List<MappingField>()};
            var seen=new HashSet<string>(CI);
            foreach(var line in rows.Keys.Where(x=>x>5)){
                string[] r=rows[line];
                if(r[1]=="" && r[2]=="")continue;
                string prefix="Mapping 第 "+line+" 行，";
                if(!Regex.IsMatch(r[0],"^"+FieldPattern+"$"))throw new InvalidDataException(prefix+"字段名为空或无效。");
                if(!seen.Add(r[0]))throw new InvalidDataException(prefix+"重复字段 "+r[0]);
                if(r[1]==""||r[2]=="")throw new InvalidDataException(prefix+"请同时填写工作表和单元格，或同时留空。");
                string cell;
                try {cell=Address(r[2]);} catch(InvalidDataException ex){throw new InvalidDataException(prefix+ex.Message);}
                result.fields.Add(new MappingField{id=r[0],sheet=r[1],cell=cell,writable=false,Line=line});
            }
            return result;
        }
    }
}
