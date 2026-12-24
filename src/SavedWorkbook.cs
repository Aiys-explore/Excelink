using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using System.Xml.Linq;

namespace Excelink.Word
{
    // Only read persisted values. Never follow external relationships or execute Excel code.
    internal sealed partial class SavedWorkbook
    {
        readonly Dictionary<string, object> values = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        readonly Dictionary<string, string> failures = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        readonly HashSet<string> formulas=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        internal bool Formula(ExcelLinkMetadata m){return formulas.Contains(Key(m.SheetName,m.Address));}
        static string Key(string sheet,string cell) { return sheet+"!"+cell.Replace("$",""); }
        internal object Read(ExcelLinkMetadata m)
        {
            string key=Key(m.SheetName,m.Address);
            string error;
            if(failures.TryGetValue(key,out error)) throw new InvalidDataException(key+" "+error);
            object value;
            if(!values.TryGetValue(key,out value)) throw new InvalidDataException(key+" 没有已保存的值，请检查来源并保存 Excel。");
            return value;
        }

        static XmlReader Reader(ZipArchive book,string name)
        {
            var part=book.GetEntry(name);
            if(part==null) throw new InvalidDataException("工作簿缺少 "+name);
            return XmlReader.Create(part.Open(),new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,CloseInput=true,MaxCharactersInDocument=268435456});
        }
        static XElement Part(ZipArchive book,string name)
        {
            using(var reader=Reader(book,name)) return XElement.Load(reader);
        }
        static string RichText(XElement e)
        {
            return string.Concat(e.Descendants().Where(t=>t.Name.LocalName=="t" && t.Parent.Name.LocalName!="rPh").Select(t=>t.Value));
        }
        internal SavedWorkbook(string path,IEnumerable<ExcelLinkMetadata> requested)
        {
            var fields=requested.ToList();
            using(var file=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
            using(var book=new ZipArchive(file,ZipArchiveMode.Read))
            {
                var targets=Part(book,"xl/_rels/workbook.xml.rels").Elements()
                    .Where(r=>(string)r.Attribute("TargetMode")!="External")
                    .ToDictionary(r=>(string)r.Attribute("Id"),r=>(string)r.Attribute("Target"));
                var sheets=Part(book,"xl/workbook.xml").Descendants().Where(e=>e.Name.LocalName=="sheet")
                    .ToDictionary(e=>(string)e.Attribute("name"),e=>e.Attributes().First(a=>a.Name.LocalName=="id").Value,StringComparer.OrdinalIgnoreCase);
                List<string> strings=null;
                foreach(var group in fields.GroupBy(m=>m.SheetName,StringComparer.OrdinalIgnoreCase))
                {
                    string rel,target;
                    if(!sheets.TryGetValue(group.Key,out rel)||!targets.TryGetValue(rel,out target))
                    {
                        foreach(var m in group) failures[Key(group.Key,m.Address)]="找不到工作表。";
                        continue;
                    }
                    var wanted=new HashSet<string>(group.Select(m=>m.Address.Replace("$","")),StringComparer.OrdinalIgnoreCase);
                    var uri=new Uri(new Uri("https://package.invalid/xl/workbook.xml"),target);
                    if(uri.Host!="package.invalid") throw new InvalidDataException("无效的工作表路径。");
                    using(var r=Reader(book,Uri.UnescapeDataString(uri.AbsolutePath.TrimStart('/'))))
                    {
                        while(wanted.Count!=0 && r.Read())
                        {
                            if(r.NodeType!=XmlNodeType.Element || r.LocalName!="c") continue;
                            string addr=r.GetAttribute("r");
                            if(addr==null || !wanted.Remove(addr)) continue;
                            string key=Key(group.Key,addr);
                            XElement cell;
                            using(var sub=r.ReadSubtree()) cell=XElement.Load(sub);
                            var ns=cell.Name.Namespace;
                            if(cell.Element(ns+"f")!=null)formulas.Add(key);
                            string raw=(string)cell.Element(ns+"v"),type=(string)cell.Attribute("t");
                            if(type=="e"){failures[key]="Excel 错误 "+raw; continue;}
                            if(type=="inlineStr"){values[key]=RichText(cell);continue;}
                            if(string.IsNullOrEmpty(raw))
                            {
                                failures[key]=cell.Element(ns+"f")!=null?"公式没有缓存结果，请用 Excel 重算并保存。":"来源为空，原值已保留。";
                                continue;
                            }
                            if(type=="s")
                            {
                                if(strings==null) strings=Part(book,"xl/sharedStrings.xml").Elements().Where(e=>e.Name.LocalName=="si").Select(RichText).ToList();
                                values[key]=strings[int.Parse(raw,CultureInfo.InvariantCulture)];
                            }
                            else if(type=="b") values[key]=raw=="1"?"TRUE":"FALSE";
                            else if(type==null || type=="n") values[key]=double.Parse(raw,NumberStyles.Float,CultureInfo.InvariantCulture);
                            else values[key]=raw;
                        }
                    }
                }
            }
        }
    }
}
