using System;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace Excelink.Word
{
    internal sealed partial class ExcelWordLinkService
    {
        const string DefaultBook="EXCELINK_DEFAULT_SOURCE";
        const string FieldPattern=@"[\p{L}\p{Nd}_][\p{L}\p{Nd}_.-]{0,49}";
        static readonly StringComparer CI=StringComparer.OrdinalIgnoreCase;
        internal Func<string,bool> Confirm = message => MessageBox.Show(message,"Excelink · 请确认",
            MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.Yes;

        dynamic Editable()
        {
            dynamic doc=CurrentDocument();
            if(doc.ReadOnly || (int)doc.ProtectionType!=-1) throw new InvalidOperationException("请使用可编辑的 Word 副本。");
            return doc;
        }
        internal string SelectionPath()
        {
            dynamic doc=CurrentDocument();
            try { return ResolvePath(doc,(string)GetWordNamedItem(doc.Variables,DefaultBook).Value); }
            catch(System.Runtime.InteropServices.COMException){return null;}
        }
        void StorePath(string path)
        {
            dynamic d=Editable();
            string previous=SelectionPath();
            if(previous==path)return;
            path=PackPath(d,path);
            if(previous==null) d.Variables.Add(DefaultBook,path);
            else GetWordNamedItem(d.Variables,DefaultBook).Value=path;
        }
        static string CheckPath(string path)
        {
            if(string.IsNullOrWhiteSpace(path)) throw new InvalidDataException("请先设置 Excel 来源，或在 JSON 中指定 workbook。");
            string full=Path.GetFullPath(path);
            if(full.StartsWith(@"\\") || !new[]{".xlsx",".xlsm",".xls"}.Contains(Path.GetExtension(full),CI))
                throw new InvalidDataException("请使用本地 Excel 文件。");
            if(!File.Exists(full)) throw new FileNotFoundException("找不到底稿 "+full);
            return full;
        }
        internal string ChooseSource()
        {
            using(var dlg=new OpenFileDialog{Title="选择已保存的 Excel 来源",Filter="Excel 工作簿|*.xlsx;*.xlsm;*.xls"})
            {
                if(dlg.ShowDialog()!=DialogResult.OK) return "已取消。";
                return SetSource(dlg.FileName);
            }
        }
        internal string SetSource(string path)
        {
            path=CheckPath(path);
            var existing=GetDocumentLinks().Where(i=>i.Metadata.Mapped).ToList();
            if(existing.Select(i=>i.Metadata.WorkbookPath).Distinct(CI).Count()>1 ||
               existing.Any(i=>i.Metadata.FieldId.EndsWith(".PRIOR",StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException("此文档含比较期字段或多份底稿。请用批量导入按字段名匹配，避免整体改源。");
            var changed=existing.Where(i=>!CI.Equals(i.Metadata.WorkbookPath,path)).ToList();
            if(changed.Count>0)
            {
                if(!Confirm("将 "+changed.Count+" 处已有链接改到以下工作簿？\n"+path+
                    "\n工作表和地址保持不变。切换后需重新导入可写权限。")) return "已取消切换。";
                foreach(var l in changed) {
                    l.Metadata.WorkbookPath=path;
                    l.Metadata.Writable=false;
                    l.Metadata.Baseline="";
                }
                VerifyMappings(path,changed);
                foreach(var l in changed) SaveMetadata(Editable(),l.Metadata);
            }
            StorePath(path);
            return "已设置 Excel 来源。"+(changed.Count>0?"请点击更新全文档。":"请导入字段映射。");
        }
        internal string ScanFields()
        {
            dynamic doc=Editable();
            var spots=new List<Tuple<int,int,string,string>>();
            // Find on a range crossing tables can enlarge it to whole cells. Keep Word's
            // paragraph offsets, then verify the exact text before wrapping a range.
            var token=new Regex(@"(?<!\{)\{\{("+FieldPattern+@")\}\}(?!\})");
            int skipped=0;
            dynamic story=doc.Content;
            string visible=((string)story.Text??"").Replace("\r\a","\r");
            if(!visible.Contains("{{"))return "没有新增字段。";
            var candidates=token.Matches(visible);
            bool verified=visible.Length==(int)story.End;
            if(verified)
            {
                // A Word end-of-cell occupies one range position but two characters in Text.
                foreach(Match match in candidates)
                {
                    int start=match.Index,stop=start+match.Length;
                    dynamic range=doc.Range(start,stop);
                    if((string)range.Text!=match.Value){verified=false;spots.Clear();break;}
                    if(range.ParentContentControl==null && range.ContentControls.Count==0 &&
                        range.Fields.Count==0 && !(bool)range.Information[44] && !(bool)range.Information[45])
                        spots.Add(Tuple.Create(start,stop,match.Groups[1].Value,match.Value));
                }
                if(verified)skipped=Regex.Matches(visible,@"\{\{").Count-candidates.Count;
            }
            if(!verified && candidates.Count>0)
            {
                var counts=GetDocumentLinks().Where(x=>x.CurrentValue.StartsWith("{{")).ToLookup(x=>x.CurrentValue,StringComparer.Ordinal);
                if(candidates.Cast<Match>().GroupBy(m=>m.Value).All(g=>counts[g.Key].Count()==g.Count()))
                    return "没有新增字段。";
            }
            if(!verified) foreach(dynamic paragraph in doc.Paragraphs)
            {
                dynamic body=paragraph.Range;
                string text=(string)body.Text??"";
                if(!text.Contains("{{"))continue;
                var matches=token.Matches(text);
                skipped+=Regex.Matches(text,@"\{\{").Count-matches.Count;
                int offset=body.Start,limit=body.End,prior=offset;
                foreach(Match match in matches)
                {
                    int start=Math.Max(prior,offset+match.Index);
                    int stop=start+match.Length;
                    // Inline controls and Word field codes can add invisible positions.
                    if(stop>limit || (string)doc.Range(start,stop).Text!=match.Value)
                    {
                        dynamic local=doc.Range(prior,limit);
                        dynamic find=local.Find;
                        find.ClearFormatting();
                        if(!(bool)find.Execute(FindText:match.Value,MatchCase:true,MatchWholeWord:false,MatchWildcards:false,
                            MatchSoundsLike:false,MatchAllWordForms:false,Forward:true,Wrap:0,Format:false) ||
                            local.Start<prior || local.End>limit || (string)local.Text!=match.Value){skipped++;continue;}
                        start=local.Start;stop=local.End;
                        offset=start-match.Index;
                    }
                    prior=stop;
                    dynamic range=doc.Range(start,stop);
                    if(range.ParentContentControl==null && range.ContentControls.Count==0 &&
                        range.Fields.Count==0 && !(bool)range.Information[44] && !(bool)range.Information[45])
                        spots.Add(Tuple.Create(start,stop,match.Groups[1].Value,match.Value));
                }
            }
            string extra=skipped>0?" 有 "+skipped+" 处标记未识别。":"";
            if(spots.Count==0) return "没有新增字段。"+extra;
            var groups=spots.GroupBy(x=>x.Item3,CI).ToList();
            string preview=string.Join("\n",groups.Take(18).Select(g=>g.Key+"  × "+g.Count()));
            if(groups.Count>18) preview+="\n另有 "+(groups.Count-18)+" 个字段名";
            if(!Confirm("发现 "+groups.Count+" 个字段名，共 "+spots.Count+" 处。转为 Word 内容控件？\n\n"+preview+
                "\n\n保留原文字，导入映射后再从 Excel 取值。"+extra)) return "已取消，原文未变。";
            if(!object.ReferenceEquals((object)doc,(object)Editable())) throw new InvalidOperationException("活动文档已切换，请重试。");
            var existing=GetDocumentLinks().Where(x=>x.Metadata.Mapped).ToLookup(x=>x.Metadata.FieldId,CI);
            dynamic undo=_wordApplication.UndoRecord;
            undo.StartCustomRecord("监测字段");
            try
            {
                foreach(var spot in Enumerable.Reverse(spots))
                {
                    dynamic range=doc.Range(spot.Item1,spot.Item2);
                    if((string)range.Text!=spot.Item4) throw new InvalidOperationException("原文有变化，请撤销并重新监测。");
                    var m=new ExcelLinkMetadata{ FieldId=spot.Item3, WordLocation="正文" };
                    var same=existing[spot.Item3].Select(x=>x.Metadata).ToList();
                    if(same.Count>0 && same.All(x=>SameCell(x,same[0])))
                    {
                        var prior=same[0].Clone();
                        prior.LinkId=m.LinkId;prior.WordLocation=m.WordLocation;
                        prior.Writable=false;prior.Baseline="";
                        m=prior;
                    }
                    dynamic cc=doc.ContentControls.Add(0,range);
                    SetMetadata(doc,cc,m);
                }
            }
            finally {undo.EndCustomRecord();}
            return "已创建 "+spots.Count+" 处字段。请导入映射或更新全文档。"+extra;
        }
        static bool SameCell(ExcelLinkMetadata a,ExcelLinkMetadata b)
        {
            return CI.Equals(a.WorkbookPath,b.WorkbookPath)&&CI.Equals(a.SheetName,b.SheetName)&&CI.Equals(a.Address,b.Address);
        }
        static string Address(string input)
        {
            var match=Regex.Match((input??"").Trim().ToUpperInvariant(),@"^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})$");
            if(!match.Success || int.Parse(match.Groups[2].Value)>1048576 ||
                match.Groups[1].Value.Aggregate(0,(n,c)=>26*n+c-'A'+1)>16384)
                throw new InvalidDataException("不是有效的单个 A1 地址："+input);
            return match.Groups[1].Value+match.Groups[2].Value;
        }
        static MappingDocument ReadCsv(string file)
        {
            var rows=new List<MappingField>();
            int line=0,columns=0;
            foreach(string row in File.ReadLines(file,new UTF8Encoding(false,true)))
            {
                line++;
                if(string.IsNullOrWhiteSpace(row))continue;
                var parts=new List<string>();
                var value=new StringBuilder();bool quoted=false;
                for(int i=0;i<row.Length;i++)
                {
                    char c=row[i];
                    if(c=='"'){
                        if(quoted && i+1<row.Length && row[i+1]=='"'){value.Append('"');i++;}
                        else quoted=!quoted;
                    } else if(c==',' && !quoted){parts.Add(value.ToString().Trim());value.Clear();}
                    else value.Append(c);
                }
                parts.Add(value.ToString().Trim());
                if(quoted||parts.Count<3||parts.Count>4)throw new InvalidDataException("CSV 第 "+line+" 行格式错误。");
                if(line==1){
                    columns=parts.Count;
                    if(!Regex.IsMatch(string.Join(",",parts),@"^id,sheet,cell(,writable)?$",RegexOptions.IgnoreCase))
                        throw new InvalidDataException("CSV 表头请使用 id,sheet,cell,writable");
                    continue;
                }
                if(parts.Count!=columns)throw new InvalidDataException("CSV 列数与表头不一致，行 "+line);
                string flag=parts.Count==4?parts[3].ToLowerInvariant():"";
                if(!new[]{"","true","false","1","0"}.Contains(flag))throw new InvalidDataException("第 "+line+" 行 writable 请填 true 或 false。");
                rows.Add(new MappingField{id=parts[0],sheet=parts[1],cell=parts[2],writable=flag=="true"||flag=="1"});
            }
            return new MappingDocument{fields=rows};
        }
        static void VerifyMappings(string path,List<ExcelLinkInfo> links)
        {
            using(var source=new Source(path,links.Select(x=>x.Metadata)))
            {
                foreach(var l in links) {
                    var m=l.Metadata;
                    try {
                        var raw=source.Read(m);
                        m.Baseline=m.Writable?Stamp(raw):"";
                        l.CurrentValue=FormatValue(raw,m);
                    }
                    catch(Exception ex){throw new InvalidDataException(m.FieldId+" · "+m.SheetName+"!"+m.Address+" "+ex.Message);}
                }
            }
        }
        internal string ImportFields(string file)
        {
            dynamic doc=Editable();
            var links=GetDocumentLinks();
            if(links.Count==0)throw new InvalidOperationException("请先在 Word 输入 {{字段名}} 并点击监测字段。");
            bool excel=CI.Equals(Path.GetExtension(file),".xlsx");
            MappingDocument map=excel?ReadXlsx(file):CI.Equals(Path.GetExtension(file),".csv")?ReadCsv(file):ReadMapping(file);
            if(excel && map.fields.Count==0)return "尚未填写映射。请在 Mapping 的 B、C 列填入工作表和单元格，保存后再导入。";
            if(map==null || map.fields==null || map.fields.Count==0)throw new InvalidDataException("缺少字段映射。");
            string path=excel?null:SelectionPath();
            if(excel && string.IsNullOrWhiteSpace(map.workbook)){
                using(var dlg=new OpenFileDialog{Title="为本次映射选择数据底稿（不要选映射文件）",Filter="Excel 底稿|*.xlsx;*.xlsm",InitialDirectory=Path.GetDirectoryName(Path.GetFullPath(file))}){
                    if(dlg.ShowDialog()!=DialogResult.OK)return "已取消导入。";
                    path=dlg.FileName;
                }
            }
            if(string.IsNullOrWhiteSpace(path) && !string.IsNullOrWhiteSpace(map.workbook))
                path=Path.Combine(Path.GetDirectoryName(Path.GetFullPath(file)),map.workbook);
            if(string.IsNullOrWhiteSpace(path)){
                var books=links.Where(x=>x.Metadata.Mapped).Select(x=>x.Metadata.WorkbookPath).Distinct(CI).ToList();
                if(books.Count==1)path=books[0];
            }
            path=CheckPath(path);
            if(CI.Equals(path,Path.GetFullPath(file)))throw new InvalidDataException("请选数据底稿，不能将映射文件本身作为来源。");
            if(!object.ReferenceEquals((object)doc,(object)Editable()))throw new InvalidOperationException("活动文档已切换。");
            var byId=new Dictionary<string,MappingField>(CI);
            foreach(var f in map.fields)
            {
                if(f==null || !Regex.IsMatch(f.id??"","^"+FieldPattern+"$") || string.IsNullOrWhiteSpace(f.sheet))
                    throw new InvalidDataException("映射的 id 或 sheet 无效。");
                if(byId.ContainsKey(f.id))throw new InvalidDataException("重复的字段名 "+f.id+"，未导入。");
                f.cell=Address(f.cell);
                byId.Add(f.id,f);
            }
            var matched=new List<ExcelLinkInfo>();
            int changes=0;
            foreach(var l in links){
                var m=l.Metadata;
                MappingField f;
                if(!byId.TryGetValue(m.FieldId,out f))continue;
                if(m.LinkId.StartsWith("LEGACY|")) throw new InvalidOperationException("请勿使用 LEGACY 作为映射名称。");
                if(m.Mapped && (!CI.Equals(m.WorkbookPath,path)||!CI.Equals(m.SheetName,f.sheet)||!CI.Equals(m.Address,f.cell)))changes++;
                if(!m.Mapped && m.FormatKind=="Auto" && !string.IsNullOrWhiteSpace(f.word_display))
                {
                    var sample=f.word_display;
                    bool percent=sample.Contains("%");
                    m.FormatKind=percent?"Percent":"Number";
                    m.Thousands=!percent;
                    m.ZeroAsDash=sample.Trim()=="-";
                    m.NegativeParentheses=sample.Trim().StartsWith("(");
                    m.Decimals=Math.Min(8,Regex.Match(sample,@"\.(\d+)").Groups[1].Length);
                }
                m.WorkbookPath=path;m.SheetName=f.sheet;m.Address=f.cell;m.Writable=f.writable;
                matched.Add(l);
            }
            if(matched.Count==0)throw new InvalidDataException("没有同名字段，未更改 Word。请检查映射的 id。");
            var unused=byId.Keys.Except(links.Select(x=>x.Metadata.FieldId),CI).ToList();
            var missing=links.Where(x=>!x.Metadata.Mapped).Select(x=>x.Metadata.FieldId).Distinct(CI).ToList();
            if(excel && unused.Count>0)throw new InvalidDataException("下列已填字段在 Word 中不存在，请核对文件或字段名："+string.Join("、",unused.Take(8)));
            string summary="匹配 "+matched.Count+" 处，改源 "+changes+" 处，允许申请回写 "+matched.Count(x=>x.Metadata.Writable)+" 处。";
            string rest="待映射 "+missing.Count+" 个字段名，文件中未使用 "+unused.Count+" 个。";
            if(!Confirm("从以下底稿读取已保存的值并更新 Word？\n"+path+"\n"+summary+"\n"+rest+
                "\n\n"+string.Join("\n",matched.Select(x=>x.Metadata).GroupBy(x=>x.FieldId,CI).Take(12).Select(g=>g.Key+" → "+g.First().SheetName+"!"+g.First().Address+(g.First().Writable?" [可申请回写]":"")))+
                "\n\n同名字段全部匹配，忽略文件中的旧表格坐标。"))return "已取消导入。";
            if(!object.ReferenceEquals((object)doc,(object)Editable()))throw new InvalidOperationException("活动文档已切换。");
            try { VerifyMappings(path,matched); }
            catch (InvalidDataException e) {
                var row=map.fields.FirstOrDefault(x=>e.Message.StartsWith(x.id+" · ",StringComparison.OrdinalIgnoreCase));
                if(excel && row!=null)throw new InvalidDataException("Mapping 第 "+row.Line+" 行，"+e.Message+" 本次没有导入。");
                throw;
            }
            if(!object.ReferenceEquals((object)doc,(object)Editable()))throw new InvalidOperationException("活动文档已切换。");
            var undo=_wordApplication.UndoRecord;
            undo.StartCustomRecord("按名称导入映射");
            try{
                foreach(var l in matched){
                    dynamic control=ControlFor(l);
                    SaveMetadata(doc,l.Metadata);
                    if((string)control.Range.Text!=l.CurrentValue)control.Range.Text=l.CurrentValue;
                }
                if(!excel || string.IsNullOrEmpty(SelectionPath())) StorePath(path);
            }finally{undo.EndCustomRecord();}
            return summary+"\n"+rest+(missing.Count==0?"":"\n待映射："+string.Join(", ",missing.Take(3))+(missing.Count>3?" 等":""))+(unused.Count==0?"":"\n未使用："+string.Join(", ",unused));
        }
        dynamic ControlFor(ExcelLinkInfo row)
        {
            dynamic control=GetWordItem(CurrentDocument().ContentControls,row.ControlIndex);
            if((string)control.Tag!=TagPrefix+row.Metadata.LinkId && "LEGACY|"+(string)control.Tag!=row.Metadata.LinkId)
                throw new InvalidOperationException("字段位置已变化，请重新监测。");
            return control;
        }
        internal void Locate(ExcelLinkInfo row){ControlFor(row).Range.Select();}
        internal string UpdateWord(ExcelLinkInfo row,string input)
        {
            Editable();
            var m=row.Metadata;
            var rows=GetDocumentLinks().Where(x=>CI.Equals(x.Metadata.FieldId,m.FieldId)&&
                (m.FieldId!="LEGACY"||x.ControlIndex==row.ControlIndex)).ToList();
            if(!rows.Any(x=>x.Metadata.LinkId==m.LinkId && x.CurrentValue==row.CurrentValue))
                throw new InvalidOperationException("Word 原值已变化，请重新监测。");
            object raw=ParseInput(input,m);
            if(rows.Count>1&&!Confirm("仅更新 Word 中的 "+m.FieldId+" 共 "+rows.Count+" 处？\n新值 "+input+"\n不会写入 Excel。"))return "已取消。";
            dynamic undo=_wordApplication.UndoRecord;
            undo.StartCustomRecord("更新 Word 字段");
            try{foreach(var l in rows){dynamic cc=ControlFor(l);cc.Range.Text=FormatValue(raw,l.Metadata);}}
            finally {undo.EndCustomRecord();}
            return "已更新 Word "+rows.Count+" 处。Excel 未改动。下次全文刷新将采用底稿值。";
        }
    }
}
