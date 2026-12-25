using System;
using System.IO;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.IO.Compression;
using System.Threading;
using System.Threading.Tasks;

namespace Excelink.Word
{
    internal sealed partial class ExcelWordLinkService
    {
        static string Stamp(object raw)
        {
            if(raw is DateTime) raw = ((DateTime)raw).ToOADate();
            if(raw is double) return "N"+((double)raw).ToString("R",CultureInfo.InvariantCulture);
            if(raw is float) return "N"+((float)raw).ToString("R",CultureInfo.InvariantCulture);
            return "S"+Convert.ToString(raw,CultureInfo.InvariantCulture);
        }
        static object ParseInput(string input,ExcelLinkMetadata m)
        {
            if(string.IsNullOrWhiteSpace(input)||input.Length>1000||input.Any(char.IsControl) || input=="{{"+m.FieldId+"}}")
                throw new InvalidDataException("请输入有效的单行值。");
            if(m.FormatKind=="Text")return input;
            string v=input.Trim();
            if(v=="-" && m.ZeroAsDash)return 0d;
            bool percent=v.EndsWith("%");
            if(percent)v=v.Substring(0,v.Length-1);
            if(v.StartsWith("(")&&v.EndsWith(")"))v="-"+v.Substring(1,v.Length-2);
            if(!Regex.IsMatch(v,@"^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$"))
            {
                if(m.FormatKind=="Auto" && !percent)return input;
                throw new InvalidDataException("请输入数值。百分比可输入 12.5%。");
            }
            if(m.FormatKind=="Auto" && Regex.IsMatch(v,@"^0\d"))return input;
            double n=double.Parse(v,NumberStyles.Number,CultureInfo.InvariantCulture);
            return percent || m.FormatKind=="Percent" ? n/100 : n;
        }
        static void CheckWritable(string path)
        {
            path = CheckPath(path);
            if(!CI.Equals(Path.GetExtension(path),".xlsx"))
                throw new InvalidOperationException("回写仅支持本地可写的 .xlsx 文件。.xls 与 .xlsm 只读。");
            FileAttributes attrs = File.GetAttributes(path);
            if((attrs & FileAttributes.ReadOnly)!=0)
                throw new InvalidOperationException("底稿为只读文件，无法回写。");
            if((attrs & FileAttributes.ReparsePoint)!=0)
                throw new InvalidOperationException("底稿位于 OneDrive 等同步盘或重解析路径。为避免覆盖冲突副本，回写只支持本机固定磁盘上的普通 .xlsx。请先复制到本地普通文件夹。");
            if(new DriveInfo(Path.GetPathRoot(path)).DriveType!=DriveType.Fixed)
                throw new InvalidOperationException("仅支持回写本地可写的 .xlsx 文件。");
            if(File.Exists(Path.Combine(Path.GetDirectoryName(path),"~$"+Path.GetFileName(path))))
                throw new IOException("请先保存并关闭 Excel。");
            using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.None))
            using(var zip=new ZipArchive(stream,ZipArchiveMode.Read))
            {
                if(zip.Entries.Any(e=>e.FullName=="xl/connections.xml"||e.FullName.EndsWith("vbaProject.bin",StringComparison.OrdinalIgnoreCase)
                    ||e.FullName.StartsWith("xl/queryTables/")||e.FullName.StartsWith("_xmlsignatures/")))
                    throw new InvalidDataException("包含数据连接、宏或数字签名的底稿只支持读取。");
            }
        }
        static string Fingerprint(string path)
        {
            using(var f=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.None))
            using(var sha=SHA256.Create())return Convert.ToBase64String(sha.ComputeHash(f));
        }
        internal string WriteExcel(ExcelLinkInfo row,string input)
        {
            Editable();
            EnsureUsable(row);
            var m=row.Metadata;
            if(!m.Mapped||!m.Writable||string.IsNullOrEmpty(m.Baseline))
                throw new InvalidOperationException("该字段未获回写权限。请先映射到输入单元格，并将 writable 设为 true。");
            var fresh=GetDocumentLinks().Single(x=>!x.Broken && x.Metadata.LinkId==m.LinkId);
            if(fresh.Metadata.ToStorage()!=m.ToStorage() || fresh.CurrentValue!=row.CurrentValue)
                throw new InvalidOperationException("字段有变化，请刷新再编辑。");
            string path=m.WorkbookPath;
            DevSession.RequireFile(path);
            CheckWritable(path);
            string version=Fingerprint(path);
            var snapshot=new SavedWorkbook(path,new[]{m});
            if(snapshot.Formula(m)) throw new InvalidOperationException("公式单元格禁止回写。");
            object old=snapshot.Read(m);
            if(Stamp(old)!=m.Baseline)throw new InvalidOperationException("Excel 原值已变化，请先更新全文档。");
            object raw=ParseInput(input,m);
            if(raw is string && Regex.IsMatch(input.TrimStart(),@"^[=+\-@']"))
                throw new InvalidDataException("拒绝写入公式或带公式前缀的文本。");
            if(Stamp(old)==Stamp(raw))return "Excel 已是该值，无需写入。";
            if(input==row.CurrentValue && FormatValue(old,m)==input)
                return "显示值未修改，已保留 Excel 原始精度。";
            if(Address(m.Address)!=m.Address)throw new InvalidDataException("请重新导入单格地址。");
            string name=Path.GetFileNameWithoutExtension(path);
            string suffix=DateTime.Now.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N").Substring(0,6);
            string backup=Path.Combine(Path.GetDirectoryName(path),name+".backup-"+suffix+".xlsx");
            string stage=Path.Combine(Path.GetDirectoryName(path),name+".candidate-"+suffix+".xlsx");
            if(!Confirm("仅回写 Excel 的一个输入单元格？\n\n"+path+"\n"+m.FieldId+" → "+m.SheetName+"!"+m.Address+
                "\nExcel 原始值："+Stamp(old).Substring(1)+"\n将写入："+Stamp(raw).Substring(1)+
                "\n\n确认后先验证候选副本，拒绝覆盖公式。替换源文件前保留备份。\n"+backup+"\n不会修改 Word。"))
                return "已取消，Excel 未改动。";
            DevSession.RequireFile(path);
            if(Fingerprint(path)!=version)throw new IOException("确认期间来源已变化，请刷新。");
            File.Copy(path,stage,false);
            try{
                if(Fingerprint(stage)!=version)throw new IOException("来源有变化。");
                if (!ConstantCellWriter.TryWrite(stage, m, old, raw))
                    WriteCandidateWithExcel(stage, m, raw);
                object saved=new SavedWorkbook(stage,new[]{m}).Read(m);
                if(Stamp(saved)!=Stamp(raw))throw new InvalidDataException("候选值的类型或精度变化，已停止。");
                DevSession.RequireFile(path);
                CheckWritable(path);
                if(Fingerprint(path)!=version) throw new IOException("写入期间底稿有变化，请刷新。");
                File.Replace(stage,path,backup,false);
            }catch(Exception e){
                try { if(File.Exists(stage)) File.Delete(stage); }
                catch { throw new IOException("未完成回写。"+e.Message+"\n候选文件："+stage, e); }
                throw new IOException("未完成回写。"+e.Message, e);
            }
            return "已回写 "+m.SheetName+"!"+m.Address+"。请更新全文档后再编辑。\n备份："+backup;
        }
        // Keep every Excel RCW on one private STA. Word must wait for Save and Close,
        // but never for shutdown of the now empty Excel instance.
        static void WriteCandidateWithExcel(string file, ExcelLinkMetadata m, object value)
        {
            var closed = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            var worker = new Thread(() =>
            {
                dynamic app = null;
                try
                {
                    app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
                    SaveAndCloseCandidate((object)app, file, m, value);
                    closed.SetResult(true);
                }
                catch (Exception error) { closed.SetException(error); }
                finally
                {
                    if ((object)app != null)
                    {
                        // Immediate Quit after closing an opened file can leave Excel's
                        // message loop unresponsive for ~60 s. Give it idle time first.
                        try { Thread.Sleep(2000); }
                        finally
                        {
                            try { app.Quit(); } catch { }
                            ReleaseCom((object)app);
                        }
                    }
                }
            }) { IsBackground = true, Name = "Excelink candidate writer" };
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
            closed.Task.GetAwaiter().GetResult();
        }

        static void SaveAndCloseCandidate(dynamic app, string file, ExcelLinkMetadata m, object value)
        {
            dynamic books=null,wb=null,sheets=null,sheet=null,cell=null;
            try{
                app.Visible=false;
                app.ScreenUpdating=false;
                app.AutomationSecurity=3;
                app.DisplayAlerts=false;
                app.EnableEvents=false;
                books=app.Workbooks;
                wb=books.Open(file,UpdateLinks:0,ReadOnly:false,AddToMru:false,IgnoreReadOnlyRecommended:true,Notify:false);
                if(wb.ReadOnly || wb.ProtectStructure || wb.MultiUserEditing || !CI.Equals((string)wb.FullName,file))
                    throw new InvalidOperationException("工作簿只读、共享或受保护。");
                sheets=wb.Worksheets;
                sheet=sheets.Item(m.SheetName);
                cell=sheet.Range[m.Address];
                if(sheet.ProtectContents || cell.MergeCells || cell.HasArray || cell.HasFormula || cell.Count!=1)
                    throw new InvalidOperationException("公式、数组、合并或受保护单元格禁止回写。");
                if(Stamp((object)cell.Value2)!=m.Baseline)throw new InvalidOperationException("输入单元格已变化或类型不支持。");
                if(value is string)cell.Value2="'"+(string)value;
                else cell.Value2=value;
                if(cell.HasFormula || Stamp((object)cell.Value2)!=Stamp(value))throw new InvalidOperationException("Excel 写入核对失败。");
                wb.Save();
                if(!wb.Saved)throw new IOException("候选工作簿无法保存。");
            }finally{
                ReleaseCom((object)cell);ReleaseCom((object)sheet);ReleaseCom((object)sheets);
                try { if ((object)wb != null) wb.Close(false); }
                finally { ReleaseCom((object)wb); ReleaseCom((object)books); }
            }
        }
    }
}
