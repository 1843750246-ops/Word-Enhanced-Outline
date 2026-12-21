using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
using System.Windows.Forms;
using Microsoft.Win32;
[assembly: AssemblyTitle("Word 增强大纲安装与卸载")]
[assembly: AssemblyVersion("1.5.0.0")]
[assembly: AssemblyProduct("Word 增强大纲")]
internal sealed class Setup {
    const string Title="Word 增强大纲 1.5";
    const string FileName="WordOutline15.dll";
    const string Addins=@"Microsoft\Office\Word\Addins\";
    const string Prog="LocalWordNavigator15.Connect";
    const string Pane="LocalWordNavigator15.OutlinePane";
    const string AddinKey=Addins+Prog;
    const string Com=@"Classes\";
    const string Cls=@"Classes\CLSID\";
    const string ConnectGuid="{C64B32D1-246D-4490-B617-191FA9D6241B}";
    const string PaneGuid="{BD60D4AB-E9F6-4774-8441-50916FA9AC32}";
    readonly string[] keys={Com+Prog,Cls+ConnectGuid,Com+Pane,Cls+PaneGuid,AddinKey};
    readonly RegistryKey root;
    readonly string dest,dir,uri;
    readonly byte[] data;
    internal Setup(RegistryKey software,string local){
        root=software;
        dir=Path.Combine(local,"WordTableOutline","v1.5");
        dest=Path.Combine(dir,FileName);
        uri=new Uri(dest).AbsoluteUri;
        using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream(FileName))
        using(var output=new MemoryStream()){
            if(stream==null)throw new InvalidDataException("安装包缺少 DLL。");
            stream.CopyTo(output);
            data=output.ToArray();
        }
        CheckFolder(Path.GetDirectoryName(dir));CheckFolder(dir);CheckFolder(dest);
    }
    static void CheckFolder(string p){
        if((File.Exists(p)||Directory.Exists(p))&&(File.GetAttributes(p)&FileAttributes.ReparsePoint)!=0)
            throw new IOException("路径包含重定向链接，请检查 "+p);
    }
    bool Exists(string k){using(var key=root.OpenSubKey(k)){return key!=null;}}
    string Read(string k,string name=""){using(var key=root.OpenSubKey(k)){return key==null?null:key.GetValue(name) as string;}}
    void Put(string k,string name,object value){
        using(var key=root.CreateSubKey(k)){key.SetValue(name,value);}
    }
    bool Matches(){
        return File.Exists(dest)&&new FileInfo(dest).Length==data.Length&&File.ReadAllBytes(dest).SequenceEqual(data);
    }
    bool Owned(string id,string guid){
        string server=Cls+guid+@"\InprocServer32";
        return Read(Com+id+@"\CLSID")==guid&&Read(Cls+guid+@"\ProgId")==id&&Read(server,"Class")==id
            &&Read(server,"CodeBase")==uri&&Read(server)=="mscoree.dll";
    }
    internal bool Installed(){
        if(!File.Exists(dest)&&!keys.Any(Exists))return false;
        if(!Matches()||Read(AddinKey,"FriendlyName")!="增强大纲"||!Owned(Prog,ConnectGuid)||!Owned(Pane,PaneGuid))
            throw new InvalidOperationException("发现不完整或不同的安装。请先使用原来的安装包卸载。为避免覆盖文件，操作已停止。");
        return true;
    }
    void Register(string id,string guid,string assembly){
        string k=Cls+guid;
        Put(Com+id,"",id);Put(Com+id+@"\CLSID","",guid);
        Put(k,"",id);Put(k+@"\ProgId","",id);
        string server=k+@"\InprocServer32";
        Put(server,"","mscoree.dll");Put(server,"ThreadingModel","Both");
        Put(server,"Class",id);Put(server,"Assembly",assembly);
        Put(server,"RuntimeVersion","v4.0.30319");Put(server,"CodeBase",uri);
        if(id==Pane)Put(k+@"\Control","","");
    }
    void Clear(){
        foreach(var key in keys.Reverse())root.DeleteSubKeyTree(key,false);
        if(Matches())File.Delete(dest);
        if(Directory.Exists(dir)&&Directory.GetFileSystemEntries(dir).Length==0)Directory.Delete(dir);
    }
    internal void Install(){
        if(Installed())throw new InvalidOperationException("当前账户已安装此版本。");
        foreach(string suffix in new[]{"","11","12","13","14"})
            if(Exists(Addins+"LocalWordNavigator"+suffix+".Connect"))
                throw new InvalidOperationException("检测到旧版增强大纲，请先使用原安装包卸载。");
        Directory.CreateDirectory(dir);
        using(var f=new FileStream(dest,FileMode.CreateNew,FileAccess.Write))f.Write(data,0,data.Length);
        try{
            var asm=AssemblyName.GetAssemblyName(dest);
            if(asm.Name!="WordOutline15"||asm.Version.ToString()!="1.5.0.0"||!Matches())
                throw new InvalidDataException("安装文件校验失败。");
            Register(Prog,ConnectGuid,asm.FullName);Register(Pane,PaneGuid,asm.FullName);
            Put(AddinKey,"FriendlyName","增强大纲");
            Put(AddinKey,"Description","显示当前 Word 文档的标题，包括表格中的标题。可在视图中开启。");
            Put(AddinKey,"LoadBehavior",3);
            if(!Installed())throw new IOException("注册校验失败。");
        }catch{Clear();throw;}
    }
    internal void Uninstall(){
        if(!Installed())throw new InvalidOperationException("未检测到安装。");
        Clear();
        string meta=@"Microsoft\Office\Word\AddinsData\"+Prog;
        using(var key=root.OpenSubKey(meta)){if(key==null||key.SubKeyCount!=0)return;}
        root.DeleteSubKey(meta,false);
    }
    [STAThread] static void Main(){
        Application.EnableVisualStyles();
        try{
            using(var software=Registry.CurrentUser.OpenSubKey("Software",true)){
                var installer=new Setup(software,Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData));
                bool installed=installer.Installed();
                string question=installed?"当前账户已安装增强大纲 1.5。是否卸载？\n\n如要继续使用，请选择“否”。":
                    "适用于 Windows 上的 64 位 Microsoft Word。\n请确认 Word 位数并关闭所有 Word 窗口。\n\n是否为当前账户安装增强大纲 1.5？";
                if(MessageBox.Show(question,Title,MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
                if(Process.GetProcessesByName("WINWORD").Length!=0)throw new InvalidOperationException("请先保存文档并退出 Word，然后重新运行安装程序。");
                if(installed)installer.Uninstall();else installer.Install();
                MessageBox.Show(installed?"增强大纲 1.5 已卸载。":"安装完成。打开 Word 文档后，选择“视图 → 章节导航 → 增强大纲”。",Title);
            }
        }catch(Exception ex){MessageBox.Show(ex.Message,Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);}
    }
}
