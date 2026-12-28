using System;
using System.Collections;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Diagnostics;

namespace Ecc {
 public static class ConfigFiles {
  static readonly object[] SaveLocks=CreateLocks();
  static object[] CreateLocks(){var result=new object[64];for(int i=0;i<result.Length;i++)result[i]=new object();return result;}
  public static void Report(object operation,string stage,long done=-1,long total=0){if(operation!=null)operation.GetType().GetMethod("Report",new[]{typeof(string),typeof(long),typeof(long)}).Invoke(operation,new object[]{stage,done,total});}
  public static void Check(object operation){if(operation==null)return;try{operation.GetType().GetMethod("ThrowIfCancellationRequested").Invoke(operation,null);}catch(System.Reflection.TargetInvocationException ex){throw ex.InnerException;}}
  public static void Decision(object operation,string decision,long count=0){
   // Optional on lightweight callers. Diagnostic failures never alter file operations.
   try{if(operation==null)return;var method=operation.GetType().GetMethod("TraceDecision",new[]{typeof(string),typeof(long)});if(method!=null)method.Invoke(operation,new object[]{decision,count});}catch{}
  }
  public static string PathFor(string root,string name){
   if(String.IsNullOrWhiteSpace(name)||Path.GetFileName(name)!=name||name.IndexOf(':')>=0)throw new IOException("Invalid config filename.");
   string prefix=Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar)+Path.DirectorySeparatorChar;
   string path=Path.GetFullPath(Path.Combine(prefix,name));
   if(!path.StartsWith(prefix,StringComparison.OrdinalIgnoreCase))throw new IOException("Config path escapes its folder.");
   if(File.Exists(path)&&(File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0)throw new IOException("Config file is a reparse point; use an external editor.");
   return path;
  }
  public static string Hash(byte[] bytes){using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-","");}
  // Also compiled alone by Add-Type. The desktop worker owns the optional numeric collector.
  private static void RecordWorkerSpan(string name, long since, bool failed) {
      try {
          var work=AppDomain.CurrentDomain.GetData("Ecc.WorkerTiming") as System.Collections.Hashtable;
          if(work==null)return;
          double ms=(System.Diagnostics.Stopwatch.GetTimestamp()-since)*1000.0/System.Diagnostics.Stopwatch.Frequency;
          lock(work.SyncRoot) {
              var row=work[name] as System.Collections.Hashtable;
              if(row==null)work[name]=row=new System.Collections.Hashtable();
              row["calls"]=Convert.ToInt32(row["calls"])+1;
              row["errors"]=Convert.ToInt32(row["errors"])+(failed?1:0);
              row["ms"]=Convert.ToDouble(row["ms"])+ms;
          }
      } catch(Exception) { /* Timing must never affect the caller. */ }
  }
  public static Hashtable Read(string path,object operation){
      long since=System.Diagnostics.Stopwatch.GetTimestamp();
      bool failed=true;
      try {
          var value=ReadMeasured(path, operation);
          failed=false;
          return value;
      } finally { RecordWorkerSpan("ConfigFiles.Read",since,failed); }
  }
  private static Hashtable ReadMeasured(string path,object operation) {
   Decision(operation,"config-read-start");
   byte[] bytes;
   using(var input=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read)){
    if(input.Length>1048576){Decision(operation,"config-read-size-refused",input.Length);throw new IOException("File is larger than 1 MB. Use an external editor.");}
    bytes=new byte[(int)input.Length];int offset=0;
    while(offset<bytes.Length){Check(operation);int count=input.Read(bytes,offset,Math.Min(65536,bytes.Length-offset));if(count==0)throw new IOException("Config file changed while reading.");offset+=count;Report(operation,"Reading "+Path.GetFileName(path),offset,bytes.Length);}
   }
   Decision(operation,"config-read-bytes-ready",bytes.Length);
   Encoding encoding;int skip=0;bool bom=false;
   if(bytes.Length>=4&&bytes[0]==255&&bytes[1]==254&&bytes[2]==0&&bytes[3]==0){encoding=new UTF32Encoding(false,true,true);skip=4;bom=true;}
   else if(bytes.Length>=4&&bytes[0]==0&&bytes[1]==0&&bytes[2]==254&&bytes[3]==255){encoding=new UTF32Encoding(true,true,true);skip=4;bom=true;}
   else if(bytes.Length>=3&&bytes[0]==239&&bytes[1]==187&&bytes[2]==191){encoding=new UTF8Encoding(true,true);skip=3;bom=true;}
   else if(bytes.Length>=2&&bytes[0]==255&&bytes[1]==254){encoding=new UnicodeEncoding(false,true,true);skip=2;bom=true;}
   else if(bytes.Length>=2&&bytes[0]==254&&bytes[1]==255){encoding=new UnicodeEncoding(true,true,true);skip=2;bom=true;}
   else{encoding=new UTF8Encoding(false,true);try{encoding.GetString(bytes);}catch(DecoderFallbackException){encoding=Encoding.GetEncoding(Encoding.Default.CodePage,EncoderFallback.ExceptionFallback,DecoderFallback.ExceptionFallback);}}
   string content=encoding.GetString(bytes,skip,bytes.Length-skip);
   Decision(operation,"config-read-decoded",encoding.CodePage);
   return new Hashtable{{"Text",content},{"Hash",Hash(bytes)},{"CodePage",encoding.CodePage},{"Bom",bom},{"NewLine",content.Contains("\r\n")?"\r\n":content.Contains("\n")?"\n":content.Contains("\r")?"\r":Environment.NewLine}};
  }
  static byte[] Encode(string text,int codePage,bool bom){
   Encoding encoding=Encoding.GetEncoding(codePage,EncoderFallback.ExceptionFallback,DecoderFallback.ExceptionFallback);
   byte[] payload=encoding.GetBytes(text),prefix=bom?encoding.GetPreamble():new byte[0];byte[] bytes=new byte[prefix.Length+payload.Length];Buffer.BlockCopy(prefix,0,bytes,0,prefix.Length);Buffer.BlockCopy(payload,0,bytes,prefix.Length,payload.Length);return bytes;
  }
  // Private file/error references remain with the caller's receipt. The optional
  // diagnostic codec copies a fixed scalar schema, never these paths or errors.
  public static Hashtable NewSaveReceipt(){return new Hashtable{
   {"OwnerId",Guid.NewGuid().ToString("N")},{"NativeStarted",DateTime.UtcNow},{"NativeElapsedMs",null},
   {"Phase","not_started"},{"Commit","not_attempted"},{"Verification","not_verified"},
   {"Backup","not_attempted"},{"Temp","not_created"},{"Phases",new Hashtable()},
   {"PrimaryFailure",null},{"CleanupFailure",null},{"DocumentFailure",null},{"Model","not_attempted"}};}
  static T SavePhase<T>(Hashtable receipt,string phase,Func<T> work){
   receipt["Phase"]=phase;var watch=Stopwatch.StartNew();
   try{return work();}finally{watch.Stop();((Hashtable)receipt["Phases"])[phase]=watch.Elapsed.TotalMilliseconds;}
  }
  static void SavePhase(Hashtable receipt,string phase,Action work){SavePhase<object>(receipt,phase,()=>{work();return null;});}
  static void RetainSaveError(Exception error,Hashtable receipt){try{error.Data["Ecc.ConfigSaveReceipt"]=receipt;}catch{}}
  static void ObserveSave(Hashtable receipt,object operation,string transition){
   // ConfigFiles can be loaded independently. Diagnostics is optional and may
   // be absent or fail; observation must not change file IO or exception flow.
   try{foreach(var assembly in AppDomain.CurrentDomain.GetAssemblies()){
    var type=assembly.GetType("Ecc.Diagnostics",false);if(type==null)continue;
    var method=type.GetMethod("ConfigSaveBoundary",new[]{typeof(IDictionary),typeof(object),typeof(string)});
    if(method!=null)method.Invoke(null,new object[]{receipt,operation,transition});break;
   }}catch{}
  }
  public static Hashtable Save(string root,string name,string text,string expectedHash,int codePage,bool bom,object operation){
   return Save(root,name,text,expectedHash,codePage,bom,operation,NewSaveReceipt());
  }
  public static Hashtable Save(string root,string name,string text,string expectedHash,int codePage,bool bom,object operation,Hashtable receipt){
      long since=System.Diagnostics.Stopwatch.GetTimestamp();
      bool failed=true;
      try {
          var value=SaveMeasured(root, name, text, expectedHash, codePage, bom, operation, receipt);
          failed=false;
          return value;
      } finally { RecordWorkerSpan("ConfigFiles.Save",since,failed); }
  }
  private static Hashtable SaveMeasured(string root,string name,string text,string expectedHash,int codePage,bool bom,object operation,Hashtable receipt) {
   if(receipt==null)receipt=NewSaveReceipt();
   var elapsed=Stopwatch.StartNew();receipt["NativeStarted"]=DateTime.UtcNow;ObserveSave(receipt,operation,"native_started");
   try{
    string full=SavePhase(receipt,"path_validation",()=>PathFor(root,name));int slot=(StringComparer.OrdinalIgnoreCase.GetHashCode(full)&Int32.MaxValue)%SaveLocks.Length;
    Report(operation,"Waiting for config file access");Decision(operation,"config-save-lock-wait");
    receipt["Phase"]="lock_wait";var wait=Stopwatch.StartNew();
    lock(SaveLocks[slot]){wait.Stop();((Hashtable)receipt["Phases"])["lock_wait"]=wait.Elapsed.TotalMilliseconds;Decision(operation,"config-save-lock-acquired");return SaveCore(root,name,text,expectedHash,codePage,bom,operation,receipt);}
   }catch(Exception ex){if(!Object.ReferenceEquals(ex,receipt["CleanupFailure"]))receipt["PrimaryFailure"]=ex;RetainSaveError(ex,receipt);throw;}
   finally{elapsed.Stop();receipt["NativeElapsedMs"]=elapsed.Elapsed.TotalMilliseconds;receipt["NativeEnded"]=DateTime.UtcNow;ObserveSave(receipt,operation,"native_finished");}
  }
  // Create uses the same scalar phase/commit vocabulary as Save. Its codec omits
  // model/backup fields; Move still refuses overwrite and keeps cancellation.
  public static Hashtable NewCreateReceipt(){return NewSaveReceipt();}
  static void ObserveCreate(Hashtable receipt,object operation,string transition){
   try{foreach(var assembly in AppDomain.CurrentDomain.GetAssemblies()){
    var type=assembly.GetType("Ecc.Diagnostics",false);if(type==null)continue;
    var method=type.GetMethod("ConfigCreateBoundary",new[]{typeof(IDictionary),typeof(object),typeof(string)});
    if(method!=null)method.Invoke(null,new object[]{receipt,operation,transition});break;
   }}catch{} // Optional observation cannot replace a file/cancellation error.
  }
  static void RetainCreateError(Exception error,Hashtable receipt){
   // PowerShell can unwrap reflection exceptions at the public call boundary.
   // Keep the same private receipt on each original cause without rethrowing a
   // replacement exception or losing verified-commit evidence during unwrapping.
   while(error!=null){try{error.Data["Ecc.ConfigCreateReceipt"]=receipt;}catch{}error=error.InnerException;}
  }
  public static Hashtable Create(string root,string name,string text,object operation){return Create(root,name,text,operation,NewCreateReceipt());}
  public static Hashtable Create(string root,string name,string text,object operation,Hashtable receipt){
      return CreateWithBytes(root,name,()=>Encode(text,65001,true),operation,receipt);
  }
  // A removed profile has already been reviewed. Preserve its exact bytes, even
  // when adding a UTF-8 preamble would push a legal file past the editor limit.
  public static Hashtable RestoreRemoved(string root,string name,string copyName,string expectedHash,object operation){
      return CreateWithBytes(root,name,()=>{
          string path=PathFor(root,copyName);
          using(var input=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read)){
              if(input.Length>1048576)throw new IOException("Recovery copy exceeds the 1 MB limit.");
              byte[] bytes=new BinaryReader(input).ReadBytes((int)input.Length);
              if(Hash(bytes)!=expectedHash)throw new IOException("Recovery copy changed. Reload before restoring.");
              return bytes;
          }
      },operation,NewCreateReceipt());
  }
  static Hashtable CreateWithBytes(string root,string name,Func<byte[]> getBytes,object operation,Hashtable receipt){
      long since=System.Diagnostics.Stopwatch.GetTimestamp();
      bool failed=true;
      try {
          var value=CreateMeasured(root, name, getBytes, operation, receipt);
          failed=false;
          return value;
      } finally { RecordWorkerSpan("ConfigFiles.Create",since,failed); }
  }
  private static Hashtable CreateMeasured(string root,string name,Func<byte[]> getBytes,object operation,Hashtable receipt) {
   if(receipt==null)receipt=NewCreateReceipt();var elapsed=Stopwatch.StartNew();receipt["NativeStarted"]=DateTime.UtcNow;ObserveCreate(receipt,operation,"started");
   string temp=null;Exception primary=null;
   try{
    string path=SavePhase(receipt,"path_validation",()=>PathFor(root,name));byte[] bytes=SavePhase(receipt,"encoding",getBytes);
    SavePhase(receipt,"validation",()=>{if(bytes.Length>1048576)throw new IOException("New profile exceeds the 1 MB limit.");if(File.Exists(path)||Directory.Exists(path))throw new IOException("A profile file already exists: "+name);});
    temp=PathFor(root,name+".ecc-"+Guid.NewGuid().ToString("N")+".tmp");receipt["TempPath"]=temp;
    SavePhase(receipt,"temp_write",()=>{Check(operation);Report(operation,"Writing new profile",0,bytes.Length);receipt["Temp"]="creation_attempted";
     using(var output=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){output.Write(bytes,0,bytes.Length);output.Flush(true);}receipt["Temp"]="write_returned";});
    string hash=SavePhase(receipt,"temp_verify",()=>{string h=Hash(bytes);if(Hash(File.ReadAllBytes(temp))!=h)throw new IOException("New profile verification failed.");return h;});
    SavePhase(receipt,"commit",()=>{Check(operation);Report(operation,"Committing new profile");
     // Move without replacement rejects a destination created after validation.
     receipt["Commit"]="attempted";File.Move(temp,path);receipt["Commit"]="returned";receipt["Temp"]="consumed_by_move";});
    SavePhase(receipt,"verification",()=>{if(Hash(File.ReadAllBytes(path))!=hash)throw new IOException("New profile was committed but changed before verification: "+path);receipt["Verification"]="verified";});
    Report(operation,"Profile created",bytes.Length,bytes.Length);
    return new Hashtable{{"Hash",hash},{"Path",path},{"CreateReceipt",receipt}};
   }catch(Exception ex){primary=ex;receipt["PrimaryFailure"]=ex;RetainCreateError(ex,receipt);throw;}
   finally{
    string phase=(string)receipt["Phase"];
    try{
     if(temp!=null)SavePhase(receipt,"cleanup",()=>{if(File.Exists(temp)){File.Delete(temp);receipt["Temp"]="delete_returned";}else if((string)receipt["Temp"]!="consumed_by_move")receipt["Temp"]="absent_observed";});
    }catch(Exception cleanup){receipt["CleanupFailure"]=cleanup;receipt["Temp"]="retained_unknown";
     if(primary!=null){try{primary.Data["Ecc.ConfigCreateCleanupFailure"]=cleanup;}catch{}}else{RetainCreateError(cleanup,receipt);throw;}
    }finally{receipt["Phase"]=primary==null && receipt["CleanupFailure"]!=null?"cleanup":phase;elapsed.Stop();receipt["NativeElapsedMs"]=elapsed.Elapsed.TotalMilliseconds;receipt["NativeEnded"]=DateTime.UtcNow;ObserveCreate(receipt,operation,"finished");}
   }
  }
  public static Hashtable Remove(string root,string name,string expectedHash,object operation){
      long since=System.Diagnostics.Stopwatch.GetTimestamp();
      bool failed=true;
      try {
          var value=RemoveMeasured(root, name, expectedHash, operation);
          failed=false;
          return value;
      } finally { RecordWorkerSpan("ConfigFiles.Remove",since,failed); }
  }
  private static Hashtable RemoveMeasured(string root,string name,string expectedHash,object operation) {
   string path=PathFor(root,name);int slot=(StringComparer.OrdinalIgnoreCase.GetHashCode(path)&Int32.MaxValue)%SaveLocks.Length;
   Report(operation,"Waiting for profile file access");
   lock(SaveLocks[slot]){
    Check(operation);
    if(String.IsNullOrEmpty(expectedHash))throw new IOException("Profile checksum is missing. Reload before removing it.");
    Report(operation,"Checking profile before removal");
    if(!File.Exists(path)||Hash(File.ReadAllBytes(path))!=expectedHash)throw new IOException("Profile changed or disappeared. Reload before removing it.");
    string recovery=PathFor(root,name+".ecc-"+Guid.NewGuid().ToString("N")+".removed");
    Check(operation);Report(operation,"Moving profile to its recovery copy");
    File.Move(path,recovery);
    try{
     if(Hash(File.ReadAllBytes(recovery))!=expectedHash)throw new IOException("Profile changed during removal.");
    }catch(Exception ex){
     if(!File.Exists(path)){
      try{File.Move(recovery,path);}catch(Exception restore){throw new IOException("Removal verification failed; recovery retained at "+recovery+". Restore failed: "+restore.Message,ex);}
      throw new IOException("Removal verification failed; the file was restored. Reload before retrying.",ex);
     }
     throw new IOException("Removal verification failed; another file now occupies the original path. Recovery retained at "+recovery,ex);
    }
    Report(operation,"Profile removed; recovery copy retained",1,1);
    return new Hashtable{{"Path",path},{"Recovery",recovery},{"Hash",expectedHash}};
   }
  }
  static bool Matches(FileStream input,string hash){
   if(input.Length>1048576)return false;
   using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(input)).Replace("-","")==hash;
  }
  static IOException Conflict(Hashtable receipt,object operation){
   receipt["Conflict"]=true;Decision(operation,"config-save-preparation-conflict");
   return new IOException("File changed during save preparation. Keep your edits and reload before retrying.");
  }
  static void ReplaceChecked(string root,string name,string temp,string path,string expectedHash,string draftHash,object operation,Hashtable receipt){
   // Deny in-place writes through ReplaceFile. Windows requires delete sharing
   // for replacement, so the name can still be swapped out from under this handle.
   string displaced=PathFor(root,name+".ecc-"+Guid.NewGuid().ToString("N")+".displaced");
   using(var current=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete)){
    if(!Matches(current,expectedHash))throw Conflict(receipt,operation);
    Report(operation,"Replacing verified config");
    receipt["DisplacedPath"]=displaced;receipt["Commit"]="attempted";
    File.Replace(temp,path,displaced,true);
    receipt["Commit"]="returned";receipt["Temp"]="consumed_by_replace";
    // Inspect the actual displaced bytes, not another preflight snapshot.
    using(var previous=File.Open(displaced,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete)){
     if(Matches(previous,expectedHash)){File.Delete(displaced);return;}
     IOException conflict=Conflict(receipt,operation);
     try{
      using(var live=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete)){
       if(Matches(live,draftHash)){
        // Never replace a second writer during recovery. Even a rename between
        // this check and Move is preserved and takes priority over the first edit.
        string draft=PathFor(root,name+".ecc-"+Guid.NewGuid().ToString("N")+".conflict");
        File.Move(path,draft);receipt["ConflictPath"]=draft;
        using(var moved=File.Open(draft,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete))
         File.Move(Matches(moved,draftHash)?displaced:draft,path);
       }
      }
     }catch(Exception recovery){conflict.Data["Ecc.ConfigRecoveryFailure"]=recovery;}
     throw conflict;
    }
   }
  }
  static Hashtable SaveCore(string root,string name,string text,string expectedHash,int codePage,bool bom,object operation,Hashtable receipt){
   string path=SavePhase(receipt,"validation",()=>{
    string p=PathFor(root,name);Report(operation,"Validating current file before save");
    if(String.IsNullOrEmpty(expectedHash)){Decision(operation,"config-save-hash-missing");throw new IOException("Reload this file before saving; its original checksum is missing.");}
    if(!File.Exists(p)||Hash(File.ReadAllBytes(p))!=expectedHash){receipt["Conflict"]=true;Decision(operation,"config-save-external-change");throw new IOException("File changed outside this editor. Reload it before saving; your edits remain available.");}return p;
   });
   byte[] bytes=SavePhase(receipt,"encoding",()=>{byte[] b=Encode(text,codePage,bom);if(b.Length>1048576){Decision(operation,"config-save-size-refused",b.Length);throw new IOException("Edited file exceeds the 1 MB limit.");}return b;});
   string temp=PathFor(root,name+".ecc-"+Guid.NewGuid().ToString("N")+".tmp"),backup=PathFor(root,name+".ecc-"+Guid.NewGuid().ToString("N")+".bak");
   receipt["TempPath"]=temp;receipt["BackupPath"]=backup;Exception primary=null;
   try{
    SavePhase(receipt,"temp_write",()=>{Report(operation,"Writing and verifying temporary config",0,bytes.Length);receipt["Temp"]="creation_attempted";
     using(var output=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){output.Write(bytes,0,bytes.Length);output.Flush(true);}receipt["Temp"]="write_returned";});
    string draftHash=SavePhase(receipt,"temp_verify",()=>{string hash=Hash(bytes);if(Hash(File.ReadAllBytes(temp))!=hash)throw new IOException("Temporary config verification failed.");return hash;});
    Decision(operation,"config-temp-verified",bytes.Length);
    SavePhase(receipt,"conflict_check",()=>{if(Hash(File.ReadAllBytes(path))!=expectedHash)throw Conflict(receipt,operation);});
    SavePhase(receipt,"backup",()=>{
     receipt["Backup"]="copy_attempted";File.Copy(path,backup,false);receipt["Backup"]="copy_returned";
     if(Hash(File.ReadAllBytes(backup))!=expectedHash)throw new IOException("Recovery copy verification failed. Your edits were not written.");
    });Decision(operation,"config-backup-ready");
    SavePhase(receipt,"replace",()=>ReplaceChecked(root,name,temp,path,expectedHash,draftHash,operation,receipt));Decision(operation,"config-replace-finished");
    SavePhase(receipt,"verification",()=>{if(Hash(File.ReadAllBytes(path))!=draftHash){receipt["Conflict"]=true;throw new IOException("Config was replaced, but changed before verification completed. Reload before retrying. Original recovery copy: "+backup);}receipt["Verification"]="verified";});
    Decision(operation,"config-save-verified",bytes.Length);
    Report(operation,"Config saved",bytes.Length,bytes.Length);
    return new Hashtable{{"Hash",draftHash},{"Backup",backup},{"Text",text},{"SaveReceipt",receipt}};
   }catch(Exception ex){primary=ex;receipt["PrimaryFailure"]=ex;throw;}
   finally{
    // The current call owns this temporary path. Keep its private receipt on a
    // failure; an uncertain delete does not prove release and is not retried.
    // A second cleanup exception must never replace the original save failure.
    string failedPhase=(string)receipt["Phase"];
    try{SavePhase(receipt,"cleanup",()=>{if(File.Exists(temp)){File.Delete(temp);receipt["Temp"]="delete_returned";Decision(operation,"config-temp-cleaned");}else if((string)receipt["Temp"]!="consumed_by_replace")receipt["Temp"]="absent_observed";});}
    catch(Exception cleanup){receipt["CleanupFailure"]=cleanup;receipt["Temp"]="retained_unknown";
     if(primary!=null){try{primary.Data["Ecc.ConfigSaveCleanupFailure"]=cleanup;}catch{}}else{RetainSaveError(cleanup,receipt);throw;}
    }finally{receipt["Phase"]=primary==null && receipt["CleanupFailure"]!=null?"cleanup":failedPhase;}
   }
  }
 }
}
