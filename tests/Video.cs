using System;
using System.IO;
using System.Threading;
using Windows.Foundation;
using Windows.Media.Editing;
using Windows.Media.MediaProperties;
using Windows.Storage;
using Windows.UI;
class Video {
 static void Wait(IAsyncInfo info){
  while(info.Status==AsyncStatus.Started)Thread.Sleep(25);
  if(info.Status==AsyncStatus.Error)throw info.ErrorCode;
 }
 static void Main(){
  string path=Path.GetFullPath("build/Test.mp4");
  File.WriteAllBytes(path,new byte[0]);
  var f=StorageFile.GetFileFromPathAsync(path);Wait(f);
  var composition=new MediaComposition();
  composition.Clips.Add(MediaClip.CreateFromColor(Colors.Blue,TimeSpan.FromSeconds(1.5)));
  var job=composition.RenderToFileAsync(f.GetResults(),MediaTrimmingPreference.Precise,MediaEncodingProfile.CreateMp4(VideoEncodingQuality.Vga));
  Wait(job);Console.WriteLine(job.GetResults());
  Console.WriteLine(Fileloom.Engine.ConvertFile(path,"wmv","build",new Fileloom.Options()));
 }
}
