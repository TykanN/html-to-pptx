using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

if (args.Length<2) { Console.Error.WriteLine("Pass the input PPTX, a new output JSON and optionally workbooks."); return 2; }
var fp=Path.GetFullPath(args[0]);
var log=args[1];
if (File.Exists(log)) { Console.Error.WriteLine("Use a fresh path for the schema report."); return 2; }
var val=new OpenXmlValidator(FileFormatVersions.Office2019){MaxNumberOfErrors=0};
var errors=new List<object>();
var counts=new Dictionary<string,int>();
void check(OpenXmlPackage doc,string file) {
 foreach(var v in val.Validate(doc)) {
  var id=v.Id??"";
  string desc=v.Description??"";
  string summary=desc.Length>130?desc.Substring(0,130):desc;
  counts[summary]=counts.GetValueOrDefault(summary)+1;
  errors.Add(new{file,part=v.Part?.Uri.ToString(),kind=v.ErrorType.ToString(),id,message=desc,path=v.Path?.XPath,element=v.Node?.LocalName});
 }
}
using(var d=PresentationDocument.Open(fp,false)) {
 check(d,Path.GetFileName(fp));
 Console.WriteLine($"Slide count {d.PresentationPart?.SlideParts.Count()}, presentation findings {errors.Count}");
}
if(args.Length>2) {
 using var z=ZipFile.OpenRead(fp);int n=0;
 foreach(var e in z.Entries.Where(a=>a.FullName.EndsWith(".xlsx"))){
  using var s=new MemoryStream();
  using(var r=e.Open()){r.CopyTo(s);}
  s.Position=0;
  using var book=SpreadsheetDocument.Open(s,false);check(book,e.FullName);n++;
 }
 Console.WriteLine($"Workbooks {n}");
}
File.WriteAllText(log,JsonSerializer.Serialize(errors,new JsonSerializerOptions{WriteIndented=true}));
Console.WriteLine($"Total findings {errors.Count}, {counts.Count} types");
foreach(var c in counts.OrderByDescending(x=>x.Value).Take(16)) Console.WriteLine($"{c.Value} {c.Key}");
return errors.Count>0?1:0;
