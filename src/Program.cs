using DocRefract.Core.Model;
using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using DocRefract.Core;

Console.OutputEncoding = new UTF8Encoding(false);
const string usage = """
    docx-diff 原稿.docx 改稿.docx [--out 目录] [--json | --unified | --markdown]
    docx-diff verify 基准稿.docx 建议稿.docx 结果稿.docx [--out 目录] [--json] [--stat]
    三稿默认 final，--base-view / --suggestion-view / --result-view 可选 original 或 final
    三稿复核返回 0 表示无待复核项，1 表示有待复核项，2 表示出错
    docx-diff revisions 修订稿.docx [--out 目录] [--json]
    docx-diff suggest prepare|preview|apply ...  导出可改写段落、预览结构化建议或将所选建议另存为新副本
    docx-diff suggest --help  显示结构化建议用法
    --view markup|original|final  两稿修订视图（默认 markup），可用 --before-view / --after-view 分别指定
    docx-diff 正文.docx --references [--si 补充材料.docx] [--json]
    --risks 仅列出需要核查的数值、格式、公式、引用和表格等变化
    --include-risks 保留全部差异并附上风险提示
    --numbers 数值变化  --bookmarks 书签变化  --si 联查改稿和补充材料
    --references 仅输出改稿引用核查结果，发现疑点返回 1
    --stat 仅统计，--check 仅检查提取警告，可组合并加 --json
    --only content,format,layout,structure,media,visual  选择类别
    --ignore-format  --ignore-layout  --section 标题关键词  --context 段数(0–100)
    默认写 report/index.html 和 diff.json，覆盖同名报告。标准输出模式加 --out 可同时写报告。
    --version 显示版本。筛选后按入选记录决定退出码。
    退出码 0 无差异，1 有差异，2 出错。
    """;
var assembly = Assembly.GetExecutingAssembly();
var version = "v" + assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()!.InformationalVersion;
if (args is ["--version"]) { Console.WriteLine($"docx-diff {version} · JSON {DiffReport.CurrentSchemaVersion}"); return 0; }
if (args is ["--help"] or ["-h"] or [])
{
    Console.WriteLine(usage);
    return args.Length == 0 ? 2 : 0;
}

try
{
    var serializer=new JsonSerializerOptions
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.CamelCase) },
        WriteIndented = true,
        NewLine = "\n",
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.Create(System.Text.Unicode.UnicodeRanges.All)
    };
    if (args[0]=="suggest") return SuggestOptions.Run(args,serializer);
    if (args[0]=="verify")
    {
        var verify=new VerifyOptions(args);
        var result=verify.Run(version);
        var stats=result.Summary;
        string? jsonResult=null;
        string Json()=>jsonResult??=JsonSerializer.Serialize(result,serializer)+"\n";
        if (verify.Output!=null || !verify.Json && !verify.Stat)
        {
            var folder=Directory.CreateDirectory(verify.Output??"verification").FullName;
            var html=Review.Verification(result);
            WriteFile(Path.Combine(folder,"verify.json"),Json());
            WriteFile(Path.Combine(folder,"index.html"),html);
            if (!verify.Json && !verify.Stat) Console.WriteLine(Path.Combine(folder,"index.html"));
        }
        if (verify.Json)
        {
            if(verify.Stat) Console.WriteLine(JsonSerializer.Serialize(new {result.SchemaVersion,result.ToolVersion,
                result.Base,result.Suggestion,result.Result,result.Summary,result.NeedsReview,result.Warnings},serializer));
            else Console.Write(Json());
        }
        else
        {
            Console.WriteLine($"共 {stats.Total} 项 · 已采纳 {stats.Accepted} · 未采纳 {stats.Rejected} · 部分采纳 {stats.Partial} · 另有改写 {stats.Rewritten} · 无法确定 {stats.Uncertain} · 额外修改 {stats.Extra} · 风险提示 {stats.WithRisks}");
            foreach(var warning in result.Warnings) Console.Error.WriteLine(warning);
        }
        return result.NeedsReview ? 1 : 0;
    }
    if (args.Length < 2) throw new ArgumentException(usage);
    bool revisions = args[0] == "revisions";
    if (revisions) args[0] = args[1];
    if(args[1].StartsWith("--") && args.Contains("--references")) args=[args[0],..args];
    var options=new AgentOptions(args, revisions);
    var report=options.Select(new ComparisonService().Compare(args[0],args[1],options.Views));
    report=report with { Engine=report.Engine with { ToolVersion=version } };
    string? output=options.Output;
    bool stdout=options.Stdout;
    string? json=null;
    string FullJson()=>json??=JsonSerializer.Serialize(report,serializer);
    if (!stdout || output != null)
    {
        var folder = Directory.CreateDirectory(output ?? "report").FullName;
        using var reader = new StreamReader(assembly.GetManifestResourceStream(
            assembly.GetManifestResourceNames().Single(n => n.EndsWith(".Report.html")))!);
        using var before = new Preview(args[0]);
        using var after = new Preview(args[1]);
        var html = Review.Render(report, reader.ReadToEnd(),before,after);
        WriteFile(Path.Combine(folder, "diff.json"), FullJson() + "\n");
        WriteFile(Path.Combine(folder, "index.html"), html);
        if (!stdout)
        {
            Console.WriteLine($"发现 {report.Changes.Count} 处差异");
            Console.WriteLine(Path.Combine(folder, "index.html"));
            Console.WriteLine(Path.Combine(folder, "diff.json"));
            foreach (var warning in report.Warnings) Console.Error.WriteLine(warning);
        }
    }
    if (options.Mode=="--json")
    {
        if(options.References) Console.WriteLine(JsonSerializer.Serialize(new {report.SchemaVersion,report.SupplementName,report.Coverage,report.ReferenceIssues,report.Warnings},serializer));
        else if (!options.Check && !options.Stat) Console.Write(FullJson()+"\n");
        else if(options.Check) Console.WriteLine(JsonSerializer.Serialize(new {report.SchemaVersion,report.Filter,report.Summary,report.Coverage,report.ReferenceIssues,report.Warnings},serializer));
        else Console.WriteLine(JsonSerializer.Serialize(new {report.SchemaVersion,report.Filter,report.Summary,report.Warnings},serializer));
    }
    else if (stdout) AgentText.Print(report,options);
    if(options.References) return report.ReferenceIssues.Count>0 ? 1 : 0;
    return report.Changes.Count == 0 ? 0 : 1;
}
catch (Exception ex)
{
    Console.Error.WriteLine($"docx-diff: {ex.Message}");
    return 2;
}

static void WriteFile(string path, string text)
{
    var temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
    try
    {
        File.WriteAllText(temp, text);
        File.Move(temp, path, overwrite: true);
    }
    finally { File.Delete(temp); }
}
