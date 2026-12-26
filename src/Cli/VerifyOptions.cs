using DocRefract.Core;
using DocxDiff.Verification;

internal sealed class VerifyOptions
{
    public string? Output { get; }
    public bool Json { get; }
    public bool Stat { get; }
    private readonly string[] inputs;
    private readonly RevisionView[] views;

    public VerifyOptions(string[] args)
    {
        if(args.Length<4 || args[1..4].Any(a=>a.StartsWith("--") || string.IsNullOrWhiteSpace(a)))
            throw new ArgumentException("用法 docx-diff verify 基准稿.docx 建议稿.docx 结果稿.docx [--json] [--stat] [--out 目录]");
        inputs=args[1..4];
        RevisionView all=RevisionView.Final;
        RevisionView? b=null,c=null,d=null;
        for(int i=4;i<args.Length;i++)
        {
            string arg=args[i];
            string Value()=>i+1<args.Length && !args[i+1].StartsWith("--") && !string.IsNullOrWhiteSpace(args[i+1])
                ? args[++i] : throw new ArgumentException(arg+" 缺少参数");
            RevisionView View()=>Value() switch
            {
                "original"=>RevisionView.Original,"final"=>RevisionView.Final,
                _=>throw new ArgumentException("三稿复核视图应为 original 或 final")
            };
            switch(arg)
            {
                case "--json": Json=true; break;
                case "--stat": Stat=true; break;
                case "--out": Output=Value(); break;
                case "--view": all=View(); break;
                case "--base-view": b=View(); break;
                case "--suggestion-view": c=View(); break;
                case "--result-view": d=View(); break;
                default: throw new ArgumentException("未知三稿复核选项 "+arg);
            }
        }
        views=[b??all,c??all,d??all];
    }

    public VerificationReport Run(string version)=>Verifier.Run(inputs,views,version);
}
