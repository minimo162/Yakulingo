# Windows PowerShell 5.1 で桁落ちなく日英の数量を扱う。入力や照合結果は保持しない。
# MaskAndUnits と Audit はそれぞれ単体でも読み込まれる。ワーカーごとの再コンパイルを避ける。
if ('YakuV0.TranslationFacts' -as [type]) { return }
Add-Type -ReferencedAssemblies System,System.Core,System.Numerics -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Numerics;
using System.Text;
using System.Text.RegularExpressions;

namespace YakuV0 {
    public static class TranslationFacts {
        const RegexOptions Options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
        static Regex Rx(string s) { return new Regex(s, Options, TimeSpan.FromSeconds(2)); }
        const string Token = @"⟦#[A-Z]{3}⟧";
        const string Integer = @"(?:[0-9]+|" + Token + ")";
        const string Numeric = @"(?:[0-9]+(?:,[0-9]+)*(?:\.[0-9]+)?|\.[0-9]+|" + Token + ")";
        const string Space = @"[ \t\u00a0\u202f]*";
        static readonly Regex Number = Rx(Numeric);
        static readonly Regex WellFormed = Rx(@"\A(?:(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)(?:\.[0-9]+)?|\.[0-9]+)\z");
        static readonly Regex JaPower = Rx(@"\G"+Space+@"(?<p>[十百千]?[兆億万](?!一|全|能|歳|が一|引|事|華鏡|国|年筆)|[千百十](?!分の))");
        static readonly Regex JaNext = Rx(@"\G"+Space+@"(?<n>"+Numeric+")");
        static readonly Regex EnPower = Rx(@"\G"+Space+@"(?<p>hundred[ -]+million|trillion|billion|million|thousand|hundred|tn|bn|mn|oku|[kmbt])(?:s)?(?![a-z])");
        static readonly Regex YenLabel = Rx(@"\G"+Space+@"\(100m\s+yen\)");
        static readonly Regex Range = Rx(@"^\s*(?:[-‐‑‒–—~〜～]|to|through|から)\s*$");
        static readonly Regex Sign = Rx(@"(?:[▲△▼−﹣+‐-]|マイナス|プラス|(?<![a-z])(?:minus|plus))\s*$");
        static readonly Regex IdentifierEnd = Rx(@"[A-Za-z][A-Za-z0-9._]*-$");
        const string Codes = @"USD|JPY|EUR|GBP|CNY|RMB|CAD|AUD|HKD|NZD|SGD|TWD|KRW|CHF|INR";
        const string Symbols = @"(?:US|HK|CA|AU|NZ|NT|SG|A|C)?\$|[¥€£₩₹]";
        static readonly Regex CurrencyBefore = Rx(@"(?<![a-z])(?<c>"+Codes+@"|"+Symbols+@")\s*$");
        static readonly Regex CurrencyAfter = Rx(@"\G"+Space+@"(?<c>円|米ドル|米国ドル|カナダドル|豪ドル|豪州ドル|オーストラリアドル|香港ドル|台湾ドル|シンガポールドル|ニュージーランドドル|ドル|ユーロ|英ポンド|ポンド|人民元|中国元|ウォン|スイスフラン|ルピー|(?:"+Codes+@"|(?:U\.?S\.?\s+|Australian\s+|Canadian\s+|Hong Kong\s+|New Zealand\s+|Singapore\s+|Taiwan\s+)?dollars?|(?:Japanese\s+)?yen|euros?|(?:British\s+)?pounds?(?:\s+sterling)?|yuan|renminbi|won|Swiss\s+francs?|rupees?)(?![a-z])|"+Symbols+")");
        static readonly Dictionary<string,int> Powers = new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase) {
            {"十",1},{"百",2},{"千",3},{"万",4},{"億",8},{"兆",12},
            {"k",3},{"m",6},{"b",9},{"t",12},{"mn",6},{"bn",9},{"tn",12},{"oku",8},
            {"hundred",2},{"thousand",3},{"million",6},{"billion",9},{"trillion",12}
        };
        // 原文に由来するリテラルだけをローカルに退避する。モデルが新たに作った記号は別途検出する。
        const string Template = @"\{\{[^{}\r\n]+\}\}|\$?\{(?:[A-Za-z_][\w.-]*|\d+)(?:[,!:][^{}\r\n]*)?\}|(?<![0-9⟧])%(?:\d+\$)?[-+0#]*\d*(?:\.\d+)?[sdifuxegc](?![a-z])|%[a-z_][a-z0-9_]*%";
        const string Link = @"(?:https?://|ftp://|www\.)[a-z0-9_~:/?#\[\]@!$&'()*+,;=.%\-]+(?<![.,;:!?)\]])|(?<![a-z0-9_.+-])[a-z0-9_.%+\-]+@[a-z0-9.-]+\.[a-z]{2,}(?![a-z])";
        const string Model = @"(?<![a-z0-9_])(?!(?:FY|Q|"+Codes+@")\s*[-.]?\d)(?:(?:[a-z][a-z0-9]*[._-])+\d+[a-z0-9]*(?:[._-][a-z0-9]+)*|[a-z]{2,}\d+[a-z0-9]*(?:[._-][a-z0-9]+)*|v\d+(?:\.\d+)+(?:[-+][a-z0-9.-]+)?)(?![a-z0-9_])";
        public const string LiteralPattern = Link+"|"+Template+"|"+Model;
        static readonly Regex Literal = Rx(LiteralPattern);
        static readonly Regex Style = Rx(@"⟪/?s\d+⟫");
        static readonly Regex Abbreviation = Rx(@"^(?:m|b|t)$");

        static string Narrow(string text) {
            char[] s = (text ?? "").ToCharArray();
            for(int i=0; i<s.Length; i++) {
                if(s[i]>='\uff01' && s[i]<='\uff5e') s[i]=(char)(s[i]-0xfee0);
                else if(s[i]=='\u3000' || s[i]=='\u00a0' || s[i]=='\u202f') s[i]=' ';
                else if(s[i]=='￥') s[i]='¥';
            }
            return new String(s);
        }
        static string Left(string s,int i) { int n=Math.Min(i,96); return s.Substring(i-n,n); }
        static string Right(string s,int i) { return s.Substring(i,Math.Min(s.Length-i,96)); }
        static string Currency(string label) {
            string s = label.ToLowerInvariant().Replace(".","").Replace(" ","");
            switch(s) {
                case "¥":case "円":case "yen":case "japaneseyen":return "JPY";
                case "ドル":case "dollar":case "dollars":case "$":return "USD";
                case "米ドル":case "米国ドル":case "us$":case "usdollar":case "usdollars":return "USD";
                case "€":case "ユーロ":case "euro":case "euros":return "EUR";
                case "£":case "英ポンド":case "ポンド":case "pounds":case "pound":case "britishpounds":case "britishpound":case "poundssterling":case "poundsterling":return "GBP";
                case "元":case "人民元":case "中国元":case "renminbi":case "yuan":case "rmb":return "CNY";
                case "c$":case "ca$":case "カナダドル":case "canadiandollar":case "canadiandollars":return "CAD";
                case "a$":case "au$":case "豪ドル":case "豪州ドル":case "オーストラリアドル":case "australiandollar":case "australiandollars":return "AUD";
                case "hk$":case "香港ドル":case "hongkongdollar":case "hongkongdollars":return "HKD";
                case "nz$":case "ニュージーランドドル":case "newzealanddollar":case "newzealanddollars":return "NZD";
                case "sg$":case "シンガポールドル":case "singaporedollar":case "singaporedollars":return "SGD";
                case "nt$":case "台湾ドル":case "taiwandollar":case "taiwandollars":return "TWD";
                case "₩":case "ウォン":case "won":return "KRW";
                case "スイスフラン":case "swissfrancs":case "swissfranc":return "CHF";
                case "₹":case "ルピー":case "rupees":case "rupee":return "INR";
            }
            return s.ToUpperInvariant();
        }
        static readonly Dictionary<string,string> JapaneseMoney = new Dictionary<string,string> {
            {"JPY","円"},{"USD","ドル"},{"EUR","ユーロ"},{"GBP","ポンド"},{"CNY","人民元"},{"AUD","豪ドル"},
            {"CAD","カナダドル"},{"HKD","香港ドル"},{"NZD","ニュージーランドドル"},{"SGD","シンガポールドル"},
            {"TWD","台湾ドル"},{"KRW","ウォン"},{"CHF","スイスフラン"},{"INR","ルピー"}
        };
        static string EnglishMoney(Quantity q,string n) {
            string plural=n=="1"?"":"s";
            switch(q.Money) {
                case "JPY":return "yen";
                case "USD":return (q.ExplicitUsd?"US ":"")+"dollar"+plural;
                case "EUR":return "euro"+plural;
                case "GBP":return "pound"+plural;
                case "CNY":return "yuan";
                case "KRW":return "won";
                default:return q.Money;
            }
        }

        // 係数と十進の桁位置を分けて計算する。Double/Decimal への暗黙変換や丸めは行わない。
        struct Exact {
            public BigInteger N;
            public int Places;
            public bool Add(string s,int power) {
                if(s.Length>128 || !WellFormed.IsMatch(s)) return false;
                s=s.Replace(",","");
                int dot=s.IndexOf('.');
                int places=(dot<0?0:s.Length-dot-1)-power;
                BigInteger value=BigInteger.Parse(s.Replace(".",""),CultureInfo.InvariantCulture);
                if(places>Places) { N*=BigInteger.Pow(10,places-Places); Places=places; }
                N+=value*BigInteger.Pow(10,Places-places);
                return true;
            }
            public string Format(int power,bool group) {
                string n=N.ToString(CultureInfo.InvariantCulture);
                int places=Places+power;
                string rest="";
                if(places>0) {
                    n=n.PadLeft(places+1,'0');
                    rest=("."+n.Substring(n.Length-places)).TrimEnd('0').TrimEnd('.');
                    n=n.Substring(0,n.Length-places);
                } else if(places<0) n+=new string('0',-places);
                if(group) for(int i=n.Length-3;i>0;i-=3) n=n.Insert(i,",");
                return n+rest;
            }
            public bool AtLeast(int power) { return N>=BigInteger.Pow(10,Places+power); }
        }
        public sealed class Conversion {
            public string Text;
            public readonly List<string> Tokens=new List<string>();
            public readonly List<string> Warnings=new List<string>();
            public readonly List<int> OpaqueStarts=new List<int>();
            public readonly List<int> OpaqueLengths=new List<int>();
        }
        sealed class Quantity {
            public int Start,End,NumStart,NumEnd,Power,UnitEnd;
            public int Sign;
            public bool Mask,Valid=true,Compound,Ja,En,Accounting,ExplicitUsd,Inherited,Year;
            public string Number,Money="",Unit="",Scale="",Bound="",Label="",RangeRole="";
            public Exact Value;
            public string Key { get { return Mask?Number+":"+Power:Valid?Value.Format(0,false):Number; } }
        }
        static int Power(string scale) {
            if(scale.Length==0) return 0;
            if(scale.StartsWith("hundred ",StringComparison.OrdinalIgnoreCase) || scale.StartsWith("hundred-",StringComparison.OrdinalIgnoreCase)) return 8;
            if(scale.Length==2 && scale[0]>127) return Powers[scale.Substring(0,1)]+Powers[scale.Substring(1)];
            return Powers[scale.TrimEnd('s','S')];
        }
        static bool TakeSign(string s,Quantity q,Quantity prev) {
            string before=Left(s,q.Start);
            Match m=Sign.Match(before);
            if(!m.Success) return false;
            int start=q.Start-m.Length;
            string sign=m.Value.Trim().ToLowerInvariant();
            if((sign=="-" || sign=="‐" || sign=="−" || sign=="+") &&
                (IdentifierEnd.IsMatch(before.TrimEnd()) ||
                (prev!=null && prev.UnitEnd<=start && s.Substring(prev.UnitEnd,start-prev.UnitEnd).Trim()==""))) return false;
            q.Sign=(sign=="+"||sign=="plus"||sign=="プラス")?1:-1;
            q.Start=start;
            return true;
        }
        static void Prefix(string s,Quantity q,Quantity prev) {
            bool signed=TakeSign(s,q,prev);
            Match c=CurrencyBefore.Match(Left(s,q.Start));
            if(c.Success) {
                q.Money=Currency(c.Groups["c"].Value);
                q.ExplicitUsd=q.Money=="USD" && c.Groups["c"].Value!="$";
                q.Start-=c.Length;
                if(!signed) TakeSign(s,q,prev);
            }
            if(q.Start>0 && s[q.Start-1]=='(' && q.End<s.Length && s[q.End]==')') {
                q.Accounting=true; q.Start--; q.End++;
            }
        }
        static void ReadScales(string s,Quantity q) {
            Match jp=JaPower.Match(s,q.End);
            if(jp.Success) {
                q.Ja=true;
                q.Scale=jp.Groups["p"].Value;
                q.Power=Power(q.Scale);
                q.End+=jp.Length;
                if(q.Mask) return;
                q.Valid=q.Value.Add(q.Number,q.Power);
                int last=q.Power;
                while(last>0) {
                    Match next=JaNext.Match(s,q.End);
                    if(!next.Success || next.Groups["n"].Value.StartsWith("⟦",StringComparison.Ordinal)) break;
                    Match scale=JaPower.Match(s,q.End+next.Length);
                    // 「5万 2024年」「5万 2件」は独立した値。空白越しの端数は明示的な単位がある場合だけ結合する。
                    if(!scale.Success && next.Value[0]==' ' && !CurrencyAfter.IsMatch(s,q.End+next.Length)) break;
                    int p=scale.Success?Power(scale.Groups["p"].Value):0;
                    string part=next.Groups["n"].Value;
                    var addend=new Exact();
                    if(p>=last || !addend.Add(part,p) || addend.AtLeast(last) || !q.Value.Add(part,p)) q.Valid=false;
                    q.End+=next.Length+scale.Length;
                    q.Compound=true;
                    last=p;
                }
                return;
            }
            Match en=EnPower.Match(s,q.End);
            if(en.Success) {
                string scale=en.Groups["p"].Value;
                if(!Abbreviation.IsMatch(scale) || q.Money!="" || CurrencyAfter.IsMatch(s,q.End+en.Length)) {
                    q.En=true; q.Scale=scale; q.Power=Power(scale); q.End+=en.Length;
                    if(scale.Equals("oku",StringComparison.OrdinalIgnoreCase)) q.Money="JPY";
                }
            } else {
                Match label=YenLabel.Match(s,q.End);
                if(label.Success) { q.En=true; q.Money="JPY"; q.Power=8; q.Scale="oku"; q.End+=label.Length; }
            }
            if(!q.Mask) q.Valid=q.Value.Add(q.Number,q.Power);
        }
        // 同じ係数でも日と週、ポイントと百分率、通貨や数える対象を交換してはならない。
        // 量詞に対応する英語の名詞は限定しきれないため、一般の数え方と物理単位は別扱いにする。
        static readonly string[] Units = {
            "point", @"percentage[ -]+points?|percent[ -]+points?|パーセントポイント|ポイント|points?|pts?\.?|p\.?p\.?",
            "percent", @"%|パーセント|percent(?:age)?|per\s+cent|pct\.?",
            "bp", @"ベーシスポイント|basis\s+points?|bps?",
            "businessDay", @"営業日(?:間)?|business[ -]+days?|working[ -]+days?",
            "week", @"週間?|weeks?|wks?\.?",
            "month", @"(?:か|ヶ|ケ|カ|箇)月(?:間)?|months?",
            "year", @"年(?:間)?(?!度)|years?|yrs?\.?",
            "day", @"日(?:間)?(?!本|付)|days?",
            "hour", @"時間(?!当)|hours?|hrs?\.?",
            "min", @"分(?:間)?(?!の|割)|minutes?|mins?\.?",
            "sec", @"秒(?:間)?|seconds?|secs?\.?",
            "ms", @"ミリ秒|milliseconds?|ms",
            "person", @"人(?!民|工|気|口)|名(?!称)|方(?=様)|people|persons?|visitors?|users?|employees?|staff(?:\s+members?)?|members?|attendees?|participants?|passengers?|patients?|applicants?|students?|customers?|guests?|workers?|adults?|children|kids?|men|women|fans?|people|residents?|viewers?|subscribers?",
            "box", @"箱|box(?:es)?|cartons?",
            "case", @"件|cases?|requests?|orders?|applications?|incidents?|records?|inquiries|tickets?|entries|transactions?|reports?",
            "unit", @"個(?!人)|台(?!湾)|点(?!検)|units?|pieces?|pcs?\.?|items?|vehicles?|cars?|machines?|devices?|products?",
            "company", @"社(?!員)|companies|firms?",
            "copy", @"枚|copies|sheets?",
            "share", @"株(?!主)|shares?",
            "times", @"回(?!答)|times?",
            "kg", @"キログラム|kg|kilograms?",
            "gram", @"グラム|g|grams?",
            "mg", @"ミリグラム|mg|milligrams?",
            "ton", @"トン|tonnes?|tons?|metric\s+tons?",
            "km", @"キロメートル|km|kilomet(?:er|re)s?",
            "cm", @"センチメートル|cm|centimet(?:er|re)s?",
            "mm", @"ミリメートル|mm|millimet(?:er|re)s?",
            "m2", @"平方メートル|平米|㎡|m[²2]|square\s+met(?:er|re)s?",
            "m3", @"立方メートル|立米|㎥|m[³3]|cubic\s+met(?:er|re)s?",
            "meter", @"メートル|m|met(?:er|re)s?",
            "liter", @"リットル|l|lit(?:er|re)s?",
            "ml", @"ミリリットル|ml|millilit(?:er|re)s?",
            "degC", @"℃|(?:°|度)\s*c(?:elsius)?|degrees?\s+(?:celsius|c)|度(?=未満|以下|以上|超)",
            "degF", @"℉|(?:°|度)\s*f(?:ahrenheit)?|degrees?\s+(?:fahrenheit|f)",
            "mb", @"mb|megabytes?|メガバイト",
            "gb", @"gb|gigabytes?|ギガバイト",
            "kb", @"kb|kilobytes?|キロバイト",
            "volt", @"v|volts?|ボルト",
            "watt", @"w|watts?|ワット",
            "kw", @"kw|kilowatts?|キロワット",
            "kwh", @"kwh|キロワット時"
        };
        static Regex UnitPattern() {
            var parts=new List<string>();
            for(int i=0;i<Units.Length;i+=2) parts.Add("(?<"+Units[i]+">(?:"+Units[i+1]+@")(?!(?<=[a-z])[a-z]))");
            return Rx(@"\G"+Space+@"(?:(?:st|nd|rd|th)\s+|[-‑])?(?:"+String.Join("|",parts)+")");
        }
        static readonly Regex UnitAfter=UnitPattern();
        static readonly Regex PerUnit=Rx(@"\G\s*(?:/|per\s*)\s*(?:台|個|units?|vehicles?)");
        static readonly Regex TightSuffix=Rx(@"^[兆億万千百十〇一二三四五六七八九零京]");
        static readonly Regex Malformed=Rx(@"\G[兆億万千百十〇一二三四五六七八九零京0-9,.]+");
        static readonly Regex YearText=Rx(@"^(?:19|20|21)\d\d$");
        static readonly Regex IntervalYear=Rx(@"^(?:FY\s*)?(?:19|20|21)\d{2}\s*$");
        static void Suffix(string s,Quantity q) {
            if(q.End<s.Length && (q.Ja || s[q.End]=='京') && TightSuffix.IsMatch(Right(s,q.End))) {
                // 漢数字が混ざった未対応の式も、最後の「万円」だけが換算されないよう一括で保護する。
                q.Valid=false; q.Ja=true;
                q.End+=Malformed.Match(s,q.End).Length;
            }
            Match c=CurrencyAfter.Match(s,q.End);
            if(c.Success) {
                string label=c.Groups["c"].Value;
                string code=Currency(label);
                if(q.Money!="" && q.Money!=code) q.Valid=false;
                q.Money=code;
                if(code=="USD" && !Rx(@"^(?:ドル|dollars?|\$)$").IsMatch(label)) q.ExplicitUsd=true;
                q.End+=c.Length;
            }
            q.UnitEnd=q.End;
            if(q.Money!="") {
                q.Unit=q.Money;
                Match per=PerUnit.Match(s,q.End);
                if(per.Success) { q.Unit+="/unit"; q.UnitEnd+=per.Length; }
            } else {
                Match u=UnitAfter.Match(s,q.End);
                if(u.Success) {
                    for(int i=0;i<Units.Length;i+=2) if(u.Groups[Units[i]].Success) { q.Unit=Units[i]; break; }
                    if(u.Groups["unit"].Value=="点") q.Unit="pointOrItem";
                    q.UnitEnd+=u.Length;
                }
            }
            if(q.Accounting) {
                // 調査 (2024)、項番 (3) は会計負数ではない。単位付きの (N) と単独の金額を区別。
                string left=Left(s,q.Start).TrimEnd();
                bool ownLine=(q.Start==0 || s[q.Start-1]=='\n' || String.IsNullOrWhiteSpace(Left(s,q.Start).Split('\n').Last()));
                bool atEnd=String.IsNullOrWhiteSpace(Right(s,q.End).Split('\n')[0]);
                if(q.Unit!="" || q.Power!=0 || (ownLine && atEnd) ||
                    (!ownLine && atEnd && !YearText.IsMatch(q.Number) &&
                     Regex.IsMatch(left,@"(?:損益|売上|費用|残高|利益|赤字|差額|損失|差異|合計|金額|profit|sales|cost|balance|amount|loss|variance|total)\s*[:：]?$",Options))) q.Sign=-1;
            } else if(q.Start>0 && s[q.Start-1]=='(' && q.End<s.Length && s[q.End]==')' && q.Money!="") {
                q.Start--; q.End++; q.UnitEnd++; q.Sign=-1; q.Accounting=true;
            }
            if(q.Unit=="year" && YearText.IsMatch(q.Number)) {q.Year=true; q.Unit=""; }
        }
        static void Inherit(Quantity a,Quantity b,string separator) {
            if(!Range.IsMatch(separator) || a.Year || (IntervalYear.IsMatch(a.Number) && separator.Length>1 && b.Money!="")) return;
            a.RangeRole="from"; b.RangeRole="to";
            if(a.Unit=="" && b.Unit!="") { a.Unit=b.Unit; a.Money=b.Money; a.ExplicitUsd=b.ExplicitUsd; a.Inherited=true; }
            if(b.Unit=="" && a.Money!="") { b.Money=a.Money; b.Unit=a.Unit; b.ExplicitUsd=a.ExplicitUsd; b.Inherited=true; }
            if(a.Power!=0 || b.Power==0 || b.Compound || (a.Unit!="" && a.Unit!=b.Unit)) return;
            if(!a.Mask && !b.Mask && (a.Value.N>0 && b.Value.N==0 || YearText.IsMatch(a.Number) && a.Money!="")) return;
            a.Power=b.Power; a.Scale=b.Scale; a.Ja=b.Ja; a.En=b.En; a.Inherited=true;
            a.Value.N*=BigInteger.Pow(10,a.Power);
        }
        static List<Quantity> Scan(string s) {
            var list=new List<Quantity>();
            Quantity prev=null;
            int cursor=0;
            for(Match m=Number.Match(s); m.Success; m=Number.Match(s,cursor)) {
                var q=new Quantity {Start=m.Index,NumStart=m.Index,NumEnd=m.Index+m.Length,End=m.Index+m.Length,
                    Mask=m.Value[0]=='⟦',Number=m.Value};
                Prefix(s,q,prev);
                ReadScales(s,q);
                Suffix(s,q);
                if(prev!=null && prev.UnitEnd<=q.Start && q.Start-prev.UnitEnd<20)
                    Inherit(prev,q,s.Substring(prev.UnitEnd,q.Start-prev.UnitEnd));
                cursor=q.UnitEnd;
                list.Add(q); prev=q;
            }
            return list;
        }
        static string Format(Quantity q,string mode,bool body,bool japanese,bool notation,string s) {
            int target=0;
            string tail="";
            if(japanese) {
                if(!q.En && q.Money=="") return null;
                if(q.Ja && !q.En) return null;
                if(q.Money!="" && !q.En && !Regex.IsMatch(s.Substring(q.Start,q.End-q.Start),@"[a-z¥$£€₩₹]",Options)) return null;
                bool implied=notation && q.Scale.Equals("bn",StringComparison.OrdinalIgnoreCase);
                if(q.Money!="" || implied) {
                    string money=implied && q.Money==""?"JPY":q.Money;
                    if(!JapaneseMoney.ContainsKey(money)) return null;
                    string name=(q.ExplicitUsd?"米":"")+JapaneseMoney[money];
                    if(q.Power>=3 && (q.Power!=3 || q.Value.AtLeast(3))) {
                        target=q.Value.AtLeast(12)?12:q.Value.AtLeast(8)?8:q.Value.AtLeast(4)?4:q.Value.AtLeast(3)?3:0;
                        if(q.Scale.Equals("k",StringComparison.OrdinalIgnoreCase)) target=3;
                        if(q.Scale.Equals("oku",StringComparison.OrdinalIgnoreCase) || implied) target=8;
                    }
                    tail=(target==12?"兆":target==8?"億":target==4?"万":target==3?"千":"")+name;
                } else if(q.Power==0) return null;
            } else {
                if(q.En || (!q.Ja && q.Money=="" && q.Sign!=-1)) return null;
                if(!q.Ja && q.Money=="" && !(s[q.Start]=='▲'||s[q.Start]=='△'||s[q.Start]=='▼')) return null;
                if(!q.Ja && q.Money!="" && !Regex.IsMatch(s.Substring(q.Start,q.End-q.Start),@"[一-龯ァ-ヶ]")) return null;
                if(q.Money=="JPY" && q.Power>=8) {
                    target=mode=="bn"?9:8;
                    tail=mode=="bn"?"bn":mode=="100M_yen"?(body?" hundred million yen":" (100M yen)"):" oku";
                } else if(q.Money=="JPY" && (q.Power==3 || q.Power==4)) {
                    target=3; tail=" k yen";
                } else if(q.Money!="") {
                    target=q.Value.AtLeast(12)?12:q.Value.AtLeast(9)?9:q.Value.AtLeast(6)?6:q.Value.AtLeast(3)?3:0;
                    if(!q.Ja) target=0;
                    if(q.Power==6 && q.Money=="JPY") target=6;
                    tail=(target==12?" trillion ":target==9?" billion ":target==6?" million ":target==3?" thousand ":" ")+EnglishMoney(q,q.Value.Format(0,false));
                } else if((q.Power==4 || q.Power==3) && q.Unit=="unit" && (q.Inherited || Right(s,q.End).TrimStart().StartsWith("台",StringComparison.Ordinal))) {
                    target=3; tail=" k units";
                }
            }
            // 単位以外の有効桁（例 USD 1,250.00）は元の表示精度を保つ。
            string n=(q.Power==0 && !q.Compound)?q.Number:q.Value.Format(target,true);
            if(q.Sign<0) n=japanese?"▲"+n:"("+n+")";
            else if(q.Sign>0) n="+"+n;
            return n+tail;
        }
        public static Conversion ConvertUnits(string source,string mode,bool body,bool japanese,bool notation) {
            var result=new Conversion();
            string s=Narrow(source);
            // ID や URL の内部は決して換算しない。長さを変えずに解析対象から外す。
            string scan=Literal.Replace(s,m=>new string(' ',m.Length));
            scan=Style.Replace(scan,m=>new string('|',m.Length));
            var output=new StringBuilder();
            int at=0;
            foreach(Quantity q in Scan(scan)) {
                if(q.Mask || q.Start<at) continue;
                string converted=q.Valid?Format(q,mode,body,japanese,notation,s):null;
                int end=q.End;
                if(!q.Valid && (q.Ja || q.En || q.Money!="")) {
                    output.Append(source,at,q.Start-at);
                    result.OpaqueStarts.Add(output.Length);
                    result.OpaqueLengths.Add(q.UnitEnd-q.Start);
                    result.Warnings.Add("ambiguous_quantity");
                    output.Append(source,q.Start,q.UnitEnd-q.Start);
                    at=q.UnitEnd;
                    continue;
                }
                if(converted==null) continue;
                if(converted.EndsWith(" k units",StringComparison.Ordinal) && !q.Inherited) end=q.UnitEnd;
                if(q.Unit.EndsWith("/unit",StringComparison.Ordinal) && !q.Inherited) {
                    converted+=japanese?"/台":"/unit"; end=q.UnitEnd;
                }
                output.Append(source,at,q.Start-at).Append(converted);
                result.Tokens.Add(converted);
                at=end;
            }
            result.Text=output.Append(source,at,source.Length-at).ToString();
            return result;
        }
        // 数値に結び付いた上下限を区別する。同じ語がどこかに一つあるだけでは足りない。
        static readonly Regex BeforeLimit=Rx(
            @"(?:(?<le>≤|≦|<=|最大(?:で)?|多くとも|上限(?:は|が)?|(?<![a-z])(?:at most|no more than|not more than|no greater than|not greater than|no higher than|not higher than|up to(?: and including)?|within|limited to|(?:a )?max(?:imum)?(?: of)?\.?|(?:does |do |did |must |shall |should |will |may |can )?not (?:exceed(?:ing)?|be more than|go (?:over|above))|cannot exceed|doesn't exceed|never exceed|no later than))"+
            @"|(?<ge>≥|≧|>=|少なくとも|最低(?:でも)?|最小|下限(?:は|が)?|(?<![a-z])(?:at least|no less than|not less than|no fewer than|not fewer than|no lower than|not lower than|(?:a )?min(?:imum)?(?: of)?\.?|not (?:fall|drop) below))"+
            @"|(?<gt>>|(?<![a-z])(?:more than|greater than|higher than|larger than|longer than|above|over|exceed(?:s|ed|ing)?|in excess of))"+
            @"|(?<lt><|(?<![a-z])(?:less than|fewer than|lower than|smaller than|shorter than|under|below|less than)))\s*$");
        static readonly Regex AfterLimit=Rx(
            @"^\s*(?:(?<le>以下|以内|まで(?!の間)|(?:を|は)?(?:超|越)え(?:ない|ず|ません|なかった)|(?:を)?上回ら(?:ない|ず|ないよう|なかった)|(?:or|and)\s+(?:less|fewer|below|lower|under|smaller|earlier)(?![a-z]|\s+than)|(?:at\s+)?max(?:imum)?(?![a-z]))"+
            @"|(?<ge>以上|(?:を)?下回ら(?:ない|ず|なかった)|(?:or|and)\s+(?:more|above|higher|greater|over|later)(?![a-z]|\s+than)|(?:at\s+)?min(?:imum)?(?![a-z])|\+(?!\s*(?:[0-9⟦])))"+
            @"|(?<lt>未満|(?:に)?満た(?:ない|ず|なかった)|(?:を)?下回|より(?:も)?(?:少な|低|小さ|短))"+
            @"|(?<gt>(?:を)?(?:超え|越え|超過|超(?!え)|上回)|より(?:も)?(?:多|高|大き|長)))");
        static readonly Regex Phrasal=Rx(@"(?:mov(?:e[ds]?|ing)|follow(?:s|ed|ing)?|set(?:s|ting)?|catch(?:es|ing)?|caught|sign(?:s|ed|ing)?)\s+up\s+to\s*$");
        static readonly Regex TemporalOver=Rx(@"\bover\s*$");
        static readonly Regex BoundWords=Rx(@"^(?:day|week|month|year|hour|min|sec)$");
        static string BoundName(Match m) {
            foreach(string name in new[]{"le","ge","lt","gt"}) if(m.Groups[name].Success) return name;
            return "";
        }
        static readonly Regex Subject=Rx(
            @"(?<adults>大人|成人|adults?)|(?<children>子供|子ども|小児|children|kids?)|(?<men>男性|男子|(?<![a-z])men)|(?<women>女性|女子|women)"+
            @"|(?<sales>売上(?:高)?|sales|revenue)|(?<profit>(?:営業|純)?利益|profit)|(?<cost>費用|コスト|costs?)|(?<plan>計画|予定|plan(?:ned)?)|(?<actual>実績|actuals?)"+
            @"|(?<before>変更前|以前|before)|(?<after>変更後|以降|after)|(?<in>輸入|imports?)|(?<out>輸出|exports?)"+
            @"|(?<generic>(?<![a-z0-9_])[a-z](?![a-z0-9_])|(?<![a-z0-9_])[a-z][a-z0-9_]{1,20}(?=\s*[:=]))");
        static readonly Regex IsSubject=Rx(@"^[\s:＝=はがのをで、,()約程度]+$");
        static readonly Regex NaturalNoun=Rx(@"^\s+[a-z][a-z-]{2,}(?![a-z])");
        static readonly Regex FunctionWord=Rx(@"^\s+(?:and|are|were|will|would|could|should|must|have|has|had|was|with|than|for|from|not|but|after|before|the|per|only|each|over|under|more|less|above|below|between|through|during|within|can|may|due|shipped|sent|arrived|remained|increased|decreased|rose|fell|grew|reached|today|yesterday|tomorrow)\b");
        static readonly Regex Counter=Rx(@"^(?:person|case|unit|copy|company)$");
        static readonly Regex Arrow=Rx(@"^\s*(?:→|⇒|->|to|から)\s*$");
        static void Describe(string s,List<Quantity> list) {
            Quantity prev=null;
            foreach(Quantity q in list) {
                string prefix=Left(s,q.Start);
                string suffix=Right(s,q.UnitEnd);
                Match post=AfterLimit.Match(suffix);
                Match pre=BeforeLimit.Match(prefix);
                if(post.Success && !(q.RangeRole=="to" && post.Value.Trim()=="まで")) q.Bound=BoundName(post);
                else if(pre.Success && !Phrasal.IsMatch(prefix) && !(TemporalOver.IsMatch(prefix) && BoundWords.IsMatch(q.Unit))) q.Bound=BoundName(pre);
                if(q.Unit=="" && q.Scale.Equals("bn",StringComparison.OrdinalIgnoreCase)) q.Unit="JPY";
                if(q.Unit=="" && NaturalNoun.IsMatch(suffix) && !FunctionWord.IsMatch(suffix)) q.Unit="?noun";
                if(q.Unit=="year" && q.Mask && Regex.IsMatch(suffix,@"^(?:度|[のにをはが])")) q.Unit="";
                if(prev!=null && q.Start>=prev.UnitEnd && q.Start-prev.UnitEnd<20 &&
                   Arrow.IsMatch(s.Substring(prev.UnitEnd,q.Start-prev.UnitEnd))) { prev.RangeRole="from";q.RangeRole="to"; }
                string context=prefix.TrimEnd();
                if(prev!=null && q.Start>=prev.UnitEnd && q.Start-prev.UnitEnd<context.Length)
                    context=s.Substring(prev.UnitEnd,q.Start-prev.UnitEnd).TrimEnd();
                foreach(Match m in Subject.Matches(context)) {
                    string gap=context.Substring(m.Index+m.Length);
                    if((gap.Length==0 || IsSubject.IsMatch(gap) || BeforeLimit.IsMatch(gap)) && gap.Length<=32) {
                        foreach(string name in Subject.GetGroupNames()) if(name!="0" && m.Groups[name].Success)
                            q.Label=name=="generic"?m.Value.ToUpperInvariant():name;
                    }
                }
                prev=q;
            }
        }
        public static Dictionary<string,int> SignFlags(string source) {
            var flags=new Dictionary<string,int>();
            foreach(Quantity q in Scan(Narrow(Style.Replace(source??"","")))) if(q.Mask) {
                int old;
                flags.TryGetValue(q.Number,out old);
                flags[q.Number]=old | (q.Sign<0?1:q.Sign>0?2:0) | (q.Unit=="percent"?4:0);
            }
            return flags;
        }

        // カレンダー表現と固定識別子を数量から分離する。月名や並び、ゼロ埋めの違いだけなら同一と扱う。
        const string MonthName=@"(?<![a-z])(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)(?![a-z])\.?";
        const string Part=@"(?:\d{1,2}|"+Token+")";
        const string Year=@"(?:\d{4}|"+Token+")";
        const string CalSep=@"(?:,\s*|\s+)";
        static readonly Regex Date=Rx(
            @"(?<!\d)(?:(?:(?<y>"+Year+@")\s*年\s*)?(?<m>"+Part+@")\s*月(?!期|間|分)(?:\s*(?<d>"+Part+@")\s*日)?"+
            @"|(?<y>"+Year+@")[-/.](?<m>"+Part+@")[-/.](?<d>"+Part+@")(?!\d)"+
            @"|(?<name>"+MonthName+@")\s+(?<d>"+Part+@")(?:st|nd|rd|th)?(?!\d)(?:"+CalSep+@"(?<y>"+Year+@")(?!\d))?"+
            @"|(?<d>"+Part+@")(?:st|nd|rd|th)?\s+(?:of\s+)?(?<name>"+MonthName+@")(?:"+CalSep+@"(?<y>"+Year+@")(?!\d))?"+
            @"|(?<name>"+MonthName+@")\s+(?<y>\d{4})(?!\d))");
        static readonly Regex Fiscal=Rx(@"(?<![a-z0-9])(?:FY|fiscal\s+year)\s*['’]?(?<y>\d{2,4}|"+Token+@")(?!\d)(?:\s*/\s*(?<m>\d{1,2}))?|(?<!\d)(?<y>\d{2,4}|"+Token+@")\s*(?:年度|会計年度|年\s*(?<m>\d{1,2})\s*月期)");
        static readonly Regex Quarter=Rx(@"(?<![a-z0-9])(?:Q\s*(?<q>[1-4])|(?<q>[1-4])\s*Q)(?![a-z0-9])|第\s*(?<q>[1-4])\s*四半期");
        static readonly Regex Version=Rx(@"(?:(?<![a-z])(?:v|ver\.?|version)|バージョン|第)\s*(?<v>\d+(?:\.\d+){1,5})(?:版)?(?![a-z0-9.-])");
        static readonly Regex NumberedId=Rx(@"(?:品番|証券コード|コード番号|型番|(?<![a-z])(?:code(?:\s+no\.?)?|model(?:\s+(?:no\.?|number))?|part\s+(?:number|no\.?)))\s*[:#]?\s*(?<id>\d{3,})(?![0-9])");
        static readonly string[] Months="jan feb mar apr may jun jul aug sep oct nov dec".Split(' ');
        static string Field(string s) {
            if(s.Length==0 || s[0]=='⟦') return s;
            string n=s.TrimStart('0');
            return n.Length==0?"0":n;
        }
        static string Empty(Match m) {return new String('|',m.Length);}
        sealed class Document {
            public readonly List<string> Dates=new List<string>();
            public readonly List<string> Identifiers=new List<string>();
            public readonly List<Quantity> Numbers;
            public Document(string text) {
                string s=Narrow(Style.Replace(text??"",""));
                s=Version.Replace(s,m=>{Identifiers.Add("version/"+m.Groups["v"].Value);return Empty(m);});
                s=Literal.Replace(s,m=>{Identifiers.Add(m.Value);return Empty(m);});
                s=NumberedId.Replace(s,m=>{Identifiers.Add(m.Groups["id"].Value);return Empty(m);});
                s=Fiscal.Replace(s,m=>{
                    string y=m.Groups["y"].Value;
                    if(y.Length==2) y="20"+y;
                    Dates.Add("FY"+y+"/"+Field(m.Groups["m"].Value));
                    return Empty(m);
                });
                s=Quarter.Replace(s,m=>{Dates.Add("Q"+m.Groups["q"].Value);return Empty(m);});
                s=Date.Replace(s,m=>{
                    string month=m.Groups["m"].Value;
                    string name=m.Groups["name"].Value;
                    if(name.Length>0) month=(Array.IndexOf(Months,name.Substring(0,3).ToLowerInvariant())+1).ToString(CultureInfo.InvariantCulture);
                    int mo;
                    if(Int32.TryParse(month,out mo) && (mo<1 || mo>12)) return m.Value;
                    Dates.Add(m.Groups["y"].Value+"/"+Field(month)+"/"+Field(m.Groups["d"].Value));
                    return Empty(m);
                });
                Dates.Sort(StringComparer.Ordinal);
                Identifiers.Sort(StringComparer.Ordinal);
                Numbers=Scan(s);
                Describe(s,Numbers);
            }
        }

        static bool SameUnit(string a,string b) {
            if(a==b) return true;
            if(a=="pointOrItem" && (b=="point" || b=="unit" || b=="?noun")) return true;
            if(b=="pointOrItem" && (a=="point" || a=="unit" || a=="?noun")) return true;
            if(a=="?noun" && (b=="" || Counter.IsMatch(b))) return true;
            if(b=="?noun" && (a=="" || Counter.IsMatch(a))) return true;
            return false;
        }
        static int Cost(Quantity a,Quantity b) {
            return (SameUnit(a.Unit,b.Unit)?0:16)+(a.Sign==b.Sign?0:8)+(a.Bound==b.Bound?0:4)+
                   (a.RangeRole==b.RangeRole?0:2)+(a.Label==b.Label?0:1);
        }
        static bool HasSwappedLabels(List<Quantity> src,List<Quantity> dst) {
            // 異なる二つ以上の同じ見出しが両方にあるときだけ、語順に依存せず対応を調べる。
            if(src.Count<2 || dst.Count<2) return false;
            var labels=new HashSet<string>(src.Where(x=>x.Label!="").Select(x=>x.Label));
            labels.IntersectWith(dst.Select(x=>x.Label));
            if(labels.Count<2) return false;
            foreach(string label in labels) {
                var left=src.Where(x=>x.Label==label).Select(x=>x.Key).OrderBy(x=>x,StringComparer.Ordinal).ToList();
                var right=dst.Where(x=>x.Label==label).Select(x=>x.Key).OrderBy(x=>x,StringComparer.Ordinal).ToList();
                if(left.Count==right.Count && !left.SequenceEqual(right)) return true;
            }
            return false;
        }
        public static string[] Compare(string source,string target) {
            var issues=new HashSet<string>();
            var before=new Document(source);
            var after=new Document(target);
            if(!before.Identifiers.SequenceEqual(after.Identifiers)) issues.Add("identifier");
            if(!before.Dates.SequenceEqual(after.Dates)) issues.Add("date");
            if(HasSwappedLabels(before.Numbers,after.Numbers)) issues.Add("association");
            var groups=after.Numbers.GroupBy(q=>q.Key).ToDictionary(g=>g.Key,g=>g.ToList());
            var original=new HashSet<string>(before.Numbers.Select(q=>q.Key));
            foreach(Quantity a in before.Numbers) {
                List<Quantity> choices;
                if(!groups.TryGetValue(a.Key,out choices) || choices.Count==0) {
                    issues.Add(a.Mask?"unit":"value");
                    if(a.Bound!="") issues.Add("comparison");
                    continue;
                }
                int best=0, score=Cost(a,choices[0]);
                for(int i=1;score>0 && i<choices.Count;i++) {
                    int v=Cost(a,choices[i]);
                    if(v<score) {best=i;score=v;}
                }
                Quantity b=choices[best];
                choices[best]=choices[choices.Count-1];choices.RemoveAt(choices.Count-1);
                if(a.Sign!=b.Sign) issues.Add("sign");
                if(!SameUnit(a.Unit,b.Unit)) {
                    if(a.Unit=="percent" || b.Unit=="percent") issues.Add("percent");
                    else issues.Add("unit");
                }
                if(a.RangeRole!="" && b.RangeRole!="" && a.RangeRole!=b.RangeRole) issues.Add("association");
                if(a.Bound!=b.Bound) {
                    if(a.Bound!="" && b.Bound=="") issues.Add("comparison_missing");
                    else issues.Add("comparison");
                }
            }
            foreach(Quantity extra in groups.Values.SelectMany(x=>x)) {
                if(original.Contains(extra.Key) || extra.Mask || (extra.Unit!="" && extra.Unit!="?noun") || extra.Bound!="")
                    issues.Add("value");
            }
            return issues.ToArray();
        }
    }
}
'@
