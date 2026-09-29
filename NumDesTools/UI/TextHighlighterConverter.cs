using System.Text.RegularExpressions;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using NumDesTools.Config;
using Brushes = System.Windows.Media.Brushes;

namespace NumDesTools.UI
{
    public class TextHighlighterConverter : IValueConverter
    {
        // 列表每渲染一行都会调一次：规则只在首次用到时读配置，之后复用编译好的正则。
        // 改了高亮字符配置需要重开结果窗口（新实例）才生效。
        private Regex? _regex;

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (_regex is null)
            {
                var config = new GlobalVariable();
                List<string> charactersToCheck = [];
                charactersToCheck.AddRange(config.NormaKeyList);
                charactersToCheck.AddRange(config.SpecialKeyList);
                // 浮点数的点高亮
                charactersToCheck.Add(".");
                _regex = new Regex(string.Join("|", charactersToCheck.ConvertAll(Regex.Escape)));
            }

            if (value is string text)
            {
                var textBlock = new TextBlock();
                var matches = _regex.Matches(text);

                int lastIndex = 0;
                foreach (Match match in matches)
                {
                    if (match.Index > lastIndex)
                    {
                        textBlock.Inlines.Add(
                            new Run(text.Substring(lastIndex, match.Index - lastIndex))
                        );
                    }

                    var highlightRun = new Run(match.Value)
                    {
                        Foreground = Brushes.Red, // 高亮颜色
                    };
                    textBlock.Inlines.Add(highlightRun);

                    lastIndex = match.Index + match.Length;
                }

                if (lastIndex < text.Length)
                {
                    textBlock.Inlines.Add(new Run(text.Substring(lastIndex)));
                }

                return textBlock.Inlines;
            }

            return value;
        }

        public object ConvertBack(
            object value,
            Type targetType,
            object parameter,
            CultureInfo culture
        ) => System.Windows.Data.Binding.DoNothing;
    }
}
