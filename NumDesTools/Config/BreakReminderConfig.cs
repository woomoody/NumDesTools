using System.Globalization;
using NumDesTools.Config;

namespace NumDesTools;

public class BreakReminderConfig(GlobalVariable store)
{
    // 配置值的单位固定为秒，支持小数，例如 1.5 = 1.5 秒。
    public TimeSpan Threshold
    {
        get
        {
            var raw = store.Value.GetValueOrDefault(
                "BreakReminderThresholdSeconds",
                store.DefaultValue.GetValueOrDefault("BreakReminderThresholdSeconds", "2700")
            );
            return double.TryParse(
                raw?.Trim(),
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out var seconds
            ) && seconds > 0
                ? TimeSpan.FromSeconds(seconds)
                : TimeSpan.FromSeconds(2700);
        }
        set => store.Value["BreakReminderThresholdSeconds"] =
            value.TotalSeconds.ToString("0.###", CultureInfo.InvariantCulture);
    }

    public double ThresholdSeconds => Threshold.TotalSeconds;
}
