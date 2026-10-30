using System.Collections;
using System.Collections.Specialized;
using System.Text;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace NumDesTools.Config
{
    public class GlobalVariable
    {
        #region 默认值

        // 默认键值对配置
        public readonly Dictionary<string, string> DefaultValue = new()
        {
            { "LabelText", "放大镜：关闭" },
            { "FocusLabelText", "聚光灯：关闭" },
            { "LabelTextRoleDataPreview", "角色数据预览：关闭" },
            { "SheetMenuText", "表格目录：关闭" },
            { "TempPath", @"\Client\Assets\Resources\Table" },
            { "BasePath", @"C:\M1Work\Public\Excels\Tables\" },
            { "TargetPath", @"C:\M2Work\Public\Excels\Tables\" },
            { "CellHiLightText", "高亮单元格：关闭" },
            { "CheckSheetValueText", "数据自检：开启" },
            { "ShowDnaLogText", "插件日志：关闭" },
            { "ShowAIText", "AI对话：关闭" },
            { "LiteLLMApiKey", "" },
            { "LiteLLMApiUrl", "https://litellm.solotopia.net/v1/chat/completions" },
            { "LiteLLMModel", "claude-sonnet-5" },
            {
                "LiteLLMModelList",
                "claude-sonnet-5,claude-opus-5,claude-opus-4-8,claude-opus-4-7,claude-haiku-4-5-20251001,gpt-5.5,gpt-5.6-luna,gpt-5.6-sol,gpt-5.6-terra,deepseek-v4-flash,deepseek-v4-pro,gemini-2.5-pro,gemini-2.5-flash,gemini-3.5-flash,gemini-3.6-flash,gemini-3.7-flash,gemini-3.8-flash,glm-5.3,glm-5.3-flash,glm-5.3-claude,glm-5.3-codex,glm-5.3-completion,glm-5.3-flash-claude,glm-5.3-flash-codex,glm-5.3-flash-completion,qwen3.8-max,kimi/kimi-k3"
            },
            {
                "ChatSysContentExcelAss",
                "你是一个代码和办公助手，特别擅长回答Excel的公式以及代码编写，特别擅长C#，打印输出不要使用控制台，使用：Debug.Print，判断需要记录日志，使用：LogDisplay.RecordLine(\"[{0}] , {1}\", DateTime.Now.ToString(CultureInfo.InvariantCulture),$\"{selectedRange.Count}\");"
            },
            {
                "ChatSysContentTransferAss",
                "你是一个助手，特别擅长多种语言的翻译工作,你的回答中只会输出指定的翻译后的内容，不掺杂其他解释， 根据输入内容中的换行符，作为行的分界线，所需要翻译语言的种类为列的分界线，输出的翻译结果格式为Json的嵌套数组，格式如下：[[\"A语言译文1\",\"A语言译文2\"],[\"B语言译文1\",\"B语言译文2\"]]"
            },
            // log retention days configurable
            { "LogRetentionDays", "30" },
            { "GitRootPath", "" },
            { "BreakReminderThresholdSeconds", "2700" }, // 单位为秒；支持小数，例如1.5=1.5秒
            { "ConflictSkipHashFiles", "true" },
            { "CellHistoryTipText", "谁的锅：关闭" },
            { "ThemeMode", "System" }, // System/Light/Dark，主题切换持久化
            { "SpotlightMode", "overlay" },
            { "HighlightColor", "16776960" }, // 0xFFFF00 黄色
            { "HighlightMatchCase", "false" },
            {
                "OutputRootPath",
                Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                    "NumDesOutput"
                )
            },
        };

        // 默认列表配置
        public readonly List<string> DefaultNormaKeyList = new()
        {
            ",,",
            "[,",
            ",]",
            "{,",
            ",}",
            "，，",
            "[，",
            "，]",
            "{，",
            "，}",
            "，",
        };

        public readonly List<string> DefaultSpecialKeyList = new() { "][", "}{" };

        public readonly List<CoupleKey> DefaultCoupleKeyList = new()
        {
            new CoupleKey("[", "]"),
            new CoupleKey("{", "}"),
            new CoupleKey("\"", "\""),
        };

        #endregion

        // 配置文件路径
        public readonly string FilePath;

        // 配置数据
        private ConfigData _configData;

        public GlobalVariable()
            : this(
                Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                    "NumDesGlobalKey.json"
                )
            ) { }

        public GlobalVariable(string filePath)
        {
            FilePath = filePath;
            ReadOrCreate();
        }

        #region 公共属性

        public Dictionary<string, string> Value => _configData.Value;
        public List<string> NormaKeyList => _configData.NormaKeyList;
        public List<string> SpecialKeyList => _configData.SpecialKeyList;
        public List<CoupleKey> CoupleKeyList => _configData.CoupleKeyList;

        // Expose LogRetentionDays as int with fallback
        public int LogRetentionDays
        {
            get
            {
                if (
                    Value != null
                    && Value.TryGetValue("LogRetentionDays", out var s)
                    && int.TryParse(s, out var v)
                )
                    return Math.Max(1, v);
                return 30;
            }
        }

        #endregion

        #region 配置加载与保存

        public void ReadOrCreate()
        {
            if (File.Exists(FilePath))
            {
                try
                {
                    ReadFromFile();
                    // 补全新版本新增的默认字段
                    var added = 0;
                    foreach (var kv in DefaultValue)
                    {
                        if (!_configData.Value.ContainsKey(kv.Key))
                        {
                            _configData.Value[kv.Key] = kv.Value;
                            added++;
                        }
                    }
                    if (added > 0)
                        lock (_saveLock)
                        {
                            SaveConfigCore();
                        }
                }
                catch (Exception ex)
                {
                    // 先记录原始错误；备份失败也不能丢掉导致回退的根因。
                    PluginLog.Write(
                        $"[Config] 读取失败，文件={FilePath}，将回退为默认配置：{ex.GetType().Name}: {ex.Message}"
                    );
                    try
                    {
                        var corruptPath = FilePath + $".corrupt.{DateTime.Now:yyyyMMddHHmmss}";
                        File.Copy(FilePath, corruptPath, overwrite: true);
                        PluginLog.Write($"[Config] 原配置已备份至 {corruptPath}");
                    }
                    catch (Exception backupError)
                    {
                        PluginLog.Write(
                            $"[Config] 原配置备份失败，文件={FilePath}: {backupError.Message}"
                        );
                    }
                    _configData = CreateDefaultConfig();
                    lock (_saveLock)
                    {
                        SaveConfigCore();
                    }
                }
            }
            else
            {
                _configData = CreateDefaultConfig();
                SaveConfig();
            }
            // 环境变量兜底：Key 为空时从 ANTHROPIC_AUTH_TOKEN 读取（内存生效，不写 JSON）
            if (string.IsNullOrWhiteSpace(_configData.Value.GetValueOrDefault("LiteLLMApiKey")))
            {
                var envKey = Environment.GetEnvironmentVariable("ANTHROPIC_AUTH_TOKEN");
                if (!string.IsNullOrWhiteSpace(envKey))
                    _configData.Value["LiteLLMApiKey"] = envKey;
            }
        }

        private void ReadFromFile()
        {
            var json = File.ReadAllText(FilePath);
            var fileValues = JsonConvert.DeserializeObject<Dictionary<string, object>>(json);

            _configData = new ConfigData
            {
                Value = new Dictionary<string, string>(),
                NormaKeyList = new List<string>(),
                SpecialKeyList = new List<string>(),
                CoupleKeyList = new List<CoupleKey>(),
            };

            foreach (var kvp in fileValues)
            {
                if (kvp.Value is JToken token)
                {
                    if (token.Type == JTokenType.Array)
                    {
                        _configData.Value[kvp.Key] = string.Join(
                            "",
                            token.ToObject<List<object>>()
                        );
                    }
                    else if (token is JValue jVal)
                    {
                        _configData.Value[kvp.Key] = jVal.Value?.ToString() ?? "";
                    }
                }
                else if (kvp.Value is string stringValue)
                {
                    _configData.Value[kvp.Key] = stringValue;
                }
            }

            if (
                fileValues.ContainsKey("NormaKeyList")
                && fileValues["NormaKeyList"] is JToken normaKeyListToken
            )
            {
                if (normaKeyListToken.Type == JTokenType.Array)
                    _configData.NormaKeyList = normaKeyListToken.ToObject<List<string>>();
            }

            if (
                fileValues.ContainsKey("SpecialKeyList")
                && fileValues["SpecialKeyList"] is JToken specialKeyListToken
            )
            {
                if (specialKeyListToken.Type == JTokenType.Array)
                    _configData.SpecialKeyList = specialKeyListToken.ToObject<List<string>>();
            }

            if (
                fileValues.ContainsKey("CoupleKeyList")
                && fileValues["CoupleKeyList"] is JToken coupleKeyListToken
            )
            {
                if (coupleKeyListToken.Type == JTokenType.Array)
                    _configData.CoupleKeyList = coupleKeyListToken
                        .ToObject<List<Dictionary<string, string>>>()
                        .ConvertAll(dict => new CoupleKey(dict["Left"], dict["Right"]));
            }

            MergeWithDefaults();
        }

        private List<T> MergeLists<T>(List<T> original, List<T> defaults)
        {
            var result = new HashSet<T>(original); // 去重
            result.UnionWith(defaults); // 合并
            return result.ToList(); // 转回 List
        }

        // ponytail: 白名单固定两个值，无需外部配置
        private static readonly HashSet<string> ValidSpotlightModes = ["overlay", "fill"];

        private void MergeWithDefaults()
        {
            // 合并键值对配置
            foreach (var kvp in DefaultValue)
            {
                if (!_configData.Value.ContainsKey(kvp.Key))
                {
                    _configData.Value[kvp.Key] = kvp.Value;
                }
            }

            // 迁移旧格式模型列表（global.anthropic.* → 新短名）
            if (
                _configData.Value.TryGetValue("LiteLLMModelList", out var savedList)
                && savedList.Contains("global.")
            )
                _configData.Value["LiteLLMModelList"] = DefaultValue["LiteLLMModelList"];

            // SpotlightMode 白名单校验
            if (
                _configData.Value.TryGetValue("SpotlightMode", out var mode)
                && !ValidSpotlightModes.Contains(mode)
            )
            {
                System.Diagnostics.Debug.WriteLine(
                    $"[GlobalVariable] SpotlightMode 非法值 '{mode}'，已回退为 'overlay'"
                );
                _configData.Value["SpotlightMode"] = "overlay";
            }

            // 合并列表配置
            _configData.NormaKeyList = MergeLists(_configData.NormaKeyList, DefaultNormaKeyList);
            _configData.SpecialKeyList = MergeLists(
                _configData.SpecialKeyList,
                DefaultSpecialKeyList
            );
            _configData.CoupleKeyList = MergeLists(_configData.CoupleKeyList, DefaultCoupleKeyList);
        }

        private ConfigData CreateDefaultConfig()
        {
            return new ConfigData
            {
                Value = new Dictionary<string, string>(DefaultValue),
                NormaKeyList = [.. DefaultNormaKeyList],
                SpecialKeyList = [.. DefaultSpecialKeyList],
                CoupleKeyList = [.. DefaultCoupleKeyList],
            };
        }

        private static readonly object _saveLock = new();

        public void SaveValue(string key, string value)
        {
            lock (_saveLock)
            {
                SaveValueCore(key, value);
            }
        }

        private void SaveValueCore(string key, string value)
        {
            // 如果文件存在，先读取现有的配置内容
            OrderedDictionary existingConfig = new OrderedDictionary();
            if (File.Exists(FilePath))
            {
                var json = File.ReadAllText(FilePath, Encoding.UTF8);
                var tempDict =
                    JsonConvert.DeserializeObject<Dictionary<string, object>>(json)
                    ?? new Dictionary<string, object>();

                // 将 Dictionary 转换为 OrderedDictionary
                foreach (var kvp in tempDict)
                {
                    existingConfig[kvp.Key] = kvp.Value;
                }
            }

            // 更新或添加新的键值对
            if (existingConfig.Contains(key))
            {
                existingConfig[key] = value;
            }
            else
            {
                existingConfig.Add(key, value);
            }

            // 将 OrderedDictionary 转换为普通 Dictionary 以便序列化
            var orderedDictAsDict = existingConfig
                .Cast<DictionaryEntry>()
                .ToDictionary(entry => (string)entry.Key, entry => entry.Value);

            // 序列化回文件
            var updatedJson = JsonConvert.SerializeObject(orderedDictAsDict, Formatting.Indented);
            AtomicWrite(FilePath, updatedJson);

            // 同步内存
            Value[key] = value;
        }

        public void SaveConfig()
        {
            lock (_saveLock)
            {
                SaveConfigCore();
            }
        }

        private void SaveConfigCore()
        {
            // 创建一个新的有序字典，用于存储格式化后的值
            var formattedValue = new OrderedDictionary();

            foreach (var kvp in _configData.Value)
            {
                // 判断是否为长文本
                if (IsLongText(kvp.Value))
                {
                    if (kvp.Value.Contains("\n"))
                    {
                        // 如果是长文本，按行拆分为数组
                        formattedValue[kvp.Key] = kvp.Value.Split('\n');
                    }
                    else
                    {
                        var lines = new List<string>();
                        for (int i = 0; i < kvp.Value.Length; i += NumDesAddIn.MaxLineLength)
                        {
                            lines.Add(
                                kvp.Value.Substring(
                                    i,
                                    Math.Min(NumDesAddIn.MaxLineLength, kvp.Value.Length - i)
                                )
                            );
                        }
                        formattedValue[kvp.Key] = lines;
                    }
                }
                else
                {
                    // 如果不是长文本，直接存储
                    formattedValue[kvp.Key] = kvp.Value;
                }
            }

            // 添加列表配置
            formattedValue["NormaKeyList"] = _configData.NormaKeyList;
            formattedValue["SpecialKeyList"] = _configData.SpecialKeyList;
            formattedValue["CoupleKeyList"] = _configData.CoupleKeyList;

            // 将 OrderedDictionary 转换为普通 Dictionary 以便序列化
            var orderedDictAsDict = formattedValue
                .Cast<DictionaryEntry>()
                .ToDictionary(entry => (string)entry.Key, entry => entry.Value);

            // 序列化为 JSON
            var json = JsonConvert.SerializeObject(orderedDictAsDict, Formatting.Indented);

            // 写入文件（原子写入：先写临时文件，再替换）
            AtomicWrite(FilePath, json);
        }

        public void ResetToDefault(params string[] ignoreKey)
        {
            lock (_saveLock)
            {
                ResetToDefaultCore(ignoreKey);
            }
        }

        private void ResetToDefaultCore(params string[] ignoreKey)
        {
            try
            {
                // 从文件中读取当前配置
                var backupValues = new Dictionary<string, string>();
                if (File.Exists(FilePath))
                {
                    var json = File.ReadAllText(FilePath, Encoding.UTF8);
                    var existingConfig = JsonConvert.DeserializeObject<Dictionary<string, object>>(
                        json
                    );

                    // 备份需要保留的值
                    if (existingConfig != null)
                    {
                        foreach (var key in ignoreKey)
                        {
                            if (
                                existingConfig.ContainsKey(key)
                                && existingConfig[key] is string value
                            )
                            {
                                backupValues[key] = value;
                            }
                        }
                    }
                }

                //  重置配置数据为默认值
                _configData = CreateDefaultConfig();

                // 恢复保留的值
                foreach (var kvp in backupValues)
                {
                    if (_configData.Value.ContainsKey(kvp.Key))
                    {
                        _configData.Value[kvp.Key] = kvp.Value;
                    }
                }

                // 保存默认配置到文件（保持顺序一致）
                SaveConfig();

                // 提示用户操作成功
                MessageBox.Show(
                    @"全局变量已重置为默认值（部分值已保留）！",
                    @"操作成功",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                // 捕获异常并提示用户
                MessageBox.Show(
                    @$"重置失败：{ex.Message}",
                    @"错误",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        #endregion

        private static void AtomicWrite(string path, string content)
        {
            var fullPath = Path.GetFullPath(path);
            var directory = Path.GetDirectoryName(fullPath)!;
            var tmp = Path.Combine(
                directory,
                $".{Path.GetFileName(fullPath)}.{Guid.NewGuid():N}.tmp"
            );
            var bak = fullPath + ".bak";

            try
            {
                Directory.CreateDirectory(directory);
                File.WriteAllText(
                    tmp,
                    content,
                    new UTF8Encoding(encoderShouldEmitUTF8Identifier: false)
                );

                if (!File.Exists(fullPath))
                {
                    File.Move(tmp, fullPath);
                    return;
                }

                try
                {
                    File.Replace(tmp, fullPath, bak, ignoreMetadataErrors: true);
                }
                catch (Exception replaceError)
                {
                    // Network/redirected Documents may not support File.Replace. Keep the
                    // temporary file beside the target so the fallback rename stays on-volume.
                    try
                    {
                        // Some filesystems may complete the replace before reporting an error.
                        if (!File.Exists(tmp) && File.Exists(fullPath))
                            return;

                        if (File.Exists(fullPath))
                            File.Copy(fullPath, bak, overwrite: true);
                        File.Move(tmp, fullPath, overwrite: true);
                    }
                    catch (Exception fallbackError)
                    {
                        throw new IOException(
                            "配置文件原子替换和同目录回退写入均失败。",
                            new AggregateException(replaceError, fallbackError)
                        );
                    }
                }
            }
            catch (Exception ex)
            {
                // 两种写入方式都失败时，重启后改动会丢，必须留痕。
                PluginLog.Write($"[Config] 配置写入失败 {fullPath}: {ex.Message}");
            }
            finally
            {
                try
                {
                    File.Delete(tmp);
                }
                catch { }
            }
        }

        #region 长文本处理


        // 判断是否为长文本
        private bool IsLongText(string text)
        {
            return text?.Length > NumDesAddIn.LongTextThreshold;
        }

        #endregion

        #region 配置数据结构

        private struct ConfigData
        {
            public Dictionary<string, string> Value { get; set; }
            public List<string> NormaKeyList { get; set; }
            public List<string> SpecialKeyList { get; set; }
            public List<CoupleKey> CoupleKeyList { get; set; }
        }

        #endregion

        #region CoupleKey 结构体

        public struct CoupleKey(string left, string right)
        {
            public string Left { get; set; } = left;
            public string Right { get; set; } = right;

            public void Deconstruct(out string left, out string right)
            {
                left = Left;
                right = Right;
            }
        }

        #endregion
    }
}
