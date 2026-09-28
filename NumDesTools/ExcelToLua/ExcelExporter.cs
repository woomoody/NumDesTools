using System.Text;
using System.Text.RegularExpressions;
using Lua = NLua.Lua;
using Match = System.Text.RegularExpressions.Match;

namespace NumDesTools.ExcelToLua
{
    public class ExcelExporter
    {
        //excel文件夹

        // Unity 项目根，由 UnityProjectResolver 按 BasePath 推断+确认后缓存（取代硬编码 Code/）
        static readonly System.Threading.AsyncLocal<string> _currentUnityRoot = new();
        static readonly System.Threading.AsyncLocal<string> _resolvedBasePath = new();

        /// <summary>当前解析到的 Unity 项目根（EnsureUnityRoot 后有值），供调用方拿输出目录。</summary>
        public static string CurrentUnityRoot => _currentUnityRoot.Value;

        static string LocalizationOutputTempFolder => $"{_currentUnityRoot.Value}/Localizations/Lua";

        //lua文件夹
        static string LuaOutputFolder => $"{_currentUnityRoot.Value}/Assets/LuaScripts/Tables";

        //luatemp文件夹
        static string LuaOutputTempFolder => $"{_currentUnityRoot.Value}/Assets/LuaScripts/TablesTemp~";

        static string LocalizationOutputFolder =>
            $"{_currentUnityRoot.Value}/Assets/LuaScripts/Localizations";

        //json文件夹
        static string JsonOutputFolder => $"{_currentUnityRoot.Value}/Assets/Game/Jsons";

        //导出json的excel列表
        static List<string> _toJsonExcels = new List<string>() { "Configs", "LocalizationFonts" };

        //c#多语言表
        static string CLocalizationExcelFile => "LocalizationDefault";

        //lua多语言表
        static string LuaLocalizationExcelFile => "Localizations";

        //UI配置表
        static string UiconfigExcelFile => "UIConfigs";

        //UI配置表
        static string UiItemconfigExcelFile => "UIItemConfigs";

        //三方支付配表
        private static string RechargeGlobalOfficial => "RechargeGlobalOfficial";

        //三方支付V2配表 - google
        // ReSharper disable once InconsistentNaming
        private static string RechargeThirdPayV2_GP => "RechargeGP";

        //三方支付V2配表 - ios
        // ReSharper disable once InconsistentNaming
        private static string RechargeThirdPayV2_ios => "RechargeIOS";

        //Config配置表
        static string ConfigExcelFile => "AliceConfigs";

        private static string[] _localizations =
        {
            "ChineseSimplified",
            "English",
            "German",
            "French",
            "Russian",
            "Spanish",
            "PortuguesePortugal",
            "Japanese",
            "Korean",
            "ChineseTraditional",
            "Italian",
        };

        private static string[] _localizationsExcludeFileName =
        {
            "LocalizationDefault",
            "LocalizationFonts",
        };

        // ReSharper disable once RedundantDefaultMemberInitializer
        private static readonly System.Threading.AsyncLocal<bool> _needMergeLocalization = new();
        public static bool NeedMergeLocalization
        {
            get => _needMergeLocalization.Value;
            set => _needMergeLocalization.Value = value;
        }

        // 每次导出上下文拥有自己的文件集合；并行工作线程共享当前上下文中的线程安全 Bag。
        private static readonly System.Threading.AsyncLocal<System.Collections.Concurrent.ConcurrentBag<string>> _newFiles = new();
        private static System.Collections.Concurrent.ConcurrentBag<string> NewFiles =>
            _newFiles.Value ??= new System.Collections.Concurrent.ConcurrentBag<string>();
        private static readonly System.Threading.AsyncLocal<bool> _suppressCliUi = new();
        private static readonly System.Threading.AsyncLocal<string> _cliUnityRoot = new();
        private static readonly System.Threading.AsyncLocal<Action<string>> _recordOutput = new();
        private static readonly System.Threading.AsyncLocal<bool> _strictFullExport = new();

        public static void ExportAllExcel()
        {
            //bool confirm = EditorUtility.DisplayDialog("导出全部Excel","是否导出全部，耗时长","确定","取消");
            //if (confirm)
            //{
            //	Debug.Log("执行操作");
            //	ExportAll();
            //}
            //else
            //{
            //	Debug.Log("取消操作");
            //}
        }

        public static void ExportAll(string[] files, int exportType = 0)
        {
            NewFiles.Clear();
            if (!EnsureUnityRoot())
                return;
            List<FieldData> luaTableFields = new List<FieldData>();
            var luaCheck = new Lua();

            PluginLog.Verbose($"=== excel export type:{exportType}");
            if (exportType == 0)
            {
                if (!Directory.Exists(LuaOutputFolder))
                    Directory.CreateDirectory(LuaOutputFolder);
            }
            else
            {
                if (!Directory.Exists(LuaOutputTempFolder))
                {
                    Directory.CreateDirectory(LuaOutputTempFolder);
                    var nonOutputSrc = Path.Combine(LuaOutputFolder, "NonOutputTable");
                    var nonOutputDst = Path.Combine(LuaOutputTempFolder, "NonOutputTable");
                    if (Directory.Exists(nonOutputSrc) && !Directory.Exists(nonOutputDst))
                        CopyDirectory(nonOutputSrc, nonOutputDst);
                }
            }

            for (int i = 0; i < files.Length; i++)
            {
                string file = files[i].Replace('\\', '/');
                string fileName = Path.GetFileNameWithoutExtension(file);
                if (fileName.Contains("#") || fileName.Contains("~"))
                    continue;

                var isAll = fileName.Contains("$");
                Export(
                    file,
                    fileName,
                    luaTableFields,
                    isAll,
                    fileName.Contains("$$"),
                    luaCheck,
                    exportType
                );
            }

            if (NeedMergeLocalization)
            {
                MergeLocalizationLuaFile();
            }

            luaCheck.Dispose();

            if (!_suppressCliUi.Value)
            {
                LogDisplay.RecordLine(
                    "[{0}] ,{1}",
                    DateTime.Now.ToString(CultureInfo.InvariantCulture),
                    "导表完成"
                );
                PluginLog.Verbose("导表完成!");
            }
            NotifyUnityForNewFiles();
        }

        /// <summary>
        /// CLI/lazygit 入口：复用完整 ExportAll（包括特殊表、多 Sheet、拆表和 JSON 分支），
        /// 只把 Unity 根目录作为显式参数注入，避免命令行触发 Excel/FolderBrowserDialog。
        /// </summary>
        public static void ExportAllFromCli(string[] files, string unityRoot, int exportType = 0)
        {
            if (!UnityProjectResolver.IsUnityProject(unityRoot))
                throw new DirectoryNotFoundException($"不是有效 Unity 项目根（缺少 Assets/ProjectSettings）：{unityRoot}");

            var previousRoot = _cliUnityRoot.Value;
            var previousSuppress = _suppressCliUi.Value;
            _cliUnityRoot.Value = Path.GetFullPath(unityRoot);
            _suppressCliUi.Value = true;
            try
            {
                ExportAll(files, exportType);
            }
            finally
            {
                _suppressCliUi.Value = previousSuppress;
                _cliUnityRoot.Value = previousRoot;
            }
        }

        /// <summary>
        /// 无 Excel/Unity UI 的单表导出入口。核心仍走 ExcelReader + LuaCodeGenerator，
        /// 用于 CLI/lazygit；不复制、不改写导表规则。
        /// </summary>
        public static string ExportSingleToLua(string inputPath, string outputDirectory)
        {
            if (!File.Exists(inputPath))
                throw new FileNotFoundException("Excel 文件不存在。", inputPath);
            var data = ExcelReader.Read(inputPath, 1, 1, singleSheetMode: true).FirstOrDefault();
            if (data is null || data.fields.Count == 0)
                throw new InvalidDataException("没有找到合法的配置 Sheet。");
            var tableName = Path.GetFileNameWithoutExtension(inputPath);
            var outputPath = Path.Combine(outputDirectory, $"{tableName}.lua.txt");
            var lua = LuaCodeGenerator.ToLuaTable(data, $"Tables.{tableName}", null, false);
            Directory.CreateDirectory(outputDirectory);
            ValidateLua($"Tables.{tableName}", lua, null);
            WriteTextLfIfChanged(outputPath, lua);
            return outputPath;
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        public static void ClearNewFiles() => NewFiles.Clear();

        /// <summary>记录本次真实导出路径；调用方在并行批次中使用线程安全的集合。</summary>
        public static IDisposable RecordExportedPaths(Action<string> record, bool strictFullExport = false)
        {
            ArgumentNullException.ThrowIfNull(record);
            var previous = _recordOutput.Value;
            var previousStrict = _strictFullExport.Value;
            var previousNewFiles = _newFiles.Value;
            var previousNeedMerge = NeedMergeLocalization;
            _newFiles.Value = new System.Collections.Concurrent.ConcurrentBag<string>();
            NeedMergeLocalization = false;
            _recordOutput.Value = record;
            _strictFullExport.Value = strictFullExport;
            return new OutputRecordingScope(previous, previousStrict, previousNewFiles, previousNeedMerge);
        }

        private sealed class OutputRecordingScope(
            Action<string> previous,
            bool previousStrict,
            System.Collections.Concurrent.ConcurrentBag<string> previousNewFiles,
            bool previousNeedMerge
        ) : IDisposable
        {
            public void Dispose()
            {
                _recordOutput.Value = previous;
                _strictFullExport.Value = previousStrict;
                _newFiles.Value = previousNewFiles;
                NeedMergeLocalization = previousNeedMerge;
            }
        }

        public static void NotifyUnityForNewFiles()
        {
            if (_suppressCliUi.Value)
            {
                NewFiles.Clear();
                return;
            }
            if (NewFiles.Count == 0)
                return;

            var unityProcs = System
                .Diagnostics.Process.GetProcessesByName("Unity")
                .Where(p => p.MainWindowHandle != IntPtr.Zero)
                .ToList();

            if (unityProcs.Count > 0)
            {
                SetForegroundWindow(unityProcs[0].MainWindowHandle);
                PluginLog.Verbose($"[ExcelToLua] 激活 Unity 生成 {NewFiles.Count} 个 .meta");
            }
            else
            {
                var fileList = string.Join("\n", NewFiles.Select(Path.GetFileName).Take(10));
                var more = NewFiles.Count > 10 ? $"\n…共 {NewFiles.Count} 个" : "";
                System.Windows.MessageBox.Show(
                    $"导出完成，但有 {NewFiles.Count} 个新文件尚未生成 .meta：\n\n{fileList}{more}\n\n请打开 Unity 项目以自动生成。",
                    "需要打开 Unity",
                    System.Windows.MessageBoxButton.OK,
                    System.Windows.MessageBoxImage.Information
                );
            }

            NewFiles.Clear();
        }

        // 取代 Application.dataPath：Unity 项目根由 Resolver 推断+确认+缓存。
        // 会话中途切 BasePath（换配置/换项目）则强制重解析，防写飞。
        public static bool EnsureUnityRoot(string basePath = null)
        {
            if (_suppressCliUi.Value && UnityProjectResolver.IsUnityProject(_cliUnityRoot.Value))
            {
                _currentUnityRoot.Value = _cliUnityRoot.Value;
                return true;
            }
            basePath ??= NumDesAddIn.BasePath;
            var normalized = UnityProjectResolver.Normalize(basePath);
            if (
                _currentUnityRoot.Value is not null
                && normalized == _resolvedBasePath.Value
                && UnityProjectResolver.IsUnityProject(_currentUnityRoot.Value)
            )
            {
                return true;
            }

            _currentUnityRoot.Value = UnityProjectResolver.Resolve(basePath);
            _resolvedBasePath.Value = normalized;
            if (!UnityProjectResolver.IsUnityProject(_currentUnityRoot.Value))
            {
                PluginLog.Write("[ExcelToLua] 未确定 Unity 项目根，跳过导表。");
                LogDisplay.RecordLine(
                    "[{0}] ,{1}",
                    DateTime.Now.ToString(CultureInfo.InvariantCulture),
                    "未确定Unity项目根,导表中止"
                );
                LogDisplay.Show();
                return false;
            }
            PluginLog.Verbose($"[ExcelToLua] 输出目录: {LuaOutputFolder}");
            return true;
        }

        // 写前 LF 归一；目标已存在且内容完全相同则跳过，避免改 mtime 产生 git 假脏。
        // 照搬 Unity 端 Assets/Editor/Excel/ExcelExporter.cs WriteTextLfIfChanged。
        static void WriteTextLfIfChanged(string path, string text)
        {
            if (!string.IsNullOrEmpty(text))
            {
                text = text.Replace("\r\n", "\n");
            }

            if (File.Exists(path) && File.ReadAllText(path).Replace("\r\n", "\n") == text)
            {
                _recordOutput.Value?.Invoke(path);
                return;
            }

            File.WriteAllText(path, text);
            _recordOutput.Value?.Invoke(path);
        }

        private static void CopyDirectory(string src, string dst)
        {
            Directory.CreateDirectory(dst);
            foreach (var file in Directory.GetFiles(src))
                File.Copy(file, Path.Combine(dst, Path.GetFileName(file)), true);
            foreach (var dir in Directory.GetDirectories(src))
                CopyDirectory(dir, Path.Combine(dst, Path.GetFileName(dir)));
        }

        //[MenuItem("Tools/导出Excel(只导出Git变更)", false, 2001)]
        // ReSharper disable once UnusedMember.Local
        static void ExportGitChangedExcelFiles()
        {
            var files = GetGitChangedExcelFiles();
            ExportAll(files.ToArray());
        }

        static List<string> GetGitChangedExcelFiles()
        {
            string command =
                "git config --global core.quotepath false&cd .&cd ../public/Excels&git status .";
            command = "/c chcp 437&&" + command.Trim().TrimEnd('&') + "&exit";

            Process process = new Process();
            process.StartInfo.FileName = "cmd.exe";
            process.StartInfo.Arguments = command;
            process.StartInfo.RedirectStandardOutput = true;
            process.StartInfo.RedirectStandardError = true;
            process.StartInfo.UseShellExecute = false;
            process.StartInfo.CreateNoWindow = true;

            List<string> files = new List<string>();
            Regex fileRegex = new Regex(@"(\w+/[^~#].+?\.xlsx?)");

            string basePath = Path.Combine(NumDesAddIn.BasePath, ".."); // BasePath 指向 Excels\Tables，上一级即 Excels 根（对齐 Code 版 dataPath/../.. 语义）

            // ReSharper disable once UnusedParameter.Local
            process.OutputDataReceived += (sender, e) =>
            {
                var line = e.Data;
                // ReSharper disable once AssignNullToNotNullAttribute
                if (fileRegex.IsMatch(line))
                {
                    var match = fileRegex.Match(line);
                    string file = Path.Combine(basePath, match.Groups[1].Value);
                    files.Add(file);
                }
            };

            //process.ErrorDataReceived += (sender, e) => {};

            process.Start();
            process.BeginOutputReadLine();
            //process.BeginErrorReadLine();
            process.WaitForExit();
            process.Close();

            var results = new List<string>();
            foreach (var file in files)
                if (File.Exists(file))
                    results.Add(file);

            return results;
        }

        public static void Export(
            string file,
            string fileName,
            List<FieldData> luaTableFields,
            bool isAll,
            bool isIgnoreCheckNullValue,
            Lua luaCheck = null,
            int exportType = 0
        )
        {
            List<SheetData> list = ExcelReader.Read(file, 1, 1, !isAll, exportType == 2);
            if (list.Count == 0 || list[0].fields.Count == 0)
            {
                if (_strictFullExport.Value)
                    throw new InvalidDataException($"没有可导出的配置 Sheet: {file}");
                return;
            }
            int count = 1;
            if (isAll)
            {
                count = list.Count;
            }

            var excelName = fileName;
            for (int i = 0; i < count; i++)
            {
                var data = list[i];
                if (isAll)
                {
                    fileName = data.name;
                }
                if (
                    Path.GetFileName(Path.GetDirectoryName(file)) == LuaLocalizationExcelFile
                    && !_localizationsExcludeFileName.Contains(fileName)
                )
                {
                    //localization to lua table
                    string output = $"{LocalizationOutputTempFolder}";
                    ExportLuaLocationTables(data, output);
                    //clear Editor Localization Data
                    //LocalizationManager.Instance.ClearLocalizationData();
                }
                else if (fileName == CLocalizationExcelFile)
                {
                    //localization to json
                    string output = $"{JsonOutputFolder}";
                    ExportCLocationTables(data, output);
                }
                else if (fileName == UiconfigExcelFile)
                {
                    //ui config to lua table
                    string output = $"{LuaOutputFolder}/UIs.lua.txt";
                    if (
                        !ExportLuaTable(
                            output,
                            data,
                            "UIs",
                            data.fields[1],
                            false,
                            excelName,
                            luaCheck,
                            exportType
                        )
                    )
                    {
                        continue;
                    }
                }
                else if (fileName == UiItemconfigExcelFile)
                {
                    //ui config to lua table
                    string output = $"{LuaOutputFolder}/UIAppendItems.lua.txt";
                    if (
                        !ExportLuaTable(
                            output,
                            data,
                            "UIAppendItems",
                            data.fields[1],
                            false,
                            excelName,
                            luaCheck,
                            exportType
                        )
                    )
                    {
                        continue;
                    }
                    // ExportLuaTable(output, data, "UIAppendItems", data.fields[1]);
                }
                else if (fileName == ConfigExcelFile)
                {
                    //config to json
                    string output = $"{JsonOutputFolder}";
                    string outputWritePath = $"{output}/{fileName}.json";

                    string jsonValue = JsonCodeGenerator.ConfigToJsonCode(data);
                    if (!Directory.Exists(output))
                        Directory.CreateDirectory(output);
                    WriteTextLfIfChanged(outputWritePath, jsonValue);
                }
                else if (_toJsonExcels.Contains(fileName))
                {
                    //excel to json
                    string output = $"{JsonOutputFolder}";
                    string outputWritePath = $"{output}/{fileName}.json";

                    string jsonValue = JsonCodeGenerator.ToJsonCode(data);
                    if (!Directory.Exists(output))
                        Directory.CreateDirectory(output);
                    WriteTextLfIfChanged(outputWritePath, jsonValue);
                }
                else
                {
                    if (data.name.Contains("#"))
                    {
                        if (_strictFullExport.Value)
                            throw new InvalidDataException($"跳过包含 # 的 Sheet: {file} / {data.name}");
                        continue;
                    }

                    if (!Regex.IsMatch(fileName, "^[a-zA-Z_0-9]+$"))
                    {
                        LogDisplay.RecordLine(
                            "[{0}] , {1}表名非法",
                            DateTime.Now.ToString(CultureInfo.InvariantCulture),
                            fileName
                        );

                        LogDisplay.Show();

                        PluginLog.Write(
                            $"配表名称非法 ：<<{fileName}>> 已跳过该表，相关策划需确认"
                        );
                        if (_strictFullExport.Value)
                            throw new InvalidDataException($"配表名称非法: {fileName}");
                        continue;
                    }

                    //excel to lua table
                    string output = $"{LuaOutputFolder}/{fileName}.lua.txt";
                    if (fileName == "Constant")
                    {
                        if (!ExportConstantLuaTable(data, output))
                        {
                            if (_strictFullExport.Value)
                                throw new InvalidDataException($"常量表未生成输出: {file}");
                            continue;
                        }
                        // ExportConstantLuaTable(data, output);
                    } /*
				else if (data.fields[0].type == FieldTypeDefine.STRING)
				{
					ExportLuaTable(output, data, $"{data.name}s", data.fields[1]);
				}*/
                    else
                    {
                        if (
                            !ExportLuaTable(
                                output,
                                data,
                                $"Tables.{fileName}",
                                null,
                                isIgnoreCheckNullValue,
                                excelName,
                                luaCheck,
                                exportType
                            )
                        )
                        {
                            if (_strictFullExport.Value)
                                throw new InvalidDataException($"配置表未生成输出: {file} / {fileName}");
                            continue;
                        }
                    }

                    luaTableFields.Add(new FieldData() { name = fileName, desc = data.desc });
                }

                //三方支付表单独超导一份Json
                if (
                    fileName == RechargeGlobalOfficial
                    || fileName == RechargeThirdPayV2_GP
                    || fileName == RechargeThirdPayV2_ios
                )
                {
                    //config to json
                    string output = $"{JsonOutputFolder}";
                    string outputWritePath = $"{output}/{fileName}.json";

                    string jsonValue = JsonCodeGenerator.RechargeToJson(data);
                    if (!Directory.Exists(output))
                        Directory.CreateDirectory(output);
                    WriteTextLfIfChanged(outputWritePath, jsonValue);
                }

                LogDisplay.RecordLine(
                    "[{0}] , {1}完成导表",
                    DateTime.Now.ToString(CultureInfo.InvariantCulture),
                    fileName
                );
                PluginLog.Verbose($"{fileName} done.");
            }
        }

        /// <summary>
        /// 导出常量表
        /// </summary>
        /// <param name="data"></param>
        /// <param name="output"></param>
        static bool ExportConstantLuaTable(SheetData data, string output)
        {
            string tableName = $"Tables.{data.name}";

            var keyField = data.fields[0];
            var valueField = data.fields[2];
            var commentField = data.fields[1];
            string luaTableValue = LuaCodeGenerator.ToLuaTableByKeyValue(
                data,
                tableName,
                keyField,
                valueField,
                commentField,
                "常量表"
            );
            FileInfo fileInfo = new FileInfo(output);
            if (fileInfo.Directory is not null && !fileInfo.Directory.Exists)
                fileInfo.Directory.Create();
            FileWriteLuaText(data.name, output, luaTableValue);

            return true;
        }

        static bool ExportLuaTable(
            string outputFile,
            SheetData data,
            string tableName,
            FieldData commentField,
            bool isIgnoreCheckNullValue,
            string excelName = null,
            Lua luaCheck = null,
            int exportType = 0
        )
        {
            FileInfo file = new FileInfo(outputFile);

            if (file.Directory is not null && !file.Directory.Exists)
                file.Directory.Create();

            // exportType != 0：同时写一份空表到 TempFolder
            if (exportType != 0)
            {
                string tempOutput = outputFile.Replace(LuaOutputFolder, LuaOutputTempFolder);
                string emptyValue = LuaCodeGenerator.ToEmptyLuaTable(
                    data,
                    tableName,
                    excelName ?? tableName,
                    commentField,
                    isIgnoreCheckNullValue
                );
                FileWriteLuaText(tableName, tempOutput, emptyValue, luaCheck);
            }

            // exportType == 2：只要空表，不写正式数据
            if (exportType == 2)
                return true;

            bool isSplitMode = false;
            //判断是否拆表,有无对应字段
            for (int i = 0; i < data.fields.Count; i++)
            {
                if (data.fields[i].name == LuaCodeGenerator.SplitFieldName)
                {
                    isSplitMode = true;
                    break;
                }
            }

            var ownLua = luaCheck == null;
            if (ownLua)
                luaCheck = new Lua();

            if (isSplitMode) // 需要拆分表
            {
                //需要重新整理 output 路径
                string mainTxtPath = $"{data.name}.lua.txt"; // 原始输出文件
                var luaTableValues = LuaCodeGenerator.ToLuaTableSplitMode(
                    data,
                    tableName,
                    isIgnoreCheckNullValue
                );
                foreach (var valuePair in luaTableValues)
                {
                    string curTxtPath = $"{valuePair.Key}.lua.txt"; // 当前输出文件
                    string curOutputFile = outputFile.Replace(mainTxtPath, curTxtPath); //当前输出路径
                    string subTabName = $"Tables.{valuePair.Key}"; // 子表名称
                    FileWriteLuaText(subTabName, curOutputFile, valuePair.Value, luaCheck);
                }
            }
            else // 导出单表
            {
                string luaTableValue = LuaCodeGenerator.ToLuaTable(
                    data,
                    tableName,
                    commentField,
                    isIgnoreCheckNullValue
                );
                FileWriteLuaText(tableName, outputFile, luaTableValue, luaCheck);
            }

            if (ownLua)
                luaCheck.Dispose();

            return true;
        }

        /// <summary>
        /// 导出lua语言表table
        /// </summary>
        /// <param name="data"></param>
        /// <param name="output"></param>
        static void ExportLuaLocationTables(SheetData data, string output)
        {
            for (int i = 2; i < data.fields.Count; i++)
            {
                string locationName = $"{data.fields[i].name}";
                string unused = $"{output}/{data.name}{locationName}.lua.txt";

                FieldData keyField = data.fields[0]; //key field
                FieldData commentField = data.fields[1]; //注释
                FieldData valueField = data.fields[i]; //内容
                string tableName = $"Localizations.{locationName}";
                string tableDesc = $"本地化配置: {valueField.desc}";
                string luaTableValue = LuaCodeGenerator.ToLuaTableByKeyValue(
                    data,
                    tableName,
                    keyField,
                    valueField,
                    commentField,
                    tableDesc,
                    false
                );
                if (!Directory.Exists(output))
                    if (output is not null)
                    {
                        Directory.CreateDirectory(output);
                    }

                WriteTextLfIfChanged($"{output}/{data.name}{locationName}.lua.txt", luaTableValue);
            }

            NeedMergeLocalization = true;
            if (File.Exists($"{LocalizationOutputFolder}/{LuaLocalizationExcelFile}.lua.txt"))
            {
                return;
            }

            //Localizations.lua.txt
            string value = LuaCodeGenerator.FieldsToLuaTable(
                data.fields,
                LuaLocalizationExcelFile,
                2,
                "本地化配置"
            );
            //添加两个自定义方法
            StringBuilder text = new StringBuilder(value);
            text.AppendLine(
                @"
--- 初始化语言表Table, 设置语言不存在的错误打印, 并返回语言key
function Localizations.Init(t)
	setmetatable(t, {__index=function(_t, key)
		local errMsg = ""Localization Key '"" .. key .. ""' is not exist!""
		Debug.LogError(errMsg)
		if IsEditor then Solar.Log.MessageBox(errMsg); end
		return key
	end})
end

-- Lua层本地化语言表数据关联回调全局事件派发(由C#回调回来)(此处自动生成，请不要手动修改！)
function __RELATE_LOCALIZATION_TABLE_DATA()
	if Lang then setmetatable(Lang, nil) end
	local languageName = tostring(SolarRoot.Localization.LanguageName)
	local result, msg = pcall(require, ""Localizations"" .. languageName)
	if not result then Debug.LogError(msg) end
	Lang = Localizations[languageName]
	if not Lang then
		PrintError(string.format(""the language [%s] is not support!"", languageName))
		require(""LocalizationsEnglish"")
		languageName = ""English""
	end
	if SolarRoot.Lua:HasPatchFile(""LocalizationsPatch"") then
		local _, dat = pcall(require, ""LocalizationsPatch"")
		if dat and type(dat) == ""table"" then
			local changes = dat[languageName]
			if changes and type(changes) == ""table"" then
				for k, v in pairs(changes) do
					Lang[k] = v
				end
			end
		end
	end
	Localizations.Init(Lang)
end

__RELATE_LOCALIZATION_TABLE_DATA()"
            );

            WriteTextLfIfChanged(
                $"{LocalizationOutputFolder}/{LuaLocalizationExcelFile}.lua.txt",
                text.ToString()
            );
        }

        /// <summary>
        /// 导出c#端语言表
        /// </summary>
        /// <param name="data"></param>
        /// <param name="output"></param>
        static void ExportCLocationTables(SheetData data, string output)
        {
            for (int i = 1; i < data.fields.Count; i++)
            {
                SheetData sub = new SheetData(data.startRow, data.startCol);
                sub.name = data.name + data.fields[i].name;
                string outputFile = $"{output}/{sub.name}.json";

                sub.AddField(data.fields[0]); //key field
                sub.AddField(data.fields[i]); //内容
                sub.rows = data.rows;
                string jsonValue = JsonCodeGenerator.LocalizationToJson(sub);
                if (!Directory.Exists(output))
                    if (output is not null)
                    {
                        Directory.CreateDirectory(output);
                    }

                WriteTextLfIfChanged(outputFile, jsonValue);
            }
        }

        /// <summary>
        /// 写入lua文件
        /// </summary>
        /// <param name="name"> 表名 </param>
        /// <param name="path"> 保存路径 </param>
        /// <param name="contents"> 存储信息 </param>
        /// <param name="lua"> 传入lua环境，可空若外部循环调用建议自己在循环开始时创建lua循环结束时释放 </param>
        private static void FileWriteLuaText(
            string name,
            string path,
            string contents,
            Lua lua = null
        )
        {
            ValidateLua(name, contents, lua);
            WriteTextLfIfChanged(path, contents);
            if (!File.Exists(path + ".meta"))
                NewFiles.Add(path);
        }

        private static void ValidateLua(string name, string contents, Lua lua)
        {
            if (name == "Localizations")
                return;

            var ownLua = lua is null;
            if (ownLua)
                lua = new Lua();
            try
            {
                string setup = @$"
            Tables = {{}}
            {name.Split('_')[0]} = {{}}
            Tables.SetDataTableMetatable = function() end
            Tables.SetSubTableMetatable = function() end
";
                lua.DoString(setup + contents);
            }
            catch (Exception e)
            {
                LogDisplay.RecordLine(
                    "[{0}] ,配表导出文件无法正确编译，请检查配置。   :{1}",
                    DateTime.Now.ToString(CultureInfo.InvariantCulture),
                    name
                );
                LogDisplay.Show();
                PluginLog.Write($"配表导出文件无法正确编译，请检查配置。   : {name}\n{e.Message}");
                throw new InvalidOperationException($"配表导出文件无法正确编译，请检查配置。表: {name}", e);
            }
            finally
            {
                if (ownLua)
                    lua.Dispose();
            }
        }

        public static void MergeLocalizationLuaFile()
        {
            foreach (var language in _localizations)
            {
                string originPath = Path.Combine(
                    LocalizationOutputFolder,
                    $"{LuaLocalizationExcelFile}{language}.lua.txt"
                );
                string[] content = new[] { $"{LuaLocalizationExcelFile}.{language} = {{" };
                string[] files = Directory.GetFiles(
                    LocalizationOutputTempFolder,
                    $"*{language}.lua.txt",
                    SearchOption.AllDirectories
                );
                foreach (var file in files)
                {
                    var tempFile = File.ReadAllLines(file);
                    tempFile = tempFile.Skip(2).ToArray();
                    tempFile = tempFile.Take(tempFile.Length - 1).ToArray();
                    content = content.Concat(tempFile).ToArray();
                }

                content = content.Append("}").ToArray();
                WriteTextLfIfChanged(originPath, string.Join("\n", content) + "\n");
            }

            CheckLocalizationLuaDuplicateKeys();
            NeedMergeLocalization = false;
        }

        public static void CheckLocalizationLuaDuplicateKeys()
        {
            string originPath = Path.Combine(
                LocalizationOutputFolder,
                $"{LuaLocalizationExcelFile}English.lua.txt"
            );
            string[] content = File.ReadAllLines(originPath);
            HashSet<string> map = new HashSet<string>(content.Length);
            HashSet<string> duplicatekeys = new HashSet<string>();
            string pattern = @"\[""([^""]+)""\]";
            int count = 0;
            foreach (var line in content)
            {
                Match match = Regex.Match(line, pattern);

                if (match.Success)
                {
                    string key = match.Groups[1].Value;
                    if (map.Contains(key))
                    {
                        duplicatekeys.Add(key);
                    }
                    else
                    {
                        map.Add(key);
                    }

                    count++;
                }
            }

            if (duplicatekeys.Count > 0)
            {
                string[] files = Directory.GetFiles(
                    LocalizationOutputTempFolder,
                    $"*English.lua.txt",
                    SearchOption.AllDirectories
                );
                List<string> contents = new List<string>();
                List<string> fileNames = new List<string>();
                foreach (var file in files)
                {
                    var tempFile = File.ReadAllText(file);
                    contents.Add(tempFile);
                    fileNames.Add(Path.GetFileName(file).Replace("English.lua.txt", ".xlsx"));
                }
                foreach (var key in duplicatekeys)
                {
                    LogDisplay.RecordLine(
                        "[{0}] , ===多语言存在重复key:{1}",
                        DateTime.Now.ToString(CultureInfo.InvariantCulture),
                        key
                    );

                    LogDisplay.Show();

                    PluginLog.Verbose("===多语言存在重复key:" + key);
                    for (int i = 0; i < contents.Count; i++)
                    {
                        if (contents[i].Contains($"\"{key}\""))
                        {
                            LogDisplay.RecordLine(
                                "[{0}] , ===重复key字段在表:{1}",
                                DateTime.Now.ToString(CultureInfo.InvariantCulture),
                                fileNames[i]
                            );

                            LogDisplay.Show();

                            PluginLog.Verbose("===重复key字段在表:" + fileNames[i]);
                        }
                    }
                }
            }

            LogDisplay.RecordLine(
                "[{0}] , ===多语言表总数:",
                DateTime.Now.ToString(CultureInfo.InvariantCulture),
                count
            );

            PluginLog.Verbose("===多语言表总数:" + count);
        }

        public static void CheckLocalizationLuaDuplicateValues()
        {
            string originPath = Path.Combine(
                LocalizationOutputFolder,
                $"{LuaLocalizationExcelFile}ChineseSimplified.lua.txt"
            );
            string[] content = File.ReadAllLines(originPath);
            Dictionary<string, int> map = new Dictionary<string, int>(content.Length);
            string pattern = @"=\s*""([^""]+)"""; // 匹配 "任意非引号内容"
            int count = 0;
            int countAll = 0;
            foreach (var line in content)
            {
                Match match = Regex.Match(line, pattern);

                if (match.Success)
                {
                    string v = match.Groups[1].Value;
                    if (map.ContainsKey(v))
                    {
                        map[v]++;
                        countAll++;
                    }
                    else
                    {
                        map.Add(v, 1);
                    }
                }
            }

            var sortedDict = map.OrderByDescending(x => x.Value)
                .ToDictionary(x => x.Key, x => x.Value);

            foreach (var item in sortedDict)
            {
                if (item.Value > 1)
                {
                    LogDisplay.RecordLine(
                        "[{0}] , === 多语言值{1}:重复数量:{2}}",
                        DateTime.Now.ToString(CultureInfo.InvariantCulture),
                        item.Key,
                        item.Value
                    );

                    LogDisplay.Show();

                    PluginLog.Verbose($"=== 多语言值:{item.Key} 重复数量:{item.Value}");
                    count++;
                }
                else
                {
                    break;
                }
            }

            LogDisplay.RecordLine(
                "[{0}] , ===多语言重复数量:{1}",
                DateTime.Now.ToString(CultureInfo.InvariantCulture),
                count
            );

            LogDisplay.RecordLine(
                "[{0}] , ===多语言重复行总数:{1}",
                DateTime.Now.ToString(CultureInfo.InvariantCulture),
                countAll
            );
            PluginLog.Verbose("===多语言重复数量:" + count);
            PluginLog.Verbose("===多语言重复行总数:" + countAll);
        }
    }
}
