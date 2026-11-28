using Newtonsoft.Json;

namespace NumDesTools.Scanner;

internal static class ScannerStateJson
{
    internal static T Read<T>(string path, Func<T> initial) where T : class
    {
        string json;
        try
        {
            json = File.ReadAllText(path);
        }
        catch (FileNotFoundException)
        {
            return initial();
        }
        catch (DirectoryNotFoundException)
        {
            return initial();
        }

        try
        {
            return JsonConvert.DeserializeObject<T>(json)
                ?? throw new JsonSerializationException("State is null or empty.");
        }
        catch (JsonException ex)
        {
            throw new JsonSerializationException($"Invalid Scanner state: {path}", ex);
        }
    }
}
