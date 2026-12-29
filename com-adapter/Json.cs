using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace OfficeComutator;

static class Json
{
    public static T Read<T>(byte[] content)
    {
        return Read<T>(Encoding.UTF8.GetString(content));
    }

    public static T Read<T>(string content)
    {
        return new JavaScriptSerializer().Deserialize<T>(content);
    }

    /// <summary>Écrit en ASCII. En UTF-8, la moitié d'un emoji deviendrait un autre caractère, sans erreur.</summary>
    public static byte[] Write(object content)
    {
        return Encoding.ASCII.GetBytes(Regex.Replace(new JavaScriptSerializer().Serialize(content), @"[^\x00-\x7F]",
            character => "\\u" + ((int)character.Value[0]).ToString("x4")));
    }
}
