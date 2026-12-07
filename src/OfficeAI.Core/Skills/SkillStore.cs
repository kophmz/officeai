using System.Text;

namespace OfficeAI.Core.Skills;

/// <summary>
/// 技能的落盘与删除。
///
/// 一个技能就是一个文件（<c>users/skills/&lt;slug&gt;.md</c>），和用户手写的一模一样——
/// **不做数据库、不做索引**。理由是这东西本来就少（几条到几十条），
/// 而且"用户能直接在资源管理器里看一眼、改一行"比任何管理界面都可靠。
/// </summary>
public static class SkillStore
{
    public sealed record Result(bool Ok, string Name, string Message, string? Path);

    /// <summary>技能目录（`users/skills`）。</summary>
    public static string Directory(string dataDir) => Path.Combine(dataDir, "skills");

    /// <summary>
    /// 导入一本技能。已有同名文件就覆盖——用户拖一份新版进来，期待的就是"更新"，
    /// 而不是在旁边多出一个 `xxx-2.md` 让人分不清哪个生效。
    /// </summary>
    public static Result Import(string dataDir, string fileName, string content)
    {
        if (string.IsNullOrWhiteSpace(content))
        {
            return new Result(false, string.Empty, "文件是空的", null);
        }

        var parsed = SkillParser.Parse(content);

        if (parsed is null)
        {
            return new Result(false, string.Empty,
                "读不出技能内容：front matter（--- 开头那段）没有闭合，或者正文是空的", null);
        }

        // 正文为空等于"只有个标题"，装进去也指挥不了模型
        if (parsed.Prompt.Trim().Length == 0)
        {
            return new Result(false, parsed.Name, "技能正文是空的：只有标题没有指令", null);
        }

        var fallback = Path.GetFileNameWithoutExtension(fileName ?? string.Empty);
        var slug = SkillParser.Slug(parsed.Name.Length > 0 ? parsed.Name : fallback, "skill");

        var directory = Directory(dataDir);
        System.IO.Directory.CreateDirectory(directory);

        var path = Path.Combine(directory, slug + ".md");
        var existed = File.Exists(path);

        // 原样保存（front matter 留着）：下次读出来还是同一个名字和描述，
        // 而不是被我们重写成另一种格式
        File.WriteAllText(path, content, new UTF8Encoding(false));

        var name = parsed.Name.Length > 0 ? parsed.Name : slug;

        return new Result(true, name,
            (existed ? "已更新技能：" : "已导入技能：") + name
                + (parsed.Description.Length > 0 ? "（" + parsed.Description + "）" : string.Empty),
            path);
    }

    /// <summary>删掉一本技能。只允许删 `users/skills` 下的文件，且不许穿越出去。</summary>
    public static bool Delete(string dataDir, string id)
    {
        // id 形如 "file:月度对账.md" 或 "file:月度对账/SKILL.md"
        var relative = (id ?? string.Empty).Trim();
        var colon = relative.IndexOf(':');

        if (colon >= 0) relative = relative.Substring(colon + 1);
        if (relative.Length == 0) return false;

        // 挡路径穿越：拼完必须仍在技能目录里
        var root = Path.GetFullPath(Directory(dataDir));
        var full = Path.GetFullPath(Path.Combine(root, relative));

        if (!full.StartsWith(root, StringComparison.OrdinalIgnoreCase)) return false;
        if (!File.Exists(full)) return false;

        File.Delete(full);

        // 目录式的技能（<名字>/SKILL.md）删掉最后一份就顺手把空目录收掉
        var parent = Path.GetDirectoryName(full);
        if (parent is not null
            && !string.Equals(parent, root, StringComparison.OrdinalIgnoreCase)
            && System.IO.Directory.Exists(parent)
            && System.IO.Directory.GetFiles(parent).Length == 0
            && System.IO.Directory.GetDirectories(parent).Length == 0)
        {
            try
            {
                System.IO.Directory.Delete(parent);
            }
            catch (IOException)
            {
                // 删不掉就算了，空目录不影响功能
            }
        }

        return true;
    }
}
