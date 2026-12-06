using System.Linq;

namespace MyApp6;

public interface IPasswordAuditLogger
{
    void LogCheck(string usernameOrContext, bool isStrong);
}

public sealed class PasswordStrengthChecker
{
    private const int MinLength = 8;
    private readonly IPasswordAuditLogger? _logger;

    public PasswordStrengthChecker(IPasswordAuditLogger? logger = null)
    {
        _logger = logger;
    }

    public bool IsStrong(string? password, string context = "default")
    {
        if (string.IsNullOrEmpty(password))
        {
            return Complete(context, false);
        }

        if (password.Length < MinLength)
        {
            return Complete(context, false);
        }

        if (!password.Any(char.IsDigit))
        {
            return Complete(context, false);
        }

        if (!password.Any(char.IsUpper))
        {
            return Complete(context, false);
        }

        if (!password.Any(char.IsLower))
        {
            return Complete(context, false);
        }

        return Complete(context, true);
    }

    private bool Complete(string context, bool isStrong)
    {
        _logger?.LogCheck(context, isStrong);
        return isStrong;
    }
}
