using Moq;
using MyApp6;
using NUnit.Framework;

namespace MyApp.NUnitTests;

[TestFixture]
public sealed class PasswordStrengthCheckerTests
{
    [Test]
    public void IsStrong_ValidPassword_ReturnsTrue()
    {
        var sut = new PasswordStrengthChecker();

        bool result = sut.IsStrong("StrongPass1");

        Assert.That(result, Is.True);
    }

    [TestCase(null)]
    [TestCase("")]
    [TestCase("Ab1!")]
    [TestCase("NoDigitPass!")]
    [TestCase("nouppercase1!")]
    [TestCase("NOLOWERCASE1!")]
    public void IsStrong_WeakOrInvalidPassword_ReturnsFalse(string? password)
    {
        var sut = new PasswordStrengthChecker();

        bool result = sut.IsStrong(password);

        Assert.That(result, Is.False);
    }

    [Test]
    public void IsStrong_CallsLoggerOnceWithExpectedResult()
    {
        var loggerMock = new Mock<IPasswordAuditLogger>();
        var sut = new PasswordStrengthChecker(loggerMock.Object);

        bool result = sut.IsStrong("Weak1", "login");

        Assert.That(result, Is.False);
        loggerMock.Verify(x => x.LogCheck("login", false), Times.Once);
    }
}
