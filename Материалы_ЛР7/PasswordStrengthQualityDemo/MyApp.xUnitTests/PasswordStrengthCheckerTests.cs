using Moq;
using MyApp6;
using Xunit;

namespace MyApp.xUnitTests;

public sealed class PasswordStrengthCheckerTests
{
    [Fact]
    public void IsStrong_ValidPassword_ReturnsTrue()
    {
        var sut = new PasswordStrengthChecker();

        bool result = sut.IsStrong("StrongPass1");

        Assert.True(result);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("Ab1!")]
    [InlineData("NoDigitPass!")]
    [InlineData("nouppercase1!")]
    [InlineData("NOLOWERCASE1!")]
    public void IsStrong_WeakOrInvalidPassword_ReturnsFalse(string? password)
    {
        var sut = new PasswordStrengthChecker();

        bool result = sut.IsStrong(password);

        Assert.False(result);
    }

    [Fact]
    public void IsStrong_CallsLoggerOnceWithExpectedResult()
    {
        var loggerMock = new Mock<IPasswordAuditLogger>();
        var sut = new PasswordStrengthChecker(loggerMock.Object);

        bool result = sut.IsStrong("GoodPass9", "registration");

        Assert.True(result);
        loggerMock.Verify(x => x.LogCheck("registration", true), Times.Once);
    }
}
