namespace EasyWorkbook.Tests;

public class ApplicationTests
{
    [Fact]
    public void Can_be_created_without_excel() => Assert.NotNull(new Application());
}
