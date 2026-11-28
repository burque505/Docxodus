using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// <see cref="MetricsGetter.TextWidthProvider"/>: a host's own measurement comes before the
/// built-in one, and a provider that cannot measure (0, or an exception) leaves it to the
/// built-in one. The provider answers only for a made-up font, so tests running alongside
/// measure as before.
/// </summary>
public class TextWidthProviderTests
{
    private const string Font = "Docxodus Provider Test Face";

    [Fact]
    public void Provider_MeasuresItsFont_AndDefersOtherwise()
    {
        var before = MetricsGetter.TextWidthProvider;
        MetricsGetter.TextWidthProvider = (font, bold, italic, sz, text) => font switch
        {
            Font => text.Length * 7 + (bold ? 1 : 0),
            Font + " Throws" => throw new System.InvalidOperationException("no device context"),
            _ => before?.Invoke(font, bold, italic, sz, text) ?? 0,
        };
        try
        {
            Assert.Equal(35, MetricsGetter.GetTextWidth(Font, false, false, 24, "Hello"));
            Assert.Equal(36, MetricsGetter.GetTextWidth(Font, true, false, 24, "Hello"));
            // An exception or 0 falls back to the built-in measurement, which is never 0 for text.
            Assert.True(MetricsGetter.GetTextWidth(Font + " Throws", false, false, 24, "Hello") > 0);
        }
        finally
        {
            MetricsGetter.TextWidthProvider = before;
        }
    }
}
