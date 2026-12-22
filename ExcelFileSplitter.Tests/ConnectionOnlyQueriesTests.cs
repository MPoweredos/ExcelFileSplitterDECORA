using ExcelFileSplitter.Interop;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class ConnectionOnlyQueriesTests
{
    private static readonly ConnectionFacts ConnectionOnly = new(
        IsMashupQuery: true, InModel: false, OutputRanges: 0, FeedsPivotCache: false, RefreshesWithRefreshAll: true);

    [Fact]
    public void Zapytanie_tylko_z_polaczeniem_jest_pomijane()
    {
        Assert.True(ConnectionOnlyQueries.ShouldSkip(ConnectionOnly));
    }

    [Fact]
    public void Zapytanie_ladowane_do_modelu_zostaje()
    {
        Assert.False(ConnectionOnlyQueries.ShouldSkip(ConnectionOnly with { InModel = true }));
    }

    [Fact]
    public void Zapytanie_ladowane_do_arkusza_zostaje()
    {
        Assert.False(ConnectionOnlyQueries.ShouldSkip(ConnectionOnly with { OutputRanges = 1 }));
    }

    [Fact]
    public void Gdy_nie_wiadomo_czy_laduje_do_arkusza_zostaje()
    {
        Assert.False(ConnectionOnlyQueries.ShouldSkip(ConnectionOnly with { OutputRanges = null }));
    }

    [Fact]
    public void Zapytanie_zasilajace_tabele_przestawna_zostaje()
    {
        Assert.False(ConnectionOnlyQueries.ShouldSkip(ConnectionOnly with { FeedsPivotCache = true }));
    }

    [Fact]
    public void Polaczenie_spoza_Power_Query_zostaje()
    {
        Assert.False(ConnectionOnlyQueries.ShouldSkip(ConnectionOnly with { IsMashupQuery = false }));
    }

    [Fact]
    public void Zapytanie_juz_wylaczone_nie_jest_zglaszane()
    {
        Assert.False(ConnectionOnlyQueries.ShouldSkip(ConnectionOnly with { RefreshesWithRefreshAll = false }));
    }
}
