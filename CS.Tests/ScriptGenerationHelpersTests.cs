using System.Data;
using ScriptHelp.Scripts;

namespace ScriptHelp.Tests;

[TestClass]
public sealed class ScriptGenerationHelpersTests
{
    [TestMethod]
    public void UserMessage_IsConciseAndOmitsExceptionDetails()
    {
        Assert.AreEqual(
            "The command could not be completed. Detailed information was recorded in the log file. If the problem persists, contact your system administrator.",
            ErrorHandler.BuildUserMessage());
    }

    [TestMethod]
    public void EscapeSqlString_DoublesSingleQuotes()
    {
        Assert.AreEqual("O''Reilly", ScriptGenerationHelpers.EscapeSqlString("O'Reilly"));
    }

    [TestMethod]
    public void EscapeSqlString_NullReturnsEmptyString()
    {
        Assert.AreEqual(string.Empty, ScriptGenerationHelpers.EscapeSqlString(null));
    }

    [TestMethod]
    public void EscapeXmlText_EncodesSpecialCharacters()
    {
        Assert.AreEqual(
            "&lt;tag attr=&quot;O&apos;Reilly &amp; Sons&quot;&gt;&lt;/tag&gt;",
            ScriptGenerationHelpers.EscapeXmlText("<tag attr=\"O'Reilly & Sons\"></tag>"));
    }

    [TestMethod]
    public void TryGetColumnValues_ReturnsValuesForExistingColumn()
    {
        DataTable table = new DataTable();
        table.Columns.Add("Name", typeof(string));
        table.Rows.Add("alpha");
        table.Rows.Add("beta");

        bool found = ScriptGenerationHelpers.TryGetColumnValues(table, "Name", out string[] values);

        Assert.IsTrue(found);
        CollectionAssert.AreEqual(new[] { "alpha", "beta" }, values);
    }

    [TestMethod]
    public void Serialize_ProducesJsonForMatchingTableSchema()
    {
        DataTable table = new DataTable("TableAlias");
        table.Columns.Add("TableName", typeof(string));
        table.Rows.Add("Orders");

        string json = JsonTableData.Serialize<TableAliasRow>(table);

        Assert.AreEqual("[{\"TableName\":\"Orders\"}]", json);
    }

    [TestMethod]
    public void Serialize_RejectsMismatchedTableSchema()
    {
        DataTable table = new DataTable("TableAlias");
        table.Columns.Add("WrongColumn", typeof(string));

        Assert.ThrowsExactly<InvalidDataException>(() => JsonTableData.Serialize<TableAliasRow>(table));
    }
}
