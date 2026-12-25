namespace WordTemplatePopulator;

/// <summary>What <see cref="TemplatePopulator.Populate"/> did. Strings are raw text from the JSON or the template.</summary>
/// <param name="ValueCount">Number of values read from the JSON (after flattening).</param>
/// <param name="ReplacedControls">Number of plain-text content controls filled outside repeating sections.</param>
/// <param name="RepeatedItems">Number of repeating-section items created.</param>
/// <param name="UnmatchedFields">Content control Tags/Titles that had no JSON value (left unchanged).</param>
/// <param name="UnusedValues">JSON keys that no content control used.</param>
/// <param name="Warnings">Other problems found in the template.</param>
public sealed record PopulateResult(
    int ValueCount,
    int ReplacedControls,
    int RepeatedItems,
    IReadOnlyList<string> UnmatchedFields,
    IReadOnlyList<string> UnusedValues,
    IReadOnlyList<string> Warnings);
