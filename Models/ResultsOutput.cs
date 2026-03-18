namespace IFSIncCalcs.Models;

/// <summary>
/// Final output — corresponds to the "Results" sheet in Excel.
/// Contains the merged survey (IFS + MWD) with 3D positions,
/// plus a parallel MWD-only reference for comparison.
/// </summary>
public class ResultsOutput
{
    /// <summary>
    /// Whether the IFS inclination was tied to MWD inclination.
    /// </summary>
    public bool TieMWD { get; set; }

    /// <summary>
    /// Merged final survey rows combining MWD stations and smoothed CI depths.
    /// </summary>
    public List<FinalSurveyRow> FinalSurvey { get; set; } = new();

    /// <summary>
    /// MWD-only reference survey rows for comparison against the IFS-derived positions.
    /// </summary>
    public List<MwdReferenceSurveyRow> MwdReferenceSurvey { get; set; } = new();
}

/// <summary>
/// A single row in the final merged survey (Results cols A-F).
/// </summary>
public class FinalSurveyRow
{
    /// <summary>Measured depth along the wellbore (ft/m).</summary>
    public double Depth { get; set; }

    /// <summary>Final inclination (degrees). From MWD at station depths, from smoothed/tied CI at CI depths.</summary>
    public double IncFinal { get; set; }

    /// <summary>Final azimuth (degrees). From MWD interpolation. Null beyond last MWD station.</summary>
    public double? AzFinal { get; set; }

    /// <summary>Cumulative northing displacement from survey start (ft/m). Null if position cannot be computed.</summary>
    public double? North { get; set; }

    /// <summary>Cumulative easting displacement from survey start (ft/m). Null if position cannot be computed.</summary>
    public double? East { get; set; }

    /// <summary>Cumulative true vertical depth from survey start (ft/m). Null if position cannot be computed.</summary>
    public double? TVD { get; set; }

    /// <summary>Whether this row came from a raw MWD station (true) or from CI smoothed data (false).</summary>
    public bool IsMwdStation { get; set; }
}

/// <summary>
/// A single row in the MWD reference survey (Results cols H-M).
/// </summary>
public class MwdReferenceSurveyRow
{
    public double Depth { get; set; }
    public double Inc { get; set; }
    public double Az { get; set; }
    public double? North { get; set; }
    public double? East { get; set; }
    public double? TVD { get; set; }
}
