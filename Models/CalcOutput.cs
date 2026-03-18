namespace IFSIncCalcs.Models;

/// <summary>
/// Intermediate calculation outputs — corresponds to the "Calc" sheet in Excel.
/// Contains filtered CI, smoothed CI, MWD-interpolated values, and MWD-tied inclinations.
/// </summary>
public class CalcOutput
{
    /// <summary>
    /// Group 1: Filtered CI data — CI readings that passed the spike filter.
    /// </summary>
    public List<FilteredCi> FilteredCi { get; set; } = new();

    /// <summary>
    /// Group 2: Smoothed CI data — median inclination per depth window,
    /// along with the number of measurements in each window.
    /// </summary>
    public List<SmoothedCi> SmoothedCi { get; set; } = new();

    /// <summary>
    /// Group 3: MWD data interpolated at each smoothed depth using
    /// Minimum Curvature spherical interpolation.
    /// </summary>
    public List<InterpolatedMwd> InterpolatedMwd { get; set; } = new();

    /// <summary>
    /// Group 4: Smoothed CI inclination tied (bias-corrected) to MWD inclination.
    /// Only populated when TieMWD is true and sufficient MWD data exists.
    /// </summary>
    public List<TiedInc> TiedInc { get; set; } = new();
}

/// <summary>
/// A single filtered CI reading that passed the IncDiffLimit spike filter.
/// </summary>
public class FilteredCi
{
    public double Depth { get; set; }
    public double Inc { get; set; }
}

/// <summary>
/// A single smoothed CI output at one depth window step.
/// </summary>
public class SmoothedCi
{
    public double Depth { get; set; }

    /// <summary>Median inclination of all filtered CI readings within the window. Null if not enough measurements.</summary>
    public double? IncSm { get; set; }

    /// <summary>Number of filtered CI readings within the window.</summary>
    public int? NMeas { get; set; }
}

/// <summary>
/// MWD inclination and azimuth interpolated at a smoothed depth via Minimum Curvature.
/// </summary>
public class InterpolatedMwd
{
    public double Depth { get; set; }
    public double? IncInterp { get; set; }
    public double? AzInterp { get; set; }
}

/// <summary>
/// Smoothed CI inclination after MWD bias correction at a given depth.
/// </summary>
public class TiedInc
{
    public double Depth { get; set; }
    public double IncSmTie { get; set; }
}
