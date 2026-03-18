namespace IFSIncCalcs.Models;

/// <summary>
/// Top-level input model deserialized from the input JSON file.
/// Contains all parameters and survey data needed for IFS calculations.
/// </summary>
public class IfsInput
{
    /// <summary>
    /// Maximum allowed inclination jump (degrees) between consecutive CI readings.
    /// Any CI reading that differs from the previous accepted reading by more than
    /// this value is discarded as a spike.
    /// Example: 5.0
    /// </summary>
    public double IncDiffLimit { get; set; }

    /// <summary>
    /// Depth window size (feet or meters) used for the sliding-window median smoothing.
    /// At each output depth step, CI readings within ±(DepthIncrement/2) are collected.
    /// Example: 30.0
    /// </summary>
    public double DepthIncrement { get; set; }

    /// <summary>
    /// Minimum number of CI readings required within a depth window to produce
    /// a smoothed output value. Windows with fewer readings are skipped.
    /// Example: 3
    /// </summary>
    public int MinNMeas { get; set; }

    /// <summary>
    /// Depth at which smoothed CI output begins. Allows skipping shallow depths
    /// where CI data may be absent or unreliable.
    /// Example: 4150.0
    /// </summary>
    public double StartDepth { get; set; }

    /// <summary>
    /// Whether to tie the IFS (smoothed CI) inclination to MWD inclination.
    /// When true, a piecewise-linear bias correction is applied so that the
    /// smoothed CI inclination matches MWD at every MWD station depth.
    /// </summary>
    public bool TieMWD { get; set; }

    /// <summary>
    /// Sparse MWD survey stations. Each entry has Depth, Inc (inclination), and Az (azimuth).
    /// Typically one reading every 90-100 ft. High quality, calibrated reference data.
    /// </summary>
    public List<MwdStation> MwdData { get; set; } = new();

    /// <summary>
    /// Dense continuous inclination (CI) readings. Each entry has Depth and Inc.
    /// Very dense (sub-foot intervals), inclination only — no azimuth.
    /// Noisy data that requires filtering and smoothing.
    /// </summary>
    public List<CiReading> CiData { get; set; } = new();
}

/// <summary>
/// A single MWD (Measurement While Drilling) survey station.
/// </summary>
public class MwdStation
{
    public double Depth { get; set; }
    public double Inc { get; set; }
    public double Az { get; set; }
}

/// <summary>
/// A single Continuous Inclination (CI) reading.
/// </summary>
public class CiReading
{
    public double Depth { get; set; }
    public double Inc { get; set; }
}
