using IFSIncCalcs.Models;

namespace IFSIncCalcs;

/// <summary>
/// Core calculation engine that replicates the NoPwd_IFSIncCalcs Excel/VBA logic.
/// Pipeline: Filter CI → Smooth CI → Interpolate MWD → Tie to MWD → Merge → Position.
/// </summary>
public static class IfsCalculationEngine
{
    private const double DegToRad = Math.PI / 180.0;
    private const double RadToDeg = 180.0 / Math.PI;

    /// <summary>
    /// Executes the full IFS calculation pipeline and returns both intermediate
    /// (Calc sheet) and final (Results sheet) outputs.
    /// </summary>
    public static (CalcOutput Calc, ResultsOutput Results) RunAll(IfsInput input)
    {
        var calc = new CalcOutput();

        // Step 1: Filter CI data — remove spikes exceeding IncDiffLimit
        calc.FilteredCi = FilterInclination(input.CiData, input.IncDiffLimit);

        // Step 2: Smooth filtered CI using sliding-window median
        calc.SmoothedCi = SmoothInclination(
            calc.FilteredCi, input.DepthIncrement, input.MinNMeas, input.StartDepth);

        // Step 3: Interpolate MWD Inc and Az at each smoothed depth via Minimum Curvature
        calc.InterpolatedMwd = InterpolateMwdAtSmoothedDepths(calc.SmoothedCi, input.MwdData);

        // Step 4: Tie smoothed CI inclination to MWD inclination (bias correction)
        if (input.TieMWD && input.MwdData.Count > 1)
        {
            calc.TiedInc = TieToMwd(calc.SmoothedCi, calc.InterpolatedMwd, input.MwdData);
        }

        // Step 5: Merge MWD and smoothed CI into final results, compute 3D positions
        var results = BuildFinalResults(input, calc);

        return (calc, results);
    }

    // =========================================================================
    // Step 1: FILTER CI — Spike Removal
    // =========================================================================

    /// <summary>
    /// Walks through all CI readings sequentially and keeps only those where
    /// the absolute inclination difference from the previous accepted reading
    /// is less than incDiffLimit. The first reading is always accepted.
    /// This removes instrument spikes that produce unrealistic jumps.
    /// </summary>
    /// <param name="ciData">Raw continuous inclination readings (dense, noisy).</param>
    /// <param name="incDiffLimit">Maximum allowed inclination change (degrees) between consecutive accepted readings.</param>
    /// <returns>List of CI readings that passed the spike filter.</returns>
    public static List<FilteredCi> FilterInclination(List<CiReading> ciData, double incDiffLimit)
    {
        if (ciData.Count == 0) return new List<FilteredCi>();

        var filtered = new List<FilteredCi>
        {
            new() { Depth = ciData[0].Depth, Inc = ciData[0].Inc }
        };

        double prevInc = ciData[0].Inc;

        for (int i = 1; i < ciData.Count; i++)
        {
            double incDiff = Math.Abs(ciData[i].Inc - prevInc);
            if (incDiff < incDiffLimit)
            {
                filtered.Add(new FilteredCi { Depth = ciData[i].Depth, Inc = ciData[i].Inc });
                prevInc = ciData[i].Inc;
            }
            // If incDiff >= incDiffLimit, reading is a spike — discard it
        }

        return filtered;
    }

    // =========================================================================
    // Step 2: SMOOTH CI — Sliding-Window Median
    // =========================================================================

    /// <summary>
    /// Starting from startDepth, steps forward by depthIncrement. At each step depth D,
    /// collects all filtered CI readings within [D - depthIncrement/2, D + depthIncrement/2].
    /// If the count of readings >= minNMeas, computes the median inclination for that window.
    /// Otherwise, the depth point is still recorded but with null IncSm and NMeas.
    /// 
    /// The SRow tracking logic from VBA is replicated: the search window start index
    /// advances as depth increases, avoiding redundant scans of earlier data.
    /// </summary>
    /// <param name="filteredCi">Spike-filtered CI data (from Step 1).</param>
    /// <param name="depthIncrement">Width of the sliding depth window.</param>
    /// <param name="minNMeas">Minimum number of readings required per window.</param>
    /// <param name="startDepth">Depth at which smoothed output begins.</param>
    /// <returns>Smoothed CI records, one per depth step.</returns>
    public static List<SmoothedCi> SmoothInclination(
        List<FilteredCi> filteredCi, double depthIncrement, int minNMeas, double startDepth)
    {
        if (filteredCi.Count == 0) return new List<SmoothedCi>();

        double depFirst = filteredCi[0].Depth;
        double depLast = filteredCi[^1].Depth;

        // VBA: DepthSmStart = Int(DepFirst + 0.5 * DepIncr) + 1
        // Then the InputStartDepth form overrides it with user-provided StartDepth
        double depthSmStart = startDepth;

        int nSmMeas = (int)((depLast - depthSmStart) / depthIncrement) + 1;
        var smoothed = new List<SmoothedCi>();

        double depthSm = depthSmStart;

        // SRow tracks the start index for the current window search, advancing forward
        int sRow = 0;
        // Advance sRow to the first filtered CI depth that's within or past the first window's lower bound
        while (sRow < filteredCi.Count && filteredCi[sRow].Depth < depthSm - 0.5 * depthIncrement)
            sRow++;

        for (int i = 0; i < nSmMeas; i++)
        {
            double depthS = depthSm - 0.5 * depthIncrement;
            double depthE = depthSm + 0.5 * depthIncrement;

            // Find the range [sRow, eRow] of filtered CI readings within [depthS, depthE)
            int eRow = sRow;
            while (eRow < filteredCi.Count && filteredCi[eRow].Depth < depthE)
                eRow++;
            eRow--; // eRow is now the last index within the window

            var entry = new SmoothedCi { Depth = depthSm };

            int count = eRow - sRow + 1;
            if (count > 0 && count >= minNMeas)
            {
                // Collect inclination values within the window and compute median
                var incValues = new List<double>();
                for (int j = sRow; j <= eRow; j++)
                    incValues.Add(filteredCi[j].Inc);

                entry.IncSm = ComputeMedian(incValues);
                entry.NMeas = count;
            }

            smoothed.Add(entry);
            depthSm += depthIncrement;
            sRow = eRow + 1; // Advance start index for next window
        }

        return smoothed;
    }

    /// <summary>
    /// Computes the median of a list of doubles by sorting and picking the middle value(s).
    /// For an even count, returns the average of the two middle values.
    /// </summary>
    private static double ComputeMedian(List<double> values)
    {
        values.Sort();
        int n = values.Count;
        if (n % 2 == 1)
            return values[n / 2];
        return (values[n / 2 - 1] + values[n / 2]) / 2.0;
    }

    // =========================================================================
    // Step 3: INTERPOLATE MWD at Smoothed Depths — Minimum Curvature
    // =========================================================================

    /// <summary>
    /// For each smoothed depth, finds the two surrounding MWD stations and uses
    /// Minimum Curvature (spherical linear interpolation of direction cosines)
    /// to produce MWD inclination and azimuth at that exact depth.
    /// This provides azimuth data (which CI sensors cannot measure) at CI depth intervals.
    /// 
    /// If the smoothed depth falls outside the MWD depth range, IncInterp and AzInterp are null.
    /// </summary>
    public static List<InterpolatedMwd> InterpolateMwdAtSmoothedDepths(
        List<SmoothedCi> smoothedCi, List<MwdStation> mwdData)
    {
        var result = new List<InterpolatedMwd>();

        foreach (var sm in smoothedCi)
        {
            var entry = new InterpolatedMwd { Depth = sm.Depth };

            if (sm.IncSm.HasValue) // Only interpolate where smoothed data exists
            {
                var (inc, az) = MinCurvatureInterpolate(sm.Depth, mwdData);
                entry.IncInterp = inc;
                entry.AzInterp = az;
            }

            result.Add(entry);
        }

        return result;
    }

    /// <summary>
    /// Minimum Curvature interpolation of a 3D direction at a given depth between MWD stations.
    /// 
    /// Algorithm:
    /// 1. Find the two MWD stations bracketing the target depth.
    /// 2. Convert each station's Inc/Az to direction cosines (unit vector in 3D).
    /// 3. Compute the total angle (Alpha) between the two direction vectors.
    /// 4. Use spherical linear interpolation (SLERP) to find the interpolated direction.
    /// 5. Convert the interpolated direction cosines back to Inc/Az.
    /// 
    /// Returns (null, null) if the depth is outside the MWD range.
    /// </summary>
    public static (double? Inc, double? Az) MinCurvatureInterpolate(double targetDepth, List<MwdStation> mwdData)
    {
        if (mwdData.Count == 0) return (null, null);
        if (targetDepth < mwdData[0].Depth || targetDepth > mwdData[^1].Depth)
            return (null, null);

        // Exact match with last station
        if (Math.Abs(targetDepth - mwdData[^1].Depth) < 1e-10)
            return (mwdData[^1].Inc, mwdData[^1].Az);

        // Find the bracketing station index (the last station with depth <= targetDepth)
        int stationIdx = FindBracketingStation(targetDepth, mwdData);

        var stationS = mwdData[stationIdx];
        var stationF = mwdData[stationIdx + 1];

        // Convert start and finish station directions to direction cosines
        double[] dcS = CalcDirectionCosines(stationS.Inc, stationS.Az);
        double[] dcF = CalcDirectionCosines(stationF.Inc, stationF.Az);

        // Dot product of the two direction vectors gives cos(Alpha)
        double dotProduct = dcS[0] * dcF[0] + dcS[1] * dcF[1] + dcS[2] * dcF[2];
        dotProduct = Math.Clamp(dotProduct, -1.0, 1.0);
        double alpha = Math.Acos(dotProduct);

        // SLERP weights
        double k1, k2;
        if (Math.Abs(alpha) < 0.001)
        {
            // Near-zero angle: linear interpolation avoids division by ~zero
            k1 = 0.5;
            k2 = 0.5;
        }
        else
        {
            double sinA = Math.Sin(alpha);
            double alphaI = (targetDepth - stationS.Depth) * alpha / (stationF.Depth - stationS.Depth);
            k1 = Math.Sin(alpha - alphaI) / sinA;
            k2 = Math.Sin(alphaI) / sinA;
        }

        // Interpolated direction cosines
        double[] dcI = new double[3];
        for (int i = 0; i < 3; i++)
            dcI[i] = k1 * dcS[i] + k2 * dcF[i];

        // Convert back to Inc/Az
        double incMC = Atan2Safe(dcI[2], Math.Sqrt(dcI[0] * dcI[0] + dcI[1] * dcI[1])) * RadToDeg;
        double azMC = Atan2Safe(dcI[0], dcI[1]) * RadToDeg;
        azMC = AdjustAzimuthRange(azMC);

        return (incMC, azMC);
    }

    /// <summary>
    /// Minimum Curvature interpolation for inclination only (no azimuth).
    /// Used when interpolating smoothed CI inclination at MWD station depths
    /// for the TieToMWD calculation.
    /// 
    /// This uses the smoothed CI data (which has inclination but no azimuth) as the
    /// "survey" stations. The interpolation treats inclination as a 2D direction
    /// (sin(Inc), cos(Inc)) and performs SLERP between bracketing smoothed depths.
    /// 
    /// Skips entries where IncSm is null (insufficient measurements) by searching
    /// forward/backward for the nearest valid values.
    /// </summary>
    public static double? MinCurvatureInterpolateInc(double targetDepth, List<SmoothedCi> smoothedCi)
    {
        // Build arrays of only valid (non-null IncSm) smoothed data
        var validDepths = new List<double>();
        var validIncs = new List<double>();

        foreach (var s in smoothedCi)
        {
            if (s.IncSm.HasValue)
            {
                validDepths.Add(s.Depth);
                validIncs.Add(s.IncSm.Value);
            }
        }

        if (validDepths.Count < 2) return null;
        if (targetDepth < validDepths[0] || targetDepth > validDepths[^1])
            return null;
        if (Math.Abs(targetDepth - validDepths[^1]) < 1e-10)
            return validIncs[^1];

        // Find bracketing index
        int idx = 0;
        for (int i = 0; i < validDepths.Count - 1; i++)
        {
            if (validDepths[i] <= targetDepth && targetDepth < validDepths[i + 1])
            {
                idx = i;
                break;
            }
        }

        double mdS = validDepths[idx];
        double incS = validIncs[idx];
        double mdF = validDepths[idx + 1];
        double incF = validIncs[idx + 1];

        // VBA MinCInterpInc: treats inclination as an angle difference
        double alphaD = incF - incS;
        double alpha = alphaD * DegToRad;

        double k1, k2;
        if (Math.Abs(alpha) < 0.001)
        {
            k1 = 0.5;
            k2 = 0.5;
        }
        else
        {
            double sinA = Math.Sin(alpha);
            double alphaI = (targetDepth - mdS) * alpha / (mdF - mdS);
            k1 = Math.Sin(alpha - alphaI) / sinA;
            k2 = Math.Sin(alphaI) / sinA;
        }

        // Direction cosines (2D: sin/cos of inclination)
        double dcI1 = k1 * Math.Sin(incS * DegToRad) + k2 * Math.Sin(incF * DegToRad);
        double dcI3 = k1 * Math.Cos(incS * DegToRad) + k2 * Math.Cos(incF * DegToRad);

        double incResult = Atan2Safe(dcI3, Math.Sqrt(dcI1 * dcI1)) * RadToDeg;
        return incResult;
    }

    // =========================================================================
    // Step 4: TIE TO MWD — Piecewise-Linear Bias Correction
    // =========================================================================

    /// <summary>
    /// Corrects the smoothed CI inclination to match MWD inclination at every MWD station depth.
    /// 
    /// Algorithm (TieToMWD2 from VBA):
    /// 1. For each MWD station within the smoothed CI depth range, interpolate the
    ///    smoothed CI inclination at that MWD depth.
    /// 2. Compute the offset = IncSm_interpolated - IncMWD at each station.
    /// 3. Build a piecewise-linear function of offsets between successive MWD stations:
    ///    For each segment: m = (offset2 - offset1) / (depth2 - depth1), c = offset - m*depth
    /// 4. For each smoothed depth, evaluate the piecewise-linear offset function and
    ///    subtract it from IncSm to produce IncSmTie.
    /// 
    /// The result forces the CI inclination curve to pass through MWD values at MWD stations
    /// while preserving the CI's finer resolution between stations.
    /// </summary>
    public static List<TiedInc> TieToMwd(
        List<SmoothedCi> smoothedCi, List<InterpolatedMwd> interpolatedMwd, List<MwdStation> mwdData)
    {
        if (smoothedCi.Count == 0 || mwdData.Count < 2)
            return new List<TiedInc>();

        // Find the depth range of smoothed CI data
        double depthSmMin = smoothedCi[0].Depth;
        double depthSmMax = smoothedCi[^1].Depth;

        // Find first and last valid interpolated MWD entries
        double? depthIntMin = null, incIntMin = null;
        double? depthIntMax = null, incIntMax = null;

        for (int i = 0; i < interpolatedMwd.Count; i++)
        {
            if (interpolatedMwd[i].IncInterp.HasValue)
            {
                depthIntMin = interpolatedMwd[i].Depth;
                incIntMin = interpolatedMwd[i].IncInterp.GetValueOrDefault();
                break;
            }
        }
        for (int i = interpolatedMwd.Count - 1; i >= 0; i--)
        {
            if (interpolatedMwd[i].IncInterp.HasValue)
            {
                depthIntMax = interpolatedMwd[i].Depth;
                incIntMax = interpolatedMwd[i].IncInterp.GetValueOrDefault();
                break;
            }
        }

        // Build the list of MWD station depths and inclinations to use for tying.
        // VBA TieToMWD2 logic: pre-range stations write to index 1 but set k=1 (not k+1),
        // so the first in-range station overwrites the pre-range entry.
        // Effectively, only MWD stations within [DepthSmMin, DepthSmMax] end up in the list,
        // plus one boundary entry from post-range stations if needed.
        var depthStat = new List<double>();
        var incStat = new List<double>();

        foreach (var mwd in mwdData)
        {
            if (mwd.Depth >= depthSmMin && mwd.Depth <= depthSmMax)
            {
                // In-range MWD station: add directly
                depthStat.Add(mwd.Depth);
                incStat.Add(mwd.Inc);
            }
            else if (mwd.Depth > depthSmMax)
            {
                // After smoothed range: add one boundary entry at last valid interp point
                if (depthIntMax.HasValue && depthIntMax.Value <= depthSmMax)
                {
                    if (depthStat.Count == 0 || Math.Abs(depthStat[^1] - depthIntMax.Value) > 0.01)
                    {
                        depthStat.Add(depthIntMax.Value);
                        incStat.Add(incIntMax.GetValueOrDefault());
                    }
                }
                break; // Only one boundary entry needed
            }
            // Pre-range stations (mwd.Depth < depthSmMin) are skipped
        }

        if (depthStat.Count < 2)
            return new List<TiedInc>();

        int nVal = depthStat.Count;

        // Build piecewise-linear offset model between successive stations
        var segS = new double[nVal];     // Segment end depths
        var segM = new double[nVal];     // Slope of offset line
        var segC = new double[nVal];     // Intercept of offset line

        double prevDepth = depthStat[0];
        double prevIncSm = MinCurvatureInterpolateInc(depthStat[0], smoothedCi) ?? incStat[0];
        double prevOffset = prevIncSm - incStat[0];

        int segIdx = 0;
        for (int i = 1; i < nVal; i++)
        {
            double curDepth = depthStat[i];
            double curIncSm = MinCurvatureInterpolateInc(curDepth, smoothedCi) ?? incStat[i];
            double curOffset = curIncSm - incStat[i];

            if (curDepth - prevDepth > 0.1)
            {
                segS[segIdx] = curDepth;
                segM[segIdx] = (curOffset - prevOffset) / (curDepth - prevDepth);
                segC[segIdx] = curOffset - segM[segIdx] * curDepth;
                segIdx++;
            }

            prevDepth = curDepth;
            prevOffset = curOffset;
        }

        int nSegs = segIdx;

        // Apply offset correction to each smoothed depth
        var tiedResult = new List<TiedInc>();
        for (int i = 0; i < smoothedCi.Count; i++)
        {
            if (!smoothedCi[i].IncSm.HasValue) continue;

            double depthSm = smoothedCi[i].Depth;
            double incSm = smoothedCi[i].IncSm.GetValueOrDefault();

            // Find the applicable segment for this depth
            double incOff;
            if (depthSm > depthStat[nVal - 1])
            {
                // Beyond last station: use the offset at the last station boundary
                incOff = segM[nSegs - 1] * depthStat[nVal - 1] + segC[nSegs - 1];
            }
            else if (depthSm < depthStat[0])
            {
                // Before first station: use the offset at the first station boundary
                incOff = segM[0] * depthStat[0] + segC[0];
            }
            else
            {
                // Find segment where depthSm falls
                int sIdx = 0;
                for (int j = 1; j < nVal; j++)
                {
                    if (depthSm <= depthStat[j])
                    {
                        sIdx = j - 1;
                        break;
                    }
                }
                if (sIdx >= nSegs) sIdx = nSegs - 1;
                incOff = segM[sIdx] * depthSm + segC[sIdx];
            }

            double incSmTie = incSm - incOff;
            tiedResult.Add(new TiedInc { Depth = depthSm, IncSmTie = incSmTie });
        }

        return tiedResult;
    }

    // =========================================================================
    // Step 5: BUILD FINAL RESULTS — Merge + Position Calculation
    // =========================================================================

    /// <summary>
    /// Builds the final Results output by:
    /// 1. Merging MWD stations and smoothed CI depths in depth order (FinalRes logic).
    /// 2. Computing cumulative 3D positions (N, E, TVD) via Minimum Curvature (CalcPosition logic).
    /// 3. Computing parallel MWD-only reference positions for comparison.
    /// 
    /// The merge interleaves MWD rows (which always appear at their station depth)
    /// with CI rows. At MWD depths, Inc/Az come from raw MWD data.
    /// At CI depths, Inc comes from IncSmTie (if TieMWD) or IncSm, and Az from MWD interpolation.
    /// </summary>
    public static ResultsOutput BuildFinalResults(IfsInput input, CalcOutput calc)
    {
        var results = new ResultsOutput { TieMWD = input.TieMWD };

        // Build lookup for smoothed data by index
        var smoothed = calc.SmoothedCi;
        var interp = calc.InterpolatedMwd;
        var tied = calc.TiedInc;
        var tiedLookup = new Dictionary<double, double>();
        foreach (var t in tied)
            tiedLookup[t.Depth] = t.IncSmTie;

        // Merge MWD stations (i) and smoothed CI (j) in depth order
        int i = 0, j = 0;
        var mwd = input.MwdData;

        while (i < mwd.Count || j < smoothed.Count)
        {
            bool useMwd;
            if (i >= mwd.Count)
                useMwd = false;
            else if (j >= smoothed.Count)
                useMwd = true;
            else
                useMwd = mwd[i].Depth <= smoothed[j].Depth;

            if (useMwd)
            {
                // MWD station row
                var row = new FinalSurveyRow
                {
                    Depth = mwd[i].Depth,
                    IncFinal = mwd[i].Inc,
                    AzFinal = mwd[i].Az,
                    IsMwdStation = true
                };
                results.FinalSurvey.Add(row);

                // MWD reference row
                results.MwdReferenceSurvey.Add(new MwdReferenceSurveyRow
                {
                    Depth = mwd[i].Depth,
                    Inc = mwd[i].Inc,
                    Az = mwd[i].Az
                });

                i++;
            }
            else
            {
                // CI smoothed row — only include if it has valid inclination data
                double? incVal = null;
                if (input.TieMWD && tiedLookup.TryGetValue(smoothed[j].Depth, out double tiedVal))
                    incVal = tiedVal;
                else if (smoothed[j].IncSm.HasValue)
                    incVal = smoothed[j].IncSm.GetValueOrDefault();

                if (incVal.HasValue)
                {
                    double? azVal = (j < interp.Count) ? interp[j].AzInterp : null;
                    double? incInterp = (j < interp.Count) ? interp[j].IncInterp : null;
                    double? azInterp = (j < interp.Count) ? interp[j].AzInterp : null;

                    var row = new FinalSurveyRow
                    {
                        Depth = smoothed[j].Depth,
                        IncFinal = incVal.GetValueOrDefault(),
                        AzFinal = azVal,
                        IsMwdStation = false
                    };
                    results.FinalSurvey.Add(row);

                    // For CI rows within MWD range, add MWD reference using interpolated values
                    if (incInterp.HasValue && azInterp.HasValue)
                    {
                        results.MwdReferenceSurvey.Add(new MwdReferenceSurveyRow
                        {
                            Depth = smoothed[j].Depth,
                            Inc = incInterp.Value,
                            Az = azInterp.Value
                        });
                    }
                }

                j++;
            }
        }

        // Sort both by depth (should already be sorted, but ensure correctness)
        results.FinalSurvey.Sort((a, b) => a.Depth.CompareTo(b.Depth));
        results.MwdReferenceSurvey.Sort((a, b) => a.Depth.CompareTo(b.Depth));

        // Compute positions for final survey
        ComputePositions(results.FinalSurvey, input.MwdData);

        // Compute positions for MWD reference survey
        ComputeMwdReferencePositions(results.MwdReferenceSurvey, input.MwdData);

        return results;
    }

    /// <summary>
    /// Computes cumulative N, E, TVD positions along the final merged survey
    /// using the Minimum Curvature method.
    /// 
    /// Position calculation starts at the first MWD station depth and ends at the last.
    /// The first station is set to N=0, E=0, TVD=0 (reference zero).
    /// For each subsequent row within the MWD range, the incremental position change
    /// is computed from the direction and depth change between consecutive rows.
    /// 
    /// Rows beyond the MWD range (where azimuth is unavailable) cannot have positions computed.
    /// </summary>
    private static void ComputePositions(List<FinalSurveyRow> survey, List<MwdStation> mwdData)
    {
        if (survey.Count == 0 || mwdData.Count == 0) return;

        double initDepth = mwdData[0].Depth;
        double finalDepth = mwdData[^1].Depth;

        bool started = false;
        double north = 0, east = 0, vert = 0;
        double prevDepth = 0, prevInc = 0, prevAz = 0;

        for (int i = 0; i < survey.Count; i++)
        {
            var row = survey[i];
            if (!row.AzFinal.HasValue) continue;

            if (Math.Abs(row.Depth - initDepth) < 1e-10)
            {
                // Starting point: set reference zero
                started = true;
                north = 0; east = 0; vert = 0;
                row.North = 0; row.East = 0; row.TVD = 0;
                prevDepth = row.Depth;
                prevInc = row.IncFinal;
                prevAz = row.AzFinal.Value;
            }
            else if (started && row.Depth <= finalDepth)
            {
                // Compute incremental position using Minimum Curvature
                var (dN, dE, dV) = ComputeMinCurvaturePosition(
                    prevDepth, prevInc, prevAz,
                    row.Depth, row.IncFinal, row.AzFinal.Value);

                north += dN;
                east += dE;
                vert += dV;

                row.North = north;
                row.East = east;
                row.TVD = vert;

                prevDepth = row.Depth;
                prevInc = row.IncFinal;
                prevAz = row.AzFinal.Value;
            }
        }
    }

    /// <summary>
    /// Computes cumulative N, E, TVD for the MWD-only reference survey.
    /// Same Minimum Curvature method but uses only interpolated MWD data.
    /// </summary>
    private static void ComputeMwdReferencePositions(List<MwdReferenceSurveyRow> survey, List<MwdStation> mwdData)
    {
        if (survey.Count == 0 || mwdData.Count == 0) return;

        double initDepth = mwdData[0].Depth;
        double finalDepth = mwdData[^1].Depth;

        bool started = false;
        double north = 0, east = 0, vert = 0;
        double prevDepth = 0, prevInc = 0, prevAz = 0;

        for (int i = 0; i < survey.Count; i++)
        {
            var row = survey[i];

            if (Math.Abs(row.Depth - initDepth) < 1e-10)
            {
                started = true;
                north = 0; east = 0; vert = 0;
                row.North = 0; row.East = 0; row.TVD = 0;
                prevDepth = row.Depth;
                prevInc = row.Inc;
                prevAz = row.Az;
            }
            else if (started && row.Depth <= finalDepth)
            {
                var (dN, dE, dV) = ComputeMinCurvaturePosition(
                    prevDepth, prevInc, prevAz,
                    row.Depth, row.Inc, row.Az);

                north += dN;
                east += dE;
                vert += dV;

                row.North = north;
                row.East = east;
                row.TVD = vert;

                prevDepth = row.Depth;
                prevInc = row.Inc;
                prevAz = row.Az;
            }
        }
    }

    // =========================================================================
    // MINIMUM CURVATURE POSITION CALCULATION (delSPos from VBA)
    // =========================================================================

    /// <summary>
    /// Computes the incremental position change (dN, dE, dV) between two survey stations
    /// using the Minimum Curvature method.
    /// 
    /// The Minimum Curvature method:
    /// 1. Computes the dogleg angle (DL) between two stations from their Inc/Az.
    /// 2. Calculates the ratio factor F = tan(DL/2) / DL (approaches 0.5 as DL→0).
    /// 3. Computes incremental N, E, TVD components:
    ///    dN = ΔDepth × F × (sin(Inc2)cos(Az2) + sin(Inc1)cos(Az1))
    ///    dE = ΔDepth × F × (sin(Inc2)sin(Az2) + sin(Inc1)sin(Az1))
    ///    dV = ΔDepth × F × (cos(Inc2) + cos(Inc1))
    /// </summary>
    public static (double dN, double dE, double dV) ComputeMinCurvaturePosition(
        double s1, double inc1, double az1,
        double s2, double inc2, double az2)
    {
        double dInc = (inc2 - inc1) * DegToRad;
        double dAz = (az2 - az1) * DegToRad;

        // Dogleg angle from the inclination and azimuth change
        double cosDL = Math.Cos(dInc) - Math.Sin(inc2 * DegToRad) * Math.Sin(inc1 * DegToRad) * (1.0 - Math.Cos(dAz));
        cosDL = Math.Clamp(cosDL, -1.0, 1.0);
        double DL = Math.Acos(cosDL);

        // Ratio factor: approaches 0.5 for small dogleg angles
        double F = DL > 0.001 ? Math.Tan(0.5 * DL) / DL : 0.5;

        double ds = s2 - s1;
        double sinInc1 = Math.Sin(inc1 * DegToRad);
        double sinInc2 = Math.Sin(inc2 * DegToRad);
        double cosInc1 = Math.Cos(inc1 * DegToRad);
        double cosInc2 = Math.Cos(inc2 * DegToRad);
        double cosAz1 = Math.Cos(az1 * DegToRad);
        double cosAz2 = Math.Cos(az2 * DegToRad);
        double sinAz1 = Math.Sin(az1 * DegToRad);
        double sinAz2 = Math.Sin(az2 * DegToRad);

        double dN = ds * F * (sinInc2 * cosAz2 + sinInc1 * cosAz1);
        double dE = ds * F * (sinInc2 * sinAz2 + sinInc1 * sinAz1);
        double dV = ds * F * (cosInc2 + cosInc1);

        return (dN, dE, dV);
    }

    // =========================================================================
    // HELPER FUNCTIONS
    // =========================================================================

    /// <summary>
    /// Converts inclination and azimuth (degrees) into a 3D direction cosines array:
    ///   [0] = sin(Inc)*cos(Az)   (North component)
    ///   [1] = sin(Inc)*sin(Az)   (East component)
    ///   [2] = cos(Inc)           (Vertical component)
    /// </summary>
    private static double[] CalcDirectionCosines(double incDeg, double azDeg)
    {
        double incRad = incDeg * DegToRad;
        double azRad = azDeg * DegToRad;
        return new[]
        {
            Math.Sin(incRad) * Math.Cos(azRad),
            Math.Sin(incRad) * Math.Sin(azRad),
            Math.Cos(incRad)
        };
    }

    /// <summary>
    /// Safe atan2 that handles the case where denominator is zero.
    /// VBA atanc(den, num): returns atan2(num, den) with special handling.
    /// Note: VBA's atanc has den as first arg, num as second — this matches that convention.
    /// </summary>
    private static double Atan2Safe(double den, double num)
    {
        if (den == 0.0)
        {
            if (num > 0) return 0.5 * Math.PI;
            if (num < 0) return -0.5 * Math.PI;
            return 0.0;
        }
        return Math.Atan2(num, den);
    }

    /// <summary>
    /// Adjusts an azimuth angle to be within [0, 360) degrees.
    /// </summary>
    private static double AdjustAzimuthRange(double angle)
    {
        if (angle < 0.0) return angle + 360.0;
        if (angle >= 360.0) return angle - 360.0;
        return angle;
    }

    /// <summary>
    /// Binary-search style: finds the index of the last MWD station whose depth
    /// is less than or equal to the target depth. Uses linear scan for simplicity
    /// (MWD datasets are typically small, ~30-50 stations).
    /// </summary>
    private static int FindBracketingStation(double targetDepth, List<MwdStation> stations)
    {
        for (int i = 0; i < stations.Count - 1; i++)
        {
            if (stations[i].Depth <= targetDepth && targetDepth < stations[i + 1].Depth)
                return i;
        }
        return stations.Count - 2; // Fallback to second-to-last
    }
}
