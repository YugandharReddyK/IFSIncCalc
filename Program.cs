using System.Text.Json;
using System.Text.Json.Serialization;
using IFSIncCalcs.Models;

namespace IFSIncCalcs;

/// <summary>
/// Main entry point for the IFS Inclination Calculations Console Application.
/// 
/// Pipeline:
///   1. Read input JSON file containing parameters, MWD survey data, and CI data.
///   2. Execute the full IFS calculation pipeline (filter, smooth, interpolate, tie, merge).
///   3. Write intermediate calculations to calc_output.json.
///   4. Write final results to results_output.json.
/// </summary>
public class Program
{
    private static readonly JsonSerializerOptions ReadOptions = new()
    {
        PropertyNameCaseInsensitive = true,
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true
    };

    private static readonly JsonSerializerOptions WriteOptions = new()
    {
        WriteIndented = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    public static int Main(string[] args)
    {
        // Determine input file path from command-line argument or default
        string inputFileName = args.Length > 0 ? args[0] : "sample_input.json";

        // Ensure .json extension
        if (!inputFileName.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
            inputFileName += ".json";

        string inputPath = Path.Combine("Input", inputFileName);

        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file not found: {inputPath}");
            Console.Error.WriteLine("Usage: IFSIncCalcs [input.json]");
            Console.Error.WriteLine("  If no argument is given, 'sample_input.json' is used.");
            return 1;
        }

        Console.WriteLine($"Reading input from: {inputPath}");

        // Step 1: Read and deserialize the input JSON
        IfsInput input;
        try
        {
            string json = File.ReadAllText(inputPath);
            input = JsonSerializer.Deserialize<IfsInput>(json, ReadOptions)
                    ?? throw new InvalidOperationException("Deserialized input is null.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error reading input file: {ex.Message}");
            return 1;
        }

        // Validate required input data
        if (input.MwdData.Count < 2)
        {
            Console.Error.WriteLine("Error: At least 2 MWD stations are required.");
            return 1;
        }
        if (input.CiData.Count == 0)
        {
            Console.Error.WriteLine("Error: CI data is empty.");
            return 1;
        }

        Console.WriteLine($"  Parameters: IncDiffLimit={input.IncDiffLimit}, DepthIncrement={input.DepthIncrement}, " +
                          $"MinNMeas={input.MinNMeas}, StartDepth={input.StartDepth}, TieMWD={input.TieMWD}");
        Console.WriteLine($"  MWD stations: {input.MwdData.Count}");
        Console.WriteLine($"  CI readings:  {input.CiData.Count}");

        // Step 2: Run the full IFS calculation pipeline
        Console.WriteLine("\nRunning calculations...");
        var (calc, results) = IfsCalculationEngine.RunAll(input);

        Console.WriteLine($"  Filtered CI readings: {calc.FilteredCi.Count}");
        Console.WriteLine($"  Smoothed CI points:   {calc.SmoothedCi.Count} ({calc.SmoothedCi.Count(s => s.IncSm.HasValue)} with valid data)");
        Console.WriteLine($"  Interpolated MWD:     {calc.InterpolatedMwd.Count(m => m.IncInterp.HasValue)} valid");
        Console.WriteLine($"  Tied CI points:       {calc.TiedInc.Count}");
        Console.WriteLine($"  Final survey rows:    {results.FinalSurvey.Count}");
        Console.WriteLine($"  MWD reference rows:   {results.MwdReferenceSurvey.Count}");

        // Step 3: Determine output directory and base name from input file
        string inputStem = Path.GetFileNameWithoutExtension(inputPath); // e.g. "input_ifs2"

        // Step 4: Write intermediate calculation output
        string calcOutputPath = Path.Combine("Calc-Input", $"calc_{inputStem}.json");
        try
        {
            string calcJson = JsonSerializer.Serialize(calc, WriteOptions);
            File.WriteAllText(calcOutputPath, calcJson);
            Console.WriteLine($"\nCalc output written to: {calcOutputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error writing calc output: {ex.Message}");
            return 1;
        }

        // Step 5: Write final results output
        string resultsOutputPath = Path.Combine("Results", $"results_{inputStem}.json");
        try
        {
            string resultsJson = JsonSerializer.Serialize(results, WriteOptions);
            File.WriteAllText(resultsOutputPath, resultsJson);
            Console.WriteLine($"Results output written to: {resultsOutputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error writing results output: {ex.Message}");
            return 1;
        }

        Console.WriteLine("\nDone.");
        return 0;
    }
}
