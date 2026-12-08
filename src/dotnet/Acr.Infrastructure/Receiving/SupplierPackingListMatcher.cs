using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Acr.Core.Models;
using Acr.Infrastructure.Excel;

namespace Acr.Infrastructure.Receiving;

/// <summary>Selectable closure material candidate shown in packing list review.</summary>
/// <param name="MaterialCode">Normalized or raw SAP material code in the closure template.</param>
/// <param name="DisplayLabel">Human-readable label shown in the selector.</param>
public sealed record MaterialCandidateOption(string MaterialCode, string DisplayLabel)
{
    /// <inheritdoc />
    public override string ToString() => DisplayLabel;
}

/// <summary>Matched/grouped packing list row ready for operator review.</summary>
public sealed record MatchedSupplierPackingListGroup
{
    /// <summary>Raw supplier material or style code.</summary>
    public required string SupplierCode { get; init; }

    /// <summary>Color or shade extracted from the packing list, if present.</summary>
    public required string Color { get; init; }

    /// <summary>Product description extracted from the packing list.</summary>
    public required string Description { get; init; }

    /// <summary>Classification label describing how the row matched (or why it is ambiguous).</summary>
    public required string MatchType { get; init; }

    /// <summary>Contributing sheet/file row locations.</summary>
    public required string SourceLocation { get; init; }

    /// <summary>Matched closure SAP material code(s), comma-separated when multi-material, or empty when unresolved.</summary>
    public required string TargetMaterialCode { get; init; }

    /// <summary>Suggested SAP material candidate(s) when <see cref="TargetMaterialCode"/> is empty.</summary>
    public required string SuggestedMaterialCode { get; init; }

    /// <summary>Aggregated declared units from contributing packing list rows.</summary>
    public int? Units { get; init; }

    /// <summary>Aggregated declared cartons from contributing packing list rows.</summary>
    public int? Cartons { get; init; }

    /// <summary>Minimum OCR/parser confidence percentage (0–100) across contributing rows.</summary>
    public int ConfidencePercent { get; init; }

    /// <summary>Whether units should be pre-checked for import on review open.</summary>
    public bool AutoAcceptUnits { get; init; }

    /// <summary>Whether cartons should be pre-checked for import on review open.</summary>
    public bool AutoAcceptCartons { get; init; }

    /// <summary>Individual packing list rows aggregated into this group.</summary>
    public required IReadOnlyList<SupplierPackingListRow> SourceRows { get; init; }

    /// <summary>Candidate SAP codes sharing the supplier reference, ordered by relevance.</summary>
    public required IReadOnlyList<string> VendorCandidateCodes { get; init; }
}

/// <summary>
/// Groups supplier packing list lines by material + color/variant and resolves 1:1 or 1:N matches
/// against closure <see cref="DeclaredItem"/> records, including shared <c>MAT. PROVEEDOR</c> references.
/// </summary>
public static class SupplierPackingListMatcher
{
    private sealed record RowDraft(
        string SupplierCode,
        string NormalizedSupplierCode,
        string Color,
        string Description,
        string SourceLocation,
        int? Units,
        int? Cartons,
        int ConfidencePercent,
        bool CanAutoAcceptUnits,
        bool CanAutoAcceptCartons,
        IReadOnlyList<SupplierPackingListRow> SourceRows);

    private static readonly (string Family, string[] Keywords)[] ColorFamilyDefinitions =
    [
        ("NAVY", ["AZUL NAVY", "NAVY BLAZER", "DARK NAVY", "MARINO", "NAVY"]),
        ("LIGHT_BLUE", ["LT BLUE", "LIGHT BLUE", "SKY BLUE", "ICE BLUE", "CELESTE", "OMPHALDOES", "OMPHALODES"]),
        ("BLUE", ["INFINITY", "INFINTIY", "ROYAL", "COBALT", "AZUL", "BLUE"]),
        ("BLACK", ["JET BLACK", "NEGRO", "NEGR", "BLACK", "BLK"]),
        ("WHITE", ["WHITE BLANCO", "OFF WHITE", "BLANCO", "BLAN", "WHITE", "IVORY", "CREMA"]),
        ("WINE", ["TAWNY PORT", "BURGUNDY", "BORDEAUX", "MAROON", "GARNET", "VINO", "WINE"]),
        ("BROWN", ["DK BROWN", "DARK BROWN", "CHOCOLATE", "COFFEE", "MOCHA", "CAFE", "CACAO", "BROWN", "BRN"]),
        ("BEIGE", ["BEIGE", "BEIG", "KHAKI", "CAQUI", "STONE", "PIEDRA", "SAND", "ARENA", "OATMEAL", "TAUPE", "TAN"]),
        ("GREY", ["CASTLEROCK", "CASLEROCK", "GRISAILLE", "HEATHER GREY", "LT GREY", "DK GREY", "CHARCOAL", "SILVER", "PLOMO", "SLATE", "GREY", "GRAY", "GRIS"]),
        ("IRON", ["IRON"]),
        ("TURQ", ["DRAGONFLY", "TURQUOISE", "TURQUES", "TURQUESA", "TURQ", "AGUAMARINA", "AQUA"]),
        ("TEAL", ["PETROLEO", "PETROL", "TEAL"]),
        ("GREEN", ["FOREST BIOME", "SEA SPRAY", "OLIVE GREEN", "ARMY GREEN", "FOREST", "HUNTER", "EMERALD", "OLIVE", "OLIV", "SAGE", "MENTA", "MINT", "VERDE", "GREEN"]),
        ("PINK", ["ROSADO", "LOTUS", "FUCSIA", "FUCHSIA", "BLUSH", "CORAL", "ROSA", "PINK", "ROSE"]),
        ("RED", ["ROJO", "CRIMSON", "RED"]),
        ("PURPLE", ["MORADO", "VIOLETA", "LAVENDER", "PURPLE", "LILA", "PLUM", "UVA"]),
        ("YELLOW", ["AMARILLO", "MOSTAZA", "MUSTARD", "YELLOW", "DORADO", "GOLD"]),
        ("ORANGE", ["NARANJA", "TERRACOTA", "RUST", "ORANGE"])
    ];

    private static readonly HashSet<(string, string)> RelatedColorFamilies =
    [
        ("NAVY", "BLUE"), ("BLUE", "NAVY"),
        ("LIGHT_BLUE", "BLUE"), ("BLUE", "LIGHT_BLUE"),
        ("TURQ", "TEAL"), ("TEAL", "TURQ"),
        ("TEAL", "GREEN"), ("GREEN", "TEAL"),
        ("TURQ", "LIGHT_BLUE"), ("LIGHT_BLUE", "TURQ"),
        ("BROWN", "BEIGE"), ("BEIGE", "BROWN"),
        ("IRON", "BROWN"), ("BROWN", "IRON"),
        ("IRON", "GREY"), ("GREY", "IRON")
    ];

    /// <summary>Splits and normalizes one or more SAP material codes entered as a comma/semicolon/plus/space-delimited list.</summary>
    public static IReadOnlyList<string> ParseTargetMaterialCodes(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
            return Array.Empty<string>();

        var codes = new List<string>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string token in raw.Split([',', ';', '+', '\r', '\n', '\t', ' '], StringSplitOptions.RemoveEmptyEntries))
        {
            string norm = NormalizeMaterialCode(token);
            if (norm.Length > 0 && seen.Add(norm))
                codes.Add(norm);
        }
        return codes;
    }

    /// <summary>
    /// Allocates accepted Packing List units and cartons across one or more target SAP materials
    /// proportionally to their declared Pedido 41 units, assigning 0 cartons to loose/variante-suelta lines
    /// when paired with prepack (<c>PRK</c>) materials.
    /// </summary>
    public static IReadOnlyDictionary<string, (int? Units, int? Cartons)> AllocateAcrossTargets(
        IReadOnlyList<string> targetCodes,
        int? totalUnits,
        int? totalCartons,
        IReadOnlyDictionary<string, DeclaredItem> declaredByCode,
        IReadOnlyDictionary<string, QcInspectionItem>? qcByCode = null)
    {
        var result = new Dictionary<string, (int? Units, int? Cartons)>(StringComparer.OrdinalIgnoreCase);
        if (targetCodes.Count == 0)
            return result;

        if (targetCodes.Count == 1)
        {
            result[targetCodes[0]] = (totalUnits, totalCartons);
            return result;
        }

        List<int> weights = targetCodes
            .Select(code => declaredByCode.TryGetValue(code, out DeclaredItem? d) && d.DeclaredUnits > 0 ? d.DeclaredUnits : 1)
            .ToList();

        int[] unitAlloc = totalUnits.HasValue
            ? AllocateProportional(totalUnits.Value, weights)
            : [];

        int[] cartonAlloc = [];
        if (totalCartons.HasValue)
        {
            List<int> cartonWeights = BuildCartonWeights(targetCodes, declaredByCode, qcByCode);
            cartonAlloc = AllocateProportional(totalCartons.Value, cartonWeights);
        }

        for (int i = 0; i < targetCodes.Count; i++)
        {
            int? u = totalUnits.HasValue ? unitAlloc[i] : null;
            int? c = totalCartons.HasValue ? cartonAlloc[i] : null;
            result[targetCodes[i]] = (u, c);
        }
        return result;
    }

    private static List<int> BuildCartonWeights(
        IReadOnlyList<string> targetCodes,
        IReadOnlyDictionary<string, DeclaredItem> declaredByCode,
        IReadOnlyDictionary<string, QcInspectionItem>? qcByCode)
    {
        bool hasPrepack = targetCodes.Any(code =>
            declaredByCode.TryGetValue(code, out DeclaredItem? d) &&
            string.Equals(d.Uom, "PRK", StringComparison.OrdinalIgnoreCase));

        var weights = new List<int>(targetCodes.Count);
        foreach (string code in targetCodes)
        {
            declaredByCode.TryGetValue(code, out DeclaredItem? decl);
            QcInspectionItem? qc = qcByCode is not null && qcByCode.TryGetValue(code, out QcInspectionItem? q) ? q : null;

            bool isLooseVariant = hasPrepack &&
                ((qc?.IsVarianteSuelta ?? false) ||
                 (decl is not null && string.Equals(decl.Uom, "UN", StringComparison.OrdinalIgnoreCase) && decl.DeclaredUnits < 12));
            int fallbackUnits = decl is not null ? decl.DeclaredUnits : 1;
            weights.Add(isLooseVariant ? 0 : Math.Max(1, fallbackUnits));
        }

        if (weights.All(w => w == 0))
            return targetCodes.Select(_ => 1).ToList();
        return weights;
    }

    private static int[] AllocateProportional(int total, IReadOnlyList<int> weights)
    {
        int count = weights.Count;
        var alloc = new int[count];
        if (total <= 0 || count == 0)
            return alloc;

        long weightSum = weights.Sum(w => (long)Math.Max(0, w));
        if (weightSum <= 0)
        {
            alloc[0] = total;
            return alloc;
        }

        var remainders = new (int Index, double Rem)[count];
        int assigned = 0;
        for (int i = 0; i < count; i++)
        {
            int w = Math.Max(0, weights[i]);
            double exact = (double)total * w / weightSum;
            int floor = (int)Math.Floor(exact);
            alloc[i] = floor;
            assigned += floor;
            remainders[i] = (i, exact - floor);
        }

        int missing = total - assigned;
        foreach (var entry in remainders.Where(x => weights[x.Index] > 0).OrderByDescending(x => x.Rem))
        {
            if (missing <= 0) break;
            alloc[entry.Index]++;
            missing--;
        }
        return alloc;
    }

    /// <summary>Aggregates declared items by SAP code so multi-PO materials compare with full totals.</summary>
    public static IReadOnlyDictionary<string, DeclaredItem> BuildAggregatedDeclaredMap(IReadOnlyList<DeclaredItem> declaredItems)
    {
        var result = new Dictionary<string, DeclaredItem>(StringComparer.OrdinalIgnoreCase);
        foreach (var group in declaredItems
            .GroupBy(x => NormalizeMaterialCode(x.MaterialCode), StringComparer.OrdinalIgnoreCase)
            .Where(g => g.Key.Length > 0))
        {
            DeclaredItem first = group.First();
            result[group.Key] = group.Count() == 1
                ? first
                : first with
                {
                    DeclaredUnits = group.Sum(x => x.DeclaredUnits),
                    DeclaredCartons = group.Sum(x => x.DeclaredCartons),
                    PackingListUnits = group.Any(x => x.PackingListUnits.HasValue)
                        ? group.Sum(x => x.PackingListUnits ?? x.DeclaredUnits)
                        : null
                };
        }
        return result;
    }

    /// <summary>Groups supplier rows by (MaterialCode, Color/Variant) and matches them to closure materials.</summary>
    public static IReadOnlyList<MatchedSupplierPackingListGroup> MatchRows(
        IReadOnlyList<SupplierPackingListRow> supplierRows,
        IReadOnlyList<DeclaredItem> declaredItems)
    {
        IReadOnlyDictionary<string, DeclaredItem> declaredByCode = BuildAggregatedDeclaredMap(declaredItems);
        Dictionary<string, List<DeclaredItem>> declaredByVendorCode = BuildDeclaredByVendorCode(declaredByCode.Values);

        List<RowDraft> drafts = BuildGroupedDrafts(supplierRows);
        var results = new MatchedSupplierPackingListGroup?[drafts.Count];
        var claimedTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var sharedVendorIndices = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);

        ResolveUniqueMatches(drafts, declaredByCode, declaredByVendorCode, results, claimedTargets, sharedVendorIndices);
        ResolveSharedVendorGroups(drafts, declaredByVendorCode, results, claimedTargets, sharedVendorIndices);
        ResolvePrefixMultiTargetMatches(drafts, declaredByCode.Values.ToList(), results, claimedTargets);
        FillRemainingUnmatched(drafts, declaredByCode.Values.ToList(), declaredByVendorCode, results, claimedTargets);

        return results.Select(r => r!).ToList();
    }

    private static Dictionary<string, List<DeclaredItem>> BuildDeclaredByVendorCode(IEnumerable<DeclaredItem> aggregatedDeclared)
    {
        return aggregatedDeclared
            .Where(x => !string.IsNullOrWhiteSpace(x.VendorMaterial))
            .GroupBy(x => NormalizeMaterialCode(x.VendorMaterial!), StringComparer.OrdinalIgnoreCase)
            .Where(g => g.Key.Length > 0)
            .ToDictionary(g => g.Key, g => g.ToList(), StringComparer.OrdinalIgnoreCase);
    }

    private static List<RowDraft> BuildGroupedDrafts(IReadOnlyList<SupplierPackingListRow> supplierRows)
    {
        return supplierRows
            .GroupBy(
                x => (Code: NormalizeMaterialCode(x.MaterialCode), Variant: BuildVariantKey(x)),
                new CodeVariantKeyComparer())
            .Select(group =>
            {
                SupplierPackingListRow first = group.First();
                bool hasUnits = group.Any(x => x.Units.HasValue);
                bool hasCartons = group.Any(x => x.Cartons.HasValue);
                return new RowDraft(
                    first.MaterialCode,
                    group.Key.Code,
                    first.Color.Trim(),
                    first.Description.Trim(),
                    string.Join(", ", group.Select(x => x.SourceLocation).Distinct()),
                    hasUnits ? group.Sum(x => x.Units ?? 0) : null,
                    hasCartons ? group.Sum(x => x.Cartons ?? 0) : null,
                    (int)Math.Round(group.Min(x => x.Confidence) * 100),
                    hasUnits && group.Where(x => x.Units.HasValue).All(x => x.Confidence >= 0.85),
                    hasCartons && group.Where(x => x.Cartons.HasValue).All(x => x.Confidence >= 0.85),
                    group.ToList());
            })
            .ToList();
    }

    private static string BuildVariantKey(SupplierPackingListRow row)
    {
        string colorNorm = NormalizeWords(row.Color);
        if (colorNorm.Length > 0)
            return $"C:{colorNorm}";

        string descNorm = NormalizeWords(row.Description);
        return descNorm.Length > 0 ? $"D:{descNorm}" : "";
    }

    private sealed class CodeVariantKeyComparer : IEqualityComparer<(string Code, string Variant)>
    {
        public bool Equals((string Code, string Variant) x, (string Code, string Variant) y) =>
            StringComparer.OrdinalIgnoreCase.Equals(x.Code, y.Code) &&
            StringComparer.OrdinalIgnoreCase.Equals(x.Variant, y.Variant);

        public int GetHashCode((string Code, string Variant) obj) =>
            HashCode.Combine(
                StringComparer.OrdinalIgnoreCase.GetHashCode(obj.Code),
                StringComparer.OrdinalIgnoreCase.GetHashCode(obj.Variant));
    }

    private static void ResolveUniqueMatches(
        List<RowDraft> drafts,
        IReadOnlyDictionary<string, DeclaredItem> declaredByCode,
        Dictionary<string, List<DeclaredItem>> declaredByVendorCode,
        MatchedSupplierPackingListGroup?[] results,
        HashSet<string> claimedTargets,
        Dictionary<string, List<int>> sharedVendorIndices)
    {
        for (int i = 0; i < drafts.Count; i++)
        {
            RowDraft draft = drafts[i];
            if (declaredByCode.TryGetValue(draft.NormalizedSupplierCode, out DeclaredItem? sapTarget))
            {
                claimedTargets.Add(NormalizeMaterialCode(sapTarget.MaterialCode));
                results[i] = CreateGroup(draft, "Código SAP", sapTarget.MaterialCode, "", Array.Empty<string>(), autoAccept: true);
            }
            else if (declaredByVendorCode.TryGetValue(draft.NormalizedSupplierCode, out List<DeclaredItem>? candidates))
            {
                if (candidates.Count == 1)
                {
                    DeclaredItem only = candidates[0];
                    claimedTargets.Add(NormalizeMaterialCode(only.MaterialCode));
                    results[i] = CreateGroup(draft, "MAT. PROVEEDOR", only.MaterialCode, "", [only.MaterialCode], autoAccept: true);
                }
                else
                {
                    if (!sharedVendorIndices.TryGetValue(draft.NormalizedSupplierCode, out List<int>? list))
                    {
                        list = [];
                        sharedVendorIndices[draft.NormalizedSupplierCode] = list;
                    }
                    list.Add(i);
                }
            }
        }
    }

    private static void ResolveSharedVendorGroups(
        List<RowDraft> drafts,
        Dictionary<string, List<DeclaredItem>> declaredByVendorCode,
        MatchedSupplierPackingListGroup?[] results,
        HashSet<string> claimedTargets,
        Dictionary<string, List<int>> sharedVendorIndices)
    {
        foreach ((string vendorKey, List<int> rowIndices) in sharedVendorIndices)
        {
            List<DeclaredItem> allCandidates = declaredByVendorCode[vendorKey];
            bool madeProgress = true;
            while (madeProgress)
            {
                madeProgress = false;
                List<DeclaredItem> remainingCandidates = allCandidates
                    .Where(c => !claimedTargets.Contains(NormalizeMaterialCode(c.MaterialCode)))
                    .ToList();
                List<int> unresolvedRows = rowIndices.Where(idx => results[idx] is null).ToList();
                if (remainingCandidates.Count == 0 || unresolvedRows.Count == 0)
                    break;

                if (TryAssignSharedPass(drafts, unresolvedRows, remainingCandidates, results, claimedTargets))
                {
                    madeProgress = true;
                    continue;
                }

                if (TryAssignMultiTargetPass(drafts, unresolvedRows, remainingCandidates, results, claimedTargets))
                    madeProgress = true;
            }
        }
    }

    private static bool TryAssignSharedPass(
        List<RowDraft> drafts,
        List<int> unresolvedRows,
        List<DeclaredItem> remainingCandidates,
        MatchedSupplierPackingListGroup?[] results,
        HashSet<string> claimedTargets)
    {
        var proposals = new List<(int RowIdx, DeclaredItem Candidate, int Score, string Reason)>();
        foreach (int rowIdx in unresolvedRows)
        {
            RowDraft draft = drafts[rowIdx];
            (DeclaredItem? winner, int score, string reason) = PickUnambiguousCandidate(draft, remainingCandidates, unresolvedRows, drafts);
            if (winner is not null)
                proposals.Add((rowIdx, winner, score, reason));
        }

        bool assignedAny = false;
        foreach (var candGroup in proposals.GroupBy(p => NormalizeMaterialCode(p.Candidate.MaterialCode), StringComparer.OrdinalIgnoreCase))
        {
            List<(int RowIdx, DeclaredItem Candidate, int Score, string Reason)> matches = candGroup.ToList();
            if (matches.Count != 1)
                continue;

            var chosen = matches[0];
            RowDraft draft = drafts[chosen.RowIdx];
            claimedTargets.Add(candGroup.Key);
            results[chosen.RowIdx] = CreateGroup(
                draft,
                chosen.Reason,
                chosen.Candidate.MaterialCode,
                "",
                remainingCandidates.Select(c => c.MaterialCode).ToList(),
                autoAccept: true);
            assignedAny = true;
        }
        return assignedAny;
    }

    private static bool TryAssignMultiTargetPass(
        List<RowDraft> drafts,
        List<int> unresolvedRows,
        List<DeclaredItem> remainingCandidates,
        MatchedSupplierPackingListGroup?[] results,
        HashSet<string> claimedTargets)
    {
        foreach (int rowIdx in unresolvedRows)
        {
            RowDraft draft = drafts[rowIdx];
            if (!draft.Units.HasValue || draft.Units.Value <= 0)
                continue;

            // Only combine candidates that either match the row's color family or represent all remaining unclaimed targets for a single remaining row.
            List<DeclaredItem> colorAligned = remainingCandidates
                .Where(c => ComputeColorScore(draft.Color, draft.Description, c.Description ?? "") > 0)
                .ToList();

            List<DeclaredItem>? subset = FindUniqueSumSubset(colorAligned, draft.Units.Value);
            if (subset is null && unresolvedRows.Count == 1 && remainingCandidates.Count <= 4)
                subset = FindUniqueSumSubset(remainingCandidates, draft.Units.Value);

            if (subset is not { Count: >= 2 })
                continue;

            foreach (DeclaredItem item in subset)
                claimedTargets.Add(NormalizeMaterialCode(item.MaterialCode));

            string joinedCodes = string.Join(", ", subset.Select(c => c.MaterialCode));
            results[rowIdx] = CreateGroup(
                draft,
                "MAT. PROVEEDOR (Multi)",
                joinedCodes,
                "",
                remainingCandidates.Select(c => c.MaterialCode).ToList(),
                autoAccept: true);
            return true;
        }

        return false;
    }

    private static List<DeclaredItem>? FindUniqueSumSubset(List<DeclaredItem> candidates, int targetUnits)
    {
        if (candidates.Count < 2 || candidates.Count > 12)
            return null;

        List<List<DeclaredItem>> matches = [];
        int maxSize = Math.Min(4, candidates.Count);
        for (int size = 2; size <= maxSize; size++)
            CollectSubsetMatches(candidates, targetUnits, size, 0, [], 0, matches);

        return matches.Count == 1 ? matches[0] : null;
    }

    private static void CollectSubsetMatches(
        List<DeclaredItem> candidates,
        int targetUnits,
        int targetSize,
        int startIdx,
        List<DeclaredItem> current,
        int runningSum,
        List<List<DeclaredItem>> matches)
    {
        if (matches.Count > 1)
            return;

        if (current.Count == targetSize)
        {
            if (runningSum == targetUnits)
                matches.Add(new List<DeclaredItem>(current));
            return;
        }

        for (int i = startIdx; i < candidates.Count; i++)
        {
            int nextSum = runningSum + candidates[i].DeclaredUnits;
            if (nextSum > targetUnits)
                continue;

            current.Add(candidates[i]);
            CollectSubsetMatches(candidates, targetUnits, targetSize, i + 1, current, nextSum, matches);
            current.RemoveAt(current.Count - 1);
            if (matches.Count > 1)
                return;
        }
    }

    private static (DeclaredItem? Winner, int Score, string Reason) PickUnambiguousCandidate(
        RowDraft draft,
        List<DeclaredItem> remainingCandidates,
        List<int> unresolvedRows,
        List<RowDraft> drafts)
    {
        var scored = remainingCandidates
            .Select(cand => ScoreCandidate(draft, cand))
            .OrderByDescending(x => x.TotalScore)
            .ToList();

        if (scored.Count == 0)
            return (null, 0, "");

        var top = scored[0];
        int secondScore = scored.Count > 1 ? scored[1].TotalScore : -1;

        if (top.ExactUnits && top.TotalScore > secondScore && top.ColorScore >= 0)
        {
            string reason = top.ColorScore > 0 ? "MAT. PROVEEDOR + Color" : "MAT. PROVEEDOR + Cant.";
            return (top.Candidate, top.TotalScore, reason);
        }

        if (top.ExactUnits && remainingCandidates.Count(c => c.DeclaredUnits == draft.Units) == 1)
        {
            int competingRows = unresolvedRows.Count(r => drafts[r].Units == draft.Units);
            if (competingRows == 1)
                return (top.Candidate, top.TotalScore, "MAT. PROVEEDOR + Cant.");
        }

        if (top.ColorScore >= 20 && top.TotalScore > secondScore && !remainingCandidates.Any(c => draft.Units.HasValue && c.DeclaredUnits == draft.Units.Value))
        {
            return (top.Candidate, top.TotalScore, "MAT. PROVEEDOR + Color");
        }

        if (remainingCandidates.Count == 1 && unresolvedRows.Count == 1 && (top.ExactUnits || top.ColorScore >= 0))
            return (top.Candidate, top.TotalScore, top.ExactUnits ? "MAT. PROVEEDOR + Cant." : "MAT. PROVEEDOR");

        return (null, 0, "");
    }

    private static (DeclaredItem Candidate, int TotalScore, int ColorScore, bool ExactUnits) ScoreCandidate(
        RowDraft draft,
        DeclaredItem candidate)
    {
        int colorScore = ComputeColorScore(draft.Color, draft.Description, candidate.Description ?? "");
        bool exactUnits = draft.Units.HasValue && draft.Units.Value == candidate.DeclaredUnits;
        int total = (exactUnits ? 100 : 0) + colorScore;
        return (candidate, total, colorScore, exactUnits);
    }

    private static int ComputeColorScore(string rowColor, string rowDescription, string candidateDescription)
    {
        string sourceText = $"{rowColor} {rowDescription}".Trim();
        List<string> sourceFamilies = DetectColorFamilies(sourceText);
        List<string> targetFamilies = DetectColorFamilies(candidateDescription);

        if (sourceFamilies.Count > 0 && targetFamilies.Count > 0)
        {
            if (sourceFamilies.Intersect(targetFamilies, StringComparer.Ordinal).Any())
                return 20;

            if (sourceFamilies.Any(sf => targetFamilies.Any(tf => RelatedColorFamilies.Contains((sf, tf)))))
                return 10;

            return -10;
        }

        return 0;
    }

    private static List<string> DetectColorFamilies(string text)
    {
        string normalized = NormalizeWords(text);
        if (normalized.Length == 0)
            return [];

        string padded = $" {normalized} ";
        var found = new List<string>();
        foreach ((string family, string[] keywords) in ColorFamilyDefinitions)
        {
            foreach (string kw in keywords)
            {
                if (padded.Contains($" {kw} ", StringComparison.Ordinal))
                {
                    if (!found.Contains(family, StringComparer.Ordinal))
                        found.Add(family);
                    break;
                }
            }
        }
        return found;
    }

    private static void ResolvePrefixMultiTargetMatches(
        List<RowDraft> drafts,
        List<DeclaredItem> aggregatedDeclared,
        MatchedSupplierPackingListGroup?[] results,
        HashSet<string> claimedTargets)
    {
        for (int i = 0; i < drafts.Count; i++)
        {
            if (results[i] is not null)
                continue;

            RowDraft draft = drafts[i];
            if (draft.NormalizedSupplierCode.Length < 4 || !draft.Units.HasValue || draft.Units.Value <= 0)
                continue;

            List<DeclaredItem> candidates = aggregatedDeclared
                .Where(d => d.DeclaredUnits > 0 &&
                            !claimedTargets.Contains(NormalizeMaterialCode(d.MaterialCode)) &&
                            MatchesPrefixSplit(d.VendorMaterial, draft.NormalizedSupplierCode))
                .ToList();
            if (candidates.Count < 2)
                continue;

            List<DeclaredItem>? subset = candidates.Sum(c => c.DeclaredUnits) == draft.Units.Value
                ? candidates
                : FindUniqueSumSubset(candidates, draft.Units.Value);
            if (subset is not { Count: >= 2 })
                continue;

            foreach (DeclaredItem item in subset)
                claimedTargets.Add(NormalizeMaterialCode(item.MaterialCode));

            string joinedCodes = string.Join(", ", subset.Select(c => c.MaterialCode));
            results[i] = CreateGroup(
                draft,
                "MAT. PROVEEDOR (Multi prefijo)",
                joinedCodes,
                "",
                candidates.Select(c => c.MaterialCode).ToList(),
                autoAccept: true);
        }
    }

    private static bool MatchesPrefixSplit(string? vendorMaterial, string prefix)
    {
        if (string.IsNullOrWhiteSpace(vendorMaterial))
            return false;

        string norm = NormalizeMaterialCode(vendorMaterial);
        return norm.StartsWith(prefix + "-", StringComparison.OrdinalIgnoreCase) ||
               norm.StartsWith(prefix + "/", StringComparison.OrdinalIgnoreCase) ||
               norm.StartsWith(prefix + " ", StringComparison.OrdinalIgnoreCase);
    }

    private static void FillRemainingUnmatched(
        List<RowDraft> drafts,
        List<DeclaredItem> aggregatedDeclared,
        Dictionary<string, List<DeclaredItem>> declaredByVendorCode,
        MatchedSupplierPackingListGroup?[] results,
        HashSet<string> claimedTargets)
    {
        for (int i = 0; i < drafts.Count; i++)
        {
            if (results[i] is not null)
                continue;

            RowDraft draft = drafts[i];
            if (declaredByVendorCode.TryGetValue(draft.NormalizedSupplierCode, out List<DeclaredItem>? vendorCandidates))
            {
                List<DeclaredItem> unclaimedFirst = vendorCandidates
                    .OrderBy(c => claimedTargets.Contains(NormalizeMaterialCode(c.MaterialCode)) ? 1 : 0)
                    .ThenByDescending(c => ScoreCandidate(draft, c).TotalScore)
                    .ToList();

                List<string> suggestionList = unclaimedFirst
                    .Where(c => !claimedTargets.Contains(NormalizeMaterialCode(c.MaterialCode)))
                    .Select(c => c.MaterialCode)
                    .ToList();
                if (suggestionList.Count == 0)
                    suggestionList = unclaimedFirst.Select(c => c.MaterialCode).ToList();

                results[i] = CreateGroup(
                    draft,
                    "MAT. PROVEEDOR ambiguo",
                    "",
                    string.Join(", ", suggestionList),
                    unclaimedFirst.Select(c => c.MaterialCode).ToList(),
                    autoAccept: false);
            }
            else if (TryFindUniqueDescriptionAndUnitsMatch(draft, aggregatedDeclared, claimedTargets) is DeclaredItem uniqueMatch)
            {
                claimedTargets.Add(NormalizeMaterialCode(uniqueMatch.MaterialCode));
                results[i] = CreateGroup(
                    draft,
                    "Descripción + Cant.",
                    uniqueMatch.MaterialCode,
                    "",
                    [uniqueMatch.MaterialCode],
                    autoAccept: true);
            }
            else
            {
                string suggested = FindDescriptionCandidate($"{draft.Description} {draft.Color}", aggregatedDeclared);
                results[i] = CreateGroup(draft, "", "", suggested, Array.Empty<string>(), autoAccept: false);
            }
        }
    }

    private static DeclaredItem? TryFindUniqueDescriptionAndUnitsMatch(
        RowDraft draft,
        List<DeclaredItem> aggregatedDeclared,
        HashSet<string> claimedTargets)
    {
        if (!draft.Units.HasValue || draft.Units.Value <= 0)
            return null;

        string source = NormalizeWords($"{draft.Description} {draft.Color}");
        if (source.Length == 0)
            return null;

        var sourceWords = source.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToHashSet(StringComparer.Ordinal);
        var matches = new List<DeclaredItem>();
        foreach (DeclaredItem item in aggregatedDeclared)
        {
            if (item.DeclaredUnits <= 0 || item.DeclaredUnits != draft.Units.Value)
                continue;
            if (claimedTargets.Contains(NormalizeMaterialCode(item.MaterialCode)))
                continue;

            string target = NormalizeWords(item.Description ?? "");
            var targetWords = target.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToHashSet(StringComparer.Ordinal);
            if (targetWords.Count == 0) continue;

            double score = sourceWords.Intersect(targetWords).Count() / (double)sourceWords.Union(targetWords).Count();
            if (score >= 0.70)
                matches.Add(item);
        }

        return matches.Count == 1 ? matches[0] : null;
    }

    private static MatchedSupplierPackingListGroup CreateGroup(
        RowDraft draft,
        string matchType,
        string targetCode,
        string suggestedCode,
        IReadOnlyList<string> vendorCandidateCodes,
        bool autoAccept)
    {
        return new MatchedSupplierPackingListGroup
        {
            SupplierCode = draft.SupplierCode,
            Color = draft.Color,
            Description = draft.Description,
            MatchType = matchType,
            SourceLocation = draft.SourceLocation,
            TargetMaterialCode = targetCode,
            SuggestedMaterialCode = suggestedCode,
            Units = draft.Units,
            Cartons = draft.Cartons,
            ConfidencePercent = draft.ConfidencePercent,
            AutoAcceptUnits = autoAccept && draft.CanAutoAcceptUnits,
            AutoAcceptCartons = autoAccept && draft.CanAutoAcceptCartons,
            SourceRows = draft.SourceRows,
            VendorCandidateCodes = vendorCandidateCodes
        };
    }

    private static string FindDescriptionCandidate(string description, IReadOnlyList<DeclaredItem> declaredItems)
    {
        string source = NormalizeWords(description);
        if (source.Length == 0) return "";
        var sourceWords = source.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToHashSet(StringComparer.Ordinal);
        string bestCode = "";
        double bestScore = 0;
        foreach (DeclaredItem item in declaredItems)
        {
            string target = NormalizeWords(item.Description ?? "");
            var targetWords = target.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToHashSet(StringComparer.Ordinal);
            if (targetWords.Count == 0) continue;
            double score = sourceWords.Intersect(targetWords).Count() / (double)sourceWords.Union(targetWords).Count();
            if (score > bestScore)
            {
                bestScore = score;
                bestCode = item.MaterialCode;
            }
        }
        return bestScore >= 0.35 ? bestCode : "";
    }

    private static string NormalizeWords(string value)
    {
        if (string.IsNullOrWhiteSpace(value)) return "";
        string decomposed = value.Normalize(NormalizationForm.FormD);
        var chars = decomposed
            .Where(c => CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
            .Select(c => char.IsLetterOrDigit(c) ? char.ToUpperInvariant(c) : ' ');
        return Regex.Replace(new string(chars.ToArray()), @"\s+", " ").Trim();
    }

    /// <summary>Normalizes material and vendor reference codes consistently across packing list and closure lookups.</summary>
    public static string NormalizeMaterialCode(string value) =>
        OpenXmlCellHelper.NormalizeMaterialCode(value);
}
