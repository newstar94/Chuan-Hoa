using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;

namespace ChuanHoa.Client.Core.Rules
{
    public sealed class AdministrativeUnitEntry
    {
        public AdministrativeUnitEntry(string code, string canonicalName, string level, string type, string? provinceCode)
        {
            Code = code; CanonicalName = canonicalName; Level = level; Type = type; ProvinceCode = provinceCode;
        }

        public string Code { get; }
        /// <summary>"Xã Gio Linh", "Phường Ba Đình", "Tỉnh Quảng Trị", "Thành phố Hà Nội".</summary>
        public string CanonicalName { get; }
        public string Level { get; }
        public string Type { get; }
        public string? ProvinceCode { get; }

        /// <summary>The proper name without its unit word: "Gio Linh", "Quảng Trị".</summary>
        public string ProperName => AdministrativeReferenceData.StripUnitWord(CanonicalName);
    }

    public sealed class HistoricalProvinceEntry
    {
        public HistoricalProvinceEntry(string name, DateTime effectiveTo, string successorName)
        {
            Name = name; EffectiveTo = effectiveTo; SuccessorName = successorName;
        }

        /// <summary>"Tỉnh Quảng Bình".</summary>
        public string Name { get; }
        /// <summary>Last day the province existed (2025-06-30 for the 2025 reorganization).</summary>
        public DateTime EffectiveTo { get; }
        public string SuccessorName { get; }
        public string ProperName => AdministrativeReferenceData.StripUnitWord(Name);
    }

    /// <summary>
    /// Reference data for the two-level administrative structure in force since
    /// 01/07/2025 (Quyết định 19/2025/QĐ-TTg), read from resources embedded in the
    /// signed assembly. Historical names are only used to recognize outdated text.
    /// </summary>
    public sealed class AdministrativeReferenceData
    {
        private static readonly Lazy<AdministrativeReferenceData> BundledInstance =
            new Lazy<AdministrativeReferenceData>(LoadBundled, true);

        private static readonly string[] UnitWords =
        {
            "Thành phố", "Tỉnh", "Xã", "Phường", "Thị trấn", "Đặc khu"
        };

        public AdministrativeReferenceData(IReadOnlyList<AdministrativeUnitEntry> activeUnits,
            IReadOnlyList<HistoricalProvinceEntry> historicalProvinces)
        {
            ActiveUnits = activeUnits ?? Array.Empty<AdministrativeUnitEntry>();
            HistoricalProvinces = historicalProvinces ?? Array.Empty<HistoricalProvinceEntry>();
            Provinces = ActiveUnits.Where(u => string.Equals(u.Level, "Province", StringComparison.Ordinal)).ToArray();
            CentrallyGovernedCityNames = new HashSet<string>(
                ActiveUnits.Where(u => string.Equals(u.Type, "CentrallyGovernedCity", StringComparison.Ordinal))
                    .Select(u => u.ProperName), StringComparer.OrdinalIgnoreCase);
            var provincesByProperName = Provinces
                .GroupBy(p => p.ProperName, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
            ProvincesByProperName = provincesByProperName;
            CommunesByProvinceCode = ActiveUnits
                .Where(u => string.Equals(u.Level, "Commune", StringComparison.Ordinal) && u.ProvinceCode != null)
                .GroupBy(u => u.ProvinceCode!, StringComparer.Ordinal)
                .ToDictionary(g => g.Key, g => (IReadOnlyList<AdministrativeUnitEntry>)g.ToArray(), StringComparer.Ordinal);
        }

        public static AdministrativeReferenceData Bundled => BundledInstance.Value;

        public IReadOnlyList<AdministrativeUnitEntry> ActiveUnits { get; }
        public IReadOnlyList<AdministrativeUnitEntry> Provinces { get; }
        public IReadOnlyList<HistoricalProvinceEntry> HistoricalProvinces { get; }
        public ISet<string> CentrallyGovernedCityNames { get; }
        public IReadOnlyDictionary<string, AdministrativeUnitEntry> ProvincesByProperName { get; }
        public IReadOnlyDictionary<string, IReadOnlyList<AdministrativeUnitEntry>> CommunesByProvinceCode { get; }

        /// <summary>True when "xã/phường X" still exists inside the province named <paramref name="provinceProperName"/>.</summary>
        public bool CommuneExists(string communeProperName, string provinceProperName)
        {
            AdministrativeUnitEntry province;
            IReadOnlyList<AdministrativeUnitEntry> communes;
            return ProvincesByProperName.TryGetValue(provinceProperName ?? string.Empty, out province) &&
                CommunesByProvinceCode.TryGetValue(province.Code, out communes) &&
                communes.Any(c => string.Equals(c.ProperName, communeProperName, StringComparison.OrdinalIgnoreCase));
        }

        internal static string StripUnitWord(string name)
        {
            var value = (name ?? string.Empty).Normalize(NormalizationForm.FormC).Trim();
            foreach (var word in UnitWords)
                if (value.StartsWith(word + " ", StringComparison.OrdinalIgnoreCase))
                    return value.Substring(word.Length + 1).Trim();
            return value;
        }

        private static AdministrativeReferenceData LoadBundled()
        {
            var units = ReadJson<UnitDto[]>("administrative_units.json")
                .Where(u => string.Equals(u.Status, "Active", StringComparison.Ordinal) &&
                    !string.IsNullOrWhiteSpace(u.CanonicalName))
                .Select(u => new AdministrativeUnitEntry(u.Code ?? string.Empty,
                    u.CanonicalName!.Normalize(NormalizationForm.FormC), u.Level ?? string.Empty,
                    u.Type ?? string.Empty, u.ProvinceCode))
                .ToArray();
            var historical = new List<HistoricalProvinceEntry>();
            foreach (var alias in ReadJson<AliasDto[]>("historical_administrative_aliases.json"))
            {
                DateTime effectiveTo;
                if (!string.Equals(alias.FormerLevel, "Province", StringComparison.Ordinal) ||
                    string.IsNullOrWhiteSpace(alias.Name) || string.IsNullOrWhiteSpace(alias.SuccessorName) ||
                    !DateTime.TryParse(alias.EffectiveTo, System.Globalization.CultureInfo.InvariantCulture,
                        System.Globalization.DateTimeStyles.None, out effectiveTo)) continue;
                historical.Add(new HistoricalProvinceEntry(alias.Name!.Normalize(NormalizationForm.FormC),
                    effectiveTo.Date, alias.SuccessorName!.Normalize(NormalizationForm.FormC)));
            }
            return new AdministrativeReferenceData(units, historical);
        }

        private static T ReadJson<T>(string name)
        {
            using (var stream = typeof(AdministrativeReferenceData).Assembly.GetManifestResourceStream("ChuanHoa.Rules." + name)
                ?? throw new InvalidOperationException("BUNDLED_RULE_RESOURCE_MISSING: " + name))
                return (T)new DataContractJsonSerializer(typeof(T),
                    new DataContractJsonSerializerSettings { UseSimpleDictionaryFormat = true }).ReadObject(stream);
        }

        [DataContract]
        private sealed class UnitDto
        {
            [DataMember(Name = "code")] public string? Code { get; set; }
            [DataMember(Name = "canonicalName")] public string? CanonicalName { get; set; }
            [DataMember(Name = "level")] public string? Level { get; set; }
            [DataMember(Name = "type")] public string? Type { get; set; }
            [DataMember(Name = "provinceCode")] public string? ProvinceCode { get; set; }
            [DataMember(Name = "status")] public string? Status { get; set; }
        }

        [DataContract]
        private sealed class AliasDto
        {
            [DataMember(Name = "name")] public string? Name { get; set; }
            [DataMember(Name = "formerLevel")] public string? FormerLevel { get; set; }
            [DataMember(Name = "effectiveTo")] public string? EffectiveTo { get; set; }
            [DataMember(Name = "successorName")] public string? SuccessorName { get; set; }
        }
    }
}
