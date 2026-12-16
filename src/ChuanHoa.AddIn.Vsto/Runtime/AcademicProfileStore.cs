using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using ChuanHoa.Client.Core.Academic;

namespace ChuanHoa.AddIn.Vsto.Runtime
{
    /// <summary>
    /// Local, per-user storage of "Thuyết minh / Đồ án" formatting profiles in
    /// %AppData%\ChuanHoa\BoThongSo. Built-in profiles are always available; user
    /// profiles are plain JSON files that can be copied to colleagues. Every file
    /// is validated before use and an invalid file is skipped, never trusted.
    /// </summary>
    public sealed class AcademicProfileStore
    {
        private const string SelectedFileName = "dang_chon.txt";
        private readonly string _folder;
        private List<AcademicFormattingProfile>? _cache;
        private string? _selectedId;

        public AcademicProfileStore()
            : this(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "ChuanHoa", "BoThongSo"))
        {
        }

        internal AcademicProfileStore(string folder)
        {
            _folder = folder ?? throw new ArgumentNullException(nameof(folder));
        }

        public string Folder => _folder;

        public IReadOnlyList<string> LoadWarnings { get; private set; } = Array.Empty<string>();

        public IReadOnlyList<AcademicFormattingProfile> All()
        {
            if (_cache != null) return _cache;
            var result = new List<AcademicFormattingProfile>(AcademicFormattingProfile.BuiltIns());
            var warnings = new List<string>();
            try
            {
                if (Directory.Exists(_folder))
                {
                    foreach (var path in Directory.GetFiles(_folder, "*.json").OrderBy(item => item, StringComparer.OrdinalIgnoreCase))
                    {
                        try
                        {
                            var info = new FileInfo(path);
                            if (info.Length > 256 * 1024) throw new InvalidDataException("Tệp quá lớn.");
                            var profile = AcademicFormattingProfile.Deserialize(File.ReadAllText(path, Encoding.UTF8));
                            profile.BuiltIn = false;
                            if (result.Any(item => string.Equals(item.Id, profile.Id, StringComparison.OrdinalIgnoreCase)))
                                profile.Id = Path.GetFileNameWithoutExtension(path);
                            result.Add(profile);
                        }
                        catch (Exception exception) when (exception is IOException || exception is InvalidDataException ||
                            exception is UnauthorizedAccessException)
                        {
                            warnings.Add(Path.GetFileName(path) + ": " + exception.Message);
                        }
                    }
                }
            }
            catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException)
            {
                warnings.Add(exception.Message);
            }
            LoadWarnings = warnings;
            _cache = result;
            return result;
        }

        public AcademicFormattingProfile Selected
        {
            get
            {
                var all = All();
                if (_selectedId == null)
                {
                    try
                    {
                        var path = Path.Combine(_folder, SelectedFileName);
                        _selectedId = File.Exists(path) ? File.ReadAllText(path, Encoding.UTF8).Trim() : string.Empty;
                    }
                    catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException)
                    {
                        _selectedId = string.Empty;
                    }
                }
                return (all.FirstOrDefault(item => string.Equals(item.Id, _selectedId, StringComparison.OrdinalIgnoreCase))
                    ?? all[0]).Clone();
            }
        }

        public void Select(string id)
        {
            if (string.IsNullOrWhiteSpace(id)) throw new ArgumentException("Mã bộ thông số trống.", nameof(id));
            _selectedId = id;
            try
            {
                Directory.CreateDirectory(_folder);
                File.WriteAllText(Path.Combine(_folder, SelectedFileName), id, new UTF8Encoding(false));
            }
            catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException)
            {
                Trace.TraceWarning("ChuanHoa could not persist the selected profile: {0}", exception.Message);
            }
        }

        /// <summary>Saves a user profile and returns its path. File names use letters, digits and "_" only.</summary>
        public string Save(AcademicFormattingProfile profile)
        {
            if (profile == null) throw new ArgumentNullException(nameof(profile));
            var errors = profile.Validate();
            if (errors.Count > 0) throw new InvalidDataException(string.Join(" ", errors));
            profile.BuiltIn = false;
            var builder = new StringBuilder();
            foreach (var character in profile.Id ?? string.Empty)
                builder.Append(character < 128 && char.IsLetterOrDigit(character) ? char.ToLowerInvariant(character) : '_');
            var baseName = builder.ToString().Trim('_');
            if (baseName.Length == 0) baseName = "bo_thong_so";
            if (AcademicFormattingProfile.BuiltIns().Any(item => string.Equals(item.Id, baseName, StringComparison.OrdinalIgnoreCase)))
                baseName += "_rieng";
            Directory.CreateDirectory(_folder);
            var path = Path.Combine(_folder, baseName + ".json");
            var suffix = 2;
            while (File.Exists(path))
            {
                AcademicFormattingProfile? existing = null;
                try { existing = AcademicFormattingProfile.Deserialize(File.ReadAllText(path, Encoding.UTF8)); }
                catch (Exception exception) when (exception is IOException || exception is InvalidDataException) { }
                if (existing != null && string.Equals(existing.Id, profile.Id, StringComparison.OrdinalIgnoreCase)) break;
                path = Path.Combine(_folder, baseName + "_" + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".json");
                suffix++;
            }
            profile.Id = Path.GetFileNameWithoutExtension(path);
            File.WriteAllText(path, AcademicFormattingProfile.Serialize(profile), new UTF8Encoding(false));
            _cache = null;
            return path;
        }

        public void Reload()
        {
            _cache = null;
        }
    }
}
