#region CORE
# ---------------------------------------------------------------------------
#  The quiz itself, saving, the Word sheets and reading Word quizzes (C#)
# ---------------------------------------------------------------------------
if (-not ('QuizMakerCore.Quiz' -as [type])) {
    Add-Type -ReferencedAssemblies System.Runtime.Serialization, System.Xml, System.Xml.Linq, System.IO.Compression, System.Drawing, System.Core -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace QuizMakerCore {

// ---------------------------------------------------------------------------
//  The quiz: rounds of questions. Saved as one JSON file per quiz.
// ---------------------------------------------------------------------------
[DataContract]
public abstract class Bindable : INotifyPropertyChanged {
    public event PropertyChangedEventHandler PropertyChanged;
    protected void Raise(string name) {
        PropertyChangedEventHandler h = PropertyChanged;
        if (h != null) h(this, new PropertyChangedEventArgs(name));
    }
}

[DataContract]
public class Question : Bindable {
    string id, text, answer, picture, notes, warning;
    int points = 1, number;

    public Question() { id = Store.NewId(); }
    [OnDeserializing] void Init(StreamingContext c) { points = 1; soundLength = 15; }
    static readonly string[] VideoTypes = { ".mp4", ".m4v", ".mov", ".wmv", ".avi", ".mkv", ".webm" };
    public static bool IsVideoFile(string path) { return VideoTypes.Contains((Path.GetExtension(path ?? "") ?? "").ToLowerInvariant()); }

    [DataMember(Order = 1)] public string Id { get { return id; } set { id = value; } }
    [DataMember(Order = 2)] public string Text {
        get { return text ?? ""; }
        set { if (value == text) return; text = value; Raise("Text"); Raise("Line"); }
    }
    [DataMember(Order = 3)] public string Answer {
        get { return answer ?? ""; }
        set { if (value == answer) return; answer = value; Raise("Answer"); Raise("AnswerLine"); Raise("NoAnswer"); }
    }
    [DataMember(Order = 4)] public int Points {
        get { return points; }
        set { int v = Math.Max(0, Math.Min(100, value)); if (v == points) return; points = v; Raise("Points"); Raise("PointsLabel"); }
    }
    [DataMember(Order = 5, EmitDefaultValue = false)] public string Picture {
        get { return picture; }
        set { if (value == picture) return; picture = string.IsNullOrEmpty(value) ? null : value; Raise("Picture"); Raise("PicturePath"); Raise("HasPicture"); }
    }
    [DataMember(Order = 6, EmitDefaultValue = false)] public string Notes {
        get { return notes; }
        set { if (value == notes) return; notes = string.IsNullOrEmpty(value) ? null : value; Raise("Notes"); }
    }
    string sound, soundName;
    double soundStart;
    int soundLength = 15;
    /// <summary>A sound clip (in the app's sounds folder), played on quiz night from SoundStart for SoundLength seconds.</summary>
    [DataMember(Order = 7, EmitDefaultValue = false)] public string Sound {
        get { return sound; }
        set { if (value == sound) return; sound = string.IsNullOrEmpty(value) ? null : value; Raise("Sound"); Raise("SoundPath"); Raise("HasSound"); Raise("HasVideo"); Raise("HasAudio"); Raise("SoundLabel"); Raise("Line"); }
    }
    /// <summary>The clip's original file name, to show.</summary>
    [DataMember(Order = 8, EmitDefaultValue = false)] public string SoundName {
        get { return soundName; }
        set { if (value == soundName) return; soundName = value; Raise("SoundName"); Raise("SoundLabel"); }
    }
    [DataMember(Order = 9, EmitDefaultValue = false)] public double SoundStart {
        get { return soundStart; }
        set { double v = Math.Max(0, value); if (v == soundStart) return; soundStart = v; Raise("SoundStart"); Raise("SoundLabel"); }
    }
    [DataMember(Order = 10)] public int SoundLength {
        get { return soundLength; }
        set { int v = Math.Max(0, Math.Min(600, value)); if (v == soundLength) return; soundLength = v; Raise("SoundLength"); Raise("SoundLabel"); }
    }
    string videoStill;
    /// <summary>A still picture from a video clip (in the pictures folder), for the Word sheets.</summary>
    [DataMember(Order = 11, EmitDefaultValue = false)] public string VideoStill {
        get { return videoStill; }
        set { if (value == videoStill) return; videoStill = string.IsNullOrEmpty(value) ? null : value; Raise("VideoStill"); }
    }
    public string VideoStillPath {
        get {
            if (string.IsNullOrEmpty(videoStill) || Store.PictureDir == null) return null;
            string p = Path.Combine(Store.PictureDir, videoStill);
            return File.Exists(p) ? p : null;
        }
    }
    public bool HasSound { get { return !string.IsNullOrEmpty(sound); } }
    /// <summary>The clip is a video (shown full screen on quiz night), not just a sound.</summary>
    public bool HasVideo { get { return HasSound && IsVideoFile(sound); } }
    public bool HasAudio { get { return HasSound && !HasVideo; } }
    public string SoundPath {
        get {
            if (string.IsNullOrEmpty(sound) || Store.SoundDir == null) return null;
            string p = Path.Combine(Store.SoundDir, sound);
            return File.Exists(p) ? p : null;
        }
    }
    public static string Clock(double seconds) {
        int s = (int)Math.Round(seconds);
        return (s / 60) + ":" + (s % 60).ToString("00");
    }
    public string SoundLabel {
        get {
            if (!HasSound) return "";
            return (soundName ?? (HasVideo ? "Video clip" : "Sound clip")) + ", from " + Clock(soundStart) + (soundLength > 0 ? " for " + soundLength + " seconds" : " to the end");
        }
    }

    // Shown in the lists, not saved.
    public int Number { get { return number; } set { if (value == number) return; number = value; Raise("Number"); } }
    public string Warning {
        get { return warning; }
        set { if (value == warning) return; warning = value; Raise("Warning"); Raise("HasWarning"); }
    }
    public bool HasWarning { get { return !string.IsNullOrEmpty(warning); } }
    public bool HasPicture { get { return !string.IsNullOrEmpty(picture); } }
    public bool NoAnswer { get { return string.IsNullOrWhiteSpace(answer); } }
    public string PicturePath {
        get {
            if (string.IsNullOrEmpty(picture) || Store.PictureDir == null) return null;
            string p = Path.Combine(Store.PictureDir, picture);
            return File.Exists(p) ? p : null;
        }
    }
    public string Line {
        get {
            string t = (text ?? "").Trim();
            if (t.Length == 0) return HasPicture ? "(picture question)" : HasVideo ? "(video question)" : HasSound ? "(sound question)" : "(new question)";
            return Regex.Replace(t, @"\s*\r?\n\s*", "  ");
        }
    }
    public string AnswerLine { get { return NoAnswer ? "No answer yet" : Regex.Replace(answer.Trim(), @"\s*\r?\n\s*", "  "); } }
    public string PointsLabel { get { return points == 1 ? "" : (points + " pts"); } }
    public object Tag { get; set; }     // used while importing

    public Question Copy() {
        Question q = new Question();
        q.Text = Text; q.Answer = Answer; q.Points = Points; q.Picture = Picture; q.Notes = Notes;
        q.Sound = Sound; q.SoundName = SoundName; q.SoundStart = SoundStart; q.SoundLength = SoundLength; q.VideoStill = VideoStill;
        return q;
    }
}

[DataContract]
public class Round : Bindable {
    string id, name;
    int number;
    ObservableCollection<Question> questions;

    public Round() { id = Store.NewId(); questions = new ObservableCollection<Question>(); }

    [DataMember(Order = 1)] public string Id { get { return id; } set { id = value; } }
    [DataMember(Order = 2)] public string Name {
        get { return name ?? ""; }
        set { if (value == name) return; name = value; Raise("Name"); Raise("Title"); }
    }
    [DataMember(Order = 3)] public ObservableCollection<Question> Questions {
        get { if (questions == null) questions = new ObservableCollection<Question>(); return questions; }
        set { questions = value; }
    }

    public int Number { get { return number; } set { if (value == number) return; number = value; Raise("Number"); Raise("Title"); } }
    public string Title { get { return "Round " + number + (string.IsNullOrWhiteSpace(name) ? "" : ": " + name.Trim()); } }
    public int MaxPoints { get { return Questions.Sum(q => q.Points); } }
    public int PictureCount { get { return Questions.Count(q => q.HasPicture); } }
    public bool AllPictures { get { return Questions.Count > 0 && Questions.All(q => q.HasPicture); } }
    public string Summary {
        get {
            int n = Questions.Count;
            string s = n + (n == 1 ? " question" : " questions");
            int p = PictureCount;
            if (p > 0) s += (p == n ? ", all pictures" : ", " + p + (p == 1 ? " picture" : " pictures"));
            int so = Questions.Count(q => q.HasAudio);
            if (so > 0) s += (so == n ? ", all songs" : ", " + so + (so == 1 ? " song" : " songs"));
            int vi = Questions.Count(q => q.HasVideo);
            if (vi > 0) s += (vi == n ? ", all videos" : ", " + vi + (vi == 1 ? " video" : " videos"));
            int pts = MaxPoints;
            if (pts != n) s += ", " + pts + " points";
            return s;
        }
    }
    public void Refresh() {
        for (int i = 0; i < Questions.Count; i++) Questions[i].Number = i + 1;
        Raise("Summary");
    }
}

[DataContract]
public class Score {
    [DataMember(Order = 1)] public string Team { get; set; }
    [DataMember(Order = 2)] public string RoundId { get; set; }
    [DataMember(Order = 3)] public double Points { get; set; }
}

[DataContract]
public class Quiz : Bindable {
    string id, title, date, teams, notes, modified;
    ObservableCollection<Round> rounds;
    List<Score> scores;
    bool quiet;

    public Quiz() { id = Store.NewId(); rounds = new ObservableCollection<Round>(); scores = new List<Score>(); }

    [DataMember(Order = 1)] public string Id { get { return id; } set { id = value; } }
    [DataMember(Order = 2)] public string Title {
        get { return title ?? ""; }
        set { if (value == title) return; title = value; Raise("Title"); Raise("Name"); }
    }
    /// <summary>The night it is (or was) held, yyyy-MM-dd, or empty.</summary>
    [DataMember(Order = 3)] public string Date {
        get { return date ?? ""; }
        set { if (value == date) return; date = value; Raise("Date"); Raise("Info"); }
    }
    /// <summary>Team names, one per line.</summary>
    [DataMember(Order = 4)] public string Teams {
        get { return teams ?? ""; }
        set { if (value == teams) return; teams = value; Raise("Teams"); }
    }
    [DataMember(Order = 5, EmitDefaultValue = false)] public string Notes {
        get { return notes; }
        set { if (value == notes) return; notes = value; Raise("Notes"); }
    }
    [DataMember(Order = 6)] public ObservableCollection<Round> Rounds {
        get { if (rounds == null) rounds = new ObservableCollection<Round>(); return rounds; }
        set { rounds = value; }
    }
    [DataMember(Order = 7)] public List<Score> Scores {
        get { if (scores == null) scores = new List<Score>(); return scores; }
        set { scores = value; }
    }
    [DataMember(Order = 8)] public string Modified { get { return modified ?? ""; } set { modified = value; } }

    public string FilePath { get; set; }
    public string Name { get { return string.IsNullOrWhiteSpace(title) ? "(no title yet)" : title.Trim(); } }
    public DateTime? When {
        get {
            DateTime d;
            if (DateTime.TryParseExact(Date, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d)) return d;
            return null;
        }
    }
    public string DateLabel { get { DateTime? d = When; return d.HasValue ? d.Value.ToString("d MMMM yyyy", CultureInfo.CurrentCulture) : ""; } }
    public string LongDate { get { DateTime? d = When; return d.HasValue ? d.Value.ToString("dddd d MMMM yyyy", CultureInfo.CurrentCulture) : ""; } }
    public int QuestionCount { get { return Rounds.Sum(r => r.Questions.Count); } }
    public string Info {
        get {
            int r = Rounds.Count, q = QuestionCount;
            string s = r + (r == 1 ? " round, " : " rounds, ") + q + (q == 1 ? " question" : " questions");
            string d = DateLabel;
            return d.Length > 0 ? d + "  \u00B7  " + s : s;
        }
    }
    public List<string> TeamList {
        get {
            List<string> l = new List<string>();
            foreach (string t in Regex.Split(Teams, @"\r?\n|,"))
                if (t.Trim().Length > 0 && !l.Contains(t.Trim(), StringComparer.OrdinalIgnoreCase)) l.Add(t.Trim());
            return l;
        }
    }

    public double GetScore(string team, string roundId) {
        foreach (Score s in Scores) if (string.Equals(s.Team, team, StringComparison.OrdinalIgnoreCase) && s.RoundId == roundId) return s.Points;
        return 0;
    }
    public bool HasScore(string team, string roundId) {
        foreach (Score s in Scores) if (string.Equals(s.Team, team, StringComparison.OrdinalIgnoreCase) && s.RoundId == roundId) return true;
        return false;
    }
    public void SetScore(string team, string roundId, double? points) {
        Scores.RemoveAll(s => string.Equals(s.Team, team, StringComparison.OrdinalIgnoreCase) && s.RoundId == roundId);
        if (points.HasValue) Scores.Add(new Score { Team = team, RoundId = roundId, Points = points.Value });
    }
    /// <summary>A team's total up to and including the given round (all rounds when null).</summary>
    public double Total(string team, string uptoRoundId) {
        double t = 0;
        foreach (Round r in Rounds) {
            t += GetScore(team, r.Id);
            if (r.Id == uptoRoundId) break;
        }
        return t;
    }

    // ---- Change tracking: anything that is saved raises Changed, so the app can save it ----
    public event EventHandler Changed;
    static readonly HashSet<string> Shown = new HashSet<string> {
        "Number", "Warning", "HasWarning", "Title", "Summary", "Line", "AnswerLine", "NoAnswer", "PointsLabel", "PicturePath", "HasPicture", "Name", "Info"
    };
    public void Touch() { if (quiet) return; EventHandler h = Changed; if (h != null) h(this, EventArgs.Empty); }
    void OnQuestion(object s, PropertyChangedEventArgs e) {
        if (Shown.Contains(e.PropertyName)) return;
        foreach (Round r in Rounds) if (r.Questions.Contains((Question)s)) { r.Refresh(); break; }
        Touch();
    }
    void OnRound(object s, PropertyChangedEventArgs e) { if (!Shown.Contains(e.PropertyName)) Touch(); }
    void OnSelf(object s, PropertyChangedEventArgs e) {
        if (e.PropertyName == "Title" || e.PropertyName == "Date" || e.PropertyName == "Teams" || e.PropertyName == "Notes") Touch();
    }
    void OnQuestions(object s, NotifyCollectionChangedEventArgs e) {
        if (e.OldItems != null) foreach (Question q in e.OldItems) q.PropertyChanged -= OnQuestion;
        if (e.NewItems != null) foreach (Question q in e.NewItems) { q.PropertyChanged -= OnQuestion; q.PropertyChanged += OnQuestion; }
        Renumber();
        Touch();
    }
    void OnRounds(object s, NotifyCollectionChangedEventArgs e) {
        if (e.OldItems != null) foreach (Round r in e.OldItems) Unhook(r);
        if (e.NewItems != null) foreach (Round r in e.NewItems) Hook(r);
        Renumber();
        Touch();
    }
    void Hook(Round r) {
        Unhook(r);
        r.PropertyChanged += OnRound;
        r.Questions.CollectionChanged += OnQuestions;
        foreach (Question q in r.Questions) { q.PropertyChanged -= OnQuestion; q.PropertyChanged += OnQuestion; }
    }
    void Unhook(Round r) {
        r.PropertyChanged -= OnRound;
        r.Questions.CollectionChanged -= OnQuestions;
        foreach (Question q in r.Questions) q.PropertyChanged -= OnQuestion;
    }
    public void Track() {
        PropertyChanged -= OnSelf; PropertyChanged += OnSelf;
        Rounds.CollectionChanged -= OnRounds; Rounds.CollectionChanged += OnRounds;
        foreach (Round r in Rounds) Hook(r);
        Renumber();
    }
    public void Renumber() {
        for (int i = 0; i < Rounds.Count; i++) { Rounds[i].Number = i + 1; Rounds[i].Refresh(); }
        Raise("Info");
    }
    /// <summary>Runs an action without raising Changed for each step (one Changed at the end).</summary>
    public void Batch(Action a) {
        quiet = true;
        try { a(); } finally { quiet = false; }
        Renumber();
        Touch();
    }
    public void Fix() {
        if (string.IsNullOrEmpty(id)) id = Store.NewId();
        foreach (Round r in Rounds) {
            if (string.IsNullOrEmpty(r.Id)) r.Id = Store.NewId();
            foreach (Question q in r.Questions) if (string.IsNullOrEmpty(q.Id)) q.Id = Store.NewId();
        }
    }

    public Quiz Copy(string newTitle) {
        Quiz c = new Quiz();
        c.Title = newTitle; c.Teams = Teams; c.Notes = Notes;
        foreach (Round r in Rounds) {
            Round nr = new Round(); nr.Name = r.Name;
            foreach (Question q in r.Questions) nr.Questions.Add(q.Copy());
            c.Rounds.Add(nr);
        }
        return c;
    }
}

// ---------------------------------------------------------------------------
//  Saving and loading, pictures, and questions used before
// ---------------------------------------------------------------------------
public static class Store {
    public static string QuizDir;
    public static string PictureDir;
    public static string SoundDir;
    static readonly string[] PictureTypes = { ".jpg", ".jpeg", ".png", ".gif", ".bmp" };
    static readonly string[] SoundTypes = { ".mp3", ".m4a", ".wav", ".wma", ".aac", ".flac" };

    public static bool IsSound(string path) {
        return SoundTypes.Contains((Path.GetExtension(path) ?? "").ToLowerInvariant());
    }
    public static bool IsVideo(string path) { return Question.IsVideoFile(path); }
    /// <summary>A sound or a video: anything that can be a question's clip.</summary>
    public static bool IsClip(string path) { return IsSound(path) || IsVideo(path); }
    /// <summary>Videos a Chromecast plays as they are (others need converting to MP4 first).</summary>
    public static bool IsCastableVideo(string path) {
        string e = (Path.GetExtension(path) ?? "").ToLowerInvariant();
        return e == ".mp4" || e == ".m4v" || e == ".webm";
    }

    [System.Runtime.InteropServices.ComImport, System.Runtime.InteropServices.Guid("bcc18b79-ba16-442f-80c4-8a59c30c463b"),
     System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)]
    interface IShellItemImageFactory { [System.Runtime.InteropServices.PreserveSig] int GetImage(ThumbSize size, int flags, out IntPtr bitmap); }
    [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)] struct ThumbSize { public int cx, cy; }
    [System.Runtime.InteropServices.DllImport("shell32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode, PreserveSig = false)]
    static extern void SHCreateItemFromParsingName(string path, IntPtr bindCtx, [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.LPStruct)] Guid riid,
        [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Interface)] out IShellItemImageFactory item);
    [System.Runtime.InteropServices.DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr h);

    /// <summary>A still from a video (Windows' own thumbnail of it) saved in the pictures folder, or null.</summary>
    public static string AddVideoStill(string videoPath) {
        IntPtr hbm = IntPtr.Zero;
        try {
            IShellItemImageFactory f;
            SHCreateItemFromParsingName(Path.GetFullPath(videoPath), IntPtr.Zero, new Guid("bcc18b79-ba16-442f-80c4-8a59c30c463b"), out f);
            ThumbSize size = new ThumbSize { cx = 640, cy = 640 };
            if (f.GetImage(size, 0x8 | 0x1, out hbm) != 0 || hbm == IntPtr.Zero) return null;   // thumbnail only, bigger size is fine
            using (System.Drawing.Bitmap b = System.Drawing.Image.FromHbitmap(hbm))
            using (MemoryStream ms = new MemoryStream()) {
                if (b.Width < 16 || b.Height < 16) return null;
                b.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                return AddPicture(ms.ToArray(), ".jpg");
            }
        } catch { return null; }   // no still from Windows for this video: the question just has no picture
        finally { if (hbm != IntPtr.Zero) DeleteObject(hbm); }
    }

    /// <summary>Copies a song, sound or video into the app's sounds folder (named by its contents, so it's kept once).</summary>
    public static string AddSound(string sourcePath) {
        string ext = (Path.GetExtension(sourcePath) ?? "").ToLowerInvariant();
        if (!IsClip(sourcePath)) throw new InvalidOperationException("Only .mp3, .m4a, .wav, .wma, .aac and .flac sounds, or .mp4, .m4v, .mov, .wmv, .avi, .mkv and .webm videos, can be used.");
        string hash;
        using (FileStream fs = File.OpenRead(sourcePath))
        using (SHA1 sha = SHA1.Create()) hash = BitConverter.ToString(sha.ComputeHash(fs)).Replace("-", "").Substring(0, 20).ToLowerInvariant();
        Directory.CreateDirectory(SoundDir);
        string dest = Path.Combine(SoundDir, hash + ext);
        if (!File.Exists(dest)) File.Copy(sourcePath, dest);
        return hash + ext;
    }

    /// <summary>A song's artist and title from its tags (ID3v2.2 to 2.4, then ID3v1), or nulls.</summary>
    public static string[] SongTags(string path) {
        string artist = null, title = null;
        try {
            using (FileStream fs = File.OpenRead(path)) {
                byte[] h = new byte[10];
                if (fs.Read(h, 0, 10) == 10 && h[0] == (byte)'I' && h[1] == (byte)'D' && h[2] == (byte)'3') {
                    int ver = h[3];
                    int size = (h[6] << 21) | (h[7] << 14) | (h[8] << 7) | h[9];
                    byte[] tag = new byte[Math.Min(size, 4 * 1024 * 1024)];
                    int got = fs.Read(tag, 0, tag.Length);
                    int pos = 0;
                    if ((h[5] & 0x40) != 0 && ver >= 3 && got > 4) {   // extended header
                        int ext = ver == 4 ? ((tag[0] << 21) | (tag[1] << 14) | (tag[2] << 7) | tag[3]) : ((tag[0] << 24) | (tag[1] << 16) | (tag[2] << 8) | tag[3]) + 4;
                        pos = Math.Max(0, ext);
                    }
                    int idLen = ver == 2 ? 3 : 4, hdr = ver == 2 ? 6 : 10;
                    while (pos + hdr < got && (artist == null || title == null)) {
                        string id = Encoding.ASCII.GetString(tag, pos, idLen);
                        if (id[0] == '\0') break;
                        int fsz = ver == 2 ? (tag[pos + 3] << 16) | (tag[pos + 4] << 8) | tag[pos + 5]
                                : ver == 4 ? (tag[pos + 4] << 21) | (tag[pos + 5] << 14) | (tag[pos + 6] << 7) | tag[pos + 7]
                                : (tag[pos + 4] << 24) | (tag[pos + 5] << 16) | (tag[pos + 6] << 8) | tag[pos + 7];
                        if (fsz <= 0 || pos + hdr + fsz > got) break;
                        if (id == "TIT2" || id == "TT2") title = Text(tag, pos + hdr, fsz);
                        else if (id == "TPE1" || id == "TP1") artist = Text(tag, pos + hdr, fsz);
                        pos += hdr + fsz;
                    }
                }
                if ((artist == null || title == null) && fs.Length > 128) {
                    byte[] v1 = new byte[128];
                    fs.Seek(-128, SeekOrigin.End);
                    if (fs.Read(v1, 0, 128) == 128 && v1[0] == (byte)'T' && v1[1] == (byte)'A' && v1[2] == (byte)'G') {
                        Encoding latin = Encoding.GetEncoding(28591);
                        if (title == null) title = latin.GetString(v1, 3, 30).TrimEnd('\0', ' ');
                        if (artist == null) artist = latin.GetString(v1, 33, 30).TrimEnd('\0', ' ');
                    }
                }
            }
        } catch { /* tags can't be read: no artist or title from them */ }
        if (artist != null && artist.Trim().Length == 0) artist = null;
        if (title != null && title.Trim().Length == 0) title = null;
        return new[] { artist == null ? null : artist.Trim(), title == null ? null : title.Trim() };
    }

    static string Text(byte[] b, int at, int len) {
        if (len < 2) return null;
        int enc = b[at];
        Encoding e = enc == 0 ? Encoding.GetEncoding(28591) : enc == 1 ? Encoding.Unicode : enc == 2 ? Encoding.BigEndianUnicode : Encoding.UTF8;
        int start = at + 1, n = len - 1;
        if (enc == 1 && n >= 2) {
            if (b[start] == 0xFE && b[start + 1] == 0xFF) e = Encoding.BigEndianUnicode;
            if ((b[start] == 0xFF && b[start + 1] == 0xFE) || (b[start] == 0xFE && b[start + 1] == 0xFF)) { start += 2; n -= 2; }
        }
        string s = e.GetString(b, start, Math.Max(0, n));
        int z = s.IndexOf('\0');
        if (z >= 0) s = s.Substring(0, z);
        return s.Trim();
    }

    public static string NewId() { return Guid.NewGuid().ToString("N").Substring(0, 12); }

    public static Quiz Load(string path) {
        using (FileStream fs = File.OpenRead(path)) {
            DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(Quiz));
            Quiz q = (Quiz)ser.ReadObject(fs);
            q.FilePath = path;
            q.Fix();
            q.Track();
            return q;
        }
    }

    public static List<Quiz> LoadAll(List<string> problems) {
        List<Quiz> list = new List<Quiz>();
        if (QuizDir == null || !Directory.Exists(QuizDir)) return list;
        foreach (string f in Directory.GetFiles(QuizDir, "*.json")) {
            try { list.Add(Load(f)); }
            catch (Exception e) { if (problems != null) problems.Add(Path.GetFileName(f) + ": " + e.Message); }
        }
        return list.OrderByDescending(q => q.Date).ThenBy(q => q.Name, StringComparer.CurrentCultureIgnoreCase).ToList();
    }

    public static void Save(Quiz q) {
        if (string.IsNullOrEmpty(q.FilePath)) q.FilePath = Path.Combine(QuizDir, q.Id + ".json");
        q.Modified = DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
        string tmp = q.FilePath + ".tmp";
        using (FileStream fs = File.Create(tmp)) {
            using (var w = JsonReaderWriterFactory.CreateJsonWriter(fs, new UTF8Encoding(false), false, true, "  ")) {
                new DataContractJsonSerializer(typeof(Quiz)).WriteObject(w, q);
                w.Flush();
            }
        }
        if (File.Exists(q.FilePath)) File.Replace(tmp, q.FilePath, null);
        else File.Move(tmp, q.FilePath);
    }

    public static bool IsPicture(string path) {
        return PictureTypes.Contains((Path.GetExtension(path) ?? "").ToLowerInvariant());
    }

    /// <summary>Copies a picture into the app's pictures folder (named by its contents, so the same picture is kept once).</summary>
    public static string AddPicture(string sourcePath) {
        return AddPicture(File.ReadAllBytes(sourcePath), Path.GetExtension(sourcePath));
    }
    public static string AddPicture(byte[] bytes, string ext) {
        ext = (ext ?? ".png").ToLowerInvariant();
        if (ext == ".jpeg") ext = ".jpg";
        if (!PictureTypes.Contains(ext)) throw new InvalidOperationException("Only .jpg, .png, .gif and .bmp pictures can be used.");
        string hash;
        using (SHA1 sha = SHA1.Create()) hash = BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "").Substring(0, 20).ToLowerInvariant();
        string name = hash + ext;
        Directory.CreateDirectory(PictureDir);
        string dest = Path.Combine(PictureDir, name);
        if (!File.Exists(dest)) File.WriteAllBytes(dest, bytes);
        return name;
    }

    /// <summary>What makes two questions the same: their words (and their picture, if they have one).</summary>
    public static string Key(Question q) {
        string k = Normal(q.Text);
        if (q.HasSound) k += "|s:" + q.Sound;
        if (q.HasPicture) return k + "|" + q.Picture;
        if (q.HasSound) return k;
        return k.Length < 4 ? "" : k;
    }

    /// <summary>A question's words for comparing: small letters and digits only.</summary>
    public static string Normal(string s) {
        if (string.IsNullOrEmpty(s)) return "";
        StringBuilder b = new StringBuilder();
        bool space = false;
        foreach (char ch in s.ToLowerInvariant().Normalize(NormalizationForm.FormD)) {
            if (CharUnicodeInfo.GetUnicodeCategory(ch) == UnicodeCategory.NonSpacingMark) continue;
            if (char.IsLetterOrDigit(ch)) { if (space && b.Length > 0) b.Append(' '); b.Append(ch); space = false; }
            else space = true;
        }
        return b.ToString();
    }

    /// <summary>
    /// Marks the questions of a quiz that are asked twice in it, or were asked in another quiz
    /// within the last so many months of this quiz's night (today when it has no date).
    /// </summary>
    public static void MarkRepeats(Quiz quiz, IEnumerable<Quiz> all, int months) {
        DateTime when = quiz.When ?? DateTime.Today;
        Dictionary<string, List<string>> inThis = new Dictionary<string, List<string>>();
        foreach (Round r in quiz.Rounds)
            foreach (Question q in r.Questions) {
                string k = Key(q);
                if (k.Length == 0) continue;
                List<string> l;
                if (!inThis.TryGetValue(k, out l)) { l = new List<string>(); inThis[k] = l; }
                l.Add("round " + r.Number + " question " + q.Number);
            }
        Dictionary<string, string> elsewhere = new Dictionary<string, string>();
        Dictionary<string, DateTime> elsewhereWhen = new Dictionary<string, DateTime>();
        foreach (Quiz other in all) {
            if (other == quiz || other.Id == quiz.Id) continue;
            DateTime? ow = other.When;
            DateTime o = ow ?? DateTime.MinValue;
            bool recent = months <= 0 || (ow.HasValue && Math.Abs((when - o).TotalDays) <= months * 30.44);
            if (!recent) continue;
            foreach (Round r in other.Rounds)
                foreach (Question q in r.Questions) {
                    string k = Key(q);
                    if (k.Length == 0 || !inThis.ContainsKey(k)) continue;
                    DateTime seen;
                    if (elsewhereWhen.TryGetValue(k, out seen) && seen >= o) continue;
                    elsewhereWhen[k] = o;
                    elsewhere[k] = "Also in \"" + other.Name + "\"" + (ow.HasValue ? " (" + o.ToString("MMM yyyy", CultureInfo.CurrentCulture) + ")" : "");
                }
        }
        foreach (Round r in quiz.Rounds)
            foreach (Question q in r.Questions) {
                string k = Key(q);
                string w = null;
                List<string> l;
                if (k.Length > 0 && inThis.TryGetValue(k, out l) && l.Count > 1) {
                    string me = "round " + r.Number + " question " + q.Number;
                    w = "Asked twice in this quiz (" + string.Join(", ", l.Where(x => x != me)) + ")";
                }
                string e;
                if (w == null && k.Length > 0 && elsewhere.TryGetValue(k, out e)) w = e;
                q.Warning = w;
            }
    }

    /// <summary>The most recent night each question was asked, across all quizzes (by its words).</summary>
    public static Dictionary<string, DateTime> LastAsked(IEnumerable<Quiz> all) {
        Dictionary<string, DateTime> d = new Dictionary<string, DateTime>();
        foreach (Quiz qz in all) {
            DateTime w = qz.When ?? DateTime.MinValue;
            foreach (Round r in qz.Rounds)
                foreach (Question q in r.Questions) {
                    string k = Key(q);
                    if (k.Length == 0) continue;
                    DateTime old;
                    if (!d.TryGetValue(k, out old) || w > old) d[k] = w;
                }
        }
        return d;
    }
}

// ---------------------------------------------------------------------------
//  A row in the question bank
// ---------------------------------------------------------------------------
public class BankItem {
    public Question Question { get; set; }
    public Quiz Quiz { get; set; }
    public Round Round { get; set; }
    public string Key { get; set; }
    public DateTime LastAsked { get; set; }
    public string Line { get { return Question.Line; } }
    public string AnswerLine { get { return Question.AnswerLine; } }
    public string From {
        get {
            string s = Quiz.Name + "  \u00B7  " + Round.Title;
            if (Quiz.When.HasValue) s += "  \u00B7  " + Quiz.When.Value.ToString("MMM yyyy", CultureInfo.CurrentCulture);
            return s;
        }
    }
    public string Search { get; set; }
    public bool HasPicture { get { return Question.HasPicture; } }
    public string PicturePath { get { return Question.PicturePath; } }

    public static List<BankItem> Build(IEnumerable<Quiz> all) {
        Dictionary<string, DateTime> last = Store.LastAsked(all);
        List<BankItem> list = new List<BankItem>();
        HashSet<string> seen = new HashSet<string>();
        // Newest quizzes first, and each question once (the newest copy of it).
        foreach (Quiz qz in all.OrderByDescending(q => q.Date))
            foreach (Round r in qz.Rounds)
                foreach (Question q in r.Questions) {
                    string k = Store.Key(q);
                    if (k.Length == 0 && Store.Normal(q.Text).Length == 0) continue;
                    if (k.Length == 0) k = Store.Normal(q.Text);
                    if (!seen.Add(k)) continue;
                    DateTime l;
                    last.TryGetValue(k, out l);
                    list.Add(new BankItem {
                        Question = q, Quiz = qz, Round = r, Key = k, LastAsked = l,
                        Search = Store.Normal(q.Text + " " + q.Answer + " " + qz.Title + " " + r.Name)
                    });
                }
        return list;
    }
}

// ---------------------------------------------------------------------------
//  Word documents (.docx), written directly, so Word isn't needed to make them
// ---------------------------------------------------------------------------
public class Docx {
    const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    readonly StringBuilder body = new StringBuilder();
    readonly List<KeyValuePair<string, byte[]>> media = new List<KeyValuePair<string, byte[]>>();
    readonly Dictionary<string, string> mediaByFile = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    int nextId = 1;

    public string Accent = "2E3F8F";
    public string Soft = "6B7280";
    public int FontSize = 12;          // points
    public bool Landscape;
    public bool Letter;                // US Letter instead of A4
    public string Footer = "";

    public int PageWidth { get { int w = Letter ? 12240 : 11906, h = Letter ? 15840 : 16838; return Landscape ? h : w; } }
    public int PageHeight { get { int w = Letter ? 12240 : 11906, h = Letter ? 15840 : 16838; return Landscape ? w : h; } }
    public const int Margin = 1134;    // 2 cm
    public int TextWidth { get { return PageWidth - 2 * Margin; } }

    public static string Esc(string s) {
        if (s == null) return "";
        StringBuilder b = new StringBuilder(s.Length);
        foreach (char c in s) {
            if (c == '&') b.Append("&amp;"); else if (c == '<') b.Append("&lt;"); else if (c == '>') b.Append("&gt;");
            else if (c == '"') b.Append("&quot;");
            else if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') continue;
            else b.Append(c);
        }
        return b.ToString();
    }

    /// <summary>A run of text. Line breaks in the text become line breaks in Word.</summary>
    public string Run(string text, bool bold = false, bool italic = false, double size = 0, string color = null) {
        StringBuilder rpr = new StringBuilder();
        if (bold) rpr.Append("<w:b/>");
        if (italic) rpr.Append("<w:i/>");
        if (color != null) rpr.Append("<w:color w:val=\"" + color + "\"/>");
        if (size > 0) { int hp = (int)Math.Round(size * 2); rpr.Append("<w:sz w:val=\"" + hp + "\"/><w:szCs w:val=\"" + hp + "\"/>"); }
        string pr = rpr.Length > 0 ? "<w:rPr>" + rpr + "</w:rPr>" : "";
        StringBuilder r = new StringBuilder();
        string[] lines = (text ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        for (int i = 0; i < lines.Length; i++) {
            if (i > 0) r.Append("<w:br/>");
            string[] tabs = lines[i].Split('\t');
            for (int j = 0; j < tabs.Length; j++) {
                if (j > 0) r.Append("<w:tab/>");
                if (tabs[j].Length > 0) r.Append("<w:t xml:space=\"preserve\">" + Esc(tabs[j]) + "</w:t>");
            }
        }
        return "<w:r>" + pr + r + "</w:r>";
    }
    public string Tab() { return "<w:r><w:tab/></w:r>"; }

    /// <summary>A paragraph. style: a style id (Title, Subtitle, Heading1, Heading2) or null.</summary>
    public string Para(string runs, string style = null, string align = null, bool keepNext = false, bool pageBreakBefore = false,
                       int indentLeft = 0, int hanging = 0, int before = -1, int after = -1, string tabs = null, bool keepLines = false) {
        StringBuilder p = new StringBuilder();
        if (style != null) p.Append("<w:pStyle w:val=\"" + style + "\"/>");
        if (keepNext) p.Append("<w:keepNext/>");
        if (keepLines) p.Append("<w:keepLines/>");
        if (pageBreakBefore) p.Append("<w:pageBreakBefore/>");
        if (tabs != null) p.Append("<w:tabs>" + tabs + "</w:tabs>");
        if (before >= 0 || after >= 0)
            p.Append("<w:spacing" + (before >= 0 ? " w:before=\"" + before + "\"" : "") + (after >= 0 ? " w:after=\"" + after + "\"" : "") + "/>");
        if (indentLeft > 0 || hanging > 0)
            p.Append("<w:ind w:left=\"" + indentLeft + "\"" + (hanging > 0 ? " w:hanging=\"" + hanging + "\"" : "") + "/>");
        if (align != null) p.Append("<w:jc w:val=\"" + align + "\"/>");
        return "<w:p>" + (p.Length > 0 ? "<w:pPr>" + p + "</w:pPr>" : "") + runs + "</w:p>";
    }

    /// <summary>A right-aligned tab stop at the given place with a line of underscores up to it (for writing on).</summary>
    public string LineTab(int pos) { return "<w:tab w:val=\"right\" w:leader=\"underscore\" w:pos=\"" + pos + "\"/>"; }

    public void Add(string xml) { body.Append(xml); }
    public void PageBreak() { body.Append("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>"); }

    /// <summary>A picture run, fitted inside maxW x maxH (twips). Empty when the file isn't there.</summary>
    public string Picture(string path, int maxW, int maxH) {
        if (string.IsNullOrEmpty(path) || !File.Exists(path)) return "";
        int pw, ph;
        try {
            using (FileStream fs = File.OpenRead(path))
            using (System.Drawing.Image img = System.Drawing.Image.FromStream(fs, false, false)) { pw = img.Width; ph = img.Height; }
        } catch { return ""; }   // a picture that can't be read is left off the sheet
        if (pw <= 0 || ph <= 0) return "";
        double scale = Math.Min((double)maxW / pw, (double)maxH / ph);
        long cx = (long)(pw * scale * 635), cy = (long)(ph * scale * 635);   // twips to EMU
        string rid;
        if (!mediaByFile.TryGetValue(path, out rid)) {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".jpeg") ext = ".jpg";
            rid = "rIdImg" + (media.Count + 1);
            media.Add(new KeyValuePair<string, byte[]>("image" + (media.Count + 1) + ext, File.ReadAllBytes(path)));
            mediaByFile[path] = rid;
        }
        int id = nextId++;
        return "<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"" + cx + "\" cy=\"" + cy + "\"/>" +
               "<wp:docPr id=\"" + id + "\" name=\"Picture " + id + "\"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>" +
               "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic>" +
               "<pic:nvPicPr><pic:cNvPr id=\"" + id + "\" name=\"Picture " + id + "\"/><pic:cNvPicPr/></pic:nvPicPr>" +
               "<pic:blipFill><a:blip r:embed=\"" + rid + "\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
               "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy + "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:ln w=\"6350\"><a:solidFill><a:srgbClr val=\"BFBFBF\"/></a:solidFill></a:ln></pic:spPr>" +
               "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
    }

    /// <summary>A table. cells[row][col] hold paragraph XML. widths in twips.</summary>
    public string Table(List<string[]> cells, int[] widths, bool borders, bool headerRow = false, int rowHeight = 0, string headerFill = null, string valign = "center") {
        // The order of the elements matters to Word.
        StringBuilder t = new StringBuilder("<w:tbl><w:tblPr><w:tblW w:w=\"" + widths.Sum() + "\" w:type=\"dxa\"/>");
        string b = borders ? "single" : "nil";
        string col = borders ? " w:sz=\"6\" w:space=\"0\" w:color=\"9CA3AF\"" : "";
        t.Append("<w:tblBorders><w:top w:val=\"" + b + "\"" + col + "/><w:left w:val=\"" + b + "\"" + col + "/><w:bottom w:val=\"" + b + "\"" + col +
                 "/><w:right w:val=\"" + b + "\"" + col + "/><w:insideH w:val=\"" + b + "\"" + col + "/><w:insideV w:val=\"" + b + "\"" + col + "/></w:tblBorders>");
        t.Append("<w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:top w:w=\"60\" w:type=\"dxa\"/><w:left w:w=\"100\" w:type=\"dxa\"/><w:bottom w:w=\"60\" w:type=\"dxa\"/><w:right w:w=\"100\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>");
        foreach (int w in widths) t.Append("<w:gridCol w:w=\"" + w + "\"/>");
        t.Append("</w:tblGrid>");
        for (int r = 0; r < cells.Count; r++) {
            t.Append("<w:tr><w:trPr><w:cantSplit/>");
            if (headerRow && r == 0) t.Append("<w:tblHeader/>");
            if (rowHeight > 0 && !(headerRow && r == 0)) t.Append("<w:trHeight w:val=\"" + rowHeight + "\" w:hRule=\"atLeast\"/>");
            t.Append("</w:trPr>");
            for (int c = 0; c < widths.Length; c++) {
                string x = c < cells[r].Length && !string.IsNullOrEmpty(cells[r][c]) ? cells[r][c] : "<w:p/>";
                t.Append("<w:tc><w:tcPr><w:tcW w:w=\"" + widths[c] + "\" w:type=\"dxa\"/>");
                if (headerRow && r == 0 && headerFill != null) t.Append("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"" + headerFill + "\"/>");
                t.Append("<w:vAlign w:val=\"" + (headerRow && r == 0 ? "bottom" : valign) + "\"/></w:tcPr>" + x + "</w:tc>");
            }
            t.Append("</w:tr>");
        }
        t.Append("</w:tbl>");
        return t.ToString();
    }

    string Styles() {
        int hp = FontSize * 2;
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<w:styles xmlns:w=\"" + W + "\">" +
            "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\" w:eastAsia=\"Calibri\" w:cs=\"Calibri\"/>" +
            "<w:sz w:val=\"" + hp + "\"/><w:szCs w:val=\"" + hp + "\"/><w:lang w:val=\"en-GB\"/></w:rPr></w:rPrDefault>" +
            "<w:pPrDefault><w:pPr><w:spacing w:after=\"80\" w:line=\"264\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>" +
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Title\"><w:name w:val=\"Title\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
            "<w:pPr><w:spacing w:after=\"40\"/></w:pPr><w:rPr><w:b/><w:color w:val=\"" + Accent + "\"/><w:sz w:val=\"56\"/><w:szCs w:val=\"56\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Subtitle\"><w:name w:val=\"Subtitle\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
            "<w:pPr><w:spacing w:after=\"240\"/></w:pPr><w:rPr><w:color w:val=\"" + Soft + "\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
            "<w:pPr><w:keepNext/><w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"" + Accent + "\"/></w:pBdr><w:spacing w:before=\"360\" w:after=\"60\"/><w:outlineLvl w:val=\"0\"/></w:pPr>" +
            "<w:rPr><w:b/><w:color w:val=\"" + Accent + "\"/><w:sz w:val=\"36\"/><w:szCs w:val=\"36\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Heading2\"><w:name w:val=\"heading 2\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
            "<w:pPr><w:keepNext/><w:spacing w:before=\"200\" w:after=\"60\"/><w:outlineLvl w:val=\"1\"/></w:pPr>" +
            "<w:rPr><w:b/><w:color w:val=\"" + Accent + "\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Footer\"><w:name w:val=\"footer\"/><w:basedOn w:val=\"Normal\"/>" +
            "<w:rPr><w:color w:val=\"" + Soft + "\"/><w:sz w:val=\"18\"/><w:szCs w:val=\"18\"/></w:rPr></w:style>" +
            "</w:styles>";
    }

    public void Save(string path) {
        string ns = "xmlns:w=\"" + W + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                    "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
                    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                    "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"";
        string sect = "<w:sectPr><w:footerReference w:type=\"default\" r:id=\"rIdFooter\"/><w:pgSz w:w=\"" + PageWidth + "\" w:h=\"" + PageHeight + "\"" +
                      (Landscape ? " w:orient=\"landscape\"" : "") + "/><w:pgMar w:top=\"" + Margin + "\" w:right=\"" + Margin + "\" w:bottom=\"" + Margin +
                      "\" w:left=\"" + Margin + "\" w:header=\"567\" w:footer=\"567\" w:gutter=\"0\"/></w:sectPr>";
        string doc = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document " + ns + "><w:body>" + body + sect + "</w:body></w:document>";
        string footer = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:ftr " + ns + "><w:p><w:pPr><w:pStyle w:val=\"Footer\"/><w:jc w:val=\"center\"/></w:pPr>" +
                        Run((Footer.Length > 0 ? Footer + "   \u00B7   " : "") + "Page ") +
                        "<w:fldSimple w:instr=\" PAGE \"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>";
        StringBuilder rels = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        rels.Append("<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
        rels.Append("<Relationship Id=\"rIdFooter\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer\" Target=\"footer1.xml\"/>");
        for (int i = 0; i < media.Count; i++)
            rels.Append("<Relationship Id=\"rIdImg" + (i + 1) + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/" + media[i].Key + "\"/>");
        rels.Append("</Relationships>");
        string types = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
            "<Default Extension=\"png\" ContentType=\"image/png\"/><Default Extension=\"jpg\" ContentType=\"image/jpeg\"/><Default Extension=\"gif\" ContentType=\"image/gif\"/><Default Extension=\"bmp\" ContentType=\"image/bmp\"/>" +
            "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
            "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" +
            "<Override PartName=\"/word/footer1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml\"/>" +
            "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/></Types>";
        string root = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
            "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/></Relationships>";
        string now = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
        string core = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" " +
            "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">" +
            "<dc:title>" + Esc(Footer) + "</dc:title><dc:creator>Quiz Maker</dc:creator>" +
            "<dcterms:created xsi:type=\"dcterms:W3CDTF\">" + now + "</dcterms:created><dcterms:modified xsi:type=\"dcterms:W3CDTF\">" + now + "</dcterms:modified></cp:coreProperties>";

        string tmp = path + ".tmp";
        using (FileStream fs = File.Create(tmp))
        using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create)) {
            Put(zip, "[Content_Types].xml", types);
            Put(zip, "_rels/.rels", root);
            Put(zip, "docProps/core.xml", core);
            Put(zip, "word/document.xml", doc);
            Put(zip, "word/styles.xml", Styles());
            Put(zip, "word/footer1.xml", footer);
            Put(zip, "word/_rels/document.xml.rels", rels.ToString());
            foreach (var m in media) {
                ZipArchiveEntry e = zip.CreateEntry("word/media/" + m.Key, CompressionLevel.NoCompression);
                using (Stream s = e.Open()) s.Write(m.Value, 0, m.Value.Length);
            }
        }
        if (File.Exists(path)) File.Delete(path);
        File.Move(tmp, path);
    }

    static void Put(ZipArchive zip, string name, string text) {
        ZipArchiveEntry e = zip.CreateEntry(name, CompressionLevel.Optimal);
        using (Stream s = e.Open()) { byte[] b = new UTF8Encoding(false).GetBytes(text); s.Write(b, 0, b.Length); }
    }
}

// ---------------------------------------------------------------------------
//  The sheets: questions (for reading out or handing round), answers (for the
//  quizmaster), team answer sheets and the score sheet
// ---------------------------------------------------------------------------
public class SheetOptions {
    public bool NewPagePerRound = true;
    public bool AnswerLines = true;
    public bool ShowPoints = true;
    public bool AnswersWithQuestions = true;
    public bool Letter;
    public int FontSize = 12;
}

public static class Sheets {
    static Docx New(Quiz q, SheetOptions o, string what) {
        Docx d = new Docx();
        d.FontSize = o.FontSize; d.Letter = o.Letter;
        d.Footer = q.Name + (what.Length > 0 ? "  \u00B7  " + what : "");
        return d;
    }

    static void Top(Docx d, Quiz q, string what, bool teamLine) {
        d.Add(d.Para(d.Run(q.Name), "Title"));
        string sub = what;
        if (q.LongDate.Length > 0) sub = (sub.Length > 0 ? sub + "  \u00B7  " : "") + q.LongDate;
        if (sub.Length > 0) d.Add(d.Para(d.Run(sub), "Subtitle"));
        if (teamLine) d.Add(d.Para(d.Run("Team name", true) + d.Tab(), null, null, false, false, 0, 0, 120, 240, d.LineTab(d.TextWidth)));
    }

    static void RoundHead(Docx d, Round r, bool newPage, bool first) {
        d.Add(d.Para(d.Run(r.Title), "Heading1", null, true, newPage && !first));
        d.Add(d.Para(d.Run(r.Summary, false, true, 0, d.Soft), null, null, true, false, 0, 0, 0, 160));
    }

    static string Pts(Docx d, Question q, SheetOptions o) {
        if (!o.ShowPoints || q.Points == 1) return "";
        return d.Run("   (" + q.Points + (q.Points == 1 ? " point)" : " points)"), false, true, 0, d.Soft);
    }

    /// <summary>The pictures of a round, two to a row, each with its number and (if wanted) a line to write on.</summary>
    static void PictureGrid(Docx d, Round r, SheetOptions o, bool showText, bool showAnswers) {
        int half = d.TextWidth / 2;
        List<string[]> rows = new List<string[]>();
        string[] row = null;
        foreach (Question q in r.Questions) {
            StringBuilder c = new StringBuilder();
            c.Append(d.Para(d.Picture(q.PicturePath, half - 400, 3800), null, "center", true, false, 0, 0, 60, 60));
            string label = d.Run(q.Number + ".", true) + (showText && q.Text.Trim().Length > 0 ? d.Run("  " + q.Text.Trim()) : "") + Pts(d, q, o);
            c.Append(d.Para(label, null, null, showAnswers || o.AnswerLines, false, 0, 0, 0, 40));
            if (showAnswers) c.Append(d.Para(d.Run(q.AnswerLine, true, false, 0, q.NoAnswer ? d.Soft : null), null, null, false, false, 0, 0, 0, 160));
            else if (o.AnswerLines) c.Append(d.Para(d.Tab(), null, null, false, false, 0, 0, 120, 200, d.LineTab(half - 200)));
            if (row == null) { row = new string[2]; row[0] = c.ToString(); }
            else { row[1] = c.ToString(); rows.Add(row); row = null; }
        }
        if (row != null) rows.Add(row);
        d.Add(d.Table(rows, new[] { half, half }, false, false, 0, null, "bottom"));
        d.Add(d.Para(""));
    }

    public static void QuestionSheet(Quiz quiz, SheetOptions o, string path) {
        Docx d = New(quiz, o, "Questions");
        Top(d, quiz, "Questions", o.AnswerLines);
        bool first = true;
        foreach (Round r in quiz.Rounds) {
            RoundHead(d, r, o.NewPagePerRound, first); first = false;
            if (r.AllPictures) { PictureGrid(d, r, o, true, false); continue; }
            foreach (Question q in r.Questions) {
                string still = !q.HasPicture && q.HasVideo ? q.VideoStillPath : null;
                bool more = q.HasPicture || still != null || o.AnswerLines;
                string cue = q.HasVideo ? "   (watch)" : q.HasSound ? "   (listen)" : "";
                d.Add(d.Para(d.Run(q.Number + ".", true) + d.Tab() + d.Run(q.Text.Trim()) + Pts(d, q, o) + (cue.Length > 0 ? d.Run(cue, false, true, 0, d.Soft) : ""), null, null, more, false, 567, 567, 120, 40, null, true));
                if (q.HasPicture) d.Add(d.Para(d.Picture(q.PicturePath, 5400, 3400), null, null, o.AnswerLines, false, 567, 0, 40, 40));
                else if (still != null) d.Add(d.Para(d.Picture(still, 3600, 2400), null, null, o.AnswerLines, false, 567, 0, 40, 40));
                if (o.AnswerLines) d.Add(d.Para(d.Run("Answer", false, false, 0, d.Soft) + d.Tab(), null, null, false, false, 567, 0, 160, 120, d.LineTab(d.TextWidth)));
            }
        }
        d.Save(path);
    }

    public static void AnswerSheet(Quiz quiz, SheetOptions o, string path) {
        Docx d = New(quiz, o, "Answers");
        Top(d, quiz, "Answers", false);
        bool first = true;
        foreach (Round r in quiz.Rounds) {
            RoundHead(d, r, o.NewPagePerRound, first); first = false;
            foreach (Question q in r.Questions) {
                string ans = d.Run(q.AnswerLine, true, false, 0, q.NoAnswer ? d.Soft : null);
                if (o.AnswersWithQuestions) {
                    string qText = q.Text.Trim().Length > 0 ? q.Text.Trim() : "(picture)";
                    d.Add(d.Para(d.Run(q.Number + ".", true) + d.Tab() + d.Run(qText, false, false, 0, d.Soft) + Pts(d, q, o), null, null, true, false, 567, 567, 100, 20, null, true));
                    string pic = q.HasPicture ? d.Picture(q.PicturePath, 1700, 1100) + d.Run("   ") : "";
                    d.Add(d.Para(pic + ans, null, null, q.Notes != null, false, 567, 0, 0, q.Notes != null ? 0 : 60));
                } else {
                    d.Add(d.Para(d.Run(q.Number + ".", true) + d.Tab() + ans + Pts(d, q, o), null, null, q.Notes != null, false, 567, 567, 60, q.Notes != null ? 0 : 40));
                }
                if (q.Notes != null) d.Add(d.Para(d.Run(q.Notes.Trim(), false, true, 0, d.Soft), null, null, false, false, 567, 0, 0, 60));
                if (q.HasSound) d.Add(d.Para(d.Run((q.HasVideo ? "Video clip: " : "Sound clip: ") + q.SoundLabel, false, true, 0, d.Soft), null, null, false, false, 567, 0, 0, 60));
            }
            d.Add(d.Para(d.Run("Round total: " + r.MaxPoints + (r.MaxPoints == 1 ? " point" : " points"), false, true, 0, d.Soft), null, "right", false, false, 0, 0, 120, 0));
        }
        d.Save(path);
    }

    /// <summary>What each team writes its answers on: numbered lines, with the pictures where there are any.</summary>
    public static void TeamSheet(Quiz quiz, SheetOptions o, string path) {
        Docx d = New(quiz, o, "Answer sheet");
        Top(d, quiz, "Answer sheet", true);
        SheetOptions lines = new SheetOptions { AnswerLines = true, ShowPoints = o.ShowPoints, FontSize = o.FontSize, Letter = o.Letter };
        bool first = true;
        foreach (Round r in quiz.Rounds) {
            RoundHead(d, r, o.NewPagePerRound, first); first = false;
            if (r.AllPictures) { PictureGrid(d, r, lines, false, false); continue; }
            foreach (Question q in r.Questions) {
                if (q.HasPicture) {
                    d.Add(d.Para(d.Run(q.Number + ".", true) + Pts(d, q, o), null, null, true, false, 567, 567, 160, 20));
                    d.Add(d.Para(d.Picture(q.PicturePath, 4200, 2600), null, null, true, false, 567, 0, 0, 0));
                    d.Add(d.Para(d.Tab(), null, null, false, false, 567, 0, 160, 120, d.LineTab(d.TextWidth)));
                } else {
                    // The first tab goes to the hanging indent, the second draws the line.
                    d.Add(d.Para(d.Run(q.Number + ".", true) + d.Tab() + Pts(d, q, o) + d.Tab(), null, null, false, false, 567, 567, 220, 120, d.LineTab(d.TextWidth)));
                }
            }
            int from = Math.Max(0, d.TextWidth - 4200);
            d.Add(d.Para(d.Run("Round score", true) + d.Tab(), null, null, false, false, from, 0, 280, 0, d.LineTab(d.TextWidth)));
        }
        d.Save(path);
    }

    public static void ScoreSheet(Quiz quiz, SheetOptions o, string path) {
        Docx d = New(quiz, o, "Scores");
        int n = quiz.Rounds.Count;
        d.Landscape = n > 6;
        Top(d, quiz, "Scores", false);
        int teamW = Math.Min(3600, d.TextWidth / 3);
        int totalW = 1100;
        int each = n > 0 ? Math.Max(700, (d.TextWidth - teamW - totalW) / n) : 0;
        List<int> widths = new List<int> { teamW };
        for (int i = 0; i < n; i++) widths.Add(each);
        widths.Add(totalW);
        List<string[]> rows = new List<string[]>();
        string[] head = new string[n + 2];
        head[0] = d.Para(d.Run("Team", true));
        for (int i = 0; i < n; i++)
            head[i + 1] = d.Para(d.Run("Round " + (i + 1), true, false, 10) + d.Run("\n(" + quiz.Rounds[i].MaxPoints + ")", false, false, 9, d.Soft), null, "center");
        head[n + 1] = d.Para(d.Run("Total", true), null, "center");
        rows.Add(head);
        List<string> teams = quiz.TeamList;
        int blank = Math.Max(0, (teams.Count == 0 ? 12 : 2));
        foreach (string t in teams) {
            string[] row = new string[n + 2];
            row[0] = d.Para(d.Run(t));
            bool any = false;
            for (int i = 0; i < n; i++)
                if (quiz.HasScore(t, quiz.Rounds[i].Id)) { row[i + 1] = d.Para(d.Run(Num(quiz.GetScore(t, quiz.Rounds[i].Id))), null, "center"); any = true; }
            if (any) row[n + 1] = d.Para(d.Run(Num(quiz.Total(t, null)), true), null, "center");
            rows.Add(row);
        }
        for (int i = 0; i < blank; i++) rows.Add(new string[n + 2]);
        d.Add(d.Table(rows, widths.ToArray(), true, true, 620, "E8EBF7"));
        d.Save(path);
    }

    static string Num(double v) { return v.ToString(v == Math.Floor(v) ? "0" : "0.#", CultureInfo.CurrentCulture); }
}

// ---------------------------------------------------------------------------
//  Reading quizzes from Word files (.docx)
// ---------------------------------------------------------------------------
public class DocPara {
    public string Text = "";
    public string Emphasis = "";        // the bold/coloured/highlighted part, when only part of it is
    public bool Numbered;               // Word's own numbering
    public bool Heading;
    public bool Bold;                   // all of it bold
    public List<string> Cells;          // a table row's cells
    public List<KeyValuePair<byte[], string>> Images = new List<KeyValuePair<byte[], string>>();
}

public class ImportResult {
    public Quiz Quiz;
    public int Answers;
    public int Pictures;
    public List<string> Notes = new List<string>();
    public string Summary {
        get {
            int r = Quiz.Rounds.Count, q = Quiz.QuestionCount;
            string s = r + (r == 1 ? " round, " : " rounds, ") + q + (q == 1 ? " question, " : " questions, ") + Answers + (Answers == 1 ? " answer" : " answers");
            if (Pictures > 0) s += ", " + Pictures + (Pictures == 1 ? " picture" : " pictures");
            return s;
        }
    }
}

public static class Importer {
    static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace V = "urn:schemas-microsoft-com:vml";

    static readonly Regex NumRx = new Regex(@"^\s*(?:Q(?:uestion)?\s*)?(\d{1,3})\s*[\.\):\-\u2013\u2014]\s*(.*)$", RegexOptions.IgnoreCase | RegexOptions.Singleline);
    static readonly Regex RoundRx = new Regex(@"^\s*(round|part|section|category)\s*(\d{1,2}|one|two|three|four|five|six|seven|eight|nine|ten)?\s*[\.:\-\u2013\u2014]?\s*(.*)$", RegexOptions.IgnoreCase | RegexOptions.Singleline);
    static readonly Regex AnsRx = new Regex(@"^\s*(?:answer|ans|a)\s*[:\-\u2013\u2014]\s*(.+)$", RegexOptions.IgnoreCase | RegexOptions.Singleline);
    static readonly Regex InlineAnsRx = new Regex(@"^(.*?)[\s\(\[]*\b(?:answer|ans)\s*[:\-\u2013\u2014]\s*(.+?)[\)\]]?\s*$", RegexOptions.IgnoreCase | RegexOptions.Singleline);

    public static List<DocPara> ReadDocx(string path) {
        List<DocPara> list = new List<DocPara>();
        using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read)) {
            ZipArchiveEntry docE = zip.GetEntry("word/document.xml");
            if (docE == null) throw new InvalidDataException("This isn't a Word document.");
            XDocument doc;
            using (Stream s = docE.Open()) doc = XDocument.Load(s);
            Dictionary<string, string> rels = new Dictionary<string, string>();
            ZipArchiveEntry relE = zip.GetEntry("word/_rels/document.xml.rels");
            if (relE != null) {
                XDocument rd;
                using (Stream s = relE.Open()) rd = XDocument.Load(s);
                foreach (XElement r in rd.Root.Elements()) {
                    string id = (string)r.Attribute("Id"), t = (string)r.Attribute("Target");
                    if (id != null && t != null) rels[id] = t;
                }
            }
            XElement body = doc.Root.Element(W + "body");
            if (body == null) return list;
            foreach (XElement el in body.Elements()) {
                if (el.Name == W + "p") list.Add(ReadPara(el, zip, rels));
                else if (el.Name == W + "tbl") {
                    foreach (XElement tr in el.Elements(W + "tr")) {
                        DocPara row = new DocPara { Cells = new List<string>() };
                        foreach (XElement tc in tr.Elements(W + "tc")) {
                            List<string> parts = new List<string>();
                            foreach (XElement p in tc.Descendants(W + "p")) {
                                DocPara dp = ReadPara(p, zip, rels);
                                if (dp.Text.Length > 0) parts.Add(dp.Text);
                                row.Images.AddRange(dp.Images);
                            }
                            row.Cells.Add(string.Join("\n", parts));
                        }
                        row.Text = string.Join(" ", row.Cells.Where(c => c.Length > 0));
                        list.Add(row);
                    }
                }
            }
        }
        return list;
    }

    static DocPara ReadPara(XElement p, ZipArchive zip, Dictionary<string, string> rels) {
        DocPara d = new DocPara();
        XElement ppr = p.Element(W + "pPr");
        if (ppr != null) {
            d.Numbered = ppr.Element(W + "numPr") != null;
            XElement st = ppr.Element(W + "pStyle");
            string style = st != null ? ((string)st.Attribute(W + "val") ?? "") : "";
            if (style.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) || style.Equals("Title", StringComparison.OrdinalIgnoreCase)) d.Heading = true;
            if (style.IndexOf("ListNumber", StringComparison.OrdinalIgnoreCase) >= 0) d.Numbered = true;
        }
        StringBuilder text = new StringBuilder(), emph = new StringBuilder();
        int runs = 0, emphRuns = 0, boldRuns = 0;
        foreach (XElement r in p.Descendants(W + "r")) {
            StringBuilder rt = new StringBuilder();
            foreach (XElement c in r.Elements()) {
                if (c.Name == W + "t") rt.Append(c.Value);
                else if (c.Name == W + "tab") rt.Append(' ');
                else if (c.Name == W + "br" || c.Name == W + "cr") rt.Append('\n');
            }
            string s = rt.ToString();
            if (s.Trim().Length > 0) {
                runs++;
                XElement rpr = r.Element(W + "rPr");
                bool bold = false, emphasis = false;
                if (rpr != null) {
                    XElement b = rpr.Element(W + "b");
                    bold = b != null && (string)b.Attribute(W + "val") != "0" && (string)b.Attribute(W + "val") != "false";
                    XElement col = rpr.Element(W + "color");
                    string cv = col != null ? ((string)col.Attribute(W + "val") ?? "auto") : "auto";
                    bool coloured = cv != "auto" && cv != "000000";
                    bool lit = rpr.Element(W + "highlight") != null || (rpr.Element(W + "shd") != null && (string)rpr.Element(W + "shd").Attribute(W + "fill") != "auto");
                    bool under = rpr.Element(W + "u") != null && (string)rpr.Element(W + "u").Attribute(W + "val") != "none";
                    emphasis = bold || coloured || lit || under;
                }
                if (bold) boldRuns++;
                if (emphasis) { emphRuns++; emph.Append(s); } else emph.Append('\u0001');
            }
            text.Append(s);
            foreach (XElement blip in r.Descendants(A + "blip")) AddImage(d, (string)blip.Attribute(R + "embed"), zip, rels);
            foreach (XElement im in r.Descendants(V + "imagedata")) AddImage(d, (string)im.Attribute(R + "id"), zip, rels);
        }
        d.Text = Regex.Replace(text.ToString().Replace('\u00A0', ' '), @"[ \t]+", " ").Trim();
        d.Bold = runs > 0 && boldRuns == runs;
        if (emphRuns > 0 && emphRuns < runs) {
            // The longest stretch of emphasised text (an answer in bold after the question, say).
            string best = "";
            foreach (string part in emph.ToString().Split('\u0001')) if (part.Trim().Length > best.Length) best = part.Trim();
            d.Emphasis = best;
        }
        return d;
    }

    static void AddImage(DocPara d, string rid, ZipArchive zip, Dictionary<string, string> rels) {
        string target;
        if (rid == null || !rels.TryGetValue(rid, out target)) return;
        string name = target.StartsWith("/") ? target.TrimStart('/') : "word/" + target;
        name = name.Replace("word/../", "");
        ZipArchiveEntry e = zip.GetEntry(name);
        if (e == null) return;
        string ext = Path.GetExtension(name).ToLowerInvariant();
        if (ext != ".png" && ext != ".jpg" && ext != ".jpeg" && ext != ".gif" && ext != ".bmp") return;
        using (Stream s = e.Open())
        using (MemoryStream ms = new MemoryStream()) { s.CopyTo(ms); d.Images.Add(new KeyValuePair<byte[], string>(ms.ToArray(), ext)); }
    }

    static int WordNumber(string w) {
        int n;
        if (int.TryParse(w, out n)) return n;
        string[] words = { "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten" };
        int i = Array.IndexOf(words, (w ?? "").ToLowerInvariant());
        return i >= 0 ? i + 1 : 0;
    }

    static bool IsRoundHeading(DocPara p, DocPara next, bool haveItems) {
        if (p.Numbered || p.Cells != null) return false;
        Match m = RoundRx.Match(p.Text);
        if (m.Success && p.Text.Length <= 80 && (m.Groups[2].Success || m.Groups[3].Value.Length < 60)) {
            // "Round 2: Music", "Part One", "Category - Films". Not "Round which planet ...?"
            if (m.Groups[2].Success && m.Groups[2].Value.Length > 0) return true;
            if (!p.Text.TrimEnd().EndsWith("?")) return true;
        }
        if (p.Text.EndsWith("?") || p.Text.Length > 60) return false;
        if (p.Heading) return true;
        // A short line in bold with numbered questions after it.
        bool nextIsItem = next != null && (next.Numbered || NumRx.IsMatch(next.Text) || (next.Cells != null));
        return p.Bold && nextIsItem && (haveItems || p.Text.Length > 0);
    }

    static string StripPrefix(string t) {
        Match m = RoundRx.Match(t);
        if (m.Success) {
            string rest = m.Groups[3].Value.Trim();
            return rest;
        }
        return t.Trim();
    }

    /// <summary>Reads a quiz from its paragraphs: a title, rounds and numbered questions, with answers if they are there.</summary>
    public static ImportResult Parse(List<DocPara> paras, string fallbackTitle) {
        ImportResult res = new ImportResult();
        Quiz quiz = new Quiz();
        res.Quiz = quiz;
        Round round = null;
        Question last = null;
        List<KeyValuePair<byte[], string>> waiting = new List<KeyValuePair<byte[], string>>();
        bool haveItems = false;
        string title = null;
        Question fromTop = null;   // the first question, when it got a picture from above it
        List<DocPara> ps = paras.Where(p => p.Text.Length > 0 || p.Images.Count > 0).ToList();
        Func<Round> cur = () => {
            if (round == null) { round = new Round(); quiz.Rounds.Add(round); }
            return round;
        };
        Action<Question, List<KeyValuePair<byte[], string>>> givePicture = (q, imgs) => {
            if (imgs.Count == 0 || q.HasPicture) return;
            try { q.Picture = Store.AddPicture(imgs[0].Key, imgs[0].Value); res.Pictures++; } catch { /* a picture Word holds that can't be read is left off; the question still comes in */ }
        };

        for (int i = 0; i < ps.Count; i++) {
            DocPara p = ps[i];
            DocPara next = i + 1 < ps.Count ? ps[i + 1] : null;

            // A table row: number | question | answer, or question | answer
            if (p.Cells != null && p.Cells.Count >= 2) {
                List<string> c = p.Cells.Select(x => x.Trim()).ToList();
                string lower = string.Join(" ", c).ToLowerInvariant();
                if (lower.Contains("question") && (lower.Contains("answer") || c.Count == 2) && c.All(x => x.Length < 20)) continue;   // a header row
                int k = 0;
                int dummy;
                if (int.TryParse(c[0].TrimEnd('.', ')'), out dummy)) k = 1;
                if (k >= c.Count) continue;
                string qt = c[k], at = k + 1 < c.Count ? c[k + 1] : "";
                if (qt.Length == 0 && at.Length == 0 && p.Images.Count == 0) continue;
                Question tq = new Question { Text = qt, Answer = at };
                cur().Questions.Add(tq);
                givePicture(tq, p.Images);
                last = tq; haveItems = true;
                continue;
            }

            string t = p.Text;
            if (t.Length == 0) {
                // A picture on its own: for the question before it if that has none yet, else for the next one.
                // A picture before the first question (a logo or clip art by the title) is left out.
                if (last != null && !last.HasPicture) givePicture(last, p.Images);
                else if (waitingNext(ps, i)) waiting.AddRange(p.Images);
                continue;
            }

            if (IsRoundHeading(p, next, haveItems)) {
                Match m = RoundRx.Match(t);
                round = new Round { Name = m.Success ? StripPrefix(t) : t.Trim().TrimEnd(':') };
                quiz.Rounds.Add(round);
                last = null;
                continue;
            }

            Match num = NumRx.Match(t);
            if (p.Numbered || num.Success) {
                string qt = p.Numbered && !num.Success ? t : num.Groups[2].Value.Trim();
                if (p.Numbered && num.Success && num.Groups[2].Value.Trim().Length == 0) qt = t;
                Question q = new Question();
                Match ia = InlineAnsRx.Match(qt);
                if (ia.Success && ia.Groups[1].Value.Trim().Length > 0) { q.Text = ia.Groups[1].Value.Trim().TrimEnd('(', '[', '-', ' '); q.Answer = ia.Groups[2].Value.Trim(); }
                else q.Text = qt;
                q.Tag = p.Emphasis;
                cur().Questions.Add(q);
                if (p.Images.Count > 0) givePicture(q, p.Images);
                else if (waiting.Count > 0) { if (!haveItems) fromTop = q; givePicture(q, waiting); }
                waiting.Clear();
                last = q; haveItems = true;
                continue;
            }

            Match an = AnsRx.Match(t);
            if (an.Success && last != null && last.NoAnswer) { last.Answer = an.Groups[1].Value.Trim(); continue; }

            if (!haveItems && quiz.Rounds.Count == 0) {
                if (title == null) title = t;
                continue;   // the title, or instructions before the first question
            }
            if (last != null) {
                // A second line of the question (choices a, b, c ...) or of its answer.
                if (last.NoAnswer) last.Text = (last.Text + "\n" + t).Trim();
                else last.Answer = (last.Answer + "\n" + t).Trim();
                if (p.Images.Count > 0) givePicture(last, p.Images);
            }
        }

        // A picture above the first question that is the round's only picture is a decoration (clip art by the title), not a question's.
        if (fromTop != null) {
            foreach (Round r in quiz.Rounds)
                if (r.Questions.Contains(fromTop) && r.Questions.Count(x => x.HasPicture) == 1 && r.Questions.Count > 1) { fromTop.Picture = null; res.Pictures--; }
        }
        // Rounds that ended up empty (a heading with no questions after it) are dropped.
        foreach (Round r in quiz.Rounds.Where(r => r.Questions.Count == 0).ToList()) quiz.Rounds.Remove(r);
        string clean = Regex.Replace(fallbackTitle ?? "", @"\s*[\(\[]?\s*(questions?|answers?|answer sheet)\s*[\)\]]?\s*$", "", RegexOptions.IgnoreCase).Trim();
        quiz.Title = clean.Length > 0 ? clean : (title ?? "Imported quiz");
        if (title != null && clean.Length == 0) quiz.Title = title;
        foreach (Round r in quiz.Rounds) foreach (Question q in r.Questions) if (!q.NoAnswer) res.Answers++;
        quiz.Track();
        return res;
    }

    static bool waitingNext(List<DocPara> ps, int i) {
        // True when the picture sits just before a numbered question with no picture of its own.
        if (i + 1 >= ps.Count) return false;
        DocPara n = ps[i + 1];
        return (n.Numbered || NumRx.IsMatch(n.Text)) && n.Images.Count == 0;
    }

    /// <summary>Puts the answers from an answers file onto the questions, matched round by round and number by number.</summary>
    public static void MergeAnswers(ImportResult into, ImportResult answers) {
        List<Round> qr = into.Quiz.Rounds.ToList(), ar = answers.Quiz.Rounds.ToList();
        List<KeyValuePair<Question, Question>> pairs = new List<KeyValuePair<Question, Question>>();
        int qTotal = into.Quiz.QuestionCount, aTotal = answers.Quiz.QuestionCount;
        if (qr.Count == ar.Count && qr.Zip(ar, (a, b) => a.Questions.Count == b.Questions.Count).All(x => x)) {
            for (int i = 0; i < qr.Count; i++)
                for (int j = 0; j < qr[i].Questions.Count; j++) pairs.Add(new KeyValuePair<Question, Question>(qr[i].Questions[j], ar[i].Questions[j]));
        } else {
            List<Question> qa = qr.SelectMany(r => r.Questions).ToList(), aa = ar.SelectMany(r => r.Questions).ToList();
            for (int i = 0; i < Math.Min(qa.Count, aa.Count); i++) pairs.Add(new KeyValuePair<Question, Question>(qa[i], aa[i]));
            if (qTotal != aTotal) into.Notes.Add("The questions file has " + qTotal + " questions and the answers file " + aTotal + ": check the answers line up.");
        }
        foreach (var pr in pairs) {
            Question q = pr.Key, a = pr.Value;
            if (!q.NoAnswer) continue;
            string ans = AnswerFrom(q.Text, a);
            if (!string.IsNullOrWhiteSpace(ans)) q.Answer = ans;
            if (!q.HasPicture && a.HasPicture) q.Picture = a.Picture;
        }
        into.Answers = into.Quiz.Rounds.Sum(r => r.Questions.Count(q => !q.NoAnswer));
        // Round names from the answers file when the questions file has none.
        if (qr.Count == ar.Count) for (int i = 0; i < qr.Count; i++) if (qr[i].Name.Length == 0 && ar[i].Name.Length > 0) qr[i].Name = ar[i].Name;
    }

    static string AnswerFrom(string question, Question a) {
        if (!a.NoAnswer) return a.Answer;                          // "Answer: ..." in the answers file
        string text = a.Text.Trim();
        string em = a.Tag as string;
        if (!string.IsNullOrEmpty(em) && em.Length < text.Length) return em.Trim();   // the answer in bold or colour after the question
        string q = question.Trim();
        if (q.Length > 0) {
            if (text.StartsWith(q, StringComparison.OrdinalIgnoreCase)) return Clean(text.Substring(q.Length));
            string nq = Store.Normal(q), nt = Store.Normal(text);
            if (nq.Length > 0 && nt.StartsWith(nq)) {
                int at = text.LastIndexOf('?');
                if (at >= 0 && at < text.Length - 1) return Clean(text.Substring(at + 1));
            }
        }
        if (text.Contains("\n")) {
            // Question on one line, answer on the next.
            string[] lines = text.Split('\n');
            if (q.Length > 0 && Store.Normal(lines[0]) == Store.Normal(q)) return Clean(string.Join("\n", lines.Skip(1)));
        }
        foreach (string sep in new[] { " = ", " \u2013 ", " - ", ": " }) {
            int at = text.LastIndexOf(sep, StringComparison.Ordinal);
            if (at > 0 && q.Length > 0 && Store.Normal(text.Substring(0, at)).StartsWith(Store.Normal(q).Substring(0, Math.Min(12, Store.Normal(q).Length))))
                return Clean(text.Substring(at + sep.Length));
        }
        return text;
    }

    static string Clean(string s) {
        s = s.Trim();
        s = Regex.Replace(s, @"^[\?\s:\-\u2013\u2014=\(\[]+", "");
        s = Regex.Replace(s, @"^(?:answer|ans|a)\s*[:\-\u2013\u2014]\s*", "", RegexOptions.IgnoreCase);
        s = s.TrimEnd(')', ']').Trim();
        return s;
    }
}

// ---------------------------------------------------------------------------
//  Casting quiz night to a Chromecast: a small web server on this PC that the
//  TV loads (the slide as a picture, plus the sound clips), and a Chromecast
//  client that tells the TV to open it (through the DashCast receiver app).
// ---------------------------------------------------------------------------
public static class CastServer {
    static System.Net.Sockets.TcpListener listener;
    static readonly object gate = new object();
    static byte[] slide = new byte[0];
    static int version;
    static string soundJson = "null";
    public static int Port;
    public static string Page = "";
    public static string LastError;
    public static int Requests;

    public static bool Running { get { return listener != null; } }

    /// <summary>Starts listening on the first free port from 8754. Returns the port.</summary>
    public static int Start() {
        if (listener != null) return Port;
        for (int p = 8754; p < 8800; p++) {
            try {
                System.Net.Sockets.TcpListener l = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Any, p);
                l.Start();
                listener = l; Port = p;
                System.Threading.Thread t = new System.Threading.Thread(Loop);
                t.IsBackground = true; t.Start();
                return p;
            } catch (System.Net.Sockets.SocketException) { /* port in use: try the next one */ }
        }
        throw new InvalidOperationException("No free network port was found for casting.");
    }

    public static void Stop() {
        System.Net.Sockets.TcpListener l = listener;
        listener = null;
        if (l != null) try { l.Stop(); } catch { /* best effort: already stopped */ }
    }

    public static void SetSlide(byte[] jpeg) { lock (gate) { slide = jpeg; version++; } }
    /// <summary>The clip to play on the TV (json: {"url","start","len","id"}), or "null" for silence.</summary>
    public static void SetSound(string json) { lock (gate) { soundJson = string.IsNullOrEmpty(json) ? "null" : json; } }

    static void Loop() {
        while (true) {
            System.Net.Sockets.TcpListener l = listener;
            if (l == null) return;
            System.Net.Sockets.TcpClient c;
            try { c = l.AcceptTcpClient(); } catch { return; }   // the listener was stopped: end the loop
            System.Threading.ThreadPool.QueueUserWorkItem(o => { try { Serve((System.Net.Sockets.TcpClient)o); } catch (Exception e) { LastError = e.Message; } }, c);
        }
    }

    static void Serve(System.Net.Sockets.TcpClient c) {
        using (c) {
            c.ReceiveTimeout = 10000; c.SendTimeout = 30000;
            System.Net.Sockets.NetworkStream ns = c.GetStream();
            // Read the request head.
            StringBuilder head = new StringBuilder();
            byte[] one = new byte[1];
            while (head.Length < 16384) {
                int n = ns.Read(one, 0, 1);
                if (n <= 0) return;
                head.Append((char)one[0]);
                if (head.Length >= 4 && head.ToString(head.Length - 4, 4) == "\r\n\r\n") break;
            }
            string[] lines = head.ToString().Split(new[] { "\r\n" }, StringSplitOptions.None);
            string[] first = lines[0].Split(' ');
            if (first.Length < 2) return;
            string path = Uri.UnescapeDataString(first[1].Split('?')[0]);
            string range = null;
            foreach (string h in lines) if (h.StartsWith("Range:", StringComparison.OrdinalIgnoreCase)) range = h.Substring(6).Trim();
            System.Threading.Interlocked.Increment(ref Requests);

            if (path == "/" || path == "/index.html") { Send(ns, 200, "text/html; charset=utf-8", Encoding.UTF8.GetBytes(Page)); return; }
            if (path == "/state") {
                string json;
                lock (gate) json = "{\"v\":" + version + ",\"sound\":" + soundJson + "}";
                Send(ns, 200, "application/json", Encoding.UTF8.GetBytes(json)); return;
            }
            if (path.StartsWith("/slide")) { byte[] b; lock (gate) b = slide; Send(ns, 200, "image/jpeg", b); return; }
            if (path.StartsWith("/sound/")) {
                string name = Path.GetFileName(path.Substring(7));
                string file = Store.SoundDir == null ? null : Path.Combine(Store.SoundDir, name);
                if (file == null || !File.Exists(file)) { Send(ns, 404, "text/plain", Encoding.UTF8.GetBytes("not found")); return; }
                SendFile(ns, file, range); return;
            }
            Send(ns, 404, "text/plain", Encoding.UTF8.GetBytes("not found"));
        }
    }

    static string Mime(string file) {
        switch (Path.GetExtension(file).ToLowerInvariant()) {
            case ".mp3": return "audio/mpeg";
            case ".m4a": case ".aac": return "audio/mp4";
            case ".wav": return "audio/wav";
            case ".flac": return "audio/flac";
            case ".wma": return "audio/x-ms-wma";
            case ".mp4": case ".m4v": return "video/mp4";
            case ".webm": return "video/webm";
            case ".mkv": return "video/x-matroska";
            case ".mov": return "video/quicktime";
            case ".avi": return "video/x-msvideo";
            case ".wmv": return "video/x-ms-wmv";
        }
        return "application/octet-stream";
    }

    static void Send(System.Net.Sockets.NetworkStream ns, int code, string type, byte[] body) {
        string status = code == 200 ? "200 OK" : code == 206 ? "206 Partial Content" : "404 Not Found";
        string h = "HTTP/1.1 " + status + "\r\nContent-Type: " + type + "\r\nContent-Length: " + body.Length +
                   "\r\nCache-Control: no-store\r\nAccess-Control-Allow-Origin: *\r\nConnection: close\r\n\r\n";
        byte[] hb = Encoding.ASCII.GetBytes(h);
        ns.Write(hb, 0, hb.Length);
        ns.Write(body, 0, body.Length);
    }

    static void SendFile(System.Net.Sockets.NetworkStream ns, string file, string range) {
        using (FileStream fs = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)) {
            long len = fs.Length, from = 0, to = len - 1;
            bool partial = false;
            if (range != null && range.StartsWith("bytes=")) {
                string[] p = range.Substring(6).Split(',')[0].Split('-');
                long a, b;
                if (p[0].Length > 0 && long.TryParse(p[0], out a)) { from = Math.Min(a, len - 1); partial = true; }
                if (p.Length > 1 && p[1].Length > 0 && long.TryParse(p[1], out b)) { to = Math.Min(b, len - 1); partial = true; }
                if (p[0].Length == 0 && p.Length > 1 && long.TryParse(p[1], out b)) { from = Math.Max(0, len - b); to = len - 1; }
            }
            long count = to - from + 1;
            string h = "HTTP/1.1 " + (partial ? "206 Partial Content" : "200 OK") + "\r\nContent-Type: " + Mime(file) +
                       "\r\nAccept-Ranges: bytes\r\nContent-Length: " + count +
                       (partial ? "\r\nContent-Range: bytes " + from + "-" + to + "/" + len : "") +
                       "\r\nAccess-Control-Allow-Origin: *\r\nConnection: close\r\n\r\n";
            byte[] hb = Encoding.ASCII.GetBytes(h);
            ns.Write(hb, 0, hb.Length);
            fs.Seek(from, SeekOrigin.Begin);
            byte[] buf = new byte[65536];
            while (count > 0) {
                int n = fs.Read(buf, 0, (int)Math.Min(buf.Length, count));
                if (n <= 0) break;
                ns.Write(buf, 0, n);
                count -= n;
            }
        }
    }

    /// <summary>This PC's address as the given device would reach it (the one on the same network).</summary>
    public static string LocalAddressFor(string deviceIp) {
        System.Net.IPAddress dev;
        System.Net.IPAddress.TryParse(deviceIp ?? "", out dev);
        string fallback = null;
        foreach (System.Net.NetworkInformation.NetworkInterface ni in System.Net.NetworkInformation.NetworkInterface.GetAllNetworkInterfaces()) {
            if (ni.OperationalStatus != System.Net.NetworkInformation.OperationalStatus.Up) continue;
            if (ni.NetworkInterfaceType == System.Net.NetworkInformation.NetworkInterfaceType.Loopback) continue;
            foreach (System.Net.NetworkInformation.UnicastIPAddressInformation ua in ni.GetIPProperties().UnicastAddresses) {
                if (ua.Address.AddressFamily != System.Net.Sockets.AddressFamily.InterNetwork) continue;
                // With no match, the one with a gateway (the home network), not a virtual adapter.
                bool gw = ni.GetIPProperties().GatewayAddresses.Any(g => g.Address.AddressFamily == System.Net.Sockets.AddressFamily.InterNetwork && !g.Address.Equals(System.Net.IPAddress.Any));
                if (fallback == null && gw) fallback = ua.Address.ToString();
                if (dev == null || ua.IPv4Mask == null) continue;
                byte[] a = ua.Address.GetAddressBytes(), m = ua.IPv4Mask.GetAddressBytes(), d = dev.GetAddressBytes();
                bool same = true;
                for (int i = 0; i < 4; i++) if ((a[i] & m[i]) != (d[i] & m[i])) same = false;
                if (same) return ua.Address.ToString();
            }
        }
        return fallback ?? "127.0.0.1";
    }
}

public class CastDevice {
    public string Name { get; set; }
    public string Address { get; set; }
    public int Port { get; set; }
    public string Model { get; set; }
    public override string ToString() { return Name; }
}

public static class CastClient {
    public const string DashCastApp = "84912283";
    public const string DashCastNs = "urn:x-cast:com.madmod.dashcast";
    const string ConnNs = "urn:x-cast:com.google.cast.tp.connection";
    const string HeartNs = "urn:x-cast:com.google.cast.tp.heartbeat";
    const string RecvNs = "urn:x-cast:com.google.cast.receiver";

    static System.Net.Security.SslStream ssl;
    static System.Net.Sockets.TcpClient tcp;
    static readonly object writeLock = new object();
    static int requestId = 1;
    static string appSession, appTransport;
    static System.Threading.Timer heart;
    public static string Status = "";

    public static List<CastDevice> Found;
    public static bool Searching;
    /// <summary>Looks for Chromecasts in the background; Found is filled (and Searching cleared) when done.</summary>
    public static void BeginDiscover(int ms) {
        Searching = true; Found = null;
        System.Threading.Thread t = new System.Threading.Thread(() => {
            List<CastDevice> r;
            try { r = Discover(ms); } catch { r = new List<CastDevice>(); }   // search failed: shown as no Chromecasts found
            Found = r; Searching = false;
        });
        t.IsBackground = true; t.Start();
    }

    // ---- Finding Chromecasts (mDNS, _googlecast._tcp) ----
    public static List<CastDevice> Discover(int ms) {
        Dictionary<string, CastDevice> found = new Dictionary<string, CastDevice>();
        Dictionary<string, string> hostIp = new Dictionary<string, string>();
        Dictionary<string, string> instHost = new Dictionary<string, string>();
        Dictionary<string, int> instPort = new Dictionary<string, int>();
        Dictionary<string, Dictionary<string, string>> instTxt = new Dictionary<string, Dictionary<string, string>>();
        List<System.Net.Sockets.UdpClient> sockets = new List<System.Net.Sockets.UdpClient>();
        // One query from each network the PC is on.
        foreach (System.Net.NetworkInformation.NetworkInterface ni in System.Net.NetworkInformation.NetworkInterface.GetAllNetworkInterfaces()) {
            if (ni.OperationalStatus != System.Net.NetworkInformation.OperationalStatus.Up || ni.NetworkInterfaceType == System.Net.NetworkInformation.NetworkInterfaceType.Loopback) continue;
            foreach (System.Net.NetworkInformation.UnicastIPAddressInformation ua in ni.GetIPProperties().UnicastAddresses) {
                if (ua.Address.AddressFamily != System.Net.Sockets.AddressFamily.InterNetwork) continue;
                try {
                    System.Net.Sockets.UdpClient u = new System.Net.Sockets.UdpClient(new System.Net.IPEndPoint(ua.Address, 0));
                    u.Client.ReceiveTimeout = 200;
                    byte[] q = Query("_googlecast._tcp.local");
                    u.Send(q, q.Length, new System.Net.IPEndPoint(System.Net.IPAddress.Parse("224.0.0.251"), 5353));
                    sockets.Add(u);
                } catch { /* this network card can't send the search: the others still do */ }
            }
        }
        DateTime end = DateTime.Now.AddMilliseconds(ms);
        while (DateTime.Now < end && sockets.Count > 0) {
            foreach (System.Net.Sockets.UdpClient u in sockets) {
                try {
                    if (u.Available == 0) continue;
                    System.Net.IPEndPoint from = new System.Net.IPEndPoint(System.Net.IPAddress.Any, 0);
                    byte[] b = u.Receive(ref from);
                    Parse(b, from.Address.ToString(), hostIp, instHost, instPort, instTxt);
                } catch { /* a reply that can't be read is skipped (polled every 30 ms, so not logged) */ }
            }
            System.Threading.Thread.Sleep(30);
        }
        foreach (System.Net.Sockets.UdpClient u in sockets) try { u.Close(); } catch { /* best effort: closing */ }
        foreach (KeyValuePair<string, string> kv in instHost) {
            string inst = kv.Key, ip;
            if (!hostIp.TryGetValue(kv.Value.ToLowerInvariant(), out ip)) { if (!hostIp.TryGetValue("from:" + inst, out ip)) continue; }
            Dictionary<string, string> t;
            instTxt.TryGetValue(inst, out t);
            string fn = t != null && t.ContainsKey("fn") ? t["fn"] : inst.Split('.')[0];
            string md = t != null && t.ContainsKey("md") ? t["md"] : "";
            int port = instPort.ContainsKey(inst) ? instPort[inst] : 8009;
            if (!found.ContainsKey(ip + ":" + port)) found[ip + ":" + port] = new CastDevice { Name = fn, Address = ip, Port = port, Model = md };
        }
        return found.Values.OrderBy(d => d.Name).ToList();
    }

    static byte[] Query(string name) {
        List<byte> b = new List<byte> { 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0 };
        foreach (string part in name.Split('.')) { b.Add((byte)part.Length); b.AddRange(Encoding.ASCII.GetBytes(part)); }
        b.Add(0); b.Add(0); b.Add(12); b.Add(0); b.Add(1);   // PTR, IN
        return b.ToArray();
    }

    static string ReadName(byte[] b, ref int pos) {
        StringBuilder s = new StringBuilder();
        int p = pos; bool jumped = false; int guard = 0;
        while (p < b.Length && guard++ < 64) {
            int len = b[p];
            if (len == 0) { p++; break; }
            if ((len & 0xC0) == 0xC0) {
                int ptr = ((len & 0x3F) << 8) | b[p + 1];
                if (!jumped) pos = p + 2;
                jumped = true; p = ptr; continue;
            }
            if (s.Length > 0) s.Append('.');
            s.Append(Encoding.UTF8.GetString(b, p + 1, len));
            p += len + 1;
        }
        if (!jumped) pos = p;
        return s.ToString();
    }

    static void Parse(byte[] b, string fromIp, Dictionary<string, string> hostIp, Dictionary<string, string> instHost,
                      Dictionary<string, int> instPort, Dictionary<string, Dictionary<string, string>> instTxt) {
        if (b.Length < 12) return;
        int qd = (b[4] << 8) | b[5], an = (b[6] << 8) | b[7], ns = (b[8] << 8) | b[9], ar = (b[10] << 8) | b[11];
        int pos = 12;
        for (int i = 0; i < qd; i++) { ReadName(b, ref pos); pos += 4; }
        for (int i = 0; i < an + ns + ar && pos < b.Length; i++) {
            string name = ReadName(b, ref pos);
            if (pos + 10 > b.Length) return;
            int type = (b[pos] << 8) | b[pos + 1];
            int rdlen = (b[pos + 8] << 8) | b[pos + 9];
            int rd = pos + 10;
            if (rd + rdlen > b.Length) return;
            if (type == 12) {          // PTR: service -> instance
                int p2 = rd; string inst = ReadName(b, ref p2);
                if (name.ToLowerInvariant().StartsWith("_googlecast") && !instHost.ContainsKey(inst)) { instHost[inst] = ""; hostIp["from:" + inst] = fromIp; }
            } else if (type == 33) {   // SRV
                int p2 = rd + 6; string target = ReadName(b, ref p2);
                instHost[name] = target; instPort[name] = (b[rd + 4] << 8) | b[rd + 5];
                if (!hostIp.ContainsKey("from:" + name)) hostIp["from:" + name] = fromIp;
            } else if (type == 16) {   // TXT
                Dictionary<string, string> t = new Dictionary<string, string>();
                int p2 = rd;
                while (p2 < rd + rdlen) {
                    int l = b[p2];
                    string kv = Encoding.UTF8.GetString(b, p2 + 1, Math.Min(l, rd + rdlen - p2 - 1));
                    int eq = kv.IndexOf('=');
                    if (eq > 0) t[kv.Substring(0, eq)] = kv.Substring(eq + 1);
                    p2 += l + 1;
                }
                instTxt[name] = t;
            } else if (type == 1 && rdlen == 4) {   // A
                hostIp[name.ToLowerInvariant()] = b[rd] + "." + b[rd + 1] + "." + b[rd + 2] + "." + b[rd + 3];
            }
            pos = rd + rdlen;
        }
    }

    // ---- The Cast channel (TLS on port 8009, length-prefixed protobuf CastMessage) ----
    static void Varint(List<byte> o, ulong v) { while (v >= 0x80) { o.Add((byte)(v | 0x80)); v >>= 7; } o.Add((byte)v); }
    static void Field(List<byte> o, int no, string s) { byte[] b = Encoding.UTF8.GetBytes(s); Varint(o, (ulong)((no << 3) | 2)); Varint(o, (ulong)b.Length); o.AddRange(b); }

    static void Send(string source, string dest, string ns, string json) {
        List<byte> m = new List<byte>();
        Varint(m, (1 << 3) | 0); Varint(m, 0);          // protocol_version CASTV2_1_0
        Field(m, 2, source); Field(m, 3, dest); Field(m, 4, ns);
        Varint(m, (5 << 3) | 0); Varint(m, 0);          // payload_type STRING
        Field(m, 6, json);
        byte[] body = m.ToArray();
        byte[] len = { (byte)(body.Length >> 24), (byte)(body.Length >> 16), (byte)(body.Length >> 8), (byte)body.Length };
        lock (writeLock) { ssl.Write(len); ssl.Write(body); ssl.Flush(); }
    }

    static bool ReadExact(byte[] buf, int n) {
        int got = 0;
        while (got < n) { int r = ssl.Read(buf, got, n - got); if (r <= 0) return false; got += r; }
        return true;
    }

    /// <summary>Reads one message: (namespace, source, payload json), or null when the connection ended.</summary>
    static string[] Read() {
        byte[] lb = new byte[4];
        if (!ReadExact(lb, 4)) return null;
        int len = (lb[0] << 24) | (lb[1] << 16) | (lb[2] << 8) | lb[3];
        if (len <= 0 || len > 1 << 20) return null;
        byte[] b = new byte[len];
        if (!ReadExact(b, len)) return null;
        string src = "", ns = "", payload = "";
        int p = 0;
        while (p < b.Length) {
            ulong key = 0; int shift = 0;
            while (true) { byte x = b[p++]; key |= (ulong)(x & 0x7F) << shift; if ((x & 0x80) == 0) break; shift += 7; }
            int no = (int)(key >> 3), wt = (int)(key & 7);
            if (wt == 0) { while ((b[p++] & 0x80) != 0) { } continue; }
            if (wt != 2) break;
            ulong l = 0; shift = 0;
            while (true) { byte x = b[p++]; l |= (ulong)(x & 0x7F) << shift; if ((x & 0x80) == 0) break; shift += 7; }
            string s = Encoding.UTF8.GetString(b, p, (int)l);
            p += (int)l;
            if (no == 2) src = s; else if (no == 4) ns = s; else if (no == 6) payload = s;
        }
        return new[] { ns, src, payload };
    }

    /// <summary>Opens the URL on the Chromecast (full screen, through DashCast). Throws with a plain message on failure.</summary>
    public static void Cast(string ip, int port, string url) {
        Close();
        Status = "Connecting";
        tcp = new System.Net.Sockets.TcpClient();
        IAsyncResult ar = tcp.BeginConnect(ip, port, null, null);
        if (!ar.AsyncWaitHandle.WaitOne(5000)) { Close(); throw new InvalidOperationException("The Chromecast at " + ip + " didn't answer."); }
        tcp.EndConnect(ar);
        ssl = new System.Net.Security.SslStream(tcp.GetStream(), false, (s, c, ch, e) => true);
        ssl.AuthenticateAsClient(ip);
        ssl.ReadTimeout = 10000;
        Send("sender-0", "receiver-0", ConnNs, "{\"type\":\"CONNECT\"}");
        Send("sender-0", "receiver-0", RecvNs, "{\"type\":\"LAUNCH\",\"appId\":\"" + DashCastApp + "\",\"requestId\":" + (requestId++) + "}");
        // Wait for the receiver to say the app is running, and get its transport id.
        DateTime end = DateTime.Now.AddSeconds(20);
        appTransport = null;
        while (DateTime.Now < end && appTransport == null) {
            string[] m = Read();
            if (m == null) break;
            if (m[0] == HeartNs && m[2].Contains("\"PING\"")) { Send("sender-0", "receiver-0", HeartNs, "{\"type\":\"PONG\"}"); continue; }
            if (m[0] != RecvNs) continue;
            if (m[2].Contains("LAUNCH_ERROR")) { Close(); throw new InvalidOperationException("The Chromecast wouldn't start the page viewer (DashCast): " + m[2]); }
            // The app's entry holds a list of namespaces ({...} inside it), so it is found by its appId,
            // and only used once DashCast has said it is listening (its namespace is listed): a message
            // sent before then is dropped and the TV just shows "Waiting for address".
            if (!Regex.IsMatch(m[2], "\"appId\"\\s*:\\s*\"" + DashCastApp + "\"")) continue;
            if (!m[2].Contains(DashCastNs)) continue;
            Match t = Regex.Match(m[2], "\"transportId\"\\s*:\\s*\"([^\"]+)\"");
            Match sid = Regex.Match(m[2], "\"sessionId\"\\s*:\\s*\"([^\"]+)\"");
            if (t.Success) { appTransport = t.Groups[1].Value; appSession = sid.Success ? sid.Groups[1].Value : null; }
        }
        if (appTransport == null) { Close(); throw new InvalidOperationException("The Chromecast didn't start the page viewer in time."); }
        Send("sender-0", appTransport, ConnNs, "{\"type\":\"CONNECT\"}");
        System.Threading.Thread.Sleep(500);
        Send("sender-0", appTransport, DashCastNs, "{\"url\":\"" + url.Replace("\"", "") + "\",\"force\":true,\"reload\":false,\"reload_time\":0}");
        Status = "Casting";
        // Keep the connection alive (answer pings, send our own) until Close().
        ssl.ReadTimeout = System.Threading.Timeout.Infinite;
        System.Threading.Thread rt = new System.Threading.Thread(() => {
            try {
                while (ssl != null) {
                    string[] m = Read();
                    if (m == null) break;
                    if (m[0] == HeartNs && m[2].Contains("\"PING\"")) Send("sender-0", "receiver-0", HeartNs, "{\"type\":\"PONG\"}");
                }
            } catch { /* connection dropped: Status says so below */ }
            Status = "Disconnected";
        });
        rt.IsBackground = true; rt.Start();
        heart = new System.Threading.Timer(o => { try { Send("sender-0", "receiver-0", HeartNs, "{\"type\":\"PING\"}"); } catch { /* connection gone: the reader marks it Disconnected */ } }, null, 5000, 5000);
    }

    /// <summary>Stops the page on the TV (back to its usual screen) and closes the connection.</summary>
    public static void StopCasting() {
        try {
            if (ssl != null && appSession != null)
                Send("sender-0", "receiver-0", RecvNs, "{\"type\":\"STOP\",\"sessionId\":\"" + appSession + "\",\"requestId\":" + (requestId++) + "}");
        } catch { /* best effort: the TV may already have gone */ }
        Close();
    }

    public static void Close() {
        if (heart != null) { heart.Dispose(); heart = null; }
        System.Net.Security.SslStream s = ssl; ssl = null;
        if (s != null) try { s.Close(); } catch { /* best effort: closing */ }
        if (tcp != null) try { tcp.Close(); } catch { /* best effort: closing */ }
        tcp = null;
        Status = "";
    }
}
}
'@
}
#endregion CORE

$script:QuizDir = Join-Path $script:DataDir 'quizzes'
$script:PictureDir = Join-Path $script:DataDir 'pictures'
foreach ($d in $script:QuizDir, $script:PictureDir) { if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null } }
[QuizMakerCore.Store]::QuizDir = $script:QuizDir
[QuizMakerCore.Store]::PictureDir = $script:PictureDir
[QuizMakerCore.Store]::SoundDir = Join-Path $script:DataDir 'sounds'

