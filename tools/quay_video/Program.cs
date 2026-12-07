using System.Text;
using System.Text.Json;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Threading;
using Avalonia.VisualTree;
using InAnG8.App;
using InAnG8.App.ViewModels;

// args: outDir test5Dir thcFile outPdfDir
var outDir = args[0]; Directory.CreateDirectory(outDir);
var test5 = args[1]; var thc = args[2]; var pdfOut = args[3]; Directory.CreateDirectory(pdfOut);
AppBuilder.Configure<App>().UseSkia().UseHeadless(new AvaloniaHeadlessPlatformOptions { UseHeadlessDrawing = false }).SetupWithoutStarting();

var scenes = new List<object>();
int n = 0;
// Giữ nguyên trạng thái của người dùng: màn chào (da_chao.txt) + bố cục (bo_cuc.txt) – quay xong trả lại
var appData = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "InAnG8");
var keep = new[] { "da_chao.txt", "bo_cuc.txt", "ten_tren_ban_in.txt" }.ToDictionary(f => f, f => File.Exists(Path.Combine(appData, f)) ? File.ReadAllBytes(Path.Combine(appData, f)) : null);
foreach (var f in keep.Keys) try { File.Delete(Path.Combine(appData, f)); } catch { }
var w = new MainWindow { Width = 1400, Height = 850 };
w.Show();
var vm = (MainViewModel)w.DataContext!;
vm.Names.Clear();   // quay với tên trống (giữ tên trong từng file); tên của người dùng trả lại khi xong (keep)

void Pump(int ms = 250) { var e = DateTime.Now.AddMilliseconds(ms); while (DateTime.Now < e) { Dispatcher.UIThread.RunJobs(); Thread.Sleep(15); } }
double[]? R(Control? c)
{
    if (c == null) return null;
    var p = c.TranslatePoint(new Point(0, 0), w); if (p == null) return null;
    return new[] { p.Value.X, p.Value.Y, c.Bounds.Width, c.Bounds.Height };
}
double[]? RU(params Control?[] cs)
{
    var rs = cs.Select(R).Where(r => r != null).ToList(); if (rs.Count == 0) return null;
    double x0 = rs.Min(r => r![0]), y0 = rs.Min(r => r![1]), x1 = rs.Max(r => r![0] + r[2]), y1 = rs.Max(r => r![1] + r[3]);
    return new[] { x0, y0, x1 - x0, y1 - y0 };
}
void Shot(string cap, object? target = null, double hold = 3.0, bool click = false, string step = "")
{
    Pump();
    var f = w.CaptureRenderedFrame(); var name = $"{n++:D4}.png"; f!.Save(Path.Combine(outDir, name));
    scenes.Add(new { img = name, cap, rect = target is double[] d ? d : R(target as Control), hold, click, step });
    Console.WriteLine($"{name} {(target == null ? "-" : "x")} {cap}");
}
void WaitRec(Task t, string cap, string step, double every = 900, double hold = 0.45)
{
    var last = DateTime.MinValue;
    while (!t.IsCompleted)
    {
        Dispatcher.UIThread.RunJobs();
        if ((DateTime.Now - last).TotalMilliseconds > every) { Shot(cap, null, hold, false, step); last = DateTime.Now; }
        Thread.Sleep(30);
    }
    Pump(); t.GetAwaiter().GetResult();
}
void WaitBusy(Func<bool> busy, string cap, string step, int maxSec = 900)
{
    var end = DateTime.Now.AddSeconds(maxSec); var last = DateTime.MinValue; Pump(400);
    while (busy() && DateTime.Now < end)
    {
        Dispatcher.UIThread.RunJobs();
        if ((DateTime.Now - last).TotalMilliseconds > 900) { Shot(cap, null, 0.45, false, step); last = DateTime.Now; }
        Thread.Sleep(30);
    }
    Pump(400);
}
IEnumerable<T> All<T>(Visual root) where T : Visual => root.GetVisualDescendants().OfType<T>().Where(x => x.IsEffectivelyVisible);
Button Btn(string text, Visual? root = null) => All<Button>(root ?? w).First(b => b.Content is string s && (s == text || s.StartsWith(text)));
T ByCtx<T>(object ctx) where T : Control => All<T>(w).First(c => ReferenceEquals(c.DataContext, ctx));
void ClickPt(Point pt)
{
    w.MouseMove(pt, RawInputModifiers.None); w.MouseDown(pt, MouseButton.Left, RawInputModifiers.None); w.MouseUp(pt, MouseButton.Left, RawInputModifiers.None);
    Pump(300);
}
void Click(Control c) { var r = R(c)!; ClickPt(new Point(r[0] + r[2] / 2, r[1] + r[3] / 2)); }
void ClickAt(Control c, double dx, double dy) { var r = R(c)!; ClickPt(new Point(r[0] + dx, r[1] + dy)); }
Control Header(TreeViewItem it) => it.GetVisualDescendants().OfType<Control>().FirstOrDefault(c => c.Name == "PART_HeaderPresenter") ?? it;
Control? Up(Control? c, int k = 1) { for (int i = 0; i < k && c != null; i++) c = c.Parent as Control; return c; }
// Kéo thanh chia vùng: giữ chuột ở giữa thanh, rê dx/dy theo từng bước, chụp mỗi bước (con trỏ dính theo)
double Drag(Control sp, double dx, double dy, string cap, string step, int steps = 12)
{
    var r = R(sp)!; var p0 = new Point(r[0] + r[2] / 2, r[1] + Math.Min(r[3] / 2, 300));
    w.MouseMove(p0, RawInputModifiers.None); Pump(250);   // rê vào: thanh đổi màu nhấn
    Shot(cap, new[] { r[0] - 2, r[1], r[2] + 4, r[3] }, 2.5, false, step);
    w.MouseDown(p0, MouseButton.Left, RawInputModifiers.None); Pump(100);
    for (int i = 1; i <= steps; i++)
    {
        var p = new Point(p0.X + dx * i / steps, p0.Y + dy * i / steps);
        w.MouseMove(p, RawInputModifiers.LeftMouseButton); Pump(60);
        var f = w.CaptureRenderedFrame(); var name = $"{n++:D4}.png"; f!.Save(Path.Combine(outDir, name));
        scenes.Add(new { img = name, cap, rect = (double[]?)null, hold = 0.12, click = false, step, cur = new[] { p.X, p.Y }, drag = true });
    }
    var pe = new Point(p0.X + dx, p0.Y + dy);
    w.MouseUp(pe, MouseButton.Left, RawInputModifiers.None); Pump(200);
    Console.WriteLine($"keo {cap[..Math.Min(30, cap.Length)]}: thanh {r[0]:0},{r[1]:0} -> {R(sp)![0]:0},{R(sp)![1]:0}");
    return dx != 0 ? R(sp)![0] - r[0] : R(sp)![1] - r[1];   // quãng thực kéo được (vùng có bề rộng tối thiểu)
}
List<GridSplitter> Splits(bool rows = false) => All<GridSplitter>(w).Where(g => (g.ResizeDirection == GridResizeDirection.Rows) == rows).OrderBy(g => R(g)![0]).ToList();
void Resize(double ww, double hh, string cap, string step, double hold)
{
    w.Width = ww; w.Height = hh; Pump(400);
    Shot(cap, null, hold, false, step);
}

var hostFile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "InAnG8", "may_in_nen.txt");
var hostSaved = File.Exists(hostFile) ? File.ReadAllText(hostFile) : null;
vm.HostChoice = 0; Pump();   // quay tab 1 bằng «Tự chọn» (Excel)
var t1 = vm.Tab1; var t2 = vm.Tab2;
t1.OpenFolderAfter = false; t2.OpenFolderAfter = false;
var thcDir = Path.GetDirectoryName(Path.GetFullPath(thc))!;
t2.CanOpen = p => p.StartsWith(thcDir, StringComparison.OrdinalIgnoreCase);

// ===== Mở đầu =====
Shot("In ấn dự toán G8 – bản 8. Sau khi cài, mở phần mềm từ biểu tượng «In ấn dự toán G8» trên Desktop.", null, 4, false, "Mở đầu");
if (vm.ShowWelcome)
{
    var title = All<TextBlock>(w).First(t => t.Text == "In ấn dự toán G8" && t.FontSize >= 20);
    var card = title.FindAncestorOfType<Border>()!;
    Shot("Lần đầu mở, app hiện màn chào: 3 bước dùng, phiên bản, và nút xem video này.", card, 5, false, "Mở đầu");
    var pk = All<TextBlock>(w).FirstOrDefault(t => t.Text == "Phím tắt");
    if (pk != null) Shot("Bảng phím tắt: Ctrl+1 / Ctrl+2 đổi tab, Ctrl+O thêm file, F5 xem trước, Ctrl+Enter xuất, Ctrl+L bật / tắt nhật ký, F1 mở lại màn chào.", pk.FindAncestorOfType<Border>(), 6, false, "Mở đầu");
    var bd = Btn("Bắt đầu");
    Shot("Bấm «Bắt đầu» để vào app. Lần sau mở không hiện nữa.", bd, 3, true, "Mở đầu");
    Click(bd);
    if (vm.ShowWelcome) vm.DismissWelcome();
    Pump();
}
Shot("Có 2 tab: «In file / thư mục» và «In theo file tổng».", All<TabControl>(w).First(), 3.5, false, "Mở đầu");
// ===== Máy in nền =====
var SH = "Máy in nền: Excel hoặc LibreOffice";
var hostBtn = All<Button>(w).First(b => b.Name == "HostButton");
Shot("Góc phải trên ghi máy in nền đang dùng. Máy có Excel thì dùng Excel; không có thì dùng LibreOffice (miễn phí).", hostBtn, 4.5, false, SH);
Click(hostBtn); Pump(500);
var hostCombo = w.GetVisualDescendants().OfType<ComboBox>().Concat(TopLevel.GetTopLevel(w)!.GetVisualDescendants().OfType<ComboBox>()).FirstOrDefault(c => ReferenceEquals(c.ItemsSource, vm.HostChoices));
Shot("Bấm vào đó để chọn: Tự chọn / Microsoft Excel / LibreOffice. Cài thêm Excel hoặc LibreOffice thì bấm «Kiểm tra lại».", (Control?)hostCombo?.Parent ?? hostBtn, 5, false, SH);
w.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null); Pump(300);
var helpBtn = All<Button>(w).First(b => b.Name == "HelpButton");
Shot("Nút «?» cạnh đó: mở lại màn chào (F1), xem video hướng dẫn, và «Bố cục mặc định».", helpBtn, 3, true, "Mở đầu");
Click(helpBtn); Pump(500);
var mi = TopLevel.GetTopLevel(w)!.GetVisualDescendants().OfType<MenuItem>().Concat(w.GetVisualDescendants().OfType<MenuItem>()).FirstOrDefault();
Shot("«Bố cục mặc định» trả cỡ cửa sổ và độ rộng các vùng về như lúc mới cài (app tự nhớ bố cục cho lần mở sau).", (Control?)mi?.Parent ?? helpBtn, 5, false, "Mở đầu");
w.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null); Pump(300);

// ===== TAB 1 =====
var S1 = "Tab 1 – In file / thư mục";
Shot("Bấm «+ Thêm thư mục» (hoặc «+ Thêm file», hoặc kéo-thả file / thư mục vào danh sách).", Btn("+ Thêm thư mục"), 3.5, true, S1);
WaitRec(t1.AddPathsAsync(new[] { Path.GetFullPath(test5) }), "Đang nhận diện các file dự toán…", S1, 500, 0.4);
var tree = All<TreeView>(w).First(t => t.Name == "FileTree");
Shot("App tự nhận diện từng file: 1 hạng mục, nhiều hạng mục, hay không phải dự toán G8. Ô tick = có in file đó.", tree, 4.5, false, S1);

var f1 = t1.Files.First(f => f.Name.StartsWith("9.2b"));
var it1 = ByCtx<TreeViewItem>(f1);
Shot("Bấm vào tên file để chỉnh sheet cần in.", Header(it1), 2.5, true, S1);
ClickAt(Header(it1), 120, 14);
Console.WriteLine("chon f1 bang click: " + (t1.Selected == f1));
if (t1.Selected != f1) t1.Selected = f1;
Pump();
var sh1 = All<ItemsControl>(w).FirstOrDefault(i => ReferenceEquals(i.ItemsSource, f1.Sheets1));
Shot("File 1 hạng mục: tick sheet cần in; nút ▲ ▼ đổi thứ tự sheet trong PDF.", sh1, 4, false, S1);
var so6 = f1.Sheets1.First(s => s.Code == 6);
var cb6 = All<CheckBox>(w).FirstOrDefault(c => ReferenceEquals(c.DataContext, so6));
if (cb6 != null && cb6.IsEnabled)
{
    Shot("Ví dụ: tick thêm sheet «" + so6.Label + "» (sheet nào không có trong file thì bị khóa).", cb6, 3, true, S1);
    Click(cb6);
    Console.WriteLine("tick so6: " + so6.On);
    var up = All<Button>(w).First(b => b.Content as string == "▲" && ReferenceEquals(b.DataContext, so6));
    Shot("Bấm ▲ để đưa sheet lên trước.", up, 2.5, true, S1);
    Click(up);
    Shot("Thứ tự in đã đổi.", sh1, 2.5, false, S1);
    Click(All<Button>(w).First(b => b.Content as string == "▼" && ReferenceEquals(b.DataContext, so6)));
    Click(All<CheckBox>(w).First(c => ReferenceEquals(c.DataContext, so6)));
    Console.WriteLine("tra lai: " + f1.Sel1String());
}

var fN = t1.Files.First(f => f.Name.StartsWith("1d"));
var itN = ByCtx<TreeViewItem>(fN);
Shot("File nhiều hạng mục: bấm vào tên file…", Header(itN), 2.5, true, S1);
ClickAt(Header(itN), 120, 14);
if (t1.Selected != fN) t1.Selected = fN;
Pump();
var hmIc = All<ItemsControl>(w).FirstOrDefault(i => ReferenceEquals(i.ItemsSource, fN.Hms) && i.FindAncestorOfType<TreeView>() == null);
var grid = RU(hmIc, All<Button>(w).First(b => b.Content as string == "THKP"), All<TextBlock>(w).First(t => t.Text != null && t.Text.StartsWith("Chọn sheet theo từng")));
Shot("…hiện lưới Hạng mục × Sheet. Mặc định như bản 7.1: Giá tháng (GT) chỉ HM cuối, Thiết bị (TB) chỉ HM lắp đặt / thiết bị.", grid, 5, false, S1);
var colGT = All<Button>(w).First(b => b.Content as string == "GT");
Shot("Bấm tiêu đề cột (vd «GT») để chọn / bỏ cả cột.", colGT, 3, true, S1);
Click(colGT);
Shot("Cả cột GT đã được chọn cho mọi hạng mục.", grid, 2.5, false, S1);
Click(colGT);
Console.WriteLine("custN: " + fN.CustNString(false));
var ordN = All<ItemsControl>(w).FirstOrDefault(i => ReferenceEquals(i.ItemsSource, fN.OrderN));
Shot("Thứ tự các sheet trong PDF của mỗi hạng mục đổi ở đây bằng ▲ ▼.", ordN, 3.5, false, S1);
Shot("Bỏ tick ở cây bên trái = không in file / hạng mục đó.", tree, 3.5, false, S1);

// ===== Tên trên bản in (FR-027, như 7.1) =====
var ST = "Tên trên bản in";
Control CN(string name) => All<Control>(w).First(c => c.Name == name);
Shot("Thanh «Tên trên bản in» ở trên cùng: đổi tên Dự án / Công trình trên bản in cho MỌI file (cả tab file tổng). Chỉ đổi trên PDF, file gốc không đổi.", CN("NamesBar"), 5, false, ST);
Shot("Ô để trống = giữ tên trong từng file (chữ mờ ghi tên đang in theo file đang chọn).", CN("NameCongTrinhBox"), 3.5, false, ST);
if (vm.Names.HasConflicts)
{
    var cb = (Button)CN("NameConflictButton");
    Shot("Các file ghi tên khác nhau thì hiện nút cảnh báo «" + vm.Names.ConflictText + "».", cb, 3, true, ST);
    Click(cb); Pump(400);
    Shot("Bảng tên lệch: nhóm theo tên, mỗi nhóm có danh sách file và nút «Dùng tên này cho tất cả».", null, 5, false, ST);
    var g0 = vm.Names.Conflicts.First(g => g.HasValue);
    var useBtn = All<Button>(w).First(b => b.Content as string == "Dùng tên này cho tất cả" && ReferenceEquals(b.DataContext, g0));
    Shot("Bấm «Dùng tên này cho tất cả»: tên này điền vào ô chung, mọi file in cùng một tên.", useBtn, 3.5, true, ST);
    Click(useBtn); Pump(400);
    var closeBtn = All<Button>(w).FirstOrDefault(b => b.Name == "ConflictCloseButton");
    if (closeBtn != null) { Click(closeBtn); Pump(300); }
    Shot("Ô Công trình đã có tên chung; thanh tô nhấn «Đang ghi đè». Nút «Xoá» = về tên trong từng file.", CN("NamesBar"), 4, false, ST);
}
var hmBox = All<TextBox>(w).FirstOrDefault(tb => ReferenceEquals(tb.DataContext, fN.Hms[Math.Min(1, fN.Hms.Count - 1)]));
if (hmBox != null)
{
    Shot("Đổi tên hạng mục: sửa ngay ô tên trên lưới.", hmBox, 3, true, ST);
    fN.Hms[Math.Min(1, fN.Hms.Count - 1)].TenMoi = "Hạng mục đổi tên khi in"; Pump(300);
    Shot("Tên đã đổi hiện chữ nghiêng + chấm màu, cây ghi «đã đổi tên». Chuột phải hoặc nút ↺ = về tên gốc.", Up(hmBox, 2), 4.5, false, ST);
}
if (All<Expander>(w).FirstOrDefault(e => e.Name == "FileNamesExpander") is { } fx)
{
    Shot("Khung «Tên trên bản in (file này)»: tên SẼ IN của file đang chọn và nguồn của tên.", fx, 3.5, true, ST);
    fx.IsExpanded = true; Pump(400);
    Shot("Gõ vào ô «Ghi đè riêng file này» để chỉ file này in tên khác; «Bỏ ghi đè» = theo tên chung.", fx, 4.5, false, ST);
    fx.IsExpanded = false; Pump(300);
}

// Tùy chọn chung
t1.OutFolder = Path.GetFullPath(pdfOut);
var outBox = All<TextBox>(w).First(tb => tb.Watermark as string == "Mặc định: cạnh file gốc");
Shot("«Lưu vào»: để trống thì PDF nằm cạnh file gốc; bấm «Chọn» để chọn thư mục khác.", Up(outBox), 4, false, S1);
var ghep = All<RadioButton>(w).First(r => r.Content as string == "Ghép 1 PDF");
Shot("File nhiều HM: «Mỗi HM 1 PDF» hoặc «Ghép 1 PDF». Bên dưới: tên PDF kèm tên HM, cột Tổng cộng, mở thư mục sau khi xuất.", Up(ghep, 2), 5, false, S1);

var paperCb = All<ComboBox>(w).FirstOrDefault(c => ReferenceEquals(c.ItemsSource, t1.PaperChoices));
if (paperCb != null)
{
    Shot("«Khổ giấy»: A4 (mặc định, như bản 7.1) hoặc A3 – áp cho mọi sheet; hướng dọc / ngang vẫn theo từng sheet.", RU(paperCb, Up(paperCb)), 4.5, true, S1);
    paperCb.SelectedIndex = 1; Pump();
    Shot("Ví dụ chọn A3.", paperCb, 2.5, false, S1);
}
// Xem trước
var pvb = Btn("Xem trước");
Shot("Bấm «Xem trước» để xem PDF của file đang chọn trước khi xuất.", pvb, 3, true, S1);
Click(pvb);
WaitBusy(() => t1.PreviewBusy, "Đang in thử bằng Excel chạy ngầm…", S1);
var prev = All<Control>(w).First(c => c.GetType().Name == "PreviewView");
Shot("Bản xem trước hiện cả tờ giấy và khổ giấy («" + t1.Preview.PaperText + "»). Lật trang bằng 2 nút mũi tên; phóng to / thu nhỏ bằng − , Vừa , +.", prev, 5.5, false, S1);
var nxt = All<Button>(prev).First(b => b.Content as string == "▶");
Click(nxt); Click(nxt);
Pump(1200);
Shot("Trang tiếp theo.", nxt, 2.5, true, S1);
Shot("Chống trang lẻ: trang cuối của sheet chỉ còn 1–2 dòng thì app tự co tỉ lệ in một chút (không quá 10 %) cho dồn lên trang trước; còn 3–5 dòng thì ngắt trang sớm cho trang cuối đủ 6 dòng.", prev, 7, false, S1);
if (paperCb != null) { paperCb.SelectedIndex = 0; Pump(); Shot("Đổi lại A4 (đổi khổ thì bấm «Xem trước» lại để xem khổ mới).", paperCb, 3, false, S1); }

// Co kéo vùng – tab 1
var SK = "Co kéo các vùng";
var sp1 = Splits();
var m0 = Drag(sp1[0], -120, 0, "Khe bên trái (có 3 chấm): rê chuột vào – khe đổi màu xanh, con trỏ thành ↔ – giữ chuột và kéo để thu hẹp danh sách file.", SK);
var m1 = Drag(Splits()[1], -300, 0, "Muốn xem trước to hơn: kéo khe bên phải sang trái.", SK);
Shot("Vùng xem trước đã rộng ra; vùng giữa co lại.", prev, 3, false, SK);
Shot("Mỗi vùng có bề rộng tối thiểu, kéo quá thì dừng lại. Nháy đúp vào khe để trả về bề rộng mặc định.", null, 4, false, SK);
Drag(Splits()[1], -m1, 0, "Kéo lại như cũ.", SK, 8);
Drag(Splits()[0], -m0, 0, "Kéo lại như cũ.", SK, 8);

// Xuất: chỉ giữ 2 file
foreach (var f in t1.Files) if (f != f1 && f != fN) f.IsChecked = false;
Pump();
Shot("Để thử nhanh: chỉ tick 2 file. Nút Xuất ghi số file sẽ xuất.", tree, 3.5, false, S1);
var exp = All<Button>(w).First(b => b.Content is string s && s.StartsWith("Xuất"));
Shot("Bấm «" + exp.Content + "». Nút «■ Dừng» để hủy giữa chừng.", exp, 3, true, S1);
Click(exp);
WaitBusy(() => t1.Exporting, "Đang xuất… thanh tiến độ và nhật ký hiện bên dưới.", S1);
Shot("Xuất xong: trạng thái từng file hiện ở danh sách, chi tiết ở «Nhật ký».", All<Control>(w).FirstOrDefault(c => c.Name == "LogList") ?? tree, 5, false, S1);
var outs = Directory.GetFiles(pdfOut, "*.pdf");
Console.WriteLine("PDF tab1: " + outs.Length + " -> " + string.Join(" | ", outs.Select(Path.GetFileName)));
var spLog = Splits(true).FirstOrDefault();
if (spLog != null)
{
    Drag(spLog, 0, -170, "Khung Nhật ký: kéo mép trên của khung lên / xuống để đổi chiều cao.", "Co kéo các vùng");
    Shot("Nút «Nhật ký» ở góc phải dưới để mở / đóng khung này.", Btn("Nhật ký"), 3, false, "Co kéo các vùng");
}
vm.LogVisible = false; Pump();

// ===== TAB 2 =====
var S2 = "Tab 2 – In theo file tổng";
var tabs = All<TabControl>(w).First();
var tabItem2 = All<TabItem>(w).First(t => t.Header as string == "In theo file tổng");
Shot("Sang tab «In theo file tổng»: in các file chi tiết được link trong file tổng hợp.", tabItem2, 3.5, true, S2);
Click(tabItem2);
Console.WriteLine("tab click: " + tabs.SelectedIndex);
if (tabs.SelectedIndex != 1) tabs.SelectedIndex = 1;
Pump();
var chonSum = All<Button>(w).First(b => b.Content as string == "Chọn");
Shot("Bấm «Chọn» để chọn file tổng hợp (.xls / .xlsx / .xlsm).", chonSum, 3, true, S2);
WaitRec(t2.LoadSumAsync(Path.GetFullPath(thc)), "App đọc file tổng, tự chọn sheet nhiều link nhất rồi quét link…", S2, 900, 0.45);
WaitBusy(() => t2.Busy, "Đang quét link và nhận diện file nguồn…", S2);
var sheetCombo = All<ComboBox>(w).FirstOrDefault();
Shot("Sheet tổng hợp được tự chọn. Đổi sheet thì bấm «Quét link» lại.", Up(sheetCombo), 4, false, S2);
var tree2 = All<TreeView>(w).First();
Shot("Cây mục theo file tổng, có cột giá trị. Tick = có in. Nút Chọn hết / Bỏ hết / Mở / Thu ở trên.", tree2, 5, false, S2);
var defCb = All<Avalonia.Controls.Primitives.ToggleButton>(w).FirstOrDefault(c => c.DataContext is SheetOption);
Shot("Hàng «Mặc định»: các sheet in cho mọi mục khi chưa chỉnh riêng.", Up(defCb, 2), 3.5, false, S2);

TongNode? Walk(IEnumerable<TongNode> ns, Func<TongNode, bool> p) { foreach (var x in ns) { if (p(x)) return x; var r = Walk(x.Children, p); if (r != null) return r; } return null; }
var leaf = Walk(t2.Roots, x => x.Item is { CanSel: true })!;
var leaf2 = Walk(t2.Roots, x => x.Item is { CanSel: true } && x != leaf && x.Item.FullPath != leaf.Item!.FullPath)!;
Pump();
var li = All<TreeViewItem>(w).FirstOrDefault(c => ReferenceEquals(c.DataContext, leaf));
if (li != null) { Shot("Bấm một mục (lá) để xem chi tiết.", Header(li), 2.5, true, S2); ClickAt(Header(li), 150, 12); }
Console.WriteLine("chon la bang click: " + (t2.Selected == leaf));
if (t2.Selected != leaf) t2.Selected = leaf;
Pump();
var detail = All<TextBlock>(w).FirstOrDefault(t => t.Text == "File nguồn:");
Shot("Chi tiết mục: file nguồn, vị trí link, hạng mục, giá trị.", Up(detail), 4, false, S2);
var sheetLbl = All<TextBlock>(w).FirstOrDefault(t => t.Text == "Sheet & hướng in của mục:");
Shot("Chỉnh sheet và hướng in riêng cho mục này. «Về mặc định» / «Áp cho mọi mục».", RU(sheetLbl, Btn("Về mặc định"), Btn("Áp cho mọi mục")), 4.5, false, S2);
var oriBtn = All<Button>(w).FirstOrDefault(b => b.DataContext is SheetOption so && b.Content as string == so.OriText);
if (oriBtn != null)
{
    Shot("Bấm nút hướng in để đổi Tự động → Dọc → Ngang.", oriBtn, 3, true, S2);
    Click(oriBtn);
    Shot("Đã đổi hướng in của sheet này.", oriBtn, 2, false, S2);
    Click(Btn("Về mặc định"));
}
Click(hostBtn); Pump(500);
var hostCombo2 = w.GetVisualDescendants().OfType<ComboBox>().FirstOrDefault(c => ReferenceEquals(c.ItemsSource, vm.HostChoices));
if (hostCombo2 != null) hostCombo2.SelectedIndex = 2; else vm.HostChoice = 2;
Pump(400);
Shot("Thử máy in nền LibreOffice: chọn «LibreOffice» (máy không có Excel thì app tự dùng LibreOffice).", (Control?)hostCombo2?.Parent ?? hostBtn, 4.5, false, SH);
w.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null); Pump(300);
Shot("Góc phải đã ghi «" + vm.HostText + "». Bản in qua LibreOffice giống Excel, chỉ có thể lệch 1–2 trang ở file dài.", hostBtn, 4, false, SH);
var pv2 = Btn("Xem trước mục");
Shot("Bấm «Xem trước mục».", pv2, 2.5, true, S2);
Click(pv2);
WaitBusy(() => t2.PreviewBusy, "Đang in thử mục này bằng LibreOffice chạy ngầm…", S2);
var prev2 = All<Control>(w).Last(c => c.GetType().Name == "PreviewView");
Shot("Bản xem trước của mục.", prev2, 4, false, S2);
var sp2 = Splits();
var n0 = Drag(sp2[0], -200, 0, "Tab 2 cũng co kéo được: kéo khe bên trái để thu hẹp cây mục…", "Co kéo các vùng");
var n1 = Drag(Splits()[1], -200, 0, "…và khe bên phải để nới rộng bản xem trước.", "Co kéo các vùng");
Shot("Ba vùng tự chia lại bề rộng.", null, 3, false, "Co kéo các vùng");
Drag(Splits()[1], -n1, 0, "Kéo lại như cũ.", "Co kéo các vùng", 8);
Drag(Splits()[0], -n0, 0, "Kéo lại như cũ.", "Co kéo các vùng", 8);

// Xuất 2 mục
Click(Btn("Bỏ hết"));
leaf.IsChecked = true; leaf2.IsChecked = true; Pump();
Shot("Để thử nhanh: bấm «Bỏ hết» rồi tick 2 mục.", tree2, 3.5, false, S2);
t2.OutFolder = Path.GetFullPath(Path.Combine(pdfOut, "tong"));
var exp2 = Btn("Xuất PDF");
Shot("«Lưu vào» để trống = thư mục PDF cạnh file tổng. Bấm «Xuất PDF».", exp2, 3, true, S2);
Click(exp2);
WaitBusy(() => t2.Busy, "Đang xuất các mục đã tick…", S2);
var rep = All<TextBlock>(w).FirstOrDefault(t => t.Text == "Báo cáo lần xuất gần nhất:");
Shot("Xuất xong: báo cáo hiện bên dưới; nút «Báo cáo» mở file báo cáo đầy đủ.", Up(rep), 5, false, S2);
var outs2 = Directory.Exists(t2.OutFolder) ? Directory.GetFiles(t2.OutFolder, "*.pdf", SearchOption.AllDirectories) : Array.Empty<string>();
Console.WriteLine("PDF tab2: " + outs2.Length + " -> " + string.Join(" | ", outs2.Select(Path.GetFileName)));
// Thu nhỏ cửa sổ
var SW = "Đổi cỡ cửa sổ";
if (vm.LogVisible)
{
    var dong = All<Button>(w).First(b => b.Content as string == "Đóng");
    Shot("Bấm «Đóng» để thu khung Nhật ký lại.", dong, 2.5, true, SW);
    Click(dong);
}
Shot("Kéo góc / mép cửa sổ để thu nhỏ hoặc phóng to; các vùng tự co giãn theo.", null, 3, false, SW);
foreach (var (ww, hh) in new[] { (1340.0, 820.0), (1260.0, 780.0), (1180.0, 740.0), (1100.0, 700.0), (1000.0, 650.0) })
    Resize(ww, hh, "Kéo góc / mép cửa sổ để thu nhỏ hoặc phóng to; các vùng tự co giãn theo.", SW, 0.35);
Shot("Cỡ nhỏ nhất 1000 × 650: mọi nút vẫn thấy đủ, không vùng nào đè lên nhau.", null, 4, false, SW);
foreach (var (ww, hh) in new[] { (1100.0, 700.0), (1250.0, 775.0), (1400.0, 850.0) })
    Resize(ww, hh, "Phóng to lại.", SW, 0.35);
Shot("Cỡ cửa sổ, tab đang mở và độ rộng các vùng được nhớ cho lần mở sau. Muốn trả về mặc định: «?» → «Bố cục mặc định».", helpBtn, 5, false, SW);
Shot("Hết phần hướng dẫn. Tắt app thì Excel / LibreOffice chạy ngầm cũng tự đóng. Xem lại video này ở biểu tượng «Video hướng dẫn In ấn G8».", null, 5, false, "Kết thúc");

File.WriteAllText(Path.Combine(outDir, "scenes.json"), JsonSerializer.Serialize(scenes, new JsonSerializerOptions { WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }), Encoding.UTF8);
w.Close(); Pump(800);
try { if (hostSaved != null) File.WriteAllText(hostFile, hostSaved); else File.Delete(hostFile); } catch { }
foreach (var (f, data) in keep)
    try { var fp = Path.Combine(appData, f); if (data != null) File.WriteAllBytes(fp, data); else File.Delete(fp); } catch { }
Console.WriteLine("xong");
