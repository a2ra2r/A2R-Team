import 'dart:async';
import 'dart:convert';
import 'dart:io';
import 'dart:ui' as ui;
import 'package:flutter/material.dart';
import 'package:flutter/services.dart';
import 'package:shared_preferences/shared_preferences.dart';
import 'package:excel/excel.dart' as xls;
import 'package:path_provider/path_provider.dart';
import 'package:permission_handler/permission_handler.dart';
import 'package:share_plus/share_plus.dart';
import 'package:open_filex/open_filex.dart';
import 'package:archive/archive.dart';
import 'package:xml/xml.dart';

Future<void> main() async {
  WidgetsFlutterBinding.ensureInitialized();
  await TeamTheme.load();
  runApp(const A2RTeamApp());
}

class A2RTeamApp extends StatefulWidget {
  const A2RTeamApp({super.key});

  @override
  State<A2RTeamApp> createState() => _A2RTeamAppState();
}

class _A2RTeamAppState extends State<A2RTeamApp> with WidgetsBindingObserver {
  @override
  void initState() {
    super.initState();
    WidgetsBinding.instance.addObserver(this);
    TeamTheme.platform =
        WidgetsBinding.instance.platformDispatcher.platformBrightness;
    TeamTheme.rev.addListener(_onTheme);
  }

  @override
  void dispose() {
    TeamTheme.rev.removeListener(_onTheme);
    WidgetsBinding.instance.removeObserver(this);
    super.dispose();
  }

  @override
  void didChangePlatformBrightness() {
    TeamTheme.platform =
        WidgetsBinding.instance.platformDispatcher.platformBrightness;
    if (TeamTheme.mode == 'system') TeamTheme.rev.value++;
  }

  /// v19: تغيير الثيم — كل الشاشات المفتوحة بتتبني تاني بالألوان الجديدة.
  void _onTheme() {
    if (!mounted) return;
    setState(() {});
    void rebuild(Element el) {
      el.markNeedsBuild();
      el.visitChildren(rebuild);
    }

    (context as Element).visitChildren(rebuild);
  }

  @override
  Widget build(BuildContext context) {
    return MaterialApp(
      title: 'A2R Team',
      debugShowCheckedModeBanner: false,
      theme: TeamTheme.themeData(),
      builder: (context, child) {
        return Directionality(
          textDirection: TextDirection.rtl,
          child: child!,
        );
      },
      home: const MainHomeScreen(),
    );
  }
}

// ==================== MODELS ====================

class Employee {
  String id;
  String name;
  String unit;
  String role; // أساسي | جوكر | مشرف
  String gov;
  bool showInJokerTable;
  int annualBalance; // الرصيد القديم (قبل أرصدة السنين) — بيستخدم لو مفيش رصيد للسنة
  int casualBalance;
  /// رصيد خاص بالموظف لكل سنة (للأقدم): {"2027": {"annual": 21, "casual": 7}}
  Map<String, Map<String, int>> yearBalances;

  Employee({
    required this.id,
    required this.name,
    required this.unit,
    required this.role,
    this.gov = '',
    this.showInJokerTable = false,
    this.annualBalance = 15,
    this.casualBalance = 6,
    Map<String, Map<String, int>>? yearBalances,
  }) : yearBalances = yearBalances ?? {};

  Map<String, dynamic> toJson() => {
        'id': id,
        'name': name,
        'unit': unit,
        'role': role,
        'gov': gov,
        'showInJokerTable': showInJokerTable,
        'annualBalance': annualBalance,
        'casualBalance': casualBalance,
        if (yearBalances.isNotEmpty) 'yearBalances': yearBalances,
      };

  factory Employee.fromJson(Map<String, dynamic> j) => Employee(
        id: j['id'] ?? DateTime.now().millisecondsSinceEpoch.toString(),
        name: j['name'] ?? '',
        unit: j['unit'] ?? '',
        role: j['role'] ?? 'أساسي',
        gov: j['gov'] ?? '',
        showInJokerTable: j['showInJokerTable'] ?? isJokerRole('${j['role'] ?? ''}'),
        annualBalance: (j['annualBalance'] is int)
            ? j['annualBalance']
            : int.tryParse('${j['annualBalance'] ?? 15}') ?? 15,
        casualBalance: (j['casualBalance'] is int)
            ? j['casualBalance']
            : int.tryParse('${j['casualBalance'] ?? 6}') ?? 6,
        yearBalances: parseYearBalances(j['yearBalances']),
      );
}

class DailyRecord {
  String id;
  String date; // yyyy-MM-dd
  String employeeId;
  String employeeName;
  String unit;
  String type; // اعتيادي | عارضة | مرضي | غياب | تأخير | جزاء إداري
  String penaltyReason;
  String notes;
  String coveredBy;
  String groupId; // طلب إجازة أكتر من يوم اتعمل مرة واحدة
  bool groupStart; // أول يوم في الطلب

  DailyRecord({
    required this.id,
    required this.date,
    required this.employeeId,
    required this.employeeName,
    required this.unit,
    required this.type,
    this.penaltyReason = '',
    this.notes = '',
    this.coveredBy = '',
    this.groupId = '',
    this.groupStart = false,
  });

  Map<String, dynamic> toJson() => {
        'id': id,
        'date': date,
        'employeeId': employeeId,
        'employeeName': employeeName,
        'unit': unit,
        'type': type,
        'penaltyReason': penaltyReason,
        'notes': notes,
        'coveredBy': coveredBy,
        'groupId': groupId,
        'groupStart': groupStart,
      };

  factory DailyRecord.fromJson(Map<String, dynamic> j) => DailyRecord(
        id: j['id'] ?? '',
        date: j['date'] ?? '',
        employeeId: j['employeeId'] ?? '',
        employeeName: j['employeeName'] ?? '',
        unit: j['unit'] ?? '',
        type: j['type'] ?? 'اعتيادي',
        penaltyReason: j['penaltyReason'] ?? '',
        notes: j['notes'] ?? '',
        coveredBy: j['coveredBy'] ?? '',
        groupId: j['groupId'] ?? '',
        groupStart: j['groupStart'] == true,
      );
}

/// رقم طلب الأيام المتعددة: الجديد محفوظ في groupId، والقديم كان
/// بيتحفظ في رقم السجل نفسه على شكل base_0 وbase_1 وهكذا.
String recordGroupId(DailyRecord r) {
  if (r.groupId.isNotEmpty) return r.groupId;
  final m = RegExp(r'^(\d+)_(\d+)$').firstMatch(r.id);
  return m == null ? '' : m.group(1)!;
}

bool isRecordGroupStart(DailyRecord r) {
  if (r.groupId.isNotEmpty) return r.groupStart;
  return RegExp(r'^\d+_0$').hasMatch(r.id);
}

/// أيام الطلب كله لو السجل ده أول يوم فيه واتعملوا كلهم منه مرة واحدة،
/// وبشرط الأيام متتالية يوم ورا يوم من غير أي فاصل — لا يوم عمل
/// ولا جمعة بينهم. لو الشرط مش متحقق بيرجع السجل لوحده بس.
List<DailyRecord> wholeLeaveRequestRecords(
    List<DailyRecord> records, DailyRecord r) {
  if (!isRecordGroupStart(r)) return [r];
  final gid = recordGroupId(r);
  if (gid.isEmpty) return [r];
  final group = records
      .where((e) =>
          recordGroupId(e) == gid &&
          e.employeeId == r.employeeId &&
          e.type == r.type)
      .toList()
    ..sort((a, b) => a.date.compareTo(b.date));
  if (group.length < 2 || group.first.id != r.id) return [r];
  for (var i = 1; i < group.length; i++) {
    final prev = DateTime.tryParse(group[i - 1].date);
    final cur = DateTime.tryParse(group[i].date);
    if (prev == null || cur == null) return [r];
    final diff = DateTime(cur.year, cur.month, cur.day)
        .difference(DateTime(prev.year, prev.month, prev.day))
        .inDays;
    if (diff != 1) return [r];
  }
  return group;
}

class SupervisorMove {
  String date;
  String supervisorName;
  String unit;
  String gov;

  SupervisorMove({
    required this.date,
    required this.supervisorName,
    required this.unit,
    this.gov = '',
  });

  Map<String, dynamic> toJson() => {
        'date': date,
        'supervisorName': supervisorName,
        'unit': unit,
        'gov': gov,
      };

  factory SupervisorMove.fromJson(Map<String, dynamic> j) => SupervisorMove(
        date: j['date'] ?? '',
        supervisorName: j['supervisorName'] ?? '',
        unit: j['unit'] ?? '',
        gov: j['gov'] ?? '',
      );
}

// ==================== HELPERS & CONSTANTS ====================

const List<String> arabicMonths = [
  'يناير',
  'فبراير',
  'مارس',
  'أبريل',
  'مايو',
  'يونيو',
  'يوليو',
  'أغسطس',
  'سبتمبر',
  'أكتوبر',
  'نوفمبر',
  'ديسمبر'
];

const List<String> arabicWeekdays = [
  'الإثنين',
  'الثلاثاء',
  'الأربعاء',
  'الخميس',
  'الجمعة',
  'السبت',
  'الأحد'
];

// ==================== UNITS (الوحدات — من بيانات المستخدم بس) ====================
// مفيش ولا اسم وحدة في الكود: الوحدات بتيجي من القواعد (قايمة الوحدات + الوحدات المكتوبة
// في كل قاعدة) ومن وحدات التيم نفسه. [ensureUnits] بتتنادي عند الفتح/الحفظ/الاسترجاع وفي المحركات.
List<String> _unitKeys = const <String>[];
List<String> _teamExtraUnits = const <String>[];

/// الوحدات المعروفة دلوقتي.
List<String> get baseUnitNames => _unitKeys;

/// v8: نص «مش وحدة»: فيه كلمة الوظيفة «جوكر» (الجوكر وظيفة مش وحدة) أو تغطيات أو تناوب أو المحافظة.
/// من البيانات بس — مفيش أسماء وحدات في الكود.
bool isNotUnitText(String unit, [String gov = '']) {
  final n = normalizeAr(unit);
  return n.isEmpty ||
      n.contains('جوكر') ||
      n.contains('تغطي') ||
      n.contains('تناوب') ||
      (gov.trim().isNotEmpty && n == normalizeAr(gov));
}

/// وحدة «مش وحدة» عند الموظف: جوكر، تغطيات، تناوب، أو المحافظة نفسها.
bool isPseudoUnitOf(Employee e) => isNotUnitText(e.unit, e.gov);

List<String> unitKeysFor(TeamRules r, Iterable<Employee> emps) {
  final out = <String>[];
  bool has(String n) => out.any((x) => normalizeAr(x) == n);
  for (final u in r.allRuleUnits) {
    final n = normalizeAr(u);
    if (n.isNotEmpty && !has(n) && !n.contains('جوكر')) out.add(u.trim());
  }
  for (final e in emps) {
    if (e.role == 'مشرف' || isPseudoUnitOf(e)) continue;
    final n = normalizeAr(e.unit);
    if (has(n)) continue;
    // «وحدة مرور X» عند الموظف و«X» في القواعد = نفس الوحدة
    if (out.any((x) => n.contains(normalizeAr(x)) || normalizeAr(x).contains(n))) {
      continue;
    }
    out.add(e.unit.trim());
  }
  return out;
}

/// تحديث قايمة الوحدات من القواعد والتيم.
void ensureUnits(TeamRules r, Iterable<Employee> emps) {
  _knownEmployees = List.unmodifiable(emps);
  _unitKeys = List.unmodifiable(unitKeysFor(r, emps));
  final extra = <String>[];
  for (final e in emps) {
    final u = e.unit.trim();
    if (u.isEmpty || e.role == 'مشرف') continue;
    if (_unitKeys.any((k) => normalizeAr(k) == normalizeAr(u))) continue;
    if (!extra.any((x) => normalizeAr(x) == normalizeAr(u))) extra.add(u);
  }
  _teamExtraUnits = List.unmodifiable(extra);
}

/// كل اختيارات وحدة الموظف: الوحدات + وحدة التناوب من قاعدة التناوب + وحدات موجودة عند التيم.
List<String> get teamUnitNames {
  final out = <String>[];
  void add(String u) {
    final t = u.trim();
    if (t.isNotEmpty && !out.any((x) => normalizeAr(x) == normalizeAr(t))) {
      out.add(t);
    }
  }

  _unitKeys.forEach(add);
  final r = currentRules;
  for (final m in r.rotationRules()) {
    final a = '${m['rotUnitA'] ?? ''}', b = '${m['rotUnitB'] ?? ''}';
    if (a.isNotEmpty && b.isNotEmpty) add('تناوب $a/$b');
  }
  _teamExtraUnits.forEach(add);
  add('تغطيات');
  return out;
}

/// الوحدة المطابقة للنص (أول وحدة بتظهر في النص؛ لو اتنين في نفس المكان الأطول).
/// نفس نتيجة الترتيب القديم بالظبط على كل أشكال الوحدات اللي التطبيق بيكتبها.
String? matchUnitKeyGlobal(String rawUnit) {
  final norm = normalizeAr(rawUnit
      .replaceAll('(تغطية)', '')
      .replaceAll('(احتياطي)', '')
      .replaceAll('(طوارئ)', '')
      .replaceAll('(تكليف)', '')
      .trim());
  if (norm.isEmpty) return null;
  String? best;
  var bestPos = 1 << 30;
  var bestLen = 0;
  for (final unitKey in _unitKeys) {
    final kNorm = normalizeAr(unitKey);
    if (kNorm.isEmpty) continue;
    if (norm == kNorm) return unitKey;
    final p = norm.indexOf(kNorm);
    if (p < 0) continue;
    if (p < bestPos || (p == bestPos && kNorm.length > bestLen)) {
      best = unitKey;
      bestPos = p;
      bestLen = kNorm.length;
    }
  }
  return best;
}

String normalizeAr(String s) => s
    .replaceAll('أ', 'ا')
    .replaceAll('إ', 'ا')
    .replaceAll('آ', 'ا')
    .replaceAll('ى', 'ي')
    .replaceAll('ة', 'ه')
    .trim();

String shortName(String fullName) {
  final parts = fullName
      .trim()
      .split(RegExp(r'\s+'))
      .where((e) => e.isNotEmpty)
      .toList();
  if (parts.length <= 2) return parts.join(' ');
  return '${parts[0]} ${parts[1]}';
}

/// رقم الإصدار: بيتحط وقت البناء على GitHub (نفس رقم الـ Release v1.0.N).
const String kAppVersion =
    String.fromEnvironment('APP_VERSION', defaultValue: 'تجريبي');

/// أسماء لنفس الشخص ← الاسم الصح (المقارنة بعد توحيد الحروف ى/ي، أ/ا، ة/ه).
/// مفيش أسماء في الكود: الجدول ده بيتملا من القواعد المحفوظة ([TeamRules.aliases]).
final Map<String, String> personAliases = {};

/// يحدّث جدول الأسماء من القواعد (الاسم الصح بيتسجل كمان عشان دمج التكرار).
void setPersonAliases(Map<String, String> raw) {
  personAliases.clear();
  raw.forEach((from, to) {
    final f = from.trim(), t = to.trim();
    if (f.isEmpty || t.isEmpty) return;
    personAliases[normalizeAr(shortName(f))] = t;
    personAliases[normalizeAr(shortName(t))] = t;
  });
}

/// لو الاسم واحد من أسماء نفس الشخص يرجع الاسم الصح، وإلا يرجع زي ما هو.
String canonicalPersonName(String name) =>
    personAliases[normalizeAr(shortName(name))] ?? name;

/// نفس الشخص حتى لو مكتوب باسمه التاني.
bool samePerson(String a, String b) =>
    normalizeAr(shortName(canonicalPersonName(a))) ==
    normalizeAr(shortName(canonicalPersonName(b)));

String formatDateIso(DateTime d) =>
    '${d.year}-${d.month.toString().padLeft(2, '0')}-${d.day.toString().padLeft(2, '0')}';

String formatArabicDate(DateTime d) =>
    '${d.day} ${arabicMonths[d.month - 1]}, ${d.year}';

String weekdayName(DateTime d) => arabicWeekdays[d.weekday - 1];

/// أول يوم في الأسبوع الجاي: السبت اللي بعد النهارده (لو النهارده سبت ← السبت اللي بعده).
DateTime upcomingWeekStart(DateTime d) {
  final s = getNearestSaturday(d);
  return DateTime(s.year, s.month, s.day + 7);
}

DateTime getNearestSaturday(DateTime d) {
  int diff = (d.weekday == DateTime.saturday) ? 0 : (d.weekday % 7) + 1;
  if (d.weekday == DateTime.sunday) diff = 1;
  return DateTime(d.year, d.month, d.day - diff);
}

/// v20: إضافة أيام بالتقويم (مش ٢٤ ساعة) — عشان تغيير الساعة الصيفي في مصر
/// (آخر أبريل وآخر أكتوبر) مايخليش اليوم يتأخر أو يتقدم.
DateTime addDays(DateTime d, int n) => DateTime(d.year, d.month, d.day + n,
    d.hour, d.minute, d.second, d.millisecond, d.microsecond);

/// v20: من هنا للتابلت: الشاشة العريضة (NavigationRail + عرض جنب بعض).
const double kWideLayout = 840;

bool isSameCalendarDay(DateTime a, DateTime b) =>
    a.year == b.year && a.month == b.month && a.day == b.day;

/// v20: عدد الأيام بين تاريخين بالتقويم (من غير ساعات) — بديل difference().inDays.
int daysBetween(DateTime from, DateTime to) =>
    DateTime.utc(to.year, to.month, to.day)
        .difference(DateTime.utc(from.year, from.month, from.day))
        .inDays;

/// أسبوع مرجع التناوب: السبت بتاع الأسبوع اللي أحمد ظبط فيه زر التناوب بإيده.
/// قيمة الزر المحفوظة هي وضع الأسبوع ده، وكل أسبوع بعده يقلب أوتوماتيك
/// (اللي بعده عكسه، واللي بعده يرجع) من غير ما يضغط الزر كل مرة.
String rotationAnchorWeek = '';

/// وضع التناوب الفعلي في أسبوع [dt] انطلاقًا من وضع أسبوع المرجع.
bool rotationSwappedFor(DateTime dt, bool anchorSwapped) {
  final a = DateTime.tryParse(rotationAnchorWeek);
  if (a == null) return anchorSwapped;
  final weeks = daysBetween(getNearestSaturday(a), getNearestSaturday(dt)) ~/ 7;
  return weeks.isOdd ? !anchorSwapped : anchorSwapped;
}

/// {"2027": {"annual": 21, "casual": 7}} — بيقبل أي شكل قديم/ناقص من غير ما يقع.
Map<String, Map<String, int>> parseYearBalances(dynamic raw) {
  final out = <String, Map<String, int>>{};
  if (raw is! Map) return out;
  raw.forEach((y, v) {
    if (v is! Map) return;
    final m = <String, int>{};
    for (final k in ['annual', 'casual']) {
      final x = v[k];
      final n = x is int ? x : int.tryParse('${x ?? ''}');
      if (n != null && n >= 0) m[k] = n;
    }
    if (m.isNotEmpty && int.tryParse('$y') != null) out['$y'] = m;
  });
  return out;
}

/// سنة الإجازات بتبدأ ٢١ ديسمبر: من ٢١/١٢ اليوم بيتحسب في رصيد السنة اللي جاية
/// (٢١/١٢/٢٠٢٦ لحد ٢٠/١٢/٢٠٢٧ = رصيد ٢٠٢٧).
int leaveYearOf(DateTime d) =>
    (d.month == 12 && d.day >= 21) ? d.year + 1 : d.year;

/// رصيد الموظف في سنة إجازات معيّنة (الرصيد بيبدأ من جديد كل ٢١ ديسمبر):
/// آخر إعداد من السنة دي أو اللي قبلها — الرصيد الخاص بالموظف يكسب رصيد الكل في نفس السنة —
/// ولو مفيش أي إعداد ← الرصيد القديم المحفوظ في الموظف (فـ ٢٠٢٦ متتغيرش).
int balanceFor(Employee e, int year, String type, [TeamRules? rules]) {
  final r = rules ?? currentRules;
  final key = type == 'عارضة' ? 'casual' : 'annual';
  final years = <int>{
    ...e.yearBalances.keys.map(int.tryParse).whereType<int>(),
    ...r.yearBalances.keys.map(int.tryParse).whereType<int>(),
  }.where((y) => y <= year).toList()
    ..sort((a, b) => b.compareTo(a));
  for (final y in years) {
    final own = e.yearBalances['$y']?[key];
    if (own != null) return own;
    final all = r.yearBalances['$y']?[key];
    if (all != null) return all;
  }
  return key == 'casual' ? e.casualBalance : e.annualBalance;
}

/// يحفظ رصيد سنة: لموظف واحد (رصيد خاص) أو لكل الموظفين.
/// لو الرقم هو هو رصيد الكل، مبنحفظش رصيد خاص (عشان أي تعديل للكل بعد كده يوصله).
void setEmployeeYearBalance(Employee e, int year, int annual, int casual,
    {bool applyToAll = false, TeamRules? rules}) {
  final r = rules ?? currentRules;
  final y = '$year';
  if (applyToAll) {
    r.yearBalances[y] = {'annual': annual, 'casual': casual};
    e.yearBalances.remove(y);
    return;
  }
  e.yearBalances.remove(y);
  final baseA = balanceFor(e, year, 'اعتيادي', r);
  final baseC = balanceFor(e, year, 'عارضة', r);
  if (baseA == annual && baseC == casual) return;
  e.yearBalances[y] = {'annual': annual, 'casual': casual};
}

int annualBalanceFor(Employee e, int year) => balanceFor(e, year, 'اعتيادي');
int casualBalanceFor(Employee e, int year) => balanceFor(e, year, 'عارضة');

/// الرصيد قرب يخلص (فاضل يومين أو أقل في الاعتيادي أو العارضة).
bool lowBalance(Employee e, List<DailyRecord> records, int year) {
  if (e.role == 'مشرف') return false;
  final ra = annualBalanceFor(e, year) - usedLeaveInYear(e, records, 'اعتيادي', year);
  final rc = casualBalanceFor(e, year) - usedLeaveInYear(e, records, 'عارضة', year);
  final low = appSettings.lowLeft;
  return ra <= low || rc <= low;
}

int usedLeaveInYear(
    Employee emp, List<DailyRecord> records, String type, int year) {
  return records.where((r) {
        if (r.employeeId != emp.id || r.type != type) return false;
        final dt = DateTime.tryParse(r.date);
        return dt != null && leaveYearOf(dt) == year;
      }).length +
      // v7: الإجازات اللي اتضافت بإيدك في تقفيل الشهر بتتخصم من الرصيد
      manualLeaveInYear(emp.id, type, year);
}

Future<Directory> getA2RDirectory({bool requestPermissions = true}) async {
  if (Platform.isAndroid) {
    if (requestPermissions) {
      // نطلب الصلاحيات فقط عند الحاجة الفعلية (تصدير/نسخ احتياطي)، ولو ممنوحة بالفعل لا نفتح شاشة الإعدادات
      final manageGranted = await Permission.manageExternalStorage.isGranted;
      if (!manageGranted) {
        await Permission.storage.request();
        await Permission.manageExternalStorage.request();
      }
    }
    final extDir = Directory('/storage/emulated/0/A2R Team');
    try {
      if (!await extDir.exists()) {
        await extDir.create(recursive: true);
      }
      return extDir;
    } catch (_) {}
  }
  final appDir = await getApplicationDocumentsDirectory();
  final fallback = Directory('${appDir.path}/A2R Team');
  if (!await fallback.exists()) {
    await fallback.create(recursive: true);
  }
  return fallback;
}



String colIndexToLetters(int col1Based) {
  int n = col1Based;
  String s = '';
  while (n > 0) {
    int rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = (n - 1) ~/ 26;
  }
  return s;
}

int colLettersToIndex(String cellRef) {
  final letters = cellRef.replaceAll(RegExp(r'[0-9]'), '');
  int res = 0;
  for (int i = 0; i < letters.length; i++) {
    res = res * 26 + (letters.codeUnitAt(i) - 64);
  }
  return res;
}

Future<List<int>> loadTemplateBytes(
    String templateFileName, String assetPath) async {
  try {
    final dir = await getA2RDirectory();
    final localFile = File('${dir.path}/Templates/$templateFileName');
    if (await localFile.exists()) {
      return await localFile.readAsBytes();
    }
  } catch (_) {}
  final data = await rootBundle.load(assetPath);
  return data.buffer.asUint8List(data.offsetInBytes, data.lengthInBytes);
}

List<int> patchXlsxTemplateBytes(
  List<int> templateBytes,
  Map<int, Map<int, dynamic>> cellUpdates, {
  Map<int, String>? headerUpdates,
  int? minCols,
  int? minRows,
  bool tidy = true,
  /// v8: أعمدة زيادة عن القالب ⇒ ناخد عرض آخر عمود ونشيل spans القديمة
  bool extendWidths = false,
}) {
  final archive = ZipDecoder().decodeBytes(templateBytes);
  final outArchive = Archive();

  int maxCol = minCols ?? 1;
  int maxRow = minRows ?? 1;
  cellUpdates.forEach((r, cols) {
    if (r > maxRow) maxRow = r;
    cols.forEach((c, _) {
      if (c > maxCol) maxCol = c;
    });
  });
  headerUpdates?.forEach((c, _) {
    if (c > maxCol) maxCol = c;
  });

  for (final file in archive.files) {
    if (!file.isFile) {
      outArchive.addFile(file);
      continue;
    }

    if (file.name == 'xl/worksheets/sheet1.xml') {
      final xmlStr = utf8.decode(file.content as List<int>);
      final doc = XmlDocument.parse(xmlStr);
      final sheetData = doc.findAllElements('sheetData').first;

      // Update dimension ref if needed
      final dimEls = doc.findAllElements('dimension');
      if (dimEls.isNotEmpty) {
        final dimEl = dimEls.first;
        final curRef = dimEl.getAttribute('ref') ?? 'A1:A1';
        final parts = curRef.split(':');
        int curMaxCol = maxCol;
        int curMaxRow = maxRow;
        if (parts.length == 2) {
          final endCol = colLettersToIndex(parts[1]);
          final endRow =
              int.tryParse(parts[1].replaceAll(RegExp(r'[^0-9]'), '')) ?? 1;
          if (endCol > curMaxCol) curMaxCol = endCol;
          if (endRow > curMaxRow) curMaxRow = endRow;
        }
        dimEl.setAttribute(
            'ref', 'A1:${colIndexToLetters(curMaxCol)}$curMaxRow');
      }

      // Helper to set a single cell while preserving its original style 's'
      void setCell(int rIdx, int cIdx, dynamic val) {
        XmlElement? rowEl;
        for (final el in sheetData.children.whereType<XmlElement>()) {
          if (el.name.local == 'row' && el.getAttribute('r') == '$rIdx') {
            rowEl = el;
            break;
          }
        }
        if (rowEl == null) {
          // Clone attributes from row 2 if available to preserve row height
          String? ht;
          for (final el in sheetData.children.whereType<XmlElement>()) {
            if (el.name.local == 'row' && el.getAttribute('r') == '2') {
              ht = el.getAttribute('ht');
              break;
            }
          }
          final attrs = <XmlAttribute>[XmlAttribute(XmlName('r'), '$rIdx')];
          if (ht != null) attrs.add(XmlAttribute(XmlName('ht'), ht));
          rowEl = XmlElement(XmlName('row'), attrs, []);
          sheetData.children.add(rowEl);
        }

        final cellRef = '${colIndexToLetters(cIdx)}$rIdx';
        XmlElement? cellEl;
        String? fallbackStyle;
        for (final el in rowEl.children.whereType<XmlElement>()) {
          if (el.name.local == 'c') {
            final sAttr = el.getAttribute('s');
            if (sAttr != null) fallbackStyle = sAttr;
            if (el.getAttribute('r') == cellRef) {
              cellEl = el;
              break;
            }
          }
        }

        if (cellEl == null) {
          final attrs = <XmlAttribute>[XmlAttribute(XmlName('r'), cellRef)];
          if (fallbackStyle != null) {
            attrs.add(XmlAttribute(XmlName('s'), fallbackStyle));
          }
          cellEl = XmlElement(XmlName('c'), attrs, []);
          // Insert in column order
          int insertIdx = rowEl.children.length;
          for (int k = 0; k < rowEl.children.length; k++) {
            final ch = rowEl.children[k];
            if (ch is XmlElement && ch.name.local == 'c') {
              final ref = ch.getAttribute('r') ?? '';
              if (colLettersToIndex(ref) > cIdx) {
                insertIdx = k;
                break;
              }
            }
          }
          rowEl.children.insert(insertIdx, cellEl);
        }

        cellEl.children.clear();
        if (val == null || val.toString().isEmpty) {
          cellEl.removeAttribute('t');
        } else if (val is num) {
          cellEl.removeAttribute('t');
          cellEl.children.add(
            XmlElement(XmlName('v'), [], [XmlText(val.toString())]),
          );
        } else {
          cellEl.setAttribute('t', 'inlineStr');
          cellEl.children.add(
            XmlElement(XmlName('is'), [], [
              XmlElement(XmlName('t'), [], [XmlText(val.toString())]),
            ]),
          );
        }
      }

      headerUpdates?.forEach((cIdx, text) {
        setCell(1, cIdx, text);
      });

      cellUpdates.forEach((rIdx, cols) {
        cols.forEach((cIdx, val) {
          setCell(rIdx, cIdx, val);
        });
      });

      if (extendWidths) {
        for (final el in sheetData.children.whereType<XmlElement>()) {
          if (el.name.local == 'row') el.removeAttribute('spans');
        }
        final colsEls = doc.findAllElements('cols');
        if (colsEls.isNotEmpty) {
          final colsEl = colsEls.first;
          final list = colsEl.children.whereType<XmlElement>().where((e) => e.name.local == 'col').toList();
          if (list.isNotEmpty) {
            final last = list.last;
            final lastMax = int.tryParse(last.getAttribute('max') ?? '') ?? 0;
            if (lastMax > 0 && lastMax < maxCol) {
              final attrs = last.attributes
                  .where((a) => a.name.local != 'min' && a.name.local != 'max')
                  .map((a) => XmlAttribute(a.name.copy(), a.value))
                  .toList();
              colsEl.children.add(XmlElement(XmlName('col'), [
                XmlAttribute(XmlName('min'), '${lastMax + 1}'),
                XmlAttribute(XmlName('max'), '$maxCol'),
                ...attrs,
              ]));
            }
          }
        }
      }

      final newBytes = utf8.encode(doc.toXmlString());
      outArchive.addFile(ArchiveFile(file.name, newBytes.length, newBytes));
    } else if (file.name == 'xl/tables/table1.xml' &&
        (headerUpdates != null || minCols != null || minRows != null)) {
      final xmlStr = utf8.decode(file.content as List<int>);
      final doc = XmlDocument.parse(xmlStr);
      final tableEl = doc.rootElement;

      final curRef = tableEl.getAttribute('ref') ?? 'A1:A1';
      final parts = curRef.split(':');
      int curEndCol = maxCol;
      int curEndRow = maxRow;
      if (parts.length == 2) {
        final c = colLettersToIndex(parts[1]);
        final r =
            int.tryParse(parts[1].replaceAll(RegExp(r'[^0-9]'), '')) ?? 1;
        if (c > curEndCol) curEndCol = c;
        if (r > curEndRow) curEndRow = r;
      }
      tableEl.setAttribute(
          'ref', 'A1:${colIndexToLetters(curEndCol)}$curEndRow');

      final tcEls = tableEl.findAllElements('tableColumns');
      if (tcEls.isNotEmpty) {
        final tcParent = tcEls.first;
        final existingCols =
            tcParent.children.whereType<XmlElement>().toList();

        // Update names of existing columns
        headerUpdates?.forEach((cIdx, name) {
          if (cIdx - 1 < existingCols.length) {
            existingCols[cIdx - 1].setAttribute('name', name);
          }
        });

        // Add extra columns if table expanded
        int maxId = 0;
        for (final el in existingCols) {
          final id = int.tryParse(el.getAttribute('id') ?? '0') ?? 0;
          if (id > maxId) maxId = id;
        }
        for (int cIdx = existingCols.length + 1; cIdx <= curEndCol; cIdx++) {
          maxId++;
          final colName = headerUpdates?[cIdx] ?? 'عمود $cIdx';
          tcParent.children.add(XmlElement(
            XmlName('tableColumn'),
            [
              XmlAttribute(XmlName('id'), '$maxId'),
              XmlAttribute(XmlName('name'), colName),
            ],
            [],
          ));
        }
        tcParent.setAttribute('count', '$curEndCol');
      }

      final newBytes = utf8.encode(doc.toXmlString());
      outArchive.addFile(ArchiveFile(file.name, newBytes.length, newBytes));
    } else {
      outArchive.addFile(file);
    }
  }

  final patched = ZipEncoder().encode(outArchive);
  if (patched == null) return templateBytes;
  return tidy ? tidyExcelPackageXlsx(patched) : patched;
}


void applyTemplateStyle(
  xls.Sheet s,
  int totalRows,
  int totalCols,
  List<double> colWidths,
) {
  s.isRTL = true;
  final border = xls.Border(
    borderStyle: xls.BorderStyle.Thin,
    borderColorHex: xls.ExcelColor.fromHexString('#95B3D7'),
  );

  final headerStyle = xls.CellStyle(
    bold: true,
    fontSize: 20,
    fontFamily: 'Arial',
    horizontalAlign: xls.HorizontalAlign.Center,
    verticalAlign: xls.VerticalAlign.Center,
    backgroundColorHex: xls.ExcelColor.fromHexString('#4F81BD'),
    fontColorHex: xls.ExcelColor.fromHexString('#FFFFFF'),
    topBorder: border,
    bottomBorder: border,
    leftBorder: border,
    rightBorder: border,
  );

  final oddRowStyle = xls.CellStyle(
    bold: true,
    fontSize: 20,
    fontFamily: 'Arial',
    horizontalAlign: xls.HorizontalAlign.Center,
    verticalAlign: xls.VerticalAlign.Center,
    backgroundColorHex: xls.ExcelColor.fromHexString('#DCE6F1'),
    fontColorHex: xls.ExcelColor.fromHexString('#000000'),
    topBorder: border,
    bottomBorder: border,
    leftBorder: border,
    rightBorder: border,
  );

  final evenRowStyle = xls.CellStyle(
    bold: true,
    fontSize: 20,
    fontFamily: 'Arial',
    horizontalAlign: xls.HorizontalAlign.Center,
    verticalAlign: xls.VerticalAlign.Center,
    backgroundColorHex: xls.ExcelColor.fromHexString('#FFFFFF'),
    fontColorHex: xls.ExcelColor.fromHexString('#000000'),
    topBorder: border,
    bottomBorder: border,
    leftBorder: border,
    rightBorder: border,
  );

  for (int c = 0; c < totalCols; c++) {
    final w = c < colWidths.length ? colWidths[c] : 32.0;
    s.setColumnWidth(c, w);
  }

  for (int r = 0; r < totalRows; r++) {
    s.setRowHeight(r, r == 0 ? 36.0 : 30.0);
    final st = r == 0 ? headerStyle : (r % 2 == 1 ? oddRowStyle : evenRowStyle);
    for (int c = 0; c < totalCols; c++) {
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: c, rowIndex: r))
          .cellStyle = st;
    }
  }
}



/// تنضيف ملف Excel اللي بتطلّعه مكتبة excel (شيت التشغيل وتقرير الأرصدة) عشان يبقى
/// بنفس شكل ملفات Excel العادية: نحط حجم الجدول (dimension)، نشيل رسم فاضي ملوش لازمة،
/// نضيف بيانات الملف (docProps) وأبعاد النافذة (bookViews). الخلايا والتنسيقات (styles.xml) زي ما هي بالظبط.
/// القيم والشكل زي ما هما. شيتات الشركة مش بتعدي من هنا (بتتملا في القالب الأصلي).
List<int> tidyExcelPackageXlsx(List<int> bytes) {
  try {
    final input = ZipDecoder().decodeBytes(bytes);
    final files = <String, List<int>>{};
    for (final f in input.files) {
      if (f.isFile) files[f.name] = f.content as List<int>;
    }
    String? txt(String n) => files[n] == null ? null : utf8.decode(files[n]!);
    void put(String n, String v) => files[n] = utf8.encode(v);

    var ct = txt('[Content_Types].xml') ?? '';
    // 1) الرسم الفاضي
    final emptyDrawings = <String>[];
    for (final n in files.keys.toList()) {
      if (!n.startsWith('xl/drawings/') || !n.endsWith('.xml')) continue;
      final d = txt(n)!;
      if (RegExp(r'<xdr:wsDr[^>]*/>\s*$').hasMatch(d.trim())) {
        emptyDrawings.add(n.substring('xl/'.length));
      }
    }
    for (final n in files.keys.toList()) {
      if (!RegExp(r'^xl/worksheets/sheet\d+\.xml$').hasMatch(n)) continue;
      var sheet = txt(n)!;
      final relName =
          'xl/worksheets/_rels/${n.split('/').last}.rels';
      final rels = txt(relName);
      if (rels != null && emptyDrawings.isNotEmpty) {
        var newRels = rels;
        for (final m in RegExp(r'<Relationship [^>]*?/>').allMatches(rels)) {
          final rel = m.group(0)!;
          final tgt = RegExp(r'Target="\.\./([^"]+)"').firstMatch(rel)?.group(1);
          final id = RegExp(r'Id="([^"]+)"').firstMatch(rel)?.group(1);
          if (tgt != null && id != null && emptyDrawings.contains(tgt)) {
            newRels = newRels.replaceFirst(rel, '');
            sheet = sheet.replaceAll(RegExp('<drawing r:id="$id"\\s*/>'), '');
          }
        }
        if (!newRels.contains('<Relationship ')) {
          files.remove(relName);
        } else {
          put(relName, newRels);
        }
      }
      // 2) حجم الجدول
      if (!sheet.contains('<dimension')) {
        var maxR = 1, maxC = 1;
        for (final m in RegExp(r'<c r="([A-Z]+)(\d+)"').allMatches(sheet)) {
          final c = colLettersToIndex(m.group(1)!);
          final r = int.parse(m.group(2)!);
          if (c > maxC) maxC = c;
          if (r > maxR) maxR = r;
        }
        final dim = '<dimension ref="A1:${colIndexToLetters(maxC)}$maxR"/>';
        if (sheet.contains('</sheetPr>')) {
          sheet = sheet.replaceFirst('</sheetPr>', '</sheetPr>$dim');
        } else {
          sheet = sheet.replaceFirst('<sheetViews>', '$dim<sheetViews>');
        }
      }
      put(n, sheet);
    }
    for (final d in emptyDrawings) {
      files.remove('xl/$d');
      ct = ct.replaceAll(
          RegExp('<Override [^>]*PartName="/xl/$d"[^>]*/>'), '');
    }
    // 3) أبعاد نافذة الملف (bookViews) زي ملفات Excel العادية
    final wb = txt('xl/workbook.xml');
    if (wb != null && !wb.contains('<bookViews')) {
      put('xl/workbook.xml',
          wb.replaceFirst('<sheets>', '<bookViews><workbookView activeTab="0"/></bookViews><sheets>'));
    }
    // \r بعد سطر <?xml ...?> في ورقة الشيت (من مكتبة excel) ← سطر عادي.
    // ملفات Excel الأصلية (القوالب، فيها docProps) بتفضل زي ما هي بالظبط.
    final fromExcelPackage = !files.containsKey('docProps/app.xml');
    for (final n in fromExcelPackage ? files.keys.toList() : const <String>[]) {
      if (!RegExp(r'^xl/worksheets/sheet\d+\.xml$').hasMatch(n)) continue;
      final t = txt(n)!;
      final k = t.indexOf('?>\r');
      if (k >= 0 && k < 100 && !t.startsWith('?>\r\n', k)) {
        put(n, t.replaceFirst('?>\r', '?>\n'));
      }
    }
    // 4) بيانات الملف
    if (!files.containsKey('docProps/app.xml')) {
      final now = DateTime.now().toUtc().toIso8601String().split('.').first;
      put('docProps/app.xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
          'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
          '<Application>Microsoft Excel</Application></Properties>');
      put('docProps/core.xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
          'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
          'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
          '<dc:creator>A2R Team</dc:creator>'
          '<dcterms:created xsi:type="dcterms:W3CDTF">${now}Z</dcterms:created>'
          '<dcterms:modified xsi:type="dcterms:W3CDTF">${now}Z</dcterms:modified>'
          '</cp:coreProperties>');
      ct = ct.replaceFirst(
          '</Types>',
          '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
              '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>');
      final root = txt('_rels/.rels');
      if (root != null && !root.contains('docProps/core.xml')) {
        put(
            '_rels/.rels',
            root.replaceFirst(
                '</Relationships>',
                '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                    '<Relationship Id="rId91" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'));
      }
    }
    put('[Content_Types].xml', ct);
    final out = Archive();
    // [Content_Types].xml الأول زي ملفات Excel العادية
    final order = files.keys.toList()
      ..sort((a, b) => a == '[Content_Types].xml'
          ? -1
          : b == '[Content_Types].xml'
              ? 1
              : 0);
    for (final n in order) {
      out.addFile(ArchiveFile(n, files[n]!.length, files[n]!));
    }
    return ZipEncoder().encode(out) ?? bytes;
  } catch (_) {
    return bytes; // أي مشكلة: الملف الأصلي زي ما هو
  }
}

const String kXlsxMime =
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/// فتح شيت Excel: بننسخه الأول لفولدر التطبيق المؤقت (من غير صلاحيات ملفات)
/// وبعدين نفتحه. لو مفيش برنامج يفتحه أو حصل أي خطأ بنقول السبب ونفتح المشاركة.
Future<void> openSpreadsheetFile(
    BuildContext context, String filePath, String fileName) async {
  void say(String m) {
    if (!context.mounted) return;
    ScaffoldMessenger.of(context).showSnackBar(SnackBar(
      content: Text(m),
      backgroundColor: const Color(0xFFB91C1C),
      duration: const Duration(seconds: 6),
      persist: false,
    ));
  }

  final src = File(filePath);
  if (!await src.exists()) {
    say('الشيت مش موجود في مكانه — صدّره تاني');
    return;
  }
  var openPath = filePath;
  try {
    final tmp = await getTemporaryDirectory();
    final dir = Directory('${tmp.path}/open_sheets');
    if (!await dir.exists()) await dir.create(recursive: true);
    final safe = fileName.replaceAll(RegExp(r'[\\/:*?"<>|]'), '_');
    final copy = await src.copy('${dir.path}/$safe');
    openPath = copy.path;
  } catch (_) {}
  OpenResult res;
  try {
    res = await OpenFilex.open(openPath, type: kXlsxMime);
  } catch (e) {
    res = OpenResult(type: ResultType.error, message: '$e');
  }
  if (res.type == ResultType.done) return;
  switch (res.type) {
    case ResultType.noAppToOpen:
      say('مفيش برنامج على الموبايل بيفتح ملفات Excel. نزّل Microsoft Excel أو WPS Office أو Google Sheets — '
          'ودلوقتي هنفتحلك المشاركة تبعته أو تفتحه منها.');
      break;
    case ResultType.permissionDenied:
      say('الموبايل منع فتح الشيت (صلاحية الملفات). هنفتحلك المشاركة بداله.');
      break;
    case ResultType.fileNotFound:
      say('الشيت مش لاقيينه — هنفتحلك المشاركة.');
      break;
    default:
      say('الشيت مافتحش (${res.message}). هنفتحلك المشاركة.');
  }
  try {
    await Share.shareXFiles([XFile(openPath, mimeType: kXlsxMime)],
        text: fileName);
  } catch (_) {
    say('مقدرناش نفتح المشاركة كمان — الشيت محفوظ في فولدر A2R Team');
  }
}

// ==================== صورة الشيت (نفس شكل قالب الشركة) ====================
/// بيرسم الجدول كصورة PNG مقصوصة على قد البيانات بس، من نفس البيانات
/// اللي رايحة للإكسل. العمود الأول على اليمين (RTL) زي الشيت.
/// v16: جوكر مش بيغطّي (في وحدته / احتياطي): اسم الوحدة عادي من غير «تغطية» — خانته بلون مختلف في الصور بس (الإكسل زي ما هو).
const Color kIdleJokerColor = Color(0xFFBFBFBF);
bool jokerIdleCell(String v) {
  final t = v.trim();
  if (t.isEmpty || t == 'إجازة' || t == appSettings.leaveWord) return false;
  return !t.contains('(');
}

Future<List<int>> renderTableImagePng({
  required List<String> headers,
  required List<List<String>> rows,
  bool Function(int col, String text)? mark,
}) async {
  const double scale = 2.0;
  const double pad = 14;
  const double rowH = 54;
  const double fontSize = 22;
  const double border = 3;
  const Color headerBg = Color(0xFF4472C4);
  const Color stripeBg = Color(0xFFD9E1F2);

  TextPainter makePainter(String text, Color color) {
    final tp = TextPainter(
      text: TextSpan(
        text: text,
        style: TextStyle(
          color: color,
          fontSize: fontSize,
          fontWeight: FontWeight.bold,
        ),
      ),
      textDirection: TextDirection.rtl,
      textAlign: TextAlign.center,
      maxLines: 1,
    );
    tp.layout();
    return tp;
  }

  final cols = headers.length;
  final widths = List<double>.filled(cols, 0);
  for (var c = 0; c < cols; c++) {
    var w = makePainter(headers[c], Colors.white).width;
    for (final r in rows) {
      final cw = makePainter(c < r.length ? r[c] : '', Colors.black).width;
      if (cw > w) w = cw;
    }
    widths[c] = w + 44;
    if (widths[c] < 70) widths[c] = 70;
  }

  final tableW = widths.fold<double>(0, (a, b) => a + b);
  final tableH = rowH * (rows.length + 1);
  final totalW = tableW + pad * 2;
  final totalH = tableH + pad * 2;

  final recorder = ui.PictureRecorder();
  final canvas = Canvas(recorder);
  canvas.scale(scale);
  canvas.drawRect(Rect.fromLTWH(0, 0, totalW, totalH),
      Paint()..color = Colors.white);

  final borderPaint = Paint()
    ..color = Colors.black
    ..style = PaintingStyle.stroke
    ..strokeWidth = border;

  for (var r = 0; r <= rows.length; r++) {
    final top = pad + r * rowH;
    var right = totalW - pad;
    for (var c = 0; c < cols; c++) {
      final left = right - widths[c];
      final rect = Rect.fromLTRB(left, top, right, top + rowH);
      final isHeader = r == 0;
      final text = isHeader
          ? headers[c]
          : (c < rows[r - 1].length ? rows[r - 1][c] : '');
      final bg = isHeader
          ? headerBg
          : (mark != null && mark(c, text))
              ? kIdleJokerColor
              : ((r - 1) % 2 == 0 ? stripeBg : Colors.white);
      canvas.drawRect(rect, Paint()..color = bg);
      canvas.drawRect(rect, borderPaint);
      final tp = makePainter(text, isHeader ? Colors.white : Colors.black);
      tp.paint(
        canvas,
        Offset(left + (widths[c] - tp.width) / 2, top + (rowH - tp.height) / 2),
      );
      right = left;
    }
  }

  final picture = recorder.endRecording();
  final image =
      await picture.toImage((totalW * scale).ceil(), (totalH * scale).ceil());
  final bd = await image.toByteData(format: ui.ImageByteFormat.png);
  if (bd == null) throw Exception('png encode failed');
  return bd.buffer.asUint8List(bd.offsetInBytes, bd.lengthInBytes);
}

// ==================== v15: نسخة واحدة بس من كل شيت وصورته ====================
// سبب الصورة المغمّشة: الصورة الجديدة كانت بتتكتب فوق القديمة بنفس الاسم، وأندرويد
// (المعرض/عارض الصور/واتساب) فاكر مقاس ومعاينة الملف القديم بنفس المسار، فبيعرض
// الجديدة بمقاس القديمة ⇒ مغمّشة. الحل: الصورة الجديدة باسم جديد (فيه الساعة)،
// وقبل أي تصدير بنمسح النسخ القديمة من نفس الشيت بس (إكسل + صورة).
// المسح في فولدر A2R Team نفسه بس (مش جوه Backups أو Templates)، ولأسماء الشيت ده بس.

/// اسم ملف شيت أسبوعي (أي أسبوع)، إكسل أو صورة (بالساعة أو من غيرها).
RegExp weeklyExportPattern(String title) => RegExp('^${RegExp.escape(title)}'
    r' من \d{1,2}-\d{1,2} الي \d{1,2}-\d{1,2}( \(\d{2}-\d{2}-\d{2}\))?\.(xlsx|png)$');

/// اسم ملف ManPower من قالب الاسم في الإعدادات ({month} اسم الشهر بالإنجليزي،
/// و{y} و{m}) — أي شهر.
RegExp manPowerExportPattern(String fileTemplate) {
  var n = fileTemplate.trim().isEmpty ? kDefaultMpFile : fileTemplate.trim();
  n = n.replaceAll(RegExp(r'[\\/:*?"<>|]'), '_');
  if (n.toLowerCase().endsWith('.xlsx')) n = n.substring(0, n.length - 5);
  final sb = StringBuffer('^');
  final re = RegExp(r'\{month\}|\{y\}|\{m\}');
  var last = 0;
  for (final m in re.allMatches(n)) {
    sb.write(RegExp.escape(n.substring(last, m.start)));
    sb.write(m.group(0) == '{month}'
        ? '(?:${kEnglishMonths.join('|')})'
        : m.group(0) == '{y}'
            ? r'\d{4}'
            : r'\d{1,2}');
    last = m.end;
  }
  sb.write(RegExp.escape(n.substring(last)));
  sb.write(r'\.xlsx$');
  return RegExp(sb.toString(), caseSensitive: false);
}

/// هل الملف ده نسخة قديمة من نفس الشيت؟ (ملفات json/النسخ الاحتياطية عمرها ما بتطابق)
bool isOldExportName(String name, RegExp pattern) =>
    !name.toLowerCase().endsWith('.json') && pattern.hasMatch(name);

/// بيمسح النسخ القديمة من شيت معيّن (إكسل + صورة) من فولدر A2R Team نفسه بس.
Future<void> deleteOldExports(Directory dir, RegExp pattern) async {
  try {
    await for (final e in dir.list(followLinks: false)) {
      if (e is! File) continue;
      final name = e.path.split('/').last;
      if (!isOldExportName(name, pattern)) continue;
      try {
        await e.delete();
      } catch (_) {}
    }
  } catch (_) {}
}

/// بيحفظ صورة الشيت جنب ملف الإكسل. لو حصل أي خطأ بيرجع null
/// والإكسل بيتصدر عادي من غير الصورة.
/// v15: اسم الصورة فيه الساعة عشان أندرويد مايعرضش معاينة الصورة القديمة.
Future<String?> saveSheetImage({
  required Directory dir,
  required String xlsxFileName,
  required List<String> headers,
  required List<List<String>> rows,
  bool Function(int col, String text)? mark,
}) async {
  try {
    final png =
        await renderTableImagePng(headers: headers, rows: rows, mark: mark);
    final now = DateTime.now();
    String two(int v) => v.toString().padLeft(2, '0');
    final imgName = xlsxFileName.replaceAll(RegExp(r'\.xlsx$'),
        ' (${two(now.hour)}-${two(now.minute)}-${two(now.second)}).png');
    final f = File('${dir.path}/$imgName');
    await f.writeAsBytes(png);
    return f.path;
  } catch (_) {
    return null;
  }
}

Future<void> showExportedFileSheet(
    BuildContext context, String filePath, String fileName,
    {String? imagePath}) async {
  if (!context.mounted) return;
  await showModalBottomSheet(
    context: context,
    backgroundColor: kcSurf,
    shape: const RoundedRectangleBorder(
      borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
    ),
    builder: (ctx) => Padding(
      padding: const EdgeInsets.fromLTRB(20, 20, 20, 28),
      child: Column(
        mainAxisSize: MainAxisSize.min,
        crossAxisAlignment: CrossAxisAlignment.stretch,
        children: [
          Row(
            children: [
              Icon(Icons.description_rounded,
                  color: kcPri, size: 28),
              const SizedBox(width: 10),
              Expanded(
                child: Column(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    const Text(
                      'تم حفظ الشيت بنجاح',
                      style:
                          TextStyle(fontSize: 16, fontWeight: FontWeight.bold),
                    ),
                    Text(
                      fileName,
                      style:
                          TextStyle(fontSize: 12.5, color: kcT60),
                      overflow: TextOverflow.ellipsis,
                    ),
                  ],
                ),
              ),
            ],
          ),
          const SizedBox(height: 18),
          FilledButton.icon(
            style: FilledButton.styleFrom(
              backgroundColor: kcPri,
              foregroundColor: kcOnPri,
              padding: const EdgeInsets.symmetric(vertical: 14),
            ),
            onPressed: () async {
              Navigator.pop(ctx);
              await openSpreadsheetFile(context, filePath, fileName);
            },
            icon: const Icon(Icons.open_in_new_rounded),
            label: const Text(
              'فتح الشيت',
              style: TextStyle(fontWeight: FontWeight.bold, fontSize: 15),
            ),
          ),
          const SizedBox(height: 10),
          FilledButton.tonalIcon(
            style: FilledButton.styleFrom(
              padding: const EdgeInsets.symmetric(vertical: 14),
            ),
            onPressed: () async {
              Navigator.pop(ctx);
              await Share.shareXFiles([XFile(filePath)], text: fileName);
            },
            icon: const Icon(Icons.share_rounded),
            label: const Text('إرسال / مشاركة الشيت'),
          ),
          if (imagePath != null) ...[
            const SizedBox(height: 14),
            Divider(height: 1, color: kcT24),
            const SizedBox(height: 14),
            FilledButton.icon(
              style: FilledButton.styleFrom(
                backgroundColor: kcPri,
                foregroundColor: kcOnPri,
                padding: const EdgeInsets.symmetric(vertical: 14),
              ),
              onPressed: () async {
                Navigator.pop(ctx);
                try {
                  await OpenFilex.open(imagePath, type: 'image/png');
                } catch (_) {
                  await Share.shareXFiles(
                      [XFile(imagePath, mimeType: 'image/png')]);
                }
              },
              icon: const Icon(Icons.image_rounded),
              label: const Text(
                'فتح الصورة',
                style: TextStyle(fontWeight: FontWeight.bold, fontSize: 15),
              ),
            ),
            const SizedBox(height: 10),
            FilledButton.tonalIcon(
              style: FilledButton.styleFrom(
                padding: const EdgeInsets.symmetric(vertical: 14),
              ),
              onPressed: () async {
                Navigator.pop(ctx);
                await Share.shareXFiles(
                    [XFile(imagePath, mimeType: 'image/png')],
                    text: fileName.replaceAll(RegExp(r'\.xlsx$'), ''));
              },
              icon: const Icon(Icons.share_rounded),
              label: const Text('إرسال / مشاركة الصورة'),
            ),
          ],
        ],
      ),
    ),
  );
}


bool isLeaveType(String t) =>
    t == 'اعتيادي' || t == 'عارضة' || t == 'مرضي' || t == 'غياب';

/// v19: عمود الوحدة في ManPower — المشرف «مشرف» والجوكر «جوكر» (من غير «وحدة مرور»)،
/// والباقي اسم الوحدة زي ما هو. الجوكر المؤقت أساسي في وحدته ← اسم وحدته.
String manPowerUnitCell(ManPowerRow row) {
  // اللي من برّه التيم: الوحدة زي ما أحمد كاتبها بالظبط، من غير «وحدة مرور».
  if (row.kind == 'outside') return row.unit.trim();
  final role = row.role.trim();
  if (role == 'مشرف') return 'مشرف';
  if (role == 'جوكر') return 'جوكر';
  return fullUnitNameForManPower(row.unit, gov: row.gov);
}

String fullUnitNameForManPower(String rawUnit, {String gov = ''}) {
  final trimmed = rawUnit.trim();
  if (trimmed.isEmpty) return '';
  final norm = normalizeAr(trimmed);
  // اسم الوحدة في الشيت لو المستخدم كتبه (القواعد ← الوحدات)
  for (final e in currentRules.unitSheetNames.entries) {
    if (normalizeAr(e.key) == norm && e.value.trim().isNotEmpty) {
      return e.value.trim();
    }
  }
  // لو مكتوبة بالفعل "وحدة مرور" أو "مجمع" أو "منفذ" أو "وحدة ق.م" أو "تناوب" أو "جوكر" أو "تغطيات" أو المحافظة
  if (norm.startsWith('وحده مرور') ||
      norm.startsWith('وحده ق.م') ||
      norm.startsWith('مجمع') ||
      norm.startsWith('منفذ') ||
      norm.contains('تناوب') ||
      norm.contains('جوكر') ||
      norm.contains('تغطيات') ||
      (gov.trim().isNotEmpty && norm == normalizeAr(gov))) {
    return trimmed;
  }
  final pre = appSettings.mpPrefix.trim();
  if (pre != kDefaultMpPrefix) {
    // v7: بادئة تانية من الإعدادات (فاضية = اسم الوحدة زي ما هو)
    if (pre.isEmpty || norm.startsWith(normalizeAr(pre))) return trimmed;
    return '$pre $trimmed';
  }
  if (norm.startsWith('مرور ')) {
    return 'وحدة $trimmed';
  }
  return 'وحدة مرور $trimmed';
}

// ==================== DISTRIBUTION RULES (قواعد التوزيع) ====================

/// قواعد التوزيع اللي ممكن تتعدل من شاشة «قواعد التوزيع» من غير تعديل الكود.
/// القيم الافتراضية هي نفس القواعد القديمة بالظبط (متجربة باختبار مقارنة على سنتين).
/// اللي بيتعدل: مين ماسك كل دور، ترتيب البدلاء، وحدات التغطية، ووحدات المشرف.
/// اللي ثابت في الكود: شكل القواعد نفسها (التناوب، وحدة المشرف ٣ أيام، المنفذ مرة في الشهر...).
// ==================== CUSTOM RULES (قواعد بيضيفها المستخدم) ====================

const String kRuleCover = 'cover';
const String kRuleForbid = 'forbid';
const String kRuleFixedDay = 'fixedDay';
const String kRuleNotTogether = 'notTogether';
const String kRuleLink = 'link';
const String kRuleGroup = 'group';
const String kRuleApart = 'apart';
/// v10: يوم راحة أسبوعي ثابت (لا يُوزَّع فيه)
const String kRuleDayOff = 'dayOff';
/// v10: تثبيت في وحدة طوال الأسبوع
const String kRulePinUnit = 'pinUnit';
/// v10: حد أقصى لأيام التغطية في الأسبوع
const String kRuleMaxCover = 'maxCover';
/// v13 (عام): تنبيه لو إجازات وحدة في يوم واحد أكتر من حد معين
const String kRuleLeaveCap = 'leaveCap';
/// v13 (عام): ربط لأي موظف (مش الجوكر بس): الأول ياخد مكان الثاني وقت إجازته
const String kRuleLinkAny = 'linkAny';
/// v13 (عام): حد أقصى لأيام التغطية في الأسبوع لكل الجواكر اللي مالهمش حد خاص
const String kRuleMaxCoverAll = 'maxCoverAll';
bool isNoPersonRule(String t) => t == kRuleLeaveCap || t == kRuleMaxCoverAll;
/// v8: جوكر ليه وحدات معينة يروحها كل أسبوع (يوم لكل وحدة اختياري)
const String kRuleWeekly = 'weekly';
/// v9: كارت واحد لكل جوكر «الجوكر ووحداته»: وحداته الأساسية + وحدات الاحتياطي.
const String kRuleJokerCard = 'jokerCard';
/// امتى الجوكر يروح وحدة الاحتياطي:
///   both  = لو جوكرها الأساسي غايب/متكلف/راح مكان تاني، أو لو ناقصها حد (إجازة أو تكليف)
///   away  = لو جوكرها الأساسي غايب/متكلف/راح مكان تاني بس
///   short = لو ناقصها حد (إجازة أو تكليف) بس
const String kWhenBoth = 'both';
const String kWhenAway = 'away';
const String kWhenShort = 'short';
const Map<String, String> kWhenLabels = {
  kWhenBoth: 'لو جوكرها مش موجود أو ناقصها حد',
  kWhenAway: 'لو جوكرها مش موجود بس',
  kWhenShort: 'لو ناقصها حد بس',
};
/// ترتيب الاحتياطي الافتراضي (اللي متحددلوش ترتيب بييجي بعد المترتبين، بترتيب الكروت).
const int kRankDefault = 1000;

const Map<String, String> kCustomRuleTypeLabels = {
  kRuleJokerCard: 'الجوكر ووحداته (وحداته الأساسية + الاحتياطي)',
  kRuleLink: 'ربط: إذا غاب موظف عن وحدته يحلّ محلّه الموظف المرتبط به',
  kRuleGroup: 'مجموعة: عدة موظفون يعملون كفريق واحد',
  kRuleCover: 'تغطية: يغطّي الموظف وحدة معيّنة إذا نقصها أحد (إجازة أو تكليف)',
  kRuleForbid: 'منع: عدم توزيع الموظف في وحدة معيّنة',
  kRuleFixedDay: 'يوم ثابت: يُوزَّع الموظف في وحدة محددة في يوم محدد',
  kRuleWeekly: 'جوكر له وحدات معيّنة يذهب إليها كل أسبوع',
  kRuleNotTogether:
      'عدم الإجازة معًا: تنبيه إذا أخذ موظفون إجازة في اليوم نفسه',
  kRuleApart:
      'عدم الجمع في وحدة واحدة: تنبيه إذا وُزّع أكثر من موظف في الوحدة نفسها',
  kRuleDayOff: 'يوم راحة: لا يُوزَّع في يوم محدد من الأسبوع',
  kRulePinUnit: 'تثبيت في وحدة: يبقى في وحدة واحدة طوال الأسبوع',
  kRuleMaxCover: 'حد أقصى للتغطية: عدد محدد من أيام التغطية في الأسبوع',
  kRuleLeaveCap: 'تنبيه الإجازات: إذا زادت إجازات وحدة في اليوم الواحد عن حد معيّن',
  kRuleLinkAny: 'ربط عام: يحلّ أي موظف محلّ موظف آخر وقت إجازته',
  kRuleMaxCoverAll:
      'حد أقصى عام للتغطية: لكل الجواكر (ما عدا من له حد خاص)',
};

/// v8: أنواع اتدمجت في نوع واحد بأكتر من طريقة (الطريقة = نفس النوع القديم بالظبط،
/// فالقواعد المحفوظة والنسخ الاحتياطية بتشتغل زي ما هي من غير أي تحويل).
const List<String> kFamilyUnits = [kRuleWeekly, kRuleCover, kRuleFixedDay];
const List<String> kFamilyPair = [kRuleNotTogether, kRuleApart];
const Map<String, String> kFamilyLabels = {
  kRuleWeekly: 'جوكر ووحداته: يروحها كل أسبوع / يغطيها وقت النقص بس / يوم ثابت',
  kRuleNotTogether: 'تنبيه بين اتنين: مايبقوش إجازة مع بعض / مايتحطوش في نفس الوحدة',
};
const Map<String, String> kModeLabels = {
  kRuleWeekly: 'كل أسبوع',
  kRuleCover: 'وقت النقص بس',
  kRuleFixedDay: 'يوم ثابت',
  kRuleNotTogether: 'مايبقوش إجازة مع بعض',
  kRuleApart: 'مايتحطوش في نفس الوحدة',
};
List<String> familyOf(String type) => kFamilyUnits.contains(type)
    ? kFamilyUnits
    : kFamilyPair.contains(type)
        ? kFamilyPair
        : [type];

/// اختيارات «نوع القاعدة»: نوع واحد لكل عيلة.
Map<String, String> customKindsFor(String target) {
  final out = <String, String>{};
  for (final e in kCustomRuleTypeLabels.entries) {
    if (customRuleTarget(e.key) != target) continue;
    // v9: «كل أسبوع / وقت النقص / يوم ثابت» بقوا جوه كارت «الجوكر ووحداته»
    if (kFamilyUnits.contains(e.key)) continue;
    // v13: «منع» و«يوم راحة» اتشالوا من القايمة (القواعد المحفوظة منهم شغّالة)
    if (e.key == kRuleForbid || e.key == kRuleDayOff) continue;
    final head = familyOf(e.key).first;
    out.putIfAbsent(head, () => kFamilyLabels[head] ?? kCustomRuleTypeLabels[head]!);
  }
  return out;
}

/// أيام الشغل (السبت ← الخميس) بأرقام DateTime.weekday.
const List<int> kWorkWeekdays = [
  DateTime.saturday,
  DateTime.sunday,
  DateTime.monday,
  DateTime.tuesday,
  DateTime.wednesday,
  DateTime.thursday,
];

class CustomRule {
  String id;
  String type;
  bool enabled;
  String person;
  String person2;
  String unit;
  int weekday; // DateTime.weekday (لليوم الثابت ويوم الراحة)
  int maxDays; // الحد الأقصى لأيام التغطية في الأسبوع (لقاعدة الحد الأقصى)
  /// v10: أشخاص إضافيون تسري عليهم نفس القاعدة (اختياري)
  List<String> others;
  // للمجموعة (تيم واحد): اسمها وأعضاءها واختياراتها
  String label;
  List<String> members;
  bool optCover; // يغطوا بعض: لو واحد إجازة جوكر من المجموعة ياخد مكانه
  bool optMove; // يتحركوا مع بعض: لو واحد راح يغطي وحدة الباقيين يروحوا معاه
  bool optNoLeave; // مايبقوش إجازة مع بعض (تنبيه)
  // v8: القاعدة الأسبوعية — الوحدات + يوم كل وحدة (DateTime.weekday، 0 = أي يوم)
  List<String> units;
  List<int> days;
  // v9 (كارت الجوكر): وحدات الاحتياطي + امتى يروح كل واحدة + ترتيبه بين احتياطي نفس الوحدة
  // و«unit» = مكانه التاني لو وحدته الأساسية بقى فيها أساسيين (اختياري)
  List<String> backups;
  List<String> backupWhen;
  List<int> backupRank;
  bool anyFallback; // لو غاب ومفيش احتياطي فاضي: أي جوكر فاضي ياخد مكانه
  bool coverMains; // كارت بأكتر من وحدة/بيوم: لو وحدة من وحداته ناقصها حد يروحها تغطية الأول (زي «كل أسبوع» في v8)

  CustomRule({
    required this.id,
    required this.type,
    this.enabled = true,
    this.person = '',
    this.person2 = '',
    this.unit = '',
    this.weekday = DateTime.saturday,
    this.maxDays = 2,
    this.label = '',
    List<String>? members,
    List<String>? others,
    this.optCover = true,
    this.optMove = false,
    this.optNoLeave = true,
    List<String>? units,
    List<int>? days,
    List<String>? backups,
    List<String>? backupWhen,
    List<int>? backupRank,
    this.anyFallback = true,
    this.coverMains = true,
  })  : members = members ?? <String>[],
        others = others ?? <String>[],
        units = units ?? <String>[],
        days = days ?? <int>[],
        backups = backups ?? <String>[],
        backupWhen = backupWhen ?? <String>[],
        backupRank = backupRank ?? <int>[];

  /// يوم الوحدة رقم i (0 = أي يوم).
  int dayOf(int i) => i < days.length ? days[i] : 0;

  /// v9: امتى يروح وحدة الاحتياطي رقم i.
  String whenOf(int i) {
    final w = i < backupWhen.length ? backupWhen[i] : kWhenBoth;
    return kWhenLabels.containsKey(w) ? w : kWhenBoth;
  }

  int rankOf(int i) => i < backupRank.length ? backupRank[i] : kRankDefault;

  /// v9: بيظبط أطوال القوايم مع بعض (بعد إضافة/مسح).
  void normalizeCard() {
    while (days.length < units.length) {
      days.add(0);
    }
    if (days.length > units.length) days.removeRange(units.length, days.length);
    while (backupWhen.length < backups.length) {
      backupWhen.add(kWhenBoth);
    }
    if (backupWhen.length > backups.length) {
      backupWhen.removeRange(backups.length, backupWhen.length);
    }
    while (backupRank.length < backups.length) {
      backupRank.add(kRankDefault);
    }
    if (backupRank.length > backups.length) {
      backupRank.removeRange(backups.length, backupRank.length);
    }
  }

  Map<String, dynamic> toJson() => {
        'id': id,
        'type': type,
        'enabled': enabled,
        'person': person,
        'person2': person2,
        'unit': unit,
        'weekday': weekday,
        if (type == kRuleMaxCover || isNoPersonRule(type)) 'maxDays': maxDays,
        if (others.isNotEmpty) 'others': others,
        if (type == kRuleGroup) ...{
          'label': label,
          'members': members,
          'optCover': optCover,
          'optMove': optMove,
          'optNoLeave': optNoLeave,
        },
        if (type == kRuleWeekly) ...{
          'units': units,
          'days': [for (var i = 0; i < units.length; i++) dayOf(i)],
        },
        if (type == kRuleJokerCard) ...{
          'units': units,
          'days': [for (var i = 0; i < units.length; i++) dayOf(i)],
          'backups': backups,
          'backupWhen': [for (var i = 0; i < backups.length; i++) whenOf(i)],
          'backupRank': [for (var i = 0; i < backups.length; i++) rankOf(i)],
          'anyFallback': anyFallback,
          'coverMains': coverMains,
        },
      };

  factory CustomRule.fromJson(Map<String, dynamic> j) => CustomRule(
        id: '${j['id'] ?? DateTime.now().microsecondsSinceEpoch}',
        type: '${j['type'] ?? kRuleCover}',
        enabled: j['enabled'] != false,
        person: '${j['person'] ?? ''}'.trim(),
        person2: '${j['person2'] ?? ''}'.trim(),
        unit: '${j['unit'] ?? ''}'.trim(),
        weekday: j['weekday'] is int
            ? j['weekday'] as int
            : int.tryParse('${j['weekday'] ?? ''}') ?? DateTime.saturday,
        maxDays: j['maxDays'] is int
            ? j['maxDays'] as int
            : int.tryParse('${j['maxDays'] ?? ''}') ?? 2,
        label: '${j['label'] ?? ''}'.trim(),
        members: j['members'] is List
            ? (j['members'] as List)
                .map((e) => '$e'.trim())
                .where((e) => e.isNotEmpty)
                .toList()
            : <String>[],
        optCover: j['optCover'] != false,
        others: j['others'] is List
            ? (j['others'] as List)
                .map((e) => '$e'.trim())
                .where((e) => e.isNotEmpty)
                .toList()
            : <String>[],
        optMove: j['optMove'] == true,
        optNoLeave: j['optNoLeave'] != false,
        units: j['units'] is List
            ? (j['units'] as List).map((e) => '$e'.trim()).where((e) => e.isNotEmpty).toList()
            : <String>[],
        days: j['days'] is List
            ? (j['days'] as List).map((e) {
                final v = e is int ? e : int.tryParse('$e') ?? 0;
                return v >= 1 && v <= 7 ? v : 0;
              }).toList()
            : <int>[],
        backups: j['backups'] is List
            ? (j['backups'] as List).map((e) => '$e'.trim()).where((e) => e.isNotEmpty).toList()
            : <String>[],
        backupWhen: j['backupWhen'] is List
            ? (j['backupWhen'] as List).map((e) => '$e').toList()
            : <String>[],
        backupRank: j['backupRank'] is List
            ? (j['backupRank'] as List)
                .map((e) => e is int ? e : int.tryParse('$e') ?? kRankDefault)
                .toList()
            : <int>[],
        anyFallback: j['anyFallback'] != false,
        coverMains: j['coverMains'] != false,
      );

  CustomRule copy() => CustomRule.fromJson(toJson());

  /// v10: كل الأشخاص المشمولين بالقاعدة (الأساسي + الإضافيون) بلا تكرار.
  List<String> get people {
    final out = <String>[];
    for (final n in [person, ...others]) {
      if (n.trim().isEmpty) continue;
      if (!out.any((x) => sameShort(x, n))) out.add(n);
    }
    return out;
  }

  /// v10: لقواعد «بين أشخاص»: الأول والثاني + الإضافيون بلا تكرار.
  List<String> get pairPeople {
    final out = <String>[];
    for (final n in [person, person2, ...others]) {
      if (n.trim().isEmpty) continue;
      if (!out.any((x) => sameShort(x, n))) out.add(n);
    }
    return out;
  }

  /// كل الأسماء اللي في القاعدة.
  List<String> get allNames => [person, person2, ...members, ...others]
      .where((e) => e.trim().isNotEmpty)
      .toList();

  /// القاعدة كاملة ولا لسه ناقصها حاجة؟
  bool get isComplete {
    if (type == kRuleGroup) {
      final uniq = <String>[];
      for (final m in members) {
        if (!uniq.any((u) => sameShort(u, m))) uniq.add(m);
      }
      return uniq.length >= 2 && (optCover || optMove || optNoLeave);
    }
    if (type == kRuleMaxCoverAll) return maxDays >= 1;
    if (type == kRuleLeaveCap) return maxDays >= 1;
    if (person.trim().isEmpty) return false;
    if (type == kRuleWeekly) return units.isNotEmpty;
    if (type == kRuleJokerCard) return units.isNotEmpty || backups.isNotEmpty;
    if (type == kRuleDayOff) return true;
    if (type == kRuleMaxCover) return maxDays >= 1;
    if (type == kRuleNotTogether ||
        type == kRuleLink ||
        type == kRuleLinkAny ||
        type == kRuleApart) {
      return person2.trim().isNotEmpty && !sameShort(person, person2);
    }
    return unit.trim().isNotEmpty;
  }

  String get describe {
    final p = shortName(person);
    final pp = pairPeople.map(shortName).join(' و');
    final ps = people.map(shortName).join(' و');
    switch (type) {
      case kRuleLink:
        return '$p مربوط بـ${shortName(person2)}: إذا لم يكن ${shortName(person2)} في وحدته، يأخذ $p مكانه';
      case kRuleApart:
        return 'لا يُوزَّع $pp في الوحدة نفسها (تنبيه)';
      case kRuleGroup:
        final opts = [
          if (optCover) 'يغطّي بعضهم بعضًا',
          if (optMove) 'يتحركون معًا',
          if (optNoLeave) 'لا يأخذون إجازة معًا',
        ];
        final nm = label.trim().isEmpty ? 'مجموعة' : 'مجموعة «${label.trim()}»';
        return '$nm: ${members.map(shortName).join('، ')}'
            '${opts.isEmpty ? '' : ' — ${opts.join(' / ')}'}';
      case kRuleCover:
        return '$ps يغطّي $unit إذا نقصها أحد (إجازة أو تكليف)';
      case kRuleForbid:
        return 'لا يُوزَّع $ps في $unit';
      case kRuleFixedDay:
        return '$ps يوم ${arabicWeekdays[weekday - 1]} في $unit';
      case kRuleWeekly:
        final parts = [
          for (var i = 0; i < units.length; i++)
            dayOf(i) == 0 ? units[i] : '${units[i]} (${arabicWeekdays[dayOf(i) - 1]})'
        ];
        return '$ps يذهب كل أسبوع إلى: ${parts.join('، ')} — والتغطية أولًا';
      case kRuleNotTogether:
        return 'لا يأخذ $pp إجازة في اليوم نفسه (تنبيه)';
      case kRuleDayOff:
        return 'يوم ${arabicWeekdays[weekday - 1]} راحة لـ$ps (لا يُوزَّع)';
      case kRulePinUnit:
        return 'يبقى $ps في $unit طوال الأسبوع';
      case kRuleLeaveCap:
        return 'تنبيه إذا زادت إجازات ${unit.trim().isEmpty ? 'أي وحدة' : unit} عن $maxDays ${maxDays == 1 ? 'إجازة' : 'إجازات'} في اليوم الواحد';
      case kRuleLinkAny:
        return '$p يحلّ محلّ ${shortName(person2)} إذا كان ${shortName(person2)} في إجازة';
      case kRuleMaxCoverAll:
        return 'لا يغطّي أي جوكر أكثر من $maxDays ${maxDays == 1 ? 'يوم' : 'أيام'} في الأسبوع (ما لم تكن له قاعدة خاصة)';
      case kRuleMaxCover:
        return 'لا يغطّي $ps أكثر من $maxDays ${maxDays == 1 ? 'يوم' : 'أيام'} في الأسبوع';
      case kRuleJokerCard:
        final main = [
          for (var i = 0; i < units.length; i++)
            dayOf(i) == 0 ? units[i] : '${units[i]} (${arabicWeekdays[dayOf(i) - 1]})'
        ];
        final parts = <String>[
          if (main.isNotEmpty) 'وحدته: ${main.join('، ')}',
          if (units.length == 1 && unit.trim().isNotEmpty)
            'وإذا صار فيها أساسيان: $unit',
          if (backups.isNotEmpty) 'احتياطي: ${backups.join('، ')}',
        ];
        return '$p — ${parts.join(' — ')}';
    }
    return p;
  }
}

/// v8: كام حد ناقص من الوحدة في اليوم ده.
/// = الإجازات (اللي متسجلش مين بيغطيها لو uncoveredOnly)
///   + (لو tasks) أساسي من الوحدة متكلف في وحدة تانية
///   − (لو tasks) حد مش جوكر جاي متكلف فيها من وحدة تانية.
/// من غير تكليف = عدد الإجازات زي v7 بالظبط.
int unitPulledCount(String uk, List<DailyRecord> dayRecs, List<Employee> employees,
    {bool tasks = false, bool uncoveredOnly = false}) {
  var n = 0;
  for (final r in dayRecs) {
    if (uncoveredOnly && r.coveredBy.trim().isNotEmpty) continue;
    if (isLeaveType(r.type)) {
      if (matchUnitKeyGlobal(r.unit) == uk) n++;
      continue;
    }
    if (!tasks || r.type != 'تكليف') continue;
    Employee? emp;
    for (final e in employees) {
      if (e.id == r.employeeId) {
        emp = e;
        break;
      }
    }
    emp ??= employees.where((e) => sameShort(e.name, r.employeeName)).firstOrNull;
    if (emp == null || emp.role == 'مشرف' || isJokerRole(emp.role)) continue;
    final home = matchUnitKeyGlobal(emp.unit);
    final target = matchUnitKeyGlobal(r.unit);
    if (home == uk && target != uk) n++;
    if (target == uk && home != uk) n--;
  }
  return n < 0 ? 0 : n;
}

/// v8: الجواكر اللي قاعدة من قواعدهم بتسمّي الوحدة (بالأولوية: أسبوعي ← تغطية ← يوم ثابت).
List<String> ruleJokersForUnit(TeamRules r, String unit, List<String> jokerNames) {
  final uk = matchUnitKeyGlobal(unit) ?? unit;
  bool names(String u) => u.trim().isNotEmpty && (matchUnitKeyGlobal(u) ?? u) == uk;
  final out = <String>[];
  // v9: كروت الجواكر الأول (وحداته الأساسية، بعدين الاحتياطي بالترتيب)
  for (final pass in [0, 1]) {
    final hits = <MapEntry<int, String>>[];
    var idx = 0;
    for (final c in r.custom) {
      idx++;
      if (!c.enabled || !c.isComplete || c.type != kRuleJokerCard) continue;
      if (pass == 0) {
        if (c.units.any(names)) hits.add(MapEntry(idx, c.person));
      } else {
        for (var i = 0; i < c.backups.length; i++) {
          if (names(c.backups[i])) hits.add(MapEntry(c.rankOf(i) * 10000 + idx, c.person));
        }
      }
    }
    hits.sort((a, b) => a.key.compareTo(b.key));
    for (final h in hits) {
      for (final n in jokerNames) {
        if (sameShort(n, h.value) && !out.contains(n)) out.add(n);
      }
    }
  }
  for (final t in [kRuleWeekly, kRuleCover, kRuleFixedDay]) {
    for (final c in r.custom) {
      if (!c.enabled || !c.isComplete || c.type != t) continue;
      final hit = t == kRuleWeekly ? c.units.any(names) : names(c.unit);
      if (!hit) continue;
      for (final n in jokerNames) {
        if (sameShort(n, c.person) && !out.contains(n)) out.add(n);
      }
    }
  }
  return out;
}

/// بيطبّق القواعد الإضافية على توزيع يوم واحد — بعد القواعد الأساسية.
/// القواعد الأساسية ليها الأولوية: أي حد عليه سجل في اليومية (إجازة/تكليف/تغطية)
/// أو اتنقل تغطية بالقواعد الأساسية مش بيتلمس. من غير قواعد إضافية = نفس النتيجة بالظبط.
void applyCustomRulesToDay({
  required Map<String, String> dayMap,
  required Map<String, String> bases,
  required List<CustomRule> rules,
  required DateTime dt,
  required List<DailyRecord> dayRecs,
  List<Employee> linkEmployees = const [],
  Map<String, int>? coverUsed,
  TeamRules? teamRules,
  /// v8: التكليف بيتحسب (أساسي متكلف برّه وحدته = وحدته ناقصة)
  bool tasks = false,
}) {
  final TR = (teamRules ?? currentRules).effective();
  final active = rules.where((r) => r.enabled && r.isComplete).toList();
  if (active.isEmpty) return;

  String? keyFor(String person) {
    final n = normalizeAr(person);
    for (final k in dayMap.keys) {
      if (normalizeAr(k) == n) return k;
    }
    for (final k in dayMap.keys) {
      if (sameShort(k, person)) return k;
    }
    return null;
  }

  bool recordDriven(String name) => dayRecs.any((r) =>
      (sameShort(r.employeeName, name) &&
          (isLeaveType(r.type) || r.type == 'تكليف')) ||
      (r.coveredBy.isNotEmpty && sameShort(r.coveredBy, name)));

  String unitKey(String u) => matchUnitKeyGlobal(u) ?? u;
  // v17 (طلب أحمد): ناس «زر التناوب» أساسيين في وحدتهم — مبيتاخدوش بدل إجازة / تغطية
  bool rotPerson(String k) => TR.isRotationPersonName(k);

  // طلب أحمد ٣١/١٢: الاتنين بتوع التناوب ميتجمعوش في وحدة واحدة تلقائيًا —
  // التجميع بس بتسجيل تغطية أو تكليف صريح (أو تعديل يدوي). قاعدة إضافية
  // (يوم ثابت/تثبيت/أسبوعي) ما تنقلش واحد منهم لوحدة شريكه.
  bool rotGather(String k, String unit) {
    if (!rotPerson(k)) return false;
    final uk = unitKey(unit);
    if (uk == unitKey(bases[k] ?? '')) return false;
    for (final m in TR.rotationRules()) {
      final lead = '${m['rotationLead'] ?? ''}';
      final ps =
          (m['partners'] as List?)?.map((e) => '$e').toList() ?? const <String>[];
      if (!sameShort(k, lead) && !ps.any((x) => sameShort(k, x))) continue;
      if (uk == unitKey('${m['rotUnitA'] ?? ''}') ||
          uk == unitKey('${m['rotUnitB'] ?? ''}')) {
        return true;
      }
    }
    return false;
  }

  // 0) يوم راحة: لا يُوزَّع الموظف في ذلك اليوم (يصبح احتياطي).
  // الأولوية للقواعد الأساسية والسجلات: من عليه سجل لا يُلمس.
  bool offToday(String k) => active.any((r) =>
      r.type == kRuleDayOff &&
      r.weekday == dt.weekday &&
      r.people.any((p) => sameShort(p, k)));
  for (final r in active.where((r) => r.type == kRuleDayOff)) {
    if (r.weekday != dt.weekday) continue;
    for (final p in r.people) {
      final k = keyFor(p);
      if (k == null || recordDriven(k)) continue;
      final cur = dayMap[k] ?? '';
      if (cur == 'إجازة' || cur.contains('(')) continue;
      dayMap[k] = 'احتياطي';
    }
  }

  // 1) يوم ثابت: بس لو الجوكر في مكانه الأساسي (مش متحرك لتغطية)
  for (final r in active.where((r) => r.type == kRuleFixedDay)) {
    if (r.weekday != dt.weekday) continue;
    for (final p in r.people) {
      final k = keyFor(p);
      if (k == null || recordDriven(k) || offToday(k)) continue;
      if (dayMap[k] != bases[k]) continue;
      if (rotGather(k, r.unit)) continue;
      dayMap[k] = r.unit;
    }
  }

  // 1ب) تثبيت في وحدة: يبقى في الوحدة طوال الأسبوع (ما دام في مكانه الأساسي)
  for (final r in active.where((r) => r.type == kRulePinUnit)) {
    for (final p in r.people) {
      final k = keyFor(p);
      if (k == null || recordDriven(k) || offToday(k)) continue;
      if (dayMap[k] != bases[k]) continue;
      if (rotGather(k, r.unit)) continue;
      dayMap[k] = r.unit;
    }
  }

  bool coveredByOther(String uk, String except) => dayMap.entries.any((e) =>
      e.key != except &&
      e.value.contains('تغطية') &&
      matchUnitKeyGlobal(e.value) == uk);

  // 1ب) v8: جوكر ليه وحدات معينة كل أسبوع — التغطية الأول، بعدين يوم الوحدة، وإلا بيتوزع على الأسبوع
  for (final r in active.where((r) => r.type == kRuleWeekly)) {
    for (final p in r.people) {
      final k = keyFor(p);
      if (k == null || recordDriven(k) || offToday(k)) continue;
      if (dayMap[k] != bases[k]) continue; // القواعد الأساسية أو يوم ثابت حركوه
    String? pick;
    for (final u in (r.coverMains && !rotPerson(k)) ? r.units : const <String>[]) {
      final uk = unitKey(u);
      if (TR.unitClosedOn(uk, dt)) continue;
      if (unitPulledCount(uk, dayRecs, linkEmployees, tasks: tasks, uncoveredOnly: true) > 0 &&
          !coveredByOther(uk, k)) {
        pick = '$u (تغطية)';
        break;
      }
    }
    if (pick == null) {
      for (var i = 0; i < r.units.length; i++) {
        if (r.dayOf(i) == dt.weekday &&
            !TR.unitClosedOn(unitKey(r.units[i]), dt) &&
            !rotGather(k, r.units[i])) {
          pick = r.units[i];
          break;
        }
      }
    }
    if (pick == null) {
      final anyDay = [
        for (var i = 0; i < r.units.length; i++)
          if (r.dayOf(i) == 0) r.units[i]
      ];
      final fixed = {for (var i = 0; i < r.units.length; i++) r.dayOf(i)}..remove(0);
      final freeDays = kWorkWeekdays.where((w) => !fixed.contains(w)).toList();
      final idx = freeDays.indexOf(dt.weekday);
      if (anyDay.isNotEmpty && idx >= 0) {
        final u = anyDay[idx % anyDay.length];
        if (!TR.unitClosedOn(unitKey(u), dt) && !rotGather(k, u)) pick = u;
      }
    }
    if (pick != null) dayMap[k] = pick;
    }
  }

  // 2) تغطية: الوحدة فيها إجازة ومحدش بيغطيها
  for (final r in active.where((r) => r.type == kRuleCover)) {
    final uk = unitKey(r.unit);
    if (TR.unitClosedOn(uk, dt)) continue;
    // v7: فيها إجازة محدش بيغطيها؛ v8: + أساسي متكلف برّه (لو شغال)
    if (unitPulledCount(uk, dayRecs, linkEmployees, tasks: tasks, uncoveredOnly: true) == 0) {
      continue;
    }
    String? k;
    for (final p in r.people) {
      final cand = keyFor(p);
      if (cand == null || recordDriven(cand) || offToday(cand) || rotPerson(cand)) continue;
      final curC = dayMap[cand] ?? '';
      if (curC == 'إجازة' || curC.contains('(')) continue;
      k = cand;
      break;
    }
    if (k == null) continue;
    final cur = dayMap[k] ?? '';
    if (cur == 'إجازة' || cur.contains('(')) continue;
    final covered = dayMap.entries.any((e) =>
        e.key != k &&
        e.value.contains('تغطية') &&
        matchUnitKeyGlobal(e.value) == uk);
    if (covered) continue;
    dayMap[k] = '${r.unit} (تغطية)';
  }

  bool isFree(String k) {
    if (recordDriven(k) || offToday(k) || rotPerson(k)) return false;
    final cur = dayMap[k] ?? '';
    if (cur == 'إجازة' || cur.contains('(')) return false;
    return cur == bases[k];
  }

  bool unitCoveredByJoker(String uk, String except) => dayMap.entries.any((e) =>
      e.key != except &&
      e.value.contains('تغطية') &&
      matchUnitKeyGlobal(e.value) == uk);

  bool closedToday(String uk) => TR.unitClosedOn(uk, dt);

  // 2ب) ربط: فلان مربوط بفلان — لو التاني مش في وحدته (إجازة/تكليف/اتحرك) الأول ياخد مكانه
  for (final r in active.where((r) => r.type == kRuleLink)) {
    final k = keyFor(r.person);
    if (k == null || !isFree(k)) continue;
    String? uk;
    var away = false;
    final otherKey = keyFor(r.person2);
    if (otherKey != null) {
      uk = matchUnitKeyGlobal(bases[otherKey] ?? '');
      final cur = dayMap[otherKey] ?? '';
      away = cur == 'إجازة' || cur != bases[otherKey];
    } else {
      final emp = linkEmployees.where((e) => sameShort(e.name, r.person2));
      if (emp.isNotEmpty) uk = matchUnitKeyGlobal(emp.first.unit);
      away = dayRecs.any((x) =>
          sameShort(x.employeeName, r.person2) &&
          (isLeaveType(x.type) || x.type == 'تكليف'));
    }
    if (!away || uk == null || closedToday(uk)) continue;
    if (dayRecs.any((x) =>
        sameShort(x.employeeName, r.person2) &&
        isLeaveType(x.type) &&
        x.coveredBy.trim().isNotEmpty)) {
      continue; // متسجل مين بيغطيه في اليومية
    }
    if (unitCoveredByJoker(uk, k)) continue;
    dayMap[k] = '$uk (تغطية)';
  }

  // 2ج) مجموعة «يغطوا بعض»: واحد من المجموعة إجازة ← جوكر فاضي من نفس المجموعة ياخد مكانه
  for (final r in active.where((r) => r.type == kRuleGroup && r.optCover)) {
    for (final m in r.members) {
      final lv = dayRecs.where((x) =>
          sameShort(x.employeeName, m) &&
          isLeaveType(x.type) &&
          x.coveredBy.trim().isEmpty);
      String? uk;
      if (lv.isNotEmpty) {
        uk = matchUnitKeyGlobal(lv.first.unit);
      } else if (tasks) {
        // v8: عضو متكلف في وحدة تانية = وحدته محتاجة حد
        final tk = dayRecs.where((x) =>
            sameShort(x.employeeName, m) && x.type == 'تكليف' && x.coveredBy.trim().isEmpty);
        final emp = linkEmployees.where((e) => sameShort(e.name, m));
        if (tk.isEmpty || emp.isEmpty) continue;
        final home = matchUnitKeyGlobal(emp.first.unit);
        if (home == null || matchUnitKeyGlobal(tk.first.unit) == home) continue;
        uk = home;
      } else {
        continue;
      }
      if (uk == null || closedToday(uk)) continue;
      if (unitCoveredByJoker(uk, '')) continue;
      for (final o in r.members) {
        if (sameShort(o, m)) continue;
        final k = keyFor(o);
        if (k == null || !isFree(k)) continue;
        if (matchUnitKeyGlobal(bases[k] ?? '') == uk) continue; // أصلاً هناك
        dayMap[k] = '$uk (تغطية)';
        break;
      }
    }
  }

  // 2د) مجموعة «يتحركوا مع بعض»: واحد راح يغطي وحدة ← الباقيين الفاضيين يروحوا معاه
  for (final r in active.where((r) => r.type == kRuleGroup && r.optMove)) {
    String? target;
    for (final m in r.members) {
      final k = keyFor(m);
      if (k == null) continue;
      final v = dayMap[k] ?? '';
      if (v.contains('تغطية')) {
        target = matchUnitKeyGlobal(v);
        if (target != null) break;
      }
    }
    if (target == null) continue;
    for (final o in r.members) {
      final k = keyFor(o);
      if (k == null || !isFree(k)) continue;
      if (matchUnitKeyGlobal(bases[k] ?? '') == target) continue;
      dayMap[k] = '$target (تغطية)';
    }
  }

  // 3) منع: لو اتحط في الوحدة الممنوعة يبقى احتياطي
  for (final r in active.where((r) => r.type == kRuleForbid)) {
    for (final p in r.people) {
      final k = keyFor(p);
      if (k == null || recordDriven(k)) continue;
      final cur = dayMap[k] ?? '';
      if (cur == 'إجازة') continue;
      if (matchUnitKeyGlobal(cur) == unitKey(r.unit) ||
          normalizeAr(cur) == normalizeAr(r.unit)) {
        dayMap[k] = 'احتياطي';
      }
    }
  }

  // 4) حد أقصى للتغطية: بعد استنفاد الأيام يعود الموظف إلى مكانه الأساسي.
  // التغطية المسجلة في اليومية لا تُلغى لكنها تُحتسب ضمن العدد.
  if (coverUsed != null) {
    for (final r in active.where((r) => r.type == kRuleMaxCover)) {
      for (final p in r.people) {
        final k = keyFor(p);
        if (k == null) continue;
        if (!(dayMap[k] ?? '').contains('تغطية')) continue;
        final used = coverUsed[k] ?? 0;
        if (used >= r.maxDays && !recordDriven(k)) {
          final base = bases[k] ?? '';
          dayMap[k] = base.isEmpty ? 'احتياطي' : base;
        } else {
          coverUsed[k] = used + 1;
        }
      }
    }
    // v13: حد عام لكل من ليس له حد خاص
    final capped = <String>{};
    for (final r in active.where((r) => r.type == kRuleMaxCover)) {
      for (final p in r.people) {
        final k = keyFor(p);
        if (k != null) capped.add(k);
      }
    }
    for (final r in active.where((r) => r.type == kRuleMaxCoverAll)) {
      for (final k in dayMap.keys.toList()) {
        if (capped.contains(k)) continue;
        if (!(dayMap[k] ?? '').contains('تغطية')) continue;
        capped.add(k);
        final used = coverUsed[k] ?? 0;
        if (used >= r.maxDays && !recordDriven(k)) {
          final base = bases[k] ?? '';
          dayMap[k] = base.isEmpty ? 'احتياطي' : base;
        } else {
          coverUsed[k] = used + 1;
        }
      }
    }
  }
}

/// تنبيهات «مايبقوش إجازة مع بعض» ليوم معيّن.
List<String> notTogetherWarnings(
    String dateIso, List<DailyRecord> records, TeamRules rules) {
  final out = <String>[];
  final dayLeaves =
      records.where((r) => r.date == dateIso && isLeaveType(r.type)).toList();
  for (final r in rules.custom) {
    if (!r.enabled || r.type != kRuleNotTogether || !r.isComplete) continue;
    final off = r.pairPeople
        .where((m) => dayLeaves.any((x) => sameShort(x.employeeName, m)))
        .map(shortName)
        .toList();
    if (off.length >= 2) {
      out.add('${off.join(' و')} إجازة في اليوم نفسه');
    }
  }
  for (final r in rules.custom) {
    if (!r.enabled || r.type != kRuleLeaveCap || !r.isComplete) continue;
    final counts = <String, int>{};
    for (final x in dayLeaves) {
      final uk = matchUnitKeyGlobal(x.unit);
      if (uk == null) continue;
      if (r.unit.trim().isNotEmpty && matchUnitKeyGlobal(r.unit) != uk) continue;
      counts[uk] = (counts[uk] ?? 0) + 1;
    }
    counts.forEach((uk, n) {
      if (n > r.maxDays) out.add('$uk: $n إجازات في اليوم نفسه (الحد ${r.maxDays})');
    });
  }
  for (final r in rules.custom) {
    if (!r.enabled || r.type != kRuleGroup || !r.optNoLeave || !r.isComplete) {
      continue;
    }
    final off = r.members
        .where((m) => dayLeaves.any((x) => sameShort(x.employeeName, m)))
        .map(shortName)
        .toList();
    if (off.length >= 2) {
      final nm = r.label.trim().isEmpty ? 'نفس المجموعة' : 'مجموعة «${r.label.trim()}»';
      out.add('${off.join(' و')} إجازة في نفس اليوم ($nm)');
    }
  }
  return out;
}

/// تنبيهات «مايتحطوش في نفس الوحدة» من شاشة المتواجدين في يوم.
List<String> apartWarnings(
    Map<String, List<Map<String, String>>> roster, TeamRules rules) {
  final out = <String>[];
  for (final r in rules.custom) {
    if (!r.enabled || r.type != kRuleApart || !r.isComplete) continue;
    roster.forEach((unit, people) {
      final inside = r.pairPeople
          .where((m) => people.any((p) => sameShort(p['name'] ?? '', m)))
          .map(shortName)
          .toList();
      if (inside.length >= 2) {
        out.add('${inside.join(' و')} معًا في $unit');
      }
    });
  }
  return out;
}

/// ترتيب مفاتيح القواعد — نفس الترتيب اللي النسخ 2 و 3 كانت بتكتبه في النسخة الاحتياطية.
const List<String> kRuleKeyOrder = [
  'ajamiJoker',
  'ajamiJokerUnit',
  'ajamiJokerAltUnit',
  'ajamiChain',
  'abisJoker',
  'abisJokerBase',
  'abisJokerCovers',
  'moharamJoker',
  'moharamJokerCovers',
  'montazaJoker',
  'montazaJokerUnit',
  'montazaJokerAltUnit',
  'rotationLead',
  'partners',
  'moharamBasic',
  'saturdayAbisName',
  'supExclusive',
  'supFlex',
  'companyJokers',
];

/// النسخ 2 و 3 كانت بتسمي مفاتيح القواعد بأسماء ناس. عشان منكتبش الأسماء دي في الكود،
/// بنقرا النسخة القديمة بالترتيب (نفس الترتيب بالظبط، ومتأكدين منه بالمفاتيح اللي مش أسماء).
Map<String, dynamic> legacyRulesRemap(Map<String, dynamic> j) {
  if (j.containsKey('ajamiJoker')) return j;
  final keys = j.keys.toList();
  final anchored = keys.length >= kRuleKeyOrder.length &&
      keys[3] == 'ajamiChain' &&
      keys[13] == 'partners' &&
      keys[15] == 'saturdayAbisName' &&
      keys[16] == 'supExclusive';
  if (!anchored) return j;
  final out = <String, dynamic>{};
  for (var i = 0; i < keys.length; i++) {
    out[i < kRuleKeyOrder.length ? kRuleKeyOrder[i] : keys[i]] = j[keys[i]];
  }
  return out;
}

// ==================== أنواع القواعد (v6) ====================
// كل قاعدة ليها نوع بيحدد هي بتأثر على إيه:
//   جوكر = توزيع الجواكر (جدول التشغيل + شيت الجواكر للشركة)
//   مشرف = خط سير المشرف (شيت المشرف)
//   عام  = الوحدات وتمام اليومية والتحذيرات (العدد المطلوب، الإجازة الرسمية، تنبيهات)
// التسطيبة الجديدة مفيهاش ولا قاعدة ولا وحدة ولا اسم؛ كله من «إنشاء جديد» أو التيم أو النسخة الاحتياطية.
const String kTypeJoker = 'جوكر';
const String kTypeSup = 'مشرف';
const String kTypeGeneral = 'عام';
const List<String> kRuleTargets = [kTypeJoker, kTypeSup, kTypeGeneral];

/// (أ) false = قاعدة المشرف زي أي قاعدة: مش موجودة في التسطيبة الجديدة وتتمسح.
/// (ب) true  = قاعدة «خط سير المشرف» ثابتة دايماً ومتتمسحش.
const bool kSupervisorRuleBuiltIn = false;

// القواعد الأساسية القديمة (كل واحدة تتضاف مرة واحدة)
const String kBCompany = 'companySheet';
const String kBAjami = 'ajami';
const String kBAbis = 'abis';
const String kBMoharam = 'moharam';
const String kBMontaza = 'montaza';
const String kBRotation = 'rotation';
/// v13: القواعد الأساسية اللي ينفع تتضاف أكتر من مرة.
const Set<String> kMultiBuiltins = {'rotation', 'moharam', 'closure'};
const String kBSupRoute = 'supRoute';
const String kBSupAvoid = 'supAvoid';
const String kBSupFollow = 'supFollow';
const String kBSaturday = 'saturday';
const String kBHeadcount = 'headcount';
const String kBClosure = 'closure';

const List<String> kBuiltinOrder = [
  kBCompany,
  kBAjami,
  kBAbis,
  kBMoharam,
  kBMontaza,
  kBRotation,
  kBSupRoute,
  kBSupAvoid,
  kBSupFollow,
  kBSaturday,
  kBHeadcount,
  kBClosure,
];

const Map<String, String> kBuiltinTarget = {
  kBCompany: kTypeJoker,
  kBAjami: kTypeJoker,
  kBAbis: kTypeJoker,
  kBMoharam: kTypeJoker,
  kBMontaza: kTypeJoker,
  kBRotation: kTypeJoker,
  kBSupRoute: kTypeSup,
  kBSupAvoid: kTypeSup,
  kBSupFollow: kTypeSup,
  kBSaturday: kTypeSup,
  kBHeadcount: kTypeGeneral,
  kBClosure: kTypeGeneral,
};

const Map<String, String> kBuiltinLabels = {
  kBCompany: 'ترتيب جواكر شيت الشركة',
  kBAjami: 'جوكر مثبت في وحدة + بدلاؤه وقت إجازته',
  kBAbis: 'جوكر وحدة بيغطي وحدات معينة وقت الإجازة بس',
  kBMoharam: 'جوكر مربوط بأساسي + يومين بالتناوب في وحدة تانية',
  kBMontaza: 'جوكر مثبت في وحدة طول ما فيها أساسي واحد',
  kBRotation: 'تناوب جوكرَين بين وحدتين (زر التناوب)',
  kBSupRoute:
      'خط سير المشرف: وحدته ٣ أيام + وحدة متعارضة + وحدات مرنة + المنفذ مرة في الشهر',
  kBSupAvoid: 'المشرف ميروحش وحدة يوم ما جوكر معين فيها',
  kBSupFollow: 'لو جوكر برة وحدته المشرف يروح وحدته',
  kBSaturday: 'السبت: المشرف ميروحش وحدته طول ما موظف معين فيها',
  kBHeadcount: 'العدد المطلوب في كل وحدة + وحدات الفرد الواحد',
  kBClosure: 'وحدة إجازة رسمية يوم معين وموظفينها في وحدة تانية',
};

/// نوع القاعدة الإضافية (جوكر ولا عام).
String customRuleTarget(String type) =>
    (type == kRuleNotTogether ||
            type == kRuleApart ||
            type == kRuleLeaveCap ||
            type == kRuleLinkAny ||
            type == kRuleMaxCoverAll)
        ? kTypeGeneral
        : kTypeJoker;

/// دور «جوكر مؤقت»: بيظهر في جدول الجواكر وشيت التشغيل بس، ومبيدخلش شيت الجواكر للشركة أبداً.
const String kRoleTempJoker = 'جوكر مؤقت';
bool isJokerRole(String role) => role == 'جوكر' || role == kRoleTempJoker;

/// اسم الوحدة من غير «مجمع/وحدة مرور/منفذ» عشان نقارن بيه اسم الوحدة المكتوب عند الموظف.
String unitCore(String u) {
  var n = normalizeAr(u);
  for (final pre in ['مجمع ', 'وحده مرور ', 'وحده ق.م ', 'منفذ ']) {
    if (n.startsWith(pre)) n = n.substring(pre.length).trim();
  }
  return n;
}

class TeamRules {
  // جوكر مثبت في وحدة + بدلاؤه
  String ajamiJoker;
  String ajamiJokerUnit;
  String ajamiJokerAltUnit;
  List<String> ajamiChain;
  // جوكر وحدة ووحدات تغطيته وقت الإجازة فقط
  String abisJoker;
  String abisJokerBase;
  List<String> abisJokerCovers;
  // جوكر مربوط بأساسي ووحدات تغطيته وقت الإجازة فقط
  String moharamJoker;
  List<String> moharamJokerCovers;
  String moharamUnit; // وحدة الأساسي المربوط بيه
  String moharamAltUnit; // الوحدة اللي بيروحها يومين بالتناوب
  String moharamBasicCoverUnit; // الوحدة اللي الأساسي بيغطيها لما جوكرين التناوب يبعدوا
  // جوكر مثبت تاني
  String montazaJoker;
  String montazaJokerUnit;
  String montazaJokerAltUnit;
  // التناوب بين وحدتين
  String rotationLead;
  List<String> partners;
  String rotUnitA;
  String rotUnitB;
  // الأساسي اللي الجوكر المربوط مربوط بيه
  String moharamBasic;
  // موظف اللي بيكون في وحدة المشرف يوم السبت
  String saturdayAbisName;
  // المشرف: وحدته، الوحدات اللي ميتجمعش منها أكتر من واحدة، المرنة، والمنفذ الشهري
  String supHomeUnit;
  List<String> supExclusive;
  List<String> supFlex;
  String supPortUnit;
  // جواكر شيت الشركة (٤ بالظبط زي القالب). فاضية = أول ٤ «جوكر» في جدول الجواكر.
  List<String> companyJokers;
  // القواعد الأساسية اللي اتضافت (مفاتيح kB...). اللي مش هنا = مش موجودة خالص.
  List<String> builtins;
  // قواعد المشرف (نوع مشرف)
  String supAvoidJoker;
  String supAvoidUnit;
  String supFollowJoker;
  String supFollowUnit;
  // قواعد عامة: العدد المطلوب ووحدات الفرد الواحد
  Map<String, int> headcount;
  List<String> singleUnits;
  // قاعدة عامة: وحدة إجازة رسمية يوم معين وموظفينها بيروحوا وحدة تانية
  String closureUnit;
  int closureWeekday;
  String closureMoveTo;
  // الوحدات اللي المستخدم كتبها بنفسه + اسم كل وحدة في شيت ManPower (لو مختلف)
  List<String> units;
  Map<String, String> unitSheetNames;
  // المحافظة (بتتكتب في الشيتات) — فاضية = اللي أغلب التيم فيها
  String gov;
  // قواعد إضافية بيضيفها المستخدم من شاشة القواعد
  List<CustomRule> custom;
  // v13: نسخ إضافية من القواعد الأساسية اللي بتتكرر (تناوب / مربوط بأساسي /
  // إجازة رسمية). كل نسخة خريطة بنفس أسماء حقول القاعدة.
  Map<String, List<Map<String, dynamic>>> extraInstances;
  // أسماء لنفس الشخص: الاسم القديم ← الاسم الصح (بتتملا من البيانات، مش من الكود)
  Map<String, String> aliases;
  // رصيد الإجازات لكل الموظفين لكل سنة: {"2027": {"annual": 21, "casual": 7}}
  Map<String, Map<String, int>> yearBalances;
  // v7: الإعدادات + بيانات ManPower (الإضافات، اللي من برّه، الترتيب)
  AppSettings settings;
  ManPowerData mp;
  /// اتقرت من نسخة قبل v6 (مفيهاش «builtins») — محتاجة [completeLegacyUnits].
  bool legacy = false;

  /// مفيش ولا اسم ولا وحدة في الكود — كل حاجة بتيجي من المستخدم أو النسخة الاحتياطية.
  TeamRules({
    this.ajamiJoker = '',
    this.ajamiJokerUnit = '',
    this.ajamiJokerAltUnit = '',
    List<String>? ajamiChain,
    this.abisJoker = '',
    this.abisJokerBase = '',
    List<String>? abisJokerCovers,
    this.moharamJoker = '',
    List<String>? moharamJokerCovers,
    this.moharamUnit = '',
    this.moharamAltUnit = '',
    this.moharamBasicCoverUnit = '',
    this.montazaJoker = '',
    this.montazaJokerUnit = '',
    this.montazaJokerAltUnit = '',
    this.rotationLead = '',
    List<String>? partners,
    this.rotUnitA = '',
    this.rotUnitB = '',
    this.moharamBasic = '',
    this.saturdayAbisName = '',
    this.supHomeUnit = '',
    List<String>? supExclusive,
    List<String>? supFlex,
    this.supPortUnit = '',
    List<String>? companyJokers,
    List<String>? builtins,
    this.supAvoidJoker = '',
    this.supAvoidUnit = '',
    this.supFollowJoker = '',
    this.supFollowUnit = '',
    Map<String, int>? headcount,
    List<String>? singleUnits,
    this.closureUnit = '',
    this.closureWeekday = DateTime.saturday,
    this.closureMoveTo = '',
    List<String>? units,
    Map<String, String>? unitSheetNames,
    this.gov = '',
    List<CustomRule>? custom,
    Map<String, List<Map<String, dynamic>>>? extraInstances,
    Map<String, String>? aliases,
    Map<String, Map<String, int>>? yearBalances,
    AppSettings? settings,
    ManPowerData? mp,
  })  : settings = settings ?? AppSettings(),
        mp = mp ?? ManPowerData(),
        ajamiChain = ajamiChain ?? <String>[],
        abisJokerCovers = abisJokerCovers ?? <String>[],
        moharamJokerCovers = moharamJokerCovers ?? <String>[],
        partners = partners ?? <String>[],
        supExclusive = supExclusive ?? <String>[],
        supFlex = supFlex ?? <String>[],
        companyJokers = companyJokers ?? <String>[],
        builtins = builtins ?? <String>[],
        headcount = headcount ?? <String, int>{},
        singleUnits = singleUnits ?? <String>[],
        units = units ?? <String>[],
        unitSheetNames = unitSheetNames ?? <String, String>{},
        custom = custom ?? <CustomRule>[],
        extraInstances = extraInstances ?? <String, List<Map<String, dynamic>>>{},
        aliases = aliases ?? <String, String>{},
        yearBalances = yearBalances ?? <String, Map<String, int>>{};

  /// هل في أي اسم متحدد في القواعد؟
  bool get hasAnyPerson =>
      [
        ajamiJoker,
        abisJoker,
        moharamJoker,
        montazaJoker,
        rotationLead,
        moharamBasic,
        saturdayAbisName,
        supAvoidJoker,
        supFollowJoker,
      ].any((e) => e.trim().isNotEmpty) ||
      ajamiChain.isNotEmpty ||
      partners.isNotEmpty ||
      companyJokers.isNotEmpty;

  /// هل في أي قاعدة خالص (أساسية أو إضافية)؟
  bool get hasAnyRule =>
      builtins.isNotEmpty || custom.isNotEmpty || hasAnyPerson;

  /// القاعدة الأساسية دي موجودة؟
  bool isOn(String key) =>
      (key == kBSupRoute && kSupervisorRuleBuiltIn) || builtins.contains(key);

  /// إضافة قاعدة أساسية (فاضية — المستخدم بيختار الأسماء والوحدات).
  void addBuiltin(String key) {
    resetBuiltin(key);
    if (!builtins.contains(key)) builtins.add(key);
  }

  /// مسح قاعدة أساسية: بتتشال من القواعد وكل قيمها بتتمسح.
  void removeBuiltin(String key) {
    if (key == kBSupRoute && kSupervisorRuleBuiltIn) return;
    builtins.remove(key);
    extraInstances.remove(key);
    resetBuiltin(key);
  }

  // ---------- v13: نسخ إضافية من القواعد الأساسية ----------

  /// نسخة إضافية فاضية لقاعدة أساسية.
  Map<String, dynamic> addExtraInstance(String key) {
    final m = <String, dynamic>{};
    extraInstances.putIfAbsent(key, () => <Map<String, dynamic>>[]).add(m);
    return m;
  }

  List<Map<String, dynamic>> _extraOf(String key) =>
      extraInstances[key] ?? const <Map<String, dynamic>>[];

  String _instStr(Map<String, dynamic> m, String k) => '${m[k] ?? ''}'.trim();

  /// نسخ قاعدة التناوب: الأساسية (لو مفعّلة وكاملة) + النسخ الإضافية.
  List<Map<String, dynamic>> rotationRules() {
    final out = <Map<String, dynamic>>[];
    if (isOn(kBRotation) &&
        rotationLead.trim().isNotEmpty &&
        rotUnitA.trim().isNotEmpty &&
        rotUnitB.trim().isNotEmpty) {
      out.add(<String, dynamic>{
        'rotationLead': rotationLead,
        'partners': partners,
        'rotUnitA': rotUnitA,
        'rotUnitB': rotUnitB,
      });
    }
    for (final m in _extraOf(kBRotation)) {
      if (_instStr(m, 'rotationLead').isEmpty ||
          _instStr(m, 'rotUnitA').isEmpty ||
          _instStr(m, 'rotUnitB').isEmpty) {
        continue;
      }
      out.add(m);
    }
    return out;
  }

  /// v17 (طلب أحمد): الفرد ده من ناس «زر التناوب» (الأول أو شريك في أي نسخة تناوب)؟
  bool isRotationPersonName(String n) {
    if (n.trim().isEmpty) return false;
    for (final m in rotationRules()) {
      if (sameShort(n, '${m['rotationLead'] ?? ''}')) return true;
      final ps = (m['partners'] as List?)?.map((e) => '$e') ?? const <String>[];
      if (ps.any((p) => sameShort(n, p))) return true;
    }
    return false;
  }

  /// نسخ قاعدة «جوكر مربوط بأساسي».
  List<Map<String, dynamic>> moharamRules() {
    final out = <Map<String, dynamic>>[];
    if (isOn(kBMoharam) &&
        moharamJoker.trim().isNotEmpty &&
        moharamUnit.trim().isNotEmpty &&
        moharamAltUnit.trim().isNotEmpty &&
        moharamBasicCoverUnit.trim().isNotEmpty) {
      out.add(<String, dynamic>{
        'moharamJoker': moharamJoker,
        'moharamBasic': moharamBasic,
        'moharamJokerCovers': moharamJokerCovers,
        'moharamUnit': moharamUnit,
        'moharamAltUnit': moharamAltUnit,
        'moharamBasicCoverUnit': moharamBasicCoverUnit,
      });
    }
    for (final m in _extraOf(kBMoharam)) {
      if (_instStr(m, 'moharamJoker').isEmpty ||
          _instStr(m, 'moharamUnit').isEmpty ||
          _instStr(m, 'moharamAltUnit').isEmpty ||
          _instStr(m, 'moharamBasicCoverUnit').isEmpty) {
        continue;
      }
      out.add(m);
    }
    return out;
  }

  /// نسخ قاعدة «وحدة إجازة رسمية يوم معين».
  List<Map<String, dynamic>> closureRules() {
    final out = <Map<String, dynamic>>[];
    if (isOn(kBClosure) &&
        closureUnit.trim().isNotEmpty &&
        closureMoveTo.trim().isNotEmpty) {
      out.add(<String, dynamic>{
        'closureUnit': closureUnit,
        'closureWeekday': closureWeekday,
        'closureMoveTo': closureMoveTo,
      });
    }
    for (final m in _extraOf(kBClosure)) {
      if (_instStr(m, 'closureUnit').isEmpty ||
          _instStr(m, 'closureMoveTo').isEmpty) {
        continue;
      }
      out.add(m);
    }
    return out;
  }

  /// الوحدة اللي موظفينها بيروحوا لها في الإجازة الرسمية اللي بتخص الوحدة دي.
  /// نسخة الإجازة الرسمية اللي تخص هذه الوحدة في هذا اليوم (أو null).
  Map<String, dynamic>? closureInstanceOn(String rawUnit, DateTime dt) {
    for (final m in closureRules()) {
      final u = _instStr(m, 'closureUnit');
      final wd = m['closureWeekday'] is int
          ? m['closureWeekday'] as int
          : int.tryParse('${m['closureWeekday'] ?? ''}') ?? DateTime.saturday;
      if (u.isNotEmpty &&
          wd == dt.weekday &&
          normalizeAr(rawUnit).contains(unitCore(u))) {
        return m;
      }
    }
    return null;
  }

  String closureMoveToFor(String rawUnit) {
    for (final m in closureRules()) {
      final u = _instStr(m, 'closureUnit');
      if (u.isNotEmpty && normalizeAr(rawUnit).contains(unitCore(u))) {
        return _instStr(m, 'closureMoveTo');
      }
    }
    return closureMoveTo;
  }

  void resetBuiltin(String key) {
    switch (key) {
      case kBCompany:
        companyJokers = <String>[];
      case kBAjami:
        ajamiJoker = '';
        ajamiJokerUnit = '';
        ajamiJokerAltUnit = '';
        ajamiChain = <String>[];
      case kBAbis:
        abisJoker = '';
        abisJokerBase = '';
        abisJokerCovers = <String>[];
      case kBMoharam:
        moharamJoker = '';
        moharamBasic = '';
        moharamJokerCovers = <String>[];
        moharamUnit = '';
        moharamAltUnit = '';
        moharamBasicCoverUnit = '';
      case kBMontaza:
        montazaJoker = '';
        montazaJokerUnit = '';
        montazaJokerAltUnit = '';
      case kBRotation:
        rotationLead = '';
        partners = <String>[];
        rotUnitA = '';
        rotUnitB = '';
      case kBSupRoute:
        supHomeUnit = '';
        supExclusive = <String>[];
        supFlex = <String>[];
        supPortUnit = '';
      case kBSupAvoid:
        supAvoidJoker = '';
        supAvoidUnit = '';
      case kBSupFollow:
        supFollowJoker = '';
        supFollowUnit = '';
      case kBSaturday:
        saturdayAbisName = '';
      case kBHeadcount:
        headcount = <String, int>{};
        singleUnits = <String>[];
      case kBClosure:
        closureUnit = '';
        closureWeekday = DateTime.saturday;
        closureMoveTo = '';
    }
  }

  /// القاعدة الأساسية كاملة؟ (ناقصة = مش بتشتغل لحد ما تتكمّل)
  bool builtinComplete(String key) {
    bool f(String v) => v.trim().isNotEmpty;
    switch (key) {
      case kBCompany:
        return companyJokers.isNotEmpty;
      case kBAjami:
        return f(ajamiJoker) && f(ajamiJokerUnit) && f(ajamiJokerAltUnit);
      case kBAbis:
        return f(abisJoker) && f(abisJokerBase);
      case kBMoharam:
        return f(moharamJoker) &&
            f(moharamUnit) &&
            f(moharamAltUnit) &&
            f(moharamBasicCoverUnit);
      case kBMontaza:
        return f(montazaJoker) && f(montazaJokerUnit) && f(montazaJokerAltUnit);
      case kBRotation:
        return f(rotationLead) && f(rotUnitA) && f(rotUnitB);
      case kBSupRoute:
        return f(supHomeUnit) && supExclusive.isNotEmpty && supFlex.isNotEmpty;
      case kBSupAvoid:
        return f(supAvoidJoker) && f(supAvoidUnit);
      case kBSupFollow:
        return f(supFollowJoker) && f(supFollowUnit);
      case kBSaturday:
        return f(saturdayAbisName);
      case kBHeadcount:
        return headcount.values.any((v) => v > 0);
      case kBClosure:
        return f(closureUnit) && f(closureMoveTo);
    }
    return false;
  }

  /// القواعد زي ما المحرك بيشوفها: أي قاعدة أساسية مش موجودة أو ناقصة = كأنها مش موجودة.
  TeamRules effective() {
    final e = copy();
    for (final k in kBuiltinOrder) {
      if (!isOn(k) || !builtinComplete(k)) {
        e.builtins.remove(k);
        e.resetBuiltin(k);
      }
    }
    return e;
  }

  /// العدد المطلوب في وحدة (0 = مفيش قاعدة عدد).
  int requiredIn(String unit) =>
      isOn(kBHeadcount) ? (headcount[unit] ?? 0) : 0;

  /// وحدة فرد واحد؟ (من قاعدة العدد)
  bool isSingleUnit(String unit) =>
      isOn(kBHeadcount) && singleUnits.contains(unit);

  /// الوحدة دي إجازة رسمية اليوم ده؟ (قاعدة الإجازة الرسمية)
  bool unitClosedOn(String unitKey, DateTime dt) {
    for (final m in closureRules()) {
      final u = _instStr(m, 'closureUnit');
      final wd = m['closureWeekday'] is int
          ? m['closureWeekday'] as int
          : int.tryParse('${m['closureWeekday'] ?? ''}') ?? DateTime.saturday;
      if (u.isNotEmpty && dt.weekday == wd && normalizeAr(unitKey) == normalizeAr(u)) {
        return true;
      }
    }
    return false;
  }

  /// موظف وحدته (مكتوبة عنده) هي الوحدة الإجازة الرسمية؟
  bool staffUnitClosedOn(String rawUnit, DateTime dt) {
    for (final m in closureRules()) {
      final u = _instStr(m, 'closureUnit');
      final wd = m['closureWeekday'] is int
          ? m['closureWeekday'] as int
          : int.tryParse('${m['closureWeekday'] ?? ''}') ?? DateTime.saturday;
      if (u.isNotEmpty && dt.weekday == wd && normalizeAr(rawUnit).contains(unitCore(u))) {
        return true;
      }
    }
    return false;
  }

  /// كل الوحدات المكتوبة في القواعد (عشان قايمة الوحدات).
  List<String> get allRuleUnits => [
        ...units,
        ...headcount.keys,
        ajamiJokerUnit,
        ajamiJokerAltUnit,
        abisJokerBase,
        ...abisJokerCovers,
        moharamUnit,
        moharamAltUnit,
        moharamBasicCoverUnit,
        ...moharamJokerCovers,
        montazaJokerUnit,
        montazaJokerAltUnit,
        rotUnitA,
        rotUnitB,
        supHomeUnit,
        ...supExclusive,
        ...supFlex,
        supPortUnit,
        supAvoidUnit,
        supFollowUnit,
        ...singleUnits,
        closureUnit,
        closureMoveTo,
        for (final c in custom) c.unit,
        for (final c in custom) ...c.units,
        for (final c in custom) ...c.backups,
        for (final list in extraInstances.values)
          for (final m in list)
            for (final k in const [
              'rotUnitA',
              'rotUnitB',
              'moharamUnit',
              'moharamAltUnit',
              'moharamBasicCoverUnit',
              'closureUnit',
              'closureMoveTo',
            ])
              if (m[k] is String) m[k] as String,
      ].where((u) => u.trim().isNotEmpty).toList();

  Map<String, dynamic> toJson() => {
        'ajamiJoker': ajamiJoker,
        'ajamiJokerUnit': ajamiJokerUnit,
        'ajamiJokerAltUnit': ajamiJokerAltUnit,
        'ajamiChain': ajamiChain,
        'abisJoker': abisJoker,
        'abisJokerBase': abisJokerBase,
        'abisJokerCovers': abisJokerCovers,
        'moharamJoker': moharamJoker,
        'moharamJokerCovers': moharamJokerCovers,
        'montazaJoker': montazaJoker,
        'montazaJokerUnit': montazaJokerUnit,
        'montazaJokerAltUnit': montazaJokerAltUnit,
        'rotationLead': rotationLead,
        'partners': partners,
        'moharamBasic': moharamBasic,
        'saturdayAbisName': saturdayAbisName,
        'supExclusive': supExclusive,
        'supFlex': supFlex,
        'companyJokers': companyJokers,
        'builtins': builtins,
        'moharamUnit': moharamUnit,
        'moharamAltUnit': moharamAltUnit,
        'moharamBasicCoverUnit': moharamBasicCoverUnit,
        'rotUnitA': rotUnitA,
        'rotUnitB': rotUnitB,
        'supHomeUnit': supHomeUnit,
        'supPortUnit': supPortUnit,
        'supAvoidJoker': supAvoidJoker,
        'supAvoidUnit': supAvoidUnit,
        'supFollowJoker': supFollowJoker,
        'supFollowUnit': supFollowUnit,
        'headcount': headcount,
        'singleUnits': singleUnits,
        'closureUnit': closureUnit,
        'closureWeekday': closureWeekday,
        'closureMoveTo': closureMoveTo,
        'units': units,
        'unitSheetNames': unitSheetNames,
        'gov': gov,
        'custom': custom.map((e) => e.toJson()).toList(),
        'extraInstances': extraInstances,
        'aliases': aliases,
        'yearBalances': yearBalances,
        'settings': settings.toJson(),
        'mp': mp.toJson(),
      };

  factory TeamRules.fromJson(Map<String, dynamic>? j) {
    final d = TeamRules();
    if (j == null) return d;
    final m = legacyRulesRemap(j);
    dynamic g(String k) => m[k];
    String s(String k) {
      final v = g(k);
      return (v is String && v.trim().isNotEmpty) ? v.trim() : '';
    }

    List<String> l(String k) {
      final v = g(k);
      if (v is List) {
        return v.map((e) => '$e'.trim()).where((e) => e.isNotEmpty).toList();
      }
      return <String>[];
    }

    final customRaw = m['custom'];
    // v13: النسخ الإضافية من القواعد الأساسية
    final extraRaw = m['extraInstances'];
    final extraParsed = <String, List<Map<String, dynamic>>>{};
    if (extraRaw is Map) {
      extraRaw.forEach((k, v) {
        if (v is List) {
          extraParsed['$k'] = v
              .whereType<Map>()
              .map((e) => e.map((a, b) => MapEntry('$a', b)))
              .toList();
        }
      });
    }
    final aliasRaw = m['aliases'];
    final hcRaw = m['headcount'];
    final Map<String, int> hc = hcRaw is Map
        ? hcRaw.map((k, v) =>
            MapEntry('$k', v is int ? v : int.tryParse('$v') ?? 0))
        : <String, int>{};
    final snRaw = m['unitSheetNames'];
    final wd = m['closureWeekday'];
    final t = TeamRules(
      ajamiJoker: s('ajamiJoker'),
      ajamiJokerUnit: s('ajamiJokerUnit'),
      ajamiJokerAltUnit: s('ajamiJokerAltUnit'),
      ajamiChain: l('ajamiChain'),
      abisJoker: s('abisJoker'),
      abisJokerBase: s('abisJokerBase'),
      abisJokerCovers: l('abisJokerCovers'),
      moharamJoker: s('moharamJoker'),
      moharamJokerCovers: l('moharamJokerCovers'),
      moharamUnit: s('moharamUnit'),
      moharamAltUnit: s('moharamAltUnit'),
      moharamBasicCoverUnit: s('moharamBasicCoverUnit'),
      montazaJoker: s('montazaJoker'),
      montazaJokerUnit: s('montazaJokerUnit'),
      montazaJokerAltUnit: s('montazaJokerAltUnit'),
      rotationLead: s('rotationLead'),
      partners: l('partners'),
      rotUnitA: s('rotUnitA'),
      rotUnitB: s('rotUnitB'),
      moharamBasic: s('moharamBasic'),
      saturdayAbisName: s('saturdayAbisName'),
      supHomeUnit: s('supHomeUnit'),
      supExclusive: l('supExclusive'),
      supFlex: l('supFlex'),
      supPortUnit: s('supPortUnit'),
      companyJokers: l('companyJokers'),
      supAvoidJoker: s('supAvoidJoker'),
      supAvoidUnit: s('supAvoidUnit'),
      supFollowJoker: s('supFollowJoker'),
      supFollowUnit: s('supFollowUnit'),
      headcount: hc,
      singleUnits: l('singleUnits'),
      closureUnit: s('closureUnit'),
      closureWeekday: wd is int ? wd : int.tryParse('${wd ?? ''}') ?? DateTime.saturday,
      closureMoveTo: s('closureMoveTo'),
      units: l('units'),
      gov: s('gov'),
      unitSheetNames: snRaw is Map
          ? snRaw.map((k, v) => MapEntry('$k', '$v'))
          : <String, String>{},
      custom: customRaw is List
          ? customRaw
              .whereType<Map>()
              .map((e) => CustomRule.fromJson(Map<String, dynamic>.from(e)))
              .toList()
          : <CustomRule>[],
      aliases: aliasRaw is Map
          ? aliasRaw.map((k, v) => MapEntry('$k', '$v'))
          : <String, String>{},
      yearBalances: parseYearBalances(m['yearBalances']),
      extraInstances: extraParsed,
      settings: AppSettings.fromJson(m['settings']),
      mp: ManPowerData.fromJson(m['mp']),
    );
    final b = m['builtins'];
    if (b is List) {
      t.builtins = b
          .map((e) => '$e')
          .where((e) => kBuiltinOrder.contains(e))
          .toSet()
          .toList();
    } else {
      // قواعد من نسخة قبل v6 (مفيهاش «builtins»): القواعد اللي فيها اسم موجودة،
      // واللي اتمسحت (الاسم فاضي) متمسوحة. خط سير المشرف كان ثابت فبيفضل موجود.
      // الوحدات اللي كانت مكتوبة في الكود بتتكمّل من بيانات التيم ([completeLegacyUnits]).
      t.legacy = true;
      final on = <String>[];
      if (t.companyJokers.isNotEmpty) on.add(kBCompany);
      if (t.ajamiJoker.isNotEmpty || t.ajamiChain.isNotEmpty) on.add(kBAjami);
      if (t.abisJoker.isNotEmpty) on.add(kBAbis);
      if (t.moharamJoker.isNotEmpty || t.moharamBasic.isNotEmpty) {
        on.add(kBMoharam);
      }
      if (t.montazaJoker.isNotEmpty) on.add(kBMontaza);
      if (t.rotationLead.isNotEmpty || t.partners.isNotEmpty) {
        on.add(kBRotation);
      }
      on.add(kBSupRoute);
      if (t.moharamJoker.isNotEmpty) {
        on.add(kBSupAvoid);
        t.supAvoidJoker = t.moharamJoker;
      }
      if (t.abisJoker.isNotEmpty) {
        on.add(kBSupFollow);
        t.supFollowJoker = t.abisJoker;
      }
      if (t.saturdayAbisName.isNotEmpty) on.add(kBSaturday);
      t.builtins = on;
      // القيم اللي اتمسحت بتتمسح بالكامل
      for (final k in kBuiltinOrder) {
        if (!on.contains(k)) t.resetBuiltin(k);
      }
    }
    // v9: النسخ القديمة قوي (قبل v6) بتتحول بعد ما وحداتها تتكمّل ([completeLegacyUnits])
    if (!t.legacy) t.migrateJokerCards();
    return t;
  }

  /// v9: قواعد الجواكر القديمة ← كارت واحد لكل جوكر «الجوكر ووحداته».
  ///   الجوكر المثبت (+ البدلاء)  ← وحدته + مكانه التاني، والبدلاء بياخدوا وحدته «احتياطي لو جوكرها مش موجود» بنفس الترتيب
  ///   جوكر الوحدة (+ التغطيات)    ← وحدته، والتغطيات «احتياطي لو ناقصها حد»
  ///   الجوكر المثبت التاني       ← وحدته + مكانه التاني
  ///   v8: كل أسبوع / يوم ثابت      ← وحداته (بأيامها)،  وقت النقص بس ← احتياطي «لو ناقصها حد»
  /// اللي مش كامل بيبقى كارت لوحده مقفول (زي ما كان مش شغال). اللي ملوش مقابل بيفضل زي ما هو
  /// (الجوكر المربوط بأساسي، التناوب، ترتيب شيت الشركة، الربط، المجموعة، المنع).
  /// بترجع true لو حصل تحويل.
  bool migrateJokerCards() {
    var changed = false;
    var seq = 0;
    String newId() => 'card_${DateTime.now().microsecondsSinceEpoch}_${seq++}';
    CustomRule cardFor(String person) {
      for (final c in custom) {
        if (c.type == kRuleJokerCard && c.enabled && sameShort(c.person, person)) return c;
      }
      // الكروت الجاية من القواعد القديمة: «أي جوكر فاضي» مقفول (زي ما كانت) — إلا الجوكر المثبت
      final c = CustomRule(
          id: newId(), type: kRuleJokerCard, person: person.trim(), anyFallback: false);
      custom.add(c);
      return c;
    }

    void addMain(CustomRule c, String u, [int day = 0]) {
      if (u.trim().isEmpty) return;
      c.normalizeCard();
      if (c.units.any((x) => normalizeAr(x) == normalizeAr(u)) && day == 0) return;
      c.units.add(u.trim());
      c.days.add(day);
    }

    void addBackup(CustomRule c, String u, String when, [int rank = kRankDefault]) {
      if (u.trim().isEmpty) return;
      c.normalizeCard();
      final i = c.backups.indexWhere((x) => normalizeAr(x) == normalizeAr(u));
      if (i >= 0) {
        if (c.backupWhen[i] != when) c.backupWhen[i] = kWhenBoth;
        if (rank < c.backupRank[i]) c.backupRank[i] = rank;
        return;
      }
      c.backups.add(u.trim());
      c.backupWhen.add(when);
      c.backupRank.add(rank);
    }

    CustomRule loose(String person) {
      final c = CustomRule(
          id: newId(),
          type: kRuleJokerCard,
          person: person.trim(),
          enabled: false,
          anyFallback: false);
      custom.add(c);
      return c;
    }

    // الجوكر المثبت + البدلاء
    if (builtins.contains(kBAjami)) {
      final ok = builtinComplete(kBAjami);
      if (ajamiJoker.trim().isNotEmpty) {
        final c = ok ? cardFor(ajamiJoker) : loose(ajamiJoker);
        addMain(c, ajamiJokerUnit);
        if (c.units.length == 1) c.unit = ajamiJokerAltUnit;
        c.anyFallback = true;
      }
      for (var i = 0; i < ajamiChain.length; i++) {
        if (ajamiJokerUnit.trim().isEmpty) break;
        final m = ajamiChain[i];
        if (m.trim().isEmpty || sameShort(m, ajamiJoker)) continue;
        addBackup(ok ? cardFor(m) : loose(m), ajamiJokerUnit, kWhenAway, i + 1);
      }
      builtins.remove(kBAjami);
      resetBuiltin(kBAjami);
      changed = true;
    }
    // جوكر الوحدة + وحدات التغطية وقت الإجازة
    if (builtins.contains(kBAbis)) {
      final ok = builtinComplete(kBAbis);
      if (abisJoker.trim().isNotEmpty) {
        final c = ok ? cardFor(abisJoker) : loose(abisJoker);
        addMain(c, abisJokerBase);
        for (final u in abisJokerCovers) {
          addBackup(c, u, kWhenShort);
        }
      }
      builtins.remove(kBAbis);
      resetBuiltin(kBAbis);
      changed = true;
    }
    // الجوكر المثبت التاني
    if (builtins.contains(kBMontaza)) {
      final ok = builtinComplete(kBMontaza);
      if (montazaJoker.trim().isNotEmpty) {
        final c = ok ? cardFor(montazaJoker) : loose(montazaJoker);
        addMain(c, montazaJokerUnit);
        if (c.units.length == 1) c.unit = montazaJokerAltUnit;
      }
      builtins.remove(kBMontaza);
      resetBuiltin(kBMontaza);
      changed = true;
    }
    // v8: جوكر ووحداته (كل أسبوع / وقت النقص / يوم ثابت)
    final old = custom
        .where((c) => c.type == kRuleWeekly || c.type == kRuleCover || c.type == kRuleFixedDay)
        .toList();
    final weeklyIds = <String>{};
    for (final o in old) {
      final live = o.enabled && o.isComplete;
      final c = live ? cardFor(o.person) : loose(o.person);
      switch (o.type) {
        case kRuleWeekly:
          for (var i = 0; i < o.units.length; i++) {
            addMain(c, o.units[i], o.dayOf(i));
          }
          weeklyIds.add(c.id);
          c.coverMains = true;
        case kRuleFixedDay:
          addMain(c, o.unit, o.weekday);
          if (!weeklyIds.contains(c.id)) c.coverMains = false;
        case kRuleCover:
          addBackup(c, o.unit, kWhenShort);
      }
      custom.remove(o);
      changed = true;
    }
    for (final c in custom) {
      if (c.type == kRuleJokerCard) c.normalizeCard();
    }
    return changed;
  }

  /// قواعد نسخة قديمة (قبل v6): الوحدات اللي كانت ثابتة في الكود بنجيبها من بيانات المستخدم نفسه
  /// (وحدة الموظف المربوط، وحدة التناوب المكتوبة عند الجواكر، والوحدات المكتوبة في القواعد).
  /// اللي ملوش مصدر في البيانات بيفضل ناقص ويظهر في القواعد «ناقصة — كمّلها».
  void completeLegacyUnits(List<Employee> emps) {
    if (!legacy) return;
    legacy = false;
    ensureUnits(this, emps);
    String unitOfPerson(String name) {
      if (name.trim().isEmpty) return '';
      for (final e in emps) {
        if (samePerson(e.name, name)) return e.unit.trim();
      }
      return '';
    }

    // التناوب: «تناوب X/Y» مكتوبة عند جواكر التناوب
    if (isOn(kBRotation) && (rotUnitA.isEmpty || rotUnitB.isEmpty)) {
      for (final n in [rotationLead, ...partners]) {
        final u = unitOfPerson(n);
        final mm = RegExp(r'تناوب\s*(.+?)\s*/\s*(.+)$').firstMatch(u);
        if (mm != null) {
          rotUnitA = mm.group(1)!.trim();
          rotUnitB = mm.group(2)!.trim();
          break;
        }
      }
    }
    final abisU = abisJokerBase;
    if (isOn(kBMoharam)) {
      if (moharamUnit.isEmpty) {
        final k = matchUnitKeyGlobal(unitOfPerson(moharamBasic));
        moharamUnit = k ?? unitOfPerson(moharamBasic);
      }
      if (moharamAltUnit.isEmpty) moharamAltUnit = montazaJokerUnit;
      if (moharamBasicCoverUnit.isEmpty) moharamBasicCoverUnit = abisU;
    }
    if (isOn(kBSupRoute)) {
      if (supHomeUnit.isEmpty) supHomeUnit = abisU;
      if (supPortUnit.isEmpty) supPortUnit = montazaJokerAltUnit;
    }
    if (isOn(kBSupAvoid) && supAvoidUnit.isEmpty) supAvoidUnit = moharamUnit;
    if (isOn(kBSupFollow) && supFollowUnit.isEmpty) supFollowUnit = abisU;
    if (isOn(kBSaturday) && !isOn(kBClosure)) {
      // السبت: وحدة الموظف ده إجازة رسمية وهو بيبقى في وحدة المشرف
      final u = unitOfPerson(saturdayAbisName);
      if (u.isNotEmpty && abisU.isNotEmpty) {
        builtins.add(kBClosure);
        closureUnit = matchUnitKeyGlobal(u) ?? u;
        closureWeekday = DateTime.saturday;
        closureMoveTo = abisU;
      }
    }
    migrateJokerCards();
  }

  /// توحيد أسماء نفس الشخص جوه القواعد (من جدول الأسماء في القواعد) ومسح التكرار.
  /// بيرجع true لو اتغير حاجة.
  bool canonicalize() {
    var changed = false;
    String c(String v) {
      final n = canonicalPersonName(v);
      if (n != v) changed = true;
      return n;
    }

    List<String> cl(List<String> l) {
      final out = <String>[];
      for (final v in l) {
        final n = c(v);
        if (out.any((x) => sameShort(x, n))) {
          changed = true;
          continue;
        }
        out.add(n);
      }
      return out;
    }

    ajamiJoker = c(ajamiJoker);
    abisJoker = c(abisJoker);
    moharamJoker = c(moharamJoker);
    montazaJoker = c(montazaJoker);
    rotationLead = c(rotationLead);
    moharamBasic = c(moharamBasic);
    saturdayAbisName = c(saturdayAbisName);
    supAvoidJoker = c(supAvoidJoker);
    supFollowJoker = c(supFollowJoker);
    ajamiChain = cl(ajamiChain);
    partners = cl(partners);
    companyJokers = cl(companyJokers);
    for (final r in custom) {
      r.person = c(r.person);
      r.person2 = c(r.person2);
      if (r.members.isNotEmpty) r.members = cl(r.members);
      if (r.others.isNotEmpty) r.others = cl(r.others);
    }
    return changed;
  }

  /// نسخة من القواعد متطابقة مع أسماء التيم الفعلية: لو اسم في القواعد مش موجود
  /// في التيم بس اسمه التاني موجود، بناخد الاسم اللي في التيم.
  /// القوايم بتاخد كل أسماء نفس الشخص الموجودة (عشان نفس نتيجة القواعد القديمة بالظبط).
  TeamRules resolvedFor(Iterable<String> teamNames) {
    final team = teamNames.toList();
    if (team.isEmpty) return this;
    String one(String v) {
      if (team.any((t) => sameShort(t, v))) return v;
      for (final t in team) {
        if (samePerson(t, v)) return shortName(t);
      }
      return v;
    }

    List<String> many(List<String> l) {
      final out = <String>[];
      void add(String x) {
        if (!out.any((o) => sameShort(o, x))) out.add(x);
      }

      for (final v in l) {
        final exact = team.any((t) => sameShort(t, v));
        if (exact) add(v);
        final others = team
            .where((t) => !sameShort(t, v) && samePerson(t, v))
            .map(shortName)
            .toList();
        if (!exact && others.isEmpty) add(v);
        others.forEach(add);
      }
      return out;
    }

    final r = copy();
    r.ajamiJoker = one(ajamiJoker);
    r.abisJoker = one(abisJoker);
    r.moharamJoker = one(moharamJoker);
    r.montazaJoker = one(montazaJoker);
    r.rotationLead = one(rotationLead);
    r.moharamBasic = one(moharamBasic);
    r.saturdayAbisName = one(saturdayAbisName);
    r.supAvoidJoker = one(supAvoidJoker);
    r.supFollowJoker = one(supFollowJoker);
    r.ajamiChain = many(ajamiChain);
    r.partners = many(partners);
    r.companyJokers = many(companyJokers);
    // v9: جوكر الكارت بنفس كتابة اسمه في التيم
    for (final c in r.custom) {
      if (c.type == kRuleJokerCard) c.person = one(c.person);
    }
    return r;
  }

  /// لما اسم حد يتغير في التيم: كل القواعد اللي عليه بتتنقل للاسم الجديد.
  void renamePerson(String from, String to) {
    String f(String v) => sameShort(v, from) ? to : v;
    ajamiJoker = f(ajamiJoker);
    abisJoker = f(abisJoker);
    moharamJoker = f(moharamJoker);
    montazaJoker = f(montazaJoker);
    rotationLead = f(rotationLead);
    moharamBasic = f(moharamBasic);
    saturdayAbisName = f(saturdayAbisName);
    supAvoidJoker = f(supAvoidJoker);
    supFollowJoker = f(supFollowJoker);
    ajamiChain = ajamiChain.map(f).toList();
    partners = partners.map(f).toList();
    companyJokers = companyJokers.map(f).toList();
    for (final c in custom) {
      c.person = f(c.person);
      c.person2 = f(c.person2);
      c.members = c.members.map(f).toList();
      c.others = c.others.map(f).toList();
    }
    // v13: النسخ الإضافية
    for (final list in extraInstances.values) {
      for (final m in list) {
        for (final k in m.keys.toList()) {
          final v = m[k];
          if (v is String) {
            m[k] = f(v);
          } else if (v is List) {
            m[k] = v.map((e) => e is String ? f(e) : e).toList();
          }
        }
      }
    }
  }

  /// تغيير اسم وحدة في كل القواعد والإعدادات. بيرجع عدد الأماكن اللي اتغيرت.
  int renameUnit(String oldName, String newName) {
    var n = 0;
    String f(String v) {
      final x = renameUnitIn(v, oldName, newName);
      if (x != v) n++;
      return x;
    }

    List<String> fl(List<String> l) => l.map(f).toList();
    ajamiJokerUnit = f(ajamiJokerUnit);
    ajamiJokerAltUnit = f(ajamiJokerAltUnit);
    abisJokerBase = f(abisJokerBase);
    abisJokerCovers = fl(abisJokerCovers);
    moharamJokerCovers = fl(moharamJokerCovers);
    moharamUnit = f(moharamUnit);
    moharamAltUnit = f(moharamAltUnit);
    moharamBasicCoverUnit = f(moharamBasicCoverUnit);
    montazaJokerUnit = f(montazaJokerUnit);
    montazaJokerAltUnit = f(montazaJokerAltUnit);
    rotUnitA = f(rotUnitA);
    rotUnitB = f(rotUnitB);
    supHomeUnit = f(supHomeUnit);
    supExclusive = fl(supExclusive);
    supFlex = fl(supFlex);
    supPortUnit = f(supPortUnit);
    supAvoidUnit = f(supAvoidUnit);
    supFollowUnit = f(supFollowUnit);
    singleUnits = fl(singleUnits);
    closureUnit = f(closureUnit);
    closureMoveTo = f(closureMoveTo);
    for (final list in extraInstances.values) {
      for (final m in list) {
        for (final k in m.keys.toList()) {
          final v = m[k];
          if (v is String) m[k] = f(v);
        }
      }
    }
    units = fl(units);
    settings.unitOrder = settings.unitOrder.map(f).toList();
    headcount = headcount.map((k, v) => MapEntry(f(k), v));
    unitSheetNames = unitSheetNames.map((k, v) => MapEntry(f(k), v));
    for (final c in custom) {
      c.unit = f(c.unit);
      c.units = fl(c.units); // v9 (كان ناقص في v8)
      c.backups = fl(c.backups);
    }
    for (final o in mp.outsiders) {
      o.unit = f(o.unit);
    }
    for (final d in mp.deleted) {
      d.unit = f(d.unit);
    }
    return n;
  }

  TeamRules copy() => TeamRules.fromJson(
      jsonDecode(jsonEncode(toJson())) as Map<String, dynamic>);
}

// ==================== v7: الإعدادات (كلها بتتحفظ مع القواعد وفي النسخة الاحتياطية) ====================
// كل إعداد قيمته الافتراضية = سلوك v6 بالظبط. نسخة قديمة مفيهاش إعدادات = الافتراضي.

/// أشكال الاسم: أول اسمين، أول تلات أسماء، الاسم كامل، الاسم الأول بس.
const Map<String, String> kNameModes = {
  'two': 'أول اسمين',
  'three': 'أول تلات أسماء',
  'full': 'الاسم كامل',
  'first': 'الاسم الأول بس',
};

/// أنواع السجلات اللي ممكن تتحسب في ManPower.
const List<String> kMpSourceTypes = [
  'اعتيادي',
  'عارضة',
  'غياب',
  'مرضي',
  'تأخير',
  'جزاء إداري',
  'تكليف',
];

/// أعمدة قالب ManPower اللي ممكن نكتب فيها أرقام (الأعمدة نفسها ثابتة زي قالب الشركة).
const Map<int, String> kMpColumns = {
  0: 'مايتحسبش',
  5: 'اجمالي الاجازات الاعتيادي',
  6: 'اجمالي الاجازات العارضه',
  7: 'اجمالي الغياب بدون اذن',
  8: 'اجازه مرضي',
  9: 'عدد ايام التاخير',
  11: 'جزاء اداري',
};

const Map<String, int> kMpDefaultTypeCols = {
  'اعتيادي': 5,
  'عارضة': 6,
  'غياب': 7,
  'مرضي': 8,
  'جزاء إداري': 11,
};

const String kDefaultMpPrefix = 'وحدة مرور';

// v8: الافتراضيات = قوالب الشركة بالظبط
const List<int> kDefaultSheetDays = [0, 1, 2, 3, 4, 5];
const String kDefaultCovWord = '(تغطية)';
const String kDefaultLeaveWord = 'إجازة';
const Map<String, int> kDefaultJokCols = {'num': 1, 'date': 2, 'gov': 3, 'first': 4};
const Map<String, int> kDefaultSupCols = {'num': 1, 'date': 2, 'name': 3, 'unit': 4, 'gov': 5};
const Map<String, int> kDefaultMpCols = {'num': 1, 'name': 2, 'unit': 3, 'gov': 4, 'reasons': 12};
const Map<String, String> kColLabels = {
  'num': 'الرقم #',
  'date': 'اليوم والتاريخ',
  'gov': 'المحافظة',
  'first': 'أول جوكر (والباقيين جنبه)',
  'name': 'الاسم',
  'unit': 'الوحدة',
  'reasons': 'سبب الجزاء الإداري',
};
const Map<String, String> kDateFmts = {
  'default': '27 نوفمبر, 2026',
  'nocomma': '27 نوفمبر 2026',
  'dayname': 'الجمعة 27 نوفمبر, 2026',
  'slash': '27/11/2026',
  'iso': '2026-11-27',
};

/// خريطة أعمدة من JSON — أي حاجة غلط = الافتراضي.
Map<String, int>? colsFrom(dynamic raw, Map<String, int> def) {
  if (raw is! Map) return null;
  final out = Map<String, int>.from(def);
  raw.forEach((k, v) {
    final c = v is int ? v : int.tryParse('$v');
    if (def.containsKey('$k') && c != null && c >= 1 && c <= 40) out['$k'] = c;
  });
  if (out.values.toSet().length != out.length) return null; // عمودين في نفس المكان
  return out;
}

/// التاريخ في الشيتات حسب الإعداد (الافتراضي = نفس شكل القالب).
String sheetDate(DateTime d, [AppSettings? st]) {
  switch ((st ?? appSettings).dateFmt) {
    case 'nocomma':
      return '${d.day} ${arabicMonths[d.month - 1]} ${d.year}';
    case 'dayname':
      return '${weekdayName(d)} ${formatArabicDate(d)}';
    case 'slash':
      return '${d.day}/${d.month}/${d.year}';
    case 'iso':
      return formatDateIso(d);
  }
  return formatArabicDate(d);
}

/// كتابة خانة الجوكر في الشيت: «إجازة» و«الوحدة (تغطية)» حسب الإعداد.
String sheetCellText(String v, [AppSettings? st]) {
  final s = st ?? appSettings;
  if (v == 'إجازة') return s.leaveWord;
  if (s.covWord == kDefaultCovWord) return v;
  const suf = ' (تغطية)';
  if (v.endsWith(suf)) {
    final base = v.substring(0, v.length - suf.length);
    return s.covWord.isEmpty ? base : '$base ${s.covWord}';
  }
  return v;
}
/// اسم ملف ManPower الافتراضي: اسم شهر التقفيل بالإنجليزي وبعده ManPower
/// (زي «December ManPower») وبيتغير كل شهر.
const String kDefaultMpFile = '{month} ManPower';

/// الافتراضي القديم — لو محفوظ عند أحمد بيترحّل للجديد، وأي نمط مخصص بيفضل زي ما هو.
const String kOldDefaultMpFile = 'ManPower_{y}_{m}';

const List<String> kEnglishMonths = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];

class AppSettings {
  // عام
  String weekOpens; // next | current
  String nameApp;
  // الشيتات
  String nameCompany;
  String nameSup;
  String nameOps;
  // الوحدات
  List<String> unitOrder;
  String mpPrefix;
  // الأرصدة
  int defAnnual;
  int defCasual;
  int lowLeft;
  bool overWarn;
  // تقفيل الشهر
  int periodStart;
  bool remOn;
  int remFrom;
  int remTo;
  String nameMp;
  String mpGovMode; // each | one
  String mpFile;
  Map<String, int> mpTypeCols;
  List<String> mpExcludeRoles;
  List<String> mpExcludeIds;
  String mpSep;
  // النسخ الاحتياطي
  int keepAuto;
  // v8: شيتات الأسبوع (كله قابل للتعديل — الافتراضي = قالب الشركة بالظبط)
  int companyJokerCount;
  List<int> sheetDays; // أيام الأسبوع من السبت (0 = السبت … 6 = الجمعة)
  String dateFmt;
  Map<String, int> jokCols;
  Map<String, int> supCols;
  Map<String, int> mpCols;
  String covWord;
  String leaveWord;
  bool manualDeduct;
  bool smartTasks;

  AppSettings({
    this.weekOpens = 'next',
    this.nameApp = 'two',
    this.nameCompany = 'two',
    this.nameSup = 'two',
    this.nameOps = 'two',
    List<String>? unitOrder,
    this.mpPrefix = kDefaultMpPrefix,
    this.defAnnual = 15,
    this.defCasual = 6,
    this.lowLeft = 2,
    this.overWarn = true,
    this.periodStart = 21,
    this.remOn = true,
    this.remFrom = 18,
    this.remTo = 25,
    this.nameMp = 'full',
    this.mpGovMode = 'each',
    this.mpFile = kDefaultMpFile,
    Map<String, int>? mpTypeCols,
    List<String>? mpExcludeRoles,
    List<String>? mpExcludeIds,
    this.mpSep = ' / ',
    this.keepAuto = 14,
    this.companyJokerCount = 4,
    List<int>? sheetDays,
    this.dateFmt = 'default',
    Map<String, int>? jokCols,
    Map<String, int>? supCols,
    Map<String, int>? mpCols,
    this.covWord = kDefaultCovWord,
    this.leaveWord = kDefaultLeaveWord,
    this.manualDeduct = true,
    this.smartTasks = true,
  })  : sheetDays = sheetDays ?? List<int>.from(kDefaultSheetDays),
        jokCols = jokCols ?? Map<String, int>.from(kDefaultJokCols),
        supCols = supCols ?? Map<String, int>.from(kDefaultSupCols),
        mpCols = mpCols ?? Map<String, int>.from(kDefaultMpCols),
        unitOrder = unitOrder ?? <String>[],
        mpTypeCols = mpTypeCols ?? Map<String, int>.from(kMpDefaultTypeCols),
        mpExcludeRoles = mpExcludeRoles ?? <String>[],
        mpExcludeIds = mpExcludeIds ?? <String>[];

  /// يوم بداية فترة التقفيل (من ٢ لـ ٢٨ عشان كل الشهور فيها اليوم ده).
  int get startDay => periodStart.clamp(2, 28);

  int colFor(String type) => mpTypeCols[type] ?? 0;

  Map<String, dynamic> toJson() => {
        'weekOpens': weekOpens,
        'nameApp': nameApp,
        'nameCompany': nameCompany,
        'nameSup': nameSup,
        'nameOps': nameOps,
        'unitOrder': unitOrder,
        'mpPrefix': mpPrefix,
        'defAnnual': defAnnual,
        'defCasual': defCasual,
        'lowLeft': lowLeft,
        'overWarn': overWarn,
        'periodStart': periodStart,
        'remOn': remOn,
        'remFrom': remFrom,
        'remTo': remTo,
        'nameMp': nameMp,
        'mpGovMode': mpGovMode,
        'mpFile': mpFile,
        'mpTypeCols': mpTypeCols,
        'mpExcludeRoles': mpExcludeRoles,
        'mpExcludeIds': mpExcludeIds,
        'mpSep': mpSep,
        'keepAuto': keepAuto,
        'companyJokerCount': companyJokerCount,
        'sheetDays': sheetDays,
        'dateFmt': dateFmt,
        'jokCols': jokCols,
        'supCols': supCols,
        'mpCols': mpCols,
        'covWord': covWord,
        'leaveWord': leaveWord,
        'manualDeduct': manualDeduct,
        'smartTasks': smartTasks,
      };

  /// أيام الشيت بالترتيب (من غير تكرار).
  List<int> get daysInSheet {
    final l = sheetDays.where((d) => d >= 0 && d <= 6).toSet().toList()..sort();
    return l.isEmpty ? List<int>.from(kDefaultSheetDays) : l;
  }

  bool get sheetDaysDefault =>
      daysInSheet.length == 6 && List.generate(6, (i) => i).every(daysInSheet.contains);

  factory AppSettings.fromJson(dynamic raw) {
    final d = AppSettings();
    if (raw is! Map) return d;
    String s(String k, String def, [Iterable<String>? allowed]) {
      final v = raw[k];
      if (v is! String) return def;
      if (allowed != null && !allowed.contains(v)) return def;
      return v;
    }

    int n(String k, int def, int lo, int hi) {
      final v = raw[k];
      final x = v is int ? v : int.tryParse('${v ?? ''}');
      return (x == null || x < lo || x > hi) ? def : x;
    }

    bool b(String k, bool def) => raw[k] is bool ? raw[k] as bool : def;
    List<String> l(String k) => raw[k] is List
        ? (raw[k] as List).map((e) => '$e'.trim()).where((e) => e.isNotEmpty).toList()
        : <String>[];
    final mpFileRaw = s('mpFile', kDefaultMpFile).trim();
    final tc = raw['mpTypeCols'];
    Map<String, int>? cols;
    if (tc is Map) {
      cols = {};
      tc.forEach((k, v) {
        final c = v is int ? v : int.tryParse('$v');
        if (c != null && kMpColumns.containsKey(c) && kMpSourceTypes.contains('$k')) {
          cols!['$k'] = c;
        }
      });
    }
    return AppSettings(
      weekOpens: s('weekOpens', 'next', ['next', 'current']),
      nameApp: s('nameApp', 'two', kNameModes.keys),
      nameCompany: s('nameCompany', 'two', kNameModes.keys),
      nameSup: s('nameSup', 'two', kNameModes.keys),
      nameOps: s('nameOps', 'two', kNameModes.keys),
      unitOrder: l('unitOrder'),
      mpPrefix: raw['mpPrefix'] is String ? (raw['mpPrefix'] as String).trim() : kDefaultMpPrefix,
      defAnnual: n('defAnnual', 15, 0, 365),
      defCasual: n('defCasual', 6, 0, 365),
      lowLeft: n('lowLeft', 2, 0, 60),
      overWarn: b('overWarn', true),
      periodStart: n('periodStart', 21, 2, 28),
      remOn: b('remOn', true),
      remFrom: n('remFrom', 18, 1, 31),
      remTo: n('remTo', 25, 1, 31),
      nameMp: s('nameMp', 'full', kNameModes.keys),
      mpGovMode: s('mpGovMode', 'each', ['each', 'one']),
      // ترحيل الافتراضي القديم بس؛ النمط المخصص اللي أحمد كاتبه بيفضل زي ما هو.
      mpFile: (mpFileRaw.isEmpty || mpFileRaw == kOldDefaultMpFile)
          ? kDefaultMpFile
          : mpFileRaw,
      mpTypeCols: cols,
      mpExcludeRoles: l('mpExcludeRoles'),
      mpExcludeIds: l('mpExcludeIds'),
      mpSep: raw['mpSep'] is String && (raw['mpSep'] as String).isNotEmpty
          ? raw['mpSep'] as String
          : ' / ',
      keepAuto: n('keepAuto', 14, 3, 90),
      companyJokerCount: n('companyJokerCount', 4, 1, 12),
      sheetDays: raw['sheetDays'] is List
          ? (raw['sheetDays'] as List)
              .map((e) => e is int ? e : int.tryParse('$e') ?? -1)
              .where((e) => e >= 0 && e <= 6)
              .toList()
          : null,
      dateFmt: s('dateFmt', 'default', kDateFmts.keys),
      jokCols: colsFrom(raw['jokCols'], kDefaultJokCols),
      supCols: colsFrom(raw['supCols'], kDefaultSupCols),
      mpCols: colsFrom(raw['mpCols'], kDefaultMpCols),
      covWord: raw['covWord'] is String ? (raw['covWord'] as String).trim() : kDefaultCovWord,
      leaveWord: raw['leaveWord'] is String && (raw['leaveWord'] as String).trim().isNotEmpty
          ? (raw['leaveWord'] as String).trim()
          : kDefaultLeaveWord,
      manualDeduct: b('manualDeduct', true),
      smartTasks: b('smartTasks', true),
    );
  }
}

/// الإعدادات الحالية (جوه القواعد).
AppSettings get appSettings => currentRules.settings;

// ---------- الفترة (من يوم البداية لليوم اللي قبله في الشهر اللي بعده) ----------

/// الفترة اللي اليوم ده فيها. الافتراضي: من ٢١ لـ ٢٠.
(DateTime, DateTime) periodContaining(DateTime d, [int? startDay]) {
  final s = (startDay ?? appSettings.startDay).clamp(2, 28);
  if (d.day >= s) {
    return (DateTime(d.year, d.month, s), DateTime(d.year, d.month + 1, s - 1));
  }
  return (DateTime(d.year, d.month - 1, s), DateTime(d.year, d.month, s - 1));
}

// ---------- شكل الاسم ----------

/// الموظفين المعروفين (عشان نجيب الاسم الكامل من الاسم المختصر). بيتحدث مع [ensureUnits].
List<Employee> _knownEmployees = const <Employee>[];

String formatPersonName(String full, String mode) {
  final parts =
      full.trim().split(RegExp(r'\s+')).where((e) => e.isNotEmpty).toList();
  switch (mode) {
    case 'full':
      return parts.join(' ');
    case 'first':
      return parts.isEmpty ? '' : parts.first;
    case 'three':
      return parts.take(3).join(' ');
    default:
      return shortName(full);
  }
}

/// الاسم الكامل للشخص (من التيم) لو موجود، وإلا الاسم زي ما هو.
String personFullName(String name) {
  for (final e in _knownEmployees) {
    if (samePerson(e.name, name)) return e.name;
  }
  return name;
}

/// الاسم زي ما بيظهر في مكان معيّن. الافتراضي «أول اسمين» = نفس v6 بالظبط.
String displayPersonName(String name, String mode) =>
    mode == 'two' ? shortName(name) : formatPersonName(personFullName(name), mode);

/// الاسم في شاشات التطبيق.
String appName(String name) => displayPersonName(name, appSettings.nameApp);

// ---------- الوحدات: الترتيب وتغيير الاسم ----------

/// كل الوحدات: قايمة الوحدات + وحدات القواعد + وحدات التيم.
List<String> allUnitOptions(TeamRules r, Iterable<Employee> emps) {
  final out = <String>[];
  void add(String u) {
    final t = u.trim();
    if (t.isNotEmpty && !out.any((x) => normalizeAr(x) == normalizeAr(t))) {
      out.add(t);
    }
  }

  r.units.forEach(add);
  r.allRuleUnits.forEach(add);
  unitKeysFor(r, emps).forEach(add);
  // v8: «جوكر …» وظيفة مش وحدة — متطلعش في قوايم الوحدات
  out.removeWhere((u) => normalizeAr(u).contains('جوكر'));
  return out;
}

/// ترتيب الوحدات زي ما المستخدم رتبها (العرض بس — المحركات والشيتات مش بتتأثر).
List<String> orderedUnits(List<String> list, [TeamRules? rules]) {
  final order = (rules ?? currentRules).settings.unitOrder;
  if (order.isEmpty) return List<String>.from(list);
  int idx(String u) {
    final n = normalizeAr(u);
    final i = order.indexWhere((x) => normalizeAr(x) == n);
    return i < 0 ? 1 << 20 : i;
  }

  final indexed = list.asMap().entries.toList()
    ..sort((a, b) {
      final c = idx(a.value).compareTo(idx(b.value));
      return c != 0 ? c : a.key.compareTo(b.key);
    });
  return indexed.map((e) => e.value).toList();
}

/// الوحدات في شاشات التطبيق (بالترتيب اللي المستخدم اختاره).
/// v16: نفس ترتيب شاشة «الوحدات والمحافظة» بالظبط (حتى لو لسه ماسحبتش ترتيب).
List<String> get uiUnitNames {
  final ref = orderedUnits(allUnitOptions(currentRules, _knownEmployees));
  int idx(String u) {
    final n = normalizeAr(u);
    final i = ref.indexWhere((x) => normalizeAr(x) == n);
    return i < 0 ? 1 << 20 : i;
  }

  final indexed = baseUnitNames.asMap().entries.toList()
    ..sort((a, b) {
      final c = idx(a.value).compareTo(idx(b.value));
      return c != 0 ? c : a.key.compareTo(b.key);
    });
  return indexed.map((e) => e.value).toList();
}

/// تغيير اسم وحدة جوه نص: الاسم نفسه، «الاسم (تغطية)»، «وحدة مرور الاسم»، «تناوب أ/ب».
/// أي نص تاني بيفضل زي ما هو. بيرجع نفس النص لو مفيش تغيير.
String renameUnitIn(String s, String oldName, String newName) {
  final t = s.trim();
  final o = oldName.trim();
  if (t.isEmpty || o.isEmpty) return s;
  final nt = normalizeAr(t), no = normalizeAr(o);
  if (nt == no) return newName.trim();
  if (nt.startsWith('$no (')) return '${newName.trim()}${t.substring(o.length)}';
  final rot = RegExp(r'^(تناوب\s*)(.+?)(\s*/\s*)(.+)$').firstMatch(t);
  if (rot != null) {
    final a = renameUnitIn(rot.group(2)!, o, newName);
    final b = renameUnitIn(rot.group(4)!, o, newName);
    if (a != rot.group(2) || b != rot.group(4)) {
      return '${rot.group(1)}$a${rot.group(3)}$b';
    }
    return s;
  }
  for (final pre in ['وحدة مرور ', 'وحده مرور ', 'مجمع ', 'منفذ ', 'وحدة ق.م ']) {
    if (t.startsWith(pre) && normalizeAr(t.substring(pre.length)) == no) {
      return '$pre${newName.trim()}';
    }
  }
  return s;
}

// ==================== v7: ManPower — إضافات، ناس من برّه التيم، ترتيب الشيت ====================

/// حد من برّه التيم بيظهر في ManPower بس (مش في التوزيع ولا اليومية ولا الأرصدة).
class MpPerson {
  String id;
  String name;
  String unit;
  String gov;
  String fromIso; // أول فترة بيظهر فيها (بداية الفترة)
  String untilIso; // أول فترة مايظهرش فيها ('' = لسه موجود)

  MpPerson({
    required this.id,
    required this.name,
    this.unit = '',
    this.gov = '',
    this.fromIso = '',
    this.untilIso = '',
  });

  bool activeIn(String periodFromIso) =>
      (fromIso.isEmpty || fromIso.compareTo(periodFromIso) <= 0) &&
      (untilIso.isEmpty || periodFromIso.compareTo(untilIso) < 0);

  Map<String, dynamic> toJson() => {
        'id': id,
        'name': name,
        'unit': unit,
        'gov': gov,
        'from': fromIso,
        'until': untilIso,
      };

  factory MpPerson.fromJson(Map j) => MpPerson(
        id: '${j['id'] ?? ''}',
        name: '${j['name'] ?? ''}',
        unit: '${j['unit'] ?? ''}',
        gov: '${j['gov'] ?? ''}',
        fromIso: '${j['from'] ?? ''}',
        untilIso: '${j['until'] ?? ''}',
      );
}

/// موظف اتمسح من التيم: بيفضل في ManPower لحد آخر يوم في الفترة اللي اتمسح فيها.
class MpDeleted {
  String id;
  String name;
  String unit;
  String gov;
  String role;
  String deletedOn; // yyyy-MM-dd

  MpDeleted({
    required this.id,
    required this.name,
    this.unit = '',
    this.gov = '',
    this.role = '',
    required this.deletedOn,
  });

  Map<String, dynamic> toJson() => {
        'id': id,
        'name': name,
        'unit': unit,
        'gov': gov,
        'role': role,
        'deletedOn': deletedOn,
      };

  factory MpDeleted.fromJson(Map j) => MpDeleted(
        id: '${j['id'] ?? ''}',
        name: '${j['name'] ?? ''}',
        unit: '${j['unit'] ?? ''}',
        gov: '${j['gov'] ?? ''}',
        role: '${j['role'] ?? ''}',
        deletedOn: '${j['deletedOn'] ?? ''}',
      );
}

/// أرقام يدوية لشخص في فترة: عدد كل نوع + أسباب الجزاء.
/// للموظفين: بتتزود على سجلاته وبتتخصم من رصيده. للي من برّه: هي أرقامه في الشيت.
class MpExtra {
  Map<String, int> byType;
  String reasons;
  String toIso; // آخر يوم في الفترة (السنة بتاعة الخصم من الرصيد)

  MpExtra({Map<String, int>? byType, this.reasons = '', this.toIso = ''})
      : byType = byType ?? <String, int>{};

  int of(String type) => byType[type] ?? 0;
  bool get isEmpty =>
      byType.values.every((v) => v == 0) && reasons.trim().isEmpty;

  Map<String, dynamic> toJson() => {
        'byType': byType,
        'reasons': reasons,
        'to': toIso,
      };

  factory MpExtra.fromJson(Map j) {
    final m = <String, int>{};
    final raw = j['byType'];
    if (raw is Map) {
      raw.forEach((k, v) {
        final n = v is int ? v : int.tryParse('$v');
        if (n != null && n > 0) m['$k'] = n;
      });
    }
    return MpExtra(byType: m, reasons: '${j['reasons'] ?? ''}', toIso: '${j['to'] ?? ''}');
  }
}

class ManPowerData {
  List<MpPerson> outsiders;
  /// بداية الفترة ← رقم الشخص ← الأرقام اليدوية
  Map<String, Map<String, MpExtra>> extras;
  /// ترتيب شيت ManPower (أرقام الموظفين + اللي من برّه) — منفصل عن ترتيب التيم.
  List<String> order;
  List<MpDeleted> deleted;

  ManPowerData({
    List<MpPerson>? outsiders,
    Map<String, Map<String, MpExtra>>? extras,
    List<String>? order,
    List<MpDeleted>? deleted,
  })  : outsiders = outsiders ?? <MpPerson>[],
        extras = extras ?? <String, Map<String, MpExtra>>{},
        order = order ?? <String>[],
        deleted = deleted ?? <MpDeleted>[];

  bool get isEmpty =>
      outsiders.isEmpty && extras.isEmpty && order.isEmpty && deleted.isEmpty;

  MpExtra? extraFor(String periodFromIso, String id) => extras[periodFromIso]?[id];

  void setExtra(String periodFromIso, String id, MpExtra? e) {
    final m = extras.putIfAbsent(periodFromIso, () => <String, MpExtra>{});
    if (e == null || e.isEmpty) {
      m.remove(id);
    } else {
      m[id] = e;
    }
    if (m.isEmpty) extras.remove(periodFromIso);
  }

  /// الترتيب: أول مرة بياخد ترتيب التيم، وبعد كده أي حد جديد بيتحط في الآخر.
  /// اللي مالوش وجود خالص بيتشال. بيرجع true لو اتغير حاجة.
  bool syncOrder(List<Employee> emps) {
    final before = order.join('|');
    final known = <String>{
      ...emps.map((e) => e.id),
      ...deleted.map((e) => e.id),
      ...outsiders.map((e) => e.id),
    };
    if (order.isEmpty && emps.isEmpty && outsiders.isEmpty) return false;
    final seen = <String>{};
    order = order.where((id) => known.contains(id) && seen.add(id)).toList();
    for (final e in emps) {
      if (seen.add(e.id)) order.add(e.id);
    }
    for (final o in outsiders) {
      if (seen.add(o.id)) order.add(o.id);
    }
    return order.join('|') != before;
  }

  /// الموظفين اللي اتمسحوا من أكتر من ١٣ شهر مالهمش لازمة.
  void pruneDeleted(DateTime now) {
    final cut = formatDateIso(DateTime(now.year - 1, now.month - 1, now.day));
    deleted.removeWhere((d) => d.deletedOn.compareTo(cut) < 0);
  }

  Map<String, dynamic> toJson() => {
        'outsiders': outsiders.map((e) => e.toJson()).toList(),
        'extras': extras.map((p, m) =>
            MapEntry(p, m.map((id, e) => MapEntry(id, e.toJson())))),
        'order': order,
        'deleted': deleted.map((e) => e.toJson()).toList(),
      };

  factory ManPowerData.fromJson(dynamic raw) {
    if (raw is! Map) return ManPowerData();
    final ex = <String, Map<String, MpExtra>>{};
    final e = raw['extras'];
    if (e is Map) {
      e.forEach((p, m) {
        if (m is! Map) return;
        final inner = <String, MpExtra>{};
        m.forEach((id, v) {
          if (v is Map) {
            final x = MpExtra.fromJson(v);
            if (!x.isEmpty) inner['$id'] = x;
          }
        });
        if (inner.isNotEmpty) ex['$p'] = inner;
      });
    }
    return ManPowerData(
      outsiders: raw['outsiders'] is List
          ? (raw['outsiders'] as List)
              .whereType<Map>()
              .map(MpPerson.fromJson)
              .where((p) => p.id.isNotEmpty && p.name.trim().isNotEmpty)
              .toList()
          : null,
      extras: ex,
      order: raw['order'] is List
          ? (raw['order'] as List).map((e) => '$e').where((e) => e.isNotEmpty).toList()
          : null,
      deleted: raw['deleted'] is List
          ? (raw['deleted'] as List)
              .whereType<Map>()
              .map(MpDeleted.fromJson)
              .where((d) => d.id.isNotEmpty)
              .toList()
          : null,
    );
  }
}

/// الإجازات اليدوية لموظف في سنة (بتتخصم من رصيده).
int manualLeaveInYear(String empId, String type, int year, [TeamRules? rules]) {
  final r = rules ?? currentRules;
  if (!r.settings.manualDeduct) return 0; // v8: ممكن تقفلها من الإعدادات
  var n = 0;
  r.mp.extras.forEach((p, m) {
    final e = m[empId];
    if (e == null) return;
    final to = DateTime.tryParse(e.toIso) ?? DateTime.tryParse(p);
    if (to == null || leaveYearOf(to) != year) return;
    n += e.of(type);
  });
  return n;
}

/// صف في شيت ManPower.
class ManPowerRow {
  final String id;
  final String name;
  final String unit;
  final String gov;
  final String kind; // team | deleted | outside
  final MpExtra? extra;
  /// v19: دور الموظف (مشرف/جوكر ← بيتكتبوا كده في عمود الوحدة في ManPower)
  final String role;
  ManPowerRow({
    required this.id,
    required this.name,
    required this.unit,
    required this.gov,
    this.kind = 'team',
    this.extra,
    this.role = '',
  });
}

/// صفوف ManPower لفترة: التيم + اللي اتمسحوا في الفترة دي (أو بعدها) + اللي من برّه،
/// بالترتيب المحفوظ، من غير المستبعدين بقواعد ManPower.
List<ManPowerRow> manPowerRowsFor({
  required List<Employee> employees,
  required DateTime from,
  required DateTime to,
  TeamRules? rules,
  bool includeExcluded = false,
}) {
  final r = rules ?? currentRules;
  final s = r.settings;
  final p = formatDateIso(from);
  final oneGov = s.mpGovMode == 'one' ? teamGov(employees) : '';
  bool excluded(String id, String role) =>
      !includeExcluded &&
      (s.mpExcludeIds.contains(id) || (role.isNotEmpty && s.mpExcludeRoles.contains(role)));
  final rows = <ManPowerRow>[];
  final ids = <String>{};
  for (final e in employees) {
    if (excluded(e.id, e.role) || !ids.add(e.id)) continue;
    rows.add(ManPowerRow(
        id: e.id,
        name: e.name,
        unit: e.unit,
        gov: oneGov.isNotEmpty ? oneGov : e.gov,
        role: e.role,
        extra: r.mp.extraFor(p, e.id)));
  }
  for (final d in r.mp.deleted) {
    if (d.deletedOn.compareTo(p) < 0) continue; // اتمسح قبل الفترة دي
    if (excluded(d.id, d.role) || !ids.add(d.id)) continue;
    rows.add(ManPowerRow(
        id: d.id,
        name: d.name,
        unit: d.unit,
        gov: oneGov.isNotEmpty ? oneGov : d.gov,
        kind: 'deleted',
        role: d.role,
        extra: r.mp.extraFor(p, d.id)));
  }
  for (final o in r.mp.outsiders) {
    if (!o.activeIn(p) || excluded(o.id, '') || !ids.add(o.id)) continue;
    rows.add(ManPowerRow(
        id: o.id,
        name: o.name,
        unit: o.unit,
        gov: oneGov.isNotEmpty
            ? oneGov
            : (o.gov.trim().isNotEmpty ? o.gov : teamGov(employees)),
        kind: 'outside',
        extra: r.mp.extraFor(p, o.id)));
  }
  if (r.mp.order.isEmpty) return rows;
  int idx(ManPowerRow x) {
    final i = r.mp.order.indexOf(x.id);
    return i < 0 ? 1 << 20 : i;
  }

  final indexed = rows.asMap().entries.toList()
    ..sort((a, b) {
      final c = idx(a.value).compareTo(idx(b.value));
      return c != 0 ? c : a.key.compareTo(b.key);
    });
  return indexed.map((e) => e.value).toList();
}

/// أرقام صف في ManPower (السجلات + اليدوي) حسب قواعد ManPower: عمود ← عدد، والأسباب.
(Map<int, int>, String) manPowerCounts(
    ManPowerRow row, List<DailyRecord> periodRecords, AppSettings s) {
  final cols = <int, int>{5: 0, 6: 0, 7: 0, 8: 0, 11: 0};
  final reasons = <String>[];
  for (final rec in periodRecords) {
    if (rec.employeeId != row.id) continue;
    final c = s.colFor(rec.type);
    if (c == 0) continue;
    cols[c] = (cols[c] ?? 0) + 1;
    if (c == 11) {
      final t = rec.penaltyReason.trim();
      if (t.isNotEmpty) reasons.add(t);
    }
  }
  final ex = row.extra;
  if (ex != null) {
    ex.byType.forEach((type, n) {
      final c = s.colFor(type);
      if (c == 0 || n <= 0) return;
      cols[c] = (cols[c] ?? 0) + n;
    });
    final t = ex.reasons.trim();
    if (t.isNotEmpty) reasons.add(t);
  }
  return (cols, reasons.join(s.mpSep));
}

/// القواعد الحالية للتطبيق (بتتحمل من التخزين عند الفتح).
TeamRules _currentRules = TeamRules();
TeamRules get currentRules => _currentRules;
set currentRules(TeamRules r) {
  _currentRules = r;
  setPersonAliases(r.aliases);
}

/// توحيد أسماء نفس الشخص في البيانات المحفوظة (حسب جدول الأسماء في القواعد):
/// أسماء التيم، السجلات (الموظف والتغطية)، جدول الجواكر المحفوظ، والقواعد.
/// لو نفس الشخص متسجل مرتين في التيم بيتدمجوا في واحد وسجلاته بتتنقل له.
/// بيرجع عدد التغييرات (0 = مفيش حاجة اتغيرت).
int migratePersonNames({
  required List<Employee> employees,
  required List<DailyRecord> records,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required TeamRules rules,
}) {
  var n = 0;
  final keptByKey = <String, Employee>{};
  final idMap = <String, String>{};
  final remove = <Employee>[];
  for (final e in employees) {
    final c = canonicalPersonName(e.name);
    if (c == e.name) continue;
    e.name = c;
    n++;
  }
  for (final e in employees) {
    if (!personAliases.containsKey(normalizeAr(shortName(e.name)))) continue;
    final k = normalizeAr(shortName(e.name));
    final kept = keptByKey[k];
    if (kept == null) {
      keptByKey[k] = e;
      continue;
    }
    kept.showInJokerTable = kept.showInJokerTable || e.showInJokerTable;
    if (!isJokerRole(kept.role) && isJokerRole(e.role)) kept.role = e.role;
    idMap[e.id] = kept.id;
    remove.add(e);
    n++;
  }
  employees.removeWhere(remove.contains);
  for (final r in records) {
    final en = canonicalPersonName(r.employeeName);
    if (en != r.employeeName) {
      r.employeeName = en;
      n++;
    }
    if (r.coveredBy.isNotEmpty) {
      final cb = canonicalPersonName(r.coveredBy);
      if (cb != r.coveredBy) {
        r.coveredBy = cb;
        n++;
      }
    }
    final nid = idMap[r.employeeId];
    if (nid != null) {
      r.employeeId = nid;
      n++;
    }
  }
  for (final days in weeklyJokers.values) {
    for (final entry in days.entries.toList()) {
      final m = entry.value;
      if (!m.keys.any((k) => canonicalPersonName(k) != k)) continue;
      final out = <String, String>{};
      m.forEach((k, v) {
        final c = canonicalPersonName(k);
        if (c != k) n++;
        final old = out[c];
        if (old == null || old.trim().isEmpty) out[c] = v;
      });
      days[entry.key] = out;
    }
  }
  if (rules.canonicalize()) n++;
  return n;
}

/// مقارنة اسم بدور في القواعد (بنفس طريقة المقارنة القديمة).
/// اسم فاضي (قاعدة لسه محدش ماسكها) عمره ما بيطابق حد.
bool sameShort(String a, String b) {
  final x = normalizeAr(shortName(a));
  if (x.isEmpty) return false;
  return x == normalizeAr(shortName(b));
}

/// جواكر شيت الشركة: ٤ بالظبط زي القالب.
/// لو محدد في القواعد ناخدهم بالترتيب (اللي موجود منهم في الجدول)، وإلا أول ٤.
List<String> companySheetJokers(List<String> jokerNames, TeamRules rules,
    {List<String> tempJokers = const []}) {
  // «جوكر مؤقت» مبيدخلش شيت الشركة أبداً
  jokerNames = jokerNames
      .where((n) => !tempJokers.any((t) => samePerson(t, n)))
      .toList();
  final picked = <String>[];
  for (final want in rules.isOn(kBCompany) ? rules.companyJokers : const <String>[]) {
    for (final n in jokerNames) {
      if (sameShort(n, want) && !picked.contains(n)) {
        picked.add(n);
        break;
      }
    }
    if (picked.length == appSettings.companyJokerCount) break;
  }
  if (picked.isEmpty) return jokerNames.take(appSettings.companyJokerCount).toList();
  return picked;
}

/// أسماء «جوكر مؤقت» في التيم.
List<String> tempJokerNames(Iterable<Employee> emps) => emps
    .where((e) => e.role == kRoleTempJoker)
    .map((e) => shortName(e.name))
    .toList();

/// المحافظة: المكتوبة في القواعد ← الوحدات، وإلا اللي أغلب التيم فيها (من البيانات — مش من الكود).
String teamGov(Iterable<Employee> emps) {
  if (currentRules.gov.trim().isNotEmpty) return currentRules.gov.trim();
  final c = <String, int>{};
  for (final e in emps) {
    final g = e.gov.trim();
    if (g.isNotEmpty) c[g] = (c[g] ?? 0) + 1;
  }
  if (c.isEmpty) return '';
  return (c.entries.toList()..sort((a, b) => b.value.compareTo(a.value))).first.key;
}

// ==================== SMART JOKER ENGINE ====================

/// يحسب توزيع الجواكر الذكي ليوم واحد بناءً على قواعد الثبات والتغطية:
/// - كل جوكر ثابت في مكان واحد طول الأسبوع (ممنوع يوم هنا ويوم هناك)
/// - التغطية أولى من الثبات: إجازة في وحدة تسحب الجوكر المخصص لها
/// - الجوكر المثبت (قاعدتين) ثابت في وحدته لحد تعيين أساسي تاني
/// - الجوكر المربوط بأساسي: الأساسي غايب أو برة وحدته ← الجوكر مكانه
/// - وحدات تغطية الجوكر المربوط: تغطية إجازة فقط
/// - وحدات تغطية جوكر الوحدة: تغطية إجازة فقط
/// - إجازة الجوكر المثبت: البدلاء بالترتيب ثم أي جوكر فاضي
/// - جوكر بدون أماكن أساسية = احتياطي، لا يتحرك إلا كتغطية
/// (الأسماء والوحدات بتيجي من [TeamRules] — الافتراضي = القواعد القديمة بالظبط)
Map<String, String> buildSmartDayJokerMap({
  required DateTime dt,
  required List<String> jokerNames,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required bool rotationSwapped,
  TeamRules? rules,
  Map<String, int>? coverUsed,
}) {
  // التناوب بيقلب أوتوماتيك كل أسبوع عن أسبوع المرجع اللي اتظبط فيه الزر
  rotationSwapped = rotationSwappedFor(dt, rotationSwapped);
  final R = (rules ?? currentRules)
      .effective()
      .resolvedFor([...jokerNames, ...employees.map((e) => e.name)]);
  ensureUnits(R, employees);
  final iso = formatDateIso(dt);
  final dayRecs = records.where((r) => r.date == iso).toList();
  final sat = getNearestSaturday(dt);
  var dayIdx = daysBetween(sat, dt);
  if (dayIdx < 0 || dayIdx > 5) dayIdx = 0; // الجمعة خارج الجدول

  // v8: «الوحدة ناقصها حد» = إجازة، أو (لو التحديث الذكي بالتكليف شغال) أساسي متكلف برّه وحدته.
  // من غير تكليف = نفس v7 بالظبط (أي إجازة في الوحدة).
  final smartTasks = R.settings.smartTasks;
  bool unitHasLeave(String unitKey) =>
      unitPulledCount(unitKey, dayRecs, employees, tasks: smartTasks) > 0;

  // v13: نسخ التناوب والمربوط بأساسي (النسخة الأساسية + الإضافية)
  final rotRules = R.rotationRules();
  final moharamRules = R.moharamRules();

  Map<String, dynamic>? rotationRuleOf(String n) {
    for (final m in rotRules) {
      final lead = '${m['rotationLead'] ?? ''}';
      if (lead.isNotEmpty && sameShort(n, lead)) return m;
      final ps =
          (m['partners'] as List?)?.map((e) => '$e').toList() ?? const <String>[];
      if (ps.any((p) => sameShort(n, p))) return m;
    }
    return null;
  }

  Map<String, dynamic>? moharamRuleOf(String n) {
    for (final m in moharamRules) {
      if (sameShort(n, '${m['moharamJoker'] ?? ''}')) return m;
      if (sameShort(n, '${m['moharamBasic'] ?? ''}')) return m;
    }
    return null;
  }

  /// الوحدة اللي الجوكر ده بيروحها من قاعدة التناوب (مع مراعاة زر التناوب).
  String rotationHomeOf(Map<String, dynamic> m, String n) {
    final a = '${m['rotUnitA'] ?? ''}', b = '${m['rotUnitB'] ?? ''}';
    final isLead = sameShort(n, '${m['rotationLead'] ?? ''}');
    if (!rotationSwapped) return isLead ? a : b;
    return isLead ? b : a;
  }


  /// الوحدة التانية في زوج التناوب (مكان الشريك) — بتستخدمها قاعدة المربوط بأساسي.
  String rotationOtherUnitOf(String n) {
    final m = rotationRuleOf(n);
    if (m == null) return '';
    final a = '${m['rotUnitA'] ?? ''}', b = '${m['rotUnitB'] ?? ''}';
    final isLead = sameShort(n, '${m['rotationLead'] ?? ''}');
    final own = rotationSwapped ? (isLead ? b : a) : (isLead ? a : b);
    return sameShort(own, a) ? b : a;
  }

  // v17 (طلب أحمد): ناس التناوب أساسيين — عمرهم ما يتاخدوا بدل إجازة / تغطية بالسلاسل والاحتياطي
  bool isRotationMember(String n) => rotationRuleOf(n) != null;
  bool rotationTaken(String n) => isRotationMember(n);
  bool isRotationLeadName(String n) {
    final m = rotationRuleOf(n);
    return m != null && sameShort(n, '${m['rotationLead'] ?? ''}');
  }

  bool isPartnerName(String n) {
    final m = rotationRuleOf(n);
    if (m == null) return false;
    final ps =
        (m['partners'] as List?)?.map((e) => '$e').toList() ?? const <String>[];
    return ps.any((p) => sameShort(n, p));
  }

  // هل الجوكر مشغول؟ (إجازة أو تكليف أو مغطي حدًا)
  bool isBusy(String name) {
    final nNorm = normalizeAr(shortName(name));
    return dayRecs.any((r) =>
        (normalizeAr(shortName(r.employeeName)) == nNorm &&
            (isLeaveType(r.type) || r.type == 'تكليف')) ||
        (r.coveredBy.isNotEmpty &&
            normalizeAr(shortName(r.coveredBy)) == nNorm));
  }


  // إجازة الجوكر المثبت ← سلسلة البدلاء بالترتيب ثم أي جوكر فاضي
  final ajamiJokerLeave = dayRecs.any((r) =>
      sameShort(r.employeeName, R.ajamiJoker) &&
      (isLeaveType(r.type) ||
          // v8: الجوكر المثبت متكلف في وحدة تانية = البدلاء يروحوا مكانه
          (smartTasks &&
              r.type == 'تكليف' &&
              R.ajamiJokerUnit.isNotEmpty &&
              matchUnitKeyGlobal(r.unit) != matchUnitKeyGlobal(R.ajamiJokerUnit))));
  String? ajamiCoverNorm;
  if (ajamiJokerLeave) {
    for (final cand in R.ajamiChain) {
      final present = jokerNames.any((n) => sameShort(n, cand));
      // لو وحدة الشريك فيها إجازة فجوكر التناوب وشريكه رايحين لها — نعدّيهم في السلسلة
      final takenByBorg = rotationTaken(cand);
      if (present && !isBusy(cand) && !takenByBorg) {
        ajamiCoverNorm = normalizeAr(shortName(cand));
        break;
      }
    }
    // v8: قبل «أي جوكر فاضي»: جوكر قاعدته بتسمّي الوحدة دي (أسبوعي/تغطية/يوم ثابت) ياخدها الأول
    if (ajamiCoverNorm == null && smartTasks) {
      for (final n in ruleJokersForUnit(R, R.ajamiJokerUnit, jokerNames)) {
        if (sameShort(n, R.ajamiJoker)) continue;
        if (rotationTaken(n)) continue;
        if (!isBusy(n)) {
          ajamiCoverNorm = normalizeAr(shortName(n));
          break;
        }
      }
    }
    if (ajamiCoverNorm == null) {
      for (final n in jokerNames) {
        final nNorm = normalizeAr(shortName(n));
        if (sameShort(n, R.ajamiJoker)) continue;
        if (rotationTaken(n)) continue;
        if (!isBusy(n)) {
          ajamiCoverNorm = nNorm;
          break;
        }
      }
    }
  }

  // التثبيت: طول ما الوحدة بأساسي واحد بس، الجوكر المثبت مكانه محجوز فيها
  int basicsIn(String unitKey) => employees
      .where((e) => e.role == 'أساسي' && matchUnitKeyGlobal(e.unit) == unitKey)
      .length;
  final ajamiJokerPinned = basicsIn(R.ajamiJokerUnit) < 2;
  final montazaJokerPinned = basicsIn(R.montazaJokerUnit) < 2;

  // ==== v9: كروت «الجوكر ووحداته» ====
  final cards = R.custom
      .where((c) => c.enabled && c.isComplete && c.type == kRuleJokerCard)
      .toList();
  CustomRule? cardOf(String name) {
    for (final c in cards) {
      if (sameShort(name, c.person)) return c;
    }
    return null;
  }

  /// وحدة الكارت النهارده (من غير «مكانه التاني»). null = ملوش وحدة النهارده.
  String? cardPrimaryToday(CustomRule c) {
    if (c.units.isEmpty) return null;
    if (c.units.length == 1 && c.dayOf(0) == 0) return c.units.first;
    for (var i = 0; i < c.units.length; i++) {
      if (c.dayOf(i) == dt.weekday && !R.unitClosedOn(c.units[i], dt)) return c.units[i];
    }
    final anyDay = [
      for (var i = 0; i < c.units.length; i++)
        if (c.dayOf(i) == 0) c.units[i]
    ];
    final fixed = {for (var i = 0; i < c.units.length; i++) c.dayOf(i)}..remove(0);
    final freeDays = kWorkWeekdays.where((w) => !fixed.contains(w)).toList();
    final idx = freeDays.indexOf(dt.weekday);
    if (anyDay.isNotEmpty && idx >= 0) {
      final u = anyDay[idx % anyDay.length];
      if (!R.unitClosedOn(u, dt)) return u;
    }
    return null;
  }

  /// كارت بوحدة واحدة ثابتة (من غير يوم) — الباقي (أكتر من وحدة / يوم) بيتوزع على الأسبوع زي v8.
  bool cardIsFixed(CustomRule c) => c.units.length == 1 && c.dayOf(0) == 0;

  /// مكانه الثابت النهارده (لو وحدته الواحدة بقى فيها أساسيين ← مكانه التاني).
  /// الكروت اللي بتتوزع على الأسبوع ملهاش مكان ثابت هنا (بتتحسب في الآخر زي v8).
  String? cardBaseToday(CustomRule c) {
    if (!cardIsFixed(c)) return null;
    final p = c.units.first;
    if (c.unit.trim().isNotEmpty && basicsIn(p) >= 2) return c.unit;
    return p;
  }

  /// الجواكر اللي حاطين الوحدة دي احتياطي (بالترتيب: الترتيب المتحدد، بعدين ترتيب الكروت).
  List<String> backupsFor(String unit, {required bool away}) {
    final uk = matchUnitKeyGlobal(unit) ?? unit;
    final hits = <MapEntry<int, String>>[];
    for (var ci = 0; ci < cards.length; ci++) {
      final c = cards[ci];
      for (var i = 0; i < c.backups.length; i++) {
        final w = c.whenOf(i);
        if (away ? w == kWhenShort : w == kWhenAway) continue;
        if ((matchUnitKeyGlobal(c.backups[i]) ?? c.backups[i]) != uk) continue;
        hits.add(MapEntry(c.rankOf(i) * 1000 + ci, c.person));
      }
    }
    hits.sort((a, b) => a.key.compareTo(b.key));
    return hits.map((e) => e.value).toList();
  }

  // الوحدات اللي ليها احتياطي «لو جوكرها مش موجود» (زي وحدة الجوكر المثبت زمان)
  final awayBackedUnits = <String>{
    for (final c in cards)
      for (var i = 0; i < c.backups.length; i++)
        if (c.whenOf(i) != kWhenShort) matchUnitKeyGlobal(c.backups[i]) ?? c.backups[i]
  };

  // جوكر الكارت غايب (إجازة، أو متكلف في وحدة تانية) ← احتياطي وحدته بالترتيب
  final awayCover = <String, String>{}; // اسم البديل (normalized) ← الوحدة
  for (final c in cards) {
    final primary = cardPrimaryToday(c);
    if (primary == null) continue;
    final away = dayRecs.any((r) =>
        sameShort(r.employeeName, c.person) &&
        (isLeaveType(r.type) ||
            (smartTasks &&
                r.type == 'تكليف' &&
                matchUnitKeyGlobal(r.unit) != matchUnitKeyGlobal(primary))));
    if (!away) continue;
    bool ok(String n) {
      if (sameShort(n, c.person)) return false;
      if (rotationTaken(n)) return false;
      if (awayCover.containsKey(normalizeAr(shortName(n)))) return false;
      return !isBusy(n);
    }

    String? pick;
    for (final cand in backupsFor(primary, away: true)) {
      final present = jokerNames.where((n) => sameShort(n, cand)).toList();
      if (present.isNotEmpty && ok(cand)) {
        pick = present.first;
        break;
      }
    }
    // مفيش احتياطي فاضي ← الاحتياطي العام (لو مفعّل في الكارت): جوكر قاعدته بتسمّي الوحدة، بعدين أي جوكر فاضي
    if (pick == null && c.anyFallback && smartTasks) {
      for (final n in ruleJokersForUnit(R, primary, jokerNames)) {
        if (ok(n)) {
          pick = n;
          break;
        }
      }
    }
    if (pick == null && c.anyFallback) {
      for (final n in jokerNames) {
        if (ok(n)) {
          pick = n;
          break;
        }
      }
    }
    if (pick != null) awayCover[normalizeAr(shortName(pick))] = primary;
  }
  // وحدات اتغطت النهارده بالاحتياطي «لو ناقصها حد» (عشان جوكرين مايروحوش نفس الوحدة)
  final shortTaken = <String>{
    for (final u in awayCover.values) matchUnitKeyGlobal(u) ?? u
  };

  /// المكان الأساسي الثابت للجوكر (طول الأسبوع — التحرك للتغطية فقط).
  String baseFor(String name) {
    // التناوب أساسي في وحدته — مكانه من قاعدة التناوب قبل أي كارت/قاعدة تانية،
    // عشان مفيش قاعدة تجمّع الاتنين في وحدة واحدة تلقائيًا.
    final rotFirst = rotationRuleOf(name);
    if (rotFirst != null) return rotationHomeOf(rotFirst, name);
    final card = cardOf(name);
    if (card != null) {
      final b = cardBaseToday(card);
      if (b != null) return b;
    }
    if (sameShort(name, R.ajamiJoker)) {
      // بعد تعيين أساسي تاني في وحدته يثبت في مكانه التاني
      return ajamiJokerPinned ? R.ajamiJokerUnit : R.ajamiJokerAltUnit;
    }
    if (sameShort(name, R.abisJoker)) return R.abisJokerBase;
    final mohM = moharamRuleOf(name);
    if (mohM != null && sameShort(name, '${mohM['moharamJoker'] ?? ''}')) {
      // الوحدة التانية يومين بالتناوب "أسبوع وأسبوع": (السبت+الخميس) ثم (الأحد+الأربع)
      // مرساة: أسبوع ٢٨ نوفمبر ٢٠٢٦ = النمط الأول (السبت+الخميس)
      final weekNum = daysBetween(DateTime(2026, 11, 28), sat) ~/ 7;
      final montazaDays = weekNum % 2 != 0 ? const [1, 4] : const [0, 5];
      return montazaDays.contains(dayIdx)
          ? '${mohM['moharamAltUnit'] ?? ''}'
          : '${mohM['moharamUnit'] ?? ''}';
    }
    if (sameShort(name, R.montazaJoker)) {
      // بعد تعيين حد مكانه يروح مكانه التاني
      return montazaJokerPinned ? R.montazaJokerUnit : R.montazaJokerAltUnit;
    }
    final rotM = rotationRuleOf(name);
    if (rotM != null) return rotationHomeOf(rotM, name);
    if (mohM != null && sameShort(name, '${mohM['moharamBasic'] ?? ''}')) {
      return '${mohM['moharamUnit'] ?? ''}';
    }
    final n = normalizeAr(shortName(name));
    final empMatch =
        employees.where((e) => normalizeAr(shortName(e.name)) == n).toList();
    if (empMatch.isNotEmpty) {
      final key = matchUnitKeyGlobal(empMatch.first.unit);
      if (key != null) return key;
      if (!normalizeAr(empMatch.first.unit).contains('تغطيات')) {
        return empMatch.first.unit;
      }
    }
    // بند الاحتياطي: جوكر بدون أماكن أساسية لا يتحرك إلا كتغطية
    return 'احتياطي';
  }

  String? firstCoverWithLeave(List<String> units) {
    for (final u in units) {
      // وحدة مقفولة في اليوم ده (قاعدة الإجازة الرسمية)
      if (R.unitClosedOn(u, dt)) continue;
      if (unitHasLeave(u)) return u;
    }
    return null;
  }

  String statusFor(String name, String defaultUnit) {
    final nNorm = normalizeAr(shortName(name));
    // 1. لو الفرد نفسه إجازة
    final foundLeave = dayRecs.where((r) =>
        normalizeAr(shortName(r.employeeName)) == nNorm &&
        isLeaveType(r.type));
    if (foundLeave.isNotEmpty) return 'إجازة';
    // 2. لو الفرد عليه تكليف مباشر في اليومية
    final foundTask = dayRecs.where((r) =>
        normalizeAr(shortName(r.employeeName)) == nNorm &&
        r.type == 'تكليف');
    if (foundTask.isNotEmpty) {
      final tRec = foundTask.first;
      final u = matchUnitKeyGlobal(tRec.unit) ?? tRec.unit;
      // v16: التكليف مكان حد إجازة = «تغطية»
      final sub = (tRec.penaltyReason.isEmpty || unitHasLeave(u))
          ? 'تغطية'
          : tRec.penaltyReason;
      return '$u ($sub)';
    }
    // 3. لو الفرد متسجل تغطية لحد في اليومية
    final cov = dayRecs.where((r) =>
        r.coveredBy.isNotEmpty &&
        normalizeAr(shortName(r.coveredBy)) == nNorm);
    if (cov.isNotEmpty) {
      final u = matchUnitKeyGlobal(cov.first.unit) ?? cov.first.unit;
      return '$u (تغطية)';
    }
    // 4. بديل الجوكر المثبت
    if (ajamiCoverNorm != null && nNorm == ajamiCoverNorm) {
      return '${R.ajamiJokerUnit} (تغطية)';
    }
    // 4ب. v9: احتياطي جوكر غايب (كارت «الجوكر ووحداته»)
    final ac = awayCover[nNorm];
    if (ac != null) return '$ac (تغطية)';
    // 5. قاعدة التناوب (طلب أحمد ٣١/١٢): كل واحد أساسي في وحدة التناوب بتاعته
    // (حسب زر التناوب) وميروحش مع شريكه — الاتنين ميتجمعوش في وحدة واحدة
    // تلقائيًا حتى لو فيها إجازة والعدد زيادة. التجميع بس لو أحمد سجّل
    // تغطية أو تكليف صريح (الخطوات ٢ و٣ فوق) أو عدّل الخانة بإيده.
    if (isRotationMember(nNorm)) return defaultUnit;
    // 7. الجوكر المربوط: وحدات تغطيته وقت الإجازة فقط
    final mohCovers = moharamRuleOf(nNorm);
    if (mohCovers != null &&
        sameShort(nNorm, '${mohCovers['moharamJoker'] ?? ''}')) {
      final u = firstCoverWithLeave(
          (mohCovers['moharamJokerCovers'] as List?)
                  ?.map((e) => '$e')
                  .toList() ??
              const <String>[]);
      if (u != null) return '$u (تغطية)';
      return defaultUnit;
    }
    // 8. جوكر الوحدة: وحدات تغطيته وقت الإجازة فقط
    if (sameShort(nNorm, R.abisJoker)) {
      final u = firstCoverWithLeave(R.abisJokerCovers);
      if (u != null) return '$u (تغطية)';
      return defaultUnit;
    }
    // 9. v9: كارت الجوكر: وحداته التانية ووحدات الاحتياطي «لو ناقصها حد» (بالترتيب)
    final card = cardOf(nNorm);
    if (card != null && cardIsFixed(card) && !isRotationMember(nNorm)) {
      final list = <String>[
        for (var i = 0; i < card.backups.length; i++)
          if (card.whenOf(i) != kWhenAway) card.backups[i],
      ];
      for (final u in list) {
        if (R.unitClosedOn(u, dt)) continue;
        final uk = matchUnitKeyGlobal(u) ?? u;
        if (shortTaken.contains(uk)) continue;
        if (!unitHasLeave(u)) continue;
        shortTaken.add(uk);
        return '$u (تغطية)';
      }
    }
    return defaultUnit;
  }

  final Map<String, String> dayMap = {};
  final Map<String, String> bases = {};
  for (final name in jokerNames) {
    final b = baseFor(name);
    bases[name] = b;
    dayMap[name] = statusFor(name, b);
  }

  // الجوكر المربوط ↔ الأساسي: طول ما الأساسي مش في وحدته، الجوكر يغطيها
  // v13: كل نسخة «جوكر مربوط بأساسي» بتتحسب لوحدها
  for (final mh in moharamRules) {
    final mUnit = '${mh['moharamUnit'] ?? ''}';
    final mAlt = '${mh['moharamAltUnit'] ?? ''}';
    final mCover = '${mh['moharamBasicCoverUnit'] ?? ''}';
    String? moharamBasicKey;
    String? moharamJokerKey;
    for (final k in dayMap.keys) {
      if (sameShort(k, '${mh['moharamBasic'] ?? ''}')) moharamBasicKey = k;
      if (sameShort(k, '${mh['moharamJoker'] ?? ''}')) moharamJokerKey = k;
    }

    // الأساسي المربوط يروح وحدة تغطيته لو جوكر التناوب وشريكه الاتنين في وحدة الشريك أو مكان الجوكر المثبت، أو وحدة التغطية نفسها فيها إجازة
    if (moharamBasicKey != null) {
      final curW = dayMap[moharamBasicKey] ?? '';
      if (curW == mUnit || curW == 'احتياطي') {
        var needCover = mCover.isNotEmpty && unitHasLeave(mCover);
        if (!needCover) {
          final pair =
              dayMap.keys.where((k) => isRotationMember(k)).toList();
          if (pair.isNotEmpty) {
            needCover = pair.every((k) {
              final u = matchUnitKeyGlobal(dayMap[k] ?? '');
              final other = rotationOtherUnitOf(k);
              return (other.isNotEmpty && u == other) ||
                  (R.ajamiJokerUnit.isNotEmpty && u == R.ajamiJokerUnit) ||
                  (u != null && awayBackedUnits.contains(u));
            });
          }
        }
        if (needCover) {
          dayMap[moharamBasicKey] = '$mCover (تغطية)';
        }
      }
    }

    if (moharamJokerKey != null) {
      final moharamBasicStatus = moharamBasicKey != null
          ? (dayMap[moharamBasicKey] ?? mUnit)
          : mUnit;
      final moharamBasicInMoharam = moharamBasicStatus != 'إجازة' &&
          matchUnitKeyGlobal(moharamBasicStatus) == mUnit;
      if (!moharamBasicInMoharam) {
        final cur = dayMap[moharamJokerKey] ?? '';
        // لا نطغى على تكليف أو تغطية مسجلة للجوكر نفسه
        final isBase =
            cur.isEmpty || cur == mAlt || cur == mUnit || cur == 'احتياطي';
        if (isBase) dayMap[moharamJokerKey] = '$mUnit (تغطية)';
      }
    }
  }

  // v9: جوكر الكارت راح يغطي مكان تاني (بالقواعد أو متسجل في اليومية) ← احتياطي وحدته ياخد مكانه
  if (smartTasks && cards.isNotEmpty) {
    bool freeKey(String k) =>
        !isBusy(k) &&
        dayMap[k] == bases[k] &&
        !rotationTaken(k);
    bool coveredAt(String uk) => dayMap.values.any(
        (v) => v.contains('(') && (matchUnitKeyGlobal(v) ?? v) == uk);
    for (final c in cards) {
      final primary = cardPrimaryToday(c);
      if (primary == null || R.unitClosedOn(primary, dt)) continue;
      String? k;
      for (final x in dayMap.keys) {
        if (sameShort(x, c.person)) k = x;
      }
      if (k == null) continue;
      final cur = dayMap[k] ?? '';
      if (cur == 'إجازة' || !cur.contains('(')) continue;
      final pk = matchUnitKeyGlobal(primary) ?? primary;
      if ((matchUnitKeyGlobal(cur) ?? cur) == pk) continue;
      if (dayRecs.any((r) =>
          sameShort(r.employeeName, c.person) && (isLeaveType(r.type) || r.type == 'تكليف'))) {
        continue; // اتعمله حساب فوق (غايب)
      }
      if (coveredAt(pk)) continue;
      String? pick;
      for (final cand in backupsFor(primary, away: true)) {
        for (final x in dayMap.keys) {
          if (sameShort(x, cand) && !sameShort(x, c.person) && freeKey(x)) {
            pick = x;
            break;
          }
        }
        if (pick != null) break;
      }
      if (pick != null) dayMap[pick] = '$primary (تغطية)';
    }
  }

  // حد أقصى للتغطية: نحسب أيام التغطية السابقة في نفس الأسبوع (من السبت حتى اليوم)
  var used = coverUsed;
  if (used == null &&
      R.custom
          .any((r) =>
              r.enabled &&
              r.isComplete &&
              (r.type == kRuleMaxCover || r.type == kRuleMaxCoverAll))) {
    used = <String, int>{};
    for (var i = 0; i < dayIdx; i++) {
      buildSmartDayJokerMap(
        dt: DateTime(sat.year, sat.month, sat.day + i),
        jokerNames: jokerNames,
        employees: employees,
        records: records,
        rotationSwapped: rotationSwapped,
        rules: R,
        coverUsed: used,
      );
    }
  }

  applyCustomRulesToDay(
      dayMap: dayMap,
      bases: bases,
      rules: [
        ...R.custom,
        // v9: كارت فيه أكتر من وحدة أو يوم لوحدة = نفس «وحداته كل أسبوع» بتاعة v8 بالظبط
        // (وحدات كلها بأيام ومن غير «يغطيها الأول» = «يوم ثابت» بتاعة v8 بالظبط)
        for (final c in cards)
          if (!cardIsFixed(c) && !c.coverMains && c.days.every((d) => d != 0)) ...[
            for (var i = 0; i < c.units.length; i++)
              CustomRule(
                  id: '${c.id}_f$i',
                  type: kRuleFixedDay,
                  person: c.person,
                  unit: c.units[i],
                  weekday: c.dayOf(i)),
          ] else if (!cardIsFixed(c))
            CustomRule(
                id: '${c.id}_w',
                type: kRuleWeekly,
                person: c.person,
                units: List.of(c.units),
                days: List.of(c.days),
                coverMains: c.coverMains),
        // وكارت من غير وحدة ثابتة: احتياطي «لو ناقصها حد» = «تغطية» بتاعة v8 بالظبط
        for (final c in cards)
          if (!cardIsFixed(c))
            for (var i = 0; i < c.backups.length; i++)
              if (c.whenOf(i) != kWhenAway)
                CustomRule(
                    id: '${c.id}_c$i', type: kRuleCover, person: c.person, unit: c.backups[i]),
      ],
      dt: dt,
      dayRecs: dayRecs,
      linkEmployees: employees,
      coverUsed: used,
      teamRules: R,
      tasks: smartTasks);
  // v18: الجوكر اللي بيكمّل عدد الوحدة = «تغطية» أوتوماتيك
  markStrengthCover(
      dayMap: dayMap,
      dt: dt,
      jokerNames: jokerNames,
      employees: employees,
      dayRecs: dayRecs,
      rules: R);
  return dayMap;
}

/// v18 (طلب أحمد): جوكر قاعد في وحدة ومن ضمن عددها المطلوب ← «الوحدة (تغطية)».
/// العدد = أساسيين الوحدة الموجودين فعلاً (من غير الإجازة/الغياب/المتكلف برّه، + المتكلف جوّه)
/// + الجواكر اللي مكتوب عندهم تغطية/تكليف هناك. الناقص للعدد المطلوب يتكمّل من الجواكر
/// اللي مكتوب عندهم اسم الوحدة بس، بترتيب الجواكر. الزيادة تفضل زي ما هي.
/// وحدة مقفولة / جمعة / من غير قاعدة عدد ← مفيش تغيير.
void markStrengthCover({
  required Map<String, String> dayMap,
  required DateTime dt,
  required List<String> jokerNames,
  required List<Employee> employees,
  required List<DailyRecord> dayRecs,
  required TeamRules rules,
  Set<String> keep = const <String>{},
}) {
  if (dt.weekday == DateTime.friday) return;
  Employee? empOf(String n) {
    for (final e in employees) {
      if (sameShort(e.name, n)) return e;
    }
    return null;
  }

  bool inSheet(String n) => jokerNames.any((j) => sameShort(j, n));
  // v17: ناس «زر التناوب» = أساسيين في الوحدة اللي هم فيها (مش تغطية)
  bool isRot(String n) =>
      rules.isRotationPersonName(n) ||
      normalizeAr(empOf(n)?.unit ?? '').contains('تناوب');
  final basics = <String, int>{};
  void addBasic(String? uk, [int d = 1]) {
    if (uk == null || uk.isEmpty) return;
    basics[uk] = (basics[uk] ?? 0) + d;
  }

  for (final e in employees) {
    if (e.role == 'مشرف' || isJokerRole(e.role) || inSheet(e.name)) continue;
    if (normalizeAr(e.unit).contains('تغطيات')) continue;
    final recs = dayRecs.where((r) =>
        (r.employeeId.isNotEmpty && r.employeeId == e.id) ||
        sameShort(r.employeeName, e.name));
    if (recs.any((r) => isLeaveType(r.type))) continue;
    var uk = matchUnitKeyGlobal(e.unit);
    // v16: «ربط عام» — بياخد مكان زميله وقت إجازته (نفس اللوحة بالظبط)
    String? linkUk;
    for (final lr in rules.custom.where(
        (x) => x.enabled && x.isComplete && x.type == kRuleLinkAny)) {
      if (!sameShort(lr.person, e.name)) continue;
      final lv = dayRecs.where((x) =>
          sameShort(x.employeeName, lr.person2) &&
          isLeaveType(x.type) &&
          x.coveredBy.trim().isEmpty);
      if (lv.isEmpty) continue;
      linkUk = matchUnitKeyGlobal(lv.first.unit);
      if (linkUk != null) break;
    }
    if (linkUk != null) {
      uk = linkUk;
    } else if (rules.staffUnitClosedOn(e.unit, dt)) {
      uk = matchUnitKeyGlobal(rules.closureMoveToFor(e.unit)) ?? uk;
    }
    final task = recs.where((r) => r.type == 'تكليف').firstOrNull;
    if (task != null) uk = matchUnitKeyGlobal(task.unit) ?? uk;
    addBasic(uk);
  }
  final covered = <String, int>{};
  final plain = <String, List<String>>{};
  for (final j in jokerNames) {
    final v = (dayMap[j] ?? '').trim();
    if (v.isEmpty || v == 'إجازة' || v == 'احتياطي') continue;
    final uk = matchUnitKeyGlobal(v);
    if (uk == null) continue;
    if (isRot(j) && !keep.contains(j)) {
      final rec = dayRecs.any((r) =>
          (r.type == 'تكليف' && sameShort(r.employeeName, j)) ||
          (r.coveredBy.isNotEmpty && sameShort(r.coveredBy, j)));
      if (!rec) {
        // v17: «الوحدة (تغطية)» اللي اتحفظت قبل كده لواحد من التناوب ← اسم الوحدة بس (أساسي)
        if (v.contains('(تغطية)')) dayMap[j] = v.replaceAll('(تغطية)', '').trim();
        addBasic(uk);
        continue;
      }
    }
    // v18 (طلب أحمد): الجوكر المؤقت قاعد في وحدته هو = أساسي فيها (مش تغطية)
    final te = empOf(j);
    if (te != null &&
        te.role == kRoleTempJoker &&
        matchUnitKeyGlobal(te.unit) == uk &&
        !keep.contains(j)) {
      final rec = dayRecs.any((r) =>
          (r.type == 'تكليف' && sameShort(r.employeeName, j)) ||
          (r.coveredBy.isNotEmpty && sameShort(r.coveredBy, j)));
      if (!rec) {
        if (v.contains('(تغطية)')) dayMap[j] = v.replaceAll('(تغطية)', '').trim();
        addBasic(uk);
        continue;
      }
    }
    if (v.contains('(')) {
      covered[uk] = (covered[uk] ?? 0) + 1;
      continue;
    }
    // أساسي متحط في شيت الجواكر وقاعد في وحدته = من الأساسيين مش جوكر
    final e = empOf(j);
    if (e != null &&
        e.role != 'مشرف' &&
        !isJokerRole(e.role) &&
        matchUnitKeyGlobal(e.unit) == uk) {
      addBasic(uk);
      continue;
    }
    (plain[uk] ??= <String>[]).add(j);
  }
  plain.forEach((uk, list) {
    if (rules.unitClosedOn(uk, dt)) return;
    final req = rules.requiredIn(uk);
    if (req <= 0) return;
    var need = req - (basics[uk] ?? 0) - (covered[uk] ?? 0);
    for (final j in list) {
      if (need <= 0) break;
      // v16: خانة معدّلة بإيدك تفضل زي ما هي (بس بتتحسب من العدد)
      if (!keep.contains(j)) dayMap[j] = '${dayMap[j]!.trim()} (تغطية)';
      need--;
    }
  });
}

/// v16: نفس قاعدة v14 على خريطة يوم محفوظة (الأسبوع اللي اتحفظ قبل v14 أو من غير تحديث):
/// نسخة جديدة — الجوكر اللي بيكمّل عدد الوحدة يبقى «الوحدة (تغطية)»، والخانات اليدوية [keep] زي ما هي.
Map<String, String> withStrengthCover(
  Map<String, String> map, {
  required DateTime dt,
  required List<String> jokerNames,
  required List<Employee> employees,
  required List<DailyRecord> records,
  Set<String> keep = const <String>{},
  TeamRules? rules,
}) {
  final out = Map<String, String>.from(map);
  final iso = formatDateIso(dt);
  markStrengthCover(
      dayMap: out,
      dt: dt,
      jokerNames: jokerNames,
      employees: employees,
      dayRecs: records.where((r) => r.date == iso).toList(),
      rules: rules ?? currentRules,
      keep: keep);
  return out;
}

/// v16: الخانات اليدوية ليوم [day] من أسبوع محفوظ (أسماء الجواكر).
Set<String> manualNamesOfDay(Map<String, Map<String, String>>? week, int day) {
  final out = <String>{};
  for (final m in manualCellsOf(week)) {
    final i = m.indexOf('|');
    if (i > 0 && m.substring(0, i) == '$day') out.add(m.substring(i + 1));
  }
  return out;
}

/// v16: أسبوع محفوظ بعد قاعدة «تغطية» لكل يوم (للعرض والشيتات والواتساب) — من غير ما يتغير المحفوظ.
Map<String, Map<String, String>> weekWithStrengthCover(
  Map<String, Map<String, String>> week, {
  required DateTime weekStart,
  required List<String> jokerNames,
  required List<Employee> employees,
  required List<DailyRecord> records,
}) {
  final out = <String, Map<String, String>>{};
  week.forEach((k, v) => out[k] = Map<String, String>.from(v));
  for (var d = 0; d < 6; d++) {
    final m = week['$d'];
    if (m == null) continue;
    out['$d'] = withStrengthCover(m,
        dt: addDays(weekStart, d),
        jokerNames: jokerNames,
        employees: employees,
        records: records,
        keep: manualNamesOfDay(week, d));
  }
  return out;
}


// ==================== SUPERVISOR ENGINE ====================

bool supRouteReady(TeamRules r) =>
    r.isOn(kBSupRoute) && r.builtinComplete(kBSupRoute);

const String kNoSupRuleMsg =
    'مفيش قاعدة مشرف — ضيف «خط سير المشرف» من القواعد ← إنشاء جديد ← مشرف، أو اكتب وحدة كل يوم بإيدك';

class SupervisorPlan {
  final List<SupervisorMove> moves;
  final int nextSeed;
  /// تنبيهات لو التوزيع اضطر يغيّر عن القواعد (تعارض قواعد/إجازة/تكليف).
  final List<String> warnings;
  SupervisorPlan(this.moves, this.nextSeed, [this.warnings = const []]);
}

/// توزيع ذكي تلقائي لخط سير المشرف حسب كل القواعد (نفس الخوارزمية القديمة بالظبط).
SupervisorPlan buildSmartSupervisorWeek({
  required DateTime weekStart,
  required Map<String, List<SupervisorMove>> weeklySupervisors,
  required int seed,
  required List<String> jokerNames,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required bool rotationSwapped,
  required String supervisorName,
  TeamRules? rules,
}) {
  rotationSwapped = rotationSwappedFor(weekStart, rotationSwapped);
  final R = (rules ?? currentRules)
      .effective()
      .resolvedFor([...jokerNames, ...employees.map((e) => e.name)]);
  var supSeed = seed;
  // مفيش قاعدة «خط سير المشرف» ← مفيش توزيع ذكي (الشاشة بتقول ضيف القاعدة الأول)
  if (!R.isOn(kBSupRoute)) return SupervisorPlan(const <SupervisorMove>[], seed);
  ensureUnits(R, employees);
  final home = R.supHomeUnit;
  bool isPort(String u) {
    if (R.supPortUnit.trim().isEmpty) return false;
    final n = normalizeAr(u);
    return n == normalizeAr(R.supPortUnit) || n.contains(unitCore(R.supPortUnit));
  }

  var supGov = '';
  for (final e in employees) {
    if (sameShort(e.name, supervisorName) || samePerson(e.name, supervisorName)) {
      supGov = e.gov;
      break;
    }
  }
  final weekKey = formatDateIso(weekStart);
  final currentMonth = weekStart.month;
  final currentYear = weekStart.year;

  // هل المنفذ اتزار هذا الشهر في أسابيع أخرى؟
  bool portVisitedThisMonth = false;
  final prevWeekKey =
      formatDateIso(addDays(weekStart, -7));
  final prevUnits = <String>{};

  weeklySupervisors.forEach((wk, list) {
    if (wk == weekKey) return;
    for (final m in list) {
      final dt = DateTime.tryParse(m.date);
      if (dt != null &&
          dt.month == currentMonth &&
          dt.year == currentYear &&
          isPort(m.unit)) {
        portVisitedThisMonth = true;
      }
      if (wk == prevWeekKey) {
        prevUnits.add(normalizeAr(m.unit));
      }
    }
  });

  // نختار وحدة واحدة فقط من الوحدات المتعارضة (بالتناوب مع تجنب وحدة الأسبوع اللي فات)
  final exclusiveAll = R.supExclusive;
  final exclusiveCandidates =
      exclusiveAll.where((u) => !prevUnits.contains(normalizeAr(u))).toList();
  final chosenExclusive = exclusiveCandidates.isNotEmpty
      ? exclusiveCandidates[supSeed % exclusiveCandidates.length]
      : exclusiveAll[supSeed % exclusiveAll.length];

  // الوحدات المرنة المتاحة للـ 2 يوم التانيين
  final flexPool = <String>[...R.supFlex];
  if (!portVisitedThisMonth && (supSeed % 2 == 1) && R.supPortUnit.isNotEmpty) {
    flexPool.insert(0, R.supPortUnit);
  }

  // قواعد المشرف:
  // (أ) المشرف ميروحش الوحدة دي يوم الجوكر ده موجود فيها
  // (ب) الجوكر برة وحدته (تغطية أو إجازة) ← المشرف يكون في وحدته يومها
  // (ج) السبت: المشرف ميروحش وحدته طول ما موظف قاعدة السبت وجوكر الوحدة الاتنين فيها
  String jokerStatusOn(String shortN, DateTime dt) {
    final m = buildSmartDayJokerMap(
      dt: dt,
      jokerNames: jokerNames,
      employees: employees,
      records: records,
      rotationSwapped: rotationSwapped,
      rules: R,
    );
    for (final e in m.entries) {
      if (sameShort(e.key, shortN)) return e.value;
    }
    return '';
  }

  bool isAbsentOn(String name, DateTime dt) {
    final iso = formatDateIso(dt);
    final n = normalizeAr(name);
    final homeKey = matchUnitKeyGlobal(home) ?? home;
    return records.any((r) =>
        r.date == iso &&
        normalizeAr(r.employeeName).contains(n) &&
        r.coveredBy.isEmpty &&
        (r.type != 'تكليف' ||
            // v8: متكلف في وحدة تانية = مش موجود في وحدته
            (R.settings.smartTasks && (matchUnitKeyGlobal(r.unit) ?? r.unit) != homeKey)));
  }

  final weekDates = List.generate(6, (d) => addDays(weekStart, d));

  // (أ) قاعدة مشرف: ميروحش [وحدة] يوم ما [جوكر] فيها
  bool moharamOkOn(DateTime dt) {
    if (R.supAvoidJoker.trim().isEmpty) return true; // القاعدة مش موجودة
    final st = jokerStatusOn(R.supAvoidJoker, dt);
    return !(st != 'إجازة' && matchUnitKeyGlobal(st) == R.supAvoidUnit);
  }

  String pickFlex(Set<String> used, DateTime dt, int offset) {
    for (var i = 0; i < flexPool.length; i++) {
      final cand = flexPool[(supSeed + offset + i) % flexPool.length];
      if (used.contains(cand)) continue;
      if (normalizeAr(cand) == normalizeAr(R.supAvoidUnit) && !moharamOkOn(dt)) {
        continue;
      }
      return cand;
    }
    return home;
  }

  final usedFlex = <String>{};
  final u1 = pickFlex(usedFlex, weekDates[3], 0);
  usedFlex.add(u1);
  final u2 = pickFlex(usedFlex, weekDates[5], 1);
  usedFlex.add(u2);
  supSeed++;

  // 3 أيام وحدة المشرف (السبت، الإثنين، الأربعاء) + 3 وحدات (الأحد، الثلاثاء، الخميس)
  // وحدة الإجازة الرسمية مش يوم السبت لأن السبت دايماً وحدة المشرف
  final weekUnits = [
    home, // السبت
    chosenExclusive, // الأحد
    home, // الإثنين
    u1, // الثلاثاء
    home, // الأربعاء
    u2, // الخميس
  ];

  // أيام مقفولة بقاعدة صريحة (متابعة/سبت/إجازة/تكليف): الموازنة ما تلمسهاش
  final locked = <int>{};
  for (var d = 0; d < 6; d++) {
    final dt = weekDates[d];
    // (ب) قاعدة مشرف: لو [جوكر] برة [وحدته] المشرف يروح وحدته (مش موجودة = ملغية)
    final fu = R.supFollowUnit;
    final mSt = R.supFollowJoker.trim().isEmpty
        ? ''
        : jokerStatusOn(R.supFollowJoker, dt);
    final mUnit = matchUnitKeyGlobal(mSt);
    final abisJokerOutOfAbis = R.supFollowJoker.trim().isNotEmpty &&
        (mSt == 'إجازة' || (mUnit != '' && mUnit != fu));
    final abisJokerCoveringInAbis = mSt == '$fu (تغطية)';
    // (ب)
    if (abisJokerOutOfAbis || abisJokerCoveringInAbis) {
      weekUnits[d] = fu;
      locked.add(d);
      continue;
    }
    // (ج)
    if (dt.weekday == DateTime.saturday &&
        weekUnits[d] == home &&
        R.saturdayAbisName.trim().isNotEmpty) {
      final saturdayPersonAbsent = isAbsentOn(R.saturdayAbisName, dt);
      if (!saturdayPersonAbsent) {
        weekUnits[d] = pickFlex({home, ...weekUnits}, dt, d + 2);
        locked.add(d);
      }
    }
  }

  // v8: المشرف نفسه إجازة ← «إجازة»، متكلف ← وحدة التكليف
  if (R.settings.smartTasks) {
    for (var d = 0; d < 6; d++) {
      final iso = formatDateIso(weekDates[d]);
      final own = records.where((r) =>
          r.date == iso && (sameShort(r.employeeName, supervisorName) || samePerson(r.employeeName, supervisorName)));
      final lv = own.where((r) => isLeaveType(r.type));
      if (lv.isNotEmpty) {
        weekUnits[d] = 'إجازة';
        locked.add(d);
        continue;
      }
      final tk = own.where((r) => r.type == 'تكليف' && r.unit.trim().isNotEmpty);
      if (tk.isNotEmpty) {
        weekUnits[d] = matchUnitKeyGlobal(tk.first.unit) ?? tk.first.unit.trim();
        locked.add(d);
      }
    }
  }

  // موازنة أخيرة: وحدة المشرف ٣ أيام بالظبط زي القاعدة. قواعد المتابعة/السبت/
  // الإجازة/التكليف ممكن تزوّدها أو تنقّصها، فنبدّل أيام مش مقفولة بدل ما
  // نكسر قاعدة صريحة. لو مستحيل (تعارض) نسيبها وننبّه في warnings.
  bool isHome(String u) => normalizeAr(u) == normalizeAr(home);
  int homeCount() => weekUnits.where(isHome).length;
  String? flexCandidate(int d) {
    final used = weekUnits.map(normalizeAr).toSet();
    final pool = <String>[
      if (!used.contains(normalizeAr(chosenExclusive))) chosenExclusive,
      ...flexPool,
      ...exclusiveAll,
    ];
    for (final cand in pool) {
      if (cand.trim().isEmpty || isHome(cand)) continue;
      if (used.contains(normalizeAr(cand))) continue;
      if (normalizeAr(cand) == normalizeAr(R.supAvoidUnit) &&
          !moharamOkOn(weekDates[d])) {
        continue;
      }
      return cand;
    }
    return null;
  }

  while (homeCount() > 3) {
    var moved = false;
    for (var d = 5; d >= 0; d--) {
      if (locked.contains(d) || !isHome(weekUnits[d])) continue;
      final cand = flexCandidate(d);
      if (cand == null) continue;
      weekUnits[d] = cand;
      moved = true;
      break;
    }
    if (!moved) break;
  }
  while (homeCount() < 3) {
    var moved = false;
    // نفضّل تحويل يوم مرن، وما نضحّيش بالوحدة المتعارضة الوحيدة إلا آخر حل
    for (final preferExclusive in [false, true]) {
      for (var d = 5; d >= 0 && !moved; d--) {
        if (locked.contains(d) || isHome(weekUnits[d])) continue;
        if (weekUnits[d] == 'إجازة' || weekUnits[d].trim().isEmpty) continue;
        final isEx = exclusiveAll
            .any((u) => normalizeAr(u) == normalizeAr(weekUnits[d]));
        if (isEx != preferExclusive) continue;
        weekUnits[d] = home;
        moved = true;
      }
      if (moved) break;
    }
    if (!moved) break;
  }

  final warnings = <String>[];
  if (homeCount() != 3) {
    warnings.add(
        'قاعدة المشرف: المطلوب 3 أيام في $home (الحالي: ${homeCount()} أيام) — القواعد متعارضة الأسبوع ده');
  }
  final foundEx = <String>{};
  for (final u in weekUnits) {
    for (final ex in exclusiveAll) {
      if (normalizeAr(u) == normalizeAr(ex)) foundEx.add(ex);
    }
  }
  if (foundEx.length > 1) {
    warnings.add('تعارض وحدات في نفس الأسبوع: (${foundEx.join(' + ')})');
  }
  if (R.supPortUnit.trim().isNotEmpty &&
      weekUnits.where(isPort).length + (portVisitedThisMonth ? 1 : 0) > 1) {
    warnings.add('تنبيه شهري: ${R.supPortUnit} أكتر من مرة هذا الشهر');
  }
  if (R.supAvoidJoker.trim().isNotEmpty) {
    for (var d = 0; d < 6; d++) {
      if (normalizeAr(weekUnits[d]) == normalizeAr(R.supAvoidUnit) &&
          !moharamOkOn(weekDates[d])) {
        warnings.add(
            'المشرف في ${R.supAvoidUnit} يوم ${weekdayName(weekDates[d])} و${R.supAvoidJoker} فيها');
      }
    }
  }

  final generated = List.generate(
    6,
    (d) => SupervisorMove(
      date: formatDateIso(addDays(weekStart, d)),
      supervisorName: supervisorName,
      unit: weekUnits[d],
      gov: supGov,
    ),
  );
  return SupervisorPlan(generated, supSeed, warnings);
}

// ==================== COMPANY SHEETS (القوالب) ====================
// الشيتات اللي بتروح الشركة: نفس القالب الأصلي بالظبط، بنملا الخانات بس.

/// شيت الجواكر للشركة — عدد الجواكر من الإعدادات (الافتراضي ٤ زي القالب).
List<int> buildCompanyJokersSheetBytes({
  required List<int> templateBytes,
  required DateTime weekStart,
  required Map<String, Map<String, String>> data,
  required List<String> sheetJokers,
  String gov = '',
  /// v8: جواكر زيادة بعد جواكر الشركة (شيت التشغيل). الشيت بيبدأ زي شيت الشركة بالظبط.
  List<String> extraJokers = const [],
  AppSettings? settings,
}) {
  final st = settings ?? appSettings;
  final names = sheetJokers.take(st.companyJokerCount).toList();
  final extras = extraJokers.where((x) => !names.any((n) => sameShort(n, x))).toList();
  final all = [...names, ...extras];
  final c = st.jokCols;
  final cNum = c['num']!, cDate = c['date']!, cGov = c['gov']!, cFirst = c['first']!;
  // الجواكر ورا بعض من أول عمود، ونعدّي أي عمود متاخد لحاجة تانية
  final taken = {cNum, cDate, cGov};
  final jCols = <int>[];
  for (var col = cFirst; jCols.length < all.length; col++) {
    if (!taken.contains(col)) jCols.add(col);
  }
  final Map<int, String> headerUpdates = {};
  for (int j = 0; j < all.length; j++) {
    final mode = j < names.length ? st.nameCompany : st.nameOps;
    // v7: شكل الاسم (الافتراضي أول اسمين زي القالب)
    headerUpdates[jCols[j]] = mode == 'two' ? all[j] : displayPersonName(all[j], mode);
  }

  final days = st.daysInSheet;
  final Map<int, Map<int, dynamic>> cellUpdates = {};
  for (int i = 0; i < days.length; i++) {
    final d = days[i];
    final dt = addDays(weekStart, d);
    final row = i + 2; // Excel 1-based: row 1 is header, row 2.. are days
    final rowMap = <int, dynamic>{
      cNum: i + 1,
      cDate: sheetDate(dt, st),
      cGov: gov,
    };
    for (int j = 0; j < all.length; j++) {
      rowMap[jCols[j]] = sheetCellText(data['$d']?[all[j]] ?? '', st);
    }
    cellUpdates[row] = rowMap;
  }
  final maxUsed = [cNum, cDate, cGov, ...jCols].reduce((a, b) => a > b ? a : b);
  // أيام أقل من القالب: نفضّي الصفوف الزيادة
  for (int row = days.length + 2; row <= 7; row++) {
    cellUpdates[row] = {for (var col = 1; col <= maxUsed; col++) col: ''};
  }
  final isDefault = extras.isEmpty &&
      names.length <= 4 &&
      cNum == 1 && cDate == 2 && cGov == 3 && cFirst == 4;

  return patchXlsxTemplateBytes(
    templateBytes,
    cellUpdates,
    headerUpdates: headerUpdates,
    minCols: isDefault ? names.length + 3 : maxUsed,
    minRows: 7,
    extendWidths: !isDefault,
  );
}

/// v8: شيت التشغيل — بيبدأ زي شيت الجواكر للشركة بالظبط (نفس الهيدر والأعمدة والترتيب والخانات)،
/// وبعد جواكر الشركة بيتضاف الجوكر المؤقت وباقي الجواكر الظاهرين في الجدول.
List<int> buildOperationalSheetBytes({
  required List<int> templateBytes,
  required DateTime weekStart,
  required Map<String, Map<String, String>> data,
  required List<String> shownJokers,
  required TeamRules rules,
  List<String> tempJokers = const [],
  String gov = '',
  AppSettings? settings,
}) {
  final company = companySheetJokers(shownJokers, rules, tempJokers: tempJokers);
  final extras = shownJokers.where((n) => !company.any((c) => sameShort(c, n))).toList();
  return buildCompanyJokersSheetBytes(
    templateBytes: templateBytes,
    weekStart: weekStart,
    data: data,
    sheetJokers: company,
    extraJokers: extras,
    gov: gov,
    settings: settings,
  );
}

/// شيت المشرف للشركة — مشرف واحد، نفس القالب.
List<int> buildSupervisorSheetBytes({
  required List<int> templateBytes,
  required DateTime weekStart,
  required List<SupervisorMove> list,
  AppSettings? settings,
}) {
  final st = settings ?? appSettings;
  final c = st.supCols;
  final days = st.daysInSheet.where((d) => d < list.length || d == 6).toList();
  final Map<int, Map<int, dynamic>> cellUpdates = {};
  for (int i = 0; i < days.length; i++) {
    final d = days[i];
    final dt = addDays(weekStart, d);
    final row = i + 2;
    final m = d < list.length ? list[d] : null;
    cellUpdates[row] = {
      c['num']!: i + 1,
      c['date']!: sheetDate(dt, st),
      c['name']!: m == null ? '' : displayPersonName(m.supervisorName, st.nameSup),
      c['unit']!: m == null ? '' : sheetCellText(m.unit, st),
      c['gov']!: m?.gov ?? '',
    };
  }
  final maxUsed = c.values.reduce((a, b) => a > b ? a : b);
  for (int row = days.length + 2; row <= list.length + 1; row++) {
    cellUpdates[row] = {for (var col = 1; col <= maxUsed; col++) col: ''};
  }
  final isDefault = maxUsed == 5;
  return patchXlsxTemplateBytes(
    templateBytes,
    cellUpdates,
    minCols: maxUsed,
    minRows: (days.length > list.length ? days.length : list.length) + 1,
    extendWidths: !isDefault,
  );
}

/// شيت ManPower — نفس أعمدة القالب، بنملا بس:
/// اعتيادي، عارضة، غياب، مرضي، جزاء إداري وسبب الجزاء.
/// (التأخير وجزاءات التأخير والملاحظات بتفضل فاضية — ليها تطبيق الشركة)
List<int> buildManPowerBytes({
  required List<int> templateBytes,
  required List<Employee> employees,
  required List<DailyRecord> periodRecords,
  /// v7: صفوف جاهزة (ترتيب + اللي اتمسحوا + اللي من برّه + اليدوي). null = التيم زي v6.
  List<ManPowerRow>? rows,
  AppSettings? settings,
}) {
  final s = settings ?? appSettings;
  final list = rows ??
      employees
          .map((e) => ManPowerRow(
              id: e.id, name: e.name, unit: e.unit, gov: e.gov, role: e.role))
          .toList();
  final lateCol = s.mpTypeCols.values.contains(9);
  final Map<int, Map<int, dynamic>> cellUpdates = {};
  for (int i = 0; i < list.length; i++) {
    final row = list[i];
    final (cols, reasons) = manPowerCounts(row, periodRecords, s);
    cellUpdates[i + 2] = {
      1: i + 1,
      2: s.nameMp == 'full' ? row.name : formatPersonName(row.name, s.nameMp),
      3: manPowerUnitCell(row),
      4: row.gov,
      5: cols[5] ?? 0,
      6: cols[6] ?? 0,
      7: cols[7] ?? 0,
      8: cols[8] ?? 0,
      9: lateCol ? (cols[9] ?? 0) : '',
      10: '',
      11: cols[11] ?? 0,
      12: reasons,
      13: '',
    };
  }
  // v8: أعمدة البيانات (الرقم/الاسم/الوحدة/المحافظة/السبب) قابلة للتحريك
  final mc = s.mpCols;
  final moved = !(mc['num'] == 1 && mc['name'] == 2 && mc['unit'] == 3 && mc['gov'] == 4 && mc['reasons'] == 12);
  var maxCol = 13;
  if (moved) {
    final remap = {1: mc['num']!, 2: mc['name']!, 3: mc['unit']!, 4: mc['gov']!, 12: mc['reasons']!};
    for (final k in cellUpdates.keys.toList()) {
      final old = cellUpdates[k]!;
      final out = <int, dynamic>{};
      old.forEach((c, v) {
        if (!remap.containsKey(c) && !remap.values.contains(c)) out[c] = v;
      });
      for (final c in remap.keys) {
        if (!remap.values.contains(c)) out[c] = '';
      }
      remap.forEach((from, to) => out[to] = old[from]);
      cellUpdates[k] = out;
    }
    for (final v in remap.values) {
      if (v > maxCol) maxCol = v;
    }
  }
  return patchXlsxTemplateBytes(
    templateBytes,
    cellUpdates,
    minCols: maxCol,
    minRows: list.length + 1,
    extendWidths: maxCol > 13,
  );
}


// ==================== BACKUPS (النسخ الاحتياطي) ====================
// كل تحديث للتطبيق = مسح وتسطيب من جديد = البيانات اللي جوه التطبيق بتتمسح.
// عشان كده بنحفظ نسخة تلقائية في فولدر «A2R Team/Backups» على الموبايل نفسه،
// والفولدر ده بيفضل موجود بعد مسح التطبيق.

const String kBackupsFolder = 'Backups';
const String kAutoPrefix = 'A2R_Team_Auto_';
const String kBeforeRestorePrefix = 'A2R_Team_BeforeRestore_';
const String kManualBackupName = 'A2R_Team_Backup.json';
const int kKeepAutoBackups = 14;
const int kKeepSafetyBackups = 5;
// v20: نسخة قبل تسطيب أي تحديث (نحتفظ بآخر ٣)
const String kBeforeUpdatePrefix = 'A2R_Team_BeforeUpdate_';
const int kKeepUpdateBackups = 3;
// v20: غير الـ١٤ يوم: نسخة لكل أسبوع (آخر ٨ أسابيع) ونسخة لكل شهر (آخر ١٢ شهر)
const int kKeepWeeklyBackups = 8;
const int kKeepMonthlyBackups = 12;

/// v20: لو بيانات التطبيق نفسها متقريتش صح وقت الفتح، النسخة التلقائية بتقف
/// عشان متكتبش فوق نسخة النهارده السليمة.
bool autoBackupBlocked = false;

/// رقم مميز لكل تسطيبة — عشان نسخة النهارده من التسطيبة القديمة متتمسحش
/// لو التطبيق اتسطّب من جديد في نفس اليوم.
String currentInstallId = '';

/// شكل ملف النسخة الاحتياطية — نفس المفاتيح القديمة (متوافق في الاتجاهين)
/// + savedAt و rules (النسخة القديمة من التطبيق بتتجاهلهم عادي).
Map<String, dynamic> buildBackupPayload({
  required bool rotationSwapped,
  String rotationAnchor = '',
  required int supSeed,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required Map<String, List<SupervisorMove>> weeklySupervisors,
  required TeamRules rules,
}) =>
    {
      'rotationSwapped': rotationSwapped,
      'rotationAnchorWeek': rotationAnchor,
      'supSeed': supSeed,
      'employees': employees.map((e) => e.toJson()).toList(),
      'records': records.map((e) => e.toJson()).toList(),
      'weeklyJokers': weeklyJokers,
      'weeklySupervisors': weeklySupervisors
          .map((k, v) => MapEntry(k, v.map((e) => e.toJson()).toList())),
      'rules': rules.toJson(),
      'savedAt': DateTime.now().toIso8601String(),
      'app': 'A2R Team',
      'appVersion': kAppVersion,
      'installId': currentInstallId,
    };

class BackupInfo {
  final File file;
  final DateTime when;
  final int employees;
  final int records;
  final String kind; // تلقائي | يدوي | قبل الاسترجاع
  BackupInfo(this.file, this.when, this.employees, this.records, this.kind);

  String get label =>
      '$kind • ${weekdayName(when)} ${formatArabicDate(when)} ${when.hour.toString().padLeft(2, '0')}:${when.minute.toString().padLeft(2, '0')}';
}

/// هل التطبيق يقدر يكتب في فولدر الموبايل المشترك؟ (لازم عشان النسخة تفضل بعد المسح)
Future<bool> hasSharedStorageAccess() async {
  if (!Platform.isAndroid) return true;
  try {
    if (await Permission.manageExternalStorage.isGranted) return true;
    if (await Permission.storage.isGranted) {
      // أندرويد 10 وأقدم: صلاحية التخزين العادية كفاية — نتأكد بالكتابة
      final d = Directory('/storage/emulated/0/A2R Team');
      if (!await d.exists()) await d.create(recursive: true);
      final t = File('${d.path}/.a2r_write_test');
      await t.writeAsString('ok');
      await t.delete();
      return true;
    }
  } catch (_) {}
  return false;
}

Future<Directory> getBackupsDirectory({bool requestPermissions = false}) async {
  final dir = await getA2RDirectory(requestPermissions: requestPermissions);
  final b = Directory('${dir.path}/$kBackupsFolder');
  if (!await b.exists()) await b.create(recursive: true);
  return b;
}

Future<BackupInfo?> readBackupInfo(File f) async {
  try {
    final raw = jsonDecode(await f.readAsString());
    if (raw is! Map<String, dynamic>) return null;
    final name = f.uri.pathSegments.last;
    if (raw['employees'] is! List) return null; // مش نسخة A2R Team
    final inA2R = f.path.contains('/$kBackupsFolder/') ||
        name == kManualBackupName;
    final kind = !inA2R
        ? 'ملف ($name)'
        : name.startsWith(kAutoPrefix)
            ? 'تلقائي'
            : name.startsWith(kBeforeRestorePrefix)
                ? 'قبل الاسترجاع'
                : name.startsWith(kBeforeUpdatePrefix)
                    ? 'قبل التحديث'
                    : 'يدوي';
    final saved = DateTime.tryParse('${raw['savedAt'] ?? ''}') ??
        (await f.lastModified());
    return BackupInfo(
      f,
      saved,
      (raw['employees'] as List?)?.length ?? 0,
      (raw['records'] as List?)?.length ?? 0,
      kind,
    );
  } catch (_) {
    return null;
  }
}

/// كل النسخ الموجودة (التلقائية + اليدوية + نسخ الأمان)، الأحدث الأول.
Future<List<BackupInfo>> listAllBackups() async {
  final out = <BackupInfo>[];
  try {
    final dir = await getA2RDirectory(requestPermissions: false);
    final manual = File('${dir.path}/$kManualBackupName');
    if (await manual.exists()) {
      final i = await readBackupInfo(manual);
      if (i != null) out.add(i);
    }
    final b = Directory('${dir.path}/$kBackupsFolder');
    if (await b.exists()) {
      await for (final e in b.list()) {
        if (e is File && e.path.toLowerCase().endsWith('.json')) {
          final i = await readBackupInfo(e);
          if (i != null) out.add(i);
        }
      }
    }
  } catch (_) {}
  // نسخ اتنقلت بإيدك أو اتبعتت على واتساب: Download + مستندات واتساب
  final seen = out.map((e) => e.file.path).toSet();
  for (final p in await extraSearchFolders()) {
    try {
      final d = Directory(p);
      if (!await d.exists()) continue;
      await for (final e in d.list()) {
        if (e is! File) continue;
        final n = e.uri.pathSegments.last;
        if (!n.toLowerCase().endsWith('.json') ||
            !n.toLowerCase().contains('a2r')) {
          continue;
        }
        if (seen.contains(e.path)) continue;
        final i = await readBackupInfo(e);
        if (i != null) {
          out.add(i);
          seen.add(e.path);
        }
      }
    } catch (_) {}
  }
  out.sort((a, b) => b.when.compareTo(a.when));
  return out;
}

/// v7: الفولدرات الإضافية + مستندات واتساب في شكل «الحسابات» الجديد
/// (…/WhatsApp/accounts/<رقم>/Media/WhatsApp Documents) وواتساب بيزنس.
Future<List<String>> extraSearchFolders() async {
  final out = <String>[...kExtraBackupFolders];
  void add(String p) {
    if (!out.contains(p)) out.add(p);
  }

  const media = '/storage/emulated/0/Android/media';
  for (final pkg in ['com.whatsapp', 'com.whatsapp.w4b']) {
    final app = pkg == 'com.whatsapp' ? 'WhatsApp' : 'WhatsApp Business';
    final docs = '$app Documents';
    for (final base in ['$media/$pkg/$app/Media/$docs']) {
      add(base);
      add('$base/Sent');
      add('$base/Private');
    }
    try {
      final acc = Directory('$media/$pkg/$app/accounts');
      if (await acc.exists()) {
        await for (final e in acc.list()) {
          if (e is! Directory) continue;
          final base = '${e.path}/Media/$docs';
          add(base);
          add('$base/Sent');
          add('$base/Private');
        }
      }
    } catch (_) {}
  }
  return out;
}

/// فولدرات إضافية بندوّر فيها على ملف نسخة (A2R*.json) لو اتنقل بإيدك.
const List<String> kExtraBackupFolders = [
  '/storage/emulated/0/Download',
  '/storage/emulated/0/Documents',
  '/storage/emulated/0/Android/media/com.whatsapp/WhatsApp/Media/WhatsApp Documents',
  '/storage/emulated/0/Android/media/com.whatsapp/WhatsApp/Media/WhatsApp Documents/Sent',
  '/storage/emulated/0/WhatsApp/Media/WhatsApp Documents',
];

Future<void> _pruneBackups(Directory b, String prefix, int keep) async {
  final files = <File>[];
  await for (final e in b.list()) {
    if (e is File && e.uri.pathSegments.last.startsWith(prefix)) files.add(e);
  }
  files.sort((x, y) => y.path.compareTo(x.path)); // الاسم فيه التاريخ
  for (final f in files.skip(keep)) {
    try {
      await f.delete();
    } catch (_) {}
  }
}

/// v20: التاريخ اللي في اسم النسخة التلقائية (A2R_Team_Auto_2026-12-09.json أو …_old….json).
DateTime? autoBackupDateOf(String name) {
  if (!name.startsWith(kAutoPrefix)) return null;
  final rest = name.substring(kAutoPrefix.length);
  if (rest.length < 10) return null;
  final d = DateTime.tryParse(rest.substring(0, 10));
  return d == null ? null : DateTime(d.year, d.month, d.day);
}

/// v20: أسامي النسخ التلقائية اللي تتمسح: بنسيب أحدث [keepDaily] يوم،
/// وبعدهم أحدث نسخة في كل أسبوع (آخر [weeks] أسبوع) وأحدث نسخة في كل شهر (آخر [months] شهر).
/// أي ملف تاريخه مش مفهوم مبيتمسحش.
Set<String> autoBackupsToDelete(List<String> names, int keepDaily, DateTime now,
    {int weeks = kKeepWeeklyBackups, int months = kKeepMonthlyBackups}) {
  final dated = <String, DateTime>{};
  for (final n in names) {
    final d = autoBackupDateOf(n);
    if (d != null) dated[n] = d;
  }
  final sorted = dated.keys.toList()..sort((a, b) => b.compareTo(a)); // الأحدث الأول
  final keep = <String>{};
  // أحدث keepDaily يوم (بالأيام مش بالملفات — ملفات «_old» لنفس اليوم بتفضل معاه)
  final days = <String>[];
  for (final n in sorted) {
    final k = formatDateIso(dated[n]!);
    if (!days.contains(k)) days.add(k);
  }
  final keepDays = days.take(keepDaily).toSet();
  for (final n in sorted) {
    if (keepDays.contains(formatDateIso(dated[n]!))) keep.add(n);
  }
  final today = DateTime(now.year, now.month, now.day);
  final thisSat = getNearestSaturday(today);
  final seenWeeks = <String>{}, seenMonths = <String>{};
  for (final n in sorted) {
    final d = dated[n]!;
    final wk = formatDateIso(getNearestSaturday(d));
    final weeksAgo = daysBetween(getNearestSaturday(d), thisSat) ~/ 7;
    if (weeksAgo < weeks && seenWeeks.add(wk)) keep.add(n);
    final mk = '${d.year}-${d.month}';
    final monthsAgo = (today.year - d.year) * 12 + today.month - d.month;
    if (monthsAgo < months && seenMonths.add(mk)) keep.add(n);
  }
  return dated.keys.where((n) => !keep.contains(n)).toSet();
}

Future<void> _pruneAutoBackups(Directory b, int keepDaily) async {
  final files = <String, File>{};
  await for (final e in b.list()) {
    if (e is File) {
      final n = e.uri.pathSegments.last;
      if (n.startsWith(kAutoPrefix) && n.endsWith('.json')) files[n] = e;
    }
  }
  for (final n in autoBackupsToDelete(files.keys.toList(), keepDaily, DateTime.now())) {
    try {
      await files[n]!.delete();
    } catch (_) {}
  }
}

/// v20: كتابة النسخ واحدة ورا التانية (التايمر + الخروج من التطبيق ممكن ييجوا مع بعض).
Future<void> _backupChain = Future<void>.value();
Future<T> serialBackup<T>(Future<T> Function() job) {
  final c = Completer<T>();
  _backupChain = _backupChain.then((_) async {
    try {
      c.complete(await job());
    } catch (e, st) {
      c.completeError(e, st);
    }
  });
  return c.future;
}

/// نسخة تلقائية واحدة لكل يوم (بتتحدث طول اليوم)، ونحتفظ بآخر ١٤ يوم
/// + v20: نسخة لكل أسبوع ونسخة لكل شهر.
Future<File?> writeAutoBackup(Map<String, dynamic> payload) {
  if (autoBackupBlocked) return Future<File?>.value(null);
  return serialBackup(() => _writeAutoBackupNow(payload));
}

Future<File?> _writeAutoBackupNow(Map<String, dynamic> payload) async {
  try {
    final b = await getBackupsDirectory();
    final f = File('${b.path}/$kAutoPrefix${formatDateIso(DateTime.now())}.json');
    if (await f.exists()) {
      try {
        final old = jsonDecode(await f.readAsString());
        final oldId = old is Map ? '${old['installId'] ?? ''}' : '';
        if (oldId != currentInstallId) {
          // نسخة من تسطيبة تانية (قبل المسح) — نسيبها باسم تاني
          final n = DateTime.now();
          await f.rename(
              '${b.path}/$kAutoPrefix${formatDateIso(n)}_old${n.hour}${n.minute}${n.second}.json');
        }
      } catch (_) {}
    }
    final tmp = File('${f.path}.tmp');
    await tmp.writeAsString(jsonEncode(payload), flush: true);
    // v20: نتأكد إن الملف المؤقت سليم قبل ما يتحط مكان نسخة النهارده
    jsonDecode(await tmp.readAsString());
    if (await f.exists()) await f.delete();
    await tmp.rename(f.path);
    await _pruneAutoBackups(b, appSettings.keepAuto);
    return f;
  } catch (_) {
    return null;
  }
}

Future<File?> writeSafetyBackup(Map<String, dynamic> payload) =>
    serialBackup(() => _writeSafetyBackupNow(payload));

Future<File?> _writeSafetyBackupNow(Map<String, dynamic> payload) async {
  try {
    final b = await getBackupsDirectory();
    final n = DateTime.now();
    final stamp =
        '${formatDateIso(n)}_${n.hour.toString().padLeft(2, '0')}${n.minute.toString().padLeft(2, '0')}${n.second.toString().padLeft(2, '0')}';
    final f = File('${b.path}/$kBeforeRestorePrefix$stamp.json');
    await f.writeAsString(jsonEncode(payload), flush: true);
    await _pruneBackups(b, kBeforeRestorePrefix, kKeepSafetyBackups);
    return f;
  } catch (_) {
    return null;
  }
}

/// v20: نسخة قبل تسطيب التحديث — نقطة رجوع سليمة لو النسخة الجديدة قرت البيانات غلط.
Future<File?> writeBeforeUpdateBackup(Map<String, dynamic> payload, String toVersion) =>
    serialBackup(() async {
      try {
        final b = await getBackupsDirectory();
        final n = DateTime.now();
        final v = toVersion.replaceAll(RegExp(r'[^0-9A-Za-z.]'), '');
        final stamp =
            '${formatDateIso(n)}_${n.hour.toString().padLeft(2, '0')}${n.minute.toString().padLeft(2, '0')}';
        final f = File('${b.path}/$kBeforeUpdatePrefix${stamp}_$v.json');
        final tmp = File('${f.path}.tmp');
        await tmp.writeAsString(jsonEncode(payload), flush: true);
        await tmp.rename(f.path);
        await _pruneBackups(b, kBeforeUpdatePrefix, kKeepUpdateBackups);
        return f;
      } catch (_) {
        return null;
      }
    });

/// v20: ملخص النسخ للإعدادات: «آخر نسخة النهارده 14:02 — 14 نسخة».
class BackupHealth {
  final DateTime? last;
  final int count;
  const BackupHealth(this.last, this.count);
}

Future<BackupHealth> readBackupHealth() async {
  try {
    final b = await getBackupsDirectory();
    DateTime? last;
    var count = 0;
    await for (final e in b.list()) {
      if (e is! File) continue;
      final n = e.uri.pathSegments.last;
      if (!n.endsWith('.json') || !n.startsWith('A2R_Team_')) continue;
      count++;
      final m = await e.lastModified();
      if (last == null || m.isAfter(last)) last = m;
    }
    return BackupHealth(last, count);
  } catch (_) {
    return const BackupHealth(null, 0);
  }
}

String backupHealthLabel(BackupHealth h, DateTime now) {
  if (h.last == null || h.count == 0) return 'لسه مفيش نسخ احتياطية';
  final l = h.last!;
  final hm = '${l.hour.toString().padLeft(2, '0')}:${l.minute.toString().padLeft(2, '0')}';
  final dd = daysBetween(l, now);
  final when = dd == 0
      ? 'النهارده $hm'
      : dd == 1
          ? 'امبارح $hm'
          : '${weekdayName(l)} ${formatArabicDate(l)} $hm';
  return 'آخر نسخة $when — ${h.count} نسخة';
}

/// v20: الاسترجاع كله أو مفيش: بنقرا النسخة كلها الأول، ولو أي جزء فيها بايظ
/// بنرمي استثناء ومفيش أي حاجة في التطبيق بتتغير.
class ParsedBackup {
  final bool? rotationSwapped;
  final String? rotationAnchorWeek;
  final int? supSeed;
  final List<Employee>? employees;
  final List<DailyRecord>? records;
  final Map<String, Map<String, Map<String, String>>>? weeklyJokers;
  final Map<String, List<SupervisorMove>>? weeklySupervisors;
  final TeamRules? rules;
  ParsedBackup(this.rotationSwapped, this.supSeed, this.employees, this.records,
      this.weeklyJokers, this.weeklySupervisors, this.rules,
      [this.rotationAnchorWeek]);
}

ParsedBackup parseBackupPayload(Map<String, dynamic> raw) {
  return ParsedBackup(
    raw['rotationSwapped'] != null ? raw['rotationSwapped'] == true : null,
    raw['supSeed'] is int ? raw['supSeed'] as int : null,
    raw['employees'] != null
        ? (raw['employees'] as List).map((e) => Employee.fromJson(e)).toList()
        : null,
    raw['records'] != null
        ? (raw['records'] as List).map((e) => DailyRecord.fromJson(e)).toList()
        : null,
    raw['weeklyJokers'] != null ? parseWeeklyJokers(raw['weeklyJokers']) : null,
    raw['weeklySupervisors'] != null
        ? parseWeeklySupervisors(raw['weeklySupervisors'])
        : null,
    raw['rules'] is Map<String, dynamic>
        ? TeamRules.fromJson(raw['rules'] as Map<String, dynamic>)
        : null,
    raw['rotationAnchorWeek']?.toString(),
  );
}

/// v8: علامات الخانات اللي اتعدلت بإيدك في جدول الأسبوع («يوم|اسم» → "1").
/// بتتحفظ جوه الأسبوع نفسه (وفي النسخة الاحتياطية)، والشيتات بتقرا الأيام 0..5 بس فمبتتأثرش.
const String kManualKey = '_manual';

Set<String> manualCellsOf(Map<String, Map<String, String>>? week) =>
    (week?[kManualKey] ?? const <String, String>{}).keys.toSet();

void markManualCell(Map<String, Map<String, String>> week, int day, String name) {
  (week[kManualKey] ??= <String, String>{})['$day|$name'] = '1';
}

/// التوليد الجديد + الخانات اليدوية من الأسبوع المحفوظ زي ما هي (keepManual) — وإلا التوليد كله.
Map<String, Map<String, String>> mergeWeekKeepingManual(
    Map<String, Map<String, String>>? saved, Map<String, Map<String, String>> generated,
    {bool keepManual = true, Iterable<int>? onlyDays}) {
  final out = <String, Map<String, String>>{};
  for (var d = 0; d < 6; d++) {
    final regen = onlyDays == null || onlyDays.contains(d);
    out['$d'] = Map<String, String>.from(
        (regen ? generated['$d'] : (saved?['$d'] ?? generated['$d'])) ?? const <String, String>{});
  }
  final marks = keepManual ? manualCellsOf(saved) : <String>{};
  for (final m in marks) {
    final i = m.indexOf('|');
    if (i < 0) continue;
    final d = m.substring(0, i), name = m.substring(i + 1);
    final v = saved?[d]?[name];
    if (v != null && out[d] != null) out[d]![name] = v;
  }
  if (marks.isNotEmpty) out[kManualKey] = {for (final m in marks) m: '1'};
  return out;
}

Map<String, Map<String, Map<String, String>>> parseWeeklyJokers(dynamic raw) {
  final m = raw as Map<String, dynamic>;
  return m.map((wk, days) => MapEntry(
        wk,
        (days as Map<String, dynamic>).map((d, mp) => MapEntry(
              d,
              (mp as Map<String, dynamic>)
                  .map((k, v) => MapEntry(k, v.toString())),
            )),
      ));
}

Map<String, List<SupervisorMove>> parseWeeklySupervisors(dynamic raw) {
  final m = raw as Map<String, dynamic>;
  return m.map((wk, list) => MapEntry(
        wk,
        (list as List).map((e) => SupervisorMove.fromJson(e)).toList(),
      ));
}

// ==================== MAIN SCREEN ====================

class MainHomeScreen extends StatefulWidget {
  const MainHomeScreen({super.key});

  @override
  State<MainHomeScreen> createState() => _MainHomeScreenState();
}

class _MainHomeScreenState extends State<MainHomeScreen>
    with WidgetsBindingObserver {
  int _tabIndex = 0;
  final GlobalKey<_DailyTabState> _dailyKey = GlobalKey<_DailyTabState>(); // v17
  List<Employee> employees = [];
  List<DailyRecord> records = [];
  Map<String, Map<String, Map<String, String>>> weeklyJokers = {};
  Map<String, List<SupervisorMove>> weeklySupervisors = {};
  bool rotationSwapped = false;
  int supSmartSeed = 0;
  bool loading = true;
  bool storageOk = true;
  bool _freshInstall = false;
  Timer? _backupTimer;
  bool _backupPending = false;
  // v20: المفاتيح اللي متقريتش صح وقت الفتح (المفتاح ← النص زي ما هو)
  final Map<String, String> _badKeys = {};

  @override
  void initState() {
    super.initState();
    WidgetsBinding.instance.addObserver(this);
    // v20: نسخة احتياطية قبل تسطيب أي تحديث
    updBeforeInstall = (ver) async {
      if (loading || autoBackupBlocked) return;
      if (employees.isEmpty && records.isEmpty) return;
      await writeBeforeUpdateBackup(_payload(), ver);
    };
    _initData();
  }

  @override
  void dispose() {
    WidgetsBinding.instance.removeObserver(this);
    _backupTimer?.cancel();
    super.dispose();
  }

  @override
  void didChangeAppLifecycleState(AppLifecycleState state) {
    // لو التطبيق اتقفل أو راح في الخلفية: نكتب النسخة المتأخرة فوراً
    if (state == AppLifecycleState.paused ||
        state == AppLifecycleState.detached) {
      if (_backupPending) _runAutoBackup();
    }
    if (state == AppLifecycleState.resumed) _refreshStorageStatus();
    // التحديث: لما يرجع من الخلفية (مرة كل ~6 ساعات بالكتير)
    if (state == AppLifecycleState.resumed && !loading) {
      unawaited(updAutoCheck(context));
    }
  }

  Map<String, dynamic> _payload() => buildBackupPayload(
        rotationSwapped: rotationSwapped,
        rotationAnchor: rotationAnchorWeek,
        supSeed: supSmartSeed,
        employees: employees,
        records: records,
        weeklyJokers: weeklyJokers,
        weeklySupervisors: weeklySupervisors,
        rules: currentRules,
      );

  /// نسخة احتياطية أوتوماتيك فورًا مجرد الإضافة أو التغيير (من غير تأجيل).
  /// الكتابة نفسها بالترتيب (serialBackup) فالتعديلات المتتالية ما تتعارضش.
  void _scheduleAutoBackup() {
    _backupPending = true;
    _backupTimer?.cancel();
    unawaited(_runAutoBackup());
  }

  Future<void> _runAutoBackup() async {
    _backupTimer?.cancel();
    _backupPending = false;
    if (autoBackupBlocked) return; // v20: البيانات متقريتش صح — مانكتبش فوق النسخة السليمة
    if (employees.isEmpty && records.isEmpty) return;
    await writeAutoBackup(_payload());
  }

  /// v20: جزء من بيانات التطبيق متقراش صح → رسالة واضحة + استرجاع آخر نسخة.
  Future<void> _warnCorruptData() async {
    if (!mounted) return;
    const labels = {
      'a2r_employees': 'التيم',
      'a2r_records': 'السجلات',
      'a2r_weekly_jokers': 'جداول الجواكر',
      'a2r_weekly_supervisors': 'جداول المشرف',
      'a2r_rules': 'القواعد',
    };
    final what = _badKeys.keys.map((k) => labels[k] ?? k).join('، ');
    final go = await showDialog<bool>(
      context: context,
      barrierDismissible: false,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('في بيانات متقريتش صح',
            style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
        content: Text(
            'الجزء ده من بيانات التطبيق متقراش: $what.\n\n'
            'وقفنا النسخة الاحتياطية التلقائية عشان متكتبش فوق آخر نسخة سليمة. '
            'رجّع آخر نسخة احتياطية عشان البيانات ترجع كاملة.'),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('بعدين')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, true),
              child: const Text('رجّع نسخة')),
        ],
      ),
    );
    if (go == true) await _pickAndRestore();
  }

  Future<void> _refreshStorageStatus() async {
    final ok = await hasSharedStorageAccess();
    if (mounted && ok != storageOk) setState(() => storageOk = ok);
  }

  /// طلب إذن الملفات مع شرح بالعربي — من غيره النسخة الاحتياطية بتتمسح مع التطبيق.
  Future<bool> _askStoragePermission() async {
    if (!Platform.isAndroid) return true;
    if (await hasSharedStorageAccess()) {
      if (mounted) setState(() => storageOk = true);
      return true;
    }
    if (!mounted) return false;
    final go = await showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('إذن الوصول للملفات',
            style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
        content: const Text(
            'التطبيق بيحفظ نسخة احتياطية كل يوم في فولدر «A2R Team» على الموبايل.\n\n'
            'عشان النسخة دي تفضل موجودة لما تمسح التطبيق وتنزّل التحديث الجديد، '
            'ولما ترجع تقرأها تاني، لازم تسمح للتطبيق بالوصول لكل الملفات.\n\n'
            'هيفتحلك الإعدادات: فعّل «السماح بإدارة كل الملفات» وارجع للتطبيق.'),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('لاحقًا')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, true),
              child: const Text('اسمح')),
        ],
      ),
    );
    if (go != true) return false;
    try {
      await Permission.storage.request();
      await Permission.manageExternalStorage.request();
    } catch (_) {}
    final ok = await hasSharedStorageAccess();
    if (mounted) setState(() => storageOk = ok);
    if (ok) _scheduleAutoBackup();
    return ok;
  }

  List<String> get activeJokerNames {
    final selected = employees.where((e) => e.showInJokerTable).toList();
    if (selected.isNotEmpty) {
      final basic = selected
          .where((e) => !normalizeAr(e.unit).contains('تناوب'))
          .map((e) => shortName(e.name))
          .toList();
      final rotation = selected
          .where((e) => normalizeAr(e.unit).contains('تناوب'))
          .map((e) => shortName(e.name))
          .toList();
      return [...basic, ...rotation];
    }
    // محدش متعلّم «في جدول الجواكر» ← كل اللي دورهم جوكر
    return employees
        .where((e) => isJokerRole(e.role))
        .map((e) => shortName(e.name))
        .toList();
  }

  String get activeSupervisorName {
    final sup = employees.where((e) => e.role == 'مشرف');
    return sup.isNotEmpty ? shortName(sup.first.name) : '';
  }

  Future<void> _initData() async {
    final prefs = await SharedPreferences.getInstance();
    final empStr = prefs.getString('a2r_employees');
    final recStr = prefs.getString('a2r_records');
    final jkrStr = prefs.getString('a2r_weekly_jokers');
    final supStr = prefs.getString('a2r_weekly_supervisors');
    rotationSwapped = prefs.getBool('a2r_rotation') ?? false;
    rotationAnchorWeek = prefs.getString('a2r_rotation_anchor') ?? '';
    supSmartSeed = prefs.getInt('a2r_sup_seed') ?? 0;
    _freshInstall = empStr == null && recStr == null;
    currentInstallId = prefs.getString('a2r_install_id') ?? '';
    if (currentInstallId.isEmpty) {
      currentInstallId = DateTime.now().microsecondsSinceEpoch.toString();
      await prefs.setString('a2r_install_id', currentInstallId);
    }
    final rulesStr = prefs.getString('a2r_rules');
    _badKeys.clear();
    if (rulesStr != null) {
      try {
        currentRules = TeamRules.fromJson(
            jsonDecode(rulesStr) as Map<String, dynamic>);
      } catch (_) {
        currentRules = TeamRules();
        _badKeys['a2r_rules'] = rulesStr;
      }
    } else {
      currentRules = TeamRules();
    }
    if (rotationAnchorWeek.isEmpty) {
      // أول مرة بعد التحديث: الوضع الحالي هو وضع الأسبوع اللي التبويب بيفتح
      // عليه (اللي أحمد ظبطه)، ومن الأسبوع اللي بعده يقلب أوتوماتيك.
      final base = appSettings.weekOpens == 'current'
          ? getNearestSaturday(DateTime.now())
          : upcomingWeekStart(DateTime.now());
      rotationAnchorWeek = formatDateIso(base);
      await prefs.setString('a2r_rotation_anchor', rotationAnchorWeek);
    }

    if (empStr != null) {
      // v12: مفتاح اتلف (حفظ اتقطع مثلاً) ما يقفلش التطبيق — نرجع للافتراضي
      // والنسخة الاحتياطية التلقائية بترجّع البيانات من شاشة النسخ.
      try {
        final list = jsonDecode(empStr) as List;
        employees = list.map((e) => Employee.fromJson(e)).toList();
      } catch (_) {
        employees = _defaultTeam();
        _badKeys['a2r_employees'] = empStr;
      }
    } else {
      employees = _defaultTeam();
    }
    // v6: القواعد القديمة (قبل v6) بتتكمّل وحداتها من بيانات التيم، والوحدات بتتبني من البيانات
    currentRules.completeLegacyUnits(employees);
    ensureUnits(currentRules, employees);

    if (recStr != null) {
      try {
        final list = jsonDecode(recStr) as List;
        records = list.map((e) => DailyRecord.fromJson(e)).toList();
      } catch (_) {
        records = <DailyRecord>[];
        _badKeys['a2r_records'] = recStr;
      }
    }

    if (jkrStr != null) {
      try {
        final raw = jsonDecode(jkrStr) as Map<String, dynamic>;
        weeklyJokers = raw.map((wk, days) => MapEntry(
              wk,
              (days as Map<String, dynamic>).map((d, mp) => MapEntry(
                    d,
                    (mp as Map<String, dynamic>)
                        .map((k, v) => MapEntry(k, v.toString())),
                  )),
            ));
      } catch (_) {
        weeklyJokers = {};
        _badKeys['a2r_weekly_jokers'] = jkrStr;
      }
    }

    if (supStr != null) {
      try {
        final raw = jsonDecode(supStr) as Map<String, dynamic>;
        weeklySupervisors = raw.map((wk, list) => MapEntry(
              wk,
              (list as List).map((e) => SupervisorMove.fromJson(e)).toList(),
            ));
      } catch (_) {
        weeklySupervisors = {};
        _badKeys['a2r_weekly_supervisors'] = supStr;
      }
    }

    // v20: جزء من البيانات متقراش صح → نحتفظ بالنص البايظ زي ما هو في مفتاح جانبي،
    // ونوقف النسخة التلقائية الجلسة دي عشان متكتبش فوق نسخة النهارده السليمة.
    if (_badKeys.isNotEmpty) {
      autoBackupBlocked = true;
      final stamp = formatDateIso(DateTime.now());
      for (final e in _badKeys.entries) {
        try {
          await prefs.setString('a2r_bad_${e.key}_$stamp', e.value);
        } catch (_) {}
      }
    } else {
      autoBackupBlocked = false;
    }

    // توحيد الأسماء (حسب جدول الأسماء في القواعد) في البيانات القديمة
    final renamed = migratePersonNames(
        employees: employees,
        records: records,
        weeklyJokers: weeklyJokers,
        rules: currentRules);
    if (renamed > 0 && !_freshInstall && _badKeys.isEmpty) await _saveAll();

    await _ensureEmptyTemplates();
    storageOk = await hasSharedStorageAccess();
    if (mounted) setState(() => loading = false);
    WidgetsBinding.instance.addPostFrameCallback((_) => _afterStart());
  }

  /// بعد الفتح: لو التسطيبة جديدة نعرض استرجاع آخر نسخة، وإلا نعمل نسخة اليوم.
  Future<void> _afterStart() async {
    if (_freshInstall) {
      await _firstRunChoice();
      await _showTodayLeaves();
      if (mounted) unawaited(updAutoCheck(context)); // التحديث من GitHub
      return;
    }
    if (!storageOk) {
      final prefs = await SharedPreferences.getInstance();
      final asked = prefs.getString('a2r_perm_asked') ?? '';
      final today = formatDateIso(DateTime.now());
      if (asked != today) {
        await prefs.setString('a2r_perm_asked', today);
        await _askStoragePermission();
      }
    }
    if (_badKeys.isNotEmpty) {
      await _warnCorruptData();
    } else {
      await _runAutoBackup(); // نسخة اليوم
    }
    await _checkManPowerReminder();
    await _showTodayLeaves();
    if (mounted) unawaited(updAutoCheck(context)); // التحديث من GitHub
  }

  // ---------- مين إجازة النهارده (أول ما التطبيق يفتح) ----------

  Map<String, String> _jokerDayMap(DateTime d) => jokerSheetDayMapFor(
        date: d,
        employees: employees,
        records: records,
        jokerNames: activeJokerNames,
        weeklyJokers: weeklyJokers,
        rotationSwapped: rotationSwapped,
      );

  /// [force] = من الزرار (بيظهر حتى لو اتعرض النهارده أو مفيش حاجة).
  Future<void> _showTodayLeaves({bool force = false}) async {
    if (!mounted) return;
    final prefs = await SharedPreferences.getInstance();
    final now = DateTime.now();
    final today = DateTime(now.year, now.month, now.day);
    final iso = formatDateIso(today);
    if (!force) {
      if (prefs.getBool('a2r_leave_popup_off') == true) return;
      if (prefs.getString('a2r_leave_popup_day') == iso) return;
      if (today.weekday == DateTime.friday) return;
      if (employees.isEmpty) return;
    }
    final dayRecs = records.where((r) => r.date == iso).toList();
    final leaves = dayRecs.where((r) => isLeaveType(r.type)).toList();
    final tasks = dayRecs.where((r) => r.type == 'تكليف').toList();
    final roster = computeUnitRoster(
      date: today,
      dayRecords: dayRecs,
      employees: employees,
      records: records,
      jokerNames: activeJokerNames,
      weeklyJokers: weeklyJokers,
      rotationSwapped: rotationSwapped,
    );
    final short =
        today.weekday == DateTime.friday ? <String>[] : shortUnitsOn(today, roster);
    final warns = <String>{
      ...notTogetherWarnings(iso, records, currentRules),
      ...apartWarnings(roster, currentRules),
    }.toList();
    if (!force &&
        leaves.isEmpty &&
        tasks.isEmpty &&
        short.isEmpty &&
        warns.isEmpty) {
      return; // يوم هادي — منزعجش حد
    }
    await prefs.setString('a2r_leave_popup_day', iso);
    final jm = _jokerDayMap(today);
    final upcoming = upcomingLeaves(records, today); // v17
    String coverFor(DailyRecord r) {
      if (r.coveredBy.trim().isNotEmpty) return shortName(r.coveredBy);
      final uk = matchUnitKeyGlobal(r.unit);
      if (uk == null) return '';
      final who = jm.entries
          .where((e) => e.value.contains('تغطية') && matchUnitKeyGlobal(e.value) == uk)
          .map((e) => shortName(e.key))
          .toList();
      return who.join('، ');
    }

    if (!mounted) return;
    final res = await showDialog<String>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: Text('النهارده — ${weekdayName(today)} ${formatArabicDate(today)}',
            style: const TextStyle(fontSize: 16, fontWeight: FontWeight.bold)),
        content: SizedBox(
          width: double.maxFinite,
          child: SingleChildScrollView(
            child: Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.stretch,
              children: [
                if (leaves.isEmpty)
                  Text('✅ مفيش حد إجازة النهارده',
                      style: TextStyle(color: kcPri))
                else ...[
                  Text('إجازات النهارده (${leaves.length}):',
                      style: const TextStyle(fontWeight: FontWeight.bold)),
                  const SizedBox(height: 6),
                  ...leaves.map((r) {
                    final c = coverFor(r);
                    return Padding(
                      padding: const EdgeInsets.only(bottom: 6),
                      child: Text(
                        '• ${appName(r.employeeName)} (${r.unit}) — ${r.type}'
                        '${c.isEmpty ? '' : '\n   ← بيغطيه: $c'}',
                        style: const TextStyle(fontSize: 13),
                      ),
                    );
                  }),
                ],
                if (tasks.isNotEmpty) ...[
                  const SizedBox(height: 8),
                  const Text('تكليفات النهارده:',
                      style: TextStyle(fontWeight: FontWeight.bold)),
                  ...tasks.map((r) => Text(
                      '• ${appName(r.employeeName)} ← ${r.unit}${r.penaltyReason.isEmpty ? '' : ' (${r.penaltyReason})'}',
                      style: const TextStyle(fontSize: 13))),
                ],
                if (short.isNotEmpty) ...[
                  const SizedBox(height: 10),
                  Container(
                    padding: const EdgeInsets.all(10),
                    decoration: BoxDecoration(
                      color: kcRed.withOpacity(0.15),
                      borderRadius: BorderRadius.circular(10),
                      border: Border.all(color: kcRed),
                    ),
                    child: Text('وحدات ناقصة النهارده: ${short.join('، ')}',
                        style: const TextStyle(fontSize: 13)),
                  ),
                ],
                if (warns.isNotEmpty) ...[
                  const SizedBox(height: 10),
                  Container(
                    padding: const EdgeInsets.all(10),
                    decoration: BoxDecoration(
                      color: kcAmber.withOpacity(0.15),
                      borderRadius: BorderRadius.circular(10),
                      border: Border.all(color: kcAmber),
                    ),
                    child: Text('⚠️ ${warns.join('\n⚠️ ')}',
                        style: const TextStyle(fontSize: 13)),
                  ),
                ],
                if (upcoming.isNotEmpty) ...[
                  const SizedBox(height: 10),
                  const Text('الأيام الجاية:',
                      style: TextStyle(fontWeight: FontWeight.bold)),
                  for (final e in upcoming.entries)
                    Text(
                      '• ${weekdayName(DateTime.parse(e.key))}: ${e.value.map((r) => '${appName(r.employeeName)} (${r.type})').join('، ')}',
                      style: const TextStyle(fontSize: 12.5),
                    ),
                ],
              ],
            ),
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, 'off'),
              child: Text('متظهرش تاني',
                  style: TextStyle(fontSize: 12.5, color: kcT54))),
          TextButton.icon(
              onPressed: () => Navigator.pop(ctx, 'wa'),
              icon: Icon(Icons.share_rounded,
                  size: 16, color: kcPri),
              label: const Text('واتساب')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, 'ok'),
              child: const Text('تمام')),
        ],
      ),
    );
    if (res == 'wa') {
      // v17: حالة النهارده لواتساب
      await shareTextToWhatsApp(todayStatusTextFor(
        date: today,
        employees: employees,
        records: records,
        jokerNames: activeJokerNames,
        weeklyJokers: weeklyJokers,
        rotationSwapped: rotationSwapped,
      ));
      _snack('اتنسخت حالة النهارده — اختار واتساب من القايمة 📋');
    }
    if (res == 'off') {
      await prefs.setBool('a2r_leave_popup_off', true);
      _snack('مش هتظهر تاني لوحدها — ترجّعها من «التيم» ← ⋮، أو افتحها من زرار «مين إجازة النهارده» فوق في اليومية');
    }
  }

  // ---------- تراجع عن آخر تعديل في اليومية ----------

  final List<Map<String, String>> _undoStack = [];

  void _pushUndo(String label) {
    _undoStack.add({
      'label': label,
      'records': jsonEncode(records.map((e) => e.toJson()).toList()),
      'jokers': jsonEncode(weeklyJokers),
    });
    if (_undoStack.length > 10) _undoStack.removeAt(0);
  }

  Future<void> _undo() async {
    if (_undoStack.isEmpty) {
      _snack('مفيش حاجة ترجع فيها');
      return;
    }
    final u = _undoStack.removeLast();
    setState(() {
      records = (jsonDecode(u['records']!) as List)
          .map((e) => DailyRecord.fromJson(e))
          .toList();
      weeklyJokers = parseWeeklyJokers(jsonDecode(u['jokers']!));
    });
    await _saveAll();
    _snack('اترجع: ${u['label']}');
  }

  // ---------- تذكير تقفيل الشهر (الفترة من ٢١ لـ ٢٠) ----------

  bool _mpReminder = false;

  Future<void> _checkManPowerReminder() async {
    final prefs = await SharedPreferences.getInstance();
    final now = DateTime.now();
    final st = appSettings;
    final periodEnd = DateTime(now.year, now.month, st.startDay - 1);
    final endIso = formatDateIso(periodEnd);
    final done = prefs.getString('a2r_mp_last') == endIso;
    final hidden = prefs.getString('a2r_mp_hide') == formatDateIso(now);
    final show = st.remOn && !done && !hidden && now.day >= st.remFrom &&
        now.day <= st.remTo && records.isNotEmpty;
    if (mounted && show != _mpReminder) setState(() => _mpReminder = show);
  }

  Future<void> _offerRestoreAfterReinstall({bool skipIntro = false}) async {
    if (!mounted) return;
    var ok = storageOk;
    if (!ok && skipIntro) {
      ok = await _ensureFilesAccess();
    } else if (!ok) {
      final want = await showDialog<bool>(
        context: context,
        builder: (ctx) => AlertDialog(
          backgroundColor: kcSurf,
          title: const Text('أهلاً بيك في A2R Team',
              style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
          content: const Text(
              'لو انت لسه مسطّب التحديث بعد ما مسحت التطبيق، بياناتك القديمة لسه في النسخة الاحتياطية على الموبايل.\n\n'
              'اسمح للتطبيق بالوصول للملفات عشان ندوّر عليها ونرجّعها.'),
          actions: [
            TextButton(
                onPressed: () => Navigator.pop(ctx, false),
                child: const Text('دي أول مرة')),
            FilledButton(
                onPressed: () => Navigator.pop(ctx, true),
                child: const Text('دوّر على نسختي')),
          ],
        ),
      );
      if (want != true) return;
      try {
        await Permission.storage.request();
        await Permission.manageExternalStorage.request();
      } catch (_) {}
      ok = await hasSharedStorageAccess();
      if (mounted) setState(() => storageOk = ok);
    }
    final all = await listAllBackups();
    if (all.isEmpty) {
      _snack(ok
          ? 'مفيش نسخة احتياطية في فولدر A2R Team — هنبدأ من جديد'
          : 'من غير إذن الملفات مش هنقدر نقرأ النسخة القديمة',
          isError: !ok);
      return;
    }
    final latest = all.first;
    await _confirmAndRestore(latest,
        title: 'لقينا نسخة احتياطية', allowPickOther: all.length > 1);
  }

  /// التسطيبة الجديدة بتبدأ فاضية — الأسماء بترجع من النسخة الاحتياطية
  /// (مفيش أي بيانات في الكود عشان المستودع على GitHub).
  List<Employee> _defaultTeam() => <Employee>[];

  Future<void> _saveAll() async {
    migratePersonNames(
        employees: employees,
        records: records,
        weeklyJokers: weeklyJokers,
        rules: currentRules);
    currentRules.completeLegacyUnits(employees);
    ensureUnits(currentRules, employees);
    // v7: ترتيب شيت ManPower منفصل — أي حد جديد بيتحط في الآخر
    currentRules.mp.pruneDeleted(DateTime.now());
    currentRules.mp.syncOrder(employees);
    final prefs = await SharedPreferences.getInstance();
    await prefs.setString(
        'a2r_employees', jsonEncode(employees.map((e) => e.toJson()).toList()));
    await prefs.setString(
        'a2r_records', jsonEncode(records.map((e) => e.toJson()).toList()));
    await prefs.setString('a2r_weekly_jokers', jsonEncode(weeklyJokers));
    await prefs.setString(
      'a2r_weekly_supervisors',
      jsonEncode(weeklySupervisors
          .map((k, v) => MapEntry(k, v.map((e) => e.toJson()).toList()))),
    );
    await prefs.setBool('a2r_rotation', rotationSwapped);
    await prefs.setString('a2r_rotation_anchor', rotationAnchorWeek);
    await prefs.setInt('a2r_sup_seed', supSmartSeed);
    await prefs.setString('a2r_rules', jsonEncode(currentRules.toJson()));
    _scheduleAutoBackup();
  }

  /// يملأ أيام الأسبوع الناقصة بالتوليد الذكي ويحدّث يوم [dt] فقط،
  /// مع الحفاظ على التعديلات اليدوية في باقي أيام الأسبوع.
  void _materializeWeek(DateTime dt) {
    final sat = getNearestSaturday(dt);
    final wkKey = formatDateIso(sat);
    final dayIdx = daysBetween(sat, dt);
    if (dayIdx < 0 || dayIdx >= 6) return;
    final existing = weeklyJokers[wkKey] ?? <String, Map<String, String>>{};
    final full = <String, Map<String, String>>{};
    for (var d = 0; d < 6; d++) {
      final dayDt = addDays(sat, d);
      full['$d'] = (d == dayIdx || existing['$d'] == null)
          ? buildSmartDayJokerMap(
              dt: dayDt,
              jokerNames: activeJokerNames,
              employees: employees,
              records: records,
              rotationSwapped: rotationSwapped,
            )
          : existing['$d']!;
    }
    // v8: الخانات اللي اتعدلت بإيدك متتغيرش لما تسجل حاجة في اليومية
    weeklyJokers[wkKey] =
        weeklyJokers[wkKey] == null ? full : mergeWeekKeepingManual(existing, full, onlyDays: [dayIdx]);
  }

  /// يطبّق محتوى نسخة احتياطية على التطبيق (نفس منطق الاسترجاع القديم).
  Future<void> _applyPayload(Map<String, dynamic> raw) async {
    // v20: نقرا كل حاجة الأول — لو أي جزء بايظ بيرمي هنا ومفيش حاجة اتغيرت
    final p = parseBackupPayload(raw);
    if (p.rotationSwapped != null) rotationSwapped = p.rotationSwapped!;
    if (p.rotationAnchorWeek != null && p.rotationAnchorWeek!.isNotEmpty) {
      rotationAnchorWeek = p.rotationAnchorWeek!;
    } else if (p.rotationSwapped != null) {
      // نسخة قديمة من غير مرجع: الوضع المسترجع هو وضع أسبوع الفتح الحالي
      final base = appSettings.weekOpens == 'current'
          ? getNearestSaturday(DateTime.now())
          : upcomingWeekStart(DateTime.now());
      rotationAnchorWeek = formatDateIso(base);
    }
    if (p.supSeed != null) supSmartSeed = p.supSeed!;
    if (p.employees != null) employees = p.employees!;
    if (p.records != null) records = p.records!;
    if (p.weeklyJokers != null) weeklyJokers = p.weeklyJokers!;
    if (p.weeklySupervisors != null) weeklySupervisors = p.weeklySupervisors!;
    _restoredWithoutRules = false;
    if (p.rules != null) currentRules = p.rules!;
    // v20: الاسترجاع نجح → البيانات سليمة تاني والنسخة التلقائية ترجع تشتغل
    _badKeys.clear();
    autoBackupBlocked = false;
    if (raw['rules'] is! Map<String, dynamic> &&
        !currentRules.hasAnyRule &&
        employees.isNotEmpty) {
      _restoredWithoutRules = true;
    }
    await _saveAll();
    if (mounted) setState(() {});
  }

  bool _restoredWithoutRules = false;

  Future<void> _warnMissingRules() async {
    if (!_restoredWithoutRules || !mounted) return;
    _restoredWithoutRules = false;
    final go = await showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('قواعد التوزيع فارغة',
            style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
        content: const Text(
            'أعادت هذه النسخة الأفراد والسجلات، لكنها لا تتضمن قواعد التوزيع (أسماء الجواكر والمشرف وقاعدة السبت…)، وغالبًا هي نسخة قديمة.\n\n'
            'يجب اختيار الأسماء في شاشة «قواعد التوزيع» قبل إصدار شيت الجواكر أو المشرف، وإلا لن يضع التوزيع الذكي أحدًا في مكانه.'),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('لاحقًا')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, true),
              child: const Text('افتح القواعد')),
        ],
      ),
    );
    if (go == true) await _openRules();
  }

  /// تأكيد قبل الاسترجاع: التاريخ وعدد الأفراد والسجلات، وبنحفظ نسخة أمان من الحالي الأول.
  Future<void> _confirmAndRestore(BackupInfo info,
      {String title = 'استرجاع نسخة احتياطية',
      bool allowPickOther = false}) async {
    if (!mounted) return;
    // v20: أي بيانات حالية (أفراد أو سجلات أو قواعد) لازم ليها نسخة أمان قبل الاسترجاع
    final hasCurrent = !_freshInstall &&
        _badKeys.isEmpty &&
        (employees.isNotEmpty || records.isNotEmpty || currentRules.hasAnyRule);
    final choice = await showDialog<String>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: Text(title,
            style: const TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
        content: Column(
          mainAxisSize: MainAxisSize.min,
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Text(info.label,
                style: TextStyle(
                    fontWeight: FontWeight.bold, color: kcPri)),
            const SizedBox(height: 8),
            Text('${info.employees} فرد • ${info.records} سجل'),
            const SizedBox(height: 10),
            Text(
              hasCurrent
                  ? 'البيانات الحالية (${employees.length} فرد • ${records.length} سجل) هتتبدل بالنسخة دي. هنحفظ نسخة أمان من الحالي الأول في فولدر Backups.'
                  : 'البيانات دي هترجع في التطبيق.',
              style: TextStyle(fontSize: 12.5, color: kcT70),
            ),
          ],
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, 'cancel'),
              child: const Text('إلغاء')),
          if (allowPickOther)
            TextButton(
                onPressed: () => Navigator.pop(ctx, 'other'),
                child: const Text('نسخة تانية')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, 'ok'),
              child: const Text('رجّعها')),
        ],
      ),
    );
    if (choice == 'other') {
      await _pickAndRestore();
      return;
    }
    if (choice != 'ok') return;
    try {
      final raw =
          jsonDecode(await info.file.readAsString()) as Map<String, dynamic>;
      parseBackupPayload(raw); // v20: نتأكد إن النسخة سليمة كلها قبل أي حاجة
      if (hasCurrent) {
        final safety = await writeSafetyBackup(_payload());
        if (safety == null) {
          if (!mounted) return;
          final go = await showDialog<bool>(
            context: context,
            builder: (ctx) => AlertDialog(
              backgroundColor: kcSurf,
              title: const Text('نسخة الأمان متحفظتش',
                  style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
              content: const Text(
                  'مقدرناش نحفظ نسخة أمان من البيانات الحالية قبل الاسترجاع (غالبًا إذن الملفات مش مفعّل).\n\n'
                  'لو كمّلت، البيانات الحالية هتتبدل ومش هيبقى ليها نسخة ترجعلها.'),
              actions: [
                TextButton(
                    onPressed: () => Navigator.pop(ctx, false),
                    child: const Text('إلغاء')),
                TextButton(
                    onPressed: () => Navigator.pop(ctx, true),
                    child: Text('كمّل برضو', style: TextStyle(color: kcRed))),
              ],
            ),
          );
          if (go != true) return;
        }
      }
      await _applyPayload(raw);
      _freshInstall = false;
      _snack('تمت استعادة النسخة الاحتياطية بنجاح (${employees.length} فرد • ${records.length} سجل)');
      await _warnMissingRules();
    } catch (e) {
      _snack('حدث خطأ أثناء استعادة النسخة الاحتياطية', isError: true);
    }
  }

  /// اختيار نسخة من كل النسخ الموجودة (تلقائية/يدوية/أمان).
  Future<void> _pickAndRestore() async {
    if (!storageOk) await _askStoragePermission();
    final all = await listAllBackups();
    if (!mounted) return;
    if (all.isEmpty) {
      _snack('لم يتم العثور على نسخ احتياطية في مجلد A2R Team', isError: true);
      return;
    }
    final picked = await showModalBottomSheet<BackupInfo>(
      context: context,
      backgroundColor: kcSurf,
      isScrollControlled: true,
      shape: const RoundedRectangleBorder(
        borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
      ),
      builder: (ctx) => SafeArea(
        child: ConstrainedBox(
          constraints:
              BoxConstraints(maxHeight: MediaQuery.of(ctx).size.height * 0.7),
          child: Column(
            mainAxisSize: MainAxisSize.min,
            children: [
              const Padding(
                padding: EdgeInsets.all(16),
                child: Text('اختار النسخة اللي عايز ترجعها',
                    style:
                        TextStyle(fontSize: 16, fontWeight: FontWeight.bold)),
              ),
              Flexible(
                child: ListView.builder(
                  shrinkWrap: true,
                  itemCount: all.length,
                  itemBuilder: (_, i) {
                    final b = all[i];
                    return ListTile(
                      leading: Icon(
                        b.kind == 'تلقائي'
                            ? Icons.schedule_rounded
                            : b.kind == 'يدوي'
                                ? Icons.save_rounded
                                : Icons.shield_rounded,
                        color: kcPri,
                      ),
                      title: Text(b.label, style: const TextStyle(fontSize: 13)),
                      subtitle: Text('${b.employees} فرد • ${b.records} سجل'),
                      onTap: () => Navigator.pop(ctx, b),
                    );
                  },
                ),
              ),
            ],
          ),
        ),
      ),
    );
    if (picked != null) await _confirmAndRestore(picked);
  }

  Future<void> _restoreBackup() => _pickAndRestore();

  // ---------- أول تسطيبة: من نسخة احتياطية / يدوي / Excel ----------

  Future<void> _firstRunChoice() async {
    if (!mounted) return;
    final choice = await showDialog<String>(
      context: context,
      barrierDismissible: false,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('أهلاً بيك في A2R Team',
            style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
        content: const Text(
            'التطبيق فاضي — مفيش فيه أي أسماء ولا بيانات.\nتحب تدخّل التيم إزاي؟'),
        actionsAlignment: MainAxisAlignment.center,
        actions: [
          SizedBox(
            width: double.maxFinite,
            child: Column(
              crossAxisAlignment: CrossAxisAlignment.stretch,
              children: [
                FilledButton.icon(
                  onPressed: () => Navigator.pop(ctx, 'backup'),
                  icon: const Icon(Icons.restore_rounded),
                  label: const Text('استرجاع من نسخة احتياطية'),
                ),
                const SizedBox(height: 8),
                FilledButton.tonalIcon(
                  onPressed: () => Navigator.pop(ctx, 'excel'),
                  icon: const Icon(Icons.table_view_rounded),
                  label: const Text('استيراد من ملف Excel'),
                ),
                const SizedBox(height: 8),
                OutlinedButton.icon(
                  onPressed: () => Navigator.pop(ctx, 'manual'),
                  icon: const Icon(Icons.edit_rounded),
                  label: const Text('إدخال يدوي'),
                ),
              ],
            ),
          ),
        ],
      ),
    );
    if (choice == 'backup') {
      await _offerRestoreAfterReinstall(skipIntro: true);
      if (employees.isEmpty && mounted) await _firstRunChoice();
    } else if (choice == 'excel') {
      await _importFromExcel();
    } else if (choice == 'manual') {
      if (mounted) setState(() => _tabIndex = 3);
      _snack('ضيف التيم من «إدارة التيم» (زرار +) أو ⋮ ← لصق جماعي');
    }
  }

  Future<bool> _ensureFilesAccess() async {
    if (storageOk) return true;
    try {
      await Permission.storage.request();
      await Permission.manageExternalStorage.request();
    } catch (_) {}
    final ok = await hasSharedStorageAccess();
    if (mounted) setState(() => storageOk = ok);
    return ok;
  }

  Future<void> _importFromExcel() async {
    if (!mounted) return;
    final ok = await _ensureFilesAccess();
    if (!ok) {
      _snack('محتاجين إذن الملفات عشان نقرا ملف Excel', isError: true);
      return;
    }
    final files = await listXlsxFiles();
    if (!mounted) return;
    if (files.isEmpty) {
      _snack(
          'مفيش ملفات Excel في A2R Team أو Download أو Documents أو مستندات واتساب. '
          'حط الملف في Download وجرّب تاني (أو خد «قالب Excel للتيم» من ⋮ في التيم).',
          isError: true);
      return;
    }
    final picked = await showDialog<File>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('اختار ملف التيم'),
        content: SizedBox(
          width: double.maxFinite,
          height: 380,
          child: ListView(
            children: files.map((f) {
              final name = f.uri.pathSegments.last;
              final folder = f.parent.path.split('/').last;
              return ListTile(
                dense: true,
                leading: Icon(Icons.table_view_rounded,
                    color: kcPri),
                title: Text(Uri.decodeComponent(name),
                    style: const TextStyle(fontSize: 13)),
                subtitle: Text(folder, style: const TextStyle(fontSize: 12.5)),
                onTap: () => Navigator.pop(ctx, f),
              );
            }).toList(),
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx),
              child: const Text('إلغاء')),
        ],
      ),
    );
    if (picked == null) return;
    List<Employee> found;
    try {
      found = employeesFromRows(readXlsxRows(await picked.readAsBytes()));
    } catch (e) {
      _snack('الملف ده مش بيتقري كـ Excel ($e)', isError: true);
      return;
    }
    final fresh =
        found.where((f) => !employees.any((e) => sameShort(e.name, f.name))).toList();
    if (!mounted) return;
    if (fresh.isEmpty) {
      _snack(found.isEmpty
          ? 'ملقيناش أسماء في الملف — لازم يبقى فيه عمود «الاسم»'
          : 'كل الأسماء اللي في الملف موجودة في التيم أصلاً');
      return;
    }
    final go = await showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: Text('هنضيف ${fresh.length} فرد'),
        content: SizedBox(
          width: double.maxFinite,
          height: 300,
          child: ListView(
            children: fresh
                .map((e) => Text('• ${e.name} — ${e.unit} — ${e.role}',
                    style: const TextStyle(fontSize: 12.5)))
                .toList(),
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('إلغاء')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, true),
              child: const Text('ضيفهم')),
        ],
      ),
    );
    if (go != true) return;
    setState(() {
      employees.addAll(fresh);
      _tabIndex = 3;
    });
    await _saveAll();
    _snack('اتضاف ${fresh.length} فرد من Excel — راجع الوحدات والوظايف، '
        'وبعدين حدد الأدوار من «قواعد التوزيع»');
  }

  Future<void> _exportTeamTemplate() async {
    final bytes = buildTeamTemplateBytes();
    if (bytes == null) return;
    final dir = await getA2RDirectory();
    const name = 'قالب التيم A2R Team.xlsx';
    final f = File('${dir.path}/$name');
    await f.writeAsBytes(bytes);
    if (mounted) await showExportedFileSheet(context, f.path, name);
  }

  Future<void> _addRecord(DailyRecord r) async {
      // منع التكرار: نفس الفرد ونفس اليوم ونفس النوع (وللتكليف نفس الوحدة)
      final dup = records.any((e) =>
          e.employeeId == r.employeeId &&
          e.date == r.date &&
          e.type == r.type &&
          (r.type != 'تكليف' || e.unit == r.unit));
      if (dup) {
        _snack(
            'مسجلة بالفعل: ${r.type} لـ ${appName(r.employeeName)} في هذا اليوم',
            isError: true);
        return;
      }
      _pushUndo('تسجيل ${r.type} لـ ${appName(r.employeeName)}');
      setState(() {
        records.insert(0, r);
        final dt = DateTime.tryParse(r.date);
        if (dt != null) _materializeWeek(dt);
      });
      await _saveAll();
      final empMatch =
          employees.where((e) => e.id == r.employeeId).toList();
      if (empMatch.isNotEmpty && appSettings.overWarn) {
        final emp = empMatch.first;
        final _rd = DateTime.tryParse(r.date);
        final yr = _rd != null ? leaveYearOf(_rd) : leaveYearOf(DateTime.now());
        if (r.type == 'اعتيادي') {
          final used = usedLeaveInYear(emp, records, 'اعتيادي', yr);
          if (used > annualBalanceFor(emp, yr)) {
            _snack(
                'تنبيه: ${appName(emp.name)} تجاوز رصيد الاعتيادي ($used/${annualBalanceFor(emp, yr)})',
                isError: true);
            return;
          }
        } else if (r.type == 'عارضة') {
          final used = usedLeaveInYear(emp, records, 'عارضة', yr);
          if (used > casualBalanceFor(emp, yr)) {
            _snack(
                'تنبيه: ${appName(emp.name)} تجاوز رصيد العارضة ($used/${casualBalanceFor(emp, yr)})',
                isError: true);
            return;
          }
        }
      }
      final tw = notTogetherWarnings(r.date, records, currentRules);
      if (tw.isNotEmpty) {
        _snack('⚠️ ${tw.join(' — ')}', isError: true, undo: true);
        return;
      }
      _snack('تم تسجيل ${r.type} لـ ${appName(r.employeeName)}',
          undo: true);
  }

  Future<void> _addManyRecords(List<DailyRecord> list) async {
      _pushUndo('تسجيل ${list.length} يوم ${list.first.type} لـ ${appName(list.first.employeeName)}');
      setState(() {
        records.insertAll(0, list.reversed);
        final seen = <String>{};
        for (final r in list) {
          final dt = DateTime.tryParse(r.date);
          if (dt == null) continue;
          // كل يوم بيتحدث لوحده في جدول أسبوعه
          if (seen.add(r.date)) _materializeWeek(dt);
        }
      });
      await _saveAll();
      final r0 = list.first;
      final emp = employees.where((e) => e.id == r0.employeeId);
      var warn = '';
      if (emp.isNotEmpty && (r0.type == 'اعتيادي' || r0.type == 'عارضة')) {
        final e = emp.first;
        final _rd0 = DateTime.tryParse(r0.date);
        final yr = _rd0 != null ? leaveYearOf(_rd0) : leaveYearOf(DateTime.now());
        final used = usedLeaveInYear(e, records, r0.type, yr);
        final bal = r0.type == 'اعتيادي' ? annualBalanceFor(e, yr) : casualBalanceFor(e, yr);
        if (used > bal) warn = ' — تنبيه: تجاوز الرصيد ($used/$bal)';
      }
      final tw = <String>{
        for (final x in list) ...notTogetherWarnings(x.date, records, currentRules)
      };
      if (tw.isNotEmpty) warn += ' — ⚠️ ${tw.join(' / ')}';
      _snack(
          'تم تسجيل ${list.length} يوم ${r0.type} لـ ${appName(r0.employeeName)}$warn',
          isError: warn.isNotEmpty,
          undo: true);
  }

  Future<void> _updateRecord(String id, DailyRecord rec) async {
      _pushUndo('تعديل سجل ${appName(rec.employeeName)}');
      setState(() {
        final idx = records.indexWhere((e) => e.id == id);
        final oldDate = idx >= 0 ? records[idx].date : null;
        if (idx >= 0) {
          records[idx] = rec;
        } else {
          records.insert(0, rec);
        }
        for (final ds in {oldDate, rec.date}) {
          final dt = ds == null ? null : DateTime.tryParse(ds);
          if (dt != null) _materializeWeek(dt);
        }
      });
      await _saveAll();
      _snack('تم تعديل السجل', undo: true);
  }

  Future<void> _deleteRecord(String id, {bool wholeGroup = true}) async {
      final victim = records.where((e) => e.id == id).toList();
      if (victim.isEmpty) return;
      // إلغاء أول يوم في طلب إجازة أكتر من يوم بيلغي الطلب كله،
      // بشرط اتعملوا كلهم منه والأيام متتالية من غير فاصل.
      final targets = wholeGroup
          ? wholeLeaveRequestRecords(records, victim.first)
          : victim;
      final ids = targets.map((e) => e.id).toSet();
      _pushUndo(targets.length > 1
          ? 'إلغاء طلب ${victim.first.type} ${targets.length} أيام لـ ${appName(victim.first.employeeName)}'
          : 'مسح ${victim.first.type} لـ ${appName(victim.first.employeeName)}');
      setState(() {
        records.removeWhere((e) => ids.contains(e.id));
        final seen = <String>{};
        for (final e in targets) {
          if (!seen.add(e.date)) continue;
          final dt = DateTime.tryParse(e.date);
          if (dt != null) _materializeWeek(dt);
        }
      });
      await _saveAll();
      _snack(
          targets.length > 1
              ? 'تم إلغاء الطلب كله (${targets.length} أيام)'
              : 'تم مسح السجل',
          undo: true);
  }

  Future<void> _openRules({String? focusGroup, String? focusCardKey}) async {
    await Navigator.of(context).push(MaterialPageRoute(
      builder: (_) => RulesScreen(
        focusGroup: focusGroup,
        focusCardKey: focusCardKey,
        rules: currentRules,
        peopleNames: employees
            .where((e) => e.role != 'مشرف')
            .map((e) => shortName(e.name))
            .toList(),
        jokerNames: activeJokerNames,
        employees: employees,
        onSave: (r) async {
          currentRules = r;
          ensureUnits(currentRules, employees);
          await _saveAll();
          if (mounted) setState(() {});
          _snack('تم حفظ قواعد التوزيع');
        },
      ),
    ));
  }

  /// v21: الملف الشخصي للموظف — كل حاجة عنه وقابلة للتعديل من مكان واحد.
  Future<void> _openProfile(Employee e) async {
    await Navigator.of(context).push(MaterialPageRoute(
      builder: (_) => EmployeeProfileScreen(
        employeeId: e.id,
        employees: employees,
        records: records,
        jokerNames: activeJokerNames,
        supervisorName: activeSupervisorName,
        weeklyJokers: weeklyJokers,
        weeklySupervisors: weeklySupervisors,
        rotationSwapped: rotationSwapped,
        onChanged: () async {
          setState(() {});
          await _saveAll();
        },
        onAddRecord: _addRecord,
        onAddManyRecords: _addManyRecords,
        onUpdateRecord: _updateRecord,
        onDeleteRecord: _deleteRecord,
        onUpdateJokers: (wk, data) async {
          setState(() => weeklyJokers[wk] = data);
          await _saveAll();
        },
        onUpdateSupervisors: (wk, list) async {
          setState(() => weeklySupervisors[wk] = list);
          await _saveAll();
        },
        onOpenRules: (group, cardKey) =>
            _openRules(focusGroup: group, focusCardKey: cardKey),
        onNotify: _snack,
      ),
    ));
    if (mounted) setState(() {});
  }

  /// v7: شاشة «الإعدادات».
  Future<void> _openSettings() async {
    await Navigator.of(context).push(MaterialPageRoute(
      builder: (_) => SettingsScreen(
        employees: employees,
        records: records,
        onChanged: () async {
          await _saveAll();
          if (mounted) setState(() {});
        },
        onOpenRules: _openRules,
        onOpenYearBalances: _openYearBalances,
        onBackup: _manualBackup,
        onRestore: _restoreBackup,
        onRenameUnit: (o, n) async {
          final c = renameUnitEverywhere(
              oldName: o,
              newName: n,
              rules: currentRules,
              employees: employees,
              records: records,
              weeklyJokers: weeklyJokers,
              weeklySupervisors: weeklySupervisors);
          ensureUnits(currentRules, employees);
          await _saveAll();
          if (mounted) setState(() {});
          return c;
        },
      ),
    ));
    if (mounted) setState(() {});
  }

  Future<void> _manualBackup() async {
    final dir = await getA2RDirectory();
    final file = File('${dir.path}/$kManualBackupName');
    await file.writeAsString(jsonEncode(_payload()));
    await _runAutoBackup();
    _snack('تم حفظ النسخة الاحتياطية في مجلد A2R Team');
    await Share.shareXFiles([XFile(file.path)], text: 'نسخة احتياطية A2R Team');
  }

  Future<void> _openYearBalances() async {
    await Navigator.of(context).push(MaterialPageRoute(
      builder: (_) => YearBalancesScreen(
        employees: employees,
        records: records,
        onChanged: () async {
          await _saveAll();
          if (mounted) setState(() {});
        },
      ),
    ));
    if (mounted) setState(() {});
  }

  Future<void> _ensureEmptyTemplates() async {
    try {
      // بدون طلب صلاحيات عند التشغيل — لو مسار التخزين المشترك فشل نستخدم مجلد التطبيق بهدوء
      final dir = await getA2RDirectory(requestPermissions: false);
      final tDir = Directory('${dir.path}/Templates');
      if (!await tDir.exists()) await tDir.create(recursive: true);

      final assetsMap = {
        'assets/joker.xlsx': 'جوكر.xlsx',
        'assets/supervisor.xlsx': 'مشرف.xlsx',
        'assets/manpower.xlsx': 'ManPower.xlsx',
      };

      for (final entry in assetsMap.entries) {
        final outFile = File('${tDir.path}/${entry.value}');
        if (!await outFile.exists()) {
          try {
            final data = await rootBundle.load(entry.key);
            await outFile.writeAsBytes(
              data.buffer.asUint8List(data.offsetInBytes, data.lengthInBytes),
            );
          } catch (_) {}
        }
      }
    } catch (_) {}
  }

  void _snack(String msg, {bool isError = false, bool undo = false}) {
    if (!mounted) return;
    ScaffoldMessenger.of(context).hideCurrentSnackBar();
    ScaffoldMessenger.of(context).showSnackBar(
      SnackBar(
        content: Text(msg, style: const TextStyle(color: Colors.white)),
        backgroundColor:
            isError ? const Color(0xFFDC2626) : const Color(0xFF16A34A),
        behavior: SnackBarBehavior.floating,
        shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(12)),
        // Flutter 3.50: أي SnackBar فيها زرار بتفضل ظاهرة لحد ما تتقفل بإيدك —
        // persist:false + مدة ثابتة = بتختفي لوحدها بعد ٤ ثواني و«تراجع» شغال طول ما هي ظاهرة.
        duration: const Duration(seconds: 4),
        persist: false,
        action: undo && _undoStack.isNotEmpty
            ? SnackBarAction(
                label: 'تراجع', textColor: Colors.white, onPressed: _undo)
            : null,
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    if (loading) {
      return const Scaffold(
        body: Center(child: CircularProgressIndicator()),
      );
    }

    final pages = [
      DailyTab(
        key: _dailyKey,
        employees: employees,
        records: records,
        jokerNames: activeJokerNames,
        weeklyJokers: weeklyJokers,
        rotationSwapped: rotationSwapped,
        onAdd: _addRecord,
        onAddMany: _addManyRecords,
        onUpdate: _updateRecord,
        onDelete: _deleteRecord,
        onNotify: _snack,
        onOpenProfile: _openProfile,
        onShowToday: () => _showTodayLeaves(force: true),
        onUndo: _undoStack.isEmpty ? null : _undo,
      ),
      WeeklyTab(
        employees: employees,
        records: records,
        jokerNames: activeJokerNames,
        supervisorName: activeSupervisorName,
        weeklyJokers: weeklyJokers,
        weeklySupervisors: weeklySupervisors,
        rotationSwapped: rotationSwapped,
        supSeed: supSmartSeed,
        onUpdateSeed: (v) async {
          supSmartSeed = v;
          final prefs = await SharedPreferences.getInstance();
          await prefs.setInt('a2r_sup_seed', v);
          _scheduleAutoBackup();
        },
        onToggleRotation: (weekStart) async {
          // الضغطة بتظبط الأسبوع المعروض بإيدك وبيبقى هو المرجع:
          // الأسبوع اللي بعده يقلب عكسه أوتوماتيك، واللي بعده يرجع.
          final effective = rotationSwappedFor(weekStart, rotationSwapped);
          rotationAnchorWeek = formatDateIso(getNearestSaturday(weekStart));
          setState(() => rotationSwapped = !effective);
          await _saveAll();
        },
        onUpdateJokers: (wk, data) async {
          setState(() => weeklyJokers[wk] = data);
          await _saveAll();
        },
        onUpdateSupervisors: (wk, list) async {
          setState(() => weeklySupervisors[wk] = list);
          await _saveAll();
        },
        onNotify: _snack,
        onOpenProfile: _openProfile,
      ),
      MonthlyTab(
        employees: employees,
        records: records,
        onNotify: _snack,
        onExported: _checkManPowerReminder,
        onRulesChanged: () async {
          await _saveAll();
          if (mounted) setState(() {});
        },
        onOpenSettings: _openSettings,
      ),
      TeamTab(
        employees: employees,
        records: records,
        weeklyJokers: weeklyJokers,
        weeklySupervisors: weeklySupervisors,
        onChanged: () async {
          setState(() {});
          await _saveAll();
        },
        onBackup: _manualBackup,
        onOpenSettings: _openSettings,
        onRestore: _restoreBackup,
        storageOk: storageOk,
        onGrantStorage: _askStoragePermission,
        onOpenRules: _openRules,
        onOpenYearBalances: _openYearBalances,
        onImportExcel: _importFromExcel,
        onTeamTemplate: _exportTeamTemplate,
        onNotify: _snack,
        onOpenProfile: _openProfile,
        onQuickLeave: (emp) async {
          // v17: ضغطة طويلة على اسم في التيم ← اليومية + نفس شاشة التسجيل
          setState(() => _tabIndex = 0);
          await WidgetsBinding.instance.endOfFrame;
          await _dailyKey.currentState?.quickRecord(emp);
        },
      ),
    ];

    return Scaffold(
      body: Column(
        children: [
          const UpdBanner(),
          if (_mpReminder && _tabIndex != 2)
            SafeArea(
              bottom: false,
              child: Material(
                color: kcAmber.withOpacity(0.18),
                child: InkWell(
                  onTap: () => setState(() => _tabIndex = 2),
                  child: Padding(
                    padding: const EdgeInsets.fromLTRB(12, 6, 4, 6),
                    child: Row(
                      children: [
                        Icon(Icons.notifications_active_rounded,
                            color: kcAmber, size: 20),
                        const SizedBox(width: 8),
                        Expanded(
                          child: Text(
                            'فاكرك: تقفيل الشهر (الفترة لحد يوم ${appSettings.startDay - 1}) لسه ماتصدّرش شيت ManPower — اضغط هنا',
                            style: TextStyle(fontSize: 12.5),
                          ),
                        ),
                        IconButton(
                          tooltip: 'خبّيها النهارده',
                          visualDensity: VisualDensity.standard,
                          icon: const Icon(Icons.close_rounded, size: 18),
                          onPressed: () async {
                            final prefs = await SharedPreferences.getInstance();
                            await prefs.setString(
                                'a2r_mp_hide', formatDateIso(DateTime.now()));
                            setState(() => _mpReminder = false);
                          },
                        ),
                      ],
                    ),
                  ),
                ),
              ),
            ),
          Expanded(
            child: Builder(builder: (context) {
              // v20: تابلت/شاشة عريضة → قايمة جانبية بدل الشريط اللي تحت
              if (MediaQuery.sizeOf(context).width < kWideLayout) return pages[_tabIndex];
              return Row(children: [
                NavigationRail(
                  selectedIndex: _tabIndex,
                  backgroundColor: kcSurf,
                  indicatorColor: kcPri.withValues(alpha: 0.22),
                  labelType: NavigationRailLabelType.all,
                  onDestinationSelected: (i) => setState(() => _tabIndex = i),
                  destinations: const [
                    NavigationRailDestination(
                        icon: Icon(Icons.today_rounded), label: Text('اليومية')),
                    NavigationRailDestination(
                        icon: Icon(Icons.calendar_view_week_rounded),
                        label: Text('الأسبوع')),
                    NavigationRailDestination(
                        icon: Icon(Icons.assessment_rounded),
                        label: Text('تقفيل الشهر')),
                    NavigationRailDestination(
                        icon: Icon(Icons.groups_rounded), label: Text('التيم')),
                  ],
                ),
                VerticalDivider(width: 1, color: kcT12),
                Expanded(child: pages[_tabIndex]),
              ]);
            }),
          ),
        ],
      ),
      bottomNavigationBar: MediaQuery.sizeOf(context).width >= kWideLayout
          ? null
          : NavigationBar(
        selectedIndex: _tabIndex,
        backgroundColor: kcSurf,
        indicatorColor: kcPri.withOpacity(0.22),
        onDestinationSelected: (i) => setState(() => _tabIndex = i),
        destinations: const [
          NavigationDestination(
              icon: Icon(Icons.today_rounded), label: 'اليومية'),
          NavigationDestination(
              icon: Icon(Icons.calendar_view_week_rounded), label: 'الأسبوع'),
          NavigationDestination(
              icon: Icon(Icons.assessment_rounded), label: 'تقفيل الشهر'),
          NavigationDestination(
              icon: Icon(Icons.groups_rounded), label: 'التيم'),
        ],
      ),
    );
  }
}

/// نسخ النص + فتح قايمة المشاركة (واتساب وغيره). لو المشاركة فشلت النص بيفضل منسوخ.
Future<void> shareTextToWhatsApp(String text) async {
  await Clipboard.setData(ClipboardData(text: text));
  try {
    await Share.share(text);
  } catch (_) {}
}

// ==================== ROSTER (مين فين النهارده) ====================

String? matchRosterUnitKey(String rawUnit) {
    final norm = normalizeAr(rawUnit
        .replaceAll('(تغطية)', '')
        .replaceAll('(احتياطي)', '')
        .replaceAll('(طوارئ)', '')
        .replaceAll('(تكليف)', '')
        .trim());
    if (norm.isEmpty) return null;
    for (final unitKey in baseUnitNames) {
      final kNorm = normalizeAr(unitKey);
      if (norm == kNorm || norm.contains(kNorm)) {
        return unitKey;
      }
    }
    return null;
  }

/// مين متواجد في كل وحدة في يوم معيّن (نفس منطق شاشة «المتواجدين في الوحدة»).
/// v14: حالة الجوكر في يوم معيّن، بتظهر جنب اسمه في قايمة «تغطية بواسطة».
/// مشغول = عنده إجازة/غياب اليوم ده، أو متكلّف، أو متسجل بيغطي حد تاني،
/// أو متحطّ في وحدة اليوم ده (شيت الجواكر/الوحدات). غير كده = متاح.
/// للعرض بس، مش بيمنع الاختيار.
class JokerDayStatus {
  final bool busy;
  final bool onLeave;
  final String label;
  const JokerDayStatus(this.busy, this.label, {this.onLeave = false});
}

JokerDayStatus jokerDayStatusFor({
  required String joker,
  required List<DailyRecord> dayRecords,
  required Map<String, List<Map<String, String>>> roster,
  Set<String> reserveNames = const {},
}) {
  final n = normalizeAr(shortName(joker));
  for (final r in dayRecords) {
    if (normalizeAr(shortName(r.employeeName)) != n) continue;
    if (isLeaveType(r.type)) {
      return JokerDayStatus(true, r.type == 'غياب' ? 'غياب' : 'إجازة',
          onLeave: true);
    }
  }
  for (final entry in roster.entries) {
    for (final p in entry.value) {
      if (normalizeAr(shortName(p['name'] ?? '')) != n) continue;
      final tag = p['tag'] ?? '';
      if (tag.startsWith('تغطية لـ')) {
        return JokerDayStatus(true, 'بيغطي ${entry.key}');
      }
      // v17: ناس التناوب أساسيين في وحدتهم — مش بدل إجازة
      if (tag.startsWith('تناوب')) {
        return JokerDayStatus(true, 'أساسي في ${entry.key}');
      }
      for (final r in dayRecords) {
        if (r.type == 'تكليف' &&
            normalizeAr(shortName(r.employeeName)) == n) {
          return JokerDayStatus(true, 'مكلّف ${entry.key}');
        }
      }
      return JokerDayStatus(true, 'في ${entry.key}');
    }
  }
  if (reserveNames.contains(n)) return const JokerDayStatus(false, 'متاح (احتياطي)');
  return const JokerDayStatus(false, 'متاح');
}

/// v19 (طلب أحمد): قبل حفظ تكليف أو اختيار حد «يغطي» — هل الشخص ده متسجل في مكان تاني في نفس اليوم؟
/// بيرجع رسايل التعارض (فاضية = مفيش). [dayRecords] من غير السجل اللي بيتعدّل.
/// [sheet] خريطة شيت الجواكر لليوم (اختياري). [targetUnit] الوحدة اللي رايح لها.
/// [selfTask] true لو ده تكليف للشخص نفسه (التكليف لنفس الوحدة بيتعامل معاه «متسجل قبل كده»).
List<String> personDayConflicts({
  required String person,
  required List<DailyRecord> dayRecords,
  Map<String, String> sheet = const {},
  String targetUnit = '',
  bool selfTask = false,
}) {
  final n = normalizeAr(shortName(person));
  if (n.isEmpty) return const [];
  String uk(String u) => matchUnitKeyGlobal(u) ?? u.trim();
  final target = targetUnit.isEmpty ? '' : uk(targetUnit);
  final out = <String>[];
  final unitsSeen = <String>{};
  for (final r in dayRecords) {
    if (normalizeAr(shortName(r.employeeName)) != n) continue;
    if (isLeaveType(r.type)) {
      out.add(r.type == 'غياب' ? 'متسجل غياب' : 'متسجل إجازة (${r.type})');
    } else if (r.type == 'تكليف') {
      final u = uk(r.unit);
      if (selfTask && u == target) continue;
      unitsSeen.add(u);
      out.add('متسجل تكليف في ${r.unit}');
    }
  }
  for (final r in dayRecords) {
    if (r.coveredBy.isEmpty || normalizeAr(shortName(r.coveredBy)) != n) continue;
    final u = uk(r.unit);
    unitsSeen.add(u);
    out.add('بيغطي ${appName(r.employeeName)} في ${r.unit}');
  }
  for (final e in sheet.entries) {
    if (normalizeAr(shortName(e.key)) != n) continue;
    final v = e.value.trim();
    final i = v.indexOf('(');
    if (i <= 0) continue; // في وحدته عادي / إجازة / احتياطي
    final u = uk(v.substring(0, i));
    if (u == target || unitsSeen.contains(u)) continue;
    out.add('في شيت الجواكر: $v');
  }
  return out;
}

/// v14: نفس خريطة شيت الجواكر اللي computeUnitRoster بيستخدمها لليوم ده
/// (المحفوظة يدوياً، وإلا المحسوبة ذكياً) — عشان نعرف مين «احتياطي».
Map<String, String> jokerSheetDayMapFor({
  required DateTime date,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required List<String> jokerNames,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required bool rotationSwapped,
}) {
  final sat = getNearestSaturday(date);
  final wkKey = formatDateIso(sat);
  final dayIdx = daysBetween(sat, date);
  return (dayIdx >= 0 &&
          dayIdx < 6 &&
          weeklyJokers.containsKey(wkKey) &&
          weeklyJokers[wkKey]?['$dayIdx'] != null)
      ? withStrengthCover(
          reconcileDayRecordCells(
            dayMap: weeklyJokers[wkKey]!['$dayIdx']!,
            dt: date,
            employees: employees,
            records: records,
            jokerNames: jokerNames,
            rotationSwapped: rotationSwapped,
            manualNames: manualNamesOfDay(weeklyJokers[wkKey], dayIdx),
          ),
          dt: date,
          jokerNames: jokerNames,
          employees: employees,
          records: records,
          keep: manualNamesOfDay(weeklyJokers[wkKey], dayIdx))
      : buildSmartDayJokerMap(
          dt: date,
          jokerNames: jokerNames,
          employees: employees,
          records: records,
          rotationSwapped: rotationSwapped,
        );
}

Map<String, List<Map<String, String>>> computeUnitRoster({
  required DateTime date,
  required List<DailyRecord> dayRecords,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required List<String> jokerNames,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required bool rotationSwapped,
}) {
  final selectedDate = date;
  String? _matchUnitKey(String u) => matchRosterUnitKey(u);
    final Map<String, List<Map<String, String>>> roster = {
      for (final u in baseUnitNames) u: []
    };

    final onLeaveIds = dayRecords
        .where((r) => isLeaveType(r.type))
        .map((r) => r.employeeId)
        .toSet();
    final onLeaveNames = dayRecords
        .where((r) => isLeaveType(r.type))
        .map((r) => normalizeAr(shortName(r.employeeName)))
        .toSet();

    // 1) التغطيات والتكليفات المسجلة اليوم في اليومية
    final Map<String, DailyRecord> activeCoverByJoker = {};
    final Map<String, DailyRecord> activeTaskByEmp = {};
    for (final r in dayRecords) {
      if (r.type == 'تكليف') {
        activeTaskByEmp[normalizeAr(shortName(r.employeeName))] = r;
      } else if (r.coveredBy.isNotEmpty) {
        activeCoverByJoker[normalizeAr(shortName(r.coveredBy))] = r;
      }
    }

    // 2) خريطة شيت الجواكر لهذا اليوم (نفس اللي الشيت بيطلع بيه بالظبط)
    final Map<String, String> jokerSheetDayMap = jokerSheetDayMapFor(
      date: selectedDate,
      employees: employees,
      records: records,
      jokerNames: jokerNames,
      weeklyJokers: weeklyJokers,
      rotationSwapped: rotationSwapped,
    );

    String? sheetAssignmentFor(String nameNorm) {
      for (final entry in jokerSheetDayMap.entries) {
        if (normalizeAr(shortName(entry.key)) == nameNorm) {
          return entry.value;
        }
      }
      return null;
    }

    final Set<String> placedNames = {};

    for (final emp in employees) {
      if (emp.role == 'مشرف') continue;
      final sName = shortName(emp.name);
      final nameNorm = normalizeAr(sName);
      if (onLeaveIds.contains(emp.id) || onLeaveNames.contains(nameNorm)) {
        continue;
      }

      // أولوية 1: لو عليه تكليف طارئ اليوم
      if (activeTaskByEmp.containsKey(nameNorm)) {
        final rec = activeTaskByEmp[nameNorm]!;
        final targetUnit = _matchUnitKey(rec.unit);
        if (targetUnit != null) {
          final sub = rec.penaltyReason.isNotEmpty ? rec.penaltyReason : 'تغطية';
          roster[targetUnit]!.add({
            'name': sName,
            'tag': rec.notes.isNotEmpty ? '$sub: ${rec.notes}' : 'تكليف ($sub)',
          });
          placedNames.add(nameNorm);
        }
        continue;
      }

      // أولوية 2: لو مكتوب تغطية لحد في اليومية
      if (activeCoverByJoker.containsKey(nameNorm)) {
        final rec = activeCoverByJoker[nameNorm]!;
        final targetUnit = _matchUnitKey(rec.unit);
        if (targetUnit != null) {
          roster[targetUnit]!.add({
            'name': sName,
            'tag': 'تغطية لـ ${shortName(rec.employeeName)}',
          });
          placedNames.add(nameNorm);
        }
        continue;
      }

      // أولوية 3: قراءة مكانه مباشرة من شيت الجواكر (مربوط بالتناوب والتغطيات)
      final sheetVal = sheetAssignmentFor(nameNorm);
      if (sheetVal != null && sheetVal.trim().isNotEmpty) {
        if (sheetVal.trim() == 'إجازة' || sheetVal.trim() == 'احتياطي') {
          continue;
        }
        final targetUnit = _matchUnitKey(sheetVal);
        if (targetUnit != null) {
          final isCov = sheetVal.contains('تغطية');
          final isRot = normalizeAr(emp.unit).contains('تناوب') ||
              currentRules.isRotationPersonName(sName);
          roster[targetUnit]!.add({
            'name': sName,
            'tag': isCov
                ? 'تغطية (شيت الجواكر)'
                : isRot
                    ? 'تناوب (شيت الجواكر)'
                    : 'شيت الجواكر',
          });
          placedNames.add(nameNorm);
          continue;
        }
      }

      final uNorm = normalizeAr(emp.unit);
      if (uNorm.contains('تغطيات') ||
          (emp.gov.trim().isNotEmpty && uNorm.contains(normalizeAr(emp.gov)))) {
        continue;
      }

      // أولوية 3ب (v13): ربط عام — الموظف ياخد مكان زميله وقت إجازته
      if (!currentRules.isRotationPersonName(emp.name)) {
        var linkedAny = false;
        for (final lr in currentRules.custom.where(
            (x) => x.enabled && x.isComplete && x.type == kRuleLinkAny)) {
          if (!sameShort(lr.person, emp.name)) continue;
          final lv = dayRecords.where((x) =>
              sameShort(x.employeeName, lr.person2) &&
              isLeaveType(x.type) &&
              x.coveredBy.trim().isEmpty);
          if (lv.isEmpty) continue;
          final tu = _matchUnitKey(lv.first.unit);
          if (tu == null || roster[tu] == null) continue;
          roster[tu]!.add({
            'name': sName,
            'tag': 'يحلّ محلّ ${shortName(lr.person2)}'
          });
          placedNames.add(nameNorm);
          linkedAny = true;
          break;
        }
        if (linkedAny) continue;
      }

      // أولوية 4: قاعدة الإجازة الرسمية (الوحدة المقفولة ← الوحدة التانية)
      if (currentRules.staffUnitClosedOn(emp.unit, selectedDate)) {
        final mv = matchUnitKeyGlobal(currentRules
            .closureMoveToFor(emp.unit));
        if (mv != null && roster[mv] != null) {
          roster[mv]!.add({
            'name': sName,
            'tag': selectedDate.weekday == DateTime.saturday
                ? 'قاعدة السبت'
                : 'قاعدة ${arabicWeekdays[selectedDate.weekday - 1]}'
          });
          placedNames.add(nameNorm);
          continue;
        }
      }

      // أولوية 5: الوحدة الأساسية للموظف
      final unitKey = _matchUnitKey(emp.unit);
      if (unitKey != null) {
        roster[unitKey]!.add({
          'name': sName,
          'tag': isJokerRole(emp.role) ? 'جوكر ثابت' : 'أساسي',
        });
        placedNames.add(nameNorm);
      }
    }

    // أي جوكر في شيت الجواكر أو التغطية لم يطابق قائمة الموظفين
    activeCoverByJoker.forEach((jNorm, rec) {
      if (!placedNames.contains(jNorm) && !onLeaveNames.contains(jNorm)) {
        final targetUnit = _matchUnitKey(rec.unit);
        if (targetUnit != null) {
          roster[targetUnit]!.add({
            'name': shortName(rec.coveredBy),
            'tag': 'تغطية لـ ${shortName(rec.employeeName)}',
          });
        }
      }
    });

    return roster;
  }


/// الوحدات الناقصة في يوم (⚠️ = وحدة فرد واحد).
List<String> shortUnitsOn(
    DateTime date, Map<String, List<Map<String, String>>> roster) {
  final out = <String>[];
  for (final unit in uiUnitNames) {
    if (currentRules.unitClosedOn(unit, date)) continue;
    final req = currentRules.requiredIn(unit);
    final present = roster[unit]?.length ?? 0;
    if (present < req) {
      out.add('${currentRules.isSingleUnit(unit) ? '⚠️ ' : ''}$unit ($present/$req)');
    }
  }
  return out;
}

/// طلب أحمد ٣١/١٢: عدد الوحدة ما يقلش تلقائيًا — ولو تسجيل أحمد نفسه
/// (إجازة/تكليف/تغطية) هيقلل وحدة تحت العدد المطلوب، يطلعله تنبيه قبل الحفظ.
/// بيرجع رسايل الوحدات اللي عددها هيقل وتبقى ناقصة (فاضية = مفيش).
List<String> unitCountDropWarnings({
  required DateTime date,
  required List<Employee> employees,
  required List<DailyRecord> recordsBefore,
  required List<DailyRecord> recordsAfter,
  required List<String> jokerNames,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required bool rotationSwapped,
}) {
  if (date.weekday == DateTime.friday) return const [];
  final iso = formatDateIso(date);
  Map<String, List<Map<String, String>>> rosterOf(
          List<DailyRecord> records) =>
      computeUnitRoster(
        date: date,
        dayRecords: records.where((r) => r.date == iso).toList(),
        employees: employees,
        records: records,
        jokerNames: jokerNames,
        weeklyJokers: weeklyJokers,
        rotationSwapped: rotationSwapped,
      );
  final before = rosterOf(recordsBefore);
  final after = rosterOf(recordsAfter);
  final out = <String>[];
  for (final unit in baseUnitNames) {
    if (currentRules.unitClosedOn(unit, date)) continue;
    final req = currentRules.requiredIn(unit);
    if (req <= 0) continue;
    final b = before[unit]?.length ?? 0;
    final a = after[unit]?.length ?? 0;
    if (a < b && a < req) {
      out.add('عدد $unit هيقل من $b لـ $a والمطلوب $req — هتبقى ناقصة');
    }
  }
  return out;
}

// ==================== EXCEL IMPORT (استيراد التيم من ملف Excel) ====================

/// بيقرا أول شيت في ملف xlsx كصفوف نصوص (من غير مكتبة excel عشان أي ملف يتقري).
List<List<String>> readXlsxRows(List<int> bytes) {
  final arch = ZipDecoder().decodeBytes(bytes);
  String? read(String name) {
    final f = arch.findFile(name);
    if (f == null) return null;
    return utf8.decode(f.content as List<int>, allowMalformed: true);
  }

  final shared = <String>[];
  final ss = read('xl/sharedStrings.xml');
  if (ss != null) {
    final doc = XmlDocument.parse(ss);
    for (final si in doc.findAllElements('si')) {
      shared.add(si.findAllElements('t').map((t) => t.innerText).join());
    }
  }
  var sheetPath = 'xl/worksheets/sheet1.xml';
  try {
    final wb = XmlDocument.parse(read('xl/workbook.xml') ?? '');
    final first = wb.findAllElements('sheet').first;
    final rid = first.attributes
        .firstWhere((a) => a.name.local == 'id')
        .value;
    final rels = XmlDocument.parse(read('xl/_rels/workbook.xml.rels') ?? '');
    for (final r in rels.findAllElements('Relationship')) {
      if (r.getAttribute('Id') == rid) {
        var t = r.getAttribute('Target') ?? '';
        if (t.startsWith('/')) {
          t = t.substring(1);
        } else {
          t = 'xl/$t';
        }
        sheetPath = t;
      }
    }
  } catch (_) {}
  final sheet = read(sheetPath);
  if (sheet == null) return [];
  final doc = XmlDocument.parse(sheet);
  final rows = <List<String>>[];
  for (final row in doc.findAllElements('row')) {
    final cells = <int, String>{};
    var next = 0;
    for (final c in row.findElements('c')) {
      final ref = c.getAttribute('r');
      final col = ref == null ? next : colLettersToIndex(ref) - 1;
      next = col + 1;
      final t = c.getAttribute('t') ?? '';
      String v;
      if (t == 'inlineStr') {
        v = c.findAllElements('t').map((e) => e.innerText).join();
      } else {
        final raw = c.findElements('v').map((e) => e.innerText).join();
        if (t == 's') {
          final i = int.tryParse(raw) ?? -1;
          v = (i >= 0 && i < shared.length) ? shared[i] : '';
        } else {
          v = raw;
          if (v.endsWith('.0')) v = v.substring(0, v.length - 2);
        }
      }
      cells[col] = v.trim();
    }
    if (cells.isEmpty) {
      rows.add([]);
      continue;
    }
    final maxC = cells.keys.reduce((a, b) => a > b ? a : b);
    rows.add([for (var i = 0; i <= maxC; i++) cells[i] ?? '']);
  }
  return rows;
}

/// يحوّل صفوف Excel لموظفين. الأعمدة بتتعرف من العناوين:
/// الاسم/اسم الموظف، الوحدة، الوظيفة، رصيد اعتيادي، رصيد عارضة.
/// بيقبل كمان شيت ManPower اللي التطبيق بيطلّعه (الاسم والوحدة بس).
List<Employee> employeesFromRows(List<List<String>> rows) {
  int hdr = -1;
  for (var i = 0; i < rows.length && i < 15; i++) {
    if (rows[i].any((c) => normalizeAr(c).contains('اسم'))) {
      hdr = i;
      break;
    }
  }
  int col(bool Function(String) f) {
    if (hdr < 0) return -1;
    final h = rows[hdr];
    for (var i = 0; i < h.length; i++) {
      if (f(normalizeAr(h[i]))) return i;
    }
    return -1;
  }

  final cName = hdr < 0 ? 0 : col((h) => h.contains('اسم') && !h.contains('وحد'));
  final cUnit = hdr < 0 ? 1 : col((h) => h.contains('وحد'));
  final cRole = hdr < 0
      ? 2
      : col((h) => h.contains('وظيف') || h.contains('الدور') || h.contains('نوع'));
  final cAnnual =
      col((h) => h.contains('رصيد') && h.contains('اعتياد'));
  final cCasual = col((h) => h.contains('رصيد') && h.contains('عارض'));
  final cGov = col((h) => h.contains('محافظ'));

  String unitOf(String raw) {
    final t = raw.trim();
    if (t.isEmpty) return currentRules.gov;
    for (final u in teamUnitNames) {
      if (normalizeAr(u) == normalizeAr(t)) return u;
    }
    final k = matchUnitKeyGlobal(t);
    if (k != null) return k;
    if (normalizeAr(t).contains('تغطي')) return 'تغطيات';
    return t;
  }

  String roleOf(String raw) {
    final n = normalizeAr(raw);
    if (n.contains('جوكر') && (n.contains('مؤقت') || n.contains('موقت'))) {
      return kRoleTempJoker;
    }
    if (n.contains('جوكر')) return 'جوكر';
    if (n.contains('مشرف')) return 'مشرف';
    return 'أساسي';
  }

  String at(List<String> r, int i) => (i >= 0 && i < r.length) ? r[i] : '';
  final out = <Employee>[];
  var n = 0;
  for (var i = hdr + 1; i < rows.length; i++) {
    final r = rows[i];
    final name = at(r, cName).trim();
    if (name.isEmpty || name.startsWith('مثال')) continue;
    if (RegExp(r'^[\d\s#.\-]+$').hasMatch(name)) continue;
    final nn = normalizeAr(name);
    if (nn == normalizeAr('الاسم') || nn == normalizeAr('اسم الموظف')) continue;
    if (out.any((e) => sameShort(e.name, name))) continue;
    final role = roleOf(at(r, cRole));
    final e = Employee(
      id: '${DateTime.now().microsecondsSinceEpoch}_x${n++}',
      name: name,
      unit: unitOf(at(r, cUnit)),
      role: role,
      showInJokerTable: isJokerRole(role),
      gov: currentRules.gov,
      annualBalance: appSettings.defAnnual,
      casualBalance: appSettings.defCasual,
    );
    final g = at(r, cGov).trim();
    if (g.isNotEmpty) e.gov = g;
    final a = int.tryParse(at(r, cAnnual));
    final c = int.tryParse(at(r, cCasual));
    if (a != null) e.annualBalance = a;
    if (c != null) e.casualBalance = c;
    out.add(e);
  }
  return out;
}

/// قالب Excel فاضي للتيم (بالعناوين بس + سطر مثال بيتجاهل وقت الاستيراد).
List<int>? buildTeamTemplateBytes({bool tidy = true}) {
  final ex = xls.Excel.createExcel();
  ex.rename('Sheet1', 'التيم');
  final s = ex['التيم'];
  s.isRTL = true;
  final head = xls.CellStyle(
    bold: true,
    fontFamily: 'Arial',
    horizontalAlign: xls.HorizontalAlign.Center,
    backgroundColorHex: xls.ExcelColor.fromHexString('#1E3A8A'),
    fontColorHex: xls.ExcelColor.fromHexString('#FFFFFF'),
  );
  const headers = ['الاسم', 'الوحدة', 'الوظيفة', 'رصيد اعتيادي', 'رصيد عارضة'];
  final example = [
    'مثال: محمد علي (السطر ده بيتجاهل)',
    'اسم الوحدة',
    'أساسي',
    '${appSettings.defAnnual}',
    '${appSettings.defCasual}',
  ];
  for (var c = 0; c < headers.length; c++) {
    final h = s.cell(xls.CellIndex.indexByColumnRow(columnIndex: c, rowIndex: 0));
    h.value = xls.TextCellValue(headers[c]);
    h.cellStyle = head;
    s.cell(xls.CellIndex.indexByColumnRow(columnIndex: c, rowIndex: 1)).value =
        xls.TextCellValue(example[c]);
    s.setColumnWidth(c, c == 0 ? 34 : 18);
  }
  final notes = [
    'الوحدات: ${teamUnitNames.join('، ')}',
    'الوظيفة: أساسي أو جوكر أو مشرف',
    'الرصيد اختياري — لو فاضي بياخد رصيد السنة اللي في التطبيق',
  ];
  for (var i = 0; i < notes.length; i++) {
    s.cell(xls.CellIndex.indexByColumnRow(columnIndex: 6, rowIndex: i)).value =
        xls.TextCellValue(notes[i]);
  }
  s.setColumnWidth(6, 60);
  final raw = ex.encode();
  return raw == null ? null : (tidy ? tidyExcelPackageXlsx(raw) : raw);
}

/// ملفات Excel على الموبايل (فولدر A2R Team + التحميلات + المستندات + واتساب).
Future<List<File>> listXlsxFiles() async {
  final out = <File>[];
  final dirs = <String>[];
  try {
    final d = await getA2RDirectory(requestPermissions: false);
    dirs.add(d.path);
  } catch (_) {}
  dirs.addAll(await extraSearchFolders());
  final seen = <String>{};
  for (final p in dirs) {
    try {
      final d = Directory(p);
      if (!await d.exists()) continue;
      await for (final e in d.list()) {
        if (e is! File) continue;
        final n = e.path.toLowerCase();
        if (!n.endsWith('.xlsx')) continue;
        if (!seen.add(e.path)) continue;
        out.add(e);
      }
    } catch (_) {}
  }
  final mod = <String, DateTime>{};
  for (final f in out) {
    try {
      mod[f.path] = await f.lastModified();
    } catch (_) {
      mod[f.path] = DateTime(2000);
    }
  }
  out.sort((a, b) => mod[b.path]!.compareTo(mod[a.path]!));
  return out;
}

// ==================== ARABIC CALENDAR (اختيار اليوم بالعربي) ====================

/// حالة يوم في التقويم: عدد التسجيلات + المشاكل (لو فيه مشاكل اليوم بيتلون أحمر).
class DayMark {
  final int records;
  final List<String> problems;
  const DayMark(this.records, this.problems);
  bool get hasProblem => problems.isNotEmpty;
}

/// مشاكل يوم: نفس تنبيهات اليومية (تعارض تغطية/إجازة، وحدة فرد واحد من غير تغطية)
/// + قواعد «مايبقوش إجازة مع بعض» و«مايتحطوش في نفس الوحدة»
/// + وحدات بقت ناقصة بسبب تسجيلات اليوم ده (مش النقص الدايم في التيم).
List<String> detectDailyConflicts(DateTime date, List<DailyRecord> dayRecords) {
  final List<String> alerts = [];
  bool isLeave(String t) =>
      t == 'اعتيادي' || t == 'عارضة' || t == 'مرضي' || t == 'غياب';

  final Map<String, List<String>> jokerAssignments = {};
  final Set<String> onLeaveNames = {};

  for (final r in dayRecords) {
    if (isLeave(r.type)) {
      onLeaveNames.add(normalizeAr(shortName(r.employeeName)));
      final isSingle = currentRules.isOn(kBHeadcount) &&
          currentRules.singleUnits
              .any((u) => normalizeAr(r.unit).contains(normalizeAr(u)));
      final isSatKhadamat = currentRules.staffUnitClosedOn(r.unit, date);
      if (isSingle && !isSatKhadamat && r.coveredBy.isEmpty) {
        alerts.add(
            'وحدة فرد واحد بدون تغطية: ${r.unit} (${shortName(r.employeeName)} في ${r.type})');
      }
    }
    if (r.coveredBy.isNotEmpty) {
      final key = normalizeAr(shortName(r.coveredBy));
      jokerAssignments.putIfAbsent(key, () => []).add(r.unit);
    }
  }

  jokerAssignments.forEach((jokerNorm, units) {
    if (units.length > 1) {
      alerts.add(
          'تعارض تغطية: نفس الجوكر محطوط في أكثر من وحدة (${units.join(' + ')})');
    }
    if (onLeaveNames.contains(jokerNorm)) {
      alerts.add('تعارض إجازة: جوكر مسجّل إجازة ومكلّف بتغطية في نفس اليوم!');
    }
  });

  // نفس الشخص متسجل مرتين في نفس اليوم
  final seen = <String, int>{};
  for (final r in dayRecords) {
    if (r.type == 'تأخير' || r.type == 'جزاء إداري') continue;
    final k = normalizeAr(shortName(r.employeeName));
    if (k.isEmpty) continue;
    seen[k] = (seen[k] ?? 0) + 1;
  }
  seen.forEach((k, n) {
    if (n > 1) alerts.add('${shortName(k)} متسجل $n مرات في نفس اليوم');
  });
  return alerts;
}

DayMark dayMarkFor({
  required DateTime date,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required List<String> jokerNames,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required bool rotationSwapped,
}) {
  final iso = formatDateIso(date);
  final dayRecs = records.where((r) => r.date == iso).toList();
  if (dayRecs.isEmpty) return const DayMark(0, []);
  final probs = <String>[
    ...detectDailyConflicts(date, dayRecs),
    ...notTogetherWarnings(iso, records, currentRules),
  ];
  if (date.weekday != DateTime.friday && employees.isNotEmpty) {
    try {
      final roster = computeUnitRoster(
        date: date,
        dayRecords: dayRecs,
        employees: employees,
        records: records,
        jokerNames: jokerNames,
        weeklyJokers: weeklyJokers,
        rotationSwapped: rotationSwapped,
      );
      probs.addAll(apartWarnings(roster, currentRules));
      // النقص اللي جه من تسجيلات اليوم ده: نقارن بنفس اليوم من غير تسجيلاته
      final others = records.where((r) => r.date != iso).toList();
      final base = computeUnitRoster(
        date: date,
        dayRecords: const [],
        employees: employees,
        records: others,
        jokerNames: jokerNames,
        weeklyJokers: const {},
        rotationSwapped: rotationSwapped,
      );
      for (final unit in baseUnitNames) {
        if (currentRules.unitClosedOn(unit, date)) continue;
        final req = currentRules.requiredIn(unit);
        final now = roster[unit]?.length ?? 0;
        final was = base[unit]?.length ?? 0;
        if (now < req && now < was) probs.add('ناقص: $unit ($now/$req)');
      }
    } catch (_) {}
  }
  return DayMark(dayRecs.length, probs.toSet().toList());
}

// ==================== v17: حالة التيم بنظرة واحدة ====================

/// حالة خانة الوحدة في «لوحة الوحدات النهارده»: closed / short / cover / ok.
String unitBoardState({
  required bool closed,
  required int present,
  required int req,
  required List<Map<String, String>> members,
}) {
  if (closed) return 'closed';
  if (present < req) return 'short';
  final covered = members.any((m) {
    final t = m['tag'] ?? '';
    return t.contains('تغطية') ||
        t.contains('تكليف') ||
        t.startsWith('يحلّ') ||
        t.contains(':');
  });
  return covered ? 'cover' : 'ok';
}

/// حالة جوكر في يوم (شريط الجواكر): kind = leave / task / cover / idle.
class JokerStripStatus {
  final String kind;
  final String label;
  const JokerStripStatus(this.kind, this.label);
}

JokerStripStatus jokerStripStatusFor({
  required String joker,
  required List<DailyRecord> dayRecords,
  required Map<String, List<Map<String, String>>> roster,
  String sheetVal = '',
  Employee? emp,
}) {
  final n = normalizeAr(shortName(joker));
  for (final r in dayRecords) {
    if (normalizeAr(shortName(r.employeeName)) != n) continue;
    if (isLeaveType(r.type)) {
      return JokerStripStatus('leave', r.type == 'غياب' ? 'غياب' : 'إجازة');
    }
  }
  for (final r in dayRecords) {
    if (r.type == 'تكليف' && normalizeAr(shortName(r.employeeName)) == n) {
      final u = matchUnitKeyGlobal(r.unit) ?? r.unit;
      return JokerStripStatus('task', 'مكلّف $u');
    }
  }
  for (final e in roster.entries) {
    for (final p in e.value) {
      if (normalizeAr(shortName(p['name'] ?? '')) != n) continue;
      final tag = p['tag'] ?? '';
      if (tag.contains('تغطية') || tag.startsWith('يحلّ')) {
        return JokerStripStatus('cover', 'بيغطي ${e.key}');
      }
      if (tag.startsWith('تكليف') || tag.contains(':')) {
        return JokerStripStatus('task', 'مكلّف ${e.key}');
      }
      // v17: واحد من ناس «زر التناوب» قاعد في وحدة = أساسي فيها
      if (tag.startsWith('تناوب')) {
        return JokerStripStatus('home', 'أساسي — ${e.key}');
      }
      // v18: الجوكر المؤقت قاعد في وحدته هو = أساسي فيها
      if (emp != null &&
          emp.role == kRoleTempJoker &&
          matchUnitKeyGlobal(emp.unit) == e.key) {
        return JokerStripStatus('home', 'أساسي — ${e.key}');
      }
      // v16: أساسي (مش جوكر) ظاهر في جدول الجواكر وقاعد في وحدته = من عدد الوحدة مش فاضي
      if (emp != null &&
          emp.role != 'مشرف' &&
          !isJokerRole(emp.role) &&
          matchUnitKeyGlobal(emp.unit) == e.key) {
        return JokerStripStatus('home', 'في وحدته — ${e.key}');
      }
      return JokerStripStatus('idle', 'فاضي — ${e.key}');
    }
  }
  final sv = sheetVal.trim();
  if (sv == 'إجازة') return const JokerStripStatus('leave', 'إجازة');
  if (sv.contains('تغطية')) {
    return JokerStripStatus('cover', 'بيغطي ${matchUnitKeyGlobal(sv) ?? sv}');
  }
  return const JokerStripStatus('idle', 'فاضي');
}

/// الإجازات والتكليفات في الأيام الجاية (من بكرة لحد [days] يوم) — مترتبة باليوم.
Map<String, List<DailyRecord>> upcomingLeaves(
    List<DailyRecord> records, DateTime from,
    {int days = 7}) {
  final start = DateTime(from.year, from.month, from.day);
  final keys = <String>[
    for (var i = 1; i <= days; i++) formatDateIso(addDays(start, i))
  ];
  final out = <String, List<DailyRecord>>{};
  for (final k in keys) {
    final l = records
        .where((r) => r.date == k && (isLeaveType(r.type) || r.type == 'تكليف'))
        .toList();
    if (l.isNotEmpty) out[k] = l;
  }
  return out;
}

/// أسماء الجواكر اللي مكانهم في اليوم ده متحدد بسجل صريح في اليومية
/// (إجازة / تكليف / تغطية مسجلة لحد).
Set<String> recordDrivenJokers(
    List<DailyRecord> dayRecords, List<String> jokerNames) {
  final out = <String>{};
  for (final j in jokerNames) {
    final driven = dayRecords.any((r) =>
        (sameShort(r.employeeName, j) &&
            (isLeaveType(r.type) || r.type == 'تكليف')) ||
        (r.coveredBy.trim().isNotEmpty && sameShort(r.coveredBy, j)));
    if (driven) out.add(j);
  }
  return out;
}

/// أسبوع/يوم محفوظ قبل ما سجل يتسجل (تكليف مثلًا) كان بيطلع في الشيت
/// والمشاركة زي ما هو، فالبيانات تبان غلط وفحص الأسبوع يقول مفيش مشاكل.
/// هنا خانات أصحاب السجلات الصريحة بتتاخد من التوليد الذكي (نفس منطق
/// statusFor بالظبط) — ما عدا الخانات المعدّلة بإيدك، دي بتفضل زي ما هي
/// وفحص الأسبوع بينبّه لو خالفت السجل.
Map<String, String> reconcileDayRecordCells({
  required Map<String, String> dayMap,
  required DateTime dt,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required List<String> jokerNames,
  required bool rotationSwapped,
  Set<String> manualNames = const <String>{},
  TeamRules? rules,
}) {
  final iso = formatDateIso(dt);
  final driven = recordDrivenJokers(
      records.where((r) => r.date == iso).toList(), jokerNames);
  final targets =
      driven.where((j) => !manualNames.any((m) => sameShort(m, j))).toList();
  // طلب أحمد ٣١/١٢: أسبوع محفوظ كان مجمّع الاتنين بتوع التناوب في وحدة
  // واحدة تلقائيًا (قاعدة قديمة) — خانة التناوب اللي في وحدة من وحدتيه
  // ومش يدوية ومفيش تسجيل تغطية/تكليف بيحرّكه ترجع لمكانها من التوليد،
  // عشان العرض والشيتات واللوحة يتصلحوا من غير إعادة توليد الأسبوع.
  final rotRules = (rules ?? currentRules).effective().rotationRules();
  for (final j in jokerNames) {
    if (targets.any((t) => sameShort(t, j))) continue;
    if (manualNames.any((m) => sameShort(m, j))) continue;
    final savedUnit = matchUnitKeyGlobal(dayMap[j] ?? '');
    if (savedUnit == null) continue;
    for (final m in rotRules) {
      final lead = '${m['rotationLead'] ?? ''}';
      final ps =
          (m['partners'] as List?)?.map((e) => '$e').toList() ?? const <String>[];
      if (!sameShort(j, lead) && !ps.any((x) => sameShort(j, x))) continue;
      final a = matchUnitKeyGlobal('${m['rotUnitA'] ?? ''}');
      final b = matchUnitKeyGlobal('${m['rotUnitB'] ?? ''}');
      if (savedUnit == a || savedUnit == b) targets.add(j);
      break;
    }
  }
  if (targets.isEmpty) return Map<String, String>.from(dayMap);
  final generated = buildSmartDayJokerMap(
    dt: dt,
    jokerNames: jokerNames,
    employees: employees,
    records: records,
    rotationSwapped: rotationSwapped,
    rules: rules,
  );
  final out = Map<String, String>.from(dayMap);
  for (final j in targets) {
    String? gk;
    for (final k in generated.keys) {
      if (sameShort(k, j)) gk = k;
    }
    if (gk != null) out[j] = generated[gk]!;
  }
  return out;
}

/// نفس اللي فوق على أسبوع محفوظ كله (نسخة جديدة، المحفوظ ما بيتلمسش).
Map<String, Map<String, String>> reconcileWeekRecordCells({
  required Map<String, Map<String, String>> week,
  required DateTime weekStart,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required List<String> jokerNames,
  required bool rotationSwapped,
  TeamRules? rules,
}) {
  final out = <String, Map<String, String>>{};
  week.forEach((k, v) => out[k] = Map<String, String>.from(v));
  for (var d = 0; d < 6; d++) {
    final m = week['$d'];
    if (m == null) continue;
    out['$d'] = reconcileDayRecordCells(
      dayMap: m,
      dt: addDays(weekStart, d),
      employees: employees,
      records: records,
      jokerNames: jokerNames,
      rotationSwapped: rotationSwapped,
      manualNames: manualNamesOfDay(week, d),
      rules: rules,
    );
  }
  return out;
}

/// جوكر متسجل تكليف/تغطية في وحدة بس خانته في الشيت في مكان تاني
/// (غالبًا خانة يدوية قديمة) — فحص الأسبوع لازم يقولها بدل «مفيش مشاكل».
List<String> jokerRecordPlacedIssues(Map<String, String> dayMap,
    List<DailyRecord> dayRecords, List<String> jokerNames) {
  final out = <String>[];
  for (final j in jokerNames) {
    final v = (dayMap[j] ?? '').trim();
    final sheetUnit = matchUnitKeyGlobal(v);
    void check(String kind, String unit) {
      final uk = matchUnitKeyGlobal(unit);
      if (uk == null || sheetUnit == uk) return;
      out.add(v.isEmpty
          ? '${shortName(j)} متسجل $kind في $unit ومش محطوط في الشيت'
          : '${shortName(j)} متسجل $kind في $unit ومحطوط في $v');
    }

    for (final r in dayRecords) {
      if (r.type == 'تكليف' && sameShort(r.employeeName, j)) {
        check('تكليف', r.unit);
      }
      if (r.coveredBy.trim().isNotEmpty && sameShort(r.coveredBy, j)) {
        check('تغطية', r.unit);
      }
    }
  }
  return out;
}

/// جوكر متسجل إجازة بس متحطّ في وحدة في جدول الأسبوع.
List<String> jokerLeavePlacedIssues(Map<String, String> dayMap,
    List<DailyRecord> dayRecords, List<String> jokerNames) {
  final out = <String>[];
  for (final j in jokerNames) {
    final onLeave = dayRecords
        .any((r) => isLeaveType(r.type) && sameShort(r.employeeName, j));
    if (!onLeave) continue;
    final v = (dayMap[j] ?? '').trim();
    if (v.isEmpty || v == 'إجازة' || v == appSettings.leaveWord || v == 'احتياطي') {
      continue;
    }
    out.add('${shortName(j)} متسجل إجازة ومحطوط في $v');
  }
  return out;
}

/// مشاكل الأسبوع قبل التصدير: لكل يوم مشاكله («اليوم: المشكلة»). مبتمنعش التصدير.
List<String> weekCheckIssues({
  required DateTime weekStart,
  required Map<String, Map<String, String>> week,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required List<String> jokerNames,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required bool rotationSwapped,
}) {
  final wk = formatDateIso(weekStart);
  final jokers = <String, Map<String, Map<String, String>>>{
    ...weeklyJokers,
    wk: week,
  };
  final out = <String>[];
  for (var d = 0; d < 6; d++) {
    final dt = addDays(weekStart, d);
    final iso = formatDateIso(dt);
    final dayRecs = records.where((r) => r.date == iso).toList();
    final probs = <String>{
      ...dayMarkFor(
        date: dt,
        employees: employees,
        records: records,
        jokerNames: jokerNames,
        weeklyJokers: jokers,
        rotationSwapped: rotationSwapped,
      ).problems,
      ...jokerLeavePlacedIssues(week['$d'] ?? const {}, dayRecs, jokerNames),
      ...jokerRecordPlacedIssues(week['$d'] ?? const {}, dayRecs, jokerNames),
    };
    for (final p in probs) {
      out.add('${weekdayName(dt)}: $p');
    }
  }
  return out;
}

/// عدّاد التغطية: كام يوم غطّى كل جوكر (اليوم بيتحسب مرة واحدة).
/// [dayMaps] = تاريخ ← (جوكر ← خانته في جدول الأسبوع).
Map<String, int> coverageCounts({
  required Map<String, Map<String, String>> dayMaps,
  required List<DailyRecord> records,
  required List<String> jokerNames,
}) {
  final out = <String, int>{for (final j in jokerNames) j: 0};
  dayMaps.forEach((iso, m) {
    for (final j in jokerNames) {
      final inSheet = (m[j] ?? '').contains('تغطية');
      final inRecs = records.any((r) =>
          r.date == iso &&
          r.coveredBy.trim().isNotEmpty &&
          sameShort(r.coveredBy, j));
      if (inSheet || inRecs) out[j] = (out[j] ?? 0) + 1;
    }
  });
  return out;
}

/// نص «حالة النهارده» لواتساب.
String buildTodayStatusText({
  required DateTime date,
  required List<DailyRecord> dayRecords,
  required Map<String, JokerStripStatus> jokers,
  required List<String> shortUnits,
  String Function(String)? nameOf,
}) {
  final nm = nameOf ?? (String s) => s;
  final sb = StringBuffer();
  sb.writeln('📅 *حالة التيم — ${weekdayName(date)} ${formatArabicDate(date)}*');
  sb.writeln('━━━━━━━━━━━━━━━━');
  final leaves = dayRecords.where((r) => isLeaveType(r.type)).toList();
  final tasks = dayRecords.where((r) => r.type == 'تكليف').toList();
  if (leaves.isEmpty) {
    sb.writeln('✅ مفيش حد إجازة');
  } else {
    sb.writeln('🏖️ *الإجازات (${leaves.length}):*');
    for (final r in leaves) {
      final c = r.coveredBy.trim().isEmpty ? '' : ' ← بيغطيه *${nm(r.coveredBy)}*';
      sb.writeln('• ${nm(r.employeeName)} (${r.unit}) — ${r.type}$c');
    }
  }
  if (tasks.isNotEmpty) {
    sb.writeln('📌 *التكليفات:*');
    for (final r in tasks) {
      sb.writeln('• ${nm(r.employeeName)} ← ${r.unit}');
    }
  }
  final cov = jokers.entries.where((e) => e.value.kind == 'cover').toList();
  if (cov.isNotEmpty) {
    sb.writeln('🧩 *التغطية:*');
    for (final e in cov) {
      sb.writeln('• ${nm(e.key)}: ${e.value.label}');
    }
  }
  if (shortUnits.isNotEmpty) {
    sb.writeln('⚠️ *وحدات ناقصة:* ${shortUnits.join('، ')}');
  }
  sb.writeln('━━━━━━━━━━━━━━━━');
  sb.write('⚡ *A2R Team*');
  return sb.toString();
}

/// نفس اللي فوق بس بيحسب كل حاجة من بيانات التطبيق.
String todayStatusTextFor({
  required DateTime date,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required List<String> jokerNames,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required bool rotationSwapped,
}) {
  final iso = formatDateIso(date);
  final dayRecs = records.where((r) => r.date == iso).toList();
  final roster = computeUnitRoster(
    date: date,
    dayRecords: dayRecs,
    employees: employees,
    records: records,
    jokerNames: jokerNames,
    weeklyJokers: weeklyJokers,
    rotationSwapped: rotationSwapped,
  );
  final jm = jokerSheetDayMapFor(
    date: date,
    employees: employees,
    records: records,
    jokerNames: jokerNames,
    weeklyJokers: weeklyJokers,
    rotationSwapped: rotationSwapped,
  );
  final js = <String, JokerStripStatus>{
    for (final j in jokerNames)
      j: jokerStripStatusFor(
          joker: j, dayRecords: dayRecs, roster: roster, sheetVal: jm[j] ?? ''),
  };
  final short = date.weekday == DateTime.friday
      ? <String>[]
      : shortUnitsOn(date, roster);
  return buildTodayStatusText(
    date: date,
    dayRecords: dayRecs,
    jokers: js,
    shortUnits: short,
    nameOf: appName,
  );
}

/// v17: اختيار نوع سريع (ضغطة طويلة على اسم) — بيفتح نفس شاشة التسجيل متظبطة.
Future<String?> pickQuickRecordType(BuildContext context, String name) {
  return showModalBottomSheet<String>(
    context: context,
    backgroundColor: kcSurf,
    shape: const RoundedRectangleBorder(
      borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
    ),
    builder: (c) => SafeArea(
      child: Column(
        mainAxisSize: MainAxisSize.min,
        children: [
          Padding(
            padding: const EdgeInsets.fromLTRB(20, 16, 20, 4),
            child: Text('$name — النهارده',
                style: const TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
          ),
          for (final t in const ['اعتيادي', 'عارضة', 'مرضي', 'غياب', 'تكليف'])
            ListTile(
              leading: Icon(
                  t == 'تكليف' ? Icons.swap_horiz_rounded : Icons.event_busy_rounded,
                  color: t == 'تكليف' ? kcAmber : kcRed),
              title: Text(t == 'تكليف' ? 'تكليف النهارده' : 'إجازة النهارده: $t'),
              onTap: () => Navigator.pop(c, t),
            ),
          const SizedBox(height: 8),
        ],
      ),
    ),
  );
}

const List<String> kCalWeekHeads = [
  'سبت',
  'أحد',
  'اتنين',
  'تلات',
  'أربع',
  'خميس',
  'جمعة'
];

/// اختيار يوم بتقويم عربي (السبت أول الأسبوع). لو [markFor] موجودة الأيام اللي فيها
/// تسجيلات بتتلون، واللي فيها مشاكل بالأحمر.
Future<DateTime?> showArabicDatePicker({
  required BuildContext context,
  required DateTime initialDate,
  DateTime? firstDate,
  DateTime? lastDate,
  DayMark Function(DateTime d)? markFor,
  String title = 'اختار اليوم',
}) {
  return showDialog<DateTime>(
    context: context,
    builder: (_) => ArabicCalendarDialog(
      initialDate: initialDate,
      firstDate: firstDate ?? DateTime(2024),
      lastDate: lastDate ?? DateTime(2030, 12, 31),
      markFor: markFor,
      title: title,
    ),
  );
}

class ArabicCalendarDialog extends StatefulWidget {
  final DateTime initialDate;
  final DateTime firstDate;
  final DateTime lastDate;
  final DayMark Function(DateTime d)? markFor;
  final String title;
  const ArabicCalendarDialog({
    super.key,
    required this.initialDate,
    required this.firstDate,
    required this.lastDate,
    this.markFor,
    this.title = 'اختار اليوم',
  });

  @override
  State<ArabicCalendarDialog> createState() => _ArabicCalendarDialogState();
}

class _ArabicCalendarDialogState extends State<ArabicCalendarDialog> {
  late DateTime picked;
  late DateTime month;
  final Map<String, DayMark> _cache = {};

  static Color get _green => kcOk;
  static Color get _blue => kcInfo;
  static const _red = Color(0xFFEF4444);

  @override
  void initState() {
    super.initState();
    final d = widget.initialDate;
    picked = DateTime(d.year, d.month, d.day);
    month = DateTime(d.year, d.month);
  }

  DayMark? _mark(DateTime d) {
    final f = widget.markFor;
    if (f == null) return null;
    return _cache.putIfAbsent(formatDateIso(d), () => f(d));
  }

  bool _inRange(DateTime d) =>
      !d.isBefore(DateTime(widget.firstDate.year, widget.firstDate.month,
          widget.firstDate.day)) &&
      !d.isAfter(widget.lastDate);

  void _moveMonth(int delta) {
    final m = DateTime(month.year, month.month + delta);
    final first = DateTime(widget.firstDate.year, widget.firstDate.month);
    final last = DateTime(widget.lastDate.year, widget.lastDate.month);
    if (m.isBefore(first) || m.isAfter(last)) return;
    setState(() => month = m);
  }

  Widget _dot(Color c, String t, {bool ring = false}) => Row(
        mainAxisSize: MainAxisSize.min,
        children: [
          Container(
            width: 12,
            height: 12,
            decoration: BoxDecoration(
              shape: BoxShape.circle,
              color: ring ? null : c.withOpacity(0.35),
              border: Border.all(color: c, width: 1.5),
            ),
          ),
          const SizedBox(width: 4),
          Text(t, style: TextStyle(fontSize: 12.5, color: kcT70)),
        ],
      );

  @override
  Widget build(BuildContext context) {
    final now = DateTime.now();
    final today = DateTime(now.year, now.month, now.day);
    final daysInMonth = DateTime(month.year, month.month + 1, 0).day;
    final lead = (DateTime(month.year, month.month, 1).weekday % 7 + 1) % 7;
    final cells = <DateTime?>[
      for (var i = 0; i < lead; i++) null,
      for (var d = 1; d <= daysInMonth; d++) DateTime(month.year, month.month, d),
    ];
    while (cells.length % 7 != 0) {
      cells.add(null);
    }
    final pm = _mark(picked);
    return Directionality(
      textDirection: TextDirection.rtl,
      child: Dialog(
        backgroundColor: kcSurf,
        insetPadding: const EdgeInsets.symmetric(horizontal: 14, vertical: 24),
        shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(22)),
        child: SingleChildScrollView(
          padding: const EdgeInsets.fromLTRB(14, 16, 14, 10),
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              Text(widget.title,
                  style: TextStyle(fontSize: 13, color: kcT60)),
              const SizedBox(height: 4),
              Text('${weekdayName(picked)} ${formatArabicDate(picked)}',
                  style: const TextStyle(
                      fontSize: 22, fontWeight: FontWeight.bold)),
              const Divider(height: 20),
              Row(
                children: [
                  IconButton(
                    tooltip: 'الشهر اللي فات',
                    onPressed: () => _moveMonth(-1),
                    icon: const Icon(Icons.chevron_left_rounded),
                  ),
                  Expanded(
                    child: Text('${arabicMonths[month.month - 1]} ${month.year}',
                        textAlign: TextAlign.center,
                        style: const TextStyle(
                            fontSize: 16, fontWeight: FontWeight.bold)),
                  ),
                  IconButton(
                    tooltip: 'الشهر الجاي',
                    onPressed: () => _moveMonth(1),
                    icon: const Icon(Icons.chevron_right_rounded),
                  ),
                ],
              ),
              Row(
                children: kCalWeekHeads
                    .map((h) => Expanded(
                          child: Center(
                            child: Text(h,
                                style: TextStyle(
                                    fontSize: 12.5,
                                    fontWeight: FontWeight.bold,
                                    color: h == 'جمعة'
                                        ? kcT38
                                        : kcT70)),
                          ),
                        ))
                    .toList(),
              ),
              const SizedBox(height: 6),
              for (var w = 0; w < cells.length ~/ 7; w++)
                Row(
                  children: [
                    for (var i = 0; i < 7; i++)
                      Expanded(child: _cell(cells[w * 7 + i], today)),
                  ],
                ),
              const SizedBox(height: 8),
              if (widget.markFor != null)
                Wrap(
                  spacing: 12,
                  runSpacing: 4,
                  alignment: WrapAlignment.center,
                  children: [
                    _dot(_blue, 'فيه تسجيلات'),
                    _dot(_red, 'فيه مشكلة'),
                    _dot(kcT70, 'النهارده', ring: true),
                  ],
                ),
              if (pm != null && (pm.records > 0 || pm.hasProblem)) ...[
                const SizedBox(height: 8),
                Container(
                  padding: const EdgeInsets.all(8),
                  decoration: BoxDecoration(
                    color: (pm.hasProblem ? _red : _blue).withOpacity(0.12),
                    borderRadius: BorderRadius.circular(10),
                    border: Border.all(
                        color: (pm.hasProblem ? _red : _blue).withOpacity(0.6)),
                  ),
                  child: Column(
                    crossAxisAlignment: CrossAxisAlignment.start,
                    children: [
                      Text('${pm.records} تسجيل في اليوم ده',
                          style: const TextStyle(fontSize: 12.5)),
                      ...pm.problems.take(4).map((p) => Text('• $p',
                          style: TextStyle(
                              fontSize: 12.5, color: kcRedSoft))),
                      if (pm.problems.length > 4)
                        Text('و ${pm.problems.length - 4} كمان',
                            style: TextStyle(
                                fontSize: 12.5, color: kcRedSoft)),
                    ],
                  ),
                ),
              ],
              const SizedBox(height: 6),
              Row(
                children: [
                  TextButton(
                    onPressed: () => setState(() {
                      picked = today;
                      month = DateTime(today.year, today.month);
                    }),
                    child: const Text('النهارده'),
                  ),
                  const Spacer(),
                  TextButton(
                    onPressed: () => Navigator.pop(context),
                    child: const Text('إلغاء'),
                  ),
                  const SizedBox(width: 4),
                  FilledButton(
                    onPressed: () => Navigator.pop(context, picked),
                    child: const Text('موافق'),
                  ),
                ],
              ),
            ],
          ),
        ),
      ),
    );
  }

  Widget _cell(DateTime? d, DateTime today) {
    if (d == null) return const SizedBox(height: 44);
    final enabled = _inRange(d);
    final m = enabled ? _mark(d) : null;
    final isSel = d == picked;
    final isToday = d == today;
    Color? fill;
    Color border = Colors.transparent;
    Color text = enabled ? kcT : kcT24;
    if (m != null && m.hasProblem) {
      fill = _red.withOpacity(0.30);
      border = _red;
      text = kcRedSofter;
    } else if (m != null && m.records > 0) {
      fill = _blue.withOpacity(0.22);
      border = _blue.withOpacity(0.6);
    }
    if (isToday && border == Colors.transparent) border = kcT70;
    if (isSel) {
      fill = (m != null && m.hasProblem) ? _red : _green;
      border = isToday ? kcT : fill;
      text = Colors.black;
    }
    if (d.weekday == DateTime.friday && !isSel && fill == null) {
      text = enabled ? kcT38 : kcT24;
    }
    return SizedBox(
      height: 44,
      child: Center(
        child: InkWell(
          customBorder: const CircleBorder(),
          onTap: enabled ? () => setState(() => picked = d) : null,
          child: Container(
            width: 38,
            height: 38,
            alignment: Alignment.center,
            decoration: BoxDecoration(
              shape: BoxShape.circle,
              color: fill,
              border: Border.all(color: border, width: isToday ? 2 : 1.4),
            ),
            child: Text('${d.day}',
                style: TextStyle(
                    fontSize: 15,
                    fontWeight:
                        isSel || isToday ? FontWeight.bold : FontWeight.normal,
                    color: text)),
          ),
        ),
      ),
    );
  }
}

// ==================== 1. DAILY TAB ====================

/// تأكيد قبل مسح سجل — المسح بضغطة واحدة كان بدون رجعة. بيرجع true لو اتمسح.
Future<bool> confirmDeleteRecordDialog(BuildContext context, DailyRecord r,
    Future<void> Function(String, {bool wholeGroup}) onDelete,
    {List<DailyRecord>? records}) async {
  final dt = DateTime.tryParse(r.date);
  final whole = records == null
      ? const <DailyRecord>[]
      : wholeLeaveRequestRecords(records, r);
  final ok = await showDialog<bool>(
    context: context,
    builder: (ctx) => AlertDialog(
      backgroundColor: kcSurf,
      title: const Text('تأكيد المسح',
          style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
      content: Text(whole.length > 1
          ? 'ده أول يوم في طلب ${r.type} ${whole.length} أيام متتالية لـ ${appName(r.employeeName)}.\nإلغاؤه هيلغي الطلب كله ويتشال من كل الأيام. متأكد؟'
          : 'مسح "${r.type}" لـ ${appName(r.employeeName)}${dt != null ? ' يوم ${weekdayName(dt)} ${formatArabicDate(dt)}' : ''}؟'),
      actions: [
        TextButton(
            onPressed: () => Navigator.pop(ctx, false),
            child: const Text('إلغاء')),
        FilledButton(
          style: FilledButton.styleFrom(
              backgroundColor: const Color(0xFFDC2626)),
          onPressed: () => Navigator.pop(ctx, true),
          child: Text(whole.length > 1 ? 'إلغاء الطلب كله' : 'مسح'),
        ),
      ],
    ),
  );
  if (ok != true) return false;
  await onDelete(r.id);
  return true;
}

/// أيام الفترة من غير الجمعة (الجمعة إجازة رسمية ومش بتتحسب).
List<DateTime> recordRangeDays(DateTime from, DateTime to) {
  final out = <DateTime>[];
  var d = DateTime(from.year, from.month, from.day);
  final end = DateTime(to.year, to.month, to.day);
  while (!d.isAfter(end)) {
    if (d.weekday != DateTime.friday) out.add(d);
    d = addDays(d, 1);
  }
  return out;
}

/// سجل موجود لنفس الشخص في نفس اليوم يتعارض مع الجديد
/// (نفس النوع، أو إجازة/غياب فوق إجازة/غياب).
DailyRecord? recordConflictFor(
    List<DailyRecord> records, String empId, String date, String type,
    {String? ignoreId, String? unit}) {
  for (final e in records) {
    if (e.id == ignoreId) continue;
    if (e.employeeId != empId || e.date != date) continue;
    if (e.type == type && (type != 'تكليف' || e.unit == unit)) return e;
    if (isLeaveType(e.type) && isLeaveType(type)) return e;
  }
  return null;
}

/// بيرجع true بعد ما الحفظ يخلص فعلاً (عشان شاشة المتواجدين تتحدّث).
/// v21: شاشة «تسجيل حالة / تكليف» — نفس الشاشة بالظبط، بقت دالة عامة
/// عشان تتفتح من اليومية ومن الملف الشخصي للموظف بنفس الحفظ والتحذيرات.
Future<bool> showRecordDialog(
  BuildContext context, {
  required List<Employee> employees,
  required List<DailyRecord> records,
  required List<String> jokerNames,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required bool rotationSwapped,
  required DateTime initialDate,
  required Future<void> Function(DailyRecord) onAdd,
  required Future<void> Function(List<DailyRecord>) onAddMany,
  required Future<void> Function(String, DailyRecord) onUpdate,
  required Future<void> Function(String, {bool wholeGroup}) onDelete,
  required void Function(String, {bool isError}) onNotify,
  void Function(DateTime)? onSavedDate,
  DailyRecord? editing,
  Employee? presetEmp,
  String? presetType,
  String? presetTaskUnit,
}) {
  if (employees.isEmpty) {
    onNotify('التيم فاضي — رجّع النسخة الاحتياطية أو ضيف الأفراد من «التيم» الأول',
        isError: true);
    return Future.value(false);
  }
  final done = Completer<bool>();
  var saving = false;
  void finish() {
    if (!done.isCompleted) done.complete(true);
  }

  Employee selectedEmp = presetEmp ?? employees.first;
  if (editing != null) {
    final m = employees.where((e) => e.id == editing.employeeId);
    if (m.isEmpty) {
      onNotify('الفرد ده اتمسح من التيم — امسح السجل وسجّله من جديد',
          isError: true);
      return Future.value(false);
    }
    selectedEmp = m.first;
  }
  DateTime recordDate = editing != null
      ? (DateTime.tryParse(editing.date) ?? initialDate)
      : initialDate;
  String selectedType = editing?.type ?? presetType ?? 'اعتيادي';
  String coveredBy = editing?.coveredBy ?? '';
  String taskUnit =
      (presetTaskUnit != null && baseUnitNames.contains(presetTaskUnit))
          ? presetTaskUnit
          : uiUnitNames.first;
  String taskSubType = 'تغطية';
  final taskSubTypes = ['تغطية', 'احتياطي', 'طوارئ'];
  final reasonCtrl = TextEditingController();
  final notesCtrl = TextEditingController(text: editing?.notes ?? '');
  if (editing != null) {
    if (editing.type == 'تكليف') {
      final u = matchUnitKeyGlobal(editing.unit);
      if (u != null && baseUnitNames.contains(u)) taskUnit = u;
      if (taskSubTypes.contains(editing.penaltyReason)) {
        taskSubType = editing.penaltyReason;
      }
    } else {
      reasonCtrl.text = editing.penaltyReason;
    }
  }
  bool multiDay = false;
  DateTime toDate = recordDate;
  final types = [
    'اعتيادي',
    'عارضة',
    'مرضي',
    'غياب',
    'تكليف',
    'تأخير',
    'جزاء إداري'
  ];
  final jokers = employees
      .where((e) => isJokerRole(e.role) || e.showInJokerTable)
      .map((e) => shortName(e.name))
      .toSet()
      .toList();
  // v14: حالة كل جوكر في يوم السجل (متاح / مشغول) — بتتحسب مرة لكل يوم
  String statusIso = '';
  Map<String, JokerDayStatus> statusByJoker = {};
  Map<String, JokerDayStatus> jokerStatuses(DateTime d) {
    final iso = formatDateIso(d);
    if (iso == statusIso) return statusByJoker;
    statusIso = iso;
    final map = <String, JokerDayStatus>{};
    try {
      final others = records.where((r) => r.id != editing?.id).toList();
      final dayRecs = others.where((r) => r.date == iso).toList();
      final roster = computeUnitRoster(
        date: d,
        dayRecords: dayRecs,
        employees: employees,
        records: others,
        jokerNames: jokerNames,
        weeklyJokers: weeklyJokers,
        rotationSwapped: rotationSwapped,
      );
      final sheet = jokerSheetDayMapFor(
        date: d,
        employees: employees,
        records: others,
        jokerNames: jokerNames,
        weeklyJokers: weeklyJokers,
        rotationSwapped: rotationSwapped,
      );
      final reserve = {
        for (final e in sheet.entries)
          if (e.value.trim() == 'احتياطي') normalizeAr(shortName(e.key))
      };
      for (final j in jokers) {
        map[j] = jokerDayStatusFor(
            joker: j, dayRecords: dayRecs, roster: roster, reserveNames: reserve);
      }
    } catch (_) {
      // لو حصل أي خطأ القايمة بتظهر بالأسماء بس زي الأول
    }
    statusByJoker = map;
    return map;
  }

  showModalBottomSheet<void>(
    context: context,
    isScrollControlled: true,
    backgroundColor: kcSurf,
    shape: const RoundedRectangleBorder(
      borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
    ),
    builder: (ctx) => StatefulBuilder(
      builder: (ctx, setModal) {
        final yr = leaveYearOf(recordDate);
        final usedAnnual =
            usedLeaveInYear(selectedEmp, records, 'اعتيادي', yr);
        final usedCasual =
            usedLeaveInYear(selectedEmp, records, 'عارضة', yr);
        final remAnnual = annualBalanceFor(selectedEmp, yr) - usedAnnual;
        final remCasual = casualBalanceFor(selectedEmp, yr) - usedCasual;
        final lowWarning = (selectedType == 'اعتيادي' && remAnnual <= 0) ||
            (selectedType == 'عارضة' && remCasual <= 0);
        final isTask = selectedType == 'تكليف';

        return Padding(
          padding: EdgeInsets.only(
            right: 20,
            left: 20,
            top: 20,
            bottom: MediaQuery.of(ctx).viewInsets.bottom + 24,
          ),
          child: SingleChildScrollView(
            child: Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.stretch,
              children: [
                Row(
                  mainAxisAlignment: MainAxisAlignment.spaceBetween,
                  children: [
                    Text(
                      editing != null ? 'تعديل السجل' : 'تسجيل حالة / تكليف',
                      style: const TextStyle(
                          fontSize: 18, fontWeight: FontWeight.bold),
                    ),
                    OutlinedButton.icon(
                      onPressed: () async {
                        final picked = await showArabicDatePicker(
                          context: ctx,
                          initialDate: recordDate,
                          markFor: (d) => dayMarkFor(date: d, employees: employees, records: records, jokerNames: jokerNames, weeklyJokers: weeklyJokers, rotationSwapped: rotationSwapped),
                        );
                        if (picked != null) {
                          setModal(() {
                            recordDate = picked;
                            if (toDate.isBefore(picked)) toDate = picked;
                          });
                        }
                      },
                      icon: const Icon(Icons.calendar_today_rounded, size: 16),
                      label: Text(
                        '${weekdayName(recordDate)} ${recordDate.day}/${recordDate.month}',
                        style: const TextStyle(fontSize: 12.5),
                      ),
                    ),
                  ],
                ),
                const SizedBox(height: 14),
                DropdownButtonFormField<Employee>(
                  initialValue: selectedEmp,
                  isExpanded: true,
                  decoration: const InputDecoration(
                    labelText: 'الموظف / الجوكر',
                    border: OutlineInputBorder(),
                  ),
                  items: employees
                      .map((e) => DropdownMenuItem(
                            value: e,
                            child: Text('${appName(e.name)} (${e.unit})'),
                          ))
                      .toList(),
                  onChanged: (v) {
                    if (v != null) setModal(() => selectedEmp = v);
                  },
                ),
                const SizedBox(height: 8),
                if (!isTask)
                  Container(
                    padding: const EdgeInsets.symmetric(
                        horizontal: 12, vertical: 8),
                    decoration: BoxDecoration(
                      color: lowWarning
                          ? kcRed.withOpacity(0.18)
                          : kcT.withOpacity(0.05),
                      borderRadius: BorderRadius.circular(10),
                      border: Border.all(
                          color:
                              lowWarning ? kcRed : kcT12),
                    ),
                    child: Text(
                      'رصيد $yr المتبقي: اعتيادي ($remAnnual / ${annualBalanceFor(selectedEmp, yr)}) • عارضة ($remCasual / ${casualBalanceFor(selectedEmp, yr)})${lowWarning ? '\n⚠️ تنبيه: الرصيد منتهي!' : ''}',
                      style: TextStyle(
                        fontSize: 12.5,
                        color: lowWarning ? kcRed : kcT70,
                        fontWeight:
                            lowWarning ? FontWeight.bold : FontWeight.normal,
                      ),
                    ),
                  ),
                const SizedBox(height: 12),
                Wrap(
                  spacing: 8,
                  runSpacing: 8,
                  children: types.map((t) {
                    final active = selectedType == t;
                    return ChoiceChip(
                      label: Text(t),
                      selected: active,
                      selectedColor: t == 'تكليف'
                          ? kcAmber
                          : kcPri,
                      onSelected: (_) => setModal(() => selectedType = t),
                    );
                  }).toList(),
                ),
                const SizedBox(height: 12),
                if (editing == null && isLeaveType(selectedType)) ...[
                  SwitchListTile(
                    value: multiDay,
                    contentPadding: EdgeInsets.zero,
                    dense: true,
                    title: const Text('أكتر من يوم (من ... لحد ...)',
                        style: TextStyle(fontSize: 13)),
                    onChanged: (v) => setModal(() {
                      multiDay = v;
                      if (toDate.isBefore(recordDate)) toDate = recordDate;
                    }),
                  ),
                  if (multiDay) ...[
                    OutlinedButton.icon(
                      onPressed: () async {
                        final picked = await showArabicDatePicker(
                          context: ctx,
                          initialDate:
                              toDate.isBefore(recordDate) ? recordDate : toDate,
                          firstDate: recordDate,
                          markFor: (d) => dayMarkFor(date: d, employees: employees, records: records, jokerNames: jokerNames, weeklyJokers: weeklyJokers, rotationSwapped: rotationSwapped),
                          title: 'لحد يوم',
                        );
                        if (picked != null) setModal(() => toDate = picked);
                      },
                      icon: const Icon(Icons.event_rounded, size: 16),
                      label: Text(
                          'لحد: ${weekdayName(toDate)} ${toDate.day}/${toDate.month}'),
                    ),
                    Builder(builder: (_) {
                      final days = recordRangeDays(recordDate, toDate);
                      final taken = days
                          .where((d) =>
                              recordConflictFor(records, selectedEmp.id, formatDateIso(d),
                                  selectedType) !=
                              null)
                          .length;
                      return Padding(
                        padding: const EdgeInsets.symmetric(vertical: 6),
                        child: Text(
                          'هيتسجل ${days.length - taken} يوم ${selectedType} (من غير الجمعة)${taken > 0 ? ' • $taken يوم متسجل قبل كده هيتعدّى' : ''}',
                          style: TextStyle(
                              fontSize: 12.5,
                              fontWeight: FontWeight.bold,
                              color: kcPri),
                        ),
                      );
                    }),
                  ],
                  const SizedBox(height: 6),
                ],
                if (isTask) ...[
                  Padding(
                    padding: EdgeInsets.only(bottom: 6),
                    child: Text(
                      'نوع التكليف:',
                      style: TextStyle(fontSize: 12.5, color: kcT70),
                    ),
                  ),
                  Wrap(
                    spacing: 8,
                    runSpacing: 8,
                    children: taskSubTypes.map((st) {
                      final active = taskSubType == st;
                      return ChoiceChip(
                        label: Text(st),
                        selected: active,
                        selectedColor: st == 'طوارئ'
                            ? kcRed
                            : st == 'احتياطي'
                                ? kcInfo
                                : kcAmber,
                        onSelected: (_) => setModal(() => taskSubType = st),
                      );
                    }).toList(),
                  ),
                  const SizedBox(height: 12),
                  DropdownButtonFormField<String>(
                    initialValue: taskUnit,
                    decoration: const InputDecoration(
                      labelText: 'الوحدة المكلف بتغطيتها',
                      border: OutlineInputBorder(),
                    ),
                    items: uiUnitNames
                        .map(
                            (u) => DropdownMenuItem(value: u, child: Text(u)))
                        .toList(),
                    onChanged: (v) {
                      if (v != null) setModal(() => taskUnit = v);
                    },
                  ),
                  const SizedBox(height: 10),
                ] else if (jokers.isNotEmpty) ...[
                  DropdownButtonFormField<String>(
                    initialValue: coveredBy.isEmpty || !jokers.contains(coveredBy)
                        ? null
                        : coveredBy,
                    isExpanded: true,
                    decoration: const InputDecoration(
                      labelText: 'تغطية بواسطة (اختياري)',
                      border: OutlineInputBorder(),
                    ),
                    // v14: الاختيار بيظهر بالاسم بس، والقايمة فيها الحالة جنب كل اسم
                    selectedItemBuilder: (_) => [
                      const Align(
                          alignment: AlignmentDirectional.centerStart,
                          child: Text('بدون تغطية')),
                      ...jokers.map((j) => Align(
                          alignment: AlignmentDirectional.centerStart,
                          child: Text(j, overflow: TextOverflow.ellipsis))),
                    ],
                    items: [
                      const DropdownMenuItem(
                          value: '', child: Text('بدون تغطية')),
                      ...jokers.map((j) {
                        final st = jokerStatuses(recordDate)[j];
                        if (st == null) {
                          return DropdownMenuItem(value: j, child: Text(j));
                        }
                        final c = !st.busy
                            ? kcOk
                            : st.onLeave
                                ? kcRed
                                : kcOrange;
                        return DropdownMenuItem(
                          value: j,
                          child: Row(
                            children: [
                              Expanded(
                                  child: Text(j,
                                      overflow: TextOverflow.ellipsis)),
                              const SizedBox(width: 8),
                              Flexible(
                                child: Container(
                                  padding: const EdgeInsets.symmetric(
                                      horizontal: 8, vertical: 2),
                                  decoration: BoxDecoration(
                                    color: c.withOpacity(0.15),
                                    borderRadius: BorderRadius.circular(8),
                                    border: Border.all(
                                        color: c.withOpacity(0.6)),
                                  ),
                                  child: Text(st.label,
                                      maxLines: 1,
                                      overflow: TextOverflow.ellipsis,
                                      style: TextStyle(
                                          fontSize: 12.5,
                                          fontWeight: FontWeight.bold,
                                          color: c)),
                                ),
                              ),
                            ],
                          ),
                        );
                      }),
                    ],
                    onChanged: (v) => setModal(() => coveredBy = v ?? ''),
                  ),
                  const SizedBox(height: 10),
                ],
                if (selectedType == 'جزاء إداري' || selectedType == 'تأخير')
                  Padding(
                    padding: const EdgeInsets.only(bottom: 10),
                    child: TextField(
                      controller: reasonCtrl,
                      decoration: const InputDecoration(
                        labelText: 'سبب الجزاء / تفاصيل التأخير',
                        border: OutlineInputBorder(),
                      ),
                    ),
                  ),
                TextField(
                  controller: notesCtrl,
                  decoration: InputDecoration(
                    labelText: isTask
                        ? 'سبب التكليف (مثلاً: إجازة طارئة)'
                        : 'ملاحظات إضافية',
                    border: const OutlineInputBorder(),
                  ),
                ),
                const SizedBox(height: 16),
                FilledButton.icon(
                  onPressed: () async {
                    // v19: تحذير لو المكلّف / اللي هيغطي متسجل في مكان تاني نفس اليوم (مش بيمنع)
                    // + طلب أحمد ٣١/١٢: تنبيه لو التسجيل ده هيقلل عدد وحدة تحت المطلوب.
                    final who = isTask
                        ? shortName(selectedEmp.name)
                        : coveredBy.trim();
                    {
                      final dates = (editing == null &&
                              multiDay &&
                              isLeaveType(selectedType))
                          ? recordRangeDays(recordDate, toDate).take(31).toList()
                          : [recordDate];
                      final others = records
                          .where((r) => r.id != editing?.id)
                          .toList();
                      final msgs = <String>[];
                      for (final d in dates) {
                        final iso = formatDateIso(d);
                        String prefix(String m) => dates.length > 1
                            ? '${formatArabicDate(d)}: $m'
                            : m;
                        if (who.isNotEmpty) {
                          var sheet = <String, String>{};
                          try {
                            sheet = jokerSheetDayMapFor(
                              date: d,
                              employees: employees,
                              records: others,
                              jokerNames: jokerNames,
                              weeklyJokers: weeklyJokers,
                              rotationSwapped: rotationSwapped,
                            );
                          } catch (_) {}
                          final c = personDayConflicts(
                            person: who,
                            dayRecords:
                                others.where((r) => r.date == iso).toList(),
                            sheet: sheet,
                            targetUnit: isTask ? taskUnit : selectedEmp.unit,
                            selfTask: isTask,
                          );
                          for (final m in c) {
                            msgs.add(prefix('${appName(who)}: $m'));
                          }
                        }
                        // عدد الوحدة: نقارن اللوحة قبل التسجيل وبعده (سجل مؤقت)
                        final already = editing == null &&
                            multiDay &&
                            isLeaveType(selectedType) &&
                            recordConflictFor(records, selectedEmp.id, iso,
                                    selectedType) !=
                                null;
                        if (!already) {
                          try {
                            final provisional = DailyRecord(
                              id: '_provisional',
                              date: iso,
                              employeeId: selectedEmp.id,
                              employeeName: shortName(selectedEmp.name),
                              unit: isTask ? taskUnit : selectedEmp.unit,
                              type: selectedType,
                              penaltyReason:
                                  isTask ? taskSubType : reasonCtrl.text.trim(),
                              coveredBy: isTask ? '' : coveredBy,
                            );
                            for (final m in unitCountDropWarnings(
                              date: d,
                              employees: employees,
                              recordsBefore: others,
                              recordsAfter: [...others, provisional],
                              jokerNames: jokerNames,
                              weeklyJokers: weeklyJokers,
                              rotationSwapped: rotationSwapped,
                            )) {
                              msgs.add(prefix(m));
                            }
                          } catch (_) {}
                        }
                      }
                      if (msgs.isNotEmpty) {
                        final go = await showDialog<bool>(
                          context: ctx,
                          builder: (dctx) => AlertDialog(
                            backgroundColor: kcSurf,
                            title: const Text('خد بالك'),
                            content: SingleChildScrollView(
                              child: Text(
                                  '${msgs.take(12).map((m) => '• $m').join('\n')}${msgs.length > 12 ? '\n…' : ''}'),
                            ),
                            actions: [
                              TextButton(
                                  onPressed: () => Navigator.pop(dctx, false),
                                  child: const Text('ارجع')),
                              FilledButton(
                                  onPressed: () => Navigator.pop(dctx, true),
                                  child: const Text('سجّل برضو')),
                            ],
                          ),
                        );
                        if (go != true) return;
                        if (!ctx.mounted) return;
                      }
                    }
                    DailyRecord build(DateTime d, String id,
                            {String groupId = '', bool groupStart = false}) =>
                        DailyRecord(
                          id: id,
                          date: formatDateIso(d),
                          employeeId: selectedEmp.id,
                          employeeName: shortName(selectedEmp.name),
                          unit: isTask ? taskUnit : selectedEmp.unit,
                          type: selectedType,
                          penaltyReason:
                              isTask ? taskSubType : reasonCtrl.text.trim(),
                          notes: notesCtrl.text.trim(),
                          coveredBy: isTask ? '' : coveredBy,
                          groupId: groupId.isNotEmpty
                              ? groupId
                              : (editing == null
                                  ? ''
                                  : recordGroupId(editing)),
                          groupStart: groupId.isNotEmpty
                              ? groupStart
                              : (editing != null &&
                                  isRecordGroupStart(editing)),
                        );
                    final baseId =
                        DateTime.now().millisecondsSinceEpoch.toString();
                    // فترة: سجل لكل يوم من غير الجمعة، ونعدّي الأيام المتسجلة
                    if (editing == null &&
                        multiDay &&
                        isLeaveType(selectedType)) {
                      final days = recordRangeDays(recordDate, toDate)
                          .where((d) =>
                              recordConflictFor(records, selectedEmp.id, formatDateIso(d),
                                  selectedType) ==
                              null)
                          .toList();
                      if (days.isEmpty) {
                        onNotify('كل الأيام دي متسجلة قبل كده',
                            isError: true);
                        return;
                      }
                      final list = <DailyRecord>[
                        for (var i = 0; i < days.length; i++)
                          build(days[i], '${baseId}_$i',
                              groupId: baseId, groupStart: i == 0),
                      ];
                      onSavedDate?.call(recordDate);
                      saving = true;
                      Navigator.pop(ctx);
                      await onAddMany(list);
                      finish();
                      return;
                    }
                    final rec = build(recordDate, editing?.id ?? baseId);
                    final clash = recordConflictFor(records, 
                        rec.employeeId, rec.date, rec.type,
                        ignoreId: editing?.id, unit: rec.unit);
                    if (clash != null) {
                      final replace = await showDialog<bool>(
                        context: ctx,
                        builder: (dctx) => AlertDialog(
                          backgroundColor: kcSurf,
                          title: const Text('متسجل قبل كده'),
                          content: Text(
                              '${appName(clash.employeeName)} متسجل له «${clash.type}» في اليوم ده.\nتعدّل السجل القديم بالبيانات الجديدة؟'),
                          actions: [
                            TextButton(
                                onPressed: () => Navigator.pop(dctx, false),
                                child: const Text('إلغاء')),
                            FilledButton(
                                onPressed: () => Navigator.pop(dctx, true),
                                child: const Text('عدّل القديم')),
                          ],
                        ),
                      );
                      if (replace != true) return;
                      if (!ctx.mounted) return;
                      onSavedDate?.call(recordDate);
                      saving = true;
                      Navigator.pop(ctx);
                      if (editing != null) {
                        await onDelete(editing.id, wholeGroup: false);
                      }
                      await onUpdate(clash.id,
                          build(recordDate, clash.id));
                      finish();
                      return;
                    }
                    onSavedDate?.call(recordDate);
                    saving = true;
                    Navigator.pop(ctx);
                    if (editing != null) {
                      await onUpdate(editing.id, rec);
                    } else {
                      await onAdd(rec);
                    }
                    finish();
                  },
                  icon: const Icon(Icons.check_rounded),
                  label: Text(editing != null
                      ? 'حفظ التعديل'
                      : isTask
                          ? 'حفظ التكليف وربطه بالشيت'
                          : 'حفظ التسجيل'),
                ),
              ],
            ),
          ),
        );
      },
    ),
  ).then((_) {
    if (!saving && !done.isCompleted) done.complete(false);
  });
  return done.future;
}


class DailyTab extends StatefulWidget {
  final List<Employee> employees;
  final List<DailyRecord> records;
  final List<String> jokerNames;
  final Map<String, Map<String, Map<String, String>>> weeklyJokers;
  final bool rotationSwapped;
  final Future<void> Function(DailyRecord) onAdd;
  final Future<void> Function(String, {bool wholeGroup}) onDelete;
  final Future<void> Function(List<DailyRecord>) onAddMany;
  final Future<void> Function(String, DailyRecord) onUpdate;
  final void Function(String, {bool isError}) onNotify;
  final void Function(Employee)? onOpenProfile; // v21
  final VoidCallback? onShowToday;
  final VoidCallback? onUndo;

  const DailyTab({
    super.key,
    required this.employees,
    required this.records,
    required this.jokerNames,
    required this.weeklyJokers,
    required this.rotationSwapped,
    required this.onAdd,
    required this.onDelete,
    required this.onAddMany,
    required this.onUpdate,
    required this.onNotify,
    this.onOpenProfile,
    this.onShowToday,
    this.onUndo,
  });

  @override
  State<DailyTab> createState() => _DailyTabState();
}

class _DailyTabState extends State<DailyTab> {
  DateTime selectedDate = DateTime.now();

  /// v20: يوم قبل/بعد بالتقويم (مش ٢٤ ساعة).
  void _shiftDay(int n) => setState(() => selectedDate = addDays(selectedDate, n));
  // v17: الأقسام اللي بتتفتح وتتقفل (بتتفتكر)
  bool _boardOpen = true;
  bool _jokersOpen = true;
  bool _nextOpen = false;

  @override
  void initState() {
    super.initState();
    SharedPreferences.getInstance().then((p) {
      if (!mounted) return;
      setState(() {
        _boardOpen = p.getBool('a2r_v17_board_open') ?? true;
        _jokersOpen = p.getBool('a2r_v17_jokers_open') ?? true;
        _nextOpen = p.getBool('a2r_v17_next_open') ?? false;
      });
    });
  }

  Future<void> _saveOpen(String key, bool v) async {
    final p = await SharedPreferences.getInstance();
    await p.setBool(key, v);
  }

  /// v17: ضغطة طويلة على اسم ← نوع سريع ← نفس شاشة التسجيل متظبطة (نفس الحفظ بالظبط).
  Future<void> quickRecord(Employee emp) async {
    final t = await pickQuickRecordType(context, appName(emp.name));
    if (t == null || !mounted) return;
    final now = DateTime.now();
    setState(() => selectedDate = DateTime(now.year, now.month, now.day));
    await _openAddDialog(presetEmp: emp, presetType: t);
  }

  Employee? _empByName(String name) {
    final m = widget.employees.where((e) => samePerson(e.name, name));
    return m.isEmpty ? null : m.first;
  }

  Future<void> _shareTodayStatus() async {
    final text = todayStatusTextFor(
      date: selectedDate,
      employees: widget.employees,
      records: widget.records,
      jokerNames: widget.jokerNames,
      weeklyJokers: widget.weeklyJokers,
      rotationSwapped: widget.rotationSwapped,
    );
    await shareTextToWhatsApp(text);
    widget.onNotify('اتنسخت حالة النهارده — اختار واتساب من القايمة 📋');
  }

  Widget _sectionHead(String title, bool open, VoidCallback onTap,
      {Widget? trailing}) {
    return InkWell(
      onTap: onTap,
      borderRadius: BorderRadius.circular(10),
      child: Padding(
        padding: const EdgeInsets.symmetric(vertical: 6),
        child: Row(
          children: [
            Icon(open ? Icons.expand_less_rounded : Icons.expand_more_rounded,
                color: kcT54, size: 20),
            const SizedBox(width: 4),
            Expanded(
              child: Text(title,
                  style: const TextStyle(
                      fontWeight: FontWeight.bold, fontSize: 14)),
            ),
            if (trailing != null) trailing,
          ],
        ),
      ),
    );
  }

  /// v17: لوحة الوحدات النهارده — خانة لكل وحدة بلون حالتها.
  Widget _unitBoard(Map<String, List<Map<String, String>>> roster,
      List<DailyRecord> dayRecords) {
    final tiles = <Widget>[];
    for (final unit in uiUnitNames) {
      final isOff = currentRules.unitClosedOn(unit, selectedDate) ||
          selectedDate.weekday == DateTime.friday;
      final req = isOff ? 0 : currentRules.requiredIn(unit);
      final members = roster[unit] ?? [];
      final st = unitBoardState(
          closed: isOff, present: members.length, req: req, members: members);
      final fg = st == 'closed'
          ? kcT54
          : st == 'short'
              ? kcRed
              : st == 'cover'
                  ? kcAmber
                  : kcOk;
      final away = dayRecords
          .where((r) =>
              isLeaveType(r.type) && matchUnitKeyGlobal(r.unit) == unit)
          .map((r) => shortName(r.employeeName))
          .toList();
      tiles.add(InkWell(
        borderRadius: BorderRadius.circular(12),
        onTap: () => _openUnitRosterSheet(unit, req, isOff, members),
        child: Container(
          width: 104,
          padding: const EdgeInsets.all(8),
          decoration: BoxDecoration(
            color: fg.withOpacity(0.14),
            borderRadius: BorderRadius.circular(12),
            border: Border.all(color: fg.withOpacity(0.6)),
          ),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              Text(unit,
                  maxLines: 1,
                  overflow: TextOverflow.ellipsis,
                  style: const TextStyle(
                      fontSize: 12.5, fontWeight: FontWeight.bold)),
              const SizedBox(height: 2),
              Text(
                st == 'closed'
                    ? 'مقفولة'
                    : st == 'short'
                        ? 'ناقصة ${members.length}/$req'
                        : st == 'cover'
                            ? 'فيها تغطية ${members.length}/$req'
                            : 'كاملة ${members.length}/$req',
                style: TextStyle(
                    fontSize: 12.5, fontWeight: FontWeight.bold, color: fg),
              ),
              if (away.isNotEmpty)
                Text('إجازة: ${away.join('، ')}',
                    maxLines: 1,
                    overflow: TextOverflow.ellipsis,
                    style: TextStyle(fontSize: 12.5, color: kcT60)),
            ],
          ),
        ),
      ));
    }
    Widget dot(Color c, String t) => Row(mainAxisSize: MainAxisSize.min, children: [
          Container(
              width: 10,
              height: 10,
              decoration: BoxDecoration(color: c, shape: BoxShape.circle)),
          const SizedBox(width: 4),
          Text(t, style: TextStyle(fontSize: 12.5, color: kcT60)),
        ]);
    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        Wrap(spacing: 8, runSpacing: 8, children: tiles),
        const SizedBox(height: 6),
        Wrap(spacing: 10, runSpacing: 4, children: [
          dot(kcOk, 'كاملة'),
          dot(kcAmber, 'فيها حد بيغطي'),
          dot(kcRed, 'ناقصة'),
          dot(kcT54, 'مقفولة'),
        ]),
      ],
    );
  }

  /// v17: شريط الجواكر — كل جوكر النهارده فاضي/بيغطي/مكلّف/إجازة.
  Widget _jokerStrip(Map<String, List<Map<String, String>>> roster,
      List<DailyRecord> dayRecords) {
    final jm = jokerSheetDayMapFor(
      date: selectedDate,
      employees: widget.employees,
      records: widget.records,
      jokerNames: widget.jokerNames,
      weeklyJokers: widget.weeklyJokers,
      rotationSwapped: widget.rotationSwapped,
    );
    // v16: الجواكر الأول، وبعدهم «جواكر مؤقتين» تحت عنوان صغير
    final temps = tempJokerNames(widget.employees);
    bool isTemp(String j) => temps.any((t) => sameShort(t, j));
    final regular = widget.jokerNames.where((j) => !isTemp(j)).toList();
    final temp = widget.jokerNames.where(isTemp).toList();
    Widget chips(List<String> names) => Wrap(
      spacing: 6,
      runSpacing: 6,
      children: [
        for (final j in names)
          Builder(builder: (_) {
            final emp = _empByName(j);
            final st = jokerStripStatusFor(
                joker: j,
                dayRecords: dayRecords,
                roster: roster,
                sheetVal: jm[j] ?? '',
                emp: emp);
            final c = st.kind == 'leave'
                ? kcRed
                : st.kind == 'cover'
                    ? kcAmber
                    : st.kind == 'task'
                        ? kcOrange
                        : st.kind == 'home'
                            ? kcOk
                            : kcT60;
            return InkWell(
              borderRadius: BorderRadius.circular(10),
              onTap: emp == null ? null : () => quickRecord(emp),
              // v21: ضغطة طويلة على الجوكر ← ملفه الشخصي (الضغطة العادية زي ما هي)
              onLongPress: emp == null
                  ? null
                  : () => widget.onOpenProfile?.call(emp),
              child: Container(
                padding: const EdgeInsets.symmetric(horizontal: 10, vertical: 6),
                decoration: BoxDecoration(
                  color: c.withOpacity(0.14),
                  borderRadius: BorderRadius.circular(10),
                  border: Border.all(color: c.withOpacity(0.6)),
                ),
                child: Text('${appName(j)}: ${st.label}',
                    style: TextStyle(
                        fontSize: 12.5, fontWeight: FontWeight.bold, color: c)),
              ),
            );
          }),
      ],
    );
    if (temp.isEmpty) return chips(regular);
    return Column(
      crossAxisAlignment: CrossAxisAlignment.start,
      children: [
        if (regular.isNotEmpty) chips(regular),
        Padding(
          padding: EdgeInsets.only(top: regular.isEmpty ? 0 : 10, bottom: 6),
          child: Text('جواكر مؤقتين',
              style: TextStyle(
                  fontSize: 12.5, fontWeight: FontWeight.bold, color: kcT60)),
        ),
        chips(temp),
      ],
    );
  }

  /// v17: الأيام الجاية (٧ أيام) — مين إجازة أو متكلّف.
  Widget _upcoming() {
    final up = upcomingLeaves(widget.records, DateTime.now());
    if (up.isEmpty) {
      return Padding(
        padding: EdgeInsets.only(bottom: 6),
        child: Text('مفيش إجازات ولا تكليفات في الـ ٧ أيام الجاية',
            style: TextStyle(fontSize: 12.5, color: kcT54)),
      );
    }
    return Column(
      crossAxisAlignment: CrossAxisAlignment.start,
      children: [
        for (final e in up.entries) ...[
          Builder(builder: (_) {
            final dt = DateTime.parse(e.key);
            return Padding(
              padding: const EdgeInsets.only(top: 4, bottom: 2),
              child: Text('${weekdayName(dt)} ${formatArabicDate(dt)}',
                  style: TextStyle(
                      fontSize: 12.5,
                      fontWeight: FontWeight.bold,
                      color: kcPri)),
            );
          }),
          for (final r in e.value)
            Text(
              '• ${appName(r.employeeName)} (${r.unit}) — ${r.type}${r.coveredBy.isNotEmpty ? ' ← ${appName(r.coveredBy)}' : ''}',
              style: const TextStyle(fontSize: 12.5),
            ),
        ],
      ],
    );
  }

  DayMark _markFor(DateTime d) => dayMarkFor(
        date: d,
        employees: widget.employees,
        records: widget.records,
        jokerNames: widget.jokerNames,
        weeklyJokers: widget.weeklyJokers,
        rotationSwapped: widget.rotationSwapped,
      );

  Map<String, List<Map<String, String>>> _computeUnitRoster(
          List<DailyRecord> dayRecords) =>
      computeUnitRoster(
        date: selectedDate,
        dayRecords: dayRecords,
        employees: widget.employees,
        records: widget.records,
        jokerNames: widget.jokerNames,
        weeklyJokers: widget.weeklyJokers,
        rotationSwapped: widget.rotationSwapped,
      );

  /// بعد التعديل من شاشة المتواجدين: نفتحها تاني بالأرقام الجديدة.
  Future<void> _reopenRoster(String unit) async {
    await WidgetsBinding.instance.endOfFrame;
    if (!mounted) return;
    final iso = formatDateIso(selectedDate);
    final dayRecords = widget.records.where((r) => r.date == iso).toList();
    final roster = _computeUnitRoster(dayRecords);
    final isOff = currentRules.unitClosedOn(unit, selectedDate);
    final req = isOff ? 0 : currentRules.requiredIn(unit);
    _openUnitRosterSheet(unit, req, isOff, roster[unit] ?? []);
  }

  String? _baseUnitFor(String unit) {
    if (baseUnitNames.contains(unit)) return unit;
    for (final b in baseUnitNames) {
      if (normalizeAr(b) == normalizeAr(unit)) return b;
    }
    final k = matchUnitKeyGlobal(unit);
    return (k != null && baseUnitNames.contains(k)) ? k : null;
  }

  /// الضغط على فرد في شاشة المتواجدين: تعديل سجله النهارده، أو إجازة/غياب، أو نقله.
  Future<void> _rosterPersonActions(
      BuildContext sheetCtx, String unit, Map<String, String> m) async {
    final name = m['name'] ?? '';
    final emps =
        widget.employees.where((e) => samePerson(e.name, name)).toList();
    final iso = formatDateIso(selectedDate);
    final recs = widget.records
        .where((r) =>
            r.date == iso &&
            (samePerson(r.employeeName, name) ||
                (r.coveredBy.isNotEmpty && samePerson(r.coveredBy, name))))
        .toList();
    final choice = await showModalBottomSheet<String>(
      context: context,
      backgroundColor: kcSurf,
      shape: const RoundedRectangleBorder(
        borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
      ),
      builder: (c) => SafeArea(
        child: Column(
          mainAxisSize: MainAxisSize.min,
          children: [
            Padding(
              padding: const EdgeInsets.fromLTRB(20, 16, 20, 4),
              child: Text(name,
                  style: const TextStyle(
                      fontSize: 17, fontWeight: FontWeight.bold)),
            ),
            for (final r in recs)
              ListTile(
                leading: const Icon(Icons.edit_note_rounded),
                title: Text(r.coveredBy.isNotEmpty &&
                        samePerson(r.coveredBy, name) &&
                        !samePerson(r.employeeName, name)
                    ? 'تعديل التغطية (مكان ${appName(r.employeeName)})'
                    : 'تعديل سجله النهارده: ${r.type}'),
                onTap: () => Navigator.pop(c, 'edit:${r.id}'),
              ),
            if (emps.isNotEmpty) ...[
              ListTile(
                leading: const Icon(Icons.person_rounded),
                title: const Text('الملف الشخصي'),
                onTap: () => Navigator.pop(c, 'profile'),
              ),
              ListTile(
                leading: const Icon(Icons.event_busy_rounded),
                title: const Text('إجازة / غياب النهارده'),
                onTap: () => Navigator.pop(c, 'leave'),
              ),
              ListTile(
                leading: const Icon(Icons.swap_horiz_rounded),
                title: const Text('نقله لوحدة تانية النهارده (تكليف)'),
                onTap: () => Navigator.pop(c, 'task'),
              ),
            ],
            if (recs.isEmpty && emps.isEmpty)
              Padding(
                padding: EdgeInsets.all(16),
                child: Text('الاسم ده مش موجود في التيم',
                    style: TextStyle(color: kcT60)),
              ),
            const SizedBox(height: 8),
          ],
        ),
      ),
    );
    if (choice == null || !mounted) return;
    if (sheetCtx.mounted) Navigator.pop(sheetCtx);
    if (choice == 'profile') {
      if (emps.isNotEmpty) widget.onOpenProfile?.call(emps.first);
      return;
    }
    var saved = false;
    if (choice.startsWith('edit:')) {
      final id = choice.substring(5);
      final r = recs.where((x) => x.id == id);
      if (r.isNotEmpty) saved = await _openAddDialog(editing: r.first);
    } else if (choice == 'leave') {
      saved = await _openAddDialog(presetEmp: emps.first, presetType: 'اعتيادي');
    } else if (choice == 'task') {
      saved = await _openAddDialog(presetEmp: emps.first, presetType: 'تكليف');
    }
    if (saved) await _reopenRoster(unit);
  }

  /// زرار «ضيف حد هنا»: تكليف للوحدة دي النهارده، الجوكر الأول الفاضي متختار.
  Future<void> _rosterAddPerson(
      BuildContext sheetCtx, String unit, List<Map<String, String>> members) async {
    if (widget.employees.isEmpty) return;
    final here = members.map((m) => m['name'] ?? '').toList();
    final candidates = widget.employees
        .where((e) => e.role != 'مشرف' && !here.any((h) => samePerson(h, e.name)))
        .toList();
    final jokerFirst = candidates.where((e) => isJokerRole(e.role)).toList();
    final pick = jokerFirst.isNotEmpty
        ? jokerFirst.first
        : (candidates.isNotEmpty ? candidates.first : widget.employees.first);
    if (sheetCtx.mounted) Navigator.pop(sheetCtx);
    final saved = await _openAddDialog(
        presetEmp: pick,
        presetType: 'تكليف',
        presetTaskUnit: _baseUnitFor(unit));
    if (saved) await _reopenRoster(unit);
  }

  void _openUnitRosterSheet(
      String unit, int req, bool isOff, List<Map<String, String>> members) {
    showModalBottomSheet(
      context: context,
      backgroundColor: kcSurf,
      shape: const RoundedRectangleBorder(
        borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
      ),
      builder: (ctx) => Padding(
        padding: const EdgeInsets.fromLTRB(20, 20, 20, 28),
        child: Column(
          mainAxisSize: MainAxisSize.min,
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Row(
              mainAxisAlignment: MainAxisAlignment.spaceBetween,
              children: [
                Text(
                  'المتواجدين في $unit',
                  style: const TextStyle(
                      fontSize: 18, fontWeight: FontWeight.bold),
                ),
                Container(
                  padding:
                      const EdgeInsets.symmetric(horizontal: 10, vertical: 4),
                  decoration: BoxDecoration(
                    color: isOff
                        ? kcInfo.withOpacity(0.2)
                        : members.length >= req
                            ? kcOk.withOpacity(0.2)
                            : kcRed.withOpacity(0.2),
                    borderRadius: BorderRadius.circular(10),
                  ),
                  child: Text(
                    isOff ? 'إجازة رسمية' : '${members.length} / $req',
                    style: TextStyle(
                      fontWeight: FontWeight.bold,
                      color: isOff
                          ? kcInfo
                          : members.length >= req
                              ? kcOk
                              : kcRed,
                    ),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 6),
            Text(
              '${weekdayName(selectedDate)} - ${formatArabicDate(selectedDate)}',
              style: TextStyle(fontSize: 12.5, color: kcT60),
            ),
            const SizedBox(height: 4),
            Row(
              children: [
                Expanded(
                  child: Text('اضغط على أي اسم عشان تعدّله النهارده',
                      style: TextStyle(fontSize: 12.5, color: kcT38)),
                ),
                TextButton.icon(
                  onPressed: () => _rosterAddPerson(ctx, unit, members),
                  icon: const Icon(Icons.person_add_alt_1_rounded, size: 18),
                  label: const Text('ضيف حد هنا'),
                ),
              ],
            ),
            Divider(height: 22, color: kcT12),
            if (members.isEmpty)
              Padding(
                padding: const EdgeInsets.symmetric(vertical: 20),
                child: Center(
                  child: Text(
                    isOff
                        ? 'الوحدة إجازة رسمية اليوم'
                        : 'لا يوجد أفراد متواجدين في هذه الوحدة حالياً',
                    style: TextStyle(color: kcT60),
                  ),
                ),
              )
            else
              Flexible(
                child: ListView.separated(
                  shrinkWrap: true,
                  itemCount: members.length,
                  separatorBuilder: (_, __) =>
                      Divider(height: 1, color: kcT10),
                  itemBuilder: (_, i) {
                    final m = members[i];
                    final tag = m['tag'] ?? '';
                    final isCov = tag.contains('تغطية');
                    final isRot = tag.contains('تناوب');
                    return ListTile(
                      dense: true,
                      contentPadding: EdgeInsets.zero,
                      onTap: () => _rosterPersonActions(ctx, unit, m),
                      leading: CircleAvatar(
                        radius: 16,
                        backgroundColor: isCov
                            ? kcAmber.withOpacity(0.2)
                            : isRot
                                ? kcInfo.withOpacity(0.2)
                                : kcPri.withOpacity(0.2),
                        child: Text(
                          '${i + 1}',
                          style: const TextStyle(
                              fontSize: 12.5, fontWeight: FontWeight.bold),
                        ),
                      ),
                      title: Text(
                        m['name'] ?? '',
                        style: const TextStyle(fontWeight: FontWeight.bold),
                      ),
                      trailing: Container(
                        padding: const EdgeInsets.symmetric(
                            horizontal: 8, vertical: 4),
                        decoration: BoxDecoration(
                          color: isCov
                              ? kcAmber.withOpacity(0.18)
                              : isRot
                                  ? kcInfo.withOpacity(0.18)
                                  : kcT10,
                          borderRadius: BorderRadius.circular(8),
                        ),
                        child: Text(
                          tag,
                          style: TextStyle(
                            fontSize: 12.5,
                            fontWeight: FontWeight.bold,
                            color: isCov
                                ? kcAmber
                                : isRot
                                    ? kcInfo
                                    : kcT70,
                          ),
                        ),
                      ),
                    );
                  },
                ),
              ),
          ],
        ),
      ),
    );
  }

  List<String> _detectDailyConflicts(List<DailyRecord> dayRecords) {
    final iso = formatDateIso(selectedDate);
    final out = <String>[
      ...detectDailyConflicts(selectedDate, dayRecords),
      ...notTogetherWarnings(iso, widget.records, currentRules),
    ];
    if (dayRecords.isNotEmpty) {
      out.addAll(apartWarnings(_computeUnitRoster(dayRecords), currentRules));
    }
    return out.toSet().toList();
  }

  Future<void> _copyDailyWhatsApp(List<DailyRecord> dayRecords) async {
    final sb = StringBuffer();
    sb.writeln(
        '📅 *تقرير التمام اليومي — ${weekdayName(selectedDate)} ${formatArabicDate(selectedDate)}*');
    sb.writeln('━━━━━━━━━━━━━━━━');
    for (final cm in currentRules.closureRules()) {
      final cwd = cm['closureWeekday'] is int
          ? cm['closureWeekday'] as int
          : int.tryParse('${cm['closureWeekday'] ?? ''}') ?? DateTime.saturday;
      if (selectedDate.weekday != cwd) continue;
      final cuRaw = '${cm['closureUnit'] ?? ''}'.trim();
      final cmv = '${cm['closureMoveTo'] ?? ''}'.trim();
      final cu = cuRaw.startsWith('مجمع ') ? cuRaw.substring(5) : cuRaw;
      sb.writeln(
          'ℹ️ *ملاحظة ${weekdayName(selectedDate)}:* $cu إجازة رسمية${currentRules.saturdayAbisName.isEmpty || selectedDate.weekday != DateTime.saturday ? '' : ' (${shortName(currentRules.saturdayAbisName)} في $cmv)'}');
    }
    if (dayRecords.isEmpty) {
      sb.writeln('✅ *التمام مكتمل — لا توجد إجازات أو غيابات اليوم*');
    } else {
      sb.writeln('📋 *الإجازات والحالات (${dayRecords.length}):*');
      for (final r in dayRecords) {
        final cov = r.coveredBy.isNotEmpty
            ? ' ← تغطية: *${appName(r.coveredBy)}*'
            : '';
        final note = r.notes.isNotEmpty ? ' (${r.notes})' : '';
        sb.writeln(
            '🔹 *${appName(r.employeeName)}* (${r.unit}) — ${r.type}$cov$note');
      }
    }
    if (selectedDate.weekday != DateTime.friday && widget.jokerNames.isNotEmpty) {
      final jm = jokerSheetDayMapFor(
        date: selectedDate,
        employees: widget.employees,
        records: widget.records,
        jokerNames: widget.jokerNames,
        weeklyJokers: widget.weeklyJokers,
        rotationSwapped: widget.rotationSwapped,
      );
      final lines = widget.jokerNames
          .where((n) => (jm[n] ?? '').trim().isNotEmpty)
          .map((n) => '▫️ $n: *${jm[n]}*')
          .toList();
      if (lines.isNotEmpty) {
        sb.writeln('━━━━━━━━━━━━━━━━');
        sb.writeln('🧩 *توزيع الجواكر النهارده:*');
        lines.forEach(sb.writeln);
      }
    }
    sb.writeln('━━━━━━━━━━━━━━━━');
    sb.writeln('⚡ *A2R Team*');
    await shareTextToWhatsApp(sb.toString());
    widget.onNotify('اتنسخ ملخص اليوم — اختار واتساب من القايمة 📋');
  }

  void _confirmDeleteRecord(DailyRecord r) =>
      confirmDeleteRecordDialog(context, r, widget.onDelete,
          records: widget.records);

  Future<bool> _openAddDialog(
          {DailyRecord? editing,
          Employee? presetEmp,
          String? presetType,
          String? presetTaskUnit}) =>
      showRecordDialog(
        context,
        employees: widget.employees,
        records: widget.records,
        jokerNames: widget.jokerNames,
        weeklyJokers: widget.weeklyJokers,
        rotationSwapped: widget.rotationSwapped,
        initialDate: selectedDate,
        onAdd: widget.onAdd,
        onAddMany: widget.onAddMany,
        onUpdate: widget.onUpdate,
        onDelete: widget.onDelete,
        onNotify: widget.onNotify,
        onSavedDate: (d) {
          if (mounted) setState(() => selectedDate = d);
        },
        editing: editing,
        presetEmp: presetEmp,
        presetType: presetType,
        presetTaskUnit: presetTaskUnit,
      );

  @override
  Widget build(BuildContext context) {
    final iso = formatDateIso(selectedDate);
    final dayRecords = widget.records.where((r) => r.date == iso).toList();
    final conflicts = _detectDailyConflicts(dayRecords);
    final unitRoster = _computeUnitRoster(dayRecords);

    return Scaffold(
      appBar: AppBar(
        title: Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          mainAxisSize: MainAxisSize.min,
          children: [
            Text('A2R Team • اليومية'),
          ],
        ),
        actions: [
          if (widget.onUndo != null)
            IconButton(
              tooltip: 'تراجع عن آخر تعديل',
              icon: const Icon(Icons.undo_rounded),
              onPressed: widget.onUndo,
            ),
          if (widget.onShowToday != null)
            IconButton(
              tooltip: 'مين إجازة النهارده',
              icon: const Icon(Icons.event_busy_rounded),
              onPressed: widget.onShowToday,
            ),
          IconButton(
            tooltip: 'ابعت ملخص اليوم واتساب',
            icon: const Icon(Icons.share_rounded),
            onPressed: () => _copyDailyWhatsApp(dayRecords),
          ),
        ],
      ),
      floatingActionButton: FloatingActionButton.extended(
        onPressed: () => _openAddDialog(),
        backgroundColor: kcPri,
        foregroundColor: kcOnPri,
        icon: const Icon(Icons.add_rounded),
        label: const Text('تسجيل حالة',
            style: TextStyle(fontWeight: FontWeight.bold)),
      ),
      // v20: سحب يمين/شمال بين الأيام (RTL: اليوم الجاي على الشمال)
      body: GestureDetector(
        behavior: HitTestBehavior.translucent,
        onHorizontalDragEnd: (d) {
          final v = d.primaryVelocity ?? 0;
          if (v.abs() < 400) return;
          _shiftDay(v > 0 ? 1 : -1);
        },
        child: Column(
        children: [
          Container(
            margin: const EdgeInsets.fromLTRB(12, 12, 12, 8),
            padding: const EdgeInsets.symmetric(horizontal: 4, vertical: 6),
            decoration: BoxDecoration(
              gradient: LinearGradient(
                colors: [kcSurf, kcBg],
              ),
              borderRadius: BorderRadius.circular(18),
              border: Border.all(color: kcT12),
            ),
            child: Row(
              children: [
                IconButton(
                  key: const ValueKey('day_prev'),
                  tooltip: 'اليوم اللي فات',
                  iconSize: 30,
                  icon: const Icon(Icons.chevron_right_rounded),
                  onPressed: () => _shiftDay(-1),
                ),
                Expanded(
                  child: InkWell(
                    borderRadius: BorderRadius.circular(12),
                    onTap: () async {
                      final picked = await showArabicDatePicker(
                        context: context,
                        initialDate: selectedDate,
                        markFor: _markFor,
                      );
                      if (picked != null) setState(() => selectedDate = picked);
                    },
                    child: Padding(
                      padding: const EdgeInsets.symmetric(vertical: 4),
                      child: Column(
                        children: [
                          Row(
                            mainAxisAlignment: MainAxisAlignment.center,
                            children: [
                              Text(
                                weekdayName(selectedDate),
                                style: TextStyle(
                                    color: kcPri,
                                    fontWeight: FontWeight.bold),
                              ),
                              const SizedBox(width: 6),
                              Icon(Icons.calendar_month_rounded,
                                  size: 16, color: kcT54),
                            ],
                          ),
                          Text(
                            formatArabicDate(selectedDate),
                            style: const TextStyle(
                                fontSize: 18, fontWeight: FontWeight.bold),
                          ),
                          if (!isSameCalendarDay(selectedDate, DateTime.now()))
                            Padding(
                              padding: const EdgeInsets.only(top: 4),
                              child: ActionChip(
                                key: const ValueKey('day_today'),
                                avatar: Icon(Icons.today_rounded,
                                    size: 16, color: kcPri),
                                label: const Text('النهارده'),
                                onPressed: () => setState(() {
                                  final n = DateTime.now();
                                  selectedDate = DateTime(n.year, n.month, n.day);
                                }),
                              ),
                            ),
                        ],
                      ),
                    ),
                  ),
                ),
                IconButton(
                  key: const ValueKey('day_next'),
                  tooltip: 'اليوم الجاي',
                  iconSize: 30,
                  icon: const Icon(Icons.chevron_left_rounded),
                  onPressed: () => _shiftDay(1),
                ),
              ],
            ),
          ),
          // v16: شريط الوحدات اللي فوق اتشال (طلب أحمد) — «لوحة الوحدات» تحت فيها نفس الأرقام
          for (final cm in currentRules.closureRules().where((x) =>
              selectedDate.weekday ==
              (x['closureWeekday'] is int
                  ? x['closureWeekday'] as int
                  : int.tryParse('${x['closureWeekday'] ?? ''}') ??
                      DateTime.saturday)))
            Container(
              margin: const EdgeInsets.symmetric(horizontal: 16, vertical: 4),
              padding: const EdgeInsets.all(10),
              decoration: BoxDecoration(
                color: kcInfo.withOpacity(0.15),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: kcInfo),
              ),
              child: Row(
                children: [
                  Icon(Icons.info_outline,
                      color: kcInfo, size: 18),
                  const SizedBox(width: 8),
                  Expanded(
                    child: Text(
                      'قاعدة ${weekdayName(selectedDate)}: ${cm['closureUnit'] ?? ''} إجازة رسمية${currentRules.saturdayAbisName.isEmpty || selectedDate.weekday != DateTime.saturday ? '' : '، و${shortName(currentRules.saturdayAbisName)} متواجد في ${cm['closureMoveTo'] ?? ''} (+1)'}.',
                      style: const TextStyle(fontSize: 12.5),
                    ),
                  ),
                ],
              ),
            ),
          if (selectedDate.weekday != DateTime.friday)
            Builder(builder: (_) {
              final short = <String>[];
              for (final unit in uiUnitNames) {
                final req0 = currentRules.requiredIn(unit);
                final off = currentRules.unitClosedOn(unit, selectedDate);
                if (off) continue;
                final have = (unitRoster[unit] ?? []).length;
                if (have < req0) {
                  final single = currentRules.isSingleUnit(unit);
                  short.add('${single ? '⚠️ ' : ''}$unit ($have/$req0)');
                }
              }
              if (short.isEmpty) return const SizedBox.shrink();
              return Container(
                margin: const EdgeInsets.symmetric(horizontal: 16, vertical: 4),
                padding: const EdgeInsets.all(10),
                decoration: BoxDecoration(
                  color: kcRed.withOpacity(0.12),
                  borderRadius: BorderRadius.circular(12),
                  border: Border.all(color: kcRed.withOpacity(0.7)),
                ),
                child: Row(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    Icon(Icons.groups_2_rounded,
                        color: kcRed, size: 18),
                    const SizedBox(width: 6),
                    Expanded(
                      child: Text(
                        'وحدات ناقصة النهارده: ${short.join('، ')}${short.any((x) => x.startsWith('⚠️')) ? '\n⚠️ = وحدة فرد واحد (أولوية التغطية)' : ''}',
                        style: const TextStyle(fontSize: 12.5),
                      ),
                    ),
                  ],
                ),
              );
            }),
          if (conflicts.isNotEmpty)
            Container(
              margin: const EdgeInsets.symmetric(horizontal: 16, vertical: 4),
              padding: const EdgeInsets.all(10),
              decoration: BoxDecoration(
                color: kcRed.withOpacity(0.15),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: kcRed),
              ),
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: conflicts
                    .map((c) => Padding(
                          padding: const EdgeInsets.only(bottom: 4),
                          child: Row(
                            children: [
                              Icon(Icons.warning_amber_rounded,
                                  color: kcRed, size: 18),
                              const SizedBox(width: 6),
                              Expanded(
                                  child: Text(c,
                                      style: const TextStyle(fontSize: 12.5))),
                            ],
                          ),
                        ))
                    .toList(),
              ),
            ),
          Expanded(
            child: LayoutBuilder(builder: (context, cons) {
                    Widget item(int i0) {
                      // v17: أول ٣ عناصر = لوحة الوحدات، الجواكر، الأيام الجاية
                      if (i0 == 0) {
                        return Card(
                          color: kcSurf,
                          margin: const EdgeInsets.only(bottom: 10),
                          shape: RoundedRectangleBorder(
                              borderRadius: BorderRadius.circular(16)),
                          child: Padding(
                            padding: const EdgeInsets.fromLTRB(12, 4, 12, 10),
                            child: Column(
                              crossAxisAlignment: CrossAxisAlignment.stretch,
                              children: [
                                _sectionHead('لوحة الوحدات', _boardOpen, () {
                                  setState(() => _boardOpen = !_boardOpen);
                                  _saveOpen('a2r_v17_board_open', _boardOpen);
                                },
                                    trailing: TextButton.icon(
                                      onPressed: _shareTodayStatus,
                                      icon: Icon(Icons.share_rounded,
                                          size: 16, color: kcPri),
                                      label: const Text('حالة النهارده واتساب',
                                          style: TextStyle(fontSize: 12.5)),
                                    )),
                                if (_boardOpen) _unitBoard(unitRoster, dayRecords),
                              ],
                            ),
                          ),
                        );
                      }
                      if (i0 == 1) {
                        if (widget.jokerNames.isEmpty ||
                            selectedDate.weekday == DateTime.friday) {
                          return const SizedBox.shrink();
                        }
                        return Card(
                          color: kcSurf,
                          margin: const EdgeInsets.only(bottom: 10),
                          shape: RoundedRectangleBorder(
                              borderRadius: BorderRadius.circular(16)),
                          child: Padding(
                            padding: const EdgeInsets.fromLTRB(12, 4, 12, 10),
                            child: Column(
                              crossAxisAlignment: CrossAxisAlignment.stretch,
                              children: [
                                _sectionHead('الجواكر', _jokersOpen, () {
                                  setState(() => _jokersOpen = !_jokersOpen);
                                  _saveOpen('a2r_v17_jokers_open', _jokersOpen);
                                }),
                                if (_jokersOpen) _jokerStrip(unitRoster, dayRecords),
                              ],
                            ),
                          ),
                        );
                      }
                      if (i0 == 2) {
                        return Card(
                          color: kcSurf,
                          margin: const EdgeInsets.only(bottom: 10),
                          shape: RoundedRectangleBorder(
                              borderRadius: BorderRadius.circular(16)),
                          child: Padding(
                            padding: const EdgeInsets.fromLTRB(12, 4, 12, 8),
                            child: Column(
                              crossAxisAlignment: CrossAxisAlignment.stretch,
                              children: [
                                _sectionHead('الأيام الجاية (٧ أيام)', _nextOpen, () {
                                  setState(() => _nextOpen = !_nextOpen);
                                  _saveOpen('a2r_v17_next_open', _nextOpen);
                                }),
                                if (_nextOpen) _upcoming(),
                              ],
                            ),
                          ),
                        );
                      }
                      if (i0 == 3) {
                        if (dayRecords.isNotEmpty) return const SizedBox.shrink();
                        return Padding(
                          padding: EdgeInsets.symmetric(vertical: 24),
                          child: Center(
                            child: Text(
                              'لا توجد إجازات أو حالات مسجلة في هذا اليوم',
                              style: TextStyle(color: kcT54),
                            ),
                          ),
                        );
                      }
                      final i = i0 - 4;
                      final r = dayRecords[i];
                      return Card(
                        color: kcSurf,
                        margin: const EdgeInsets.only(bottom: 10),
                        shape: RoundedRectangleBorder(
                            borderRadius: BorderRadius.circular(16)),
                        child: ListTile(
                          title: Text(appName(r.employeeName),
                              style:
                                  const TextStyle(fontWeight: FontWeight.bold)),
                          subtitle: Text(
                            '${r.unit} • ${r.type}${r.coveredBy.isNotEmpty ? ' • تغطية: ${appName(r.coveredBy)}' : ''}${r.notes.isNotEmpty ? '\n${r.notes}' : ''}',
                          ),
                          onTap: () => _openAddDialog(editing: r),
                          onLongPress: () {
                            final e = widget.employees
                                .where((x) => x.id == r.employeeId);
                            if (e.isNotEmpty) quickRecord(e.first); // v17
                          },
                          leading: Icon(Icons.edit_note_rounded,
                              color: kcT38),
                          trailing: IconButton(
                            icon: Icon(Icons.delete_outline,
                                color: kcRed),
                            onPressed: () => _confirmDeleteRecord(r),
                          ),
                        ),
                      );
                    }
                    // v20: التابلت/الشاشة العريضة: اللوحة والجواكر جنب سجلات اليوم
                    if (cons.maxWidth >= kWideLayout) {
                      return Row(
                        crossAxisAlignment: CrossAxisAlignment.start,
                        children: [
                          Expanded(
                            flex: 5,
                            child: ListView(
                              padding: const EdgeInsets.fromLTRB(8, 8, 16, 90),
                              children: [item(0), item(1), item(2)],
                            ),
                          ),
                          Expanded(
                            flex: 6,
                            child: ListView.builder(
                              padding: const EdgeInsets.fromLTRB(16, 8, 8, 90),
                              itemCount: dayRecords.length + 1,
                              itemBuilder: (_, j) => item(j + 3),
                            ),
                          ),
                        ],
                      );
                    }
                    return ListView.builder(
                      padding: const EdgeInsets.fromLTRB(16, 8, 16, 90),
                      itemCount: dayRecords.length + 4,
                      itemBuilder: (_, i0) => item(i0),
                    );
                  }),
          ),
        ],
      ),
      ),
    );
  }
}

// ==================== 2. WEEKLY TAB ====================

/// v21: تطبيق تعديل خانة جوكر يدوي على بيانات أسبوع (نفس منطق شاشة الأسبوع:
/// علامة يدوية + تبديل جوكر التناوب + تنبيهات الأماكن الثابتة).
void applyJokerCellValue({
  required Map<String, Map<String, String>> data,
  required int dayIndex,
  required String jokerName,
  required String val,
  required List<String> jokerNames,
  required void Function(String, {bool isError}) onNotify,
}) {
data['$dayIndex'] ??= {};
final oldCellVal = (data['$dayIndex']![jokerName] ?? '').trim();
data['$dayIndex']![jokerName] = val;
// طلب أحمد ٣١/١٢: نقل واحد من التناوب بإيدك من وحدته = عددها هيقل — تنبيه.
if (currentRules.isRotationPersonName(jokerName)) {
  final oldUnit = matchUnitKeyGlobal(oldCellVal);
  final newUnit = matchUnitKeyGlobal(val);
  if (oldUnit != null && oldUnit != newUnit) {
    onNotify(
        'تنبيه: عدد $oldUnit هيقل عشان نقلت ${shortName(jokerName)} منها بإيدك',
        isError: true);
  }
}
markManualCell(data, dayIndex, jokerName); // v8
if (sameShort(jokerName, currentRules.moharamBasic)) {
  String? moharamJokerKey;
  for (final k in jokerNames) {
    if (sameShort(k, currentRules.moharamJoker)) {
      moharamJokerKey = k;
      break;
    }
  }
  if (moharamJokerKey != null) {
    final curMoharamJoker = (data['$dayIndex']![moharamJokerKey] ?? '').trim();
    final canAutoSwitch = curMoharamJoker.isEmpty ||
        curMoharamJoker == currentRules.moharamAltUnit ||
        curMoharamJoker == currentRules.moharamUnit ||
        curMoharamJoker == '${currentRules.moharamUnit} (تغطية)' ||
        curMoharamJoker == 'دعم وتغطيات' ||
        curMoharamJoker == 'احتياطي';
    if (canAutoSwitch) {
      final moharamBasicInMoharam = val != 'إجازة' &&
          matchUnitKeyGlobal(val) == currentRules.moharamUnit;
      data['$dayIndex']![moharamJokerKey] = moharamBasicInMoharam
          ? currentRules.moharamAltUnit
          : '${currentRules.moharamUnit} (تغطية)';
    }
  }
}
// v9: جوكر كارته بوحدة ثابتة اتنقل لمكان تاني بإيدك ← تنبيه (زي الجوكر المثبت زمان)
for (final c in currentRules.custom) {
  if (c.type != kRuleJokerCard || !c.enabled || !sameShort(c.person, jokerName)) continue;
  if (c.units.length != 1 || c.dayOf(0) != 0) break;
  final k = matchUnitKeyGlobal(val) ?? val;
  final spots = [c.units.first, if (c.unit.trim().isNotEmpty) c.unit]
      .map((u) => matchUnitKeyGlobal(u) ?? u);
  final okSpot = val == 'إجازة' ||
      val.contains('(') ||
      spots.any((u) => normalizeAr(u) == normalizeAr(k));
  if (!okSpot) {
    onNotify(
        'تنبيه: ${shortName(c.person)} مكانه ${spots.join(' و')} — النقل لمكان تاني للضرورة بس',
        isError: true);
  }
  break;
}
if (sameShort(jokerName, currentRules.montazaJoker)) {
  final k = matchUnitKeyGlobal(val);
  final okSpot = val == 'إجازة' ||
      k == currentRules.montazaJokerUnit ||
      k == currentRules.montazaJokerAltUnit;
  if (!okSpot) {
    onNotify(
        'تنبيه: ${shortName(currentRules.montazaJoker)} أماكنه ${currentRules.montazaJokerUnit} و${currentRules.montazaJokerAltUnit} — النقل لمكان تاني للضرورة فقط',
        isError: true);
  }
}
            
}

/// v21: تعديل وحدة المشرف في يوم — نفس الشاشة، دالة عامة (الأسبوع + الملف الشخصي).
Future<bool> showSupervisorDayDialog(
  BuildContext context, {
  required DateTime date,
  required String currentUnit,
  required Future<void> Function(String unit) onSave,
}) async {
    final ctrl = TextEditingController(text: currentUnit);
  final dt = date;

  final saved = await showDialog<bool>(
    context: context,
    builder: (ctx) => StatefulBuilder(
      builder: (ctx, setD) => AlertDialog(
        backgroundColor: kcSurf,
        title: Text(
          'خط سير المشرف - ${weekdayName(dt)}',
          style: const TextStyle(fontSize: 17, fontWeight: FontWeight.bold),
        ),
        content: SizedBox(
          width: double.maxFinite,
          child: SingleChildScrollView(
            child: Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.stretch,
              children: [
                TextField(
                  controller: ctrl,
                  decoration: const InputDecoration(
                    labelText: 'اكتب الوحدة أو اختر من القائمة',
                    border: OutlineInputBorder(),
                  ),
                ),
                const SizedBox(height: 12),
                Wrap(
                  spacing: 6,
                  runSpacing: 6,
                  children: [...uiUnitNames, 'إجازة'].map((u) {
                    final selected = ctrl.text.trim() == u;
                    return ChoiceChip(
                      label: Text(u, style: const TextStyle(fontSize: 12.5)),
                      selected: selected,
                      selectedColor: u == 'إجازة'
                          ? kcRed
                          : kcInfo,
                      onSelected: (_) => setD(() => ctrl.text = u),
                    );
                  }).toList(),
                ),
              ],
            ),
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('إلغاء')),
          FilledButton(
            onPressed: () async {
              Navigator.pop(ctx, true);
              await onSave(ctrl.text.trim());
            },
            child: const Text('حفظ'),
          ),
        ],
      ),
    ),
  );
  return saved == true;
}

/// v21: تعديل خانة جوكر في يوم — نفس الشاشة، دالة عامة (الأسبوع + الملف الشخصي).
Future<bool> showJokerCellDialog(
  BuildContext context, {
  required DateTime date,
  required String jokerName,
  required String currentVal,
  required Future<void> Function(String val) onSave,
}) async {
  final ctrl = TextEditingController(text: currentVal);
  bool isCoverage = currentVal.contains('(تغطية)');
  final quickOptions = [...uiUnitNames, 'احتياطي', 'إجازة'];

  final saved = await showDialog<bool>(
    context: context,
    builder: (ctx) => StatefulBuilder(
      builder: (ctx, setD) => AlertDialog(
        backgroundColor: kcSurf,
        title: Text(
          '$jokerName (${weekdayName(date)})',
          style: const TextStyle(fontSize: 17, fontWeight: FontWeight.bold),
        ),
        content: SizedBox(
          width: double.maxFinite,
          child: SingleChildScrollView(
            child: Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.stretch,
              children: [
                TextField(
                  controller: ctrl,
                  decoration: InputDecoration(
                    labelText: 'اكتب الوحدة أو اختر من القائمة',
                    border: const OutlineInputBorder(),
                    suffixIcon: IconButton(
                      icon: const Icon(Icons.clear_rounded, size: 18),
                      onPressed: () => setD(() {
                        ctrl.clear();
                        isCoverage = false;
                      }),
                    ),
                  ),
                ),
                const SizedBox(height: 10),
                CheckboxListTile(
                  value: isCoverage,
                  contentPadding: EdgeInsets.zero,
                  dense: true,
                  activeColor: kcAmber,
                  title: const Text('إضافة كلمة (تغطية)',
                      style: TextStyle(fontSize: 13)),
                  onChanged: (v) {
                    setD(() {
                      isCoverage = v ?? false;
                      final clean =
                          ctrl.text.replaceAll('(تغطية)', '').trim();
                      if (clean.isNotEmpty && clean != 'إجازة') {
                        ctrl.text = isCoverage ? '$clean (تغطية)' : clean;
                      }
                    });
                  },
                ),
                Divider(color: kcT12),
                Padding(
                  padding: EdgeInsets.only(bottom: 8),
                  child: Text(
                    'اختر سريعاً من الوحدات:',
                    style: TextStyle(fontSize: 12.5, color: kcT70),
                  ),
                ),
                Wrap(
                  spacing: 6,
                  runSpacing: 6,
                  children: quickOptions.map((u) {
                    final cleanCurrent =
                        ctrl.text.replaceAll('(تغطية)', '').trim();
                    final selected = cleanCurrent == u;
                    final isLeaveBtn = u == 'إجازة';
                    return ChoiceChip(
                      label: Text(u, style: const TextStyle(fontSize: 12.5)),
                      selected: selected,
                      selectedColor: isLeaveBtn
                          ? kcRed
                          : kcPri,
                      onSelected: (_) {
                        setD(() {
                          if (isLeaveBtn) {
                            isCoverage = false;
                            ctrl.text = 'إجازة';
                          } else {
                            ctrl.text = isCoverage ? '$u (تغطية)' : u;
                          }
                        });
                      },
                    );
                  }).toList(),
                ),
              ],
            ),
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
                child: const Text('إلغاء')),
          FilledButton(
            onPressed: () async {
              Navigator.pop(ctx, true);
              await onSave(ctrl.text.trim());
            },
            child: const Text('حفظ'),
          ),
        ],
      ),
    ),
  );
  return saved == true;
}

class WeeklyTab extends StatefulWidget {
  final List<Employee> employees;
  final List<DailyRecord> records;
  final List<String> jokerNames;
  final String supervisorName;
  final Map<String, Map<String, Map<String, String>>> weeklyJokers;
  final Map<String, List<SupervisorMove>> weeklySupervisors;
  final bool rotationSwapped;
  final int supSeed;
  final Future<void> Function(int) onUpdateSeed;
  final Future<void> Function(DateTime weekStart) onToggleRotation;
  final Future<void> Function(String, Map<String, Map<String, String>>)
      onUpdateJokers;
  final Future<void> Function(String, List<SupervisorMove>) onUpdateSupervisors;
  final void Function(String, {bool isError}) onNotify;
  final void Function(Employee)? onOpenProfile; // v21

  const WeeklyTab({
    super.key,
    required this.employees,
    required this.records,
    required this.jokerNames,
    required this.supervisorName,
    required this.weeklyJokers,
    required this.weeklySupervisors,
    required this.rotationSwapped,
    required this.supSeed,
    required this.onUpdateSeed,
    required this.onToggleRotation,
    required this.onUpdateJokers,
    required this.onUpdateSupervisors,
    required this.onNotify,
    this.onOpenProfile,
  });

  @override
  State<WeeklyTab> createState() => _WeeklyTabState();
}

class _WeeklyTabState extends State<WeeklyTab> {
  late DateTime weekStart;
  bool showSupervisorSection = false;
  late int _supSmartSeed;

  @override
  void initState() {
    super.initState();
    // بيفتح على الأسبوع الجاي (السبت اللي بعد النهارده) — الجداول بتتعمل الخميس للأسبوع الجاي
    weekStart = appSettings.weekOpens == 'current'
        ? getNearestSaturday(DateTime.now())
        : upcomingWeekStart(DateTime.now());
    _supSmartSeed = widget.supSeed;
  }

  /// هل الأسبوع المحفوظ فيه تعديلات يدوية مختلفة عن التوليد الذكي الحالي؟
  bool _weekHasManualEdits() {
    final saved = widget.weeklyJokers[weekKey];
    if (saved == null) return false;
    final generated = _generateSmartWeek();
    for (var d = 0; d < 6; d++) {
      final sv = saved['$d'] ?? const <String, String>{};
      final gn = generated['$d'] ?? const <String, String>{};
      for (final name in widget.jokerNames) {
        if ((sv[name] ?? '') != (gn[name] ?? '')) return true;
      }
    }
    return false;
  }

  /// v8: «تحديث ذكي» — يعيد توزيع الأسبوع من اليومية (إجازات + تكليف) والقواعد،
  /// ومن غير ما يمسح تعديلاتك اليدوية إلا لو انت اخترت.
  Future<void> _smartUpdate() async {
    final saved = widget.weeklyJokers[weekKey];
    final marks = manualCellsOf(saved);
    if (marks.isEmpty) {
      await _confirmRegenerate(() => widget.onUpdateJokers(weekKey, _generateSmartWeek()));
      return;
    }
    final pick = await showDialog<String>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('تحديث ذكي', style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
        content: Text('فيه ${marks.length} خانة انت معدّلها بإيدك في الأسبوع ده.\n'
            'التحديث بيعيد التوزيع من الإجازات والتكليف والقواعد.'),
        actions: [
          TextButton(onPressed: () => Navigator.pop(ctx), child: const Text('إلغاء')),
          TextButton(
              onPressed: () => Navigator.pop(ctx, 'all'), child: const Text('حدّث كله من جديد')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, 'keep'),
              child: Text('حدّث وسيب تعديلاتي (${marks.length})')),
        ],
      ),
    );
    if (pick == null) return;
    await widget.onUpdateJokers(
        weekKey, mergeWeekKeepingManual(saved, _generateSmartWeek(), keepManual: pick == 'keep'));
  }

  /// تأكيد قبل إعادة توليد الأسبوع لو فيه تعديلات يدوية هتتستبدل.
  Future<void> _confirmRegenerate(Future<void> Function() action) async {
    if (!_weekHasManualEdits()) {
      await action();
      return;
    }
    final ok = await showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('إعادة توليد الأسبوع',
            style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
        content: const Text(
            'توجد تعديلات يدوية على جدول هذا الأسبوع. ستُستبدل بالتوزيع الذكي عند إعادة التوليد. هل أنت متأكد؟'),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('إلغاء')),
          FilledButton(
            onPressed: () => Navigator.pop(ctx, true),
            child: const Text('إعادة توليد'),
          ),
        ],
      ),
    );
    if (ok == true) await action();
  }

  String get weekKey => formatDateIso(weekStart);

  Map<String, Map<String, String>> _getOrBuildWeek() {
    if (widget.weeklyJokers.containsKey(weekKey)) {
      return widget.weeklyJokers[weekKey]!;
    }
    return _generateSmartWeek();
  }

  /// v16: الأسبوع للعرض/الشيتات/الواتساب — المحفوظ + قاعدة «تغطية» (v14)، والخانات اليدوية زي ما هي.
  Map<String, Map<String, String>> _weekForOutput() {
    final saved = widget.weeklyJokers[weekKey];
    if (saved == null) return _generateSmartWeek();
    // الأسبوع المحفوظ ممكن يكون قبل تسجيل تكليف/إجازة — خانات أصحاب
    // السجلات تتظبط على السجل (اليدوي زي ما هو وفحص الأسبوع بينبّه)
    final reconciled = reconcileWeekRecordCells(
      week: saved,
      weekStart: weekStart,
      employees: widget.employees,
      records: widget.records,
      jokerNames: widget.jokerNames,
      rotationSwapped: widget.rotationSwapped,
    );
    return weekWithStrengthCover(reconciled,
        weekStart: weekStart,
        jokerNames: widget.jokerNames,
        employees: widget.employees,
        records: widget.records);
  }

  List<SupervisorMove> _getOrBuildSupervisorWeek() {
    if (widget.weeklySupervisors.containsKey(weekKey) &&
        widget.weeklySupervisors[weekKey]!.length == 6) {
      return widget.weeklySupervisors[weekKey]!;
    }
    final routeOn = supRouteReady(currentRules);
    final defaultUnits = !routeOn
        ? List<String>.filled(6, '')
        : () {
            // نفس الشكل القديم: وحدة المشرف السبت/الإثنين/الأربع والوحدات المرنة بالترتيب
            final h = currentRules.supHomeUnit;
            final f = currentRules.supFlex;
            String fx(int i) => i < f.length ? f[i] : h;
            return [h, fx(0), h, fx(1), h, fx(2)];
          }();
    return List.generate(
      6,
      (d) => SupervisorMove(
        date: formatDateIso(addDays(weekStart, d)),
        supervisorName: widget.supervisorName,
        unit: defaultUnits[d],
      ),
    );
  }

  // توزيع ذكي تلقائي لخط سير المشرف حسب كل القواعد
  Future<void> _autoDistributeSupervisorWeek() async {
    if (!supRouteReady(currentRules)) {
      widget.onNotify(kNoSupRuleMsg);
      return;
    }
    final plan = buildSmartSupervisorWeek(
      weekStart: weekStart,
      weeklySupervisors: widget.weeklySupervisors,
      seed: _supSmartSeed,
      jokerNames: widget.jokerNames,
      employees: widget.employees,
      records: widget.records,
      rotationSwapped: widget.rotationSwapped,
      supervisorName: widget.supervisorName,
    );
    _supSmartSeed = plan.nextSeed;
    await widget.onUpdateSupervisors(weekKey, plan.moves);
    await widget.onUpdateSeed(_supSmartSeed);
    widget.onNotify(plan.warnings.isEmpty
        ? 'تم توزيع خط سير المشرف ذكياً حسب القواعد ✨'
        : 'اتوزّع خط سير المشرف، بس خد بالك: ${plan.warnings.join(' • ')}');
  }

  List<String> _checkSupervisorRules(List<SupervisorMove> list) {
    final List<String> warnings = [];
    // مفيش قاعدة «خط سير المشرف» = مفيش تحذيرات خط السير
    if (!supRouteReady(currentRules)) return warnings;

    final abisCount =
        list.where((m) => normalizeAr(m.unit) == normalizeAr(currentRules.supHomeUnit)).length;
    if (abisCount != 3) {
      warnings.add(
          'قاعدة المشرف: المطلوب 3 أيام في ${currentRules.supHomeUnit} (الحالي: $abisCount أيام)');
    }

    final foundExclusive = <String>{};
    for (final m in list) {
      for (final ex in currentRules.supExclusive) {
        if (normalizeAr(m.unit) == normalizeAr(ex)) {
          foundExclusive.add(ex);
        }
      }
    }
    if (foundExclusive.length > 1) {
      warnings.add(
          'تعارض وحدات في نفس الأسبوع: (${foundExclusive.join(' + ')}) — لا يُفضل جمعهم في أسبوع واحد');
    }

    int portCountMonth = 0;
    final currentMonth = weekStart.month;
    final currentYear = weekStart.year;

    final allWeeks =
        Map<String, List<SupervisorMove>>.from(widget.weeklySupervisors);
    allWeeks[weekKey] = list;
    for (final wkList in allWeeks.values) {
      for (final m in wkList) {
        final dt = DateTime.tryParse(m.date);
        if (dt != null &&
            dt.month == currentMonth &&
            dt.year == currentYear &&
            normalizeAr(m.unit).contains('منفذ')) {
          portCountMonth++;
        }
      }
    }
    if (portCountMonth > 1) {
      warnings.add(
          'تنبيه شهري: ${currentRules.supPortUnit} متسجل $portCountMonth مرات هذا الشهر (المسموح مرة واحدة شهرياً)');
    }

    return warnings;
  }

  /// v11: اختيارات المشاركة في تاب الأسبوع: الجداول أو إجازات الأسبوع (بنسختين).
  Future<void> _showWeekShareOptions() async {
    final choice = await showModalBottomSheet<String>(
      context: context,
      backgroundColor: kcSurf,
      shape: const RoundedRectangleBorder(
        borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
      ),
      builder: (c) => SafeArea(
        child: Column(
          mainAxisSize: MainAxisSize.min,
          children: [
            const Padding(
              padding: EdgeInsets.fromLTRB(20, 16, 20, 4),
              child: Text('مشاركة عبر واتساب',
                  style:
                      TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
            ),
            ListTile(
              leading: Icon(Icons.table_chart_rounded,
                  color: kcPri),
              title: const Text('الجداول الأسبوعية'),
              subtitle: const Text('جدول الجواكر أو خط سير المشرف'),
              onTap: () => Navigator.pop(c, 'tables'),
            ),
            ListTile(
              leading: Icon(Icons.event_busy_rounded,
                  color: kcPri),
              title: const Text('إجازات الأسبوع - بالتغطية'),
              subtitle:
                  const Text('مع اسم من يغطّي كل إجازة - تُرسل للجواكر'),
              onTap: () => Navigator.pop(c, 'leavesCov'),
            ),
            ListTile(
              leading:
                  Icon(Icons.groups_rounded, color: kcPri),
              title: const Text('إجازات الأسبوع - من غير التغطية'),
              subtitle:
                  const Text('الأسماء والإجازات فقط - تُرسل للفريق كله'),
              onTap: () => Navigator.pop(c, 'leavesPlain'),
            ),
            const SizedBox(height: 8),
          ],
        ),
      ),
    );
    if (choice == null || !mounted) return;
    if (choice == 'tables') {
      await _copyWeeklyWhatsApp();
    } else {
      await _copyWeekLeavesWhatsApp(withCoverage: choice == 'leavesCov');
    }
  }

  /// v11: إجازات وحالات الأسبوع كله يوم بيوم، بنفس شكل تقرير اليوم.
  /// withCoverage = true: يظهر مين بيغطي (للجواكر)؛ false: من غير التغطية (للفريق كله).
  Future<void> _copyWeekLeavesWhatsApp({required bool withCoverage}) async {
    final endDt = addDays(weekStart, 5);
    final sb = StringBuffer();
    sb.writeln(
        '🌴 *إجازات الأسبوع*\nمن ${formatArabicDate(weekStart)} إلى ${formatArabicDate(endDt)}');
    sb.writeln('━━━━━━━━━━━━━━━━');
    var total = 0;
    var daysWith = 0;
    for (var d = 0; d < 6; d++) {
      final dt = addDays(weekStart, d);
      final iso = formatDateIso(dt);
      final recs = widget.records.where((r) => r.date == iso).toList();
      sb.writeln('\n📅 *${weekdayName(dt)} (${formatArabicDate(dt)}):*');
      if (recs.isEmpty) {
        sb.writeln('✅ لا توجد إجازات');
      } else {
        total += recs.length;
        daysWith++;
        for (final r in recs) {
          final cov = withCoverage && r.coveredBy.isNotEmpty
              ? ' ← تغطية: *${appName(r.coveredBy)}*'
              : '';
          final note = r.notes.isNotEmpty ? ' (${r.notes})' : '';
          sb.writeln(
              '🔹 *${appName(r.employeeName)}* (${r.unit}) — ${r.type}$cov$note');
        }
      }
    }
    sb.writeln('\n━━━━━━━━━━━━━━━━');
    sb.writeln(
        'الإجمالي: $total ${total == 1 ? 'حالة' : 'حالات'} في $daysWith ${daysWith == 1 ? 'يوم' : 'أيام'}');
    sb.writeln('⚡ *A2R Team*');
    await shareTextToWhatsApp(sb.toString());
    widget.onNotify('نُسخت إجازات الأسبوع — اختر واتساب من القائمة 📋');
  }

  Future<void> _copyWeeklyWhatsApp() async {
    final endDt = addDays(weekStart, 5);
    final sb = StringBuffer();
    if (!showSupervisorSection) {
      final data = _weekForOutput();
      sb.writeln(
          '🗓️ *جدول توزيع الجواكر الأسبوعي*\nمن ${formatArabicDate(weekStart)} إلى ${formatArabicDate(endDt)}');
      sb.writeln('━━━━━━━━━━━━━━━━');
      for (int d = 0; d < 6; d++) {
        final dt = addDays(weekStart, d);
        final dayMap = data['$d'] ?? {};
        sb.writeln('\n📌 *${weekdayName(dt)} (${formatArabicDate(dt)}):*');
        for (final name in widget.jokerNames) {
          final val = dayMap[name] ?? '';
          if (val.isNotEmpty) {
            final icon = val == 'إجازة'
                ? '🔴'
                : val.contains('تغطية')
                    ? '🟡'
                    : '🟢';
            sb.writeln('$icon $name: *$val*');
          }
        }
      }
    } else {
      final list = _getOrBuildSupervisorWeek();
      sb.writeln(
          '🧭 *خط سير المشرف (${widget.supervisorName})*\nمن ${formatArabicDate(weekStart)} إلى ${formatArabicDate(endDt)}');
      sb.writeln('━━━━━━━━━━━━━━━━');
      for (int d = 0; d < list.length; d++) {
        final dt = addDays(weekStart, d);
        sb.writeln(
            '🔹 *${weekdayName(dt)} (${dt.day}/${dt.month}):* ${list[d].unit}');
      }
    }
    sb.writeln('\n━━━━━━━━━━━━━━━━\n⚡ *A2R Team*');
    await shareTextToWhatsApp(sb.toString());
    widget.onNotify('نُسخ الجدول الأسبوعي — اختر واتساب من القائمة 📋');
  }

  Map<String, Map<String, String>> _generateSmartWeek() {
    final Map<String, Map<String, String>> data = {};
    for (int d = 0; d < 6; d++) {
      final dt = addDays(weekStart, d);
      data['$d'] = buildSmartDayJokerMap(
        dt: dt,
        jokerNames: widget.jokerNames,
        employees: widget.employees,
        records: widget.records,
        rotationSwapped: widget.rotationSwapped,
      );
    }
    return data;
  }

  // ---------- v17: فحص الأسبوع + عدّاد التغطية ----------
  List<String> _weekIssues(Map<String, Map<String, String>> data) {
    try {
      return weekCheckIssues(
        weekStart: weekStart,
        week: data,
        employees: widget.employees,
        records: widget.records,
        jokerNames: widget.jokerNames,
        weeklyJokers: widget.weeklyJokers,
        rotationSwapped: widget.rotationSwapped,
      );
    } catch (_) {
      return const [];
    }
  }

  /// لو في مشاكل: نسأل قبل التصدير (مبنمنعش).
  Future<bool> _okToExport(Map<String, Map<String, String>> data) async {
    final issues = _weekIssues(data);
    if (issues.isEmpty || !mounted) return true;
    final go = await showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('فيه مشاكل في الأسبوع — تصدّر برضو؟',
            style: TextStyle(fontSize: 16, fontWeight: FontWeight.bold)),
        content: SizedBox(
          width: double.maxFinite,
          child: SingleChildScrollView(
            child: Text('⚠️ ${issues.join('\n⚠️ ')}',
                style: const TextStyle(fontSize: 13)),
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('ارجع أظبط')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, true),
              child: const Text('صدّر برضو')),
        ],
      ),
    );
    return go == true;
  }

  Widget _coverageCounter() {
    final now = DateTime.now();
    final today = DateTime(now.year, now.month, now.day);
    final maps = <String, Map<String, String>>{};
    for (var d = DateTime(today.year, today.month, 1);
        !d.isAfter(today);
        d = addDays(d, 1)) {
      if (d.weekday == DateTime.friday) continue;
      try {
        maps[formatDateIso(d)] = jokerSheetDayMapFor(
          date: d,
          employees: widget.employees,
          records: widget.records,
          jokerNames: widget.jokerNames,
          weeklyJokers: widget.weeklyJokers,
          rotationSwapped: widget.rotationSwapped,
        );
      } catch (_) {}
    }
    final counts = coverageCounts(
        dayMaps: maps, records: widget.records, jokerNames: widget.jokerNames);
    final list = counts.entries.toList()
      ..sort((a, b) => b.value.compareTo(a.value));
    final mx = list.isEmpty ? 0 : list.first.value;
    return Padding(
      padding: const EdgeInsets.fromLTRB(16, 0, 16, 12),
      child: Column(
        crossAxisAlignment: CrossAxisAlignment.stretch,
        children: [
          Text('من أول ${arabicMonths[today.month - 1]} لحد النهارده',
              style: TextStyle(fontSize: 12.5, color: kcT54)),
          const SizedBox(height: 6),
          for (final e in list)
            Padding(
              padding: const EdgeInsets.only(bottom: 6),
              child: Row(
                children: [
                  SizedBox(
                      width: 110,
                      child: Text(appName(e.key),
                          overflow: TextOverflow.ellipsis,
                          style: const TextStyle(fontSize: 12.5))),
                  Expanded(
                    child: ClipRRect(
                      borderRadius: BorderRadius.circular(6),
                      child: LinearProgressIndicator(
                        value: mx == 0 ? 0 : e.value / mx,
                        minHeight: 8,
                        backgroundColor: kcT12,
                        color: kcAmber,
                      ),
                    ),
                  ),
                  const SizedBox(width: 8),
                  Text('${e.value} يوم',
                      style: const TextStyle(
                          fontSize: 12.5, fontWeight: FontWeight.bold)),
                ],
              ),
            ),
        ],
      ),
    );
  }

  Future<void> _exportOperationalSheet() async {
    final data = _weekForOutput();
    if (!await _okToExport(data)) return; // v17
    // v8: شيت التشغيل = شيت الجواكر للشركة بالظبط + بعده باقي الجواكر (المؤقت واللي ظاهرين)
    final templateBytes = await loadTemplateBytes('جوكر.xlsx', 'assets/joker.xlsx');
    final bytes = buildOperationalSheetBytes(
      templateBytes: templateBytes,
      weekStart: weekStart,
      data: data,
      shownJokers: widget.jokerNames,
      rules: currentRules,
      tempJokers: tempJokerNames(widget.employees),
      gov: teamGov(widget.employees),
    );

    final endDt = addDays(weekStart, 5);
    final dir = await getA2RDirectory();
    final fileName =
        'شيت التشغيل من ${weekStart.day}-${weekStart.month} الي ${endDt.day}-${endDt.month}.xlsx';
    await deleteOldExports(dir, weeklyExportPattern('شيت التشغيل')); // v15
    final file = File('${dir.path}/$fileName');
    await file.writeAsBytes(bytes);
    widget.onNotify('تم حفظ $fileName في مجلد A2R Team');
    // v15: صورة لشيت التشغيل زي شيت الشركة — جواكر الشركة وبعدهم باقي الجواكر
    final opCompany = companySheetJokers(widget.jokerNames, currentRules,
        tempJokers: tempJokerNames(widget.employees));
    final opNames = [
      ...opCompany,
      ...widget.jokerNames.where((n) => !opCompany.any((c) => sameShort(c, n))),
    ];
    final imgPath = await saveSheetImage(
      dir: dir,
      xlsxFileName: fileName,
      headers: ['#', 'اليوم و التاريخ', 'المحافظه', ...opNames],
      rows: List.generate(6, (d) {
        final dt = addDays(weekStart, d);
        return [
          '${d + 1}',
          formatArabicDate(dt),
          'الإسكندرية',
          for (final n in opNames) data['$d']?[n] ?? '',
        ];
      }),
      mark: (c, t) => c >= 3 && jokerIdleCell(t), // v16
    );
    if (mounted) {
      await showExportedFileSheet(context, file.path, fileName,
          imagePath: imgPath);
    }
  }

  Future<void> _exportCompanyJokersSheet() async {
    final data = _weekForOutput();
    if (!await _okToExport(data)) return; // v17
    final templateBytes =
        await loadTemplateBytes('جوكر.xlsx', 'assets/joker.xlsx');
    final sheetJokers = companySheetJokers(widget.jokerNames, currentRules,
        tempJokers: tempJokerNames(widget.employees));
    final outBytes = buildCompanyJokersSheetBytes(
      templateBytes: templateBytes,
      weekStart: weekStart,
      data: data,
      sheetJokers: sheetJokers,
      gov: teamGov(widget.employees),
    );

    final endDt = addDays(weekStart, 5);
    final dir = await getA2RDirectory();
    final fileName =
        'جدول الزيارات للجواكر من ${weekStart.day}-${weekStart.month} الي ${endDt.day}-${endDt.month}.xlsx';
    await deleteOldExports(dir, weeklyExportPattern('جدول الزيارات للجواكر')); // v15
    final file = File('${dir.path}/$fileName');
    await file.writeAsBytes(outBytes);
    widget.onNotify(
        'تم حفظ شيت الشركة بنفس القالب الأصلي (${sheetJokers.join('، ')})');
    final imgNames = sheetJokers.take(4).toList();
    final imgPath = await saveSheetImage(
      dir: dir,
      xlsxFileName: fileName,
      headers: ['#', 'اليوم و التاريخ', 'المحافظه', ...imgNames],
      rows: List.generate(6, (d) {
        final dt = addDays(weekStart, d);
        return [
          '${d + 1}',
          formatArabicDate(dt),
          'الإسكندرية',
          for (final n in imgNames) data['$d']?[n] ?? '',
        ];
      }),
      mark: (c, t) => c >= 3 && jokerIdleCell(t), // v16
    );
    if (mounted) {
      await showExportedFileSheet(context, file.path, fileName,
          imagePath: imgPath);
    }
  }

  Future<void> _exportSupervisorsSheet() async {
    final list = _getOrBuildSupervisorWeek();
    if (list.any((m) => m.unit.trim().isEmpty)) {
      widget.onNotify(kNoSupRuleMsg);
      return;
    }
    final templateBytes =
        await loadTemplateBytes('مشرف.xlsx', 'assets/supervisor.xlsx');
    final outBytes = buildSupervisorSheetBytes(
      templateBytes: templateBytes,
      weekStart: weekStart,
      list: list,
    );

    final endDt = addDays(weekStart, 5);
    final dir = await getA2RDirectory();
    final fileName =
        'جدول الزيارات للمشرفين من ${weekStart.day}-${weekStart.month} الي ${endDt.day}-${endDt.month}.xlsx';
    await deleteOldExports(dir, weeklyExportPattern('جدول الزيارات للمشرفين')); // v15
    final file = File('${dir.path}/$fileName');
    await file.writeAsBytes(outBytes);
    widget.onNotify('تم حفظ شيت المشرفين بنفس القالب الأصلي');
    final imgPath = await saveSheetImage(
      dir: dir,
      xlsxFileName: fileName,
      headers: ['#', 'اليوم و التاريخ', 'اسم المشرف', 'الوحده', 'المحافظه'],
      rows: List.generate(list.length, (d) {
        final dt = addDays(weekStart, d);
        return [
          '${d + 1}',
          formatArabicDate(dt),
          shortName(list[d].supervisorName),
          list[d].unit,
          list[d].gov,
        ];
      }),
    );
    if (mounted) {
      await showExportedFileSheet(context, file.path, fileName,
          imagePath: imgPath);
    }
  }

  void _editSupervisorDay(int dayIndex, List<SupervisorMove> list) {
    showSupervisorDayDialog(
      context,
      date: addDays(weekStart, dayIndex),
      currentUnit: list[dayIndex].unit,
      onSave: (unit) async {
        final updated = List<SupervisorMove>.from(list);
        updated[dayIndex] = SupervisorMove(
          date: formatDateIso(addDays(weekStart, dayIndex)),
          supervisorName: widget.supervisorName,
          unit: unit,
          gov: teamGov(widget.employees),
        );
        await widget.onUpdateSupervisors(weekKey, updated);
      },
    );
  }

  void _editCell(int dayIndex, String jokerName, String currentVal) {
    showJokerCellDialog(
      context,
      date: addDays(weekStart, dayIndex),
      jokerName: jokerName,
      currentVal: currentVal,
      onSave: (val) async {
        final data = _getOrBuildWeek();
        applyJokerCellValue(
          data: data,
          dayIndex: dayIndex,
          jokerName: jokerName,
          val: val,
          jokerNames: widget.jokerNames,
          onNotify: widget.onNotify,
        );
        await widget.onUpdateJokers(weekKey, data);
      },
    );
  }

  @override
  Widget build(BuildContext context) {
    final data = _weekForOutput();
    final supList = _getOrBuildSupervisorWeek();
    final supWarnings = _checkSupervisorRules(supList);
    final endDt = addDays(weekStart, 5);

    return Scaffold(
      appBar: AppBar(
        title: const Text('جداول الخميس الأسبوعية'),
        actions: [
          IconButton(
            tooltip: 'مشاركة عبر واتساب',
            icon: Icon(Icons.share_rounded, color: kcPri),
            onPressed: _showWeekShareOptions,
          ),
        ],
      ),
      body: ListView(
        padding: const EdgeInsets.all(16),
        children: [
          Container(
            padding: const EdgeInsets.all(14),
            decoration: BoxDecoration(
              color: kcSurf,
              borderRadius: BorderRadius.circular(16),
              border: Border.all(color: kcT12),
            ),
            child: Column(
              children: [
                Row(
                  mainAxisAlignment: MainAxisAlignment.spaceBetween,
                  children: [
                    IconButton(
                      icon: const Icon(Icons.chevron_right),
                      onPressed: () => setState(() => weekStart =
                          addDays(weekStart, -7)),
                    ),
                    Text(
                      '${formatArabicDate(weekStart)}  ←  ${formatArabicDate(endDt)}',
                      style: const TextStyle(fontWeight: FontWeight.bold),
                    ),
                    IconButton(
                      icon: const Icon(Icons.chevron_left),
                      onPressed: () => setState(() =>
                          weekStart = addDays(weekStart, 7)),
                    ),
                  ],
                ),
                const SizedBox(height: 8),
                SegmentedButton<bool>(
                  segments: const [
                    ButtonSegment(
                        value: false,
                        icon: Icon(Icons.groups_rounded),
                        label: Text('جدول الجواكر')),
                    ButtonSegment(
                        value: true,
                        icon: Icon(Icons.supervisor_account_rounded),
                        label: Text('خط سير المشرف')),
                  ],
                  selected: {showSupervisorSection},
                  onSelectionChanged: (s) =>
                      setState(() => showSupervisorSection = s.first),
                ),
              ],
            ),
          ),
          const SizedBox(height: 12),
          if (!showSupervisorSection) ...[
            Wrap(
              spacing: 8,
              runSpacing: 8,
              alignment: WrapAlignment.center,
              children: [
                // زرار التناوب بيظهر بس لو في قاعدة تناوب (ومن أسماء القاعدة)
                if (currentRules.rotationRules().isNotEmpty)
                FilledButton.tonalIcon(
                  onPressed: () => _confirmRegenerate(() async {
                    await widget.onToggleRotation(weekStart);
                    await widget.onUpdateJokers(weekKey, _generateSmartWeek());
                  }),
                  icon: const Icon(Icons.swap_horiz_rounded),
                  label: Builder(builder: (_) {
                    final rr = currentRules.rotationRules().first;
                    final rl = '${rr['rotationLead'] ?? ''}';
                    final rp = (rr['partners'] as List?) ?? const [];
                    final z = rl.isEmpty ? 'جوكر التناوب' : shortName(rl);
                    final p = rp.isEmpty ? 'شريكه' : shortName('${rp.first}');
                    final ua = '${rr['rotUnitA'] ?? ''}';
                    final ub = '${rr['rotUnitB'] ?? ''}';
                    return Text(rotationSwappedFor(weekStart, widget.rotationSwapped)
                        ? 'التناوب: $z ($ub) / $p ($ua)'
                        : 'التناوب: $z ($ua) / $p ($ub)');
                  }),
                ),
                OutlinedButton.icon(
                  onPressed: _smartUpdate,
                  icon: const Icon(Icons.auto_awesome_rounded),
                  label: const Text('تحديث ذكي (إجازات + تكليف + قواعد)'),
                ),
              ],
            ),
            const SizedBox(height: 10),
            Wrap(
              spacing: 8,
              runSpacing: 8,
              alignment: WrapAlignment.center,
              children: [
                FilledButton.icon(
                  onPressed: _exportOperationalSheet,
                  icon: const Icon(Icons.table_chart_rounded),
                  label: const Text('شيت التشغيل'),
                ),
                FilledButton.tonalIcon(
                  onPressed: _exportCompanyJokersSheet,
                  icon: const Icon(Icons.business_rounded),
                  label: const Text('شيت الجواكر للشركة'),
                ),
              ],
            ),
            const SizedBox(height: 14),
            // v17: فحص الأسبوع (للعلم بس — مبيمنعش التصدير)
            Builder(builder: (_) {
              final issues = _weekIssues(data);
              final ok = issues.isEmpty;
              final c = ok ? kcOk : kcAmber;
              return Container(
                margin: const EdgeInsets.only(bottom: 12),
                padding: const EdgeInsets.all(10),
                decoration: BoxDecoration(
                  color: c.withOpacity(0.12),
                  borderRadius: BorderRadius.circular(12),
                  border: Border.all(color: c.withOpacity(0.7)),
                ),
                child: Text(
                  ok
                      ? '✅ فحص الأسبوع: مفيش مشاكل'
                      : 'فحص الأسبوع (${issues.length}):\n⚠️ ${issues.join('\n⚠️ ')}',
                  style: const TextStyle(fontSize: 12.5),
                ),
              );
            }),
            if (widget.jokerNames.isNotEmpty)
              Card(
                color: kcSurf,
                margin: const EdgeInsets.only(bottom: 12),
                shape: RoundedRectangleBorder(
                    borderRadius: BorderRadius.circular(16)),
                child: ExpansionTile(
                  leading: Icon(Icons.bar_chart_rounded,
                      color: kcAmber),
                  title: const Text('عدّاد التغطية (الشهر ده)',
                      style: TextStyle(fontWeight: FontWeight.bold)),
                  children: [Builder(builder: (_) => _coverageCounter())],
                ),
              ),
            ...List.generate(6, (d) {
              final dt = addDays(weekStart, d);
              final dayMap = data['$d'] ?? {};
              return Card(
                color: kcSurf,
                margin: const EdgeInsets.only(bottom: 12),
                shape: RoundedRectangleBorder(
                    borderRadius: BorderRadius.circular(16)),
                child: ExpansionTile(
                  title: Text(
                    '${weekdayName(dt)} - ${formatArabicDate(dt)}',
                    style: const TextStyle(fontWeight: FontWeight.bold),
                  ),
                  children: widget.jokerNames.map((name) {
                    final val = dayMap[name] ?? '';
                    final isLeave = val == 'إجازة';
                    final isCov = val.contains('تغطية');
                    return ListTile(
                      dense: true,
                      title: Text(name),
                      trailing: Container(
                        padding: const EdgeInsets.symmetric(
                            horizontal: 10, vertical: 4),
                        decoration: BoxDecoration(
                          color: isLeave
                              ? Colors.red.withOpacity(0.2)
                              : isCov
                                  ? kcAmber.withOpacity(0.2)
                                  : kcOk.withOpacity(0.15),
                          borderRadius: BorderRadius.circular(8),
                        ),
                        child: Text(
                          val,
                          style: TextStyle(
                            fontWeight: FontWeight.bold,
                            color: isLeave
                                ? kcRed
                                : isCov
                                    ? kcAmber
                                    : kcOk,
                          ),
                        ),
                      ),
                      onTap: () => _editCell(d, name, val),
                      // v21: ضغطة طويلة على اسم الجوكر ← ملفه الشخصي
                      onLongPress: () {
                        final m = widget.employees
                            .where((e) => samePerson(e.name, name));
                        if (m.isNotEmpty) widget.onOpenProfile?.call(m.first);
                      },
                    );
                  }).toList(),
                ),
              );
            }),
          ] else ...[
            if (!supRouteReady(currentRules))
              Container(
                margin: const EdgeInsets.only(bottom: 12),
                padding: const EdgeInsets.all(12),
                decoration: BoxDecoration(
                  color: kcAmber.withOpacity(0.14),
                  borderRadius: BorderRadius.circular(12),
                  border: Border.all(color: kcAmber),
                ),
                child: const Text(kNoSupRuleMsg, style: TextStyle(fontSize: 12.5)),
              ),
            if (supWarnings.isNotEmpty)
              Container(
                margin: const EdgeInsets.only(bottom: 12),
                padding: const EdgeInsets.all(12),
                decoration: BoxDecoration(
                  color: kcAmber.withOpacity(0.14),
                  borderRadius: BorderRadius.circular(12),
                  border: Border.all(color: kcAmber),
                ),
                child: Column(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: supWarnings
                      .map((w) => Padding(
                            padding: const EdgeInsets.only(bottom: 4),
                            child: Row(
                              children: [
                                Icon(Icons.warning_amber_rounded,
                                    color: kcAmber, size: 18),
                                const SizedBox(width: 6),
                                Expanded(
                                    child: Text(w,
                                        style: const TextStyle(fontSize: 12.5))),
                              ],
                            ),
                          ))
                      .toList(),
                ),
              ),
            Row(
              children: [
                Expanded(
                  child: FilledButton.tonalIcon(
                    onPressed: _autoDistributeSupervisorWeek,
                    icon: const Icon(Icons.auto_awesome_rounded),
                    label: const Text('توزيع ذكي للأسبوع'),
                  ),
                ),
                const SizedBox(width: 8),
                Expanded(
                  child: FilledButton.icon(
                    onPressed: _exportSupervisorsSheet,
                    icon: const Icon(Icons.download_rounded),
                    label: const Text('تصدير شيت المشرف'),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 12),
            ...List.generate(6, (d) {
              final dt = addDays(weekStart, d);
              final m = supList[d];
              final isAbis = m.unit.isNotEmpty &&
                  normalizeAr(m.unit) == normalizeAr(currentRules.supHomeUnit);
              return Card(
                color: kcSurf,
                margin: const EdgeInsets.only(bottom: 8),
                shape: RoundedRectangleBorder(
                    borderRadius: BorderRadius.circular(14)),
                child: ListTile(
                  title: Text(
                    '${weekdayName(dt)} - ${formatArabicDate(dt)}',
                    style: const TextStyle(
                        fontWeight: FontWeight.bold, fontSize: 14),
                  ),
                  subtitle: Text(appName(m.supervisorName)),
                  trailing: Container(
                    padding:
                        const EdgeInsets.symmetric(horizontal: 12, vertical: 6),
                    decoration: BoxDecoration(
                      color: isAbis
                          ? kcPri.withOpacity(0.18)
                          : kcInfo.withOpacity(0.18),
                      borderRadius: BorderRadius.circular(8),
                    ),
                    child: Text(
                      m.unit.isEmpty ? "— اضغط واكتب الوحدة —" : m.unit,
                      style: TextStyle(
                        fontWeight: FontWeight.bold,
                        color: isAbis
                            ? kcPri
                            : kcInfo,
                      ),
                    ),
                  ),
                  onTap: () => _editSupervisorDay(d, supList),
                ),
              );
            }),
          ],
        ],
      ),
    );
  }
}

// ==================== 3. MONTHLY TAB ====================

class MonthlyTab extends StatefulWidget {
  final Future<void> Function()? onExported;
  final Future<void> Function()? onRulesChanged;
  final Future<void> Function()? onOpenSettings;
  final List<Employee> employees;
  final List<DailyRecord> records;
  final void Function(String, {bool isError}) onNotify;

  const MonthlyTab({
    super.key,
    required this.employees,
    required this.records,
    required this.onNotify,
    this.onExported,
    this.onRulesChanged,
    this.onOpenSettings,
  });

  @override
  State<MonthlyTab> createState() => _MonthlyTabState();
}

class _MonthlyTabState extends State<MonthlyTab> {
  late DateTime fromDate;
  late DateTime toDate;
  String searchQuery = '';
  String selectedUnitFilter = 'الكل';

  @override
  void initState() {
    super.initState();
    final (f, t) = periodContaining(DateTime.now());
    fromDate = f;
    toDate = t;
  }

  List<DailyRecord> _filteredRecords() {
    return widget.records.where((r) {
      final dt = DateTime.tryParse(r.date);
      if (dt == null) return false;
      return !dt.isBefore(fromDate) && !dt.isAfter(toDate);
    }).toList();
  }

  List<Employee> _filteredEmployees() {
    return widget.employees.where((e) {
      final matchesSearch = searchQuery.isEmpty ||
          normalizeAr(e.name).contains(normalizeAr(searchQuery)) ||
          normalizeAr(e.unit).contains(normalizeAr(searchQuery));
      final matchesUnit = selectedUnitFilter == 'الكل' ||
          normalizeAr(e.unit).contains(normalizeAr(selectedUnitFilter));
      return matchesSearch && matchesUnit;
    }).toList();
  }

  void _openEmployeeDetails(Employee emp, List<DailyRecord> empRecs) {
    final yr = leaveYearOf(toDate);
    final usedAnnual = usedLeaveInYear(emp, widget.records, 'اعتيادي', yr);
    final usedCasual = usedLeaveInYear(emp, widget.records, 'عارضة', yr);
    final remAnnual = annualBalanceFor(emp, yr) - usedAnnual;
    final remCasual = casualBalanceFor(emp, yr) - usedCasual;

    showModalBottomSheet(
      context: context,
      backgroundColor: kcSurf,
      shape: const RoundedRectangleBorder(
        borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
      ),
      builder: (ctx) => Padding(
        padding: const EdgeInsets.all(20),
        child: Column(
          mainAxisSize: MainAxisSize.min,
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Text(
              'كشف حساب: ${appName(emp.name)}',
              style: const TextStyle(fontSize: 18, fontWeight: FontWeight.bold),
            ),
            Text(
              '${emp.unit} • من ${formatDateIso(fromDate)} إلى ${formatDateIso(toDate)}',
              style: TextStyle(fontSize: 12.5, color: kcT60),
            ),
            const SizedBox(height: 10),
            Container(
              padding: const EdgeInsets.all(10),
              decoration: BoxDecoration(
                color: kcBg,
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: kcT12),
              ),
              child: Row(
                mainAxisAlignment: MainAxisAlignment.spaceAround,
                children: [
                  Column(
                    children: [
                      Text('رصيد الاعتيادي المتبقي',
                          style:
                              TextStyle(fontSize: 12.5, color: kcT60)),
                      Text(
                        '$remAnnual / ${annualBalanceFor(emp, yr)}',
                        style: TextStyle(
                          fontSize: 15,
                          fontWeight: FontWeight.bold,
                          color: remAnnual <= 0
                              ? kcRed
                              : kcOk,
                        ),
                      ),
                    ],
                  ),
                  Column(
                    children: [
                      Text('رصيد العارضة المتبقي',
                          style:
                              TextStyle(fontSize: 12.5, color: kcT60)),
                      Text(
                        '$remCasual / ${casualBalanceFor(emp, yr)}',
                        style: TextStyle(
                          fontSize: 15,
                          fontWeight: FontWeight.bold,
                          color: remCasual <= 0
                              ? kcRed
                              : kcInfo,
                        ),
                      ),
                    ],
                  ),
                ],
              ),
            ),
            Divider(height: 20, color: kcT12),
            if (empRecs.isEmpty)
              Padding(
                padding: EdgeInsets.symmetric(vertical: 20),
                child: Center(
                  child: Text(
                      'سجل نظيف — لا توجد إجازات أو تأخيرات في هذه الفترة',
                      style: TextStyle(color: kcPri)),
                ),
              )
            else
              Flexible(
                child: ListView.separated(
                  shrinkWrap: true,
                  itemCount: empRecs.length,
                  separatorBuilder: (_, __) =>
                      Divider(height: 1, color: kcT10),
                  itemBuilder: (_, i) {
                    final r = empRecs[i];
                    final dt = DateTime.tryParse(r.date);
                    final dateLabel = dt != null
                        ? '${weekdayName(dt)} ${formatArabicDate(dt)}'
                        : r.date;
                    return ListTile(
                      dense: true,
                      contentPadding: EdgeInsets.zero,
                      title: Text(dateLabel,
                          style: const TextStyle(fontWeight: FontWeight.bold)),
                      subtitle: Text(
                        '${r.penaltyReason.isNotEmpty ? 'السبب: ${r.penaltyReason} • ' : ''}${r.notes}',
                        style: const TextStyle(fontSize: 12.5),
                      ),
                      trailing: Container(
                        padding: const EdgeInsets.symmetric(
                            horizontal: 8, vertical: 4),
                        decoration: BoxDecoration(
                          color: r.type == 'غياب' || r.type == 'جزاء إداري'
                              ? Colors.red.withOpacity(0.2)
                              : kcInfo.withOpacity(0.2),
                          borderRadius: BorderRadius.circular(8),
                        ),
                        child: Text(r.type,
                            style: const TextStyle(
                                fontSize: 12.5, fontWeight: FontWeight.bold)),
                      ),
                    );
                  },
                ),
              ),
          ],
        ),
      ),
    );
  }

  /// ملخص الشهر قبل التصدير: الإجماليات + مين أكتر غياب + تغطيات كل جوكر.
  Future<bool?> _showMonthSummary(List<DailyRecord> recs) {
    int count(String t) => recs.where((r) => r.type == t).length;
    final rowsNow =
        manPowerRowsFor(employees: widget.employees, from: fromDate, to: toDate);
    final empIds = rowsNow.map((e) => e.id).toSet();
    final orphan = recs
        .where((r) => !empIds.contains(r.employeeId) && isLeaveType(r.type))
        .length;
    final deletedIn = rowsNow.where((r) => r.kind == 'deleted').length;
    final outside = rowsNow.where((r) => r.kind == 'outside').length;
    final manual = rowsNow
        .where((r) => r.kind != 'outside' && r.extra != null && !r.extra!.isEmpty)
        .length;
    final Map<String, int> absences = {};
    for (final r in recs.where((r) => r.type == 'غياب')) {
      final n = shortName(r.employeeName);
      absences[n] = (absences[n] ?? 0) + 1;
    }
    final topAbs = absences.entries.toList()
      ..sort((a, b) => b.value.compareTo(a.value));
    final Map<String, int> covers = {};
    for (final r in recs) {
      String? j;
      if (r.coveredBy.isNotEmpty) j = shortName(r.coveredBy);
      if (r.type == 'تكليف') j = shortName(r.employeeName);
      if (j != null) covers[j] = (covers[j] ?? 0) + 1;
    }
    final coverList = covers.entries.toList()
      ..sort((a, b) => b.value.compareTo(a.value));
    final penalties = recs.where((r) => r.type == 'جزاء إداري').toList();

    Widget stat(String label, int v, Color c) => Expanded(
          child: Container(
            margin: const EdgeInsets.all(3),
            padding: const EdgeInsets.symmetric(vertical: 8),
            decoration: BoxDecoration(
              color: c.withOpacity(0.14),
              borderRadius: BorderRadius.circular(10),
            ),
            child: Column(children: [
              Text('$v',
                  style: TextStyle(
                      fontSize: 18, fontWeight: FontWeight.bold, color: c)),
              Text(label, style: const TextStyle(fontSize: 12.5)),
            ]),
          ),
        );

    return showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: Text(
          'ملخص الفترة ${formatDateIso(fromDate)} ← ${formatDateIso(toDate)}',
          style: const TextStyle(fontSize: 15, fontWeight: FontWeight.bold),
        ),
        content: SizedBox(
          width: double.maxFinite,
          child: SingleChildScrollView(
            child: Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.stretch,
              children: [
                Row(children: [
                  stat('اعتيادي', count('اعتيادي'), kcPri),
                  stat('عارضة', count('عارضة'), kcInfo),
                  stat('غياب', count('غياب'), kcRed),
                ]),
                Row(children: [
                  stat('مرضي', count('مرضي'), kcAmber),
                  stat('جزاء إداري', penalties.length, kcDeepOrange),
                ]),
                if (penalties.isNotEmpty) ...[
                  const SizedBox(height: 8),
                  const Text('الجزاءات:',
                      style: TextStyle(fontWeight: FontWeight.bold)),
                  ...penalties.map((r) => Text(
                        '• ${appName(r.employeeName)} (${r.date})${r.penaltyReason.isNotEmpty ? ' — ${r.penaltyReason}' : ' — من غير سبب مكتوب'}',
                        style: TextStyle(
                            fontSize: 12.5,
                            color: r.penaltyReason.isEmpty
                                ? kcAmber
                                : kcT70),
                      )),
                ],
                if (topAbs.isNotEmpty) ...[
                  const SizedBox(height: 8),
                  const Text('أكتر غياب:',
                      style: TextStyle(fontWeight: FontWeight.bold)),
                  ...topAbs.take(5).map((e) => Text('• ${e.key}: ${e.value} يوم',
                      style: const TextStyle(fontSize: 12.5))),
                ],
                const SizedBox(height: 8),
                const Text('تغطيات كل جوكر:',
                    style: TextStyle(fontWeight: FontWeight.bold)),
                if (coverList.isEmpty)
                  Text('مفيش تغطيات متسجلة في الفترة دي',
                      style: TextStyle(fontSize: 12.5, color: kcT60))
                else
                  ...coverList.map((e) => Text('• ${e.key}: ${e.value}',
                      style: const TextStyle(fontSize: 12.5))),
                if (deletedIn > 0 || outside > 0 || manual > 0) ...[
                  const SizedBox(height: 8),
                  Text(
                    [
                      if (deletedIn > 0) '• $deletedIn اتمسحوا في الفترة دي — هيظهروا لحد آخر الفترة',
                      if (outside > 0) '• $outside من برّه التيم',
                      if (manual > 0) '• $manual من التيم ليهم أيام يدوي',
                    ].join('\n'),
                    style: TextStyle(fontSize: 12.5, color: kcT70),
                  ),
                ],
                if (orphan > 0) ...[
                  const SizedBox(height: 8),
                  Text(
                    'تنبيه: فيه $orphan سجل لأفراد اتمسحوا من التيم قبل الفترة دي — مش هيظهروا في الشيت.',
                    style: TextStyle(fontSize: 12.5, color: kcAmber),
                  ),
                ],
                const SizedBox(height: 8),
                Text(
                  'الشيت بيتملي حسب «قواعد ManPower» (الافتراضي: اعتيادي، عارضة، غياب، مرضي، والجزاء الإداري وسببه).',
                  style: TextStyle(fontSize: 12.5, color: kcT60),
                ),
              ],
            ),
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('رجوع')),
          FilledButton.icon(
            onPressed: () => Navigator.pop(ctx, true),
            icon: const Icon(Icons.download_rounded),
            label: const Text('تصدير الشيت'),
          ),
        ],
      ),
    );
  }

  Future<void> _openPage(Widget w) async {
    await Navigator.of(context).push(MaterialPageRoute(builder: (_) => w));
    if (mounted) setState(() {});
  }

  /// عدد اللي ليهم إضافات يدوي أو من برّه التيم في الفترة دي.
  int _extrasCount() {
    final p = formatDateIso(fromDate);
    return (currentRules.mp.extras[p]?.length ?? 0) +
        currentRules.mp.outsiders
            .where((o) => o.activeIn(p) && currentRules.mp.extraFor(p, o.id) == null)
            .length;
  }

  Future<void> _exportManPower() async {
    final recs = _filteredRecords();
    final go = await _showMonthSummary(recs);
    if (go != true) return;
    final templateBytes =
        await loadTemplateBytes('ManPower.xlsx', 'assets/manpower.xlsx');
    final outBytes = buildManPowerBytes(
      templateBytes: templateBytes,
      employees: widget.employees,
      periodRecords: recs,
      rows: manPowerRowsFor(
          employees: widget.employees, from: fromDate, to: toDate),
    );

    final dir = await getA2RDirectory();
    final fileName = manPowerFileName(toDate);
    await deleteOldExports(dir, manPowerExportPattern(appSettings.mpFile)); // v15
    // نسخ الاسم الافتراضي القديم (ManPower_2026_11) تتمسح برضو — نسخة واحدة بس.
    await deleteOldExports(dir, manPowerExportPattern(kOldDefaultMpFile));
    final file = File('${dir.path}/$fileName');
    await file.writeAsBytes(outBytes);
    final prefs = await SharedPreferences.getInstance();
    await prefs.setString('a2r_mp_last', formatDateIso(toDate));
    await widget.onExported?.call();
    widget.onNotify('تم حفظ $fileName بنفس القالب الأصلي');
    if (mounted) await showExportedFileSheet(context, file.path, fileName);
  }

  @override
  Widget build(BuildContext context) {
    final recs = _filteredRecords();
    final visibleEmps = _filteredEmployees();
    final yr = leaveYearOf(toDate);

    return Scaffold(
      appBar: AppBar(
        title: const Text('تقفيل الشهر • ManPower'),
        actions: [
          IconButton(
            tooltip: 'إعدادات تقفيل الشهر',
            icon: const Icon(Icons.settings_rounded),
            onPressed: () async {
              await Navigator.of(context).push(MaterialPageRoute(
                  builder: (_) => ManPowerSettingsScreen(
                      employees: widget.employees,
                      onChanged: widget.onRulesChanged ?? () async {})));
              if (mounted) setState(() {});
            },
          ),
        ],
      ),
      body: Column(
        children: [
          Padding(
            padding: const EdgeInsets.fromLTRB(16, 12, 16, 8),
            child: Row(
              children: [
                Expanded(
                  child: OutlinedButton(
                    onPressed: () async {
                      final d = await showArabicDatePicker(
                        context: context,
                        initialDate: fromDate,
                      );
                      if (d != null) setState(() => fromDate = d);
                    },
                    child: Text('من: ${formatDateIso(fromDate)}'),
                  ),
                ),
                const SizedBox(width: 8),
                Expanded(
                  child: OutlinedButton(
                    onPressed: () async {
                      final d = await showArabicDatePicker(
                        context: context,
                        initialDate: toDate,
                      );
                      if (d != null) setState(() => toDate = d);
                    },
                    child: Text('إلى: ${formatDateIso(toDate)}'),
                  ),
                ),
              ],
            ),
          ),
          Padding(
            padding: const EdgeInsets.symmetric(horizontal: 16),
            child: SizedBox(
              width: double.infinity,
              child: FilledButton.icon(
                onPressed: _exportManPower,
                icon: const Icon(Icons.download_rounded),
                label: Text('تصدير شيت تقفيل الشهر (${manPowerFileName(toDate)})'),
              ),
            ),
          ),
          Padding(
            padding: const EdgeInsets.fromLTRB(16, 6, 16, 0),
            child: Row(children: [
              Expanded(
                child: OutlinedButton.icon(
                  onPressed: () => _openPage(ManPowerExtrasScreen(
                      employees: widget.employees,
                      records: widget.records,
                      from: fromDate,
                      to: toDate,
                      onChanged: widget.onRulesChanged ?? () async {})),
                  icon: const Icon(Icons.playlist_add_rounded, size: 18),
                  label: Text(
                      'إضافات الشهر${_extrasCount() > 0 ? ' (${_extrasCount()})' : ''}',
                      style: const TextStyle(fontSize: 12.5)),
                ),
              ),
              const SizedBox(width: 8),
              Expanded(
                child: OutlinedButton.icon(
                  onPressed: () => _openPage(ManPowerOrderScreen(
                      employees: widget.employees,
                      from: fromDate,
                      to: toDate,
                      onChanged: widget.onRulesChanged ?? () async {})),
                  icon: const Icon(Icons.swap_vert_rounded, size: 18),
                  label: const Text('ترتيب الشيت', style: TextStyle(fontSize: 12.5)),
                ),
              ),
            ]),
          ),
          Padding(
            padding: const EdgeInsets.fromLTRB(16, 10, 16, 4),
            child: TextField(
              onChanged: (v) => setState(() => searchQuery = v.trim()),
              decoration: InputDecoration(
                hintText: 'بحث بالاسم أو الوحدة...',
                prefixIcon: const Icon(Icons.search_rounded),
                isDense: true,
                filled: true,
                fillColor: kcSurf,
                border: OutlineInputBorder(
                  borderRadius: BorderRadius.circular(14),
                  borderSide: BorderSide.none,
                ),
              ),
            ),
          ),
          SizedBox(
            height: 44,
            child: ListView(
              padding: const EdgeInsets.symmetric(horizontal: 16),
              scrollDirection: Axis.horizontal,
              children: ['الكل', ...uiUnitNames].map((u) {
                final active = selectedUnitFilter == u;
                return Padding(
                  padding: const EdgeInsets.only(left: 6),
                  child: ChoiceChip(
                    label: Text(u, style: const TextStyle(fontSize: 12.5)),
                    selected: active,
                    selectedColor: kcPri,
                    onSelected: (_) => setState(() => selectedUnitFilter = u),
                  ),
                );
              }).toList(),
            ),
          ),
          const SizedBox(height: 6),
          Expanded(
            child: ListView.builder(
              padding: const EdgeInsets.symmetric(horizontal: 16),
              itemCount: visibleEmps.length,
              itemBuilder: (_, i) {
                final emp = visibleEmps[i];
                final empRecs =
                    recs.where((r) => r.employeeId == emp.id).toList();
                final a = empRecs.where((r) => r.type == 'اعتيادي').length;
                final c = empRecs.where((r) => r.type == 'عارضة').length;
                final ab = empRecs.where((r) => r.type == 'غياب').length;
                final s = empRecs.where((r) => r.type == 'مرضي').length;
                final man = extraSummary(currentRules.mp
                    .extraFor(formatDateIso(fromDate), emp.id));
                final remA = annualBalanceFor(emp, yr) -
                    usedLeaveInYear(emp, widget.records, 'اعتيادي', yr);
                final remC = casualBalanceFor(emp, yr) -
                    usedLeaveInYear(emp, widget.records, 'عارضة', yr);
                return Card(
                  color: kcSurf,
                  margin: const EdgeInsets.only(bottom: 8),
                  child: ListTile(
                    onTap: () => _openEmployeeDetails(emp, empRecs),
                    title: Text(appName(emp.name),
                        style: const TextStyle(fontWeight: FontWeight.bold)),
                    subtitle: Text(
                        '${emp.unit} • متبقي: اعتيادي $remA / عارضة $remC'
                        '${man.isEmpty ? '' : '\n$man (يدوي)'}'),
                    trailing: Text(
                      'اعتيادي: $a | عارضة: $c\nغياب: $ab | مرضي: $s',
                      textAlign: TextAlign.left,
                      style: const TextStyle(fontSize: 12.5),
                    ),
                  ),
                );
              },
            ),
          ),
        ],
      ),
    );
  }
}

// ==================== 4. TEAM & BULK PASTE TAB ====================

/// تأكيد قبل مسح فرد — مع تحذير لو ليه سجلات في فترة التقفيل الحالية
/// لأن مسحه بيخفي سجلاته من تقفيل الشهر وشيت ManPower.
/// v21: تأكيد مسح فرد — نفس الشاشة، دالة عامة (التيم + الملف الشخصي).
/// بيرجع true لو اتمسح فعلاً.
Future<bool> confirmDeleteEmployeeDialog(
  BuildContext context, {
  required Employee e,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required Future<void> Function() onChanged,
}) async {
  final (from, to) = periodContaining(DateTime.now());
  final periodCount = records.where((r) {
    if (r.employeeId != e.id) return false;
    final dt = DateTime.tryParse(r.date);
    return dt != null && !dt.isBefore(from) && !dt.isAfter(to);
  }).length;

  final deleted = await showDialog<bool>(
    context: context,
    builder: (ctx) => AlertDialog(
      backgroundColor: kcSurf,
      title: const Text('تأكيد مسح الفرد',
          style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
      content: Text(
        'مسح ${e.name} (${e.unit})؟${periodCount > 0 ? '\n\nليه $periodCount سجل في فترة التقفيل الحالية — هيفضل في شيت ManPower لحد آخر يوم في الفترة (${formatDateIso(to)})، والفترة الجاية مش هيكون فيها.' : ''}',
      ),
      actions: [
        TextButton(
            onPressed: () => Navigator.pop(ctx, false),
            child: const Text('إلغاء')),
        FilledButton(
          style: FilledButton.styleFrom(
              backgroundColor: const Color(0xFFDC2626)),
          onPressed: () async {
            Navigator.pop(ctx, true);
            // v7: صورة صغيرة من بياناته عشان يفضل في ManPower لحد آخر الفترة
            currentRules.mp.deleted.removeWhere((d) => d.id == e.id);
            currentRules.mp.deleted.add(MpDeleted(
                id: e.id,
                name: e.name,
                unit: e.unit,
                gov: e.gov,
                role: e.role,
                deletedOn: formatDateIso(DateTime.now())));
            employees.removeWhere((x) => x.id == e.id);
            await onChanged();
          },
          child: const Text('مسح'),
        ),
      ],
    ),
  );
  return deleted == true;
}

/// v21: تعديل بيانات فرد / إضافة فرد — نفس الشاشة، دالة عامة (التيم + الملف الشخصي).
Future<void> showEditEmployeeDialog(
  BuildContext context, {
  Employee? emp,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required Map<String, List<SupervisorMove>> weeklySupervisors,
  required Future<void> Function() onChanged,
}) async {
  final nameCtrl = TextEditingController(text: emp?.name ?? '');
  final unitCtrl = TextEditingController(text: emp?.unit ?? '');
  final yr = leaveYearOf(DateTime.now());
  final probe = emp ??
      Employee(
          id: '_new',
          name: '',
          unit: '',
          role: 'أساسي',
          annualBalance: appSettings.defAnnual,
          casualBalance: appSettings.defCasual);
  final annualCtrl =
      TextEditingController(text: '${annualBalanceFor(probe, yr)}');
  final casualCtrl =
      TextEditingController(text: '${casualBalanceFor(probe, yr)}');
  bool applyAll = false;
  String role = emp?.role ?? 'أساسي';
  bool inJokerTable = emp?.showInJokerTable ?? isJokerRole(role);

  showDialog(
    context: context,
    builder: (ctx) => StatefulBuilder(
      builder: (ctx, setD) => AlertDialog(
        backgroundColor: kcSurf,
        title: Text(emp == null ? 'إضافة فرد جديد' : 'تعديل بيانات'),
        content: SizedBox(
          width: double.maxFinite,
          child: SingleChildScrollView(
            child: Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.stretch,
              children: [
                TextField(
                  controller: nameCtrl,
                  decoration: const InputDecoration(
                      labelText: 'الاسم الكامل',
                      border: OutlineInputBorder()),
                ),
                const SizedBox(height: 10),
                TextField(
                  controller: unitCtrl,
                  decoration: InputDecoration(
                    labelText: 'الوحدة / الفرع (اكتب أو اختر)',
                    border: const OutlineInputBorder(),
                    suffixIcon: PopupMenuButton<String>(
                      tooltip: 'اختر من القائمة',
                      icon: const Icon(Icons.arrow_drop_down_circle_outlined),
                      onSelected: (v) => setD(() => unitCtrl.text = v),
                      itemBuilder: (_) => orderedUnits(teamUnitNames)
                          .map((u) => PopupMenuItem(value: u, child: Text(u)))
                          .toList(),
                    ),
                  ),
                ),
                const SizedBox(height: 8),
                Wrap(
                  spacing: 6,
                  runSpacing: 6,
                  children: orderedUnits(teamUnitNames).map((u) {
                    final selected = unitCtrl.text.trim() == u;
                    return ChoiceChip(
                      label: Text(u, style: const TextStyle(fontSize: 12.5)),
                      selected: selected,
                      selectedColor: kcPri,
                      onSelected: (_) => setD(() => unitCtrl.text = u),
                    );
                  }).toList(),
                ),
                const SizedBox(height: 12),
                DropdownButtonFormField<String>(
                  value: ['أساسي', 'جوكر', kRoleTempJoker, 'مشرف'].contains(role)
                      ? role
                      : 'أساسي',
                  decoration: const InputDecoration(
                      labelText: 'الوظيفة', border: OutlineInputBorder()),
                  items: ['أساسي', 'جوكر', kRoleTempJoker, 'مشرف']
                      .map((r) => DropdownMenuItem(value: r, child: Text(r)))
                      .toList(),
                  onChanged: (v) => setD(() {
                    role = v ?? 'أساسي';
                    if (isJokerRole(role)) inJokerTable = true;
                  }),
                ),
                if (role == kRoleTempJoker)
                  Padding(
                    padding: EdgeInsets.only(top: 6),
                    child: Text(
                        'جوكر مؤقت: بيظهر في جدول الجواكر وشيت التشغيل بس، ومبيدخلش شيت الجواكر للشركة.',
                        style: TextStyle(fontSize: 12.5, color: kcAmber)),
                  ),
                const SizedBox(height: 10),
                Row(
                  children: [
                    Expanded(
                      child: TextField(
                        controller: annualCtrl,
                        keyboardType: TextInputType.number,
                        decoration: InputDecoration(
                          labelText: 'رصيد اعتيادي $yr',
                          border: OutlineInputBorder(),
                          isDense: true,
                        ),
                      ),
                    ),
                    const SizedBox(width: 8),
                    Expanded(
                      child: TextField(
                        controller: casualCtrl,
                        keyboardType: TextInputType.number,
                        decoration: InputDecoration(
                          labelText: 'رصيد عارضة $yr',
                          border: OutlineInputBorder(),
                          isDense: true,
                        ),
                      ),
                    ),
                  ],
                ),
                CheckboxListTile(
                  value: applyAll,
                  contentPadding: EdgeInsets.zero,
                  dense: true,
                  controlAffinity: ListTileControlAffinity.leading,
                  title: Text('طبّق نفس الرصيد على كل الموظفين ($yr)',
                      style: const TextStyle(fontSize: 12.5)),
                  subtitle: Text(
                      'اللي ليهم رصيد خاص (الأقدم) بيفضل رصيدهم زي ما هو',
                      style: TextStyle(fontSize: 12.5, color: kcT54)),
                  onChanged: (v) => setD(() => applyAll = v ?? false),
                ),
                const SizedBox(height: 4),
                SwitchListTile(
                  value: inJokerTable,
                  contentPadding: EdgeInsets.zero,
                  title: const Text('إظهار في جدول الجواكر الأسبوعي',
                      style: TextStyle(fontSize: 13)),
                  onChanged: (v) => setD(() => inJokerTable = v),
                ),
              ],
            ),
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('إلغاء')),
          FilledButton(
            onPressed: () async {
              if (nameCtrl.text.trim().isEmpty) return;
              final ann = int.tryParse(annualCtrl.text.trim()) ??
                  annualBalanceFor(probe, yr);
              final cas = int.tryParse(casualCtrl.text.trim()) ??
                  casualBalanceFor(probe, yr);
              Employee target;
              if (emp == null) {
                target = Employee(
                  id: DateTime.now().millisecondsSinceEpoch.toString(),
                  name: nameCtrl.text.trim(),
                  unit: unitCtrl.text.trim(),
                  role: role,
                  showInJokerTable: inJokerTable,
                  gov: teamGov(employees),
                  annualBalance: appSettings.defAnnual,
                  casualBalance: appSettings.defCasual,
                );
                employees.add(target);
              } else {
                target = emp;
                final oldShort = shortName(emp.name);
                final newShort = shortName(nameCtrl.text.trim());
                if (!sameShort(oldShort, newShort)) {
                  // تغيير الاسم: السجلات والقواعد بتتنقل للاسم الجديد
                  for (final r in records) {
                    if (r.employeeId == emp.id) r.employeeName = newShort;
                    if (r.coveredBy.isNotEmpty &&
                        sameShort(r.coveredBy, oldShort)) {
                      r.coveredBy = newShort;
                    }
                  }
                  currentRules.renamePerson(oldShort, newShort);
                  // v12: والأسابيع المحفوظة (مفاتيحها أسماء الجواكر) وجدول المشرف
                  // يتنقلوا للاسم الجديد — زي ما بيحصل عند تغيير اسم الوحدة.
                  for (final wk in weeklyJokers.values) {
                    for (final day in wk.values) {
                      for (final k in day.keys.toList()) {
                        if (sameShort(k, oldShort)) {
                          final v = day.remove(k);
                          if (v != null) day[newShort] = v;
                        }
                      }
                    }
                  }
                  for (final list in weeklySupervisors.values) {
                    for (final m in list) {
                      if (sameShort(m.supervisorName, oldShort)) {
                        m.supervisorName = newShort;
                      }
                    }
                  }
                }
                emp.name = nameCtrl.text.trim();
                emp.unit = unitCtrl.text.trim();
                emp.role = role;
                emp.showInJokerTable = inJokerTable;
              }
              setEmployeeYearBalance(target, yr, ann, cas,
                  applyToAll: applyAll);
              Navigator.pop(ctx);
              await onChanged();
            },
            child: const Text('حفظ'),
          ),
        ],
      ),
    ),
  );
}


class TeamTab extends StatefulWidget {
  final List<Employee> employees;
  final List<DailyRecord> records;
  final Map<String, Map<String, Map<String, String>>> weeklyJokers;
  final Map<String, List<SupervisorMove>> weeklySupervisors;
  final Future<void> Function() onChanged;
  final Future<void> Function() onBackup;
  final Future<void> Function() onRestore;
  final bool storageOk;
  final Future<bool> Function() onGrantStorage;
  final Future<void> Function() onOpenRules;
  final Future<void> Function()? onOpenYearBalances;
  final Future<void> Function()? onImportExcel;
  final Future<void> Function()? onTeamTemplate;
  final Future<void> Function()? onOpenSettings;
  final void Function(String, {bool isError}) onNotify;
  final Future<void> Function(Employee)? onQuickLeave; // v17
  final void Function(Employee)? onOpenProfile; // v21

  const TeamTab({
    super.key,
    required this.employees,
    required this.records,
    required this.weeklyJokers,
    required this.weeklySupervisors,
    required this.onChanged,
    required this.onBackup,
    required this.onRestore,
    required this.storageOk,
    required this.onGrantStorage,
    required this.onOpenRules,
    this.onOpenYearBalances,
    this.onImportExcel,
    this.onTeamTemplate,
    this.onOpenSettings,
    required this.onNotify,
    this.onQuickLeave,
    this.onOpenProfile,
  });

  @override
  State<TeamTab> createState() => _TeamTabState();
}

class _TeamTabState extends State<TeamTab> {
  String searchQuery = '';
  String selectedUnitFilter = 'الكل';

  void _openBulkPaste(BuildContext context) {
    final ctrl = TextEditingController();
    showDialog(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('لصق جماعي للتيم'),
        content: Column(
          mainAxisSize: MainAxisSize.min,
          children: [
            Text(
              'الصق كل موظف في سطر بصيغة:\nالاسم - الوحدة - الوظيفة\n(أو انسخ من إكسل مباشرة)',
              style: TextStyle(fontSize: 12.5, color: kcT70),
            ),
            const SizedBox(height: 10),
            TextField(
              controller: ctrl,
              maxLines: 7,
              decoration: const InputDecoration(
                hintText: 'الاسم - الوحدة - أساسي\nالاسم - تغطيات - جوكر',
                border: OutlineInputBorder(),
              ),
            ),
          ],
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx), child: const Text('إلغاء')),
          FilledButton(
            onPressed: () async {
              final lines = ctrl.text
                  .split('\n')
                  .map((e) => e.trim())
                  .where((e) => e.isNotEmpty);
              int added = 0;
              for (final line in lines) {
                final parts = line.contains('\t')
                    ? line.split('\t')
                    : line.split('-');
                final name = parts[0].trim();
                final unit = parts.length > 1 ? parts[1].trim() : '';
                final role = parts.length > 2 ? parts[2].trim() : 'أساسي';
                if (name.isNotEmpty) {
                  widget.employees.add(Employee(
                    id: '${DateTime.now().microsecondsSinceEpoch}_$added',
                    name: name,
                    unit: unit,
                    role: role,
                    showInJokerTable: isJokerRole(role),
                    gov: teamGov(widget.employees),
                  ));
                  added++;
                }
              }
              Navigator.pop(ctx);
              await widget.onChanged();
              widget.onNotify('تمت إضافة $added فرد بنجاح');
            },
            child: const Text('إضافة الكل'),
          ),
        ],
      ),
    );
  }

  void _confirmDeleteEmployee(Employee e) => confirmDeleteEmployeeDialog(
        context,
        e: e,
        employees: widget.employees,
        records: widget.records,
        onChanged: widget.onChanged,
      );

  void _openEditEmployee(BuildContext context, {Employee? emp}) =>
      showEditEmployeeDialog(
        context,
        emp: emp,
        employees: widget.employees,
        records: widget.records,
        weeklyJokers: widget.weeklyJokers,
        weeklySupervisors: widget.weeklySupervisors,
        onChanged: widget.onChanged,
      );

  @override
  Widget build(BuildContext context) {
    final isFiltering =
        searchQuery.isNotEmpty || selectedUnitFilter != 'الكل';
    final visibleList = widget.employees.where((e) {
      final matchesSearch = searchQuery.isEmpty ||
          normalizeAr(e.name).contains(normalizeAr(searchQuery)) ||
          normalizeAr(e.unit).contains(normalizeAr(searchQuery));
      final matchesUnit = selectedUnitFilter == 'الكل' ||
          normalizeAr(e.unit).contains(normalizeAr(selectedUnitFilter)) ||
          normalizeAr(e.role) == normalizeAr(selectedUnitFilter) ||
          (selectedUnitFilter == 'جوكر' && isJokerRole(e.role));
      return matchesSearch && matchesUnit;
    }).toList();

    Widget buildCard(Employee e, int displayIndex, bool allowDrag) {
      return Card(
        key: ValueKey(e.id),
        color: kcSurf,
        margin: const EdgeInsets.only(bottom: 8),
        child: ListTile(
          leading: Row(
            mainAxisSize: MainAxisSize.min,
            children: [
              if (allowDrag)
                ReorderableDragStartListener(
                  index: displayIndex,
                  child: Padding(
                    padding: EdgeInsets.only(left: 8),
                    child: Icon(Icons.drag_handle_rounded,
                        color: kcT54),
                  ),
                ),
              CircleAvatar(
                backgroundColor: isJokerRole(e.role)
                    ? kcAmber.withOpacity(0.2)
                    : e.role == 'مشرف'
                        ? kcInfo.withOpacity(0.2)
                        : kcPri.withOpacity(0.2),
                child: Text(
                  '${displayIndex + 1}',
                  style: const TextStyle(fontWeight: FontWeight.bold),
                ),
              ),
            ],
          ),
          title:
              Text(e.name, style: const TextStyle(fontWeight: FontWeight.bold)),
          subtitle: Builder(builder: (_) {
            final yr = leaveYearOf(DateTime.now());
            final ua = usedLeaveInYear(e, widget.records, 'اعتيادي', yr);
            final uc = usedLeaveInYear(e, widget.records, 'عارضة', yr);
            final low = lowBalance(e, widget.records, yr);
            final own = e.yearBalances.containsKey('$yr');
            return Text(
              '${e.unit} • ${e.role}${e.showInJokerTable ? ' • جدول الجواكر' : ''}${low ? ' • ⚠️ رصيد قليل' : ''}\n'
              'رصيد $yr${own ? ' (خاص)' : ''}: اعتيادي ${annualBalanceFor(e, yr) - ua}/${annualBalanceFor(e, yr)} (استخدم $ua) • عارضة ${casualBalanceFor(e, yr) - uc}/${casualBalanceFor(e, yr)} (استخدم $uc)',
              style: TextStyle(
                  fontSize: 12.5, color: low ? kcRed : null),
            );
          }),
          isThreeLine: true,
          // v21: الضغط على الموظف يفتح ملفه الشخصي (التعديل من جواه)
          onTap: () => widget.onOpenProfile != null
              ? widget.onOpenProfile!(e)
              : _openEditEmployee(context, emp: e),
          onLongPress: widget.onQuickLeave == null || e.role == 'مشرف'
              ? null
              : () => widget.onQuickLeave!(e), // v17
          trailing: Row(
            mainAxisSize: MainAxisSize.min,
            children: [
              IconButton(
                tooltip: 'كشف الموظف',
                icon: Icon(Icons.receipt_long_rounded,
                    color: kcInfo),
                onPressed: () =>
                    showEmployeeStatement(context, e, widget.records),
              ),
              IconButton(
                icon: Icon(Icons.delete_outline, color: kcRed),
                onPressed: () => _confirmDeleteEmployee(e),
              ),
            ],
          ),
        ),
      );
    }

    return Scaffold(
      appBar: AppBar(
        title: Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          mainAxisSize: MainAxisSize.min,
          children: [
            Text('إدارة التيم (${widget.employees.length})'),
          ],
        ),
        actions: [
          IconButton(
            tooltip: 'الإعدادات',
            icon: const Icon(Icons.settings_rounded),
            onPressed: widget.onOpenSettings,
          ),
          IconButton(
            tooltip: 'قواعد التوزيع',
            icon: const Icon(Icons.rule_rounded),
            onPressed: widget.onOpenRules,
          ),
          IconButton(
            tooltip: 'حفظ نسخة احتياطية',
            icon: const Icon(Icons.backup_rounded),
            onPressed: widget.onBackup,
          ),
          IconButton(
            tooltip: 'استعادة نسخة احتياطية',
            icon: const Icon(Icons.restore_rounded),
            onPressed: widget.onRestore,
          ),
          PopupMenuButton<String>(
            tooltip: 'المزيد',
            onSelected: (v) async {
              if (v == 'paste') _openBulkPaste(context);
              if (v == 'xlsx') await widget.onImportExcel?.call();
              if (v == 'tpl') await widget.onTeamTemplate?.call();
              if (v == 'balances') await widget.onOpenYearBalances?.call();
              if (v == 'popup') {
                final prefs = await SharedPreferences.getInstance();
                final off = prefs.getBool('a2r_leave_popup_off') == true;
                await prefs.setBool('a2r_leave_popup_off', !off);
                await prefs.remove('a2r_leave_popup_day');
                widget.onNotify(off
                    ? 'هتظهر «مين إجازة النهارده» أول ما تفتح التطبيق'
                    : 'مش هتظهر «مين إجازة النهارده» لوحدها');
              }
            },
            itemBuilder: (_) => const [
              PopupMenuItem(
                  value: 'xlsx',
                  child: ListTile(
                      leading: Icon(Icons.table_view_rounded),
                      title: Text('استيراد التيم من Excel'))),
              PopupMenuItem(
                  value: 'tpl',
                  child: ListTile(
                      leading: Icon(Icons.download_rounded),
                      title: Text('قالب Excel فاضي للتيم'))),
              PopupMenuItem(
                  value: 'balances',
                  child: ListTile(
                      leading: Icon(Icons.event_available_rounded),
                      title: Text('رصيد السنة + تقرير Excel'))),
              PopupMenuItem(
                  value: 'popup',
                  child: ListTile(
                      leading: Icon(Icons.event_busy_rounded),
                      title: Text('تشغيل/إيقاف «مين إجازة النهارده»'))),
              PopupMenuItem(
                  value: 'paste',
                  child: ListTile(
                      leading: Icon(Icons.content_paste_go_rounded),
                      title: Text('لصق جماعي'))),
            ],
          ),
        ],
      ),
      floatingActionButton: FloatingActionButton.extended(
        onPressed: () => _openEditEmployee(context),
        backgroundColor: kcPri,
        foregroundColor: kcOnPri,
        icon: const Icon(Icons.person_add_rounded),
        label: const Text('إضافة فرد'),
      ),
      body: Column(
        children: [
          if (!widget.storageOk)
            Container(
              margin: const EdgeInsets.fromLTRB(16, 10, 16, 0),
              padding: const EdgeInsets.all(10),
              decoration: BoxDecoration(
                color: kcRed.withOpacity(0.15),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: kcRed),
              ),
              child: Row(
                children: [
                  Icon(Icons.warning_amber_rounded,
                      color: kcRed, size: 20),
                  const SizedBox(width: 8),
                  const Expanded(
                    child: Text(
                      'النسخة الاحتياطية التلقائية متوقفة: التطبيق محتاج إذن الوصول للملفات، وإلا البيانات هتضيع لما تمسح التطبيق عشان التحديث.',
                      style: TextStyle(fontSize: 12.5),
                    ),
                  ),
                  TextButton(
                    onPressed: widget.onGrantStorage,
                    child: const Text('اسمح'),
                  ),
                ],
              ),
            )
          else
            Padding(
              padding: EdgeInsets.fromLTRB(16, 8, 16, 0),
              child: Row(
                children: [
                  Icon(Icons.verified_rounded,
                      color: kcPri, size: 16),
                  SizedBox(width: 6),
                  Expanded(
                    child: Text(
                      'نسخة احتياطية تلقائية كل يوم في فولدر A2R Team/Backups (آخر ١٤ يوم)',
                      style: TextStyle(fontSize: 12.5, color: kcT60),
                    ),
                  ),
                ],
              ),
            ),
          Padding(
            padding: const EdgeInsets.fromLTRB(16, 10, 16, 4),
            child: TextField(
              onChanged: (v) => setState(() => searchQuery = v.trim()),
              decoration: InputDecoration(
                hintText: 'بحث بالاسم أو الوحدة...',
                prefixIcon: const Icon(Icons.search_rounded),
                isDense: true,
                filled: true,
                fillColor: kcSurf,
                border: OutlineInputBorder(
                  borderRadius: BorderRadius.circular(14),
                  borderSide: BorderSide.none,
                ),
              ),
            ),
          ),
          SizedBox(
            height: 44,
            child: ListView(
              padding: const EdgeInsets.symmetric(horizontal: 16),
              scrollDirection: Axis.horizontal,
              children: ['الكل', 'جوكر', ...uiUnitNames].map((u) {
                final active = selectedUnitFilter == u;
                return Padding(
                  padding: const EdgeInsets.only(left: 6),
                  child: ChoiceChip(
                    label: Text(u, style: const TextStyle(fontSize: 12.5)),
                    selected: active,
                    selectedColor: kcPri,
                    onSelected: (_) => setState(() => selectedUnitFilter = u),
                  ),
                );
              }).toList(),
            ),
          ),
          const SizedBox(height: 6),
          if (widget.employees.isEmpty)
            Container(
              margin: const EdgeInsets.fromLTRB(16, 8, 16, 0),
              padding: const EdgeInsets.all(14),
              decoration: BoxDecoration(
                color: kcInfo.withOpacity(0.12),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: kcInfo),
              ),
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  const Text(
                    'التيم فاضي. التطبيق بينزل من غير أي بيانات — رجّع النسخة الاحتياطية بتاعتك، أو ضيف الأفراد بإيدك.',
                    style: TextStyle(fontSize: 13),
                  ),
                  const SizedBox(height: 8),
                  FilledButton.icon(
                    onPressed: widget.onRestore,
                    icon: const Icon(Icons.restore_rounded),
                    label: const Text('رجّع نسخة احتياطية'),
                  ),
                ],
              ),
            ),
          Expanded(
            child: isFiltering
                ? ListView.builder(
                    padding: const EdgeInsets.fromLTRB(16, 4, 16, 90),
                    itemCount: visibleList.length,
                    itemBuilder: (_, i) => buildCard(visibleList[i], i, false),
                  )
                : ReorderableListView.builder(
                    padding: const EdgeInsets.fromLTRB(16, 4, 16, 90),
                    buildDefaultDragHandles: false,
                    itemCount: widget.employees.length,
                    onReorder: (oldIndex, newIndex) async {
                      if (newIndex > oldIndex) newIndex -= 1;
                      final item = widget.employees.removeAt(oldIndex);
                      widget.employees.insert(newIndex, item);
                      await widget.onChanged();
                    },
                    itemBuilder: (_, i) =>
                        buildCard(widget.employees[i], i, true),
                  ),
          ),
        ],
      ),
    );
  }
}

// ==================== v21: الملف الشخصي للموظف ====================
// الضغط على موظف (من التيم، أو ضغطة طويلة على جوكر/خانة أسبوع، أو من
// شاشة المتواجدين) يفتح صفحة واحدة فيها: بياناته، إجازاته (اللي فاتت
// واللي جاية)، تحركاته لو جوكر/جوكر مؤقت/تناوب/مشرف، القواعد المرتبط
// بيها، ومكانه الأسبوع ده والجاي — وكل حاجة قابلة للتعديل من هنا بنفس
// شاشات وحفظ التطبيق (مفيش بيانات موازية).

/// قاعدة مرتبطة بالموظف (للعرض في الملف الشخصي + فتح محررها).
class ProfileRuleRef {
  final String group; // جوكر / مشرف / عام
  final String cardKey; // مفتاح الكارت في شاشة القواعد (jc|.. / cr|.. / b|.. / x|..)
  final String title;
  final String summary;
  final bool enabled;
  final CustomRule? custom; // لو قاعدة إضافية (للحذف من others/members)
  const ProfileRuleRef({
    required this.group,
    required this.cardKey,
    required this.title,
    required this.summary,
    this.enabled = true,
    this.custom,
  });
}

/// كل القواعد اللي الموظف مذكور فيها (إضافية + أساسية + نسخ إضافية +
/// قواعد وحدته العامة). من البيانات بس.
List<ProfileRuleRef> profileRulesFor(Employee e, TeamRules r) {
  final out = <ProfileRuleRef>[];
  bool me(String n) => n.trim().isNotEmpty && sameShort(n, e.name);
  bool anyMe(Iterable<String> ns) => ns.any(me);

  for (final c in r.custom) {
    if (!c.allNames.any(me)) continue;
    out.add(ProfileRuleRef(
      group: customRuleTarget(c.type),
      cardKey: c.type == kRuleJokerCard ? 'jc|${c.id}' : 'cr|${c.id}',
      title: (kCustomRuleTypeLabels[c.type] ?? c.type).split(':').first,
      summary: c.describe,
      enabled: c.enabled,
      custom: c,
    ));
  }

  void builtin(String key, bool hit, String summary) {
    if (!hit || !r.isOn(key)) return;
    out.add(ProfileRuleRef(
      group: kBuiltinTarget[key] ?? kTypeGeneral,
      cardKey: 'b|$key',
      title: kBuiltinLabels[key] ?? key,
      summary: summary,
    ));
  }

  final compIdx = r.companyJokers.indexWhere(me);
  builtin(kBCompany, compIdx >= 0,
      'من جواكر شيت الشركة (ترتيبه ${compIdx + 1} من ${r.companyJokers.length})');
  builtin(
      kBAjami,
      me(r.ajamiJoker) || anyMe(r.ajamiChain),
      me(r.ajamiJoker)
          ? 'مثبت في ${r.ajamiJokerUnit}${r.ajamiJokerAltUnit.isEmpty ? '' : ' / ${r.ajamiJokerAltUnit}'}'
              '${r.ajamiChain.isEmpty ? '' : ' — بدلاؤه: ${r.ajamiChain.map(shortName).join('، ')}'}'
          : 'بديل لـ${shortName(r.ajamiJoker)} وقت إجازته (وحدته ${r.ajamiJokerUnit})');
  builtin(kBAbis, me(r.abisJoker),
      'وحدته ${r.abisJokerBase} — بيغطي وقت الإجازة: ${r.abisJokerCovers.join('، ')}');
  builtin(
      kBMoharam,
      me(r.moharamJoker) || me(r.moharamBasic),
      me(r.moharamJoker)
          ? 'مربوط بـ${shortName(r.moharamBasic)} في ${r.moharamUnit} — تناوب مع ${r.moharamAltUnit}'
              '${r.moharamJokerCovers.isEmpty ? '' : ' — بيغطي: ${r.moharamJokerCovers.join('، ')}'}'
          : 'الجوكر ${shortName(r.moharamJoker)} مربوط بيه في ${r.moharamUnit}');
  builtin(kBMontaza, me(r.montazaJoker),
      'مثبت في ${r.montazaJokerUnit}${r.montazaJokerAltUnit.isEmpty ? '' : ' / ${r.montazaJokerAltUnit}'} طول ما فيها أساسي واحد');
  builtin(
      kBRotation,
      me(r.rotationLead) || anyMe(r.partners),
      'تناوب بين ${r.rotUnitA} و${r.rotUnitB} مع '
          '${[r.rotationLead, ...r.partners].where((n) => !me(n)).map(shortName).join('، ')} — بيقعد أساسي في وحدته');
  builtin(kBSupAvoid, me(r.supAvoidJoker),
      'المشرف ميروحش ${r.supAvoidUnit} يوم ما هو فيها');
  builtin(kBSupFollow, me(r.supFollowJoker),
      'لو هو برة وحدته المشرف يروح ${r.supFollowUnit}');
  builtin(kBSaturday, me(r.saturdayAbisName),
      'السبت المشرف ميروحش وحدته طول ما هو فيها');

  // نسخ إضافية (تناوب / مربوط بأساسي)
  final rotExtra = r.extraInstances[kBRotation] ?? const [];
  for (var i = 0; i < rotExtra.length; i++) {
    final m = rotExtra[i];
    final lead = '${m['rotationLead'] ?? ''}';
    final partners =
        ((m['partners'] as List?) ?? const []).map((x) => '$x').toList();
    if (!me(lead) && !anyMe(partners)) continue;
    out.add(ProfileRuleRef(
      group: kTypeJoker,
      cardKey: 'x|$kBRotation|$i',
      title: '${kBuiltinLabels[kBRotation]} (${i + 2})',
      summary:
          'تناوب بين ${m['rotUnitA'] ?? ''} و${m['rotUnitB'] ?? ''} — بيقعد أساسي في وحدته',
    ));
  }
  final mohExtra = r.extraInstances[kBMoharam] ?? const [];
  for (var i = 0; i < mohExtra.length; i++) {
    final m = mohExtra[i];
    if (!me('${m['moharamJoker'] ?? ''}') &&
        !me('${m['moharamBasic'] ?? ''}')) {
      continue;
    }
    out.add(ProfileRuleRef(
      group: kTypeJoker,
      cardKey: 'x|$kBMoharam|$i',
      title: '${kBuiltinLabels[kBMoharam]} (${i + 2})',
      summary:
          'الجوكر ${shortName('${m['moharamJoker'] ?? ''}')} مربوط بـ${shortName('${m['moharamBasic'] ?? ''}')} في ${m['moharamUnit'] ?? ''}',
    ));
  }

  // قواعد عامة على وحدته
  final uk = matchUnitKeyGlobal(e.unit);
  if (uk != null && r.isOn(kBHeadcount)) {
    final req = r.headcount[uk];
    final single = r.singleUnits.any((u) => normalizeAr(u) == normalizeAr(uk));
    if (req != null || single) {
      out.add(ProfileRuleRef(
        group: kTypeGeneral,
        cardKey: 'b|$kBHeadcount',
        title: kBuiltinLabels[kBHeadcount]!,
        summary:
            'وحدته $uk: العدد المطلوب ${r.requiredIn(uk)}${single ? ' — وحدة فرد واحد' : ''}',
      ));
    }
  }
  final closures = r.closureRules();
  for (var i = 0; i < closures.length; i++) {
    final m = closures[i];
    final cu = '${m['closureUnit'] ?? ''}';
    final mv = '${m['closureMoveTo'] ?? ''}';
    final wd = m['closureWeekday'] is int
        ? m['closureWeekday'] as int
        : int.tryParse('${m['closureWeekday'] ?? ''}') ?? DateTime.saturday;
    final hit = uk != null &&
        (normalizeAr(cu) == normalizeAr(uk) ||
            normalizeAr(mv) == normalizeAr(uk));
    if (!hit) continue;
    out.add(ProfileRuleRef(
      group: kTypeGeneral,
      cardKey: i == 0 ? 'b|$kBClosure' : 'x|$kBClosure|${i - 1}',
      title: kBuiltinLabels[kBClosure]!,
      summary:
          '$cu إجازة رسمية يوم ${arabicWeekdays[wd - 1]} وموظفينها بيروحوا $mv',
    ));
  }
  return out;
}

/// سجلات الموظف كلها (إجازات/غياب/تكليف/تأخير/جزاء) الأحدث الأول.
List<DailyRecord> profileRecordsFor(Employee e, List<DailyRecord> records) {
  final out = records.where((r) => r.employeeId == e.id).toList()
    ..sort((a, b) => b.date.compareTo(a.date));
  return out;
}

/// إجازات/تكليفات لسه مجاش وقتها (بعد النهارده) الأقرب الأول.
List<DailyRecord> profileUpcomingRecords(
    Employee e, List<DailyRecord> records, DateTime today) {
  final t = DateTime(today.year, today.month, today.day);
  final out = records.where((r) {
    if (r.employeeId != e.id) return false;
    if (!isLeaveType(r.type) && r.type != 'تكليف') return false;
    final d = DateTime.tryParse(r.date);
    return d != null && DateTime(d.year, d.month, d.day).isAfter(t);
  }).toList()
    ..sort((a, b) => a.date.compareTo(b.date));
  return out;
}

/// «بعد X يوم» بشكل طبيعي.
String profileDaysLeftLabel(int days) {
  if (days <= 0) return 'النهارده';
  if (days == 1) return 'بكره';
  if (days == 2) return 'بعد بكره';
  if (days <= 10) return 'بعد $days أيام';
  return 'بعد $days يوم';
}

/// تحرّك واحد للجوكر/المشرف (مشتق من الأسابيع المحفوظة والسجلات).
class ProfileMove {
  final DateTime date;
  final String text;
  final String kind; // cover | task | place | sup | reserve
  final bool upcoming;
  const ProfileMove(this.date, this.text, this.kind, this.upcoming);
}

/// تحركات الموظف: من جداول الأسابيع المحفوظة (خانته كل يوم) + تكليفاته
/// وتغطياته المسجلة في اليومية + خط سير المشرف. الأسابيع اللي متسجلتش
/// (اتولدت للعرض بس وماتحفظتش) مش بتظهر هنا.
List<ProfileMove> profileMovements({
  required Employee e,
  required List<DailyRecord> records,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required Map<String, List<SupervisorMove>> weeklySupervisors,
  required DateTime today,
}) {
  final t = DateTime(today.year, today.month, today.day);
  final out = <ProfileMove>[];
  final seen = <String>{};
  void add(DateTime d, String text, String kind) {
    final key = '${formatDateIso(d)}|$text';
    if (!seen.add(key)) return;
    out.add(ProfileMove(d, text, kind, d.isAfter(t)));
  }

  bool me(String n) => n.trim().isNotEmpty && sameShort(n, e.name);

  // من جداول الجواكر المحفوظة
  weeklyJokers.forEach((wk, days) {
    final sat = DateTime.tryParse(wk);
    if (sat == null) return;
    days.forEach((di, dayMap) {
      final d = int.tryParse(di);
      if (d == null || d < 0 || d > 5) return;
      final date = addDays(sat, d);
      for (final entry in dayMap.entries) {
        if (!me(entry.key)) continue;
        final val = entry.value.trim();
        if (val.isEmpty || val == 'إجازة') continue;
        if (val == 'احتياطي') {
          add(date, 'احتياطي (مش متحرك)', 'reserve');
          continue;
        }
        final isCover = val.contains('(تغطية)');
        final unit = val.replaceAll('(تغطية)', '').trim();
        // سبب التغطية لو معروف من سجلات اليوم
        var reason = '';
        for (final r in records) {
          if (r.date != formatDateIso(date)) continue;
          if (r.coveredBy.isNotEmpty && me(r.coveredBy)) {
            reason = ' — تغطية ${r.type} ${appName(r.employeeName)}';
            break;
          }
        }
        if (reason.isEmpty && isCover) {
          for (final r in records) {
            if (r.date != formatDateIso(date) || !isLeaveType(r.type)) {
              continue;
            }
            if (matchUnitKeyGlobal(r.unit) == matchUnitKeyGlobal(unit)) {
              reason = ' — تغطية ${r.type} ${appName(r.employeeName)}';
              break;
            }
          }
        }
        add(date, '${isCover ? 'غطّى' : 'في'} $unit$reason',
            isCover ? 'cover' : 'place');
      }
    });
  });

  // تكليفات وتغطيات مسجلة في اليومية
  for (final r in records) {
    final d = DateTime.tryParse(r.date);
    if (d == null) continue;
    final date = DateTime(d.year, d.month, d.day);
    if (r.employeeId == e.id && r.type == 'تكليف') {
      final sub = r.penaltyReason.trim();
      add(date, 'تكليف إلى ${r.unit}${sub.isEmpty ? '' : ' ($sub)'}', 'task');
    }
    if (r.coveredBy.isNotEmpty && me(r.coveredBy) && r.employeeId != e.id) {
      add(date, 'غطّى مكان ${appName(r.employeeName)} في ${r.unit} (${r.type})',
          'cover');
    }
  }

  // خط سير المشرف
  weeklySupervisors.forEach((wk, list) {
    for (final m in list) {
      if (!me(m.supervisorName) || m.unit.trim().isEmpty) continue;
      final d = DateTime.tryParse(m.date);
      if (d == null) continue;
      add(DateTime(d.year, d.month, d.day), 'خط سير: ${m.unit}', 'sup');
    }
  });

  out.sort((a, b) => b.date.compareTo(a.date));
  return out;
}

class EmployeeProfileScreen extends StatefulWidget {
  final String employeeId;
  final List<Employee> employees;
  final List<DailyRecord> records;
  final List<String> jokerNames;
  final String supervisorName;
  final Map<String, Map<String, Map<String, String>>> weeklyJokers;
  final Map<String, List<SupervisorMove>> weeklySupervisors;
  final bool rotationSwapped;
  final Future<void> Function() onChanged;
  final Future<void> Function(DailyRecord) onAddRecord;
  final Future<void> Function(List<DailyRecord>) onAddManyRecords;
  final Future<void> Function(String, DailyRecord) onUpdateRecord;
  final Future<void> Function(String, {bool wholeGroup}) onDeleteRecord;
  final Future<void> Function(String, Map<String, Map<String, String>>)
      onUpdateJokers;
  final Future<void> Function(String, List<SupervisorMove>) onUpdateSupervisors;
  final Future<void> Function(String group, String cardKey) onOpenRules;
  final void Function(String, {bool isError}) onNotify;

  const EmployeeProfileScreen({
    super.key,
    required this.employeeId,
    required this.employees,
    required this.records,
    required this.jokerNames,
    required this.supervisorName,
    required this.weeklyJokers,
    required this.weeklySupervisors,
    required this.rotationSwapped,
    required this.onChanged,
    required this.onAddRecord,
    required this.onAddManyRecords,
    required this.onUpdateRecord,
    required this.onDeleteRecord,
    required this.onUpdateJokers,
    required this.onUpdateSupervisors,
    required this.onOpenRules,
    required this.onNotify,
  });

  @override
  State<EmployeeProfileScreen> createState() => _EmployeeProfileScreenState();
}

class _EmployeeProfileScreenState extends State<EmployeeProfileScreen> {
  bool _allLeaves = false;
  bool _allMoves = false;
  int _year = leaveYearOf(DateTime.now());

  Employee? get _emp {
    for (final e in widget.employees) {
      if (e.id == widget.employeeId) return e;
    }
    return null;
  }

  DateTime get _today {
    final n = DateTime.now();
    return DateTime(n.year, n.month, n.day);
  }

  void _refresh() {
    if (mounted) setState(() {});
  }

  Future<void> _recordDialog(Employee e,
      {DailyRecord? editing, String? presetType, DateTime? date}) async {
    await showRecordDialog(
      context,
      employees: widget.employees,
      records: widget.records,
      jokerNames: widget.jokerNames,
      weeklyJokers: widget.weeklyJokers,
      rotationSwapped: widget.rotationSwapped,
      initialDate: date ?? _today,
      onAdd: widget.onAddRecord,
      onAddMany: widget.onAddManyRecords,
      onUpdate: widget.onUpdateRecord,
      onDelete: widget.onDeleteRecord,
      onNotify: widget.onNotify,
      editing: editing,
      presetEmp: e,
      presetType: presetType,
    );
    _refresh();
  }

  Widget _head(String title, {Widget? trailing}) => Padding(
        padding: const EdgeInsets.fromLTRB(4, 18, 4, 8),
        child: Row(
          children: [
            Expanded(
              child: Text(title,
                  style: const TextStyle(
                      fontSize: 16, fontWeight: FontWeight.bold)),
            ),
            if (trailing != null) trailing,
          ],
        ),
      );

  Widget _chip(String text, Color c) => Container(
        padding: const EdgeInsets.symmetric(horizontal: 9, vertical: 3),
        decoration: BoxDecoration(
          color: c.withValues(alpha: 0.16),
          borderRadius: BorderRadius.circular(20),
          border: Border.all(color: c.withValues(alpha: 0.7)),
        ),
        child: Text(text,
            style:
                TextStyle(fontSize: 12.5, fontWeight: FontWeight.bold, color: c)),
      );

  Color _typeColor(String type) => type == 'تكليف'
      ? kcOrange
      : type == 'غياب' || type == 'جزاء إداري'
          ? kcRed
          : type == 'مرضي'
              ? kcViolet
              : type == 'تأخير'
                  ? kcAmber
                  : kcInfo;

  Widget _recordRow(Employee e, DailyRecord r, {bool upcoming = false}) {
    final d = DateTime.tryParse(r.date);
    final daysLeft = d == null ? 0 : daysBetween(_today, d);
    final sub = <String>[
      if (r.unit.trim().isNotEmpty) r.unit,
      if (r.coveredBy.trim().isNotEmpty) 'تغطية: ${appName(r.coveredBy)}',
      if (r.type == 'تكليف' && r.penaltyReason.trim().isNotEmpty)
        r.penaltyReason,
      if (r.type != 'تكليف' && r.penaltyReason.trim().isNotEmpty)
        r.penaltyReason,
      if (r.notes.trim().isNotEmpty) r.notes,
    ].join(' • ');
    return Card(
      color: kcSurf,
      margin: const EdgeInsets.only(bottom: 6),
      shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(12)),
      child: ListTile(
        dense: true,
        leading: _chip(r.type, _typeColor(r.type)),
        title: Text(
          d == null
              ? r.date
              : '${weekdayName(d)} ${formatArabicDate(d)}'
                  '${upcoming ? ' — ${profileDaysLeftLabel(daysLeft)}' : ''}',
          style: const TextStyle(fontWeight: FontWeight.bold, fontSize: 13.5),
        ),
        subtitle: sub.isEmpty
            ? null
            : Text(sub, style: TextStyle(fontSize: 12.5, color: kcT60)),
        trailing: Row(
          mainAxisSize: MainAxisSize.min,
          children: [
            IconButton(
              tooltip: 'تعديل',
              visualDensity: VisualDensity.compact,
              icon: Icon(Icons.edit_rounded, size: 19, color: kcInfo),
              onPressed: () => _recordDialog(e, editing: r),
            ),
            IconButton(
              tooltip: 'مسح',
              visualDensity: VisualDensity.compact,
              icon: Icon(Icons.delete_outline_rounded, size: 19, color: kcRed),
              onPressed: () async {
                await confirmDeleteRecordDialog(
                    context, r, widget.onDeleteRecord,
                    records: widget.records);
                _refresh();
              },
            ),
          ],
        ),
        onTap: () => _recordDialog(e, editing: r),
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    final e = _emp;
    if (e == null) {
      return Scaffold(
        appBar: AppBar(title: const Text('الملف الشخصي')),
        body: const Center(child: Text('الموظف ده اتمسح من التيم')),
      );
    }
    final rules = currentRules;
    final isRotation = rules.isRotationPersonName(e.name);
    final roleLabel = e.role == kRoleTempJoker
        ? 'جوكر مؤقت'
        : e.role == 'جوكر'
            ? 'جوكر'
            : e.role == 'مشرف'
                ? 'مشرف'
                : isRotation
                    ? 'تناوب (أساسي)'
                    : 'أساسي';
    final mpUnit = manPowerUnitCell(ManPowerRow(
        id: e.id, name: e.name, unit: e.unit, gov: e.gov, role: e.role));
    final upcoming = profileUpcomingRecords(e, widget.records, _today);
    final allRecs = profileRecordsFor(e, widget.records);
    final pastRecs = allRecs.where((r) => !upcoming.contains(r)).toList();
    final moves = profileMovements(
      e: e,
      records: widget.records,
      weeklyJokers: widget.weeklyJokers,
      weeklySupervisors: widget.weeklySupervisors,
      today: _today,
    );
    final upMoves = moves.where((m) => m.upcoming).toList().reversed.toList();
    final pastMoves = moves.where((m) => !m.upcoming).toList();
    final myRules = profileRulesFor(e, rules);
    CustomRule? jokerCard;
    for (final c in rules.custom) {
      if (c.type == kRuleJokerCard && sameShort(c.person, e.name)) {
        jokerCard = c;
        break;
      }
    }

    return Scaffold(
      appBar: AppBar(
        title: Text('الملف الشخصي — ${appName(e.name)}'),
        actions: [
          IconButton(
            tooltip: 'كشف السنة (واتساب)',
            icon: const Icon(Icons.receipt_long_rounded),
            onPressed: () =>
                showEmployeeStatement(context, e, widget.records),
          ),
        ],
      ),
      body: ListView(
        padding: const EdgeInsets.fromLTRB(16, 12, 16, 40),
        children: [
          // ---------- البيانات ----------
          Card(
            color: kcSurf,
            shape:
                RoundedRectangleBorder(borderRadius: BorderRadius.circular(16)),
            child: Padding(
              padding: const EdgeInsets.all(14),
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  Row(
                    children: [
                      CircleAvatar(
                        radius: 26,
                        backgroundColor: isJokerRole(e.role)
                            ? kcAmber.withValues(alpha: 0.22)
                            : e.role == 'مشرف'
                                ? kcInfo.withValues(alpha: 0.22)
                                : kcPri.withValues(alpha: 0.22),
                        child: Text(
                          e.name.trim().isEmpty
                              ? '؟'
                              : e.name.trim().substring(0, 1),
                          style: const TextStyle(
                              fontSize: 20, fontWeight: FontWeight.bold),
                        ),
                      ),
                      const SizedBox(width: 12),
                      Expanded(
                        child: Column(
                          crossAxisAlignment: CrossAxisAlignment.start,
                          children: [
                            Text(e.name,
                                style: const TextStyle(
                                    fontSize: 18, fontWeight: FontWeight.bold)),
                            const SizedBox(height: 4),
                            Wrap(spacing: 6, runSpacing: 6, children: [
                              _chip(roleLabel,
                                  isJokerRole(e.role) ? kcAmber : kcPri),
                              if (isRotation && isJokerRole(e.role))
                                _chip('تناوب', kcInfo),
                              if (e.showInJokerTable)
                                _chip('في جدول الجواكر', kcT60),
                            ]),
                          ],
                        ),
                      ),
                    ],
                  ),
                  const SizedBox(height: 10),
                  Text(
                    'الوحدة: ${e.unit.isEmpty ? '—' : e.unit}'
                    '${e.gov.isEmpty ? '' : ' • المحافظة: ${e.gov}'}\n'
                    'في شيت ManPower: ${e.name} — عمود الوحدة «$mpUnit»',
                    style: TextStyle(fontSize: 13, color: kcT70, height: 1.5),
                  ),
                  const SizedBox(height: 12),
                  Wrap(spacing: 8, runSpacing: 8, children: [
                    FilledButton.icon(
                      onPressed: () async {
                        await showEditEmployeeDialog(
                          context,
                          emp: e,
                          employees: widget.employees,
                          records: widget.records,
                          weeklyJokers: widget.weeklyJokers,
                          weeklySupervisors: widget.weeklySupervisors,
                          onChanged: widget.onChanged,
                        );
                        _refresh();
                      },
                      icon: const Icon(Icons.edit_rounded, size: 18),
                      label: const Text('تعديل بياناته'),
                    ),
                    OutlinedButton.icon(
                      onPressed: () => _recordDialog(e),
                      icon: const Icon(Icons.event_busy_rounded, size: 18),
                      label: const Text('تسجيل حالة / تكليف'),
                    ),
                  ]),
                ],
              ),
            ),
          ),

          // ---------- الإجازات ----------
          _head('الإجازات والسجلات'),
          _balanceCard(e),
          if (upcoming.isNotEmpty) ...[
            Padding(
              padding: const EdgeInsets.fromLTRB(4, 12, 4, 8),
              child: Row(children: [
                Icon(Icons.upcoming_rounded, color: kcAmber, size: 19),
                const SizedBox(width: 6),
                Text('إجازات جاية (${upcoming.length})',
                    style: const TextStyle(
                        fontSize: 14.5, fontWeight: FontWeight.bold)),
              ]),
            ),
            for (final r in upcoming) _recordRow(e, r, upcoming: true),
          ],
          const SizedBox(height: 8),
          if (pastRecs.isEmpty && upcoming.isEmpty)
            Padding(
              padding: const EdgeInsets.symmetric(vertical: 14),
              child: Text('مفيش إجازات مسجلة',
                  textAlign: TextAlign.center,
                  style: TextStyle(color: kcT54)),
            )
          else
            ..._groupedRecords(e, pastRecs),

          // ---------- كارت الجوكر ----------
          if (jokerCard != null) ...[
            _head('كارت الجوكر ووحداته'),
            _jokerCardSection(e, jokerCard),
          ],

          // ---------- التحركات ----------
          if (isJokerRole(e.role) ||
              isRotation ||
              e.role == 'مشرف' ||
              moves.isNotEmpty) ...[
            _head('تحركاته'),
            if (upMoves.isNotEmpty) ...[
              Padding(
                padding: const EdgeInsets.fromLTRB(4, 0, 4, 8),
                child: Text('تحركات جاية (${upMoves.length})',
                    style: const TextStyle(
                        fontSize: 14.5, fontWeight: FontWeight.bold)),
              ),
              for (final m in upMoves) _moveRow(m),
              const SizedBox(height: 6),
            ],
            if (pastMoves.isEmpty && upMoves.isEmpty)
              Padding(
                padding: const EdgeInsets.symmetric(vertical: 14),
                child: Text('مفيش تحركات مسجلة',
                    textAlign: TextAlign.center,
                    style: TextStyle(color: kcT54)),
              )
            else ...[
              for (final m in (_allMoves ? pastMoves : pastMoves.take(30)))
                _moveRow(m),
              if (pastMoves.length > 30)
                TextButton(
                  onPressed: () => setState(() => _allMoves = !_allMoves),
                  child: Text(_allMoves
                      ? 'اعرض أقل'
                      : 'اعرض كل التحركات (${pastMoves.length})'),
                ),
            ],
          ],

          // ---------- مكانه الأسبوع ده والجاي ----------
          _head('مكانه الأسبوع ده والجاي'),
          _weekSection(e, getNearestSaturday(_today), 'الأسبوع ده'),
          _weekSection(
              e, addDays(getNearestSaturday(_today), 7), 'الأسبوع الجاي'),

          // ---------- القواعد ----------
          _head('القواعد المرتبط بيها (${myRules.length})',
              trailing: TextButton.icon(
                onPressed: () => _addToRule(e),
                icon: const Icon(Icons.add_rounded, size: 18),
                label: const Text('ضيفه لقاعدة'),
              )),
          if (myRules.isEmpty)
            Padding(
              padding: const EdgeInsets.symmetric(vertical: 14),
              child: Text('مش مرتبط بأي قاعدة',
                  textAlign: TextAlign.center,
                  style: TextStyle(color: kcT54)),
            )
          else
            for (final ref in myRules) _ruleRow(e, ref),

          // ---------- مسح ----------
          const SizedBox(height: 26),
          OutlinedButton.icon(
            style: OutlinedButton.styleFrom(foregroundColor: kcRed),
            onPressed: () async {
              final deleted = await confirmDeleteEmployeeDialog(
                context,
                e: e,
                employees: widget.employees,
                records: widget.records,
                onChanged: widget.onChanged,
              );
              if (deleted && mounted) Navigator.pop(context);
            },
            icon: const Icon(Icons.delete_outline_rounded),
            label: const Text('مسح الموظف من التيم'),
          ),
        ],
      ),
    );
  }

  Widget _balanceCard(Employee e) {
    final ua = usedLeaveInYear(e, widget.records, 'اعتيادي', _year);
    final uc = usedLeaveInYear(e, widget.records, 'عارضة', _year);
    final ba = annualBalanceFor(e, _year);
    final bc = casualBalanceFor(e, _year);
    int count(String t) => widget.records.where((r) {
          if (r.employeeId != e.id || r.type != t) return false;
          final d = DateTime.tryParse(r.date);
          return d != null && leaveYearOf(d) == _year;
        }).length;
    final manA = manualLeaveInYear(e.id, 'اعتيادي', _year);
    final manC = manualLeaveInYear(e.id, 'عارضة', _year);
    Widget bal(String label, int used, int total) {
      final left = total - used;
      return Expanded(
        child: Column(
          children: [
            Text(label, style: TextStyle(fontSize: 12.5, color: kcT60)),
            Text('$left',
                style: TextStyle(
                    fontSize: 22,
                    fontWeight: FontWeight.bold,
                    color: left <= 0 ? kcRed : kcPri)),
            Text('فاضل من $total (استخدم $used)',
                style: TextStyle(fontSize: 12.5, color: kcT60)),
          ],
        ),
      );
    }

    return Card(
      color: kcSurf,
      shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(16)),
      child: Padding(
        padding: const EdgeInsets.fromLTRB(14, 8, 14, 12),
        child: Column(
          children: [
            Row(
              children: [
                IconButton(
                  tooltip: 'السنة اللي قبلها',
                  visualDensity: VisualDensity.compact,
                  icon: const Icon(Icons.chevron_right_rounded),
                  onPressed: () => setState(() => _year--),
                ),
                Expanded(
                  child: Text('رصيد $_year',
                      textAlign: TextAlign.center,
                      style: const TextStyle(
                          fontSize: 15, fontWeight: FontWeight.bold)),
                ),
                IconButton(
                  tooltip: 'السنة اللي بعدها',
                  visualDensity: VisualDensity.compact,
                  icon: const Icon(Icons.chevron_left_rounded),
                  onPressed: () => setState(() => _year++),
                ),
              ],
            ),
            Row(children: [bal('اعتيادي', ua, ba), bal('عارضة', uc, bc)]),
            const SizedBox(height: 8),
            Text(
              'مرضي ${count('مرضي')} • غياب ${count('غياب')} • '
              'تأخير ${count('تأخير')} • جزاء إداري ${count('جزاء إداري')}'
              '${manA + manC > 0 ? '\nمنهم إجازات يدوية من تقفيل الشهر: اعتيادي $manA • عارضة $manC' : ''}',
              textAlign: TextAlign.center,
              style: TextStyle(fontSize: 12.5, color: kcT60, height: 1.5),
            ),
          ],
        ),
      ),
    );
  }

  List<Widget> _groupedRecords(Employee e, List<DailyRecord> recs) {
    // تجميع بالشهر، الأحدث الأول؛ أول ٣ شهور وبعدين «عرض الكل»
    final groups = <String, List<DailyRecord>>{};
    for (final r in recs) {
      final d = DateTime.tryParse(r.date);
      final key = d == null ? '؟' : '${d.year}-${d.month}';
      groups.putIfAbsent(key, () => []).add(r);
    }
    final keys = groups.keys.toList();
    final shown = _allLeaves ? keys : keys.take(3).toList();
    return [
      for (final k in shown) ...[
        Padding(
          padding: const EdgeInsets.fromLTRB(4, 10, 4, 6),
          child: Text(
            k == '؟'
                ? 'تاريخ مش معروف'
                : '${arabicMonths[int.parse(k.split('-')[1]) - 1]} ${k.split('-')[0]} (${groups[k]!.length})',
            style: TextStyle(
                fontSize: 13.5, fontWeight: FontWeight.bold, color: kcPri),
          ),
        ),
        for (final r in groups[k]!) _recordRow(e, r),
      ],
      if (keys.length > 3)
        TextButton(
          onPressed: () => setState(() => _allLeaves = !_allLeaves),
          child: Text(_allLeaves
              ? 'اعرض أقل'
              : 'اعرض كل الشهور (${recs.length} سجل)'),
        ),
    ];
  }

  Widget _moveRow(ProfileMove m) {
    final c = m.kind == 'cover'
        ? kcAmber
        : m.kind == 'task'
            ? kcOrange
            : m.kind == 'sup'
                ? kcInfo
                : m.kind == 'reserve'
                    ? kcT54
                    : kcOk;
    return Card(
      color: kcSurf,
      margin: const EdgeInsets.only(bottom: 6),
      shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(12)),
      child: ListTile(
        dense: true,
        leading: Icon(
          m.kind == 'cover'
              ? Icons.swap_horiz_rounded
              : m.kind == 'task'
                  ? Icons.assignment_rounded
                  : m.kind == 'sup'
                      ? Icons.route_rounded
                      : Icons.place_rounded,
          color: c,
          size: 20,
        ),
        title: Text(m.text,
            style: const TextStyle(fontSize: 13.5, fontWeight: FontWeight.bold)),
        subtitle: Text(
          '${weekdayName(m.date)} ${formatArabicDate(m.date)}'
          '${m.upcoming ? ' — ${profileDaysLeftLabel(daysBetween(_today, m.date))}' : ''}',
          style: TextStyle(fontSize: 12.5, color: kcT60),
        ),
      ),
    );
  }

  Widget _jokerCardSection(Employee e, CustomRule card) {
    final mains = [
      for (var i = 0; i < card.units.length; i++)
        card.dayOf(i) == 0
            ? card.units[i]
            : '${card.units[i]} (${arabicWeekdays[card.dayOf(i) - 1]})'
    ];
    Future<void> save() async {
      card.normalizeCard();
      await widget.onChanged();
      _refresh();
    }

    return Card(
      color: kcSurf,
      shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(16)),
      child: Padding(
        padding: const EdgeInsets.all(14),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Text(
              'وحداته الأساسية: ${mains.isEmpty ? '—' : mains.join('، ')}'
              '${card.units.length == 1 && card.unit.trim().isNotEmpty ? '\nوإذا صار فيها أساسيان: ${card.unit}' : ''}',
              style: const TextStyle(fontSize: 13.5, height: 1.5),
            ),
            const SizedBox(height: 10),
            Text('وحدات الاحتياطي (بالترتيب):',
                style: TextStyle(fontSize: 13, color: kcT70)),
            if (card.backups.isEmpty)
              Padding(
                padding: const EdgeInsets.symmetric(vertical: 6),
                child: Text('مفيش وحدات احتياطي',
                    style: TextStyle(fontSize: 12.5, color: kcT54)),
              ),
            for (var i = 0; i < card.backups.length; i++)
              Container(
                margin: const EdgeInsets.only(top: 6),
                padding: const EdgeInsetsDirectional.fromSTEB(10, 6, 2, 6),
                decoration: BoxDecoration(
                  color: kcBg,
                  borderRadius: BorderRadius.circular(10),
                ),
                child: Row(
                  children: [
                    Text('${i + 1}.',
                        style: TextStyle(
                            fontWeight: FontWeight.bold, color: kcT54)),
                    const SizedBox(width: 8),
                    Expanded(
                      child: Column(
                        crossAxisAlignment: CrossAxisAlignment.start,
                        children: [
                          Text(card.backups[i],
                              style: const TextStyle(
                                  fontSize: 13.5, fontWeight: FontWeight.bold)),
                          Text('يروحها: ${kWhenLabels[card.whenOf(i)]}',
                              style:
                                  TextStyle(fontSize: 12.5, color: kcT60)),
                        ],
                      ),
                    ),
                    IconButton(
                      visualDensity: VisualDensity.compact,
                      icon: const Icon(Icons.arrow_upward_rounded, size: 18),
                      onPressed: i == 0
                          ? null
                          : () async {
                              void swap(List<dynamic> l) {
                                if (i >= l.length) return;
                                final x = l.removeAt(i);
                                l.insert(i - 1, x);
                              }

                              swap(card.backups);
                              swap(card.backupWhen);
                              swap(card.backupRank);
                              await save();
                            },
                    ),
                    IconButton(
                      visualDensity: VisualDensity.compact,
                      icon:
                          const Icon(Icons.arrow_downward_rounded, size: 18),
                      onPressed: i == card.backups.length - 1
                          ? null
                          : () async {
                              void swap(List<dynamic> l) {
                                if (i + 1 >= l.length) return;
                                final x = l.removeAt(i + 1);
                                l.insert(i, x);
                              }

                              swap(card.backups);
                              swap(card.backupWhen);
                              swap(card.backupRank);
                              await save();
                            },
                    ),
                    IconButton(
                      tooltip: 'شيلها من الاحتياطي',
                      visualDensity: VisualDensity.compact,
                      icon: Icon(Icons.close_rounded, size: 18, color: kcRed),
                      onPressed: () async {
                        card.backups.removeAt(i);
                        if (i < card.backupWhen.length) {
                          card.backupWhen.removeAt(i);
                        }
                        if (i < card.backupRank.length) {
                          card.backupRank.removeAt(i);
                        }
                        await save();
                      },
                    ),
                  ],
                ),
              ),
            SwitchListTile(
              contentPadding: EdgeInsets.zero,
              dense: true,
              value: card.anyFallback,
              title: const Text('لو غاب ومفيش احتياطي فاضي: أي جوكر فاضي ياخد مكانه',
                  style: TextStyle(fontSize: 13)),
              onChanged: (v) async {
                card.anyFallback = v;
                await save();
              },
            ),
            SwitchListTile(
              contentPadding: EdgeInsets.zero,
              dense: true,
              value: card.coverMains,
              title: const Text('لو وحدة من وحداته ناقصها حد يروحها تغطية الأول',
                  style: TextStyle(fontSize: 13)),
              onChanged: (v) async {
                card.coverMains = v;
                await save();
              },
            ),
            OutlinedButton.icon(
              onPressed: () async {
                await widget.onOpenRules(kTypeJoker, 'jc|${card.id}');
                _refresh();
              },
              icon: const Icon(Icons.rule_rounded, size: 18),
              label: const Text('عدّل الكارت كله من القواعد'),
            ),
          ],
        ),
      ),
    );
  }

  Widget _weekSection(Employee e, DateTime sat, String title) {
    final rows = <Widget>[];
    for (var d = 0; d < 6; d++) {
      final date = addDays(sat, d);
      final iso = formatDateIso(date);
      final rec = widget.records
          .where((r) => r.employeeId == e.id && r.date == iso)
          .toList();
      String label;
      Color c;
      VoidCallback? onTap;
      if (rec.isNotEmpty && isLeaveType(rec.first.type)) {
        label = rec.first.type;
        c = _typeColor(rec.first.type);
        onTap = () => _recordDialog(e, editing: rec.first);
      } else if (rec.isNotEmpty && rec.first.type == 'تكليف') {
        label = 'تكليف: ${rec.first.unit}';
        c = kcOrange;
        onTap = () => _recordDialog(e, editing: rec.first);
      } else if (e.role == 'مشرف') {
        final wk = formatDateIso(sat);
        final list = widget.weeklySupervisors[wk];
        final unit = (list != null && list.length == 6) ? list[d].unit : '';
        label = unit.isEmpty ? '—' : unit;
        c = kcInfo;
        onTap = () async {
          await showSupervisorDayDialog(
            context,
            date: date,
            currentUnit: unit,
            onSave: (u) async {
              final cur = widget.weeklySupervisors[wk];
              final updated = (cur != null && cur.length == 6)
                  ? List<SupervisorMove>.from(cur)
                  : List.generate(
                      6,
                      (i) => SupervisorMove(
                            date: formatDateIso(addDays(sat, i)),
                            supervisorName: widget.supervisorName,
                            unit: '',
                            gov: teamGov(widget.employees),
                          ));
              updated[d] = SupervisorMove(
                date: iso,
                supervisorName: widget.supervisorName,
                unit: u,
                gov: teamGov(widget.employees),
              );
              await widget.onUpdateSupervisors(wk, updated);
            },
          );
          _refresh();
        };
      } else if (widget.jokerNames.any((n) => sameShort(n, e.name))) {
        final jm = jokerSheetDayMapFor(
          date: date,
          employees: widget.employees,
          records: widget.records,
          jokerNames: widget.jokerNames,
          weeklyJokers: widget.weeklyJokers,
          rotationSwapped: widget.rotationSwapped,
        );
        var val = '';
        var key = shortName(e.name);
        for (final entry in jm.entries) {
          if (sameShort(entry.key, e.name)) {
            val = entry.value;
            key = entry.key;
            break;
          }
        }
        label = val.isEmpty ? '—' : val;
        c = val == 'إجازة'
            ? kcRed
            : val.contains('(تغطية)')
                ? kcAmber
                : kcOk;
        onTap = () async {
          await showJokerCellDialog(
            context,
            date: date,
            jokerName: key,
            currentVal: val,
            onSave: (v) async {
              final wk = formatDateIso(sat);
              final data = widget.weeklyJokers[wk] ??
                  {
                    for (var i = 0; i < 6; i++)
                      '$i': buildSmartDayJokerMap(
                        dt: addDays(sat, i),
                        jokerNames: widget.jokerNames,
                        employees: widget.employees,
                        records: widget.records,
                        rotationSwapped: widget.rotationSwapped,
                      )
                  };
              applyJokerCellValue(
                data: data,
                dayIndex: d,
                jokerName: key,
                val: v,
                jokerNames: widget.jokerNames,
                onNotify: widget.onNotify,
              );
              await widget.onUpdateJokers(wk, data);
            },
          );
          _refresh();
        };
      } else {
        label = e.unit.isEmpty ? '—' : e.unit;
        c = kcPri;
        onTap = () => _recordDialog(e, presetType: 'اعتيادي', date: date);
      }
      final isToday = iso == formatDateIso(_today);
      rows.add(ListTile(
        dense: true,
        contentPadding: const EdgeInsets.symmetric(horizontal: 12),
        title: Text(
          '${weekdayName(date)} ${date.day}/${date.month}${isToday ? ' (النهارده)' : ''}',
          style: TextStyle(
              fontSize: 13.5,
              fontWeight: isToday ? FontWeight.bold : FontWeight.normal),
        ),
        trailing: _chip(label, c),
        onTap: onTap,
      ));
    }
    return Card(
      color: kcSurf,
      margin: const EdgeInsets.only(bottom: 10),
      shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(16)),
      child: Padding(
        padding: const EdgeInsets.symmetric(vertical: 8),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Padding(
              padding: const EdgeInsets.fromLTRB(16, 4, 16, 4),
              child: Text(
                  '$title (${formatArabicDate(sat)} ← ${formatArabicDate(addDays(sat, 5))})',
                  style: const TextStyle(
                      fontSize: 14, fontWeight: FontWeight.bold)),
            ),
            ...rows,
            Padding(
              padding: const EdgeInsets.fromLTRB(16, 2, 16, 6),
              child: Text('اضغط على أي يوم عشان تعدّله',
                  style: TextStyle(fontSize: 12.5, color: kcT54)),
            ),
          ],
        ),
      ),
    );
  }

  Widget _ruleRow(Employee e, ProfileRuleRef ref) {
    final c = ruleTargetColor(ref.group);
    final removable = ref.custom != null &&
        (ref.custom!.others.any((n) => sameShort(n, e.name)) ||
            ref.custom!.members.any((n) => sameShort(n, e.name)));
    return Card(
      color: kcSurf,
      margin: const EdgeInsets.only(bottom: 6),
      shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(12)),
      child: ListTile(
        leading: _chip(ref.group, c),
        title: Text(ref.title,
            style: const TextStyle(fontSize: 13.5, fontWeight: FontWeight.bold)),
        subtitle: Text(
          '${ref.summary}${ref.enabled ? '' : '\n(القاعدة مقفولة دلوقتي)'}',
          style: TextStyle(fontSize: 12.5, color: kcT60, height: 1.4),
        ),
        trailing: Row(
          mainAxisSize: MainAxisSize.min,
          children: [
            if (removable)
              IconButton(
                tooltip: 'شيله من القاعدة دي',
                visualDensity: VisualDensity.compact,
                icon: Icon(Icons.person_remove_rounded, size: 19, color: kcRed),
                onPressed: () async {
                  final ok = await showDialog<bool>(
                    context: context,
                    builder: (ctx) => AlertDialog(
                      backgroundColor: kcSurf,
                      title: const Text('شيله من القاعدة؟'),
                      content: Text(
                          '${appName(e.name)} هيتشال من «${ref.title}» وباقي القاعدة زي ما هي.'),
                      actions: [
                        TextButton(
                            onPressed: () => Navigator.pop(ctx, false),
                            child: const Text('إلغاء')),
                        FilledButton(
                            onPressed: () => Navigator.pop(ctx, true),
                            child: const Text('شيله')),
                      ],
                    ),
                  );
                  if (ok != true) return;
                  ref.custom!.others
                      .removeWhere((n) => sameShort(n, e.name));
                  ref.custom!.members
                      .removeWhere((n) => sameShort(n, e.name));
                  await widget.onChanged();
                  _refresh();
                },
              ),
            Icon(Icons.chevron_left_rounded, color: kcT38),
          ],
        ),
        onTap: () async {
          await widget.onOpenRules(ref.group, ref.cardKey);
          _refresh();
        },
      ),
    );
  }

  /// إضافة الموظف لقاعدة موجودة تقبل أكتر من شخص (مجموعة/بين أشخاص/أشخاص إضافيين).
  Future<void> _addToRule(Employee e) async {
    const addable = {
      kRuleGroup,
      kRuleNotTogether,
      kRuleApart,
      kRuleCover,
      kRuleForbid,
      kRuleFixedDay,
      kRuleDayOff,
      kRulePinUnit,
      kRuleMaxCover,
    };
    final options = currentRules.custom
        .where((c) =>
            addable.contains(c.type) &&
            !c.allNames.any((n) => sameShort(n, e.name)))
        .toList();
    final pick = await showModalBottomSheet<CustomRule>(
      context: context,
      backgroundColor: kcSurf,
      shape: const RoundedRectangleBorder(
        borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
      ),
      builder: (ctx) => SafeArea(
        child: Column(
          mainAxisSize: MainAxisSize.min,
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Padding(
              padding: const EdgeInsets.fromLTRB(20, 16, 20, 4),
              child: Text('ضيف ${appName(e.name)} لقاعدة',
                  style: const TextStyle(
                      fontSize: 17, fontWeight: FontWeight.bold)),
            ),
            if (options.isEmpty)
              Padding(
                padding: const EdgeInsets.all(20),
                child: Text(
                    'مفيش قاعدة موجودة ينفع يتضاف ليها. اعمل قاعدة جديدة من «قواعد التوزيع» ← «إنشاء جديد».',
                    style: TextStyle(color: kcT60)),
              )
            else
              Flexible(
                child: ListView(
                  shrinkWrap: true,
                  children: [
                    for (final c in options)
                      ListTile(
                        leading: _chip(customRuleTarget(c.type),
                            ruleTargetColor(customRuleTarget(c.type))),
                        title: Text(
                            (kCustomRuleTypeLabels[c.type] ?? c.type)
                                .split(':')
                                .first,
                            style: const TextStyle(fontSize: 13.5)),
                        subtitle: Text(c.describe,
                            style: TextStyle(fontSize: 12.5, color: kcT60)),
                        onTap: () => Navigator.pop(ctx, c),
                      ),
                  ],
                ),
              ),
            const SizedBox(height: 8),
          ],
        ),
      ),
    );
    if (pick == null) return;
    if (pick.type == kRuleGroup) {
      pick.members.add(shortName(e.name));
    } else {
      pick.others.add(shortName(e.name));
    }
    await widget.onChanged();
    widget.onNotify('اتضاف ${appName(e.name)} للقاعدة');
    _refresh();
  }
}


// ==================== كشف الموظف (السنة كلها) ====================

/// نص كشف الموظف لسنة: كل الإجازات والغياب والجزاءات + الرصيد.
String employeeStatementText(
    Employee e, List<DailyRecord> records, int year) {
  final recs = records.where((r) {
    if (r.employeeId != e.id && !samePerson(r.employeeName, e.name)) {
      return false;
    }
    final d = DateTime.tryParse(r.date);
    return d != null && leaveYearOf(d) == year;
  }).toList()
    ..sort((a, b) => a.date.compareTo(b.date));
  final sb = StringBuffer();
  sb.writeln('📄 *كشف ${e.name} — سنة $year*');
  sb.writeln('${e.unit} • ${e.role}');
  final ua = usedLeaveInYear(e, records, 'اعتيادي', year);
  final uc = usedLeaveInYear(e, records, 'عارضة', year);
  final ba = annualBalanceFor(e, year);
  final bc = casualBalanceFor(e, year);
  sb.writeln('━━━━━━━━━━━━━━━━');
  sb.writeln('اعتيادي: استخدم $ua من $ba (فاضل ${ba - ua})');
  sb.writeln('عارضة: استخدم $uc من $bc (فاضل ${bc - uc})');
  for (final t in ['مرضي', 'غياب', 'تأخير', 'جزاء إداري', 'تكليف']) {
    final n = recs.where((r) => r.type == t).length;
    if (n > 0) sb.writeln('$t: $n');
  }
  sb.writeln('━━━━━━━━━━━━━━━━');
  if (recs.isEmpty) {
    sb.writeln('مفيش أي سجلات السنة دي ✅');
  } else {
    for (final r in recs) {
      final d = DateTime.tryParse(r.date)!;
      final extra = [
        if (r.penaltyReason.trim().isNotEmpty) r.penaltyReason.trim(),
        if (r.notes.trim().isNotEmpty) r.notes.trim(),
        if (r.coveredBy.trim().isNotEmpty) 'غطّاه ${appName(r.coveredBy)}',
      ].join(' — ');
      sb.writeln(
          '▫️ ${weekdayName(d)} ${formatArabicDate(d)}: *${r.type}*${extra.isEmpty ? '' : ' ($extra)'}');
    }
  }
  sb.writeln('━━━━━━━━━━━━━━━━');
  sb.writeln('⚡ *A2R Team*');
  return sb.toString();
}

Future<void> showEmployeeStatement(
    BuildContext context, Employee e, List<DailyRecord> records) async {
  var year = leaveYearOf(DateTime.now());
  await showModalBottomSheet(
    context: context,
    isScrollControlled: true,
    backgroundColor: kcSurf,
    shape: const RoundedRectangleBorder(
      borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
    ),
    builder: (ctx) => StatefulBuilder(builder: (ctx, setSt) {
      final text = employeeStatementText(e, records, year);
      return SafeArea(
        child: ConstrainedBox(
          constraints:
              BoxConstraints(maxHeight: MediaQuery.of(ctx).size.height * 0.8),
          child: Padding(
            padding: const EdgeInsets.fromLTRB(16, 12, 16, 12),
            child: Column(
              crossAxisAlignment: CrossAxisAlignment.stretch,
              mainAxisSize: MainAxisSize.min,
              children: [
                Row(
                  children: [
                    IconButton(
                        onPressed: () => setSt(() => year--),
                        icon: const Icon(Icons.chevron_right_rounded)),
                    Expanded(
                      child: Text('كشف السنة $year',
                          textAlign: TextAlign.center,
                          style: const TextStyle(
                              fontSize: 16, fontWeight: FontWeight.bold)),
                    ),
                    IconButton(
                        onPressed: () => setSt(() => year++),
                        icon: const Icon(Icons.chevron_left_rounded)),
                  ],
                ),
                Flexible(
                  child: SingleChildScrollView(
                    child: SelectableText(text.replaceAll('*', ''),
                        style: const TextStyle(fontSize: 13, height: 1.5)),
                  ),
                ),
                const SizedBox(height: 10),
                FilledButton.icon(
                  onPressed: () => shareTextToWhatsApp(text),
                  icon: const Icon(Icons.share_rounded),
                  label: const Text('ابعت الكشف (واتساب)'),
                ),
              ],
            ),
          ),
        ),
      );
    }),
  );
}

// ==================== رصيد السنة + تقرير آخر السنة ====================

/// تقرير أرصدة السنة (ملف داخلي — مش شيت شركة).
List<int>? buildYearBalanceReportBytes(
    List<Employee> employees, List<DailyRecord> records, int year,
    {bool tidy = true}) {
  final ex = xls.Excel.createExcel();
  final sheetName = 'رصيد $year';
  ex.rename('Sheet1', sheetName);
  final s = ex[sheetName];
  s.isRTL = true;
  final head = xls.CellStyle(
    bold: true,
    fontFamily: 'Arial',
    horizontalAlign: xls.HorizontalAlign.Center,
    backgroundColorHex: xls.ExcelColor.fromHexString('#1E3A8A'),
    fontColorHex: xls.ExcelColor.fromHexString('#FFFFFF'),
  );
  final headers = [
    '#',
    'الاسم',
    'الوحدة',
    'الوظيفة',
    'رصيد اعتيادي',
    'استخدم اعتيادي',
    'فاضل اعتيادي',
    'رصيد عارضة',
    'استخدم عارضة',
    'فاضل عارضة',
    'مرضي',
    'غياب',
    'جزاء إداري',
  ];
  for (var c = 0; c < headers.length; c++) {
    final cell =
        s.cell(xls.CellIndex.indexByColumnRow(columnIndex: c, rowIndex: 0));
    cell.value = xls.TextCellValue(headers[c]);
    cell.cellStyle = head;
  }
  int count(Employee e, String t) => records.where((r) {
        if (r.employeeId != e.id || r.type != t) return false;
        final d = DateTime.tryParse(r.date);
        return d != null && leaveYearOf(d) == year;
      }).length;
  var row = 1;
  for (final e in employees) {
    final ba = annualBalanceFor(e, year);
    final bc = casualBalanceFor(e, year);
    final ua = usedLeaveInYear(e, records, 'اعتيادي', year);
    final uc = usedLeaveInYear(e, records, 'عارضة', year);
    final vals = <xls.CellValue>[
      xls.IntCellValue(row),
      xls.TextCellValue(e.name),
      xls.TextCellValue(e.unit),
      xls.TextCellValue(e.role),
      xls.IntCellValue(ba),
      xls.IntCellValue(ua),
      xls.IntCellValue(ba - ua),
      xls.IntCellValue(bc),
      xls.IntCellValue(uc),
      xls.IntCellValue(bc - uc),
      xls.IntCellValue(count(e, 'مرضي')),
      xls.IntCellValue(count(e, 'غياب')),
      xls.IntCellValue(count(e, 'جزاء إداري')),
    ];
    for (var c = 0; c < vals.length; c++) {
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: c, rowIndex: row))
          .value = vals[c];
    }
    row++;
  }
  s.setColumnWidth(1, 28);
  s.setColumnWidth(2, 22);
  final raw = ex.encode();
  return raw == null ? null : (tidy ? tidyExcelPackageXlsx(raw) : raw);
}

class YearBalancesScreen extends StatefulWidget {
  final List<Employee> employees;
  final List<DailyRecord> records;
  final Future<void> Function() onChanged;

  const YearBalancesScreen({
    super.key,
    required this.employees,
    required this.records,
    required this.onChanged,
  });

  @override
  State<YearBalancesScreen> createState() => _YearBalancesScreenState();
}

class _YearBalancesScreenState extends State<YearBalancesScreen> {
  int year = leaveYearOf(DateTime.now());
  late final TextEditingController aCtl;
  late final TextEditingController cCtl;

  @override
  void initState() {
    super.initState();
    aCtl = TextEditingController();
    cCtl = TextEditingController();
    _loadDefaults();
  }

  @override
  void dispose() {
    aCtl.dispose();
    cCtl.dispose();
    super.dispose();
  }

  List<Employee> get _people =>
      widget.employees.where((e) => e.role != 'مشرف').toList();

  /// الرصيد الافتراضي المعروض: إعداد السنة لو موجود، وإلا الأكتر تكراراً في التيم.
  void _loadDefaults() {
    final d = currentRules.yearBalances['$year'];
    int common(String type) {
      final freq = <int, int>{};
      for (final e in _people) {
        final v = type == 'عارضة'
            ? casualBalanceFor(e, year)
            : annualBalanceFor(e, year);
        freq[v] = (freq[v] ?? 0) + 1;
      }
      if (freq.isEmpty) return type == 'عارضة' ? 6 : 15;
      return (freq.entries.toList()..sort((a, b) => b.value.compareTo(a.value)))
          .first
          .key;
    }

    aCtl.text = '${d?['annual'] ?? common('اعتيادي')}';
    cCtl.text = '${d?['casual'] ?? common('عارضة')}';
  }

  Future<void> _applyAll() async {
    final a = int.tryParse(aCtl.text.trim());
    final c = int.tryParse(cCtl.text.trim());
    if (a == null || c == null || a < 0 || c < 0) {
      _msg('اكتب أرقام صح', err: true);
      return;
    }
    final seniors = _people
        .where((e) => e.yearBalances.containsKey('$year'))
        .length;
    var keepSeniors = true;
    if (seniors > 0) {
      final ans = await showDialog<String>(
        context: context,
        builder: (ctx) => AlertDialog(
          backgroundColor: kcSurf,
          title: const Text('في أرصدة خاصة'),
          content: Text(
              '$seniors موظف ليهم رصيد خاص في $year (للأقدم مثلاً). نسيبهم زي ما هم؟'),
          actions: [
            TextButton(
                onPressed: () => Navigator.pop(ctx, 'all'),
                child: const Text('لأ، طبّق على الكل')),
            FilledButton(
                onPressed: () => Navigator.pop(ctx, 'keep'),
                child: const Text('سيبهم')),
          ],
        ),
      );
      if (ans == null) return;
      keepSeniors = ans == 'keep';
    }
    currentRules.yearBalances['$year'] = {'annual': a, 'casual': c};
    if (!keepSeniors) {
      for (final e in widget.employees) {
        e.yearBalances.remove('$year');
      }
    }
    await widget.onChanged();
    if (mounted) setState(() {});
    _msg('اتطبّق رصيد $year: اعتيادي $a • عارضة $c');
  }

  Future<void> _editOne(Employee e) async {
    final a = TextEditingController(text: '${annualBalanceFor(e, year)}');
    final c = TextEditingController(text: '${casualBalanceFor(e, year)}');
    final res = await showDialog<String>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: Text('رصيد ${appName(e.name)} في $year',
            style: const TextStyle(fontSize: 16)),
        content: Column(
          mainAxisSize: MainAxisSize.min,
          children: [
            TextField(
                controller: a,
                keyboardType: TextInputType.number,
                decoration: const InputDecoration(labelText: 'اعتيادي')),
            TextField(
                controller: c,
                keyboardType: TextInputType.number,
                decoration: const InputDecoration(labelText: 'عارضة')),
          ],
        ),
        actions: [
          if (e.yearBalances.containsKey('$year'))
            TextButton(
                onPressed: () => Navigator.pop(ctx, 'reset'),
                child: const Text('رجّعه لرصيد الكل')),
          TextButton(
              onPressed: () => Navigator.pop(ctx, 'cancel'),
              child: const Text('إلغاء')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, 'ok'),
              child: const Text('حفظ')),
        ],
      ),
    );
    if (res == 'reset') {
      e.yearBalances.remove('$year');
    } else if (res == 'ok') {
      final av = int.tryParse(a.text.trim());
      final cv = int.tryParse(c.text.trim());
      if (av == null || cv == null || av < 0 || cv < 0) {
        _msg('اكتب أرقام صح', err: true);
        return;
      }
      setEmployeeYearBalance(e, year, av, cv);
    } else {
      return;
    }
    await widget.onChanged();
    if (mounted) setState(() {});
  }

  Future<void> _exportReport() async {
    final bytes =
        buildYearBalanceReportBytes(_people, widget.records, year);
    if (bytes == null) {
      _msg('معرفتش أعمل الملف', err: true);
      return;
    }
    final dir = await getA2RDirectory();
    final name = 'A2R_Team_Balances_$year.xlsx';
    final f = File('${dir.path}/$name');
    await f.writeAsBytes(bytes);
    if (mounted) await showExportedFileSheet(context, f.path, name);
  }

  void _msg(String m, {bool err = false}) {
    if (!mounted) return;
    ScaffoldMessenger.of(context).showSnackBar(SnackBar(
      content: Text(m, style: const TextStyle(color: Colors.white)),
      backgroundColor: err ? const Color(0xFFDC2626) : const Color(0xFF16A34A),
      behavior: SnackBarBehavior.floating,
      duration: const Duration(seconds: 4),
      persist: false,
    ));
  }

  @override
  Widget build(BuildContext context) {
    final now = leaveYearOf(DateTime.now());
    final years = <int>{now - 1, now, now + 1, year}.toList()..sort();
    final people = _people;
    return Scaffold(
      appBar: AppBar(
        title: const Text('رصيد السنة'),
        actions: [
          IconButton(
            tooltip: 'تقرير Excel للأرصدة',
            icon: Icon(Icons.table_view_rounded,
                color: kcPri),
            onPressed: _exportReport,
          ),
        ],
      ),
      body: ListView(
        padding: const EdgeInsets.fromLTRB(16, 12, 16, 40),
        children: [
          Wrap(
            spacing: 8,
            children: years
                .map((y) => ChoiceChip(
                      label: Text('$y'),
                      selected: y == year,
                      selectedColor: kcPri,
                      onSelected: (_) => setState(() {
                        year = y;
                        _loadDefaults();
                      }),
                    ))
                .toList(),
          ),
          const SizedBox(height: 8),
          Text(
            'الرصيد بيبدأ من جديد كل ٢١ ديسمبر (سنة ٢٠٢٧ مثلًا من ٢١/١٢/٢٠٢٦ لحد ٢٠/١٢/٢٠٢٧). اللي استخدمه الموظف بيتحسب من إجازات سنة الرصيد دي بس.',
            style: TextStyle(fontSize: 12.5, color: kcT60),
          ),
          const SizedBox(height: 12),
          Card(
            color: kcSurf,
            child: Padding(
              padding: const EdgeInsets.all(12),
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  Text('رصيد الكل في $year',
                      style: const TextStyle(fontWeight: FontWeight.bold)),
                  const SizedBox(height: 8),
                  Row(
                    children: [
                      Expanded(
                        child: TextField(
                          controller: aCtl,
                          keyboardType: TextInputType.number,
                          decoration: const InputDecoration(
                              labelText: 'اعتيادي', isDense: true),
                        ),
                      ),
                      const SizedBox(width: 12),
                      Expanded(
                        child: TextField(
                          controller: cCtl,
                          keyboardType: TextInputType.number,
                          decoration: const InputDecoration(
                              labelText: 'عارضة', isDense: true),
                        ),
                      ),
                    ],
                  ),
                  const SizedBox(height: 10),
                  FilledButton.icon(
                    onPressed: _applyAll,
                    icon: const Icon(Icons.done_all_rounded),
                    label: const Text('طبّق على الكل'),
                  ),
                ],
              ),
            ),
          ),
          const SizedBox(height: 8),
          Text('الموظفين (${people.length}) — اضغط على أي حد تديله رصيد خاص (للأقدم)',
              style: TextStyle(fontSize: 12.5, color: kcT60)),
          const SizedBox(height: 6),
          if (people.isEmpty)
            const Padding(
              padding: EdgeInsets.all(20),
              child: Text('مفيش موظفين لسه', textAlign: TextAlign.center),
            ),
          ...people.map((e) {
            final ba = annualBalanceFor(e, year);
            final bc = casualBalanceFor(e, year);
            final ua = usedLeaveInYear(e, widget.records, 'اعتيادي', year);
            final uc = usedLeaveInYear(e, widget.records, 'عارضة', year);
            final own = e.yearBalances.containsKey('$year');
            final low = lowBalance(e, widget.records, year);
            return Card(
              color: kcSurf,
              margin: const EdgeInsets.only(bottom: 6),
              child: ListTile(
                dense: true,
                onTap: () => _editOne(e),
                title: Row(
                  children: [
                    Expanded(
                        child: Text(e.name,
                            style:
                                const TextStyle(fontWeight: FontWeight.bold))),
                    if (own)
                      const Padding(
                        padding: EdgeInsetsDirectional.only(start: 6),
                        child: Chip(
                          label: Text('خاص', style: TextStyle(fontSize: 12.5)),
                          visualDensity: VisualDensity.compact,
                          padding: EdgeInsets.zero,
                        ),
                      ),
                  ],
                ),
                subtitle: Text(
                  'اعتيادي: فاضل ${ba - ua} من $ba • عارضة: فاضل ${bc - uc} من $bc',
                  style: TextStyle(
                      fontSize: 12.5, color: low ? kcRed : null),
                ),
                trailing: low
                    ? Icon(Icons.warning_amber_rounded,
                        color: kcRed, size: 20)
                    : null,
              ),
            );
          }),
        ],
      ),
    );
  }
}

// ==================== 5. RULES SCREEN (قواعد التوزيع) ====================

class RulesScreen extends StatefulWidget {
  final String? focusGroup; // v21: افتح على مجموعة معينة (من الملف الشخصي)
  final String? focusCardKey; // v21: وروح للكارت ده وعلّم عليه
  final TeamRules rules;
  final List<String> peopleNames;
  final List<String> jokerNames;
  final List<Employee> employees;
  final Future<void> Function(TeamRules) onSave;

  const RulesScreen({
    super.key,
    this.focusGroup,
    this.focusCardKey,
    required this.rules,
    required this.peopleNames,
    required this.jokerNames,
    this.employees = const <Employee>[],
    required this.onSave,
  });

  @override
  State<RulesScreen> createState() => _RulesScreenState();
}

const Map<int, String> kWeekdayAr = {
  DateTime.saturday: 'السبت',
  DateTime.sunday: 'الأحد',
  DateTime.monday: 'الإثنين',
  DateTime.tuesday: 'الثلاثاء',
  DateTime.wednesday: 'الأربعاء',
  DateTime.thursday: 'الخميس',
  DateTime.friday: 'الجمعة',
};

Color ruleTargetColor(String t) => t == kTypeJoker
    ? kcAmber2
    : t == kTypeSup
        ? kcViolet
        : kcInfo;

/// v9: قايمة بتتعدل في مكانها في كل القواعد: كل صف = اختيار تقدر تغيّره (وحدة/اسم)،
/// ↑↓ للترتيب، ✕ للمسح، وتحت اختيار «＋ ضيف…» بيزوّد صف جديد.
const String _kNewUnitSentinel = '\u0000newunit';
/// v19: عنوان مجموعة جوه قايمة الأسماء (مش اختيار).
const String kHeadItem = '\u0000head:';
Widget editableList({
  required String label,
  required List<String> list,
  required List<String> options,
  required void Function(VoidCallback) set,
  int? max,
  bool units = false,
  bool reorder = true,
  Future<String?> Function()? askNewUnit,
}) {
  bool same(String a, String b) => units ? normalizeAr(a) == normalizeAr(b) : sameShort(a, b);
  final remaining = options.where((o) => !list.any((x) => same(x, o))).toList();
  InputDecoration deco({String? hint}) => InputDecoration(
      isDense: true,
      hintText: hint,
      border: const OutlineInputBorder(),
      contentPadding: const EdgeInsets.symmetric(horizontal: 8, vertical: 8));
  Future<void> pick(String? v, void Function(String) apply) async {
    if (v == null) return;
    if (v == _kNewUnitSentinel) {
      final t = askNewUnit == null ? null : await askNewUnit();
      if (t == null || t.isEmpty) {
        set(() {});
        return;
      }
      if (list.any((x) => same(x, t))) {
        set(() {});
        return;
      }
      set(() => apply(t));
      return;
    }
    set(() => apply(units ? v : shortName(v)));
  }

  final newItem = askNewUnit == null
      ? const <DropdownMenuItem<String>>[]
      : [
          DropdownMenuItem(
              value: _kNewUnitSentinel,
              child: Text('＋ وحدة جديدة…',
                  style: TextStyle(fontSize: 13, color: kcInfo))),
        ];
  return Column(
    crossAxisAlignment: CrossAxisAlignment.stretch,
    children: [
      Text(label, style: TextStyle(fontSize: 12.5, color: kcT70)),
      const SizedBox(height: 4),
      if (list.isEmpty)
        Padding(
          padding: EdgeInsets.symmetric(vertical: 4),
          child: Text('— فارغة —', style: TextStyle(fontSize: 12.5, color: kcT38)),
        ),
      ...List.generate(list.length, (i) {
        // اختيارات الصف: قيمته + اللي لسه مش في القايمة
        final rowOpts = <String>[
          list[i],
          ...options.where((o) => !list.any((x) => same(x, o))),
        ];
        return Container(
          margin: const EdgeInsets.only(bottom: 6),
          padding: const EdgeInsetsDirectional.fromSTEB(8, 6, 2, 6),
          decoration: BoxDecoration(
            color: kcBg,
            borderRadius: BorderRadius.circular(10),
          ),
          child: Row(
            children: [
              Text('${i + 1}.',
                  style: TextStyle(fontWeight: FontWeight.bold, color: kcT54)),
              const SizedBox(width: 8),
              Expanded(
                child: DropdownButtonFormField<String>(
                  key: ValueKey('el|$label|$i|${list[i]}|${rowOpts.length}'),
                  initialValue: list[i],
                  isExpanded: true,
                  decoration: deco(),
                  items: [
                    ...rowOpts.map((o) => DropdownMenuItem(
                        value: o, child: Text(o, style: const TextStyle(fontSize: 13)))),
                    ...newItem,
                  ],
                  onChanged: (v) => pick(v, (t) => list[i] = t),
                ),
              ),
              if (reorder) ...[
                IconButton(
                  visualDensity: VisualDensity.standard,
                  icon: const Icon(Icons.arrow_upward_rounded, size: 18),
                  onPressed: i == 0
                      ? null
                      : () => set(() {
                            final x = list.removeAt(i);
                            list.insert(i - 1, x);
                          }),
                ),
                IconButton(
                  visualDensity: VisualDensity.standard,
                  icon: const Icon(Icons.arrow_downward_rounded, size: 18),
                  onPressed: i == list.length - 1
                      ? null
                      : () => set(() {
                            final x = list.removeAt(i);
                            list.insert(i + 1, x);
                          }),
                ),
              ],
              IconButton(
                tooltip: 'شيل',
                visualDensity: VisualDensity.standard,
                icon: Icon(Icons.close_rounded, size: 18, color: kcRed),
                onPressed: () => set(() => list.removeAt(i)),
              ),
            ],
          ),
        );
      }),
      if ((remaining.isNotEmpty || askNewUnit != null) && (max == null || list.length < max))
        DropdownButtonFormField<String>(
          key: ValueKey('eladd|$label|${list.length}|${remaining.length}'),
          initialValue: null,
          isExpanded: true,
          decoration: deco(),
          hint: Row(children: [
            Icon(Icons.add_rounded, size: 18, color: kcInfo),
            SizedBox(width: 4),
            Text('ضيف…', style: TextStyle(fontSize: 13, color: kcInfo)),
          ]),
          items: [
            ...remaining.map((o) =>
                DropdownMenuItem(value: o, child: Text(o, style: const TextStyle(fontSize: 13)))),
            ...newItem,
          ],
          onChanged: (v) => pick(v, list.add),
        ),
      const SizedBox(height: 10),
    ],
  );
}

class _RulesScreenState extends State<RulesScreen> {
  late TeamRules r;
  bool dirty = false;
  // v20: تابات جوكر / مشرف / عام
  String _groupTab = kTypeJoker;

  final GlobalKey _focusKey = GlobalKey();

  @override
  void initState() {
    super.initState();
    r = widget.rules.copy();
    if (widget.focusGroup != null) _groupTab = widget.focusGroup!;
    if (widget.focusCardKey != null) {
      WidgetsBinding.instance.addPostFrameCallback((_) {
        final ctx = _focusKey.currentContext;
        if (ctx != null) {
          Scrollable.ensureVisible(ctx,
              duration: const Duration(milliseconds: 350), alignment: 0.1);
        }
      });
    }
  }

  /// v21: الكارت المطلوب من الملف الشخصي بياخد مفتاح للوصول ليه + إطار مميز.
  Widget _keyed(String key, Widget child) {
    if (key != widget.focusCardKey) return KeyedSubtree(key: ValueKey(key), child: child);
    return KeyedSubtree(
      key: _focusKey,
      child: Container(
        decoration: BoxDecoration(
          border: Border.all(color: kcAmber, width: 2),
          borderRadius: BorderRadius.circular(18),
        ),
        child: child,
      ),
    );
  }

  void _set(VoidCallback f) => setState(() {
        f();
        dirty = true;
      });

  /// v19: الجواكر لكل قوايم القواعد — دورهم «جوكر» + المتعلّمين في جدول الجواكر،
  /// وبعدهم الجواكر المؤقتين (من غير تكرار). مبتعتمدش على علامة «في جدول الجواكر» بس.
  List<String> get _regularJokerOpts {
    final temp = tempJokerNames(widget.employees);
    final out = <String>[];
    void add(String n) {
      final s = shortName(n);
      if (s.isEmpty || temp.any((t) => samePerson(t, s))) return;
      if (!out.any((x) => sameShort(x, s))) out.add(s);
    }
    for (final e in widget.employees) {
      if (e.role == 'جوكر') add(e.name);
    }
    for (final n in widget.jokerNames) {
      add(n);
    }
    return out;
  }

  List<String> get _tempJokerOpts {
    final out = <String>[];
    for (final n in tempJokerNames(widget.employees)) {
      if (!out.any((x) => sameShort(x, n))) out.add(n);
    }
    return out;
  }

  List<String> get _jokerOpts => [..._regularJokerOpts, ..._tempJokerOpts];

  /// v19: اختيارات الأسماء بعناوين (الجواكر / جواكر مؤقتين / باقي التيم) عشان يبانوا.
  List<DropdownMenuItem<String>> _personItems(List<String> opts) {
    final reg = _regularJokerOpts, temp = _tempJokerOpts;
    int grp(String n) => reg.any((x) => sameShort(x, n))
        ? 0
        : temp.any((x) => sameShort(x, n))
            ? 1
            : 2;
    final groups = opts.map(grp).toSet();
    final showHeads = groups.length > 1;
    const heads = ['الجواكر', 'جواكر مؤقتين', 'باقي التيم'];
    final out = <DropdownMenuItem<String>>[];
    var last = -1;
    for (final n in opts) {
      final g = grp(n);
      if (showHeads && g != last && g > last) {
        out.add(DropdownMenuItem<String>(
            value: '$kHeadItem${heads[g]}',
            enabled: false,
            child: Text('— ${heads[g]} —',
                style: TextStyle(fontSize: 12.5, color: kcAmber2, fontWeight: FontWeight.bold))));
        last = g;
      }
      out.add(DropdownMenuItem(value: n, child: Text(n)));
    }
    return out;
  }

  List<String> _namesWith(String current) {
    final out = <String>[];
    for (final n in [..._jokerOpts, ...widget.jokerNames, ...widget.peopleNames]) {
      if (!out.any((x) => sameShort(x, n))) out.add(n);
    }
    if (current.isNotEmpty && !out.any((x) => sameShort(x, current))) {
      out.insert(0, current);
    }
    return out;
  }

  /// جواكر شيت الشركة: «جوكر» بس — «جوكر مؤقت» مش بيظهر.
  List<String> get _companyOpts {
    final temp = tempJokerNames(widget.employees);
    return widget.jokerNames
        .where((n) => !temp.any((t) => samePerson(t, n)))
        .toList();
  }

  /// كل الوحدات: قايمة الوحدات + وحدات القواعد + وحدات التيم.
  List<String> _unitOpts() =>
      orderedUnits(allUnitOptions(r, widget.employees), r);

  void _addUnit(String u) {
    final t = u.trim();
    if (t.isEmpty) return;
    if (!r.units.any((x) => normalizeAr(x) == normalizeAr(t))) r.units.add(t);
  }

  Future<String?> _askText(String title, {String initial = '', String hint = ''}) async {
    final ctrl = TextEditingController(text: initial);
    final res = await showDialog<String>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: Text(title),
        content: TextField(
          controller: ctrl,
          autofocus: true,
          decoration: InputDecoration(
              hintText: hint, border: const OutlineInputBorder(), isDense: true),
          onSubmitted: (v) => Navigator.pop(ctx, v),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx), child: const Text('إلغاء')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, ctrl.text),
              child: const Text('تمام')),
        ],
      ),
    );
    return res?.trim();
  }

  void _undoSnack(String text, TeamRules before) {
    final m = ScaffoldMessenger.of(context);
    m.hideCurrentSnackBar();
    m.showSnackBar(SnackBar(
      content: Text(text),
      duration: const Duration(seconds: 4),
      persist: false,
      action: SnackBarAction(
        label: 'تراجع',
        onPressed: () {
          if (mounted) _set(() => r = before);
        },
      ),
    ));
  }

  Future<bool> _confirmDelete(String what) async {
    final ok = await showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('مسح القاعدة'),
        content: Text('$what\n\nالقاعدة دي هتتمسح خالص ومش هتأثر على التوزيع. '
            'تقدر تضيفها تاني من «إنشاء جديد».'),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('لا')),
          FilledButton(
              style: FilledButton.styleFrom(backgroundColor: kcRed),
              onPressed: () => Navigator.pop(ctx, true),
              child: const Text('امسحها')),
        ],
      ),
    );
    return ok == true && mounted;
  }

  Future<void> _removeBuiltin(String key) async {
    final what = kBuiltinLabels[key] ?? key;
    if (!await _confirmDelete(what)) return;
    final before = r.copy();
    _set(() => r.removeBuiltin(key));
    _undoSnack('اتمسحت: $what — متنساش «حفظ القواعد»', before);
  }

  Future<void> _removeCustom(CustomRule c) async {
    if (!await _confirmDelete(c.describe)) return;
    final before = r.copy();
    _set(() => r.custom.removeWhere((x) => x.id == c.id));
    _undoSnack('اتمسحت: ${c.describe} — متنساش «حفظ القواعد»', before);
  }

  Widget _badge(String target) {
    final col = ruleTargetColor(target);
    return Container(
      padding: const EdgeInsets.symmetric(horizontal: 8, vertical: 2),
      decoration: BoxDecoration(
        color: col.withOpacity(0.15),
        borderRadius: BorderRadius.circular(20),
        border: Border.all(color: col),
      ),
      child: Text(target,
          style: TextStyle(fontSize: 12.5, color: col, fontWeight: FontWeight.bold)),
    );
  }

  Widget _card(
          {required String title,
          required String target,
          String hint = '',
          bool complete = true,
          VoidCallback? onDelete,
          Widget? leading,
          List<Widget> children = const []}) =>
      Card(
        color: kcSurf,
        margin: const EdgeInsets.only(bottom: 12),
        shape: RoundedRectangleBorder(
            borderRadius: BorderRadius.circular(16),
            side: BorderSide(color: ruleTargetColor(target).withOpacity(0.4))),
        child: Padding(
          padding: const EdgeInsets.all(14),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              Row(
                children: [
                  if (leading != null) leading,
                  _badge(target),
                  const SizedBox(width: 8),
                  Expanded(
                    child: Text(title,
                        style: TextStyle(
                            fontSize: 14,
                            fontWeight: FontWeight.bold,
                            color: kcPri)),
                  ),
                  if (onDelete != null)
                    IconButton(
                      tooltip: 'مسح القاعدة',
                      visualDensity: VisualDensity.standard,
                      icon: Icon(Icons.delete_outline_rounded,
                          size: 20, color: kcRed),
                      onPressed: onDelete,
                    ),
                ],
              ),
              if (!complete)
                Padding(
                  padding: EdgeInsets.only(top: 4),
                  child: Text('غير مكتملة — أكملها (لا تعمل حتى تكتمل)',
                      style: TextStyle(fontSize: 12.5, color: kcRed)),
                ),
              if (hint.isNotEmpty)
                Padding(
                  padding: const EdgeInsets.only(top: 4, bottom: 8),
                  child: Text(hint,
                      style:
                          TextStyle(fontSize: 12.5, color: kcT60)),
                ),
              if (children.isNotEmpty) const SizedBox(height: 6),
              ...children,
            ],
          ),
        ),
      );

  Widget _person(String label, String value, void Function(String) onPick,
      {List<String>? options}) {
    final opts = options == null ? _namesWith(value) : [...options];
    if (value.isNotEmpty && !opts.any((x) => sameShort(x, value))) {
      opts.insert(0, value);
    }
    final cur = opts.firstWhere((x) => sameShort(x, value), orElse: () => '');
    return Padding(
      padding: const EdgeInsets.only(bottom: 10),
      child: DropdownButtonFormField<String>(
        key: ValueKey('p|$label|$value|${opts.length}'),
        initialValue: cur.isEmpty ? null : cur,
        isExpanded: true,
        decoration: InputDecoration(
            labelText: label, border: const OutlineInputBorder(), isDense: true),
        items: _personItems(opts),
        onChanged: (v) {
          if (v != null && !v.startsWith(kHeadItem)) _set(() => onPick(shortName(v)));
        },
      ),
    );
  }

  static const String _newUnitItem = '\u0000new';

  Widget _unit(String label, String value, void Function(String) onPick) {
    final opts = _unitOpts();
    if (value.isNotEmpty && !opts.contains(value)) opts.insert(0, value);
    return Padding(
      padding: const EdgeInsets.only(bottom: 10),
      child: DropdownButtonFormField<String>(
        key: ValueKey('$label|$value|${opts.length}'),
        initialValue: value.isEmpty ? null : value,
        isExpanded: true,
        decoration: InputDecoration(
            labelText: label, border: const OutlineInputBorder(), isDense: true),
        items: [
          ...opts.map((u) => DropdownMenuItem(value: u, child: Text(u))),
          DropdownMenuItem(
              value: _newUnitItem,
              child: Text('＋ وحدة جديدة…',
                  style: TextStyle(color: kcInfo))),
        ],
        onChanged: (v) async {
          if (v == null) return;
          if (v == _newUnitItem) {
            final t = await _askText('اسم الوحدة', hint: 'اكتب اسم الوحدة');
            if (t == null || t.isEmpty || !mounted) {
              setState(() {});
              return;
            }
            _set(() {
              _addUnit(t);
              onPick(t);
            });
            return;
          }
          _set(() => onPick(v));
        },
      ),
    );
  }

  /// قايمة وحدات مرتبة: كل وحدة اختيار تقدر تغيّره، ✕ تمسحها، و«＋ ضيف» تزوّد (وفيها «وحدة جديدة»).
  Widget _unitList(String label, List<String> list) =>
      _ordered(label, list, _unitOpts(), units: true);

  /// v9: قايمة بتتعدل في مكانها (زي اختيارات القواعد): كل صف اختيار تقدر تغيّره،
  /// ↑↓ للترتيب، ✕ للمسح، وتحت «＋ ضيف» تختار منه اللي عايز تزوّده.
  Widget _ordered(String label, List<String> list, List<String> options,
          {int? max, bool units = false, bool reorder = true}) =>
      editableList(
        label: label,
        list: list,
        options: options,
        max: max,
        units: units,
        reorder: reorder,
        set: _set,
        askNewUnit: units ? _askNewUnit : null,
      );

  Future<String?> _askNewUnit() async {
    final t = await _askText('اسم الوحدة', hint: 'اكتب اسم الوحدة');
    if (t == null || t.isEmpty || !mounted) return null;
    _addUnit(t);
    return t;
  }

  /// v9: صف اختيار واحد (وحدة أو اسم) + ✕ — بيتستخدم جوه كارت الجوكر.
  Widget _pickBox(String value, List<String> options, void Function(String) onPick,
      {bool units = true, String? hint}) {
    final setter = _set;
    final opts = [...options];
    if (value.isNotEmpty &&
        !opts.any((x) => units ? normalizeAr(x) == normalizeAr(value) : sameShort(x, value))) {
      opts.insert(0, value);
    }
    final cur = value.isEmpty
        ? null
        : opts.firstWhere(
            (x) => units ? normalizeAr(x) == normalizeAr(value) : sameShort(x, value));
    return DropdownButtonFormField<String>(
      key: ValueKey('pb|$value|${opts.length}|${identityHashCode(onPick)}'),
      initialValue: cur,
      isExpanded: true,
      hint: hint == null ? null : Text(hint, style: const TextStyle(fontSize: 12.5)),
      decoration: const InputDecoration(
          isDense: true,
          border: OutlineInputBorder(),
          contentPadding: EdgeInsets.symmetric(horizontal: 8, vertical: 8)),
      items: [
        ...opts.map((u) => DropdownMenuItem(
            value: u, child: Text(u, style: const TextStyle(fontSize: 13)))),
        if (units)
          DropdownMenuItem(
              value: _newUnitItem,
              child: Text('＋ وحدة جديدة…',
                  style: TextStyle(fontSize: 13, color: kcInfo))),
      ],
      onChanged: (v) async {
        if (v == null) return;
        if (v == _newUnitItem) {
          final t = await _askNewUnit();
          if (t == null) {
            setState(() {});
            return;
          }
          setter(() => onPick(t));
          return;
        }
        setter(() => onPick(units ? v : shortName(v)));
      },
    );
  }

  Widget _miniLabel(String t) => Padding(
        padding: const EdgeInsets.only(top: 6, bottom: 4),
        child: Text(t, style: TextStyle(fontSize: 12.5, color: kcT70)),
      );

  Widget _rowBox(List<Widget> children) => Container(
        margin: const EdgeInsets.only(bottom: 6),
        padding: const EdgeInsets.fromLTRB(6, 6, 2, 6),
        decoration: BoxDecoration(
          color: kcBg,
          borderRadius: BorderRadius.circular(10),
        ),
        child: Row(children: children),
      );

  Widget _xButton(VoidCallback onTap) => IconButton(
        tooltip: 'شيل',
        visualDensity: VisualDensity.standard,
        icon: Icon(Icons.close_rounded, size: 18, color: kcRed),
        onPressed: onTap,
      );

  Widget _addButton(String text, VoidCallback? onTap) => Align(
        alignment: AlignmentDirectional.centerStart,
        child: TextButton.icon(
          onPressed: onTap,
          icon: const Icon(Icons.add_rounded, size: 18),
          label: Text(text, style: const TextStyle(fontSize: 12.5)),
        ),
      );

  /// أول اختيار لسه مش في القايمة (عشان «＋» يزوّد صف تقدر تغيّره بعد كده).
  String? _firstFree(List<String> options, List<String> list, {bool units = true}) {
    for (final o in options) {
      if (!list.any((x) => units ? normalizeAr(x) == normalizeAr(o) : sameShort(x, o))) {
        return units ? o : shortName(o);
      }
    }
    return null;
  }

  /// الجواكر اللي حاطين وحدة معينة «احتياطي لو جوكرها مش موجود» — بالترتيب اللي بيتنفذ بيه.
  List<MapEntry<CustomRule, int>> _awayBackupsOf(String unit) {
    final hits = <MapEntry<int, MapEntry<CustomRule, int>>>[];
    for (var ci = 0; ci < r.custom.length; ci++) {
      final c = r.custom[ci];
      if (c.type != kRuleJokerCard || !c.enabled) continue;
      c.normalizeCard();
      for (var i = 0; i < c.backups.length; i++) {
        if (c.whenOf(i) == kWhenShort) continue;
        if (normalizeAr(c.backups[i]) != normalizeAr(unit)) continue;
        hits.add(MapEntry(c.rankOf(i) * 1000 + ci, MapEntry(c, i)));
      }
    }
    hits.sort((a, b) => a.key.compareTo(b.key));
    return hits.map((e) => e.value).toList();
  }

  /// v9: كارت «الجوكر ووحداته» — كل حاجة بتتعدل في مكانها.
  Widget _jokerCard(CustomRule c) {
    c.normalizeCard();
    final jokers = _jokerOpts;
    final units = _unitOpts();
    final dup = r.custom.where((x) =>
        x.type == kRuleJokerCard &&
        x.enabled &&
        x.id != c.id &&
        c.person.isNotEmpty &&
        sameShort(x.person, c.person));
    final fixedOne = c.units.length == 1 && c.dayOf(0) == 0;
    final children = <Widget>[
      _person('الجوكر', c.person, (v) => c.person = v, options: jokers),
      if (dup.isNotEmpty)
        Padding(
          padding: EdgeInsets.only(bottom: 8),
          child: Text('الجوكر ده ليه كارت تاني — الأول بس هو اللي بيشتغل. ادمجهم في كارت واحد.',
              style: TextStyle(fontSize: 12.5, color: kcRed)),
        ),
      _miniLabel('وحداته الأساسية (واحدة أو أكتر — اليوم اختياري):'),
      if (c.units.isEmpty)
        Padding(
          padding: EdgeInsets.only(bottom: 4),
          child: Text('— ملوش وحدة ثابتة —',
              style: TextStyle(fontSize: 12.5, color: kcT38)),
        ),
      for (var i = 0; i < c.units.length; i++)
        _rowBox([
          Expanded(flex: 3, child: _pickBox(c.units[i], units, (v) => c.units[i] = v)),
          const SizedBox(width: 6),
          SizedBox(
            width: 104,
            child: DropdownButtonFormField<int>(
              key: ValueKey('cd|${c.id}|$i|${c.units[i]}|${c.dayOf(i)}'),
              initialValue: c.dayOf(i),
              isExpanded: true,
              decoration: const InputDecoration(
                  isDense: true,
                  border: OutlineInputBorder(),
                  contentPadding: EdgeInsets.symmetric(horizontal: 6, vertical: 8)),
              items: [
                const DropdownMenuItem(
                    value: 0, child: Text('أي يوم', style: TextStyle(fontSize: 12.5))),
                ...kWorkWeekdays.map((d) => DropdownMenuItem(
                    value: d,
                    child: Text(arabicWeekdays[d - 1], style: const TextStyle(fontSize: 12.5)))),
              ],
              onChanged: (v) => _set(() => c.days[i] = v ?? 0),
            ),
          ),
          _xButton(() => _set(() {
                c.units.removeAt(i);
                c.days.removeAt(i);
              })),
        ]),
      _addButton('ضيف وحدة أساسية', () {
        final u = _firstFree(units, c.units);
        if (u == null) {
          _askNewUnit().then((t) {
            if (t != null) {
              _set(() {
                c.units.add(t);
                c.days.add(0);
              });
            }
          });
          return;
        }
        _set(() {
          c.units.add(u);
          c.days.add(0);
        });
      }),
      if (c.units.length > 1 || (c.units.length == 1 && !fixedOne)) ...[
        Padding(
          padding: EdgeInsets.only(bottom: 2),
          child: Text(
              'أكتر من وحدة أو بيوم: بيتوزع عليهم طول الأسبوع (واللي ليها يوم بيروحها اليوم ده)، وباقي الأيام مكانه.',
              style: TextStyle(fontSize: 12.5, color: kcT54)),
        ),
        SwitchListTile(
          contentPadding: EdgeInsets.zero,
          dense: true,
          value: c.coverMains,
          onChanged: (v) => _set(() => c.coverMains = v),
          title: const Text('لو وحدة من وحداته ناقصها حد يروحها تغطية الأول',
              style: TextStyle(fontSize: 12.5)),
        ),
      ],
      if (fixedOne) ...[
        _miniLabel('لو اتعين في وحدته أساسي تاني (يبقوا ٢) يروح (اختياري):'),
        _rowBox([
          Expanded(
              child: _pickBox(c.unit, units, (v) => c.unit = v, hint: 'يفضل في وحدته')),
          if (c.unit.isNotEmpty) _xButton(() => _set(() => c.unit = '')),
        ]),
      ],
      _miniLabel('وحدات الاحتياطي (بيروحها بدل جوكرها أو لما تبقى ناقصة):'),
      if (c.backups.isEmpty)
        Padding(
          padding: EdgeInsets.only(bottom: 4),
          child: Text('— مفيش —', style: TextStyle(fontSize: 12.5, color: kcT38)),
        ),
      for (var i = 0; i < c.backups.length; i++)
        Container(
          margin: const EdgeInsets.only(bottom: 6),
          padding: const EdgeInsets.fromLTRB(6, 6, 2, 6),
          decoration: BoxDecoration(
            color: kcBg,
            borderRadius: BorderRadius.circular(10),
          ),
          child: Column(children: [
            Row(children: [
              Expanded(child: _pickBox(c.backups[i], units, (v) => c.backups[i] = v)),
              _xButton(() => _set(() {
                    c.backups.removeAt(i);
                    c.backupWhen.removeAt(i);
                    c.backupRank.removeAt(i);
                  })),
            ]),
            const SizedBox(height: 6),
            Padding(
              padding: const EdgeInsetsDirectional.only(end: 44),
              child: DropdownButtonFormField<String>(
                key: ValueKey('bw|${c.id}|$i|${c.backups[i]}|${c.whenOf(i)}'),
                initialValue: c.whenOf(i),
                isExpanded: true,
                decoration: const InputDecoration(
                    isDense: true,
                    labelText: 'يروحها امتى',
                    border: OutlineInputBorder(),
                    contentPadding: EdgeInsets.symmetric(horizontal: 8, vertical: 8)),
                items: kWhenLabels.entries
                    .map((e) => DropdownMenuItem(
                        value: e.key,
                        child: Text(e.value, style: const TextStyle(fontSize: 12.5))))
                    .toList(),
                onChanged: (v) => _set(() => c.backupWhen[i] = v ?? kWhenBoth),
              ),
            ),
          ]),
        ),
      _addButton('ضيف وحدة احتياطي', () {
        final u = _firstFree(units.where((x) => !c.units.any((m) => normalizeAr(m) == normalizeAr(x))).toList(), c.backups);
        if (u == null) return;
        _set(() {
          c.backups.add(u);
          c.backupWhen.add(kWhenBoth);
          c.backupRank.add(kRankDefault);
        });
      }),
    ];
    // مين بياخد مكانه لو غاب (من كروت الجواكر التانيين) — بالترتيب وتقدر تغيّره
    for (final mu in c.units) {
      final list = _awayBackupsOf(mu).where((e) => !sameShort(e.key.person, c.person)).toList();
      children.add(_miniLabel('لو غاب عن $mu ياخد مكانه بالترتيب:'));
      if (list.isEmpty) {
        children.add(Padding(
          padding: EdgeInsets.only(bottom: 4),
          child: Text('— مفيش حد حاططها احتياطي (ضيفها احتياطي في كارت جوكر تاني) —',
              style: TextStyle(fontSize: 12.5, color: kcT38)),
        ));
      }
      for (var j = 0; j < list.length; j++) {
        void move(int to) => _set(() {
              final l = [...list];
              final x = l.removeAt(j);
              l.insert(to, x);
              for (var k = 0; k < l.length; k++) {
                l[k].key.normalizeCard();
                l[k].key.backupRank[l[k].value] = k + 1;
              }
            });
        children.add(_rowBox([
          Text('${j + 1}.',
              style: TextStyle(fontWeight: FontWeight.bold, color: kcT54)),
          const SizedBox(width: 8),
          Expanded(child: Text(list[j].key.person, style: const TextStyle(fontSize: 13))),
          IconButton(
            visualDensity: VisualDensity.standard,
            icon: const Icon(Icons.arrow_upward_rounded, size: 18),
            onPressed: j == 0 ? null : () => move(j - 1),
          ),
          IconButton(
            visualDensity: VisualDensity.standard,
            icon: const Icon(Icons.arrow_downward_rounded, size: 18),
            onPressed: j == list.length - 1 ? null : () => move(j + 1),
          ),
        ]));
      }
    }
    if (c.units.isNotEmpty) {
      children.add(SwitchListTile(
        contentPadding: EdgeInsets.zero,
        dense: true,
        value: c.anyFallback,
        onChanged: (v) => _set(() => c.anyFallback = v),
        title: const Text('لو مفيش احتياطي فاضي: أي جوكر فاضي ياخد مكانه',
            style: TextStyle(fontSize: 12.5)),
      ));
    }
    return _card(
      title: c.person.isEmpty ? 'الجوكر ووحداته' : 'الجوكر ووحداته — ${c.person}',
      target: kTypeJoker,
      hint: 'بيشتغل في وحدته. لو غاب (إجازة أو تكليف أو راح مكان تاني) اللي حاطط وحدته احتياطي بيروح مكانه أوتوماتيك.',
      complete: c.isComplete,
      onDelete: () => _removeCustom(c),
      leading: Switch(
        value: c.enabled,
        onChanged: (v) => _set(() => c.enabled = v),
      ),
      children: children,
    );
  }

  Widget _groupHeader(String target, String sub) => Padding(
        padding: const EdgeInsets.only(top: 8, bottom: 8),
        child: Row(children: [
          Container(
              width: 4,
              height: 22,
              decoration: BoxDecoration(
                  color: ruleTargetColor(target), borderRadius: BorderRadius.circular(2))),
          const SizedBox(width: 8),
          Text(target == kTypeGeneral ? 'قواعد عامة' : 'قواعد ال$target',
              style: TextStyle(
                  fontSize: 15, fontWeight: FontWeight.bold, color: ruleTargetColor(target))),
          const SizedBox(width: 8),
          Expanded(
              child: Text(sub, style: TextStyle(fontSize: 12.5, color: kcT54))),
        ]),
      );

  String _hintFor(String key) {
    switch (key) {
      case kBCompany:
        return 'يتضمن الشيت أربعة جواكر فقط كما في القالب (من كان دورهم «جوكر» — «جوكر مؤقت» لا يظهر). '
            'وإن لم تُوجد القاعدة تؤخذ أول أربعة أسماء بدور «جوكر» في جدول الجواكر.';
      case kBAjami:
        return 'ثابت في وحدته ما دام فيها موظف أساسي واحد فقط، وإذا عُيّن أساسي آخر ينتقل إلى موقعه الثاني. '
            'ووقت إجازته يحلّ البدلاء بالترتيب ثم أي جوكر متاح.';
      case kBAbis:
        return 'ثابت في وحدته، ويتحرك إلى وحدات التغطية هذه وقت الإجازة فقط (بالترتيب).';
      case kBMoharam:
        return 'مرتبط بموظف أساسي: ما دام الأساسي خارج وحدته فالجوكر يغطّيها. '
            'يعمل يومين بالتناوب أسبوعًا بعد أسبوع في الوحدة الأخرى، وباقي الأسبوع في وحدة الأساسي. '
            'وإذا ابتعد جوكرا التناوب كلاهما (في وحدة الشريك أو مكان الجوكر المثبَّت) أو كانت في وحدة تغطية الأساسي إجازة، يذهب الأساسي لتغطيتها.';
      case kBMontaza:
        return 'ثابت في وحدته ما دام فيها موظف أساسي واحد فقط، وإذا عُيّن أساسي آخر ينتقل إلى موقعه الثاني.';
      case kBRotation:
        return 'الأول في الوحدة الأولى وشريكه في الثانية. ظبّط زر التناوب في أسبوع، والأسبوع اللي بعده يبدّلوا أوتوماتيك عكس اللي قبله، واللي بعده يرجعوا، من غير ما تضغط الزر كل مرة. '
            'كل واحد منهم أساسي في وحدته ومن عدد قوتها. وإذا كانت في إحدى الوحدتين إجازة ينتقل الاثنان إليها أساسيين '
            '(من عدد قوتها، وليس «تغطية»)، ولا يُؤخذ أحدهما بدل إجازة في غيرها. لا يظهر الزر إلا إذا وُجدت هذه القاعدة.';
      case kBSupRoute:
        return 'وحدة المشرف ثلاثة أيام (السبت والإثنين والأربعاء)، والأحد وحدة واحدة من المتعارضة، '
            'والثلاثاء والخميس من المرنة، والمنفذ مرة في الشهر على الأكثر. وبدون هذه القاعدة يُكتب شيت المشرف يدويًا.';
      case kBSupAvoid:
        return 'لا يذهب المشرف إلى هذه الوحدة في اليوم الذي يكون فيه هذا الجوكر هناك.';
      case kBSupFollow:
        return 'إذا كان هذا الجوكر خارج هذه الوحدة، يذهب المشرف إليها بدلًا منه.';
      case kBSaturday:
        return 'يوم السبت لا يذهب المشرف إلى وحدته ما دام هذا الموظف موجودًا فيها، وإذا غاب بقي المشرف في وحدته.';
      case kBHeadcount:
        return 'العدد المطلوب في كل وحدة (يظهر في اليومية وفي الأيام التي بها مشكلة)، '
            'و«فرد واحد» تعني: إذا لم يكن فيها أحد أو كان جوكر يغطّيها يظهر تنبيه.';
      case kBClosure:
        return 'هذه الوحدة في إجازة رسمية في هذا اليوم، ويُحتسب موظفوها في الوحدة الأخرى.';
    }
    return '';
  }

  List<String> _instList(Map<String, dynamic> m, String k) {
    final cur = m[k];
    if (cur is List<String>) return cur;
    final l = cur is List ? cur.map((e) => '$e').toList() : <String>[];
    m[k] = l;
    return l;
  }

  /// v13: محرر نسخة إضافية من تناوب / جوكر مربوط بأساسي / إجازة رسمية.
  List<Widget> _instEditor(String key, Map<String, dynamic> m) {
    final jokers = _jokerOpts;
    String g(String k) => '${m[k] ?? ''}';
    switch (key) {
      case kBRotation:
        return [
          _person('الجوكر الأول', g('rotationLead'), (v) => m['rotationLead'] = v,
              options: jokers),
          _ordered('شركاؤه في التناوب:', _instList(m, 'partners'), jokers),
          _unit('الوحدة الأولى (مكان الأول)', g('rotUnitA'), (v) => m['rotUnitA'] = v),
          _unit('الوحدة التانية (مكان الشريك)', g('rotUnitB'), (v) => m['rotUnitB'] = v),
        ];
      case kBMoharam:
        return [
          _person('الجوكر', g('moharamJoker'), (v) => m['moharamJoker'] = v,
              options: jokers),
          _person('الموظف الأساسي المرتبط به', g('moharamBasic'),
              (v) => m['moharamBasic'] = v),
          _unit('وحدة الأساسي', g('moharamUnit'), (v) => m['moharamUnit'] = v),
          _unit('الوحدة التي يذهب إليها يومين بالتناوب', g('moharamAltUnit'),
              (v) => m['moharamAltUnit'] = v),
          _unit('الوحدة التي يغطّيها الأساسي', g('moharamBasicCoverUnit'),
              (v) => m['moharamBasicCoverUnit'] = v),
          _unitList('وحدات تغطية الجوكر وقت الإجازة (بالترتيب):',
              _instList(m, 'moharamJokerCovers')),
        ];
      case kBClosure:
        final wd = m['closureWeekday'] is int
            ? m['closureWeekday'] as int
            : DateTime.saturday;
        return [
          _unit('الوحدة اللي بتقفل', g('closureUnit'), (v) => m['closureUnit'] = v),
          Padding(
            padding: const EdgeInsets.only(bottom: 10),
            child: DropdownButtonFormField<int>(
              initialValue: wd,
              isExpanded: true,
              decoration: const InputDecoration(
                  labelText: 'يوم الإجازة',
                  border: OutlineInputBorder(),
                  isDense: true),
              items: kWeekdayAr.entries
                  .where((e) => e.key != DateTime.friday)
                  .map((e) => DropdownMenuItem(value: e.key, child: Text(e.value)))
                  .toList(),
              onChanged: (v) {
                if (v != null) _set(() => m['closureWeekday'] = v);
              },
            ),
          ),
          _unit('موظفينها بيروحوا', g('closureMoveTo'), (v) => m['closureMoveTo'] = v),
        ];
    }
    return const [];
  }

  List<Widget> _editorFor(String key) {
    final jokers = _jokerOpts;
    switch (key) {
      case kBCompany:
        final sheet4 = companySheetJokers(widget.jokerNames, r,
            tempJokers: tempJokerNames(widget.employees));
        return [
          _ordered('الجواكر في الشيت (بالترتيب):', r.companyJokers, _companyOpts,
              max: appSettings.companyJokerCount),
          Text('ما سيظهر في الشيت حاليًا: ${sheet4.join('، ')}',
              style: TextStyle(fontSize: 12.5, color: kcPri)),
        ];
      case kBAjami:
        return [
          _person('الجوكر', r.ajamiJoker, (v) => r.ajamiJoker = v, options: jokers),
          _unit('موقعه الثابت', r.ajamiJokerUnit, (v) => r.ajamiJokerUnit = v),
          _unit('موقعه بعد تعيين موظف أساسي آخر', r.ajamiJokerAltUnit,
              (v) => r.ajamiJokerAltUnit = v),
          _ordered('البدلاء وقت إجازته (بالترتيب، ثم أي جوكر متاح):',
              r.ajamiChain, jokers),
        ];
      case kBAbis:
        return [
          _person('الجوكر', r.abisJoker, (v) => r.abisJoker = v, options: jokers),
          _unit('موقعه الثابت', r.abisJokerBase, (v) => r.abisJokerBase = v),
          _unitList('وحدات التغطية (بالترتيب):', r.abisJokerCovers),
        ];
      case kBMoharam:
        return [
          _person('الجوكر', r.moharamJoker, (v) => r.moharamJoker = v,
              options: jokers),
          _person('الموظف الأساسي المرتبط به', r.moharamBasic, (v) => r.moharamBasic = v),
          _unit('وحدة الأساسي', r.moharamUnit, (v) => r.moharamUnit = v),
          _unit('الوحدة التي يذهب إليها يومين بالتناوب', r.moharamAltUnit,
              (v) => r.moharamAltUnit = v),
          _unit('الوحدة التي يغطّيها الأساسي', r.moharamBasicCoverUnit,
              (v) => r.moharamBasicCoverUnit = v),
          _unitList('وحدات تغطية الجوكر وقت الإجازة (بالترتيب):',
              r.moharamJokerCovers),
        ];
      case kBMontaza:
        return [
          _person('الجوكر', r.montazaJoker, (v) => r.montazaJoker = v,
              options: jokers),
          _unit('موقعه الثابت', r.montazaJokerUnit, (v) => r.montazaJokerUnit = v),
          _unit('موقعه بعد تعيين موظف أساسي آخر', r.montazaJokerAltUnit,
              (v) => r.montazaJokerAltUnit = v),
        ];
      case kBRotation:
        return [
          _person('الجوكر الأول', r.rotationLead, (v) => r.rotationLead = v,
              options: jokers),
          _ordered('شركاؤه في التناوب:', r.partners, jokers),
          _unit('الوحدة الأولى (مكان الأول)', r.rotUnitA, (v) => r.rotUnitA = v),
          _unit('الوحدة التانية (مكان الشريك)', r.rotUnitB, (v) => r.rotUnitB = v),
        ];
      case kBSupRoute:
        return [
          _unit('وحدة المشرف (٣ أيام)', r.supHomeUnit, (v) => r.supHomeUnit = v),
          _unitList('وحدات لا يُجمع منها أكثر من وحدة في الأسبوع (يوم الأحد):',
              r.supExclusive),
          _unitList('الوحدات المرنة (الثلاثاء والخميس):', r.supFlex),
          _unit('المنفذ (مرة في الشهر بالكتير — اختياري)', r.supPortUnit,
              (v) => r.supPortUnit = v),
        ];
      case kBSupAvoid:
        return [
          _person('الجوكر', r.supAvoidJoker, (v) => r.supAvoidJoker = v,
              options: jokers),
          _unit('الوحدة', r.supAvoidUnit, (v) => r.supAvoidUnit = v),
        ];
      case kBSupFollow:
        return [
          _person('الجوكر', r.supFollowJoker, (v) => r.supFollowJoker = v,
              options: jokers),
          _unit('وحدته', r.supFollowUnit, (v) => r.supFollowUnit = v),
        ];
      case kBSaturday:
        return [
          _person('الموظف', r.saturdayAbisName, (v) => r.saturdayAbisName = v),
        ];
      case kBHeadcount:
        final units = _unitOpts();
        return [
          if (units.isEmpty)
            Text('ضيف وحدات الأول (من «الوحدات» تحت أو من التيم).',
                style: TextStyle(fontSize: 12.5, color: kcT54)),
          ...units.map((u) {
            final n = r.headcount[u] ?? 0;
            final single = r.singleUnits.any((x) => normalizeAr(x) == normalizeAr(u));
            return Container(
              margin: const EdgeInsets.only(bottom: 4),
              padding: const EdgeInsets.symmetric(horizontal: 8),
              decoration: BoxDecoration(
                color: kcBg,
                borderRadius: BorderRadius.circular(10),
              ),
              child: Row(children: [
                Expanded(child: Text(u, style: const TextStyle(fontSize: 13))),
                IconButton(
                  visualDensity: VisualDensity.standard,
                  icon: const Icon(Icons.remove_rounded, size: 18),
                  onPressed: n <= 0
                      ? null
                      : () => _set(() {
                            if (n - 1 <= 0) {
                              r.headcount.remove(u);
                            } else {
                              r.headcount[u] = n - 1;
                            }
                          }),
                ),
                Text('$n',
                    style: const TextStyle(
                        fontWeight: FontWeight.bold, fontSize: 15)),
                IconButton(
                  visualDensity: VisualDensity.standard,
                  icon: const Icon(Icons.add_rounded, size: 18),
                  onPressed: () => _set(() => r.headcount[u] = n + 1),
                ),
                const Text('فرد واحد', style: TextStyle(fontSize: 12.5)),
                Checkbox(
                  value: single,
                  onChanged: (v) => _set(() {
                    r.singleUnits.removeWhere((x) => normalizeAr(x) == normalizeAr(u));
                    if (v == true) r.singleUnits.add(u);
                  }),
                ),
              ]),
            );
          }),
          const SizedBox(height: 6),
        ];
      case kBClosure:
        return [
          _unit('الوحدة اللي بتقفل', r.closureUnit, (v) => r.closureUnit = v),
          Padding(
            padding: const EdgeInsets.only(bottom: 10),
            child: DropdownButtonFormField<int>(
              initialValue: r.closureWeekday,
              isExpanded: true,
              decoration: const InputDecoration(
                  labelText: 'يوم الإجازة',
                  border: OutlineInputBorder(),
                  isDense: true),
              items: kWeekdayAr.entries
                  .where((e) => e.key != DateTime.friday)
                  .map((e) => DropdownMenuItem(value: e.key, child: Text(e.value)))
                  .toList(),
              onChanged: (v) {
                if (v != null) _set(() => r.closureWeekday = v);
              },
            ),
          ),
          _unit('موظفينها بيروحوا', r.closureMoveTo, (v) => r.closureMoveTo = v),
        ];
    }
    return const [];
  }

  /// «إنشاء جديد»: النوع الأول (جوكر/مشرف/عام) وبعدين الأنواع المناسبة ليه بس.
  Future<void> _createNew() async {
    final target = await showDialog<String>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('قاعدة جديدة — اختار النوع'),
        content: Column(
          mainAxisSize: MainAxisSize.min,
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            for (final t in [kTypeJoker, kTypeSup, kTypeGeneral])
              Padding(
                padding: const EdgeInsets.only(bottom: 8),
                child: OutlinedButton(
                  style: OutlinedButton.styleFrom(
                      side: BorderSide(color: ruleTargetColor(t)),
                      padding: const EdgeInsets.symmetric(vertical: 12)),
                  onPressed: () => Navigator.pop(ctx, t),
                  child: Column(children: [
                    Text(t,
                        style: TextStyle(
                            fontWeight: FontWeight.bold,
                            color: ruleTargetColor(t))),
                    Text(
                        t == kTypeJoker
                            ? 'بتأثر على توزيع الجواكر وشيت الجواكر'
                            : t == kTypeSup
                                ? 'بتأثر على شيت المشرف'
                                : 'تنبيهات وعدد الوحدات للتيم كله',
                        style: TextStyle(fontSize: 12.5, color: kcT60)),
                  ]),
                ),
              ),
          ],
        ),
      ),
    );
    if (target == null || !mounted) return;
    setState(() => _groupTab = target); // v20: نروح لتاب النوع اللي اتعمل
    // v9: الجوكر المثبت / جوكر الوحدة / الجوكر المثبت التاني بقوا كارت «الجوكر ووحداته»
    final builtins = kBuiltinOrder
        .where((k) =>
            kBuiltinTarget[k] == target &&
            (!r.isOn(k) || kMultiBuiltins.contains(k)) &&
            k != kBAjami &&
            k != kBAbis &&
            k != kBMontaza)
        .toList();
    final customs = customKindsFor(target).entries.toList();
    final pick = await showDialog<String>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: Row(children: [
          _badge(target),
          const SizedBox(width: 8),
          const Expanded(child: Text('نوع القاعدة')),
        ]),
        content: SizedBox(
          width: double.maxFinite,
          child: ListView(
            shrinkWrap: true,
            children: [
              if (target == kTypeJoker)
                ListTile(
                  dense: true,
                  leading: Icon(Icons.person_pin_circle_rounded, color: kcAmber2),
                  title: const Text('الجوكر ووحداته',
                      style: TextStyle(fontWeight: FontWeight.bold)),
                  subtitle: const Text('كارت لكل جوكر: وحداته الأساسية + وحدات الاحتياطي',
                      style: TextStyle(fontSize: 12.5)),
                  onTap: () => Navigator.pop(ctx, 'card'),
                ),
              ...builtins.map((k) => ListTile(
                    dense: true,
                    title: Text(kBuiltinLabels[k] ?? k),
                    onTap: () => Navigator.pop(ctx, 'b:$k'),
                  )),
              if (target == kTypeJoker && customs.any((e) => e.key != kRuleJokerCard))
                Padding(
                  padding: EdgeInsets.only(top: 8, right: 16, left: 16),
                  child: Text('حالات خاصة:',
                      style: TextStyle(fontSize: 12.5, color: kcT54)),
                ),
              ...customs.where((e) => e.key != kRuleJokerCard).map((e) => ListTile(
                    dense: true,
                    title: Text(e.value),
                    onTap: () => Navigator.pop(ctx, 'c:${e.key}'),
                  )),
            ],
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx), child: const Text('إلغاء')),
        ],
      ),
    );
    if (pick == null || !mounted) return;
    if (pick == 'card') {
      // جوكر لسه ملوش كارت ← اختياره جاهز
      final free = _jokerOpts.firstWhere(
          (j) => !r.custom.any((c) => c.type == kRuleJokerCard && sameShort(c.person, j)),
          orElse: () => '');
      _set(() => r.custom.add(CustomRule(
          id: DateTime.now().microsecondsSinceEpoch.toString(),
          type: kRuleJokerCard,
          person: free.isEmpty ? '' : shortName(free),
          anyFallback: false)));
      return;
    }
    if (pick.startsWith('b:')) {
      final bk = pick.substring(2);
      if (r.isOn(bk) && kMultiBuiltins.contains(bk)) {
        _set(() => r.addExtraInstance(bk));
      } else {
        _set(() => r.addBuiltin(bk));
      }
    } else {
      await _editCustom(null, newType: pick.substring(2));
    }
  }

  Widget _customCard(CustomRule c) => _card(
        title: c.describe,
        target: customRuleTarget(c.type),
        complete: c.isComplete,
        onDelete: () => _removeCustom(c),
        leading: Switch(
          value: c.enabled,
          onChanged: (v) => _set(() => c.enabled = v),
        ),
        children: [
          Align(
            alignment: AlignmentDirectional.centerStart,
            child: TextButton.icon(
              onPressed: () => _editCustom(c),
              icon: const Icon(Icons.edit_rounded, size: 18),
              label: const Text('تعديل'),
            ),
          ),
        ],
      );

  /// v8: الوحدات والمحافظة بقت في مكان واحد (الإعدادات ← الوحدات) — كانت متكررة هنا.
  Widget _unitsCard() => Card(
        color: kcSurf,
        margin: EdgeInsets.only(bottom: 12),
        child: ListTile(
          dense: true,
          leading: Icon(Icons.apartment_rounded, color: kcT54),
          title: Text('الوحدات والمحافظة', style: TextStyle(fontSize: 14, fontWeight: FontWeight.bold)),
          subtitle: Text(
              'بقوا في مكان واحد: الإعدادات ← الوحدات (إضافة، ترتيب، تغيير الاسم، الاسم في ManPower، المحافظة).',
              style: TextStyle(fontSize: 12.5, color: kcT60)),
        ),
      );

  /// v8: محرر «جوكر ليه وحدات معينة يروحها كل أسبوع»
  List<Widget> _weeklyEditor(CustomRule c, List<String> units, StateSetter setD) {
    void setDay(int i, int d) {
      while (c.days.length < c.units.length) {
        c.days.add(0);
      }
      c.days[i] = d;
    }

    final remaining = units.where((u) => !c.units.any((x) => normalizeAr(x) == normalizeAr(u))).toList();
    return [
      Text('الوحدات اللي بيروحها كل أسبوع (واليوم اختياري):',
          style: TextStyle(fontSize: 12.5, color: kcT70)),
      const SizedBox(height: 4),
      if (c.units.isEmpty)
        Text('لسه مفيش وحدات', style: TextStyle(fontSize: 12.5, color: kcT38)),
      for (var i = 0; i < c.units.length; i++)
        Padding(
          padding: const EdgeInsets.only(bottom: 6),
          child: Row(children: [
            Expanded(child: Text(c.units[i], style: const TextStyle(fontSize: 13))),
            SizedBox(
              width: 120,
              child: DropdownButtonFormField<int>(
                key: ValueKey('wd|${c.id}|$i|${c.units[i]}'),
                initialValue: c.dayOf(i),
                isExpanded: true,
                decoration: const InputDecoration(isDense: true, border: OutlineInputBorder()),
                items: [
                  const DropdownMenuItem(value: 0, child: Text('أي يوم', style: TextStyle(fontSize: 12.5))),
                  ...kWorkWeekdays.map((d) => DropdownMenuItem(
                      value: d, child: Text(arabicWeekdays[d - 1], style: const TextStyle(fontSize: 12.5)))),
                ],
                onChanged: (v) => setD(() => setDay(i, v ?? 0)),
              ),
            ),
            IconButton(
              visualDensity: VisualDensity.standard,
              icon: const Icon(Icons.close_rounded, size: 18),
              onPressed: () => setD(() {
                if (i < c.days.length) c.days.removeAt(i);
                c.units.removeAt(i);
              }),
            ),
          ]),
        ),
      Wrap(
        spacing: 6,
        runSpacing: 6,
        children: remaining
            .map((u) => ActionChip(
                  avatar: const Icon(Icons.add_rounded, size: 16),
                  label: Text(u, style: const TextStyle(fontSize: 12.5)),
                  onPressed: () => setD(() {
                    while (c.days.length < c.units.length) {
                      c.days.add(0);
                    }
                    c.units.add(u);
                    c.days.add(0);
                  }),
                ))
            .toList(),
      ),
      const SizedBox(height: 4),
      Text(
          'من غير أيام: بيتوزع على الوحدات دي طول الأسبوع. ولو وحدة منهم ناقصها حد (إجازة أو تكليف) بيروحها تغطية الأول. لو هو إجازة أو متكلف مش بيتحرك.',
          style: TextStyle(fontSize: 12.5, color: kcT54)),
    ];
  }

  Future<void> _editCustom(CustomRule? existing, {String? newType}) async {
    final c = existing?.copy() ??
        CustomRule(
            id: DateTime.now().microsecondsSinceEpoch.toString(),
            type: newType ?? kRuleWeekly);
    final target = customRuleTarget(c.type);
    final kinds = customKindsFor(target);
    final units = _unitOpts();
    final res = await showDialog<CustomRule>(
      context: context,
      builder: (ctx) => StatefulBuilder(builder: (ctx, setD) {
        final twoPeople = c.type == kRuleNotTogether ||
            c.type == kRuleLink ||
            c.type == kRuleLinkAny ||
            c.type == kRuleApart;
        final jokerFirst = (c.type == kRuleNotTogether ||
                c.type == kRuleApart ||
                c.type == kRuleLinkAny)
            ? _namesWith(c.person)
            : <String>[
                ..._jokerOpts,
                ..._namesWith(c.person)
                    .where((n) => !_jokerOpts.any((j) => sameShort(j, n))),
              ];
        DropdownButtonFormField<String> personBox(
            String label, String value, void Function(String) set,
            List<String> opts) {
          final cur =
              opts.firstWhere((x) => sameShort(x, value), orElse: () => '');
          return DropdownButtonFormField<String>(
            key: ValueKey('$label|${c.type}|$value|${opts.length}'),
            initialValue: cur.isEmpty ? null : cur,
            isExpanded: true,
            decoration: InputDecoration(
                labelText: label,
                border: const OutlineInputBorder(),
                isDense: true),
            items: _personItems(opts),
            onChanged: (v) {
              if (v == null || v.startsWith(kHeadItem)) return;
              setD(() => set(shortName(v)));
            },
          );
        }

        return AlertDialog(
          backgroundColor: kcSurf,
          title: Text(existing == null
              ? 'قاعدة جديدة — $target'
              : 'تعديل القاعدة — $target'),
          content: SizedBox(
            width: double.maxFinite,
            child: SingleChildScrollView(
              child: Column(
                mainAxisSize: MainAxisSize.min,
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  DropdownButtonFormField<String>(
                    initialValue: familyOf(c.type).first,
                    isExpanded: true,
                    decoration: const InputDecoration(
                        labelText: 'نوع القاعدة',
                        border: OutlineInputBorder(),
                        isDense: true),
                    items: kinds.entries
                        .map((e) => DropdownMenuItem(
                            value: e.key,
                            child: Text(e.value,
                                style: const TextStyle(fontSize: 13))))
                        .toList(),
                    onChanged: (v) => setD(() => c.type = v ?? kRuleWeekly),
                  ),
                  // v8: الطريقة جوه النوع الواحد
                  if (familyOf(c.type).length > 1) ...[
                    const SizedBox(height: 8),
                    Wrap(
                      spacing: 6,
                      children: familyOf(c.type)
                          .map((t) => ChoiceChip(
                                label: Text(kModeLabels[t] ?? t, style: const TextStyle(fontSize: 12.5)),
                                selected: c.type == t,
                                onSelected: (_) => setD(() {
                                  // الوحدة/اليوم بيتنقلوا بين الطرق عشان متكتبهمش تاني
                                  if (t == kRuleWeekly && c.units.isEmpty && c.unit.trim().isNotEmpty) {
                                    c.units = [c.unit];
                                    c.days = [c.type == kRuleFixedDay ? c.weekday : 0];
                                  }
                                  if (t != kRuleWeekly && c.unit.trim().isEmpty && c.units.isNotEmpty) {
                                    c.unit = c.units.first;
                                    if (t == kRuleFixedDay && c.dayOf(0) != 0) c.weekday = c.dayOf(0);
                                  }
                                  c.type = t;
                                }),
                              ))
                          .toList(),
                    ),
                    Text(
                        c.type == kRuleWeekly
                            ? 'بيروح الوحدات دي كل أسبوع (بيوم أو من غير)، ولو واحدة ناقصها حد يغطيها الأول.'
                            : c.type == kRuleCover
                                ? 'بيفضل مكانه، ويروح الوحدة بس لما يبقى فيها إجازة أو حد متكلف برّه ومحدش بيغطيها.'
                                : c.type == kRuleFixedDay
                                    ? 'يوم واحد في الأسبوع في وحدة واحدة، وباقي الأيام مكانه.'
                                    : c.type == kRuleNotTogether
                                        ? 'تحذير لو الاتنين اتسجلوا إجازة نفس اليوم.'
                                        : 'تحذير لو الاتنين في نفس الوحدة نفس اليوم.',
                        style: TextStyle(fontSize: 12.5, color: kcT54)),
                  ],
                  const SizedBox(height: 10),
                  if (c.type == kRuleGroup) ...[
                    TextFormField(
                      initialValue: c.label,
                      decoration: const InputDecoration(
                          labelText: 'اسم المجموعة (اختياري)، مثل: فريق وحدة ما',
                          border: OutlineInputBorder(),
                          isDense: true),
                      onChanged: (v) => setD(() => c.label = v),
                    ),
                    const SizedBox(height: 10),
                    editableList(
                      label: 'أعضاء المجموعة (اثنان أو أكثر):',
                      list: c.members,
                      options: _namesWith(''),
                      set: setD,
                      reorder: false,
                    ),
                    const SizedBox(height: 8),
                    SwitchListTile(
                      contentPadding: EdgeInsets.zero,
                      dense: true,
                      value: c.optCover,
                      onChanged: (v) => setD(() => c.optCover = v),
                      title: const Text('يغطّي بعضهم بعضًا',
                          style: TextStyle(fontSize: 13)),
                      subtitle: const Text(
                          'إذا كان أحدهم في إجازة ولم يُسجَّل من يغطّيه، يحلّ محلّه جوكر متاح من المجموعة',
                          style: TextStyle(fontSize: 12.5)),
                    ),
                    SwitchListTile(
                      contentPadding: EdgeInsets.zero,
                      dense: true,
                      value: c.optMove,
                      onChanged: (v) => setD(() => c.optMove = v),
                      title: const Text('يتحركون معًا',
                          style: TextStyle(fontSize: 13)),
                      subtitle: const Text(
                          'إذا ذهب أحد الجواكر لتغطية وحدة، يتحرك معه الباقون المتاحون',
                          style: TextStyle(fontSize: 12.5)),
                    ),
                    SwitchListTile(
                      contentPadding: EdgeInsets.zero,
                      dense: true,
                      value: c.optNoLeave,
                      onChanged: (v) => setD(() => c.optNoLeave = v),
                      title: const Text('لا يأخذون إجازة معًا',
                          style: TextStyle(fontSize: 13)),
                      subtitle: const Text(
                          'تنبيه إذا سُجّلت إجازة لاثنين منهم في اليوم نفسه',
                          style: TextStyle(fontSize: 12.5)),
                    ),
                  ] else ...[
                  if (!isNoPersonRule(c.type)) ...[
                  personBox(
                      c.type == kRuleLinkAny
                          ? 'الموظف الذي سيحلّ محلّه'
                          : c.type == kRuleLink
                          ? 'الجوكر الذي سيحلّ محلّه'
                          : twoPeople
                              ? 'الموظف الأول'
                              : 'الموظف',
                      c.person,
                      (v) => c.person = v,
                      jokerFirst),
                  const SizedBox(height: 10),
                  ],
                  if (twoPeople)
                    personBox(
                        (c.type == kRuleLink || c.type == kRuleLinkAny)
                            ? 'مرتبط بـ'
                            : 'الموظف الثاني',
                        c.person2,
                        (v) => c.person2 = v,
                        _namesWith(c.person2))
                  else if (c.type == kRuleWeekly)
                    ..._weeklyEditor(c, units, setD)
                  else if (c.type != kRuleDayOff &&
                      c.type != kRuleMaxCover &&
                      c.type != kRuleMaxCoverAll)
                    DropdownButtonFormField<String>(
                      initialValue: units.contains(c.unit)
                          ? c.unit
                          : (c.type == kRuleLeaveCap ? '' : null),
                      isExpanded: true,
                      decoration: const InputDecoration(
                          labelText: 'الوحدة',
                          border: OutlineInputBorder(),
                          isDense: true),
                      items: [
                        // v19: تنبيه الإجازات ممكن يبقى لأي وحدة (كان مفيش رجوع بعد اختيار وحدة)
                        if (c.type == kRuleLeaveCap)
                          const DropdownMenuItem(value: '', child: Text('أي وحدة')),
                        ...units.map((u) => DropdownMenuItem(value: u, child: Text(u))),
                      ],
                      onChanged: (v) => setD(() => c.unit = v ?? ''),
                    ),
                  if (c.type == kRuleFixedDay || c.type == kRuleDayOff) ...[
                    const SizedBox(height: 10),
                    DropdownButtonFormField<int>(
                      initialValue: kWorkWeekdays.contains(c.weekday)
                          ? c.weekday
                          : DateTime.saturday,
                      decoration: const InputDecoration(
                          labelText: 'اليوم',
                          border: OutlineInputBorder(),
                          isDense: true),
                      items: kWorkWeekdays
                          .map((d) => DropdownMenuItem(
                              value: d, child: Text(arabicWeekdays[d - 1])))
                          .toList(),
                      onChanged: (v) =>
                          setD(() => c.weekday = v ?? DateTime.saturday),
                    ),
                  ],
                  if (c.type == kRuleMaxCover ||
                      c.type == kRuleMaxCoverAll ||
                      c.type == kRuleLeaveCap) ...[
                    const SizedBox(height: 10),
                    DropdownButtonFormField<int>(
                      initialValue:
                          (c.maxDays >= 1 && c.maxDays <= 5) ? c.maxDays : 2,
                      decoration: InputDecoration(
                          labelText: c.type == kRuleLeaveCap
                              ? 'الحد الأقصى للإجازات في اليوم (الأكثر منه يُنبَّه)'
                              : 'الحد الأقصى لأيام التغطية في الأسبوع',
                          border: const OutlineInputBorder(),
                          isDense: true),
                      items: [1, 2, 3, 4, 5]
                          .map((d) =>
                              DropdownMenuItem(value: d, child: Text('$d')))
                          .toList(),
                      onChanged: (v) => setD(() => c.maxDays = v ?? 2),
                    ),
                  ],
                  ],
                  if (c.type != kRuleGroup &&
                      c.type != kRuleJokerCard &&
                      c.type != kRuleLinkAny &&
                      !isNoPersonRule(c.type) &&
                      c.type != kRuleLink) ...[
                    const SizedBox(height: 10),
                    editableList(
                      label: 'أشخاص إضافيون تسري عليهم نفس القاعدة (اختياري):',
                      list: c.others,
                      options: _namesWith(''),
                      set: setD,
                      reorder: false,
                    ),
                  ],
                  const SizedBox(height: 10),
                  Text(
                    c.isComplete ? 'القاعدة: ${c.describe}' : 'أكمل الاختيارات',
                    style: TextStyle(
                        fontSize: 12.5,
                        color: c.isComplete
                            ? kcOk
                            : kcT54),
                  ),
                  if (c.type == kRuleLink)
                    Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'مثل الجوكر المرتبط بموظف أساسي: إذا كان الثاني في إجازة أو مُكلَّفًا أو انتقل من مكانه، '
                          'ينتقل الأول (إن كان جوكر ومتاحًا) إلى وحدته للتغطية. وأي سجل في اليومية له الأولوية.',
                          style: TextStyle(fontSize: 12.5, color: kcT54)),
                    ),
                  if (c.type == kRuleDayOff)
                    Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'في اليوم المحدد لا يُوزَّع ويصبح «احتياطي». للقواعد الأساسية والسجلات (إجازة أو تكليف أو تغطية مسجلة) الأولوية.',
                          style: TextStyle(fontSize: 12.5, color: kcT54)),
                    ),
                  if (c.type == kRulePinUnit)
                    Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'يبقى في الوحدة المحددة كل أيام الأسبوع ما دام في مكانه الأساسي. للقواعد الأساسية والسجلات الأولوية.',
                          style: TextStyle(fontSize: 12.5, color: kcT54)),
                    ),
                  if (c.type == kRuleMaxCover)
                    Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'يُحتسب عدد أيام التغطية من بداية الأسبوع (السبت). بعد بلوغ الحد يعود إلى مكانه الأساسي في باقي الأسبوع. التغطية المسجلة في اليومية لا تُلغى.',
                          style: TextStyle(fontSize: 12.5, color: kcT54)),
                    ),
                  if (c.type == kRuleLeaveCap)
                    Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'تنبيه فقط: إذا سُجّلت في اليوم الواحد إجازات لوحدة أكثر من الحد يظهر تحذير. اترك الوحدة فارغة ليشمل كل الوحدات.',
                          style: TextStyle(fontSize: 12.5, color: kcT54)),
                    ),
                  if (c.type == kRuleMaxCoverAll)
                    Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'تسري على كل الجواكر الذين ليس لهم «حد أقصى للتغطية» خاص. بعد بلوغ الحد يعود الجوكر إلى مكانه الأساسي في باقي الأسبوع.',
                          style: TextStyle(fontSize: 12.5, color: kcT54)),
                    ),
                  if (c.type == kRuleLinkAny)
                    Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'إذا كان الثاني في إجازة (ولم يُسجَّل من يغطيه) ينتقل الأول إلى وحدته في اليومية. لا تُغيّر القاعدة شيت الجواكر، وأي سجل في اليومية له الأولوية.',
                          style: TextStyle(fontSize: 12.5, color: kcT54)),
                    ),
                  if (c.type == kRuleApart)
                    Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'تنبيه فقط: إذا وُزّع اثنان أو أكثر منهم في الوحدة نفسها في اليوم نفسه يظهر تحذير ويتلوّن اليوم بالأحمر.',
                          style: TextStyle(fontSize: 12.5, color: kcT54)),
                    ),
                  if (c.type == kRuleNotTogether)
                    Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'تنبيه فقط: إذا سُجّلت إجازة لأكثر من واحد منهم في اليوم نفسه يظهر تحذير، ولا يمنع ذلك التسجيل.',
                          style: TextStyle(fontSize: 12.5, color: kcT54)),
                    ),
                ],
              ),
            ),
          ),
          actions: [
            TextButton(
                onPressed: () => Navigator.pop(ctx),
                child: const Text('إلغاء')),
            FilledButton(
              onPressed: c.isComplete ? () => Navigator.pop(ctx, c) : null,
              child: const Text('موافق'),
            ),
          ],
        );
      }),
    );
    if (res == null) return;
    _set(() {
      final i = r.custom.indexWhere((x) => x.id == res.id);
      if (i >= 0) {
        r.custom[i] = res;
      } else {
        r.custom.add(res);
      }
    });
  }


  Future<bool> _confirmLeave() async {
    if (!dirty) return true;
    final ok = await showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('توجد تعديلات غير محفوظة'),
        content: const Text('هل تريد الخروج دون حفظ؟'),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('بقاء')),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, true),
              child: const Text('خروج')),
        ],
      ),
    );
    return ok == true;
  }

  @override
  Widget build(BuildContext context) {
    final active = kBuiltinOrder.where((k) => r.isOn(k)).toList();
    final groups = {
      for (final g in [kTypeJoker, kTypeSup, kTypeGeneral]) g: _groupCards(g, active),
    };
    int countOf(String g) => groups[g]!.whereType<KeyedSubtree>().length;
    return PopScope(
      canPop: !dirty,
      onPopInvokedWithResult: (didPop, _) async {
        if (didPop) return;
        if (await _confirmLeave() && context.mounted) {
          dirty = false;
          Navigator.pop(context);
        }
      },
      child: Scaffold(
        appBar: AppBar(
          title: const Text('قواعد التوزيع'),
          actions: [
            TextButton(
              onPressed: () async {
                final ok = await showDialog<bool>(
                  context: context,
                  builder: (ctx) => AlertDialog(
                    backgroundColor: kcSurf,
                    title: const Text('التراجع عن التعديلات'),
                    content: const Text(
                        'سيعود كل ما غيّرته في هذه الشاشة إلى آخر نسخة محفوظة. هل أنت متأكد؟'),
                    actions: [
                      TextButton(
                          onPressed: () => Navigator.pop(ctx, false),
                          child: const Text('إلغاء')),
                      FilledButton(
                          onPressed: () => Navigator.pop(ctx, true),
                          child: const Text('تراجع')),
                    ],
                  ),
                );
                if (ok == true) {
                  setState(() {
                    r = widget.rules.copy();
                    dirty = false;
                  });
                }
              },
              child: const Text('تراجع'),
            ),
          ],
        ),
        // v20: شريط ثابت تحت «فيه تعديلات لسه متحفظتش • حفظ» — الحفظ لسه بإيدك
        bottomNavigationBar: !dirty
            ? null
            : SafeArea(
                child: Material(
                  color: kcAmber.withValues(alpha: 0.16),
                  child: Padding(
                    padding: const EdgeInsets.fromLTRB(16, 6, 12, 6),
                    child: Row(children: [
                      Icon(Icons.edit_note_rounded, color: kcAmber),
                      const SizedBox(width: 8),
                      const Expanded(
                        child: Text('فيه تعديلات لسه متحفظتش',
                            style: TextStyle(fontSize: 13.5, fontWeight: FontWeight.bold)),
                      ),
                      FilledButton.icon(
                        style: FilledButton.styleFrom(
                            backgroundColor: kcPri, foregroundColor: kcOnPri),
                        onPressed: () async {
                          await widget.onSave(r);
                          dirty = false;
                          if (context.mounted) Navigator.pop(context);
                        },
                        icon: const Icon(Icons.check_rounded),
                        label: const Text('حفظ القواعد',
                            style: TextStyle(fontWeight: FontWeight.bold)),
                      ),
                    ]),
                  ),
                ),
              ),
        body: Column(children: [
          // v20: تابات بعدد القواعد في كل نوع
          Padding(
            padding: const EdgeInsets.fromLTRB(12, 8, 12, 4),
            child: Row(children: [
              for (final g in [kTypeJoker, kTypeSup, kTypeGeneral])
                Expanded(
                  child: Padding(
                    padding: const EdgeInsets.symmetric(horizontal: 3),
                    child: ChoiceChip(
                      key: ValueKey('rules_tab_$g'),
                      showCheckmark: false,
                      selected: _groupTab == g,
                      selectedColor: ruleTargetColor(g).withValues(alpha: 0.25),
                      side: BorderSide(color: ruleTargetColor(g)),
                      label: SizedBox(
                        width: double.infinity,
                        child: Text('$g (${countOf(g)})',
                            textAlign: TextAlign.center,
                            style: TextStyle(
                                fontSize: 13.5,
                                fontWeight: FontWeight.bold,
                                color: _groupTab == g ? ruleTargetColor(g) : kcT70)),
                      ),
                      onSelected: (_) => setState(() => _groupTab = g),
                    ),
                  ),
                ),
            ]),
          ),
          Expanded(
            child: ListView(
          padding: const EdgeInsets.fromLTRB(16, 12, 16, 100),
          children: [
            Builder(builder: (_) {
              final team = [...widget.jokerNames, ...widget.peopleNames];
              final names = <String>{
                r.ajamiJoker, r.abisJoker, r.moharamJoker, r.montazaJoker,
                r.rotationLead, r.moharamBasic, r.saturdayAbisName,
                r.supAvoidJoker, r.supFollowJoker,
                ...r.ajamiChain, ...r.partners, ...r.companyJokers,
                for (final c in r.custom) ...c.allNames,
                for (final l in r.extraInstances.values)
                  for (final m in l) ...[
                    for (final k in const [
                      'rotationLead',
                      'moharamJoker',
                      'moharamBasic'
                    ])
                      '${m[k] ?? ''}',
                    ...((m['partners'] as List?) ?? const []).map((e) => '$e'),
                  ],
              };
              final missing = names
                  .where((n) =>
                      n.trim().isNotEmpty &&
                      !team.any((t) => samePerson(t, n)))
                  .toList();
              if (missing.isEmpty) return const SizedBox.shrink();
              return Container(
                padding: const EdgeInsets.all(12),
                margin: const EdgeInsets.only(bottom: 12),
                decoration: BoxDecoration(
                  color: kcRed.withOpacity(0.12),
                  borderRadius: BorderRadius.circular(12),
                  border: Border.all(color: kcRed),
                ),
                child: Text(
                  'أسماء في القواعد غير موجودة في الفريق (لن تعمل القواعد الخاصة بها): '
                  '${missing.join('، ')}. اختر الاسم الصحيح من القائمة.',
                  style: const TextStyle(fontSize: 12.5),
                ),
              );
            }),
            if (active.isEmpty && r.custom.isEmpty)
              Container(
                padding: const EdgeInsets.all(12),
                margin: const EdgeInsets.only(bottom: 12),
                decoration: BoxDecoration(
                  color: kcAmber.withOpacity(0.12),
                  borderRadius: BorderRadius.circular(12),
                  border: Border.all(color: kcAmber),
                ),
                child: const Text(
                  'مفيش قواعد خالص. اضغط «إنشاء جديد» واختار النوع '
                  '(جوكر ← شيت الجواكر، مشرف ← شيت المشرف، عام ← التيم كله). '
                  'أو رجّع نسخة احتياطية فيها قواعدك.',
                  style: TextStyle(fontSize: 12.5),
                ),
              )
            else
              Padding(
                padding: EdgeInsets.only(bottom: 10),
                child: Text(
                  'يسري التغيير على الأسابيع التي تُنشأ لاحقًا (أو عند الضغط على «تحديث ذكي»)، '
                  'ولا يؤثر على الأسابيع المحفوظة ولا على التعديلات اليدوية.',
                  style: TextStyle(fontSize: 12.5, color: kcT60),
                ),
              ),
            FilledButton.icon(
              onPressed: _createNew,
              icon: const Icon(Icons.add_rounded),
              label: const Text('إنشاء جديد'),
            ),
            const SizedBox(height: 12),
            // v9: القواعد متقسمة: جوكر / مشرف / عام — وكروت الجواكر مترتبة بالجوكر
            // v20: تاب واحد بس ظاهر (جوكر / مشرف / عام)
            ...groups[_groupTab]!,
            if (groups[_groupTab]!.isEmpty)
              Padding(
                padding: const EdgeInsets.symmetric(vertical: 24),
                child: Text('مفيش قواعد هنا لسه — اضغط «إنشاء جديد»',
                    textAlign: TextAlign.center,
                    style: TextStyle(fontSize: 13, color: kcT54)),
              ),
            const SizedBox(height: 8),
            if (_groupTab == kTypeGeneral) _unitsCard(),
          ],
        ),
          ),
        ]),
      ),
    );
  }

  /// v20: كروت مجموعة واحدة (جوكر / مشرف / عام) — نفس الترتيب والكروت زي الأول.
  List<Widget> _groupCards(String g, List<String> active) {
              Widget builtinCard(String k) => _card(
                    title: kBuiltinLabels[k] ?? k,
                    target: kBuiltinTarget[k] ?? kTypeGeneral,
                    hint: _hintFor(k),
                    complete: r.builtinComplete(k),
                    onDelete: (k == kBSupRoute && kSupervisorRuleBuiltIn)
                        ? null
                        : () => _removeBuiltin(k),
                    children: _editorFor(k),
                  );
              final cards = g == kTypeJoker
                  ? (r.custom.where((c) => c.type == kRuleJokerCard).toList()
                    ..sort((a, b) {
                      if (a.person.isEmpty != b.person.isEmpty) return a.person.isEmpty ? 1 : -1;
                      return shortName(a.person).compareTo(shortName(b.person));
                    }))
                  : <CustomRule>[];
              final mainB = active
                  .where((k) => kBuiltinTarget[k] == g && (g != kTypeJoker || k == kBRotation))
                  .toList();
              final otherB = active
                  .where((k) => g == kTypeJoker && kBuiltinTarget[k] == g && k != kBRotation)
                  .toList();
              final others = r.custom
                  .where((c) => c.type != kRuleJokerCard && customRuleTarget(c.type) == g)
                  .toList();
              final out = <Widget>[];
              final extraCards = <Widget>[];
              for (final k in kMultiBuiltins) {
                if (kBuiltinTarget[k] != g) continue;
                final lst = r.extraInstances[k] ?? const <Map<String, dynamic>>[];
                for (var i = 0; i < lst.length; i++) {
                  final inst = lst[i];
                  extraCards.add(_keyed(
                      'x|$k|$i',
                      _card(
                        title: '${kBuiltinLabels[k] ?? k} (${i + 2})',
                        target: g,
                        hint: _hintFor(k),
                        complete: true,
                        onDelete: () async {
                          if (!await _confirmDelete(kBuiltinLabels[k] ?? k)) return;
                          final before = r.copy();
                          _set(() => r.extraInstances[k]?.remove(inst));
                          _undoSnack('اتمسحت: ${kBuiltinLabels[k] ?? k} — متنساش «حفظ القواعد»', before);
                        },
                        children: _instEditor(k, inst),
                      )));
                }
              }
              if (cards.isEmpty && mainB.isEmpty && otherB.isEmpty && others.isEmpty && extraCards.isEmpty) return out;
              out.add(_groupHeader(
                  g,
                  g == kTypeJoker
                      ? 'الجواكر بيروحوا فين'
                      : g == kTypeSup
                          ? 'شيت المشرف'
                          : 'العدد والتنبيهات للتيم كله'));
              out.addAll(cards.map((c) => _keyed('jc|${c.id}', _jokerCard(c))));
              out.addAll(mainB.map((b) => _keyed('b|$b', builtinCard(b))));
              out.addAll(extraCards);
              if (otherB.isNotEmpty || others.isNotEmpty) {
                if (g == kTypeJoker) {
                  out.add(Padding(
                    padding: EdgeInsets.only(bottom: 6),
                    child: Text('حالات خاصة:',
                        style: TextStyle(fontSize: 12.5, color: kcT54)),
                  ));
                }
                out.addAll(otherB.map((b) => _keyed('b|$b', builtinCard(b))));
                out.addAll(others.map((c) => _keyed('cr|${c.id}', _customCard(c))));
              }
              return out;
  }
}

// ==================== v7: شاشة «الإعدادات» ====================

/// نقل اسم وحدة في كل حاجة: التيم، السجلات، الجداول الأسبوعية، القواعد، والإعدادات.
/// بيرجع عدد الحاجات اللي اتغيرت.
int renameUnitEverywhere({
  required String oldName,
  required String newName,
  required TeamRules rules,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required Map<String, List<SupervisorMove>> weeklySupervisors,
}) {
  var n = rules.renameUnit(oldName, newName);
  String f(String v) {
    final x = renameUnitIn(v, oldName, newName);
    if (x != v) n++;
    return x;
  }

  for (final e in employees) {
    e.unit = f(e.unit);
  }
  for (final r in records) {
    r.unit = f(r.unit);
  }
  for (final wk in weeklyJokers.values) {
    for (final day in wk.values) {
      for (final k in day.keys.toList()) {
        day[k] = f(day[k] ?? '');
      }
    }
  }
  for (final list in weeklySupervisors.values) {
    for (final m in list) {
      m.unit = f(m.unit);
    }
  }
  return n;
}

/// مين بيستخدم الوحدة دي (عشان ماتتمسحش وهي مستخدمة).
List<String> unitUsage(String unit, TeamRules rules, List<Employee> employees) {
  final out = <String>[];
  final nu = normalizeAr(unit);
  bool uses(String v) => renameUnitIn(v, unit, '\u0001') != v;
  for (final e in employees) {
    if (uses(e.unit)) out.add('${shortName(e.name)} (${e.role})');
  }
  final c = rules.copy();
  c.units.removeWhere((x) => normalizeAr(x) == nu);
  c.settings.unitOrder.clear();
  c.headcount.removeWhere((k, _) => normalizeAr(k) == nu);
  c.unitSheetNames.removeWhere((k, _) => normalizeAr(k) == nu);
  c.mp.outsiders.clear();
  c.mp.deleted.clear();
  final inRules = c.renameUnit(unit, '\u0001');
  if (inRules > 0) out.add('قواعد التوزيع ($inRules مكان)');
  for (final o in rules.mp.outsiders.where((o) => o.untilIso.isEmpty)) {
    if (uses(o.unit)) out.add('${o.name} (من برّه التيم)');
  }
  return out;
}

class _Sec extends StatelessWidget {
  final IconData icon;
  final String title;
  final String? sub;
  final List<Widget> children;
  const _Sec(this.icon, this.title, this.children, {this.sub});

  @override
  Widget build(BuildContext context) => Card(
        color: kcSurf,
        margin: const EdgeInsets.fromLTRB(12, 6, 12, 6),
        child: ExpansionTile(
          leading: Icon(icon, color: kcPri),
          title: Text(title, style: const TextStyle(fontWeight: FontWeight.bold)),
          subtitle: sub == null
              ? null
              : Text(sub!, style: TextStyle(fontSize: 12.5, color: kcT54)),
          childrenPadding: const EdgeInsets.fromLTRB(8, 0, 8, 8),
          children: children,
        ),
      );
}

const String kSheetNote = 'لو غيّرتها شكل شيت الشركة هيتغير عن القالب';
const List<String> kSheetDayNames = ['السبت', 'الأحد', 'الاتنين', 'التلات', 'الأربع', 'الخميس', 'الجمعة'];

String sheetDaysLabel(AppSettings s) {
  if (s.sheetDaysDefault) return '٦ أيام: السبت ← الخميس (زي القالب)';
  return s.daysInSheet.map((d) => kSheetDayNames[d]).join('، ');
}

String colsLabel(Map<String, int> m, Map<String, int> def) {
  final same = def.keys.every((k) => m[k] == def[k]);
  final parts = (def.keys.toList()..sort((a, b) => m[a]!.compareTo(m[b]!)))
      .map((k) => '${colIndexToLetters(m[k]!)}: ${kColLabels[k]}')
      .join(' • ');
  return same ? 'زي قالب الشركة ($parts)' : parts;
}

/// تعديل أماكن الأعمدة: كل حاجة في عمود (A, B, …) ومينفعش عمودين في نفس المكان.
Future<Map<String, int>?> editColsDialog(BuildContext context, String title,
    Map<String, int> cur, Map<String, int> def, {Set<int> reserved = const {}}) {
  final m = Map<String, int>.from(cur);
  return showDialog<Map<String, int>>(
    context: context,
    builder: (ctx) => StatefulBuilder(builder: (ctx, setD) {
      final dup = m.values.toSet().length != m.length;
      final clash = m.values.any(reserved.contains);
      return AlertDialog(
        backgroundColor: kcSurf,
        title: Text(title, style: const TextStyle(fontSize: 15)),
        content: SingleChildScrollView(
          child: Column(mainAxisSize: MainAxisSize.min, children: [
            for (final k in def.keys)
              ListTile(
                dense: true,
                contentPadding: EdgeInsets.zero,
                title: Text(kColLabels[k] ?? k, style: const TextStyle(fontSize: 13)),
                trailing: Row(mainAxisSize: MainAxisSize.min, children: [
                  IconButton(
                      visualDensity: VisualDensity.standard,
                      icon: const Icon(Icons.remove_circle_outline_rounded),
                      onPressed: m[k]! > 1 ? () => setD(() => m[k] = m[k]! - 1) : null),
                  SizedBox(
                      width: 30,
                      child: Text(colIndexToLetters(m[k]!),
                          textAlign: TextAlign.center,
                          style: const TextStyle(fontWeight: FontWeight.bold))),
                  IconButton(
                      visualDensity: VisualDensity.standard,
                      icon: const Icon(Icons.add_circle_outline_rounded),
                      onPressed: m[k]! < 30 ? () => setD(() => m[k] = m[k]! + 1) : null),
                ]),
              ),
            if (dup)
              Text('في عمودين في نفس المكان', style: TextStyle(color: kcRed, fontSize: 12.5)),
            if (clash)
              Text('العمود ده بتاع الأعداد (من «قواعد ManPower»)',
                  style: TextStyle(color: kcRed, fontSize: 12.5)),
            Text(kSheetNote, style: TextStyle(fontSize: 12.5, color: kcAmberA)),
          ]),
        ),
        actions: [
          TextButton(
              onPressed: () => setD(() => m
                ..clear()
                ..addAll(def)),
              child: const Text('زي القالب')),
          TextButton(onPressed: () => Navigator.pop(ctx), child: const Text('إلغاء')),
          FilledButton(
              onPressed: dup || clash ? null : () => Navigator.pop(ctx, m),
              child: const Text('حفظ')),
        ],
      );
    }),
  );
}

/// سطر معلومة بس (v8: مفيش حاجة مقفولة — ده للعرض زي رقم الإصدار).
Widget fixedTile(String title, String value) => ListTile(
      dense: true,
      leading: Icon(Icons.info_outline_rounded, size: 18, color: kcT38),
      title: Text(title, style: const TextStyle(fontSize: 13)),
      subtitle: Text(value, style: TextStyle(fontSize: 12.5, color: kcT54)),
    );

Future<String?> pickOption(BuildContext context, String title,
    Map<String, String> options, String current) {
  return showDialog<String>(
    context: context,
    builder: (ctx) => SimpleDialog(
      backgroundColor: kcSurf,
      title: Text(title, style: const TextStyle(fontSize: 15)),
      children: options.entries
          .map((e) => SimpleDialogOption(
                onPressed: () => Navigator.pop(ctx, e.key),
                child: Row(children: [
                  Icon(
                      e.key == current
                          ? Icons.radio_button_checked_rounded
                          : Icons.radio_button_off_rounded,
                      size: 18,
                      color: kcPri),
                  const SizedBox(width: 8),
                  Expanded(child: Text(e.value)),
                ]),
              ))
          .toList(),
    ),
  );
}

Future<String?> askTextDialog(BuildContext context, String title,
    {String initial = '', String hint = '', TextInputType? keyboard}) async {
  final ctrl = TextEditingController(text: initial);
  final res = await showDialog<String>(
    context: context,
    builder: (ctx) => AlertDialog(
      backgroundColor: kcSurf,
      title: Text(title, style: const TextStyle(fontSize: 15)),
      content: TextField(
        controller: ctrl,
        autofocus: true,
        keyboardType: keyboard,
        decoration: InputDecoration(
            hintText: hint, border: const OutlineInputBorder(), isDense: true),
        onSubmitted: (v) => Navigator.pop(ctx, v),
      ),
      actions: [
        TextButton(onPressed: () => Navigator.pop(ctx), child: const Text('إلغاء')),
        FilledButton(
            onPressed: () => Navigator.pop(ctx, ctrl.text), child: const Text('تمام')),
      ],
    ),
  );
  return res?.trim();
}

/// سطر رقم بـ − و +.
class NumTile extends StatelessWidget {
  final String title;
  final String? sub;
  final int value;
  final int min;
  final int max;
  final ValueChanged<int> onChanged;
  const NumTile(
      {super.key,
      required this.title,
      this.sub,
      required this.value,
      required this.min,
      required this.max,
      required this.onChanged});

  @override
  Widget build(BuildContext context) => ListTile(
        dense: true,
        title: Text(title, style: const TextStyle(fontSize: 13)),
        subtitle: sub == null
            ? null
            : Text(sub!, style: TextStyle(fontSize: 12.5, color: kcT54)),
        trailing: Row(mainAxisSize: MainAxisSize.min, children: [
          IconButton(
              visualDensity: VisualDensity.standard,
              icon: const Icon(Icons.remove_circle_outline_rounded),
              onPressed: value > min ? () => onChanged(value - 1) : null),
          SizedBox(
              width: 30,
              child: Text('$value',
                  textAlign: TextAlign.center,
                  style: const TextStyle(fontWeight: FontWeight.bold))),
          IconButton(
              visualDensity: VisualDensity.standard,
              icon: const Icon(Icons.add_circle_outline_rounded),
              onPressed: value < max ? () => onChanged(value + 1) : null),
        ]),
      );
}

class SettingsScreen extends StatefulWidget {
  final List<Employee> employees;
  final List<DailyRecord> records;
  final Future<void> Function() onChanged;
  final Future<void> Function() onOpenRules;
  final Future<void> Function() onOpenYearBalances;
  final Future<void> Function() onBackup;
  final Future<void> Function() onRestore;
  final Future<int> Function(String oldName, String newName) onRenameUnit;

  const SettingsScreen({
    super.key,
    required this.employees,
    required this.records,
    required this.onChanged,
    required this.onOpenRules,
    required this.onOpenYearBalances,
    required this.onBackup,
    required this.onRestore,
    required this.onRenameUnit,
  });

  @override
  State<SettingsScreen> createState() => _SettingsScreenState();
}

class _SettingsScreenState extends State<SettingsScreen> {
  bool popupOff = false;
  BackupHealth? _health;

  void _loadHealth() {
    readBackupHealth().then((h) {
      if (mounted) setState(() => _health = h);
    });
  }

  @override
  void initState() {
    super.initState();
    _loadHealth();
    SharedPreferences.getInstance().then((p) {
      if (mounted) setState(() => popupOff = p.getBool('a2r_leave_popup_off') == true);
    });
  }

  AppSettings get s => currentRules.settings;

  Future<void> _save(VoidCallback f) async {
    setState(f);
    await widget.onChanged();
    if (mounted) setState(() {});
  }

  Widget _nameTile(String title, String value, ValueChanged<String> set, {String? sub}) =>
      ListTile(
        dense: true,
        title: Text(title, style: const TextStyle(fontSize: 13)),
        subtitle: Text(sub == null ? kNameModes[value]! : '${kNameModes[value]!} • $sub',
            style: TextStyle(fontSize: 12.5, color: kcT54)),
        trailing: const Icon(Icons.chevron_left_rounded),
        onTap: () async {
          final v = await pickOption(context, title, kNameModes, value);
          if (v != null) await _save(() => set(v));
        },
      );

  Future<void> _push(Widget w) async {
    await Navigator.of(context).push(MaterialPageRoute(builder: (_) => w));
    if (mounted) setState(() {});
  }

  // v8: كل حاجة في الشيتات بتتعدل + ملحوظة إن ده بيغيّر شكل شيت الشركة
  Widget _sheetTile(String title, String value, VoidCallback onTap) => ListTile(
        dense: true,
        title: Text(title, style: const TextStyle(fontSize: 13)),
        subtitle: Text('$value\n$kSheetNote',
            style: TextStyle(fontSize: 12.5, color: kcT54)),
        isThreeLine: true,
        trailing: const Icon(Icons.chevron_left_rounded),
        onTap: onTap,
      );

  Future<void> _editCols(String title, Map<String, int> cur, Map<String, int> def,
      void Function(Map<String, int>) set) async {
    final m = await editColsDialog(context, title, cur, def);
    if (m != null) await _save(() => set(m));
  }

  Future<void> _pickDays() async {
    final sel = s.daysInSheet.toSet();
    final ok = await showDialog<bool>(
      context: context,
      builder: (ctx) => StatefulBuilder(
        builder: (ctx, setD) => AlertDialog(
          backgroundColor: kcSurf,
          title: const Text('أيام الشيت', style: TextStyle(fontSize: 15)),
          content: Column(mainAxisSize: MainAxisSize.min, children: [
            for (var d = 0; d < 7; d++)
              CheckboxListTile(
                dense: true,
                value: sel.contains(d),
                title: Text(kSheetDayNames[d]),
                subtitle: d == 6
                    ? Text('الجمعة مفيهاش توزيع — الخانات هتطلع فاضية',
                        style: TextStyle(fontSize: 12.5, color: kcT54))
                    : null,
                onChanged: (v) => setD(() => v == true ? sel.add(d) : sel.remove(d)),
              ),
            Text(kSheetNote, style: TextStyle(fontSize: 12.5, color: kcAmberA)),
          ]),
          actions: [
            TextButton(onPressed: () => Navigator.pop(ctx, false), child: const Text('إلغاء')),
            FilledButton(
                onPressed: sel.isEmpty ? null : () => Navigator.pop(ctx, true),
                child: const Text('تمام')),
          ],
        ),
      ),
    );
    if (ok == true) await _save(() => s.sheetDays = (sel.toList()..sort()));
  }

  @override
  Widget build(BuildContext context) {
    final units = orderedUnits(allUnitOptions(currentRules, widget.employees));
    final (pf, pt) = periodContaining(DateTime.now());
    return Scaffold(
      appBar: AppBar(title: const Text('الإعدادات')),
      body: ListView(
        padding: const EdgeInsets.only(top: 6, bottom: 30),
        children: [
          _Sec(Icons.tune_rounded, 'عام', sub: 'الأسبوع والأسماء والتنبيهات', [
            ListTile(
              dense: true,
              title: const Text('تاب الأسبوع بيفتح على', style: TextStyle(fontSize: 13)),
              subtitle: Text(s.weekOpens == 'current' ? 'الأسبوع الحالي' : 'الأسبوع الجاي',
                  style: TextStyle(fontSize: 12.5, color: kcT54)),
              trailing: const Icon(Icons.chevron_left_rounded),
              onTap: () async {
                final v = await pickOption(context, 'تاب الأسبوع بيفتح على',
                    const {'next': 'الأسبوع الجاي', 'current': 'الأسبوع الحالي'}, s.weekOpens);
                if (v != null) await _save(() => s.weekOpens = v);
              },
            ),
            _nameTile('شكل الاسم في التطبيق', s.nameApp, (v) => s.nameApp = v,
                sub: 'العرض بس — المطابقة بين الأسماء زي ما هي'),
            SwitchListTile(
              dense: true,
              value: !popupOff,
              title: const Text('«مين إجازة النهارده» أول ما تفتح', style: TextStyle(fontSize: 13)),
              onChanged: (v) async {
                final p = await SharedPreferences.getInstance();
                await p.setBool('a2r_leave_popup_off', !v);
                await p.remove('a2r_leave_popup_day');
                setState(() => popupOff = !v);
              },
            ),
          ]),
          _Sec(Icons.palette_rounded, 'المظهر',
              sub: '${kThemeModes[TeamTheme.mode]} • ${TeamTheme.p.name}',
              const [ThemePicker()]),
          _Sec(Icons.apartment_rounded, 'الوحدات', sub: '${units.length} وحدة', [
            ListTile(
              dense: true,
              leading: const Icon(Icons.swap_vert_rounded),
              title: const Text('ترتيب وتعديل الوحدات', style: TextStyle(fontSize: 13)),
              subtitle: Text('سحب للترتيب، تغيير الاسم، الاسم في ManPower، مسح، إضافة',
                  style: TextStyle(fontSize: 12.5, color: kcT54)),
              trailing: const Icon(Icons.chevron_left_rounded),
              onTap: () => _push(UnitsScreen(
                employees: widget.employees,
                onChanged: widget.onChanged,
                onRename: widget.onRenameUnit,
              )),
            ),
          ]),
          _Sec(Icons.event_available_rounded, 'الأرصدة والإجازات', [
            NumTile(
                title: 'رصيد الاعتيادي لأي موظف جديد',
                sub: 'وقالب Excel للتيم بياخد نفس الرقم',
                value: s.defAnnual,
                min: 0,
                max: 60,
                onChanged: (v) => _save(() => s.defAnnual = v)),
            NumTile(
                title: 'رصيد العارضة لأي موظف جديد',
                value: s.defCasual,
                min: 0,
                max: 60,
                onChanged: (v) => _save(() => s.defCasual = v)),
            NumTile(
                title: 'تنبيه «رصيد قليل» لما يفضل',
                sub: 'يوم أو أقل (المشرف مش بيتحسب)',
                value: s.lowLeft,
                min: 0,
                max: 15,
                onChanged: (v) => _save(() => s.lowLeft = v)),
            SwitchListTile(
              dense: true,
              value: s.overWarn,
              title: const Text('تنبيه لما حد يعدّي رصيده', style: TextStyle(fontSize: 13)),
              onChanged: (v) => _save(() => s.overWarn = v),
            ),
            ListTile(
              dense: true,
              leading: const Icon(Icons.calendar_month_rounded),
              title: const Text('رصيد كل سنة + تقرير Excel', style: TextStyle(fontSize: 13)),
              trailing: const Icon(Icons.chevron_left_rounded),
              onTap: () async {
                await widget.onOpenYearBalances();
                if (mounted) setState(() {});
              },
            ),
            SwitchListTile(
              dense: true,
              value: s.manualDeduct,
              title: const Text('الإجازات اليدوية (من «إضافات الشهر») بتتخصم من رصيد السنة',
                  style: TextStyle(fontSize: 13)),
              subtitle: Text('لو قفلتها: بتطلع في ManPower بس ومبتتخصمش من الرصيد',
                  style: TextStyle(fontSize: 12.5, color: kcT54)),
              onChanged: (v) => _save(() => s.manualDeduct = v),
            ),
          ]),
          _Sec(Icons.assessment_rounded, 'إعدادات تقفيل الشهر (ManPower)',
              sub: 'الفترة الحالية ${formatDateIso(pf)} ← ${formatDateIso(pt)}', [
            ListTile(
              dense: true,
              leading: const Icon(Icons.settings_rounded),
              title: const Text('فتح إعدادات ManPower', style: TextStyle(fontSize: 13)),
              subtitle: Text('الفترة، التذكير، الاسم، المحافظة، الملف، القالب، القواعد، الترتيب، اللي من برّه',
                  style: TextStyle(fontSize: 12.5, color: kcT54)),
              trailing: const Icon(Icons.chevron_left_rounded),
              onTap: () => _push(ManPowerSettingsScreen(
                  employees: widget.employees, onChanged: widget.onChanged)),
            ),
          ]),
          _Sec(Icons.calendar_view_week_rounded, 'الشيتات الأسبوعية', [
            _nameTile('الاسم في شيت الجواكر (الشركة)', s.nameCompany, (v) => s.nameCompany = v),
            _nameTile('الاسم في شيت المشرف', s.nameSup, (v) => s.nameSup = v),
            _nameTile('الاسم في جدول الجواكر (التشغيل)', s.nameOps, (v) => s.nameOps = v),
            NumTile(
                title: 'عدد جواكر شيت الشركة',
                sub: '${s.companyJokerCount == 4 ? 'الافتراضي ٤ زي القالب' : 'الافتراضي ٤ — أكتر من ٤ بيزوّد أعمدة بنفس الشكل'}\n$kSheetNote',
                value: s.companyJokerCount,
                min: 1,
                max: 12,
                onChanged: (v) => _save(() => s.companyJokerCount = v)),
            _sheetTile('أيام الشيت', sheetDaysLabel(s), _pickDays),
            _sheetTile('شكل التاريخ', sheetDate(DateTime(2026, 11, 27), s), () async {
              final v = await pickOption(context, 'شكل التاريخ', kDateFmts, s.dateFmt);
              if (v != null) await _save(() => s.dateFmt = v);
            }),
            _sheetTile('أماكن الأعمدة — شيت الجواكر', colsLabel(s.jokCols, kDefaultJokCols),
                () => _editCols('أعمدة شيت الجواكر', s.jokCols, kDefaultJokCols, (m) => s.jokCols = m)),
            _sheetTile('أماكن الأعمدة — شيت المشرف', colsLabel(s.supCols, kDefaultSupCols),
                () => _editCols('أعمدة شيت المشرف', s.supCols, kDefaultSupCols, (m) => s.supCols = m)),
            _sheetTile('كتابة التغطية', 'الوحدة ${s.covWord}'.trim(), () async {
              final t = await askTextDialog(context, 'كلمة التغطية بعد اسم الوحدة',
                  initial: s.covWord, hint: kDefaultCovWord);
              if (t == null) return;
              await _save(() => s.covWord = t);
            }),
            _sheetTile('كتابة الإجازة', s.leaveWord, () async {
              final t = await askTextDialog(context, 'كلمة الإجازة في الشيت',
                  initial: s.leaveWord, hint: kDefaultLeaveWord);
              if (t == null) return;
              await _save(() => s.leaveWord = t.isEmpty ? kDefaultLeaveWord : t);
            }),
            ListTile(
              dense: true,
              leading: const Icon(Icons.restart_alt_rounded),
              title: const Text('رجّع شكل الشيتات زي قالب الشركة', style: TextStyle(fontSize: 13)),
              onTap: () => _save(() {
                s.companyJokerCount = 4;
                s.sheetDays = List<int>.from(kDefaultSheetDays);
                s.dateFmt = 'default';
                s.jokCols = Map<String, int>.from(kDefaultJokCols);
                s.supCols = Map<String, int>.from(kDefaultSupCols);
                s.covWord = kDefaultCovWord;
                s.leaveWord = kDefaultLeaveWord;
              }),
            ),
          ]),
          _Sec(Icons.rule_rounded, 'قواعد التوزيع', [
            ListTile(
              dense: true,
              leading: const Icon(Icons.rule_rounded),
              title: const Text('فتح قواعد التوزيع', style: TextStyle(fontSize: 13)),
              trailing: const Icon(Icons.chevron_left_rounded),
              onTap: () async {
                await widget.onOpenRules();
                if (mounted) setState(() {});
              },
            ),
          ]),
          _Sec(Icons.backup_rounded, 'النسخ الاحتياطي',
              sub: _health == null ? null : backupHealthLabel(_health!, DateTime.now()), [
            // v20: آخر نسخة + عددها — عشان تعرف إن النسخ شغالة
            ListTile(
              dense: true,
              leading: Icon(
                  autoBackupBlocked ? Icons.warning_amber_rounded : Icons.verified_rounded,
                  size: 20,
                  color: autoBackupBlocked ? kcRed : kcOk),
              title: Text(
                  _health == null ? '…' : backupHealthLabel(_health!, DateTime.now()),
                  style: const TextStyle(fontSize: 13, fontWeight: FontWeight.bold)),
              subtitle: Text(
                  autoBackupBlocked
                      ? 'النسخة التلقائية واقفة: بيانات التطبيق متقريتش صح — رجّع نسخة'
                      : 'كل يوم نسخة (آخر ${s.keepAuto} يوم) + نسخة لكل أسبوع (٨ أسابيع) + نسخة لكل شهر (١٢ شهر)',
                  style: TextStyle(fontSize: 12.5, color: autoBackupBlocked ? kcRed : kcT54)),
            ),
            NumTile(
                title: 'عدد النسخ التلقائية اللي بتتحفظ',
                sub: 'الأقدم بيتمسح لوحده',
                value: s.keepAuto,
                min: 3,
                max: 60,
                onChanged: (v) => _save(() => s.keepAuto = v)),
            ListTile(
              dense: true,
              leading: const Icon(Icons.backup_rounded),
              title: const Text('حفظ نسخة احتياطية دلوقتي', style: TextStyle(fontSize: 13)),
              onTap: () async {
                await widget.onBackup();
                _loadHealth();
              },
            ),
            ListTile(
              dense: true,
              leading: const Icon(Icons.restore_rounded),
              title: const Text('استعادة نسخة احتياطية', style: TextStyle(fontSize: 13)),
              onTap: () async {
                await widget.onRestore();
                if (mounted) setState(() {});
              },
            ),
            fixedTile('بيدوّر على النسخ في',
                'فولدر A2R Team، Download، Documents، مستندات واتساب (كل الحسابات + بيزنس)'),
          ]),
          // v20: الإصدار والتحديث بقوا هنا بدل عنوان الشاشات
          _Sec(Icons.info_outline_rounded, 'عن التطبيق', sub: 'الإصدار $kAppVersion', [
            fixedTile('الإصدار', kAppVersion),
            ListTile(
              dense: true,
              leading: Icon(Icons.system_update_rounded, size: 18, color: kcT38),
              title: const Text('دوّر على تحديث', style: TextStyle(fontSize: 13)),
              trailing: const Icon(Icons.chevron_left_rounded),
              onTap: () => updManualCheck(context),
            ),
          ]),
        ],
      ),
    );
  }
}

// ==================== v7: شاشة الوحدات ====================

class UnitsScreen extends StatefulWidget {
  final List<Employee> employees;
  final Future<void> Function() onChanged;
  final Future<int> Function(String oldName, String newName) onRename;
  const UnitsScreen(
      {super.key, required this.employees, required this.onChanged, required this.onRename});

  @override
  State<UnitsScreen> createState() => _UnitsScreenState();
}

class _UnitsScreenState extends State<UnitsScreen> {
  TeamRules get r => currentRules;

  List<String> get _units => orderedUnits(allUnitOptions(r, widget.employees), r);

  Future<void> _save() async {
    await widget.onChanged();
    if (mounted) setState(() {});
  }

  void _snack(String t) {
    final m = ScaffoldMessenger.of(context);
    m.hideCurrentSnackBar();
    m.showSnackBar(SnackBar(
        content: Text(t), duration: const Duration(seconds: 4), persist: false));
  }

  bool _exists(String name, {String? except}) => _units.any((u) =>
      normalizeAr(u) == normalizeAr(name) &&
      (except == null || normalizeAr(u) != normalizeAr(except)));

  Future<void> _add() async {
    final t = await askTextDialog(context, 'وحدة جديدة', hint: 'اسم الوحدة');
    if (t == null || t.isEmpty) return;
    if (_exists(t)) return _snack('الوحدة دي موجودة');
    r.units.add(t);
    if (r.settings.unitOrder.isNotEmpty) r.settings.unitOrder.add(t);
    await _save();
  }

  Future<void> _rename(String u) async {
    final t = await askTextDialog(context, 'اسم الوحدة في التطبيق', initial: u);
    if (t == null || t.isEmpty || t == u) return;
    if (_exists(t, except: u)) return _snack('فيه وحدة تانية بنفس الاسم');
    if (!mounted) return;
    final ok = await showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: const Text('تغيير اسم الوحدة'),
        content: Text('«$u» ← «$t»\n\nالاسم هيتغير في التيم والسجلات والجداول الأسبوعية '
            'المحفوظة وكل القواعد والإعدادات.'),
        actions: [
          TextButton(onPressed: () => Navigator.pop(ctx, false), child: const Text('لا')),
          FilledButton(onPressed: () => Navigator.pop(ctx, true), child: const Text('غيّر')),
        ],
      ),
    );
    if (ok != true) return;
    final n = await widget.onRename(u, t);
    if (mounted) setState(() {});
    _snack('اتغير الاسم ($n مكان)');
  }

  Future<void> _mpName(String u) async {
    final cur = r.unitSheetNames.entries
        .firstWhere((e) => normalizeAr(e.key) == normalizeAr(u),
            orElse: () => const MapEntry('', ''))
        .value;
    final t = await askTextDialog(context, 'اسم «$u» في شيت ManPower',
        initial: cur, hint: 'فاضي = ${fullUnitNameForManPower(u)}');
    if (t == null) return;
    r.unitSheetNames.removeWhere((k, _) => normalizeAr(k) == normalizeAr(u));
    if (t.isNotEmpty) r.unitSheetNames[u] = t;
    await _save();
  }

  Future<void> _delete(String u) async {
    final used = unitUsage(u, r, widget.employees);
    if (used.isNotEmpty) {
      await showDialog<void>(
        context: context,
        builder: (ctx) => AlertDialog(
          backgroundColor: kcSurf,
          title: Text('«$u» مستخدمة'),
          content: Text('مينفعش تتمسح وهي مستخدمة في:\n\n• ${used.join('\n• ')}\n\n'
              'غيّر وحدتهم أو القواعد الأول.'),
          actions: [
            FilledButton(onPressed: () => Navigator.pop(ctx), child: const Text('تمام')),
          ],
        ),
      );
      return;
    }
    final nu = normalizeAr(u);
    r.units.removeWhere((x) => normalizeAr(x) == nu);
    r.settings.unitOrder.removeWhere((x) => normalizeAr(x) == nu);
    r.headcount.removeWhere((k, _) => normalizeAr(k) == nu);
    r.unitSheetNames.removeWhere((k, _) => normalizeAr(k) == nu);
    await _save();
    _snack('اتمسحت «$u»');
  }

  @override
  Widget build(BuildContext context) {
    final units = _units;
    return Scaffold(
      appBar: AppBar(title: const Text('الوحدات')),
      floatingActionButton: FloatingActionButton.extended(
        onPressed: _add,
        backgroundColor: kcPri,
        foregroundColor: kcOnPri,
        icon: const Icon(Icons.add_rounded),
        label: const Text('وحدة جديدة'),
      ),
      body: Column(children: [
        // v8: المحافظة اتنقلت هنا من شاشة القواعد (كانت متكررة)
        ListTile(
          dense: true,
          leading: const Icon(Icons.location_city_rounded),
          title: const Text('المحافظة (بتتكتب في الشيتات)', style: TextStyle(fontSize: 13)),
          subtitle: Text(
              r.gov.isEmpty
                  ? 'فاضية = اللي أغلب التيم فيها (${teamGov(widget.employees).isEmpty ? '—' : teamGov(widget.employees)})'
                  : r.gov,
              style: TextStyle(fontSize: 12.5, color: kcT54)),
          trailing: const Icon(Icons.edit_rounded, size: 18),
          onTap: () async {
            final t = await askTextDialog(context, 'المحافظة', initial: r.gov);
            if (t == null) return;
            r.gov = t;
            await _save();
          },
        ),
        ListTile(
          dense: true,
          leading: const Icon(Icons.text_fields_rounded),
          title: const Text('البادئة في ManPower', style: TextStyle(fontSize: 13)),
          subtitle: Text(
              r.settings.mpPrefix.isEmpty
                  ? 'من غير بادئة (اسم الوحدة زي ما هو)'
                  : '«${r.settings.mpPrefix}» + اسم الوحدة (لو مالهاش اسم في ManPower)',
              style: TextStyle(fontSize: 12.5, color: kcT54)),
          trailing: const Icon(Icons.edit_rounded, size: 18),
          onTap: () async {
            final t = await askTextDialog(context, 'البادئة في ManPower',
                initial: r.settings.mpPrefix, hint: 'فاضي = من غير بادئة');
            if (t == null) return;
            r.settings.mpPrefix = t;
            await _save();
          },
        ),
        Padding(
          padding: EdgeInsets.fromLTRB(16, 0, 16, 6),
          child: Text(
              'اسحب ≡ للترتيب — الترتيب ده للشاشات والقوايم بس، الشيتات ماتتغيرش.',
              style: TextStyle(fontSize: 12.5, color: kcT54)),
        ),
        Expanded(
          child: ReorderableListView.builder(
            buildDefaultDragHandles: false,
            padding: const EdgeInsets.fromLTRB(12, 0, 12, 90),
            itemCount: units.length,
            onReorder: (a, b) async {
              final l = List<String>.from(units);
              if (b > a) b--;
              l.insert(b, l.removeAt(a));
              r.settings.unitOrder = l;
              await _save();
            },
            itemBuilder: (_, i) {
              final u = units[i];
              final people = widget.employees
                  .where((e) => renameUnitIn(e.unit, u, '\u0001') != e.unit)
                  .length;
              return Card(
                key: ValueKey('u_$u'),
                color: kcSurf,
                margin: const EdgeInsets.only(bottom: 6),
                child: ListTile(
                  leading: ReorderableDragStartListener(
                      index: i,
                      child: Icon(Icons.drag_handle_rounded, color: kcT54)),
                  title: Text(u, style: const TextStyle(fontWeight: FontWeight.bold)),
                  subtitle: Text('ManPower: ${fullUnitNameForManPower(u)} • $people فرد',
                      style: TextStyle(fontSize: 12.5, color: kcT60)),
                  trailing: PopupMenuButton<String>(
                    onSelected: (v) {
                      if (v == 'rn') _rename(u);
                      if (v == 'mp') _mpName(u);
                      if (v == 'del') _delete(u);
                    },
                    itemBuilder: (_) => const [
                      PopupMenuItem(value: 'rn', child: Text('تغيير الاسم في التطبيق')),
                      PopupMenuItem(value: 'mp', child: Text('الاسم في ManPower')),
                      PopupMenuItem(value: 'del', child: Text('مسح')),
                    ],
                  ),
                ),
              );
            },
          ),
        ),
      ]),
    );
  }
}

// ==================== v7: إعدادات تقفيل الشهر (ManPower) ====================

const List<String> kAllRoles = ['أساسي', 'جوكر', kRoleTempJoker, 'مشرف'];

class ManPowerSettingsScreen extends StatefulWidget {
  final List<Employee> employees;
  final Future<void> Function() onChanged;
  const ManPowerSettingsScreen({super.key, required this.employees, required this.onChanged});

  @override
  State<ManPowerSettingsScreen> createState() => _ManPowerSettingsScreenState();
}

class _ManPowerSettingsScreenState extends State<ManPowerSettingsScreen> {
  AppSettings get s => currentRules.settings;
  bool customTpl = false;

  @override
  void initState() {
    super.initState();
    _checkTpl();
  }

  Future<void> _checkTpl() async {
    try {
      final dir = await getA2RDirectory(requestPermissions: false);
      final f = File('${dir.path}/Templates/ManPower.xlsx');
      final asset = await rootBundle.load('assets/manpower.xlsx');
      final same = await f.exists() && (await f.length()) == asset.lengthInBytes;
      if (mounted) setState(() => customTpl = !same && f.existsSync());
    } catch (_) {}
  }

  Future<void> _save(VoidCallback f) async {
    setState(f);
    await widget.onChanged();
    if (mounted) setState(() {});
  }

  void _snack(String t, {bool err = false}) {
    final m = ScaffoldMessenger.of(context);
    m.hideCurrentSnackBar();
    m.showSnackBar(SnackBar(
        content: Text(t),
        backgroundColor: err ? kcRed : null,
        duration: const Duration(seconds: 4),
        persist: false));
  }

  Future<void> _replaceTemplate() async {
    final files = await listXlsxFiles();
    if (!mounted) return;
    if (files.isEmpty) return _snack('مفيش ملفات Excel على الموبايل', err: true);
    final f = await showDialog<File>(
      context: context,
      builder: (ctx) => SimpleDialog(
        backgroundColor: kcSurf,
        title: const Text('اختار قالب ManPower الجديد'),
        children: files
            .take(40)
            .map((f) => SimpleDialogOption(
                  onPressed: () => Navigator.pop(ctx, f),
                  child: Text(f.path.split('/').last),
                ))
            .toList(),
      ),
    );
    if (f == null) return;
    try {
      final bytes = await f.readAsBytes();
      if (!xlsxHasText(bytes, 'اسم الموظف')) {
        return _snack('الملف ده مش شبه قالب ManPower (مفيهوش «اسم الموظف»)', err: true);
      }
      final dir = await getA2RDirectory();
      final t = File('${dir.path}/Templates/ManPower.xlsx');
      await t.parent.create(recursive: true);
      await t.writeAsBytes(bytes);
      _snack('اتغير القالب — الأعمدة لازم تفضل في نفس أماكنها');
      await _checkTpl();
    } catch (_) {
      _snack('ماعرفناش نقرا الملف', err: true);
    }
  }

  Future<void> _resetTemplate() async {
    try {
      final dir = await getA2RDirectory();
      final t = File('${dir.path}/Templates/ManPower.xlsx');
      final data = await rootBundle.load('assets/manpower.xlsx');
      await t.parent.create(recursive: true);
      await t.writeAsBytes(data.buffer.asUint8List(data.offsetInBytes, data.lengthInBytes));
      _snack('رجع القالب الأصلي');
      await _checkTpl();
    } catch (_) {
      _snack('ماعرفناش نرجّع القالب', err: true);
    }
  }

  Future<void> _push(Widget w) async {
    await Navigator.of(context).push(MaterialPageRoute(builder: (_) => w));
    if (mounted) setState(() {});
  }

  @override
  Widget build(BuildContext context) {
    final (pf, pt) = periodContaining(DateTime.now());
    final start = s.startDay;
    return Scaffold(
      appBar: AppBar(title: const Text('إعدادات تقفيل الشهر')),
      body: ListView(padding: const EdgeInsets.only(bottom: 30), children: [
        _Sec(Icons.date_range_rounded, 'الفترة والتذكير',
            sub: 'من $start لـ ${start - 1} • الحالية ${formatDateIso(pf)} ← ${formatDateIso(pt)}', [
          NumTile(
              title: 'الفترة بتبدأ يوم',
              sub: 'وبتخلص يوم ${start - 1} في الشهر اللي بعده',
              value: start,
              min: 2,
              max: 28,
              onChanged: (v) => _save(() => s.periodStart = v)),
          SwitchListTile(
            dense: true,
            value: s.remOn,
            title: const Text('تذكير لو ماصدّرتش الشيت', style: TextStyle(fontSize: 13)),
            onChanged: (v) => _save(() => s.remOn = v),
          ),
          if (s.remOn) ...[
            NumTile(
                title: 'التذكير من يوم',
                value: s.remFrom,
                min: 1,
                max: s.remTo,
                onChanged: (v) => _save(() => s.remFrom = v)),
            NumTile(
                title: 'لحد يوم',
                value: s.remTo,
                min: s.remFrom,
                max: 31,
                onChanged: (v) => _save(() => s.remTo = v)),
          ],
        ]),
        _Sec(Icons.badge_rounded, 'شكل الشيت', [
          ListTile(
            dense: true,
            title: const Text('الاسم في ManPower', style: TextStyle(fontSize: 13)),
            subtitle: Text(kNameModes[s.nameMp]!,
                style: TextStyle(fontSize: 12.5, color: kcT54)),
            trailing: const Icon(Icons.chevron_left_rounded),
            onTap: () async {
              final v = await pickOption(context, 'الاسم في ManPower', kNameModes, s.nameMp);
              if (v != null) await _save(() => s.nameMp = v);
            },
          ),
          ListTile(
            dense: true,
            title: const Text('المحافظة', style: TextStyle(fontSize: 13)),
            subtitle: Text(
                s.mpGovMode == 'one'
                    ? 'محافظة واحدة للكل (${teamGov(widget.employees)})'
                    : 'محافظة كل موظف',
                style: TextStyle(fontSize: 12.5, color: kcT54)),
            trailing: const Icon(Icons.chevron_left_rounded),
            onTap: () async {
              final v = await pickOption(context, 'المحافظة في ManPower',
                  const {'each': 'محافظة كل موظف', 'one': 'محافظة واحدة للكل'}, s.mpGovMode);
              if (v != null) await _save(() => s.mpGovMode = v);
            },
          ),
          ListTile(
            dense: true,
            title: const Text('اسم الملف', style: TextStyle(fontSize: 13)),
            subtitle: Text(
                '${manPowerFileName(pt)}  ({month} = اسم الشهر بالإنجليزي، {y} = السنة، {m} = رقم الشهر)',
                style: TextStyle(fontSize: 12.5, color: kcT54)),
            trailing: const Icon(Icons.edit_rounded, size: 18),
            onTap: () async {
              final t = await askTextDialog(context, 'اسم ملف ManPower',
                  initial: s.mpFile, hint: kDefaultMpFile);
              if (t == null) return;
              await _save(() => s.mpFile = t.isEmpty ? kDefaultMpFile : t);
            },
          ),
          ListTile(
            dense: true,
            leading: const Icon(Icons.upload_file_rounded),
            title: const Text('تغيير القالب', style: TextStyle(fontSize: 13)),
            subtitle: Text(customTpl ? 'شغال بقالب انت اخترته' : 'شغال بالقالب الأصلي',
                style: TextStyle(fontSize: 12.5, color: kcT54)),
            onTap: _replaceTemplate,
          ),
          if (customTpl)
            ListTile(
              dense: true,
              leading: const Icon(Icons.restart_alt_rounded),
              title: const Text('رجّع القالب الأصلي', style: TextStyle(fontSize: 13)),
              onTap: _resetTemplate,
            ),
          ListTile(
            dense: true,
            title: const Text('أماكن أعمدة الشيت', style: TextStyle(fontSize: 13)),
            subtitle: Text('${colsLabel(s.mpCols, kDefaultMpCols)}\n$kSheetNote',
                style: TextStyle(fontSize: 12.5, color: kcT54)),
            trailing: const Icon(Icons.chevron_left_rounded),
            onTap: () async {
              final m = await editColsDialog(context, 'أعمدة شيت ManPower', s.mpCols, kDefaultMpCols,
                  reserved: {5, 6, 7, 8, 9, 10, 11, 13});
              if (m != null) await _save(() => s.mpCols = m);
            },
          ),
        ]),
        _Sec(Icons.rule_folder_rounded, 'قواعد ManPower', sub: 'كل نوع بيتحسب في أنهي عمود', [
          ...kMpSourceTypes.map((t) => ListTile(
                dense: true,
                title: Text(t, style: const TextStyle(fontSize: 13)),
                subtitle: Text(kMpColumns[s.colFor(t)]!,
                    style: TextStyle(
                        fontSize: 12.5,
                        color: s.colFor(t) == 0 ? kcT38 : kcPri)),
                trailing: const Icon(Icons.chevron_left_rounded),
                onTap: () async {
                  final v = await pickOption(context, '«$t» يتحسب في',
                      kMpColumns.map((k, v) => MapEntry('$k', v)), '${s.colFor(t)}');
                  if (v == null) return;
                  final c = int.parse(v);
                  await _save(() {
                    if (c == 0) {
                      s.mpTypeCols.remove(t);
                    } else {
                      s.mpTypeCols[t] = c;
                    }
                  });
                },
              )),
          ListTile(
            dense: true,
            title: const Text('الفاصل بين أسباب الجزاء', style: TextStyle(fontSize: 13)),
            subtitle: Text('«${s.mpSep}»',
                style: TextStyle(fontSize: 12.5, color: kcT54)),
            trailing: const Icon(Icons.edit_rounded, size: 18),
            onTap: () async {
              final t = await askTextDialog(context, 'الفاصل', initial: s.mpSep.trim());
              if (t == null) return;
              await _save(() => s.mpSep = t.isEmpty ? ' / ' : ' $t ');
            },
          ),
          const Padding(
            padding: EdgeInsets.fromLTRB(16, 8, 16, 4),
            child: Text('مايظهروش في ManPower:', style: TextStyle(fontSize: 12.5)),
          ),
          Wrap(
            spacing: 6,
            children: kAllRoles
                .map((role) => FilterChip(
                      label: Text(role, style: const TextStyle(fontSize: 12.5)),
                      selected: s.mpExcludeRoles.contains(role),
                      onSelected: (v) => _save(() {
                        s.mpExcludeRoles.remove(role);
                        if (v) s.mpExcludeRoles.add(role);
                      }),
                    ))
                .toList(),
          ),
          const SizedBox(height: 6),
          Wrap(
            spacing: 6,
            runSpacing: 4,
            children: widget.employees
                .map((e) => FilterChip(
                      label: Text(shortName(e.name), style: const TextStyle(fontSize: 12.5)),
                      selected: s.mpExcludeIds.contains(e.id),
                      onSelected: (v) => _save(() {
                        s.mpExcludeIds.remove(e.id);
                        if (v) s.mpExcludeIds.add(e.id);
                      }),
                    ))
                .toList(),
          ),
        ]),
        _Sec(Icons.format_list_numbered_rounded, 'الناس في الشيت', [
          ListTile(
            dense: true,
            leading: const Icon(Icons.swap_vert_rounded),
            title: const Text('ترتيب شيت ManPower', style: TextStyle(fontSize: 13)),
            subtitle: Text('منفصل عن ترتيب التيم — أي حد جديد بيتحط في الآخر',
                style: TextStyle(fontSize: 12.5, color: kcT54)),
            trailing: const Icon(Icons.chevron_left_rounded),
            onTap: () => _push(ManPowerOrderScreen(
                employees: widget.employees, from: pf, to: pt, onChanged: widget.onChanged)),
          ),
          ListTile(
            dense: true,
            leading: const Icon(Icons.person_add_alt_rounded),
            title: const Text('ناس من برّه التيم', style: TextStyle(fontSize: 13)),
            subtitle: Text(
                '${currentRules.mp.outsiders.where((o) => o.activeIn(formatDateIso(pf))).length} في الفترة دي — في ManPower بس',
                style: TextStyle(fontSize: 12.5, color: kcT54)),
            trailing: const Icon(Icons.chevron_left_rounded),
            onTap: () => _push(ManPowerExtrasScreen(
                employees: widget.employees,
                records: const [],
                from: pf,
                to: pt,
                onChanged: widget.onChanged)),
          ),
        ]),
      ]),
    );
  }
}

/// اسم ملف ManPower من الإعداد. الشهر والسنة من آخر يوم في الفترة
/// (شهر التقفيل نفسه: فترة ٢١ نوفمبر ← ٢٠ ديسمبر اسمها December).
String manPowerFileName(DateTime periodEnd) {
  var n = appSettings.mpFile.trim().isEmpty ? kDefaultMpFile : appSettings.mpFile.trim();
  n = n
      .replaceAll('{month}', kEnglishMonths[periodEnd.month - 1])
      .replaceAll('{y}', '${periodEnd.year}')
      .replaceAll('{m}', '${periodEnd.month}');
  n = n.replaceAll(RegExp(r'[\\/:*?"<>|]'), '_');
  return n.toLowerCase().endsWith('.xlsx') ? n : '$n.xlsx';
}

/// هل ملف xlsx فيه نص معيّن (للتأكد إن القالب شبه قالب ManPower).
bool xlsxHasText(List<int> bytes, String text) {
  try {
    final z = ZipDecoder().decodeBytes(bytes);
    for (final f in z.files) {
      if (!f.isFile || !f.name.endsWith('.xml')) continue;
      final s = utf8.decode(f.content as List<int>, allowMalformed: true);
      if (s.contains(text)) return true;
    }
  } catch (_) {}
  return false;
}

// ==================== v7: ترتيب شيت ManPower ====================

class ManPowerOrderScreen extends StatefulWidget {
  final List<Employee> employees;
  final DateTime from;
  final DateTime to;
  final Future<void> Function() onChanged;
  const ManPowerOrderScreen(
      {super.key,
      required this.employees,
      required this.from,
      required this.to,
      required this.onChanged});

  @override
  State<ManPowerOrderScreen> createState() => _ManPowerOrderScreenState();
}

class _ManPowerOrderScreenState extends State<ManPowerOrderScreen> {
  @override
  void initState() {
    super.initState();
    currentRules.mp.syncOrder(widget.employees);
  }

  @override
  Widget build(BuildContext context) {
    final rows = manPowerRowsFor(
        employees: widget.employees,
        from: widget.from,
        to: widget.to,
        includeExcluded: true);
    final s = appSettings;
    return Scaffold(
      appBar: AppBar(title: const Text('ترتيب شيت ManPower')),
      body: Column(children: [
        Padding(
          padding: EdgeInsets.fromLTRB(16, 10, 16, 6),
          child: Text(
              'اسحب ≡ للترتيب. الترتيب ده لشيت ManPower بس — التيم والشيتات التانية والتوزيع مش بيتأثروا.',
              style: TextStyle(fontSize: 12.5, color: kcT54)),
        ),
        Expanded(
          child: ReorderableListView.builder(
            buildDefaultDragHandles: false,
            padding: const EdgeInsets.fromLTRB(12, 0, 12, 30),
            itemCount: rows.length,
            onReorder: (a, b) async {
              final ids = rows.map((e) => e.id).toList();
              if (b > a) b--;
              ids.insert(b, ids.removeAt(a));
              final rest = currentRules.mp.order.where((id) => !ids.contains(id));
              currentRules.mp.order = [...ids, ...rest];
              setState(() {});
              await widget.onChanged();
            },
            itemBuilder: (_, i) {
              final x = rows[i];
              final emp = widget.employees.where((e) => e.id == x.id).toList();
              final role = emp.isEmpty ? '' : emp.first.role;
              final off = s.mpExcludeIds.contains(x.id) ||
                  (role.isNotEmpty && s.mpExcludeRoles.contains(role));
              final tag = x.kind == 'outside'
                  ? ' • من برّه التيم'
                  : x.kind == 'deleted'
                      ? ' • اتمسح (لحد آخر الفترة)'
                      : '';
              return Card(
                key: ValueKey('mp_${x.id}'),
                color: kcSurf,
                margin: const EdgeInsets.only(bottom: 6),
                child: ListTile(
                  dense: true,
                  leading: ReorderableDragStartListener(
                      index: i,
                      child: Icon(Icons.drag_handle_rounded, color: kcT54)),
                  title: Text('${i + 1}. ${x.name}',
                      style: TextStyle(
                          fontWeight: FontWeight.bold,
                          color: off ? kcT38 : null)),
                  subtitle: Text('${x.unit}$tag${off ? ' • مستبعد من الشيت' : ''}',
                      style: TextStyle(fontSize: 12.5, color: kcT60)),
                ),
              );
            },
          ),
        ),
      ]),
    );
  }
}

// ==================== v7: إضافات الشهر (يدوي + ناس من برّه التيم) ====================

String extraSummary(MpExtra? e) {
  if (e == null || e.isEmpty) return '';
  final parts = <String>[];
  e.byType.forEach((t, n) {
    if (n > 0) parts.add('+$n $t');
  });
  if (e.reasons.trim().isNotEmpty) parts.add('السبب: ${e.reasons.trim()}');
  return parts.join(' • ');
}

class ManPowerExtrasScreen extends StatefulWidget {
  final List<Employee> employees;
  final List<DailyRecord> records;
  final DateTime from;
  final DateTime to;
  final Future<void> Function() onChanged;
  const ManPowerExtrasScreen({
    super.key,
    required this.employees,
    required this.records,
    required this.from,
    required this.to,
    required this.onChanged,
  });

  @override
  State<ManPowerExtrasScreen> createState() => _ManPowerExtrasScreenState();
}

class _ManPowerExtrasScreenState extends State<ManPowerExtrasScreen> {
  String get p => formatDateIso(widget.from);
  ManPowerData get mp => currentRules.mp;

  Future<void> _save() async {
    setState(() {});
    await widget.onChanged();
    if (mounted) setState(() {});
  }

  Future<void> _editCounts(ManPowerRow row) async {
    final cur = mp.extraFor(p, row.id);
    final counts = <String, int>{
      for (final t in kMpSourceTypes) t: cur?.of(t) ?? 0,
    };
    final reasons = TextEditingController(text: cur?.reasons ?? '');
    final team = row.kind != 'outside';
    final res = await showDialog<bool>(
      context: context,
      builder: (ctx) => StatefulBuilder(
        builder: (ctx, setD) => AlertDialog(
          backgroundColor: kcSurf,
          title: Text(team ? 'إضافة يدوي: ${shortName(row.name)}' : row.name,
              style: const TextStyle(fontSize: 15)),
          content: SizedBox(
            width: double.maxFinite,
            child: SingleChildScrollView(
              child: Column(mainAxisSize: MainAxisSize.min, children: [
                Text(
                    team
                        ? 'أيام مش متسجلة في اليومية — بتظهر في ManPower والاعتيادي/العارضة بيتخصموا من الرصيد. مش بتظهر في اليومية ولا التوزيع.'
                        : 'أرقامه في الفترة ${formatDateIso(widget.from)} ← ${formatDateIso(widget.to)}',
                    style: TextStyle(fontSize: 12.5, color: kcT60)),
                ...kMpSourceTypes
                    .where((t) => appSettings.colFor(t) != 0 || (counts[t] ?? 0) > 0)
                    .map((t) => NumTile(
                          title: t,
                          value: counts[t] ?? 0,
                          min: 0,
                          max: 31,
                          onChanged: (v) => setD(() => counts[t] = v),
                        )),
                TextField(
                  controller: reasons,
                  decoration: const InputDecoration(
                      labelText: 'سبب الجزاء (اختياري)',
                      border: OutlineInputBorder(),
                      isDense: true),
                ),
              ]),
            ),
          ),
          actions: [
            TextButton(onPressed: () => Navigator.pop(ctx, false), child: const Text('إلغاء')),
            FilledButton(onPressed: () => Navigator.pop(ctx, true), child: const Text('حفظ')),
          ],
        ),
      ),
    );
    if (res != true) return;
    mp.setExtra(
        p,
        row.id,
        MpExtra(
            byType: Map.fromEntries(counts.entries.where((e) => e.value > 0)),
            reasons: reasons.text.trim(),
            toIso: formatDateIso(widget.to)));
    await _save();
  }

  Future<void> _editOutsider({MpPerson? o}) async {
    final name = TextEditingController(text: o?.name ?? '');
    final unit = TextEditingController(text: o?.unit ?? '');
    final gov = TextEditingController(text: o?.gov ?? teamGov(widget.employees));
    final units = orderedUnits(allUnitOptions(currentRules, widget.employees));
    final ok = await showDialog<bool>(
      context: context,
      builder: (ctx) => StatefulBuilder(
        builder: (ctx, setD) => AlertDialog(
          backgroundColor: kcSurf,
          title: Text(o == null ? 'حد من برّه التيم' : 'تعديل ${o.name}'),
          content: SingleChildScrollView(
            child: Column(mainAxisSize: MainAxisSize.min, children: [
              TextField(
                  controller: name,
                  autofocus: o == null,
                  decoration: const InputDecoration(
                      labelText: 'الاسم كامل', border: OutlineInputBorder(), isDense: true)),
              const SizedBox(height: 8),
              TextField(
                  controller: unit,
                  decoration: const InputDecoration(
                      labelText: 'الوحدة', border: OutlineInputBorder(), isDense: true)),
              Wrap(
                spacing: 4,
                children: units
                    .map((u) => ActionChip(
                          label: Text(u, style: const TextStyle(fontSize: 12.5)),
                          onPressed: () => setD(() => unit.text = u),
                        ))
                    .toList(),
              ),
              const SizedBox(height: 8),
              TextField(
                  controller: gov,
                  decoration: const InputDecoration(
                      labelText: 'المحافظة', border: OutlineInputBorder(), isDense: true)),
              const SizedBox(height: 6),
              Text('بيفضل في ManPower كل شهر لحد ما تشيله — ومالوش دعوة بالتوزيع ولا اليومية ولا الأرصدة.',
                  style: TextStyle(fontSize: 12.5, color: kcT60)),
            ]),
          ),
          actions: [
            TextButton(onPressed: () => Navigator.pop(ctx, false), child: const Text('إلغاء')),
            FilledButton(onPressed: () => Navigator.pop(ctx, true), child: const Text('حفظ')),
          ],
        ),
      ),
    );
    if (ok != true || name.text.trim().isEmpty) return;
    if (o == null) {
      mp.outsiders.add(MpPerson(
          id: 'out_${DateTime.now().microsecondsSinceEpoch}',
          name: name.text.trim(),
          unit: unit.text.trim(),
          gov: gov.text.trim(),
          fromIso: p));
      mp.syncOrder(widget.employees); // بيتحط في آخر الشيت
    } else {
      o.name = name.text.trim();
      o.unit = unit.text.trim();
      o.gov = gov.text.trim();
    }
    await _save();
  }

  Future<void> _removeOutsider(MpPerson o) async {
    final next = periodContaining(addDays(widget.to, 1)).$1;
    final v = await showDialog<String>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: kcSurf,
        title: Text('شيل ${o.name}'),
        content: const Text('يتشال من إمتى؟ الفترات اللي قبل كده بتفضل زي ما هي.'),
        actions: [
          TextButton(onPressed: () => Navigator.pop(ctx), child: const Text('إلغاء')),
          TextButton(
              onPressed: () => Navigator.pop(ctx, 'next'),
              child: const Text('من الفترة الجاية')),
          FilledButton(
              style: FilledButton.styleFrom(backgroundColor: kcRed),
              onPressed: () => Navigator.pop(ctx, 'now'),
              child: const Text('من الفترة دي')),
        ],
      ),
    );
    if (v == null) return;
    o.untilIso = v == 'now' ? p : formatDateIso(next);
    if (o.fromIso.isNotEmpty && o.untilIso.compareTo(o.fromIso) <= 0) {
      mp.outsiders.removeWhere((x) => x.id == o.id);
      mp.extras.forEach((_, m) => m.remove(o.id));
      mp.extras.removeWhere((_, m) => m.isEmpty);
      mp.order.remove(o.id);
    }
    await _save();
  }

  @override
  Widget build(BuildContext context) {
    final rows = manPowerRowsFor(employees: widget.employees, from: widget.from, to: widget.to);
    final team = rows.where((r) => r.kind != 'outside').toList();
    final outs = mp.outsiders.where((o) => o.activeIn(p)).toList();
    return Scaffold(
      appBar: AppBar(
        title: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          const Text('إضافات الشهر'),
          Text('${formatDateIso(widget.from)} ← ${formatDateIso(widget.to)}',
              style: TextStyle(fontSize: 12.5, color: kcT54)),
        ]),
      ),
      floatingActionButton: FloatingActionButton.extended(
        onPressed: () => _editOutsider(),
        backgroundColor: kcPri,
        foregroundColor: kcOnPri,
        icon: const Icon(Icons.person_add_alt_rounded),
        label: const Text('حد من برّه التيم'),
      ),
      body: ListView(padding: const EdgeInsets.fromLTRB(12, 8, 12, 90), children: [
        Text('من برّه التيم (ManPower بس)',
            style: TextStyle(fontWeight: FontWeight.bold, color: kcAmber2)),
        if (outs.isEmpty)
          Padding(
            padding: EdgeInsets.symmetric(vertical: 8),
            child: Text('مفيش — اضغط «حد من برّه التيم»',
                style: TextStyle(fontSize: 12.5, color: kcT54)),
          ),
        ...outs.map((o) {
          final row = rows.where((r) => r.id == o.id).toList();
          return Card(
            color: kcSurf,
            child: ListTile(
              dense: true,
              title: Text(o.name, style: const TextStyle(fontWeight: FontWeight.bold)),
              subtitle: Text(
                  '${o.unit} • ${o.gov}\n${extraSummary(mp.extraFor(p, o.id)).isEmpty ? 'كله صفر في الفترة دي' : extraSummary(mp.extraFor(p, o.id))}',
                  style: const TextStyle(fontSize: 12.5)),
              isThreeLine: true,
              onTap: row.isEmpty ? null : () => _editCounts(row.first),
              trailing: PopupMenuButton<String>(
                onSelected: (v) {
                  if (v == 'n' && row.isNotEmpty) _editCounts(row.first);
                  if (v == 'e') _editOutsider(o: o);
                  if (v == 'x') _removeOutsider(o);
                },
                itemBuilder: (_) => const [
                  PopupMenuItem(value: 'n', child: Text('أرقام الفترة دي')),
                  PopupMenuItem(value: 'e', child: Text('تعديل الاسم/الوحدة')),
                  PopupMenuItem(value: 'x', child: Text('شيله')),
                ],
              ),
            ),
          );
        }),
        const SizedBox(height: 12),
        Text('التيم — أيام يدوي مش متسجلة في اليومية',
            style: TextStyle(fontWeight: FontWeight.bold, color: kcInfo)),
        Text('بتتخصم من الرصيد ومش بتظهر في اليومية ولا التوزيع.',
            style: TextStyle(fontSize: 12.5, color: kcT54)),
        const SizedBox(height: 6),
        ...team.map((row) {
          final sum = extraSummary(row.extra);
          return Card(
            color: kcSurf,
            child: ListTile(
              dense: true,
              title: Text(shortName(row.name)),
              subtitle: Text(
                  '${row.unit}${row.kind == 'deleted' ? ' • اتمسح (لحد آخر الفترة)' : ''}${sum.isEmpty ? '' : '\n$sum (يدوي)'}',
                  style: TextStyle(
                      fontSize: 12.5, color: sum.isEmpty ? kcT54 : kcAmber)),
              trailing: const Icon(Icons.edit_note_rounded),
              onTap: () => _editCounts(row),
            ),
          );
        }),
      ]),
    );
  }
}

// ==================== المظهر (v19: الألوان والثيمات والوضع الداكن) ====================
// الافتراضي «أخضر A2R» + غامق = نفس شكل التطبيق القديم بالظبط.
// الشيتات (Excel) وصورها مش بتتأثر بالثيم خالص.

class TeamPal {
  final String name;
  final Color dBg, dSurf, dPri, dSec, dText, dOnPri;
  final Color lBg, lSurf, lPri, lSec, lText, lOnPri;
  const TeamPal(this.name,
      {required this.dBg,
      required this.dSurf,
      required this.dPri,
      required this.dSec,
      required this.dText,
      required this.dOnPri,
      required this.lBg,
      required this.lSurf,
      required this.lPri,
      required this.lSec,
      required this.lText,
      required this.lOnPri});
}

const List<TeamPal> kTeamPals = [
  TeamPal('أخضر A2R',
      dBg: Color(0xFF0F172A), dSurf: Color(0xFF1E293B), dPri: Color(0xFF22C55E),
      dSec: Color(0xFF38BDF8), dText: Color(0xFFFFFFFF), dOnPri: Color(0xFF000000),
      lBg: Color(0xFFF1F5F9), lSurf: Color(0xFFFFFFFF), lPri: Color(0xFF15803D),
      lSec: Color(0xFF0369A1), lText: Color(0xFF0F172A), lOnPri: Color(0xFFFFFFFF)),
  TeamPal('ذهبي رملي',
      dBg: Color(0xFF17150F), dSurf: Color(0xFF221F19), dPri: Color(0xFFD4B56C),
      dSec: Color(0xFF7FBFB0), dText: Color(0xFFEFE9DC), dOnPri: Color(0xFF1A160E),
      lBg: Color(0xFFF3EFE7), lSurf: Color(0xFFFBF9F5), lPri: Color(0xFF8E6E2C),
      lSec: Color(0xFF3C8A7A), lText: Color(0xFF2E2A22), lOnPri: Color(0xFFFFFFFF)),
  TeamPal('جرافيت فضي',
      dBg: Color(0xFF131416), dSurf: Color(0xFF1E2023), dPri: Color(0xFFC9D1DA),
      dSec: Color(0xFFD4B56C), dText: Color(0xFFECEEF1), dOnPri: Color(0xFF15171A),
      lBg: Color(0xFFEFF0F2), lSurf: Color(0xFFFCFCFD), lPri: Color(0xFF4F5964),
      lSec: Color(0xFFA7843A), lText: Color(0xFF202326), lOnPri: Color(0xFFFFFFFF)),
  TeamPal('مريمية',
      dBg: Color(0xFF131918), dSurf: Color(0xFF1D2524), dPri: Color(0xFF8CC2B2),
      dSec: Color(0xFFD9B66E), dText: Color(0xFFE4EBE8), dOnPri: Color(0xFF0F1A17),
      lBg: Color(0xFFEEF2F0), lSurf: Color(0xFFFAFCFB), lPri: Color(0xFF4F8576),
      lSec: Color(0xFFA27A2E), lText: Color(0xFF22302C), lOnPri: Color(0xFFFFFFFF)),
  TeamPal('لافندر',
      dBg: Color(0xFF151724), dSurf: Color(0xFF1F2232), dPri: Color(0xFF98A6E6),
      dSec: Color(0xFF7FC4B8), dText: Color(0xFFE6E8F2), dOnPri: Color(0xFF151826),
      lBg: Color(0xFFEEF0F7), lSurf: Color(0xFFFBFBFE), lPri: Color(0xFF6476C4),
      lSec: Color(0xFF2F8576), lText: Color(0xFF262B3F), lOnPri: Color(0xFFFFFFFF)),
  TeamPal('أحمر',
      dBg: Color(0xFF181012), dSurf: Color(0xFF241A1C), dPri: Color(0xFFE53935),
      dSec: Color(0xFFD4B56C), dText: Color(0xFFF0E6E7), dOnPri: Color(0xFFFFFFFF),
      lBg: Color(0xFFF5EEEE), lSurf: Color(0xFFFCF8F8), lPri: Color(0xFFD32F2F),
      lSec: Color(0xFF3C8A7A), lText: Color(0xFF2F2224), lOnPri: Color(0xFFFFFFFF)),
  TeamPal('أزرق',
      dBg: Color(0xFF10141A), dSurf: Color(0xFF1A2029), dPri: Color(0xFF6FA3E8),
      dSec: Color(0xFFD4B56C), dText: Color(0xFFE6ECF3), dOnPri: Color(0xFF0C1420),
      lBg: Color(0xFFEDF1F6), lSurf: Color(0xFFFAFBFD), lPri: Color(0xFF2F6DB8),
      lSec: Color(0xFFA7843A), lText: Color(0xFF1F2733), lOnPri: Color(0xFFFFFFFF)),
  TeamPal('زمردي',
      dBg: Color(0xFF0F1512), dSurf: Color(0xFF18211D), dPri: Color(0xFF5FC49A),
      dSec: Color(0xFFD4B56C), dText: Color(0xFFE3EEE8), dOnPri: Color(0xFF0B1811),
      lBg: Color(0xFFEDF3EF), lSurf: Color(0xFFFAFCFB), lPri: Color(0xFF23805C),
      lSec: Color(0xFFA7843A), lText: Color(0xFF1F2C26), lOnPri: Color(0xFFFFFFFF)),
  TeamPal('كحلي ذهبي',
      dBg: Color(0xFF0E1321), dSurf: Color(0xFF18203A), dPri: Color(0xFFD4B56C),
      dSec: Color(0xFF7FBFB0), dText: Color(0xFFEAEDF5), dOnPri: Color(0xFF141007),
      lBg: Color(0xFFEDF0F6), lSurf: Color(0xFFFBFBFD), lPri: Color(0xFF8E6E2C),
      lSec: Color(0xFF2E4A8A), lText: Color(0xFF1C2236), lOnPri: Color(0xFFFFFFFF)),
  TeamPal('نبيتي ذهبي',
      dBg: Color(0xFF170E12), dSurf: Color(0xFF25181E), dPri: Color(0xFFD4B56C),
      dSec: Color(0xFFE0A3B4), dText: Color(0xFFF1E7EA), dOnPri: Color(0xFF1A1209),
      lBg: Color(0xFFF5EEEF), lSurf: Color(0xFFFCF8F9), lPri: Color(0xFF8E6E2C),
      lSec: Color(0xFF8A3A52), lText: Color(0xFF2E2125), lOnPri: Color(0xFFFFFFFF)),
];

const Map<String, String> kThemeModes = {
  'dark': 'غامق',
  'light': 'فاتح',
  'system': 'حسب الموبايل',
};

class TeamTheme {
  static int pal = 0;
  static String mode = 'dark';
  static Brightness platform = Brightness.dark;
  static final ValueNotifier<int> rev = ValueNotifier<int>(0);

  static bool get dark =>
      mode == 'system' ? platform == Brightness.dark : mode != 'light';
  static TeamPal get p => kTeamPals[pal.clamp(0, kTeamPals.length - 1)];

  static Future<void> load() async {
    try {
      final sp = await SharedPreferences.getInstance();
      pal = (sp.getInt('ui_theme_pal') ?? 0).clamp(0, kTeamPals.length - 1);
      final m = sp.getString('ui_theme_mode') ?? 'dark';
      mode = kThemeModes.containsKey(m) ? m : 'dark';
    } catch (_) {}
  }

  static Future<void> set({int? palette, String? newMode}) async {
    if (palette != null) pal = palette.clamp(0, kTeamPals.length - 1);
    if (newMode != null && kThemeModes.containsKey(newMode)) mode = newMode;
    rev.value++;
    try {
      final sp = await SharedPreferences.getInstance();
      await sp.setInt('ui_theme_pal', pal);
      await sp.setString('ui_theme_mode', mode);
    } catch (_) {}
  }

  static ThemeData themeData() {
    final d = dark;
    final pp = p;
    final bg = d ? pp.dBg : pp.lBg;
    final text = d ? pp.dText : pp.lText;
    return ThemeData(
      useMaterial3: true,
      brightness: d ? Brightness.dark : Brightness.light,
      scaffoldBackgroundColor: bg,
      colorScheme: d
          ? ColorScheme.dark(
              primary: pp.dPri,
              secondary: pp.dSec,
              surface: pp.dSurf,
              error: const Color(0xFFEF4444),
              onPrimary: pp.dOnPri,
              onSecondary: _onColor(pp.dSec),
              onSurface: text,
            )
          : ColorScheme.light(
              primary: pp.lPri,
              secondary: pp.lSec,
              surface: pp.lSurf,
              error: const Color(0xFFDC2626),
              onPrimary: pp.lOnPri,
              onSecondary: _onColor(pp.lSec),
              onSurface: text,
            ),
      appBarTheme: AppBarTheme(
        backgroundColor: bg,
        foregroundColor: text,
        elevation: 0,
        centerTitle: true,
        titleTextStyle: TextStyle(
          fontSize: 20,
          fontWeight: FontWeight.bold,
          color: text,
        ),
        // v20: أيقونات العنوان كلها بلون واحد
        iconTheme: IconThemeData(color: text),
        actionsIconTheme: IconThemeData(color: text),
      ),
      // v20: ثيم موحّد لكل الألوان العشرة (غامق/فاتح) — الكروت والحقول والأزرار والحوارات
      cardTheme: CardThemeData(
        color: d ? pp.dSurf : pp.lSurf,
        elevation: d ? 0 : 1,
        shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(14)),
      ),
      dialogTheme: DialogThemeData(
        backgroundColor: d ? pp.dSurf : pp.lSurf,
        shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(18)),
      ),
      inputDecorationTheme: InputDecorationTheme(
        border: OutlineInputBorder(borderRadius: BorderRadius.circular(12)),
        focusedBorder: OutlineInputBorder(
          borderRadius: BorderRadius.circular(12),
          borderSide: BorderSide(color: d ? pp.dPri : pp.lPri, width: 2),
        ),
      ),
      filledButtonTheme: FilledButtonThemeData(
        style: FilledButton.styleFrom(
          minimumSize: const Size(44, 44),
          shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(12)),
        ),
      ),
      outlinedButtonTheme: OutlinedButtonThemeData(
        style: OutlinedButton.styleFrom(
          minimumSize: const Size(44, 44),
          shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(12)),
        ),
      ),
      textButtonTheme: TextButtonThemeData(
        style: TextButton.styleFrom(minimumSize: const Size(44, 44)),
      ),
      iconButtonTheme: IconButtonThemeData(
        style: IconButton.styleFrom(minimumSize: const Size(44, 44)),
      ),
      chipTheme: ChipThemeData(
        shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(10)),
        labelStyle: TextStyle(fontSize: 13, color: text),
      ),
    );
  }
}

/// لون الكلام فوق لون معيّن (أسود على الفاتح، أبيض على الغامق).
Color _onColor(Color c) =>
    c.computeLuminance() > 0.35 ? Colors.black : Colors.white;

Color get kcBg => TeamTheme.dark ? TeamTheme.p.dBg : TeamTheme.p.lBg;
Color get kcSurf => TeamTheme.dark ? TeamTheme.p.dSurf : TeamTheme.p.lSurf;
Color get kcPri => TeamTheme.dark ? TeamTheme.p.dPri : TeamTheme.p.lPri;
Color get kcOnPri => TeamTheme.dark ? TeamTheme.p.dOnPri : TeamTheme.p.lOnPri;
Color get kcT => TeamTheme.dark ? TeamTheme.p.dText : TeamTheme.p.lText;
// درجات الكلام: في الغامق نفس شفافية white70/white54… بالظبط، وفي الفاتح أغمق شوية عشان تتقري.
Color _kcTA(int darkA, int lightA) =>
    kcT.withAlpha(TeamTheme.dark ? darkA : lightA);
Color get kcT70 => _kcTA(0xB3, 0xD6);
Color get kcT60 => _kcTA(0x99, 0xC2);
Color get kcT54 => _kcTA(0x8A, 0xB3);
Color get kcT38 => _kcTA(0x62, 0x8F);
Color get kcT24 => _kcTA(0x3D, 0x5C);
Color get kcT12 => _kcTA(0x1F, 0x29);
Color get kcT10 => _kcTA(0x1A, 0x21);
// ألوان المعنى (إجازة/تغطية/كاملة…) ثابتة في كل الثيمات — أغمق في الفاتح بس.
Color get kcOk => TeamTheme.dark ? const Color(0xFF22C55E) : const Color(0xFF15803D);
Color get kcInfo => TeamTheme.dark ? const Color(0xFF38BDF8) : const Color(0xFF0369A1);
Color get kcAmber => TeamTheme.dark ? Colors.amber : const Color(0xFFB45309);
Color get kcAmberA => TeamTheme.dark ? Colors.amberAccent : const Color(0xFFB45309);
Color get kcAmber2 => TeamTheme.dark ? const Color(0xFFF59E0B) : const Color(0xFFB45309);
Color get kcRed => TeamTheme.dark ? Colors.redAccent : const Color(0xFFC62828);
Color get kcRedSoft => TeamTheme.dark ? const Color(0xFFFCA5A5) : const Color(0xFFB91C1C);
Color get kcRedSofter => TeamTheme.dark ? const Color(0xFFFECACA) : const Color(0xFF991B1B);
Color get kcOrange => TeamTheme.dark ? Colors.orangeAccent : const Color(0xFFC2410C);
Color get kcDeepOrange => TeamTheme.dark ? Colors.deepOrangeAccent : const Color(0xFFC2410C);
Color get kcViolet => TeamTheme.dark ? const Color(0xFFA78BFA) : const Color(0xFF6D28D9);

/// اختيار الألوان والوضع (الإعدادات ← المظهر).
class ThemePicker extends StatelessWidget {
  const ThemePicker({super.key});

  @override
  Widget build(BuildContext context) {
    return ValueListenableBuilder<int>(
      valueListenable: TeamTheme.rev,
      builder: (context, _, __) => Padding(
        padding: const EdgeInsets.fromLTRB(16, 4, 16, 12),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Text('الوضع', style: TextStyle(fontSize: 13, color: kcT70)),
            const SizedBox(height: 6),
            SegmentedButton<String>(
              showSelectedIcon: false,
              style: SegmentedButton.styleFrom(
                selectedBackgroundColor: kcPri,
                selectedForegroundColor: kcOnPri,
                foregroundColor: kcT70,
              ),
              segments: [
                for (final e in kThemeModes.entries)
                  ButtonSegment<String>(
                    value: e.key,
                    label: Text(e.value, style: const TextStyle(fontSize: 12.5)),
                    icon: Icon(
                        e.key == 'dark'
                            ? Icons.dark_mode_rounded
                            : e.key == 'light'
                                ? Icons.light_mode_rounded
                                : Icons.phone_android_rounded,
                        size: 16),
                  ),
              ],
              selected: {TeamTheme.mode},
              onSelectionChanged: (s) => TeamTheme.set(newMode: s.first),
            ),
            const SizedBox(height: 14),
            Text('الألوان', style: TextStyle(fontSize: 13, color: kcT70)),
            const SizedBox(height: 8),
            Wrap(
              spacing: 10,
              runSpacing: 12,
              alignment: WrapAlignment.start,
              children: [
                for (var i = 0; i < kTeamPals.length; i++)
                  _swatch(i),
              ],
            ),
            const SizedBox(height: 10),
            Text('الشيتات وصورها بتفضل زي ما هي — الألوان للتطبيق بس',
                style: TextStyle(fontSize: 12.5, color: kcT54)),
          ],
        ),
      ),
    );
  }

  Widget _swatch(int i) {
    final p = kTeamPals[i];
    final sel = TeamTheme.pal == i;
    final pri = TeamTheme.dark ? p.dPri : p.lPri;
    final bg = TeamTheme.dark ? p.dBg : p.lBg;
    return GestureDetector(
      onTap: () => TeamTheme.set(palette: i),
      child: SizedBox(
        width: 62,
        child: Column(
          children: [
            Container(
              width: 42,
              height: 42,
              decoration: BoxDecoration(
                shape: BoxShape.circle,
                gradient: LinearGradient(
                  begin: Alignment.topRight,
                  end: Alignment.bottomLeft,
                  colors: [pri, pri, bg, bg],
                  stops: const [0, 0.5, 0.5, 1],
                ),
                border: Border.all(
                    color: sel ? kcT : kcT24, width: sel ? 3 : 1),
              ),
              child: sel
                  ? Icon(Icons.check_rounded,
                      size: 20, color: TeamTheme.dark ? p.dOnPri : p.lOnPri)
                  : null,
            ),
            const SizedBox(height: 4),
            Text(p.name,
                maxLines: 1,
                overflow: TextOverflow.ellipsis,
                textAlign: TextAlign.center,
                style: TextStyle(
                    fontSize: 12.5,
                    fontWeight: sel ? FontWeight.bold : FontWeight.normal,
                    color: sel ? kcT : kcT60)),
          ],
        ),
      ),
    );
  }
}

// ==================== التحديث من جوه التطبيق (GitHub Releases) ====================
// بيسأل GitHub عن آخر Release (tag = v1.0.N) ويقارنه بالنسخة اللي اتبنت جوه التطبيق
// (kAppVersion = 1.0.N من --dart-define=APP_VERSION). المقارنة بالأرقام (1.0.10 > 1.0.9).
// مفيش تثبيت تلقائي: المستخدم بيدوس «حدّث» وبعدين «تثبيت» في شاشة النظام. البيانات مبتتمسحش.
const String _updRepo = 'a2ra2r/A2R-Team';
const String _updApkName = 'A2R-Team.apk';
const MethodChannel _updChan = MethodChannel('a2r_team/update');

class UpdInfo {
  const UpdInfo({
    required this.tag,
    required this.label,
    required this.apkUrl,
    required this.pageUrl,
    this.size = 0,
  });
  final String tag;
  final String label;
  final String? apkUrl;
  final String pageUrl;
  final int size;
}

/// "v1.0.57" / "1.0.57" → [1, 0, 57] (null لو مش رقم نسخة، زي «تجريبي»).
List<int>? updParseVersion(String v) {
  final m = RegExp(r'^\s*[vV]?(\d+(?:\.\d+)*)\s*$').firstMatch(v);
  if (m == null) return null;
  return m.group(1)!.split('.').map(int.parse).toList();
}

/// true بس لو نسخة الـ Release أحدث من المتسطّبة فعلاً (مقارنة رقم رقم).
bool updIsNewer(String localVersion, String remoteTag) {
  final l = updParseVersion(localVersion);
  final r = updParseVersion(remoteTag);
  if (l == null || r == null) return false;
  final n = l.length > r.length ? l.length : r.length;
  for (var i = 0; i < n; i++) {
    final a = i < l.length ? l[i] : 0;
    final b = i < r.length ? r[i] : 0;
    if (b != a) return b > a;
  }
  return false;
}

/// "1.0.57" → "v1.0.57"
String updLabel(String v) {
  final p = updParseVersion(v);
  return p == null ? v : 'v${p.join('.')}';
}

UpdInfo? updParseRelease(Map<String, dynamic> j) {
  final tag = (j['tag_name'] ?? '').toString();
  if (updParseVersion(tag) == null) return null;
  String? apk;
  int size = 0;
  final assets = j['assets'];
  if (assets is List) {
    for (final a in assets) {
      if (a is! Map) continue;
      final n = (a['name'] ?? '').toString();
      final u = (a['browser_download_url'] ?? '').toString();
      if (!n.toLowerCase().endsWith('.apk') || u.isEmpty) continue;
      if (apk == null || n == _updApkName) {
        apk = u;
        size = (a['size'] is int) ? a['size'] as int : 0;
      }
    }
  }
  return UpdInfo(
    tag: tag,
    label: updLabel(tag),
    apkUrl: apk,
    pageUrl: (j['html_url'] ?? 'https://github.com/$_updRepo/releases/latest')
        .toString(),
    size: size,
  );
}

/// طلب واحد بس (API)، ولو فشل (rate limit مثلاً) نقرا تحويلة صفحة releases/latest.
Future<UpdInfo?> updFetchLatest() async {
  final hc = HttpClient()..connectionTimeout = const Duration(seconds: 15);
  hc.userAgent = 'A2R-Team-updater';
  try {
    try {
      final rq = await hc.getUrl(
        Uri.parse('https://api.github.com/repos/$_updRepo/releases/latest'),
      );
      rq.headers.set('Accept', 'application/vnd.github+json');
      final rs = await rq.close().timeout(const Duration(seconds: 20));
      final body = await rs
          .transform(utf8.decoder)
          .join()
          .timeout(const Duration(seconds: 20));
      if (rs.statusCode == 200) {
        final j = jsonDecode(body);
        if (j is Map<String, dynamic>) return updParseRelease(j);
      }
    } catch (_) {}
    // بديل: https://github.com/<repo>/releases/latest → .../releases/tag/v1.0.N
    final rq = await hc.getUrl(
      Uri.parse('https://github.com/$_updRepo/releases/latest'),
    );
    rq.followRedirects = false;
    final rs = await rq.close().timeout(const Duration(seconds: 20));
    final loc = rs.headers.value(HttpHeaders.locationHeader) ?? '';
    try {
      await rs.drain<void>();
    } catch (_) {}
    final m = RegExp(r'/releases/tag/([^/?#]+)').firstMatch(loc);
    if (m == null) return null;
    final tag = Uri.decodeComponent(m.group(1)!);
    if (updParseVersion(tag) == null) return null;
    return UpdInfo(
      tag: tag,
      label: updLabel(tag),
      apkUrl:
          'https://github.com/$_updRepo/releases/download/$tag/$_updApkName',
      pageUrl: 'https://github.com/$_updRepo/releases/tag/$tag',
    );
  } catch (_) {
    return null;
  } finally {
    hc.close(force: true);
  }
}


// ===== استكمال تحميل التحديث (updresume) =====
// الملف بينزل في مكان ثابت وظاهر: مجلد Download لو الإذن يسمح، وإلا مجلد
// التطبيق الخارجي (Android/data/<pkg>/files/updates) — واسم الملف فيه رقم النسخة.
// الحالة (النسخة/الرابط/الحجم/اللي نزل/المسار) بتتحفظ في SharedPreferences
// كل 256KB على الأقل، والاستكمال بـ HTTP Range؛ لو السيرفر تجاهل الـ Range
// بنعيد تنزيل الملف ده بس من الأول. الخروج من التطبيق = وقف آمن، والرجوع
// بيعرض «تثبيت» لو الملف كامل أو «استكمال التحميل X%» لو ناقص.
class _UpdDl {
  static const String _prefix = 'A2R-Team';

  static String fileName(String tag) =>
      '$_prefix-${tag.replaceAll(RegExp(r'[^A-Za-z0-9._-]'), '_')}.apk';

  static Future<({String tag, String url, int total, int got, String path, bool done})?>
      _load() async {
    try {
      final p = await SharedPreferences.getInstance();
      final tag = p.getString('updDlTag') ?? '';
      final path = p.getString('updDlPath') ?? '';
      if (tag.isEmpty || path.isEmpty) return null;
      return (
        tag: tag,
        url: p.getString('updDlUrl') ?? '',
        total: p.getInt('updDlTotal') ?? 0,
        got: p.getInt('updDlGot') ?? 0,
        path: path,
        done: p.getBool('updDlDone') ?? false,
      );
    } catch (_) {
      return null;
    }
  }

  static Future<void> _save(String tag, String url, int total, int got,
      String path, bool done) async {
    try {
      final p = await SharedPreferences.getInstance();
      await p.setString('updDlTag', tag);
      await p.setString('updDlUrl', url);
      await p.setInt('updDlTotal', total);
      await p.setInt('updDlGot', got);
      await p.setString('updDlPath', path);
      await p.setBool('updDlDone', done);
    } catch (_) {}
  }

  static Future<void> _clear({bool deleteFiles = true}) async {
    final s = await _load();
    if (deleteFiles && s != null) {
      for (final f in [File(s.path), File('${s.path}.part')]) {
        try {
          if (f.existsSync()) f.deleteSync();
        } catch (_) {}
      }
    }
    try {
      final p = await SharedPreferences.getInstance();
      for (final k in [
        'updDlTag',
        'updDlUrl',
        'updDlTotal',
        'updDlGot',
        'updDlPath',
        'updDlDone'
      ]) {
        await p.remove(k);
      }
    } catch (_) {}
  }

  /// مجلد التنزيل: Download العام لو نقدر نكتب فيه فعلاً (بنجرّب)،
  /// وإلا مجلد التطبيق الخارجي الظاهر في مدير الملفات.
  static Future<Directory> _dir() async {
    try {
      final dl = Directory('/storage/emulated/0/Download');
      if (dl.existsSync()) {
        final probe = File('${dl.path}/.a2r_upd_probe');
        probe.writeAsBytesSync(const [1], flush: true);
        probe.deleteSync();
        return dl;
      }
    } catch (_) {}
    Directory? base;
    try {
      base = await getExternalStorageDirectory();
    } catch (_) {}
    base ??= await getApplicationDocumentsDirectory();
    final d = Directory('${base.path}/updates');
    if (!d.existsSync()) d.createSync(recursive: true);
    return d;
  }

  static bool _isApk(File f) {
    try {
      if (!f.existsSync() || f.lengthSync() < 1024 * 1024) return false;
      final raf = f.openSync();
      final head = raf.readSync(2);
      raf.closeSync();
      return head.length == 2 && head[0] == 0x50 && head[1] == 0x4B; // PK
    } catch (_) {
      return false;
    }
  }

  /// حالة ملف نسخة معينة على الموبايل دلوقتي (كامل؟ نزل منه قد إيه؟).
  static Future<({bool done, int got, int total, String? path})> status(
      String tag, String? url, int size) async {
    final s = await _load();
    var total = size > 0 ? size : 0;
    if (s != null && s.tag == tag) {
      if (total == 0) total = s.total;
      final f = File(s.path);
      if (f.existsSync()) {
        final len = f.lengthSync();
        if ((total == 0 || len == total) && _isApk(f)) {
          return (done: true, got: len, total: total > 0 ? total : len, path: f.path);
        }
      }
      final part = File('${s.path}.part');
      if (part.existsSync() && (url == null || s.url.isEmpty || s.url == url)) {
        return (done: false, got: part.lengthSync(), total: total, path: s.path);
      }
      return (done: false, got: 0, total: total, path: s.path);
    }
    // مفيش حالة محفوظة للنسخة دي: يمكن الملف الكامل موجود في Download/المجلد الخارجي
    try {
      final d = await _dir();
      final f = File('${d.path}/${fileName(tag)}');
      if (f.existsSync() && (total == 0 || f.lengthSync() == total) && _isApk(f)) {
        return (done: true, got: f.lengthSync(), total: total > 0 ? total : f.lengthSync(), path: f.path);
      }
      final part = File('${f.path}.part');
      if (part.existsSync()) {
        return (done: false, got: part.lengthSync(), total: total, path: f.path);
      }
    } catch (_) {}
    return (done: false, got: 0, total: total, path: null);
  }

  /// لو المحفوظ أقدم من [tag] (في نسخة أحدث منه) نمسحه قبل عرض الجديد.
  /// [newer] = (أ، ب) → أ أحدث من ب.
  static Future<void> pruneOlderThan(
      String tag, bool Function(String, String) newer) async {
    final s = await _load();
    if (s != null && s.tag != tag && newer(tag, s.tag)) await _clear();
  }

  /// لو المحفوظ بقى هو المتثبت (أو أقدم) نمسحه — التحديث خلص خلاص.
  static Future<void> pruneInstalled(
      String local, bool Function(String, String) newer) async {
    final s = await _load();
    if (s != null && !newer(s.tag, local)) await _clear();
  }

  /// المحفوظ على الموبايل (للعرض من غير نت لو GitHub مش واصل).
  static Future<({String tag, String url, int total, bool done, int got})?>
      stored() async {
    final s = await _load();
    if (s == null || s.url.isEmpty) return null;
    final st = await status(s.tag, s.url, s.total);
    if (!st.done && st.got <= 0) return null;
    return (tag: s.tag, url: s.url, total: st.total, done: st.done, got: st.got);
  }

  /// تنزيل/استكمال. بيرجع الملف الكامل، أو file=null مع اللي نزل لحد دلوقتي
  /// (وقف/إلغاء/فشل) والملف الناقص فاضل مكانه للاستكمال.
  static Future<({File? file, int got, int total})> download({
    required String tag,
    required String url,
    required int size,
    required void Function(double?) onProgress,
    required bool Function() isCancelled,
    required void Function(HttpClient) onClient,
  }) async {
    final s = await _load();
    String finalPath;
    var total = size > 0 ? size : 0;
    if (s != null && s.tag == tag) {
      finalPath = s.path;
      if (total == 0) total = s.total;
    } else {
      finalPath = '${(await _dir()).path}/${fileName(tag)}';
    }
    final out = File(finalPath);
    final part = File('$finalPath.part');
    // كامل من قبل؟ نرجّعه على طول من غير أي تنزيل
    if (out.existsSync() &&
        (total == 0 || out.lengthSync() == total) &&
        _isApk(out)) {
      final len = out.lengthSync();
      await _save(tag, url, total > 0 ? total : len, len, finalPath, true);
      onProgress(1);
      return (file: out, got: len, total: total > 0 ? total : len);
    }
    var got = part.existsSync() ? part.lengthSync() : 0;
    if (got > 0 && s != null && s.tag == tag && s.url.isNotEmpty && s.url != url) {
      try {
        part.deleteSync();
      } catch (_) {}
      got = 0; // رابط مختلف = ملف مختلف، منبدأش عليه
    }
    if (total > 0 && got > total) {
      try {
        part.deleteSync();
      } catch (_) {}
      got = 0;
    }
    await _save(tag, url, total, got, finalPath, false);
    if (total > 0 && got == total && got > 0) {
      if (!_isApk(part)) throw 'not apk';
      if (out.existsSync()) out.deleteSync();
      final f = await part.rename(finalPath);
      await _save(tag, url, total, got, finalPath, true);
      onProgress(1);
      return (file: f, got: got, total: total);
    }
    onProgress(total > 0 ? got / total : null);
    final hc = HttpClient()
      ..connectionTimeout = const Duration(seconds: 20)
      ..userAgent = 'A2R-Team-updater';
    onClient(hc);
    try {
      for (var attempt = 0; attempt < 2; attempt++) {
        final rq = await hc.getUrl(Uri.parse(url));
        if (got > 0) rq.headers.set(HttpHeaders.rangeHeader, 'bytes=$got-');
        final rs = await rq.close().timeout(const Duration(seconds: 30));
        if (rs.statusCode == 416 && got > 0) {
          // السيرفر بيقول مفيش بعد اللي عندنا
          try {
            await rs.drain<void>();
          } catch (_) {}
          if (total > 0 && got == total && _isApk(part)) break;
          try {
            part.deleteSync();
          } catch (_) {}
          got = 0;
          continue;
        }
        if (rs.statusCode != 200 && rs.statusCode != 206) {
          try {
            await rs.drain<void>();
          } catch (_) {}
          throw 'http ${rs.statusCode}';
        }
        final append = got > 0 && rs.statusCode == 206;
        if (got > 0 && !append) got = 0; // السيرفر تجاهل Range → الملف ده من الأول
        final cr = rs.headers.value(HttpHeaders.contentRangeHeader) ?? '';
        final crm = RegExp(r'/(\d+)\s*$').firstMatch(cr);
        if (crm != null) {
          total = int.parse(crm.group(1)!);
        } else if (rs.contentLength > 0) {
          total = append ? got + rs.contentLength : rs.contentLength;
        }
        await _save(tag, url, total, got, finalPath, false);
        final sink = part.openWrite(
            mode: append ? FileMode.append : FileMode.write);
        var lastSaved = got;
        try {
          await for (final chunk in rs.timeout(const Duration(seconds: 60))) {
            if (isCancelled()) break;
            sink.add(chunk);
            got += chunk.length;
            onProgress(total > 0 ? (got / total).clamp(0.0, 1.0) : null);
            if (got - lastSaved >= 256 * 1024) {
              await sink.flush();
              await _save(tag, url, total, got, finalPath, false);
              lastSaved = got;
            }
          }
          await sink.flush();
        } finally {
          await sink.close();
        }
        await _save(tag, url, total, got, finalPath, false);
        break;
      }
    } catch (e) {
      // أي فشل في النص: الحالة والملف الناقص بيتحفظوا للاستكمال
      try {
        got = part.existsSync() ? part.lengthSync() : got;
      } catch (_) {}
      await _save(tag, url, total, got, finalPath, false);
      rethrow;
    } finally {
      hc.close(force: true);
    }
    if (isCancelled()) return (file: null, got: got, total: total);
    if ((total > 0 && got != total) || got < 1024 * 1024) {
      return (file: null, got: got, total: total);
    }
    if (!_isApk(part)) throw 'not apk';
    if (out.existsSync()) out.deleteSync();
    final f = await part.rename(finalPath);
    await _save(tag, url, total > 0 ? total : got, got, finalPath, true);
    onProgress(1);
    return (file: f, got: got, total: total > 0 ? total : got);
  }
}

// ===== شريط التحديث الثابت في الشاشة الرئيسية (زي A2R Contacts بالظبط) =====
// كامل: «التحديث vX اتنزل» + «تثبيت»؛ ناقص: «نزل منه X%» + «استكمال التحميل X%»؛
// جديد: «فيه نسخة جديدة vX» + «تحديث». ✕ بيخفيه للجلسة دي بس (مش بيمسح الملف
// ولا الحالة) وبيرجع مع فتح التطبيق تاني. الحالة والملف في التنزيلات زي ما هما.
class UpdBannerState {
  final UpdInfo info;
  final bool downloading;
  final bool ready;
  final bool partial;
  final double? progress;
  final int received;
  final int total;
  final String? error;
  const UpdBannerState(this.info,
      {this.downloading = false,
      this.ready = false,
      this.partial = false,
      this.progress,
      this.received = 0,
      this.total = 0,
      this.error});
  UpdBannerState copy(
          {bool? downloading,
          bool? ready,
          bool? partial,
          double? progress,
          int? received,
          int? total,
          String? error,
          bool clearError = false}) =>
      UpdBannerState(info,
          downloading: downloading ?? this.downloading,
          ready: ready ?? this.ready,
          partial: partial ?? this.partial,
          progress: progress ?? this.progress,
          received: received ?? this.received,
          total: total ?? this.total,
          error: clearError ? null : (error ?? this.error));
}

String _updMbText(int bytes) {
  if (bytes <= 0) return '0 كيلو';
  final mb = bytes / (1024 * 1024);
  if (mb >= 1) return '${mb.toStringAsFixed(1)} ميجا';
  return '${(bytes / 1024).toStringAsFixed(0)} كيلو';
}

class UpdBanner extends StatelessWidget {
  const UpdBanner({super.key});
  @override
  Widget build(BuildContext context) {
    return ValueListenableBuilder<UpdBannerState?>(
      valueListenable: updBanner,
      builder: (context, st, _) {
        if (st == null) return const SizedBox.shrink();
        final version = st.info.label;
        final String title;
        if (st.downloading) {
          final percent =
              st.progress == null ? null : '${(st.progress! * 100).round()}%';
          title = percent == null
              ? 'بينزل التحديث $version…'
              : 'بينزل التحديث $version… $percent من الحجم';
        } else if (st.ready) {
          title = 'التحديث $version اتنزل';
        } else if (st.partial) {
          final percent = st.total > 0
              ? '${((st.received * 100) ~/ st.total).clamp(0, 100)}%'
              : '';
          title = 'التحديث $version نزل منه $percent وموجود في التنزيلات';
        } else {
          title = 'فيه نسخة جديدة $version';
        }
        final sizeLine = st.total > 0
            ? '${_updMbText(st.received)} من ${_updMbText(st.total)}'
            : _updMbText(st.received);
        return SafeArea(
          bottom: false,
          child: Container(
          width: double.infinity,
          color: kcPri.withValues(alpha: 0.16),
          padding: const EdgeInsets.fromLTRB(14, 8, 8, 8),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            mainAxisSize: MainAxisSize.min,
            children: [
              Row(
                children: [
                  Icon(
                    st.downloading
                        ? Icons.downloading
                        : (st.ready
                            ? Icons.check_circle_outline
                            : Icons.system_update),
                    size: 16,
                    color: kcPri,
                  ),
                  const SizedBox(width: 6),
                  Expanded(
                    child: Text(
                      title,
                      style: TextStyle(
                        fontSize: 12.5,
                        fontWeight: FontWeight.w600,
                        color: kcPri,
                      ),
                    ),
                  ),
                  InkWell(
                    onTap: st.downloading ? null : _updDismissBanner,
                    child: Padding(
                      padding: const EdgeInsets.all(4),
                      child: Icon(
                        Icons.close,
                        size: 16,
                        color: st.downloading ? kcT70 : kcPri,
                      ),
                    ),
                  ),
                ],
              ),
              if (st.downloading) ...[
                const SizedBox(height: 6),
                ClipRRect(
                  borderRadius: BorderRadius.circular(4),
                  child: LinearProgressIndicator(
                    value: st.progress,
                    minHeight: 5,
                    backgroundColor: kcPri.withValues(alpha: 0.25),
                    color: kcPri,
                  ),
                ),
                const SizedBox(height: 4),
                Row(
                  children: [
                    Expanded(
                      child: Text(
                        sizeLine,
                        style: TextStyle(fontSize: 11, color: kcT70),
                      ),
                    ),
                    TextButton(
                      onPressed: _updCancelDownload,
                      child: Text(
                        'إلغاء',
                        style: TextStyle(fontSize: 12, color: kcPri),
                      ),
                    ),
                  ],
                ),
              ] else if (st.ready) ...[
                const SizedBox(height: 6),
                Row(
                  children: [
                    FilledButton(
                      onPressed: () =>
                          _updDownloadAndInstall(context, st.info),
                      style: FilledButton.styleFrom(
                        backgroundColor: kcPri,
                        foregroundColor: kcOnPri,
                        minimumSize: const Size(96, 36),
                      ),
                      child: const Text('تثبيت'),
                    ),
                    const SizedBox(width: 8),
                    if (st.error != null)
                      TextButton(
                        onPressed: () =>
                            _updOpenInBrowser(st.info),
                        child: Text(
                          'فتح في المتصفح',
                          style: TextStyle(fontSize: 12, color: kcPri),
                        ),
                      ),
                  ],
                ),
                if (st.error != null) ...[
                  const SizedBox(height: 4),
                  Text(
                    st.error!,
                    style: TextStyle(fontSize: 11, color: kcT70),
                  ),
                ],
              ] else if (st.partial) ...[
                const SizedBox(height: 6),
                Row(
                  children: [
                    FilledButton(
                      onPressed: () =>
                          _updDownloadAndInstall(context, st.info),
                      style: FilledButton.styleFrom(
                        backgroundColor: kcPri,
                        foregroundColor: kcOnPri,
                        minimumSize: const Size(96, 36),
                      ),
                      child: Text(st.total > 0
                          ? 'استكمال التحميل ${((st.received * 100) ~/ st.total).clamp(0, 100)}%'
                          : 'استكمال التحميل'),
                    ),
                    const SizedBox(width: 8),
                    TextButton(
                      onPressed: () =>
                          _updOpenInBrowser(st.info),
                      child: Text(
                        'فتح في المتصفح',
                        style: TextStyle(fontSize: 12, color: kcPri),
                      ),
                    ),
                  ],
                ),
                if (st.error != null) ...[
                  const SizedBox(height: 4),
                  Text(
                    st.error!,
                    style: TextStyle(fontSize: 11, color: kcT70),
                  ),
                ],
              ] else ...[
                if (st.error != null) ...[
                  const SizedBox(height: 4),
                  Text(st.error!,
                      style: TextStyle(fontSize: 11, color: kcRed)),
                ],
                Align(
                  alignment: Alignment.centerRight,
                  child: TextButton(
                    onPressed: () =>
                        _updDownloadAndInstall(context, st.info),
                    child: Text(
                      st.error == null ? 'تحديث' : 'حاول تاني',
                      style: TextStyle(fontSize: 12, color: kcPri),
                    ),
                  ),
                ),
              ],
            ],
          ),
          ),
        );
      },
    );
  }
}

DateTime? _updLastCheck;
bool _updChecking = false;
bool _updDownloading = false;
bool _updCancelled = false;
HttpClient? _updHc;
UpdInfo? _updPending;
// ✕ في الشريط: إخفاء للجلسة دي بس (زي Contacts) — الملف والحالة بيفضلوا،
// والشريط بيرجع مع فتح التطبيق تاني أو «دوّر على تحديث» أو نسخة أحدث.
String? _updDismissedTag;
final ValueNotifier<UpdBannerState?> updBanner =
    ValueNotifier<UpdBannerState?>(null);

void _updDismissBanner() {
  _updDismissedTag = updBanner.value?.info.tag ?? _updPending?.tag;
  updBanner.value = null;
}

void _updCancelDownload() {
  _updCancelled = true; // وقف آمن: اللي نزل بيتحفظ وبيتكمل بعدين
  _updHc?.close(force: true);
}

void _updSetBanner(UpdBannerState st) {
  _updPending = st.info;
  if (_updDismissedTag == st.info.tag && !st.downloading) {
    updBanner.value = null;
    return;
  }
  updBanner.value = st;
}

/// فحص الملف الكامل قبل ما نقول «تثبيت» (زي verifyApk في Contacts):
/// نفس التطبيق + أحدث + نفس التوقيع. المعالج الأصلي في build.yml
/// (updVerifyApk) — لو مش موجود (build.yml ما اترفعش) منكسّرش الشريط.
Future<({bool ok, String message})> _updVerifyApk(String path) async {
  try {
    final r = await _updChan.invokeMethod('updVerifyApk', {'path': path});
    if (r is Map) {
      return (ok: r['ok'] == true, message: (r['message'] ?? '').toString());
    }
    return (ok: false, message: 'الملف مش APK سليم');
  } on MissingPluginException {
    return (ok: true, message: '');
  } catch (e) {
    return (ok: false, message: '$e');
  }
}

/// عرض الشريط لحالة نسخة معينة: كامل متفحص = «تثبيت»، ناقص = «استكمال X%».
Future<void> _updShowBanner(UpdInfo info, {String? error}) async {
  await _UpdDl.pruneOlderThan(info.tag, (a, b) => updIsNewer(b, a));
  final st = await _UpdDl.status(info.tag, info.apkUrl, info.size);
  if (st.done && st.path != null) {
    final v = await _updVerifyApk(st.path!);
    if (!v.ok) {
      // الملف الكامل طلع مش صالح: نمسحه علشان ميعرضش «تثبيت» تاني (زي Contacts)
      await _UpdDl._clear();
      _updSetBanner(UpdBannerState(info,
          total: info.size, error: 'الملف اللي نزل مش هيتسطب: ${v.message}'));
      return;
    }
    _updSetBanner(UpdBannerState(info,
        ready: true,
        progress: 1,
        received: st.got,
        total: st.total,
        error: error));
    return;
  }
  _updSetBanner(UpdBannerState(info,
      partial: st.got > 0,
      progress: st.total > 0 ? st.got / st.total : null,
      received: st.got,
      total: st.total,
      error: error));
}

/// اللي نزل قبل كده الأول (حتى لو مفيش نت) — قبل سؤال GitHub، زي Contacts.
Future<bool> _updRestoreBanner() async {
  await _UpdDl.pruneInstalled(kAppVersion, (a, b) => updIsNewer(b, a));
  final st = await _UpdDl.stored();
  if (st == null || !updIsNewer(kAppVersion, st.tag)) return false;
  await _updShowBanner(UpdInfo(
      tag: st.tag,
      label: updLabel(st.tag),
      apkUrl: st.url,
      pageUrl: 'https://github.com/$_updRepo/releases/tag/${st.tag}',
      size: st.total));
  return true;
}

/// تلقائي: أول ما التطبيق يفتح، وبعدها مرة كل ~6 ساعات بالكتير (لما يرجع
/// من الخلفية). الشريط ثابت في الشاشة الرئيسية ومبيقاطعش شغل.
Future<void> updAutoCheck(BuildContext context) async {
  if (_updChecking || _updDownloading) return;
  if (updParseVersion(kAppVersion) == null) return; // نسخة تجريبية
  _updChecking = true;
  try {
    await _updRestoreBanner(); // اللي نزل قبل كده الأول (حتى لو مفيش نت)
    final now = DateTime.now();
    if (_updLastCheck != null &&
        now.difference(_updLastCheck!) < const Duration(hours: 6)) {
      return;
    }
    _updLastCheck = now;
    final info = await updFetchLatest();
    if (info != null && info.apkUrl != null && updIsNewer(kAppVersion, info.tag)) {
      await _updShowBanner(info); // أحدث من اللي نازلة = هي اللي بتتعرض
    } else if (info != null) {
      _updPending = null;
      updBanner.value = null; // اتثبّت خلاص أو مفيش أحدث
    }
    // info == null: GitHub مش واصل — الشريط المسترجع بيفضل زي ما هو
  } finally {
    _updChecking = false;
  }
}

/// يدوي من الإعدادات «دوّر على تحديث»: بيظهر الشريط من جديد حتى لو اتقفل بـ✕.
Future<void> updManualCheck(BuildContext context) async {
  if (_updDownloading || _updChecking) return;
  _updDismissedTag = null;
  final m = ScaffoldMessenger.maybeOf(context);
  m?.showSnackBar(
    const SnackBar(
      content: Text('بدوّر على تحديث…'),
      duration: Duration(seconds: 2),
    ),
  );
  _updChecking = true;
  UpdInfo? info;
  try {
    await _updRestoreBanner();
    info = await updFetchLatest();
    _updLastCheck = DateTime.now();
  } finally {
    _updChecking = false;
  }
  if (!context.mounted) return;
  m?.hideCurrentSnackBar();
  if (info == null) {
    if (updBanner.value != null) {
      m?.showSnackBar(SnackBar(
          content: Text(
              'التحديث ${updBanner.value!.info.label} موجود في الشاشة الرئيسية')));
    } else {
      m?.showSnackBar(
        const SnackBar(
          content: Text('مقدرتش أوصل لـ GitHub دلوقتي، جرّب تاني بعد شوية'),
        ),
      );
    }
    return;
  }
  if (!updIsNewer(kAppVersion, info.tag) || info.apkUrl == null) {
    if (updParseVersion(kAppVersion) != null) {
      updBanner.value = null;
      _updPending = null;
    }
    m?.showSnackBar(
      SnackBar(
        content: Text(
          updParseVersion(kAppVersion) == null
              ? 'النسخة دي تجريبية (من غير رقم) — آخر نسخة ${info.label}'
              : 'إنت على آخر نسخة ${updLabel(kAppVersion)}',
        ),
      ),
    );
    return;
  }
  await _updShowBanner(info);
  if (context.mounted) {
    m?.showSnackBar(SnackBar(
        content: Text('في تحديث ${info.label} — هتلاقيه في الشاشة الرئيسية')));
  }
}

Future<void> _updOpenInBrowser(UpdInfo info) async {
  try {
    await _updChan.invokeMethod('updOpenUrl', {
      'url': info.apkUrl ?? info.pageUrl,
    });
  } catch (_) {}
}

/// بيستنى لحد ما المستخدم يرجع للتطبيق (بعد صفحة «مصادر غير معروفة»).
Future<void> _updWaitResume() {
  final c = Completer<void>();
  late final AppLifecycleListener l;
  l = AppLifecycleListener(
    onResume: () {
      if (!c.isCompleted) c.complete();
      l.dispose();
    },
  );
  return c.future.timeout(
    const Duration(minutes: 5),
    onTimeout: () => l.dispose(),
  );
}

/// v20: بيتنادى قبل شاشة التسطيب مباشرة (نسخة احتياطية «قبل التحديث»).
Future<void> Function(String toVersion)? updBeforeInstall;

/// تنزيل/استكمال من الشريط (التقدم والإلغاء في الشريط نفسه زي Contacts)،
/// ولما يخلص بيتحقق من الملف وبيفتح التثبيت؛ لو ما اتثبّتش الشريط بيفضل
/// «التحديث vX اتنزل» + «تثبيت» لحد ما يتثبّت فعلاً.
Future<void> _updDownloadAndInstall(BuildContext context, UpdInfo info) async {
  if (info.apkUrl == null || _updDownloading) return;
  _updDismissedTag = null;
  await _UpdDl.pruneOlderThan(info.tag, (a, b) => updIsNewer(b, a));
  final st = await _UpdDl.status(info.tag, info.apkUrl, info.size);
  String? path = st.done ? st.path : null;
  var got = st.got;
  var total = st.total;
  if (path == null) {
    _updDownloading = true;
    _updCancelled = false;
    // الحالة بتتحفظ من بداية التنزيل (مش بعد ما يخلص) علشان لو التطبيق
    // اتقفل في النص الشريط يرجع بالنسبة اللي وصلها.
    if (st.path != null) {
      await _UpdDl._save(info.tag, info.apkUrl!, total, got, st.path!, false);
    }
    _updSetBanner(UpdBannerState(info,
        downloading: true,
        progress: total > 0 ? got / total : null,
        received: got,
        total: total));
    try {
      final res = await _UpdDl.download(
        tag: info.tag,
        url: info.apkUrl!,
        size: info.size,
        onProgress: (p) {
          final cur = updBanner.value;
          if (cur != null && cur.downloading) {
            updBanner.value = cur.copy(
                progress: p,
                received: (p != null && total > 0)
                    ? (p * total).round()
                    : cur.received);
          }
        },
        isCancelled: () => _updCancelled,
        onClient: (c) => _updHc = c,
      );
      path = res.file?.path;
      got = res.got;
      total = res.total;
    } catch (_) {
      final st2 = await _UpdDl.status(info.tag, info.apkUrl, info.size);
      got = st2.got;
      total = st2.total;
      path = st2.done ? st2.path : null;
    } finally {
      _updDownloading = false;
      _updHc = null;
    }
  }
  final pct = total > 0 ? (got * 100 ~/ total) : 0;
  if (path == null) {
    if (_updCancelled) {
      await _updShowBanner(info); // ناقص من غير خطأ (زي Contacts)
    } else if (got > 0) {
      await _updShowBanner(info,
          error:
              'التنزيل وقف عند $pct% — دوس «استكمال التحميل» وهنكمّل من مكان ما وقف.');
    } else {
      _updSetBanner(UpdBannerState(info,
          total: total,
          error: 'مش قادر ينزل التحديث، اتأكد من النت وجرّب تاني.'));
    }
    return;
  }
  // كامل: فحص الحزمة/النسخة/التوقيع قبل ما نقول «تثبيت» (زي Contacts)
  final v = await _updVerifyApk(path);
  if (!v.ok) {
    await _UpdDl._clear();
    _updSetBanner(UpdBannerState(info,
        total: info.size, error: 'الملف مش هيتسطب: ${v.message}'));
    return;
  }
  _updSetBanner(UpdBannerState(info,
      ready: true, progress: 1, received: got, total: total));
  if (!context.mounted) return;
  await _updInstall(context, info, path);
}

/// التثبيت من الملف اللي نزل (من غير تنزيل تاني) + إعادة فحص قبل الفتح.
Future<void> _updInstall(
    BuildContext context, UpdInfo info, String path) async {
  final v = await _updVerifyApk(path);
  if (!v.ok) {
    await _UpdDl._clear();
    _updSetBanner(UpdBannerState(info,
        total: info.size, error: 'الملف مش هيتسطب: ${v.message}'));
    return;
  }
  String? error;
  try {
    var can = await _updChan.invokeMethod<bool>('updCanInstall') ?? true;
    if (!can) {
      _updSetBanner(UpdBannerState(info,
          ready: true,
          progress: 1,
          received: updBanner.value?.received ?? 0,
          total: updBanner.value?.total ?? info.size,
          error:
              'اسمح للتطبيق إنه يسطّب من الشاشة اللي هتفتح، وبعدين دوس «تثبيت» تاني.'));
      await _updChan.invokeMethod('updOpenUnknownSources');
      await _updWaitResume();
      can = await _updChan.invokeMethod<bool>('updCanInstall') ?? true;
      if (!can) return; // الشريط بيفضل «اتنزل» + «تثبيت»
    }
    try {
      await updBeforeInstall?.call(info.tag);
    } catch (_) {}
    try {
      await _updChan.invokeMethod('updInstall', {'path': path});
    } catch (_) {
      // مسار الملف الثابت مش مقبول عند المثبّت؟ ننسخه لكاش التطبيق ونثبّت منه
      // (النسخة الثابتة في Download بتفضل زي ما هي)
      final dir = await _updChan.invokeMethod<String>('updCacheDir');
      if (dir == null || dir.isEmpty) rethrow;
      final cf = File('$dir/${_UpdDl.fileName(info.tag)}');
      if (!cf.existsSync() || cf.lengthSync() != File(path).lengthSync()) {
        await File(path).copy(cf.path);
      }
      await _updChan.invokeMethod('updInstall', {'path': cf.path});
    }
  } catch (_) {
    error =
        'التحديث اتنزل، بس التسطيب محتاج تسمح للتطبيق إنه يسطّب. دوس «تثبيت» تاني ووافق.';
  }
  // ما اتثبّتش لسه: الشريط بيفضل ظاهر «اتنزل» + «تثبيت» (وبيختفي بعد
  // التثبيت فعلاً لما pruneInstalled ينضّف الحالة في الفتحة الجاية)
  final cur = updBanner.value;
  if (cur != null && cur.info.tag == info.tag) {
    updBanner.value =
        cur.copy(ready: true, error: error, clearError: error == null);
  }
}
