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

void main() {
  WidgetsFlutterBinding.ensureInitialized();
  runApp(const A2RTeamApp());
}

class A2RTeamApp extends StatelessWidget {
  const A2RTeamApp({super.key});

  @override
  Widget build(BuildContext context) {
    return MaterialApp(
      title: 'A2R Team',
      debugShowCheckedModeBanner: false,
      theme: ThemeData(
        useMaterial3: true,
        brightness: Brightness.dark,
        scaffoldBackgroundColor: const Color(0xFF0F172A),
        colorScheme: const ColorScheme.dark(
          primary: Color(0xFF22C55E),
          secondary: Color(0xFF38BDF8),
          surface: Color(0xFF1E293B),
          error: Color(0xFFEF4444),
        ),
        appBarTheme: const AppBarTheme(
          backgroundColor: Color(0xFF0F172A),
          elevation: 0,
          centerTitle: true,
          titleTextStyle: TextStyle(
            fontSize: 20,
            fontWeight: FontWeight.bold,
            color: Colors.white,
          ),
        ),
      ),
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
    this.gov = 'الإسكندرية',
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
        gov: j['gov'] ?? 'الإسكندرية',
        showInJokerTable: j['showInJokerTable'] ?? (j['role'] == 'جوكر'),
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
      );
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
    this.gov = 'الإسكندرية',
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
        unit: j['unit'] ?? 'أبيس',
        gov: j['gov'] ?? 'الإسكندرية',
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

const List<String> baseUnitNames = [
  'أبيس',
  'برج العرب',
  'مديرية الأمن',
  'مجمع خدمات مصر',
  'منفذ ميناء إسكندرية',
  'المنتزه',
  'محرم بك',
  'العجمي',
  'القباري',
  'مصطفى كامل',
];

const List<String> teamUnitNames = [
  ...baseUnitNames,
  'تناوب أبيس/برج العرب',
  'تناوب أبيس/محرم بك',
  'تغطيات',
  'الإسكندرية',
];

// القوة التشغيلية المطلوبة لكل وحدة
const Map<String, int> unitRequiredHeadcount = {
  'المنتزه': 3,
  'أبيس': 3,
  'برج العرب': 3,
  'محرم بك': 2,
  'العجمي': 2,
  'مجمع خدمات مصر': 1,
  'القباري': 1,
  'مصطفى كامل': 1,
  'مديرية الأمن': 1,
  'منفذ ميناء إسكندرية': 1,
};

// وحدات فرد واحد (أولوية قصوى للتغطية)
const List<String> singleStaffUnits = [
  'مجمع خدمات مصر',
  'القباري',
  'مصطفى كامل',
  'مديرية الأمن',
  'منفذ ميناء إسكندرية',
];

// وحدات لا يجتمع منها أكثر من وحدة في نفس الأسبوع للمشرف
const List<String> mutuallyExclusiveSupervisorUnits = [
  'برج العرب',
  'العجمي',
  'القباري',
  'مديرية الأمن',
  'المنتزه',
];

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

DateTime getNearestSaturday(DateTime d) {
  int diff = (d.weekday == DateTime.saturday) ? 0 : (d.weekday % 7) + 1;
  if (d.weekday == DateTime.sunday) diff = 1;
  return DateTime(d.year, d.month, d.day).subtract(Duration(days: diff));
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

/// رصيد الموظف في سنة معيّنة (الرصيد بيبدأ من جديد كل ١ يناير):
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
  return ra <= 2 || rc <= 2;
}

int usedLeaveInYear(
    Employee emp, List<DailyRecord> records, String type, int year) {
  return records.where((r) {
    if (r.employeeId != emp.id || r.type != type) return false;
    final dt = DateTime.tryParse(r.date);
    return dt != null && dt.year == year;
  }).length;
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
Future<List<int>> renderTableImagePng({
  required List<String> headers,
  required List<List<String>> rows,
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
      final bg = isHeader
          ? headerBg
          : ((r - 1) % 2 == 0 ? stripeBg : Colors.white);
      canvas.drawRect(rect, Paint()..color = bg);
      canvas.drawRect(rect, borderPaint);
      final text = isHeader
          ? headers[c]
          : (c < rows[r - 1].length ? rows[r - 1][c] : '');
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

/// بيحفظ صورة الشيت جنب ملف الإكسل. لو حصل أي خطأ بيرجع null
/// والإكسل بيتصدر عادي من غير الصورة.
Future<String?> saveSheetImage({
  required Directory dir,
  required String xlsxFileName,
  required List<String> headers,
  required List<List<String>> rows,
}) async {
  try {
    final png = await renderTableImagePng(headers: headers, rows: rows);
    final imgName = xlsxFileName.replaceAll(RegExp(r'\.xlsx$'), '.png');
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
    backgroundColor: const Color(0xFF1E293B),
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
              const Icon(Icons.description_rounded,
                  color: Color(0xFF22C55E), size: 28),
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
                          const TextStyle(fontSize: 12, color: Colors.white60),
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
              backgroundColor: const Color(0xFF22C55E),
              foregroundColor: Colors.black,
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
            const Divider(height: 1, color: Colors.white24),
            const SizedBox(height: 14),
            FilledButton.icon(
              style: FilledButton.styleFrom(
                backgroundColor: const Color(0xFF22C55E),
                foregroundColor: Colors.black,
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

String? matchUnitKeyGlobal(String rawUnit) {
  final norm = normalizeAr(rawUnit
      .replaceAll('(تغطية)', '')
      .replaceAll('(احتياطي)', '')
      .replaceAll('(طوارئ)', '')
      .replaceAll('(تكليف)', '')
      .trim());
  if (norm.isEmpty) return null;
  for (final unitKey in unitRequiredHeadcount.keys) {
    final kNorm = normalizeAr(unitKey);
    if (norm == kNorm || norm.contains(kNorm)) {
      return unitKey;
    }
  }
  return null;
}

String fullUnitNameForManPower(String rawUnit) {
  final trimmed = rawUnit.trim();
  if (trimmed.isEmpty) return '';
  final norm = normalizeAr(trimmed);
  // لو مكتوبة بالفعل "وحدة مرور" أو "وحده مرور" أو "مجمع" أو "منفذ" أو "وحدة ق.م" أو "تناوب" أو "جوكر" أو "تغطيات" أو "الإسكندرية"
  if (norm.startsWith('وحده مرور') ||
      norm.startsWith('وحده ق.م') ||
      norm.startsWith('مجمع') ||
      norm.startsWith('منفذ') ||
      norm.contains('تناوب') ||
      norm.contains('جوكر') ||
      norm.contains('تغطيات') ||
      norm == normalizeAr('الإسكندرية')) {
    return trimmed;
  }
  if (norm == normalizeAr('مصطفى كامل')) {
    return 'وحدة ق.م مصطفى كامل';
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
/// اللي ثابت في الكود: شكل القواعد نفسها (التناوب، أبيس ٣ أيام للمشرف، الميناء مرة في الشهر...).
// ==================== CUSTOM RULES (قواعد بيضيفها المستخدم) ====================

const String kRuleCover = 'cover';
const String kRuleForbid = 'forbid';
const String kRuleFixedDay = 'fixedDay';
const String kRuleNotTogether = 'notTogether';
const String kRuleLink = 'link';
const String kRuleGroup = 'group';
const String kRuleApart = 'apart';
const String kRuleDayOff = 'dayOff';
const String kRulePinUnit = 'pinUnit';
const String kRuleMaxCover = 'maxCover';

const Map<String, String> kCustomRuleTypeLabels = {
  kRuleLink: 'ربط: إذا غاب موظف عن وحدته يحلّ محلّه الموظف المرتبط به',
  kRuleGroup: 'مجموعة: عدة موظفين يعملون كفريق واحد',
  kRuleCover: 'تغطية: يغطّي الموظف وحدة معيّنة عند وجود إجازة فيها',
  kRuleForbid: 'منع: عدم توزيع الموظف في وحدة معيّنة',
  kRuleFixedDay: 'يوم ثابت: يُوزَّع الموظف في وحدة محددة في يوم محدد',
  kRuleNotTogether:
      'عدم الإجازة معًا: تنبيه إذا أخذ موظفان إجازة في اليوم نفسه',
  kRuleApart:
      'عدم الجمع في وحدة واحدة: تنبيه إذا وُزّع موظفان في الوحدة نفسها',
  kRuleDayOff: 'يوم راحة: لا يُوزَّع الموظف في يوم محدد من الأسبوع',
  kRulePinUnit: 'تثبيت في وحدة: يبقى الموظف في وحدة واحدة طوال الأسبوع',
  kRuleMaxCover: 'حد أقصى للتغطية: لا يغطّي الموظف أكثر من عدد محدد من الأيام في الأسبوع',
};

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
  int maxDays; // الحد الأقصى لأيام التغطية في الأسبوع (لقاعدة الحد الأقصى بس)
  // للمجموعة (تيم واحد): اسمها وأعضاءها واختياراتها
  String label;
  List<String> members;
  bool optCover; // يغطوا بعض: لو واحد إجازة جوكر من المجموعة ياخد مكانه
  bool optMove; // يتحركوا مع بعض: لو واحد راح يغطي وحدة الباقيين يروحوا معاه
  bool optNoLeave; // مايبقوش إجازة مع بعض (تنبيه)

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
    this.optCover = true,
    this.optMove = false,
    this.optNoLeave = true,
  }) : members = members ?? <String>[];

  Map<String, dynamic> toJson() => {
        'id': id,
        'type': type,
        'enabled': enabled,
        'person': person,
        'person2': person2,
        'unit': unit,
        'weekday': weekday,
        if (type == kRuleMaxCover) 'maxDays': maxDays,
        if (type == kRuleGroup) ...{
          'label': label,
          'members': members,
          'optCover': optCover,
          'optMove': optMove,
          'optNoLeave': optNoLeave,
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
        optMove: j['optMove'] == true,
        optNoLeave: j['optNoLeave'] != false,
      );

  CustomRule copy() => CustomRule.fromJson(toJson());

  /// كل الأسماء اللي في القاعدة.
  List<String> get allNames =>
      [person, person2, ...members].where((e) => e.trim().isNotEmpty).toList();

  /// القاعدة كاملة ولا لسه ناقصها حاجة؟
  bool get isComplete {
    if (type == kRuleGroup) {
      final uniq = <String>[];
      for (final m in members) {
        if (!uniq.any((u) => sameShort(u, m))) uniq.add(m);
      }
      return uniq.length >= 2 && (optCover || optMove || optNoLeave);
    }
    if (person.trim().isEmpty) return false;
    if (type == kRuleDayOff) return true;
    if (type == kRuleMaxCover) return maxDays >= 1;
    if (type == kRuleNotTogether || type == kRuleLink || type == kRuleApart) {
      return person2.trim().isNotEmpty && !sameShort(person, person2);
    }
    return unit.trim().isNotEmpty;
  }

  String get describe {
    final p = shortName(person);
    switch (type) {
      case kRuleLink:
        return '$p مرتبط بـ${shortName(person2)}: إذا غاب ${shortName(person2)} عن وحدته، يحلّ $p محلّه';
      case kRuleApart:
        return 'لا يُوزَّع $p و${shortName(person2)} في الوحدة نفسها (تنبيه)';
      case kRuleGroup:
        final opts = [
          if (optCover) 'يغطّي بعضهم بعضًا',
          if (optMove) 'ينتقلون معًا',
          if (optNoLeave) 'لا يأخذون إجازة معًا',
        ];
        final nm = label.trim().isEmpty ? 'مجموعة' : 'مجموعة «${label.trim()}»';
        return '$nm: ${members.map(shortName).join('، ')}'
            '${opts.isEmpty ? '' : ' — ${opts.join(' / ')}'}';
      case kRuleCover:
        return 'يغطّي $p $unit عند وجود إجازة فيها';
      case kRuleForbid:
        return 'لا يُوزَّع $p في $unit';
      case kRuleFixedDay:
        return 'يُوزَّع $p يوم ${arabicWeekdays[weekday - 1]} في $unit';
      case kRuleNotTogether:
        return 'لا يأخذ $p و${shortName(person2)} إجازة في اليوم نفسه';
      case kRuleDayOff:
        return 'يوم ${arabicWeekdays[weekday - 1]} راحة لـ$p (لا يُوزَّع)';
      case kRulePinUnit:
        return 'يبقى $p في $unit طوال الأسبوع';
      case kRuleMaxCover:
        return 'لا يغطّي $p أكثر من $maxDays ${maxDays == 1 ? 'يوم' : 'أيام'} في الأسبوع';
    }
    return p;
  }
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
}) {
  final active = rules.where((r) => r.enabled && r.isComplete).toList();
  if (active.isEmpty) return;

  String? keyFor(String person) {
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

  // 0) يوم راحة: لا يُوزَّع الموظف ذلك اليوم (يصبح احتياطي).
  // الأولوية للقواعد الأساسية والسجلات: من عليه سجل أو تغطية أساسية لا يُلمس.
  bool offToday(String k) => active.any((r) =>
      r.type == kRuleDayOff &&
      r.weekday == dt.weekday &&
      sameShort(r.person, k));
  for (final r in active.where((r) => r.type == kRuleDayOff)) {
    if (r.weekday != dt.weekday) continue;
    final k = keyFor(r.person);
    if (k == null || recordDriven(k)) continue;
    final cur = dayMap[k] ?? '';
    if (cur == 'إجازة' || cur.contains('(')) continue;
    dayMap[k] = 'احتياطي';
  }

  // 1) يوم ثابت: بس لو الجوكر في مكانه الأساسي (مش متحرك لتغطية)
  for (final r in active.where((r) => r.type == kRuleFixedDay)) {
    if (r.weekday != dt.weekday) continue;
    final k = keyFor(r.person);
    if (k == null || recordDriven(k) || offToday(k)) continue;
    if (dayMap[k] != bases[k]) continue;
    dayMap[k] = r.unit;
  }

  // 1ب) تثبيت في وحدة: يبقى في الوحدة طوال الأسبوع (إن كان في مكانه الأساسي)
  for (final r in active.where((r) => r.type == kRulePinUnit)) {
    final k = keyFor(r.person);
    if (k == null || recordDriven(k) || offToday(k)) continue;
    if (dayMap[k] != bases[k]) continue;
    dayMap[k] = r.unit;
  }

  // 2) تغطية: الوحدة فيها إجازة ومحدش بيغطيها
  for (final r in active.where((r) => r.type == kRuleCover)) {
    final uk = unitKey(r.unit);
    if (uk == 'مجمع خدمات مصر' && dt.weekday == DateTime.saturday) continue;
    final leaves = dayRecs
        .where((x) => isLeaveType(x.type) && matchUnitKeyGlobal(x.unit) == uk)
        .toList();
    if (leaves.isEmpty) continue;
    if (leaves.every((x) => x.coveredBy.trim().isNotEmpty)) continue;
    final k = keyFor(r.person);
    if (k == null || recordDriven(k) || offToday(k)) continue;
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
    if (recordDriven(k) || offToday(k)) return false;
    final cur = dayMap[k] ?? '';
    if (cur == 'إجازة' || cur.contains('(')) return false;
    return cur == bases[k];
  }

  bool unitCoveredByJoker(String uk, String except) => dayMap.entries.any((e) =>
      e.key != except &&
      e.value.contains('تغطية') &&
      matchUnitKeyGlobal(e.value) == uk);

  bool closedToday(String uk) =>
      uk == 'مجمع خدمات مصر' && dt.weekday == DateTime.saturday;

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
      if (lv.isEmpty) continue;
      final uk = matchUnitKeyGlobal(lv.first.unit);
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
    final k = keyFor(r.person);
    if (k == null || recordDriven(k)) continue;
    final cur = dayMap[k] ?? '';
    if (cur == 'إجازة') continue;
    if (matchUnitKeyGlobal(cur) == unitKey(r.unit) ||
        normalizeAr(cur) == normalizeAr(r.unit)) {
      dayMap[k] = 'احتياطي';
    }
  }

  // 4) حد أقصى للتغطية: بعد استنفاد الأيام يعود الموظف إلى مكانه الأساسي.
  // التغطية المسجلة في اليومية (coveredBy) لا تُلغى، لكنها تُحتسب.
  if (coverUsed != null) {
    for (final r in active.where((r) => r.type == kRuleMaxCover)) {
      final k = keyFor(r.person);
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
}

/// تنبيهات «مايبقوش إجازة مع بعض» ليوم معيّن.
List<String> notTogetherWarnings(
    String dateIso, List<DailyRecord> records, TeamRules rules) {
  final out = <String>[];
  final dayLeaves =
      records.where((r) => r.date == dateIso && isLeaveType(r.type)).toList();
  for (final r in rules.custom) {
    if (!r.enabled || r.type != kRuleNotTogether || !r.isComplete) continue;
    final a = dayLeaves.any((x) => sameShort(x.employeeName, r.person));
    final b = dayLeaves.any((x) => sameShort(x.employeeName, r.person2));
    if (a && b) {
      out.add(
          '${shortName(r.person)} و${shortName(r.person2)} الاتنين إجازة في نفس اليوم');
    }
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
      final a = people.any((p) => sameShort(p['name'] ?? '', r.person));
      final b = people.any((p) => sameShort(p['name'] ?? '', r.person2));
      if (a && b) {
        out.add(
            '${shortName(r.person)} و${shortName(r.person2)} الاتنين في $unit');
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

class TeamRules {
  // جوكر العجمي المثبت
  String ajamiJoker;
  String ajamiJokerUnit;
  String ajamiJokerAltUnit;
  List<String> ajamiChain;
  // جوكر أبيس ووحدات تغطيته وقت الإجازة فقط
  String abisJoker;
  String abisJokerBase;
  List<String> abisJokerCovers;
  // جوكر محرم بك/المنتزه ووحدات تغطيته وقت الإجازة فقط
  String moharamJoker;
  List<String> moharamJokerCovers;
  // جوكر المنتزه
  String montazaJoker;
  String montazaJokerUnit;
  String montazaJokerAltUnit;
  // التناوب أبيس/برج العرب
  String rotationLead;
  List<String> partners;
  // أساسي محرم بك اللي جوكر محرم بك مربوط بيه
  String moharamBasic;
  // موظف خدمات مصر اللي بيكون في أبيس يوم السبت
  String saturdayAbisName;
  // المشرف: الوحدات اللي ميتجمعش منها أكتر من واحدة في الأسبوع، والوحدات المرنة
  List<String> supExclusive;
  List<String> supFlex;
  // جواكر شيت الشركة (٤ بالظبط زي القالب). فاضية = أول ٤ في جدول الجواكر.
  List<String> companyJokers;
  // قواعد إضافية بيضيفها المستخدم من شاشة القواعد (زرار «قاعدة جديدة»)
  List<CustomRule> custom;
  // أسماء لنفس الشخص: الاسم القديم ← الاسم الصح (بتتملا من البيانات، مش من الكود)
  Map<String, String> aliases;
  // رصيد الإجازات لكل الموظفين لكل سنة: {"2027": {"annual": 21, "casual": 7}}
  Map<String, Map<String, int>> yearBalances;

  /// الأسماء مش مكتوبة في الكود (المستودع عام) — بتيجي من النسخة الاحتياطية.
  /// أسماء الوحدات بس هي اللي ليها قيمة افتراضية.
  TeamRules({
    this.ajamiJoker = '',
    this.ajamiJokerUnit = 'العجمي',
    this.ajamiJokerAltUnit = 'برج العرب',
    List<String>? ajamiChain,
    this.abisJoker = '',
    this.abisJokerBase = 'أبيس',
    List<String>? abisJokerCovers,
    this.moharamJoker = '',
    List<String>? moharamJokerCovers,
    this.montazaJoker = '',
    this.montazaJokerUnit = 'المنتزه',
    this.montazaJokerAltUnit = 'منفذ ميناء إسكندرية',
    this.rotationLead = '',
    List<String>? partners,
    this.moharamBasic = '',
    this.saturdayAbisName = '',
    List<String>? supExclusive,
    List<String>? supFlex,
    List<String>? companyJokers,
    List<CustomRule>? custom,
    Map<String, String>? aliases,
    Map<String, Map<String, int>>? yearBalances,
  })  : ajamiChain = ajamiChain ?? <String>[],
        abisJokerCovers = abisJokerCovers ?? ['مصطفى كامل', 'مجمع خدمات مصر'],
        moharamJokerCovers = moharamJokerCovers ?? ['القباري', 'مديرية الأمن'],
        partners = partners ?? <String>[],
        supExclusive =
            supExclusive ?? List<String>.from(mutuallyExclusiveSupervisorUnits),
        supFlex = supFlex ?? ['محرم بك', 'مجمع خدمات مصر', 'مصطفى كامل'],
        companyJokers = companyJokers ?? <String>[],
        custom = custom ?? <CustomRule>[],
        aliases = aliases ?? <String, String>{},
        yearBalances = yearBalances ?? <String, Map<String, int>>{};

  /// هل في أي اسم متحدد في القواعد؟ (نسخة قديمة من غير قواعد = كله فاضي)
  bool get hasAnyPerson =>
      [
        ajamiJoker,
        abisJoker,
        moharamJoker,
        montazaJoker,
        rotationLead,
        moharamBasic,
        saturdayAbisName,
      ].any((e) => e.trim().isNotEmpty) ||
      ajamiChain.isNotEmpty ||
      partners.isNotEmpty ||
      companyJokers.isNotEmpty;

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
        'custom': custom.map((e) => e.toJson()).toList(),
        'aliases': aliases,
        'yearBalances': yearBalances,
      };

  factory TeamRules.fromJson(Map<String, dynamic>? j) {
    final d = TeamRules();
    if (j == null) return d;
    final m = legacyRulesRemap(j);
    dynamic g(String k) => m[k];
    String s(String k, String def) {
      final v = g(k);
      return (v is String && v.trim().isNotEmpty) ? v.trim() : def;
    }

    List<String> l(String k, List<String> def) {
      final v = g(k);
      if (v is List) {
        return v.map((e) => '$e'.trim()).where((e) => e.isNotEmpty).toList();
      }
      return def;
    }

    final customRaw = m['custom'];
    final aliasRaw = m['aliases'];
    return TeamRules(
      ajamiJoker: s('ajamiJoker', d.ajamiJoker),
      ajamiJokerUnit: s('ajamiJokerUnit', d.ajamiJokerUnit),
      ajamiJokerAltUnit: s('ajamiJokerAltUnit', d.ajamiJokerAltUnit),
      ajamiChain: l('ajamiChain', d.ajamiChain),
      abisJoker: s('abisJoker', d.abisJoker),
      abisJokerBase: s('abisJokerBase', d.abisJokerBase),
      abisJokerCovers: l('abisJokerCovers', d.abisJokerCovers),
      moharamJoker: s('moharamJoker', d.moharamJoker),
      moharamJokerCovers: l('moharamJokerCovers', d.moharamJokerCovers),
      montazaJoker: s('montazaJoker', d.montazaJoker),
      montazaJokerUnit: s('montazaJokerUnit', d.montazaJokerUnit),
      montazaJokerAltUnit: s('montazaJokerAltUnit', d.montazaJokerAltUnit),
      rotationLead: s('rotationLead', d.rotationLead),
      partners: l('partners', d.partners),
      moharamBasic: s('moharamBasic', d.moharamBasic),
      saturdayAbisName: s('saturdayAbisName', d.saturdayAbisName),
      supExclusive: l('supExclusive', d.supExclusive),
      supFlex: l('supFlex', d.supFlex),
      companyJokers: l('companyJokers', d.companyJokers),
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
    );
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
    ajamiChain = cl(ajamiChain);
    partners = cl(partners);
    companyJokers = cl(companyJokers);
    for (final r in custom) {
      r.person = c(r.person);
      r.person2 = c(r.person2);
      if (r.members.isNotEmpty) r.members = cl(r.members);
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
    r.ajamiChain = many(ajamiChain);
    r.partners = many(partners);
    r.companyJokers = many(companyJokers);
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
    ajamiChain = ajamiChain.map(f).toList();
    partners = partners.map(f).toList();
    companyJokers = companyJokers.map(f).toList();
    for (final c in custom) {
      c.person = f(c.person);
      c.person2 = f(c.person2);
      c.members = c.members.map(f).toList();
    }
  }

  TeamRules copy() => TeamRules.fromJson(
      jsonDecode(jsonEncode(toJson())) as Map<String, dynamic>);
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
    if (kept.role != 'جوكر' && e.role == 'جوكر') kept.role = 'جوكر';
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
List<String> companySheetJokers(List<String> jokerNames, TeamRules rules) {
  final picked = <String>[];
  for (final want in rules.companyJokers) {
    for (final n in jokerNames) {
      if (sameShort(n, want) && !picked.contains(n)) {
        picked.add(n);
        break;
      }
    }
    if (picked.length == 4) break;
  }
  if (picked.isEmpty) return jokerNames.take(4).toList();
  return picked;
}

// ==================== SMART JOKER ENGINE ====================

/// يحسب توزيع الجواكر الذكي ليوم واحد بناءً على قواعد الثبات والتغطية:
/// - كل جوكر ثابت في مكان واحد طول الأسبوع (ممنوع يوم هنا ويوم هناك)
/// - التغطية أولى من الثبات: إجازة في وحدة تسحب الجوكر المخصص لها
/// - جوكر العجمي وجوكر المنتزه مثبتين لحد تعيين أساسي تاني
/// - جوكر محرم بك مرتبط بتواجد أساسي محرم بك: الأساسي غايب ← الجوكر مكانه
/// - القباري ومديرية الأمن لجوكر محرم بك تغطية إجازة فقط
/// - خدمات مصر ومصطفى كامل لجوكر أبيس تغطية إجازة فقط
/// - إجازة جوكر العجمي: البدلاء بالترتيب ثم أي جوكر فاضي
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
  final R = (rules ?? currentRules)
      .resolvedFor([...jokerNames, ...employees.map((e) => e.name)]);
  final iso = formatDateIso(dt);
  final dayRecs = records.where((r) => r.date == iso).toList();
  final sat = getNearestSaturday(dt);
  var dayIdx = dt.difference(sat).inDays;
  if (dayIdx < 0 || dayIdx > 5) dayIdx = 0; // الجمعة خارج الجدول

  bool unitHasLeave(String unitKey) => dayRecs.any(
      (r) => isLeaveType(r.type) && matchUnitKeyGlobal(r.unit) == unitKey);

  final borgHasLeave = unitHasLeave('برج العرب');
  final abisHasLeave = unitHasLeave('أبيس');

  // هل الجوكر مشغول؟ (إجازة أو تكليف أو مغطي حدًا)
  bool isBusy(String name) {
    final nNorm = normalizeAr(shortName(name));
    return dayRecs.any((r) =>
        (normalizeAr(shortName(r.employeeName)) == nNorm &&
            (isLeaveType(r.type) || r.type == 'تكليف')) ||
        (r.coveredBy.isNotEmpty &&
            normalizeAr(shortName(r.coveredBy)) == nNorm));
  }

  bool isRotationLeadName(String n) => sameShort(n, R.rotationLead);
  bool isPartnerName(String n) => R.partners.any((p) => sameShort(n, p));

  final rotationLeadUnit = rotationSwapped ? 'برج العرب' : 'أبيس';
  final partnerUnit = rotationSwapped ? 'أبيس' : 'برج العرب';

  // إجازة جوكر العجمي ← سلسلة البدلاء بالترتيب ثم أي جوكر فاضي
  final ajamiJokerLeave = dayRecs.any((r) =>
      sameShort(r.employeeName, R.ajamiJoker) && isLeaveType(r.type));
  String? ajamiCoverNorm;
  if (ajamiJokerLeave) {
    for (final cand in R.ajamiChain) {
      final present = jokerNames.any((n) => sameShort(n, cand));
      // لو البرج فيها إجازة فجوكر التناوب وشريكه رايحين لها — نعدّيهم في السلسلة
      final takenByBorg =
          borgHasLeave && (isRotationLeadName(cand) || isPartnerName(cand));
      if (present && !isBusy(cand) && !takenByBorg) {
        ajamiCoverNorm = normalizeAr(shortName(cand));
        break;
      }
    }
    if (ajamiCoverNorm == null) {
      for (final n in jokerNames) {
        final nNorm = normalizeAr(shortName(n));
        if (sameShort(n, R.ajamiJoker)) continue;
        if (borgHasLeave && (isRotationLeadName(n) || isPartnerName(n))) continue;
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

  /// المكان الأساسي الثابت للجوكر (طول الأسبوع — التحرك للتغطية فقط).
  String baseFor(String name) {
    if (sameShort(name, R.ajamiJoker)) {
      // بعد تعيين أساسي تاني في العجمي يثبت في البرج
      return ajamiJokerPinned ? R.ajamiJokerUnit : R.ajamiJokerAltUnit;
    }
    if (sameShort(name, R.abisJoker)) return R.abisJokerBase;
    if (sameShort(name, R.moharamJoker)) {
      // المنتزه يومين بالتناوب "أسبوع وأسبوع": (السبت+الخميس) ثم (الأحد+الأربع)
      // مرساة: أسبوع ٢٨ نوفمبر ٢٠٢٦ = النمط الأول (السبت+الخميس)
      final weekNum = sat.difference(DateTime(2026, 11, 28)).inDays ~/ 7;
      final montazaDays = weekNum % 2 != 0 ? const [1, 4] : const [0, 5];
      return montazaDays.contains(dayIdx) ? 'المنتزه' : 'محرم بك';
    }
    if (sameShort(name, R.montazaJoker)) {
      // بعد تعيين حد مكانه في المنتزه يروح منفذ الميناء (والعجمي في أضيق الحدود)
      return montazaJokerPinned ? R.montazaJokerUnit : R.montazaJokerAltUnit;
    }
    if (isRotationLeadName(name)) return rotationLeadUnit;
    if (isPartnerName(name)) return partnerUnit;
    if (sameShort(name, R.moharamBasic)) return 'محرم بك';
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
      // خدمات مصر مغلقة يوم السبت
      if (u == 'مجمع خدمات مصر' && dt.weekday == DateTime.saturday) continue;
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
      final sub = tRec.penaltyReason.isNotEmpty ? tRec.penaltyReason : 'تغطية';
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
    // 4. بديل جوكر العجمي
    if (ajamiCoverNorm != null && nNorm == ajamiCoverNorm) {
      return '${R.ajamiJokerUnit} (تغطية)';
    }
    // 5. قاعدة التناوب: لو البرج فيها إجازة، جوكر التناوب وشريكه الاتنين في البرج
    if (isRotationLeadName(nNorm) || isPartnerName(nNorm)) {
      if (borgHasLeave) {
        return defaultUnit == 'برج العرب' ? 'برج العرب' : 'برج العرب (تغطية)';
      }
      return defaultUnit;
    }
    // 7. جوكر محرم بك: وحدات تغطيته وقت الإجازة فقط
    if (sameShort(nNorm, R.moharamJoker)) {
      final u = firstCoverWithLeave(R.moharamJokerCovers);
      if (u != null) return '$u (تغطية)';
      return defaultUnit;
    }
    // 8. جوكر أبيس: وحدات تغطيته وقت الإجازة فقط
    if (sameShort(nNorm, R.abisJoker)) {
      final u = firstCoverWithLeave(R.abisJokerCovers);
      if (u != null) return '$u (تغطية)';
      return defaultUnit;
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

  // جوكر محرم بك ↔ أساسي محرم بك: طول ما الأساسي مش في محرم بك، الجوكر يغطي محرم بك
  String? moharamBasicKey;
  String? moharamJokerKey;
  for (final k in dayMap.keys) {
    if (sameShort(k, R.moharamBasic)) moharamBasicKey = k;
    if (sameShort(k, R.moharamJoker)) moharamJokerKey = k;
  }

  // أساسي محرم بك يروح أبيس لو جوكر التناوب وشريكه الاتنين في البرج أو العجمي، أو أبيس نفسها فيها إجازة
  if (moharamBasicKey != null) {
    final curW = dayMap[moharamBasicKey] ?? '';
    if (curW == 'محرم بك' || curW == 'احتياطي') {
      var needAbisCover = abisHasLeave;
      if (!needAbisCover) {
        final pair = dayMap.keys
            .where((k) => isRotationLeadName(k) || isPartnerName(k))
            .toList();
        if (pair.isNotEmpty) {
          needAbisCover = pair.every((k) {
            final u = matchUnitKeyGlobal(dayMap[k] ?? '');
            return u == 'برج العرب' || u == 'العجمي';
          });
        }
      }
      if (needAbisCover) dayMap[moharamBasicKey] = 'أبيس (تغطية)';
    }
  }

  if (moharamJokerKey != null) {
    final moharamBasicStatus =
        moharamBasicKey != null ? (dayMap[moharamBasicKey] ?? 'محرم بك') : 'محرم بك';
    final moharamBasicInMoharam =
        moharamBasicStatus != 'إجازة' && matchUnitKeyGlobal(moharamBasicStatus) == 'محرم بك';
    if (!moharamBasicInMoharam) {
      final cur = dayMap[moharamJokerKey] ?? '';
      // لا نطغى على تكليف أو تغطية مسجلة للجوكر نفسه
      final isBase =
          cur.isEmpty || cur == 'المنتزه' || cur == 'محرم بك' || cur == 'احتياطي';
      if (isBase) dayMap[moharamJokerKey] = 'محرم بك (تغطية)';
    }
  }

  // حد أقصى للتغطية: نحسب أيام التغطية السابقة في نفس الأسبوع (السبت ← اليوم)
  var used = coverUsed;
  if (used == null &&
      R.custom.any((r) =>
          r.enabled && r.isComplete && r.type == kRuleMaxCover)) {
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
      rules: R.custom,
      dt: dt,
      dayRecs: dayRecs,
      linkEmployees: employees,
      coverUsed: used);
  return dayMap;
}


// ==================== SUPERVISOR ENGINE ====================

class SupervisorPlan {
  final List<SupervisorMove> moves;
  final int nextSeed;
  SupervisorPlan(this.moves, this.nextSeed);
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
  final R = (rules ?? currentRules)
      .resolvedFor([...jokerNames, ...employees.map((e) => e.name)]);
  var supSeed = seed;
  final weekKey = formatDateIso(weekStart);
  final currentMonth = weekStart.month;
  final currentYear = weekStart.year;

  // هل منفذ ميناء إسكندرية اتزار هذا الشهر في أسابيع أخرى؟
  bool portVisitedThisMonth = false;
  final prevWeekKey =
      formatDateIso(weekStart.subtract(const Duration(days: 7)));
  final prevUnits = <String>{};

  weeklySupervisors.forEach((wk, list) {
    if (wk == weekKey) return;
    for (final m in list) {
      final dt = DateTime.tryParse(m.date);
      if (dt != null &&
          dt.month == currentMonth &&
          dt.year == currentYear &&
          normalizeAr(m.unit).contains('منفذ')) {
        portVisitedThisMonth = true;
      }
      if (wk == prevWeekKey) {
        prevUnits.add(normalizeAr(m.unit));
      }
    }
  });

  // نختار وحدة واحدة فقط من الوحدات المتعارضة (بالتناوب مع تجنب وحدة الأسبوع اللي فات)
  final exclusiveAll = R.supExclusive.isNotEmpty
      ? R.supExclusive
      : List<String>.from(mutuallyExclusiveSupervisorUnits);
  final exclusiveCandidates =
      exclusiveAll.where((u) => !prevUnits.contains(normalizeAr(u))).toList();
  final chosenExclusive = exclusiveCandidates.isNotEmpty
      ? exclusiveCandidates[supSeed % exclusiveCandidates.length]
      : exclusiveAll[supSeed % exclusiveAll.length];

  // الوحدات المرنة المتاحة للـ 2 يوم التانيين
  final flexPool = <String>[...R.supFlex];
  if (!portVisitedThisMonth && (supSeed % 2 == 1)) {
    flexPool.insert(0, 'منفذ ميناء إسكندرية');
  }

  // قواعد المشرف:
  // (أ) ممنوع محرم بك يوم جوكر محرم بك موجود فيها
  // (ب) جوكر أبيس خارج أبيس (تغطية أو إجازة) ← المشرف يكون في أبيس يومها
  // (ج) السبت: المشرف ميروحش أبيس طول ما موظف خدمات مصر وجوكر أبيس الاتنين فيها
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
    return records.any((r) =>
        r.date == iso &&
        normalizeAr(r.employeeName).contains(n) &&
        r.type != 'تكليف' &&
        r.coveredBy.isEmpty);
  }

  final weekDates = List.generate(6, (d) => weekStart.add(Duration(days: d)));

  bool moharamOkOn(DateTime dt) {
    if (R.moharamJoker.trim().isEmpty) return true; // القاعدة ملغية
    final st = jokerStatusOn(R.moharamJoker, dt);
    return !(st != 'إجازة' && matchUnitKeyGlobal(st) == 'محرم بك');
  }

  String pickFlex(Set<String> used, DateTime dt, int offset) {
    for (var i = 0; i < flexPool.length; i++) {
      final cand = flexPool[(supSeed + offset + i) % flexPool.length];
      if (used.contains(cand)) continue;
      if (normalizeAr(cand) == normalizeAr('محرم بك') && !moharamOkOn(dt)) {
        continue;
      }
      return cand;
    }
    return 'أبيس';
  }

  final usedFlex = <String>{};
  final u1 = pickFlex(usedFlex, weekDates[3], 0);
  usedFlex.add(u1);
  final u2 = pickFlex(usedFlex, weekDates[5], 1);
  usedFlex.add(u2);
  supSeed++;

  // 3 أيام أبيس (السبت، الإثنين، الأربعاء) + 3 وحدات (الأحد، الثلاثاء، الخميس)
  // خدمات مصر أبداً مش يوم السبت لأن السبت دايماً أبيس
  final weekUnits = [
    'أبيس', // السبت
    chosenExclusive, // الأحد
    'أبيس', // الإثنين
    u1, // الثلاثاء
    'أبيس', // الأربعاء
    u2, // الخميس
  ];

  for (var d = 0; d < 6; d++) {
    final dt = weekDates[d];
    // (ب) ملغية لو مفيش جوكر أبيس متحدد
    final mSt =
        R.abisJoker.trim().isEmpty ? '' : jokerStatusOn(R.abisJoker, dt);
    final mUnit = matchUnitKeyGlobal(mSt);
    final abisJokerOutOfAbis = R.abisJoker.trim().isNotEmpty &&
        (mSt == 'إجازة' || (mUnit != '' && mUnit != 'أبيس'));
    final abisJokerCoveringInAbis = mSt == 'أبيس (تغطية)';
    // (ب)
    if (abisJokerOutOfAbis || abisJokerCoveringInAbis) {
      weekUnits[d] = 'أبيس';
      continue;
    }
    // (ج)
    if (dt.weekday == DateTime.saturday &&
        weekUnits[d] == 'أبيس' &&
        R.saturdayAbisName.trim().isNotEmpty) {
      final saturdayPersonAbsent = isAbsentOn(R.saturdayAbisName, dt);
      if (!saturdayPersonAbsent) {
        weekUnits[d] = pickFlex({'أبيس', ...weekUnits}, dt, d + 2);
      }
    }
  }

  final generated = List.generate(
    6,
    (d) => SupervisorMove(
      date: formatDateIso(weekStart.add(Duration(days: d))),
      supervisorName: supervisorName,
      unit: weekUnits[d],
      gov: 'الإسكندرية',
    ),
  );
  return SupervisorPlan(generated, supSeed);
}

// ==================== COMPANY SHEETS (القوالب) ====================
// الشيتات اللي بتروح الشركة: نفس القالب الأصلي بالظبط، بنملا الخانات بس.

/// شيت الجواكر للشركة — ٤ جواكر بالظبط زي القالب.
List<int> buildCompanyJokersSheetBytes({
  required List<int> templateBytes,
  required DateTime weekStart,
  required Map<String, Map<String, String>> data,
  required List<String> sheetJokers,
}) {
  final names = sheetJokers.take(4).toList();
  final Map<int, String> headerUpdates = {};
  for (int j = 0; j < names.length; j++) {
    headerUpdates[j + 4] = names[j];
  }

  final Map<int, Map<int, dynamic>> cellUpdates = {};
  for (int d = 0; d < 6; d++) {
    final dt = weekStart.add(Duration(days: d));
    final row = d + 2; // Excel 1-based: row 1 is header, row 2..7 are days
    final rowMap = <int, dynamic>{
      1: d + 1,
      2: formatArabicDate(dt),
      3: 'الإسكندرية',
    };
    for (int j = 0; j < names.length; j++) {
      final name = names[j];
      rowMap[j + 4] = data['$d']?[name] ?? '';
    }
    cellUpdates[row] = rowMap;
  }

  return patchXlsxTemplateBytes(
    templateBytes,
    cellUpdates,
    headerUpdates: headerUpdates,
    minCols: names.length + 3,
    minRows: 7,
  );
}

/// شيت المشرف للشركة — مشرف واحد، نفس القالب.
List<int> buildSupervisorSheetBytes({
  required List<int> templateBytes,
  required DateTime weekStart,
  required List<SupervisorMove> list,
}) {
  final Map<int, Map<int, dynamic>> cellUpdates = {};
  for (int d = 0; d < list.length; d++) {
    final dt = weekStart.add(Duration(days: d));
    final row = d + 2;
    cellUpdates[row] = {
      1: d + 1,
      2: formatArabicDate(dt),
      3: shortName(list[d].supervisorName),
      4: list[d].unit,
      5: list[d].gov,
    };
  }
  return patchXlsxTemplateBytes(
    templateBytes,
    cellUpdates,
    minCols: 5,
    minRows: list.length + 1,
  );
}

/// شيت ManPower — نفس أعمدة القالب، بنملا بس:
/// اعتيادي، عارضة، غياب، مرضي، جزاء إداري وسبب الجزاء.
/// (التأخير وجزاءات التأخير والملاحظات بتفضل فاضية — ليها تطبيق الشركة)
List<int> buildManPowerBytes({
  required List<int> templateBytes,
  required List<Employee> employees,
  required List<DailyRecord> periodRecords,
}) {
  final Map<int, Map<int, dynamic>> cellUpdates = {};
  for (int i = 0; i < employees.length; i++) {
    final emp = employees[i];
    final empRecs = periodRecords.where((r) => r.employeeId == emp.id).toList();
    final annual = empRecs.where((r) => r.type == 'اعتيادي').length;
    final casual = empRecs.where((r) => r.type == 'عارضة').length;
    final absent = empRecs.where((r) => r.type == 'غياب').length;
    final sick = empRecs.where((r) => r.type == 'مرضي').length;
    final adminPen = empRecs.where((r) => r.type == 'جزاء إداري').length;
    final reasons = empRecs
        .where((r) => r.type == 'جزاء إداري')
        .map((r) => r.penaltyReason.trim())
        .where((e) => e.isNotEmpty)
        .join(' / ');

    final row = i + 2;
    cellUpdates[row] = {
      1: i + 1,
      2: emp.name,
      3: fullUnitNameForManPower(emp.unit),
      4: emp.gov,
      5: annual,
      6: casual,
      7: absent,
      8: sick,
      9: '',
      10: '',
      11: adminPen,
      12: reasons,
      13: '',
    };
  }
  return patchXlsxTemplateBytes(
    templateBytes,
    cellUpdates,
    minCols: 13,
    minRows: employees.length + 1,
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

/// رقم مميز لكل تسطيبة — عشان نسخة النهارده من التسطيبة القديمة متتمسحش
/// لو التطبيق اتسطّب من جديد في نفس اليوم.
String currentInstallId = '';

/// شكل ملف النسخة الاحتياطية — نفس المفاتيح القديمة (متوافق في الاتجاهين)
/// + savedAt و rules (النسخة القديمة من التطبيق بتتجاهلهم عادي).
Map<String, dynamic> buildBackupPayload({
  required bool rotationSwapped,
  required int supSeed,
  required List<Employee> employees,
  required List<DailyRecord> records,
  required Map<String, Map<String, Map<String, String>>> weeklyJokers,
  required Map<String, List<SupervisorMove>> weeklySupervisors,
  required TeamRules rules,
}) =>
    {
      'rotationSwapped': rotationSwapped,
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
  for (final p in kExtraBackupFolders) {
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

/// نسخة تلقائية واحدة لكل يوم (بتتحدث طول اليوم)، ونحتفظ بآخر ١٤ يوم.
Future<File?> writeAutoBackup(Map<String, dynamic> payload) async {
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
    if (await f.exists()) await f.delete();
    await tmp.rename(f.path);
    await _pruneBackups(b, kAutoPrefix, kKeepAutoBackups);
    return f;
  } catch (_) {
    return null;
  }
}

Future<File?> writeSafetyBackup(Map<String, dynamic> payload) async {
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

  @override
  void initState() {
    super.initState();
    WidgetsBinding.instance.addObserver(this);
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
  }

  Map<String, dynamic> _payload() => buildBackupPayload(
        rotationSwapped: rotationSwapped,
        supSeed: supSmartSeed,
        employees: employees,
        records: records,
        weeklyJokers: weeklyJokers,
        weeklySupervisors: weeklySupervisors,
        rules: currentRules,
      );

  /// نسخة تلقائية بعد أي حفظ (بنستنى ٣ ثواني عشان التعديلات المتتالية تتجمع)
  void _scheduleAutoBackup() {
    _backupPending = true;
    _backupTimer?.cancel();
    _backupTimer = Timer(const Duration(seconds: 3), _runAutoBackup);
  }

  Future<void> _runAutoBackup() async {
    _backupTimer?.cancel();
    _backupPending = false;
    if (employees.isEmpty && records.isEmpty) return;
    await writeAutoBackup(_payload());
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
        backgroundColor: const Color(0xFF1E293B),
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
              child: const Text('بعدين')),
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
        .where((e) => e.role == 'جوكر')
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
    supSmartSeed = prefs.getInt('a2r_sup_seed') ?? 0;
    _freshInstall = empStr == null && recStr == null;
    currentInstallId = prefs.getString('a2r_install_id') ?? '';
    if (currentInstallId.isEmpty) {
      currentInstallId = DateTime.now().microsecondsSinceEpoch.toString();
      await prefs.setString('a2r_install_id', currentInstallId);
    }
    final rulesStr = prefs.getString('a2r_rules');
    if (rulesStr != null) {
      try {
        currentRules = TeamRules.fromJson(
            jsonDecode(rulesStr) as Map<String, dynamic>);
      } catch (_) {
        currentRules = TeamRules();
      }
    } else {
      currentRules = TeamRules();
    }

    if (empStr != null) {
      final list = jsonDecode(empStr) as List;
      employees = list.map((e) => Employee.fromJson(e)).toList();
    } else {
      employees = _defaultTeam();
    }

    if (recStr != null) {
      final list = jsonDecode(recStr) as List;
      records = list.map((e) => DailyRecord.fromJson(e)).toList();
    }

    if (jkrStr != null) {
      final raw = jsonDecode(jkrStr) as Map<String, dynamic>;
      weeklyJokers = raw.map((wk, days) => MapEntry(
            wk,
            (days as Map<String, dynamic>).map((d, mp) => MapEntry(
                  d,
                  (mp as Map<String, dynamic>)
                      .map((k, v) => MapEntry(k, v.toString())),
                )),
          ));
    }

    if (supStr != null) {
      final raw = jsonDecode(supStr) as Map<String, dynamic>;
      weeklySupervisors = raw.map((wk, list) => MapEntry(
            wk,
            (list as List).map((e) => SupervisorMove.fromJson(e)).toList(),
          ));
    }

    // توحيد الأسماء (حسب جدول الأسماء في القواعد) في البيانات القديمة
    final renamed = migratePersonNames(
        employees: employees,
        records: records,
        weeklyJokers: weeklyJokers,
        rules: currentRules);
    if (renamed > 0 && !_freshInstall) await _saveAll();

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
    await _runAutoBackup(); // نسخة اليوم
    await _checkManPowerReminder();
    await _showTodayLeaves();
  }

  // ---------- مين إجازة النهارده (أول ما التطبيق يفتح) ----------

  Map<String, String> _jokerDayMap(DateTime d) {
    final sat = getNearestSaturday(d);
    final wk = formatDateIso(sat);
    final idx = d.difference(sat).inDays;
    final Map<String, String>? saved =
        (idx >= 0 && idx < 6) ? (weeklyJokers[wk]?['$idx']) : null;
    return saved ??
        buildSmartDayJokerMap(
          dt: d,
          jokerNames: activeJokerNames,
          employees: employees,
          records: records,
          rotationSwapped: rotationSwapped,
        );
  }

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
        backgroundColor: const Color(0xFF1E293B),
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
                  const Text('✅ مفيش حد إجازة النهارده',
                      style: TextStyle(color: Color(0xFF22C55E)))
                else ...[
                  Text('إجازات النهارده (${leaves.length}):',
                      style: const TextStyle(fontWeight: FontWeight.bold)),
                  const SizedBox(height: 6),
                  ...leaves.map((r) {
                    final c = coverFor(r);
                    return Padding(
                      padding: const EdgeInsets.only(bottom: 6),
                      child: Text(
                        '• ${shortName(r.employeeName)} (${r.unit}) — ${r.type}'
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
                      '• ${shortName(r.employeeName)} ← ${r.unit}${r.penaltyReason.isEmpty ? '' : ' (${r.penaltyReason})'}',
                      style: const TextStyle(fontSize: 13))),
                ],
                if (short.isNotEmpty) ...[
                  const SizedBox(height: 10),
                  Container(
                    padding: const EdgeInsets.all(10),
                    decoration: BoxDecoration(
                      color: Colors.redAccent.withOpacity(0.15),
                      borderRadius: BorderRadius.circular(10),
                      border: Border.all(color: Colors.redAccent),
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
                      color: Colors.amber.withOpacity(0.15),
                      borderRadius: BorderRadius.circular(10),
                      border: Border.all(color: Colors.amber),
                    ),
                    child: Text('⚠️ ${warns.join('\n⚠️ ')}',
                        style: const TextStyle(fontSize: 13)),
                  ),
                ],
              ],
            ),
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, 'off'),
              child: const Text('متظهرش تاني',
                  style: TextStyle(fontSize: 12, color: Colors.white54))),
          FilledButton(
              onPressed: () => Navigator.pop(ctx, 'ok'),
              child: const Text('تمام')),
        ],
      ),
    );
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
    final periodEnd = DateTime(now.year, now.month, 20);
    final endIso = formatDateIso(periodEnd);
    final done = prefs.getString('a2r_mp_last') == endIso;
    final hidden = prefs.getString('a2r_mp_hide') == formatDateIso(now);
    final show = !done && !hidden && now.day >= 18 && now.day <= 25 &&
        records.isNotEmpty;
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
          backgroundColor: const Color(0xFF1E293B),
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
    await prefs.setInt('a2r_sup_seed', supSmartSeed);
    await prefs.setString('a2r_rules', jsonEncode(currentRules.toJson()));
    _scheduleAutoBackup();
  }

  /// يملأ أيام الأسبوع الناقصة بالتوليد الذكي ويحدّث يوم [dt] فقط،
  /// مع الحفاظ على التعديلات اليدوية في باقي أيام الأسبوع.
  void _materializeWeek(DateTime dt) {
    final sat = getNearestSaturday(dt);
    final wkKey = formatDateIso(sat);
    final dayIdx = dt.difference(sat).inDays;
    if (dayIdx < 0 || dayIdx >= 6) return;
    final existing = weeklyJokers[wkKey] ?? <String, Map<String, String>>{};
    final full = <String, Map<String, String>>{};
    for (var d = 0; d < 6; d++) {
      final dayDt = sat.add(Duration(days: d));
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
    weeklyJokers[wkKey] = full;
  }

  /// يطبّق محتوى نسخة احتياطية على التطبيق (نفس منطق الاسترجاع القديم).
  Future<void> _applyPayload(Map<String, dynamic> raw) async {
    if (raw['rotationSwapped'] != null) {
      rotationSwapped = raw['rotationSwapped'] == true;
    }
    if (raw['supSeed'] is int) {
      supSmartSeed = raw['supSeed'] as int;
    }
    if (raw['employees'] != null) {
      employees =
          (raw['employees'] as List).map((e) => Employee.fromJson(e)).toList();
    }
    if (raw['records'] != null) {
      records =
          (raw['records'] as List).map((e) => DailyRecord.fromJson(e)).toList();
    }
    if (raw['weeklyJokers'] != null) {
      weeklyJokers = parseWeeklyJokers(raw['weeklyJokers']);
    }
    if (raw['weeklySupervisors'] != null) {
      weeklySupervisors = parseWeeklySupervisors(raw['weeklySupervisors']);
    }
    _restoredWithoutRules = false;
    if (raw['rules'] is Map<String, dynamic>) {
      currentRules = TeamRules.fromJson(raw['rules'] as Map<String, dynamic>);
    }
    if (!currentRules.hasAnyPerson && employees.isNotEmpty) {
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
        backgroundColor: const Color(0xFF1E293B),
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
    final hasCurrent = records.isNotEmpty && !_freshInstall;
    final choice = await showDialog<String>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: const Color(0xFF1E293B),
        title: Text(title,
            style: const TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
        content: Column(
          mainAxisSize: MainAxisSize.min,
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Text(info.label,
                style: const TextStyle(
                    fontWeight: FontWeight.bold, color: Color(0xFF22C55E))),
            const SizedBox(height: 8),
            Text('${info.employees} فرد • ${info.records} سجل'),
            const SizedBox(height: 10),
            Text(
              hasCurrent
                  ? 'البيانات الحالية (${employees.length} فرد • ${records.length} سجل) هتتبدل بالنسخة دي. هنحفظ نسخة أمان من الحالي الأول في فولدر Backups.'
                  : 'البيانات دي هترجع في التطبيق.',
              style: const TextStyle(fontSize: 12, color: Colors.white70),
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
      if (hasCurrent) await writeSafetyBackup(_payload());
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
      backgroundColor: const Color(0xFF1E293B),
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
                        color: const Color(0xFF22C55E),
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
        backgroundColor: const Color(0xFF1E293B),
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
        backgroundColor: const Color(0xFF1E293B),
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
                leading: const Icon(Icons.table_view_rounded,
                    color: Color(0xFF22C55E)),
                title: Text(Uri.decodeComponent(name),
                    style: const TextStyle(fontSize: 13)),
                subtitle: Text(folder, style: const TextStyle(fontSize: 11)),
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
        backgroundColor: const Color(0xFF1E293B),
        title: Text('هنضيف ${fresh.length} فرد'),
        content: SizedBox(
          width: double.maxFinite,
          height: 300,
          child: ListView(
            children: fresh
                .map((e) => Text('• ${e.name} — ${e.unit} — ${e.role}',
                    style: const TextStyle(fontSize: 12)))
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

  Future<void> _openRules() async {
    await Navigator.of(context).push(MaterialPageRoute(
      builder: (_) => RulesScreen(
        rules: currentRules,
        peopleNames: employees
            .where((e) => e.role != 'مشرف')
            .map((e) => shortName(e.name))
            .toList(),
        jokerNames: activeJokerNames,
        onSave: (r) async {
          currentRules = r;
          await _saveAll();
          if (mounted) setState(() {});
          _snack('تم حفظ قواعد التوزيع');
        },
      ),
    ));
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
        employees: employees,
        records: records,
        jokerNames: activeJokerNames,
        weeklyJokers: weeklyJokers,
        rotationSwapped: rotationSwapped,
        onAdd: (r) async {
          // منع التكرار: نفس الفرد ونفس اليوم ونفس النوع (وللتكليف نفس الوحدة)
          final dup = records.any((e) =>
              e.employeeId == r.employeeId &&
              e.date == r.date &&
              e.type == r.type &&
              (r.type != 'تكليف' || e.unit == r.unit));
          if (dup) {
            _snack(
                'مسجلة بالفعل: ${r.type} لـ ${shortName(r.employeeName)} في هذا اليوم',
                isError: true);
            return;
          }
          _pushUndo('تسجيل ${r.type} لـ ${shortName(r.employeeName)}');
          setState(() {
            records.insert(0, r);
            final dt = DateTime.tryParse(r.date);
            if (dt != null) _materializeWeek(dt);
          });
          await _saveAll();
          final empMatch =
              employees.where((e) => e.id == r.employeeId).toList();
          if (empMatch.isNotEmpty) {
            final emp = empMatch.first;
            final yr = DateTime.tryParse(r.date)?.year ?? DateTime.now().year;
            if (r.type == 'اعتيادي') {
              final used = usedLeaveInYear(emp, records, 'اعتيادي', yr);
              if (used > annualBalanceFor(emp, yr)) {
                _snack(
                    'تنبيه: ${shortName(emp.name)} تجاوز رصيد الاعتيادي ($used/${annualBalanceFor(emp, yr)})',
                    isError: true);
                return;
              }
            } else if (r.type == 'عارضة') {
              final used = usedLeaveInYear(emp, records, 'عارضة', yr);
              if (used > casualBalanceFor(emp, yr)) {
                _snack(
                    'تنبيه: ${shortName(emp.name)} تجاوز رصيد العارضة ($used/${casualBalanceFor(emp, yr)})',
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
          _snack('تم تسجيل ${r.type} لـ ${shortName(r.employeeName)}',
              undo: true);
        },
        onAddMany: (list) async {
          _pushUndo('تسجيل ${list.length} يوم ${list.first.type} لـ ${shortName(list.first.employeeName)}');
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
            final yr = DateTime.tryParse(r0.date)?.year ?? DateTime.now().year;
            final used = usedLeaveInYear(e, records, r0.type, yr);
            final bal = r0.type == 'اعتيادي' ? annualBalanceFor(e, yr) : casualBalanceFor(e, yr);
            if (used > bal) warn = ' — تنبيه: تجاوز الرصيد ($used/$bal)';
          }
          final tw = <String>{
            for (final x in list) ...notTogetherWarnings(x.date, records, currentRules)
          };
          if (tw.isNotEmpty) warn += ' — ⚠️ ${tw.join(' / ')}';
          _snack(
              'تم تسجيل ${list.length} يوم ${r0.type} لـ ${shortName(r0.employeeName)}$warn',
              isError: warn.isNotEmpty,
              undo: true);
        },
        onUpdate: (id, rec) async {
          _pushUndo('تعديل سجل ${shortName(rec.employeeName)}');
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
        },
        onDelete: (id) async {
          final victim = records.where((e) => e.id == id).toList();
          if (victim.isNotEmpty) {
            _pushUndo('مسح ${victim.first.type} لـ ${shortName(victim.first.employeeName)}');
          }
          setState(() {
            final removed = records.where((e) => e.id == id).toList();
            records.removeWhere((e) => e.id == id);
            if (removed.isNotEmpty) {
              final dt = DateTime.tryParse(removed.first.date);
              if (dt != null) _materializeWeek(dt);
            }
          });
          await _saveAll();
          if (victim.isNotEmpty) _snack('تم مسح السجل', undo: true);
        },
        onNotify: _snack,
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
        onToggleRotation: () async {
          setState(() => rotationSwapped = !rotationSwapped);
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
      ),
      MonthlyTab(
        employees: employees,
        records: records,
        onNotify: _snack,
        onExported: _checkManPowerReminder,
      ),
      TeamTab(
        employees: employees,
        records: records,
        onChanged: () async {
          setState(() {});
          await _saveAll();
        },
        onBackup: () async {
          final dir = await getA2RDirectory();
          final file = File('${dir.path}/$kManualBackupName');
          await file.writeAsString(jsonEncode(_payload()));
          await _runAutoBackup();
          _snack('تم حفظ النسخة الاحتياطية في مجلد A2R Team');
          await Share.shareXFiles([XFile(file.path)],
              text: 'نسخة احتياطية A2R Team');
        },
        onRestore: _restoreBackup,
        storageOk: storageOk,
        onGrantStorage: _askStoragePermission,
        onOpenRules: _openRules,
        onOpenYearBalances: _openYearBalances,
        onImportExcel: _importFromExcel,
        onTeamTemplate: _exportTeamTemplate,
        onNotify: _snack,
      ),
    ];

    return Scaffold(
      body: Column(
        children: [
          if (_mpReminder && _tabIndex != 2)
            SafeArea(
              bottom: false,
              child: Material(
                color: Colors.amber.withOpacity(0.18),
                child: InkWell(
                  onTap: () => setState(() => _tabIndex = 2),
                  child: Padding(
                    padding: const EdgeInsets.fromLTRB(12, 6, 4, 6),
                    child: Row(
                      children: [
                        const Icon(Icons.notifications_active_rounded,
                            color: Colors.amber, size: 20),
                        const SizedBox(width: 8),
                        const Expanded(
                          child: Text(
                            'فاكرك: تقفيل الشهر (الفترة لحد يوم ٢٠) لسه ماتصدّرش شيت ManPower — اضغط هنا',
                            style: TextStyle(fontSize: 12),
                          ),
                        ),
                        IconButton(
                          tooltip: 'خبّيها النهارده',
                          visualDensity: VisualDensity.compact,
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
          Expanded(child: pages[_tabIndex]),
        ],
      ),
      bottomNavigationBar: NavigationBar(
        selectedIndex: _tabIndex,
        backgroundColor: const Color(0xFF1E293B),
        indicatorColor: const Color(0xFF22C55E).withOpacity(0.22),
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
    for (final unitKey in unitRequiredHeadcount.keys) {
      final kNorm = normalizeAr(unitKey);
      if (norm == kNorm || norm.contains(kNorm)) {
        return unitKey;
      }
    }
    return null;
  }

/// مين متواجد في كل وحدة في يوم معيّن (نفس منطق شاشة «المتواجدين في الوحدة»).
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
      for (final u in unitRequiredHeadcount.keys) u: []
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

    // 2) خريطة شيت الجواكر لهذا اليوم (لو محفوظة يدوياً نستخدمها، وإلا نحسبها ذكياً)
    final sat = getNearestSaturday(selectedDate);
    final wkKey = formatDateIso(sat);
    final dayIdx = selectedDate.difference(sat).inDays;
    final Map<String, String> jokerSheetDayMap =
        (dayIdx >= 0 && dayIdx < 6 && weeklyJokers.containsKey(wkKey) &&
                weeklyJokers[wkKey]?['$dayIdx'] != null)
            ? weeklyJokers[wkKey]!['$dayIdx']!
            : buildSmartDayJokerMap(
                dt: selectedDate,
                jokerNames: jokerNames,
                employees: employees,
                records: records,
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

    final isSat = selectedDate.weekday == DateTime.saturday;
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
          final isRot = normalizeAr(emp.unit).contains('تناوب');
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
      if (uNorm.contains('تغطيات') || uNorm.contains('الاسكندريه')) continue;

      // أولوية 4: قاعدة السبت (خدمات مصر -> أبيس)
      if (isSat && uNorm.contains('خدمات مصر')) {
        roster['أبيس']!.add({'name': sName, 'tag': 'قاعدة السبت'});
        placedNames.add(nameNorm);
        continue;
      }

      // أولوية 5: الوحدة الأساسية للموظف
      final unitKey = _matchUnitKey(emp.unit);
      if (unitKey != null) {
        roster[unitKey]!.add({
          'name': sName,
          'tag': emp.role == 'جوكر' ? 'جوكر ثابت' : 'أساسي',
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
  final isSat = date.weekday == DateTime.saturday;
  final out = <String>[];
  for (final unit in unitRequiredHeadcount.keys) {
    if (isSat && unit == 'مجمع خدمات مصر') continue;
    final req = unitRequiredHeadcount[unit] ?? 0;
    final present = roster[unit]?.length ?? 0;
    if (present < req) {
      out.add('${singleStaffUnits.contains(unit) ? '⚠️ ' : ''}$unit ($present/$req)');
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
    if (t.isEmpty) return 'الإسكندرية';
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
      showInJokerTable: role == 'جوكر',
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
  const example = ['مثال: محمد علي (السطر ده بيتجاهل)', 'أبيس', 'أساسي', '21', '7'];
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
  dirs.addAll(kExtraBackupFolders);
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
      final isSingle = singleStaffUnits
          .any((u) => normalizeAr(r.unit).contains(normalizeAr(u)));
      final isSatKhadamat = date.weekday == DateTime.saturday &&
          normalizeAr(r.unit).contains('خدمات مصر');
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
      final isSat = date.weekday == DateTime.saturday;
      for (final unit in unitRequiredHeadcount.keys) {
        if (isSat && unit == 'مجمع خدمات مصر') continue;
        final req = unitRequiredHeadcount[unit] ?? 0;
        final now = roster[unit]?.length ?? 0;
        final was = base[unit]?.length ?? 0;
        if (now < req && now < was) probs.add('ناقص: $unit ($now/$req)');
      }
    } catch (_) {}
  }
  return DayMark(dayRecs.length, probs.toSet().toList());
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

  static const _green = Color(0xFF22C55E);
  static const _blue = Color(0xFF38BDF8);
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
          Text(t, style: const TextStyle(fontSize: 11, color: Colors.white70)),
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
        backgroundColor: const Color(0xFF1E293B),
        insetPadding: const EdgeInsets.symmetric(horizontal: 14, vertical: 24),
        shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(22)),
        child: SingleChildScrollView(
          padding: const EdgeInsets.fromLTRB(14, 16, 14, 10),
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              Text(widget.title,
                  style: const TextStyle(fontSize: 13, color: Colors.white60)),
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
                                    fontSize: 12,
                                    fontWeight: FontWeight.bold,
                                    color: h == 'جمعة'
                                        ? Colors.white38
                                        : Colors.white70)),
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
                    _dot(Colors.white70, 'النهارده', ring: true),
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
                          style: const TextStyle(fontSize: 12)),
                      ...pm.problems.take(4).map((p) => Text('• $p',
                          style: const TextStyle(
                              fontSize: 11, color: Color(0xFFFCA5A5)))),
                      if (pm.problems.length > 4)
                        Text('و ${pm.problems.length - 4} كمان',
                            style: const TextStyle(
                                fontSize: 11, color: Color(0xFFFCA5A5))),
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
    Color text = enabled ? Colors.white : Colors.white24;
    if (m != null && m.hasProblem) {
      fill = _red.withOpacity(0.30);
      border = _red;
      text = const Color(0xFFFECACA);
    } else if (m != null && m.records > 0) {
      fill = _blue.withOpacity(0.22);
      border = _blue.withOpacity(0.6);
    }
    if (isToday && border == Colors.transparent) border = Colors.white70;
    if (isSel) {
      fill = (m != null && m.hasProblem) ? _red : _green;
      border = isToday ? Colors.white : fill;
      text = Colors.black;
    }
    if (d.weekday == DateTime.friday && !isSel && fill == null) {
      text = enabled ? Colors.white38 : Colors.white24;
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

class DailyTab extends StatefulWidget {
  final List<Employee> employees;
  final List<DailyRecord> records;
  final List<String> jokerNames;
  final Map<String, Map<String, Map<String, String>>> weeklyJokers;
  final bool rotationSwapped;
  final Future<void> Function(DailyRecord) onAdd;
  final Future<void> Function(String) onDelete;
  final Future<void> Function(List<DailyRecord>) onAddMany;
  final Future<void> Function(String, DailyRecord) onUpdate;
  final void Function(String, {bool isError}) onNotify;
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
    this.onShowToday,
    this.onUndo,
  });

  @override
  State<DailyTab> createState() => _DailyTabState();
}

class _DailyTabState extends State<DailyTab> {
  DateTime selectedDate = DateTime.now();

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
    final isOff =
        selectedDate.weekday == DateTime.saturday && unit == 'مجمع خدمات مصر';
    final req = isOff ? 0 : (unitRequiredHeadcount[unit] ?? 0);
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
      backgroundColor: const Color(0xFF1E293B),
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
                    ? 'تعديل التغطية (مكان ${shortName(r.employeeName)})'
                    : 'تعديل سجله النهارده: ${r.type}'),
                onTap: () => Navigator.pop(c, 'edit:${r.id}'),
              ),
            if (emps.isNotEmpty) ...[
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
              const Padding(
                padding: EdgeInsets.all(16),
                child: Text('الاسم ده مش موجود في التيم',
                    style: TextStyle(color: Colors.white60)),
              ),
            const SizedBox(height: 8),
          ],
        ),
      ),
    );
    if (choice == null || !mounted) return;
    if (sheetCtx.mounted) Navigator.pop(sheetCtx);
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
    final jokerFirst = candidates.where((e) => e.role == 'جوكر').toList();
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
      backgroundColor: const Color(0xFF1E293B),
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
                        ? const Color(0xFF38BDF8).withOpacity(0.2)
                        : members.length >= req
                            ? const Color(0xFF22C55E).withOpacity(0.2)
                            : Colors.redAccent.withOpacity(0.2),
                    borderRadius: BorderRadius.circular(10),
                  ),
                  child: Text(
                    isOff ? 'إجازة رسمية' : '${members.length} / $req',
                    style: TextStyle(
                      fontWeight: FontWeight.bold,
                      color: isOff
                          ? const Color(0xFF38BDF8)
                          : members.length >= req
                              ? const Color(0xFF22C55E)
                              : Colors.redAccent,
                    ),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 6),
            Text(
              '${weekdayName(selectedDate)} - ${formatArabicDate(selectedDate)}',
              style: const TextStyle(fontSize: 12, color: Colors.white60),
            ),
            const SizedBox(height: 4),
            Row(
              children: [
                const Expanded(
                  child: Text('اضغط على أي اسم عشان تعدّله النهارده',
                      style: TextStyle(fontSize: 11, color: Colors.white38)),
                ),
                TextButton.icon(
                  onPressed: () => _rosterAddPerson(ctx, unit, members),
                  icon: const Icon(Icons.person_add_alt_1_rounded, size: 18),
                  label: const Text('ضيف حد هنا'),
                ),
              ],
            ),
            const Divider(height: 22, color: Colors.white12),
            if (members.isEmpty)
              Padding(
                padding: const EdgeInsets.symmetric(vertical: 20),
                child: Center(
                  child: Text(
                    isOff
                        ? 'الوحدة إجازة رسمية اليوم'
                        : 'لا يوجد أفراد متواجدين في هذه الوحدة حالياً',
                    style: const TextStyle(color: Colors.white60),
                  ),
                ),
              )
            else
              Flexible(
                child: ListView.separated(
                  shrinkWrap: true,
                  itemCount: members.length,
                  separatorBuilder: (_, __) =>
                      const Divider(height: 1, color: Colors.white10),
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
                            ? Colors.amber.withOpacity(0.2)
                            : isRot
                                ? const Color(0xFF38BDF8).withOpacity(0.2)
                                : const Color(0xFF22C55E).withOpacity(0.2),
                        child: Text(
                          '${i + 1}',
                          style: const TextStyle(
                              fontSize: 12, fontWeight: FontWeight.bold),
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
                              ? Colors.amber.withOpacity(0.18)
                              : isRot
                                  ? const Color(0xFF38BDF8).withOpacity(0.18)
                                  : Colors.white10,
                          borderRadius: BorderRadius.circular(8),
                        ),
                        child: Text(
                          tag,
                          style: TextStyle(
                            fontSize: 11,
                            fontWeight: FontWeight.bold,
                            color: isCov
                                ? Colors.amber
                                : isRot
                                    ? const Color(0xFF38BDF8)
                                    : Colors.white70,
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
    if (selectedDate.weekday == DateTime.saturday) {
      sb.writeln(
          'ℹ️ *ملاحظة السبت:* خدمات مصر إجازة رسمية${currentRules.saturdayAbisName.isEmpty ? '' : ' (${shortName(currentRules.saturdayAbisName)} في أبيس)'}');
    }
    if (dayRecords.isEmpty) {
      sb.writeln('✅ *التمام مكتمل — لا توجد إجازات أو غيابات اليوم*');
    } else {
      sb.writeln('📋 *الإجازات والحالات (${dayRecords.length}):*');
      for (final r in dayRecords) {
        final cov = r.coveredBy.isNotEmpty
            ? ' ← تغطية: *${shortName(r.coveredBy)}*'
            : '';
        final note = r.notes.isNotEmpty ? ' (${r.notes})' : '';
        sb.writeln(
            '🔹 *${shortName(r.employeeName)}* (${r.unit}) — ${r.type}$cov$note');
      }
    }
    if (selectedDate.weekday != DateTime.friday && widget.jokerNames.isNotEmpty) {
      final sat = getNearestSaturday(selectedDate);
      final idx = selectedDate.difference(sat).inDays;
      final jm = widget.weeklyJokers[formatDateIso(sat)]?['$idx'] ??
          buildSmartDayJokerMap(
            dt: selectedDate,
            jokerNames: widget.jokerNames,
            employees: widget.employees,
            records: widget.records,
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

  /// تأكيد قبل مسح سجل من اليومية — المسح بضغطة واحدة كان بدون رجعة.
  void _confirmDeleteRecord(DailyRecord r) {
    final dt = DateTime.tryParse(r.date);
    showDialog(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: const Color(0xFF1E293B),
        title: const Text('تأكيد المسح',
            style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
        content: Text(
            'مسح "${r.type}" لـ ${shortName(r.employeeName)}${dt != null ? ' يوم ${weekdayName(dt)} ${formatArabicDate(dt)}' : ''}؟'),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx),
              child: const Text('إلغاء')),
          FilledButton(
            style: FilledButton.styleFrom(
                backgroundColor: const Color(0xFFDC2626)),
            onPressed: () async {
              Navigator.pop(ctx);
              await widget.onDelete(r.id);
            },
            child: const Text('مسح'),
          ),
        ],
      ),
    );
  }

  /// أيام الفترة من غير الجمعة (الجمعة إجازة رسمية ومش بتتحسب).
  List<DateTime> _rangeDays(DateTime from, DateTime to) {
    final out = <DateTime>[];
    var d = DateTime(from.year, from.month, from.day);
    final end = DateTime(to.year, to.month, to.day);
    while (!d.isAfter(end)) {
      if (d.weekday != DateTime.friday) out.add(d);
      d = d.add(const Duration(days: 1));
    }
    return out;
  }

  /// سجل موجود لنفس الشخص في نفس اليوم يتعارض مع الجديد
  /// (نفس النوع، أو إجازة/غياب فوق إجازة/غياب).
  DailyRecord? _conflictFor(String empId, String date, String type,
      {String? ignoreId, String? unit}) {
    for (final e in widget.records) {
      if (e.id == ignoreId) continue;
      if (e.employeeId != empId || e.date != date) continue;
      if (e.type == type && (type != 'تكليف' || e.unit == unit)) return e;
      if (isLeaveType(e.type) && isLeaveType(type)) return e;
    }
    return null;
  }

  /// بيرجع true بعد ما الحفظ يخلص فعلاً (عشان شاشة المتواجدين تتحدّث).
  Future<bool> _openAddDialog(
      {DailyRecord? editing,
      Employee? presetEmp,
      String? presetType,
      String? presetTaskUnit}) {
    if (widget.employees.isEmpty) {
      widget.onNotify('التيم فاضي — رجّع النسخة الاحتياطية أو ضيف الأفراد من «التيم» الأول',
          isError: true);
      return Future.value(false);
    }
    final done = Completer<bool>();
    var saving = false;
    void finish() {
      if (!done.isCompleted) done.complete(true);
    }

    Employee selectedEmp = presetEmp ?? widget.employees.first;
    if (editing != null) {
      final m = widget.employees.where((e) => e.id == editing.employeeId);
      if (m.isEmpty) {
        widget.onNotify('الفرد ده اتمسح من التيم — امسح السجل وسجّله من جديد',
            isError: true);
        return Future.value(false);
      }
      selectedEmp = m.first;
    }
    DateTime recordDate = editing != null
        ? (DateTime.tryParse(editing.date) ?? selectedDate)
        : selectedDate;
    String selectedType = editing?.type ?? presetType ?? 'اعتيادي';
    String coveredBy = editing?.coveredBy ?? '';
    String taskUnit =
        (presetTaskUnit != null && baseUnitNames.contains(presetTaskUnit))
            ? presetTaskUnit
            : baseUnitNames.first;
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
    final jokers = widget.employees
        .where((e) => e.role == 'جوكر' || e.showInJokerTable)
        .map((e) => shortName(e.name))
        .toSet()
        .toList();

    showModalBottomSheet<void>(
      context: context,
      isScrollControlled: true,
      backgroundColor: const Color(0xFF1E293B),
      shape: const RoundedRectangleBorder(
        borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
      ),
      builder: (ctx) => StatefulBuilder(
        builder: (ctx, setModal) {
          final yr = recordDate.year;
          final usedAnnual =
              usedLeaveInYear(selectedEmp, widget.records, 'اعتيادي', yr);
          final usedCasual =
              usedLeaveInYear(selectedEmp, widget.records, 'عارضة', yr);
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
                            markFor: _markFor,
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
                          style: const TextStyle(fontSize: 12),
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
                    items: widget.employees
                        .map((e) => DropdownMenuItem(
                              value: e,
                              child: Text('${shortName(e.name)} (${e.unit})'),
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
                            ? Colors.redAccent.withOpacity(0.18)
                            : Colors.white.withOpacity(0.05),
                        borderRadius: BorderRadius.circular(10),
                        border: Border.all(
                            color:
                                lowWarning ? Colors.redAccent : Colors.white12),
                      ),
                      child: Text(
                        'رصيد $yr المتبقي: اعتيادي ($remAnnual / ${annualBalanceFor(selectedEmp, yr)}) • عارضة ($remCasual / ${casualBalanceFor(selectedEmp, yr)})${lowWarning ? '\n⚠️ تنبيه: الرصيد منتهي!' : ''}',
                        style: TextStyle(
                          fontSize: 12,
                          color: lowWarning ? Colors.redAccent : Colors.white70,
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
                            ? Colors.amber
                            : const Color(0xFF22C55E),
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
                            markFor: _markFor,
                            title: 'لحد يوم',
                          );
                          if (picked != null) setModal(() => toDate = picked);
                        },
                        icon: const Icon(Icons.event_rounded, size: 16),
                        label: Text(
                            'لحد: ${weekdayName(toDate)} ${toDate.day}/${toDate.month}'),
                      ),
                      Builder(builder: (_) {
                        final days = _rangeDays(recordDate, toDate);
                        final taken = days
                            .where((d) =>
                                _conflictFor(selectedEmp.id, formatDateIso(d),
                                    selectedType) !=
                                null)
                            .length;
                        return Padding(
                          padding: const EdgeInsets.symmetric(vertical: 6),
                          child: Text(
                            'هيتسجل ${days.length - taken} يوم ${selectedType} (من غير الجمعة)${taken > 0 ? ' • $taken يوم متسجل قبل كده هيتعدّى' : ''}',
                            style: const TextStyle(
                                fontSize: 12,
                                fontWeight: FontWeight.bold,
                                color: Color(0xFF22C55E)),
                          ),
                        );
                      }),
                    ],
                    const SizedBox(height: 6),
                  ],
                  if (isTask) ...[
                    const Padding(
                      padding: EdgeInsets.only(bottom: 6),
                      child: Text(
                        'نوع التكليف:',
                        style: TextStyle(fontSize: 12, color: Colors.white70),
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
                              ? Colors.redAccent
                              : st == 'احتياطي'
                                  ? const Color(0xFF38BDF8)
                                  : Colors.amber,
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
                      items: baseUnitNames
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
                      decoration: const InputDecoration(
                        labelText: 'تغطية بواسطة (اختياري)',
                        border: OutlineInputBorder(),
                      ),
                      items: [
                        const DropdownMenuItem(
                            value: '', child: Text('بدون تغطية')),
                        ...jokers.map(
                            (j) => DropdownMenuItem(value: j, child: Text(j))),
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
                      DailyRecord build(DateTime d, String id) => DailyRecord(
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
                          );
                      final baseId =
                          DateTime.now().millisecondsSinceEpoch.toString();
                      // فترة: سجل لكل يوم من غير الجمعة، ونعدّي الأيام المتسجلة
                      if (editing == null &&
                          multiDay &&
                          isLeaveType(selectedType)) {
                        final days = _rangeDays(recordDate, toDate)
                            .where((d) =>
                                _conflictFor(selectedEmp.id, formatDateIso(d),
                                    selectedType) ==
                                null)
                            .toList();
                        if (days.isEmpty) {
                          widget.onNotify('كل الأيام دي متسجلة قبل كده',
                              isError: true);
                          return;
                        }
                        final list = <DailyRecord>[
                          for (var i = 0; i < days.length; i++)
                            build(days[i], '${baseId}_$i'),
                        ];
                        setState(() => selectedDate = recordDate);
                        saving = true;
                        Navigator.pop(ctx);
                        await widget.onAddMany(list);
                        finish();
                        return;
                      }
                      final rec = build(recordDate, editing?.id ?? baseId);
                      final clash = _conflictFor(
                          rec.employeeId, rec.date, rec.type,
                          ignoreId: editing?.id, unit: rec.unit);
                      if (clash != null) {
                        final replace = await showDialog<bool>(
                          context: ctx,
                          builder: (dctx) => AlertDialog(
                            backgroundColor: const Color(0xFF1E293B),
                            title: const Text('متسجل قبل كده'),
                            content: Text(
                                '${shortName(clash.employeeName)} متسجل له «${clash.type}» في اليوم ده.\nتعدّل السجل القديم بالبيانات الجديدة؟'),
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
                        setState(() => selectedDate = recordDate);
                        saving = true;
                        Navigator.pop(ctx);
                        if (editing != null) await widget.onDelete(editing.id);
                        await widget.onUpdate(clash.id,
                            build(recordDate, clash.id));
                        finish();
                        return;
                      }
                      setState(() => selectedDate = recordDate);
                      saving = true;
                      Navigator.pop(ctx);
                      if (editing != null) {
                        await widget.onUpdate(editing.id, rec);
                      } else {
                        await widget.onAdd(rec);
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

  @override
  Widget build(BuildContext context) {
    final iso = formatDateIso(selectedDate);
    final dayRecords = widget.records.where((r) => r.date == iso).toList();
    final conflicts = _detectDailyConflicts(dayRecords);
    final unitRoster = _computeUnitRoster(dayRecords);
    final isSat = selectedDate.weekday == DateTime.saturday;

    return Scaffold(
      appBar: AppBar(
        title: const Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          mainAxisSize: MainAxisSize.min,
          children: [
            Text('A2R Team • اليومية'),
            Text('الإصدار $kAppVersion',
                style: TextStyle(fontSize: 11, color: Colors.white54)),
          ],
        ),
        actions: [
          if (widget.onUndo != null)
            IconButton(
              tooltip: 'تراجع عن آخر تعديل',
              icon: const Icon(Icons.undo_rounded, color: Colors.amber),
              onPressed: widget.onUndo,
            ),
          if (widget.onShowToday != null)
            IconButton(
              tooltip: 'مين إجازة النهارده',
              icon: const Icon(Icons.event_busy_rounded,
                  color: Color(0xFF38BDF8)),
              onPressed: widget.onShowToday,
            ),
          IconButton(
            tooltip: 'ابعت ملخص اليوم واتساب',
            icon: const Icon(Icons.share_rounded, color: Color(0xFF22C55E)),
            onPressed: () => _copyDailyWhatsApp(dayRecords),
          ),
        ],
      ),
      floatingActionButton: FloatingActionButton.extended(
        onPressed: () => _openAddDialog(),
        backgroundColor: const Color(0xFF22C55E),
        foregroundColor: Colors.black,
        icon: const Icon(Icons.add_rounded),
        label: const Text('تسجيل حالة',
            style: TextStyle(fontWeight: FontWeight.bold)),
      ),
      body: Column(
        children: [
          Container(
            margin: const EdgeInsets.fromLTRB(16, 12, 16, 8),
            padding: const EdgeInsets.symmetric(horizontal: 16, vertical: 12),
            decoration: BoxDecoration(
              gradient: const LinearGradient(
                colors: [Color(0xFF1E293B), Color(0xFF0F172A)],
              ),
              borderRadius: BorderRadius.circular(18),
              border: Border.all(color: Colors.white12),
            ),
            child: Row(
              mainAxisAlignment: MainAxisAlignment.spaceBetween,
              children: [
                Column(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    Text(
                      weekdayName(selectedDate),
                      style: const TextStyle(
                          color: Color(0xFF22C55E),
                          fontWeight: FontWeight.bold),
                    ),
                    Text(
                      formatArabicDate(selectedDate),
                      style: const TextStyle(
                          fontSize: 18, fontWeight: FontWeight.bold),
                    ),
                  ],
                ),
                FilledButton.tonalIcon(
                  onPressed: () async {
                    final picked = await showArabicDatePicker(
                      context: context,
                      initialDate: selectedDate,
                      markFor: _markFor,
                    );
                    if (picked != null) setState(() => selectedDate = picked);
                  },
                  icon: const Icon(Icons.calendar_month_rounded),
                  label: const Text('تغيير اليوم'),
                ),
              ],
            ),
          ),
          // لوحة قوة الوحدات اليومية (Headcount Dashboard)
          SizedBox(
            height: 54,
            child: ListView.separated(
              padding: const EdgeInsets.symmetric(horizontal: 16, vertical: 4),
              scrollDirection: Axis.horizontal,
              itemCount: unitRequiredHeadcount.length,
              separatorBuilder: (_, __) => const SizedBox(width: 8),
              itemBuilder: (_, i) {
                final unit = unitRequiredHeadcount.keys.elementAt(i);
                final req = (isSat && unit == 'مجمع خدمات مصر')
                    ? 0
                    : unitRequiredHeadcount[unit]!;
                final members = unitRoster[unit] ?? [];
                final present = members.length;
                final isOff = isSat && unit == 'مجمع خدمات مصر';
                final isOk = present >= req;
                final bg = isOff
                    ? const Color(0xFF38BDF8).withOpacity(0.15)
                    : isOk
                        ? const Color(0xFF22C55E).withOpacity(0.15)
                        : Colors.redAccent.withOpacity(0.18);
                final fg = isOff
                    ? const Color(0xFF38BDF8)
                    : isOk
                        ? const Color(0xFF22C55E)
                        : Colors.redAccent;
                return InkWell(
                  borderRadius: BorderRadius.circular(12),
                  onTap: () => _openUnitRosterSheet(unit, req, isOff, members),
                  child: Container(
                    padding:
                        const EdgeInsets.symmetric(horizontal: 12, vertical: 6),
                    decoration: BoxDecoration(
                      color: bg,
                      borderRadius: BorderRadius.circular(12),
                      border: Border.all(color: fg.withOpacity(0.5)),
                    ),
                    child: Row(
                      mainAxisSize: MainAxisSize.min,
                      children: [
                        Text(
                          unit,
                          style: const TextStyle(
                              fontSize: 12, fontWeight: FontWeight.bold),
                        ),
                        const SizedBox(width: 6),
                        Text(
                          isOff ? 'إجازة' : '$present/$req',
                          style: TextStyle(
                              fontSize: 12,
                              fontWeight: FontWeight.bold,
                              color: fg),
                        ),
                      ],
                    ),
                  ),
                );
              },
            ),
          ),
          if (isSat)
            Container(
              margin: const EdgeInsets.symmetric(horizontal: 16, vertical: 4),
              padding: const EdgeInsets.all(10),
              decoration: BoxDecoration(
                color: const Color(0xFF38BDF8).withOpacity(0.15),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: const Color(0xFF38BDF8)),
              ),
              child: Row(
                children: [
                  const Icon(Icons.info_outline,
                      color: Color(0xFF38BDF8), size: 18),
                  const SizedBox(width: 8),
                  Expanded(
                    child: Text(
                      'قاعدة السبت: مجمع خدمات مصر إجازة رسمية${currentRules.saturdayAbisName.isEmpty ? '' : '، و${shortName(currentRules.saturdayAbisName)} متواجد في أبيس (+1)'}.',
                      style: const TextStyle(fontSize: 12),
                    ),
                  ),
                ],
              ),
            ),
          if (selectedDate.weekday != DateTime.friday)
            Builder(builder: (_) {
              final short = <String>[];
              unitRequiredHeadcount.forEach((unit, req0) {
                final off = isSat && unit == 'مجمع خدمات مصر';
                if (off) return;
                final have = (unitRoster[unit] ?? []).length;
                if (have < req0) {
                  final single = singleStaffUnits.contains(unit);
                  short.add('${single ? '⚠️ ' : ''}$unit ($have/$req0)');
                }
              });
              if (short.isEmpty) return const SizedBox.shrink();
              return Container(
                margin: const EdgeInsets.symmetric(horizontal: 16, vertical: 4),
                padding: const EdgeInsets.all(10),
                decoration: BoxDecoration(
                  color: Colors.redAccent.withOpacity(0.12),
                  borderRadius: BorderRadius.circular(12),
                  border: Border.all(color: Colors.redAccent.withOpacity(0.7)),
                ),
                child: Row(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    const Icon(Icons.groups_2_rounded,
                        color: Colors.redAccent, size: 18),
                    const SizedBox(width: 6),
                    Expanded(
                      child: Text(
                        'وحدات ناقصة النهارده: ${short.join('، ')}${short.any((x) => x.startsWith('⚠️')) ? '\n⚠️ = وحدة فرد واحد (أولوية التغطية)' : ''}',
                        style: const TextStyle(fontSize: 12),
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
                color: Colors.redAccent.withOpacity(0.15),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: Colors.redAccent),
              ),
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: conflicts
                    .map((c) => Padding(
                          padding: const EdgeInsets.only(bottom: 4),
                          child: Row(
                            children: [
                              const Icon(Icons.warning_amber_rounded,
                                  color: Colors.redAccent, size: 18),
                              const SizedBox(width: 6),
                              Expanded(
                                  child: Text(c,
                                      style: const TextStyle(fontSize: 12))),
                            ],
                          ),
                        ))
                    .toList(),
              ),
            ),
          Expanded(
            child: dayRecords.isEmpty
                ? const Center(
                    child: Text(
                      'لا توجد إجازات أو حالات مسجلة في هذا اليوم',
                      style: TextStyle(color: Colors.white54),
                    ),
                  )
                : ListView.builder(
                    padding: const EdgeInsets.fromLTRB(16, 8, 16, 90),
                    itemCount: dayRecords.length,
                    itemBuilder: (_, i) {
                      final r = dayRecords[i];
                      return Card(
                        color: const Color(0xFF1E293B),
                        margin: const EdgeInsets.only(bottom: 10),
                        shape: RoundedRectangleBorder(
                            borderRadius: BorderRadius.circular(16)),
                        child: ListTile(
                          title: Text(shortName(r.employeeName),
                              style:
                                  const TextStyle(fontWeight: FontWeight.bold)),
                          subtitle: Text(
                            '${r.unit} • ${r.type}${r.coveredBy.isNotEmpty ? ' • تغطية: ${shortName(r.coveredBy)}' : ''}${r.notes.isNotEmpty ? '\n${r.notes}' : ''}',
                          ),
                          onTap: () => _openAddDialog(editing: r),
                          leading: const Icon(Icons.edit_note_rounded,
                              color: Colors.white38),
                          trailing: IconButton(
                            icon: const Icon(Icons.delete_outline,
                                color: Colors.redAccent),
                            onPressed: () => _confirmDeleteRecord(r),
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

// ==================== 2. WEEKLY TAB ====================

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
  final Future<void> Function() onToggleRotation;
  final Future<void> Function(String, Map<String, Map<String, String>>)
      onUpdateJokers;
  final Future<void> Function(String, List<SupervisorMove>) onUpdateSupervisors;
  final void Function(String, {bool isError}) onNotify;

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
    weekStart = getNearestSaturday(DateTime.now());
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

  /// تأكيد قبل إعادة توليد الأسبوع لو فيه تعديلات يدوية هتتستبدل.
  Future<void> _confirmRegenerate(Future<void> Function() action) async {
    if (!_weekHasManualEdits()) {
      await action();
      return;
    }
    final ok = await showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: const Color(0xFF1E293B),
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

  List<SupervisorMove> _getOrBuildSupervisorWeek() {
    if (widget.weeklySupervisors.containsKey(weekKey) &&
        widget.weeklySupervisors[weekKey]!.length == 6) {
      return widget.weeklySupervisors[weekKey]!;
    }
    final defaultUnits = [
      'أبيس',
      'محرم بك',
      'أبيس',
      'مجمع خدمات مصر',
      'أبيس',
      'مصطفى كامل',
    ];
    return List.generate(
      6,
      (d) => SupervisorMove(
        date: formatDateIso(weekStart.add(Duration(days: d))),
        supervisorName: widget.supervisorName,
        unit: defaultUnits[d],
      ),
    );
  }

  // توزيع ذكي تلقائي لخط سير المشرف حسب كل القواعد
  Future<void> _autoDistributeSupervisorWeek() async {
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
    widget.onNotify('تم توزيع خط سير المشرف ذكياً حسب القواعد ✨');
  }

  List<String> _checkSupervisorRules(List<SupervisorMove> list) {
    final List<String> warnings = [];

    final abisCount =
        list.where((m) => normalizeAr(m.unit) == normalizeAr('أبيس')).length;
    if (abisCount != 3) {
      warnings.add(
          'قاعدة المشرف: المطلوب 3 أيام في أبيس (الحالي: $abisCount أيام)');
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
          'تنبيه شهري: منفذ ميناء إسكندرية متسجل $portCountMonth مرات هذا الشهر (المسموح مرة واحدة شهرياً)');
    }

    return warnings;
  }

  Future<void> _copyWeeklyWhatsApp() async {
    final endDt = weekStart.add(const Duration(days: 5));
    final sb = StringBuffer();
    if (!showSupervisorSection) {
      final data = _getOrBuildWeek();
      sb.writeln(
          '🗓️ *جدول توزيع الجواكر الأسبوعي*\nمن ${formatArabicDate(weekStart)} إلى ${formatArabicDate(endDt)}');
      sb.writeln('━━━━━━━━━━━━━━━━');
      for (int d = 0; d < 6; d++) {
        final dt = weekStart.add(Duration(days: d));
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
        final dt = weekStart.add(Duration(days: d));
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
      final dt = weekStart.add(Duration(days: d));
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

  Future<void> _exportOperationalSheet() async {
    final data = _getOrBuildWeek();
    final ex = xls.Excel.createExcel();
    final s = ex['Sheet1'];
    s.isRTL = true;

    final headerStyle = xls.CellStyle(
      bold: true,
      fontSize: 16,
      fontFamily: 'Arial',
      horizontalAlign: xls.HorizontalAlign.Center,
      verticalAlign: xls.VerticalAlign.Center,
      backgroundColorHex: xls.ExcelColor.fromHexString('#1E3A8A'),
      fontColorHex: xls.ExcelColor.fromHexString('#FFFFFF'),
    );
    final cellStyle = xls.CellStyle(
      bold: true,
      fontSize: 14,
      fontFamily: 'Arial',
      horizontalAlign: xls.HorizontalAlign.Center,
      verticalAlign: xls.VerticalAlign.Center,
    );

    final headers = ['#', 'اليوم و التاريخ', ...widget.jokerNames];
    for (int c = 0; c < headers.length; c++) {
      final cell =
          s.cell(xls.CellIndex.indexByColumnRow(columnIndex: c, rowIndex: 0));
      cell.value = xls.TextCellValue(headers[c]);
      cell.cellStyle = headerStyle;
    }

    for (int d = 0; d < 6; d++) {
      final dt = weekStart.add(Duration(days: d));
      final row = d + 1;
      final c0 =
          s.cell(xls.CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: row));
      c0.value = xls.IntCellValue(row);
      c0.cellStyle = cellStyle;

      final c1 =
          s.cell(xls.CellIndex.indexByColumnRow(columnIndex: 1, rowIndex: row));
      c1.value = xls.TextCellValue(formatArabicDate(dt));
      c1.cellStyle = cellStyle;

      for (int j = 0; j < widget.jokerNames.length; j++) {
        final name = widget.jokerNames[j];
        final val = data['$d']?[name] ?? '';
        final cell = s.cell(
            xls.CellIndex.indexByColumnRow(columnIndex: j + 2, rowIndex: row));
        cell.value = xls.TextCellValue(val);
        cell.cellStyle = cellStyle;
      }
    }

    applyTemplateStyle(
      s,
      7,
      headers.length,
      [8.0, 32.0, ...List.filled(widget.jokerNames.length, 28.0)],
    );

    final endDt = weekStart.add(const Duration(days: 5));
    final dir = await getA2RDirectory();
    final fileName =
        'شيت التشغيل من ${weekStart.day}-${weekStart.month} الي ${endDt.day}-${endDt.month}.xlsx';
    final file = File('${dir.path}/$fileName');
    final raw = ex.encode();
    final bytes = raw == null ? null : tidyExcelPackageXlsx(raw);
    if (bytes != null) {
      await file.writeAsBytes(bytes);
      widget.onNotify('تم حفظ $fileName في مجلد A2R Team');
      if (mounted) await showExportedFileSheet(context, file.path, fileName);
    }
  }

  Future<void> _exportCompanyJokersSheet() async {
    final data = _getOrBuildWeek();
    final templateBytes =
        await loadTemplateBytes('جوكر.xlsx', 'assets/joker.xlsx');
    final sheetJokers = companySheetJokers(widget.jokerNames, currentRules);
    final outBytes = buildCompanyJokersSheetBytes(
      templateBytes: templateBytes,
      weekStart: weekStart,
      data: data,
      sheetJokers: sheetJokers,
    );

    final endDt = weekStart.add(const Duration(days: 5));
    final dir = await getA2RDirectory();
    final fileName =
        'جدول الزيارات للجواكر من ${weekStart.day}-${weekStart.month} الي ${endDt.day}-${endDt.month}.xlsx';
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
        final dt = weekStart.add(Duration(days: d));
        return [
          '${d + 1}',
          formatArabicDate(dt),
          'الإسكندرية',
          for (final n in imgNames) data['$d']?[n] ?? '',
        ];
      }),
    );
    if (mounted) {
      await showExportedFileSheet(context, file.path, fileName,
          imagePath: imgPath);
    }
  }

  Future<void> _exportSupervisorsSheet() async {
    final list = _getOrBuildSupervisorWeek();
    final templateBytes =
        await loadTemplateBytes('مشرف.xlsx', 'assets/supervisor.xlsx');
    final outBytes = buildSupervisorSheetBytes(
      templateBytes: templateBytes,
      weekStart: weekStart,
      list: list,
    );

    final endDt = weekStart.add(const Duration(days: 5));
    final dir = await getA2RDirectory();
    final fileName =
        'جدول الزيارات للمشرفين من ${weekStart.day}-${weekStart.month} الي ${endDt.day}-${endDt.month}.xlsx';
    final file = File('${dir.path}/$fileName');
    await file.writeAsBytes(outBytes);
    widget.onNotify('تم حفظ شيت المشرفين بنفس القالب الأصلي');
    final imgPath = await saveSheetImage(
      dir: dir,
      xlsxFileName: fileName,
      headers: ['#', 'اليوم و التاريخ', 'اسم المشرف', 'الوحده', 'المحافظه'],
      rows: List.generate(list.length, (d) {
        final dt = weekStart.add(Duration(days: d));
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
    final move = list[dayIndex];
    final ctrl = TextEditingController(text: move.unit);
    final dt = weekStart.add(Duration(days: dayIndex));

    showDialog(
      context: context,
      builder: (ctx) => StatefulBuilder(
        builder: (ctx, setD) => AlertDialog(
          backgroundColor: const Color(0xFF1E293B),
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
                    children: [...baseUnitNames, 'إجازة'].map((u) {
                      final selected = ctrl.text.trim() == u;
                      return ChoiceChip(
                        label: Text(u, style: const TextStyle(fontSize: 12)),
                        selected: selected,
                        selectedColor: u == 'إجازة'
                            ? Colors.redAccent
                            : const Color(0xFF38BDF8),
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
                onPressed: () => Navigator.pop(ctx),
                child: const Text('إلغاء')),
            FilledButton(
              onPressed: () async {
                final updated = List<SupervisorMove>.from(list);
                updated[dayIndex] = SupervisorMove(
                  date: formatDateIso(dt),
                  supervisorName: widget.supervisorName,
                  unit: ctrl.text.trim(),
                  gov: 'الإسكندرية',
                );
                Navigator.pop(ctx);
                await widget.onUpdateSupervisors(weekKey, updated);
              },
              child: const Text('حفظ'),
            ),
          ],
        ),
      ),
    );
  }

  void _editCell(int dayIndex, String jokerName, String currentVal) {
    final ctrl = TextEditingController(text: currentVal);
    bool isCoverage = currentVal.contains('(تغطية)');
    final quickOptions = [...baseUnitNames, 'احتياطي', 'إجازة'];

    showDialog(
      context: context,
      builder: (ctx) => StatefulBuilder(
        builder: (ctx, setD) => AlertDialog(
          backgroundColor: const Color(0xFF1E293B),
          title: Text(
            '$jokerName (${weekdayName(weekStart.add(Duration(days: dayIndex)))})',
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
                    activeColor: Colors.amber,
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
                  const Divider(color: Colors.white12),
                  const Padding(
                    padding: EdgeInsets.only(bottom: 8),
                    child: Text(
                      'اختر سريعاً من الوحدات:',
                      style: TextStyle(fontSize: 12, color: Colors.white70),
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
                        label: Text(u, style: const TextStyle(fontSize: 12)),
                        selected: selected,
                        selectedColor: isLeaveBtn
                            ? Colors.redAccent
                            : const Color(0xFF22C55E),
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
                onPressed: () => Navigator.pop(ctx),
                child: const Text('إلغاء')),
            FilledButton(
              onPressed: () async {
                final val = ctrl.text.trim();
                final data = _getOrBuildWeek();
                data['$dayIndex'] ??= {};
                data['$dayIndex']![jokerName] = val;
                if (sameShort(jokerName, currentRules.moharamBasic)) {
                  String? moharamJokerKey;
                  for (final k in widget.jokerNames) {
                    if (sameShort(k, currentRules.moharamJoker)) {
                      moharamJokerKey = k;
                      break;
                    }
                  }
                  if (moharamJokerKey != null) {
                    final curMoharamJoker = (data['$dayIndex']![moharamJokerKey] ?? '').trim();
                    final canAutoSwitch = curMoharamJoker.isEmpty ||
                        curMoharamJoker == 'المنتزه' ||
                        curMoharamJoker == 'محرم بك' ||
                        curMoharamJoker == 'محرم بك (تغطية)' ||
                        curMoharamJoker == 'دعم وتغطيات' ||
                        curMoharamJoker == 'احتياطي';
                    if (canAutoSwitch) {
                      final moharamBasicInMoharam = val != 'إجازة' &&
                          matchUnitKeyGlobal(val) == 'محرم بك';
                      data['$dayIndex']![moharamJokerKey] =
                          moharamBasicInMoharam ? 'المنتزه' : 'محرم بك (تغطية)';
                    }
                  }
                }
                if (sameShort(jokerName, currentRules.montazaJoker)) {
                  final k = matchUnitKeyGlobal(val);
                  final okSpot = val == 'إجازة' ||
                      k == currentRules.montazaJokerUnit ||
                      k == currentRules.montazaJokerAltUnit;
                  if (!okSpot) {
                    widget.onNotify(
                        'تنبيه: ${shortName(currentRules.montazaJoker)} أماكنه ${currentRules.montazaJokerUnit} و${currentRules.montazaJokerAltUnit} (العجمي في أضيق الحدود) — النقل لمكان تاني للضرورة فقط',
                        isError: true);
                  }
                }
                Navigator.pop(ctx);
                await widget.onUpdateJokers(weekKey, data);
              },
              child: const Text('حفظ'),
            ),
          ],
        ),
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    final data = _getOrBuildWeek();
    final supList = _getOrBuildSupervisorWeek();
    final supWarnings = _checkSupervisorRules(supList);
    final endDt = weekStart.add(const Duration(days: 5));

    return Scaffold(
      appBar: AppBar(
        title: const Text('جداول الخميس الأسبوعية'),
        actions: [
          IconButton(
            tooltip: 'أرسل الجدول عبر واتساب',
            icon: const Icon(Icons.share_rounded, color: Color(0xFF22C55E)),
            onPressed: _copyWeeklyWhatsApp,
          ),
        ],
      ),
      body: ListView(
        padding: const EdgeInsets.all(16),
        children: [
          Container(
            padding: const EdgeInsets.all(14),
            decoration: BoxDecoration(
              color: const Color(0xFF1E293B),
              borderRadius: BorderRadius.circular(16),
              border: Border.all(color: Colors.white12),
            ),
            child: Column(
              children: [
                Row(
                  mainAxisAlignment: MainAxisAlignment.spaceBetween,
                  children: [
                    IconButton(
                      icon: const Icon(Icons.chevron_right),
                      onPressed: () => setState(() => weekStart =
                          weekStart.subtract(const Duration(days: 7))),
                    ),
                    Text(
                      '${formatArabicDate(weekStart)}  ←  ${formatArabicDate(endDt)}',
                      style: const TextStyle(fontWeight: FontWeight.bold),
                    ),
                    IconButton(
                      icon: const Icon(Icons.chevron_left),
                      onPressed: () => setState(() =>
                          weekStart = weekStart.add(const Duration(days: 7))),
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
                FilledButton.tonalIcon(
                  onPressed: () => _confirmRegenerate(() async {
                    await widget.onToggleRotation();
                    await widget.onUpdateJokers(weekKey, _generateSmartWeek());
                  }),
                  icon: const Icon(Icons.swap_horiz_rounded),
                  label: Builder(builder: (_) {
                    final z = currentRules.rotationLead.isEmpty
                        ? 'جوكر التناوب'
                        : shortName(currentRules.rotationLead);
                    final p = currentRules.partners.isEmpty
                        ? 'شريكه'
                        : shortName(currentRules.partners.first);
                    return Text(widget.rotationSwapped
                        ? 'التناوب: $z (برج) / $p (أبيس)'
                        : 'التناوب: $z (أبيس) / $p (برج)');
                  }),
                ),
                OutlinedButton.icon(
                  onPressed: () => _confirmRegenerate(() =>
                      widget.onUpdateJokers(weekKey, _generateSmartWeek())),
                  icon: const Icon(Icons.auto_awesome_rounded),
                  label: const Text('تحديث ذكي من الإجازات'),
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
            ...List.generate(6, (d) {
              final dt = weekStart.add(Duration(days: d));
              final dayMap = data['$d'] ?? {};
              return Card(
                color: const Color(0xFF1E293B),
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
                                  ? Colors.amber.withOpacity(0.2)
                                  : const Color(0xFF22C55E).withOpacity(0.15),
                          borderRadius: BorderRadius.circular(8),
                        ),
                        child: Text(
                          val,
                          style: TextStyle(
                            fontWeight: FontWeight.bold,
                            color: isLeave
                                ? Colors.redAccent
                                : isCov
                                    ? Colors.amber
                                    : const Color(0xFF22C55E),
                          ),
                        ),
                      ),
                      onTap: () => _editCell(d, name, val),
                    );
                  }).toList(),
                ),
              );
            }),
          ] else ...[
            if (supWarnings.isNotEmpty)
              Container(
                margin: const EdgeInsets.only(bottom: 12),
                padding: const EdgeInsets.all(12),
                decoration: BoxDecoration(
                  color: Colors.amber.withOpacity(0.14),
                  borderRadius: BorderRadius.circular(12),
                  border: Border.all(color: Colors.amber),
                ),
                child: Column(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: supWarnings
                      .map((w) => Padding(
                            padding: const EdgeInsets.only(bottom: 4),
                            child: Row(
                              children: [
                                const Icon(Icons.warning_amber_rounded,
                                    color: Colors.amber, size: 18),
                                const SizedBox(width: 6),
                                Expanded(
                                    child: Text(w,
                                        style: const TextStyle(fontSize: 12))),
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
              final dt = weekStart.add(Duration(days: d));
              final m = supList[d];
              final isAbis = normalizeAr(m.unit) == normalizeAr('أبيس');
              return Card(
                color: const Color(0xFF1E293B),
                margin: const EdgeInsets.only(bottom: 8),
                shape: RoundedRectangleBorder(
                    borderRadius: BorderRadius.circular(14)),
                child: ListTile(
                  title: Text(
                    '${weekdayName(dt)} - ${formatArabicDate(dt)}',
                    style: const TextStyle(
                        fontWeight: FontWeight.bold, fontSize: 14),
                  ),
                  subtitle: Text(shortName(m.supervisorName)),
                  trailing: Container(
                    padding:
                        const EdgeInsets.symmetric(horizontal: 12, vertical: 6),
                    decoration: BoxDecoration(
                      color: isAbis
                          ? const Color(0xFF22C55E).withOpacity(0.18)
                          : const Color(0xFF38BDF8).withOpacity(0.18),
                      borderRadius: BorderRadius.circular(8),
                    ),
                    child: Text(
                      m.unit,
                      style: TextStyle(
                        fontWeight: FontWeight.bold,
                        color: isAbis
                            ? const Color(0xFF22C55E)
                            : const Color(0xFF38BDF8),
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
  final List<Employee> employees;
  final List<DailyRecord> records;
  final void Function(String, {bool isError}) onNotify;

  const MonthlyTab({
    super.key,
    required this.employees,
    required this.records,
    required this.onNotify,
    this.onExported,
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
    final now = DateTime.now();
    if (now.day >= 21) {
      fromDate = DateTime(now.year, now.month, 21);
      toDate = DateTime(now.year, now.month + 1, 20);
    } else {
      fromDate = DateTime(now.year, now.month - 1, 21);
      toDate = DateTime(now.year, now.month, 20);
    }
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
    final yr = toDate.year;
    final usedAnnual = usedLeaveInYear(emp, widget.records, 'اعتيادي', yr);
    final usedCasual = usedLeaveInYear(emp, widget.records, 'عارضة', yr);
    final remAnnual = annualBalanceFor(emp, yr) - usedAnnual;
    final remCasual = casualBalanceFor(emp, yr) - usedCasual;

    showModalBottomSheet(
      context: context,
      backgroundColor: const Color(0xFF1E293B),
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
              'كشف حساب: ${shortName(emp.name)}',
              style: const TextStyle(fontSize: 18, fontWeight: FontWeight.bold),
            ),
            Text(
              '${emp.unit} • من ${formatDateIso(fromDate)} إلى ${formatDateIso(toDate)}',
              style: const TextStyle(fontSize: 12, color: Colors.white60),
            ),
            const SizedBox(height: 10),
            Container(
              padding: const EdgeInsets.all(10),
              decoration: BoxDecoration(
                color: const Color(0xFF0F172A),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: Colors.white12),
              ),
              child: Row(
                mainAxisAlignment: MainAxisAlignment.spaceAround,
                children: [
                  Column(
                    children: [
                      const Text('رصيد الاعتيادي المتبقي',
                          style:
                              TextStyle(fontSize: 11, color: Colors.white60)),
                      Text(
                        '$remAnnual / ${annualBalanceFor(emp, yr)}',
                        style: TextStyle(
                          fontSize: 15,
                          fontWeight: FontWeight.bold,
                          color: remAnnual <= 0
                              ? Colors.redAccent
                              : const Color(0xFF22C55E),
                        ),
                      ),
                    ],
                  ),
                  Column(
                    children: [
                      const Text('رصيد العارضة المتبقي',
                          style:
                              TextStyle(fontSize: 11, color: Colors.white60)),
                      Text(
                        '$remCasual / ${casualBalanceFor(emp, yr)}',
                        style: TextStyle(
                          fontSize: 15,
                          fontWeight: FontWeight.bold,
                          color: remCasual <= 0
                              ? Colors.redAccent
                              : const Color(0xFF38BDF8),
                        ),
                      ),
                    ],
                  ),
                ],
              ),
            ),
            const Divider(height: 20, color: Colors.white12),
            if (empRecs.isEmpty)
              const Padding(
                padding: EdgeInsets.symmetric(vertical: 20),
                child: Center(
                  child: Text(
                      'سجل نظيف — لا توجد إجازات أو تأخيرات في هذه الفترة',
                      style: TextStyle(color: Color(0xFF22C55E))),
                ),
              )
            else
              Flexible(
                child: ListView.separated(
                  shrinkWrap: true,
                  itemCount: empRecs.length,
                  separatorBuilder: (_, __) =>
                      const Divider(height: 1, color: Colors.white10),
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
                        style: const TextStyle(fontSize: 12),
                      ),
                      trailing: Container(
                        padding: const EdgeInsets.symmetric(
                            horizontal: 8, vertical: 4),
                        decoration: BoxDecoration(
                          color: r.type == 'غياب' || r.type == 'جزاء إداري'
                              ? Colors.red.withOpacity(0.2)
                              : const Color(0xFF38BDF8).withOpacity(0.2),
                          borderRadius: BorderRadius.circular(8),
                        ),
                        child: Text(r.type,
                            style: const TextStyle(
                                fontSize: 12, fontWeight: FontWeight.bold)),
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
    final empIds = widget.employees.map((e) => e.id).toSet();
    final orphan = recs
        .where((r) => !empIds.contains(r.employeeId) && isLeaveType(r.type))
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
              Text(label, style: const TextStyle(fontSize: 11)),
            ]),
          ),
        );

    return showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: const Color(0xFF1E293B),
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
                  stat('اعتيادي', count('اعتيادي'), const Color(0xFF22C55E)),
                  stat('عارضة', count('عارضة'), const Color(0xFF38BDF8)),
                  stat('غياب', count('غياب'), Colors.redAccent),
                ]),
                Row(children: [
                  stat('مرضي', count('مرضي'), Colors.amber),
                  stat('جزاء إداري', penalties.length, Colors.deepOrangeAccent),
                ]),
                if (penalties.isNotEmpty) ...[
                  const SizedBox(height: 8),
                  const Text('الجزاءات:',
                      style: TextStyle(fontWeight: FontWeight.bold)),
                  ...penalties.map((r) => Text(
                        '• ${shortName(r.employeeName)} (${r.date})${r.penaltyReason.isNotEmpty ? ' — ${r.penaltyReason}' : ' — من غير سبب مكتوب'}',
                        style: TextStyle(
                            fontSize: 12,
                            color: r.penaltyReason.isEmpty
                                ? Colors.amber
                                : Colors.white70),
                      )),
                ],
                if (topAbs.isNotEmpty) ...[
                  const SizedBox(height: 8),
                  const Text('أكتر غياب:',
                      style: TextStyle(fontWeight: FontWeight.bold)),
                  ...topAbs.take(5).map((e) => Text('• ${e.key}: ${e.value} يوم',
                      style: const TextStyle(fontSize: 12))),
                ],
                const SizedBox(height: 8),
                const Text('تغطيات كل جوكر:',
                    style: TextStyle(fontWeight: FontWeight.bold)),
                if (coverList.isEmpty)
                  const Text('مفيش تغطيات متسجلة في الفترة دي',
                      style: TextStyle(fontSize: 12, color: Colors.white60))
                else
                  ...coverList.map((e) => Text('• ${e.key}: ${e.value}',
                      style: const TextStyle(fontSize: 12))),
                if (orphan > 0) ...[
                  const SizedBox(height: 8),
                  Text(
                    'تنبيه: فيه $orphan سجل لأفراد اتمسحوا من التيم — مش هيظهروا في الشيت.',
                    style: const TextStyle(fontSize: 12, color: Colors.amber),
                  ),
                ],
                const SizedBox(height: 8),
                const Text(
                  'الشيت هيتملي بـ: اعتيادي، عارضة، غياب، مرضي، والجزاء الإداري وسببه بس.',
                  style: TextStyle(fontSize: 11, color: Colors.white60),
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
    );

    final dir = await getA2RDirectory();
    final fileName = 'ManPower_${fromDate.year}_${fromDate.month}.xlsx';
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
    final yr = toDate.year;

    return Scaffold(
      appBar: AppBar(title: const Text('تقفيل الشهر • ManPower')),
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
                label: const Text('تصدير شيت تقفيل الشهر (ManPower.xlsx)'),
              ),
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
                fillColor: const Color(0xFF1E293B),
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
              children: ['الكل', ...baseUnitNames].map((u) {
                final active = selectedUnitFilter == u;
                return Padding(
                  padding: const EdgeInsets.only(left: 6),
                  child: ChoiceChip(
                    label: Text(u, style: const TextStyle(fontSize: 12)),
                    selected: active,
                    selectedColor: const Color(0xFF22C55E),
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
                final remA = annualBalanceFor(emp, yr) -
                    usedLeaveInYear(emp, widget.records, 'اعتيادي', yr);
                final remC = casualBalanceFor(emp, yr) -
                    usedLeaveInYear(emp, widget.records, 'عارضة', yr);
                return Card(
                  color: const Color(0xFF1E293B),
                  margin: const EdgeInsets.only(bottom: 8),
                  child: ListTile(
                    onTap: () => _openEmployeeDetails(emp, empRecs),
                    title: Text(shortName(emp.name),
                        style: const TextStyle(fontWeight: FontWeight.bold)),
                    subtitle: Text(
                        '${emp.unit} • متبقي: اعتيادي $remA / عارضة $remC'),
                    trailing: Text(
                      'اعتيادي: $a | عارضة: $c\nغياب: $ab | مرضي: $s',
                      textAlign: TextAlign.left,
                      style: const TextStyle(fontSize: 12),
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

class TeamTab extends StatefulWidget {
  final List<Employee> employees;
  final List<DailyRecord> records;
  final Future<void> Function() onChanged;
  final Future<void> Function() onBackup;
  final Future<void> Function() onRestore;
  final bool storageOk;
  final Future<bool> Function() onGrantStorage;
  final Future<void> Function() onOpenRules;
  final Future<void> Function()? onOpenYearBalances;
  final Future<void> Function()? onImportExcel;
  final Future<void> Function()? onTeamTemplate;
  final void Function(String, {bool isError}) onNotify;

  const TeamTab({
    super.key,
    required this.employees,
    required this.records,
    required this.onChanged,
    required this.onBackup,
    required this.onRestore,
    required this.storageOk,
    required this.onGrantStorage,
    required this.onOpenRules,
    this.onOpenYearBalances,
    this.onImportExcel,
    this.onTeamTemplate,
    required this.onNotify,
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
        backgroundColor: const Color(0xFF1E293B),
        title: const Text('لصق جماعي للتيم'),
        content: Column(
          mainAxisSize: MainAxisSize.min,
          children: [
            const Text(
              'الصق كل موظف في سطر بصيغة:\nالاسم - الوحدة - الوظيفة\n(أو انسخ من إكسل مباشرة)',
              style: TextStyle(fontSize: 12, color: Colors.white70),
            ),
            const SizedBox(height: 10),
            TextField(
              controller: ctrl,
              maxLines: 7,
              decoration: const InputDecoration(
                hintText: 'الاسم - المنتزه - أساسي\nالاسم - تغطيات - جوكر',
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
                final unit = parts.length > 1 ? parts[1].trim() : 'الإسكندرية';
                final role = parts.length > 2 ? parts[2].trim() : 'أساسي';
                if (name.isNotEmpty) {
                  widget.employees.add(Employee(
                    id: '${DateTime.now().microsecondsSinceEpoch}_$added',
                    name: name,
                    unit: unit,
                    role: role,
                    showInJokerTable: role == 'جوكر',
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

  /// تأكيد قبل مسح فرد — مع تحذير لو ليه سجلات في فترة التقفيل الحالية
  /// لأن مسحه بيخفي سجلاته من تقفيل الشهر وشيت ManPower.
  void _confirmDeleteEmployee(Employee e) {
    final now = DateTime.now();
    final from = now.day >= 21
        ? DateTime(now.year, now.month, 21)
        : DateTime(now.year, now.month - 1, 21);
    final to = now.day >= 21
        ? DateTime(now.year, now.month + 1, 20)
        : DateTime(now.year, now.month, 20);
    final periodCount = widget.records.where((r) {
      if (r.employeeId != e.id) return false;
      final dt = DateTime.tryParse(r.date);
      return dt != null && !dt.isBefore(from) && !dt.isAfter(to);
    }).length;

    showDialog(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: const Color(0xFF1E293B),
        title: const Text('تأكيد مسح الفرد',
            style: TextStyle(fontSize: 17, fontWeight: FontWeight.bold)),
        content: Text(
          'مسح ${e.name} (${e.unit})؟${periodCount > 0 ? '\n\nتنبيه: ليه $periodCount سجل في فترة التقفيل الحالية — مسحه هيخفي سجلاته من تقفيل الشهر وشيت ManPower.' : ''}',
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx),
              child: const Text('إلغاء')),
          FilledButton(
            style: FilledButton.styleFrom(
                backgroundColor: const Color(0xFFDC2626)),
            onPressed: () async {
              Navigator.pop(ctx);
              widget.employees.removeWhere((x) => x.id == e.id);
              await widget.onChanged();
            },
            child: const Text('مسح'),
          ),
        ],
      ),
    );
  }

  void _openEditEmployee(BuildContext context, {Employee? emp}) {
    final nameCtrl = TextEditingController(text: emp?.name ?? '');
    final unitCtrl = TextEditingController(text: emp?.unit ?? '');
    final yr = DateTime.now().year;
    final probe = emp ?? Employee(id: '_new', name: '', unit: '', role: 'أساسي');
    final annualCtrl =
        TextEditingController(text: '${annualBalanceFor(probe, yr)}');
    final casualCtrl =
        TextEditingController(text: '${casualBalanceFor(probe, yr)}');
    bool applyAll = false;
    String role = emp?.role ?? 'أساسي';
    bool inJokerTable = emp?.showInJokerTable ?? (role == 'جوكر');

    showDialog(
      context: context,
      builder: (ctx) => StatefulBuilder(
        builder: (ctx, setD) => AlertDialog(
          backgroundColor: const Color(0xFF1E293B),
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
                        itemBuilder: (_) => teamUnitNames
                            .map((u) => PopupMenuItem(value: u, child: Text(u)))
                            .toList(),
                      ),
                    ),
                  ),
                  const SizedBox(height: 8),
                  Wrap(
                    spacing: 6,
                    runSpacing: 6,
                    children: teamUnitNames.map((u) {
                      final selected = unitCtrl.text.trim() == u;
                      return ChoiceChip(
                        label: Text(u, style: const TextStyle(fontSize: 11)),
                        selected: selected,
                        selectedColor: const Color(0xFF22C55E),
                        onSelected: (_) => setD(() => unitCtrl.text = u),
                      );
                    }).toList(),
                  ),
                  const SizedBox(height: 12),
                  DropdownButtonFormField<String>(
                    value: ['أساسي', 'جوكر', 'مشرف'].contains(role)
                        ? role
                        : 'أساسي',
                    decoration: const InputDecoration(
                        labelText: 'الوظيفة', border: OutlineInputBorder()),
                    items: ['أساسي', 'جوكر', 'مشرف']
                        .map((r) => DropdownMenuItem(value: r, child: Text(r)))
                        .toList(),
                    onChanged: (v) => setD(() => role = v ?? 'أساسي'),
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
                        style: const TextStyle(fontSize: 12)),
                    subtitle: const Text(
                        'اللي ليهم رصيد خاص (الأقدم) بيفضل رصيدهم زي ما هو',
                        style: TextStyle(fontSize: 10, color: Colors.white54)),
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
                onPressed: () => Navigator.pop(ctx),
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
                  );
                  widget.employees.add(target);
                } else {
                  target = emp;
                  final oldShort = shortName(emp.name);
                  final newShort = shortName(nameCtrl.text.trim());
                  if (!sameShort(oldShort, newShort)) {
                    // تغيير الاسم: السجلات والقواعد بتتنقل للاسم الجديد
                    for (final r in widget.records) {
                      if (r.employeeId == emp.id) r.employeeName = newShort;
                      if (r.coveredBy.isNotEmpty &&
                          sameShort(r.coveredBy, oldShort)) {
                        r.coveredBy = newShort;
                      }
                    }
                    currentRules.renamePerson(oldShort, newShort);
                  }
                  emp.name = nameCtrl.text.trim();
                  emp.unit = unitCtrl.text.trim();
                  emp.role = role;
                  emp.showInJokerTable = inJokerTable;
                }
                setEmployeeYearBalance(target, yr, ann, cas,
                    applyToAll: applyAll);
                Navigator.pop(ctx);
                await widget.onChanged();
              },
              child: const Text('حفظ'),
            ),
          ],
        ),
      ),
    );
  }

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
          normalizeAr(e.role) == normalizeAr(selectedUnitFilter);
      return matchesSearch && matchesUnit;
    }).toList();

    Widget buildCard(Employee e, int displayIndex, bool allowDrag) {
      return Card(
        key: ValueKey(e.id),
        color: const Color(0xFF1E293B),
        margin: const EdgeInsets.only(bottom: 8),
        child: ListTile(
          leading: Row(
            mainAxisSize: MainAxisSize.min,
            children: [
              if (allowDrag)
                ReorderableDragStartListener(
                  index: displayIndex,
                  child: const Padding(
                    padding: EdgeInsets.only(left: 8),
                    child: Icon(Icons.drag_handle_rounded,
                        color: Colors.white54),
                  ),
                ),
              CircleAvatar(
                backgroundColor: e.role == 'جوكر'
                    ? Colors.amber.withOpacity(0.2)
                    : e.role == 'مشرف'
                        ? const Color(0xFF38BDF8).withOpacity(0.2)
                        : const Color(0xFF22C55E).withOpacity(0.2),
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
            final yr = DateTime.now().year;
            final ua = usedLeaveInYear(e, widget.records, 'اعتيادي', yr);
            final uc = usedLeaveInYear(e, widget.records, 'عارضة', yr);
            final low = lowBalance(e, widget.records, yr);
            final own = e.yearBalances.containsKey('$yr');
            return Text(
              '${e.unit} • ${e.role}${e.showInJokerTable ? ' • جدول الجواكر' : ''}${low ? ' • ⚠️ رصيد قليل' : ''}\n'
              'رصيد $yr${own ? ' (خاص)' : ''}: اعتيادي ${annualBalanceFor(e, yr) - ua}/${annualBalanceFor(e, yr)} (استخدم $ua) • عارضة ${casualBalanceFor(e, yr) - uc}/${casualBalanceFor(e, yr)} (استخدم $uc)',
              style: TextStyle(
                  fontSize: 12, color: low ? Colors.redAccent : null),
            );
          }),
          isThreeLine: true,
          onTap: () => _openEditEmployee(context, emp: e),
          trailing: Row(
            mainAxisSize: MainAxisSize.min,
            children: [
              IconButton(
                tooltip: 'كشف الموظف',
                icon: const Icon(Icons.receipt_long_rounded,
                    color: Color(0xFF38BDF8)),
                onPressed: () =>
                    showEmployeeStatement(context, e, widget.records),
              ),
              IconButton(
                icon: const Icon(Icons.delete_outline, color: Colors.redAccent),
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
            const Text('الإصدار $kAppVersion',
                style: TextStyle(fontSize: 11, color: Colors.white54)),
          ],
        ),
        actions: [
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
        backgroundColor: const Color(0xFF22C55E),
        foregroundColor: Colors.black,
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
                color: Colors.redAccent.withOpacity(0.15),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: Colors.redAccent),
              ),
              child: Row(
                children: [
                  const Icon(Icons.warning_amber_rounded,
                      color: Colors.redAccent, size: 20),
                  const SizedBox(width: 8),
                  const Expanded(
                    child: Text(
                      'النسخة الاحتياطية التلقائية متوقفة: التطبيق محتاج إذن الوصول للملفات، وإلا البيانات هتضيع لما تمسح التطبيق عشان التحديث.',
                      style: TextStyle(fontSize: 12),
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
            const Padding(
              padding: EdgeInsets.fromLTRB(16, 8, 16, 0),
              child: Row(
                children: [
                  Icon(Icons.verified_rounded,
                      color: Color(0xFF22C55E), size: 16),
                  SizedBox(width: 6),
                  Expanded(
                    child: Text(
                      'نسخة احتياطية تلقائية كل يوم في فولدر A2R Team/Backups (آخر ١٤ يوم)',
                      style: TextStyle(fontSize: 11, color: Colors.white60),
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
                fillColor: const Color(0xFF1E293B),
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
              children: ['الكل', 'جوكر', ...baseUnitNames].map((u) {
                final active = selectedUnitFilter == u;
                return Padding(
                  padding: const EdgeInsets.only(left: 6),
                  child: ChoiceChip(
                    label: Text(u, style: const TextStyle(fontSize: 12)),
                    selected: active,
                    selectedColor: const Color(0xFF22C55E),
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
                color: const Color(0xFF38BDF8).withOpacity(0.12),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: const Color(0xFF38BDF8)),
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

// ==================== كشف الموظف (السنة كلها) ====================

/// نص كشف الموظف لسنة: كل الإجازات والغياب والجزاءات + الرصيد.
String employeeStatementText(
    Employee e, List<DailyRecord> records, int year) {
  final recs = records.where((r) {
    if (r.employeeId != e.id && !samePerson(r.employeeName, e.name)) {
      return false;
    }
    final d = DateTime.tryParse(r.date);
    return d != null && d.year == year;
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
        if (r.coveredBy.trim().isNotEmpty) 'غطّاه ${shortName(r.coveredBy)}',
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
  var year = DateTime.now().year;
  await showModalBottomSheet(
    context: context,
    isScrollControlled: true,
    backgroundColor: const Color(0xFF1E293B),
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
        return d != null && d.year == year;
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
  int year = DateTime.now().year;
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
          backgroundColor: const Color(0xFF1E293B),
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
        backgroundColor: const Color(0xFF1E293B),
        title: Text('رصيد ${shortName(e.name)} في $year',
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
    ));
  }

  @override
  Widget build(BuildContext context) {
    final now = DateTime.now().year;
    final years = <int>{now - 1, now, now + 1, year}.toList()..sort();
    final people = _people;
    return Scaffold(
      appBar: AppBar(
        title: const Text('رصيد السنة'),
        actions: [
          IconButton(
            tooltip: 'تقرير Excel للأرصدة',
            icon: const Icon(Icons.table_view_rounded,
                color: Color(0xFF22C55E)),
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
                      selectedColor: const Color(0xFF22C55E),
                      onSelected: (_) => setState(() {
                        year = y;
                        _loadDefaults();
                      }),
                    ))
                .toList(),
          ),
          const SizedBox(height: 8),
          const Text(
            'الرصيد بيبدأ من جديد كل ١ يناير. اللي استخدمه الموظف بيتحسب من إجازات السنة دي بس.',
            style: TextStyle(fontSize: 12, color: Colors.white60),
          ),
          const SizedBox(height: 12),
          Card(
            color: const Color(0xFF1E293B),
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
              style: const TextStyle(fontSize: 12, color: Colors.white60)),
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
              color: const Color(0xFF1E293B),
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
                          label: Text('خاص', style: TextStyle(fontSize: 11)),
                          visualDensity: VisualDensity.compact,
                          padding: EdgeInsets.zero,
                        ),
                      ),
                  ],
                ),
                subtitle: Text(
                  'اعتيادي: فاضل ${ba - ua} من $ba • عارضة: فاضل ${bc - uc} من $bc',
                  style: TextStyle(
                      fontSize: 12, color: low ? Colors.redAccent : null),
                ),
                trailing: low
                    ? const Icon(Icons.warning_amber_rounded,
                        color: Colors.redAccent, size: 20)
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
  final TeamRules rules;
  final List<String> peopleNames;
  final List<String> jokerNames;
  final Future<void> Function(TeamRules) onSave;

  const RulesScreen({
    super.key,
    required this.rules,
    required this.peopleNames,
    required this.jokerNames,
    required this.onSave,
  });

  @override
  State<RulesScreen> createState() => _RulesScreenState();
}

class _RulesScreenState extends State<RulesScreen> {
  late TeamRules r;
  bool dirty = false;

  @override
  void initState() {
    super.initState();
    r = widget.rules.copy();
  }

  void _set(VoidCallback f) => setState(() {
        f();
        dirty = true;
      });

  List<String> _namesWith(String current) {
    final out = <String>[];
    for (final n in [...widget.jokerNames, ...widget.peopleNames]) {
      if (!out.any((x) => sameShort(x, n))) out.add(n);
    }
    if (current.isNotEmpty && !out.any((x) => sameShort(x, current))) {
      out.insert(0, current);
    }
    return out;
  }

  /// مسح قاعدة (أساسية أو إضافية) بعد تأكيد، مع «رجّعها» في الرسالة.
  Future<void> _deleteRule(String what, VoidCallback clear) async {
    final ok = await showDialog<bool>(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: const Color(0xFF1E293B),
        title: const Text('إلغاء القاعدة'),
        content: Text('$what\n\nستُلغى هذه القاعدة ولن تؤثر على التوزيع. '
            'يمكنك استرجاعها لاحقًا باختيار الاسم مرة أخرى.'),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx, false),
              child: const Text('لا')),
          FilledButton(
              style: FilledButton.styleFrom(backgroundColor: Colors.redAccent),
              onPressed: () => Navigator.pop(ctx, true),
              child: const Text('إلغاء القاعدة')),
        ],
      ),
    );
    if (ok != true || !mounted) return;
    final before = r.copy();
    _set(clear);
    ScaffoldMessenger.of(context).hideCurrentSnackBar();
    ScaffoldMessenger.of(context).showSnackBar(SnackBar(
      content: Text('أُلغيت: $what — لا تنسَ الضغط على «حفظ القواعد»'),
      duration: const Duration(seconds: 6),
      action: SnackBarAction(
        label: 'تراجع',
        onPressed: () {
          if (mounted) _set(() => r = before);
        },
      ),
    ));
  }

  Widget _section(String title, String hint, List<Widget> children,
          {VoidCallback? onDelete, bool deleted = false}) =>
      Card(
        color: const Color(0xFF1E293B),
        margin: const EdgeInsets.only(bottom: 12),
        shape:
            RoundedRectangleBorder(borderRadius: BorderRadius.circular(16)),
        child: Padding(
          padding: const EdgeInsets.all(14),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              Row(
                children: [
                  Expanded(
                    child: Text(title,
                        style: TextStyle(
                            fontSize: 15,
                            fontWeight: FontWeight.bold,
                            color: deleted
                                ? Colors.white38
                                : const Color(0xFF22C55E))),
                  ),
                  if (onDelete != null && !deleted)
                    IconButton(
                      tooltip: 'إلغاء القاعدة',
                      visualDensity: VisualDensity.compact,
                      icon: const Icon(Icons.delete_outline_rounded,
                          size: 20, color: Colors.redAccent),
                      onPressed: () => _deleteRule(title, onDelete),
                    ),
                ],
              ),
              if (deleted)
                const Padding(
                  padding: EdgeInsets.only(top: 4),
                  child: Text(
                      'هذه القاعدة ملغاة ولا تؤثر على التوزيع. تعود إذا اخترت الاسم مرة أخرى.',
                      style: TextStyle(fontSize: 11, color: Colors.amber)),
                ),
              if (hint.isNotEmpty)
                Padding(
                  padding: const EdgeInsets.only(top: 4, bottom: 8),
                  child: Text(hint,
                      style:
                          const TextStyle(fontSize: 11, color: Colors.white60)),
                ),
              ...children,
            ],
          ),
        ),
      );

  Widget _person(String label, String value, void Function(String) onPick) {
    final opts = _namesWith(value);
    final cur = opts.firstWhere((x) => sameShort(x, value), orElse: () => value);
    return Padding(
      padding: const EdgeInsets.only(bottom: 10),
      child: DropdownButtonFormField<String>(
        initialValue: opts.contains(cur) ? cur : null,
        isExpanded: true,
        decoration: InputDecoration(
            labelText: label, border: const OutlineInputBorder(), isDense: true),
        items: opts
            .map((n) => DropdownMenuItem(value: n, child: Text(n)))
            .toList(),
        onChanged: (v) {
          if (v != null) _set(() => onPick(shortName(v)));
        },
      ),
    );
  }

  Widget _unit(String label, String value, void Function(String) onPick) {
    final opts = [...baseUnitNames];
    if (!opts.contains(value)) opts.insert(0, value);
    return Padding(
      padding: const EdgeInsets.only(bottom: 10),
      child: DropdownButtonFormField<String>(
        initialValue: value,
        isExpanded: true,
        decoration: InputDecoration(
            labelText: label, border: const OutlineInputBorder(), isDense: true),
        items: opts
            .map((u) => DropdownMenuItem(value: u, child: Text(u)))
            .toList(),
        onChanged: (v) {
          if (v != null) _set(() => onPick(v));
        },
      ),
    );
  }

  /// قائمة مرتبة: فوق/تحت/مسح + إضافة من الاختيارات.
  Widget _ordered(String label, List<String> list, List<String> options,
      {int? max}) {
    final remaining =
        options.where((o) => !list.any((x) => sameShort(x, o))).toList();
    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        Text(label, style: const TextStyle(fontSize: 12, color: Colors.white70)),
        const SizedBox(height: 4),
        if (list.isEmpty)
          const Padding(
            padding: EdgeInsets.symmetric(vertical: 6),
            child: Text('— فارغة —',
                style: TextStyle(fontSize: 12, color: Colors.white38)),
          ),
        ...List.generate(list.length, (i) {
          return Container(
            margin: const EdgeInsets.only(bottom: 4),
            decoration: BoxDecoration(
              color: const Color(0xFF0F172A),
              borderRadius: BorderRadius.circular(10),
            ),
            child: Row(
              children: [
                const SizedBox(width: 10),
                Text('${i + 1}.',
                    style: const TextStyle(
                        fontWeight: FontWeight.bold, color: Colors.white54)),
                const SizedBox(width: 8),
                Expanded(child: Text(list[i])),
                IconButton(
                  visualDensity: VisualDensity.compact,
                  icon: const Icon(Icons.arrow_upward_rounded, size: 18),
                  onPressed: i == 0
                      ? null
                      : () => _set(() {
                            final x = list.removeAt(i);
                            list.insert(i - 1, x);
                          }),
                ),
                IconButton(
                  visualDensity: VisualDensity.compact,
                  icon: const Icon(Icons.arrow_downward_rounded, size: 18),
                  onPressed: i == list.length - 1
                      ? null
                      : () => _set(() {
                            final x = list.removeAt(i);
                            list.insert(i + 1, x);
                          }),
                ),
                IconButton(
                  visualDensity: VisualDensity.compact,
                  icon: const Icon(Icons.close_rounded,
                      size: 18, color: Colors.redAccent),
                  onPressed: () => _set(() => list.removeAt(i)),
                ),
              ],
            ),
          );
        }),
        if (remaining.isNotEmpty && (max == null || list.length < max))
          Wrap(
            spacing: 6,
            runSpacing: 6,
            children: remaining
                .map((o) => ActionChip(
                      avatar: const Icon(Icons.add_rounded, size: 16),
                      label: Text(o, style: const TextStyle(fontSize: 12)),
                      onPressed: () => _set(() => list.add(shortName(o))),
                    ))
                .toList(),
          ),
        const SizedBox(height: 10),
      ],
    );
  }

  Widget _customSection() {
    return _section(
      'قواعد إضافية',
      'قواعد تضيفها بنفسك. للقواعد الأساسية الموضحة أدناه الأولوية، '
          'ولا يُعدَّل أي موظف عليه سجل في اليومية (إجازة أو تكليف أو تغطية). '
          'تعمل قواعد التغطية والمنع واليوم الثابت والربط والمجموعة على جدول الجواكر. '
          'يمكنك إلغاء أي قاعدة (أساسية أو إضافية) بزر 🗑.',
      [
        if (r.custom.isEmpty)
          const Padding(
            padding: EdgeInsets.symmetric(vertical: 6),
            child: Text('— لا توجد قواعد إضافية —',
                style: TextStyle(fontSize: 12, color: Colors.white38)),
          ),
        ...r.custom.map((c) => Container(
              margin: const EdgeInsets.only(bottom: 6),
              decoration: BoxDecoration(
                color: const Color(0xFF0F172A),
                borderRadius: BorderRadius.circular(10),
              ),
              child: Row(
                children: [
                  Switch(
                    value: c.enabled,
                    onChanged: (v) => _set(() => c.enabled = v),
                  ),
                  Expanded(
                    child: InkWell(
                      onTap: () => _editCustom(c),
                      child: Padding(
                        padding: const EdgeInsets.symmetric(vertical: 8),
                        child: Column(
                          crossAxisAlignment: CrossAxisAlignment.start,
                          children: [
                            Text(c.describe,
                                style: TextStyle(
                                    fontSize: 13,
                                    color: c.enabled
                                        ? Colors.white
                                        : Colors.white38)),
                            if (!c.isComplete)
                              const Text('غير مكتملة، اضغط عليها لإكمالها',
                                  style: TextStyle(
                                      fontSize: 11, color: Colors.redAccent)),
                          ],
                        ),
                      ),
                    ),
                  ),
                  IconButton(
                    tooltip: 'تعديل',
                    icon: const Icon(Icons.edit_rounded, size: 18),
                    onPressed: () => _editCustom(c),
                  ),
                  IconButton(
                    tooltip: 'حذف',
                    icon: const Icon(Icons.delete_outline_rounded,
                        size: 18, color: Colors.redAccent),
                    onPressed: () => _deleteRule(c.describe,
                        () => r.custom.removeWhere((x) => x.id == c.id)),
                  ),
                ],
              ),
            )),
        const SizedBox(height: 6),
        OutlinedButton.icon(
          onPressed: () => _editCustom(null),
          icon: const Icon(Icons.add_rounded),
          label: const Text('قاعدة جديدة'),
        ),
      ],
    );
  }

  Future<void> _editCustom(CustomRule? existing) async {
    final c = existing?.copy() ??
        CustomRule(
            id: DateTime.now().microsecondsSinceEpoch.toString(),
            type: kRuleCover);
    final res = await showDialog<CustomRule>(
      context: context,
      builder: (ctx) => StatefulBuilder(builder: (ctx, setD) {
        final twoPeople = c.type == kRuleNotTogether ||
            c.type == kRuleLink ||
            c.type == kRuleApart;
        final jokerFirst = (c.type == kRuleNotTogether || c.type == kRuleApart)
            ? _namesWith(c.person)
            : <String>[
                ...widget.jokerNames,
                ..._namesWith(c.person)
                    .where((n) => !widget.jokerNames.any((j) => sameShort(j, n))),
              ];
        DropdownButtonFormField<String> personBox(
            String label, String value, void Function(String) set,
            List<String> opts) {
          final cur =
              opts.firstWhere((x) => sameShort(x, value), orElse: () => '');
          return DropdownButtonFormField<String>(
            key: ValueKey('$label|${c.type}'),
            initialValue: cur.isEmpty ? null : cur,
            isExpanded: true,
            decoration: InputDecoration(
                labelText: label,
                border: const OutlineInputBorder(),
                isDense: true),
            items: opts
                .map((n) => DropdownMenuItem(value: n, child: Text(n)))
                .toList(),
            onChanged: (v) => setD(() => set(shortName(v ?? ''))),
          );
        }

        return AlertDialog(
          backgroundColor: const Color(0xFF1E293B),
          title: Text(existing == null ? 'قاعدة جديدة' : 'تعديل القاعدة'),
          content: SizedBox(
            width: double.maxFinite,
            child: SingleChildScrollView(
              child: Column(
                mainAxisSize: MainAxisSize.min,
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  DropdownButtonFormField<String>(
                    initialValue: c.type,
                    isExpanded: true,
                    decoration: const InputDecoration(
                        labelText: 'نوع القاعدة',
                        border: OutlineInputBorder(),
                        isDense: true),
                    items: kCustomRuleTypeLabels.entries
                        .map((e) => DropdownMenuItem(
                            value: e.key,
                            child: Text(e.value,
                                style: const TextStyle(fontSize: 13))))
                        .toList(),
                    onChanged: (v) => setD(() => c.type = v ?? kRuleCover),
                  ),
                  const SizedBox(height: 10),
                  if (c.type == kRuleGroup) ...[
                    TextFormField(
                      initialValue: c.label,
                      decoration: const InputDecoration(
                          labelText: 'اسم المجموعة (اختياري)، مثل: فريق محرم بك',
                          border: OutlineInputBorder(),
                          isDense: true),
                      onChanged: (v) => setD(() => c.label = v),
                    ),
                    const SizedBox(height: 10),
                    const Text('أعضاء المجموعة (اثنان أو أكثر):',
                        style: TextStyle(fontSize: 12, color: Colors.white70)),
                    const SizedBox(height: 4),
                    Wrap(
                      spacing: 6,
                      runSpacing: 6,
                      children: [
                        ...c.members.map((m) => InputChip(
                              label: Text(m, style: const TextStyle(fontSize: 12)),
                              onDeleted: () => setD(() => c.members
                                  .removeWhere((x) => sameShort(x, m))),
                            )),
                      ],
                    ),
                    const SizedBox(height: 6),
                    Wrap(
                      spacing: 6,
                      runSpacing: 6,
                      children: _namesWith('')
                          .where((n) => !c.members.any((m) => sameShort(m, n)))
                          .map((n) => ActionChip(
                                avatar: const Icon(Icons.add_rounded, size: 16),
                                label: Text(n, style: const TextStyle(fontSize: 12)),
                                onPressed: () =>
                                    setD(() => c.members.add(shortName(n))),
                              ))
                          .toList(),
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
                          style: TextStyle(fontSize: 11)),
                    ),
                    SwitchListTile(
                      contentPadding: EdgeInsets.zero,
                      dense: true,
                      value: c.optMove,
                      onChanged: (v) => setD(() => c.optMove = v),
                      title: const Text('ينتقلون معًا',
                          style: TextStyle(fontSize: 13)),
                      subtitle: const Text(
                          'إذا ذهب أحد الجواكر لتغطية وحدة، ينتقل معه الباقون المتاحون',
                          style: TextStyle(fontSize: 11)),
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
                          style: TextStyle(fontSize: 11)),
                    ),
                  ] else ...[
                  personBox(
                      c.type == kRuleLink
                          ? 'الجوكر الذي سيحلّ محلّه'
                          : twoPeople
                              ? 'الموظف الأول'
                              : 'الموظف',
                      c.person,
                      (v) => c.person = v,
                      jokerFirst),
                  const SizedBox(height: 10),
                  if (twoPeople)
                    personBox(
                        c.type == kRuleLink ? 'مرتبط بـ' : 'الموظف الثاني',
                        c.person2,
                        (v) => c.person2 = v,
                        _namesWith(c.person2))
                  else if (c.type != kRuleDayOff && c.type != kRuleMaxCover)
                    DropdownButtonFormField<String>(
                      initialValue:
                          baseUnitNames.contains(c.unit) ? c.unit : null,
                      isExpanded: true,
                      decoration: const InputDecoration(
                          labelText: 'الوحدة',
                          border: OutlineInputBorder(),
                          isDense: true),
                      items: baseUnitNames
                          .map((u) => DropdownMenuItem(value: u, child: Text(u)))
                          .toList(),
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
                  if (c.type == kRuleMaxCover) ...[
                    const SizedBox(height: 10),
                    DropdownButtonFormField<int>(
                      initialValue: (c.maxDays >= 1 && c.maxDays <= 5)
                          ? c.maxDays
                          : 2,
                      decoration: const InputDecoration(
                          labelText: 'الحد الأقصى لأيام التغطية في الأسبوع',
                          border: OutlineInputBorder(),
                          isDense: true),
                      items: [1, 2, 3, 4, 5]
                          .map((d) => DropdownMenuItem(
                              value: d, child: Text('$d')))
                          .toList(),
                      onChanged: (v) => setD(() => c.maxDays = v ?? 2),
                    ),
                  ],
                  ],
                  const SizedBox(height: 10),
                  Text(
                    c.isComplete ? 'القاعدة: ${c.describe}' : 'أكمل الاختيارات',
                    style: TextStyle(
                        fontSize: 12,
                        color: c.isComplete
                            ? const Color(0xFF22C55E)
                            : Colors.white54),
                  ),
                  if (c.type == kRuleLink)
                    const Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'مثل قاعدة جوكر محرم بك والموظف الأساسي لمحرم بك: إذا كان الثاني في إجازة أو مُكلَّفًا أو انتقل من مكانه، '
                          'ينتقل الأول (إن كان جوكر ومتاحًا) إلى وحدته للتغطية. وأي سجل في اليومية له الأولوية.',
                          style: TextStyle(fontSize: 11, color: Colors.white54)),
                    ),
                  if (c.type == kRuleDayOff)
                    const Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'في اليوم المحدد لا يُوزَّع الموظف ويصبح «احتياطي». '
                          'للقواعد الأساسية والسجلات (إجازة أو تكليف أو تغطية مسجلة) الأولوية.',
                          style: TextStyle(fontSize: 11, color: Colors.white54)),
                    ),
                  if (c.type == kRulePinUnit)
                    const Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'يبقى الموظف في الوحدة المحددة كل أيام الأسبوع ما دام في مكانه الأساسي. '
                          'للقواعد الأساسية والسجلات الأولوية.',
                          style: TextStyle(fontSize: 11, color: Colors.white54)),
                    ),
                  if (c.type == kRuleMaxCover)
                    const Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'يُحتسب عدد أيام التغطية من السبت. بعد بلوغ الحد يعود الموظف إلى مكانه الأساسي في باقي الأسبوع. '
                          'التغطية المسجلة في اليومية لا تُلغى.',
                          style: TextStyle(fontSize: 11, color: Colors.white54)),
                    ),
                  if (c.type == kRuleApart)
                    const Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'تنبيه فقط: إذا وُزّع الاثنان في الوحدة نفسها في اليوم نفسه يظهر تحذير ويتلوّن اليوم بالأحمر.',
                          style: TextStyle(fontSize: 11, color: Colors.white54)),
                    ),
                  if (c.type == kRuleNotTogether)
                    const Padding(
                      padding: EdgeInsets.only(top: 6),
                      child: Text(
                          'تنبيه فقط: إذا سُجّلت إجازة للاثنين في اليوم نفسه يظهر تحذير، ولا يمنع ذلك التسجيل.',
                          style: TextStyle(fontSize: 11, color: Colors.white54)),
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
        backgroundColor: const Color(0xFF1E293B),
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
    final jokers = widget.jokerNames;
    final sheet4 = companySheetJokers(jokers, r);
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
                    backgroundColor: const Color(0xFF1E293B),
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
        floatingActionButton: dirty
            ? FloatingActionButton.extended(
                backgroundColor: const Color(0xFF22C55E),
                foregroundColor: Colors.black,
                onPressed: () async {
                  await widget.onSave(r);
                  dirty = false;
                  if (context.mounted) Navigator.pop(context);
                },
                icon: const Icon(Icons.check_rounded),
                label: const Text('حفظ القواعد',
                    style: TextStyle(fontWeight: FontWeight.bold)),
              )
            : null,
        body: ListView(
          padding: const EdgeInsets.fromLTRB(16, 12, 16, 100),
          children: [
            Container(
              padding: const EdgeInsets.all(12),
              margin: const EdgeInsets.only(bottom: 12),
              decoration: BoxDecoration(
                color: const Color(0xFF38BDF8).withOpacity(0.12),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: const Color(0xFF38BDF8)),
              ),
              child: const Text(
                'القواعد نفسها ثابتة، وهنا تحدّد من يتولّى كل دور والوحدات. '
                'يسري التغيير على الأسابيع التي تُنشأ لاحقًا (أو عند الضغط على «تحديث ذكي»)، '
                'ولا يؤثر على الأسابيع المحفوظة ولا على التعديلات اليدوية.',
                style: TextStyle(fontSize: 12),
              ),
            ),
            Builder(builder: (_) {
              final team = [...widget.jokerNames, ...widget.peopleNames];
              final names = <String>{
                r.ajamiJoker, r.abisJoker, r.moharamJoker, r.montazaJoker,
                r.rotationLead, r.moharamBasic, r.saturdayAbisName,
                ...r.ajamiChain, ...r.partners, ...r.companyJokers,
                for (final c in r.custom) ...c.allNames,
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
                  color: Colors.redAccent.withOpacity(0.12),
                  borderRadius: BorderRadius.circular(12),
                  border: Border.all(color: Colors.redAccent),
                ),
                child: Text(
                  'أسماء في القواعد غير موجودة في الفريق (لن تعمل القواعد الخاصة بها): '
                  '${missing.join('، ')}. اختر الاسم الصحيح من القائمة.',
                  style: const TextStyle(fontSize: 12),
                ),
              );
            }),
            if (!r.hasAnyPerson && r.custom.isEmpty)
              Container(
                padding: const EdgeInsets.all(12),
                margin: const EdgeInsets.only(bottom: 12),
                decoration: BoxDecoration(
                  color: Colors.amber.withOpacity(0.12),
                  borderRadius: BorderRadius.circular(12),
                  border: Border.all(color: Colors.amber),
                ),
                child: const Text(
                  'القواعد فارغة: لا توجد أسماء محددة لأي دور. '
                  'إذا استرجعت نسخة احتياطية من الإصدار 2 أو 3 فستعود القواعد تلقائيًا. '
                  'وإن لم يكن كذلك، فاختر من يتولى كل دور أدناه ثم اضغط «حفظ القواعد».',
                  style: TextStyle(fontSize: 12),
                ),
              ),
            _customSection(),
            _section('شيت الجواكر للشركة',
                'يتضمن الشيت أربعة جواكر فقط كما في القالب. رتّبهم هنا (وإن تُركت فارغة تؤخذ أول أربعة أسماء من جدول الجواكر).',
                [
                  _ordered('الجواكر في الشيت (بالترتيب):', r.companyJokers,
                      jokers,
                      max: 4),
                  Text('ما سيظهر في الشيت حاليًا: ${sheet4.join('، ')}',
                      style: const TextStyle(
                          fontSize: 12, color: Color(0xFF22C55E))),
                ]),
            _section('جوكر العجمي', 'ثابت في العجمي ما دام فيها موظف أساسي واحد فقط.', [
              _person('الجوكر', r.ajamiJoker, (v) => r.ajamiJoker = v),
              _unit('موقعه الثابت', r.ajamiJokerUnit, (v) => r.ajamiJokerUnit = v),
              _unit('موقعه بعد تعيين موظف أساسي آخر', r.ajamiJokerAltUnit,
                  (v) => r.ajamiJokerAltUnit = v),
              _ordered('البدلاء وقت إجازته (بالترتيب، ثم أي جوكر متاح):',
                  r.ajamiChain, jokers),
            ],
                deleted: r.ajamiJoker.trim().isEmpty,
                onDelete: () {
                  r.ajamiJoker = '';
                  r.ajamiChain.clear();
                }),
            _section('جوكر أبيس', 'ينتقل إلى هذه الوحدات وقت الإجازة فقط.', [
              _person('الجوكر', r.abisJoker, (v) => r.abisJoker = v),
              _unit('موقعه الثابت', r.abisJokerBase, (v) => r.abisJokerBase = v),
              _ordered('وحدات التغطية (بالترتيب):', r.abisJokerCovers,
                  baseUnitNames),
            ],
                deleted: r.abisJoker.trim().isEmpty,
                onDelete: () => r.abisJoker = ''),
            _section('جوكر محرم بك / المنتزه',
                'يعمل في المنتزه يومين بالتناوب أسبوعًا بعد أسبوع، وفي محرم بك باقي الأسبوع، وهو مرتبط بالموظف الأساسي لمحرم بك.',
                [
                  _person('الجوكر', r.moharamJoker, (v) => r.moharamJoker = v),
                  _person('الموظف الأساسي لمحرم بك المرتبط به', r.moharamBasic,
                      (v) => r.moharamBasic = v),
                  _ordered('وحدات التغطية وقت الإجازة (بالترتيب):',
                      r.moharamJokerCovers, baseUnitNames),
                ],
                deleted: r.moharamJoker.trim().isEmpty &&
                    r.moharamBasic.trim().isEmpty,
                onDelete: () {
                  r.moharamJoker = '';
                  r.moharamBasic = '';
                }),
            _section('جوكر المنتزه', 'ثابت في المنتزه ما دام فيها موظف أساسي واحد فقط.', [
              _person('الجوكر', r.montazaJoker, (v) => r.montazaJoker = v),
              _unit('موقعه الثابت', r.montazaJokerUnit,
                  (v) => r.montazaJokerUnit = v),
              _unit('موقعه بعد تعيين موظف أساسي آخر', r.montazaJokerAltUnit,
                  (v) => r.montazaJokerAltUnit = v),
            ],
                deleted: r.montazaJoker.trim().isEmpty,
                onDelete: () => r.montazaJoker = ''),
            _section('التناوب أبيس / برج العرب',
                'زر التناوب في الأسبوع يبدّل أماكنهم. إذا كانت في البرج إجازة، يذهب الاثنان إلى البرج.',
                [
                  _person('الجوكر الأول', r.rotationLead, (v) => r.rotationLead = v),
                  _ordered('شركاؤه في التناوب:', r.partners, jokers),
                ],
                deleted: r.rotationLead.trim().isEmpty && r.partners.isEmpty,
                onDelete: () {
                  r.rotationLead = '';
                  r.partners.clear();
                }),
            _section(
                'قاعدة السبت (خدمات مصر ← أبيس)',
                'يوم السبت إجازة رسمية في مجمع خدمات مصر، ويكون هذا الموظف في أبيس. '
                    'لذلك لا يذهب المشرف إلى أبيس يوم السبت ما دام الموظف موجودًا، '
                    'وإذا غاب بقي المشرف في أبيس.',
                [
                  _person('موظف خدمات مصر الذي يعمل في أبيس يوم السبت',
                      r.saturdayAbisName, (v) => r.saturdayAbisName = v),
                ],
                deleted: r.saturdayAbisName.trim().isEmpty,
                onDelete: () => r.saturdayAbisName = ''),
            _section(
                'المشرف',
                'ثابت: أبيس ثلاثة أيام (السبت والإثنين والأربعاء)، والميناء مرة في الشهر. '
                    'وإذا كان ${r.abisJoker.isEmpty ? 'جوكر أبيس' : shortName(r.abisJoker)} خارج أبيس يذهب المشرف إلى أبيس، '
                    'ولا يذهب إلى محرم بك في اليوم الذي يكون فيه ${r.moharamJoker.isEmpty ? 'جوكر محرم بك' : shortName(r.moharamJoker)} هناك.',
                [
              _ordered('وحدات لا يُجمع منها أكثر من وحدة في الأسبوع (يوم الأحد):',
                  r.supExclusive, baseUnitNames),
              _ordered('الوحدات المرنة (الثلاثاء والخميس):', r.supFlex,
                  baseUnitNames),
            ]),
          ],
        ),
      ),
    );
  }
}
