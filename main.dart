import 'dart:convert';
import 'dart:io';
import 'package:flutter/material.dart';
import 'package:flutter/services.dart';
import 'package:shared_preferences/shared_preferences.dart';
import 'package:excel/excel.dart' as xls;
import 'package:path_provider/path_provider.dart';
import 'package:permission_handler/permission_handler.dart';
import 'package:share_plus/share_plus.dart';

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

  Employee({
    required this.id,
    required this.name,
    required this.unit,
    required this.role,
    this.gov = 'الإسكندرية',
  });

  Map<String, dynamic> toJson() => {
        'id': id,
        'name': name,
        'unit': unit,
        'role': role,
        'gov': gov,
      };

  factory Employee.fromJson(Map<String, dynamic> j) => Employee(
        id: j['id'] ?? DateTime.now().millisecondsSinceEpoch.toString(),
        name: j['name'] ?? '',
        unit: j['unit'] ?? '',
        role: j['role'] ?? 'أساسي',
        gov: j['gov'] ?? 'الإسكندرية',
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
        unit: j['unit'] ?? '',
        gov: j['gov'] ?? 'الإسكندرية',
      );
}

// ==================== HELPERS ====================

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

Future<Directory> getA2RDirectory() async {
  if (Platform.isAndroid) {
    await Permission.storage.request();
    await Permission.manageExternalStorage.request();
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


Future<xls.Excel> loadTemplateExcel(String assetPath) async {
  try {
    final data = await rootBundle.load(assetPath);
    final bytes = data.buffer.asUint8List(data.offsetInBytes, data.lengthInBytes);
    return xls.Excel.decodeBytes(bytes);
  } catch (_) {
    return xls.Excel.createExcel();
  }
}

xls.Sheet getFirstSheet(xls.Excel ex) {
  final name = ex.getDefaultSheet() ?? ex.tables.keys.first;
  return ex[name];
}

// ==================== MAIN SCREEN ====================

class MainHomeScreen extends StatefulWidget {
  const MainHomeScreen({super.key});

  @override
  State<MainHomeScreen> createState() => _MainHomeScreenState();
}

class _MainHomeScreenState extends State<MainHomeScreen> {
  int _tabIndex = 0;
  List<Employee> employees = [];
  List<DailyRecord> records = [];
  Map<String, Map<String, Map<String, String>>> weeklyJokers = {};
  Map<String, List<SupervisorMove>> weeklySupervisors = {};
  bool rotationSwapped = false;
  bool loading = true;

  final List<String> defaultOperationalJokers = [
    'احمد جابر',
    'محمد احمد',
    'باسم محمد',
    'باسم مصطفي',
    'محمد زكريا',
    'احمد فريد',
    'احمد وليد',
  ];

  @override
  void initState() {
    super.initState();
    _initData();
  }

  Future<void> _initData() async {
    final prefs = await SharedPreferences.getInstance();
    final empStr = prefs.getString('a2r_employees');
    final recStr = prefs.getString('a2r_records');
    final jkrStr = prefs.getString('a2r_weekly_jokers');
    final supStr = prefs.getString('a2r_weekly_supervisors');
    rotationSwapped = prefs.getBool('a2r_rotation') ?? false;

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

    await _ensureEmptyTemplates();
    if (mounted) setState(() => loading = false);
  }

  List<Employee> _defaultTeam() {
    int i = 1;
    Employee mk(String n, String u, String r) =>
        Employee(id: 'emp_${i++}', name: n, unit: u, role: r);
    return [
      mk('احمد جابر', 'مرور العجمي', 'جوكر'),
      mk('محمد احمد', 'مرور أبيس', 'جوكر'),
      mk('باسم محمد', 'تغطيات', 'جوكر'),
      mk('باسم مصطفي', 'مرور المنتزه', 'جوكر'),
      mk('محمد زكريا', 'تناوب أبيس/برج العرب', 'جوكر'),
      mk('احمد فريد', 'تناوب برج العرب/أبيس', 'جوكر'),
      mk('احمد وليد', 'مرور محرم بك', 'أساسي'),
      mk('أمير', 'مرور محرم بك', 'أساسي'),
      mk('سماح', 'مرور المنتزه', 'أساسي'),
      mk('خالد', 'مرور أبيس', 'أساسي'),
      mk('محمد دندن', 'مرور أبيس', 'أساسي'),
      mk('كريم', 'مرور العجمي', 'أساسي'),
      mk('زياد', 'برج العرب', 'أساسي'),
      mk('مصطفى', 'برج العرب', 'أساسي'),
      mk('أحمد سعيد', 'مجمع خدمات مصر', 'أساسي'),
      mk('أحمد مجدي', 'مرور القباري', 'أساسي'),
      mk('أحمد رمضان', 'الإسكندرية', 'مشرف'),
    ];
  }

  Future<void> _saveAll() async {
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
  }

  Future<void> _ensureEmptyTemplates() async {
    try {
      final dir = await getA2RDirectory();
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

  void _snack(String msg, {bool isError = false}) {
    ScaffoldMessenger.of(context).showSnackBar(
      SnackBar(
        content: Text(msg, style: const TextStyle(color: Colors.white)),
        backgroundColor:
            isError ? const Color(0xFFDC2626) : const Color(0xFF16A34A),
        behavior: SnackBarBehavior.floating,
        shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(12)),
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
        onAdd: (r) async {
          setState(() => records.insert(0, r));
          await _saveAll();
          _snack('تم تسجيل ${r.type} لـ ${r.employeeName}');
        },
        onDelete: (id) async {
          setState(() => records.removeWhere((e) => e.id == id));
          await _saveAll();
        },
      ),
      WeeklyTab(
        employees: employees,
        records: records,
        jokerNames: defaultOperationalJokers,
        weeklyJokers: weeklyJokers,
        weeklySupervisors: weeklySupervisors,
        rotationSwapped: rotationSwapped,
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
      ),
      TeamTab(
        employees: employees,
        onChanged: () async {
          setState(() {});
          await _saveAll();
        },
        onBackup: () async {
          final dir = await getA2RDirectory();
          final file = File('${dir.path}/A2R_Team_Backup.json');
          final payload = jsonEncode({
            'employees': employees.map((e) => e.toJson()).toList(),
            'records': records.map((e) => e.toJson()).toList(),
            'weeklyJokers': weeklyJokers,
          });
          await file.writeAsString(payload);
          _snack('تم حفظ النسخة الاحتياطية في مجلد A2R Team');
          await Share.shareXFiles([XFile(file.path)], text: 'نسخة احتياطية A2R Team');
        },
        onNotify: _snack,
      ),
    ];

    return Scaffold(
      body: pages[_tabIndex],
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

// ==================== 1. DAILY TAB ====================

class DailyTab extends StatefulWidget {
  final List<Employee> employees;
  final List<DailyRecord> records;
  final Future<void> Function(DailyRecord) onAdd;
  final Future<void> Function(String) onDelete;

  const DailyTab({
    super.key,
    required this.employees,
    required this.records,
    required this.onAdd,
    required this.onDelete,
  });

  @override
  State<DailyTab> createState() => _DailyTabState();
}

class _DailyTabState extends State<DailyTab> {
  DateTime selectedDate = DateTime.now();

  void _openAddDialog() {
    if (widget.employees.isEmpty) return;
    Employee selectedEmp = widget.employees.first;
    String selectedType = 'اعتيادي';
    String coveredBy = '';
    final reasonCtrl = TextEditingController();
    final notesCtrl = TextEditingController();
    final types = [
      'اعتيادي',
      'عارضة',
      'مرضي',
      'غياب',
      'تأخير',
      'جزاء إداري'
    ];
    final jokers =
        widget.employees.where((e) => e.role == 'جوكر').map((e) => e.name).toList();

    showModalBottomSheet(
      context: context,
      isScrollControlled: true,
      backgroundColor: const Color(0xFF1E293B),
      shape: const RoundedRectangleBorder(
        borderRadius: BorderRadius.vertical(top: Radius.circular(24)),
      ),
      builder: (ctx) => StatefulBuilder(
        builder: (ctx, setModal) => Padding(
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
                Text(
                  'تسجيل حالة - ${formatArabicDate(selectedDate)}',
                  style: const TextStyle(
                      fontSize: 18, fontWeight: FontWeight.bold),
                ),
                const SizedBox(height: 16),
                DropdownButtonFormField<Employee>(
                  value: selectedEmp,
                  decoration: const InputDecoration(
                    labelText: 'الموظف',
                    border: OutlineInputBorder(),
                  ),
                  items: widget.employees
                      .map((e) => DropdownMenuItem(
                            value: e,
                            child: Text('${e.name} (${e.unit})'),
                          ))
                      .toList(),
                  onChanged: (v) {
                    if (v != null) setModal(() => selectedEmp = v);
                  },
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
                      selectedColor: const Color(0xFF22C55E),
                      onSelected: (_) => setModal(() => selectedType = t),
                    );
                  }).toList(),
                ),
                const SizedBox(height: 12),
                if (jokers.isNotEmpty)
                  DropdownButtonFormField<String>(
                    value: coveredBy.isEmpty ? null : coveredBy,
                    decoration: const InputDecoration(
                      labelText: 'تغطية بواسطة (اختياري)',
                      border: OutlineInputBorder(),
                    ),
                    items: [
                      const DropdownMenuItem(value: '', child: Text('بدون تغطية')),
                      ...jokers
                          .map((j) => DropdownMenuItem(value: j, child: Text(j))),
                    ],
                    onChanged: (v) => setModal(() => coveredBy = v ?? ''),
                  ),
                const SizedBox(height: 12),
                if (selectedType == 'جزاء إداري' || selectedType == 'تأخير')
                  TextField(
                    controller: reasonCtrl,
                    decoration: const InputDecoration(
                      labelText: 'سبب الجزاء / تفاصيل التأخير',
                      border: OutlineInputBorder(),
                    ),
                  ),
                const SizedBox(height: 10),
                TextField(
                  controller: notesCtrl,
                  decoration: const InputDecoration(
                    labelText: 'ملاحظات إضافية',
                    border: OutlineInputBorder(),
                  ),
                ),
                const SizedBox(height: 16),
                FilledButton.icon(
                  onPressed: () async {
                    final rec = DailyRecord(
                      id: DateTime.now().millisecondsSinceEpoch.toString(),
                      date: formatDateIso(selectedDate),
                      employeeId: selectedEmp.id,
                      employeeName: selectedEmp.name,
                      unit: selectedEmp.unit,
                      type: selectedType,
                      penaltyReason: reasonCtrl.text.trim(),
                      notes: notesCtrl.text.trim(),
                      coveredBy: coveredBy,
                    );
                    Navigator.pop(ctx);
                    await widget.onAdd(rec);
                  },
                  icon: const Icon(Icons.check_rounded),
                  label: const Text('حفظ التسجيل'),
                ),
              ],
            ),
          ),
        ),
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    final iso = formatDateIso(selectedDate);
    final dayRecords = widget.records.where((r) => r.date == iso).toList();

    return Scaffold(
      appBar: AppBar(title: const Text('A2R Team • اليومية')),
      floatingActionButton: FloatingActionButton.extended(
        onPressed: _openAddDialog,
        backgroundColor: const Color(0xFF22C55E),
        foregroundColor: Colors.black,
        icon: const Icon(Icons.add_rounded),
        label: const Text('تسجيل حالة', style: TextStyle(fontWeight: FontWeight.bold)),
      ),
      body: Column(
        children: [
          Container(
            margin: const EdgeInsets.all(16),
            padding: const EdgeInsets.symmetric(horizontal: 16, vertical: 14),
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
                    final picked = await showDatePicker(
                      context: context,
                      initialDate: selectedDate,
                      firstDate: DateTime(2024),
                      lastDate: DateTime(2030),
                    );
                    if (picked != null) setState(() => selectedDate = picked);
                  },
                  icon: const Icon(Icons.calendar_month_rounded),
                  label: const Text('تغيير اليوم'),
                ),
              ],
            ),
          ),
          if (selectedDate.weekday == DateTime.saturday)
            Container(
              margin: const EdgeInsets.symmetric(horizontal: 16, vertical: 4),
              padding: const EdgeInsets.all(12),
              decoration: BoxDecoration(
                color: const Color(0xFF38BDF8).withOpacity(0.15),
                borderRadius: BorderRadius.circular(12),
                border: Border.all(color: const Color(0xFF38BDF8)),
              ),
              child: const Row(
                children: [
                  Icon(Icons.info_outline, color: Color(0xFF38BDF8)),
                  SizedBox(width: 8),
                  Expanded(
                    child: Text(
                      'قاعدة السبت: مجمع خدمات مصر إجازة رسمية، وأحمد سعيد متواجد في مرور أبيس (+1).',
                      style: TextStyle(fontSize: 13),
                    ),
                  ),
                ],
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
                          title: Text(r.employeeName,
                              style:
                                  const TextStyle(fontWeight: FontWeight.bold)),
                          subtitle: Text(
                            '${r.unit} • ${r.type}${r.coveredBy.isNotEmpty ? ' • تغطية: ${r.coveredBy}' : ''}${r.notes.isNotEmpty ? '\n${r.notes}' : ''}',
                          ),
                          trailing: IconButton(
                            icon: const Icon(Icons.delete_outline,
                                color: Colors.redAccent),
                            onPressed: () => widget.onDelete(r.id),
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
  final Map<String, Map<String, Map<String, String>>> weeklyJokers;
  final Map<String, List<SupervisorMove>> weeklySupervisors;
  final bool rotationSwapped;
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
    required this.weeklyJokers,
    required this.weeklySupervisors,
    required this.rotationSwapped,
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

  @override
  void initState() {
    super.initState();
    weekStart = getNearestSaturday(DateTime.now());
  }

  String get weekKey => formatDateIso(weekStart);

  Map<String, Map<String, String>> _getOrBuildWeek() {
    if (widget.weeklyJokers.containsKey(weekKey)) {
      return widget.weeklyJokers[weekKey]!;
    }
    return _generateSmartWeek();
  }

  Map<String, Map<String, String>> _generateSmartWeek() {
    final Map<String, Map<String, String>> data = {};
    final zakariaUnit = widget.rotationSwapped ? 'برج العرب' : 'مرور أبيس';
    final faridUnit = widget.rotationSwapped ? 'مرور أبيس' : 'برج العرب';

    for (int d = 0; d < 6; d++) {
      final dt = weekStart.add(Duration(days: d));
      final iso = formatDateIso(dt);
      final dayRecs = widget.records.where((r) => r.date == iso).toList();

      String statusFor(String name, String defaultUnit) {
        final found = dayRecs.where((r) =>
            r.employeeName.replaceAll('أ', 'ا').replaceAll('ى', 'ي') ==
                name.replaceAll('أ', 'ا').replaceAll('ى', 'ي') &&
            (r.type == 'اعتيادي' ||
                r.type == 'عارضة' ||
                r.type == 'مرضي' ||
                r.type == 'غياب'));
        if (found.isNotEmpty) return 'إجازة';

        final cov = dayRecs.where((r) =>
            r.coveredBy.replaceAll('أ', 'ا').replaceAll('ى', 'ي') ==
            name.replaceAll('أ', 'ا').replaceAll('ى', 'ي'));
        if (cov.isNotEmpty) return '${cov.first.unit} (تغطية)';

        return defaultUnit;
      }

      data['$d'] = {
        'احمد جابر': statusFor('احمد جابر', 'مرور العجمي'),
        'محمد احمد': statusFor('محمد احمد', 'مرور أبيس'),
        'باسم محمد': statusFor('باسم محمد', 'دعم وتغطيات'),
        'باسم مصطفي': statusFor('باسم مصطفي', 'مرور المنتزه'),
        'محمد زكريا': statusFor('محمد زكريا', zakariaUnit),
        'احمد فريد': statusFor('احمد فريد', faridUnit),
        'احمد وليد': statusFor('احمد وليد', 'مرور محرم بك'),
      };

      if (data['$d']!['احمد وليد'] != 'مرور محرم بك' &&
          data['$d']!['باسم محمد'] == 'دعم وتغطيات') {
        data['$d']!['باسم محمد'] = 'مرور محرم بك (تغطية)';
      }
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

    final endDt = weekStart.add(const Duration(days: 5));
    final dir = await getA2RDirectory();
    final fileName =
        'شيت التشغيل من ${weekStart.day}-${weekStart.month} الي ${endDt.day}-${endDt.month}.xlsx';
    final file = File('${dir.path}/$fileName');
    final bytes = ex.encode();
    if (bytes != null) {
      await file.writeAsBytes(bytes);
      widget.onNotify('تم حفظ $fileName في مجلد A2R Team');
      await Share.shareXFiles([XFile(file.path)], text: fileName);
    }
  }

  Future<void> _exportCompanyJokersSheet() async {
    final data = _getOrBuildWeek();
    final ex = await loadTemplateExcel('assets/joker.xlsx');
    final s = getFirstSheet(ex);
    s.isRTL = true;

    for (int j = 0; j < widget.jokerNames.length; j++) {
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: j + 3, rowIndex: 0))
          .value = xls.TextCellValue(widget.jokerNames[j]);
    }

    for (int d = 0; d < 6; d++) {
      final dt = weekStart.add(Duration(days: d));
      final row = d + 1;
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: row))
          .value = xls.IntCellValue(row);
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: 1, rowIndex: row))
          .value = xls.TextCellValue(formatArabicDate(dt));
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: 2, rowIndex: row))
          .value = xls.TextCellValue('الإسكندرية');
      for (int j = 0; j < widget.jokerNames.length; j++) {
        final name = widget.jokerNames[j];
        s
            .cell(xls.CellIndex.indexByColumnRow(
                columnIndex: j + 3, rowIndex: row))
            .value = xls.TextCellValue(data['$d']?[name] ?? '');
      }
    }

    final endDt = weekStart.add(const Duration(days: 5));
    final dir = await getA2RDirectory();
    final fileName =
        'جدول الزيارات للجواكر من ${weekStart.day}-${weekStart.month} الي ${endDt.day}-${endDt.month}.xlsx';
    final file = File('${dir.path}/$fileName');
    final bytes = ex.encode();
    if (bytes != null) {
      await file.writeAsBytes(bytes);
      widget.onNotify('تم حفظ شيت الشركة في مجلد A2R Team');
      await Share.shareXFiles([XFile(file.path)], text: fileName);
    }
  }

  Future<void> _exportSupervisorsSheet() async {
    final list = widget.weeklySupervisors[weekKey] ??
        List.generate(
          6,
          (d) => SupervisorMove(
            date: formatDateIso(weekStart.add(Duration(days: d))),
            supervisorName: 'أحمد رمضان',
            unit: 'مرور الإسكندرية',
          ),
        );

    final ex = await loadTemplateExcel('assets/supervisor.xlsx');
    final s = getFirstSheet(ex);
    s.isRTL = true;

    for (int d = 0; d < list.length; d++) {
      final dt = weekStart.add(Duration(days: d));
      final row = d + 1;
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: row))
          .value = xls.IntCellValue(row);
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: 1, rowIndex: row))
          .value = xls.TextCellValue(formatArabicDate(dt));
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: 2, rowIndex: row))
          .value = xls.TextCellValue(list[d].supervisorName);
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: 3, rowIndex: row))
          .value = xls.TextCellValue(list[d].unit);
      s
          .cell(xls.CellIndex.indexByColumnRow(columnIndex: 4, rowIndex: row))
          .value = xls.TextCellValue(list[d].gov);
    }

    final endDt = weekStart.add(const Duration(days: 5));
    final dir = await getA2RDirectory();
    final fileName =
        'جدول الزيارات للمشرفين من ${weekStart.day}-${weekStart.month} الي ${endDt.day}-${endDt.month}.xlsx';
    final file = File('${dir.path}/$fileName');
    final bytes = ex.encode();
    if (bytes != null) {
      await file.writeAsBytes(bytes);
      widget.onNotify('تم حفظ شيت المشرفين في مجلد A2R Team');
      await Share.shareXFiles([XFile(file.path)], text: fileName);
    }
  }

  void _editCell(int dayIndex, String jokerName, String currentVal) {
    final ctrl = TextEditingController(text: currentVal);
    showDialog(
      context: context,
      builder: (ctx) => AlertDialog(
        backgroundColor: const Color(0xFF1E293B),
        title: Text('$jokerName (${weekdayName(weekStart.add(Duration(days: dayIndex)))})'),
        content: TextField(
          controller: ctrl,
          decoration: const InputDecoration(
            labelText: 'الوحدة أو الحالة (مثل: أبيس (تغطية) أو إجازة)',
            border: OutlineInputBorder(),
          ),
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx), child: const Text('إلغاء')),
          FilledButton(
            onPressed: () async {
              final data = _getOrBuildWeek();
              data['$dayIndex'] ??= {};
              data['$dayIndex']![jokerName] = ctrl.text.trim();
              if (jokerName == 'باسم مصطفي' &&
                  ctrl.text.trim() != 'مرور المنتزه' &&
                  ctrl.text.trim() != 'إجازة') {
                widget.onNotify(
                    'تنبيه: باسم مصطفى ثابت على الشباك التالت بالمنتزه (السحب للضرورة القصوى فقط)',
                    isError: true);
              }
              Navigator.pop(ctx);
              await widget.onUpdateJokers(weekKey, data);
            },
            child: const Text('حفظ'),
          ),
        ],
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    final data = _getOrBuildWeek();
    final endDt = weekStart.add(const Duration(days: 5));

    return Scaffold(
      appBar: AppBar(title: const Text('جداول الخميس الأسبوعية')),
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
                Wrap(
                  spacing: 8,
                  runSpacing: 8,
                  alignment: WrapAlignment.center,
                  children: [
                    FilledButton.tonalIcon(
                      onPressed: () async {
                        await widget.onToggleRotation();
                        await widget.onUpdateJokers(
                            weekKey, _generateSmartWeek());
                      },
                      icon: const Icon(Icons.swap_horiz_rounded),
                      label: Text(widget.rotationSwapped
                          ? 'التناوب: زكريا (برج) / فريد (أبيس)'
                          : 'التناوب: زكريا (أبيس) / فريد (برج)'),
                    ),
                    OutlinedButton.icon(
                      onPressed: () => widget.onUpdateJokers(
                          weekKey, _generateSmartWeek()),
                      icon: const Icon(Icons.auto_awesome_rounded),
                      label: const Text('تحديث ذكي من الإجازات'),
                    ),
                  ],
                ),
              ],
            ),
          ),
          const SizedBox(height: 12),
          Wrap(
            spacing: 8,
            runSpacing: 8,
            children: [
              FilledButton.icon(
                onPressed: _exportOperationalSheet,
                icon: const Icon(Icons.table_chart_rounded),
                label: const Text('شيت التشغيل (9 أعمدة)'),
              ),
              FilledButton.tonalIcon(
                onPressed: _exportCompanyJokersSheet,
                icon: const Icon(Icons.business_rounded),
                label: const Text('شيت الجواكر للشركة'),
              ),
              FilledButton.tonalIcon(
                onPressed: _exportSupervisorsSheet,
                icon: const Icon(Icons.supervisor_account_rounded),
                label: const Text('شيت المشرفين'),
              ),
            ],
          ),
          const SizedBox(height: 16),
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
        ],
      ),
    );
  }
}

// ==================== 3. MONTHLY TAB ====================

class MonthlyTab extends StatefulWidget {
  final List<Employee> employees;
  final List<DailyRecord> records;
  final void Function(String, {bool isError}) onNotify;

  const MonthlyTab({
    super.key,
    required this.employees,
    required this.records,
    required this.onNotify,
  });

  @override
  State<MonthlyTab> createState() => _MonthlyTabState();
}

class _MonthlyTabState extends State<MonthlyTab> {
  late DateTime fromDate;
  late DateTime toDate;

  @override
  void initState() {
    super.initState();
    final now = DateTime.now();
    fromDate = DateTime(now.year, now.month, 1);
    toDate = DateTime(now.year, now.month + 1, 0);
  }

  List<DailyRecord> _filtered() {
    return widget.records.where((r) {
      final dt = DateTime.tryParse(r.date);
      if (dt == null) return false;
      return !dt.isBefore(fromDate) && !dt.isAfter(toDate);
    }).toList();
  }

  Future<void> _exportManPower() async {
    final recs = _filtered();
    final ex = await loadTemplateExcel('assets/manpower.xlsx');
    final s = getFirstSheet(ex);
    s.isRTL = true;

    for (int i = 0; i < widget.employees.length; i++) {
      final emp = widget.employees[i];
      final empRecs = recs.where((r) => r.employeeId == emp.id).toList();
      int annual = empRecs.where((r) => r.type == 'اعتيادي').length;
      int casual = empRecs.where((r) => r.type == 'عارضة').length;
      int absent = empRecs.where((r) => r.type == 'غياب').length;
      int sick = empRecs.where((r) => r.type == 'مرضي').length;
      int late = empRecs.where((r) => r.type == 'تأخير').length;
      int adminPen = empRecs.where((r) => r.type == 'جزاء إداري').length;
      String reasons = empRecs
          .map((r) => r.penaltyReason)
          .where((e) => e.isNotEmpty)
          .join(' / ');
      String notes =
          empRecs.map((r) => r.notes).where((e) => e.isNotEmpty).join(' / ');

      final row = i + 1;
      final vals = [
        xls.IntCellValue(row),
        xls.TextCellValue(emp.name),
        xls.TextCellValue(emp.unit),
        xls.TextCellValue(emp.gov),
        xls.IntCellValue(annual),
        xls.IntCellValue(casual),
        xls.IntCellValue(absent),
        xls.IntCellValue(sick),
        xls.IntCellValue(late),
        xls.IntCellValue(0),
        xls.IntCellValue(adminPen),
        xls.TextCellValue(reasons),
        xls.TextCellValue(notes),
      ];
      for (int c = 0; c < vals.length; c++) {
        s
            .cell(xls.CellIndex.indexByColumnRow(columnIndex: c, rowIndex: row))
            .value = vals[c];
      }
    }

    final dir = await getA2RDirectory();
    final fileName = 'ManPower_${fromDate.year}_${fromDate.month}.xlsx';
    final file = File('${dir.path}/$fileName');
    final bytes = ex.encode();
    if (bytes != null) {
      await file.writeAsBytes(bytes);
      widget.onNotify('تم حفظ $fileName في مجلد A2R Team');
      await Share.shareXFiles([XFile(file.path)], text: fileName);
    }
  }

  @override
  Widget build(BuildContext context) {
    final recs = _filtered();
    return Scaffold(
      appBar: AppBar(title: const Text('تقفيل الشهر • ManPower')),
      body: Column(
        children: [
          Padding(
            padding: const EdgeInsets.all(16),
            child: Row(
              children: [
                Expanded(
                  child: OutlinedButton(
                    onPressed: () async {
                      final d = await showDatePicker(
                        context: context,
                        initialDate: fromDate,
                        firstDate: DateTime(2024),
                        lastDate: DateTime(2030),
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
                      final d = await showDatePicker(
                        context: context,
                        initialDate: toDate,
                        firstDate: DateTime(2024),
                        lastDate: DateTime(2030),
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
          const SizedBox(height: 12),
          Expanded(
            child: ListView.builder(
              padding: const EdgeInsets.symmetric(horizontal: 16),
              itemCount: widget.employees.length,
              itemBuilder: (_, i) {
                final emp = widget.employees[i];
                final empRecs =
                    recs.where((r) => r.employeeId == emp.id).toList();
                final a = empRecs.where((r) => r.type == 'اعتيادي').length;
                final c = empRecs.where((r) => r.type == 'عارضة').length;
                final ab = empRecs.where((r) => r.type == 'غياب').length;
                final s = empRecs.where((r) => r.type == 'مرضي').length;
                return Card(
                  color: const Color(0xFF1E293B),
                  margin: const EdgeInsets.only(bottom: 8),
                  child: ListTile(
                    title: Text(emp.name,
                        style: const TextStyle(fontWeight: FontWeight.bold)),
                    subtitle: Text(emp.unit),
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

class TeamTab extends StatelessWidget {
  final List<Employee> employees;
  final Future<void> Function() onChanged;
  final Future<void> Function() onBackup;
  final void Function(String, {bool isError}) onNotify;

  const TeamTab({
    super.key,
    required this.employees,
    required this.onChanged,
    required this.onBackup,
    required this.onNotify,
  });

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
                hintText: 'أحمد علي - مرور المنتزه - أساسي\nمحمد حسن - تغطيات - جوكر',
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
                  employees.add(Employee(
                    id: '${DateTime.now().microsecondsSinceEpoch}_$added',
                    name: name,
                    unit: unit,
                    role: role,
                  ));
                  added++;
                }
              }
              Navigator.pop(ctx);
              await onChanged();
              onNotify('تمت إضافة $added فرد بنجاح');
            },
            child: const Text('إضافة الكل'),
          ),
        ],
      ),
    );
  }

  void _openEditEmployee(BuildContext context, {Employee? emp}) {
    final nameCtrl = TextEditingController(text: emp?.name ?? '');
    final unitCtrl = TextEditingController(text: emp?.unit ?? '');
    String role = emp?.role ?? 'أساسي';

    showDialog(
      context: context,
      builder: (ctx) => StatefulBuilder(
        builder: (ctx, setD) => AlertDialog(
          backgroundColor: const Color(0xFF1E293B),
          title: Text(emp == null ? 'إضافة فرد جديد' : 'تعديل بيانات'),
          content: Column(
            mainAxisSize: MainAxisSize.min,
            children: [
              TextField(
                controller: nameCtrl,
                decoration: const InputDecoration(
                    labelText: 'الاسم', border: OutlineInputBorder()),
              ),
              const SizedBox(height: 10),
              TextField(
                controller: unitCtrl,
                decoration: const InputDecoration(
                    labelText: 'الوحدة / الفرع', border: OutlineInputBorder()),
              ),
              const SizedBox(height: 10),
              DropdownButtonFormField<String>(
                value: ['أساسي', 'جوكر', 'مشرف'].contains(role) ? role : 'أساسي',
                decoration: const InputDecoration(
                    labelText: 'الوظيفة', border: OutlineInputBorder()),
                items: ['أساسي', 'جوكر', 'مشرف']
                    .map((r) => DropdownMenuItem(value: r, child: Text(r)))
                    .toList(),
                onChanged: (v) => setD(() => role = v ?? 'أساسي'),
              ),
            ],
          ),
          actions: [
            TextButton(
                onPressed: () => Navigator.pop(ctx), child: const Text('إلغاء')),
            FilledButton(
              onPressed: () async {
                if (nameCtrl.text.trim().isEmpty) return;
                if (emp == null) {
                  employees.add(Employee(
                    id: DateTime.now().millisecondsSinceEpoch.toString(),
                    name: nameCtrl.text.trim(),
                    unit: unitCtrl.text.trim(),
                    role: role,
                  ));
                } else {
                  emp.name = nameCtrl.text.trim();
                  emp.unit = unitCtrl.text.trim();
                  emp.role = role;
                }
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

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      appBar: AppBar(
        title: Text('إدارة التيم (${employees.length})'),
        actions: [
          IconButton(
            tooltip: 'نسخة احتياطية',
            icon: const Icon(Icons.backup_rounded),
            onPressed: onBackup,
          ),
          IconButton(
            tooltip: 'لصق جماعي',
            icon: const Icon(Icons.content_paste_go_rounded),
            onPressed: () => _openBulkPaste(context),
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
      body: ReorderableListView.builder(
        padding: const EdgeInsets.fromLTRB(16, 8, 16, 90),
        buildDefaultDragHandles: false,
        itemCount: employees.length,
        onReorder: (oldIndex, newIndex) async {
          if (newIndex > oldIndex) newIndex -= 1;
          final item = employees.removeAt(oldIndex);
          employees.insert(newIndex, item);
          await onChanged();
        },
        itemBuilder: (_, i) {
          final e = employees[i];
          return Card(
            key: ValueKey(e.id),
            color: const Color(0xFF1E293B),
            margin: const EdgeInsets.only(bottom: 8),
            child: ListTile(
              leading: Row(
                mainAxisSize: MainAxisSize.min,
                children: [
                  ReorderableDragStartListener(
                    index: i,
                    child: const Padding(
                      padding: EdgeInsets.only(left: 8),
                      child: Icon(Icons.drag_handle_rounded, color: Colors.white54),
                    ),
                  ),
                  CircleAvatar(
                    backgroundColor: e.role == 'جوكر'
                        ? Colors.amber.withOpacity(0.2)
                        : e.role == 'مشرف'
                            ? const Color(0xFF38BDF8).withOpacity(0.2)
                            : const Color(0xFF22C55E).withOpacity(0.2),
                    child: Text(
                      '${i + 1}',
                      style: const TextStyle(fontWeight: FontWeight.bold),
                    ),
                  ),
                ],
              ),
              title: Text(e.name,
                  style: const TextStyle(fontWeight: FontWeight.bold)),
              subtitle: Text('${e.unit} • ${e.role}'),
              onTap: () => _openEditEmployee(context, emp: e),
              trailing: IconButton(
                icon: const Icon(Icons.delete_outline, color: Colors.redAccent),
                onPressed: () async {
                  employees.removeAt(i);
                  await onChanged();
                },
              ),
            ),
          );
        },
      ),
    );
  }
}
