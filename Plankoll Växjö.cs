using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Shapes;
using VMS.TPS.Common.Model.API;
using VMS.TPS.Common.Model.Types;
using System.Reflection;
using System.Windows.Interop;
using System.Diagnostics;
using System.Data.SqlClient;
using System.IO;
using System.Windows.Media.Imaging;
using Path = System.IO.Path;
using System.Text.RegularExpressions;

namespace VMS.TPS
{
    public class Script
    {
        // ═══════════════════════════════════════════════
        // DATAKLASSER
        // ═══════════════════════════════════════════════

        public class ReferencePointSqlResult
        {
            public string Name { get; set; }
            public double RefPointDose { get; set; }
            public double RxDosePerFraction { get; set; }
            public int Fractions { get; set; }
            public double PrescriptionTotalDose { get; set; }
            public double RtFxDose { get; set; }
            public int RtFraction { get; set; }
            public double RtTotalDose { get; set; }
            public string Status { get; set; }
        }

        private class CheckResult
        {
            public string Title { get; set; }
            public bool? Passed { get; set; }
            public string Summary { get; set; }
            public List<string> Details { get; set; }
            public CheckResult() { Summary = ""; Details = new List<string>(); }
        }

        // ═══════════════════════════════════════════════
        // KONSTANTER
        // ═══════════════════════════════════════════════

        //För att komma åt via SQL
        private static string _sqlConnString = null;
        const string SQL_CONN_FILE =
            @"\\ltg\grupp\LSV\Vaxjo\Mft\MF\1. Strålterapi\6. Mjukvaror\MIQA\Scripting\aria_account_info_tbox.txt"; //Textfil med texten: Data Source=[namnet på Ariaservern];Initial Catalog=VARIAN;User ID=[Anvnamn];Password=[Lösen];

        const double LATERAL_THRESHOLD_CM = 3.0;

        private Window hostWindow;

        // ═══════════════════════════════════════════════
        // ENTRY POINT
        // ═══════════════════════════════════════════════

        public void Execute(ScriptContext context, Window window)
        {
            hostWindow = window;

            if (context == null || context.Patient == null ||
                context.PlanSetup == null || context.PlanSetup.StructureSet == null)
            {
                MessageBox.Show("Öppna en plan!", "PlanKoll Växjö",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (_sqlConnString == null)
            {
                try { _sqlConnString = File.ReadAllText(SQL_CONN_FILE).Trim(); }
                catch (Exception ex)
                {
                    MessageBox.Show("Kunde inte läsa SQL-anslutningsfilen:\n" + ex.Message,
                        "PlanKoll Växjö", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
            }

            Patient patient = context.Patient;
            PlanSetup plan = context.PlanSetup;
            ExternalPlanSetup extplan = context.ExternalPlanSetup;
            StructureSet ss = context.StructureSet ?? plan.StructureSet;
            int? ps = GetPatientSerFromAria(context.Patient.Id);

            var results = new List<CheckResult>();

            results.Add(ReportPlanHistory(plan));
            results.Add(CheckStartAndNotes(ps.Value, plan));       
            results.Add(CheckCourseAndPrescription(plan));          
            results.Add(CheckPlanGeometry(plan, ss));               
            results.Add(CheckFieldNamesAndNumbering(plan));
            results.Add(CheckCouchStructures(ss));
            results.Add(CheckCollisionRisk(plan, ss));
            results.Add(CheckBolusConsistency(plan));
            results.Add(CheckSetupImages(plan));
            results.Add(CheckTargetApproval(ss));
            results.Add(CheckDIBH(plan, ss));
            results.AddRange(ReportReferencePoints(plan));
            results.AddRange(CheckTargetDVHs(plan, ss));
            results.Add(CheckDynamicPlanParameters(extplan));


            results = results
                .OrderBy(r => r.Passed == false ? 0 : r.Passed == null ? 1 : 2)
                .ToList();

            ShowResultsWindow(patient, plan, results, hostWindow);
        }

        // ═══════════════════════════════════════════════
        // RAPPORTKORT
        // ═══════════════════════════════════════════════

        // Planinformation: skapad, ändrad, approval, dosalgoritm, grid
        private CheckResult ReportPlanHistory(PlanSetup plan)
        {
            var r = Info("Planinformation");
            try
            {
                r.Details.Add("Skapad: " +
                    (plan.CreationDateTime.HasValue
                        ? plan.CreationDateTime.Value.ToString("yyyy-MM-dd HH:mm") + " av " +
                          plan.CreationUserName.Replace("ltkronoberg\\", "")
                        : "(okänd)"));

                r.Details.Add("Senast ändrad: " +
                    plan.HistoryDateTime.ToString("yyyy-MM-dd HH:mm") + " av " +
                    plan.HistoryUserDisplayName.Replace("ltkronoberg\\", ""));

                if (plan.ApprovalHistory != null && plan.ApprovalHistory.Any())
                {
                    r.Summary = "Status: " + plan.ApprovalStatus;
                    r.Details.Add("");
                    foreach (var h in plan.ApprovalHistory.OrderBy(h => h.ApprovalDateTime))
                        r.Details.Add(h.ApprovalDateTime.ToString("yyyy-MM-dd HH:mm") + ": " +
                            h.ApprovalStatus + " av " +
                            (string.IsNullOrEmpty(h.UserDisplayName) ? "(okänd)" : h.UserDisplayName));
                }
                else
                {
                    r.Summary = "Ingen approval-historik";
                }

                AddSqlDoseDetail(plan, r);

                string algo = plan.GetCalculationModel(CalculationType.PhotonVolumeDose);
                r.Details.Add("");
                r.Details.Add("Dosalgoritm: " + (string.IsNullOrEmpty(algo) ? "(okänd)" : algo));

                if (plan.Dose != null)
                    r.Details.Add(string.Format("Dosgrid: {0:F1} × {1:F1} × {2:F1} mm",
                        plan.Dose.XRes, plan.Dose.YRes, plan.Dose.ZRes));
                else
                    r.Details.Add("Dos ej beräknad");
            }
            catch (Exception ex) { r.Summary = "Fel vid hämtning"; r.Details.Add(ex.Message); }
            return r;
        }

        // Nästa start-aktivitet + appointment/task notes
        private CheckResult CheckStartAndNotes(int patientSer, PlanSetup plan)
        {
            var r = new CheckResult { Title = "Nästa start & anteckningar" };
            try
            {
                var planMachines = plan.Beams
                    .Where(b => b.TreatmentUnit != null)
                    .Select(b => b.TreatmentUnit.Id)
                    .Distinct().ToList();

                string planMachine = planMachines.Count == 1 ? planMachines[0] : null;

                using (var conn = new SqlConnection(_sqlConnString))
                {
                    conn.Open();

                    // Nästa start
                    string startSql = @"
                        SELECT TOP 1
                            sa.ScheduledStartTime, act.ActivityCode, sa.ActivityNote, m.MachineId
                        FROM dbo.ScheduledActivity sa
                        INNER JOIN dbo.ActivityInstance ai ON sa.ActivityInstanceSer = ai.ActivityInstanceSer
                        INNER JOIN dbo.Activity act        ON ai.ActivitySer = act.ActivitySer
                        LEFT  JOIN dbo.ResourceActivity ra ON sa.ScheduledActivitySer = ra.ScheduledActivitySer
                        LEFT  JOIN dbo.Machine m           ON ra.ResourceSer = m.ResourceSer
                        WHERE sa.PatientSer = @ps
                          AND act.ActivityCode IN ('2an Start','3an Start','4an Start')
                          AND sa.ScheduledStartTime >= GETDATE()
                        ORDER BY sa.ScheduledStartTime;";

                    DateTime? startTime = null;
                    string startNote = "";

                    using (var cmd = new SqlCommand(startSql, conn))
                    {
                        cmd.Parameters.AddWithValue("@ps", patientSer);
                        using (var dr = cmd.ExecuteReader())
                        {
                            if (dr.Read())
                            {
                                startTime = Convert.ToDateTime(dr["ScheduledStartTime"]);
                                string code = dr["ActivityCode"].ToString();
                                string machine = dr["MachineId"] == DBNull.Value ? "(ej bokad)" : dr["MachineId"].ToString();

                                if (dr["ActivityNote"] != DBNull.Value)
                                    startNote = dr["ActivityNote"].ToString();

                                bool sameMachine = planMachine != null &&
                                    string.Equals(machine, planMachine, StringComparison.OrdinalIgnoreCase);

                                if (machine == "(ej bokad)")
                                {
                                    r.Passed = null;
                                    r.Summary = code + ", " + startTime.Value.ToString("yyyy-MM-dd HH:mm") + " – ingen accelerator bokad än";
                                }
                                else
                                {
                                    r.Passed = sameMachine;
                                    r.Summary = code + ", " + startTime.Value.ToString("yyyy-MM-dd HH:mm") + " (" + machine + ")";
                                    if (!sameMachine && planMachine != null)
                                    {
                                        r.Details.Add("Plan:  " + planMachine);
                                        r.Details.Add("Start: " + machine);
                                        r.Details.Add("");
                                    }
                                }
                            }
                            else
                            {
                                r.Passed = null;
                                r.Summary = "Ingen kommande Start-aktivitet hittades";
                                return r;
                            }
                        }
                    }

                    // Start-notering
                    if (!string.IsNullOrWhiteSpace(startNote))
                    {
                        r.Details.Add("── Not på Start ──────────────────────────────");
                        r.Details.Add(startNote);
                        r.Details.Add("");
                    }

                    // Notes från 3 veckor före start
                    DateTime threeWeeksBefore = startTime.Value.AddDays(-21);
                    string notesSql = @"
                        SELECT sa.ScheduledStartTime AS T, act.ActivityCode AS Code, sa.ActivityNote AS Note
                        FROM ScheduledActivity sa
                        INNER JOIN ActivityInstance ai ON sa.ActivityInstanceSer = ai.ActivityInstanceSer
                        INNER JOIN Activity act        ON ai.ActivitySer = act.ActivitySer
                        WHERE sa.PatientSer = @ps
                          AND sa.ScheduledStartTime < @start AND sa.ScheduledStartTime >= @from
                          AND sa.ActivityNote IS NOT NULL AND sa.ActivityNote <> ''
                        UNION ALL
                        SELECT nsa.DueDateTime, a.ActivityCode, nsa.ActivityNote
                        FROM NonScheduledActivity nsa
                        INNER JOIN ActivityInstance ai ON nsa.ActivityInstanceSer = ai.ActivityInstanceSer
                        INNER JOIN Activity a          ON ai.ActivitySer = a.ActivitySer
                        WHERE nsa.PatientSer = @ps
                          AND nsa.DueDateTime < @start AND nsa.DueDateTime >= @from
                          AND nsa.ActivityNote IS NOT NULL AND nsa.ActivityNote <> ''
                        ORDER BY T ASC;";

                    using (var cmd = new SqlCommand(notesSql, conn))
                    {
                        cmd.Parameters.AddWithValue("@ps", patientSer);
                        cmd.Parameters.AddWithValue("@start", startTime.Value);
                        cmd.Parameters.AddWithValue("@from", threeWeeksBefore);
                        using (var dr = cmd.ExecuteReader())
                        {
                            if (dr.HasRows)
                            {
                                r.Details.Add("── Anteckningar (3 v före start) ────────────");
                                while (dr.Read())
                                {
                                    r.Details.Add(
                                        Convert.ToDateTime(dr["T"]).ToString("yyyy-MM-dd HH:mm") +
                                        " | " + dr["Code"]);
                                    r.Details.Add("  " + dr["Note"]);
                                    r.Details.Add("");
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel vid hämtning av start/anteckningar";
                r.Details.Add(ex.Message);
            }
            return r;
        }

        // Course intent + Treatment site + RT Prescription-namn + Toleranstabell
        private CheckResult CheckCourseAndPrescription(PlanSetup plan)
        {
            var r = new CheckResult { Title = "Course, ordination & toleranstabell" };
            bool ok = true;

            try
            {
                // Course intent
                string intent = plan.Course != null ? plan.Course.Intent : null;
                if (string.IsNullOrWhiteSpace(intent))
                {
                    ok = false;
                    r.Details.Add("✗ Course intent saknas");
                }
                else
                {
                    r.Details.Add("✓ Course intent: " + intent);
                }

                // Treatment site (plan via SQL, ordination via ESAPI)
                string planSite = null;
                string prescSite = (plan.RTPrescription != null && plan.RTPrescription.Site != null)
                    ? plan.RTPrescription.Site : "(ingen ordination)";

                using (var conn = new SqlConnection(_sqlConnString))
                {
                    conn.Open();
                    using (var cmd = new SqlCommand("SELECT TreatmentSite FROM RTPlan WHERE PlanUID = @uid", conn))
                    {
                        cmd.Parameters.AddWithValue("@uid", plan.UID);
                        var res = cmd.ExecuteScalar();
                        if (res != null && res != DBNull.Value) planSite = res.ToString();
                    }
                }

                if (string.IsNullOrEmpty(planSite))
                {
                    ok = false;
                    r.Details.Add("✗ Treatment site saknas i plan");
                }
                else if (planSite != prescSite && prescSite != "(ingen ordination)")
                {
                    ok = false;
                    r.Details.Add("✗ Treatment site: plan=" + planSite + ", ordination=" + prescSite);
                }
                else
                {
                    r.Details.Add("✓ Treatment site: " + planSite);
                }

                // RT Prescription vs target
                string rxName = (plan.RTPrescription != null && plan.RTPrescription.Id != null)
                    ? plan.RTPrescription.Id : "(ingen ordination)";
                string targetId = plan.TargetVolumeID;
                var target = (plan.StructureSet != null)
                    ? plan.StructureSet.Structures.FirstOrDefault(s => s.Id == targetId) : null;

                if (target != null)
                {
                    bool nameMatch = string.Equals(target.Id, rxName, StringComparison.OrdinalIgnoreCase);
                    if (!nameMatch && rxName != "(ingen ordination)")
                    {
                        ok = false;
                        r.Details.Add("✗ RT Prescription: \"" + rxName + "\" ≠ target \"" + target.Id + "\"");
                    }
                    else
                    {
                        r.Details.Add("✓ RT Prescription: " + rxName);
                    }
                }

                // Toleranstabell
                r.Details.Add("");
                r.Details.Add("── Toleranstabeller ──────────────────────");
                bool allTol = true;
                foreach (var b in plan.Beams)
                {
                    if (string.IsNullOrWhiteSpace(b.ToleranceTableLabel))
                    {
                        ok = false; allTol = false;
                        r.Details.Add("✗ " + b.Id + " – saknar toleranstabell");
                    }
                    else
                    {
                        r.Details.Add("✓ " + b.Id + " (" + b.ToleranceTableLabel + ")");
                    }
                }
                if (allTol) r.Details.Add("✓ Alla fält har toleranstabell");

                r.Passed = ok;
                r.Summary = ok ? "Course, ordination och toleranstabeller OK" : "Avvikelse – se detaljer";
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel vid kontroll";
                r.Details.Add(ex.Message);
            }
            return r;
        }

        // Gemensamt isocenter + Fältstorlek + Extended + Targetlateralitet
        private CheckResult CheckPlanGeometry(PlanSetup plan, StructureSet ss)
        {
            var r = new CheckResult { Title = "Plangeometri – isocenter, fältstorlek, lateralitet" };
            bool ok = true;

            try
            {
                var beams = plan.Beams.ToList();
                var txBeams = beams.Where(b => !b.IsSetupField).ToList();

                if (!txBeams.Any())
                {
                    r.Passed = null;
                    r.Summary = "Inga behandlingsfält";
                    return r;
                }

                // ── Isocenter ──
                var refIso = txBeams.First().IsocenterPosition;
                var badIso = beams.Where(b =>
                {
                    var d = b.IsocenterPosition;
                    return Math.Abs(d.x - refIso.x) > 0.1 ||
                           Math.Abs(d.y - refIso.y) > 0.1 ||
                           Math.Abs(d.z - refIso.z) > 0.1;
                }).ToList();

                if (badIso.Any())
                {
                    ok = false;
                    r.Details.Add("✗ Flera isocenter:");
                    foreach (var b in badIso)
                        r.Details.Add(string.Format("  {0}: {1:F1}, {2:F1}, {3:F1}",
                            b.Id, b.IsocenterPosition.x, b.IsocenterPosition.y, b.IsocenterPosition.z));
                }
                else
                {
                    r.Details.Add(string.Format("✓ Isocenter: {0:F1}, {1:F1}, {2:F1} mm",
                        refIso.x, refIso.y, refIso.z));
                }

                // ── Patientorientering ──
                bool isFFS = false;
                if (ss != null && ss.Image != null)
                {
                    PatientOrientation ori = ss.Image.ImagingOrientation;
                    isFFS = (ori == PatientOrientation.FeetFirstSupine ||
                             ori == PatientOrientation.FeetFirstProne ||
                             ori == PatientOrientation.FeetFirstDecubitusLeft ||
                             ori == PatientOrientation.FeetFirstDecubitusRight);
                    r.Details.Add("  Patientorientering: " + ori.ToString());
                }

                // ── Fältstorlek ──
                r.Details.Add("");
                r.Details.Add("── Fältstorlekar ──────────────────────────");
                foreach (var b in txBeams)
                {
                    double maxX = 0, maxY = 0;
                    foreach (var cp in b.ControlPoints)
                    {
                        double x = Math.Abs(cp.JawPositions.X2 - cp.JawPositions.X1) / 10.0;
                        double y = Math.Abs(cp.JawPositions.Y2 - cp.JawPositions.Y1) / 10.0;
                        if (x > maxX) maxX = x;
                        if (y > maxY) maxY = y;
                    }
                    bool isVmat = b.MLCPlanType == MLCPlanType.ArcDynamic;
                    bool tooSmall = maxX < 2.5 || maxY < 2.5;
                    bool tooLargeX = isVmat && maxX > 14.5;
                    if (tooSmall || tooLargeX) ok = false;
                    string note = tooSmall ? "✗ för litet" : "✓";

                    r.Details.Add(string.Format("  {0}: X {1:F1} cm × Y {2:F1} cm  {3}",
                        b.Id, maxX, maxY, note));
                }

                // ── Extended ──
                // HFS: höger = negativ X → extended vid isoX < -threshold
                // FFS: höger = positiv X → extended vid isoX > +threshold
                double isoX = Math.Round(refIso.x / 10.0, 0);
                bool isoIsRight = isFFS ? (isoX > LATERAL_THRESHOLD_CM) : (isoX < -LATERAL_THRESHOLD_CM);

                if (isoIsRight)
                {
                    r.Details.Add("");
                    r.Details.Add("── Extended (isocenter åt höger) ─────────");
                    foreach (var b in txBeams)
                    {
                        double g = b.ControlPoints.First().GantryAngle;
                        if (g >= 180.0 && g <= 180.0 && b.MLCPlanType != MLCPlanType.VMAT)
                        {
                            if (!b.IsGantryExtended) { ok = false; r.Details.Add("✗ " + b.Id + ": G" + g.ToString("F0") + " saknar Extended"); }
                            else r.Details.Add("✓ " + b.Id + ": G" + g.ToString("F0") + " Extended OK");
                        }
                    }
                }

                // ── Targetlateralitet ──
                // _R/_L i strukturnamnet följer alltid patientens anatomi.
                // HFS: patientens höger = negativ X
                // FFS: patientens höger = positiv X
                // _R/_L följer patientens anatomi: negativ X = höger, positiv X = vänster
                // Detta gäller för både HFS och FFS i DICOM-koordinatsystemet
                string side = isoX < -LATERAL_THRESHOLD_CM ? "höger" :
                              isoX > LATERAL_THRESHOLD_CM ? "vänster" : null;

                if (side != null)
                {
                    r.Details.Add("");
                    r.Details.Add("── Target-lateralitet ────────────────────");
                    string targetId = plan.TargetVolumeID;
                    var target = (ss != null)
                        ? ss.Structures.FirstOrDefault(s => s.Id == targetId) : null;
                    if (target != null)
                    {
                        string suffix = side == "höger" ? "_R" : "_L";
                        bool hasSuffix = target.Id.ToUpper().Contains(suffix);
                        if (!hasSuffix) { ok = false; r.Details.Add("✗ " + target.Id + " saknar " + suffix); }
                        else r.Details.Add("✓ " + target.Id + " har " + suffix);
                    }
                }

                r.Passed = ok;
                r.Summary = ok
                    ? string.Format("OK – isocenter {0:F1}, {1:F1}, {2:F1} mm", refIso.x, refIso.y, refIso.z)
                    : "Avvikelse i plangeometri – se detaljer";
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel vid kontroll";
                r.Details.Add(ex.Message);
            }
            return r;
        }

        // Fältnamn + fältnumrering
        private CheckResult CheckFieldNamesAndNumbering(PlanSetup plan)
        {
            var r = new CheckResult { Title = "Fältnamn & fältnumrering" };
            bool ok = true;
            try
            {
                // ── Fältnamn ──
                r.Details.Add("── Fältnamnskoll ──────────────────────────");
                bool nameOk = true;
                foreach (var b in plan.Beams.Where(b => !b.IsSetupField))
                {
                    var issues = new List<string>();

                    if (b.MLCPlanType == MLCPlanType.ArcDynamic && !b.Id.ToUpper().Contains("RA"))
                        issues.Add("saknar 'RA'");

                    int gantry = (int)Math.Round(b.ControlPoints.First().GantryAngle);
                    bool found = false;
                    foreach (var w in b.Id.Split(new char[] { ' ', '_', '-' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        int n;
                        if (int.TryParse(w, out n) && Math.Abs(n - gantry) <= 1) { found = true; break; }
                    }
                    if (!found) issues.Add("saknar gantryvinkel " + gantry);

                    if (issues.Any())
                    {
                        ok = false; nameOk = false;
                        r.Details.Add("✗ " + b.Id + ": " + string.Join(", ", issues));
                    }
                }
                if (nameOk) r.Details.Add("✓ Fältnamn ser bra ut");

                // ── Fältnumrering ──
                r.Details.Add("");
                r.Details.Add("── Fältnumrering ──────────────────────────");
                string courseId = (plan.Course != null && plan.Course.Id != null) ? plan.Course.Id : "";
                int idx;
                if (!courseId.StartsWith("C") || !int.TryParse(courseId.Substring(1), out idx) || idx <= 1)
                {
                    r.Details.Add("  Ingen tidigare course att jämföra med");
                }
                else
                {
                    string prevId = "C" + (idx - 1);
                    var prev = plan.Course.Patient.Courses.FirstOrDefault(c => c.Id == prevId);
                    if (prev == null)
                    {
                        r.Details.Add("  Föregående course (" + prevId + ") hittades inte");
                    }
                    else
                    {
                        var maxPrevList = new List<int>();
                        foreach (var p in prev.PlanSetups)
                            foreach (var b2 in p.Beams.Where(b2 => !b2.IsSetupField))
                            {
                                int n2;
                                maxPrevList.Add(TryGetLeadingNumber(b2.Id, out n2) ? n2 : -1);
                            }
                        int maxPrev = maxPrevList.DefaultIfEmpty(-1).Max();

                        if (maxPrev < 0)
                        {
                            r.Details.Add("  Inga numrerade fält i föregående course");
                        }
                        else
                        {
                            int expected = maxPrev + 1;
                            bool numOk = true;
                            foreach (var b in plan.Beams.Where(b => !b.IsSetupField))
                            {
                                int n;
                                if (TryGetLeadingNumber(b.Id, out n))
                                {
                                    if (n < expected)
                                    {
                                        ok = false; numOk = false;
                                        r.Details.Add(string.Format("✗ {0}: nr {1}, förväntat >= {2}", b.Id, n, expected));
                                    }
                                }
                                else
                                {
                                    ok = false; numOk = false;
                                    r.Details.Add("✗ " + b.Id + ": saknar inledande fältnummer");
                                }
                            }
                            if (numOk) r.Details.Add("✓ Fältnumrering fortsätter korrekt från " + expected);
                        }
                    }
                }
            }
            catch (Exception ex) { r.Passed = null; r.Summary = "Fel"; r.Details.Add(ex.Message); return r; }

            r.Passed = ok;
            r.Summary = ok ? "Fältnamn och numrering ser bra ut" : "Avvikelse i fältnamn eller numrering";
            return r;
        }

        // Couch/support structures
        private CheckResult CheckCouchStructures(StructureSet ss)
        {
            var r = new CheckResult { Title = "Couch / support structures" };
            try
            {
                if (ss == null) { r.Passed = null; r.Summary = "Inget strukturset"; return r; }

                var body = ss.Structures.FirstOrDefault(s => !s.IsEmpty &&
                 string.Equals(s.DicomType, "EXTERNAL", StringComparison.OrdinalIgnoreCase));
                var support = ss.Structures
                    .Where(s => string.Equals(s.DicomType, "SUPPORT", StringComparison.OrdinalIgnoreCase))
                    .ToList();

                r.Passed = support.Any();
                r.Summary = support.Any()
                    ? string.Format("{0} couch/support structure(s) hittade", support.Count)
                    : "Inga couch/support structures hittade";

                foreach (var s in support)
                {
                    double hu;
                    bool hasHU = s.GetAssignedHU(out hu);
                    if (hasHU)
                        r.Details.Add("✓ " + s.Id + " (HU: " + hu + ")");
                    else
                        r.Details.Add("✗ " + s.Id + " – assignad HU saknas");
                }

                if (body != null) { r.Details.Add(""); r.Details.Add("Ytterkontur: " + body); }
            }
            catch (Exception ex) { r.Passed = null; r.Summary = "Fel"; r.Details.Add(ex.Message); }
            return r;
        }

        // Kollisionsrisk – kontrollerar att ingen del av BODY/support är mer än 37 cm från iso i XY-planet
        private CheckResult CheckCollisionRisk(PlanSetup plan, StructureSet ss)
        {
            var r = new CheckResult { Title = "Kollisionsrisk (XY-radie från iso)" };
            const double LIMIT_MM = 370.0;

            try
            {
                if (ss == null) { r.Passed = null; r.Summary = "Inget strukturset"; return r; }

                var firstTx = plan.Beams.FirstOrDefault(b => !b.IsSetupField);
                if (firstTx == null) { r.Passed = null; r.Summary = "Inga behandlingsfält"; return r; }

                double isoX = firstTx.IsocenterPosition.x;
                double isoY = firstTx.IsocenterPosition.y;

                bool isFFS = false;
                if (ss.Image != null)
                {
                    PatientOrientation ori = ss.Image.ImagingOrientation;
                    isFFS = (ori == PatientOrientation.FeetFirstSupine ||
                             ori == PatientOrientation.FeetFirstProne ||
                             ori == PatientOrientation.FeetFirstDecubitusLeft ||
                             ori == PatientOrientation.FeetFirstDecubitusRight);
                }

                var toCheck = ss.Structures.Where(s =>
                    !s.IsEmpty &&
                    (string.Equals(s.DicomType, "EXTERNAL", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(s.DicomType, "SUPPORT", StringComparison.OrdinalIgnoreCase)))
                    .ToList();

                if (!toCheck.Any())
                {
                    r.Passed = null;
                    r.Summary = "Inga BODY- eller supportstrukturer hittades";
                    return r;
                }

                bool anyFail = false;

                foreach (var s in toCheck)
                {
                    double maxRadius = 0.0;
                    double maxPtX = isoX;
                    double maxPtY = isoY;
                    var mesh = s.MeshGeometry;
                    if (mesh == null) continue;

                    foreach (var pt in mesh.Positions)
                    {
                        double dx = pt.X - isoX;
                        double dy = pt.Y - isoY;
                        double radius = Math.Sqrt(dx * dx + dy * dy);
                        if (radius > maxRadius)
                        {
                            maxRadius = radius;
                            maxPtX = pt.X;
                            maxPtY = pt.Y;
                        }
                    }

                    double maxCm = maxRadius / 10.0;
                    bool fail = maxRadius > LIMIT_MM;
                    if (fail) anyFail = true;

                    string riktning = CollisionDirection(maxPtX - isoX, maxPtY - isoY, isFFS);

                    r.Details.Add(string.Format("{0} {1}: {2:F1} cm  {3}{4}",
                        fail ? "✗" : "✓",
                        s.Id,
                        maxCm,
                        riktning,
                        fail ? "  (> 37 cm!)" : ""));
                }

                r.Passed = !anyFail;
                r.Summary = anyFail
                    ? "En eller flera strukturer når > 37 cm från iso – risk för kollisionsrisk! Kontrollera gantryvinklar!"
                    : "Alla strukturer inom 37 cm från iso i XY-planet";
            }
            catch (Exception ex) { r.Passed = null; r.Summary = "Fel"; r.Details.Add(ex.Message); }
            return r;
        }

        private string CollisionDirection(double dx, double dy, bool isFFS)
        {
            if (Math.Sqrt(dx * dx + dy * dy) < 1.0) return "vid iso";

            // DICOM HFS: positiv X = patientens vänster = G90
            //            negativ X = patientens höger   = G270
            //            negativ Y = anteriort           = G0
            //            positiv Y = posteriort          = G180
            // FFS speglar X: positiv X = höger = G270, negativ X = vänster = G90

            // Konvertera till IEC gantryvinkel-ekvivalent
            // Gantry 0 = stråle uppifrån = anteriort på patienten = negativ DICOM Y
            // Gantry ökar medsols sett från patienten: 0→90→180→270

            double patX = isFFS ? -dx : dx;  // positiv = patientens vänster
            double patY = dy;                 // positiv = posteriort

            // atan2(x, -y): x=vänster är positiv = medsols mot G90
            double rad = Math.Atan2(patX, -patY);
            double gantry = rad * 180.0 / Math.PI;
            if (gantry < 0) gantry += 360.0;

            int gantryRounded = (int)Math.Round(gantry / 5.0) * 5;
            if (gantryRounded == 360) gantryRounded = 0;

            return string.Format("Vid gantry ca {0} grader", gantryRounded);
        }

        // Bolus
        private CheckResult CheckBolusConsistency(PlanSetup plan)
        {
            var r = new CheckResult { Title = "Bolus (på alla eller inga fält)" };
            try
            {
                var tx = plan.Beams.Where(b => !b.IsSetupField).ToList();
                var setup = plan.Beams.Where(b => b.IsSetupField).ToList();

                if (!tx.Any()) { r.Passed = null; r.Summary = "Inga behandlingsfält"; return r; }

                bool anyBolus = false, allBolus = true, bolusNeedsSetup = false;

                foreach (var b in tx)
                {
                    bool hasBolus = b.Boluses != null && b.Boluses.Any();
                    if (!hasBolus && !string.IsNullOrEmpty(b.SetupNote) &&
                        b.SetupNote.IndexOf("bolus", StringComparison.OrdinalIgnoreCase) >= 0)
                        hasBolus = true;

                    if (hasBolus && b.Boluses != null &&
                        b.Boluses.Any(bo => bo.Id.StartsWith("Bolus", StringComparison.OrdinalIgnoreCase) ||
                                            bo.Id.StartsWith("0") || bo.Id.StartsWith("1")))
                        bolusNeedsSetup = true;

                    anyBolus |= hasBolus;
                    allBolus &= hasBolus;
                    r.Details.Add((hasBolus ? "✓ " : "  ") + b.Id + ": bolus=" + (hasBolus ? "Ja" : "Nej"));
                }

                bool setupExists = setup.Any(b => b.Id.IndexOf("Bolus", StringComparison.OrdinalIgnoreCase) >= 0);

                if (!anyBolus)
                { r.Passed = true; r.Summary = "Inga fält har bolus – OK"; }
                else if (allBolus && bolusNeedsSetup && !setupExists)
                { r.Passed = false; r.Summary = "Alla fält har bolus men bolusfält saknas"; }
                else if (allBolus)
                {
                    r.Passed = true; r.Summary = bolusNeedsSetup
                     ? "Alla fält har bolus och bolusfält finns – OK"
                     : "Alla fält har bolus (CT-bolus, bolusfält behövs ej) – OK";
                }
                else
                { r.Passed = false; r.Summary = "Vissa fält har bolus och andra inte"; }
            }
            catch (Exception ex) { r.Passed = null; r.Summary = "Fel"; r.Details.Add(ex.Message); }
            return r;
        }

        // Setupbilder
        private CheckResult CheckSetupImages(PlanSetup plan)
        {
            var r = new CheckResult { Title = "Setupbilder" };
            try
            {
                var setupBeams = plan.Beams.Where(b => b.IsSetupField).ToList();
                if (!setupBeams.Any()) { r.Passed = null; r.Summary = "Inga setupfält"; return r; }

                var firstTx = plan.Beams.FirstOrDefault(b => !b.IsSetupField);
                if (firstTx == null) { r.Passed = null; r.Summary = "Inga behandlingsfält"; return r; }

                double isoXcm = firstTx.IsocenterPosition.x / 10.0;
                bool isVMAT = plan.Beams.Where(b => !b.IsSetupField)
                                    .Any(b => b.MLCPlanType == MLCPlanType.ArcDynamic);

                // FFS speglar X-axeln — höger patient = positiv X (tvärtom mot HFS)
                bool isFFS = false;
                StructureSet ssi = plan.StructureSet;
                if (ssi != null && ssi.Image != null)
                {
                    PatientOrientation ori = ssi.Image.ImagingOrientation;
                    isFFS = (ori == PatientOrientation.FeetFirstSupine ||
                             ori == PatientOrientation.FeetFirstProne ||
                             ori == PatientOrientation.FeetFirstDecubitusLeft ||
                             ori == PatientOrientation.FeetFirstDecubitusRight);
                }
                bool isoIsRight = isFFS ? (isoXcm > LATERAL_THRESHOLD_CM) : (isoXcm < -LATERAL_THRESHOLD_CM);

                List<int> required;
                string desc;

                if (isVMAT)
                {
                    var arcAngles = plan.Beams.Where(b => !b.IsSetupField)
                        .SelectMany(b => b.ControlPoints.Select(cp => cp.GantryAngle)).ToList();
                    bool noMid = arcAngles.All(a => a <= 30 || a >= 180);
                    if (noMid || isoIsRight)
                    { required = new List<int> { 180, 270 }; desc = "Höger/högersidig VMAT → 180° & 270°"; }
                    else
                    { required = new List<int> { 0, 90 }; desc = "Centralt/vänster → 0° & 90°"; }
                }
                else
                {
                    if (isoIsRight)
                    { required = new List<int> { 180, 270 }; desc = "Isocenter åt höger → 180° & 270°"; }
                    else
                    { required = new List<int> { 0, 90 }; desc = "Centralt/vänster → 0° & 90°"; }
                }

                var actual = setupBeams.Select(b => (int)Math.Round(b.ControlPoints.First().GantryAngle)).ToList();
                bool ok = required.All(req => actual.Any(a => Math.Abs(a - req) <= 1));

                r.Passed = ok;
                r.Summary = desc + (ok ? " – OK" : " – dubbelkolla");
                foreach (var b in setupBeams)
                {
                    int angle = (int)Math.Round(b.ControlPoints.First().GantryAngle);
                    bool isRequired = required.Any(req => Math.Abs(angle - req) <= 1);
                    string pfx = isRequired ? "✓ " : "  ";
                    r.Details.Add(pfx + b.Id + ": gantry " + b.ControlPoints.First().GantryAngle.ToString("F1") + "°");
                }
            }
            catch (Exception ex) { r.Passed = null; r.Summary = "Fel"; r.Details.Add(ex.Message); }
            return r;
        }

        // Approve av targetstrukturer
        private CheckResult CheckTargetApproval(StructureSet ss)
        {
            var r = new CheckResult { Title = "Approve av targetstrukturer" };
            if (ss == null) { r.Passed = null; r.Summary = "Inget strukturset"; return r; }
            try
            {
                var targets = ss.Structures.Where(s => s.IsTarget).ToList();
                if (!targets.Any()) { r.Passed = false; r.Summary = "Inga targetstrukturer"; return r; }

                bool allOk = true;
                foreach (var s in targets)
                {
                    string highRes = s.IsHighResolution ? " [HighRes]" : "";
                    if (s.IsApproved)
                    {
                        string approvalInfo = "";
                        if (s.ApprovalHistory != null && s.ApprovalHistory.Any())
                        {
                            var last = s.ApprovalHistory.OrderByDescending(a => a.ApprovalDateTime).First();
                            approvalInfo = " – " + last.ApprovalDateTime.ToString("yyyy-MM-dd HH:mm") +
                                           " av " + last.UserDisplayName;
                        }
                        r.Details.Add("✓ " + s.Id + approvalInfo + highRes);
                    }
                    else
                    {
                        allOk = false;
                        r.Details.Add("✗ " + s.Id + " – ej approved" + highRes);
                    }
                }
                r.Passed = allOk;
                r.Summary = allOk
                    ? "Alla " + targets.Count + " targetstrukturer är approved"
                    : "En eller flera targetstrukturer är inte approved";
            }
            catch (Exception ex) { r.Passed = null; r.Summary = "Fel"; r.Details.Add(ex.Message); }
            return r;
        }

        // DIBH-kontroll
        private CheckResult CheckDIBH(PlanSetup plan, StructureSet ss)
        {
            var r = new CheckResult { Title = "DIBH-kontroll" };
            try
            {
                if (ss == null) { r.Passed = null; r.Summary = "Inget strukturset"; return r; }

                bool ssIsDIBH = ss.Id.IndexOf("DIBH", StringComparison.OrdinalIgnoreCase) >= 0;

                if (!ssIsDIBH)
                {
                    r.Passed = null;
                    r.Summary = "Struktursetet innehåller inte 'DIBH' – ej DIBH-plan";
                    return r;
                }

                // Struktursetet är DIBH – nu kontrollerar vi resten
                bool ok = true;

                // Plan-ID ska sluta med DIBH, DIB eller DI
                string pid = plan.Id ?? "";
                bool planIdOk = pid.EndsWith("DIBH", StringComparison.OrdinalIgnoreCase) ||
                                pid.EndsWith("DIB", StringComparison.OrdinalIgnoreCase) ||
                                pid.EndsWith("DI", StringComparison.OrdinalIgnoreCase);

                if (!planIdOk) { ok = false; r.Details.Add("✗ Plan-ID \"" + pid + "\" slutar inte med DIBH/DIB/DI"); }
                else r.Details.Add("✓ Plan-ID slutar korrekt: " + pid);

                // Hitta ett annat strukturset i samma FOR som slutar med FRI_ANDN
                string forUID = (ss.Image != null && ss.Image.FOR != null) ? ss.Image.FOR : "";
                bool friFound = false;

                if (!string.IsNullOrEmpty(forUID))
                {
                    // Sök bland patientens alla strukturset via plan.Course.Patient
                    foreach (var otherSs in plan.Course.Patient.StructureSets)
                    {
                        if (otherSs.Id == ss.Id) continue;
                        string otherFor = (otherSs.Image != null && otherSs.Image.FOR != null) ? otherSs.Image.FOR : "";
                        if (otherFor != forUID) continue;
                        if (otherSs.Id.EndsWith("FRI-ANDN", StringComparison.OrdinalIgnoreCase))
                        {
                            friFound = true;
                            r.Details.Add("✓ FRI-ANDN-strukturset hittat: " + otherSs.Id);
                            break;
                        }
                    }
                }

                if (!friFound)
                {
                    ok = false;
                    r.Details.Add("✗ Inget strukturset slutar med 'FRI-ANDN' i samma FOR");
                }

                r.Passed = ok;
                r.Summary = ok
                    ? "DIBH-kontroll OK (" + ss.Id + ")"
                    : "DIBH-avvikelse – se detaljer";
            }
            catch (Exception ex) { r.Passed = null; r.Summary = "Fel"; r.Details.Add(ex.Message); }
            return r;
        }

        // Referenspunkter
        private IEnumerable<CheckResult> ReportReferencePoints(PlanSetup plan)
        {
            var list = new List<CheckResult>();
            var r = new CheckResult { Title = "Referenspunkter" };
            try
            {
                double rxFx = plan.DosePerFraction.Dose;
                int frac = plan.NumberOfFractions.Value;
                double totalDose = plan.TotalDose.Dose;

                bool hasRt = plan.RTPrescription != null && plan.RTPrescription.Id != null;
                string rtName = hasRt ? plan.RTPrescription.Id : "";
                double rtFx = hasRt ? plan.RTPrescription.Targets.First().DosePerFraction.Dose : 0;
                int rtFrac = hasRt ? plan.RTPrescription.NumberOfFractions.Value : 0;
                double rtTotal = rtFx * rtFrac;

                var data = LoadReferencePointDoseFromSql(plan.UID, rxFx, frac, totalDose, rtFx, rtFrac, rtTotal);

                if (!data.Any())
                {
                    r.Passed = null; r.Summary = "Inga referenspunkter i ARIA";
                    list.Add(r); return list;
                }

                r.Details.Add(string.Format("Plan:       {0:F2} Gy  ({1:F2} Gy/fx × {2} fx)", totalDose, rxFx, frac));
                if (hasRt)
                    r.Details.Add(string.Format("Ordination: {0:F2} Gy  ({1:F2} Gy/fx × {2} fx)  [{3}]", rtTotal, rtFx, rtFrac, rtName));
                r.Details.Add("");

                bool visaOrd = hasRt;
                var headers = visaOrd
                    ? new[] { "Referenspunkt", "Ref-dos", "Fx-dos", "Plan", "Ord.", "Status" }
                    : new[] { "Referenspunkt", "Ref-dos", "Fx-dos", "Plan", "Status" };

                var rows = data.Select(p =>
                {
                    var row = new List<string>
                    {
                        p.Name,
                        string.Format("{0:F2} Gy", p.RefPointDose),
                        string.Format("{0:F2} Gy", p.RefPointDose / frac),
                        string.Format("{0:F2} Gy", p.PrescriptionTotalDose),
                    };
                    if (visaOrd) row.Add(string.Format("{0:F2} Gy", p.RtTotalDose));
                    row.Add(p.Status);
                    return row.ToArray();
                }).ToList();

                AppendTable(r, headers, rows);

                int bad = data.Count(p => p.Status == "Kontrollera");
                r.Passed = bad == 0;
                r.Summary = bad == 0
                    ? "Alla " + data.Count + " referenspunkter verkar stämma"
                    : string.Format("{0} av {1} referenspunkter – kontrollera {2} st",
                        data.Count - bad, data.Count, bad);
            }
            catch (Exception ex) { r.Passed = null; r.Summary = "SQL-hämtning misslyckades"; r.Details.Add(ex.Message); }
            list.Add(r);
            return list;
        }

        // Targettäckning DVH
        private IEnumerable<CheckResult> CheckTargetDVHs(PlanSetup plan, StructureSet ss)
        {
            var list = new List<CheckResult>();
            var r = new CheckResult { Title = "Targettäckning DVH" };

            if (ss == null) { r.Passed = null; r.Summary = "Inget strukturset"; list.Add(r); return list; }

            var targets = ss.Structures.Where(s => s.IsTarget).ToList();
            if (!targets.Any()) { r.Passed = null; r.Summary = "Inga targetstrukturer"; list.Add(r); return list; }

            double prescribed = plan.TotalDose.Dose;
            bool allPass = true, anyChecked = false;
            var headers = new[] { "Struktur", "Ord(Gy)", "D95%", "D98%", "D99.9%", "D2%" };
            var rows = new List<string[]>();

            foreach (var t in targets)
            {
                bool isCtvt = t.Id.StartsWith("CTVT", StringComparison.OrdinalIgnoreCase);
                try
                {
                    var dvh = plan.GetDVHCumulativeData(t,
                        DoseValuePresentation.Absolute, VolumePresentation.Relative, 0.1);
                    if (dvh == null || dvh.CurveData == null || !dvh.CurveData.Any())
                    { rows.Add(new[] { "  " + t.Id, "-", "DVH ej tillgängligt", "", "", "" }); continue; }

                    double D95 = dvh.CurveData.Where(p => p.Volume >= 95.0).OrderBy(p => p.Volume).First().DoseValue.Dose;
                    double D98 = dvh.CurveData.Where(p => p.Volume >= 98.0).OrderBy(p => p.Volume).First().DoseValue.Dose;
                    double D999 = dvh.CurveData.Where(p => p.Volume >= 99.9).OrderBy(p => p.Volume).First().DoseValue.Dose;
                    double D2 = dvh.CurveData.Where(p => p.Volume <= 2.0).OrderByDescending(p => p.Volume).First().DoseValue.Dose;

                    double pD95 = D95 / prescribed * 100, pD98 = D98 / prescribed * 100,
                           pD99 = D999 / prescribed * 100, pD2 = D2 / prescribed * 100;

                    bool pass = pD98 >= 95.0;
                    string pfx = pass ? "✓ " : "✗ ";
                    if (!pass) allPass = false;
                    anyChecked = true;

                    rows.Add(new[]
                    {
                        pfx + t.Id,
                        string.Format("{0:F2}", prescribed),
                        string.Format("{0:F2} ({1:F1}%)", D95,  pD95),
                        string.Format("{0:F2} ({1:F1}%)", D98,  pD98),
                        isCtvt ? string.Format("{0:F2} ({1:F1}%)", D999, pD99) : "-",
                        string.Format("{0:F2} ({1:F1}%)", D2,   pD2)
                    });
                }
                catch (Exception ex)
                { rows.Add(new[] { "✗ " + t.Id, "-", "FEL: " + ex.Message, "", "", "" }); allPass = false; }
            }

            AppendTable(r, headers, rows);

            r.Passed = anyChecked ? allPass : (bool?)null;
            r.Summary = anyChecked
                ? (allPass ? "Alla targets klarar D98 >= 95%" : "En eller flera targets klarar INTE D98 >= 95%")
                : "Ingen DVH-data tillgänglig";

            list.Add(r);
            return list;
        }

        // Dynamisk plan: jaw, MU/Gy, kollimatorvinkel, optimeringsinställningar
        private CheckResult CheckDynamicPlanParameters(PlanSetup plan)
        {
            var r = new CheckResult { Title = "Koll VMAT" };
            try
            {
                bool isDynamic = plan.Beams.Any(b => b.MLCPlanType == MLCPlanType.VMAT);
                if (!isDynamic) { r.Passed = null; r.Summary = "Ej dynamisk plan"; return r; }

                bool ok = true;

                // ── Jaw ──
                bool jawFail = false;
                foreach (var b in plan.Beams.Where(b => !b.IsSetupField))
                {
                    foreach (var cp in b.ControlPoints)
                    {
                        double x = (cp.JawPositions.X2 - cp.JawPositions.X1) / 10.0;
                        if (x > 14.5)
                        {
                            jawFail = true; ok = false;
                            r.Details.Add("✗ " + b.Id + ": X = " + x.ToString("F1") + " cm (> 14,5 cm)"); break;
                        }
                    }
                }
                if (!jawFail) r.Details.Add("Jaw X-öppning OK (< 14,5 cm)");

                // ── MU/Gy ──
                if (plan.TotalDose != null && plan.DosePerFraction.Dose != 0)
                {
                    double totalMU = plan.Beams.Where(b => !b.IsSetupField).Sum(b => b.Meterset.Value);
                    r.Details.Add(string.Format("  MU/Gy: {0:F1}", totalMU / plan.DosePerFraction.Dose));
                }

                // ── Kollimatorvinkel VMAT ──
                r.Details.Add("");
                r.Details.Add("── Kollimatorvinklar (VMAT) ───────────────");
                bool collFail = false;
                foreach (var b in plan.Beams.Where(b => !b.IsSetupField && b.MLCPlanType == MLCPlanType.ArcDynamic))
                {
                    double coll = b.ControlPoints.First().CollimatorAngle;
                    bool isZero = Math.Abs(coll) < 0.5 || Math.Abs(coll - 360) < 0.5;
                    if (isZero) { collFail = true; ok = false; r.Details.Add("✗ " + b.Id + ": kollimatorvinkel " + coll.ToString("F1") + "° (är 0°)"); }
                    else r.Details.Add("✓ " + b.Id + ": " + coll.ToString("F1") + "°");
                }
                if (!collFail) r.Details.Add("✓ Alla VMAT-fält har kollimatorvinkel ≠ 0°");

                // ── Optimeringsinställningar ──
                try
                {
                    var model = plan.GetCalculationModel(CalculationType.PhotonIMRTOptimization);
                    var options = plan.GetCalculationOptions(model);
                    if (options != null)
                    {
                        r.Details.Add("");
                        r.Details.Add("── Optimeringsinställningar ───────────────");
                        foreach (var kv in options)
                        {
                            if (kv.Key.Contains("TargetProjectionMargin"))
                                r.Details.Add("  Target Projection Margin: " + kv.Value);
                            if (kv.Key.Contains("ApertureShapeController"))
                                r.Details.Add("  Aperture Shape Controller: " + kv.Value);
                        }
                    }
                }
                catch { r.Details.Add("  Optimeringsinställningar ej tillgängliga"); }

                r.Passed = ok;
                r.Summary = ok ? "Dynamiska parametrar OK" : "Avvikelse i dynamiska parametrar";
            }
            catch (Exception ex) { r.Passed = null; r.Summary = "Fel"; r.Details.Add(ex.Message); }
            return r;
        }

        // ═══════════════════════════════════════════════
        // HJÄLPFUNKTIONER
        // ═══════════════════════════════════════════════

        private CheckResult Info(string title)
        {
            return new CheckResult { Title = title, Passed = null };
        }

        // Bygger en paddad ASCII-tabell och lägger till i r.Details
        private void AppendTable(CheckResult r, string[] headers, List<string[]> rows)
        {
            int cols = headers.Length;
            var w = new int[cols];
            for (int c = 0; c < cols; c++) w[c] = headers[c].Length;
            foreach (var row in rows)
                for (int c = 0; c < cols; c++)
                    if (c < row.Length && row[c].Length > w[c]) w[c] = row[c].Length;

            Func<string[], string> fmt = row =>
            {
                var sb = new StringBuilder();
                for (int c = 0; c < cols; c++)
                {
                    string cell = (c < row.Length ? row[c] : "");
                    sb.Append(c == 0 ? cell.PadRight(w[c]) : "    " + cell.PadRight(w[c]));
                }
                return sb.ToString();
            };

            r.Details.Add(fmt(headers));
            r.Details.Add(new string('-', w.Sum() + (cols - 1) * 4));
            foreach (var row in rows) r.Details.Add(fmt(row));
        }

        // SQL: senaste dosberäkning
        private void AddSqlDoseDetail(PlanSetup plan, CheckResult r)
        {
            try
            {
                using (var conn = new SqlConnection(_sqlConnString))
                {
                    conn.Open();
                    string sql = @"
                        SELECT TOP 1 dm.HstryDateTime, dm.HstryUserName
                        FROM DoseMatrix dm
                        INNER JOIN RTPlan rp ON rp.PlanSetupSer = dm.PlanSetupSer
                        WHERE rp.PlanUID = @uid
                        ORDER BY dm.CreationDate DESC";
                    using (var cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@uid", plan.UID);
                        using (var dr = cmd.ExecuteReader())
                        {
                            if (dr.Read())
                                r.Details.Add("Dos beräknad: " +
                                    (dr["HstryDateTime"] != DBNull.Value
                                        ? Convert.ToDateTime(dr["HstryDateTime"]).ToString("yyyy-MM-dd HH:mm")
                                        : "(okänd tid)") + " av " +
                                    (dr["HstryUserName"] != DBNull.Value
                                        ? dr["HstryUserName"].ToString().Replace("ltkronoberg\\", "")
                                        : "(okänd)"));
                        }
                    }
                }
            }
            catch { r.Details.Add("Dosberäkningshistorik ej tillgänglig"); }
        }

        private bool TryGetLeadingNumber(string id, out int number)
        {
            number = -1;
            var m = Regex.Match(id ?? "", @"\d+");
            return m.Success && int.TryParse(m.Value, out number);
        }

        //Hjälper till att hitta plats för krockrisk
        private string GetDirection(double dx, double dy, bool isFFS)
        {
            // Konvertera DICOM X till patientens lateralitet
            // HFS: negativ X = patientens höger, positiv X = vänster
            // FFS: positiv X = patientens höger, negativ X = vänster
            // Y: negativ = anterior, positiv = posterior (samma för båda)

            string lat;
            if (Math.Abs(dx) < 20) // < 2 cm, räkna som centralt
                lat = "centralt";
            else if (isFFS)
                lat = dx > 0 ? "höger" : "vänster";
            else
                lat = dx < 0 ? "höger" : "vänster";

            string ap;
            if (Math.Abs(dy) < 20)
                ap = "";
            else
                ap = dy > 0 ? "posteriort" : "anteriort";

            if (string.IsNullOrEmpty(ap))
                return lat;
            if (lat == "centralt")
                return ap;
            return lat + "-" + ap;
        }

        // SQL: referenspunkter
        private List<ReferencePointSqlResult> LoadReferencePointDoseFromSql(
            string planUID, double rxFx, int frac, double totalDose,
            double rtFx, int rtFrac, double rtTotal)
        {
            var list = new List<ReferencePointSqlResult>();
            string sql = @"
                SELECT rp.RefPointId, SUM(p.FieldDose) AS PointDosePerFraction
                FROM dbo.RadiationRefPoint p
                JOIN dbo.RTPlan   r  ON r.RTPlanSer   = p.RTPlanSer
                JOIN dbo.RefPoint rp ON rp.RefPointSer = p.RefPointSer
                WHERE r.PlanUID = @uid
                GROUP BY rp.RefPointId;";

            using (var conn = new SqlConnection(_sqlConnString))
            using (var cmd = new SqlCommand(sql, conn))
            {
                cmd.Parameters.AddWithValue("@uid", planUID);
                conn.Open();
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read())
                    {
                        string name = rd["RefPointId"] != DBNull.Value ? rd["RefPointId"].ToString() : "?";
                        double fxDose = rd["PointDosePerFraction"] != DBNull.Value
                            ? Convert.ToDouble(rd["PointDosePerFraction"]) : 0;
                        double tot = fxDose * frac;
                        string status = (Math.Abs(tot - totalDose) < 0.01 && Math.Abs(tot - rtTotal) < 0.01)
                            ? "Godkänd" : "Kontrollera";

                        list.Add(new ReferencePointSqlResult
                        {
                            Name = name,
                            RefPointDose = tot,
                            RxDosePerFraction = rxFx,
                            Fractions = frac,
                            PrescriptionTotalDose = totalDose,
                            Status = status,
                            RtFxDose = rtFx,
                            RtFraction = rtFrac,
                            RtTotalDose = rtTotal
                        });
                    }
                }
            }
            return list;
        }

        private int? GetPatientSerFromAria(string patientId)
        {
            try
            {
                using (var conn = new SqlConnection(_sqlConnString))
                {
                    conn.Open();
                    using (var cmd = new SqlCommand("SELECT PatientSer FROM Patient WHERE PatientId = @pid", conn))
                    {
                        cmd.Parameters.AddWithValue("@pid", patientId);
                        var res = cmd.ExecuteScalar();
                        if (res != null && res != DBNull.Value) return Convert.ToInt32(res);
                    }
                }
            }
            catch (Exception ex) { MessageBox.Show("SQL-fel:\n" + ex.Message); }
            return null;
        }

        // ═══════════════════════════════════════════════
        // UI
        // ═══════════════════════════════════════════════

        private void ShowResultsWindow(Patient patient, PlanSetup plan,
            List<CheckResult> results, Window w)
        {
            if (w == null) return;

            w.Title = "PlanKoll Växjö";
            w.Width = 1100;
            w.Height = SystemParameters.PrimaryScreenHeight - 20;
            w.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            w.Background = Brushes.White;

            // Tema
            var blue = Brush("#005B96");
            var lightBlue = Brush("#E6F0F8");
            var border = Brush("#DCE1E6");
            var dark = Brush("#232323");
            var passB = Brush("#DFF0D8");
            var failB = Brush("#F8D7DA");
            var infoB = Brush("#E6EBF0");

            var root = new DockPanel
            {
                LastChildFill = true,
                Margin = new Thickness(10),
                Background = Brush("#F8F9FA")
            };

            // ── Header ──
            var headerBorder = new Border
            {
                Background = lightBlue,
                Padding = new Thickness(25, 14, 25, 14),
                BorderBrush = border,
                BorderThickness = new Thickness(0, 0, 0, 1)
            };

            var hg = new Grid();
            hg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            hg.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            hg.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var tbName = new TextBlock
            {
                Text = patient.Name.Replace("^", " "),
                FontSize = 19,
                FontWeight = FontWeights.SemiBold,
                Foreground = dark
            };
            Grid.SetColumn(tbName, 0);
            hg.Children.Add(tbName);

            var tbPlan = new TextBlock
            {
                Text = "Plan: " + plan.Id,
                FontSize = 14,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(0, 0, 40, 0),
                Foreground = dark
            };
            Grid.SetColumn(tbPlan, 1);
            hg.Children.Add(tbPlan);

            var rightPanel = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                VerticalAlignment = VerticalAlignment.Center
            };

            var bClose = new Button
            {
                Content = "Stäng",
                Padding = new Thickness(16, 6, 16, 6),
                Background = blue,
                Foreground = Brushes.White,
                BorderBrush = null,
                Cursor = System.Windows.Input.Cursors.Hand,
                FontWeight = FontWeights.SemiBold
            };
            bClose.Click += delegate { w.Close(); };
            rightPanel.Children.Add(bClose);

            var logo = new System.Windows.Controls.Image { Height = 50, Margin = new Thickness(25, 0, 0, 0) };
            try
            {
                string lp = Path.Combine(Environment.CurrentDirectory, "logo.png");
                if (File.Exists(lp)) logo.Source = new BitmapImage(new Uri(lp, UriKind.Absolute));
            }
            catch { }
            rightPanel.Children.Add(logo);

            Grid.SetColumn(rightPanel, 2);
            hg.Children.Add(rightPanel);
            headerBorder.Child = hg;
            DockPanel.SetDock(headerBorder, Dock.Top);
            root.Children.Add(headerBorder);

            // ── Scroll + cards ──
            var scroll = new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
            var cardStack = new StackPanel { Margin = new Thickness(0, 10, 0, 10) };

            // Emblem-rad
            int pass = results.Count(r => r.Passed == true);
            int fail = results.Count(r => r.Passed == false);
            int info = results.Count(r => r.Passed == null);

            var emblems = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                Margin = new Thickness(0, 5, 0, 10)
            };
            emblems.Children.Add(Emblem("✓ Verkar stämma: " + pass, passB));
            emblems.Children.Add(Emblem("⚠ Kolla upp: " + fail, failB));
            emblems.Children.Add(Emblem("ℹ Info: " + info, infoB));
            cardStack.Children.Add(emblems);

            foreach (var res in results)
                cardStack.Children.Add(BuildResultCard(res));

            scroll.Content = cardStack;
            root.Children.Add(scroll);
            w.Content = root;
        }

        private Border BuildResultCard(CheckResult result)
        {
            var accent = result.Passed == true ? Brush("#28A745") :
                         result.Passed == false ? Brush("#DC3545") : Brush("#6C757D");

            var outer = new Border
            {
                Background = Brushes.White,
                CornerRadius = new CornerRadius(10),
                Margin = new Thickness(0, 0, 0, 5),
                BorderBrush = Brush("#E6E6E6"),
                BorderThickness = new Thickness(1),
                Effect = new DropShadowEffect { BlurRadius = 8, ShadowDepth = 2, Opacity = 0.08 }
            };

            var layout = new Grid();
            layout.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(6) });
            layout.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

            var stripe = new Border { Background = accent, CornerRadius = new CornerRadius(10, 0, 0, 10) };
            Grid.SetColumn(stripe, 0);
            layout.Children.Add(stripe);

            var container = new StackPanel { Margin = new Thickness(18, 14, 18, 14) };

            bool hasDetails = result.Details != null && result.Details.Any();

            var hg = new Grid();
            hg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            if (hasDetails) hg.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var title = new TextBlock
            {
                Text = result.Title ?? "",
                FontSize = 15,
                FontWeight = FontWeights.SemiBold,
                VerticalAlignment = VerticalAlignment.Center
            };
            Grid.SetColumn(title, 0);
            hg.Children.Add(title);

            TextBlock chevron = null;
            if (hasDetails)
            {
                chevron = new TextBlock
                {
                    Text = "▼",
                    FontSize = 12,
                    Margin = new Thickness(10, 0, 0, 0),
                    VerticalAlignment = VerticalAlignment.Center
                };
                Grid.SetColumn(chevron, 1);
                hg.Children.Add(chevron);
                hg.Cursor = System.Windows.Input.Cursors.Hand;
            }
            container.Children.Add(hg);

            var summary = new TextBlock
            {
                Text = result.Summary ?? "",
                FontSize = 13,
                Foreground = Brushes.DimGray,
                Margin = new Thickness(0, 6, 0, 4),
                TextWrapping = TextWrapping.Wrap
            };
            container.Children.Add(summary);

            if (hasDetails)
            {
                var detailsPanel = new StackPanel
                {
                    Margin = new Thickness(0, 8, 0, 0),
                    Visibility = Visibility.Collapsed
                };

                foreach (var line in result.Details)
                {
                    if (string.IsNullOrEmpty(line))
                    {
                        detailsPanel.Children.Add(new Border { Height = 6 });
                        continue;
                    }
                    Brush lineFg = Brushes.Black;
                    if (line.TrimStart().StartsWith("✓")) lineFg = Brush("#1A7A2E");
                    else if (line.TrimStart().StartsWith("✗")) lineFg = Brush("#B22222");
                    detailsPanel.Children.Add(new TextBlock
                    {
                        Text = line,
                        FontSize = 13,
                        FontFamily = new FontFamily("Consolas"),
                        Foreground = lineFg,
                        TextWrapping = TextWrapping.Wrap,
                        Margin = new Thickness(0, 2, 0, 2)
                    });
                }

                container.Children.Add(detailsPanel);

                hg.MouseLeftButtonUp += (s, e) =>
                {
                    bool open = detailsPanel.Visibility == Visibility.Visible;
                    detailsPanel.Visibility = open ? Visibility.Collapsed : Visibility.Visible;
                    chevron.Text = open ? "▼" : "▲";
                };

                if (result.Passed == false)
                {
                    detailsPanel.Visibility = Visibility.Visible;
                    chevron.Text = "▲";
                }
            }

            Grid.SetColumn(container, 1);
            layout.Children.Add(container);
            outer.Child = layout;
            return outer;
        }

        private Border Emblem(string text, Brush bg)
        {
            var b = new Border
            {
                Background = bg,
                CornerRadius = new CornerRadius(8),
                Padding = new Thickness(16, 8, 16, 8),
                Margin = new Thickness(0, 0, 14, 0)
            };
            b.Child = new TextBlock
            {
                Text = text,
                FontSize = 13,
                FontWeight = FontWeights.SemiBold,
                Foreground = Brushes.Black
            };
            return b;
        }

        // Hex-färg → SolidColorBrush
        private SolidColorBrush Brush(string hex)
        {
            hex = hex.TrimStart('#');
            byte r = Convert.ToByte(hex.Substring(0, 2), 16);
            byte g = Convert.ToByte(hex.Substring(2, 2), 16);
            byte b = Convert.ToByte(hex.Substring(4, 2), 16);
            return new SolidColorBrush(Color.FromRgb(r, g, b));
        }
    }
}