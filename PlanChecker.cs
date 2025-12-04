// csharp
// PlanCheckerVaxjo - Final ESAPI-compatible single-file plugin
// - Uses only string.Format (no $ interpolation) for ESAPI embedded compiler compatibility
// - Manual DVH via CurveData to compute D98 and D2 (compatible with your working approach)
// - Robust reference point dose & location fallbacks
// - Bolus detection via reflection + SetupNote fallback
// - Professional WPF results window (programmatic)
// Save as PlanCheckerVaxjo.cs and run in Eclipse: Tools -> Scripts -> Change Directory -> select folder -> Run
//
// Required Visual Studio references (if you build as a binary plugin):
// - VMS.TPS.Common.Model.API.dll  (from ESAPI 18 install folder)
// - VMS.TPS.Common.Model.Types.dll (from ESAPI 18 install folder)
// - PresentationCore, PresentationFramework, WindowsBase
//
// Example ESAPI 18 DLL path (your system): 
// C:\Program Files (x86)\Varian\RTM\18.0\esapi\API\VMS.TPS.Common.Model.API.dll

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Shapes;
using VMS.TPS.Common.Model.API;
using VMS.TPS.Common.Model.Types;
using System.Reflection;

namespace VMS.TPS
{
    public class Script
    {
        // Configuration / thresholds
        const double LATERAL_THRESHOLD_MM = 40.0; // 4 cm = 40 mm
        const double G180_LOW = 175.0;
        const double G180_HIGH = 185.0;
        static readonly string[] CouchKeywords = new string[] { "couch", "table", "support" };
        static readonly string[] TargetKeywords = new string[] { "ptv", "gtv", "ctv" };

        private Window hostWindow;

        // Entry point
        public void Execute(ScriptContext context, Window window)
        {
            hostWindow = window;

            if (context == null || context.Patient == null || context.PlanSetup == null)
            {
                MessageBox.Show("Öppna en plan!", "PlanChecker Växjö", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            Patient patient = context.Patient;
            PlanSetup plan = context.PlanSetup;
            StructureSet ss = context.StructureSet ?? plan.StructureSet;

            List<CheckResult> results = new List<CheckResult>();

            // Plan checks
            results.Add(CheckPlanApproval(plan));

            // Field checks
            results.Add(CheckMachineConsistency(plan));
            results.Add(CheckIsocenters(plan));
            results.Add(CheckFieldNamesAndG180(plan));
            results.Add(CheckBolusConsistency(plan));

            // Reference points (report)
            results.AddRange(ReportReferencePoints(plan));

            // Structure checks
            results.Add(CheckCouchStructures(ss));

            // DVH checks (manual scanning of CurveData)
            results.AddRange(CheckTargetDVHs(plan, ss));

            // Laterality + G180 right-side extension check
            results.Add(CheckLateralityAndG180(plan));

            // Show results
            ShowResultsWindow(patient, plan, results);
        }

        // Simple container for results
        private class CheckResult
        {
            public string Title { get; set; }
            public bool? Passed { get; set; } // true=pass, false=fail, null=info
            public string Summary { get; set; }
            public List<string> Details { get; set; }

            public CheckResult()
            {
                Summary = "";
                Details = new List<string>();
            }
        }

        // -------------------------
        // Checks
        // -------------------------
        private CheckResult CheckPlanApproval(PlanSetup plan)
        {
            CheckResult r = new CheckResult();
            r.Title = "Plan approval status";
            try
            {
                // Use ApprovalStatus. Avoid IsInTreatment usage to keep compatibility if missing.
                r.Passed = (plan.ApprovalStatus == PlanSetupApprovalStatus.PlanningApproved);
                r.Summary = string.Format("Approval status: {0}", plan.ApprovalStatus);
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel vid inläsning av approval status";
                r.Details.Add(ex.Message);
            }
            return r;
        }

        private CheckResult CheckMachineConsistency(PlanSetup plan)
        {
            CheckResult r = new CheckResult();
            r.Title = "Samma accelerator";
            try
            {
                var machineIds = plan.Beams
                                     .Where(b => !b.IsSetupField)
                                     .Select(b => b.TreatmentUnit != null ? b.TreatmentUnit.Id : "(okänd)")
                                     .Distinct()
                                     .ToList();
                if (machineIds.Count == 1)
                {
                    r.Passed = true;
                    r.Summary = string.Format("Alla fält planerade på: {0}", machineIds[0]);
                }
                else
                {
                    r.Passed = false;
                    r.Summary = "Fält planerade på olika acceleratorer";
                    foreach (var m in machineIds) r.Details.Add(string.Format("Linac: {0}", m));
                }
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel vid inläsning av fält";
                r.Details.Add(ex.Message);
            }
            return r;
        }

        private CheckResult CheckIsocenters(PlanSetup plan)
        {
            CheckResult r = new CheckResult();
            r.Title = "Samma isocenter";

            try
            {
                var beams = plan.Beams.Where(b => !b.IsSetupField).ToList();
                if (beams.Count == 0)
                {
                    r.Passed = null;
                    r.Summary = "Inga behandlingsfält funna";
                    return r;
                }

                VVector refIso = beams.First().IsocenterPosition;
                bool ok = true;
                foreach (var b in beams)
                {
                    var p = b.IsocenterPosition;
                    if (!VectorsEqual(refIso, p))
                    {
                        ok = false;
                        r.Details.Add(string.Format("{0}: iso = {1:F1},{2:F1},{3:F1}", b.Id, p.x, p.y, p.z));
                    }
                }
                r.Passed = ok;
                r.Summary = ok ? "Alla fält har samma isocenter." : "Fär har olika isocenter (se detaljer).";
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel när isocenter kontrollerades.";
                r.Details.Add(ex.Message);
            }

            return r;
        }

        private bool VectorsEqual(VVector a, VVector b)
        {
            double tol = 0.1; // mm tolerance
            return (Math.Abs(a.x - b.x) <= tol) && (Math.Abs(a.y - b.y) <= tol) && (Math.Abs(a.z - b.z) <= tol);
        }

        private CheckResult CheckFieldNamesAndG180(PlanSetup plan)
        {
            CheckResult r = new CheckResult();
            r.Title = "Fältnamnskoll";
            bool ok = true;

            try
            {
                foreach (var beam in plan.Beams.Where(b => !b.IsSetupField))
                {                    
                        // Static field: expect gantry angle in name (approx)
                        double gantry = beam.ControlPoints.First().GantryAngle;
                        int gantryInt = (int)Math.Round(gantry);
                        var words = beam.Id.Split(new char[] { ' ', '_', '-' }, StringSplitOptions.RemoveEmptyEntries);
                        bool found = false;
                        foreach (var w in words)
                        {
                            int parsed;
                            if (Int32.TryParse(w, out parsed))
                            {
                                if (Math.Abs(parsed - gantryInt) <= 1) { found = true; break; }
                            }
                        }
                        if (!found)
                        {
                            ok = false;
                            r.Details.Add(string.Format("{0}: fält saknar gantryvinkel {1}", beam.Id, gantryInt));
                        }

                        //// If gantry ≈ 180 and static, require 180 marker in name
                        //if (gantry >= G180_LOW && gantry <= G180_HIGH)
                        //{
                        //    var up = beam.Id.ToUpper();
                        //    if (!up.Contains("180") && !up.Contains("G180"))
                        //    {
                        //        ok = false;
                        //        r.Details.Add(string.Format("{0}: gantry ≈180 but name missing '180' marker", beam.Id));
                        //    }
                        //}
                    }
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel vid inläsning av fältnamn";
                r.Details.Add(ex.Message);
                return r;
            }

            r.Passed = ok;
            r.Summary = ok ? "Fältnamn ser bra ut." : "Fältnamn verkar inte stämma.";
            return r;
        }

        private CheckResult CheckBolusConsistency(PlanSetup plan)
        {
            CheckResult r = new CheckResult();
            r.Title = "Bolus (på alla eller inga fält)";

            try
            {
                var beams = plan.Beams.Where(b => !b.IsSetupField).ToList();
                if (beams.Count == 0)
                {
                    r.Passed = null;
                    r.Summary = "Inga behandlingsfält";
                    return r;
                }

                List<Tuple<string, bool>> list = new List<Tuple<string, bool>>();
                foreach (var b in beams)
                {
                    bool hasBolus = false;
                    try
                    {
                        // Try property 'Bolus' (varies by ESAPI build)
                        var prop = b.GetType().GetProperty("Bolus");
                        if (prop != null)
                        {
                            var val = prop.GetValue(b, null);
                            if (val != null)
                            {
                                // if collection, check count property
                                var cntProp = val.GetType().GetProperty("Count");
                                if (cntProp != null)
                                {
                                    int cnt = (int)cntProp.GetValue(val, null);
                                    if (cnt > 0) hasBolus = true;
                                }
                                else
                                {
                                    // presence is true
                                    hasBolus = true;
                                }
                            }
                        }
                    }
                    catch
                    {
                        // ignore reflection errors and try next fallback
                    }

                    // Fallback: SetupNote containing 'bolus'
                    if (!hasBolus && !string.IsNullOrEmpty(b.SetupNote))
                    {
                        if (b.SetupNote.ToLower().Contains("bolus")) hasBolus = true;
                    }

                    list.Add(new Tuple<string, bool>(b.Id, hasBolus));
                    r.Details.Add(string.Format("{0}: bolus={1}", b.Id, hasBolus ? "Ja" : "Nej"));
                }

                bool any = list.Any(t => t.Item2);
                bool all = list.All(t => t.Item2);
                if (!any || all)
                {
                    r.Passed = true;
                    r.Summary = all ? "Alla behandlingsfält har bolus." : "Inga behandlingsfält har bolus.";
                }
                else
                {
                    r.Passed = false;
                    r.Summary = "Vissa fält har bolus och andra inte.";
                }
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel vid koll av ev bolus";
                r.Details.Add(ex.Message);
            }
            return r;
        }

        // Reference points report with robust dose and location extraction
        private IEnumerable<CheckResult> ReportReferencePoints(PlanSetup plan)
        {
            List<CheckResult> outList = new List<CheckResult>();
            CheckResult r = new CheckResult();
            r.Title = "Referenspunkter";

            try
            {
                var rps = plan.ReferencePoints;
                if (rps == null || !rps.Any())
                {
                    r.Passed = null;
                    r.Summary = "Inga referenspunkter definierade.";
                    outList.Add(r);
                    return outList;
                }

                r.Passed = null;
                r.Summary = string.Format("{0} Referenspunkter hittade", rps.Count());

                foreach (var rp in rps)
                {
                    // Dose: try several ways
                    string doseText = "Dos: (inte tillgänglig)";
                    try
                    {
                        // 1) property 'Dose'
                        var pDose = rp.GetType().GetProperty("Dose");
                        if (pDose != null)
                        {
                            var val = pDose.GetValue(rp, null);
                            if (val != null) doseText = val.ToString();
                        }
                        else
                        {
                            // 2) method GetDosePlanSetup(PlanSetup)
                            var m = rp.GetType().GetMethod("GetDosePlanSetup", new Type[] { typeof(PlanSetup) });
                            if (m != null)
                            {
                                var dv = m.Invoke(rp, new object[] { plan });
                                if (dv != null) doseText = dv.ToString();
                            }
                            else
                            {
                                // 3) any GetDose* method
                                var m2 = rp.GetType().GetMethods().FirstOrDefault(mi => mi.Name.StartsWith("GetDose"));
                                if (m2 != null)
                                {
                                    var parms = m2.GetParameters();
                                    object dv = null;
                                    if (parms.Length == 1 && parms[0].ParameterType == typeof(PlanSetup))
                                        dv = m2.Invoke(rp, new object[] { plan });
                                    else if (parms.Length == 0)
                                        dv = m2.Invoke(rp, null);
                                    if (dv != null) doseText = dv.ToString();
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        doseText = string.Format("Dos: (fel vid hämtning) - {0}", ex.Message);
                    }

                    // Location: try 'Location', 'Position', 'Point' fallbacks
                    string locText = "(ingen lokalisation)";
                    try
                    {
                        PropertyInfo[] candidateProps = new PropertyInfo[] {
                            rp.GetType().GetProperty("Location"),
                            rp.GetType().GetProperty("Position"),
                            rp.GetType().GetProperty("Point"),
                            rp.GetType().GetProperty("Coordinates")
                        };

                        bool foundLoc = false;
                        foreach (var prop in candidateProps)
                        {
                            if (prop != null)
                            {
                                var val = prop.GetValue(rp, null);
                                if (val != null)
                                {
                                    locText = val.ToString();
                                    foundLoc = true;
                                    break;
                                }
                            }
                        }

                        if (!foundLoc)
                        {
                            // Try methods: GetLocation() etc
                            MethodInfo mLoc = rp.GetType().GetMethod("GetLocation") ?? rp.GetType().GetMethod("Location");
                            if (mLoc != null)
                            {
                                var val = mLoc.Invoke(rp, null);
                                if (val != null) locText = val.ToString();
                            }
                        }
                    }
                    catch
                    {
                        // ignore location extraction errors
                    }

                    r.Details.Add(string.Format("{0} @ {1} - {2}", rp.Id, locText, doseText));
                }
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel när referenspunkter listades";
                r.Details.Add(ex.Message);
            }

            outList.Add(r);
            return outList;
        }

        private CheckResult CheckCouchStructures(StructureSet ss)
        {
            CheckResult r = new CheckResult();
            r.Title = "Couch / support structures";
            try
            {
                if (ss == null)
                {
                    r.Passed = null;
                    r.Summary = "Inget strukturset tillgängligt";
                    return r;
                }

                var found = ss.Structures
                              .Where(s => CouchKeywords.Any(k => s.Id != null && s.Id.ToLower().Contains(k)))
                              .Select(s => s.Id)
                              .ToList();

                if (found.Count > 0)
                {
                    r.Passed = true;
                    r.Summary = string.Format("Hittade {0} couch/support structures", found.Count);
                    foreach (var id in found) r.Details.Add(id);
                }
                else
                {
                    r.Passed = false;
                    r.Summary = "Inga couch/support structures hittade";
                    r.Details.Add("Searched keywords: " + string.Join(", ", CouchKeywords));
                }
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel när couch/support structures skulle hittas";
                r.Details.Add(ex.Message);
            }
            return r;
        }

        // Manual DVH extraction via CurveData for D98 and D2 (your provided working approach)
        private IEnumerable<CheckResult> CheckTargetDVHs(PlanSetup plan, StructureSet ss)
        {
            List<CheckResult> list = new List<CheckResult>();

            if (ss == null)
            {
                list.Add(new CheckResult { Title = "Target DVHs", Passed = null, Summary = "Inget strukturset" });
                return list;
            }

            var targets = ss.Structures.Where(s => s.Id != null && TargetKeywords.Any(k => s.Id.ToLower().Contains(k))).ToList();
            if (targets.Count == 0)
            {
                list.Add(new CheckResult { Title = "Target DVHs", Passed = null, Summary = "Inga targetstrukturer (PTV/GTV/CTV) hittade" });
                return list;
            }

            foreach (var t in targets)
            {
                CheckResult r = new CheckResult();
                r.Title = string.Format("DVH: {0}", t.Id);
                r.Passed = null;

                try
                {
                    var dvh = plan.GetDVHCumulativeData(t, DoseValuePresentation.Absolute, VolumePresentation.Relative, 0.1);

                    if (dvh != null)
                    {
                        // dvh.CurveData is usually a collection of objects with .DoseValue and .Volume
                        // We search for first point with Volume >= 98 for D98 and last with Volume <= 2 for D2
                        var curve = dvh.CurveData;
                        if (curve != null && curve.Any())
                        {
                            // find D98: first element with Volume >= 98
                            var d98Point = curve.Where(p => p.Volume >= 98.0).OrderBy(p => p.Volume).FirstOrDefault();
                            // find D2: last element with Volume <= 2
                            var d2Point = curve.Where(p => p.Volume <= 2.0).OrderByDescending(p => p.Volume).FirstOrDefault();

                            if (d98Point.DoseValue != null && d2Point.DoseValue != null)
                            {
                                var doseD98 = d98Point.DoseValue;
                                var doseD2 = d2Point.DoseValue;

                                // DoseValue typically has .Dose (double) and .UnitAsString() or properties; avoid UnitAsString if not present.
                                string unit98 = "";
                                try
                                {
                                    var unitProp = doseD98.GetType().GetProperty("UnitAsString");
                                    if (unitProp != null) unit98 = unitProp.GetValue(doseD98, null).ToString();
                                }
                                catch { unit98 = ""; }

                                string unit2 = "";
                                try
                                {
                                    var unitProp2 = doseD2.GetType().GetProperty("UnitAsString");
                                    if (unitProp2 != null) unit2 = unitProp2.GetValue(doseD2, null).ToString();
                                }
                                catch { unit2 = ""; }

                                r.Summary = string.Format("D98 = {0:F2} {1}, D2 = {2:F2} {3}", doseD98.Dose, unit98, doseD2.Dose, unit2);
                                r.Details.Add(string.Format("D98: {0:F4} {1}", doseD98.Dose, unit98));
                                r.Details.Add(string.Format("D2:  {0:F4} {1}", doseD2.Dose, unit2));
                            }
                            else
                            {
                                r.Summary = "Kunde inte få fram D98/D2 från DVH";
                            }
                        }
                        else
                        {
                            r.Summary = "DVH inte tillgängligt";
                        }
                    }
                    else
                    {
                        r.Summary = "DVH-data inte tillgängligt";
                    }
                }
                catch (Exception ex)
                {
                    r.Summary = "DVH-utdrag missades";
                    r.Details.Add(ex.Message);
                }

                list.Add(r);
            }

            return list;
        }

        private CheckResult CheckLateralityAndG180(PlanSetup plan)
        {
            CheckResult r = new CheckResult();
            r.Title = "Lateralitet (plan isocenter X)";

            try
            {
                var firstBeam = plan.Beams.FirstOrDefault(b => !b.IsSetupField);
                if (firstBeam == null)
                {
                    r.Passed = null;
                    r.Summary = "Inga behandlingsfält";
                    return r;
                }

                var iso = firstBeam.IsocenterPosition;
                double isoX = iso.x; // mm (DICOM)
                string side = "Central";
                if (isoX > LATERAL_THRESHOLD_MM) side = "Vänster";
                if (isoX < -LATERAL_THRESHOLD_MM) side = "Höger";

                r.Summary = string.Format("Isocenter X = {0:F1} mm → {1}", isoX, side);

                if (side == "Höger")
                {
                    bool ok = true;
                    foreach (var b in plan.Beams.Where(b => !b.IsSetupField))
                    {
                        double g = b.ControlPoints.First().GantryAngle;
                        if (g >= G180_LOW && g <= G180_HIGH && b.MLCPlanType != MLCPlanType.VMAT)
                        {
                            var up = b.Id.ToUpper();
                            if (!up.Contains("180") && !up.Contains("G180"))
                            {
                                ok = false;
                                r.Details.Add(string.Format("{0}: gantry {1:F1} saknar E", b.Id, g));
                            }
                        }
                    }
                    r.Passed = ok;
                    if (!ok) r.Summary = string.Format("{0} | G180-fält saknar E", r.Summary);
                    else r.Summary = string.Format("{0} | G180-fält har E", r.Summary);
                }
                else
                {
                    r.Passed = true;
                }
            }
            catch (Exception ex)
            {
                r.Passed = null;
                r.Summary = "Fel när lateraliteten undersöktes";
                r.Details.Add(ex.Message);
            }

            return r;
        }

        // -------------------------
        // UI: build and show
        // -------------------------
        private void ShowResultsWindow(Patient patient, PlanSetup plan, List<CheckResult> results)
        {
            Window w = new Window();
            w.Title = string.Format("Plankoll — {0} / {1}", patient.Id, plan.Id);
            w.Width = 980;
            w.Height = 720;
            w.Owner = hostWindow;
            w.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            w.Background = Brushes.White;

            DockPanel root = new DockPanel();
            root.Margin = new Thickness(10);

            // header
            StackPanel header = new StackPanel();
            header.Orientation = Orientation.Horizontal;
            header.Margin = new Thickness(0, 0, 0, 10);

            TextBlock patientTb = new TextBlock();
            patientTb.Text = string.Format("Patient: {0}", patient.Id);
            patientTb.FontWeight = FontWeights.Bold;
            patientTb.FontSize = 18;
            patientTb.Margin = new Thickness(0, 0, 18, 0);
            header.Children.Add(patientTb);

            TextBlock planTb = new TextBlock();
            planTb.Text = string.Format("Plan: {0}", plan.Id);
            planTb.FontSize = 16;
            planTb.VerticalAlignment = VerticalAlignment.Center;
            header.Children.Add(planTb);

            DockPanel.SetDock(header, Dock.Top);
            root.Children.Add(header);

            // content area
            ScrollViewer scroll = new ScrollViewer();
            scroll.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
            StackPanel mainStack = new StackPanel();
            mainStack.Orientation = Orientation.Vertical;
            mainStack.Margin = new Thickness(0, 0, 0, 10);

            int passCount = results.Count(r => r.Passed == true);
            int failCount = results.Count(r => r.Passed == false);
            int infoCount = results.Count(r => r.Passed == null);

            StackPanel summaryPanel = new StackPanel();
            summaryPanel.Orientation = Orientation.Horizontal;
            summaryPanel.Margin = new Thickness(0, 0, 0, 8);
            summaryPanel.Children.Add(Badge(string.Format("GODKÄND: {0}", passCount), Brushes.LightGreen));
            summaryPanel.Children.Add(Badge(string.Format("UNDERKÄND: {0}", failCount), Brushes.IndianRed));
            summaryPanel.Children.Add(Badge(string.Format("INFO: {0}", infoCount), Brushes.LightGray));
            mainStack.Children.Add(summaryPanel);

            foreach (var res in results)
            {
                mainStack.Children.Add(BuildResultCard(res));
            }

            scroll.Content = mainStack;
            root.Children.Add(scroll);

            // footer
            StackPanel footer = new StackPanel();
            footer.Orientation = Orientation.Horizontal;
            footer.HorizontalAlignment = HorizontalAlignment.Right;
            footer.Margin = new Thickness(0, 8, 0, 0);

            Button copy = new Button();
            copy.Content = "Kopiera rapport";
            copy.Width = 120;
            copy.Margin = new Thickness(6);
            copy.Click += (s, e) =>
            {
                Clipboard.SetText(BuildPlainTextReport(patient, plan, results));
                MessageBox.Show("Rapport kopierad.");
            };
            footer.Children.Add(copy);

            Button close = new Button();
            close.Content = "Stäng";
            close.Width = 90;
            close.Margin = new Thickness(6);
            close.Click += (s, e) => w.Close();
            footer.Children.Add(close);

            DockPanel.SetDock(footer, Dock.Bottom);
            root.Children.Add(footer);

            w.Content = root;
            w.ShowDialog();
        }

        private Border BuildResultCard(CheckResult r)
        {
            Border border = new Border();
            border.BorderBrush = Brushes.LightGray;
            border.BorderThickness = new Thickness(1);
            border.CornerRadius = new CornerRadius(6);
            border.Padding = new Thickness(10);
            border.Margin = new Thickness(0, 0, 0, 8);

            DockPanel dock = new DockPanel();

            Rectangle status = new Rectangle();
            status.Width = 12;
            status.Height = 12;
            status.RadiusX = 2;
            status.RadiusY = 2;
            status.Margin = new Thickness(0, 0, 8, 0);
            if (r.Passed == true) status.Fill = Brushes.LightGreen;
            else if (r.Passed == false) status.Fill = Brushes.IndianRed;
            else status.Fill = Brushes.LightGray;
            DockPanel.SetDock(status, Dock.Left);
            dock.Children.Add(status);

            StackPanel stack = new StackPanel();
            stack.Orientation = Orientation.Vertical;

            TextBlock titleTb = new TextBlock();
            titleTb.Text = r.Title;
            titleTb.FontWeight = FontWeights.SemiBold;
            titleTb.FontSize = 13;
            stack.Children.Add(titleTb);

            TextBlock summaryTb = new TextBlock();
            summaryTb.Text = r.Summary;
            summaryTb.Margin = new Thickness(0, 4, 0, 6);
            stack.Children.Add(summaryTb);

            if (r.Details != null && r.Details.Count > 0)
            {
                Expander exp = new Expander();
                exp.Header = "Detaljer";
                exp.IsExpanded = false;
                StackPanel detStack = new StackPanel();
                detStack.Orientation = Orientation.Vertical;
                foreach (var d in r.Details)
                {
                    TextBlock dt = new TextBlock();
                    dt.Text = string.Format("• {0}", d);
                    dt.TextWrapping = TextWrapping.Wrap;
                    detStack.Children.Add(dt);
                }
                exp.Content = detStack;
                stack.Children.Add(exp);
            }

            dock.Children.Add(stack);
            border.Child = dock;
            return border;
        }

        private FrameworkElement Badge(string text, Brush bg)
        {
            TextBlock tb = new TextBlock();
            tb.Text = text;
            tb.Background = bg;
            tb.Padding = new Thickness(8, 4, 8, 4);
            tb.Margin = new Thickness(0, 0, 8, 0);
            tb.FontWeight = FontWeights.SemiBold;
            return tb;
        }

        private string BuildPlainTextReport(Patient patient, PlanSetup plan, List<CheckResult> results)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine(string.Format("Patient: {0}", patient.Id));
            sb.AppendLine(string.Format("Plan: {0}", plan.Id));
            sb.AppendLine(string.Format("Datum: {0}", DateTime.Now));
            sb.AppendLine();

            foreach (var r in results)
            {
                sb.AppendLine(string.Format("- {0} : {1}", r.Title, (r.Passed == true ? "GODKÄND" : r.Passed == false ? "UNDERKÄND" : "INFO")));
                sb.AppendLine(string.Format("  {0}", r.Summary));
                if (r.Details != null && r.Details.Count > 0)
                {
                    sb.AppendLine("  Detaljer:");
                    foreach (var d in r.Details) sb.AppendLine(string.Format("    - {0}", d));
                }
                sb.AppendLine();
            }

            return sb.ToString();
        }
    }
}
