using log4net;
using Plotly.NET;
using Sahara.SunArray.calculation;
using Sahara.SunArray.economy;
using Sahara.SunArray.information;
using Sahara.Utility;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Windows;
using System.Windows.Shapes;
using Excel = Microsoft.Office.Interop.Excel;
using Path = System.IO.Path;
namespace Sahara.SunArray
{
    internal class SunArrayManager
    {
        private static readonly ILog log = LogManager.GetLogger(System.Reflection.MethodBase.GetCurrentMethod()!.DeclaringType);
        private CaseBase? case01_condition;
        private List<CaseBase>? case02_pvModules;
        private List<CaseBase>? case03_inverters;
        private List<CaseBase>? case04_mmsSpecs;
        private Case11_MMS_Config? case11_MMS_config;
        private CaseBase? case07_arrayConfiguration;
        private PVCaseInputTemplate? pvCaseInputTemplate;
        public string FILE_PATH = "";
        public string inputFolderName { get; set; } = "01_Input";
        public string RESULT_FOLDER = "";
        public string outputFolderName { get; set; } ="02_Output";
        public string outputFileName { get; set; } = "result.csv";
        public string outputFileName_PVCase { get; set; } = "result_PVCase.csv";
        public string outputFileName_PVSyst { get; set; } = "result_PVSyst.csv";
        public string outputFileName_Guidance { get; set; } = "guidance.txt";
        public string outputFileName_Guidance2 { get; set; } = "guidance2.txt";
        public string outputFileName_WithEconomyResult = "result_WithEconomyResult.csv";
        public List<ResultItem>? resultList;
        public Dictionary<string, string> resultDictionary = new Dictionary<string, string>();
        PVCaseInput? pvCaseInput;
        PVSystInput? pvSystInput;
        public List<EconomyItem>? economyList;
        public List<int>? ModuleCount { get; set; }
        public List<List<int>>? StringConfigCount { get; set; }
        public List<List<int>>? MmsGapCount { get; set; }
        public SunArrayManager()
        {
            init();
        }
        public void init()
        {
            case01_condition = new Case01_Condition();
            case02_pvModules = new List<CaseBase>();
            case03_inverters = new List<CaseBase>();
            case04_mmsSpecs = new List<CaseBase>();
            case11_MMS_config = new Case11_MMS_Config();
            case07_arrayConfiguration = new Case07_ArrayConfiguration();
            resultList = new List<ResultItem>();
            pvCaseInput = new PVCaseInput();
            pvSystInput = new PVSystInput();
            string? fPath = Directory.GetParent(Environment.CurrentDirectory)?.Parent?.Parent?.FullName;
            FILE_PATH = fPath + @"\" + inputFolderName + @"\";
            RESULT_FOLDER = fPath + @"\" + outputFolderName;
            economyList = new List<EconomyItem>();
            ModuleCount = new List<int>();
            StringConfigCount = new List<List<int>>();
            MmsGapCount = new List<List<int>>();
        }
        public CaseBase? getCase01_condition() { return case01_condition; }
        public List<CaseBase>? getCase02_pvModules() { return case02_pvModules; }
        public List<CaseBase>? getCase03_inverters() { return case03_inverters; }
        public List<CaseBase>? getCase04_mmsSpecs() { return case04_mmsSpecs; }
        public Case11_MMS_Config? getCase11_MMS_config() { return case11_MMS_config; }
        public CaseBase? getCase07_arrayConfiguration() { return case07_arrayConfiguration; }
        public void prepareData()
        {
            readEnvironment(1, "01_Environment", "01_condition.txt");
            List<string> PV_Settings = new List<string>();
            PV_Settings.Add("01_PVmodule_setting.txt");
            PV_Settings.Add("02_PVmodule_setting.txt");
            readPV_Module(2, "04_PVmodule_data", PV_Settings);
            List<string> Inverter_Settings = new List<string>();
            Inverter_Settings.Add("01_Inverter_setting.txt");
            Inverter_Settings.Add("02_Inverter_setting.txt");
            readInverter_Module(3, "05_Inverter_data", Inverter_Settings);
            List<string> MMS_Settings = new List<string>();
            MMS_Settings.Add("01_MMS_setting.txt");
            MMS_Settings.Add("02_MMS_setting.txt");
            readMMS_Module(4, "06_MMS_data", MMS_Settings);
            readMMS_Config("07_Configuration_data", "01_MMS_configuration.txt");
            readArrayArrangement(7, "10_Array_data", "01_Array_setting.txt");
        }
        public void prepareData_BeforeStringSizing(ProjectItem projectItem)
        {
            this.case01_condition = projectItem.SelectedCondition;
            this.case02_pvModules!.Clear();
            foreach (CaseBase pvModule in projectItem.SelectedPVModuleList) this.case02_pvModules.Add(pvModule);
            this.case03_inverters!.Clear();
            foreach (CaseBase inverter in projectItem.SelectedInverterList) this.case03_inverters.Add(inverter);
        }
        public void prepareData(ProjectItem projectItem)
        {
            this.case01_condition = projectItem.SelectedCondition;
            this.case02_pvModules!.Clear();
            foreach (CaseBase pvModule in projectItem.SelectedPVModuleList) this.case02_pvModules.Add(pvModule);
            this.case03_inverters!.Clear();
            foreach (CaseBase inverter in projectItem.SelectedInverterList) this.case03_inverters.Add(inverter);
            readArrayArrangement(7, "10_Array_data", "01_Array_setting.txt");
            this.pvCaseInputTemplate = projectItem.SelectedPVCaseInput;
            string date = DateTime.Now.ToString("yyyyMMdd");
            string commonKey = projectItem.ProjectName + "_" + date;
            if (!string.IsNullOrEmpty(projectItem.ExtraOutputPath))
                RESULT_FOLDER = projectItem.ExtraOutputPath;
            else RESULT_FOLDER = Path.Combine(Directory.GetParent(Environment.CurrentDirectory)?.Parent?.Parent?.FullName!, "02_Output");
            if (!Directory.Exists(RESULT_FOLDER))
                Directory.CreateDirectory(RESULT_FOLDER);
            string caseSummaryKey = commonKey + "_CaseSummary";
            int sameCount_CaseSummary = FileManager.LoadSameFilesCount(RESULT_FOLDER, caseSummaryKey);
            outputFileName = caseSummaryKey + "_" + sameCount_CaseSummary.ToString("00") + ".csv";
            string pvSystKey = commonKey + "_PVSyst";
            int sameCount_PVSyst = FileManager.LoadSameFilesCount(RESULT_FOLDER, pvSystKey);
            outputFileName_PVSyst = pvSystKey + "_" + sameCount_PVSyst.ToString("00") + ".csv";
            string pvCaseKey = commonKey + "_PVCase";
            int sameCount_PVCase = FileManager.LoadSameFilesCount(RESULT_FOLDER, pvCaseKey);
            outputFileName_PVCase = pvCaseKey + "_" + sameCount_PVCase.ToString("00") + ".csv";
            string guidanceKey = commonKey + "_Guidance";
            string guidanceKey2 = commonKey + "_Guidance2";
            int sameCount_Guidance = FileManager.LoadSameFilesCount(RESULT_FOLDER, guidanceKey);
            outputFileName_Guidance = guidanceKey + "_" + sameCount_Guidance.ToString("00") + ".txt";
            outputFileName_Guidance2 = guidanceKey2 + "_" + sameCount_Guidance.ToString("00") + ".txt";
        }
        public void run(ProjectItem projectItem)
        {
            if (resultList != null && resultList.Count > 0)
            {
                resultList.Clear();
            }
            if (economyList != null && economyList.Count > 0)
            {
                economyList.Clear();
            }
            bool isNewModule = false;
            int no_Inverters = 0;
            int no_Angles = 0;
            int no_Pitchs = 0;
            int no_DcAcRatios = 0;
            int no_MmsGaps = 0;
            if (ModuleCount != null && ModuleCount.Count > 0)
            {
                ModuleCount.Clear();
            }
            if (StringConfigCount != null && StringConfigCount.Count > 0)
            {
                StringConfigCount.Clear();
            }
            if (MmsGapCount != null && MmsGapCount.Count > 0)
            {
                MmsGapCount.Clear();
            }
            resultDictionary.Clear();
            Case01_Condition? condition = case01_condition as Case01_Condition;
            resultDictionary.Add("prjDesc", condition?.getFile_Name() ?? "");
            resultDictionary.Add("region", condition?.getRegion_Name() ?? "");
            resultDictionary.Add("longitude", condition?.getLongitude().ToString() ?? "");
            resultDictionary.Add("latitude", condition?.getLatitude().ToString() ?? "");
            string a = condition?.getTemperature_Min().ToString() ?? "";
            string b = condition?.getTemperature_Max().ToString() ?? "";
            string c = a + "/" + b;
            resultDictionary.Add("tempMinMax", a != "" && b != "" ? c : "");
            a = condition?.getDC_Capacity_Min().ToString() ?? "";
            b = condition?.getDC_Capacity_Max().ToString() ?? "";
            c = a + "/" + b;
            resultDictionary.Add("dcMinMax", c);
            a = condition?.getAC_Capacity_Min().ToString() ?? "";
            b = condition?.getAC_Capacity_Max().ToString() ?? "";
            c = a + "/" + b;
            resultDictionary.Add("acMinMax", c);
            resultDictionary.Add("windSpeed", condition?.getWindSpeed_Max().ToString() ?? "");
            resultDictionary.Add("grClr", (condition?.getGroundClearance() * 1000.0).ToString() ?? "");
            resultDictionary.Add("albedo", condition?.getAlbedo().ToString() ?? "");
            if (condition != null)
            {
                String filename = System.IO.Path.Combine(RESULT_FOLDER, outputFileName_Guidance2);
                {
                    int count = 0;
                    for (int i = 0; i < projectItem.CalculatedArraySizingList.Count; i++)
                    {
                        ArraySizingResult asResult = projectItem.CalculatedArraySizingList[i];
                        if (asResult.IsChecked == false) continue;
                        Case02_PVModule? pvModule = asResult.Selected_PVModule;
                        Case04_MMSSpec mmsSpec = new Case04_MMSSpec();
                        mmsSpec.setFileName(asResult.MMSConfig_Name);
                        mmsSpec.setStrMMSModel(asResult.MMSConfig_Name);
                        if (asResult.MMSConfig_Type == MMS_Type.FIXED)
                        {
                            mmsSpec.setStrMMSType("Fixed");
                            mmsSpec.setFramingType("Fixed");
                        }
                        else
                        {
                            mmsSpec.setStrMMSType("SAT");
                            mmsSpec.setFramingType("SAT");
                        }
                        mmsSpec.setMaxModuleNum_in_Array(asResult.No_Of_Modules_In_Array);
                        mmsSpec.setModuleOrientation(asResult.MMSConfig_Module_Orientation);
                        mmsSpec.setStrQty_Array(asResult.MMSConfig_No_Of_Strings_Per_Array);
                        mmsSpec.setnRow(asResult.MMSConfig_Rows);
                        mmsSpec.setnColumn(asResult.MMSConfig_Columns);
                        mmsSpec.setnPilesPerArray(asResult.MMSConfig_No_Of_Pile_Per_Array);
                        mmsSpec.setTiltAngleMin(asResult.MMSConfig_Tilt_Angle_Min);
                        mmsSpec.setTiltAngleMax(asResult.MMSConfig_Tilt_Angle_Max);
                        mmsSpec.setTiltAngleInterval(asResult.MMSConfig_Tilt_Angle_Interval);
                        mmsSpec.setRotatingAngle(asResult.MMSConfig_Rotating_Angle);
                        mmsSpec.setAzimuth(asResult.MMSConfig_Azimuth);
                        mmsSpec.setSlopeLimit_NS(asResult.MMSConfig_SlopeLimit_NS);
                        mmsSpec.setSlopeLimit_EW(asResult.MMSConfig_SlopeLimit_EW);
                        mmsSpec.setMotorGap(asResult.MMSConfig_Motor_Gap);
                        mmsSpec.setAdditionalGap(asResult.MMSConfig_Additional_Gap);
                        mmsSpec.setPowerSource("empty");
                        Case05_StringSize tempStringSize = new Case05_StringSize();
                        var ddd = asResult.Selected_String_Size;
                        tempStringSize.setNoModules_Series_Max(asResult.Selected_String_Size!.getNoModules_Series_Max());
                        tempStringSize.setVmpp_String_Max(asResult.Selected_String_Size!.getInput_Vmpp_String_Max());
                        tempStringSize.setInput_NoModules_Series_Max(asResult.Selected_String_Size!.getInput_NoModules_Series_Max());
                        tempStringSize.setNoModules_Series_Min(asResult.Selected_String_Size!.getNoModules_Series_Min());
                        tempStringSize.setVmpp_String_Min(asResult.Selected_String_Size!.getVmpp_String_Min());
                        Case06_ArraySize arraySize = new Case06_ArraySize();
                        arraySize.setW_Array(asResult.Array_Width);
                        arraySize.setH_Array(asResult.Array_Height);
                        arraySize.setL_Array(asResult.Array_Length);
                        String itString = asResult.MMSConfig_String;
                        no_Inverters = case03_inverters?.Count ?? 0;
                        if (mmsSpec.getStrMMSType() == "Fixed")
                        {
                            no_Angles = (int)(Math.Round((mmsSpec.getTiltAngleMax() - mmsSpec.getTiltAngleMin()) / mmsSpec.getTiltAngleInterval(), 3)) + 1;
                        }
                        else
                        {
                            no_Angles = 1;
                        }
                        no_Pitchs = projectItem.SelectedPitchInfo.getItems().Count;
                        no_DcAcRatios = projectItem.SelectedDcAcRatioInfo.getItems().Count;
                        no_MmsGaps = projectItem.SelectedMMSGapInfo.getItems().Count;
                        if (ModuleCount != null)
                        {
                            isNewModule = true;
                            ModuleCount.Add(count);
                            int totalCases =
                                no_Inverters *
                                no_Angles *
                                no_Pitchs *
                                no_DcAcRatios *
                                no_MmsGaps;
                        }
                        if (pvModule != null && case03_inverters != null && case03_inverters.Count > 0)
                        {
                            List<int> tempStringConfigs = new List<int>();
                            for (int j = 0; j < case03_inverters.Count; j++)
                            {
                                {
                                    tempStringConfigs.Add(count);
                                    int totalCases =
                                        no_Angles *
                                        no_Pitchs *
                                        no_DcAcRatios *
                                        no_MmsGaps;
                                }
                                Case03_Inverter? inverter = case03_inverters[j] as Case03_Inverter;
                                if (inverter != null)
                                {
                                    List<double> angleList = new List<double>();
                                    if (mmsSpec.getStrMMSType() == "Fixed")
                                    {
                                        double tempMin = mmsSpec.getTiltAngleMin();
                                        double tempMax = mmsSpec.getTiltAngleMax();
                                        double tempInterval = mmsSpec.getTiltAngleInterval();
                                        if (Math.Round(tempMin, 3) > Math.Round(tempMax, 3))
                                        {
                                            angleList.Add(tempMin);
                                        }
                                        else if (Math.Round(tempMin, 3) == Math.Round(tempMax, 3))
                                        {
                                            angleList.Add(tempMin);
                                        }
                                        else
                                        {
                                            if (tempInterval > 0)
                                            {
                                                double cur = Math.Round(tempMin, 3);
                                                while (cur <= Math.Round(tempMax, 3))
                                                {
                                                    angleList.Add(cur);
                                                    cur = Math.Round(cur + tempInterval, 3);
                                                }
                                            }
                                            else
                                            {
                                                angleList.Add(tempMin);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        angleList.Add(mmsSpec.getRotatingAngle());
                                    }
                                    for (int ang = 0; ang < angleList.Count; ang++)
                                    {
                                        double curAngle = angleList[ang];
                                        List<double> mmsGapList = new List<double>(projectItem.SelectedMMSGapInfo.getItems());
                                        List<double> tempPitchInfos = new List<double>(projectItem.SelectedPitchInfo.getItems());
                                        if (tempPitchInfos != null && tempPitchInfos.Count > 0)
                                        {
                                            for (int u = 0; u < tempPitchInfos.Count; u++)
                                            {
                                                Case12_PitchInfo? pitchInfo = projectItem.SelectedPitchInfo;
                                                double pitch_length = tempPitchInfos[u];
                                                List<double> dcacRatios = new List<double>(projectItem.SelectedDcAcRatioInfo.getItems());
                                                if (pitchInfo != null && dcacRatios != null && dcacRatios.Count > 0)
                                                {
                                                    for (int v = 0; v < dcacRatios.Count; v++)
                                                    {
                                                        Case13_DCACratioInfo? dcacInfo = projectItem.SelectedDcAcRatioInfo;
                                                        double dcacRatio = dcacRatios[v];
                                                        if (dcacInfo != null)
                                                        {
                                                            List<int> tempMmsGaps = new List<int>();
                                                            for (int g = 0; g < mmsGapList.Count; g++)
                                                            {
                                                                if (isNewModule == true)
                                                                {
                                                                    tempMmsGaps.Add(count);
                                                                }
                                                                Case07_ArrayConfiguration arrayConfiguration = new Case07_ArrayConfiguration();
                                                                arrayConfiguration.setMMSGap(mmsGapList[g]);
                                                                arrayConfiguration.setPitch_Calculated(pitch_length);
                                                                arrayConfiguration.setDCAC_Ratio_Calculated(dcacRatio);
                                                                arrayConfiguration.setGCR(arraySize.getW_Array() / arrayConfiguration.getPitch_Calculated());
                                                                PowerString curPowerString = new PowerString(
                                                                        condition.getTemperature_Min(),
                                                                        condition.getTemperature_Max(),
                                                                        pvModule.getPmax(),
                                                                        pvModule.getVoc(),
                                                                        pvModule.getIsc(),
                                                                        pvModule.getVmpp(),
                                                                        pvModule.getImpp(),
                                                                        pvModule.getTempCoeff_Pmp(),
                                                                        pvModule.getTempCoeff_Voc(),
                                                                        pvModule.getTempCoeff_Isc(),
                                                                        pvModule.getSystemVoltage(),
                                                                        inverter.getNominalACPower_Design(),
                                                                        inverter.getNominalACPower_Appearant(),
                                                                        inverter.getVmpp_Min(),
                                                                        inverter.getVmpp_Max(),
                                                                        inverter.getVdc_Min(),
                                                                        inverter.getVdc_Max(),
                                                                        inverter.getIdc_Max(),
                                                                        inverter.getIsc_Max());
                                                                Case05_StringSize curStringSize = new Case05_StringSize();
                                                                curPowerString.calc_String_Size_Winter(curStringSize);
                                                                curPowerString.calc_String_Size_Summer(curStringSize);
                                                                Case08_PVCase tempPVcase = new Case08_PVCase();
                                                                tempPVcase.setNoStrings(tempPVcase.getNoArrays() * asResult.MMSConfig_No_Of_Strings_Per_Array);
                                                                tempPVcase.setNoModules(tempPVcase.getNoStrings() * asResult.No_Of_Modules_In_Array);
                                                                tempPVcase.setNoTotalPiles(tempPVcase.getNoArrays() * mmsSpec.getnPilesPerArray());
                                                                Case09_PVSyst tempPVsyst = new Case09_PVSyst();
                                                                Case10_Economy tempEconomyAnalysis = new Case10_Economy();
                                                                {
                                                                    ResultItem resItem = new ResultItem();
                                                                    resItem.save01_ModuleSpec(
                                                                            pvModule.getPANfile_Name(), pvModule.getFileName(), pvModule.getPmax(), pvModule.getVoc(), pvModule.getIsc(), pvModule.getVmpp(), pvModule.getImpp(),
                                                                            pvModule.getTempCoeff_Pmp(), pvModule.getTempCoeff_Voc(), pvModule.getTempCoeff_Isc(),
                                                                            pvModule.getModuleQualityLoss(), pvModule.getLID(), pvModule.getAnnualDegradation(), pvModule.getModuleEfficiency(),
                                                                            pvModule.getSystemVoltage(), pvModule.getModuleSize_W(), pvModule.getModuleSize_L(), pvModule.getModuleSize_T(),
                                                                            pvModule.getModuleGap_W(), pvModule.getModuleGap_L());
                                                                    resItem.save02_InverterSpec(
                                                                            inverter.getStrONDfile_Name(), inverter.getFileName(), inverter.getTypeOfInverter(),
                                                                            inverter.getNominalACPower_Design(), inverter.getNominalACPower_Appearant(),
                                                                            inverter.getVmpp_Min(), inverter.getVmpp_Max(), inverter.getVdc_Min(), inverter.getVdc_Max(),
                                                                            inverter.getIdc_Max(), inverter.getIsc_Max(), inverter.getACVoltageRange(), inverter.getInput_per_Inverter());
                                                                    resItem.save03_MMSSpec(
                                                                            mmsSpec.getStrMMSModel(), mmsSpec.getStrMMSType(), mmsSpec.getMaxModuleNum_in_Array(), mmsSpec.getModuleOrientation(),
                                                                            mmsSpec.getStrQty_Array(), mmsSpec.getnRow(), mmsSpec.getnColumn(), itString, mmsSpec.getnPilesPerArray(),
                                                                            mmsSpec.getTiltAngleMin(), mmsSpec.getTiltAngleMax(), mmsSpec.getTiltAngleInterval(), curAngle, mmsSpec.getRotatingAngle(), mmsSpec.getAzimuth(),
                                                                            mmsSpec.getSlopeLimit_NS(), mmsSpec.getSlopeLimit_EW(), mmsSpec.getMotorGap(), mmsSpec.getAdditionalGap());
                                                                    resItem.save04_StringSize(
                                                                            tempStringSize.getNoModules_Series_Min(), tempStringSize.getNoModules_Series_Max(),
                                                                            tempStringSize.getInput_NoModules_Series_Max(),
                                                                            tempStringSize.getVmpp_String_Min(), tempStringSize.getVmpp_String_Max());
                                                                    resItem.save05_ArraySize(arraySize.getW_Array(), arraySize.getL_Array(), arraySize.getH_Array());
                                                                    resItem.save06_ArrayArrangement(
                                                                            arrayConfiguration.getMMSGap(), pitchInfo.getMin(), pitchInfo.getMax(), pitchInfo.getInterval(), arrayConfiguration.getPitch_Calculated(),
                                                                            arrayConfiguration.getGCR(),
                                                                            dcacInfo.getInterval(), arrayConfiguration.getDCAC_Ratio_Calculated()
                                                                            );
                                                                    resItem.save07_PVCaseResult(
                                                                            tempPVcase.getNoArrays(), tempPVcase.getNoStrings(), tempPVcase.getNoModules(),
                                                                            tempPVcase.getPlantDcCapacity(),
                                                                            tempPVcase.getNoInverters(),
                                                                            tempPVcase.getNoCombinerBox(),
                                                                            tempPVcase.getPlantAcCapacity(),
                                                                            tempPVcase.getNoTotalPiles(),
                                                                            tempPVcase.getCivilCutBM(), tempPVcase.getCivilFillBM());
                                                                    resItem.save08_PVSystResult(
                                                                            tempPVsyst.getEnergyGeneration(),
                                                                            tempPVsyst.getSpecificEnergyProduction(),
                                                                            tempPVsyst.getPerformanceRatio());
                                                                    resItem.save09_EconomyResult(
                                                                            tempEconomyAnalysis.getTotalEPCPrice(),
                                                                            tempEconomyAnalysis.getEPCUnitPrice(),
                                                                            tempEconomyAnalysis.getLCOE(),
                                                                            tempEconomyAnalysis.getRankEPC(),
                                                                            tempEconomyAnalysis.getRankLCOE()
                                                                        );
                                                                    resItem.CaseName = $"SIM_{count + 1}";
                                                                    resultList?.Add(resItem);
                                                                    count += 1;
                                                                }
                                                            }
                                                            if (isNewModule == true && MmsGapCount != null)
                                                            {
                                                                MmsGapCount.Add(tempMmsGaps);
                                                            }
                                                            isNewModule = false;
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                            if (StringConfigCount != null)
                            {
                                StringConfigCount.Add(tempStringConfigs);
                            }
                        }
                    }
                }
                String filename2 = System.IO.Path.Combine(RESULT_FOLDER, outputFileName_Guidance);

                try
                {
                    using (StreamWriter writer = new StreamWriter(filename2, false, Encoding.UTF8))
                    {
                        try
                        {
                            if (ModuleCount != null && StringConfigCount != null && MmsGapCount != null)
                            {
                                int totalCount = 0;
                                int sccFrom = 0, sccTo = 0, sccCount = 0;
                                int lastindex = 0, J_index = 0;

                                for (int i = 0; i < ModuleCount.Count - 1; i++)
                                {
                                    if (i == 0)
                                        totalCount = ModuleCount[i + 1] - ModuleCount[i];
                                    writer.Write($"Set#{i + 1}, {ModuleCount[i]}, {ModuleCount[i + 1] - 1}\n");
                                    sccFrom = 0;
                                    sccTo = 0;
                                    sccCount = 0;

                                    if (StringConfigCount[i].Count == 1)
                                    {
                                        sccFrom = StringConfigCount[i][0];
                                        sccTo = ModuleCount[i + 1] - 1;
                                        sccCount = sccTo - sccFrom + 1;
                                        writer.Write($"Original, {sccFrom}, {sccTo}\n");
                                        writer.Write("mmsGap, ");
                                        List<int> tempMmsGaps = MmsGapCount[i];
                                        for (int k = 0; k < tempMmsGaps.Count - 1; k++)
                                        {
                                            writer.Write($"{tempMmsGaps[k]},");
                                        }
                                        writer.Write($"{tempMmsGaps[tempMmsGaps.Count - 1]}\n");
                                    }
                                    else
                                    {
                                        for (int j = 0; j < StringConfigCount[i].Count - 1; j++)
                                        {
                                            sccFrom = StringConfigCount[i][j];
                                            sccTo = StringConfigCount[i][j + 1] - 1;
                                            if (j == 0)
                                            {
                                                sccCount = sccTo - sccFrom + 1;
                                                writer.Write($"Original, {sccFrom}, {sccTo}\n");
                                                writer.Write("mmsGap, ");
                                                List<int> tempMmsGaps = MmsGapCount[i];
                                                for (int k = 0; k < tempMmsGaps.Count - 1; k++)
                                                {
                                                    writer.Write($"{tempMmsGaps[k]},");
                                                }
                                                writer.Write($"{tempMmsGaps[tempMmsGaps.Count - 1]}\n");
                                            }
                                            else
                                            {
                                                writer.Write($"CopyTo#{j}, {sccFrom}, {sccTo}\n");
                                            }
                                        }
                                        J_index = StringConfigCount[i].Count - 1;
                                        sccFrom = StringConfigCount[i][J_index];
                                        sccTo = sccFrom + sccCount - 1;
                                        writer.Write($"CopyTo#{J_index}, {sccFrom}, {sccTo}\n");
                                    }
                                    writer.Write("---------\n");
                                }

                                lastindex = ModuleCount.Count - 1;
                                writer.Write($"Set#{ModuleCount.Count}, {ModuleCount[lastindex]}, {ModuleCount[lastindex] + totalCount - 1}\n");
                                sccFrom = 0;
                                sccTo = 0;

                                if (StringConfigCount[lastindex].Count == 1)
                                {
                                    sccFrom = StringConfigCount[lastindex][0];
                                    sccTo = ModuleCount[lastindex] + totalCount - 1;
                                    writer.Write($"Original, {sccFrom}, {sccTo}\n");
                                    writer.Write("mmsGap, ");
                                    List<int> tempMmsGaps = MmsGapCount[lastindex];
                                    for (int k = 0; k < tempMmsGaps.Count - 1; k++)
                                    {
                                        writer.Write($"{tempMmsGaps[k]},");
                                    }
                                    writer.Write($"{tempMmsGaps[tempMmsGaps.Count - 1]}\n");
                                }
                                else
                                {
                                    for (int j = 0; j < StringConfigCount[lastindex].Count - 1; j++)
                                    {
                                        sccFrom = StringConfigCount[lastindex][j];
                                        sccTo = StringConfigCount[lastindex][j] + sccCount - 1;
                                        if (j == 0)
                                        {
                                            writer.Write($"Original, {sccFrom}, {sccTo}\n");
                                            writer.Write("mmsGap, ");
                                            List<int> tempMmsGaps = MmsGapCount[lastindex];
                                            for (int k = 0; k < tempMmsGaps.Count - 1; k++)
                                            {
                                                writer.Write($"{tempMmsGaps[k]},");
                                            }
                                            writer.Write($"{tempMmsGaps[tempMmsGaps.Count - 1]}\n");
                                        }
                                        else
                                        {
                                            writer.Write($"CopyTo#{j}, {sccFrom}, {sccTo}\n");
                                        }
                                    }
                                    J_index = StringConfigCount[lastindex].Count - 1;
                                    sccFrom = StringConfigCount[lastindex][J_index];
                                    sccTo = sccFrom + sccCount - 1;
                                    writer.Write($"CopyTo#{J_index}, {sccFrom}, {sccTo}\n");
                                }
                                writer.Write("---end---\n");
                            }
                        }
                        catch (IOException ex)
                        {
                            log.Error($"파일 쓰기 중 오류 발생");
                            throw;
                        }
                    }
                }
                catch (IOException ex)
                {
                    log.Error($"IOException in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                    throw new InvalidOperationException("파일을 쓰는 중 I/O 오류가 발생했습니다.", ex);
                }
                catch (UnauthorizedAccessException ex)
                {
                    log.Error($"UnauthorizedAccessException in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                    throw new InvalidOperationException("파일에 접근할 권한이 없습니다.", ex);
                }
                catch (ArgumentException ex)
                {
                    log.Error($"ArgumentException in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                    throw;
                }
                catch (Exception ex)
                {
                    log.Error($"Unexpected error in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                    throw new InvalidOperationException("Guidance 파일을 작성하는 중 알 수 없는 오류가 발생했습니다.", ex);
                }
            }
        }
        public void run4PvCaseInput(Excel.Workbook? wb, Excel.Worksheet? ws, int excelId)
        {
            pvCaseInput = new PVCaseInput();
            if (resultList != null && resultList.Count > 0 && resultDictionary != null && pvCaseInputTemplate != null && pvCaseInput != null)
            {
                for (int i = 0; i < resultList.Count; i++)
                {
                    ResultItem ri = resultList[i];
                    if(ri.MMSType == "Fixed") 
                    {
                        string v26 = "-1.0";
                        double double26;
                        if (resultDictionary.ContainsKey("latitude")) v26 = resultDictionary["latitude"];
                        if (Double.TryParse(v26, out double26))
                        {
                        }
                        else
                        {
                            double26 = -1;
                        }
                        string v27 = "-1.0";
                        double double27;
                        if (resultDictionary.ContainsKey("longitude")) v27 = resultDictionary["longitude"];
                        if (Double.TryParse(v27, out double27))
                        {
                        }
                        else
                        {
                            double27 = -1;
                        }
                        string v42 = "-1.0";
                        double double42;
                        if (resultDictionary.ContainsKey("grClr")) v42 = resultDictionary["grClr"];
                        if (Double.TryParse(v42, out double42))
                        {
                            double42 /= 1000.0;
                        }
                        else
                        {
                            double42 = -1;
                        }
                        pvCaseInput.makeItem_Fixed(
                            i+1,
                            pvCaseInputTemplate.RestrictionZoneLayer, 
                            pvCaseInputTemplate.DistanceUnit,
                            pvCaseInputTemplate.SlopeUnit,
                            pvCaseInputTemplate.TopographicLayout,
                            pvCaseInputTemplate.Terrain,
                            pvCaseInputTemplate.SlopeStartValue,
                            pvCaseInputTemplate.SlopeEndValue,
                            pvCaseInputTemplate.RowCount,
                            pvCaseInputTemplate.SlopeDirection,
                            ri.StrModuleName,
                            ri.ModuleSize_L,
                            ri.ModuleSize_W,
                            pvCaseInputTemplate.Thickness,
                            ri.Pmax,
                            ri.MMSType,
                            ri.ModuleOrientation,
                            (int)ri.Rows,
                            (int)ri.Columns,
                            ri.CurAngle,
                            ri.ModuleGap_W,
                            ri.ModuleGap_L,
                            ri.numberOfPilesPerArray,
                            pvCaseInputTemplate.FixedItem.PoleDistributionType,
                            pvCaseInputTemplate.FixedItem.PolesPerGroup,
                            pvCaseInputTemplate.FramePlacementOrder,
                            double26,
                            double27,
                            pvCaseInputTemplate.FixedItem.ShadeLimit,
                            pvCaseInputTemplate.FixedItem.ShadeLimitAngle,
                            pvCaseInputTemplate.FixedItem.FixedDistance,
                            pvCaseInputTemplate.FixedItem.Corridors,
                            pvCaseInputTemplate.CorridorPatternRows,
                            pvCaseInputTemplate.CorridorPatternColumns,
                            pvCaseInputTemplate.CorridorGapsVertical,
                            pvCaseInputTemplate.CorridorGapsHorizontal,
                            pvCaseInputTemplate.FixedItem.SecondGap,
                            pvCaseInputTemplate.CorridorLines,
                            ri.MMS_Gap,
                            ri.Azimuth,
                            pvCaseInputTemplate.FixedItem.FrameOrientation,
                            pvCaseInputTemplate.AlignedRows,
                            double42,
                            pvCaseInputTemplate.FixedItem.ReferenceHeightHighestPoint,
                            ri.Pitch_Min,
                            ri.Pitch_Max,
                            ri.Pitch_Inverval,
                            ri.TiltAngle_Min,
                            ri.TiltAngle_Max,
                            ri.TiltAngle_Interval,
                            pvCaseInputTemplate.FixedItem.SlopeLimit,
                            pvCaseInputTemplate.PoleLengthRangeLowerLimit,
                            pvCaseInputTemplate.PoleLengthRangeUpperLimit,
                            ri.ArraySize_L
                            );
                    }
                    else 
                    {
                        string v53 = "-1.0";
                        double double53;
                        if (resultDictionary.ContainsKey("grClr")) v53 = resultDictionary["grClr"];
                        if (Double.TryParse(v53, out double53))
                        {
                            double53 /= 1000.0;
                        }
                        else
                        {
                            double53 = -1;
                        }
                        pvCaseInput.makeItem_SAT(
                            i + 1,
                            pvCaseInputTemplate.RestrictionZoneLayer,
                            pvCaseInputTemplate.DistanceUnit,
                            pvCaseInputTemplate.SlopeUnit,
                            pvCaseInputTemplate.TopographicLayout,
                            pvCaseInputTemplate.Terrain,
                            pvCaseInputTemplate.SlopeStartValue,
                            pvCaseInputTemplate.SlopeEndValue,
                            pvCaseInputTemplate.RowCount,
                            pvCaseInputTemplate.SlopeDirection,
                            ri.StrModuleName,
                            ri.ModuleSize_L,
                            ri.ModuleSize_W,
                            pvCaseInputTemplate.Thickness,
                            ri.Pmax,
                            ri.MMSType,
                            ri.ModuleOrientation,
                            pvCaseInputTemplate.SATItem.TypeOfTracker,
                            pvCaseInputTemplate.SATItem.DualRowTracker,
                            pvCaseInputTemplate.SATItem.MaximumNorthSouthSlope_b,
                            pvCaseInputTemplate.SATItem.MaximumEastWestSlope_y,
                            pvCaseInputTemplate.SATItem.MaximumAllowedAnglesBetweenSectionParts,
                            (int)ri.Rows,
                            (int)ri.Columns,
                            ri.RotatingAngle,
                            ri.ModuleGap_W,
                            ri.ModuleGap_L,
                            true,
                            ri.MotorGap,
                            pvCaseInputTemplate.SATItem.NumberOfJointGaps,
                            ri.AdditionalGap,
                            pvCaseInputTemplate.SATItem.FramePreset_grp1,
                            pvCaseInputTemplate.SATItem.FramePreset_grp2,
                            pvCaseInputTemplate.SATItem.FramePreset_grp3,
                            pvCaseInputTemplate.SATItem.FramePreset_grp4,
                            pvCaseInputTemplate.SATItem.OverhangLeft,
                            pvCaseInputTemplate.SATItem.OverhangRight,
                            ri.numberOfPilesPerArray,
                            pvCaseInputTemplate.SATItem.EqualMargins,
                            pvCaseInputTemplate.SATItem.MirrorFromMiddle,
                            pvCaseInputTemplate.SATItem.PlacementSetup,
                            pvCaseInputTemplate.SATItem.PresetLibrary,
                            pvCaseInputTemplate.FramePlacementOrder,
                            ri.Pitch_Calculated,
                            ri.MMS_Gap,
                            pvCaseInputTemplate.AlignedRows,
                            pvCaseInputTemplate.SATItem.AllignByMotor,
                            pvCaseInputTemplate.SATItem.TrackerCorridors,
                            pvCaseInputTemplate.CorridorPatternRows,
                            pvCaseInputTemplate.CorridorPatternColumns,
                            pvCaseInputTemplate.CorridorGapsVertical,
                            pvCaseInputTemplate.CorridorGapsHorizontal,
                            pvCaseInputTemplate.SATItem.SecondGap_Vertical,
                            pvCaseInputTemplate.CorridorLines,
                            double53,
                            ri.Pitch_Min,
                            ri.Pitch_Max,
                            ri.Pitch_Inverval,
                            pvCaseInputTemplate.SATItem.Slopelimit_North,
                            pvCaseInputTemplate.SATItem.Slopelimit_South,
                            pvCaseInputTemplate.PoleLengthRangeLowerLimit,
                            pvCaseInputTemplate.PoleLengthRangeUpperLimit,
                            ri.Pitch_Min,
                            ri.ArraySize_L
                        );
                    }
                }
                {
                    make_PVCase_InputFile(wb, ref ws, excelId);
                }
            }
        }
        public void run4PvSystInput(Excel.Workbook? wb, Excel.Worksheet? ws, int excelId)
        {
            pvSystInput = new PVSystInput();
            if (resultList != null && resultList.Count > 0 && resultDictionary != null && pvSystInput != null)
            {
                for (int i = 0; i < resultList.Count; i++)
                {
                    ResultItem ri = resultList[i];
                    if (ri.MMSType == "Fixed") 
                    {
                        string v12 = "";
                        if (resultDictionary.ContainsKey("prjDesc")) v12 = resultDictionary["prjDesc"];
                        v12 += $"_SIM_{(i + 1)}";
                        pvSystInput.makeItem_Fixed(
                            i + 1,
                            ri.CurAngle,
                            ri.Azimuth,
                            ri.ArraySize_W,
                            ri.Pitch_Calculated,
                            ri.ModuleModel,
                            (int)ri.Input_NoModules_Series_Max,
                            (int)ri.StringNumber,
                            ri.InverterModel,
                            (int)ri.NoInverters,
                            ri.Module_QualityLoss,
                            ri.LID,
                            v12
                            );
                    }
                    else 
                    {
                        string v12 = "";
                        if (resultDictionary.ContainsKey("prjDesc")) v12 = resultDictionary["prjDesc"];
                        v12 += $"_SIM_{(i + 1)}";
                        pvSystInput.makeItem_SAT(
                            i + 1,
                            ri.ArraySize_W,
                            ri.Pitch_Calculated,
                            -ri.RotatingAngle,
                            ri.RotatingAngle,
                            ri.ModuleModel,
                            (int)ri.Input_NoModules_Series_Max,
                            (int)ri.StringNumber,
                            ri.InverterModel,
                            (int)ri.NoInverters,
                            ri.Module_QualityLoss,
                            ri.LID,
                            v12
                            );
                    }
                }
                {
                    make_PVSyst_InputFile(wb, ref ws, excelId);
                }
            }
        }
        public List<Case05_StringSize> calcString()
        {
            List<Case05_StringSize> tempStringSizingList = new List<Case05_StringSize>();
            Case01_Condition? condition = case01_condition as Case01_Condition;
            if (condition != null && case02_pvModules != null && case02_pvModules.Count > 0)
            {
                for (int i = 0; i < case02_pvModules.Count; i++)
                {
                    Case02_PVModule? pvModule = case02_pvModules[i] as Case02_PVModule;
                    if (pvModule != null && case03_inverters != null && case03_inverters.Count > 0)
                    {
                        for (int j = 0; j < case03_inverters.Count; j++)
                        {
                            Case03_Inverter? inverter = case03_inverters[j] as Case03_Inverter;
                            if (inverter != null)
                            {
                                PowerString powerString = new PowerString(
                                        condition.getTemperature_Min(),
                                        condition.getTemperature_Max(),
                                        pvModule.getPmax(),
                                        pvModule.getVoc(),
                                        pvModule.getIsc(),
                                        pvModule.getVmpp(),
                                        pvModule.getImpp(),
                                        pvModule.getTempCoeff_Pmp(),
                                        pvModule.getTempCoeff_Voc(),
                                        pvModule.getTempCoeff_Isc(),
                                        pvModule.getSystemVoltage(),
                                        inverter.getNominalACPower_Design(),
                                        inverter.getNominalACPower_Appearant(),
                                        inverter.getVmpp_Min(),
                                        inverter.getVmpp_Max(),
                                        inverter.getVdc_Min(),
                                        inverter.getVdc_Max(),
                                        inverter.getIdc_Max(),
                                        inverter.getIsc_Max());
                                Case05_StringSize tempStringSize = new Case05_StringSize();
                                tempStringSize.setPVModule_ModelName(pvModule.getStrModelName());
                                tempStringSize.setInverter_ModelName(inverter.getStrInverterModel());
                                powerString.calc_String_Size_Winter(tempStringSize); 
                                powerString.calc_String_Size_Summer(tempStringSize); 
                                tempStringSizingList.Add(tempStringSize);
                            }
                        }
                    }
                }
            }
            return tempStringSizingList;
        }
        public List<ArraySizingResult> calcArray(List<int> inputMaxModulesList)
        {
            List<ArraySizingResult> result = new List<ArraySizingResult>();
            Case01_Condition? condition = case01_condition as Case01_Condition;
            if (condition != null && case02_pvModules != null && case02_pvModules.Count > 0)
            {
                for (int i = 0; i < case02_pvModules.Count; i++)
                {
                    Case02_PVModule? pvModule = case02_pvModules[i] as Case02_PVModule;
                    if (pvModule != null && case03_inverters != null && case03_inverters.Count > 0)
                    {
                        for (int j = 0; j < case03_inverters.Count; j++)
                        {
                            Case03_Inverter? inverter = case03_inverters[j] as Case03_Inverter;
                            if (inverter != null && case04_mmsSpecs != null && case04_mmsSpecs.Count > 0)
                            {
                                for (int k = 0; k < case04_mmsSpecs.Count; k++)
                                {
                                    Case04_MMSSpec? mmsSpec = case04_mmsSpecs[k] as Case04_MMSSpec;
                                    if (mmsSpec != null && case11_MMS_config != null)
                                    {
                                        List<string>? tempMMSConfigs = case11_MMS_config != null
                                            ? new List<string>(case11_MMS_config.getItems())
                                            : null;
                                        if (tempMMSConfigs != null && tempMMSConfigs.Count > 0)
                                        {
                                            for (int z = 0; z < tempMMSConfigs.Count; z++)
                                            {
                                                String itString = tempMMSConfigs[z];
                                                if (itString != null && itString != "")
                                                {
                                                    PowerString powerString = new PowerString(
                                                            condition.getTemperature_Min(),
                                                            condition.getTemperature_Max(),
                                                            pvModule.getPmax(),
                                                            pvModule.getVoc(),
                                                            pvModule.getIsc(),
                                                            pvModule.getVmpp(),
                                                            pvModule.getImpp(),
                                                            pvModule.getTempCoeff_Pmp(),
                                                            pvModule.getTempCoeff_Voc(),
                                                            pvModule.getTempCoeff_Isc(),
                                                            pvModule.getSystemVoltage(),
                                                            inverter.getNominalACPower_Design(),
                                                            inverter.getNominalACPower_Appearant(),
                                                            inverter.getVmpp_Min(),
                                                            inverter.getVmpp_Max(),
                                                            inverter.getVdc_Min(),
                                                            inverter.getVdc_Max(),
                                                            inverter.getIdc_Max(),
                                                            inverter.getIsc_Max());
                                                    Case05_StringSize tempStringSize = new Case05_StringSize();
                                                    powerString.calc_String_Size_Winter(tempStringSize); 
                                                    powerString.calc_String_Size_Summer(tempStringSize); 
                                                    List<String> itemsOfString = new List<String>(); 
                                                    itemsOfString.Add(itString);
                                                    PowerArrayManager arrayManager = new PowerArrayManager(itemsOfString, tempStringSize.getNoModules_Series_Max(), pvModule, mmsSpec, condition);
                                                    PowerArrayItem paItem = arrayManager.getPowerArrayItem_First(); 
                                                    paItem.showInfo();
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            return result;
        }
        public void makeResultFile(Excel.Workbook? wb, Excel.Worksheet? ws, int excelId)
        {
            String filename = System.IO.Path.Combine(RESULT_FOLDER, outputFileName);

            try
            {
                using (StreamWriter writer = new StreamWriter(filename, false, Encoding.Unicode))
                {
                    try
                    {
                        if (resultList != null && resultList.Count > 0)
                        {
                            string[][] excelData = new string[10 + 2 + resultList.Count][];
                            int lineNumber = 0;
                            string tempstring = "";

                            if (resultDictionary.ContainsKey("prjDesc"))
                            {
                                tempstring = "PJT Description," + resultDictionary["prjDesc"];
                                writer.Write(tempstring + "\n");
                                excelData[lineNumber++] = tempstring.Split(",");
                            }
                            if (resultDictionary.ContainsKey("region"))
                            {
                                tempstring = "Region," + resultDictionary["region"];
                                writer.Write(tempstring + "\n");
                                excelData[lineNumber++] = tempstring.Split(",");
                            }
                            if (resultDictionary.ContainsKey("longitude"))
                            {
                                tempstring = "Longitude," + resultDictionary["longitude"];
                                writer.Write(tempstring + "\n");
                                excelData[lineNumber++] = tempstring.Split(",");
                            }
                            if (resultDictionary.ContainsKey("latitude"))
                            {
                                tempstring = "Latitude," + resultDictionary["latitude"];
                                writer.Write(tempstring + "\n");
                                excelData[lineNumber++] = tempstring.Split(",");
                            }
                            if (resultDictionary.ContainsKey("tempMinMax"))
                            {
                                tempstring = "PJT Temp. Min/Max," + resultDictionary["tempMinMax"] + ",˚C";
                                writer.Write(tempstring + "\n");
                                excelData[lineNumber++] = tempstring.Split(",");
                            }
                            if (resultDictionary.ContainsKey("dcMinMax"))
                            {
                                tempstring = "PJT DC capa. Min/Max," + resultDictionary["dcMinMax"] + ",MWp";
                                writer.Write(tempstring + "\n");
                                excelData[lineNumber++] = tempstring.Split(",");
                            }
                            if (resultDictionary.ContainsKey("acMinMax"))
                            {
                                tempstring = "PJT AC capa. Min/Max," + resultDictionary["acMinMax"] + ",MVA";
                                writer.Write(tempstring + "\n");
                                excelData[lineNumber++] = tempstring.Split(",");
                            }
                            if (resultDictionary.ContainsKey("windSpeed"))
                            {
                                tempstring = "Wind Speed," + resultDictionary["windSpeed"] + ",m/s";
                                writer.Write(tempstring + "\n");
                                excelData[lineNumber++] = tempstring.Split(",");
                            }
                            if (resultDictionary.ContainsKey("grClr"))
                            {
                                tempstring = "Ground Clearance," + resultDictionary["grClr"] + ",mm";
                                writer.Write(tempstring + "\n");
                                excelData[lineNumber++] = tempstring.Split(",");
                            }
                            if (resultDictionary.ContainsKey("albedo"))
                            {
                                tempstring = "Albedo," + resultDictionary["albedo"];
                                writer.Write(tempstring + "\n");
                                excelData[lineNumber++] = tempstring.Split(",");
                            }

                            int maxCount = 0;
                            String line01_moduleSpec = "Case,Module Model,Mod. Description,Pmax,Voc,Isc,Vmpp,Impp,Temp. Coeff of Pmp,Temp. Coeff of Voc,Temp. Coeff of Isc,Module Quality Loss,LID,Annual Degradation,Efficiency,System Voltage,Module Size(W),Module Size(L),Module Size(T),Module Gap(W),Module Gap(L),";
                            String line02_inverterSpec = "Inverter Model,Inv. Description,Type of Inverter,Nominal AC Power (@ DT),Nominal AC Power (Max.),Vmpp Range Min.,Vmpp Range Max.,Input Vdc Min.,Input Vdc Max.,Input Idc Max.,Isc Max.,AC Voltage Range,No. of independent MPP Input,";
                            String line03_mmsSpec = "MMS Model,MMS Type,Max. Module in Array,Module Orientation,String Q'ty of Array,Rows,Columns,Selected Configuration,No. of Piles/array (Avg.),Angle Min.,Angle Max.,Angle Interval,Angle Calculated,Azimuth,Slope Limit(N-S),Slope Limit(E-W),MotorGap,Additional Gap,";
                            String line04_stringSize = "Mod. In Series (Min.),Mod. In Series (Max.),Selected Mod. In Series,Min. String Vmpp,Max. String Voc,";
                            String line05_arraySize = "Array Size(W),Array Size(L),Array Size(H),";
                            String line06_arrangementCondition = "MMS Gap,Pitch Min.,Pitch Max.,Pitch Inverval,Pitch Calculated,GCR,DC/AC Ratio Interval,DC/AC Ratio Calculated,";
                            String line07_PVcaseResult = "Array Q'ty,String Q'ty,Module Q'ty," +
                                "Plant DC Capacity,Inverter Q'ty,Combiner Box Q'ty,Plant AC Capacity," +
                                "Total Pile Q'ty,Civil Cut BM,Civil Fill BM,";
                            String line08_PVsystResult = "Energy Generation,Specific Energy Production,Performance Ratio,";
                            String line09_economyAnalysis = "Total EPC Price,EPC Unit Price,LCOE,Rank_EPC,Rank_LCOE";

                            tempstring = line01_moduleSpec + line02_inverterSpec + line03_mmsSpec + line04_stringSize + line05_arraySize + line06_arrangementCondition + line07_PVcaseResult + line08_PVsystResult + line09_economyAnalysis;
                            writer.WriteLine(tempstring);
                            excelData[lineNumber] = tempstring.Split(",");
                            if (maxCount < excelData[lineNumber].Length) maxCount = excelData[lineNumber].Length;
                            lineNumber++;

                            String line01_moduleSpec_unit = "Unit,-,-,Wp,V,A,V,A,%/˚C,%/˚C,%/˚C,%,%,%,%,V,m,m,m,m,m,";
                            String line02_inverterSpec_unit = "-,-,-,kVA,kVA,V,V,A,V,A,A,,,";
                            String line03_mmsSpec_unit = ",,,,,,,,,˚,˚,˚,˚,˚,%,%,m,m,";
                            String line04_stringSize_unit = ",,,V,V,";
                            String line05_arraySize_unit = "m,m,m,";
                            String line06_arrangementCondition_unit = "m,m,m,m,m,%,,,";
                            String line07_PVcaseResult_unit = "ea,ea,ea,kWp,ea,ea,kVA,ea,㎥,㎥,";
                            String line08_PVsystResult_unit = "MWh/year,kWh/kWp/year,,";
                            String line09_economyAnalysis_unit = "MUSD,USD/kWp,USD/kWh,,,end";

                            tempstring = line01_moduleSpec_unit + line02_inverterSpec_unit + line03_mmsSpec_unit + line04_stringSize_unit + line05_arraySize_unit + line06_arrangementCondition_unit + line07_PVcaseResult_unit + line08_PVsystResult_unit + line09_economyAnalysis_unit;
                            writer.WriteLine(tempstring);
                            excelData[lineNumber] = tempstring.Split(",");
                            if (maxCount < excelData[lineNumber].Length) maxCount = excelData[lineNumber].Length;
                            lineNumber++;

                            for (int i = 0; i < resultList.Count; i++)
                            {
                                ResultItem ri = resultList[i];
                                tempstring =
                                    ri.CaseName + "," + ri.getString01_ModuleSpec() + "," +
                                    ri.getString02_InverterSpec() + "," +
                                    ri.getString03_MMSSpec() + "," +
                                    ri.getString04_StringSize() + "," +
                                    ri.getString05_ArraySize() + "," +
                                    ri.getString06_ArrayArrangement() + "," +
                                    ri.getString07_PVCaseResult() + "," +
                                    ri.getString08_PVSystResult() + "," +
                                    ri.getString09_EconomyResult();
                                writer.WriteLine(tempstring);
                                excelData[lineNumber] = tempstring.Split(",");
                                if (maxCount < excelData[lineNumber].Length) maxCount = excelData[lineNumber].Length;
                                lineNumber++;
                            }

                            if (wb != null && excelId > 0)
                            {
                                if (excelId - 1 > 0 && wb.Worksheets.Count < excelId)
                                {
                                    wb.Worksheets.Add(After: wb.Worksheets[excelId - 1]);
                                }
                                ws = Save2WorkSheet(wb, excelData, excelId, maxCount, "summary");
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"파일 처리 중 오류 발생: {ex.Message}");
                        throw;
                    }
                }
            }
            catch (UnauthorizedAccessException ex)
            {
                Console.WriteLine($"파일 접근 권한 오류: {ex.Message}");
                throw;
            }
            catch (DirectoryNotFoundException ex)
            {
                Console.WriteLine($"디렉토리를 찾을 수 없음: {ex.Message}");
                throw;
            }
            catch (IOException ex)
            {
                Console.WriteLine($"파일 I/O 오류: {ex.Message}");
                throw;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"파일 생성 중 오류 발생: {ex.Message}");
                throw;
            }
        }
        private Excel.Worksheet? Save2WorkSheet(Excel.Workbook wb, string[][] targetData, int index, int maxCount, string targetWorksheetName)
        {
            Excel.Worksheet? ws = wb.Worksheets.get_Item(index) as Excel.Worksheet;
            if (ws != null)
            {
                ws.Name = targetWorksheetName ;
                int row = targetData.GetLength(0);
                int column = maxCount;
                object[,] data = new object[row, column];
                for (int r = 0; r < row; r++)
                {
                    int minVal = (int)Math.Min(targetData[r].Length, column);
                    for (int c = 0; c < minVal; c++)
                    {
                        data[r, c] = targetData[r][c];
                    }
                }
                Excel.Range rng = ws.get_Range("A1", Missing.Value);
                rng = rng.get_Resize(row, column);
                rng.set_Value(Missing.Value, data);
            }
            return ws;
        }
        public void make_PVCase_InputFile(Excel.Workbook? wb, ref Excel.Worksheet? ws, int excelId)
        {
            String filename = System.IO.Path.Combine(RESULT_FOLDER, outputFileName_PVCase);
            using (StreamWriter writer = new StreamWriter(filename, false, Encoding.Unicode))
            {
                if (pvCaseInput != null && pvCaseInput.Items != null && pvCaseInput.Items.Count > 0)
                {
                    string[][] excelData = new string[pvCaseInput.Items.Count][];
                    int lineNumber = 0;
                    string tempstring = "";
                    int maxCount = 0;
                    for (int i = 0; i < pvCaseInput.Items.Count; i++)
                    {
                        tempstring = pvCaseInput.Items[i].ToString();
                        writer.WriteLine(tempstring);
                        excelData[lineNumber] = tempstring.Split(",");
                        if (maxCount < excelData[lineNumber].Length) maxCount = excelData[lineNumber].Length;
                        lineNumber++;
                    }
                    if (wb != null && excelId > 0)
                    {
                        try
                        {
                            while (wb.Worksheets.Count < excelId)
                            {
                                wb.Worksheets.Add(After: wb.Worksheets[wb.Worksheets.Count]);
                            }

                            ws = Save2WorkSheet(wb, excelData, excelId, maxCount, "pvcase");
                        }
                        catch (Exception)
                        {
                            throw;
                        }
                    }
                }
            }
        }
        public void make_PVSyst_InputFile(Excel.Workbook? wb, ref Excel.Worksheet? ws, int excelId)
        {
            String filename = System.IO.Path.Combine(RESULT_FOLDER, outputFileName_PVSyst);
            try
            {
                using (StreamWriter writer = new StreamWriter(filename, false, Encoding.Unicode))
                {
                    if (pvSystInput != null && pvSystInput.Items != null && pvSystInput.Items.Count > 0)
                    {
                        string[][] excelData = new string[pvSystInput.Items.Count][];
                        int lineNumber = 0;
                        string tempstring = "";
                        int maxCount = 0;
                        for (int i = 0; i < pvSystInput.Items.Count; i++)
                        {
                            tempstring = pvSystInput.Items[i].ToString();
                            writer.WriteLine(tempstring);
                            excelData[lineNumber] = tempstring.Split(",");
                            if (maxCount < excelData[lineNumber].Length) maxCount = excelData[lineNumber].Length;
                            lineNumber++;
                        }
                        if (wb != null && excelId > 0)
                        {
                            if (excelId - 1 > 0 && wb.Worksheets.Count < excelId)
                            {
                                wb.Worksheets.Add(After: wb.Worksheets[excelId-1]);
                            }
                            ws = Save2WorkSheet(wb, excelData, excelId, maxCount, "pvsyst");
                        }
                    }
                }
            }
            catch (IOException ex)
            {
                log.Error($"IOException in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("파일을 쓰는 중 I/O 오류가 발생했습니다.", ex);
            }
            catch (UnauthorizedAccessException ex)
            {
                log.Error($"UnauthorizedAccessException in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("파일에 접근할 권한이 없습니다.", ex);
            }
            catch (ArgumentException ex)
            {
                log.Error($"ArgumentException in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw;
            }
            catch (Exception ex)
            {
                log.Error($"Unexpected error in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("Guidance 파일을 작성하는 중 알 수 없는 오류가 발생했습니다.", ex);
            }
        }
        public void readEnvironment(int indexOfCases, String folderName, String fName)
        {
            String filename = System.IO.Path.Combine(FILE_PATH + folderName, fName);
            readCaseFile(indexOfCases, filename, case01_condition);
        }
        public void readPV_Module(int indexOfCases, String folderName, List<String> fileListOfPVsetting)
        {
            for(int i=0;i<fileListOfPVsetting.Count;i++) {
                String filename = System.IO.Path.Combine(FILE_PATH + folderName, fileListOfPVsetting[i]);
                CaseBase temp = new Case02_PVModule();
                case02_pvModules?.Add(temp);
                readCaseFile(indexOfCases, filename, temp);
                readPanFile(FILE_PATH + "02_PVmodules", ((Case02_PVModule) temp).getPANfile_Name(), ((Case02_PVModule) temp)); 
            }
        }
        public void readInverter_Module(int indexOfCases, String folderName, List<String> fileListOfInverterSetting)
        {
            for(int i=0; i<fileListOfInverterSetting.Count; i++) {
                String filename = System.IO.Path.Combine(FILE_PATH + folderName, fileListOfInverterSetting[i]);
                CaseBase temp = new Case03_Inverter();
                case03_inverters?.Add(temp);
                readCaseFile(indexOfCases, filename, temp);
                readOndFile(FILE_PATH + "03_Inverters", ((Case03_Inverter)temp).getStrONDfile_Name(), ((Case03_Inverter)temp));
            }
        }
        public void readMMS_Module(int indexOfCases, String folderName, List<String> fileList_MMS)
        {
            for(int i=0; i<fileList_MMS.Count; i++) {
                String filename = System.IO.Path.Combine(FILE_PATH + folderName, fileList_MMS[i]);
                CaseBase temp = new Case04_MMSSpec();
                case04_mmsSpecs?.Add(temp);
                readCaseFile(indexOfCases, filename, temp);
            }
        }
        public void readMMS_Config(String folderName, String fName)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(folderName) || string.IsNullOrWhiteSpace(fName) || string.IsNullOrWhiteSpace(FILE_PATH))
                {
                    log.Error("folderName, fName, or FILE_PATH is empty or null.");
                    throw new ArgumentException("폴더 이름, 파일 이름, 또는 파일 경로가 유효하지 않습니다.");
                }
                if (case11_MMS_config == null)
                {
                    log.Error("case11_MMS_config is null.");
                    throw new ArgumentNullException(nameof(case11_MMS_config), "MMS 설정 객체가 null입니다.");
                }

                fName = Path.Combine(FILE_PATH + folderName, fName);

                if (File.Exists(fName))
                {
                    // File.ReadAllLines를 사용하여 리소스 관리 자동화
                    string[] lines = File.ReadAllLines(fName, Encoding.UTF8);

                    List<string> ret = new List<string>();
                    foreach (string line in lines)
                    {
                        string tempLine = line.Replace(" ", "").ToLower();
                        ret.Add(tempLine);
                    }

                    Case11_MMS_Config? temp = case11_MMS_config as Case11_MMS_Config;
                    temp?.setItems(ret);
                }
                else
                {
                    log.Warn($"파일이 존재하지 않습니다: {fName}");
                }
            }
            catch (IOException ex)
            {
                log.Error($"IOException in readMMS_Config: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("파일을 읽는 중 I/O 오류가 발생했습니다.", ex);
            }
            catch (UnauthorizedAccessException ex)
            {
                log.Error($"UnauthorizedAccessException in readMMS_Config: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("파일에 접근할 권한이 없습니다.", ex);
            }
            catch (ArgumentException ex)
            {
                log.Error($"ArgumentException in readMMS_Config: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw;
            }
            catch (Exception ex)
            {
                log.Error($"Unexpected error in readMMS_Config: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("MMS 설정 파일을 읽는 중 알 수 없는 오류가 발생했습니다.", ex);
            }
        }
        public List<string> replaceMMS_Config(List<string> configItems)
        {
            List<string> newItems = new List<string>();
            for (int i = 0; i < configItems.Count; i++)
            {
                string tempLine = configItems[i].Replace(" ", "").ToLower();
                newItems.Add(tempLine);
            }
            return newItems;
        }
        public void readArrayArrangement(int indexOfCases, String folderName, String fName)
        {
            String filename = System.IO.Path.Combine(FILE_PATH + folderName, fName);
            readCaseFile(indexOfCases, filename, case07_arrayConfiguration);
        }
        public void readCaseFile(int indexOfCases, String fName, CaseBase? caseObj)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(fName))
                {
                    log.Error("fName is empty or null.");
                    throw new ArgumentException("파일 이름이 유효하지 않습니다.");
                }

                if (caseObj == null)
                {
                    log.Warn("caseObj is null; no data will be processed.");
                }

                if (File.Exists(fName))
                {
                    try
                    {
                        using (StreamReader reader = new StreamReader(fName, System.Text.Encoding.UTF8))
                        {
                            try
                            {
                                string? line;
                                while ((line = reader.ReadLine()) != null)
                                {
                                    string trimmedLine = line.Trim();

                                    if (string.IsNullOrWhiteSpace(trimmedLine))
                                        continue;

                                    string[] arr = trimmedLine.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);

                                    if (caseObj != null && arr.Length >= 2)
                                    {
                                        caseObj.fillVariables(indexOfCases, arr[0], arr[1]);
                                    }
                                    else if (caseObj != null && arr.Length < 2)
                                    {
                                        log.Warn($"Invalid line format in file {fName}: {trimmedLine}. At least two columns expected.");
                                    }
                                }
                            }
                            catch (Exception ex)
                            {
                                log.Error($"Error reading file content: {ex.Message}");
                                throw new InvalidOperationException("파일 내용을 읽는 중 오류가 발생했습니다.", ex);
                            }
                        }
                    }
                    catch (FileNotFoundException)
                    {
                        log.Error($"File not found");
                        throw new FileNotFoundException($"파일을 찾을 수 없습니다.");
                    }
                    catch (DirectoryNotFoundException)
                    {
                        log.Error($"Directory not found for file");
                        throw new DirectoryNotFoundException($"파일의 디렉토리를 찾을 수 없습니다.");
                    }
                    catch (IOException)
                    {
                        log.Error($"IOException in readCaseFile");
                        throw new InvalidOperationException("파일을 읽는 중 I/O 오류가 발생했습니다.");
                    }
                    catch (UnauthorizedAccessException)
                    {
                        log.Error($"UnauthorizedAccessException in readCaseFile");
                        throw new InvalidOperationException("파일에 접근할 권한이 없습니다.");
                    }
                    catch (Exception)
                    {
                        log.Error($"Unexpected error opening file");
                        throw new InvalidOperationException("파일을 여는 중 알 수 없는 오류가 발생했습니다.");
                    }
                }
            }
            catch (IOException ex)
            {
                log.Error($"IOException in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("파일을 쓰는 중 I/O 오류가 발생했습니다.", ex);
            }
            catch (UnauthorizedAccessException ex)
            {
                log.Error($"UnauthorizedAccessException in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("파일에 접근할 권한이 없습니다.", ex);
            }
            catch (ArgumentException ex)
            {
                log.Error($"ArgumentException in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw;
            }
            catch (Exception ex)
            {
                log.Error($"Unexpected error in WriteGuidanceFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("Guidance 파일을 작성하는 중 알 수 없는 오류가 발생했습니다.", ex);
            }
        }
        public void readPanFile(string folderName, string fName, Case02_PVModule pvmodule)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(folderName) || string.IsNullOrWhiteSpace(fName))
                {
                    log.Error("folderName or fName is empty or null.");
                    throw new ArgumentException("폴더 이름 또는 파일 이름이 유효하지 않습니다.");
                }
                if (pvmodule == null)
                {
                    log.Error("pvmodule is null.");
                    throw new ArgumentNullException(nameof(pvmodule), "PV 모듈 객체가 null입니다.");
                }

                fName = System.IO.Path.Combine(folderName, fName);
                if (File.Exists(fName))
                {
                    string[] lines = File.ReadAllLines(fName, System.Text.Encoding.UTF8);

                    foreach (string line in lines)
                    {
                        string trimmedLine = line.Trim();
                        string[] arr = trimmedLine.Split(new char[] { '=' }, StringSplitOptions.RemoveEmptyEntries);
                        if (arr.Length == 2)
                        {
                            string key = arr[0].Trim();
                            string value = arr[1].Trim();
                            try
                            {
                                switch (key)
                                {
                                    case "Model":
                                        pvmodule.setStrModelName(value);
                                        break;
                                    case "Width":
                                        pvmodule.setModuleSize_W(Double.Parse(value));
                                        break;
                                    case "Height":
                                        pvmodule.setModuleSize_L(Double.Parse(value));
                                        break;
                                    case "PNom":
                                        pvmodule.setPmax(Double.Parse(value));
                                        break;
                                    case "Isc":
                                        pvmodule.setIsc(Double.Parse(value));
                                        break;
                                    case "Voc":
                                        pvmodule.setVoc(Double.Parse(value));
                                        break;
                                    case "Imp":
                                        pvmodule.setImpp(Double.Parse(value));
                                        break;
                                    case "Vmp":
                                        pvmodule.setVmpp(Double.Parse(value));
                                        break;
                                    case "VMaxIEC":
                                        pvmodule.setSystemVoltage(Double.Parse(value));
                                        break;
                                    default:
                                        log.Warn($"Unknown key in file {fName}: {key}={value}");
                                        break;
                                }
                            }
                            catch (FormatException ex)
                            {
                                log.Warn($"Invalid number format for key {key} in file {fName}: {value}", ex);
                            }
                            catch (OverflowException ex)
                            {
                                log.Warn($"Value overflow for key {key} in file {fName}: {value}", ex);
                            }
                        }
                        else
                        {
                            log.Warn($"Invalid line format in file {fName}: {trimmedLine}");
                        }
                    }
                }
                else
                {
                    log.Warn($"파일이 존재하지 않습니다: {fName}");
                }
            }
            catch (IOException ex)
            {
                log.Error($"IOException in readPanFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("파일을 읽는 중 I/O 오류가 발생했습니다.", ex);
            }
            catch (UnauthorizedAccessException ex)
            {
                log.Error($"UnauthorizedAccessException in readPanFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("파일에 접근할 권한이 없습니다.", ex);
            }
            catch (ArgumentException ex)
            {
                log.Error($"ArgumentException in readPanFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw;
            }
            catch (Exception ex)
            {
                log.Error($"Unexpected error in readPanFile: {ex.Message}, StackTrace: {ex.StackTrace}");
                throw new InvalidOperationException("PAN 파일을 읽는 중 알 수 없는 오류가 발생했습니다.", ex);
            }
        }
        public void readOndFile(String folderName, String fName, Case03_Inverter inverter)
        {
            fName = System.IO.Path.Combine(folderName, fName);
            if (File.Exists(fName))
            {
                using (StreamReader reader = new StreamReader(fName, Encoding.UTF8))
                {
                    string? line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        line = line.Trim();
                        string[] arr = line.Split(new char[] { '=' }, 2);
                        if (arr.Length == 2)
                        {
                            switch (arr[0])
                            {
                                case "Model":
                                    inverter.setStrInverterModel(arr[1]);
                                    break;
                                case "PNomConv":
                                    inverter.setNominalACPower_Design(Double.Parse(arr[1]));
                                    break;
                                case "PMaxOUT":
                                    inverter.setNominalACPower_Appearant(Double.Parse(arr[1]));
                                    break;
                                case "VMppMin":
                                    inverter.setVmpp_Min(Double.Parse(arr[1]));
                                    break;
                                case "VMPPMax":
                                    inverter.setVmpp_Max(Double.Parse(arr[1]));
                                    break;
                            }
                        }
                    }
                }
            }
        }
        public void readSample(string outputFilePath)
        {
            if (resultList != null)
            {
                resultList.Clear();
                string[] lines = File.ReadAllLines(outputFilePath, Encoding.UTF8);
                int START_ROW_IDX = 11; 
                int testOffset = 0; 
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i].Trim();
                    if (i > START_ROW_IDX)
                    {
                        string[] arr = line.Split(new char[] { ',' });
                        ResultItem resItem = new ResultItem();
                        resultList!.Add(resItem);
                        resItem.CaseName = arr[testOffset];
                        resItem.save01_ModuleSpec(arr[testOffset + 1], arr[testOffset + 2], double.Parse(arr[testOffset + 3]), double.Parse(arr[testOffset + 4]), double.Parse(arr[testOffset + 5]),
                                                  double.Parse(arr[testOffset + 6]), double.Parse(arr[testOffset + 7]), double.Parse(arr[testOffset + 8]), double.Parse(arr[testOffset + 9]), double.Parse(arr[testOffset + 10]),
                                                  double.Parse(arr[testOffset + 11]), double.Parse(arr[testOffset + 12]), double.Parse(arr[testOffset + 13]), double.Parse(arr[testOffset + 14]), double.Parse(arr[testOffset + 15]),
                                                  double.Parse(arr[testOffset + 16]), double.Parse(arr[testOffset + 17]), double.Parse(arr[testOffset + 18]), double.Parse(arr[testOffset + 19]), double.Parse(arr[testOffset + 20]));
                        resItem.save02_InverterSpec(arr[testOffset + 21], arr[testOffset + 22], arr[testOffset + 23], double.Parse(arr[testOffset + 24]), double.Parse(arr[testOffset + 25]),
                                                    double.Parse(arr[testOffset + 26]), double.Parse(arr[testOffset + 27]), double.Parse(arr[testOffset + 28]), double.Parse(arr[testOffset + 29]), double.Parse(arr[testOffset + 30]),
                                                    double.Parse(arr[testOffset + 31]), arr[testOffset + 32], double.Parse(arr[testOffset + 33]));
                        if (arr[testOffset + 35] == "Fixed")
                            resItem.save03_MMSSpec(arr[testOffset + 34], arr[testOffset + 35], double.Parse(arr[testOffset + 36]), arr[testOffset + 37], double.Parse(arr[testOffset + 38]), double.Parse(arr[testOffset + 39]), double.Parse(arr[testOffset + 40]),
                                                   arr[testOffset + 41], double.Parse(arr[testOffset + 42]), double.Parse(arr[testOffset + 43]), double.Parse(arr[testOffset + 44]), double.Parse(arr[testOffset + 45]),
                                                   double.Parse(arr[testOffset + 46]), 0, double.Parse(arr[testOffset + 47]), double.Parse(arr[testOffset + 48]), double.Parse(arr[testOffset + 49]), double.Parse(arr[testOffset + 50]),
                                                   double.Parse(arr[testOffset + 51]));
                        else
                            resItem.save03_MMSSpec(arr[testOffset + 34], arr[testOffset + 35], double.Parse(arr[testOffset + 36]), arr[testOffset + 37], double.Parse(arr[testOffset + 38]), double.Parse(arr[testOffset + 39]), double.Parse(arr[testOffset + 40]),
                                                   arr[testOffset + 41], double.Parse(arr[testOffset + 42]), 0, 0, 0,
                                                   0, double.Parse(arr[testOffset + 46]), double.Parse(arr[testOffset + 47]), double.Parse(arr[testOffset + 48]), double.Parse(arr[testOffset + 49]), double.Parse(arr[testOffset + 50]),
                                                   double.Parse(arr[testOffset + 51]));
                        resItem.save04_StringSize(double.Parse(arr[testOffset + 52]), double.Parse(arr[testOffset + 53]), double.Parse(arr[testOffset + 54]), double.Parse(arr[testOffset + 55]), double.Parse(arr[testOffset + 56]));
                        resItem.save05_ArraySize(double.Parse(arr[testOffset + 57]), double.Parse(arr[testOffset + 58]), double.Parse(arr[testOffset + 59]));
                        resItem.save06_ArrayArrangement(double.Parse(arr[testOffset + 60]),
                                                        double.Parse(arr[testOffset + 61]), double.Parse(arr[testOffset + 62]), double.Parse(arr[testOffset + 63]), double.Parse(arr[testOffset + 64]), double.Parse(arr[testOffset + 65]),
                                                        double.Parse(arr[testOffset + 66]), double.Parse(arr[testOffset + 67]));
                        Func<string, double> ExtDoubleParse = (strValue) =>
                        {
                            if (double.TryParse(strValue, out double doubleValue))
                                return doubleValue;
                            return 0;
                        };
                        resItem.save07_PVCaseResult(ExtDoubleParse.Invoke(arr[testOffset + 68]), ExtDoubleParse.Invoke(arr[testOffset + 69]), ExtDoubleParse.Invoke(arr[testOffset + 70]),
                                                    ExtDoubleParse.Invoke(arr[testOffset + 71]), ExtDoubleParse.Invoke(arr[testOffset + 72]), ExtDoubleParse.Invoke(arr[testOffset + 73]), ExtDoubleParse.Invoke(arr[testOffset + 74]), ExtDoubleParse.Invoke(arr[testOffset + 75]),
                                                    ExtDoubleParse.Invoke(arr[testOffset + 76]), ExtDoubleParse.Invoke(arr[testOffset + 77]));
                        resItem.save08_PVSystResult(ExtDoubleParse.Invoke(arr[testOffset + 78]), ExtDoubleParse.Invoke(arr[testOffset + 79]), ExtDoubleParse.Invoke(arr[testOffset + 80]));
                    }
                }
            }
        }
        public void createEconomyItems(PriceInputTemplate priceInputTemplate)
        {
            if(economyList != null && economyList.Count > 0)
            {
                economyList.Clear();
            }
            if (resultList != null && resultList.Count > 0)
            {
                for(int i = 0; i < resultList.Count; i++)
                {
                    ResultItem resItem=resultList[i];
                    EconomyItem economyItem=new EconomyItem();
                    economyItem.PvModel = resItem.ModuleModel;
                    economyItem.NameplatePower = resItem.Pmax;
                    economyItem.TotalModuleQuantity = resItem.ModuleNumber;
                    economyItem.TotalString = resItem.StringNumber;
                    economyItem.Type = resItem.MMSType;
                    economyItem.ModelConfiguration = resItem.SelectedConfiguration;
                    if(economyItem.Type == "SAT")
                        economyItem.TiltAngle = resItem.RotatingAngle;
                    else
                        economyItem.TiltAngle = resItem.TiltAngle_Max;
                    economyItem.ArrayQuantity = resItem.ArrayNumber;
                    economyItem.ModulePerString = resItem.Input_NoModules_Series_Max;
                    economyItem.ModulePerArray = economyItem.TotalModuleQuantity/economyItem.ArrayQuantity;
                    economyItem.QuantityOfPilePerArray = resItem.numberOfPilesPerArray;
                    economyItem.TotalPile = resItem.TotalPileNumber;
                    economyItem.TotalPileRatio = 1;
                    economyItem.InverterModel = resItem.InverterModel;
                    economyItem.InverterPowerAtDesignTemp = resItem.NominalACPower_DT;
                    economyItem.InveterQuantity = resItem.NoInverters;
                    economyItem.DCCableLoss = 0.005;
                    economyItem.ACCableLoss = 0.0117;
                    economyItem.ModuleQuality = -0.008;
                    economyItem.LID = 0.02;
                    economyItem.Mismatch = 0.011;
                    economyItem.SoilingLoss = 0.02;
                    economyItem.DcCapacityAt25 = resItem.PlantDcCapacity/1000.0;
                    economyItem.AcCapacityEachTemp = resItem.PlantAcCapacity/1000.0;
                    economyItem.AppliedPowerFactor = 1;
                    economyItem.ACCapacityEachTempPOI = economyItem.AcCapacityEachTemp* economyItem.AppliedPowerFactor;
                    economyItem.DcAcRatio = economyItem.DcCapacityAt25/ economyItem.AcCapacityEachTemp;
                    economyItem.DcAcRatioPOI = economyItem.DcCapacityAt25/ economyItem.ACCapacityEachTempPOI;
                    economyItem.Pitch = resItem.Pitch_Calculated;
                    economyItem.ModuleEfficiencyDegradation = resItem.ModuleAnnualDegradation;
                    economyItem.OM_Expenses = priceInputTemplate.OAndMExpenses;
                    economyItem.YearlyEscalation = priceInputTemplate.YearlyEscalationInOAndMCharge;
                    economyItem.RequirementOfMaintenanceSpare = priceInputTemplate.RequirementOfMaintenanceSpare;
                    economyItem.Equity = priceInputTemplate.Equity;
                    economyItem.Debt = priceInputTemplate.Debt;
                    economyItem.LifeOfPlant = priceInputTemplate.LifeOfPlant;
                    economyItem.InterestRateOfDebt = priceInputTemplate.InterestRateOfDebt;
                    economyItem.InterestRateDuringConstruction = priceInputTemplate.InterestRateDuringConstruction;
                    economyItem.ReturnOnEquity = priceInputTemplate.ReturnOnEquity;
                    economyItem.WorkingCapitalBorrowing = priceInputTemplate.WorkingCapitalBorrowing;
                    economyItem.InterestRateOnBorrowingWorkingCapacity = priceInputTemplate.InterestRateOnBorrowingWorkingCapacity;
                    economyItem.ConstructionPeriod = priceInputTemplate.ConstructionPeriod;
                    economyItem.RepaymentPeriod = priceInputTemplate.RepaymentPeriod;
                    economyItem.SalvageValue = priceInputTemplate.SalvageValue;
                    economyItem.DiscountRate = priceInputTemplate.DiscountRate;
                    economyItem.DepreciationRate = priceInputTemplate.DepreciationRate;
                    Case02_PVModule? curPVModule = null;
                    foreach (var module in priceInputTemplate.PVModuleList)
                    {
                        if (resItem.ModuleModel == module.PANfile_Name)
                        {
                            curPVModule = module;
                            break;
                        }
                    }
                    Case03_Inverter? curInverter = null;
                    foreach (var inverter in priceInputTemplate.InverterList)
                    {
                        if (resItem.InverterModel == inverter.StrONDfile_Name)
                        {
                            curInverter = inverter;
                            break;
                        }
                    }
                    ArraySizingResult? curMMSConfig = null;
                    foreach (var mmsConfig in priceInputTemplate.MMSList)
                    {
                        if (resItem.MMS_Model == mmsConfig.MMSConfig_Name)
                        {
                            curMMSConfig = mmsConfig;
                            break;
                        }
                    }
                    economyItem.Cost_PvModule = curPVModule!.ModulePrice; 
                    economyItem.Cost_PvInverter = curInverter!.InverterPrice; 
                    economyItem.Cost_CombinerBox = priceInputTemplate.CombinerBox; 
                    economyItem.Cost_PvMms = curMMSConfig!.MMSPrice; 
                    economyItem.Cost_PowerFactor = priceInputTemplate.IsEnabled_PowerFactor == true ? priceInputTemplate.PowerFactor : -1; 
                    economyItem.Cost_CapacitorBank = priceInputTemplate.CapacitorBank; 
                    economyItem.Cost_DcCable = priceInputTemplate.DCCable; 
                    economyItem.Cost_LvAcCable = priceInputTemplate.LVACCable; 
                    economyItem.Cost_MvAcCable = priceInputTemplate.MVACCablePrice; 
                    economyItem.Cost_1pRobotCleaningSystem = priceInputTemplate.RobotCleaningSystem_1P; 
                    economyItem.Cost_2pRobotCleaningSystem = priceInputTemplate.RobotCleaningSystem_2P; 
                    economyItem.Cost_ElecBOPwork = priceInputTemplate.ElecBOPWork_Procurement; 
                    economyItem.Cost_IcBOPwork = priceInputTemplate.IAndCBOPWork_Procurement; 
                    economyItem.Cost_MvHvGIS = priceInputTemplate.MVHVGISWithSwitchyardSCADASystem_Procurement; 
                    economyItem.ConsCost_PvMmsInstallation = priceInputTemplate.PVMMSInstallation; 
                    economyItem.ConsCost_PvMmsPostInstallation = priceInputTemplate.PVMMSPostInstallation; 
                    economyItem.ConsCost_PvFieldElecICworks = priceInputTemplate.PVFieldElecIAndCWorks; 
                    economyItem.ConsCost_PvField_Cut = priceInputTemplate.PVFieldCivilWorks_SitePreparation_Cut;
                    economyItem.ConsCost_PvField_Cut_SoilDisposal = priceInputTemplate.PVFieldCivilWorks_SitePreparation_Cut_SoilDisposal;
                    economyItem.ConsCost_PvField_Fill_ExcavatedSoil = priceInputTemplate.PVFieldCivilWorks_SitePreparation_Fill_ExcavatedSoil;
                    economyItem.ConsCost_PvField_Fill_IportedSoil = priceInputTemplate.PVFieldCivilWorks_SitePreparation_Fill_ImportedSoil;
                    economyItem.ConsCost_PvFieldCivilworks = priceInputTemplate.IsEnabled_PVFieldCivilWorks_Total == true ? priceInputTemplate.PVFieldCivilWorks_Total : -1; 
                    economyItem.ConsCost_PvFieldCivilworks_General = priceInputTemplate.PVFieldCivilWorks_General; 
                    economyItem.ConsCost_CivilBopWork = priceInputTemplate.CivilBOPWork; 
                    economyItem.ConsCost_ArchitectureBopWork = priceInputTemplate.ArchitectureBOPWork; 
                    economyItem.ConsCost_ElecBopWork = priceInputTemplate.ElecBOPWork_Construction; 
                    economyItem.ConsCost_IcBopWork = priceInputTemplate.IAndCBOPWork_Construction; 
                    economyItem.ConsCost_MvHvGIS = priceInputTemplate.MVHVGISWithSwitchyardSCADASystem_Construction; 
                    economyItem.EtcCost_OverheadCostRate = priceInputTemplate.OverheadCostRate; 
                    economyItem.EtcCost_Contingency = priceInputTemplate.Contingency; 
                    economyItem.EtcCost_DevelopmentCost = priceInputTemplate.DevelopmentCost; 
                    economyItem.EtcCost_DeliveryCost = priceInputTemplate.DeliveryCost; 
                    economyItem.EtcCost_IDC = priceInputTemplate.IDC; 
                    economyItem.EtcCost_TotalCAPEX = priceInputTemplate.IsEnabled_TotalCapexUserInput ? priceInputTemplate.TotalCapexUserInput : -1; 
                    economyItem.TotalCost_PvModule = economyItem.Cost_PvModule * resItem.PlantDcCapacity * 1000; 
                    economyItem.TotalCost_PvInverter = economyItem.Cost_PvInverter * resItem.PlantAcCapacity * 1000; 
                    economyItem.TotalCost_CombinerBox = economyItem.Cost_CombinerBox * resItem.NoCombinerBox; 
                    economyItem.TotalCost_PvMms = economyItem.Cost_PvMms * resItem.PlantDcCapacity * 1000; 
                    if(economyItem.Cost_PowerFactor == -1)
                    {
                        economyItem.TotalCost_CapacitorBank = economyItem.Cost_CapacitorBank * resItem.PlantAcCapacity * 1000; 
                    }
                    else
                    {
                        economyItem.TotalCost_CapacitorBank = economyItem.Cost_CapacitorBank * resItem.PlantAcCapacity * 1000 *Math.Sqrt(1.0/ economyItem.Cost_PowerFactor -1); 
                    }
                    economyItem.TotalCost_DcCable = economyItem.Cost_DcCable * resItem.PlantDcCapacity * 1000; 
                    economyItem.TotalCost_LvAcCable = economyItem.Cost_LvAcCable * resItem.PlantAcCapacity * 1000; 
                    economyItem.TotalCost_MvAcCable = economyItem.Cost_MvAcCable * resItem.PlantAcCapacity * 1000; 
                    economyItem.TotalCost_1pRobotCleaningSystem = economyItem.Cost_1pRobotCleaningSystem * resItem.PlantDcCapacity * 1000; 
                    economyItem.TotalCost_2pRobotCleaningSystem = economyItem.Cost_2pRobotCleaningSystem * resItem.PlantDcCapacity * 1000; 
                    economyItem.TotalCost_ElecBOPwork = economyItem.Cost_ElecBOPwork * resItem.PlantDcCapacity * 1000; 
                    economyItem.TotalCost_IcBOPwork = economyItem.Cost_IcBOPwork * resItem.PlantDcCapacity * 1000; 
                    economyItem.TotalCost_MvHvGIS = economyItem.Cost_MvHvGIS * resItem.PlantDcCapacity * 1000; 
                    economyItem.TotalConsCost_PvMmsInstallation = economyItem.ConsCost_PvMmsInstallation * resItem.PlantDcCapacity * 1000; 
                    economyItem.TotalConsCost_PvMmsPostInstallation = economyItem.ConsCost_PvMmsPostInstallation * resItem.TotalPileNumber * 1000; 
                    economyItem.TotalConsCost_PvFieldElecICworks = economyItem.ConsCost_PvFieldElecICworks * resItem.PlantDcCapacity * 1000; 
                    economyItem.TotalConsCost_PvField_Cut = economyItem.ConsCost_PvField_Cut * resItem.PlantDcCapacity * 1000;
                    economyItem.TotalConsCost_PvField_Cut_SoilDisposal = economyItem.ConsCost_PvField_Cut_SoilDisposal * resItem.PlantDcCapacity * 1000;
                    economyItem.TotalConsCost_PvField_Fill_ExcavatedSoil = economyItem.ConsCost_PvField_Fill_ExcavatedSoil * resItem.PlantDcCapacity * 1000;
                    economyItem.TotalConsCost_PvField_Fill_IportedSoil = economyItem.ConsCost_PvField_Fill_IportedSoil * resItem.PlantDcCapacity * 1000;
                    if (economyItem.ConsCost_PvFieldCivilworks == -1) 
                    {
                        double tempSum = economyItem.TotalConsCost_PvField_Cut +
                            economyItem.TotalConsCost_PvField_Cut_SoilDisposal +
                            economyItem.TotalConsCost_PvField_Fill_ExcavatedSoil +
                            economyItem.TotalConsCost_PvField_Fill_IportedSoil;
                        economyItem.TotalConsCost_PvFieldCivilworks = tempSum; 
                    }
                    else 
                    {
                        economyItem.TotalConsCost_PvFieldCivilworks = economyItem.ConsCost_PvFieldCivilworks * resItem.PlantDcCapacity * 1000; 
                    }
                    economyItem.TotalConsCost_PvFieldCivilworks_General = economyItem.ConsCost_PvFieldCivilworks_General * resItem.PlantDcCapacity * 1000; 
                    economyItem.TotalConsCost_CivilBopWork = economyItem.ConsCost_CivilBopWork * resItem.PlantAcCapacity * 1000; 
                    economyItem.TotalConsCost_ArchitectureBopWork = economyItem.ConsCost_ArchitectureBopWork * resItem.PlantAcCapacity * 1000; 
                    economyItem.TotalConsCost_ElecBopWork = economyItem.ConsCost_ElecBopWork * resItem.PlantAcCapacity * 1000; 
                    economyItem.TotalConsCost_IcBopWork = economyItem.ConsCost_IcBopWork * resItem.PlantAcCapacity * 1000; 
                    economyItem.TotalConsCost_MvHvGIS = economyItem.ConsCost_MvHvGIS * resItem.PlantAcCapacity * 1000; 
                    double sum_301_329new =
                        economyItem.TotalCost_PvModule + 
                        economyItem.TotalCost_PvInverter + 
                        economyItem.TotalCost_CombinerBox + 
                        economyItem.TotalCost_PvMms + 
                        economyItem.TotalCost_CapacitorBank + 
                        economyItem.TotalCost_DcCable + 
                        economyItem.TotalCost_LvAcCable + 
                        economyItem.TotalCost_MvAcCable + 
                        economyItem.TotalCost_1pRobotCleaningSystem + 
                        economyItem.TotalCost_2pRobotCleaningSystem + 
                        economyItem.TotalCost_ElecBOPwork + 
                        economyItem.TotalCost_IcBOPwork + 
                        economyItem.TotalCost_MvHvGIS + 
                        economyItem.TotalConsCost_PvMmsInstallation + 
                        economyItem.TotalConsCost_PvMmsPostInstallation + 
                        economyItem.TotalConsCost_PvFieldElecICworks + 
                        economyItem.TotalConsCost_PvFieldCivilworks + 
                        economyItem.TotalConsCost_PvFieldCivilworks_General + 
                        economyItem.TotalConsCost_CivilBopWork + 
                        economyItem.TotalConsCost_ArchitectureBopWork + 
                        economyItem.TotalConsCost_ElecBopWork + 
                        economyItem.TotalConsCost_IcBopWork + 
                        economyItem.TotalConsCost_MvHvGIS; 
                    economyItem.TotalEtcCost_OverheadCostRate = sum_301_329new * economyItem.EtcCost_OverheadCostRate; 
                    economyItem.TotalEtcCost_Contingency = sum_301_329new * economyItem.EtcCost_Contingency; 
                    economyItem.TotalEtcCost_DevelopmentCost = economyItem.EtcCost_DevelopmentCost * 1000 * resItem.PlantDcCapacity; 
                    economyItem.TotalEtcCost_DeliveryCost = economyItem.EtcCost_DeliveryCost * 1000 * resItem.PlantDcCapacity; 
                    economyItem.TotalEtcCost_IDC = sum_301_329new * economyItem.EtcCost_IDC; 
                    double sum_301_333 =
                        sum_301_329new +
                        economyItem.TotalEtcCost_OverheadCostRate + 
                        economyItem.TotalEtcCost_Contingency + 
                        economyItem.TotalEtcCost_DevelopmentCost + 
                        economyItem.TotalEtcCost_DeliveryCost; 
                    double sum_301_334 =
                        sum_301_333 +
                        economyItem.TotalEtcCost_IDC; 
                    economyItem.TotalEtcCost_CAPEX_EexcludingIDC = sum_301_333 / 1000000; 
                    economyItem.TotalEtcCost_CAPEX_IncludingIDC = sum_301_334 / 1000000; 
                    if(economyItem.EtcCost_TotalCAPEX == -1)
                    {
                        economyItem.TotalEtcCost_TotalCAPEX = economyItem.TotalEtcCost_CAPEX_IncludingIDC; 
                    }
                    else
                    {
                        economyItem.TotalEtcCost_TotalCAPEX = economyItem.EtcCost_TotalCAPEX / 1000000.0; 
                    }
                    economyItem.CAPEX_MMUSD = economyItem.TotalEtcCost_TotalCAPEX * 1.01;
                    economyItem.EpcUnitPrice = economyItem.TotalEtcCost_TotalCAPEX / economyItem.DcCapacityAt25 * 1000;
                    economyItem.AEP_P50_2 = resItem.EnergyGeneration;
                    economyItem.SpecificProduction_2 = resItem.SpecificEnergyProduction;
                    economyItem.PR_2 = resItem.PerformanceRatio/100.0;
                    economyItem.AEP_P50 = economyItem.AEP_P50_2;
                    economyItem.SpecificProduction = economyItem.SpecificProduction_2;
                    economyItem.PR = economyItem.PR_2;
                    CostCalculation cc=new CostCalculation(
                        economyItem.AEP_P50, economyItem.ModuleEfficiencyDegradation, economyItem.DiscountRate,
                        economyItem.Debt, economyItem.CAPEX_MMUSD, economyItem.InterestRateOfDebt, economyItem.RepaymentPeriod,
                        economyItem.DcCapacityAt25, economyItem.OM_Expenses,
                        economyItem.RequirementOfMaintenanceSpare, economyItem.WorkingCapitalBorrowing, economyItem.InterestRateOnBorrowingWorkingCapacity,
                        economyItem.Equity, economyItem.ReturnOnEquity, economyItem.DepreciationRate, economyItem.YearlyEscalation
                        );
                    economyItem.NpvOfEstimatedEnergyOutput = cc.NpvOfEstimatedEnergyOutput_Sum;
                    economyItem.NpvOfEnergyCharge = cc.NpvOfEnergyCharge_sum;
                    economyItem.LevelizedElectricityCost = cc.LEC;
                    economyItem.EnergyOutput_25y = economyItem.NpvOfEstimatedEnergyOutput;
                    resItem.save09_EconomyResult(
                        economyItem.CAPEX_MMUSD, 
                        economyItem.EpcUnitPrice,
                        economyItem.LevelizedElectricityCost,
                        1,
                        1);
                    if (economyList != null)
                    {
                        economyList.Add(economyItem);
                    }
                    if (i == 0 || i==8)
                    {
                        cc.show();
                    }
                }
            }
        }
        public void makeRank()
        {
            if (resultList != null && resultList.Count > 0)
            {
                #region Deprecated Code (~2024.08.12)
                #endregion
                List<double> totalEpcPrices = new List<double>();
                List<double> lcoes = new List<double>();
                foreach (ResultItem resItem in resultList)
                {
                    bool isEpcPriceNormal = Double.IsNormal(resItem.TotalEPCPrice) && resItem.TotalEPCPrice > 0;
                    bool isLCOENormal = Double.IsNormal(resItem.LCOE) && resItem.LCOE > 0;
                    if (isEpcPriceNormal && isLCOENormal)
                    {
                        totalEpcPrices.Add(resItem.TotalEPCPrice);
                        lcoes.Add(resItem.LCOE);
                    }
                }
                List<double> newPrices = totalEpcPrices.OrderBy(i => i).ToList();
                List<double> newLCOEs = lcoes.OrderBy(i => i).ToList();
                foreach (ResultItem resItem in resultList)
                {
                    int epcPriceIndex = newPrices.IndexOf(resItem.TotalEPCPrice);
                    if (epcPriceIndex > -1)
                        resItem.Rank_EPC = epcPriceIndex + 1;
                    else resItem.Rank_EPC = -1;
                    int lcoeIndex = newLCOEs.IndexOf(resItem.LCOE);
                    if (lcoeIndex > -1)
                        resItem.Rank_LCOE = lcoeIndex + 1;
                    else resItem.Rank_LCOE = -1;
                }
            }
        }
        public void MakeSummaryAndEconomyResultFile(string outputFilePath)
        {
            string[] lines = File.ReadAllLines(outputFilePath, Encoding.UTF8);
            int START_INDEX = 12;
            for (int i = 0; i < resultList!.Count; i++)
            {
                string ogLine = lines[START_INDEX + i];
                string[] splitedStr = ogLine.Split(',');
                splitedStr[81] = resultList[i].TotalEPCPrice.ToString("F5");
                splitedStr[82] = resultList[i].EPCUnitPrice.ToString("F5");
                splitedStr[83] = resultList[i].LCOE.ToString("F7");
                splitedStr[84] = resultList[i].Rank_EPC.ToString();
                splitedStr[85] = resultList[i].Rank_LCOE.ToString();
                string newLine = "";
                for (int j = 0; j < splitedStr.Length; j++)
                {
                    newLine += splitedStr[j];
                    if (j < splitedStr.Length - 1) newLine += ',';
                }
                lines[START_INDEX + i] = newLine;
            }
            File.WriteAllLines(outputFilePath, lines, Encoding.UTF8);
        }
        public void Calc_Sensitivityof1stCase(ResultItem resItem, EconomyItem economyItem)
        {
            double tempCAPEX = economyItem.CAPEX_MMUSD * 1.01;
            CostCalculation cc = new CostCalculation(
                economyItem.AEP_P50, economyItem.ModuleEfficiencyDegradation, economyItem.DiscountRate,
                economyItem.Debt, tempCAPEX, economyItem.InterestRateOfDebt, economyItem.RepaymentPeriod,
                economyItem.DcCapacityAt25, economyItem.OM_Expenses,
                economyItem.RequirementOfMaintenanceSpare, economyItem.WorkingCapitalBorrowing, economyItem.InterestRateOnBorrowingWorkingCapacity,
                economyItem.Equity, economyItem.ReturnOnEquity, economyItem.DepreciationRate, economyItem.YearlyEscalation
                );
            double LCOERateOfChange_01 = (cc.LEC / resItem.LCOE - 1) * 100;
            double tempEnergy = economyItem.AEP_P50 * 1.01;
            CostCalculation cc2 = new CostCalculation(
                tempEnergy, economyItem.ModuleEfficiencyDegradation, economyItem.DiscountRate,
                economyItem.Debt, economyItem.CAPEX_MMUSD, economyItem.InterestRateOfDebt, economyItem.RepaymentPeriod,
                economyItem.DcCapacityAt25, economyItem.OM_Expenses,
                economyItem.RequirementOfMaintenanceSpare, economyItem.WorkingCapitalBorrowing, economyItem.InterestRateOnBorrowingWorkingCapacity,
                economyItem.Equity, economyItem.ReturnOnEquity, economyItem.DepreciationRate, economyItem.YearlyEscalation
                );
            double LCOERateofChange_02 = (cc.LEC / resItem.LCOE - 1) * 100;
            resItem.LCOERateOfChange_01 = LCOERateOfChange_01;
            resItem.LCOERateOfChange_02 = LCOERateofChange_02;
        }
    }
}