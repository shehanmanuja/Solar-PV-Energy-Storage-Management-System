/**
 * SOLAR PV & ENERGY STORAGE MANAGEMENT SYSTEM
 * Subtitle: Solar Engineering & Operations
 * Vanilla JavaScript ES6+ Application Core
 */

(function () {
  'use strict';

  // ==========================================================================
  // 1. DATA DICTIONARY & FIELD SPECIFICATIONS
  // The exact 12 original column names from the source Excel workbook:
  // 1. Plant ID
  // 2. Customer / Owner Name
  // 3. Site Address
  // 4. Commissioning Date
  // 5. DC Capacity (kWp)
  // 6. Inverter Capacity (kW AC)
  // 7. DC/AC Ratio
  // 8. Battery Capacity (kWh)
  // 9. Battery Power (kW)
  // 10. Grid Connection
  // 11. System Status
  // 12. Grid Operator
  // ==========================================================================

  const FIELDS = {
    PLANT_ID: "Plant ID",
    CUSTOMER: "Customer / Owner Name",
    ADDRESS: "Site Address",
    COMMISSIONING_DATE: "Commissioning Date",
    DC_CAPACITY: "DC Capacity (kWp)",
    INVERTER_CAPACITY: "Inverter Capacity (kW AC)",
    DC_AC_RATIO: "DC/AC Ratio",
    BATTERY_CAPACITY: "Battery Capacity (kWh)",
    BATTERY_POWER: "Battery Power (kW)",
    GRID_CONNECTION: "Grid Connection",
    SYSTEM_STATUS: "System Status",
    GRID_OPERATOR: "Grid Operator"
  };

  const PLATFORMS = {
    SINENG: "Sineng - EnjoySolar",
    HUAWEI: "Huawei - FusionSolar",
    SUNGROW: "Sungrow - iSolarCloud",
    GOODWE: "Goodwe - SEMS+"
  };

  const CATEGORIES = {
    STANDARD: "Solar Installation Registry",
    EPC_PARTNER: "EPC Partner Registry"
  };

  // ==========================================================================
  // 2. HISTORICAL PORTFOLIO WORKSHEET SNAPSHOT (Exact values preserved)
  // ==========================================================================
  const PORTFOLIO_SNAPSHOT = {
    title: "SOLAR PV & ENERGY STORAGE REGISTER",
    company: "Solar Engineering & Operations",
    version: "v1.0",
    lastUpdated: "2026-07-21",
    totalDcCapacity: 945.8900000000002,
    totalInverterCapacity: 788.0,
    overallRatioFormula: "=B7/B8",
    overallRatioCalculated: 1.20036802,
    totalStorageCapacity: 27.900000000000002
  };

  // ==========================================================================
  // 3. COMPLETE SEED DATA (38 Original Records Preserved with 100% Precision)
  // ==========================================================================
  const SEED_DATA = [
    // ------------------------------------------------------------------------
    // SHEET 1: Sineng - EnjoySolar (Table 1: Solar_Installation_Registry_Sineng, 22 rows)
    // ------------------------------------------------------------------------
    {
      [FIELDS.PLANT_ID]: "EPE240143",
      [FIELDS.CUSTOMER]: "N. R. Priyadarshana",
      [FIELDS.ADDRESS]: "No. 123/1, Ihala Bope, Padukka",
      [FIELDS.COMMISSIONING_DATE]: "2024-09-02",
      [FIELDS.DC_CAPACITY]: 9.36,
      [FIELDS.INVERTER_CAPACITY]: 8.0,
      [FIELDS.DC_AC_RATIO]: "=E2/F2",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240151",
      [FIELDS.CUSTOMER]: "J M Gnanendrasinghe",
      [FIELDS.ADDRESS]: "No. 327/1, New Kandy Road, Malabe",
      [FIELDS.COMMISSIONING_DATE]: "2024-08-28",
      [FIELDS.DC_CAPACITY]: 20.535,
      [FIELDS.INVERTER_CAPACITY]: 20.0,
      [FIELDS.DC_AC_RATIO]: "=E3/F3",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240164",
      [FIELDS.CUSTOMER]: "R. M. Palitha Wijaya Kumara",
      [FIELDS.ADDRESS]: "Murutalawa Dambavinna, Welimada",
      [FIELDS.COMMISSIONING_DATE]: "2024-10-09",
      [FIELDS.DC_CAPACITY]: 20.475,
      [FIELDS.INVERTER_CAPACITY]: 20.0,
      [FIELDS.DC_AC_RATIO]: "=E4/F4",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Offline",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240180",
      [FIELDS.CUSTOMER]: "R M Bindusara",
      [FIELDS.ADDRESS]: "No. 39, Godapola, Kiula",
      [FIELDS.COMMISSIONING_DATE]: "2024-02-21",
      [FIELDS.DC_CAPACITY]: 10.53,
      [FIELDS.INVERTER_CAPACITY]: 10.0,
      [FIELDS.DC_AC_RATIO]: "=E5/F5",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE250004",
      [FIELDS.CUSTOMER]: "H. P. D. Madurangi",
      [FIELDS.ADDRESS]: "No. 3/486, Gonawala RD, Kelaniya",
      [FIELDS.COMMISSIONING_DATE]: "2025-03-12",
      [FIELDS.DC_CAPACITY]: 8.88,
      [FIELDS.INVERTER_CAPACITY]: 10.0,
      [FIELDS.DC_AC_RATIO]: "=E6/F6",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE250021",
      [FIELDS.CUSTOMER]: "N. R Priyadarshana",
      [FIELDS.ADDRESS]: "No. 81/5, Horana Road, Padukka",
      [FIELDS.COMMISSIONING_DATE]: "2025-07-15",
      [FIELDS.DC_CAPACITY]: 49.815,
      [FIELDS.INVERTER_CAPACITY]: 40.0,
      [FIELDS.DC_AC_RATIO]: "=E7/F7",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE250022",
      [FIELDS.CUSTOMER]: "R. A. S Amarasiri",
      [FIELDS.ADDRESS]: "No. 104/19, Graceland Circular RD, Horana",
      [FIELDS.COMMISSIONING_DATE]: "2025-06-06",
      [FIELDS.DC_CAPACITY]: 16.52,
      [FIELDS.INVERTER_CAPACITY]: 12.0,
      [FIELDS.DC_AC_RATIO]: "=E8/F8",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE250029",
      [FIELDS.CUSTOMER]: "H. V. M. Ariyasena",
      [FIELDS.ADDRESS]: "No. 30, Gemunu Mawatha, Attidiya, Dehiwala",
      [FIELDS.COMMISSIONING_DATE]: "2025-07-30",
      [FIELDS.DC_CAPACITY]: 5.55,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E9/F9",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE250047",
      [FIELDS.CUSTOMER]: "3Q International",
      [FIELDS.ADDRESS]: "No. 328B, Kossina Junction, Kandaliyadda Paluwa RD, Ganemulla",
      [FIELDS.COMMISSIONING_DATE]: "2025-05-05",
      [FIELDS.DC_CAPACITY]: 114.39,
      [FIELDS.INVERTER_CAPACITY]: 90.0,
      [FIELDS.DC_AC_RATIO]: "=E10/F10",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE250054",
      [FIELDS.CUSTOMER]: "S. P. M. Kaushan",
      [FIELDS.ADDRESS]: "No. 148/4/3, Belummahara, Mudungoda",
      [FIELDS.COMMISSIONING_DATE]: "2025-07-28",
      [FIELDS.DC_CAPACITY]: 49.89,
      [FIELDS.INVERTER_CAPACITY]: 40.0,
      [FIELDS.DC_AC_RATIO]: "=E11/F11",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE250056",
      [FIELDS.CUSTOMER]: "Mr.S.M.S.P.N.Jayathilaka",
      [FIELDS.ADDRESS]: "No. 35, Yodayakanatta Road, Alwis Town, Hendala, Wattala",
      [FIELDS.COMMISSIONING_DATE]: "2025-09-04",
      [FIELDS.DC_CAPACITY]: 9.36,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E12/F12",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE250060",
      [FIELDS.CUSTOMER]: "Lanka Ravi Vimukthi",
      [FIELDS.ADDRESS]: "Obadayagama, Pothanegama, Anuradhapura",
      [FIELDS.COMMISSIONING_DATE]: "2025-12-25",
      [FIELDS.DC_CAPACITY]: 595.2,
      [FIELDS.INVERTER_CAPACITY]: 500.0,
      [FIELDS.DC_AC_RATIO]: "=E13/F13",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE250065",
      [FIELDS.CUSTOMER]: "G. Nazeera Kitchil",
      [FIELDS.ADDRESS]: "No. 493, Millenium City, Oruwala, Athurugiriya",
      [FIELDS.COMMISSIONING_DATE]: "2025-11-20",
      [FIELDS.DC_CAPACITY]: 5.58,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E14/F14",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE250073",
      [FIELDS.CUSTOMER]: "P. D. Asanka",
      [FIELDS.ADDRESS]: "No. 176/143/A Kaduru Enda RD, Sekkupola Gedara Kumbuka, West Gonapola",
      [FIELDS.COMMISSIONING_DATE]: "2025-12-05",
      [FIELDS.DC_CAPACITY]: 5.535,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E15/F15",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE260025",
      [FIELDS.CUSTOMER]: "K. M. Jayasinghe",
      [FIELDS.ADDRESS]: "No. 10/2, Rahula Place, M/C Road, Matale",
      [FIELDS.COMMISSIONING_DATE]: "2026-04-30",
      [FIELDS.DC_CAPACITY]: 5.2,
      [FIELDS.INVERTER_CAPACITY]: 3.0,
      [FIELDS.DC_AC_RATIO]: "=E16/F16",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE260005",
      [FIELDS.CUSTOMER]: "Malitha Kaushan",
      [FIELDS.ADDRESS]: "-",
      [FIELDS.COMMISSIONING_DATE]: "2026-04-27",
      [FIELDS.DC_CAPACITY]: 5.2,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E17/F17",
      [FIELDS.BATTERY_CAPACITY]: 9.3,
      [FIELDS.BATTERY_POWER]: 5.04,
      [FIELDS.GRID_CONNECTION]: "1P - OffGrid / Hybrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "LECO",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE260016",
      [FIELDS.CUSTOMER]: "P. D. J. S. K. Gunawardana",
      [FIELDS.ADDRESS]: "No. 127, Bandaragama Rd, Jabureliya, Madapatha.",
      [FIELDS.COMMISSIONING_DATE]: "2026-05-04",
      [FIELDS.DC_CAPACITY]: 4.96,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E18/F18",
      [FIELDS.BATTERY_CAPACITY]: 9.3,
      [FIELDS.BATTERY_POWER]: 5.04,
      [FIELDS.GRID_CONNECTION]: "1P - OffGrid / Hybrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "LECO",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE260017",
      [FIELDS.CUSTOMER]: "W. A. P. Botheju",
      [FIELDS.ADDRESS]: "No. 372, Gamameda RD, Ja-Ela",
      [FIELDS.COMMISSIONING_DATE]: "2025-11-11",
      [FIELDS.DC_CAPACITY]: 5.58,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E19/F19",
      [FIELDS.BATTERY_CAPACITY]: 9.3,
      [FIELDS.BATTERY_POWER]: 5.04,
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid / Hybrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "LECO",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE260020",
      [FIELDS.CUSTOMER]: "W.G. Rohitha Fonseka",
      [FIELDS.ADDRESS]: "12, 1ST Lane, Rampart Road, Ethul Kotte",
      [FIELDS.COMMISSIONING_DATE]: "2026-08-12",
      [FIELDS.DC_CAPACITY]: 7.28,
      [FIELDS.INVERTER_CAPACITY]: 6.0,
      [FIELDS.DC_AC_RATIO]: "=E20/F20",
      [FIELDS.BATTERY_CAPACITY]: 9.3,
      [FIELDS.BATTERY_POWER]: 5.04,
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid / Hybrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "LECO",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE260062",
      [FIELDS.CUSTOMER]: "Darshika Madurangi",
      [FIELDS.ADDRESS]: "Gonawala Rd, Gonawala",
      [FIELDS.COMMISSIONING_DATE]: "2026-08-20",
      [FIELDS.DC_CAPACITY]: 3.33,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E21/F21",
      [FIELDS.BATTERY_CAPACITY]: 4.5,
      [FIELDS.BATTERY_POWER]: 4.8,
      [FIELDS.GRID_CONNECTION]: "1P - OffGrid / Hybrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "LECO",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE260058",
      [FIELDS.CUSTOMER]: "H.T.C Perera",
      [FIELDS.ADDRESS]: "1/30 Mangala Lane, Bangalawatta Kottawa, Pannipitiya",
      [FIELDS.COMMISSIONING_DATE]: "2026-08-14",
      [FIELDS.DC_CAPACITY]: 5.12,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E22/F22",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid / Hybrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE260064",
      [FIELDS.CUSTOMER]: "Mahesh Nanayakara",
      [FIELDS.ADDRESS]: "Haritha Place, Yakkala Road, Gampaha",
      [FIELDS.COMMISSIONING_DATE]: "2026-08-10",
      [FIELDS.DC_CAPACITY]: 5.24,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E23/F23",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid / Hybrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "LECO",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "Solar_Installation_Registry_Sineng",
      _category: CATEGORIES.STANDARD
    },

    // ------------------------------------------------------------------------
    // SHEET 1: Sineng Table 2: EPC Partner Registry (1 row)
    // ------------------------------------------------------------------------
    {
      [FIELDS.PLANT_ID]: "N/A",
      [FIELDS.CUSTOMER]: "T J L D Lakmal",
      [FIELDS.ADDRESS]: "568/3A, Church Rd, Gonawala, Kelaniya",
      [FIELDS.COMMISSIONING_DATE]: "2024-12-05",
      [FIELDS.DC_CAPACITY]: 5.355,
      [FIELDS.INVERTER_CAPACITY]: 6.0,
      [FIELDS.DC_AC_RATIO]: "=E27/F27",
      [FIELDS.BATTERY_CAPACITY]: 4.5,
      [FIELDS.BATTERY_POWER]: 4.8,
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid / Hybrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "",
      _platform: PLATFORMS.SINENG,
      _sourceWorksheet: PLATFORMS.SINENG,
      _sourceTable: "EPC_Partner_Registry_Hybrid_Sineng",
      _category: CATEGORIES.EPC_PARTNER
    },

    // ------------------------------------------------------------------------
    // SHEET 2: Huawei - FusionSolar (Table 1: Solar_Installation_Registry_Huawei, 11 rows)
    // ------------------------------------------------------------------------
    {
      [FIELDS.PLANT_ID]: "EPE240001",
      [FIELDS.CUSTOMER]: "D. K. M. Karunathilake",
      [FIELDS.ADDRESS]: "No. 121/2, Nikakotuwa Watte, Samandawa Road, Aluviharaya",
      [FIELDS.COMMISSIONING_DATE]: "2024-01-07",
      [FIELDS.DC_CAPACITY]: 6.105,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E2/F2",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240002",
      [FIELDS.CUSTOMER]: "H. D. L. H. K. Sumanaweera",
      [FIELDS.ADDRESS]: "2/374, Big City, Peellawatta, Andiambalama, Minuwangoda",
      [FIELDS.COMMISSIONING_DATE]: "2024-04-26",
      [FIELDS.DC_CAPACITY]: 12.21,
      [FIELDS.INVERTER_CAPACITY]: 10.0,
      [FIELDS.DC_AC_RATIO]: "=E3/F3",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240006",
      [FIELDS.CUSTOMER]: "Harigama Conference Society",
      [FIELDS.ADDRESS]: "Sasuna Senasuna, Galkadawala Road, Katukeliyawa, Anuradhapura",
      [FIELDS.COMMISSIONING_DATE]: "2024-01-06",
      [FIELDS.DC_CAPACITY]: 6.105,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E4/F4",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240008",
      [FIELDS.CUSTOMER]: "Indika Deepani",
      [FIELDS.ADDRESS]: "No. 247/4/9, Old Gampaha Road, Kandaliyaddapaluwa, Ganemulla",
      [FIELDS.COMMISSIONING_DATE]: "2024-03-16",
      [FIELDS.DC_CAPACITY]: 6.105,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E5/F5",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240014",
      [FIELDS.CUSTOMER]: "W. D. I. Sujeewa Jayalal Abeysekara",
      [FIELDS.ADDRESS]: "No. 18/531, Daluwakotuwa, Kochchikade",
      [FIELDS.COMMISSIONING_DATE]: "2024-02-25",
      [FIELDS.DC_CAPACITY]: 5.55,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E6/F6",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240017",
      [FIELDS.CUSTOMER]: "L. P. N. M. Gunathilake",
      [FIELDS.ADDRESS]: "No. 495/A, Kohalwila Road, Gonawala, Kelaniya",
      [FIELDS.COMMISSIONING_DATE]: "2024-04-21",
      [FIELDS.DC_CAPACITY]: 6.105,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E7/F7",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240021",
      [FIELDS.CUSTOMER]: "W. A. D. L. De Silva",
      [FIELDS.ADDRESS]: "No. 135/2, Anderson Road, Dehiwala",
      [FIELDS.COMMISSIONING_DATE]: "2024-04-05",
      [FIELDS.DC_CAPACITY]: 6.105,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E8/F8",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240033",
      [FIELDS.CUSTOMER]: "W G Chandrasiri",
      [FIELDS.ADDRESS]: "No. 219/6, Moratuhena Road, Athurugiriya",
      [FIELDS.COMMISSIONING_DATE]: "2024-06-23",
      [FIELDS.DC_CAPACITY]: 5.55,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E9/F9",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240038",
      [FIELDS.CUSTOMER]: "Harigama Conference Society",
      [FIELDS.ADDRESS]: "No. 98, Mailagama, Sella Katharagama",
      [FIELDS.COMMISSIONING_DATE]: "2025-05-28",
      [FIELDS.DC_CAPACITY]: 6.105,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E10/F10",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240045",
      [FIELDS.CUSTOMER]: "M. W. L. Priyantha",
      [FIELDS.ADDRESS]: "No. 76/E, Pansala Road, Rukmale, Pannipitiya",
      [FIELDS.COMMISSIONING_DATE]: "2024-06-26",
      [FIELDS.DC_CAPACITY]: 5.55,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E11/F11",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240261",
      [FIELDS.CUSTOMER]: "K. D. S. Jayawardana",
      [FIELDS.ADDRESS]: "No. 240/2, Binthembura, Kalundewa Road, Dambulla",
      [FIELDS.COMMISSIONING_DATE]: "2025-04-08",
      [FIELDS.DC_CAPACITY]: 44.28,
      [FIELDS.INVERTER_CAPACITY]: 35.0,
      [FIELDS.DC_AC_RATIO]: "=E12/F12",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "Solar_Installation_Registry_Huawei",
      _category: CATEGORIES.STANDARD
    },

    // ------------------------------------------------------------------------
    // SHEET 2: Huawei Table 2: EPC Partner Registry (1 row)
    // ------------------------------------------------------------------------
    {
      [FIELDS.PLANT_ID]: "N/A",
      [FIELDS.CUSTOMER]: "Mr. Dhanajaya",
      [FIELDS.ADDRESS]: "-",
      [FIELDS.COMMISSIONING_DATE]: "2024-04-21",
      [FIELDS.DC_CAPACITY]: "-",
      [FIELDS.INVERTER_CAPACITY]: "-",
      [FIELDS.DC_AC_RATIO]: "-",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "",
      _platform: PLATFORMS.HUAWEI,
      _sourceWorksheet: PLATFORMS.HUAWEI,
      _sourceTable: "EPC_Partner_Registry_Hybrid_Huawei",
      _category: CATEGORIES.EPC_PARTNER
    },

    // ------------------------------------------------------------------------
    // SHEET 3: Sungrow - iSolarCloud (Table 1: Solar_Installation_Registry_Sungrow, 2 rows)
    // ------------------------------------------------------------------------
    {
      [FIELDS.PLANT_ID]: "EPE240003",
      [FIELDS.CUSTOMER]: "E. C. Perera",
      [FIELDS.ADDRESS]: "No. 80, Rukmale, Pannipitiya",
      [FIELDS.COMMISSIONING_DATE]: "2024-01-20",
      [FIELDS.DC_CAPACITY]: 5.55,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E2/F2",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SUNGROW,
      _sourceWorksheet: PLATFORMS.SUNGROW,
      _sourceTable: "Solar_Installation_Registry_Sungrow",
      _category: CATEGORIES.STANDARD
    },
    {
      [FIELDS.PLANT_ID]: "EPE240004",
      [FIELDS.CUSTOMER]: "E. I. D Perera",
      [FIELDS.ADDRESS]: "No. 80/B, Temple Road, Rukmale, Pannipitiya",
      [FIELDS.COMMISSIONING_DATE]: "2024-04-22",
      [FIELDS.DC_CAPACITY]: 5.55,
      [FIELDS.INVERTER_CAPACITY]: 5.0,
      [FIELDS.DC_AC_RATIO]: "=E3/F3",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "1P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.SUNGROW,
      _sourceWorksheet: PLATFORMS.SUNGROW,
      _sourceTable: "Solar_Installation_Registry_Sungrow",
      _category: CATEGORIES.STANDARD
    },

    // ------------------------------------------------------------------------
    // SHEET 4: Goodwe - SEMS+ (Table 1: Solar_Installation_Registry_Goodwe, 1 row)
    // ------------------------------------------------------------------------
    {
      [FIELDS.PLANT_ID]: "EPE240015",
      [FIELDS.CUSTOMER]: "S. T. Dharmasiri",
      [FIELDS.ADDRESS]: "No. 100/7/2, Amarasinghe MW, Arukwaththa, Padukka",
      [FIELDS.COMMISSIONING_DATE]: "2024-02-05",
      [FIELDS.DC_CAPACITY]: 9.99,
      [FIELDS.INVERTER_CAPACITY]: 8.0,
      [FIELDS.DC_AC_RATIO]: "=E2/F2",
      [FIELDS.BATTERY_CAPACITY]: "-",
      [FIELDS.BATTERY_POWER]: "-",
      [FIELDS.GRID_CONNECTION]: "3P - OnGrid",
      [FIELDS.SYSTEM_STATUS]: "Operational",
      [FIELDS.GRID_OPERATOR]: "CEB",
      _platform: PLATFORMS.GOODWE,
      _sourceWorksheet: PLATFORMS.GOODWE,
      _sourceTable: "Solar_Installation_Registry_Goodwe",
      _category: CATEGORIES.STANDARD
    }
  ];

  // ==========================================================================
  // 4. UTILITIES & SAFE DOM FORMATTING
  // ==========================================================================
  const STORAGE_KEY = "SOLAR_PV_MANAGEMENT_DATA_V1";

  function escapeHTML(str) {
    if (str === null || str === undefined) return "";
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#039;");
  }

  function parseNumeric(val) {
    if (val === null || val === undefined || val === "" || val === "-") return null;
    if (typeof val === "number") return isNaN(val) ? null : val;
    const cleanStr = String(val).replace(/,/g, "").trim();
    const num = parseFloat(cleanStr);
    return isNaN(num) ? null : num;
  }

  function formatNumeric(val, decimals = 2) {
    const num = parseNumeric(val);
    if (num === null) return val === "" ? '<span class="cell-dash">-</span>' : escapeHTML(val);
    return num.toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: decimals });
  }

  function formatDCACRatio(val, record) {
    // If val is a formula string like "=E2/F2" or numeric, calculate dynamically from DC and AC
    if (record) {
      const dc = parseNumeric(record[FIELDS.DC_CAPACITY]);
      const ac = parseNumeric(record[FIELDS.INVERTER_CAPACITY]);
      if (dc !== null && ac !== null && ac > 0) {
        return (dc / ac).toFixed(2);
      }
    }
    const num = parseNumeric(val);
    if (num !== null) return num.toFixed(2);
    if (typeof val === "string" && val.startsWith("=")) {
      // If formula cannot be evaluated due to missing values
      return `<span title="Original formula: ${escapeHTML(val)}">${escapeHTML(val)}</span>`;
    }
    return val === "-" ? '<span class="cell-dash">-</span>' : escapeHTML(val);
  }

  function getSiteImageKey(record) {
    if (!record) return "";
    const plantId = (record[FIELDS.PLANT_ID] || "").trim();
    if (plantId && plantId.toUpperCase() !== "N/A") {
      return `plant:${plantId.toUpperCase()}`;
    }
    const customer = (record[FIELDS.CUSTOMER] || "").trim().toLowerCase();
    const platform = (record._platform || "").trim().toLowerCase();
    return `partner:${platform}:${customer}`;
  }

  function formatBytes(bytes) {
    if (!bytes || bytes <= 0) return "0 KB";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function sanitizeFileName(name) {
    return String(name || "site").replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").trim() || "site";
  }

  // ==========================================================================
  // 4A. STREAMING ZIP ARCHIVE HELPER (Works 100% offline & low memory for 700MB+)
  // ==========================================================================
  class ZipArchive {
    static getCrcTable() {
      if (ZipArchive._crcTable) return ZipArchive._crcTable;
      const table = new Uint32Array(256);
      for (let i = 0; i < 256; i++) {
        let c = i;
        for (let k = 0; k < 8; k++) {
          c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
        }
        table[i] = c >>> 0;
      }
      ZipArchive._crcTable = table;
      return table;
    }

    static crc32(uint8) {
      const table = ZipArchive.getCrcTable();
      let crc = 0xffffffff;
      for (let i = 0; i < uint8.length; i++) {
        crc = table[(crc ^ uint8[i]) & 0xff] ^ (crc >>> 8);
      }
      return (crc ^ 0xffffffff) >>> 0;
    }

    static getDosDateTime(date = new Date()) {
      const dosTime = ((date.getHours() & 0x1f) << 11) | ((date.getMinutes() & 0x3f) << 5) | ((date.getSeconds() >> 1) & 0x1f);
      const dosDate = (((Math.max(1980, date.getFullYear()) - 1980) & 0x7f) << 9) | (((date.getMonth() + 1) & 0x0f) << 5) | (date.getDate() & 0x1f);
      return { dosTime, dosDate };
    }

    static async buildStoreZipBlob(entries, onProgress = null) {
      const encoder = new TextEncoder();
      const { dosTime, dosDate } = ZipArchive.getDosDateTime();
      const parts = [];
      const cdParts = [];
      let offset = 0;
      let cdSize = 0;
      const total = entries.length || 1;

      for (let i = 0; i < entries.length; i++) {
        const entry = entries[i];
        const nameBytes = encoder.encode(entry.path);
        const dataBytes = entry.buffer instanceof Uint8Array ? entry.buffer : new Uint8Array(entry.buffer);
        const size = dataBytes.byteLength;
        const crc = ZipArchive.crc32(dataBytes);

        // Local File Header (30 bytes + filename)
        const lfh = new Uint8Array(30 + nameBytes.length);
        const ldv = new DataView(lfh.buffer);
        ldv.setUint32(0, 0x04034b50, true);
        ldv.setUint16(4, 20, true);
        ldv.setUint16(6, 0x0800, true); // UTF-8 filename
        ldv.setUint16(8, 0, true); // STORE
        ldv.setUint16(10, dosTime, true);
        ldv.setUint16(12, dosDate, true);
        ldv.setUint32(14, crc, true);
        ldv.setUint32(18, size, true);
        ldv.setUint32(22, size, true);
        ldv.setUint16(26, nameBytes.length, true);
        ldv.setUint16(28, 0, true);
        lfh.set(nameBytes, 30);

        // Central Directory Header (46 bytes + filename)
        const cdh = new Uint8Array(46 + nameBytes.length);
        const cdv = new DataView(cdh.buffer);
        cdv.setUint32(0, 0x02014b50, true);
        cdv.setUint16(4, 20, true);
        cdv.setUint16(6, 20, true);
        cdv.setUint16(8, 0x0800, true);
        cdv.setUint16(10, 0, true);
        cdv.setUint16(12, dosTime, true);
        cdv.setUint16(14, dosDate, true);
        cdv.setUint32(16, crc, true);
        cdv.setUint32(20, size, true);
        cdv.setUint32(24, size, true);
        cdv.setUint16(28, nameBytes.length, true);
        cdv.setUint16(30, 0, true);
        cdv.setUint16(32, 0, true);
        cdv.setUint16(34, 0, true);
        cdv.setUint16(36, 0, true);
        cdv.setUint32(38, 0, true);
        cdv.setUint32(42, offset, true);
        cdh.set(nameBytes, 46);

        parts.push(lfh, dataBytes);
        cdParts.push(cdh);
        offset += lfh.byteLength + size;
        cdSize += cdh.byteLength;

        if (offset + cdSize + 22 > 0xffffffff) {
          throw new Error("Backup archive exceeds 4 GB standard ZIP limit.");
        }

        if (onProgress) onProgress(i + 1, total);
        if (i % 4 === 3) {
          await new Promise(r => setTimeout(r, 0));
        }
      }

      // End of Central Directory (22 bytes)
      const eocd = new Uint8Array(22);
      const edv = new DataView(eocd.buffer);
      edv.setUint32(0, 0x06054b50, true);
      edv.setUint16(4, 0, true);
      edv.setUint16(6, 0, true);
      edv.setUint16(8, entries.length, true);
      edv.setUint16(10, entries.length, true);
      edv.setUint32(12, cdSize, true);
      edv.setUint32(16, offset, true);
      edv.setUint16(20, 0, true);

      return new Blob([...parts, ...cdParts, eocd], { type: "application/zip" });
    }

    static async openReader(file) {
      try {
        const tailStart = Math.max(0, file.size - 65557);
        const tailBuf = await file.slice(tailStart, file.size).arrayBuffer();
        const tdv = new DataView(tailBuf);

        let eocdPos = -1;
        for (let p = tailBuf.byteLength - 22; p >= 0; p--) {
          if (tdv.getUint32(p, true) === 0x06054b50) {
            const commentLen = tdv.getUint16(p + 20, true);
            if (p + 22 + commentLen === tailBuf.byteLength) {
              eocdPos = p;
              break;
            }
          }
        }

        if (eocdPos === -1) throw new Error("EOCD not found");

        const entryCount = tdv.getUint16(eocdPos + 10, true);
        const cdSize = tdv.getUint32(eocdPos + 12, true);
        const cdOffset = tdv.getUint32(eocdPos + 16, true);
        if (entryCount === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
          throw new Error("Zip64 archive requires fallback");
        }

        const cdBuf = await file.slice(cdOffset, cdOffset + cdSize).arrayBuffer();
        const cdv = new DataView(cdBuf);
        const decoder = new TextDecoder("utf-8");
        const entries = new Map();

        let pos = 0;
        while (pos + 46 <= cdBuf.byteLength) {
          if (cdv.getUint32(pos, true) !== 0x02014b50) break;
          const method = cdv.getUint16(pos + 10, true);
          const compressedSize = cdv.getUint32(pos + 20, true);
          const uncompressedSize = cdv.getUint32(pos + 24, true);
          const nameLen = cdv.getUint16(pos + 28, true);
          const extraLen = cdv.getUint16(pos + 30, true);
          const commentLen = cdv.getUint16(pos + 32, true);
          const localHeaderOffset = cdv.getUint32(pos + 42, true);

          if (method !== 0 && (method !== 8 || typeof DecompressionStream === "undefined")) {
            throw new Error("Unsupported compression method without DecompressionStream");
          }

          const nameBytes = new Uint8Array(cdBuf, pos + 46, nameLen);
          const name = decoder.decode(nameBytes);
          entries.set(name, { method, compressedSize, uncompressedSize, localHeaderOffset });

          pos += 46 + nameLen + extraLen + commentLen;
        }

        return {
          has(path) {
            return entries.has(path);
          },
          async readArrayBuffer(path) {
            const meta = entries.get(path);
            if (!meta) return null;
            const lfhBuf = await file.slice(meta.localHeaderOffset, meta.localHeaderOffset + 30).arrayBuffer();
            const ldv = new DataView(lfhBuf);
            if (ldv.getUint32(0, true) !== 0x04034b50) {
              throw new Error(`Corrupt ZIP entry header for ${path}`);
            }
            const nameLen = ldv.getUint16(26, true);
            const extraLen = ldv.getUint16(28, true);
            const dataStart = meta.localHeaderOffset + 30 + nameLen + extraLen;
            const rawBuf = await file.slice(dataStart, dataStart + meta.compressedSize).arrayBuffer();

            if (meta.method === 0) return rawBuf;
            const ds = new DecompressionStream("deflate-raw");
            const stream = new Blob([rawBuf]).stream().pipeThrough(ds);
            return await new Response(stream).arrayBuffer();
          },
          async readText(path) {
            const buf = await this.readArrayBuffer(path);
            return buf ? new TextDecoder("utf-8").decode(buf) : null;
          }
        };
      } catch (sliceErr) {
        if (typeof JSZip !== "undefined") {
          const zip = await JSZip.loadAsync(file);
          return {
            has(path) {
              return Boolean(zip.file(path));
            },
            async readArrayBuffer(path) {
              const entry = zip.file(path);
              return entry ? await entry.async("arraybuffer") : null;
            },
            async readText(path) {
              const entry = zip.file(path);
              return entry ? await entry.async("string") : null;
            }
          };
        }
        throw sliceErr;
      }
    }
  }

  // ==========================================================================
  // 4B. SITE MEDIA & DOCUMENT STORAGE MANAGER (IndexedDB: Photos + Net Meter PDFs)
  // ==========================================================================
  class SiteImageManager {
    constructor() {
      this.dbName = "SOLAR_PV_SITE_IMAGES_DB";
      this.storeName = "images";
      this.netMeterStoreName = "netMeterDocs";
      this.db = null;
      this.counts = new Map();
      this.totalCount = 0;
      this.totalBytes = 0;
      this.netMeterDocs = new Map();
      this.netMeterCount = 0;
      this.netMeterBytes = 0;
    }

    init() {
      return new Promise((resolve) => {
        if (!window.indexedDB) {
          console.warn("IndexedDB is not supported in this browser.");
          resolve();
          return;
        }
        const request = indexedDB.open(this.dbName, 2);
        request.onupgradeneeded = (e) => {
          const db = e.target.result;
          if (!db.objectStoreNames.contains(this.storeName)) {
            const store = db.createObjectStore(this.storeName, { keyPath: "id" });
            store.createIndex("siteKey", "siteKey", { unique: false });
          }
          if (!db.objectStoreNames.contains(this.netMeterStoreName)) {
            db.createObjectStore(this.netMeterStoreName, { keyPath: "siteKey" });
          }
        };
        request.onsuccess = async (e) => {
          this.db = e.target.result;
          await this.refreshStats();
          resolve();
        };
        request.onerror = () => {
          console.warn("Failed to open IndexedDB for site media.");
          resolve();
        };
      });
    }

    async refreshStats() {
      if (!this.db) return;
      return new Promise((resolve) => {
        const tx = this.db.transaction([this.storeName, this.netMeterStoreName], "readonly");
        const imgReq = tx.objectStore(this.storeName).getAll();
        const pdfReq = tx.objectStore(this.netMeterStoreName).getAll();

        imgReq.onsuccess = () => {
          const all = imgReq.result || [];
          this.counts.clear();
          this.totalCount = all.length;
          this.totalBytes = 0;
          all.forEach(item => {
            this.counts.set(item.siteKey, (this.counts.get(item.siteKey) || 0) + 1);
            this.totalBytes += item.size || 0;
          });
        };

        pdfReq.onsuccess = () => {
          const docs = pdfReq.result || [];
          this.netMeterDocs.clear();
          this.netMeterCount = docs.length;
          this.netMeterBytes = 0;
          docs.forEach(doc => {
            this.netMeterDocs.set(doc.siteKey, {
              fileName: doc.fileName,
              size: doc.size || 0,
              createdAt: doc.createdAt
            });
            this.netMeterBytes += doc.size || 0;
          });
        };

        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      });
    }

    getCount(record) {
      return this.counts.get(getSiteImageKey(record)) || 0;
    }

    hasNetMeterDoc(record) {
      return this.netMeterDocs.has(getSiteImageKey(record));
    }

    getNetMeterMeta(record) {
      return this.netMeterDocs.get(getSiteImageKey(record)) || null;
    }

    async addImages(record, fileList) {
      if (!this.db) {
        AppUI.showToast("Image storage (IndexedDB) is unavailable in this browser.", "danger");
        return 0;
      }
      const files = Array.from(fileList || []).filter(f => f && f.type && f.type.startsWith("image/"));
      if (files.length === 0) return 0;

      const siteKey = getSiteImageKey(record);
      const items = [];
      for (const file of files) {
        const buffer = await file.arrayBuffer();
        items.push({
          id: `${Date.now()}_${Math.random().toString(36).slice(2, 9)}`,
          siteKey,
          plantId: record[FIELDS.PLANT_ID] || "N/A",
          customer: record[FIELDS.CUSTOMER] || "",
          fileName: file.name,
          mimeType: file.type || "image/jpeg",
          size: file.size || buffer.byteLength,
          buffer,
          createdAt: new Date().toISOString()
        });
      }

      await new Promise((resolve, reject) => {
        const tx = this.db.transaction(this.storeName, "readwrite");
        const store = tx.objectStore(this.storeName);
        items.forEach(item => store.put(item));
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });

      await this.refreshStats();
      return items.length;
    }

    async getImages(record) {
      return this.getImagesByKey(getSiteImageKey(record));
    }

    async getImagesByKey(siteKey) {
      if (!this.db || !siteKey) return [];
      return new Promise((resolve) => {
        const tx = this.db.transaction(this.storeName, "readonly");
        const index = tx.objectStore(this.storeName).index("siteKey");
        const req = index.getAll(siteKey);
        req.onsuccess = () => {
          const res = (req.result || []).sort((a, b) => (a.createdAt || "").localeCompare(b.createdAt || ""));
          resolve(res);
        };
        req.onerror = () => resolve([]);
      });
    }

    async ensureReady() {
      if (this.db) return true;
      await this.init();
      return Boolean(this.db);
    }

    async getAllImages() {
      if (!(await this.ensureReady())) return [];
      return new Promise((resolve) => {
        const tx = this.db.transaction(this.storeName, "readonly");
        const req = tx.objectStore(this.storeName).getAll();
        req.onsuccess = () => resolve(req.result || []);
        req.onerror = () => resolve([]);
      });
    }

    async deleteImage(id) {
      if (!this.db) return;
      await new Promise((resolve) => {
        const tx = this.db.transaction(this.storeName, "readwrite");
        tx.objectStore(this.storeName).delete(id);
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      });
      await this.refreshStats();
    }

    async deleteBySiteKey(siteKey) {
      if (!this.db || !siteKey) return;
      const items = await this.getImagesByKey(siteKey);
      await new Promise((resolve) => {
        const tx = this.db.transaction([this.storeName, this.netMeterStoreName], "readwrite");
        const imgStore = tx.objectStore(this.storeName);
        items.forEach(item => imgStore.delete(item.id));
        tx.objectStore(this.netMeterStoreName).delete(siteKey);
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      });
      await this.refreshStats();
    }

    async migrateSiteKey(oldKey, newRecord) {
      const newKey = getSiteImageKey(newRecord);
      if (!this.db || !oldKey || oldKey === newKey) return;
      const items = await this.getImagesByKey(oldKey);
      const oldDoc = await this.getNetMeterDocByKey(oldKey);
      if (items.length === 0 && !oldDoc) return;
      await new Promise((resolve) => {
        const tx = this.db.transaction([this.storeName, this.netMeterStoreName], "readwrite");
        const imgStore = tx.objectStore(this.storeName);
        items.forEach(item => {
          item.siteKey = newKey;
          item.plantId = newRecord[FIELDS.PLANT_ID] || "N/A";
          item.customer = newRecord[FIELDS.CUSTOMER] || "";
          imgStore.put(item);
        });
        if (oldDoc) {
          const pdfStore = tx.objectStore(this.netMeterStoreName);
          pdfStore.delete(oldKey);
          oldDoc.siteKey = newKey;
          oldDoc.plantId = newRecord[FIELDS.PLANT_ID] || "N/A";
          oldDoc.customer = newRecord[FIELDS.CUSTOMER] || "";
          pdfStore.put(oldDoc);
        }
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      });
      await this.refreshStats();
    }

    async saveNetMeterDoc(record, file) {
      if (!this.db) {
        AppUI.showToast("Document storage (IndexedDB) is unavailable in this browser.", "danger");
        return false;
      }
      if (!file) return false;
      const isPdf = file.type === "application/pdf" || (file.name || "").toLowerCase().endsWith(".pdf");
      if (!isPdf) {
        AppUI.showToast("Please select a valid PDF file for the Net Meter document.", "danger");
        return false;
      }

      const siteKey = getSiteImageKey(record);
      const buffer = await file.arrayBuffer();
      const docRecord = {
        siteKey,
        plantId: record[FIELDS.PLANT_ID] || "N/A",
        customer: record[FIELDS.CUSTOMER] || "",
        fileName: file.name || "Net_Meter_Document.pdf",
        mimeType: "application/pdf",
        size: file.size || buffer.byteLength,
        buffer,
        createdAt: new Date().toISOString()
      };

      await new Promise((resolve, reject) => {
        const tx = this.db.transaction(this.netMeterStoreName, "readwrite");
        tx.objectStore(this.netMeterStoreName).put(docRecord);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });

      await this.refreshStats();
      return true;
    }

    async getNetMeterDoc(record) {
      return this.getNetMeterDocByKey(getSiteImageKey(record));
    }

    async getNetMeterDocByKey(siteKey) {
      if (!this.db || !siteKey) return null;
      return new Promise((resolve) => {
        const tx = this.db.transaction(this.netMeterStoreName, "readonly");
        const req = tx.objectStore(this.netMeterStoreName).get(siteKey);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => resolve(null);
      });
    }

    async getAllNetMeterDocs() {
      if (!(await this.ensureReady())) return [];
      return new Promise((resolve) => {
        const tx = this.db.transaction(this.netMeterStoreName, "readonly");
        const req = tx.objectStore(this.netMeterStoreName).getAll();
        req.onsuccess = () => resolve(req.result || []);
        req.onerror = () => resolve([]);
      });
    }

    async deleteNetMeterDoc(record) {
      const siteKey = getSiteImageKey(record);
      if (!this.db || !siteKey) return;
      await new Promise((resolve) => {
        const tx = this.db.transaction(this.netMeterStoreName, "readwrite");
        tx.objectStore(this.netMeterStoreName).delete(siteKey);
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      });
      await this.refreshStats();
    }

    async viewNetMeterDoc(record) {
      const doc = await this.getNetMeterDoc(record);
      if (!doc) {
        AppUI.showToast("No Net Meter PDF uploaded for this site yet.", "info");
        return;
      }
      const blob = new Blob([doc.buffer], { type: "application/pdf" });
      const url = URL.createObjectURL(blob);
      window.open(url, "_blank", "noopener");
      setTimeout(() => URL.revokeObjectURL(url), 60000);
    }

    async downloadNetMeterDoc(record) {
      const doc = await this.getNetMeterDoc(record);
      if (!doc) {
        AppUI.showToast("No Net Meter PDF uploaded for this site yet.", "info");
        return;
      }
      const blob = new Blob([doc.buffer], { type: "application/pdf" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${sanitizeFileName(record[FIELDS.PLANT_ID])}_${sanitizeFileName(record[FIELDS.CUSTOMER])}_NetMeter_${sanitizeFileName(doc.fileName)}`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1500);
      AppUI.showToast(`Downloaded ${doc.fileName}`, "success");
    }

    async downloadAllNetMeterDocs(records, zipPrefix = "All_Net_Meter_PDFs") {
      const allDocs = await this.getAllNetMeterDocs();
      if (allDocs.length === 0) {
        AppUI.showToast("No Net Meter PDF documents uploaded yet.", "info");
        return;
      }

      const keyToRecord = new Map();
      records.forEach(r => keyToRecord.set(getSiteImageKey(r), r));
      const matched = allDocs.filter(doc => keyToRecord.has(doc.siteKey));
      if (matched.length === 0) {
        AppUI.showToast("No Net Meter PDFs found for the selected sites.", "info");
        return;
      }

      if (typeof JSZip !== "undefined") {
        const zip = new JSZip();
        const usedNames = new Map();
        matched.forEach(doc => {
          const rec = keyToRecord.get(doc.siteKey);
          const baseName = sanitizeFileName(`${rec[FIELDS.PLANT_ID]} - ${rec[FIELDS.CUSTOMER]} - ${doc.fileName}`);
          const count = usedNames.get(baseName) || 0;
          usedNames.set(baseName, count + 1);
          const finalName = count === 0 ? baseName : `${count}_${baseName}`;
          zip.file(finalName, new Blob([doc.buffer], { type: "application/pdf" }));
        });
        const content = await zip.generateAsync({ type: "blob" });
        const url = URL.createObjectURL(content);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${zipPrefix}_${new Date().toISOString().split("T")[0]}.zip`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 2000);
        AppUI.showToast(`Downloaded ${matched.length} Net Meter PDF(s) as ZIP.`, "success");
      } else {
        matched.forEach((doc, idx) => {
          const rec = keyToRecord.get(doc.siteKey);
          setTimeout(() => this.downloadNetMeterDoc(rec), idx * 250);
        });
        AppUI.showToast(`Downloading ${matched.length} Net Meter PDF(s)...`, "success");
      }
    }

    toBlob(imgRecord) {
      return new Blob([imgRecord.buffer], { type: imgRecord.mimeType || "image/jpeg" });
    }

    downloadSingle(imgRecord, siteRecord = null) {
      const blob = this.toBlob(imgRecord);
      const url = URL.createObjectURL(blob);
      const prefix = siteRecord ? `${sanitizeFileName(siteRecord[FIELDS.PLANT_ID])}_` : "";
      const link = document.createElement("a");
      link.href = url;
      link.download = `${prefix}${sanitizeFileName(imgRecord.fileName)}`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    async downloadForSite(record) {
      const images = await this.getImages(record);
      if (images.length === 0) {
        AppUI.showToast("No photos found for this site.", "info");
        return;
      }
      if (images.length === 1) {
        this.downloadSingle(images[0], record);
        AppUI.showToast(`Downloaded ${images[0].fileName}`, "success");
        return;
      }

      if (typeof JSZip !== "undefined") {
        const zip = new JSZip();
        const usedNames = new Map();
        images.forEach(img => {
          const clean = sanitizeFileName(img.fileName);
          const count = usedNames.get(clean) || 0;
          usedNames.set(clean, count + 1);
          const finalName = count === 0 ? clean : `${count}_${clean}`;
          zip.file(finalName, this.toBlob(img));
        });
        const content = await zip.generateAsync({ type: "blob" });
        const url = URL.createObjectURL(content);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${sanitizeFileName(record[FIELDS.PLANT_ID])}_${sanitizeFileName(record[FIELDS.CUSTOMER])}_Photos.zip`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 1500);
        AppUI.showToast(`Downloaded ${images.length} photos as ZIP.`, "success");
      } else {
        images.forEach((img, idx) => {
          setTimeout(() => this.downloadSingle(img, record), idx * 250);
        });
        AppUI.showToast(`Downloading ${images.length} photos...`, "success");
      }
    }

    async downloadAllForRecords(records, zipPrefix = "All_Site_Photos") {
      const allImages = await this.getAllImages();
      if (allImages.length === 0) {
        AppUI.showToast("No site photos uploaded yet.", "info");
        return;
      }

      const keyToRecord = new Map();
      records.forEach(r => keyToRecord.set(getSiteImageKey(r), r));

      const matched = allImages.filter(img => keyToRecord.has(img.siteKey));
      if (matched.length === 0) {
        AppUI.showToast("No photos found for the selected sites.", "info");
        return;
      }

      if (typeof JSZip !== "undefined") {
        const zip = new JSZip();
        const folderCounts = new Map();
        const siteFolders = new Set();

        matched.forEach(img => {
          const rec = keyToRecord.get(img.siteKey);
          const folderName = sanitizeFileName(`${rec[FIELDS.PLANT_ID]} - ${rec[FIELDS.CUSTOMER]}`);
          siteFolders.add(folderName);
          const folder = zip.folder(folderName);
          const fileKey = `${folderName}/${img.fileName}`;
          const count = folderCounts.get(fileKey) || 0;
          folderCounts.set(fileKey, count + 1);
          const cleanName = sanitizeFileName(img.fileName);
          const finalName = count === 0 ? cleanName : `${count}_${cleanName}`;
          folder.file(finalName, this.toBlob(img));
        });

        const content = await zip.generateAsync({ type: "blob" });
        const url = URL.createObjectURL(content);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${zipPrefix}_${new Date().toISOString().split("T")[0]}.zip`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 2000);
        AppUI.showToast(`Downloaded ${matched.length} photos across ${siteFolders.size} site(s).`, "success");
      } else {
        matched.forEach((img, idx) => {
          const rec = keyToRecord.get(img.siteKey);
          setTimeout(() => this.downloadSingle(img, rec), idx * 250);
        });
        AppUI.showToast(`Downloading ${matched.length} photos...`, "success");
      }
    }

    async clearAllMedia() {
      if (!(await this.ensureReady())) return;
      await new Promise((resolve, reject) => {
        const tx = this.db.transaction([this.storeName, this.netMeterStoreName], "readwrite");
        tx.objectStore(this.storeName).clear();
        tx.objectStore(this.netMeterStoreName).clear();
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });
      await this.refreshStats();
    }

    putMediaRecord(storeName, record) {
      if (!this.db) return Promise.resolve();
      return new Promise((resolve, reject) => {
        const tx = this.db.transaction(storeName, "readwrite");
        tx.objectStore(storeName).put(record);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });
    }

    async restoreFromBackupZip(zipReader, manifest, onProgress = null) {
      if (!(await this.ensureReady())) {
        return { photosRestored: 0, pdfsRestored: 0, dbUnavailable: true };
      }
      const photos = Array.isArray(manifest && manifest.photos) ? manifest.photos : [];
      const docs = Array.isArray(manifest && manifest.netMeterDocs) ? manifest.netMeterDocs : [];
      const totalItems = photos.length + docs.length;
      let done = 0;

      await this.clearAllMedia();

      let photosRestored = 0;
      for (const meta of photos) {
        const buffer = meta && meta.archivePath ? await zipReader.readArrayBuffer(meta.archivePath) : null;
        if (buffer) {
          await this.putMediaRecord(this.storeName, {
            id: meta.id || `${Date.now()}_${Math.random().toString(36).slice(2, 9)}`,
            siteKey: meta.siteKey,
            plantId: meta.plantId || "N/A",
            customer: meta.customer || "",
            fileName: meta.fileName || "photo.jpg",
            mimeType: meta.mimeType || "image/jpeg",
            size: meta.size || buffer.byteLength,
            buffer,
            createdAt: meta.createdAt || new Date().toISOString()
          });
          photosRestored++;
        }
        done++;
        if (onProgress && totalItems > 0) onProgress(done, totalItems);
      }

      let pdfsRestored = 0;
      for (const meta of docs) {
        const buffer = meta && meta.archivePath ? await zipReader.readArrayBuffer(meta.archivePath) : null;
        if (buffer) {
          await this.putMediaRecord(this.netMeterStoreName, {
            siteKey: meta.siteKey,
            plantId: meta.plantId || "N/A",
            customer: meta.customer || "",
            fileName: meta.fileName || "Net_Meter_Document.pdf",
            mimeType: meta.mimeType || "application/pdf",
            size: meta.size || buffer.byteLength,
            buffer,
            createdAt: meta.createdAt || new Date().toISOString()
          });
          pdfsRestored++;
        }
        done++;
        if (onProgress && totalItems > 0) onProgress(done, totalItems);
      }

      await this.refreshStats();
      return { photosRestored, pdfsRestored, dbUnavailable: false };
    }
  }

  // ==========================================================================
  // 5. DATA MANAGER & PERSISTENCE
  // ==========================================================================
  class DataManager {
    constructor() {
      this.records = [];
      this.init();
    }

    init() {
      try {
        const stored = localStorage.getItem(STORAGE_KEY);
        if (stored) {
          const parsed = JSON.parse(stored);
          if (Array.isArray(parsed)) {
            this.records = parsed;
            return;
          }
        }
      } catch (err) {
        console.warn("Could not read from LocalStorage, falling back to seed data", err);
      }
      this.resetToSeed();
    }

    save() {
      try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(this.records));
      } catch (err) {
        console.error("Failed to save to LocalStorage", err);
      }
    }

    clearAll() {
      this.records = [];
      this.save();
    }

    resetToSeed() {
      // Deep clone seed records
      this.records = JSON.parse(JSON.stringify(SEED_DATA));
      this.save();
    }

    getAll() {
      return this.records;
    }

    get(index) {
      return this.records[index] || null;
    }

    add(record) {
      // Ensure default metadata
      if (!record._platform) record._platform = PLATFORMS.SINENG;
      if (!record._sourceWorksheet) record._sourceWorksheet = record._platform;
      if (!record._category) record._category = CATEGORIES.STANDARD;
      record._lastModified = new Date().toISOString();
      this.records.unshift(record);
      this.save();
      return this.records[0];
    }

    update(index, updatedRecord) {
      if (this.records[index]) {
        updatedRecord._lastModified = new Date().toISOString();
        this.records[index] = { ...this.records[index], ...updatedRecord };
        this.save();
        return this.records[index];
      }
      return null;
    }

    delete(index) {
      if (this.records[index]) {
        const removed = this.records.splice(index, 1);
        this.save();
        return removed[0];
      }
      return null;
    }

    calculateMetrics(recordSet = this.records) {
      let totalDC = 0;
      let totalAC = 0;
      let totalBatteryCap = 0;
      let totalBatteryPower = 0;
      let operationalCount = 0;
      let offlineCount = 0;
      let hybridCount = 0;
      let onGridCount = 0;
      let offGridCount = 0;
      let batterySystemsCount = 0;
      let threePhaseCount = 0;

      recordSet.forEach(r => {
        const dc = parseNumeric(r[FIELDS.DC_CAPACITY]);
        if (dc !== null) totalDC += dc;

        const ac = parseNumeric(r[FIELDS.INVERTER_CAPACITY]);
        if (ac !== null) totalAC += ac;

        const bCap = parseNumeric(r[FIELDS.BATTERY_CAPACITY]);
        if (bCap !== null) {
          totalBatteryCap += bCap;
          if (bCap > 0) batterySystemsCount++;
        }

        const bPow = parseNumeric(r[FIELDS.BATTERY_POWER]);
        if (bPow !== null) totalBatteryPower += bPow;

        const status = (r[FIELDS.SYSTEM_STATUS] || "").trim().toLowerCase();
        if (status === "operational" || status === "online") operationalCount++;
        else if (status === "offline") offlineCount++;

        const grid = (r[FIELDS.GRID_CONNECTION] || "").toLowerCase();
        if (grid.includes("hybrid")) hybridCount++;
        if (grid.includes("ongrid")) onGridCount++;
        if (grid.includes("offgrid")) offGridCount++;
        if (grid.includes("3p")) threePhaseCount++;
      });

      const overallRatio = totalAC > 0 ? totalDC / totalAC : 0;

      return {
        totalInstallations: recordSet.length,
        totalDC,
        totalAC,
        overallRatio,
        totalBatteryCap,
        totalBatteryPower,
        operationalCount,
        offlineCount,
        hybridCount,
        onGridCount,
        offGridCount,
        batterySystemsCount,
        threePhaseCount
      };
    }
  }

  // ==========================================================================
  // 6. SVG CHART RENDERING ENGINE (Pure Vanilla, Zero Node/Framework Dependency)
  // ==========================================================================
  class ChartEngine {
    static clear(containerId) {
      const el = document.getElementById(containerId);
      if (el) el.innerHTML = "";
    }

    /**
     * Render a professional horizontal/vertical bar chart with axes, grids, tooltips
     */
    static renderBarChart(containerId, data, options = {}) {
      const container = document.getElementById(containerId);
      if (!container) return;
      container.innerHTML = "";

      const width = container.clientWidth || 450;
      const height = options.height || 220;
      const padding = { top: 20, right: 20, bottom: 40, left: 60 };
      const chartWidth = width - padding.left - padding.right;
      const chartHeight = height - padding.top - padding.bottom;

      const maxVal = Math.max(...data.map(d => d.value), 1);
      const niceMax = Math.ceil(maxVal * 1.15);

      let svg = `<svg viewBox="0 0 ${width} ${height}" class="svg-chart" style="max-height: ${height}px;">`;

      // Horizontal grid lines (3 steps)
      for (let i = 0; i <= 3; i++) {
        const y = padding.top + chartHeight - (i / 3) * chartHeight;
        const gridVal = ((niceMax / 3) * i).toFixed(niceMax > 10 ? 0 : 1);
        svg += `<line x1="${padding.left}" y1="${y}" x2="${width - padding.right}" y2="${y}" stroke="#e2e8f0" stroke-dasharray="3,3"/>`;
        svg += `<text x="${padding.left - 8}" y="${y + 4}" font-size="10" fill="#64748b" text-anchor="end" font-family="JetBrains Mono">${gridVal}</text>`;
      }

      const barWidth = Math.min(chartWidth / (data.length * 1.8), 44);
      const gap = (chartWidth - barWidth * data.length) / (data.length + 1);

      data.forEach((d, idx) => {
        const x = padding.left + gap + idx * (barWidth + gap);
        const barHeight = Math.max((d.value / niceMax) * chartHeight, 2);
        const y = padding.top + chartHeight - barHeight;
        const color = d.color || "#0284c7";

        svg += `
          <g class="chart-bar" data-label="${escapeHTML(d.label)}" data-val="${d.value} ${options.unit || ''}">
            <rect x="${x}" y="${y}" width="${barWidth}" height="${barHeight}" rx="4" fill="${color}" />
            <text x="${x + barWidth / 2}" y="${y - 6}" font-size="10" font-weight="700" fill="#0f172a" text-anchor="middle" font-family="JetBrains Mono">
              ${d.value.toLocaleString()}
            </text>
            <text x="${x + barWidth / 2}" y="${padding.top + chartHeight + 18}" font-size="10" font-weight="500" fill="#475569" text-anchor="middle">
              ${escapeHTML(d.shortLabel || d.label)}
            </text>
          </g>
        `;
      });

      svg += `</svg>`;
      container.innerHTML = svg;
      ChartEngine.attachTooltips(container);
    }

    /**
     * Render Donut Chart with center summary
     */
    static renderDonutChart(containerId, data, options = {}) {
      const container = document.getElementById(containerId);
      if (!container) return;
      container.innerHTML = "";

      const width = container.clientWidth || 450;
      const height = options.height || 220;
      const radius = Math.min(width, height) / 2 - 25;
      const innerRadius = radius * 0.62;
      const cx = width / 2;
      const cy = height / 2;

      const total = data.reduce((acc, d) => acc + d.value, 0);
      if (total === 0) {
        container.innerHTML = `<div class="cell-dash" style="padding: 40px;">No data available</div>`;
        return;
      }

      let startAngle = 0;
      let svg = `<svg viewBox="0 0 ${width} ${height}" class="svg-chart" style="max-height: ${height}px;">`;

      data.forEach(d => {
        const sliceAngle = (d.value / total) * 2 * Math.PI;
        const endAngle = startAngle + sliceAngle;

        const x1 = cx + radius * Math.sin(startAngle);
        const y1 = cy - radius * Math.cos(startAngle);
        const x2 = cx + radius * Math.sin(endAngle);
        const y2 = cy - radius * Math.cos(endAngle);

        const x3 = cx + innerRadius * Math.sin(endAngle);
        const y3 = cy - innerRadius * Math.cos(endAngle);
        const x4 = cx + innerRadius * Math.sin(startAngle);
        const y4 = cy - innerRadius * Math.cos(startAngle);

        const largeArc = sliceAngle > Math.PI ? 1 : 0;
        const pathData = `M ${x1} ${y1} A ${radius} ${radius} 0 ${largeArc} 1 ${x2} ${y2} L ${x3} ${y3} A ${innerRadius} ${innerRadius} 0 ${largeArc} 0 ${x4} ${y4} Z`;

        const pct = ((d.value / total) * 100).toFixed(1);
        svg += `
          <path d="${pathData}" fill="${d.color}" class="chart-slice" data-label="${escapeHTML(d.label)}" data-val="${d.value} (${pct}%)" />
        `;
        startAngle = endAngle;
      });

      // Center text
      svg += `
        <text x="${cx}" y="${cy - 4}" font-size="18" font-weight="800" fill="#0f172a" text-anchor="middle" font-family="JetBrains Mono">${total}</text>
        <text x="${cx}" y="${cy + 14}" font-size="10" font-weight="600" fill="#64748b" text-anchor="middle">${options.centerLabel || 'Total'}</text>
      `;

      svg += `</svg>`;

      // Append legend
      let legend = `<div class="chart-legend-box">`;
      data.forEach(d => {
        const pct = ((d.value / total) * 100).toFixed(0);
        legend += `
          <div class="legend-item">
            <span class="legend-color-box" style="background-color: ${d.color};"></span>
            <span>${escapeHTML(d.label)} (<strong>${d.value}</strong> • ${pct}%)</span>
          </div>
        `;
      });
      legend += `</div>`;

      container.innerHTML = svg + legend;
      ChartEngine.attachTooltips(container);
    }

    /**
     * Render Area & Line Monthly Trend Chart
     */
    static renderTimelineChart(containerId, monthlyData, options = {}) {
      const container = document.getElementById(containerId);
      if (!container) return;
      container.innerHTML = "";

      const width = container.clientWidth || 900;
      const height = options.height || 260;
      const padding = { top: 30, right: 40, bottom: 50, left: 60 };
      const chartWidth = width - padding.left - padding.right;
      const chartHeight = height - padding.top - padding.bottom;

      if (!monthlyData || monthlyData.length === 0) return;

      const maxInstalls = Math.max(...monthlyData.map(m => m.installs), 1);
      const maxDC = Math.max(...monthlyData.map(m => m.dc), 1);

      let svg = `<svg viewBox="0 0 ${width} ${height}" class="svg-chart" style="max-height: ${height}px;">`;

      // Background grid lines
      for (let i = 0; i <= 4; i++) {
        const y = padding.top + chartHeight - (i / 4) * chartHeight;
        const instVal = Math.round((maxInstalls / 4) * i);
        svg += `<line x1="${padding.left}" y1="${y}" x2="${width - padding.right}" y2="${y}" stroke="#e2e8f0" stroke-dasharray="3,3"/>`;
        svg += `<text x="${padding.left - 8}" y="${y + 4}" font-size="10" fill="#64748b" text-anchor="end" font-family="JetBrains Mono">${instVal}</text>`;
      }

      const stepX = chartWidth / (monthlyData.length - 1 || 1);

      // Construct points for installs line & area
      const points = monthlyData.map((m, idx) => {
        const x = padding.left + idx * stepX;
        const y = padding.top + chartHeight - (m.installs / maxInstalls) * chartHeight;
        return { x, y, ...m };
      });

      // Area Path
      let areaD = `M ${points[0].x} ${padding.top + chartHeight} `;
      points.forEach(p => { areaD += `L ${p.x} ${p.y} `; });
      areaD += `L ${points[points.length - 1].x} ${padding.top + chartHeight} Z`;

      svg += `<defs>
        <linearGradient id="areaGrad" x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stop-color="#0284c7" stop-opacity="0.35"/>
          <stop offset="100%" stop-color="#0284c7" stop-opacity="0.0"/>
        </linearGradient>
      </defs>`;
      svg += `<path d="${areaD}" fill="url(#areaGrad)"/>`;

      // Line Path
      let lineD = `M ${points[0].x} ${points[0].y} `;
      for (let i = 1; i < points.length; i++) {
        lineD += `L ${points[i].x} ${points[i].y} `;
      }
      svg += `<path d="${lineD}" fill="none" stroke="#0284c7" stroke-width="3" stroke-linecap="round"/>`;

      // Points & Dates
      points.forEach(p => {
        svg += `
          <circle cx="${p.x}" cy="${p.y}" r="5" fill="#ffffff" stroke="#0284c7" stroke-width="2.5" class="chart-point" data-label="${escapeHTML(p.month)}" data-val="${p.installs} sites (${p.dc.toFixed(1)} kWp)"/>
          <text x="${p.x}" y="${padding.top + chartHeight + 20}" font-size="9" fill="#475569" text-anchor="middle" font-family="JetBrains Mono" transform="rotate(35, ${p.x}, ${padding.top + chartHeight + 20})">
            ${escapeHTML(p.month)}
          </text>
        `;
      });

      svg += `</svg>`;
      container.innerHTML = svg;
      ChartEngine.attachTooltips(container);
    }

    static attachTooltips(container) {
      let tooltip = container.querySelector('.chart-tooltip');
      if (!tooltip) {
        tooltip = document.createElement('div');
        tooltip.className = 'chart-tooltip';
        tooltip.style.display = 'none';
        container.appendChild(tooltip);
      }

      const elements = container.querySelectorAll('.chart-bar, .chart-slice, .chart-point');
      elements.forEach(el => {
        el.addEventListener('mouseenter', e => {
          const label = el.getAttribute('data-label');
          const val = el.getAttribute('data-val');
          tooltip.innerHTML = `<strong>${label}</strong>: ${val}`;
          tooltip.style.display = 'block';
        });

        el.addEventListener('mousemove', e => {
          const rect = container.getBoundingClientRect();
          tooltip.style.left = `${e.clientX - rect.left}px`;
          tooltip.style.top = `${e.clientY - rect.top}px`;
        });

        el.addEventListener('mouseleave', () => {
          tooltip.style.display = 'none';
        });
      });
    }
  }

  // ==========================================================================
  // 7. DISCREPANCY AUDITOR ENGINE
  // ==========================================================================
  class DiscrepancyAuditor {
    static analyze(records) {
      const live = app.dataManager.calculateMetrics(records);
      const hist = PORTFOLIO_SNAPSHOT;

      const deltaDC = live.totalDC - hist.totalDcCapacity;
      const deltaDCPct = (deltaDC / hist.totalDcCapacity) * 100;

      const deltaAC = live.totalAC - hist.totalInverterCapacity;
      const deltaACPct = (deltaAC / hist.totalInverterCapacity) * 100;

      const deltaRatio = live.overallRatio - hist.overallRatioCalculated;
      const deltaRatioPct = (deltaRatio / hist.overallRatioCalculated) * 100;

      const deltaStorage = live.totalBatteryCap - hist.totalStorageCapacity;
      const deltaStoragePct = (deltaStorage / hist.totalStorageCapacity) * 100;

      // Group records commissioned after Portfolio date 2026-07-21
      const snapshotDate = new Date("2026-07-21");
      const postSnapshotRecords = records.filter(r => {
        const d = new Date(r[FIELDS.COMMISSIONING_DATE]);
        return !isNaN(d) && d > snapshotDate;
      });

      // Group battery records
      const batteryRecords = records.filter(r => {
        const b = parseNumeric(r[FIELDS.BATTERY_CAPACITY]);
        return b !== null && b > 0;
      });

      return {
        hist,
        live,
        deltaDC,
        deltaDCPct,
        deltaAC,
        deltaACPct,
        deltaRatio,
        deltaRatioPct,
        deltaStorage,
        deltaStoragePct,
        postSnapshotRecords,
        batteryRecords
      };
    }
  }

  // ==========================================================================
  // 8. EXCEL SERVICE (High-Fidelity SheetJS Import & Export)
  // ==========================================================================
  class ExcelService {
    /**
     * Export complete 5-worksheet Excel workbook matching the original structure
     */
    static exportFullWorkbook(records) {
      if (typeof XLSX === "undefined") {
        AppUI.showToast("SheetJS library not loaded. Check internet connection.", "danger");
        return;
      }

      const wb = XLSX.utils.book_new();

      // Headers exact 12 columns
      const headers = [
        FIELDS.PLANT_ID,
        FIELDS.CUSTOMER,
        FIELDS.ADDRESS,
        FIELDS.COMMISSIONING_DATE,
        FIELDS.DC_CAPACITY,
        FIELDS.INVERTER_CAPACITY,
        FIELDS.DC_AC_RATIO,
        FIELDS.BATTERY_CAPACITY,
        FIELDS.BATTERY_POWER,
        FIELDS.GRID_CONNECTION,
        FIELDS.SYSTEM_STATUS,
        FIELDS.GRID_OPERATOR
      ];

      // 1. Sineng - EnjoySolar Worksheet
      const sinengMain = records.filter(r => r._platform === PLATFORMS.SINENG && r._category !== CATEGORIES.EPC_PARTNER);
      const sinengPartner = records.filter(r => r._platform === PLATFORMS.SINENG && r._category === CATEGORIES.EPC_PARTNER);
      
      const wsSinengData = [headers];
      sinengMain.forEach(r => {
        wsSinengData.push(headers.map(h => r[h] !== undefined ? r[h] : ""));
      });
      // Blank separator rows
      wsSinengData.push([]);
      wsSinengData.push(["EPC_Partner_Registry_Hybrid_Sineng"]);
      wsSinengData.push(headers);
      sinengPartner.forEach(r => {
        wsSinengData.push(headers.map(h => r[h] !== undefined ? r[h] : ""));
      });
      const wsSineng = XLSX.utils.aoa_to_sheet(wsSinengData);
      XLSX.utils.book_append_sheet(wb, wsSineng, PLATFORMS.SINENG);

      // 2. Huawei - FusionSolar Worksheet
      const huaweiMain = records.filter(r => r._platform === PLATFORMS.HUAWEI && r._category !== CATEGORIES.EPC_PARTNER);
      const huaweiPartner = records.filter(r => r._platform === PLATFORMS.HUAWEI && r._category === CATEGORIES.EPC_PARTNER);

      const wsHuaweiData = [headers];
      huaweiMain.forEach(r => {
        wsHuaweiData.push(headers.map(h => r[h] !== undefined ? r[h] : ""));
      });
      wsHuaweiData.push([]);
      wsHuaweiData.push(["EPC_Partner_Registry_Hybrid_Huawei"]);
      wsHuaweiData.push(headers);
      huaweiPartner.forEach(r => {
        wsHuaweiData.push(headers.map(h => r[h] !== undefined ? r[h] : ""));
      });
      const wsHuawei = XLSX.utils.aoa_to_sheet(wsHuaweiData);
      XLSX.utils.book_append_sheet(wb, wsHuawei, PLATFORMS.HUAWEI);

      // 3. Sungrow - iSolarCloud Worksheet
      const sungrowMain = records.filter(r => r._platform === PLATFORMS.SUNGROW && r._category !== CATEGORIES.EPC_PARTNER);
      const sungrowPartner = records.filter(r => r._platform === PLATFORMS.SUNGROW && r._category === CATEGORIES.EPC_PARTNER);
      const wsSungrowData = [headers];
      sungrowMain.forEach(r => {
        wsSungrowData.push(headers.map(h => r[h] !== undefined ? r[h] : ""));
      });
      if (sungrowPartner.length > 0) {
        wsSungrowData.push([]);
        wsSungrowData.push(["EPC_Partner_Registry_Hybrid_Sungrow"]);
        wsSungrowData.push(headers);
        sungrowPartner.forEach(r => {
          wsSungrowData.push(headers.map(h => r[h] !== undefined ? r[h] : ""));
        });
      }
      const wsSungrow = XLSX.utils.aoa_to_sheet(wsSungrowData);
      XLSX.utils.book_append_sheet(wb, wsSungrow, PLATFORMS.SUNGROW);

      // 4. Goodwe - SEMS+ Worksheet
      const goodweMain = records.filter(r => r._platform === PLATFORMS.GOODWE && r._category !== CATEGORIES.EPC_PARTNER);
      const goodwePartner = records.filter(r => r._platform === PLATFORMS.GOODWE && r._category === CATEGORIES.EPC_PARTNER);
      const wsGoodweData = [headers];
      goodweMain.forEach(r => {
        wsGoodweData.push(headers.map(h => r[h] !== undefined ? r[h] : ""));
      });
      if (goodwePartner.length > 0) {
        wsGoodweData.push([]);
        wsGoodweData.push(["EPC_Partner_Registry_Hybrid_Goodwe"]);
        wsGoodweData.push(headers);
        goodwePartner.forEach(r => {
          wsGoodweData.push(headers.map(h => r[h] !== undefined ? r[h] : ""));
        });
      }
      const wsGoodwe = XLSX.utils.aoa_to_sheet(wsGoodweData);
      XLSX.utils.book_append_sheet(wb, wsGoodwe, PLATFORMS.GOODWE);

      // 5. Portfolio Worksheet
      const live = app.dataManager.calculateMetrics(records);
      const wsPortfolioData = [
        ["Title:", PORTFOLIO_SNAPSHOT.title],
        ["Company / Division:", PORTFOLIO_SNAPSHOT.company],
        ["Document Version:", PORTFOLIO_SNAPSHOT.version],
        ["Last Updated:", PORTFOLIO_SNAPSHOT.lastUpdated],
        [],
        ["SYSTEM SUMMARY:"],
        ["Total Installed DC Capacity (kWp):", PORTFOLIO_SNAPSHOT.totalDcCapacity],
        ["Total Inverter Capacity (kW AC):", PORTFOLIO_SNAPSHOT.totalInverterCapacity],
        ["Fleet Overall DC/AC Ratio:", PORTFOLIO_SNAPSHOT.overallRatioCalculated],
        ["Total Energy Storage Capacity (kWh):", PORTFOLIO_SNAPSHOT.totalStorageCapacity],
        [],
        ["LIVE APPLICATION AUDIT RECONCILIATION:"],
        ["Live Calculated DC Capacity (kWp):", live.totalDC],
        ["Live Calculated Inverter Capacity (kW AC):", live.totalAC],
        ["Live Fleet DC/AC Ratio:", live.overallRatio],
        ["Live Total Energy Storage (kWh):", live.totalBatteryCap],
        ["Live Total Installations Count:", live.totalInstallations]
      ];
      const wsPortfolio = XLSX.utils.aoa_to_sheet(wsPortfolioData);
      XLSX.utils.book_append_sheet(wb, wsPortfolio, "Portfolio");

      // Save file
      const filename = "Solar PV & Battery Register.xlsx";
      XLSX.writeFile(wb, filename);
      AppUI.showToast(`Successfully exported ${filename}`, "success");
    }

    /**
     * Export records to CSV
     */
    static exportCSV(records, filename = "Solar_Installation_Register.csv") {
      const headers = [
        "Platform",
        "Category",
        FIELDS.PLANT_ID,
        FIELDS.CUSTOMER,
        FIELDS.ADDRESS,
        FIELDS.COMMISSIONING_DATE,
        FIELDS.DC_CAPACITY,
        FIELDS.INVERTER_CAPACITY,
        FIELDS.DC_AC_RATIO,
        FIELDS.BATTERY_CAPACITY,
        FIELDS.BATTERY_POWER,
        FIELDS.GRID_CONNECTION,
        FIELDS.SYSTEM_STATUS,
        FIELDS.GRID_OPERATOR
      ];

      const rows = [headers.map(h => `"${h.replace(/"/g, '""')}"`).join(",")];

      records.forEach(r => {
        const row = [
          r._platform || "",
          r._category || "",
          r[FIELDS.PLANT_ID] || "",
          r[FIELDS.CUSTOMER] || "",
          r[FIELDS.ADDRESS] || "",
          r[FIELDS.COMMISSIONING_DATE] || "",
          r[FIELDS.DC_CAPACITY] !== undefined ? r[FIELDS.DC_CAPACITY] : "",
          r[FIELDS.INVERTER_CAPACITY] !== undefined ? r[FIELDS.INVERTER_CAPACITY] : "",
          r[FIELDS.DC_AC_RATIO] !== undefined ? r[FIELDS.DC_AC_RATIO] : "",
          r[FIELDS.BATTERY_CAPACITY] !== undefined ? r[FIELDS.BATTERY_CAPACITY] : "",
          r[FIELDS.BATTERY_POWER] !== undefined ? r[FIELDS.BATTERY_POWER] : "",
          r[FIELDS.GRID_CONNECTION] || "",
          r[FIELDS.SYSTEM_STATUS] || "",
          r[FIELDS.GRID_OPERATOR] || ""
        ];
        rows.push(row.map(val => `"${String(val).replace(/"/g, '""')}"`).join(","));
      });

      const csvContent = "data:text/csv;charset=utf-8," + encodeURIComponent(rows.join("\n"));
      const link = document.createElement("a");
      link.setAttribute("href", csvContent);
      link.setAttribute("download", filename);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      AppUI.showToast(`Exported ${filename}`, "success");
    }

    /**
     * Parse uploaded Excel Workbook
     */
    static parseExcelFile(file, callback) {
      if (typeof XLSX === "undefined") {
        callback({ error: "SheetJS library is not available. Please ensure network connectivity." });
        return;
      }

      const reader = new FileReader();
      reader.onload = function (e) {
        try {
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, { type: 'array', cellDates: true });

          const results = {
            worksheets: workbook.SheetNames,
            importedRecords: [],
            warnings: [],
            errors: []
          };

          workbook.SheetNames.forEach(sheetName => {
            if (sheetName.toLowerCase().includes("portfolio")) {
              return; // Handled separately as summary
            }

            const sheet = workbook.Sheets[sheetName];
            const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });

            if (!rows || rows.length < 2) return;

            let currentTable = "Solar_Installation_Registry";
            let currentCategory = CATEGORIES.STANDARD;
            let headerIndices = null;

            // Map sheetName to Platform
            let platform = sheetName;
            if (sheetName.toLowerCase().includes("sineng")) platform = PLATFORMS.SINENG;
            else if (sheetName.toLowerCase().includes("huawei")) platform = PLATFORMS.HUAWEI;
            else if (sheetName.toLowerCase().includes("sungrow")) platform = PLATFORMS.SUNGROW;
            else if (sheetName.toLowerCase().includes("goodwe")) platform = PLATFORMS.GOODWE;

            for (let r = 0; r < rows.length; r++) {
              const row = rows[r];
              if (!row || row.length === 0 || row.every(cell => String(cell).trim() === "")) {
                continue;
              }

              // Check if row is a section title for EPC Partner
              const firstCell = String(row[0]).trim();
              if (firstCell.toLowerCase().includes("epc_partner") || firstCell.toLowerCase().includes("partner")) {
                currentTable = firstCell;
                currentCategory = CATEGORIES.EPC_PARTNER;
                headerIndices = null;
                continue;
              }

              // Check if row is a header row
              if (row.some(c => String(c).toLowerCase().includes("plant id"))) {
                headerIndices = {};
                row.forEach((colName, idx) => {
                  const cleaned = String(colName).trim();
                  if (cleaned) headerIndices[cleaned] = idx;
                });
                continue;
              }

              // Parse data row if headerIndices established
              if (headerIndices && headerIndices[FIELDS.PLANT_ID] !== undefined) {
                const getVal = (col) => {
                  const idx = headerIndices[col];
                  return idx !== undefined && row[idx] !== undefined ? row[idx] : "";
                };

                const plantId = String(getVal(FIELDS.PLANT_ID)).trim();
                const customer = String(getVal(FIELDS.CUSTOMER)).trim();

                if (!plantId && !customer) continue;

                // Normalize date if date object
                let commDate = getVal(FIELDS.COMMISSIONING_DATE);
                if (commDate instanceof Date) {
                  commDate = commDate.toISOString().split("T")[0];
                }

                const newRec = {
                  [FIELDS.PLANT_ID]: plantId || "N/A",
                  [FIELDS.CUSTOMER]: customer,
                  [FIELDS.ADDRESS]: String(getVal(FIELDS.ADDRESS)).trim() || "-",
                  [FIELDS.COMMISSIONING_DATE]: String(commDate).trim() || "-",
                  [FIELDS.DC_CAPACITY]: getVal(FIELDS.DC_CAPACITY),
                  [FIELDS.INVERTER_CAPACITY]: getVal(FIELDS.INVERTER_CAPACITY),
                  [FIELDS.DC_AC_RATIO]: getVal(FIELDS.DC_AC_RATIO) || "-",
                  [FIELDS.BATTERY_CAPACITY]: getVal(FIELDS.BATTERY_CAPACITY) || "-",
                  [FIELDS.BATTERY_POWER]: getVal(FIELDS.BATTERY_POWER) || "-",
                  [FIELDS.GRID_CONNECTION]: String(getVal(FIELDS.GRID_CONNECTION)).trim() || "1P - OnGrid",
                  [FIELDS.SYSTEM_STATUS]: String(getVal(FIELDS.SYSTEM_STATUS)).trim() || "Operational",
                  [FIELDS.GRID_OPERATOR]: String(getVal(FIELDS.GRID_OPERATOR)).trim(),
                  _platform: platform,
                  _sourceWorksheet: sheetName,
                  _sourceTable: currentTable,
                  _category: currentCategory
                };

                results.importedRecords.push(newRec);
              }
            }
          });

          callback(null, results);
        } catch (err) {
          callback({ error: `Failed to read file: ${err.message}` });
        }
      };

      reader.onerror = () => callback({ error: "File read error occurred." });
      reader.readAsArrayBuffer(file);
    }
  }

  // ==========================================================================
  // 9. FILTER & SEARCH ENGINE
  // ==========================================================================
  class FilterEngine {
    constructor() {
      this.state = {
        searchTerm: "",
        platform: "ALL",
        status: "ALL",
        operator: "ALL",
        gridConnection: "ALL",
        phase: "ALL",
        battery: "ALL",
        category: "ALL",
        dateFrom: "",
        dateTo: "",
        minDC: null,
        maxDC: null
      };

      this.sortField = "commissioningDate";
      this.sortOrder = "desc"; // 'asc' or 'desc'
      this.currentPage = 1;
      this.pageSize = 25;
    }

    setFilter(key, value) {
      this.state[key] = value;
      this.currentPage = 1; // Reset to first page
    }

    clearFilters() {
      this.state = {
        searchTerm: "",
        platform: "ALL",
        status: "ALL",
        operator: "ALL",
        gridConnection: "ALL",
        phase: "ALL",
        battery: "ALL",
        category: "ALL",
        dateFrom: "",
        dateTo: "",
        minDC: null,
        maxDC: null
      };
      this.currentPage = 1;
    }

    getActiveFilterCount() {
      let count = 0;
      if (this.state.gridConnection !== "ALL") count++;
      if (this.state.phase !== "ALL") count++;
      if (this.state.battery !== "ALL") count++;
      if (this.state.category !== "ALL") count++;
      if (this.state.dateFrom) count++;
      if (this.state.dateTo) count++;
      if (this.state.minDC !== null && this.state.minDC !== "") count++;
      if (this.state.maxDC !== null && this.state.maxDC !== "") count++;
      return count;
    }

    apply(records) {
      let filtered = records.filter(record => {
        // Platform
        if (this.state.platform !== "ALL" && record._platform !== this.state.platform) {
          return false;
        }

        // Status
        if (this.state.status !== "ALL") {
          const status = (record[FIELDS.SYSTEM_STATUS] || "").trim().toLowerCase();
          if (this.state.status === "ACTIVE_ALL") {
            if (status !== "operational" && status !== "online") return false;
          } else if (status !== this.state.status.toLowerCase()) {
            return false;
          }
        }

        // Operator
        if (this.state.operator !== "ALL") {
          const op = (record[FIELDS.GRID_OPERATOR] || "").trim();
          if (this.state.operator === "BLANK") {
            if (op !== "") return false;
          } else if (op.toUpperCase() !== this.state.operator.toUpperCase()) {
            return false;
          }
        }

        // Grid Connection
        if (this.state.gridConnection !== "ALL") {
          const grid = (record[FIELDS.GRID_CONNECTION] || "").trim();
          if (this.state.gridConnection === "HYBRID_ALL") {
            if (!grid.toLowerCase().includes("hybrid")) return false;
          } else if (this.state.gridConnection === "ONGRID_ALL") {
            if (!grid.toLowerCase().includes("ongrid")) return false;
          } else if (grid !== this.state.gridConnection) {
            return false;
          }
        }

        // Phase (1P or 3P)
        if (this.state.phase !== "ALL") {
          const grid = (record[FIELDS.GRID_CONNECTION] || "").toUpperCase();
          if (!grid.includes(this.state.phase.toUpperCase())) return false;
        }

        // Battery
        if (this.state.battery !== "ALL") {
          const bCap = parseNumeric(record[FIELDS.BATTERY_CAPACITY]);
          if (this.state.battery === "YES" && (bCap === null || bCap <= 0)) return false;
          if (this.state.battery === "NO" && (bCap !== null && bCap > 0)) return false;
        }

        // Category
        if (this.state.category !== "ALL") {
          if (record._category !== this.state.category) return false;
        }

        // Date Range
        if (this.state.dateFrom) {
          const recDate = record[FIELDS.COMMISSIONING_DATE];
          if (recDate < this.state.dateFrom) return false;
        }
        if (this.state.dateTo) {
          const recDate = record[FIELDS.COMMISSIONING_DATE];
          if (recDate > this.state.dateTo) return false;
        }

        // DC Capacity Range
        const dc = parseNumeric(record[FIELDS.DC_CAPACITY]);
        if (this.state.minDC !== null && this.state.minDC !== "") {
          const min = parseFloat(this.state.minDC);
          if (dc === null || dc < min) return false;
        }
        if (this.state.maxDC !== null && this.state.maxDC !== "") {
          const max = parseFloat(this.state.maxDC);
          if (dc === null || dc > max) return false;
        }

        // Full-Text Search across all 12 fields and platform
        if (this.state.searchTerm) {
          const term = this.state.searchTerm.toLowerCase().trim();
          const match = Object.values(FIELDS).some(f => {
            const val = record[f];
            return val !== null && val !== undefined && String(val).toLowerCase().includes(term);
          }) || (record._platform && record._platform.toLowerCase().includes(term))
             || (record._category && record._category.toLowerCase().includes(term))
             || (record._epcPartnerName && record._epcPartnerName.toLowerCase().includes(term))
             || (record._partnerContact && record._partnerContact.toLowerCase().includes(term));
          if (!match) return false;
        }

        return true;
      });

      // Sorting
      filtered.sort((a, b) => {
        let valA = this.getSortValue(a, this.sortField);
        let valB = this.getSortValue(b, this.sortField);

        if (valA === valB) return 0;
        if (valA === null || valA === undefined || valA === "-") return 1;
        if (valB === null || valB === undefined || valB === "-") return -1;

        if (typeof valA === "number" && typeof valB === "number") {
          return this.sortOrder === "asc" ? valA - valB : valB - valA;
        }

        const cmp = String(valA).localeCompare(String(valB));
        return this.sortOrder === "asc" ? cmp : -cmp;
      });

      return filtered;
    }

    getSortValue(record, fieldKey) {
      switch (fieldKey) {
        case "plantId": return record[FIELDS.PLANT_ID];
        case "customer": return record[FIELDS.CUSTOMER];
        case "address": return record[FIELDS.ADDRESS];
        case "commissioningDate": return record[FIELDS.COMMISSIONING_DATE];
        case "dcCapacity": return parseNumeric(record[FIELDS.DC_CAPACITY]);
        case "inverterCapacity": return parseNumeric(record[FIELDS.INVERTER_CAPACITY]);
        case "dcAcRatio": {
          const dc = parseNumeric(record[FIELDS.DC_CAPACITY]);
          const ac = parseNumeric(record[FIELDS.INVERTER_CAPACITY]);
          return (dc !== null && ac !== null && ac > 0) ? dc / ac : null;
        }
        case "batteryCapacity": return parseNumeric(record[FIELDS.BATTERY_CAPACITY]);
        case "batteryPower": return parseNumeric(record[FIELDS.BATTERY_POWER]);
        case "gridConnection": return record[FIELDS.GRID_CONNECTION];
        case "systemStatus": return record[FIELDS.SYSTEM_STATUS];
        case "gridOperator": return record[FIELDS.GRID_OPERATOR];
        default: return record[FIELDS.COMMISSIONING_DATE];
      }
    }
  }

  // ==========================================================================
  // 10. UI CONTROLLER & VIEW ROUTER
  // ==========================================================================
  class AppUI {
    static init() {
      // Setup elements, listeners, and start router
      AppUI.initFavicon();
      AppUI.pendingFormFiles = [];
      AppUI.pendingNetMeterFile = null;
      AppUI.pendingRemoveNetMeter = false;
      AppUI.lightboxState = { images: [], index: 0, record: null, activeUrl: null };
      AppUI.bindAuthGate();
      AppUI.bindNavigation();
      AppUI.bindSearchAndFilters();
      AppUI.bindModals();
      AppUI.bindLightbox();
      AppUI.bindImportExport();
      AppUI.bindTableSorting();
      AppUI.renderAll();

      app.imageManager.init().then(() => {
        AppUI.renderTable();
        AppUI.renderSettings();
        AppUI.updatePhotoExportMeta();
      });
    }

    static bindAuthGate() {
      const AUTH_KEY = "EPE_SOLAR_AUTH_SESSION";
      const gate = document.getElementById("loginGate");
      const appLayout = document.getElementById("appLayout");
      const form = document.getElementById("loginForm");
      const userInput = document.getElementById("loginUsername");
      const passInput = document.getElementById("loginPassword");
      const errBox = document.getElementById("loginError");
      const card = document.getElementById("loginCard");
      const eyeBtn = document.getElementById("btnToggleLoginPassword");
      const logoutBtn = document.getElementById("btnLogout");

      const showApp = () => {
        if (gate) gate.style.display = "none";
        if (appLayout) appLayout.style.display = "flex";
        AppUI.renderAll();
      };

      const showLogin = () => {
        if (appLayout) appLayout.style.display = "none";
        if (gate) gate.style.display = "flex";
        if (errBox) errBox.style.display = "none";
        if (form) form.reset();
        if (userInput) setTimeout(() => userInput.focus(), 50);
      };

      if (sessionStorage.getItem(AUTH_KEY) === "1") {
        showApp();
      } else {
        showLogin();
      }

      if (eyeBtn && passInput) {
        eyeBtn.onclick = () => {
          passInput.type = passInput.type === "password" ? "text" : "password";
        };
      }

      if (form) {
        form.onsubmit = (e) => {
          e.preventDefault();
          const username = (userInput ? userInput.value : "").trim();
          const password = passInput ? passInput.value : "";

          if (username === "EPE" && password === "EPE@123") {
            sessionStorage.setItem(AUTH_KEY, "1");
            if (errBox) errBox.style.display = "none";
            showApp();
            AppUI.showToast("Signed in successfully.", "success");
          } else {
            if (errBox) {
              errBox.textContent = "Invalid username or password. Please check and try again.";
              errBox.style.display = "block";
            }
            if (card) {
              card.classList.remove("shake");
              void card.offsetWidth;
              card.classList.add("shake");
            }
            if (passInput) {
              passInput.value = "";
              passInput.focus();
            }
          }
        };
      }

      if (logoutBtn) {
        logoutBtn.onclick = () => {
          sessionStorage.removeItem(AUTH_KEY);
          showLogin();
        };
      }
    }

    static initFavicon() {
      try {
        // Exact Eximius.svg paths with viewBox so 1129x1129 scales cleanly to 64x64 PNG even on file://
        const svgMarkup = `<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64" viewBox="0 0 1129 1129"><rect width="1129" height="1129" rx="180" fill="#FEFEFE"/><path d="M60,76c30.57-.21,61.13-.36,91.7-.46c3.61-.01,7.22-.02,10.83-.03c.36-.01,.36-.01,2.17-.01c11.64-.04,23.27-.11,34.9-.19c11.94-.09,23.87-.14,35.81-.16c6.7-.01,13.41-.04,20.11-.1c6.31-.06,12.62-.08,18.93-.07c2.32,0,4.63-.02,6.95-.05c17.51-.25,17.51-.25,22.7,3.03c2.05,2.26,3.47,4.35,4.9,7.04c.84,1.09,1.7,2.17,2.58,3.23c.74,.98,1.47,1.95,2.23,2.96c.86,1.12,1.71,2.25,2.57,3.37c.21,.29,.21,.29,1.31,1.73c2.16,2.82,4.36,5.61,6.56,8.4c6.01,7.63,11.97,15.3,17.93,22.97c1.83,2.35,3.65,4.69,5.47,7.03c5.2,6.67,10.39,13.35,15.54,20.06C368.4,161.54,373.7,168.27,379,175c5.71,7.25,11.41,14.51,17.03,21.84c3.55,4.63,7.13,9.24,10.72,13.85c.59,.76,1.18,1.51,1.79,2.29c1.82,2.34,3.64,4.68,5.46,7.02c13.4,17.2,13.4,17.2,19,24.5c8.1,10.55,16.27,21.05,24.5,31.5c8.81,11.19,17.55,22.43,26.19,33.75c5.26,6.9,10.59,13.74,15.96,20.54c6.17,7.81,12.31,15.64,18.37,23.54c7.84,10.21,15.76,20.37,23.73,30.48c3.79,4.82,7.54,9.65,11.27,14.52c3.64,4.74,7.31,9.45,10.98,14.17c4.01,5.16,8.02,10.32,12,15.5c6.29,8.2,12.65,16.35,19,24.5c13.4,17.2,13.4,17.2,19,24.5c6.29,8.2,12.64,16.35,19,24.5c.27,.35,.27,.35,1.67,2.14c1.52,1.95,3.05,3.91,4.58,5.86c.45,.58,.91,1.16,1.37,1.76c1.72,2.19,3.41,4.27,5.38,6.24c-.01,5.98-3.23,9.27-6.94,13.56c-1.19,1.43-2.39,2.85-3.58,4.28c-.59,.7-1.18,1.41-1.79,2.13c-2.35,2.83-4.59,5.73-6.81,8.66c-3.35,4.38-6.72,8.73-10.13,13.06c-8.89,11.29-17.72,22.63-26.44,34.06c-4.32,5.66-8.67,11.29-13.08,16.88c-3.7,4.69-7.38,9.4-11.04,14.12c-.59,.75-1.18,1.51-1.78,2.29c-1.8,2.32-3.61,4.64-5.41,6.96c-2.4,3.08-4.79,6.17-7.19,9.25c-.58,.75-1.16,1.5-1.76,2.27c-3.59,4.61-7.19,9.21-10.8,13.79c-3.79,4.82-7.54,9.65-11.27,14.52c-4.24,5.52-8.52,11.01-12.8,16.51c-3.47,4.46-6.93,8.93-10.37,13.41c-3.77,4.92-7.59,9.8-11.42,14.67c-7.92,10.06-15.78,20.17-23.58,30.33c-3.86,5.04-7.78,10.03-11.71,15.02c-3.06,3.89-6.09,7.8-9.1,11.73c-5.27,6.88-10.63,13.69-16,20.5c-12.17,15.45-24.25,30.98-36.22,46.59c-6.53,8.52-13.13,16.98-19.78,25.41c-12.17,15.45-24.25,30.98-36.22,46.59c-5.09,6.64-10.22,13.26-15.4,19.84c-5.55,7.05-11.06,14.14-16.56,21.23c-1.83,2.35-3.65,4.69-5.47,7.03c-7.75,9.95-15.46,19.91-23.12,29.93c-.22,.3-.22,.3-1.38,1.81c-.88,1.14-1.75,2.29-2.63,3.43c-1.66,2.17-3.29,4.21-5.22,6.14c-3.07,.19-6.05,.26-9.12,.24c-.96,0-1.92,0-2.9,.01c-3.23,0-6.46-.01-9.69-.02c-2.3,0-4.61,0-6.91,0c-6.28,0-12.56-.01-18.83-.03c-6.56-.01-13.11-.01-19.66-.01c-11.01-.01-22.01-.02-33.02-.04c-11.33-.02-22.67-.03-34-.04c-.7,0-1.4,0-2.12,0c-3.5,0-7.01-.01-10.51-.01c-29.08-.02-58.16-.06-87.24-.1c-.16-.49-.16-.49-1-3c1.27-2.21,1.27-2.21,3.25-4.81c.74-.98,1.48-1.96,2.25-2.97c.83-1.08,1.66-2.15,2.5-3.22c.42-.55,.85-1.09,1.29-1.66c2.74-3.53,5.52-7.05,8.3-10.56c2.25-2.84,4.49-5.68,6.72-8.53c.45-.57,.9-1.14,1.36-1.73c5.53-7.04,11.03-14.12,16.53-21.2c1.78-2.29,3.56-4.58,5.35-6.87c1.17-1.5,2.34-3.01,3.51-4.51c.29-.37,.29-.37,1.76-2.25c3.4-4.38,6.77-8.77,10.12-13.18c4.77-6.28,9.62-12.48,14.62-18.57c4.85-5.91,9.51-11.95,14.07-18.09c4.06-5.46,8.23-10.81,12.45-16.15c9.49-12.01,18.83-24.14,28.14-36.29c7.95-10.37,15.97-20.68,24.16-30.87c5.31-6.59,10.5-13.26,15.63-19.99c5.68-7.47,11.45-14.88,17.22-22.28c2.93-3.76,5.85-7.51,8.77-11.27c3.55-4.56,7.09-9.12,10.64-13.68c5.14-6.59,10.27-13.19,15.36-19.82c10.34-13.46,20.81-26.83,31.31-40.17c10.21-12.96,20.37-25.96,30.38-39.08c4.31-5.66,8.67-11.28,13.07-16.87c9.92-12.58,19.71-25.25,29.46-37.97c5.08-6.63,10.21-13.24,15.38-19.81c3.92-4.98,7.82-9.98,11.71-14.97c.29-.37,.29-.37,1.74-2.24c1.11-1.42,2.22-2.85,3.32-4.29c1.11-1.43,2.24-2.84,3.38-4.24c.55-.69,1.1-1.38,1.67-2.09c.49-.6,.99-1.21,1.5-1.83c1.4-2.51,1.42-4.11,1.08-6.94c-1.65-2.42-3.29-4.54-5.19-6.75c-1.11-1.34-2.22-2.68-3.33-4.03c-.29-.34-.29-.34-1.75-2.1c-2.79-3.41-5.44-6.92-8.1-10.43c-6.23-8.19-12.54-16.31-18.86-24.42c-2.93-3.76-5.85-7.51-8.77-11.27c-1.16-1.49-2.33-2.99-3.49-4.48c-2.37-3.06-4.74-6.11-7.12-9.16c-5.28-6.8-10.56-13.59-15.89-20.36c-8.29-10.53-16.53-21.11-24.69-31.75c-3.77-4.92-7.59-9.81-11.43-14.68c-5.55-7.05-11.06-14.14-16.56-21.23c-1.83-2.35-3.65-4.69-5.47-7.03c-5.13-6.59-10.26-13.18-15.35-19.81c-8.1-10.55-16.27-21.05-24.5-31.5c-9.04-11.48-17.99-23.02-26.89-34.61c-4.9-6.38-9.85-12.71-14.8-19.06c-3.52-4.52-7.03-9.04-10.55-13.57c-2.97-3.81-5.93-7.62-8.9-11.44c-7.22-9.27-14.42-18.57-21.58-27.91c-5.09-6.64-10.21-13.25-15.39-19.83c-8.67-11.01-17.25-22.08-25.78-33.19c-4.9-6.37-9.85-12.7-14.78-19.04c-1.82-2.34-3.64-4.67-5.45-7.01c-5.41-6.96-10.82-13.91-16.25-20.84c-.45-.57-.89-1.13-1.34-1.71c-2.05-2.61-4.12-5.19-6.25-7.74c-.73-.88-1.47-1.76-2.23-2.67c-.32-.38-.32-.38-1.95-2.29C60,80,60,80,60,76Z" fill="#000000"/><path d="M752,658c3.16,1.36,4.89,2.76,6.96,5.5c.55,.71,1.09,1.43,1.66,2.16c.58,.77,1.16,1.54,1.76,2.34c1.25,1.64,2.5,3.28,3.75,4.92c.64,.84,1.28,1.68,1.94,2.55c3.03,3.97,6.11,7.91,9.18,11.84c4.73,6.08,9.44,12.19,14.14,18.3c3.12,4.06,6.27,8.1,9.42,12.14c6.29,8.07,12.52,16.2,18.73,24.33c6.05,7.93,12.15,15.81,18.27,23.67c4.59,5.89,9.16,11.81,13.69,17.75c9.01,11.81,18.14,23.51,27.32,35.18c5.49,6.98,10.93,13.99,16.38,21.01c2.93,3.77,5.87,7.54,8.8,11.31c1.17,1.5,2.33,3,3.5,4.5c.29,.37,.29,.37,1.75,2.25C925,878,940.75,898.25,956.5,918.5c.58,.74,1.16,1.49,1.75,2.25c1.16,1.5,2.33,2.99,3.49,4.49c2.97,3.81,5.93,7.62,8.9,11.44c5.14,6.59,10.27,13.19,15.36,19.82c8.1,10.55,16.27,21.05,24.5,31.5c10.33,13.12,20.56,26.33,30.72,39.59c6.53,8.52,13.13,16.98,19.78,25.41c6.12,7.78,12.23,15.57,18.31,23.38c.58,.73,1.15,1.47,1.74,2.23c1.11,1.42,2.22,2.85,3.32,4.29c1.11,1.43,2.25,2.85,3.42,4.24c.56,.69,1.11,1.38,1.69,2.09c.51,.6,1.02,1.21,1.54,1.83c1.33,2.62,.64,4.15-.02,6.94c-29.98,.07-59.96,.12-89.94,.15c-3.54,.01-7.08,.01-10.62,.01c-.7,.01-1.4,.01-2.13,.01c-11.41,.01-22.82,.03-34.23,.06c-11.71,.03-23.41,.05-35.12,.05c-6.57,.01-13.15,.02-19.73,.04c-6.18,.02-12.37,.02-18.55,.02c-2.28,0-4.55,.01-6.82,.02c-3.1,.01-6.2,.01-9.3,0c-.9,.01-1.81,.02-2.74,.03c-5.63-.04-9.2-.77-13.33-4.9c-.41-.53-.83-1.06-1.25-1.61c-.48-.6-.95-1.2-1.44-1.82c-.49-.64-.98-1.28-1.49-1.93c-.52-.67-1.04-1.34-1.58-2.03c-1.59-2.02-3.16-4.06-4.73-6.1c-.88-1.14-1.77-2.28-2.65-3.42c-2.46-3.19-4.91-6.38-7.35-9.58c-1.64-2.15-3.29-4.29-4.94-6.44c-.41-.53-.82-1.07-1.24-1.62c-3.08-4-6.19-7.97-9.32-11.94c-5.64-7.16-11.19-14.37-16.73-21.6c-6.53-8.52-13.13-16.97-19.77-25.4c-12.17-15.45-24.25-30.98-36.22-46.59c-6.53-8.52-13.13-16.98-19.78-25.41c-5.71-7.25-11.41-14.5-17.02-21.82c-3.64-4.75-7.31-9.46-10.98-14.18c-4.08-5.24-8.15-10.48-12.19-15.75C674.6,869.46,669.3,862.73,664,856c-16.05-20.37-16.05-20.37-23.28-29.81c-1.22-1.55-2.48-3.07-3.77-4.56c-.66-.78-1.32-1.56-2-2.36c-.61-.7-1.22-1.4-1.85-2.12c-1.1-2.15-1.1-2.15-.46-4.68c1.25-2.27,2.52-4.24,4.13-6.26c.55-.71,1.1-1.41,1.67-2.14c.3-.37,.3-.37,1.81-2.26c1.27-1.61,2.54-3.22,3.81-4.83c.33-.42,.33-.42,1.98-2.5c3.09-3.91,6.15-7.85,9.21-11.79c.58-.75,1.17-1.5,1.77-2.28c5.02-6.45,10-12.93,14.98-19.41c6.25-8.14,12.52-16.25,18.83-24.35c4.2-5.4,8.39-10.83,12.56-16.26c3.12-4.06,6.27-8.1,9.42-12.14c4.59-5.89,9.16-11.81,13.69-17.75c4.64-6.08,9.31-12.14,14-18.19c.58-.74,1.15-1.48,1.74-2.25c3.18-4.08,6.42-8.1,9.76-12.06Z" fill="#000000"/><path d="M761.41,75.74c.91,.01,1.82,.01,2.75,.02c.48,0,.48,0,2.92-.01c3.24,0,6.48,.01,9.72,.02c2.31,0,4.63,0,6.95,0c6.3,0,12.6,.01,18.91,.03c6.58,.01,13.16,.01,19.74,.01c11.05,.01,22.1,.02,33.15,.04c11.39,.02,22.77,.03,34.16,.04c.7,0,1.4,0,2.12,0c3.52,0,7.04,.01,10.56,.01c29.2,.02,58.41,.06,87.61,.1c-.78,5.04-3.02,7.93-6.25,11.75c-1.1,1.34-2.2,2.68-3.3,4.02c-.29,.35-.29,.35-1.73,2.11c-2.79,3.44-5.48,6.97-8.16,10.5c-.54,.7-1.07,1.41-1.63,2.14c-1.64,2.16-3.29,4.32-4.93,6.48c-6.8,8.95-13.64,17.86-20.69,26.61c-4.45,5.54-8.78,11.15-13.09,16.8c-2.07,2.7-4.14,5.39-6.22,8.09c-2.45,3.19-4.91,6.38-7.36,9.57c-9.06,11.8-18.19,23.55-27.39,35.24c-5.14,6.53-10.2,13.1-15.25,19.69c-12,15.64-24.12,31.18-36.31,46.67c-7.94,10.08-15.82,20.2-23.69,30.33c-6.92,8.91-13.85,17.82-20.82,26.68c-5.48,6.96-10.9,13.95-16.33,20.94c-1.92,2.47-3.83,4.93-5.75,7.39c-.63,.81-1.27,1.63-1.92,2.47c-1.22,1.56-2.43,3.12-3.65,4.68c-.55,.71-1.1,1.42-1.67,2.14c-.24,.31-.24,.31-1.46,1.88c-1.48,1.93-2.94,3.87-4.4,5.82c-2.16-.07-2.16-.07-5-1c-2.01-2.28-3.71-4.46-5.44-6.94c-1.06-1.47-2.12-2.94-3.19-4.41c-.27-.38-.27-.38-1.67-2.32c-2.77-3.8-5.67-7.5-8.57-11.2c-1.19-1.53-2.38-3.05-3.56-4.57c-1.77-2.26-3.54-4.52-5.31-6.79c-6.7-8.56-13.33-17.17-19.82-25.89c-5.16-6.93-10.47-13.7-15.95-20.37c-3.83-4.66-7.48-9.43-11.07-14.28c-2.97-4-6.04-7.92-9.11-11.85c-.59-.77-1.18-1.53-1.79-2.31c-1.84-2.36-3.68-4.71-5.52-7.07c-3.6-4.61-7.2-9.22-10.77-13.85c-2.02-2.61-4.07-5.2-6.14-7.77c-.85-1.06-1.69-2.13-2.53-3.19c-.72-.9-1.44-1.79-2.18-2.71C639,229,639,229,639.24,226.59c.81-2.76,1.77-4.32,3.57-6.56c.58-.73,1.15-1.46,1.75-2.21c.31-.38,.31-.38,1.88-2.32c1.28-1.62,2.57-3.24,3.86-4.86c.63-.79,1.26-1.58,1.92-2.4c2.36-2.97,4.67-5.97,6.97-8.99c3.33-4.33,6.68-8.64,10.06-12.94c9.26-11.76,18.48-23.55,27.43-35.56c4.05-5.42,8.22-10.76,12.42-16.07c3.26-4.13,6.49-8.28,9.71-12.43c.59-.76,1.18-1.51,1.78-2.29c1.21-1.55,2.41-3.1,3.61-4.64c1.78-2.29,3.56-4.58,5.35-6.87c6.5-8.35,12.97-16.71,19.36-25.15c.51-.66,1.02-1.33,1.54-2.02c.45-.59,.89-1.17,1.35-1.78c3-3.75,4.87-3.74,9.61-3.76Z" fill="#000000"/></svg>`;
        const img = new Image();
        img.onload = () => {
          const canvas = document.createElement("canvas");
          canvas.width = 64;
          canvas.height = 64;
          const ctx = canvas.getContext("2d");
          ctx.drawImage(img, 0, 0, 64, 64);
          const pngUrl = canvas.toDataURL("image/png");
          document.querySelectorAll("link[rel*='icon']").forEach(el => el.remove());
          const link = document.createElement("link");
          link.id = "appFavicon";
          link.type = "image/png";
          link.rel = "icon";
          link.href = pngUrl;
          document.head.appendChild(link);
        };
        img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svgMarkup);
      } catch (err) {
        console.warn("Could not initialize PNG favicon", err);
      }
    }

    static renderAll() {
      AppUI.renderSidebarCounters();
      AppUI.renderDashboard();
      AppUI.renderIssuesView();
      AppUI.renderTable();
      AppUI.renderPortfolioAudit();
      AppUI.renderAnalytics();
      AppUI.renderSettings();
    }

    static showToast(message, type = "info") {
      const container = document.getElementById("toastContainer");
      if (!container) return;

      const toast = document.createElement("div");
      toast.className = `toast toast-${type}`;
      toast.innerHTML = `
        <div style="flex: 1;">${escapeHTML(message)}</div>
        <button style="background: none; border: none; font-size: 16px; cursor: pointer; color: inherit;">&times;</button>
      `;

      toast.querySelector("button").onclick = () => toast.remove();
      container.appendChild(toast);

      setTimeout(() => {
        if (toast.parentNode) toast.remove();
      }, 4500);
    }

    // ------------------------------------------------------------------------
    // Navigation & View Routing
    // ------------------------------------------------------------------------
    static bindNavigation() {
      window.addEventListener("hashchange", () => AppUI.handleRoute());
      AppUI.handleRoute();

      // Mobile sidebar toggles
      const btnOpen = document.getElementById("btnSidebarOpen");
      const btnClose = document.getElementById("btnSidebarClose");
      const sidebar = document.getElementById("sidebar");

      if (btnOpen && sidebar) {
        btnOpen.onclick = () => sidebar.classList.add("open");
      }
      if (btnClose && sidebar) {
        btnClose.onclick = () => sidebar.classList.remove("open");
      }

      // Banner Audit Button
      const btnBannerAudit = document.getElementById("btnBannerAudit");
      if (btnBannerAudit) {
        btnBannerAudit.onclick = () => {
          window.location.hash = "#portfolio";
        };
      }

      // Fleet bar items navigation
      document.querySelectorAll("[data-navigate]").forEach(el => {
        el.addEventListener("click", () => {
          const target = el.getAttribute("data-navigate");
          window.location.hash = `#${target}`;
        });
      });

      // Prevent card navigation when clicking OEM Portal Login link
      document.querySelectorAll(".btn-portal-login").forEach(btn => {
        btn.addEventListener("click", (e) => {
          e.stopPropagation();
        });
      });

      // All 10 KPI cards drill-down navigation
      document.querySelectorAll(".kpi-card[data-kpi]").forEach(card => {
        card.addEventListener("click", () => {
          const kpi = card.getAttribute("data-kpi");
          AppUI.handleKpiClick(kpi);
        });
      });

      // Issues view header buttons
      const btnBackDash = document.getElementById("btnBackToDashboardFromIssues");
      if (btnBackDash) {
        btnBackDash.onclick = () => {
          window.location.hash = "#dashboard";
        };
      }

      const btnOpenOfflineTable = document.getElementById("btnOpenOfflineInTable");
      if (btnOpenOfflineTable) {
        btnOpenOfflineTable.onclick = () => {
          app.filterEngine.clearFilters();
          app.filterEngine.setFilter("status", "Offline");
          AppUI.syncFilterControls();
          window.location.hash = "#all";
        };
      }
    }

    static handleKpiClick(kpi) {
      if (kpi === "offline") {
        window.location.hash = "#issues";
        return;
      }

      app.filterEngine.clearFilters();
      app.filterEngine.sortField = "commissioningDate";
      app.filterEngine.sortOrder = "desc";

      let customTitle = null;
      let customSub = null;
      let expandAdv = false;

      switch (kpi) {
        case "total-installs":
          customTitle = "All Solar Installations";
          customSub = "Complete register of all solar PV & energy storage sites";
          break;
        case "dc-capacity":
          app.filterEngine.sortField = "dcCapacity";
          app.filterEngine.sortOrder = "desc";
          customTitle = "Installations by DC Capacity (kWp)";
          customSub = "All sites ranked from highest to lowest PV generator DC capacity";
          break;
        case "ac-capacity":
          app.filterEngine.sortField = "inverterCapacity";
          app.filterEngine.sortOrder = "desc";
          customTitle = "Installations by Inverter AC Capacity";
          customSub = "All sites ranked from highest to lowest nominal inverter AC rating";
          break;
        case "ratio":
          app.filterEngine.sortField = "dcAcRatio";
          app.filterEngine.sortOrder = "desc";
          customTitle = "Installations by DC/AC Ratio";
          customSub = "Fleet systems sorted by DC-to-AC sizing ratio";
          break;
        case "battery-cap":
          app.filterEngine.setFilter("battery", "YES");
          app.filterEngine.sortField = "batteryCapacity";
          app.filterEngine.sortOrder = "desc";
          customTitle = "Battery Storage Equipped Sites (kWh)";
          customSub = "All installations with battery energy storage sorted by kWh capacity";
          expandAdv = true;
          break;
        case "battery-pow":
          app.filterEngine.setFilter("battery", "YES");
          app.filterEngine.sortField = "batteryPower";
          app.filterEngine.sortOrder = "desc";
          customTitle = "Battery Storage Sites by Discharge Power (kW)";
          customSub = "All battery-equipped sites ranked by inverter discharge power";
          expandAdv = true;
          break;
        case "operational":
          app.filterEngine.setFilter("status", "ACTIVE_ALL");
          customTitle = "Operational & Online Systems";
          customSub = "All active solar installations currently operating normally";
          break;
        case "hybrid":
          app.filterEngine.setFilter("gridConnection", "HYBRID_ALL");
          customTitle = "Hybrid Energy Systems";
          customSub = "All OnGrid / OffGrid hybrid solar + storage installations";
          expandAdv = true;
          break;
        case "topology":
          app.filterEngine.setFilter("gridConnection", "ONGRID_ALL");
          app.filterEngine.sortField = "gridConnection";
          app.filterEngine.sortOrder = "asc";
          customTitle = "OnGrid & Grid Topology Breakdown";
          customSub = "All OnGrid installations grouped by 1-Phase and 3-Phase grid connection";
          expandAdv = true;
          break;
      }

      AppUI.syncFilterControls();
      const advRow = document.getElementById("secondaryFilterRow");
      if (advRow) advRow.style.display = expandAdv ? "grid" : "none";

      // Update table header sort arrows
      document.querySelectorAll(".th-sortable").forEach(el => {
        el.classList.remove("sort-asc", "sort-desc");
        if (el.getAttribute("data-sort") === app.filterEngine.sortField) {
          el.classList.add(app.filterEngine.sortOrder === "asc" ? "sort-asc" : "sort-desc");
        }
      });

      AppUI.pendingKpiMeta = customTitle ? { title: customTitle, sub: customSub } : null;

      if (window.location.hash === "#all") {
        AppUI.handleRoute();
      } else {
        window.location.hash = "#all";
      }
    }

    static handleRoute() {
      const hash = window.location.hash.replace("#", "") || "dashboard";
      const validViews = ["dashboard", "issues", "all", "sineng", "huawei", "sungrow", "goodwe", "epc-partners", "portfolio", "analytics", "import-export", "settings"];
      const currentRoute = validViews.includes(hash) ? hash : "dashboard";

      // Update Nav active classes
      document.querySelectorAll(".sidebar-nav .nav-item").forEach(item => {
        const view = item.getAttribute("data-view");
        item.classList.toggle("active", view === currentRoute);
      });

      // Close mobile sidebar if open
      const sidebar = document.getElementById("sidebar");
      if (sidebar) sidebar.classList.remove("open");

      // Hide all views, display targeted view
      document.querySelectorAll(".view-section").forEach(sec => sec.classList.remove("active"));

      const titleEl = document.getElementById("currentViewTitle");

      if (["all", "sineng", "huawei", "sungrow", "goodwe", "epc-partners"].includes(currentRoute)) {
        document.getElementById("view-installations").classList.add("active");
        AppUI.setupTableRoute(currentRoute);
      } else {
        const targetSection = document.getElementById(`view-${currentRoute}`);
        if (targetSection) targetSection.classList.add("active");
        if (titleEl) {
          titleEl.textContent = currentRoute === "issues"
            ? "Offline Systems & Issues"
            : currentRoute.charAt(0).toUpperCase() + currentRoute.slice(1).replace("-", " ");
        }
      }

      window.scrollTo(0, 0);
    }

    static setupTableRoute(route) {
      const pageTitle = document.getElementById("tablePageTitle");
      const pageSub = document.getElementById("tablePageSubtitle");
      const filterPlatform = document.getElementById("filterPlatform");
      const filterCat = document.getElementById("filterCategory");
      const epcBanner = document.getElementById("epcPartnerBanner");
      const addBtnLabel = document.getElementById("btnAddNewRecordFromTableLabel");
      const oemPortalBtn = document.getElementById("btnOpenOemPortal");
      const oemPortalLabel = document.getElementById("btnOpenOemPortalLabel");
      const all = app.dataManager.getAll();

      const OEM_PORTAL_URLS = {
        sineng: { url: "https://eu.enjoysolar.si-neng.com/#/login", label: "EnjoySolar Login" },
        huawei: { url: "https://intl.fusionsolar.huawei.com/pvmswebsite/login/build/index.html#/home/list", label: "FusionSolar Login" },
        sungrow: { url: "https://web3.isolarcloud.com.hk/#/login", label: "iSolarCloud Login" },
        goodwe: { url: "https://www.semsportal.com/home/login", label: "SEMS+ Login" }
      };

      if (epcBanner) epcBanner.style.display = "none";
      if (addBtnLabel) addBtnLabel.textContent = "Add Installation";
      if (oemPortalBtn) {
        const portalInfo = OEM_PORTAL_URLS[route];
        if (portalInfo) {
          oemPortalBtn.href = portalInfo.url;
          oemPortalBtn.style.display = "inline-flex";
          if (oemPortalLabel) oemPortalLabel.textContent = portalInfo.label;
        } else {
          oemPortalBtn.style.display = "none";
        }
      }

      if (route === "all") {
        if (AppUI.pendingKpiMeta) {
          pageTitle.textContent = AppUI.pendingKpiMeta.title;
          pageSub.textContent = AppUI.pendingKpiMeta.sub;
          AppUI.pendingKpiMeta = null;
        } else {
          pageTitle.textContent = "All Solar Installations";
          pageSub.textContent = `Complete enterprise register across all 4 OEM portals and partner tables (${all.length} records)`;
        }
        app.filterEngine.setFilter("platform", "ALL");
        app.filterEngine.setFilter("category", "ALL");
      } else if (route === "sineng") {
        const count = all.filter(r => r._platform === PLATFORMS.SINENG).length;
        pageTitle.textContent = "Sineng - EnjoySolar Portal";
        pageSub.textContent = `${count} Registered installation(s) (including EPC Partner table)`;
        app.filterEngine.setFilter("platform", PLATFORMS.SINENG);
        app.filterEngine.setFilter("category", "ALL");
      } else if (route === "huawei") {
        const count = all.filter(r => r._platform === PLATFORMS.HUAWEI).length;
        pageTitle.textContent = "Huawei - FusionSolar Portal";
        pageSub.textContent = `${count} Registered installation(s) (including EPC Partner table)`;
        app.filterEngine.setFilter("platform", PLATFORMS.HUAWEI);
        app.filterEngine.setFilter("category", "ALL");
      } else if (route === "sungrow") {
        const count = all.filter(r => r._platform === PLATFORMS.SUNGROW).length;
        pageTitle.textContent = "Sungrow - iSolarCloud Portal";
        pageSub.textContent = `${count} Registered installation(s)`;
        app.filterEngine.setFilter("platform", PLATFORMS.SUNGROW);
        app.filterEngine.setFilter("category", "ALL");
      } else if (route === "goodwe") {
        const count = all.filter(r => r._platform === PLATFORMS.GOODWE).length;
        pageTitle.textContent = "Goodwe - SEMS+ Portal";
        pageSub.textContent = `${count} Registered commercial installation(s)`;
        app.filterEngine.setFilter("platform", PLATFORMS.GOODWE);
        app.filterEngine.setFilter("category", "ALL");
      } else if (route === "epc-partners") {
        const epcCount = all.filter(r => r._category === CATEGORIES.EPC_PARTNER).length;
        pageTitle.textContent = "EPC Partner Registry";
        pageSub.textContent = `EPE & EPC hybrid partner installations — ${epcCount} partner record(s) registered`;
        app.filterEngine.setFilter("platform", "ALL");
        app.filterEngine.setFilter("category", CATEGORIES.EPC_PARTNER);
        if (epcBanner) epcBanner.style.display = "flex";
        if (addBtnLabel) addBtnLabel.textContent = "Add EPE Partner";
      }

      if (filterPlatform) filterPlatform.value = app.filterEngine.state.platform;
      if (filterCat) filterCat.value = app.filterEngine.state.category;
      AppUI.syncFilterControls();
      AppUI.renderEpcPartnerBanner();
      document.getElementById("currentViewTitle").textContent = pageTitle.textContent;
      AppUI.renderTable();
    }

    static renderEpcPartnerBanner() {
      const banner = document.getElementById("epcPartnerBanner");
      const countEl = document.getElementById("epcPartnerBannerCount");
      const chipsRow = document.getElementById("epcPartnerChipsRow");
      if (!banner || !chipsRow) return;

      const route = window.location.hash.replace("#", "") || "dashboard";
      if (route !== "epc-partners") {
        banner.style.display = "none";
        return;
      }

      banner.style.display = "flex";
      const epcRecords = app.dataManager.getAll().filter(r => r._category === CATEGORIES.EPC_PARTNER);
      if (countEl) {
        countEl.textContent = `${epcRecords.length} ${epcRecords.length === 1 ? "Record" : "Records"}`;
      }
      const pageSub = document.getElementById("tablePageSubtitle");
      if (pageSub) {
        pageSub.textContent = `EPE & EPC hybrid partner installations — ${epcRecords.length} partner record(s) registered`;
      }

      // Collect unique partner labels (prefer _epcPartnerName if set, else Customer name)
      const labelCounts = new Map();
      epcRecords.forEach(r => {
        const label = (r._epcPartnerName && r._epcPartnerName.trim()) || (r[FIELDS.CUSTOMER] || "").trim();
        if (label) labelCounts.set(label, (labelCounts.get(label) || 0) + 1);
      });

      const activeTerm = (app.filterEngine.state.searchTerm || "").trim().toLowerCase();
      chipsRow.innerHTML = "";

      const allChip = document.createElement("button");
      allChip.type = "button";
      allChip.className = `epc-partner-chip ${activeTerm === "" ? "active" : ""}`;
      allChip.textContent = `All Partners (${epcRecords.length})`;
      allChip.onclick = () => {
        app.filterEngine.setFilter("searchTerm", "");
        AppUI.syncFilterControls();
        AppUI.renderEpcPartnerBanner();
        AppUI.renderTable();
      };
      chipsRow.appendChild(allChip);

      labelCounts.forEach((cnt, label) => {
        const chip = document.createElement("button");
        chip.type = "button";
        chip.className = `epc-partner-chip ${activeTerm === label.toLowerCase() ? "active" : ""}`;
        chip.textContent = cnt > 1 ? `${label} (${cnt})` : label;
        chip.onclick = () => {
          const next = activeTerm === label.toLowerCase() ? "" : label;
          app.filterEngine.setFilter("searchTerm", next);
          AppUI.syncFilterControls();
          AppUI.renderEpcPartnerBanner();
          AppUI.renderTable();
        };
        chipsRow.appendChild(chip);
      });
    }

    // ------------------------------------------------------------------------
    // Sidebar Counters & Fleet Status
    // ------------------------------------------------------------------------
    static renderSidebarCounters() {
      const all = app.dataManager.getAll();
      const sinengCount = all.filter(r => r._platform === PLATFORMS.SINENG).length;
      const huaweiCount = all.filter(r => r._platform === PLATFORMS.HUAWEI).length;
      const sungrowCount = all.filter(r => r._platform === PLATFORMS.SUNGROW).length;
      const goodweCount = all.filter(r => r._platform === PLATFORMS.GOODWE).length;
      const epcCount = all.filter(r => r._category === CATEGORIES.EPC_PARTNER).length;

      document.getElementById("badgeAllCount").textContent = all.length;
      document.getElementById("badgeSinengCount").textContent = sinengCount;
      document.getElementById("badgeHuaweiCount").textContent = huaweiCount;
      document.getElementById("badgeSungrowCount").textContent = sungrowCount;
      document.getElementById("badgeGoodweCount").textContent = goodweCount;
      document.getElementById("badgeEpcCount").textContent = epcCount;

      const metrics = app.dataManager.calculateMetrics(all);
      document.getElementById("sidebarFleetRatio").textContent = `${metrics.overallRatio.toFixed(2)} DC/AC • ${all.length} Sites`;

      // Update banner numbers
      const bannerLiveDC = document.getElementById("bannerLiveDC");
      const bannerLiveAC = document.getElementById("bannerLiveAC");
      const bannerLiveStorage = document.getElementById("bannerLiveStorage");
      if (bannerLiveDC) bannerLiveDC.textContent = `${metrics.totalDC.toFixed(2)} kWp DC`;
      if (bannerLiveAC) bannerLiveAC.textContent = `${metrics.totalAC.toFixed(1)} kW AC`;
      if (bannerLiveStorage) bannerLiveStorage.textContent = `${metrics.totalBatteryCap.toFixed(1)} kWh Storage`;

      // Update platform bars summaries
      const sinengMetrics = app.dataManager.calculateMetrics(all.filter(r => r._platform === PLATFORMS.SINENG));
      const huaweiMetrics = app.dataManager.calculateMetrics(all.filter(r => r._platform === PLATFORMS.HUAWEI));
      const sungrowMetrics = app.dataManager.calculateMetrics(all.filter(r => r._platform === PLATFORMS.SUNGROW));
      const goodweMetrics = app.dataManager.calculateMetrics(all.filter(r => r._platform === PLATFORMS.GOODWE));

      document.getElementById("summarySineng").textContent = `${sinengMetrics.totalInstallations} Sites • ${sinengMetrics.totalDC.toFixed(2)} kWp • ${sinengMetrics.totalAC.toFixed(0)} kW AC`;
      document.getElementById("summaryHuawei").textContent = `${huaweiMetrics.totalInstallations} Sites • ${huaweiMetrics.totalDC.toFixed(2)} kWp • ${huaweiMetrics.totalAC.toFixed(0)} kW AC`;
      document.getElementById("summarySungrow").textContent = `${sungrowMetrics.totalInstallations} Sites • ${sungrowMetrics.totalDC.toFixed(2)} kWp • ${sungrowMetrics.totalAC.toFixed(0)} kW AC`;
      document.getElementById("summaryGoodwe").textContent = `${goodweMetrics.totalInstallations} Site • ${goodweMetrics.totalDC.toFixed(2)} kWp • ${goodweMetrics.totalAC.toFixed(0)} kW AC`;
    }

    // ------------------------------------------------------------------------
    // Dashboard Rendering
    // ------------------------------------------------------------------------
    static renderDashboard() {
      const records = app.dataManager.getAll();
      const m = app.dataManager.calculateMetrics(records);

      // KPI 1-10
      document.getElementById("kpiTotalInstallations").textContent = m.totalInstallations;
      document.getElementById("kpiOperationalPill").textContent = `${m.operationalCount} Active`;
      document.getElementById("kpiOfflinePill").textContent = `${m.offlineCount} Offline`;

      document.getElementById("kpiTotalDC").textContent = m.totalDC.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      document.getElementById("kpiTotalAC").textContent = m.totalAC.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      document.getElementById("kpiOverallRatio").textContent = m.overallRatio.toFixed(2);

      document.getElementById("kpiTotalBatteryCap").textContent = m.totalBatteryCap.toFixed(2);
      document.getElementById("kpiBatterySitesCount").textContent = `${m.batterySystemsCount} Systems Equipped`;

      document.getElementById("kpiTotalBatteryPower").textContent = m.totalBatteryPower.toFixed(2);
      document.getElementById("kpiOperationalCount").textContent = m.operationalCount;
      const uptimePct = m.totalInstallations > 0 ? ((m.operationalCount / m.totalInstallations) * 100).toFixed(1) : 0;
      document.getElementById("kpiOperationalPct").textContent = `${uptimePct}% Fleet Uptime`;

      document.getElementById("kpiOfflineCount").textContent = m.offlineCount;
      const offlineUnitEl = document.getElementById("kpiOfflineUnit");
      if (offlineUnitEl) offlineUnitEl.textContent = m.offlineCount === 1 ? "Issue" : "Issues";
      const offlineRecs = records.filter(r => (r[FIELDS.SYSTEM_STATUS] || "").toLowerCase() === "offline");
      const offlineHintEl = document.getElementById("kpiOfflinePlantId");
      if (offlineHintEl) {
        if (offlineRecs.length === 0) {
          offlineHintEl.textContent = "All Systems Online";
        } else if (offlineRecs.length === 1) {
          const rec = offlineRecs[0];
          const cat = rec._issueCategory ? ` • ${rec._issueCategory}` : "";
          offlineHintEl.textContent = `${rec[FIELDS.PLANT_ID]} (${rec[FIELDS.CUSTOMER]})${cat}`;
        } else {
          offlineHintEl.textContent = `${offlineRecs[0][FIELDS.PLANT_ID]} + ${offlineRecs.length - 1} more offline`;
        }
      }

      document.getElementById("kpiHybridCount").textContent = m.hybridCount;
      document.getElementById("kpiOnGridCount").textContent = m.onGridCount;
      document.getElementById("kpiOffGridCount").textContent = `${m.offGridCount} OffGrid / Hybrid`;
      document.getElementById("kpiThreePhaseCount").textContent = `${m.threePhaseCount} 3-Phase`;

      // Render Dashboard Charts
      AppUI.renderDashboardCharts(records);

      // Render Recent Installations Preview
      AppUI.renderRecentTable(records);
    }

    static renderIssuesView() {
      const container = document.getElementById("issuesListContainer");
      const subtitle = document.getElementById("issuesViewSubtitle");
      if (!container) return;

      const allRecords = app.dataManager.getAll();
      const issueRecords = allRecords
        .map((record, origIndex) => ({ record, origIndex }))
        .filter(({ record }) => {
          const st = (record[FIELDS.SYSTEM_STATUS] || "").trim().toLowerCase();
          return (st !== "operational" && st !== "online") || Boolean(record._issueNotes && record._issueNotes.trim());
        })
        .sort((a, b) => {
          const aOff = (a.record[FIELDS.SYSTEM_STATUS] || "").toLowerCase() === "offline" ? 0 : 1;
          const bOff = (b.record[FIELDS.SYSTEM_STATUS] || "").toLowerCase() === "offline" ? 0 : 1;
          return aOff - bOff;
        });

      if (subtitle) {
        const offlineCount = issueRecords.filter(({ record }) => (record[FIELDS.SYSTEM_STATUS] || "").toLowerCase() === "offline").length;
        subtitle.textContent = `${offlineCount} offline site(s) and ${issueRecords.length} total flagged record(s) — inspect or log fault details`;
      }

      if (issueRecords.length === 0) {
        container.innerHTML = `
          <div class="issues-empty-card">
            <div class="kpi-icon-wrap icon-success" style="width: 48px; height: 48px;">
              <svg viewBox="0 0 24 24" width="24" height="24" stroke="currentColor" stroke-width="2" fill="none">
                <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/>
                <polyline points="22 4 12 14.01 9 11.01"/>
              </svg>
            </div>
            <h3 style="font-size: 1.1rem; font-weight: 700; color: var(--text-main);">All Solar Installations Are Operational</h3>
            <p style="font-size: 0.85rem; color: var(--text-muted); max-width: 440px;">
              There are currently 0 offline sites or open diagnostic issues across the fleet.
            </p>
            <button type="button" class="btn btn-primary btn-sm" onclick="window.location.hash='#dashboard'">Return to Dashboard</button>
          </div>
        `;
        return;
      }

      container.innerHTML = "";
      issueRecords.forEach(({ record, origIndex }) => {
        const status = (record[FIELDS.SYSTEM_STATUS] || "Offline").trim();
        const isOffline = status.toLowerCase() === "offline";
        const platformName = record._platform || PLATFORMS.SINENG;
        const platformSlug = AppUI.getPlatformSlug(platformName);
        const category = record._issueCategory || (isOffline ? "Uninvestigated / Offline Alert" : `${status} Note`);
        const notes = record._issueNotes && record._issueNotes.trim()
          ? record._issueNotes.trim()
          : `Site ${record[FIELDS.PLANT_ID]} is currently marked as "${status}". Click "Edit Issue Details" below to record the root cause (e.g. inverter alarm, WiFi/4G logger offline, grid breaker trip, or maintenance note).`;
        const updatedText = record._issueUpdatedAt
          ? `Updated ${new Date(record._issueUpdatedAt).toLocaleString()}`
          : "No fault log recorded yet";

        const dcText = record[FIELDS.DC_CAPACITY] === "-" ? "-" : `${formatNumeric(record[FIELDS.DC_CAPACITY])} kWp`;
        const acText = record[FIELDS.INVERTER_CAPACITY] === "-" ? "-" : `${formatNumeric(record[FIELDS.INVERTER_CAPACITY])} kW AC`;

        const card = document.createElement("div");
        card.className = `issue-card ${isOffline ? "" : "issue-warning"}`;
        card.innerHTML = `
          <div class="issue-card-top">
            <div class="issue-site-identity">
              <div class="issue-site-badges">
                <span class="issue-plant-id">${escapeHTML(record[FIELDS.PLANT_ID])}</span>
                ${AppUI.renderStatusPill(status)}
                <span class="badge badge-platform badge-${platformSlug}">
                  <img src="assets/logos/${platformSlug}.svg" alt="${escapeHTML(platformName)} logo" class="badge-platform-logo">
                  <span>${escapeHTML(platformName)}</span>
                </span>
              </div>
              <div class="issue-customer-name">${escapeHTML(record[FIELDS.CUSTOMER])}</div>
              <div class="issue-address">${escapeHTML(record[FIELDS.ADDRESS])}</div>
            </div>
            <div class="issue-actions-row">
              <button type="button" class="btn btn-sm btn-whatsapp btn-issue-whatsapp">
                <svg viewBox="0 0 24 24" width="14" height="14" fill="currentColor" aria-hidden="true">
                  <path d="M12.03 2C6.5 2 2 6.46 2 11.96c0 1.94.56 3.76 1.54 5.3L2 22l4.88-1.5A10.03 10.03 0 0 0 12.03 22C17.56 22 22 17.54 22 12.04 22 6.46 17.56 2 12.03 2zm5.82 14.12c-.25.7-1.44 1.34-2 1.42-.52.08-1.18.11-1.9-.12-.44-.14-1-.33-1.72-.64-3.03-1.31-5-4.38-5.15-4.58-.15-.2-1.23-1.63-1.23-3.11 0-1.48.78-2.21 1.06-2.51.28-.3.61-.37.81-.37h.58c.19 0 .44-.07.69.53.25.6.86 2.1.94 2.25.08.15.13.33.03.53-.1.2-.15.33-.3.51-.15.18-.32.4-.45.54-.15.15-.31.32-.13.62.18.3.78 1.29 1.68 2.09 1.15 1.03 2.12 1.35 2.42 1.5.3.15.48.13.66-.08.18-.2.75-.88.95-1.18.2-.3.4-.25.68-.15.28.1 1.76.83 2.06.98.3.15.5.22.58.35.08.13.08.73-.17 1.43z"/>
                </svg>
                <span>WhatsApp</span>
              </button>
              <button type="button" class="btn btn-sm btn-outline btn-issue-drawer">Open Site Details</button>
            </div>
          </div>

          <div class="issue-specs-strip">
            <div class="issue-spec-item">
              <span class="issue-spec-label">DC Capacity</span>
              <span class="issue-spec-val">${dcText}</span>
            </div>
            <div class="issue-spec-item">
              <span class="issue-spec-label">Inverter AC</span>
              <span class="issue-spec-val">${acText}</span>
            </div>
            <div class="issue-spec-item">
              <span class="issue-spec-label">Commissioned</span>
              <span class="issue-spec-val">${escapeHTML(record[FIELDS.COMMISSIONING_DATE])}</span>
            </div>
            <div class="issue-spec-item">
              <span class="issue-spec-label">Grid Connection</span>
              <span class="issue-spec-val">${escapeHTML(record[FIELDS.GRID_CONNECTION])}</span>
            </div>
            <div class="issue-spec-item">
              <span class="issue-spec-label">Grid Operator</span>
              <span class="issue-spec-val">${escapeHTML(record[FIELDS.GRID_OPERATOR]) || "-"}</span>
            </div>
          </div>

          <div class="issue-diagnosis-box">
            <div class="issue-diagnosis-header">
              <span class="issue-category-tag">${escapeHTML(category)}</span>
              <span class="issue-updated-at">${escapeHTML(updatedText)}</span>
            </div>
            <div class="issue-notes-text">${escapeHTML(notes)}</div>
          </div>

          <div class="issue-editor-panel" style="display: none;">
            <div class="form-grid-2">
              <div class="form-group">
                <label>Fault / Issue Category:</label>
                <select class="form-select issue-edit-category">
                  <option value="Communication / Data Logger Offline">Communication / Data Logger Offline</option>
                  <option value="Inverter Fault / Alarm">Inverter Fault / Alarm</option>
                  <option value="Grid Outage / Breaker Trip">Grid Outage / Breaker Trip</option>
                  <option value="DC / PV String Issue">DC / PV String Issue</option>
                  <option value="Battery / BMS Issue">Battery / BMS Issue</option>
                  <option value="Scheduled Maintenance">Scheduled Maintenance</option>
                  <option value="Pending Site Inspection">Pending Site Inspection</option>
                  <option value="Other">Other</option>
                </select>
              </div>
              <div class="form-group">
                <label>System Status:</label>
                <select class="form-select issue-edit-status">
                  <option value="Online">Online</option>
                  <option value="Operational">Operational</option>
                  <option value="Offline">Offline</option>
                  <option value="Under Construction">Under Construction</option>
                  <option value="Commissioning">Commissioning</option>
                  <option value="Decommissioned">Decommissioned</option>
                </select>
              </div>
            </div>
            <div class="form-group">
              <label>Issue Description / Action Taken:</label>
              <textarea class="issue-edit-notes" placeholder="Describe the issue, error code, or technician findings..."></textarea>
            </div>
            <div class="issue-actions-row">
              <button type="button" class="btn btn-sm btn-primary btn-issue-save">Save Issue Details</button>
              <button type="button" class="btn btn-sm btn-secondary btn-issue-cancel">Cancel</button>
            </div>
          </div>

          <div class="issue-card-footer">
            <div class="issue-actions-row">
              <button type="button" class="btn btn-sm btn-primary btn-issue-toggle-edit">Edit Issue Details</button>
              ${isOffline ? `<button type="button" class="btn btn-sm btn-outline btn-issue-resolve">Mark as Operational</button>` : ""}
            </div>
          </div>
        `;

        const editor = card.querySelector(".issue-editor-panel");
        const catSelect = card.querySelector(".issue-edit-category");
        const statusSelect = card.querySelector(".issue-edit-status");
        const notesInput = card.querySelector(".issue-edit-notes");

        catSelect.value = record._issueCategory || "Communication / Data Logger Offline";
        statusSelect.value = record[FIELDS.SYSTEM_STATUS] || "Offline";
        notesInput.value = record._issueNotes || "";

        card.querySelector(".btn-issue-toggle-edit").onclick = () => {
          editor.style.display = editor.style.display === "none" ? "flex" : "none";
        };
        card.querySelector(".btn-issue-cancel").onclick = () => {
          editor.style.display = "none";
        };
        card.querySelector(".btn-issue-save").onclick = () => {
          app.dataManager.update(origIndex, {
            [FIELDS.SYSTEM_STATUS]: statusSelect.value,
            _issueCategory: catSelect.value,
            _issueNotes: notesInput.value.trim(),
            _issueUpdatedAt: new Date().toISOString()
          });
          AppUI.showToast(`Updated issue details for ${record[FIELDS.PLANT_ID]}.`, "success");
          AppUI.renderAll();
        };

        const resolveBtn = card.querySelector(".btn-issue-resolve");
        if (resolveBtn) {
          resolveBtn.onclick = () => {
            app.dataManager.update(origIndex, {
              [FIELDS.SYSTEM_STATUS]: "Operational",
              _issueUpdatedAt: new Date().toISOString()
            });
            AppUI.showToast(`${record[FIELDS.PLANT_ID]} marked as Operational.`, "success");
            AppUI.renderAll();
          };
        }

        card.querySelector(".btn-issue-drawer").onclick = () => AppUI.openDrawer(origIndex);
        card.querySelector(".btn-issue-whatsapp").onclick = () => AppUI.shareRecordOnWhatsApp(record);

        container.appendChild(card);
      });
    }

    static renderDashboardCharts(records) {
      // 1. Installations by Platform
      const platformCounts = [
        { label: "Sineng", value: records.filter(r => r._platform === PLATFORMS.SINENG).length, color: "#f97316" },
        { label: "Huawei", value: records.filter(r => r._platform === PLATFORMS.HUAWEI).length, color: "#dc2626" },
        { label: "Sungrow", value: records.filter(r => r._platform === PLATFORMS.SUNGROW).length, color: "#0284c7" },
        { label: "Goodwe", value: records.filter(r => r._platform === PLATFORMS.GOODWE).length, color: "#16a34a" }
      ];
      ChartEngine.renderDonutChart("chartContainerPlatforms", platformCounts, { centerLabel: "Installations" });

      // 2. DC Capacity by Platform (kWp)
      const dcByPlatform = [
        { label: "Sineng", value: Math.round(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.SINENG)).totalDC), color: "#f97316" },
        { label: "Huawei", value: Math.round(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.HUAWEI)).totalDC), color: "#dc2626" },
        { label: "Sungrow", value: Math.round(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.SUNGROW)).totalDC), color: "#0284c7" },
        { label: "Goodwe", value: Math.round(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.GOODWE)).totalDC), color: "#16a34a" }
      ];
      ChartEngine.renderBarChart("chartContainerDCCapacity", dcByPlatform, { unit: "kWp" });

      // 3. Inverter Capacity by Platform (kW AC)
      const acByPlatform = [
        { label: "Sineng", value: Math.round(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.SINENG)).totalAC), color: "#f97316" },
        { label: "Huawei", value: Math.round(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.HUAWEI)).totalAC), color: "#dc2626" },
        { label: "Sungrow", value: Math.round(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.SUNGROW)).totalAC), color: "#0284c7" },
        { label: "Goodwe", value: Math.round(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.GOODWE)).totalAC), color: "#16a34a" }
      ];
      ChartEngine.renderBarChart("chartContainerInverterCapacity", acByPlatform, { unit: "kW AC" });

      // 4. Battery Capacity by Platform (kWh)
      const batByPlatform = [
        { label: "Sineng", value: parseFloat(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.SINENG)).totalBatteryCap.toFixed(1)), color: "#10b981" },
        { label: "Huawei", value: parseFloat(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.HUAWEI)).totalBatteryCap.toFixed(1)), color: "#dc2626" },
        { label: "Sungrow", value: parseFloat(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.SUNGROW)).totalBatteryCap.toFixed(1)), color: "#0284c7" },
        { label: "Goodwe", value: parseFloat(app.dataManager.calculateMetrics(records.filter(r => r._platform === PLATFORMS.GOODWE)).totalBatteryCap.toFixed(1)), color: "#16a34a" }
      ];
      ChartEngine.renderBarChart("chartContainerBatteryCapacity", batByPlatform, { unit: "kWh" });

      // 5. System Status Distribution
      const statusCounts = [
        { label: "Online / Operational", value: records.filter(r => ["operational", "online"].includes((r[FIELDS.SYSTEM_STATUS] || "").trim().toLowerCase())).length, color: "#10b981" },
        { label: "Offline", value: records.filter(r => (r[FIELDS.SYSTEM_STATUS] || "").trim().toLowerCase() === "offline").length, color: "#ef4444" }
      ];
      ChartEngine.renderDonutChart("chartContainerStatus", statusCounts, { centerLabel: "System Status" });

      // 6. Grid Connection Distribution
      const gridConnectionMap = {};
      records.forEach(r => {
        const gc = (r[FIELDS.GRID_CONNECTION] || "Other").trim();
        gridConnectionMap[gc] = (gridConnectionMap[gc] || 0) + 1;
      });
      const gridData = Object.keys(gridConnectionMap).map((k, idx) => ({
        label: k,
        shortLabel: k.replace(" - OnGrid", "").replace(" - OffGrid / ", " / "),
        value: gridConnectionMap[k],
        color: idx % 2 === 0 ? "#0284c7" : "#8b5cf6"
      }));
      ChartEngine.renderBarChart("chartContainerGridConnection", gridData, { unit: "Sites" });

      // 7. Grid Operator CEB vs LECO
      const cebCount = records.filter(r => (r[FIELDS.GRID_OPERATOR] || "").toUpperCase() === "CEB").length;
      const lecoCount = records.filter(r => (r[FIELDS.GRID_OPERATOR] || "").toUpperCase() === "LECO").length;
      const blankCount = records.filter(r => !(r[FIELDS.GRID_OPERATOR] || "").trim()).length;
      const opData = [
        { label: "CEB", value: cebCount, color: "#dc2626" },
        { label: "LECO", value: lecoCount, color: "#2563eb" },
        { label: "Unspecified", value: blankCount, color: "#94a3b8" }
      ];
      ChartEngine.renderDonutChart("chartContainerGridOperator", opData, { centerLabel: "Utility" });

      // 8. Installations by Year
      const yearMap = { "2024": 0, "2025": 0, "2026": 0 };
      records.forEach(r => {
        const d = r[FIELDS.COMMISSIONING_DATE];
        if (d && d.length >= 4) {
          const yr = d.substring(0, 4);
          if (yearMap[yr] !== undefined) yearMap[yr]++;
        }
      });
      const yearData = Object.keys(yearMap).map(yr => ({
        label: yr,
        value: yearMap[yr],
        color: yr === "2026" ? "#0284c7" : (yr === "2025" ? "#3b82f6" : "#60a5fa")
      }));
      ChartEngine.renderBarChart("chartContainerYearlyGrowth", yearData, { unit: "Sites" });

      // 9. Monthly Trends (Timeline Area Chart)
      const monthlyMap = {};
      records.forEach(r => {
        const d = r[FIELDS.COMMISSIONING_DATE];
        if (d && d.length >= 7) {
          const mKey = d.substring(0, 7); // YYYY-MM
          if (!monthlyMap[mKey]) monthlyMap[mKey] = { installs: 0, dc: 0 };
          monthlyMap[mKey].installs++;
          const dc = parseNumeric(r[FIELDS.DC_CAPACITY]);
          if (dc) monthlyMap[mKey].dc += dc;
        }
      });

      const sortedMonths = Object.keys(monthlyMap).sort();
      const timelineData = sortedMonths.map(mKey => ({
        month: mKey,
        installs: monthlyMap[mKey].installs,
        dc: monthlyMap[mKey].dc
      }));
      ChartEngine.renderTimelineChart("chartContainerMonthlyTrends", timelineData);
    }

    static renderRecentTable(records) {
      const container = document.getElementById("recentTableContainer");
      if (!container) return;

      // Sort by Commissioning Date descending
      const sorted = [...records].sort((a, b) => {
        return (b[FIELDS.COMMISSIONING_DATE] || "").localeCompare(a[FIELDS.COMMISSIONING_DATE] || "");
      }).slice(0, 5);

      let html = `
        <table class="enterprise-table">
          <thead>
            <tr>
              <th>Plant ID</th>
              <th>Customer / Owner Name</th>
              <th>Site Address</th>
              <th>Commissioning Date</th>
              <th class="text-right">DC Capacity</th>
              <th class="text-right">Inverter AC</th>
              <th>Platform</th>
              <th>Status</th>
              <th>Operator</th>
            </tr>
          </thead>
          <tbody>
      `;

      sorted.forEach(r => {
        const origIndex = records.indexOf(r);
        const plantId = r[FIELDS.PLANT_ID] === "N/A" ? `<span class="cell-plant-na">N/A</span>` : `<span class="cell-plant-id">${escapeHTML(r[FIELDS.PLANT_ID])}</span>`;
        const op = r[FIELDS.GRID_OPERATOR] ? `<span class="operator-badge op-${r[FIELDS.GRID_OPERATOR].toLowerCase()}">${escapeHTML(r[FIELDS.GRID_OPERATOR])}</span>` : `<span class="operator-badge op-unspecified">-</span>`;

        html += `
          <tr onclick="app.ui.openDrawer(${origIndex})">
            <td>${plantId}</td>
            <td class="cell-customer">${escapeHTML(r[FIELDS.CUSTOMER])}</td>
            <td class="cell-address">${escapeHTML(r[FIELDS.ADDRESS])}</td>
            <td class="cell-date">${escapeHTML(r[FIELDS.COMMISSIONING_DATE])}</td>
            <td class="cell-numeric text-right">${formatNumeric(r[FIELDS.DC_CAPACITY])} kWp</td>
            <td class="cell-numeric text-right">${formatNumeric(r[FIELDS.INVERTER_CAPACITY])} kW</td>
            <td><span class="inline-platform-cell"><img src="assets/logos/${AppUI.getPlatformSlug(r._platform)}.svg" alt="${escapeHTML(r._platform)} logo" class="inline-platform-logo"><span>${escapeHTML(r._platform.split(" - ")[0])}</span></span></td>
            <td>${AppUI.renderStatusPill(r[FIELDS.SYSTEM_STATUS])}</td>
            <td>${op}</td>
          </tr>
        `;
      });

      html += `</tbody></table>`;
      container.innerHTML = html;
    }

    static renderStatusPill(status) {
      const raw = (status || "Operational").trim();
      const s = raw.toLowerCase();
      if (s === "online" || s === "operational") {
        return `<span class="status-pill status-operational"><span class="status-pulse-dot pulse-green"></span><span>${escapeHTML(raw)}</span></span>`;
      }
      if (s === "offline") {
        return `<span class="status-pill status-offline"><span class="status-pulse-dot pulse-red"></span><span>${escapeHTML(raw)}</span></span>`;
      }
      if (s === "decommissioned") {
        return `<span class="status-pill status-decommissioned"><span class="status-pulse-dot dot-muted"></span><span>${escapeHTML(raw)}</span></span>`;
      }
      return `<span class="status-pill status-construction"><span class="status-pulse-dot dot-amber"></span><span>${escapeHTML(raw)}</span></span>`;
    }

    static getPlatformSlug(platform) {
      if (!platform) return "sineng";
      const p = platform.toLowerCase();
      if (p.includes("sineng")) return "sineng";
      if (p.includes("huawei")) return "huawei";
      if (p.includes("sungrow")) return "sungrow";
      if (p.includes("goodwe")) return "goodwe";
      return "sineng";
    }

    // ------------------------------------------------------------------------
    // Table View & Multi-Filtering
    // ------------------------------------------------------------------------
    static renderTable() {
      const allRecords = app.dataManager.getAll();
      const filteredRecords = app.filterEngine.apply(allRecords);

      // Update Stats Bar
      const totalCount = allRecords.length;
      const filteredCount = filteredRecords.length;
      document.getElementById("tableRecordsCount").textContent = `Showing ${filteredCount} of ${totalCount} records`;

      const m = app.dataManager.calculateMetrics(filteredRecords);
      document.getElementById("tableSumDC").textContent = `Total DC: ${m.totalDC.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} kWp`;
      document.getElementById("tableSumAC").textContent = `Total AC: ${m.totalAC.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} kW AC`;
      document.getElementById("tableSumBattery").textContent = `Storage: ${m.totalBatteryCap.toFixed(2)} kWh`;

      // Pagination
      const pageSize = app.filterEngine.pageSize === "ALL" ? filteredRecords.length : parseInt(app.filterEngine.pageSize, 10);
      const totalPages = Math.ceil(filteredRecords.length / (pageSize || 1)) || 1;
      if (app.filterEngine.currentPage > totalPages) app.filterEngine.currentPage = 1;

      const startIndex = (app.filterEngine.currentPage - 1) * pageSize;
      const endIndex = Math.min(startIndex + pageSize, filteredRecords.length);
      const pageRecords = filteredRecords.slice(startIndex, endIndex);

      // Render Rows
      const tbody = document.getElementById("installationsTableBody");
      if (!tbody) return;

      if (pageRecords.length === 0) {
        tbody.innerHTML = `
          <tr>
            <td colspan="15" style="text-align: center; padding: 48px; color: #64748b;">
              <svg viewBox="0 0 24 24" width="40" height="40" stroke="currentColor" stroke-width="1.5" fill="none" style="margin-bottom: 8px; opacity: 0.5;">
                <circle cx="11" cy="11" r="8"/>
                <line x1="21" y1="21" x2="16.65" y2="16.65"/>
              </svg>
              <div style="font-size: 1rem; font-weight: 600; color: #0f172a;">No installation records found</div>
              <div style="font-size: 0.8rem; margin-top: 4px;">Try clearing search keywords or loosening filter restrictions.</div>
            </td>
          </tr>
        `;
      } else {
        let html = "";
        pageRecords.forEach((record) => {
          // Find original index in allRecords
          const origIndex = allRecords.indexOf(record);
          const isPartner = record._category === CATEGORIES.EPC_PARTNER;
          const partnerClass = isPartner ? "row-partner" : "";

          const plantIdCell = record[FIELDS.PLANT_ID] === "N/A" 
            ? `<span class="cell-plant-na">N/A (Partner)</span>` 
            : `<span class="cell-plant-id">${escapeHTML(record[FIELDS.PLANT_ID])}</span>`;
          
          let operatorBadge = `<span class="operator-badge op-unspecified">-</span>`;
          if (record[FIELDS.GRID_OPERATOR]) {
            operatorBadge = `<span class="operator-badge op-${record[FIELDS.GRID_OPERATOR].toLowerCase()}">${escapeHTML(record[FIELDS.GRID_OPERATOR])}</span>`;
          }

          const photoCount = app.imageManager ? app.imageManager.getCount(record) : 0;
          const photoBtnClass = photoCount > 0 ? "btn-photo-count has-photos" : "btn-photo-count";
          const photoBtnLabel = photoCount > 0 ? `${photoCount}` : "+ Add";

          const hasPdf = app.imageManager ? app.imageManager.hasNetMeterDoc(record) : false;
          const pdfMeta = app.imageManager ? app.imageManager.getNetMeterMeta(record) : null;
          const pdfCellHtml = hasPdf
            ? `
              <div class="table-pdf-cell-wrap">
                <button type="button" class="btn-pdf-badge has-pdf" onclick="app.ui.openDrawer(${origIndex}, { scrollToNetMeter: true })" title="${escapeHTML(pdfMeta ? pdfMeta.fileName : 'Net Meter PDF')}">
                  <svg viewBox="0 0 24 24" width="13" height="13" stroke="currentColor" stroke-width="2" fill="none"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
                  <span>PDF</span>
                </button>
                <button type="button" class="btn-icon-table" onclick="app.imageManager.downloadNetMeterDoc(app.dataManager.get(${origIndex}))" title="Download Net Meter PDF">
                  <svg viewBox="0 0 24 24" width="13" height="13" stroke="currentColor" stroke-width="2" fill="none"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
                </button>
              </div>
            `
            : `
              <button type="button" class="btn-pdf-badge" onclick="app.ui.openDrawer(${origIndex}, { scrollToNetMeter: true })" title="Upload Net Meter PDF">
                <svg viewBox="0 0 24 24" width="13" height="13" stroke="currentColor" stroke-width="2" fill="none"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
                <span>+ PDF</span>
              </button>
            `;

          const partnerTagHtml = isPartner
            ? `<div class="table-partner-subbadge">${escapeHTML(record._epcPartnerName && record._epcPartnerName.trim() ? `EPE Partner: ${record._epcPartnerName.trim()}` : "EPE / EPC Partner")}</div>`
            : "";

          html += `
            <tr class="${partnerClass}" data-index="${origIndex}">
              <td>${plantIdCell}</td>
              <td class="cell-customer" title="${escapeHTML(record[FIELDS.CUSTOMER])}">
                <div>${escapeHTML(record[FIELDS.CUSTOMER])}</div>
                ${partnerTagHtml}
              </td>
              <td class="cell-address" title="${escapeHTML(record[FIELDS.ADDRESS])}">${escapeHTML(record[FIELDS.ADDRESS])}</td>
              <td class="cell-date">${escapeHTML(record[FIELDS.COMMISSIONING_DATE])}</td>
              <td class="cell-numeric text-right">${formatNumeric(record[FIELDS.DC_CAPACITY])}</td>
              <td class="cell-numeric text-right">${formatNumeric(record[FIELDS.INVERTER_CAPACITY])}</td>
              <td class="cell-numeric text-right">${formatDCACRatio(record[FIELDS.DC_AC_RATIO], record)}</td>
              <td class="cell-numeric text-right">${formatNumeric(record[FIELDS.BATTERY_CAPACITY])}</td>
              <td class="cell-numeric text-right">${formatNumeric(record[FIELDS.BATTERY_POWER])}</td>
              <td><span class="grid-badge">${escapeHTML(record[FIELDS.GRID_CONNECTION])}</span></td>
              <td>${AppUI.renderStatusPill(record[FIELDS.SYSTEM_STATUS])}</td>
              <td>${operatorBadge}</td>
              <td class="text-center" onclick="event.stopPropagation();">
                <button type="button" class="${photoBtnClass}" onclick="app.ui.openDrawer(${origIndex}, { scrollToPhotos: true })" title="View or add site photos">
                  <svg viewBox="0 0 24 24" width="13" height="13" stroke="currentColor" stroke-width="2" fill="none"><rect x="3" y="3" width="18" height="18" rx="2" ry="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/></svg>
                  <span>${photoBtnLabel}</span>
                </button>
              </td>
              <td class="text-center" onclick="event.stopPropagation();">
                ${pdfCellHtml}
              </td>
              <td class="text-center" onclick="event.stopPropagation();">
                <div class="table-action-btns">
                  <button class="btn-icon-table" onclick="app.ui.openDrawer(${origIndex})" title="View Details">
                    <svg viewBox="0 0 24 24" width="14" height="14" stroke="currentColor" stroke-width="2" fill="none"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>
                  </button>
                  <button class="btn-icon-table" onclick="app.ui.openEditModal(${origIndex})" title="Edit Installation">
                    <svg viewBox="0 0 24 24" width="14" height="14" stroke="currentColor" stroke-width="2" fill="none"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>
                  </button>
                  <button class="btn-icon-table btn-delete" onclick="app.ui.openDeleteModal(${origIndex})" title="Delete Record">
                    <svg viewBox="0 0 24 24" width="14" height="14" stroke="currentColor" stroke-width="2" fill="none"><polyline points="3 6 5 6 21 6"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/></svg>
                  </button>
                </div>
              </td>
            </tr>
          `;
        });
        tbody.innerHTML = html;

        // Row click opens drawer
        tbody.querySelectorAll("tr").forEach(tr => {
          tr.addEventListener("click", () => {
            const idx = parseInt(tr.getAttribute("data-index"), 10);
            if (!isNaN(idx)) AppUI.openDrawer(idx);
          });
        });
      }

      // Render Pagination Bar
      AppUI.renderPagination(filteredRecords.length, startIndex, endIndex, totalPages);

      // Render Active Filter Chips
      AppUI.renderActiveFilterChips();
      AppUI.renderEpcPartnerBanner();
    }

    static renderPagination(totalCount, startIndex, endIndex, totalPages) {
      const infoEl = document.getElementById("paginationInfo");
      const ctrlEl = document.getElementById("paginationControls");
      if (!infoEl || !ctrlEl) return;

      if (totalCount === 0) {
        infoEl.textContent = "Showing 0 records";
        ctrlEl.innerHTML = "";
        return;
      }

      infoEl.textContent = `Showing ${startIndex + 1}-${endIndex} of ${totalCount} records`;

      let html = `
        <button class="page-btn" ${app.filterEngine.currentPage === 1 ? 'disabled' : ''} onclick="app.ui.changePage(${app.filterEngine.currentPage - 1})">&larr;</button>
      `;

      for (let p = 1; p <= totalPages; p++) {
        if (p === 1 || p === totalPages || (p >= app.filterEngine.currentPage - 1 && p <= app.filterEngine.currentPage + 1)) {
          html += `
            <button class="page-btn ${p === app.filterEngine.currentPage ? 'active' : ''}" onclick="app.ui.changePage(${p})">${p}</button>
          `;
        } else if (p === app.filterEngine.currentPage - 2 || p === app.filterEngine.currentPage + 2) {
          html += `<span style="padding: 0 4px; color: #94a3b8;">...</span>`;
        }
      }

      html += `
        <button class="page-btn" ${app.filterEngine.currentPage === totalPages ? 'disabled' : ''} onclick="app.ui.changePage(${app.filterEngine.currentPage + 1})">&rarr;</button>
      `;

      ctrlEl.innerHTML = html;
    }

    static changePage(page) {
      app.filterEngine.currentPage = page;
      AppUI.renderTable();
    }

    static renderActiveFilterChips() {
      const container = document.getElementById("activeFilterTags");
      if (!container) return;

      const filters = app.filterEngine.state;
      const chips = [];

      if (filters.searchTerm) {
        chips.push({ key: "searchTerm", label: `Search: "${filters.searchTerm}"` });
      }
      if (filters.platform !== "ALL") {
        chips.push({ key: "platform", label: `Platform: ${filters.platform}` });
      }
      if (filters.status !== "ALL") {
        const statusLabel = filters.status === "ACTIVE_ALL" ? "Active (Online & Operational)" : filters.status;
        chips.push({ key: "status", label: `Status: ${statusLabel}` });
      }
      if (filters.operator !== "ALL") {
        chips.push({ key: "operator", label: `Operator: ${filters.operator}` });
      }
      if (filters.gridConnection !== "ALL") {
        const gridLabel = filters.gridConnection === "HYBRID_ALL"
          ? "All Hybrid Systems"
          : (filters.gridConnection === "ONGRID_ALL" ? "All OnGrid Systems" : filters.gridConnection);
        chips.push({ key: "gridConnection", label: `Connection: ${gridLabel}` });
      }
      if (filters.phase !== "ALL") {
        chips.push({ key: "phase", label: `Phase: ${filters.phase}` });
      }
      if (filters.battery !== "ALL") {
        chips.push({ key: "battery", label: filters.battery === "YES" ? "Storage: Battery Installed" : "Storage: No Battery" });
      }
      if (filters.category !== "ALL") {
        chips.push({ key: "category", label: `Category: ${filters.category}` });
      }
      if (filters.dateFrom) {
        chips.push({ key: "dateFrom", label: `From: ${filters.dateFrom}` });
      }
      if (filters.dateTo) {
        chips.push({ key: "dateTo", label: `To: ${filters.dateTo}` });
      }
      if (filters.minDC !== null && filters.minDC !== "") {
        chips.push({ key: "minDC", label: `Min DC: ${filters.minDC} kWp` });
      }
      if (filters.maxDC !== null && filters.maxDC !== "") {
        chips.push({ key: "maxDC", label: `Max DC: ${filters.maxDC} kWp` });
      }

      if (chips.length === 0) {
        container.style.display = "none";
        container.innerHTML = "";
        return;
      }

      container.style.display = "flex";
      let html = "";
      chips.forEach(c => {
        html += `
          <div class="filter-tag">
            <span>${escapeHTML(c.label)}</span>
            <span class="filter-tag-remove" onclick="app.ui.removeFilterChip('${c.key}')">&times;</span>
          </div>
        `;
      });
      container.innerHTML = html;
    }

    static removeFilterChip(key) {
      if (key === "platform" || key === "status" || key === "operator" || key === "gridConnection" || key === "phase" || key === "battery" || key === "category") {
        app.filterEngine.setFilter(key, "ALL");
      } else if (key === "minDC" || key === "maxDC") {
        app.filterEngine.setFilter(key, null);
      } else {
        app.filterEngine.setFilter(key, "");
      }
      AppUI.syncFilterControls();
      AppUI.renderTable();
    }

    static syncFilterControls() {
      const f = app.filterEngine.state;
      const get = id => document.getElementById(id);

      if (get("tableSearchInput")) get("tableSearchInput").value = f.searchTerm;
      if (get("globalSearchInput")) get("globalSearchInput").value = f.searchTerm;
      if (get("filterPlatform")) get("filterPlatform").value = f.platform;
      if (get("filterStatus")) get("filterStatus").value = f.status;
      if (get("filterOperator")) get("filterOperator").value = f.operator;
      if (get("filterGridConnection")) get("filterGridConnection").value = f.gridConnection;
      if (get("filterPhase")) get("filterPhase").value = f.phase;
      if (get("filterBattery")) get("filterBattery").value = f.battery;
      if (get("filterCategory")) get("filterCategory").value = f.category;
      if (get("filterDateFrom")) get("filterDateFrom").value = f.dateFrom;
      if (get("filterDateTo")) get("filterDateTo").value = f.dateTo;
      if (get("filterMinDC")) get("filterMinDC").value = f.minDC || "";
      if (get("filterMaxDC")) get("filterMaxDC").value = f.maxDC || "";

      // Badge count for advanced filters
      const advCount = app.filterEngine.getActiveFilterCount();
      const badge = document.getElementById("activeFilterCount");
      if (badge) {
        if (advCount > 0) {
          badge.style.display = "inline-block";
          badge.textContent = advCount;
        } else {
          badge.style.display = "none";
        }
      }
    }

    static bindSearchAndFilters() {
      // Global Search input (header)
      const globalInput = document.getElementById("globalSearchInput");
      const globalClear = document.getElementById("globalSearchClear");

      if (globalInput) {
        globalInput.addEventListener("input", (e) => {
          const val = e.target.value;
          app.filterEngine.setFilter("searchTerm", val);
          if (globalClear) globalClear.style.display = val ? "block" : "none";
          AppUI.syncFilterControls();
          if (!window.location.hash.includes("all") && !window.location.hash.includes("sineng") && !window.location.hash.includes("huawei") && !window.location.hash.includes("sungrow") && !window.location.hash.includes("goodwe") && !window.location.hash.includes("epc-partners")) {
            window.location.hash = "#all";
          }
          AppUI.renderTable();
        });

        // Global hotkey '/' focuses search
        window.addEventListener("keydown", (e) => {
          if (e.key === "/" && document.activeElement.tagName !== "INPUT" && document.activeElement.tagName !== "TEXTAREA") {
            e.preventDefault();
            globalInput.focus();
            globalInput.select();
          }
        });
      }

      if (globalClear) {
        globalClear.onclick = () => {
          globalInput.value = "";
          globalClear.style.display = "none";
          app.filterEngine.setFilter("searchTerm", "");
          AppUI.syncFilterControls();
          AppUI.renderTable();
        };
      }

      // Table Search Input
      const tableInput = document.getElementById("tableSearchInput");
      if (tableInput) {
        tableInput.addEventListener("input", (e) => {
          app.filterEngine.setFilter("searchTerm", e.target.value);
          AppUI.syncFilterControls();
          AppUI.renderTable();
        });
      }

      // Standard select filters
      const bindSelect = (id, key) => {
        const el = document.getElementById(id);
        if (el) {
          el.addEventListener("change", (e) => {
            app.filterEngine.setFilter(key, e.target.value);
            AppUI.syncFilterControls();
            AppUI.renderTable();
          });
        }
      };

      bindSelect("filterPlatform", "platform");
      bindSelect("filterStatus", "status");
      bindSelect("filterOperator", "operator");
      bindSelect("filterGridConnection", "gridConnection");
      bindSelect("filterPhase", "phase");
      bindSelect("filterBattery", "battery");
      bindSelect("filterCategory", "category");

      // Date and range inputs
      const bindInput = (id, key) => {
        const el = document.getElementById(id);
        if (el) {
          el.addEventListener("change", (e) => {
            app.filterEngine.setFilter(key, e.target.value);
            AppUI.syncFilterControls();
            AppUI.renderTable();
          });
        }
      };

      bindInput("filterDateFrom", "dateFrom");
      bindInput("filterDateTo", "dateTo");
      bindInput("filterMinDC", "minDC");
      bindInput("filterMaxDC", "maxDC");

      // Advanced filters toggle accordion
      const btnToggleAdv = document.getElementById("btnToggleAdvancedFilters");
      const advRow = document.getElementById("secondaryFilterRow");
      if (btnToggleAdv && advRow) {
        btnToggleAdv.onclick = () => {
          const isHidden = advRow.style.display === "none";
          advRow.style.display = isHidden ? "grid" : "none";
        };
      }

      // Clear all filters button
      const btnClear = document.getElementById("btnClearAllFilters");
      if (btnClear) {
        btnClear.onclick = () => {
          app.filterEngine.clearFilters();
          const currentRoute = window.location.hash.replace("#", "") || "dashboard";
          if (["sineng", "huawei", "sungrow", "goodwe", "epc-partners"].includes(currentRoute)) {
            AppUI.setupTableRoute(currentRoute);
          } else {
            AppUI.syncFilterControls();
            AppUI.renderTable();
          }
        };
      }

      // Page size selector
      const pageSizeSelect = document.getElementById("pageSizeSelect");
      if (pageSizeSelect) {
        pageSizeSelect.addEventListener("change", (e) => {
          app.filterEngine.pageSize = e.target.value;
          app.filterEngine.currentPage = 1;
          AppUI.renderTable();
        });
      }
    }

    static bindTableSorting() {
      document.querySelectorAll(".th-sortable").forEach(th => {
        th.addEventListener("click", () => {
          const field = th.getAttribute("data-sort");
          if (app.filterEngine.sortField === field) {
            app.filterEngine.sortOrder = app.filterEngine.sortOrder === "asc" ? "desc" : "asc";
          } else {
            app.filterEngine.sortField = field;
            app.filterEngine.sortOrder = "desc";
          }

          // Update header styles
          document.querySelectorAll(".th-sortable").forEach(el => {
            el.classList.remove("sort-asc", "sort-desc");
          });
          th.classList.add(app.filterEngine.sortOrder === "asc" ? "sort-asc" : "sort-desc");

          AppUI.renderTable();
        });
      });
    }

    // ------------------------------------------------------------------------
    // Portfolio & Audit View
    // ------------------------------------------------------------------------
    static renderPortfolioAudit() {
      const allRecords = app.dataManager.getAll();
      const audit = DiscrepancyAuditor.analyze(allRecords);

      document.getElementById("auditLiveCount").textContent = audit.live.totalInstallations;
      document.getElementById("auditLiveDC").textContent = `${audit.live.totalDC.toFixed(3)} kWp`;
      document.getElementById("auditLiveAC").textContent = `${audit.live.totalAC.toFixed(1)} kW AC`;
      document.getElementById("auditLiveRatio").textContent = audit.live.overallRatio.toFixed(8);
      document.getElementById("auditLiveStorage").textContent = `${audit.live.totalBatteryCap.toFixed(1)} kWh`;

      const sign = val => val >= 0 ? `+${val}` : `${val}`;
      document.getElementById("auditDeltaDC").textContent = `${sign(audit.deltaDC.toFixed(3))} kWp (${sign(audit.deltaDCPct.toFixed(2))}%)`;
      document.getElementById("auditDeltaAC").textContent = `${sign(audit.deltaAC.toFixed(1))} kW AC (${sign(audit.deltaACPct.toFixed(2))}%)`;
      document.getElementById("auditDeltaRatio").textContent = `${sign(audit.deltaRatio.toFixed(4))} (${sign(audit.deltaRatioPct.toFixed(2))}%)`;
      document.getElementById("auditDeltaStorage").textContent = `${sign(audit.deltaStorage.toFixed(1))} kWh (${sign(audit.deltaStoragePct.toFixed(2))}%)`;

      const btnExportAudit = document.getElementById("btnExportPortfolioSummaryReport");
      if (btnExportAudit) {
        btnExportAudit.onclick = () => {
          ExcelService.exportFullWorkbook(allRecords);
        };
      }
    }

    // ------------------------------------------------------------------------
    // Deep Analytics View
    // ------------------------------------------------------------------------
    static renderAnalytics() {
      const container = document.getElementById("analyticsCardsContainer");
      if (!container) return;

      const records = app.dataManager.getAll();
      const m = app.dataManager.calculateMetrics(records);

      let html = `
        <div class="kpi-grid" style="margin-bottom: 20px;">
          <div class="kpi-card">
            <span class="kpi-title">Average Plant DC Size</span>
            <div class="kpi-value-row">
              <span class="kpi-number">${(m.totalDC / (records.length || 1)).toFixed(2)}</span>
              <span class="kpi-unit">kWp</span>
            </div>
            <span class="kpi-subtext">Across ${records.length} installations</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-title">Average Inverter Size</span>
            <div class="kpi-value-row">
              <span class="kpi-number">${(m.totalAC / (records.length || 1)).toFixed(2)}</span>
              <span class="kpi-unit">kW AC</span>
            </div>
            <span class="kpi-subtext">Nominal generator AC rating</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-title">Avg Storage Capacity</span>
            <div class="kpi-value-row">
              <span class="kpi-number">${(m.totalBatteryCap / (m.batterySystemsCount || 1)).toFixed(2)}</span>
              <span class="kpi-unit">kWh</span>
            </div>
            <span class="kpi-subtext">Across ${m.batterySystemsCount} hybrid plants</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-title">CEB Interconnection</span>
            <div class="kpi-value-row">
              <span class="kpi-number">${records.filter(r => (r[FIELDS.GRID_OPERATOR] || "").toUpperCase() === "CEB").length}</span>
              <span class="kpi-unit">Sites</span>
            </div>
            <span class="kpi-subtext">National Grid Authority</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-title">LECO Interconnection</span>
            <div class="kpi-value-row">
              <span class="kpi-number">${records.filter(r => (r[FIELDS.GRID_OPERATOR] || "").toUpperCase() === "LECO").length}</span>
              <span class="kpi-unit">Sites</span>
            </div>
            <span class="kpi-subtext">Lanka Electricity Co.</span>
          </div>
        </div>
      `;

      container.innerHTML = html;

      // Print report trigger
      const btnPrint = document.getElementById("btnPrintAnalyticsReport");
      if (btnPrint) {
        btnPrint.onclick = () => window.print();
      }
    }

    // ------------------------------------------------------------------------
    // Settings View & LocalStorage Management
    // ------------------------------------------------------------------------
    static renderSettings() {
      // Storage estimation
      const json = localStorage.getItem(STORAGE_KEY) || "";
      const bytes = new Blob([json]).size;
      const kb = (bytes / 1024).toFixed(1);
      const pct = Math.min((bytes / (5 * 1024 * 1024)) * 100, 100).toFixed(2);

      const usageEl = document.getElementById("storageUsageDetails");
      const meterFill = document.getElementById("storageMeterFill");
      const pill = document.getElementById("storageUsagePill");

      if (usageEl) usageEl.textContent = `${kb} KB / ~5,000 KB (${pct}%)`;
      if (meterFill) meterFill.style.width = `${Math.max(pct, 1)}%`;
      if (pill) pill.textContent = `LocalStorage: ${kb} KB Active`;

      const imgSummaryEl = document.getElementById("imageStorageSummary");
      if (imgSummaryEl && app.imageManager) {
        imgSummaryEl.textContent = `${app.imageManager.totalCount} photo(s) (${formatBytes(app.imageManager.totalBytes)})`;
      }

      const netMeterSummaryEl = document.getElementById("netMeterStorageSummary");
      if (netMeterSummaryEl && app.imageManager) {
        netMeterSummaryEl.textContent = `${app.imageManager.netMeterCount} PDF(s) (${formatBytes(app.imageManager.netMeterBytes)})`;
      }

      // Clear All Data (Protected by Admin Password)
      const btnClearAll = document.getElementById("btnClearAllData");
      if (btnClearAll) {
        btnClearAll.onclick = () => {
          AppUI.openAdminPasswordModal({
            title: "Clear All System Data",
            description: "This will permanently delete ALL installation records, ALL site photos, and ALL Net Meter PDFs stored in this browser. Enter the password to continue.",
            confirmText: "Clear All Data",
            onConfirmed: async () => {
              app.dataManager.clearAll();
              if (app.imageManager) {
                await app.imageManager.clearAllMedia();
              }
              AppUI.renderAll();
              AppUI.updatePhotoExportMeta();
              AppUI.showToast("All system data (records, site photos, and Net Meter PDFs) cleared.", "success");
            }
          });
        };
      }

      // Reset to Seed Data (Protected by Admin Password)
      const btnReset = document.getElementById("btnResetToSeedData");
      if (btnReset) {
        btnReset.onclick = () => {
          AppUI.openAdminPasswordModal({
            title: "Reset to Original 38 Records",
            description: "This will replace all current records with the original 38 factory records and clear all uploaded site photos and Net Meter PDFs. Enter the password to continue.",
            confirmText: "Reset to 38 Records",
            onConfirmed: async () => {
              app.dataManager.resetToSeed();
              if (app.imageManager) {
                await app.imageManager.clearAllMedia();
              }
              AppUI.renderAll();
              AppUI.updatePhotoExportMeta();
              AppUI.showToast("Database restored to original 38 factory records and media cleared.", "success");
            }
          });
        };
      }

      // Backup Full System (Records + Site Photos + Net Meter PDFs)
      const btnBackup = document.getElementById("btnBackupDatabase");
      if (btnBackup) {
        btnBackup.onclick = () => AppUI.createFullBackup(btnBackup);
      }

      // Restore Backup (.zip full archive or .json records-only)
      const restoreInput = document.getElementById("restoreJsonInput");
      if (restoreInput) {
        restoreInput.onchange = async (e) => {
          const file = e.target.files && e.target.files[0];
          restoreInput.value = "";
          if (!file) return;
          await AppUI.restoreBackupFile(file);
        };
      }
    }

    static openAdminPasswordModal({ title, description, confirmText, onConfirmed }) {
      const ADMIN_CLEAR_PASSWORD = "Eximius/@6628";
      const overlay = document.getElementById("adminPasswordModalOverlay");
      const titleEl = document.getElementById("adminPasswordModalTitle");
      const descEl = document.getElementById("adminPasswordModalDesc");
      const form = document.getElementById("adminPasswordForm");
      const input = document.getElementById("adminActionPasswordInput");
      const showCb = document.getElementById("adminActionShowPassword");
      const errEl = document.getElementById("adminActionPasswordError");
      const confirmBtn = document.getElementById("adminPasswordConfirmBtn");
      const closeBtn = document.getElementById("adminPasswordCloseBtn");
      const cancelBtn = document.getElementById("adminPasswordCancelBtn");
      if (!overlay || !form || !input) return;

      if (titleEl) titleEl.textContent = title || "Password Verification Required";
      if (descEl) descEl.textContent = description || "Enter the administrator password to continue.";
      if (confirmBtn) {
        confirmBtn.textContent = confirmText || "Confirm";
        confirmBtn.disabled = false;
      }
      if (errEl) errEl.textContent = "";
      input.value = "";
      input.type = "password";
      if (showCb) showCb.checked = false;

      const closeModal = () => {
        overlay.classList.remove("active");
        input.value = "";
        if (errEl) errEl.textContent = "";
      };

      if (showCb) {
        showCb.onchange = () => {
          input.type = showCb.checked ? "text" : "password";
        };
      }
      if (closeBtn) closeBtn.onclick = closeModal;
      if (cancelBtn) cancelBtn.onclick = closeModal;
      overlay.onclick = (e) => {
        if (e.target === overlay) closeModal();
      };

      form.onsubmit = async (e) => {
        e.preventDefault();
        if (input.value !== ADMIN_CLEAR_PASSWORD) {
          if (errEl) errEl.textContent = "Incorrect password. Data was not cleared.";
          input.value = "";
          input.focus();
          return;
        }
        if (confirmBtn) confirmBtn.disabled = true;
        try {
          if (onConfirmed) await onConfirmed();
          closeModal();
        } catch (err) {
          if (errEl) errEl.textContent = `Operation failed: ${err.message}`;
        } finally {
          if (confirmBtn) confirmBtn.disabled = false;
        }
      };

      overlay.classList.add("active");
      setTimeout(() => input.focus(), 50);
    }

    static triggerBlobDownload(blob, fileName) {
      const url = URL.createObjectURL(blob);
      const dlAnchor = document.createElement("a");
      dlAnchor.href = url;
      dlAnchor.download = fileName;
      document.body.appendChild(dlAnchor);
      dlAnchor.click();
      dlAnchor.remove();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
    }

    static buildUniqueArchivePath(baseDir, siteFolder, fileName, usedPaths) {
      const safeFolder = sanitizeFileName(siteFolder || "site");
      const safeName = sanitizeFileName(fileName || "file");
      let candidate = `${baseDir}/${safeFolder}/${safeName}`;
      let counter = 1;
      while (usedPaths.has(candidate)) {
        candidate = `${baseDir}/${safeFolder}/${counter}_${safeName}`;
        counter++;
      }
      usedPaths.add(candidate);
      return candidate;
    }

    static async createFullBackup(triggerBtn = null) {
      const records = app.dataManager.getAll();
      const dateStr = new Date().toISOString().split("T")[0];
      const labelSpan = triggerBtn ? triggerBtn.querySelector("span") : null;
      const origLabel = labelSpan ? labelSpan.textContent : "";

      const setBtnStatus = (text, busy) => {
        if (triggerBtn) triggerBtn.disabled = busy;
        if (labelSpan) labelSpan.textContent = text;
      };

      try {
        setBtnStatus("Preparing backup...", true);

        const allImages = app.imageManager ? await app.imageManager.getAllImages() : [];
        const allDocs = app.imageManager ? await app.imageManager.getAllNetMeterDocs() : [];

        const zipEntries = [];
        const usedPaths = new Set();

        const keyToLabel = new Map();
        records.forEach(r => {
          keyToLabel.set(getSiteImageKey(r), `${r[FIELDS.PLANT_ID] || "N/A"} - ${r[FIELDS.CUSTOMER] || "Site"}`);
        });

        const photoManifest = [];
        allImages.forEach(img => {
          const siteLabel = keyToLabel.get(img.siteKey) || img.plantId || img.siteKey || "site";
          const archivePath = AppUI.buildUniqueArchivePath("photos", siteLabel, img.fileName, usedPaths);
          zipEntries.push({ path: archivePath, buffer: img.buffer || new ArrayBuffer(0) });
          photoManifest.push({
            id: img.id,
            siteKey: img.siteKey,
            plantId: img.plantId,
            customer: img.customer,
            fileName: img.fileName,
            mimeType: img.mimeType,
            size: img.size,
            createdAt: img.createdAt,
            archivePath
          });
        });

        const docManifest = [];
        allDocs.forEach(doc => {
          const siteLabel = keyToLabel.get(doc.siteKey) || doc.plantId || doc.siteKey || "site";
          const archivePath = AppUI.buildUniqueArchivePath("net_meter_pdfs", siteLabel, doc.fileName, usedPaths);
          zipEntries.push({ path: archivePath, buffer: doc.buffer || new ArrayBuffer(0) });
          docManifest.push({
            siteKey: doc.siteKey,
            plantId: doc.plantId,
            customer: doc.customer,
            fileName: doc.fileName,
            mimeType: doc.mimeType,
            size: doc.size,
            createdAt: doc.createdAt,
            archivePath
          });
        });

        const dbPayload = {
          format: "solar_pv_full_backup_v2",
          version: "V2.0",
          exportedAt: new Date().toISOString(),
          recordCount: records.length,
          photoCount: photoManifest.length,
          netMeterPdfCount: docManifest.length,
          records
        };

        const encoder = new TextEncoder();
        zipEntries.unshift(
          { path: "database.json", buffer: encoder.encode(JSON.stringify(dbPayload, null, 2)) },
          { path: "media_manifest.json", buffer: encoder.encode(JSON.stringify({ photos: photoManifest, netMeterDocs: docManifest }, null, 2)) }
        );

        const zipBlob = await ZipArchive.buildStoreZipBlob(zipEntries, (done, total) => {
          const pct = Math.round((done / total) * 100);
          setBtnStatus(`Backing up... ${pct}%`, true);
        });

        AppUI.triggerBlobDownload(zipBlob, `Solar_PV_Full_Backup_${dateStr}.zip`);
        AppUI.showToast(
          `Full backup created: ${records.length} records, ${photoManifest.length} photo(s), ${docManifest.length} PDF(s) (${formatBytes(zipBlob.size)}).`,
          "success"
        );
      } catch (err) {
        console.error("Full backup failed:", err);
        AppUI.showToast(`Backup failed: ${err.message || "Out of memory or browser limit exceeded."}`, "danger");
      } finally {
        setBtnStatus(origLabel, false);
      }
    }

    static async restoreBackupFile(file) {
      const restoreBtnTargets = [
        { el: document.getElementById("btnRestoreBackupLabel"), orig: "Restore from Backup" },
        { el: document.getElementById("btnRestoreBackupLabelImport"), orig: "Restore Backup" }
      ];

      const setRestoreStatus = (text) => {
        restoreBtnTargets.forEach(({ el, orig }) => {
          const span = el ? el.querySelector("span") : null;
          if (span) span.textContent = text || orig;
        });
      };

      try {
        const lowerName = (file.name || "").toLowerCase();
        if (lowerName.endsWith(".zip")) {
          setRestoreStatus("Reading backup...");
          const zipReader = await ZipArchive.openReader(file);

          if (!zipReader.has("database.json")) {
            throw new Error("Invalid backup archive: missing database.json");
          }
          const dbText = await zipReader.readText("database.json");
          const dbParsed = JSON.parse(dbText);
          const records = Array.isArray(dbParsed) ? dbParsed : dbParsed.records;
          if (!Array.isArray(records)) {
            throw new Error("Invalid database.json format");
          }

          let manifest = null;
          if (zipReader.has("media_manifest.json")) {
            const manifestText = await zipReader.readText("media_manifest.json");
            manifest = manifestText ? JSON.parse(manifestText) : null;
          }

          app.dataManager.records = records;
          app.dataManager.save();

          let photosRestored = 0;
          let pdfsRestored = 0;
          let dbUnavailable = false;
          if (manifest && app.imageManager) {
            const mediaRes = await app.imageManager.restoreFromBackupZip(zipReader, manifest, (done, total) => {
              const pct = Math.round((done / total) * 100);
              setRestoreStatus(`Restoring media... ${pct}%`);
            });
            photosRestored = mediaRes.photosRestored;
            pdfsRestored = mediaRes.pdfsRestored;
            dbUnavailable = mediaRes.dbUnavailable;
          }

          AppUI.renderAll();
          AppUI.updatePhotoExportMeta();
          if (dbUnavailable) {
            AppUI.showToast(
              `Restored ${records.length} records, but IndexedDB is unavailable in this browser so photos/PDFs could not be saved.`,
              "warning"
            );
          } else {
            AppUI.showToast(
              `Restored ${records.length} records, ${photosRestored} photo(s), and ${pdfsRestored} Net Meter PDF(s).`,
              "success"
            );
          }
        } else {
          const text = await file.text();
          const imported = JSON.parse(text);
          const records = Array.isArray(imported) ? imported : (imported && Array.isArray(imported.records) ? imported.records : null);
          if (!records) {
            throw new Error("Invalid JSON backup format");
          }
          app.dataManager.records = records;
          app.dataManager.save();
          AppUI.renderAll();
          AppUI.showToast(`Restored ${records.length} records from JSON backup.`, "success");
        }
      } catch (err) {
        console.error("Restore failed:", err);
        AppUI.showToast(`Failed to restore backup: ${err.message}`, "danger");
      } finally {
        setRestoreStatus(null);
      }
    }

    // ------------------------------------------------------------------------
    // Installation Details Drawer
    // ------------------------------------------------------------------------
    static openDrawer(index, options = {}) {
      const record = app.dataManager.get(index);
      if (!record) return;

      AppUI.revokeDrawerUrls();

      const overlay = document.getElementById("drawerOverlay");
      const body = document.getElementById("drawerBody");
      const platformBadge = document.getElementById("drawerPlatformBadge");
      const categoryBadge = document.getElementById("drawerCategoryBadge");
      const sourceSheet = document.getElementById("drawerSourceSheet");

      const platformName = record._platform || PLATFORMS.SINENG;
      const platformSlug = AppUI.getPlatformSlug(platformName);
      platformBadge.className = `badge badge-platform badge-${platformSlug}`;
      platformBadge.innerHTML = `<img src="assets/logos/${platformSlug}.svg" alt="${escapeHTML(platformName)} logo" class="badge-platform-logo"><span>${escapeHTML(platformName)}</span>`;
      categoryBadge.className = "badge badge-category";
      categoryBadge.textContent = record._category || CATEGORIES.STANDARD;
      sourceSheet.textContent = `Source Worksheet: ${record._sourceWorksheet || record._platform} • Table: ${record._sourceTable || 'Main'}`;

      const dc = parseNumeric(record[FIELDS.DC_CAPACITY]);
      const ac = parseNumeric(record[FIELDS.INVERTER_CAPACITY]);
      const ratioDisplay = formatDCACRatio(record[FIELDS.DC_AC_RATIO], record);

      const isNonOperational = (record[FIELDS.SYSTEM_STATUS] || "").trim().toLowerCase() !== "operational";
      const hasIssueInfo = isNonOperational || Boolean(record._issueNotes && record._issueNotes.trim());
      const issueCalloutHtml = hasIssueInfo ? `
        <div class="drawer-issue-callout">
          <div class="drawer-issue-callout-top">
            <span class="drawer-issue-title">${escapeHTML(record._issueCategory || `Status Alert: ${record[FIELDS.SYSTEM_STATUS]}`)}</span>
            <button type="button" class="btn btn-sm btn-outline" id="drawerBtnInspectIssue">Manage Issue</button>
          </div>
          <div class="drawer-issue-desc">${escapeHTML(record._issueNotes && record._issueNotes.trim() ? record._issueNotes : "No fault description logged yet. Click 'Manage Issue' to record the reason.")}</div>
        </div>
      ` : "";

      body.innerHTML = `
        <div class="detail-hero">
          <div class="detail-plant-id-badge">${escapeHTML(record[FIELDS.PLANT_ID])}</div>
          <div class="detail-customer-name">${escapeHTML(record[FIELDS.CUSTOMER])}</div>
          <div class="detail-address">${escapeHTML(record[FIELDS.ADDRESS])}</div>
          ${record._epcPartnerName ? `<div class="table-partner-subbadge" style="margin-top: 8px;">EPE Partner: ${escapeHTML(record._epcPartnerName)}${record._partnerContact ? ` • ${escapeHTML(record._partnerContact)}` : ""}</div>` : (record._partnerContact ? `<div class="table-partner-subbadge" style="margin-top: 8px;">Partner Contact: ${escapeHTML(record._partnerContact)}</div>` : "")}
        </div>

        ${issueCalloutHtml}

        <div class="detail-section" id="drawerPhotosSection">
          <div class="drawer-photos-header">
            <h4 class="detail-section-title">Site Photos &amp; Gallery <span class="badge" id="drawerPhotosCountBadge">0</span></h4>
            <div class="drawer-photos-actions">
              <button type="button" class="btn btn-sm btn-outline" id="drawerBtnDownloadAllPhotos" style="display: none;">
                <svg viewBox="0 0 24 24" width="13" height="13" stroke="currentColor" stroke-width="2" fill="none"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
                <span>Download All</span>
              </button>
              <button type="button" class="btn btn-sm btn-primary" id="drawerBtnAddPhotos">
                <svg viewBox="0 0 24 24" width="13" height="13" stroke="currentColor" stroke-width="2" fill="none"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>
                <span>Add Photos</span>
              </button>
            </div>
          </div>
          <div class="drawer-photo-dropzone" id="drawerPhotoDropzone">
            <svg viewBox="0 0 24 24" width="20" height="20" stroke="currentColor" stroke-width="1.8" fill="none">
              <rect x="3" y="3" width="18" height="18" rx="2" ry="2"/>
              <circle cx="8.5" cy="8.5" r="1.5"/>
              <polyline points="21 15 16 10 5 21"/>
            </svg>
            <span><strong>Click to upload</strong> or drag &amp; drop site photos here</span>
            <input type="file" id="drawerPhotoInput" accept="image/*" multiple style="display: none;">
          </div>
          <div id="drawerPhotosGallery"></div>
        </div>

        <div class="detail-section" id="drawerNetMeterSection">
          <div class="drawer-photos-header">
            <h4 class="detail-section-title">Net Meter Document (PDF)</h4>
            <div class="drawer-photos-actions">
              <button type="button" class="btn btn-sm btn-primary" id="drawerBtnUploadNetMeter">
                <svg viewBox="0 0 24 24" width="13" height="13" stroke="currentColor" stroke-width="2" fill="none"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
                <span id="drawerBtnUploadNetMeterLabel">Upload PDF</span>
              </button>
            </div>
          </div>
          <input type="file" id="drawerNetMeterInput" accept="application/pdf,.pdf" style="display: none;">
          <div id="drawerNetMeterContainer"></div>
        </div>

        <div class="detail-section">
          <h4 class="detail-section-title">Technical Capacities &amp; Inverter Specifications</h4>
          <div class="detail-fields-grid">
            <div class="detail-field">
              <span class="detail-field-label">5. DC Capacity (kWp)</span>
              <span class="detail-field-value value-highlight font-mono">${formatNumeric(record[FIELDS.DC_CAPACITY])} kWp</span>
            </div>
            <div class="detail-field">
              <span class="detail-field-label">6. Inverter Capacity (kW AC)</span>
              <span class="detail-field-value font-mono">${formatNumeric(record[FIELDS.INVERTER_CAPACITY])} kW AC</span>
            </div>
            <div class="detail-field">
              <span class="detail-field-label">7. DC/AC Ratio</span>
              <span class="detail-field-value font-mono">${ratioDisplay}</span>
            </div>
            <div class="detail-field">
              <span class="detail-field-label">Original Formula</span>
              <span class="detail-field-value font-mono text-muted">${escapeHTML(record[FIELDS.DC_AC_RATIO])}</span>
            </div>
          </div>
        </div>

        <div class="detail-section">
          <h4 class="detail-section-title">Battery Energy Storage System (BESS)</h4>
          <div class="detail-fields-grid">
            <div class="detail-field">
              <span class="detail-field-label">8. Battery Capacity (kWh)</span>
              <span class="detail-field-value font-mono">${record[FIELDS.BATTERY_CAPACITY] === '-' ? '-' : formatNumeric(record[FIELDS.BATTERY_CAPACITY]) + ' kWh'}</span>
            </div>
            <div class="detail-field">
              <span class="detail-field-label">9. Battery Power (kW)</span>
              <span class="detail-field-value font-mono">${record[FIELDS.BATTERY_POWER] === '-' ? '-' : formatNumeric(record[FIELDS.BATTERY_POWER]) + ' kW'}</span>
            </div>
          </div>
        </div>

        <div class="detail-section">
          <h4 class="detail-section-title">Grid Interconnection &amp; Operations</h4>
          <div class="detail-fields-grid">
            <div class="detail-field">
              <span class="detail-field-label">4. Commissioning Date</span>
              <span class="detail-field-value font-mono">${escapeHTML(record[FIELDS.COMMISSIONING_DATE])}</span>
            </div>
            <div class="detail-field">
              <span class="detail-field-label">10. Grid Connection</span>
              <span class="detail-field-value">${escapeHTML(record[FIELDS.GRID_CONNECTION])}</span>
            </div>
            <div class="detail-field">
              <span class="detail-field-label">11. System Status</span>
              <span class="detail-field-value">${AppUI.renderStatusPill(record[FIELDS.SYSTEM_STATUS])}</span>
            </div>
            <div class="detail-field">
              <span class="detail-field-label">12. Grid Operator</span>
              <span class="detail-field-value">${escapeHTML(record[FIELDS.GRID_OPERATOR]) || '<span class="text-muted">Unspecified / Blank</span>'}</span>
            </div>
          </div>
        </div>

        <div class="detail-section">
          <h4 class="detail-section-title">Record Provenance &amp; Audit Metadata</h4>
          <div class="detail-fields-grid">
            <div class="detail-field">
              <span class="detail-field-label">Source Workbook</span>
              <span class="detail-field-value">Solar PV &amp; Battery Register.xlsx</span>
            </div>
            <div class="detail-field">
              <span class="detail-field-label">Source Worksheet</span>
              <span class="detail-field-value">${escapeHTML(record._sourceWorksheet || record._platform)}</span>
            </div>
            <div class="detail-field">
              <span class="detail-field-label">Original Table Name</span>
              <span class="detail-field-value font-mono">${escapeHTML(record._sourceTable || 'Main Registry')}</span>
            </div>
            <div class="detail-field">
              <span class="detail-field-label">Category Classification</span>
              <span class="detail-field-value">${escapeHTML(record._category || CATEGORIES.STANDARD)}</span>
            </div>
          </div>
        </div>
      `;

      // Bind Drawer Photo Upload Controls
      const photoDropzone = document.getElementById("drawerPhotoDropzone");
      const photoInput = document.getElementById("drawerPhotoInput");
      const btnAddPhotos = document.getElementById("drawerBtnAddPhotos");
      const btnDownloadAll = document.getElementById("drawerBtnDownloadAllPhotos");

      const handleUploadFiles = async (files) => {
        const added = await app.imageManager.addImages(record, files);
        if (added > 0) {
          AppUI.showToast(`Added ${added} photo(s) to ${record[FIELDS.PLANT_ID]}.`, "success");
          await AppUI.renderDrawerPhotos(record, index);
          AppUI.renderTable();
          AppUI.renderSettings();
          AppUI.updatePhotoExportMeta();
        }
      };

      if (btnAddPhotos && photoInput) {
        btnAddPhotos.onclick = () => photoInput.click();
      }
      if (photoDropzone && photoInput) {
        photoDropzone.onclick = () => photoInput.click();
        photoDropzone.ondragover = (e) => {
          e.preventDefault();
          photoDropzone.classList.add("dragover");
        };
        photoDropzone.ondragleave = () => photoDropzone.classList.remove("dragover");
        photoDropzone.ondrop = (e) => {
          e.preventDefault();
          photoDropzone.classList.remove("dragover");
          if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
            handleUploadFiles(e.dataTransfer.files);
          }
        };
        photoInput.onchange = (e) => {
          if (e.target.files && e.target.files.length > 0) {
            handleUploadFiles(e.target.files);
            photoInput.value = "";
          }
        };
      }
      if (btnDownloadAll) {
        btnDownloadAll.onclick = () => app.imageManager.downloadForSite(record);
      }

      AppUI.renderDrawerPhotos(record, index);
      AppUI.renderDrawerNetMeterDoc(record, index);

      // Bind Drawer Net Meter PDF Upload
      const btnUploadNetMeter = document.getElementById("drawerBtnUploadNetMeter");
      const netMeterInput = document.getElementById("drawerNetMeterInput");
      if (btnUploadNetMeter && netMeterInput) {
        btnUploadNetMeter.onclick = () => netMeterInput.click();
        netMeterInput.onchange = async (e) => {
          const file = e.target.files && e.target.files[0];
          if (!file) return;
          const ok = await app.imageManager.saveNetMeterDoc(record, file);
          netMeterInput.value = "";
          if (ok) {
            AppUI.showToast(`Saved Net Meter PDF for ${record[FIELDS.PLANT_ID]}.`, "success");
            await AppUI.renderDrawerNetMeterDoc(record, index);
            AppUI.renderTable();
            AppUI.renderSettings();
            AppUI.updatePhotoExportMeta();
          }
        };
      }

      const btnInspectIssue = document.getElementById("drawerBtnInspectIssue");
      if (btnInspectIssue) {
        btnInspectIssue.onclick = () => {
          AppUI.closeDrawer();
          window.location.hash = "#issues";
        };
      }

      // Drawer Actions
      document.getElementById("drawerBtnEdit").onclick = () => {
        AppUI.closeDrawer();
        AppUI.openEditModal(index);
      };

      document.getElementById("drawerBtnDelete").onclick = () => {
        AppUI.closeDrawer();
        AppUI.openDeleteModal(index);
      };

      const btnShareWhatsApp = document.getElementById("drawerBtnShareWhatsApp");
      if (btnShareWhatsApp) {
        btnShareWhatsApp.onclick = () => AppUI.shareRecordOnWhatsApp(record, ratioDisplay);
      }

      overlay.classList.add("active");
      if (options.scrollToPhotos) {
        setTimeout(() => {
          const sec = document.getElementById("drawerPhotosSection");
          if (sec) sec.scrollIntoView({ behavior: "smooth", block: "start" });
        }, 120);
      } else if (options.scrollToNetMeter) {
        setTimeout(() => {
          const sec = document.getElementById("drawerNetMeterSection");
          if (sec) sec.scrollIntoView({ behavior: "smooth", block: "start" });
        }, 120);
      }
    }

    static async renderDrawerNetMeterDoc(record, recordIndex) {
      const container = document.getElementById("drawerNetMeterContainer");
      const uploadLabel = document.getElementById("drawerBtnUploadNetMeterLabel");
      if (!container) return;

      const doc = await app.imageManager.getNetMeterDoc(record);
      if (uploadLabel) {
        uploadLabel.textContent = doc ? "Replace PDF" : "Upload PDF";
      }

      if (!doc) {
        container.innerHTML = `
          <div class="drawer-photo-dropzone" id="drawerNetMeterDropzone">
            <svg viewBox="0 0 24 24" width="20" height="20" stroke="currentColor" stroke-width="1.8" fill="none">
              <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
              <polyline points="14 2 14 8 20 8"/>
            </svg>
            <span><strong>Click to upload</strong> or drag &amp; drop Net Meter PDF here</span>
          </div>
        `;
        const dz = document.getElementById("drawerNetMeterDropzone");
        const input = document.getElementById("drawerNetMeterInput");
        if (dz && input) {
          dz.onclick = () => input.click();
          dz.ondragover = (e) => {
            e.preventDefault();
            dz.classList.add("dragover");
          };
          dz.ondragleave = () => dz.classList.remove("dragover");
          dz.ondrop = async (e) => {
            e.preventDefault();
            dz.classList.remove("dragover");
            const file = e.dataTransfer.files && e.dataTransfer.files[0];
            if (file) {
              const ok = await app.imageManager.saveNetMeterDoc(record, file);
              if (ok) {
                AppUI.showToast(`Saved Net Meter PDF for ${record[FIELDS.PLANT_ID]}.`, "success");
                await AppUI.renderDrawerNetMeterDoc(record, recordIndex);
                AppUI.renderTable();
                AppUI.renderSettings();
                AppUI.updatePhotoExportMeta();
              }
            }
          };
        }
        return;
      }

      container.innerHTML = `
        <div class="net-meter-card">
          <div class="net-meter-file-info">
            <div class="net-meter-icon-box">PDF</div>
            <div class="net-meter-text">
              <span class="net-meter-filename" title="${escapeHTML(doc.fileName)}">${escapeHTML(doc.fileName)}</span>
              <span class="net-meter-meta">${formatBytes(doc.size)} • Uploaded ${new Date(doc.createdAt).toLocaleDateString()}</span>
            </div>
          </div>
          <div class="net-meter-card-actions">
            <button type="button" class="btn btn-sm btn-outline" id="drawerBtnViewNetMeter">View</button>
            <button type="button" class="btn btn-sm btn-primary" id="drawerBtnDownloadNetMeter">Download</button>
            <button type="button" class="btn btn-sm btn-danger-outline" id="drawerBtnDeleteNetMeter">Delete</button>
          </div>
        </div>
      `;

      document.getElementById("drawerBtnViewNetMeter").onclick = () => app.imageManager.viewNetMeterDoc(record);
      document.getElementById("drawerBtnDownloadNetMeter").onclick = () => app.imageManager.downloadNetMeterDoc(record);
      document.getElementById("drawerBtnDeleteNetMeter").onclick = async () => {
        await app.imageManager.deleteNetMeterDoc(record);
        AppUI.showToast("Net Meter PDF removed.", "info");
        await AppUI.renderDrawerNetMeterDoc(record, recordIndex);
        AppUI.renderTable();
        AppUI.renderSettings();
        AppUI.updatePhotoExportMeta();
      };
    }

    static revokeDrawerUrls() {
      if (Array.isArray(AppUI.drawerObjectUrls)) {
        AppUI.drawerObjectUrls.forEach(u => URL.revokeObjectURL(u));
      }
      AppUI.drawerObjectUrls = [];
    }

    static async renderDrawerPhotos(record, recordIndex) {
      const gallery = document.getElementById("drawerPhotosGallery");
      const countBadge = document.getElementById("drawerPhotosCountBadge");
      const btnDownloadAll = document.getElementById("drawerBtnDownloadAllPhotos");
      if (!gallery) return;

      AppUI.revokeDrawerUrls();
      const images = await app.imageManager.getImages(record);

      if (countBadge) countBadge.textContent = images.length;
      if (btnDownloadAll) btnDownloadAll.style.display = images.length > 0 ? "inline-flex" : "none";

      if (images.length === 0) {
        gallery.innerHTML = `<div class="site-photos-empty">No photos attached to this site yet. Upload images above.</div>`;
        return;
      }

      const grid = document.createElement("div");
      grid.className = "site-photos-grid";

      images.forEach((img, idx) => {
        const blobUrl = URL.createObjectURL(app.imageManager.toBlob(img));
        AppUI.drawerObjectUrls.push(blobUrl);

        const card = document.createElement("div");
        card.className = "site-photo-card";
        card.innerHTML = `
          <div class="site-photo-thumb-wrap" title="Click to preview (${escapeHTML(img.fileName)})">
            <img src="${blobUrl}" alt="${escapeHTML(img.fileName)}" class="site-photo-thumb">
          </div>
          <div class="site-photo-footer">
            <span class="site-photo-name" title="${escapeHTML(img.fileName)} • ${formatBytes(img.size)}">${escapeHTML(img.fileName)}</span>
            <div class="site-photo-btns">
              <button type="button" class="btn-icon-table btn-photo-dl" title="Download photo">
                <svg viewBox="0 0 24 24" width="13" height="13" stroke="currentColor" stroke-width="2" fill="none"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
              </button>
              <button type="button" class="btn-icon-table btn-delete btn-photo-del" title="Delete photo">
                <svg viewBox="0 0 24 24" width="13" height="13" stroke="currentColor" stroke-width="2" fill="none"><polyline points="3 6 5 6 21 6"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/></svg>
              </button>
            </div>
          </div>
        `;

        card.querySelector(".site-photo-thumb-wrap").onclick = () => {
          AppUI.openLightbox(record, idx, recordIndex);
        };
        card.querySelector(".btn-photo-dl").onclick = () => {
          app.imageManager.downloadSingle(img, record);
        };
        card.querySelector(".btn-photo-del").onclick = async () => {
          await app.imageManager.deleteImage(img.id);
          AppUI.showToast(`Removed ${img.fileName}`, "info");
          await AppUI.renderDrawerPhotos(record, recordIndex);
          AppUI.renderTable();
          AppUI.renderSettings();
          AppUI.updatePhotoExportMeta();
        };

        grid.appendChild(card);
      });

      gallery.innerHTML = "";
      gallery.appendChild(grid);
    }

    static shareRecordOnWhatsApp(record, ratioDisplay = null) {
      if (!record) return;
      const ratio = ratioDisplay || formatDCACRatio(record[FIELDS.DC_AC_RATIO], record);
      const cleanRatio = String(ratio).replace(/<[^>]+>/g, "").trim() || "-";
      const dcText = record[FIELDS.DC_CAPACITY] === "-" ? "-" : `${formatNumeric(record[FIELDS.DC_CAPACITY])} kWp`;
      const acText = record[FIELDS.INVERTER_CAPACITY] === "-" ? "-" : `${formatNumeric(record[FIELDS.INVERTER_CAPACITY])} kW AC`;
      const batCapText = record[FIELDS.BATTERY_CAPACITY] === "-" ? "-" : `${formatNumeric(record[FIELDS.BATTERY_CAPACITY])} kWh`;
      const batPowText = record[FIELDS.BATTERY_POWER] === "-" ? "-" : `${formatNumeric(record[FIELDS.BATTERY_POWER])} kW`;

      const lines = [
        `*EXIMIUS POWER & ENERGY — Site Details*`,
        `────────────────────`,
        `*Plant ID:* ${record[FIELDS.PLANT_ID] || "N/A"}`,
        `*Customer:* ${record[FIELDS.CUSTOMER] || "-"}`,
        `*Address:* ${record[FIELDS.ADDRESS] || "-"}`,
        `*Platform:* ${record._platform || "-"}`,
        `*Commissioning Date:* ${record[FIELDS.COMMISSIONING_DATE] || "-"}`,
        `*DC Capacity:* ${dcText}`,
        `*Inverter Capacity:* ${acText}`,
        `*DC/AC Ratio:* ${cleanRatio}`,
        `*Battery Capacity:* ${batCapText}`,
        `*Battery Power:* ${batPowText}`,
        `*Grid Connection:* ${record[FIELDS.GRID_CONNECTION] || "-"}`,
        `*System Status:* ${record[FIELDS.SYSTEM_STATUS] || "-"}`,
        `*Grid Operator:* ${record[FIELDS.GRID_OPERATOR] || "Unspecified"}`
      ];

      if (record._category === CATEGORIES.EPC_PARTNER) {
        lines.push(`*Registry:* ${CATEGORIES.EPC_PARTNER}`);
        if (record._epcPartnerName && record._epcPartnerName.trim()) {
          lines.push(`*EPE Partner:* ${record._epcPartnerName.trim()}`);
        }
        if (record._partnerContact && record._partnerContact.trim()) {
          lines.push(`*Partner Contact:* ${record._partnerContact.trim()}`);
        }
      }

      if (record._issueCategory || (record._issueNotes && record._issueNotes.trim())) {
        lines.push(`*Issue Category:* ${record._issueCategory || "-"}`);
        if (record._issueNotes && record._issueNotes.trim()) {
          lines.push(`*Issue Details:* ${record._issueNotes.trim()}`);
        }
      }

      const url = `https://wa.me/?text=${encodeURIComponent(lines.join("\n"))}`;
      window.open(url, "_blank", "noopener");
    }

    static openDrawerByPlantId(plantId) {
      const records = app.dataManager.getAll();
      const idx = records.findIndex(r => r[FIELDS.PLANT_ID] === plantId);
      if (idx !== -1) AppUI.openDrawer(idx);
    }

    static closeDrawer() {
      AppUI.revokeDrawerUrls();
      const overlay = document.getElementById("drawerOverlay");
      if (overlay) overlay.classList.remove("active");
    }

    // ------------------------------------------------------------------------
    // Add / Edit Modal & Form Validation
    // ------------------------------------------------------------------------
    static populateEpcPartnerSuggestions() {
      const datalist = document.getElementById("epcPartnerSuggestions");
      if (!datalist) return;
      const names = new Set();
      app.dataManager.getAll().forEach(r => {
        if (r._epcPartnerName && r._epcPartnerName.trim()) {
          names.add(r._epcPartnerName.trim());
        } else if (r._category === CATEGORIES.EPC_PARTNER && r[FIELDS.CUSTOMER]) {
          names.add(r[FIELDS.CUSTOMER].trim());
        }
      });
      datalist.innerHTML = Array.from(names)
        .map(n => `<option value="${escapeHTML(n)}">`)
        .join("");
    }

    static syncFormCategoryMode({ autoFillPlantId = false } = {}) {
      const catEl = document.getElementById("formCategory");
      const partnerRow = document.getElementById("formPartnerFieldsRow");
      const plantIdInput = document.getElementById("formPlantId");
      const plantIdHint = document.getElementById("formPlantIdHint");
      const customerLabel = document.getElementById("formCustomerLabel");
      const modalTitle = document.getElementById("formModalTitle");
      const submitBtn = document.getElementById("formModalSubmitBtn");
      const indexStr = document.getElementById("formRecordIndex").value;
      const isEditing = indexStr !== "";

      const isPartner = catEl && catEl.value === CATEGORIES.EPC_PARTNER;
      if (partnerRow) partnerRow.style.display = isPartner ? "grid" : "none";

      // Toggle required rules for partial EPC partner entries (e.g. Address/DC/AC optional like "-")
      const optionalForPartner = [
        { inputId: "formAddress", labelId: "formAddressLabel" },
        { inputId: "formCommissioningDate", labelId: "formCommissioningDateLabel" },
        { inputId: "formDcCapacity", labelId: "formDcCapacityLabel" },
        { inputId: "formInverterCapacity", labelId: "formInverterCapacityLabel" }
      ];
      optionalForPartner.forEach(({ inputId, labelId }) => {
        const input = document.getElementById(inputId);
        const label = document.getElementById(labelId);
        if (input) input.required = !isPartner;
        if (label) label.classList.toggle("required-label", !isPartner);
      });

      if (plantIdInput) {
        plantIdInput.required = !isPartner;
        if (autoFillPlantId) {
          if (isPartner && plantIdInput.value.trim() === "") {
            plantIdInput.value = "N/A";
          } else if (!isPartner && !isEditing && plantIdInput.value.trim().toUpperCase() === "N/A") {
            plantIdInput.value = "";
          }
        }
      }
      const plantIdLabel = document.getElementById("formPlantIdLabel");
      if (plantIdLabel) plantIdLabel.classList.toggle("required-label", !isPartner);

      if (plantIdHint) {
        plantIdHint.textContent = isPartner
          ? 'Defaults to "N/A" for EPE / EPC partner records, or enter a Plant ID if assigned.'
          : 'Enter custom ID or "N/A" for partner records. Duplicates prevented.';
      }
      if (customerLabel) {
        customerLabel.textContent = isPartner
          ? "2. Partner / Customer Name:"
          : "2. Customer / Owner Name:";
      }
      if (!isEditing && modalTitle) {
        modalTitle.textContent = isPartner ? "Add New EPE / EPC Partner" : "Add New Installation";
      }
      if (submitBtn) {
        submitBtn.textContent = isPartner ? "Save EPE Partner" : "Save Installation";
      }
    }

    static openAddModal(options = {}) {
      const modalOverlay = document.getElementById("formModalOverlay");
      const title = document.getElementById("formModalTitle");
      const form = document.getElementById("recordForm");
      const currentRoute = window.location.hash.replace("#", "") || "dashboard";

      title.textContent = "Add New Installation";
      form.reset();
      document.getElementById("formRecordIndex").value = "";
      document.getElementById("formPlantIdError").textContent = "";

      // Context-aware defaults based on caller options or current route
      const targetCategory = options.defaultCategory || (currentRoute === "epc-partners" ? CATEGORIES.EPC_PARTNER : CATEGORIES.STANDARD);
      const catSelect = document.getElementById("formCategory");
      if (catSelect) catSelect.value = targetCategory;

      const platformSelect = document.getElementById("formPlatform");
      if (platformSelect) {
        if (currentRoute === "sineng") platformSelect.value = PLATFORMS.SINENG;
        else if (currentRoute === "huawei") platformSelect.value = PLATFORMS.HUAWEI;
        else if (currentRoute === "sungrow") platformSelect.value = PLATFORMS.SUNGROW;
        else if (currentRoute === "goodwe") platformSelect.value = PLATFORMS.GOODWE;
      }

      AppUI.populateEpcPartnerSuggestions();
      AppUI.syncFormCategoryMode({ autoFillPlantId: true });

      AppUI.pendingFormFiles = [];
      AppUI.pendingNetMeterFile = null;
      AppUI.pendingRemoveNetMeter = false;
      AppUI.renderFormPhotosPreview(null);
      AppUI.renderFormNetMeterPreview(null);

      // Set default commissioning date to today
      document.getElementById("formCommissioningDate").value = new Date().toISOString().split("T")[0];
      AppUI.updateFormStatusBadge();

      modalOverlay.classList.add("active");
      const focusTarget = targetCategory === CATEGORIES.EPC_PARTNER
        ? document.getElementById("formCustomer")
        : document.getElementById("formPlantId");
      if (focusTarget) focusTarget.focus();
    }

    static openEditModal(index) {
      const record = app.dataManager.get(index);
      if (!record) return;

      const modalOverlay = document.getElementById("formModalOverlay");
      const title = document.getElementById("formModalTitle");
      const isPartner = (record._category || CATEGORIES.STANDARD) === CATEGORIES.EPC_PARTNER;
      title.textContent = isPartner
        ? `Edit EPE Partner: ${record[FIELDS.CUSTOMER] || record[FIELDS.PLANT_ID]}`
        : `Edit Installation: ${record[FIELDS.PLANT_ID]}`;

      document.getElementById("formRecordIndex").value = index;
      document.getElementById("formPlatform").value = record._platform || PLATFORMS.SINENG;
      document.getElementById("formCategory").value = record._category || CATEGORIES.STANDARD;
      if (document.getElementById("formEpcPartnerName")) {
        document.getElementById("formEpcPartnerName").value = record._epcPartnerName || "";
      }
      if (document.getElementById("formPartnerContact")) {
        document.getElementById("formPartnerContact").value = record._partnerContact || "";
      }
      document.getElementById("formPlantId").value = record[FIELDS.PLANT_ID] || "";
      document.getElementById("formCustomer").value = record[FIELDS.CUSTOMER] || "";
      document.getElementById("formAddress").value = record[FIELDS.ADDRESS] || "";
      document.getElementById("formCommissioningDate").value = record[FIELDS.COMMISSIONING_DATE] || "";
      document.getElementById("formDcCapacity").value = record[FIELDS.DC_CAPACITY] !== undefined ? record[FIELDS.DC_CAPACITY] : "";
      document.getElementById("formInverterCapacity").value = record[FIELDS.INVERTER_CAPACITY] !== undefined ? record[FIELDS.INVERTER_CAPACITY] : "";
      document.getElementById("formBatteryCapacity").value = record[FIELDS.BATTERY_CAPACITY] !== undefined ? record[FIELDS.BATTERY_CAPACITY] : "-";
      document.getElementById("formBatteryPower").value = record[FIELDS.BATTERY_POWER] !== undefined ? record[FIELDS.BATTERY_POWER] : "-";
      document.getElementById("formGridConnection").value = record[FIELDS.GRID_CONNECTION] || "1P - OnGrid";
      document.getElementById("formSystemStatus").value = record[FIELDS.SYSTEM_STATUS] || "Operational";
      document.getElementById("formGridOperator").value = record[FIELDS.GRID_OPERATOR] || "";
      if (document.getElementById("formIssueCategory")) {
        document.getElementById("formIssueCategory").value = record._issueCategory || "";
      }
      if (document.getElementById("formIssueNotes")) {
        document.getElementById("formIssueNotes").value = record._issueNotes || "";
      }

      AppUI.populateEpcPartnerSuggestions();
      AppUI.syncFormCategoryMode({ autoFillPlantId: false });

      AppUI.pendingFormFiles = [];
      AppUI.pendingNetMeterFile = null;
      AppUI.pendingRemoveNetMeter = false;
      AppUI.renderFormPhotosPreview(record);
      AppUI.renderFormNetMeterPreview(record);

      AppUI.updateFormRatioPreview();
      AppUI.updateFormStatusBadge();
      document.getElementById("formPlantIdError").textContent = "";

      modalOverlay.classList.add("active");
    }

    static async renderFormPhotosPreview(existingRecord) {
      const container = document.getElementById("formSiteImagesPreview");
      if (!container) return;

      if (Array.isArray(AppUI.formPreviewUrls)) {
        AppUI.formPreviewUrls.forEach(u => URL.revokeObjectURL(u));
      }
      AppUI.formPreviewUrls = [];
      container.innerHTML = "";

      if (existingRecord) {
        const savedImages = await app.imageManager.getImages(existingRecord);
        savedImages.forEach(img => {
          const url = URL.createObjectURL(app.imageManager.toBlob(img));
          AppUI.formPreviewUrls.push(url);
          const chip = document.createElement("div");
          chip.className = "form-photo-chip";
          chip.title = `${img.fileName} (Saved)`;
          chip.innerHTML = `
            <img src="${url}" alt="${escapeHTML(img.fileName)}">
            <button type="button" class="form-photo-chip-remove" title="Delete saved photo">&times;</button>
          `;
          chip.querySelector(".form-photo-chip-remove").onclick = async () => {
            await app.imageManager.deleteImage(img.id);
            AppUI.renderFormPhotosPreview(existingRecord);
            AppUI.renderTable();
            AppUI.renderSettings();
            AppUI.updatePhotoExportMeta();
          };
          container.appendChild(chip);
        });
      }

      AppUI.pendingFormFiles.forEach((file, idx) => {
        const url = URL.createObjectURL(file);
        AppUI.formPreviewUrls.push(url);
        const chip = document.createElement("div");
        chip.className = "form-photo-chip";
        chip.title = `${file.name} (Pending upload)`;
        chip.innerHTML = `
          <img src="${url}" alt="${escapeHTML(file.name)}">
          <button type="button" class="form-photo-chip-remove" title="Remove photo">&times;</button>
        `;
        chip.querySelector(".form-photo-chip-remove").onclick = () => {
          AppUI.pendingFormFiles.splice(idx, 1);
          AppUI.renderFormPhotosPreview(existingRecord);
        };
        container.appendChild(chip);
      });
    }

    static async renderFormNetMeterPreview(existingRecord) {
      const container = document.getElementById("formNetMeterPreview");
      if (!container) return;
      container.innerHTML = "";

      if (AppUI.pendingNetMeterFile) {
        const f = AppUI.pendingNetMeterFile;
        container.innerHTML = `
          <div class="form-pdf-chip">
            <span><strong>PDF Ready:</strong> ${escapeHTML(f.name)} (${formatBytes(f.size)})</span>
            <button type="button" class="btn btn-sm btn-ghost text-danger" id="formNetMeterClearBtn">Remove</button>
          </div>
        `;
        document.getElementById("formNetMeterClearBtn").onclick = () => {
          AppUI.pendingNetMeterFile = null;
          AppUI.renderFormNetMeterPreview(existingRecord);
        };
        return;
      }

      if (existingRecord && !AppUI.pendingRemoveNetMeter) {
        const doc = await app.imageManager.getNetMeterDoc(existingRecord);
        if (doc) {
          container.innerHTML = `
            <div class="form-pdf-chip">
              <span><strong>Attached PDF:</strong> ${escapeHTML(doc.fileName)} (${formatBytes(doc.size)})</span>
              <button type="button" class="btn btn-sm btn-ghost text-danger" id="formNetMeterRemoveSavedBtn">Remove</button>
            </div>
          `;
          document.getElementById("formNetMeterRemoveSavedBtn").onclick = () => {
            AppUI.pendingRemoveNetMeter = true;
            AppUI.renderFormNetMeterPreview(existingRecord);
          };
        }
      }
    }

    static updateFormStatusBadge() {
      const sel = document.getElementById("formSystemStatus");
      const badgeEl = document.getElementById("formStatusLiveBadge");
      if (sel && badgeEl) {
        badgeEl.innerHTML = AppUI.renderStatusPill(sel.value);
      }
    }

    static updateFormRatioPreview() {
      const dcVal = document.getElementById("formDcCapacity").value;
      const acVal = document.getElementById("formInverterCapacity").value;
      const ratioInput = document.getElementById("formDcAcRatio");

      const dc = parseNumeric(dcVal);
      const ac = parseNumeric(acVal);

      if (dc !== null && ac !== null && ac > 0) {
        ratioInput.value = (dc / ac).toFixed(3);
      } else {
        ratioInput.value = "-";
      }
    }

    static bindModals() {
      // Add Modal triggers
      document.getElementById("btnOpenAddModal").onclick = () => AppUI.openAddModal();
      document.getElementById("btnAddNewRecordFromTable").onclick = () => AppUI.openAddModal();
      const btnQuickAddPartner = document.getElementById("btnQuickAddEpcPartner");
      if (btnQuickAddPartner) {
        btnQuickAddPartner.onclick = () => AppUI.openAddModal({ defaultCategory: CATEGORIES.EPC_PARTNER });
      }

      // Close Drawer
      document.getElementById("drawerBtnClose").onclick = () => AppUI.closeDrawer();
      document.getElementById("drawerOverlay").onclick = (e) => {
        if (e.target.id === "drawerOverlay") AppUI.closeDrawer();
      };

      // Close Form Modal
      const formOverlay = document.getElementById("formModalOverlay");
      document.getElementById("formModalCloseBtn").onclick = () => formOverlay.classList.remove("active");
      document.getElementById("formModalCancelBtn").onclick = () => formOverlay.classList.remove("active");

      // Category toggle for EPC Partner mode & ratio/status previews
      const formCategorySelect = document.getElementById("formCategory");
      if (formCategorySelect) {
        formCategorySelect.addEventListener("change", () => AppUI.syncFormCategoryMode({ autoFillPlantId: true }));
      }
      document.getElementById("formDcCapacity").addEventListener("input", () => AppUI.updateFormRatioPreview());
      document.getElementById("formInverterCapacity").addEventListener("input", () => AppUI.updateFormRatioPreview());
      const formStatusSelect = document.getElementById("formSystemStatus");
      if (formStatusSelect) {
        formStatusSelect.addEventListener("change", () => AppUI.updateFormStatusBadge());
      }

      // Submit Form (Add or Edit)
      document.getElementById("recordForm").onsubmit = (e) => {
        e.preventDefault();
        AppUI.handleFormSubmit();
      };

      // Form Site Photos Upload
      const formPhotoBox = document.getElementById("formPhotoDropzone");
      const formPhotoInput = document.getElementById("formSiteImagesInput");
      if (formPhotoBox && formPhotoInput) {
        const getEditingRec = () => {
          const idxStr = document.getElementById("formRecordIndex").value;
          return idxStr !== "" ? app.dataManager.get(parseInt(idxStr, 10)) : null;
        };
        const queueFiles = (fileList) => {
          const valid = Array.from(fileList || []).filter(f => f && f.type && f.type.startsWith("image/"));
          if (valid.length > 0) {
            AppUI.pendingFormFiles.push(...valid);
            AppUI.renderFormPhotosPreview(getEditingRec());
          }
        };
        formPhotoBox.onclick = () => formPhotoInput.click();
        formPhotoBox.ondragover = (e) => {
          e.preventDefault();
          formPhotoBox.classList.add("dragover");
        };
        formPhotoBox.ondragleave = () => formPhotoBox.classList.remove("dragover");
        formPhotoBox.ondrop = (e) => {
          e.preventDefault();
          formPhotoBox.classList.remove("dragover");
          queueFiles(e.dataTransfer.files);
        };
        formPhotoInput.onchange = (e) => {
          queueFiles(e.target.files);
          formPhotoInput.value = "";
        };
      }

      // Form Net Meter PDF Upload
      const formPdfBox = document.getElementById("formNetMeterDropzone");
      const formPdfInput = document.getElementById("formNetMeterPdfInput");
      if (formPdfBox && formPdfInput) {
        const getEditingRec = () => {
          const idxStr = document.getElementById("formRecordIndex").value;
          return idxStr !== "" ? app.dataManager.get(parseInt(idxStr, 10)) : null;
        };
        const setPdfFile = (file) => {
          if (!file) return;
          const isPdf = file.type === "application/pdf" || (file.name || "").toLowerCase().endsWith(".pdf");
          if (!isPdf) {
            AppUI.showToast("Please select a valid PDF file.", "danger");
            return;
          }
          AppUI.pendingNetMeterFile = file;
          AppUI.pendingRemoveNetMeter = false;
          AppUI.renderFormNetMeterPreview(getEditingRec());
        };
        formPdfBox.onclick = () => formPdfInput.click();
        formPdfBox.ondragover = (e) => {
          e.preventDefault();
          formPdfBox.classList.add("dragover");
        };
        formPdfBox.ondragleave = () => formPdfBox.classList.remove("dragover");
        formPdfBox.ondrop = (e) => {
          e.preventDefault();
          formPdfBox.classList.remove("dragover");
          if (e.dataTransfer.files && e.dataTransfer.files[0]) {
            setPdfFile(e.dataTransfer.files[0]);
          }
        };
        formPdfInput.onchange = (e) => {
          if (e.target.files && e.target.files[0]) {
            setPdfFile(e.target.files[0]);
            formPdfInput.value = "";
          }
        };
      }

      // Close Delete Modal
      const deleteOverlay = document.getElementById("deleteModalOverlay");
      document.getElementById("deleteModalCloseBtn").onclick = () => deleteOverlay.classList.remove("active");
      document.getElementById("deleteModalCancelBtn").onclick = () => deleteOverlay.classList.remove("active");

      // Close Import Modal
      const importOverlay = document.getElementById("importModalOverlay");
      document.getElementById("importModalCloseBtn").onclick = () => importOverlay.classList.remove("active");
      document.getElementById("importModalCancelBtn").onclick = () => importOverlay.classList.remove("active");
    }

    static async handleFormSubmit() {
      const indexStr = document.getElementById("formRecordIndex").value;
      const isEditing = indexStr !== "";
      const editIndex = isEditing ? parseInt(indexStr, 10) : -1;

      const platform = document.getElementById("formPlatform").value;
      const category = document.getElementById("formCategory").value;
      const isPartner = category === CATEGORIES.EPC_PARTNER;

      const rawPlantId = document.getElementById("formPlantId").value.trim();
      const plantId = rawPlantId || (isPartner ? "N/A" : "");
      const customer = document.getElementById("formCustomer").value.trim();
      const address = document.getElementById("formAddress").value.trim();
      const commDate = document.getElementById("formCommissioningDate").value.trim();
      const dcVal = document.getElementById("formDcCapacity").value.trim();
      const acVal = document.getElementById("formInverterCapacity").value.trim();
      const bCapVal = document.getElementById("formBatteryCapacity").value.trim();
      const bPowVal = document.getElementById("formBatteryPower").value.trim();
      const grid = document.getElementById("formGridConnection").value;
      const status = document.getElementById("formSystemStatus").value;
      const op = document.getElementById("formGridOperator").value;
      const issueCatEl = document.getElementById("formIssueCategory");
      const issueNotesEl = document.getElementById("formIssueNotes");
      const issueCategory = issueCatEl ? issueCatEl.value : "";
      const issueNotes = issueNotesEl ? issueNotesEl.value.trim() : "";
      const epcPartnerNameEl = document.getElementById("formEpcPartnerName");
      const partnerContactEl = document.getElementById("formPartnerContact");
      const epcPartnerName = isPartner && epcPartnerNameEl ? epcPartnerNameEl.value.trim() : "";
      const partnerContact = isPartner && partnerContactEl ? partnerContactEl.value.trim() : "";

      // Validation
      const errEl = document.getElementById("formPlantIdError");
      errEl.textContent = "";

      if (!plantId) {
        errEl.textContent = "Plant ID is required.";
        document.getElementById("formPlantId").focus();
        return;
      }

      if (!customer) {
        AppUI.showToast(isPartner ? "Please enter Partner / Customer Name." : "Please enter Customer / Owner Name.", "danger");
        document.getElementById("formCustomer").focus();
        return;
      }

      if (!isPartner) {
        const requiredFields = [
          { val: address, id: "formAddress", label: "Site Address" },
          { val: commDate, id: "formCommissioningDate", label: "Commissioning Date" },
          { val: dcVal, id: "formDcCapacity", label: "DC Capacity (kWp)" },
          { val: acVal, id: "formInverterCapacity", label: "Inverter Capacity (kW AC)" }
        ];
        const missing = requiredFields.find(f => !f.val);
        if (missing) {
          AppUI.showToast(`Please enter ${missing.label}.`, "danger");
          const el = document.getElementById(missing.id);
          if (el) el.focus();
          return;
        }
      }

      // Check duplicate Plant ID (unless Plant ID is "N/A")
      if (plantId.toUpperCase() !== "N/A") {
        const all = app.dataManager.getAll();
        const exists = all.some((r, idx) => {
          if (isEditing && idx === editIndex) return false;
          return (r[FIELDS.PLANT_ID] || "").toUpperCase() === plantId.toUpperCase();
        });

        if (exists) {
          errEl.textContent = `Plant ID "${plantId}" is already registered. Duplicate IDs are prevented.`;
          return;
        }
      }

      // Parse numerical values safely
      const dc = parseNumeric(dcVal) !== null ? parseNumeric(dcVal) : (dcVal || "-");
      const ac = parseNumeric(acVal) !== null ? parseNumeric(acVal) : (acVal || "-");
      const bCap = parseNumeric(bCapVal) !== null ? parseNumeric(bCapVal) : (bCapVal || "-");
      const bPow = parseNumeric(bPowVal) !== null ? parseNumeric(bPowVal) : (bPowVal || "-");

      const record = {
        [FIELDS.PLANT_ID]: plantId,
        [FIELDS.CUSTOMER]: customer,
        [FIELDS.ADDRESS]: address || "-",
        [FIELDS.COMMISSIONING_DATE]: commDate || "-",
        [FIELDS.DC_CAPACITY]: dc,
        [FIELDS.INVERTER_CAPACITY]: ac,
        [FIELDS.DC_AC_RATIO]: (parseNumeric(dc) !== null && parseNumeric(ac) !== null && parseNumeric(ac) > 0) ? `=E/F` : "-",
        [FIELDS.BATTERY_CAPACITY]: bCap,
        [FIELDS.BATTERY_POWER]: bPow,
        [FIELDS.GRID_CONNECTION]: grid,
        [FIELDS.SYSTEM_STATUS]: status,
        [FIELDS.GRID_OPERATOR]: op,
        _platform: platform,
        _sourceWorksheet: platform,
        _sourceTable: isPartner ? `EPC_Partner_Registry_Hybrid_${platform.split(" - ")[0]}` : `Solar_Installation_Registry_${platform.split(" - ")[0]}`,
        _category: category,
        _epcPartnerName: epcPartnerName,
        _partnerContact: partnerContact,
        _issueCategory: issueCategory,
        _issueNotes: issueNotes,
        _issueUpdatedAt: (issueCategory || issueNotes) ? new Date().toISOString() : (isEditing && app.dataManager.get(editIndex) ? app.dataManager.get(editIndex)._issueUpdatedAt : undefined)
      };

      const oldRecord = isEditing ? app.dataManager.get(editIndex) : null;
      const oldSiteKey = oldRecord ? getSiteImageKey(oldRecord) : null;
      const displayLabel = isPartner ? `${customer}${epcPartnerName ? ` (${epcPartnerName})` : ""}` : plantId;

      if (isEditing) {
        app.dataManager.update(editIndex, record);
        if (oldSiteKey) {
          await app.imageManager.migrateSiteKey(oldSiteKey, record);
        }
        AppUI.showToast(isPartner ? `Updated EPE partner: ${displayLabel}` : `Updated installation: ${plantId}`, "success");
      } else {
        app.dataManager.add(record);
        AppUI.showToast(isPartner ? `Added new EPE partner: ${displayLabel}` : `Added new installation: ${plantId}`, "success");
      }

      if (AppUI.pendingFormFiles && AppUI.pendingFormFiles.length > 0) {
        const added = await app.imageManager.addImages(record, AppUI.pendingFormFiles);
        if (added > 0) {
          AppUI.showToast(`Attached ${added} photo(s) to ${plantId}.`, "success");
        }
        AppUI.pendingFormFiles = [];
      }

      if (AppUI.pendingRemoveNetMeter && !AppUI.pendingNetMeterFile) {
        await app.imageManager.deleteNetMeterDoc(record);
      }
      if (AppUI.pendingNetMeterFile) {
        const ok = await app.imageManager.saveNetMeterDoc(record, AppUI.pendingNetMeterFile);
        if (ok) {
          AppUI.showToast(`Attached Net Meter PDF to ${plantId}.`, "success");
        }
      }
      AppUI.pendingNetMeterFile = null;
      AppUI.pendingRemoveNetMeter = false;

      document.getElementById("formModalOverlay").classList.remove("active");
      AppUI.renderAll();
      AppUI.updatePhotoExportMeta();
    }

    static openDeleteModal(index) {
      const record = app.dataManager.get(index);
      if (!record) return;

      const overlay = document.getElementById("deleteModalOverlay");
      const preview = document.getElementById("deleteRecordPreview");

      preview.innerHTML = `
        <strong>Plant ID:</strong> ${escapeHTML(record[FIELDS.PLANT_ID])}<br>
        <strong>Customer:</strong> ${escapeHTML(record[FIELDS.CUSTOMER])}<br>
        <strong>Capacity:</strong> ${record[FIELDS.DC_CAPACITY]} kWp • ${record[FIELDS.INVERTER_CAPACITY]} kW AC<br>
        <strong>Platform:</strong> ${escapeHTML(record._platform)}
      `;

      document.getElementById("deleteModalConfirmBtn").onclick = async () => {
        const siteKey = getSiteImageKey(record);
        app.dataManager.delete(index);
        await app.imageManager.deleteBySiteKey(siteKey);
        overlay.classList.remove("active");
        AppUI.showToast(`Record ${record[FIELDS.PLANT_ID]} deleted.`, "info");
        AppUI.renderAll();
        AppUI.updatePhotoExportMeta();
      };

      overlay.classList.add("active");
    }

    // ------------------------------------------------------------------------
    // Import & Export Interactivity
    // ------------------------------------------------------------------------
    static bindImportExport() {
      // Quick Export button in header
      const btnQuickExport = document.getElementById("btnQuickExportExcel");
      if (btnQuickExport) {
        btnQuickExport.onclick = () => ExcelService.exportFullWorkbook(app.dataManager.getAll());
      }

      // Export full excel button in Import/Export tab
      const btnExportFull = document.getElementById("btnExportFullExcel");
      if (btnExportFull) {
        btnExportFull.onclick = () => ExcelService.exportFullWorkbook(app.dataManager.getAll());
      }

      // Export filtered view button in table header
      const btnExportFiltered = document.getElementById("btnExportFiltered");
      if (btnExportFiltered) {
        btnExportFiltered.onclick = () => {
          const filtered = app.filterEngine.apply(app.dataManager.getAll());
          ExcelService.exportCSV(filtered, "Filtered_Solar_Installations.csv");
        };
      }

      // Export CSV
      const btnExportCSV = document.getElementById("btnExportCSV");
      if (btnExportCSV) {
        btnExportCSV.onclick = () => ExcelService.exportCSV(app.dataManager.getAll(), "All_Solar_Installations.csv");
      }

      // Export Single Platform
      const btnExportSingle = document.getElementById("btnExportSinglePlatform");
      if (btnExportSingle) {
        btnExportSingle.onclick = () => {
          const selected = document.getElementById("exportPlatformSelect").value;
          const all = app.dataManager.getAll();
          let filtered;
          if (selected === "EPC Partner Registry") {
            filtered = all.filter(r => r._category === CATEGORIES.EPC_PARTNER);
          } else {
            filtered = all.filter(r => r._platform === selected);
          }
          ExcelService.exportCSV(filtered, `${selected.replace(/[^a-zA-Z0-9]/g, "_")}_Register.csv`);
        };
      }

      // Export Full System Backup (.zip with records, photos, and Net Meter PDFs)
      const btnExportJSON = document.getElementById("btnExportJSONBackup");
      if (btnExportJSON) {
        btnExportJSON.onclick = () => AppUI.createFullBackup(btnExportJSON);
      }

      // Download Filtered Site Photos (Table Header)
      const btnDownloadFilteredImages = document.getElementById("btnDownloadFilteredImages");
      if (btnDownloadFilteredImages) {
        btnDownloadFilteredImages.onclick = () => {
          const filtered = app.filterEngine.apply(app.dataManager.getAll());
          app.imageManager.downloadAllForRecords(filtered, "Filtered_Site_Photos");
        };
      }

      // Download All Site Photos (Import/Export Tab)
      const btnExportAllSitePhotos = document.getElementById("btnExportAllSitePhotos");
      if (btnExportAllSitePhotos) {
        btnExportAllSitePhotos.onclick = () => {
          app.imageManager.downloadAllForRecords(app.dataManager.getAll(), "All_Solar_Site_Photos");
        };
      }

      // Download All Net Meter PDFs (Import/Export Tab)
      const btnExportAllNetMeterPdfs = document.getElementById("btnExportAllNetMeterPdfs");
      if (btnExportAllNetMeterPdfs) {
        btnExportAllNetMeterPdfs.onclick = () => {
          app.imageManager.downloadAllNetMeterDocs(app.dataManager.getAll(), "All_Net_Meter_PDFs");
        };
      }

      // File Dropzone Handling
      const dropzone = document.getElementById("excelDropzone");
      const fileInput = document.getElementById("excelFileInput");

      if (dropzone && fileInput) {
        dropzone.onclick = () => fileInput.click();

        dropzone.ondragover = (e) => {
          e.preventDefault();
          dropzone.classList.add("dragover");
        };

        dropzone.ondragleave = () => {
          dropzone.classList.remove("dragover");
        };

        dropzone.ondrop = (e) => {
          e.preventDefault();
          dropzone.classList.remove("dragover");
          if (e.dataTransfer.files && e.dataTransfer.files[0]) {
            AppUI.processImportFile(e.dataTransfer.files[0]);
          }
        };

        fileInput.onchange = (e) => {
          if (e.target.files && e.target.files[0]) {
            AppUI.processImportFile(e.target.files[0]);
          }
        };
      }
    }

    static processImportFile(file) {
      ExcelService.parseExcelFile(file, (err, result) => {
        if (err) {
          AppUI.showToast(`Import Failed: ${err.error}`, "danger");
          return;
        }

        const modal = document.getElementById("importModalOverlay");
        const body = document.getElementById("importModalBody");
        const commitBtn = document.getElementById("importModalCommitBtn");

        const records = result.importedRecords;
        const validCount = records.length;

        body.innerHTML = `
          <div style="background-color: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 16px;">
            <div style="font-size: 1rem; font-weight: 700; color: #0f172a; margin-bottom: 6px;">
              Workbook Analysis: ${escapeHTML(file.name)}
            </div>
            <div style="font-size: 0.82rem; color: #475569; line-height: 1.6;">
              <strong>Recognized Worksheets:</strong> ${result.worksheets.map(w => `<code>${escapeHTML(w)}</code>`).join(", ")}<br>
              <strong>Detected Installation Records:</strong> ${validCount} rows successfully extracted<br>
              <strong>Field Verification:</strong> 12 original technical columns recognized and preserved
            </div>
          </div>

          <div style="margin-top: 10px;">
            <h4 style="font-size: 0.85rem; font-weight: 700; margin-bottom: 8px;">Extracted Records Preview (First 5):</h4>
            <div class="table-container" style="max-height: 180px;">
              <table class="enterprise-table" style="font-size: 0.75rem;">
                <thead>
                  <tr>
                    <th>Plant ID</th>
                    <th>Customer Name</th>
                    <th>DC (kWp)</th>
                    <th>Inverter AC</th>
                    <th>Platform</th>
                    <th>Category</th>
                  </tr>
                </thead>
                <tbody>
                  ${records.slice(0, 5).map(r => `
                    <tr>
                      <td class="font-mono"><strong>${escapeHTML(r[FIELDS.PLANT_ID])}</strong></td>
                      <td>${escapeHTML(r[FIELDS.CUSTOMER])}</td>
                      <td class="text-right">${r[FIELDS.DC_CAPACITY]}</td>
                      <td class="text-right">${r[FIELDS.INVERTER_CAPACITY]}</td>
                      <td>${escapeHTML(r._platform)}</td>
                      <td>${escapeHTML(r._category)}</td>
                    </tr>
                  `).join("")}
                </tbody>
              </table>
            </div>
          </div>
        `;

        commitBtn.onclick = () => {
          const mode = document.getElementById("importModeSelect").value;
          if (mode === "replace") {
            app.dataManager.records = records;
          } else if (mode === "append") {
            app.dataManager.records = [...app.dataManager.records, ...records];
          } else {
            // Merge & update existing
            const existing = [...app.dataManager.records];
            records.forEach(newRec => {
              const plantId = (newRec[FIELDS.PLANT_ID] || "").toUpperCase();
              if (plantId && plantId !== "N/A") {
                const matchIndex = existing.findIndex(r => (r[FIELDS.PLANT_ID] || "").toUpperCase() === plantId);
                if (matchIndex !== -1) {
                  existing[matchIndex] = newRec;
                  return;
                }
              }
              existing.push(newRec);
            });
            app.dataManager.records = existing;
          }

          app.dataManager.save();
          modal.classList.remove("active");
          AppUI.renderAll();
          AppUI.showToast(`Imported ${records.length} records successfully (${mode} mode).`, "success");
        };

        modal.classList.add("active");
      });
    }

    static updatePhotoExportMeta() {
      const meta = document.getElementById("exportPhotosMeta");
      if (meta && app.imageManager) {
        meta.textContent = `${app.imageManager.totalCount} photo(s) stored (${formatBytes(app.imageManager.totalBytes)}) — organized into site folders`;
      }
      const pdfMeta = document.getElementById("exportNetMeterMeta");
      if (pdfMeta && app.imageManager) {
        pdfMeta.textContent = `${app.imageManager.netMeterCount} Net Meter PDF(s) stored (${formatBytes(app.imageManager.netMeterBytes)})`;
      }
    }

    // ------------------------------------------------------------------------
    // Site Image Lightbox Modal
    // ------------------------------------------------------------------------
    static bindLightbox() {
      const overlay = document.getElementById("imageLightboxOverlay");
      const closeBtn = document.getElementById("lightboxCloseBtn");
      const prevBtn = document.getElementById("lightboxPrevBtn");
      const nextBtn = document.getElementById("lightboxNextBtn");
      const dlBtn = document.getElementById("lightboxDownloadBtn");
      const delBtn = document.getElementById("lightboxDeleteBtn");

      if (closeBtn) closeBtn.onclick = () => AppUI.closeLightbox();
      if (overlay) {
        overlay.onclick = (e) => {
          if (e.target.id === "imageLightboxOverlay") AppUI.closeLightbox();
        };
      }
      if (prevBtn) {
        prevBtn.onclick = () => {
          const st = AppUI.lightboxState;
          if (st.images.length > 1) {
            st.index = (st.index - 1 + st.images.length) % st.images.length;
            AppUI.renderLightboxFrame();
          }
        };
      }
      if (nextBtn) {
        nextBtn.onclick = () => {
          const st = AppUI.lightboxState;
          if (st.images.length > 1) {
            st.index = (st.index + 1) % st.images.length;
            AppUI.renderLightboxFrame();
          }
        };
      }
      if (dlBtn) {
        dlBtn.onclick = () => {
          const st = AppUI.lightboxState;
          const img = st.images[st.index];
          if (img) app.imageManager.downloadSingle(img, st.record);
        };
      }
      if (delBtn) {
        delBtn.onclick = async () => {
          const st = AppUI.lightboxState;
          const img = st.images[st.index];
          if (!img) return;
          await app.imageManager.deleteImage(img.id);
          AppUI.showToast(`Removed ${img.fileName}`, "info");
          st.images.splice(st.index, 1);
          if (st.images.length === 0) {
            AppUI.closeLightbox();
          } else {
            if (st.index >= st.images.length) st.index = st.images.length - 1;
            AppUI.renderLightboxFrame();
          }
          if (st.recordIndex !== undefined && st.recordIndex !== null) {
            await AppUI.renderDrawerPhotos(st.record, st.recordIndex);
          }
          AppUI.renderTable();
          AppUI.renderSettings();
          AppUI.updatePhotoExportMeta();
        };
      }

      window.addEventListener("keydown", (e) => {
        const ol = document.getElementById("imageLightboxOverlay");
        if (!ol || !ol.classList.contains("active")) return;
        if (e.key === "Escape") AppUI.closeLightbox();
        else if (e.key === "ArrowLeft" && prevBtn) prevBtn.click();
        else if (e.key === "ArrowRight" && nextBtn) nextBtn.click();
      });
    }

    static async openLightbox(record, startIndex = 0, recordIndex = null) {
      const images = await app.imageManager.getImages(record);
      if (images.length === 0) return;

      AppUI.lightboxState = {
        images,
        index: Math.max(0, Math.min(startIndex, images.length - 1)),
        record,
        recordIndex,
        activeUrl: null
      };

      AppUI.renderLightboxFrame();
      document.getElementById("imageLightboxOverlay").classList.add("active");
    }

    static renderLightboxFrame() {
      const st = AppUI.lightboxState;
      const img = st.images[st.index];
      if (!img) return;

      if (st.activeUrl) URL.revokeObjectURL(st.activeUrl);
      st.activeUrl = URL.createObjectURL(app.imageManager.toBlob(img));

      document.getElementById("lightboxTitle").textContent = `${st.record[FIELDS.PLANT_ID]} — ${st.record[FIELDS.CUSTOMER]}`;
      document.getElementById("lightboxSubtitle").textContent = img.fileName;
      document.getElementById("lightboxImg").src = st.activeUrl;
      document.getElementById("lightboxCounter").textContent = `${st.index + 1} / ${st.images.length}`;
      document.getElementById("lightboxFileMeta").textContent = `${formatBytes(img.size)} • Added ${new Date(img.createdAt).toLocaleDateString()}`;

      const showNav = st.images.length > 1;
      document.getElementById("lightboxPrevBtn").style.display = showNav ? "flex" : "none";
      document.getElementById("lightboxNextBtn").style.display = showNav ? "flex" : "none";
    }

    static closeLightbox() {
      if (AppUI.lightboxState && AppUI.lightboxState.activeUrl) {
        URL.revokeObjectURL(AppUI.lightboxState.activeUrl);
        AppUI.lightboxState.activeUrl = null;
      }
      const overlay = document.getElementById("imageLightboxOverlay");
      if (overlay) overlay.classList.remove("active");
    }
  }

  // ==========================================================================
  // 11. APPLICATION BOOTSTRAPPER
  // ==========================================================================
  const app = {
    dataManager: new DataManager(),
    imageManager: new SiteImageManager(),
    filterEngine: new FilterEngine(),
    ui: AppUI
  };

  // Expose app globally for inline event handlers and technical debugging
  window.app = app;

  // Launch when DOM is ready
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", () => AppUI.init());
  } else {
    AppUI.init();
  }

})();
