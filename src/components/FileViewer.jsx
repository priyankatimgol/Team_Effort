import { useState, useEffect, useMemo } from 'react';
import { Upload, FileSpreadsheet, X, Download } from 'lucide-react';
import {
  Paper,
  Typography,
  Button,
  Box,
  Table,
  TableBody,
  TableCell,
  TableContainer,
  TableHead,
  TableRow,
  IconButton,
  Tabs,
  Tab,
  FormControl,
  InputLabel,
  Select,
  MenuItem,
  Stack,
  Alert as MuiAlert,
  Checkbox,
  OutlinedInput,
  Chip,
  ListItemText,
  CircularProgress,
  Snackbar
} from '@mui/material';
import { Add } from '@mui/icons-material';
import * as XLSX from 'xlsx';
import FilterControls from './FilterControls';

const FileViewer = ({
  file,
  sheets,
  sheetNames,
  activeSheet,
  setActiveSheet,
  isDragging,
  selectedMonths,
  setSelectedMonths,
  selectedSystems,
  setSelectedSystems,
  selectedEmployee,
  setSelectedEmployee,
  availableMonths,
  availableSystems,
  employees,
  attendanceFilters,
  updateAttendanceFilter,
  monthOptions,
  yearOptions,
  attendanceLoading,
  attendanceError,
  fetchAttendanceData,
  attendanceSheetName,
  handleDragOver,
  handleDragLeave,
  handleDrop,
  handleFileInput,
  clearFile,
  formatCellValue,
  handleOpenModal,
  setSheets,
  calculateData,
  attendanceMetaRows = [],
  setAttendanceMetaRows,
  attendanceMetaVersion = 0,
  updateAttendanceSheet,
  apiBaseUrl,
  extractUniqueMonths
}) => {
  const [calculatedFiltersLoading, setCalculatedFiltersLoading] = useState(false);
  const [attendanceSaveLoading, setAttendanceSaveLoading] = useState(false);
  const [attendanceSaveAlert, setAttendanceSaveAlert] = useState(null);
  const [attendanceDirtyMap, setAttendanceDirtyMap] = useState({});

  const calculateAndSetSheet = async () => {
    const monthlyData = sheets['Monthly Breakdown'];
    if (!monthlyData) return;

    const systems = selectedSystems.length === 0 ? [] : selectedSystems;
    const months = selectedMonths.length === 0 ? [] : selectedMonths;
    const monthlyBreakdownMonths = monthlyData && monthlyData.length > 1
      ? extractUniqueMonths(monthlyData)
      : [];

    const updatedCalculatedData = await calculateData(
      monthlyData,
      systems,
      months,
      selectedEmployee,
      monthlyBreakdownMonths
    );

    setSheets(prev => ({
      ...prev,
      'Calculated Sheet': updatedCalculatedData
    }));
  };

  const handleApplyFilters = () => {
    if (calculatedFiltersLoading) return;
    setCalculatedFiltersLoading(true);
    try {
      calculateAndSetSheet();
    } finally {
      setCalculatedFiltersLoading(false);
    }
  };



  const downloadExcel = () => {
    if (!activeSheet || !sheets[activeSheet]) return;
    if (activeSheet === 'Calculated Sheet') {
      downloadCalculatedSheet();
    } else {
      downloadRegularSheet();
    }
  };

  const downloadRegularSheet = () => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(sheets[activeSheet], { cellDates: true });

    const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    for (let R = range.s.r; R <= range.e.r; R++) {
      for (let C = range.s.c; C <= range.e.c; C++) {
        const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
        const cell = ws[cellAddress];

        if (cell && cell.t === 'd') {
          cell.z = 'mm/dd/yyyy hh:mm';
        }
      }
    }

    XLSX.utils.book_append_sheet(wb, ws, activeSheet);
    const fileName = `${activeSheet}_${new Date().toISOString().split('T')[0]}.xlsx`;
    XLSX.writeFile(wb, fileName);
  };


  const downloadCalculatedSheet = () => {

    const wb = XLSX.utils.book_new();
    const calculatedData = sheets['Calculated Sheet'];
    const monthlyData = sheets['Monthly Breakdown'];
    const itRequestSheet = sheets['All IT-Request'] || sheets['IT-Request'] || sheets['IT Request'];

    const detailSheetMapping = {};
    const sanitizeSheetName = (name, suffix, maxLength = 31) => {
      let cleanName = name.toString().trim();
      if (cleanName.includes('<')) {
        cleanName = cleanName.split('<')[0].trim();
      }
      cleanName = cleanName.replace(/[:\\\/\?\*\[\]]/g, '');
      const fullName = `${cleanName}_${suffix}`;
      return fullName.substring(0, maxLength);
    };

    let countOfIDIndex = -1;
    let countOfITRequestIndex = -1;

    if (calculatedData && calculatedData.length > 1) {
      const headers = calculatedData[0];
      countOfIDIndex = headers.findIndex(h =>
        h && h.toString().toLowerCase().includes('count of id')
      );
      countOfITRequestIndex = headers.findIndex(h =>
        h && h.toString().toLowerCase().includes('count of it request')
      );
    }

    const usedSheetNames = new Set();

    if (calculatedData && calculatedData.length > 1) {
      calculatedData.slice(1).forEach((row) => {
        const employeeName = row[0];
        if (!employeeName) return;

        detailSheetMapping[employeeName] = {};

        if (monthlyData && monthlyData.length > 1) {
          const monthlyHeaders = monthlyData[0];
          const deliverySPOCIndex = monthlyHeaders.findIndex(h =>
            h && h.toString().toLowerCase().includes('delivery spoc')
          );
          const monthIndex = monthlyHeaders.findIndex(h =>
            h && h.toString().toLowerCase().trim() === 'month'
          );
          const systemIndex = monthlyHeaders.findIndex(h =>
            h && h.toString().toLowerCase().includes('system impacted')
          );

          if (deliverySPOCIndex !== -1) {
            const filtered = monthlyData.slice(1).filter(dataRow => {
              const spoc = dataRow[deliverySPOCIndex];
              const month = dataRow[monthIndex];
              const system = dataRow[systemIndex];

              const spocMatches = spoc && spoc.toString().trim() === employeeName;
              const monthMatches = selectedMonths.length === 0 ||
                selectedMonths.includes("All") ||
                (month && selectedMonths.includes(month.toString().trim()));
              const systemMatches = selectedSystems.length === 0 ||
                selectedSystems.includes("All") ||
                (system && selectedSystems.includes(system.toString().trim()));

              return spocMatches && monthMatches && systemMatches;
            });

            if (filtered.length > 0) {
              let sheetName = sanitizeSheetName(employeeName, 'MB');

              let counter = 1;
              let uniqueSheetName = sheetName;
              while (usedSheetNames.has(uniqueSheetName)) {
                uniqueSheetName = `${sheetName.substring(0, 28)}_${counter}`;
                counter++;
              }
              usedSheetNames.add(uniqueSheetName);

              const detailWs = XLSX.utils.aoa_to_sheet([monthlyHeaders, ...filtered], { cellDates: true });
              XLSX.utils.book_append_sheet(wb, detailWs, uniqueSheetName);

              detailSheetMapping[employeeName].mbSheet = uniqueSheetName;
            }
          }
        }

        if (itRequestSheet && itRequestSheet.length > 1) {
          const itHeaders = itRequestSheet[0];
          const assignedToIndex = itHeaders.findIndex(h =>
            h && (h.toString().toLowerCase().includes('assignedto.username') ||
              h.toString().toLowerCase().includes('assigned to'))
          );
          const monthIndex = itHeaders.findIndex(h =>
            h && h.toString().toLowerCase().trim() === 'month'
          );

          if (assignedToIndex !== -1 && monthIndex !== -1) {
            let employeeNameOnly = employeeName.toString().trim();
            if (employeeNameOnly.includes('<')) {
              employeeNameOnly = employeeNameOnly.split('<')[0].trim();
            }

            const filtered = itRequestSheet.slice(1).filter(dataRow => {
              const assignedTo = dataRow[assignedToIndex];
              const month = dataRow[monthIndex];

              let employeeMatches = false;
              if (assignedTo) {
                const assignedToClean = assignedTo.toString().trim();
                let assignedToNameOnly = assignedToClean;
                if (assignedToNameOnly.includes('<')) {
                  assignedToNameOnly = assignedToNameOnly.split('<')[0].trim();
                }

                if (assignedToNameOnly.toLowerCase() === employeeNameOnly.toLowerCase()) {
                  employeeMatches = true;
                } else {
                  const assignedToParts = assignedToNameOnly.toLowerCase().split(/\s+/);
                  const employeeParts = employeeNameOnly.toLowerCase().split(/\s+/);
                  let allPartsMatch = employeeParts.every(empPart =>
                    empPart.length > 2 && assignedToParts.some(assignedPart =>
                      assignedPart.includes(empPart) || empPart.includes(assignedPart)
                    )
                  );
                  if (allPartsMatch) {
                    employeeMatches = true;
                  }
                }
              }

              const monthMatches = selectedMonths.length === 0 ||
                selectedMonths.includes("All") ||
                !month ||
                (month && selectedMonths.some(filterMonth => {
                  const filterMonthStr = filterMonth.toString().trim();
                  const monthStr = month.toString().trim();
                  if (filterMonthStr.toLowerCase() === monthStr.toLowerCase()) return true;
                  const filterMonthName = filterMonthStr.split('-')[0];
                  const monthName = monthStr.split('-')[0];
                  if (filterMonthName.toLowerCase() === monthName.toLowerCase()) {
                    const filterYear = filterMonthStr.split('-')[1];
                    const monthYear = monthStr.split('-')[1];
                    if (filterYear && monthYear) {
                      return filterYear === monthYear;
                    }
                    return true;
                  }
                  return false;
                }));

              return employeeMatches && monthMatches;
            });

            if (filtered.length > 0) {
              let sheetName = sanitizeSheetName(employeeName, 'IT');

              let counter = 1;
              let uniqueSheetName = sheetName;
              while (usedSheetNames.has(uniqueSheetName)) {
                uniqueSheetName = `${sheetName.substring(0, 28)}_${counter}`;
                counter++;
              }
              usedSheetNames.add(uniqueSheetName);

              const detailWs = XLSX.utils.aoa_to_sheet([itHeaders, ...filtered], { cellDates: true });
              XLSX.utils.book_append_sheet(wb, detailWs, uniqueSheetName);

              detailSheetMapping[employeeName].itSheet = uniqueSheetName;
            }
          }
        }
      });
    }
    const ws = XLSX.utils.aoa_to_sheet(calculatedData, { cellDates: true });
    if (calculatedData && calculatedData.length > 1) {
      calculatedData.slice(1).forEach((row, rowIndex) => {
        const actualRowIndex = rowIndex + 1;
        const employeeName = row[0];
        const employeeMapping = detailSheetMapping[employeeName];

        if (!employeeMapping) return;
if (
  countOfIDIndex !== -1 &&
  row[countOfIDIndex] != null &&
  row[countOfIDIndex] !== '' &&
  employeeMapping.mbSheet
) {
  const cellAddress = XLSX.utils.encode_cell({
    r: actualRowIndex,
    c: countOfIDIndex
  });

  const value = row[countOfIDIndex];

  ws[cellAddress] = {
     t: 's',
  v: `${value} records`,
  l: {
    Target: `#'${employeeMapping.mbSheet}'!A1`,
    Tooltip: `Open ${employeeMapping.mbSheet}`
  },
    f: `HYPERLINK("#'${employeeMapping.mbSheet}'!A1", "${value}")`,
    s: {
      font: {
        color: { rgb: "0000FF" },
        underline: true
      }
    }
  };
}

        if (
  countOfITRequestIndex !== -1 &&
  row[countOfITRequestIndex] != null &&
  row[countOfITRequestIndex] !== '' &&
  employeeMapping.itSheet
) {
  const cellAddress = XLSX.utils.encode_cell({
    r: actualRowIndex,
    c: countOfITRequestIndex
  });
console.log(cellAddress,"cellAddress")
  const value = row[countOfITRequestIndex];

  ws[cellAddress] = {
   t: 's',
    v: `${value} records`,
  l: {
    Target: `#'${employeeMapping.itSheet}'!A1`,
    Tooltip: `Open ${employeeMapping.itSheet}`
  },
    f: `HYPERLINK("#'${employeeMapping.itSheet}'!A1", "${value}")`,
    s: {
      font: {
        color: { rgb: "0000FF" },
        underline: true
      }
    }
  };
}

      });
    }

    XLSX.utils.book_append_sheet(wb, ws, 'Calculated Sheet');
  sheetNames.forEach(sheetName => {
      if (sheetName !== 'Calculated Sheet') {
        let otherWs = XLSX.utils.aoa_to_sheet(sheets[sheetName], { cellDates: true });
        const range = XLSX.utils.decode_range(otherWs['!ref'] || 'A1');
        for (let R = range.s.r; R <= range.e.r; R++) {
          for (let C = range.s.c; C <= range.e.c; C++) {
            const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
            const cell = otherWs[cellAddress];
            if (cell && cell.t === 'd') {
              cell.z = 'mm/dd/yyyy hh:mm';
            }
          }
        }
        
        XLSX.utils.book_append_sheet(wb, otherWs, sheetName);
      }
    });
 wb.SheetNames.forEach(sheetName => {
      if (sheetName !== 'Calculated Sheet') {
        const sheetIndex = wb.SheetNames.indexOf(sheetName);
        if (sheetIndex !== -1) {
          if (!wb.Workbook) wb.Workbook = {};
          if (!wb.Workbook.Sheets) wb.Workbook.Sheets = [];
          wb.Workbook.Sheets[sheetIndex] = { Hidden: 1 };
        }
      }
    });
  const vbaModule = `
      Attribute VB_Name = "SheetManager"
      Attribute VB_GlobalNameSpace = False
      Attribute VB_Creatable = False
      Option Explicit
      
      Private Sub Workbook_Open()
          ' Hide all detail sheets initially (Excel only)
          Dim ws As Worksheet
          For Each ws In ThisWorkbook.Worksheets
              If InStr(ws.Name, "_MB") > 0 Or InStr(ws.Name, "_IT") > 0 Then
                  ws.Visible = xlSheetHidden
              End If
          Next ws
      End Sub
      
      Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
          ' Hide detail sheets when leaving them (Excel only)
          If InStr(Sh.Name, "_MB") > 0 Or InStr(ws.Name, "_IT") > 0 Then
              Sh.Visible = xlSheetHidden
          End If
      End Sub
      
      Private Sub Workbook_SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
          ' Show target sheet when hyperlink is clicked (Excel only)
          Dim sheetName As String
          Dim targetSheet As Worksheet
          
          ' Extract sheet name from hyperlink target
          sheetName = Mid(Target.SubAddress, 2, InStr(Target.SubAddress, "'") - 2)
          
          ' Only show sheets that end with _MB (Monthly Breakdown from Count of ID)
          If Right(sheetName, 3) = "_MB" Then
              On Error Resume Next
              Set targetSheet = ThisWorkbook.Worksheets(sheetName)
              If Not targetSheet Is Nothing Then
                  targetSheet.Visible = xlSheetVisible
                  targetSheet.Activate
              End If
          End If
      End Sub
    `;
    
    if (!wb.Workbook) wb.Workbook = {};
    if (!wb.Workbook.VBA) wb.Workbook.VBA = {};
    wb.Workbook.VBA.SheetManager = vbaModule;

    wb.SheetNames.forEach(sheetName => {
      const sheet = wb.Sheets[sheetName];
      const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
      for (let R = range.s.r; R <= range.e.r; R++) {
        for (let C = range.s.c; C <= range.e.c; C++) {
          const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
          const cell = sheet[cellAddress];
          if (cell && cell.t === 'd') {
            cell.z = 'mm/dd/yyyy hh:mm';
          }
        }
      }
    });
    const fileName = `${activeSheet}_${new Date().toISOString().split('T')[0]}.xlsx`;
    XLSX.writeFile(wb, fileName, { bookSST: false, cellStyles: true });
  };


  const downloadAllSheets = () => {
    if (Object.keys(sheets).length === 0) return;

    const wb = XLSX.utils.book_new();

    sheetNames.forEach(sheetName => {
      let ws = XLSX.utils.aoa_to_sheet(sheets[sheetName], { cellDates: true });
      
      if (sheetName === 'Calculated Sheet') {
        const calculatedData = sheets[sheetName];
        const monthlyData = sheets['Monthly Breakdown'];
        const itRequestSheet = sheets['All IT-Request'] || sheets['IT-Request'] || sheets['IT Request'];
        
        const detailSheetMapping = {};
        const usedSheetNames = new Set();

        const sanitizeSheetName = (name, suffix, maxLength = 31) => {
          let cleanName = name.toString().trim();
          if (cleanName.includes('<')) {
            cleanName = cleanName.split('<')[0].trim();
          }
          cleanName = cleanName.replace(/[:\\\/\?\*\[\]]/g, '');
          const fullName = `${cleanName}_${suffix}`;
          return fullName.substring(0, maxLength);
        };

        let countOfIDIndex = -1;
        let countOfITRequestIndex = -1;
        if (calculatedData && calculatedData.length > 1) {
          const headers = calculatedData[0];
          countOfIDIndex = headers.findIndex(h =>
            h && h.toString().toLowerCase().includes('count of id')
          );
          countOfITRequestIndex = headers.findIndex(h =>
            h && h.toString().toLowerCase().includes('count of it request')
          );
        }

        if (calculatedData && calculatedData.length > 1) {
          calculatedData.slice(1).forEach((row) => {
            const employeeName = row[0];
            if (!employeeName) return;

            detailSheetMapping[employeeName] = {};

            if (monthlyData && monthlyData.length > 1) {
              const monthlyHeaders = monthlyData[0];
              const deliverySPOCIndex = monthlyHeaders.findIndex(h =>
                h && h.toString().toLowerCase().includes('delivery spoc')
              );
              const monthIndex = monthlyHeaders.findIndex(h =>
                h && h.toString().toLowerCase().trim() === 'month'
              );
              const systemIndex = monthlyHeaders.findIndex(h =>
                h && h.toString().toLowerCase().includes('system impacted')
              );

              if (deliverySPOCIndex !== -1) {
                const filtered = monthlyData.slice(1).filter(dataRow => {
                  const spoc = dataRow[deliverySPOCIndex];
                  const month = dataRow[monthIndex];
                  const system = dataRow[systemIndex];

                  const spocMatches = spoc && spoc.toString().trim() === employeeName;
                  const monthMatches = selectedMonths.length === 0 ||
                    selectedMonths.includes("All") ||
                    (month && selectedMonths.includes(month.toString().trim()));
                  const systemMatches = selectedSystems.length === 0 ||
                    selectedSystems.includes("All") ||
                    (system && selectedSystems.includes(system.toString().trim()));

                  return spocMatches && monthMatches && systemMatches;
                });

                if (filtered.length > 0) {
                  let sheetName = sanitizeSheetName(employeeName, 'MB');
                  let counter = 1;
                  let uniqueSheetName = sheetName;
                  while (usedSheetNames.has(uniqueSheetName)) {
                    uniqueSheetName = `${sheetName.substring(0, 28)}_${counter}`;
                    counter++;
                  }
                  usedSheetNames.add(uniqueSheetName);

                  const detailWs = XLSX.utils.aoa_to_sheet([monthlyHeaders, ...filtered], { cellDates: true });
                  XLSX.utils.book_append_sheet(wb, detailWs, uniqueSheetName);

                  detailSheetMapping[employeeName].mbSheet = uniqueSheetName;
                }
              }
            }

            if (itRequestSheet && itRequestSheet.length > 1) {
              const itHeaders = itRequestSheet[0];
              const assignedToIndex = itHeaders.findIndex(h =>
                h && (h.toString().toLowerCase().includes('assignedto.username') ||
                  h.toString().toLowerCase().includes('assigned to'))
              );
              const monthIndex = itHeaders.findIndex(h =>
                h && h.toString().toLowerCase().trim() === 'month'
              );

              if (assignedToIndex !== -1 && monthIndex !== -1) {
                let employeeNameOnly = employeeName.toString().trim();
                if (employeeNameOnly.includes('<')) {
                  employeeNameOnly = employeeNameOnly.split('<')[0].trim();
                }

                const filtered = itRequestSheet.slice(1).filter(dataRow => {
                  const assignedTo = dataRow[assignedToIndex];
                  const month = dataRow[monthIndex];

                  let employeeMatches = false;
                  if (assignedTo) {
                    const assignedToClean = assignedTo.toString().trim();
                    let assignedToNameOnly = assignedToClean;
                    if (assignedToNameOnly.includes('<')) {
                      assignedToNameOnly = assignedToNameOnly.split('<')[0].trim();
                    }

                    if (assignedToNameOnly.toLowerCase() === employeeNameOnly.toLowerCase()) {
                      employeeMatches = true;
                    } else {
                      const assignedToParts = assignedToNameOnly.toLowerCase().split(/\s+/);
                      const employeeParts = employeeNameOnly.toLowerCase().split(/\s+/);
                      let allPartsMatch = employeeParts.every(empPart =>
                        empPart.length > 2 && assignedToParts.some(assignedPart =>
                          assignedPart.includes(empPart) || empPart.includes(assignedPart)
                        )
                      );
                      if (allPartsMatch) {
                        employeeMatches = true;
                      }
                    }
                  }

                  const monthMatches = selectedMonths.length === 0 ||
                    selectedMonths.includes("All") ||
                    !month ||
                    (month && selectedMonths.some(filterMonth => {
                      const filterMonthStr = filterMonth.toString().trim();
                      const monthStr = month.toString().trim();
                      if (filterMonthStr.toLowerCase() === monthStr.toLowerCase()) return true;
                      const filterMonthName = filterMonthStr.split('-')[0];
                      const monthName = monthStr.split('-')[0];
                      if (filterMonthName.toLowerCase() === monthName.toLowerCase()) {
                        const filterYear = filterMonthStr.split('-')[1];
                        const monthYear = monthStr.split('-')[1];
                        if (filterYear && monthYear) {
                          return filterYear === monthYear;
                        }
                        return true;
                      }
                      return false;
                    }));

                  return employeeMatches && monthMatches;
                });

                if (filtered.length > 0) {
                  let sheetName = sanitizeSheetName(employeeName, 'IT');
                  let counter = 1;
                  let uniqueSheetName = sheetName;
                  while (usedSheetNames.has(uniqueSheetName)) {
                    uniqueSheetName = `${sheetName.substring(0, 28)}_${counter}`;
                    counter++;
                  }
                  usedSheetNames.add(uniqueSheetName);

                  const detailWs = XLSX.utils.aoa_to_sheet([itHeaders, ...filtered], { cellDates: true });
                  XLSX.utils.book_append_sheet(wb, detailWs, uniqueSheetName);

                  detailSheetMapping[employeeName].itSheet = uniqueSheetName;
                }
              }
            }
          });
        }

        if (calculatedData && calculatedData.length > 1) {
          calculatedData.slice(1).forEach((row, rowIndex) => {
            const actualRowIndex = rowIndex + 1;
            const employeeName = row[0];
            const employeeMapping = detailSheetMapping[employeeName];

            if (!employeeMapping) return;

            if (
              countOfIDIndex !== -1 &&
              row[countOfIDIndex] != null &&
              row[countOfIDIndex] !== '' &&
              employeeMapping.mbSheet
            ) {
              const cellAddress = XLSX.utils.encode_cell({
                r: actualRowIndex,
                c: countOfIDIndex
              });

              const value = row[countOfIDIndex];

              ws[cellAddress] = {
                t: 's',
                v: `${value} records`,
                l: {
                  Target: `#'${employeeMapping.mbSheet}'!A1`,
                  Tooltip: `Open ${employeeMapping.mbSheet}`
                },
                f: `HYPERLINK("#'${employeeMapping.mbSheet}'!A1", "${value}")`,
                s: {
                  font: {
                    color: { rgb: "0000FF" },
                    underline: true
                  }
                }
              };
            }

            if (
              countOfITRequestIndex !== -1 &&
              row[countOfITRequestIndex] != null &&
              row[countOfITRequestIndex] !== '' &&
              employeeMapping.itSheet
            ) {
              const cellAddress = XLSX.utils.encode_cell({
                r: actualRowIndex,
                c: countOfITRequestIndex
              });

              const value = row[countOfITRequestIndex];

              ws[cellAddress] = {
                t: 's',
                v: `${value} records`,
                l: {
                  Target: `#'${employeeMapping.itSheet}'!A1`,
                  Tooltip: `Open ${employeeMapping.itSheet}`
                },
                f: `HYPERLINK("#'${employeeMapping.itSheet}'!A1", "${value}")`,
                s: {
                  font: {
                    color: { rgb: "0000FF" },
                    underline: true
                  }
                }
              };
            }
          });
        }
      }
      
      const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
      for (let R = range.s.r; R <= range.e.r; R++) {
        for (let C = range.s.c; C <= range.e.c; C++) {
          const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
          const cell = ws[cellAddress];
          if (cell && cell.t === 'd') {
            cell.z = 'mm/dd/yyyy hh:mm';
          }
        }
      }
      
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
    });

    const fileName = `All_Sheets_${new Date().toISOString().split('T')[0]}.xlsx`;
    
   
    wb.SheetNames.forEach(sheetName => {
     
      if (sheetName.endsWith('_MB') || sheetName.endsWith('_IT')) {
        const sheetIndex = wb.SheetNames.indexOf(sheetName);
        if (sheetIndex !== -1) {
          if (!wb.Workbook) wb.Workbook = {};
          if (!wb.Workbook.Sheets) wb.Workbook.Sheets = [];
          wb.Workbook.Sheets[sheetIndex] = { Hidden: 1 };
        }
      }
    });

  
    const vbaModule = `
      Attribute VB_Name = "SheetManager"
      Attribute VB_GlobalNameSpace = False
      Attribute VB_Creatable = False
      Option Explicit
      
      Private Sub Workbook_Open()
          ' Hide all detail sheets initially (Excel only)
          Dim ws As Worksheet
          For Each ws In ThisWorkbook.Worksheets
              If InStr(ws.Name, "_MB") > 0 Or InStr(ws.Name, "_IT") > 0 Then
                  ws.Visible = xlSheetHidden
              End If
          Next ws
      End Sub
      
      Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
          ' Hide detail sheets when leaving them (Excel only)
          If InStr(Sh.Name, "_MB") > 0 Or InStr(ws.Name, "_IT") > 0 Then
              Sh.Visible = xlSheetHidden
          End If
      End Sub
      
      Private Sub Workbook_SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
          ' Show target sheet when hyperlink is clicked (Excel only)
          Dim sheetName As String
          Dim targetSheet As Worksheet
          
          ' Extract sheet name from hyperlink target
          sheetName = Mid(Target.SubAddress, 2, InStr(Target.SubAddress, "'") - 2)
          
          ' Only show sheets that end with _MB (Monthly Breakdown from Count of ID)
          If Right(sheetName, 3) = "_MB" Then
              On Error Resume Next
              Set targetSheet = ThisWorkbook.Worksheets(sheetName)
              If Not targetSheet Is Nothing Then
                  targetSheet.Visible = xlSheetVisible
                  targetSheet.Activate
              End If
          End If
      End Sub
    `;
    
    if (!wb.Workbook) wb.Workbook = {};
    if (!wb.Workbook.VBA) wb.Workbook.VBA = {};
    wb.Workbook.VBA.SheetManager = vbaModule;
    
    XLSX.writeFile(wb, fileName, { bookSST: false, cellStyles: true });
  };

  const normalizeSelectValue = (value) => {
    if (Array.isArray(value)) return value;
    if (typeof value === 'string') {
      return value.split(',').map(entry => entry.trim()).filter(Boolean);
    }
    return [];
  };

  const isDayColumnHeader = (header) => {
    if (!header) return false;
    return typeof header === 'string' && /^day\d+$/i.test(header.trim());
  };

  const dayColumnHeaders = useMemo(() => {
    const headerRow = sheets[attendanceSheetName]?.[0] || [];
    return headerRow.filter((header) => isDayColumnHeader(header));
  }, [sheets, attendanceSheetName]);

  const getSelectedYearNumber = () => {
    const selectedYearOption = yearOptions.find((option) => String(option.YearId) === String(attendanceFilters.year));
    const yearValue = selectedYearOption?.YearName ?? attendanceFilters.year;
    const parsedYear = Number(yearValue);
    if (!Number.isNaN(parsedYear) && parsedYear > 0) {
      return parsedYear;
    }
    return new Date().getFullYear();
  };

  const getDaysInMonth = (monthId) => {
    const numericMonth = Number(monthId);
    if (Number.isNaN(numericMonth) || numericMonth < 1 || numericMonth > 12) {
      return 31;
    }
    const yearNumber = getSelectedYearNumber();
    return new Date(yearNumber, numericMonth, 0).getDate();
  };

  const getMetaYearNumber = (meta) => {
    if (!meta) return getSelectedYearNumber();
    const possibleYearValues = [meta.yearName, meta.year, meta.YearName, meta.YearId];
    for (const value of possibleYearValues) {
      const parsed = Number(value);
      if (!Number.isNaN(parsed) && parsed > 0) {
        return parsed;
      }
    }
    return getSelectedYearNumber();
  };

  const isWeekendDayForMeta = (dayKey, meta) => {
    if (!meta) return { isWeekend: false, dayType: 'weekday' };
    const dayNumber = parseInt(dayKey.replace(/\D/g, ''), 10);
    if (Number.isNaN(dayNumber)) return { isWeekend: false, dayType: 'weekday' };
    const monthId = Number(meta.monthId);
    if (Number.isNaN(monthId)) return { isWeekend: false, dayType: 'weekday' };
    const daysInMonth = getDaysInMonth(monthId);
    if (dayNumber > daysInMonth) return { isWeekend: false, dayType: 'weekday' };
    const date = new Date(getMetaYearNumber(meta), monthId - 1, dayNumber);
    const day = date.getDay();
    if (day === 0) return { isWeekend: true, dayType: 'sunday' };
    if (day === 6) return { isWeekend: true, dayType: 'saturday' };
    return { isWeekend: false, dayType: 'weekday' };
  };

  const isDayEditableForMeta = (dayKey, meta) => {
    if (!meta) return false;
    const dayNumber = parseInt(dayKey.replace(/\D/g, ''), 10);
    if (Number.isNaN(dayNumber)) return false;
    const monthId = Number(meta.monthId);
    if (Number.isNaN(monthId)) return false;
    if (dayNumber > getDaysInMonth(monthId)) return false;
    const weekendInfo = isWeekendDayForMeta(dayKey, meta);
    return !weekendInfo.isWeekend;
  };

  useEffect(() => {
    setAttendanceDirtyMap({});
    setAttendanceSaveAlert(null);
  }, [attendanceMetaVersion]);

  const handleAttendanceEmployeeChange = (event) => {
    const rawValues = normalizeSelectValue(event.target.value);
    const totalEmployees = employees || [];

    if (rawValues.includes('All')) {
      updateAttendanceFilter('employees', ['All']);
      return;
    }

    if (totalEmployees.length > 0 && rawValues.length === totalEmployees.length) {
      updateAttendanceFilter('employees', ['All']);
      return;
    }

    updateAttendanceFilter('employees', rawValues);
  };

  const handleAttendanceMonthChange = (event) => {
    const rawValues = normalizeSelectValue(event.target.value);
    const totalMonths = monthOptions.map(month => String(month.MonthID));

    if (rawValues.includes('All')) {
      updateAttendanceFilter('months', ['All']);
      return;
    }

    if (totalMonths.length > 0 && rawValues.length === totalMonths.length) {
      updateAttendanceFilter('months', ['All']);
      return;
    }

    updateAttendanceFilter('months', rawValues);
  };

  const renderSelectedValues = (selected, {
    mapper = (val) => val,
    allLabel = 'All',
    emptyLabel
  } = {}) => {
    if (!selected || selected.length === 0) {
      return emptyLabel ?? allLabel;
    }

    if (selected.includes('All')) {
      return allLabel;
    }

    return (
      <Box sx={{ display: 'flex', flexWrap: 'wrap', gap: 0.5 }}>
        {selected.map((value) => (
          <Chip key={value} label={mapper(value)} size="small" />
        ))}
      </Box>
    );
  };

  const monthIdToName = (id) => {
    const match = monthOptions.find(month => String(month.MonthID) === String(id));
    return match ? match.MonthName : id;
  };

  const getMetaKey = (meta) => (meta ? `${meta.employeeId}-${meta.monthId}` : null);

  const getAttendanceDisplayValue = (cell, header, meta) => {
    if (isDayColumnHeader(header)) {
      const weekendInfo = isWeekendDayForMeta(header, meta);
      if (weekendInfo.isWeekend) {
        return 'False';
      }
      const sourceValue = meta?.attendance?.[header];
      const resolvedValue = sourceValue !== undefined ? sourceValue : cell;
      if (resolvedValue === 1 || resolvedValue === '1' || resolvedValue === true) {
        return 'True';
      }
      return 'False';
    }
    return formatCellValue(cell);
  };

  const formatHeaderLabel = (header) => {
    if (typeof header !== 'string' || header.length === 0) {
      return formatCellValue(header);
    }
    return `${header.charAt(0).toUpperCase()}${header.slice(1)}`;
  };

  const parseJsonResponse = async (response) => {
    const contentType = response.headers.get('content-type') || '';
    if (contentType.includes('application/json')) {
      return response.json();
    }
    const text = await response.text();
    const snippet = text ? text.slice(0, 200) : '';
    throw new Error(
      snippet
        ? `Server returned unexpected response (${response.status} ${response.statusText}): ${snippet}`
        : `Server returned unexpected response (${response.status} ${response.statusText}).`
    );
  };

  const toggleDayValue = (rowIndex, cellIndex, meta, dayKey) => {
    if (!meta || !isDayEditableForMeta(dayKey, meta)) return;
    const metaKey = getMetaKey(meta);
    const currentValue = meta.attendance?.[dayKey];
    const normalizedCurrent = currentValue === 1 || currentValue === '1' || currentValue === true ? 1 : 0;
    const nextValue = normalizedCurrent === 1 ? 0 : 1;

    setAttendanceMetaRows?.((prev) => {
      if (!Array.isArray(prev)) return prev;
      return prev.map((item, idx) => {
        if (idx !== rowIndex) return item;
        return {
          ...item,
          attendance: {
            ...(item.attendance || {}),
            [dayKey]: nextValue
          }
        };
      });
    });

    setAttendanceDirtyMap((prev) => {
      const next = { ...prev };
      const existingSet = new Set(next[metaKey] || []);
      existingSet.add(dayKey);
      next[metaKey] = Array.from(existingSet);
      return next;
    });

    if (activeSheet === attendanceSheetName) {
      const currentSheet = sheets[attendanceSheetName];
      if (currentSheet) {
        const targetRowIndex = rowIndex + 1;
        const updatedSheet = currentSheet.map((row, idx) => {
          if (idx !== targetRowIndex) return row;
          return row.map((value, colIdx) => (colIdx === cellIndex ? nextValue : value));
        });
        updateAttendanceSheet?.(updatedSheet);
      }
    }
  };

  const handleSaveAttendance = async () => {
    if (!attendanceFilters.year) {
      setAttendanceSaveAlert({ severity: 'error', message: 'Please select a year before saving attendance.' });
      return;
    }

    if (!attendanceMetaRows || attendanceMetaRows.length === 0) {
      setAttendanceSaveAlert({ severity: 'warning', message: 'Fetch attendance data before attempting to save.' });
      return;
    }

    const updates = attendanceMetaRows
      .map((row) => {
        const metaKey = getMetaKey(row);
        const dirtyDayKeys = attendanceDirtyMap[metaKey];
        if (!dirtyDayKeys || dirtyDayKeys.length === 0) {
          return null;
        }

        const daysPayload = {};

        dayColumnHeaders.forEach((dayKey) => {
          if (!dirtyDayKeys.includes(dayKey)) return;
          const editable = isDayEditableForMeta(dayKey, row);
          if (!editable) return;
          if (Object.prototype.hasOwnProperty.call(row.attendance || {}, dayKey)) {
            const value = row.attendance[dayKey];
            daysPayload[dayKey] = value === 1 || value === '1' || value === true ? 1 : 0;

            const dayNumber = parseInt(dayKey.replace(/\D/g, ''), 10);
            if (!isNaN(dayNumber) && dayNumber >= 1 && dayNumber <= 31) {
              const year = attendanceFilters.year || new Date().getFullYear();

            }
          }
        });

        if (Object.keys(daysPayload).length === 0) {
          return null;
        }

        return {
          employeeId: row.employeeId,
          monthId: row.monthId,
          days: daysPayload,

        };
      })
      .filter(Boolean);

    if (updates.length === 0) {
      return;
    }

    setAttendanceSaveLoading(true);
    setAttendanceSaveAlert(null);
    try {
      const response = await fetch(`${apiBaseUrl}/attendance/bulk`, {
        method: 'PUT',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          year: attendanceFilters.year,
          updates,
          suppressWarnings: true
        })
      });

      const data = await parseJsonResponse(response);

      if (!response.ok || !data.success) {
        setAttendanceSaveAlert({ severity: 'error', message: 'Failed to save attendance data' });
        throw new Error(data.error || 'Failed to save attendance data');
      }

      setAttendanceDirtyMap({});
      setAttendanceSaveAlert({ severity: 'success', message: 'Attendance saved successfully.' });


      setAttendanceSaveLoading(false);

      try {
        await fetchAttendanceData(false);
      } catch (fetchError) {
        console.error('Error fetching attendance data after save:', fetchError);
      }
    } catch (error) {
      setAttendanceSaveAlert({
        severity: 'error',
        message: error.message || 'Unable to save attendance data.'
      });
    } finally {
      setAttendanceSaveLoading(false);
    }
  };

  return (
    <>
      {!file ? (
        <Paper
          onDragOver={handleDragOver}
          onDragLeave={handleDragLeave}
          onDrop={handleDrop}
          elevation={isDragging ? 8 : 1}
          sx={{
            p: 6,
            textAlign: 'center',
            border: 3,
            borderStyle: 'dashed',
            borderColor: isDragging ? 'primary.main' : 'grey.300',
            bgcolor: isDragging ? 'primary.50' : 'background.paper',
            cursor: 'pointer',
            transition: 'all 0.3s',
            transform: isDragging ? 'scale(1.02)' : 'scale(1)',
          }}
        >
          <Upload size={64} color="#1976d2" style={{ marginBottom: '1rem' }} />
          <Typography variant="h5" fontWeight={600} color="text.primary" gutterBottom>
            {isDragging ? 'Drop your file here' : 'Drag & Drop Excel File'}
          </Typography>
          <Typography variant="body2" color="text.secondary" sx={{ my: 2 }}>
            or
          </Typography>
          <label>
            <input
              type="file"
              accept=".xlsx,.xls"
              onChange={handleFileInput}
              style={{ display: 'none' }}
            />
            <Button variant="contained" component="span" size="large">
              Browse Files
            </Button>
          </label>
          <Typography variant="caption" display="block" color="text.secondary" sx={{ mt: 2 }}>
            Supported formats: .xlsx, .xls
          </Typography>
        </Paper>
      ) : (
        <Paper elevation={3}>
          <Box sx={{ bgcolor: 'primary.main', color: 'white', p: 2, display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
            <Box sx={{ display: 'flex', alignItems: 'center', gap: 2 }}>
              <FileSpreadsheet size={24} />
              <Box>
                <Typography variant="h6" fontWeight={600}>
                  {file.name}
                </Typography>
                <Typography variant="caption">
                  {sheetNames.length} sheet{sheetNames.length !== 1 ? 's' : ''} found
                </Typography>
              </Box>
            </Box>
            <Box sx={{ display: 'flex', gap: 1 }}>
              <Button
                variant="outlined"
                size="small"
                startIcon={<Download size={16} />}
                onClick={downloadExcel}
                sx={{
                  color: 'white',
                  borderColor: 'white',
                  '&:hover': {
                    borderColor: 'white',
                    bgcolor: 'rgba(255,255,255,0.1)'
                  }
                }}
              >
                Download Current Sheet
              </Button>
              <Button
                variant="outlined"
                size="small"
                startIcon={<Download size={16} />}
                onClick={downloadAllSheets}
                sx={{
                  color: 'white',
                  borderColor: 'white',
                  '&:hover': {
                    borderColor: 'white',
                    bgcolor: 'rgba(255,255,255,0.1)'
                  }
                }}
              >
                Download All Sheets
              </Button>
              <IconButton onClick={clearFile} sx={{ color: 'white' }}>
                <X size={20} />
              </IconButton>
            </Box>
          </Box>

          {sheetNames.length > 0 && (
            <Tabs
              value={activeSheet}
              onChange={(e, newValue) => setActiveSheet(newValue)}
              variant="scrollable"
              scrollButtons="auto"
              sx={{
                borderBottom: 1,
                borderColor: 'divider',
                px: 2,
                '& .MuiTab-root': {
                  textTransform: 'none',
                  fontSize: '0.875rem',
                  fontWeight: 500,
                  minHeight: '48px'
                },
                '& .Mui-selected': {
                  color: 'primary.main',
                  fontWeight: 600
                }
              }}
            >
              {sheetNames.map((name) => (
                <Tab key={name} label={name} value={name} />
              ))}
            </Tabs>
          )}

          {activeSheet === 'Calculated Sheet' && (
            <FilterControls
              selectedMonths={selectedMonths}
              setSelectedMonths={setSelectedMonths}
              selectedSystems={selectedSystems}
              setSelectedSystems={setSelectedSystems}
              selectedEmployee={selectedEmployee}
              setSelectedEmployee={setSelectedEmployee}
              availableMonths={availableMonths}
              availableSystems={availableSystems}
              employees={employees}
              applyFilters={handleApplyFilters}
              applyFiltersLoading={calculatedFiltersLoading}
            />
          )}

          {activeSheet === attendanceSheetName && (
            <Box sx={{ p: 2, borderBottom: 1, borderColor: 'divider', bgcolor: 'grey.50' }}>
              <Box sx={{ display: 'flex', gap: 2, mb: 2, flexWrap: 'wrap' }}>
                <FormControl sx={{ flex: 1, minWidth: 250 }} size="small">
                  <InputLabel id="attendance-employee-label">Employee</InputLabel>
                  <Select
                    labelId="attendance-employee-label"
                    multiple
                    value={attendanceFilters.employees || ['All']}
                    onChange={handleAttendanceEmployeeChange}
                    input={<OutlinedInput label="Employee" />}
                    renderValue={(selected) => renderSelectedValues(selected, {
                      allLabel: 'All Employees',
                      emptyLabel: 'All Employees'
                    })}
                  >
                    <MenuItem value="All">
                      <Checkbox checked={attendanceFilters.employees?.includes('All')} />
                      <ListItemText primary="All Employees" />
                    </MenuItem>
                    {employees.map((emp) => (
                      <MenuItem key={emp} value={emp}>
                        <Checkbox checked={attendanceFilters.employees?.includes('All') || attendanceFilters.employees?.includes(emp)} />
                        <ListItemText primary={emp} />
                      </MenuItem>
                    ))}
                  </Select>
                </FormControl>

                <FormControl sx={{ flex: 1, minWidth: 250 }} size="small">
                  <InputLabel id="attendance-month-label">Month</InputLabel>
                  <Select
                    labelId="attendance-month-label"
                    multiple
                    value={attendanceFilters.months || ['All']}
                    onChange={handleAttendanceMonthChange}
                    input={<OutlinedInput label="Month" />}
                    renderValue={(selected) => renderSelectedValues(selected, {
                      mapper: monthIdToName,
                      allLabel: 'All Months',
                      emptyLabel: 'All Months'
                    })}
                  >
                    <MenuItem value="All">
                      <Checkbox checked={attendanceFilters.months?.includes('All')} />
                      <ListItemText primary="All Months" />
                    </MenuItem>
                    {monthOptions.map((month) => (
                      <MenuItem key={month.MonthID} value={String(month.MonthID)}>
                        <Checkbox checked={attendanceFilters.months?.includes('All') || attendanceFilters.months?.includes(String(month.MonthID))} />
                        <ListItemText primary={month.MonthName} />
                      </MenuItem>
                    ))}
                  </Select>
                </FormControl>

                <FormControl sx={{ flex: 1, minWidth: 250 }} size="small">
                  <InputLabel id="attendance-year-label">Year</InputLabel>
                  <Select
                    labelId="attendance-year-label"
                    value={attendanceFilters.year || ''}
                    label="Year"
                    onChange={(e) => updateAttendanceFilter('year', e.target.value)}
                  >
                    {yearOptions.map((year) => (
                      <MenuItem key={year.YearId} value={String(year.YearId)}>
                        {year.YearName}
                      </MenuItem>
                    ))}
                  </Select>
                </FormControl>

                <Box sx={{ display: 'flex', gap: 2, flexWrap: 'wrap' }}>
                  <Button
                    variant="contained"
                    color="primary"
                    onClick={fetchAttendanceData}
                    disabled={attendanceLoading}
                    sx={{
                      minWidth: 180,
                      color: 'white !important',
                      '&.Mui-disabled': {
                        color: 'white',

                      }
                    }}
                    startIcon={attendanceLoading ? <CircularProgress size={18} sx={{ color: 'white' }} /> : null}
                  >
                    {attendanceLoading ? 'Fetching...' : 'Fetch Attendance'}
                  </Button>
                  <Button
                    variant="outlined"
                    color="primary"
                    onClick={handleSaveAttendance}
                    disabled={attendanceSaveLoading || attendanceMetaRows.length === 0}
                    sx={{ minWidth: 180 }}
                    startIcon={attendanceSaveLoading ? <CircularProgress size={24} sx={{ color: 'blue' }} /> : null}
                  >
                    Save Attendance
                  </Button>
                </Box>
              </Box>

            </Box>
          )}

          {activeSheet && sheets[activeSheet] && (
            <TableContainer sx={{ maxHeight: 600 }}>
              <Table stickyHeader size="small" sx={{
                '& .MuiTableCell-root': {
                  border: '1px solid #e0e0e0',
                  padding: '12px 16px',
                  fontSize: '0.875rem',
                  whiteSpace: 'nowrap'
                }
              }}>
                <TableHead>
                  <TableRow>
                    {sheets[activeSheet][0]?.map((header, index) => (
                      <TableCell
                        key={index}
                        sx={{
                          fontWeight: 600,
                          bgcolor: '#f5f5f5',
                          color: '#424242',
                          fontSize: '0.875rem',
                          borderBottom: '2px solid #e0e0e0',
                          position: 'sticky',
                          top: 0,
                          zIndex: 10,
                          minWidth: '120px'
                        }}
                      >
                        {formatHeaderLabel(header)}
                      </TableCell>
                    ))}
                  </TableRow>
                </TableHead>
                <TableBody>
                  {Array.isArray(sheets[activeSheet]) ? sheets[activeSheet].slice(1).map((row, rowIndex) => (
                    <TableRow
                      key={rowIndex}
                      hover
                      sx={{
                        '&:hover': {
                          bgcolor: '#f5f5f5'
                        },
                        '&:nth-of-type(even)': {
                          bgcolor: '#fafafa'
                        }
                      }}
                    >
                      {row.map((cell, cellIndex) => {
                        const headerRow = sheets[activeSheet][0] || [];
                        const header = headerRow[cellIndex];
                        const isCountColumn = header && header.toString().toLowerCase().includes('count');
                        const isDayColumn = isDayColumnHeader(header);
                        const meta = activeSheet === attendanceSheetName ? attendanceMetaRows[rowIndex] : null;
                        const displayValue = getAttendanceDisplayValue(cell, header, meta);
                        const editableDay = isDayColumn && meta ? isDayEditableForMeta(header, meta) : false;
                        const weekendInfo = isDayColumn && meta ? isWeekendDayForMeta(header, meta) : { isWeekend: false, dayType: 'weekday' };

                        const getWeekendColors = (dayType) => {
                          if (dayType === 'saturday') {
                            return {
                              bgcolor: '#fff3e0',
                              color: '#e65100',
                              borderColor: '#ffcc80'
                            };
                          } else if (dayType === 'sunday') {
                            return {
                              bgcolor: '#fce4ec',
                              color: '#c2185b',
                              borderColor: '#f8bbd9'
                            };
                          }
                          return {
                            bgcolor: 'transparent',
                            color: '#616161',
                            borderColor: 'transparent'
                          };
                        };

                        const weekendColors = getWeekendColors(weekendInfo.dayType);

                        return (
                          <TableCell
                            key={cellIndex}
                            sx={{
                              color: weekendColors.color,
                              fontSize: '0.875rem',
                              minWidth: '120px',
                              bgcolor: weekendColors.bgcolor,
                              border: weekendInfo.isWeekend ? `1px solid ${weekendColors.borderColor}` : '1px solid rgba(224, 224, 224, 1)',
                              fontWeight: weekendInfo.isWeekend ? 600 : 400
                            }}
                          >
                            {isCountColumn ? (
                              <Box sx={{ display: 'flex', alignItems: 'center', gap: 1 }}>
                                <span>{displayValue}</span>
                                <IconButton
                                  size="small"
                                  onClick={() => handleOpenModal(row[0], header)}
                                  sx={{
                                    bgcolor: '#1976d2',
                                    color: 'white',
                                    width: 24,
                                    height: 24,
                                    '&:hover': {
                                      bgcolor: '#1565c0'
                                    }
                                  }}
                                >
                                  <Add sx={{ fontSize: 16 }} />
                                </IconButton>
                              </Box>
                            ) : isDayColumn && meta ? (
                              <Button
                                variant={displayValue === 'True' ? 'contained' : 'outlined'}
                                size="small"
                                disabled={!editableDay}
                                onClick={() => toggleDayValue(rowIndex, cellIndex, meta, header)}
                                sx={{
                                  bgcolor: weekendInfo.isWeekend ?
                                    (displayValue === 'True' ? weekendColors.bgcolor : 'white') :
                                    (displayValue === 'True' ? 'primary.main' : 'white'),
                                  color: weekendInfo.isWeekend ?
                                    weekendColors.color :
                                    (displayValue === 'True' ? 'white' : 'primary.main'),
                                  borderColor: weekendInfo.isWeekend ? weekendColors.borderColor : 'primary.main',
                                  '&:hover': {
                                    bgcolor: weekendInfo.isWeekend ?
                                      weekendColors.bgcolor :
                                      (displayValue === 'True' ? 'primary.dark' : 'primary.light'),
                                  },
                                  '&.Mui-disabled': {
                                    bgcolor: weekendInfo.isWeekend ? weekendColors.bgcolor : 'grey.100',
                                    color: weekendInfo.isWeekend ? weekendColors.color : 'grey.500',
                                    borderColor: weekendInfo.isWeekend ? weekendColors.borderColor : 'grey.300'
                                  }
                                }}
                              >
                                {displayValue}
                              </Button>
                            ) : (
                              displayValue
                            )}
                          </TableCell>
                        );
                      })}
                    </TableRow>
                  )) : (
                    <TableRow>
                      <TableCell colSpan={Array.isArray(sheets[activeSheet]) && sheets[activeSheet].length > 0 ? sheets[activeSheet][0].length : 1} align="center">
                        No data available
                      </TableCell>
                    </TableRow>
                  )}
                </TableBody>
              </Table>
            </TableContainer>
          )}
        </Paper>
      )}
      <Snackbar
        open={Boolean(attendanceSaveAlert)}
        autoHideDuration={4000}
        onClose={() => setAttendanceSaveAlert(null)}
        anchorOrigin={{ vertical: 'top', horizontal: 'right' }}
      >
        {attendanceSaveAlert ? (
          <MuiAlert
            severity={attendanceSaveAlert.severity}
            elevation={6}
            variant="filled"
            onClose={() => setAttendanceSaveAlert(null)}
            sx={{ width: '100%' }}
          >
            {attendanceSaveAlert.message}
          </MuiAlert>
        ) : null}
      </Snackbar>
    </>
  );
};

export default FileViewer;
