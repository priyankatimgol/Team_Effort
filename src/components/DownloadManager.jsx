import { Box, Button, IconButton } from '@mui/material'
import { Download, X } from 'lucide-react'
import * as XLSX from 'xlsx';

const DownloadManager = ({ sheets, activeSheet, sheetNames, selectedMonths, selectedSystems, employees,clearFile }) => {

  const sanitizeSheetName = (name, suffix, maxLength = 31) => {
    let cleanName = name.toString().trim();
    if (cleanName.includes('<')) {
      cleanName = cleanName.split('<')[0].trim();
    }
    cleanName = cleanName.replace(/[:\\\/\?\*\[\]]/g, '');
    const fullName = `${cleanName}_${suffix}`;
    return fullName.substring(0, maxLength);
  };

  const formatDateCells = (ws) => {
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
  };

  const addVBAModule = (wb) => {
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
  };

  const processCalculatedSheet = (wb, ws, usedSheetNames) => {
    const calculatedData = sheets['Calculated Sheet'];
    const monthlyData = sheets['Monthly Breakdown'];
    const itRequestSheet = sheets['All IT-Request'] || sheets['IT-Request'] || sheets['IT Request'];

    const detailSheetMapping = {};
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

    formatDateCells(ws);

    XLSX.utils.book_append_sheet(wb, ws, activeSheet);
    const fileName = `${activeSheet}_${new Date().toISOString().split('T')[0]}.xlsx`;
    XLSX.writeFile(wb, fileName);
  };

  const downloadCalculatedSheet = () => {
    const wb = XLSX.utils.book_new();
    const calculatedData = sheets['Calculated Sheet'];
    const usedSheetNames = new Set();

    const ws = XLSX.utils.aoa_to_sheet(calculatedData, { cellDates: true });

    processCalculatedSheet(wb, ws, usedSheetNames);

    XLSX.utils.book_append_sheet(wb, ws, 'Calculated Sheet');

    sheetNames.forEach(sheetName => {
      if (sheetName !== 'Calculated Sheet') {
        let otherWs = XLSX.utils.aoa_to_sheet(sheets[sheetName], { cellDates: true });
        formatDateCells(otherWs);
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

    addVBAModule(wb);

    wb.SheetNames.forEach(sheetName => {
      const sheet = wb.Sheets[sheetName];
      formatDateCells(sheet);
    });

    const fileName = `${activeSheet}_${new Date().toISOString().split('T')[0]}.xlsx`;
    XLSX.writeFile(wb, fileName, { bookSST: false, cellStyles: true });
  };

  const downloadAllSheets = () => {
    if (Object.keys(sheets).length === 0) return;

    const wb = XLSX.utils.book_new();
    const usedSheetNames = new Set();

    sheetNames.forEach(sheetName => {
      let ws = XLSX.utils.aoa_to_sheet(sheets[sheetName], { cellDates: true });

      if (sheetName === 'Calculated Sheet') {
        processCalculatedSheet(wb, ws, usedSheetNames);
      }

      formatDateCells(ws);
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
    });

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

    addVBAModule(wb);

    const fileName = `All_Sheets_${new Date().toISOString().split('T')[0]}.xlsx`;
    XLSX.writeFile(wb, fileName, { bookSST: false, cellStyles: true });
  };

  return (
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
      <IconButton
        onClick={clearFile} 
        sx={{ color: 'white' }}>
        <X size={20} />
      </IconButton>
    </Box>
  )
}

export default DownloadManager