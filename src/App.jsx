import { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';
import {
  Container,
  Typography,
  Box,
  CircularProgress,
  Alert
} from '@mui/material';
import EmployeeDetailsModal from './components/EmployeeDetailsModal';
import FileViewer from './components/FileViewer';

const API_BASE_URL = 'http://localhost:5000/api';
const ATTENDANCE_SHEET_NAME = 'Attendance Master';

const createAttendancePlaceholder = () => ([
  ['Select an employee, month, and year, then click "Fetch Attendance"']
]);

function App() {
  const [file, setFile] = useState(null);
  const [sheets, setSheets] = useState({ [ATTENDANCE_SHEET_NAME]: createAttendancePlaceholder() });
  const [sheetNames, setSheetNames] = useState([ATTENDANCE_SHEET_NAME]);
  const [activeSheet, setActiveSheet] = useState(ATTENDANCE_SHEET_NAME);
  const [isDragging, setIsDragging] = useState(false);
  const [selectedMonths, setSelectedMonths] = useState(["All"]);
  const [selectedEmployee, setSelectedEmployee] = useState('All');
  const [selectedSystems, setSelectedSystems] = useState(["All"]);
  const [availableMonths, setAvailableMonths] = useState([]);
  const [availableSystems, setAvailableSystems] = useState([]);
  const [openModal, setOpenModal] = useState(false);
  const [modalEmployee, setModalEmployee] = useState('');
  const [employeeDetails, setEmployeeDetails] = useState([]);
  const [attendanceSheetData, setAttendanceSheetData] = useState([
    ['Select an employee, month, and year, then click "Fetch Attendance"']
  ]);
  const [attendanceMetaRows, setAttendanceMetaRows] = useState([]);
  const [monthOptions, setMonthOptions] = useState([]);
  const [yearOptions, setYearOptions] = useState([]);
  const [hasAutoFetchedAttendance, setHasAutoFetchedAttendance] = useState(false);
  const [employeeMasterData, setEmployeeMasterData] = useState([]);

  const fetchEmployeeMasterData = async () => {
    if (employeeMasterData.length > 0) {
      return employeeMasterData;
    }

    try {
      const response = await fetch(`${API_BASE_URL}/employees`, {
        method: 'GET',
        headers: {
          'Content-Type': 'application/json'
        }
      });

      const data = await response.json();
      if (data.success && data.employees) {
        setEmployeeMasterData(data.employees);
        return data.employees;
      }
    } catch (error) {
      console.error('Error fetching employee master data:', error);
    }

    return [];
  };

  const [hasRunAttendanceProcedure, setHasRunAttendanceProcedure] = useState(false);
  const [attendanceFilters, setAttendanceFilters] = useState({
    employees: ['All'],
    months: ['All'],
    year: ''
  });
  const [attendanceLoading, setAttendanceLoading] = useState(false);
  const [attendanceError, setAttendanceError] = useState(null);
  const [attendanceMetaVersion, setAttendanceMetaVersion] = useState(0);
  const [monthlyBreakdownMonths, setMonthlyBreakdownMonths] = useState([]);

  const [employees, setEmployees] = useState([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(null);

  const ensureAttendanceFirst = (names = []) => {
    const filtered = names.filter(name => name !== ATTENDANCE_SHEET_NAME);
    return [ATTENDANCE_SHEET_NAME, ...filtered];
  };

  const updateAttendanceSheet = (data) => {
    setAttendanceSheetData(data);
    setSheets(prev => {
      const newSheets = {
        ...prev,
        [ATTENDANCE_SHEET_NAME]: data
      };
      return newSheets;
    });
    setSheetNames(prev => ensureAttendanceFirst(prev));
  };

  useEffect(() => {
    fetchEmployeesFromDB();
    fetchMonthOptions();
    fetchYearOptions();
  }, []);

  useEffect(() => {
    if ((attendanceFilters.employees === undefined || attendanceFilters.employees === null) && employees.length > 0) {
      setAttendanceFilters(prev => ({ ...prev, employees: ['All'] }));
    }
  }, [employees, attendanceFilters.employees]);

  useEffect(() => {
    if ((attendanceFilters.months === undefined || attendanceFilters.months === null) && monthOptions.length > 0) {
      setAttendanceFilters(prev => ({ ...prev, months: ['All'] }));
    }
  }, [monthOptions, attendanceFilters.months]);

  useEffect(() => {
    if (!attendanceFilters.year && yearOptions.length > 0) {
      setAttendanceFilters(prev => ({ ...prev, year: prev.year || String(yearOptions[0].YearId) }));
    }
  }, [yearOptions, attendanceFilters.year]);

  useEffect(() => {
    if (attendanceSheetData && attendanceSheetData.length > 0) {
      setSheets(prev => ({
        ...prev,
        [ATTENDANCE_SHEET_NAME]: attendanceSheetData
      }));
    }
  }, [attendanceSheetData]);

  const updateAttendanceFilter = (field, value) => {
    setAttendanceFilters(prev => ({
      ...prev,
      [field]: value
    }));
  };

  const fetchEmployeesFromDB = async () => {
    setLoading(true);
    setError(null);
    try {
      const response = await fetch(`${API_BASE_URL}/employees`);

      if (!response.ok) {
        throw new Error('Failed to fetch employees from database');
      }

      const data = await response.json();
      if (data.success && data.employees) {
        const employeeList = data.employees.map(emp => emp.EmpName);
        setEmployees(employeeList);
      } else {
        throw new Error('Invalid response from server');
      }
    } catch (err) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  };

  const fetchMonthOptions = async () => {
    try {
      const response = await fetch(`${API_BASE_URL}/months`);
      if (!response.ok) {
        throw new Error('Failed to fetch months');
      }

      const data = await response.json();
      if (data.success && data.months) {
        setMonthOptions(data.months);
      }
    } catch (err) {
      setError(err.message);
    }
  };

  const fetchYearOptions = async () => {
    try {
      const response = await fetch(`${API_BASE_URL}/years`);
      if (!response.ok) {
        throw new Error('Failed to fetch years');
      }

      const data = await response.json();
      if (data.success && data.years) {
        setYearOptions(data.years);
        const preferredYear = data.years.find(y => String(y.YearName) === '2025');
        const fallbackYear = data.years[0];
        const defaultYearId = preferredYear?.YearId ?? fallbackYear?.YearId;
        if (defaultYearId) {
          setAttendanceFilters(prev => ({
            ...prev,
            year: prev.year || String(defaultYearId)
          }));
        }
      }
    } catch (err) {
      setError(err.message);
    }
  };

  const fetchAttendanceData = async (showLoader = true) => {
    if (!attendanceFilters.year) {
      setAttendanceError('Please select a year');
      return;
    }

    if (showLoader) {
      setAttendanceLoading(true);
    }
    setAttendanceError(null);
    try {
      const selectedEmployees = !attendanceFilters.employees
        ? employees
        : attendanceFilters.employees.includes('All')
          ? employees
          : attendanceFilters.employees;

      const selectedMonths = attendanceFilters.months.includes('All') || attendanceFilters.months.length === 0
        ? monthOptions.map(m => String(m.MonthID))
        : attendanceFilters.months;

      if (!selectedEmployees || selectedEmployees.length === 0) {
        throw new Error('Please select at least one employee');
      }

      if (!selectedMonths || selectedMonths.length === 0) {
        throw new Error('Please select at least one month');
      }

      const lookupYearRecord = yearOptions.find(y => String(y.YearId) === attendanceFilters.year);
      if (!lookupYearRecord) {
        throw new Error('Invalid year selected');
      }

      const isAllEmployeesSelected = attendanceFilters.employees?.includes('All');
      const isAllMonthsSelected = attendanceFilters.months?.includes('All');
      const shouldRunUpdateProcedure = !hasRunAttendanceProcedure && isAllEmployeesSelected && isAllMonthsSelected;

      const payload = {
        employeeNames: selectedEmployees,
        monthIds: selectedMonths,
        year: attendanceFilters.year,
        runUpdateProcedure: shouldRunUpdateProcedure
      };

      const response = await fetch(`${API_BASE_URL}/attendance/bulk`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(payload)
      });

      const data = await response.json();

      if (!response.ok || !data.success) {
        throw new Error(data.error || 'Failed to fetch attendance data');
      }

      const results = Array.isArray(data.results) ? data.results : [];
      if (results.length === 0) {
        throw new Error('No attendance data found for the selected filters');
      }

      const dayColumnSet = new Set();
      const trailingColumnSet = new Set();

      results.forEach(({ attendance }) => {
        Object.keys(attendance).forEach(key => {
          if (/^day\d+$/i.test(key)) {
            dayColumnSet.add(key);
          } else if (!['EmpID', 'MonthID', 'YearId'].includes(key)) {
            trailingColumnSet.add(key);
          }
        });
      });

      const dayColumns = Array.from(dayColumnSet).sort((a, b) => parseInt(a.replace(/\D/g, ''), 10) - parseInt(b.replace(/\D/g, ''), 10));
      const trailingColumns = Array.from(trailingColumnSet);

      const headerRow = [
        'Employee Name',
        'Employee ID',
        'Month',
        'Year',
        ...dayColumns,
        ...trailingColumns
      ];

      const yearRecord = data.year || lookupYearRecord || { YearName: attendanceFilters.year };

      const dataRows = results.map(result => {
        return [
          result.employeeName,
          result.employeeId,
          result.monthName,
          yearRecord.YearName,
          ...dayColumns.map(key => result.attendance[key] ?? ''),
          ...trailingColumns.map(key => result.attendance[key] ?? '')
        ];
      });

      const sheetData = [headerRow, ...dataRows];
      updateAttendanceSheet(sheetData);

      setAttendanceMetaRows(results);
      setAttendanceMetaVersion(prev => prev + 1);
      setActiveSheet(ATTENDANCE_SHEET_NAME);

      if (shouldRunUpdateProcedure) {
        setHasRunAttendanceProcedure(true);
      }

      if (Array.isArray(data.warnings) && data.warnings.length > 0) {
        setAttendanceError(`Fetched with warnings: ${data.warnings.join('; ')}`);
      }
    } catch (err) {
      setAttendanceError(err.message);
      updateAttendanceSheet([
        ['Attendance data error'],
        [err.message || 'Unable to fetch attendance data']
      ]);
      setAttendanceMetaVersion(prev => prev + 1);
    } finally {
      if (showLoader) {
        setAttendanceLoading(false);
      }
    }
  };

  const handleOpenModal = (employeeName, columnHeader = null) => {
    if (columnHeader && columnHeader.toString().toLowerCase().includes('it request')) {
      handleITRequestModal(employeeName, columnHeader);
      return;
    }

    const monthlyData = sheets['Monthly Breakdown'];
    if (!monthlyData) return;

    const headers = monthlyData[0];

    const spocIndex = headers.findIndex(h =>
      h && h.toString().toLowerCase().includes('delivery spoc')
    );

    const monthIndex = headers.findIndex(h =>
      h && h.toString().toLowerCase().trim() === 'month'
    );

    const systemIndex = headers.findIndex(h =>
      h && h.toString().toLowerCase().includes('system impacted')
    );

    if (spocIndex === -1) return;

    const filtered = monthlyData.slice(1).filter(row => {
      const empMatch = row[spocIndex]?.toString().trim() === employeeName;
      const monthMatch =
        selectedMonths.length === 0 ||
        selectedMonths.includes("All") ||
        selectedMonths.includes(row[monthIndex]);
      const systemMatch =
        selectedSystems.length === 0 ||
        selectedSystems.includes("All") ||
        selectedSystems.includes(row[systemIndex]);

      return empMatch && monthMatch && systemMatch;
    });

    setModalEmployee(employeeName);
    setEmployeeDetails([headers, ...filtered]);
    setOpenModal(true);
  };

  const handleITRequestModal = (employeeName, columnHeader) => {
    const itRequestSheet = sheets['All IT-Request'] || sheets['IT-Request'] || sheets['IT Request'];
    if (!itRequestSheet) return;

    const headers = itRequestSheet[0];

    const assignedToIndex = headers.findIndex(h =>
      h && (h.toString().toLowerCase().includes('assignedto.username') ||
        h.toString().toLowerCase().includes('assigned to'))
    );

    const monthIndex = headers.findIndex(h =>
      h && h.toString().toLowerCase().trim() === 'month'
    );

    if (assignedToIndex === -1 || monthIndex === -1) return;

    const filtered = itRequestSheet.slice(1).filter(row => {
      const assignedTo = row[assignedToIndex];
      const month = row[monthIndex];

      let employeeMatches = false;
      if (assignedTo) {
        const assignedToClean = assignedTo.toString().trim();
        const employeeClean = employeeName.toString().trim();

        if (assignedToClean === employeeClean) {
          employeeMatches = true;
        }
        else if (employeeClean.includes('<') && employeeClean.includes('>')) {
          const employeeNamePart = employeeClean.split('<')[0].trim();
          if (assignedToClean === employeeNamePart ||
            assignedToClean.includes(employeeNamePart) ||
            employeeNamePart.includes(assignedToClean)) {
            employeeMatches = true;
          }
        }
        else {
          const assignedToParts = assignedToClean.toLowerCase().split(' ');
          const employeeParts = employeeClean.toLowerCase().split(' ');

          for (const assignedPart of assignedToParts) {
            if (assignedPart.length > 2) {
              for (const employeePart of employeeParts) {
                if (employeePart.length > 2 &&
                  (assignedPart.includes(employeePart) || employeePart.includes(assignedPart))) {
                  employeeMatches = true;
                  break;
                }
              }
            }
            if (employeeMatches) break;
          }
        }
      }

      const monthMatches = selectedMonths.length === 0 ||
        selectedMonths.includes("All") ||
        (month && selectedMonths.includes(month.toString().trim()));

      return employeeMatches && monthMatches;
    });

    setModalEmployee(employeeName);
    setEmployeeDetails([headers, ...filtered]);
    setOpenModal(true);
  };

  const handleCloseModal = () => setOpenModal(false);

  const getMonthYear = (date) => {
    if (!date) return '';

    let d;
    if (date instanceof Date) {
      d = date;
    } else if (typeof date === 'string') {
      const parts = date.split('/');
      if (parts.length === 3) {
        d = new Date(parts[2], parts[0] - 1, parts[1], 0, 0, 0, 0);
      }
    }

    if (!d || isNaN(d.getTime())) return '';

    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    return `${months[d.getMonth()]}-${d.getFullYear()}`;
  };

  const countWorkingDays = (startDate, endDate) => {
    if (!startDate || !endDate) return 0;

    const start = normalizeDate(startDate);
    const end = normalizeDate(endDate);

    if (!start || !end) return 0;

    let count = 0;
    const current = new Date(start.getFullYear(), start.getMonth(), start.getDate(), 0, 0, 0, 0);

    while (current <= end) {
      // Count all days including Saturday and Sunday
      count++;
      current.setDate(current.getDate() + 1);
    }

    return count;
  };

  const getMonthEndDate = (date) => {
    if (!date) return null;

    let d = date instanceof Date ? new Date(date) : null;
    if (!d || isNaN(d.getTime())) return null;

    const lastDay = new Date(d.getFullYear(), d.getMonth() + 1, 0, 0, 0, 0, 0);
    return lastDay;
  };

  const normalizeDate = (date) => {
    if (!date) return null;

    let d;
    if (date instanceof Date) {
      d = new Date(date.getFullYear(), date.getMonth(), date.getDate(), 0, 0, 0, 0);
    } else if (typeof date === 'string') {
      const parts = date.split('/');
      if (parts.length === 3) {
        d = new Date(parts[2], parts[0] - 1, parts[1], 0, 0, 0, 0);
      }
    }

    if (!d || isNaN(d.getTime())) return null;
    return d;
  };

  const createMonthlyBreakdown = (sheetsData) => {
    const kycAllReferData = sheetsData['KYC ALL & Refer'];
    if (!kycAllReferData || kycAllReferData.length < 2) return [['No data found']];

    const headers = kycAllReferData[0];

    let plannedStartIndex = headers.findIndex(h => h && h.toString().toLowerCase().trim() === 'development planned start date');
    if (plannedStartIndex === -1) {
      plannedStartIndex = headers.findIndex(h => h && h.toString().toLowerCase().includes('planned start date'));
    }

    let plannedEndIndex = headers.findIndex(h => h && h.toString().toLowerCase().trim() === 'development planned end date');
    if (plannedEndIndex === -1) {
      plannedEndIndex = headers.findIndex(h => h && h.toString().toLowerCase().includes('planned end date'));
    }

    if (plannedStartIndex === -1 || plannedEndIndex === -1) {
      return [['Required columns not found. Looking for "Development Planned Start Date" and "Development Planned End Date"']];
    }

    const newHeaders = [...headers, 'Month', 'actual month HLE delivered'];
    const resultData = [newHeaders];

    for (let i = 1; i < kycAllReferData.length; i++) {
      const row = kycAllReferData[i];
      const startDate = row[plannedStartIndex];
      const endDate = row[plannedEndIndex];

      if (!startDate || !endDate) continue;

      const start = normalizeDate(startDate);
      const end = normalizeDate(endDate);

      if (!start || !end) continue;

      const startMonth = start.getMonth();
      const startYear = start.getFullYear();
      const endMonth = end.getMonth();
      const endYear = end.getFullYear();

      if (startYear === endYear && startMonth === endMonth) {
        const month = getMonthYear(start);
        const workingDays = countWorkingDays(start, end);
        const newRow = [...row, month, workingDays];
        resultData.push(newRow);
      } else {
        let isFirstPeriod = true;
        const current = new Date(start.getFullYear(), start.getMonth(), start.getDate(), 0, 0, 0, 0);

        while (current <= end) {
          const monthEnd = getMonthEndDate(current);

          let periodStart, periodEnd;

          if (isFirstPeriod) {
            periodStart = new Date(start.getFullYear(), start.getMonth(), start.getDate(), 0, 0, 0, 0);
            periodEnd = monthEnd < end ? monthEnd : new Date(end.getFullYear(), end.getMonth(), end.getDate(), 0, 0, 0, 0);
            isFirstPeriod = false;
          } else {
            periodStart = new Date(current.getFullYear(), current.getMonth(), 1, 0, 0, 0, 0);
            periodEnd = monthEnd < end ? monthEnd : new Date(end.getFullYear(), end.getMonth(), end.getDate(), 0, 0, 0, 0);
          }

          const newRow = [...row];
          newRow[plannedStartIndex] = periodStart;
          newRow[plannedEndIndex] = end;

          const month = getMonthYear(periodStart);
          const workingDays = countWorkingDays(periodStart, periodEnd);

          newRow.push(month, workingDays);
          resultData.push(newRow);

          current.setMonth(current.getMonth() + 1);
          current.setDate(1);
        }
      }
    }

    return resultData;
  };

  const extractUniqueMonths = (monthlyData) => {
    if (!monthlyData || monthlyData.length < 2) return [];

    const headers = monthlyData[0];

    const monthIndex = headers.findIndex(h => h && h.toString().toLowerCase().trim() === 'month');


    if (monthIndex === -1) return [];

    const monthsSet = new Set();
    for (let i = 1; i < monthlyData.length; i++) {
      const month = monthlyData[i][monthIndex];
      if (month && month.toString().trim()) {
        monthsSet.add(month.toString().trim());
      }
    }

    const result = Array.from(monthsSet).sort();
    return result;
  };

  const extractUniqueSystems = (monthlyData) => {
    if (!monthlyData || monthlyData.length < 2) return [];

    const headers = monthlyData[0];
    const systemIndex = headers.findIndex(h =>
      h && h.toString().toLowerCase().includes('system impacted')
    );

    if (systemIndex === -1) return [];

    const systemsSet = new Set();
    for (let i = 1; i < monthlyData.length; i++) {
      const system = monthlyData[i][systemIndex];
      if (system && system.toString().trim()) {
        systemsSet.add(system.toString().trim());
      }
    }

    return Array.from(systemsSet).sort();
  };

  const countInMonthlySheet = (monthlyData, employee, filterSystems = [], filterMonths = []) => {
    if (!monthlyData || monthlyData.length < 2) {
      return { count: 0, sumNovHLE: 0 };
    }

    const headers = monthlyData[0];
    const deliverySPOCIndex = headers.findIndex(h =>
      h && h.toString().toLowerCase().includes('delivery spoc')
    );
    const monthIndex = headers.findIndex(h =>
      h && h.toString().toLowerCase().trim() === 'month'
    );
    const hleIndex = headers.findIndex(h =>
      h && h.toString().toLowerCase().includes('actual month hle')
    );
    const systemIndex = headers.findIndex(h =>
      h && h.toString().toLowerCase().includes('system impacted')
    );

    if (deliverySPOCIndex === -1 || monthIndex === -1) {
      return { count: 0, sumNovHLE: 0 };
    }

    let count = 0;
    let sumNovHLE = 0;

    for (let i = 1; i < monthlyData.length; i++) {
      const row = monthlyData[i];
      const spoc = row[deliverySPOCIndex];
      const month = row[monthIndex];
      const system = row[systemIndex];

      const spocMatches = spoc && spoc.toString().trim() === employee;
      const monthMatches = filterMonths.length === 0 ||
        filterMonths.includes("All") ||
        (month && filterMonths.includes(month.toString().trim()));
      const systemMatches = filterSystems.length === 0 ||
        filterSystems.includes("All") ||
        (system && filterSystems.includes(system.toString().trim()));

      if (spocMatches && monthMatches && systemMatches) {
        count++;
        if (hleIndex !== -1 && row[hleIndex]) {
          const hleValue = parseFloat(row[hleIndex]);
          if (!isNaN(hleValue)) {
            sumNovHLE += hleValue;
          }
        }
      }
    }

    return { count, sumNovHLE };
  };

  const getITRequestData = (sheetsToUse, employee, filterMonths = [], returnType = 'count') => {
    const itRequestSheet = sheetsToUse['All IT-Request'] || sheetsToUse['IT-Request'] || sheetsToUse['IT Request'];

    if (!itRequestSheet || itRequestSheet.length < 2) {
      return returnType === 'efforts' ? 0 : 0;
    }

    const headers = itRequestSheet[0];

    const assignedToIndex = headers.findIndex(h =>
      h && (h.toString().toLowerCase().includes('assignedto.username') ||
        h.toString().toLowerCase().includes('assigned to'))
    );

    const monthIndex = headers.findIndex(h =>
      h && h.toString().toLowerCase().trim() === 'month'
    );

    const spentHoursIndex = headers.findIndex(h =>
      h && (h.toString().toLowerCase().includes('spent hours') ||
        h.toString().toLowerCase().includes('hours') ||
        h.toString().toLowerCase().includes('effort'))
    );

    const workItemIdIndex = headers.findIndex(h =>
      h && (h.toString().toLowerCase().includes('workitemid') ||
        h.toString().toLowerCase().includes('work item') ||
        h.toString().toLowerCase().includes('id'))
    );

    if (returnType === 'efforts' && (assignedToIndex === -1 || monthIndex === -1 || spentHoursIndex === -1)) {
      return 0;
    }

    if (returnType === 'count' && (assignedToIndex === -1 || monthIndex === -1)) {
      return 0;
    }

    let employeeNameOnly = employee.toString().trim();
    if (employeeNameOnly.includes('<')) {
      employeeNameOnly = employeeNameOnly.split('<')[0].trim();
    }

    let totalHours = 0;
    let count = 0;

    for (let i = 1; i < itRequestSheet.length; i++) {
      const row = itRequestSheet[i];
      const assignedTo = row[assignedToIndex];
      const month = row[monthIndex];
      const spentHours = returnType === 'efforts' ? row[spentHoursIndex] : null;
      const workItemId = returnType === 'count' && workItemIdIndex !== -1 ? row[workItemIdIndex] : null;

      let employeeMatches = false;
      if (assignedTo) {
        const assignedToClean = assignedTo.toString().trim();

        let assignedToNameOnly = assignedToClean;
        if (assignedToNameOnly.includes('<')) {
          assignedToNameOnly = assignedToNameOnly.split('<')[0].trim();
        }

        if (assignedToNameOnly.toLowerCase() === employeeNameOnly.toLowerCase()) {
          employeeMatches = true;
        }
        else {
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

      const monthMatches = filterMonths.length === 0 ||
        filterMonths.includes("All") ||
        !month ||
        (filterMonths.includes("All") && month) ||
        (month && filterMonths.some(filterMonth => {
          const filterMonthStr = filterMonth.toString().trim();
          const monthStr = month.toString().trim();

          if (filterMonthStr.toLowerCase() === monthStr.toLowerCase()) return true;

          if (filterMonthStr.includes('-') && monthStr.includes('-')) {
            return filterMonthStr.toLowerCase() === monthStr.toLowerCase();
          }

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

      if (employeeMatches && monthMatches) {
        if (returnType === 'efforts' && spentHours) {
          const hours = parseFloat(spentHours);
          if (!isNaN(hours)) {
            totalHours += hours;
          }
        } else if (returnType === 'count') {
          const hasWorkItemId = workItemId && workItemId.toString().trim() !== '';
          if (hasWorkItemId) {
            count++;
          }
        }
      }
    }

    return returnType === 'efforts' ? totalHours : count;
  };


  const fetchAttendanceSummary = async (employees, months, years, yearMonthPairs) => {
    try {
      let employeeIds = [];

      const allEmployees = await fetchEmployeeMasterData();

      if (allEmployees.length > 0) {
        employeeIds = employees.map(employeeName => {
          const employee = allEmployees.find(emp =>
            emp.EmpName === employeeName ||
            (emp.EmpName && emp.EmpName.toString().trim() === employeeName.toString().trim())
          );
          return employee ? employee.EmpID : null;
        }).filter(id => id !== null);
      } else if (attendanceMetaRows && attendanceMetaRows.length > 0) {
        const employeeRecords = attendanceMetaRows.map(row => ({
          id: row.employeeId,
          name: row.employeeName
        }));

        employeeIds = employees.map(employeeName => {
          const record = employeeRecords.find(r =>
            r.name === employeeName ||
            (r.name && r.name.toString().trim() === employeeName.toString().trim())
          );
          return record ? record.id : null;
        }).filter(id => id !== null);
      } else {
        console.warn("No employee data available for ID mapping");
        return [];
      }

      const response = await fetch(`${API_BASE_URL}/attendance/summary`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          employeeIds: employeeIds,
          months: months,
          years: years,
          yearMonthPairs: yearMonthPairs
        })
      });

      const data = await response.json();

      if (!response.ok || !data.success) {
        throw new Error(data.error || 'Failed to fetch attendance summary');
      }
      return data.results;
    } catch (error) {
      console.error("Error fetching attendance summary:", error);
      return [];
    }
  };

  const calculateData = async (monthlyData, filterSystems = [], filterMonths = [], filterEmployee = 'All', uniqueMonthlyMonths, sheetsDataOverride = null) => {
    const calculatedData = [['Employee', 'Working Days', 'Leaves', 'Expected Working Days', 'Dev HLE delivered', 'Extra Efforts(Days)', 'Dev Extra Efforts(%)', 'Count of ID', 'Count OF IT request', 'Actual IT request Efforts', 'Support HLE deliverd','Total efforts delivered','Combine Extra Efforts(%)']];

    let employeesToUse = employees;
    if (employees.length === 0 && monthlyData && monthlyData.length > 1) {
      employeesToUse = [...new Set(monthlyData.slice(1).map(row => row[0]).filter(emp => emp && emp.trim()))];
    }

    const employeesToProcess = filterEmployee === 'All'
      ? employeesToUse
      : employeesToUse.filter(emp => emp === filterEmployee);

    let selectedMonths1 = [];
    let yearsToProcess = [];
    let yearMonthPairs = [];

    if (filterMonths.includes("All") || filterMonths.length === 0) {
      selectedMonths1 = monthOptions.map(m => m.MonthID);
      yearsToProcess = attendanceFilters.year ? [attendanceFilters.year] : [];
    } else {
      const monthMap = {
        'Jan': 1, 'Feb': 2, 'Mar': 3, 'Apr': 4, 'May': 5, 'Jun': 6,
        'Jul': 7, 'Aug': 8, 'Sep': 9, 'Oct': 10, 'Nov': 11, 'Dec': 12
      };

      filterMonths.forEach(monthYear => {
        if (monthYear.includes('-')) {
          const [monthName, year] = monthYear.split('-');
          const monthNumber = monthMap[monthName];

          if (monthNumber) {
            selectedMonths1.push(monthNumber);
            yearsToProcess.push(year);
            yearMonthPairs.push({ year, month: monthNumber });
          }
        } else {
          const monthNumber = parseInt(monthYear);
          selectedMonths1.push(monthNumber);
          const year = attendanceFilters.year || new Date().getFullYear().toString();
          yearsToProcess.push(year);
          yearMonthPairs.push({ year, month: monthNumber });
        }
      });

      yearsToProcess = [...new Set(yearsToProcess)];
      selectedMonths1 = [...new Set(selectedMonths)];
    }


    const monthsToSend = selectedMonths[0].includes("All")
      ? uniqueMonthlyMonths
      : filterMonths;
    const attendanceSummary = await fetchAttendanceSummary(employeesToProcess, monthsToSend, yearsToProcess, yearMonthPairs);
    const allEmployeesData = await fetchEmployeeMasterData();

    const sheetsToUse = sheetsDataOverride || sheets;

    employeesToProcess.forEach(employee => {
      const result = countInMonthlySheet(monthlyData, employee, filterSystems, filterMonths);

      let workingDays = 0;
      let leaves = 0;
      let actualWorkingDays = 0;

      let employeeId = null;

      if (attendanceMetaRows && attendanceMetaRows.length > 0) {
        const employeeRecord = attendanceMetaRows.find(row =>
          row.employeeName === employee ||
          (row.employeeName && row.employeeName.toString().trim() === employee.toString().trim())
        );
        employeeId = employeeRecord?.employeeId;
      }

      if (!employeeId && allEmployeesData.length > 0) {
        const masterRecord = allEmployeesData.find(emp =>
          emp.EmpName === employee ||
          (emp.EmpName && emp.EmpName.toString().trim() === employee.toString().trim())
        );
        employeeId = masterRecord?.EmpID;
      }

      if (employeeId) {
        const employeeSummary = attendanceSummary.find(summary => {
          const summaryEmpId = summary.employee_id || summary.employeeId;
          return summaryEmpId === employeeId;
        });

        if (employeeSummary) {
          workingDays = employeeSummary.working_days || 0;
          leaves = employeeSummary.leaves || 0;
          actualWorkingDays = employeeSummary.actual_working_days || 0;
        } else {
          console.log(`No attendance summary found for employee: ${employee} (ID: ${employeeId})`);
        }
      } else {
        console.log(`Could not find employee ID for: ${employee}`);
      }


      const itRequestCount = getITRequestData(sheetsToUse, employee, monthsToSend, 'count');

      const itRequestEfforts = getITRequestData(sheetsToUse, employee, monthsToSend, 'efforts');

      calculatedData.push([
        employee,
        workingDays,
        leaves,
        actualWorkingDays, //Expected Working Days
        result.sumNovHLE.toFixed(2), //Dev HLE delivered
        Math.round(result.sumNovHLE - actualWorkingDays),  //Extra Efforts(Days)
        actualWorkingDays > 0 ? ((result.sumNovHLE - actualWorkingDays) / result.sumNovHLE * 100).toFixed(2) : '0.00', //Dev Extra Efforts(%)
        result.count, //Count of ID
        itRequestCount, //Count OF IT request
        Math.ceil(itRequestEfforts), //Actual IT request Efforts
        (result.sumNovHLE + itRequestEfforts).toFixed(2), //Support HLE deliverd
        (result.sumNovHLE + (result.sumNovHLE + itRequestEfforts)).toFixed(2), //Total efforts delivered
       (((( result.sumNovHLE + (result.sumNovHLE + itRequestEfforts))-actualWorkingDays )/actualWorkingDays)*100 ).toFixed(2)//Combine Extra Efforts(%)
      ]);
    });

    return calculatedData;
  };

  const formatCellValue = (cell) => {
    if (cell === null || cell === undefined || cell === '') {
      return '';
    }

    if (cell instanceof Date) {
      const month = String(cell.getMonth() + 1).padStart(2, '0');
      const day = String(cell.getDate()).padStart(2, '0');
      const year = cell.getFullYear();

      const hasTime = cell.getHours() !== 0 || cell.getMinutes() !== 0 || cell.getSeconds() !== 0;

      if (hasTime) {
        const hours = String(cell.getHours()).padStart(2, '0');
        const minutes = String(cell.getMinutes()).padStart(2, '0');
        return `${month}/${day}/${year} ${hours}:${minutes}`;
      } else {
        return `${month}/${day}/${year}`;
      }
    }

    return String(cell);
  };

  const handleFile = async (uploadedFile) => {
    if (!uploadedFile) return;

    setMonthlyBreakdownMonths([]);

    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, {
          type: 'array',
          cellDates: false,
          cellNF: false,
          cellText: false
        });

        const sheetsData = {};
        workbook.SheetNames.forEach((sheetName) => {
          const worksheet = workbook.Sheets[sheetName];
          const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1');

          const headers = [];
          for (let C = range.s.c; C <= range.e.c; C++) {
            const cellAddress = XLSX.utils.encode_cell({ r: range.s.r, c: C });
            const cell = worksheet[cellAddress];
            headers.push(cell && cell.v !== undefined ? String(cell.v) : '');
          }

          const rows = [];
          for (let R = range.s.r; R <= range.e.r; R++) {
            const row = [];
            for (let C = range.s.c; C <= range.e.c; C++) {
              const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
              const cell = worksheet[cellAddress];

              if (!cell) {
                row.push('');
              } else if (cell.t === 'd') {
                row.push(cell.v);
              } else if (cell.t === 'n') {
                let isDateFormat = false;

                if (cell.w && (cell.w.includes('/') || cell.w.includes('-') || cell.w.includes(':'))) {
                  isDateFormat = true;
                }

                if (cell.z) {
                  const formatCode = cell.z.toLowerCase();
                  if (formatCode.includes('m') || formatCode.includes('d') || formatCode.includes('y') ||
                    formatCode.includes('h') || formatCode.includes('s')) {
                    isDateFormat = true;
                  }
                }

                const colHeader = headers[C] ? headers[C].toLowerCase() : '';
                if (colHeader.includes('date') || colHeader.includes('created') ||
                  colHeader.includes('delivery') || colHeader.includes('start') ||
                  colHeader.includes('end') || colHeader.includes('planned') ||
                  colHeader.includes('reported') || colHeader.includes('resolution') ||
                  colHeader.includes('request')) {
                  if (cell.v >= 1 && cell.v <= 73050) {
                    isDateFormat = true;
                  }
                }

                if (isDateFormat) {
                  try {
                    const dateInfo = XLSX.SSF.parse_date_code(cell.v);
                    if (dateInfo) {
                      row.push(new Date(
                        dateInfo.y,
                        dateInfo.m - 1,
                        dateInfo.d,
                        dateInfo.H || 0,
                        dateInfo.M || 0,
                        dateInfo.S || 0,
                        0
                      ));
                    } else {
                      row.push(cell.v);
                    }
                  } catch (err) {
                    row.push(cell.v);
                  }
                } else {
                  row.push(cell.v);
                }
              } else if (cell.t === 'b') {
                row.push(cell.v ? '☑' : '☐');
              } else {
                row.push(cell.v !== undefined ? cell.v : '');
              }
            }
            rows.push(row);
          }

          sheetsData[sheetName] = rows;
        });

        const monthlyData = createMonthlyBreakdown(sheetsData);
        sheetsData['Monthly Breakdown'] = monthlyData;

        const uniqueMonthlyMonths = extractUniqueMonths(monthlyData);
        setMonthlyBreakdownMonths(uniqueMonthlyMonths);

        const months = extractUniqueMonths(monthlyData);
        setAvailableMonths(months);

        const systems = extractUniqueSystems(monthlyData);
        setAvailableSystems(systems);


        const calculatedData = await calculateData(monthlyData, [], [], 'All', uniqueMonthlyMonths, sheetsData);
        sheetsData['Calculated Sheet'] = calculatedData;

        setAttendanceFilters(prev => ({
          ...prev,
          employees: ['All'],
          months: uniqueMonthlyMonths.length > 0 ? uniqueMonthlyMonths : ['All'],
          year: prev.year || new Date().getFullYear().toString()
        }));

        const withAttendance = {
          ...sheetsData,
          [ATTENDANCE_SHEET_NAME]: attendanceSheetData
        };

        setSheets(withAttendance);

        setAttendanceMetaVersion(prev => prev + 1);
        const allSheetNames = ensureAttendanceFirst([
          ...workbook.SheetNames,
          'Monthly Breakdown',
          'Calculated Sheet'
        ]);
        setSheetNames(allSheetNames);
        setActiveSheet(ATTENDANCE_SHEET_NAME);
        setFile(uploadedFile);
        setSelectedMonths(['All']);
        setSelectedSystems(['All']);
        setSelectedEmployee('All');
        setAttendanceFilters(prev => ({
          ...prev,
          employees: ['All'],
          months: ['All'],
          year: prev.year || (yearOptions[0] ? String(yearOptions[0].YearId) : '')
        }));

        setTimeout(async () => {
          try {
            await fetchAttendanceData();
          } catch (error) {
            console.error('Error auto-fetching attendance:', error);
          }
        }, 50);
      } catch (error) {
        console.error('Error reading Excel file:', error);
      }
    };

    reader.readAsArrayBuffer(uploadedFile);
  };

  const handleDragOver = (e) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = (e) => {
    e.preventDefault();
    setIsDragging(false);
  };

  const handleDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);

    const droppedFile = e.dataTransfer.files[0];
    if (droppedFile && (droppedFile.name.endsWith('.xlsx') || droppedFile.name.endsWith('.xls'))) {
      handleFile(droppedFile);
    } else {
      alert('Please upload a valid Excel file (.xlsx or .xls)');
    }
  };

  const handleFileInput = (e) => {
    const selectedFile = e.target.files[0];
    if (selectedFile) {
      handleFile(selectedFile);
    }
  };

  const clearFile = () => {
    setFile(null);
    const placeholder = createAttendancePlaceholder();
    setSheets({ [ATTENDANCE_SHEET_NAME]: placeholder });
    setSheetNames([ATTENDANCE_SHEET_NAME]);
    setActiveSheet(ATTENDANCE_SHEET_NAME);
    setSelectedMonths(["All"]);
    setSelectedSystems(["All"]);
    setSelectedEmployee('All');
    setAvailableMonths([]);
    setAvailableSystems([]);
    setAttendanceSheetData(placeholder);
    setAttendanceMetaVersion(prev => prev + 1);
    setAttendanceFilters({ employees: ['All'], months: ['All'], year: '' });
    setAttendanceError(null);
  };

  return (
    <Box sx={{ minHeight: '100vh', bgcolor: 'grey.50', py: 4 }}>
      <Container maxWidth="xl">
        <Box sx={{ textAlign: 'center', mb: 4 }}>
          <Typography variant="h3" component="h1" fontWeight={700} color="primary" gutterBottom>
            Excel File Reader
          </Typography>
          <Typography variant="body1" color="text.secondary">
            Upload or drag & drop your Excel files to view the contents
          </Typography>
        </Box>
        <FileViewer
          key={`${attendanceMetaVersion}-${file?.name || 'no-file'}`}
          file={file}
          sheets={sheets}
          sheetNames={sheetNames}
          activeSheet={activeSheet}
          setActiveSheet={setActiveSheet}
          isDragging={isDragging}
          selectedMonths={selectedMonths}
          setSelectedMonths={setSelectedMonths}
          selectedSystems={selectedSystems}
          setSelectedSystems={setSelectedSystems}
          selectedEmployee={selectedEmployee}
          setSelectedEmployee={setSelectedEmployee}
          availableMonths={availableMonths}
          availableSystems={availableSystems}
          employees={employees}
          attendanceFilters={attendanceFilters}
          updateAttendanceFilter={updateAttendanceFilter}
          monthOptions={monthOptions}
          yearOptions={yearOptions}
          attendanceLoading={attendanceLoading}
          attendanceError={attendanceError}
          fetchAttendanceData={fetchAttendanceData}
          attendanceSheetName={ATTENDANCE_SHEET_NAME}
          handleDragOver={handleDragOver}
          handleDragLeave={handleDragLeave}
          handleDrop={handleDrop}
          handleFileInput={handleFileInput}
          clearFile={clearFile}
          formatCellValue={formatCellValue}
          handleOpenModal={handleOpenModal}
          setSheets={setSheets}
          calculateData={calculateData}
          attendanceMetaRows={attendanceMetaRows}
          setAttendanceMetaRows={setAttendanceMetaRows}
          attendanceMetaVersion={attendanceMetaVersion}
          updateAttendanceSheet={updateAttendanceSheet}
          apiBaseUrl={API_BASE_URL}
          extractUniqueMonths={extractUniqueMonths}
        />

        {openModal &&
          <EmployeeDetailsModal
            open={openModal}
            onClose={handleCloseModal}
            employeeName={modalEmployee}
            employeeDetails={employeeDetails}
            formatCellValue={formatCellValue}
          />
        }
      </Container>
    </Box>
  );
}

export default App;