// server.js - Backend API Server
require('dotenv').config();
const express = require('express');
const cors = require('cors');
const { sequelize, connectToDatabase } = require('./config/database');
const Employee = require('./models/Employee');
const { QueryTypes } = require('sequelize');

const app = express();
const PORT = process.env.PORT || 5000;

// Enable CORS for React frontend
app.use(cors({
  origin: process.env.CORS_ORIGIN || 'http://localhost:5173', // Vite default port
  credentials: true
}));
app.use(express.json({ limit: '2mb' }));

let isDbConnected = false;

const init = async () => {
  isDbConnected = await connectToDatabase();
};

init();

const isNumeric = (value = '') => /^\d+$/.test(value.toString().trim());
const DAY_COLUMNS = Array.from({ length: 31 }, (_, index) => `day${index + 1}`);

const fetchMonthRecord = async (monthParam) => {
  if (!monthParam) return null;

  const queryById = `SELECT MonthId AS MonthID, Month_Name AS MonthName FROM monthmaster WHERE MonthId = :monthId LIMIT 1`;
  const queryByName = `SELECT MonthId AS MonthID, Month_Name AS MonthName FROM monthmaster WHERE LOWER(Month_Name) = LOWER(:monthName) LIMIT 1`;


  if (isNumeric(monthParam)) {
    return sequelize.query(queryById, {
      replacements: { monthId: Number(monthParam) },
      type: QueryTypes.SELECT
    }).then(([record]) => record || null);
  }

  return sequelize.query(queryByName, {
    replacements: { monthName: monthParam.trim() },
    type: QueryTypes.SELECT
  }).then(([record]) => record || null);
};

const fetchYearRecord = async (yearParam) => {
  if (!yearParam) return null;

  const queryById = `SELECT YearId, Year_Name AS YearName FROM yearmaster WHERE YearId = :yearId LIMIT 1`;
  const queryByName = `SELECT YearId, Year_Name AS YearName FROM yearmaster WHERE Year_Name = :yearName LIMIT 1`;


  if (isNumeric(yearParam)) {
    return sequelize.query(queryById, {
      replacements: { yearId: Number(yearParam) },
      type: QueryTypes.SELECT
    }).then(([record]) => record || null);
  }

  return sequelize.query(queryByName, {
    replacements: { yearName: yearParam.trim() },
    type: QueryTypes.SELECT
  }).then(([record]) => record || null);
};

// API endpoint to fetch employees
app.get('/api/employees', async (req, res) => {
  try {
    const employees = await Employee.findAll({
      attributes: ['EmpName'],
      order: [['EmpName', 'ASC']],
    });

    res.json({
      success: true,
      employees,
    });
  } catch (err) {
    res.status(500).json({
      success: false,
      error: err.message,
      hint: 'Make sure EmployeeMaster table exists and is populated'
    });
  }
});

// Month options endpoint
app.get('/api/months', async (_req, res) => {
  try {
    const months = await sequelize.query(
      'SELECT MonthId AS MonthID, Month_Name AS MonthName FROM monthmaster ORDER BY MonthId',
      { type: QueryTypes.SELECT }
    );


    res.json({ success: true, months });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Year options endpoint
app.get('/api/years', async (_req, res) => {
  try {
    const years = await sequelize.query(
      'SELECT YearId, Year_Name AS YearName FROM yearmaster ORDER BY Year_Name',
      { type: QueryTypes.SELECT }
    );
    res.json({ success: true, years });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});


app.post('/api/attendance/bulk', async (req, res) => {
  try {
    const { employeeNames, monthIds, year } = req.body || {};

    if (!Array.isArray(employeeNames) || employeeNames.length === 0 ||
        !Array.isArray(monthIds) || monthIds.length === 0 || !year) {
      return res.status(400).json({
        success: false,
        error: 'employeeNames[], monthIds[], and year are required'
      });
    }

    const sanitizedEmployeeNames = [...new Set(
      employeeNames
        .map(name => (typeof name === 'string' ? name.trim() : ''))
        .filter(Boolean)
    )];

    if (sanitizedEmployeeNames.length === 0) {
      return res.status(400).json({
        success: false,
        error: 'Valid employee names are required'
      });
    }

    const parsedMonthIds = [...new Set(
      monthIds
        .map(id => Number(id))
        .filter(value => !Number.isNaN(value))
    )];

    if (parsedMonthIds.length === 0) {
      return res.status(400).json({
        success: false,
        error: 'Valid month IDs are required'
      });
    }

    const employeeRecords = await Employee.findAll({
      where: { EmpName: sanitizedEmployeeNames },
      attributes: ['EmpID', 'EmpName']
    });

    const employeeMap = new Map(
      employeeRecords.map(record => [record.EmpName, record])
    );

    const missingEmployees = sanitizedEmployeeNames.filter(name => !employeeMap.has(name));
    if (missingEmployees.length > 0) {
      return res.status(404).json({
        success: false,
        error: `Employees not found: ${missingEmployees.join(', ')}`
      });
    }

    const monthRecords = await sequelize.query(
      `SELECT MonthId AS monthId, Month_Name AS MonthName FROM monthmaster WHERE MonthId IN (:monthIds)`,
      {
        replacements: { monthIds: parsedMonthIds },
        type: QueryTypes.SELECT
      }
    );

    const monthMap = new Map(
      monthRecords.map(record => [record.monthId, record])
    );

    const missingMonths = parsedMonthIds.filter(id => !monthMap.has(id));
    if (missingMonths.length > 0) {
      return res.status(404).json({
        success: false,
        error: `Months not found: ${missingMonths.join(', ')}`
      });
    }

    const yearRecord = await fetchYearRecord(year);
    if (!yearRecord) {
      return res.status(404).json({
        success: false,
        error: `Year "${year}" not found in yearmaster`
      });
    }

    let attendanceRows = [];
    if (employeeRecords.length > 0 && monthRecords.length > 0) {
      attendanceRows = await sequelize.query(
        `SELECT a.*
         FROM attendancemaster a
         WHERE a.EmpID IN (:empIds)
           AND a.MonthID IN (:monthIds)
           AND a.YearId = :yearId`,
        {
          replacements: {
            empIds: employeeRecords.map(emp => emp.EmpID),
            monthIds: parsedMonthIds,
            yearId: yearRecord.YearId
          },
          type: QueryTypes.SELECT
        }
      );
    }

    const attendanceMap = new Map();
    attendanceRows.forEach(row => {
      attendanceMap.set(`${row.EmpID}-${row.MonthID}`, row);
    });

    const warnings = [];
    const results = [];

    sanitizedEmployeeNames.forEach(name => {
      const employee = employeeMap.get(name);
      if (!employee) return;
      monthRecords.forEach(monthRecord => {
        const key = `${employee.EmpID}-${monthRecord.monthId}`;
        const attendance = attendanceMap.get(key) || null;
        if (!attendance) {
          warnings.push(`No attendance found for ${name} (${monthRecord.MonthName})`);
        }
        results.push({
          employeeId: employee.EmpID,
          employeeName: employee.EmpName,
          monthId: String(monthRecord.monthId),
          monthName: monthRecord.MonthName,
          attendance: attendance || {},
          hasData: Boolean(attendance)
        });
      });
    });

    res.json({
      success: true,
      year: yearRecord,
      results,
      warnings
    });
  } catch (err) {
    res.status(500).json({
      success: false,
      error: err.message || 'Failed to fetch attendance data'
    });
  }
});

app.put('/api/attendance/bulk', async (req, res) => {
  try {
    const { year, updates, suppressWarnings = false } = req.body || {};

    if (!year || !Array.isArray(updates) || updates.length === 0) {
      return res.status(400).json({
        success: false,
        error: 'year and updates[] are required'
      });
    }

    const yearRecord = await fetchYearRecord(year);
    if (!yearRecord) {
      return res.status(404).json({
        success: false,
        error: `Year "${year}" not found in yearmaster`
      });
    }

    const warnings = [];
    let updatedCount = 0;

    for (const update of updates) {
      const { employeeId, monthId, days } = update || {};

      if (!employeeId || !monthId || typeof days !== 'object' || days === null) {
        warnings.push('Skipping update due to missing employeeId, monthId, or days payload');
        continue;
      }

      const parsedMonthId = Number(monthId);
      if (Number.isNaN(parsedMonthId)) {
        warnings.push(`Invalid monthId provided for employee ${employeeId}`);
        continue;
      }

      const dayKeys = Object.keys(days).filter((key) => DAY_COLUMNS.includes(key));
      if (dayKeys.length === 0) {
        warnings.push(`No valid day columns provided for employee ${employeeId}, month ${parsedMonthId}`);
        continue;
      }

      const setClauses = [];
      const replacements = {
        empId: employeeId,
        monthId: parsedMonthId,
        yearId: yearRecord.YearId
      };

      dayKeys.forEach((key, idx) => {
        const replacementKey = `${key}_${idx}`;
        const rawValue = days[key];
        replacements[replacementKey] = rawValue === 1 || rawValue === '1' || rawValue === true ? 1 : 0;
        setClauses.push(`${key} = :${replacementKey}`);
      });

      if (setClauses.length === 0) {
        warnings.push(`No valid values to update for employee ${employeeId}, month ${parsedMonthId}`);
        continue;
      }

      const [result] = await sequelize.query(
        `UPDATE attendancemaster
         SET ${setClauses.join(', ')}
         WHERE EmpID = :empId AND MonthID = :monthId AND YearId = :yearId`,
        {
          replacements,
          type: QueryTypes.UPDATE
        }
      );

      const rowsAffected = Array.isArray(result) ? result[1] : result;
      if (!rowsAffected) {
        warnings.push(`No attendance row found for employee ${employeeId}, month ${parsedMonthId}`);
      } else {
        updatedCount += rowsAffected;
      }
    }

    res.json({
      success: true,
      updated: updatedCount,
      warnings: suppressWarnings ? undefined : warnings
    });
  } catch (err) {
    res.status(500).json({
      success: false,
      error: err.message || 'Failed to save attendance data'
    });
  }
});

// Graceful shutdown
process.on('SIGINT', async () => {
  try {
    await sequelize.close();
  } catch (_error) {
    // Suppress logging per optimization request
  }
  process.exit(0);
});

process.on('SIGTERM', async () => {
  try {
    await sequelize.close();
  } catch (_error) {
    // Suppress logging per optimization request
  }
  process.exit(0);
});

app.listen(PORT);