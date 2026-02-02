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

  origin: process.env.CORS_ORIGIN || 'http://localhost:5173',

  credentials: true

}));

app.use(express.json({ limit: '2mb' }));



// Cache for static data

let employeeCache = null;

let monthCache = null;

let yearCache = null;

let cacheTimestamp = 0;

const CACHE_TTL = 5 * 60 * 1000; // 5 minutes



const init = async () => {

  try {

    await connectToDatabase();

    console.log('Database connected successfully');

  } catch (error) {

    console.error('Database connection failed:', error);

  }

};



init();



// Helper function to check cache validity

const isCacheValid = () => Date.now() - cacheTimestamp < CACHE_TTL;



// Helper function to invalidate cache

const invalidateCache = () => {

  employeeCache = null;

  monthCache = null;

  yearCache = null;

  cacheTimestamp = 0;

};



// Optimized year lookup

const fetchYearRecord = async (yearParam) => {

  if (!yearParam) return null;

  

  const yearId = Number(yearParam);

  if (isNaN(yearId)) return null;



  try {

    const [record] = await sequelize.query(

      'SELECT year_number AS YearId, year_number AS YearName FROM calendar_date WHERE year_number = :yearId LIMIT 1',

      {

        replacements: { yearId },

        type: QueryTypes.SELECT

      }

    );

    return record || null;

  } catch (error) {

    console.error('Error fetching year record:', error);

    return null;

  }

};



// Optimized cached endpoints

app.get('/api/employees', async (req, res) => {

  try {

    if (!isCacheValid() || !employeeCache) {

      const employees = await Employee.findAll({

        attributes: ['EmpID', 'EmpName'],

        order: [['EmpName', 'ASC']],

      });

      employeeCache = employees;

      cacheTimestamp = Date.now();

    }



    res.json({ success: true, employees: employeeCache });

  } catch (err) {

    res.status(500).json({

      success: false,

      error: err.message,

      hint: 'Make sure EmployeeMaster table exists and is populated'

    });

  }

});



app.get('/api/months', async (_req, res) => {

  try {

    if (!isCacheValid() || !monthCache) {

      const months = await sequelize.query(

        'SELECT DISTINCT month_number AS MonthID, month_name AS MonthName FROM calendar_date ORDER BY month_number',

        { type: QueryTypes.SELECT }

      );

      monthCache = months;

      cacheTimestamp = Date.now();

    }



    res.json({ success: true, months: monthCache });

  } catch (err) {

    res.status(500).json({ success: false, error: err.message });

  }

});



app.get('/api/years', async (_req, res) => {

  try {

    if (!isCacheValid() || !yearCache) {

      const years = await sequelize.query(

        'SELECT DISTINCT year_number AS YearId, year_number AS YearName FROM calendar_date ORDER BY year_number',

        { type: QueryTypes.SELECT }

      );

      yearCache = years;

      cacheTimestamp = Date.now();

    }



    res.json({ success: true, years: yearCache });

  } catch (err) {

    res.status(500).json({ success: false, error: err.message });

  }

});



// Optimized attendance endpoint

app.post('/api/attendance/bulk', async (req, res) => {

  try {

    const { employeeNames, monthIds, year } = req.body || {};



    // Input validation

    if (!Array.isArray(employeeNames) || !employeeNames.length ||

        !Array.isArray(monthIds) || !monthIds.length || !year) {

      return res.status(400).json({

        success: false,

        error: 'employeeNames[], monthIds[], and year are required'

      });

    }



    const yearRecord = await fetchYearRecord(year);

    if (!yearRecord) {

      return res.status(404).json({

        success: false,

        error: `Year "${year}" not found in calendar_date`

      });

    }



    // Get employee IDs from names

    const employeeRecords = await Employee.findAll({

      where: { EmpName: employeeNames },

      attributes: ['EmpID', 'EmpName']

    });



    const employeeMap = new Map(

      employeeRecords.map(record => [record.EmpName, record.EmpID])

    );



    const missingEmployees = employeeNames.filter(name => !employeeMap.has(name));

    if (missingEmployees.length > 0) {

      return res.status(404).json({

        success: false,

        error: `Employees not found: ${missingEmployees.join(', ')}`

      });

    }



    const employeeIds = employeeRecords.map(emp => emp.EmpID);

    const employeeIdsParam = employeeIds.join(',');

    const monthIdsParam = monthIds.join(',');



    const warnings = [];



    // Get attendance data

    let attendanceResults = [];

    try {

      console.log('calling sp_pivot_attendance', {

        year: yearRecord.YearId,

        monthIds: monthIdsParam,

        employeeIds: employeeIdsParam

      });



      const spResults = await sequelize.query('CALL sp_pivot_attendance(:year, :monthIds, :employeeIds)', {

        replacements: {

          year: yearRecord.YearId,

          monthIds: monthIdsParam,

          employeeIds: employeeIdsParam

        },

        type: QueryTypes.SELECT

      });



      console.log('Raw SP Results:', JSON.stringify(spResults, null, 2));



      // Handle the stored procedure response format

      if (Array.isArray(spResults) && spResults.length > 0) {

        // The first element contains the actual data rows

        const dataRows = spResults[0];

        console.log('Data rows type:', typeof dataRows);

        console.log('Data rows keys:', Object.keys(dataRows));

        

        // Convert indexed objects to array format and restructure for frontend

        const rawData = Object.values(dataRows).filter(row => 

          row && typeof row === 'object' && row.empid

        );

        

        attendanceResults = rawData.map(row => {

          // Extract employee info - we need to get employee name from EmpID

          const empId = row.empid;

          const monthId = row.month_number;

          

          // Separate attendance data from metadata

          const attendance = {};

          const metadata = {};

          

          Object.keys(row).forEach(key => {

            if (key.startsWith('Day') || key.toLowerCase().startsWith('day')) {

              attendance[key] = row[key];

            } else if (key === 'working_days' || key === 'actual_working_days' || key === 'leaves') {

              attendance[key] = row[key];

            } else if (key === 'empid') {

              metadata.employeeId = row[key];

            } else if (key === 'month_number') {

              metadata.monthId = row[key];

            } else if (key === 'year_number') {

              // Skip - will be handled separately

            } else {

              metadata[key] = row[key];

            }

          });

          

          return {

            employeeId: empId,

            employeeName: `Employee ${empId}`, // Temporary - will be updated

            monthId: monthId,

            monthName: `Month ${monthId}`, // Temporary - will be updated

            attendance: attendance,

            hasData: true,

            ...metadata

          };

        });

        

        // Update employee names and month names using the original employee records and month data

        attendanceResults.forEach(result => {

          const empRecord = employeeRecords.find(emp => emp.EmpID === result.employeeId);

          if (empRecord) {

            result.employeeName = empRecord.EmpName;

          }

          

          const monthRecord = monthCache?.find(m => m.MonthID === result.monthId);

          if (monthRecord) {

            result.monthName = monthRecord.MonthName;

          }

        });

        

        console.log('Processed attendance results count:', attendanceResults.length);

        console.log('Sample result:', attendanceResults[0]);

      } else {

        console.log('SP Results is empty or not an array');

      }

    } catch (procedureError) {

      console.error('SP Procedure Error:', procedureError);

      warnings.push(`sp_pivot_attendance failed: ${procedureError.message}`);

    }



    res.json({

      success: true,

      year: yearRecord,

      results: attendanceResults,

      warnings

    });

  } catch (err) {

    console.error('Attendance bulk endpoint error:', err);

    res.status(500).json({

      success: false,

      error: err.message || 'Failed to fetch attendance data',

      hint: 'Check the request payload and database connection'

    });

  }

});



app.post('/api/attendance/summary', async (req, res) => {

  try {

    const { employeeIds, months, years, yearMonthPairs } = req.body || {};

console.log("months",months)

    // Input validation

    if (!Array.isArray(employeeIds) || !employeeIds.length) {

      return res.status(400).json({

        success: false,

        error: 'employeeIds array is required'

      });

    }



    const warnings = [];



    // Get employee records from IDs

    const employeeRecords = await Employee.findAll({

      where: { EmpID: employeeIds },

      attributes: ['EmpID', 'EmpName']

    });



    const employeeMap = new Map(

      employeeRecords.map(record => [record.EmpID, record.EmpName])

    );



    const missingEmployees = employeeIds.filter(id => !employeeMap.has(id));

    if (missingEmployees.length > 0) {

      return res.status(404).json({

        success: false,

        error: `Employee IDs not found: ${missingEmployees.join(', ')}`,

      });

    }



    console.log('Using employee IDs directly:', employeeIds);

    console.log('Backend received:', { employeeIds, months, years, yearMonthPairs });



    // Build WHERE clause using DATE_FORMAT with month-year strings

    let whereClause = '';

    let monthsToUse = months;



    // If no months provided, fetch from monthlymonth table

    if (!months || months.length === 0) {

      console.log('No months provided, fetching from monthlymonth table');

      const monthResults = await sequelize.query(`

        SELECT month_name FROM monthlymonth ORDER BY month_name

      `, { type: QueryTypes.SELECT });

      

      monthsToUse = monthResults.map(row => row.month_name);

      console.log('Fetched months from monthlymonth table:', monthsToUse);

    }



    if (monthsToUse && monthsToUse.length > 0) {

      // Escape and quote each month-year string for SQL

      const formattedMonths = monthsToUse.map(month => `'${month}'`).join(',');

      whereClause = `AND DATE_FORMAT(attendance_date, '%b-%Y') IN (${formattedMonths})`;

      console.log('Using DATE_FORMAT condition:', whereClause);

    }



    const query = `

      SELECT 

        empid,

        SUM(COALESCE(working_days,0)) + SUM(COALESCE(leaves,0)) AS working_days,

        (SUM(COALESCE(working_days,0)) + SUM(COALESCE(leaves,0))) - SUM(COALESCE(leaves,0)) AS actual_working_days,

        SUM(COALESCE(leaves,0)) AS leaves

      FROM attendance

      WHERE empid IN (${employeeIds.join(',')})

        ${whereClause}

      GROUP BY empid

    `;



    console.log('Attendance summary query:', query);



    const results = await sequelize.query(query, {

      type: QueryTypes.SELECT

    });





    // Also run the exact query you mentioned works in MySQL

   

    

    



    // Map results back to employee names

    const summaryData = results.map(row => {

      const employeeName = employeeMap.get(row.empid) || `Employee ${row.empid}`;

      

      console.log(`Mapping empid ${row.empid} to employeeName: ${employeeName}`);

      

      return {

        employeeId: row.empid,

        employeeName: employeeName,

        working_days: row.working_days || 0,

        leaves: row.leaves || 0,

        actual_working_days: row.actual_working_days || 0

      };

    });



    console.log('Final summary data:', summaryData);



    res.json({

      success: true,

      results: summaryData,

      warnings

    });

  } catch (err) {

    console.error('Attendance summary endpoint error:', err);

    res.status(500).json({

      success: false,

      error: err.message || 'Failed to fetch attendance summary',

      hint: 'Check the request payload and database connection'

    });

  }

});



// Store monthly months data

app.post('/api/monthly-months', async (req, res) => {

  try {

    const { months } = req.body || {};



    if (!Array.isArray(months) || months.length === 0) {

      return res.status(400).json({

        success: false,

        error: 'months array is required'

      });

    }



    // Create monthlymonth table if it doesn't exist

    await sequelize.query(`

      CREATE TABLE IF NOT EXISTS monthlymonth (

        id INT AUTO_INCREMENT PRIMARY KEY,

        month_name VARCHAR(20) NOT NULL UNIQUE,

        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,

        updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP

      )

    `);



    // Insert months (ignore duplicates)

    const values = months.map(month => `('${month}')`).join(',');

    await sequelize.query(`

      INSERT IGNORE INTO monthlymonth (month_name) VALUES ${values}

    `);



    res.json({

      success: true,

      message: `Successfully stored ${months.length} months`,

      months: months

    });

  } catch (err) {

    console.error('Error storing monthly months:', err);

    res.status(500).json({

      success: false,

      error: err.message || 'Failed to store monthly months'

    });

  }

});



// PUT endpoint to save attendance data and call UpdateLeavesBulk

app.put('/api/attendance/bulk', async (req, res) => {

  try {

    const { updates, year } = req.body || {};



    // Input validation

    if (!Array.isArray(updates) || updates.length === 0) {

      return res.status(400).json({

        success: false,

        error: 'updates array is required'

      });

    }



    const warnings = [];



    try {

      // Get the year from request body or current year

      const selectedYear = year || new Date().getFullYear();



      // Process each update

      for (const update of updates) {

        const { employeeId, monthId, days } = update;

        

        if (!employeeId || !monthId || !days) {

          console.error('Invalid update data:', update);

          continue;

        }



        // Collect all day numbers and values for this employee/month

        const dayNumbers = [];

        const dayValues = [];

        const fullDates = [];

        

        for (const [dayKey, dayValue] of Object.entries(days)) {

          // Extract day number from dayKey (e.g., "Day1" -> 1)

          const dayNumber = parseInt(dayKey.replace(/\D/g, ''), 10);

          

          if (isNaN(dayNumber) || dayNumber < 1 || dayNumber > 31) {

            console.error('Invalid day number:', dayKey);

            continue;

          }



          // Construct full date

          const fullDate = `${selectedYear}-${String(monthId).padStart(2, '0')}-${String(dayNumber).padStart(2, '0')}`;

          

          dayNumbers.push(dayNumber);

          dayValues.push(dayValue);

          fullDates.push(`'${fullDate}'`);

        }



        if (dayNumbers.length === 0) {

          continue;

        }



        // Format parameters for UpdateLeavesBulk

        const daysParam = dayNumbers.join(',');

        const dayValuesParam = dayValues.map(v => v === 1 ? 'true' : 'false').join(',');

        const fullDatesParam = fullDates.join(',');



        // Call UpdateLeavesBulk for each employee individually

        await sequelize.query('CALL UpdateLeavesBulk(:year, :monthId, :employeeId, :days, :dayValues, :fullDates)', {

          replacements: {

            year: selectedYear,

            monthId: monthId,

            employeeId: employeeId,

            days: daysParam,

            dayValues: dayValuesParam,

            fullDates: fullDatesParam

          }

        });

      }



      // Invalidate cache after data update

      invalidateCache();

    } catch (procedureError) {

      console.error('UpdateAttendanceFromPayload Error:', procedureError);

      warnings.push(`UpdateAttendanceFromPayload failed: ${procedureError.message}`);

    }



    res.json({

      success: true,

      message: 'Attendance data saved successfully',

      warnings

    });

  } catch (err) {

    console.error('Attendance save endpoint error:', err);

    res.status(500).json({

      success: false,

      error: err.message || 'Failed to save attendance data'

    });

  }

});



// Graceful shutdown

const gracefulShutdown = async (signal) => {

  console.log(`Received ${signal}, shutting down gracefully...`);

  try {

    await sequelize.close();

    console.log('Database connection closed');

  } catch (error) {

    console.error('Error closing database connection:', error);

  }

  process.exit(0);

};



process.on('SIGINT', () => gracefulShutdown('SIGINT'));

process.on('SIGTERM', () => gracefulShutdown('SIGTERM'));



app.listen(PORT, () => {

  console.log(`Server running on port ${PORT}`);

});