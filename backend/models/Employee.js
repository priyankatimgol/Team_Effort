const { DataTypes } = require('sequelize');
const { sequelize } = require('../config/database');

const Employee = sequelize.define('Employee', {
  EmpID: {
    type: DataTypes.INTEGER,
    primaryKey: true,
    autoIncrement: true,
    field: 'EmpID',
  },
  EmpName: {
    type: DataTypes.STRING,
    allowNull: false,
    field: 'EmpName',
  },
  EmpEmail: {
    type: DataTypes.STRING,
    allowNull: true,
    field: 'EmpEmail',
  },
}, {
  tableName: 'employeemaster',
  timestamps: false,
});

module.exports = Employee;
