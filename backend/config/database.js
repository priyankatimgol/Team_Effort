const { Sequelize } = require('sequelize');
require('dotenv').config();

const DB_NAME = process.env.DB_DATABASE || 'Team_Efforts';
const DB_USER = process.env.DB_USER || 'root';
const DB_PASSWORD = process.env.DB_PASSWORD || 'root';
const DB_HOST = process.env.DB_HOST || process.env.DB_SERVER || 'localhost';
const DB_PORT = process.env.DB_PORT ? Number(process.env.DB_PORT) : 3306;
const DB_LOGGING = process.env.DB_LOGGING === 'true';

const sequelize = new Sequelize(DB_NAME, DB_USER, DB_PASSWORD, {
  host: DB_HOST,
  port: DB_PORT,
  dialect: 'mysql',
  logging: DB_LOGGING ? (msg => msg) : false,
  define: {
    freezeTableName: true,
  },
  dialectOptions: {
    multipleStatements: true,
  },
});

const connectToDatabase = async () => {
  try {
    await sequelize.authenticate();

    if (process.env.DB_SYNC === 'true') {
      await sequelize.sync({ alter: true });
    }

    return true;
  } catch (error) {
    return false;
  }
};

module.exports = {
  sequelize,
  connectToDatabase,
};
