import mysql from "mysql2/promise";

// create a pool connection (better than single connection)
const pool = mysql.createPool({
  host: "localhost", // your MySQL host
  user: "root", // your MySQL username
  password: "DPsep@2020",
  database: "test_db", // your DB name
  waitForConnections: true,
  connectionLimit: 10, // max concurrent connections
  queueLimit: 0,
});

export default pool;
