using System;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Configuration;
using System.Collections.Generic;
using System.Data.Common;
using System.Collections.ObjectModel;
using System.Windows.Forms;
using AppCode;

namespace DBClasses
{
    class SqlServerDB
    {
        public bool saved;

        public static SqlConnection connection1;
        public static SqlConnection connection2;
        public static SqlConnection connection3;
        public static SqlConnection connection4;



        public static string connectionString1;
        public static string connectionString2;
        public static string connectionString3;
        public static string connectionString4;


        public SqlDataReader dataReader1;
        public SqlDataReader dataReader2;
        public SqlDataReader dataReader3;
        public SqlDataReader dataReader4;


        public SqlDataAdapter dataAdapter1;
        public SqlDataAdapter dataAdapter2;
        public SqlDataAdapter dataAdapter3;
        public SqlDataAdapter dataAdapter4;


        public string dbName = "";

        public static void setInstance(string dbName)
        {

            
            if (dbName == "PROD")
            {

                //eEngineering
                connectionString1 = Prm_EncryptionDecryption.Prm_Pass.DecryptString(Cart.MySplkey, "JoSEtj2ldU+FMis1B88UYQyxnpBybiB2VZtPCSSkr4kp+PzY6JBXOX989wAq89A7BifnG5akE1UVj4lZ3Wi0tBZCOsc14JSeNGmPTRpITuv3PvjpHL9fNGUu+02/lEd75c9c6XGCI3i3R58470+qVw==");


                //EMPLOYEE DATA [biometric]
                connectionString2 = Prm_EncryptionDecryption.Prm_Pass.DecryptString(Cart.MySplkey, "JoSEtj2ldU+FMis1B88UYQyxnpBybiB2VZtPCSSkr4ls1wYmIlgs2ikt8gfQ8ZNY5iQzymvjQH/h4H7OmqMIbMpFiodXqOtzTWSTENRFtbc34FMKFbCol+n7RL0H3HlDSOZmFo8ykJvsHO1qvkpMcw==");


                //AJM/PIM
                connectionString3 = Prm_EncryptionDecryption.Prm_Pass.DecryptString(Cart.MySplkey, "JoSEtj2ldU+FMis1B88UYQyxnpBybiB2VZtPCSSkr4nbCknmbo6EJfw8fWvEW12nsHA/bz8cVf+x8JRDutBHOwTLyhYpJjcBy9YHFXKE6UC4qudmwZ8018HaTXJP7poX9vBKk6uO9ENe4W2LmcKfVQ==");


                //SHIPPING DATA [ASM_DB]
                connectionString4 = Prm_EncryptionDecryption.Prm_Pass.DecryptString(Cart.MySplkey, "JoSEtj2ldU+FMis1B88UYQyxnpBybiB2VZtPCSSkr4ljcmafHEcvWUiO7Sm75CcvCDEK8XNHt7YdYrzDCUHM4UO25ANrD9uVSc38yZScNDf65jMbJ5q3nrWHyO9ii/yubWmlXBY2c0X1j6QBGtnODA==");


            }
            else if (dbName == "DEV")
            {

                string baseConn = @"Data Source=(localdb)\MSSQLLocalDB;" + @"Integrated Security=True;" +
                @"Encrypt=False;" + @"Persist Security Info=False;" + @"Pooling=False;" + @"MultipleActiveResultSets=False;";


                // eEngineering DEV
                connectionString1 = baseConn + "Initial Catalog=eEngineering;";

                // EMPLOYEE DATA [Biometric_Dev]
                connectionString2 = baseConn + "Initial Catalog=Biometric;";

                // PIM DEV
                connectionString3 = baseConn + "Initial Catalog=PimProd;";

                //eProduction DEV
                connectionString4 = baseConn + "Initial Catalog=eProduction;";

                //eEngineering
                //connectionString1 = @"Data Source=10.20.21.145;Initial Catalog=eEngineering_Dev;Persist Security Info=True;User ID=sa;Password=PrmPrm@9098";
                //connectionString1 = @"Data Source=ABS-PRD-PRAMOD\SQLEXPRESS;Initial Catalog=eEngineering;Persist Security Info=True;User ID=sa;Password=PrmPrm@9098";


                ////EMPLOYEE DATA [biometric] //ABS-RND-PRAMOD\SQLEXPRESS
                ////connectionString2 = @"Data Source=10.20.21.145;Initial Catalog=Biometric_Dev;Persist Security Info=True;User ID=sa;Password=PrmPrm@9098";
                //connectionString2 = @"Data Source=ABS-PRD-PRAMOD\SQLEXPRESS;Initial Catalog=Biometric;Persist Security Info=True;User ID=sa;Password=PrmPrm@9098";


                ////PIM
                ////connectionString3 = @"Data Source=10.20.21.145;Initial Catalog=PimProd_Dev;Persist Security Info=True;User ID=sa;Password=PrmPrm@9098";
                //connectionString3 = @"Data Source=ABS-PRD-PRAMOD\SQLEXPRESS;Initial Catalog=PimProd_Dev;Persist Security Info=True;User ID=sa;Password=PrmPrm@9098";

                ////SHIPPING DATA [SHP_DB]
                ////connectionString4 = @"Data Source=10.20.21.145;Initial Catalog=ASM_DB_Dev;Persist Security Info=True;User ID=sa;Password=PrmPrm@9098";
                //connectionString4 = @"Data Source=ABS-PRD-PRAMOD\SQLEXPRESS;Initial Catalog=ASM_DB_Dev;Persist Security Info=True;User ID=sa;Password=PrmPrm@9098";


            }
            else //TEST 
            {

            }

        }

        public SqlServerDB()
        {

            connection1 = null;
            connection2 = null;

            dataReader1 = null;
            dataReader2 = null;
            saved = false;
        }


        public bool openConnection1()
        {
            connection1 = new SqlConnection(connectionString1);
            try
            {
                connection1.Open();
                return true;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());

                if (connection1.State != ConnectionState.Closed)
                {
                    connection1.Close();
                    connection1.Dispose();
                    connection1 = null;
                }
            }

            return false;
        }
        public bool openConnection2()
        {
            connection2 = new SqlConnection(connectionString2);
            try
            {
                connection2.Open();
                return true;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());

                if (connection2.State != ConnectionState.Closed)
                {
                    connection2.Close();
                    connection2.Dispose();
                    connection2 = null;
                }
            }

            return false;
        }
        public bool openConnection3()
        {
            connection3 = new SqlConnection(connectionString3);
            try
            {
                connection3.Open();
                return true;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());

                if (connection3.State != ConnectionState.Closed)
                {
                    connection3.Close();
                    connection3.Dispose();
                    connection3 = null;
                }
            }

            return false;
        }
        public bool openConnection4()
        {
            connection4 = new SqlConnection(connectionString4);
            try
            {
                connection4.Open();
                return true;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());

                if (connection4.State != ConnectionState.Closed)
                {
                    connection4.Close();
                    connection4.Dispose();
                    connection4 = null;
                }
            }

            return false;
        }


        public void closeConnection1()
        {
            try
            {
                if (connection1.State == ConnectionState.Open)
                {
                    connection1.Close();
                    connection1.Dispose();
                    connection1 = null;
                }
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
            }
        }
        public void closeConnection2()
        {
            try
            {
                if (connection2.State == ConnectionState.Open)
                {
                    connection2.Close();
                    connection2.Dispose();
                    connection2 = null;
                }
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
            }
        }
        public void closeConnection3()
        {
            try
            {
                if (connection3.State == ConnectionState.Open)
                {
                    connection3.Close();
                    connection3.Dispose();
                    connection3 = null;
                }
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
            }
        }
        public void closeConnection4()
        {
            try
            {
                if (connection4.State == ConnectionState.Open)
                {
                    connection4.Close();
                    connection4.Dispose();
                    connection4 = null;
                }
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
            }
        }


        public SqlDataAdapter getAdapter1(string sqlStatement)
        {
            SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection1);
            try
            {
                dataAdapter1 = new SqlDataAdapter(sqlCommand);
                return dataAdapter1;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
                if (connection1.State != ConnectionState.Closed)
                {
                    connection1.Close();
                    connection1.Dispose();
                }
                return null;
            }
        }
        public SqlDataAdapter getAdapter2(string sqlStatement)
        {
            SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection2);
            try
            {
                dataAdapter2 = new SqlDataAdapter(sqlCommand);
                return dataAdapter2;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
                if (connection2.State != ConnectionState.Closed)
                {
                    connection2.Close();
                    connection2.Dispose();
                }
                return null;
            }
        }
        public SqlDataAdapter getAdapter3(string sqlStatement)
        {
            SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection3);
            try
            {
                dataAdapter3 = new SqlDataAdapter(sqlCommand);
                return dataAdapter3;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
                if (connection3.State != ConnectionState.Closed)
                {
                    connection3.Close();
                    connection3.Dispose();
                }
                return null;
            }
        }
        public SqlDataAdapter getAdapter4(string sqlStatement)
        {
            SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection4);
            try
            {
                dataAdapter4 = new SqlDataAdapter(sqlCommand);
                return dataAdapter4;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
                if (connection4.State != ConnectionState.Closed)
                {
                    connection4.Close();
                    connection4.Dispose();
                }
                return null;
            }
        }


        public SqlDataReader getReader1(string sqlStatement)
        {
            SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection1);
            try
            {
                closeReader1();
                dataReader1 = null;
                dataReader1 = sqlCommand.ExecuteReader(CommandBehavior.CloseConnection);
                return dataReader1;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
                if (connection1.State != ConnectionState.Closed)
                {
                    connection1.Close();
                    connection1.Dispose();
                }
                return null;
            }
        }
        public SqlDataReader getReader2(string sqlStatement)
        {
            SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection2);
            try
            {
                closeReader2();
                dataReader2 = null;
                dataReader2 = sqlCommand.ExecuteReader(CommandBehavior.CloseConnection);
                return dataReader2;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
                if (connection2.State != ConnectionState.Closed)
                {
                    connection2.Close();
                    connection2.Dispose();
                }
                return null;
            }
        }
        public SqlDataReader getReader3(string sqlStatement)
        {
            SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection3);
            try
            {
                closeReader3();
                dataReader3 = null;
                dataReader3 = sqlCommand.ExecuteReader(CommandBehavior.CloseConnection);
                return dataReader3;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
                if (connection3.State != ConnectionState.Closed)
                {
                    connection3.Close();
                    connection3.Dispose();
                }
                return null;
            }
        }
        public SqlDataReader getReader4(string sqlStatement)
        {
            SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection4);
            try
            {
                closeReader4();
                dataReader4 = null;
                dataReader4 = sqlCommand.ExecuteReader(CommandBehavior.CloseConnection);
                return dataReader4;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
                if (connection4.State != ConnectionState.Closed)
                {
                    connection4.Close();
                    connection4.Dispose();
                }
                return null;
            }
        }

        public void closeReader1()
        {
            if (dataReader1 != null)
            {
                if (!dataReader1.IsClosed)
                {
                    dataReader1.Close();
                    closeConnection1();
                }
            }
        }
        public void closeReader2()
        {
            if (dataReader2 != null)
            {
                if (!dataReader2.IsClosed)
                {
                    dataReader2.Close();
                    closeConnection2();
                }
            }
        }
        public void closeReader3()
        {
            if (dataReader3 != null)
            {
                if (!dataReader3.IsClosed)
                {
                    dataReader3.Close();
                    closeConnection3();
                }
            }
        }
        public void closeReader4()
        {
            if (dataReader4 != null)
            {
                if (!dataReader4.IsClosed)
                {
                    dataReader4.Close();
                    closeConnection4();
                }
            }
        }


        public static bool ExecuteStoredProcedure4(string storedProcedureName, string phaseId)
        {
            DBClasses.SqlServerDB newSql = new DBClasses.SqlServerDB();
            newSql.openConnection4();
            try
            {
                SqlCommand sqlCommand = new SqlCommand(storedProcedureName, connection4);
                sqlCommand.CommandType = CommandType.StoredProcedure;
                sqlCommand.Parameters.AddWithValue("@PhaseCode", phaseId);

                //newSql.closeReader4();
                //newSql.dataReader4 = null;
                //newSql.dataReader4
                //var test = sqlCommand.ExecuteScalar();

                int RowAffected = sqlCommand.ExecuteNonQuery();
                return true;
            }
            catch (Exception e)
            {
                Console.WriteLine(e.ToString());
                if (connection4.State != ConnectionState.Closed)
                {
                    connection4.Close(); connection4.Dispose();
                }
                return false;
            }
        }

        public static int array_ExecuteSQLNonQuery1(string[] Queries, ref SqlTransaction trans)
        {
            int TotRowAffected = -1;

            try
            {
                trans = connection1.BeginTransaction(IsolationLevel.ReadCommitted);

                foreach (string sqlStatement in Queries)
                {
                    SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection1);
                    sqlCommand.Transaction = trans;
                    int RowAffected = sqlCommand.ExecuteNonQuery();
                    TotRowAffected = TotRowAffected + RowAffected;
                }

                TotRowAffected = TotRowAffected + 1; // -1 value need to cover
            }
            catch (Exception e)
            {
                TotRowAffected = -1;
                Console.WriteLine(e.ToString());
            }

            return TotRowAffected;
        }
        public static int array_ExecuteSQLNonQuery2(string[] Queries, ref SqlTransaction trans)
        {
            int TotRowAffected = -1;

            try
            {
                trans = connection2.BeginTransaction(IsolationLevel.ReadCommitted);

                foreach (string sqlStatement in Queries)
                {
                    SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection2);
                    sqlCommand.Transaction = trans;
                    int RowAffected = sqlCommand.ExecuteNonQuery();
                    TotRowAffected = TotRowAffected + RowAffected;
                }

                TotRowAffected = TotRowAffected + 1; // -1 value need to cover
            }
            catch (Exception e)
            {
                TotRowAffected = -1;
                Console.WriteLine(e.ToString());
            }

            return TotRowAffected;
        }
        public static int array_ExecuteSQLNonQuery4(string[] Queries, ref SqlTransaction trans)
        {
            int TotRowAffected = -1;

            try
            {
                trans = connection4.BeginTransaction(IsolationLevel.ReadCommitted);

                foreach (string sqlStatement in Queries)
                {
                    SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection4);
                    sqlCommand.Transaction = trans;
                    int RowAffected = sqlCommand.ExecuteNonQuery();
                    TotRowAffected = TotRowAffected + RowAffected;
                }

                TotRowAffected = TotRowAffected + 1; // -1 value need to cover
            }
            catch (Exception e)
            {
                TotRowAffected = -1;
                Console.WriteLine(e.ToString());
            }

            return TotRowAffected;
        }

        public static int ExecuteScalarQuery1(string sqlStatement)
        {
            int newNcrNo = 0;

            try
            {
                DBClasses.SqlServerDB newSql = new DBClasses.SqlServerDB();
                newSql.openConnection1();

                SqlCommand sqlCommand = new SqlCommand(sqlStatement, connection1);
                object result = sqlCommand.ExecuteScalar();

                if (result != null && result != DBNull.Value)
                    newNcrNo = Convert.ToInt32(result);

                newSql.closeConnection1();

            }
            catch (Exception ep)
            {
                newNcrNo = 0;
                MessageBox.Show(ep.Message);
            }

            return newNcrNo;
        }


        public static bool ExecuteTheQuery1(string[] sqlQueries)
        {
            bool isSuccess = false;
            SqlTransaction sqlTrans = null;

            try
            {
                DBClasses.SqlServerDB newSql = new DBClasses.SqlServerDB();
                newSql.openConnection1();

                int msSqlResult = array_ExecuteSQLNonQuery1(sqlQueries, ref sqlTrans);

                if (msSqlResult != -1)
                {
                    sqlTrans.Commit();
                    isSuccess = true;
                }
                else
                {
                    isSuccess = false;
                    sqlTrans.Rollback();
                }

                newSql.closeConnection1();

            }
            catch (Exception ep)
            {
                sqlTrans.Rollback();
                isSuccess = false;
                MessageBox.Show(ep.Message);
            }

            return isSuccess;
        }
        public static bool ExecuteTheQuery2(string[] sqlQueries)
        {
            bool isSuccess = false;
            SqlTransaction sqlTrans = null;

            try
            {
                DBClasses.SqlServerDB newSql = new DBClasses.SqlServerDB();
                newSql.openConnection2();

                int msSqlResult = array_ExecuteSQLNonQuery2(sqlQueries, ref sqlTrans);

                if (msSqlResult != -1)
                {
                    sqlTrans.Commit();
                    isSuccess = true;
                }
                else
                {
                    isSuccess = false;
                    sqlTrans.Commit();
                }
                newSql.closeConnection2();
            }
            catch (Exception ep)
            {
                sqlTrans.Rollback();
                isSuccess = false;
                MessageBox.Show(ep.Message);
            }

            return isSuccess;
        }
        public static bool ExecuteTheQuery4(string[] sqlQueries)
        {
            bool isSuccess = false;
            SqlTransaction sqlTrans = null;

            try
            {
                DBClasses.SqlServerDB newSql = new DBClasses.SqlServerDB();
                newSql.openConnection4();

                int msSqlResult = array_ExecuteSQLNonQuery4(sqlQueries, ref sqlTrans);

                if (msSqlResult != -1)
                {
                    sqlTrans.Commit();
                    isSuccess = true;
                }
                else
                {
                    isSuccess = false;
                    sqlTrans.Commit();
                }
                newSql.closeConnection4();

            }
            catch (Exception ep)
            {
                sqlTrans.Rollback();
                isSuccess = false;
                MessageBox.Show(ep.Message);
            }

            return isSuccess;
        }

    }
}
