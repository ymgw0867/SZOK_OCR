using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Office.CustomXsn;
using DocumentFormat.OpenXml.Office.Word;
using DocumentFormat.OpenXml.Office2010.Excel;
using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using SZOK_OCR.DATA;
using static ClosedXML.Excel.XLPredefinedFormat;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Button;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Rebar;

namespace SZOK_OCR.Common
{
    public class ClsMaster : ClsSqlServerConnect, IMaster
    {
        public ClsMaster(string server, string login, string pw, string database) : base(server, login, pw, database)
        {
        }

        /// <summary>
        /// SQL接続を開く
        /// </summary>
        /// <returns>SqlConnectionオブジェクト</returns>
        public SqlConnection OpenConnection()
        {
            SqlConnection conn = new SqlConnection(sqlBuilder.ConnectionString);

            try
            {
                if (conn.State == System.Data.ConnectionState.Closed)
                {
                    conn.Open();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            return conn;
        }

        /// <summary>
        /// SQL接続を閉じる
        /// </summary>
        /// <param name="conn">SqlConnectionオブジェクト</param>
        public void CloseConnection(SqlConnection conn)
        {
            try
            {
                if (conn.State == System.Data.ConnectionState.Open)
                {
                    conn.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        /// <summary>
        /// 指定されたコードに基づいてデータを取得する
        /// </summary>
        /// <typeparam name="T">データの型</typeparam>
        /// <param name="sCode">コード</param>
        /// <param name="conn">SQL接続オブジェクト</param>
        /// <returns>指定された型のデータ</returns>
        public T GetData<T>(string sCode)
        {
            // 環境設定のとき
            if (typeof(T) == typeof(TblConfig))
            {
                return (T)(Object)GetClsConfigData(Utility.StrtoInt(sCode));
            }

            // SCAN_DATAのとき
            if (typeof(T) == typeof(TblScandata))
            {
                return (T)(Object)GetClsScandata(Utility.StrtoInt(sCode));
            }

            // 防犯カードのとき
            if (typeof(T) == typeof(TblWorkcard))
            {
                return (T)(Object)GetClsWorkcard(Utility.StrtoInt(sCode));
            }

            // 防犯登録データのとき
            if (typeof(T) == typeof(TblRegistrationCard))
            {
                return (T)(Object)GetClsRegistrationCard(Utility.StrtoInt(sCode));
            }

            MessageBox.Show("Invalid Data Class");
            return default(T);
        }


        public T GetData<T>(string sCode, int d)
        {
            // 防犯登録データのとき
            if (d == 0)
            {
                return (T)(Object)GetClsRegistrationCard(Utility.StrtoInt(sCode));
            }

            // 10年超防犯登録データのとき
            if (d == 1)
            {
                return (T)(Object)GetCls10YearsOver(Utility.StrtoInt(sCode));
            }

            // 抹消データのとき
            if (d == 2)
            {
                return (T)(Object)GetClsErasure(Utility.StrtoInt(sCode));
            }

            MessageBox.Show("Invalid Data Class");
            return default(T);
        }



        public T GetData<T>(int id)
        {
            // 出庫データのとき
            if (typeof(T) == typeof(TblShippingout))
            {
                return (T)(Object)GetShippingout(id);
            }

            MessageBox.Show("Invalid Data Class");
            return default(T);
        }

        public void Insert<T>(List<T> cls)
        {
            // SCANDATAのとき
            if (typeof(T) == typeof(TblScandata))
            {
                Insert((List<TblScandata>)(object)(cls));
            }

            MessageBox.Show("Invalid Data Class");
        }

        public void Insert<T>(T cls)
        {
            // 出庫データのとき
            if (typeof(T) == typeof(TblShippingout))
            {
                Insert((TblShippingout)(object)(cls));
            }

            // 回収データのとき
            if (typeof(T) == typeof(TblCollectionData))
            {
                Insert((TblCollectionData)(object)(cls));
            }

            MessageBox.Show("Invalid Data Class");
        }

        /// <summary>
        /// 指定されたデータを更新する
        /// </summary>
        /// <typeparam name="T">データの型</typeparam>
        /// <param name="cls">更新するデータ</param>
        public void UpDate<T>(T cls)
        {
            // 環境設定のとき
            if (typeof(T) == typeof(TblConfig))
            {
                UpDate((TblConfig)(object)(cls));
            }

            // 防犯カードのとき
            if (typeof(T) == typeof(TblWorkcard))
            {
                UpDate((TblWorkcard)(object)(cls));
            }

            // 防犯登録データのとき
            if (typeof(T) == typeof(TblRegistrationCard))
            {
                UpDate((TblRegistrationCard)(object)(cls));
            }
        }

        /// <summary>
        /// 指定された型のデータ件数を取得する
        /// </summary>
        /// <typeparam name="T">データの型</typeparam>
        /// <returns>データ件数</returns>
        public int Count<T>()
        {
            // SCAN_DATAのとき
            if (typeof(T) == typeof(TblScandata))
            {
                string sql = "SELECT COUNT(*) FROM SCAN_DATA";
                return GetCount(sql);
            }

            MessageBox.Show("Invalid Data Class");
            return 0;
        }

        public int Count<T>(string id)
        {
            // 防犯カードのとき
            if (typeof(T) == typeof(TblWorkcard))
            {
                string sql = "SELECT COUNT(*) FROM 防犯カード WHERE PC名 = @val";
                return GetCount(sql, id);
            }

            MessageBox.Show("Invalid Data Class");
            return 0;
        }

        /// <summary>
        /// 指定された登録番号が過去の防犯登録データ、10年超の防犯登録データ、または抹消データに存在するかを確認する
        /// </summary>
        /// <param name="number">登録番号</param>
        /// <returns>過去データの種類</returns>
        public string CountPastNumber(string number)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    // 防犯登録データ
                    var sql = "SELECT COUNT(*) FROM 防犯登録データ WHERE 登録番号 = @val";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@val", number);
                        var rtn = cmd.ExecuteScalar();
                        if (Convert.ToInt32(rtn) > 0)
                        {
                            return "過去の防犯登録データ";
                        }
                    }

                    // 防犯登録10年超
                    sql = "SELECT COUNT(*) FROM 防犯登録10年超 WHERE 登録番号 = @val";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@val", number);
                        var rtn = cmd.ExecuteScalar();
                        if (Convert.ToInt32(rtn) > 0)
                        {
                            return "10年超の防犯登録データ";
                        }
                    }

                    // 抹消データ
                    sql = "SELECT COUNT(*) FROM 抹消 WHERE 登録番号 = @val";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@val", number);
                        var rtn = cmd.ExecuteScalar();
                        if (Convert.ToInt32(rtn) > 0)
                        {
                            return "抹消データ";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return "";
            }

            return "";
        }

        public int CountNumber<T>(string number, string pcName)
        {
            // 防犯カードのとき
            if (typeof(T) == typeof(TblWorkcard))
            {
                string sql = "SELECT COUNT(*) FROM 防犯カード WHERE 登録番号 = @Number and PC名 = @val";
                return GetCount(sql, number, pcName);
            }

            MessageBox.Show("Invalid Data Class");
            return 0;
        }

        public int CountCollectionNumber<T>(int id, System.DateTime date)
        {
            // 回収データのとき
            if (typeof(T) == typeof(TblCollectionData))
            {
                string sql = "select count(*) from (select DISTINCT 登録番号 from 回収データ where 出庫ID = @id and 更新年月日 <= @date) as d";
                return GetCount(sql, id, date);
            }

            MessageBox.Show("Invalid Data Class");
            return 0;
        }

        /// <summary>
        /// 環境設定テーブルのデータを取得する：2026/08/18
        /// </summary>
        /// <param name="id">ID</param>
        /// <param name="conn">SQL接続オブジェクト</param>
        /// <returns>TblConfigクラス</returns>
        private TblConfig GetClsConfigData(int id)
        {
            TblConfig configData = null;

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT * FROM 環境設定 WHERE ID = @ID";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@ID", id);

                        using (var dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                configData = new TblConfig
                                {
                                    ID = id,
                                    Year = 0,
                                    Month = 0,
                                    DataSaveMonth = Utility.StrtoInt(Utility.NulltoStr(dr["データ保存月数"])),
                                    ZipCodePath = Utility.NulltoStr(dr["郵便番号データパス"])
                                };
                            }
                        }
                    }
                }

                return configData;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return configData;
            }
        }

        public TblShippingout GetMaxShippngout()
        {
            TblShippingout shipp = null;

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID, 出庫日, 店番, 店名, 部数, 開始登録番号, 終了登録番号, 売上金額 FROM 出庫データ " +
                        "where 出庫データ.id = " +
                        "(select max(出庫データ.id) as id from 出庫データ) ";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        using (var dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                shipp = new TblShippingout
                                {
                                    ID = Utility.StrtoInt(Utility.NulltoStr(dr["ID"])),
                                    ShippingDate = System.DateTime.Parse(Utility.NulltoStr(dr["出庫日"])),
                                    ShopNumber = Utility.StrtoInt(Utility.NulltoStr(dr["店番"])),
                                    ShopName = Utility.NulltoStr(dr["店名"]),
                                    Copies = Utility.StrtoInt(Utility.NulltoStr(dr["部数"])),
                                    StartNumber = Utility.StrtoInt(Utility.NulltoStr(dr["開始登録番号"])),
                                    FinishNumber = Utility.StrtoInt(Utility.NulltoStr(dr["終了登録番号"])),
                                    Sales = Utility.StrtoInt(Utility.NulltoStr(dr["売上金額"]))
                                };
                                break; // Assuming ID is unique, we can break after the first match
                            }
                        }
                    }
                }

                return shipp;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return shipp;
            }
        }

        /// <summary>
        /// SCAN_DATAテーブルのデータを取得する：2026/08/18
        /// </summary>
        /// <param name="id">ID</param>
        /// <returns>TblScandataクラス</returns>
        private TblScandata GetClsScandata(int id)
        {
            TblScandata scandata = null;

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT * FROM SCAN_DATA WHERE ID = @ID";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@ID", id);

                        using (var dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                scandata = new TblScandata
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = string.Empty,
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Label = Utility.NulltoStr(dr["ラベル"]),
                                    Person = Utility.NulltoStr(dr["処理担当者"])
                                };
                            }
                        }
                    }
                }

                return scandata;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return scandata;
            }
        }

        /// <summary>
        /// 防犯カードテーブルのデータを取得する：2026/08/26
        /// </summary>
        /// <param name="id">防犯カードのID</param>
        /// <returns>TblWorkcardオブジェクト</returns>
        private TblWorkcard GetClsWorkcard(int id)
        {
            TblWorkcard workcard = null;

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT * FROM 防犯カード WHERE ID = @ID";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@ID", id);

                        using (var dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                workcard = new TblWorkcard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = string.Empty,
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Label = Utility.NulltoStr(dr["ラベル"]),
                                    Person = Utility.NulltoStr(dr["処理担当者"]),
                                    Confirmation = Utility.StrtoInt(Utility.NulltoStr(dr["確認"]))
                                };
                            }
                        }
                    }
                }

                return workcard;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return workcard;
            }
        }

        /// <summary>
        /// 防犯登録データテーブルのデータを取得する：2026/08/31
        /// </summary>
        /// <param name="id">防犯登録データのID</param>
        /// <returns>TblRegistrationCardオブジェクト</returns>
        private TblRegistrationCard GetClsRegistrationCard(int id)
        {
            TblRegistrationCard registrationCard = null;

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT * FROM 防犯登録データ WHERE ID = @ID";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@ID", id);

                        using (var dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                registrationCard = new TblRegistrationCard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Exception = Utility.StrtoInt(Utility.NulltoStr(dr["除外"]))
                                };
                            }
                        }
                    }
                }

                return registrationCard;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return registrationCard;
            }
        }

        /// <summary>
        /// 防犯登録データテーブルのデータを取得する：2026/10/21
        /// </summary>
        /// <param name="num">防犯登録データの登録番号</param>
        /// <returns>TblRegistrationCardオブジェクト</returns>
        public TblRegistrationCard GetClsRegistrationCardFromNumber(string num)
        {
            TblRegistrationCard registrationCard = null;

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT * FROM 防犯登録データ WHERE 登録番号 = @Number";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@Number", num);

                        using (var dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                registrationCard = new TblRegistrationCard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Exception = Utility.StrtoInt(Utility.NulltoStr(dr["除外"]))
                                };
                            }
                        }
                    }
                }

                return registrationCard;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return registrationCard;
            }
        }

        /// <summary>
        /// 防犯登録10年超テーブルのデータを取得する：2026/09/16
        /// </summary>
        /// <param name="id">防犯登録10年超データのID</param>
        /// <returns>TblRegistrationCardオブジェクト</returns>
        private TblRegistrationCard GetCls10YearsOver(int id)
        {
            TblRegistrationCard registrationCard = null;

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT * FROM 防犯登録10年超 WHERE ID = @ID";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@ID", id);

                        using (var dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                registrationCard = new TblRegistrationCard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Exception = Utility.StrtoInt(Utility.NulltoStr(dr["除外"]))
                                };
                            }
                        }
                    }
                }

                return registrationCard;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return registrationCard;
            }
        }

        /// <summary>
        /// 抹消テーブルのデータを取得する：2026/09/16
        /// </summary>
        /// <param name="id">抹消テーブルのID</param>
        /// <returns>TblRegistrationCardオブジェクト</returns>
        private TblRegistrationCard GetClsErasure(int id)
        {
            TblRegistrationCard registrationCard = null;

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT * FROM 抹消 WHERE ID = @ID";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@ID", id);

                        using (var dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                registrationCard = new TblRegistrationCard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Exception = Utility.StrtoInt(Utility.NulltoStr(dr["除外"]))
                                };
                            }
                        }
                    }
                }

                return registrationCard;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return registrationCard;
            }
        }


        /// <summary>
        /// 環境設定テーブルのデータを更新する：2026/08/18
        /// </summary>
        /// <param name="configData">TblConfigクラス</param>
        private void UpDate(TblConfig configData)
        {
            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "UPDATE 環境設定 SET " +
                             "年 = @year, 月 = @month, データ保存月数 = @dataSave, 郵便番号データパス = @zipPath, " +
                             "更新年月日 = @upDate " +
                             "WHERE ID = @ID";

                    using (SqlCommand com = new SqlCommand(sql, conn))
                    {
                        com.Parameters.AddWithValue("@year", configData.Year);
                        com.Parameters.AddWithValue("@month", configData.Month);
                        com.Parameters.AddWithValue("@dataSave", configData.DataSaveMonth);
                        com.Parameters.AddWithValue("@zipPath", configData.ZipCodePath);
                        com.Parameters.AddWithValue("@upDate", System.DateTime.Now.ToString());
                        com.Parameters.AddWithValue("@ID", configData.ID);
                        com.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        /// <summary>
        /// 防犯カードテーブルのデータを更新する：2026/08/26
        /// </summary>
        /// <param name="workcardData">TblWorkcardクラス</param>
        private void UpDate(TblWorkcard workcardData)
        {
            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "UPDATE 防犯カード SET " +
                            "データ区分 = @datakbn, 画像名 = @imageName, 登録年 = @Year, 登録月 = @Month, 登録日 = @Day, " +
                            "登録番号 = @number, 車体番号 = @VehicleIdentificationNumber, メーカー = @Maker, 塗色 = @Color, " +
                            "車種 = @CarModel, 郵便番号1 = @ZipCode1, 郵便番号2 = @ZipCode2, 車両番号1 = @VehicleNumber1, " +
                            "車両番号2 = @VehicleNumber2, 車名 = @CarName, 住所漢字 = @AddressKanji," +
                            "住所1 = @Address1, 住所2 = @Address2, 氏名 = @Name, TEL携帯 = @Mobile1, TEL携帯2 = @Mobile2, TEL携帯3 = @Mobile3, " +
                            "PC名 = @PC, CSV作成日 = @CsvCreationDate, 備考 = @Memo, 更新年月日 = @UpDate, ラベル = @Label, " +
                            "処理担当者 = @Person, 確認 = @Confirmation " +
                            "WHERE ID = @ID";

                    using (SqlCommand com = new SqlCommand(sql, conn))
                    {
                        com.Parameters.AddWithValue("@datakbn", workcardData.DataCategory);
                        com.Parameters.AddWithValue("@imageName", workcardData.ImageFileName);
                        com.Parameters.AddWithValue("@year", workcardData.AddYear);
                        com.Parameters.AddWithValue("@month", workcardData.AddMonth);
                        com.Parameters.AddWithValue("@day", workcardData.AddDay);
                        com.Parameters.AddWithValue("@number", workcardData.Number);
                        com.Parameters.AddWithValue("@VehicleIdentificationNumber", workcardData.VehicleIdentificationNumber);
                        com.Parameters.AddWithValue("@Maker", workcardData.Maker);
                        com.Parameters.AddWithValue("@Color", workcardData.Color);
                        com.Parameters.AddWithValue("@CarModel", workcardData.CarModel);
                        com.Parameters.AddWithValue("@ZipCode1", workcardData.ZipCode1);
                        com.Parameters.AddWithValue("@ZipCode2", workcardData.ZipCode2);
                        com.Parameters.AddWithValue("@VehicleNumber1", workcardData.VehicleNumber1);
                        com.Parameters.AddWithValue("@VehicleNumber2", workcardData.VehicleNumber2);
                        com.Parameters.AddWithValue("@CarName", workcardData.CarName);
                        com.Parameters.AddWithValue("@AddressKanji", workcardData.AddressKanji);
                        com.Parameters.AddWithValue("@Address1", workcardData.Address1);
                        com.Parameters.AddWithValue("@Address2", workcardData.Address2);
                        com.Parameters.AddWithValue("@Name", workcardData.Name);
                        com.Parameters.AddWithValue("@Mobile1", workcardData.Mobile1);
                        com.Parameters.AddWithValue("@Mobile2", workcardData.Mobile2);
                        com.Parameters.AddWithValue("@Mobile3", workcardData.Mobile3);
                        com.Parameters.AddWithValue("@PC", workcardData.PC);
                        com.Parameters.AddWithValue("@CsvCreationDate", workcardData.CsvCreationDate);
                        com.Parameters.AddWithValue("@Memo", workcardData.Memo);
                        com.Parameters.AddWithValue("@UpDate", System.DateTime.Now.ToString());
                        com.Parameters.AddWithValue("@Label", workcardData.Label);
                        com.Parameters.AddWithValue("@Person", workcardData.Person);
                        com.Parameters.AddWithValue("@Confirmation", workcardData.Confirmation);
                        com.Parameters.AddWithValue("@ID", workcardData.ID);
                        com.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        /// <summary>
        /// 防犯登録データテーブルを更新する：2026/08/31
        /// </summary>
        /// <param name="registrationCard">更新する防犯登録データ</param>
        private void UpDate(TblRegistrationCard registrationCard)
        {
            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "UPDATE 防犯登録データ SET " +
                            "データ区分 = @datakbn, 画像名 = @imageName, 登録年 = @Year, 登録月 = @Month, 登録日 = @Day, " +
                            "登録番号 = @number, 車体番号 = @VehicleIdentificationNumber, メーカー = @Maker, 塗色 = @Color, " +
                            "車種 = @CarModel, 郵便番号1 = @ZipCode1, 郵便番号2 = @ZipCode2, 車両番号1 = @VehicleNumber1, " +
                            "車両番号2 = @VehicleNumber2, 車名 = @CarName, 住所漢字 = @AddressKanji," +
                            "住所1 = @Address1, 住所2 = @Address2, 氏名 = @Name, TEL携帯 = @Mobile1, TEL携帯2 = @Mobile2, TEL携帯3 = @Mobile3, " +
                            "PC名 = @PC, CSV作成日 = @CsvCreationDate, 備考 = @Memo, 更新年月日 = @UpDate, 除外 = @Exception " +
                            "WHERE ID = @ID";

                    using (SqlCommand com = new SqlCommand(sql, conn))
                    {
                        com.Parameters.AddWithValue("@datakbn", registrationCard.DataCategory);
                        com.Parameters.AddWithValue("@imageName", registrationCard.ImageFileName);
                        com.Parameters.AddWithValue("@year", registrationCard.AddYear);
                        com.Parameters.AddWithValue("@month", registrationCard.AddMonth);
                        com.Parameters.AddWithValue("@day", registrationCard.AddDay);
                        com.Parameters.AddWithValue("@number", registrationCard.Number);
                        com.Parameters.AddWithValue("@VehicleIdentificationNumber", registrationCard.VehicleIdentificationNumber);
                        com.Parameters.AddWithValue("@Maker", registrationCard.Maker);
                        com.Parameters.AddWithValue("@Color", registrationCard.Color);
                        com.Parameters.AddWithValue("@CarModel", registrationCard.CarModel);
                        com.Parameters.AddWithValue("@ZipCode1", registrationCard.ZipCode1);
                        com.Parameters.AddWithValue("@ZipCode2", registrationCard.ZipCode2);
                        com.Parameters.AddWithValue("@VehicleNumber1", registrationCard.VehicleNumber1);
                        com.Parameters.AddWithValue("@VehicleNumber2", registrationCard.VehicleNumber2);
                        com.Parameters.AddWithValue("@CarName", registrationCard.CarName);
                        com.Parameters.AddWithValue("@AddressKanji", registrationCard.AddressKanji);
                        com.Parameters.AddWithValue("@Address1", registrationCard.Address1);
                        com.Parameters.AddWithValue("@Address2", registrationCard.Address2);
                        com.Parameters.AddWithValue("@Name", registrationCard.Name);
                        com.Parameters.AddWithValue("@Mobile1", registrationCard.Mobile1);
                        com.Parameters.AddWithValue("@Mobile2", registrationCard.Mobile2);
                        com.Parameters.AddWithValue("@Mobile3", registrationCard.Mobile3);
                        com.Parameters.AddWithValue("@PC", registrationCard.PC);
                        com.Parameters.AddWithValue("@CsvCreationDate", registrationCard.CsvCreationDate);
                        com.Parameters.AddWithValue("@Memo", registrationCard.Memo);
                        com.Parameters.AddWithValue("@UpDate", System.DateTime.Now.ToString());
                        com.Parameters.AddWithValue("@Exception", registrationCard.Exception);
                        com.Parameters.AddWithValue("@ID", registrationCard.ID);
                        com.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        /// <summary>
        /// 防犯登録データテーブルのCSV作成日を更新する：2026/09/03
        /// </summary>
        /// <param name="Datacategory">データ区分</param>
        /// <param name="csvDate">CSV作成日</param>
        public void UpDateRegisCsvCreation(int Datacategory, string csvDate)
        {
            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "UPDATE 防犯登録データ SET " +
                            "CSV作成日 = @CsvCreationDate, 更新年月日 = @UpDate " +
                            "WHERE データ区分 = @DataCategory AND " +
                            "(CSV作成日 IS NULL OR CSV作成日 = '') AND " +
                            "(除外 IS NULL OR 除外 = @Exception)) ";

                    using (SqlCommand com = new SqlCommand(sql, conn))
                    { 
                        com.Parameters.AddWithValue("@DataCategory", Datacategory);
                        com.Parameters.AddWithValue("@CsvCreationDate", csvDate);
                        com.Parameters.AddWithValue("@UpDate", System.DateTime.Now.ToString());
                        com.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        /// <summary>
        /// 防犯登録データテーブルのCSV作成日を更新する（個別）：2026/09/03
        /// </summary>
        /// <param name="id">防犯登録データのID</param>
        public void UpDateRegisCsvCreation(int id)
        {
            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "UPDATE 防犯登録データ SET " +
                        "CSV作成日 = @CsvCreationDate, 更新年月日 = @UpDate " +
                        "WHERE ID = @ID";

                    using (SqlCommand com = new SqlCommand(sql, conn))
                    {
                        com.Parameters.AddWithValue("@ID", id);
                        com.Parameters.AddWithValue("@CsvCreationDate", System.DateTime.Now.ToString("yyyyMMdd HH:mm:ss"));
                        com.Parameters.AddWithValue("@UpDate", System.DateTime.Now.ToString());
                        com.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        /// <summary>
        /// 抹消データのCSV作成日を更新する（個別）：2026/10/20
        /// </summary>
        /// <param name="id">抹消データのID</param>
        public void UpDateErasureCsvCreation(int id)
        {
            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    // 抹消テーブルのCSV作成日を更新するSQL文（更新年月日は抹消年月日のため、更新年月日は上書きしない：2026/11/12）
                    string sql = "UPDATE 抹消 SET " +
                        "抹消CSV作成日 = @CsvCreationDate " +
                        "WHERE ID = @ID";

                    using (SqlCommand com = new SqlCommand(sql, conn))
                    {
                        com.Parameters.AddWithValue("@ID", id);
                        com.Parameters.AddWithValue("@CsvCreationDate", System.DateTime.Now.ToString("yyyyMMdd HH:mm:ss"));
                        //com.Parameters.AddWithValue("@UpDate", System.DateTime.Now.ToString()); // 更新年月日は抹消年月日のため、上書きしない：2026/11/12
                        com.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        /// <summary>
        /// 変更届データのCSV作成日を更新する（個別）：2026/10/20
        /// </summary>
        /// <param name="CPA">変更届データのCPA登録番号</param>
        public void UpDateChangeCsvCreation(string CPA)
        {
            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "UPDATE 変更届 SET " +
                        "変更届CSV作成日 = @CsvCreationDate, 更新年月日 = @UpDate " +
                        "WHERE 登録番号 = @CPA";

                    using (SqlCommand com = new SqlCommand(sql, conn))
                    {
                        com.Parameters.AddWithValue("@CPA", CPA);
                        com.Parameters.AddWithValue("@CsvCreationDate", System.DateTime.Now.ToString("yyyyMMdd HH:mm:ss"));
                        com.Parameters.AddWithValue("@UpDate", System.DateTime.Now.ToString());
                        com.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        /// <summary>
        /// SCANDATAテーブルにデータを挿入する：2026/08/18
        /// </summary>
        /// <param name="scandataList">挿入するTblScandataのリスト</param>
        public void Insert(List<TblScandata> scandataList)
        {
            using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
            {
                conn.Open();

                string sql = "INSERT INTO SCAN_DATA (データ区分, 画像名, 登録年, 登録月, 登録日, 登録番号," +
                    "車体番号, メーカー, 塗色, 車種, 郵便番号1, 郵便番号2, 車両番号1, 車両番号2, 車名, 住所漢字," +
                    "住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, 更新年月日, ラベル, 処理担当者) " +
                    "values (@datakbn, @imageName, @Year, @Month, @Day, @number, @VehicleIdentificationNumber," +
                    "@Maker, @Color, @CarModel, @ZipCode1, @ZipCode2, @VehicleNumber1, @VehicleNumber2, @CarName, @AddressKanji," +
                    "@Address1, @Address2, @Name, @Mobile1, @Mobile2, @Mobile3, @PC, @CsvCreationDate, @Memo, @UpDate, @Label, @Person)";

                using (SqlCommand com = new SqlCommand(sql, conn))
                {
                    foreach (var scandata in scandataList)
                    {
                        com.Parameters.Clear();
                        com.Parameters.AddWithValue("@datakbn", scandata.DataCategory);
                        com.Parameters.AddWithValue("@imageName", scandata.ImageFileName);
                        com.Parameters.AddWithValue("@Year", scandata.AddYear);
                        com.Parameters.AddWithValue("@Month", scandata.AddMonth);
                        com.Parameters.AddWithValue("@Day", scandata.AddDay);
                        com.Parameters.AddWithValue("@number", scandata.Number);
                        com.Parameters.AddWithValue("@VehicleIdentificationNumber", scandata.VehicleIdentificationNumber);
                        com.Parameters.AddWithValue("@Maker", scandata.Maker);
                        com.Parameters.AddWithValue("@Color", scandata.Color);
                        com.Parameters.AddWithValue("@CarModel", scandata.CarModel);
                        com.Parameters.AddWithValue("@ZipCode1", scandata.ZipCode1);
                        com.Parameters.AddWithValue("@ZipCode2", scandata.ZipCode2);
                        com.Parameters.AddWithValue("@VehicleNumber1", scandata.VehicleNumber1);
                        com.Parameters.AddWithValue("@VehicleNumber2", scandata.VehicleNumber2);
                        com.Parameters.AddWithValue("@CarName", scandata.CarName);
                        com.Parameters.AddWithValue("@AddressKanji", scandata.AddressKanji);
                        com.Parameters.AddWithValue("@Address1", scandata.Address1);
                        com.Parameters.AddWithValue("@Address2", scandata.Address2);
                        com.Parameters.AddWithValue("@Name", scandata.Name);
                        com.Parameters.AddWithValue("@Mobile1", scandata.Mobile1);
                        com.Parameters.AddWithValue("@Mobile2", scandata.Mobile2);
                        com.Parameters.AddWithValue("@Mobile3", scandata.Mobile3);
                        com.Parameters.AddWithValue("@PC", scandata.PC);
                        com.Parameters.AddWithValue("@CsvCreationDate", scandata.CsvCreationDate);
                        com.Parameters.AddWithValue("@Memo", scandata.Memo);
                        com.Parameters.AddWithValue("@UpDate", System.DateTime.Now.ToString());
                        com.Parameters.AddWithValue("@Label", scandata.Label);
                        com.Parameters.AddWithValue("@Person", scandata.Person);
                        com.ExecuteNonQuery();
                    }
                }
            }
        }

        /// <summary>
        /// CSV作成履歴テーブルにデータを挿入する：2026/08/18
        /// </summary>
        /// <param name="tblCSVCreations">挿入するCSV作成履歴データ</param>
        public void Insert(TblCSVCreationHistory tblCSVCreations)
        {
            using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
            {
                conn.Open();

                string sql = "INSERT INTO CSV作成履歴 (作成年月日, 出力件数, PC名, 摘要) " +
                    "values (@CsvCreationDate, @OutputCount, @PCName, @Summary)";

                using (SqlCommand com = new SqlCommand(sql, conn))
                {
                    com.Parameters.Clear();
                    com.Parameters.AddWithValue("@CsvCreationDate", tblCSVCreations.CreationDate);
                    com.Parameters.AddWithValue("@OutputCount",     tblCSVCreations.Outputs);
                    com.Parameters.AddWithValue("@PCName",          tblCSVCreations.PC);
                    com.Parameters.AddWithValue("@Summary",         tblCSVCreations.Memo);
                    com.ExecuteNonQuery();
                }
            }
        }

        /// <summary>
        /// 出庫データテーブルにデータを挿入する：2026/09/07
        /// </summary>
        /// <param name="tblShippingout">挿入する出庫データ</param>
        public void Insert(TblShippingout tblShippingout)
        {
            using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
            {
                conn.Open();

                string sql = "INSERT INTO 出庫データ (ID, 出庫日, 店番, 店名, 部数, 開始登録番号, 終了登録番号, 売上金額) " +
                    "values (@ID, @ShippingDate, @ShopNumber, @ShopName, @Copies, @StartNumber, @FinishNumber, @Sales)";

                using (SqlCommand com = new SqlCommand(sql, conn))
                {
                    com.Parameters.Clear();
                    com.Parameters.AddWithValue("@ID", tblShippingout.ID);
                    com.Parameters.AddWithValue("@ShippingDate", tblShippingout.ShippingDate);
                    com.Parameters.AddWithValue("@ShopNumber", tblShippingout.ShopNumber);
                    com.Parameters.AddWithValue("@ShopName", tblShippingout.ShopName);
                    com.Parameters.AddWithValue("@Copies", tblShippingout.Copies);
                    com.Parameters.AddWithValue("@StartNumber", tblShippingout.StartNumber);
                    com.Parameters.AddWithValue("@FinishNumber", tblShippingout.FinishNumber);
                    com.Parameters.AddWithValue("@Sales", tblShippingout.Sales);
                    com.ExecuteNonQuery();
                }
            }
        }

        /// <summary>
        /// 回収データテーブルにデータを挿入する：2026/09/07
        /// </summary>
        /// <param name="tblCollectionData">挿入する回収データ</param>
        public void Insert(TblCollectionData tblCollectionData)
        {
            using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
            {
                conn.Open();

                string sql = "INSERT INTO 回収データ (出庫ID, 回収年月日, 登録番号, 防犯登録ID, SCANID, 更新年月日) " +
                    "values (@ShippingID, @CollectionDate, @Number, @CardID, @SCANID, @UpdateDate)";

                using (SqlCommand com = new SqlCommand(sql, conn))
                {
                    com.Parameters.Clear();
                    com.Parameters.AddWithValue("@ShippingID", tblCollectionData.ShippingID);
                    com.Parameters.AddWithValue("@CollectionDate", tblCollectionData.CollectionDate);
                    com.Parameters.AddWithValue("@Number", tblCollectionData.Number);
                    com.Parameters.AddWithValue("@CardID", tblCollectionData.CardID);
                    com.Parameters.AddWithValue("@SCANID", tblCollectionData.ScanID);
                    com.Parameters.AddWithValue("@UpdateDate", tblCollectionData.Update);
                    com.ExecuteNonQuery();
                }
            }
        }

        /// <summary>
        /// 防犯カードテーブルにデータを挿入する：2026/08/18
        /// </summary>
        /// <param name="scandataList">挿入するスキャンデータのリスト</param>
        /// <param name="pc">PC名</param>
        public void InsertWorkTbl(List<TblScandata> scandataList, string pc)
        {
            using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
            {
                conn.Open();

                using (var transaction = conn.BeginTransaction())
                {
                    try
                    {
                        // 取得したデータのラベルを取得する
                        string label = scandataList.FirstOrDefault()?.Label;

                        string sql = "INSERT INTO 防犯カード (データ区分, 画像名, 登録年, 登録月, 登録日, 登録番号," +
                            "車体番号, メーカー, 塗色, 車種, 郵便番号1, 郵便番号2, 車両番号1, 車両番号2, 車名, 住所漢字," +
                            "住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, 更新年月日, ラベル, 処理担当者, 確認) " +
                            "values (@datakbn, @imageName, @Year, @Month, @Day, @number, @VehicleIdentificationNumber," +
                            "@Maker, @Color, @CarModel, @ZipCode1, @ZipCode2, @VehicleNumber1, @VehicleNumber2, @CarName, @AddressKanji," +
                            "@Address1, @Address2, @Name, @Mobile1, @Mobile2, @Mobile3, @PC, @CsvCreationDate, @Memo, @UpDate, @Label, @Person, @Confirmation)";

                        using (SqlCommand com = new SqlCommand(sql, conn, transaction))
                        {
                            foreach (var scandata in scandataList)
                            {
                                com.Parameters.Clear();
                                com.Parameters.AddWithValue("@datakbn", scandata.DataCategory);
                                com.Parameters.AddWithValue("@imageName", scandata.ImageFileName);
                                com.Parameters.AddWithValue("@Year", scandata.AddYear);
                                com.Parameters.AddWithValue("@Month", scandata.AddMonth);
                                com.Parameters.AddWithValue("@Day", scandata.AddDay);
                                com.Parameters.AddWithValue("@number", scandata.Number);
                                com.Parameters.AddWithValue("@VehicleIdentificationNumber", scandata.VehicleIdentificationNumber);
                                com.Parameters.AddWithValue("@Maker", scandata.Maker);
                                com.Parameters.AddWithValue("@Color", scandata.Color);
                                com.Parameters.AddWithValue("@CarModel", scandata.CarModel);
                                com.Parameters.AddWithValue("@ZipCode1", scandata.ZipCode1);
                                com.Parameters.AddWithValue("@ZipCode2", scandata.ZipCode2);
                                com.Parameters.AddWithValue("@VehicleNumber1", "");
                                com.Parameters.AddWithValue("@VehicleNumber2", "");
                                com.Parameters.AddWithValue("@CarName", "");
                                com.Parameters.AddWithValue("@AddressKanji", "");
                                com.Parameters.AddWithValue("@Address1", scandata.Address1);
                                com.Parameters.AddWithValue("@Address2", scandata.Address2);
                                com.Parameters.AddWithValue("@Name", scandata.Name);
                                com.Parameters.AddWithValue("@Mobile1", scandata.Mobile1);
                                com.Parameters.AddWithValue("@Mobile2", scandata.Mobile2);
                                com.Parameters.AddWithValue("@Mobile3", scandata.Mobile3);
                                com.Parameters.AddWithValue("@PC", pc);
                                com.Parameters.AddWithValue("@CsvCreationDate", scandata.CsvCreationDate);
                                com.Parameters.AddWithValue("@Memo", scandata.Memo);
                                com.Parameters.AddWithValue("@UpDate", System.DateTime.Now.ToString());
                                com.Parameters.AddWithValue("@Label", scandata.Label);
                                com.Parameters.AddWithValue("@Person", scandata.Person);
                                com.Parameters.AddWithValue("@Confirmation", 0);
                                com.ExecuteNonQuery();
                            }

                            // SCAN_DATAテーブルのデータを削除する
                            string deleteSql = "DELETE FROM SCAN_DATA WHERE ラベル = @Label";
                            using (SqlCommand deleteCom = new SqlCommand(deleteSql, conn, transaction))
                            {
                                deleteCom.Parameters.Add("@Label", SqlDbType.NVarChar).Value = label;
                                deleteCom.ExecuteNonQuery();
                            }
                        }

                        transaction.Commit();
                    }
                    catch
                    {
                        transaction.Rollback();
                        throw;
                    }
                }
            }
        }

        /// <summary>
        /// 防犯登録データテーブルにデータを挿入する：2026/08/28
        /// </summary>
        /// <param name="workcards">挿入する防犯カードデータのリスト</param>
        public void InsertRegistrationCardTbl(List<TblWorkcard> workcards)
        {
            using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
            {
                conn.Open();

                using (var transaction = conn.BeginTransaction())
                {
                    try
                    {
                        string sql = "INSERT INTO 防犯登録データ (データ区分, 画像名, 登録年, 登録月, 登録日, 登録番号," +
                            "車体番号, メーカー, 塗色, 車種, 郵便番号1, 郵便番号2, 車両番号1, 車両番号2, 車名, 住所漢字," +
                            "住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, 更新年月日, 除外) " +
                            "values (@datakbn, @imageName, @Year, @Month, @Day, @number, @VehicleIdentificationNumber," +
                            "@Maker, @Color, @CarModel, @ZipCode1, @ZipCode2, @VehicleNumber1, @VehicleNumber2, @CarName, @AddressKanji," +
                            "@Address1, @Address2, @Name, @Mobile1, @Mobile2, @Mobile3, @PC, @CsvCreationDate, @Memo, @UpDate, @exception)";

                        using (SqlCommand com = new SqlCommand(sql, conn, transaction))
                        {
                            foreach (var workcard in workcards.OrderBy(w => w.ID))
                            {
                                com.Parameters.Clear();
                                com.Parameters.AddWithValue("@datakbn",         workcard.DataCategory);
                                com.Parameters.AddWithValue("@imageName",       workcard.ImageFileName);
                                com.Parameters.AddWithValue("@Year",            workcard.AddYear);
                                com.Parameters.AddWithValue("@Month",           workcard.AddMonth);
                                com.Parameters.AddWithValue("@Day",             workcard.AddDay);
                                com.Parameters.AddWithValue("@number",          workcard.Number);
                                com.Parameters.AddWithValue("@VehicleIdentificationNumber", workcard.VehicleIdentificationNumber);
                                com.Parameters.AddWithValue("@Maker",           workcard.Maker);
                                com.Parameters.AddWithValue("@Color",           workcard.Color);
                                com.Parameters.AddWithValue("@CarModel",        workcard.CarModel);
                                com.Parameters.AddWithValue("@ZipCode1",        workcard.ZipCode1);
                                com.Parameters.AddWithValue("@ZipCode2",        workcard.ZipCode2);
                                com.Parameters.AddWithValue("@VehicleNumber1",  workcard.VehicleNumber1);
                                com.Parameters.AddWithValue("@VehicleNumber2",  workcard.VehicleNumber2);
                                com.Parameters.AddWithValue("@CarName",         workcard.CarName);
                                com.Parameters.AddWithValue("@AddressKanji",    workcard.AddressKanji);
                                com.Parameters.AddWithValue("@Address1",        workcard.Address1);
                                com.Parameters.AddWithValue("@Address2",        workcard.Address2);
                                com.Parameters.AddWithValue("@Name",            workcard.Name);
                                com.Parameters.AddWithValue("@Mobile1",         workcard.Mobile1);
                                com.Parameters.AddWithValue("@Mobile2",         workcard.Mobile2);
                                com.Parameters.AddWithValue("@Mobile3",         workcard.Mobile3);
                                com.Parameters.AddWithValue("@PC",              workcard.PC);
                                com.Parameters.AddWithValue("@CsvCreationDate", workcard.CsvCreationDate);
                                com.Parameters.AddWithValue("@Memo",            workcard.Memo);
                                com.Parameters.AddWithValue("@UpDate",          System.DateTime.Now.ToString());
                                com.Parameters.AddWithValue("@exception",       global.flgOff);
                                com.ExecuteNonQuery();

                                // 防犯カードデータを削除する
                                string deleteSql = "DELETE FROM 防犯カード WHERE ID = @ID";
                                using (SqlCommand deleteCom = new SqlCommand(deleteSql, conn, transaction))
                                {
                                    deleteCom.Parameters.AddWithValue("@ID", workcard.ID);
                                    deleteCom.ExecuteNonQuery();
                                }

                                // 画像ファイルを移動する
                                if (System.IO.File.Exists(Properties.Settings.Default.scanDataPath + workcard.ImageFileName))
                                {
                                    // 既に画像ファイルが存在する場合は削除する
                                    if (System.IO.File.Exists(Properties.Settings.Default.imgPath + workcard.ImageFileName))
                                    {
                                        System.IO.File.Delete(Properties.Settings.Default.imgPath + workcard.ImageFileName);
                                    }

                                    // 画像ファイルを移動する
                                    System.IO.File.Copy(Properties.Settings.Default.scanDataPath + workcard.ImageFileName, Properties.Settings.Default.imgPath + workcard.ImageFileName);
                                    System.IO.File.Delete(Properties.Settings.Default.scanDataPath + workcard.ImageFileName);
                                }
                            }
                        }

                        transaction.Commit();
                    }
                    catch
                    {
                        transaction.Rollback();
                        throw;
                    }
                }
            }
        }




        /// <summary>
        /// SCANDATAテーブルにデータを挿入する：2026/08/18
        /// </summary>
        /// <param name="scandata">SCAN_DATAクラス</param>
        /// <param name="conn">SQL接続オブジェクト</param>
        public void Insert(TblScandata scandata, SqlConnection conn)
        {
            string sql = "INSERT INTO SCAN_DATA (データ区分, 画像名, 登録年, 登録月, 登録日, 登録番号," +
                "車体番号, メーカー, 塗色, 車種, 郵便番号1, 郵便番号2, 車両番号1, 車両番号2, 車名, 住所漢字," +
                "住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, 更新年月日, ラベル, 処理担当者) " +
                "values (@datakbn, @imageName, @Year, @Month, @Day, @number, @VehicleIdentificationNumber," +
                "@Maker, @Color, @CarModel, @ZipCode1, @ZipCode2, @VehicleNumber1, @VehicleNumber2, @CarName, @AddressKanji," +
                "@Address1, @Address2, @Name, @Mobile1, @Mobile2, @Mobile3, @PC, @CsvCreationDate, @Memo, @UpDate, @Label, @Person)";

            using (SqlCommand com = new SqlCommand(sql, conn))
            {
                com.Parameters.AddWithValue("@datakbn", scandata.DataCategory);
                com.Parameters.AddWithValue("@imageName", scandata.ImageFileName);
                com.Parameters.AddWithValue("@Year", scandata.AddYear);
                com.Parameters.AddWithValue("@Month", scandata.AddMonth);
                com.Parameters.AddWithValue("@Day", scandata.AddDay);
                com.Parameters.AddWithValue("@number", scandata.Number);
                com.Parameters.AddWithValue("@VehicleIdentificationNumber", scandata.VehicleIdentificationNumber);
                com.Parameters.AddWithValue("@Maker", scandata.Maker);
                com.Parameters.AddWithValue("@Color", scandata.Color);
                com.Parameters.AddWithValue("@CarModel", scandata.CarModel);
                com.Parameters.AddWithValue("@ZipCode1", scandata.ZipCode1);
                com.Parameters.AddWithValue("@ZipCode2", scandata.ZipCode2);
                com.Parameters.AddWithValue("@VehicleNumber1", scandata.VehicleNumber1);
                com.Parameters.AddWithValue("@VehicleNumber2", scandata.VehicleNumber2);
                com.Parameters.AddWithValue("@CarName", scandata.CarName);
                com.Parameters.AddWithValue("@AddressKanji", scandata.AddressKanji);
                com.Parameters.AddWithValue("@Address1", scandata.Address1);
                com.Parameters.AddWithValue("@Address2", scandata.Address2);
                com.Parameters.AddWithValue("@Name", scandata.Name);
                com.Parameters.AddWithValue("@Mobile1", scandata.Mobile1);
                com.Parameters.AddWithValue("@Mobile2", scandata.Mobile2);
                com.Parameters.AddWithValue("@Mobile3", scandata.Mobile3);
                com.Parameters.AddWithValue("@PC", scandata.PC);
                com.Parameters.AddWithValue("@CsvCreationDate", scandata.CsvCreationDate);
                com.Parameters.AddWithValue("@Memo", scandata.Memo);
                com.Parameters.AddWithValue("@UpDate", System.DateTime.Now.ToString());
                com.Parameters.AddWithValue("@Label", scandata.Label);
                com.Parameters.AddWithValue("@Person", scandata.Person);
                com.ExecuteNonQuery();
            }
        }

        public List<T> Read<T>(DataParameter param)
        {
            // SCANDATAのとき
            if (typeof(T) == typeof(TblScandata))
            {
                return Read(param) as List<T>;
            }

            // 防犯登録データのとき
            if (typeof(T) == typeof(TblRegistrationCard))
            {
                return ReadRegistrationCard(param) as List<T>;
            }

            MessageBox.Show("Invalid Data Class");
            return null;
        }

        public List<T> Read<T>()
        {
            // CSV作成履歴のとき
            if (typeof(T) == typeof(TblCSVCreationHistory))
            {
                return ReadCSVCreationHistory() as List<T>;
            }

            MessageBox.Show("Invalid Data Class");
            return null;
        }

        /// <summary>
        /// 出庫データテーブルのデータを取得する：2026/08/28
        /// </summary>
        /// <param name="id">ID</param>
        /// <returns>出庫データ</returns>
        public TblShippingout GetShippingout(int id)
        {
            try
            {
                TblShippingout shipp = null;

                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID, 出庫日, 店番, 店名, 部数, 開始登録番号, 終了登録番号, 売上金額 FROM 出庫データ WHERE ID = @id";
                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@id", id);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                shipp = new TblShippingout
                                {
                                    ID = Utility.StrtoInt(Utility.NulltoStr(dr["ID"])),
                                    ShippingDate = System.DateTime.Parse(Utility.NulltoStr(dr["出庫日"])),
                                    ShopNumber = Utility.StrtoInt(Utility.NulltoStr(dr["店番"])),
                                    ShopName = Utility.NulltoStr(dr["店名"]),
                                    Copies = Utility.StrtoInt(Utility.NulltoStr(dr["部数"])),
                                    StartNumber = Utility.StrtoInt(Utility.NulltoStr(dr["開始登録番号"])),
                                    FinishNumber = Utility.StrtoInt(Utility.NulltoStr(dr["終了登録番号"])),
                                    Sales = Utility.StrtoInt(Utility.NulltoStr(dr["売上金額"]))
                                };
                                break; // Assuming ID is unique, we can break after the first match
                            }
                        }
                    }
                }
                return shipp;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return null;
            }
        }

        /// <summary>
        /// 開始登録番号と終了登録番号の範囲内の出庫データテーブルのデータを取得する：2026/09/07
        /// </summary>
        /// <param name="number">登録番号</param>
        /// <returns>出庫データ</returns>
        public TblShippingout GetShippingoutNumber(int number)
        {
            try
            {
                TblShippingout shipp = null;

                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID, 出庫日, 店番, 店名, 部数, 開始登録番号, 終了登録番号, 売上金額 FROM 出庫データ " +
                        "WHERE 開始登録番号 <= @number AND 終了登録番号 >= @number";
                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@number", number);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                shipp = new TblShippingout
                                {
                                    ID = Utility.StrtoInt(Utility.NulltoStr(dr["ID"])),
                                    ShippingDate = System.DateTime.Parse(Utility.NulltoStr(dr["出庫日"])),
                                    ShopNumber = Utility.StrtoInt(Utility.NulltoStr(dr["店番"])),
                                    ShopName = Utility.NulltoStr(dr["店名"]),
                                    Copies = Utility.StrtoInt(Utility.NulltoStr(dr["部数"])),
                                    StartNumber = Utility.StrtoInt(Utility.NulltoStr(dr["開始登録番号"])),
                                    FinishNumber = Utility.StrtoInt(Utility.NulltoStr(dr["終了登録番号"])),
                                    Sales = Utility.StrtoInt(Utility.NulltoStr(dr["売上金額"]))
                                };
                                break; // Assuming ID is unique, we can break after the first match
                            }
                        }
                    }
                }
                return shipp;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return null;
            }
        }



        /// <summary>
        /// SCAN_DATAテーブルのラベル毎のリストを取得する：2026/09/03
        /// </summary>
        /// <returns>ラベル件数のリスト</returns>
        public List<ClsLabelCount> LabelCount()
        {
            var LabelCounts = new List<ClsLabelCount>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();
                    string sql = "SELECT ラベル, 処理担当者, COUNT(*) AS 件数 FROM SCAN_DATA GROUP BY ラベル, 処理担当者 ORDER BY ラベル";
                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                ClsLabelCount labelCount = new ClsLabelCount
                                {
                                    Label = Utility.NulltoStr(dr["ラベル"]),
                                    Person = Utility.NulltoStr(dr["処理担当者"]),
                                    Count = Utility.NulltoStr(dr["件数"])
                                };
                                LabelCounts.Add(labelCount);
                            }
                        }
                    }
                }
                return LabelCounts;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return LabelCounts;
            }
        }

        /// <summary>
        /// SCAN_DATAテーブルのデータを取得する：2026/08/28
        /// </summary>
        /// <param name="param">検索パラメータ</param>
        /// <returns>SCAN_DATAのリスト</returns>
        public List<TblScandata> Read(DataParameter param)
        {
            var lines = new List<TblScandata>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID,データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                        "車両番号1,車両番号2,車名,住所1,住所2,氏名,TEL携帯,TEL携帯2,TEL携帯3,ラベル,処理担当者,PC名,CSV作成日,備考,更新年月日 FROM SCAN_DATA " +
                        "WHERE (" +
                        "(@DataCategory IS NULL OR データ区分 = @DataCategory) AND " +
                        "(@AddYear IS NULL OR 登録年 = @AddYear) AND " +
                        "(@AddMonth IS NULL OR 登録月 = @AddMonth OR 登録月 = @AddMonth2) AND " +
                        "(@AddDay IS NULL OR 登録日 = @AddDay OR 登録日 = @AddDay2) AND " +
                        "(@Number IS NULL OR 登録番号 LIKE '%' + @Number + '%') AND " +
                        "(@VehicleIdentificationNumber IS NULL OR 車体番号 LIKE '%' + @VehicleIdentificationNumber + '%') AND " +
                        "(@Maker IS NULL OR メーカー LIKE '%' + @Maker + '%') AND " +
                        "(@Color IS NULL OR 塗色 LIKE '%' + @Color + '%') AND " +
                        "(@CarModel IS NULL OR 車種 = @CarModel) AND " +
                        "(@ZipCode1 IS NULL OR 郵便番号1 LIKE '%' + @ZipCode1 + '%') AND " +
                        "(@ZipCode2 IS NULL OR 郵便番号2 LIKE '%' + @ZipCode2 + '%') AND " +
                        "(@VehicleNumber1 IS NULL OR 車両番号1 + 車両番号2 LIKE '%' + @VehicleNumber1 + '%') AND " +
                        "(@CarName IS NULL OR 車名 LIKE '%' + @CarName + '%') AND " +
                        "(@Address1 IS NULL OR 住所1 LIKE '%' + @Address1 + '%') AND " +
                        "(@Name IS NULL OR 氏名 LIKE '%' + @Name + '%') AND " +
                        "(@Mobile1 IS NULL OR TEL携帯 LIKE '%' + @Mobile1 + '%') AND " +
                        "(@Mobile2 IS NULL OR TEL携帯2 LIKE '%' + @Mobile2 + '%') AND " +
                        "(@Mobile3 IS NULL OR TEL携帯3 LIKE '%' + @Mobile3 + '%') AND " +
                        "(@Label IS NULL OR ラベル LIKE '%' + @Label + '%') AND " +
                        "(@Person IS NULL OR 処理担当者 LIKE '%' + @Person + '%')) " +
                        "ORDER BY 登録番号 OPTION (RECOMPILE)";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る
                        var dataCategoryParameter = cmd.Parameters.Add("@DataCategory", System.Data.SqlDbType.Int);
                        dataCategoryParameter.Value = param.DataCategory.HasValue ? (object)param.DataCategory.Value : DBNull.Value;

                        cmd.Parameters.Add("@AddYear", SqlDbType.NVarChar, 2).Value = ToParam(param.AddYear);

                        cmd.Parameters.Add("@AddMonth", SqlDbType.NVarChar, 2).Value = ToParam(param.AddMonth);
                        if (!string.IsNullOrEmpty(param.AddMonth))
                        {
                            cmd.Parameters.Add("@AddMonth2", SqlDbType.NVarChar, 2).Value = param.AddMonth.PadLeft(2, '0');
                        }
                        else
                        {
                            cmd.Parameters.Add("@AddMonth2", SqlDbType.NVarChar, 2).Value = DBNull.Value;
                        }

                        cmd.Parameters.Add("@AddDay", SqlDbType.NVarChar, 2).Value = ToParam(param.AddDay);
                        if (!string.IsNullOrEmpty(param.AddDay))
                        {
                            cmd.Parameters.Add("@AddDay2", SqlDbType.NVarChar, 2).Value = param.AddDay.PadLeft(2, '0');
                        }
                        else
                        {
                            cmd.Parameters.Add("@AddDay2", SqlDbType.NVarChar, 2).Value = DBNull.Value;
                        }

                        cmd.Parameters.Add("@Number", SqlDbType.NVarChar, 20).Value = ToParam(param.Number);
                        cmd.Parameters.Add("@VehicleIdentificationNumber", SqlDbType.NVarChar, 20).Value = ToParam(param.VehicleIdentificationNumber);
                        cmd.Parameters.Add("@Maker", SqlDbType.NVarChar, 10).Value = ToParam(param.Maker);
                        cmd.Parameters.Add("@Color", SqlDbType.NVarChar, 6).Value = ToParam(param.Color);

                        var CarModelParameter = cmd.Parameters.Add("@CarModel", System.Data.SqlDbType.Int);
                        CarModelParameter.Value = param.CarModel.HasValue ? (object)param.CarModel.Value : DBNull.Value;

                        cmd.Parameters.Add("@ZipCode1", SqlDbType.NVarChar, 3).Value = ToParam(param.ZipCode1);
                        cmd.Parameters.Add("@ZipCode2", SqlDbType.NVarChar, 4).Value = ToParam(param.ZipCode2);
                        cmd.Parameters.Add("@VehicleNumber1", SqlDbType.NVarChar, 7).Value = ToParam(param.VehicleNumber1);
                        cmd.Parameters.Add("@CarName", SqlDbType.NVarChar, 10).Value = ToParam(param.CarName);
                        cmd.Parameters.Add("@Address1", SqlDbType.NVarChar, 40).Value = ToParam(param.Address1);
                        cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 16).Value = ToParam(param.Name);
                        cmd.Parameters.Add("@Mobile1", SqlDbType.NVarChar, 4).Value = ToParam(param.Mobile1);
                        cmd.Parameters.Add("@Mobile2", SqlDbType.NVarChar, 4).Value = ToParam(param.Mobile2);
                        cmd.Parameters.Add("@Mobile3", SqlDbType.NVarChar, 4).Value = ToParam(param.Mobile3);
                        cmd.Parameters.Add("@Label", SqlDbType.NVarChar, 255).Value = ToParam(param.Label);
                        cmd.Parameters.Add("@Person", SqlDbType.NVarChar, 255).Value = ToParam(param.Person);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                TblScandata scandata = new TblScandata
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Label = Utility.NulltoStr(dr["ラベル"]),
                                    Person = Utility.NulltoStr(dr["処理担当者"])
                                };

                                lines.Add(scandata);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }

        /// <summary>
        /// 防犯登録カードテーブルのデータを取得する：2026/08/28
        /// </summary>
        /// <param name="param">検索パラメータ</param>
        /// <param name="str">追加の文字列パラメータ</param>
        /// <returns>防犯登録カードのリスト</returns>
        public List<TblRegistrationCard> ReadRegistrationCard(DataParameter param)
        {
            var lines = new List<TblRegistrationCard>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID,データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                        "車両番号1,車両番号2,車名,住所漢字, 住所1,氏名,TEL携帯,TEL携帯2,TEL携帯3,PC名,CSV作成日,備考,更新年月日,除外";

                    // データテーブルの選択：2026/09/16
                    switch (param.DataTable)
                    {
                        case 0:
                            sql += " FROM 防犯登録データ ";
                            break;

                        case 1:
                            sql += " FROM 防犯登録10年超 ";
                            break;

                        case 2:
                            sql += " FROM 抹消 ";
                            break;

                        default:
                            sql += " FROM 防犯登録データ ";
                            break;
                    }

                    sql += "WHERE (" +
                        "(@DataCategory IS NULL OR データ区分 = @DataCategory) AND " +
                        "(@AddYear IS NULL OR 登録年 = @AddYear OR 登録年 = @AddYear2) AND " +
                        "(@AddMonth IS NULL OR 登録月 = @AddMonth OR 登録月 = @AddMonth2) AND " +
                        "(@AddDay IS NULL OR 登録日 = @AddDay OR 登録日 = @AddDay2) AND " +
                        "(@Number IS NULL OR 登録番号 LIKE '%' + @Number + '%') AND " +
                        "(@VehicleIdentificationNumber IS NULL OR 車体番号 LIKE '%' + @VehicleIdentificationNumber + '%') AND " +
                        "(@Maker IS NULL OR メーカー LIKE '%' + @Maker + '%') AND " +
                        "(@Color IS NULL OR 塗色 LIKE '%' + @Color + '%') AND " +
                        "(@CarModel IS NULL OR 車種 = @CarModel) AND " +
                        "(@ZipCode1 IS NULL OR 郵便番号1 LIKE '%' + @ZipCode1 + '%') AND " +
                        "(@ZipCode2 IS NULL OR 郵便番号2 LIKE '%' + @ZipCode2 + '%') AND " +
                        "(@VehicleNumber1 IS NULL OR (車両番号1 + 車両番号2) LIKE '%' + @VehicleNumber1 + '%') AND " +
                        "(@CarName IS NULL OR 車名 LIKE '%' + @CarName + '%') AND " +
                        "(@Address1 IS NULL OR 住所1 LIKE '%' + @Address1 + '%') AND " +
                        "(@Name IS NULL OR 氏名 LIKE '%' + @Name + '%') AND " +
                        "(@Mobile1 IS NULL OR TEL携帯 LIKE '%' + @Mobile1 + '%') AND " +
                        "(@Mobile2 IS NULL OR TEL携帯2 LIKE '%' + @Mobile2 + '%') AND " +
                        "(@Mobile3 IS NULL OR TEL携帯3 LIKE '%' + @Mobile3 + '%') AND " +
                        "(@Exception IS NULL OR 除外 = @Exception)) AND " +
                        "(@UpdateYear IS NULL OR YEAR(更新年月日) = @UpdateYear) AND " +
                        "(@UpdateMonth IS NULL OR MONTH(更新年月日) = @UpdateMonth) AND " +
                        "(@UpdateDay IS NULL OR DAY(更新年月日) = @UpdateDay) ";

                    // 県警用CSV作成済み条件を追加
                    if (param.CsvCreation != null)
                    {
                        if (param.CsvCreation == 0)
                        {
                            // CSV作成済み
                            if (string.IsNullOrEmpty(param.CsvCreationDate))
                            {
                                // 作成日付指定なし
                                sql += "AND (CSV作成日 IS NOT NULL AND CSV作成日 != '') ";
                            }
                            else
                            {
                                // 作成日付指定
                                sql += "AND (CSV作成日 IS NOT NULL AND CSV作成日 != '' AND CSV作成日 LIKE '%' + @CsvCreationDate + '%') ";
                            }
                        }
                        else if (param.CsvCreation == 1)
                        {
                            // CSV未作成
                            sql += "AND (CSV作成日 IS NULL OR CSV作成日 = '') ";
                        }
                    }

                    sql += "ORDER BY 登録番号 OPTION (RECOMPILE)";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る

                        var dataCategoryParameter = cmd.Parameters.Add("@DataCategory", System.Data.SqlDbType.Int);
                        dataCategoryParameter.Value = param.DataCategory.HasValue ? (object)param.DataCategory.Value : DBNull.Value;

                        // 2026/09/16 防犯登録データ、10年保存データの場合のみ、登録年、月、日を検索条件にする
                        if (param.DataTable < 2)
                        {
                            // 登録年
                            cmd.Parameters.Add("@AddYear", SqlDbType.NVarChar, 2).Value = Utility.StrtoInt(param.AddYear).ToString();
                            if (!string.IsNullOrEmpty(param.AddYear))
                            {
                                cmd.Parameters.Add("@AddYear2", SqlDbType.NVarChar, 2).Value = param.AddYear.PadLeft(2, '0');
                            }
                            else
                            {
                                cmd.Parameters.Add("@AddYear2", SqlDbType.NVarChar, 2).Value = DBNull.Value;
                            }

                            // 登録月
                            cmd.Parameters.Add("@AddMonth", SqlDbType.NVarChar, 2).Value = ToParam(param.AddMonth);
                            if (!string.IsNullOrEmpty(param.AddMonth))
                            {
                                cmd.Parameters.Add("@AddMonth2", SqlDbType.NVarChar, 2).Value = param.AddMonth.PadLeft(2, '0');
                            }
                            else
                            {
                                cmd.Parameters.Add("@AddMonth2", SqlDbType.NVarChar, 2).Value = DBNull.Value;
                            }

                            // 登録日
                            cmd.Parameters.Add("@AddDay", SqlDbType.NVarChar, 2).Value = ToParam(param.AddDay);
                            if (!string.IsNullOrEmpty(param.AddDay))
                            {
                                cmd.Parameters.Add("@AddDay2", SqlDbType.NVarChar, 2).Value = param.AddDay.PadLeft(2, '0');
                            }
                            else
                            {
                                cmd.Parameters.Add("@AddDay2", SqlDbType.NVarChar, 2).Value = DBNull.Value;
                            }
                        }
                        else
                        {
                            // 2026/09/16 抹消データの場合は、登録年、月、日を検索条件にしない
                            cmd.Parameters.Add("@AddYear",   SqlDbType.NVarChar, 2).Value = DBNull.Value;
                            cmd.Parameters.Add("@AddYear2",  SqlDbType.NVarChar, 2).Value = DBNull.Value;
                            cmd.Parameters.Add("@AddMonth",  SqlDbType.NVarChar, 2).Value = DBNull.Value;
                            cmd.Parameters.Add("@AddMonth2", SqlDbType.NVarChar, 2).Value = DBNull.Value;
                            cmd.Parameters.Add("@AddDay",    SqlDbType.NVarChar, 2).Value = DBNull.Value;
                            cmd.Parameters.Add("@AddDay2",   SqlDbType.NVarChar, 2).Value = DBNull.Value;
                        }

                        cmd.Parameters.Add("@Number", SqlDbType.NVarChar, 20).Value = ToParam(param.Number);
                        cmd.Parameters.Add("@VehicleIdentificationNumber", SqlDbType.NVarChar, 20).Value = ToParam(param.VehicleIdentificationNumber);
                        cmd.Parameters.Add("@Maker", SqlDbType.NVarChar, 10).Value = ToParam(param.Maker);
                        cmd.Parameters.Add("@Color", SqlDbType.NVarChar, 6).Value = ToParam(param.Color);

                        var CarModelParameter = cmd.Parameters.Add("@CarModel", System.Data.SqlDbType.Int);
                        CarModelParameter.Value = param.CarModel.HasValue ? (object)param.CarModel.Value : DBNull.Value;

                        cmd.Parameters.Add("@ZipCode1", SqlDbType.NVarChar, 3).Value = ToParam(param.ZipCode1);
                        cmd.Parameters.Add("@ZipCode2", SqlDbType.NVarChar, 4).Value = ToParam(param.ZipCode2);
                        cmd.Parameters.Add("@VehicleNumber1", SqlDbType.NVarChar, 7).Value = ToParam(param.VehicleNumber1);
                        cmd.Parameters.Add("@CarName", SqlDbType.NVarChar, 10).Value = ToParam(param.CarName);
                        cmd.Parameters.Add("@Address1", SqlDbType.NVarChar, 40).Value = ToParam(param.Address1);
                        cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 16).Value = ToParam(param.Name);
                        cmd.Parameters.Add("@Mobile1", SqlDbType.NVarChar, 4).Value = ToParam(param.Mobile1);
                        cmd.Parameters.Add("@Mobile2", SqlDbType.NVarChar, 4).Value = ToParam(param.Mobile2);
                        cmd.Parameters.Add("@Mobile3", SqlDbType.NVarChar, 4).Value = ToParam(param.Mobile3);
                        cmd.Parameters.Add("@CsvCreationDate", SqlDbType.NVarChar, 255).Value = ToParam(param.CsvCreationDate);

                        var ExceptionParameter = cmd.Parameters.Add("@Exception", System.Data.SqlDbType.Int);
                        ExceptionParameter.Value = param.Exception.HasValue ? (object)param.Exception.Value : DBNull.Value;

                        // 2026/09/16 抹消データの場合は、更新年、月、日を検索条件にする
                        // 更新年
                        var updateYearParameter = cmd.Parameters.Add("@UpdateYear", System.Data.SqlDbType.Int);
                        updateYearParameter.Value = param.UpdateYear.HasValue ? (object)param.UpdateYear.Value : DBNull.Value;
                        // 更新月
                        var updateMonthParameter = cmd.Parameters.Add("@UpdateMonth", System.Data.SqlDbType.Int);
                        updateMonthParameter.Value = param.UpdateMonth.HasValue ? (object)param.UpdateMonth.Value : DBNull.Value;
                        // 更新日
                        var updateDayParameter = cmd.Parameters.Add("@UpdateDay", System.Data.SqlDbType.Int);
                        updateDayParameter.Value = param.UpdateDay.HasValue ? (object)param.UpdateDay.Value : DBNull.Value;

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                var registrationCard = new TblRegistrationCard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = string.Empty,
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Exception = Utility.StrtoInt(Utility.NulltoStr(dr["除外"]))
                                };

                                lines.Add(registrationCard);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }

        /// <summary>
        /// 防犯登録データテーブルからCSV作成対象のデータを取得する：2026/09/03
        /// </summary>
        /// <param name="DataCategory">データ区分</param>
        /// <returns>防犯登録データのリスト</returns>
        public List<TblRegistrationCard> ReadCsvCreationData(int DataCategory)
        {
            var lines = new List<TblRegistrationCard>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID,データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                        "車両番号1, 車両番号2, 車名, 住所漢字, 住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, " +
                        "更新年月日, 除外 FROM 防犯登録データ " +
                        "WHERE (" +
                        "データ区分 = @DataCategory AND " +
                        "(CSV作成日 IS NULL OR CSV作成日 = '') AND " +
                        "(除外 IS NULL OR 除外 = @Exception)) " +
                        "ORDER BY 登録番号";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る

                        cmd.Parameters.AddWithValue("@DataCategory", DataCategory);
                        cmd.Parameters.AddWithValue("@Exception", global.flgOff);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                var registrationCard = new TblRegistrationCard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Exception = Utility.StrtoInt(Utility.NulltoStr(dr["除外"]))
                                };

                                lines.Add(registrationCard);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }


        /// <summary>
        /// 変更届テーブルからCSV作成対象のデータを取得する：2026/10/20
        /// </summary>
        /// <param name="DataCategory">データ区分</param>
        /// <returns>変更届データのリスト</returns>
        public List<TblRegistrationCard> ChangeCsvCreationData(int DataCategory)
        {
            var lines = new List<TblRegistrationCard>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    //string sql = "SELECT ID,データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                    //    "車両番号1, 車両番号2, 車名, 住所漢字, 住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, " +
                    //    "更新年月日, 除外, 抹消CSV作成日 FROM 抹消 " +
                    //    "WHERE (" +
                    //    "データ区分 = @DataCategory AND " +
                    //    "(抹消CSV作成日 IS NULL OR 抹消CSV作成日 = '') AND " +
                    //    "(除外 IS NULL OR 除外 = @Exception)) " +
                    //    "ORDER BY 登録番号";

                    string sql = "SELECT a.ID,a.データ区分,a.画像名,a.登録年,a.登録月,a.登録日,a.登録番号,a.車体番号,a.メーカー,a.塗色," +
                        "a.車種,a.郵便番号1,a.郵便番号2,a.車両番号1, a.車両番号2, a.車名, a.住所漢字, a.住所1, a.住所2, a.氏名, a.TEL携帯, " +
                        "a.TEL携帯2, a.TEL携帯3, a.PC名, a.CSV作成日, a.備考, a.更新年月日, 除外 " +
                        "FROM 防犯登録データ AS a INNER JOIN " +
                        "(SELECT distinct(登録番号) as 登録番号 " +
                        "FROM 変更届 " +
                        "WHERE(変更届CSV作成日 IS NULL OR 変更届CSV作成日 = '')) as b " +
                        "ON a.登録番号 = b.登録番号 " +
                        "WHERE(a.データ区分 =  @DataCategory AND " +
                        "(a.除外 IS NULL OR a.除外 = @Exception)) " +
                        "ORDER BY a.登録番号";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る

                        cmd.Parameters.AddWithValue("@DataCategory", DataCategory);
                        cmd.Parameters.AddWithValue("@Exception", global.flgOff);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                var registrationCard = new TblRegistrationCard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Exception = Utility.StrtoInt(Utility.NulltoStr(dr["除外"]))
                                };

                                lines.Add(registrationCard);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }

        /// <summary>
        /// 抹消データテーブルからCSV作成対象のデータを取得する：2026/10/20
        /// </summary>
        /// <param name="DataCategory">データ区分</param>
        /// <returns>抹消データのリスト</returns>
        public List<TblRegistrationCard> ErasureCsvCreationData(int DataCategory)
        {
            var lines = new List<TblRegistrationCard>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID,データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                        "車両番号1, 車両番号2, 車名, 住所漢字, 住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, " +
                        "更新年月日, 除外, 抹消CSV作成日 FROM 抹消 " +
                        "WHERE (" +
                        "データ区分 = @DataCategory AND " +
                        "(抹消CSV作成日 IS NULL OR 抹消CSV作成日 = '') AND " +
                        "(除外 IS NULL OR 除外 = @Exception)) " +
                        "ORDER BY 登録番号";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る

                        cmd.Parameters.AddWithValue("@DataCategory", DataCategory);
                        cmd.Parameters.AddWithValue("@Exception", global.flgOff);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                var registrationCard = new TblRegistrationCard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Exception = Utility.StrtoInt(Utility.NulltoStr(dr["除外"]))
                                };

                                lines.Add(registrationCard);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }

        /// <summary>
        /// 指定年月の変更届データを取得する：2026/09/15
        /// </summary>
        /// <param name="dts">開始日</param>
        /// <param name="dte">終了日</param>
        /// <returns>指定年月の変更届データのリスト</returns>
        public List<TblChangeNotification> ReadUpdateData(System.DateTime dts, System.DateTime dte)
        {
            var lines = new List<TblChangeNotification>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID,変更日, 登録番号, 旧郵便番号1, 旧郵便番号2, 新郵便番号1, 新郵便番号2, " +
                        "旧住所漢字, 旧住所1, 旧住所2, 新住所漢字, 新住所1, 新住所2, 旧氏名, 新氏名, " +
                        "旧TEL携帯, 旧TEL携帯2, 旧TEL携帯3, 新TEL携帯, 新TEL携帯2, 新TEL携帯3, " +
                        "備考, 更新年月日, 変更届CSV作成日 FROM 変更届 " +
                        "WHERE (変更日 >= @StartDate AND 変更日 <= @EndDate) " +
                        "ORDER BY 変更日, 登録番号";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る

                        cmd.Parameters.AddWithValue("@StartDate", dts);
                        cmd.Parameters.AddWithValue("@EndDate",   dte);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                var tblChange = new TblChangeNotification
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    UpdateDay = System.DateTime.Parse(Utility.NulltoStr(dr["変更日"])),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    OldZipCode1 = Utility.NulltoStr(dr["旧郵便番号1"]),
                                    OldZipCode2 = Utility.NulltoStr(dr["旧郵便番号2"]),
                                    NewZipCode1 = Utility.NulltoStr(dr["新郵便番号1"]),
                                    NewZipCode2 = Utility.NulltoStr(dr["新郵便番号2"]),
                                    OldAddressKanji = Utility.NulltoStr(dr["旧住所漢字"]),
                                    OldAddress1 = Utility.NulltoStr(dr["旧住所1"]),
                                    OldAddress2 = Utility.NulltoStr(dr["旧住所2"]),
                                    NewAddressKanji = Utility.NulltoStr(dr["新住所漢字"]),
                                    NewAddress1 = Utility.NulltoStr(dr["新住所1"]),
                                    NewAddress2 = Utility.NulltoStr(dr["新住所2"]),
                                    OldName = Utility.NulltoStr(dr["旧氏名"]),
                                    NewName = Utility.NulltoStr(dr["新氏名"]),
                                    OldMobile1 = Utility.NulltoStr(dr["旧TEL携帯"]),
                                    OldMobile2 = Utility.NulltoStr(dr["旧TEL携帯2"]),
                                    OldMobile3 = Utility.NulltoStr(dr["旧TEL携帯3"]),
                                    NewMobile1 = Utility.NulltoStr(dr["新TEL携帯"]),
                                    NewMobile2 = Utility.NulltoStr(dr["新TEL携帯2"]),
                                    NewMobile3 = Utility.NulltoStr(dr["新TEL携帯3"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    CsvCreationDate2 = Utility.NulltoStr(dr["変更届CSV作成日"])
                                };

                                lines.Add(tblChange);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }

        /// <summary>
        /// 指定年月の抹消データを取得する：2026/09/14
        /// </summary>
        /// <param name="dts">開始日</param>
        /// <param name="dte">終了日</param>
        /// <returns>抹消データのリスト</returns>
        public List<TblRegistrationCard> ReadErasureData(System.DateTime dts, System.DateTime dte)
        {
            var lines = new List<TblRegistrationCard>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID,データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                        "車両番号1, 車両番号2, 車名, 住所漢字, 住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, " +
                        "更新年月日, 除外, 抹消CSV作成日 FROM 抹消 " +
                        "WHERE (更新年月日 >= @StartDate AND 更新年月日 <= @EndDate) " +
                        "ORDER BY 更新年月日, 登録番号";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る

                        cmd.Parameters.AddWithValue("@StartDate", dts);
                        cmd.Parameters.AddWithValue("@EndDate", dte);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                var registrationCard = new TblRegistrationCard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Exception = Utility.StrtoInt(Utility.NulltoStr(dr["除外"])),
                                    CsvCreationDate2 = Utility.NulltoStr(dr["抹消CSV作成日"]),
                                };

                                lines.Add(registrationCard);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }


        /// <summary>
        /// 指定されたラベルに一致するSCAN_DATAテーブルのデータを取得する
        /// </summary>
        /// <param name="label">ラベル</param>
        /// <returns>指定されたラベルに一致するSCAN_DATAテーブルのデータのリスト</returns>
        public List<TblScandata> ReadLabel(string label)
        {
            var lines = new List<TblScandata>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID,データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                        "車両番号1, 車両番号2, 車名,住所1,住所2,氏名,TEL携帯,TEL携帯2,TEL携帯3,ラベル,処理担当者,PC名,CSV作成日,備考,更新年月日 FROM SCAN_DATA " +
                        "WHERE (ラベル = @Label) ";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る                                               
                        cmd.Parameters.Add("@Label", SqlDbType.NVarChar, 255).Value = label;

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                TblScandata scandata = new TblScandata
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Label = Utility.NulltoStr(dr["ラベル"]),
                                    Person = Utility.NulltoStr(dr["処理担当者"])
                                };

                                lines.Add(scandata);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }

        /// <summary>
        /// SCAN_DATAテーブルのデータを取得する（回収データに存在しない登録番号のみ）：2026/09/07
        /// </summary>
        /// <returns>回収データに存在しない登録番号のSCAN_DATAテーブルのデータのリスト</returns>
        public List<TblScandata> ReadScanNonKaishu202007()
        {
            var lines = new List<TblScandata>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT SCAN_DATA.* FROM SCAN_DATA " +
                        "left JOIN 回収データ ON SCAN_DATA.登録番号 = 'CPA' + CAST(回収データ.登録番号 as varchar) " +
                        "where 回収データ.登録番号 is null";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る     

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                TblScandata scandata = new TblScandata
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = Utility.NulltoStr(dr["住所2"]),
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Label = Utility.NulltoStr(dr["ラベル"]),
                                    Person = Utility.NulltoStr(dr["処理担当者"])
                                };

                                lines.Add(scandata);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }

        /// <summary>
        /// 防犯登録データテーブルのデータを取得する（回収データに存在しない登録番号のみ）：2026/09/08
        /// </summary>
        /// <returns>回収データに存在しない登録番号の防犯登録データテーブルのリスト</returns>
        public List<TblRegistrationCard> ReadRegisNonKaishu202007()
        {
            var lines = new List<TblRegistrationCard>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT 防犯登録データ.* FROM 防犯登録データ " +
                        "left JOIN 回収データ ON 防犯登録データ.登録番号 = 'CPA' + CAST(回収データ.登録番号 as varchar) " +
                        "WHERE 回収データ.登録番号 is null ";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                var registrationCard = new TblRegistrationCard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = string.Empty,
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Exception = Utility.StrtoInt(Utility.NulltoStr(dr["除外"]))
                                };

                                lines.Add(registrationCard);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }




        /// <summary>
        /// 指定されたPC名に一致する防犯登録カードテーブルのデータを取得する
        /// </summary>
        /// <param name="pc">PC名</param>
        /// <returns>防犯登録カードテーブルのデータのリスト</returns>
        public List<TblWorkcard> ReadPc(string pc)
        {
            var lines = new List<TblWorkcard>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID,データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                        "車両番号1,車両番号2,車名,住所漢字,住所1,氏名,TEL携帯,TEL携帯2,TEL携帯3,ラベル,処理担当者,PC名,CSV作成日,備考,更新年月日 FROM 防犯カード " +
                        "WHERE (PC名 = @PC) ";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る                                               
                        cmd.Parameters.Add("@PC", SqlDbType.NVarChar, 255).Value = pc;

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                TblWorkcard work = new TblWorkcard
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    DataCategory = Utility.StrtoInt(Utility.NulltoStr(dr["データ区分"])),
                                    ImageFileName = Utility.NulltoStr(dr["画像名"]),
                                    AddYear = Utility.NulltoStr(dr["登録年"]),
                                    AddMonth = Utility.NulltoStr(dr["登録月"]),
                                    AddDay = Utility.NulltoStr(dr["登録日"]),
                                    Number = Utility.NulltoStr(dr["登録番号"]),
                                    VehicleIdentificationNumber = Utility.NulltoStr(dr["車体番号"]),
                                    Maker = Utility.NulltoStr(dr["メーカー"]),
                                    Color = Utility.NulltoStr(dr["塗色"]),
                                    CarModel = Utility.StrtoInt(Utility.NulltoStr(dr["車種"])),
                                    ZipCode1 = Utility.NulltoStr(dr["郵便番号1"]),
                                    ZipCode2 = Utility.NulltoStr(dr["郵便番号2"]),
                                    VehicleNumber1 = Utility.NulltoStr(dr["車両番号1"]),
                                    VehicleNumber2 = Utility.NulltoStr(dr["車両番号2"]),
                                    CarName = Utility.NulltoStr(dr["車名"]),
                                    AddressKanji = Utility.NulltoStr(dr["住所漢字"]),
                                    Address1 = Utility.NulltoStr(dr["住所1"]),
                                    Address2 = string.Empty,
                                    Name = Utility.NulltoStr(dr["氏名"]),
                                    Mobile1 = Utility.NulltoStr(dr["TEL携帯"]),
                                    Mobile2 = Utility.NulltoStr(dr["TEL携帯2"]),
                                    Mobile3 = Utility.NulltoStr(dr["TEL携帯3"]),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    CsvCreationDate = Utility.NulltoStr(dr["CSV作成日"]),
                                    Memo = Utility.NulltoStr(dr["備考"]),
                                    UpDate = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"])),
                                    Label = Utility.NulltoStr(dr["ラベル"]),
                                    Person = Utility.NulltoStr(dr["処理担当者"])
                                };

                                lines.Add(work);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }

        /// <summary>
        /// CSV作成履歴テーブルのデータを取得する
        /// </summary>
        /// <returns>CSV作成履歴のリスト</returns>
        public List<TblCSVCreationHistory> ReadCSVCreationHistory()
        {
            var lines = new List<TblCSVCreationHistory>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    string sql = "SELECT ID, 作成年月日, 開始年月日, 終了年月日, 出力件数, PC名, 摘要 FROM CSV作成履歴 ";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る    

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                TblCSVCreationHistory history = new TblCSVCreationHistory
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    CreationDate = System.DateTime.Parse(Utility.NulltoStr(dr["作成年月日"])),
                                    Outputs = Utility.StrtoInt(Utility.NulltoStr(dr["出力件数"])),
                                    PC = Utility.NulltoStr(dr["PC名"]),
                                    Memo = Utility.NulltoStr(dr["摘要"])
                                };

                                lines.Add(history);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }

        /// <summary>
        /// 指定された日付範囲の出庫データを取得する
        /// </summary>
        /// <param name="dt_s">開始日付</param>
        /// <param name="dt_e">終了日付</param>
        /// <param name="customer">得意先名</param>
        /// <param name="IsCustomerCode">得意先コードかどうか</param>
        /// <param name="User">得意先コードまたは名称</param>
        /// <returns>出庫データのリスト</returns>
        public List<TblShippingout> ReadShippingDaysRange(System.DateTime dt_s, System.DateTime dt_e, string customer, bool IsCustomerCode)
        {
            var lines = new List<TblShippingout>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    var sql = "SELECT ID, 出庫日, 店番, 店名, 部数, 開始登録番号, 終了登録番号, 売上金額 FROM 出庫データ " +
                        "WHERE 出庫日 >= @sdate and 出庫日 <= @edate ";

                    // 得意先名が指定されている場合は、店番または店名で検索する
                    if (!string.IsNullOrEmpty(customer))
                    {
                        // 得意先コードかどうかで条件を変更する
                        if (IsCustomerCode)
                        {
                            // 店番で完全一致検索する
                            sql += "AND 店番 = @customer ";
                        }
                        else
                        {
                            // 店名で部分一致検索する
                            sql += "AND 店名 LIKE '%'+ @customer +'%' ";
                        }
                    }

                    // 出庫日と店番でソートする
                    sql += "ORDER BY 店番, 出庫日;";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る     
                        cmd.Parameters.AddWithValue("@sdate", dt_s);
                        cmd.Parameters.AddWithValue("@edate", dt_e);

                        if (!string.IsNullOrEmpty(customer))
                        {
                            cmd.Parameters.AddWithValue("@customer", customer);
                        }

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                TblShippingout shippingout = new TblShippingout
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    ShippingDate = System.DateTime.Parse(Utility.NulltoStr(dr["出庫日"])),
                                    ShopNumber = Utility.StrtoInt(Utility.NulltoStr(dr["店番"])),
                                    ShopName = Utility.NulltoStr(dr["店名"]),
                                    Copies = Utility.StrtoInt(Utility.NulltoStr(dr["部数"])),
                                    StartNumber = Utility.StrtoInt(Utility.NulltoStr(dr["開始登録番号"])),
                                    FinishNumber = Utility.StrtoInt(Utility.NulltoStr(dr["終了登録番号"])),
                                    Sales = Utility.StrtoInt(Utility.NulltoStr(dr["売上金額"]))
                                };

                                lines.Add(shippingout);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }

        /// <summary>
        /// 指定された得意先コードに一致する出庫データの店名を取得する
        /// </summary>
        /// <param name="customerCode">得意先コード</param>
        /// <returns>店名のリスト</returns>
        public List<string> ReadShippingShopName(string customerCode)
        {
            var lines = new List<string>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    var sql = "select distinct(店名) as 店名 from 出庫データ " +
                        "where 店番 = @code ";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る     
                        cmd.Parameters.AddWithValue("@code", customerCode);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                lines.Add(Utility.NulltoStr(dr["店名"]));
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return lines;
            }
        }




        /// <summary>
        /// 指定された出庫IDと更新日以前の回収データ（出庫に対応する回収データを抽出）を取得する
        /// </summary>
        /// <param name="shippingID">出庫ID</param>
        /// <param name="dt_e">更新日</param>
        /// <returns>回収データのリスト</returns>
        public List<TblCollectionData> ReadCollectionByShipp(int shippingID, System.DateTime dt_e)
        {
            var lines = new List<TblCollectionData>();

            try
            {
                using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    var sql = "SELECT ID, SCANID, 出庫ID, 回収年月日, 更新年月日, 登録番号, 防犯登録ID " +
                        "FROM 回収データ WHERE(出庫ID = @shippingID and 更新年月日 <= @updateDate)";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.CommandTimeout = 120; // 秒。デフォルト30から一時的に伸ばして様子を見る     
                        cmd.Parameters.AddWithValue("@shippingID", shippingID);
                        cmd.Parameters.AddWithValue("@updateDate", dt_e);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                TblCollectionData collectionData = new TblCollectionData
                                {
                                    ID = Utility.StrtoInt(dr["ID"].ToString()),
                                    ShippingID = Utility.StrtoInt(Utility.NulltoStr(dr["出庫ID"])),
                                    CollectionDate = System.DateTime.Parse(Utility.NulltoStr(dr["回収年月日"])),
                                    Number = Utility.StrtoInt(Utility.NulltoStr(dr["登録番号"])),
                                    CardID = Utility.StrtoInt(Utility.NulltoStr(dr["防犯登録ID"])),
                                    ScanID = Utility.StrtoInt(Utility.NulltoStr(dr["SCANID"])),
                                    Update = System.DateTime.Parse(Utility.NulltoStr(dr["更新年月日"]))
                                };

                                lines.Add(collectionData);
                            }
                        }
                    }
                }
                return lines;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message,"確認", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return lines;
            }
        }

        /// <summary>
        /// 指定された文字列をSQLパラメータに変換する。空文字列の場合はDBNull.Valueを返す。
        /// </summary>
        /// <param name="value">変換する文字列</param>
        /// <returns>SQLパラメータとして使用できるオブジェクト</returns>
        static object ToParam(string value)
        {
            return string.IsNullOrEmpty(value) ? (object)DBNull.Value : value;
        }

        /// <summary>
        /// 指定されたSQLクエリを実行し、結果の件数を取得する
        /// </summary>
        /// <param name="sql">実行するSQLクエリ</param>
        /// <returns>結果の件数</returns>
        private int GetCount(string sql)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        var rtn = cmd.ExecuteScalar();
                        return Convert.ToInt32(rtn);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return 0;
            }
        }


        private int GetCount(string sql, int id, System.DateTime date)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@id", id);
                        cmd.Parameters.AddWithValue("@date", date);
                        var rtn = cmd.ExecuteScalar();
                        return Convert.ToInt32(rtn);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return 0;
            }
        }

        /// <summary>
        /// 指定されたSQLクエリを実行し、指定されたPC名に一致する結果の件数を取得する
        /// </summary>
        /// <param name="sql">実行するSQLクエリ</param>
        /// <param name="pc">PC名</param>
        /// <returns>結果の件数</returns>
        private int GetCount(string sql, string pc)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@val", pc);
                        var rtn = cmd.ExecuteScalar();
                        return Convert.ToInt32(rtn);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return 0;
            }
        }


        private int GetPastCount(string sql, string pc)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@val", pc);
                        var rtn = cmd.ExecuteScalar();
                        return Convert.ToInt32(rtn);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return 0;
            }
        }

        /// <summary>
        /// 指定されたSQLクエリを実行し、指定された登録番号とPC名に一致する結果の件数を取得する
        /// </summary>
        /// <param name="sql">実行するSQLクエリ</param>
        /// <param name="number">登録番号</param>
        /// <param name="pc">PC名</param>
        /// <returns>結果の件数</returns>
        private int GetCount(string sql, string number, string pc)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@Number", number);
                        cmd.Parameters.AddWithValue("@val", pc);
                        var rtn = cmd.ExecuteScalar();
                        return Convert.ToInt32(rtn);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return 0;
            }
        }

        public bool Delete<T>(string id)
        {
            // 防犯カードのとき
            if (typeof(T) == typeof(TblWorkcard))
            {
                return DeleteWorkCard(id);
            }

            MessageBox.Show("Invalid Data Class");
            return false;
        }

        /// <summary>
        /// 指定されたIDに一致する防犯カードテーブルのデータを削除する
        /// </summary>
        /// <param name="id">削除する防犯カードのID</param>
        /// <returns>削除が成功した場合はtrue、それ以外の場合はfalse</returns>
        private bool DeleteWorkCard(string id)
        {
            SqlTransaction tran = null;

            try
            {
                using (SqlConnection conn = new SqlConnection(sqlBuilder.ConnectionString))
                {
                    conn.Open();

                    // 防犯カードデータ
                    string sql = "DELETE FROM 防犯カード WHERE ID = @ID";

                    using (SqlCommand cmd = new SqlCommand(sql, conn, tran))
                    {
                        cmd.Parameters.AddWithValue("@ID", id);
                        cmd.ExecuteNonQuery();
                    }
                }

                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return false;
            }
        }

        /// <summary>
        /// 指定された日付以前の防犯登録データを防犯登録10年超テーブルに挿入し、元の防犯登録データから削除する
        /// </summary>
        /// <param name="date">基準日付</param>
        public void Insert10YearsOver(int date)
        {
            using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
            {
                conn.Open();

                using (var transaction = conn.BeginTransaction())
                {
                    try
                    {
                        string sql = "INSERT INTO 防犯登録10年超 (データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                            "車両番号1,車両番号2,車名,住所漢字, 住所1,住所2,氏名,TEL携帯,TEL携帯2,TEL携帯3,PC名,CSV作成日,備考,更新年月日,除外) " +
                            "SELECT データ区分, 画像名, 登録年, 登録月, 登録日, 登録番号, 車体番号, メーカー, 塗色, 車種, 郵便番号1, 郵便番号2," +
                            "車両番号1, 車両番号2, 車名, 住所漢字, 住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, " +
                            "更新年月日, 除外 FROM 防犯登録データ " +
                            "WHERE (CAST(登録年 AS int) * 10000 + 20000000 + CAST(登録月 as int) * 100 + CAST(登録日 AS int)) < @date";

                        using (SqlCommand com = new SqlCommand(sql, conn, transaction))
                        {
                            // パラメータをクリアしてから追加する
                            com.Parameters.Clear();
                            com.Parameters.AddWithValue("@date", date);

                            // 防犯登録10年超テーブルにデータを挿入する
                            com.ExecuteNonQuery();

                            // 防犯登録データの該当データを削除する
                            string deleteSql = "DELETE FROM 防犯登録データ WHERE (CAST(登録年 AS int) * 10000 + 20000000 + CAST(登録月 as int) * 100 + CAST(登録日 AS int)) < @date";
                            using (SqlCommand deleteCom = new SqlCommand(deleteSql, conn, transaction))
                            {
                                deleteCom.Parameters.AddWithValue("@date", date);
                                deleteCom.ExecuteNonQuery();
                            }
                        }

                        transaction.Commit();
                    }
                    catch
                    {
                        transaction.Rollback();
                        throw;
                    }
                }
            }
        }


        /// <summary>
        /// 指定されたチェックボックスの状態に応じて、防犯登録データテーブルのデータを更新し、変更届テーブルにデータを挿入する
        /// </summary>
        /// <param name="chk">チェックボックスの状態を示す配列</param>
        /// <param name="ix">更新対象防犯登録データのID</param>
        /// <param name="changeNotification">変更届のデータを含むオブジェクト</param>
        public void ChangeNotification(bool[] chk, int ix, TblChangeNotification changeNotification)
        {
            using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
            {
                conn.Open();

                using (var transaction = conn.BeginTransaction())
                {
                    try
                    {
                        string sql = "UPDATE 防犯登録データ SET ";

                        // 条件に応じてSQL文を変更する
                        // chk[0]がtrueの場合、氏名を更新する
                        if (chk[0])
                        {
                            sql += "氏名 = @Name";
                        }

                        // chk[1]がtrueの場合、郵便番号1、郵便番号2、住所漢字、住所1を更新する
                        if (chk[1])
                        {
                            if (chk[0])
                            {
                                sql += ", ";
                            }
                            sql += "郵便番号1 = @ZipCode1, 郵便番号2 = @ZipCode2, 住所漢字 = @AddressKanji, 住所1 = @Address1";
                        }

                        // chk[2]がtrueの場合、TEL携帯、TEL携帯2、TEL携帯3を更新する
                        if (chk[2])
                        {
                            if (chk[0] || chk[1])
                            {
                                sql += ", ";
                            }
                            sql += "TEL携帯 = @Mobile1, TEL携帯2 = @Mobile2, TEL携帯3 = @Mobile3";
                        }

                        if (chk[0] || chk[1] || chk[2])
                        {
                            sql += ", ";
                        }
                        sql += "更新年月日 = @UpDate WHERE ID = @ID";

                        using (SqlCommand com = new SqlCommand(sql, conn, transaction))
                        {
                            // パラメータをクリアしてから追加する
                            com.Parameters.Clear();

                            // 共通のパラメータを追加する
                            com.Parameters.AddWithValue("@UpDate", changeNotification.UpDate);
                            com.Parameters.AddWithValue("@ID",     ix);

                            if (chk[0])
                            {
                                com.Parameters.AddWithValue("@Name", changeNotification.NewName);
                            }

                            if (chk[1])
                            {
                                com.Parameters.AddWithValue("@ZipCode1",     changeNotification.NewZipCode1);
                                com.Parameters.AddWithValue("@ZipCode2",     changeNotification.NewZipCode2);
                                com.Parameters.AddWithValue("@AddressKanji", changeNotification.NewAddressKanji);
                                com.Parameters.AddWithValue("@Address1",     changeNotification.NewAddress1);
                            }

                            if (chk[2])
                            {
                                com.Parameters.AddWithValue("@Mobile1", changeNotification.NewMobile1);
                                com.Parameters.AddWithValue("@Mobile2", changeNotification.NewMobile2);
                                com.Parameters.AddWithValue("@Mobile3", changeNotification.NewMobile3);
                            }

                            // 防犯登録データテーブルを更新する
                            com.ExecuteNonQuery();

                            // 変更届データにデータを挿入する
                            string deleteSql = "INSERT INTO 変更届 (変更日,登録番号,旧郵便番号1,旧郵便番号2,新郵便番号1,新郵便番号2," +
                            "旧住所漢字, 旧住所1,旧住所2,新住所漢字, 新住所1, 新住所2, 旧氏名, 新氏名, 旧TEL携帯, 旧TEL携帯2, 旧TEL携帯3," +
                            "新TEL携帯, 新TEL携帯2, 新TEL携帯3,備考,更新年月日) " +
                            "VALUES (@updateday, @Number, @OldZipCode1, @OldZipCode2, @NewZipCode1, @NewZipCode2, " +
                            "@OldAddressKanji, @OldAddress1, @OldAddress2, @NewAddressKanji, @NewAddress1, @NewAddress2, " +
                            "@OldName, @NewName, @OldMobile1, @OldMobile2, @OldMobile3, @NewMobile1, @NewMobile2, @NewMobile3, " +
                            "@Memo, @UpDate)";
                            
                            using (SqlCommand deleteCom = new SqlCommand(deleteSql, conn, transaction))
                            {
                                deleteCom.Parameters.AddWithValue("@updateday",       changeNotification.UpdateDay);
                                deleteCom.Parameters.AddWithValue("@Number",          changeNotification.Number);
                                deleteCom.Parameters.AddWithValue("@OldZipCode1",     changeNotification.OldZipCode1);
                                deleteCom.Parameters.AddWithValue("@OldZipCode2",     changeNotification.OldZipCode2);
                                deleteCom.Parameters.AddWithValue("@NewZipCode1",     changeNotification.NewZipCode1);
                                deleteCom.Parameters.AddWithValue("@NewZipCode2",     changeNotification.NewZipCode2);
                                deleteCom.Parameters.AddWithValue("@OldAddressKanji", changeNotification.OldAddressKanji);
                                deleteCom.Parameters.AddWithValue("@OldAddress1",     changeNotification.OldAddress1);
                                deleteCom.Parameters.AddWithValue("@OldAddress2",     changeNotification.OldAddress2);
                                deleteCom.Parameters.AddWithValue("@NewAddressKanji", changeNotification.NewAddressKanji);
                                deleteCom.Parameters.AddWithValue("@NewAddress1",     changeNotification.NewAddress1);
                                deleteCom.Parameters.AddWithValue("@NewAddress2",     changeNotification.NewAddress2);
                                deleteCom.Parameters.AddWithValue("@OldName",         changeNotification.OldName);
                                deleteCom.Parameters.AddWithValue("@NewName",         changeNotification.NewName);
                                deleteCom.Parameters.AddWithValue("@OldMobile1",      changeNotification.OldMobile1);
                                deleteCom.Parameters.AddWithValue("@OldMobile2",      changeNotification.OldMobile2);
                                deleteCom.Parameters.AddWithValue("@OldMobile3",      changeNotification.OldMobile3);
                                deleteCom.Parameters.AddWithValue("@NewMobile1",      changeNotification.NewMobile1);
                                deleteCom.Parameters.AddWithValue("@NewMobile2",      changeNotification.NewMobile2);
                                deleteCom.Parameters.AddWithValue("@NewMobile3",      changeNotification.NewMobile3);
                                deleteCom.Parameters.AddWithValue("@Memo",            changeNotification.Memo);
                                deleteCom.Parameters.AddWithValue("@UpDate",          changeNotification.UpDate);
                                deleteCom.ExecuteNonQuery();
                            }
                        }

                        transaction.Commit();
                    }
                    catch
                    {
                        transaction.Rollback();
                        throw;
                    }
                }
            }
        }


        /// <summary>
        /// 指定されたIDの防犯登録データを抹消テーブルに挿入し、元の防犯登録データから削除する
        /// </summary>
        /// <param name="id">抹消する防犯登録データのID</param>
        /// <param name="date">抹消日</param>
        public void ErasureData(int id, System.DateTime date)
        {
            using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
            {
                conn.Open();

                using (var transaction = conn.BeginTransaction())
                {
                    try
                    {
                        string sql = "INSERT INTO 抹消 (データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                            "車両番号1,車両番号2,車名,住所漢字, 住所1,住所2,氏名,TEL携帯,TEL携帯2,TEL携帯3,PC名,CSV作成日,備考,更新年月日,除外) " +
                            "SELECT データ区分, 画像名, 登録年, 登録月, 登録日, 登録番号, 車体番号, メーカー, 塗色, 車種, 郵便番号1, 郵便番号2," +
                            "車両番号1, 車両番号2, 車名, 住所漢字, 住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, " +
                            "@date, 除外 FROM 防犯登録データ " +
                            "WHERE ID = @id";

                        using (SqlCommand com = new SqlCommand(sql, conn, transaction))
                        {
                            // パラメータをクリアしてから追加する
                            com.Parameters.Clear();
                            com.Parameters.AddWithValue("@id", id);
                            com.Parameters.AddWithValue("@date", date);

                            // 抹消テーブルにデータを挿入する
                            com.ExecuteNonQuery();

                            // 防犯登録データの該当データを削除する
                            string deleteSql = "DELETE FROM 防犯登録データ WHERE ID = @id";
                            using (SqlCommand deleteCom = new SqlCommand(deleteSql, conn, transaction))
                            {
                                deleteCom.Parameters.AddWithValue("@id", id);
                                deleteCom.ExecuteNonQuery();
                            }
                        }

                        transaction.Commit();
                    }
                    catch
                    {
                        transaction.Rollback();
                        throw;
                    }
                }
            }
        }

        /// <summary>
        /// 抹消テーブルの指定したIDのレコードを防犯登録データテーブルに復元し、復元後に抹消テーブルから削除する。
        /// 処理はトランザクション内で実行され、復元時に更新年月日を現在日時に設定する。：2026/10/16
        /// </summary>
        /// <remarks>データベースへの挿入および削除を行うため副作用がある。
        /// 実行中に例外が発生した場合はトランザクションをロールバックして例外を再スローする。</remarks>
        /// <param name="id">復元対象となる抹消テーブルのレコードID。</param>
        public void ErasureRecovery(int id)
        {
            using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
            {
                conn.Open();

                using (var transaction = conn.BeginTransaction())
                {
                    try
                    {
                        string sql = "INSERT INTO 防犯登録データ (データ区分,画像名,登録年,登録月,登録日,登録番号,車体番号,メーカー,塗色,車種,郵便番号1,郵便番号2," +
                            "車両番号1,車両番号2,車名,住所漢字, 住所1,住所2,氏名,TEL携帯,TEL携帯2,TEL携帯3,PC名,CSV作成日,備考,更新年月日,除外) " +
                            "SELECT データ区分, 画像名, 登録年, 登録月, 登録日, 登録番号, 車体番号, メーカー, 塗色, 車種, 郵便番号1, 郵便番号2," +
                            "車両番号1, 車両番号2, 車名, 住所漢字, 住所1, 住所2, 氏名, TEL携帯, TEL携帯2, TEL携帯3, PC名, CSV作成日, 備考, " +
                            "@date, 除外 FROM 抹消 " +
                            "WHERE ID = @id";

                        using (SqlCommand com = new SqlCommand(sql, conn, transaction))
                        {
                            // パラメータをクリアしてから追加する
                            com.Parameters.Clear();
                            com.Parameters.AddWithValue("@id", id);
                            com.Parameters.AddWithValue("@date", System.DateTime.Now);

                            // 防犯登録データにデータを挿入する（抹消テーブルから復元する）
                            com.ExecuteNonQuery();

                            // 抹消の該当データを削除する
                            string deleteSql = "DELETE FROM 抹消 WHERE ID = @id";
                            using (SqlCommand deleteCom = new SqlCommand(deleteSql, conn, transaction))
                            {
                                deleteCom.Parameters.AddWithValue("@id", id);
                                deleteCom.ExecuteNonQuery();
                            }
                        }

                        transaction.Commit();
                    }
                    catch
                    {
                        transaction.Rollback();
                        throw;
                    }
                }
            }
        }

    }
}
