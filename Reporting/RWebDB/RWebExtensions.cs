using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace RWebDB
{
    partial class Well_Table
    {
        public string StateFullDescription
        {
            get
            {
                if (this.State == "WA")
                {
                    return "Western Australia";
                }
                else
                {
                    return String.Empty;
                }
            }
        }

        public string Latitude
        {
            get
            {
                string lat = String.Empty;
                if (this.Lat_Deg.HasValue == true)
                {
                    lat += String.Format("{0:000}", Lat_Deg) + (char)176;
                    lat += " " + String.Format("{0:00}", Lat_Min) + "'";
                    lat += " " + String.Format("{0:00.###}", Lat_Sec) + (char)34;

                    if (Lat_Deg < 0)
                    {
                        lat += " South";
                    }
                    else
                    {
                        lat += " North";
                    }
                }

                return lat;
            }

        }

        public string Longitude
        {
            get
            {
                string longi = String.Empty;
                if (this.Long_Deg.HasValue == true)
                {
                    longi += String.Format("{0:000}", Long_Deg) + (char)176;
                    longi += " " + String.Format("{0:00}", Long_Min) + "'";
                    longi += " " + String.Format("{0:00.###}", Long_Sec) + (char)34;

                    if (Long_Deg < 0)
                    {
                        longi += " West";
                    }
                    else
                    {
                        longi += " East";
                    }
                }

                return longi;
            }

        }

        public string UTM_Easting
        {
            get
            {
                string str = String.Format("{0:###,##0.000}", Easting);
                if (Easting < 0)
                {
                    str += " W";
                }
                else
                {
                    str += " E";
                }
                return str;
            }

        }

        public string UTM_Northing
        {
            get
            {
                string str = String.Format("{0:###,##0.000}", Northing);
                if (Northing < 0)
                {
                    str += " S";
                }
                else
                {
                    str += " N";
                }
                return str;
            }

        }
    }
 

    //partial class WellLocationDetail
    //{

    //    public string Well_Name_property
    //    {
    //        get
    //        {
    //            return Well;
    //        }

    //    }

    //   public string Latitude_property
    //   {
    //       get
    //       {
    //           string lat = String.Empty;
    //           if (this.Lat_Deg.HasValue == true)
    //           {
    //               lat += String.Format("{0:000}",Lat_Deg) + (char)176;
    //               lat += " " + String.Format("{0:00}", Lat_Min) + "'";
    //               lat += " " + String.Format("{0:00.###}", Lat_Sec) + (char)34;

    //               if (Lat_Deg < 0)
    //               {
    //                   lat += " South";
    //               }
    //               else
    //               {
    //                   lat += " North";
    //               }
    //           }

    //           return lat;
    //       }
           
    //   }

    //   public string Longitude_property
    //   {
    //       get
    //       {
    //           string longi = String.Empty;
    //           if (this.Long_Deg.HasValue == true)
    //           {
    //               longi += String.Format("{0:000}", Long_Deg) + (char)176;
    //               longi += " " + String.Format("{0:00}", Long_Min) + "'";
    //               longi += " " + String.Format("{0:00.###}", Long_Sec) + (char)34;

    //               if (Long_Deg < 0)
    //               {
    //                   longi += " West";
    //               }
    //               else
    //               {
    //                   longi += " East";
    //               }
    //           }

    //           return longi;
    //       }

    //   }

    //   public string UTM_Easting_property
    //   {
    //       get
    //       {
    //           string str = String.Format("{0:###,##0.000}", Easting);
    //           if (Easting < 0)
    //           {
    //               str += " W";
    //           }
    //           else
    //           {
    //               str += " E";
    //           }
    //           return str;
    //       }

    //   }

    //   public string UTM_Northing_property
    //   {
    //       get
    //       {
    //           string str = String.Format("{0:###,##0.000}", Northing);
    //           if (Northing < 0)
    //           {
    //               str += " S";
    //           }
    //           else
    //           {
    //               str += " N";
    //           }
    //           return str;
    //       }

    //   }

    //   public string UTM_Zone_property
    //   {
    //       get
    //       {
    //           return String.Format("{0:0}", UTM_Zone);
    //       }

    //   }

    //   public string Geodetic_Datum_property
    //   {
    //       get
    //       {
    //           return Geodetic_Datum;
    //       }

    //   }

    //   public string Geodetic_Ellipsoid_property
    //   {
    //       get
    //       {
    //           return Ellipsoid;
    //       }

    //   }

    //   public string Permit_property
    //   {
    //       get
    //       {
    //           return Permit;
    //       }

    //   }

    //   public string Seismic_Reference_property
    //   {
    //       get
    //       {
    //           return Seismic_Reference;
    //       }

    //   }

    //   public string Rig_property
    //   {
    //       get
    //       {
    //           return Rig_Name;
    //       }

    //   }

    //   public string Permanent_Datum_property
    //   {
    //       get
    //       {
    //           return ElevationType;
    //       }

    //   }

    //   public string Rig_RT_to_Datum_property
    //   {
    //       get
    //       {
    //           return String.Format("{0:0.0}", Rig_RT_Above_Datum);
    //       }

    //   }

    //   public string GL_Elevation_property
    //   {
    //       get
    //       {
    //           return String.Format("{0:0.0}", GL_Elevation);
    //       }

    //   }

    //   public string Water_Depth_property
    //   {
    //       get
    //       {
    //           return String.Format("{0:0.0}", Water_Depth);
    //       }

    //   }





    //}

    //partial class BottomHoleLocation
    //{
    //    public string Latitude_property
    //    {
    //        get
    //        {
    //            string lat = String.Empty;
    //            if (this.Lat_Deg.HasValue == true)
    //            {
    //                lat += String.Format("{0:000}", Lat_Deg) + (char)176;
    //                lat += " " + String.Format("{0:00}", Lat_Min) + "'";
    //                lat += " " + String.Format("{0:00.###}", Lat_Sec) + (char)34;

    //                if (Lat_Deg < 0)
    //                {
    //                    lat += " South";
    //                }
    //                else
    //                {
    //                    lat += " North";
    //                }
    //            }

    //            return lat;
    //        }

    //    }

    //    public string Longitude_property
    //    {
    //        get
    //        {
    //            string longi = String.Empty;
    //            if (this.Long_Deg.HasValue == true)
    //            {
    //                longi += String.Format("{0:000}", Long_Deg) + (char)176;
    //                longi += " " + String.Format("{0:00}", Long_Min) + "'";
    //                longi += " " + String.Format("{0:00.###}", Long_Sec) + (char)34;

    //                if (Long_Deg < 0)
    //                {
    //                    longi += " West";
    //                }
    //                else
    //                {
    //                    longi += " East";
    //                }
    //            }

    //            return longi;
    //        }

    //    }

    //    public string Easting_property
    //    {
    //        get
    //        {
    //            string str = String.Format("{0:###,##0.000}", Easting);
    //            if (Easting < 0)
    //            {
    //                str += " W";
    //            }
    //            else
    //            {
    //                str += " E";
    //            }
    //            return str;
    //        }

    //    }

    //    public string Northing_property
    //    {
    //        get
    //        {
    //            string str = String.Format("{0:###,##0.000}", Northing);
    //            if (Northing < 0)
    //            {
    //                str += " S";
    //            }
    //            else
    //            {
    //                str += " N";
    //            }
    //            return str;
    //        }

    //    }
    //}

    //partial class WellDiary
    //{
    //    public string Diary_Date_property
    //    {
    //        get
    //        {
    //            return Dates.Value.ToString("dd-MMM-yyyy");
    //        }

    //    }

    //    public string Diary_Time_property
    //    {
    //        get
    //        {
    //            return Event_Time.Value.ToString("HH:MM");
    //        }

    //    }

    //    public string Diary_Description_property
    //    {
    //        get
    //        {
    //            return Event_Description;
    //        }

    //    }

    //}

    //partial class WellDailyOperation
    //{
        
    //    public string Well_Type_property
    //    {
    //        get
    //        {
    //            return WellType;
    //        }

    //    }

    //    public string Report_Date_property
    //    {
    //        get
    //        {
    //            return Report_Date.Value.ToString("dd-MMM-yyyy");
    //        }

    //    }

    //    public string Report_Number_property
    //    {
    //        get
    //        {
    //            return Report_Number.ToString();
    //        }

    //    }

    //    public string Midnight_Depth_property
    //    {
    //        get
    //        {
    //            return "";
    //            //'return String.Format("{0:0.0}", Midnight_Depth);
    //        }

    //    }


    //    public string H24_Hour_Summary_property
    //    {
    //        get
    //        {
    //            return H24_Summary;
    //        }

    //    }

    //}

    //partial class BackgroundGasSummary
    //{
    //    public string Interval_property
    //    {
    //        get
    //        {
    //            string str = String.Empty;

    //            if (Gas_Top_Depth.HasValue == true || Gas_Bottom_Depth.HasValue == true)
    //            {
    //                if (Gas_Top_Depth.HasValue == true)
    //                {
    //                    str = String.Format("{0:0}", Gas_Top_Depth);
    //                }
    //                else
    //                {
    //                    str = "?";
    //                }

    //                str += "-";

    //                if (Gas_Bottom_Depth.HasValue == true)
    //                {
    //                    str += String.Format("{0:0}", Gas_Bottom_Depth);
    //                }
    //                else
    //                {
    //                    str += "?";
    //                }

    //                if (Gas_Top_Depth.HasValue == true && Gas_Bottom_Depth.HasValue == true)
    //                {
    //                    if (Gas_Top_Depth.Value == Gas_Bottom_Depth.Value)
    //                    {
    //                        str = String.Format("{0:0}", Gas_Top_Depth);
    //                    }
    //                }

    //                return String.Format("{0:0}", Gas_Top_Depth) + "-" + String.Format("{0:0}", Gas_Bottom_Depth);    
    //            }

    //            return str;
                
    //        }
    //    }

    //    public string Well_Type_property
    //    {
    //        get
    //        {
    //            return WellType;
    //        }

    //    }

    //    public string Total_Gas_property
    //    {
    //        get
    //        {
    //            return String.Format("{0:0}",Total_Gas);
    //        }

    //    }

    //    public string C1_Gas_property
    //    {
    //        get
    //        {
    //            if (C1.HasValue == true && C1 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", C1);
    //        }

    //    }

    //    public string C2_Gas_property
    //    {
    //        get
    //        {
    //            if (C2.HasValue == true && C2 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", C2);
    //        }

    //    }

    //    public string C3_Gas_property
    //    {
    //        get
    //        {
    //            if (C3.HasValue == true && C3 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", C3);
    //        }

    //    }

    //    public string iC4_Gas_property
    //    {
    //        get
    //        {
    //            if (iC4.HasValue == true && iC4 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", iC4);
    //        }

    //    }

    //    public string nC4_Gas_property
    //    {
    //        get
    //        {
    //            if (nC4.HasValue == true && nC4 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", nC4);
    //        }

    //    }

    //    public string iC5_Gas_property
    //    {
    //        get
    //        {
    //            if (iC5.HasValue == true && iC5 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", iC5);
    //        }

    //    }

    //    public string nC5_Gas_property
    //    {
    //        get
    //        {
    //            if (nC5.HasValue == true && nC5 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", nC5);
    //        }

    //    }

    //    public string C1_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();

    //            if (total > 0d && (C1.HasValue == true && C1 > 0d))
    //            {
    //                return String.Format("{0:0.00}", (C1.Value/total*100));
    //            }
    //            else
    //            {
    //                return String.Empty;    
    //            }
                
    //        }

    //    }

    //    public string C2_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();

    //            if (total > 0d && (C2.HasValue == true && C2 > 0d))
    //            {
    //                return String.Format("{0:0.00}", (C2.Value / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C3_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();

    //            if (total > 0d && (C3.HasValue == true && C3 > 0d))
    //            {
    //                return String.Format("{0:0.00}", (C3.Value / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C4_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();
    //            double c4Tot = 0d;
    //            if (iC4.HasValue == true)
    //            {
    //                c4Tot += iC4.Value;
    //            }
    //            if (nC4.HasValue == true)
    //            {
    //                c4Tot += nC4.Value;
    //            }


    //            if (total > 0d && c4Tot > 0d)
    //            {
    //                return String.Format("{0:0.00}", (c4Tot / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C5_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();
    //            double c5Tot = 0d;
    //            if (iC5.HasValue == true)
    //            {
    //                c5Tot += iC5.Value;
    //            }
    //            if (nC4.HasValue == true)
    //            {
    //                c5Tot += nC5.Value;
    //            }


    //            if (total > 0d && c5Tot > 0d)
    //            {
    //                return String.Format("{0:0.00}", (c5Tot / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    double calcTotal()
    //    {
    //        double tot = 0d;
    //        if (C1.HasValue)
    //        {
    //            tot += C1.Value;
    //        }
    //        if (C2.HasValue)
    //        {
    //            tot += C2.Value;
    //        }
    //        if (C3.HasValue)
    //        {
    //            tot += C3.Value;
    //        }
    //        if (iC4.HasValue)
    //        {
    //            tot += iC4.Value;
    //        }
    //        if (nC4.HasValue)
    //        {
    //            tot += nC4.Value;
    //        }
    //        if (iC5.HasValue)
    //        {
    //            tot += iC5.Value;
    //        }
    //        if (nC5.HasValue)
    //        {
    //            tot += nC5.Value;
    //        }
    //        return tot;
    //    }
    //}

    //partial class PeakGasSummary
    //{
    //    public string Interval_property
    //    {
    //        get
    //        {
    //            string str = String.Empty;

    //            if (Gas_Top_Depth.HasValue == true || Gas_Bottom_Depth.HasValue == true)
    //            {
    //                if (Gas_Top_Depth.HasValue == true)
    //                {
    //                    str = String.Format("{0:0}", Gas_Top_Depth);
    //                }
    //                else
    //                {
    //                    str = "?";
    //                }

    //                str += "-";

    //                if (Gas_Bottom_Depth.HasValue == true)
    //                {
    //                    str += String.Format("{0:0}", Gas_Bottom_Depth);
    //                }
    //                else
    //                {
    //                    str += "?";
    //                }

    //                if (Gas_Top_Depth.HasValue == true && Gas_Bottom_Depth.HasValue == true)
    //                {
    //                    if (Gas_Top_Depth.Value == Gas_Bottom_Depth.Value)
    //                    {
    //                        str = String.Format("{0:0}", Gas_Top_Depth);
    //                    }
    //                }

    //                return String.Format("{0:0}", Gas_Top_Depth) + "-" + String.Format("{0:0}", Gas_Bottom_Depth);
    //            }

    //            return str;

    //        }
    //    }

    //    public string Well_Type_property
    //    {
    //        get
    //        {
    //            return WellType;
    //        }

    //    }

    //    public string Total_Gas_property
    //    {
    //        get
    //        {
    //            return String.Format("{0:0}", Total_Gas);
    //        }

    //    }

    //    public string C1_Gas_property
    //    {
    //        get
    //        {
    //            if (C1.HasValue == true && C1 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", C1);
    //        }

    //    }

    //    public string C2_Gas_property
    //    {
    //        get
    //        {
    //            if (C2.HasValue == true && C2 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", C2);
    //        }

    //    }

    //    public string C3_Gas_property
    //    {
    //        get
    //        {
    //            if (C3.HasValue == true && C3 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", C3);
    //        }

    //    }

    //    public string iC4_Gas_property
    //    {
    //        get
    //        {
    //            if (iC4.HasValue == true && iC4 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", iC4);
    //        }

    //    }

    //    public string nC4_Gas_property
    //    {
    //        get
    //        {
    //            if (nC4.HasValue == true && nC4 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", nC4);
    //        }

    //    }

    //    public string iC5_Gas_property
    //    {
    //        get
    //        {
    //            if (iC5.HasValue == true && iC5 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", iC5);
    //        }

    //    }

    //    public string nC5_Gas_property
    //    {
    //        get
    //        {
    //            if (nC5.HasValue == true && nC5 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", nC5);
    //        }

    //    }

    //    public string C1_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();

    //            if (total > 0d && (C1.HasValue == true && C1 > 0d))
    //            {
    //                return String.Format("{0:0.00}", (C1.Value / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C2_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();

    //            if (total > 0d && (C2.HasValue == true && C2 > 0d))
    //            {
    //                return String.Format("{0:0.00}", (C2.Value / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C3_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();

    //            if (total > 0d && (C3.HasValue == true && C3 > 0d))
    //            {
    //                return String.Format("{0:0.00}", (C3.Value / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C4_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();
    //            double c4Tot = 0d;
    //            if (iC4.HasValue == true)
    //            {
    //                c4Tot += iC4.Value;
    //            }
    //            if (nC4.HasValue == true)
    //            {
    //                c4Tot += nC4.Value;
    //            }


    //            if (total > 0d && c4Tot > 0d)
    //            {
    //                return String.Format("{0:0.00}", (c4Tot / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C5_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();
    //            double c5Tot = 0d;
    //            if (iC5.HasValue == true)
    //            {
    //                c5Tot += iC5.Value;
    //            }
    //            if (nC4.HasValue == true)
    //            {
    //                c5Tot += nC5.Value;
    //            }


    //            if (total > 0d && c5Tot > 0d)
    //            {
    //                return String.Format("{0:0.00}", (c5Tot / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    double calcTotal()
    //    {
    //        double tot = 0d;
    //        if (C1.HasValue)
    //        {
    //            tot += C1.Value;
    //        }
    //        if (C2.HasValue)
    //        {
    //            tot += C2.Value;
    //        }
    //        if (C3.HasValue)
    //        {
    //            tot += C3.Value;
    //        }
    //        if (iC4.HasValue)
    //        {
    //            tot += iC4.Value;
    //        }
    //        if (nC4.HasValue)
    //        {
    //            tot += nC4.Value;
    //        }
    //        if (iC5.HasValue)
    //        {
    //            tot += iC5.Value;
    //        }
    //        if (nC5.HasValue)
    //        {
    //            tot += nC5.Value;
    //        }
    //        return tot;
    //    }
    //}

    //partial class TripGasSummary
    //{
    //    public string Interval_property
    //    {
    //        get
    //        {
    //            string str = String.Empty;

    //            if (Gas_Top_Depth.HasValue == true || Gas_Bottom_Depth.HasValue == true)
    //            {
    //                if (Gas_Top_Depth.HasValue == true)
    //                {
    //                    str = String.Format("{0:0}", Gas_Top_Depth);
    //                }
    //                else
    //                {
    //                    str = "?";
    //                }

    //                str += "-";

    //                if (Gas_Bottom_Depth.HasValue == true)
    //                {
    //                    str += String.Format("{0:0}", Gas_Bottom_Depth);
    //                }
    //                else
    //                {
    //                    str += "?";
    //                }

    //                if (Gas_Top_Depth.HasValue == true && Gas_Bottom_Depth.HasValue == true)
    //                {
    //                    if (Gas_Top_Depth.Value == Gas_Bottom_Depth.Value)
    //                    {
    //                        str = String.Format("{0:0}", Gas_Top_Depth);
    //                    }
    //                }

    //                return String.Format("{0:0}", Gas_Top_Depth) + "-" + String.Format("{0:0}", Gas_Bottom_Depth);
    //            }

    //            return str;

    //        }
    //    }

    //    public string Well_Type_property
    //    {
    //        get
    //        {
    //            return WellType;
    //        }

    //    }

    //    public string Total_Gas_property
    //    {
    //        get
    //        {
    //            return String.Format("{0:0}", Total_Gas);
    //        }

    //    }

    //    public string C1_Gas_property
    //    {
    //        get
    //        {
    //            if (C1.HasValue == true && C1 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", C1);
    //        }

    //    }

    //    public string C2_Gas_property
    //    {
    //        get
    //        {
    //            if (C2.HasValue == true && C2 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", C2);
    //        }

    //    }

    //    public string C3_Gas_property
    //    {
    //        get
    //        {
    //            if (C3.HasValue == true && C3 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", C3);
    //        }

    //    }

    //    public string iC4_Gas_property
    //    {
    //        get
    //        {
    //            if (iC4.HasValue == true && iC4 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", iC4);
    //        }

    //    }

    //    public string nC4_Gas_property
    //    {
    //        get
    //        {
    //            if (nC4.HasValue == true && nC4 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", nC4);
    //        }

    //    }

    //    public string iC5_Gas_property
    //    {
    //        get
    //        {
    //            if (iC5.HasValue == true && iC5 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", iC5);
    //        }

    //    }

    //    public string nC5_Gas_property
    //    {
    //        get
    //        {
    //            if (nC5.HasValue == true && nC5 == 0d)
    //            {
    //                return String.Empty;
    //            }
    //            return String.Format("{0:0}", nC5);
    //        }

    //    }

    //    public string C1_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();

    //            if (total > 0d && (C1.HasValue == true && C1 > 0d))
    //            {
    //                return String.Format("{0:0.00}", (C1.Value / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C2_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();

    //            if (total > 0d && (C2.HasValue == true && C2 > 0d))
    //            {
    //                return String.Format("{0:0.00}", (C2.Value / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C3_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();

    //            if (total > 0d && (C3.HasValue == true && C3 > 0d))
    //            {
    //                return String.Format("{0:0.00}", (C3.Value / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C4_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();
    //            double c4Tot = 0d;
    //            if (iC4.HasValue == true)
    //            {
    //                c4Tot += iC4.Value;
    //            }
    //            if (nC4.HasValue == true)
    //            {
    //                c4Tot += nC4.Value;
    //            }


    //            if (total > 0d && c4Tot > 0d)
    //            {
    //                return String.Format("{0:0.00}", (c4Tot / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    public string C5_Percent_Gas_property
    //    {
    //        get
    //        {
    //            double total = calcTotal();
    //            double c5Tot = 0d;
    //            if (iC5.HasValue == true)
    //            {
    //                c5Tot += iC5.Value;
    //            }
    //            if (nC4.HasValue == true)
    //            {
    //                c5Tot += nC5.Value;
    //            }


    //            if (total > 0d && c5Tot > 0d)
    //            {
    //                return String.Format("{0:0.00}", (c5Tot / total * 100));
    //            }
    //            else
    //            {
    //                return String.Empty;
    //            }

    //        }

    //    }

    //    double calcTotal()
    //    {
    //        double tot = 0d;
    //        if (C1.HasValue)
    //        {
    //            tot += C1.Value;
    //        }
    //        if (C2.HasValue)
    //        {
    //            tot += C2.Value;
    //        }
    //        if (C3.HasValue)
    //        {
    //            tot += C3.Value;
    //        }
    //        if (iC4.HasValue)
    //        {
    //            tot += iC4.Value;
    //        }
    //        if (nC4.HasValue)
    //        {
    //            tot += nC4.Value;
    //        }
    //        if (iC5.HasValue)
    //        {
    //            tot += iC5.Value;
    //        }
    //        if (nC5.HasValue)
    //        {
    //            tot += nC5.Value;
    //        }
    //        return tot;
    //    }
    //}

    //partial class HydrocarbonShow
    //{
    //    public string Interval_property
    //    {
    //        get
    //        {
    //            string str = String.Empty;

    //            if (Top_Depth.HasValue == true || Bottom_Depth.HasValue == true)
    //            {
    //                if (Top_Depth.HasValue == true)
    //                {
    //                    str = String.Format("{0:0}", Top_Depth);
    //                }
    //                else
    //                {
    //                    str = "?";
    //                }

    //                str += "-";

    //                if (Bottom_Depth.HasValue == true)
    //                {
    //                    str += String.Format("{0:0}", Bottom_Depth);
    //                }
    //                else
    //                {
    //                    str += "?";
    //                }

    //                if (Top_Depth.HasValue == true && Bottom_Depth.HasValue == true)
    //                {
    //                    if (Top_Depth.Value == Bottom_Depth.Value)
    //                    {
    //                        str = String.Format("{0:0}", Top_Depth);
    //                    }
    //                }

    //                return String.Format("{0:0}", Top_Depth) + " to " + String.Format("{0:0}", Bottom_Depth);
    //            }

    //            return str;

    //        }
    //    }

    //    public string Percent_Range_property
    //    {
    //        get
    //        {
    //            if (!String.IsNullOrEmpty(Percent_Range))
    //            {
    //                return String.Format("({0})",Percent_Range);    
    //            }
    //            else
    //            {
    //                return string.Empty;
    //            }
                
    //        }

    //    }

    //    public string Hydrocarbon_Shows_property
    //    {


    //        get
    //        {
    //            return Shows;
    //        }
    //    }

    //    public string Hydrocarbon_Summary_property
    //    {


    //        get
    //        {
    //            return String.Format("{0} {1} {2}", Interval_property, Percent_Range_property, Hydrocarbon_Shows_property);
    //        }
    //    }


    //}

    //partial class OilBasedMudData
    //{
    //    public string Report_Date_property
    //    {
    //        get
    //        {
    //            return Report_Date.Value.ToString("dd-MMM-yyyy");
    //        }

    //    }

    //    public string Mud_Type_property
    //    {
    //        get
    //        {
    //            return Mud_Type;
    //        }
    //    }
        
    //    public string Mud_Weight_property
    //    {
    //        get
    //        {
    //            if (Mud_Weight.HasValue == true)
    //            {
    //                return String.Format("{0:0.00}", Mud_Weight.Value);    
    //            }
    //            return String.Empty;
    //         }
    //    }

    //    public string Funnel_Viscosity_property
    //    {
    //        get
    //        {
    //            if (Viscosity.HasValue == true)
    //            {
    //                return String.Format("{0:0.00}", Viscosity.Value);    
    //            }
    //            return String.Empty;
    //        }
    //    }

    //    public string Fluid_Loss_property
    //    {
    //        get
    //        {

    //            string str = String.Empty;

    //            if (Fluid_Loss.HasValue == true)
    //            {
    //                str = String.Format("{0:0.00}", Fluid_Loss.Value);
    //                if (HTHP_Flag.Value == true && HTHP_Flag.Value == true)
    //                {
    //                    str += " *";
    //                }
    //            }
                
    //            return str;
    //        }
    //    }

    //    public string Plastic_Viscosity_property
    //    {
    //        get
    //        {
    //            if (PV.HasValue == true)
    //            {
    //                return String.Format("{0:0.00}", PV.Value);
    //            }
    //            return String.Empty;
    //        }
    //    }

    //    public string Yield_Point_property
    //    {
    //        get
    //        {
    //            if (YP.HasValue == true)
    //            {
    //                return String.Format("{0:0.00}", YP.Value);
    //            }
    //            return String.Empty;
    //        }
    //    }

    //    public string Solid_Percent_property
    //    {
    //        get
    //        {
    //            if (Solids_pc.HasValue == true)
    //            {
    //                return String.Format("{0:0.00}", Solids_pc.Value);
    //            }
    //            return String.Empty;
    //        }
    //    }

    //    public string Electrical_Stability_property
    //    {
    //        get
    //        {
    //            if (Electrical_Stability.HasValue == true)
    //            {
    //                return String.Format("{0:0.00}", Electrical_Stability.Value);
    //            }
    //            return String.Empty;
    //        }
    //    }

    //    public string Water_Phase_Sal_property
    //    {
    //        get
    //        {
    //            if (Water_Phase_Sal.HasValue == true)
    //            {
    //                return String.Format("{0:0}", Water_Phase_Sal.Value);
    //            }
    //            return String.Empty;
    //        }
    //    }

    //    public string Ester_Water_Ratio_property
    //    {
    //        get
    //        {
    //          return Ester_Water_Ratio;
    //        }
    //    }

    //    public string WP_CaCl2_property
    //    {
    //        get
    //        {
    //            if (WP_CaCl2.HasValue == true)
    //            {
    //                return String.Format("{0:0}", WP_CaCl2.Value);
    //            }
    //            return String.Empty;
    //        }
    //    }

    //    public string Hot_Mud_Weight_property
    //    {
    //        get
    //        {
    //            if (Hot_Mud_Weight.HasValue == true)
    //            {
    //                return String.Format("{0:0.00}", Hot_Mud_Weight.Value);    
    //            }
    //            return String.Empty;
    //            ;
    //        }
    //    }

    //}

    //partial class LithologyInterval
    //{
    //    public string Formation_Name_property
    //    {
    //        get
    //        {
    //            return Formation_Name;
    //        }
    //    }

    //    public string Interval_property
    //    {
    //        get
    //        {
    //            string str = String.Empty;

    //            if (Top_Depth.HasValue == true || Bottom_Depth.HasValue == true)
    //            {
    //                if (Top_Depth.HasValue == true)
    //                {
    //                    str = String.Format("{0:0}", Bottom_Depth);
    //                }
    //                else
    //                {
    //                    str = "?";
    //                }

    //                str += " to ";

    //                if (Bottom_Depth.HasValue == true)
    //                {
    //                    str += String.Format("{0:0}", Bottom_Depth);
    //                }
    //                else
    //                {
    //                    str += "?";
    //                }

    //                if (Top_Depth.HasValue == true && Bottom_Depth.HasValue == true)
    //                {
    //                    if (Top_Depth.Value == Bottom_Depth.Value)
    //                    {
    //                        str = String.Format("{0:0}", Top_Depth);
    //                    }
    //                }

    //                return String.Format("{0:0}", Top_Depth) + " to " + String.Format("{0:0}", Bottom_Depth);
    //            }

    //            return str;

    //        }
    //    }

    //    public string ROP_property
    //    {
    //        get
    //        {
    //            string str = String.Empty;

    //            if (ROP_Min.HasValue == true || ROP_Max.HasValue == true)
    //            {
    //                if (ROP_Min.HasValue == true)
    //                {
    //                    str = String.Format("{0:0}", ROP_Min);
    //                }
    //                else
    //                {
    //                    str = "?";
    //                }

    //                str += " to ";

    //                if (ROP_Max.HasValue == true)
    //                {
    //                    str += String.Format("{0:0}", ROP_Max);
    //                }
    //                else
    //                {
    //                    str += "?";
    //                }

    //                if (ROP_Min.HasValue == true && ROP_Max.HasValue == true)
    //                {
    //                    if (ROP_Min.Value == ROP_Max.Value)
    //                    {
    //                        str = String.Format("{0:0}", ROP_Min);
    //                    }
    //                }

    //                return String.Format("{0:0}", ROP_Min) + " to " + String.Format("{0:0}", ROP_Max);
    //            }

    //            return str;

    //        }

    //     }

    //    public string Average_ROP_property
    //{
    //    get
    //    {
    //        if (ROP_Average.HasValue == true)
    //        {
    //            return String.Format("{0:0.0}", ROP_Average.Value);
    //        }
    //        else
    //        {
    //            return String.Empty;
    //        }
    //    }

    //}

    //    public string Descriptions_property
    //    {
    //        get
    //        {
    //            return Descriptions;
    //        }
    //    }
    //}

    //partial class StratigraphicUnitsPenetrated
    //{
    //    public string Age_property
    //    {
    //        get
    //        {
    //            return Age;
    //        }
    //    }

    //    public string Formation_property
    //    {
    //        get
    //        {
    //            return FormationName;
    //        }
    //    }

    //    public string DepthRT_property
    //    {
    //        get
    //        {
    //            return String.Format("{0:00.0}",DepthRT);
    //        }
    //    }

    //    public string DepthTVD_property
    //    {
    //        get
    //        {
    //            return String.Format("{0:00.0}", DepthTVDSS);
    //        }
    //    }

    //    public string ThicknesTVT_property
    //    {
    //        get
    //        {
    //            return String.Format("{0:00.0}", Thickness);
    //        }
    //    }

    //}
}


    
  