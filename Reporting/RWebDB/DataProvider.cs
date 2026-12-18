using System;
using System.Collections.Generic;
using System.Data;
using System.Data.Linq;
using System.Data.Linq.Mapping;
using System.Linq;
using System.Text;

namespace RWebDB
{
    public class DataProvider
    {
        private String DbConnectionString = String.Empty;

        public DataProvider (string dbConnection)
        {
            DbConnectionString = dbConnection;

        }
        
        public IEnumerable<MetaTable> GetDatabaseTables()
        {
            var dc = new RWebDataContext(DbConnectionString);
            var options = new DataLoadOptions();

            options.LoadWith<MetaTable>(p => p.RowType );
            dc.LoadOptions = options;
            
            return dc.Mapping.GetTables().OrderBy(p => p.TableName);
        }


        public IEnumerable<Well_Table> GetWells()
        {
            var dc = new RWebDataContext(DbConnectionString);

            var tables = from w in dc.Well_Tables
                         select w;
           

            return tables.OrderBy(p => p.Well);
            
        }

       

    }
}
