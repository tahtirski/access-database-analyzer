"""
Access Database Analyzer Module
Extracts information from Access database files
"""

import pypyodbc
from pathlib import Path
from typing import Dict, List, Any, Optional
import json


class AccessDatabaseAnalyzer:
    """Analyzes Access database files and extracts all components"""
    
    def __init__(self, db_path: str, verbose: bool = False):
        self.db_path = db_path
        self.verbose = verbose
        self.connection = None
        self.db_name = Path(db_path).stem
        
    def _get_connection_string(self) -> str:
        """Generate ODBC connection string for Access database"""
        db_ext = Path(self.db_path).suffix.lower()
        
        # Determine driver based on file extension
        if db_ext == '.accdb':
            driver = "Microsoft Access Driver (*.mdb, *.accdb)"
        else:  # .mdb
            driver = "Microsoft Access Driver (*.mdb)"
        
        return f"Driver={{{driver}}};DBQ={self.db_path};"
    
    def _connect(self):
        """Establish connection to Access database"""
        try:
            connection_string = self._get_connection_string()
            self.connection = pypyodbc.connect(connection_string)
            if self.verbose:
                print("✓ Connected to database")
        except Exception as e:
            raise Exception(f"Failed to connect to database: {str(e)}")
    
    def _disconnect(self):
        """Close database connection"""
        if self.connection:
            self.connection.close()
            self.connection = None
    
    def _execute_query(self, query: str) -> List[tuple]:
        """Execute a SQL query and return results"""
        cursor = self.connection.cursor()
        cursor.execute(query)
        return cursor.fetchall()
    
    def get_tables(self) -> List[Dict[str, Any]]:
        """Extract all tables from the database"""
        if self.verbose:
            print("Extracting tables...")
        
        tables = []
        try:
            cursor = self.connection.cursor()
            
            # Get table names
            table_list = cursor.tables(tableType='TABLE')
            
            for table in table_list:
                table_name = table[2]  # Table name is at index 2
                
                # Get column information
                columns = []
                try:
                    col_cursor = self.connection.cursor()
                    col_cursor.execute(f"SELECT * FROM [{table_name}] WHERE 1=0")
                    
                    for desc in col_cursor.description:
                        col_info = {
                            'name': desc[0],
                            'type': str(desc[1].__name__) if desc[1] else 'Unknown',
                            'size': desc[3] if desc[3] else 'N/A'
                        }
                        columns.append(col_info)
                    col_cursor.close()
                except Exception as e:
                    if self.verbose:
                        print(f"  Warning: Could not get columns for {table_name}: {e}")
                
                # Get row count
                try:
                    count_result = self._execute_query(f"SELECT COUNT(*) FROM [{table_name}]")
                    row_count = count_result[0][0] if count_result else 0
                except:
                    row_count = 0
                
                table_info = {
                    'name': table_name,
                    'columns': columns,
                    'row_count': row_count,
                    'column_count': len(columns)
                }
                
                tables.append(table_info)
                if self.verbose:
                    print(f"  ✓ {table_name} ({len(columns)} columns, {row_count} rows)")
        
        except Exception as e:
            if self.verbose:
                print(f"Error extracting tables: {e}")
        
        return tables
    
    def get_queries(self) -> List[Dict[str, Any]]:
        """Extract all queries from the database"""
        if self.verbose:
            print("Extracting queries...")
        
        queries = []
        try:
            cursor = self.connection.cursor()
            
            # For Access databases, queries are stored in system tables
            # This is a basic extraction method
            query_sql = "SELECT Name FROM MSysObjects WHERE Type=5"
            
            try:
                results = self._execute_query(query_sql)
                for row in results:
                    query_name = row[0]
                    queries.append({
                        'name': query_name,
                        'type': 'Query',
                        'description': 'Query definition stored in Access'
                    })
                    if self.verbose:
                        print(f"  ✓ {query_name}")
            except:
                if self.verbose:
                    print("  Note: Could not access system tables for queries")
        
        except Exception as e:
            if self.verbose:
                print(f"Error extracting queries: {e}")
        
        return queries
    
    def get_forms(self) -> List[Dict[str, Any]]:
        """Extract all forms from the database"""
        if self.verbose:
            print("Extracting forms...")
        
        forms = []
        try:
            # Forms in Access are stored as objects
            # Requires deeper Access object model access
            cursor = self.connection.cursor()
            
            form_sql = "SELECT Name FROM MSysObjects WHERE Type=3"
            
            try:
                results = self._execute_query(form_sql)
                for row in results:
                    form_name = row[0]
                    forms.append({
                        'name': form_name,
                        'type': 'Form',
                        'controls': [],
                        'description': 'Form object stored in Access'
                    })
                    if self.verbose:
                        print(f"  ✓ {form_name}")
            except:
                if self.verbose:
                    print("  Note: Could not access forms data")
        
        except Exception as e:
            if self.verbose:
                print(f"Error extracting forms: {e}")
        
        return forms
    
    def get_reports(self) -> List[Dict[str, Any]]:
        """Extract all reports from the database"""
        if self.verbose:
            print("Extracting reports...")
        
        reports = []
        try:
            cursor = self.connection.cursor()
            
            report_sql = "SELECT Name FROM MSysObjects WHERE Type=4"
            
            try:
                results = self._execute_query(report_sql)
                for row in results:
                    report_name = row[0]
                    reports.append({
                        'name': report_name,
                        'type': 'Report',
                        'description': 'Report object stored in Access'
                    })
                    if self.verbose:
                        print(f"  ✓ {report_name}")
            except:
                if self.verbose:
                    print("  Note: Could not access reports data")
        
        except Exception as e:
            if self.verbose:
                print(f"Error extracting reports: {e}")
        
        return reports
    
    def get_modules(self) -> List[Dict[str, Any]]:
        """Extract all VBA modules from the database"""
        if self.verbose:
            print("Extracting VBA modules...")
        
        modules = []
        try:
            cursor = self.connection.cursor()
            
            # Type=2 for modules
            module_sql = "SELECT Name FROM MSysObjects WHERE Type=2"
            
            try:
                results = self._execute_query(module_sql)
                for row in results:
                    module_name = row[0]
                    modules.append({
                        'name': module_name,
                        'type': 'Module',
                        'code_size': 'N/A',
                        'description': 'VBA Module stored in Access'
                    })
                    if self.verbose:
                        print(f"  ✓ {module_name}")
            except:
                if self.verbose:
                    print("  Note: Could not access modules data")
        
        except Exception as e:
            if self.verbose:
                print(f"Error extracting modules: {e}")
        
        return modules
    
    def get_relationships(self) -> List[Dict[str, Any]]:
        """Extract table relationships"""
        if self.verbose:
            print("Extracting relationships...")
        
        relationships = []
        try:
            # Relationships in Access are stored differently
            # This attempts to extract them from system tables
            cursor = self.connection.cursor()
            
            rel_sql = "SELECT Name FROM MSysObjects WHERE Type=8"
            
            try:
                results = self._execute_query(rel_sql)
                for row in results:
                    rel_name = row[0]
                    relationships.append({
                        'name': rel_name,
                        'type': 'Relationship',
                        'description': 'Table relationship'
                    })
                    if self.verbose:
                        print(f"  ✓ {rel_name}")
            except:
                if self.verbose:
                    print("  Note: Could not access relationships")
        
        except Exception as e:
            if self.verbose:
                print(f"Error extracting relationships: {e}")
        
        return relationships
    
    def analyze(self) -> Dict[str, Any]:
        """Perform complete database analysis"""
        try:
            self._connect()
            
            analysis = {
                'database_name': self.db_name,
                'database_path': self.db_path,
                'tables': self.get_tables(),
                'queries': self.get_queries(),
                'forms': self.get_forms(),
                'reports': self.get_reports(),
                'modules': self.get_modules(),
                'relationships': self.get_relationships()
            }
            
            return analysis
        
        finally:
            self._disconnect()
