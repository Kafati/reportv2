import jaydebeapi
import pandas as pd
import json
import os
from typing import Dict, List, Any, Optional, Tuple
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl import Workbook, load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import threading
import jpype

class DatabaseConnector:
    # Class-level variables for JVM management
    _jvm_lock = threading.Lock()
    _jvm_started = False
    _jar_paths = set()
    
    def __init__(self, config_path: str = 'config.json'):
        """Initialize with path to config file."""
        self.config = self._load_config(config_path)
        self.connections: Dict[str, Any] = {}
        self.connection_lock = threading.Lock()
        
        # Initialize JVM once with all required JAR files
        self._initialize_jvm()

    @staticmethod
    def _load_config(config_path: str) -> Dict:
        """Load configuration from JSON file."""
        try:
            with open(config_path, 'r') as f:
                return json.load(f)
        except FileNotFoundError:
            raise FileNotFoundError(f"Configuration file not found: {config_path}")
        except json.JSONDecodeError:
            raise ValueError(f"Invalid JSON in configuration file: {config_path}")

    def _initialize_jvm(self) -> None:
        """Initialize JVM once for all database connections."""
        with DatabaseConnector._jvm_lock:
            if not DatabaseConnector._jvm_started:
                # Collect all unique JAR paths from database configurations
                jar_paths = set()
                for db_config in self.config['databases'].values():
                    jar_path = db_config.get('jar_path')
                    if jar_path:
                        # Handle both single JAR and multiple JARs
                        if isinstance(jar_path, list):
                            jar_paths.update(jar_path)
                        else:
                            jar_paths.add(jar_path)
                
                DatabaseConnector._jar_paths = jar_paths
                
                if jar_paths:
                    # Start JVM with all JAR files
                    classpath = os.pathsep.join(jar_paths)
                    try:
                        if not jpype.isJVMStarted():
                            jpype.startJVM(jpype.getDefaultJVMPath(), f"-Djava.class.path={classpath}", 
                                         convertStrings=False)
                            DatabaseConnector._jvm_started = True
                            print(f"✓ JVM started with {len(jar_paths)} JAR file(s)")
                    except Exception as e:
                        print(f"Warning: Could not start JVM explicitly: {e}")
                        # JayDeBeApi will start its own JVM if needed
                        DatabaseConnector._jvm_started = True

    def get_connection(self, db_alias: str) -> Any:
        """Get or create a database connection (thread-safe)."""
        with self.connection_lock:
            if db_alias not in self.connections:
                if db_alias not in self.config['databases']:
                    raise ValueError(f"Database alias '{db_alias}' not found in configuration")
                
                db_config = self.config['databases'][db_alias]
                
                try:
                    # Use jaydebeapi.connect with the shared JVM
                    conn = jaydebeapi.connect(
                        jclassname=db_config['driver'],
                        url=db_config['url'],
                        driver_args=[db_config['username'], db_config['password']],
                        jars=db_config['jar_path']
                    )
                    self.connections[db_alias] = conn
                except Exception as e:
                    raise ConnectionError(f"Failed to connect to database {db_alias}: {str(e)}")
            
            return self.connections[db_alias]

    def close_all(self) -> None:
        """Close all database connections."""
        for conn in self.connections.values():
            try:
                conn.close()
            except:
                pass
        self.connections.clear()

    def __del__(self):
        self.close_all()


class ReportGenerator:
    def __init__(self, config_path: str = 'config.json'):
        """Initialize the report generator with configuration."""
        self.db_connector = DatabaseConnector(config_path)
        self.config_path = config_path
        self.write_lock = threading.Lock()

    def generate_report(self, query_name: str = None, max_workers: int = 5) -> str:
        """Generate a single Excel file with multiple worksheets.
        
        Args:
            query_name: If specified, only generate this query. Otherwise, generate all queries.
            max_workers: Maximum number of parallel workers for group queries (default: 5)
            
        Returns:
            Path to the generated Excel file.
        """
        with open(self.config_path, 'r') as f:
            config = json.load(f)
        
        queries = config.get('queries', [])
        database_groups = config.get('database_groups', {})
        output_file = config.get('output_file', 'reports/output.xlsx')
        
        if query_name:
            queries = [q for q in queries if q['name'] == query_name]
            if not queries:
                raise ValueError(f"Query '{query_name}' not found in configuration")
        
        # Create output directory
        output_dir = os.path.dirname(os.path.abspath(output_file))
        if output_dir:
            os.makedirs(output_dir, exist_ok=True)
        
        # Create workbook
        wb = Workbook()
        wb.remove(wb.active)  # Remove default sheet
        
        # Track worksheet positions
        worksheet_positions = {}
        
        for query in queries:
            try:
                sql = query['sql']
                database_spec = query['database']
                worksheet_name = query.get('worksheet', query['name'])
                start_row = query.get('start_row', 0)
                start_col = query.get('start_col', 0)
                write_strategy = query.get('write_strategy', 'row')
                
                # Ensure worksheet exists
                if worksheet_name not in wb.sheetnames:
                    wb.create_sheet(worksheet_name)
                    worksheet_positions[worksheet_name] = {'row': start_row, 'col': start_col}
                
                # Resolve database specification and check if it's a group
                db_list, is_group = self._resolve_database_spec(database_spec, database_groups)
                
                if is_group and len(db_list) > 1:
                    # Run in parallel for database groups
                    print(f"Running '{query['name']}' in parallel on {len(db_list)} databases...")
                    self._process_query_parallel(
                        wb=wb,
                        db_list=db_list,
                        query=sql,
                        query_name=query['name'],
                        worksheet_name=worksheet_name,
                        worksheet_positions=worksheet_positions,
                        write_strategy=write_strategy,
                        max_workers=max_workers
                    )
                else:
                    # Run sequentially for single database or explicit lists
                    for db_alias in db_list:
                        try:
                            self._process_single_database(
                                wb=wb,
                                db_alias=db_alias,
                                query=sql,
                                query_name=query['name'],
                                worksheet_name=worksheet_name,
                                worksheet_positions=worksheet_positions,
                                write_strategy=write_strategy
                            )
                        except Exception as e:
                            print(f"✗ Error processing '{query['name']}' for {db_alias}: {str(e)}")
                        
            except Exception as e:
                print(f"✗ Error processing query '{query.get('name', 'unknown')}': {str(e)}")
        
        # Save workbook
        wb.save(output_file)
        output_path = os.path.abspath(output_file)
        print(f"\n✓ Report saved: {output_path}")
        
        return output_path

    def _resolve_database_spec(self, database_spec, database_groups: Dict) -> Tuple[List[str], bool]:
        """Resolve database specification to a list of database aliases.
        
        Args:
            database_spec: Can be a string (single db or group name) or a list of db aliases
            database_groups: Dictionary of named database groups
            
        Returns:
            Tuple of (list of database aliases, is_group flag)
            is_group is True if the spec references a database group
        """
        if isinstance(database_spec, list):
            # It's already a list of database aliases (not a group)
            return database_spec, False
        elif isinstance(database_spec, str):
            # Check if it's a group name
            if database_spec in database_groups:
                return database_groups[database_spec], True
            else:
                # It's a single database alias
                return [database_spec], False
        else:
            raise ValueError(f"Invalid database specification: {database_spec}")

    def _process_query_parallel(self, wb, db_list: List[str], query: str, query_name: str,
                                worksheet_name: str, worksheet_positions: Dict, 
                                write_strategy: str, max_workers: int) -> None:
        """Process query in parallel for multiple databases.
        
        Args:
            wb: Workbook object
            db_list: List of database aliases to process
            query: SQL query to execute
            query_name: Name of the query for logging
            worksheet_name: Name of the worksheet
            worksheet_positions: Dictionary tracking current positions in worksheets
            write_strategy: 'row' or 'column'
            max_workers: Maximum number of parallel workers
        """
        results = []
        
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            # Submit all tasks
            future_to_db = {}
            for db_alias in db_list:
                future = executor.submit(
                    self._fetch_data,
                    db_alias=db_alias,
                    query=query
                )
                future_to_db[future] = db_alias
            
            # Collect results
            for future in as_completed(future_to_db):
                db_alias = future_to_db[future]
                try:
                    df = future.result()
                    results.append((db_alias, df))
                    print(f"✓ Fetched data from {db_alias} for '{query_name}'")
                except Exception as e:
                    print(f"✗ Error fetching from {db_alias}: {str(e)}")
        
        # Write results to worksheet sequentially (in order of database list)
        ws = wb[worksheet_name]
        for db_alias in db_list:
            # Find the result for this database
            df = next((df for db, df in results if db == db_alias), None)
            if df is not None:
                self._write_dataframe_to_worksheet(
                    ws=ws,
                    df=df,
                    worksheet_positions=worksheet_positions,
                    worksheet_name=worksheet_name,
                    write_strategy=write_strategy,
                    db_alias=db_alias
                )

    def _process_single_database(self, wb, db_alias: str, query: str, query_name: str,
                                 worksheet_name: str, worksheet_positions: Dict, 
                                 write_strategy: str) -> None:
        """Process query for a single database.
        
        Args:
            wb: Workbook object
            db_alias: Database alias
            query: SQL query to execute
            query_name: Name of the query for logging
            worksheet_name: Name of the worksheet
            worksheet_positions: Dictionary tracking current positions in worksheets
            write_strategy: 'row' or 'column'
        """
        try:
            df = self._fetch_data(db_alias, query)
            ws = wb[worksheet_name]
            self._write_dataframe_to_worksheet(
                ws=ws,
                df=df,
                worksheet_positions=worksheet_positions,
                worksheet_name=worksheet_name,
                write_strategy=write_strategy,
                db_alias=db_alias
            )
            print(f"✓ Processed {db_alias} for '{query_name}'")
        except Exception as e:
            raise Exception(f"Error processing {db_alias}: {str(e)}")

    def _fetch_data(self, db_alias: str, query: str) -> pd.DataFrame:
        """Fetch data from database and return as DataFrame.
        
        Args:
            db_alias: Database alias
            query: SQL query to execute
            
        Returns:
            DataFrame with query results
        """
        conn = self.db_connector.get_connection(db_alias)
        
        with conn.cursor() as cursor:
            cursor.execute(query)
            columns = [desc[0] for desc in cursor.description]
            data = cursor.fetchall()
        
        return pd.DataFrame(data, columns=columns)

    def _write_dataframe_to_worksheet(self, ws, df: pd.DataFrame, worksheet_positions: Dict,
                                     worksheet_name: str, write_strategy: str, db_alias: str) -> None:
        """Write DataFrame to worksheet at the current position.
        
        Args:
            ws: Worksheet object
            df: DataFrame to write
            worksheet_positions: Dictionary tracking current positions
            worksheet_name: Name of the worksheet
            write_strategy: 'row' or 'column'
            db_alias: Database alias (for logging)
        """
        with self.write_lock:
            current_row = worksheet_positions[worksheet_name]['row']
            current_col = worksheet_positions[worksheet_name]['col']
            
            if write_strategy == 'row':
                # Write data row by row (append rows)
                for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True)):
                    for c_idx, value in enumerate(row):
                        ws.cell(row=current_row + r_idx + 1, column=current_col + c_idx + 1, value=value)
                
                # Update position: move to next row after this data
                worksheet_positions[worksheet_name]['row'] = current_row + len(df) + 1  # +1 for header
                
            elif write_strategy == 'column':
                # Write data column by column (append columns)
                # Write headers in first row
                for c_idx, col_name in enumerate(df.columns):
                    ws.cell(row=current_row + 1, column=current_col + c_idx + 1, value=col_name)
                
                # Write data
                for r_idx, row in enumerate(df.values):
                    for c_idx, value in enumerate(row):
                        ws.cell(row=current_row + r_idx + 2, column=current_col + c_idx + 1, value=value)
                
                # Update position: move to next column after this data
                worksheet_positions[worksheet_name]['col'] = current_col + len(df.columns)


def main():
    """Main function to run the report generator."""
    import argparse
    
    parser = argparse.ArgumentParser(description='Generate reports from SQL queries')
    parser.add_argument('--query', type=str, help='Name of specific query to generate (default: all)')
    parser.add_argument('--config', type=str, default='config.json', 
                       help='Path to configuration file (default: config.json)')
    parser.add_argument('--workers', type=int, default=5,
                       help='Maximum number of parallel workers for group queries (default: 5)')
    
    args = parser.parse_args()
    
    try:
        generator = ReportGenerator(args.config)
        output_file = generator.generate_report(args.query, max_workers=args.workers)
        print(f"\n✓ Successfully generated report: {output_file}")
                
    except Exception as e:
        print(f"Error: {str(e)}")
        return 1
    
    return 0


if __name__ == "__main__":
    import sys
    sys.exit(main())
