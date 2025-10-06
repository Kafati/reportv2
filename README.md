# SQL Report Generator

A Python-based report generator that executes SQL queries using JayDeBeApi and exports results to a **single Excel file** with multiple worksheets. Supports parallel execution across multiple databases with intelligent data placement strategies.

## Table of Contents

- [Features](#features)
- [Quick Start](#quick-start)
- [Installation](#installation)
- [Configuration](#configuration)
- [Usage](#usage)
- [Write Strategies](#write-strategies)
- [Parallel Execution](#parallel-execution)
- [JVM Management](#jvm-management)
- [Examples](#examples)
- [Troubleshooting](#troubleshooting)

## Features

- ✅ **Single Excel file output** with multiple worksheets
- ✅ **Parallel execution** for database groups using ThreadPoolExecutor
- ✅ **Shared JVM** across all threads - efficient JDBC connection management
- ✅ **Flexible write strategies**: Row-wise or column-wise data appending
- ✅ **Automatic position tracking** within worksheets
- ✅ **Thread-safe** Excel writing and database connections
- ✅ Support for multiple database types (PostgreSQL, MySQL, Oracle, etc.)
- ✅ Configurable worker count for parallel execution

## Quick Start

1. **Install dependencies**:
```bash
pip install -r requirements.txt
```

2. **Download JDBC driver** for your database

3. **Create config.json**:
```json
{
  "database_groups": {
    "all_dbs": ["db1", "db2", "db3"]
  },
  "databases": {
    "db1": {
      "driver": "org.postgresql.Driver",
      "url": "jdbc:postgresql://localhost:5432/db1",
      "jar_path": "/path/to/postgresql.jar",
      "username": "user",
      "password": "pass"
    }
  },
  "output_file": "reports/my_report.xlsx",
  "queries": [
    {
      "name": "users",
      "sql": "SELECT * FROM users",
      "database": "all_dbs",
      "worksheet": "Users",
      "start_row": 0,
      "start_col": 0,
      "write_strategy": "row"
    }
  ]
}
```

4. **Run**:
```bash
python report_generator.py
```

## Installation

### Prerequisites

- Python 3.7+
- Java Runtime Environment (JRE) - Required for JDBC
- JDBC driver for your database

### Install Python Packages

```bash
pip install -r requirements.txt
```

**Dependencies**:
- `jaydebeapi==1.2.3` - JDBC connectivity
- `JPype1==1.4.1` - JVM management
- `pandas==2.0.3` - Data manipulation
- `openpyxl==3.1.2` - Excel file writing

### Download JDBC Drivers

- **PostgreSQL**: [Download](https://jdbc.postgresql.org/download/)
- **MySQL**: [Download](https://dev.mysql.com/downloads/connector/j/)
- **Oracle**: [Download](https://www.oracle.com/database/technologies/appdev/jdbc-downloads.html)

## Configuration

Edit the `config.json` file to configure your database connections and reports:

### Configuration Structure

```json
{
  "database_groups": {
    "all_reportdbs": ["reportdb", "reportdb1", "reportdb2", "..."],
    "odd_reportdbs": ["reportdb1", "reportdb3", "reportdb5"],
    "even_reportdbs": ["reportdb", "reportdb2", "reportdb4"]
  },
  "databases": {
    "reportdb": {
      "driver": "org.postgresql.Driver",
      "url": "jdbc:postgresql://localhost:5432/reportdb",
      "jar_path": "/path/to/postgresql-jdbc.jar",
      "username": "username",
      "password": "your_password"
    }
  },
  "output_file": "reports/consolidated_report.xlsx",
  "queries": [
    {
      "name": "user_report",
      "sql": "SELECT * FROM users WHERE created_at >= CURRENT_DATE - INTERVAL '30 days'",
      "database": "all_reportdbs",
      "worksheet": "Users",
      "start_row": 0,
      "start_col": 0,
      "write_strategy": "row"
    },
    {
      "name": "sales_report",
      "sql": "SELECT * FROM sales WHERE sale_date >= '2024-01-01'",
      "database": ["reportdb", "reportdb3", "reportdb5"],
      "worksheet": "Sales",
      "start_row": 0,
      "start_col": 0,
      "write_strategy": "column"
    },
    {
      "name": "single_db_report",
      "sql": "SELECT * FROM transactions WHERE amount > 1000",
      "database": "reportdb",
      "worksheet": "Transactions",
      "start_row": 0,
      "start_col": 0,
      "write_strategy": "row"
    }
  ]
}
```

### Configuration Options

| Field | Type | Description |
|-------|------|-------------|
| `database_groups` | Object | Define reusable groups of databases |
| `databases` | Object | Database connection configurations |
| `output_file` | String | Path to output Excel file |
| `max_workers` | Number | Max parallel workers (optional, default: 5) |
| `queries` | Array | List of queries to execute |

### Query Configuration

| Field | Type | Description |
|-------|------|-------------|
| `name` | String | Query identifier |
| `sql` | String | SQL query to execute |
| `database` | String/Array | Database specification (see below) |
| `worksheet` | String | Target worksheet name |
| `start_row` | Number | Starting row (0-indexed) |
| `start_col` | Number | Starting column (0-indexed) |
| `write_strategy` | String | `"row"` or `"column"` |

### Database Specification

| Type | Example | Execution | Use Case |
|------|---------|-----------|----------|
| **Group** (string) | `"all_dbs"` | **Parallel** | Fast execution across many databases |
| **List** (array) | `["db1", "db2"]` | **Sequential** | Controlled execution order |
| **Single** (string) | `"db1"` | Single | One database only |

## Usage

### Basic Commands

```bash
# Generate all reports
python report_generator.py

# Generate specific query
python report_generator.py --query user_report

# Use custom config file
python report_generator.py --config production_config.json

# Control parallel workers (default: 5)
python report_generator.py --workers 10

# Combine options
python report_generator.py --query sales_report --workers 3 --config custom.json
```

### Command-Line Arguments

| Argument | Description | Default |
|----------|-------------|---------|
| `--query` | Name of specific query to run | All queries |
| `--config` | Path to configuration file | `config.json` |
| `--workers` | Max parallel workers for groups | `5` |

## Write Strategies

### Row Strategy (`"write_strategy": "row"`)

Appends data **vertically** (one database after another):

```
     A          B
1  user_id    name
2  101        Alice    ← DB1
3  102        Bob      ← DB1
4  user_id    name
5  201        Carol    ← DB2
6  202        David    ← DB2
7  user_id    name
8  301        Eve      ← DB3
```

**Use Cases**:
- Consolidating similar data from multiple sources
- Creating unified lists
- Historical data aggregation

### Column Strategy (`"write_strategy": "column"`)

Appends data **horizontally** (side by side):

```
     A          B        C          D        E          F
1  user_id    name     user_id    name     user_id    name
2  101        Alice    201        Carol    301        Eve
3  102        Bob      202        David    302        Frank
   ^-- DB1 --^         ^-- DB2 --^         ^-- DB3 --^
```

**Use Cases**:
- Comparing metrics across databases
- Side-by-side analysis
- Dashboard-style reports

### Position Tracking

The system automatically tracks positions:

**Row Strategy**:
- Initial: `row=0, col=0`
- After DB1 (10 rows + header): `row=11, col=0`
- After DB2 (5 rows + header): `row=17, col=0`

**Column Strategy**:
- Initial: `row=0, col=0`
- After DB1 (3 columns): `row=0, col=3`
- After DB2 (3 columns): `row=0, col=6`

## Parallel Execution

### How It Works

**Database Groups** run in **parallel**:

```python
# Configuration
"database": "all_dbs"  # Group of 11 databases

# Execution
1. JVM started (shared across all threads)
2. ThreadPoolExecutor spawns 5 workers
3. Each worker fetches data in parallel
4. Results written sequentially to maintain order
```

**Timeline** (11 databases, 5 workers, 10s per query):

```
Time 0s:   JVM started
Time 0s:   Workers 1-5 start queries on DB1-DB5 (parallel)
Time 10s:  Workers 1-5 complete, start DB6-DB10 (parallel)
Time 20s:  Worker 1 completes, starts DB11
Time 30s:  All complete
Total: ~30 seconds (vs 110 seconds sequential)
```

### Performance Comparison

| Scenario | Time | Notes |
|----------|------|-------|
| Sequential (11 DBs) | 110s | One at a time |
| Parallel (5 workers) | 30s | 3.7x faster |
| Parallel (11 workers) | 10s | 11x faster |

### Controlling Parallelism

```bash
# Conservative (fewer resources)
python report_generator.py --workers 2

# Balanced (default)
python report_generator.py --workers 5

# Aggressive (maximum speed)
python report_generator.py --workers 10
```

**Guidelines**:
- **2-3 workers**: Shared database servers, limited resources
- **5 workers**: Default, balanced performance
- **10+ workers**: Independent databases, powerful systems

## JVM Management

### Shared JVM Architecture

The system uses a **single shared JVM** for all JDBC connections:

```
Shared JVM
┌─────────────────────────────────────────┐
│  Thread 1 → Connection 1 → Query DB1    │ ← Parallel
│  Thread 2 → Connection 2 → Query DB2    │ ← Parallel
│  Thread 3 → Connection 3 → Query DB3    │ ← Parallel
│  Thread 4 → Connection 4 → Query DB4    │ ← Parallel
│  Thread 5 → Connection 5 → Query DB5    │ ← Parallel
└─────────────────────────────────────────┘
```

### Benefits

- ✅ **No "JVM already started" errors**
- ✅ **Efficient resource usage** - one JVM for all threads
- ✅ **True parallel execution** - queries run simultaneously
- ✅ **Thread-safe** - locks prevent conflicts

### JAR File Configuration

**Single JAR**:
```json
{
  "jar_path": "/path/to/postgresql.jar"
}
```

**Multiple JARs**:
```json
{
  "jar_path": [
    "/path/to/ojdbc8.jar",
    "/path/to/orai18n.jar"
  ]
}
```

All JAR files are automatically loaded into the shared JVM at startup.

## Examples

### Example 1: Consolidate User Data

Combine users from all databases into one list:

```json
{
  "name": "all_users",
  "sql": "SELECT user_id, username, email FROM users",
  "database": "all_reportdbs",
  "worksheet": "Users",
  "start_row": 0,
  "start_col": 0,
  "write_strategy": "row"
}
```

**Output**: Single "Users" worksheet with all users stacked vertically.

### Example 2: Compare Sales Across Regions

Side-by-side sales comparison:

```json
{
  "name": "regional_sales",
  "sql": "SELECT product, SUM(amount) as total FROM sales GROUP BY product",
  "database": ["us_db", "eu_db", "asia_db"],
  "worksheet": "Sales",
  "start_row": 0,
  "start_col": 0,
  "write_strategy": "column"
}
```

**Output**: Sales data from each region in adjacent columns.

### Example 3: Dashboard with Multiple Queries

```json
{
  "output_file": "reports/dashboard.xlsx",
  "queries": [
    {
      "name": "summary",
      "sql": "SELECT 'Total Users' as metric, COUNT(*) as value FROM users",
      "database": "main_db",
      "worksheet": "Overview",
      "start_row": 0,
      "start_col": 0,
      "write_strategy": "row"
    },
    {
      "name": "regional_comparison",
      "sql": "SELECT region, COUNT(*) FROM users GROUP BY region",
      "database": "all_dbs",
      "worksheet": "Regions",
      "start_row": 0,
      "start_col": 0,
      "write_strategy": "column"
    }
  ]
}
```

**Output**: Single Excel file with "Overview" and "Regions" worksheets.

## Troubleshooting

### Issue: Connection Timeout

**Symptom**: Queries timing out in parallel execution

**Solution**:
```bash
# Reduce parallel workers
python report_generator.py --workers 3
```

### Issue: JAR File Not Found

**Symptom**: `FileNotFoundError` or `ClassNotFoundException`

**Solution**:
- Use absolute paths: `"jar_path": "C:/jdbc-drivers/postgresql.jar"`
- Verify file exists
- Check file permissions

### Issue: Out of Memory

**Symptom**: Python process crashes or slows down

**Solution**:
- Reduce worker count
- Process fewer databases at once
- Limit query result size with `LIMIT` clause

### Issue: Excel File Locked

**Symptom**: Cannot save Excel file

**Solution**:
- Close Excel if file is open
- Check file permissions
- Ensure output directory exists

### Issue: Slow Performance

**Symptom**: Queries take longer than expected

**Solutions**:
1. Increase workers: `--workers 10`
2. Optimize SQL queries (add indexes, use WHERE clauses)
3. Check database server load
4. Verify network connectivity

## Output Structure

The generator creates a **single Excel file**:

```
consolidated_report.xlsx
├── Users (worksheet)
│   └── Data from all databases (row strategy)
├── Sales (worksheet)
│   └── Data from specific databases (column strategy)
└── Summary (worksheet)
    └── Data from single database
```

## Best Practices

1. **Test with one database first**:
   ```bash
   python report_generator.py --query test --workers 1
   ```

2. **Use database groups for parallel execution**:
   ```json
   "database": "all_dbs"  // Parallel
   ```

3. **Use explicit lists for controlled execution**:
   ```json
   "database": ["db1", "db2"]  // Sequential
   ```

4. **Choose appropriate write strategy**:
   - Row: For consolidation
   - Column: For comparison

5. **Monitor resource usage** and adjust workers accordingly

6. **Use absolute paths** for JAR files

7. **Organize output** in subdirectories:
   ```json
   "output_file": "reports/monthly/january_2024.xlsx"
   ```

## License

MIT
