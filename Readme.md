# Enhanced Excel to SQL Generator

A comprehensive Windows Forms application that converts Excel data to SQL INSERT statements with advanced database connectivity, lookup queries, and column mapping capabilities.

## Features

### Core Functionality
- **Excel File Processing**: Support for .xlsx and .xls files with worksheet selection
- **Multiple Database Support**: PostgreSQL, MySQL, SQL Server, Oracle
- **Advanced Column Mapping**: 6 different mapping types including lookup queries
- **Database Schema Loading**: Connect to existing databases and load table structures
- **Large File Handling**: Automatic file splitting (250 records per file)
- **Output Management**: Configurable output directories with user-friendly file organization

### Advanced Column Mapping Types
1. **Direct Mapping**: Excel column → Database column
2. **Static Value**: Fixed values (`NOW()`, `true`, `'default'`)
3. **Lookup Query**: Subqueries for foreign key relationships
   ```sql
   (SELECT id FROM districts WHERE code = 'ExcelValue')
   ```
4. **Auto Increment**: Database-managed sequential columns
5. **Formula**: Custom expressions with Excel column references
6. **Excel Lookup**: Excel columns used in WHERE conditions

## Technology Stack

### Frontend
- **Windows Forms (.NET Framework 4.8+)**
  - Modern tabbed interface design
  - DataGridView for advanced configuration
  - Responsive UI with progress indicators

### Backend Libraries
- **ClosedXML (0.102.1)**: Excel file reading and manipulation
- **System.Configuration.ConfigurationManager**: App.config management
- **System.Data.SqlClient**: SQL Server connectivity
- **Npgsql (6.0.0)**: PostgreSQL connectivity
- **MySql.Data (8.0.33)**: MySQL connectivity

### Data Processing
- **StringBuilder**: Efficient SQL generation
- **LINQ**: Data transformation and filtering
- **Generic Collections**: Type-safe data structures

## Installation & Setup

### Prerequisites
- .NET Framework 4.8 or higher
- Visual Studio 2019+ (for development)
- Database access (PostgreSQL/MySQL/SQL Server)

### Required NuGet Packages
```xml
<PackageReference Include="ClosedXML" Version="0.102.1" />
<PackageReference Include="Npgsql" Version="6.0.0" />
<PackageReference Include="MySql.Data" Version="8.0.33" />
<PackageReference Include="System.Data.SqlClient" Version="4.8.5" />
<PackageReference Include="System.Configuration.ConfigurationManager" Version="6.0.0" />
```

### Configuration
1. **Add app.config** to your project root:
```xml
<?xml version="1.0" encoding="utf-8"?>
<configuration>
  <connectionStrings>
    <!-- PostgreSQL Example -->
    <add name="PostgreSQL_Local" 
         connectionString="Host=localhost;Database=your_db;Username=user;Password=pass;Port=5432;" />
    
    <!-- SQL Server Example -->
    <add name="SqlServer_Local" 
         connectionString="Server=localhost;Database=your_db;Integrated Security=true;" />
  </connectionStrings>
  
  <appSettings>
    <add key="PostgreSQL_Local_DatabaseType" value="PostgreSQL" />
    <add key="SqlServer_Local_DatabaseType" value="SqlServer" />
    <add key="OutputDirectory" value="C:\GeneratedSQL" />
  </appSettings>
</configuration>
```

## How to Use

### Step 1: Database Connection
1. Launch the application
2. Go to **Database Connection** section
3. Select a connection string from dropdown
4. Click **Test Connection** to verify connectivity
5. Optionally load existing table schema using **Load from DB**

### Step 2: Excel File Selection
1. Click **Browse** to select your Excel file
2. Click **Select Sheet** to choose the worksheet
3. Preview loaded column headers

### Step 3: Column Mapping Configuration
Choose one of these approaches:

#### Option A: Auto Mapping
- Click **Auto Map** for simple direct column mapping
- Best for straightforward data imports

#### Option B: Template-Based Setup
- Click **Configure Advanced Mapping**
- Choose from preset templates:
  - **Districts/Blocks Template**: For administrative data with lookup relationships
  - **User Management Template**: For user account imports
  - **Product Catalog Template**: For inventory data

#### Option C: Manual Configuration
- Click **Configure Advanced Mapping**
- Add individual column mappings
- Configure lookup queries for foreign key relationships

### Step 4: Generate SQL Scripts
1. Set output directory (default: Documents\ExcelToSQL)
2. Click **Generate SQL Scripts**
3. Monitor progress in the status bar
4. Files are automatically created and split if needed

## Example Use Cases

### Case 1: Administrative Data Import
**Scenario**: Import blocks/talukas with district relationships

**Excel Structure**:
| name | district_code | code |
|------|---------------|------|
| अक्कलकुवा | 497 | 3950 |

**Generated SQL**:
```sql
INSERT INTO public.blocks (id, name, district_id, created_at, updated_at, is_active, code)
VALUES
(DEFAULT, 'अक्कलकुवा', (SELECT id FROM public.districts WHERE code = '497'), NOW(), NOW(), true, '3950');
```

### Case 2: User Data Import
**Excel Structure**:
| username | email | full_name |
|----------|--------|-----------|
| john.doe | john@example.com | John Doe |

**Generated SQL**:
```sql
INSERT INTO users (id, username, email, full_name, created_at, is_active)
VALUES
(DEFAULT, 'john.doe', 'john@example.com', 'John Doe', NOW(), true);
```

## File Output

### Generated Files
- **Single file**: `{TableName}_insert_script.sql`
- **Multiple files**: `{TableName}_insert_script_part1.sql`, `part2.sql`, etc.
- **Location**: User-specified directory or `Documents\ExcelToSQL\`

### File Structure
```sql
-- SQL Script for public.blocks
-- Generated on: 2024-01-15 10:30:45
-- Database Type: PostgreSQL
-- Records: 1 to 250

-- Table Structure:
/*
CREATE TABLE IF NOT EXISTS public.blocks (
    "id" SERIAL NOT NULL,
    "name" TEXT NULL,
    "district_id" INTEGER NULL,
    -- ... more columns
);
*/

INSERT INTO public.blocks (id, name, district_id, created_at, updated_at, is_active, code) VALUES
(DEFAULT, 'Block 1', (SELECT id FROM public.districts WHERE code = '497'), NOW(), NOW(), true, '3950'),
(DEFAULT, 'Block 2', (SELECT id FROM public.districts WHERE code = '497'), NOW(), NOW(), true, '3951');
-- ... more records
```

## Enhancement Opportunities

### Immediate Improvements
1. **Data Validation**
   - Pre-import data validation rules
   - Excel data type detection and warnings
   - Foreign key constraint validation

2. **Advanced Mapping Features**
   - Conditional mappings based on Excel cell values
   - Data transformation functions (UPPER, LOWER, TRIM)
   - Multi-column concatenation support

3. **User Experience**
   - Drag-and-drop file selection
   - Column mapping preview with sample data
   - Undo/redo functionality in mapping configuration

### Medium-term Enhancements
1. **Database Integration**
   - Direct database import (bypass file generation)
   - Transaction support with rollback capability
   - Batch processing with commit intervals

2. **Template System**
   - Save/load custom mapping templates
   - Import/export template configurations
   - Community template sharing

3. **Data Processing**
   - Excel formula evaluation
   - Pivot table data extraction
   - Multiple worksheet processing

### Long-term Vision
1. **Web Application**
   - Browser-based interface
   - Multi-user support with role-based access
   - Cloud storage integration

2. **API Development**
   - RESTful API for programmatic access
   - Webhook support for automated processing
   - Integration with ETL pipelines

3. **Advanced Analytics**
   - Data quality reporting
   - Import success/failure analytics
   - Performance optimization recommendations

## Troubleshooting

### Common Issues

#### Connection Problems
- Verify database server is running
- Check firewall settings
- Validate connection string format
- Ensure proper authentication

#### Excel File Issues
- Ensure file is not password protected
- Close Excel before processing
- Verify file format (.xlsx/.xls)
- Check for merged cells in header row

#### Mapping Configuration
- Validate lookup table exists
- Ensure lookup columns have proper data types
- Check for circular dependencies in lookups
- Verify Excel column names match exactly

### Performance Tips
- Use auto-increment for primary keys
- Minimize lookup queries where possible
- Split large files (>10,000 records) manually
- Use indexes on lookup table columns

## Contributing

### Development Setup
1. Clone the repository
2. Install required NuGet packages
3. Configure test databases
4. Add sample Excel files for testing

### Coding Standards
- Follow C# naming conventions
- Use meaningful variable names
- Add XML documentation for public methods
- Implement proper error handling

### Testing
- Unit tests for core logic
- Integration tests for database connectivity
- UI automation tests for critical workflows
- Performance tests with large datasets

## License

This project is provided as-is for educational and commercial use. Please ensure compliance with third-party library licenses (ClosedXML, database connectors).

## Support

For issues, feature requests, or contributions:
1. Review existing documentation
2. Check troubleshooting section
3. Create detailed issue reports with sample data
4. Provide database and Excel file specifications

---

**Version**: 2.0  
**Last Updated**: January 2024  
**Compatibility**: .NET Framework 4.8+, Windows 10/11