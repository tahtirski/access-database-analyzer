"""
Access Database Analyzer
Reads Microsoft Access .mdb and .accdb files and generates comprehensive documentation
of all components including tables, queries, forms, VB scripts, relationships, etc.
"""

import sys
import os
import argparse
from pathlib import Path
from analyzer import AccessDatabaseAnalyzer
from document_generator import DocumentGenerator


def main():
    parser = argparse.ArgumentParser(
        description='Analyze Access Database and generate documentation',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python main.py -db "C:\\Users\\YourName\\Documents\\database.accdb"
  python main.py -db "C:\\database.mdb" -o "database_report.docx"
  python main.py -db "C:\\database.accdb" -o "report.docx" -format docx
        """
    )
    
    parser.add_argument(
        '-db', '--database',
        required=True,
        type=str,
        help='Path to the Access database file (.mdb or .accdb)'
    )
    
    parser.add_argument(
        '-o', '--output',
        type=str,
        default='database_documentation.docx',
        help='Output document file path (default: database_documentation.docx)'
    )
    
    parser.add_argument(
        '-format', '--format',
        choices=['docx', 'html'],
        default='docx',
        help='Output format (default: docx)'
    )
    
    parser.add_argument(
        '-v', '--verbose',
        action='store_true',
        help='Enable verbose output'
    )
    
    args = parser.parse_args()
    
    # Validate database file
    db_path = Path(args.database)
    if not db_path.exists():
        print(f"Error: Database file not found: {args.database}")
        sys.exit(1)
    
    if db_path.suffix.lower() not in ['.mdb', '.accdb']:
        print("Error: File must be an Access database (.mdb or .accdb)")
        sys.exit(1)
    
    print(f"Analyzing Access Database: {db_path.name}")
    print("-" * 60)
    
    try:
        # Analyze the database
        analyzer = AccessDatabaseAnalyzer(str(db_path), verbose=args.verbose)
        analysis_results = analyzer.analyze()
        
        if args.verbose:
            print("\nAnalysis Results Summary:")
            print(f"  Tables: {len(analysis_results.get('tables', []))}")
            print(f"  Queries: {len(analysis_results.get('queries', []))}")
            print(f"  Forms: {len(analysis_results.get('forms', []))}")
            print(f"  Reports: {len(analysis_results.get('reports', []))}")
            print(f"  Modules: {len(analysis_results.get('modules', []))}")
            print(f"  Relationships: {len(analysis_results.get('relationships', []))}")
        
        # Generate documentation
        print(f"\nGenerating {args.format.upper()} documentation...")
        generator = DocumentGenerator(analysis_results)
        
        if args.format == 'docx':
            generator.generate_docx(args.output)
        else:
            generator.generate_html(args.output)
        
        print(f"✓ Documentation generated successfully!")
        print(f"Output file: {args.output}")
        
    except Exception as e:
        print(f"Error during analysis: {str(e)}")
        if args.verbose:
            import traceback
            traceback.print_exc()
        sys.exit(1)


if __name__ == '__main__':
    main()
