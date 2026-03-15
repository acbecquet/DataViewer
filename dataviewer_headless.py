"""
DataViewer Headless CLI
Runs DataViewer's report generation without GUI/Tkinter dependency
Developed by VapeBot | Based on Charlie Becquet's DataViewer
"""

import sys
import os
import argparse
from pathlib import Path
from datetime import datetime

# Add current directory to path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pandas as pd
import matplotlib
matplotlib.use('Agg')  # Non-interactive backend
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# Import processing modules
try:
    from processing import (
        process_legacy_test,
        extract_samples_from_old_file,
        aggregate_sheet_metrics,
    )
except ImportError as e:
    print(f"[WARNING] Could not import some processing modules: {e}")
    print("Continuing with basic report generation...")
    process_legacy_test = None
    extract_samples_from_old_file = None

class HeadlessDataViewer:
    def __init__(self, excel_file: str, output_dir: str = None):
        """
        Initialize headless DataViewer
        
        Args:
            excel_file: Path to Excel file to process
            output_dir: Output directory for reports (default: ~/Documents/vape_data/reports)
        """
        self.excel_file = Path(excel_file)
        
        if not self.excel_file.exists():
            raise FileNotFoundError(f"Excel file not found: {excel_file}")
        
        if output_dir is None:
            output_dir = Path.home() / "Documents" / "vape_data" / "reports"
        
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(parents=True, exist_ok=True)
        
        self.pptx_dir = self.output_dir / "presentations"
        self.lab_dir = self.output_dir / "lab"
        self.pptx_dir.mkdir(parents=True, exist_ok=True)
        self.lab_dir.mkdir(parents=True, exist_ok=True)
        
        self.df = None
        self.sheets = {}
        print(f"[OK] Initialized DataViewer for: {self.excel_file.name}")
    
    def load_excel(self):
        """Load Excel file"""
        try:
            print(f"Loading Excel file...")
            self.df = pd.read_excel(self.excel_file)
            print(f"[OK] Loaded {len(self.df)} rows, {len(self.df.columns)} columns")
            return True
        except Exception as e:
            print(f"[ERROR] Failed to load Excel: {e}")
            return False
    
    def get_column_summary(self):
        """Get summary of columns and data types"""
        summary = {
            "total_columns": len(self.df.columns),
            "total_rows": len(self.df),
            "columns": list(self.df.columns),
            "dtypes": self.df.dtypes.to_dict(),
            "numeric_columns": list(self.df.select_dtypes(include=['number']).columns),
        }
        return summary
    
    def create_pptx_report(self, title: str = None, include_plots: bool = True):
        """
        Create PowerPoint report from Excel data
        
        Args:
            title: Custom title for report
            include_plots: Whether to generate plots
        
        Returns:
            Path to generated PowerPoint
        """
        if self.df is None:
            self.load_excel()
        
        if title is None:
            title = f"DataViewer Report - {self.excel_file.stem}"
        
        print(f"\nGenerating PowerPoint report...")
        
        try:
            prs = Presentation()
            prs.slide_width = Inches(10)
            prs.slide_height = Inches(7.5)
            
            # Slide 1: Title
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(2))
            title_frame = title_box.text_frame
            title_frame.word_wrap = True
            title_frame.text = title
            title_para = title_frame.paragraphs[0]
            title_para.font.size = Pt(54)
            title_para.font.bold = True
            title_para.alignment = PP_ALIGN.CENTER
            
            subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.5), Inches(9), Inches(1))
            subtitle_frame = subtitle_box.text_frame
            subtitle_frame.text = f"Generated: {datetime.now().strftime('%B %d, %Y')}\nFile: {self.excel_file.name}"
            for para in subtitle_frame.paragraphs:
                para.font.size = Pt(16)
                para.alignment = PP_ALIGN.CENTER
            
            # Slide 2: Data Summary
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.8))
            title_frame = title_box.text_frame
            title_frame.text = "Data Summary"
            title_frame.paragraphs[0].font.size = Pt(40)
            title_frame.paragraphs[0].font.bold = True
            
            summary_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(9), Inches(5.8))
            summary_frame = summary_box.text_frame
            summary_frame.word_wrap = True
            
            col_summary = self.get_column_summary()
            summary_text = f"""Dataset: {self.excel_file.stem}
Total Records: {col_summary['total_rows']}
Total Columns: {col_summary['total_columns']}

Numeric Columns: {', '.join(col_summary['numeric_columns'][:8])}

Data Types Present:
"""
            for dtype in set(col_summary['dtypes'].values()):
                count = list(col_summary['dtypes'].values()).count(dtype)
                summary_text += f"  • {dtype}: {count} columns\n"
            
            summary_frame.text = summary_text
            for para in summary_frame.paragraphs:
                para.font.size = Pt(12)
            
            # Slide 3: Statistics
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.8))
            title_frame = title_box.text_frame
            title_frame.text = "Statistical Analysis"
            title_frame.paragraphs[0].font.size = Pt(40)
            title_frame.paragraphs[0].font.bold = True
            
            stats_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(9), Inches(5.8))
            stats_frame = stats_box.text_frame
            stats_frame.word_wrap = True
            
            stats_text = "Numeric Column Statistics:\n\n"
            numeric_cols = col_summary['numeric_columns'][:6]
            
            for col in numeric_cols:
                try:
                    mean_val = self.df[col].mean()
                    std_val = self.df[col].std()
                    min_val = self.df[col].min()
                    max_val = self.df[col].max()
                    
                    stats_text += f"{col}:\n"
                    stats_text += f"  Mean: {mean_val:.2f} | Std: {std_val:.2f}\n"
                    stats_text += f"  Range: [{min_val:.2f}, {max_val:.2f}]\n\n"
                except Exception as e:
                    stats_text += f"{col}: [Error calculating stats]\n\n"
            
            stats_frame.text = stats_text
            for para in stats_frame.paragraphs:
                para.font.size = Pt(11)
            
            # Slide 4: Conclusion
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.8))
            title_frame = title_box.text_frame
            title_frame.text = "Conclusion"
            title_frame.paragraphs[0].font.size = Pt(40)
            title_frame.paragraphs[0].font.bold = True
            
            conclude_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(9), Inches(5.8))
            conclude_frame = conclude_box.text_frame
            conclude_frame.word_wrap = True
            
            conclude_text = f"""Analysis Complete

Dataset: {self.excel_file.stem}
Records Analyzed: {col_summary['total_rows']}
Features: {col_summary['total_columns']}

Status: READY FOR REVIEW

Generated by: DataViewer Headless CLI
Date: {datetime.now().strftime('%B %d, %Y at %H:%M:%S')}
"""
            
            conclude_frame.text = conclude_text
            for para in conclude_frame.paragraphs:
                para.font.size = Pt(12)
            
            # Save presentation
            output_file = self.pptx_dir / f"Report_{self.excel_file.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"
            prs.save(str(output_file))
            print(f"[OK] PowerPoint report saved: {output_file}")
            return output_file
            
        except Exception as e:
            print(f"[ERROR] Failed to create PowerPoint: {e}")
            import traceback
            traceback.print_exc()
            return None
    
    def generate_report(self):
        """Main report generation"""
        print(f"\n{'='*60}")
        print(f"DataViewer Headless Report Generation")
        print(f"{'='*60}")
        print(f"Input: {self.excel_file}")
        print(f"Output Directory: {self.output_dir}")
        print()
        
        if self.load_excel():
            pptx_path = self.create_pptx_report()
            
            if pptx_path:
                print(f"\n{'='*60}")
                print(f"Report Generation Successful!")
                print(f"{'='*60}")
                print(f"Report saved to: {pptx_path}")
                return True
        
        return False


def main():
    parser = argparse.ArgumentParser(
        description="DataViewer Headless - Generate reports from Excel files without GUI"
    )
    parser.add_argument("excel_file", help="Path to Excel file to process")
    parser.add_argument(
        "--output", "-o",
        help="Output directory for reports (default: ~/Documents/vape_data/reports)",
        default=None
    )
    
    args = parser.parse_args()
    
    try:
        viewer = HeadlessDataViewer(args.excel_file, args.output)
        success = viewer.generate_report()
        sys.exit(0 if success else 1)
    except Exception as e:
        print(f"[FATAL ERROR] {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
