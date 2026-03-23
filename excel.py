
import requests
import json
import random
import time
import os
from datetime import datetime
from typing import List, Optional, Dict
import argparse
from dataclasses import dataclass
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

@dataclass
class Idea:
    """Data class to store idea information"""
    id: str
    timestamp: str
    category: str
    title: str
    description: str
    details: str
    model: str
    tags: List[str]
    rating: int = 0
    status: str = "new"

class IdeasExcelManager:
    """Manages Excel file operations for ideas"""

    def __init__(self, filename: str = "ideas_collection.xlsx"):
        self.filename = filename
        self.ensure_excel_file()

    def ensure_excel_file(self):
        """Create Excel file with proper structure if it doesn't exist"""
        if not os.path.exists(self.filename):
            self.create_new_workbook()
        else:
            # Check if file has the right structure
            try:
                wb = load_workbook(self.filename)
                if 'Ideas' not in wb.sheetnames:
                    self.create_new_workbook()
                wb.close()
            except:
                self.create_new_workbook()

    def create_new_workbook(self):
        """Create a new Excel workbook with proper formatting"""
        wb = Workbook()

        # Main Ideas sheet
        ws = wb.active
        ws.title = "Ideas"

        # Define headers
        headers = [
            "ID", "Date", "Time", "Category", "Title",
            "Description", "Details", "Model", "Tags",
            "Rating (1-5)", "Status", "Created"
        ]

        # Write headers
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        # Set column widths
        column_widths = {
            'A': 10, 'B': 12, 'C': 10, 'D': 15, 'E': 30,
            'F': 50, 'G': 80, 'H': 15, 'I': 20,
            'J': 12, 'K': 15, 'L': 18
        }

        for col, width in column_widths.items():
            ws.column_dimensions[col].width = width

        # Create Status sheet
        ws_status = wb.create_sheet("Status")
        status_headers = ["Status", "Count", "Color"]
        for col, header in enumerate(status_headers, 1):
            cell = ws_status.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True)

        status_data = [
            ["new", 0, "FFFF00"],  # Yellow
            ["in_progress", 0, "00B0F0"],  # Light Blue
            ["completed", 0, "00B050"],  # Green
            ["archived", 0, "808080"],  # Gray
            ["rejected", 0, "FF0000"]  # Red
        ]

        for row, data in enumerate(status_data, 2):
            for col, value in enumerate(data, 1):
                cell = ws_status.cell(row=row, column=col, value=value)
                if col == 3:  # Color column
                    cell.fill = PatternFill(start_color=value, end_color=value, fill_type="solid")

        # Create Categories sheet
        ws_cat = wb.create_sheet("Categories")
        cat_headers = ["Category", "Count", "Last Added"]
        for col, header in enumerate(cat_headers, 1):
            cell = ws_cat.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True)

        # Create Stats sheet
        ws_stats = wb.create_sheet("Stats")
        stats_headers = ["Statistic", "Value"]
        for col, header in enumerate(stats_headers, 1):
            cell = ws_stats.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True)

        stats_data = [
            ["Total Ideas", 0],
            ["Ideas This Month", 0],
            ["Ideas Today", 0],
            ["Most Active Category", ""],
            ["Most Used Model", ""],
            ["Last Update", ""]
        ]

        for row, data in enumerate(stats_data, 2):
            for col, value in enumerate(data, 1):
                ws_stats.cell(row=row, column=col, value=value)

        # Save workbook
        wb.save(self.filename)
        print(f"📁 Created new Excel file: {self.filename}")

    def save_idea(self, idea: Idea):
        """Save a single idea to Excel"""
        try:
            wb = load_workbook(self.filename)
            ws = wb["Ideas"]

            # Find the next empty row
            next_row = ws.max_row + 1

            # Parse timestamp
            dt = datetime.fromisoformat(idea.timestamp)
            date_str = dt.strftime("%Y-%m-%d")
            time_str = dt.strftime("%H:%M:%S")

            # Prepare data row
            data = [
                idea.id,                    # ID
                date_str,                   # Date
                time_str,                   # Time
                idea.category.capitalize(), # Category
                idea.title,                 # Title
                idea.description,           # Description
                idea.details,               # Details
                idea.model,                 # Model
                ", ".join(idea.tags),       # Tags
                idea.rating,                # Rating
                idea.status,                # Status
                idea.timestamp              # Full timestamp
            ]

            # Write data
            for col, value in enumerate(data, 1):
                cell = ws.cell(row=next_row, column=col, value=value)

                # Apply formatting based on category
                category_colors = {
                    "business": "E2EFDA",  # Light Green
                    "tech": "DDEBF7",      # Light Blue
                    "creative": "FFF2CC",  # Light Yellow
                    "product": "FCE4D6",   # Light Orange
                    "brainstorm": "EDEDED" # Light Gray
                }

                if col == 4:  # Category column
                    color = category_colors.get(idea.category.lower(), "FFFFFF")
                    cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")

                # Add borders
                thin_border = Border(
                    left=Side(style='thin'),
                    right=Side(style='thin'),
                    top=Side(style='thin'),
                    bottom=Side(style='thin')
                )
                cell.border = thin_border

                # Wrap text for description and details
                if col in [6, 7]:  # Description and Details columns
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

            # Update stats
            self.update_stats(wb)

            # Save workbook
            wb.save(self.filename)
            print(f"💾 Idea saved to Excel (ID: {idea.id})")

            return True

        except Exception as e:
            print(f"❌ Error saving to Excel: {e}")
            return False

    def update_stats(self, wb):
        """Update statistics in the Stats sheet"""
        try:
            ws_ideas = wb["Ideas"]
            ws_stats = wb["Stats"]
            ws_categories = wb["Categories"]
            ws_status = wb["Status"]

            # Count total ideas (excluding header)
            total_ideas = ws_ideas.max_row - 1

            # Count ideas by category
            categories = {}
            model_usage = {}

            for row in range(2, ws_ideas.max_row + 1):
                category = ws_ideas.cell(row=row, column=4).value
                model = ws_ideas.cell(row=row, column=8).value
                status = ws_ideas.cell(row=row, column=11).value
                date_str = ws_ideas.cell(row=row, column=12).value

                # Count by category
                if category:
                    categories[category] = categories.get(category, 0) + 1

                # Count by model
                if model:
                    model_usage[model] = model_usage.get(model, 0) + 1

            # Update Stats sheet
            ws_stats.cell(row=2, column=2, value=total_ideas)  # Total Ideas

            # Find most active category
            most_active = max(categories.items(), key=lambda x: x[1])[0] if categories else "N/A"
            ws_stats.cell(row=5, column=2, value=most_active)  # Most Active Category

            # Find most used model
            most_used = max(model_usage.items(), key=lambda x: x[1])[0] if model_usage else "N/A"
            ws_stats.cell(row=6, column=2, value=most_used)  # Most Used Model

            # Update last update time
            ws_stats.cell(row=7, column=2, value=datetime.now().isoformat())

            # Update Categories sheet
            ws_categories.delete_rows(2, ws_categories.max_row)
            for i, (category, count) in enumerate(categories.items(), 2):
                ws_categories.cell(row=i, column=1, value=category)
                ws_categories.cell(row=i, column=2, value=count)
                ws_categories.cell(row=i, column=3, value=datetime.now().strftime("%Y-%m-%d %H:%M"))

            # Update Status counts
            for row in range(2, ws_status.max_row + 1):
                status = ws_status.cell(row=row, column=1).value
                count = sum(1 for r in range(2, ws_ideas.max_row + 1)
                           if ws_ideas.cell(row=r, column=11).value == status)
                ws_status.cell(row=row, column=2, value=count)

        except Exception as e:
            print(f"⚠️ Could not update stats: {e}")

    def get_ideas_by_category(self, category: str) -> List[Dict]:
        """Get all ideas for a specific category"""
        try:
            wb = load_workbook(self.filename, data_only=True)
            ws = wb["Ideas"]

            ideas = []
            for row in range(2, ws.max_row + 1):
                if ws.cell(row=row, column=4).value.lower() == category.lower():
                    idea_data = {
                        "id": ws.cell(row=row, column=1).value,
                        "title": ws.cell(row=row, column=5).value,
                        "description": ws.cell(row=row, column=6).value,
                        "date": ws.cell(row=row, column=2).value,
                        "rating": ws.cell(row=row, column=10).value,
                        "status": ws.cell(row=row, column=11).value
                    }
                    ideas.append(idea_data)

            return ideas

        except Exception as e:
            print(f"❌ Error reading ideas: {e}")
            return []

    def generate_report(self):
        """Generate a summary report"""
        try:
            wb = load_workbook(self.filename, data_only=True)

            # Create summary
            report = {
                "total_ideas": wb["Ideas"].max_row - 1,
                "by_category": {},
                "by_status": {},
                "by_model": {}
            }

            ws_ideas = wb["Ideas"]

            # Analyze data
            for row in range(2, ws_ideas.max_row + 1):
                category = ws_ideas.cell(row=row, column=4).value
                status = ws_ideas.cell(row=row, column=11).value
                model = ws_ideas.cell(row=row, column=8).value

                if category:
                    report["by_category"][category] = report["by_category"].get(category, 0) + 1

                if status:
                    report["by_status"][status] = report["by_status"].get(status, 0) + 1

                if model:
                    report["by_model"][model] = report["by_model"].get(model, 0) + 1

            return report

        except Exception as e:
            print(f"❌ Error generating report: {e}")
            return {}

class IdeasAI:
    def __init__(self, model: str = None, base_url: str = "http://localhost:11434"):
        """
        Initialize the AI Idea Generator with Excel support
        """
        self.base_url = base_url.rstrip('/')
        self.api_url = f"{self.base_url}/api/generate"
        self.model = model
        self.idea_history = []
        self.session_id = f"session_{int(time.time())}"
        self.excel_manager = IdeasExcelManager()

        print("🤖 Initializing Ideas AI (Excel Edition)...")
        print("-" * 40)

        # Load available models
        self.models = self.get_available_models()

        if not self.models:
            self.show_setup_instructions()
            return

        # Auto-select model
        self.auto_select_model()

        # Test connection
        if self.test_connection():
            self.show_welcome_message()

    def get_available_models(self) -> Dict[str, bool]:
        """Get all available models from Ollama"""
        try:
            response = requests.get(f"{self.base_url}/api/tags", timeout=5)
            if response.status_code == 200:
                models_data = response.json().get('models', [])
                models_dict = {}
                for model in models_data:
                    name = model['name']
                    is_cloud = ':cloud' in name or 'remote_host' in model
                    models_dict[name] = is_cloud
                return models_dict
            return {}
        except:
            return {}

    def auto_select_model(self):
        """Automatically select the best model"""
        if self.model and self.model in self.models:
            print(f"📝 Using specified model: {self.model}")
            return

        # Prefer local models over cloud
        local_models = [name for name, is_cloud in self.models.items() if not is_cloud]
        cloud_models = [name for name, is_cloud in self.models.items() if is_cloud]

        if local_models:
            self.model = local_models[0]
            print(f"✅ Selected local model: {self.model}")
        elif cloud_models:
            self.model = cloud_models[0]
            print(f"☁️ Selected cloud model: {self.model}")
            print("   Note: Cloud models require internet connection")
        else:
            print("❌ No models available")
            return

    def test_connection(self) -> bool:
        """Test if Ollama is responsive"""
        try:
            response = requests.get(f"{self.base_url}/api/tags", timeout=3)
            return response.status_code == 200
        except:
            print("❌ Cannot connect to Ollama")
            print("💡 Make sure 'ollama serve' is running in another terminal")
            return False

    def show_setup_instructions(self):
        """Show setup instructions if no models"""
        print("\n📋 SETUP REQUIRED")
        print("-" * 40)
        print("1. Open a new terminal and run:")
        print("   > ollama serve")
        print("\n2. In another terminal, download a model:")
        print("   > ollama pull llama2    (recommended)")
        print("   > ollama pull mistral   (faster)")
        print("   > ollama pull phi3      (smallest)")
        print("\n3. Keep both terminals open")
        print("4. Run this script again")

    def show_welcome_message(self):
        """Display welcome message"""
        print("\n" + "=" * 60)
        print("🌟 IDEAS AI - Your Creative Assistant (Excel Edition)")
        print("=" * 60)
        print(f"Model: {self.model}")
        print(f"Session: {self.session_id}")
        print(f"Excel File: {self.excel_manager.filename}")
        print("-" * 60)

    def generate_with_ai(self, prompt: str, system_prompt: str = None,
                         temperature: float = 0.7, max_tokens: int = 500) -> str:
        """
        Generate text using Ollama
        """
        try:
            payload = {
                "model": self.model,
                "prompt": prompt,
                "system": system_prompt or "",
                "options": {
                    "temperature": temperature,
                    "num_predict": max_tokens,
                    "top_p": 0.9,
                    "repeat_penalty": 1.1
                },
                "stream": False
            }

            start_time = time.time()
            response = requests.post(
                self.api_url,
                json=payload,
                headers={"Content-Type": "application/json"},
                timeout=120
            )
            elapsed = time.time() - start_time

            if response.status_code == 200:
                result = response.json()
                text = result.get('response', '').strip()
                return text, elapsed
            else:
                return f"Error: {response.status_code} - {response.text}", elapsed

        except Exception as e:
            return f"Error: {str(e)}", 0

    def extract_idea_details(self, raw_text: str, category: str) -> Idea:
        """Extract structured information from AI response"""
        idea_id = f"IDEA-{int(time.time())}-{random.randint(1000, 9999)}"

        # Try to extract title (first line or generate from text)
        lines = raw_text.split('\n')
        title = "Untitled Idea"

        for line in lines:
            if line.strip() and len(line.strip()) < 100:
                if any(marker in line.lower() for marker in ['name:', 'title:', 'project:', 'idea:']):
                    title = line.split(':', 1)[1].strip()
                    break
                elif not line.startswith(('1.', '2.', '3.', '4.', '5.', '-', '*', '#')):
                    title = line.strip()[:50]
                    break

        # Create description (first 200 chars)
        description = raw_text[:200].replace('\n', ' ') + "..."

        # Generate tags based on content
        common_tags = ["ai-generated", category]

        if "python" in raw_text.lower():
            common_tags.append("python")
        if "app" in raw_text.lower():
            common_tags.append("app")
        if "business" in raw_text.lower():
            common_tags.append("business")
        if "creative" in raw_text.lower():
            common_tags.append("creative")

        # Create Idea object
        idea = Idea(
            id=idea_id,
            timestamp=datetime.now().isoformat(),
            category=category,
            title=title,
            description=description,
            details=raw_text,
            model=self.model,
            tags=common_tags
        )

        return idea

    def generate_business_idea(self, industry: str = None) -> Idea:
        """Generate business idea"""
        system = "You're a business consultant. Generate innovative, practical business ideas."

        prompt = "Generate a complete business idea including:\n"
        prompt += "1. Business Name\n2. Tagline\n3. Problem it solves\n"
        prompt += "4. Target customers\n5. Revenue model\n6. Key features\n7. Why it's unique\n"
        prompt += "8. Initial steps to start\n\n"

        if industry:
            prompt += f"Industry focus: {industry}\n"

        prompt += "Format the response clearly with each section labeled."

        print("💼 Generating business idea...")
        raw_text, elapsed = self.generate_with_ai(prompt, system, temperature=0.8)

        if "Error" not in raw_text:
            idea = self.extract_idea_details(raw_text, "business")
            if industry:
                idea.tags.append(industry.lower())
            print(f"✅ Generated in {elapsed:.1f}s")
            return idea
        else:
            print(f"❌ {raw_text}")
            return None

    def generate_tech_project(self, tech: str = "Python", level: str = "beginner") -> Idea:
        """Generate tech project idea"""
        system = "You're a senior software engineer and mentor."

        prompt = f"Generate a {level}-level coding project using {tech}.\n"
        prompt += "Include:\n1. Project name\n2. Brief description\n3. Key features\n"
        prompt += "4. Tech stack required\n5. Step-by-step implementation plan\n"
        prompt += "6. Learning outcomes\n7. Potential extensions\n\n"
        prompt += "Format the response clearly with each section labeled."

        print(f"💻 Generating {tech} project...")
        raw_text, elapsed = self.generate_with_ai(prompt, system, temperature=0.7)

        if "Error" not in raw_text:
            idea = self.extract_idea_details(raw_text, "tech")
            idea.tags.extend([tech.lower(), f"{level}_level"])
            print(f"✅ Generated in {elapsed:.1f}s")
            return idea
        else:
            print(f"❌ {raw_text}")
            return None

    def generate_creative_idea(self, medium: str = None) -> Idea:
        """Generate creative project idea"""
        system = "You're a creative director. Generate inspiring, unique ideas."

        media = ["writing", "art", "music", "design", "film", "photography", "game"]
        if not medium or medium not in media:
            medium = random.choice(media)

        prompt = f"Generate a creative {medium} project idea.\n"
        prompt += "Include:\n1. Concept title\n2. Core idea\n3. Style/approach\n"
        prompt += "4. Materials/tools needed\n5. Step-by-step process\n6. Inspiration sources\n\n"
        prompt += "Format the response clearly with each section labeled."

        print(f"🎨 Generating {medium} idea...")
        raw_text, elapsed = self.generate_with_ai(prompt, system, temperature=0.9)

        if "Error" not in raw_text:
            idea = self.extract_idea_details(raw_text, "creative")
            idea.tags.append(medium.lower())
            print(f"✅ Generated in {elapsed:.1f}s")
            return idea
        else:
            print(f"❌ {raw_text}")
            return None

    def brainstorm_topic(self, topic: str, num_ideas: int = 3) -> List[Idea]:
        """Brainstorm multiple ideas on a topic"""
        system = "You're a brainstorming facilitator. Generate diverse, creative ideas."

        prompt = f"Brainstorm {num_ideas} distinct ideas about: {topic}\n"
        prompt += "For each idea, include:\n1. Title\n2. One-sentence description\n"
        prompt += "3. Why it's innovative\n4. First step to implement\n\n"
        prompt += "Number each idea clearly."

        print(f"🧠 Brainstorming '{topic}'...")
        raw_text, elapsed = self.generate_with_ai(prompt, system, temperature=0.85)

        if "Error" not in raw_text:
            # Split into multiple ideas
            ideas = []
            sections = raw_text.split('\n\n')

            for i, section in enumerate(sections[:num_ideas]):
                if section.strip():
                    idea = Idea(
                        id=f"BRAINSTORM-{int(time.time())}-{i+1}",
                        timestamp=datetime.now().isoformat(),
                        category="brainstorm",
                        title=f"{topic} - Idea {i+1}",
                        description=section[:200].replace('\n', ' ') + "...",
                        details=section,
                        model=self.model,
                        tags=["brainstorm", topic.lower().replace(' ', '_')]
                    )
                    ideas.append(idea)

            print(f"✅ Generated {len(ideas)} ideas in {elapsed:.1f}s")
            return ideas
        else:
            print(f"❌ {raw_text}")
            return []

    def view_excel_data(self):
        """View statistics from Excel file"""
        try:
            report = self.excel_manager.generate_report()

            print("\n" + "=" * 60)
            print("📊 EXCEL DATABASE STATISTICS")
            print("=" * 60)

            print(f"\n📈 Total Ideas: {report.get('total_ideas', 0)}")

            print("\n📂 By Category:")
            for category, count in report.get('by_category', {}).items():
                print(f"   {category}: {count}")

            print("\n📊 By Status:")
            for status, count in report.get('by_status', {}).items():
                print(f"   {status}: {count}")

            print("\n🤖 By Model:")
            for model, count in report.get('by_model', {}).items():
                print(f"   {model}: {count}")

            print("\n" + "=" * 60)

        except Exception as e:
            print(f"❌ Error viewing data: {e}")

    def run_interactive(self):
        """Run interactive session"""
        while True:
            print("\n" + "=" * 60)
            print("🎯 MAIN MENU")
            print("=" * 60)
            print("1. 💼 Business Idea")
            print("2. 💻 Tech Project")
            print("3. 🎨 Creative Project")
            print("4. 🧠 Brainstorm Topic")
            print("5. 📊 View Excel Statistics")
            print("6. 📂 View Ideas by Category")
            print("7. 📤 Export to CSV")
            print("0. 🚪 Exit")

            choice = input("\nChoose option (0-7): ").strip()

            if choice == "0":
                print("\n👋 Thanks for using Ideas AI!")
                print(f"Excel file saved as: {self.excel_manager.filename}")
                break

            elif choice == "1":
                industry = input("Industry (optional, press Enter for any): ")
                idea = self.generate_business_idea(industry)
                if idea:
                    self.excel_manager.save_idea(idea)

            elif choice == "2":
                tech = input("Technology (default: Python): ") or "Python"
                level = input("Level (beginner/intermediate/advanced): ") or "beginner"
                idea = self.generate_tech_project(tech, level)
                if idea:
                    self.excel_manager.save_idea(idea)

            elif choice == "3":
                medium = input("Medium (art/writing/music/etc, optional): ")
                idea = self.generate_creative_idea(medium)
                if idea:
                    self.excel_manager.save_idea(idea)

            elif choice == "4":
                topic = input("Enter brainstorming topic: ")
                num = input("Number of ideas (1-5, default 3): ") or "3"
                ideas = self.brainstorm_topic(topic, int(num))
                for idea in ideas:
                    self.excel_manager.save_idea(idea)

            elif choice == "5":
                self.view_excel_data()

            elif choice == "6":
                category = input("Enter category to view (business/tech/creative/brainstorm): ")
                ideas = self.excel_manager.get_ideas_by_category(category)
                if ideas:
                    print(f"\n📂 {category.upper()} IDEAS ({len(ideas)} total):")
                    for idea in ideas:
                        print(f"\n  ID: {idea['id']}")
                        print(f"  Title: {idea['title']}")
                        print(f"  Description: {idea['description']}")
                        print(f"  Date: {idea['date']} | Rating: {idea['rating']} | Status: {idea['status']}")
                else:
                    print(f"No ideas found in category: {category}")

            elif choice == "7":
                try:
                    # Export to CSV
                    df = pd.read_excel(self.excel_manager.filename, sheet_name='Ideas')
                    csv_file = "ideas_export.csv"
                    df.to_csv(csv_file, index=False, encoding='utf-8')
                    print(f"✅ Exported to CSV: {csv_file}")
                except Exception as e:
                    print(f"❌ Error exporting to CSV: {e}")

            else:
                print("❌ Invalid choice. Please try again.")

            if choice not in ["0", "5", "6", "7"]:
                input("\nPress Enter to continue...")

def main():
    parser = argparse.ArgumentParser(description="Ideas AI - Excel Edition")
    parser.add_argument("--model", help="Specify Ollama model to use")
    parser.add_argument("--file", default="ideas_collection.xlsx", help="Excel filename")
    parser.add_argument("--quick", action="store_true", help="Generate one random idea")

    args = parser.parse_args()

    # Initialize AI
    ai = IdeasAI(model=args.model)

    # Quick mode or interactive
    if args.quick:
        print("\n🎲 QUICK IDEA GENERATOR")
        print("-" * 40)

        options = [
            ("Business", ai.generate_business_idea),
            ("Tech", lambda: ai.generate_tech_project("Python", "beginner")),
            ("Creative", ai.generate_creative_idea)
        ]

        category, func = random.choice(options)
        print(f"Generating {category} idea...\n")

        idea = func()
        if idea:
            ai.excel_manager.save_idea(idea)
            print(f"\n✅ Idea saved to Excel!")
    else:
        # Interactive mode
        ai.run_interactive()

if __name__ == "__main__":
    main()