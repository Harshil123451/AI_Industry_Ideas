"""
IDEAS AI EXCEL MANAGER - GUI VERSION
A desktop application for generating, organizing, and managing AI-powered ideas
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import ttkbootstrap as ttkbs
from ttkbootstrap.constants import * 
from PIL import Image, ImageTk
import requests
import json
import random
import time
import os
from datetime import datetime
from typing import List, Optional, Dict
from dataclasses import dataclass
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import threading
import webbrowser

# ============================================================================
# DATA CLASSES
# ============================================================================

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


# ============================================================================
# EXCEL MANAGER
# ============================================================================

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
        ws = wb.active
        ws.title = "Ideas"
        
        headers = [
            "ID", "Date", "Time", "Category", "Title",
            "Description", "Details", "Model", "Tags",
            "Rating", "Status", "Created"
        ]
        
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        column_widths = {
            'A': 10, 'B': 12, 'C': 10, 'D': 15, 'E': 30,
            'F': 50, 'G': 80, 'H': 15, 'I': 20,
            'J': 12, 'K': 15, 'L': 18
        }
        
        for col, width in column_widths.items():
            ws.column_dimensions[col].width = width
        
        wb.save(self.filename)
        return True
    
    def save_idea(self, idea: Idea):
        """Save a single idea to Excel"""
        try:
            wb = load_workbook(self.filename)
            ws = wb["Ideas"]
            
            next_row = ws.max_row + 1
            dt = datetime.fromisoformat(idea.timestamp)
            date_str = dt.strftime("%Y-%m-%d")
            time_str = dt.strftime("%H:%M:%S")
            
            data = [
                idea.id,
                date_str,
                time_str,
                idea.category.capitalize(),
                idea.title,
                idea.description,
                idea.details,
                idea.model,
                ", ".join(idea.tags),
                idea.rating,
                idea.status,
                idea.timestamp
            ]
            
            for col, value in enumerate(data, 1):
                cell = ws.cell(row=next_row, column=col, value=value)
                
                category_colors = {
                    "business": "E2EFDA",
                    "tech": "DDEBF7",
                    "creative": "FFF2CC",
                    "product": "FCE4D6",
                    "brainstorm": "EDEDED"
                }
                
                if col == 4:
                    color = category_colors.get(idea.category.lower(), "FFFFFF")
                    cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
                
                thin_border = Border(
                    left=Side(style='thin'),
                    right=Side(style='thin'),
                    top=Side(style='thin'),
                    bottom=Side(style='thin')
                )
                cell.border = thin_border
                
                if col in [6, 7]:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
            
            wb.save(self.filename)
            return True, idea.id
            
        except Exception as e:
            return False, str(e)
    
    def get_all_ideas(self) -> List[Dict]:
        """Get all ideas from Excel"""
        try:
            wb = load_workbook(self.filename, data_only=True)
            ws = wb["Ideas"]
            
            ideas = []
            for row in range(2, ws.max_row + 1):
                idea_data = {
                    "id": ws.cell(row=row, column=1).value,
                    "date": ws.cell(row=row, column=2).value,
                    "time": ws.cell(row=row, column=3).value,
                    "category": ws.cell(row=row, column=4).value,
                    "title": ws.cell(row=row, column=5).value,
                    "description": ws.cell(row=row, column=6).value,
                    "details": ws.cell(row=row, column=7).value,
                    "model": ws.cell(row=row, column=8).value,
                    "tags": ws.cell(row=row, column=9).value,
                    "rating": ws.cell(row=row, column=10).value,
                    "status": ws.cell(row=row, column=11).value,
                    "created": ws.cell(row=row, column=12).value
                }
                ideas.append(idea_data)
            
            return ideas
            
        except Exception as e:
            return []
    
    def get_statistics(self) -> Dict:
        """Get statistics from Excel file"""
        try:
            wb = load_workbook(self.filename, data_only=True)
            ws = wb["Ideas"]
            
            total = ws.max_row - 1
            categories = {}
            status_counts = {}
            models = {}
            
            for row in range(2, ws.max_row + 1):
                category = ws.cell(row=row, column=4).value
                status = ws.cell(row=row, column=11).value
                model = ws.cell(row=row, column=8).value
                
                if category:
                    categories[category] = categories.get(category, 0) + 1
                if status:
                    status_counts[status] = status_counts.get(status, 0) + 1
                if model:
                    models[model] = models.get(model, 0) + 1
            
            return {
                "total": total,
                "categories": categories,
                "status": status_counts,
                "models": models,
                "last_update": datetime.now().strftime("%Y-%m-%d %H:%M")
            }
            
        except Exception as e:
            return {}


# ============================================================================
# AI MANAGER
# ============================================================================

class IdeasAI:
    def __init__(self, model: str = None, base_url: str = "http://localhost:11434"):
        self.base_url = base_url.rstrip('/')
        self.api_url = f"{self.base_url}/api/generate"
        self.model = model
        self.session_id = f"session_{int(time.time())}"
        
        # Get available models
        self.models = self.get_available_models()
        if self.models and not model:
            self.auto_select_model()
    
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
        local_models = [name for name, is_cloud in self.models.items() if not is_cloud]
        cloud_models = [name for name, is_cloud in self.models.items() if is_cloud]
        
        if local_models:
            self.model = local_models[0]
        elif cloud_models:
            self.model = cloud_models[0]
        else:
            self.model = None
    
    def test_connection(self) -> bool:
        """Test if Ollama is responsive"""
        try:
            response = requests.get(f"{self.base_url}/api/tags", timeout=3)
            return response.status_code == 200
        except:
            return False
    
    def generate_with_ai(self, prompt: str, system_prompt: str = None,
                         temperature: float = 0.7, max_tokens: int = 500) -> str:
        """Generate text using Ollama"""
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
            
            response = requests.post(
                self.api_url,
                json=payload,
                headers={"Content-Type": "application/json"},
                timeout=120
            )
            
            if response.status_code == 200:
                result = response.json()
                text = result.get('response', '').strip()
                return text, True
            else:
                return f"Error: {response.status_code}", False
                
        except Exception as e:
            return f"Error: {str(e)}", False
    
    def extract_idea_details(self, raw_text: str, category: str) -> Idea:
        """Extract structured information from AI response"""
        idea_id = f"IDEA-{int(time.time())}-{random.randint(1000, 9999)}"
        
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
        
        description = raw_text[:200].replace('\n', ' ') + "..."
        
        common_tags = ["ai-generated", category]
        if "python" in raw_text.lower():
            common_tags.append("python")
        if "app" in raw_text.lower():
            common_tags.append("app")
        if "business" in raw_text.lower():
            common_tags.append("business")
        if "creative" in raw_text.lower():
            common_tags.append("creative")
        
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
        
        raw_text, success = self.generate_with_ai(prompt, system, temperature=0.8)
        
        if success and "Error" not in raw_text:
            idea = self.extract_idea_details(raw_text, "business")
            if industry:
                idea.tags.append(industry.lower())
            return idea
        else:
            return None
    
    def generate_tech_project(self, tech: str = "Python", level: str = "beginner") -> Idea:
        """Generate tech project idea"""
        system = "You're a senior software engineer and mentor."
        
        prompt = f"Generate a {level}-level coding project using {tech}.\n"
        prompt += "Include:\n1. Project name\n2. Brief description\n3. Key features\n"
        prompt += "4. Tech stack required\n5. Step-by-step implementation plan\n"
        prompt += "6. Learning outcomes\n7. Potential extensions\n\n"
        prompt += "Format the response clearly with each section labeled."
        
        raw_text, success = self.generate_with_ai(prompt, system, temperature=0.7)
        
        if success and "Error" not in raw_text:
            idea = self.extract_idea_details(raw_text, "tech")
            idea.tags.extend([tech.lower(), f"{level}_level"])
            return idea
        else:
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
        
        raw_text, success = self.generate_with_ai(prompt, system, temperature=0.9)
        
        if success and "Error" not in raw_text:
            idea = self.extract_idea_details(raw_text, "creative")
            idea.tags.append(medium.lower())
            return idea
        else:
            return None
    
    def brainstorm_topic(self, topic: str, num_ideas: int = 3) -> List[Idea]:
        """Brainstorm multiple ideas on a topic"""
        system = "You're a brainstorming facilitator. Generate diverse, creative ideas."
        
        prompt = f"Brainstorm {num_ideas} distinct ideas about: {topic}\n"
        prompt += "For each idea, include:\n1. Title\n2. One-sentence description\n"
        prompt += "3. Why it's innovative\n4. First step to implement\n\n"
        prompt += "Number each idea clearly."
        
        raw_text, success = self.generate_with_ai(prompt, system, temperature=0.85)
        
        if success and "Error" not in raw_text:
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
            
            return ideas
        else:
            return []


# ============================================================================
# GUI APPLICATION
# ============================================================================

class IdeasAIGUI:
    def __init__(self):
        # Initialize ttkbootstrap with dark theme
        self.root = ttkbs.Window(themename="darkly")
        self.root.title("Ideas AI Manager - GUI Edition")
        self.root.geometry("1200x700")
        
        # Center window
        self.center_window(1200, 700)
        
        # Initialize managers
        self.excel_manager = IdeasExcelManager()
        self.ai_manager = None
        
        # State variables
        self.current_idea = None
        self.ideas_list = []
        self.selected_model = tk.StringVar()
        
        # Setup GUI
        self.setup_gui()
        
        # Check Ollama connection
        self.check_ollama_connection()
    
    def center_window(self, width, height):
        """Center the window on screen"""
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.root.geometry(f"{width}x{height}+{x}+{y}")
    
    def setup_gui(self):
        """Setup the GUI layout"""
        # Create menu bar
        self.create_menu_bar()
        
        # Create main container
        main_container = ttk.Frame(self.root)
        main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Left panel - Controls
        left_panel = ttk.Frame(main_container, width=300)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        
        # Right panel - Display
        right_panel = ttk.Frame(main_container)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # ========== LEFT PANEL ==========
        # Title
        title_label = ttk.Label(left_panel, text="🎯 Ideas AI", 
                               font=("Helvetica", 18, "bold"))
        title_label.pack(pady=(0, 20))
        
        # Connection status
        self.status_label = ttk.Label(left_panel, text="🔴 Ollama: Not Connected", 
                                     font=("Helvetica", 10))
        self.status_label.pack(pady=(0, 20))
        
        # Model selection
        model_frame = ttk.LabelFrame(left_panel, text="AI Model", padding=10)
        model_frame.pack(fill=tk.X, pady=(0, 15))
        
        self.model_combo = ttk.Combobox(model_frame, textvariable=self.selected_model, 
                                       state="readonly", width=25)
        self.model_combo.pack(fill=tk.X)
        
        refresh_btn = ttk.Button(model_frame, text="🔄 Refresh", 
                                command=self.refresh_models, bootstyle="secondary-outline")
        refresh_btn.pack(fill=tk.X, pady=(5, 0))
        
        # Generation buttons frame
        gen_frame = ttk.LabelFrame(left_panel, text="Generate Ideas", padding=10)
        gen_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Business Idea
        business_frame = ttk.Frame(gen_frame)
        business_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(business_frame, text="Industry:").pack(side=tk.LEFT, padx=(0, 5))
        self.industry_entry = ttk.Entry(business_frame, width=15)
        self.industry_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        business_btn = ttk.Button(gen_frame, text="💼 Generate Business Idea", 
                                 command=self.generate_business, bootstyle="success")
        business_btn.pack(fill=tk.X, pady=(5, 5))
        
        # Tech Project
        tech_frame = ttk.Frame(gen_frame)
        tech_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(tech_frame, text="Tech:").pack(side=tk.LEFT, padx=(0, 5))
        self.tech_entry = ttk.Entry(tech_frame, width=10)
        self.tech_entry.insert(0, "Python")
        self.tech_entry.pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Label(tech_frame, text="Level:").pack(side=tk.LEFT, padx=(0, 5))
        self.level_combo = ttk.Combobox(tech_frame, values=["beginner", "intermediate", "advanced"], 
                                       width=12, state="readonly")
        self.level_combo.set("beginner")
        self.level_combo.pack(side=tk.LEFT)
        
        tech_btn = ttk.Button(gen_frame, text="💻 Generate Tech Project", 
                             command=self.generate_tech, bootstyle="info")
        tech_btn.pack(fill=tk.X, pady=(5, 5))
        
        # Creative Idea
        creative_frame = ttk.Frame(gen_frame)
        creative_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(creative_frame, text="Medium:").pack(side=tk.LEFT, padx=(0, 5))
        self.medium_entry = ttk.Entry(creative_frame, width=15)
        self.medium_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        creative_btn = ttk.Button(gen_frame, text="🎨 Generate Creative Idea", 
                                 command=self.generate_creative, bootstyle="warning")
        creative_btn.pack(fill=tk.X, pady=(5, 5))
        
        # Brainstorm
        brainstorm_frame = ttk.Frame(gen_frame)
        brainstorm_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(brainstorm_frame, text="Topic:").pack(side=tk.LEFT, padx=(0, 5))
        self.topic_entry = ttk.Entry(brainstorm_frame)
        self.topic_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        brainstorm_btn = ttk.Button(gen_frame, text="🧠 Brainstorm Topic", 
                                   command=self.generate_brainstorm, bootstyle="primary")
        brainstorm_btn.pack(fill=tk.X, pady=(5, 0))
        
        # Statistics frame
        stats_frame = ttk.LabelFrame(left_panel, text="Database", padding=10)
        stats_frame.pack(fill=tk.X, pady=(0, 15))
        
        self.stats_label = ttk.Label(stats_frame, text="Loading statistics...")
        self.stats_label.pack()
        
        refresh_stats_btn = ttk.Button(stats_frame, text="📊 Refresh Statistics", 
                                      command=self.update_statistics, bootstyle="secondary")
        refresh_stats_btn.pack(fill=tk.X, pady=(5, 0))
        
        export_btn = ttk.Button(stats_frame, text="📤 Export to CSV", 
                               command=self.export_to_csv, bootstyle="secondary-outline")
        export_btn.pack(fill=tk.X, pady=(5, 0))
        
        # ========== RIGHT PANEL ==========
        # Notebook for tabs
        self.notebook = ttk.Notebook(right_panel)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        
        # Tab 1: Current Idea
        self.current_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.current_tab, text="Current Idea")
        
        # Idea title
        self.title_frame = ttk.Frame(self.current_tab)
        self.title_frame.pack(fill=tk.X, padx=10, pady=(10, 5))
        
        self.title_label = ttk.Label(self.title_frame, text="No idea generated yet", 
                                    font=("Helvetica", 16, "bold"))
        self.title_label.pack(side=tk.LEFT)
        
        self.save_btn = ttk.Button(self.title_frame, text="💾 Save to Excel", 
                                  command=self.save_current_idea, bootstyle="success",
                                  state="disabled")
        self.save_btn.pack(side=tk.RIGHT)
        
        # Idea details
        details_frame = ttk.LabelFrame(self.current_tab, text="Details", padding=10)
        details_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        
        self.details_text = scrolledtext.ScrolledText(details_frame, wrap=tk.WORD, 
                                                     font=("Courier", 10), height=20)
        self.details_text.pack(fill=tk.BOTH, expand=True)
        
        # Tab 2: Browse Ideas
        self.browse_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.browse_tab, text="Browse Ideas")
        
        # Search frame
        search_frame = ttk.Frame(self.browse_tab)
        search_frame.pack(fill=tk.X, padx=10, pady=10)
        
        ttk.Label(search_frame, text="Search:").pack(side=tk.LEFT, padx=(0, 5))
        self.search_entry = ttk.Entry(search_frame, width=30)
        self.search_entry.pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Label(search_frame, text="Category:").pack(side=tk.LEFT, padx=(0, 5))
        self.category_combo = ttk.Combobox(search_frame, values=["All", "Business", "Tech", 
                                                                "Creative", "Brainstorm"],
                                          state="readonly", width=15)
        self.category_combo.set("All")
        self.category_combo.pack(side=tk.LEFT, padx=(0, 10))
        
        search_btn = ttk.Button(search_frame, text="🔍 Search", 
                               command=self.search_ideas, bootstyle="secondary")
        search_btn.pack(side=tk.LEFT)
        
        refresh_btn = ttk.Button(search_frame, text="🔄 Refresh", 
                                command=self.load_ideas, bootstyle="secondary-outline")
        refresh_btn.pack(side=tk.LEFT, padx=(10, 0))
        
        # Treeview for ideas
        tree_frame = ttk.Frame(self.browse_tab)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        
        # Create treeview with scrollbar
        tree_scroll = ttk.Scrollbar(tree_frame)
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree = ttk.Treeview(tree_frame, columns=("ID", "Title", "Category", "Date", "Rating", "Status"),
                                show="headings", yscrollcommand=tree_scroll.set)
        tree_scroll.config(command=self.tree.yview)
        
        # Define columns
        self.tree.heading("ID", text="ID")
        self.tree.heading("Title", text="Title")
        self.tree.heading("Category", text="Category")
        self.tree.heading("Date", text="Date")
        self.tree.heading("Rating", text="Rating")
        self.tree.heading("Status", text="Status")
        
        self.tree.column("ID", width=100)
        self.tree.column("Title", width=250)
        self.tree.column("Category", width=100)
        self.tree.column("Date", width=100)
        self.tree.column("Rating", width=80)
        self.tree.column("Status", width=100)
        
        self.tree.pack(fill=tk.BOTH, expand=True)
        
        # Bind selection
        self.tree.bind('<<TreeviewSelect>>', self.on_tree_select)
        
        # Tab 3: Statistics
        self.stats_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.stats_tab, text="Statistics")
        
        # Stats display
        self.stats_text = scrolledtext.ScrolledText(self.stats_tab, wrap=tk.WORD,
                                                   font=("Helvetica", 10), height=25)
        self.stats_text.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Load initial data
        self.update_statistics()
        self.load_ideas()
    
    def create_menu_bar(self):
        """Create menu bar"""
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        
        # File menu
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="File", menu=file_menu)
        file_menu.add_command(label="New Excel File", command=self.new_excel_file)
        file_menu.add_command(label="Open Excel File", command=self.open_excel_file)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.root.quit)
        
        # Help menu
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Help", menu=help_menu)
        help_menu.add_command(label="About", command=self.show_about)
        help_menu.add_command(label="Ollama Setup", command=self.show_ollama_help)
    
    def check_ollama_connection(self):
        """Check Ollama connection and load models"""
        def check():
            ai = IdeasAI()
            if ai.test_connection():
                self.status_label.config(text="🟢 Ollama: Connected")
                
                # Update model list
                models = list(ai.models.keys())
                self.model_combo['values'] = models
                if models:
                    self.selected_model.set(models[0])
                    self.ai_manager = ai
                else:
                    messagebox.showwarning("No Models", "No Ollama models found. Please pull a model first.")
            else:
                self.status_label.config(text="🔴 Ollama: Not Connected")
                messagebox.showwarning("Ollama Not Found", 
                                     "Ollama is not running or not installed.\n\n"
                                     "Please install Ollama and run 'ollama serve' in a terminal.")
        
        # Run in thread to avoid blocking
        threading.Thread(target=check, daemon=True).start()
    
    def refresh_models(self):
        """Refresh available models"""
        self.check_ollama_connection()
    
    def generate_business(self):
        """Generate business idea"""
        industry = self.industry_entry.get().strip()
        self.generate_idea_thread("business", industry=industry)
    
    def generate_tech(self):
        """Generate tech project"""
        tech = self.tech_entry.get().strip() or "Python"
        level = self.level_combo.get()
        self.generate_idea_thread("tech", tech=tech, level=level)
    
    def generate_creative(self):
        """Generate creative idea"""
        medium = self.medium_entry.get().strip()
        self.generate_idea_thread("creative", medium=medium)
    
    def generate_brainstorm(self):
        """Generate brainstorm ideas"""
        topic = self.topic_entry.get().strip()
        if not topic:
            messagebox.showwarning("Input Required", "Please enter a topic to brainstorm.")
            return
        self.generate_idea_thread("brainstorm", topic=topic)
    
    def generate_idea_thread(self, idea_type, **kwargs):
        """Generate idea in a separate thread"""
        if not self.ai_manager:
            messagebox.showerror("No AI Model", "Please select an AI model first.")
            return
        
        if not self.selected_model.get():
            messagebox.showerror("No Model", "Please select an AI model.")
            return
        
        # Update AI manager with selected model
        self.ai_manager.model = self.selected_model.get()
        
        # Disable buttons during generation
        self.save_btn.config(state="disabled")
        self.title_label.config(text="⏳ Generating idea...")
        self.details_text.delete(1.0, tk.END)
        self.details_text.insert(tk.END, "Generating idea... Please wait.")
        
        def generate():
            idea = None
            
            if idea_type == "business":
                idea = self.ai_manager.generate_business_idea(kwargs.get('industry'))
            elif idea_type == "tech":
                idea = self.ai_manager.generate_tech_project(
                    kwargs.get('tech', 'Python'),
                    kwargs.get('level', 'beginner')
                )
            elif idea_type == "creative":
                idea = self.ai_manager.generate_creative_idea(kwargs.get('medium'))
            elif idea_type == "brainstorm":
                ideas = self.ai_manager.brainstorm_topic(kwargs.get('topic'), 3)
                if ideas:
                    idea = ideas[0]  # Use first idea
                    # Store others for later?
            
            # Update GUI in main thread
            self.root.after(0, self.display_idea, idea)
        
        threading.Thread(target=generate, daemon=True).start()
    
    def display_idea(self, idea):
        """Display generated idea"""
        if idea:
            self.current_idea = idea
            self.title_label.config(text=idea.title)
            
            # Format details
            details = f"Category: {idea.category.capitalize()}\n"
            details += f"Generated: {datetime.fromisoformat(idea.timestamp).strftime('%Y-%m-%d %H:%M')}\n"
            details += f"Model: {idea.model}\n"
            details += f"Tags: {', '.join(idea.tags)}\n"
            details += "-" * 50 + "\n\n"
            details += idea.details
            
            self.details_text.delete(1.0, tk.END)
            self.details_text.insert(tk.END, details)
            
            self.save_btn.config(state="normal")
            
            # Switch to current idea tab
            self.notebook.select(0)
        else:
            messagebox.showerror("Generation Failed", "Failed to generate idea. Check Ollama connection.")
            self.title_label.config(text="Generation Failed")
            self.details_text.delete(1.0, tk.END)
            self.details_text.insert(tk.END, "Idea generation failed. Please check:\n"
                                           "1. Ollama is running ('ollama serve')\n"
                                           "2. Selected model is available\n"
                                           "3. Internet connection (for cloud models)")
    
    def save_current_idea(self):
        """Save current idea to Excel"""
        if not self.current_idea:
            return
        
        success, result = self.excel_manager.save_idea(self.current_idea)
        
        if success:
            messagebox.showinfo("Success", f"Idea saved with ID: {result}")
            self.save_btn.config(state="disabled")
            self.update_statistics()
            self.load_ideas()
        else:
            messagebox.showerror("Error", f"Failed to save idea: {result}")
    
    def update_statistics(self):
        """Update statistics display"""
        stats = self.excel_manager.get_statistics()
        
        if stats:
            text = f"📊 IDEAS DATABASE STATISTICS\n"
            text += "=" * 40 + "\n\n"
            text += f"📈 Total Ideas: {stats.get('total', 0)}\n"
            text += f"📅 Last Update: {stats.get('last_update', 'N/A')}\n\n"
            
            text += "📂 BY CATEGORY:\n"
            for category, count in stats.get('categories', {}).items():
                text += f"   • {category}: {count}\n"
            
            text += "\n📊 BY STATUS:\n"
            for status, count in stats.get('status', {}).items():
                text += f"   • {status}: {count}\n"
            
            text += "\n🤖 BY MODEL:\n"
            for model, count in stats.get('models', {}).items():
                text += f"   • {model}: {count}\n"
            
            # Update stats tab
            self.stats_text.delete(1.0, tk.END)
            self.stats_text.insert(tk.END, text)
            
            # Update left panel stats
            self.stats_label.config(text=f"Total Ideas: {stats.get('total', 0)}")
        else:
            self.stats_label.config(text="No data yet")
    
    def load_ideas(self):
        """Load ideas into treeview"""
        self.ideas_list = self.excel_manager.get_all_ideas()
        
        # Clear treeview
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Add ideas
        for idea in self.ideas_list:
            self.tree.insert("", tk.END, values=(
                idea['id'],
                idea['title'],
                idea['category'],
                idea['date'],
                idea['rating'] or 0,
                idea['status'] or "new"
            ))
    
    def search_ideas(self):
        """Search ideas based on criteria"""
        search_term = self.search_entry.get().lower()
        category = self.category_combo.get()
        
        # Clear treeview
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Filter ideas
        for idea in self.ideas_list:
            if category != "All" and idea['category'] != category:
                continue
            
            if search_term:
                if (search_term not in idea['title'].lower() and 
                    search_term not in idea['description'].lower() and
                    search_term not in idea['tags'].lower()):
                    continue
            
            self.tree.insert("", tk.END, values=(
                idea['id'],
                idea['title'],
                idea['category'],
                idea['date'],
                idea['rating'] or 0,
                idea['status'] or "new"
            ))
    
    def on_tree_select(self, event):
        """Handle treeview selection"""
        selection = self.tree.selection()
        if selection:
            item = self.tree.item(selection[0])
            values = item['values']
            
            # Find the full idea
            idea_id = values[0]
            for idea in self.ideas_list:
                if idea['id'] == idea_id:
                    # Display in current idea tab
                    self.title_label.config(text=idea['title'])
                    
                    details = f"ID: {idea['id']}\n"
                    details += f"Category: {idea['category']}\n"
                    details += f"Date: {idea['date']} {idea['time']}\n"
                    details += f"Model: {idea['model']}\n"
                    details += f"Tags: {idea['tags']}\n"
                    details += f"Rating: {idea['rating']}\n"
                    details += f"Status: {idea['status']}\n"
                    details += "-" * 50 + "\n\n"
                    details += idea['details']
                    
                    self.details_text.delete(1.0, tk.END)
                    self.details_text.insert(tk.END, details)
                    
                    # Switch to current idea tab
                    self.notebook.select(0)
                    
                    # Disable save button (already saved)
                    self.save_btn.config(state="disabled")
                    break
    
    def export_to_csv(self):
        """Export ideas to CSV"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        
        if filename:
            try:
                df = pd.read_excel(self.excel_manager.filename, sheet_name='Ideas')
                df.to_csv(filename, index=False, encoding='utf-8')
                messagebox.showinfo("Success", f"Ideas exported to:\n{filename}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to export: {str(e)}")
    
    def new_excel_file(self):
        """Create new Excel file"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        
        if filename:
            self.excel_manager = IdeasExcelManager(filename)
            messagebox.showinfo("Success", f"New Excel file created:\n{filename}")
            self.update_statistics()
            self.load_ideas()
    
    def open_excel_file(self):
        """Open existing Excel file"""
        filename = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        
        if filename:
            self.excel_manager = IdeasExcelManager(filename)
            messagebox.showinfo("Success", f"Opened Excel file:\n{filename}")
            self.update_statistics()
            self.load_ideas()
    
    def show_about(self):
        """Show about dialog"""
        about_text = """
        Ideas AI Manager - GUI Edition
        Version 1.0
        
        A desktop application for generating, organizing, 
        and managing AI-powered ideas.
        
        Features:
        • Generate business, tech, and creative ideas
        • Brainstorm multiple ideas on any topic
        • Save ideas to Excel with beautiful formatting
        • Browse and search saved ideas
        • View statistics and analytics
        
        Powered by Ollama AI models.
        
        Created with Python, Tkinter, and ❤️
        """
        
        messagebox.showinfo("About Ideas AI", about_text)
    
    def show_ollama_help(self):
        """Show Ollama setup instructions"""
        help_text = """
        Ollama Setup Instructions:
        
        1. Install Ollama from: https://ollama.com/
        
        2. Open a terminal and run:
           > ollama serve
        
        3. In another terminal, download a model:
           > ollama pull llama3     (recommended)
           > ollama pull mistral    (faster)
           > ollama pull phi3       (smallest)
        
        4. Keep the 'ollama serve' terminal running
        
        5. Refresh models in this application
        
        Note: Some models require internet connection.
        """
        
        messagebox.showinfo("Ollama Setup", help_text)
    
    def run(self):
        """Run the application"""
        self.root.mainloop()


# ============================================================================
# MAIN ENTRY POINT
# ============================================================================

def main():
    """Main entry point"""
    try:
        # Check for required packages
        import ttkbootstrap
        print("✅ ttkbootstrap found")
    except ImportError:
        print("Installing required packages...")
        import subprocess
        subprocess.check_call(["pip", "install", "ttkbootstrap", "openpyxl", "pandas", "Pillow"])
        print("✅ Packages installed")
    
    # Create and run application
    app = IdeasAIGUI()
    app.run()


if __name__ == "__main__":
    main()


## END OF FILE