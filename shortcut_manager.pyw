import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import json
from pathlib import Path
import win32com.client
from PIL import Image, ImageTk
import win32api
import win32con
import win32ui
import win32gui


class ShortcutManager:
    def __init__(self, root):
        self.root = root
        self.root.title("Shortcut Manager")
        self.root.geometry("600x700")
        
        # Dark theme colors (Steam-like)
        self.bg_dark = "#1b2838"  # Main background
        self.bg_medium = "#2a475e"  # Secondary background
        self.bg_light = "#66c0f4"  # Accent color
        self.bg_hover = "#3d5a6c"  # Hover state
        self.text_color = "#c7d5e0"  # Main text
        self.text_dim = "#8f98a0"  # Dimmed text
        self.border_color = "#417a9b"  # Border color
        
        # Apply dark theme to root
        self.root.configure(bg=self.bg_dark)
        
        # Configuration
        self.config_file = Path.home() / ".shortcut_manager_config.json"
        self.shortcuts_folder = ""
        self.favorites_gold = set()  # Top tier favorites
        self.favorites_silver = set()  # Second tier favorites
        self.load_config()
        
        # Setup UI
        self.setup_ui()
        
        # Load shortcuts if folder is configured
        if self.shortcuts_folder and os.path.exists(self.shortcuts_folder):
            self.load_shortcuts()
    
    def setup_ui(self):
        # Configure ttk styles for dark theme
        style = ttk.Style()
        style.theme_use('clam')
        
        # Frame style
        style.configure('Dark.TFrame', background=self.bg_dark)
        style.configure('Medium.TFrame', background=self.bg_medium)
        
        # Label style
        style.configure('Dark.TLabel', background=self.bg_dark, foreground=self.text_color)
        style.configure('Accent.TLabel', background=self.bg_dark, foreground=self.bg_light)
        
        # Button style
        style.configure('Dark.TButton', 
                       background=self.bg_medium, 
                       foreground=self.text_color,
                       borderwidth=1,
                       focuscolor=self.bg_light,
                       lightcolor=self.bg_medium,
                       darkcolor=self.bg_dark)
        style.map('Dark.TButton',
                 background=[('active', self.bg_hover), ('pressed', self.bg_dark)])
        
        # Entry style
        style.configure('Dark.TEntry',
                       fieldbackground=self.bg_medium,
                       foreground=self.text_color,
                       bordercolor=self.border_color,
                       lightcolor=self.bg_medium,
                       darkcolor=self.bg_medium,
                       insertcolor=self.text_color)
        
        # Scrollbar style
        style.configure('Dark.Vertical.TScrollbar',
                       background=self.bg_medium,
                       troughcolor=self.bg_dark,
                       bordercolor=self.bg_dark,
                       arrowcolor=self.text_color)
        
        # Top frame for folder selection
        top_frame = ttk.Frame(self.root, padding="10", style='Dark.TFrame')
        top_frame.pack(fill=tk.X)
        
        ttk.Label(top_frame, text="Shortcuts Folder:", style='Dark.TLabel').pack(side=tk.LEFT)
        
        self.folder_label = ttk.Label(top_frame, text=self.shortcuts_folder or "Not configured", 
                                      style='Accent.TLabel')
        self.folder_label.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        ttk.Button(top_frame, text="Browse...", command=self.browse_folder, style='Dark.TButton').pack(side=tk.RIGHT)
        
        # Separator
        separator = ttk.Separator(self.root, orient=tk.HORIZONTAL)
        separator.pack(fill=tk.X, padx=10, pady=5)
        
        # Search frame
        search_frame = ttk.Frame(self.root, padding="10", style='Dark.TFrame')
        search_frame.pack(fill=tk.X)
        
        ttk.Label(search_frame, text="Search:", style='Dark.TLabel').pack(side=tk.LEFT)
        self.search_var = tk.StringVar()
        self.search_var.trace('w', lambda *args: self.filter_shortcuts())
        search_entry = ttk.Entry(search_frame, textvariable=self.search_var, style='Dark.TEntry')
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        
        # Main scrollable frame
        main_frame = ttk.Frame(self.root, style='Dark.TFrame')
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        # Canvas with scrollbar
        self.canvas = tk.Canvas(main_frame, bg=self.bg_dark, highlightthickness=0)
        scrollbar = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=self.canvas.yview, 
                                 style='Dark.Vertical.TScrollbar')
        self.scrollable_frame = ttk.Frame(self.canvas, style='Dark.TFrame')
        
        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )
        
        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=scrollbar.set)
        
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Enable mousewheel scrolling
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)
        
        # Store shortcuts data
        self.shortcuts_data = []
        self.shortcut_widgets = []
    
    def _on_mousewheel(self, event):
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
    
    def browse_folder(self):
        folder = filedialog.askdirectory(title="Select Shortcuts Folder")
        if folder:
            self.shortcuts_folder = folder
            self.folder_label.config(text=folder)
            self.save_config()
            self.load_shortcuts()
    
    def load_config(self):
        if self.config_file.exists():
            try:
                with open(self.config_file, 'r') as f:
                    config = json.load(f)
                    self.shortcuts_folder = config.get('folder', '')
                    
                    # Handle both old format (single favorites list) and new format
                    if 'favorites_gold' in config or 'favorites_silver' in config:
                        self.favorites_gold = set(config.get('favorites_gold', []))
                        self.favorites_silver = set(config.get('favorites_silver', []))
                    else:
                        # Migrate old favorites to gold tier
                        old_favorites = config.get('favorites', [])
                        self.favorites_gold = set(old_favorites)
                        self.favorites_silver = set()
            except Exception as e:
                print(f"Error loading config: {e}")
    
    def save_config(self):
        try:
            config = {
                'folder': self.shortcuts_folder,
                'favorites_gold': list(self.favorites_gold),
                'favorites_silver': list(self.favorites_silver)
            }
            with open(self.config_file, 'w') as f:
                json.dump(config, f)
        except Exception as e:
            print(f"Error saving config: {e}")
    
    def get_icon(self, shortcut_path):
        """Extract icon from shortcut target"""
        try:
            # Get target from shortcut
            shell = win32com.client.Dispatch("WScript.Shell")
            shortcut = shell.CreateShortCut(shortcut_path)
            target = shortcut.Targetpath
            
            if not target or not os.path.exists(target):
                return None
            
            # Extract icon
            ico_x = win32api.GetSystemMetrics(win32con.SM_CXICON)
            ico_y = win32api.GetSystemMetrics(win32con.SM_CYICON)
            
            large, small = win32gui.ExtractIconEx(target, 0)
            
            if large:
                win32gui.DestroyIcon(small[0])
                
                hdc = win32ui.CreateDCFromHandle(win32gui.GetDC(0))
                hbmp = win32ui.CreateBitmap()
                hbmp.CreateCompatibleBitmap(hdc, ico_x, ico_y)
                hdc = hdc.CreateCompatibleDC()
                
                hdc.SelectObject(hbmp)
                hdc.DrawIcon((0, 0), large[0])
                
                bmpstr = hbmp.GetBitmapBits(True)
                img = Image.frombuffer(
                    'RGBA',
                    (ico_x, ico_y),
                    bmpstr, 'raw', 'BGRA', 0, 1
                )
                
                win32gui.DestroyIcon(large[0])
                
                # Resize to 32x32
                img = img.resize((32, 32), Image.Resampling.LANCZOS)
                return ImageTk.PhotoImage(img)
            
        except Exception as e:
            print(f"Error extracting icon for {shortcut_path}: {e}")
        
        return None
    
    def load_shortcuts(self):
        # Clear existing widgets
        for widget in self.shortcut_widgets:
            widget.destroy()
        self.shortcut_widgets.clear()
        self.shortcuts_data.clear()
        
        if not os.path.exists(self.shortcuts_folder):
            messagebox.showerror("Error", "Shortcuts folder does not exist!")
            return
        
        # Find all .lnk files
        for file in os.listdir(self.shortcuts_folder):
            if file.lower().endswith('.lnk'):
                full_path = os.path.join(self.shortcuts_folder, file)
                name = os.path.splitext(file)[0]
                icon = self.get_icon(full_path)
                
                # Determine favorite tier
                if full_path in self.favorites_gold:
                    favorite_tier = 'gold'
                elif full_path in self.favorites_silver:
                    favorite_tier = 'silver'
                else:
                    favorite_tier = None
                
                self.shortcuts_data.append({
                    'name': name,
                    'path': full_path,
                    'icon': icon,
                    'favorite_tier': favorite_tier
                })
        
        # Sort: gold first, then silver, then alphabetically by name
        tier_order = {'gold': 0, 'silver': 1, None: 2}
        self.shortcuts_data.sort(key=lambda x: (tier_order[x['favorite_tier']], x['name'].lower()))
        
        # Display shortcuts
        self.display_shortcuts()
    
    def display_shortcuts(self):
        # Clear existing widgets
        for widget in self.shortcut_widgets:
            widget.destroy()
        self.shortcut_widgets.clear()
        
        search_term = self.search_var.get().lower()
        
        for data in self.shortcuts_data:
            # Apply search filter
            if search_term and search_term not in data['name'].lower():
                continue
            
            # Create frame with dark theme
            frame = tk.Frame(self.scrollable_frame, bg=self.bg_medium, 
                           relief=tk.FLAT, borderwidth=0, 
                           highlightbackground=self.border_color, highlightthickness=1)
            frame.pack(fill=tk.X, padx=5, pady=3)
            self.shortcut_widgets.append(frame)
            
            # Add hover effect
            def on_enter(e, f=frame):
                f.configure(bg=self.bg_hover)
                for child in f.winfo_children():
                    if isinstance(child, (tk.Label, tk.Button)):
                        if child != e.widget or isinstance(child, tk.Label):
                            child.configure(bg=self.bg_hover)
            
            def on_leave(e, f=frame):
                f.configure(bg=self.bg_medium)
                for child in f.winfo_children():
                    if isinstance(child, (tk.Label, tk.Button)):
                        if child != e.widget or isinstance(child, tk.Label):
                            child.configure(bg=self.bg_medium)
            
            frame.bind("<Enter>", on_enter)
            frame.bind("<Leave>", on_leave)
            
            # Favorite button with tier support
            tier = data['favorite_tier']
            if tier == 'gold':
                star = "★"
                star_color = "#ffc107"  # Gold
            elif tier == 'silver':
                star = "★"
                star_color = "#c0c0c0"  # Silver
            else:
                star = "☆"
                star_color = self.text_dim  # Dimmed/unstarred
            
            fav_btn = tk.Button(frame, text=star, font=("Segoe UI", 16), 
                               command=lambda p=data['path']: self.toggle_favorite(p),
                               borderwidth=0, bg=self.bg_medium, 
                               fg=star_color,
                               activebackground=self.bg_hover,
                               cursor="hand2", padx=5)
            fav_btn.pack(side=tk.LEFT, padx=5, pady=5)
            fav_btn.bind("<Enter>", on_enter)
            fav_btn.bind("<Leave>", on_leave)
            
            # Icon
            if data['icon']:
                icon_label = tk.Label(frame, image=data['icon'], bg=self.bg_medium)
                icon_label.image = data['icon']  # Keep reference
                icon_label.pack(side=tk.LEFT, padx=5)
                icon_label.bind("<Enter>", on_enter)
                icon_label.bind("<Leave>", on_leave)
                icon_label.bind("<Button-1>", lambda e, p=data['path']: self.launch_shortcut(p))
            
            # Name (clickable)
            name_label = tk.Label(frame, text=data['name'], font=("Segoe UI", 11), 
                                 bg=self.bg_medium, fg=self.text_color,
                                 cursor="hand2", anchor="w", padx=5)
            name_label.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, pady=5)
            name_label.bind("<Button-1>", lambda e, p=data['path']: self.launch_shortcut(p))
            name_label.bind("<Enter>", on_enter)
            name_label.bind("<Leave>", on_leave)
            
            # Make frame clickable too
            frame.bind("<Button-1>", lambda e, p=data['path']: self.launch_shortcut(p))
    
    def toggle_favorite(self, shortcut_path):
        # Cycle through: None -> Gold -> Silver -> None
        if shortcut_path in self.favorites_gold:
            # Gold to Silver
            self.favorites_gold.remove(shortcut_path)
            self.favorites_silver.add(shortcut_path)
        elif shortcut_path in self.favorites_silver:
            # Silver to None
            self.favorites_silver.remove(shortcut_path)
        else:
            # None to Gold
            self.favorites_gold.add(shortcut_path)
        
        self.save_config()
        self.load_shortcuts()
    
    def filter_shortcuts(self):
        self.display_shortcuts()
    
    def launch_shortcut(self, shortcut_path):
        try:
            os.startfile(shortcut_path)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to launch shortcut:\n{e}")


def main():
    root = tk.Tk()
    app = ShortcutManager(root)
    root.mainloop()


if __name__ == "__main__":
    main()
