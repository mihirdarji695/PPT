# AI Slide Generator with Professional Styling

A Flask-based web application that generates professional PowerPoint presentations with consistent styling, color palettes, and typography.

## ✨ Features

### 🎨 Professional Styling
- **Consistent Color Palette**: Professional blue-gray theme with accent colors
- **Typography Hierarchy**: Calibri font family with proper sizing and weights
- **Template System**: Three distinct presentation styles
- **16:9 Aspect Ratio**: Modern widescreen format for contemporary displays

### 🎯 Template Options

#### 1. Default - Professional
- Classic business presentation style
- Dark blue-gray primary colors
- Clean, corporate aesthetic
- Perfect for business meetings and formal presentations

#### 2. Modern - Clean & Elegant
- Contemporary design with blue accents
- Subtle underline elements below titles
- Clean, minimalist approach
- Ideal for tech presentations and modern audiences

#### 3. Minimal - Simple & Focused
- Ultra-clean design with purple accents
- Corner accent elements
- Maximum focus on content
- Perfect for educational and training materials

### 🚀 Core Capabilities
- **AI-Powered Content**: Generate slides from text or PDF input
- **Smart Layout**: Automatic slide structure and formatting
- **Multilingual Support**: Generate presentations in multiple languages
- **Customizable**: Adjust slide count and summarization level
- **Professional Output**: Ready-to-use PowerPoint files

## 🛠️ Installation

1. **Clone the repository**
   ```bash
   git clone <repository-url>
   cd gamma-ppt
   ```

2. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Start the application**
   ```bash
   python app.py
   ```

4. **Open your browser**
   Navigate to `http://localhost:5000`

## 🎨 Color Palette

The application uses a carefully selected professional color scheme:

| Color | RGB Values | Usage |
|-------|------------|-------|
| Primary | `44, 62, 80` | Main titles, headers |
| Secondary | `52, 73, 94` | Subtitles, secondary text |
| Accent | `41, 128, 185` | Modern template accents |
| Accent2 | `142, 68, 173` | Minimal template accents |
| Text Primary | `44, 62, 80` | Main body text |
| Text Secondary | `127, 140, 141` | Secondary body text |
| Background | `248, 249, 250` | Slide backgrounds |
| Success | `39, 174, 96` | Success indicators |
| Warning | `243, 156, 18` | Warning indicators |
| Error | `231, 76, 60` | Error indicators |

## 🔤 Typography

### Font Hierarchy
- **Titles**: Calibri, 44pt, Bold
- **Subtitles**: Calibri, 28pt, Regular
- **Body Text**: Calibri, 18pt, Regular
- **Bullet Points**: Calibri, 16pt, Regular

### Font Features
- Consistent Calibri font family throughout
- Proper sizing hierarchy for readability
- Professional color scheme for text
- Automatic text alignment and formatting

## 📊 Usage

### Web Interface
1. **Enter Content**: Type a topic or paste your content
2. **Upload PDF**: Optionally upload a PDF file for content extraction
3. **Configure Settings**: Choose slide count, template, and language
4. **Generate**: Click to create your professional presentation
5. **Download**: Get your styled PowerPoint file

### API Usage
```python
from app import build_ppt_from_plan

# Create a slide plan
plan = [
    {
        "title": "Slide Title",
        "bullets": ["Point 1", "Point 2"],
        "content": "Optional paragraph"
    }
]

# Generate presentation with professional styling
ppt_buffer = build_ppt_from_plan(plan, template="modern")
```

## 🧪 Demo

Run the demo script to see the styling in action:

```bash
python demo_styling.py
```

This will generate three sample presentations showcasing each template style.

## 🔧 Customization

### Adding New Templates
1. Extend the `apply_professional_styling` function
2. Add template-specific styling logic
3. Update the template selection in the HTML interface

### Modifying Colors
Edit the `PROFESSIONAL_COLORS` dictionary in `app.py`:

```python
PROFESSIONAL_COLORS = {
    'primary': RGBColor(44, 62, 80),  # Your custom color
    # ... other colors
}
```

### Changing Fonts
Modify the `FONT_SETTINGS` dictionary:

```python
FONT_SETTINGS = {
    'title': {
        'name': 'Your Font',  # Custom font
        'size': Pt(44),
        # ... other settings
    }
}
```

## 📁 Project Structure

```
gamma-ppt/
├── app.py              # Main Flask application
├── requirements.txt    # Python dependencies
├── demo_styling.py    # Styling demonstration script
├── README.md          # This documentation
├── static/            # Static assets
└── templates/         # HTML templates
    └── index.html     # Main web interface
```

## 🎯 Best Practices

### For Business Presentations
- Use the **Default** template for formal meetings
- Keep bullet points concise and impactful
- Use consistent terminology throughout

### For Modern Audiences
- Choose the **Modern** template for tech-savvy viewers
- Include visual elements and clean layouts
- Focus on data-driven content

### For Educational Content
- Select the **Minimal** template for learning materials
- Use clear, structured information
- Include examples and explanations

## 🚀 Future Enhancements

- [ ] Additional template themes
- [ ] Custom color scheme uploads
- [ ] Branding integration
- [ ] Advanced layout options
- [ ] Export to other formats

## 🤝 Contributing

Contributions are welcome! Please feel free to submit pull requests or open issues for:

- New template designs
- Color scheme improvements
- Typography enhancements
- Bug fixes and optimizations

## 📄 License

This project is licensed under the MIT License - see the LICENSE file for details.

---

**Built with ❤️ using Flask, python-pptx, and modern web technologies**
