import os
import io
import json
import requests
import time
from flask import Flask, render_template, request, send_file, jsonify
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from PyPDF2 import PdfReader
import re
import docx
import mimetypes

# Use case instructions
use_case_instructions = {
    "pitch": "Create slides for a startup pitch deck: problem, solution, market, business model, team, financials.",
    "lecture": "Create slides for a lecture: introduction, key concepts, detailed explanation, examples, summary.",
    "training": "Create slides for a training deck: objectives, step-by-step process, exercises, and final recap.",
    "business": "Create slides for a business report: executive summary, analysis, charts, recommendations."
}

# Theme instructions
theme_instructions = {
    "minimalist": "Style the slides with a clean minimalist design: white background, black text, no clutter.",
    "corporate": "Style the slides professionally: blue/gray tones, clean fonts, corporate layout.",
    "creative": "Style the slides with creative elements: colorful headers, gradients, playful style.",
    "dark": "Style the slides in dark mode: dark background, neon highlight colors."
}

app = Flask(__name__, template_folder="templates", static_folder="static")

# Default model
DEFAULT_MODEL = 'gemini-pro'

# AI Models Configuration
AI_MODELS = {
    'gemini-pro': {
        'name': 'Gemini Pro',
        'api_key': 'YOUR-GEMINI-API-KEY',  # Get from Google AI Studio
        'api_url': 'https://generativelanguage.googleapis.com/v1beta/models/gemini-pro:generateContent',
        'model': 'gemini-pro'
    },
    'gemini-pro-vision': {
        'name': 'Gemini Pro Vision',
        'api_key': 'YOUR-GEMINI-API-KEY',  # Get from Google AI Studio
        'api_url': 'https://generativelanguage.googleapis.com/v1beta/models/gemini-pro-vision:generateContent',
        'model': 'gemini-pro-vision'
    },
    'claude': {
        'name': 'Claude 2',
        'api_key': 'YOUR-ANTHROPIC-API-KEY',
        'api_url': 'https://api.anthropic.com/v1/messages',
        'model': 'claude-2'
    },
    'ollama': {
        'name': 'Local Ollama',
        'api_url': 'http://localhost:11434/api/generate',
        'model': 'llama3'
    }
}

# Rate limiting configuration
import threading
rate_limit_lock = threading.Lock()
last_api_call_time = 0
min_call_interval = 1.0  # Minimum 1 second between API calls
max_calls_per_minute = 50  # OpenAI's typical rate limit
call_history = []

# Professional Color Palette
PROFESSIONAL_COLORS = {
    'primary': RGBColor(44, 62, 80),      # Dark Blue-Gray
    'secondary': RGBColor(52, 73, 94),    # Medium Blue-Gray
    'accent': RGBColor(41, 128, 185),     # Blue
    'accent2': RGBColor(142, 68, 173),    # Purple
    'text_primary': RGBColor(44, 62, 80), # Dark Blue-Gray
    'text_secondary': RGBColor(127, 140, 141), # Light Gray
    'background': RGBColor(248, 249, 250), # Light Gray
    'white': RGBColor(255, 255, 255),     # White
    'success': RGBColor(39, 174, 96),     # Green
    'warning': RGBColor(243, 156, 18),    # Orange
    'error': RGBColor(231, 76, 60)        # Red
}

# Professional Font Settings
FONT_SETTINGS = {
    'title': {
        'name': 'Calibri',
        'size': Pt(44),
        'bold': True,
        'color': PROFESSIONAL_COLORS['primary']
    },
    'subtitle': {
        'name': 'Calibri',
        'size': Pt(28),
        'bold': False,
        'color': PROFESSIONAL_COLORS['secondary']
    },
    'body': {
        'name': 'Calibri',
        'size': Pt(18),
        'bold': False,
        'color': PROFESSIONAL_COLORS['text_primary']
    },
    'bullet': {
        'name': 'Calibri',
        'size': Pt(16),
        'bold': False,
        'color': PROFESSIONAL_COLORS['text_primary']
    }
}

# -------------------------
# Utilities
# -------------------------
def extract_text_from_document(file, filename):
    """Extract text from various document formats."""
    file_extension = filename.lower().split('.')[-1]
    
    try:
        if file_extension == 'pdf':
            return extract_text_from_pdf(file)
        elif file_extension in ['docx', 'doc']:
            return extract_text_from_word(file)
        elif file_extension == 'txt':
            return extract_text_from_txt(file)
        elif file_extension == 'rtf':
            return extract_text_from_rtf(file)
        else:
            return f"Unsupported file format: {file_extension}. Supported formats: PDF, DOCX, TXT, RTF"
    except Exception as e:
        return f"Error reading document: {str(e)}"

def extract_text_from_pdf(pdf_file):
    """Extract text from PDF file with improved formatting."""
    try:
        reader = PdfReader(pdf_file)
        text = ""
        for page_num, page in enumerate(reader.pages):
            page_text = page.extract_text()
            if page_text:
                # Add page break for better structure
                text += f"\n--- Page {page_num + 1} ---\n"
                text += page_text + "\n"
        
        # Clean up the text
        text = re.sub(r'\n\s*\n', '\n\n', text)  # Remove excessive line breaks
        text = re.sub(r'[ \t]+', ' ', text)  # Normalize spaces
        return text.strip()
    except Exception as e:
        return f"Error reading PDF: {str(e)}"

def extract_text_from_word(file):
    """Extract text from Word document (.docx)."""
    try:
        doc = docx.Document(file)
        text = ""
        
        for paragraph in doc.paragraphs:
            if paragraph.text.strip():
                text += paragraph.text + "\n"
        
        # Also extract text from tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        text += cell.text + " | "
                text += "\n"
        
        return text.strip()
    except Exception as e:
        return f"Error reading Word document: {str(e)}"

def extract_text_from_txt(file):
    """Extract text from plain text file."""
    try:
        # Try different encodings
        encodings = ['utf-8', 'latin-1', 'cp1252', 'iso-8859-1']
        
        for encoding in encodings:
            try:
                file.seek(0)  # Reset file pointer
                text = file.read().decode(encoding)
                return text.strip()
            except UnicodeDecodeError:
                continue
        
        # If all encodings fail, try with error handling
        file.seek(0)
        text = file.read().decode('utf-8', errors='replace')
        return text.strip()
    except Exception as e:
        return f"Error reading text file: {str(e)}"

def extract_text_from_rtf(file):
    """Extract text from RTF file (basic implementation)."""
    try:
        file.seek(0)
        content = file.read().decode('utf-8', errors='replace')
        
        # Basic RTF text extraction (removes RTF formatting codes)
        text = re.sub(r'\\[a-z]+\d*\s?', '', content)  # Remove RTF commands
        text = re.sub(r'[{}]', '', text)  # Remove braces
        text = re.sub(r'\\[^a-z]', '', text)  # Remove remaining backslash commands
        text = re.sub(r'\n\s*\n', '\n\n', text)  # Clean up line breaks
        
        return text.strip()
    except Exception as e:
        return f"Error reading RTF file: {str(e)}"

def process_document_content(text, summary_level="detailed"):
    """Process and structure document content for better presentation generation."""
    if not text or len(text.strip()) < 10:
        return "Document appears to be empty or too short for presentation generation."
    
    # Clean and structure the text
    lines = text.split('\n')
    processed_lines = []
    
    for line in lines:
        line = line.strip()
        if line and not line.startswith('--- Page'):  # Skip page markers
            # Detect headings (lines that are short and might be titles)
            if len(line) < 100 and not line.endswith('.') and not line.endswith(':'):
                processed_lines.append(f"\n## {line}")
            else:
                processed_lines.append(line)
    
    processed_text = '\n'.join(processed_lines)
    
    # Add document analysis based on summary level
    if summary_level == "detailed":
        processed_text = f"Document Analysis:\n\n{processed_text}\n\nKey Topics Covered:\n- Main concepts and themes\n- Supporting details and examples\n- Data and statistics\n- Conclusions and recommendations"
    elif summary_level == "teaching":
        processed_text = f"Educational Content:\n\n{processed_text}\n\nLearning Objectives:\n- Understand key concepts\n- Apply knowledge practically\n- Analyze examples and case studies\n- Synthesize information effectively"
    
    return processed_text

def generate_slide_plan_with_chatgpt(text_input, slide_count, summary_level, language, use_case="general", theme="corporate", model_name=DEFAULT_MODEL):
    """Generate slide plan using ChatGPT API."""
    
    global last_api_call_time, call_history
    
    # Rate limiting with thread safety
    with rate_limit_lock:
        current_time = time.time()
        
        # Clean old call history (older than 1 minute)
        call_history = [call_time for call_time in call_history if current_time - call_time < 60]
        
        # Check if we're within rate limits
        if len(call_history) >= max_calls_per_minute:
            wait_time = 60 - (current_time - call_history[0])
            if wait_time > 0:
                print(f"⏱️ Rate limit reached ({max_calls_per_minute} calls/min). Waiting {wait_time:.1f} seconds...")
                time.sleep(wait_time)
                current_time = time.time()
        
        # Ensure minimum interval between calls
        time_since_last_call = current_time - last_api_call_time
        if time_since_last_call < min_call_interval:
            sleep_time = min_call_interval - time_since_last_call
            print(f"⏱️ Rate limiting: waiting {sleep_time:.2f} seconds before API call...")
            time.sleep(sleep_time)
            current_time = time.time()
        
        # Record this API call
        call_history.append(current_time)
        last_api_call_time = current_time
        
        print(f"📊 API call recorded. Total calls in last minute: {len(call_history)}")
    
    # Get use case and theme instructions
    case_instruction = use_case_instructions.get(use_case, "Create general purpose slides.")
    theme_instruction = theme_instructions.get(theme, "Use a neutral professional style.")
    
    # Define specific instructions for each summarization level
    summary_instructions = {
        "concise": "Create short, bullet-point focused slides with minimal text. Each slide should have 3–5 key points only.",
        "detailed": "Create comprehensive and well-structured slides with in-depth explanations. Each slide should contain 5–8 bullet points.",
        "teaching": "Create educational slides designed for learning and step-by-step understanding."
    }
    
    level_instruction = summary_instructions.get(summary_level, summary_instructions["detailed"])
    
    try:
        headers = {
            "Authorization": f"Bearer {AI_MODELS[model_name]['api_key']}",
            "Content-Type": "application/json"
        }
        
        prompt = f"""
        You are a presentation expert. Create a detailed slide plan and return ONLY valid JSON.

        Create a slide plan for: "{text_input}"
        
        Requirements:
        - Number of slides: {slide_count}
        - Summarization Level: {summary_level.upper()}
        - Language: {language}
        - Use Case: {use_case.upper()}
        - Theme: {theme.upper()}
        
        Use Case Instructions: {case_instruction}
        Theme Instructions: {theme_instruction}
        Summarization Instructions: {level_instruction}
        
        IMPORTANT: For DETAILED level, provide comprehensive content with:
        - 5-8 detailed bullet points per slide
        - Rich supporting content in the "content" field
        - In-depth explanations and examples
        - Professional terminology and thorough coverage
        
        For TEACHING level, provide educational content with:
        - Step-by-step explanations
        - Definitions and examples
        - Learning objectives and key takeaways
        
        Return ONLY this JSON format (no other text):
        [
          {{
            "title": "Slide Title",
            "bullets": ["Detailed Point 1 with explanation", "Detailed Point 2 with context", "Detailed Point 3 with examples"],
            "content": "Comprehensive supporting content, explanations, examples, and additional context to make the presentation rich and informative"
          }}
        ]
        
        Ensure the number of slides matches {slide_count} and the content style matches the {summary_level} level.
        Make each slide content-rich and detailed, especially for detailed and teaching levels.
        """
        
        data = {
            "model": AI_MODELS[model_name]['model'],
            "messages": [
                {"role": "system", "content": "You are a presentation expert that creates slide plans in JSON format."},
                {"role": "user", "content": prompt}
            ],
            "max_tokens": 2000,
            "temperature": 0.7
        }
        
        response = requests.post(
            AI_MODELS[model_name]['api_url'],
            headers=headers,
            json=data,
            timeout=30
        )
        
        if response.status_code == 200:
            result = response.json()
            content = result['choices'][0]['message']['content'].strip()
            
            # Try to parse the JSON response
            try:
                slide_plan = json.loads(content)
                if isinstance(slide_plan, list) and len(slide_plan) > 0:
                    print(f"✅ Successfully generated slide plan with ChatGPT: {len(slide_plan)} slides")
                    return slide_plan
                else:
                    raise ValueError("Invalid slide plan format")
            except json.JSONDecodeError as e:
                print(f"⚠️ JSON parsing failed: {e}")
                # Try to extract JSON from the response
                import re
                json_match = re.search(r'\[.*?\]', content, re.DOTALL)
                if json_match:
                    try:
                        slide_plan = json.loads(json_match.group(0))
                        if isinstance(slide_plan, list) and len(slide_plan) > 0:
                            print(f"✅ Successfully extracted slide plan: {len(slide_plan)} slides")
                            return slide_plan
                    except:
                        pass
        
        elif response.status_code == 429:
            print(f"⚠️ Rate limit exceeded (429). Waiting 60 seconds before retry...")
            # Clear call history to reset rate limiting
            with rate_limit_lock:
                call_history.clear()
                last_api_call_time = 0
            time.sleep(60)  # Wait 1 minute before allowing retry
            return None
        else:
            print(f"⚠️ ChatGPT API request failed: {response.status_code}")
            if response.status_code == 401:
                print("🔑 API key might be invalid or expired")
            elif response.status_code == 402:
                print("💰 Payment required - check your OpenAI account")
            elif response.status_code >= 500:
                print("🌐 OpenAI server error - try again later")
        
        return None
        
    except Exception as e:
        print(f"⚠️ Error with ChatGPT API: {e}")
        return None

def generate_slide_plan(text_input, slide_count, summary_level, language, use_case="general", theme="corporate", model_name=DEFAULT_MODEL):
    """Generate a presentation slide plan using the specified AI model."""
    try:
        # Get model configuration
        model_config = AI_MODELS.get(model_name, AI_MODELS[DEFAULT_MODEL])
        if not model_config:
            print(f"⚠️ Invalid model name: {model_name}, using {DEFAULT_MODEL}")
            model_config = AI_MODELS[DEFAULT_MODEL]

        # Get use case and theme instructions
        case_instruction = use_case_instructions.get(use_case, "Create general purpose slides.")
        theme_instruction = theme_instructions.get(theme, "Use a neutral professional style.")

        # Prepare the API request
        headers = {
            "Content-Type": "application/json"
        }
        if 'api_key' in model_config:
            headers["Authorization"] = f"Bearer {model_config['api_key']}"

        # Create the prompt
        prompt_text = (
            f"Create a presentation outline for: {text_input}\n\n"
            f"Requirements:\n"
            f"- Number of slides: {slide_count}\n"
            f"- Summarization Level: {summary_level.upper()}\n"
            f"- Language: {language}\n"
            f"- Use Case: {use_case.upper()}\n"
            f"- Theme: {theme.upper()}\n\n"
            f"Use Case Instructions: {case_instruction}\n"
            f"Theme Instructions: {theme_instruction}\n\n"
            "Return ONLY a JSON array of slides with this format:\n"
            "[\n"
            "  {\n"
            '    "title": "Slide Title",\n'
            '    "bullets": ["Point 1", "Point 2", "Point 3"]\n'
            "  }\n"
            "]"
        )

        # Prepare model-specific request data
        if 'gemini' in model_config['model']:
            data = {
                "contents": [{
                    "parts": [{
                        "text": prompt_text
                    }]
                }],
                "generationConfig": {
                    "temperature": 0.7
                }
            }
        elif 'claude' in model_config['model']:
            data = {
                "model": model_config['model'],
                "messages": [
                    {"role": "system", "content": "You are a presentation expert."},
                    {"role": "user", "content": prompt_text}
                ]
            }
        else:  # ollama
            data = {
                "model": model_config['model'],
                "prompt": prompt_text,
                "stream": False
            }
        
        # Make the API call
        response = requests.post(
            model_config['api_url'],
            headers=headers,
            json=data,
            timeout=30
        )

        if response.status_code == 200:
            response_data = response.json()
            
            # Extract response based on model type
            if 'gemini' in model_config['model']:
                content = response_data.get('candidates', [{}])[0].get('content', {})
                raw_text = content.get('parts', [{}])[0].get('text', '')
            elif 'claude' in model_config['model']:
                raw_text = response_data.get('content', [{}])[0].get('text', '')
            else:  # ollama
                raw_text = response_data.get('response', '')
            
            try:
                # Try to parse the response as JSON
                result = json.loads(raw_text)
                if result and isinstance(result, list) and len(result) > 0:
                    print(f"✅ Successfully parsed JSON with {len(result)} slides")
                    return result
            except json.JSONDecodeError as e:
                print(f"⚠️ JSON parsing failed: {e}")
                return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)
        else:
            print(f"⚠️ API request failed with status code: {response.status_code}")
            return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)
            
    except Exception as e:
        print(f"⚠️ Error generating slide plan: {str(e)}")
        return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)
        
        # Prepare the API request
        headers = {
            "Content-Type": "application/json"
        }
        if 'api_key' in model_config:
            headers["Authorization"] = f"Bearer {model_config['api_key']}"

        # Prepare the API request
        headers = {
            "Content-Type": "application/json"
        }
        if 'api_key' in model_config:
            headers["Authorization"] = f"Bearer {model_config['api_key']}"
        
        # Create the prompt
        # Create the prompt with proper formatting
        prompt = (
            f"Create a presentation outline for '{text_input}' with {slide_count} slides.\n\n"
            f"Requirements:\n"
            f"- Number of slides: {slide_count}\n"
            f"- Summarization Level: {summary_level.upper()}\n"
            f"- Language: {language}\n"
            f"- Use Case: {use_case.upper()}\n"
            f"- Theme: {theme.upper()}\n\n"
            f"Use Case Instructions: {case_instruction}\n"
            f"Theme Instructions: {theme_instruction}\n\n"
            "Return the outline in this JSON format only:\n"
            "[\n"
            "  {\n"
            '    "title": "Slide Title",\n'
            '    "bullets": ["Point 1", "Point 2", "Point 3"]\n'
            "  }\n"
            "]"
        )
        
        # Prepare model-specific request data
        if 'gemini' in model_config['model']:
            data = {
                "contents": [{
                    "parts": [{
                        "text": prompt
                    }]
                }],
                "generationConfig": {
                    "temperature": 0.7
                }
            }
        elif 'claude' in model_config['model']:
            data = {
                "model": model_config['model'],
                "messages": [
                    {"role": "system", "content": "You are a presentation expert."},
                    {"role": "user", "content": prompt}
                ]
            }
        else:  # ollama
            data = {
                "model": model_config['model'],
                "prompt": prompt,
                "stream": False
            }
        
        # Make the API call
        response = requests.post(
            model_config['api_url'],
            headers=headers,
            json=data,
            timeout=30
        )
        
        if response.status_code == 200:
            response_data = response.json()
            
            # Extract response based on model type
            if 'gemini' in model_config['model']:
                content = response_data.get('candidates', [{}])[0].get('content', {})
                raw_text = content.get('parts', [{}])[0].get('text', '')
            elif 'claude' in model_config['model']:
                raw_text = response_data.get('content', [{}])[0].get('text', '')
            else:  # ollama
                raw_text = response_data.get('response', '')
            
            try:
                # Try to parse the response as JSON
                result = json.loads(raw_text)
                if result and isinstance(result, list) and len(result) > 0:
                    print(f"✅ Successfully parsed JSON with {len(result)} slides")
                    return result
            except json.JSONDecodeError as e:
                print(f"⚠️ JSON parsing failed: {e}")
                return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)
        else:
            print(f"⚠️ API request failed with status code: {response.status_code}")
            return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)
            
    except Exception as e:
        print(f"⚠️ Error generating slide plan: {str(e)}")
        return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)
    summary_instructions = {
        "concise": (
            "Create short, bullet-point focused slides with minimal text. "
            "Each slide should have 3–5 key points only, written in a clear and direct style. "
            "Avoid long sentences or detailed explanations. "
            "Prioritize essential facts, keywords, or summaries for quick reading. "
            "Suitable for overviews, executive summaries, or fast presentations."
        ),
        "detailed": (
            "Create comprehensive and well-structured slides with in-depth explanations. "
            "Each slide should contain 5–8 bullet points, where each point includes supporting details. "
            "Incorporate real-world examples, case studies, or analogies when appropriate. "
            "Maintain clarity and consistency across slides, ensuring explanations are informative but not overwhelming. "
            "Suitable for detailed reports, deep-dive sessions, or professional briefings."
        ),
        "teaching": (
            "Create educational slides designed for learning and step-by-step understanding. "
            "Begin with foundational concepts and gradually build toward more complex topics. "
            "Each slide should include definitions, explanations, and at least one example or analogy. "
            "Organize information logically, highlighting key takeaways and learning points. "
            "Suitable for classrooms, training sessions, or tutorials where clarity and pedagogy are essential."
        )
    }
    
    # Get the specific instruction for the chosen level
    level_instruction = summary_instructions.get(summary_level, summary_instructions["detailed"])
    
    # Get use case and theme instructions
    case_instruction = use_case_instructions.get(use_case, "Create general purpose slides.")
    theme_instruction = theme_instructions.get(theme, "Use a neutral professional style.")
    
    try:
        # Prepare the API request
        headers = {
            "Content-Type": "application/json"
        }
        if 'api_key' in model_config:
            headers["Authorization"] = f"Bearer {model_config['api_key']}"
        
        # Prepare the prompt
        prompt = (
            f"You are a presentation expert. Create a slide plan and return ONLY valid JSON.\n\n"
            f"Create a slide plan for: \"{text_input}\"\n\n"
            f"Requirements:\n"
            f"- Number of slides: {slide_count}\n"
            f"- Summarization Level: {summary_level.upper()}\n"
            f"- Language: {language}\n"
            f"- Use Case: {use_case.upper()}\n"
            f"- Theme: {theme.upper()}\n\n"
            f"Use Case Instructions: {case_instruction}\n"
            f"Theme Instructions: {theme_instruction}\n"
            f"Summarization Instructions: {level_instruction}"
        )
        
        # Prepare model-specific request data
        if 'gemini' in model_config['model']:
            data = {
                "contents": [{
                    "parts": [{
                        "text": prompt
                    }]
                }],
                "generationConfig": {
                    "temperature": 0.7
                }
            }
        elif 'claude' in model_config['model']:
            data = {
                "model": model_config['model'],
                "messages": [
                    {"role": "system", "content": "You are a presentation expert."},
                    {"role": "user", "content": prompt}
                ]
            }
        else:  # ollama
            data = {
                "model": model_config['model'],
                "prompt": prompt,
                "stream": False
            }
        
        # Make the API call
        response = requests.post(
            model_config['api_url'],
            headers=headers,
            json=data,
            timeout=30
        )
        
        if response.status_code == 200:
            response_data = response.json()
            
            # Extract response based on model type
            if 'gemini' in model_config['model']:
                content = response_data.get('candidates', [{}])[0].get('content', {})
                raw_text = content.get('parts', [{}])[0].get('text', '')
            elif 'claude' in model_config['model']:
                raw_text = response_data.get('content', [{}])[0].get('text', '')
            else:  # ollama
                raw_text = response_data.get('response', '')
            
            try:
                # Try to parse the response as JSON
                result = json.loads(raw_text)
                if result and isinstance(result, list) and len(result) > 0:
                    print(f"✅ Successfully parsed JSON with {len(result)} slides")
                    return result
            except json.JSONDecodeError as e:
                print(f"⚠️ JSON parsing failed: {e}")
                return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)
        else:
            print(f"⚠️ API request failed with status code: {response.status_code}")
            return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)

        collected = []
        for line in response.iter_lines():
            if not line:
                continue
            try:
                obj = json.loads(line.decode("utf-8"))
                if "response" in obj:
                    collected.append(obj["response"])
            except Exception as e:
                print("⚠️ JSON chunk parse error:", e)

        raw_text = "".join(collected).strip()
        print(f"📝 Combined Ollama output for {summary_level} level:\n", raw_text)
        
        if not raw_text:
            print("⚠️ No response from Ollama, using fallback")
            return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)

        # Try multiple JSON parsing strategies
        try:
            # First try: direct JSON parsing
            result = json.loads(raw_text)
            if result and isinstance(result, list) and len(result) > 0:
                print(f"✅ Successfully parsed JSON with {len(result)} slides")
                return result
        except json.JSONDecodeError as e:
            print(f"⚠️ Direct JSON parsing failed: {e}")
            
            try:
                # Second try: extract JSON between [ ... ]
                match = re.search(r'\[.*?\]', raw_text, re.DOTALL)
                if match:
                    json_str = match.group(0)
                    print(f"🔍 Extracted JSON string: {json_str[:200]}...")
                    result = json.loads(json_str)
                    if result and isinstance(result, list) and len(result) > 0:
                        print(f"✅ Successfully extracted JSON with {len(result)} slides")
                        return result
            except Exception as e2:
                print(f"⚠️ JSON extraction failed: {e2}")
            
            try:
                # Third try: find any JSON-like structure
                json_patterns = [
                    r'\{[^{}]*"title"[^{}]*"bullets"[^{}]*\}',  # Look for objects with title and bullets
                    r'\[[^\]]*\{[^{}]*"title"[^{}]*\}[^\]]*\]',  # Look for arrays with title objects
                ]
                
                for pattern in json_patterns:
                    matches = re.findall(pattern, raw_text, re.DOTALL)
                    if matches:
                        print(f"🔍 Found JSON-like pattern: {matches[0][:200]}...")
                        # Try to clean and parse
                        cleaned = re.sub(r'[^\x20-\x7E]', '', matches[0])  # Remove non-printable chars
                        result = json.loads(cleaned)
                        if result and isinstance(result, list) and len(result) > 0:
                            print(f"✅ Successfully parsed pattern with {len(result)} slides")
                            return result
            except Exception as e3:
                print(f"⚠️ Pattern matching failed: {e3}")
        
        # Final fallback: generate a basic slide plan
        print("⚠️ All JSON parsing failed, generating fallback slide plan")
        return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)
        
    except requests.exceptions.RequestException as e:
        print(f"⚠️ Request to Ollama failed: {e}")
        return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)
    except Exception as e:
        print(f"⚠️ Unexpected error in generate_slide_plan: {e}")
        return generate_fallback_plan(text_input, slide_count, summary_level, use_case, theme)

def generate_fallback_plan(text_input, slide_count, summary_level, use_case="general", theme="corporate"):
    """Generate a detailed fallback plan when AI generation fails."""
    print(f"🔄 Generating detailed fallback plan for {slide_count} slides ({summary_level} level)")
    
    # Create a detailed fallback plan based on summary level
    plan = []
    
    # Determine content richness based on summary level
    if summary_level == "concise":
        max_bullets = 4
        content_detail = "Brief overview"
    elif summary_level == "detailed":
        max_bullets = 6
        content_detail = "Comprehensive analysis with supporting details and examples"
    elif summary_level == "teaching":
        max_bullets = 8
        content_detail = "Educational content with step-by-step explanations, definitions, and learning objectives"
    else:
        max_bullets = 6
        content_detail = "Detailed information with examples and context"
    
    # First slide - Introduction
    plan.append({
        "title": "Introduction",
        "bullets": [
            f"Topic: {text_input[:50]}...",
            "Presentation Overview",
            "Key Objectives",
            "Expected Outcomes"
        ][:max_bullets],
        "content": f"Comprehensive introduction to {text_input[:30]}... covering main themes and presentation structure"
    })
    
    # Content slides with rich content
    for i in range(1, slide_count):
        if summary_level == "teaching":
            title = f"Learning Module {i}"
            bullets = [
                f"Core Concept {i}",
                f"Definition and Explanation",
                f"Real-world Examples",
                f"Key Takeaways",
                f"Practice Questions",
                f"Common Misconceptions",
                f"Advanced Applications",
                f"Summary Points"
            ][:max_bullets]
            content = f"Comprehensive educational content for Module {i}, including detailed explanations, examples, and learning objectives designed for effective knowledge transfer and understanding."
        elif summary_level == "detailed":
            title = f"Detailed Analysis {i}"
            bullets = [
                f"Main Point {i}",
                f"Supporting Evidence",
                f"Data and Statistics",
                f"Case Study Examples",
                f"Industry Insights",
                f"Best Practices",
                f"Risk Considerations",
                f"Future Implications"
            ][:max_bullets]
            content = f"In-depth analysis of key point {i} with comprehensive supporting information, real-world examples, and detailed explanations for professional audiences."
        else:  # concise
            title = f"Key Point {i}"
            bullets = [
                f"Main point {i}",
                f"Supporting detail {i}",
                f"Example {i}",
                f"Impact assessment"
            ][:max_bullets]
            content = f"Concise overview of key point {i} with essential information and brief supporting details."
        
        plan.append({
            "title": title,
            "bullets": bullets,
            "content": content
        })
    
    return plan


# -------------------------
# PROFESSIONAL STYLING
# -------------------------
def add_title_accent(slide, theme):
    """Add a subtle accent line below the title for visual appeal."""
    try:
        if slide.shapes.title:
            title_shape = slide.shapes.title
            title_left = title_shape.left
            title_top = title_shape.top + title_shape.height
            title_width = title_shape.width
            
            # Add a subtle line below the title
            line = slide.shapes.add_connector(1, title_left, title_top + 5, title_left + title_width, title_top + 5)
            
            # Style the line based on theme
            if theme == "dark":
                line.line.color.rgb = RGBColor(255, 255, 255)
            elif theme == "minimalist":
                line.line.color.rgb = RGBColor(200, 200, 200)
            elif theme == "creative":
                line.line.color.rgb = RGBColor(142, 68, 173)
            else:  # corporate/default
                line.line.color.rgb = RGBColor(41, 128, 185)
            
            line.line.width = Pt(2)
    except Exception as e:
        print(f"⚠️ Could not add title accent: {e}")

def apply_professional_styling(slide, slide_data, template="default", summary_level="detailed", theme="corporate"):
    """Apply theme-aware, polished styling to slide content with enhanced content handling."""
    
    # -------------------------
    # 1. Background Styling
    # -------------------------
    background = slide.background
    fill = background.fill
    fill.solid()

    THEME_COLORS = {
        "dark": RGBColor(30, 30, 30),
        "minimalist": RGBColor(255, 255, 255),
        "creative": RGBColor(248, 250, 252),
        "corporate": PROFESSIONAL_COLORS['background'],
        "default": RGBColor(255, 255, 255)
    }
    fill.fore_color.rgb = THEME_COLORS.get(theme, THEME_COLORS["default"])

    # -------------------------
    # 2. Font & Size Settings Based on Summary Level
    # -------------------------
    level_font_settings = {
        "concise": {
            "title_size": Pt(40), 
            "bullet_size": Pt(18), 
            "content_size": Pt(16),
            "max_bullets": 5
        },
        "detailed": {
            "title_size": Pt(44), 
            "bullet_size": Pt(16), 
            "content_size": Pt(18),
            "max_bullets": 8
        },
        "teaching": {
            "title_size": Pt(36), 
            "bullet_size": Pt(14), 
            "content_size": Pt(16),
            "max_bullets": 10
        }
    }
    font_settings = level_font_settings.get(summary_level, level_font_settings["detailed"])

    # -------------------------
    # 3. Title Styling
    # -------------------------
    if slide.shapes.title:
        title = slide.shapes.title
        title_frame = title.text_frame
        title_frame.clear()

        title_para = title_frame.add_paragraph()
        title_para.text = slide_data.get("title", "Untitled Slide")
        title_para.font.name = FONT_SETTINGS['title']['name']
        title_para.font.size = font_settings["title_size"]
        title_para.font.bold = True
        title_para.alignment = PP_ALIGN.CENTER

        # Theme-based title colors
        TITLE_COLORS = {
            "dark": RGBColor(255, 255, 255),
            "minimalist": RGBColor(0, 0, 0),
            "creative": RGBColor(142, 68, 173),
            "corporate": PROFESSIONAL_COLORS['primary'],
            "default": PROFESSIONAL_COLORS['primary']
        }
        title_para.font.color.rgb = TITLE_COLORS.get(theme, TITLE_COLORS["default"])

        # Add title accent
        add_title_accent(slide, theme)

    # -------------------------
    # 4. Enhanced Body Content Styling
    # -------------------------
    if len(slide.placeholders) > 1:
        body = slide.placeholders[1]
        body_frame = body.text_frame
        body_frame.clear()

        bullets = slide_data.get("bullets", [])
        content_text = slide_data.get("content", "")

        if bullets:
            # Limit bullets based on summary level to prevent overcrowding
            max_bullets = font_settings["max_bullets"]
            display_bullets = bullets[:max_bullets]
            
            for i, bullet in enumerate(display_bullets):
                p = body_frame.add_paragraph()
                
                # Enhanced bullet formatting based on summary level
                if summary_level == "concise":
                    p.text = f"• {bullet}"
                elif summary_level == "detailed":
                    p.text = f"• {bullet}"
                elif summary_level == "teaching":
                    p.text = f"• {bullet}"
                
                p.font.name = FONT_SETTINGS['bullet']['name']
                p.font.size = font_settings["bullet_size"]
                p.font.bold = False
                p.level = 0

                # Theme-based text color
                if theme == "dark":
                    p.font.color.rgb = RGBColor(220, 220, 220)
                elif theme == "minimalist":
                    p.font.color.rgb = RGBColor(60, 60, 60)
                elif theme == "creative":
                    p.font.color.rgb = RGBColor(41, 128, 185)
                else:  # corporate/default
                    p.font.color.rgb = PROFESSIONAL_COLORS['text_primary']

                # Consistent spacing
                p.space_after = Pt(8 if summary_level == "detailed" else 6)
                p.space_before = Pt(4 if i > 0 else 0)

            # Add content text below bullets if available and space permits
            if content_text and summary_level in ["detailed", "teaching"]:
                content_para = body_frame.add_paragraph()
                content_para.text = f"\n{content_text}"
                content_para.font.name = FONT_SETTINGS['body']['name']
                content_para.font.size = font_settings["content_size"]
                content_para.font.color.rgb = PROFESSIONAL_COLORS['text_secondary']
                content_para.font.italic = True
                content_para.space_before = Pt(12)

        elif content_text:
            # If no bullets, display content text prominently
            p = body_frame.add_paragraph()
            p.text = content_text
            p.font.name = FONT_SETTINGS['body']['name']
            p.font.size = font_settings["content_size"]
            p.font.color.rgb = PROFESSIONAL_COLORS['text_primary'] if theme != "dark" else PROFESSIONAL_COLORS['white']
            p.font.bold = False
            p.alignment = PP_ALIGN.LEFT
        else:
            # Fallback content
            p = body_frame.add_paragraph()
            p.text = "Add your content here..."
            p.font.size = Pt(14)
            p.font.color.rgb = PROFESSIONAL_COLORS['text_secondary']
            p.font.italic = True

    # -------------------------
    # 5. Template-specific Enhancements
    # -------------------------
    if template == "modern":
        # Add subtle shadows or borders for modern look
        pass
    elif template == "minimal":
        # Ensure clean, minimal spacing
        pass

# -------------------------
# BUILD PRESENTATION
# -------------------------
def build_ppt_from_plan(plan, template="default", summary_level="detailed", theme="corporate"):
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    print(f"🎯 Building {len(plan)} slides with '{summary_level}' level in '{theme}' theme.")

    # Title Slide
    if plan:
        title_slide = prs.slides.add_slide(prs.slide_layouts[0])
        bg = title_slide.background.fill
        bg.solid()
        bg.fore_color.rgb = PROFESSIONAL_COLORS['primary']

        title = title_slide.shapes.title
        title_frame = title.text_frame
        title_frame.clear()
        t = title_frame.add_paragraph()
        t.text = "Professional Presentation"
        t.font.name = FONT_SETTINGS['title']['name']
        t.font.size = Pt(54)
        t.font.bold = True
        t.font.color.rgb = PROFESSIONAL_COLORS['white']
        t.alignment = PP_ALIGN.CENTER

        if len(plan) > 0 and 'title' in plan[0]:
            subtitle = title_slide.placeholders[1].text_frame
            subtitle.clear()
            s = subtitle.add_paragraph()
            s.text = plan[0]['title']
            s.font.name = FONT_SETTINGS['subtitle']['name']
            s.font.size = FONT_SETTINGS['subtitle']['size']
            s.font.color.rgb = PROFESSIONAL_COLORS['white']
            s.alignment = PP_ALIGN.CENTER

    # Content Slides
    for i, slide_data in enumerate(plan):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        
        # Debug: Print what we're adding to this slide
        print(f"📝 Building Slide {i+1}: '{slide_data.get('title', 'Untitled')}'")
        print(f"     Adding {len(slide_data.get('bullets', []))} bullet points")
        print(f"     Content: {slide_data.get('content', 'No content')[:80]}...")
        
        apply_professional_styling(slide, slide_data, template, summary_level, theme)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf

# -------------------------
# Flask Routes
# -------------------------
@app.route("/debug")
def debug_page():
    """Debug page for testing document upload."""
    return render_template("debug.html")

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        try:
            text_input = request.form.get("text", "").strip()
            slide_count = int(request.form.get("slides", 5))
            use_case = request.form.get("use_case", "general")
            theme = request.form.get("theme", "corporate")
            template = request.form.get("template", "default")
            summary_level = request.form.get("summary_level", "detailed")
            language = request.form.get("language", "English")
            model_name = request.form.get("ai_model", DEFAULT_MODEL)
            file = request.files.get("file")

            # Validate model selection
            if model_name not in AI_MODELS:
                print(f"⚠️ Invalid model selection: {model_name}, using {DEFAULT_MODEL}")
                model_name = DEFAULT_MODEL

            # Debug logging
            print(f"🎯 Received request:")
            print(f"   Text input length: {len(text_input)} characters")
            print(f"   Slide count: {slide_count}")
            print(f"   Use case: {use_case}")
            print(f"   Theme: {theme}")
            print(f"   Template: {template}")
            print(f"   Summary level: {summary_level}")
            print(f"   Language: {language}")
            print(f"   AI Model: {model_name} ({AI_MODELS[model_name]['name']})")
            print(f"   File uploaded: {'Yes' if file else 'No'}")

            if file and file.filename:
                print(f"📄 Processing document: {file.filename}")
                print(f"📄 File size: {len(file.read())} bytes")
                file.seek(0)  # Reset file pointer
                
                text_input = extract_text_from_document(file, file.filename)
                print(f"📄 Raw extracted text: {text_input[:200]}...")
                
                if text_input.startswith("Error") or text_input.startswith("Unsupported"):
                    print(f"❌ Document processing error: {text_input}")
                    return f"Document processing error: {text_input}", 400
                
                if not text_input or len(text_input.strip()) < 10:
                    print(f"❌ Document appears to be empty or too short: {len(text_input)} characters")
                    return "Document appears to be empty or too short for presentation generation. Please try a different document.", 400
                
                # Process the document content for better presentation generation
                original_length = len(text_input)
                text_input = process_document_content(text_input, summary_level)
                print(f"📄 Processed document: {original_length} -> {len(text_input)} characters")
                print(f"📄 Processed content preview: {text_input[:300]}...")

            if not text_input:
                return "No text provided", 400

            # Generate structured slide plan
            print(f"🚀 Generating slide plan with {summary_level} summarization...")
            
            # Try ChatGPT first, then fallback to Ollama
            # Generate slides using selected model
            print(f"🤖 Using {AI_MODELS[model_name]['name']} to generate slides...")
            plan = generate_slide_plan(text_input, slide_count, summary_level, language, use_case, theme, model_name)
            
            # If the primary model fails, fall back to another available model
            if not plan:
                fallback_models = [m for m in AI_MODELS if m != model_name]
                for fallback_model in fallback_models:
                    print(f"🔄 Primary model failed, trying {AI_MODELS[fallback_model]['name']}...")
                    plan = generate_slide_plan(text_input, slide_count, summary_level, language, use_case, theme, fallback_model)
                    if plan:
                        break
            
            # Validate the plan
            if not plan:
                print("❌ Plan is empty or None")
                return "Failed to generate slide plan. Please try again.", 500
            
            if not isinstance(plan, list):
                print(f"❌ Plan is not a list: {type(plan)}")
                return "Invalid slide plan format. Please try again.", 500
                
            if len(plan) == 0:
                print("❌ Plan has 0 slides")
                return "Generated slide plan is empty. Please try again.", 500
                
            print(f"✅ Generated {len(plan)} slides")

            # Build PPT
            print(f"🎨 Building presentation with {template} template and {theme} theme...")
            
            # Debug: Print slide plan details
            print(f"📊 Slide Plan Details:")
            for i, slide_data in enumerate(plan):
                print(f"   Slide {i+1}: '{slide_data.get('title', 'Untitled')}'")
                print(f"     Bullets: {len(slide_data.get('bullets', []))} points")
                print(f"     Content length: {len(slide_data.get('content', ''))} characters")
                if slide_data.get('content'):
                    print(f"     Content preview: {slide_data.get('content', '')[:100]}...")
            
            ppt_file = build_ppt_from_plan(plan, template, summary_level, theme)

            return send_file(
                ppt_file,
                as_attachment=True,
                download_name="presentation.pptx",
                mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation"
            )
            
        except Exception as e:
            print(f"❌ Error in presentation generation: {e}")
            import traceback
            traceback.print_exc()  # Print full stack trace for debugging
            return f"An error occurred while generating your presentation: {str(e)}", 500

    return render_template("index.html")

@app.route("/api-status")
def api_status():
    """Show current API usage and rate limiting status."""
    with rate_limit_lock:
        current_time = time.time()
        recent_calls = [call_time for call_time in call_history if current_time - call_time < 60]
        
        # Check status of each model
        model_status = {}
        for model_id, config in AI_MODELS.items():
            if 'api_key' in config:
                is_configured = config['api_key'] != 'YOUR-GEMINI-API-KEY' and config['api_key'] != 'YOUR-ANTHROPIC-API-KEY'
                model_status[model_id] = "Configured" if is_configured else "Not configured"
            else:
                # For models that don't need API key (like Ollama)
                model_status[model_id] = "Available"
        
        status = {
            "models": model_status,
            "rate_limiting": {
                "calls_in_last_minute": len(recent_calls),
                "max_calls_per_minute": max_calls_per_minute,
                "last_api_call": time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(last_api_call_time)) if last_api_call_time > 0 else "Never",
                "time_since_last_call": f"{current_time - last_api_call_time:.1f}s" if last_api_call_time > 0 else "N/A"
            }
        }
        
        return jsonify(status)

@app.route("/test-content")
def test_content():
    """Test content generation with different summary levels."""
    test_text = "Artificial Intelligence in Healthcare: Applications, Benefits, and Future Trends"
    
    results = {}
    
    for level in ["concise", "detailed", "teaching"]:
        try:
            # Test fallback plan
            fallback_plan = generate_fallback_plan(test_text, 3, level, "general", "corporate")
            
            # Test AI generation if available
            ai_plan = None
            if AI_MODELS['gemini-pro']['api_key'] != 'YOUR-GEMINI-API-KEY':
                try:
                    ai_plan = generate_slide_plan_with_chatgpt(test_text, 3, level, "English", "general", "corporate")
                except:
                    pass
            
            if not ai_plan:
                try:
                    ai_plan = generate_slide_plan(test_text, 3, level, "English", "general", "corporate")
                except:
                    pass
            
            results[level] = {
                "fallback": {
                    "slides": len(fallback_plan),
                    "sample_slide": fallback_plan[0] if fallback_plan else None
                },
                "ai_generated": {
                    "slides": len(ai_plan) if ai_plan else 0,
                    "sample_slide": ai_plan[0] if ai_plan else None
                }
            }
            
        except Exception as e:
            results[level] = {"error": str(e)}
    
    return jsonify({
        "test_text": test_text,
        "results": results,
        "recommendations": [
            "Ensure summary_level is set to 'detailed' or 'teaching' for rich content",
            "Check API keys are properly configured",
            "Verify network connectivity for AI services",
            "Use the fallback plan if AI generation fails"
        ]
    })

@app.route("/test-document", methods=["POST"])
def test_document():
    """Test document processing with uploaded file."""
    try:
        if 'file' not in request.files:
            return jsonify({"error": "No file uploaded"}), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({"error": "No file selected"}), 400
        
        print(f"🔍 Testing document: {file.filename}")
        print(f"🔍 File size: {len(file.read())} bytes")
        file.seek(0)  # Reset file pointer
        
        # Extract text from document
        extracted_text = extract_text_from_document(file, file.filename)
        print(f"🔍 Extracted text length: {len(extracted_text)}")
        print(f"🔍 Extracted text preview: {extracted_text[:200]}...")
        
        if extracted_text.startswith("Error") or extracted_text.startswith("Unsupported"):
            return jsonify({"error": extracted_text}), 400
        
        if not extracted_text or len(extracted_text.strip()) < 10:
            return jsonify({"error": "Document appears to be empty or too short for processing"}), 400
        
        # Process the content
        summary_level = request.form.get("summary_level", "detailed")
        processed_text = process_document_content(extracted_text, summary_level)
        
        # Generate a sample slide plan
        sample_plan = generate_fallback_plan(processed_text[:500], 3, summary_level, "general", "corporate")
        
        return jsonify({
            "filename": file.filename,
            "file_size": len(file.read()),
            "extracted_length": len(extracted_text),
            "processed_length": len(processed_text),
            "extracted_preview": extracted_text[:300] + "..." if len(extracted_text) > 300 else extracted_text,
            "processed_preview": processed_text[:300] + "..." if len(processed_text) > 300 else processed_text,
            "sample_slides": sample_plan,
            "supported_formats": ["PDF", "DOCX", "TXT", "RTF"],
            "status": "success"
        })
        
    except Exception as e:
        print(f"❌ Document test error: {e}")
        return jsonify({"error": f"Document processing failed: {str(e)}"}), 500

@app.route("/debug-upload", methods=["POST"])
def debug_upload():
    """Debug file upload to see what's happening."""
    try:
        print("🔍 DEBUG: File upload received")
        print(f"🔍 DEBUG: Request files: {list(request.files.keys())}")
        
        if 'file' not in request.files:
            return jsonify({"error": "No file in request", "files": list(request.files.keys())}), 400
        
        file = request.files['file']
        print(f"🔍 DEBUG: File object: {file}")
        print(f"🔍 DEBUG: Filename: {file.filename}")
        print(f"🔍 DEBUG: Content type: {file.content_type}")
        
        if file.filename == '':
            return jsonify({"error": "No file selected", "filename": file.filename}), 400
        
        # Read file content
        file_content = file.read()
        print(f"🔍 DEBUG: File size: {len(file_content)} bytes")
        print(f"🔍 DEBUG: First 100 bytes: {file_content[:100]}")
        
        file.seek(0)  # Reset for processing
        
        return jsonify({
            "filename": file.filename,
            "content_type": file.content_type,
            "file_size": len(file_content),
            "first_100_bytes": file_content[:100].decode('utf-8', errors='replace'),
            "status": "file_received"
        })
        
    except Exception as e:
        print(f"❌ DEBUG error: {e}")
        return jsonify({"error": f"Debug failed: {str(e)}"}), 500

@app.route("/review-content", methods=["POST"])
def review_content():
    """Review content using Llama3 and provide improvement suggestions."""
    try:
        data = request.get_json()
        content = data.get("content", "").strip()
        
        if not content:
            return jsonify({"error": "No content provided"}), 400
        
        # Generate content review using Llama3
        review_prompt = f"""
       Analyze the following presentation content and provide a structured evaluation with actionable insights. Specifically, include:

Content Analysis – Assess the overall length (too short, balanced, or too long), focus (on-topic or scattered), and clarity (easy to understand or needs simplification).

Improvement Suggestions – Recommend concrete edits or enhancements to make the content more concise, engaging, and impactful (e.g., simplifying jargon, adding examples, improving flow).

Presentation Tips – Suggest best practices for delivering this content effectively during a presentation, such as pacing, slide design, use of visuals, audience engagement, or storytelling techniques.
        
        Content: "{content}"
        
        Return ONLY valid JSON in this format:
        {{
            "analysis": "Brief analysis of the content",
            "suggestions": "HTML formatted list of improvement suggestions",
            "tips": "HTML formatted list of presentation tips"
        }}
        """
        
        response = requests.post(
            AI_MODELS['ollama']['api_url'],
            json={
                "model": AI_MODELS['ollama']['model'],
                "prompt": review_prompt,
                "stream": False
            }
        )
        
        if response.status_code == 200:
            try:
                # Try to parse the response as JSON
                review_data = response.json()
                if "response" in review_data:
                    # Extract the response text and try to parse it as JSON
                    response_text = review_data["response"].strip()
                    
                    # Try to find JSON in the response
                    import re
                    json_match = re.search(r'\{.*\}', response_text, re.DOTALL)
                    if json_match:
                        review_json = json.loads(json_match.group(0))
                        return jsonify(review_json)
                    else:
                        # If no JSON found, return structured fallback
                        return jsonify({
                            "analysis": f"Content analyzed: {len(content)} characters, topic-focused content",
                            "suggestions": "<ul><li>Consider adding specific examples</li><li>Break down complex concepts</li><li>Add clear structure</li></ul>",
                            "tips": "<ul><li>Start with a compelling hook</li><li>Use bullet points</li><li>Include visuals</li></ul>"
                        })
                else:
                    raise ValueError("No response in Ollama output")
                    
            except (json.JSONDecodeError, ValueError) as e:
                print(f"JSON parsing error: {e}")
                # Return fallback review data
                return jsonify({
                    "analysis": f"Content length: {len(content)} characters. Content appears to be presentation-ready.",
                    "suggestions": "<ul><li>Add specific examples to make points clearer</li><li>Consider breaking content into logical sections</li><li>Include key takeaways for audience</li></ul>",
                    "tips": "<ul><li>Create a clear introduction and conclusion</li><li>Use visual aids to support key points</li><li>Practice timing for smooth delivery</li></ul>"
                })
        else:
            return jsonify({"error": "Failed to get review from AI model"}), 500
            
    except Exception as e:
        print(f"Content review error: {e}")
        return jsonify({"error": "Internal server error"}), 500

if __name__ == "__main__":
    app.run(debug=True)
