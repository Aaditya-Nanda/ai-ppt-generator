# 📊 AI PPT Generator

An AI-powered **PowerPoint Presentation Generator** built with **Google Gemini API**, **Pexels API**, and **Streamlit**.  
This tool automatically creates structured presentation slides, adds relevant images, and lets you **download a ready-to-use PPTX file** in just a few clicks.  

---

## 🚀 Features
- 🔑 Uses **Gemini API** to generate slide content (titles, bullet points, conclusions).  
- 🖼️ Uses **Pexels API** to fetch free stock images.  
- 📑 Automatically creates **title, content, image, and conclusion slides**.  
- 📥 One-click **download of PPTX** file.  
- ⚡ Built with **Streamlit** for an interactive web UI.  

---

## 📂 Project Workflow
1. **User Input**: Enter topic, number of slides, and API keys.  
2. **Content Generation**: Gemini generates JSON-formatted outline for slides.  
3. **Image Generation**: Pexels provides matching images.  
4. **PPT Creation**: Slides are formatted using `python-pptx`.  
5. **Download**: Final `.pptx` file is saved and available to download.  

---

## 🛠️ Installation & Setup

### 1. Clone the Repository
```bash
git clone https://github.com/Aaditya-Nanda/ai-ppt-generator.git
cd ai-ppt-generator

