# 🏭 AI Industry Ideas

> **Brainstorm startup ideas, product concepts, and AI-powered solutions across any industry — all running locally with Ollama.**

![Python](https://img.shields.io/badge/Python-3.8+-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Ollama](https://img.shields.io/badge/Ollama-Local%20AI-black?style=for-the-badge&logo=ollama&logoColor=white)
![ttkbootstrap](https://img.shields.io/badge/ttkbootstrap-GUI-5C2D91?style=for-the-badge&logo=windows&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green?style=for-the-badge)

---

## 📌 Overview

**AI Industry Ideas** is a desktop application that uses locally-running AI models (via [Ollama](https://ollama.com)) to generate creative startup ideas, product concepts, and AI-powered innovation opportunities across a wide range of industries.

Whether you're an entrepreneur, student, or just curious — pick an industry, describe your interest, and let AI do the brainstorming for you. No internet required. No API keys. 100% local.



---

## ✨ Features

- 🏢 **Multi-industry support** — Generate ideas across healthcare, finance, agriculture, education, logistics, and more
- 🤖 **Powered by Ollama** — Run LLMs locally (Llama 3, Mistral, Gemma, etc.)
- 💡 **Idea generation modes** — Startup ideas, product concepts, and AI use cases
- 🎨 **Clean desktop UI** — Built with `ttkbootstrap` for a modern, themed interface
- ⚡ **Fully offline** — No data leaves your machine

---

## 🚀 Getting Started

### Prerequisites

Make sure you have the following installed:

- [Python 3.8+](https://www.python.org/downloads/)
- [Ollama](https://ollama.com/download) — for running local AI models

### 1. Clone the Repository

```bash
git clone https://github.com/harshil123451/ai-industry-ideas.git
cd ai-industry-ideas
```

### 2. Install Dependencies

```bash
pip install -r requirements.txt
```

Or manually:

```bash
pip install ttkbootstrap requests
```

### 3. Pull an Ollama Model

```bash
ollama pull llama3
```

> You can also use `mistral`, `gemma`, `phi3`, or any other model from [ollama.com/library](https://ollama.com/library)

### 4. Start Ollama

```bash
ollama serve
```

### 5. Run the App

```bash
python ideas_ai_gui.py
```

---

## 🗂️ Project Structure

```
ai-industry-ideas/
│
├── excel.py               # Just for terminal work 
├── ideas_ai_gui.py            # ttkbootstrap GUI
├── ollama.py      # TO check if Ollama is working or not 
│   
├── requirements.txt
└── README.md

---

## ⚙️ Configuration

You can configure the app by editing the relevant settings in `main.py` or `core/generator.py`:

| Setting | Default | Description |
|---|---|---|
| `OLLAMA_MODEL` | `llama3` | The Ollama model to use |
| `OLLAMA_HOST` | `http://localhost:11434` | Ollama server URL |
| `MAX_TOKENS` | `512` | Max response length |

---

## 🏭 Supported Industries

The app can generate ideas across industries including (but not limited to):

- 🏥 Healthcare & MedTech
- 🌾 Agriculture & Food Tech
- 🏦 Finance & FinTech
- 🎓 Education & EdTech
- 🚚 Logistics & Supply Chain
- 🛍️ Retail & E-Commerce
- 🏗️ Construction & Real Estate
- ⚡ Energy & CleanTech
- 🎮 Gaming & Entertainment
- 🤖 Robotics & Manufacturing

---

## 🛠️ Tech Stack

| Technology | Purpose |
|---|---|
| Python | Core application logic |
| ttkbootstrap | Modern desktop GUI |
| Ollama | Local LLM inference |
| requests | HTTP communication with Ollama API |

---

## 🤝 Contributing

Contributions are welcome! Here's how to get started:

1. Fork the repository
2. Create a new branch (`git checkout -b feature/your-feature`)
3. Commit your changes (`git commit -m 'Add some feature'`)
4. Push to the branch (`git push origin feature/your-feature`)
5. Open a Pull Request

---

## 📄 License

This project is licensed under the MIT License — see the [LICENSE](LICENSE) file for details.

---

## 👤 Author

**K** — Engineering student passionate about AI, embedded systems & building cool things 🚀

- GitHub: [@harshil123451](https://github.com/harshil123451)

---

> 💬 *"The best way to have a good idea is to have lots of ideas." — Linus Pauling*
