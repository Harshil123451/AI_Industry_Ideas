import requests
import time

def test_ollama():
    url = "http://localhost:11434/api/tags"
    try:
        response = requests.get(url, timeout=5)
        if response.status_code == 200:
            print("✅ Ollama is running!")
            print("Models:", response.json())
        else:
            print(f"❌ Error: {response.status_code}")
    except Exception as e:
        print(f"❌ Cannot connect: {e}")
        print("\n💡 Make sure you:")
        print("1. Have Ollama installed")
        print("2. Run 'ollama serve' in a terminal")
        print("3. Keep that terminal open")

if __name__ == "__main__":
    test_ollama()