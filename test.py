import requests
import json
import random
import time
import argparse
from typing import List, Optional

class IdeaGenerator:
    def __init__(self, model: str = None, base_url: str = "http://localhost:11434"):
        """
        Initialize the Idea Generator with Ollama
        """
        self.base_url = base_url.rstrip('/')
        self.api_url = f"{self.base_url}/api/generate"
        self.model = model

        # Check available models
        self.available_models = self.get_available_models()

        if not self.available_models:
            print("❌ No models available!")
            print("💡 Pull a model with: ollama pull llama2")
            print("   Or try: ollama pull mistral (smaller, faster)")
            return

        print(f"📦 Available models: {', '.join(self.available_models)}")

        # Set default model if not specified
        if not self.model:
            # Try to find a local model first
            local_models = [m for m in self.available_models if ':cloud' not in m]
            if local_models:
                self.model = local_models[0]
                print(f"🤖 Using local model: {self.model}")
            elif self.available_models:
                self.model = self.available_models[0]
                print(f"☁️ Using cloud model: {self.model}")
                print("⚠️ Note: Cloud models require internet and may have usage limits")
            else:
                print("❌ No models available!")
                return

        elif self.model not in self.available_models:
            print(f"⚠️ Model '{self.model}' not found!")
            print(f"💡 Available models: {', '.join(self.available_models)}")
            print(f"💡 Try: ollama pull {self.model}")
            # Use first available model as fallback
            if self.available_models:
                self.model = self.available_models[0]
                print(f"🔄 Using fallback model: {self.model}")

    def get_available_models(self) -> List[str]:
        """Get list of available models from Ollama"""
        try:
            response = requests.get(f"{self.base_url}/api/tags", timeout=5)
            if response.status_code == 200:
                models_data = response.json().get('models', [])
                return [model['name'] for model in models_data]
            return []
        except:
            return []

    def generate_idea(self, prompt: str, system_prompt: str = None, temperature: float = 0.7) -> str:
        """
        Generate an idea using Ollama
        """
        try:
            payload = {
                "model": self.model,
                "prompt": prompt,
                "system": system_prompt if system_prompt else "",
                "options": {
                    "temperature": temperature,
                    "top_p": 0.9,
                    "num_predict": 512
                },
                "stream": False
            }

            print(f"⚡ Generating with {self.model}...")
            start_time = time.time()

            response = requests.post(
                self.api_url,
                json=payload,
                headers={"Content-Type": "application/json"},
                timeout=60
            )

            elapsed = time.time() - start_time

            if response.status_code == 200:
                result = response.json()
                response_text = result.get('response', '').strip()
                print(f"✅ Generated in {elapsed:.1f}s")
                return response_text
            else:
                return f"❌ Error {response.status_code}: {response.text}"

        except requests.exceptions.ConnectionError:
            return "❌ Cannot connect to Ollama. Make sure 'ollama serve' is running."
        except Exception as e:
            return f"❌ Error: {str(e)}"

    def generate_business_idea(self, industry: str = None, budget: str = "low"):
        """Generate business ideas"""
        system_prompt = "You are a creative business strategist. Generate innovative, practical business ideas."

        prompt = f"Generate a creative business idea"
        if industry:
            prompt += f" in the {industry} industry"
        if budget:
            prompt += f" with a {budget} budget"
        prompt += ". Include: 1) Business name, 2) Core concept, 3) Target market, 4) Revenue model, 5) Why it's unique"

        return self.generate_idea(prompt, system_prompt, temperature=0.8)

    def generate_project_idea(self, technology: str = None, difficulty: str = "beginner"):
        """Generate coding/tech project ideas"""
        system_prompt = "You are an experienced software developer. Generate practical coding project ideas."

        prompt = f"Generate a {difficulty}-level coding project idea"
        if technology:
            prompt += f" using {technology}"
        prompt += ". Include: 1) Project name, 2) Brief description, 3) Key features, 4) Technologies needed, 5) Learning outcomes"

        return self.generate_idea(prompt, system_prompt, temperature=0.7)

    def generate_creative_idea(self, category: str = None):
        """Generate creative/artistic ideas"""
        system_prompt = "You are a creative director. Generate inspiring, unique creative ideas."

        categories = ["art", "writing", "music", "design", "film", "photography", "performance"]
        if not category:
            category = random.choice(categories)

        prompt = f"Generate a creative {category} project idea. Make it innovative and inspiring."

        return self.generate_idea(prompt, system_prompt, temperature=0.9)

    def quick_test(self):
        """Quick test to see if generation works"""
        print("\n🧪 Quick test...")
        result = self.generate_idea("Hello! Say 'Idea Generator is working!' if you can read this.")
        print(f"Test result: {result[:100]}...")
        return "Error" not in result

    def interactive_mode(self):
        """Run interactive idea generation session"""
        if not hasattr(self, 'model') or not self.model:
            print("❌ No model available. Cannot start interactive mode.")
            return

        print("\n" + "="*50)
        print("🤖 CREATIVE IDEA GENERATOR")
        print(f"📝 Using: {self.model}")
        print("="*50)

        # Quick test
        if not self.quick_test():
            print("\n❌ Generation test failed!")
            print("💡 If using cloud model, make sure you have internet connection")
            return

        while True:
            print("\n" + "="*50)
            print("Select idea type:")
            print("1. Business Idea 💼")
            print("2. Tech Project 💻")
            print("3. Creative Project 🎨")
            print("4. Random Prompt 🎲")
            print("5. Custom Prompt ✨")
            print("6. Change Model 🔄")
            print("0. Exit 🚪")

            try:
                choice = input("\nEnter choice (0-6): ").strip()

                if choice == "0":
                    print("\n👋 Goodbye! Keep creating!")
                    break

                elif choice == "1":
                    industry = input("Industry (press Enter for any): ") or None
                    budget = input("Budget (low/medium/high, press Enter for low): ") or "low"
                    print("\n" + "🤔 Generating business idea..." + "\n" + "-"*40)
                    idea = self.generate_business_idea(industry, budget)
                    print(f"\n{idea}")

                elif choice == "2":
                    tech = input("Technology (e.g., Python, press Enter for any): ") or None
                    level = input("Level (beginner/intermediate/advanced, press Enter for beginner): ") or "beginner"
                    print("\n" + "💻 Generating project idea..." + "\n" + "-"*40)
                    idea = self.generate_project_idea(tech, level)
                    print(f"\n{idea}")

                elif choice == "3":
                    category = input("Category (art/writing/music/design/film, press Enter for random): ") or None
                    print("\n" + "🎨 Generating creative idea..." + "\n" + "-"*40)
                    idea = self.generate_creative_idea(category)
                    print(f"\n{idea}")

                elif choice == "4":
                    prompts = [
                        "Give me a simple app idea that could help students",
                        "What's an innovative way to reduce food waste?",
                        "Invent a new type of social media platform",
                        "Suggest a fun weekend DIY project",
                        "Create a concept for a board game about space exploration",
                        "Design a unique restaurant theme",
                        "Propose a new fitness trend",
                        "Imagine a futuristic transportation method",
                        "Come up with a creative writing prompt",
                        "Generate an idea for a viral TikTok video"
                    ]
                    prompt = random.choice(prompts)
                    print(f"\n🎲 Random prompt: {prompt}")
                    print("-"*40)
                    idea = self.generate_idea(prompt, temperature=0.8)
                    print(f"\n{idea}")

                elif choice == "5":
                    prompt = input("\nEnter your custom prompt: ")
                    temp = input("Creativity (0.0-1.0, press Enter for 0.7): ") or "0.7"
                    print("\n" + "✨ Generating..." + "\n" + "-"*40)
                    idea = self.generate_idea(prompt, temperature=float(temp))
                    print(f"\n{idea}")

                elif choice == "6":
                    print(f"\nCurrent model: {self.model}")
                    print(f"Available models: {', '.join(self.available_models)}")
                    new_model = input("\nEnter new model name (or press Enter to keep current): ").strip()
                    if new_model:
                        if new_model in self.available_models:
                            self.model = new_model
                            print(f"✅ Switched to: {self.model}")
                        else:
                            print(f"❌ Model '{new_model}' not available!")

                else:
                    print("❌ Invalid choice!")

                if choice != "0":
                    input("\nPress Enter to continue...")

            except KeyboardInterrupt:
                print("\n\n👋 Goodbye!")
                break
            except Exception as e:
                print(f"❌ Error: {e}")

def main():
    parser = argparse.ArgumentParser(description="Creative Idea Generator using Ollama")
    parser.add_argument("--model", help="Ollama model to use (default: first available)")
    parser.add_argument("--url", default="http://localhost:11434", help="Ollama API URL")
    parser.add_argument("--test", action="store_true", help="Test only")

    args = parser.parse_args()

    print("="*50)
    print("🚀 IDEA GENERATOR")
    print("="*50)

    generator = IdeaGenerator(model=args.model, base_url=args.url)

    if args.test:
        return

    generator.interactive_mode()

if __name__ == "__main__":
    main()