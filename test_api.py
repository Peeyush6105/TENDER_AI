
import os
from dotenv import load_dotenv
from groq import Groq

print("Step 1: Starting API test...")

load_dotenv()
print("Step 2: .env file loaded")

api_key = os.getenv("GROQ_API_KEY")

if not api_key:
    print("ERROR: GROQ_API_KEY not found in .env")
    exit()

print("Step 3: API key found")

try:
    client = Groq(api_key=api_key)

    print("Step 4: Sending request to Groq...")

    response = client.chat.completions.create(
        model="openai/gpt-oss-120b",
        messages=[
            {
                "role": "user",
                "content": "Reply with exactly: TenderAI API connected successfully!"
            }
        ],
        temperature=0
    )

    print("Step 5: API response received")
    print(response.choices[0].message.content)

except Exception as e:
    print("API ERROR:", str(e))
