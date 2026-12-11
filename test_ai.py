from openai import OpenAI

client = OpenAI()

response = client.responses.create(
    model="gpt-4.1-mini",
    input="Дай 3 определения термина Data Governance на русском языке."
)

print(response.output_text)