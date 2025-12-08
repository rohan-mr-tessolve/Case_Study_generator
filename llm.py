import os  
from openai import AzureOpenAI
  
# Load environment variables  
OPENAI_API_VERSION = os.getenv("OPENAI_API_VERSION")  
AZURE_OPENAI_API_KEY = os.getenv("AZURE_OPENAI_API_KEY")  
AZURE_OPENAI_ENDPOINT = os.getenv("AZURE_OPENAI_ENDPOINT")  
Temperature = float(os.getenv("Temperature","0.5"))  
Top_P = float(os.getenv("Top_P", "0.9"))  
Max_Tokens = int(os.getenv("Max_Tokens", "4096"))  
  
def normalize_text(text):  
    """  
    Normalize text by removing extra spaces, normalizing punctuation, and ensuring consistent formatting.  
    """  
    text = text.strip()  
    text = ' '.join(text.split())  
    return text  
  
def invoke_model(prompt):  
    try:  
        # Normalize the prompt  
        normalized_prompt = normalize_text(prompt)  
  
        llm = AzureOpenAI(  
            api_version=OPENAI_API_VERSION,  
            azure_endpoint=AZURE_OPENAI_ENDPOINT,  
            azure_deployment="gpt-4.1",  
            api_key=AZURE_OPENAI_API_KEY  
        )  
  
        output = llm.chat.completions.create(  
            model="<ignored>",  
            messages=[{"role": "user", "content": normalized_prompt}],  
            max_tokens=Max_Tokens,  
            top_p=Top_P,  
            temperature=Temperature,  
        )  
          
        response = output.choices[0].message.content.strip()  
        return response  
    except Exception as e:  
        return None  
