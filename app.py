import streamlit as st
import pandas as pd
from PIL import Image
import io
import base64
from openai import OpenAI
from openpyxl import load_workbook
from datetime import datetime

st.set_page_config(page_title="Newspaper Classified Ad Extractor", layout="wide")

st.title("📰 Newspaper Ad Extractor to Excel (Powered by ChatGPT)")
st.write("Apni original Webapp.xlsx file aur highlighted newspaper ki picture upload karen.")

# OpenAI API Key Input
api_key = st.sidebar.text_input("OpenAI API Key Yahan Dalein", type="password")

# Files Uploader
excel_file = st.file_uploader("📁 Select Webapp.xlsx File", type=["xlsx"])
uploaded_image = st.file_uploader("📸 Newspaper Ki Highlighted Photo Upload Karen", type=["jpg", "jpeg", "png"])

# Function to encode image to base64 for ChatGPT
def encode_image(uploaded_file):
    return base64.b64encode(uploaded_file.getvalue()).decode('utf-8')

if excel_file and uploaded_image and api_key:
    # Initialize OpenAI Client
    client = OpenAI(api_key=api_key)
    
    # Image display
    image = Image.open(uploaded_image)
    st.image(image, caption="Uploaded Newspaper Clip", width=400)
    
    # Save temporary Excel file
    with open("temp_webapp.xlsx", "wb") as f:
        f.write(excel_file.getbuffer())
        
    if st.button("🚀 Process Image with ChatGPT"):
        st.info("ChatGPT image ko analyze aur translate kar raha hai, please wait...")
        
        try:
            base64_image = encode_image(uploaded_image)
            
            # System prompt to guide ChatGPT
            prompt = """
            You are an expert real estate data extractor for a newspaper in Pakistan. 
            Analyze the uploaded image. The user has highlighted ads with specific colors.
            Identify the highlighted ads and classify them based on these exact rules:
            1. Pink Highlight -> Category: Shop
            2. Orange Highlight -> Category: Flat
            3. House/Green Highlight -> Category: House
            4. Light Green Highlight -> Category: Plot

            For each highlighted ad, read the Urdu text, translate it into English, and extract the details in this exact pipe-separated format (one row per ad):
            Category | Location | Res/Com | Size | Number | Block | Scheme | Agency Name | Agency Number | Newspaper

            Rules for extraction:
            - Category must be exactly one of these: Shop, Flat, House, Plot (based on the highlight color).
            - Res/Com: Use 'Res' for residential, 'Com' for commercial. For Shop, it is usually 'Com'.
            - Size: Extract square yards (Sqyd) or square feet (Sqft) as numbers only.
            - Number: Plot No, Flat No, or House No.
            - Newspaper: Identify if it is 'Jasarat' or 'Jung' or write 'Unknown'.
            
            Provide ONLY the raw lines of data, no conversation, no markdown table. Example format:
            Shop | Gulshan-e-Iqbal | Com | 120 | B-12 | Block 13-D | Scheme 24 | Al-Makkah Estate | 03001234567 | Jasarat
            """
            
            # Calling ChatGPT Vision API
            response = client.chat.completions.create(
                model="gpt-4o",
                messages=[
                    {
                        "role": "user",
                        "content": [
                            {"type": "text", "text": prompt},
                            {
                                "type": "image_url",
                                "image_url": {
                                    "url": f"data:image/jpeg;base64,{base64_image}"
                                }
                            }
                        ]
                    }
                ],
                max_tokens=1000
            )
            
            gpt_output = response.choices[0].message.content
            st.subheader("ChatGPT Raw Output:")
            st.text(gpt_output)
            
            # Excel Updating Logic
            wb = load_workbook("temp_webapp.xlsx")
            today_date = datetime.today().strftime('%Y-%m-%d')
            
            rows_added = 0
            lines = gpt_output.strip().split("\n")
            
            for line in lines:
                if "|" in line:
                    parts = [p.strip() for p in line.split("|")]
                    if len(parts) >= 10:
                        category = parts[0] # Shop, Flat, House, Plot
                        
                        # Check if sheet exists
                        if category in wb.sheetnames:
                            ws = wb[category]
                            
                            # Construct row according to your exact excel columns
                            # Date, Location, [Type], Res/Com, Size, No, Block, Scheme, Agency Name, Agency Number, Newspaper
                            new_row = [
                                today_date,     # Date
                                parts[1],       # Location
                                "Yes",          # Property column identifier (Shop/Flat/House/Plot active)
                                parts[2],       # Res/Com
                                parts[3],       # Size (Sqft/Sqyd)
                                parts[4],       # Plot/Flat/House No
                                parts[5],       # Block
                                parts[6],       # Scheme
                                parts[7],       # Agency Name
                                parts[8],       # Agency Number
                                parts[9]        # Jasarat / Jung
                            ]
                            
                            ws.append(new_row)
                            rows_added += 1
            
            if rows_added > 0:
                wb.save("temp_webapp.xlsx")
                st.success(f"🎉 Mubarak ho! ChatGPT ne successfully {rows_added} ads extract karke aapki Excel sheet me save kar diye hain.")
                
                # Download Button for the updated Excel
                with open("temp_webapp.xlsx", "rb") as file:
                    st.download_button(
                        label="📥 Updated Excel File Download Karen",
                        data=file,
                        file_name="Webapp_Updated.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
            else:
                st.error("ChatGPT output format match nahi hua ya sheet name galat hai.")
                
        except Exception as e:
            st.error(f"Koi error aaya hai: {e}")

elif not api_key:
    st.warning("Please left sidebar me apni OpenAI API Key enter karen.")
