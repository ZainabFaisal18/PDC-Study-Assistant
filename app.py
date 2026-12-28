
import streamlit as st
from google import genai
from google.genai import types

st.set_page_config(
    page_title="PDC Study Assistant",
    page_icon="📚",
    layout="wide"
)

st.title("📚 PDC Study Assistant")
st.write("Your AI-powered study companion")

# Connect Gemini AI
@st.cache_resource
def get_client():
    api_key = st.secrets["GOOGLE_API_KEY"]
    return genai.Client(api_key=api_key)

st.divider()

# PDF Upload
st.subheader("📄 Upload Study Material")

uploaded_file = st.file_uploader(
    "Upload your PDF",
    type=["pdf"]
)

if uploaded_file:
    st.success(f"Uploaded: {uploaded_file.name}")

st.divider()

# Question section
st.subheader("💬 Ask Your Question")

question = st.text_input(
    "Enter your question here:"
)

if st.button("Ask AI", type="primary"):
    if not question.strip():
        st.warning("Please enter your question.")

    else:
        try:
            with st.spinner("AI is thinking..."):

                client = get_client()

                contents = []

                if uploaded_file:
                    pdf_part = types.Part.from_bytes(
                        data=uploaded_file.getvalue(),
                        mime_type="application/pdf"
                    )
                    contents.append(pdf_part)

                prompt = f"""
                You are PDC Study Assistant.

                Answer the student's question clearly
                and in simple language.

                If a PDF is uploaded, use its content
                as the main source of your answer.

                If the answer is not in the PDF,
                clearly mention that.

                If no PDF is uploaded, answer general
                educational questions normally.

                Student's question:
                {question}
                """

                contents.append(prompt)

                response = client.models.generate_content(
                    model="gemini-3.8-flash",
                    contents=contents
                )

                answer = response.text

            st.success("Answer generated successfully!")
            st.markdown("### 📖 AI Answer")
            st.write(answer)

        except Exception as e:
            st.error(f"Something went wrong: {e}")

st.divider()
st.caption("PDC Study Assistant | Powered by Google Gemini AI")
