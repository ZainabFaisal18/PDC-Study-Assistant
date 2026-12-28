import streamlit as st

st.set_page_config(
    page_title="PDC Study Assistant",
    page_icon="📚",
    layout="wide"
)

st.title("📚 PDC Study Assistant")
st.write("Your AI-powered study companion")

st.subheader("Upload Study Material")

uploaded_file = st.file_uploader(
    "Upload your PDF",
    type=["pdf"]
)

if uploaded_file:
    st.success(f"Uploaded: {uploaded_file.name}")

st.divider()

st.subheader("Ask Your Question")

question = st.text_input(
    "Enter your question here:"
)

if st.button("Ask AI"):
    if question:
        st.info("AI response will appear here.")
    else:
        st.warning("Please enter a question.")