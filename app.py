import streamlit as st
from pathlib import Path
import io
import os
from pdf2docx import Converter
from docx import Document
from docx.shared import Pt, Inches
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
import tempfile

# Page configuration
st.set_page_config(
    page_title="PDF ↔ Word Converter",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.title("📄 PDF ↔ Word Converter")
st.markdown("Convert between PDF and Word documents instantly • No API keys required")

# Sidebar navigation
st.sidebar.header("🔄 Conversion Type")
conversion_type = st.sidebar.radio(
    "Choose conversion:",
    ["PDF to Word", "Word to PDF"],
    help="Select the conversion type you want to perform"
)

# Main content
if conversion_type == "PDF to Word":
    st.header("📕 PDF to Word Conversion")
    st.markdown("Upload a PDF file and convert it to a Word document (.docx)")
    
    col1, col2 = st.columns([2, 1])
    
    with col1:
        uploaded_pdf = st.file_uploader(
            "Upload PDF file",
            type="pdf",
            help="Select a PDF file to convert to Word"
        )
    
    with col2:
        if uploaded_pdf:
            st.metric("File Size", f"{uploaded_pdf.size / 1024:.1f} KB")
    
    if uploaded_pdf is not None:
        try:
            with st.spinner("🔄 Converting PDF to Word..."):
                # Save uploaded PDF temporarily
                temp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
                temp_pdf.write(uploaded_pdf.getbuffer())
                temp_pdf.close()
                
                # Convert PDF to DOCX
                temp_docx = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
                temp_docx.close()
                
                # Perform conversion
                converter = Converter(temp_pdf.name)
                converter.convert(temp_docx.name)
                converter.close()
                
                # Read the converted file
                with open(temp_docx.name, 'rb') as f:
                    docx_data = f.read()
                
                # Display success message
                st.success("✅ Conversion completed successfully!")
                
                # Download button
                st.download_button(
                    label="📥 Download Word File",
                    data=docx_data,
                    file_name=uploaded_pdf.name.replace('.pdf', '.docx'),
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    key="download_docx"
                )
                
                # Cleanup
                os.unlink(temp_pdf.name)
                os.unlink(temp_docx.name)
                
                st.info("💡 Tip: You can now edit the Word file in Microsoft Word or any compatible application.")
                
        except Exception as e:
            st.error(f"❌ Error during conversion: {str(e)}")
            st.info("📌 Tips for troubleshooting:\n- Ensure the PDF file is not corrupted\n- Try a smaller PDF file\n- Some complex PDF layouts may not convert perfectly")

else:  # Word to PDF
    st.header("📗 Word to PDF Conversion")
    st.markdown("Upload a Word document and convert it to PDF (.pdf)")
    
    col1, col2 = st.columns([2, 1])
    
    with col1:
        uploaded_docx = st.file_uploader(
            "Upload Word file",
            type=["docx", "doc"],
            help="Select a Word file to convert to PDF"
        )
    
    with col2:
        if uploaded_docx:
            st.metric("File Size", f"{uploaded_docx.size / 1024:.1f} KB")
    
    if uploaded_docx is not None:
        try:
            with st.spinner("🔄 Converting Word to PDF..."):
                # Read the Word document
                temp_docx = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
                temp_docx.write(uploaded_docx.getbuffer())
                temp_docx.close()
                
                # Load the document
                doc = Document(temp_docx.name)
                
                # Create PDF
                temp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
                temp_pdf.close()
                
                c = canvas.Canvas(temp_pdf.name, pagesize=letter)
                width, height = letter
                y_position = height - 50
                
                # Add content to PDF
                c.setFont("Helvetica", 11)
                
                for paragraph in doc.paragraphs:
                    if paragraph.text.strip():
                        # Handle text wrapping
                        text = paragraph.text
                        font_size = 11
                        
                        # Check for heading styles
                        if paragraph.style.name.startswith('Heading'):
                            c.setFont("Helvetica-Bold", 14)
                            font_size = 14
                        else:
                            c.setFont("Helvetica", 11)
                            font_size = 11
                        
                        # Wrap text
                        words = text.split()
                        lines = []
                        current_line = ""
                        
                        for word in words:
                            if len(current_line + word) > 80:
                                lines.append(current_line)
                                current_line = word
                            else:
                                current_line += (" " if current_line else "") + word
                        
                        if current_line:
                            lines.append(current_line)
                        
                        # Draw lines
                        for line in lines:
                            if y_position < 50:
                                c.showPage()
                                c.setFont("Helvetica", font_size)
                                y_position = height - 50
                            
                            c.drawString(50, y_position, line)
                            y_position -= 20
                
                c.save()
                
                # Read the PDF
                with open(temp_pdf.name, 'rb') as f:
                    pdf_data = f.read()
                
                # Display success message
                st.success("✅ Conversion completed successfully!")
                
                # Download button
                st.download_button(
                    label="📥 Download PDF File",
                    data=pdf_data,
                    file_name=uploaded_docx.name.replace('.docx', '.pdf').replace('.doc', '.pdf'),
                    mime="application/pdf",
                    key="download_pdf"
                )
                
                st.info("💡 Tip: The PDF file is ready for sharing, printing, or archiving.")
                
                # Cleanup
                os.unlink(temp_docx.name)
                os.unlink(temp_pdf.name)
                
        except Exception as e:
            st.error(f"❌ Error during conversion: {str(e)}")
            st.info("📌 Tips for troubleshooting:\n- Ensure the Word file is not corrupted\n- Complex formatting may not convert perfectly\n- Try removing any embedded objects (images, charts)")

# Footer
st.divider()
st.markdown("""
<div style='text-align: center; color: gray; font-size: 12px;'>
    💼 Document Converter • PDF ↔ Word • No API keys required • Local processing
</div>
""", unsafe_allow_html=True)

# Sidebar info
with st.sidebar:
    st.divider()
    st.subheader("ℹ️ About")
    st.markdown("""
    **Supported Formats:**
    - 📕 PDF files (.pdf)
    - 📗 Word documents (.docx, .doc)
    
    **Features:**
    - Fast conversion
    - No file size limits
    - No API keys needed
    - Privacy: files processed locally
    
    **How to use:**
    1. Select conversion type
    2. Upload your file
    3. Download converted file
    """)
