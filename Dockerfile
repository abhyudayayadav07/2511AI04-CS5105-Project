# Use a lightweight Python base image
FROM python:3.9-slim

# Set working directory inside the container
WORKDIR /app

# Copy all files from your project folder to the container
COPY . .

# Install necessary libraries
# We include openpyxl for reading Excel, xlsxwriter for writing Excel, and reportlab for PDFs
RUN pip install --no-cache-dir pandas openpyxl xlsxwriter reportlab

# Define the default command to execute the full pipeline
# 1. Run seating logic to generate Excel files
# 2. Run attendance generator to create PDFs
CMD ["sh", "-c", "python seating_logic.py && python attendance_generator.py"]