#!/bin/bash

# PowerPoint to Black & White PDF Converter
# Installation and execution script

echo "PowerPoint to Black & White PDF Converter"
echo "========================================="
echo

# Check if Python 3 is installed
if ! command -v python3 &> /dev/null; then
    echo "Error: Python 3 is not installed. Please install Python 3 first."
    exit 1
fi

echo "Installing required Python packages..."
pip3 install -r requirements.txt

if [ $? -eq 0 ]; then
    echo "✓ Packages installed successfully"
    echo
    echo "Running PowerPoint to PDF converter..."
    echo
    python3 ppt_to_bw_pdf_converter.py
else
    echo "✗ Failed to install packages. Please check the error messages above."
    exit 1
fi
