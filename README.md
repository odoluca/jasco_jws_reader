# Jasco JWS Reader and Converter
This project provides a Python-based solution to read JWS (Jasco Spectroscopic Data) files, specifically designed to handle **multi-channel** data obtained from Jasco spectrometers. It converts the raw data into **CSV format** and supports processing files in **batches**.

Based on [odoluca/jasco_jws_reader](https://github.com/odoluca/jasco_jws_reader).

### Changes in this fork
- Updated `jws_to_csv.py`, `jwslib.py`, and bundled `OleFileIO_PL.py` for Python 3 compatibility.
- Updated `jws_to_csv.py` to read non-uniform X values from the `X-Data` stream (fixing constant temperature values in melting-curve files) and label axis code `0x30000301` (`805307137`) as `TEMPERATURE`.

## Features

- **Multi-Channel Support**: Reads complex JWS files containing multiple measurement channels.
- **Batch Processing**: Capable of processing multiple files efficiently.
- **CSV Conversion**: Exports raw spectroscopic data to standard CSV format for easy analysis.

## Prerequisites

Before running the script, ensure you have the following installed:

- Python 3.6+
- Required libraries (see `requirements.txt`)

## Installation

1. Clone the repository (or download the source code).
2. Install the necessary Python libraries:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

The main entry point for the application is `main.py`.

```bash
python main.py
```

### Command Line Arguments

The script supports the following command-line arguments:

- `-f` or `--file`: Path to the JWS file to process. (Default: `example.jws`)
- `-o` or `--output`: Path to the output CSV file. (Default: `output.csv`)
- `-c` or `--chunk`: Chunk size for reading the file. (Default: `10000`)

### Example

Process a specific file and save it to a different output location:

```bash
python main.py -f "path/to/your/data.jws" -o "path/to/output.csv"
```

## Data Structure

The script reads JWS files and organizes the data into a tabular format with the following columns:

- **Index**: The sequential index of the data point.
- **Wavelength**: The wavelength value (typically in nm).
- **Absorbance_Ch1, Absorbance_Ch2, ...**: Absorbance values for each channel.

## Notes

This tool was developed because standard off-the-shelf JWS readers often fail to handle **multi-channel data** or **large files** (batch processing). This script serves as a reliable alternative for researchers working with Jasco spectroscopic data.
