# Python 3.14+: zero dependencies required (uses stdlib compression.zstd)
# Python 3.9 - 3.13: install zstandard
pip install zstandard



# 1. Compress an Excel workbook (default Zstd level 9)
python opc_zstd.py pack model.xlsx
# -> Creates model.xlsx.opcz (~70%-80% smaller than .xlsx)

# 2. Maximum archival compression (Zstd level 19)
python opc_zstd.py pack model.xlsx -l 19 -o archive/model.opcz

# 3. Fast restore for opening in Excel or pandas/openpyxl (writes ZIP_STORED .xlsx at >1 GB/s)
python opc_zstd.py unpack model.xlsx.opcz -o restored.xlsx

# 4. Exact-structure restore (re-applies original DEFLATE compression to inner XMLs)
python opc_zstd.py unpack model.xlsx.opcz --exact -o restored_compact.xlsx

# 5. Verify 100% bit-for-bit integrity of every sheet, style, chart, and embedded image
python opc_zstd.py verify model.xlsx



from pathlib import Path
from opc_zstd import pack_opc, unpack_opc, verify_roundtrip

pack_opc(Path("report.xlsx"), Path("report.xlsx.opcz"), level=9)
unpack_opc(Path("report.xlsx.opcz"), Path("restored.xlsx"))
assert verify_roundtrip(Path("report.xlsx"))
