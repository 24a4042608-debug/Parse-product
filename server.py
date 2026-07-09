from fastapi import FastAPI, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from typing import List, Dict, Any, Optional
import os
import uvicorn

import parser_engine

app = FastAPI(title="Shopee & TikTok Mass Upload Tool")

# Enable CORS for local development
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

SCRAPED_FILE = r"data/scraped_product_20260709135424295.xlsx"
TIKTOK_TEMPLATE = r"tiktok-demo/Tiktoksellercenter_batchupload_20260709_template.xlsx"
SHOPEE_TEMPLATE = r"shoppe-demo/Shopee_mass_upload_2026-07-09_basic_template.xlsx"
RESULT_DIR = r"result"

class VariationUpdate(BaseModel):
    variation_1_name: str
    variation_1_value: str
    variation_1_image: Optional[str] = ""
    variation_2_name: str
    variation_2_value: str
    price: int
    stock: int
    sku: str

class ProductUpdate(BaseModel):
    id: str
    name: str
    description: str
    base_sku: str
    category_shopee: str
    category_tiktok: str
    brand_tiktok: str
    weight_g: int
    length_cm: int
    width_cm: int
    height_cm: int
    shipping_shopee: Dict[str, str]
    images: List[str]
    variations: List[VariationUpdate]

@app.get("/api/products")
def get_products():
    try:
        if not os.path.exists(SCRAPED_FILE):
            raise HTTPException(status_code=404, detail="Scraped products Excel file not found.")
        products = parser_engine.parse_scraped_file(SCRAPED_FILE)
        return products
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/metadata")
def get_metadata():
    try:
        tiktok_meta = parser_engine.load_tiktok_metadata(TIKTOK_TEMPLATE)
        shopee_meta = parser_engine.load_shopee_metadata(SHOPEE_TEMPLATE)
        return {
            "tiktok_categories": tiktok_meta["categories"],
            "tiktok_brands": tiktok_meta["brands"],
            "shopee_categories": shopee_meta["categories"]
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/export")
def export_products(products: List[ProductUpdate]):
    try:
        if not os.path.exists(RESULT_DIR):
            os.makedirs(RESULT_DIR, exist_ok=True)
            
        # Convert Pydantic models to dict for the parser engine
        products_dict = [p.model_dump() for p in products]
        
        tiktok_out = os.path.join(RESULT_DIR, "Tiktoksellercenter_batchupload_output.xlsx")
        shopee_out = os.path.join(RESULT_DIR, "Shopee_mass_upload_output.xlsx")
        
        parser_engine.export_to_tiktok(products_dict, TIKTOK_TEMPLATE, tiktok_out)
        parser_engine.export_to_shopee(products_dict, SHOPEE_TEMPLATE, shopee_out)
        
        return {
            "success": True,
            "message": "Export completed successfully",
            "tiktok_file": "Tiktoksellercenter_batchupload_output.xlsx",
            "shopee_file": "Shopee_mass_upload_output.xlsx"
        }
    except Exception as e:
        import traceback
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/download/tiktok")
def download_tiktok():
    file_path = os.path.join(RESULT_DIR, "Tiktoksellercenter_batchupload_output.xlsx")
    if os.path.exists(file_path):
        return FileResponse(file_path, filename="Tiktoksellercenter_batchupload_output.xlsx")
    raise HTTPException(status_code=404, detail="TikTok output file not found. Export first.")

@app.get("/api/download/shopee")
def download_shopee():
    file_path = os.path.join(RESULT_DIR, "Shopee_mass_upload_output.xlsx")
    if os.path.exists(file_path):
        return FileResponse(file_path, filename="Shopee_mass_upload_output.xlsx")
    raise HTTPException(status_code=404, detail="Shopee output file not found. Export first.")

@app.get("/", response_class=HTMLResponse)
def get_index():
    index_path = "index.html"
    if os.path.exists(index_path):
        with open(index_path, "r", encoding="utf-8") as f:
            return f.read()
    return "<h1>Web UI not found. Make sure index.html is in the project directory.</h1>"

if __name__ == "__main__":
    print("Starting Shopee & TikTok Mass Upload Tool on http://127.0.0.1:8000")
    uvicorn.run(app, host="127.0.0.1", port=8000)
