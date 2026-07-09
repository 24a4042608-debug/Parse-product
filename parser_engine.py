import pandas as pd
import openpyxl
import os
import re
import unicodedata
from bs4 import BeautifulSoup

def remove_accents(input_str):
    if not input_str or pd.isna(input_str):
        return ""
    input_str = str(input_str)
    nfkd_form = unicodedata.normalize('NFKD', input_str)
    only_ascii = nfkd_form.encode('ASCII', 'ignore').decode('ASCII')
    only_ascii = only_ascii.replace('đ', 'd').replace('Đ', 'D')
    return only_ascii

def make_sku_safe(text):
    if not text:
        return "VAR"
    text = remove_accents(text)
    text = re.sub(r'[^a-zA-Z0-9]', '', text)
    return text.upper()

def clean_option(opt):
    if not opt or pd.isna(opt):
        return ""
    opt = str(opt).strip()
    opt = opt.strip("-")
    if "----" in opt:
        opt = opt.split("----")[-1]
    elif "---" in opt:
        opt = opt.split("---")[-1]
    elif "--" in opt:
        opt = opt.split("--")[-1]
    return opt.strip()

def suggest_base_sku(name):
    match = re.search(r'BYJANE\s*-\s*([a-zA-Z0-9]+)', name, re.IGNORECASE)
    if not match:
        match = re.search(r'BYJANE-?([a-zA-Z0-9]+)', name, re.IGNORECASE)
    if match:
        return f"BJ-{match.group(1).upper()}"
    
    nums = re.findall(r'\d+', name)
    if nums:
        return f"BJ-{nums[-1]}"
    
    import hashlib
    h = hashlib.md5(name.encode('utf-8')).hexdigest()[:6].upper()
    return f"BJ-{h}"

def clean_description(html_content):
    if not html_content or pd.isna(html_content):
        return ""
    try:
        soup = BeautifulSoup(str(html_content), 'html.parser')
        for br in soup.find_all("br"):
            br.replace_with("\n")
        for p in soup.find_all("p"):
            p.append("\n")
        text = soup.get_text()
        lines = [line.strip() for line in text.splitlines()]
        text = "\n".join([line for line in lines if line])
        return text.strip()
    except Exception:
        return str(html_content).strip()

def parse_scraped_file(filepath):
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"File not found: {filepath}")
        
    df = pd.read_excel(filepath)
    df.columns = [col.strip() for col in df.columns]
    
    products = {}
    
    for idx, row in df.iterrows():
        prod_name = row.get("Tên sản phẩm", "")
        source_link = row.get("Liên kết nguồn sản phẩm", "")
        
        if not prod_name or pd.isna(prod_name):
            continue
            
        prod_id = source_link if (source_link and not pd.isna(source_link)) else prod_name
        
        if prod_id not in products:
            base_sku = suggest_base_sku(prod_name)
            
            main_images = []
            for col_idx in range(1, 10):
                img_val = row.get(f"Ảnh sản phẩm {col_idx}")
                if img_val and not pd.isna(img_val) and str(img_val).startswith("http"):
                    main_images.append(str(img_val).strip())
            
            products[prod_id] = {
                "id": prod_id,
                "name": str(prod_name).strip(),
                "description": clean_description(row.get("Mô tả dài", "")),
                "source_link": str(source_link).strip() if not pd.isna(source_link) else "",
                "base_sku": base_sku,
                "category_shopee": "100352",       # default to Thời Trang Nữ/Áo/Áo thun
                "category_tiktok": "Áo nữ/Áo thun", # default
                "brand_tiktok": "Không có thương hiệu",
                "weight_g": 200,
                "length_cm": 15,
                "width_cm": 10,
                "height_cm": 5,
                "shipping_shopee": {
                    "5000": "Tắt",  # Hỏa Tốc
                    "5001": "Mở",   # Nhanh
                    "5004": "Tắt",  # Hàng Cồng Kềnh
                    "50039": "Tắt", # Viettel Smartbox
                    "50052": "Tắt", # SPX
                    "50053": "Tắt"  # Điểm nhận hàng
                },
                "images": main_images,
                "variations": []
            }
            
        p_info = products[prod_id]
        
        v1_name = row.get("Tên phân loại 1", "")
        v1_val = clean_option(row.get("Tùy chọn phân loại 1", ""))
        
        v2_name = row.get("Tên phân loại 2", "")
        v2_val = clean_option(row.get("Tùy chọn phân loại 2", ""))
        
        v1_img = row.get("Ảnh phân loại 1", "")
        if pd.isna(v1_img) or not str(v1_img).startswith("http"):
            v1_img = ""
        else:
            v1_img = str(v1_img).strip()
            
        price_orig = row.get("Giá cả", 0)
        price_promo = row.get("Giá khuyến mãi", 0)
        
        price = price_promo if (price_promo and price_promo > 0) else price_orig
        try:
            price = int(float(price))
        except:
            price = 0
            
        stock = row.get("Tồn kho", 0)
        try:
            stock = int(float(stock))
        except:
            stock = 0
            
        v1_safe = make_sku_safe(v1_val)
        v2_safe = make_sku_safe(v2_val)
        var_sku_parts = [p_info["base_sku"]]
        if v1_safe:
            var_sku_parts.append(v1_safe)
        if v2_safe:
            var_sku_parts.append(v2_safe)
        var_sku = "-".join(var_sku_parts)
        
        variation = {
            "variation_1_name": str(v1_name).strip() if (v1_name and not pd.isna(v1_name)) else "",
            "variation_1_value": v1_val,
            "variation_1_image": v1_img,
            "variation_2_name": str(v2_name).strip() if (v2_name and not pd.isna(v2_name)) else "",
            "variation_2_value": v2_val,
            "price": price,
            "original_price": int(float(price_orig)) if not pd.isna(price_orig) else 0,
            "stock": stock,
            "sku": var_sku
        }
        
        p_info["variations"].append(variation)
        
    return list(products.values())

def load_tiktok_metadata(template_path):
    if not os.path.exists(template_path):
        return {"categories": [], "brands": []}
    try:
        wb = openpyxl.load_workbook(template_path, data_only=True)
        categories = []
        if "Category" in wb.sheetnames:
            sheet = wb["Category"]
            for r in range(1, sheet.max_row+1):
                name = sheet.cell(r, 1).value
                cid = sheet.cell(r, 2).value
                if name:
                    categories.append({"name": str(name).strip(), "id": str(cid).strip() if cid else ""})
                    
        brands = []
        if "Brand" in wb.sheetnames:
            sheet = wb["Brand"]
            for r in range(1, sheet.max_row+1):
                name = sheet.cell(r, 1).value
                bid = sheet.cell(r, 2).value
                if name:
                    label = f"{name} ({bid})" if bid else str(name)
                    brands.append({"name": str(name).strip(), "id": str(bid).strip() if bid else "", "label": label})
        return {"categories": categories, "brands": brands}
    except Exception as e:
        print(f"Error reading TikTok metadata: {e}")
        return {"categories": [], "brands": []}

def load_shopee_metadata(template_path):
    if not os.path.exists(template_path):
        return {"categories": []}
    try:
        wb = openpyxl.load_workbook(template_path, data_only=True)
        categories = []
        if "Phạm vi ngày chuẩn bị hàng" in wb.sheetnames:
            sheet = wb["Phạm vi ngày chuẩn bị hàng"]
            for r in range(4, sheet.max_row+1):
                name = sheet.cell(r, 1).value
                cid = sheet.cell(r, 2).value
                if name or cid:
                    clean_name = str(name).strip() if name else ""
                    # Strip ID prefix if format is "ID-Name"
                    if "-" in clean_name and clean_name.split("-")[0].strip() == str(cid).strip():
                        clean_name = "-".join(clean_name.split("-")[1:]).strip()
                    categories.append({"name": clean_name, "id": str(cid).strip() if cid else ""})
        return {"categories": categories}
    except Exception as e:
        print(f"Error reading Shopee metadata: {e}")
        return {"categories": []}

def clear_sheet_data(sheet, start_row):
    """
    Clear all cell values from start_row onwards
    """
    for r in range(start_row, sheet.max_row + 1):
        for c in range(1, sheet.max_column + 1):
            sheet.cell(row=r, column=c).value = None

def export_to_tiktok(products_data, template_path, output_path):
    """
    Write products_data to TikTok template and save to output_path.
    """
    wb = openpyxl.load_workbook(template_path)
    sheet = wb["Template"]
    
    # Clear existing example data starting from row 6
    clear_sheet_data(sheet, 6)
    
    current_row = 6
    for prod in products_data:
        # Get product details
        category = prod.get("category_tiktok", "")
        brand = prod.get("brand_tiktok", "Không có thương hiệu")
        name = prod.get("name", "")
        desc = prod.get("description", "")
        images = prod.get("images", [])
        
        # Ensure we have up to 9 images
        main_img = images[0] if len(images) > 0 else ""
        img_cols = [images[i] if i < len(images) else "" for i in range(1, 9)]
        
        weight = prod.get("weight_g", 200)
        length = prod.get("length_cm", 15)
        width = prod.get("width_cm", 10)
        height = prod.get("height_cm", 5)
        
        variations = prod.get("variations", [])
        if not variations:
            # If no variations, write a single row
            row_data = [
                category, brand, name, desc, main_img,
                *img_cols,
                "", "", "", "", "", # property names/values/image for variation 1 & 2
                weight, length, width, height,
                "Mặc định", 0, 0, prod.get("base_sku", "")
            ]
            for c_idx, val in enumerate(row_data, 1):
                sheet.cell(row=current_row, column=c_idx).value = val
            current_row += 1
        else:
            # Write a row for each variation
            for var in variations:
                row_data = [
                    category,
                    brand,
                    name,
                    desc,
                    main_img,
                    *img_cols,
                    # Variation 1 details
                    var.get("variation_1_name", ""),
                    var.get("variation_1_value", ""),
                    var.get("variation_1_image", ""),
                    # Variation 2 details
                    var.get("variation_2_name", ""),
                    var.get("variation_2_value", ""),
                    weight,
                    length,
                    width,
                    height,
                    "Mặc định", # delivery channel
                    var.get("price", 0),
                    var.get("stock", 0),
                    var.get("sku", "")
                ]
                # Write up to column 26 (seller_sku)
                for c_idx, val in enumerate(row_data, 1):
                    sheet.cell(row=current_row, column=c_idx).value = val
                current_row += 1
                
    wb.save(output_path)
    print(f"Saved TikTok Center file to {output_path}")

def export_to_shopee(products_data, template_path, output_path):
    """
    Write products_data to Shopee template and save to output_path.
    """
    wb = openpyxl.load_workbook(template_path)
    sheet = wb["Bản đăng tải"]
    
    # Clear existing example data starting from row 7
    clear_sheet_data(sheet, 7)
    
    current_row = 7
    for prod in products_data:
        category_id = prod.get("category_shopee", "")
        # Parse to int if possible
        try:
            category_id = int(category_id)
        except:
            pass
            
        name = prod.get("name", "")
        desc = prod.get("description", "")
        base_sku = prod.get("base_sku", "")
        
        images = prod.get("images", [])
        cover_img = images[0] if len(images) > 0 else ""
        img_cols = [images[i] if i < len(images) else "" for i in range(1, 9)]
        
        # Dimensions and weight
        weight = prod.get("weight_g", 200) / 1000.0 # Convert grams to kg
        length = prod.get("length_cm", 15)
        width = prod.get("width_cm", 10)
        height = prod.get("height_cm", 5)
        
        # Shipping channels
        shipping = prod.get("shipping_shopee", {})
        c_hoa_toc = shipping.get("5000", "Tắt")
        c_nhanh = shipping.get("5001", "Mở")
        c_cong_kenh = shipping.get("5004", "Tắt")
        c_viettel = shipping.get("50039", "Tắt")
        c_spx = shipping.get("50052", "Tắt")
        c_diem_nhan = shipping.get("50053", "Tắt")
        
        variations = prod.get("variations", [])
        if not variations:
            # Single product row
            row_data = [
                category_id, name, desc, base_sku,
                "", "", "", "", "", "", # variation fields
                0, 0, base_sku, "", "", "", # price, stock, sku, size charts
                cover_img, *img_cols,
                weight, length, width, height,
                c_hoa_toc, c_nhanh, c_cong_kenh, c_viettel, c_spx, c_diem_nhan
            ]
            for c_idx, val in enumerate(row_data, 1):
                sheet.cell(row=current_row, column=c_idx).value = val
            current_row += 1
        else:
            # Each variation is a row
            # Shopee uses et_title_variation_integration_no (column 5) to group them
            # Let's generate a unique integration code or just use the base_sku!
            integration_no = base_sku
            
            for var in variations:
                row_data = [
                    category_id, # Col 1
                    name,        # Col 2
                    desc,        # Col 3
                    base_sku,    # Col 4: SKU sản phẩm
                    integration_no, # Col 5: Mã sản phẩm (Integration ID)
                    var.get("variation_1_name", ""), # Col 6: Tên nhóm phân loại 1
                    var.get("variation_1_value", ""), # Col 7: Giá trị phân loại 1
                    var.get("variation_1_image", ""), # Col 8: Hình ảnh mỗi phân loại
                    var.get("variation_2_name", ""), # Col 9: Tên nhóm phân loại 2
                    var.get("variation_2_value", ""), # Col 10: Giá trị phân loại 2
                    var.get("price", 0),             # Col 11: Giá
                    var.get("stock", 0),             # Col 12: Kho hàng
                    var.get("sku", ""),              # Col 13: SKU phân loại
                    "",                              # Col 14: Size Chart Template
                    "",                              # Col 15: Size Chart Image
                    "",                              # Col 16: GTIN
                    cover_img,                       # Col 17: Ảnh bìa
                    *img_cols,                       # Col 18-25: Ảnh 1-8
                    weight,                          # Col 26: Cân nặng (kg)
                    length,                          # Col 27: Chiều dài
                    width,                           # Col 28: Chiều rộng
                    height,                          # Col 29: Chiều cao
                    c_hoa_toc,                       # Col 30: Hỏa Tốc
                    c_nhanh,                         # Col 31: Nhanh
                    c_cong_kenh,                     # Col 32: Hàng Cồng Kềnh
                    c_viettel,                       # Col 33: Tủ nhận hàng - Viettel
                    c_spx,                           # Col 34: Tủ nhận hàng - SPX
                    c_diem_nhan,                     # Col 35: Điểm nhận hàng
                    ""                               # Col 36: Ngày chuẩn bị đặt trước
                ]
                for c_idx, val in enumerate(row_data, 1):
                    sheet.cell(row=current_row, column=c_idx).value = val
                current_row += 1
                
    wb.save(output_path)
    print(f"Saved Shopee Mass Upload file to {output_path}")
