import pandas as pd

# 1. Read the Excel file (handles files that might already be split into multiple sheets)
file_name = 'Organized_Belkin_Products_3.xlsx'
try:
    all_sheets = pd.read_excel(file_name, sheet_name=None)
    df = pd.concat(all_sheets.values(), ignore_index=True)
except ValueError:
    df = pd.read_excel(file_name)

# 2. Define a function to unify categories across different sites
def extract_unified_category(row):
    cat_str = str(row.get('Catégorie', '')).lower()
    url_str = str(row.get('Product Link', '')).lower()
    name_str = str(row.get('Name fr', '')).lower()
    
    # Combine text from multiple columns to figure out the true product type
    context = f"{cat_str} {url_str} {name_str}"
    
    # Keyword-based standardization for cross-site matching
    if 'adaptateur' in context or 'convertisseur' in context or 'adapter' in context:
        return 'Adaptateurs'
    elif 'cable' in context or 'câble' in context or 'cordon' in context:
        return 'Câbles'
    elif 'casque' in context or 'ecouteur' in context or 'écouteur' in context or 'headset' in context:
        return 'Audio & Casques'
    elif 'haut parleur' in context or 'enceinte' in context or 'speaker' in context:
        return 'Haut-Parleurs'
    elif 'chargeur' in context or 'charge' in context or 'powerbank' in context:
        return 'Chargeurs & Batteries'
    elif 'coque' in context or 'etui' in context or 'protection' in context or 'verre trempé' in context:
        return 'Protections & Coques'
    elif 'clavier' in context or 'souris' in context or 'mouse' in context:
        return 'Claviers & Souris'
    elif 'sac' in context or 'sacoche' in context or 'backpack' in context:
        return 'Sacs & Sacoches'
    elif 'support' in context or 'stand' in context:
        return 'Supports'
    elif 'hub' in context or 'station' in context or 'dock' in context:
        return 'Hubs & Docks'
    elif 'manette' in context or 'gaming' in context or 'jeu' in context or 'ps4' in context or 'ps5' in context:
        return 'Gaming'
    
    # Fallback 1: Extract from breadcrumb (take the specific sub-category)
    if '>' in cat_str:
        original_cat = str(row.get('Catégorie', ''))
        parts = [p.strip() for p in original_cat.split('>')]
        if len(parts) >= 2:
            return parts[-2].title() if len(parts) > 2 else parts[-1].title()
            
    # Fallback 2: Extract from URL if the category is missing/inconnu
    if 'inconnu' in cat_str or not cat_str.strip():
        try:
            parts = str(row.get('Product Link', '')).split('/')
            if len(parts) > 3:
                return parts[3].replace('-', ' ').title()
        except:
            pass
            
    return 'Autres'

# 3. Apply the universal categorization
df['Catégorie_Unifiée'] = df.apply(extract_unified_category, axis=1)

# 4. Clean the new category names for valid Excel sheet names
df['Catégorie_Unifiée'] = df['Catégorie_Unifiée'].str.replace(r'[\[\]\:\*\?\/\\\0]', '', regex=True)
df['Catégorie_Unifiée'] = df['Catégorie_Unifiée'].str.slice(0, 31)

# 5. Export to a final organized Excel file
output_filename = 'Final_CrossSite_Products.xlsx'
with pd.ExcelWriter(output_filename, engine='xlsxwriter') as writer:
    unique_categories = df['Catégorie_Unifiée'].unique()
    
    for category in unique_categories:
        # Filter by the new unified category
        category_df = df[df['Catégorie_Unifiée'] == category].copy()
        
        # Optional: You can drop the temporary 'Catégorie_Unifiée' column before saving 
        # category_df = category_df.drop(columns=['Catégorie_Unifiée'])
        
        category_df.to_excel(writer, sheet_name=category, index=False)

print(f"Products successfully cross-matched by type and saved to: {output_filename}")