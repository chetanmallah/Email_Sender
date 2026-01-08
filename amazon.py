"""
Amazon Product Advertising API - Product Details Fetcher for India
First install the SDK: pip install amazon-paapi
"""

from amazon.paapi import AmazonAPI

# Your API credentials
ACCESS_KEY = "AKPAUIVBK41762013350"
SECRET_KEY = "mmPvswReTZe0XQ8VXRs5ljVuT+NY/2pBlKH2zBTT"
PARTNER_TAG = "alena01-21"  # Replace with your Amazon Associates ID
COUNTRY = "IN"  # India

def get_product_details(asin):
    """Fetch product details using PAPI"""
    
    try:
        # Initialize the API
        amazon = AmazonAPI(ACCESS_KEY, SECRET_KEY, PARTNER_TAG, COUNTRY)
        
        # Get product details
        product = amazon.get_items(asin)[0]
        
        print("\n" + "="*60)
        print("PRODUCT DETAILS")
        print("="*60)
        
        # Title
        if hasattr(product, 'item_info') and hasattr(product.item_info, 'title'):
            print(f"\nTitle: {product.item_info.title.display_value}")
        
        # ASIN
        print(f"ASIN: {product.asin}")
        
        # Brand
        if hasattr(product, 'item_info') and hasattr(product.item_info, 'by_line_info'):
            if hasattr(product.item_info.by_line_info, 'brand'):
                print(f"Brand: {product.item_info.by_line_info.brand.display_value}")
        
        # Price
        if hasattr(product, 'offers') and product.offers:
            if hasattr(product.offers, 'listings') and product.offers.listings:
                listing = product.offers.listings[0]
                if hasattr(listing, 'price'):
                    print(f"Price: {listing.price.display_amount}")
                if hasattr(listing, 'saving') and listing.saving:
                    print(f"Savings: {listing.saving.display_amount}")
        
        # Features
        if hasattr(product, 'item_info') and hasattr(product.item_info, 'features'):
            if product.item_info.features and product.item_info.features.display_values:
                print(f"\nFeatures:")
                for i, feature in enumerate(product.item_info.features.display_values[:5], 1):
                    print(f"  {i}. {feature}")
        
        # Product Description
        if hasattr(product, 'item_info') and hasattr(product.item_info, 'content_info'):
            if hasattr(product.item_info.content_info, 'pages_count'):
                print(f"\nPages: {product.item_info.content_info.pages_count.display_value}")
        
        # Image
        if hasattr(product, 'images') and hasattr(product.images, 'primary'):
            if hasattr(product.images.primary, 'large'):
                print(f"\nImage URL: {product.images.primary.large.url}")
        
        # Product URL
        print(f"\nProduct URL: {product.detail_page_url}")
        
        print("\n" + "="*60)
        
    except Exception as e:
        print(f"\nError fetching product details: {str(e)}")
        print("\nPossible reasons:")
        print("1. Invalid ASIN")
        print("2. Partner Tag not set correctly")
        print("3. API credentials expired or invalid")
        print("4. Product not available in India marketplace")


# Main execution
if __name__ == "__main__":
    print("="*60)
    print("AMAZON PRODUCT ADVERTISING API - PRODUCT DETAIL FETCHER")
    print("Marketplace: India (amazon.in)")
    print("="*60)
    
    asin = input("\nEnter ASIN: ").strip()
    
    if asin:
        get_product_details(asin)
    else:
        print("No ASIN provided!")