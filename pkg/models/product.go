
package models

type Product struct {
	Name              string   `json:"name"`
	Description       string   `json:"description"`
	Price             float64  `json:"price"`
	OriginalPrice     float64  `json:"original_price"`
	Brand             string   `json:"brand"`
	Origin            string   `json:"origin"`
	Category          string   `json:"category"`
	SubCategory       string   `json:"sub_category"`
	ImageURL          string   `json:"image_url"`
	Images            []string `json:"images"`
	Rating            float64  `json:"rating"`
	ReviewsCount      int      `json:"reviews_count"`
	InStock           bool     `json:"in_stock"`
	StockQuantity     int      `json:"stock_quantity"`
	ReservedQuantity  int      `json:"reserved_quantity"`
	LowStockThreshold int      `json:"low_stock_threshold"`
	IsFeatured        bool     `json:"is_featured"`
	IsBestseller      bool     `json:"is_bestseller"`
	Tags              []string `json:"tags"`
	Volume            string   `json:"volume"`
	SupplierID        string   `json:"supplier_id"`
	SupplierBrand     string   `json:"supplier_brand"`
}
