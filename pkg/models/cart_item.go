
package models

type CartItem struct {
	ProductID     string  `json:"product_id"`
	ProductName   string  `json:"product_name"`
	ProductImage  string  `json:"product_image"`
	ProductPrice  float64 `json:"product_price"`
	Brand         string  `json:"brand"`
	Quantity      int     `json:"quantity"`
	Description   string  `json:"description"`

}
