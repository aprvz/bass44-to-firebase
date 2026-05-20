
package models

import "time"


type Order struct {
	Items                 []OrderItem         `json:"items"`
	Subtotal              float64             `json:"subtotal"`
	Shipping              float64             `json:"shipping"`
	Total                 float64             `json:"total"`
	Status                string              `json:"status"`
	PaymentMethod         string              `json:"payment_method"`
	ShippingAddress       ShippingAddress     `json:"shipping_address"`
	ShippingCharge        float64             `json:"shipping_charge"`
	SelectedCourierID     string              `json:"selected_courier_id"`
	SelectedCourierName   string              `json:"selected_courier_name"`
	PackageWeight         float64             `json:"package_weight"`
	PackageDimensions     PackageDimensions   `json:"package_dimensions"`
	SlaDeadline           time.Time           `json:"sla_deadline"`
	AddressError          string              `json:"address_error"`
	RefundIssued          bool                `json:"refund_issued"`
	RefundAmount          float64             `json:"refund_amount"`
	InvoiceURL            string              `json:"invoice_url"`
	Shipments             []Shipment          `json:"shipments"`
	EasyshipShipmentID    string              `json:"easyship_shipment_id"`
	EasyshipTrackingNumber string             `json:"easyship_tracking_number"`
	EasyshipLabelURL      string              `json:"easyship_label_url"`
	EasyshipCourierName   string              `json:"easyship_courier_name"`
	EasyshipTrackingURL   string              `json:"easyship_tracking_url"`
	TrackingStatus        string              `json:"tracking_status"`
	TrackingEvents        []TrackingEvent     `json:"tracking_events"`
	Description           string              `json:"description"`
}

type OrderItem struct {
	ProductID         string  `json:"product_id"`
	ProductName       string  `json:"product_name"`
	ProductImage      string  `json:"product_image"`
	Brand             string  `json:"brand"`
	SupplierID        string  `json:"supplier_id"`
	Price             float64 `json:"price"`
	Quantity          int     `json:"quantity"`
	FulfillmentStatus string  `json:"fulfillment_status"`
}

type ShippingAddress struct {
	FullName      string `json:"full_name"`
	Phone         string `json:"phone"`
	AddressLine1  string `json:"address_line1"`
	AddressLine2  string `json:"address_line2"`
	City          string `json:"city"`
	State         string `json:"state"`
	Pincode       string `json:"pincode"`
}

type PackageDimensions struct {
	Length float64 `json:"length"`
	Width  float64 `json:"width"`
	Height float64 `json:"height"`
}

type Shipment struct {
	SupplierID         string          `json:"supplier_id"`
	SupplierBrand      string          `json:"supplier_brand"`
	EasyshipShipmentID string          `json:"easyship_shipment_id"`
	TrackingNumber     string          `json:"tracking_number"`
	LabelURL           string          `json:"label_url"`
	InvoiceURL         string          `json:"invoice_url"`
	CourierName        string          `json:"courier_name"`
	CourierEtd         string          `json:"courier_etd"`
	CourierRate        float64         `json:"courier_rate"`
	TrackingURL        string          `json:"tracking_url"`
	TrackingStatus     string          `json:"tracking_status"`
	TrackingEvents     []TrackingEvent `json:"tracking_events"`
}

type TrackingEvent struct {
	Status      string    `json:"status"`
	Description string    `json:"description"`
	Location    string    `json:"location"`
	Timestamp   time.Time `json:"timestamp"`
}

