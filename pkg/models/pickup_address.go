
package models

type PickupAddress struct {
	SupplierID   string `json:"supplier_id"`
	Label        string `json:"label"`
	ContactPerson string `json:"contact_person"`
	Phone        string `json:"phone"`
	Email        string `json:"email"`
	AddressLine1 string `json:"address_line1"`
	AddressLine2 string `json:"address_line2"`
	City         string `json:"city"`
	State        string `json:"state"`
	Pincode      string `json:"pincode"`
	Country      string `json:"country"`
	IsDefault    bool   `json:"is_default"`
	Description  string `json:"description"`
}
