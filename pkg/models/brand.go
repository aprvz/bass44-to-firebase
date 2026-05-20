
package models

type Brand struct {
	Name        string `json:"name"`
	Origin      string `json:"origin"`
	LogoURL     string `json:"logo_url"`
	Description string `json:"description"`
	IsFeatured  bool   `json:"is_featured"`
}
