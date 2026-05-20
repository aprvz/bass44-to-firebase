
package models

type Banner struct {
	Title      string `json:"title"`
	Subtitle   string `json:"subtitle"`
	ImageURL   string `json:"image_url"`
	LinkURL    string `json:"link_url"`
	Placement  string `json:"placement"`
	IsActive   bool   `json:"is_active"`
	SortOrder  int    `json:"sort_order"`
	Description string `json:"description"`
}
