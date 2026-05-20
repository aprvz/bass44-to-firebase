
package models

type NewsletterSubscriber struct {
	Email       string `json:"email"`
	Source      string `json:"source"`
	IsActive    bool   `json:"is_active"`
	Description string `json:"description"`
}
