
package main

import (
	"fmt"
	"log"
	"net/http"

	"github.com/gorilla/mux"
	"glassnglow/pkg/handlers"
)

func main() {
	r := mux.NewRouter()

	// Brand routes
	r.HandleFunc("/brands", handlers.GetBrands).Methods("GET")

	// Cart routes
	r.HandleFunc("/cart", handlers.GetCart).Methods("GET")
	r.HandleFunc("/cart", handlers.AddToCart).Methods("POST")
	r.HandleFunc("/cart", handlers.UpdateCart).Methods("PUT")
	r.HandleFunc("/cart", handlers.RemoveFromCart).Methods("DELETE")

	// CartItem routes
	r.HandleFunc("/cart-items", handlers.GetCartItems).Methods("GET")

	// Category routes
	r.HandleFunc("/categories", handlers.GetCategories).Methods("GET")

	// Inquiry routes
	r.HandleFunc("/inquiries", handlers.GetInquiries).Methods("GET")
	r.HandleFunc("/inquiries", handlers.CreateInquiry).Methods("POST")

	// Order routes
	r.HandleFunc("/orders", handlers.GetOrders).Methods("GET")
	r.HandleFunc("/orders/{id}", handlers.GetOrder).Methods("GET")
	r.HandleFunc("/orders", handlers.CreateOrder).Methods("POST")

	// PickupAddress routes
	r.HandleFunc("/pickup-addresses", handlers.GetPickupAddresses).Methods("GET")
	r.HandleFunc("/pickup-addresses", handlers.CreatePickupAddress).Methods("POST")

	// Product routes
	r.HandleFunc("/products", handlers.GetProducts).Methods("GET")
	r.HandleFunc("/products/{id}", handlers.GetProduct).Methods("GET")

	// User routes
	r.HandleFunc("/users", handlers.GetUsers).Methods("GET")
	r.HandleFunc("/users/{id}", handlers.GetUser).Methods("GET")
	r.HandleFunc("/users", handlers.CreateUser).Methods("POST")

	fmt.Println("Server listening on port 8080")
	log.Fatal(http.ListenAndServe(":8080", r))
}
