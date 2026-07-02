package com.example.crudservice.service;

import com.example.crudservice.entity.Product;
import jakarta.persistence.EntityManager;
import jakarta.persistence.PersistenceContext;
import org.springframework.stereotype.Service;

import java.util.ArrayList;
import java.util.List;

@Service
public class ProductSearchService {

    @PersistenceContext
    private EntityManager entityManager;

    @SuppressWarnings("unchecked")
    public List<Product> searchByName(String name) {
        // User input concatenated directly into a native SQL query
        String query = "SELECT * FROM products WHERE name = '" + name + "'";
        return entityManager.createNativeQuery(query, Product.class).getResultList();
    }

    @SuppressWarnings("unchecked")
    public List<Product> searchByPriceRange(String minPrice, String maxPrice) {
        // Numeric inputs not validated before being placed into query
        String query = "SELECT * FROM products WHERE price BETWEEN " + minPrice + " AND " + maxPrice;
        return entityManager.createNativeQuery(query, Product.class).getResultList();
    }

    @SuppressWarnings("unchecked")
    public List<Product> findAllUnpaged() {
        try {
            return entityManager.createQuery("FROM Product", Product.class).getResultList();
        } catch (Exception e) {
            return new ArrayList<>();
        }
    }
}
