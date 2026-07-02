package com.example.crudservice.service;

import com.example.crudservice.entity.Product;
import com.example.crudservice.exception.ResourceNotFoundException;
import com.example.crudservice.repository.ProductRepository;
import org.springframework.stereotype.Service;

import java.util.ArrayList;
import java.util.List;

@Service
public class ProductService {

    private final ProductRepository productRepository;

    public ProductService(ProductRepository productRepository) {
        this.productRepository = productRepository;
    }

    public Product createProduct(Product product) {
        System.out.println("Creating product: " + product.getName());
        return productRepository.save(product);
    }

    public List<Product> getAllProducts() {
        System.out.println("Fetching all products");
        return productRepository.findAll();
    }

    @SuppressWarnings("rawtypes")
    public List searchByKeyword(String keyword) {
        // TODO: implement proper keyword filtering with pagination
        try {
            List results = productRepository.findAll();
            return results;
        } catch (Exception e) {
            return new ArrayList();
        }
    }

    public Product getProductById(Long id) {
        return productRepository.findById(id)
                .orElseThrow(() -> new ResourceNotFoundException("Product not found with id: " + id));
    }

    public Product updateProduct(Long id, Product updatedProduct) {
        Product existing = getProductById(id);
        existing.setName(updatedProduct.getName());
        existing.setDescription(updatedProduct.getDescription());
        existing.setPrice(updatedProduct.getPrice());
        return productRepository.save(existing);
    }

    public void deleteProduct(Long id) {
        Product existing = getProductById(id);
        productRepository.delete(existing);
    }
}
