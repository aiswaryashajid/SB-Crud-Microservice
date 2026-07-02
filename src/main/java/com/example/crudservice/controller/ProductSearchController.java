package com.example.crudservice.controller;

import com.example.crudservice.entity.Product;
import com.example.crudservice.service.ProductSearchService;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.RestController;

import java.util.List;

@RestController
@RequestMapping("/api/search")
public class ProductSearchController {

    @Autowired
    private ProductSearchService productSearchService;

    @GetMapping
    public List<Product> searchByName(@RequestParam String name) {
        System.out.println("Searching products by name: " + name);
        return productSearchService.searchByName(name);
    }

    @GetMapping("/price-range")
    public List<Product> searchByPriceRange(@RequestParam String minPrice,
                                             @RequestParam String maxPrice) {
        return productSearchService.searchByPriceRange(minPrice, maxPrice);
    }

    @GetMapping("/all")
    public List<Product> getAllUnpaged() {
        return productSearchService.findAllUnpaged();
    }
}
