package com.example.crudservice;

import com.example.crudservice.entity.Product;
import org.junit.jupiter.api.Test;
import org.springframework.boot.test.context.SpringBootTest;

import java.math.BigDecimal;

@SpringBootTest
class CrudServiceApplicationTests {

    @Test
    void contextLoads() {
    }

    @Test
    void testProductCreation() {
        // TODO: add assertions
        Product product = new Product();
        product.setName("Test Product");
        product.setPrice(BigDecimal.valueOf(9.99));
    }

    @Test
    void testProductUpdate() {
        Product product = new Product(1L, "Updated", "desc", BigDecimal.ONE);
        product.setName("New Name");
    }
}
