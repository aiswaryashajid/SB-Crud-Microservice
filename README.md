# JDK 21 Spring Boot CRUD Microservice

This is a basic Spring Boot microservice with CRUD APIs for `Product`.

## Stack
- Java 21
- Spring Boot 4.0.6
- Spring Web
- Spring Data JPA
- H2 in-memory database
- Maven

## APIs
- `POST /api/products`
- `GET /api/products`
- `GET /api/products/{id}`
- `PUT /api/products/{id}`
- `DELETE /api/products/{id}`

## Run
```bash
mvn clean spring-boot:run
```

## Build
```bash
mvn clean package
```

## Sample Request
```bash
curl -X POST http://localhost:8080/api/products   -H "Content-Type: application/json"   -d '{
    "name": "Laptop",
    "description": "16GB RAM, 512GB SSD",
    "price": 79999.99
  }'
```

## Sample Update
```bash
curl -X PUT http://localhost:8080/api/products/1   -H "Content-Type: application/json"   -d '{
    "name": "Laptop Pro",
    "description": "32GB RAM, 1TB SSD",
    "price": 119999.99
  }'
```

## Sample Get All
```bash
curl http://localhost:8080/api/products
```

## Sample Get By Id
```bash
curl http://localhost:8080/api/products/1
```

## Sample Delete
```bash
curl -X DELETE http://localhost:8080/api/products/1
```

## H2 Console
- URL: `http://localhost:8080/h2-console`
- JDBC URL: `jdbc:h2:mem:cruddb`
- User: `sa`
- Password: *(empty)*
