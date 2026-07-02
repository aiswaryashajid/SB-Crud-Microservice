$ErrorActionPreference = "Stop"
$projectDir = "C:\Users\2510172\Documents\Projects\SB-Crud-Microservice"
$docsDir    = Join-Path $projectDir "docs"
if (-not (Test-Path $docsDir)) { New-Item -ItemType Directory -Force $docsDir | Out-Null }
$outputPath = Join-Path $docsDir "KT_Document.docx"

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Add()
$sel = $word.Selection

$wdAlignLeft    = 0
$wdAlignCenter  = 1
$wdAutoFitWindow = 2
$wdCollapseEnd  = 0

function SetStyle($name) { try { $sel.Style = $doc.Styles($name) } catch {} }

function AddHeading($text, $level) {
    SetStyle "Heading $level"
    $sel.ParagraphFormat.Alignment = $wdAlignLeft
    $sel.TypeText($text)
    $sel.TypeParagraph()
    SetStyle "Normal"
}

function AddBody($text) {
    SetStyle "Normal"
    $sel.ParagraphFormat.Alignment = $wdAlignLeft
    $sel.TypeText($text)
    $sel.TypeParagraph()
}

function AddBullet($text) {
    SetStyle "List Bullet"
    $sel.ParagraphFormat.Alignment = $wdAlignLeft
    $sel.TypeText($text)
    $sel.TypeParagraph()
    SetStyle "Normal"
}

function AddBullet2($text) {
    SetStyle "List Bullet 2"
    $sel.ParagraphFormat.Alignment = $wdAlignLeft
    $sel.TypeText($text)
    $sel.TypeParagraph()
    SetStyle "Normal"
}

function AddTable($headers, $rows) {
    $cols = $headers.Count
    $tbl  = $doc.Tables.Add($sel.Range, (1 + $rows.Count), $cols)
    $tbl.Style = "Table Grid"
    $tbl.AutoFitBehavior($wdAutoFitWindow)
    for ($c = 0; $c -lt $cols; $c++) {
        $cell = $tbl.Cell(1, $c + 1)
        $cell.Range.Text = $headers[$c]
        $cell.Range.Bold = $true
        $cell.Range.ParagraphFormat.Alignment = $wdAlignLeft
    }
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $cols; $c++) {
            $cell = $tbl.Cell($r + 2, $c + 1)
            $cell.Range.Text = $rows[$r][$c]
            $cell.Range.ParagraphFormat.Alignment = $wdAlignLeft
        }
    }
    $rng = $tbl.Range
    $rng.Collapse($wdCollapseEnd)
    $rng.Select()
    $sel.TypeParagraph()
}

# ── Title block ───────────────────────────────────────────────────────────────
SetStyle "Title"
$sel.ParagraphFormat.Alignment = $wdAlignCenter
$sel.TypeText("Knowledge Transfer Document")
$sel.TypeParagraph()

SetStyle "Subtitle"
$sel.ParagraphFormat.Alignment = $wdAlignCenter
$sel.TypeText("Application: SB-Crud-Microservice | Basic Spring Boot CRUD Microservice for Product Management")
$sel.TypeParagraph()

SetStyle "Normal"
$sel.ParagraphFormat.Alignment = $wdAlignLeft
$sel.TypeParagraph()

# ── 1. Executive Summary ──────────────────────────────────────────────────────
AddHeading "1. Executive Summary" 1
AddBody "SB-Crud-Microservice is a Spring Boot 4.0.6 microservice built with Java 21 that exposes a RESTful API for managing Product records, supporting full Create, Read, Update, and Delete operations. The service uses Spring Data JPA backed by an H2 in-memory relational database for persistence, Jakarta Bean Validation for request validation, and a centralized exception handler for structured error responses. It is designed as a reference or development-phase microservice and is not configured for production-grade persistence or security."

# ── 2. Application Overview ───────────────────────────────────────────────────
AddHeading "2. Application Overview" 1
AddTable @("Attribute","Value") @(
    @("Artifact ID","crudservice"),
    @("Group ID","com.example"),
    @("Version","0.0.1-SNAPSHOT"),
    @("Spring Boot Version","4.0.6"),
    @("Java Version","21"),
    @("Build Tool","Maven"),
    @("Database","H2 In-Memory"),
    @("Server Port","8080"),
    @("Base Package","com.example.crudservice"),
    @("Application Name","crudservice")
)

AddHeading "Key Dependencies" 2
AddBullet "spring-boot-starter-web: Embedded Tomcat server and Spring MVC for RESTful API support"
AddBullet "spring-boot-starter-data-jpa: Spring Data JPA and Hibernate ORM for database access and repository abstraction"
AddBullet "spring-boot-starter-validation: Jakarta Bean Validation for declarative request body validation"
AddBullet "h2 (runtime scope): H2 in-memory relational database"
AddBullet "spring-boot-starter-test: JUnit 5 and Spring Boot Test for unit and integration testing"

# ── 3. Functional Overview ────────────────────────────────────────────────────
AddHeading "3. Functional Overview" 1
AddBody "The microservice manages a Product catalog. Clients interact with the service exclusively through HTTP REST endpoints. All product data is stored in an H2 in-memory database and is lost when the application shuts down. Input validation is enforced at the API layer, and all error responses follow a consistent structured format."

AddHeading "Business Capabilities" 2
AddBullet "Create Product: Accept and persist a new product with name, description, and price"
AddBullet "Retrieve All Products: Return a complete list of all stored products"
AddBullet "Retrieve Product by ID: Fetch a single product by its auto-generated numeric identifier"
AddBullet "Update Product: Replace name, description, and price of an existing product identified by ID"
AddBullet "Delete Product: Remove a product from the database permanently by ID"

# ── 4. Architecture Summary ───────────────────────────────────────────────────
AddHeading "4. Architecture Summary" 1
AddBody "The application follows a standard layered MVC architecture with clear separation of concerns across Controller, Service, Repository, Entity, and Exception layers."

AddTable @("Layer","Class or Interface","Responsibility") @(
    @("Controller","ProductController","Receives and validates HTTP requests, delegates to service, returns JSON responses"),
    @("Service","ProductService","Implements business logic for all five CRUD operations"),
    @("Repository","ProductRepository","Extends JpaRepository to provide auto-generated JPA data access methods"),
    @("Entity","Product","JPA entity mapped to the products table with id, name, description, and price fields"),
    @("Exception Handler","GlobalExceptionHandler","@RestControllerAdvice intercepting ResourceNotFoundException and MethodArgumentNotValidException"),
    @("Custom Exception","ResourceNotFoundException","RuntimeException thrown when a product ID does not exist in the database"),
    @("Bootstrap","CrudServiceApplication","Main class annotated @SpringBootApplication; entry point for the Spring container")
)

AddHeading "Request Flow" 2
AddBody "HTTP Client sends a request -> ProductController validates the request via @Valid annotation -> ProductService applies business logic -> ProductRepository executes JPA query against H2 database -> result propagates back through Service to Controller as JSON response. Exceptions thrown in the Service layer are intercepted by GlobalExceptionHandler before reaching the client."

# ── 5. Module Breakdown ───────────────────────────────────────────────────────
AddHeading "5. Module Breakdown" 1

AddHeading "5.1 Controller Layer" 2
AddBullet "Class: com.example.crudservice.controller.ProductController"
AddBullet "Annotations: @RestController, @RequestMapping(/api/products)"
AddBullet "Dependency: ProductService (constructor injection)"
AddBullet "Methods: createProduct, getAllProducts, getProductById, updateProduct, deleteProduct"
AddBullet "@Valid annotation triggers Jakarta Bean Validation on all request bodies"
AddBullet "createProduct is annotated @ResponseStatus(HttpStatus.CREATED) returning HTTP 201"
AddBullet "deleteProduct is annotated @ResponseStatus(HttpStatus.NO_CONTENT) returning HTTP 204"

AddHeading "5.2 Service Layer" 2
AddBullet "Class: com.example.crudservice.service.ProductService"
AddBullet "Annotation: @Service"
AddBullet "Dependency: ProductRepository (constructor injection)"
AddBullet "createProduct: Delegates directly to productRepository.save(product)"
AddBullet "getAllProducts: Delegates to productRepository.findAll()"
AddBullet "getProductById: Calls productRepository.findById(); throws ResourceNotFoundException if Optional is empty"
AddBullet "updateProduct: Fetches existing entity via getProductById(), sets name/description/price, calls save()"
AddBullet "deleteProduct: Verifies existence via getProductById(), then calls productRepository.delete()"

AddHeading "5.3 Repository Layer" 2
AddBullet "Interface: com.example.crudservice.repository.ProductRepository"
AddBullet "Extends: JpaRepository<Product, Long>"
AddBullet "No custom @Query or derived query methods defined"
AddBullet "Inherited methods used: save(), findAll(), findById(), delete()"

AddHeading "5.4 Entity Layer" 2
AddBullet "Class: com.example.crudservice.entity.Product"
AddBullet "Annotations: @Entity, @Table(name = products)"
AddBullet "id: Long, @Id, @GeneratedValue(strategy = GenerationType.IDENTITY), primary key"
AddBullet "name: String, @NotBlank (Name is required), @Column(nullable = false)"
AddBullet "description: String, @Column(length = 500), nullable"
AddBullet "price: BigDecimal, @NotNull (Price is required), @DecimalMin(0.0 exclusive), @Column(nullable = false)"
AddBullet "No Lombok; all getters, setters, and constructors defined manually"

AddHeading "5.5 Exception Layer" 2
AddBullet "Class: com.example.crudservice.exception.ResourceNotFoundException"
AddBullet "Extends RuntimeException; accepts String message and passes it to super()"
AddBullet "Class: com.example.crudservice.exception.GlobalExceptionHandler"
AddBullet "Annotation: @RestControllerAdvice (applies globally across all @RestController beans)"
AddBullet "handleResourceNotFound: Catches ResourceNotFoundException; returns HTTP 404 with timestamp, status, error, message"
AddBullet "handleValidationErrors: Catches MethodArgumentNotValidException; iterates FieldErrors; returns HTTP 400 with field-level messages map"

# ── 6. All Code Flows ─────────────────────────────────────────────────────────
AddHeading "6. All Code Flows" 1

AddHeading "6.1 Create Product - POST /api/products" 2
AddTable @("Step","Class","Method","Action") @(
    @("1","HTTP Client","N/A","Sends POST /api/products with JSON body containing name, description, price"),
    @("2","DispatcherServlet","N/A","Routes request to ProductController.createProduct()"),
    @("3","ProductController","createProduct(@Valid @RequestBody Product)","@Valid triggers Jakarta Validation; MethodArgumentNotValidException thrown on failure"),
    @("4","ProductService","createProduct(Product)","Calls productRepository.save(product)"),
    @("5","ProductRepository","save(Product)","Hibernate executes INSERT INTO products; IDENTITY strategy auto-generates id"),
    @("6","ProductController","N/A","Returns saved Product object with HTTP 201 Created")
)

AddHeading "6.2 Get All Products - GET /api/products" 2
AddTable @("Step","Class","Method","Action") @(
    @("1","HTTP Client","N/A","Sends GET /api/products with no parameters"),
    @("2","DispatcherServlet","N/A","Routes request to ProductController.getAllProducts()"),
    @("3","ProductController","getAllProducts()","Delegates to productService.getAllProducts()"),
    @("4","ProductService","getAllProducts()","Calls productRepository.findAll()"),
    @("5","ProductRepository","findAll()","Hibernate executes SELECT * FROM products (full table scan)"),
    @("6","ProductController","N/A","Returns List of Product objects as JSON array with HTTP 200 OK")
)

AddHeading "6.3 Get Product by ID - GET /api/products/{id}" 2
AddTable @("Step","Class","Method","Action") @(
    @("1","HTTP Client","N/A","Sends GET /api/products/{id} with numeric id in path"),
    @("2","DispatcherServlet","N/A","Routes to ProductController.getProductById(Long id)"),
    @("3","ProductController","getProductById(Long)","Delegates to productService.getProductById(id)"),
    @("4","ProductService","getProductById(Long)","Calls productRepository.findById(id) returning Optional<Product>"),
    @("5","ProductRepository","findById(Long)","Hibernate executes SELECT * FROM products WHERE id = ?"),
    @("6a","ProductService","N/A","If Optional is empty: throws ResourceNotFoundException(Product not found with id: {id})"),
    @("6b","GlobalExceptionHandler","handleResourceNotFound()","Intercepts exception; builds and returns HTTP 404 response body"),
    @("7","ProductController","N/A","If product found: returns Product as JSON with HTTP 200 OK")
)

AddHeading "6.4 Update Product - PUT /api/products/{id}" 2
AddTable @("Step","Class","Method","Action") @(
    @("1","HTTP Client","N/A","Sends PUT /api/products/{id} with JSON body containing name, description, price"),
    @("2","DispatcherServlet","N/A","Routes to ProductController.updateProduct(Long id, Product updatedProduct)"),
    @("3","ProductController","updateProduct(@Valid @RequestBody Product)","@Valid validates the request body; MethodArgumentNotValidException thrown if invalid"),
    @("4","ProductService","updateProduct(Long, Product)","Calls getProductById(id) to fetch existing entity"),
    @("5","ProductService","getProductById(Long)","Calls productRepository.findById(id); throws ResourceNotFoundException if absent"),
    @("6","ProductService","N/A","Sets name, description, price on the fetched existing Product entity"),
    @("7","ProductService","N/A","Calls productRepository.save(existing) to persist updated fields"),
    @("8","ProductRepository","save(Product)","Hibernate executes UPDATE products SET name=?, description=?, price=? WHERE id=?"),
    @("9","ProductController","N/A","Returns updated Product as JSON with HTTP 200 OK")
)

AddHeading "6.5 Delete Product - DELETE /api/products/{id}" 2
AddTable @("Step","Class","Method","Action") @(
    @("1","HTTP Client","N/A","Sends DELETE /api/products/{id} with numeric id in path"),
    @("2","DispatcherServlet","N/A","Routes to ProductController.deleteProduct(Long id)"),
    @("3","ProductController","deleteProduct(Long)","Delegates to productService.deleteProduct(id)"),
    @("4","ProductService","deleteProduct(Long)","Calls getProductById(id) to verify existence before deletion"),
    @("5","ProductService","getProductById(Long)","Calls productRepository.findById(id); throws ResourceNotFoundException if absent"),
    @("6","ProductService","N/A","Calls productRepository.delete(existing) with the fetched entity"),
    @("7","ProductRepository","delete(Product)","Hibernate executes DELETE FROM products WHERE id=?"),
    @("8","ProductController","N/A","Returns HTTP 204 No Content with empty body")
)

AddHeading "6.6 Validation Failure Flow" 2
AddTable @("Step","Class","Method","Action") @(
    @("1","Spring MVC","N/A","@Valid annotation on method parameter triggers Jakarta Bean Validation before method body executes"),
    @("2","Spring MVC","N/A","Constraint violation detected: MethodArgumentNotValidException thrown with list of FieldError objects"),
    @("3","GlobalExceptionHandler","handleValidationErrors(MethodArgumentNotValidException)","Intercepts exception; iterates ex.getBindingResult().getFieldErrors()"),
    @("4","GlobalExceptionHandler","N/A","Builds Map: field name -> default message (e.g. name -> Name is required)"),
    @("5","GlobalExceptionHandler","N/A","Returns HTTP 400 Bad Request with body: timestamp, status: 400, error: Validation Failed, messages: {field map}")
)

# ── 7. All Functional Flows ───────────────────────────────────────────────────
AddHeading "7. All Functional Flows" 1

AddHeading "7.1 Product Creation Flow" 2
AddBullet "Business Trigger: A client submits a new product for catalog entry via POST /api/products"
AddBullet "Processing Step 1: Request body deserialized into Product entity by Jackson; Jakarta Validation enforced"
AddBullet "Processing Step 2: Validated Product passed to ProductService.createProduct()"
AddBullet "Processing Step 3: ProductRepository.save() triggers Hibernate INSERT; IDENTITY column auto-assigns id"
AddBullet "Output: Persisted Product object returned as JSON with HTTP 201 Created; includes generated id field"
AddBullet "Failure: If name is blank or price is null or <= 0, HTTP 400 returned with field-level validation errors"

AddHeading "7.2 Product Retrieval Flow (All Products)" 2
AddBullet "Business Trigger: A client requests the full product catalog via GET /api/products"
AddBullet "Processing Step 1: No query parameters, filtering, or pagination applied"
AddBullet "Processing Step 2: ProductRepository.findAll() executes SELECT * FROM products"
AddBullet "Output: JSON array of all Product objects with HTTP 200 OK; empty array if no records exist"

AddHeading "7.3 Product Retrieval Flow (Single Product)" 2
AddBullet "Business Trigger: A client needs details of a specific product via GET /api/products/{id}"
AddBullet "Processing Step 1: id extracted from URI path variable; passed to ProductService.getProductById()"
AddBullet "Processing Step 2: ProductRepository.findById(id) executes SELECT by primary key"
AddBullet "Success Output: Matching Product as JSON with HTTP 200 OK"
AddBullet "Failure Output: HTTP 404 with body: timestamp, status: 404, error: Not Found, message: Product not found with id: {id}"

AddHeading "7.4 Product Update Flow" 2
AddBullet "Business Trigger: A client modifies an existing product record via PUT /api/products/{id}"
AddBullet "Processing Step 1: Request body validated; existing product fetched by id"
AddBullet "Processing Step 2: name, description, and price fields of the fetched entity are overwritten with request values"
AddBullet "Processing Step 3: Modified entity saved via productRepository.save(); Hibernate executes UPDATE statement"
AddBullet "Success Output: Updated Product object as JSON with HTTP 200 OK"
AddBullet "Failure Output: HTTP 404 if product ID not found; HTTP 400 if request body fails validation"

AddHeading "7.5 Product Deletion Flow" 2
AddBullet "Business Trigger: A client permanently removes a product from the catalog via DELETE /api/products/{id}"
AddBullet "Processing Step 1: Product existence verified by fetching entity from database"
AddBullet "Processing Step 2: productRepository.delete(entity) executes Hibernate DELETE statement"
AddBullet "Success Output: HTTP 204 No Content with empty response body"
AddBullet "Failure Output: HTTP 404 with structured error body if product ID does not exist"

# ── 8. APIs and Interfaces ────────────────────────────────────────────────────
AddHeading "8. APIs and Interfaces" 1
AddTable @("HTTP Method","Endpoint","Request Body","Response Body","HTTP Status","Service Method") @(
    @("POST","/api/products","{ name: string, description: string, price: decimal }","Product object with generated id","201 Created / 400 Bad Request","ProductService.createProduct()"),
    @("GET","/api/products","None","Array of Product objects (may be empty)","200 OK","ProductService.getAllProducts()"),
    @("GET","/api/products/{id}","None","Single Product object","200 OK / 404 Not Found","ProductService.getProductById()"),
    @("PUT","/api/products/{id}","{ name: string, description: string, price: decimal }","Updated Product object","200 OK / 404 Not Found / 400 Bad Request","ProductService.updateProduct()"),
    @("DELETE","/api/products/{id}","None","Empty body","204 No Content / 404 Not Found","ProductService.deleteProduct()")
)

AddHeading "Error Response Structures" 2
AddHeading "404 Not Found" 3
AddBody "{ timestamp: <LocalDateTime>, status: 404, error: Not Found, message: Product not found with id: {id} }"
AddHeading "400 Bad Request - Validation Failed" 3
AddBody "{ timestamp: <LocalDateTime>, status: 400, error: Validation Failed, messages: { name: Name is required, price: Price is required } }"

# ── 9. Data Model / Database ──────────────────────────────────────────────────
AddHeading "9. Data Model / Database" 1

AddHeading "Entity: Product" 2
AddTable @("Field","Java Type","Column Name","Constraints") @(
    @("id","Long","id","Primary Key, Auto-generated via IDENTITY strategy, Not Null"),
    @("name","String","name","Not Null, @NotBlank validated (Name is required), no length limit set"),
    @("description","String","description","Nullable, max length 500 characters via @Column(length=500)"),
    @("price","BigDecimal","price","Not Null, @NotNull validated, @DecimalMin(0.0 exclusive) validated (Price must be greater than 0)")
)

AddHeading "Table: products" 2
AddBullet "Table name: products (set by @Table(name = products) on the Product entity)"
AddBullet "Primary Key: id, Long, auto-incremented by H2 IDENTITY column"
AddBullet "DDL strategy: spring.jpa.hibernate.ddl-auto=update creates or updates the schema on startup"
AddBullet "No foreign keys or entity relationships defined; this is a single-entity service"

AddHeading "Repository: ProductRepository" 2
AddBullet "Interface: com.example.crudservice.repository.ProductRepository"
AddBullet "Extends: JpaRepository<Product, Long>"
AddBullet "No custom queries, named queries, or JPQL methods defined"
AddBullet "Inherited methods utilized by the service: save(), findById(), findAll(), delete()"

AddHeading "Database Runtime Details" 2
AddBullet "Database engine: H2 in-memory (data does not survive application restart)"
AddBullet "JDBC URL: jdbc:h2:mem:cruddb"
AddBullet "Username: sa, Password: (none)"
AddBullet "H2 Console UI: http://localhost:8080/h2-console"
AddBullet "SQL output: All executed statements printed to console via spring.jpa.show-sql=true"

# ── 10. Configuration and Runtime Behavior ────────────────────────────────────
AddHeading "10. Configuration and Runtime Behavior" 1
AddTable @("Property","Value","Purpose") @(
    @("spring.application.name","crudservice","Application identifier used in logs and service discovery"),
    @("server.port","8080","HTTP port the embedded Tomcat listens on"),
    @("spring.datasource.url","jdbc:h2:mem:cruddb","H2 in-memory JDBC connection URL; database name is cruddb"),
    @("spring.datasource.driverClassName","org.h2.Driver","JDBC driver class for H2"),
    @("spring.datasource.username","sa","Database connection username"),
    @("spring.datasource.password","(empty)","No password configured"),
    @("spring.jpa.database-platform","org.hibernate.dialect.H2Dialect","Hibernate SQL dialect optimized for H2"),
    @("spring.jpa.hibernate.ddl-auto","update","Auto-creates or updates schema on startup from entity definitions"),
    @("spring.jpa.show-sql","true","Logs all Hibernate-generated SQL statements to stdout"),
    @("spring.h2.console.enabled","true","Enables the H2 browser-based database console"),
    @("spring.h2.console.path","/h2-console","URL path to access the H2 console UI")
)
AddBody "All configuration lives in src/main/resources/application.properties. No Spring profiles (dev, prod, staging) are defined. No environment variable overrides or externalized configuration (Vault, Config Server) are configured."

# ── 11. External Integrations ─────────────────────────────────────────────────
AddHeading "11. External Integrations" 1
AddBody "This microservice has no external integrations. It operates as a fully self-contained service. There are no calls to external REST or SOAP APIs, no message broker connections (Kafka, RabbitMQ, ActiveMQ), no distributed caching (Redis, Hazelcast), no service registry (Eureka, Consul), no security provider (OAuth2, Keycloak, LDAP), and no observability agents (Zipkin, Micrometer exporters). All runtime dependencies are embedded within the application itself."

# ── 12. Logging and Error Handling ───────────────────────────────────────────
AddHeading "12. Logging and Error Handling" 1

AddHeading "SQL Logging" 2
AddBody "All JPA-generated SQL statements (INSERT, SELECT, UPDATE, DELETE) are printed to standard output via spring.jpa.show-sql=true. No SQL formatting or parameter binding logging is configured."

AddHeading "Exception Handling Strategy" 2
AddBody "Centralized exception handling is implemented via GlobalExceptionHandler annotated with @RestControllerAdvice. It intercepts exceptions thrown from any @RestController in the application before Spring generates an error response."

AddHeading "Handled Exceptions" 2
AddTable @("Exception Class","Trigger Condition","HTTP Status","Response Body Fields") @(
    @("ResourceNotFoundException","Product not found by ID in ProductService.getProductById()","404 Not Found","timestamp (LocalDateTime), status (404), error (Not Found), message (Product not found with id: {id})"),
    @("MethodArgumentNotValidException","@Valid annotation fails on POST or PUT request body","400 Bad Request","timestamp (LocalDateTime), status (400), error (Validation Failed), messages (Map of field -> constraint message)")
)

AddHeading "Logging Framework" 2
AddBody "No custom Logback or Log4j2 configuration is present. Spring Boot default logging (Logback) runs at INFO level. No application-level Logger instances (SLF4J, Log4j) are declared in any class. Logging output consists entirely of Spring framework and Hibernate internal logs."

AddHeading "Scheduling" 2
AddBody "No @Scheduled annotations or @EnableScheduling configuration is present. The application does not run any background, periodic, or timed tasks."

# ── 13. Risks and Assumptions ─────────────────────────────────────────────────
AddHeading "13. Risks and Assumptions" 1
AddTable @("#","Type","Description","Impact") @(
    @("1","Risk","H2 in-memory database: all product data is permanently lost on application restart","High - not suitable for any production or persistent-data use case"),
    @("2","Risk","No authentication or authorization: all five API endpoints are publicly accessible without credentials or tokens","High - significant security gap for any shared or internet-facing deployment"),
    @("3","Risk","GET /api/products has no pagination or filtering: returns entire products table in a single response","Medium - potential out-of-memory or high-latency issue at large data volumes"),
    @("4","Risk","spring.jpa.hibernate.ddl-auto=update applied uniformly: may silently alter or drop schema columns in non-dev environments","Medium - should be set to validate or none in staging and production"),
    @("5","Risk","No HTTPS or TLS configuration: all HTTP traffic is transmitted in plaintext","High - sensitive product or business data exposed in transit"),
    @("6","Risk","No API versioning strategy: breaking changes to /api/products will immediately impact all consumers","Medium - adopt URL versioning such as /api/v1/products before introducing breaking changes"),
    @("7","Risk","No integration or contract tests: only a context-loads smoke test exists","Low-Medium - functional regressions may not be caught before deployment"),
    @("8","Assumption","Application is intended solely for development, learning, or demonstration purposes","Low - production readiness requires persistent database, authentication, HTTPS, and observability"),
    @("9","Assumption","Product entity represents the complete domain model; no additional entities or relationships are planned","Low - expanding the domain will require migration tooling such as Flyway or Liquibase"),
    @("10","Assumption","Single-node deployment; no clustering, load balancing, or distributed state is required","Low - scaling horizontally will require a shared external database and session-less API design")
)

# ── Save ──────────────────────────────────────────────────────────────────────
$doc.SaveAs2($outputPath, 16)
$doc.Close()
$word.Quit()
Write-Host "Saved: $outputPath"
