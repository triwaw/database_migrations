import pymysql
from flask import Flask, request, jsonify

app = Flask(__name__)

# Your exact configuration mapping
DB_CONFIG = {
    "host": "127.0.0.1",
    "port": 3307, # Explicitly targeting your XAMPP 3307 port
    "user": "root",
    "password": "",
    "database": "poetry",
    "charset": "utf8mb4",
    "cursorclass": pymysql.cursors.DictCursor
}

@app.route('/insert-book', methods=['POST'])
def insert_book():
    data = request.json
    slug = data.get('poet_slug')
    book = data.get('books')[0]
    
    query = """
    INSERT IGNORE INTO poet_books (
        id, poet_id, title_urdu, title_english, slug, 
        description_urdu, description_english, year, 
        cover_image, is_featured, is_published, 
        meta_title, meta_description, views, created_at, updated_at
    ) VALUES (
        NULL,
        (SELECT id FROM poets WHERE slug = %s LIMIT 1),
        %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, 0, NOW(), NOW()
    );
    """
    
    params = (
        slug,
        book['title_urdu'], book['title_english'], book['slug'],
        book['description_urdu'], book['description_english'], book['year'],
        book['cover_image'], book['is_featured'], book['is_published'],
        book['meta_title'], book['meta_description']
    )
    
    try:
        # Establish connection using your schema
        conn = pymysql.connect(**DB_CONFIG)
        with conn.cursor() as cursor:
            affected_rows = cursor.execute(query, params)
            conn.commit()
            
            if affected_rows > 0:
                status = "SUCCESS: Record inserted correctly."
            else:
                status = "SKIPPED: Duplicate entry found or Poet Slug match failed."
                
        return jsonify({"status": "OK", "message": status}), 200

    except Exception as e:
        return jsonify({"status": "ERROR", "message": str(e)}), 500
    finally:
        if 'conn' in locals() and conn.open:
            conn.close()

if __name__ == '__main__':
    print("Server running on http://127.0.0.1:5000")
    app.run(port=5000, debug=True)