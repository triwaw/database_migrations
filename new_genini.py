from flask import Flask, request, jsonify

# http://localhost:5000/insert-book

app = Flask(__name__)

@app.route('/insert-book', methods=['POST'])
def insert_book():
    data = request.get_json()
    if not data:
        return jsonify({"error": "No JSON data provided"}), 400

    # 1. Handle both structures gracefully
    if 'books' in data and isinstance(data['books'], list) and len(data['books']) > 0:
        # For the old format that used an array wrapper
        book = data['books'][0]
        # If poet_slug was used instead of poet_id, keep your mapping logic here if needed
        poet_id = data.get('poet_id') 
    else:
        # For the new flat format sent for the missing 9 poets
        book = data
        poet_id = data.get('poet_id')

    # 2. Extract values safely using .get() to avoid KeyErrors
    title_urdu = book.get('title_urdu')
    title_english = book.get('title_english')
    slug = book.get('slug')
    description_urdu = book.get('description_urdu')
    description_english = book.get('description_english')
    year = book.get('year')
    cover_image = book.get('cover_image')
    is_featured = book.get('is_featured', 1)
    is_published = book.get('is_published', 1)
    meta_title = book.get('meta_title')
    meta_description = book.get('meta_description')

    if not poet_id:
        return jsonify({"error": "Missing poet_id or identification"}), 400

    # --- Your SQL Database Insertion Code Here ---
    # Example:
    # cursor.execute("INSERT INTO poet_books (...) VALUES (...)")
    # ---------------------------------------------

    return jsonify({"success": True, "message": f"Book '{title_english}' inserted successfully for poet_id {poet_id}"}), 200

if __name__ == '__main__':
    app.run(debug=True)