from flask import Flask, render_template, request, redirect, url_for
import pandas as pd
from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
import os
from openpyxl import Workbook

app = Flask(__name__)
excel_path = 'data.xlsx'
analyzer = SentimentIntensityAnalyzer()

def get_sentiment_rating(text):
    score = analyzer.polarity_scores(text)['compound']
    if score >= 0.5:
        return 5
    elif score >= 0.1:
        return 4
    elif score > -0.1:
        return 3
    elif score > -0.5:
        return 2
    else:
        return 1

def load_products():
    return pd.read_excel(excel_path, sheet_name='products')

def load_reviews():
    return pd.read_excel(excel_path, sheet_name='reviews')

def save_review(product_id, review_text, rating):
    reviews = load_reviews()
    new_review = pd.DataFrame([{
        'product_id': product_id,
        'review': review_text,
        'rating': rating
    }])
    updated_reviews = pd.concat([reviews, new_review], ignore_index=True)
    with pd.ExcelWriter(excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        updated_reviews.to_excel(writer, sheet_name='reviews', index=False)

def initialize_excel_file():
    if not os.path.exists(excel_path):
        wb = Workbook()
        ws_products = wb.active
        ws_products.title = 'products'
        ws_products.append(['id', 'name', 'description', 'image_url'])  # ✅ updated header
        ws_reviews = wb.create_sheet(title='reviews')
        ws_reviews.append(['product_id', 'review', 'rating'])
        wb.save(excel_path)
    else:
        xls = pd.ExcelFile(excel_path)
        sheet_names = xls.sheet_names
        with pd.ExcelWriter(excel_path, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
            if 'products' not in sheet_names:
                pd.DataFrame(columns=['id', 'name', 'description', 'image_url']).to_excel(writer, sheet_name='products', index=False)
            if 'reviews' not in sheet_names:
                pd.DataFrame(columns=['product_id', 'review', 'rating']).to_excel(writer, sheet_name='reviews', index=False)

@app.route('/')
def index():
    products = load_products().to_dict(orient='records')
    return render_template('index.html', products=products)

@app.route('/product/<int:product_id>')
def product_detail(product_id):
    products = load_products()
    reviews = load_reviews()

    product_data = products[products['id'] == product_id]
    if product_data.empty:
        return "Product not found", 404

    product = product_data.to_dict(orient='records')[0]
    product_reviews_df = reviews[reviews['product_id'] == product_id]
    product_reviews = product_reviews_df.to_dict(orient='records')

    average_rating = None
    if not product_reviews_df.empty:
        average_rating = round(product_reviews_df['rating'].mean(), 2)

    return render_template(
        'product.html',
        product=product,
        reviews=product_reviews,
        average_rating=average_rating
    )

@app.route('/submit_review/<int:product_id>', methods=['POST'])
def submit_review(product_id):
    review_text = request.form['review']
    rating = get_sentiment_rating(review_text)
    save_review(product_id, review_text, rating)
    return redirect(url_for('product_detail', product_id=product_id))

if __name__ == '__main__':
    initialize_excel_file()
    app.run(debug=True)
