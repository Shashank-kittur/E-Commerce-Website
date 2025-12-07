from flask import Flask, render_template, request, redirect, url_for, session
import pandas as pd
from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
import os
from openpyxl import Workbook
from flask import flash

app = Flask(__name__)

excel_path = 'data.xlsx'
analyzer = SentimentIntensityAnalyzer()
app.secret_key = 'your-secret-key'  # Replace with env var in production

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

def save_review(username, product_id, review_text, rating):
    reviews = load_reviews()
    new_review = pd.DataFrame([{
        'username': username,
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
        ws_products.append(['id', 'name', 'description', 'image_url'])

        wb.create_sheet(title='reviews').append(['product_id', 'review', 'rating'])
        wb.create_sheet(title='users').append(['username', 'password'])  # new users sheet
        wb.save(excel_path)

        wb.create_sheet(title='purchases').append(['username', 'product_id'])

    else:
        xls = pd.ExcelFile(excel_path)
        sheet_names = xls.sheet_names
        with pd.ExcelWriter(excel_path, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
            if 'products' not in sheet_names:
                pd.DataFrame(columns=['id', 'name', 'description', 'image_url']).to_excel(writer, sheet_name='products', index=False)
            if 'reviews' not in sheet_names:
                pd.DataFrame(columns=['product_id', 'review', 'rating']).to_excel(writer, sheet_name='reviews', index=False)
            if 'users' not in sheet_names:
                pd.DataFrame(columns=['username', 'password']).to_excel(writer, sheet_name='users', index=False)
            #if 'purchases' not in sheet_names:
            #    pd.DataFrame(columns=['username', 'product_id']).to_excel(writer, sheet_name='purchases', index=False)

            
from flask import session
from werkzeug.security import generate_password_hash, check_password_hash

def load_users():
    return pd.read_excel(excel_path, sheet_name='users')

def save_user(username, password):
    users = load_users()
    if username in users['username'].values:
        return False  # user already exists
    hashed_pw = generate_password_hash(password)
    new_user = pd.DataFrame([{'username': username, 'password': hashed_pw}])
    updated_users = pd.concat([users, new_user], ignore_index=True)
    with pd.ExcelWriter(excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        updated_users.to_excel(writer, sheet_name='users', index=False)
    return True

def authenticate_user(username, password):
    users = load_users()
    user_row = users[users['username'] == username]
    if user_row.empty:
        return False
    return check_password_hash(user_row.iloc[0]['password'], password)

@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        if save_user(username, password):
            return redirect(url_for('login'))
        return "User already exists!", 400
    return render_template('register.html')

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        if authenticate_user(username, password):
            session['username'] = username
            return redirect(url_for('index'))
        return "Invalid credentials!", 401
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.pop('username', None)
    return redirect(url_for('login'))

@app.route('/')
def index():
    if 'username' not in session:
        return redirect(url_for('login'))

    products = load_products().to_dict(orient='records')
    username = session.get('username')
    return render_template('index.html', products=products, username=username)


@app.route('/about')
def about():
    return render_template('about.html')

@app.route('/contact')
def contact():
    return render_template('contact.html')


@app.route('/product/<int:product_id>')
def product_detail(product_id):
    products = load_products()
    reviews = load_reviews()
    purchases = pd.read_excel(excel_path, sheet_name='purchases')

    product_data = products[products['id'] == product_id]
    if product_data.empty:
        return "Product not found", 404

    product = product_data.to_dict(orient='records')[0]
    product['image_url'] = url_for('static', filename=f'images/{product["image_url"]}')

    # ✅ Filter reviews by users who purchased the product
    valid_users = purchases[purchases['product_id'] == product_id]['username'].unique()
    product_reviews_df = reviews[
        (reviews['product_id'] == product_id) & 
        (reviews['username'].isin(valid_users))
    ]

    product_reviews = product_reviews_df.to_dict(orient='records')
    average_rating = round(product_reviews_df['rating'].mean(), 2) if not product_reviews_df.empty else None

    return render_template(
        'product.html',
        product=product,
        reviews=product_reviews,
        average_rating=average_rating
    )

def has_purchased(username, product_id):
    purchases = pd.read_excel(excel_path, sheet_name='purchases')
    return not purchases[(purchases['username'] == username) & (purchases['product_id'] == product_id)].empty


'''@app.route('/submit_review/<int:product_id>', methods=['POST'])
def submit_review(product_id):
    if 'username' not in session:
        return "You must be logged in to submit a review.", 403

    username = session['username']  # ✅ assign this BEFORE using it

    reviews = load_reviews()
    if not reviews[(reviews['username'] == username) & (reviews['product_id'] == product_id)].empty:
        return "You have already reviewed this product.", 400

    if not has_purchased(username, product_id):
        return "You can only review products you have purchased.", 403

    review_text = request.form['review']
    rating = get_sentiment_rating(review_text)
    save_review(username, product_id, review_text, rating)
    return redirect(url_for('product_detail', product_id=product_id))
'''

@app.route('/submit_review/<int:product_id>', methods=['POST'])
def submit_review(product_id):
    if 'username' not in session:
        return redirect(url_for('login'))

    username = session['username']
    reviews = load_reviews()

    if not reviews[(reviews['username'] == username) & (reviews['product_id'] == product_id)].empty:
        return redirect(url_for('product_detail', product_id=product_id, error='already_reviewed'))

    if not has_purchased(username, product_id):
        return redirect(url_for('product_detail', product_id=product_id, error='not_purchased'))

    review_text = request.form['review']
    rating = get_sentiment_rating(review_text)
    save_review(username, product_id, review_text, rating)
    return redirect(url_for('product_detail', product_id=product_id, success='reviewed'))


@app.route('/purchase/<int:product_id>', methods=['POST'])
def purchase(product_id):
    if 'username' not in session:
        return redirect(url_for('login'))

    username = session['username']
    purchases = pd.read_excel(excel_path, sheet_name='purchases')

    if not purchases[(purchases['username'] == username) & (purchases['product_id'] == product_id)].empty:
        return redirect(url_for('product_detail', product_id=product_id))

    new_purchase = pd.DataFrame([{'username': username, 'product_id': product_id}])
    updated_purchases = pd.concat([purchases, new_purchase], ignore_index=True)

    with pd.ExcelWriter(excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        updated_purchases.to_excel(writer, sheet_name='purchases', index=False)

    return redirect(url_for('product_detail', product_id=product_id))

@app.route('/buy/<int:product_id>', methods=['GET', 'POST'])
def buy(product_id):
    if 'username' not in session:
        return redirect(url_for('login'))

    products = load_products()
    product_row = products[products['id'] == product_id]
    if product_row.empty:
        return "Product not found", 404

    product = product_row.to_dict(orient='records')[0]
    return render_template('payment.html', product=product)


@app.route('/confirm_purchase/<int:product_id>', methods=['POST'])
def confirm_purchase(product_id):
    if 'username' not in session:
        return redirect(url_for('login'))

    username = session['username']
    quantity = int(request.form['quantity'])
    payment_method = request.form['payment_method']
    address = request.form.get('address', '')
    card_number = request.form.get('card_number', '')
    card_expiry = request.form.get('card_expiry', '')
    card_cvv = request.form.get('card_cvv', '')

    # Store purchase details
    new_data = pd.DataFrame([{
        'username': username,
        'product_id': product_id,
        'quantity': quantity,
        'payment_method': payment_method,
        'address': address,
        'card_number': card_number if payment_method == 'card' else 'N/A'
    }])

    existing = pd.read_excel(excel_path, sheet_name='purchases')
    updated = pd.concat([existing, new_data], ignore_index=True)

    with pd.ExcelWriter(excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        updated.to_excel(writer, sheet_name='purchases', index=False)

    return redirect(url_for('product_detail', product_id=product_id))




if __name__ == '__main__':
    initialize_excel_file()
    app.run(debug=True)
