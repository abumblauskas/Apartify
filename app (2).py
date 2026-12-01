import os
from pathlib import Path
os.chdir(Path(__file__).resolve().parent)
os.environ["GRADIO_ANALYTICS_ENABLED"] = "False"
import matplotlib
matplotlib.use("Agg")

# Import libraries needed for our app

import gradio as gr
import pandas as pd
import matplotlib.pyplot as plt


import pandas as pd
import matplotlib.pyplot as plt

# Read the ZIP Comparison worksheet
zip_data = pd.read_excel(
    "COMP150 Check-In.xlsx",
    sheet_name="ZIP Comparison"
)

# Convert ZIP codes to strings
zip_data["Chicago ZIP"] = zip_data["Chicago ZIP"].astype(str)


# Import the Monthly Trend worksheet from our Excel file
monthly_data = pd.read_excel(
    "COMP150 Check-In.xlsx",
    sheet_name="Monthly Trend"
)

# Convert the Month column into dates
monthly_data["Month"] = pd.to_datetime(monthly_data["Month"])



# Create a custom Sage & Serenity theme
import gradio as gr

sage_theme = gr.themes.Soft(
    primary_hue=gr.themes.colors.green,
    secondary_hue=gr.themes.colors.stone,
    neutral_hue=gr.themes.colors.stone,
    font=[
        gr.themes.GoogleFont("DM Sans"),
        "Arial",
        "sans-serif"
    ]
).set(
    body_background_fill="#F6F7F0",
    body_text_color="#3D5543",
    block_background_fill="#FFFFFF",
    block_border_color="#C9D5BD",
    block_title_text_color="#3D5543",
    button_primary_background_fill="#849B79",
    button_primary_background_fill_hover="#657E5B",
    button_primary_text_color="#FFFFFF",
    button_secondary_background_fill="#E9DFD0",
    button_secondary_text_color="#3D5543",
    input_background_fill="#FFFFFF"
)


# Customize the appearance of our app
custom_css = """
.gradio-container {
    max-width: 1100px !important;
    margin: auto !important;
}

h1 {
    font-family: Georgia, serif !important;
    color: #3D5543 !important;
    text-align: center;
    font-size: 42px !important;
}

h2 {
    font-family: Georgia, serif !important;
    color: #3D5543 !important;
}

h3 {
    color: #657E5B !important;
}

button {
    border-radius: 14px !important;
    font-weight: 600 !important;
}

input, textarea {
    border-radius: 12px !important;
}

footer {
    display: none !important;
}
"""


# Add additional styling for our homepage

custom_css += """

#hero-image {
    border: none !important;
    border-radius: 20px !important;
    overflow: hidden !important;
    padding: 0 !important;
}

#hero-image img {
    object-fit: cover !important;
    border-radius: 20px !important;
}

.welcome-section {
    text-align: center;
    padding: 25px 15px 10px;
}

.eyebrow {
    font-size: 11px;
    letter-spacing: 4px;
    color: #657E5B;
    font-weight: 600;
}

.welcome-section h2 {
    font-family: Georgia, serif !important;
    font-size: 38px !important;
    color: #3D5543 !important;
    margin: 15px 0;
}

.welcome-description {
    font-size: 17px;
    color: #65765D;
    max-width: 600px;
    margin: auto;
    line-height: 1.8;
}

.feature-grid {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 20px;
    margin-top: 25px;
    margin-bottom: 25px;
}

.feature-card {
    background: #FFFFFF;
    border: 1px solid #C9D5BD;
    border-radius: 18px;
    padding: 25px 18px;
    text-align: center;
    box-shadow: 0 4px 12px rgba(61,85,67,0.05);
}

.feature-icon {
    font-size: 38px;
    color: #849B79;
    margin-bottom: 10px;
}

.feature-card h3 {
    font-family: Georgia, serif !important;
    font-size: 21px !important;
    color: #3D5543 !important;
}

.feature-card p {
    font-size: 14px;
    color: #65765D;
    line-height: 1.6;
}

.homepage-tagline {
    text-align: center;
    font-style: italic;
    color: #657E5B;
    padding: 15px;
    font-family: Georgia, serif;
}

@media (max-width: 600px) {
    .feature-grid {
        grid-template-columns: 1fr;
    }
}

"""


# Additional styling for the budget calculator

custom_css += """

.budget-card {
    background: #FFFFFF !important;
    border: 1px solid #C9D5BD !important;
    border-radius: 20px !important;
    padding: 25px !important;
    margin-bottom: 10px !important;
    box-shadow: 0 4px 12px rgba(61,85,67,0.05);
}

.budget-icon {
    font-size: 35px;
    color: #849B79;
    margin-bottom: 10px;
}

.budget-card h3 {
    font-family: Georgia, serif !important;
    font-size: 23px !important;
    color: #3D5543 !important;
    margin-bottom: 8px;
}

.budget-description {
    color: #65765D;
    font-size: 14px;
    line-height: 1.6;
    margin-bottom: 15px;
}

.budget-card input {
    background: #F6F7F0 !important;
    border: 1px solid #C9D5BD !important;
    border-radius: 12px !important;
    font-size: 22px !important;
    color: #3D5543 !important;
    padding: 15px !important;
}

.budget-tip {
    background: #E9DFD0;
    border-radius: 16px;
    padding: 22px 25px;
    margin-top: 10px;
    margin-bottom: 10px;
}

.budget-tip h3 {
    font-family: Georgia, serif !important;
    color: #3D5543 !important;
    font-size: 21px !important;
}

.budget-tip p {
    color: #65765D;
    font-size: 14px;
    line-height: 1.7;
}

"""


# Additional styling for our financial results dashboard

custom_css += """

.result-grid {
    display: grid;
    grid-template-columns: repeat(2, 1fr);
    gap: 20px;
    margin-top: 20px;
    margin-bottom: 25px;
}

.result-card {
    background: #FFFFFF;
    border: 1px solid #C9D5BD;
    border-radius: 20px;
    padding: 30px;
    box-shadow: 0 4px 12px rgba(61,85,67,0.05);
}

.result-card p {
    font-size: 15px;
    color: #65765D;
    margin-bottom: 10px;
}

.result-card h2 {
    font-family: Georgia, serif !important;
    font-size: 36px !important;
    color: #3D5543 !important;
    margin: 12px 0;
}

.result-card small {
    font-size: 12px;
    color: #65765D;
}

.affordability-message {
    padding: 25px;
    border-radius: 18px;
    margin: 20px 0;
}

.affordability-message h3 {
    font-family: Georgia, serif !important;
    font-size: 23px !important;
    color: #3D5543 !important;
}

.affordability-message p {
    color: #3D5543;
    font-size: 15px;
    line-height: 1.8;
}

@media (max-width: 600px) {
    .result-grid {
        grid-template-columns: 1fr;
    }
}

"""


# Additional styling for our privacy policy page

custom_css += """

.privacy-card {
    background: #FFFFFF;
    border: 1px solid #C9D5BD;
    border-radius: 20px;
    padding: 35px;
    margin-top: 25px;
    margin-bottom: 30px;
    box-shadow: 0 4px 12px rgba(61,85,67,0.05);
}

.privacy-card h2 {
    font-family: Georgia, serif !important;
    font-size: 30px !important;
    color: #3D5543 !important;
}

.privacy-card h3 {
    font-family: Georgia, serif !important;
    font-size: 21px !important;
    color: #3D5543 !important;
    margin-top: 28px;
    margin-bottom: 12px;
}

.privacy-card p {
    color: #65765D;
    font-size: 15px;
    line-height: 1.9;
}

.privacy-card hr {
    border: none;
    border-top: 1px solid #C9D5BD;
    margin: 25px 0;
}

"""

# Restore calculator styling and add results styling.
# Run after the original CSS and homepage CSS cells.
import math
import matplotlib.pyplot as plt

app_css = custom_css + """
.budget-card, .result-card {
    background: #FFFFFF !important;
    border: 1px solid #C9D5BD !important;
    border-radius: 20px !important;
    padding: 25px !important;
    margin-bottom: 10px !important;
    box-shadow: 0 4px 12px rgba(61,85,67,0.05);
}
.budget-icon {font-size: 35px; color: #849B79; margin-bottom: 10px;}
.budget-card h3, .affordability-message h3, .budget-tip h3 {
    font-family: Georgia, serif !important;
    font-size: 23px !important;
    color: #3D5543 !important;
}
.budget-description, .result-card p, .result-card small {
    color: #65765D; font-size: 14px; line-height: 1.6;
}
.budget-card input {
    background: #F6F7F0 !important;
    border: 1px solid #C9D5BD !important;
    border-radius: 12px !important;
    font-size: 22px !important;
    color: #3D5543 !important;
    padding: 15px !important;
}
.budget-tip, .affordability-message {
    border-radius: 18px; padding: 25px; margin: 20px 0;
    color: #3D5543;
}
.budget-tip {background: #E9DFD0;}
.result-grid {display: grid; grid-template-columns: repeat(2, 1fr); gap: 20px;}
.result-card h2 {font-family: Georgia, serif !important; font-size: 36px !important; color: #3D5543 !important;}
@media (max-width: 600px) {.result-grid {grid-template-columns: 1fr;}}
"""

# Rental market styling (kept separate from the other pages)
app_css += """
.market-panel {background: white !important; border: 1px solid #C9D5BD !important; border-radius: 20px !important; padding: 24px !important; margin-bottom: 16px;}
.market-stats {display:grid; grid-template-columns:repeat(3,1fr); gap:16px; margin:20px 0;}
.market-stat {background:white; border:1px solid #C9D5BD; border-radius:18px; padding:22px;}
.market-stat h2, .market-price h2 {font-family:Georgia,serif !important; color:#3D5543 !important; font-size:30px !important;}
.market-price {background:#F6F7F0; border-radius:14px; padding:20px; text-align:center;}
@media(max-width:600px){.market-stats{grid-template-columns:1fr;}}
"""

import pandas as pd
from matplotlib.ticker import StrMethodFormatter

# Prepare a separate copy so the original rental data stays unchanged.
market_data = zip_data[["Chicago ZIP", "Sep 2026 typical rent ($)"]].copy()
market_data.columns = ["ZIP", "Rent"]
market_data["ZIP"] = market_data["ZIP"].astype(str)
market_data["Rent"] = pd.to_numeric(market_data["Rent"], errors="coerce")
market_data = market_data.dropna(subset=["Rent"]).sort_values("Rent")

def market_summary():
    low, high = market_data.iloc[0], market_data.iloc[-1]
    return f"""<div class="market-stats">
    <div class="market-stat"><p>Lowest typical rent</p><h2>${low['Rent']:,.0f}</h2><p>ZIP {low['ZIP']}</p></div>
    <div class="market-stat"><p>Highest typical rent</p><h2>${high['Rent']:,.0f}</h2><p>ZIP {high['ZIP']}</p></div>
    <div class="market-stat"><p>Historical data</p><h2>2015–26</h2><p>Chicago rental trends</p></div></div>"""

def market_lookup(zip_code):
    match = market_data[market_data["ZIP"] == str(zip_code)]
    if match.empty:
        return "<p>No rental data available for this ZIP code.</p>"
    return f"""<div class="market-price"><p>Typical monthly rent · September 2026</p><h2>${match.iloc[0]['Rent']:,.2f}</h2><p>ZIP {match.iloc[0]['ZIP']}</p></div>"""

def market_zip_plot():
    fig, ax = plt.subplots(figsize=(10, 11))
    ax.barh(market_data["ZIP"], market_data["Rent"], color="#849B79")
    ax.set_xlabel("Typical monthly rent ($)")
    ax.xaxis.set_major_formatter(StrMethodFormatter("${x:,.0f}"))
    ax.tick_params(axis="y", labelsize=8)
    ax.grid(axis="x", alpha=.2)
    ax.set_axisbelow(True)
    for side in ["top", "right", "left"]:
        ax.spines[side].set_visible(False)
    fig.tight_layout()
    plt.close(fig)
    return fig

def market_trend_plot():
    data = monthly_data.copy()
    data["Month"] = pd.to_datetime(data["Month"])
    data = data.sort_values("Month")
    x = data["Month"].to_numpy()
    y = pd.to_numeric(data["Mean Chicago ZIP ZORI ($)"], errors="coerce").to_numpy(dtype=float)
    fig, ax = plt.subplots(figsize=(10, 4))
    ax.plot(x, y, color="#657E5B", linewidth=2.5)
    ax.fill_between(x, y, min(y[pd.notna(y)]) * .95, color="#C9D5BD", alpha=.4)
    ax.set_ylabel("Mean monthly rent ($)")
    ax.yaxis.set_major_formatter(StrMethodFormatter("${x:,.0f}"))
    ax.grid(axis="y", alpha=.2)
    for side in ["top", "right"]:
        ax.spines[side].set_visible(False)
    fig.tight_layout()
    plt.close(fig)
    return fig

# Calculate the budget and generate the results cards and chart.
def create_budget_dashboard(income, rent, roommates, expenses):
    values = [income, rent, roommates, expenses]
    if any(v is None or not math.isfinite(v) for v in values):
        return "<p>Please complete all budget fields.</p>", None
    if income <= 0 or min(rent, roommates, expenses) < 0 or roommates != int(roommates):
        return "<p>Please enter valid amounts and a whole number of roommates.</p>", None
    share = rent / (roommates + 1)
    total = share + expenses
    left = income - total
    ratio = share / income * 100
    if left <= 0:
        status, message, color = "Time to reconsider", "Your expenses meet or exceed your income.", "#F2DDDA"
    elif ratio > 30:
        status, message, color = "A little room for improvement", "Your rent exceeds our 30% take-home income guideline. Consider exploring lower rents.", "#E9DFD0"
    else:
        status, message, color = "Your dream is within reach!", "Your rent is within our guideline. Remember to plan for savings and emergencies.", "#DCE8D4"
    cards = [("⌂", "Your monthly rent share", f"${share:,.2f}"),
             ("＄", "Total monthly expenses", f"${total:,.2f}"),
             ("♡", "Money left over", f"${left:,.2f}"),
             ("◔", "Rent-to-income ratio", f"{ratio:.1f}%")]
    dashboard = '<div class="result-grid">'
    for icon, label, value in cards:
        dashboard += f'<div class="result-card"><div class="budget-icon">{icon}</div><p>{label}</p><h2>{value}</h2></div>'
    dashboard += f'</div><div class="affordability-message" style="background:{color}"><h3>{status}</h3><p>{message}</p></div>'
    fig, ax = plt.subplots(figsize=(8, 5))
    amounts = [share, expenses, max(left, 0)]
    labels = ["Rent", "Other expenses", "Remaining income"]
    colors = ["#657E5B", "#E9DFD0", "#C9D5BD"]
    # Omit zero slices to prevent overlapping labels.
    slices = [(v, l, c) for v, l, c in zip(amounts, labels, colors) if v > 0]
    ax.pie([v for v,l,c in slices], labels=[l for v,l,c in slices],
           colors=[c for v,l,c in slices], autopct="%1.1f%%", startangle=90,
           wedgeprops={"width": 0.35, "edgecolor": "white"},
           textprops={"color": "#3D5543"})
    ax.text(0, 0.05, f"${max(income,total):,.0f}", ha="center", fontsize=22, color="#3D5543")
    ax.text(0, -0.13, "Total expenses" if left < 0 else "Monthly income", ha="center", fontsize=10)
    ax.set_title("Expense breakdown — budget deficit" if left < 0 else "Where does your money go?", color="#3D5543")
    fig.tight_layout()
    plt.close(fig)
    return dashboard, fig


import gradio as gr

# Close any previously running Gradio apps


# Create our final application
with gr.Blocks(title="Apartify", analytics_enabled=False) as app:

    # App title
    gr.Markdown("# 🏡 Can I Afford My Dream Apartment?")
    gr.HTML("""
    <p style="
        text-align: center;
        letter-spacing: 3px;
        font-size: 11px;
        color: #657E5B;
        padding-bottom: 15px;
    ">
        CHICAGO • LIVING • LIFESTYLE
    </p>
""")
    # Create navigation between the four screens
    with gr.Tabs() as tabs:


        # SCREEN 1: WELCOME PAGE
        with gr.Tab("Home", id=0):



            # Import the library for embedding our image
            import base64

            # Read and encode our apartment photograph
            with open("apartment.jpg", "rb") as image_file:
                encoded_image = base64.b64encode(
                    image_file.read()
                ).decode("utf-8")

            # Display our apartment photograph
            gr.HTML(f"""
                <img
                    src="data:image/jpeg;base64,{encoded_image}"
                    alt="Cozy apartment interior"
                    style="
                        width: 100%;
                        height: 380px;
                        object-fit: cover;
                        border-radius: 20px;
                        display: block;
                    "
                >
            """)



            # Create our welcome message
            gr.HTML("""
                <div class="welcome-section">

                    <p class="eyebrow">
                        YOUR NEXT CHAPTER STARTS HERE
                    </p>

                    <h2>Home looks good on you.</h2>

                    <p class="welcome-description">
                        Find a space you love, in a city
                        you love, at a price that loves
                        you back.
                    </p>

                </div>
            """)

            # Create our Get Started button
            start_button = gr.Button(
                "Let's find your fit →",
                variant="primary"
            )

            # Create three feature cards
            gr.HTML("""
                <div class="feature-grid">

                    <div class="feature-card">
                        <div class="feature-icon">♡</div>
                        <h3>Budget wisely</h3>
                        <p>Know what you can afford
                        before signing a lease.</p>
                    </div>

                    <div class="feature-card">
                        <div class="feature-icon">⌖</div>
                        <h3>Explore Chicago</h3>
                        <p>Discover rental prices across
                        Chicago ZIP codes.</p>
                    </div>

                    <div class="feature-card">
                        <div class="feature-icon">⌂</div>
                        <h3>Dream confidently</h3>
                        <p>Make your next chapter
                        financially sustainable.</p>
                    </div>

                </div>

                <p class="homepage-tagline">
                    Made for students.
                    Designed for your future.
                </p>
            """)



        # SCREEN 2: BUDGET CALCULATOR
        with gr.Tab("Budget Calculator", id=1):

            # Create an elegant introduction
            gr.HTML("""
                <div class="welcome-section">
                    <p class="eyebrow">
                        A LITTLE FINANCIAL CLARITY
                    </p>

                    <h2>Let's talk numbers.</h2>

                    <p class="welcome-description">
                        A beautiful home begins with
                        a budget that feels right.
                    </p>
                </div>
            """)

            # First row of budget cards
            with gr.Row():

                # Monthly income card
                with gr.Column(elem_classes=["budget-card"]):

                    gr.HTML("""
                        <div class="budget-icon">＄</div>
                        <h3>Your monthly income</h3>
                        <p class="budget-description">
                            Monthly income after taxes.
                        </p>
                    """)

                    income = gr.Number(
                        label="Monthly Income ($)",
                        value=3500,
                        minimum=1
                    )

                # Monthly rent card
                with gr.Column(elem_classes=["budget-card"]):

                    gr.HTML("""
                        <div class="budget-icon">⌂</div>
                        <h3>Your dream apartment</h3>
                        <p class="budget-description">
                            Total monthly rent before splitting.
                        </p>
                    """)

                    rent = gr.Number(
                        label="Monthly Rent ($)",
                        value=2400,
                        minimum=0
                    )

            # Second row of budget cards
            with gr.Row():

                # Roommates card
                with gr.Column(elem_classes=["budget-card"]):

                    gr.HTML("""
                        <div class="budget-icon">♧</div>
                        <h3>Your roommates</h3>
                        <p class="budget-description">
                            Number of roommates,
                            excluding yourself.
                        </p>
                    """)

                    roommates = gr.Number(
                        label="Number of Roommates",
                        value=1,
                        minimum=0,
                        precision=0
                    )

                # Monthly expenses card
                with gr.Column(elem_classes=["budget-card"]):

                    gr.HTML("""
                        <div class="budget-icon">♡</div>
                        <h3>Your lifestyle expenses</h3>
                        <p class="budget-description">
                            Groceries, utilities,
                            transportation & more.
                        </p>
                    """)

                    expenses = gr.Number(
                        label="Other Monthly Expenses ($)",
                        value=950,
                        minimum=0
                    )

            # Add a helpful budgeting tip
            gr.HTML("""
                <div class="budget-tip">
                    <h3>A little budgeting wisdom</h3>

                    <p>
                        Leave room for savings, unexpected
                        expenses, and the little things
                        that make life enjoyable.
                    </p>
                </div>
            """)

            # Calculate affordability button
            calculate_button = gr.Button(
                "Discover my affordability →",
                variant="primary"
            )

            # Add a closing tagline
            gr.HTML("""
                <p class="homepage-tagline">
                    Dream big. Budget wisely.
                    Live beautifully.
                </p>
            """)


        # SCREEN 3: AFFORDABILITY RESULTS
        with gr.Tab("Your Results", id=2):
            gr.HTML("""<div class="welcome-section">
                <p class="eyebrow">YOUR DREAM • YOUR FUTURE</p>
                <h2>Let's find your balance.</h2>
                <p class="welcome-description">Here's what your dream apartment means for your monthly budget.</p>
            </div>""")
            results = gr.HTML(value="<p>Complete your budget calculator to discover your results.</p>")
            budget_chart = gr.Plot(show_label=False)
            gr.Markdown("Estimates assume equal rent splitting. The 30% take-home income guideline is a simplified budgeting tool.")
            with gr.Row():
                edit_button = gr.Button("← Edit my budget")
                market_button = gr.Button("Explore Chicago →", variant="primary")
            gr.HTML('<p class="homepage-tagline">Your dream home is worth planning for.</p>')

        # SCREEN 4: RENTAL MARKET DATA
        with gr.Tab("Chicago Rental Market", id=3):
            gr.HTML("""<div class="welcome-section">
                <p class="eyebrow">THE CITY YOU'LL CALL HOME</p>
                <h2>Find your little corner of Chicago.</h2>
                <p class="welcome-description">Explore the city, discover rental prices, and find a neighborhood that fits your budget.</p>
            </div>""")
            gr.HTML(market_summary())
            with gr.Column(elem_classes=["market-panel"]):
                gr.HTML("<h2>Location, location, location.</h2><p>Discover the typical monthly rent in your desired ZIP code.</p>")
                zip_dropdown = gr.Dropdown(choices=sorted(market_data["ZIP"].unique().tolist()), label="Select a Chicago ZIP Code", value="60601")
                search_button = gr.Button("Discover rental price →", variant="primary")
                zip_result = gr.HTML(value=market_lookup("60601"))
                search_button.click(fn=market_lookup, inputs=zip_dropdown, outputs=zip_result)
            with gr.Column(elem_classes=["market-panel"]):
                gr.Markdown("## How do Chicago ZIP codes compare?")
                gr.Markdown("Typical monthly rent by ZIP code · September 2026")
                gr.Plot(value=market_zip_plot(), show_label=False)
            with gr.Column(elem_classes=["market-panel"]):
                gr.Markdown("## A city that's always evolving.")
                gr.Markdown("Historical rental trends · 2015–2026")
                gr.Plot(value=market_trend_plot(), show_label=False)
                gr.Markdown("Historical averages use ZIP codes with available rental data.")
            gr.HTML('<p class="homepage-tagline">Every neighborhood has a story. Find yours.</p>')
            gr.Markdown("Source: Zillow Observed Rent Index (2015–2026). Typical rents are estimates, not individual apartment listings.")


        # SCREEN 5: PRIVACY POLICY
        with gr.Tab("Privacy Policy", id=4):

            # Privacy page introduction
            gr.HTML("""
                <div class="welcome-section">

                    <p class="eyebrow">
                        TRANSPARENCY • TRUST • CARE
                    </p>

                    <h2>Your privacy matters.</h2>

                    <p class="welcome-description">
                        Your dream home. Your budget.
                        Your information.
                    </p>

                </div>
            """)

            # Display our three privacy commitments
            gr.HTML("""
                <div class="feature-grid">

                    <div class="feature-card">
                        <div class="budget-icon">♧</div>
                        <h3>Your information</h3>
                        <p>Budget inputs are used to calculate
                        personalized affordability estimates.</p>
                    </div>

                    <div class="feature-card">
                        <div class="budget-icon">◇</div>
                        <h3>Transparency</h3>
                        <p>We do not intentionally retain
                        your personal budget entries.</p>
                    </div>

                    <div class="feature-card">
                        <div class="budget-icon">♡</div>
                        <h3>Your choice</h3>
                        <p>User testing and feedback
                        are completely voluntary.</p>
                    </div>

                </div>
            """)

            # Display the complete privacy policy
            gr.HTML("""
                <div class="privacy-card">

                    <h2>Apartify Privacy Policy</h2>

                    <p><i>Effective November 30, 2026</i></p>

                    <hr>

                    <h3>01. Our commitment to privacy</h3>

                    <p>Apartify was developed as a COMP 150
                    final project at Loyola University Chicago
                    to help college students and recent graduates
                    make informed decisions about apartment
                    affordability.</p>

                    <h3>02. Information we use</h3>

                    <p>Our application uses monthly take-home
                    income, apartment rent, number of roommates,
                    estimated monthly expenses, and selected
                    Chicago ZIP codes to provide personalized
                    affordability estimates.</p>

                    <p>Users are encouraged to enter hypothetical
                    or estimated financial information rather
                    than sensitive personal information.</p>

                    <h3>03. How information is handled</h3>

                    <p>Financial inputs are processed to generate
                    budget calculations and visualizations.
                    The Apartify team does not intentionally
                    retain these inputs in a user database,
                    sell personal information, or use it
                    for advertising.</p>

                    <p>Apartify is hosted on Hugging Face Spaces and uses Gradio.
                    Budget inputs are sent to the hosted server for calculation.
                    These third-party services may
                    process technical and application data
                    necessary to provide the service. Avoid entering identifying
                    or sensitive information. See the <a href="https://huggingface.co/privacy" target="_blank">Hugging Face privacy policy</a>.</p>

                    <h3>04. Voluntary user testing</h3>

                    <p>Users may voluntarily participate in
                    application testing and provide feedback.
                    With their permission, their names and
                    feedback may be documented and shared
                    with our course instructor for academic
                    evaluation.</p>

                    <p>Personal financial information will not
                    be requested as part of our feedback form.</p>

                    <h3>05. Your choices</h3>

                    <p>Participation is entirely voluntary.
                    Users may discontinue use at any time
                    or contact the project team to request
                    removal of submitted feedback.</p>

                    <h3>06. Educational disclaimer</h3>

                    <p>Apartify provides educational estimates
                    and does not guarantee apartment
                    affordability or constitute professional
                    financial advice.</p>

                    <h3>07. Contact us</h3>

                    <p>For privacy questions or concerns,
                    please contact the Apartify development
                    team.</p>

                    <p>Email: tyler.raikar@gmail.com</p>

                </div>

                <p class="homepage-tagline">
                    Built for students. Designed with care.
                </p>
            """)


    # CONNECT THE NAVIGATION BUTTONS

    # Move from the welcome page to the calculator
    start_button.click(
        fn=lambda: gr.Tabs(selected=1),
        outputs=tabs
    )

    # Calculate the user's budget
    calculate_button.click(
        fn=create_budget_dashboard,
        inputs=[income, rent, roommates, expenses],
        outputs=[results, budget_chart]
    ).then(
        fn=lambda: gr.Tabs(selected=2),
        outputs=tabs
    )

    # Return to the calculator
    edit_button.click(
        fn=lambda: gr.Tabs(selected=1),
        outputs=tabs
    )

    # Move to the rental market page
    market_button.click(
        fn=lambda: gr.Tabs(selected=3),
        outputs=tabs
    )

    # Add project credits
    gr.Markdown("---")

    gr.Markdown(
        "**COMP 150 Final Project** | "
        "Lily Krienke, Tyler Raikar, Addi Bumblauskas"
    )

    gr.Markdown(
        "[Data Source: Zillow Research]"
        "(https://www.zillow.com/research/data/)"
    )

# Launch the hosted app
if __name__ == "__main__":
    app.launch(server_name="0.0.0.0", server_port=7860, share=False, theme=sage_theme, css=app_css, favicon_path="logo.webp")
