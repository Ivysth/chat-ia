import reflex as rx

config = rx.Config(
    app_name="chat_ia",
    plugins=[
        rx.plugins.SitemapPlugin(),
        rx.plugins.TailwindV4Plugin(),
    ]
)