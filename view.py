from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.get("/api/scene")
def get_scene():
    return {
        "rack": {
            "width": 1.2,
            "height": 6,
            "depth": 1.2
        },
        "devices": [
            {
                "name": "Core Switch",
                "type": "switch",
                "u": 2,
                "position_u": 40,
                "color": "#00ff00"
            },
            {
                "name": "Firewall",
                "type": "firewall",
                "u": 1,
                "position_u": 35,
                "color": "#ff8800"
            },
            {
                "name": "Server Dell R740",
                "type": "server",
                "u": 2,
                "position_u": 20,
                "color": "#0077ff"
            },
            {
                "name": "UPS APC",
                "type": "ups",
                "u": 4,
                "position_u": 1,
                "color": "#ff0000"
            }
        ]
    }
