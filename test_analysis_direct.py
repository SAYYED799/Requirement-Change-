import asyncio
import traceback
from app.api.analysis import analyze_srs_changes, AnalysisRequest
from app.database import SessionLocal

async def main():
    db = SessionLocal()
    req = AnalysisRequest(
        old_text="a",
        new_text="b",
        complexity_score=1,
        module="m",
        team_size=1,
        sprint_velocity=1,
        project_name="test"
    )

    try:
        res = await analyze_srs_changes(req, db)
        print("Success:", res)
    except Exception as e:
        print("Error encountered!")
        traceback.print_exc()
    finally:
        db.close()

if __name__ == "__main__":
    asyncio.run(main())
