import requests
import pandas as pd
from pathlib import Path


BASE_URL = "https://jsonplaceholder.typicode.com"


def fetch_data(endpoint):
    url = f"{BASE_URL}/{endpoint}"
    response = requests.get(url, timeout=10)
    response.raise_for_status()
    return pd.DataFrame(response.json())


def clean_text_columns(df, columns):
    for column in columns:
        if column in df.columns:
            df[column] = (
                df[column]
                .astype(str)
                .str.replace("\n", " ", regex=False)
                .str.strip()
            )
    return df


def adjust_excel_columns(writer):
    for sheet_name, worksheet in writer.sheets.items():
        worksheet.freeze_panes = "A2"

        for column_cells in worksheet.columns:
            max_length = 0
            column_letter = column_cells[0].column_letter

            for cell in column_cells:
                cell_value = str(cell.value) if cell.value is not None else ""
                max_length = max(max_length, len(cell_value))

            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column_letter].width = adjusted_width


def main():
    output_dir = Path("output")
    output_dir.mkdir(exist_ok=True)

    print("Extracting data from API...")

    users = fetch_data("users")
    posts = fetch_data("posts")
    comments = fetch_data("comments")

    print("Cleaning and transforming data...")

    users = users[["id", "name", "username", "email", "phone", "website"]]
    users = users.rename(columns={"id": "user_id"})

    posts = posts.rename(columns={"id": "post_id", "userId": "user_id"})
    posts = clean_text_columns(posts, ["title", "body"])
    posts["body_word_count"] = posts["body"].apply(lambda text: len(text.split()))

    comments = comments.rename(columns={"id": "comment_id", "postId": "post_id"})
    comments = clean_text_columns(comments, ["name", "body"])

    comments_by_post = (
        comments
        .groupby("post_id")
        .agg(comment_count=("comment_id", "count"))
        .reset_index()
    )

    posts_report = posts.merge(comments_by_post, on="post_id", how="left")
    posts_report["comment_count"] = posts_report["comment_count"].fillna(0).astype(int)

    user_metrics = (
        posts_report
        .groupby("user_id")
        .agg(
            post_count=("post_id", "count"),
            total_comments=("comment_count", "sum"),
            average_body_words=("body_word_count", "mean")
        )
        .reset_index()
    )

    user_metrics["average_body_words"] = user_metrics["average_body_words"].round(2)

    users_report = users.merge(user_metrics, on="user_id", how="left")
    users_report[["post_count", "total_comments", "average_body_words"]] = (
        users_report[["post_count", "total_comments", "average_body_words"]].fillna(0)
    )

    top_posts = (
        posts_report
        .sort_values(by=["comment_count", "body_word_count"], ascending=False)
        .head(10)
        [["post_id", "user_id", "title", "comment_count", "body_word_count"]]
    )

    summary = pd.DataFrame({
        "metric": [
            "Total users",
            "Total posts",
            "Total comments",
            "Average comments per post",
            "Average post body words",
            "User with most comments"
        ],
        "value": [
            users["user_id"].nunique(),
            posts["post_id"].nunique(),
            comments["comment_id"].nunique(),
            round(posts_report["comment_count"].mean(), 2),
            round(posts_report["body_word_count"].mean(), 2),
            users_report.sort_values("total_comments", ascending=False).iloc[0]["name"]
        ]
    })

    excel_path = output_dir / "api_report.xlsx"

    print("Generating Excel report...")

    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        users_report.to_excel(writer, sheet_name="users", index=False)
        posts_report.to_excel(writer, sheet_name="posts", index=False)
        comments.to_excel(writer, sheet_name="comments", index=False)
        summary.to_excel(writer, sheet_name="summary", index=False)
        top_posts.to_excel(writer, sheet_name="top_posts", index=False)

        adjust_excel_columns(writer)

    print("\n--- REPORT GENERATED ---")
    print(f"Users extracted: {users['user_id'].nunique()}")
    print(f"Posts extracted: {posts['post_id'].nunique()}")
    print(f"Comments extracted: {comments['comment_id'].nunique()}")
    print(f"Excel file created: {excel_path}")


if __name__ == "__main__":
    main()