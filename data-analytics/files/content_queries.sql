-- Case study 03: Content performance KPI
-- Robin Sedaya | SQLite | simulated data

-- ============ STEP 3: CLEANING ============
-- Step 3: clean social media export -> posts
DROP TABLE IF EXISTS posts;
CREATE TABLE posts AS
WITH fixed AS (
  SELECT post_id,
         date(posted_at)                         AS post_date,
         strftime('%Y-%m', posted_at)            AS month,
         CAST(strftime('%H', posted_at) AS INTEGER) AS post_hour,
         -- 1. platform names typed 4 ways -> 3 official names
         CASE WHEN LOWER(platform) LIKE '%tik%'                              THEN 'TikTok'
              WHEN LOWER(platform) LIKE '%fb%' OR LOWER(platform) LIKE '%facebook%' THEN 'Facebook Reels'
              WHEN LOWER(platform) LIKE '%yt%' OR LOWER(platform) LIKE '%youtube%'  THEN 'YouTube Shorts' END AS platform,
         format, hook_type, length_sec, views,
         -- 2. watch time sometimes exported as 'm:ss' text -> seconds
         CASE WHEN avg_view_sec LIKE '%:%'
              THEN CAST(substr(avg_view_sec, 1, instr(avg_view_sec, ':') - 1) AS INTEGER) * 60
                 + CAST(substr(avg_view_sec, instr(avg_view_sec, ':') + 1) AS INTEGER)
              ELSE CAST(avg_view_sec AS REAL) END AS avg_view_sec,
         likes, comments, shares, saves, followers_gained,
         -- 3. posts exported twice
         ROW_NUMBER() OVER (PARTITION BY post_id ORDER BY rowid) AS copy_no
  FROM posts_raw
)
SELECT post_id, post_date, month, post_hour, platform, format, hook_type, length_sec, views, avg_view_sec,
       ROUND(1.0 * avg_view_sec / length_sec, 4)               AS retention,
       likes, comments, shares, saves,
       likes + comments + shares                               AS engagements,
       ROUND(1.0 * (likes + comments + shares) / views, 5)     AS engagement_rate,
       followers_gained
FROM fixed
WHERE copy_no = 1
  AND views IS NOT NULL          -- 4. views missing in the export: can't compute rates, excluded
ORDER BY post_date, post_id;

-- ============ MONTHLY KPIS ============
-- Monthly content KPIs (all platforms)
SELECT month,
       COUNT(*)                                             AS posts,
       SUM(views)                                           AS views,
       ROUND(100.0 * SUM(engagements) / SUM(views), 2)      AS engagement_rate_pct,
       ROUND(100.0 * AVG(retention), 1)                     AS avg_retention_pct,
       SUM(followers_gained)                                AS followers_gained,
       ROUND(1.0 * SUM(views) / COUNT(*))                   AS views_per_post
FROM posts
GROUP BY month
ORDER BY month;

-- ============ PLATFORM COMPARISON ============
-- Platform comparison: reach vs engagement vs retention
SELECT platform, COUNT(*) AS posts,
       ROUND(AVG(views)) AS avg_views,
       ROUND(100.0 * SUM(engagements) / SUM(views), 2) AS engagement_rate_pct,
       ROUND(100.0 * AVG(retention), 1) AS avg_retention_pct
FROM posts GROUP BY platform ORDER BY avg_views DESC;

-- ============ ENGAGEMENT RATE BY FORMAT ============
-- Engagement rate by content format
SELECT format, COUNT(*) AS posts, ROUND(100.0 * SUM(engagements) / SUM(views), 2) AS engagement_rate_pct
FROM posts GROUP BY format ORDER BY engagement_rate_pct DESC;

-- ============ H1: SHORT VS LONG VIDEOS ============
-- H1: do short videos (35 s or less) keep viewers longer?
SELECT CASE WHEN length_sec <= 35 THEN '35 s or less' ELSE 'Over 35 s' END AS length_group,
       COUNT(*) AS posts, ROUND(100.0 * AVG(retention), 1) AS avg_retention_pct
FROM posts GROUP BY length_group;

-- ============ H2: QUESTION HOOKS ============
-- H2: do question hooks earn more engagement?
SELECT CASE WHEN hook_type = 'Question' THEN 'Question hook' ELSE 'Other hooks' END AS hook,
       COUNT(*) AS posts, ROUND(100.0 * AVG(engagement_rate), 2) AS avg_engagement_rate_pct
FROM posts GROUP BY hook;

-- ============ H3: 7–9 PM POSTING SLOT ============
-- H3: does posting at 7-9 PM get more views?
SELECT CASE WHEN post_hour BETWEEN 19 AND 21 THEN '7-9 PM' ELSE 'Other times' END AS slot,
       COUNT(*) AS posts, ROUND(AVG(views)) AS avg_views, ROUND(AVG(ln(views)), 3) AS avg_log_views
FROM posts GROUP BY slot;

-- ============ H4: TIKTOK ENGAGEMENT ============
-- H4: is TikTok's engagement rate higher than the other platforms?
SELECT CASE WHEN platform = 'TikTok' THEN 'TikTok' ELSE 'Facebook + YouTube' END AS platform_group,
       COUNT(*) AS posts, ROUND(100.0 * AVG(engagement_rate), 2) AS avg_engagement_rate_pct
FROM posts GROUP BY platform_group;

-- ============ TOP 10 POSTS ============
-- Top 10 posts by engagement rate (min. 5,000 views)
SELECT post_id, post_date, platform, format, hook_type, length_sec, views,
       ROUND(100.0 * engagement_rate, 2) AS engagement_rate_pct, ROUND(100.0 * retention, 1) AS retention_pct
FROM posts WHERE views >= 5000 ORDER BY engagement_rate DESC LIMIT 10;

-- ============ VALIDATION: RAW VS CLEAN ============
-- Validation: raw export vs clean posts
SELECT (SELECT COUNT(*) FROM posts_raw)                                   AS raw_rows,
       (SELECT COUNT(*) - COUNT(DISTINCT post_id) FROM posts_raw)         AS duplicate_rows,
       (SELECT COUNT(DISTINCT post_id) FROM posts_raw WHERE views IS NULL) AS posts_missing_views,
       (SELECT COUNT(*) FROM posts)                                       AS clean_posts,
       (SELECT COUNT(*) FROM posts WHERE platform IS NULL)                AS unmapped_platforms,
       (SELECT COUNT(*) FROM posts WHERE retention > 1 OR retention <= 0) AS impossible_retention;

-- ============ RAW DATA PROBLEMS (BEFORE CLEANING) ============
-- Peek at the messy raw export
SELECT * FROM posts_raw
WHERE platform NOT IN ('TikTok', 'Facebook Reels', 'YouTube Shorts') OR avg_view_sec LIKE '%:%' OR views IS NULL
   OR post_id IN (SELECT post_id FROM posts_raw GROUP BY post_id HAVING COUNT(*) > 1)
LIMIT 60;

