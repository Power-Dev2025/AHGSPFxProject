import * as React from "react";
import styles from "./BannerCarousel.module.scss";
import { IBannerCarouselProps } from "./IBannerCarouselProps";
import { spfi, SPFI } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";

import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

interface IPostImage {
  url: string;
  alt: string;
  caption: string;
  siteTitle: string;
  siteUrl: string;
  id: number; // post ID
  modified: Date; // added for sorting
}

const BannerCarousel: React.FC<IBannerCarouselProps> = ({ context }) => {
  const [images, setImages] = React.useState<IPostImage[]>([]);
  const [current, setCurrent] = React.useState(0);

  const mainSiteUrl = "https://developsg.sharepoint.com/sites/AHL_Intranet";
  const sp = spfi(mainSiteUrl).using(SPFx(context));

  const fetchAllPostImages = async () => {
    try {
      // Get subsites from the custom list
      const subsitesList = await sp.web.lists
        .getByTitle("Posts_SubsitesList")
        .items.select("Title", "SiteUrl")();

      const allSites = [
        { Url: mainSiteUrl, Title: "Main Site" },
        ...subsitesList.map((item) => ({ Url: item.SiteUrl, Title: item.Title })),
      ];

      // Fetch posts from all sites in parallel
      const postsPerSite = await Promise.all(
        allSites.map(async (site) => {
          try {
            const siteSp: SPFI = spfi(site.Url).using(SPFx(context));

            const posts = await siteSp.web.lists
              .getByTitle("Posts")
              //.filter("PostToMainSite eq 1") // Uncomment if you want to filter
              .items.select("ID", "Title", "ShortDescription", "Image", "Modified")
              .orderBy("Modified", false)
              .top(50)()
              .catch((err) => {
                console.warn(`Failed to fetch posts from ${site.Url}`, err);
                return [];
              });

            return posts
              .map((post: any) => {
                let imageUrl = "";

                if (typeof post.Image === "string") {
                  imageUrl = post.Image;
                } else if (post.Image?.Url) {
                  imageUrl = post.Image.Url;
                }

                if (!imageUrl) return null;

                return {
                  url: imageUrl,
                  alt: post.Title || "Post Image",
                  caption: post.ShortDescription || "",
                  siteTitle: site.Title,
                  siteUrl: site.Url,
                  id: post.ID,
                  modified: new Date(post.Modified),
                };
              })
              .filter(Boolean);
          } catch (err) {
            console.warn(`⚠️ Could not read Posts list from ${site.Url}`, err);
            return [];
          }
        })
      );

      // Flatten array and filter out nulls (with type guard)
      const allPosts = postsPerSite
        .reduce((acc, curr) => acc.concat(curr), [])
        .filter((post): post is IPostImage => post !== null);

      // Sort by Modified descending
      allPosts.sort((a, b) => b.modified.getTime() - a.modified.getTime());

      // Get latest 10 posts
      const latest10Posts = allPosts.slice(0, 10);

      setImages(latest10Posts);
    } catch (error) {
      console.error("❌ Error fetching subsites or posts:", error);
    }
  };

  React.useEffect(() => {
    fetchAllPostImages();
  }, []);

  const goToSlide = (idx: number) => setCurrent(idx);
  const nextSlide = () => setCurrent((prev) => (prev + 1) % images.length);
  const prevSlide = () => setCurrent((prev) => (prev - 1 + images.length) % images.length);

  const handlePostClick = (image: IPostImage) => {
    const detailsPageUrl = `${image.siteUrl}/SitePages/PostsDetailsPage.aspx?PID=${image.id}`;
    window.open(detailsPageUrl, "_blank");
  };

  if (images.length === 0) {
    return <div>Loading images...</div>;
  }

  const currentImage = images[current];

  return (
    <div className={styles.carouselWrapper}>
      <button className={styles.arrow} onClick={prevSlide} aria-label="Previous">
        &#8249;
      </button>

      <div
        className={styles.imageContainer}
        onClick={() => handlePostClick(currentImage)}
        style={{ cursor: "pointer" }}
      >
        <img src={currentImage.url} alt={currentImage.alt} className={styles.carouselImage} />
        <div className={styles.caption}>
          <strong>{currentImage.siteTitle}:</strong> {currentImage.caption}
        </div>
      </div>

      <button className={styles.arrow} onClick={nextSlide} aria-label="Next">
        &#8250;
      </button>

      <div className={styles.dots}>
        {images.map((_, idx) => (
          <span
            key={idx}
            className={idx === current ? styles.activeDot : styles.dot}
            onClick={() => goToSlide(idx)}
          />
        ))}
      </div>
    </div>
  );
};

export default BannerCarousel;
