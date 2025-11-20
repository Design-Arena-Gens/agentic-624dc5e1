/* global PptxGenJS */
(function () {
  const yearEl = document.getElementById("year");
  if (yearEl) yearEl.textContent = new Date().getFullYear().toString();

  const downloadBtn = document.getElementById("downloadPptx");
  if (downloadBtn) {
    downloadBtn.addEventListener("click", async () => {
      downloadBtn.disabled = true;
      downloadBtn.textContent = "Building PPTX?";
      try {
        await generateFarmersPpt();
      } catch (err) {
        alert("Failed to generate PPTX. Please try again.");
        // eslint-disable-next-line no-console
        console.error(err);
      } finally {
        downloadBtn.disabled = false;
        downloadBtn.textContent = "Download PPTX";
      }
    });
  }

  function makeSlideTitle(slide, text) {
    slide.addText(text, {
      x: 0.5,
      y: 0.3,
      w: 9,
      h: 1,
      fontSize: 28,
      bold: true,
      color: "203864",
    });
  }

  function addBullets(slide, title, bullets) {
    makeSlideTitle(slide, title);
    slide.addText(
      bullets.map((b) => (typeof b === "string" ? { text: b } : b)),
      {
        x: 0.6,
        y: 1.2,
        w: 8.6,
        fontSize: 18,
        color: "2F2F2F",
        bullet: true,
        lineSpacingMultiple: 1.2,
      }
    );
  }

  function addTwoColumnBullets(slide, title, left, right) {
    makeSlideTitle(slide, title);
    slide.addText(left, {
      x: 0.6,
      y: 1.2,
      w: 4.0,
      fontSize: 18,
      color: "2F2F2F",
      bullet: true,
      lineSpacingMultiple: 1.2,
    });
    slide.addText(right, {
      x: 5.0,
      y: 1.2,
      w: 4.0,
      fontSize: 18,
      color: "2F2F2F",
      bullet: true,
      lineSpacingMultiple: 1.2,
    });
  }

  async function generateFarmersPpt() {
    const pptx = new PptxGenJS();
    pptx.author = "Farmers Presentation Generator";
    pptx.company = "Open Source";
    pptx.title = "Farmers: The Backbone of Food Systems";
    pptx.subject = "Agriculture, Food Systems, Sustainability";
    pptx.layout = "LAYOUT_WIDE";

    // 1) Title
    {
      const slide = pptx.addSlide();
      slide.background = { color: "FFFFFF" };
      slide.addShape(pptx.ShapeType.rect, {
        x: 0,
        y: 0,
        w: 10,
        h: 1.7,
        fill: { color: "E2F0D9" },
      });
      slide.addText("Farmers", {
        x: 0.5,
        y: 0.4,
        w: 9,
        fontSize: 44,
        bold: true,
        color: "203864",
      });
      slide.addText("The Backbone of Food Systems", {
        x: 0.5,
        y: 1.2,
        w: 9,
        fontSize: 22,
        color: "2F5597",
      });
      slide.addText("Prepared with PptxGenJS", {
        x: 0.5,
        y: 6.2,
        w: 9,
        fontSize: 14,
        color: "666666",
      });
    }

    // 2) Who Are Farmers?
    {
      const slide = pptx.addSlide();
      addBullets(slide, "Who Are Farmers?", [
        "Individuals and families who cultivate crops and/or raise livestock.",
        "Operate from smallholder plots to large commercial farms.",
        "Stewards of soil, water, biodiversity, and rural livelihoods.",
        "Connect inputs, labor, knowledge, and markets to produce food and fiber.",
      ]);
    }

    // 3) Why Farmers Matter
    {
      const slide = pptx.addSlide();
      addBullets(slide, "Why Farmers Matter", [
        "Provide food security and nutritional diversity for communities.",
        "Support rural employment and local economies.",
        "Maintain cultural traditions and landscape heritage.",
        "Drive innovation and adoption of sustainable practices.",
      ]);
    }

    // 4) Crop Production Overview
    {
      const slide = pptx.addSlide();
      makeSlideTitle(slide, "Crop Production Overview");
      slide.addText(
        [
          { text: "1. Land preparation and soil testing", options: { bullet: true } },
          { text: "2. Seed selection and planting", options: { bullet: true } },
          { text: "3. Irrigation and nutrient management", options: { bullet: true } },
          { text: "4. Weed, pest, and disease control (IPM)", options: { bullet: true } },
          { text: "5. Harvesting, storage, and transport", options: { bullet: true } },
          { text: "6. Market access and price realization", options: { bullet: true } },
        ],
        {
          x: 0.6,
          y: 1.2,
          w: 8.6,
          fontSize: 18,
          color: "2F2F2F",
          lineSpacingMultiple: 1.2,
        }
      );
    }

    // 5) Types of Farming
    {
      const slide = pptx.addSlide();
      addTwoColumnBullets(
        slide,
        "Types of Farming",
        [
          "Subsistence farming",
          "Commercial/industrial farming",
          "Organic farming",
          "Mixed crop-livestock",
          "Agroforestry systems",
        ],
        [
          "Horticulture and specialty crops",
          "Aquaculture",
          "Urban/vertical farming",
          "Pastoralism",
          "Contract farming",
        ]
      );
    }

    // 6) Key Challenges
    {
      const slide = pptx.addSlide();
      addBullets(slide, "Key Challenges for Farmers", [
        "Climate variability and extreme weather events.",
        "Water scarcity and groundwater depletion.",
        "Input costs, price volatility, and debt cycles.",
        "Pressure from pests, diseases, and invasive species.",
        "Small landholdings and fragmented markets.",
        "Post-harvest losses and limited cold chains.",
      ]);
    }

    // 7) Technology in Farming
    {
      const slide = pptx.addSlide();
      addBullets(slide, "Technology in Farming", [
        "Mechanization and improved implements.",
        "Precision agriculture: GPS guidance, VRT, and yield mapping.",
        "Remote sensing, drones, and satellite imagery for decisions.",
        "IoT sensors for soil moisture, weather, and livestock health.",
        "Decision support using data analytics and AI.",
        "Digital marketplaces, mobile advisory, and finance access.",
      ]);
    }

    // 8) Sustainable Practices
    {
      const slide = pptx.addSlide();
      addBullets(slide, "Sustainable Practices", [
        "Soil health: cover crops, compost, and reduced tillage.",
        "Crop rotations and diversified systems.",
        "Integrated Pest Management (IPM) to cut chemical reliance.",
        "Efficient irrigation: drip, sprinklers, and scheduling.",
        "Agroforestry and habitat conservation for biodiversity.",
        "Climate-smart practices and carbon sequestration.",
      ]);
    }

    // 9) Case Studies
    {
      const slide = pptx.addSlide();
      makeSlideTitle(slide, "Case Studies");
      slide.addText(
        [
          {
            text: "India ? Farmer Producer Organizations (FPOs): collective input buying, market access, better prices.",
            options: { bullet: true },
          },
          {
            text: "Netherlands ? Greenhouse horticulture: high yields with precise climate control and resource efficiency.",
            options: { bullet: true },
          },
          {
            text: "Kenya ? Mobile money for agriculture: improved financial inclusion and supply chain transparency.",
            options: { bullet: true },
          },
        ],
        {
          x: 0.6,
          y: 1.2,
          w: 8.6,
          fontSize: 18,
          color: "2F2F2F",
          lineSpacingMultiple: 1.2,
        }
      );
    }

    // 10) Policies and Support
    {
      const slide = pptx.addSlide();
      addBullets(slide, "Policies and Support", [
        "Extension services and farmer training.",
        "Crop insurance and risk management tools.",
        "Credit, input subsidies, and investment support.",
        "Minimum support prices and procurement policies.",
        "Infrastructure: irrigation, storage, and market yards.",
      ]);
    }

    // 11) Global Impact & Food Security
    {
      const slide = pptx.addSlide();
      addBullets(slide, "Global Impact & Food Security", [
        "Farmers anchor stable, affordable food supplies.",
        "Resilience to shocks depends on diversified, local systems.",
        "Sustainable intensification safeguards ecosystems and yields.",
        "Trade and logistics link surplus to deficit regions.",
      ]);
    }

    // 12) The Future of Farming
    {
      const slide = pptx.addSlide();
      addBullets(slide, "The Future of Farming", [
        "Climate-smart genetics and heat/drought-tolerant crops.",
        "Regenerative and circular bioeconomy approaches.",
        "Vertical farming and controlled-environment agriculture.",
        "Automation, robotics, and data-driven decisions.",
        "Alternative proteins and shifting consumer preferences.",
      ]);
    }

    // 13) Conclusion
    {
      const slide = pptx.addSlide();
      makeSlideTitle(slide, "Conclusion");
      slide.addText(
        [
          {
            text: "Farmers sustain societies. Investing in resilience, equity, and innovation delivers shared prosperity.",
            options: { bullet: true },
          },
          {
            text: "Collaboration across governments, markets, and science accelerates sustainable transformation.",
            options: { bullet: true },
          },
        ],
        { x: 0.6, y: 1.2, w: 8.6, fontSize: 18, color: "2F2F2F" }
      );
    }

    // 14) References
    {
      const slide = pptx.addSlide();
      makeSlideTitle(slide, "References (Selected)");
      slide.addText(
        [
          { text: "FAO. The State of Food and Agriculture.", options: { bullet: true } },
          { text: "World Bank. Agriculture and Food Overview.", options: { bullet: true } },
          { text: "IPCC Reports on Climate Change Impacts and Adaptation.", options: { bullet: true } },
          { text: "Peer-reviewed literature and national agricultural statistics.", options: { bullet: true } },
        ],
        { x: 0.6, y: 1.2, w: 8.6, fontSize: 18, color: "2F2F2F" }
      );
    }

    await pptx.writeFile({ fileName: "Farmers_Presentation.pptx" });
  }
})(); 

