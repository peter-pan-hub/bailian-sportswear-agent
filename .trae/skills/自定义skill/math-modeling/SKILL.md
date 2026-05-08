---
name: "math-modeling"
description: "Provides guidance on mathematical modeling, including model construction, parameter estimation, validation, and application. Invoke when user needs help with mathematical modeling, data analysis, or quantitative research methods."
---

# Math Modeling

This skill provides comprehensive guidance for mathematical modeling, helping users with various aspects of the modeling process from problem formulation to model validation and application.

## Core Directive

> **⚠️ 最核心指令：任何数据都不允许模拟**
>
> All data used in modeling MUST be real, authentic, and verifiable from official sources. Simulated, fabricated, or approximated data is strictly prohibited. Every model must be built on real data only.

## When to Invoke

Invoke this skill when:
- User needs help constructing a mathematical model for a specific problem
- User requests assistance with parameter estimation and model calibration
- User wants guidance on model validation and testing
- User needs help interpreting model results and drawing conclusions
- User asks for specific modeling techniques (regression, optimization, simulation, etc.)
- User needs help with data analysis for modeling purposes
- User requests guidance on mathematical modeling software and tools

## Core Features

### 1. Model Construction
- **Problem Formulation**: Translating real-world problems into mathematical terms
- **Model Types**: Deterministic vs. stochastic models, static vs. dynamic models
- **Equation Development**: Deriving and formulating mathematical equations
- **Assumptions Identification**: Explicitly stating and justifying model assumptions
- **Variable Definition**: Defining dependent and independent variables

### 2. Parameter Estimation
- **Data Collection**: Strategies for gathering relevant data
- **Calibration Methods**: Least squares, maximum likelihood, Bayesian estimation
- **Sensitivity Analysis**: Assessing how model output depends on parameters
- **Uncertainty Quantification**: Estimating parameter uncertainty and its impact

### 3. Model Validation
- **Goodness-of-Fit**: Assessing how well the model fits observed data
- **Cross-Validation**: Testing model performance on independent data
- **Residual Analysis**: Examining model errors and identifying patterns
- **Predictive Power**: Evaluating the model's ability to predict new outcomes

### 4. Model Application
- **Scenario Analysis**: Exploring different scenarios and their outcomes
- **Optimization**: Finding optimal solutions using the model
- **Policy Evaluation**: Assessing the impact of different policies or interventions
- **Decision Support**: Using the model to inform decision-making

### 5. Specific Modeling Techniques

#### Regression Models
- Linear regression
- Multiple regression
- Logistic regression
- Time series regression
- Nonlinear regression

#### Optimization Models
- Linear programming
- Integer programming
- Nonlinear optimization
- Dynamic programming
- Stochastic optimization

#### Simulation Models
- Monte Carlo simulation
- System dynamics
- Agent-based modeling
- Discrete event simulation

#### Time Series Models
- ARIMA models
- Exponential smoothing
- State-space models
- GARCH models

#### Network Models
- Graph theory applications
- Social network analysis
- Transportation networks
- Supply chain modeling

## Usage Examples

### Example 1: Constructing a Regression Model
- **User Query**: "How do I build a regression model to analyze the relationship between financial supply and industrial demand?"
- **Response**: Provide step-by-step guidance on formulating the regression model, selecting variables, estimating parameters, validating the model, and interpreting results.

### Example 2: Parameter Estimation
- **User Query**: "What methods can I use to estimate parameters for my economic model?"
- **Response**: Explain different parameter estimation techniques (least squares, maximum likelihood, etc.), their assumptions, and how to implement them using software tools.

### Example 3: Model Validation
- **User Query**: "How do I validate my mathematical model?"
- **Response**: Outline validation techniques including goodness-of-fit measures, cross-validation, residual analysis, and predictive power assessment.

## Tips for Effective Mathematical Modeling

1. **Start Simple**: Begin with a simple model and gradually add complexity
2. **Define Clear Objectives**:明确建模目标和预期输出
3. **Gather Quality Data**: Ensure data is relevant, accurate, and sufficient
4. **Document Assumptions**: Explicitly state all model assumptions and their justifications
5. **Validate Early and Often**: Test the model with data at multiple stages
6. **Simplify Where Possible**: Remove unnecessary complexity without losing essential features
7. **Communicate Clearly**: Present model results in a way that is understandable to stakeholders
8. **Update Regularly**: Revise the model as new data becomes available or conditions change

## Common Pitfalls to Avoid

- **Overfitting**: Creating a model that fits the data too closely but fails to generalize
- **Underfitting**: Using a model that is too simple to capture important relationships
- **Data Quality Issues**: Using incomplete, inaccurate, or biased data
- **Unstated Assumptions**: Failing to explicitly state and justify model assumptions
- **Parameter Overconfidence**: Not accounting for parameter uncertainty
- **Model Misapplication**: Using a model for purposes it was not designed for
- **Poor Documentation**: Failing to document the model structure and assumptions
- **Ignoring Context**: Not considering the broader context in which the model operates

## Software and Tools

- **General Purpose**: MATLAB, Python (NumPy, SciPy, scikit-learn), R
- **Optimization**: Gurobi, CPLEX, GLPK
- **Simulation**: AnyLogic, Arena, Simulink
- **Statistical Analysis**: SPSS, Stata, SAS
- **Time Series**: EViews, R (forecast package)
- **System Dynamics**: Vensim, Stella

This skill aims to support users throughout the entire mathematical modeling process, from problem formulation to model application, ensuring that models are well-constructed, properly validated, and effectively used for decision-making.